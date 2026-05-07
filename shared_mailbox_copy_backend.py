#!/usr/bin/env python3
"""
Backend module for cross-tenant shared mailbox copy operations.

This module provides the copy engine, Graph client, checkpoint handling,
validation, and a CLI entry point. It is designed to be imported by a GUI
front-end or run directly from the command line.
"""

from __future__ import annotations

import argparse
import base64
import getpass
import hashlib
import json
import logging
import os
import ssl
import sys
import time
import uuid
from dataclasses import dataclass
from typing import Callable, Dict, Iterable, List, Optional, Tuple

import requests

from copy_state_paths import get_email_state_path
from requests.exceptions import SSLError as RequestsSSLError

try:
    import truststore
except ImportError:
    truststore = None

GRAPH_ROOT = "https://graph.microsoft.com/beta"
TOKEN_URL = "https://login.microsoftonline.com/{tenant_id}/oauth2/v2.0/token"
GRAPH_SCOPE = "https://graph.microsoft.com/.default"
REQUEST_TIMEOUT = 120
EXPORT_BATCH_SIZE = 20
DEFAULT_PAGE_SIZE = 200
STATE_VERSION = 1
DEFAULT_CHECKPOINT = str(get_email_state_path())
DEFAULT_LOG = "copy.log"
CONFIG_VERSION = 1
OBFUSCATION_PREFIX = "obf:v1:"


class CopyError(RuntimeError):
    """Raised when the mailbox copy process fails."""


def _config_key_material() -> bytes:
    machine_fingerprint = "|".join([
        os.uname().sysname if hasattr(os, "uname") else sys.platform,
        platform_node(),
        getpass.getuser(),
        hex(uuid.getnode()),
    ])
    return hashlib.sha256(machine_fingerprint.encode("utf-8")).digest()


def platform_node() -> str:
    try:
        import platform
        return platform.node() or "unknown-host"
    except Exception:
        return "unknown-host"


def obfuscate_secret(value: str) -> str:
    if value is None:
        return ""
    raw = value.encode("utf-8")
    key = _config_key_material()
    masked = bytes(b ^ key[i % len(key)] for i, b in enumerate(raw))
    return OBFUSCATION_PREFIX + base64.urlsafe_b64encode(masked).decode("ascii")


def deobfuscate_secret(value: str) -> str:
    if not value:
        return ""
    if not value.startswith(OBFUSCATION_PREFIX):
        return value
    payload = value[len(OBFUSCATION_PREFIX):]
    masked = base64.urlsafe_b64decode(payload.encode("ascii"))
    key = _config_key_material()
    raw = bytes(b ^ key[i % len(key)] for i, b in enumerate(masked))
    return raw.decode("utf-8")


def build_gui_config_payload(values: dict[str, object], remember_secrets: bool = True) -> dict[str, object]:
    payload = {
        "config_version": CONFIG_VERSION,
        "source_tenant_id": str(values.get("source_tenant_id", "")).strip(),
        "source_client_id": str(values.get("source_client_id", "")).strip(),
        "target_tenant_id": str(values.get("target_tenant_id", "")).strip(),
        "target_client_id": str(values.get("target_client_id", "")).strip(),
        "source_mailbox": str(values.get("source_mailbox", "")).strip(),
        "target_mailbox": str(values.get("target_mailbox", "")).strip(),
        "checkpoint": str(values.get("checkpoint", "")).strip(),
        "log_file": str(values.get("log_file", "")).strip(),
        "config_file": str(values.get("config_file", "")).strip(),
        "verbose": bool(values.get("verbose", False)),
        "remember_secrets": bool(remember_secrets),
        "use_system_trust_store": bool(values.get("use_system_trust_store", True)),
    }
    if remember_secrets:
        payload["source_client_secret"] = obfuscate_secret(str(values.get("source_client_secret", "")))
        payload["target_client_secret"] = obfuscate_secret(str(values.get("target_client_secret", "")))
    return payload


def load_gui_config_payload(payload: dict[str, object]) -> dict[str, object]:
    result = dict(payload)
    for key in ("source_client_secret", "target_client_secret"):
        if key in result:
            result[key] = deobfuscate_secret(str(result[key]))
    if "save_secrets" not in result and "remember_secrets" in result:
        result["save_secrets"] = bool(result["remember_secrets"])
    if "use_system_trust_store" not in result:
        result["use_system_trust_store"] = True
    return result


def build_requests_session(use_system_trust_store: bool = False) -> requests.Session:
    session = requests.Session()

    if not use_system_trust_store:
        return session

    if truststore is None:
        raise CopyError(
            "System trust store support was requested, but the 'truststore' package is not installed. "
            "Install it with: python3 -m pip install truststore"
        )

    ssl_context = truststore.SSLContext(ssl.PROTOCOL_TLS_CLIENT)
    adapter = requests.adapters.HTTPAdapter()
    adapter.init_poolmanager(
        connections=adapter._pool_connections,
        maxsize=adapter._pool_maxsize,
        block=adapter._pool_block,
        ssl_context=ssl_context,
    )
    session.mount("https://", adapter)
    session.mount("http://", adapter)
    return session


@dataclass
class TenantAuth:
    tenant_id: str
    client_id: str
    client_secret: str


@dataclass
class CopySettings:
    source_auth: TenantAuth
    target_auth: TenantAuth
    source_mailbox: str
    target_mailbox: str
    checkpoint: str
    log_file: Optional[str]
    dry_run: bool = False
    verify_only: bool = False
    verbose: bool = False
    use_system_trust_store: bool = False


class GraphClient:
    def __init__(self, auth: TenantAuth, label: str, use_system_trust_store: bool = False) -> None:
        self.auth = auth
        self.label = label
        self.use_system_trust_store = use_system_trust_store
        self._token: Optional[str] = None
        self._token_expiry: float = 0.0
        self.session = build_requests_session(use_system_trust_store=use_system_trust_store)

    def _ssl_help_suffix(self) -> str:
        if self.use_system_trust_store:
            return (
                " SSL certificate validation still failed while using the system trust store. "
                "Check for HTTPS inspection, corporate proxy certificate issues, or a missing root CA on this Mac."
            )
        return (
            " SSL certificate validation failed. Re-run with --use-system-trust-store, or enable the GUI option "
            "'Use system trust store (recommended for macOS)'."
        )

    def _acquire_token(self) -> str:
        now = time.time()
        if self._token and now < self._token_expiry - 300:
            return self._token

        url = TOKEN_URL.format(tenant_id=self.auth.tenant_id)
        data = {
            "client_id": self.auth.client_id,
            "client_secret": self.auth.client_secret,
            "scope": GRAPH_SCOPE,
            "grant_type": "client_credentials",
        }
        try:
            response = self.session.post(url, data=data, timeout=REQUEST_TIMEOUT)
        except RequestsSSLError as exc:
            raise CopyError(f"{self.label}: TLS connection to Microsoft login failed.{self._ssl_help_suffix()} Original error: {exc}") from exc
        if response.status_code >= 400:
            raise CopyError(
                f"{self.label}: token request failed: {response.status_code} {response.text}"
            )

        payload = response.json()
        self._token = payload["access_token"]
        expires_in = int(payload.get("expires_in", 3600))
        self._token_expiry = now + expires_in
        return self._token

    def request(
        self,
        method: str,
        url: str,
        *,
        expected: Optional[Iterable[int]] = None,
        headers: Optional[Dict[str, str]] = None,
        **kwargs,
    ) -> requests.Response:
        expected_codes = set(expected or [200])
        merged_headers = dict(headers or {})
        if not url.startswith("https://outlook.office365.com/"):
            merged_headers["Authorization"] = f"Bearer {self._acquire_token()}"

        retryable = {429, 500, 502, 503, 504}
        for attempt in range(1, 7):
            response = self.session.request(
                method,
                url,
                headers=merged_headers,
                timeout=REQUEST_TIMEOUT,
                **kwargs,
            )
            if response.status_code in expected_codes:
                return response

            if response.status_code in retryable and attempt < 6:
                retry_after = response.headers.get("Retry-After")
                delay = int(retry_after) if retry_after and retry_after.isdigit() else min(2 ** attempt, 60)
                logging.warning(
                    "%s: transient %s from %s. attempt=%s delay=%ss",
                    self.label,
                    response.status_code,
                    url,
                    attempt,
                    delay,
                )
                time.sleep(delay)
                continue

            raise CopyError(
                f"{self.label}: request failed: {method} {url} -> {response.status_code} {response.text}"
            )

        raise CopyError(f"{self.label}: request retries exhausted for {method} {url}")

    def get_json(self, path: str, **kwargs) -> dict:
        url = path if path.startswith("http") else f"{GRAPH_ROOT}{path}"
        response = self.request("GET", url, expected=[200], **kwargs)
        return response.json()

    def post_json(self, path: str, payload: dict, **kwargs) -> dict:
        url = path if path.startswith("http") else f"{GRAPH_ROOT}{path}"
        response = self.request("POST", url, json=payload, expected=[200, 201, 202], **kwargs)
        if response.text:
            return response.json()
        return {}


class Checkpoint:
    def __init__(self, path: str) -> None:
        self.path = path
        self.data = {
            "version": STATE_VERSION,
            "mailboxes": {},
            "folders": {},
            "items": {},
            "stats": {
                "folders_created": 0,
                "items_imported": 0,
                "items_skipped": 0,
            },
        }
        if os.path.exists(path):
            with open(path, "r", encoding="utf-8") as handle:
                self.data = json.load(handle)

    def save(self) -> None:
        temp = f"{self.path}.tmp"
        with open(temp, "w", encoding="utf-8") as handle:
            json.dump(self.data, handle, indent=2, sort_keys=True)
        os.replace(temp, self.path)

    def get_folder_target(self, source_folder_id: str) -> Optional[str]:
        value = self.data["folders"].get(source_folder_id)
        if value and str(value).startswith("dryrun::"):
            self.data["folders"].pop(source_folder_id, None)
            self.save()
            return None
        return value

    def set_folder_target(self, source_folder_id: str, target_folder_id: str) -> None:
        self.data["folders"][source_folder_id] = target_folder_id
        self.save()

    def is_item_done(self, source_item_id: str) -> bool:
        return source_item_id in self.data["items"]

    def set_item_done(self, source_item_id: str, target_item_id: str) -> None:
        self.data["items"][source_item_id] = target_item_id
        self.data["stats"]["items_imported"] += 1
        self.save()

    def bump(self, key: str, amount: int = 1) -> None:
        self.data["stats"][key] = self.data["stats"].get(key, 0) + amount
        self.save()


class MailboxCopier:
    ProgressCallback = Callable[[dict], None]

    @staticmethod
    def _is_dryrun_placeholder(folder_id: Optional[str]) -> bool:
        return bool(folder_id) and str(folder_id).startswith("dryrun::")

    def __init__(
        self,
        source: GraphClient,
        target: GraphClient,
        checkpoint: Checkpoint,
        source_mailbox: str,
        target_mailbox: str,
        dry_run: bool = False,
        progress_callback: Optional[ProgressCallback] = None,
    ) -> None:
        self.source = source
        self.target = target
        self.checkpoint = checkpoint
        self.source_mailbox = source_mailbox
        self.target_mailbox = target_mailbox
        self.dry_run = dry_run
        self.progress_callback = progress_callback
        self.total_items = 0
        self.completed_items = 0
        self.total_folders = 0
        self.completed_folders = 0
        self.current_folder = "/"
        self.source_mailbox_id: Optional[str] = None
        self.target_mailbox_id: Optional[str] = None

    def _emit_progress(self, event: str, **fields: object) -> None:
        if not self.progress_callback:
            return
        payload = {
            "event": event,
            "total_items": self.total_items,
            "completed_items": self.completed_items,
            "total_folders": self.total_folders,
            "completed_folders": self.completed_folders,
            "current_folder": self.current_folder,
        }
        payload.update(fields)
        self.progress_callback(payload)


    def run(self, verify_only: bool = False) -> None:
        self._emit_progress("starting", stage="resolving-mailboxes")
        self.source_mailbox_id = self.resolve_mailbox(self.source, self.source_mailbox)
        self.target_mailbox_id = self.resolve_mailbox(self.target, self.target_mailbox)

        self.checkpoint.data["mailboxes"] = {
            "source": {"address": self.source_mailbox, "id": self.source_mailbox_id},
            "target": {"address": self.target_mailbox, "id": self.target_mailbox_id},
        }
        self.checkpoint.save()

        source_root = self.get_root_folder(self.source, self.source_mailbox_id)
        target_root = self.get_root_folder(self.target, self.target_mailbox_id)

        logging.info("source mailbox id: %s", self.source_mailbox_id)
        logging.info("target mailbox id: %s", self.target_mailbox_id)
        logging.info("source root folder: %s", source_root["id"])
        logging.info("target root folder: %s", target_root["id"])

        if source_root["id"] not in self.checkpoint.data["folders"]:
            self.checkpoint.set_folder_target(source_root["id"], target_root["id"])

        self._emit_progress("starting", stage="syncing-folder-tree")
        folder_pairs = list(self.sync_folder_tree(source_root["id"], target_root["id"]))
        self.total_folders = len(folder_pairs)

        self._emit_progress("starting", stage="counting-items")
        folder_counts: Dict[str, int] = {}
        self.total_items = 0
        for source_folder_id, _target_folder_id, folder_path in folder_pairs:
            self.current_folder = folder_path
            items = self.list_items(self.source, self.source_mailbox_id, source_folder_id)
            folder_counts[source_folder_id] = len(items)
            self.total_items += len(items)
            self._emit_progress(
                "counted-folder",
                folder_path=folder_path,
                folder_items=len(items),
            )

        self.current_folder = "/"
        self._emit_progress("ready", verify_only=verify_only)

        if verify_only:
            self.verify(folder_pairs)
            return

        for source_folder_id, target_folder_id, folder_path in folder_pairs:
            self.copy_folder_items(
                source_folder_id,
                target_folder_id,
                folder_path,
                planned_count=folder_counts.get(source_folder_id, 0),
            )

        self.verify(folder_pairs)
        self._emit_progress("completed", message="Copy completed")

    def resolve_mailbox(self, client: GraphClient, mailbox_address: str) -> str:
        """Resolve an SMTP address or user principal name to a mailbox ID."""
        try:
            payload = client.get_json(f"/users/{mailbox_address}/settings/exchange")
        except CopyError as exc:
            raise CopyError(
                f"{client.label}: failed to resolve mailbox ID for {mailbox_address}. "
                "Microsoft Graph mailbox APIs expect a mailbox ID, not an SMTP address, "
                "so the app first queries /users/{id}/settings/exchange to obtain primaryMailboxId. "
                f"Underlying error: {exc}"
            ) from exc

        mailbox_id = payload.get("primaryMailboxId") or payload.get("id") or payload.get("mailboxId")
        if not mailbox_id:
            raise CopyError(
                f"{client.label}: /users/{mailbox_address}/settings/exchange did not return primaryMailboxId: {payload}"
            )
        return mailbox_id

    def get_root_folder(self, client: GraphClient, mailbox_id: str) -> dict:
        return client.get_json(f"/admin/exchange/mailboxes/{mailbox_id}/folders/msgfolderroot")

    def list_child_folders(self, client: GraphClient, mailbox_id: str, folder_id: str) -> List[dict]:
        path = (
            f"/admin/exchange/mailboxes/{mailbox_id}/folders/{folder_id}/childFolders"
            f"?$top={DEFAULT_PAGE_SIZE}"
        )
        results: List[dict] = []
        while path:
            payload = client.get_json(path)
            results.extend(payload.get("value", []))
            path = payload.get("@odata.nextLink")
        return results

    def list_items(self, client: GraphClient, mailbox_id: str, folder_id: str) -> List[dict]:
        path = (
            f"/admin/exchange/mailboxes/{mailbox_id}/folders/{folder_id}/items"
            f"?$top={DEFAULT_PAGE_SIZE}&$select=id,lastModifiedDateTime"
        )
        results: List[dict] = []
        while path:
            payload = client.get_json(path)
            results.extend(payload.get("value", []))
            path = payload.get("@odata.nextLink")
        return results

    def create_child_folder(
        self,
        client: GraphClient,
        mailbox_id: str,
        parent_folder_id: str,
        display_name: str,
        folder_type: str = "IPF.Note",
    ) -> str:
        if self.dry_run:
            fake_id = f"dryrun::{parent_folder_id}::{display_name}"
            logging.info("dry-run: would create folder '%s' under %s (type=%s)", display_name, parent_folder_id, folder_type)
            return fake_id
        payload = client.post_json(
            f"/admin/exchange/mailboxes/{mailbox_id}/folders/{parent_folder_id}/childFolders",
            {"displayName": display_name, "type": folder_type or "IPF.Note"},
        )
        folder_id = payload.get("id")
        if not folder_id:
            raise CopyError(f"failed to create folder '{display_name}' under {parent_folder_id}")
        self.checkpoint.bump("folders_created")
        return folder_id

    def sync_folder_tree(
        self,
        source_folder_id: str,
        target_folder_id: str,
        path: str = "/",
    ) -> Iterable[Tuple[str, str, str]]:
        yield (source_folder_id, target_folder_id, path)

        source_children = self.list_child_folders(self.source, self.source_mailbox_id, source_folder_id)
        if self.dry_run and self._is_dryrun_placeholder(target_folder_id):
            target_children = []
        else:
            target_children = self.list_child_folders(self.target, self.target_mailbox_id, target_folder_id)
        target_by_name = {f.get("displayName", "").lower(): f for f in target_children}

        for source_child in sorted(source_children, key=lambda x: x.get("displayName", "").lower()):
            source_child_id = source_child["id"]
            source_name = source_child.get("displayName", "")
            source_type = source_child.get("type") or "IPF.Note"
            child_path = f"{path.rstrip('/')}/{source_name}" if path != "/" else f"/{source_name}"

            mapped_target_id = self.checkpoint.get_folder_target(source_child_id)
            if mapped_target_id:
                logging.info("folder mapped from checkpoint: %s -> %s", child_path, mapped_target_id)
            else:
                match = target_by_name.get(source_name.lower())
                if match:
                    mapped_target_id = match["id"]
                    logging.info("folder exists in target: %s -> %s", child_path, mapped_target_id)
                else:
                    mapped_target_id = self.create_child_folder(
                        self.target, self.target_mailbox_id, target_folder_id, source_name, source_type
                    )
                    logging.info("folder created in target: %s -> %s", child_path, mapped_target_id)
                if not (self.dry_run and self._is_dryrun_placeholder(mapped_target_id)):
                    self.checkpoint.set_folder_target(source_child_id, mapped_target_id)

            yield from self.sync_folder_tree(source_child_id, mapped_target_id, child_path)

    def export_items(self, mailbox_id: str, item_ids: List[str]) -> List[dict]:
        payload = {"itemIds": item_ids}
        response = self.source.post_json(
            f"/admin/exchange/mailboxes/{mailbox_id}/exportItems",
            payload,
        )
        return response.get("value", [])

    def create_import_session(self, mailbox_id: str) -> str:
        response = self.target.post_json(
            f"/admin/exchange/mailboxes/{mailbox_id}/createImportSession",
            {},
        )
        import_url = response.get("importUrl")
        if not import_url:
            raise CopyError(f"target: createImportSession did not return importUrl: {response}")
        return import_url

    def import_item(self, import_url: str, folder_id: str, data: str) -> str:
        if self.dry_run:
            return f"dryrun::{folder_id}::{hash(data)}"
        payload = {
            "FolderId": folder_id,
            "Mode": "create",
            "Data": data,
        }
        response = self.target.request(
            "POST",
            import_url,
            expected=[200],
            json=payload,
            headers={"Content-Type": "application/json"},
        )
        result = response.json()
        item_id = result.get("itemId")
        if not item_id:
            raise CopyError(f"target: import failed without itemId: {result}")
        return item_id

    def copy_folder_items(self, source_folder_id: str, target_folder_id: str, folder_path: str, planned_count: Optional[int] = None) -> None:
        self.current_folder = folder_path
        items = self.list_items(self.source, self.source_mailbox_id, source_folder_id)
        item_count = planned_count if planned_count is not None else len(items)
        self._emit_progress("folder-start", folder_path=folder_path, folder_items=item_count)
        if not items:
            logging.info("no items in %s", folder_path)
            self.completed_folders += 1
            self._emit_progress("folder-complete", folder_path=folder_path, folder_items=0)
            return

        remaining = [item for item in items if not self.checkpoint.is_item_done(item["id"])]
        skipped = len(items) - len(remaining)
        if skipped:
            self.checkpoint.bump("items_skipped", skipped)
            self.completed_items += skipped
            logging.info("skipping %s already imported items in %s", skipped, folder_path)
            self._emit_progress("items-skipped", folder_path=folder_path, skipped=skipped)

        if not remaining:
            self.completed_folders += 1
            self._emit_progress("folder-complete", folder_path=folder_path, folder_items=item_count)
            return

        if self.dry_run:
            logging.info("dry-run: would copy %s items from %s", len(remaining), folder_path)
            self.completed_items += len(remaining)
            self.completed_folders += 1
            self._emit_progress("folder-complete", folder_path=folder_path, folder_items=item_count, simulated=True)
            return

        logging.info("copying %s items from %s", len(remaining), folder_path)
        import_url = self.create_import_session(self.target_mailbox_id)

        for batch in chunked(remaining, EXPORT_BATCH_SIZE):
            source_item_ids = [item["id"] for item in batch]
            exported = self.export_items(self.source_mailbox_id, source_item_ids)
            exported_by_id = {entry.get("itemId"): entry for entry in exported if entry.get("itemId")}

            for item in batch:
                source_item_id = item["id"]
                exported_item = exported_by_id.get(source_item_id)
                if not exported_item:
                    raise CopyError(
                        f"source: exportItems did not return payload for source item {source_item_id}"
                    )
                data = exported_item.get("data") or exported_item.get("Data")
                if not data:
                    raise CopyError(f"source: export returned empty data for item {source_item_id}")
                target_item_id = self.import_item(import_url, target_folder_id, data)
                self.checkpoint.set_item_done(source_item_id, target_item_id)
                self.completed_items += 1
                self._emit_progress("item-copied", folder_path=folder_path, source_item_id=source_item_id)

        self.completed_folders += 1
        self._emit_progress("folder-complete", folder_path=folder_path, folder_items=item_count)

    def verify(self, folder_pairs: List[Tuple[str, str, str]]) -> None:
        logging.info("starting verification")
        mismatches = 0
        checkpoint_items = self.checkpoint.data.get("items", {})

        for source_folder_id, target_folder_id, folder_path in folder_pairs:
            source_items = self.list_items(self.source, self.source_mailbox_id, source_folder_id)
            target_items = self.list_items(self.target, self.target_mailbox_id, target_folder_id)
            source_ids = [item["id"] for item in source_items]
            target_ids = {item["id"] for item in target_items}

            mapped_target_ids = {
                checkpoint_items[source_id]
                for source_id in source_ids
                if source_id in checkpoint_items
            }
            missing_source_mappings = [source_id for source_id in source_ids if source_id not in checkpoint_items]
            missing_target_items = sorted(mapped_target_ids - target_ids)
            extra_target_items = max(0, len(target_items) - len(mapped_target_ids))

            if missing_source_mappings or missing_target_items:
                mismatches += 1
                logging.warning(
                    "verify mismatch: %s source=%s target=%s mapped=%s missing_mappings=%s missing_imported=%s",
                    folder_path,
                    len(source_items),
                    len(target_items),
                    len(mapped_target_ids),
                    len(missing_source_mappings),
                    len(missing_target_items),
                )
                if missing_source_mappings:
                    logging.warning(
                        "verify detail: %s source items are not present in checkpoint mappings for %s",
                        len(missing_source_mappings),
                        folder_path,
                    )
                if missing_target_items:
                    logging.warning(
                        "verify detail: %s mapped target items are missing from %s",
                        len(missing_target_items),
                        folder_path,
                    )
                continue

            if mapped_target_ids:
                logging.info(
                    "verify ok: %s source=%s mapped=%s target=%s extra_target_items=%s",
                    folder_path,
                    len(source_items),
                    len(mapped_target_ids),
                    len(target_items),
                    extra_target_items,
                )
            else:
                source_count = len(source_items)
                target_count = len(target_items)
                if source_count != target_count:
                    mismatches += 1
                    logging.warning(
                        "verify mismatch (count-only): %s source=%s target=%s",
                        folder_path,
                        source_count,
                        target_count,
                    )
                else:
                    logging.info("verify ok (count-only): %s count=%s", folder_path, source_count)

        if mismatches:
            raise CopyError(f"verification found {mismatches} folder mismatches")
        logging.info("verification completed successfully")


def chunked(items: List[dict], size: int) -> Iterable[List[dict]]:
    for index in range(0, len(items), size):
        yield items[index:index + size]


def build_settings_from_args(args: argparse.Namespace) -> CopySettings:
    return CopySettings(
        source_auth=TenantAuth(
            tenant_id=args.source_tenant_id,
            client_id=args.source_client_id,
            client_secret=args.source_client_secret,
        ),
        target_auth=TenantAuth(
            tenant_id=args.target_tenant_id,
            client_id=args.target_client_id,
            client_secret=args.target_client_secret,
        ),
        source_mailbox=args.source_mailbox,
        target_mailbox=args.target_mailbox,
        checkpoint=args.checkpoint,
        log_file=args.log_file,
        dry_run=args.dry_run,
        verify_only=args.verify_only,
        verbose=args.verbose,
        use_system_trust_store=args.use_system_trust_store,
    )


def validate_settings(settings: CopySettings) -> None:
    required = {
        "Source tenant ID": settings.source_auth.tenant_id,
        "Source app ID": settings.source_auth.client_id,
        "Source app secret": settings.source_auth.client_secret,
        "Target tenant ID": settings.target_auth.tenant_id,
        "Target app ID": settings.target_auth.client_id,
        "Target app secret": settings.target_auth.client_secret,
        "Source mailbox": settings.source_mailbox,
        "Target mailbox": settings.target_mailbox,
        "Checkpoint file": settings.checkpoint,
    }
    missing = [name for name, value in required.items() if not value or not str(value).strip()]
    if missing:
        raise CopyError("Missing required fields: " + ", ".join(missing))


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Copy a shared mailbox between Microsoft 365 tenants.")
    parser.add_argument("--source-tenant-id", default="", help="Source tenant ID")
    parser.add_argument("--source-client-id", default="", help="Source app ID")
    parser.add_argument("--source-client-secret", default="", help="Source app secret")
    parser.add_argument("--target-tenant-id", default="", help="Target tenant ID")
    parser.add_argument("--target-client-id", default="", help="Target app ID")
    parser.add_argument("--target-client-secret", default="", help="Target app secret")
    parser.add_argument("--source-mailbox", default="", help="SMTP address of the source shared mailbox")
    parser.add_argument("--target-mailbox", default="", help="SMTP address of the target shared mailbox")
    parser.add_argument("--checkpoint", default=DEFAULT_CHECKPOINT, help="Path to checkpoint JSON")
    parser.add_argument("--log-file", default=DEFAULT_LOG, help="Optional log file path")
    parser.add_argument("--dry-run", action="store_true", help="Discover folders and actions without writing")
    parser.add_argument("--verify-only", action="store_true", help="Only compare folder item counts")
    parser.add_argument("--verbose", action="store_true", help="Enable debug logging")
    parser.add_argument(
        "--use-system-trust-store",
        action="store_true",
        help="Use the operating system trust store via the truststore package",
    )
    return parser.parse_args()


def configure_logging(settings: CopySettings) -> None:
    handlers = [logging.StreamHandler(sys.stdout)]
    if settings.log_file:
        handlers.append(logging.FileHandler(settings.log_file, encoding="utf-8"))

    logging.basicConfig(
        level=logging.DEBUG if settings.verbose else logging.INFO,
        format="%(asctime)s %(levelname)s %(message)s",
        handlers=handlers,
    )


def run_copy(settings: CopySettings) -> int:
    validate_settings(settings)
    configure_logging(settings)

    source_client = GraphClient(
        settings.source_auth,
        label="source",
        use_system_trust_store=settings.use_system_trust_store,
    )
    target_client = GraphClient(
        settings.target_auth,
        label="target",
        use_system_trust_store=settings.use_system_trust_store,
    )
    checkpoint = Checkpoint(settings.checkpoint)
    copier = MailboxCopier(
        source=source_client,
        target=target_client,
        checkpoint=checkpoint,
        source_mailbox=settings.source_mailbox,
        target_mailbox=settings.target_mailbox,
        dry_run=settings.dry_run,
    )
    copier.run(verify_only=settings.verify_only)
    logging.info("copy completed")
    return 0


def main() -> int:
    args = parse_args()
    try:
        settings = build_settings_from_args(args)
        return run_copy(settings)
    except KeyboardInterrupt:
        logging.error("interrupted by user during copy")
        return 130
    except Exception as exc:
        logging.exception("copy failed: %s", exc)
        return 1


if __name__ == "__main__":
    sys.exit(main())
