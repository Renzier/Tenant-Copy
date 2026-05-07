#!/usr/bin/env python3
"""
Backend module for OneDrive discovery and future cross-tenant OneDrive copy operations.

Iteration 1 scope:
- Authenticate to Microsoft Graph with app-only client credentials.
- Resolve a source user's default OneDrive.
- Resolve a source path within that drive.
- Walk the folder tree from that path.
- Validate target OneDrive write access with a create/delete test folder.
- Copy OneDrive folders and small files with safe limits.
- Checkpoint copied folders/files so runs can resume.
- Emit dry-run/copy progress and produce reports.

Large-file upload sessions are intentionally not implemented yet. Files over the
configured safe-size limit are skipped and reported.
"""

from __future__ import annotations

import argparse
import base64
import json
import logging
import os
import ssl
import sys
import time
from dataclasses import asdict, dataclass, field
from pathlib import Path
from typing import Callable, Dict, Iterable, List, Optional
from urllib.parse import quote, urlparse

import requests

from copy_state_paths import get_onedrive_state_path
from requests.exceptions import SSLError as RequestsSSLError

try:
    import truststore
except ImportError:
    truststore = None

GRAPH_ROOT = "https://graph.microsoft.com/v1.0"
TOKEN_URL = "https://login.microsoftonline.com/{tenant_id}/oauth2/v2.0/token"
GRAPH_SCOPE = "https://graph.microsoft.com/.default"
REQUEST_TIMEOUT = 120
DEFAULT_PAGE_SIZE = 200
STATE_VERSION = 1
DEFAULT_CHECKPOINT = str(get_onedrive_state_path())
DEFAULT_LOG = "onedrive_copy.log"
DEFAULT_DRY_RUN_REPORT = "onedrive_dry_run_report.json"
DEFAULT_COPY_REPORT = "onedrive_copy_report.json"
DEFAULT_VERIFY_REPORT = "onedrive_verify_report.json"
DEFAULT_REPORT = DEFAULT_DRY_RUN_REPORT

DRIVEITEM_SELECT = ",".join(
    [
        "id",
        "name",
        "size",
        "file",
        "folder",
        "package",
        "parentReference",
        "lastModifiedDateTime",
        "createdDateTime",
        "eTag",
        "cTag",
        "webUrl",
    ]
)


class OneDriveCopyError(RuntimeError):
    """Raised when OneDrive discovery or copy operations fail."""


@dataclass
class TenantAuth:
    tenant_id: str
    client_id: str
    client_secret: str


@dataclass
class OneDriveSettings:
    source_auth: TenantAuth
    source_user: str
    source_path: str = "/"
    source_site_url: str = ""
    source_drive_id: str = ""
    target_auth: Optional[TenantAuth] = None
    target_user: str = ""
    target_path: str = "/Migrated OneDrive"
    target_site_url: str = ""
    target_drive_id: str = ""
    checkpoint: str = DEFAULT_CHECKPOINT
    log_file: Optional[str] = DEFAULT_LOG
    report_file: Optional[str] = DEFAULT_DRY_RUN_REPORT
    dry_run_report_file: Optional[str] = DEFAULT_DRY_RUN_REPORT
    copy_report_file: Optional[str] = DEFAULT_COPY_REPORT
    verify_report_file: Optional[str] = DEFAULT_VERIFY_REPORT
    verify_scope: str = "source_path"
    ignore_special_file_size_mismatch: bool = True
    dry_run: bool = True
    copy_limit: int = 10
    max_file_size_bytes: int = 10 * 1024 * 1024
    upload_chunk_size_bytes: int = 10 * 1024 * 1024
    conflict_behavior: str = "replace"
    copy_limit_scope: str = "checkpoint_source_path"
    stop_when_copy_limit_reached: bool = True
    report_checkpoint_skips: bool = False
    verbose: bool = False
    use_system_trust_store: bool = False


@dataclass
class OneDriveItemSummary:
    source_id: str
    name: str
    path: str
    item_type: str
    size: int = 0
    child_count: Optional[int] = None
    last_modified: str = ""
    web_url: str = ""


@dataclass
class OneDriveDryRunReport:
    source_user: str
    source_drive_id: str
    source_drive_name: str
    source_path: str
    root_item_id: str
    started_at: float
    completed_at: Optional[float] = None
    folders: int = 0
    files: int = 0
    packages: int = 0
    unknown_items: int = 0
    total_bytes: int = 0
    max_depth: int = 0
    items: List[OneDriveItemSummary] = field(default_factory=list)

    def to_json_dict(self) -> dict:
        payload = asdict(self)
        payload["started_at_iso"] = time.strftime("%Y-%m-%dT%H:%M:%SZ", time.gmtime(self.started_at))
        if self.completed_at:
            payload["completed_at_iso"] = time.strftime("%Y-%m-%dT%H:%M:%SZ", time.gmtime(self.completed_at))
        return payload


@dataclass
class OneDriveTargetValidationReport:
    target_user: str
    target_drive_id: str
    target_drive_name: str
    target_path: str
    target_root_item_id: str
    test_folder_name: str
    created_test_folder_id: str
    deleted_test_folder: bool
    started_at: float
    completed_at: Optional[float] = None

    def to_json_dict(self) -> dict:
        payload = asdict(self)
        payload["started_at_iso"] = time.strftime("%Y-%m-%dT%H:%M:%SZ", time.gmtime(self.started_at))
        if self.completed_at:
            payload["completed_at_iso"] = time.strftime("%Y-%m-%dT%H:%M:%SZ", time.gmtime(self.completed_at))
        return payload




@dataclass
class OneDriveCopyReport:
    source_user: str
    target_user: str
    source_drive_id: str
    target_drive_id: str
    source_path: str
    target_path: str
    started_at: float
    completed_at: Optional[float] = None
    folders_created: int = 0
    folders_existing: int = 0
    files_copied: int = 0
    files_skipped: int = 0
    bytes_copied: int = 0
    small_files_uploaded: int = 0
    large_files_uploaded: int = 0
    conflict_behavior: str = "replace"
    upload_chunk_size_bytes: int = 0
    skipped: List[dict] = field(default_factory=list)
    skipped_by_reason: Dict[str, int] = field(default_factory=dict)
    checkpoint_files_in_scope: int = 0
    files_already_done: int = 0
    files_limit_skipped: int = 0
    folders_pruned_after_limit: int = 0
    traversal_stopped_by_limit: bool = False
    copy_limit_scope: str = "checkpoint_source_path"
    stop_when_copy_limit_reached: bool = True
    report_checkpoint_skips: bool = False

    def to_json_dict(self) -> dict:
        payload = asdict(self)
        payload["started_at_iso"] = time.strftime("%Y-%m-%dT%H:%M:%SZ", time.gmtime(self.started_at))
        if self.completed_at:
            payload["completed_at_iso"] = time.strftime("%Y-%m-%dT%H:%M:%SZ", time.gmtime(self.completed_at))
        return payload


@dataclass
class OneDriveVerifyReport:
    source_user: str
    target_user: str
    source_drive_id: str
    target_drive_id: str
    checkpoint: str
    started_at: float
    completed_at: Optional[float] = None
    files_checked: int = 0
    files_verified: int = 0
    files_failed: int = 0
    files_warned: int = 0
    files_skipped_scope: int = 0
    missing_source: int = 0
    missing_target: int = 0
    size_mismatches: int = 0
    special_file_warnings: int = 0
    hard_failures: int = 0
    entries: List[dict] = field(default_factory=list)

    def to_json_dict(self) -> dict:
        payload = asdict(self)
        payload["started_at_iso"] = time.strftime("%Y-%m-%dT%H:%M:%SZ", time.gmtime(self.started_at))
        if self.completed_at:
            payload["completed_at_iso"] = time.strftime("%Y-%m-%dT%H:%M:%SZ", time.gmtime(self.completed_at))
        return payload


class GraphDriveClient:
    def __init__(self, auth: TenantAuth, label: str = "source", use_system_trust_store: bool = False) -> None:
        self.auth = auth
        self.label = label
        self.use_system_trust_store = use_system_trust_store
        self.session = build_requests_session(use_system_trust_store=use_system_trust_store)
        self._token: Optional[str] = None
        self._token_expiry: float = 0.0

    def _ssl_help_suffix(self) -> str:
        if self.use_system_trust_store:
            return (
                " SSL certificate validation still failed while using the system trust store. "
                "Check HTTPS inspection, proxy certificates, or missing corporate root CAs."
            )
        return (
            " SSL certificate validation failed. Re-run with --use-system-trust-store "
            "or enable the matching GUI option."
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
            raise OneDriveCopyError(
                f"{self.label}: TLS connection to Microsoft login failed.{self._ssl_help_suffix()} Original error: {exc}"
            ) from exc

        if response.status_code >= 400:
            raise OneDriveCopyError(
                f"{self.label}: token request failed: {response.status_code} {response.text}"
            )

        payload = response.json()
        self._token = payload["access_token"]
        self._token_expiry = now + int(payload.get("expires_in", 3600))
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
        merged_headers["Authorization"] = f"Bearer {self._acquire_token()}"

        retryable = {429, 500, 502, 503, 504}
        for attempt in range(1, 7):
            try:
                response = self.session.request(
                    method,
                    url,
                    headers=merged_headers,
                    timeout=REQUEST_TIMEOUT,
                    **kwargs,
                )
            except RequestsSSLError as exc:
                raise OneDriveCopyError(
                    f"{self.label}: TLS connection to Microsoft Graph failed.{self._ssl_help_suffix()} Original error: {exc}"
                ) from exc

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

            raise OneDriveCopyError(
                f"{self.label}: request failed: {method} {url} -> {response.status_code} {response.text}"
            )

        raise OneDriveCopyError(f"{self.label}: request retries exhausted for {method} {url}")

    def get_json(self, path_or_url: str) -> dict:
        url = path_or_url if path_or_url.startswith("http") else f"{GRAPH_ROOT}{path_or_url}"
        response = self.request("GET", url, expected=[200])
        return response.json()

    def get_bytes(self, path_or_url: str) -> bytes:
        url = path_or_url if path_or_url.startswith("http") else f"{GRAPH_ROOT}{path_or_url}"
        response = self.request("GET", url, expected=[200])
        return response.content

    def put_bytes(self, path_or_url: str, data: bytes, expected: Optional[Iterable[int]] = None) -> dict:
        url = path_or_url if path_or_url.startswith("http") else f"{GRAPH_ROOT}{path_or_url}"
        response = self.request(
            "PUT",
            url,
            data=data,
            headers={"Content-Type": "application/octet-stream"},
            expected=expected or [200, 201],
        )
        if response.text:
            return response.json()
        return {}

    def post_json(self, path_or_url: str, payload: dict, expected: Optional[Iterable[int]] = None) -> dict:
        url = path_or_url if path_or_url.startswith("http") else f"{GRAPH_ROOT}{path_or_url}"
        response = self.request("POST", url, json=payload, expected=expected or [200, 201, 202])
        if response.text:
            return response.json()
        return {}

    def delete(self, path_or_url: str, expected: Optional[Iterable[int]] = None) -> None:
        url = path_or_url if path_or_url.startswith("http") else f"{GRAPH_ROOT}{path_or_url}"
        self.request("DELETE", url, expected=expected or [204])

    def upload_session_put(self, upload_url: str, data: bytes, headers: Dict[str, str], expected: Optional[Iterable[int]] = None) -> requests.Response:
        expected_codes = set(expected or [200, 201, 202])
        retryable = {429, 500, 502, 503, 504}
        for attempt in range(1, 7):
            try:
                response = self.session.request(
                    "PUT",
                    upload_url,
                    headers=headers,
                    data=data,
                    timeout=REQUEST_TIMEOUT,
                )
            except RequestsSSLError as exc:
                raise OneDriveCopyError(
                    f"{self.label}: TLS connection to OneDrive upload session failed.{self._ssl_help_suffix()} Original error: {exc}"
                ) from exc

            if response.status_code in expected_codes:
                return response

            if response.status_code in retryable and attempt < 6:
                retry_after = response.headers.get("Retry-After")
                delay = int(retry_after) if retry_after and retry_after.isdigit() else min(2 ** attempt, 60)
                logging.warning(
                    "%s: transient %s from upload session. attempt=%s delay=%ss",
                    self.label,
                    response.status_code,
                    attempt,
                    delay,
                )
                time.sleep(delay)
                continue

            raise OneDriveCopyError(
                f"{self.label}: upload session request failed -> {response.status_code} {response.text}"
            )

        raise OneDriveCopyError(f"{self.label}: upload session retries exhausted")

    def _token_roles(self) -> List[str]:
        token = self._acquire_token()
        try:
            parts = token.split(".")
            if len(parts) < 2:
                return []
            payload = parts[1] + "=" * (-len(parts[1]) % 4)
            decoded = base64.urlsafe_b64decode(payload.encode("ascii"))
            data = json.loads(decoded.decode("utf-8"))
            roles = data.get("roles") or []
            if isinstance(roles, list):
                return sorted(str(role) for role in roles)
            return []
        except Exception:
            return []

    def log_token_roles(self) -> None:
        roles = self._token_roles()
        if roles:
            logging.info("%s: app token roles: %s", self.label, ", ".join(roles))
        else:
            logging.warning("%s: app token has no roles claim. This usually means delegated permissions were granted, not application permissions, or admin consent is missing.", self.label)

    def get_drive(self, drive_id: str) -> dict:
        encoded_drive = quote(drive_id, safe="")
        return self.get_json(f"/drives/{encoded_drive}")

    def get_drive_item(self, drive_id: str, item_id: str) -> dict:
        encoded_drive = quote(drive_id, safe="")
        encoded_item = quote(item_id, safe="")
        return self.get_json(f"/drives/{encoded_drive}/items/{encoded_item}?$select={DRIVEITEM_SELECT}")

    def get_user_drive(self, user_id_or_upn: str) -> dict:
        encoded_user = quote(user_id_or_upn, safe="")
        return self.get_json(f"/users/{encoded_user}/drive")

    def get_site_by_url(self, site_url: str) -> dict:
        hostname, relative_path = split_sharepoint_site_url(site_url)
        encoded_path = "/".join(quote(part, safe="") for part in relative_path.strip("/").split("/"))
        return self.get_json(f"/sites/{hostname}:/{encoded_path}")

    def get_site_drive(self, site_id: str) -> dict:
        # Site IDs returned by Graph commonly contain commas. Do not encode commas here.
        # Encoding them can cause Graph routing to treat the ID as a different literal path segment.
        encoded_site = quote(site_id, safe=",")
        return self.get_json(f"/sites/{encoded_site}/drive")

    def list_site_drives(self, site_id: str) -> List[dict]:
        encoded_site = quote(site_id, safe=",")
        payload = self.get_json(f"/sites/{encoded_site}/drives?$select=id,name,driveType,webUrl")
        return payload.get("value", [])

    def list_site_lists(self, site_id: str) -> List[dict]:
        encoded_site = quote(site_id, safe=",")
        payload = self.get_json(f"/sites/{encoded_site}/lists?$select=id,name,displayName,webUrl,list")
        return payload.get("value", [])

    def get_list_drive(self, site_id: str, list_id: str) -> dict:
        encoded_site = quote(site_id, safe=",")
        encoded_list = quote(list_id, safe="")
        return self.get_json(f"/sites/{encoded_site}/lists/{encoded_list}/drive")

    def get_drive_from_web_url(self, web_url: str) -> dict:
        share_id = encode_share_url(web_url)
        item = self.get_json(f"/shares/{share_id}/driveItem?$select=id,name,parentReference,webUrl")
        parent = item.get("parentReference") if isinstance(item.get("parentReference"), dict) else {}
        drive_id = str(parent.get("driveId") or "")
        if not drive_id:
            raise OneDriveCopyError(f"{self.label}: shared URL resolved but no parentReference.driveId was returned for {web_url}: {item}")
        drive = self.get_drive(drive_id)
        logging.info("%s: selected drive from URL %s: %s (%s)", self.label, web_url, drive.get("name"), drive.get("id"))
        return drive

    def get_site_drive_with_fallback(self, site_id: str, site_url: str = "") -> dict:
        errors: List[str] = []

        try:
            drive = self.get_site_drive(site_id)
            logging.info("%s: selected default site drive: %s (%s)", self.label, drive.get("name"), drive.get("id"))
            return drive
        except OneDriveCopyError as exc:
            errors.append(f"/site/drive: {exc}")
            logging.warning("%s: /sites/{site-id}/drive failed for %s. Trying /sites/{site-id}/drives.", self.label, site_url or site_id)

        try:
            drives = self.list_site_drives(site_id)
            logging.info("%s: /sites/{site-id}/drives returned %s drive(s)", self.label, len(drives))
            if drives:
                logging.info("%s: site drives returned: %s", self.label, ", ".join(f"{d.get('name', '(unnamed)')} [{d.get('driveType', 'unknown')}]" for d in drives))
                selected = select_best_drive(drives)
                logging.info("%s: selected site drive: %s (%s)", self.label, selected.get("name"), selected.get("id"))
                return selected
        except OneDriveCopyError as exc:
            errors.append(f"/site/drives: {exc}")

        try:
            lists = self.list_site_lists(site_id)
            logging.info("%s: /sites/{site-id}/lists returned %s list(s)", self.label, len(lists))
            document_lists = []
            for item in lists:
                list_info = item.get("list") if isinstance(item.get("list"), dict) else {}
                template = str(list_info.get("template") or "").lower()
                name = str(item.get("name") or item.get("displayName") or "").lower()
                if template in {"documentlibrary", "mySiteDocumentLibrary".lower()} or name in {"documents", "shared documents"}:
                    document_lists.append(item)
            candidates = document_lists or lists
            for item in candidates:
                list_id = str(item.get("id") or "")
                if not list_id:
                    continue
                try:
                    drive = self.get_list_drive(site_id, list_id)
                    logging.info("%s: selected drive from list %s: %s (%s)", self.label, item.get("displayName") or item.get("name"), drive.get("name"), drive.get("id"))
                    return drive
                except OneDriveCopyError as exc:
                    errors.append(f"/lists/{item.get('displayName') or item.get('name')}/drive: {exc}")
        except OneDriveCopyError as exc:
            errors.append(f"/site/lists: {exc}")

        if site_url:
            for suffix in ("/Documents", "/Shared Documents"):
                candidate_url = site_url.rstrip("/") + suffix
                try:
                    return self.get_drive_from_web_url(candidate_url)
                except OneDriveCopyError as exc:
                    errors.append(f"/shares/{suffix}: {exc}")

        raise OneDriveCopyError(
            f"{self.label}: resolved the OneDrive personal site but could not resolve its document library drive. "
            "This usually means the app is missing Files.Read.All/Sites.Read.All APPLICATION permissions with admin consent, "
            "or the tenant is restricting app-only access to OneDrive personal sites. "
            "Use the drive ID override if you can retrieve the drive id from Graph Explorer or PowerShell. "
            "Attempts: " + " | ".join(errors[-6:])
        )

    def get_user_drive_or_site_drive(self, user_id_or_upn: str, source_site_url: str = "", source_drive_id: str = "") -> dict:
        self.log_token_roles()
        if source_drive_id.strip():
            drive = self.get_drive(source_drive_id.strip())
            logging.info("%s: selected source drive by manual drive id: %s (%s)", self.label, drive.get("name"), drive.get("id"))
            return drive
        try:
            drive = self.get_user_drive(user_id_or_upn)
            logging.info("%s: selected default user drive: %s (%s)", self.label, drive.get("name"), drive.get("id"))
            return drive
        except OneDriveCopyError as exc:
            if not source_site_url:
                raise OneDriveCopyError(
                    f"{self.label}: could not resolve default OneDrive for {user_id_or_upn}. "
                    "If the Microsoft 365 admin center shows a OneDrive personal site URL, add that URL as the "
                    "Source OneDrive site URL. You can also enter Source drive ID directly if you have it. "
                    f"Original error: {exc}"
                ) from exc
            logging.warning("%s: /users/%s/drive failed. Falling back to OneDrive personal site URL: %s", self.label, user_id_or_upn, source_site_url)
            site = self.get_site_by_url(source_site_url)
            site_id = str(site.get("id") or "")
            if not site_id:
                raise OneDriveCopyError(f"{self.label}: SharePoint site lookup did not return an id for {source_site_url}: {site}")
            logging.info("%s: resolved OneDrive personal site id: %s", self.label, site_id)
            return self.get_site_drive_with_fallback(site_id, source_site_url)

    def get_drive_root(self, drive_id: str) -> dict:
        encoded_drive = quote(drive_id, safe="")
        return self.get_json(f"/drives/{encoded_drive}/root?$select={DRIVEITEM_SELECT}")

    def get_drive_item_by_path(self, drive_id: str, path: str) -> dict:
        normalized_path = normalize_onedrive_path(path)
        if normalized_path == "/":
            return self.get_drive_root(drive_id)
        encoded_drive = quote(drive_id, safe="")
        encoded_path = encode_graph_drive_path(normalized_path)
        return self.get_json(f"/drives/{encoded_drive}/root:/{encoded_path}?$select={DRIVEITEM_SELECT}")

    def list_children(self, drive_id: str, item_id: str) -> List[dict]:
        encoded_drive = quote(drive_id, safe="")
        encoded_item = quote(item_id, safe="")
        path = (
            f"/drives/{encoded_drive}/items/{encoded_item}/children"
            f"?$top={DEFAULT_PAGE_SIZE}&$select={DRIVEITEM_SELECT}"
        )
        results: List[dict] = []
        while path:
            payload = self.get_json(path)
            results.extend(payload.get("value", []))
            path = payload.get("@odata.nextLink")
        return results

    def download_file_content(self, drive_id: str, item_id: str) -> bytes:
        encoded_drive = quote(drive_id, safe="")
        encoded_item = quote(item_id, safe="")
        return self.get_bytes(f"/drives/{encoded_drive}/items/{encoded_item}/content")

    def upload_small_file_content(self, drive_id: str, parent_item_id: str, file_name: str, data: bytes, conflict_behavior: str = "replace") -> dict:
        encoded_drive = quote(drive_id, safe="")
        encoded_parent = quote(parent_item_id, safe="")
        encoded_name = quote(file_name, safe="")
        behavior = normalize_conflict_behavior(conflict_behavior)
        return self.put_bytes(
            f"/drives/{encoded_drive}/items/{encoded_parent}:/{encoded_name}:/content?@microsoft.graph.conflictBehavior={behavior}",
            data,
            expected=[200, 201],
        )

    def create_upload_session(self, drive_id: str, parent_item_id: str, file_name: str, conflict_behavior: str = "replace") -> dict:
        encoded_drive = quote(drive_id, safe="")
        encoded_parent = quote(parent_item_id, safe="")
        encoded_name = quote(file_name, safe="")
        behavior = normalize_conflict_behavior(conflict_behavior)
        payload = {
            "item": {
                "@microsoft.graph.conflictBehavior": behavior,
                "name": file_name,
            }
        }
        return self.post_json(
            f"/drives/{encoded_drive}/items/{encoded_parent}:/{encoded_name}:/createUploadSession",
            payload,
            expected=[200],
        )

    def upload_large_file_content(
        self,
        drive_id: str,
        parent_item_id: str,
        file_name: str,
        data: bytes,
        chunk_size_bytes: int,
        conflict_behavior: str = "replace",
        progress_callback: Optional[Callable[[int, int], None]] = None,
    ) -> dict:
        session = self.create_upload_session(drive_id, parent_item_id, file_name, conflict_behavior)
        upload_url = str(session.get("uploadUrl") or "")
        if not upload_url:
            raise OneDriveCopyError(f"{self.label}: createUploadSession did not return uploadUrl for {file_name}: {session}")

        total_size = len(data)
        chunk_size = normalize_upload_chunk_size(chunk_size_bytes)
        uploaded = 0
        final_payload: dict = {}

        while uploaded < total_size:
            end = min(uploaded + chunk_size, total_size) - 1
            chunk = data[uploaded:end + 1]
            headers = {
                "Content-Length": str(len(chunk)),
                "Content-Range": f"bytes {uploaded}-{end}/{total_size}",
            }
            response = self.upload_session_put(
                upload_url,
                chunk,
                headers=headers,
                expected=[200, 201, 202],
            )
            if response.status_code in {200, 201}:
                final_payload = response.json() if response.text else {}
            uploaded = end + 1
            if progress_callback:
                progress_callback(uploaded, total_size)

        if final_payload:
            return final_payload

        existing = self.find_child_file(drive_id, parent_item_id, file_name)
        if existing:
            return existing
        raise OneDriveCopyError(f"{self.label}: large upload completed but no driveItem payload was returned for {file_name}")

    def find_child_file(self, drive_id: str, parent_item_id: str, file_name: str) -> Optional[dict]:
        wanted = file_name.strip().lower()
        for child in self.list_children(drive_id, parent_item_id):
            if child.get("file") is not None and str(child.get("name") or "").lower() == wanted:
                return child
        return None

    def find_child_folder(self, drive_id: str, parent_item_id: str, folder_name: str) -> Optional[dict]:
        wanted = folder_name.strip().lower()
        for child in self.list_children(drive_id, parent_item_id):
            if child.get("folder") is not None and str(child.get("name") or "").lower() == wanted:
                return child
        return None

    def create_child_folder(self, drive_id: str, parent_item_id: str, folder_name: str) -> dict:
        encoded_drive = quote(drive_id, safe="")
        encoded_parent = quote(parent_item_id, safe="")
        payload = {
            "name": folder_name,
            "folder": {},
            "@microsoft.graph.conflictBehavior": "fail",
        }
        return self.post_json(
            f"/drives/{encoded_drive}/items/{encoded_parent}/children",
            payload,
            expected=[201],
        )

    def delete_drive_item(self, drive_id: str, item_id: str) -> None:
        encoded_drive = quote(drive_id, safe="")
        encoded_item = quote(item_id, safe="")
        self.delete(f"/drives/{encoded_drive}/items/{encoded_item}", expected=[204])

    def ensure_folder_path(self, drive_id: str, folder_path: str) -> dict:
        normalized = normalize_onedrive_path(folder_path)
        current = self.get_drive_root(drive_id)
        if normalized == "/":
            return current
        for part in normalized.strip("/").split("/"):
            existing = self.find_child_folder(drive_id, str(current.get("id") or ""), part)
            if existing:
                current = existing
                continue
            logging.info("%s: creating target folder path segment: %s", self.label, part)
            current = self.create_child_folder(drive_id, str(current.get("id") or ""), part)
        return current

    def validate_write_access(self, drive_id: str, parent_item_id: str, test_folder_name: str) -> str:
        created = self.create_child_folder(drive_id, parent_item_id, test_folder_name)
        item_id = str(created.get("id") or "")
        if not item_id:
            raise OneDriveCopyError(f"{self.label}: validation folder was created but no item id was returned: {created}")
        try:
            self.delete_drive_item(drive_id, item_id)
        except Exception:
            logging.warning("%s: validation folder was created but could not be deleted. folder=%s id=%s", self.label, test_folder_name, item_id)
            raise
        return item_id


class OneDriveCheckpoint:
    def __init__(self, path: str) -> None:
        self.path = path
        self.data = {
            "version": STATE_VERSION,
            "source": {},
            "target": {},
            "folders": {},
            "files": {},
            "stats": {
                "folders_discovered": 0,
                "files_discovered": 0,
                "bytes_discovered": 0,
            },
        }
        if os.path.exists(path):
            with open(path, "r", encoding="utf-8") as handle:
                loaded = json.load(handle)
            if isinstance(loaded, dict):
                self.data.update(loaded)
                self.data.setdefault("stats", {})

    def save(self) -> None:
        parent = Path(self.path).parent
        if str(parent):
            parent.mkdir(parents=True, exist_ok=True)
        temp = f"{self.path}.tmp"
        with open(temp, "w", encoding="utf-8") as handle:
            json.dump(self.data, handle, indent=2, sort_keys=True)
        os.replace(temp, self.path)

    def bump(self, key: str, amount: int = 1) -> None:
        stats = self.data.setdefault("stats", {})
        stats[key] = int(stats.get(key, 0)) + amount

    def set_source(self, user: str, drive: dict, root_item: dict, source_path: str) -> None:
        self.data["source"] = {
            "user": user,
            "drive_id": drive.get("id", ""),
            "drive_name": drive.get("name", ""),
            "source_path": source_path,
            "root_item_id": root_item.get("id", ""),
        }

    def set_target(self, user: str, drive: dict, root_item: dict, target_path: str) -> None:
        self.data["target"] = {
            "user": user,
            "drive_id": drive.get("id", ""),
            "drive_name": drive.get("name", ""),
            "target_path": target_path,
            "root_item_id": root_item.get("id", ""),
        }

    def get_folder_target(self, source_folder_id: str) -> Optional[str]:
        return self.data.setdefault("folders", {}).get(source_folder_id)

    def set_folder_target(self, source_folder_id: str, target_folder_id: str) -> None:
        self.data.setdefault("folders", {})[source_folder_id] = target_folder_id
        self.save()

    def is_file_done(self, source_file_id: str) -> bool:
        return source_file_id in self.data.setdefault("files", {})

    def count_files_in_scope(self, source_path: str) -> int:
        scope = normalize_onedrive_path(source_path or "/")
        total = 0
        for mapping in self.data.setdefault("files", {}).values():
            if not isinstance(mapping, dict):
                continue
            item_path = str(mapping.get("source_path") or "")
            if path_in_verify_scope(item_path, scope):
                total += 1
        return total

    def set_file_done(self, source_file_id: str, target_file_id: str, source_path: str, target_path: str, size: int) -> None:
        self.data.setdefault("files", {})[source_file_id] = {
            "target_id": target_file_id,
            "source_path": source_path,
            "target_path": target_path,
            "size": size,
            "completed_at": time.strftime("%Y-%m-%dT%H:%M:%SZ", time.gmtime()),
        }
        self.bump("files_copied", 1)
        self.bump("bytes_copied", size)
        self.save()


class OneDriveCopier:
    ProgressCallback = Callable[[dict], None]

    def __init__(
        self,
        source: GraphDriveClient,
        checkpoint: OneDriveCheckpoint,
        source_user: str,
        source_path: str = "/",
        source_site_url: str = "",
        source_drive_id: str = "",
        progress_callback: Optional[ProgressCallback] = None,
    ) -> None:
        self.source = source
        self.checkpoint = checkpoint
        self.source_user = source_user
        self.source_path = normalize_onedrive_path(source_path)
        self.source_site_url = (source_site_url or "").strip()
        self.source_drive_id = (source_drive_id or "").strip()
        self.progress_callback = progress_callback
        self.total_folders = 0
        self.total_files = 0
        self.total_bytes = 0
        self.current_path = self.source_path
        self.source_drive: Optional[dict] = None
        self.root_item: Optional[dict] = None

    def _emit_progress(self, event: str, **fields: object) -> None:
        if not self.progress_callback:
            return
        payload = {
            "event": event,
            "source_user": self.source_user,
            "source_path": self.source_path,
            "current_path": self.current_path,
            "total_folders": self.total_folders,
            "total_files": self.total_files,
            "total_bytes": self.total_bytes,
        }
        payload.update(fields)
        self.progress_callback(payload)

    def dry_run_tree(self) -> OneDriveDryRunReport:
        logging.info("resolving source OneDrive for %s", self.source_user)
        self._emit_progress("starting", stage="resolving-source-drive")
        self.source_drive = self.source.get_user_drive_or_site_drive(self.source_user, self.source_site_url, self.source_drive_id)
        drive_id = str(self.source_drive.get("id") or "")
        if not drive_id:
            raise OneDriveCopyError(f"source: /users/{self.source_user}/drive did not return a drive id: {self.source_drive}")

        logging.info("resolving source path %s", self.source_path)
        self._emit_progress("starting", stage="resolving-source-path", drive_id=drive_id)
        self.root_item = self.source.get_drive_item_by_path(drive_id, self.source_path)
        root_id = str(self.root_item.get("id") or "")
        if not root_id:
            raise OneDriveCopyError(f"source: path {self.source_path} did not return an item id: {self.root_item}")

        self.checkpoint.set_source(self.source_user, self.source_drive, self.root_item, self.source_path)
        self.checkpoint.save()

        report = OneDriveDryRunReport(
            source_user=self.source_user,
            source_drive_id=drive_id,
            source_drive_name=str(self.source_drive.get("name") or ""),
            source_path=self.source_path,
            root_item_id=root_id,
            started_at=time.time(),
        )

        logging.info("starting OneDrive dry-run tree walk from %s", self.source_path)
        self._emit_progress("starting", stage="walking-tree", root_item_id=root_id)
        self._walk_item(drive_id, self.root_item, self.source_path, depth=0, report=report)
        report.completed_at = time.time()

        self.checkpoint.data["stats"] = {
            "folders_discovered": report.folders,
            "files_discovered": report.files,
            "packages_discovered": report.packages,
            "unknown_items_discovered": report.unknown_items,
            "bytes_discovered": report.total_bytes,
            "max_depth": report.max_depth,
        }
        self.checkpoint.save()

        logging.info(
            "dry run complete: folders=%s files=%s packages=%s unknown=%s bytes=%s max_depth=%s",
            report.folders,
            report.files,
            report.packages,
            report.unknown_items,
            report.total_bytes,
            report.max_depth,
        )
        self._emit_progress("completed", report=report.to_json_dict())
        return report

    def _walk_item(self, drive_id: str, item: dict, item_path: str, depth: int, report: OneDriveDryRunReport) -> None:
        item_id = str(item.get("id") or "")
        name = str(item.get("name") or "")
        size = int(item.get("size") or 0)
        last_modified = str(item.get("lastModifiedDateTime") or "")
        web_url = str(item.get("webUrl") or "")
        item_type = classify_drive_item(item)

        report.max_depth = max(report.max_depth, depth)
        self.current_path = item_path

        if item_type == "folder":
            report.folders += 1
            self.total_folders = report.folders
        elif item_type == "file":
            report.files += 1
            report.total_bytes += size
            self.total_files = report.files
            self.total_bytes = report.total_bytes
        elif item_type == "package":
            report.packages += 1
            report.total_bytes += size
            self.total_bytes = report.total_bytes
        else:
            report.unknown_items += 1

        child_count = None
        folder_payload = item.get("folder") if isinstance(item.get("folder"), dict) else None
        if folder_payload:
            raw_child_count = folder_payload.get("childCount")
            child_count = int(raw_child_count) if isinstance(raw_child_count, int) else None

        report.items.append(
            OneDriveItemSummary(
                source_id=item_id,
                name=name,
                path=item_path,
                item_type=item_type,
                size=size,
                child_count=child_count,
                last_modified=last_modified,
                web_url=web_url,
            )
        )

        logging.info("discovered %s: %s size=%s", item_type, item_path, size)
        self._emit_progress(
            "item-discovered",
            item_type=item_type,
            item_path=item_path,
            item_name=name,
            item_size=size,
            depth=depth,
        )

        if item_type != "folder":
            return

        children = self.source.list_children(drive_id, item_id)
        for child in sorted(children, key=lambda value: (0 if "folder" in value else 1, str(value.get("name") or "").lower())):
            child_name = str(child.get("name") or "")
            child_path = join_onedrive_path(item_path, child_name)
            self._walk_item(drive_id, child, child_path, depth + 1, report)



class OneDriveFileCopier:
    ProgressCallback = Callable[[dict], None]

    def __init__(
        self,
        source: GraphDriveClient,
        target: GraphDriveClient,
        checkpoint: OneDriveCheckpoint,
        source_user: str,
        target_user: str,
        source_path: str = "/",
        target_path: str = "/Migrated OneDrive",
        source_site_url: str = "",
        source_drive_id: str = "",
        target_site_url: str = "",
        target_drive_id: str = "",
        copy_limit: int = 10,
        max_file_size_bytes: int = 10 * 1024 * 1024,
        upload_chunk_size_bytes: int = 10 * 1024 * 1024,
        conflict_behavior: str = "replace",
        copy_limit_scope: str = "checkpoint_source_path",
        stop_when_copy_limit_reached: bool = True,
        report_checkpoint_skips: bool = False,
        progress_callback: Optional[ProgressCallback] = None,
    ) -> None:
        self.source = source
        self.target = target
        self.checkpoint = checkpoint
        self.source_user = source_user
        self.target_user = target_user
        self.source_path = normalize_onedrive_path(source_path)
        self.target_path = normalize_onedrive_path(target_path)
        self.source_site_url = (source_site_url or "").strip()
        self.source_drive_id = (source_drive_id or "").strip()
        self.target_site_url = (target_site_url or "").strip()
        self.target_drive_id = (target_drive_id or "").strip()
        self.copy_limit = max(1, int(copy_limit or 10))
        self.max_file_size_bytes = max(1, int(max_file_size_bytes or (10 * 1024 * 1024)))
        self.upload_chunk_size_bytes = normalize_upload_chunk_size(upload_chunk_size_bytes)
        self.conflict_behavior = normalize_user_conflict_behavior(conflict_behavior)
        self.copy_limit_scope = normalize_copy_limit_scope(copy_limit_scope)
        self.stop_when_copy_limit_reached = bool(stop_when_copy_limit_reached)
        self.report_checkpoint_skips = bool(report_checkpoint_skips)
        self.prior_completed_in_scope = 0
        self._limit_stop_logged = False
        self.progress_callback = progress_callback
        self.source_drive: Optional[dict] = None
        self.target_drive: Optional[dict] = None
        self.source_root: Optional[dict] = None
        self.target_root: Optional[dict] = None
        self.files_seen = 0
        self.files_copied = 0
        self.files_skipped = 0
        self.folders_seen = 0
        self.bytes_copied = 0
        self.current_path = self.source_path

    def _emit_progress(self, event: str, **fields: object) -> None:
        if not self.progress_callback:
            return
        payload = {
            "event": event,
            "source_user": self.source_user,
            "target_user": self.target_user,
            "source_path": self.source_path,
            "target_path": self.target_path,
            "current_path": self.current_path,
            "total_files": self.files_seen,
            "completed_files": self.files_copied,
            "skipped_files": self.files_skipped,
            "total_folders": self.folders_seen,
            "total_bytes": self.bytes_copied,
        }
        payload.update(fields)
        self.progress_callback(payload)

    def copy(self) -> OneDriveCopyReport:
        logging.info(
            "starting OneDrive copy v2.1: source=%s path=%s target=%s path=%s limit=%s max_file_size=%s chunk_size=%s conflict=%s limit_scope=%s stop_at_limit=%s report_checkpoint_skips=%s",
            self.source_user,
            self.source_path,
            self.target_user,
            self.target_path,
            self.copy_limit,
            self.max_file_size_bytes,
            self.upload_chunk_size_bytes,
            self.conflict_behavior,
            self.copy_limit_scope,
            self.stop_when_copy_limit_reached,
            self.report_checkpoint_skips,
        )
        self._emit_progress("copy-start", stage="resolving-source-drive")
        self.source_drive = self.source.get_user_drive_or_site_drive(self.source_user, self.source_site_url, self.source_drive_id)
        source_drive_id = str(self.source_drive.get("id") or "")
        if not source_drive_id:
            raise OneDriveCopyError(f"source: OneDrive resolution did not return a drive id: {self.source_drive}")

        self._emit_progress("copy", stage="resolving-target-drive")
        self.target_drive = self.target.get_user_drive_or_site_drive(self.target_user, self.target_site_url, self.target_drive_id)
        target_drive_id = str(self.target_drive.get("id") or "")
        if not target_drive_id:
            raise OneDriveCopyError(f"target: OneDrive resolution did not return a drive id: {self.target_drive}")

        logging.info("resolving source path %s", self.source_path)
        self._emit_progress("copy", stage="resolving-source-path", drive_id=source_drive_id)
        self.source_root = self.source.get_drive_item_by_path(source_drive_id, self.source_path)
        source_root_id = str(self.source_root.get("id") or "")
        if not source_root_id:
            raise OneDriveCopyError(f"source: path {self.source_path} did not return an item id: {self.source_root}")

        logging.info("resolving or creating target path %s", self.target_path)
        self._emit_progress("copy", stage="resolving-target-path", drive_id=target_drive_id)
        self.target_root = self.target.ensure_folder_path(target_drive_id, self.target_path)
        target_root_id = str(self.target_root.get("id") or "")
        if not target_root_id:
            raise OneDriveCopyError(f"target: path {self.target_path} did not return an item id: {self.target_root}")

        self.checkpoint.set_source(self.source_user, self.source_drive, self.source_root, self.source_path)
        self.checkpoint.set_target(self.target_user, self.target_drive, self.target_root, self.target_path)
        self.checkpoint.set_folder_target(source_root_id, target_root_id)
        if self.copy_limit_scope == "checkpoint_source_path":
            self.prior_completed_in_scope = self.checkpoint.count_files_in_scope(self.source_path)
        else:
            self.prior_completed_in_scope = 0

        report = OneDriveCopyReport(
            source_user=self.source_user,
            target_user=self.target_user,
            source_drive_id=source_drive_id,
            target_drive_id=target_drive_id,
            source_path=self.source_path,
            target_path=self.target_path,
            started_at=time.time(),
            conflict_behavior=self.conflict_behavior,
            upload_chunk_size_bytes=self.upload_chunk_size_bytes,
            checkpoint_files_in_scope=self.prior_completed_in_scope,
            copy_limit_scope=self.copy_limit_scope,
            stop_when_copy_limit_reached=self.stop_when_copy_limit_reached,
            report_checkpoint_skips=self.report_checkpoint_skips,
        )
        self._copy_folder(source_drive_id, target_drive_id, self.source_root, self.target_root, self.source_path, self.target_path, report)
        report.completed_at = time.time()
        logging.info(
            "OneDrive copy v2 complete: copied=%s skipped=%s folders_created=%s folders_existing=%s bytes=%s small=%s large=%s",
            report.files_copied,
            report.files_skipped,
            report.folders_created,
            report.folders_existing,
            report.bytes_copied,
            report.small_files_uploaded,
            report.large_files_uploaded,
        )
        self._emit_progress("copy-complete", stage="completed", report=report.to_json_dict())
        return report

    def _skip(self, report: OneDriveCopyReport, item_path: str, reason: str, size: int = 0, category: str = "other") -> None:
        report.files_skipped += 1
        self.files_skipped = report.files_skipped
        report.skipped_by_reason[category] = int(report.skipped_by_reason.get(category, 0)) + 1
        report.skipped.append({"path": item_path, "reason": reason, "category": category, "size": size})
        if category == "copy_limit":
            report.files_limit_skipped += 1
        logging.info("skipping OneDrive item: %s category=%s reason=%s size=%s", item_path, category, reason, size)
        self._emit_progress("file-skipped", item_path=item_path, reason=reason, skip_category=category, item_size=size)

    def _mark_already_done(self, report: OneDriveCopyReport, item_path: str, size: int = 0) -> None:
        report.files_already_done += 1
        if self.report_checkpoint_skips:
            self._skip(report, item_path, "already copied in checkpoint", size, category="checkpoint")
        else:
            logging.info("already copied in checkpoint: %s size=%s", item_path, size)
            self._emit_progress("file-already-done", item_path=item_path, item_size=size)

    def _copied_count_for_limit(self, report: OneDriveCopyReport) -> int:
        if self.copy_limit_scope == "checkpoint_source_path":
            return self.prior_completed_in_scope + report.files_copied
        return report.files_copied

    def _copy_limit_reached(self, report: OneDriveCopyReport) -> bool:
        return self._copied_count_for_limit(report) >= self.copy_limit

    def _stop_for_limit(self, report: OneDriveCopyReport, item_path: str) -> None:
        report.traversal_stopped_by_limit = True
        if not self._limit_stop_logged:
            logging.info(
                "OneDrive copy limit reached; stopping traversal before creating more folders. limit=%s scope=%s count_for_limit=%s path=%s",
                self.copy_limit,
                self.copy_limit_scope,
                self._copied_count_for_limit(report),
                item_path,
            )
            self._limit_stop_logged = True
        self._emit_progress(
            "copy-limit-reached",
            stage="copy-limit-reached",
            item_path=item_path,
            copy_limit=self.copy_limit,
            copy_limit_scope=self.copy_limit_scope,
            count_for_limit=self._copied_count_for_limit(report),
        )

    def _copy_folder(
        self,
        source_drive_id: str,
        target_drive_id: str,
        source_folder: dict,
        target_folder: dict,
        source_folder_path: str,
        target_folder_path: str,
        report: OneDriveCopyReport,
    ) -> None:
        source_folder_id = str(source_folder.get("id") or "")
        if not target_folder:
            raise RuntimeError(f"target folder could not be resolved for {target_folder_path}")
        target_folder_id = str(target_folder.get("id") or "")
        if not target_folder_id:
            raise RuntimeError(f"target folder has no id for {target_folder_path}")
        self.current_path = source_folder_path
        if self.stop_when_copy_limit_reached and self._copy_limit_reached(report):
            self._stop_for_limit(report, source_folder_path)
            return
        self.folders_seen += 1
        self._emit_progress("folder-start", stage="copying-folder", item_path=source_folder_path)

        children = self.source.list_children(source_drive_id, source_folder_id)
        for child in sorted(children, key=lambda value: (0 if "folder" in value else 1, str(value.get("name") or "").lower())):
            item_type = classify_drive_item(child)
            name = str(child.get("name") or "")
            source_child_path = join_onedrive_path(source_folder_path, name)
            target_child_path = join_onedrive_path(target_folder_path, name)
            child_id = str(child.get("id") or "")
            size = int(child.get("size") or 0)
            self.current_path = source_child_path

            if self._copy_limit_reached(report):
                if self.stop_when_copy_limit_reached:
                    if item_type == "folder":
                        report.folders_pruned_after_limit += 1
                    self._stop_for_limit(report, source_child_path)
                    return
                if item_type == "file":
                    self._skip(report, source_child_path, f"copy limit reached ({self.copy_limit})", size, category="copy_limit")
                    continue

            if item_type == "folder":
                mapped = self.checkpoint.get_folder_target(child_id)
                target_child = None
                if mapped:
                    try:
                        target_child = self.target.get_json(f"/drives/{quote(target_drive_id, safe='')}/items/{quote(mapped, safe='')}?$select={DRIVEITEM_SELECT}")
                        if target_child and target_child.get("id"):
                            report.folders_existing += 1
                        else:
                            logging.info("checkpoint folder target missing or empty; resolving by path: %s", target_child_path)
                            target_child = None
                    except Exception as exc:
                        logging.info("checkpoint folder target could not be resolved; resolving by path: %s reason=%s", target_child_path, exc)
                        target_child = None

                if not target_child:
                    target_child = self.target.find_child_folder(target_drive_id, target_folder_id, name)
                    if target_child and target_child.get("id"):
                        report.folders_existing += 1
                    else:
                        logging.info("creating OneDrive folder: %s", target_child_path)
                        target_child = self.target.create_child_folder(target_drive_id, target_folder_id, name)
                        if not target_child or not target_child.get("id"):
                            raise RuntimeError(f"failed to create or resolve target folder {target_child_path}")
                        report.folders_created += 1
                    self.checkpoint.set_folder_target(child_id, str(target_child.get("id") or ""))

                self._copy_folder(source_drive_id, target_drive_id, child, target_child, source_child_path, target_child_path, report)
                continue

            if item_type != "file":
                self._skip(report, source_child_path, f"unsupported item type {item_type}", size, category="unsupported")
                continue

            self.files_seen += 1
            if self.checkpoint.is_file_done(child_id):
                self._mark_already_done(report, source_child_path, size)
                continue
            if size > self.max_file_size_bytes:
                self._skip(report, source_child_path, f"over safe size limit ({self.max_file_size_bytes} bytes)", size, category="size_limit")
                continue

            if self.conflict_behavior == "skip" and self.target.find_child_file(target_drive_id, target_folder_id, name):
                self._skip(report, source_child_path, "target file already exists and conflict behavior is skip", size, category="conflict_skip")
                continue

            upload_kind = "large" if size > SIMPLE_UPLOAD_MAX_BYTES else "small"
            logging.info(
                "copying OneDrive %s file: %s -> %s size=%s conflict=%s",
                upload_kind,
                source_child_path,
                target_child_path,
                size,
                self.conflict_behavior,
            )
            self._emit_progress("file-copying", stage="copying-file", item_path=source_child_path, item_size=size, upload_kind=upload_kind)
            data = self.source.download_file_content(source_drive_id, child_id)
            try:
                if upload_kind == "large":
                    uploaded = self.target.upload_large_file_content(
                        target_drive_id,
                        target_folder_id,
                        name,
                        data,
                        self.upload_chunk_size_bytes,
                        self.conflict_behavior,
                        progress_callback=lambda sent, total, path=source_child_path: self._emit_progress(
                            "file-upload-progress",
                            stage="uploading-large-file",
                            item_path=path,
                            bytes_uploaded=sent,
                            item_size=total,
                        ),
                    )
                    report.large_files_uploaded += 1
                else:
                    uploaded = self.target.upload_small_file_content(target_drive_id, target_folder_id, name, data, self.conflict_behavior)
                    report.small_files_uploaded += 1
            except OneDriveCopyError as exc:
                if self.conflict_behavior == "fail":
                    raise
                self._skip(report, source_child_path, f"upload failed: {exc}", size, category="upload_failed")
                continue
            target_item_id = str(uploaded.get("id") or "")
            if not target_item_id:
                raise OneDriveCopyError(f"target: upload did not return an item id for {target_child_path}: {uploaded}")
            target_name = str(uploaded.get("name") or name)
            actual_target_child_path = join_onedrive_path(target_folder_path, target_name)
            self.checkpoint.set_file_done(child_id, target_item_id, source_child_path, actual_target_child_path, size)
            report.files_copied += 1
            report.bytes_copied += size
            self.files_copied = report.files_copied
            self.bytes_copied = report.bytes_copied
            self._emit_progress("file-copied", stage="file-copied", item_path=source_child_path, target_path=actual_target_child_path, item_size=size, upload_kind=upload_kind)




SIMPLE_UPLOAD_MAX_BYTES = 4 * 1024 * 1024
VALID_CONFLICT_BEHAVIORS = {"replace", "rename", "fail", "skip"}


def normalize_conflict_behavior(value: str) -> str:
    behavior = (value or "replace").strip().lower()
    if behavior not in VALID_CONFLICT_BEHAVIORS:
        raise OneDriveCopyError(
            f"Invalid OneDrive conflict behavior: {value}. Use one of: {', '.join(sorted(VALID_CONFLICT_BEHAVIORS))}"
        )
    # Graph supports fail, rename, and replace. skip is handled by the copier before upload.
    return "fail" if behavior == "skip" else behavior


VALID_COPY_LIMIT_SCOPES = {"new_files_this_run", "checkpoint_source_path"}


def normalize_copy_limit_scope(value: str) -> str:
    scope = (value or "checkpoint_source_path").strip().lower()
    aliases = {
        "run": "new_files_this_run",
        "this_run": "new_files_this_run",
        "new": "new_files_this_run",
        "checkpoint": "checkpoint_source_path",
        "source_path": "checkpoint_source_path",
        "current_source_path": "checkpoint_source_path",
    }
    scope = aliases.get(scope, scope)
    if scope not in VALID_COPY_LIMIT_SCOPES:
        raise OneDriveCopyError(
            f"Invalid OneDrive copy limit scope: {value}. Use one of: {', '.join(sorted(VALID_COPY_LIMIT_SCOPES))}"
        )
    return scope


def normalize_user_conflict_behavior(value: str) -> str:
    behavior = (value or "replace").strip().lower()
    if behavior not in VALID_CONFLICT_BEHAVIORS:
        raise OneDriveCopyError(
            f"Invalid OneDrive conflict behavior: {value}. Use one of: {', '.join(sorted(VALID_CONFLICT_BEHAVIORS))}"
        )
    return behavior


def normalize_upload_chunk_size(value: int) -> int:
    raw = int(value or (10 * 1024 * 1024))
    minimum = 320 * 1024
    if raw < minimum:
        raw = minimum
    # OneDrive upload fragments must be a multiple of 320 KiB. Keep humans from making bad boxes.
    return max(minimum, (raw // minimum) * minimum)


SPECIAL_VERIFY_EXTENSIONS = {".loop", ".one", ".onetoc2", ".onepkg", ".url", ".lnk"}


def is_special_verify_file(path: str) -> bool:
    name = (path or "").strip().lower()
    return any(name.endswith(ext) for ext in SPECIAL_VERIFY_EXTENSIONS)


def path_in_verify_scope(source_path: str, scope_path: str) -> bool:
    scope = normalize_onedrive_path(scope_path or "/")
    path = normalize_onedrive_path(source_path or "/")
    if scope == "/":
        return True
    return path == scope or path.startswith(scope.rstrip("/") + "/")


class OneDriveVerifier:
    ProgressCallback = Callable[[dict], None]

    def __init__(
        self,
        source: GraphDriveClient,
        target: GraphDriveClient,
        checkpoint: OneDriveCheckpoint,
        source_user: str,
        target_user: str,
        source_site_url: str = "",
        source_drive_id: str = "",
        target_site_url: str = "",
        target_drive_id: str = "",
        source_path: str = "/",
        verify_scope: str = "source_path",
        ignore_special_file_size_mismatch: bool = True,
        progress_callback: Optional[ProgressCallback] = None,
    ) -> None:
        self.source = source
        self.target = target
        self.checkpoint = checkpoint
        self.source_user = source_user
        self.target_user = target_user
        self.source_site_url = (source_site_url or "").strip()
        self.source_drive_id = (source_drive_id or "").strip()
        self.target_site_url = (target_site_url or "").strip()
        self.target_drive_id = (target_drive_id or "").strip()
        self.source_path = normalize_onedrive_path(source_path or "/")
        self.verify_scope = (verify_scope or "source_path").strip().lower()
        self.ignore_special_file_size_mismatch = bool(ignore_special_file_size_mismatch)
        self.progress_callback = progress_callback

    def _emit_progress(self, event: str, **fields: object) -> None:
        if not self.progress_callback:
            return
        payload = {
            "event": event,
            "source_user": self.source_user,
            "target_user": self.target_user,
        }
        payload.update(fields)
        self.progress_callback(payload)

    def verify(self) -> OneDriveVerifyReport:
        copied_files = self.checkpoint.data.setdefault("files", {})
        logging.info("starting OneDrive verify v2: checkpoint=%s copied_files=%s scope=%s source_path=%s ignore_special_size_mismatch=%s", self.checkpoint.path, len(copied_files), self.verify_scope, self.source_path, self.ignore_special_file_size_mismatch)
        self._emit_progress("verify-start", stage="resolving-drives", files_total=len(copied_files), verify_scope=self.verify_scope)

        source_drive = self.source.get_user_drive_or_site_drive(self.source_user, self.source_site_url, self.source_drive_id)
        target_drive = self.target.get_user_drive_or_site_drive(self.target_user, self.target_site_url, self.target_drive_id)
        source_drive_id = str(source_drive.get("id") or "")
        target_drive_id = str(target_drive.get("id") or "")
        if not source_drive_id or not target_drive_id:
            raise OneDriveCopyError("OneDrive verify could not resolve source and target drive ids.")

        report = OneDriveVerifyReport(
            source_user=self.source_user,
            target_user=self.target_user,
            source_drive_id=source_drive_id,
            target_drive_id=target_drive_id,
            checkpoint=self.checkpoint.path,
            started_at=time.time(),
        )

        for source_file_id, mapping in copied_files.items():
            if not isinstance(mapping, dict):
                continue
            target_file_id = str(mapping.get("target_id") or "")
            source_path = str(mapping.get("source_path") or source_file_id)
            target_path = str(mapping.get("target_path") or target_file_id)
            expected_size = int(mapping.get("size") or 0)
            if self.verify_scope in {"source_path", "current", "current_source_path"} and not path_in_verify_scope(source_path, self.source_path):
                report.files_skipped_scope += 1
                continue
            report.files_checked += 1
            entry = {
                "source_id": source_file_id,
                "target_id": target_file_id,
                "source_path": source_path,
                "target_path": target_path,
                "expected_size": expected_size,
                "status": "pending",
                "special_file": is_special_verify_file(source_path),
            }
            self._emit_progress("verify-file", stage="checking-file", files_checked=report.files_checked, files_total=len(copied_files), item_path=source_path)

            try:
                source_item = self.source.get_drive_item(source_drive_id, source_file_id)
                source_size = int(source_item.get("size") or 0)
                entry["source_size"] = source_size
            except Exception as exc:
                report.missing_source += 1
                report.files_failed += 1
                report.hard_failures += 1
                entry["status"] = "missing_source"
                entry["error"] = str(exc)
                report.entries.append(entry)
                logging.warning("OneDrive verify missing source: %s error=%s", source_path, exc)
                self._emit_progress("verify-file-failed", stage="missing-source", item_path=source_path)
                continue

            try:
                target_item = self.target.get_drive_item(target_drive_id, target_file_id)
                target_size = int(target_item.get("size") or 0)
                entry["target_size"] = target_size
            except Exception as exc:
                report.missing_target += 1
                report.files_failed += 1
                report.hard_failures += 1
                entry["status"] = "missing_target"
                entry["error"] = str(exc)
                report.entries.append(entry)
                logging.warning("OneDrive verify missing target: %s error=%s", target_path, exc)
                self._emit_progress("verify-file-failed", stage="missing-target", item_path=target_path)
                continue

            if expected_size and (source_size != expected_size or target_size != expected_size):
                report.size_mismatches += 1
                entry["source_size"] = source_size
                entry["target_size"] = target_size
                if entry["special_file"] and self.ignore_special_file_size_mismatch:
                    report.files_warned += 1
                    report.special_file_warnings += 1
                    entry["status"] = "special_file_transformed"
                    entry["warning"] = "Special/cloud-native file changed size after upload. Existence verified, size mismatch treated as warning."
                    report.entries.append(entry)
                    logging.warning(
                        "OneDrive verify warning special file transformed: %s -> %s expected=%s source=%s target=%s",
                        source_path,
                        target_path,
                        expected_size,
                        source_size,
                        target_size,
                    )
                    self._emit_progress("verify-file-warning", stage="special-file-transformed", item_path=source_path)
                    continue
                report.files_failed += 1
                report.hard_failures += 1
                entry["status"] = "size_mismatch"
                report.entries.append(entry)
                logging.warning(
                    "OneDrive verify size mismatch: %s -> %s expected=%s source=%s target=%s",
                    source_path,
                    target_path,
                    expected_size,
                    source_size,
                    target_size,
                )
                self._emit_progress("verify-file-failed", stage="size-mismatch", item_path=source_path)
                continue

            report.files_verified += 1
            entry["source_size"] = source_size
            entry["target_size"] = target_size
            entry["status"] = "verified"
            report.entries.append(entry)
            logging.info("OneDrive verify ok: %s -> %s size=%s", source_path, target_path, target_size)
            self._emit_progress("verify-file-ok", stage="verified", item_path=source_path, files_verified=report.files_verified)

        report.completed_at = time.time()
        logging.info(
            "OneDrive verify v2 complete: checked=%s verified=%s warnings=%s failed=%s hard_failures=%s skipped_scope=%s missing_source=%s missing_target=%s size_mismatches=%s special_warnings=%s",
            report.files_checked,
            report.files_verified,
            report.files_warned,
            report.files_failed,
            report.hard_failures,
            report.files_skipped_scope,
            report.missing_source,
            report.missing_target,
            report.size_mismatches,
            report.special_file_warnings,
        )
        self._emit_progress("verify-complete", stage="completed", report=report.to_json_dict())
        return report


class OneDriveTargetValidator:
    ProgressCallback = Callable[[dict], None]

    def __init__(
        self,
        target: GraphDriveClient,
        target_user: str,
        target_path: str = "/Migrated OneDrive",
        target_site_url: str = "",
        target_drive_id: str = "",
        source_path: str = "/",
        verify_scope: str = "source_path",
        ignore_special_file_size_mismatch: bool = True,
        progress_callback: Optional[ProgressCallback] = None,
    ) -> None:
        self.target = target
        self.target_user = target_user
        self.target_path = normalize_onedrive_path(target_path or "/")
        self.target_site_url = (target_site_url or "").strip()
        self.target_drive_id = (target_drive_id or "").strip()
        self.source_path = normalize_onedrive_path(source_path or "/")
        self.verify_scope = (verify_scope or "source_path").strip().lower()
        self.ignore_special_file_size_mismatch = bool(ignore_special_file_size_mismatch)
        self.progress_callback = progress_callback

    def _emit_progress(self, event: str, **fields: object) -> None:
        if not self.progress_callback:
            return
        payload = {
            "event": event,
            "target_user": self.target_user,
            "target_path": self.target_path,
        }
        payload.update(fields)
        self.progress_callback(payload)

    def validate(self) -> OneDriveTargetValidationReport:
        logging.info("validating target OneDrive for %s", self.target_user)
        self._emit_progress("target-validation-start", stage="resolving-target-drive")
        drive = self.target.get_user_drive_or_site_drive(self.target_user, self.target_site_url, self.target_drive_id)
        drive_id = str(drive.get("id") or "")
        if not drive_id:
            raise OneDriveCopyError(f"target: target OneDrive resolution did not return a drive id: {drive}")

        logging.info("target: resolving or creating target path %s", self.target_path)
        self._emit_progress("target-validation", stage="resolving-target-path", drive_id=drive_id)
        target_root = self.target.ensure_folder_path(drive_id, self.target_path)
        target_root_id = str(target_root.get("id") or "")
        if not target_root_id:
            raise OneDriveCopyError(f"target: target path {self.target_path} did not return an item id: {target_root}")

        test_name = f"_TenantCopyValidation_{int(time.time())}"
        logging.info("target: creating and deleting validation folder %s under %s", test_name, self.target_path)
        self._emit_progress("target-validation", stage="testing-write", test_folder=test_name)
        created_id = self.target.validate_write_access(drive_id, target_root_id, test_name)

        report = OneDriveTargetValidationReport(
            target_user=self.target_user,
            target_drive_id=drive_id,
            target_drive_name=str(drive.get("name") or ""),
            target_path=self.target_path,
            target_root_item_id=target_root_id,
            test_folder_name=test_name,
            created_test_folder_id=created_id,
            deleted_test_folder=True,
            started_at=time.time(),
            completed_at=time.time(),
        )
        logging.info("target OneDrive validation complete: user=%s drive=%s path=%s", self.target_user, drive_id, self.target_path)
        self._emit_progress("target-validation-complete", report=report.to_json_dict())
        return report

def build_requests_session(use_system_trust_store: bool = False) -> requests.Session:
    session = requests.Session()
    if not use_system_trust_store:
        return session

    if truststore is None:
        raise OneDriveCopyError(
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


def encode_share_url(url: str) -> str:
    encoded = base64.urlsafe_b64encode(url.encode("utf-8")).decode("ascii").rstrip("=")
    return "u!" + encoded


def select_best_drive(drives: List[dict]) -> dict:
    preferred_names = {"documents", "shared documents", "onedrive", "documenten"}
    for drive in drives:
        if str(drive.get("name") or "").strip().lower() in preferred_names:
            return drive
    for drive in drives:
        if str(drive.get("driveType") or "").strip().lower() in {"business", "documentlibrary"}:
            return drive
    return drives[0]


def split_sharepoint_site_url(site_url: str) -> tuple[str, str]:
    value = (site_url or "").strip()
    if not value:
        raise OneDriveCopyError("Source OneDrive site URL is empty.")
    parsed = urlparse(value)
    if parsed.scheme not in {"http", "https"} or not parsed.netloc:
        raise OneDriveCopyError(f"Invalid SharePoint site URL: {site_url}")
    relative_path = parsed.path.strip("/")
    if not relative_path:
        raise OneDriveCopyError(f"SharePoint site URL does not include a site path: {site_url}")
    return parsed.netloc, relative_path


def classify_drive_item(item: dict) -> str:
    if item.get("folder") is not None:
        return "folder"
    if item.get("file") is not None:
        return "file"
    if item.get("package") is not None:
        return "package"
    return "unknown"


def normalize_onedrive_path(path: str) -> str:
    value = (path or "/").strip()
    if not value or value == ".":
        return "/"
    value = value.replace("\\", "/")
    if not value.startswith("/"):
        value = "/" + value
    while "//" in value:
        value = value.replace("//", "/")
    if len(value) > 1 and value.endswith("/"):
        value = value[:-1]
    return value


def join_onedrive_path(parent_path: str, child_name: str) -> str:
    parent = normalize_onedrive_path(parent_path)
    if parent == "/":
        return f"/{child_name}"
    return f"{parent}/{child_name}"


def encode_graph_drive_path(path: str) -> str:
    normalized = normalize_onedrive_path(path)
    if normalized == "/":
        return ""
    return "/".join(quote(part, safe="") for part in normalized.strip("/").split("/"))


def validate_settings(settings: OneDriveSettings) -> None:
    required = {
        "Source tenant ID": settings.source_auth.tenant_id,
        "Source app ID": settings.source_auth.client_id,
        "Source app secret": settings.source_auth.client_secret,
        "Source OneDrive user": settings.source_user,
        "Checkpoint file": settings.checkpoint,
    }
    missing = [name for name, value in required.items() if not value or not str(value).strip()]
    if missing:
        raise OneDriveCopyError("Missing required fields: " + ", ".join(missing))



def validate_target_settings(settings: OneDriveSettings) -> None:
    required = {
        "Target tenant ID": settings.target_auth.tenant_id if settings.target_auth else "",
        "Target app ID": settings.target_auth.client_id if settings.target_auth else "",
        "Target app secret": settings.target_auth.client_secret if settings.target_auth else "",
        "Target OneDrive user": settings.target_user,
        "Target path": settings.target_path,
    }
    missing = [name for name, value in required.items() if not value or not str(value).strip()]
    if missing:
        raise OneDriveCopyError("Missing required target fields: " + ", ".join(missing))


def run_target_validation(settings: OneDriveSettings, progress_callback: Optional[Callable[[dict], None]] = None) -> OneDriveTargetValidationReport:
    validate_target_settings(settings)
    configure_logging(settings)
    target_client = GraphDriveClient(
        settings.target_auth,
        label="target",
        use_system_trust_store=settings.use_system_trust_store,
    )
    validator = OneDriveTargetValidator(
        target=target_client,
        target_user=settings.target_user,
        target_path=settings.target_path,
        target_site_url=settings.target_site_url,
        target_drive_id=settings.target_drive_id,
        source_path=settings.source_path,
        verify_scope=settings.verify_scope,
        ignore_special_file_size_mismatch=settings.ignore_special_file_size_mismatch,
        progress_callback=progress_callback,
    )
    return validator.validate()


def validate_copy_settings(settings: OneDriveSettings) -> None:
    validate_settings(settings)
    validate_target_settings(settings)
    if int(settings.copy_limit or 0) < 1:
        raise OneDriveCopyError("OneDrive copy limit must be at least 1.")
    if int(settings.max_file_size_bytes or 0) < 1:
        raise OneDriveCopyError("OneDrive max file size must be at least 1 byte.")
    if int(settings.upload_chunk_size_bytes or 0) < 1:
        raise OneDriveCopyError("OneDrive upload chunk size must be at least 1 byte.")
    normalize_user_conflict_behavior(settings.conflict_behavior)
    normalize_copy_limit_scope(getattr(settings, "copy_limit_scope", "checkpoint_source_path"))


def run_copy(settings: OneDriveSettings, progress_callback: Optional[Callable[[dict], None]] = None) -> OneDriveCopyReport:
    validate_copy_settings(settings)
    configure_logging(settings)
    Path(settings.checkpoint).parent.mkdir(parents=True, exist_ok=True)
    source_client = GraphDriveClient(settings.source_auth, label="source", use_system_trust_store=settings.use_system_trust_store)
    target_client = GraphDriveClient(settings.target_auth, label="target", use_system_trust_store=settings.use_system_trust_store)
    checkpoint = OneDriveCheckpoint(settings.checkpoint)
    copier = OneDriveFileCopier(
        source=source_client,
        target=target_client,
        checkpoint=checkpoint,
        source_user=settings.source_user,
        target_user=settings.target_user,
        source_path=settings.source_path,
        target_path=settings.target_path,
        source_site_url=settings.source_site_url,
        source_drive_id=settings.source_drive_id,
        target_site_url=settings.target_site_url,
        target_drive_id=settings.target_drive_id,
        copy_limit=settings.copy_limit,
        max_file_size_bytes=settings.max_file_size_bytes,
        upload_chunk_size_bytes=settings.upload_chunk_size_bytes,
        conflict_behavior=settings.conflict_behavior,
        copy_limit_scope=getattr(settings, "copy_limit_scope", "checkpoint_source_path"),
        stop_when_copy_limit_reached=getattr(settings, "stop_when_copy_limit_reached", True),
        report_checkpoint_skips=getattr(settings, "report_checkpoint_skips", False),
        progress_callback=progress_callback,
    )
    return copier.copy()


def validate_verify_settings(settings: OneDriveSettings) -> None:
    validate_target_settings(settings)
    if not settings.checkpoint or not str(settings.checkpoint).strip():
        raise OneDriveCopyError("OneDrive checkpoint file is required for verify.")
    if not os.path.exists(settings.checkpoint):
        raise OneDriveCopyError(f"OneDrive checkpoint file does not exist: {settings.checkpoint}")


def run_verify(settings: OneDriveSettings, progress_callback: Optional[Callable[[dict], None]] = None) -> OneDriveVerifyReport:
    validate_verify_settings(settings)
    configure_logging(settings)
    source_client = GraphDriveClient(settings.source_auth, label="source", use_system_trust_store=settings.use_system_trust_store)
    target_client = GraphDriveClient(settings.target_auth, label="target", use_system_trust_store=settings.use_system_trust_store)
    checkpoint = OneDriveCheckpoint(settings.checkpoint)
    verifier = OneDriveVerifier(
        source=source_client,
        target=target_client,
        checkpoint=checkpoint,
        source_user=settings.source_user,
        target_user=settings.target_user,
        source_site_url=settings.source_site_url,
        source_drive_id=settings.source_drive_id,
        target_site_url=settings.target_site_url,
        target_drive_id=settings.target_drive_id,
        source_path=settings.source_path,
        verify_scope=settings.verify_scope,
        ignore_special_file_size_mismatch=settings.ignore_special_file_size_mismatch,
        progress_callback=progress_callback,
    )
    return verifier.verify()

def configure_logging(settings: OneDriveSettings) -> None:
    handlers: List[logging.Handler] = [logging.StreamHandler(sys.stdout)]
    if settings.log_file:
        Path(settings.log_file).parent.mkdir(parents=True, exist_ok=True)
        handlers.append(logging.FileHandler(settings.log_file, encoding="utf-8"))

    logging.basicConfig(
        level=logging.DEBUG if settings.verbose else logging.INFO,
        format="%(asctime)s %(levelname)s %(message)s",
        handlers=handlers,
        force=True,
    )


def run_dry_run(settings: OneDriveSettings) -> OneDriveDryRunReport:
    validate_settings(settings)
    configure_logging(settings)

    Path(settings.checkpoint).parent.mkdir(parents=True, exist_ok=True)
    dry_report_file = settings.dry_run_report_file or settings.report_file
    if dry_report_file:
        Path(dry_report_file).parent.mkdir(parents=True, exist_ok=True)

    source_client = GraphDriveClient(
        settings.source_auth,
        label="source",
        use_system_trust_store=settings.use_system_trust_store,
    )
    checkpoint = OneDriveCheckpoint(settings.checkpoint)
    copier = OneDriveCopier(
        source=source_client,
        checkpoint=checkpoint,
        source_user=settings.source_user,
        source_path=settings.source_path,
        source_site_url=settings.source_site_url,
        source_drive_id=settings.source_drive_id,
    )
    report = copier.dry_run_tree()

    dry_report_file = settings.dry_run_report_file or settings.report_file
    if dry_report_file:
        with open(dry_report_file, "w", encoding="utf-8") as handle:
            json.dump(report.to_json_dict(), handle, indent=2)
        logging.info("dry-run report saved: %s", dry_report_file)

    return report


def build_settings_from_args(args: argparse.Namespace) -> OneDriveSettings:
    return OneDriveSettings(
        source_auth=TenantAuth(
            tenant_id=args.source_tenant_id,
            client_id=args.source_client_id,
            client_secret=args.source_client_secret,
        ),
        source_user=args.source_user,
        source_path=args.source_path,
        source_site_url=args.source_site_url,
        source_drive_id=args.source_drive_id,
        target_auth=TenantAuth(
            tenant_id=args.target_tenant_id,
            client_id=args.target_client_id,
            client_secret=args.target_client_secret,
        ),
        target_user=args.target_user,
        target_path=args.target_path,
        target_site_url=args.target_site_url,
        target_drive_id=args.target_drive_id,
        checkpoint=args.checkpoint,
        log_file=args.log_file,
        report_file=args.report_file,
        dry_run_report_file=args.dry_run_report_file or args.report_file,
        copy_report_file=args.copy_report_file,
        verify_report_file=args.verify_report_file,
        verify_scope=args.verify_scope,
        ignore_special_file_size_mismatch=not args.strict_special_file_sizes,
        dry_run=args.dry_run,
        copy_limit=args.copy_limit,
        max_file_size_bytes=int(args.max_file_size_mb) * 1024 * 1024,
        upload_chunk_size_bytes=int(args.upload_chunk_size_mb) * 1024 * 1024,
        conflict_behavior=args.conflict_behavior,
        copy_limit_scope=args.copy_limit_scope,
        stop_when_copy_limit_reached=not args.keep_walking_after_copy_limit,
        report_checkpoint_skips=args.report_checkpoint_skips,
        verbose=args.verbose,
        use_system_trust_store=args.use_system_trust_store,
    )


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Dry-run discover a source user's OneDrive tree.")
    parser.add_argument("--source-tenant-id", default="", help="Source tenant ID")
    parser.add_argument("--source-client-id", default="", help="Source app/client ID")
    parser.add_argument("--source-client-secret", default="", help="Source app/client secret")
    parser.add_argument("--source-user", default="", help="Source user UPN or user ID")
    parser.add_argument("--source-path", default="/", help="Source OneDrive path to scan. Default: /")
    parser.add_argument("--source-site-url", default="", help="Optional OneDrive personal site URL, for example https://tenant-my.sharepoint.com/personal/user_domain_com")
    parser.add_argument("--source-drive-id", default="", help="Optional source OneDrive drive ID override")
    parser.add_argument("--target-tenant-id", default="", help="Target tenant ID")
    parser.add_argument("--target-client-id", default="", help="Target app/client ID")
    parser.add_argument("--target-client-secret", default="", help="Target app/client secret")
    parser.add_argument("--target-user", default="", help="Target user UPN or user ID")
    parser.add_argument("--target-path", default="/Migrated OneDrive", help="Target OneDrive path")
    parser.add_argument("--target-site-url", default="", help="Optional target OneDrive personal site URL")
    parser.add_argument("--target-drive-id", default="", help="Optional target OneDrive drive ID override")
    parser.add_argument("--copy", action="store_true", help="Run OneDrive Copy v2 instead of dry-run discovery")
    parser.add_argument("--verify", action="store_true", help="Verify files copied in the OneDrive checkpoint")
    parser.add_argument("--validate-target", action="store_true", help="Validate target OneDrive write access")
    parser.add_argument("--copy-limit", type=int, default=10, help="Maximum files to copy in OneDrive Copy v2")
    parser.add_argument("--max-file-size-mb", type=int, default=100, help="Maximum file size in MB for OneDrive copy")
    parser.add_argument("--upload-chunk-size-mb", type=int, default=10, help="Upload session chunk size in MB. Rounded down to a multiple of 320 KiB.")
    parser.add_argument("--conflict-behavior", choices=["replace", "rename", "fail", "skip"], default="replace", help="How to handle existing target files")
    parser.add_argument("--copy-limit-scope", choices=["checkpoint_source_path", "new_files_this_run"], default="checkpoint_source_path", help="Whether the copy limit includes files already completed in the checkpoint for this source path, or only new files copied in this run")
    parser.add_argument("--keep-walking-after-copy-limit", action="store_true", help="Do not stop traversal at the copy limit; keep walking and report limit skips")
    parser.add_argument("--report-checkpoint-skips", action="store_true", help="Include files already completed in the checkpoint in skipped counts and skipped details")
    parser.add_argument("--checkpoint", default=DEFAULT_CHECKPOINT, help="Path to checkpoint JSON")
    parser.add_argument("--log-file", default=DEFAULT_LOG, help="Optional log file path")
    parser.add_argument("--report-file", default=DEFAULT_DRY_RUN_REPORT, help="Optional dry-run report JSON path")
    parser.add_argument("--dry-run-report-file", default=DEFAULT_DRY_RUN_REPORT, help="Optional dry-run report JSON path")
    parser.add_argument("--copy-report-file", default=DEFAULT_COPY_REPORT, help="Optional copy report JSON path")
    parser.add_argument("--verify-report-file", default=DEFAULT_VERIFY_REPORT, help="Optional verify report JSON path")
    parser.add_argument("--verify-scope", choices=["source_path", "all"], default="source_path", help="Verify only copied files under --source-path, or all checkpoint files")
    parser.add_argument("--strict-special-file-sizes", action="store_true", help="Treat special/cloud-native file size changes as failures instead of warnings")
    parser.add_argument("--dry-run", action="store_true", default=True, help="Dry-run discovery mode. Currently always enabled.")
    parser.add_argument("--verbose", action="store_true", help="Enable debug logging")
    parser.add_argument(
        "--use-system-trust-store",
        action="store_true",
        help="Use the operating system trust store via the truststore package",
    )
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    try:
        settings = build_settings_from_args(args)
        if args.validate_target:
            report = run_target_validation(settings)
            print(json.dumps(report.to_json_dict(), indent=2))
            return 0
        if args.verify:
            report = run_verify(settings)
            if settings.verify_report_file:
                Path(settings.verify_report_file).parent.mkdir(parents=True, exist_ok=True)
                with open(settings.verify_report_file, "w", encoding="utf-8") as handle:
                    json.dump(report.to_json_dict(), handle, indent=2)
            print(json.dumps(report.to_json_dict(), indent=2))
            return 0
        if args.copy:
            report = run_copy(settings)
            if settings.copy_report_file:
                Path(settings.copy_report_file).parent.mkdir(parents=True, exist_ok=True)
                with open(settings.copy_report_file, "w", encoding="utf-8") as handle:
                    json.dump(report.to_json_dict(), handle, indent=2)
            print(json.dumps(report.to_json_dict(), indent=2))
            return 0
        report = run_dry_run(settings)
        print(json.dumps({
            "folders": report.folders,
            "files": report.files,
            "packages": report.packages,
            "unknown_items": report.unknown_items,
            "total_bytes": report.total_bytes,
            "max_depth": report.max_depth,
            "report_file": settings.dry_run_report_file or settings.report_file,
        }, indent=2))
        return 0
    except KeyboardInterrupt:
        logging.error("interrupted by user during OneDrive dry run")
        return 130
    except Exception as exc:
        logging.exception("OneDrive dry run failed: %s", exc)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
