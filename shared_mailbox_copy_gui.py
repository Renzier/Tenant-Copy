#!/usr/bin/env python3
"""
Microsoft Tenant Copy GUI.

Workloads:
- Shared Mailbox: dry run, copy, verify.
- OneDrive Files: source dry-run discovery, target validation, Copy v2 with large upload sessions, conflict behavior, and verify.

The GUI is organized as a migration console instead of a single import screen.
"""

from __future__ import annotations

import json
import logging
import queue
import threading
import time
from pathlib import Path
from typing import Callable, List, Optional, Tuple

import tkinter as tk
from tkinter import filedialog, messagebox, ttk

try:
    import keyring
    from keyring.errors import KeyringError
except ImportError:
    keyring = None

    class KeyringError(Exception):
        pass

from copy_state_paths import (
    archive_state_file,
    get_email_state_path,
    get_onedrive_state_path,
)

from shared_mailbox_copy_backend import (
    Checkpoint,
    CopySettings,
    GraphClient,
    MailboxCopier,
    TenantAuth,
    build_gui_config_payload,
    load_gui_config_payload,
    validate_settings,
)

try:
    from onedrive_copy_backend import (
        GraphDriveClient,
        OneDriveCheckpoint,
        OneDriveCopier,
        OneDriveSettings,
        OneDriveTargetValidator,
        OneDriveFileCopier,
        OneDriveVerifier,
        TenantAuth as OneDriveTenantAuth,
        validate_settings as validate_onedrive_settings,
        validate_target_settings as validate_onedrive_target_settings,
        validate_verify_settings as validate_onedrive_verify_settings,
    )
    ONEDRIVE_AVAILABLE = True
    ONEDRIVE_IMPORT_ERROR = None
except Exception as exc:
    ONEDRIVE_AVAILABLE = False
    ONEDRIVE_IMPORT_ERROR = exc

APP_TITLE = "Tenant Copy"
DEFAULT_CHECKPOINT = str(get_email_state_path())
DEFAULT_LOG = "copy.log"
DEFAULT_CONFIG = "copy_gui_config.json"
DEFAULT_ONEDRIVE_CHECKPOINT = str(get_onedrive_state_path())
DEFAULT_ONEDRIVE_LOG = "onedrive_copy.log"
DEFAULT_ONEDRIVE_DRY_RUN_REPORT = "onedrive_dry_run_report.json"
DEFAULT_ONEDRIVE_COPY_REPORT = "onedrive_copy_report.json"
DEFAULT_ONEDRIVE_VERIFY_REPORT = "onedrive_verify_report.json"
DEFAULT_ONEDRIVE_REPORT = DEFAULT_ONEDRIVE_DRY_RUN_REPORT
KEYCHAIN_SERVICE = "SharedMailboxCrossTenantCopy"
KEYCHAIN_MODE = "keychain"
INLINE_MODE = "inline"
WORKLOAD_MAILBOX = "Shared Mailbox"
WORKLOAD_ONEDRIVE = "OneDrive Files"


class QueueLogHandler(logging.Handler):
    """Thread-safe logging bridge for the Tk UI.

    The worker thread writes formatted log records into a queue. The Tk main
    thread is the only code that reads the queue and touches the Text widget.
    Marking the handler lets us avoid attaching duplicate GUI handlers across
    repeated runs, because duplicate handlers are how logs become copier creepypasta.
    """

    _tenant_copy_gui_handler = True

    def __init__(self, message_queue: "queue.Queue[str]") -> None:
        super().__init__()
        self.message_queue = message_queue

    def emit(self, record: logging.LogRecord) -> None:
        try:
            message = self.format(record)
            if not message.endswith(("\n", "\r")):
                message += "\n"
            self.message_queue.put(message)
        except Exception:
            self.handleError(record)


class MigrationWorker(threading.Thread):
    def __init__(
        self,
        steps: list[tuple[str, str, object]],
        message_queue: "queue.Queue[str]",
        done_queue: "queue.Queue[Tuple[bool, str]]",
        progress_queue: "queue.Queue[dict]",
    ) -> None:
        super().__init__(daemon=True)
        self.steps = steps
        self.message_queue = message_queue
        self.done_queue = done_queue
        self.progress_queue = progress_queue

    def _progress_callback(self, workload: str) -> Callable[[dict], None]:
        def callback(payload: dict) -> None:
            data = dict(payload)
            data["workload"] = workload
            self.progress_queue.put(data)
        return callback

    def run(self) -> None:
        root_logger = logging.getLogger()
        original_handlers = list(root_logger.handlers)
        original_level = root_logger.level
        formatter = logging.Formatter("%(asctime)s %(levelname)s %(message)s")

        # Replace the root handler list for the duration of this worker instead
        # of piling on handlers every run. Tk gets exactly one queue handler.
        queue_handler = QueueLogHandler(self.message_queue)
        queue_handler.setFormatter(formatter)
        root_logger.handlers = [queue_handler]
        root_logger.propagate = False
        root_logger.setLevel(logging.INFO)

        file_handlers: list[logging.Handler] = []
        log_files_seen: set[str] = set()
        try:
            for workload, action, settings in self.steps:
                log_file = getattr(settings, "log_file", None)
                if log_file:
                    log_key = str(Path(log_file).expanduser().resolve())
                    if log_key in log_files_seen:
                        continue
                    log_files_seen.add(log_key)
                    Path(log_file).parent.mkdir(parents=True, exist_ok=True)
                    handler = logging.FileHandler(log_file, encoding="utf-8")
                    handler.setFormatter(formatter)
                    root_logger.addHandler(handler)
                    file_handlers.append(handler)

            if any(bool(getattr(settings, "verbose", False)) for _, _, settings in self.steps):
                root_logger.setLevel(logging.DEBUG)

            for index, (workload, action, settings) in enumerate(self.steps, start=1):
                logging.info("starting step %s of %s: %s %s", index, len(self.steps), workload, action)
                if workload == WORKLOAD_MAILBOX:
                    self._run_mailbox(action, settings)
                elif workload == WORKLOAD_ONEDRIVE and action == "validate-target":
                    self._run_onedrive_target_validation(settings)
                elif workload == WORKLOAD_ONEDRIVE and action == "copy":
                    self._run_onedrive_copy(settings)
                elif workload == WORKLOAD_ONEDRIVE and action == "verify":
                    self._run_onedrive_verify(settings)
                elif workload == WORKLOAD_ONEDRIVE:
                    self._run_onedrive_discovery(settings)
                logging.info("completed step %s of %s: %s %s", index, len(self.steps), workload, action)

            self.done_queue.put((True, "Migration workflow completed."))
        except Exception as exc:
            logging.exception("migration workflow failed: %s", exc)
            self.done_queue.put((False, str(exc)))
        finally:
            for handler in file_handlers:
                try:
                    handler.close()
                except Exception:
                    pass
            root_logger.handlers = original_handlers
            root_logger.setLevel(original_level)
            root_logger.propagate = True

    def _run_mailbox(self, action: str, settings: CopySettings) -> None:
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
            progress_callback=self._progress_callback(WORKLOAD_MAILBOX),
        )
        copier.run(verify_only=settings.verify_only)

    def _run_onedrive_discovery(self, settings: "OneDriveSettings") -> None:
        if not ONEDRIVE_AVAILABLE:
            raise RuntimeError(f"OneDrive backend could not be imported: {ONEDRIVE_IMPORT_ERROR}")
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
            source_site_url=getattr(settings, "source_site_url", ""),
            source_drive_id=getattr(settings, "source_drive_id", ""),
            progress_callback=self._progress_callback(WORKLOAD_ONEDRIVE),
        )
        report = copier.dry_run_tree()
        dry_report_file = getattr(settings, "dry_run_report_file", None) or getattr(settings, "report_file", None)
        if dry_report_file:
            Path(dry_report_file).parent.mkdir(parents=True, exist_ok=True)
            with open(dry_report_file, "w", encoding="utf-8") as handle:
                json.dump(report.to_json_dict(), handle, indent=2)
            logging.info("OneDrive dry-run report saved: %s", dry_report_file)
        logging.info(
            "OneDrive discovery complete: folders=%s files=%s bytes=%s",
            report.folders,
            report.files,
            report.total_bytes,
        )

    def _run_onedrive_target_validation(self, settings: "OneDriveSettings") -> None:
        if not ONEDRIVE_AVAILABLE:
            raise RuntimeError(f"OneDrive backend could not be imported: {ONEDRIVE_IMPORT_ERROR}")
        target_client = GraphDriveClient(
            settings.target_auth,
            label="target",
            use_system_trust_store=settings.use_system_trust_store,
        )
        validator = OneDriveTargetValidator(
            target=target_client,
            target_user=settings.target_user,
            target_path=settings.target_path,
            target_site_url=getattr(settings, "target_site_url", ""),
            target_drive_id=getattr(settings, "target_drive_id", ""),
            source_path=getattr(settings, "source_path", "/"),
            verify_scope=getattr(settings, "verify_scope", "source_path"),
            ignore_special_file_size_mismatch=getattr(settings, "ignore_special_file_size_mismatch", True),
            progress_callback=self._progress_callback(WORKLOAD_ONEDRIVE),
        )
        report = validator.validate()
        logging.info(
            "OneDrive target validation complete: user=%s drive=%s path=%s test_folder_deleted=%s",
            report.target_user,
            report.target_drive_id,
            report.target_path,
            report.deleted_test_folder,
        )


    def _run_onedrive_copy(self, settings: "OneDriveSettings") -> None:
        if not ONEDRIVE_AVAILABLE:
            raise RuntimeError(f"OneDrive backend could not be imported: {ONEDRIVE_IMPORT_ERROR}")
        source_client = GraphDriveClient(
            settings.source_auth,
            label="source",
            use_system_trust_store=settings.use_system_trust_store,
        )
        target_client = GraphDriveClient(
            settings.target_auth,
            label="target",
            use_system_trust_store=settings.use_system_trust_store,
        )
        checkpoint = OneDriveCheckpoint(settings.checkpoint)
        copier = OneDriveFileCopier(
            source=source_client,
            target=target_client,
            checkpoint=checkpoint,
            source_user=settings.source_user,
            target_user=settings.target_user,
            source_path=settings.source_path,
            target_path=settings.target_path,
            source_site_url=getattr(settings, "source_site_url", ""),
            source_drive_id=getattr(settings, "source_drive_id", ""),
            target_site_url=getattr(settings, "target_site_url", ""),
            target_drive_id=getattr(settings, "target_drive_id", ""),
            copy_limit=getattr(settings, "copy_limit", 10),
            max_file_size_bytes=getattr(settings, "max_file_size_bytes", 100 * 1024 * 1024),
            upload_chunk_size_bytes=getattr(settings, "upload_chunk_size_bytes", 10 * 1024 * 1024),
            conflict_behavior=getattr(settings, "conflict_behavior", "replace"),
            copy_limit_scope=getattr(settings, "copy_limit_scope", "checkpoint_source_path"),
            stop_when_copy_limit_reached=getattr(settings, "stop_when_copy_limit_reached", True),
            report_checkpoint_skips=getattr(settings, "report_checkpoint_skips", False),
            progress_callback=self._progress_callback(WORKLOAD_ONEDRIVE),
        )
        report = copier.copy()
        copy_report_file = getattr(settings, "copy_report_file", None) or getattr(settings, "report_file", None)
        if copy_report_file:
            Path(copy_report_file).parent.mkdir(parents=True, exist_ok=True)
            with open(copy_report_file, "w", encoding="utf-8") as handle:
                json.dump(report.to_json_dict(), handle, indent=2)
            logging.info("OneDrive copy report saved: %s", copy_report_file)
        logging.info(
            "OneDrive copy complete: copied=%s skipped=%s already_done=%s limit_skipped=%s folders_created=%s folders_pruned_after_limit=%s traversal_stopped=%s bytes=%s",
            report.files_copied,
            report.files_skipped,
            getattr(report, "files_already_done", 0),
            getattr(report, "files_limit_skipped", 0),
            report.folders_created,
            getattr(report, "folders_pruned_after_limit", 0),
            getattr(report, "traversal_stopped_by_limit", False),
            report.bytes_copied,
        )


    def _run_onedrive_verify(self, settings: "OneDriveSettings") -> None:
        if not ONEDRIVE_AVAILABLE:
            raise RuntimeError(f"OneDrive backend could not be imported: {ONEDRIVE_IMPORT_ERROR}")
        source_client = GraphDriveClient(
            settings.source_auth,
            label="source",
            use_system_trust_store=settings.use_system_trust_store,
        )
        target_client = GraphDriveClient(
            settings.target_auth,
            label="target",
            use_system_trust_store=settings.use_system_trust_store,
        )
        checkpoint = OneDriveCheckpoint(settings.checkpoint)
        verifier = OneDriveVerifier(
            source=source_client,
            target=target_client,
            checkpoint=checkpoint,
            source_user=settings.source_user,
            target_user=settings.target_user,
            source_site_url=getattr(settings, "source_site_url", ""),
            source_drive_id=getattr(settings, "source_drive_id", ""),
            target_site_url=getattr(settings, "target_site_url", ""),
            target_drive_id=getattr(settings, "target_drive_id", ""),
            source_path=getattr(settings, "source_path", "/"),
            verify_scope=getattr(settings, "verify_scope", "source_path"),
            ignore_special_file_size_mismatch=getattr(settings, "ignore_special_file_size_mismatch", True),
            progress_callback=self._progress_callback(WORKLOAD_ONEDRIVE),
        )
        report = verifier.verify()
        verify_report_file = getattr(settings, "verify_report_file", None)
        if verify_report_file:
            Path(verify_report_file).parent.mkdir(parents=True, exist_ok=True)
            with open(verify_report_file, "w", encoding="utf-8") as handle:
                json.dump(report.to_json_dict(), handle, indent=2)
            logging.info("OneDrive verify report saved: %s", verify_report_file)
        logging.info(
            "OneDrive verify complete: checked=%s verified=%s warnings=%s failed=%s hard_failures=%s skipped_scope=%s missing_target=%s size_mismatches=%s",
            report.files_checked,
            report.files_verified,
            getattr(report, "files_warned", 0),
            report.files_failed,
            getattr(report, "hard_failures", report.files_failed),
            getattr(report, "files_skipped_scope", 0),
            report.missing_target,
            report.size_mismatches,
        )


class CopyGuiApp:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title(APP_TITLE)
        self.root.geometry("1180x800")
        self.root.minsize(1040, 740)

        self.message_queue: "queue.Queue[str]" = queue.Queue()
        self.done_queue: "queue.Queue[Tuple[bool, str]]" = queue.Queue()
        self.progress_queue: "queue.Queue[dict]" = queue.Queue()
        self.worker: Optional[threading.Thread] = None
        self.run_started_at: Optional[float] = None
        self.settings_window: Optional[tk.Toplevel] = None
        self.summary_vars: dict[str, tk.StringVar] = {}
        self._log_line_buffer = ""
        self._poll_after_id: Optional[str] = None

        self.vars = {
            "include_mailbox": tk.BooleanVar(value=True),
            "include_onedrive": tk.BooleanVar(value=False),
            "source_tenant_id": tk.StringVar(),
            "source_client_id": tk.StringVar(),
            "source_client_secret": tk.StringVar(),
            "target_tenant_id": tk.StringVar(),
            "target_client_id": tk.StringVar(),
            "target_client_secret": tk.StringVar(),
            "source_mailbox": tk.StringVar(),
            "target_mailbox": tk.StringVar(),
            "checkpoint": tk.StringVar(value=str(get_email_state_path())),
            "log_file": tk.StringVar(value=str(Path.cwd() / DEFAULT_LOG)),
            "config_file": tk.StringVar(value=str(Path.cwd() / DEFAULT_CONFIG)),
            "onedrive_source_user": tk.StringVar(),
            "onedrive_target_user": tk.StringVar(),
            "onedrive_source_path": tk.StringVar(value="/"),
            "onedrive_source_site_url": tk.StringVar(),
            "onedrive_source_drive_id": tk.StringVar(),
            "onedrive_target_path": tk.StringVar(value="/Migrated OneDrive"),
            "onedrive_target_site_url": tk.StringVar(),
            "onedrive_target_drive_id": tk.StringVar(),
            "onedrive_checkpoint": tk.StringVar(value=str(get_onedrive_state_path())),
            "onedrive_log_file": tk.StringVar(value=str(Path.cwd() / DEFAULT_ONEDRIVE_LOG)),
            "onedrive_report_file": tk.StringVar(value=str(Path.cwd() / DEFAULT_ONEDRIVE_DRY_RUN_REPORT)),
            "onedrive_dry_run_report_file": tk.StringVar(value=str(Path.cwd() / DEFAULT_ONEDRIVE_DRY_RUN_REPORT)),
            "onedrive_copy_report_file": tk.StringVar(value=str(Path.cwd() / DEFAULT_ONEDRIVE_COPY_REPORT)),
            "onedrive_verify_report_file": tk.StringVar(value=str(Path.cwd() / DEFAULT_ONEDRIVE_VERIFY_REPORT)),
            "onedrive_verify_scope": tk.StringVar(value="source_path"),
            "onedrive_ignore_special_size_mismatch": tk.BooleanVar(value=True),
            "onedrive_copy_limit": tk.StringVar(value="10"),
            "onedrive_max_file_size_mb": tk.StringVar(value="100"),
            "onedrive_upload_chunk_size_mb": tk.StringVar(value="10"),
            "onedrive_conflict_behavior": tk.StringVar(value="replace"),
            "onedrive_copy_limit_scope": tk.StringVar(value="checkpoint_source_path"),
            "onedrive_stop_when_copy_limit_reached": tk.BooleanVar(value=True),
            "onedrive_report_checkpoint_skips": tk.BooleanVar(value=False),
            "verbose": tk.BooleanVar(value=False),
            "save_secrets": tk.BooleanVar(value=False),
            "use_system_trust_store": tk.BooleanVar(value=True),
            "store_secrets_in_keychain": tk.BooleanVar(value=True),
        }

        self.status_var = tk.StringVar(value="Ready.")
        self.elapsed_var = tk.StringVar(value="Elapsed: 00:00")
        self.mailbox_progress_var = tk.StringVar(value="Email: idle")
        self.onedrive_progress_var = tk.StringVar(value="OneDrive: idle")
        self.current_item_var = tk.StringVar(value="Current: (idle)")

        for var in self.vars.values():
            try:
                var.trace_add("write", lambda *_: self._on_settings_changed())
            except Exception:
                pass

        self._configure_theme()
        self._build_ui()
        self._position_root_near_pointer()
        self._load_config_if_present(silent=True)
        self._on_settings_changed()
        self._schedule_poll()

    def _position_root_near_pointer(self) -> None:
        """Open the main window near the monitor/workspace where the pointer is.

        Tk does not expose perfect multi-monitor placement on every platform, so
        this centers around the current pointer and clamps to the reported screen.
        It beats shoving the app into the lower-left corner like a lost NPC.
        """
        try:
            self.root.update_idletasks()
            width = max(self.root.winfo_width(), 1180)
            height = max(self.root.winfo_height(), 800)
            pointer_x, pointer_y = self.root.winfo_pointerxy()
            screen_w = max(self.root.winfo_screenwidth(), width)
            screen_h = max(self.root.winfo_screenheight(), height)
            x = int(pointer_x - (width / 2))
            y = int(pointer_y - (height / 2))
            x = max(20, min(x, screen_w - width - 20))
            y = max(20, min(y, screen_h - height - 60))
            self.root.geometry(f"{width}x{height}+{x}+{y}")
        except Exception:
            pass

    def _center_window_over_parent(self, win: tk.Toplevel, parent: Optional[tk.Misc] = None) -> None:
        try:
            parent = parent or self.root
            win.update_idletasks()
            parent.update_idletasks()
            width = win.winfo_width()
            height = win.winfo_height()
            px = parent.winfo_rootx()
            py = parent.winfo_rooty()
            pw = parent.winfo_width()
            ph = parent.winfo_height()
            x = px + max(0, int((pw - width) / 2))
            y = py + max(0, int((ph - height) / 2))
            win.geometry(f"+{x}+{y}")
        except Exception:
            pass

    def _dialog_parent(self) -> tk.Misc:
        try:
            if self.settings_window and self.settings_window.winfo_exists():
                return self.settings_window
        except Exception:
            pass
        return self.root

    def _app_dialog(self, title: str, message: str, *, kind: str = "info", buttons: tuple[str, ...] = ("OK",), phrase: str = "") -> object:
        parent = self._dialog_parent()
        win = tk.Toplevel(parent)
        win.title(title)
        win.transient(parent)
        win.resizable(False, False)
        try:
            win.configure(bg=self.colors["bg"])
        except Exception:
            pass

        result: dict[str, object] = {"value": None}
        body = ttk.Frame(win, padding=18)
        body.grid(row=0, column=0, sticky="nsew")
        body.columnconfigure(0, weight=1)

        accent = self.colors.get("accent", "#13c8f2")
        danger = "#ff8a80"
        title_color = danger if kind == "danger" else accent
        ttk.Label(body, text=title, font=("Segoe UI", 13, "bold"), foreground=title_color).grid(row=0, column=0, sticky="w")
        ttk.Label(body, text=message, wraplength=660, justify="left").grid(row=1, column=0, sticky="ew", pady=(12, 12))

        entry_var = tk.StringVar()
        entry: Optional[ttk.Entry] = None
        if phrase:
            ttk.Label(body, text=f"Type {phrase} to continue.", foreground=self.colors.get("muted", "#8eb3c3")).grid(row=2, column=0, sticky="w", pady=(0, 6))
            entry = ttk.Entry(body, textvariable=entry_var, width=64)
            entry.grid(row=3, column=0, sticky="ew", pady=(0, 14))

        button_row = ttk.Frame(body)
        button_row.grid(row=4, column=0, sticky="e", pady=(4, 0))

        def close(value: object) -> None:
            result["value"] = value
            try:
                win.grab_release()
            except Exception:
                pass
            win.destroy()

        def ok_action() -> None:
            if phrase:
                close(entry_var.get())
            else:
                close(True)

        for idx, button in enumerate(buttons):
            command = ok_action if button == "OK" else (lambda value=button: close(value))
            ttk.Button(button_row, text=button, command=command).grid(row=0, column=idx, padx=(8, 0))

        win.bind("<Escape>", lambda _event: close(False if not phrase else ""))
        win.protocol("WM_DELETE_WINDOW", lambda: close(False if not phrase else ""))
        if entry is not None:
            entry.bind("<Return>", lambda _event: ok_action())

        self._center_window_over_parent(win, parent)
        try:
            win.grab_set()
            win.focus_force()
            if entry is not None:
                entry.focus_set()
            else:
                win.focus_set()
        except Exception:
            pass
        self.root.wait_window(win)
        return result["value"]

    def _show_app_message(self, title: str, message: str, *, kind: str = "info") -> None:
        self._app_dialog(title, message, kind=kind, buttons=("OK",))

    def _ask_app_yes_no(self, title: str, message: str, *, kind: str = "info") -> bool:
        return self._app_dialog(title, message, kind=kind, buttons=("OK", "Cancel")) is True

    def _ask_app_phrase(self, title: str, message: str, phrase: str) -> str:
        value = self._app_dialog(title, message, kind="danger", buttons=("OK", "Cancel"), phrase=phrase)
        return str(value or "")

    def _configure_theme(self) -> None:
        self.colors = {
            "bg": "#06111c",
            "panel": "#0b1a28",
            "panel2": "#102338",
            "border": "#24425d",
            "text": "#d8edf7",
            "muted": "#8eb3c3",
            "accent": "#13c8f2",
            "entry": "#071622",
        }
        self.root.configure(bg=self.colors["bg"])
        style = ttk.Style(self.root)
        try:
            style.theme_use("clam")
        except Exception:
            pass
        style.configure(".", background=self.colors["bg"], foreground=self.colors["text"], fieldbackground=self.colors["entry"], bordercolor=self.colors["border"], lightcolor=self.colors["border"], darkcolor=self.colors["border"], troughcolor=self.colors["panel"])
        style.configure("TFrame", background=self.colors["bg"])
        style.configure("TLabelframe", background=self.colors["panel"], bordercolor=self.colors["border"], relief="solid")
        style.configure("TLabelframe.Label", background=self.colors["panel"], foreground=self.colors["accent"], font=("Segoe UI", 10, "bold"))
        style.configure("TLabel", background=self.colors["bg"], foreground=self.colors["text"])
        style.configure("TButton", background=self.colors["panel2"], foreground=self.colors["text"], bordercolor=self.colors["border"], focusthickness=1, focuscolor=self.colors["accent"], padding=(12, 7))
        style.map("TButton", background=[("active", "#17324c"), ("disabled", "#0a1622")], foreground=[("disabled", "#577083")])
        style.configure("TEntry", fieldbackground=self.colors["entry"], foreground=self.colors["text"], insertcolor=self.colors["text"], bordercolor=self.colors["border"], lightcolor=self.colors["accent"], darkcolor=self.colors["border"], padding=5)
        style.configure("TCombobox", fieldbackground=self.colors["entry"], background=self.colors["entry"], foreground=self.colors["text"], arrowcolor=self.colors["accent"], bordercolor=self.colors["border"], padding=5)
        style.configure("Readable.TCombobox", fieldbackground=self.colors["entry"], background=self.colors["entry"], foreground=self.colors["text"], arrowcolor=self.colors["accent"], bordercolor=self.colors["accent"], padding=5)
        style.map("TCombobox", fieldbackground=[("readonly", self.colors["entry"]), ("!disabled", self.colors["entry"]), ("disabled", "#0a1622")], background=[("readonly", self.colors["entry"]), ("active", self.colors["panel2"])], foreground=[("readonly", self.colors["text"]), ("!disabled", self.colors["text"]), ("disabled", "#577083")], selectbackground=[("readonly", self.colors["panel2"]), ("!disabled", self.colors["panel2"])], selectforeground=[("readonly", self.colors["text"]), ("!disabled", self.colors["text"])])
        style.map("Readable.TCombobox", fieldbackground=[("readonly", self.colors["entry"]), ("!disabled", self.colors["entry"]), ("disabled", "#0a1622")], background=[("readonly", self.colors["entry"]), ("active", self.colors["panel2"])], foreground=[("readonly", self.colors["text"]), ("!disabled", self.colors["text"]), ("disabled", "#577083")], selectbackground=[("readonly", self.colors["panel2"]), ("!disabled", self.colors["panel2"])], selectforeground=[("readonly", self.colors["text"]), ("!disabled", self.colors["text"])])
        self.root.option_add("*TCombobox*Listbox.background", self.colors["entry"])
        self.root.option_add("*TCombobox*Listbox.foreground", self.colors["text"])
        self.root.option_add("*TCombobox*Listbox.selectBackground", self.colors["accent"])
        self.root.option_add("*TCombobox*Listbox.selectForeground", "#00131d")
        self.root.option_add("*TCombobox*Listbox.font", "Segoe UI 10")
        style.configure("TCheckbutton", background=self.colors["bg"], foreground=self.colors["text"], focuscolor=self.colors["accent"])
        style.map("TCheckbutton", background=[("active", self.colors["bg"])])
        style.configure("TNotebook", background=self.colors["bg"], bordercolor=self.colors["border"])
        style.configure("TNotebook.Tab", background=self.colors["panel2"], foreground=self.colors["text"], padding=(14, 7))
        style.map("TNotebook.Tab", background=[("selected", self.colors["panel"])], foreground=[("selected", self.colors["accent"])])

    def _build_ui(self) -> None:
        outer = ttk.Frame(self.root, padding=12)
        outer.pack(fill="both", expand=True)
        outer.columnconfigure(0, weight=1)
        outer.rowconfigure(2, weight=1)

        header = ttk.Frame(outer)
        header.grid(row=0, column=0, sticky="ew", pady=(0, 10))
        header.columnconfigure(0, weight=1)
        title = ttk.Label(header, text=APP_TITLE, font=("Segoe UI", 20, "bold"), foreground=self.colors["accent"])
        title.grid(row=0, column=0, sticky="w")
        ttk.Label(header, text="Microsoft 365 migration console", foreground=self.colors["muted"]).grid(row=1, column=0, sticky="w", pady=(2, 0))
        ttk.Button(header, text="Settings", command=self.open_settings).grid(row=0, column=1, sticky="e")

        summary = ttk.LabelFrame(outer, text="Migration Plan", padding=10)
        summary.grid(row=1, column=0, sticky="ew", pady=(0, 10))
        for col in (1, 3):
            summary.columnconfigure(col, weight=1)

        self.summary_vars = {
            "workloads": tk.StringVar(),
            "source_tenant": tk.StringVar(),
            "target_tenant": tk.StringVar(),
            "mailbox_pair": tk.StringVar(),
            "onedrive_pair": tk.StringVar(),
            "checkpoints": tk.StringVar(),
            "logs": tk.StringVar(),
            "secrets": tk.StringVar(),
            "trust": tk.StringVar(),
            "onedrive_status": tk.StringVar(),
        }
        rows = [
            ("Workloads", "workloads", "Secrets", "secrets"),
            ("Source tenant", "source_tenant", "Target tenant", "target_tenant"),
            ("Email", "mailbox_pair", "OneDrive", "onedrive_pair"),
            ("Checkpoints", "checkpoints", "Logs", "logs"),
            ("Trust store", "trust", "OneDrive engine", "onedrive_status"),
        ]
        for row, (label1, key1, label2, key2) in enumerate(rows):
            ttk.Label(summary, text=label1).grid(row=row, column=0, sticky="w", padx=(0, 8), pady=3)
            ttk.Label(summary, textvariable=self.summary_vars[key1]).grid(row=row, column=1, sticky="ew", padx=(0, 20), pady=3)
            ttk.Label(summary, text=label2).grid(row=row, column=2, sticky="w", padx=(0, 8), pady=3)
            ttk.Label(summary, textvariable=self.summary_vars[key2]).grid(row=row, column=3, sticky="ew", pady=3)

        actions = ttk.LabelFrame(outer, text="Actions", padding=10)
        actions.grid(row=2, column=0, sticky="nsew")
        actions.columnconfigure(0, weight=1)
        actions.rowconfigure(2, weight=1)

        button_row = ttk.Frame(actions)
        button_row.grid(row=0, column=0, sticky="ew", pady=(0, 10))
        button_row.columnconfigure(7, weight=1)
        self.btn_dry_run = ttk.Button(button_row, text="Dry Run Selected", command=lambda: self.start_run("dry"))
        self.btn_validate_target = ttk.Button(button_row, text="Validate Target OneDrive", command=lambda: self.start_run("validate-target"))
        self.btn_migrate = ttk.Button(button_row, text="Run Migration", command=lambda: self.start_run("copy"))
        self.btn_verify = ttk.Button(button_row, text="Verify Email", command=lambda: self.start_run("verify"))
        self.btn_verify_onedrive = ttk.Button(button_row, text="Verify OneDrive", command=lambda: self.start_run("verify-onedrive"))
        self.btn_clear_log = ttk.Button(button_row, text="Clear Log", command=self.clear_log)
        self.btn_settings = ttk.Button(button_row, text="Settings", command=self.open_settings)
        self.btn_dry_run.grid(row=0, column=0, padx=(0, 8))
        self.btn_validate_target.grid(row=0, column=1, padx=(0, 8))
        self.btn_migrate.grid(row=0, column=2, padx=(0, 8))
        self.btn_verify.grid(row=0, column=3, padx=(0, 8))
        self.btn_verify_onedrive.grid(row=0, column=4, padx=(0, 8))
        self.btn_clear_log.grid(row=0, column=5, padx=(0, 8))
        self.btn_settings.grid(row=0, column=6, padx=(0, 8))

        progress_frame = ttk.Frame(actions)
        progress_frame.grid(row=1, column=0, sticky="ew", pady=(0, 10))
        progress_frame.columnconfigure(3, weight=1)
        ttk.Label(progress_frame, textvariable=self.elapsed_var).grid(row=0, column=0, sticky="w", padx=(0, 18))
        ttk.Label(progress_frame, textvariable=self.mailbox_progress_var).grid(row=0, column=1, sticky="w", padx=(0, 18))
        ttk.Label(progress_frame, textvariable=self.onedrive_progress_var).grid(row=0, column=2, sticky="w", padx=(0, 18))
        ttk.Label(progress_frame, textvariable=self.current_item_var).grid(row=1, column=0, columnspan=4, sticky="w", pady=(4, 0))

        self.log_text = tk.Text(actions, wrap="none", height=24, font=("Consolas", 10), bg=self.colors["entry"], fg=self.colors["text"], insertbackground=self.colors["text"], relief="flat", highlightthickness=1, highlightbackground=self.colors["border"], highlightcolor=self.colors["accent"], undo=False)
        self.log_text.grid(row=2, column=0, sticky="nsew")
        scroll = ttk.Scrollbar(actions, orient="vertical", command=self.log_text.yview)
        scroll.grid(row=2, column=1, sticky="ns")
        hscroll = ttk.Scrollbar(actions, orient="horizontal", command=self.log_text.xview)
        hscroll.grid(row=3, column=0, sticky="ew")
        self.log_text.configure(yscrollcommand=scroll.set, xscrollcommand=hscroll.set)

        ttk.Label(outer, textvariable=self.status_var, relief="sunken", anchor="w").grid(row=3, column=0, sticky="ew", pady=(10, 0))

    def open_settings(self) -> None:
        if self.settings_window and self.settings_window.winfo_exists():
            self.settings_window.lift()
            self.settings_window.focus_force()
            return
        win = tk.Toplevel(self.root)
        self.settings_window = win
        win.title("Migration Settings")
        win.geometry("980x680")
        win.minsize(880, 620)
        win.transient(self.root)
        try:
            win.configure(bg=self.colors["bg"])
        except Exception:
            pass

        container = ttk.Frame(win, padding=12)
        container.pack(fill="both", expand=True)
        container.columnconfigure(0, weight=1)
        container.rowconfigure(0, weight=1)

        notebook = ttk.Notebook(container)
        notebook.grid(row=0, column=0, sticky="nsew")

        tenants_tab = ttk.Frame(notebook, padding=10)
        workloads_tab = ttk.Frame(notebook, padding=10)
        email_tab = ttk.Frame(notebook, padding=10)
        onedrive_tab = ttk.Frame(notebook, padding=10)
        files_tab = ttk.Frame(notebook, padding=10)
        options_tab = ttk.Frame(notebook, padding=10)
        notebook.add(workloads_tab, text="Workloads")
        notebook.add(tenants_tab, text="Tenants")
        notebook.add(email_tab, text="Email")
        notebook.add(onedrive_tab, text="OneDrive")
        notebook.add(files_tab, text="Files")
        notebook.add(options_tab, text="Options")

        self._build_workloads_tab(workloads_tab)
        self._build_tenants_tab(tenants_tab)
        self._build_email_tab(email_tab)
        self._build_onedrive_tab(onedrive_tab)
        self._build_files_tab(files_tab)
        self._build_options_tab(options_tab)

        footer = ttk.Frame(container)
        footer.grid(row=1, column=0, sticky="ew", pady=(10, 0))
        footer.columnconfigure(5, weight=1)
        ttk.Button(footer, text="Save Config", command=self.save_config).grid(row=0, column=0, padx=(0, 8))
        ttk.Button(footer, text="Load Config", command=lambda: self._load_config_if_present(silent=False, prompt=True)).grid(row=0, column=1, padx=(0, 8))
        ttk.Button(footer, text="Clear Keychain Secrets", command=self.clear_keychain_secrets).grid(row=0, column=2, padx=(0, 8))
        ttk.Button(footer, text="Clear Email State", command=self.clear_email_state).grid(row=0, column=3, padx=(0, 8))
        ttk.Button(footer, text="Clear OneDrive State", command=self.clear_onedrive_state).grid(row=0, column=4, padx=(0, 8))
        ttk.Button(footer, text="Close", command=win.destroy).grid(row=0, column=6, sticky="e")
        self._center_window_over_parent(win, self.root)
        try:
            win.lift(self.root)
            win.focus_force()
        except Exception:
            pass

    def _build_workloads_tab(self, parent: ttk.Frame) -> None:
        parent.columnconfigure(0, weight=1)
        box = ttk.LabelFrame(parent, text="Migration Workloads", padding=12)
        box.grid(row=0, column=0, sticky="ew")
        ttk.Checkbutton(box, text="Shared Mailbox email", variable=self.vars["include_mailbox"]).grid(row=0, column=0, sticky="w", pady=4)
        ttk.Checkbutton(box, text="OneDrive files", variable=self.vars["include_onedrive"]).grid(row=1, column=0, sticky="w", pady=4)
        ttk.Label(
            box,
            text="OneDrive supports discovery, target validation, Copy v2, and verify. Copy v2.1 creates folders, uploads small and large files, checkpoints each completed file, and stops folder traversal cleanly when the configured limit is reached.",
        ).grid(row=2, column=0, sticky="w", pady=(10, 0))

    def _build_tenants_tab(self, parent: ttk.Frame) -> None:
        parent.columnconfigure(0, weight=1)
        parent.columnconfigure(1, weight=1)
        self._build_tenant_frame(parent, 0, "Source Tenant", "source_tenant_id", "source_client_id", "source_client_secret")
        self._build_tenant_frame(parent, 1, "Target Tenant", "target_tenant_id", "target_client_id", "target_client_secret")

    def _build_tenant_frame(self, parent: ttk.Widget, column: int, heading: str, tenant_var: str, client_var: str, secret_var: str) -> None:
        frame = ttk.LabelFrame(parent, text=heading, padding=10)
        frame.grid(row=0, column=column, sticky="nsew", padx=(0, 8) if column == 0 else (8, 0), pady=(0, 8))
        frame.columnconfigure(1, weight=1)
        self._labeled_entry(frame, "Tenant ID", tenant_var, 0, 0)
        self._labeled_entry(frame, "App ID", client_var, 1, 0)
        self._labeled_entry(frame, "App Secret", secret_var, 2, 0, show="*")

    def _build_email_tab(self, parent: ttk.Frame) -> None:
        parent.columnconfigure(1, weight=1)
        parent.columnconfigure(3, weight=1)
        email_box = ttk.LabelFrame(parent, text="Shared Mailbox Mapping", padding=10)
        email_box.grid(row=0, column=0, columnspan=4, sticky="ew")
        email_box.columnconfigure(1, weight=1)
        email_box.columnconfigure(3, weight=1)
        self._labeled_entry(email_box, "Source mailbox", "source_mailbox", 0, 0)
        self._labeled_entry(email_box, "Target mailbox", "target_mailbox", 0, 2)
        ttk.Label(email_box, text="Used for shared mailbox dry run, copy, and verify.").grid(row=1, column=0, columnspan=4, sticky="w", pady=(10, 0))

    def _readable_combobox(self, parent: tk.Widget, var_name: str, values: tuple[str, ...], width: int = 18) -> ttk.Combobox:
        combo = ttk.Combobox(
            parent,
            textvariable=self.vars[var_name],
            values=values,
            state="normal",
            width=width,
            style="Readable.TCombobox",
        )
        combo.bind("<FocusIn>", lambda _event, c=combo: c.selection_clear(), add="+")
        combo.bind("<<ComboboxSelected>>", lambda _event, c=combo: c.selection_clear(), add="+")
        return combo

    def _build_onedrive_tab(self, parent: ttk.Frame) -> None:
        parent.columnconfigure(1, weight=1)
        parent.columnconfigure(3, weight=1)
        od_box = ttk.LabelFrame(parent, text="OneDrive Mapping", padding=10)
        od_box.grid(row=0, column=0, columnspan=4, sticky="ew")
        od_box.columnconfigure(1, weight=1)
        od_box.columnconfigure(3, weight=1)
        self._labeled_entry(od_box, "Source user", "onedrive_source_user", 0, 0)
        self._labeled_entry(od_box, "Target user", "onedrive_target_user", 0, 2)
        self._labeled_entry(od_box, "Source path", "onedrive_source_path", 1, 0)
        self._labeled_entry(od_box, "Target path", "onedrive_target_path", 1, 2)
        ttk.Label(od_box, text="Source OneDrive site URL").grid(row=2, column=0, sticky="w", padx=(0, 6), pady=4)
        ttk.Entry(od_box, textvariable=self.vars["onedrive_source_site_url"]).grid(row=2, column=1, columnspan=3, sticky="ew", padx=(0, 12), pady=4)
        ttk.Label(od_box, text="Source drive ID override").grid(row=3, column=0, sticky="w", padx=(0, 6), pady=4)
        ttk.Entry(od_box, textvariable=self.vars["onedrive_source_drive_id"]).grid(row=3, column=1, columnspan=3, sticky="ew", padx=(0, 12), pady=4)
        ttk.Label(od_box, text="Target OneDrive site URL").grid(row=4, column=0, sticky="w", padx=(0, 6), pady=4)
        ttk.Entry(od_box, textvariable=self.vars["onedrive_target_site_url"]).grid(row=4, column=1, columnspan=3, sticky="ew", padx=(0, 12), pady=4)
        ttk.Label(od_box, text="Target drive ID override").grid(row=5, column=0, sticky="w", padx=(0, 6), pady=4)
        ttk.Entry(od_box, textvariable=self.vars["onedrive_target_drive_id"]).grid(row=5, column=1, columnspan=3, sticky="ew", padx=(0, 12), pady=4)
        limits_box = ttk.LabelFrame(od_box, text="Copy v2 Limits and Upload Behavior", padding=8)
        limits_box.grid(row=6, column=0, columnspan=4, sticky="ew", pady=(10, 0))
        limits_box.columnconfigure(1, weight=1)
        limits_box.columnconfigure(3, weight=1)
        self._labeled_entry(limits_box, "Max files to copy", "onedrive_copy_limit", 0, 0)
        self._labeled_entry(limits_box, "Max file size MB", "onedrive_max_file_size_mb", 0, 2)
        self._labeled_entry(limits_box, "Upload chunk MB", "onedrive_upload_chunk_size_mb", 1, 0)
        ttk.Label(limits_box, text="Conflict behavior").grid(row=1, column=2, sticky="w", padx=(0, 6), pady=4)
        self._readable_combobox(
            limits_box,
            "onedrive_conflict_behavior",
            ("replace", "rename", "skip", "fail"),
            width=12,
        ).grid(row=1, column=3, sticky="ew", padx=(0, 12), pady=4)
        ttk.Label(limits_box, text="Copy limit scope").grid(row=2, column=0, sticky="w", padx=(0, 6), pady=4)
        self._readable_combobox(
            limits_box,
            "onedrive_copy_limit_scope",
            ("checkpoint_source_path", "new_files_this_run"),
            width=24,
        ).grid(row=2, column=1, sticky="ew", padx=(0, 12), pady=4)
        ttk.Checkbutton(
            limits_box,
            text="Stop walking when limit is reached",
            variable=self.vars["onedrive_stop_when_copy_limit_reached"],
        ).grid(row=2, column=2, columnspan=2, sticky="w", pady=4)
        ttk.Checkbutton(
            limits_box,
            text="Report checkpointed files as skips",
            variable=self.vars["onedrive_report_checkpoint_skips"],
        ).grid(row=3, column=0, columnspan=4, sticky="w", pady=4)
        ttk.Label(
            limits_box,
            text="v2.1 default: checkpoint_source_path counts already-copied files under the current source path toward the limit, then stops before creating more folders.",
            foreground=self.colors["muted"],
        ).grid(row=4, column=0, columnspan=4, sticky="w", pady=(4, 0))
        verify_box = ttk.LabelFrame(od_box, text="Verify v2 Options", padding=8)
        verify_box.grid(row=7, column=0, columnspan=4, sticky="ew", pady=(10, 0))
        verify_box.columnconfigure(1, weight=1)
        ttk.Label(verify_box, text="Verify scope").grid(row=0, column=0, sticky="w", padx=(0, 6), pady=4)
        self._readable_combobox(
            verify_box,
            "onedrive_verify_scope",
            ("source_path", "all"),
            width=18,
        ).grid(row=0, column=1, sticky="w", padx=(0, 12), pady=4)
        ttk.Checkbutton(
            verify_box,
            text="Treat special/cloud-native file size changes as warnings",
            variable=self.vars["onedrive_ignore_special_size_mismatch"],
        ).grid(row=1, column=0, columnspan=4, sticky="w", pady=4)
        ttk.Label(
            od_box,
            text="Target validation creates the target path if missing, creates a temporary validation folder, then deletes it. Copy v2.1 skips packages/special items and files over the safe-size limit.",
        ).grid(row=8, column=0, columnspan=4, sticky="w", pady=(10, 0))
        ttk.Label(od_box, text="Path examples: / or /Documents or /Documents/Projects. Site URL example: https://tenant-my.sharepoint.com/personal/user_domain_com. Drive ID overrides are optional.").grid(row=9, column=0, columnspan=4, sticky="w", pady=(4, 0))

    def _build_files_tab(self, parent: ttk.Frame) -> None:
        parent.columnconfigure(0, weight=1)
        mailbox_files = ttk.LabelFrame(parent, text="Shared Mailbox Files", padding=10)
        mailbox_files.grid(row=0, column=0, sticky="ew", pady=(0, 10))
        mailbox_files.columnconfigure(1, weight=1)
        self._file_row(mailbox_files, "Checkpoint JSON", "checkpoint", 0, save=True)
        self._file_row(mailbox_files, "Log file", "log_file", 1, save=True)

        onedrive_files = ttk.LabelFrame(parent, text="OneDrive Files", padding=10)
        onedrive_files.grid(row=1, column=0, sticky="ew", pady=(0, 10))
        onedrive_files.columnconfigure(1, weight=1)
        self._file_row(onedrive_files, "Checkpoint JSON", "onedrive_checkpoint", 0, save=True)
        self._file_row(onedrive_files, "Log file", "onedrive_log_file", 1, save=True)
        self._file_row(onedrive_files, "Dry-run report", "onedrive_dry_run_report_file", 2, save=True)
        self._file_row(onedrive_files, "Copy report", "onedrive_copy_report_file", 3, save=True)
        self._file_row(onedrive_files, "Verify report", "onedrive_verify_report_file", 4, save=True)

        config_files = ttk.LabelFrame(parent, text="GUI Config", padding=10)
        config_files.grid(row=2, column=0, sticky="ew")
        config_files.columnconfigure(1, weight=1)
        self._file_row(config_files, "GUI config", "config_file", 0, save=True)

    def _build_options_tab(self, parent: ttk.Frame) -> None:
        parent.columnconfigure(0, weight=1)
        ttk.Checkbutton(parent, text="Verbose logging", variable=self.vars["verbose"]).grid(row=0, column=0, sticky="w", pady=4)
        ttk.Checkbutton(parent, text="Store app secrets in macOS Keychain", variable=self.vars["store_secrets_in_keychain"]).grid(row=1, column=0, sticky="w", pady=4)
        ttk.Checkbutton(parent, text="Save secrets in GUI config (legacy, less secure)", variable=self.vars["save_secrets"]).grid(row=2, column=0, sticky="w", pady=4)
        ttk.Checkbutton(parent, text="Use system trust store (recommended for macOS)", variable=self.vars["use_system_trust_store"]).grid(row=3, column=0, sticky="w", pady=4)
        ttk.Label(parent, text="Keychain is the sane default. Saving secrets in JSON is there for compatibility, not glory.").grid(row=4, column=0, sticky="w", pady=(14, 0))

    def _labeled_entry(self, parent: ttk.Widget, label: str, var_name: str, row: int, column: int, show: Optional[str] = None) -> None:
        ttk.Label(parent, text=label).grid(row=row, column=column, sticky="w", padx=(0, 6), pady=4)
        entry = ttk.Entry(parent, textvariable=self.vars[var_name], show=show or "")
        entry.grid(row=row, column=column + 1, sticky="ew", padx=(0, 12), pady=4)
        if hasattr(parent, "columnconfigure"):
            parent.columnconfigure(column + 1, weight=1)

    def _file_row(self, parent: ttk.Widget, label: str, var_name: str, row: int, save: bool) -> None:
        ttk.Label(parent, text=label).grid(row=row, column=0, sticky="w", padx=(0, 6), pady=4)
        ttk.Entry(parent, textvariable=self.vars[var_name]).grid(row=row, column=1, sticky="ew", padx=(0, 8), pady=4)
        ttk.Button(parent, text="Browse", command=lambda name=var_name, save_mode=save: self.browse_file(name, save_mode)).grid(row=row, column=2, sticky="w", pady=4)

    def browse_file(self, var_name: str, save: bool) -> None:
        current = self.vars[var_name].get().strip() or str(Path.cwd())
        initial_dir = str(Path(current).parent if Path(current).suffix else Path(current))
        path = filedialog.asksaveasfilename(initialdir=initial_dir, initialfile=Path(current).name) if save else filedialog.askopenfilename(initialdir=initial_dir)
        if path:
            self.vars[var_name].set(path)

    def clear_log(self) -> None:
        self._log_line_buffer = ""
        self.log_text.delete("1.0", tk.END)

    def append_log(self, message: str) -> None:
        """Append log text from the Tk thread only.

        Log records are queued with a terminating newline. Partial chunks are
        held until a newline arrives, so the UI never glues two unrelated
        records together or invents a newline in the middle of a record.
        """
        text = str(message).replace("\r\n", "\n").replace("\r", "\n")
        if not text:
            return
        self._log_line_buffer += text
        while "\n" in self._log_line_buffer:
            line, self._log_line_buffer = self._log_line_buffer.split("\n", 1)
            self.log_text.insert(tk.END, line + "\n")
        self.log_text.see(tk.END)

    def flush_log_buffer(self) -> None:
        if self._log_line_buffer:
            self.log_text.insert(tk.END, self._log_line_buffer + "\n")
            self._log_line_buffer = ""
            self.log_text.see(tk.END)

    def _keychain_account_name(self, prefix: str) -> str:
        tenant_id = self.vars[f"{prefix}_tenant_id"].get().strip() or "unknown-tenant"
        client_id = self.vars[f"{prefix}_client_id"].get().strip() or "unknown-client"
        return f"{prefix}:{tenant_id}:{client_id}"

    def _store_secret_in_keychain(self, prefix: str, secret: str) -> None:
        if keyring is None:
            raise RuntimeError("The 'keyring' package is not installed. Install it with: python3 -m pip install keyring")
        keyring.set_password(KEYCHAIN_SERVICE, self._keychain_account_name(prefix), secret)

    def _load_secret_from_keychain(self, account_name: str) -> str:
        if keyring is None:
            raise RuntimeError("The 'keyring' package is not installed. Install it with: python3 -m pip install keyring")
        return keyring.get_password(KEYCHAIN_SERVICE, account_name) or ""

    def _delete_secret_from_keychain(self, account_name: str) -> None:
        if keyring is None:
            raise RuntimeError("The 'keyring' package is not installed. Install it with: python3 -m pip install keyring")
        try:
            keyring.delete_password(KEYCHAIN_SERVICE, account_name)
        except Exception:
            pass

    def _load_config_if_present(self, silent: bool = False, prompt: bool = False) -> None:
        config_path = self.vars["config_file"].get().strip()
        if prompt:
            picked = filedialog.askopenfilename(
                title="Select GUI config",
                initialdir=str(Path(config_path).parent if config_path else Path.cwd()),
                filetypes=[("JSON files", "*.json"), ("All files", "*.*")],
            )
            if not picked:
                return
            config_path = picked
            self.vars["config_file"].set(config_path)

        if not config_path or not Path(config_path).exists():
            if not silent:
                messagebox.showinfo(APP_TITLE, "No config file found at the selected path.")
            return

        try:
            with open(config_path, "r", encoding="utf-8") as handle:
                payload = load_gui_config_payload(json.load(handle))

            for key, value in payload.items():
                if key in self.vars:
                    if isinstance(self.vars[key], tk.BooleanVar):
                        self.vars[key].set(bool(value))
                    else:
                        self.vars[key].set(value)

            if "copy_mode" in payload:
                mode = str(payload.get("copy_mode") or "")
                self.vars["include_mailbox"].set(mode in {"", WORKLOAD_MAILBOX, "Shared Mailbox"})
                self.vars["include_onedrive"].set(mode == WORKLOAD_ONEDRIVE)

            secret_mode = str(payload.get("secret_storage", "")).strip().lower()
            source_account = str(payload.get("source_keychain_account", "")).strip()
            target_account = str(payload.get("target_keychain_account", "")).strip()
            loaded_from_keychain = False
            if secret_mode == KEYCHAIN_MODE and source_account and target_account:
                try:
                    self.vars["source_client_secret"].set(self._load_secret_from_keychain(source_account))
                    self.vars["target_client_secret"].set(self._load_secret_from_keychain(target_account))
                    self.vars["store_secrets_in_keychain"].set(True)
                    self.vars["save_secrets"].set(False)
                    loaded_from_keychain = True
                except Exception as exc:
                    self.status_var.set(f"Loaded config, but Keychain secrets could not be read: {exc}")
                    if not silent:
                        messagebox.showwarning(APP_TITLE, f"Config loaded, but Keychain secrets could not be read:\n{exc}")

            if not loaded_from_keychain:
                if self.vars["source_client_secret"].get() or self.vars["target_client_secret"].get():
                    self.vars["save_secrets"].set(True)
                    self.vars["store_secrets_in_keychain"].set(False)

            self._reset_state_paths_to_shared_folder()
            self.status_var.set(f"Loaded config: {config_path}")
            self._on_settings_changed()
        except Exception as exc:
            messagebox.showerror(APP_TITLE, f"Failed to load config:\n{exc}")

    def save_config(self) -> None:
        config_path = self.vars["config_file"].get().strip()
        if not config_path:
            messagebox.showerror(APP_TITLE, "Select a GUI config file path first.")
            return

        values = {key: var.get() for key, var in self.vars.items()}
        use_keychain = self.vars["store_secrets_in_keychain"].get()
        save_inline = self.vars["save_secrets"].get()
        if use_keychain and save_inline:
            messagebox.showerror(APP_TITLE, "Choose one secret storage mode. Use Keychain or legacy GUI config storage, not both.")
            return

        payload = build_gui_config_payload(values, remember_secrets=save_inline)
        for key in (
            "include_mailbox",
            "include_onedrive",
            "onedrive_source_user",
            "onedrive_target_user",
            "onedrive_source_path",
            "onedrive_source_site_url",
            "onedrive_source_drive_id",
            "onedrive_target_path",
            "onedrive_target_site_url",
            "onedrive_target_drive_id",
            "onedrive_checkpoint",
            "onedrive_log_file",
            "onedrive_report_file",
            "onedrive_dry_run_report_file",
            "onedrive_copy_report_file",
            "onedrive_verify_report_file",
            "onedrive_copy_limit",
            "onedrive_max_file_size_mb",
            "onedrive_upload_chunk_size_mb",
            "onedrive_conflict_behavior",
            "onedrive_copy_limit_scope",
            "onedrive_stop_when_copy_limit_reached",
            "onedrive_report_checkpoint_skips",
        ):
            payload[key] = values.get(key, "")
        payload["save_secrets"] = save_inline
        payload["store_secrets_in_keychain"] = use_keychain

        try:
            if use_keychain:
                source_secret = self.vars["source_client_secret"].get()
                target_secret = self.vars["target_client_secret"].get()
                if source_secret:
                    self._store_secret_in_keychain("source", source_secret)
                if target_secret:
                    self._store_secret_in_keychain("target", target_secret)
                payload["secret_storage"] = KEYCHAIN_MODE
                payload["source_keychain_account"] = self._keychain_account_name("source")
                payload["target_keychain_account"] = self._keychain_account_name("target")
                payload.pop("source_client_secret", None)
                payload.pop("target_client_secret", None)
            elif save_inline:
                payload["secret_storage"] = INLINE_MODE
                payload.pop("source_keychain_account", None)
                payload.pop("target_keychain_account", None)
            else:
                payload["secret_storage"] = "none"
                payload.pop("source_client_secret", None)
                payload.pop("target_client_secret", None)
                payload.pop("source_keychain_account", None)
                payload.pop("target_keychain_account", None)

            Path(config_path).parent.mkdir(parents=True, exist_ok=True)
            with open(config_path, "w", encoding="utf-8") as handle:
                json.dump(payload, handle, indent=2)
            self.status_var.set(f"Saved config: {config_path}")
            messagebox.showinfo(APP_TITLE, f"Config saved to:\n{config_path}")
        except KeyringError as exc:
            messagebox.showerror(APP_TITLE, f"Failed to store secrets in Keychain:\n{exc}")
        except Exception as exc:
            messagebox.showerror(APP_TITLE, f"Failed to save config:\n{exc}")

    def _reset_state_paths_to_shared_folder(self) -> None:
        """Force checkpoint widgets to the shared CopyLogs State folder."""
        self.vars["checkpoint"].set(str(get_email_state_path()))
        self.vars["onedrive_checkpoint"].set(str(get_onedrive_state_path()))
        self._on_settings_changed()

    def clear_onedrive_state(self) -> None:
        self._reset_state_paths_to_shared_folder()
        state_path = get_onedrive_state_path()
        ok = self._ask_app_yes_no(
            "Clear OneDrive Copy State",
            "Clear OneDrive copy state?\n\n"
            "The current OneDrive checkpoint will be archived, not deleted.\n\n"
            "Files already copied to the target may be copied again. "
            "With conflict mode set to replace, existing target files may be overwritten.\n\n"
            "Usually safe, but it can waste time and bandwidth.",
            kind="danger",
        )
        if not ok:
            logging.info("OneDrive state clear cancelled.")
            return

        archived_path = archive_state_file(state_path, logging.getLogger(), "OneDrive")
        if archived_path:
            self._show_app_message(APP_TITLE, f"OneDrive copy state archived to:\n{archived_path}")
            self.status_var.set(f"OneDrive state archived: {archived_path}")
        else:
            self._show_app_message(APP_TITLE, f"No OneDrive state file found at:\n{state_path}")
            self.status_var.set("No OneDrive state file found to archive.")

    def clear_email_state(self) -> None:
        self._reset_state_paths_to_shared_folder()
        confirm = self._ask_app_phrase(
            "Clear Email Copy State",
            "Clear Email copy state?\n\n"
            "The current Email checkpoint will be archived, not deleted.\n\n"
            "Previously migrated messages may be imported again. "
            "This can create duplicate messages in the target mailbox.",
            "CLEAR EMAIL STATE",
        )
        if confirm != "CLEAR EMAIL STATE":
            logging.info("Email state clear cancelled.")
            return

        state_path = get_email_state_path()
        archived_path = archive_state_file(state_path, logging.getLogger(), "Email")
        if archived_path:
            self._show_app_message(APP_TITLE, f"Email copy state archived to:\n{archived_path}")
            self.status_var.set(f"Email state archived: {archived_path}")
        else:
            self._show_app_message(APP_TITLE, f"No Email state file found at:\n{state_path}")
            self.status_var.set("No Email state file found to archive.")

    def clear_keychain_secrets(self) -> None:
        try:
            self._delete_secret_from_keychain(self._keychain_account_name("source"))
            self._delete_secret_from_keychain(self._keychain_account_name("target"))
            self.status_var.set("Deleted Keychain secrets for the current tenant/app IDs.")
            messagebox.showinfo(APP_TITLE, "Deleted Keychain secrets for the current tenant/app IDs.")
        except Exception as exc:
            messagebox.showerror(APP_TITLE, f"Failed to clear Keychain secrets:\n{exc}")

    def _format_value(self, value: str, empty: str = "Not set") -> str:
        value = str(value or "").strip()
        return value if value else empty

    def _short_path(self, path: str) -> str:
        value = self._format_value(path)
        return value if len(value) <= 64 else "..." + value[-61:]

    def _on_settings_changed(self) -> None:
        if not self.summary_vars:
            return
        workloads = []
        if self.vars["include_mailbox"].get():
            workloads.append("Email")
        if self.vars["include_onedrive"].get():
            workloads.append("OneDrive")
        self.summary_vars["workloads"].set(", ".join(workloads) if workloads else "None selected")
        self.summary_vars["source_tenant"].set(self._format_value(self.vars["source_tenant_id"].get()))
        self.summary_vars["target_tenant"].set(self._format_value(self.vars["target_tenant_id"].get()))
        self.summary_vars["secrets"].set("Keychain" if self.vars["store_secrets_in_keychain"].get() else ("GUI config" if self.vars["save_secrets"].get() else "Not saved"))
        self.summary_vars["trust"].set("System trust store" if self.vars["use_system_trust_store"].get() else "Requests default")

        source_mailbox = self._format_value(self.vars["source_mailbox"].get())
        target_mailbox = self._format_value(self.vars["target_mailbox"].get())
        self.summary_vars["mailbox_pair"].set(f"{source_mailbox} -> {target_mailbox}")

        od_source = self._format_value(self.vars["onedrive_source_user"].get())
        od_target = self._format_value(self.vars["onedrive_target_user"].get())
        self.summary_vars["onedrive_pair"].set(f"{od_source} -> {od_target}")
        self.summary_vars["checkpoints"].set(f"Email: {self._short_path(self.vars['checkpoint'].get())} | OneDrive: {self._short_path(self.vars['onedrive_checkpoint'].get())}")
        self.summary_vars["logs"].set(f"Email: {self._short_path(self.vars['log_file'].get())} | OneDrive: {self._short_path(self.vars['onedrive_log_file'].get())}")
        self.summary_vars["onedrive_status"].set("Available, discovery + target validation + Copy v2.1 + Verify v2" if ONEDRIVE_AVAILABLE else f"Unavailable: {ONEDRIVE_IMPORT_ERROR}")
        self._sync_action_buttons()

    def _sync_action_buttons(self) -> None:
        if self.worker and self.worker.is_alive():
            return
        has_mailbox = self.vars["include_mailbox"].get()
        has_onedrive = self.vars["include_onedrive"].get()
        has_any = has_mailbox or has_onedrive
        self.btn_dry_run.configure(state="normal" if has_any else "disabled")
        self.btn_validate_target.configure(state="normal" if has_onedrive else "disabled")
        self.btn_migrate.configure(state="normal" if has_any else "disabled")
        self.btn_verify.configure(state="normal" if has_mailbox else "disabled")
        self.btn_verify_onedrive.configure(state="normal" if has_onedrive else "disabled")

    def _reset_progress_display(self) -> None:
        self.elapsed_var.set("Elapsed: 00:00")
        self.mailbox_progress_var.set("Email: queued" if self.vars["include_mailbox"].get() else "Email: skipped")
        self.onedrive_progress_var.set("OneDrive: queued" if self.vars["include_onedrive"].get() else "OneDrive: skipped")
        self.current_item_var.set("Current: (idle)")

    def _update_elapsed(self) -> None:
        if self.run_started_at is None:
            self.elapsed_var.set("Elapsed: 00:00")
            return
        elapsed = max(0, int(time.time() - self.run_started_at))
        minutes, seconds = divmod(elapsed, 60)
        hours, minutes = divmod(minutes, 60)
        self.elapsed_var.set(f"Elapsed: {hours:02d}:{minutes:02d}:{seconds:02d}" if hours else f"Elapsed: {minutes:02d}:{seconds:02d}")

    def _apply_progress_update(self, payload: dict) -> None:
        workload = payload.get("workload")
        if workload == WORKLOAD_ONEDRIVE:
            folders = int(payload.get("total_folders") or 0)
            files = int(payload.get("total_files") or 0)
            total_bytes = int(payload.get("total_bytes") or 0)
            current_path = str(payload.get("item_path") or payload.get("current_path") or "/")
            stage = str(payload.get("stage") or payload.get("event") or "")
            event = str(payload.get("event") or "")
            if event.startswith("target-validation"):
                target_path = str(payload.get("target_path") or current_path or "/")
                self.onedrive_progress_var.set(f"OneDrive target validation: {stage.replace('-', ' ') if stage else 'running'}")
                self.current_item_var.set(f"Current: Target OneDrive {target_path}")
                if stage:
                    self.status_var.set(f"Validating target OneDrive: {stage.replace('-', ' ')}")
                return
            if event.startswith("copy") or event in {"folder-start", "file-copying", "file-copied", "file-skipped"}:
                copied = int(payload.get("completed_files") or 0)
                skipped = int(payload.get("skipped_files") or 0)
                self.onedrive_progress_var.set(f"OneDrive copy: {copied} copied, {skipped} skipped, {total_bytes} bytes")
                self.current_item_var.set(f"Current: OneDrive {current_path}")
                if stage:
                    self.status_var.set(f"Running OneDrive copy: {stage.replace('-', ' ')}")
                return
            if event.startswith("verify"):
                checked = int(payload.get("files_checked") or 0)
                total = int(payload.get("files_total") or 0)
                verified = int(payload.get("files_verified") or 0)
                self.onedrive_progress_var.set(f"OneDrive verify: {checked}/{total} checked, {verified} verified")
                self.current_item_var.set(f"Current: OneDrive verify {current_path}")
                if stage:
                    self.status_var.set(f"Running OneDrive verify: {stage.replace('-', ' ')}")
                return
            self.onedrive_progress_var.set(f"OneDrive: {files} files, {folders} folders, {total_bytes} bytes")
            self.current_item_var.set(f"Current: OneDrive {current_path}")
            if stage:
                self.status_var.set(f"Running OneDrive discovery: {stage.replace('-', ' ')}")
            return

        total_items = int(payload.get("total_items") or 0)
        completed_items = int(payload.get("completed_items") or 0)
        total_folders = int(payload.get("total_folders") or 0)
        completed_folders = int(payload.get("completed_folders") or 0)
        current_folder = str(payload.get("folder_path") or payload.get("current_folder") or "/")
        stage = str(payload.get("stage") or payload.get("event") or "")
        self.mailbox_progress_var.set(f"Email: {completed_items}/{total_items} items, {completed_folders}/{total_folders} folders")
        self.current_item_var.set(f"Current: Email {current_folder}")
        if stage:
            self.status_var.set(f"Running email: {stage.replace('-', ' ')}")

    def _set_running(self, running: bool) -> None:
        state = "disabled" if running else "normal"
        for button in [self.btn_dry_run, self.btn_validate_target, self.btn_migrate, self.btn_verify, self.btn_verify_onedrive, self.btn_clear_log, self.btn_settings]:
            button.configure(state=state)
        self.root.configure(cursor="watch" if running else "")
        if not running:
            self._sync_action_buttons()

    def _collect_mailbox_settings(self, action: str) -> CopySettings:
        settings = CopySettings(
            source_auth=TenantAuth(
                tenant_id=self.vars["source_tenant_id"].get().strip(),
                client_id=self.vars["source_client_id"].get().strip(),
                client_secret=self.vars["source_client_secret"].get(),
            ),
            target_auth=TenantAuth(
                tenant_id=self.vars["target_tenant_id"].get().strip(),
                client_id=self.vars["target_client_id"].get().strip(),
                client_secret=self.vars["target_client_secret"].get(),
            ),
            source_mailbox=self.vars["source_mailbox"].get().strip(),
            target_mailbox=self.vars["target_mailbox"].get().strip(),
            checkpoint=self.vars["checkpoint"].get().strip(),
            log_file=self.vars["log_file"].get().strip() or None,
            dry_run=action == "dry",
            verify_only=action == "verify",
            verbose=self.vars["verbose"].get(),
            use_system_trust_store=self.vars["use_system_trust_store"].get(),
        )
        validate_settings(settings)
        return settings

    def _collect_onedrive_settings(self) -> "OneDriveSettings":
        if not ONEDRIVE_AVAILABLE:
            raise RuntimeError(f"OneDrive backend could not be imported: {ONEDRIVE_IMPORT_ERROR}")
        try:
            copy_limit = int(self.vars["onedrive_copy_limit"].get().strip() or "10")
            max_file_size_mb = int(self.vars["onedrive_max_file_size_mb"].get().strip() or "100")
            upload_chunk_size_mb = int(self.vars["onedrive_upload_chunk_size_mb"].get().strip() or "10")
        except ValueError as exc:
            raise RuntimeError("OneDrive copy limits and chunk size must be whole numbers.") from exc
        if copy_limit < 1:
            raise RuntimeError("OneDrive copy limit must be at least 1.")
        if max_file_size_mb < 1:
            raise RuntimeError("OneDrive max file size must be at least 1 MB.")
        if upload_chunk_size_mb < 1:
            raise RuntimeError("OneDrive upload chunk size must be at least 1 MB.")
        conflict_behavior = self.vars["onedrive_conflict_behavior"].get().strip() or "replace"
        if conflict_behavior not in {"replace", "rename", "skip", "fail"}:
            raise RuntimeError("OneDrive conflict behavior must be replace, rename, skip, or fail.")
        copy_limit_scope = self.vars["onedrive_copy_limit_scope"].get().strip() or "checkpoint_source_path"
        if copy_limit_scope not in {"checkpoint_source_path", "new_files_this_run"}:
            raise RuntimeError("OneDrive copy limit scope must be checkpoint_source_path or new_files_this_run.")
        settings = OneDriveSettings(
            source_auth=OneDriveTenantAuth(
                tenant_id=self.vars["source_tenant_id"].get().strip(),
                client_id=self.vars["source_client_id"].get().strip(),
                client_secret=self.vars["source_client_secret"].get(),
            ),
            source_user=self.vars["onedrive_source_user"].get().strip(),
            source_path=self.vars["onedrive_source_path"].get().strip() or "/",
            source_site_url=self.vars["onedrive_source_site_url"].get().strip(),
            source_drive_id=self.vars["onedrive_source_drive_id"].get().strip(),
            target_auth=OneDriveTenantAuth(
                tenant_id=self.vars["target_tenant_id"].get().strip(),
                client_id=self.vars["target_client_id"].get().strip(),
                client_secret=self.vars["target_client_secret"].get(),
            ),
            target_user=self.vars["onedrive_target_user"].get().strip(),
            target_path=self.vars["onedrive_target_path"].get().strip() or "/Migrated OneDrive",
            target_site_url=self.vars["onedrive_target_site_url"].get().strip(),
            target_drive_id=self.vars["onedrive_target_drive_id"].get().strip(),
            checkpoint=self.vars["onedrive_checkpoint"].get().strip(),
            log_file=self.vars["onedrive_log_file"].get().strip() or None,
            report_file=self.vars["onedrive_dry_run_report_file"].get().strip() or self.vars["onedrive_report_file"].get().strip() or None,
            dry_run_report_file=self.vars["onedrive_dry_run_report_file"].get().strip() or None,
            copy_report_file=self.vars["onedrive_copy_report_file"].get().strip() or None,
            verify_report_file=self.vars["onedrive_verify_report_file"].get().strip() or None,
            verify_scope=self.vars["onedrive_verify_scope"].get().strip() or "source_path",
            ignore_special_file_size_mismatch=self.vars["onedrive_ignore_special_size_mismatch"].get(),
            dry_run=True,
            copy_limit=copy_limit,
            max_file_size_bytes=max_file_size_mb * 1024 * 1024,
            upload_chunk_size_bytes=upload_chunk_size_mb * 1024 * 1024,
            conflict_behavior=conflict_behavior,
            copy_limit_scope=copy_limit_scope,
            stop_when_copy_limit_reached=self.vars["onedrive_stop_when_copy_limit_reached"].get(),
            report_checkpoint_skips=self.vars["onedrive_report_checkpoint_skips"].get(),
            verbose=self.vars["verbose"].get(),
            use_system_trust_store=self.vars["use_system_trust_store"].get(),
        )
        validate_onedrive_settings(settings)
        return settings

    def _build_steps(self, action: str) -> list[tuple[str, str, object]]:
        steps: list[tuple[str, str, object]] = []
        if action == "validate-target":
            if not self.vars["include_onedrive"].get():
                raise RuntimeError("Enable the OneDrive workload in Settings before validating the target.")
            od_settings = self._collect_onedrive_settings()
            validate_onedrive_target_settings(od_settings)
            return [(WORKLOAD_ONEDRIVE, "validate-target", od_settings)]
        if action == "verify-onedrive":
            if not self.vars["include_onedrive"].get():
                raise RuntimeError("Enable the OneDrive workload in Settings before verifying OneDrive.")
            od_settings = self._collect_onedrive_settings()
            validate_onedrive_verify_settings(od_settings)
            return [(WORKLOAD_ONEDRIVE, "verify", od_settings)]
        if self.vars["include_mailbox"].get():
            steps.append((WORKLOAD_MAILBOX, action, self._collect_mailbox_settings(action)))
        if self.vars["include_onedrive"].get():
            od_settings = self._collect_onedrive_settings()
            if action == "copy":
                validate_onedrive_target_settings(od_settings)
                steps.append((WORKLOAD_ONEDRIVE, "copy", od_settings))
            else:
                steps.append((WORKLOAD_ONEDRIVE, "dry", od_settings))
        if not steps:
            raise RuntimeError("Select at least one workload in Settings.")
        return steps

    def start_run(self, action: str) -> None:
        if self.worker and self.worker.is_alive():
            messagebox.showwarning(APP_TITLE, "A migration workflow is already running.")
            return

        if action == "verify" and not self.vars["include_mailbox"].get():
            messagebox.showinfo(APP_TITLE, "Email verify requires the email workload to be enabled.")
            return


        try:
            steps = self._build_steps(action)
            for _, _, settings in steps:
                checkpoint = getattr(settings, "checkpoint", "")
                log_file = getattr(settings, "log_file", None)
                report_paths = [
                    getattr(settings, "report_file", None),
                    getattr(settings, "dry_run_report_file", None),
                    getattr(settings, "copy_report_file", None),
                    getattr(settings, "verify_report_file", None),
                ]
                if checkpoint:
                    Path(checkpoint).parent.mkdir(parents=True, exist_ok=True)
                if log_file:
                    Path(log_file).parent.mkdir(parents=True, exist_ok=True)
                for report_file in report_paths:
                    if report_file:
                        Path(report_file).parent.mkdir(parents=True, exist_ok=True)
        except Exception as exc:
            messagebox.showerror(APP_TITLE, str(exc))
            self.open_settings()
            return

        self.append_log("=" * 90 + "\n")
        label = {"dry": "dry run", "copy": "migration", "verify": "email verification", "verify-onedrive": "OneDrive verification", "validate-target": "target OneDrive validation"}.get(action, action)
        self.append_log(f"Starting {label} workflow...\n")
        self.status_var.set(f"Running {label} workflow...")
        self.run_started_at = time.time()
        self._reset_progress_display()
        self._set_running(True)
        self.worker = MigrationWorker(steps, self.message_queue, self.done_queue, self.progress_queue)
        self.worker.start()

    def _schedule_poll(self) -> None:
        if self._poll_after_id is None:
            self._poll_after_id = self.root.after(200, self._poll_queues)

    def _poll_queues(self) -> None:
        self._poll_after_id = None
        self._update_elapsed()
        while True:
            try:
                msg = self.message_queue.get_nowait()
            except queue.Empty:
                break
            self.append_log(msg)
        while True:
            try:
                payload = self.progress_queue.get_nowait()
            except queue.Empty:
                break
            self._apply_progress_update(payload)
        while True:
            try:
                success, message = self.done_queue.get_nowait()
            except queue.Empty:
                break
            self._set_running(False)
            self.run_started_at = None
            self.flush_log_buffer()
            self.status_var.set(message)
            if success:
                self._show_app_message(APP_TITLE, message, kind="info")
            else:
                self._show_app_message(APP_TITLE, message, kind="danger")
        self._schedule_poll()


def main() -> int:
    root = tk.Tk()
    CopyGuiApp(root)
    root.mainloop()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
