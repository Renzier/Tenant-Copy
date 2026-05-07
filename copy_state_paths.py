"""Centralized copy-state path helpers for Tenant Copy.

Drop this file next to shared_mailbox_copy_gui.py and the backend modules.
Both Email and OneDrive should use these helpers instead of storing checkpoint
state under the app folder.
"""

from __future__ import annotations

from datetime import datetime
from pathlib import Path
import shutil
from typing import Optional
import logging


STATE_DIR_NAME = "State"
ARCHIVE_DIR_NAME = "Archive"
EMAIL_STATE_FILE = "email_copy_state.json"
ONEDRIVE_STATE_FILE = "onedrive_copy_state.json"


def get_copylogs_root() -> Path:
    """Return the shared CopyLogs root under the user's Documents folder."""
    return Path.home() / "Documents" / "CopyLogs"


def get_state_dir() -> Path:
    """Return and create the shared state directory."""
    state_dir = get_copylogs_root() / STATE_DIR_NAME
    archive_dir = state_dir / ARCHIVE_DIR_NAME

    state_dir.mkdir(parents=True, exist_ok=True)
    archive_dir.mkdir(parents=True, exist_ok=True)

    return state_dir


def get_state_archive_dir() -> Path:
    """Return and create the shared state archive directory."""
    archive_dir = get_state_dir() / ARCHIVE_DIR_NAME
    archive_dir.mkdir(parents=True, exist_ok=True)
    return archive_dir


def get_email_state_path() -> Path:
    """Return the Email migration checkpoint state path."""
    return get_state_dir() / EMAIL_STATE_FILE


def get_onedrive_state_path() -> Path:
    """Return the OneDrive migration checkpoint state path."""
    return get_state_dir() / ONEDRIVE_STATE_FILE


def archive_state_file(
    state_path: str | Path,
    logger: logging.Logger,
    label: str,
) -> Optional[Path]:
    """Archive a state file instead of deleting it.

    The file is moved to a timestamped file under:
        ~/Documents/CopyLogs/State/Archive/

    Returns the archived path when a file was archived, or None when there was
    no state file to archive.
    """
    path = Path(state_path).expanduser()

    if not path.exists():
        logger.info("%s copy state already absent: %s", label, path)
        return None

    archive_dir = path.parent / ARCHIVE_DIR_NAME
    archive_dir.mkdir(parents=True, exist_ok=True)

    timestamp = datetime.now().strftime("%Y-%m-%d_%H%M%S")
    archived_path = archive_dir / f"{path.stem}.{timestamp}{path.suffix}"

    counter = 1
    while archived_path.exists():
        archived_path = archive_dir / f"{path.stem}.{timestamp}_{counter}{path.suffix}"
        counter += 1

    shutil.move(str(path), str(archived_path))
    logger.info("%s copy state archived: %s -> %s", label, path, archived_path)
    return archived_path
