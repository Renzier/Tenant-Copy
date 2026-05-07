"""Drop-in clear-state handlers for the GUI.

This file is not meant to replace shared_mailbox_copy_gui.py directly.
Copy the methods into your GUI class, then wire your buttons to these handlers.
Because apparently deleting checkpoint files forever was the load-bearing banana peel.
"""

from __future__ import annotations

from tkinter import messagebox, simpledialog

from copy_state_paths import (
    archive_state_file,
    get_email_state_path,
    get_onedrive_state_path,
)


class StateClearHandlersMixin:
    """Mixin containing safe state-clear handlers for Email and OneDrive."""

    def clear_onedrive_state(self) -> None:
        state_path = get_onedrive_state_path()

        ok = messagebox.askyesno(
            "Clear OneDrive Copy State",
            "Clear OneDrive copy state?\n\n"
            "The current OneDrive checkpoint will be archived, not deleted.\n\n"
            "Files already copied to the target may be copied again. "
            "With conflict mode set to replace, existing target files may be overwritten.\n\n"
            "Usually safe, but it can waste time and bandwidth.",
        )
        if not ok:
            self.logger.info("OneDrive state clear cancelled.")
            return

        archived_path = archive_state_file(
            state_path=state_path,
            logger=self.logger,
            label="OneDrive",
        )

        if archived_path:
            self.logger.warning(
                "OneDrive state cleared by archiving checkpoint: %s",
                archived_path,
            )
        else:
            self.logger.info(
                "OneDrive state clear requested, but no checkpoint existed."
            )

    def clear_email_state(self) -> None:
        confirm = simpledialog.askstring(
            "Clear Email Copy State",
            "Clear Email copy state?\n\n"
            "The current Email checkpoint will be archived, not deleted.\n\n"
            "Previously migrated messages may be imported again. "
            "This can create duplicate messages in the target mailbox.\n\n"
            "Type CLEAR EMAIL STATE to continue.",
        )

        if confirm != "CLEAR EMAIL STATE":
            self.logger.info("Email state clear cancelled.")
            return

        state_path = get_email_state_path()
        archived_path = archive_state_file(
            state_path=state_path,
            logger=self.logger,
            label="Email",
        )

        if archived_path:
            self.logger.warning(
                "Email state cleared by archiving checkpoint: %s",
                archived_path,
            )
        else:
            self.logger.info(
                "Email state clear requested, but no checkpoint existed."
            )
