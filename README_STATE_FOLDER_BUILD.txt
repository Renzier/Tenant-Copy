Tenant Copy State Folder Build

Replace these files in:
/Users/douggordy/Desktop/CopyMail

Files to replace:
- shared_mailbox_copy_gui.py
- shared_mailbox_copy_backend.py
- onedrive_copy_backend.py
- copy_state_paths.py

What changed:
- Email state now defaults to ~/Documents/CopyLogs/State/email_copy_state.json
- OneDrive state now defaults to ~/Documents/CopyLogs/State/onedrive_copy_state.json
- The GUI forces both checkpoint paths back to CopyLogs/State when loading/saving config or starting a run.
- Clear Email State and Clear OneDrive State buttons were added to the Settings footer.
- Clearing state archives the file under ~/Documents/CopyLogs/State/Archive/ instead of deleting it.
- Email state clear requires typing CLEAR EMAIL STATE because duplicates are not a cute little side quest.

Install:
1. Quit the GUI.
2. Copy these files into /Users/douggordy/Desktop/CopyMail.
3. Start the app with run_copymail_mac.sh.
4. Open Settings and confirm the checkpoint paths show the CopyLogs/State folder.
