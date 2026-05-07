Tenant Copy v2.1 Fix 4 - State Folder Build

Install:
1. Quit the GUI completely.
2. Copy every file in this folder into:
   /Users/douggordy/Desktop/CopyMail/
3. Delete the stale bytecode folder if it exists:
   /Users/douggordy/Desktop/CopyMail/__pycache__
4. Start with run_copymail_mac.sh.

This build keeps the v2.1 GUI and engine text, then adds shared state paths:
- ~/Documents/CopyLogs/State/email_copy_state.json
- ~/Documents/CopyLogs/State/onedrive_copy_state.json

Clear state actions archive checkpoint files to:
- ~/Documents/CopyLogs/State/Archive/

The GUI also forces checkpoint paths back to the shared State folder after loading config, so an old config cannot drag the app back into path nonsense.
