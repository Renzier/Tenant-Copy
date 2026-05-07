#!/bin/bash
set -euo pipefail

APP_DIR="$(cd "$(dirname "$0")" && pwd)"
cd "$APP_DIR"

PYTHON_BIN="${PYTHON_BIN:-python3}"
VENV_DIR="${VENV_DIR:-.venv}"
GUI_SCRIPT="shared_mailbox_copy_gui.py"
BACKEND_SCRIPT="shared_mailbox_copy_backend.py"

if [ ! -f "$GUI_SCRIPT" ]; then
  echo "Missing $GUI_SCRIPT in $APP_DIR"
  exit 1
fi

if [ ! -f "$BACKEND_SCRIPT" ]; then
  echo "Missing $BACKEND_SCRIPT in $APP_DIR"
  exit 1
fi

if [ ! -d "$VENV_DIR" ]; then
  echo "Creating virtual environment in $APP_DIR/$VENV_DIR"
  "$PYTHON_BIN" -m venv "$VENV_DIR"
fi

# shellcheck disable=SC1091
source "$VENV_DIR/bin/activate"

python -m pip install --upgrade pip >/dev/null
python -m pip install requests truststore keyring >/dev/null

echo "Launching CopyMail GUI..."
exec python "$GUI_SCRIPT"
