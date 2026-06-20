#!/usr/bin/env bash
#
# install.sh — install the `olk` Outlook CLI into ~/bin and add it to PATH.
# Re-runnable; safe to run again to update.
#
set -euo pipefail

REPO_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
BIN_DIR="$HOME/bin"

echo "Installing olk from: $REPO_DIR"

# 1. macOS only
if [[ "$(uname)" != "Darwin" ]]; then
  echo "Error: olk drives the macOS Outlook app and only runs on macOS." >&2
  exit 1
fi

# 2. python3 present?
if ! command -v python3 >/dev/null 2>&1; then
  echo "Error: python3 not found. Install it (e.g. 'xcode-select --install')." >&2
  exit 1
fi

# 3. copy executables
mkdir -p "$BIN_DIR"
cp "$REPO_DIR/bin/olk" "$BIN_DIR/olk"
cp "$REPO_DIR/bin/olk.js" "$BIN_DIR/olk.js"
chmod +x "$BIN_DIR/olk" "$BIN_DIR/olk.js"
echo "Installed: $BIN_DIR/olk and $BIN_DIR/olk.js"

# 4. ensure ~/bin on PATH (zsh default on modern macOS)
SHELL_RC="$HOME/.zshrc"
[[ "${SHELL:-}" == *bash* ]] && SHELL_RC="$HOME/.bashrc"
if ! echo ":$PATH:" | grep -q ":$BIN_DIR:"; then
  if ! grep -qs 'HOME/bin' "$SHELL_RC" 2>/dev/null; then
    printf '\n# olk CLI\nexport PATH="$HOME/bin:$PATH"\n' >> "$SHELL_RC"
    echo "Added ~/bin to PATH in $SHELL_RC"
  fi
  echo "Open a new terminal (or run: source $SHELL_RC) to pick up PATH."
fi

cat <<'NEXT'

----------------------------------------------------------------
Install done. Two manual steps remain before olk will work:

  1. Outlook must run in LEGACY mode.
     Open Microsoft Outlook → turn the "New Outlook" toggle
     (top-right) OFF. New Outlook breaks AppleScript automation.

  2. Grant Automation permission.
     The first olk command triggers a macOS prompt — allow your
     terminal app to control "Microsoft Outlook".
     (Later: System Settings → Privacy & Security → Automation.)

Verify:
     olk accounts
     olk list -n 5
----------------------------------------------------------------
NEXT
