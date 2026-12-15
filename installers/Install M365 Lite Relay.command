#!/bin/bash
set -e

export PATH="$HOME/.local/bin:/opt/homebrew/bin:/usr/local/bin:$PATH"
ROOT_DIR="$(cd "$(dirname "$0")/.." && pwd)"
BRIDGE_DIR="$ROOT_DIR/bridge"

echo "=============================================="
echo "  M365 Lite — Local Relay 1-Click Installer"
echo "=============================================="
echo ""

if ! command -v node >/dev/null 2>&1; then
  echo "[ERROR] Node.js not found. Please install Node.js LTS from https://nodejs.org first."
  echo ""
  read -r -p "Press Enter to close..."
  exit 1
fi

echo "[1/3] Checking bridge dependencies..."
if [ ! -d "$BRIDGE_DIR/node_modules" ]; then
  if command -v pnpm >/dev/null 2>&1; then
    (cd "$BRIDGE_DIR" && pnpm install)
  else
    (cd "$BRIDGE_DIR" && npm install)
  fi
fi

echo "[2/3] Detecting M365 Lite Chrome Extension & installing Native Helper + Auto-Start..."
if ! node "$BRIDGE_DIR/bin/m365-lite.mjs" service install; then
  echo ""
  echo "Could not auto-detect your Extension ID."
  echo "Open chrome://extensions, copy the 32-character ID under 'M365 Lite', and paste it below:"
  read -r -p "Extension ID: " EXT_ID
  if [ -n "$EXT_ID" ]; then
    node "$BRIDGE_DIR/bin/m365-lite.mjs" service install --extension-id "$EXT_ID"
  else
    echo "Skipped Native Host registration. Enabling Auto-Start & starting Relay anyway..."
    node "$BRIDGE_DIR/bin/m365-lite.mjs" service enable-autostart
    node "$BRIDGE_DIR/bin/m365-lite.mjs" service start
  fi
fi

echo ""
echo "[3/3] Done! M365 Lite Local Relay is running and will auto-start on login."
echo "You can now control Start / Stop / Restart / Auto-Start inside the M365 Lite Chrome Side Panel."
echo ""
read -r -p "Press Enter to close..."
