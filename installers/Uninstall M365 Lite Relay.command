#!/bin/bash
set -e

export PATH="$HOME/.local/bin:/opt/homebrew/bin:/usr/local/bin:$PATH"
ROOT_DIR="$(cd "$(dirname "$0")/.." && pwd)"
BRIDGE_DIR="$ROOT_DIR/bridge"

echo "=============================================="
echo "  M365 Lite — Local Relay Uninstaller"
echo "=============================================="
echo ""

if command -v node >/dev/null 2>&1; then
  node "$BRIDGE_DIR/bin/m365-lite.mjs" service uninstall || true
else
  echo "[WARN] Node.js not found; nothing to uninstall via CLI."
fi

echo ""
echo "Done! Local Relay stopped, auto-start removed, and Native Helper unregistered."
echo ""
read -r -p "Press Enter to close..."
