#!/usr/bin/env bash
# M365 Lite Local Relay installer for macOS and Linux.
# Installs bridge deps, registers the Chrome Native Helper, enables auto-start on login
# (launchd on macOS, systemd --user or XDG autostart on Linux) and starts the relay in the
# background. No terminal needs to stay open afterwards.
#   ./installers/install.sh                 # install / update
#   ./installers/install.sh --extension-id <32-char id>
#   ./installers/install.sh --uninstall
set -euo pipefail

export PATH="$HOME/.local/bin:/opt/homebrew/bin:/usr/local/bin:$PATH"
ROOT_DIR="$(cd "$(dirname "$0")/.." && pwd)"
BRIDGE_DIR="$ROOT_DIR/bridge"
CLI=(node "$BRIDGE_DIR/bin/m365-lite.mjs")

if ! command -v node >/dev/null 2>&1; then
  echo "[ERROR] Node.js 20+ not found. Install it first, then run this again:"
  if [ "$(uname)" = "Darwin" ]; then
    echo "  brew install node        (or download from https://nodejs.org)"
  else
    echo "  https://nodejs.org  or  your package manager / nvm (Debian/Ubuntu apt may ship an old version)"
  fi
  exit 1
fi
NODE_MAJOR="$(node -p 'process.versions.node.split(".")[0]')"
if [ "$NODE_MAJOR" -lt 20 ]; then
  echo "[ERROR] Node.js $NODE_MAJOR found; 20+ is required."
  exit 1
fi

if [ "${1:-}" = "--uninstall" ]; then
  "${CLI[@]}" service uninstall >/dev/null || true
  echo "Removed: relay stopped, auto-start off, Native Helper unregistered."
  exit 0
fi

EXT_ARGS=()
if [ "${1:-}" = "--extension-id" ] && [ -n "${2:-}" ]; then
  EXT_ARGS=(--extension-id "$2")
fi

echo "[1/3] Installing bridge dependencies..."
if command -v pnpm >/dev/null 2>&1; then
  (cd "$BRIDGE_DIR" && pnpm install --prod --silent)
else
  (cd "$BRIDGE_DIR" && npm install --omit=dev --silent)
fi

echo "[2/3] Registering Native Helper + auto-start, starting relay..."
if ! "${CLI[@]}" service install ${EXT_ARGS[@]+"${EXT_ARGS[@]}"} >/dev/null; then
  if [ -t 0 ]; then
    echo "Could not auto-detect the extension ID."
    echo "Open chrome://extensions, copy the 32-character ID under 'M365 Lite', and paste it:"
    read -r -p "Extension ID: " EXT_ID
    [ -n "$EXT_ID" ] && "${CLI[@]}" service install --extension-id "$EXT_ID" >/dev/null
  else
    echo "Could not auto-detect the extension ID. Re-run with: $0 --extension-id <id>"
    exit 1
  fi
fi

echo "[3/3] Done."
"${CLI[@]}" service status --pretty
echo ""
echo "The relay now runs in the background and starts on login — you can close this window."
echo "Control it from the M365 Lite Side Panel (Settings) or: m365-lite service status|restart|stop|logs"
