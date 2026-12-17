@echo off
setlocal EnableDelayedExpansion
set "ROOT_DIR=%~dp0.."
set "BRIDGE_DIR=%ROOT_DIR%\bridge"

echo ==============================================
echo   M365 Lite - Local Relay 1-Click Installer
echo ==============================================
echo.

where node >nul 2>nul
if errorlevel 1 (
  echo [ERROR] Node.js not found. Please install Node.js LTS from https://nodejs.org first.
  echo         Or run: winget install OpenJS.NodeJS.LTS
  pause
  exit /b 1
)

echo [1/3] Checking bridge dependencies...
if not exist "%BRIDGE_DIR%\node_modules" (
  where pnpm >nul 2>nul
  if not errorlevel 1 (
    pushd "%BRIDGE_DIR%" && pnpm install && popd
  ) else (
    pushd "%BRIDGE_DIR%" && npm install && popd
  )
)

echo [2/3] Installing Native Helper, Auto-Start, and starting Local Relay...
node "%BRIDGE_DIR%\bin\m365-lite.mjs" service install
if errorlevel 1 (
  echo.
  echo Could not auto-detect your Extension ID.
  echo Open chrome://extensions, copy the 32-character ID under "M365 Lite", and paste it below:
  set /p "EXT_ID=Extension ID: "
  if not "!EXT_ID!"=="" (
    node "%BRIDGE_DIR%\bin\m365-lite.mjs" service install --extension-id "!EXT_ID!"
  ) else (
    node "%BRIDGE_DIR%\bin\m365-lite.mjs" service enable-autostart
    node "%BRIDGE_DIR%\bin\m365-lite.mjs" service start
  )
)

echo.
echo [3/3] Done! Local Relay is running and will auto-start on Windows login.
echo You can now click Start / Stop / Restart inside the M365 Lite Chrome Side Panel.
echo.
pause
