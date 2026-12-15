@echo off
setlocal
set "ROOT_DIR=%~dp0.."
set "BRIDGE_DIR=%ROOT_DIR%\bridge"

echo ==============================================
echo   M365 Lite - Local Relay Uninstaller
echo ==============================================
echo.

node "%BRIDGE_DIR%\bin\m365-lite.mjs" service uninstall

echo.
echo Done! Local Relay stopped and auto-start removed.
echo.
pause
