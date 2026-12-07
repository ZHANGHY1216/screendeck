@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo Starting ScreenDeck in console mode (for troubleshooting)...
powershell.exe -NoProfile -ExecutionPolicy Bypass -STA -File "%~dp0app.ps1" %*
pause
