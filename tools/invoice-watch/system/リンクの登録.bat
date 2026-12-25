@echo off
cd /d "%~dp0"
rem Register (or remove) the per-user link handler by hand. Normally not needed: the watch run registers it automatically. Asks before changing anything.
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0Process-InvoiceMails.ps1" -LinkSetup %*
pause
