@echo off
cd /d "%~dp0"
rem Remove the tool's mark category from original mails (asks before changing anything)
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0system\Process-InvoiceMails.ps1" -Unmark %*
pause
