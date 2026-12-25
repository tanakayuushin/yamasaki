@echo off
cd /d "%~dp0"
rem Register (or remove) the per-user link handler so that mails can be opened from the report. Asks before changing anything.
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0system\Process-InvoiceMails.ps1" -LinkSetup %*
pause
