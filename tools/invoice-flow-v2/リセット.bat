@echo off
cd /d "%~dp0"
rem Reset: remove the copies made by this tool (copy folder) and the stored files (storage folder). Asks before changing anything.
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0system\Process-InvoiceMails.ps1" -Reset %*
pause
