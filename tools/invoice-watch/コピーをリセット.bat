@echo off
cd /d "%~dp0"
rem Reset (watch): move the mail copies made by this tool (month / link / check folders under the copy root) to Deleted Items. Asks before changing anything. Original mails are never touched.
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0system\Process-InvoiceMails.ps1" -WatchReset %*
pause
