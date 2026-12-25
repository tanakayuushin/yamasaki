@echo off
cd /d "%~dp0"
rem Open a mail in Outlook by the number shown in the latest report (read only).
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0system\Process-InvoiceMails.ps1" -Open %*
pause
