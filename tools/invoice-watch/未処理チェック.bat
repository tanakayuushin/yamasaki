@echo off
cd /d "%~dp0"
rem Watch: copy invoice mails that people have not handled yet (after asking), and list mails people should check. No PDF is saved.
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0system\Process-InvoiceMails.ps1" -Watch %*
pause
