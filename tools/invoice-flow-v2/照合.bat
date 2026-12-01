@echo off
cd /d "%~dp0"
rem Compare (read only): match mails people processed against mails the tool picks, one by one, by message ID
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0system\Process-InvoiceMails.ps1" -Compare %*
pause
