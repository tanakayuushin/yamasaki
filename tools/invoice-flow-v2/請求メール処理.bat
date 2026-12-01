@echo off
cd /d "%~dp0"
rem Invoice mail processing (attachment-based): shows a plan first, changes nothing until you type yes
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0system\Process-InvoiceMails.ps1" %*
pause
