@echo off
cd /d "%~dp0"
rem Watch (read only): list invoice mails that people have not handled yet, and possible copy/storage gaps
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0system\Process-InvoiceMails.ps1" -Watch %*
pause
