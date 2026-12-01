@echo off
cd /d "%~dp0"
rem Answer check (read only): run the same judgement on mails people already processed
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0system\Process-InvoiceMails.ps1" -Check %*
pause
