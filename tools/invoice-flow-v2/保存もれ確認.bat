@echo off
cd /d "%~dp0"
rem StoreCheck (read only): check whether invoice attachments are saved in the storage folder people use
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0system\Process-InvoiceMails.ps1" -StoreCheck %*
pause
