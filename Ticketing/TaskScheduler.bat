@echo off
cd /d "%~dp0"
powershell.exe -ExecutionPolicy Bypass -File "MonthlyTicketing.ps1"
pause
