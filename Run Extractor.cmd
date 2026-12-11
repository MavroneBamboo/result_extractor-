@echo off
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0Extract-Results.ps1" %*
pause
