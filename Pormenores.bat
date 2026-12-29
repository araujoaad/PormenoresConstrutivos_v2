@echo off
powershell -NoProfile -ExecutionPolicy Bypass -STA -File "%~dp0pormenores.ps1" "%~1"
if errorlevel 1 pause
