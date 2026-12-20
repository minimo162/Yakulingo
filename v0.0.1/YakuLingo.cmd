@echo off
powershell.exe -STA -NoProfile -ExecutionPolicy Bypass -File "%~dp0app\Start-YakuLingo.ps1"
if errorlevel 1 pause
