@echo off
setlocal disabledelayedexpansion
rem Relaunch in the classic console so it can be hidden once the app is up.
rem Windows Terminal would only minimize it. Automation keeps this console and its exit code.
if defined YAKU_HIDE_CONSOLE goto run
if defined YAKULINGO_NONINTERACTIVE goto run
set "YAKU_HIDE_CONSOLE=1"
set YAKU_SELF="%~f0"
start "" "%SystemRoot%\System32\conhost.exe" "%ComSpec%" /v:on /c !YAKU_SELF! && exit /b 0
set "YAKU_HIDE_CONSOLE="
:run
powershell.exe -STA -NoProfile -ExecutionPolicy Bypass -File "%~dp0app\Start-YakuLingo.ps1"
if errorlevel 1 pause
