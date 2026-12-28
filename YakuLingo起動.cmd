@echo off
rem YakuLingo launcher. Copies bootstrap.ps1 locally and runs it.
rem ASCII only: this file is read by cmd.exe under the console code page.
setlocal disabledelayedexpansion

rem Relaunch in the classic console so it can be hidden once the app is up.
rem Windows Terminal would only minimize it. Automation keeps this console and its exit code.
if defined YAKU_HIDE_CONSOLE goto run
if defined YAKULINGO_NONINTERACTIVE goto run
if defined YAKULINGO_VERIFY_ROOT goto run
set "YAKU_HIDE_CONSOLE=1"
set YAKU_SELF="%~f0"
start "" "%SystemRoot%\System32\conhost.exe" "%ComSpec%" /v:on /c !YAKU_SELF! && exit /b 0
set "YAKU_HIDE_CONSOLE="

:run
title YakuLingo

set "SHARED=%~dp0"
set "BOOT=%TEMP%\YakuLingo-bootstrap.ps1"

if not exist "%SHARED%bootstrap.ps1" (
  echo bootstrap.ps1 was not found next to this launcher:
  echo   "%SHARED%"
  echo Please contact the administrator.
  echo.
  if not defined YAKULINGO_NONINTERACTIVE pause
  exit /b 1
)

rem Run from a local copy so the share is not held open for the whole session.
copy /y "%SHARED%bootstrap.ps1" "%BOOT%" >nul
if errorlevel 1 (
  echo Failed to copy bootstrap.ps1 to "%BOOT%".
  echo.
  if not defined YAKULINGO_NONINTERACTIVE pause
  exit /b 1
)

set "PS=%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe"
if not exist "%PS%" set "PS=powershell.exe"

"%PS%" -NoLogo -NoProfile -ExecutionPolicy Bypass -File "%BOOT%" -SharedRoot "%SHARED%."
set "CODE=%ERRORLEVEL%"

rem Close the console on a normal stop. Keep it open on errors so the message stays readable.
if "%CODE%"=="0" exit /b 0
echo.
echo YakuLingo stopped with an error. Please check the message above.
if not defined YAKULINGO_NONINTERACTIVE pause
exit /b %CODE%
