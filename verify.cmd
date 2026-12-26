@echo off
setlocal
title PartyLedger Verify
chcp 65001 >nul
set "PLATFORM=%~1"
if "%PLATFORM%"=="" set "PLATFORM=x86"
if /I not "%PLATFORM%"=="x86" if /I not "%PLATFORM%"=="x64" (
  echo Usage: verify.cmd [x86^|x64]
  exit /b 2
)
powershell.exe -NoLogo -NoProfile -ExecutionPolicy Bypass -File "%~dp0scripts\verify-release.ps1" -Platform %PLATFORM%
exit /b %ERRORLEVEL%
