@echo off
setlocal
title PartyLedger Build
chcp 65001 >nul
powershell.exe -NoLogo -NoProfile -ExecutionPolicy Bypass -File "%~dp0scripts\build-release.ps1" %*
set "EXITCODE=%ERRORLEVEL%"
exit /b %EXITCODE%
