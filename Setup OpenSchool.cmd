@echo off
title OpenSchool setup
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0windows\setup.ps1" %*
set RESULT=%ERRORLEVEL%
if not defined OPENSCHOOL_NO_PAUSE pause
exit /b %RESULT%
