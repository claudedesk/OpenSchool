@echo off
title OpenSchool
set "PATH=%PATH%;%ProgramFiles%\nodejs"
node "%~dp0windows\start.mjs" %*
if errorlevel 1 if not defined OPENSCHOOL_NO_PAUSE pause
