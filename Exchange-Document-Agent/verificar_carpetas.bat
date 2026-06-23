@echo off
cd /d %~dp0
if not exist cases mkdir cases
if not exist storage mkdir storage
if not exist logs mkdir logs
echo Carpetas locales verificadas:
echo %~dp0cases
echo %~dp0storage
echo %~dp0logs
pause
