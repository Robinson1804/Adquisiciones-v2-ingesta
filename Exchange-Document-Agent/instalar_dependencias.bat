@echo off
cd /d %~dp0
echo Instalando dependencias de Exchange Document Agent...
py -m pip install -r requirements.txt
echo.
echo Listo.
pause
