@echo off
cd /d %~dp0
echo Sincronización automática iniciada.
echo Esta ventana revisará correos cada 5 minutos.
echo Presiona Ctrl+C para detener.
py agent.py watch --interval 300
pause
