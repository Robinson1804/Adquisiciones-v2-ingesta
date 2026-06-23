@echo off
cd /d %~dp0
echo Creando tarea programada de Windows...
schtasks /Create /F /TN "ExchangeDocumentAgentSync" /SC MINUTE /MO 5 /TR "\"%~dp0sincronizar_una_vez.bat\""
echo.
echo Si no hubo errores, la tarea quedó instalada y correrá cada 5 minutos.
pause
