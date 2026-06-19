@echo off
chcp 65001 >nul
echo ================================================
echo   Instalador - MCP Outlook Email para Claude
echo   INEI - Red Institucional
echo ================================================
echo.

:: ── Verificar Python ──────────────────────────────
python --version >nul 2>&1
if errorlevel 1 (
    py --version >nul 2>&1
    if errorlevel 1 (
        echo [ERROR] Python no esta instalado.
        echo.
        echo Descargalo desde: https://www.python.org/downloads/
        echo IMPORTANTE: Al instalar marca la casilla "Add Python to PATH"
        echo.
        pause
        exit /b 1
    )
    set PYTHON=py
) else (
    set PYTHON=python
)
echo [OK] Python encontrado.
echo.

:: ── Configurar proxy INEI automáticamente ─────────
echo Configurando proxy institucional (mikasa.inei.gob.pe:3128)...
%PYTHON% -m pip config set global.proxy "http://mikasa.inei.gob.pe:3128"
%PYTHON% -m pip config set global.trusted-host "pypi.org files.pythonhosted.org"
echo [OK] Proxy configurado.
echo.

:: ── Instalar dependencias ─────────────────────────
echo Instalando dependencias...
echo (mcp, pywin32, pdfplumber, python-docx, openpyxl)
echo Esto puede tardar 2-3 minutos...
echo.
%PYTHON% -m pip install "mcp[cli]" pywin32 pdfplumber python-docx openpyxl --no-cache-dir

if errorlevel 1 (
    echo.
    echo [AVISO] Fallo con proxy mikasa. Probando con hitomi...
    %PYTHON% -m pip config set global.proxy "http://hitomi.inei.gob.pe:3128"
    %PYTHON% -m pip install "mcp[cli]" pywin32 pdfplumber python-docx openpyxl --no-cache-dir
)

if errorlevel 1 (
    echo.
    echo [AVISO] Fallo con proxy. Intentando sin proxy...
    %PYTHON% -m pip config unset global.proxy
    %PYTHON% -m pip install "mcp[cli]" pywin32 pdfplumber python-docx openpyxl --no-cache-dir
)

if errorlevel 1 (
    echo.
    echo [ERROR] No se pudieron instalar las dependencias.
    echo Verifica tu conexion a internet o ejecuta como Administrador.
    pause
    exit /b 1
)

echo.
echo [OK] Dependencias instaladas correctamente.
echo.

:: ── Instrucciones siguiente paso ──────────────────
echo ================================================
echo   INSTALACION COMPLETADA
echo ================================================
echo.
echo Ahora debes configurar Claude Desktop.
echo Abre el siguiente archivo:
echo.
echo   %APPDATA%\Claude\claude_desktop_config.json
echo.
echo Y agrega dentro de "mcpServers": { ... } lo siguiente:
echo.
echo   "outlook-email": {
echo     "command": "py",
echo     "args": ["%~dp0server.py"]
echo   },
echo.
echo (Reemplaza \ por \\ en la ruta si es necesario)
echo.
echo Luego abre Outlook y reinicia Claude Desktop.
echo.
echo Lee INSTRUCCIONES.txt para el paso a paso completo.
echo.
pause
