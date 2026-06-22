@echo off
cd /d "%~dp0"
echo.
echo ============================================================
echo   DASHBOARD DE CONTRATOS
echo ============================================================
echo.
echo  Carpeta: %CD%
echo.
python --version
if errorlevel 1 (
    echo.
    echo  *** ERROR: Python no encontrado ***
    echo  Instala Python desde https://www.python.org
    echo  Marca la opcion "Add Python to PATH" al instalar
    echo.
    pause
    exit /b 1
)
echo.
python -c "import openpyxl" 2>nul
if errorlevel 1 (
    echo  Instalando openpyxl...
    pip install openpyxl
)
echo.
echo  Ejecutando...
echo.
python generar_dashboard.py
if errorlevel 1 (
    echo.
    echo  *** El script termino con error ***
)
echo.
pause
