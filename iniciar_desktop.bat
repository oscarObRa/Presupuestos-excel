@echo off
chcp 65001 >nul
setlocal
cd /d "%~dp0"

if not exist "venv\Scripts\activate.bat" (
    echo [ERROR] No se encontro el entorno virtual en "venv".
    echo Ejecuta primero: instalar.bat
    pause
    exit /b 1
)

call venv\Scripts\activate.bat
python desktop_app.py
if errorlevel 1 pause
endlocal
