@echo off
chcp 65001 >nul
setlocal

REM ============================================================
REM  Presupuestador PONTEM - Interfaz web (Streamlit)
REM ============================================================

cd /d "%~dp0"

REM ------------------------------------------------------------
REM  Cerrar procesos anteriores de esta app (Streamlit / puerto 8501)
REM ------------------------------------------------------------
powershell -NoProfile -ExecutionPolicy Bypass -Command "$ErrorActionPreference = 'SilentlyContinue'; $me = $PID; $app = Get-CimInstance Win32_Process | Where-Object { $_.ProcessId -ne $me -and $_.CommandLine -and $_.CommandLine -match 'streamlit(\.exe)?\S*\s+run\s+app\.py' }; $port = Get-NetTCPConnection -LocalPort 8501 -State Listen -ErrorAction SilentlyContinue | ForEach-Object { Get-CimInstance Win32_Process -Filter ('ProcessId=' + $_.OwningProcess) } | Where-Object { $_.CommandLine -match 'streamlit' }; $pids = @($app.ProcessId) + @($port.ProcessId) | Where-Object { $_ -and $_ -ne $me } | Sort-Object -Unique; foreach ($p in $pids) { Write-Host ('[INFO] Cerrando proceso anterior PID ' + $p); Stop-Process -Id $p -Force -ErrorAction SilentlyContinue }; if ($pids) { Start-Sleep -Milliseconds 800 }"

REM ------------------------------------------------------------
REM  Limpiar caches seguros (bytecode, temporales del workbench)
REM  Se conserva cache\apu_index.json para no reconstruir matrices.
REM ------------------------------------------------------------
powershell -NoProfile -ExecutionPolicy Bypass -Command "$ErrorActionPreference = 'SilentlyContinue'; $raiz = (Get-Location).Path; $pyc = Join-Path $raiz '__pycache__'; if (Test-Path -LiteralPath $pyc) { Remove-Item -LiteralPath $pyc -Recurse -Force }; foreach ($base in @('src','tests','scripts')) { $b = Join-Path $raiz $base; if (Test-Path -LiteralPath $b) { Get-ChildItem -LiteralPath $b -Directory -Recurse -Force -Filter '__pycache__' | Remove-Item -Recurse -Force } }; $tmp = [System.IO.Path]::GetTempPath(); Get-ChildItem -LiteralPath $tmp -Directory -Force -Filter 'pontem_workbench_*' | Remove-Item -Recurse -Force; $st = Join-Path $env:USERPROFILE '.streamlit\cache'; if (Test-Path -LiteralPath $st) { Remove-Item -LiteralPath $st -Recurse -Force }; Write-Host '[INFO] Cache de Python y temporales limpiada.'"

if not exist "venv\Scripts\activate.bat" (
    echo [ERROR] No se encontro el entorno virtual en "venv".
    echo Ejecuta primero:  instalar.bat
    pause
    exit /b 1
)

if not exist "plantillas\machote.xlsx" (
    echo [INFO] Generando plantilla base...
    call venv\Scripts\activate.bat
    python generar_plantilla.py
)

echo.
echo Iniciando Presupuestador PONTEM (web)...
echo Se abrira en tu navegador en http://localhost:8501
echo Para detener, cierra esta ventana o presiona Ctrl+C.
echo.

call venv\Scripts\activate.bat
streamlit run app.py

endlocal
