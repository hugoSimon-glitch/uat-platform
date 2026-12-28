@echo off
setlocal EnableDelayedExpansion
cd /d "%~dp0"

set "CONFIG_FILE=%~dp0python_location.json"
set "PY_EXE="
set "DATA_DIR="

:LOAD_CONFIG
if exist "%CONFIG_FILE%" (
    for /f "usebackq delims=" %%i in (`powershell -NoProfile -Command "try { $c = Get-Content -Raw -Encoding UTF8 'python_location.json' | ConvertFrom-Json; if ($c.pythonPath) { Write-Output $c.pythonPath } } catch {}"`) do set "PY_EXE=%%i"
    for /f "usebackq delims=" %%i in (`powershell -NoProfile -Command "try { $c = Get-Content -Raw -Encoding UTF8 'python_location.json' | ConvertFrom-Json; if ($c.dataDir) { Write-Output $c.dataDir } } catch {}"`) do set "DATA_DIR=%%i"
)

if "%PY_EXE%"=="" goto SELECT_PY
if not exist "%PY_EXE%" (
    echo [UAT Platform] Saved Portable Python path not found: "%PY_EXE%"
    goto SELECT_PY
)

goto CHECK_DEPS

:SELECT_PY
echo [UAT Platform] Opening Portable Python Location Selector...
powershell -NoProfile -ExecutionPolicy Bypass -STA -File "%~dp0launcher\select_python.ps1"
if errorlevel 1 (
    echo [UAT Platform] Launch cancelled.
    pause
    exit /b 1
)
set "PY_EXE="
set "DATA_DIR="
goto LOAD_CONFIG

:CHECK_DEPS
"%PY_EXE%" -c "import fastapi, uvicorn, openpyxl, multipart" >nul 2>&1
if errorlevel 1 (
    echo [UAT Platform] Some required packages are missing in: "%PY_EXE%"
    echo [UAT Platform] Opening selector so you can install packages or pick another Python...
    powershell -NoProfile -ExecutionPolicy Bypass -STA -File "%~dp0launcher\select_python.ps1"
    if errorlevel 1 exit /b 1
    set "PY_EXE="
    set "DATA_DIR="
    goto LOAD_CONFIG
)

if not "%DATA_DIR%"=="" set "UAT_DATA_DIR=%DATA_DIR%"
if "%PORT%"=="" set "PORT=3100"

echo.
echo ================================================================
echo  End-to-End UAT Management Platform (Phase 1 - Python)
echo  Python : %PY_EXE%
echo  URL    : http://localhost:%PORT%
echo  Tip    : Run configure_python.bat anytime to change Python path
echo ================================================================
echo.

start "" /b cmd /c "timeout /t 2 /nobreak >nul && start http://localhost:%PORT%"
"%PY_EXE%" "%~dp0app.py"
pause
