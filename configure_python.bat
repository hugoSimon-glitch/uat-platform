@echo off
setlocal
cd /d "%~dp0"
echo [UAT Platform] Opening Portable Python Location Selector...
powershell -NoProfile -ExecutionPolicy Bypass -STA -File "%~dp0launcher\select_python.ps1" -ConfigureOnly
if errorlevel 1 (
    echo Cancelled.
) else (
    echo Saved Portable Python location to python_location.json.
)
pause
