@echo off
setlocal

set SCRIPT_DIR=%~dp0
set PY_SCRIPT=%SCRIPT_DIR%tr_pdf_to_csv_splitter_v12.py

if not exist "%PY_SCRIPT%" (
    echo Kan Python-script niet vinden:
    echo %PY_SCRIPT%
    echo.
    pause
    exit /b 1
)

python "%PY_SCRIPT%"

if errorlevel 1 (
    echo.
    echo Het script is beeindigd met een foutmelding.
    pause
)

endlocal
