@echo off
setlocal

set SCRIPT_DIR=%~dp0
set PY_SCRIPT=%SCRIPT_DIR%broker_pdf_to_csv_splitter.py
set VENV_PYTHON=%SCRIPT_DIR%.venv\Scripts\python.exe

if not exist "%PY_SCRIPT%" (
    echo Kan Python-script niet vinden:
    echo %PY_SCRIPT%
    echo.
    pause
    exit /b 1
)

if exist "%VENV_PYTHON%" (
    "%VENV_PYTHON%" "%PY_SCRIPT%"
) else (
    python "%PY_SCRIPT%"
)

if errorlevel 1 (
    echo.
    echo Het script is beeindigd met een foutmelding.
    pause
)

endlocal
