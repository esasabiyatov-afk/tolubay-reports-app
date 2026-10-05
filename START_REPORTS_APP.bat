@echo off
setlocal
rem Start without a console window (pythonw). Messages and errors go to app.log next to the app.
set "APP_DIR=%~dp0"
set "PYTHONW=%USERPROFILE%\Documents\Python_portable\pythonw.exe"
if not exist "%PYTHONW%" (
    echo Portable Python not found: %PYTHONW%
    pause
    exit /b 1
)
start "" "%PYTHONW%" -X utf8 "%APP_DIR%tolubay_reports_app.py" --insecure