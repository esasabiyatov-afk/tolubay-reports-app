@echo off
rem ============================================================
rem  Выход в интернет для Claude (ПК С ИНТЕРНЕТОМ).
rem  Двойной щелчок (без аргумента) -> окно настройки (выбрать папку мышкой).
rem  С аргументом: NET_EXIT.bat "<общая папка>" -> сразу запуск выхода (для автозапуска).
rem ============================================================
setlocal
if not "%~1"=="" goto run
powershell -NoProfile -STA -ExecutionPolicy Bypass -File "%~dp0NET_EXIT_SETUP.ps1"
goto :eof

:run
set "EXCHANGE=%~1"
set "PY=%~dp0..\..\runtime\pythonw.exe"
if not exist "%PY%" set "PY=pythonw.exe"
start "" "%PY%" -X utf8 "%~dp0net_worker.py" "%EXCHANGE%"
