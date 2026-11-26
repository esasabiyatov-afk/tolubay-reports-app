@echo off
rem ============================================================
rem  Выход в интернет для Claude (запускать на ПК С ИНТЕРНЕТОМ).
rem  Этот ПК ходит в интернет к Anthropic за ОВО через общую папку.
rem  Аргумент 1 (или строка ниже) = ОБЩАЯ папка обмена (та же, что в net-out.json "exchange"),
rem  которую видят и ЭТОТ ПК, и ОВО. Туннель ляжет в <папка>\net.
rem ============================================================
setlocal
set "EXCHANGE=%~1"
if "%EXCHANGE%"=="" set "EXCHANGE=R:\ALL\claude-net-out"

rem Python: сперва боевой runtime с R:, иначе системный pythonw
set "PY=%~dp0..\..\runtime\pythonw.exe"
if not exist "%PY%" set "PY=pythonw.exe"

echo Папка обмена: %EXCHANGE%
start "" "%PY%" -X utf8 "%~dp0net_worker.py" "%EXCHANGE%"
echo Выход в интернет запущен (окна нет). Журнал: %EXCHANGE%\net-exit.log
