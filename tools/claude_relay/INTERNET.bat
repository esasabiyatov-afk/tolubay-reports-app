@echo off
cd /d "%~dp0"
echo Zapusk interneta cherez setevoy disk...
start "Internet proxy" "%~dp0..\runtime\python.exe" "%~dp0net_proxy.py"
set CH=%ProgramFiles%\Google\Chrome\Application\chrome.exe
if not exist "%CH%" set CH=%ProgramFiles(x86)%\Google\Chrome\Application\chrome.exe
if not exist "%CH%" set CH=%LocalAppData%\Google\Chrome\Application\chrome.exe
timeout /t 2 /nobreak >nul
start "" "%CH%" --proxy-server=127.0.0.1:8080 --user-data-dir="%LocalAppData%\ChromeInternetR"
