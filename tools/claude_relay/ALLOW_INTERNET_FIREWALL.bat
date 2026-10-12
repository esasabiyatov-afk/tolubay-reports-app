@echo off
net session >nul 2>&1
if %errorlevel% neq 0 (echo Zapustite etot fail pravoy knopkoy - Zapusk ot imeni administratora. & pause & exit /b)
netsh advfirewall firewall delete rule name="Tolubay internet proxy" >nul 2>&1
netsh advfirewall firewall add rule name="Tolubay internet proxy" dir=in action=allow protocol=TCP localport=8080
echo Gotovo. Proksi 192.168.0.83:8080 teper dostupen po seti.
pause
