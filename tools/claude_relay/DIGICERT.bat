@echo off
rem Корневые сертификаты DigiCert для 03: без своего интернета Windows не докачивает их сама,
rem и Касперский считает цепочку WhatsApp и других сайтов незавершённой.
rem Запуск от администратора — в хранилище компьютера; иначе — пользователя (Windows спросит «Да» на каждый).
net session >nul 2>&1
if %errorlevel%==0 (set STORE=) else (set STORE=-user)
for %%f in ("%~dp0certs\*.cer") do certutil %STORE% -addstore Root "%%f"
pause
