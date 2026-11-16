@echo off
rem Корень Касперского с ОВО: интернет 03 идёт через ОВО, и Касперский ОВО подменяет сертификаты
rem (claude.ai, assets-proxy.anthropic.com). Без него Chrome на 03 не грузит claude.ai. Windows спросит «Да».
certutil -user -addstore Root "%~dp0certs\kaspersky-ovo.cer"
pause