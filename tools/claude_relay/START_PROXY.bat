@echo off
cd /d "%~dp0"
start "" "%~dp0..\..\..\Python_portable\pythonw.exe" -X utf8 "%~dp0proxy.py" 8080
