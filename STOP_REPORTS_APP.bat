@echo off
rem Stop the reports app (it runs without a window).
powershell -NoProfile -ExecutionPolicy Bypass -Command "Get-CimInstance Win32_Process | Where-Object { $_.CommandLine -like '*tolubay_reports_app.py*' } | ForEach-Object { Stop-Process -Id $_.ProcessId -Force }"