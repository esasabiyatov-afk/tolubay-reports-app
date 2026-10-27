@echo off
title Tolubay helper - do not close
echo Tolubay helper is running. Minimize this window, do not close it.
"%~dp0..\runtime\python.exe" "%~dp0remote_agent.py" > "%~dp0helper-%COMPUTERNAME%.log" 2>&1
echo Helper stopped. See helper-%COMPUTERNAME%.log
pause
