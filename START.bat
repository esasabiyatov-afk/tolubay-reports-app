@echo off
setlocal
set "ROOT=%~dp0"
if not exist "%SystemRoot%\System32\ucrtbase.dll" if not exist "%SystemRoot%\SysWOW64\ucrtbase.dll" (
    echo First start: installing Microsoft Visual C++ runtime, please confirm the request...
    "%ROOT%install\vc_redist.x86.exe" /install /passive /norestart
)
start "" "%ROOT%runtime\pythonw.exe" -X utf8 "%ROOT%app\tolubay_reports_app.py" --insecure --passive-only