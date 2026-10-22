"""Запуск наших скриптов Excel (PowerShell) без зависаний на окнах самого Office.

Наш Excel работает без окна, поэтому любое его видимое окно — это окно, которое ждёт человека: «Активируйте Office»,
«Купите лицензию» и т.п. (на ПК с неактивированным Office «Пассив» стоял до таймаута — заказчик 22.10.2026).
Пока скрипт идёт, такие окна закрываем сами (как крестиком). Excel, открытый человеком (у него есть видимое
главное окно), не трогаем.
"""

from __future__ import annotations

import ctypes
import subprocess
import time
from ctypes import wintypes

NO_WINDOW = getattr(subprocess, "CREATE_NO_WINDOW", 0)
WM_CLOSE = 0x0010


def excel_pids() -> set[int]:
    listing = subprocess.run(
        ["tasklist", "/FI", "IMAGENAME eq EXCEL.EXE", "/FO", "CSV", "/NH"], capture_output=True, text=True,
        errors="replace", creationflags=NO_WINDOW, check=False,
    ).stdout
    return {int(line.split('","')[1]) for line in listing.splitlines() if line.startswith('"EXCEL.EXE"')}


def _windows() -> list[tuple[int, int, str, str]]:
    """Видимые окна верхнего уровня: (окно, процесс, класс, заголовок)."""
    user32 = ctypes.windll.user32
    found: list[tuple[int, int, str, str]] = []

    @ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)
    def each(hwnd, _):
        if user32.IsWindowVisible(hwnd):
            pid = wintypes.DWORD()
            user32.GetWindowThreadProcessId(hwnd, ctypes.byref(pid))
            cls = ctypes.create_unicode_buffer(256)
            user32.GetClassNameW(hwnd, cls, 256)
            title = ctypes.create_unicode_buffer(256)
            user32.GetWindowTextW(hwnd, title, 256)
            found.append((hwnd, pid.value, cls.value, title.value))
        return True

    user32.EnumWindows(each, 0)
    return found


def close_dialogs(pids: set[int]) -> list[str]:
    """Закрыть видимые окна наших (скрытых) Excel; вернуть их заголовки."""
    if not pids:
        return []
    wins = [w for w in _windows() if w[1] in pids]
    human = {pid for _, pid, cls, _ in wins if cls == "XLMAIN"}  # видно главное окно — это Excel человека
    closed = []
    for hwnd, pid, cls, title in wins:
        if pid not in human:
            ctypes.windll.user32.PostMessageW(hwnd, WM_CLOSE, 0, 0)
            closed.append(title or cls)
    return closed


def run_excel(args: list[str], timeout: float | None) -> tuple[subprocess.CompletedProcess, list[str]]:
    """powershell.exe -File <скрипт> ...: результат и заголовки закрытых окон Office. Не уложился в timeout —
    снимаем только запущенный нами Excel и бросаем subprocess.TimeoutExpired."""
    cmd = ["powershell.exe", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-File", *args]
    before = excel_pids()
    proc = subprocess.Popen(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True, encoding="utf-8",
                            errors="replace", creationflags=NO_WINDOW)
    start = time.monotonic()
    closed: list[str] = []
    while True:
        try:
            out, err = proc.communicate(timeout=1)
            return subprocess.CompletedProcess(cmd, proc.returncode, out, err), closed
        except subprocess.TimeoutExpired:
            pass
        try:
            closed += [t for t in close_dialogs(excel_pids() - before) if t not in closed]
        except OSError:
            pass
        if timeout is not None and time.monotonic() - start > timeout:
            for pid in excel_pids() - before:
                subprocess.run(["taskkill", "/PID", str(pid), "/F"], capture_output=True, creationflags=NO_WINDOW,
                               check=False)
            proc.kill()
            proc.communicate()
            raise subprocess.TimeoutExpired(cmd, timeout)
