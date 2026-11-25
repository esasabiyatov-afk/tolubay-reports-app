"""Окно Outlook «Предупреждение системы безопасности в Интернете» (сертификат почтового сервера) — нажимаем «Да»
сами (заказчик 25.11.2026: «на TOL-GO-RKO-1 всегда чтобы автоматом нажимало да»; раньше это делали «Письма ГНС»,
но только пока сами работали с Outlook). Только на ПК из PCS, только окно процесса OUTLOOK.EXE со словом
«сертификат» внутри. Нажатие — WM_COMMAND окну (как «Закрыть» в excel_run): работает и в неактивном окне,
и при заблокированном экране.
"""

from __future__ import annotations

import ctypes
import time
from ctypes import wintypes

from .excel_run import WM_COMMAND, _windows

PCS = {"TOL-GO-RKO-1"}
TITLES = ("безопасност", "security")
TEXTS = ("сертификат", "certificate")
YES = ("да", "yes", "продолжить", "continue")
IDYES = 6


def _image(pid: int) -> str:
    kernel32 = ctypes.windll.kernel32
    handle = kernel32.OpenProcess(0x1000, False, pid)  # PROCESS_QUERY_LIMITED_INFORMATION
    if not handle:
        return ""
    try:
        buf, size = ctypes.create_unicode_buffer(1024), wintypes.DWORD(1024)
        return buf.value if kernel32.QueryFullProcessImageNameW(handle, 0, buf, ctypes.byref(size)) else ""
    finally:
        kernel32.CloseHandle(handle)


def _children(hwnd: int) -> list[tuple[int, str, int, str]]:
    """(окно, класс, номер, текст) всех элементов окна."""
    user32 = ctypes.windll.user32
    found: list[tuple[int, str, int, str]] = []

    @ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)
    def each(child, _):
        cls = ctypes.create_unicode_buffer(256)
        user32.GetClassNameW(child, cls, 256)
        size = user32.GetWindowTextLengthW(child)
        text = ctypes.create_unicode_buffer(size + 1)
        user32.GetWindowTextW(child, text, size + 1)
        found.append((child, cls.value, user32.GetDlgCtrlID(child), text.value))
        return True

    user32.EnumChildWindows(hwnd, each, 0)
    return found


def confirm_once() -> list[str]:
    """Нажать «Да» во всех таких окнах Outlook; вернуть их заголовки и первую строку текста."""
    user32 = ctypes.windll.user32
    done = []
    for hwnd, pid, cls, title in _windows():
        if cls != "#32770" or not any(t in title.casefold() for t in TITLES):
            continue
        if not _image(pid).casefold().endswith("\\outlook.exe"):
            continue
        kids = _children(hwnd)
        text = "\n".join(k[3] for k in kids if "button" not in k[1].casefold()).casefold()
        if not any(t in text for t in TEXTS):
            continue
        yes = [k for k in kids if "button" in k[1].casefold()
               and (k[2] == IDYES or k[3].replace("&", "").strip().casefold() in YES)]
        if not yes:
            continue
        user32.PostMessageW(hwnd, WM_COMMAND, yes[0][2] & 0xFFFF, yes[0][0])  # старшее слово 0 = BN_CLICKED
        first = next((k[3] for k in kids if len(k[3]) > 20), "")
        done.append(f"«{title}»: {first[:120]}")
    return done


def watch(log=print) -> None:
    """Фон на всё время работы приложения: раз в 2 с ищем окно и жмём «Да»; каждое нажатие — в app.log."""
    seen: dict[str, float] = {}
    while True:
        time.sleep(2)
        try:
            for item in confirm_once():
                if time.monotonic() - seen.get(item, -1e9) > 600:  # одно и то же окно — в журнал раз в 10 мин
                    log(f"Outlook: нажал «Да» в окне {item}")
                seen[item] = time.monotonic()
        except Exception:  # noqa: BLE001 — фон не должен падать
            pass
