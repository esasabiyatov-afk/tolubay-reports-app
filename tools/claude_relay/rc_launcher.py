"""Автозапуск Remote Control: держит `claude remote-control` поднятым на рабочем ПК.

Зачем: чтобы рабочий ПК всегда был виден на claude.ai/code и можно было работать из дома, не включая руками.
Запуск: «Автозагрузка» ставит ярлык на pythonw этот файл (ярлык создаёт rc-setup.ps1). Работает скрыто,
один экземпляр (замок 127.0.0.1:8797, TOLUBAY_RC_PORT). Поднимает `claude remote-control` в папке проекта;
процесс вышел — поднимает снова с паузой. Журнал — %LOCALAPPDATA%\\TolubayClaudeRemote\\rc.log.

ВАЖНО: первый запуск сделать руками в обычном окне (см. CLAUDE.md, раздел Remote Control) — там один раз
принимается «доверять папке» и выполняется вход; после этого автозапуск работает без подтверждений.
Менять этот файл как можно реже.
"""
import os
import shutil
import socket
import subprocess
import time
from pathlib import Path

HERE = Path(__file__).resolve().parent
PROJECT = HERE.parents[1]                       # tools\claude_relay -> корень проекта (доверенная папка)
WORK = Path(os.environ.get("LOCALAPPDATA", str(PROJECT))) / "TolubayClaudeRemote"
LOG = WORK / "rc.log"
NAME = os.environ.get("TOLUBAY_RC_NAME", "Tolubay рабочий ПК")
PORT = int(os.environ.get("TOLUBAY_RC_PORT", 8797))
HEALTHY = 60                                    # проработал столько секунд — считаем, что поднялся нормально
RESTART_PAUSE = 15                              # пауза перед перезапуском, чтобы не молотить впустую
NO_WINDOW = getattr(subprocess, "CREATE_NO_WINDOW", 0)


def log(msg):
    WORK.mkdir(parents=True, exist_ok=True)
    try:
        if LOG.exists() and LOG.stat().st_size > 2 * 1024 * 1024:
            os.replace(LOG, LOG.with_suffix(".log.1"))
    except OSError:
        pass
    with open(LOG, "a", encoding="utf-8") as f:
        f.write(time.strftime("%d.%m.%Y %H:%M:%S ") + msg + "\n")


def find_claude():
    """Путь к claude CLI (как в PATH сотрудника); None — не нашли."""
    exe = shutil.which("claude")
    if exe:
        return exe
    # запасной поиск на случай, если PATH у pythonw урезан
    for base in (os.environ.get("APPDATA", ""), os.environ.get("LOCALAPPDATA", ""),
                 os.environ.get("ProgramFiles", ""), os.environ.get("USERPROFILE", "")):
        if not base:
            continue
        for sub in ("npm\\claude.cmd", "claude\\claude.exe", ".local\\bin\\claude.exe",
                    "Programs\\claude\\claude.exe"):
            cand = Path(base) / sub
            if cand.exists():
                return str(cand)
    return None


def command(exe):
    """Команда запуска remote-control (для .cmd/.bat нужен cmd /c)."""
    args = ["remote-control", "--name", NAME]
    if exe.lower().endswith((".cmd", ".bat")):
        return ["cmd", "/c", exe] + args
    return [exe] + args


def main():
    lock = socket.socket()
    try:
        lock.bind(("127.0.0.1", PORT))          # второй держатель не нужен
    except OSError:
        return
    exe = find_claude()
    if not exe:
        log("claude CLI не найден в PATH — Remote Control не запустить. Проверьте установку claude на этом ПК.")
        return
    log(f"старт, claude: {exe}, имя устройства: {NAME}")
    proc = None
    try:
        while True:
            started = time.time()
            try:
                proc = subprocess.Popen(command(exe), cwd=str(PROJECT),
                                        stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL,
                                        stderr=subprocess.DEVNULL, creationflags=NO_WINDOW)
            except OSError as e:
                log(f"не удалось запустить claude remote-control: {e}")
                time.sleep(RESTART_PAUSE)
                continue
            code = proc.wait()
            proc = None
            worked = int(time.time() - started)
            if worked >= HEALTHY:
                log(f"remote-control завершился (код {code}) через {worked} с — перезапуск")
            else:
                log(f"remote-control завершился сразу (код {code}, {worked} с) — пауза {RESTART_PAUSE} с и перезапуск")
            time.sleep(RESTART_PAUSE)
    except KeyboardInterrupt:
        pass
    finally:
        if proc and proc.poll() is None:
            subprocess.run(["taskkill", "/T", "/F", "/PID", str(proc.pid)],
                           capture_output=True, creationflags=NO_WINDOW)


if __name__ == "__main__":
    main()
