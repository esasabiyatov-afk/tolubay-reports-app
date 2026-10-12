"""Remote Control: Claude Code этого ПК доступен из дома через https://claude.ai/code (тот же аккаунт Claude).

Держит `claude remote-control` запущенным (скрыто), перезапускает, если он вышел, и не даёт ПК уснуть.
Связь только исходящая (как обычный сайт) — порты на этом ПК не открываются.
Запуск: pythonw rc_keeper.py (ярлык «Claude remote» в «Автозагрузке»).
"""
import ctypes
import os
import shutil
import socket
import subprocess
import time
from pathlib import Path

PROJECT = Path(__file__).resolve().parents[2]
WORK = Path(os.environ.get("LOCALAPPDATA", str(PROJECT))) / "TolubayClaudeRelay"
LOG = WORK / "remote.log"
CLAUDE = shutil.which("claude") or str(Path.home() / ".local" / "bin" / "claude.exe")
NAME = "Рабочий ПК Tolubay"


def log(msg):
    WORK.mkdir(parents=True, exist_ok=True)
    try:
        if LOG.stat().st_size > 1024 * 1024:
            os.replace(LOG, LOG.with_name("remote.log.1"))
    except OSError:
        pass
    with open(LOG, "a", encoding="utf-8") as f:
        f.write(time.strftime("%d.%m.%Y %H:%M:%S ") + msg + "\n")


def main():
    lock = socket.socket()
    try:
        lock.bind(("127.0.0.1", 8797))  # второй экземпляр не нужен
    except OSError:
        return
    try:  # не давать ПК уснуть (настройки Windows не меняем)
        ctypes.windll.kernel32.SetThreadExecutionState(0x80000000 | 0x00000001)
    except Exception:
        pass
    cmd = [CLAUDE, "remote-control", "--name", NAME, "--permission-mode", "acceptEdits", "--chrome"]
    while True:
        started = time.time()
        log("remote-control: запуск")
        with open(WORK / "remote-out.txt", "wb") as out:
            proc = subprocess.Popen(cmd, cwd=PROJECT, stdout=out, stderr=subprocess.STDOUT,
                                    creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
            code = proc.wait()
        log(f"remote-control вышел (код {code})")
        # частые падения (нет интернета, слетел вход) — ждать дольше, не долбить
        time.sleep(10 if time.time() - started > 300 else 60)


if __name__ == "__main__":
    main()
