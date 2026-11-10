"""Сторож relay: новая версия (папка проекта) или запасная (последняя, что работала).

Этот файл менять как можно реже: его запускает «Автозагрузка», и он должен работать всегда.
- Запускает relay из tools\\claude_relay (новая версия). Упала или зависла (нет признака жизни 3 мин) —
  включает запасную копию из %LOCALAPPDATA%\\TolubayClaudeRelay\\stable, пишет об этом в claude-chat\\notice.json
  (окно чата показывает) и кладёт Claude задание починить новую версию (не больше 2 попыток на одну ошибку).
- Новую версию поправили (файлы изменились) — запасная выходит между заданиями, сторож пробует новую снова.
- Новая версия проработала 10 мин без сбоев — она становится запасной.
Запуск: pythonw supervisor.py [папка claude-chat]
"""
import json
import os
import shutil
import socket
import subprocess
import sys
import time
from pathlib import Path

HERE = Path(__file__).resolve().parent
PROJECT = HERE.parents[1]
ARGS = [a for a in sys.argv[1:] if not a.startswith("--")]
SHARE = Path(ARGS[0] if ARGS else r"R:\Отчеты Правлению\УБУиО\Актпас\Tolubay-Passive\claude-chat")
WORK = Path(os.environ.get("TOLUBAY_WORK") or Path(os.environ.get("LOCALAPPDATA", str(PROJECT))) / "TolubayClaudeRelay")
STABLE = WORK / "stable"
FILES = ("relay.py", "net_worker.py", "net_tunnel.py")
ALIVE = WORK / "alive"           # relay обновляет раз в несколько секунд
STDERR = WORK / "relay-stderr.txt"
LAST_ERROR = WORK / "new-version-error.txt"  # почему упала новая версия (запасная видит это в заданиях)
HUNG = 180                        # без признака жизни столько секунд — завис
HEALTHY = 600                     # столько проработала без сбоев — годится в запасные
MAX_REPAIRS = 2
# Windows закрыл процесс при выключении/выходе (0x40010004) или не дал запуститься во время выхода (0xC000026B) —
# не сбой relay
SHUTDOWN_CODES = (0x40010004, 0xC000026B)
PY = str(Path(sys.executable).with_name("python.exe"))  # pythonw -> python.exe рядом (Python_portable)


def log(msg):
    WORK.mkdir(parents=True, exist_ok=True)
    with open(WORK / "relay.log", "a", encoding="utf-8") as f:
        f.write(time.strftime("%d.%m.%Y %H:%M:%S ") + "[сторож] " + msg + "\n")


def stamp(folder):
    """Отпечаток версии: время изменения файлов relay."""
    return tuple((folder / n).stat().st_mtime if (folder / n).exists() else 0 for n in FILES)


def notice(text):
    try:
        tmp = SHARE / "notice.json.tmp"
        tmp.write_text(json.dumps({"time": time.time(), "text": text}, ensure_ascii=False), encoding="utf-8")
        os.replace(tmp, SHARE / "notice.json")
    except OSError:
        pass


def promote():
    """Новая версия работает — сделать её запасной."""
    STABLE.mkdir(parents=True, exist_ok=True)
    for n in FILES:
        shutil.copy2(HERE / n, STABLE / n)
    log("новая версия стала запасной")


def error_tail():
    try:
        text = STDERR.read_text(encoding="utf-8", errors="replace").strip()
    except OSError:
        text = ""
    return text[-1500:] or "(relay завершился без сообщения об ошибке или завис)"


def request_repair(err, attempt):
    """Задание Claude: починить новую версию relay (его выполнит запасная)."""
    rid = time.strftime("%Y%m%d-%H%M%S") + "-relay-repair"
    text = (
        f"Автоматическое задание (попытка {attempt} из {MAX_REPAIRS}). Новая версия relay в tools\\claude_relay "
        "упала или зависла, сейчас работает запасная копия. Ошибка:\n\n" + err + "\n\n"
        "Найди причину и исправь код в tools\\claude_relay так, чтобы relay снова запускался и работал. "
        f"Python — {PY} (команда python на этом ПК — пустышка Windows). Проверь: {PY} -m pyflakes "
        f"tools\\claude_relay и пробный импорт ({PY} -c \"import sys; sys.path.insert(0, '.'); import relay, "
        "net_worker\" из папки tools\\claude_relay). Запускать relay самому не нужно — после сохранения сторож сам попробует "
        "новую версию. Сохрани в git. Ничего другого не меняй. Итог — коротко, что было и что исправил."
    )
    req = {"id": rid, "conv": "relay-repair", "text": text, "files": [], "pc": "рабочий ПК (сторож)", "user": "сторож"}
    try:
        tmp = SHARE / "inbox" / (rid + ".tmp")
        tmp.write_text(json.dumps(req, ensure_ascii=False), encoding="utf-8")
        os.replace(tmp, SHARE / "inbox" / (rid + ".ask.json"))
    except OSError as e:
        log(f"не удалось поставить задание на починку: {e}")


def run_once(folder, mode):
    """Запустить relay из папки и ждать. Вернуть (код выхода, сколько проработал, завис ли)."""
    env = dict(os.environ, TOLUBAY_PROJECT=str(PROJECT), TOLUBAY_WATCH=str(HERE), TOLUBAY_MODE=mode)
    cmd = [sys.executable, str(folder / "relay.py")] + ARGS
    started = time.time()
    try:
        ALIVE.unlink()
    except OSError:
        pass
    with open(STDERR, "w", encoding="utf-8") as err:
        proc = subprocess.Popen(cmd, cwd=str(folder), env=env, stderr=err, stdout=subprocess.DEVNULL,
                                creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
        promoted = cleared = False
        while proc.poll() is None:
            time.sleep(5)
            last = ALIVE.stat().st_mtime if ALIVE.exists() else started
            if time.time() - last > HUNG:
                log(f"relay ({mode}) не подаёт признаков жизни {HUNG} с — завис, перезапуск")
                subprocess.run(["taskkill", "/T", "/F", "/PID", str(proc.pid)], capture_output=True,
                               creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
                proc.wait()
                return -1, time.time() - started, True
            if mode == "new" and not cleared and time.time() - started > 60:
                cleared = True  # новая версия держится — предупреждение в окне больше не нужно
                notice("")
                try:
                    LAST_ERROR.unlink()
                except OSError:
                    pass
            if mode == "new" and not promoted and time.time() - started > HEALTHY and stamp(HERE) != stamp(STABLE):
                promote()
                promoted = True
    return proc.returncode, time.time() - started, False


def main():
    lock = socket.socket()
    try:
        lock.bind(("127.0.0.1", int(os.environ.get("TOLUBAY_SUP_PORT", 8798))))  # второй сторож не нужен
    except OSError:
        return
    if not (STABLE / "relay.py").exists():
        promote()  # первая запасная — то, что есть сейчас
    log("старт")
    failed_stamp, repairs, last_err = None, 0, ""
    while True:
        use_new = stamp(HERE) != failed_stamp
        folder, mode = (HERE, "new") if use_new else (STABLE, "stable")
        code, worked, hung = run_once(folder, mode)
        if code == 0 and not hung:
            continue  # relay вышел сам: код изменился — запустить снова (новую версию)
        if code in SHUTDOWN_CODES:
            log(f"relay ({mode}) закрыт Windows (выключение/выход) — это не сбой")
            time.sleep(5)
            continue
        log(f"relay ({mode}) завершился с кодом {code} через {int(worked)} с")
        if mode == "new":
            failed_stamp = stamp(HERE)
            err = error_tail()
            try:
                LAST_ERROR.write_text(err, encoding="utf-8")
            except OSError:
                pass
            if err != last_err:
                last_err, repairs = err, 0
            text = ("Новая версия «почтальона» сломалась — работает запасная, задания выполняются как обычно. "
                    "Ошибка: " + err[-400:])
            if repairs < MAX_REPAIRS:
                repairs += 1
                request_repair(err, repairs)
                text += f"\n\nClaude сам пытается её починить (попытка {repairs} из {MAX_REPAIRS})."
            else:
                text += "\n\nСам починить не смог — напишите Claude, что нужно исправить."
            notice(text)
            log("включаю запасную версию")
        time.sleep(5)


if __name__ == "__main__":
    main()
