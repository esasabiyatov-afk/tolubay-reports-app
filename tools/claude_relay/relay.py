"""Claude Code через сетевой диск: задания с ПК без интернета выполняет этот ПК (проект, АБС, git, сборка).

Другой ПК (chat.ps1) кладёт inbox\\<id>.ask.json,
здесь задание уходит в `claude -p` в папке проекта; ход работы — outbox\\<id>.progress.txt,
итог — outbox\\<id>.answer.json. inbox\\<id>.cancel — остановить. host.json — «на связи».
Запуск: pythonw relay.py [папка на сетевом диске]
"""
import json
import os
import queue
import shutil
import socket
import subprocess
import sys
import threading
import time
from pathlib import Path

SHARE = Path(sys.argv[1] if len(sys.argv) > 1 else r"R:\Отчеты Правлению\УБУиО\Актпас\Tolubay-Passive\claude-chat")
PROJECT = Path(__file__).resolve().parents[2]
WORK = Path(os.environ.get("LOCALAPPDATA", str(PROJECT))) / "TolubayClaudeRelay"
STATE = WORK / "sessions.json"
LOG = WORK / "relay.log"
CLAUDE = shutil.which("claude") or str(Path.home() / ".local" / "bin" / "claude.exe")
TIMEOUT = 2 * 3600
KEEP_DAYS = 7

SYSTEM = (
    "Пользователь пишет с другого компьютера без интернета; задания и ответы передаются файлами через "
    "сетевой диск, ты работаешь на рабочем ПК в папке проекта. Посреди работы ответа "
    "получить нельзя, поэтому не останавливайся ради вопроса: делай всё, что можно сделать без ответа. "
    "Вопросы задавай в итоговом ответе, в конце — пользователь ответит следующим сообщением в этом же "
    "разговоре, и ты продолжишь. "
    "Окно у него простое: итог пиши коротким обычным текстом, без markdown-таблиц. На этом ПК может "
    "параллельно работать человек — не закрывай чужие окна и программы."
)


def log(msg):
    WORK.mkdir(parents=True, exist_ok=True)
    with open(LOG, "a", encoding="utf-8") as f:
        f.write(time.strftime("%d.%m.%Y %H:%M:%S ") + msg + "\n")


def read_json(p, default):
    try:
        return json.loads(Path(p).read_text(encoding="utf-8-sig"))
    except Exception:
        return default


def write_json(p, data):
    p = Path(p)
    tmp = p.with_name(p.name + ".tmp")
    tmp.write_text(json.dumps(data, ensure_ascii=False, indent=1), encoding="utf-8")
    os.replace(tmp, p)


def heartbeat(busy=""):
    write_json(SHARE / "host.json", {"time": time.time(), "pc": os.environ.get("COMPUTERNAME", ""), "busy": busy})


def step_line(block):
    """Короткая строка хода работы из события stream-json."""
    if block.get("type") == "text":
        t = " ".join(block.get("text", "").split())
        return t[:300] if t else ""
    if block.get("type") == "tool_use":
        inp = block.get("input") or {}
        what = (inp.get("command") or inp.get("file_path") or inp.get("pattern") or inp.get("url")
                or inp.get("query") or inp.get("description") or "")
        return f"→ {block.get('name')}: {' '.join(str(what).split())[:200]}"
    return ""


def run_claude(rid, text, session, progress):
    cmd = [CLAUDE, "-p", "--output-format", "stream-json", "--verbose",
           "--permission-mode", "bypassPermissions", "--append-system-prompt", SYSTEM]
    if session:
        cmd += ["--resume", session]
    proc = subprocess.Popen(cmd, cwd=PROJECT, stdin=subprocess.PIPE, stdout=subprocess.PIPE,
                            stderr=subprocess.PIPE, creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    proc.stdin.write(text.encode("utf-8"))
    proc.stdin.close()
    lines = queue.Queue()
    threading.Thread(target=lambda: [lines.put(x) for x in proc.stdout] + [lines.put(None)], daemon=True).start()
    result, start, last_beat = None, time.time(), 0
    cancel = SHARE / "inbox" / (rid + ".cancel")
    while True:
        if time.time() - last_beat > 5:
            heartbeat(rid)
            last_beat = time.time()
        if cancel.exists() or time.time() - start > TIMEOUT:
            stopped = cancel.exists()
            subprocess.run(["taskkill", "/T", "/F", "/PID", str(proc.pid)], capture_output=True,
                           creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
            cancel.unlink(missing_ok=True)
            raise RuntimeError("Остановлено по кнопке «Стоп»." if stopped else "Работа шла больше 2 часов — остановлено.")
        try:
            raw = lines.get(timeout=1)
        except queue.Empty:
            continue
        if raw is None:
            break
        try:
            ev = json.loads(raw.decode("utf-8", "replace"))
        except ValueError:
            continue
        if ev.get("type") == "assistant":
            for b in (ev.get("message") or {}).get("content") or []:
                s = step_line(b)
                if s:
                    progress(s)
        elif ev.get("type") == "result":
            result = ev
    proc.wait()
    if result is None:
        err = proc.stderr.read().decode("utf-8", "replace").strip()
        raise RuntimeError(err[-500:] or "Claude не ответил")
    if result.get("is_error"):
        raise RuntimeError(result.get("result") or "ошибка Claude")
    return result.get("result") or "", result.get("session_id")


def handle(ask_path):
    rid = ask_path.name[:-len(".ask.json")]
    work_path = ask_path.with_name(rid + ".work.json")
    try:
        os.replace(ask_path, work_path)
    except OSError:
        return
    req = read_json(work_path, {})
    answer = {"id": rid, "time": time.time()}
    text = (req.get("text") or "").strip()
    conv = req.get("conv") or rid
    names = req.get("files") or []
    if names:
        dst = WORK / "files" / rid
        dst.mkdir(parents=True, exist_ok=True)
        for n in names:
            try:
                shutil.copy2(SHARE / "files" / rid / n, dst / n)
            except OSError as e:
                log(f"{rid}: файл {n}: {e}")
        text += "\n\nПриложенные файлы: " + ", ".join(str(dst / n) for n in names)
    text = f"[Задание с ПК {req.get('pc', '?')} (пользователь {req.get('user', '?')}), " \
           f"выполняешь на рабочем ПК {os.environ.get('COMPUTERNAME', '')}]\n\n" + text
    prog_path = SHARE / "outbox" / (rid + ".progress.txt")

    def progress(line):
        with open(prog_path, "a", encoding="utf-8") as f:
            f.write(line + "\n")

    log(f"{rid}: задание с {req.get('pc', '?')} ({len(text)} симв.)")
    sessions = read_json(STATE, {})
    try:
        try:
            result, sid = run_claude(rid, text, sessions.get(conv), progress)
        except RuntimeError as e:
            if not sessions.get(conv) or "Остановлено" in str(e) or "2 часов" in str(e):
                raise
            result, sid = run_claude(rid, text, None, progress)  # старый разговор пропал — начать новый
        if sid:
            sessions[conv] = sid
            write_json(STATE, sessions)
        answer["text"] = result
    except Exception as e:
        answer["error"] = str(e)
    write_json(SHARE / "outbox" / (rid + ".answer.json"), answer)
    work_path.unlink(missing_ok=True)
    log(f"{rid}: {'ошибка: ' + answer['error'] if 'error' in answer else 'готово'}")


def cleanup():
    old = time.time() - KEEP_DAYS * 86400
    for d in (SHARE / "outbox", SHARE / "files", WORK / "files"):
        if not d.exists():
            continue
        for p in d.iterdir():
            try:
                if p.stat().st_mtime < old:
                    shutil.rmtree(p) if p.is_dir() else p.unlink()
            except OSError:
                pass


def main():
    lock = socket.socket()
    try:
        lock.bind(("127.0.0.1", 8799))  # второй экземпляр не запускаем
    except OSError:
        return
    WORK.mkdir(parents=True, exist_ok=True)
    log(f"старт, папка {SHARE}, проект {PROJECT}, claude {CLAUDE}")
    # задание, брошенное посреди работы (ПК перезагрузили), — заново
    for p in SHARE.glob("inbox/*.work.json"):
        try:
            os.replace(p, p.with_name(p.name.replace(".work.json", ".ask.json")))
        except OSError:
            pass
    last_clean = 0
    while True:
        try:
            for d in ("inbox", "outbox", "files"):
                (SHARE / d).mkdir(parents=True, exist_ok=True)
            heartbeat()
            for p in sorted((SHARE / "inbox").glob("*.ask.json"), key=lambda x: x.stat().st_mtime):
                handle(p)
            for p in (SHARE / "inbox").glob("*.cancel"):  # «Стоп» для уже законченного
                if p.stat().st_mtime < time.time() - 60:
                    p.unlink(missing_ok=True)
            if time.time() - last_clean > 3600:
                cleanup()
                last_clean = time.time()
        except Exception as e:
            log(f"ошибка цикла: {e}")
        time.sleep(3)


if __name__ == "__main__":
    main()
