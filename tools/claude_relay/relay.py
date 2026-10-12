"""Claude через сетевой диск: этот ПК (с интернетом и Claude) отвечает на вопросы с других ПК.

Другой ПК (chat.ps1) кладёт inbox\\<id>.ask.json, здесь вопрос уходит в `claude -p`,
ответ — outbox\\<id>.answer.json. host.json — «на связи» (обновляется раз в 3 с).
Запуск: pythonw relay.py [папка на сетевом диске]
"""
import json
import os
import shutil
import subprocess
import sys
import time
from pathlib import Path

SHARE = Path(sys.argv[1] if len(sys.argv) > 1 else r"R:\Отчеты Правлению\УБУиО\Актпас\Tolubay-Passive\claude-chat")
HERE = Path(__file__).resolve().parent
WORK = Path(os.environ.get("LOCALAPPDATA", str(HERE))) / "TolubayClaudeRelay"
STATE = WORK / "sessions.json"
LOG = WORK / "relay.log"
CLAUDE = shutil.which("claude") or str(Path.home() / ".local" / "bin" / "claude.exe")
TIMEOUT = 15 * 60
KEEP_DAYS = 7

SYSTEM = (
    "Ты отвечаешь сотруднику банка, который пишет с другого компьютера без интернета; вопросы и ответы "
    "передаются файлами через сетевой диск. На том компьютере ты ничего сделать не можешь — только ответить "
    "текстом. Отвечай по-русски, просто и коротко, обычным текстом без markdown-таблиц. "
    "Приложенные файлы лежат в папке files\\<id> в текущей папке."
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


def ask_claude(text, session):
    cmd = [CLAUDE, "-p", "--output-format", "json", "--append-system-prompt", SYSTEM,
           "--allowedTools", "Read Glob Grep WebSearch WebFetch"]
    if session:
        cmd += ["--resume", session]
    r = subprocess.run(cmd, input=text.encode("utf-8"), cwd=WORK, capture_output=True,
                       timeout=TIMEOUT, creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    out = r.stdout.decode("utf-8", "replace").strip()
    try:
        data = json.loads(out.splitlines()[-1])
    except Exception:
        raise RuntimeError((out or r.stderr.decode("utf-8", "replace")).strip()[-500:] or "Claude не ответил")
    if data.get("is_error"):
        raise RuntimeError(data.get("result") or "ошибка Claude")
    return data.get("result") or "", data.get("session_id")


def handle(ask_path):
    rid = ask_path.name[:-len(".ask.json")]
    work_path = ask_path.with_name(rid + ".work.json")
    try:
        os.replace(ask_path, work_path)
    except OSError:
        return
    req = read_json(work_path, {})
    text = (req.get("text") or "").strip()
    conv = req.get("conv") or rid
    names = req.get("files") or []
    if names:
        src = SHARE / "files" / rid
        dst = WORK / "files" / rid
        dst.mkdir(parents=True, exist_ok=True)
        for n in names:
            try:
                shutil.copy2(src / n, dst / n)
            except OSError as e:
                log(f"{rid}: файл {n}: {e}")
        text += "\n\nПриложенные файлы: " + ", ".join(f"files\\{rid}\\{n}" for n in names)
    log(f"{rid}: вопрос с {req.get('pc', '?')} ({len(text)} симв.)")
    sessions = read_json(STATE, {})
    answer = {"id": rid, "time": time.time()}
    try:
        try:
            result, sid = ask_claude(text, sessions.get(conv))
        except RuntimeError:
            if not sessions.get(conv):
                raise
            result, sid = ask_claude(text, None)  # старый разговор пропал — начать новый
        if sid:
            sessions[conv] = sid
            write_json(STATE, sessions)
        answer["text"] = result
    except subprocess.TimeoutExpired:
        answer["error"] = "Claude думал слишком долго (больше 15 минут). Спросите короче."
    except Exception as e:
        answer["error"] = str(e)
    write_json(SHARE / "outbox" / (rid + ".answer.json"), answer)
    try:
        work_path.unlink()
    except OSError:
        pass
    log(f"{rid}: {'ошибка: ' + answer['error'] if 'error' in answer else 'ответ отправлен'}")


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
    WORK.mkdir(parents=True, exist_ok=True)
    log(f"старт, папка {SHARE}, claude {CLAUDE}")
    last_clean = 0
    while True:
        try:
            for d in ("inbox", "outbox", "files"):
                (SHARE / d).mkdir(parents=True, exist_ok=True)
            write_json(SHARE / "host.json", {"time": time.time(), "pc": os.environ.get("COMPUTERNAME", "")})
            # недоделанные (приложение закрыли посреди ответа) — заново
            for p in (SHARE / "inbox").glob("*.work.json"):
                if p.stat().st_mtime < time.time() - TIMEOUT - 60:
                    os.replace(p, p.with_name(p.name.replace(".work.json", ".ask.json")))
            for p in sorted((SHARE / "inbox").glob("*.ask.json"), key=lambda x: x.stat().st_mtime):
                handle(p)
                write_json(SHARE / "host.json", {"time": time.time(), "pc": os.environ.get("COMPUTERNAME", "")})
            if time.time() - last_clean > 3600:
                cleanup()
                last_clean = time.time()
        except Exception as e:
            log(f"ошибка цикла: {e}")
        time.sleep(3)


if __name__ == "__main__":
    main()
