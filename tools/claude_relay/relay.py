"""Claude Code через сетевой диск: задания с ПК без интернета выполняет этот ПК (проект, АБС, git, сборка).

Другой ПК (chat.ps1) кладёт inbox\\<id>.ask.json,
здесь задание уходит в `claude -p` в папке проекта; ход работы — outbox\\<id>.progress.txt,
итог — outbox\\<id>.answer.json. inbox\\<id>.cancel — остановить. host.json — «на связи».
Запуск: pythonw relay.py [папка на сетевом диске]
"""
import json
import os
import queue
import re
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
    "параллельно работать человек — не закрывай чужие окна и программы. "
    "Пользователь видит в окне текст, а также картинки и файлы, которые ты сохранишь в папку для показа "
    "(путь — в начале задания): PNG/JPG показываются картинкой, остальное — ссылкой. Когда проверяешь "
    "вёрстку или результат, сохраняй туда снимок. Снимок страницы: "
    "\"C:\\Program Files\\Google\\Chrome\\Application\\chrome.exe\" --headless=new --disable-gpu "
    "--window-size=1400,900 --screenshot=<файл.png> <адрес>; снимок экрана или окна — PowerShell "
    "(System.Drawing, CopyFromScreen). Браузер с входами пользователя — Claude in Chrome."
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
    """Запись через .tmp; если файл сейчас читает окно на другом ПК (диск его держит) — повторить."""
    p = Path(p)
    tmp = p.with_name(p.name + ".tmp")
    tmp.write_text(json.dumps(data, ensure_ascii=False, indent=1), encoding="utf-8")
    for i in range(20):
        try:
            os.replace(tmp, p)
            return
        except PermissionError:
            time.sleep(0.1 + i * 0.05)
    os.replace(tmp, p)


def heartbeat(busy=""):
    try:  # «на связи» — не повод ронять задание
        write_json(SHARE / "host.json", {"time": time.time(), "pc": os.environ.get("COMPUTERNAME", ""), "busy": busy})
    except OSError:
        pass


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


def run_claude(rid, text, session, progress, cwd=PROJECT, fork=False):
    cmd = [CLAUDE, "-p", "--output-format", "stream-json", "--verbose", "--chrome",
           "--permission-mode", "bypassPermissions", "--append-system-prompt", SYSTEM]
    if session:
        cmd += ["--resume", session] + (["--fork-session"] if fork else [])
    proc = subprocess.Popen(cmd, cwd=cwd, stdin=subprocess.PIPE, stdout=subprocess.PIPE,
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
    show_dir = SHARE / "outbox" / (rid + "-files")
    show_dir.mkdir(parents=True, exist_ok=True)
    text = f"[Задание с ПК {req.get('pc', '?')} (пользователь {req.get('user', '?')}), " \
           f"выполняешь на рабочем ПК {os.environ.get('COMPUTERNAME', '')}. " \
           f"Папка для показа картинок и файлов: {show_dir}]\n\n" + text
    prog_path = SHARE / "outbox" / (rid + ".progress.txt")

    def progress(line):
        for i in range(20):  # окно на другом ПК может как раз читать файл
            try:
                with open(prog_path, "a", encoding="utf-8") as f:
                    f.write(line + "\n")
                return
            except PermissionError:
                time.sleep(0.1 + i * 0.05)

    log(f"{rid}: задание с {req.get('pc', '?')} ({len(text)} симв.)")
    sessions = read_json(STATE, {})
    cur = sessions.get(conv)
    if isinstance(cur, str):
        cur = {"sid": cur, "cwd": str(PROJECT)}
    fork = False
    if not cur and conv.startswith("s:"):  # разговор этого ПК из списка «Чаты…»
        sid0 = conv[2:]
        chat = next((c for c in read_json(SHARE / "chats" / "index.json", []) if c.get("id") == sid0), {})
        ours = any((v if isinstance(v, str) else v.get("sid")) == sid0 for v in sessions.values())
        cur = {"sid": sid0, "cwd": chat.get("cwd") or str(PROJECT)}
        fork = not ours  # начатый в приложении — продолжаем копией, чтобы не мешать открытому окну
    cwd = cur["cwd"] if cur and Path(cur["cwd"]).exists() else str(PROJECT)
    try:
        try:
            result, sid = run_claude(rid, text, cur and cur["sid"], progress, cwd, fork)
        except RuntimeError as e:
            if not cur or "Остановлено" in str(e) or "2 часов" in str(e):
                raise
            progress("(старый разговор не найден — начат новый)")
            result, sid = run_claude(rid, text, None, progress, cwd)
        if sid:
            sessions[conv] = {"sid": sid, "cwd": cwd}
            write_json(STATE, sessions)
        answer["text"] = result
    except Exception as e:
        answer["error"] = str(e)
    write_json(SHARE / "outbox" / (rid + ".answer.json"), answer)
    work_path.unlink(missing_ok=True)
    log(f"{rid}: {'ошибка: ' + answer['error'] if 'error' in answer else 'готово'}")


CLAUDE_PROJECTS = Path.home() / ".claude" / "projects"
CHATS_MAX = 40
_chat_cache = {}  # путь -> mtime уже выгруженного


def _clean_text(s):
    s = re.sub(r"<system-reminder>.*?</system-reminder>", "", s, flags=re.S)
    s = re.sub(r"<!--.*?-->", "", s, flags=re.S)
    s = re.sub(r"^\[Задание с ПК [^\]]*\]\s*", "", s.strip())
    return s.strip()


def parse_session(path):
    """(название, папка, переписка в формате окна чата) из файла разговора Claude Code."""
    title, first, cwd, parts = "", "", "", []
    with open(path, encoding="utf-8") as f:
        for line in f:
            try:
                d = json.loads(line)
            except ValueError:
                continue
            t = d.get("type")
            if t == "custom-title":
                title = d.get("customTitle") or title
            if t not in ("user", "assistant") or d.get("isSidechain") or d.get("isMeta"):
                continue
            cwd = d.get("cwd") or cwd
            content = (d.get("message") or {}).get("content")
            if isinstance(content, str):
                texts = [content]
            else:
                texts = [b.get("text", "") for b in content or [] if b.get("type") == "text"]
            text = _clean_text("\n".join(texts))
            if not text or text.startswith("<"):
                continue
            who = "Вы" if t == "user" else "Claude"
            if who == "Вы" and not first:
                first = " ".join(text.split())[:80]
            if parts and parts[-1][0] == who:
                parts[-1][1] += "\n\n" + text
            else:
                parts.append([who, text])
    body = "".join(f"### {w}\r\n{x[:6000]}\r\n\r\n" for w, x in parts)
    return title or first or path.stem, cwd, body


def export_chats():
    """Последние разговоры этого ПК -> chats\\index.json и chats\\<id>.txt на сетевом диске."""
    out = SHARE / "chats"
    out.mkdir(exist_ok=True)
    files = [p for p in CLAUDE_PROJECTS.glob("*/*.jsonl")
             if "TolubayClaudeRelay" not in p.parent.name and not p.parent.name.endswith("Local-Temp")]
    files = sorted(files, key=lambda p: p.stat().st_mtime, reverse=True)[:CHATS_MAX]
    index = read_json(out / "index.json", [])
    known = {c["id"]: c for c in index}
    items = []
    for p in files:
        mt = p.stat().st_mtime
        if _chat_cache.get(p) == mt and p.stem in known:
            items.append(known[p.stem])
            continue
        try:
            title, cwd, body = parse_session(p)
        except Exception as e:
            log(f"чат {p.stem}: {e}")
            continue
        if not body or not cwd or not Path(cwd).exists():
            continue
        (out / (p.stem + ".txt")).write_text(body, encoding="utf-8", newline="")
        _chat_cache[p] = mt
        items.append({"id": p.stem, "title": title, "time": mt, "cwd": cwd})
    write_json(out / "index.json", items)
    keep = {c["id"] for c in items}
    for p in out.glob("*.txt"):
        if p.stem not in keep:
            p.unlink(missing_ok=True)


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
    try:
        sys.path.insert(0, str(Path(__file__).resolve().parent))
        import net_worker
        threading.Thread(target=net_worker.run, args=(SHARE, log), daemon=True).start()
    except Exception as e:
        log(f"интернет-прокси не запущен: {e}")
    # задание, брошенное посреди работы (ПК перезагрузили), — заново
    for p in SHARE.glob("inbox/*.work.json"):
        try:
            os.replace(p, p.with_name(p.name.replace(".work.json", ".ask.json")))
        except OSError:
            pass
    last_clean = last_chats = 0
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
            if time.time() - last_chats > 60:
                try:
                    export_chats()
                except Exception as e:
                    log(f"выгрузка чатов: {e}")
                last_chats = time.time()
            if time.time() - last_clean > 3600:
                cleanup()
                last_clean = time.time()
        except Exception as e:
            log(f"ошибка цикла: {e}")
        time.sleep(3)


if __name__ == "__main__":
    main()
