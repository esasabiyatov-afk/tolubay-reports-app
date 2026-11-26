"""Claude Code через сетевой диск: задания с ПК без интернета выполняет этот ПК (проект, АБС, git, сборка).

Другой ПК (chat.ps1) кладёт inbox\\<id>.ask.json,
здесь задание уходит в `claude -p` в папке проекта; ход работы — outbox\\<id>.progress.txt,
итог — outbox\\<id>.answer.json. inbox\\<id>.cancel — остановить. host.json — «на связи».
Запускает его сторож supervisor.py (новая версия из проекта или запасная копия); relay не даёт ПК уснуть.
"""
import ctypes
import datetime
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
import zlib
from pathlib import Path

ARGS = [a for a in sys.argv[1:] if not a.startswith("--")]
SHARE = Path(ARGS[0] if ARGS else r"R:\Отчеты Правлению\УБУиО\Актпас\Tolubay-Passive\claude-chat")
PROJECT = Path(os.environ.get("TOLUBAY_PROJECT") or Path(__file__).resolve().parents[2])
# папка, за чьими файлами следим: изменились — выйти между заданиями (сторож запустит новую версию)
WATCH = Path(os.environ.get("TOLUBAY_WATCH") or Path(__file__).resolve().parent)
STABLE_MODE = os.environ.get("TOLUBAY_MODE") == "stable"
WORK = Path(os.environ.get("TOLUBAY_WORK") or Path(os.environ.get("LOCALAPPDATA", str(PROJECT))) / "TolubayClaudeRelay")
STATE = WORK / "sessions.json"
LOG = WORK / "relay.log"
CLAUDE = shutil.which("claude") or str(Path.home() / ".local" / "bin" / "claude.exe")

TIMEOUT = 2 * 3600
MODELS = {"opus", "sonnet", "haiku"}
EFFORTS = {"low", "medium", "high", "xhigh", "max"}
LIMIT_UNTIL = 0.0  # лимит Claude исчерпан — задания ждут до этого времени
NET_PROXY = ""  # задано (http://127.0.0.1:порт) — claude ходит в интернет через туннель на ПК с интернетом
NET_STARTED = False  # выход для claude уже поднят (net_proxy запущен) — второй раз не поднимаем
KEEP_DAYS = 7
COMPACT_AT = 80_000  # токенов в чате — дальше перед следующим заданием /compact
USAGE = {}  # расход лимита подписки для окна: s/w — % за 5 ч / неделю, sr/wr — когда сброс, t — когда узнали
LAST_COMPACT = {}  # compact_metadata последнего /compact (pre_tokens, post_tokens)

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
    "(System.Drawing, CopyFromScreen). Браузер с входами пользователя — Claude in Chrome. "
    "На ПК пользователя работает помощник: выполнить там команду PowerShell или Python, передать файл туда/оттуда — "
    "\"C:\\Users\\Карабаева Ж\\Documents\\Python_portable\\python.exe\" "
    "\"C:\\Users\\Карабаева Ж\\Documents\\tolubay-reports-app\\tools\\claude_relay\\remote.py\" (--help; "
    "многострочный код и кавычки — через -f файл). Там Windows 8.1 32-бит, PowerShell 4, Python 3.11 с R:. "
    "Как пользователь называет компьютеры: его ПК UBUIO_03_BO — «03», рабочий ПК с Claude Code OVO-MAIL — «ОВО»; "
    "в ответах называй их так же."
)


def log(msg):
    WORK.mkdir(parents=True, exist_ok=True)
    try:
        if LOG.stat().st_size > 2 * 1024 * 1024:  # журнал > 2 МБ — в relay.log.1
            os.replace(LOG, LOG.with_name("relay.log.1"))
    except OSError:
        pass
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
    try:  # признак жизни для сторожа (локально; R: может быть недоступен)
        (WORK / "alive").touch()
    except OSError:
        pass
    # размер чатов (токены) — окно показывает у кнопки «Сжать чат»
    ctx = {k: v["ctx"] for k, v in read_json(STATE, {}).items() if isinstance(v, dict) and v.get("ctx")}
    try:  # «на связи» — не повод ронять задание
        write_json(SHARE / "host.json", {"time": time.time(), "pc": os.environ.get("COMPUTERNAME", ""), "busy": busy,
                                         "limit_until": LIMIT_UNTIL if LIMIT_UNTIL > time.time() else 0,
                                         "usage": USAGE, "ctx": ctx})
    except OSError:
        pass


def fetch_usage():
    """Расход лимита подписки (как /usage в Claude Code) — тем же входом, что у claude; токен никуда не пишем."""
    try:
        import urllib.request
        c = json.loads((Path.home() / ".claude" / ".credentials.json").read_text(encoding="utf-8"))["claudeAiOauth"]
        if c.get("expiresAt", 0) / 1000 < time.time():
            return  # вход обновит сам claude при следующем задании
        req = urllib.request.Request("https://api.anthropic.com/api/oauth/usage", headers={
            "Authorization": "Bearer " + c["accessToken"], "anthropic-beta": "oauth-2025-04-20"})
        d = json.loads(urllib.request.urlopen(req, timeout=15).read().decode("utf-8"))

        def ts(s):
            return datetime.datetime.fromisoformat(s).timestamp() if s else 0
        for key, src in (("s", "five_hour"), ("w", "seven_day")):
            if d.get(src):
                USAGE[key] = d[src].get("utilization") or 0
                USAGE[key + "r"] = ts(d[src].get("resets_at"))
        USAGE["t"] = time.time()
    except Exception as e:
        log(f"лимит: не узнал ({str(e)[:100]})")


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


class LimitHit(Exception):
    """Лимит Claude исчерпан; until — когда пробовать снова."""

    def __init__(self, until):
        super().__init__("лимит")
        self.until = until


def limit_until(text):
    """Время сброса лимита из текста ошибки Claude или None, если это не лимит."""
    low = (text or "").lower()
    if "limit" not in low or not any(w in low for w in ("reset", "usage", "reached", "hit your")):
        return None
    m = re.search(r"\|(\d{10})\b", text)
    if m:
        return float(m.group(1)) + 60
    m = re.search(r"resets?\s+(?:at\s+)?(\d{1,2})(?::(\d{2}))?\s*(am|pm)?", low)
    if m:
        h, mi = int(m.group(1)), int(m.group(2) or 0)
        if m.group(3) == "pm" and h < 12:
            h += 12
        if m.group(3) == "am" and h == 12:
            h = 0
        now = datetime.datetime.now()
        at = now.replace(hour=h % 24, minute=mi, second=0, microsecond=0)
        if at <= now:
            at += datetime.timedelta(days=1)
        return at.timestamp() + 60
    return time.time() + 15 * 60  # время не указано — пробовать раз в 15 минут


def net_out_config():
    """Кубик «claude в интернет через туннель на ПК с интернетом» (когда свой инет урезан белым списком).
    Файл net-out.json: {"on": true, "exchange": "<общая папка, видят этот ПК и ПК-выход>", "port": 8088}.
    exchange — отдельная папка (не claude-chat), туннель лежит в <exchange>\\net. Выключено/нет файла — ничего не меняем."""
    for p in (SHARE / "net-out.json", Path(__file__).resolve().parent / "net-out.json"):
        try:
            c = json.loads(p.read_text(encoding="utf-8-sig"))
        except Exception:
            continue
        if c.get("on") and c.get("exchange"):
            return Path(c["exchange"]), int(c.get("port", 8088))
    return None, None


def ensure_net_out(log):
    """Поднять выход claude в интернет через туннель, если включён (net-out.json). Идемпотентно —
    зовётся при старте и раз в полминуты в цикле, чтобы включение настройкой подхватилось без перезапуска."""
    global NET_PROXY, NET_STARTED
    if NET_STARTED:
        return
    ex, port = net_out_config()
    if not ex:
        return
    NET_PROXY = f"http://127.0.0.1:{port}"
    try:
        import net_proxy
        threading.Thread(target=net_proxy.serve, args=(str(ex), port), daemon=True).start()
        NET_STARTED = True
        log(f"claude выходит в интернет через туннель: папка {ex}, прокси 127.0.0.1:{port}")
    except Exception as e:
        NET_PROXY = ""
        log(f"выход в интернет для claude не запущен: {e}")


def run_claude(rid, text, session, progress, cwd=PROJECT, fork=False, model="", effort=""):
    cmd = [CLAUDE, "-p", "--output-format", "stream-json", "--verbose", "--chrome",
           "--permission-mode", "bypassPermissions", "--append-system-prompt", SYSTEM]
    if model in MODELS:
        cmd += ["--model", model]
    if effort in EFFORTS:
        cmd += ["--effort", effort]
    if session:
        cmd += ["--resume", session] + (["--fork-session"] if fork else [])
    env = None
    if NET_PROXY:  # интернет у этого ПК урезан — claude ходит к Anthropic через туннель на ПК с интернетом
        env = os.environ.copy()
        for k in ("HTTP_PROXY", "HTTPS_PROXY", "http_proxy", "https_proxy"):
            env[k] = NET_PROXY
        # АБС и всё локальное/внутреннее — НАПРЯМУЮ, мимо чужого ПК (трафик АБС наружу не выпускаем)
        env["NO_PROXY"] = env["no_proxy"] = "localhost,127.0.0.1,ob.tolubay.kg,.tolubay.kg,.local,192.168.0.55"
        env.setdefault("CLAUDE_CODE_DISABLE_NONESSENTIAL_TRAFFIC", "1")  # меньше запросов через медленный файловый туннель
    proc = subprocess.Popen(cmd, cwd=cwd, env=env, stdin=subprocess.PIPE, stdout=subprocess.PIPE,
                            stderr=subprocess.PIPE, creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    proc.stdin.write(text.encode("utf-8"))
    proc.stdin.close()
    lines = queue.Queue()
    threading.Thread(target=lambda: [lines.put(x) for x in proc.stdout] + [lines.put(None)], daemon=True).start()
    result, start, last_beat, ctx = None, time.time(), 0, 0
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
            u = (ev.get("message") or {}).get("usage") or {}
            if u:
                ctx = sum(u.get(k) or 0 for k in ("input_tokens", "cache_creation_input_tokens",
                                                  "cache_read_input_tokens"))
            for b in (ev.get("message") or {}).get("content") or []:
                s = step_line(b)
                if s:
                    progress(s)
        elif ev.get("type") == "rate_limit_event":  # расход лимита приходит по ходу работы
            for key, src in (("s", "five_hour"), ("w", "seven_day")):
                w = ((ev.get("rate_limit_info") or {}).get("unifiedWindows") or {}).get(src)
                if w:
                    USAGE[key] = round((w.get("utilization") or 0) * 100)
                    USAGE[key + "r"] = w.get("resetsAt") or 0
                    USAGE["t"] = time.time()
        elif ev.get("subtype") == "compact_boundary":
            LAST_COMPACT.clear()
            LAST_COMPACT.update(ev.get("compact_metadata") or {})
            ctx = LAST_COMPACT.get("post_tokens") or ctx
        elif ev.get("type") == "result":
            result = ev
    proc.wait()
    if result is None:
        err = proc.stderr.read().decode("utf-8", "replace").strip()
        if limit_until(err):
            raise LimitHit(limit_until(err))
        raise RuntimeError(err[-500:] or "Claude не ответил")
    if result.get("is_error"):
        msg = result.get("result") or "ошибка Claude"
        if limit_until(msg):
            raise LimitHit(limit_until(msg))
        raise RuntimeError(msg)
    return result.get("result") or "", result.get("session_id"), ctx


def needs_compact(cur):
    """Чат длинный: каждое сообщение перечитывает его целиком и съедает лимит — пора сжать."""
    if cur.get("ctx") is not None:
        return cur["ctx"] > COMPACT_AT
    files = list(CLAUDE_PROJECTS.glob(f"*/{cur['sid']}.jsonl"))  # размер ещё не знаем (старая запись)
    return bool(files) and files[0].stat().st_size > 1_000_000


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
    if STABLE_MODE:  # новая версия relay упала — сказать об этом Claude, чтобы мог починить по просьбе
        text = ("[Сейчас работает ЗАПАСНАЯ версия relay: новая (tools\\claude_relay) упала, ошибка — в "
                f"{WORK / 'new-version-error.txt'}. Если задание о починке relay — правь tools\\claude_relay, "
                "проверяй pyflakes и пробный импорт; после сохранения сторож сам попробует новую версию.]\n" + text)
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
    model, effort = req.get("model") or "", req.get("effort") or ""

    def save(sid, ctx):
        if not sid:
            return
        sessions = read_json(STATE, {})
        sessions[conv] = {"sid": sid, "cwd": cwd, "ctx": ctx}
        if fork or (cur or {}).get("from"):
            sessions[conv]["from"] = (cur or {}).get("from") or cur["sid"]  # копия чата из приложения
        write_json(STATE, sessions)

    try:
        if req.get("text", "").strip() == "/compact":  # кнопка «Сжать чат» в окне
            if not cur:
                answer["text"] = "Этот разговор ещё пустой — сжимать нечего."
            else:
                progress("Сжимаю чат (краткий пересказ)…")
                _, sid, ctx = run_claude(rid, "/compact", cur["sid"], progress, cwd, fork, model, effort)
                save(sid, ctx)
                pre = LAST_COMPACT.get("pre_tokens") or cur.get("ctx") or 0
                answer["text"] = (f"Чат сжат: было ~{pre // 1000} тыс. токенов, пересказ — ~{ctx // 1000} тыс. "
                                  "Claude помнит суть, следующие сообщения в этом чате дешевле.")
            write_json(SHARE / "outbox" / (rid + ".answer.json"), answer)
            work_path.unlink(missing_ok=True)
            log(f"{rid}: ручное сжатие — готово")
            return
        if cur and not fork and needs_compact(cur):
            progress("Чат длинный — сначала сжимаю его (краткий пересказ), чтобы меньше тратить лимит…")
            try:
                run_claude(rid, "/compact", cur["sid"], progress, cwd, False, model, effort)
                log(f"{rid}: чат {cur['sid'][:8]} сжат (было ~{cur.get('ctx', '?')} токенов)")
            except RuntimeError as e:
                log(f"{rid}: сжать не вышло: {e}")
        try:
            result, sid, ctx = run_claude(rid, text, cur and cur["sid"], progress, cwd, fork, model, effort)
        except RuntimeError as e:
            if not cur or "Остановлено" in str(e) or "2 часов" in str(e):
                raise
            progress("(старый разговор не найден — начат новый)")
            result, sid, ctx = run_claude(rid, text, None, progress, cwd, False, model, effort)
        save(sid, ctx)
        answer["text"] = result
    except LimitHit as e:
        global LIMIT_UNTIL
        LIMIT_UNTIL = e.until
        at = time.strftime("%H:%M", time.localtime(e.until))
        progress(f"(лимит Claude исчерпан — задание подождёт и само продолжится около {at})")
        log(f"{rid}: лимит до {at}, задание отложено")
        try:
            os.replace(work_path, ask_path)  # вернуть в очередь
        except OSError:
            pass
        return
    except Exception as e:
        answer["error"] = str(e)
    write_json(SHARE / "outbox" / (rid + ".answer.json"), answer)
    work_path.unlink(missing_ok=True)
    log(f"{rid}: {'ошибка: ' + answer['error'] if 'error' in answer else 'готово'}")


CLAUDE_PROJECTS = Path.home() / ".claude" / "projects"
CHATS_MAX = 40
_chat_cache = {}  # путь -> (mtime, пункт списка или None, было ли задание с другого ПК, текст)
CHATS_KEEP = WORK / "chats-keep.txt"
CHATS_HIDDEN = WORK / "chats-hidden.txt"  # «удалённые» в окне чаты (по названию); сами файлы разговоров не трогаем


def read_titles(p):
    try:
        return {s.strip() for s in p.read_text(encoding="utf-8-sig").splitlines() if s.strip()}
    except OSError:
        return set()


def hide_chats():
    """Окно попросило удалить чат из списка (inbox\\<id>.delchat.json) — запомнить его название в chats-hidden.txt."""
    asks = list((SHARE / "inbox").glob("*.delchat.json"))
    for p in asks:
        title = (read_json(p, {}).get("title") or "").strip()
        if title and title not in read_titles(CHATS_HIDDEN):
            with open(CHATS_HIDDEN, "a", encoding="utf-8") as f:
                f.write(title + "\n")
            log(f"чат «{title}» убран из списка")
        p.unlink(missing_ok=True)
    return bool(asks)


def _clean_text(s):
    s = re.sub(r"<system-reminder>.*?</system-reminder>", "", s, flags=re.S)
    s = re.sub(r"<!--.*?-->", "", s, flags=re.S)
    s = re.sub(r"^\[Задание с ПК [^\]]*\]\s*", "", s.strip())
    return s.strip()


def parse_session(path):
    """(название, папка, переписка в формате окна чата, было ли задание с другого ПК) из файла разговора."""
    title, first, cwd, parts, remote = "", "", "", [], False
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
            if t == "user" and "[Задание с ПК " in "\n".join(texts):
                remote = True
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
    return title or first or path.stem, cwd, body, remote


def export_chats():
    """Разговоры с заданиями с другого ПК -> chats\\index.json и chats\\<id>.txt на сетевом диске.

    Чаты, начатые только в приложении на этом ПК, не показываем (решение заказчика 13.10.2026),
    кроме названий из chats-keep.txt (по строке на чат)."""
    out = SHARE / "chats"
    out.mkdir(exist_ok=True)
    keep_titles, hidden = read_titles(CHATS_KEEP), read_titles(CHATS_HIDDEN)
    files = [p for p in CLAUDE_PROJECTS.glob("*/*.jsonl")
             if "TolubayClaudeRelay" not in p.parent.name and not p.parent.name.endswith("Local-Temp")]
    files = sorted(files, key=lambda p: p.stat().st_mtime, reverse=True)
    # один чат часто лежит в нескольких файлах с одним названием (приложение продолжает длинный разговор
    # в новом файле; копии для другого ПК). Показываем только самый свежий из одноимённых — в нём всё последнее.
    items, titles = [], set()
    for p in files:  # files — от новых к старым
        if len(items) >= CHATS_MAX:
            break
        mt = p.stat().st_mtime
        cached = _chat_cache.get(p)
        if cached and cached[0] == mt:
            _, item, remote, body = cached
        else:
            try:
                title, cwd, body, remote = parse_session(p)
            except Exception as e:
                log(f"чат {p.stem}: {e}")
                continue
            item = None
            if body and cwd and Path(cwd).exists():
                item = {"id": p.stem, "title": title, "time": mt, "cwd": cwd}
            _chat_cache[p] = (mt, item, remote, body)
        if item is None or item["title"] in titles or item["title"] in hidden \
                or not (remote or item["title"] in keep_titles):
            continue
        txt = out / (p.stem + ".txt")
        if not txt.exists() or txt.stat().st_mtime < mt:
            txt.write_text(body, encoding="utf-8", newline="")
        titles.add(item["title"])
        items.append(item)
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


def discover_shares():
    """Только главный relay: раз в 10 мин найти на R: копии приложения (…\\Tolubay-Passive\\claude-chat) и подключить
    новые (add_share.py — свой сторож, ярлык). Уже подключённые add_share лишь перезапустит, если их сторож не идёт."""
    here = Path(__file__).resolve().parent
    while True:
        try:
            lst = here / "shares.txt"
            known = {r.split("|")[1].lower(): r.split("|")[0] for r in
                     (lst.read_text(encoding="utf-8").splitlines() if lst.exists() else []) if r.count("|") == 3}
            found, level = [], [Path(SHARE.anchor)]
            for _ in range(6):  # глубина папок: R:\Банк\Управление…\Отдел…\Tolubay-Passive — 4
                nxt = []
                for d in level:
                    try:
                        for e in os.scandir(d):
                            if e.is_dir():
                                if e.name == "Tolubay-Passive" and (Path(e.path) / "claude-chat" / "chat.ps1").exists():
                                    found.append(Path(e.path) / "claude-chat")
                                else:
                                    nxt.append(Path(e.path))
                    except OSError:
                        pass
                level = nxt
            for share in found:
                if str(share).lower() == str(SHARE).lower():
                    continue
                name = known.get(str(share).lower()) or "A%06X" % (zlib.crc32(str(share).lower().encode()) & 0xFFFFFF)
                if str(share).lower() not in known:
                    log(f"новая папка чата {share} — подключаю ({name})")
                subprocess.run([str(Path(sys.executable).with_name("python.exe")), "-X", "utf8", str(here / "add_share.py"), str(share), name], cwd=str(here),
                               capture_output=True, timeout=120, creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
        except Exception as e:
            log(f"поиск папок чата: {e}")
        time.sleep(600)


def main():
    lock = socket.socket()
    try:
        lock.bind(("127.0.0.1", int(os.environ.get("TOLUBAY_RELAY_PORT", 8799))))  # второй экземпляр не запускаем
    except OSError:
        return
    WORK.mkdir(parents=True, exist_ok=True)
    log(f"старт, папка {SHARE}, проект {PROJECT}, claude {CLAUDE}")
    try:  # не давать ПК уснуть, пока relay работает (без смены настроек Windows; экран гаснуть может)
        ctypes.windll.kernel32.SetThreadExecutionState(0x80000000 | 0x00000001)
    except Exception:
        pass
    try:
        sys.path.insert(0, str(Path(__file__).resolve().parent))
        import net_worker
        threading.Thread(target=net_worker.run, args=(SHARE, log), daemon=True).start()
    except Exception as e:
        log(f"интернет-прокси не запущен: {e}")
    ensure_net_out(log)  # выход claude в интернет через ПК с интернетом (когда свой инет урезан белым списком)
    if not os.environ.get("TOLUBAY_WORK"):  # главный relay следит и за копиями приложения в других папках R:
        threading.Thread(target=discover_shares, daemon=True).start()
    # задание, брошенное посреди работы (ПК перезагрузили), — заново
    for p in SHARE.glob("inbox/*.work.json"):
        try:
            os.replace(p, p.with_name(p.name.replace(".work.json", ".ask.json")))
        except OSError:
            pass
    last_clean = last_chats = last_usage = last_netout = 0
    code = {p: p.stat().st_mtime for p in (WATCH / "relay.py", WATCH / "net_worker.py", WATCH / "net_tunnel.py",
                                           WATCH / "net_proxy.py")
            if p.exists()}

    def code_changed():
        return any(not p.exists() or p.stat().st_mtime != m for p, m in code.items())

    while True:
        # код поправили (например, Claude по заданию с другого ПК) — между заданиями выйти, сторож запустит новый
        if code_changed():
            log("код relay изменился — перезапуск для новой версии")
            return
        if os.environ.get("TOLUBAY_WORK") and not (SHARE / "chat.ps1").exists():
            (WORK / "alive").touch()  # копию приложения удалили — папки заново не создавать, ждать (вернут — продолжим)
            time.sleep(30)
            continue
        try:
            for d in ("inbox", "outbox", "files"):
                (SHARE / d).mkdir(parents=True, exist_ok=True)
            heartbeat()
            for p in sorted((SHARE / "inbox").glob("*.ask.json"), key=lambda x: x.stat().st_mtime):
                if time.time() < LIMIT_UNTIL:  # лимит Claude — задания ждут сброса
                    break
                handle(p)
                if code_changed():
                    break
            for p in (SHARE / "inbox").glob("*.cancel"):  # «Стоп» для уже законченного
                if p.stat().st_mtime < time.time() - 60:
                    p.unlink(missing_ok=True)
            if time.time() - last_usage > 600:
                fetch_usage()
                last_usage = time.time()
            if hide_chats() or time.time() - last_chats > 60:
                try:
                    export_chats()
                except Exception as e:
                    log(f"выгрузка чатов: {e}")
                last_chats = time.time()
            if time.time() - last_clean > 3600:
                cleanup()
                last_clean = time.time()
            if not NET_STARTED and time.time() - last_netout > 30:  # включили настройкой — поднять без перезапуска
                ensure_net_out(log)
                last_netout = time.time()
        except Exception as e:
            log(f"ошибка цикла: {e}")
        time.sleep(3)


if __name__ == "__main__":
    try:
        main()
    except Exception:
        import traceback
        log("авария: " + traceback.format_exc())
        raise
