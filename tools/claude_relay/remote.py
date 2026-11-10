"""Выполнить на ПК пользователя (там работает remote_agent.py) — для Claude на рабочем ПК.

  python remote.py --status                       какие ПК на связи
  python remote.py [опции] "команда PowerShell"   (PowerShell 4, Windows 8.1 32-бит)
  python remote.py [опции] --py "код Python"      (Python 3.11 x86 с R:, есть openpyxl, xlrd, PyMuPDF)
  python remote.py [опции] -f script.ps1|script.py   код из файла (удобно для многострочного и кириллицы)
  python remote.py --put ЛОКАЛЬНЫЙ УДАЛЁННЫЙ      передать файл туда (до ~20 МБ)
  python remote.py --get УДАЛЁННЫЙ ЛОКАЛЬНЫЙ      забрать файл оттуда
Опции: --pc ИМЯ (по умолчанию — ПК, который на связи), --cwd ПАПКА, --timeout СЕК (600).
Вывод печатается по мере работы; код выхода — как у команды на том ПК.
"""
import argparse
import base64
import json
import os
import random
import socket
import sys
import threading
import time
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import net_tunnel as nt  # noqa: E402

# помощники ищутся во всех папках чата: Актпас + shares.txt (у ОВО, ФТЗ… свои копии, 10.11.2026); живой — самый свежий
_LIST = Path(__file__).with_name("shares.txt")
SHARES = [Path(os.environ["TOLUBAY_AGENT_ROOT"])] if os.environ.get("TOLUBAY_AGENT_ROOT") else [
    Path(r"R:\Отчеты Правлению\УБУиО\Актпас\Tolubay-Passive\claude-chat")] + [
    Path(s.split("|")[1]) for s in (_LIST.read_text(encoding="utf-8").splitlines() if _LIST.exists() else [])
    if s.count("|") == 3]
FRESH = 30  # agent.json обновляется раз в 5 с


def agents():
    res = []
    for p in [p for s in SHARES for p in (s / "remote").glob("*/agent.json")]:
        try:
            a = json.loads(p.read_text(encoding="utf-8"))
            mt = p.stat().st_mtime
        except (OSError, ValueError):
            continue
        a["base"] = p.parent
        a["age"] = time.time() - mt  # не a["time"]: часы на ПК пользователя могут отставать (12.10.2026 — на 6 мин)
        res.append(a)
    res.sort(key=lambda a: a["age"])
    seen = set()  # ПК в двух папках (копия agent.json) — оставить свежий
    return [a for a in res if not (a["pc"].lower() in seen or seen.add(a["pc"].lower()))]


def pick(pc):
    live = [a for a in agents() if a["age"] < FRESH and (not pc or a["pc"].lower() == pc.lower())]
    if not live:
        sys.exit(f"Помощник {'на ' + pc + ' ' if pc else ''}не на связи: на ПК пользователя должно быть открыто "
                 "окно чата (оно запускает помощника) или ПК перезагружен после первого открытия.")
    return live[0]


def main():
    ap = argparse.ArgumentParser(add_help=True)
    ap.add_argument("code", nargs="?")
    ap.add_argument("--py", action="store_true")
    ap.add_argument("-f", dest="file")
    ap.add_argument("--put", nargs=2)
    ap.add_argument("--get", nargs=2)
    ap.add_argument("--pc")
    ap.add_argument("--cwd")
    ap.add_argument("--timeout", type=float, default=600)
    ap.add_argument("--status", action="store_true")
    a = ap.parse_args()
    out = sys.stdout.buffer

    if a.status:
        for x in agents():
            state = "на связи" if x["age"] < FRESH else f"нет связи {int(x['age'] // 60)} мин"
            print(f"{x['pc']} ({x.get('user', '')}): {state}, Python {x.get('python', '?')}, команд сейчас {x.get('active', 0)}")
        return 0

    if a.put:
        data = Path(a.put[0]).read_bytes()
        req = {"op": "put", "path": a.put[1], "data": base64.b64encode(data).decode()}
    elif a.get:
        req = {"op": "get", "path": a.get[0]}
    else:
        code = a.code
        if a.file:
            code = Path(a.file).read_text(encoding="utf-8-sig")
            a.py = a.py or a.file.lower().endswith(".py")
        if not code:
            ap.error("нет команды")
        req = {"op": "run", "shell": "py" if a.py else "ps", "code": code, "cwd": a.cwd, "timeout": a.timeout}

    agent = pick(a.pc)
    sess = agent["base"] / agent["session"]
    chan = random.randint(1, 2 ** 31 - 1)
    done = threading.Event()
    result = {"code": None}
    got = open(a.get[1], "wb") if a.get else None

    def on_record(ch, kind, body):
        if ch != chan:
            return
        if kind == nt.DATA:
            if got:
                got.write(body)
            else:
                out.write(body)
                out.flush()
        elif kind == nt.END:
            result["code"] = json.loads(body.decode()).get("code", 0)
            done.set()
        elif kind == nt.ERR:
            result["error"] = body.decode("utf-8", "replace")
            done.set()

    threading.Thread(target=nt.reader, args=(sess, "res", on_record, lambda: not done.is_set(), True),
                     daemon=True).start()
    time.sleep(0.3)  # читатель встал в конец файла ответов

    lock = socket.socket()  # команды с этого ПК в cmd-файл пишем по одной
    for _ in range(600):
        try:
            lock.bind(("127.0.0.1", 8795))
            break
        except OSError:
            time.sleep(0.1)
    w = nt.Writer(sess, "cmd")
    w.send(chan, nt.OPEN, json.dumps(req, ensure_ascii=False).encode("utf-8"))
    w.close()
    lock.close()

    deadline = time.time() + a.timeout + 60
    try:
        while not done.wait(5):
            now = pick(agent["pc"])
            if now["session"] != agent["session"]:
                result["error"] = "помощник перезапустился посреди команды"
                break
            if time.time() > deadline:
                result["error"] = "нет ответа — время вышло"
                break
    except KeyboardInterrupt:
        result["error"] = "прервано"
    if not done.is_set():
        try:
            w = nt.Writer(sess, "cmd")
            w.send(chan, nt.KILL)
            w.close()
        except OSError:
            pass
        done.set()
    if got:
        got.close()
    if result.get("error"):
        sys.stderr.write("[remote] " + result["error"] + "\n")
        return 1
    return result["code"] or 0


if __name__ == "__main__":
    sys.exit(main())
