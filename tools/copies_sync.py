"""Одинаковые настройки во всех копиях Tolubay-Passive на сервере (заказчик 11.11.2026: «если я сделаю изменение здесь,
то и там чтобы внедрялось»).

Программу во все копии кладёт deploy.ps1, а настройки (отделы, шаблоны, папки и т.п.) каждая копия пишет у себя. Обе
папки видит только ОВО (03 не открывает папку физиков, физики — Актпас), поэтому сводит их этот сторож на ОВО: раз в
30 с смотрит файлы из SHARED во всех копиях из copies.txt; файл изменился в одной копии — кладёт его в остальные.
Изменили в двух сразу — берётся более свежий. Логин (.env) и журнал у каждой копии свои.
Запуск: pythonw -X utf8 tools\\copies_sync.py  (ярлык «Tolubay copies sync» в «Автозагрузке» ОВО); --once — один проход.
"""
import hashlib
import json
import os
import socket
import sys
import time
from pathlib import Path

HERE = Path(__file__).resolve().parent
COPIES = HERE / "copies.txt"  # папки Tolubay-Passive, по одной в строке (её же читает deploy.ps1)
SHARED = ("dept-settings.json", "templates.json", "statements-templates.json", "passive-settings.json",
          "day-docs-settings.json", "topup-cashiers.json", "payments-bik.json", "ovo-settings.json",
          "forecast-settings.json", "nbkr-forms-settings.json")
WORK = Path(os.environ.get("LOCALAPPDATA", str(HERE))) / "TolubayCopiesSync"
STATE = WORK / "state.json"  # что было в файлах после прошлой сверки — по нему видно, где изменили


def log(msg):
    WORK.mkdir(parents=True, exist_ok=True)
    with open(WORK / "sync.log", "a", encoding="utf-8") as f:
        f.write(time.strftime("%d.%m.%Y %H:%M:%S ") + msg + "\n")


def copies():
    rows = COPIES.read_text(encoding="utf-8-sig").splitlines() if COPIES.exists() else []
    return [Path(r.strip()) / "app" for r in rows if r.strip() and not r.startswith("#")]


def read(path):
    """Содержимое файла или None (нет файла / папка недоступна / файл как раз пишут — неполный JSON)."""
    try:
        data = path.read_bytes()
        json.loads(data.decode("utf-8-sig"))
        return data, path.stat().st_mtime
    except (OSError, ValueError):
        return None


def sync_once(state):
    apps = [a for a in copies() if a.is_dir()]
    for name in SHARED:
        found = {a: read(a / name) for a in apps}
        have = {a: x for a, x in found.items() if x}
        if any(found[a] is None and (a / name).exists() for a in apps):
            continue  # файл где-то пишут прямо сейчас — в следующий раз
        last = state.get(name)
        changed = {a: x for a, x in have.items() if hashlib.sha1(x[0]).hexdigest() != last}
        if not changed:
            continue
        src, (data, mtime) = max(changed.items(), key=lambda kv: kv[1][1])
        digest = hashlib.sha1(data).hexdigest()
        ok = True
        for a in apps:
            if a == src or (have.get(a) or (None,))[0] == data:
                continue
            try:
                tmp = a / (name + ".sync.tmp")
                tmp.write_bytes(data)
                os.utime(tmp, (mtime, mtime))
                os.replace(tmp, a / name)
                log(f"{name}: {src.parent} -> {a.parent}")
            except OSError as e:
                ok = False
                log(f"{name}: не записать в {a.parent}: {e}")
        if ok:
            state[name] = digest
    return state


def main():
    once = "--once" in sys.argv
    if not once:
        lock = socket.socket()
        try:
            lock.bind(("127.0.0.1", 8794))  # второй сторож не нужен
        except OSError:
            return
        log("старт: " + ", ".join(str(a.parent) for a in copies()))
    try:
        state = json.loads(STATE.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        state = {}
    while True:
        try:
            before = dict(state)
            state = sync_once(state)
            if state != before:
                WORK.mkdir(parents=True, exist_ok=True)
                STATE.write_text(json.dumps(state, indent=1), encoding="utf-8")
        except Exception as e:  # сторож не должен падать (сеть, диск)
            log(f"ошибка: {e!r}")
        if once:
            return
        time.sleep(30)


if __name__ == "__main__":
    main()
