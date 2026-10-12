"""Интернет через сетевой диск — рабочая сторона (на ПК с интернетом).

Пара к net_proxy.py (на ПК без интернета). Канал = папка net\\ch\\<id>:
офлайн-сторона кладёт open\\<id>.json {host,port}; здесь открываем TCP и гоняем байты
через нумерованные куски up\\ (к интернету) и down\\ (от интернета). END — конец потока,
dead — аварийно закрыть. Транспорт — только файлы, порт на этом ПК не слушаем.
"""
import json
import os
import socket
import threading
import time
from pathlib import Path

POLL = 0.05
CHUNK = 65536


def _atomic(path, data):
    tmp = path.with_name(path.name + ".tmp")
    with open(tmp, "wb") as f:
        f.write(data)
    os.replace(tmp, path)


def _pump_up(ch, sock, alive):
    """Куски up\\<seq> от офлайна -> в сокет. up\\END -> закрыть запись."""
    up = ch / "up"
    seq = 1
    while alive[0]:
        f = up / f"{seq:06d}"
        if f.exists():
            try:
                data = f.read_bytes()
                f.unlink(missing_ok=True)
                if data:
                    sock.sendall(data)
                seq += 1
                continue
            except OSError:
                break
        if (up / "END").exists():
            try:
                sock.shutdown(socket.SHUT_WR)
            except OSError:
                pass
            return
        time.sleep(POLL)


def _pump_down(ch, sock, alive):
    """Из сокета -> куски down\\<seq> офлайну. Пусто -> down\\END."""
    down = ch / "down"
    seq = 1
    while alive[0]:
        try:
            data = sock.recv(CHUNK)
        except OSError:
            break
        if not data:
            _atomic(down / "END", b"")
            return
        _atomic(down / f"{seq:06d}", data)
        seq += 1


def _channel(ch, host, port, log):
    up, down = ch / "up", ch / "down"
    up.mkdir(parents=True, exist_ok=True)
    down.mkdir(parents=True, exist_ok=True)
    try:
        sock = socket.create_connection((host, port), timeout=20)
    except Exception as e:
        _atomic(ch / "err", str(e).encode("utf-8", "replace"))
        return
    _atomic(ch / "ok", b"")
    alive = [True]
    sock.settimeout(300)
    t1 = threading.Thread(target=_pump_up, args=(ch, sock, alive), daemon=True)
    t2 = threading.Thread(target=_pump_down, args=(ch, sock, alive), daemon=True)
    t1.start()
    t2.start()
    while t1.is_alive() or t2.is_alive():
        if (ch / "dead").exists():
            break
        time.sleep(POLL)
    alive[0] = False
    try:
        sock.close()
    except OSError:
        pass


def run(share, log):
    net = Path(share) / "net"
    opened = {}
    while True:
        try:
            (net / "open").mkdir(parents=True, exist_ok=True)
            (net / "ch").mkdir(parents=True, exist_ok=True)
            for f in sorted((net / "open").glob("*.json"), key=lambda x: x.stat().st_mtime):
                cid = f.stem
                try:
                    req = json.loads(f.read_text(encoding="utf-8-sig"))
                except (OSError, ValueError):
                    f.unlink(missing_ok=True)
                    continue
                f.unlink(missing_ok=True)
                ch = net / "ch" / cid
                th = threading.Thread(target=_channel, args=(ch, req.get("host"), int(req.get("port", 0)), log), daemon=True)
                opened[cid] = (th, time.time())
                th.start()
            # прибрать завершённые каналы старше минуты
            now = time.time()
            for cid, (th, t0) in list(opened.items()):
                if not th.is_alive() and now - t0 > 60:
                    try:
                        import shutil
                        shutil.rmtree(net / "ch" / cid, ignore_errors=True)
                    except Exception:
                        pass
                    opened.pop(cid, None)
        except Exception as e:
            log(f"интернет-прокси: {e}")
        time.sleep(POLL)
