"""Интернет через сетевой диск — сторона ПК без интернета.

Запускается скрыто (pythonw) Python-ом прямо с R: (runtime боевой сборки). Слушает 127.0.0.1:8080 —
на него настроен Chrome. Создаёт сеанс net\\s-<id> (up-N.dat, down-N.dat) и гоняет через него все
соединения браузера; рабочий ПК (net_worker.py) выходит с ними в интернет.
Порт слушаем только на 127.0.0.1 (петля) — брандмауэр не трогаем. Второй экземпляр сразу выходит.
Запуск: pythonw net_proxy.py [папка claude-chat] [порт]
"""
import itertools
import os
import queue
import socket
import sys
import threading
import time
import uuid
from pathlib import Path

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from net_tunnel import CHUNK, DATA, END, ERR, HELLO, KILL, OK, OPEN, Writer, reader  # noqa: E402

chans = {}  # канал -> очередь записей от рабочего ПК
ids = itertools.count(1)


def on_record(chan, kind, data):
    if kind == HELLO:  # рабочий ПК (пере)подключился — старые соединения уже мертвы, закрыть их
        for q in list(chans.values()):
            q.put((END, b""))
        return
    q = chans.get(chan)
    if q:
        q.put((kind, data))


def read_headers(sock):
    data = b""
    while b"\r\n\r\n" not in data:
        chunk = sock.recv(CHUNK)
        if not chunk:
            break
        data += chunk
        if len(data) > 1 << 20:
            break
    return data


def handle(client, out):
    chan = next(ids)
    q = queue.Queue()
    chans[chan] = q
    try:
        data = read_headers(client)
        if not data:
            return
        line = data.split(b"\r\n", 1)[0].decode("latin-1", "replace")
        method, target = (line.split(" ") + ["", ""])[:2]
        if method == "CONNECT":
            host, _, port = target.rpartition(":")
            initial = b""
        else:
            hostport = target.split("//", 1)[-1].split("/", 1)[0] if "//" in target else ""
            host, _, port = hostport.partition(":")
            port = port or "80"
            initial = data
        if not host:
            return
        out.send(chan, OPEN, f"{host}:{port or 443}".encode("utf-8"))
        try:
            kind, msg = q.get(timeout=40)
        except queue.Empty:
            kind, msg = ERR, "рабочий ПК не ответил (выключен или не на связи)".encode("utf-8")
        if kind != OK:
            text = msg.decode("utf-8", "replace")
            if method == "CONNECT":
                client.sendall(b"HTTP/1.1 502 Bad Gateway\r\n\r\n")
            else:
                client.sendall(("HTTP/1.1 502 Bad Gateway\r\nContent-Type: text/plain; charset=utf-8\r\n\r\n"
                                "Нет связи: " + text).encode("utf-8"))
            return
        if method == "CONNECT":
            client.sendall(b"HTTP/1.1 200 Connection Established\r\n\r\n")
        else:
            out.send(chan, DATA, initial)

        def upload():
            try:
                while True:
                    d = client.recv(CHUNK)
                    if not d:
                        break
                    out.send(chan, DATA, d)
            except OSError:
                pass
            out.send(chan, END)

        up = threading.Thread(target=upload, daemon=True)
        up.start()
        while True:
            kind, d = q.get()
            if kind == DATA:
                client.sendall(d)
            else:  # END/ERR — сайт закончил
                break
        # закрыть «вежливо»: сначала конец ответа, потом дочитать браузер — иначе Windows рвёт связь (RST)
        try:
            client.shutdown(socket.SHUT_WR)
        except OSError:
            pass
        up.join(timeout=30)
    except Exception:
        out.send(chan, KILL)
    finally:
        chans.pop(chan, None)
        try:
            client.close()
        except OSError:
            pass


def serve(share, port):
    """Слушать 127.0.0.1:port и гонять соединения через папку share\\net (её обслуживает net_worker на ПК
    с интернетом). Запускается и как отдельная программа (ПК без интернета), и потоком в relay (выход claude)."""
    share = Path(share)
    srv = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
    try:
        srv.bind(("127.0.0.1", int(port)))
    except OSError:
        return  # уже запущен
    net = share / "net"
    while True:  # диск R: при входе в Windows может подключиться не сразу
        try:
            sess = net / ("s-" + uuid.uuid4().hex[:12])
            sess.mkdir(parents=True)
            break
        except OSError:
            time.sleep(10)
    (sess / "down-0.dat").write_bytes(b"")
    out = Writer(sess, "up", 0)
    threading.Thread(target=reader, args=(sess, "down", on_record), daemon=True).start()
    srv.listen(200)
    while True:
        try:
            client, _ = srv.accept()
            client.settimeout(None)
            threading.Thread(target=handle, args=(client, out), daemon=True).start()
        except OSError:
            time.sleep(0.5)


def main():
    share = Path(sys.argv[1] if len(sys.argv) > 1 else os.path.dirname(os.path.abspath(__file__)))
    port = int(sys.argv[2]) if len(sys.argv) > 2 else 8080
    serve(share, port)


if __name__ == "__main__":
    main()
