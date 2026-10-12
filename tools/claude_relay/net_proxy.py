"""Интернет через сетевой диск — сторона ПК без интернета.

Запускается Python-ом прямо с R: (runtime боевой сборки). Слушает 127.0.0.1:8080 —
Chrome настраивается на этот адрес. Каждое соединение превращаем в канал на R:\\...\\net,
а рабочий ПК (net_worker.py) открывает его в интернет и гоняет байты файлами туда-обратно.
Порт слушаем только на 127.0.0.1 (петля) — брандмауэр не трогаем.
Запуск: python net_proxy.py [папка claude-chat] [порт]
"""
import os
import socket
import sys
import threading
import time
import uuid
from pathlib import Path

SHARE = Path(sys.argv[1] if len(sys.argv) > 1 else r"R:\Отчеты Правлению\УБУиО\Актпас\Tolubay-Passive\claude-chat")
PORT = int(sys.argv[2]) if len(sys.argv) > 2 else 8080
NET = SHARE / "net"
POLL = 0.05
CHUNK = 65536


def _atomic(path, data):
    tmp = path.with_name(path.name + ".tmp")
    with open(tmp, "wb") as f:
        f.write(data)
    os.replace(tmp, path)


def _up_from_client(ch, sock, alive):
    """Из браузера -> куски up\\<seq> рабочему ПК. Пусто -> up\\END."""
    up = ch / "up"
    seq = 2  # 000001 — начальные байты запроса (пишутся до старта пампа)
    while alive[0]:
        try:
            data = sock.recv(CHUNK)
        except OSError:
            break
        if not data:
            _atomic(up / "END", b"")
            return
        _atomic(up / f"{seq:06d}", data)
        seq += 1


def _down_to_client(ch, sock, alive):
    """Куски down\\<seq> от рабочего ПК -> в браузер. down\\END -> конец."""
    down = ch / "down"
    seq = 1
    while alive[0]:
        f = down / f"{seq:06d}"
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
        if (down / "END").exists():
            return
        time.sleep(POLL)


def _read_headers(sock):
    data = b""
    while b"\r\n\r\n" not in data:
        chunk = sock.recv(CHUNK)
        if not chunk:
            break
        data += chunk
        if len(data) > 1 << 20:
            break
    return data


def handle(client):
    client.settimeout(300)
    cid = uuid.uuid4().hex
    ch = NET / "ch" / cid
    try:
        data = _read_headers(client)
        if not data:
            return
        line = data.split(b"\r\n", 1)[0].decode("latin-1", "replace")
        parts = line.split(" ")
        method, target = (parts + ["", ""])[:2]
        initial = b""
        if method == "CONNECT":
            host, _, port = target.partition(":")
            port = int(port or 443)
        else:
            rest = target.split("//", 1)[-1] if "//" in target else ""
            hostport = rest.split("/", 1)[0]
            host, _, port = hostport.partition(":")
            port = int(port or 80)
            if not host:
                return
            initial = data  # запрос уже прочитан — отдать его как первый кусок

        up = ch / "up"
        up.mkdir(parents=True, exist_ok=True)
        (ch / "down").mkdir(parents=True, exist_ok=True)
        if initial:
            _atomic(up / "000001", initial)
        else:
            _atomic(up / "000001", b"")  # заглушка, чтобы нумерация с 000002 сошлась
        _atomic(NET / "open" / (cid + ".json"),
                ('{"host": "%s", "port": %d}' % (host, port)).encode("utf-8"))

        # ждём, пока рабочий ПК откроет соединение
        for _ in range(int(25 / POLL)):
            if (ch / "ok").exists():
                break
            if (ch / "err").exists():
                msg = (ch / "err").read_text(encoding="utf-8", errors="replace")
                if method == "CONNECT":
                    client.sendall(b"HTTP/1.1 502 Bad Gateway\r\n\r\n")
                else:
                    client.sendall(("HTTP/1.1 502 Bad Gateway\r\nContent-Type: text/plain; charset=utf-8\r\n\r\n"
                                    "Нет связи с рабочим ПК или сайтом: " + msg).encode("utf-8"))
                return
            time.sleep(POLL)
        else:
            return

        if method == "CONNECT":
            client.sendall(b"HTTP/1.1 200 Connection Established\r\n\r\n")

        alive = [True]
        t1 = threading.Thread(target=_up_from_client, args=(ch, client, alive), daemon=True)
        t2 = threading.Thread(target=_down_to_client, args=(ch, client, alive), daemon=True)
        t1.start()
        t2.start()
        while t1.is_alive() and t2.is_alive():
            time.sleep(POLL)
        alive[0] = False
        _atomic(ch / "dead", b"")
    except Exception:
        pass
    finally:
        try:
            client.close()
        except OSError:
            pass


def main():
    if not NET.parent.exists():
        print("Не вижу папку на сетевом диске:", SHARE)
        print("Проверьте, что диск R: подключён. Окно можно закрыть.")
        time.sleep(8)
        return
    (NET / "open").mkdir(parents=True, exist_ok=True)
    (NET / "ch").mkdir(parents=True, exist_ok=True)
    srv = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
    srv.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
    try:
        srv.bind(("127.0.0.1", PORT))
    except OSError as e:
        print(f"Порт {PORT} занят ({e}). Возможно, окно уже запущено.")
        time.sleep(8)
        return
    srv.listen(200)
    print(f"Интернет через сетевой диск включён. В Chrome укажите прокси 127.0.0.1:{PORT}.")
    print("Это окно должно оставаться открытым, пока нужен интернет.")
    while True:
        try:
            client, _ = srv.accept()
            threading.Thread(target=handle, args=(client,), daemon=True).start()
        except OSError:
            time.sleep(0.5)


if __name__ == "__main__":
    main()
