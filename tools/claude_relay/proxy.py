"""Раздатчик интернета (прокси) для ПК без интернета.

Этот ПК с интернетом слушает порт 8080 по локальной сети; Chrome на ПК без интернета
настраивается на прокси 192.168.0.83:8080 и ходит в сеть как обычно.
Обычный HTTP пересылается, HTTPS — туннелем (метод CONNECT). Пускаем только локальную сеть
(192.168.*, 10.*, 172.16–31.*), чтобы прокси не был открыт наружу.
Запуск: pythonw proxy.py [порт]
"""
import os
import select
import socket
import sys
import threading
import time
from pathlib import Path

PORT = int(sys.argv[1]) if len(sys.argv) > 1 else 8080
LOG = Path(os.environ.get("LOCALAPPDATA", ".")) / "TolubayClaudeRelay" / "proxy.log"
BUF = 65536


def log(msg):
    try:
        LOG.parent.mkdir(parents=True, exist_ok=True)
        with open(LOG, "a", encoding="utf-8") as f:
            f.write(time.strftime("%d.%m.%Y %H:%M:%S ") + msg + "\n")
    except OSError:
        pass


def local_ip(ip):
    if ip.startswith(("192.168.", "10.", "127.")):
        return True
    if ip.startswith("172."):
        try:
            return 16 <= int(ip.split(".")[1]) <= 31
        except (IndexError, ValueError):
            return False
    return False


def pipe(a, b):
    try:
        while True:
            r, _, _ = select.select([a, b], [], [], 60)
            if not r:
                break
            for s in r:
                data = s.recv(BUF)
                if not data:
                    return
                (b if s is a else a).sendall(data)
    except OSError:
        pass


def read_headers(sock):
    data = b""
    while b"\r\n\r\n" not in data:
        chunk = sock.recv(BUF)
        if not chunk:
            break
        data += chunk
        if len(data) > 1 << 20:
            break
    return data


def handle(client, addr):
    client.settimeout(60)
    try:
        if not local_ip(addr[0]):
            client.close()
            return
        data = read_headers(client)
        if not data:
            client.close()
            return
        line = data.split(b"\r\n", 1)[0].decode("latin-1", "replace")
        method, target = (line.split(" ") + ["", ""])[:2]
        if method == "CONNECT":  # HTTPS-туннель
            host, _, port = target.partition(":")
            port = int(port or 443)
            upstream = socket.create_connection((host, port), timeout=20)
            client.sendall(b"HTTP/1.1 200 Connection Established\r\n\r\n")
            pipe(client, upstream)
            upstream.close()
        else:  # обычный HTTP
            rest = target.split("//", 1)[-1]
            host = rest.split("/", 1)[0]
            host, _, port = host.partition(":")
            port = int(port or 80)
            upstream = socket.create_connection((host, port), timeout=20)
            upstream.sendall(data)
            pipe(client, upstream)
            upstream.close()
    except Exception:
        pass
    finally:
        try:
            client.close()
        except OSError:
            pass


def main():
    srv = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
    srv.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
    try:
        srv.bind(("0.0.0.0", PORT))
    except OSError as e:
        log(f"не удалось занять порт {PORT}: {e}")
        return
    srv.listen(200)
    log(f"раздатчик интернета на порту {PORT}")
    while True:
        try:
            client, addr = srv.accept()
            threading.Thread(target=handle, args=(client, addr), daemon=True).start()
        except OSError as e:
            log(f"accept: {e}")
            time.sleep(1)


if __name__ == "__main__":
    main()
