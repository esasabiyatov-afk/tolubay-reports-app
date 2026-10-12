"""Интернет через сетевой диск — рабочая сторона (на ПК с интернетом).

Находит сеансы net\\s-<id> (их создаёт net_proxy.py на ПК без интернета), читает up-N.dat:
OPEN host:port — открыть соединение, DATA — отправить, END — конец записи, KILL — закрыть;
ответы и данные из интернета дописывает в down-N.dat. Порт на этом ПК не слушаем.
После перезапуска этого ПК сеанс подхватывается с конца файла (старые соединения браузер переоткроет).
"""
import queue
import shutil
import socket
import threading
import time
from pathlib import Path

from net_tunnel import CHUNK, DATA, END, ERR, HELLO, KILL, OK, OPEN, Writer, reader

IDLE_CLOSE = 30 * 60  # сеанс без данных 30 мин — закрыть и убрать


class Session:
    def __init__(self, folder, log):
        self.folder, self.log = folder, log
        self.resumed = (folder / "served").exists()
        (folder / "served").touch()
        self.out = Writer(folder, "down")
        self.chans = {}  # канал -> (сокет, очередь на отправку)
        self.last = time.time()
        self.alive = True

    def _connect(self, chan, target, q):
        host, _, port = target.rpartition(":")
        try:
            sock = socket.create_connection((host, int(port)), timeout=20)
        except Exception as e:
            self.out.send(chan, ERR, str(e).encode("utf-8", "replace"))
            self.chans.pop(chan, None)
            return
        sock.settimeout(None)
        self.chans[chan] = (sock, q)
        self.out.send(chan, OK)
        sender = threading.Thread(target=self._sender, args=(sock, q), daemon=True)
        sender.start()
        try:
            while True:
                data = sock.recv(CHUNK)
                if not data:
                    break
                self.out.send(chan, DATA, data)
                self.last = time.time()
        except OSError:
            pass
        self.out.send(chan, END)
        sender.join(timeout=60)  # дождаться конца отправки от браузера, затем закрыть
        q.put(KILL)  # если браузер так и не закончил — отпустить поток отправки
        try:
            sock.close()
        except OSError:
            pass
        self.chans.pop(chan, None)

    @staticmethod
    def _sender(sock, q):
        while True:
            item = q.get()
            try:
                if item is None:  # END от браузера
                    sock.shutdown(socket.SHUT_WR)
                    return
                if item is KILL:
                    sock.close()
                    return
                sock.sendall(item)
            except OSError:
                return

    def on_record(self, chan, kind, data):
        self.last = time.time()
        if kind == OPEN:
            q = queue.Queue()
            self.chans[chan] = (None, q)
            threading.Thread(target=self._connect, args=(chan, data.decode("utf-8", "replace"), q),
                             daemon=True).start()
            return
        entry = self.chans.get(chan)
        if not entry:
            return
        q = entry[1]
        if kind == DATA:
            q.put(data)
        elif kind == END:
            q.put(None)
        elif kind == KILL:
            q.put(KILL)
            self.chans.pop(chan, None)

    def run(self):
        self.out.send(0, HELLO)
        threading.Thread(target=reader, args=(self.folder, "up", self.on_record, lambda: self.alive, self.resumed),
                         daemon=True).start()
        while time.time() - self.last < IDLE_CLOSE:
            time.sleep(5)
        self.alive = False
        for _, q in list(self.chans.values()):
            q.put(KILL)
        self.out.close()
        time.sleep(1)
        shutil.rmtree(self.folder, ignore_errors=True)
        self.log(f"интернет: сеанс {self.folder.name} закрыт")


def run(share, log):
    net = Path(share) / "net"
    served = set()
    while True:
        try:
            net.mkdir(parents=True, exist_ok=True)
            for d in net.glob("s-*"):
                if d.name in served or not (d / "up-0.dat").exists() and not (d / "served").exists():
                    continue
                if time.time() - max(p.stat().st_mtime for p in d.iterdir()) > IDLE_CLOSE:
                    shutil.rmtree(d, ignore_errors=True)  # брошенный сеанс (ПК без интернета выключили)
                    continue
                served.add(d.name)
                log(f"интернет: сеанс {d.name}")
                threading.Thread(target=Session(d, log).run, daemon=True).start()
        except Exception as e:
            log(f"интернет: {e}")
        time.sleep(1)
