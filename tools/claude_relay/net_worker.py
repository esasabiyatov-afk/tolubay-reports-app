"""Интернет через сетевой диск — рабочая сторона (на ПК с интернетом).

Находит сеансы net\\s-<id> (их создаёт net_proxy.py на ПК без интернета), читает up-N.dat:
OPEN host:port — открыть соединение, DATA — отправить, END — конец записи, KILL — закрыть;
ответы и данные из интернета дописывает в down-N.dat. Порт на этом ПК не слушаем.
После перезапуска этого ПК сеанс подхватывается с конца файла (старые соединения браузер переоткроет).
"""
import os
import queue
import shutil
import socket
import sys
import threading
import time
from pathlib import Path
from types import SimpleNamespace

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from net_tunnel import CHUNK, DATA, END, ERR, HELLO, KILL, OK, OPEN, Writer, file_name, last_number, reader  # noqa: E402

IDLE_CLOSE = 30 * 60  # сеанс без данных 30 мин — закрыть и убрать


class Session:
    def __init__(self, folder, log, start=None):
        self.folder, self.log = folder, log
        self.resumed = (folder / "served").exists()
        self.start = start  # (номер up-файла, смещение) — продолжить с места, где сеанс уснул
        try:
            (folder / "served").touch()
        except OSError:
            pass
        self.out = Writer(folder, "down", log=log)
        self.chans = {}  # канал -> (сокет, очередь на отправку)
        self.by_browser = set()  # каналы, которые закрыл браузер (для журнала)
        self.last = time.time()
        self.alive = True
        self.closed = False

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
        began, why = time.time(), "сайт закрыл"
        try:
            while True:
                data = sock.recv(CHUNK)
                if not data:
                    break
                self.out.send(chan, DATA, data)
                self.last = time.time()
        except OSError as e:
            why = f"ошибка {e}"
        if chan in self.by_browser:
            why = "браузер закрыл"
        self.by_browser.discard(chan)
        if time.time() - began > 120:  # долгие соединения (WhatsApp) — кто оборвал
            self.log(f"интернет: {target} закрыто через {int(time.time() - began)} с — {why}")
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
            self.by_browser.add(chan)
            q.put(None)
        elif kind == KILL:
            self.by_browser.add(chan)
            q.put(KILL)
            self.chans.pop(chan, None)

    def run(self):
        if self.start is None:  # проснувшийся сеанс HELLO не шлёт — иначе прокси оборвёт и то соединение, что его разбудило
            self.out.send(0, HELLO)
        threading.Thread(target=reader, args=(self.folder, "up", self.on_record, lambda: self.alive, self.resumed, self.start),
                         daemon=True).start()
        while time.time() - self.last < IDLE_CLOSE:
            time.sleep(5)
        self.alive = False
        for chan, (_, q) in list(self.chans.items()):
            self.out.send(chan, END)  # прокси закроет и свою сторону
            q.put(KILL)
        self.out.close()
        time.sleep(1)
        shutil.rmtree(self.folder, ignore_errors=True)
        if self.folder.exists():
            # файлы держит открытыми прокси на ПК без интернета — он жив, просто долго молчал.
            # Запомнить, докуда дописан up: появятся новые записи — run() подхватит сеанс с конца файла
            self.slept_at = up_size(self.folder)
            self.log(f"интернет: сеанс {self.folder.name} уснул (прокси жив)")
        else:
            self.log(f"интернет: сеанс {self.folder.name} закрыт")
        self.closed = True


def up_size(folder):
    """(номер, размер) последнего up-N.dat — открытием файла: размер в списке папки на сетевом диске
    не обновляется, пока файл держит открытым другой ПК."""
    n = last_number(folder, "up")
    try:
        with open(file_name(folder, "up", n), "rb") as f:
            return n, f.seek(0, 2)
    except OSError:
        return None


def run(share, log):
    net = Path(share) / "net"
    served = {}  # имя сеанса -> Session
    while True:
        try:
            net.mkdir(parents=True, exist_ok=True)
            for d in net.glob("s-*"):
                old = served.get(d.name)
                if old and not old.closed:
                    continue
                if old:  # уснул: будить, только когда прокси дописал новое
                    now = up_size(d)
                    if now is None or now == old.slept_at:
                        continue
                    (d / "served").touch()  # без точного места — хотя бы с конца файла, не с начала
                    sess = Session(d, log, start=old.slept_at)
                else:
                    if not (d / "up-0.dat").exists() and not (d / "served").exists():
                        continue
                    if time.time() - max(p.stat().st_mtime for p in d.iterdir()) > IDLE_CLOSE:
                        shutil.rmtree(d, ignore_errors=True)  # брошенный сеанс (ПК без интернета выключили)
                        if d.exists():  # не удалился — прокси жив и держит файлы: ждать его новых записей
                            served[d.name] = SimpleNamespace(closed=True, slept_at=up_size(d))
                        continue
                    sess = Session(d, log)
                served[d.name] = sess
                log(f"интернет: сеанс {d.name}")
                threading.Thread(target=sess.run, daemon=True).start()
        except Exception as e:
            log(f"интернет: {e}")
        time.sleep(1)

def main():
    """Отдельный запуск на ПК С ИНТЕРНЕТОМ (выход в интернет для других ПК через общую папку).
    Запуск: pythonw net_worker.py <общая папка обмена>  (туннель лежит в <папка>\\net).
    Журнал — <папка>\\net-exit.log и %LOCALAPPDATA%\\TolubayNetExit\\net-exit.log."""
    import datetime
    base = Path(sys.argv[1]) if len(sys.argv) > 1 else Path(__file__).resolve().parent
    logs = []
    for d in (base, Path(os.environ.get("LOCALAPPDATA", "")) / "TolubayNetExit" if os.environ.get("LOCALAPPDATA") else None):
        if d is None:
            continue
        try:
            d.mkdir(parents=True, exist_ok=True)
            logs.append(d / "net-exit.log")
        except OSError:
            pass

    def log(msg):
        line = f"{datetime.datetime.now():%Y-%m-%d %H:%M:%S} {msg}"
        print(line, flush=True)
        for p in logs:
            try:
                with open(p, "a", encoding="utf-8") as f:
                    f.write(line + "\n")
            except OSError:
                pass

    log(f"выход в интернет запущен, папка обмена {base}")
    run(str(base), log)


if __name__ == "__main__":
    main()
