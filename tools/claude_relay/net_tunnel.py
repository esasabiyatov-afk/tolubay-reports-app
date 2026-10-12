"""Общая часть интернета через сетевой диск: поток записей в одном файле.

Сеанс = папка net\\s-<id> с двумя файлами, которые создаёт ПК без интернета:
up.dat (оттуда сюда) и down.dat (отсюда туда). Обе стороны держат их открытыми и только
дописывают в конец — новые файлы не создаются, поэтому кэш сетевого диска (он прячет
свежие файлы на 5–10 с) не мешает. Запись: канал (4 байта), тип (1), длина (4), данные.
"""
import struct
import threading
import time

HDR = struct.Struct(">IBI")
OPEN, DATA, END, KILL, OK, ERR, HELLO = 1, 2, 3, 4, 5, 6, 7
CHUNK = 60000


class Writer:
    def __init__(self, path):
        self.f = open(path, "ab", buffering=0)
        self.lock = threading.Lock()

    def send(self, chan, kind, data=b""):
        rec = HDR.pack(chan, kind, len(data)) + data
        with self.lock:
            for _ in range(50):
                try:
                    self.f.write(rec)
                    return
                except OSError:
                    time.sleep(0.05)

    def close(self):
        try:
            self.f.close()
        except OSError:
            pass


def reader(path, on_record, alive=lambda: True):
    """Читает записи из файла, который дописывает другая сторона, и отдаёт их on_record."""
    f = open(path, "rb", buffering=0)
    buf = b""
    idle = 0.0
    try:
        while alive():
            try:
                data = f.read(1 << 20)
            except OSError:
                data = b""
            if data:
                buf += data
                idle = 0.0
                while len(buf) >= HDR.size:
                    chan, kind, n = HDR.unpack_from(buf)
                    if len(buf) < HDR.size + n:
                        break
                    on_record(chan, kind, buf[HDR.size:HDR.size + n])
                    buf = buf[HDR.size + n:]
            else:
                idle = min(idle + 0.01, 0.1)  # активно — опрос 10 мс, в простое до 100 мс
                time.sleep(idle)
    finally:
        f.close()
