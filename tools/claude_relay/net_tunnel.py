"""Общая часть интернета через сетевой диск: поток записей в файле.

Сеанс = папка net\\s-<id>: up-N.dat (оттуда сюда) и down-N.dat (отсюда туда). Обе стороны держат
текущий файл открытым и только дописывают в конец — новые файлы на каждое соединение не создаются,
поэтому кэш сетевого диска (он прячет свежие файлы на 5–10 с) не мешает. Запись: канал (4 байта),
тип (1), длина (4), данные. Файл больше MAX_FILE (8 МБ) — пишущий начинает следующий (запись ROTATE),
читающий переходит на него и удаляет прочитанный.
"""
import os
import struct
import threading
import time

HDR = struct.Struct(">IBI")
OPEN, DATA, END, KILL, OK, ERR, HELLO, ROTATE = 1, 2, 3, 4, 5, 6, 7, 8
CHUNK = 60000
MAX_FILE = 8 * 1024 * 1024  # папка «Отчеты Правлению» на сервере ограничена 20 ГБ — держим след туннеля маленьким


def file_name(folder, prefix, n):
    return folder / f"{prefix}-{n}.dat"


def last_number(folder, prefix):
    nums = []
    for p in folder.glob(f"{prefix}-*.dat"):
        try:
            nums.append(int(p.stem.rsplit("-", 1)[1]))
        except ValueError:
            pass
    return max(nums) if nums else 0


def _remove_later(path):
    def work():
        for _ in range(60):
            try:
                os.remove(path)
                return
            except FileNotFoundError:
                return
            except OSError:
                time.sleep(1)
    threading.Thread(target=work, daemon=True).start()


class Writer:
    def __init__(self, folder, prefix, n=None, log=None):
        self.folder, self.prefix = folder, prefix
        self.n = last_number(folder, prefix) if n is None else n
        self.f = open(file_name(folder, prefix, self.n), "ab", buffering=0)
        self.size = self.f.seek(0, 2)
        self.lock = threading.Lock()
        self.log = log

    def _write(self, rec):
        # запись нельзя терять: пропавший кусок ломает шифрованное соединение (WhatsApp рвался и перезагружался).
        # Диск R: может «задуматься» на секунды — ждём до ~60 с, дописываем остаток при частичной записи.
        err = None
        for _ in range(1200):
            try:
                while rec:
                    n = self.f.write(rec)
                    n = len(rec) if n is None else n
                    self.size += n
                    rec = rec[n:]
                return
            except ValueError:  # файл уже закрыт (сеанс закончился)
                return
            except OSError as e:
                err = e
                time.sleep(0.05)
        if self.log:
            self.log(f"интернет: запись в {self.prefix}-{self.n}.dat не удалась ({err})")

    def send(self, chan, kind, data=b""):
        with self.lock:
            if self.size > MAX_FILE:
                nxt = open(file_name(self.folder, self.prefix, self.n + 1), "ab", buffering=0)
                self._write(HDR.pack(0, ROTATE, 0))
                self.f.close()
                self.f, self.n, self.size = nxt, self.n + 1, 0
            self._write(HDR.pack(chan, kind, len(data)) + data)

    def close(self):
        try:
            self.f.close()
        except OSError:
            pass


def _open_wait(path, alive):
    for _ in range(400):  # до ~20 с: файл только что создан на другом ПК
        if not alive():
            return None
        try:
            return open(path, "rb", buffering=0)
        except OSError:
            time.sleep(0.05)
    return None


def reader(folder, prefix, on_record, alive=lambda: True, from_end=False, start=None):
    """Читает записи, которые дописывает другая сторона, и отдаёт их on_record(канал, тип, данные).

    from_end — начать с конца последнего файла (после перезапуска: старое уже обработано);
    start=(номер файла, смещение) — начать с этого места."""
    n = start[0] if start else last_number(folder, prefix) if from_end else 0
    f = _open_wait(file_name(folder, prefix, n), alive)
    if f is None:
        return
    if start:
        f.seek(start[1])
    elif from_end:
        f.seek(0, 2)
    buf = b""
    idle = 0.0
    try:
        while alive():
            try:
                data = f.read(1 << 20)
            except OSError:
                data = b""
            if not data:
                idle = min(idle + 0.005, 0.03)  # опрос 5–30 мс: отклик почти сразу
                time.sleep(idle)
                continue
            buf += data
            idle = 0.0
            while len(buf) >= HDR.size:
                chan, kind, size = HDR.unpack_from(buf)
                if len(buf) < HDR.size + size:
                    break
                body = buf[HDR.size:HDR.size + size]
                buf = buf[HDR.size + size:]
                if kind == ROTATE:
                    old = file_name(folder, prefix, n)
                    f.close()
                    n += 1
                    f = _open_wait(file_name(folder, prefix, n), alive)
                    _remove_later(old)
                    if f is None:
                        return
                    buf = b""
                    break
                on_record(chan, kind, body)
    finally:
        if f:
            f.close()
