"""Помощник на ПК пользователя: выполняет команды Claude с рабочего ПК (remote.py) через сетевой диск.

Папка remote\\<ПК>\\s-<id>: cmd-N.dat (команды с рабочего ПК) и res-N.dat (вывод отсюда) — те же
дописываемые файлы, что у интернета (net_tunnel.py). remote\\<ПК>\\agent.json — «на связи» и текущий сеанс.
Запись: канал = номер команды; OPEN — команда (JSON), KILL — прервать; в ответ DATA — вывод, END — {"code"}, ERR — текст.
Команды: run (PowerShell или Python), put (записать файл), get (прочитать файл).
Запускает его окно чата (chat.ps1) и ярлык в «Автозагрузке»; один экземпляр (порт 8796).
Изменился этот файл — между командами запускает новую версию себя.
"""
import base64
import codecs
import json
import os
import shutil
import socket
import subprocess
import sys
import tempfile
import threading
import time
import uuid
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import net_tunnel as nt  # noqa: E402

HERE = Path(__file__).resolve()
ROOT = Path(os.environ.get("TOLUBAY_AGENT_ROOT") or HERE.parent)
PC = os.environ.get("TOLUBAY_AGENT_PC") or os.environ.get("COMPUTERNAME", "pc")
BASE = ROOT / "remote" / PC
PORT = int(os.environ.get("TOLUBAY_AGENT_PORT", 8796))
NOWIN = getattr(subprocess, "CREATE_NO_WINDOW", 0)
PY = Path(sys.executable).with_name("python.exe")  # сам идёт под pythonw — код запускаем консольным
TMP = Path(tempfile.gettempdir()) / "TolubayAgent"
# PowerShell пишет вывод в кодировке OEM (866) — смена [Console]::OutputEncoding в PowerShell 4 не действует;
# перекодируем в UTF-8 здесь
PS_HEAD = "$ProgressPreference = 'SilentlyContinue'\r\n"

procs = {}  # канал -> процесс
active = [0]


def write_json(p, data):
    tmp = p.with_name(p.name + ".tmp")
    tmp.write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    for i in range(20):
        try:
            os.replace(tmp, p)
            return
        except PermissionError:
            time.sleep(0.1 + i * 0.05)


def kill(proc):
    subprocess.run(["taskkill", "/T", "/F", "/PID", str(proc.pid)], capture_output=True, creationflags=NOWIN)


def run(out, chan, req):
    op = req.get("op", "run")
    if op == "put":
        p = Path(req["path"])
        p.parent.mkdir(parents=True, exist_ok=True)
        p.write_bytes(base64.b64decode(req["data"]))
        out.send(chan, nt.END, json.dumps({"code": 0}).encode())
        return
    if op == "get":
        with open(req["path"], "rb") as f:
            while True:
                b = f.read(nt.CHUNK)
                if not b:
                    break
                out.send(chan, nt.DATA, b)
        out.send(chan, nt.END, json.dumps({"code": 0}).encode())
        return
    TMP.mkdir(exist_ok=True)
    env = dict(os.environ, PYTHONIOENCODING="utf-8")
    if req.get("shell") == "py":
        script = TMP / f"{chan}.py"
        script.write_text(req["code"], encoding="utf-8")
        cmd = [str(PY), "-X", "utf8", str(script)]
    else:
        script = TMP / f"{chan}.ps1"
        script.write_text(PS_HEAD + req["code"], encoding="utf-8-sig")  # BOM — иначе PowerShell 4 читает кириллицу как ANSI
        cmd = ["powershell.exe", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-File", str(script)]
    cwd = req.get("cwd") or str(Path.home())
    try:
        proc = subprocess.Popen(cmd, cwd=cwd, stdin=subprocess.DEVNULL, stdout=subprocess.PIPE,
                                stderr=subprocess.STDOUT, env=env, creationflags=NOWIN)
        procs[chan] = proc
        timer = threading.Timer(float(req.get("timeout") or 600), kill, (proc,))
        timer.start()
        dec = None if req.get("shell") == "py" else codecs.getincrementaldecoder("oem")("replace")
        while True:
            b = proc.stdout.read1(nt.CHUNK)
            if not b:
                break
            out.send(chan, nt.DATA, dec.decode(b).encode("utf-8") if dec else b)
        code = proc.wait()
        timer.cancel()
        out.send(chan, nt.END, json.dumps({"code": code}).encode())
    finally:
        procs.pop(chan, None)
        try:
            script.unlink()
        except OSError:
            pass


def start(out, chan, body):
    def work():
        active[0] += 1
        try:
            run(out, chan, json.loads(body.decode("utf-8")))
        except Exception as e:
            out.send(chan, nt.ERR, f"{type(e).__name__}: {e}".encode("utf-8"))
        finally:
            active[0] -= 1
    threading.Thread(target=work, daemon=True).start()


def main():
    lock = socket.socket()
    try:
        lock.bind(("127.0.0.1", PORT))  # второй экземпляр не запускаем
        lock.listen(1)
    except OSError:
        return
    BASE.mkdir(parents=True, exist_ok=True)
    for old in BASE.glob("s-*"):  # прошлые сеансы
        shutil.rmtree(old, ignore_errors=True)
    sess = BASE / ("s-" + uuid.uuid4().hex[:8])
    sess.mkdir()
    for name in ("cmd-0.dat", "res-0.dat"):
        open(sess / name, "ab").close()
    out = nt.Writer(sess, "res", 0)
    alive = [True]

    def on_record(chan, kind, body):
        if kind == nt.OPEN:
            start(out, chan, body)
        elif kind == nt.KILL and chan in procs:
            kill(procs[chan])

    threading.Thread(target=nt.reader, args=(sess, "cmd", on_record, lambda: alive[0]), daemon=True).start()
    mtime = HERE.stat().st_mtime
    info = {"pc": PC, "user": os.environ.get("USERNAME", ""), "session": sess.name, "pid": os.getpid(),
            "python": sys.version.split()[0]}
    while True:
        try:
            write_json(BASE / "agent.json", dict(info, time=time.time(), active=active[0]))
        except OSError:
            pass
        try:
            changed = HERE.stat().st_mtime != mtime
        except OSError:
            changed = False
        if changed and not active[0]:  # новая версия — перезапуск между командами
            alive[0] = False
            out.close()
            lock.close()
            subprocess.Popen([sys.executable, str(HERE)], cwd=str(HERE.parent), creationflags=NOWIN)
            return
        time.sleep(5)


if __name__ == "__main__":
    main()
