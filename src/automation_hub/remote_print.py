"""«Печать и скан» (docs/print-net.md): с 03 печатать на принтеры и сканировать на сканерах других ПК, где открыта
«Толубай отчёты». Обмен — через папку print-net рядом с программой на сервере (её видят все ПК со сборкой).

Каждая запущенная программа (worker): раз в минуту пишет pc\\<ПК>.json (принтеры, сканеры) и выполняет задания
jobs\\<ПК>\\<id>\\job.json — печать готовых страниц (PNG 300 dpi) или скан листа со стекла; ход — в status.json.
03 (enabled): из «Документы\\Печать на другой ПК» берёт XPS/PDF/картинки, рисует страницы и кладёт задание.
"""
from __future__ import annotations

import ctypes
import json
import os
import queue
import shutil
import subprocess
import tempfile
import threading
import time
import uuid
from ctypes import wintypes
from datetime import datetime
from pathlib import Path
from typing import Any

APP_DIR = Path(__file__).resolve().parents[2]
BRIDGE = Path(os.environ.get("TOLUBAY_PRINTNET") or APP_DIR / "print-net")
COMPUTER = os.environ.get("COMPUTERNAME", "").upper()
DOCS = Path(os.environ.get("TOLUBAY_PRINTNET_DOCS") or Path(os.environ.get("USERPROFILE") or Path.home()) / "Documents")
INBOX = DOCS / "Печать на другой ПК"
SCANS = DOCS / "Сканы"
BATCH = SCANS / ".пачка"
SCRIPT = Path(__file__).with_name("remote_print.ps1")
PRINT_SCRIPT = Path(__file__).with_name("print_images.ps1")
KINDS = {".xps", ".oxps", ".pdf", ".jpg", ".jpeg", ".png"}
ALIVE = 180  # с: ПК отмечается раз в минуту; дольше 3 мин — «не на связи»
WAIT = 5 * 60  # П3: задание не взято 5 мин, ПК не на связи — «ПК не отвечает», задание снимаем
KEEP = 86400  # П5: брошенные задания на сервере — сутки
FINAL = {"напечатано", "готово", "ошибка"}

_jobs: list[dict[str, Any]] = []  # задания этого ПК (03): что отправили и что с ними
_lock = threading.Lock()
_devices: dict[str, Any] = {"at": 0.0, "data": {"printers": [], "scanners": []}}


def enabled() -> bool:
    return True  # П9: с 25.11.2026 — на всех ПК, где открыта программа (было только 03)


def _log(message: str) -> None:
    print(f"{datetime.now():%d.%m.%Y %H:%M:%S} [печать-сеть] {message} {COMPUTER}", flush=True)


def _read(path: Path) -> Any:
    for _ in range(3):
        try:
            return json.loads(path.read_text(encoding="utf-8-sig"))
        except FileNotFoundError:
            return None
        except (OSError, ValueError):
            time.sleep(0.2)
    return None


def _write(path: Path, data: Any) -> None:
    tmp = path.with_name(path.name + f".{os.getpid()}.tmp")
    tmp.write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    for i in range(5):
        try:
            os.replace(tmp, path)
            return
        except PermissionError:  # другой ПК как раз читает файл
            if i == 4:
                raise
            time.sleep(0.3)


def _ps(*args: str, timeout: int = 120) -> Any:
    try:
        done = _ps_run(args, timeout)
    except subprocess.TimeoutExpired:
        raise ValueError(f"устройство не ответило за {timeout // 60} мин (выключено или занято?)") from None
    lines = done.stdout.strip().splitlines()
    try:
        result = json.loads(lines[-1]) if lines else {}
    except ValueError:
        result = {}
    if done.returncode or "error" in result:
        text = result.get("error") or (done.stderr or done.stdout).strip()
        raise ValueError(text.splitlines()[0][:300] if text else f"код {done.returncode}")
    return result


def _ps_run(args: tuple[str, ...], timeout: int) -> subprocess.CompletedProcess[str]:
    return subprocess.run(["powershell.exe", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-File",
                           str(SCRIPT), *args], capture_output=True, text=True, encoding="utf-8", errors="replace",
                          timeout=timeout, creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0), check=False)


# ---------- на каждом ПК: отмечаться и выполнять задания ----------

def _devices_now() -> dict[str, Any]:
    if time.time() - _devices["at"] > 300:  # PowerShell — пара секунд; принтеры меняются редко
        try:
            data = _ps("-Command", "list", timeout=90)
            _devices["data"] = {"printers": data.get("printers") or [], "scanners": data.get("scanners") or []}
        except Exception as exc:  # noqa: BLE001 — список останется прежним
            _log(f"список принтеров не получен: {exc}")
        _devices["at"] = time.time()
    return _devices["data"]


def _beat() -> None:
    (BRIDGE / "pc").mkdir(parents=True, exist_ok=True)
    _write(BRIDGE / "pc" / f"{COMPUTER}.json", {"pc": COMPUTER, "user": os.environ.get("USERNAME", ""),
                                               "time": datetime.now().isoformat(timespec="seconds"), **_devices_now()})


def _status(job: Path, state: str, **extra: Any) -> None:
    _write(job / "status.json", {"state": state, "time": datetime.now().isoformat(timespec="seconds"), **extra})


def _do_print(job: Path, data: dict[str, Any]) -> None:
    pages = [str(job / name) for name in data["pages"]] * max(1, min(int(data.get("copies") or 1), 20))
    listing = job / "pages.txt"
    listing.write_text("\n".join(pages), encoding="utf-8")
    done = subprocess.run(
        ["powershell.exe", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-File", str(PRINT_SCRIPT),
         "-List", str(listing), "-Printer", data["printer"], "-Title", data.get("title") or "Печать с другого ПК",
         "-ActualDpi", str(data.get("dpi") or 300)],
        capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=900,
        creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0), check=False)
    if done.returncode or "OK" not in done.stdout:
        raise ValueError((done.stderr or done.stdout).strip().splitlines()[0][:300] if (done.stderr or done.stdout).strip()
                         else "принтер не ответил")
    for name in data["pages"]:  # страницы больше не нужны — место на сервере ограничено
        (job / name).unlink(missing_ok=True)


def _do_scan(job: Path, data: dict[str, Any]) -> dict[str, Any]:
    mode = data.get("mode") if data.get("mode") in ("color", "gray", "bw") else "gray"
    out = job / ("scan.png" if mode == "bw" else "scan.jpg")
    result = _ps("-Command", "scan", "-Device", data["scanner"], "-Dpi", str(int(data.get("dpi") or 200)), "-Mode", mode,
                 "-Bright", str(int(data.get("bright") or 0)), "-Contrast", str(int(data.get("contrast") or 0)),
                 "-Area", "glass" if data.get("area") == "glass" else "a4", "-Out", str(out), timeout=180)
    return {"file": out.name, "dpi": result.get("dpi") or data.get("dpi") or 200}


def _run_job(job: Path) -> None:
    data = _read(job / "job.json") or {}
    kind = data.get("kind")
    _status(job, "печатаю" if kind == "print" else "сканирую")
    try:
        if kind == "print":
            _do_print(job, data)
            _status(job, "напечатано")
        elif kind == "scan":
            _status(job, "готово", **_do_scan(job, data))
        else:
            raise ValueError(f"неизвестное задание {kind}")
        _log(f"{kind} от {data.get('from')} — готово")
    except Exception as exc:  # noqa: BLE001
        _status(job, "ошибка", error=str(exc)[:300])
        _log(f"{kind} от {data.get('from')} — ошибка: {exc}")


def _cleanup() -> None:
    """Брошенные задания (ПК-отправитель закрыли) — через сутки; время — по часам сервера (mtime своего pc-файла)."""
    try:
        now = (BRIDGE / "pc" / f"{COMPUTER}.json").stat().st_mtime
    except OSError:
        return
    for job in (BRIDGE / "jobs").glob("*/*"):
        try:
            if now - job.stat().st_mtime > KEEP:
                shutil.rmtree(job, ignore_errors=True)
        except OSError:
            pass


def worker() -> None:
    """Фон в каждой запущенной программе: отметка раз в минуту, задания своего ПК — по одному, сразу как пришли."""
    last_beat = last_clean = 0.0
    if enabled():  # ход своих заданий — отдельно: долгий скан здесь не должен его задерживать
        threading.Thread(target=_follow_loop, daemon=True).start()
        threading.Thread(target=_printer_loop, daemon=True).start()
        threading.Thread(target=_pick_loop, daemon=True).start()
    while True:
        try:
            if time.time() - last_beat > 60:
                _beat()
                last_beat = time.time()
            mine = BRIDGE / "jobs" / COMPUTER
            for job in sorted(mine.glob("*")) if mine.is_dir() else []:
                if job.is_dir() and not job.name.endswith(".tmp") and not (job / "status.json").exists():
                    _run_job(job)
            if time.time() - last_clean > 600:
                _cleanup()
                last_clean = time.time()
        except Exception as exc:  # noqa: BLE001 — сеть пропала и т.п.: попробуем снова
            _log(f"сбой: {exc}")
            time.sleep(30)
        time.sleep(3)


# ---------- на 03: отправлять и следить ----------

def _pcs() -> list[dict[str, Any]]:
    try:
        mine = (BRIDGE / "pc" / f"{COMPUTER}.json").stat().st_mtime  # часы сервера, а не 03 (часы ПК расходятся)
    except OSError:
        mine = time.time()
    result = []
    for file in sorted((BRIDGE / "pc").glob("*.json")) if (BRIDGE / "pc").is_dir() else []:
        info = _read(file) or {}
        if not info.get("pc") or (info["pc"] == COMPUTER and os.environ.get("TOLUBAY_PRINTNET_SELF") != "1"):
            continue
        try:
            age = mine - file.stat().st_mtime
        except OSError:
            continue
        if age > 7 * 86400:
            continue
        result.append({"pc": info["pc"], "user": info.get("user", ""), "alive": age < ALIVE,
                       "printers": info.get("printers") or [], "scanners": info.get("scanners") or []})
    return result


def _alive(pc: str) -> bool:
    return any(p["pc"] == pc and p["alive"] for p in _pcs())


def _inbox() -> list[dict[str, Any]]:
    INBOX.mkdir(parents=True, exist_ok=True)
    files = []
    for f in sorted(INBOX.iterdir(), key=lambda x: x.stat().st_mtime):
        if f.is_file() and f.suffix.lower() in KINDS and time.time() - f.stat().st_mtime > 2:  # XPS ещё дописывается
            files.append({"name": f.name, "size": f.stat().st_size,
                          "time": datetime.fromtimestamp(f.stat().st_mtime).strftime("%H:%M")})
    return files


def _batch() -> list[str]:
    return sorted(f.name for f in BATCH.glob("*")) if BATCH.is_dir() else []


def state() -> dict[str, Any]:
    with _lock:
        jobs = [{k: j[k] for k in ("id", "kind", "title", "pc", "device", "state", "error", "time")} for j in _jobs[-30:]]
    return {"pcs": _pcs(), "inbox": _inbox(), "jobs": jobs[::-1], "batch": _batch(), "inbox_dir": str(INBOX),
            "scans_dir": str(SCANS)}


def _new_job(kind: str, pc: str, title: str, device: str) -> dict[str, Any]:
    job = {"id": datetime.now().strftime("%Y%m%d-%H%M%S-") + uuid.uuid4().hex[:6], "kind": kind, "pc": pc, "title": title,
           "device": device, "state": "готовлю" if kind == "print" else "ждёт ПК", "error": "",
           "time": datetime.now().strftime("%H:%M:%S"), "sent": time.time()}
    with _lock:
        _jobs.append(job)
    return job


def _put(job: dict[str, Any], data: dict[str, Any], files: list[Path]) -> None:
    folder = BRIDGE / "jobs" / job["pc"]
    tmp = folder / f"{job['id']}.tmp"
    tmp.mkdir(parents=True, exist_ok=True)
    for f in files:
        shutil.copyfile(f, tmp / f.name)
    _write(tmp / "job.json", {**data, "kind": job["kind"], "from": COMPUTER, "user": os.environ.get("USERNAME", "")})
    os.replace(tmp, folder / job["id"])
    job["state"], job["sent"] = "ждёт ПК", time.time()


def send_print(data: dict[str, Any]) -> dict[str, Any]:
    name, pc, printer = str(data.get("file") or ""), str(data.get("pc") or ""), str(data.get("printer") or "")
    source = INBOX / Path(name).name
    if not source.is_file():
        raise ValueError("Файла уже нет в папке «Печать на другой ПК»")
    if not pc or not printer:
        raise ValueError("Выберите принтер")
    if not _alive(pc):
        raise ValueError(f"{pc} сейчас не на связи (там закрыта «Толубай отчёты» или ПК выключен)")
    done_dir = INBOX / "отправлено"
    done_dir.mkdir(exist_ok=True)
    moved = done_dir / f"{datetime.now():%Y%m%d-%H%M%S} {source.name}"
    os.replace(source, moved)  # из входящих сразу: повторно не спросим
    job = _new_job("print", pc, source.stem, printer)
    copies = max(1, min(int(data.get("copies") or 1), 20))
    threading.Thread(target=_prepare_print, args=(job, moved, printer, copies), daemon=True).start()
    return {"ok": True, "id": job["id"]}


def _prepare_print(job: dict[str, Any], source: Path, printer: str, copies: int) -> None:
    from automation_hub.statements import _worker

    work = Path(tempfile.mkdtemp(prefix="tolubay-pechat-"))
    try:
        if source.suffix.lower() in (".jpg", ".jpeg", ".png"):
            pages = [work / f"page-001{source.suffix.lower()}"]
            shutil.copyfile(source, pages[0])
            dpi = 0
        else:  # XPS/PDF → страницы PNG 300 dpi (печать 100%, как из программы)
            pages = [Path(p) for p in _worker("render", str(source), str(work))]
            dpi = 300
        _put(job, {"printer": printer, "copies": copies, "title": job["title"], "pages": [p.name for p in pages],
                   "dpi": dpi}, pages)
    except Exception as exc:  # noqa: BLE001
        job["state"], job["error"] = "ошибка", str(exc)[:300]
    finally:
        shutil.rmtree(work, ignore_errors=True)
    for old in (INBOX / "отправлено").glob("*"):  # отправленное храним неделю
        try:
            if time.time() - old.stat().st_mtime > 7 * 86400:
                old.unlink()
        except OSError:
            pass


def send_scan(data: dict[str, Any]) -> dict[str, Any]:
    pc, scanner = str(data.get("pc") or ""), str(data.get("scanner") or "")
    if not pc or not scanner:
        raise ValueError("Выберите сканер")
    if not _alive(pc):
        raise ValueError(f"{pc} сейчас не на связи (там закрыта «Толубай отчёты» или ПК выключен)")
    name = next((s["name"] for p in _pcs() if p["pc"] == pc for s in p["scanners"] if s["id"] == scanner), scanner)
    job = _new_job("scan", pc, "скан", name)
    settings = {k: data.get(k) for k in ("dpi", "mode", "bright", "contrast", "area")}
    _put(job, {"scanner": scanner, **settings}, [])
    return {"ok": True, "id": job["id"]}


def _follow_loop() -> None:
    while True:
        try:
            _follow()
        except Exception as exc:  # noqa: BLE001
            _log(f"сбой хода заданий: {exc}")
            time.sleep(10)
        time.sleep(2)


def _follow() -> None:
    """Ход своих заданий: status.json на сервере → состояние; готовое забираем и убираем с сервера."""
    with _lock:
        active = [j for j in _jobs if j["state"] not in FINAL and j["state"] != "готовлю"]
    for job in active:
        folder = BRIDGE / "jobs" / job["pc"] / job["id"]
        status = _read(folder / "status.json")
        if not status:
            if time.time() - job["sent"] > WAIT and not _alive(job["pc"]):
                shutil.rmtree(folder, ignore_errors=True)
                job["state"], job["error"] = "ошибка", f"{job['pc']} не отвечает — задание снято, выберите другой"
            continue
        if status["state"] == "готово" and job["kind"] == "scan":
            BATCH.mkdir(parents=True, exist_ok=True)
            n = len(_batch()) + 1
            src = folder / status["file"]
            shutil.copyfile(src, BATCH / f"{n:03}-{int(status.get('dpi') or 200)}{src.suffix}")
        job["state"], job["error"] = status["state"], status.get("error", "")
        if job["state"] in FINAL:
            shutil.rmtree(folder, ignore_errors=True)


def batch_action(data: dict[str, Any]) -> dict[str, Any]:
    """Пачка сканов: save — один PDF (или JPG по листу) в «Документы\\Сканы» и открыть; clear — начать заново;
    drop — убрать лист n."""
    action = data.get("action")
    pages = [BATCH / name for name in _batch()]
    if action == "drop":
        (BATCH / Path(str(data.get("name") or "")).name).unlink(missing_ok=True)
        return {"ok": True}
    if action == "view":
        os.startfile(str(BATCH / Path(str(data.get("name") or "")).name))  # noqa: S606
        return {"ok": True}
    if action == "clear":
        shutil.rmtree(BATCH, ignore_errors=True)
        return {"ok": True}
    if action != "save" or not pages:
        raise ValueError("Нет отсканированных листов")
    stamp = datetime.now().strftime("%d.%m.%Y %H-%M-%S")
    if data.get("format") == "jpg":
        out = SCANS / f"Скан {stamp}"
        out.mkdir(parents=True, exist_ok=True)
        for i, page in enumerate(pages, 1):
            shutil.copyfile(page, out / f"лист {i}{page.suffix}")
    else:
        from automation_hub.statements import _worker

        out = SCANS / f"Скан {stamp}.pdf"
        listing = Path(tempfile.gettempdir()) / f"tolubay-scan-{os.getpid()}.json"
        listing.write_text(json.dumps([{"file": str(p), "dpi": int(p.stem.split("-")[-1])} for p in pages]),
                           encoding="utf-8")
        _worker("images2pdf", str(listing), str(out))
        listing.unlink(missing_ok=True)
    shutil.rmtree(BATCH, ignore_errors=True)
    os.startfile(str(out))  # noqa: S606
    return {"ok": True, "file": str(out)}


def open_inbox() -> dict[str, Any]:
    INBOX.mkdir(parents=True, exist_ok=True)
    os.startfile(str(INBOX))  # noqa: S606
    return {"ok": True}


def drop_inbox(data: dict[str, Any]) -> dict[str, Any]:
    (INBOX / Path(str(data.get("file") or "")).name).unlink(missing_ok=True)
    return {"ok": True}


# ---------- П11–П12: принтер «Печать на другой ПК» и окно выбора принтера ----------

VPRINTER = "Печать на другой ПК"
SPOOL = INBOX / ".принтер"
PORT = SPOOL / "печать.xps"  # порт принтера — файл: Windows пишет сюда XPS без окна «Сохранить»
_picks: "queue.Queue[Path]" = queue.Queue()


class _Job1(ctypes.Structure):
    _fields_ = [("JobId", wintypes.DWORD), ("pPrinterName", wintypes.LPWSTR), ("pMachineName", wintypes.LPWSTR),
                ("pUserName", wintypes.LPWSTR), ("pDocument", wintypes.LPWSTR), ("pDatatype", wintypes.LPWSTR),
                ("pStatus", wintypes.LPWSTR), ("Status", wintypes.DWORD), ("Priority", wintypes.DWORD),
                ("Position", wintypes.DWORD), ("TotalPages", wintypes.DWORD), ("PagesPrinted", wintypes.DWORD),
                ("Submitted", wintypes.WORD * 8)]


def _spool_jobs(handle: Any) -> list[tuple[int, str, bool]]:
    """Задания очереди своего принтера: (номер, имя документа, на паузе)."""
    spool = ctypes.WinDLL("winspool.drv")
    need, count = wintypes.DWORD(), wintypes.DWORD()
    spool.EnumJobsW(handle, 0, 100, 1, None, 0, ctypes.byref(need), ctypes.byref(count))
    if not need.value:
        return []
    buf = ctypes.create_string_buffer(need.value)
    if not spool.EnumJobsW(handle, 0, 100, 1, buf, need, ctypes.byref(need), ctypes.byref(count)):
        return []
    jobs = ctypes.cast(buf, ctypes.POINTER(_Job1))
    rows = [(jobs[i].Position, jobs[i].JobId, jobs[i].pDocument or "", bool(jobs[i].Status & 1)) for i in range(count.value)]
    return [(job_id, doc, paused) for _, job_id, doc, paused in sorted(rows)]


def _safe_name(doc: str) -> str:
    for prefix in ("Microsoft Word - ", "Microsoft Excel - ", "Microsoft PowerPoint - "):
        doc = doc.removeprefix(prefix)
    if Path(doc).suffix.lower() in (".docx", ".doc", ".xlsx", ".xls", ".pdf", ".txt", ".rtf"):
        doc = doc[: -len(Path(doc).suffix)]
    doc = "".join("_" if c in '<>:"/\\|?*' or ord(c) < 32 else c for c in doc).strip(" .")
    return doc[:80] or "Документ"


def _take(doc: str) -> bool:
    """Готовый XPS из порта — в очередь окна выбора; False — файл ещё пишется."""
    try:
        if PORT.stat().st_size == 0:
            PORT.unlink()
            return True
        target = SPOOL / f"{datetime.now():%Y%m%d-%H%M%S} {_safe_name(doc)}.xps"
        os.replace(PORT, target)
    except FileNotFoundError:
        return True
    except OSError:
        return False
    _picks.put(target)
    return True


def _printer_loop() -> None:
    """Ставит принтер «Печать на другой ПК» и забирает напечатанное в него. Порт — один файл, поэтому задания —
    по одному: пока Windows пишет первое, следующие стоят на паузе (свои задания пользователь ставить на паузу может)."""
    spool = ctypes.WinDLL("winspool.drv")
    installed = 0.0
    current: tuple[int, str] | None = None
    handle = wintypes.HANDLE()
    while True:
        try:
            if not handle.value:
                if time.time() - installed < 600:
                    time.sleep(5)
                    continue
                installed = time.time()
                SPOOL.mkdir(parents=True, exist_ok=True)
                for old in SPOOL.glob("*.xps"):  # остались с прошлого запуска — в окно выбора
                    if old != PORT:
                        _picks.put(old)
                _log(f"принтер «{VPRINTER}»: {_ps('-Command', 'install', '-Out', str(PORT), timeout=120).get('state')}")
                if not spool.OpenPrinterW(VPRINTER, ctypes.byref(handle), None):
                    handle = wintypes.HANDLE()
                    continue
            jobs = _spool_jobs(handle)
            ids = [j[0] for j in jobs]
            if current and current[0] in ids:  # первое ещё пишется — остальные на паузу
                for job_id, _doc, paused in jobs:
                    if job_id != current[0] and not paused:
                        spool.SetJobW(handle, job_id, 0, None, 1)
            elif current:  # первое готово — забрать файл, потом пустить следующее
                if _take(current[1]):
                    current = None
            elif PORT.exists() and _take("Документ"):  # успело напечататься между проверками
                pass
            elif jobs:
                current = (jobs[0][0], jobs[0][1])
                if jobs[0][2]:
                    spool.SetJobW(handle, current[0], 0, None, 2)
        except Exception as exc:  # noqa: BLE001
            _log(f"принтер «{VPRINTER}»: {exc}")
            if handle.value:
                spool.ClosePrinter(handle)
            handle = wintypes.HANDLE()
            time.sleep(30)
        time.sleep(0.3)


def _unique(folder: Path, name: str) -> Path:
    path, n = folder / name, 2
    while path.exists():
        path = folder / f"{Path(name).stem} ({n}){Path(name).suffix}"
        n += 1
    return path


def _pick_loop() -> None:
    """Окно «куда печатать» на каждый документ по очереди; «Отмена» — документ ждёт на вкладке «Печать и скан»."""
    last_file = SPOOL / "последний.json"
    while True:
        source = _picks.get()
        try:
            if not source.exists():
                continue
            title = source.stem.split(" ", 1)[-1]
            pcs = [{"pc": p["pc"], "printers": p["printers"]} for p in _pcs() if p["alive"] and p["printers"]]
            work = Path(tempfile.mkdtemp(prefix="tolubay-vybor-"))
            try:
                _write(work / "in.json", {"title": title, "pcs": pcs, "last": _read(last_file) or {}})
                _ps("-Command", "pick", "-Device", str(work / "in.json"), "-Out", str(work / "out.json"), timeout=86400)
                answer = _read(work / "out.json") or {}
            finally:
                shutil.rmtree(work, ignore_errors=True)
            target = _unique(INBOX, f"{title}.xps")
            os.replace(source, target)
            if answer.get("action") == "print":
                _write(last_file, {"pc": answer["pc"], "printer": answer["printer"]})
                send_print({"file": target.name, "pc": answer["pc"], "printer": answer["printer"],
                            "copies": answer.get("copies") or 1})
            _log(f"«{title}»: {answer.get('action')} {answer.get('pc') or ''} {answer.get('printer') or ''}")
        except Exception as exc:  # noqa: BLE001 — документ остаётся на вкладке
            _log(f"окно выбора принтера: {exc}")
