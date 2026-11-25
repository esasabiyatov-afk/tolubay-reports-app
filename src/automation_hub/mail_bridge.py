"""«Почта» (docs/mail.md): ящик ubuio@ на 03 через Outlook на TOL-GO-RKO-1 и папку mailbridge на R:.

TOL (mail_tol.ps1) пишет TOL.json (жив ли, открыт ли Outlook) и список.json (заголовки писем); 03 кладёт задания
в запросы\\<id>.json: open — выгрузить письмо в письма\\<ключ>\\, send — отправить; ход — в ответы\\<id>.json.
Письмо на 03 «скачивается» — копия папки письма в Документы\\Почта ubuio (М2).
"""
from __future__ import annotations

import base64
import json
import os
import re
import shutil
import time
import uuid
from datetime import datetime
from pathlib import Path
from typing import Any

BRIDGE = Path(r"R:\Банк\Управление бухгалтерского учета и отчетности\Операционный отдел\ESEN\mailbridge")
PCS = {"UBUIO_03_BO"}  # М6: вкладка только на 03; для проверки на другом ПК — TOLUBAY_MAIL=1
LOCAL = Path(os.environ.get("USERPROFILE") or Path.home()) / "Documents" / "Почта ubuio"
WAIT_MIN = 10  # М9: больше 10 мин без TOL — «TOL не отвечает»
MAX_FILES = 20 * 1024 * 1024

_list_cache: dict[str, Any] = {"mtime": None, "data": None}
_tol_seen: dict[str, Any] = {"value": None, "at": 0.0}


def enabled() -> bool:
    return os.environ.get("COMPUTERNAME", "").upper() in PCS or os.environ.get("TOLUBAY_MAIL") == "1"


def _read(path: Path) -> Any:
    for _ in range(3):
        try:
            return json.loads(path.read_text(encoding="utf-8-sig"))
        except FileNotFoundError:
            return None
        except (OSError, ValueError):
            time.sleep(0.2)  # TOL как раз переписывает файл
    return None


def _write(path: Path, data: Any) -> None:
    tmp = path.with_name(path.name + f".{os.getpid()}.tmp")
    tmp.write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    os.replace(tmp, path)


def _tol() -> dict[str, Any]:
    """Жив ли TOL: часы TOL и 03 расходятся, поэтому смотрим, меняется ли TOL.json (раз в минуту)."""
    info = _read(BRIDGE / "TOL.json") or {}
    now = time.time()
    stamp = info.get("time")
    if stamp != _tol_seen["value"]:
        if _tol_seen["value"] is None:  # первый взгляд после запуска — по часам, с запасом на расхождение
            try:
                age = abs(now - datetime.strptime(stamp, "%Y-%m-%d %H:%M:%S").timestamp())
            except (TypeError, ValueError):
                age = 1e9
            _tol_seen["at"] = now if age < 15 * 60 else 0.0
        else:
            _tol_seen["at"] = now
        _tol_seen["value"] = stamp
    alive = bool(_tol_seen["at"]) and now - _tol_seen["at"] < 3 * 60
    if not stamp:
        text = "TOL-GO-RKO-1 ещё не включал помощник почты"
    elif not alive:
        text = f"TOL-GO-RKO-1 не отвечает (последний раз {stamp[11:16]} по его часам) — выключен или нет сети"
    elif not info.get("outlook"):
        text = info.get("error") or "Outlook на TOL закрыт"
    else:
        text = ""
    return {"alive": alive and bool(info.get("outlook")), "problem": text, "time": stamp or "",
            "outbox": info.get("outbox") or 0}


def _letters() -> dict[str, Any]:
    path = BRIDGE / "список.json"
    try:
        mtime = path.stat().st_mtime
    except OSError:
        return {"inbox": [], "sent": []}
    if mtime != _list_cache["mtime"]:
        data = _read(path)
        if isinstance(data, dict):
            _list_cache.update(mtime=mtime, data=data)
    return _list_cache["data"] or {"inbox": [], "sent": []}


def _outgoing() -> list[dict[str, Any]]:
    """Письма, отправленные с 03, и их ход (М9)."""
    out = []
    for req_path in (BRIDGE / "запросы").glob("*.json"):
        req = _read(req_path)
        if not isinstance(req, dict) or req.get("op") != "send":
            continue
        ans = _read(BRIDGE / "ответы" / req_path.name) or {}
        state = ans.get("state") or "ждёт TOL"
        minutes = (time.time() - float(req.get("created") or 0)) / 60
        if not ans and minutes > WAIT_MIN:
            state = "TOL не отвечает"
        elif state == "в Исходящих Outlook" and minutes > WAIT_MIN:
            state = f"в Исходящих Outlook уже {int(minutes)} мин — Outlook на TOL не может отправить"
        out.append({"id": req_path.stem, "to": req.get("to", ""), "subject": req.get("subject", ""),
                    "at": req.get("at", ""), "state": state, "sent": ans.get("sent", ""),
                    "created": float(req.get("created") or 0)})
    out.sort(key=lambda r: r["created"], reverse=True)
    return out


def state() -> dict[str, Any]:
    if not enabled():
        return {"enabled": False}
    if not BRIDGE.is_dir():
        return {"enabled": True, "tol": {"alive": False, "problem": f"Нет папки {BRIDGE}"}, "inbox": [], "sent": [],
                "outgoing": []}
    letters = _letters()
    return {"enabled": True, "tol": _tol(), "inbox": letters.get("inbox") or [], "sent": letters.get("sent") or [],
            "outgoing": _outgoing()}


def _check_key(key: str) -> str:
    if not re.fullmatch(r"[0-9a-f]{16}", key or ""):
        raise ValueError("Неверное письмо")
    return key


def _local_dir(key: str) -> Path | None:
    if LOCAL.is_dir():
        for p in LOCAL.iterdir():
            if p.is_dir() and p.name.endswith(key[:8]):
                return p
    return None


def _safe(text: str) -> str:
    text = re.sub(r'[\\/:*?"<>|\x00-\x1f]+', " ", text or "").strip(" .")
    return re.sub(r"\s+", " ", text)[:50].strip(" .") or "без темы"


def _download(key: str) -> Path:
    """М2: письмо с вложениями — копией на 03 (Документы\\Почта ubuio)."""
    src = BRIDGE / "письма" / key
    meta = _read(src / "письмо.json") or {}
    have = _local_dir(key)
    if have and (have / "письмо.json").is_file():
        return have
    when = (meta.get("received") or meta.get("sent") or "")[:10]
    dst = LOCAL / f"{when} {_safe(meta.get('subject', ''))} {key[:8]}".strip()
    tmp = dst.with_name(dst.name + ".tmp")
    shutil.rmtree(tmp, ignore_errors=True)
    shutil.copytree(src, tmp)
    os.replace(tmp, dst)
    return dst


def open_letter(data: dict[str, Any]) -> dict[str, Any]:
    """Открыть письмо: есть копия на 03 или в mailbridge — сразу; нет — задание TOL и ждать (страница спрашивает снова)."""
    key = _check_key(str(data.get("key", "")))
    entry = str(data.get("id", ""))
    if not re.fullmatch(r"[0-9A-Fa-f]{16,400}", entry):
        raise ValueError("Неверное письмо")
    local = _local_dir(key)
    if not (local and (local / "письмо.json").is_file()):
        if not (BRIDGE / "письма" / key / "письмо.json").is_file():
            wait = str(data.get("wait") or "")
            if wait and re.fullmatch(r"[\w-]{1,60}", wait):
                ans = _read(BRIDGE / "ответы" / f"{wait}.json") or {}
                if str(ans.get("state", "")).startswith("ошибка"):
                    raise ValueError(f"TOL не выгрузил письмо: {ans['state']}")
                return {"wait": wait}
            rid = f"open-{datetime.now():%Y%m%d-%H%M%S}-{uuid.uuid4().hex[:6]}"
            _write(BRIDGE / "запросы" / f"{rid}.json", {"op": "open", "entry": entry, "created": time.time(),
                                                        "pc": os.environ.get("COMPUTERNAME", "")})
            return {"wait": rid}
        local = _download(key)
    meta = _read(local / "письмо.json") or {}
    meta["folder"] = str(local)
    return {"letter": meta}


def letter_file(key: str, name: str) -> Path:
    """Файл из копии письма на 03 (для окна письма на странице)."""
    local = _local_dir(_check_key(key))
    if not local:
        raise FileNotFoundError(key)
    path = (local / name).resolve()
    if path.parent != local.resolve() or not path.is_file():
        raise FileNotFoundError(name)
    return path


def open_file(data: dict[str, Any]) -> dict[str, Any]:
    key = str(data.get("key", ""))
    name = str(data.get("name", ""))
    path = letter_file(key, name) if name else _local_dir(_check_key(key))
    if not path:
        raise ValueError("Письмо ещё не скачано")
    os.startfile(path)  # noqa: S606
    return {"ok": True}


def send(data: dict[str, Any]) -> dict[str, Any]:
    """М3: письмо + файлы — заданием в mailbridge; отправит Outlook на TOL с ubuio@."""
    to = str(data.get("to", "")).strip()
    cc = str(data.get("cc", "")).strip()
    subject = str(data.get("subject", "")).strip()
    body = str(data.get("body", ""))
    if not re.search(r"[^@\s;,]+@[^@\s;,]+\.[^@\s;,]+", to):
        raise ValueError("Кому: впишите адрес почты")
    files = data.get("files") or []
    blobs = []
    for f in files:
        name = _safe_file(str(f.get("name", "")))
        blob = base64.b64decode(str(f.get("data", "")))
        blobs.append((name, blob))
    if sum(len(b) for _, b in blobs) > MAX_FILES:
        raise ValueError("Вложения больше 20 МБ — почта такие не пропустит")
    names = []
    rid = f"send-{datetime.now():%Y%m%d-%H%M%S}-{uuid.uuid4().hex[:6]}"
    if blobs:
        folder = BRIDGE / "запросы" / rid
        folder.mkdir(parents=True)
        for name, blob in blobs:
            base, ext, n = Path(name).stem, Path(name).suffix, 1
            while name.lower() in (x.lower() for x in names):
                n += 1
                name = f"{base} ({n}){ext}"
            (folder / name).write_bytes(blob)
            names.append(name)
    _write(BRIDGE / "запросы" / f"{rid}.json", {
        "op": "send", "to": to, "cc": cc, "subject": subject, "body": body, "files": names,
        "created": time.time(), "at": f"{datetime.now():%d.%m.%Y %H:%M}", "pc": os.environ.get("COMPUTERNAME", "")})
    return {"id": rid}


def _safe_file(name: str) -> str:
    name = re.sub(r'[\\/:*?"<>|\x00-\x1f]', "_", Path(name).name).strip(" .")
    return name[-120:] or "файл"
