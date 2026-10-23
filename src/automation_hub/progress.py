"""Ход работы для полосы Толика — по замерам, а не «для вида».

Каждая кнопка (маршрут /api/...) — «работа»; каждый ответ АБС — шаг. АБС сама не сообщает, сколько ей осталось
(часто это один долгий запрос), поэтому сравниваем с последними удачными прогонами той же кнопки: сколько было шагов
и секунд (помним в файле рядом с программой, общий для всех ПК). Первый раз — без процентов, только секунды.
Всё здесь — только украшение: любая ошибка глотается, работе приложения не мешает.
"""
from __future__ import annotations

import json
import os
import threading
import time
from pathlib import Path
from typing import Any

_local = threading.local()
_lock = threading.Lock()
_jobs: dict[int, dict[str, Any]] = {}
_stats: dict[str, list[list[float]]] | None = None
_file: Path | None = None


def setup(path: Path) -> None:
    global _file
    _file = path


def _load() -> dict[str, list[list[float]]]:
    global _stats
    if _stats is None:
        try:
            _stats = json.loads(_file.read_text("utf-8")) if _file and _file.is_file() else {}
        except Exception:
            _stats = {}
    return _stats


def _expected(route: str) -> tuple[int, float]:
    """Середина последних прогонов: (шагов АБС, секунд); (0, 0) — ещё не замеряли."""
    runs = [r for r in _load().get(route) or [] if isinstance(r, list) and len(r) == 2]
    if not runs:
        return 0, 0.0
    mid = len(runs) // 2
    return int(sorted(r[0] for r in runs)[mid]), float(sorted(r[1] for r in runs)[mid])


def current() -> dict[str, Any] | None:
    return getattr(_local, "job", None)


def attach(job: dict[str, Any] | None) -> None:
    """Потоки parallel() считают шаги в работу вызвавшего потока."""
    _local.job = job


def start(route: str) -> None:
    job = {"route": route, "done": 0, "t0": time.time()}
    with _lock:
        job["expected"], job["secs"] = _expected(route)
        _jobs[id(job)] = job
    _local.job = job


def step() -> None:
    job = current()
    if job is not None:
        job["done"] += 1


def finish(ok: bool) -> None:
    job = current()
    _local.job = None
    if job is None:
        return
    with _lock:
        _jobs.pop(id(job), None)
        secs = round(time.time() - job["t0"], 1)
        if not ok or secs < 1:  # быстрое и ошибки не запоминаем
            return
        stats = _load()
        stats[job["route"]] = ((stats.get(job["route"]) or []) + [[job["done"], secs]])[-5:]
        try:
            if _file:
                tmp = _file.with_name(f"{_file.name}.{os.getpid()}.tmp")
                tmp.write_text(json.dumps(stats, ensure_ascii=False), "utf-8")
                os.replace(tmp, _file)
        except Exception:
            pass


def snapshot() -> list[dict[str, Any]]:
    with _lock:
        now = time.time()
        return [{"route": j["route"], "done": j["done"], "expected": j["expected"], "secs": j["secs"],
                 "elapsed": round(now - j["t0"], 1)} for j in _jobs.values()]
