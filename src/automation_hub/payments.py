"""Вкладки «Проплаты» и «Гросс/исходящие»: исходящие платежи ЗАО АКБ Толубай из журнала «Клиринг/гросс» с проверкой БИК.

Журнал берётся за день (все исполнители), оставляем офис «ЗАО АКБ Толубай», тип «Клиринг» (или «Гросс»), вид «Исходящий».
БИК банков из перечня (не принимают платежи или есть проблемы) подсвечиваются — печатать ли такую платёжку,
решает человек. Перечень один на обе вкладки, правит заказчик (payments-bik.json); по умолчанию — филиалы ОАО «Оптима Банк»."""
from __future__ import annotations

import json
import re
import shutil
import tempfile
from datetime import datetime
from pathlib import Path
from typing import Any

from .statements import _worker, print_pdf
from .tolubay import ProtocolError

OFFICE = "ЗАО АКБ Толубай"
PAYMENT_TYPE = "Клиринг"
DIRECTION = "Исходящий"  # DirectionType в журнале: «Исходящий платеж»
STATUSES = ("создан", "подтвержд")  # показываем и печатаем только «Создан» и «Подтверждён»
# «Гросс/исходящие» (заказчик 28.10.2026): всё как у клиринга, только тип «Гросс» и «Отправлен» тоже считается
KINDS = {"clearing": (PAYMENT_TYPE, STATUSES), "gross": ("Гросс", STATUSES + ("отправлен",))}

# Реквизиты ОАО «Оптима Банк» (rekvisit_optima_bank_soms.pdf, приложение №1): БИК → филиал.
DEFAULT_BIKS = {
    "109018": "Оптима Банк — Бишкекский Центральный филиал",
    "109008": "Оптима Банк — Бишкекский филиал №1",
    "109012": "Оптима Банк — Бишкекский филиал №2",
    "109014": "Оптима Банк — Бишкекский филиал №3",
    "109015": "Оптима Банк — Бишкекский филиал №4",
    "109016": "Оптима Банк — Бишкекский филиал №5",
    "109023": "Оптима Банк — Бишкекский филиал №7",
    "109024": "Оптима Банк — Бишкекский филиал №8",
    "109007": "Оптима Банк — филиал в г. Балыкчы",
    "109013": "Оптима Банк — филиал в г. Чолпон-Ата",
    "109002": "Оптима Банк — филиал в г. Жалал-Абад",
    "109019": "Оптима Банк — филиал в г. Кант",
    "109006": "Оптима Банк — филиал в г. Каракол",
    "109021": "Оптима Банк — филиал в г. Кызыл-Кия",
    "109003": "Оптима Банк — филиал в г. Ош",
    "109020": "Оптима Банк — филиал в г. Ош №1",
    "109004": "Оптима Банк — филиал в г. Талас",
    "109009": "Оптима Банк — филиал в г. Токмок",
    "109005": "Оптима Банк — филиал в г. Кара-Балта",
    "109022": "Оптима Банк — Центр обслуживания корпоративного бизнеса",
}


def load_biks(path: Path) -> dict[str, str]:
    if path.is_file():
        try:
            data = json.loads(path.read_text(encoding="utf-8-sig"))
        except ValueError as exc:
            raise ValueError(f"Файл {path.name} повреждён: {exc}") from exc
        return {str(k).strip(): str(v).strip() for k, v in (data.get("biks") or {}).items() if str(k).strip()}
    return dict(DEFAULT_BIKS)


def save_biks(path: Path, text: str) -> dict[str, str]:
    """Перечень из текста: по строке «БИК название» (название можно не писать)."""
    biks: dict[str, str] = {}
    for line in text.splitlines():
        match = re.match(r"\s*(\d{4,9})\b[\s,;:—–-]*(.*)$", line)
        if line.strip() and not match:
            raise ValueError(f"Не понял строку «{line.strip()}»: в начале должен быть БИК (цифры)")
        if match:
            biks[match.group(1)] = match.group(2).strip()
    temp = path.with_suffix(".tmp")
    temp.write_text(json.dumps({"biks": biks}, ensure_ascii=False, indent=2), encoding="utf-8")
    temp.replace(path)
    return biks


def outgoing(items: list[dict[str, Any]], kind: str = "clearing") -> list[dict[str, Any]]:
    """Фильтры журнала: филиал ЗАО АКБ Толубай, тип Клиринг (или Гросс), вид Исходящие; порядок — от старых к новым.

    Порядок по PaymentID (растёт с каждой новой платёжкой): время OperationDate после отправки у всей пачки одно."""
    if kind not in KINDS:
        raise ValueError(f"Неизвестный вид платежей: {kind}")
    payment_type, statuses = KINDS[kind]
    rows = [t for t in items
            if str(t.get("OfficeName") or "").strip() == OFFICE
            and str(t.get("PaymentType") or "").strip() == payment_type
            and str(t.get("DirectionType") or "").strip().casefold().startswith(DIRECTION.casefold())
            and str(t.get("OperationStatus") or "").strip().casefold().startswith(statuses)]
    return sorted(rows, key=lambda t: int(t.get("PaymentID") or 0))


def _key(name: str) -> str:
    return " ".join(re.sub(r"[\"«»'“”]", " ", name).split()).casefold()


def is_bank(t: dict[str, Any]) -> bool:
    """Отправитель — сам банк (любое написание «ЗАО АКБ ТОЛУБАЙ», с кавычками или без)."""
    return _key(str(t.get("SenderFullName") or "")) == _key(OFFICE)


# Отправители, которые приносят платёжки сами, — их не печатаем (в таблице и книге остаются). 16.10.2026:
# «Представительство ФГУП МИА Россия сегодня в КР г. Бишкек».
NO_PRINT = ("миа россия",)


def brings_own(t: dict[str, Any]) -> bool:
    return any(part in _key(str(t.get("SenderFullName") or "")) for part in NO_PRINT)


def describe(t: dict[str, Any], biks: dict[str, str]) -> dict[str, Any]:
    bik = str(t.get("ReceiverBIK") or "").strip()
    return {
        "id": t["PaymentID"], "time": str(t.get("OperationDate") or "")[11:19], "no": str(t.get("PaymentNo") or "").strip(),
        "sender": str(t.get("SenderFullName") or "").strip(), "account": str(t.get("SenderAccountNo") or "").strip(),
        "receiver": str(t.get("ReceiverFullName") or "").strip(), "receiver_account": str(t.get("ReceiverAccountNo") or "").strip(),
        "bik": bik, "amount": t.get("TransferSumm"), "status": str(t.get("OperationStatus") or "").strip(),
        "comment": str(t.get("PaymentComment") or "").strip(), "flag": (biks[bik] or "в перечне") if bik in biks else None,
        "no_print": brings_own(t),
    }


def branch_clearing(items: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Исходящий клиринг филиалов (не ГО) — только посмотреть: БИК по перечню и не подтверждённые (статус «Создан»).

    Статусы Создан/Подтверждён/Отправлен (как для итогов филиалов в книге), от старых к новым."""
    rows = [t for t in items
            if str(t.get("OfficeName") or "").strip() != OFFICE
            and str(t.get("PaymentType") or "").strip() == PAYMENT_TYPE
            and str(t.get("DirectionType") or "").strip().casefold().startswith(DIRECTION.casefold())
            and str(t.get("OperationStatus") or "").strip().casefold().startswith(STATUSES + ("отправлен",))]
    return sorted(rows, key=lambda t: int(t.get("PaymentID") or 0))


def list_payments(client: Any, day_text: str, biks: dict[str, str], kind: str = "clearing") -> dict[str, list[dict[str, Any]]]:
    """Платёжки ГО (для печати) и филиалов (только проверка БИК и подтверждения; у гросса — нет) — из одного журнала."""
    day = datetime.strptime(day_text, "%d.%m.%Y").date()
    items = client.list_clearing_gross(day)
    branches = []
    for t in branch_clearing(items) if kind == "clearing" else []:
        row = describe(t, biks)
        office = str(t.get("OfficeName") or "")
        row["office"] = "Бишкекский" if "бишкек" in office.casefold() else "Толубай-Запад" if "запад" in office.casefold() else office
        row["unconfirmed"] = row["status"].casefold().startswith("создан")
        branches.append(row)
    return {"rows": [describe(t, biks) for t in outgoing(items, kind)], "branches": branches}


def print_payments(client: Any, day_text: str, ids: list[int], printer: str, preview: Path | None = None,
                   kind: str = "clearing") -> dict[str, Any]:
    """Печать выбранных платёжек от старых к новым: верхняя копия, по две на лист (как в «Выписках»);
    платёжки самого банка — целиком."""
    _worker("check", timeout=120)
    day = datetime.strptime(day_text, "%d.%m.%Y").date()
    wanted = {int(i) for i in ids}
    rows = [t for t in outgoing(client.list_clearing_gross(day), kind) if int(t["PaymentID"]) in wanted]
    own = [t for t in rows if brings_own(t)]
    rows = [t for t in rows if not brings_own(t)]
    if not rows:
        raise ValueError("Нечего печатать: " + ("эти платёжки отправитель приносит сам" if own else "не выбрано ни одной"))
    work = Path(tempfile.mkdtemp(prefix="tolubay-proplaty-"))
    try:
        def pdf(t: dict[str, Any]) -> Any:
            def load(c: Any) -> Any:
                try:
                    return c.payment_order_pdf(t, work)  # файл payment-<ID>.pdf — у каждой свой
                except (ProtocolError, ValueError) as exc:  # одна платёжка не должна срывать всю печать
                    return exc
            return load

        jobs: list[dict[str, Any]] = []
        notes: list[str] = []
        for t, result in zip(rows, client.parallel([pdf(t) for t in rows])):  # одновременно на нескольких сессиях АБС
            if isinstance(result, Exception):
                notes.append(f"перевод {t.get('PaymentID')}: {result}")
            else:
                # платёжки самого банка (отправитель ЗАО АКБ Толубай) — целиком, остальные — верхняя копия
                jobs.append({"pdf": str(result), "top_half": not is_bank(t)})
        if not jobs:
            raise ValueError("Печатные формы не получены: " + "; ".join(notes))
        job_file = work / "job.json"
        job_file.write_text(json.dumps(jobs, ensure_ascii=False), encoding="utf-8")
        combined = work / f"{'Гросс' if kind == 'gross' else 'Проплаты'} {day_text}.pdf"
        pages = _worker("compose", str(job_file), str(combined))
        if preview is not None:
            shutil.copyfile(combined, preview)
        else:
            print_pdf(combined, printer, work)
        return {"pages": pages, "payments": len(jobs), "notes": notes, "own": len(own)}
    finally:
        shutil.rmtree(work, ignore_errors=True)
