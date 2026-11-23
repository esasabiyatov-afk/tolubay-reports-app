"""Отчёт «Проплаты» (книга R:\\Банк\\...\\Проплаты\\Проплаты ГГГГ\\<Месяц> ГГГГ.xlsx, лист ДДММГГГГ).

Решения заказчика 15.10.2026: клиенты ЗАО АКБ Толубай — по строке на отправителя (первым сам банк), сумма формулой
«=a+b+…» (одна платёжка — числом), кол-во — формулой по числу слагаемых; пустые строки клиентов скрыты; филиалы —
только общее кол-во и сумма в своих строках; K52 — итог журнала АБС (L55 «=J52-K52» = 0 — всё сошлось).
Строки ищем по подписям (у части листов всё сдвинуто на строку). Запись — копия → проверка, что остальные листы
не изменились → резервная копия → подмена файла одним действием (как «Пассив»)."""
from __future__ import annotations

import os
import re
import shutil
import tempfile
from datetime import date, datetime
from pathlib import Path
from typing import Any

import openpyxl

from .passive_safe import BUSY, _copy_sheet, _same, _values, ensure_free, prune_backups

MONTHS = ("Январь", "Февраль", "Март", "Апрель", "Май", "Июнь", "Июль", "Август", "Сентябрь", "Октябрь", "Ноябрь",
          "Декабрь")
HEAD_OFFICE = "ЗАО АКБ Толубай"
BRANCHES = {"бишкекский": "Бишкекский филиал", "запад": "Толубай-Запад"}  # часть OfficeName / подписи в книге → имя
STATUSES = ("создан", "подтвержд", "отправлен")  # после отправки в АБС статус «Отправлен» — отчёт можно делать и позже


def book_path(books_dir: str, day: date) -> Path:
    return Path(books_dir.format(year=day.year)) / f"{MONTHS[day.month - 1]} {day.year}.xlsx"


def _key(name: str) -> str:
    return " ".join(re.sub(r"[\"«»'“”]", " ", name).split()).casefold()


def _amount(x: float) -> str:
    return f"{x:.2f}".rstrip("0").rstrip(".")


def summary(items: list[dict[str, Any]], ids: set[int]) -> dict[str, Any]:
    """Клиенты ГО (только отмеченные ids) и итоги филиалов (все исходящие клиринга филиалов)."""
    clients: dict[str, dict[str, Any]] = {}
    branches = {name: {"count": 0, "sum": 0.0} for name in BRANCHES.values()}
    total = 0.0  # «Итоговая сумма» журнала АБС: все исходящие клиринга всех филиалов, статус «Все» → ячейка K52
    for t in sorted(items, key=lambda t: int(t.get("PaymentID") or 0)):
        if str(t.get("PaymentType") or "").strip() != "Клиринг" \
                or not str(t.get("DirectionType") or "").strip().casefold().startswith("исходящ"):
            continue
        total = round(total + float(t.get("TransferSumm") or 0), 2)
        if not str(t.get("OperationStatus") or "").strip().casefold().startswith(STATUSES):
            continue
        office, amount = str(t.get("OfficeName") or "").strip(), float(t.get("TransferSumm") or 0)
        if office == HEAD_OFFICE:
            if int(t["PaymentID"]) not in ids:
                continue
            sender = str(t.get("SenderFullName") or "").strip()
            key = _key(sender)
            if key == _key(HEAD_OFFICE):
                sender, key = HEAD_OFFICE, ""  # сам банк — всегда первой строкой
            entry = clients.setdefault(key, {"name": sender, "amounts": []})
            entry["amounts"].append(amount)
            continue
        for part, name in BRANCHES.items():
            if part in office.casefold():
                branches[name]["count"] += 1
                branches[name]["sum"] = round(branches[name]["sum"] + amount, 2)
    ordered = ([clients.pop("")] if "" in clients else []) + list(clients.values())
    return {"clients": ordered, "branches": branches, "total": total}


def _layout(ws: Any) -> dict[str, Any]:
    total = branch = None
    rows: dict[str, int] = {}
    for r in range(1, ws.max_row + 1):
        label = _key(str(ws[f"B{r}"].value or ""))
        if total is None and label.startswith("итого от"):
            total = r
        for part, name in BRANCHES.items():
            if part in label and "филиал" in label and name not in rows:
                rows[name] = r
                branch = branch or r
    if total is None or len(rows) != len(BRANCHES):
        raise ValueError(f"В листе «{ws.title.strip()}» не нашёл строки «Итого от ЗАО АКБ…» и строки филиалов")
    match = re.search(r"E10:E(\d+)", str(ws[f"E{total}"].value or ""))
    last = int(match.group(1)) if match else total - 2
    # сверка с АБС: J52 «=E29+E44+E46», K52 — итог журнала, L55 «=J52-K52» (0 — всё сошлось)
    # ищем по L «=Jr-Kr»: с 13.11.2026 в J52 вместо формулы стояло число — сверку не находили, K52 не обновлялся
    check = next((int(m.group(1)) for x in range(total + 1, ws.max_row + 1)
                  if (m := re.fullmatch(r"=J(\d+)-K\1", str(ws[f"L{x}"].value or "").replace(" ", "")))
                  and total < int(m.group(1)) <= x), None)
    return {"first": 10, "last": last, "total": total, "branch": rows, "between": range(total + 1, min(rows.values())),
            "check": check}


def _count(r: int) -> str:
    """Кол-во документов = число слагаемых в формуле суммы (FORMULATEXT — Excel 2013+, на 03 стоит 2013)."""
    text = f"_xlfn.FORMULATEXT(E{r})"
    return f'=IFERROR(LEN({text})-LEN(SUBSTITUTE({text},"+",""))+1,IF(E{r}="",0,1))'


def _fill(ws: Any, data: dict[str, Any]) -> dict[str, Any]:
    lay = _layout(ws)
    clients = data["clients"]
    if len(clients) > lay["last"] - lay["first"] + 1:
        raise ValueError(f"Клиентов {len(clients)}, а в листе строк только {lay['last'] - lay['first'] + 1}")
    expected: dict[str, Any] = {}
    for i, r in enumerate(range(lay["first"], lay["last"] + 1)):
        c = clients[i] if i < len(clients) else None
        amounts = c["amounts"] if c else []
        values = {"C": c["name"] if c else None, "D": _count(r) if c else None,
                  "E": (amounts[0] if len(amounts) == 1 else "=" + "+".join(map(_amount, amounts))) if c else None}
        for col, value in values.items():
            ws[f"{col}{r}"].value = value
            expected[f"{col}{r}"] = value
        ws.row_dimensions[r].hidden = c is None  # пустые строки скрыты, заполненные видны
    for name, r in lay["branch"].items():
        b = data["branches"][name]
        for col, value in (("D", b["count"]), ("E", b["sum"])):
            ws[f"{col}{r}"].value = value
            expected[f"{col}{r}"] = value
    if lay["check"]:
        r = lay["check"]
        ws[f"J{r}"].value = expected[f"J{r}"] = "=" + "+".join(f"E{x}" for x in [lay["total"], *lay["branch"].values()])
        ws[f"K{r}"].value = expected[f"K{r}"] = data["total"]
    return expected


def _filled(ws: Any) -> bool:
    lay = _layout(ws)
    return any(ws[f"{col}{r}"].value not in (None, "", 0) for r in range(lay["first"], lay["last"] + 1) for col in "CDE"
               if (r, col) != (lay["first"], "C")) \
        or any(ws[f"{col}{r}"].value not in (None, "", 0) for r in lay["branch"].values() for col in "DE")


def write(books_dir: str, day: date, data: dict[str, Any], backup_dir: Path, overwrite: bool = False) -> dict[str, Any]:
    """Пишет лист дня. Нет листа — копия последнего листа книги (очищенная); нет книги месяца — из книги прошлого
    месяца. Лист уже заполнен и overwrite=False — {"filled": True}, ничего не пишем."""
    sheet, book = day.strftime("%d%m%Y"), book_path(books_dir, day)
    work = Path(tempfile.mkdtemp(prefix="tolubay-proplaty-book-"))
    original, draft = work / "original.xlsx", work / "draft.xlsx"
    try:
        if book.exists():
            ensure_free(book)
            shutil.copy2(book, original)
            wb = openpyxl.load_workbook(original)
            base = None
        else:
            prev_day = date(day.year - (day.month == 1), (day.month - 2) % 12 + 1, 1)
            prev = book_path(books_dir, prev_day)
            if not prev.exists():
                raise ValueError(f"Нет книги «{book.name}» и книги прошлого месяца «{prev.name}» — не из чего сделать лист")
            wb = openpyxl.load_workbook(prev)
            for ws in wb.worksheets[:-1]:
                wb.remove(ws)
            base = []
        before = {ws.title: _values(ws) for ws in wb.worksheets} if base is None else {}
        ws = next((w for w in wb.worksheets if w.title.strip() == sheet), None)
        created = ws is None
        if created:
            src = wb.worksheets[-1]
            ws = wb.create_sheet(sheet)
            _copy_sheet(src, ws)
            lay = _layout(ws)
            for r in lay["between"]:  # разовые строки прошлого дня (суд, школы…) — очистить
                for col in "DE":
                    if ws[f"{col}{r}"].value not in (None, "", 0):
                        ws[f"{col}{r}"].value = None
                        ws.row_dimensions[r].hidden = True
            if base is not None:
                wb.remove(src)
                ws.title = sheet
        elif _filled(ws) and not overwrite:
            return {"filled": True, "sheet": sheet, "book": str(book)}
        expected = _fill(ws, data)
        wb.active = wb.index(ws)
        for w in wb.worksheets:  # выделен только лист дня (иначе Excel открывает группу листов — 23.11.2026)
            w.sheet_view.tabSelected = w is ws
        # книгу сохраняли с пересчётом «вручную» — наши формулы без значений были пустыми до правки ячейки (23.11.2026)
        wb.calculation.calcMode, wb.calculation.fullCalcOnLoad = "auto", True
        wb.save(draft)
        after = openpyxl.load_workbook(draft)
        for title, values in before.items():
            if title == ws.title and not created:
                continue
            new = _values(after[title])
            if values.keys() != new.keys() or any(not _same(values[k], new[k]) for k in values):
                raise ValueError(f"Проверка не прошла: изменился лист «{title.strip()}». Книга не изменена.")
        day_ws = next(w for w in after.worksheets if w.title.strip() == sheet)
        if any(not _same(v, day_ws[a].value) for a, v in expected.items()):
            raise ValueError("Проверка не прошла: лист записался не так. Книга не изменена.")
        backup = ""
        if base is None:
            ensure_free(book)
            if os.path.getmtime(book) != os.path.getmtime(original):
                raise ValueError("Книгу изменили, пока шла запись. Нажмите ещё раз.")
            backup_dir.mkdir(parents=True, exist_ok=True)
            backup = str(backup_dir / f"{book.stem} {datetime.now():%Y-%m-%d %H-%M-%S}{book.suffix}")
            shutil.copy2(original, backup)
            prune_backups(backup_dir)
        elif book.exists():
            raise ValueError(f"Книгу «{book.name}» только что создал кто-то другой. Нажмите ещё раз.")
        incoming = book.parent / f"~проплаты-запись-{os.getpid()}.tmp"
        try:
            shutil.copyfile(draft, incoming)
            os.replace(incoming, book)
        except PermissionError as exc:
            raise ValueError(BUSY.format(name=book.name)) from exc
        finally:
            if incoming.exists():
                incoming.unlink()
        return {"filled": False, "sheet": sheet, "book": str(book), "created": created, "backup": backup,
                "clients": len(data["clients"]), "payments": sum(len(c["amounts"]) for c in data["clients"])}
    finally:
        shutil.rmtree(work, ignore_errors=True)
