"""Запись данных «Пассив» в лист за день в книге «пассив <месяц>.xlsx»."""
from __future__ import annotations

from copy import copy
from datetime import date
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.worksheet.worksheet import Worksheet

# Диапазоны ввода шаблона дня (подтверждены по листу 02102026): (колонка имени, колонка суммы, первая, последняя строка)
BLOCKS = {
    "requests": ("H", "I", 4, 29),  # заявки на следующий день (самые крупные поступления через корсчёт)
    "cash_out": ("H", "I", 33, 92),  # снятие с р/счетов через кассу
    "balances": ("J", "K", 4, 80),  # остатки на р/счетах >= 100 000
    "unclear": ("J", "K", 84, 89),  # невыясненные суммы (21199)
    "incoming": ("B", "C", 33, 86),  # поступления через корсчет
    "outgoing": ("E", "F", 33, 86),  # проплаты через кор.счёт
    "cash_in": ("B", "C", 91, 110),  # поступления через кассу на р/счета
    "internal": ("E", "F", 91, 110),  # внутренние проплаты (заказчик вписывает в готовый лист; здесь очищаются)
}
BLOCK1_FIRST, BLOCK1_LAST = 4, 29  # клиенты из файла «ву»: B — название, C..F — суммы
RATES_CELLS = ("D1", "E1", "F1")  # курсы USD, EUR, RUB
COUNT_LABEL_COLUMN = "M"
COUNT_VALUE_COLUMN = "N"


def sheet_name(day: date) -> str:
    return day.strftime("%d%m%Y")


def _sheet_date(title: str) -> date | None:
    text = title.strip()
    if len(text) == 8 and text.isdigit():
        try:
            return date(int(text[4:]), int(text[2:4]), int(text[:2]))
        except ValueError:
            return None
    return None


def _find_template(wb: openpyxl.Workbook, day: date) -> Worksheet:
    """Образец: лист последнего дня, который раньше нужного (иначе последний лист-дата)."""
    dated = [(d, s) for s in wb.worksheets if (d := _sheet_date(s.title))]
    if not dated:
        raise ValueError("В книге нет ни одного листа за день для образца")
    earlier = [item for item in dated if item[0] < day]
    return max(earlier or dated, key=lambda item: item[0])[1]

def _clear(ws: Worksheet, name_col: str, sum_col: str, first: int, last: int, *, extra_cols: str = "") -> None:
    for row in range(first, last + 1):
        for col in (name_col, sum_col, *extra_cols):
            ws[f"{col}{row}"].value = None


def _put_rows(ws: Worksheet, key: str, rows: list[dict[str, Any]]) -> None:
    name_col, sum_col, first, last = BLOCKS[key]
    capacity = last - first + 1
    if len(rows) > capacity:
        raise ValueError(f"Блок «{key}»: {len(rows)} строк, в шаблоне места на {capacity}")
    _clear(ws, name_col, sum_col, first, last)
    for offset, item in enumerate(rows):
        name_cell = ws[f"{name_col}{first + offset}"]
        sum_cell = ws[f"{sum_col}{first + offset}"]
        name_cell.value = item["name"]
        sum_cell.value = item["amount"]
    for row in range(first, last + 1):  # жирный шрифт только у строк с bold
        flag = False
        index = row - first
        if index < len(rows):
            flag = bool(rows[index].get("bold"))
        for col in (name_col, sum_col):
            cell = ws[f"{col}{row}"]
            font = copy(cell.font)
            font.b = flag
            cell.font = font


def _put_block1(ws: Worksheet, rows: list[dict[str, Any]]) -> None:
    capacity = BLOCK1_LAST - BLOCK1_FIRST + 1
    if len(rows) > capacity:
        raise ValueError(f"Клиенты из «ву»: {len(rows)} строк, в шаблоне места на {capacity}")
    for row in range(BLOCK1_FIRST, BLOCK1_LAST + 1):
        for col in "BCDEF":
            ws[f"{col}{row}"].value = None
    for offset, item in enumerate(rows):
        row = BLOCK1_FIRST + offset
        ws[f"B{row}"].value = item["name"]
        for col, key in zip("CDEF", ("total", "usd", "eur", "rub")):
            ws[f"{col}{row}"].value = item[key]


# строки колонок M/N для сотрудников: (первая, последняя, с какой строки искать свободное место)
EMPLOYEE_ROWS = {"rko": (4, 10, 5), "oka": (15, 18, 15)}


def _label_key(text: Any) -> str:
    """Фамилия: подписи в разных листах пишутся по-разному («Жанырбек у Э.», «Жанырбек у.Э.»)."""
    words = str(text or "").replace(".", " ").split()
    return words[0].casefold() if words else ""


def _put_employees(ws: Worksheet, employees: dict[str, list[dict[str, Any]]]) -> list[str]:
    """Сотрудники из настроек: уже стоящие в листе получают число, новые добавляются в свободную строку,
    ушедшие (нет в настройках) убираются. Возвращает замечания (например, «нет места»)."""
    notes: list[str] = []
    for kind, (first, last, search_from) in EMPLOYEE_ROWS.items():
        wanted = employees.get(kind, [])
        keys = {_label_key(item["label"]): item for item in wanted}
        rows = list(range(first, last + 1))
        taken: dict[str, int] = {}
        for row in rows:
            label = ws[f"{COUNT_LABEL_COLUMN}{row}"].value
            key = _label_key(label)
            if not key:
                continue
            if key in keys and key not in taken:
                taken[key] = row
            else:  # сотрудника больше нет в настройках
                ws[f"{COUNT_LABEL_COLUMN}{row}"].value = None
                ws[f"{COUNT_VALUE_COLUMN}{row}"].value = None
        order = [r for r in rows if r >= search_from] + [r for r in rows if r < search_from]
        for key, item in keys.items():
            row = taken.get(key)
            if row is None:
                row = next((r for r in order if not _label_key(ws[f"{COUNT_LABEL_COLUMN}{r}"].value)), None)
                if row is None:
                    notes.append(f"Нет места для «{item['label']}» в колонке M (строки {first}–{last}); освободите строку в шаблоне")
                    continue
                ws[f"{COUNT_LABEL_COLUMN}{row}"].value = item["label"]
            ws[f"{COUNT_VALUE_COLUMN}{row}"].value = item["count"]
    return notes

def write_day_sheet(path: str | Path, day: date, data: dict[str, Any]) -> tuple[str, list[str]]:
    """Создаёт (или пересоздаёт) лист за день по образцу последнего листа и сохраняет книгу."""
    path = Path(path)
    wb = openpyxl.load_workbook(path)
    name = sheet_name(day)
    existing = next((s for s in wb.worksheets if s.title.strip() == name), None)
    template = _find_template(wb, day) if existing is None else None
    if existing is not None:
        ws = existing
    else:
        ws = wb.copy_worksheet(template)
        ws.title = name
    if "block1" in data:
        _put_block1(ws, data["block1"])
    for key in BLOCKS:
        if key in data:
            _put_rows(ws, key, data[key])
    missing: list[str] = []
    if "employees" in data:
        missing = _put_employees(ws, data["employees"])
    for cell, value in (data.get("cells") or {}).items():  # одиночные ячейки: курсы, доходы за обналичивание и т.п.
        ws[cell].value = value
    wb.active = wb.worksheets.index(ws)  # книга откроется сразу на этом листе
    for other in wb.worksheets:
        other.sheet_view.tabSelected = other is ws
    wb.save(path)
    return name, missing




