"""«Поиск по ИНН» (заказчик 05.11.2026): список лиц в Excel (6000+ строк) — есть ли у нас клиент с таким ИНН.

Человек выбирает файл, лист и столбец с ИНН; каждый ИНН ищем в АБС (поиск клиента по ИНН, только чтение) на нескольких
сессиях сразу. Итог — новый файл рядом со списком: все строки листа и справа «Клиент в АБС», код, наименование.
"""
from __future__ import annotations

import re
from pathlib import Path
from typing import Any

import openpyxl
import xlrd
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

RESULT_COLUMNS = ("ИНН (14 цифр)", "Клиент в АБС", "Код клиента", "ФИО / наименование в АБС", "Документ / ИНН в АБС")
FOUND, MISSING, BAD, FAILED = "Есть", "Нет", "ИНН неверный", "АБС не ответила — проверить ещё раз"
SUFFIX = " - проверка в АБС.xlsx"


def read_sheets(path: Path, sheet: str = "") -> tuple[list[str], str, list[list[Any]]]:
    """(листы книги, выбранный лист, строки листа — значения ячеек)."""
    if path.suffix.lower() == ".xls":
        book = xlrd.open_workbook(str(path), on_demand=True)
        try:
            names = book.sheet_names()
            name = sheet if sheet in names else names[0]
            ws = book.sheet_by_name(name)
            rows = [[_xls_value(ws.cell(r, c)) for c in range(ws.ncols)] for r in range(ws.nrows)]
        finally:
            book.release_resources()
        return names, name, rows
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        names = wb.sheetnames
        name = sheet if sheet in names else names[0]
        rows = [list(r) for r in wb[name].iter_rows(values_only=True)]
    finally:
        wb.close()  # read_only держит файл открытым
    while rows and not any(v not in (None, "") for v in rows[-1]):
        rows.pop()
    return names, name, rows


def _xls_value(cell: Any) -> Any:
    if cell.ctype == xlrd.XL_CELL_NUMBER and float(cell.value).is_integer():
        return int(cell.value)
    return None if cell.ctype == xlrd.XL_CELL_EMPTY else cell.value


def norm_inn(value: Any) -> str:
    """ИНН из ячейки: 14 цифр или "" (не ИНН). Числом Excel теряет первые нули у ИНН фирм (0110…, 0091…) — возвращаем."""
    if value is None or isinstance(value, bool):
        return ""
    if isinstance(value, float):
        if not value.is_integer():
            return ""
        value = int(value)
    if isinstance(value, int):
        return str(value).zfill(14) if 12 <= len(str(value)) <= 14 else ""
    digits = re.sub(r"[\s' ]", "", str(value))
    if not digits.isdigit():
        return ""
    if len(digits) == 13:
        digits = "0" + digits
    return digits if len(digits) == 14 else ""


def columns(rows: list[list[Any]]) -> list[dict[str, Any]]:
    """Столбцы для выбора: буква, заголовок (первая строка), пример, сколько в нём разных ИНН."""
    width = max((len(r) for r in rows), default=0)
    out = []
    for c in range(width):
        values = [r[c] for r in rows if c < len(r)]
        count = len({norm_inn(v) for v in values} - {""})
        head = next((str(v).strip() for v in values[:1] if v not in (None, "") and not norm_inn(v)), "")
        sample = next((str(v).strip() for v in values[1 if head else 0:] if v not in (None, "")), "")
        if head or count or sample:
            out.append({"index": c, "letter": get_column_letter(c + 1), "title": head[:60], "sample": sample[:40],
                        "inn": count})
    return out


def has_header(rows: list[list[Any]], col: int) -> bool:
    return bool(rows) and not norm_inn(rows[0][col] if col < len(rows[0]) else None)


def match(inn: str, customers: list[Any]) -> list[Any]:
    """Поиск АБС по ИНН — «по началу»: оставляем клиентов, у кого в документе ровно этот ИНН."""
    return [c for c in customers if inn in re.findall(r"\d{12,}", c.identity)]


def result_path(source: Path, fallback: Path, sheet: str = "") -> Path:
    """Итог — рядом со списком; папка только для чтения — в папку отчётов приложения. Листов несколько — у каждого свой итог."""
    sheet = re.sub(r'[\\/:*?"<>|]', "_", sheet).strip()
    name = source.stem + (f" - {sheet}" if sheet else "") + SUFFIX
    for folder in (source.parent, fallback):
        try:
            folder.mkdir(parents=True, exist_ok=True)
            probe = folder / "~inn-check.tmp"
            probe.write_bytes(b"")
            probe.unlink()
            return folder / name
        except OSError:
            continue
    raise OSError("Некуда сохранить итог: папка списка и папка отчётов недоступны для записи")


def write_result(target: Path, sheet: str, rows: list[list[Any]], col: int, found: dict[str, list[Any]]) -> None:
    """Все строки листа как были (значения) + справа столбцы результата; найденные строки — зелёные."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = (sheet or "Проверка")[:31]
    width = max((len(r) for r in rows), default=0)
    header = has_header(rows, col)
    green = PatternFill("solid", fgColor="E2F0D9")
    for i, row in enumerate(rows):
        values = list(row) + [None] * (width - len(row))
        if i == 0 and header:
            ws.append(values + list(RESULT_COLUMNS))
            for cell in ws[1]:
                cell.font = Font(bold=True)
            continue
        inn = norm_inn(values[col] if col < len(values) else None)
        raw = values[col] if col < len(values) else None
        if not inn:
            extra = ["", BAD if raw not in (None, "") else "", "", "", ""]
        elif inn in found and found[inn] is None:
            extra = [inn, FAILED, "", "", ""]
        else:
            hits = found.get(inn) or []
            extra = [inn, FOUND if hits else MISSING, "; ".join(c.customer_id for c in hits),
                     "; ".join(" ".join(c.name.split()) for c in hits), "; ".join(c.identity.strip(" /") for c in hits)]
        ws.append(values + extra)
        if inn and found.get(inn):
            for cell in ws[ws.max_row]:
                cell.fill = green
    for c in range(width + len(RESULT_COLUMNS)):
        ws.column_dimensions[get_column_letter(c + 1)].width = 18 if c < width else (32 if c == width + 3 else 16)
    ws.freeze_panes = "A2" if header else None
    if header and ws.max_row > 1:
        ws.auto_filter.ref = ws.dimensions
    tmp = target.with_name(target.name + ".tmp")
    wb.save(tmp)
    try:
        tmp.replace(target)
    except PermissionError as exc:
        tmp.unlink(missing_ok=True)
        raise PermissionError(f"Файл «{target.name}» открыт в Excel — закройте его и проверьте ещё раз") from exc
