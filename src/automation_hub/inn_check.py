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


def result_path(source: Path, fallback: Path, sheet: str = "", suffix: str = SUFFIX) -> Path:
    """Итог — рядом со списком; папка только для чтения — в папку отчётов приложения. Листов несколько — у каждого свой итог."""
    sheet = re.sub(r'[\\/:*?"<>|]', "_", sheet).strip()
    name = source.stem + (f" - {sheet}" if sheet else "") + suffix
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


# ---- «Заполнить ответ» (заказчик 25.11.2026): копия того же файла, вписываем только в выбранные столбцы ----
FILL_SUFFIX = " - заполнено.xlsx"
FILL_COLUMNS = {  # что куда пишем → по какому заголовку столбец выбирается сам (моё)
    "yes": ("наличие",), "account": ("номер сч",), "opened": ("дата откр",), "closed": ("дата закр",), "bank": ("банк",)}


def guess_fill_columns(cols: list[dict[str, Any]]) -> dict[str, int | None]:
    out: dict[str, int | None] = {}
    for key, words in FILL_COLUMNS.items():
        out[key] = next((c["index"] for c in cols if any(w in c["title"].lower() for w in words)), None)
    return out


def parse_groups(text: str) -> list[str]:
    """«20212, 20216; 202» → ['20212', '20216', '202'] (группа или её начало). Пусто — любые счета клиента (20…)."""
    groups = [g for g in re.split(r"[\s,;]+", text.strip()) if g]
    bad = [g for g in groups if not g.isdigit() or len(g) > 5]
    if bad:
        raise ValueError("Балансовые группы — цифры (до 5), через запятую: " + ", ".join(bad))
    return groups or ["20"]


def fits(account: dict[str, Any], start: Any, end: Any, groups: list[str]) -> bool:
    """Счёт подходит: его группа из списка ∧ открыт ≤ «по» ∧ (не закрыт ∨ закрыт ≥ «с»)."""
    return (any(account["group"].startswith(g) for g in groups) and account["opened"] is not None
            and account["opened"] <= end and (account["closed"] is None or account["closed"] >= start))


def merge_accounts(accounts: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Один номер в нескольких валютах — один счёт: открыт — самой ранней датой, закрыт — поздней (открыт хоть в одной —
    не закрыт) (моё)."""
    out: dict[str, dict[str, Any]] = {}
    for a in accounts:
        m = out.setdefault(a["account"], {"account": a["account"], "opened": a["opened"], "closed": a["closed"]})
        m["opened"] = min(m["opened"], a["opened"])
        m["closed"] = None if m["closed"] is None or a["closed"] is None else max(m["closed"], a["closed"])
    return sorted(out.values(), key=lambda a: (a["opened"], a["account"]))


def fill_copy(source: Path, target: Path, sheet: str, rows: list[list[Any]], col: int, answers: dict[str, Any],
              cols: dict[str, int | None], bank: str) -> dict[str, int]:
    """Копия книги (все листы как были; уже есть копия — дописываем в неё, чтобы ЮР и ИП были в одном файле). На листе
    в строках с ИНН вписываем только в выбранные столбцы: да/нет, номер, даты, банк. Строк и столбцов не добавляем."""
    wb = openpyxl.load_workbook(target if target.is_file() else source)
    ws = wb[sheet]
    first = 1 if has_header(rows, col) else 0
    yes = no = 0
    for i in range(first, len(rows)):
        inn = norm_inn(rows[i][col] if col < len(rows[i]) else None)
        if not inn or answers.get(inn) is None:  # не ИНН / АБС не ответила — строку не трогаем
            continue
        accs = answers[inn]
        values = {"yes": "да" if accs else "нет", "bank": bank or None,
                  "account": "; ".join(a["account"] for a in accs) or None}
        for key in ("opened", "closed"):
            dates = [a[key] for a in accs]
            if len(dates) == 1:
                values[key] = dates[0]
            else:
                values[key] = "; ".join(d.strftime("%d.%m.%Y") if d else "—" for d in dates) or None
        yes, no = yes + bool(accs), no + (not accs)
        for key, c in cols.items():
            if c is None or (key == "bank" and not bank):
                continue
            cell = ws.cell(row=i + 1, column=c + 1)
            cell.value = values[key]
            if hasattr(values[key], "year"):
                cell.number_format = "DD.MM.YYYY"
            elif key == "account":
                cell.number_format = "@"
    tmp = target.with_name(target.name + ".tmp")
    wb.save(tmp)
    try:
        tmp.replace(target)
    except PermissionError as exc:
        tmp.unlink(missing_ok=True)
        raise PermissionError(f"Файл «{target.name}» открыт в Excel — закройте его и заполните ещё раз") from exc
    return {"yes": yes, "no": no}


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
