"""Сверка отчёта казначейства (книга «…akp….xlsx» в R:\\ALL, лист «ДД.ММ.ГГА») с АБС — просьба ПК OU-RBO 13.10.2026.

1. Корсчета (активы, строки банков сверху листа): USD/EUR/RUB в столбцах D/E/F, KZT — G; юань Сбербанка — отдельная строка
   «…юань», сумма в столбце D. Сомы (C) не смотрим. В АБС — остатки счетов групп 10102, 10103 на конец дня
   («Сводная выписка по балансовым группам», все валюты, и без движения).
2. Обязательства: строка «Итого» после «Обязательства» — USD/EUR/RUB/KZT (без сома). В АБС — «Общий отчет по депозитам»
   (ЗАО АКБ Толубай, все валюты, на дату), сумма «Основной счет. Остаток ном.» по пяти продуктам «Расчетный счет для …».
"""
from __future__ import annotations

import re
from datetime import date, datetime
from pathlib import Path
from typing import Any

import openpyxl
import xlrd

SHEET = re.compile(r"^(\d{2})\.(\d{2})\.(\d{2})А$")  # кириллическая «А» — главный лист дня
COLS = {"USD": 4, "EUR": 5, "RUB": 6, "KZT": 7}  # D E F G
BANKS = (("сбербанк", "Сбербанк"), ("уралсиб", "Банк Уралсиб"), ("платежн", "РНКО Платежный Центр"),
         ("капитал", "Капитал Банк"), ("aktif", "Aktif Yatirim Bankasi"))
PRODUCTS = ("Расчетный счет для индивидуальных предпринимателей", "Расчетный счет для коммерческих организаций",
            "Расчетный счет для некоммерческих организаций", "Расчетный счет для физических лиц", "Расчетный счет для ФКУ")
CURRENCY = {417: "KGS", 840: "USD", 978: "EUR", 643: "RUB", 398: "KZT", 156: "CNY"}
REPORT_COLUMNS = ("Валюта депозита", "Клиент", "Основной счет. Баланс. группа", "Основной счет. Название",
                  "Основной счет. Номер", "Основной счет. Остаток ном.", "Продукт", "Тип счета", "Филиал")


def find_book(folder: Path) -> Path | None:
    """Самая свежая книга казначейства «*akp*.xls*» в R:\\ALL (и на уровень ниже)."""
    found = [p for pattern in ("*akp*.xls*", "*/*akp*.xls*") for p in folder.glob(pattern) if not p.name.startswith("~$")]
    return max(found, key=lambda p: p.stat().st_mtime) if found else None


def sheet_days(book: Path) -> list[date]:
    wb = openpyxl.load_workbook(book, read_only=True)
    names = wb.sheetnames
    wb.close()  # read_only держит файл открытым — иначе книга казначейства останется занятой
    return sorted(date(2000 + int(m.group(3)), int(m.group(2)), int(m.group(1))) for m in map(SHEET.match, names) if m)


def _num(v: Any) -> float:
    if v in (None, ""):
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    return float(str(v).replace("\xa0", "").replace(" ", "").replace(",", "."))


def read_treasury(book: Path, day: date) -> dict[str, Any]:
    """Корсчета {(банк, валюта): сумма} и «Итого обязательств» {валюта: сумма} с листа дня."""
    wb = openpyxl.load_workbook(book, data_only=True, read_only=True)
    name = f"{day:%d.%m.%y}А"
    if name not in wb.sheetnames:
        raise ValueError(f"В книге {book.name} нет листа {name}")
    rows = [list(r) for r in wb[name].iter_rows(min_row=1, max_row=200, max_col=16, values_only=True)]
    wb.close()
    label = lambda r: str(r[1] or "").strip() if len(r) > 1 else ""  # noqa: E731
    corr: dict[tuple[str, str], float] = {}
    liabilities: dict[str, float] = {}
    pnl: dict[str, float] = {}  # «Операционные доходы/расходы» за день (сом): подпись в M, сумма в P
    for r in rows[:40]:
        low = " ".join(str(r[12] or "").lower().split()) if len(r) > 12 else ""
        if low in ("операционные доходы", "операционные расходы") and isinstance(r[15], (int, float)):
            pnl["income" if "доход" in low else "expense"] = float(r[15])
    in_liab = False
    for r in rows:
        text = label(r)
        low = text.lower()
        if low.startswith("обязательства"):
            in_liab = True
            continue
        if not in_liab and low.startswith("корр") or not in_liab and low.startswith("к/с"):
            bank = next((b for key, b in BANKS if key in low), None)
            if bank is None:
                continue
            if "юань" in low:
                corr[(bank, "CNY")] = _num(r[3])
                continue
            for cur, col in COLS.items():
                if r[col - 1] not in (None, ""):
                    corr[(bank, cur)] = _num(r[col - 1])
        elif in_liab and low == "итого":
            for cur, col in COLS.items():
                if r[col - 1] not in (None, ""):
                    liabilities[cur] = _num(r[col - 1])
            break
    if not corr:
        raise ValueError(f"На листе {name} не нашёл строк корсчетов")
    if not liabilities:
        raise ValueError(f"На листе {name} не нашёл строку «Итого» обязательств")
    return {"corr": corr, "liabilities": liabilities, "pnl": pnl}


INCOME_ACCOUNTS = ("1166060100016193", "1166060100016294", "1166060200000258", "1166060200006019", "1166060200006120", "1166010300000167")
EXPENSE_ACCOUNTS = ("1168010300000168", "1168010400000195", "1168010300000673")


OBNAL_ACCOUNT = "1166060200000258"  # комиссия за обналичивание: только валютная (все валюты, кроме сома)
# 14.10.2026 брали только корреспондент 1161151900000534 (рубли); заказчик 28.10.2026: «все кроме сома, по балансовым
# группам» — комиссия в валюте идёт через позицию 11519 (рубли …0534, доллары …0231 и т.д.), в сомах — прямо с р/с клиента
OBNAL_CORR_GROUP = "11519"


def statement_turnover(statement_xls: Path, account: str = "") -> float:
    """Обороты за период из выписки по счёту. Для OBNAL_ACCOUNT берём только проводки, где корреспондент — счёт
    бал. группы OBNAL_CORR_GROUP (в нац. валюте: кредит минус дебет), у остальных счетов — «Итого оборотов за период»."""
    sheet = xlrd.open_workbook(str(statement_xls)).sheet_by_index(0)
    if account == OBNAL_ACCOUNT:
        corr = deb = cred = None
        total = 0.0
        for i in range(sheet.nrows):
            row = [str(sheet.cell_value(i, j)).strip() for j in range(sheet.ncols)]
            if "Корреспондент" in row:
                corr = row.index("Корреспондент")
                nat = [j for j, x in enumerate(row) if x == "В нац. валюте"]
                deb, cred = nat[0], nat[1]
            elif corr is not None and re.fullmatch(r"\d{3}" + OBNAL_CORR_GROUP + r"\d{8}", row[corr]):  # счёт: 116 + группа + 8 цифр
                total += _num(row[cred]) - _num(row[deb])
        return total
    total = 0.0
    for i in range(sheet.nrows):
        if str(sheet.cell_value(i, 0)).strip() == "Итого оборотов за период":
            total += next((_num(sheet.cell_value(i, j)) for j in range(1, sheet.ncols) if str(sheet.cell_value(i, j)).strip()), 0.0)
    return total

def abs_corr_balances(statement_xls: Path) -> dict[tuple[str, str], float]:
    """Остатки на конец дня по счетам 10102, 10103 из «Сводной выписки по балансовым группам» (все счета)."""
    sheet = xlrd.open_workbook(str(statement_xls)).sheet_by_index(0)
    result: dict[tuple[str, str], float] = {}
    key = None
    for i in range(sheet.nrows):
        first = str(sheet.cell_value(i, 0)).strip()
        if first == "Счет":
            m = re.match(r"\s*\d{16},\s*\d{5},\s*([A-Z]{3})", str(sheet.cell_value(i, 2)))
            name = str(sheet.cell_value(i + 1, 2)).lower() if i + 1 < sheet.nrows else ""
            bank = next((b for k, b in BANKS if k in name), name)
            key = (bank, m.group(1)) if m else None
        elif key and first in ("Остаток по активу", "Исходящий остаток по активу"):
            result[key] = result.get(key, 0.0) + _num(sheet.cell_value(i, 4))
        elif key and first in ("Остаток по пассиву", "Исходящий остаток по пассиву"):
            result[key] = result.get(key, 0.0) - _num(sheet.cell_value(i, 6))
    return result


def abs_liabilities(report_xlsx: Path) -> tuple[dict[str, float], dict[str, dict[str, float]], dict[str, float]]:
    """«Общий отчет по депозитам»: сумма «Остаток ном.» по 5 продуктам — по валютам, по клиентам (для расшифровки)
    и отдельно счета филиалов (Толубай-Запад, БФ). Невостребованные счета самого банка — клиент «Прочие обязательства»
    (у казначейства они в строке «Прочие обязательства»)."""
    wb = openpyxl.load_workbook(report_xlsx, read_only=True)
    rows = list(wb.worksheets[0].iter_rows(values_only=True))
    wb.close()
    head = next(i for i, r in enumerate(rows) if r and "Продукт" in [str(x or "").strip() for x in r])
    ci = {str(x or "").strip(): j for j, x in enumerate(rows[head])}
    totals: dict[str, float] = {}
    clients: dict[str, dict[str, float]] = {}
    branches: dict[str, float] = {}
    for r in rows[head + 1:]:
        if not r or str(r[ci["Продукт"]] or "").strip() not in PRODUCTS:
            continue
        try:
            cur = CURRENCY.get(int(r[ci["Валюта депозита"]]), str(r[ci["Валюта депозита"]]))
        except (TypeError, ValueError):
            cur = str(r[ci["Валюта депозита"]])
        value = _num(r[ci["Основной счет. Остаток ном."]])  # в отчёте числа текстом с точкой — как замена точки на запятую
        name = str(r[ci["Клиент"]] or "").strip()
        branch = str(r[ci["Филиал"]] or "").strip() if "Филиал" in ci else ""
        if branch and name_key(branch) != name_key("ЗАО АКБ Толубай"):  # решение заказчика 14.10.2026: берём только ЗАО АКБ Толубай
            branches[cur] = branches.get(cur, 0.0) + value
            continue
        totals[cur] = totals.get(cur, 0.0) + value
        if name_key(name) == name_key("ЗАО АКБ Толубай") and "невостр" in str(r[ci["Основной счет. Название"]] or "").lower():
            name = "Прочие обязательства"
        clients.setdefault(cur, {})[name] = clients.setdefault(cur, {}).get(name, 0.0) + value
    return totals, clients, branches


def name_key(text: str) -> str:
    low = text.lower().replace("ё", "е")
    low = re.sub(r"\b(осоо|ип|оф|оо|зао|оао|пп|чп)\b", "", low)
    low = re.sub(r"\(безнал\)", "", low)
    return re.sub(r"[^0-9a-zа-я]", "", low)


def treasury_clients(book: Path, day: date) -> dict[str, dict[str, float]]:
    """Клиенты из обязательств листа: {валюта: {имя: сумма}} — для расшифровки расхождений."""
    wb = openpyxl.load_workbook(book, data_only=True, read_only=True)
    rows = [list(r) for r in wb[f"{day:%d.%m.%y}А"].iter_rows(min_row=1, max_row=200, max_col=8, values_only=True)]
    wb.close()
    out: dict[str, dict[str, float]] = {}
    started = False
    for r in rows:
        text = str(r[1] or "").strip() if len(r) > 1 else ""
        if text.lower().startswith("обязательства"):
            started = True
            continue
        if not started:
            continue
        if text.lower() == "итого":
            break
        for cur, col in COLS.items():
            v = r[col - 1]
            if isinstance(v, (int, float)) and abs(v) > 0.004:
                out.setdefault(cur, {})[text] = float(v)
    return out


def differences(abs_clients: dict[str, float], tre_clients: dict[str, float], limit: int = 15) -> list[dict[str, Any]]:
    """Кто даёт расхождение по валюте: клиенты, у которых суммы в АБС и у казначейства разные (крупные — первыми)."""
    a: dict[str, tuple[str, float]] = {}
    for n, v in abs_clients.items():
        k = name_key(n)
        a[k] = (n, a.get(k, (n, 0.0))[1] + v)
    t = {name_key(n): (n, v) for n, v in tre_clients.items()}
    rows = []
    for k in set(a) | set(t):
        av, tv = a.get(k, ("", 0.0))[1], t.get(k, ("", 0.0))[1]
        if abs(av - tv) >= 0.01:
            rows.append({"name": (t.get(k) or a.get(k))[0], "abs": round(av, 2), "treasury": round(tv, 2), "diff": round(av - tv, 2)})
    rows.sort(key=lambda x: -abs(x["diff"]))
    return rows[:limit]


def parse_day(text: str) -> date:
    return datetime.strptime(text.strip(), "%d.%m.%Y").date()
