"""«Прогноз депозитов»: остатки срочных депозитов по месяцу окончания на 3 года вперёд (перенос «формула прогноз.xlsm»).

Макрос заказчика: меняешь дату в D3 → формулы N:S собирают тексты функций АБС
(«ОстатокПассив (группы; валюта; ДатаОтчета +от< ДатаОкончания <= ДатаОтчета +до)») по месяцам, тексты значениями
ложатся в B7:G43, столбцы K:Z удаляются, лист «ДД.ММ.ГГГГ» сохраняется отдельным xlsx — это шаблон для отчёта АБС «по
шаблону». Здесь то же без Excel: образец `prognoz-templates\\прогноз.xlsx` (сохранён самим Excel из книги заказчика) правится
точечно в XML — пересохранённый Python-ом шаблон АБС не принимает (см. docs/nbkr.md, форма №1).

Строки 7–42 — месяцы (7 — остаток текущего месяца: от даты до конца месяца), 43 — «свыше 3-х лет» (до J43 = 2232 дня,
как в книге заказчика), 44 — итого, 45 — весь остаток групп, 46 — разница (должна быть 0).
"""
from __future__ import annotations

import calendar
import re
import zipfile
from dataclasses import dataclass
from datetime import date
from pathlib import Path
from typing import Any
from xml.sax.saxutils import escape

FIRST, LAST = 7, 43  # строки периодов; 43 — «свыше 3-х лет»
GROUPS = "20203,20204,20301,20302,20303,20512"
OTHER = "Валюта <> 840,643,978,398,156"  # сом и прочие — «НацОстатокПассив» (в сомах)
# столбец: (функция, валюта, пробел перед «+до» в строке 7, в строках 8–43) — как в формулах N:S книги заказчика
COLUMNS = {
    "B": ("НацОстатокПассив", OTHER, " ", ""),
    "C": ("ОстатокПассив", "643", " ", " "),
    "D": ("ОстатокПассив", "840", "", ""),
    "E": ("ОстатокПассив", "978", " ", " "),
    "F": ("ОстатокПассив", "398", "", " "),
    "G": ("ОстатокПассив", "156", "", " "),
}
CURRENCIES = {"B": "KGS", "C": "RUB", "D": "USD", "E": "EUR", "F": "KZT", "G": "CNY"}
EXCEL_EPOCH = date(1899, 12, 30)


def serial(d: date) -> int:
    return (d - EXCEL_EPOCH).days


def _next_month(d: date) -> date:
    return date(d.year + d.month // 12, d.month % 12 + 1, 1)


def periods(day: date, last_days: int) -> list[tuple[int, date | None, int, int]]:
    """[(строка, первый день месяца или None, дней в периоде, J — дней от даты отчёта до конца периода)].

    Как столбцы A, I, J книги: J7 = конец месяца − дата; дальше J += дней в месяце; J43 — из образца (2232)."""
    out = []
    j = calendar.monthrange(day.year, day.month)[1] - day.day
    out.append((FIRST, day, j, j))
    month = day
    for row in range(FIRST + 1, LAST):
        month = _next_month(month)
        days = calendar.monthrange(month.year, month.month)[1]
        j += days
        out.append((row, month, days, j))
    out.append((LAST, None, 0, last_days))
    return out


def formula_text(col: str, low: int | None, high: int) -> str:
    """Текст функции АБС для ячейки — ровно как собирали формулы N:S книги заказчика."""
    func, cur, first_sp, rest_sp = COLUMNS[col]
    head = f"{func} ({GROUPS}; {cur}; ДатаОтчета "
    if low is None:  # строка 7: от даты отчёта до конца месяца
        return f"{head}< ДатаОкончания <= ДатаОтчета{first_sp}+{high})"
    return f"{head}+{low}< ДатаОкончания <= ДатаОтчета{rest_sp}+{high})"


# ---------- точечная правка xlsx ----------

def _cells(sheet: str) -> dict[str, re.Match]:
    return {m.group(1): m for m in re.finditer(r'<c r="([A-Z]+\d+)"([^>]*?)(?:/>|>(.*?)</c>)', sheet, re.S)}


def make_template(base: Path, day: date, out: Path) -> Path:
    """Шаблон для АБС за дату: из образца, сохранённого Excel, меняются только D3, A, I, J, B7:G43 и имя листа."""
    with zipfile.ZipFile(base) as src:
        parts = {i.filename: src.read(i) for i in src.infolist()}
        infos = src.infolist()
    sheet_name = next(n for n in parts if re.fullmatch(r"xl/worksheets/sheet\d+\.xml", n))
    sheet = parts[sheet_name].decode("utf-8")
    sst = parts["xl/sharedStrings.xml"].decode("utf-8")
    strings = re.findall(r"<si>.*?</si>", sst, re.S)
    cells = _cells(sheet)
    last_days = int(float(re.search(r"<v>([^<]*)</v>", cells[f"J{LAST}"].group(0)).group(1)))
    added: list[str] = []
    numbers: dict[str, float] = {"D3": serial(day)}
    texts: dict[str, str] = {}
    prev_j = None
    for row, month, days, j in periods(day, last_days):
        if month is not None:
            numbers[f"A{row}"] = serial(month)
            numbers[f"I{row}"] = days
            numbers[f"J{row}"] = j
        for col in COLUMNS:
            texts[f"{col}{row}"] = formula_text(col, prev_j, j)
        prev_j = j

    def repl(m: re.Match) -> str:
        ref, attrs = m.group(1), m.group(2)
        style = re.search(r'\ss="\d+"', attrs)
        s = style.group(0) if style else ""
        if ref in numbers:
            v = numbers[ref]
            return f'<c r="{ref}"{s}><v>{int(v) if float(v).is_integer() else v}</v></c>'
        if ref in texts:
            added.append(f"<si><t>{escape(texts[ref])}</t></si>")
            return f'<c r="{ref}"{s} t="s"><v>{len(strings) + len(added) - 1}</v></c>'
        return m.group(0)

    sheet = re.sub(r'<c r="([A-Z]+\d+)"([^>]*?)(?:/>|>(.*?)</c>)', repl, sheet, flags=re.S)
    missing = [r for r in [*numbers, *texts] if r not in cells]
    if missing:
        raise ValueError("В образце прогноза нет ячеек: " + ", ".join(missing[:5]))
    total = len(strings) + len(added)
    sst = sst.replace("</sst>", "".join(added) + "</sst>")
    sst = re.sub(r'uniqueCount="\d+"', f'uniqueCount="{total}"', sst, count=1)
    parts["xl/sharedStrings.xml"] = sst.encode("utf-8")
    parts[sheet_name] = sheet.encode("utf-8")
    # имя листа = дата (как Me.Name в макросе) — в workbook.xml, области печати и docProps/app.xml
    title = day.strftime("%d.%m.%Y")
    wb = parts["xl/workbook.xml"].decode("utf-8")
    old = re.search(r'<sheet name="([^"]*)"', wb).group(1)
    parts["xl/workbook.xml"] = wb.replace(f'<sheet name="{old}"', f'<sheet name="{title}"', 1).replace(
        f"'{old}'!", f"'{title}'!").encode("utf-8")
    if "docProps/app.xml" in parts:
        parts["docProps/app.xml"] = parts["docProps/app.xml"].replace(
            f"<vt:lpstr>{old}</vt:lpstr>".encode(), f"<vt:lpstr>{title}</vt:lpstr>".encode())
    out.parent.mkdir(parents=True, exist_ok=True)
    tmp = out.with_name(out.name + ".tmp")
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as dst:
        for info in infos:
            dst.writestr(info, parts[info.filename])
    tmp.replace(out)
    return out


# ---------- проверка результата АБС ----------

@dataclass
class Check:
    cur: str
    by_months: float
    total: float

    @property
    def diff(self) -> float:
        return round(self.by_months - self.total, 2)


def _num(v: Any) -> float | None:
    if isinstance(v, (int, float)):
        return float(v)
    text = str(v or "").replace("\xa0", "").replace(" ", "").replace(",", ".")
    try:
        return float(text) if text else 0.0
    except ValueError:
        return None


def check_result(path: Path) -> tuple[list[Check], list[str]]:
    """Сумма периодов (7–43) против всего остатка групп (45) по каждой валюте; ячейки, где АБС не дала число."""
    import openpyxl

    ws = openpyxl.load_workbook(path, data_only=True).worksheets[0]
    checks, bad = [], []
    for col, cur in CURRENCIES.items():
        values = []
        for row in [*range(FIRST, LAST + 1), LAST + 2]:
            n = _num(ws[f"{col}{row}"].value)
            if n is None:
                bad.append(f"{col}{row}")
                n = 0.0
            values.append(n)
        checks.append(Check(cur, round(sum(values[:-1]), 2), round(values[-1], 2)))
    return checks, bad
