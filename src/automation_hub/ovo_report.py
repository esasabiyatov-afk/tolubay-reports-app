"""Отчёт ОВО (депозиты ГО за день) — перенос старого приложения «АРМ Сборщик ОВО» (Python + макросы Диспетчер_ОВО.xlsm).

Книга месяца ОВО_ММ_ГГГГ.xlsx: на каждый день лист «ДД.ММ.ГГГГ» — копия листа «шаблон». Итоги «с начала месяца» и
«Остаток депозитов» формулами берут именованные ячейки листа прошлого дня ('<прошлый лист>'!Остаток_депозитов_B23).
Входы (папка выписок, обычно «Загрузки»):
  • «Сводная выписка по балансовым группам*» (G3 = дата) — приход/выдача по депозитам физлиц и ФКУ, сейфы, комиссия
    за ячейки (макрос ИзвлечьДанныеИзВыписки);
  • «*Оборотно-сальдовая ведомость по балансовым группам*» (A3 = период) — дебет «физ» по валютам → строка
    «АВТОМАТИЧ.ПЕРЕЧ.%%%» (ЗаполнениеВыдПроцентовЫ);
  • «*Роб Старк*» (D3 = дата; без «РОБ СТАРК 1/3») — «до востребования робстарк» и регулятивные сроки (Сверка).
Excel не нужен: лист строится openpyxl, значения формул считает свой маленький вычислитель (для сверки и печати).

Отличия от макросов (решения заказчика 08.11.2026): «Роб Старк» за любую дату (было — только скачанный сегодня);
ОСВ проверяется по дате; в первый день месяца обнуляется и «Сальдо с нач.мес.» 3 месяцев (в макросе вместо строки 36
стояла 16); суммы с неразрывным пробелом читаются целиком; в шапке дата отчёта вместо =СЕГОДНЯ().
"""
from __future__ import annotations

import os
import re
import shutil
from copy import copy
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any, Callable

import openpyxl
from openpyxl.utils import column_index_from_string
from openpyxl.worksheet.formula import ArrayFormula
from openpyxl.workbook.defined_name import DefinedName

TEMPLATE_SHEET = "шаблон"
STATEMENT_PREFIX = "сводная выписка по балансовым группам"
ROBSTARK_KEY = "роб старк"
ROBSTARK_SKIP = ("роб старк 1", "роб старк 3", "робстарк 3")

CURRENCIES = ("KGS", "USD", "EUR", "RUB", "KZT", "CNY")
# столбцы листа ОВО: (ФИО, сумма) по валютам
CUR_COLS = {"KGS": ("A", "B"), "USD": ("C", "D"), "EUR": ("E", "F"), "RUB": ("G", "H"), "KZT": ("I", "J"), "CNY": ("K", "L")}
SUM_COLS = ("B", "D", "F", "H", "J", "L")

# блок → строки данных в шаблоне (ИзвлечьДанныеИзВыписки, blockConfig): «_P» — принято, «_V» — выдано
BLOCKS = (
    ("1_P", 12, 14), ("1_V", 17, 19), ("3_P", 26, 28), ("3_V", 31, 33), ("6_P", 40, 42), ("6_V", 45, 47),
    ("9_P", 54, 56), ("9_V", 59, 61), ("12_P", 68, 70), ("12_V", 73, 75), ("15_P", 82, 84), ("15_V", 87, 89),
    ("18_P", 96, 98), ("18_V", 101, 103), ("24_P", 110, 112), ("24_V", 115, 117), ("48_P", 124, 126),
    ("48_V", 129, 131), ("60_P", 138, 140), ("60_V", 143, 145), ("72_P", 152, 154), ("72_V", 157, 159),
    ("166_P", 166, 168), ("166_V", 171, 173), ("179_P", 179, 180), ("179_V", 183, 184),
)
MONTH_STEPS = (1, 3, 6, 9, 12, 15, 18, 24, 48, 60, 72)
DEMAND, DEMAND_FKU = 166, 179     # до востребования физлиц / юрлиц (ФКУ)
INTEREST_ROW = 198                # «АВТОМАТИЧ.ПЕРЕЧ.%%%»
SAFE_NAME = "Депозиты Банковских сейфов"
# строки «с начала месяца», которые в первый день месяца теряют ссылку на прошлый месяц (CleanFormulasAndAt; 36 вместо 16)
MONTH_RESET_ROWS = (22, 36, 50, 64, 78, 92, 106, 120, 134, 148, 162, 176, 187, 191, 193, 204, 216)
ANCHOR = "до востребования робстарк"
TRASH = ("до востребования", "срочный", "без процентов", "с процентами", "физическое лицо", "юр. лицо",
         "юридическое лицо", "накопительный депозит", "депозит", "Злата", "Злато", "VIP", "VIP-капитализация",
         "Капитализация", "Живите богато", "KGS", "USD", "EUR", "RUB", "KZT", "CNY", "417", "840", "978")
INTEREST_PREFIX = "2102"   # группы начисленных процентов 21023…21027 (вкл. ФКУ): выплата = проводка с таким корреспондентом
RATES_LABEL = "курсы"      # строка «Роб Старк»: A = «Курсы», B..F = USD, EUR, RUB, KZT, CNY → B2:B6 листа ОВО
RATE_ORDER = ("USD", "EUR", "RUB", "KZT", "CNY")
# «Роб Старк»: столбец исходника для валюты листа ОВО (B сом, C рубль, D доллар, E евро, F тенге, G юань)
RS_COLS = {"B": "B", "D": "D", "F": "E", "H": "C", "J": "F", "L": "G"}

Log = Callable[[str], None]


def sheet_title(day: date) -> str:
    return day.strftime("%d.%m.%Y")


def book_name(day: date) -> str:
    return f"ОВО_{day:%m_%Y}.xlsx"


# ---------------------------------------------------------------- чтение входных файлов (.xls — xlrd, .xlsx — openpyxl)
class Grid:
    """Первый лист книги как таблица: get(строка, столбец) с 1, значения как в Excel (число/текст/дата/None)."""

    def __init__(self, path: Path):
        self.path = path
        if path.suffix.lower() == ".xls":
            import xlrd
            book = xlrd.open_workbook(str(path))
            sh = book.sheet_by_index(0)
            rows = []
            for r in range(sh.nrows):
                row = []
                for c in range(sh.ncols):
                    cell = sh.cell(r, c)
                    if cell.ctype == xlrd.XL_CELL_DATE:
                        row.append(xlrd.xldate.xldate_as_datetime(cell.value, book.datemode))
                    elif cell.ctype in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK):
                        row.append(None)
                    else:
                        row.append(cell.value)
                rows.append(row)
        else:
            wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
            rows = [list(r) for r in wb.worksheets[0].iter_rows(values_only=True)]
            wb.close()
        while rows and all(v in (None, "") for v in rows[-1]):
            rows.pop()
        self.rows = rows

    @property
    def last_row(self) -> int:
        return len(self.rows)

    def get(self, r: int, c: int | str) -> Any:
        ci = column_index_from_string(c) if isinstance(c, str) else c
        if 1 <= r <= len(self.rows) and 1 <= ci <= len(self.rows[r - 1]):
            return self.rows[r - 1][ci - 1]
        return None

    def text(self, r: int, c: int | str) -> str:
        return vb_str(self.get(r, c)).strip()


def vb_str(v: Any) -> str:
    """Как CStr в VBA: 417.0 → «417», None → «»."""
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    if isinstance(v, datetime):
        return v.strftime("%d.%m.%Y")
    return str(v)


def num(v: Any) -> float:
    """Сумма из ячейки выписки: число как есть; текст «1 234,56» (в т.ч. с неразрывным пробелом) → 1234.56; иначе 0."""
    if isinstance(v, bool):
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v or "").replace("\xa0", "").replace(" ", "").replace(",", ".")
    m = re.match(r"[-+]?\d*\.?\d+(?:[eE][-+]?\d+)?", s)
    return float(m.group(0)) if m else 0.0


def cell_date(v: Any) -> date | None:
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    if isinstance(v, (int, float)) and v > 40000:
        return date(1899, 12, 30) + timedelta(days=int(v))
    m = re.search(r"(\d{1,2})\.(\d{1,2})\.(\d{4})", str(v or ""))
    if m:
        try:
            return date(int(m.group(3)), int(m.group(2)), int(m.group(1)))
        except ValueError:
            return None
    return None


def _excel_files(folder: Path, test: Callable[[str], bool]) -> list[Path]:
    files = [p for p in folder.iterdir() if p.is_file() and not p.name.startswith("~$")
             and p.suffix.lower() in (".xls", ".xlsx", ".xlsm") and test(p.name.lower())]
    return sorted(files, key=lambda p: p.stat().st_mtime, reverse=True)


def find_statement(folder: Path, day: date) -> Path:
    for p in _excel_files(folder, lambda n: n.startswith(STATEMENT_PREFIX)):
        if cell_date(Grid(p).get(3, 7)) == day:
            return p
    raise ValueError(f"В папке {folder} нет «Сводной выписки по балансовым группам» за {day:%d.%m.%Y} (дата в ячейке G3)")


def find_robstark(folder: Path, day: date) -> Path | None:
    test = lambda n: ROBSTARK_KEY in n and not any(s in n for s in ROBSTARK_SKIP)
    for p in _excel_files(folder, test):
        if cell_date(Grid(p).get(3, 4)) == day:
            return p
    return None


# ---------------------------------------------------------------- разбор сводной выписки (ИзвлечьДанныеИзВыписки)
@dataclass
class Movement:
    name: str
    amount: float
    currency: str
    block: str          # «12_P» и т.п.
    account: str = ""   # «1162020100139430, 20201, KGS (417)» — чтобы человек нашёл в АБС


@dataclass
class Other:
    """Счёт с оборотом, который не попал в отчёт: в наименовании нет «до востребования»/«срочный»/«сейф»."""
    account: str
    title: str
    currency: str
    debit: float
    credit: float


@dataclass
class Scan:
    moves: list[Movement]
    safe_income: float
    other: list[Other]
    interest: dict[str, float] = field(default_factory=dict)


@dataclass
class DayData:
    movements: list[Movement] = field(default_factory=list)
    safe_income: float = 0.0
    interest: dict[str, float] = field(default_factory=dict)      # строка «АВТОМАТИЧ.ПЕРЕЧ.%%%» по валютам
    robstark: Grid | None = None
    files: dict[str, Path] = field(default_factory=dict)
    other: list[Other] = field(default_factory=list)


def _replace_ci(text: str, what: str) -> str:
    return re.sub(re.escape(what), "", text, flags=re.IGNORECASE)


def clean_name(title: str) -> str:
    name = title
    for item in TRASH:
        name = _replace_ci(name, item)
    for m in range(201):
        for word in ("месяцев", "месяца", "месяц", "мес"):
            name = _replace_ci(name, f"{m} {word}")
    for ch in ",.-_":
        name = name.replace(ch, " ")
    name = re.sub(" +", " ", name).strip(" ")
    while name and (name[-1].isdigit() or name[-1] == " "):
        name = name[:-1]
    return re.sub(" +", " ", name).strip(" ")


def deposit_months(title: str) -> int:
    pos = title.lower().find("мес")
    digits = ""
    if pos > 0:
        for ch in reversed(title[:pos]):
            if ch.isdigit():
                digits = ch + digits
            elif ch != " " and digits:
                break
    months = int(digits) if digits else 0
    if months == 0:
        return DEMAND
    for step in MONTH_STEPS:
        if months <= step:
            return step
    return DEMAND


def title_currency(title: str) -> str:
    low, cur = title.lower(), ""
    for code, digits in (("KGS", "417"), ("USD", "840"), ("EUR", "978"), ("RUB", "643"), ("KZT", "398"), ("CNY", "156")):
        if code.lower() in low or digits in low:
            cur = code
    return cur


def account_currency(account: str) -> str:
    """«1162020100139430, 20201, KGS (417)» → KGS (по буквенному коду: цифры кода бывают и в номере счёта)."""
    m = re.search(r"\b(KGS|USD|EUR|RUB|KZT|CNY)\b", account.upper())
    return m.group(1) if m else ""


def _turnover(g: Grid, i: int) -> tuple[float, float, int]:
    """Строка «Итого оборотов за период» ниже заголовка (не дальше 100 строк): (дебет E, кредит G, следующая строка)."""
    j = i + 1
    while j <= g.last_row and j <= i + 100:
        a = g.text(j, 1)
        if "итого оборотов за период" in a.lower():
            return num(g.get(j, 5)), num(g.get(j, 7)), j
        if a in ("Счет", "Наименование"):
            return 0.0, 0.0, j
        j += 1
    return 0.0, 0.0, j


def parse_statement(path: Path) -> tuple[list[Movement], float]:
    scan = scan_statement(path)
    return scan.moves, scan.safe_income


def scan_statement(path: Path) -> Scan:
    g = Grid(path)
    moves: list[Movement] = []
    other: list[Other] = []

    safe_income = safe_debit = safe_credit = 0.0
    account = ""
    i = 1
    while i <= g.last_row:
        title = g.text(i, 3)
        low = title.lower()
        if g.text(i, 1) == "Счет":
            account = title
        if "комиссия за ячейки" in low:
            _, credit, j = _turnover(g, i)
            if j <= g.last_row and "итого оборотов" in g.text(j, 1).lower():
                safe_income = credit
            i = j
            continue
        if "банковский сейф" in low:
            debit, credit, j = _turnover(g, i)
            safe_debit += debit
            safe_credit += credit
            i = j
            continue
        demand = "до востребования" in low
        fku = demand and "фку" in low
        urgent = not demand and "срочный" in low
        if demand or urgent:
            name = clean_name(title)
            months = deposit_months(title) if urgent else DEMAND
            cur = title_currency(title)
            debit, credit, j = _turnover(g, i)
            if cur and name:
                base = DEMAND_FKU if fku else DEMAND if demand else months
                if credit != 0:
                    moves.append(Movement(name, credit, cur, f"{base}_P", account))
                if debit != 0:
                    moves.append(Movement(name, debit, cur, f"{base}_V", account))
            elif debit or credit:
                other.append(Other(account, title, cur, debit, credit))
            i = j
            continue
        if g.text(i, 1) == "Наименование" and title:
            debit, credit, _ = _turnover(g, i)          # только заметить; разбор идёт дальше как в макросе
            if debit or credit:
                other.append(Other(account, title, title_currency(title) or account_currency(account), debit, credit))
        i += 1
    if safe_credit != 0:
        moves.append(Movement(SAFE_NAME, safe_credit, "KGS", f"{DEMAND}_P"))
    if safe_debit != 0:
        moves.append(Movement(SAFE_NAME, safe_debit, "KGS", f"{DEMAND}_V"))
    # «АВТОМАТИЧ.ПЕРЕЧ.%%%» = выплаченные проценты. Есть в выписке сами счета групп 2102x — их дебет («Итого оборотов»,
    # как в ОСВ): точно, куда бы ни ушла выплата (депозит, карта Элкарт…). Нет — по проводкам вкладчиков, где
    # корреспондент из 2102x (выплаты на счета групп, которых нет в выписке, тогда не видны).
    own: dict[str, float] = {}
    by_corr: dict[str, float] = {}
    acc, acc_group = "", ""
    for r in range(1, g.last_row + 1):
        a = g.text(r, 1)
        if a == "Счет":
            acc = g.text(r, 3)
            parts = [x.strip() for x in acc.split(",")]
            acc_group = parts[1] if len(parts) > 1 else ""
            if acc_group.startswith(INTEREST_PREFIX):
                debit, _, _ = _turnover(g, r + 1 if g.text(r + 1, 1) == "Наименование" else r)
                cur = account_currency(acc)
                if cur:
                    own[cur] = own.get(cur, 0.0) + debit
        elif (re.match(r"\d{4}-\d\d-\d\d|\d\d\.\d\d\.\d{4}", a) and g.text(r, 4).startswith(INTEREST_PREFIX)
              and not acc_group.startswith(INTEREST_PREFIX)):
            cur = account_currency(acc)
            if cur:
                by_corr[cur] = by_corr.get(cur, 0.0) + num(g.get(r, 7))
    interest = own or by_corr
    return Scan(moves, safe_income, other, interest)


def find_osv(folder: Path, day: date) -> Path | None:
    for p in _excel_files(folder, lambda n: n.startswith("оборотно-сальдовая") or n.startswith("осв")):
        m = re.search(r"с (\d{1,2}\.\d{1,2}\.\d{4}) по (\d{1,2}\.\d{1,2}\.\d{4})", Grid(p).text(3, 1))
        if m and cell_date(m.group(1)) == day == cell_date(m.group(2)):
            return p
    return None


def parse_osv_interest(path: Path) -> dict[str, float]:
    """ОСВ по группам 2102x: дебетовый оборот счетов групп по валютам = выплаченные за день проценты (заказчик 09.11.2026)."""
    g = Grid(path)
    codes = {"417": "KGS", "840": "USD", "978": "EUR", "643": "RUB", "398": "KZT", "156": "CNY"}
    out: dict[str, float] = {}
    for r in range(1, g.last_row + 1):
        if g.text(r, 1).startswith(INTEREST_PREFIX):
            cur = codes.get(str(int(num(g.get(r, 2)))))
            if cur:
                out[cur] = out.get(cur, 0.0) + num(g.get(r, 6))
    return out


def load_day(folder: Path, day: date, log: Log) -> DayData:
    data = DayData()
    st = find_statement(folder, day)
    data.files["statement"] = st
    scan = scan_statement(st)
    data.movements, data.safe_income, data.other = scan.moves, scan.safe_income, scan.other
    data.interest = scan.interest
    log(f"Сводная выписка: {st.name} — операций по депозитам {len(data.movements)}")
    osv = find_osv(folder, day)
    if osv:
        data.files["osv"] = osv
        data.interest = parse_osv_interest(osv)
        log(f"ОСВ (проценты): {osv.name}")
    else:
        log("ВНИМАНИЕ: нет ОСВ за этот день — проценты взяты из сводной выписки (могут отличаться)")
    rs = find_robstark(folder, day)
    if rs:
        data.files["robstark"] = rs
        data.robstark = Grid(rs)
        log(f"Роб Старк: {rs.name}")
    else:
        log(f"ВНИМАНИЕ: нет файла «Роб Старк» за {day:%d.%m.%Y} (дата в D3) — сверка не сделана")
    return data


# ---------------------------------------------------------------- формулы: сдвиг строк и замена имени листа
_REF = re.compile(r"(?<![A-Za-zА-Яа-яЁё0-9_.!'\$])(\$?)([A-Z]{1,3})(\$?)(\d{1,7})(?![A-Za-zА-Яа-яЁё0-9_(])")


def quote_sheet(name: str) -> str:
    return "'" + name.replace("'", "''") + "'"


def shift_rows(formula: str, row_map: Callable[[int], int]) -> str:
    """Ссылки на ячейки этого листа (без имени листа) — на новые строки; текст в кавычках не трогаем."""
    parts = re.split(r'("[^"]*")', formula)
    for k in range(0, len(parts), 2):
        parts[k] = _REF.sub(lambda m: f"{m.group(1)}{m.group(2)}{m.group(3)}{row_map(int(m.group(4)))}", parts[k])
    return "".join(parts)


def retarget_sheet(formula: str, old: str, new: str) -> str:
    """ЗаменитьСсылки_Автомат: ссылки 'шаблон'! и шаблон! → на лист прошлого дня; лишние «@» убрать."""
    out = formula.replace(quote_sheet(old) + "!", quote_sheet(new) + "!")
    # лист «шаблон» в книге, собранной макросами, ссылается на лист первого дня ('02.11.2026'!…), а не на «шаблон»
    out = re.sub(r"'\d{2}\.\d{2}\.\d{4}'!", quote_sheet(new) + "!", out)
    out = re.sub(r"(?<![A-Za-zА-Яа-яЁё0-9_.'])" + re.escape(old) + "!", quote_sheet(new) + "!", out)
    out = re.sub(r"_xlfn\.SINGLE\(([^()]*)\)", r"\1", out)   # «@» в новых Excel; макрос его тоже убирал
    return out.replace("@", "")


def remove_external(formula: str) -> str:
    """CleanFormulasAndAt/RemoveExternalRefs: убрать слагаемые со ссылкой на другой лист («...!...»)."""
    result, token, ext = "", "", False
    for ch in formula:
        if ch in "+-*/=(),":
            if not ext:
                result += token
            token, ext = "", False
            result += ch
        else:
            token += ch
            if ch == "!":
                ext = True
    if not ext:
        result += token
    while True:
        before = result
        for a, b in (("++", "+"), ("+-", "-"), ("-+", "-"), ("--", "+"), ("=+", "="), ("(+", "("), ("+)", ")"),
                     ("-)", ")"), ("+,", ","), ("-,", ",")):
            result = result.replace(a, b)
        if result == before:
            break
    return result.rstrip("+-*/")


def formula_text(v: Any) -> str | None:
    if isinstance(v, ArrayFormula):
        return v.text
    if isinstance(v, str) and v.startswith("="):
        return v
    return None


# ---------------------------------------------------------------- вычислитель формул (для сверки и печати)
class XlError(Exception):
    def __init__(self, code: str = "#VALUE!"):
        super().__init__(code)
        self.code = code


_TOKEN = re.compile(r"""\s*(?:
    (?P<num>\d+(?:\.\d+)?(?:[eE][-+]?\d+)?)
  | (?P<str>"(?:[^"]|"")*")
  | (?P<sheet>(?:'(?:[^']|'')+'|[A-Za-zА-Яа-яЁё0-9_.]+)!)
  | (?P<range>\$?[A-Z]{1,3}\$?\d+:\$?[A-Z]{1,3}\$?\d+)
  | (?P<cell>\$?[A-Z]{1,3}\$?\d+(?![A-Za-zА-Яа-яЁё0-9_(]))
  | (?P<func>[A-Za-z_][A-Za-z0-9_.]*(?=\())
  | (?P<name>[A-Za-zА-Яа-яЁё_\\][A-Za-zА-Яа-яЁё0-9_.]*)
  | (?P<op><=|>=|<>|[-+*/^&=<>(),%;])
)""", re.X)


class Evaluator:
    """Значения ячеек книги по формулам (SUM, + - * /, имена листа и книги, ссылки на другие листы).

    Хватает для листа ОВО. Ячейки без формулы — как есть; пустая ячейка = 0; ошибки — XlError.
    """

    def __init__(self, wb: Any, today: date | None = None):
        self.wb = wb
        self.today = today or date.today()
        self.cache: dict[tuple[str, int, int], Any] = {}
        self.busy: set[tuple[str, int, int]] = set()

    def value(self, sheet: str, row: int, col: int) -> Any:
        key = (sheet, row, col)
        if key in self.cache:
            return self.cache[key]
        if key in self.busy:
            raise XlError("#REF!")
        self.busy.add(key)
        try:
            cell = self.wb[sheet]._cells.get((row, col))   # не .cell(): та создаёт пустые ячейки
            raw = cell.value if cell is not None else None
            f = formula_text(raw)
            try:
                val = self.formula(sheet, f) if f else raw
            except XlError as exc:
                val = exc
        finally:
            self.busy.discard(key)
        self.cache[key] = val
        return val

    def number(self, sheet: str, row: int, col: int) -> float | None:
        v = self.value(sheet, row, col)
        if isinstance(v, XlError):
            return None
        if v is None or v == "":
            return 0.0
        return float(v) if isinstance(v, (int, float)) and not isinstance(v, bool) else None

    # -- разбор
    def formula(self, sheet: str, text: str) -> Any:
        tokens = []
        pos, src = 0, text[1:] if text.startswith("=") else text
        while pos < len(src):
            m = _TOKEN.match(src, pos)
            if not m or m.end() == pos:
                if src[pos:].strip() == "":
                    break
                raise XlError("#NAME?")
            kind = m.lastgroup
            tokens.append((kind, m.group(kind)))
            pos = m.end()
        saved = getattr(self, "_t", None), getattr(self, "_i", 0), getattr(self, "_sheet", None)
        self._t, self._i, self._sheet = tokens, 0, sheet   # вложенные формулы считаются рекурсивно — состояние вернуть
        try:
            val = self._expr()
            if self._i != len(self._t):
                raise XlError("#NAME?")
        finally:
            self._t, self._i, self._sheet = saved
        if isinstance(val, list):
            val = val[0] if val else 0
        return 0.0 if val is None else self._scalar(val)   # =B235 на пустую ячейку в Excel даёт 0

    def _peek(self) -> tuple[str, str] | None:
        return self._t[self._i] if self._i < len(self._t) else None

    def _take(self) -> tuple[str, str]:
        tok = self._t[self._i]
        self._i += 1
        return tok

    def _expr(self) -> Any:
        left = self._term()
        while (t := self._peek()) and t[0] == "op" and t[1] in "+-":
            self._take()
            right = self._term()
            a, b = self._n(left), self._n(right)
            left = a + b if t[1] == "+" else a - b
        return left

    def _term(self) -> Any:
        left = self._unary()
        while (t := self._peek()) and t[0] == "op" and t[1] in "*/":
            self._take()
            right = self._unary()
            a, b = self._n(left), self._n(right)
            if t[1] == "*":
                left = a * b
            else:
                if b == 0:
                    raise XlError("#DIV/0!")
                left = a / b
        return left

    def _unary(self) -> Any:
        t = self._peek()
        if t and t[0] == "op" and t[1] in "+-":
            self._take()
            v = self._n(self._unary())
            return -v if t[1] == "-" else v
        return self._atom()

    def _atom(self) -> Any:
        kind, text = self._take()
        if kind == "num":
            return float(text)
        if kind == "str":
            return text[1:-1].replace('""', '"')
        if kind == "op" and text == "(":
            v = self._expr()
            self._expect(")")
            return v
        sheet, qualified = self._sheet, False
        if kind == "sheet":
            sheet, qualified = text[:-1], True
            if sheet.startswith("'"):
                sheet = sheet[1:-1].replace("''", "'")
            kind, text = self._take()
        if kind == "cell":
            return self._cell(sheet, text)
        if kind == "range":
            return self._range(sheet, text)
        if kind == "name":
            return self._name(sheet, text, qualified)
        if kind == "func":
            return self._call(text)
        raise XlError("#NAME?")

    def _expect(self, op: str) -> None:
        t = self._peek()
        if not t or t[1] != op:
            raise XlError("#NAME?")
        self._take()

    def _call(self, name: str) -> Any:
        self._expect("(")
        args = []
        if not (self._peek() and self._peek()[1] == ")"):
            args.append(self._expr())
            while self._peek() and self._peek()[1] in (",", ";"):
                self._take()
                args.append(self._expr())
        self._expect(")")
        up = name.upper().replace("_XLFN.", "")
        if up == "SUM":
            total = 0.0
            for a in args:
                for v in (a if isinstance(a, list) else [a]):
                    if isinstance(v, XlError):
                        raise v
                    if isinstance(v, (int, float)) and not isinstance(v, bool):
                        total += v
            return total
        if up == "SINGLE":
            a = args[0] if args else 0
            return a[0] if isinstance(a, list) and a else a
        if up == "TODAY":
            return float((self.today - date(1899, 12, 30)).days)
        raise XlError("#NAME?")

    def _cell(self, sheet: str, ref: str) -> Any:
        if sheet not in self.wb.sheetnames:
            raise XlError("#REF!")
        m = re.match(r"\$?([A-Z]+)\$?(\d+)", ref)
        return self.value(sheet, int(m.group(2)), column_index_from_string(m.group(1)))

    def _range(self, sheet: str, ref: str) -> list[Any]:
        if sheet not in self.wb.sheetnames:
            raise XlError("#REF!")
        a, b = ref.replace("$", "").split(":")
        ma, mb = re.match(r"([A-Z]+)(\d+)", a), re.match(r"([A-Z]+)(\d+)", b)
        c1, c2 = sorted((column_index_from_string(ma.group(1)), column_index_from_string(mb.group(1))))
        r1, r2 = sorted((int(ma.group(2)), int(mb.group(2))))
        return [self.value(sheet, r, c) for r in range(r1, r2 + 1) for c in range(c1, c2 + 1)]

    def _name(self, sheet: str, name: str, qualified: bool) -> Any:
        ws = self.wb[sheet] if sheet in self.wb.sheetnames else None
        target = None
        if ws is not None and name in ws.defined_names:
            target = ws.defined_names[name].attr_text
        elif not qualified and name in self.wb.defined_names:
            target = self.wb.defined_names[name].attr_text
        if not target:
            raise XlError("#NAME?")
        m = re.match(r"^(?:'((?:[^']|'')+)'|([^!]+))!(\$?[A-Z]+\$?\d+(?::\$?[A-Z]+\$?\d+)?)$", target)
        if not m:
            raise XlError("#NAME?")
        tsheet = (m.group(1) or "").replace("''", "'") or m.group(2)
        ref = m.group(3)
        return self._range(tsheet, ref) if ":" in ref else self._cell(tsheet, ref)

    @staticmethod
    def _scalar(v: Any) -> Any:
        if isinstance(v, XlError):
            raise v
        return v

    def _n(self, v: Any) -> float:
        if isinstance(v, list):
            v = v[0] if v else 0
        if isinstance(v, XlError):
            raise v
        if v is None or v == "":
            return 0.0
        if isinstance(v, bool):
            return float(v)
        if isinstance(v, (int, float)):
            return float(v)
        if isinstance(v, (datetime, date)):
            d = v.date() if isinstance(v, datetime) else v
            return float((d - date(1899, 12, 30)).days)
        try:
            return float(str(v).replace(",", "."))
        except ValueError:
            raise XlError("#VALUE!")


# ---------------------------------------------------------------- построение листа дня
def _sheet_names(ws: Any) -> dict[str, str]:
    return {k: v.attr_text for k, v in ws.defined_names.items()}


def _copy_dims(src: Any, dst: Any, row_map: Callable[[int], int], extra_rows: dict[int, int]) -> None:
    for key, dim in src.column_dimensions.items():
        d = dst.column_dimensions[key]
        d.width, d.hidden = dim.width, dim.hidden
        if dim.min and dim.max:
            d.min, d.max = dim.min, dim.max
    for r, dim in src.row_dimensions.items():
        nr = row_map(r)
        dst.row_dimensions[nr].height = dim.height
        dst.row_dimensions[nr].hidden = dim.hidden
    for new_row, like in extra_rows.items():
        dst.row_dimensions[new_row].height = src.row_dimensions[like].height if like in src.row_dimensions else None


def _copy_print(src: Any, dst: Any) -> None:
    for attr in ("orientation", "paperSize", "scale", "fitToWidth", "fitToHeight", "firstPageNumber",
                 "useFirstPageNumber", "horizontalDpi", "verticalDpi"):
        setattr(dst.page_setup, attr, getattr(src.page_setup, attr))
    dst.page_margins = copy(src.page_margins)
    dst.print_options = copy(src.print_options)
    dst.sheet_properties.pageSetUpPr = copy(src.sheet_properties.pageSetUpPr)
    dst.sheet_format = copy(src.sheet_format)
    dst.sheet_view.showGridLines = src.sheet_view.showGridLines
    dst.sheet_view.zoomScale = src.sheet_view.zoomScale


def _page_setup(ws: Any) -> None:
    """SetupPageAndFixLastPage: A4 альбомный, поля 0,7 см, в ширину на одну страницу."""
    ws.page_setup.paperSize = 9
    ws.page_setup.orientation = "landscape"
    m = 0.7 / 2.54
    ws.page_margins.left = ws.page_margins.right = ws.page_margins.top = ws.page_margins.bottom = m
    ws.page_margins.header = ws.page_margins.footer = 0
    ws.print_options.horizontalCentered = True
    ws.print_options.verticalCentered = False
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0


def _block_counts(moves: list[Movement]) -> dict[str, int]:
    """Сколько строк нужно каждому блоку: максимум клиентов в одной валюте."""
    need: dict[str, int] = {}
    for key, *_ in BLOCKS:
        per = [sum(1 for m in moves if m.block == key and m.currency == c) for c in CURRENCIES]
        need[key] = max(per) if per else 0
    return need


def build_day_sheet(wb: Any, day: date, prev_name: str, data: DayData, first_of_month: bool, log: Log) -> Any:
    """Лист дня в книге wb (как СоздатьНовыйДатированныйЛист + ЗаменитьСсылки + ИзвлечьДанные + Заполнение% + Сверка)."""
    tpl = wb[TEMPLATE_SHEET]
    title = sheet_title(day)

    # сколько строк добавить в каждый блок (вставка перед последней строкой блока, как в макросе)
    need = _block_counts(data.movements)
    inserts: list[tuple[int, int]] = []          # (строка шаблона, перед которой вставка; сколько)
    for key, s, e in BLOCKS:
        add = need[key] - (e - s + 1)
        if add > 0:
            inserts.append((e, add))

    def row_map(r: int) -> int:
        return r + sum(k for at, k in inserts if at <= r)

    ws = wb.create_sheet(title)
    extra_rows: dict[int, int] = {}              # новая строка → строка шаблона, чьё оформление взять
    for at, k in inserts:
        first_new = row_map(at) - k
        for n in range(k):
            extra_rows[first_new + n] = at - 1

    # ячейки шаблона → лист дня
    for row in tpl.iter_rows():
        for c in row:
            if c.value is None and not c.has_style:
                continue
            nr = row_map(c.row)
            dst = ws.cell(nr, c.column)
            if c.has_style:
                dst._style = copy(c._style)
            f = formula_text(c.value)
            if f is None:
                dst.value = c.value
                continue
            if first_of_month and c.row in MONTH_RESET_ROWS:
                f = remove_external(f)
                isarray = False
            else:
                isarray = isinstance(c.value, ArrayFormula)
            f = retarget_sheet(shift_rows(f, row_map), TEMPLATE_SHEET, prev_name)
            dst.value = ArrayFormula(ws.cell(nr, c.column).coordinate, f) if isarray else f
    for new_row, like in extra_rows.items():
        for col in range(1, tpl.max_column + 1):
            src = tpl.cell(like, col)
            if src.has_style:
                ws.cell(new_row, col)._style = copy(src._style)
    for rng in tpl.merged_cells.ranges:
        ws.merge_cells(start_row=row_map(rng.min_row), start_column=rng.min_col,
                       end_row=row_map(rng.max_row), end_column=rng.max_col)
    _copy_dims(tpl, ws, row_map, extra_rows)
    _copy_print(tpl, ws)

    # имена листа (Остаток_депозитов_B23 и т.п.) — на этот лист, с учётом добавленных строк
    for name, target in _sheet_names(tpl).items():
        if name.lower() in ("print_area", "_xlnm.print_area"):
            continue
        m = re.match(r"^(?:'(?:[^']|'')+'|[^!]+)!(.+)$", target)
        if not m:
            continue
        ws.defined_names[name] = DefinedName(name, attr_text=quote_sheet(title) + "!" + shift_rows(m.group(1), row_map))
    if tpl.print_area:
        area = tpl.print_area.split("!")[-1]
        ws.print_area = shift_rows(area, row_map).replace("$", "")
    _page_setup(ws)

    # шапка: дата отчёта вместо =СЕГОДНЯ()
    for row in ws.iter_rows(min_row=1, max_row=3):
        for c in row:
            if isinstance(c.value, str) and c.value.replace(" ", "").upper() == "=TODAY()":
                c.value = datetime(day.year, day.month, day.day)

    # строка «АВТОМАТИЧ.ПЕРЕЧ.%%%» (до вставки строк она 198-я — пишем по карте)
    if data.interest:
        r = row_map(INTEREST_ROW)
        for cur, col in zip(CURRENCIES, SUM_COLS):
            ws[f"{col}{r}"] = data.interest.get(cur, 0.0)

    # клиенты по блокам
    for key, s, e in BLOCKS:
        start = row_map(s)
        for cur in CURRENCIES:
            fio, amt = CUR_COLS[cur]
            r = start
            for mv in data.movements:
                if mv.block == key and mv.currency == cur:
                    ws[f"{fio}{r}"] = mv.name
                    ws[f"{amt}{r}"] = mv.amount
                    r += 1
    if "доходсейфдень" in ws.defined_names:
        ref = ws.defined_names["доходсейфдень"].attr_text.split("!")[-1].replace("$", "")
        ws[ref] = data.safe_income

    # «Роб Старк» (Сверка): до востребования и регулятивные сроки
    anchor = _find_anchor(ws)
    if data.robstark is not None:
        rates = robstark_rates(data.robstark)
        if rates:
            put_rates(ws, rates)
        else:
            log("ВНИМАНИЕ: в «Роб Старк» нет строки «Курсы» — курсы на листе остались из шаблона")
    if data.robstark is not None and anchor:
        put_robstark(ws, anchor, data.robstark)
    elif not anchor:
        log(f"ВНИМАНИЕ: на листе нет строки «{ANCHOR}» — данные «Роб Старк» не перенесены")
    return ws


def _find_anchor(ws: Any) -> int | None:
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and ANCHOR in c.value.lower():
                return c.row
    return None


def put_robstark(ws: Any, anchor: int, rs: Grid) -> None:
    """Сверка (макрос): строка 21 «Роб Старк» → «до востребования робстарк», строки 7–17 → регулятивные сроки."""
    for col, src in RS_COLS.items():
        ws[f"{col}{anchor}"] = rs.get(21, src)
        for k in range(11):
            ws[f"{col}{anchor + 6 + k}"] = rs.get(7 + k, src)
        for k in range(11):
            if formula_text(ws[f"B{anchor + 17 + k}"].value) is None:
                ws[f"{col}{anchor + 17 + k}"] = rs.get(18 + k, src)


def robstark_rates(rs: Grid) -> dict[str, float]:
    """Строка «Курсы» шаблона «Роб Старк» (A = «Курсы», B..F = КурсНБКР USD, EUR, RUB, KZT, CNY)."""
    for r in range(1, rs.last_row + 1):
        if rs.text(r, 1).lower().rstrip(":") == RATES_LABEL:
            vals = {cur: rs.get(r, 2 + k) for k, cur in enumerate(RATE_ORDER)}
            return {k: float(v) for k, v in vals.items() if isinstance(v, (int, float)) and v > 0}
    # шаблон заказчика (R:\…\файлы): курсы в строке 5 над строкой кодов валют 417/643/840/978/398/156 (строка 6)
    codes = {643: "RUB", 840: "USD", 978: "EUR", 398: "KZT", 156: "CNY"}
    for r in range(2, min(rs.last_row, 12) + 1):
        found = {c: codes[int(v)] for c in range(2, 9) if isinstance(v := rs.get(r, c), (int, float)) and int(v) in codes}
        if len(found) >= 4:
            vals = {cur: rs.get(r - 1, c) for c, cur in found.items()}
            return {k: float(v) for k, v in vals.items() if isinstance(v, (int, float)) and v > 0}
    return {}


def put_rates(ws: Any, rates: dict[str, float]) -> None:
    """Курсы в «КУРСЫ ВАЛЮТ» листа ОВО: строка с кодом валюты в A (A2:A6) → значение в B."""
    for r in range(1, 10):
        cur = str(ws.cell(r, 1).value or "").strip().upper()
        if cur in rates:
            ws.cell(r, 2).value = rates[cur]


TOLERANCE = 0.01


def reconcile(wb: Any, title: str, today: date | None = None) -> list[dict[str, Any]]:
    """Сверка листа ОВО с «Роб Старк» по валютам: «до востребования» (остаток д/в физ+юр против строки «до
    востребования робстарк») и «срочные» (сумма остатков по срокам против суммы регулятивных сроков)."""
    ws = wb[title]
    anchor = _find_anchor(ws)
    if not anchor:
        return []
    ev = Evaluator(wb, today)
    rows = []
    for cur, col in zip(CURRENCIES, SUM_COLS):
        c = column_index_from_string(col)
        rs = ev.number(title, anchor, c)
        gap = ev.number(title, anchor + 1, c)                  # = остаток д/в − Роб Старк
        ovo = None if rs is None or gap is None else rs + gap
        rows.append(_check_row("До востребования", cur, ovo, rs))
        rows.append(_check_row("Срочные", cur, ev.number(title, anchor + 29, c), ev.number(title, anchor + 28, c)))
    return rows


def _check_row(kind: str, cur: str, ovo: float | None, rs: float | None) -> dict[str, Any]:
    diff = None if ovo is None or rs is None else round(ovo - rs, 2)
    return {"kind": kind, "cur": cur, "ovo": ovo, "rs": rs, "diff": diff,
            "ok": diff is not None and abs(diff) <= TOLERANCE}


def _money(v: float) -> str:
    return f"{v:,.2f}".replace(",", " ")


def _sheet_entries(ws: Any) -> dict[tuple[str, str], list[tuple[str, float]]]:
    """Клиенты на листе дня по блокам: (блок, валюта) → [(ФИО, сумма)] — строки между заголовком и «Итого»."""
    out: dict[tuple[str, str], list[tuple[str, float]]] = {}
    k, start = -1, None
    for r in range(1, ws.max_row + 1):
        a = str(ws.cell(r, 1).value or "").strip().lower()
        if a.startswith(("принятые депозиты", "выданные депозиты")):
            k, start = k + 1, r + 1
        elif a.startswith(("итого принято за день", "итого выдано за день")) and start and 0 <= k < len(BLOCKS):
            for cur, (fio, amt) in CUR_COLS.items():
                for rr in range(start, r):
                    name, val = ws[f"{fio}{rr}"].value, ws[f"{amt}{rr}"].value
                    if isinstance(val, (int, float)) and name:
                        out.setdefault((BLOCKS[k][0], cur), []).append((str(name).strip(), float(val)))
            start = None
    return out


def _acc_no(account: str) -> str:
    """«1162020100139430, 20201, KGS (417)» → «1162020100139430»."""
    return account.split(",")[0].strip()


def _item(name: str, cur: str, amount: float, kind: str, account: str) -> dict[str, Any]:
    return {"name": name, "cur": cur, "amount": round(amount, 2), "kind": kind, "account": _acc_no(account)}


def find_causes(book: Path, title: str, prev_name: str, data: DayData, extracts: Path, day: date,
                checks: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Где искать расхождение. Каждая находка: {"text": короткий заголовок, "items": [движения по строкам]}."""
    bad = [c for c in checks if not c["ok"]]
    found: list[dict[str, Any]] = []
    same: list[dict[str, Any]] = []
    for c in bad:
        if c["diff"] is None:
            continue
        gap = abs(c["diff"])
        for o in data.other:
            for amount, kind in ((o.debit, "выдано"), (o.credit, "принято")):
                if o.currency == c["cur"] and abs(amount - gap) <= TOLERANCE:
                    found.append({"text": f"{c['kind']} {c['cur']}: разница равна обороту счёта, который не попал в отчёт",
                                  "items": [_item(o.title, o.currency, amount, kind, o.account)]})
        for m in data.movements:
            if m.currency == c["cur"] and abs(m.amount - gap) <= TOLERANCE:
                same.append(_item(m.name, m.currency, m.amount, "принято" if m.block.endswith("_P") else "выдано", m.account))
    if same:
        found.append({"text": "Сумма равна разнице — проверьте, верно ли учтена", "items": same})
    prev_day = cell_date(prev_name)
    if not bad or prev_day is None:
        return found
    skipped = [prev_day + timedelta(days=n) for n in range(1, (day - prev_day).days)]
    skipped = [d for d in skipped if d.weekday() < 5]
    if skipped:
        found.insert(0, {"text": f"Нет листов за {', '.join(f'{d:%d.%m}' for d in skipped)} (прошлый лист — {prev_name}). "
                                 f"Если это рабочие дни — соберите их по порядку.", "items": []})
    wb = openpyxl.load_workbook(book)                       # копия в памяти — книгу не трогаем
    prev = wb[prev_name] if prev_name in wb.sheetnames else None
    if prev is None:
        return found
    st = None
    try:
        st = find_statement(extracts, prev_day)
    except ValueError:
        pass
    if st is not None:
        on_sheet = _sheet_entries(prev)
        missing = []
        for m in scan_statement(st).moves:
            have = on_sheet.get((m.block, m.currency), [])
            hit = next((x for x in have if abs(x[1] - m.amount) <= TOLERANCE), None)
            if hit:
                have.remove(hit)
            else:
                missing.append(_item(m.name, m.currency, m.amount, "принято" if m.block.endswith("_P") else "выдано", m.account))
        if missing:
            found.append({"text": f"Нет на листе {prev_name}, но есть в выписке за {prev_day:%d.%m.%Y} — пересоберите "
                                  f"{prev_name}, потом этот день", "items": missing})
        else:
            found.append({"text": f"Выписка за {prev_day:%d.%m.%Y} совпадает с листом {prev_name}", "items": []})
    rs_path = find_robstark(extracts, prev_day)
    anchor = _find_anchor(prev)
    if rs_path is not None and anchor:
        put_robstark(prev, anchor, Grid(rs_path))
        prev_bad = [c for c in reconcile(wb, prev_name, prev_day) if not c["ok"]]
        if prev_bad:
            found.append({"text": f"Лист {prev_name} тоже не сходится со своим «Роб Старк» — движение было в тот день: " + "; ".join(
                f"{c['kind'].lower()} {c['cur']} {_money(c['diff']) if c['diff'] is not None else 'ошибка'}" for c in prev_bad),
                "items": []})
        else:
            found.append({"text": f"Лист {prev_name} со своим «Роб Старк» сходится — расхождение появилось "
                                  + ("в пропущенные дни или сегодня" if skipped else "сегодня"), "items": []})
    return found


# ---------------------------------------------------------------- новый месяц (СоздатьНовыйМесяц2)
def _visible_last(wb: Any) -> Any:
    last = None
    for ws in wb.worksheets:
        if ws.sheet_state == "visible":
            last = ws
    return last


def import_prev_month(book: Any, prev_path: Path, log: Log) -> str:
    """Последний видимый лист книги прошлого месяца — в новую книгу значениями (с оформлением и именами листа)."""
    src_wb = openpyxl.load_workbook(prev_path)
    src = _visible_last(src_wb)
    if src is None or src.title == TEMPLATE_SHEET:
        raise ValueError(f"В книге {prev_path.name} нет листа дня")
    ev = Evaluator(src_wb)
    dst = book.create_sheet(src.title)
    for row in src.iter_rows():
        for c in row:
            v = c.value
            if formula_text(v) is not None:
                v = ev.value(src.title, c.row, c.column)
                if isinstance(v, XlError):
                    v = v.code
            if v is None and not c.has_style:
                continue
            d = dst.cell(c.row, c.column, v)
            if c.has_style:
                d.font, d.border, d.fill = copy(c.font), copy(c.border), copy(c.fill)
                d.number_format, d.alignment, d.protection = c.number_format, copy(c.alignment), copy(c.protection)
    for rng in src.merged_cells.ranges:
        dst.merge_cells(str(rng))
    _copy_dims(src, dst, lambda r: r, {})
    _copy_print(src, dst)
    for name, target in _sheet_names(src).items():
        if name.lower() in ("print_area", "_xlnm.print_area"):
            continue
        ref = target.split("!")[-1]
        dst.defined_names[name] = DefinedName(name, attr_text=quote_sheet(src.title) + "!" + ref)
    if src.print_area:
        dst.print_area = src.print_area.split("!")[-1].replace("$", "")
    log(f"Новый месяц: лист «{src.title}» из {prev_path.name} перенесён значениями")
    return src.title


# ---------------------------------------------------------------- сохранение
BUSY = "Книга «{name}» занята (открыта в Excel у вас или у коллеги). Закройте её и повторите."


def ensure_free(book: Path) -> None:
    if (book.parent / f"~${book.name}").exists():
        raise ValueError(BUSY.format(name=book.name))
    if book.exists():
        try:
            with open(book, "r+b"):
                pass
        except PermissionError as exc:
            raise ValueError(BUSY.format(name=book.name)) from exc


def save_safely(wb: Any, book: Path, title: str) -> None:
    """Черновик рядом → проверка, что открывается и лист на месте → резервная копия → подмена одним действием."""
    wb.calculation.fullCalcOnLoad = True
    tmp = book.with_name(f".{book.stem}.tmp.xlsx")
    wb.save(tmp)
    check = openpyxl.load_workbook(tmp, read_only=True)
    ok = title in check.sheetnames
    check.close()
    if not ok:
        tmp.unlink(missing_ok=True)
        raise RuntimeError(f"Проверка не прошла: в черновике нет листа «{title}» — книга не изменена")
    if book.exists():
        backup = book.parent / "_резерв ОВО"
        backup.mkdir(exist_ok=True)
        shutil.copy2(book, backup / f"{book.stem} {datetime.now():%Y-%m-%d %H-%M-%S}.xlsx")
        for old in backup.glob("*.xlsx"):
            if old.stat().st_mtime < datetime.now().timestamp() - 14 * 86400:
                old.unlink(missing_ok=True)
    os.replace(tmp, book)


# ---------------------------------------------------------------- главная функция
class SheetExists(Exception):
    """Лист за эту дату уже есть — нужно подтверждение пересоздания."""


@dataclass
class Result:
    book: Path
    sheet: str
    new_month: bool
    checks: list[dict[str, Any]]      # сверка с «Роб Старк» по валютам; пусто — «Роб Старк» не найден
    causes: list[dict[str, Any]]      # где искать расхождение: {text, items}
    files: dict[str, Path]
    prev_name: str = ""               # лист прошлого дня (для повторного поиска причины)
    data: DayData | None = None

    @property
    def ok(self) -> bool:
        return bool(self.checks) and all(c["ok"] for c in self.checks)


def build_report(day: date, extracts: Path, save_dir: Path, template: Path, log: Log = print,
                 overwrite: bool = False, executor: str = "") -> Result:
    extracts, save_dir, template = Path(extracts), Path(save_dir), Path(template)
    if not template.exists():
        raise ValueError(f"Нет файла шаблона: {template}")
    if not save_dir.is_dir():
        raise ValueError(f"Нет папки для отчётов: {save_dir}")
    book = save_dir / book_name(day)
    ensure_free(book)
    title = sheet_title(day)
    data = load_day(extracts, day, log)

    new_month = not book.exists()
    if new_month:
        wb = openpyxl.load_workbook(template)
        if TEMPLATE_SHEET not in wb.sheetnames:
            raise ValueError(f"В шаблоне {template.name} нет листа «{TEMPLATE_SHEET}»")
        prev_day = day.replace(day=1) - timedelta(days=1)
        prev_book = next((p for p in (extracts / book_name(prev_day), save_dir / book_name(prev_day)) if p.exists()), None)
        if prev_book is None:
            raise ValueError(f"Файл прошлого месяца «{book_name(prev_day)}» не найден ни в {save_dir}, ни в {extracts}")
        prev_name = import_prev_month(wb, prev_book, log)
        wb[TEMPLATE_SHEET].sheet_state = "hidden"
    else:
        wb = openpyxl.load_workbook(book)
        if TEMPLATE_SHEET not in wb.sheetnames:
            raise ValueError(f"В книге {book.name} нет листа «{TEMPLATE_SHEET}»")
        place = None
        if title in wb.sheetnames:
            if not overwrite:
                raise SheetExists(f"Лист «{title}» уже есть в книге {book.name}. Пересоздать его заново?")
            place = wb.sheetnames.index(title)
            del wb[title]
            log(f"Лист «{title}» удалён — собираю заново на том же месте")
        prev_name = wb.worksheets[place - 1 if place else -1].title

    prev_day = cell_date(prev_name)
    first_of_month = new_month or (prev_day is not None and (prev_day.year, prev_day.month) != (day.year, day.month))
    ws = build_day_sheet(wb, day, prev_name, data, first_of_month, log)
    if not new_month and place is not None:
        wb.move_sheet(ws, offset=place - wb.index(ws))
    if executor:
        _set_executor(ws, executor)
    wb.active = wb.worksheets.index(ws)
    for other in wb.worksheets:
        other.sheet_view.tabSelected = other is ws
    checks = reconcile(wb, title, today=day) if data.robstark is not None else []
    save_safely(wb, book, title)
    log(f"Готово: {book} — лист «{title}»")
    causes = []
    if checks and not all(c["ok"] for c in checks):
        log("Сверка с «Роб Старк» не сошлась: " + "; ".join(
            f"{c['kind']} {c['cur']} {_money(c['diff']) if c['diff'] is not None else 'ошибка'}" for c in checks if not c["ok"]))
        causes = find_causes(book, title, prev_name, data, extracts, day, checks)
    elif checks:
        log("Сверка с «Роб Старк» сошлась")
    return Result(book, title, new_month, checks, causes, data.files, prev_name, data)


def _set_executor(ws: Any, executor: str) -> None:
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.strip().startswith("Исполнитель"):
                for col in range(c.column + 1, ws.max_column + 1):
                    if ws.cell(c.row, col).value not in (None, ""):
                        ws.cell(c.row, col).value = executor
                        return
