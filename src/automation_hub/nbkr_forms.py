"""Формы 1, 2 для Нацбанка (ежедневно, по почте) — как делают вручную.

Форма №1 — шаблон «Форма №1 0812 формула.xlsx» уходит в АБС «отчётом по шаблону» (листы 3 и 5 заполняет АБС):
  лист 1 «Корсчета» — из файла казначейства R:\\ALL\\«Форма №1 за ДД.ММ.xlsx»;
  лист 2 «Выданные кредиты» — из файла кредитного отдела R:\\ALL\\«Форма №1 ---ДД.ММ.ГГ.xlsx»;
  лист 5 B12 «Итого активы» — «Всего активов» пробного баланса за день (/1000);
  лист 3 в понедельник: «Остаток на начало дня» — входящее сальдо пробного баланса за этот день;
  лист 4 — опердневник: принятые (Кт 20203, потом 20204) от 1 млн сом и закрытые (Дт 20203, 20204) от 500 тыс.
  на один счёт за день; ставка, срок, филиал — из карточки депозита (нужен вход с доступом ко всем филиалам).
Форма №2 — «Отчёт К3» (K 3.2) за день дописывается к форме прошлого рабочего дня этой недели (в понедельник — новая).
Кроме форм в письмо идут пробный баланс и сводные выписки по 10 балансовым группам — всего 13 файлов.
"""
from __future__ import annotations

import copy
import re
from dataclasses import dataclass
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any, Callable

import openpyxl
import xlrd
from openpyxl.cell.cell import MergedCell

GROUPS = ("20201", "20202", "20203", "20204", "20002", "20003", "20004", "20013", "20507", "20513")
DEPOSIT_GROUPS = ("20203", "20204")  # сначала резиденты, потом нерезиденты
ACCEPTED_MIN, CLOSED_MIN = 1_000_000, 500_000
RESIDENT = {"20203": "резидент", "20204": "нерезидент"}
CURRENCY_LABEL = {417: "сом", 840: "доллар США", 978: "евро", 643: "рубль", 398: "тенге", 156: "юань"}
WEEKDAYS = ["Понедельник", "Вторник", "Среда", "Четверг", "Пятница", "Суббота", "Воскресенье"]
FORM1_TEMPLATE = "Форма №1 0812 формула.xlsx"
FORM2_SAMPLE = "Форма №2 образец.xlsx"
FORM2_NAME = re.compile(r"^Форма №2 за (\d{2})\.(\d{2})\.(\d{2})\.xlsx$")
SHEET_COR, SHEET_LOANS, SHEET_DEP, SHEET_ACC, SHEET_LIQ = (
    "1. Корсчета", "2. Выданные кредиты", "3. Инф. по вкладчикам", "4. Принятые и закрытые ср.вкл.", "5. Ликвидность")


def form1_name(day: date) -> str:
    return f"Форма №1 0812 формула - {day:%d.%m.%Y}.xlsx"


def form2_name(day: date) -> str:
    return f"Форма №2 за {day:%d.%m.%y}.xlsx"


def statement_name(group: str) -> str:
    return f"Сводная выписка по балансовым группам - {group}.xls"


def trial_name(day: date) -> str:
    return f"Пробный баланс - {day:%d.%m.%Y}.xls"


def mail_subject(day: date) -> str:
    return f"Пробный баланс и выписки за {day:%d.%m.%Y} по балансовым группам"


# ---------- файлы казначейства и кредитного отдела ----------

_TREASURY = re.compile(r"^Форма\s*№\s*1\s+за\s+(\d{1,2})\.(\d{1,2})(?:\.(\d{2,4}))?\s*\.xlsx$", re.I)
_LOANS = re.compile(r"^Форма\s*№\s*1\s*-{2,}\s*(\d{1,2})\.(\d{1,2})(?:\.(\d{2,4}))?\s*\.xlsx$", re.I)


def _same_day(m: re.Match, day: date) -> bool:
    d, mo, y = int(m.group(1)), int(m.group(2)), m.group(3)
    return d == day.day and mo == day.month and (not y or int(y) % 100 == day.year % 100)


def find_sources(folder: Path, day: date) -> tuple[Path | None, Path | None]:
    """(файл казначейства, файл кредитного отдела) за день в папке R:\\ALL; самый свежий, если их несколько."""
    treasury: list[Path] = []
    loans: list[Path] = []
    for p in folder.glob("*.xlsx"):
        if p.name.startswith("~$"):
            continue
        m = _LOANS.match(p.name)
        if m and _same_day(m, day):
            loans.append(p)
            continue
        m = _TREASURY.match(p.name)
        if m and _same_day(m, day):
            treasury.append(p)
    newest = lambda files: max(files, key=lambda f: f.stat().st_mtime) if files else None  # noqa: E731
    return newest(treasury), newest(loans)


# ---------- пробный баланс ----------

@dataclass
class TrialBalance:
    incoming: dict[str, float]  # балансовая группа → входящее сальдо
    outgoing: dict[str, float]
    total_assets: float  # «Всего активов», исходящее сальдо


def _num(value: Any) -> float:
    if value in ("", None):
        return 0.0
    if isinstance(value, (int, float)):
        return float(value)
    return float(str(value).replace("\xa0", "").replace(" ", "").replace(",", "."))


def read_trial_balance(path: Path) -> TrialBalance:
    sheet = xlrd.open_workbook(str(path)).sheet_by_index(0)
    incoming: dict[str, float] = {}
    outgoing: dict[str, float] = {}
    total = None
    for r in range(sheet.nrows):
        row = [sheet.cell_value(r, c) for c in range(sheet.ncols)]
        code = str(row[1]).strip() if len(row) > 1 else ""
        if re.fullmatch(r"\d{5}", code):
            incoming[code], outgoing[code] = _num(row[3]), _num(row[6])
        elif any(str(x).strip() == "Всего активов" for x in row[:3]):
            total = _num(row[6])
    if total is None:
        raise ValueError("В пробном балансе нет строки «Всего активов»")
    return TrialBalance(incoming, outgoing, total)


# ---------- форма 1: подготовка шаблона для АБС ----------

def _sheet(wb: openpyxl.Workbook, name: str, index: int):
    return wb[name] if name in wb.sheetnames else wb.worksheets[index]


def _find_row(ws, column: int, text: str, start: int = 1) -> int | None:
    for r in range(start, ws.max_row + 1):
        v = ws.cell(r, column).value
        if isinstance(v, str) and v.strip().lower().startswith(text.lower()):
            return r
    return None


def _set(ws, row: int, column: int, value: Any) -> None:
    cell = ws.cell(row, column)
    if not isinstance(cell, MergedCell):  # объединённые ячейки (кроме первой) не трогаем
        cell.value = value


def _style_row(ws, src_row: int, dst_row: int, columns: int) -> None:
    for c in range(1, columns + 1):
        s, d = ws.cell(src_row, c), ws.cell(dst_row, c)
        if s.has_style:
            d._style = copy.copy(s._style)  # noqa: SLF001
    ws.row_dimensions[dst_row].height = ws.row_dimensions[src_row].height


def _make_room(ws, first: int, total_row: int, need: int, columns: int) -> int:
    """Строк данных first..total_row-1 мало — вставить перед итогом; вернуть новую строку итога."""
    have = total_row - first
    if need <= have:
        return total_row
    extra = need - have
    ws.insert_rows(total_row, extra)
    for r in range(total_row, total_row + extra):
        _style_row(ws, first, r, columns)
    return total_row + extra


def _copy_correspondent(src_ws, dst_ws) -> int:
    """Лист «Корсчета» казначейства → шаблон: значения строк 3.. как есть (заголовок и дата — из шаблона)."""
    last = 2
    for r in range(3, src_ws.max_row + 1):
        if any(src_ws.cell(r, c).value not in (None, "") for c in range(1, 8)):
            last = r
    for r in range(3, max(last, dst_ws.max_row) + 1):
        for c in range(1, 12):
            _set(dst_ws, r, c, src_ws.cell(r, c).value if r <= last else None)
    return last - 2


def _copy_loans(src_ws, dst_ws) -> int:
    """Лист «Выданные кредиты» кредитного отдела → строки до «Итого» шаблона; итоги — формулами."""
    src_total = _find_row(src_ws, 6, "Итого", 3) or (src_ws.max_row + 1)
    rows = [[src_ws.cell(r, c).value for c in range(1, 11)] for r in range(3, src_total)]
    rows = [row for row in rows if any(v not in (None, "") for v in row)]
    total = _find_row(dst_ws, 6, "Итого", 3)
    if total is None:
        raise ValueError("В шаблоне формы 1 на листе кредитов нет строки «Итого»")
    total = _make_room(dst_ws, 3, total, len(rows), 10)
    for i, r in enumerate(range(3, total)):
        for c in range(1, 11):
            _set(dst_ws, r, c, rows[i][c - 1] if i < len(rows) else None)
    dst_ws.cell(total, 8).value = f"=SUM(H3:H{total - 1})"
    dst_ws.cell(total, 9).value = f"=SUM(I3:I{total - 1})"
    return len(rows)


def fill_form1(path: Path, treasury: Path, loans: Path, tb: TrialBalance, opening: dict[int, list[str]] | None,
               accepted: list[Deposit], closed: list[Deposit]) -> dict[str, int]:
    """Готовый ответ АБС по шаблону → листы 1, 2 (части отделов), 4 (вклады), «Итого активы», в понедельник —
    остатки на начало дня. Шаблон в АБС уходит как есть: пересохранённый Python-ом АБС не принимает."""
    wb = openpyxl.load_workbook(path)
    corr = _copy_correspondent(_sheet(openpyxl.load_workbook(treasury), SHEET_COR, 0), _sheet(wb, SHEET_COR, 0))
    count = _copy_loans(_sheet(openpyxl.load_workbook(loans), SHEET_LOANS, 1), _sheet(wb, SHEET_LOANS, 1))
    liq = _sheet(wb, SHEET_LIQ, 4)
    row = _find_row(liq, 1, "Итого активы") or 12
    liq.cell(row, 2).value = f"={tb.total_assets:.2f}/1000"
    if opening:
        dep = _sheet(wb, SHEET_DEP, 2)
        for r, codes in opening.items():
            dep.cell(r, 2).value = round(sum(tb.incoming.get(g, 0.0) for g in codes), 2)
    _write_deposits(_sheet(wb, SHEET_ACC, 3), accepted, closed)
    wb.save(path)
    return {"correspondent_rows": corr, "loans": count}


_GROUP_FORMULA = re.compile(r"НацОстатокПассив\s*\(([^;)]*)")


def opening_groups(template: Path) -> dict[int, list[str]]:
    """Лист 3 шаблона: строка → балансовые группы формулы «Остаток на начало дня» (столбец B)."""
    ws = _sheet(openpyxl.load_workbook(template), SHEET_DEP, 2)
    result = {}
    for r in range(1, ws.max_row + 1):
        m = _GROUP_FORMULA.search(str(ws.cell(r, 2).value or ""))
        if m:
            result[r] = re.findall(r"\d{5}", m.group(1))
    return result


# ---------- форма 1, лист 4: принятые и закрытые срочные вклады ----------

@dataclass
class Deposit:
    account: str
    group: str
    currency: int
    amount: float  # в сомах за день по счёту
    name: str = ""
    rate: float | None = None  # доля (0.145)
    term: Any = None
    branch: str = ""
    note: str = ""


def deposit_moves(transactions: list[dict[str, Any]], som_amount: Callable[[dict[str, Any], str], float]
                  ) -> tuple[list[Deposit], list[Deposit]]:
    """(принятые, закрытые) по счетам 20203/20204 за день: суммы в сомах по счёту, пороги 1 млн / 500 тыс."""
    sums: dict[tuple[str, str], Deposit] = {}
    for t in transactions:
        if t.get("StatusID") not in (None, 1):
            continue
        cur = int((t.get("Currency") or {}).get("ID") or 417)
        for kind, group_key, acc_key in (("in", "CtBalanceGroup", "CreditAccount"), ("out", "DtBalanceGroup", "DebetAccount")):
            group = str(t.get(group_key) or "")
            if group not in DEPOSIT_GROUPS:
                continue
            account = str(t.get(acc_key) or "")
            amount = float(t.get("Summ") or 0) if cur == 417 else som_amount(t, account)
            item = sums.setdefault((kind, account), Deposit(account, group, cur, 0.0))
            item.amount = round(item.amount + amount, 2)
    order = {g: i for i, g in enumerate(DEPOSIT_GROUPS)}
    pick = lambda kind, limit: sorted((d for (k, _), d in sums.items() if k == kind and d.amount >= limit),  # noqa: E731
                                      key=lambda d: order[d.group])  # внутри группы — как в опердневнике
    return pick("in", ACCEPTED_MIN), pick("out", CLOSED_MIN)


def som_from_view(view: dict[str, Any], account: str) -> float:
    """Сумма в сомах по счёту из окна «Просмотр» проводки (AmountAffectedByRate)."""
    for side in ("OperationCredits", "OperationDebits"):
        for item in (view.get(side) or {}).get("Data") or []:
            if str(item.get("AccountNo") or "") == account:
                return float(item.get("AmountAffectedByRate") or 0)
    raise ValueError(f"В проводке нет суммы в сомах по счёту {account}")


def _parse_day(value: Any) -> date | None:
    try:
        return datetime.fromisoformat(str(value)[:19]).date() if value else None
    except ValueError:
        return None


def fill_card(dep: Deposit, card: dict[str, Any] | None, day: date, closed: bool) -> None:
    if not card:
        dep.note = "карточка депозита не найдена"
        return
    rate = card.get("InitialInterestRate")
    dep.rate = round(float(rate) / 100, 6) if rate not in (None, "") else None
    dep.term = card.get("Period")
    dep.branch = str(card.get("BranchName") or card.get("OfficeName") or "")
    if closed:
        end = _parse_day(card.get("EndDate"))
        dep.note = "по сроку" if end and end <= day else "досрочно"


def _write_deposits(ws, accepted: list[Deposit], closed: list[Deposit]) -> None:
    head1 = _find_row(ws, 1, "Наименование клиента")
    total1 = _find_row(ws, 1, "Общий итог", (head1 or 1) + 1)
    if not head1 or not total1:
        raise ValueError("На листе 4 шаблона нет таблицы принятых вкладов")
    total1 = _write_block(ws, head1 + 1, total1, accepted, closed=False)
    head2 = _find_row(ws, 1, "Наименование клиента", total1 + 1)
    total2 = _find_row(ws, 1, "Общий итог", (head2 or total1) + 1)
    if not head2 or not total2:
        raise ValueError("На листе 4 шаблона нет таблицы закрытых вкладов")
    _write_block(ws, head2 + 1, total2, closed, closed=True)


def _write_block(ws, first: int, total: int, items: list[Deposit], closed: bool) -> int:
    width = 8 if closed else 7
    total = _make_room(ws, first, total, len(items), width)
    for i, r in enumerate(range(first, total)):
        d = items[i] if i < len(items) else None
        values = ([d.name, d.amount, d.rate, d.term, d.branch, CURRENCY_LABEL.get(d.currency, str(d.currency)),
                   RESIDENT[d.group]] + ([d.note] if closed else [])) if d else [None] * width
        for c, v in enumerate(values, start=1):
            _set(ws, r, c, v)
    last = total - 1
    ws.cell(total, 2).value = f"=SUM(B{first}:B{last})"
    ws.cell(total, 3).value = f"=IFERROR(SUMPRODUCT(C{first}:C{last},B{first}:B{last})/B{total},0)"
    ws.cell(total, 4).value = f"=IFERROR(AVERAGE(D{first}:D{last}),0)"
    return total


# ---------- форма 2 ----------

@dataclass
class K3Day:
    day: date
    vla: float
    kob: float
    ratio: float
    accounts: list[str]
    sums: list[float]


def read_k3(path: Path, day: date) -> K3Day:
    wb = openpyxl.load_workbook(path, data_only=True)
    main = wb.worksheets[0]
    row = None
    for r in range(1, main.max_row + 1):
        v = main.cell(r, 1).value
        if isinstance(v, datetime) and v.date() == day:
            row = r
            break
    if row is None:
        raise ValueError(f"В отчёте К3 нет строки за {day:%d.%m.%Y}")
    vla, kob, ratio = (_num(main.cell(row, c).value) for c in (2, 3, 4))
    detail = wb.worksheets[1]
    head = next((r for r in range(1, detail.max_row + 1) if str(detail.cell(r, 2).value or "").strip() == "10001"), None)
    drow = next((r for r in range(1, detail.max_row + 1)
                 if isinstance(detail.cell(r, 1).value, datetime) and detail.cell(r, 1).value.date() == day), None)
    if head is None or drow is None:
        raise ValueError("В отчёте К3 нет листа детализации по счетам")
    accounts, sums = [], []
    for c in range(2, detail.max_column + 1):
        code = detail.cell(head, c).value
        if code in (None, ""):
            continue
        accounts.append(str(code).strip())
        sums.append(_num(detail.cell(drow, c).value))
    return K3Day(day, vla, kob, ratio, accounts, sums)


def previous_form2(folder: Path, day: date) -> Path | None:
    """Последняя форма 2 этой же недели до дня (праздник пропущен — берём то, что было)."""
    monday = day - timedelta(days=day.weekday())
    best = None
    for p in folder.glob("Форма №2 за *.xlsx"):
        m = FORM2_NAME.match(p.name)
        if not m:
            continue
        d = date(2000 + int(m.group(3)), int(m.group(2)), int(m.group(1)))
        if monday <= d < day and (best is None or d > best[0]):
            best = (d, p)
    return best[1] if best else None


TOP_FIRST, TOP_ROWS, AVG_ROW, BLOCK_FIRST, BLOCK_STEP, BLOCKS = 3, 12, 15, 20, 9, 5


def _top_days(ws) -> list[tuple[date, float, float, float]]:
    days = []
    for r in range(TOP_FIRST, TOP_FIRST + TOP_ROWS):
        v = ws.cell(r, 2).value
        if isinstance(v, datetime) and ws.cell(r, 3).value not in (None, ""):
            days.append((v.date(), _num(ws.cell(r, 3).value), _num(ws.cell(r, 4).value), _num(ws.cell(r, 5).value)))
    return days


def _read_block(ws, index: int) -> K3Day | None:
    r = BLOCK_FIRST + BLOCK_STEP * index
    title = str(ws.cell(r, 3).value or "")
    m = re.search(r"(\d{2}\.\d{2}\.\d{4})", title)
    if not m:
        return None
    accounts, sums = [], []
    for row_codes, row_sums in ((r + 2, r + 3), (r + 5, r + 6)):
        for c in range(2, ws.max_column + 1):
            code = ws.cell(row_codes, c).value
            if code in (None, ""):
                continue
            accounts.append(str(code).strip())
            sums.append(_num(ws.cell(row_sums, c).value))
    return K3Day(datetime.strptime(m.group(1), "%d.%m.%Y").date(), 0, 0, 0, accounts, sums)


def build_form2(sample: Path, previous: Path | None, new_days: list[K3Day], out: Path) -> int:
    """Дни недели: из прошлой формы + новые; таблица сверху, «Ср.значение», расшифровка — блок на своём дне недели
    (пн — строка 20, вт — 29 … пт — 56; праздник — пустой блок). Вернуть число дней."""
    days: dict[date, tuple[float, float, float]] = {}
    blocks: dict[date, K3Day] = {}
    if previous:
        old = openpyxl.load_workbook(previous).worksheets[0]
        for d, vla, kob, ratio in _top_days(old):
            days[d] = (vla, kob, ratio)
        for i in range(BLOCKS):
            b = _read_block(old, i)
            if b:
                blocks[b.day] = b
    for k3 in new_days:
        days[k3.day] = (k3.vla, k3.kob, k3.ratio)
        blocks[k3.day] = k3
    order = sorted(days)[-BLOCKS:]
    by_weekday = {d.weekday(): blocks[d] for d in order if d in blocks and d.weekday() < BLOCKS}
    wb = openpyxl.load_workbook(sample)
    ws = wb.worksheets[0]
    date_format = ws.cell(TOP_FIRST, 2).number_format
    for i, r in enumerate(range(TOP_FIRST, TOP_FIRST + TOP_ROWS)):
        for c in (2, 3, 4, 5):
            ws.cell(r, c).value = None
        if i < len(order):
            vla, kob, ratio = days[order[i]]
            ws.cell(r, 2).value = datetime.combine(order[i], datetime.min.time())
            ws.cell(r, 2).number_format = date_format
            ws.cell(r, 3).value, ws.cell(r, 4).value, ws.cell(r, 5).value = vla, kob, ratio
    last = TOP_FIRST + len(order) - 1
    for c, col in ((3, "C"), (4, "D"), (5, "E")):
        ws.cell(AVG_ROW, c).value = f"=AVERAGE({col}{TOP_FIRST}:{col}{last})"
    for i in range(BLOCKS):
        r = BLOCK_FIRST + BLOCK_STEP * i
        for rr in range(r, r + 7):
            for c in range(1, ws.max_column + 1):
                if not isinstance(ws.cell(rr, c), MergedCell):
                    ws.cell(rr, c).value = None
        b = by_weekday.get(i)
        if b is None:
            continue
        assets = [(a, s) for a, s in zip(b.accounts, b.sums) if a.startswith("1")]
        debts = [(a, s) for a, s in zip(b.accounts, b.sums) if not a.startswith("1")]
        ws.cell(r, 1).value = WEEKDAYS[b.day.weekday()]
        ws.cell(r, 3).value = f"{b.day:%d.%m.%Y} год"
        ws.cell(r + 1, 1).value = "Ликвидные активы"
        ws.cell(r + 4, 1).value = "Краткосрочная обязательство"
        for codes_row, items in ((r + 2, assets), (r + 5, debts)):
            ws.cell(codes_row, 1).value, ws.cell(codes_row + 1, 1).value = "счет", "сумма"
            for j, (code, value) in enumerate(items, start=2):
                ws.cell(codes_row, j).value = code
                ws.cell(codes_row + 1, j).value = value
    wb.save(out)
    return len(order)


def prune_form2(folder: Path, keep_days: int = 14) -> None:
    border = datetime.now().timestamp() - keep_days * 86400
    for p in folder.glob("Форма №2 за *.xlsx"):
        try:
            if p.stat().st_mtime < border:
                p.unlink()
        except OSError:
            pass
