"""Сборка отчёта «Пассив» за день: данные из АБС и файла «ву» → лист за день в книге месяца."""
from __future__ import annotations

import shutil
from datetime import datetime, timedelta
from pathlib import Path
from typing import Any, Callable

from .passive import (
    OKA_EMPLOYEES,
    RKO_EMPLOYEES,
    balances_from_xls,
    cash_block,
    cash_lines,
    clearing_blocks,
    memorial_order_count,
    rko_counts,
    read_vu,
)
from .passive_xlsx import write_day_sheet

MONTHS = ("январь", "февраль", "март", "апрель", "май", "июнь", "июль", "август", "сентябрь", "октябрь", "ноябрь", "декабрь")
# подписи сотрудников в колонке M листа
SHEET_LABELS = {
    "Дуйшенбекова": "Дуйшенбекова М.Д.",
    "Шамшиева": "Шамшиева Ы.А.",
    "Жанырбек": "Жанырбек у Э.",
    "Карабаева Жыпаргуль": "Карабаева Ж.",
    "Жолдошбекова Гумушкан": "Жолдошбекова Г.А",
    "Бекбаева Залина": "Бекбаева З",
}


def workbook_name(day: datetime) -> str:
    return f"пассив {MONTHS[day.month - 1]}.xlsx"


def parse_manual(text: str) -> list[dict[str, Any]]:
    """Строки «Название; сумма» (или через табуляцию) → [{name, amount}]."""
    rows: list[dict[str, Any]] = []
    for line in str(text or "").splitlines():
        line = line.strip()
        if not line:
            continue
        for separator in (";", "\t", "|"):
            if separator in line:
                name, _, amount = line.rpartition(separator)
                break
        else:
            raise ValueError(f"Строка «{line}»: нужен формат «Название; сумма»")
        try:
            value = float(amount.replace(" ", "").replace(" ", "").replace(",", "."))
        except ValueError as exc:
            raise ValueError(f"Строка «{line}»: сумма не число") from exc
        rows.append({"name": name.strip(), "amount": value})
    return rows


def income_cells(client: Any, template: Path, day: datetime, work_dir: Path) -> dict[str, float]:
    """Значения ячеек D1:F1 (курсы) и I95..I105 (доходы за обнал./п\\п/сейфы) на дату листа.

    Курсы и «с 01.01» — отчёт по шаблону вал.xlsx на дату листа; «с начала месяца» — разница
    «с 01.01» на дату листа и на последний день прошлого месяца (не зависит от банковского дня АБС).
    """
    import openpyxl

    if not template.is_file():
        raise ValueError(f"Нет шаблона {template}")

    def report(on: datetime) -> Any:
        path = client.generate_template_report(template, on.strftime("%d.%m.%Y"), work_dir).path
        return openpyxl.load_workbook(path, data_only=True).worksheets[0]

    def number(sheet: Any, cell: str) -> float:
        try:
            return float(sheet[cell].value)
        except (TypeError, ValueError):
            return 0.0

    today = report(day)
    month_start_minus_one = report(day.replace(day=1) - timedelta(days=1))
    cells = {"D1": number(today, "B2"), "E1": number(today, "C2"), "F1": number(today, "D2")}
    # (строка «с начала года» шаблона, ячейка листа «с начала месяца», ячейка листа «с 01.01»)
    for source, month_target, year_target in (("B5", "I95", "I97"), ("B9", "I99", "I101"), ("B13", "I103", "I105")):
        year_now = number(today, source)
        cells[year_target] = year_now
        cells[month_target] = round(year_now - number(month_start_minus_one, source), 2)
    return cells


def run_passive(
    *,
    client: Any,
    day_text: str,
    memorial_fields: Callable[[str, str], dict[str, str]],
    memorial_action: str,
    work_dir: Path,
    vu_dir: Path,
    target_dir: Path,
    backup_dir: Path,
    rates_template: Path,
    skip_vu: bool = False,
    manual: dict[str, list[dict[str, Any]]] | None = None,
) -> dict[str, Any]:
    """Формирует лист за день. memorial_fields(user_id, day_text) → поля формы мемориального ордера."""
    day = datetime.strptime(day_text, "%d.%m.%Y")
    manual = manual or {}
    work_dir.mkdir(parents=True, exist_ok=True)

    vu_path = vu_dir / f"ву {day_text}.xlsx"
    if not skip_vu and not vu_path.is_file():
        raise ValueError(f"Нет файла «{vu_path.name}» в {vu_dir}. Его присылает другой отдел.")
    book = target_dir / workbook_name(day)
    if not book.is_file():
        raise ValueError(f"Нет книги {book}")

    data: dict[str, Any] = {} if skip_vu else {"block1": read_vu(str(vu_path))}  # skip_vu — только для тестов на прошлых днях

    osv = client.execute_report(
        "TurnoverBalanceSheetByAccountsReport",
        {
            "Branch.All": "True", "Branch.Value": "5", "Office.All": "False", "Office.Value": "19",
            "Currency.All": "False", "Currency.Value": "417", "BalanceGroups.Value": "20002,20003,20004,20507",
            "AccountGroups.Value": "", "IncludeFinalTurnovers.Value": "false", "IncludeSummariesByAllAccounts.Value": "",
            "DisplayCalculationsInNationalCurrency.Value": "false",
            "Period.StartDate": day_text, "Period.EndDate": day_text, "Value": "XLS",
        },
        work_dir,
        fallback_name="osv",
    )
    data["balances"] = balances_from_xls(str(osv.path))

    items = client.list_clearing_gross(day_text)
    blocks = clearing_blocks(items)
    data["incoming"], data["outgoing"] = blocks["incoming"], blocks["outgoing"]
    data["unclear"] = [{"name": u["name"], "amount": u["amount"]} for u in blocks["unclear"]]

    cash_fields = {
        "FileFormat.Value": "", "Branch.All": "False", "Branch.Value": "5", "Office.All": "False", "Office.Value": "19",
        "User.All": "True", "Currency.All": "False", "Currency.Value": "417", "ReportDate.Date": day_text, "Value": "XLS",
    }
    cash_in = cash_lines(str(client.execute_report("CashIncomeJournalReport", cash_fields, work_dir, fallback_name="cash_in").path))
    cash_out = cash_lines(str(client.execute_report("CashWithdrawalJournalReport", cash_fields, work_dir, fallback_name="cash_out").path))
    data["cash_in"], data["cash_out"] = cash_block(cash_in), cash_block(cash_out)

    counts = rko_counts(items, cash_in + cash_out)
    users = {user.name: user.user_id for user in client.list_memorial_order_users("5")}
    counts_by_label: dict[str, int] = {SHEET_LABELS[name]: value for name, value in counts.items()}
    for name in OKA_EMPLOYEES:
        if name not in users:
            raise ValueError(f"Сотрудника ОКА «{name}» нет в списке АБС")
        report = client.execute_report(
            memorial_action, memorial_fields(users[name], day_text), work_dir, fallback_name=f"mo_{name}"
        )
        counts_by_label[SHEET_LABELS[name]] = memorial_order_count(str(report.path))
    data["counts"] = counts_by_label


    # курсы и доходы: отчёт по шаблону вал.xlsx. Курсы и «с 01.01» — на дату листа; «с начала месяца» — разница
    # «с 01.01» на дату листа и на последний день прошлого месяца (не зависит от банковского дня АБС и перехода дня)
    data["cells"] = income_cells(client, rates_template, day, work_dir)
    data["requests"] = manual.get("requests", [])
    data["internal"] = manual.get("internal", [])

    backup_dir.mkdir(parents=True, exist_ok=True)
    shutil.copy2(book, backup_dir / f"{book.stem}-{datetime.now():%Y%m%d-%H%M%S}.xlsx")
    sheet, missing = write_day_sheet(book, day.date(), data)
    return {
        "file": str(book),
        "sheet": sheet,
        "rows": {key: len(value) for key, value in data.items() if isinstance(value, list)},
        "counts": counts_by_label,
        "rko_employees": list(RKO_EMPLOYEES),
        "missing_labels": missing,
    }








