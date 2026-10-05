"""Сборка отчёта «Пассив» за день: данные из АБС и файла «ву» → лист за день в книге месяца."""
from __future__ import annotations

import re
import shutil
from datetime import datetime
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


def bank_day(client: Any) -> datetime:
    """Текущий банковский день АБС (из шапки страницы): после закрытия дня это уже следующий рабочий день."""
    from .tolubay import CLEARING_GROSS_JOURNAL

    page = re.sub(r"<[^>]+>", " ", client._get_text(CLEARING_GROSS_JOURNAL))
    match = re.search(r"анковск\w+\s+день[^0-9]{0,80}(\d{2}\.\d{2}\.\d{4})", page)
    if not match:
        raise ValueError("Не удалось прочитать банковский день из шапки АБС")
    return datetime.strptime(match.group(1), "%d.%m.%Y")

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
    manual: dict[str, list[dict[str, Any]]] | None = None,
) -> dict[str, Any]:
    """Формирует лист за день. memorial_fields(user_id, day_text) → поля формы мемориального ордера."""
    day = datetime.strptime(day_text, "%d.%m.%Y")
    manual = manual or {}
    work_dir.mkdir(parents=True, exist_ok=True)

    vu_path = vu_dir / f"ву {day_text}.xlsx"
    if not vu_path.is_file():
        raise ValueError(f"Нет файла «{vu_path.name}» в {vu_dir}. Его присылает другой отдел.")
    book = target_dir / workbook_name(day)
    if not book.is_file():
        raise ValueError(f"Нет книги {book}")

    data: dict[str, Any] = {"block1": read_vu(str(vu_path))}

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


    # курсы НБКР и доходы за обналичивание/п\п/сейфы: отчёт по шаблону вал.xlsx с сегодняшней датой (после перехода дня)
    if not rates_template.is_file():
        raise ValueError(f"Нет шаблона {rates_template}")
    import openpyxl

    current_day = bank_day(client)  # лист делают вечером после закрытия дня: в АБС уже следующий рабочий день
    warning = ""
    if current_day <= day:
        warning = f"Банковский день в АБС ещё {current_day:%d.%m.%Y}: день не закрыт, курсы и доходы (шаблон вал.xlsx) будут за прошлый период."
    rates_sheet = openpyxl.load_workbook(
        client.generate_template_report(rates_template, day_text, work_dir).path, data_only=True
    ).worksheets[0]  # курсы НБКР — на дату самого листа
    income_sheet = openpyxl.load_workbook(
        client.generate_template_report(rates_template, current_day.strftime("%d.%m.%Y"), work_dir).path, data_only=True
    ).worksheets[0]  # доходы «до предыдущего дня» — отчёт на банковский день после закрытия

    def number(sheet: Any, cell: str) -> float:
        value = sheet[cell].value
        try:
            return float(value)
        except (TypeError, ValueError):
            return 0.0

    cells: dict[str, float] = {
        "D1": number(rates_sheet, "B2"), "E1": number(rates_sheet, "C2"), "F1": number(rates_sheet, "D2"),
        "I95": number(income_sheet, "B3"), "I97": number(income_sheet, "B5"), "I99": number(income_sheet, "B7"),
        "I101": number(income_sheet, "B9"), "I103": number(income_sheet, "B11"), "I105": number(income_sheet, "B13"),
    }
    data["cells"] = cells
    data["requests"] = manual.get("requests", [])
    data["internal"] = manual.get("internal", [])

    backup_dir.mkdir(parents=True, exist_ok=True)
    shutil.copy2(book, backup_dir / f"{book.stem}-{datetime.now():%Y%m%d-%H%M%S}.xlsx")
    sheet = write_day_sheet(book, day.date(), data)
    return {
        "file": str(book),
        "sheet": sheet,
        "rows": {key: len(value) for key, value in data.items() if isinstance(value, list)},
        "counts": counts_by_label,
        "rko_employees": list(RKO_EMPLOYEES),
        "warning": warning,
        "template_date": current_day.strftime("%d.%m.%Y"),
    }




