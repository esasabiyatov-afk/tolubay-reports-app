"""Сборка отчёта «Пассив» за день: данные из АБС и файла «ву» → лист за день в книге месяца."""
from __future__ import annotations

import os
from datetime import datetime, timedelta
from pathlib import Path
from typing import Any, Callable

from .passive import (
    balances_from_xls,
    cash_block,
    cash_lines,
    clearing_blocks,
    memorial_order_count,
    read_vu,
    rko_counts,
    top_requests,
)
from .passive_settings import resolve_paths
from .passive_safe import ensure_free, has_day_sheet, safe_write

MONTHS = ("январь", "февраль", "март", "апрель", "май", "июнь", "июль", "август", "сентябрь", "октябрь", "ноябрь", "декабрь")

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
    settings: dict[str, Any],
    app_dir: Path,
    skip_vu: bool = False,
    overwrite: bool = False,
) -> dict[str, Any]:
    """Формирует лист за день по настройкам. memorial_fields(user_id, day_text) → поля формы мемориального ордера."""
    day = datetime.strptime(day_text, "%d.%m.%Y")
    rules = settings["rules"]
    paths = resolve_paths(settings, app_dir)
    work_dir, backup_dir = Path(paths["work_dir"]), Path(paths["backup_dir"])
    work_dir.mkdir(parents=True, exist_ok=True)

    vu_path = Path(paths["vu_dir"]) / paths["vu_file"].format(date=day_text)
    if not skip_vu and not vu_path.is_file():
        raise ValueError(f"Нет файла «{vu_path.name}» в {vu_path.parent}. Его присылает другой отдел (или поменяйте путь в настройках).")
    book = Path(paths["books_dir"]) / paths["book_file"].format(month=MONTHS[day.month - 1])
    if not book.is_file():
        raise ValueError(f"Нет книги {book}. Проверьте папку и имя книги в настройках.")
    ensure_free(book)  # книга открыта в Excel — сказать сразу, а не после минуты скачивания
    if not overwrite and has_day_sheet(book, day.date()):
        return {"confirm": f"Лист за {day_text} уже есть в книге «{book.name}». Перезаписать его данные? "
                           "(Остальные листы не трогаются, перед записью делается резервная копия.)"}

    data: dict[str, Any] = {} if skip_vu else {"block1": read_vu(str(vu_path), rules["vu_threshold"])}  # skip_vu — только для тестов

    osv = client.execute_report(
        "TurnoverBalanceSheetByAccountsReport",
        {
            "Branch.All": "True", "Branch.Value": rules["branch_id"], "Office.All": "False", "Office.Value": rules["office_id"],
            "Currency.All": "False", "Currency.Value": rules["currency_id"],
            "BalanceGroups.Value": ",".join(rules["client_groups"]),
            "AccountGroups.Value": "", "IncludeFinalTurnovers.Value": "false", "IncludeSummariesByAllAccounts.Value": "",
            "DisplayCalculationsInNationalCurrency.Value": "false",
            "Period.StartDate": day_text, "Period.EndDate": day_text, "Value": "XLS",
        },
        work_dir,
        fallback_name="osv",
    )
    data["balances"] = balances_from_xls(str(osv.path), rules)

    items = client.list_clearing_gross(day_text)
    blocks = clearing_blocks(items, rules)
    data["incoming"], data["outgoing"] = blocks["incoming"], blocks["outgoing"]
    data["unclear"] = [{"name": u["name"], "amount": u["amount"]} for u in blocks["unclear"]]
    data["requests"] = top_requests(blocks["incoming"], rules["requests_top"])  # клиент снимет завтра
    data["internal"] = []  # внутренние проплаты вписывает человек в готовый лист; здесь только очищаем вчерашние

    cash_fields = {
        "FileFormat.Value": "", "Branch.All": "False", "Branch.Value": rules["branch_id"], "Office.All": "False",
        "Office.Value": rules["office_id"], "User.All": "True", "Currency.All": "False",
        "Currency.Value": rules["currency_id"], "ReportDate.Date": day_text, "Value": "XLS",
    }
    cash_in = cash_lines(str(client.execute_report("CashIncomeJournalReport", cash_fields, work_dir, fallback_name="cash_in").path), rules)
    cash_out = cash_lines(str(client.execute_report("CashWithdrawalJournalReport", cash_fields, work_dir, fallback_name="cash_out").path), rules)
    rko_names = [person["name"] for person in settings["rko"]]
    data["cash_in"], data["cash_out"] = cash_block(cash_in, rko_names, rules), cash_block(cash_out, rko_names, rules)

    rko = rko_counts(items, cash_in + cash_out, rko_names, rules)
    users = {user.name: user.user_id for user in client.list_memorial_order_users(rules["branch_id"])}
    oka: dict[str, int] = {}
    for person in settings["oka"]:
        if person["name"] not in users:
            raise ValueError(f"Сотрудника ОКА «{person['name']}» нет в списке АБС (проверьте настройки)")
        report = client.execute_report(
            memorial_action, memorial_fields(users[person["name"]], day_text), work_dir, fallback_name="mo_" + person["name"]
        )
        oka[person["name"]] = memorial_order_count(str(report.path))
    data["employees"] = {
        "rko": [{"label": person["label"], "count": rko[person["name"]]} for person in settings["rko"]],
        "oka": [{"label": person["label"], "count": oka[person["name"]]} for person in settings["oka"]],
    }

    # курсы и доходы: отчёт по шаблону вал.xlsx (см. income_cells)
    data["cells"] = income_cells(client, Path(paths["rates_template"]), day, work_dir)

    sheet, notes, backup = safe_write(book, day.date(), data, work_dir, backup_dir)
    if rules.get("open_after", True):
        try:
            os.startfile(book)  # noqa: S606 — открыть готовую книгу в Excel на новом листе
        except OSError as exc:
            notes.append(f"Книга записана, но не открылась автоматически: {exc}")
    return {
        "file": str(book),
        "sheet": sheet,
        "backup": backup,
        "rows": {key: len(value) for key, value in data.items() if isinstance(value, list)},
        "counts": {item["label"]: item["count"] for kind in data["employees"].values() for item in kind},
        "requests": [row["name"] for row in data["requests"]],
        "notes": notes,
    }
