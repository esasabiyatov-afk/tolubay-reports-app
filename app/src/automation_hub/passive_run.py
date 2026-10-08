"""Сборка отчёта «Пассив» за день: данные из АБС и файла «ву» → лист за день в книге месяца."""
from __future__ import annotations

import os
import re
import time
from datetime import datetime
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
from .passive_safe import copy_to_book, create_month_book, ensure_free, has_day_sheet, safe_write

MONTHS = ("январь", "февраль", "март", "апрель", "май", "июнь", "июль", "август", "сентябрь", "октябрь", "ноябрь", "декабрь")

def book_path(paths: dict[str, str], year: int, month: int) -> Path:
    """Книга месяца. Год в имени папки (Actpass_2026) подставляется по дате: в январе — Actpass_2027."""
    folder = Path(paths["books_dir"])
    folder = folder.with_name(re.sub(r"20\d\d", str(year), folder.name))
    return folder / paths["book_file"].format(month=MONTHS[month - 1])


def find_book(folder: Path, name: str) -> Path | None:
    """Книга по имени без учёта лишних пробелов и регистра: «Actpass  октябрь.xlsx», «Actpass  июль .xlsx»."""
    def norm(text: str) -> str:
        return " ".join(re.sub(r"\s*\.xlsx$", ".xlsx", text, flags=re.I).split()).casefold()

    wanted = norm(name)
    return next((p for p in folder.glob("*.xlsx") if not p.name.startswith("~") and norm(p.name) == wanted), None)


def income_cells(client: Any, template: Path, day: datetime, work_dir: Path) -> dict[str, float]:
    """Курсы (D1:F1) и доходы за обнал./п\\п/сейфы (I95..I105) — как есть из отчёта по шаблону вал.xlsx на дату листа.

    Ничего не пересчитываем: формулы (с начала месяца/года по дату отчёта) задаёт сам шаблон.
    """
    import openpyxl

    if not template.is_file():
        raise ValueError(f"Нет шаблона {template}. Укажите его в настройках («Шаблон курсов и доходов»).")
    path = client.generate_template_report(template, day.strftime("%d.%m.%Y"), work_dir).path
    book = openpyxl.load_workbook(path, data_only=True)
    sheet = book.worksheets[0]
    cells: dict[str, float] = {}
    for source, target in (("B2", "D1"), ("C2", "E1"), ("D2", "F1"), ("B3", "I95"), ("B5", "I97"),
                           ("B7", "I99"), ("B9", "I101"), ("B11", "I103"), ("B13", "I105")):
        try:
            cells[target] = float(sheet[source].value)
        except (TypeError, ValueError):
            cells[target] = 0.0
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
    started = last = time.monotonic()

    def step(name: str) -> None:  # время шагов — в app.log, чтобы видеть, что медленно на конкретном ПК
        nonlocal last
        now = time.monotonic()
        print(f"[Пассив {day_text}] {name}: {now - last:.1f} с (всего {now - started:.1f} с)", flush=True)
        last = now

    day = datetime.strptime(day_text, "%d.%m.%Y")
    rules = settings["rules"]
    paths = resolve_paths(settings, app_dir)
    work_dir, backup_dir = Path(paths["work_dir"]), Path(paths["backup_dir"])
    work_dir.mkdir(parents=True, exist_ok=True)
    for old in work_dir.iterdir():  # скачанные отчёты нужны только во время сборки — старше суток удаляем
        try:
            if old.is_file() and time.time() - old.stat().st_mtime > 86400:
                old.unlink()
        except OSError:
            pass

    vu_path = Path(paths["vu_dir"]) / paths["vu_file"].format(date=day_text)
    if not skip_vu and not vu_path.is_file():
        raise ValueError(f"Нет файла «{vu_path.name}» в {vu_path.parent}. Его присылает другой отдел (или поменяйте путь в настройках).")
    book = book_path(paths, day.year, day.month)
    if not book.is_file():  # новый месяц: книга — копия прошлого месяца, где оставлен только последний лист
        prev = book_path(paths, day.year - (day.month == 1), (day.month - 2) % 12 + 1)
        if not prev.is_file():
            raise ValueError(f"Нет книги {book} и книги прошлого месяца {prev}. Проверьте папку и имя книги в настройках.")
        create_month_book(prev, book, work_dir)
        print(f"[Пассив {day_text}] создана книга {book} из {prev.name}", flush=True)
    ensure_free(book)  # книга открыта в Excel — сказать сразу, а не после минуты скачивания
    if not overwrite and has_day_sheet(book, day.date()):
        return {"confirm": f"Лист за {day_text} уже есть в книге «{book.name}». Перезаписать его данные? "
                           "(Остальные листы не трогаются, перед записью делается резервная копия.)"}

    data: dict[str, Any] = {} if skip_vu else {"block1": read_vu(str(vu_path), rules["vu_threshold"])}  # skip_vu — только для тестов
    step("проверка книги и файл «ву»")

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
    step("остатки (ведомость АБС)")

    items = client.list_clearing_gross(day_text)
    blocks = clearing_blocks(items, rules)
    data["incoming"], data["outgoing"] = blocks["incoming"], blocks["outgoing"]
    data["unclear"] = [{"name": u["name"], "amount": u["amount"]} for u in blocks["unclear"]]
    data["requests"] = top_requests(blocks["incoming"], rules["requests_top"])  # клиент снимет завтра
    data["internal"] = []  # внутренние проплаты вписывает человек в готовый лист; здесь только очищаем вчерашние
    step("клиринг/гросс")

    cash_fields = {
        "FileFormat.Value": "", "Branch.All": "False", "Branch.Value": rules["branch_id"], "Office.All": "False",
        "Office.Value": rules["office_id"], "User.All": "True", "Currency.All": "False",
        "Currency.Value": rules["currency_id"], "ReportDate.Date": day_text, "Value": "XLS",
    }
    cash_in = cash_lines(str(client.execute_report("CashIncomeJournalReport", cash_fields, work_dir, fallback_name="cash_in").path), rules)
    cash_out = cash_lines(str(client.execute_report("CashWithdrawalJournalReport", cash_fields, work_dir, fallback_name="cash_out").path), rules)
    rko_names = [person["name"] for person in settings["rko"]]
    data["cash_in"], data["cash_out"] = cash_block(cash_in, rko_names, rules), cash_block(cash_out, rko_names, rules)
    step("кассовые журналы")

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
    step("мемориальные ордера ОКА")
    data["employees"] = {
        "rko": [{"label": person["label"], "count": rko[person["name"]]} for person in settings["rko"]],
        "oka": [{"label": person["label"], "count": oka[person["name"]]} for person in settings["oka"]],
    }

    # курсы и доходы: отчёт по шаблону вал.xlsx (см. income_cells)
    data["cells"] = income_cells(client, Path(paths["rates_template"]), day, work_dir)
    step("курсы и доходы (шаблон)")

    sheet, notes, backup = safe_write(book, day.date(), data, work_dir, backup_dir, writer=rules.get("writer", "python"))
    step("запись книги")
    if paths.get("actpass_file"):
        actpass_name = str(paths["actpass_file"]).format(month=MONTHS[day.month - 1])
        actpass = find_book(book.parent, actpass_name)
        if actpass is None:
            notes.append(f"Книги «{actpass_name}» нет в папке — лист в Actpass не скопирован.")
        else:
            try:
                copy_to_book(book, sheet, actpass, work_dir, backup_dir)
                notes.append(f"Лист скопирован в «{actpass.name}».")
            except Exception as exc:  # noqa: BLE001 — пассив уже записан; про Actpass только предупреждаем
                notes.append(f"Лист в «{actpass.name}» не скопирован: {exc}")
        step("копия в Actpass")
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
