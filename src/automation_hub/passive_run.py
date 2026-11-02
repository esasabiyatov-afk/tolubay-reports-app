"""Сборка отчёта «Пассив» за день: данные из АБС и файла «ву» → лист за день в книге месяца."""
from __future__ import annotations

import os
import re
import time
from datetime import datetime, timedelta
from pathlib import Path
from typing import Any, Callable

from .passive import (
    balances_from_xls,
    cash_block,
    cash_lines,
    clearing_blocks,
    internal_name,
    internal_transfers,
    memorial_order_count,
    read_vu,
    rko_counts,
    top_requests,
)
from .passive_settings import resolve_paths
from .passive_safe import copy_to_book, create_month_book, ensure_free, has_day_sheet, safe_write

MONTHS = ("январь", "февраль", "март", "апрель", "май", "июнь", "июль", "август", "сентябрь", "октябрь", "ноябрь", "декабрь")

INTERNAL_ROWS = 20  # в листе под внутренние проплаты строки 91–110
REQUESTS_DATE_CELL = "I1"  # дата в заголовке «Заявки на …»


def next_workday(day: datetime) -> datetime:
    """Следующий рабочий день (пн–пт): после пятницы — понедельник."""
    day += timedelta(days=1)
    while day.weekday() >= 5:
        day += timedelta(days=1)
    return day


def internal_rows(client: Any, day_text: str, rules: dict[str, Any], work_dir: Path, notes: list[str]) -> list[dict[str, Any]]:
    """Внутренние проплаты: в строке р/с (client_groups) и счета банка (bank_groups) — «А на Б»; если вторая сторона
    физ. лицо — только «А»; одинаковые строки суммируются. Переводы клиента на свой же счёт не берём."""
    found = internal_transfers(client.day_transactions(day_text), rules)
    if not found:
        return []
    rs, bank = set(rules["client_groups"]), tuple(rules["bank_groups"])
    # пишем владельцев счетов (как в поиске клиента по счёту), а не названия счетов: 80303/11501 → «ЗАО АКБ Толубай»
    accounts = list(dict.fromkeys(a for t in found for a in (t["debit"], t["credit"])))
    owners = dict(zip(accounts, client.parallel([lambda c, a=a: c.account_owner(a) for a in accounts])))
    names = {a: o[1] for a, o in owners.items() if o}
    # 23.10.2026 заказчик: закрытие счетов — перевод остатка на «Невостребованные расч.счета» банка (20002/20003/20004) —
    # не внутренняя проплата. Название счёта смотрим только у счетов банка из групп клиентов.
    unclaimed_check = [a for a in accounts if names.get(a) == rules["head_office"] and not a[3:8].startswith(bank)]
    infos = client.parallel([lambda c, a=a: c.account_info(a) for a in unclaimed_check]) if unclaimed_check else []
    unclaimed = {a for a, info in zip(unclaimed_check, infos)
                 if any(part in str(i.get("AccountName") or "") for i in info for part in rules["exclude_balance_names"])}
    shown = lambda account: account[3:8] in rs or bool(bank and account[3:8].startswith(bank))  # noqa: E731 — физ. лицо не пишем
    totals: dict[tuple[str, str], dict[str, Any]] = {}  # (строка, направление) → сумма; порядок — по первому появлению
    for t in found:
        debit, credit = t["debit"], t["credit"]
        if debit in unclaimed or credit in unclaimed:
            continue
        if owners[debit] and owners[credit] and owners[debit][0] == owners[credit][0]:
            continue  # тот же клиент: открытие/пополнение своего же счёта — не внутренняя проплата
        from_rs, to_rs = shown(debit), shown(credit)
        sender, receiver = internal_name(debit, names, rules), internal_name(credit, names, rules)
        label = f"{sender} на {receiver}" if from_rs and to_rs else sender if from_rs else receiver
        direction = "rs" if from_rs and to_rs else "out" if from_rs else "in"
        totals.setdefault((label, direction), {"name": label, "amount": 0.0})["amount"] += t["amount"]
    rows = [{"name": row["name"], "amount": round(row["amount"], 2)} for row in totals.values()]
    if len(rows) > INTERNAL_ROWS:  # не влезают — оставляем крупные, остальное в замечание
        rows.sort(key=lambda r: -r["amount"])
        notes.append(f"Внутренних проплат {len(rows)}, в лист поместились {INTERNAL_ROWS} крупнейших — "
                     f"остальные {len(rows) - INTERNAL_ROWS} впишите вручную.")
        rows = rows[:INTERNAL_ROWS]
    return rows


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


PDF_SCRIPT = Path(__file__).with_name("passive_pdf.ps1")
PDF_TIMEOUT = 90  # секунд; окна Office («Активируйте Office» и т.п.) закрываются сами (excel_run)


def print_sheet(book: Path, sheet: str, printer: str, work_dir: Path) -> None:
    """Печать листа без открытия книги (просьба заказчика 15.10.2026): копия книги → Excel без окна сам печатает лист
    на принтер с параметрами страницы листа — как «Файл → Печать» в Excel (16.10.2026: через PDF-картинку поля и
    масштаб выходили другими). Книга на R: не занимается."""
    import shutil
    import subprocess

    from .excel_run import run_excel
    from .statements import printers

    printer = printer or printers()["default"]
    work = work_dir / f"print-{time.time_ns()}"
    work.mkdir(parents=True)
    try:
        copy = work / "book.xlsx"
        shutil.copy2(book, copy)
        # окно активации Office сбило Excel до печати — запускаем заново (до 3 раз); после «PRINTING» не повторяем,
        # чтобы лист не вышел дважды (GO-OKA 02.11.2026)
        for attempt in range(3):
            if attempt:
                time.sleep(2)
            try:
                done, closed = run_excel([str(PDF_SCRIPT), "-Book", str(copy), "-Sheet", sheet, "-Printer", printer],
                                         PDF_TIMEOUT)
            except subprocess.TimeoutExpired as exc:
                raise ValueError(f"Excel не ответил за {PDF_TIMEOUT} с") from exc
            if not done.returncode or "PRINTING" in done.stdout:
                break
        if done.returncode or "OK" not in done.stdout:
            office = f" Office показывал окно «{'», «'.join(closed)}» — похоже, Office не активирован." if closed else ""
            raise ValueError(f"Excel не напечатал лист: {(done.stderr or done.stdout).strip()[:300]}{office}")
    finally:
        shutil.rmtree(work, ignore_errors=True)


def day_sheet_name(book: Path, day: datetime) -> str:
    """Имя листа дня в книге (бывает с пробелом в конце)."""
    import openpyxl

    wanted = day.strftime("%d%m%Y")
    names = openpyxl.load_workbook(book, read_only=True).sheetnames
    found = next((n for n in names if n.strip() == wanted), None)
    if found is None:
        raise ValueError(f"В книге «{book.name}» нет листа за {day:%d.%m.%Y} — сначала сформируйте Пассив.")
    return found


def print_passive(day_text: str, settings: dict[str, Any], app_dir: Path, printer: str) -> dict[str, Any]:
    """Печать уже готового листа за день, без формирования и без открытия книги."""
    day = datetime.strptime(day_text, "%d.%m.%Y")
    paths = resolve_paths(settings, app_dir)
    book = book_path(paths, day.year, day.month)
    if not book.is_file():
        raise ValueError(f"Нет книги {book}")
    sheet = day_sheet_name(book, day)
    work_dir = Path(paths["work_dir"])
    work_dir.mkdir(parents=True, exist_ok=True)
    print_sheet(book, sheet, printer, work_dir)
    return {"file": str(book), "sheet": sheet}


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
    printer: str = "",
) -> dict[str, Any]:
    """Формирует лист за день по настройкам. memorial_fields(user_id, day_text) → поля формы мемориального ордера.
    printer — сразу напечатать лист на этот принтер, книгу не открывать."""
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
    for old in work_dir.rglob("*"):  # скачанные отчёты нужны только во время сборки — старше суток удаляем
        try:
            if old.is_file() and time.time() - old.stat().st_mtime > 86400:
                old.unlink()
        except OSError:
            pass

    vu_path = Path(paths["vu_dir"]) / paths["vu_file"].format(date=day_text)
    if not skip_vu and not vu_path.is_file():  # «ву» ещё не закинули — можно собрать без него, но сначала спросить
        return {"confirm_vu": f"Нет файла «{vu_path.name}» в {vu_path.parent}.\n\nСформировать Пассив без «ву»? "
                              "Блок клиентов из «ву» (B4:F29) останется пустым — его можно дописать позже."}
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

    # без «ву» блок очищается, иначе в нём остались бы клиенты из листа-образца (прошлого дня)
    data: dict[str, Any] = {"block1": [] if skip_vu else read_vu(str(vu_path), rules["vu_threshold"])}
    step("проверка книги и файл «ву»")

    early_notes: list[str] = ["Сформировано без «ву»: блок клиентов из «ву» пустой."] if skip_vu else []  # замечания до записи книги
    data["internal"] = internal_rows(client, day_text, rules, work_dir, early_notes)
    step("внутренние проплаты (опердневник)")

    users = {user.name: user.user_id for user in client.list_memorial_order_users(rules["branch_id"])}
    for person in settings["oka"]:
        if person["name"] not in users:
            raise ValueError(f"Сотрудника ОКА «{person['name']}» нет в списке АБС (проверьте настройки)")
    osv_fields = {
        "Branch.All": "True", "Branch.Value": rules["branch_id"], "Office.All": "False", "Office.Value": rules["office_id"],
        "Currency.All": "False", "Currency.Value": rules["currency_id"],
        "BalanceGroups.Value": ",".join(rules["client_groups"]),
        "AccountGroups.Value": "", "IncludeFinalTurnovers.Value": "false", "IncludeSummariesByAllAccounts.Value": "",
        "DisplayCalculationsInNationalCurrency.Value": "false",
        "Period.StartDate": day_text, "Period.EndDate": day_text, "Value": "XLS",
    }
    cash_fields = {
        "FileFormat.Value": "", "Branch.All": "False", "Branch.Value": rules["branch_id"], "Office.All": "False",
        "Office.Value": rules["office_id"], "User.All": "True", "Currency.All": "False",
        "Currency.Value": rules["currency_id"], "ReportDate.Date": day_text, "Value": "XLS",
    }

    def report(action: str, fields: dict[str, str], folder: str) -> Callable[[Any], str]:
        # своя папка у каждого отчёта: одноимённые файлы (ордера разных сотрудников) не затирают друг друга
        return lambda c: str(c.execute_report(action, fields, work_dir / folder, fallback_name=folder).path)

    # отчёты АБС независимы — берём одновременно на нескольких сессиях (по очереди было ~9 с)
    tasks = [report("TurnoverBalanceSheetByAccountsReport", osv_fields, "osv"),
             lambda c: c.list_clearing_gross(day_text),
             report("CashIncomeJournalReport", cash_fields, "cash_in"),
             report("CashWithdrawalJournalReport", cash_fields, "cash_out"),
             lambda c: income_cells(c, Path(paths["rates_template"]), day, work_dir / "income"),  # курсы и доходы (вал.xlsx)
             *[report(memorial_action, memorial_fields(users[p["name"]], day_text), f"mo-{i}") for i, p in enumerate(settings["oka"])]]
    osv, items, cash_in_xls, cash_out_xls, cells, *memorials = client.parallel(tasks)
    step("отчёты АБС: остатки, клиринг/гросс, касса, курсы, ордера ОКА")

    data["balances"] = balances_from_xls(osv, rules)
    blocks = clearing_blocks(items, rules)
    data["incoming"], data["outgoing"] = blocks["incoming"], blocks["outgoing"]
    data["unclear"] = [{"name": u["name"], "amount": u["amount"]} for u in blocks["unclear"]]
    data["requests"] = top_requests(blocks["incoming"], rules["requests_top"], rules.get("requests_exclude", []))  # клиент снимет завтра
    cash_in, cash_out = cash_lines(cash_in_xls, rules), cash_lines(cash_out_xls, rules)
    rko_names = [person["name"] for person in settings["rko"]]
    # 31.10.2026 заказчик: название — всегда владелец счёта (как поиск клиента в АБС), не из назначения;
    # назначение — только если АБС владельца не нашла
    accounts = list(dict.fromkeys(line["account"] for line in cash_in + cash_out if line["employee"] in rko_names))
    if accounts:
        owners = dict(zip(accounts, client.parallel([lambda c, a=a: c.account_owner(a) for a in accounts])))
        for line in cash_in + cash_out:
            if owners.get(line["account"]):
                line["name"] = owners[line["account"]][1]
    data["cash_in"], data["cash_out"] = cash_block(cash_in, rko_names, rules), cash_block(cash_out, rko_names, rules)
    rko = rko_counts(items, cash_in + cash_out, rko_names, rules)
    oka = {p["name"]: memorial_order_count(path) for p, path in zip(settings["oka"], memorials)}
    data["employees"] = {
        "rko": [{"label": person["label"], "count": rko[person["name"]]} for person in settings["rko"]],
        "oka": [{"label": person["label"], "count": oka[person["name"]]} for person in settings["oka"]],
    }
    data["cells"] = cells
    data["cells"][REQUESTS_DATE_CELL] = next_workday(day)  # «Заявки на …» — вместо формулы =TODAY()+1

    sheet, notes, backup = safe_write(book, day.date(), data, work_dir, backup_dir, writer=rules.get("writer", "python"))
    notes = early_notes + notes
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
    printed = False
    if printer:  # на печать — книгу не открываем (лист уже записан; ошибка печати — только замечание)
        try:
            print_sheet(book, sheet, printer, work_dir)
            printed = True
        except Exception as exc:  # noqa: BLE001
            notes.append(f"Лист записан, но не напечатан: {exc}")
        step("печать")
    elif rules.get("open_after", True):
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
        "printed": printed,
    }
