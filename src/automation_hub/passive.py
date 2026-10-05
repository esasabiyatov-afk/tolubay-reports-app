"""Правила отчёта «Пассив»: блоки по журналу «Клиринг/гросс»."""
from __future__ import annotations

from collections import defaultdict
from typing import Any, Iterable

HEAD_OFFICE = "ЗАО АКБ Толубай"
STATUSES = ("Выплачен", "Отправлен")


def clearing_blocks(items: Iterable[dict[str, Any]]) -> dict[str, list[dict[str, Any]]]:
    """Возвращает {'incoming': [...], 'outgoing': [...], 'unclear': [...]}.

    incoming/outgoing: name, amount, bold. Порядок: клиринг головного, затем гросс головного
    (жирным), затем остальные филиалы. У головного суммы складываются по клиенту и типу,
    у остальных филиалов по клиенту. Внутри группы порядок по времени (старые выше).
    unclear: невыясненные суммы (в «Клиент в АБС» пусто) — direction, name (получатель), amount.
    """
    rows = sorted(
        (i for i in items if i.get("OperationStatus") in STATUSES),
        key=lambda i: (i.get("OperationDate") or "", i.get("PaymentID") or 0),
    )
    result: dict[str, list[dict[str, Any]]] = {"incoming": [], "outgoing": [], "unclear": []}
    unclear: dict[tuple[str, str], float] = defaultdict(float)
    for block, direction in (("incoming", "Входящий платеж"), ("outgoing", "Исходящий платеж")):
        groups: dict[tuple[int, str, str], float] = {}
        for item in rows:
            if item.get("DirectionType") != direction:
                continue
            amount = float(item.get("TransferSumm") or 0)
            name = str(item.get("CustomerName") or "").strip()
            if not name:  # невыясненная сумма: клиента в АБС нет, берём получателя
                receiver = " ".join(str(item.get("ReceiverFullName") or "").split())
                unclear[(block, receiver)] += amount
                continue
            account = str(item.get("AccountNo") or "")
            if account[3:8] == "20004" and not name.upper().startswith("ИП"):
                name = "ИП " + name  # счёт группы 20004 — индивидуальный предприниматель, в названии только ФИО
            if str(item.get("OfficeName") or "").strip() == HEAD_OFFICE:
                rank, kind = (0, "Клиринг") if item.get("PaymentType") == "Клиринг" else (1, "Гросс")
            else:
                rank, kind = 2, ""
            key = (rank, kind, name)
            groups[key] = groups.get(key, 0.0) + amount
        ordered = sorted(groups, key=lambda k: k[0])  # sorted устойчива: порядок появления сохраняется
        result[block] = [
            {"name": k[2], "amount": round(groups[k], 2), "bold": k[0] == 1} for k in ordered
        ]
    result["unclear"] = [
        {"direction": k[0], "name": k[1], "amount": round(v, 2)} for k, v in unclear.items()
    ]
    return result




RKO_EMPLOYEES = ("Дуйшенбекова", "Шамшиева", "Жанырбек")  # исполнители РКО юр. лиц (настраиваемый список)
CLIENT_GROUPS = ("20002", "20003", "20004", "20507")


def cash_operations(path: str) -> list[dict[str, Any]]:
    """Операции из XLS «Кассовый журнал по приходу/расходу»: сотрудник, счёт, бал. группа, сумма."""
    import xlrd

    sheet = xlrd.open_workbook(path).sheet_by_index(0)
    employee = ""
    operations: list[dict[str, Any]] = []
    for index in range(sheet.nrows):
        row = [cell.value for cell in sheet.row(index)]
        if any(str(value).startswith("Сотрудник:") for value in row):
            employee = next(str(v) for v in row if v and not str(v).startswith("Сотрудник"))
        elif employee and str(row[2]).strip() in CLIENT_GROUPS:
            operations.append({"employee": employee, "group": str(row[2]).strip(), "amount": row[3]})
    return operations


def rko_counts(clearing_items: Iterable[dict[str, Any]], cash_ops: Iterable[dict[str, Any]]) -> dict[str, int]:
    """Число движений клиентов по исполнителям РКО: переводы журнала + кассовые операции юр. лиц.

    Комиссии и внутренние проводки не считаются; строка журнала = один перевод (двойных проводок нет).
    """
    counts = {name: 0 for name in RKO_EMPLOYEES}
    for item in clearing_items:
        if item.get("OperationStatus") in STATUSES:
            for name in counts:
                if name in str(item.get("UserName") or ""):
                    counts[name] += 1
    for op in cash_ops:
        if op.get("group") in CLIENT_GROUPS:
            for name in counts:
                if name in str(op.get("employee") or ""):
                    counts[name] += 1
    return counts



OKA_EMPLOYEES = ("Карабаева Жыпаргуль", "Жолдошбекова Гумушкан", "Бекбаева Залина")  # исполнители ОКА (физлица)


def memorial_order_count(path: str) -> int:
    """Число проводок «Сводного мемориального ордера» без типа «Внутренние проводки»."""
    import xlrd

    sheet = xlrd.open_workbook(path).sheet_by_index(0)
    kind = ""
    count = 0
    for index in range(sheet.nrows):
        row = [cell.value for cell in sheet.row(index)]
        if str(row[0]).startswith("Тип операции"):
            kind = str(row[2]).strip()
        elif kind and "нутренн" not in kind and str(row[0]).replace(".0", "").strip().isdigit() and str(row[3]).strip():
            count += 1
    return count


def _number(value: Any) -> float | None:
    return float(value) if isinstance(value, (int, float)) else None


def read_vu(path: str, threshold: float = 100000) -> list[dict[str, Any]]:
    """Клиенты из файла «ву ДД.ММ.ГГГГ.xlsx» (лист «Лист1»): пронумерованные строки с суммой >= порога."""
    import openpyxl

    sheet = openpyxl.load_workbook(path, data_only=True)["Лист1"]
    rows: list[dict[str, Any]] = []
    for number, name, total, usd, eur, rub, *_ in sheet.iter_rows(min_row=2, max_col=7, values_only=True):
        amount = _number(total)
        if not isinstance(number, (int, float)) or amount is None:  # только пронумерованные клиенты, без «Итого» и «Прочих»
            continue
        if amount >= threshold:
            rows.append({
                "name": str(name or "").strip(),
                "total": amount,
                "usd": round(_number(usd) or 0, 2),
                "eur": round(_number(eur) or 0, 2),
                "rub": round(_number(rub) or 0, 2),
            })
    return rows


BRANCH_ORDER = ("ЗАО АКБ Толубай", 'Филиал ЗАО АКБ "Толубай" "Толубай - Запад"', 'БФ АКБ "ТОЛУБАЙ"')


def balances_from_xls(path: str, threshold: float = 100000) -> list[dict[str, Any]]:
    """Ведомость по лицевым счетам (XLS): исходящий остаток пассива >= порога, без невостребованных и итогов.

    Порядок: ЗАО АКБ Толубай → Толубай-Запад → БФ; внутри филиала по убыванию суммы.
    """
    import xlrd

    sheet = xlrd.open_workbook(path).sheet_by_index(0)
    header = " ".join(str(c.value) for index in range(min(sheet.nrows, 10)) for c in sheet.row(index))
    if "Исх. остаток" not in header or "Пассив" not in header:
        raise ValueError("Ведомость АБС изменила формат: не найдены колонки «Исх. остаток / Пассив»")
    branch = ""
    groups: dict[str, list[dict[str, Any]]] = {}
    for index in range(sheet.nrows):
        row = [cell.value for cell in sheet.row(index)]
        first = str(row[0]).strip()
        if first == "Филиал":
            branch = next(str(v).strip() for v in row[1:] if str(v).strip())
            groups.setdefault(branch, [])
        elif branch and len(first) >= 15 and first[:4].isdigit() and isinstance(row[8], float):
            name = str(row[2]).strip()
            if row[8] >= threshold and "евостребован" not in name:
                groups[branch].append({"name": name, "amount": round(row[8], 2)})
    unknown = [b for b in groups if b not in BRANCH_ORDER and groups[b]]
    ordered = [*BRANCH_ORDER, *unknown]  # неизвестный филиал — в конец, а не молча терять
    return [item for b in ordered for item in sorted(groups.get(b, []), key=lambda i: -i["amount"])]


def _client_name(comment: str) -> str:
    text = " ".join(str(comment).split())
    for prefix in ("Пополнение счета", "Выдача со счета"):
        if text.startswith(prefix):
            text = text[len(prefix):].strip()
    if "(" in text and text.endswith(")") and "чек" in text[text.rfind("("):].casefold():  # «(чек Т1 047104)»
        text = text[: text.rfind("(")].strip()
    for marker in (" согласно ", " по доверенности"):  # «… согласно доверенности № 3 от …» — не часть названия
        position = text.casefold().find(marker)
        if position > 0:
            text = text[:position].strip()
    return text


def cash_lines(path: str) -> list[dict[str, Any]]:
    """Операции юр. лиц из кассового журнала (XLS): name, amount, employee, group — только группы 200xx/205xx."""
    import xlrd

    sheet = xlrd.open_workbook(path).sheet_by_index(0)
    employee = ""
    lines: list[dict[str, Any]] = []
    for index in range(sheet.nrows):
        row = [cell.value for cell in sheet.row(index)]
        if any(str(value).startswith("Сотрудник:") for value in row):
            employee = next(str(v) for v in row if v and not str(v).startswith("Сотрудник"))
        elif employee and str(row[2]).strip() in CLIENT_GROUPS and isinstance(row[3], float):
            lines.append({"name": _client_name(row[4]), "amount": row[3], "employee": employee, "group": str(row[2]).strip()})
    return lines


def cash_block(lines: Iterable[dict[str, Any]]) -> list[dict[str, Any]]:
    """Касса для листа: операции исполнителей РКО юр. лиц, одинаковые клиенты складываются."""
    totals: dict[str, float] = {}
    for line in lines:
        if any(name in line["employee"] for name in RKO_EMPLOYEES):
            name = line["name"]
            if line["group"] == "20004" and not name.upper().startswith("ИП"):
                name = "ИП " + name  # счёт ИП: в названии только ФИО
            totals[name] = totals.get(name, 0.0) + line["amount"]
    return [{"name": k, "amount": round(v, 2)} for k, v in totals.items()]




