"""Правила отчёта «Пассив»: разбор отчётов АБС и файла «ву». Пороги, группы и списки берутся из настроек (rules)."""
from __future__ import annotations

import re
from collections import defaultdict
from typing import Any, Iterable

from .passive_settings import DEFAULT_SETTINGS

DEFAULT_RULES: dict[str, Any] = DEFAULT_SETTINGS["rules"]


def _rules(rules: dict[str, Any] | None) -> dict[str, Any]:
    return {**DEFAULT_RULES, **(rules or {})}


def internal_transfers(transactions: Iterable[dict[str, Any]], rules: dict[str, Any] | None = None) -> list[dict[str, Any]]:
    """Внутренние проплаты из опердневника за день (проводки в сомах, каждая отдельно, по времени).

    Берём проводку, если одна сторона — р/с клиента (client_groups), а другая — счёт клиента (р/с или физ. лицо,
    person_groups) или счёт банка (bank_groups: расходы 8…, предоплата 11501). Касса, корсчёт, комиссии, кредиты,
    конвертации и физ.→физ. не попадают. Возвращает проводки с номерами счетов — названия подставляет вызывающий.
    """
    rules = _rules(rules)
    rs, persons = set(rules["client_groups"]), set(rules["person_groups"])
    bank = tuple(rules["bank_groups"])
    seen, result = set(), []
    for t in sorted(transactions, key=lambda t: str(t.get("OperationDate") or "")):
        key = (t.get("Position"), t.get("Positionn"))
        currency = (t.get("Currency") or {}).get("ID")
        if key in seen or str(currency) != str(rules["currency_id"]):
            continue
        dt, ct = str(t.get("DtBalanceGroup") or ""), str(t.get("CtBalanceGroup") or "")
        other = ct if dt in rs else dt if ct in rs else None  # вторая сторона, если хотя бы одна — р/с клиента
        if other is None or not (other in rs or other in persons or (bank and other.startswith(bank))):
            continue
        seen.add(key)
        result.append({"debit": str(t.get("DebetAccount") or "").strip(), "credit": str(t.get("CreditAccount") or "").strip(),
                       "amount": round(float(t.get("Summ") or 0), 2)})
    return result


def internal_name(account: str, names: dict[str, str], rules: dict[str, Any] | None = None) -> str:
    """Название счёта для строки «Отправитель на Получатель»: ИП — с приставкой, неизвестный счёт — номером.
    Счёт банка в группе ИП (23.10.2026: закрытие счетов ИП на счёт банка) — без «ИП»: «ЗАО АКБ Толубай»."""
    rules = _rules(rules)
    name = names.get(account) or account
    return ip_name(name) if _is_ip(account, rules) and name != rules["head_office"] else name


def _is_ip(account: Any, rules: dict[str, Any]) -> bool:
    """Номер счёта: 3 цифры префикса, затем 5 цифр балансовой группы (1162000400… → 20004)."""
    return str(account or "")[3:8] == rules["ip_group"]


def ip_name(name: str) -> str:
    """ФИО на счёте ИП → «ИП ФИО» (у «ИП …» и «ЧП …» приставка уже есть)."""
    return name if name.upper().startswith(("ИП", "ЧП")) else "ИП " + name


ACCOUNT_KIND = re.compile(r",\s*Расч[её]тный\s+сч[её]т\b.*$", re.IGNORECASE)  # «…, Расчетный счет для …, KGS» в ведомости


def clearing_blocks(items: Iterable[dict[str, Any]], rules: dict[str, Any] | None = None) -> dict[str, list[dict[str, Any]]]:
    """Возвращает {'incoming': [...], 'outgoing': [...], 'unclear': [...]}.

    incoming/outgoing: name, amount, bold. Порядок: клиринг головного, затем гросс головного
    (жирным), затем остальные филиалы. У головного суммы складываются по клиенту и типу,
    у остальных филиалов по клиенту. Внутри группы порядок по времени (старые выше).
    unclear: невыясненные суммы (в «Клиент в АБС» пусто) — direction, name (получатель), amount.
    """
    rules = _rules(rules)
    rows = sorted(
        (i for i in items if i.get("OperationStatus") in rules["statuses"]),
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
            if _is_ip(item.get("AccountNo"), rules):
                name = ip_name(name)  # счёт ИП: в названии только ФИО
            if str(item.get("OfficeName") or "").strip() == rules["head_office"]:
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


def top_requests(incoming: Iterable[dict[str, Any]], count: int, exclude: Iterable[str] = ()) -> list[dict[str, Any]]:
    """Заявки на следующий день: самые крупные поступления через корсчёт (клиент снимет их завтра).
    exclude — части названий, которые заявок не оставляют (сам банк, его филиалы)."""
    parts = [p.casefold() for p in exclude if p]
    rows = [row for row in incoming if not any(p in row["name"].casefold() for p in parts)]
    best = sorted(rows, key=lambda row: -row["amount"])[: max(0, count)]
    return [{"name": row["name"], "amount": row["amount"]} for row in best]


def rko_counts(
    clearing_items: Iterable[dict[str, Any]],
    cash_lines_all: Iterable[dict[str, Any]],
    names: Iterable[str],
    rules: dict[str, Any] | None = None,
) -> dict[str, int]:
    """Число движений клиентов по исполнителям РКО: переводы журнала + кассовые операции юр. лиц.

    names — полные имена сотрудников как в АБС. Комиссии и внутренние проводки не считаются;
    строка журнала = один перевод (двойных проводок нет).
    """
    rules = _rules(rules)
    counts = {name: 0 for name in names}
    for item in clearing_items:
        user = str(item.get("UserName") or "").strip()
        if item.get("OperationStatus") in rules["statuses"] and user in counts:
            counts[user] += 1
    for op in cash_lines_all:
        employee = str(op.get("employee") or "").strip()
        if op.get("group") in rules["client_groups"] and employee in counts:
            counts[employee] += 1
    return counts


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


def balances_from_xls(path: str, rules: dict[str, Any] | None = None) -> list[dict[str, Any]]:
    """Ведомость по лицевым счетам (XLS): исходящий остаток пассива >= порога, без невостребованных и итогов.

    Порядок филиалов — rules['branch_order']; внутри филиала по убыванию суммы.
    """
    import xlrd

    rules = _rules(rules)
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
            full = str(row[2]).strip()
            name = ACCOUNT_KIND.sub("", full).strip() or full  # только название клиента, без вида счёта
            if _is_ip(first, rules):
                name = ip_name(name)  # группы юр. лиц: ФИО на счёте ИП — это ИП, не физлицо
            if row[8] >= rules["balance_threshold"] and not any(part in full for part in rules["exclude_balance_names"]):
                groups[branch].append({"name": name, "amount": round(row[8], 2)})
    order = list(rules["branch_order"])
    unknown = [b for b in groups if b not in order and groups[b]]
    return [item for b in [*order, *unknown] for item in sorted(groups.get(b, []), key=lambda i: -i["amount"])]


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


def cash_lines(path: str, rules: dict[str, Any] | None = None) -> list[dict[str, Any]]:
    """Операции юр. лиц из кассового журнала (XLS): name, amount, employee, group — только группы р/счетов юр. лиц."""
    import xlrd

    rules = _rules(rules)
    sheet = xlrd.open_workbook(path).sheet_by_index(0)
    employee = ""
    lines: list[dict[str, Any]] = []
    for index in range(sheet.nrows):
        row = [cell.value for cell in sheet.row(index)]
        if any(str(value).startswith("Сотрудник:") for value in row):
            employee = next(str(v) for v in row if v and not str(v).startswith("Сотрудник")).strip()
        elif employee and str(row[2]).strip() in rules["client_groups"] and isinstance(row[3], float):
            comment = " ".join(str(row[4]).split())
            lines.append({"name": _client_name(comment), "amount": row[3], "employee": employee, "group": str(row[2]).strip(),
                          "account": str(row[1]).strip(),
                          # 31.10.2026: в назначении бывает текст платежа без клиента («За оборудование … по договору …»)
                          "named": comment.startswith(("Пополнение счета", "Выдача со счета"))})
    return lines


def cash_block(lines: Iterable[dict[str, Any]], names: Iterable[str], rules: dict[str, Any] | None = None) -> list[dict[str, Any]]:
    """Касса для листа: операции исполнителей РКО юр. лиц (names), одинаковые клиенты складываются."""
    rules = _rules(rules)
    wanted = set(names)
    totals: dict[str, float] = {}
    for line in lines:
        if line["employee"] in wanted:
            name = line["name"]
            if line["group"] == rules["ip_group"]:
                name = ip_name(name)  # счёт ИП: в названии только ФИО
            totals[name] = totals.get(name, 0.0) + line["amount"]
    return [{"name": k, "amount": round(v, 2)} for k, v in totals.items()]
