"""Пополнение филиалов: проводки ГО «Пополнение о/к|к/с ФТЗ|БФ» (касса ГО ↔ 11511 филиала).

Разрешены только эти 4 операции с заранее заданными счетами. Запрос собирается точно как форма АБС
«Новая проводка» (снят 08.10.2026: GeneralBook/Transactions/Create, JSON). На этом шаге — только просмотр.
"""
from __future__ import annotations

import re
from decimal import ROUND_HALF_UP, Decimal
from typing import Any

HEAD_CASH = "1161000100002401"  # касса ГО (офис 19), во всех валютах
OPER_CODE = "090000"  # «Нейтральные операции»
COUNTRY_ID = 1  # Кыргызстан
CURRENCIES = {417: "KGS", 840: "USD", 978: "EUR", 643: "RUB", 398: "KZT"}
NATIONAL = 417

# 11511 филиала в ГО по валютам (из проводок 09.09–08.10.2026)
BRANCHES: dict[str, dict[str, Any]] = {
    "ФТЗ": {
        "accounts": {417: "1161151100000411", 840: "1161151100000815", 978: "1161151100001017",
                     643: "1161151100000613", 398: "1161151100000209"},
        "cash": "1161000100012808",  # касса филиала — его встречные проводки
        "office": 1055,
    },
    "БФ": {
        "accounts": {417: "1161151100000310", 840: "1161151100000714", 978: "1161151100004148",
                     643: "1161151100000512", 398: "1161151100000108"},
        "cash": "1161000100010986",
        "office": 1056,
    },
}
# о/к — выдача из кассы ГО (Дт 11511, Кт касса), к/с — приём в кассу ГО (Дт касса, Кт 11511)
KINDS: dict[str, dict[str, Any]] = {
    "ok": {"title": "о/к", "cash_symbol": 83, "cash_side": "credit"},
    "ks": {"title": "к/с", "cash_symbol": 33, "cash_side": "debit"},
}


def comment(branch: str, kind: str) -> str:
    return f"Пополнение {KINDS[kind]['title']} {branch}"


def parse_amount(text: Any) -> Decimal | None:
    """«1 234 567,50» → Decimal. Пусто — None. Только положительные, не больше 2 знаков после запятой."""
    raw = re.sub(r"[\s ]", "", str(text or "")).replace(",", ".")
    if not raw:
        return None
    if not re.fullmatch(r"\d+(\.\d{1,2})?", raw):
        raise ValueError(f"Сумма «{text}»: только цифры и не больше 2 знаков после запятой")
    value = Decimal(raw)
    if value <= 0:
        raise ValueError(f"Сумма «{text}» должна быть больше нуля")
    if value >= Decimal("1e12"):
        raise ValueError(f"Сумма «{text}» слишком большая")
    return value


def plan(branch: str, kind: str, amounts: dict[Any, Any]) -> list[dict[str, Any]]:
    """Проводки ГО по введённым суммам: [{currency, debit, credit, amount, comment, cash_symbol}].
    Сумма валюты — строка или список строк (несколько отдельных проводок по одной валюте)."""
    if branch not in BRANCHES:
        raise ValueError(f"Неизвестный филиал «{branch}»")
    if kind not in KINDS:
        raise ValueError(f"Неизвестная операция «{kind}»")
    rows = []
    for currency in CURRENCIES:
        value = amounts.get(str(currency), amounts.get(currency))
        for text in value if isinstance(value, list) else [value]:
            amount = parse_amount(text)
            if amount is None:
                continue
            other = BRANCHES[branch]["accounts"][currency]
            debit, credit = (HEAD_CASH, other) if KINDS[kind]["cash_side"] == "debit" else (other, HEAD_CASH)
            rows.append({"currency": currency, "debit": debit, "credit": credit, "amount": amount,
                         "comment": comment(branch, kind), "cash_symbol": KINDS[kind]["cash_symbol"]})
    unknown = {str(k) for k in amounts} - {str(c) for c in CURRENCIES}
    if unknown:
        raise ValueError(f"Неизвестная валюта: {', '.join(sorted(unknown))}")
    if not rows:
        raise ValueError("Введите хотя бы одну сумму")
    return rows


def _number(value: Decimal) -> int | float:
    return int(value) if value == value.to_integral_value() else float(value)


def equivalent(amount: Decimal, rate: float) -> float:
    """Как форма АБС: parseFloat((SumV * rate).toFixed(2)) — произведение double, округление половины вверх."""
    product = float(amount) * rate
    return float(Decimal(product).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def _account_item(account: str, currency: int, infos: dict[str, list[dict[str, Any]]], is_credit: bool,
                  amount: Decimal, rate: float, text: str) -> dict[str, Any]:
    info = next((i for i in infos.get(account, []) if i.get("CurrencyID") == currency), None)
    if info is None:
        raise ValueError(f"Счёт {account} ({CURRENCIES[currency]}) в АБС не найден")
    keys = ("IsCashAccount", "IsSpecialBalanceGroupMember", "IsHidden", "AccountNo", "CurrencyID",
            "BalanceGroup", "AccountName", "CurrentBalance", "OfficeID")
    if any(k not in info for k in keys):
        raise ValueError(f"Справка АБС по счёту {account} неполная")
    return {
        "AccountNo": account, "IsCredit": is_credit, "SumV": _number(amount),
        "AmountAffectedByRate": equivalent(amount, rate),
        "AccountInfo": {**{k: info[k] for k in keys}, "ErrorMessage": None},
        "Comment": text, "AddComment": None, "CreditPayment": False, "BranchID": 0, "StatusID": 0, "IsHidden": False,
    }


def check_accounts(row: dict[str, Any], infos: dict[str, list[dict[str, Any]]]) -> None:
    """Те же правила, что у формы АБС, плюс наши: касса ГО — 10001/касса, другой счёт — 11511 в ГО."""
    currency = row["currency"]
    get = lambda acc: next(i for i in infos[acc] if i.get("CurrencyID") == currency)  # noqa: E731
    cash = get(HEAD_CASH)
    other = get(row["credit"] if row["debit"] == HEAD_CASH else row["debit"])
    if not (cash["IsCashAccount"] and cash["BalanceGroup"] == "10001" and cash["OfficeID"] == 19):
        raise ValueError(f"Счёт {HEAD_CASH} ({CURRENCIES[currency]}) не касса ГО — проводка остановлена")
    if other["IsCashAccount"] or other["BalanceGroup"] != "11511" or other["OfficeID"] != 19:
        raise ValueError(f"Счёт {other['AccountNo']} ({CURRENCIES[currency]}) не 11511 ГО — проводка остановлена")
    symbol = row["cash_symbol"]
    if row["debit"] == HEAD_CASH and not symbol <= 40:
        raise ValueError("Символ кассплана для прихода должен быть до 40")
    if row["credit"] == HEAD_CASH and not 54 <= symbol <= 90:
        raise ValueError("Символ кассплана для расхода должен быть 54–90")


def payload(row: dict[str, Any], attorney_id: int, form: dict[str, Any],
            infos: dict[str, list[dict[str, Any]]]) -> dict[str, Any]:
    """Тело запроса Create — те же поля и порядок, что отправляет форма АБС."""
    currency = row["currency"]
    if currency not in form["rates"]:
        raise ValueError(f"В форме АБС нет курса {CURRENCIES[currency]}")
    rate = float(form["rates"][currency])
    check_accounts(row, infos)
    side = lambda account, is_credit: {  # noqa: E731
        "CurrencyID": currency, "Rate": rate,
        "Data": [_account_item(account, currency, infos, is_credit, row["amount"], rate, row["comment"])],
    }
    return {
        "Position": None, "Positionn": None, "IsUserTransaction": True, "UserID": None,
        "CashSymbol": row["cash_symbol"], "OperCode": OPER_CODE, "CountryID": COUNTRY_ID,
        "AttorneyId": attorney_id, "ResponsiblePerson": None, "FinalTurnoverDate": form["date"],
        "IndividualCurrencyRate": None if currency == NATIONAL else rate,
        "OperationDebits": side(row["debit"], False), "OperationCredits": side(row["credit"], True),
        "IsNewTransaction": True, "IsView": False, "HasContrAccount": False,
        "CorrBankTransactionInfo": {}, "NonCashOperationInfo": {"Rate": None},
    }


PAYLOAD_KEYS = ["Position", "Positionn", "IsUserTransaction", "UserID", "CashSymbol", "OperCode", "CountryID", "AttorneyId",
                "ResponsiblePerson", "FinalTurnoverDate", "IndividualCurrencyRate", "OperationDebits", "OperationCredits",
                "IsNewTransaction", "IsView", "HasContrAccount", "CorrBankTransactionInfo", "NonCashOperationInfo"]
FIXED = {"Position": None, "Positionn": None, "IsUserTransaction": True, "UserID": None, "OperCode": OPER_CODE,
         "CountryID": COUNTRY_ID, "ResponsiblePerson": None, "IsNewTransaction": True, "IsView": False,
         "HasContrAccount": False, "CorrBankTransactionInfo": {}, "NonCashOperationInfo": {"Rate": None}}


def validate_payload(body: dict[str, Any]) -> None:
    """Последний рубеж перед записью в АБС: пропускает ТОЛЬКО проводку одной из 4 операций с нашими счетами."""
    def fail(why: str) -> None:
        raise PermissionError(f"Проводка не отправлена: {why}")

    if list(body) != PAYLOAD_KEYS:
        fail("неожиданный состав полей")
    for key, value in FIXED.items():
        if body[key] != value:
            fail(f"поле {key} не то")
    if not isinstance(body["AttorneyId"], int) or isinstance(body["AttorneyId"], bool) or body["AttorneyId"] <= 0:
        fail("нет кассира")
    sides = body["OperationDebits"], body["OperationCredits"]
    if any(set(s) != {"CurrencyID", "Rate", "Data"} or len(s["Data"]) != 1 for s in sides):
        fail("должно быть по одной строке в дебете и кредите")
    currency = sides[0]["CurrencyID"]
    if currency not in CURRENCIES or sides[1]["CurrencyID"] != currency:
        fail("валюта не та")
    debit, credit = sides[0]["Data"][0], sides[1]["Data"][0]
    if debit["IsCredit"] is not False or credit["IsCredit"] is not True:
        fail("стороны перепутаны")
    allowed = {}
    for branch, info in BRANCHES.items():
        other = info["accounts"][currency]
        allowed[(other, HEAD_CASH)] = ("ok", branch)
        allowed[(HEAD_CASH, other)] = ("ks", branch)
    pair = (debit["AccountNo"], credit["AccountNo"])
    if pair not in allowed:
        fail(f"счета {pair[0]} → {pair[1]} не из списка пополнений филиалов")
    kind, branch = allowed[pair]
    if body["CashSymbol"] != KINDS[kind]["cash_symbol"]:
        fail("символ кассплана не тот")
    text = comment(branch, kind)
    for item in (debit, credit):
        if item["Comment"] != text or item["AccountInfo"]["AccountNo"] != item["AccountNo"] \
                or item["AccountInfo"]["CurrencyID"] != currency:
            fail("назначение или справка по счёту не совпадают")
    amount = debit["SumV"]
    if not isinstance(amount, (int, float)) or isinstance(amount, bool) or amount <= 0 or credit["SumV"] != amount \
            or credit["AmountAffectedByRate"] != debit["AmountAffectedByRate"]:
        fail("суммы дебета и кредита не совпадают")
    if (currency == NATIONAL) != (body["IndividualCurrencyRate"] is None):
        fail("курс операции не тот")


def same_postings(transactions: list[dict[str, Any]], body: dict[str, Any]) -> list[dict[str, Any]]:
    """Проводки за день с теми же счетами, валютой и суммой, что в запросе (повторное пополнение — допустимо,
    но только осознанно: их число фиксируется при «Проверить» и сверяется перед проведением)."""
    debit, credit = body["OperationDebits"]["Data"][0], body["OperationCredits"]["Data"][0]
    return [t for t in transactions
            if str(t.get("DebetAccount")) == debit["AccountNo"] and str(t.get("CreditAccount")) == credit["AccountNo"]
            and (t.get("Currency") or {}).get("ID") == body["OperationDebits"]["CurrencyID"]
            and _money(t.get("Summ")) == _money(debit["SumV"])]


def posted_matches(t: dict[str, Any], body: dict[str, Any]) -> bool:
    """Проводка из опердневника — ровно то, что отправили: счета, валюта, сумма, кассир, назначение, символ."""
    debit, credit = body["OperationDebits"]["Data"][0], body["OperationCredits"]["Data"][0]
    return (str(t.get("DebetAccount")) == debit["AccountNo"] and str(t.get("CreditAccount")) == credit["AccountNo"]
            and (t.get("Currency") or {}).get("ID") == body["OperationDebits"]["CurrencyID"]
            and _money(t.get("Summ")) == _money(debit["SumV"]) and t.get("AttorneyID") == body["AttorneyId"]
            and str(t.get("Comment") or "").strip() == debit["Comment"] and t.get("CashSymbol") == body["CashSymbol"])


def _money(value: Any) -> Decimal:
    return Decimal(str(value)).quantize(Decimal("0.01"))


def branch_postings(transactions: list[dict[str, Any]], branch: str, kind: str) -> list[dict[str, Any]]:
    """Встречные проводки филиала за день: к/с — Дт 11511 → Кт касса филиала, о/к — Дт касса → Кт 11511."""
    cash = BRANCHES[branch]["cash"]
    found = []
    for t in transactions:
        dt, ct = str(t.get("DebetAccount", "")), str(t.get("CreditAccount", ""))
        groups = (str(t.get("DtBalanceGroup", "")), str(t.get("CtBalanceGroup", "")))
        if kind == "ks" and not (ct == cash and groups[0] == "11511"):
            continue
        if kind == "ok" and not (dt == cash and groups[1] == "11511"):
            continue
        if not re.search(r"попол", str(t.get("Comment") or ""), re.I):
            continue
        currency = (t.get("Currency") or {}).get("ID")
        if currency not in CURRENCIES:
            continue
        found.append({"currency": currency, "amount": str(_money(t.get("Summ"))), "attorney_id": t.get("AttorneyID"),
                      "time": str(t.get("OperationDate", ""))[11:16], "at": str(t.get("OperationDate", "")), "position": t.get("Position"),
                      "user": t.get("UserFullName"), "comment": str(t.get("Comment") or "").strip()})
    return found
