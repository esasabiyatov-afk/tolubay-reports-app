"""Комиссии (решение заказчика 15.10.2026): проводки ГО «Комиссия за перевод …» — Дт расчётный счёт клиента в рублях →
Кт 1166060100016294 «Комиссия за перевод-юр.лица» (60601, сом) на эквивалент по курсу формы АБС.

Запрос собирается как форма АБС «Новая проводка» (дебет RUB, кредит KGS, курс операции = учётный курс RUB; образец —
проводка 7218022 от 09.10.2026). В опердневнике такая проводка — две строки одной позиции: Дт клиент → Кт 11519 (RUB)
и Дт 11519 → Кт 60601 (KGS, эквивалент).
"""
from __future__ import annotations

import re
from decimal import Decimal
from typing import Any

from .branch_topup import _money, _number, equivalent, parse_amount

CREDIT = "1166060100016294"  # «Комиссия за перевод-юр.лица», 60601, сом, ГО
CREDIT_GROUP = "60601"
RUB, KGS = 643, 417
HEAD_OFFICE = 19
DEFAULT_COMMENT = "Комиссия за перевод согласно распоряжению"
MAX_COMMENT = 500


def clean_comment(text: Any) -> str:
    value = " ".join(str(text or "").split())
    if not value:
        raise ValueError("Назначение не может быть пустым")
    if len(value) > MAX_COMMENT:
        raise ValueError(f"Назначение длиннее {MAX_COMMENT} знаков")
    return value


def plan(items: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Строки вкладки → проводки [{debit, amount, comment}]. Пустые строки (без суммы) пропускаются."""
    rows = []
    for n, item in enumerate(items, 1):
        amount = parse_amount(item.get("amount"))
        if amount is None:
            continue
        debit = re.sub(r"\s", "", str(item.get("debit") or ""))
        if not re.fullmatch(r"\d{16}", debit):
            raise ValueError(f"Строка {n}: счёт по дебету — 16 цифр")
        if debit == CREDIT:
            raise ValueError(f"Строка {n}: дебет и кредит — один счёт")
        rows.append({"debit": debit, "amount": amount, "comment": clean_comment(item.get("comment"))})
    if not rows:
        raise ValueError("Введите хотя бы одну сумму")
    return rows


def _info(infos: dict[str, list[dict[str, Any]]], account: str, currency: int) -> dict[str, Any]:
    info = next((i for i in infos.get(account, []) if i.get("CurrencyID") == currency), None)
    if info is None:
        raise ValueError(f"Счёт {account} в {'рублях' if currency == RUB else 'сомах'} в АБС не найден")
    return info


def check_accounts(row: dict[str, Any], infos: dict[str, list[dict[str, Any]]]) -> None:
    """Дебет — рублёвый расчётный счёт клиента ГО (20…), кредит — наш 60601 в сомах."""
    debit, credit = _info(infos, row["debit"], RUB), _info(infos, CREDIT, KGS)
    if debit["IsCashAccount"] or debit["IsSpecialBalanceGroupMember"] or not str(debit["BalanceGroup"]).startswith("20") \
            or debit["OfficeID"] != HEAD_OFFICE:
        raise ValueError(f"Счёт {row['debit']} не расчётный счёт клиента ГО (бал. группа {debit['BalanceGroup']}) — "
                         "проводка остановлена")
    if credit["IsCashAccount"] or credit["BalanceGroup"] != CREDIT_GROUP or credit["OfficeID"] != HEAD_OFFICE:
        raise ValueError(f"Счёт {CREDIT} не 60601 ГО — проводка остановлена")


def _item(account: str, info: dict[str, Any], is_credit: bool, sum_v: Any, affected: float, text: str) -> dict[str, Any]:
    keys = ("IsCashAccount", "IsSpecialBalanceGroupMember", "IsHidden", "AccountNo", "CurrencyID",
            "BalanceGroup", "AccountName", "CurrentBalance", "OfficeID")
    if any(k not in info for k in keys):
        raise ValueError(f"Справка АБС по счёту {account} неполная")
    return {
        "AccountNo": account, "IsCredit": is_credit, "SumV": sum_v, "AmountAffectedByRate": affected,
        "AccountInfo": {**{k: info[k] for k in keys}, "ErrorMessage": None},
        "Comment": text, "AddComment": None, "CreditPayment": False, "BranchID": 0, "StatusID": 0, "IsHidden": False,
    }


def payload(row: dict[str, Any], form: dict[str, Any], infos: dict[str, list[dict[str, Any]]]) -> dict[str, Any]:
    """Тело запроса Create, как отправляет форма АБС: дебет RUB (номинал и эквивалент), кредит KGS (эквивалент)."""
    if RUB not in form["rates"]:
        raise ValueError("В форме АБС нет курса RUB")
    rate = float(form["rates"][RUB])
    check_accounts(row, infos)
    kgs = equivalent(row["amount"], rate)
    return {
        "Position": None, "Positionn": None, "IsUserTransaction": True, "UserID": None,
        "CashSymbol": None, "OperCode": None, "CountryID": None,
        "AttorneyId": None, "ResponsiblePerson": None, "FinalTurnoverDate": form["date"],
        "IndividualCurrencyRate": rate,
        "OperationDebits": {"CurrencyID": RUB, "Rate": rate, "Data": [
            _item(row["debit"], _info(infos, row["debit"], RUB), False, _number(row["amount"]), kgs, row["comment"])]},
        "OperationCredits": {"CurrencyID": KGS, "Rate": 1.0, "Data": [
            _item(CREDIT, _info(infos, CREDIT, KGS), True, kgs, kgs, row["comment"])]},
        "IsNewTransaction": True, "IsView": False, "HasContrAccount": False,
        "CorrBankTransactionInfo": {}, "NonCashOperationInfo": {"Rate": None},
    }


PAYLOAD_KEYS = ["Position", "Positionn", "IsUserTransaction", "UserID", "CashSymbol", "OperCode", "CountryID", "AttorneyId",
                "ResponsiblePerson", "FinalTurnoverDate", "IndividualCurrencyRate", "OperationDebits", "OperationCredits",
                "IsNewTransaction", "IsView", "HasContrAccount", "CorrBankTransactionInfo", "NonCashOperationInfo"]
FIXED = {"Position": None, "Positionn": None, "IsUserTransaction": True, "UserID": None, "CashSymbol": None,
         "OperCode": None, "CountryID": None, "AttorneyId": None, "ResponsiblePerson": None, "IsNewTransaction": True,
         "IsView": False, "HasContrAccount": False, "CorrBankTransactionInfo": {}, "NonCashOperationInfo": {"Rate": None}}


def validate_payload(body: dict[str, Any]) -> None:
    """Последний рубеж перед записью в АБС: ТОЛЬКО Дт рублёвый расчётный счёт клиента ГО → Кт 1166060100016294 (сом)."""
    def fail(why: str) -> None:
        raise PermissionError(f"Проводка не отправлена: {why}")

    if list(body) != PAYLOAD_KEYS:
        fail("неожиданный состав полей")
    for key, value in FIXED.items():
        if body[key] != value:
            fail(f"поле {key} не то")
    dt_side, ct_side = body["OperationDebits"], body["OperationCredits"]
    if any(set(s) != {"CurrencyID", "Rate", "Data"} or len(s["Data"]) != 1 for s in (dt_side, ct_side)):
        fail("должно быть по одной строке в дебете и кредите")
    if dt_side["CurrencyID"] != RUB or ct_side["CurrencyID"] != KGS or ct_side["Rate"] != 1.0:
        fail("валюта не та (дебет — рубли, кредит — сомы)")
    rate = body["IndividualCurrencyRate"]
    if not isinstance(rate, float) or not 0 < rate < 100 or dt_side["Rate"] != rate:
        fail("курс операции не тот")
    debit, credit = dt_side["Data"][0], ct_side["Data"][0]
    if debit["IsCredit"] is not False or credit["IsCredit"] is not True:
        fail("стороны перепутаны")
    if credit["AccountNo"] != CREDIT or not re.fullmatch(r"\d{16}", str(debit["AccountNo"])) or debit["AccountNo"] == CREDIT:
        fail(f"счета {debit['AccountNo']} → {credit['AccountNo']} не из правил комиссий")
    dt_info, ct_info = debit["AccountInfo"], credit["AccountInfo"]
    if dt_info["AccountNo"] != debit["AccountNo"] or dt_info["CurrencyID"] != RUB or dt_info["IsCashAccount"] \
            or not str(dt_info["BalanceGroup"]).startswith("20") or dt_info["OfficeID"] != HEAD_OFFICE:
        fail("дебет — не рублёвый расчётный счёт клиента ГО")
    if ct_info["AccountNo"] != CREDIT or ct_info["CurrencyID"] != KGS or ct_info["BalanceGroup"] != CREDIT_GROUP:
        fail("справка по счёту кредита не совпадает")
    text = debit["Comment"]
    if not isinstance(text, str) or not text.strip() or len(text) > MAX_COMMENT or credit["Comment"] != text:
        fail("назначение пустое или не совпадает")
    amount = debit["SumV"]
    if not isinstance(amount, (int, float)) or isinstance(amount, bool) or amount <= 0:
        fail("сумма не та")
    kgs = equivalent(Decimal(str(amount)), rate)
    if debit["AmountAffectedByRate"] != kgs or credit["SumV"] != kgs or credit["AmountAffectedByRate"] != kgs:
        fail("эквивалент в сомах не совпадает с суммой в рублях по курсу")


def _rub_rows(transactions: list[dict[str, Any]], body: dict[str, Any]) -> list[dict[str, Any]]:
    """Рублёвые строки (Дт клиент → Кт 11519) с той же суммой, что в запросе."""
    debit = body["OperationDebits"]["Data"][0]
    return [t for t in transactions
            if str(t.get("DebetAccount") or "").strip() == debit["AccountNo"] and (t.get("Currency") or {}).get("ID") == RUB
            and str(t.get("CtBalanceGroup") or "") == "11519" and _money(t.get("Summ")) == _money(debit["SumV"])]


def _pair(client: Any, day: str, t: dict[str, Any]) -> dict[str, Any] | None:
    """Сомовая строка той же позиции: Дт 11519 → Кт 60601."""
    rows = client.find_transactions(day, position=str(t.get("Position")))
    return next((r for r in rows if str(r.get("Position")) == str(t.get("Position"))
                 and str(r.get("CreditAccount") or "").strip() == CREDIT), None)


def same_postings(client: Any, day: str, transactions: list[dict[str, Any]], body: dict[str, Any]) -> list[dict[str, Any]]:
    """Такие же комиссии за день (тот же счёт клиента и сумма в рублях, кредит — наш 60601)."""
    return [t for t in _rub_rows(transactions, body) if _pair(client, day, t) is not None]


def posted_matches(client: Any, day: str, t: dict[str, Any], body: dict[str, Any]) -> bool:
    """Строка опердневника — ровно то, что отправили: рубли, назначение и сомовая пара на эквивалент."""
    if not _rub_rows([t], body) or str(t.get("Comment") or "").strip() != body["OperationDebits"]["Data"][0]["Comment"]:
        return False
    pair = _pair(client, day, t)
    credit = body["OperationCredits"]["Data"][0]
    return pair is not None and (pair.get("Currency") or {}).get("ID") == KGS and _money(pair.get("Summ")) == _money(credit["SumV"])
