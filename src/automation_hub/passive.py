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


