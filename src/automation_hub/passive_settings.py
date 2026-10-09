"""Настройки отчёта «Пассив»: пути, пороги, группы счетов, списки сотрудников. Хранятся в passive-settings.json."""
from __future__ import annotations

import copy
import json
from pathlib import Path
from typing import Any

DEFAULT_SETTINGS: dict[str, Any] = {
    "paths": {
        "vu_dir": "R:\\ALL",  # где лежит файл «ву» другого отдела
        "vu_file": "ву {date}.xlsx",  # {date} → ДД.ММ.ГГГГ
        "books_dir": "",  # папка с книгами «пассив <месяц>.xlsx»; пусто = passive-test рядом с приложением (тест)
        "book_file": "пассив {month}.xlsx",  # {month} → январь…декабрь
        "actpass_file": "Actpass {month}.xlsx",  # готовый лист копируется и сюда (та же папка); пусто — не копировать
        "rates_template": "",  # шаблон вал.xlsx; пусто = passive-templates/вал.xlsx
        "backup_dir": "",  # резервные копии книги; пусто = passive-test/backup
        "work_dir": "",  # временные скачанные отчёты; пусто = passive-work
    },
    "rules": {
        "vu_threshold": 100000,  # клиенты из «ву» от этой суммы
        "balance_threshold": 100000,  # остатки на р/счетах от этой суммы
        "client_groups": ["20002", "20003", "20004", "20013", "20507"],  # балансовые группы р/счетов юр. лиц
        "ip_group": "20004",  # группа счетов ИП: к ФИО добавляется «ИП»
        # внутренние проплаты: перевод с участием р/с клиента (client_groups) — с другого счёта клиента (юр. или физ.)
        # или со счёта банка (80303 — расходы, 11501 — предоплата)
        "person_groups": ["20201", "20202", "20203", "20204", "20212", "20303", "20512"],  # счета клиентов — физ. лиц
        "bank_groups": ["80303", "11501"],
        "branch_id": "5",  # филиал АБС (ЗАО АКБ Толубай)
        "office_id": "19",  # отделение АБС
        "currency_id": "417",  # сом
        "head_office": "ЗАО АКБ Толубай",  # головной офис в журнале «Клиринг/гросс»
        "branch_order": [
            "ЗАО АКБ Толубай",
            'Филиал ЗАО АКБ "Толубай" "Толубай - Запад"',
            'БФ АКБ "ТОЛУБАЙ"',
        ],  # порядок филиалов в остатках
        "statuses": ["Выплачен", "Отправлен"],  # какие переводы берём из «Клиринг/гросс»
        "exclude_balance_names": ["евостребован"],  # такие счета в остатки не берём (по части названия)
        "requests_top": 2,  # заявки: столько самых больших поступлений через корсчёт
        "requests_exclude": ["Толубай"],  # в заявки не берём (часть названия): сам банк, БФ и ФТЗ заявок не оставляют
        "open_after": True,  # открыть книгу в Excel после формирования
        "writer": "python",  # чем сохранять книгу: python (быстро, без Excel) или excel (через Excel, с запасным Python)
    },
    # исполнители: name — как в АБС (полностью), label — подпись в колонке M листа
    "rko": [
        {"name": "Дуйшенбекова Мээрим", "label": "Дуйшенбекова М.Д."},
        {"name": "Шамшиева Ырыс", "label": "Шамшиева Ы.А."},
        {"name": "Жанырбек уулу Эсенбек", "label": "Жанырбек у Э."},
    ],
    "oka": [
        {"name": "Карабаева Жыпаргуль", "label": "Карабаева Ж."},
        {"name": "Жолдошбекова Гумушкан", "label": "Жолдошбекова Г.А"},
        {"name": "Бекбаева Залина", "label": "Бекбаева З"},
    ],
}


def _merge(base: dict[str, Any], override: dict[str, Any]) -> dict[str, Any]:
    result = copy.deepcopy(base)
    for key, value in override.items():
        if isinstance(value, dict) and isinstance(result.get(key), dict):
            result[key] = _merge(result[key], value)
        else:
            result[key] = value
    return result


def load_settings(path: Path) -> dict[str, Any]:
    if path.is_file():
        try:
            return _merge(DEFAULT_SETTINGS, json.loads(path.read_text(encoding="utf-8-sig")))
        except json.JSONDecodeError as exc:
            raise ValueError(f"Файл настроек {path.name} повреждён: {exc}") from exc
    return copy.deepcopy(DEFAULT_SETTINGS)


def validate_settings(settings: dict[str, Any]) -> dict[str, Any]:
    """Проверяет и приводит настройки к нужным типам; возвращает чистую копию."""
    clean = _merge(DEFAULT_SETTINGS, settings if isinstance(settings, dict) else {})
    rules = clean["rules"]
    for key, title in (("vu_threshold", "Порог клиентов из «ву»"), ("balance_threshold", "Порог остатков на р/с")):
        try:
            rules[key] = float(str(rules[key]).replace(" ", "").replace(",", "."))
        except (TypeError, ValueError) as exc:
            raise ValueError(f"«{title}» должен быть числом, например 100000") from exc
    try:
        rules["requests_top"] = max(0, int(str(rules["requests_top"]).strip()))
    except (TypeError, ValueError) as exc:
        raise ValueError("«Сколько заявок брать» должно быть целым числом, например 2") from exc
    for key in ("client_groups", "branch_order", "statuses", "exclude_balance_names", "person_groups", "bank_groups",
                "requests_exclude"):
        value = rules[key]
        if isinstance(value, str):
            value = [part.strip() for part in value.replace(";", ",").split(",")]
        rules[key] = [str(part).strip() for part in value if str(part).strip()]
    if not rules["client_groups"]:
        raise ValueError("Укажите хотя бы одну балансовую группу р/счетов")
    rules["open_after"] = str(rules.get("open_after", True)).strip().casefold() not in ("false", "0", "нет", "no", "")
    rules["writer"] = "excel" if str(rules.get("writer", "python")).strip().casefold() in ("excel", "эксель") else "python"
    for key in ("ip_group", "branch_id", "office_id", "currency_id", "head_office"):
        rules[key] = str(rules[key]).strip()
    for kind in ("rko", "oka"):
        people = []
        seen: set[str] = set()
        for person in clean[kind] or []:
            name = str(person.get("name", "")).strip()
            label = str(person.get("label", "")).strip() or name
            if not name or name in seen:
                continue
            seen.add(name)
            people.append({"name": name, "label": label, **({"user_id": str(person["user_id"])} if person.get("user_id") else {})})
        clean[kind] = people
    for key, value in clean["paths"].items():
        clean["paths"][key] = str(value or "").strip()
    return clean


def save_settings(path: Path, settings: dict[str, Any]) -> dict[str, Any]:
    clean = validate_settings(settings)
    temp = path.with_suffix(".tmp")
    temp.write_text(json.dumps(clean, ensure_ascii=False, indent=2), encoding="utf-8")
    temp.replace(path)
    return clean


def resolve_paths(settings: dict[str, Any], app_dir: Path) -> dict[str, Any]:
    """Подставляет значения по умолчанию в пустые пути (тестовая папка рядом с приложением)."""
    paths = dict(settings["paths"])
    test_dir = app_dir / "passive-test"
    defaults = {
        "books_dir": test_dir,
        "rates_template": app_dir / "passive-templates" / "вал.xlsx",
        "backup_dir": test_dir / "backup",
        "work_dir": app_dir / "passive-work",
    }
    resolved: dict[str, Any] = {key: (Path(value) if value else defaults.get(key, "")) for key, value in paths.items() if key in defaults or value}
    resolved["vu_dir"] = Path(paths["vu_dir"] or "R:\\ALL")
    resolved["vu_file"] = paths["vu_file"] or "ву {date}.xlsx"
    resolved["book_file"] = paths["book_file"] or "пассив {month}.xlsx"
    return resolved
