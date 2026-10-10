"""Отчёты РБО для Нацбанка: формирование в АБС, ручные правки, план дат, папка архива.

Разделы (как делают вручную): 1 и 2 — за каждый день (после перехода АБС на новый день; за субботу и
воскресенье — в понедельник утром); 4.9 (тип «Еженедельный») и 15 (еженедельный, Бишкек, ЗАО АКБ Толубай) —
за прошедшую неделю пн–вс, в понедельник. Правки: 4.9 — в B14:H31 числа-текст «152111.77» → числа
(вручную: точки на запятые); 15 — столбцы D–J шириной 75 пикселей. Правим XML точечно: остальное байт в байт.
Архив: РБО\\РБО <год>\\<ежедневный|еженедельный>\\<раздел>\\<папка месяца>.
"""
from __future__ import annotations

import re
import shutil
import zipfile
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any

MONTHS = ["Январь", "Февраль", "Март", "Апрель", "Май", "Июнь", "Июль", "Август", "Сентябрь", "Октябрь", "Ноябрь", "Декабрь"]

# раздел: (адрес формы в АБС, префикс имени файла, папка архива)
SECTIONS = {
    "1": ("GeneralBook/Chapter1Report", "R01.", ("ежедневный", "1 раздел")),
    "2": ("GeneralBook/Chapter2Report", "R02.", ("ежедневный", "2 раздел")),
    "4.9": ("GeneralBook/RBO_4_9_Report", "R04.9.5.", ("еженедельный", "4.9 раздел")),
    "15": ("GeneralBook/RBO_15_Report", "R15.1.", ("еженедельный", "15 раздел")),
}
DAILY, WEEKLY = ("1", "2"), ("4.9", "15")
NAME_DATE = re.compile(r"116001([DWM])(\d{2})(\d{2})(\d{4})\.xlsx$", re.I)


def fields(section: str, start: date, end: date | None = None) -> dict[str, str]:
    d1, d2 = start.strftime("%d.%m.%Y"), (end or start).strftime("%d.%m.%Y")
    if section in DAILY:
        return {"FileFormat.Value": "0", "ReportDate.Date": d1, "Value": "XLSX"}
    if section == "4.9":  # РБО-4-9-5. Еженедельный
        return {"RBO_4_9_ReportType.Value": "2", "Period.StartDate": d1, "Period.EndDate": d2, "Value": "XLSX"}
    if section == "15":  # еженедельные, регион Бишкек (8), филиал ЗАО АКБ Толубай (5)
        return {"Monthly.Value": "False", "Region.All": "False", "Region.Value": "8", "Branch.All": "False",
                "Branch.Value": "5", "Period.StartDate": d1, "Period.EndDate": d2, "Value": "XLSX"}
    raise ValueError(f"Неизвестный раздел {section}")


def section_of(name: str) -> str | None:
    return next((k for k, (_, prefix, _) in SECTIONS.items() if name.upper().startswith(prefix.upper())), None)


def name_date(name: str) -> date | None:
    m = NAME_DATE.search(name)
    return date(int(m.group(4)), int(m.group(3)), int(m.group(2))) if m else None


# ---------- правки ----------

def _rewrite(path: Path, edit) -> int:
    """Переписать части книги через edit(name, data) -> data | None; остальные части — байт в байт."""
    tmp = path.with_name(path.name + ".tmp")
    changed = 0
    with zipfile.ZipFile(path) as src, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as dst:
        parts = {i.filename: src.read(i) for i in src.infolist()}
        new = edit(parts)
        for info in src.infolist():
            data = new.get(info.filename, parts[info.filename])
            changed += data is not parts[info.filename]
            dst.writestr(info, data)
    tmp.replace(path)
    return changed


def _cell_ref(ref: str) -> tuple[int, int]:
    m = re.match(r"([A-Z]+)(\d+)", ref)
    col = 0
    for ch in m.group(1):
        col = col * 26 + ord(ch) - 64
    return col, int(m.group(2))


def fix_4_9(path: Path) -> int:
    """B14:H31 первого листа: числа, записанные текстом с точкой, → числа (как замена точки на запятую в Excel)."""
    count = 0

    def edit(parts: dict[str, bytes]) -> dict[str, bytes]:
        nonlocal count
        strings = re.findall(rb"<(?:\w+:)?si>(.*?)</(?:\w+:)?si>", parts.get("xl/sharedStrings.xml", b""), re.S)
        texts = [re.sub(rb"<[^>]+>", b"", s).decode("utf-8") for s in strings]
        sheet = "xl/worksheets/sheet1.xml"

        def repl(m: re.Match) -> bytes:
            nonlocal count
            col, row = _cell_ref(m.group(2).decode())
            if not (2 <= col <= 8 and 14 <= row <= 31):
                return m.group(0)
            idx = int(m.group(5))
            value = texts[idx].strip() if idx < len(texts) else ""
            if not re.fullmatch(r"-?\d+(\.\d+)?", value):
                return m.group(0)
            count += 1
            return m.group(1) + m.group(3) + b">" + m.group(4) + value.encode() + m.group(6)

        x = re.sub(rb'(<(?:\w+:)?c r="([A-Z]+\d+)"(?: s="\d+")?) t="s"(\s*)>(<(?:\w+:)?v>)(\d+)(</(?:\w+:)?v></(?:\w+:)?c>)', repl, parts[sheet])
        return {sheet: x} if count else {}

    _rewrite(path, edit)
    return count


WIDTH_75PX = "10.7109375"  # ширина 10,00 (75 пикселей) для шрифта по умолчанию Calibri 11


def fix_15(path: Path) -> int:
    """Во всех листах столбцы D–J (4–10) — ширина 75 пикселей; прочие столбцы не трогаем."""
    sheets = 0

    def edit(parts: dict[str, bytes]) -> dict[str, bytes]:
        nonlocal sheets
        out = {}
        for name, data in parts.items():
            if not re.fullmatch(r"xl/worksheets/sheet\d+\.xml", name):
                continue
            m = re.search(rb"<((?:\w+:)?)cols>(.*?)</(?:\w+:)?cols>", data, re.S)
            if not m:
                continue
            pfx = m.group(1)
            cols = []
            for c in re.finditer(rb"<(?:\w+:)?col\s([^>]*?)/?>", m.group(2)):
                attrs = dict(re.findall(rb'(\w+)="([^"]*)"', c.group(1)))
                lo, hi = int(attrs[b"min"]), int(attrs[b"max"])
                for a, b, inside in ((lo, min(hi, 3), False), (max(lo, 4), min(hi, 10), True), (max(lo, 11), hi, False)):
                    if a > b:
                        continue
                    new = dict(attrs)
                    new[b"min"], new[b"max"] = str(a).encode(), str(b).encode()
                    if inside:
                        new[b"width"], new[b"customWidth"] = WIDTH_75PX.encode(), b"1"
                    cols.append((a, new))
            covered = {n for a, at in cols for n in range(a, int(at[b"max"]) + 1)}
            for n in range(4, 11):  # столбцов без описания — тоже 75 пикселей
                if n not in covered:
                    cols.append((n, {b"min": str(n).encode(), b"max": str(n).encode(), b"width": WIDTH_75PX.encode(), b"customWidth": b"1"}))
            cols.sort(key=lambda x: x[0])
            body = b"".join(b"<" + pfx + b"col " + b" ".join(k + b'="' + v + b'"' for k, v in at.items()) + b" />" for _, at in cols)
            out[name] = data[: m.start(2)] + body + data[m.end(2):]
            sheets += 1
        return out

    _rewrite(path, edit)
    return sheets


FIXES = {"4.9": fix_4_9, "15": fix_15}


# ---------- план дат ----------

def archived_files(archive: Path, section: str) -> dict[date, Path]:
    """Отчёты раздела в архиве (по именам файлов) за все годы: дата → файл. Копии «(заменён …)» не считаем."""
    found: dict[date, Path] = {}
    kind, folder = SECTIONS[section][2]
    for year_dir in archive.glob("РБО 20*"):
        base = year_dir / kind / folder
        for f in base.rglob("*.xlsx") if base.is_dir() else []:
            d = name_date(f.name)
            if d and section_of(f.name) == section and "(заменён" not in f.name:
                found[d] = f
    return found


def archive_dates(archive: Path, section: str) -> set[date]:
    return set(archived_files(archive, section))


def last_ready_day(opday: date, today: date) -> date:
    """Последний день, за который отчёт уже можно сдавать: до перехода АБС на этот день — нельзя, будущее — нельзя
    (портал отказывает)."""
    last = min(opday - timedelta(days=1), today)
    if today.weekday() >= 5:  # в субботу и воскресенье отчёты за выходные не сдаём — их сдают в понедельник утром
        last = min(last, today - timedelta(days=today.weekday() - 4))
    return last


def plan(opday: date, archive: Path, today: date) -> dict[str, Any]:
    """Что не отправлено (нет в архиве). Ежедневные — пропуски за последние 10 дней по последний готовый день.
    Еженедельные — последняя законченная неделя пн–вс (её воскресенье уже прошло), если её нет в архиве."""
    last = last_ready_day(opday, today)
    done = archive_dates(archive, "1")
    daily = [last - timedelta(days=i) for i in range(9, -1, -1) if last - timedelta(days=i) not in done]
    sunday = last - timedelta(days=(last.weekday() + 1) % 7)
    monday = sunday - timedelta(days=6)
    weekly_done = sunday in archive_dates(archive, "4.9")
    return {"daily": [d.strftime("%d.%m.%Y") for d in daily],
            "week": None if weekly_done else [monday.strftime("%d.%m.%Y"), sunday.strftime("%d.%m.%Y")]}


# ---------- архив ----------

def archive_folder(archive: Path, name: str) -> Path:
    """Папка архива для отправленного файла: РБО <год>\\<тип>\\<раздел>\\<месяц> — существующая папка месяца,
    иначе новая (с годом в имени, если так названа последняя папка раздела)."""
    section, day = section_of(name), name_date(name)
    if not section or not day:
        raise ValueError(f"Не понимаю, куда положить {name}")
    kind, folder = SECTIONS[section][2]
    base = archive / f"РБО {day.year}" / kind / folder
    month = MONTHS[day.month - 1]
    if base.is_dir():
        for d in base.iterdir():
            if d.is_dir() and d.name.lower().startswith(month.lower()):
                return d
    # Новая папка месяца — как последняя созданная папка месяца этого раздела (в этом году, иначе в прошлом):
    # тот же регистр первой буквы и год в имени, если он там есть («Ноябрь», «ноябрь», «Ноябрь 2026»)
    refs = []
    for year in (day.year, day.year - 1):
        y_kind = archive / f"РБО {year}" / kind
        for sec in [y_kind / folder, y_kind / folder.replace(".", ",")]:
            if sec.is_dir():
                refs += [d for d in sec.iterdir() if d.is_dir() and any(d.name.lower().startswith(m.lower()) for m in MONTHS)]
        if refs:
            break
    latest = max(refs, key=lambda d: d.stat().st_ctime, default=None)
    if latest is not None:
        if latest.name[:1].islower():
            month = month.lower()
        if re.search(r"\d{4}", latest.name):
            month = f"{month} {day.year}"
    return base / month


def move_to_archive(path: Path, archive: Path) -> Path:
    target_dir = archive_folder(archive, path.name)
    target_dir.mkdir(parents=True, exist_ok=True)
    target = target_dir / path.name
    if target.exists() and target.read_bytes() == path.read_bytes():  # это и был файл из архива — копия не нужна
        path.unlink()
        return target
    if target.exists():  # повторная отправка: прежний файл не теряем
        target.replace(target.with_name(f"{target.stem} (заменён {datetime.now():%d.%m %H-%M}){target.suffix}"))
    shutil.move(str(path), str(target))  # папка программы и архив — обычно один сервер, но не обязательно
    return target
