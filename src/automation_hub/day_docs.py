"""Вкладка «Документы дня»: пачка документов за день одним PDF — на принтер или в просмотр (только чтение АБС).

Порядок пачки (инструкция заказчика 21.10.2026): титульный лист, сводный мемориальный ордер (по сотрудникам),
ордер по переоценке позиционных счетов, документы проводок «конвертация» (кроме iBank), клиринг-гросс входящие
и исходящие, SWIFT (RUB), выписки счетов комиссий 606 (KGS, только с движением; короткие — по две на лист).
Отчёты АБС правятся в Excel (day_docs_xls.ps1) и сохраняются в PDF; склейка и печать — как во «Выписках».
"""
from __future__ import annotations

import json
import shutil
import subprocess
import tempfile
from datetime import date, datetime
from pathlib import Path
from typing import Any, Callable

from .memorial_order_xls import process_memorial_order_xls
from .statements import _worker, print_pdf
from .tolubay import ProtocolError

XLS_SCRIPT = Path(__file__).with_name("day_docs_xls.ps1")
ACCOUNTS = ["1166060300000285", "1166060200006019", "1166060200006120", "1166060200007736", "1166060100016193",
            "1166060100016294"]
CONVERSION = "конвертация"  # «Комментарий» в опердневнике
PARTS = {  # ключ: название в итоге
    "title": "Титульный лист", "memorial": "Сводный мемориальный ордер", "reval": "Ордер по переоценке",
    "conv": "Конвертации (опердневник)", "cg_in": "Клиринг-гросс входящие", "cg_out": "Клиринг-гросс исходящие",
    "swift": "SWIFT (RUB)", "accounts": "Выписки счетов 606",
}
MONTHS = ["январь", "февраль", "март", "апрель", "май", "июнь", "июль", "август", "сентябрь", "октябрь", "ноябрь",
          "декабрь"]  # как в образце титульного листа: «01 октябрь 2026г.»
FONTS = Path(r"C:\Windows\Fonts")
# образец заказчика «титульный лист док дня.doc», сохранённый Word в PDF как есть (21.10.2026: шрифты и положение
# не менять) — в нём заменяется только дата
TITLE_TEMPLATE = Path(__file__).with_name("day_docs_title.pdf")


def title_pdf(day_text: str, out: str) -> int:
    """Титульный лист — образец заказчика один в один, своя только дата («Дата: 20 октябрь 2026г.»)."""
    from .statements import _fitz

    fitz = _fitz()
    day = datetime.strptime(day_text, "%d.%m.%Y").date()
    doc = fitz.open(str(TITLE_TEMPLATE))
    page = doc[0]
    span = next(s for b in page.get_text("dict")["blocks"] for line in b.get("lines", []) for s in line["spans"]
                if "Дата:" in s["text"])
    left = page.search_for("Дата:")[0].x0
    box = fitz.Rect(left - 1, span["bbox"][1], span["bbox"][2] + 60, span["bbox"][3])
    page.add_redact_annot(box, fill=(1, 1, 1))
    page.apply_redactions()
    page.insert_text((left, span["origin"][1]), f"Дата: {day.day:02} {MONTHS[day.month - 1]} {day.year}г.",
                     fontsize=span["size"], fontname="tr", fontfile=str(FONTS / "times.ttf"))
    doc.save(out)
    return len(doc)


def _excel(items: list[dict[str, Any]], work: Path) -> dict[int, dict[str, Any]]:
    """Правка книг в Excel и PDF; итог по каждой книге (по её номеру id)."""
    if not items:
        return {}
    job = work / "excel.json"
    job.write_text(json.dumps(items, ensure_ascii=False), encoding="utf-8")
    done = subprocess.run(
        ["powershell.exe", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-File", str(XLS_SCRIPT),
         "-Job", str(job)], capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=900,
        creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0), check=False)
    results = {}
    for line in done.stdout.splitlines():
        if line.startswith("JSON "):
            info = json.loads(line[5:])
            results[int(info["id"])] = info
    if not results:
        raise ValueError(f"Excel не обработал отчёты: {(done.stderr or done.stdout).strip()[:300]}")
    return results


def _account_moves(path: Path, day: date) -> int:
    import xlrd

    sheet = xlrd.open_workbook(str(path)).sheet_by_index(0)
    return sum(1 for r in range(sheet.nrows) if str(sheet.cell_value(r, 0)).startswith(f"{day:%Y-%m-%d}"))


def _memorial_moves(path: Path) -> bool:
    """Есть ли проводки в ордере сотрудника: у пустого строка «Итого по» без суммы."""
    import xlrd

    sheet = xlrd.open_workbook(str(path)).sheet_by_index(0)
    for r in range(sheet.nrows):
        row = [v for v in sheet.row_values(r) if str(v).strip()]
        if row and str(row[0]).strip().startswith("Итого по") and len(row) > 1:
            return True
    return False


def _cg_rows(path: Path) -> int:
    """Строк переводов в отчёте клиринг-гросс (между заголовком и строкой «Кол-во»)."""
    import openpyxl

    wb = openpyxl.load_workbook(path, read_only=True)
    wb.worksheets[0].reset_dimensions()  # размер листа в файле АБС неверный (7 строк при 31) — читаем до конца
    try:
        count = 0
        for row in wb.worksheets[0].iter_rows(min_row=2, max_col=1, values_only=True):
            if str(row[0] or "").strip().startswith("Кол-во"):
                break
            count += bool(str(row[0] or "").strip())
        return count
    finally:
        wb.close()


def _swift_rows(path: Path) -> int:
    """Переводов в отчёте SWIFT: число после последнего «Количество:» (строка ИТОГО)."""
    import xlrd

    sheet = xlrd.open_workbook(str(path)).sheet_by_index(0)
    total = 0
    for r in range(sheet.nrows):
        row = sheet.row_values(r)
        for c, value in enumerate(row):
            if str(value).strip().startswith("Количество"):
                total = int(next((v for v in row[c + 1:] if isinstance(v, float)), 0))
    return total


def _compose(jobs: list[dict[str, Any]], work: Path, name: str, printer: str, preview: Path | None) -> int:
    """Склеить куски по порядку (половинки — по две на лист) и напечатать или положить в preview."""
    job_file = work / "job.json"
    job_file.write_text(json.dumps(jobs, ensure_ascii=False), encoding="utf-8")
    combined = work / name
    pages = _worker("compose", str(job_file), str(combined))
    if preview is not None:
        shutil.copyfile(combined, preview)
    else:
        print_pdf(combined, printer, work)
    return pages


def run_day_docs(client: Any, *, day: date, parts: set[str], printer: str, preview: Path | None = None,
                 **kw: Any) -> dict[str, Any]:
    """Скачать отмеченные части за день, оформить, склеить по порядку и напечатать (или в preview)."""
    _worker("check", timeout=120)  # библиотека PDF работает на этом ПК — до долгих запросов к АБС
    work = Path(tempfile.mkdtemp(prefix="tolubay-docday-"))
    try:
        summary, jobs = _day_jobs(client, day=day, parts=parts, work=work, **kw)
        if not jobs:
            return {**summary, "pages": 0}
        return {**summary, "pages": _compose(jobs, work, f"Документы дня {summary['day']}.pdf", printer, preview)}
    finally:
        shutil.rmtree(work, ignore_errors=True)


def _day_jobs(client: Any, *, day: date, parts: set[str], users: list[dict[str, str]],
              memorial_fields: Callable[[str, str], dict[str, str]], memorial_action: str,
              work: Path) -> tuple[dict[str, Any], list[dict[str, Any]]]:
    """Части за день в папке work: итог и куски для склейки по порядку (первый — титульный лист, если отмечен)."""
    day_text = day.strftime("%d.%m.%Y")
    status: dict[str, str] = {}  # часть → что получилось (для итога)
    notes: list[str] = []
    def safe(task: Callable[[Any], Any]) -> Callable[[Any], Any]:
        def run(c: Any) -> Any:
            try:
                return task(c)
            except (ProtocolError, ValueError, OSError) as exc:  # одна часть не должна срывать остальные
                return exc
        return run

    def cg_both(c: Any) -> list[Path]:  # одно задание АБС за другим: ключ задания у обоих одинаковый
        return [c.clearing_gross_report(day, 1, 2, work / "cg_in"), c.clearing_gross_report(day, 2, 3, work / "cg_out")]

    def conversions(c: Any) -> list[Any]:
        found = [t for t in c.find_transactions(day_text, comment=CONVERSION)
                 if str(t.get("UserFullName") or "").strip().casefold() != "ibank"]
        found.sort(key=lambda t: (str(t.get("OperationDate") or ""), int(t.get("Position") or 0), int(t.get("Positionn") or 0)))
        out = []
        for t in found:
            try:
                out.append(c.transaction_document_pdf(t, work, kinds=("Мемориальный ордер", "Платежное поручение")))
            except (ProtocolError, ValueError) as exc:
                out.append(ProtocolError(f"проводка № {str(t.get('DocumentNo') or '').strip()}: {exc}"))
        return out

    tasks: dict[str, Callable[[Any], Any]] = {}
    for u in users if "memorial" in parts else []:
        tasks[f"memorial:{u['id']}"] = (lambda uid: lambda c: c.execute_report(
            memorial_action, memorial_fields(uid, day_text), work / f"mo-{uid}", fallback_name="Сводный мемориальный ордер").path)(u["id"])
    if "reval" in parts:
        tasks["reval"] = lambda c: c.revaluation_order_xls(day, work / "reval")
    if "conv" in parts:
        tasks["conv"] = conversions
    if parts & {"cg_in", "cg_out"}:
        tasks["cg"] = cg_both
    if "swift" in parts:
        tasks["swift"] = lambda c: c.swift_report_xls(day, work / "swift")
    for a in ACCOUNTS if "accounts" in parts else []:
        tasks[f"acc:{a}"] = (lambda acc: lambda c: c.account_statement_xls(acc, day, work / f"acc-{acc}", 417))(a)
    got = dict(zip(tasks, client.parallel([safe(t) for t in tasks.values()]))) if tasks else {}

    excel: list[dict[str, Any]] = []  # книги для Excel; номер в списке — id

    def add(part: str, src: Path, kind: str) -> None:
        excel.append({"id": len(excel), "part": part, "kind": kind, "src": str(src),
                      "pdf": str(src.with_suffix(".pdf")), "day": day_text})

    memorial_ok, memorial_empty = 0, []
    for u in users if "memorial" in parts else []:
        result = got[f"memorial:{u['id']}"]
        if isinstance(result, Exception):
            notes.append(f"Мемориальный ордер {u['name']}: {result}")
            continue
        if not _memorial_moves(result):  # нет движений — не печатаем
            memorial_empty.append(u["name"])
            continue
        try:
            process_memorial_order_xls(result)  # «Исполнитель»/«Контролер», как на вкладке «Мемориальный ордер»
        except Exception as exc:  # noqa: BLE001 — нет проводок у сотрудника и т.п.: в итог, без остановки
            notes.append(f"Мемориальный ордер {u['name']}: {exc}")
            continue
        memorial_ok += 1
        add("memorial", result, "plain")
    if "memorial" in parts:
        status["memorial"] = f"сотрудников: {memorial_ok} из {len(users)}" if users else "не выбраны сотрудники"
        if memorial_empty:
            status["memorial"] += f" (без проводок, не печатается: {', '.join(memorial_empty)})"
    if "reval" in parts:
        if isinstance(got["reval"], Exception):
            status["reval"] = f"ошибка: {got['reval']}"
        else:
            add("reval", got["reval"], "reval")
    if "cg" in got:
        if isinstance(got["cg"], Exception):
            for part in parts & {"cg_in", "cg_out"}:
                status[part] = f"ошибка: {got['cg']}"
        else:
            for part, path in zip(("cg_in", "cg_out"), got["cg"]):
                if part not in parts:
                    continue
                rows = _cg_rows(path)
                status[part] = f"переводов: {rows}" if rows else "переводов нет — не печатается"
                if rows:
                    add(part, path, "cg")
    if "swift" in parts:
        if isinstance(got["swift"], Exception):
            status["swift"] = f"ошибка: {got['swift']}"
        else:
            rows = _swift_rows(got["swift"])
            status["swift"] = f"переводов: {rows}" if rows else "переводов нет — не печатается"
            if rows:
                add("swift", got["swift"], "swift")
    moved = 0
    for a in ACCOUNTS if "accounts" in parts else []:
        result = got[f"acc:{a}"]
        if isinstance(result, Exception):
            notes.append(f"Выписка {a}: {result}")
        elif _account_moves(result, day):
            moved += 1
            add("accounts", result, "account")
    if "accounts" in parts:
        status["accounts"] = f"с движением: {moved} из {len(ACCOUNTS)}"

    done = _excel(excel, work)
    jobs: list[dict[str, Any]] = []
    if "title" in parts:
        title = work / "title.pdf"
        _worker("title", day_text, str(title))
        jobs.append({"pdf": str(title), "top_half": False, "whole": True})
        status["title"] = "готов"

    def put(part: str) -> None:
        for item in excel:
            if item["part"] != part:
                continue
            info = done.get(item["id"])
            if not info or not info.get("ok"):
                notes.append(f"{PARTS[part]} ({Path(item['src']).name}): Excel — {(info or {}).get('error', 'нет ответа')}")
                continue
            # отчёты — каждый лист как есть; выписки счетов — короткие по две на лист, ужатие не мельче 85% (заказчик)
            jobs.append({"pdf": item["pdf"], "top_half": False, "whole": item["kind"] != "account", "min_scale": 0.85})

    for part in ("memorial", "reval"):
        put(part)
    if "conv" in parts:
        result = got["conv"]
        if isinstance(result, Exception):
            status["conv"] = f"ошибка: {result}"
        else:
            docs = [r for r in result if not isinstance(r, Exception)]
            notes += [f"Конвертации: {r}" for r in result if isinstance(r, Exception)]
            status["conv"] = f"документов: {len(docs)}" if docs else "проводок (кроме iBank) нет"
            jobs += [{"pdf": str(d), "top_half": False} for d in docs]
    for part in ("cg_in", "cg_out", "swift", "accounts"):
        put(part)
    for part in ("reval", "cg_in", "cg_out", "swift"):
        if part in parts and part not in status:
            status[part] = "готов"
    summary = {"day": day_text, "parts": [{"part": PARTS[p], "status": status.get(p, "")} for p in PARTS if p in parts],
               "notes": notes}
    return summary, jobs


def run_days(client: Any, *, days: list[date], parts: set[str], printer: str, preview: Path | None = None,
             **kw: Any) -> dict[str, Any]:
    """«С … по …»: дни по порядку, у каждого свой титульный лист. Выходные пропускаются; день, где кроме титульного
    листа ничего нет (праздник), — тоже. Склейка — одна на весь период: половинки (документы конвертаций, короткие
    выписки) разных дней ложатся на один лист, пустых половин не остаётся (заказчик 21.10.2026)."""
    _worker("check", timeout=120)
    work = Path(tempfile.mkdtemp(prefix="tolubay-docdays-"))
    results: list[dict[str, Any]] = []
    jobs: list[dict[str, Any]] = []
    try:
        for day in days:
            if day.weekday() >= 5:
                continue
            folder = work / f"{day:%Y%m%d}"
            folder.mkdir()
            one, day_jobs = _day_jobs(client, day=day, parts=parts, work=folder, **kw)
            if parts != {"title"} and len(day_jobs) <= int("title" in parts):
                one["skipped"] = "операций нет — не печатается"
            else:
                jobs += day_jobs
            results.append(one)
        pages = _compose(jobs, work, f"Документы дня {days[0]:%d.%m.%Y}-{days[-1]:%d.%m.%Y}.pdf", printer,
                         preview) if jobs else 0
        return {"days": results, "pages": pages}
    finally:
        shutil.rmtree(work, ignore_errors=True)
