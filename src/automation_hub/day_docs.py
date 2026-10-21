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


def run_day_docs(client: Any, *, day: date, parts: set[str], users: list[dict[str, str]],
                 memorial_fields: Callable[[str, str], dict[str, str]], memorial_action: str, printer: str,
                 preview: Path | None = None) -> dict[str, Any]:
    """Скачать отмеченные части за день, оформить, склеить по порядку и напечатать (или в preview)."""
    _worker("check", timeout=120)  # библиотека PDF работает на этом ПК — до долгих запросов к АБС
    day_text = day.strftime("%d.%m.%Y")
    work = Path(tempfile.mkdtemp(prefix="tolubay-docday-"))
    status: dict[str, str] = {}  # часть → что получилось (для итога)
    notes: list[str] = []
    try:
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
                # отчёты — каждый лист как есть; выписки счетов — короткие по две на лист
                jobs.append({"pdf": item["pdf"], "top_half": False, "whole": item["kind"] != "account"})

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
        if not jobs:
            return {**summary, "pages": 0}
        job_file = work / "job.json"
        job_file.write_text(json.dumps(jobs, ensure_ascii=False), encoding="utf-8")
        combined = work / f"Документы дня {day_text}.pdf"
        pages = _worker("compose", str(job_file), str(combined))
        if preview is not None:
            shutil.copyfile(combined, preview)
        else:
            print_pdf(combined, printer, work)
        return {**summary, "pages": pages}
    finally:
        shutil.rmtree(work, ignore_errors=True)


def run_days(client: Any, *, days: list[date], parts: set[str], printer: str, preview: Path | None = None,
             **kw: Any) -> dict[str, Any]:
    """«С … по …»: пачка за каждый день отдельно, по порядку. Выходные пропускаются; день, где кроме титульного
    листа ничего нет (праздник), — тоже. Просмотр — все дни одним PDF; печать — день за днём."""
    work = Path(tempfile.mkdtemp(prefix="tolubay-docdays-"))
    results: list[dict[str, Any]] = []
    jobs: list[dict[str, Any]] = []
    try:
        for day in days:
            if day.weekday() >= 5:
                continue
            pdf = work / f"{day:%Y%m%d}.pdf"  # сначала в файл: пустой день не печатаем
            one = run_day_docs(client, day=day, parts=parts, printer=printer, preview=pdf, **kw)
            if parts != {"title"} and one.get("pages", 0) <= int("title" in parts):
                one = {**one, "pages": 0, "skipped": "операций нет — не печатается"}
            elif one.get("pages"):
                if preview is None:
                    print_pdf(pdf, printer, work)
                jobs.append({"pdf": str(pdf), "top_half": False, "whole": True})
            results.append(one)
        pages = sum(int(r.get("pages") or 0) for r in results)
        if preview is not None and jobs:
            job_file = work / "job.json"
            job_file.write_text(json.dumps(jobs, ensure_ascii=False), encoding="utf-8")
            _worker("compose", str(job_file), str(preview))
        return {"days": results, "pages": pages}
    finally:
        shutil.rmtree(work, ignore_errors=True)
