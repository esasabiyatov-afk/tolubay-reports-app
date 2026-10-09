"""Аккуратная запись книги «Пассив» (в т.ч. на сетевом диске): ничего не портить в чужих листах и не оставлять полуфайл.

Порядок: Python считает лист на черновике (openpyxl) → значения переносятся в копию книги самим Excel
(книга сохраняется без потерь: настройки печати, формулы, оформление) → проверка, что остальные листы
не изменились → резервная копия → подмена файла одним действием.
"""
from __future__ import annotations

import json
import os
from copy import copy
import shutil
import subprocess
from datetime import date, datetime
from pathlib import Path
from typing import Any

import openpyxl

from .passive_xlsx import (BLOCK1_FIRST, BLOCK1_LAST, BLOCKS, EMPLOYEE_ROWS, MARGIN_CM, NAME_COLUMNS, PRINT_AREA,
                           _find_template, sheet_name, write_day_sheet)

BUSY = "Книга «{name}» занята (открыта в Excel у вас или у коллеги). Закройте её и нажмите «Сформировать» ещё раз."
EXCEL_SCRIPT = Path(__file__).with_name("passive_excel.ps1")


BACKUP_DAYS = 5  # резервные копии книг старше — удаляем (решение пользователя)


def prune_backups(backup_dir: Path) -> None:
    limit = datetime.now().timestamp() - BACKUP_DAYS * 86400
    for old in backup_dir.glob("*.xlsx"):
        try:
            if old.stat().st_mtime < limit:
                old.unlink()
        except OSError:
            pass  # занятый файл удалим в другой раз


def ensure_free(book: Path) -> None:
    """Книга открыта в Excel (у нас или по сети) — сразу сказать, до долгого скачивания."""
    if (book.parent / f"~${book.name}").exists():  # Excel держит такой файл-замок, пока книга открыта
        raise ValueError(BUSY.format(name=book.name))
    try:
        with open(book, "r+b"):
            pass
    except PermissionError as exc:
        raise ValueError(BUSY.format(name=book.name)) from exc


def create_month_book(prev: Path, book: Path, work_dir: Path) -> None:
    """Книга нового месяца = копия книги прошлого месяца, где оставлен только последний лист (образец для первого дня).
    Прошлую книгу не меняем; новую кладём одним действием и только если её ещё нет."""
    stamp = datetime.now().strftime("%Y%m%d%H%M%S%f")
    draft = work_dir / f"new-month-{stamp}.xlsx"
    incoming = book.with_name(f"~new-{stamp}-{book.name}")
    wb = openpyxl.load_workbook(prev)
    try:
        for ws in wb.worksheets[:-1]:
            wb.remove(ws)
        wb.active = 0
        wb.save(draft)
    finally:
        wb.close()
    try:
        book.parent.mkdir(parents=True, exist_ok=True)
        shutil.copyfile(draft, incoming)
        if book.exists():  # пока готовили, книгу создал коллега — её не трогаем
            return
        os.replace(incoming, book)
    finally:
        for temp in (draft, incoming):
            if temp.exists():
                temp.unlink()


def _copy_sheet(src: Any, dst: Any) -> None:
    """Лист целиком в другую книгу: значения и формулы как есть, оформление, объединения, размеры, макет печати."""
    for (row, col), cell in src._cells.items():  # noqa: SLF001
        new = dst.cell(row=row, column=col, value=cell.value)
        if cell.has_style:
            new.font, new.border, new.fill = copy(cell.font), copy(cell.border), copy(cell.fill)
            new.number_format, new.alignment, new.protection = cell.number_format, copy(cell.alignment), copy(cell.protection)
    for merged in src.merged_cells.ranges:
        dst.merge_cells(str(merged))
    for key, dim in src.column_dimensions.items():
        target = dst.column_dimensions[key]
        target.width, target.hidden, target.min, target.max = dim.width, dim.hidden, dim.min, dim.max
    for key, dim in src.row_dimensions.items():
        dst.row_dimensions[key].height, dst.row_dimensions[key].hidden = dim.height, dim.hidden
    dst.page_setup.orientation, dst.page_setup.paperSize = src.page_setup.orientation, src.page_setup.paperSize
    dst.page_setup.fitToWidth, dst.page_setup.fitToHeight, dst.page_setup.scale = (
        src.page_setup.fitToWidth, src.page_setup.fitToHeight, src.page_setup.scale)
    dst.sheet_properties.pageSetUpPr = copy(src.sheet_properties.pageSetUpPr)
    dst.page_margins, dst.print_options = copy(src.page_margins), copy(src.print_options)
    if src.print_area:
        dst.print_area = src.print_area
    dst.sheet_view.zoomScale, dst.sheet_view.showGridLines = src.sheet_view.zoomScale, src.sheet_view.showGridLines
    dst.freeze_panes = src.freeze_panes


def copy_to_book(book: Path, sheet: str, target: Path, work_dir: Path, backup_dir: Path) -> None:
    """Копирует готовый лист дня из книги «пассив» в другую книгу (Actpass). Лист с тем же именем там заменяется,
    остальные листы проверяются до ячейки; запись — как у пассива: копия → проверка → резервная копия → подмена."""
    ensure_free(target)
    stamp = f"{datetime.now():%H%M%S}-{os.getpid()}"
    original = work_dir / f"~исходная {stamp} {target.name}"
    draft = work_dir / f"~копия {stamp} {target.name}"
    try:
        shutil.copy2(target, original)
        source = openpyxl.load_workbook(book)
        src = next(ws for ws in source.worksheets if ws.title.strip() == sheet)
        wb = openpyxl.load_workbook(original)
        old = [ws for ws in wb.worksheets if ws.title.strip() == sheet]
        index = wb.index(old[0]) if old else len(wb.worksheets)
        for ws in old:
            wb.remove(ws)
        _copy_sheet(src, wb.create_sheet(sheet, index))
        wb.save(draft)
        _check(original, draft, datetime.strptime(sheet, "%d%m%Y").date(), {})
        copied = next(ws for ws in openpyxl.load_workbook(draft).worksheets if ws.title == sheet)
        want, got = _values(src), _values(copied)
        if want.keys() != got.keys() or any(not _same(want[key], got[key]) for key in want):
            raise ValueError("лист скопировался не полностью, книга не изменена")
        ensure_free(target)
        if os.path.getmtime(target) != os.path.getmtime(original):
            raise ValueError("книгу изменили во время копирования, нажмите «Сформировать» ещё раз")
        backup_dir.mkdir(parents=True, exist_ok=True)
        shutil.copy2(original, backup_dir / f"{target.stem} {datetime.now():%Y-%m-%d %H-%M-%S}{target.suffix}")
        prune_backups(backup_dir)
        incoming = target.parent / f"~actpass-запись-{os.getpid()}.tmp"
        try:
            shutil.copyfile(draft, incoming)
            os.replace(incoming, target)
        except PermissionError as exc:
            raise ValueError(BUSY.format(name=target.name)) from exc
        finally:
            if incoming.exists():
                incoming.unlink()
    finally:
        for temp in (original, draft):
            try:
                temp.unlink(missing_ok=True)
            except OSError:
                pass


def has_day_sheet(book: Path, day: date) -> bool:
    wb = openpyxl.load_workbook(book, read_only=True)
    try:
        return any(name.strip() == sheet_name(day) for name in wb.sheetnames)
    finally:
        wb.close()


def _values(ws: Any) -> dict[tuple[int, int], Any]:
    # только заполненные; ячейка с пустой строкой "" = пустая (openpyxl при сохранении пишет её как пустую — это не изменение)
    return {key: cell.value for key, cell in ws._cells.items() if cell.value is not None and cell.value != ""}  # noqa: SLF001


def _same(a: Any, b: Any) -> bool:
    """Текст и формулы — один в один; числа — с допуском: Excel-файл хранит дроби с 15–17 знаками,
    и при пересохранении последний знак может округлиться (3686779.5238980004 → 3686779.523898)."""
    if isinstance(a, (int, float)) and isinstance(b, (int, float)) and not isinstance(a, bool):
        return abs(a - b) <= 1e-6 * max(1.0, abs(a))
    return a == b


def _input_cells(data: dict[str, Any]) -> list[tuple[str, bool]]:
    """Все ячейки, которые приложение заполняет в листе дня: (адрес, есть ли у ячейки жирность)."""
    cells: list[tuple[str, bool]] = []
    for name_col, sum_col, first, last in BLOCKS.values():
        cells += [(f"{col}{row}", True) for row in range(first, last + 1) for col in (name_col, sum_col)]
    cells += [(f"{col}{row}", False) for row in range(BLOCK1_FIRST, BLOCK1_LAST + 1) for col in "BCDEF"]
    for first, last, _ in EMPLOYEE_ROWS.values():
        cells += [(f"{col}{row}", False) for row in range(first, last + 1) for col in "MN"]
    cells += [(address, False) for address in (data.get("cells") or {})]
    return cells


def _check(original: Path, written: Path, day: date, expected: dict[str, Any]) -> None:
    """Остальные листы совпадают с исходной книгой до ячейки; в листе дня стоят именно рассчитанные значения."""
    before = openpyxl.load_workbook(original)
    after = openpyxl.load_workbook(written)
    target = sheet_name(day)
    names_before = [ws.title for ws in before.worksheets]
    names_after = [ws.title for ws in after.worksheets]
    added = [name for name in names_after if name not in names_before]
    if [name for name in names_after if name in names_before] != names_before or any(n.strip() != target for n in added) \
            or not any(name.strip() == target for name in names_after):
        raise ValueError("Проверка не прошла: изменился состав листов. Книга не изменена.")
    for ws in before.worksheets:
        if ws.title.strip() == target:
            continue
        old, new = _values(ws), _values(after[ws.title])
        if old.keys() != new.keys() or any(not _same(old[key], new[key]) for key in old):
            raise ValueError(f"Проверка не прошла: изменился лист «{ws.title.strip()}». Книга не изменена.")
    day_sheet = next(ws for ws in after.worksheets if ws.title.strip() == target)
    for address, value in expected.items():
        if not _same(value, day_sheet[address].value):
            raise ValueError(f"Проверка не прошла: в ячейке {address} не то значение. Книга не изменена.")


EXCEL_TIMEOUT = 90  # секунд; неактивированный Excel может повиснуть на окне «Активируйте Office»


def _excel_pids() -> set[int]:
    listing = subprocess.run(
        ["tasklist", "/FI", "IMAGENAME eq EXCEL.EXE", "/FO", "CSV", "/NH"], capture_output=True, text=True,
        errors="replace", creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0), check=False,
    ).stdout
    return {int(line.split('","')[1]) for line in listing.splitlines() if line.startswith('"EXCEL.EXE"')}


def _excel_write(book: Path, plan: dict[str, Any], plan_path: Path) -> None:
    """Перенос значений самим Excel. Если Excel завис (окно активации и т.п.) — снимаем только наш Excel."""
    plan_path.write_text(json.dumps(plan, ensure_ascii=False), encoding="utf-8")
    before = _excel_pids()
    try:
        completed = subprocess.run(
            ["powershell.exe", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass",
             "-File", str(EXCEL_SCRIPT), "-Book", str(book), "-Plan", str(plan_path)],
            capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=EXCEL_TIMEOUT,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0), check=False,
        )
    except subprocess.TimeoutExpired as exc:
        for pid in _excel_pids() - before:  # Excel, запущенный нами; открытые человеком книги не трогаем
            subprocess.run(["taskkill", "/PID", str(pid), "/F"], capture_output=True,
                           creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0), check=False)
        raise ValueError(f"Excel не ответил за {EXCEL_TIMEOUT} с (возможно, окно активации Office)") from exc
    if completed.returncode or "OK" not in completed.stdout:
        detail = completed.stderr.strip() or completed.stdout.strip() or "неизвестная ошибка Excel"
        raise ValueError(f"Excel не смог записать лист: {detail[:300]}")


def safe_write(
    book: Path, day: date, data: dict[str, Any], work_dir: Path, backup_dir: Path, *, writer: str = "python"
) -> tuple[str, list[str], str]:
    """Возвращает (имя листа, замечания, путь резервной копии).

    writer="python" — книгу сохраняет openpyxl (быстро, Excel не нужен; теряются только служебные настройки
    драйвера принтера, макет печати и формулы остаются). writer="excel" — значения переносит сам Excel;
    если он не справился за EXCEL_TIMEOUT, автоматически пишем через Python.
    """
    work_dir.mkdir(parents=True, exist_ok=True)
    backup_dir.mkdir(parents=True, exist_ok=True)
    stamp = f"{datetime.now():%H%M%S}-{os.getpid()}"
    original = work_dir / f"~исходная {stamp} {book.name}"
    draft = work_dir / f"~расчёт {stamp} {book.name}"
    result = work_dir / f"~запись {stamp} {book.name}"
    plan_path = work_dir / f"~план {stamp}.json"
    try:
        shutil.copy2(book, original)  # дальше работаем только с копиями; сетевой файл читается один раз
        shutil.copy2(original, draft)
        sheet, notes = write_day_sheet(draft, day, data)  # расчёт: какие значения куда

        calc_book = openpyxl.load_workbook(draft)
        calc = next(ws for ws in calc_book.worksheets if ws.title.strip() == sheet)
        source = openpyxl.load_workbook(original, read_only=True)
        try:
            template = _find_template(source, day).title
        finally:
            source.close()  # иначе файл остаётся занятым до конца работы приложения
        cells, expected = [], {}
        for address, has_bold in _input_cells(data):
            value = calc[address].value
            expected[address] = value
            if isinstance(value, (date, datetime)):  # дата → число дней Excel (формат ячейки из образца сохраняется)
                value = (datetime(value.year, value.month, value.day) - datetime(1899, 12, 30)).days
            cells.append({"a": address, "v": value, "b": bool(calc[address].font.b) if has_bold else None})
        final = draft  # книга, сохранённая Python (openpyxl)
        if writer == "excel":
            try:
                shutil.copy2(original, result)
                widths = {col: calc.column_dimensions[col].width for col in NAME_COLUMNS if calc.column_dimensions[col].width}
                _excel_write(result, {"sheet": sheet, "template": template, "cells": cells, "widths": widths,
                                      "margin_cm": MARGIN_CM, "print_area": PRINT_AREA}, plan_path)
                final = result
            except ValueError as exc:  # завис/ошибка Excel — берём книгу, сохранённую Python
                notes.append(f"{exc}; книга записана без Excel.")
        _check(original, final, day, expected)

        ensure_free(book)  # за минуту сборки книгу могли открыть
        if os.path.getmtime(book) != os.path.getmtime(original):
            raise ValueError("Книгу изменили, пока шло формирование (кто-то сохранил её). Нажмите «Сформировать» ещё раз.")
        backup = backup_dir / f"{book.stem} {datetime.now():%Y-%m-%d %H-%M-%S}{book.suffix}"
        shutil.copy2(original, backup)
        prune_backups(backup_dir)
        incoming = book.parent / f"~пассив-запись-{os.getpid()}.tmp"
        try:
            shutil.copyfile(final, incoming)
            os.replace(incoming, book)  # подмена одним действием: на диске всегда или старая, или новая книга целиком
        except PermissionError as exc:
            raise ValueError(BUSY.format(name=book.name)) from exc
        finally:
            if incoming.exists():
                incoming.unlink()
    finally:
        for temp in (original, draft, result, plan_path):
            try:
                temp.unlink(missing_ok=True)
            except OSError:
                pass  # временный файл в своей папке — не повод ломать формирование
    return sheet, notes, str(backup)
