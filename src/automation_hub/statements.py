"""Вкладка «Выписки»: клиенты из шаблона → сводные выписки по счетам с движением за день и платёжки их переводов.

Всё печатается из PDF без Excel: половинки (короткая выписка, одна копия платёжки) собираются по две на лист А4
с линией отреза посередине. Скачанные файлы — во временной папке и удаляются сразу после сборки.
"""
from __future__ import annotations

import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any

from .tolubay import ProtocolError

PRINT_SCRIPT = Path(__file__).with_name("print_images.ps1")
FOOTER = "Дата печати"  # подвал сводной выписки внизу страницы — не считается содержимым
HALF_GAP = 6  # пт: запас под линию отреза
# Балансовые группы счетов клиентов (юр. и физ. лица): счёт-корреспондент из них = перевод между клиентами банка.
# Меняются на вкладке «Выписки»; 21199 (транзит гросс/клиринг), 60603 (комиссия), 10001 (касса) сюда не входят.
TRANSFER_GROUPS = ["20002", "20003", "20004", "20507", "20201", "20202", "20203", "20204", "20212", "20303", "20512"]


def _osv(client: Any, rules: dict[str, Any], groups: list[str], start: str, end: str, work: Path) -> list[dict[str, Any]]:
    """Счета из оборотно-сальдовой ведомости: номер, название, валюта, есть ли обороты за период."""
    import xlrd

    path = client.execute_report(
        "TurnoverBalanceSheetByAccountsReport",
        {
            "Branch.All": "True", "Branch.Value": rules["branch_id"], "Office.All": "False", "Office.Value": rules["office_id"],
            "Currency.All": "True", "Currency.Value": rules["currency_id"], "BalanceGroups.Value": ",".join(groups),
            "AccountGroups.Value": "", "IncludeFinalTurnovers.Value": "false", "IncludeSummariesByAllAccounts.Value": "",
            "DisplayCalculationsInNationalCurrency.Value": "false",
            "Period.StartDate": start, "Period.EndDate": end, "Value": "XLS",
        },
        work,
        fallback_name="osv",
    ).path
    sheet = xlrd.open_workbook(str(path)).sheet_by_index(0)
    header = " ".join(str(c.value) for index in range(min(sheet.nrows, 10)) for c in sheet.row(index))
    if "Обороты" not in header or "Дебет" not in header:
        raise ValueError("Ведомость АБС изменила формат: не найдены колонки «Обороты / Дебет / Кредит»")
    accounts = []
    branch = ""  # филиал из строки «Филиал | <название>» над его счетами — владелец собственных счетов банка
    for index in range(sheet.nrows):
        row = [cell.value for cell in sheet.row(index)]
        number = str(row[0]).strip()
        if number == "Филиал":
            branch = next((" ".join(str(v).split()) for v in row[1:] if str(v).strip()), "")
        elif len(number) >= 15 and number[:4].isdigit() and str(row[2]).strip():
            moved = any(isinstance(row[col], float) and abs(row[col]) > 0.004 for col in (5, 6))
            currency = int(float(row[1])) if isinstance(row[1], float) or str(row[1]).replace(".0", "").isdigit() else 417
            accounts.append({"account": number, "name": client_name(str(row[2])), "moved": moved, "currency": currency,
                             "branch": branch})
    return accounts


def client_name(account_name: str) -> str:
    """«ОсОО "Хаустер Трейдинг", Расчетный счет для коммерческих организаций, KGS» → «ОсОО "Хаустер Трейдинг"»."""
    parts = [p.strip() for p in " ".join(account_name.split()).split(",")]
    if len(parts) >= 3 and re.fullmatch(r"[A-Z]{3}", parts[-1]) and re.search(r"сч[её]т", parts[-2], re.I):
        parts = parts[:-2]
    return ", ".join(parts)


def load_clients(client: Any, rules: dict[str, Any], groups: list[str], day: date) -> list[dict[str, Any]]:
    """Клиенты для списка с галочками: все счета групп с остатком или движением с начала года."""
    with tempfile.TemporaryDirectory(prefix="tolubay-") as work:
        accounts = _osv(client, rules, groups, f"01.01.{day.year}", day.strftime("%d.%m.%Y"), Path(work))
    clients: dict[str, dict[str, Any]] = {}  # один клиент, записанный по-разному («ОСОО ФПГ БИЗНЕС ПАРТНЕР Т» = «ОсОО ФПГ Бизнес-Партнер Т»)
    for item in accounts:
        entry = clients.setdefault(_name_key(item["name"]), {"name": item["name"], "accounts": []})
        if item["name"] != item["name"].upper() and entry["name"] == entry["name"].upper():
            entry["name"] = item["name"]  # показываем вариант в обычном регистре, а не капслоком
        if item["account"] not in entry["accounts"]:
            entry["accounts"].append(item["account"])
    return sorted(clients.values(), key=lambda c: c["name"].casefold())


_PRODUCT = re.compile(r"(^[A-Z]{3}$|мес\.?$|депозит|сч[её]т|элкарт|visa|карт|востребовани|вклад|физическое лицо|\(\d)", re.I)


def account_owner(name: str) -> str:
    """Название счёта → владелец: «Элкарт, KGS, 24 мес., Исакова Б.У.» → «Исакова Б.У.»;
    «ОсДО Ломбард ДАЙЫМ, Срочный депозит VIP ФКУ, KGS, 12 мес.» → «ОсДО Ломбард ДАЙЫМ»."""
    parts = [p.strip() for p in " ".join(str(name).split()).split(",") if p.strip()]
    owners = [p for p in parts if not _PRODUCT.search(p)]
    return owners[0] if owners else " ".join(str(name).split())


def _name_key(name: str) -> str:
    """Ключ для склейки клиента: без регистра, кавычек, дефисов, пробелов; ё = е."""
    return re.sub(r"[\W_]+", "", name.casefold().replace("ё", "е"))


def statement_rows(pdf: Path) -> list[dict[str, str]]:
    """Строки операций из PDF «Справки по счету»: № документа, дата проводки, счёт-корреспондент."""
    fitz = _fitz()

    rows = []
    doc = fitz.open(pdf)  # отдельной переменной: в старой PyMuPDF без живого документа страницы «осиротевают»
    for page in doc:
        lines: list[list[Any]] = []  # слова одной строки таблицы: верх отличается не больше чем на 3 пт
        for word in sorted(page.get_text("words"), key=lambda w: (w[1], w[0])):
            if lines and abs(lines[-1][0][1] - word[1]) <= 3:
                lines[-1].append(word)
            else:
                lines.append([word])
        for words in lines:
            text = [w[4] for w in sorted(words, key=lambda w: w[0])]
            # № док, дата вал., дата факт [время — старая PyMuPDF видит скрытое], счёт-корреспондент
            if len(text) >= 4 and text[0].isdigit() and re.fullmatch(r"\d\d\.\d\d\.\d{4}", text[1]):
                corr = next((i for i, t in enumerate(text[:6]) if re.fullmatch(r"\d{16}", t)), None)
                dates = [t for t in text[1:corr] if re.fullmatch(r"\d\d\.\d\d\.\d{4}", t)] if corr else []
                if corr and dates:
                    rows.append({"doc": text[0], "date": dates[-1], "corr": text[corr]})
    return rows


def _content_bottom(page: Any) -> float:
    """Нижняя граница содержимого страницы (без подвала «Дата печати…»)."""
    # Берём y1 напрямую: горизонтальная линия — прямоугольник нулевой высоты, при объединении Rect он теряется
    # (и нижняя рамка таблицы обрезалась).
    bottoms = [block[3] for block in page.get_text("blocks") if not str(block[4]).strip().startswith(FOOTER)]
    bottoms += [drawing["rect"].y1 + (drawing.get("width") or 0) for drawing in page.get_drawings()]
    return max(bottoms, default=0.0)


MIN_SCALE = 0.80  # длиннее половины — ужимаем до 80% (компромисс: 75% мелко, 85% — много бумаги), чтобы влезло в половинку
A4 = (595.28, 841.89)  # лист печати, пт (справка АБС приходит в Letter — вписываем по ширине)


def _sheet_size(page: Any) -> tuple[float, float]:
    return (A4[1], A4[0]) if page.rect.width > page.rect.height else A4


def _second_copy_top(page: Any) -> float | None:
    """Платёжка — две одинаковые копии на листе: где начинается вторая (повтор первой строки текста)."""
    # по словам, а не блокам: разные версии PyMuPDF по-разному режут текст на блоки
    words = sorted((w for w in page.get_text("words") if str(w[4]).strip()), key=lambda w: (round(w[1]), w[0]))
    if not words:
        return None
    first = words[0][4]
    again = [w[1] for w in words[1:] if w[4] == first and w[1] > page.rect.height / 4]
    return min(again) if again else None


def _content_top(page: Any) -> float:
    tops = [block[1] for block in page.get_text("blocks") if str(block[4]).strip()]
    tops += [drawing["rect"].y0 for drawing in page.get_drawings()]
    return min(tops, default=0.0)


_OPEN_DOCS: list[Any] = []  # исходные PDF, открытые для склейки (живут до конца процесса-помощника)
Piece = tuple[list[tuple[Any, Any]], bool]  # (части: [(страница, область)] — ставятся одна под другой, половинка ли)


def _pieces(pdf: Path, *, top_half: bool = False, min_scale: float = MIN_SCALE) -> list[Piece]:
    """Куски для печати. top_half — только верхняя копия платёжки.

    Одностраничный документ до ~133% половины листа — половинка. Многостраничный: страницы без полей и подвала
    ставятся друг под другом, если так выходит меньше листов (ужатие не мельче MIN_SCALE) — например,
    вторая страница справки с одними итогами встаёт под первую.
    """
    fitz = _fitz()

    doc = fitz.open(stream=pdf.read_bytes(), filetype="pdf")  # целиком в память: файл потом можно перезаписать/удалить
    _OPEN_DOCS.append(doc)  # держим документ: в старой PyMuPDF страницы без живого документа «осиротевают»
    width, height = _sheet_size(doc[0])
    fit = min(1.0, width / doc[0].rect.width)  # ужатие по ширине листа A4
    if top_half:
        return [([(page, fitz.Rect(0, 0, page.rect.width, min((_second_copy_top(page) or page.rect.height / 2) - 2,
                                                               page.rect.height)))], True) for page in doc]
    parts = []
    for page in doc:
        top = 0.0 if page.number == 0 else max(0.0, _content_top(page) - 4)
        parts.append((page, fitz.Rect(0, top, page.rect.width, min(page.rect.height, _content_bottom(page) + 4))))
    if len(parts) == 1 and parts[0][1].height * fit * min_scale <= height / 2 - HALF_GAP:
        return [(parts, True)]
    pieces: list[Piece] = []
    group: list[tuple[Any, Any]] = []
    for part in parts:  # жадно: страницы подряд на один лист, пока влезают при ужатии не мельче MIN_SCALE
        if group and (sum(c.height for _, c in group) + part[1].height) * fit * min_scale > height:
            pieces.append((group, False))
            group = []
        group.append(part)
    pieces.append((group, False))
    return pieces


def _place(sheet: Any, parts: list[tuple[Any, Any]], top: float, room: float) -> None:
    """Части — одна под другой с позиции top в пределах room: по ширине листа, а если длинно — ужать пропорционально."""
    fitz = _fitz()

    total = sum(clip.height for _, clip in parts)
    scale = min(1.0, room / total, min(sheet.rect.width / clip.width for _, clip in parts))
    for page, clip in parts:
        width, height = clip.width * scale, clip.height * scale
        left = (sheet.rect.width - width) / 2
        sheet.show_pdf_page(fitz.Rect(left, top, left + width, top + height), page.parent, page.number, clip=clip)
        top += height


def compose(pieces: list[Piece], out: Any) -> int:
    """Раскладывает куски на листы А4 (ориентация — по исходной странице): половинки по две, с линией отреза.

    Половинка ложится в пустой низ самого раннего начатого листа, даже если между ними был целый лист —
    так бумаги уходит меньше (порядок по клиентам может немного сдвинуться; после отреза каждая половинка — один документ).
    """
    # номера листов (ссылки на страницы PyMuPDF после new_page становятся недействительными), у которых
    # занята только верхняя половина; ориентация — альбомная ли
    open_sheets: list[tuple[int, bool]] = []
    for parts, is_half in pieces:
        width, height = _sheet_size(parts[0][0])
        if is_half:
            spot = next((s for s in open_sheets if s[1] == (width > height)), None)
            if spot is not None:
                _place(out[spot[0]], parts, height / 2 + HALF_GAP, height / 2 - HALF_GAP)
                open_sheets.remove(spot)
                continue
            sheet = out.new_page(width=width, height=height)
            _place(sheet, parts, 0, height / 2 - HALF_GAP)
            sheet.draw_line((20, height / 2), (width - 20, height / 2), color=(0.5, 0.5, 0.5), width=0.6, dashes="[4 4] 0")
            open_sheets.append((sheet.number, width > height))
        else:
            _place(out.new_page(width=width, height=height), parts, 0, height)
    return len(out)


# --- Работа с PDF — в отдельном процессе-помощнике -------------------------------------------------------------
# Библиотека PDF (PyMuPDF) — нативная; если на какой-то Windows (8.1) она падает целиком, падает только помощник,
# а приложение остаётся живым и показывает код ошибки (иначе в браузере просто «Failed to fetch»).

CRASH_CODES = {0xC0000135: "не найдена DLL", 0xC0000139: "в DLL нет нужной функции (слишком старая Windows/библиотека)",
               0xC000001D: "процессор не поддерживает нужные инструкции", 0xC0000005: "ошибка доступа к памяти",
               0xC0000409: "аварийное завершение библиотеки"}


def _python() -> str:
    exe = Path(sys.executable)
    console = exe.with_name("python.exe")  # pythonw не отдаёт вывод; окна не будет — CREATE_NO_WINDOW
    return str(console if exe.name.lower() == "pythonw.exe" and console.exists() else exe)


# Запасная библиотека: PyMuPDF 1.22.5 (2023, модуль fitz) в runtime\Lib\pdf-legacy — для Windows 8.1, где новая
# падает с 0xC0000409. Выбор запоминается на время работы приложения.
LEGACY_DIR = Path(sys.executable).parent / "Lib" / "pdf-legacy"
_mode = {"pdf": ""}  # "" — новая библиотека, "legacy" — запасная


def _fitz() -> Any:
    if os.environ.get("TOLUBAY_PDF") == "legacy":
        sys.path.insert(0, str(LEGACY_DIR))  # раньше site-packages: там у новой версии есть свой «fitz»-переходник
        import fitz  # type: ignore[import-not-found]
        return fitz
    import pymupdf
    return pymupdf


def _run_worker(args: tuple[str, ...], timeout: int, mode: str) -> subprocess.CompletedProcess[str]:
    # встроенный Python (._pth) не читает PYTHONPATH — путь к src добавляем сами
    boot = (f"import sys, runpy; sys.path.insert(0, {str(Path(__file__).resolve().parents[1])!r}); "
            "runpy.run_module('automation_hub.statements', run_name='__main__')")
    env = {**os.environ, "PYTHONIOENCODING": "utf-8", "TOLUBAY_PDF": mode}
    return subprocess.run([_python(), "-X", "utf8", "-X", "faulthandler", "-c", boot, *args], capture_output=True,
                          text=True, encoding="utf-8", errors="replace", timeout=timeout, env=env,
                          creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0), check=False)


def _system_info() -> str:
    """Для сообщения об ошибке: версия Windows и UCRT (на Windows 8.1 UCRT бывает старой)."""
    import ctypes
    import platform

    info = f"Windows {platform.version()}, Python {platform.python_version()} {platform.architecture()[0]}"
    try:
        kernel = ctypes.WinDLL("kernel32")
        kernel.GetModuleHandleW.restype = ctypes.c_void_p
        buffer = ctypes.create_unicode_buffer(400)
        kernel.GetModuleFileNameW(ctypes.c_void_p(kernel.GetModuleHandleW("ucrtbase.dll")), buffer, 400)
        version = ctypes.WinDLL("version")
        size = version.GetFileVersionInfoSizeW(buffer.value, None)
        data = ctypes.create_string_buffer(size)
        version.GetFileVersionInfoW(buffer.value, 0, size, data)
        pointer, length = ctypes.c_void_p(), ctypes.c_uint()
        version.VerQueryValueW(data, "\\", ctypes.byref(pointer), ctypes.byref(length))
        ms, ls = ctypes.cast(pointer, ctypes.POINTER(ctypes.c_uint32))[2:4]
        info += f", UCRT {ms >> 16}.{ms & 0xFFFF}.{ls >> 16}.{ls & 0xFFFF} ({buffer.value})"
    except Exception:  # noqa: BLE001 — сведения для отладки, не главное
        pass
    return info


def _worker(*args: str, timeout: int = 600) -> Any:
    done = _run_worker(args, timeout, _mode["pdf"])
    if done.returncode and not _mode["pdf"] and LEGACY_DIR.is_dir():  # новая упала — пробуем запасную
        legacy = _run_worker(args, timeout, "legacy")
        if not legacy.returncode:
            _mode["pdf"] = "legacy"
            print(f"[PDF] новая библиотека упала (0x{done.returncode & 0xFFFFFFFF:08X}), работаем на запасной PyMuPDF 1.22.5",
                  flush=True)
            done = legacy
    if done.returncode:
        code = done.returncode & 0xFFFFFFFF
        why = CRASH_CODES.get(code, "")
        tail = (done.stderr or done.stdout).strip().splitlines()[-1:] or [""]
        print(f"[PDF] ошибка 0x{code:08X}: {(done.stderr or done.stdout).strip()[-1500:]}", flush=True)
        raise ValueError(f"Библиотека PDF не сработала (код 0x{code:08X}{', ' + why if why else ''}). {tail[0][:200]} "
                         f"[{_system_info()}]")
    return json.loads(done.stdout.strip().splitlines()[-1])


def _worker_main(argv: list[str]) -> None:
    fitz = _fitz()

    command, *rest = argv
    if command == "check":
        doc = fitz.open()
        doc.new_page().insert_text((50, 50), "ok")
        result: Any = len(doc.tobytes())
    elif command == "rows":
        result = statement_rows(Path(rest[0]))
    elif command == "compose":  # job.json: [{"pdf": путь, "top_half": bool, "whole": bool}] по порядку → один PDF
        out = fitz.open()
        pieces: list[Piece] = []
        for item in json.loads(Path(rest[0]).read_text(encoding="utf-8")):
            if item.get("whole"):  # каждая страница — свой лист как есть («Документы дня»: отчёты из Excel)
                doc = fitz.open(item["pdf"])
                _OPEN_DOCS.append(doc)
                pieces += [([(page, page.rect)], False) for page in doc]
                continue
            pieces += _pieces(Path(item["pdf"]), top_half=item["top_half"], min_scale=item.get("min_scale", MIN_SCALE))
        compose(pieces, out)
        out.save(rest[1])
        result = len(out)
    elif command == "title":  # титульный лист «Документов дня»: дата, файл
        from automation_hub.day_docs import title_pdf
        result = title_pdf(rest[0], rest[1])
    elif command == "texts":  # «Запросы ПССИ»: текстовый слой PDF по страницам (сканы распознаны сканером)
        result = {}
        for pdf in json.loads(Path(rest[0]).read_text(encoding="utf-8")):
            doc = fitz.open(pdf)
            result[pdf] = [page.get_text() for page in doc]
    elif command == "pages":  # «Запросы ПССИ», окошко письма: страницы JPEG 120 dpi (серые) и слова всех страниц
        doc, out = fitz.open(rest[0]), Path(rest[1])
        if not (out / "words.json").is_file():
            words = []
            for page in doc:
                turn = page.rotation_matrix if page.rotation else None  # повёрнутый лист: места — как на картинке
                words.append([page.rect.width, page.rect.height,
                              [[*(fitz.Rect(w[:4]) * turn if turn else w[:4]), w[4]] for w in page.get_text("words")]])
            (out / "words.tmp").write_text(json.dumps(words, ensure_ascii=False), encoding="utf-8")
            os.replace(out / "words.tmp", out / "words.json")
        result = []
        for n in (int(x) for x in rest[2].split(",")):
            image = out / f"p{n:03}.jpg"
            if 0 < n <= len(doc) and not image.is_file():
                data = doc[n - 1].get_pixmap(dpi=120, colorspace=fitz.csGRAY).tobytes("jpg", jpg_quality=70)
                (out / "p.tmp").write_bytes(data)
                os.replace(out / "p.tmp", image)
                result.append(n)
    elif command == "render":  # страницы → PNG 300 dpi для печати
        result = []
        doc = fitz.open(rest[0])
        for page in doc:
            image = Path(rest[1]) / f"page-{page.number + 1:03}.png"
            page.get_pixmap(dpi=300).save(str(image))
            result.append(str(image))
    elif command == "images2pdf":  # «Печать и скан»: листы скана [{file, dpi}] → один PDF, лист — размером скана
        out = fitz.open()
        for item in json.loads(Path(rest[0]).read_text(encoding="utf-8")):
            pix = fitz.Pixmap(item["file"])
            page = out.new_page(width=pix.width * 72 / item["dpi"], height=pix.height * 72 / item["dpi"])
            page.insert_image(page.rect, filename=item["file"])
        out.save(rest[1], deflate=True)
        result = len(out)
    else:
        raise SystemExit(f"неизвестная команда {command}")
    print(json.dumps(result, ensure_ascii=False))


def print_pdf(pdf: Path, printer: str, work: Path, *, actual_size: bool = False) -> None:
    """Печать без Excel и без программы для PDF: страницы рисуются в картинки 300 dpi и уходят на принтер.
    По умолчанию лист вписывается в печатную область принтера; actual_size — 100% (кассовые ордера пополнений)."""
    images = _worker("render", str(pdf), str(work))
    listing = work / "pages.txt"
    listing.write_text("\n".join(images), encoding="utf-8")
    completed = subprocess.run(
        ["powershell.exe", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-File", str(PRINT_SCRIPT),
         "-List", str(listing), "-Printer", printer, "-Title", pdf.stem, *(["-ActualDpi", "300"] if actual_size else [])],
        capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=600,
        creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0), check=False,
    )
    if completed.returncode or "OK" not in completed.stdout:
        raise ValueError(f"Печать не удалась: {(completed.stderr or completed.stdout).strip()[:300]}")


def printers() -> dict[str, Any]:
    """Принтеры этого ПК и принтер по умолчанию — прямо из Windows (winspool), доли секунды. PowerShell запускался
    ~3 с на 03 при каждом открытии вкладки; остаётся запасным, если вызов Windows не сработал."""
    try:
        return _printers_winspool()
    except Exception:  # noqa: BLE001
        pass
    script = ("[Console]::OutputEncoding=[Text.Encoding]::UTF8; Add-Type -AssemblyName System.Drawing; $d=(New-Object System.Drawing.Printing.PrinterSettings).PrinterName;"
              "[System.Drawing.Printing.PrinterSettings]::InstalledPrinters | % { ($(if($_ -eq $d){'*'}else{' '})) + $_ }")
    out = subprocess.run(["powershell.exe", "-NoProfile", "-NonInteractive", "-Command", script], capture_output=True,
                         text=True, encoding="utf-8", errors="replace", timeout=60,
                         creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0), check=False).stdout
    names = [line[1:] for line in out.splitlines() if line.strip()]
    default = next((line[1:] for line in out.splitlines() if line.startswith("*")), names[0] if names else "")
    return {"printers": names, "default": default}


def _printers_winspool() -> dict[str, Any]:
    import ctypes
    from ctypes import wintypes

    class PrinterInfo4(ctypes.Structure):
        _fields_ = [("pPrinterName", wintypes.LPWSTR), ("pServerName", wintypes.LPWSTR), ("Attributes", wintypes.DWORD)]

    winspool = ctypes.WinDLL("winspool.drv")
    flags = 0x2 | 0x4  # PRINTER_ENUM_LOCAL | PRINTER_ENUM_CONNECTIONS — как InstalledPrinters
    needed, count = wintypes.DWORD(), wintypes.DWORD()
    winspool.EnumPrintersW(flags, None, 4, None, 0, ctypes.byref(needed), ctypes.byref(count))
    buffer = ctypes.create_string_buffer(max(needed.value, 1))
    if not winspool.EnumPrintersW(flags, None, 4, buffer, needed, ctypes.byref(needed), ctypes.byref(count)):
        raise OSError("EnumPrintersW")
    infos = ctypes.cast(buffer, ctypes.POINTER(PrinterInfo4))
    names = [infos[i].pPrinterName for i in range(count.value)]
    size = wintypes.DWORD(0)
    winspool.GetDefaultPrinterW(None, ctypes.byref(size))
    default_buffer = ctypes.create_unicode_buffer(max(size.value, 1))
    default = default_buffer.value if winspool.GetDefaultPrinterW(default_buffer, ctypes.byref(size)) else ""
    if not names:
        raise OSError("нет принтеров")
    return {"printers": names, "default": default if default in names else names[0]}


def run_statements(
    client: Any, *, rules: dict[str, Any], groups: list[str], clients: list[dict[str, Any]], day_text: str,
    printer: str, preview: Path | None = None, transfer_groups: list[str] | None = None, month: str = "",
) -> dict[str, Any]:
    """Выписки и платёжки за день по клиентам шаблона ([{name, accounts}]). preview — не печатать, а сохранить PDF туда."""
    _worker("check", timeout=120)  # библиотека PDF работает на этом ПК — проверяем до долгих запросов к АБС
    day = datetime.strptime(day_text, "%d.%m.%Y").date()
    owner = {str(a).strip(): c["name"] for c in clients for a in c.get("accounts", []) if str(a).strip()}
    # «день» — дневные документы; «месяц» — справка за выбранный месяц. Старые шаблоны без флагов = только день.
    wanted = {a for a, name in owner.items() if next(c for c in clients if c["name"] == name).get("daily", True)}
    month_clients = {c["name"] for c in clients if c.get("monthly")}
    no_payments = {c["name"] for c in clients if c.get("nopay")}  # исключение: только справки, без платёжек
    month_start = month_end = ""
    if month:
        first = datetime.strptime("01." + month, "%d.%m.%Y").date()
        last = (first.replace(day=28) + timedelta(days=4)).replace(day=1) - timedelta(days=1)
        if first > day:
            raise ValueError(f"Месяц {month} ещё не начался на дату {day_text}")
        month_start, month_end = first.strftime("%d.%m.%Y"), min(last, day).strftime("%d.%m.%Y")
    transfer_groups = {g.strip() for g in (transfer_groups or TRANSFER_GROUPS) if g.strip()}
    if not wanted and not (month and month_clients):
        raise ValueError("Выберите клиентов (или шаблон)" if not owner else
                         "У выбранных клиентов только «месяц» — выберите месяц вверху")
    for old in Path(tempfile.gettempdir()).glob("tolubay-vypiski-*"):  # остатки прерванных сборок (закрыли посреди)
        try:
            if old.is_dir() and datetime.now().timestamp() - old.stat().st_mtime > 86400:
                shutil.rmtree(old, ignore_errors=True)
        except OSError:
            pass
    work = Path(tempfile.mkdtemp(prefix="tolubay-vypiski-"))
    try:
        moved: dict[str, list[dict[str, Any]]] = {}  # клиент → его счета с оборотами за день
        for item in _osv(client, rules, groups, day_text, day_text, work) if wanted else []:
            if item["account"] in wanted and item["moved"]:
                moved.setdefault(owner[item["account"]], []).append(item)
        transfers: dict[str, list[dict[str, Any]]] = {}
        for t in client.list_clearing_gross(day) if wanted else []:
            account = str(t.get("AccountNo") or "").strip()
            if account in wanted and owner[account] not in no_payments \
                    and str(t.get("OperationStatus") or "").strip() in rules["statuses"]:
                transfers.setdefault(owner[account], []).append(t)
        monthly: dict[str, list[dict[str, Any]]] = {}  # выбранный месяц: счета «месячных» клиентов с движением за месяц
        if month and month_clients:
            for item in _osv(client, rules, groups, month_start, month_end, work):
                if item["account"] in owner and item["moved"] and owner[item["account"]] in month_clients:
                    monthly.setdefault(owner[item["account"]], []).append(item)
        def same_owner(account: str, corr: str) -> bool:
            """Перевод на свой же счёт (открытие/пополнение депозита и т.п.) — документ не печатаем.
            Владелец — по коду клиента из поиска клиента по номеру счёта."""
            mine, other = client.account_owner(account), client.account_owner(corr)
            return bool(mine and other) and mine[0] == other[0]

        internal: dict[str, list[dict[str, Any]]] = {}  # переводы между счетами клиентов банка (из строк справки)
        notes: list[str] = []  # что не удалось напечатать — показываем в итоге, остальное печатаем
        jobs: list[dict[str, Any]] = []  # по клиентам: справки за день, платёжки, затем справки за месяц
        for name in sorted(set(moved) | set(transfers) | set(monthly), key=str.casefold):
            documents: list[Path] = []
            for item in moved.get(name, []):
                spravka = client.account_statement_pdf(item["account"], item["currency"], day_text, day_text, work)
                jobs.append({"pdf": str(spravka), "top_half": False})
                for row in [] if name in no_payments else _worker("rows", str(spravka)):  # № док, дата, счёт-корреспондент
                    if row["corr"][3:8] in transfer_groups and not same_owner(item["account"], row["corr"]):
                        found = [t for t in client.find_transactions(row["date"], document_no=row["doc"])
                                 if {str(t.get("DebetAccount") or "").strip(), str(t.get("CreditAccount") or "").strip()}
                                 == {item["account"], row["corr"]}]
                        if not found:
                            notes.append(f"{name}: проводка № {row['doc']} не найдена в опердневнике")
                        for t in found[:1]:
                            try:
                                documents.append(client.transaction_document_pdf(t, work))
                                internal.setdefault(name, []).append(t)
                            except (ProtocolError, ValueError) as exc:  # один документ не должен срывать всю печать
                                notes.append(f"{name}: {exc}")
            for t in sorted(transfers.get(name, []), key=lambda t: str(t.get("OperationDate") or "")):
                try:
                    jobs.append({"pdf": str(client.payment_order_pdf(t, work)), "top_half": True})
                except (ProtocolError, ValueError) as exc:
                    notes.append(f"{name}: перевод {t.get('PaymentID')}: {exc}")
            jobs += [{"pdf": str(document), "top_half": False} for document in documents]
            for item in monthly.get(name, []):
                try:
                    jobs.append({"pdf": str(client.account_statement_pdf(item["account"], item["currency"], month_start,
                                                                         month_end, work)), "top_half": False})
                except (ProtocolError, ValueError) as exc:
                    notes.append(f"{name}: справка за месяц по {item['account']}: {exc}")
        active = set(moved) | set(transfers) | set(monthly)
        summary = {"statements": sum(len(v) for v in moved.values()), "payments": sum(len(v) for v in transfers.values()),
                   "internal": sum(len(v) for v in internal.values()), "monthly": sum(len(v) for v in monthly.values()),
                   "clients": len(active), "quiet": sorted({c["name"] for c in clients} - active), "notes": notes}
        if not jobs:
            return {**summary, "pages": 0, "message": f"За {day_text} у выбранных клиентов движений не было — печатать нечего."
                    + (" Справки за месяц тоже не нужны (движений за месяц не было)." if month else "")}
        job_file = work / "job.json"
        job_file.write_text(json.dumps(jobs, ensure_ascii=False), encoding="utf-8")
        combined = work / f"Выписки {day_text}.pdf"
        pages = _worker("compose", str(job_file), str(combined))
        if preview is not None:
            shutil.copyfile(combined, preview)
        else:
            print_pdf(combined, printer, work)
        return {**summary, "pages": pages}
    finally:
        shutil.rmtree(work, ignore_errors=True)


if __name__ == "__main__":  # процесс-помощник для PDF: python -m automation_hub.statements <команда> ...
    _worker_main(sys.argv[1:])
