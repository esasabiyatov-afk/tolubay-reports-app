from __future__ import annotations

import argparse
import base64
import faulthandler
import json
import mimetypes
import os
import re
import shutil
import subprocess
import sys
import tempfile
import threading
import time
import urllib.request
import webbrowser
from dataclasses import asdict, dataclass
from datetime import date, datetime, timedelta, timezone
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from typing import Any
from urllib.parse import parse_qs, unquote, urlparse

SCRIPT_DIR = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
SOURCE_DIR = SCRIPT_DIR / "src"
if SOURCE_DIR.is_dir() and str(SOURCE_DIR) not in sys.path:
    sys.path.insert(0, str(SOURCE_DIR))

from automation_hub import branch_topup, commissions, excel_run, gsfr, mail_bridge, outlook_cert, payments, payments_book, progress, pssi, remote_print  # noqa: E402
from automation_hub.memorial_order_xls import process_memorial_order_xls  # noqa: E402
from automation_hub.passive_run import print_passive, run_passive  # noqa: E402
from automation_hub.passive_settings import load_settings, resolve_paths, save_settings  # noqa: E402
from automation_hub.tolik_ui import TOLIK_JS  # noqa: E402
from automation_hub.statements import TRANSFER_GROUPS, load_clients, print_pdf, printers, run_statements  # noqa: E402
from automation_hub.tolubay import (  # noqa: E402
    AdditionalReportItem,
    AuthenticationError,
    JobFailedError,
    MemorialOrderUser,
    ProtocolError,
    TolubayClient,
    TolubayConfig,
)


MEMORIAL_ORDER_REPORT = "Сводный мемориальный ордер"
APP_DIR = Path(sys.executable).parent if getattr(sys, "frozen", False) else Path(__file__).resolve().parent
TEMPLATES_FILE = APP_DIR / "templates.json"
PASSIVE_SETTINGS_FILE = APP_DIR / "passive-settings.json"
DAY_DOCS_SETTINGS = APP_DIR / "day-docs-settings.json"  # «Документы дня»: выбранные сотрудники мемориального ордера
STATEMENTS_FILE = APP_DIR / "statements-templates.json"  # группы и шаблоны клиентов вкладки «Выписки»
PAYMENTS_BIK_FILE = APP_DIR / "payments-bik.json"  # перечень БИК вкладки «Проплаты» (правит заказчик)
PAYMENTS_BOOKS_DIR = os.environ.get(  # книги отчёта «Проплаты» по месяцам; {year} — год
    "TOLUBAY_PAYMENTS_DIR", r"R:\Банк\Управление бухгалтерского учета и отчетности\Операционный отдел\Проплаты\Проплаты {year}")
progress.setup(APP_DIR / "tolik-steps.json")  # сколько шагов АБС было у каждой кнопки — для полосы Толика
TOPUP_CASHIERS_FILE =APP_DIR / "topup-cashiers.json"  # «Ранее выбранные» кассиры: с кем прошёл полный цикл проводок
TOPUP_BRANCH_KEYS = {"ФТЗ": "FTZ", "БФ": "BF"}  # ключи филиалов на странице
TOPUP_ORDERS_DIR = APP_DIR / "ready-reports" / "кассовые ордера"  # PDF ордеров пополнений — хранятся сутки
NBKR_DEFAULT_DIR = Path.home() / "Downloads"  # отчёты для Нацбанка из АБС — на ПК подписи лежат в «Загрузках»
NBKR_SIGNED_DIR = APP_DIR / "ready-reports" / "Нацбанк"  # подписанные копии с тем же именем — их и загружаем на портал
NBKR_LOCK = threading.Lock()  # «Подписать» — один запуск за раз


def nbkr_archive() -> Path:
    """Архив отправленных РБО: рядом с программой на сервере (…\\Актпас\\РБО), иначе по сетевому пути."""
    near = APP_DIR.parent.parent / "РБО"
    return near if near.is_dir() else Path(r"\\192.168.0.55\Server\Отчеты Правлению\УБУиО\Актпас\РБО")


def nbkr_plan(service: "ReportService") -> dict[str, Any]:
    """Что не отправлено: сдано только то, что на САМОМ портале «Импортирован» (все разделы дня/недели; заказчик
    12.11.2026). Портал смотрит ПК подписи — с других ПК заданием «plan» (страница ждёт его результат); пока ответа
    нет — список по архиву. Опер. день — из АБС; будущие даты не предлагаем."""
    from automation_hub import nbkr_reports

    form = service.with_relogin(lambda: service.require_client().transaction_form())
    opday = datetime.fromisoformat(form["date"][:19]).date()
    out = {"opday": opday.strftime("%d.%m.%Y"), **nbkr_pc_state(),
           **nbkr_reports.plan(opday, nbkr_archive(), date.today()), "source": "archive"}
    if out["sign_pc"]:
        try:
            out.update(nbkr_plan_portal(opday))
        except Exception as exc:  # noqa: BLE001 — портал недоступен: страница скажет, что список по архиву
            out["portal_error"] = str(exc)
    else:
        out["job"] = nbkr_enqueue("plan", opday=opday.isoformat())
    return out


def nbkr_plan_portal(opday: date) -> dict[str, Any]:
    """План по статусам портала (только чтение): (раздел, дата) с «Импортирован», последний статус не «Удален».
    Плюс принятые порталом, но не лежащие в архиве (архив неполон — видно на странице)."""
    from automation_hub import nbkr_reports
    from automation_hub.nbkr_portal import IMPORTED, Portal

    portal = Portal()
    portal.login()
    rows = portal.history(3)  # ~300 загрузок — больше месяца, план смотрит 10 дней и неделю
    archive = nbkr_archive()
    imported: dict[tuple[str, date], str] = {}
    latest: dict[str, str] = {}
    for u in rows:  # новые сверху
        latest.setdefault(u.get("fileName", ""), str(u.get("status")))
    for u in rows:
        name = u.get("fileName", "")
        section, day = nbkr_reports.section_of(name), nbkr_reports.name_date(name)
        if section and day and str(u.get("status")) == IMPORTED and latest.get(name) != "23":
            imported[(section, day)] = name
    plan = nbkr_reports.plan(opday, archive, date.today(), set(imported))
    start = nbkr_reports.last_ready_day(opday, date.today()) - timedelta(days=13)
    not_archived = sorted(n for (s, d), n in imported.items() if d >= start
                          and not (nbkr_reports.archive_folder(archive, n) / n).is_file())
    # ТЗ заказчика (12.11.2026, повторно): портал — истина, папка программы и архив равняются на него; принят порталом,
    # а в архиве нет — сразу скачать с портала в архив (только чтение портала), а не показывать и спрашивать
    fetched, failed = [], []
    for name in not_archived:
        try:
            row = max((u for u in rows if u.get("fileName") == name and str(u.get("status")) == IMPORTED),
                      key=lambda u: u.get("id", 0))
            nbkr_save_to_archive(name, portal.download(row.get("id")), archive)
            fetched.append(name)
        except Exception as exc:  # noqa: BLE001 — не скачался: останется в красной надписи
            failed.append(f"{name} ({exc})")
    return {**plan, "source": "portal", "not_archived": failed, "fetched": fetched}


def nbkr_pc_state() -> dict[str, Any]:
    """На связи ли ПК подписи (worker.json) — для надписи на «Нацбанке» и кнопки «Проверить статус» (АБС не нужна)."""
    worker = None
    try:
        hb = json.loads((NBKR_QUEUE_DIR / "worker.json").read_text(encoding="utf-8"))
        worker = {"computer": hb.get("computer", ""), "age": int(time.time() - float(hb.get("time", 0))), "nokey": bool(hb.get("nokey"))}
    except (OSError, ValueError):
        pass
    return {"sign_pc": nbkr_is_sign_pc(), "worker": worker}


def nbkr_generate(service: "ReportService", daily: list[Any], week: list[Any] | None,
                  skip: set[tuple[str, date]] = frozenset()) -> dict[str, Any]:
    """Сформировать отчёты в АБС (только отчёты, ничего не меняет) в папку программы и сразу внести ручные правки."""
    from automation_hub import nbkr_reports
    from automation_hub.tolubay import ROOT

    def day(text: Any) -> date:
        return datetime.strptime(str(text).strip(), "%d.%m.%Y").date()

    jobs = [(s, day(d), None) for d in daily if str(d).strip() for s in nbkr_reports.DAILY]
    if week:
        d1, d2 = day(week[0]), day(week[1])
        if d2 < d1 or (d2 - d1).days > 31:
            raise ValueError("Неверный период недели")
        jobs += [(s, d1, d2) for s in nbkr_reports.WEEKLY]
    future = sorted({(d2 or d1) for _, d1, d2 in jobs if (d2 or d1) > date.today()})
    if future:  # портал будущие даты не принимает
        raise ValueError("Будущие даты Нацбанк не принимает: " + ", ".join(f"{d:%d.%m.%Y}" for d in future))
    jobs = [j for j in jobs if (j[0], j[2] or j[1]) not in skip]
    if not jobs:
        return {"results": []}
    if not NBKR_LOCK.acquire(blocking=False):
        raise ValueError("Подпись, отправка или формирование уже идёт — дождитесь окончания")
    results = []
    try:
        NBKR_SIGNED_DIR.mkdir(parents=True, exist_ok=True)
        for section, d1, d2 in jobs:
            label = f"Раздел {section} за {d1:%d.%m.%Y}" + (f"–{d2:%d.%m.%Y}" if d2 else "")
            try:
                with tempfile.TemporaryDirectory() as tmp:
                    path, _, _ = nbkr_reports.SECTIONS[section]
                    got = service.with_relogin(lambda: service.require_client().execute_report(
                        f"{ROOT}/{path}/Execute", nbkr_reports.fields(section, d1, d2), tmp, fallback_name=f"rbo-{section}"))
                    if nbkr_reports.section_of(got.file_name) != section:
                        raise ValueError(f"АБС вернула неожиданный файл {got.file_name}")
                    fix = nbkr_reports.FIXES.get(section)
                    note = ""
                    if fix:
                        n = fix(got.path)
                        note = f"правка: {n} ячеек → числа" if section == "4.9" else f"правка: ширина D–J на {n} листах"
                    target = NBKR_SIGNED_DIR / got.file_name
                    shutil.move(str(got.path), str(target.with_name(target.name + ".new")))
                    os.replace(target.with_name(target.name + ".new"), target)  # прежний (в т.ч. подписанный) заменяется
                results.append({"label": label, "file": got.file_name, "ok": True, "note": note})
            except Exception as exc:  # noqa: BLE001 — остальные разделы формируем
                results.append({"label": label, "error": str(exc)})
    finally:
        NBKR_LOCK.release()
    return {"results": results}


def nbkr_sign_and_send(names: list[str], force: bool = False) -> dict[str, Any]:
    """Подписать и отправить ТОЛЬКО эти файлы из папки программы (ждать статус → архив). Остальные не трогаем."""
    out: dict[str, Any] = {"signed": [], "sent": []}
    wanted = list(dict.fromkeys(names))
    # 11.11.2026: раздел 2 другой ПК записал за секунды до задания, ПК подписи его ещё не видел (кэш сетевой папки
    # Windows ~10 с) и молча пропустил — ждём до 30 с, а что так и не ушло, показываем ошибкой
    for _ in range(15):
        names = [n for n in wanted if (NBKR_SIGNED_DIR / n).is_file()]
        if len(names) == len(wanted):
            break
        time.sleep(2)
    if not names:
        out["note"] = "Нечего отправлять: отчёты за выбранные даты не сформированы"
        return out
    states: dict[str, Any] = {}
    for _ in range(3):  # только что записанный файл может быть ещё не прочитать
        states = {f["name"]: f["signed"] for f in nbkr_files("")["files"]}
        if all(states.get(n) is not None for n in names):
            break
        time.sleep(5)
    unsigned = [n for n in names if states.get(n) is False]
    if unsigned:
        out["signed"] = nbkr_sign_files("", unsigned)["results"]  # ошибка флешки — исключение, дальше не идём
    ready = {f["name"] for f in nbkr_ready()["files"]}
    to_send = [n for n in names if n in ready]
    if to_send:
        out["sent"] = nbkr_send(to_send, force)["results"]
    for n in wanted:
        if n not in to_send and not any(r.get("file") == n and r.get("error") for r in out["signed"]):
            out["signed"].append({"file": n, "error": "не подписан и не отправлен (файл не найден или не читается) — "
                                                      "нажмите кнопку ещё раз"})
    return out


def nbkr_take_archived(rels: list[str]) -> list[str]:
    """Отчёты из архива (пути относительно архива) — копией в папку программы для отправки; после «Импортирован»
    копия просто удаляется (в архиве тот же файл)."""
    names = []
    archive = nbkr_archive()
    NBKR_SIGNED_DIR.mkdir(parents=True, exist_ok=True)
    for rel in rels:
        src = (archive / rel).resolve()
        if archive.resolve() not in src.parents or not src.is_file():
            continue
        shutil.copy2(src, NBKR_SIGNED_DIR / src.name)  # время файла сохраняется — сверка с порталом по нему
        names.append(src.name)
    return names


def nbkr_auto(service: "ReportService", daily: list[Any], week: list[Any] | None, force: bool = False) -> dict[str, Any]:
    """Всё одной кнопкой: сформировать в АБС (с правками) → подписать → отправить → ждать статус → архив.
    На ПК подписи — сразу здесь; на других ПК — формируем здесь, а подпись и отправку отдаём ПК подписи заданием
    через папку программы на сервере (nbkr-queue)."""
    from automation_hub import nbkr_reports

    if not daily and not week:
        raise ValueError("Укажите даты или неделю — отправляются только отчёты за них")

    def day(text: Any) -> date:
        return datetime.strptime(str(text).strip(), "%d.%m.%Y").date()

    wanted = [(s, day(d)) for d in daily if str(d).strip() for s in nbkr_reports.DAILY]
    if week:
        wanted += [(s, day(week[1])) for s in nbkr_reports.WEEKLY]
    archive = nbkr_archive()
    from_archive: dict[tuple[str, date], Path] = {}
    if not force:  # уже в архиве — не формируем заново: берём файл оттуда (портал сам скажет, принят ли он)
        for section, d in wanted:
            f = nbkr_reports.archived_files(archive, section).get(d)
            if f:
                from_archive[(section, d)] = f
    out: dict[str, Any] = {"generated": nbkr_generate(service, daily, week, set(from_archive))["results"],
                           "signed": [], "sent": []}
    for (section, d), f in from_archive.items():
        out["generated"].append({"label": f"Раздел {section} за {d:%d.%m.%Y}", "file": f.name, "ok": True,
                                 "note": "уже в архиве — не формирую, проверю на портале"})
    names = [r["file"] for r in out["generated"] if r.get("ok") and not r.get("note", "").startswith("уже в архиве")]
    rels = [str(f.relative_to(archive)) for f in from_archive.values()]
    if not names and not rels:
        out["note"] = "Ничего не сформировалось — отправлять нечего"
    elif nbkr_is_sign_pc():
        out.update(nbkr_sign_and_send(names + nbkr_take_archived(rels), force))
    else:
        out["job"] = nbkr_enqueue("send", names, rels, force)
    return out


# ---------- задания для ПК подписи через папку на сервере ----------

NBKR_QUEUE_DIR = APP_DIR / "nbkr-queue"  # <id>.job.json → (ПК подписи берёт) <id>.work.json → <id>.result.json; worker.json — «на связи»
NBKR_HEARTBEAT = 10  # с: как часто ПК подписи смотрит папку и отмечается
NBKR_STALL = 15 * 60  # с: фон ПК подписи не отмечался столько (не во время задания) — завис, перезапуск (17.10.2026)
NBKR_ALIVE = {"sign": False, "job": False, "t": time.monotonic()}
COMPUTER = os.environ.get("COMPUTERNAME", "")
STARTED = time.time()  # когда запущен этот процесс — в worker.json (видно с любого ПК, давно ли ПК подписи перезапускался)
_sign_pc = {"checked": 0.0, "value": False, "ever": False}


def nbkr_is_sign_pc() -> bool:
    """ПК подписи — тот, где в хранилище «Личное» Windows есть сертификат флешки BNK116001Rep1 с ключом
    (сначала быстро по реестру, иначе — как ищет подпись, через Windows). Проверка раз в 3 мин; на ПК подписи без
    флешки — раз в 30 с, а пропажу флешки перепроверяем сразу (19.10.2026: OU-RBO 6 мин «без флешки», задание ждало)."""
    wait = 30 if _sign_pc["ever"] and not _sign_pc["value"] else 180
    if time.monotonic() - _sign_pc["checked"] < wait and _sign_pc["checked"]:
        return _sign_pc["value"]
    found = _sign_pc_check()
    if not found and _sign_pc["value"]:  # только что была — проверка могла сорваться (драйвер занят), ещё раз
        time.sleep(5)
        found = _sign_pc_check()
    _sign_pc.update(checked=time.monotonic(), value=found, ever=_sign_pc["ever"] or found)
    return found


def _sign_pc_check() -> bool:
    found = False
    try:
        import winreg

        path = r"Software\Microsoft\SystemCertificates\My\Certificates"
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, path) as root:
            for i in range(winreg.QueryInfoKey(root)[0]):
                with winreg.OpenKey(root, winreg.EnumKey(root, i)) as cert:
                    blob, _ = winreg.QueryValueEx(cert, "Blob")
                    if b"BNK116001Rep1" in bytes(blob):
                        found = True
                        break
    except OSError:
        pass
    if not found:  # драйвер флешки может держать сертификат не в реестре — спрашиваем Windows, как при подписи
        from automation_hub.nbkr_sign import has_signing_cert

        with tempfile.TemporaryDirectory() as work:
            found = has_signing_cert(Path(work))
    return found


def nbkr_enqueue(kind: str = "send", files: list[str] | None = None, archived: list[str] | None = None,
                 force: bool = False, **extra: Any) -> str:
    NBKR_QUEUE_DIR.mkdir(parents=True, exist_ok=True)
    job_id = datetime.now().strftime("%Y%m%d-%H%M%S-") + os.urandom(3).hex()
    data = {"id": job_id, "kind": kind, "files": files or [], "archived": archived or [], "force": force, "created": datetime.now().isoformat(timespec="seconds"),
            "computer": os.environ.get("COMPUTERNAME", ""), "user": os.environ.get("USERNAME", ""), **extra}
    tmp = NBKR_QUEUE_DIR / f"{job_id}.tmp"
    tmp.write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    os.replace(tmp, NBKR_QUEUE_DIR / f"{job_id}.job.json")
    return job_id


def nbkr_job(job_id: str) -> dict[str, Any]:
    """Состояние задания для страницы: ждёт / в работе / готово (+ на связи ли ПК подписи)."""
    if not re.fullmatch(r"[\w-]{6,40}", job_id):
        raise ValueError("Неверное задание")
    worker = None
    try:
        hb = json.loads((NBKR_QUEUE_DIR / "worker.json").read_text(encoding="utf-8"))
        worker = {"computer": hb.get("computer", ""), "age": int(time.time() - float(hb.get("time", 0))), "nokey": bool(hb.get("nokey"))}
    except (OSError, ValueError):
        pass
    result = NBKR_QUEUE_DIR / f"{job_id}.result.json"
    if result.is_file():
        return {"state": "done", "result": json.loads(result.read_text(encoding="utf-8")), "worker": worker}
    if (NBKR_QUEUE_DIR / f"{job_id}.work.json").is_file():
        return {"state": "working", "worker": worker}
    if (NBKR_QUEUE_DIR / f"{job_id}.job.json").is_file():
        return {"state": "waiting", "worker": worker}
    return {"state": "lost", "worker": worker}


def unc_path(path: Path) -> Path:
    """R:\\... → \\\\сервер\\папка\\...: при входе в Windows сетевой диск R: подключается не сразу, а путь по имени сервера — сразу."""
    drive = path.drive
    if len(drive) == 2 and drive[1] == ":":
        try:
            import ctypes

            buf, size = ctypes.create_unicode_buffer(1024), ctypes.c_ulong(1024)
            if ctypes.windll.mpr.WNetGetConnectionW(drive, buf, ctypes.byref(size)) == 0 and buf.value:
                return Path(buf.value + str(path)[2:])
        except (OSError, AttributeError):
            pass
    return path


PSSI_STATE_DIR = Path(os.environ.get("LOCALAPPDATA") or str(APP_DIR)) / "Tolubay" / "pssi-state"  # правки ПССИ
NBKR_AUTOSTART_MARK = Path(os.environ.get("LOCALAPPDATA") or str(APP_DIR)) / "Tolubay" / "autostart-3"


def nbkr_task_xml(pythonw: Path, args: str) -> str:
    """Задание планировщика Windows «Tolubay» (24.10.2026): раз в 5 мин, пока пользователь вошёл, запускает
    приложение без окна; уже работает — новый процесс сразу выходит (порт занят). Без ограничения времени работы
    (по умолчанию планировщик убивает задачу через 72 ч) и без второго экземпляра."""
    from xml.sax.saxutils import escape

    user = escape(f"{os.environ.get('USERDOMAIN', '')}\\{os.environ.get('USERNAME', '')}")
    return f"""<?xml version="1.0" encoding="UTF-16"?>
<Task version="1.2" xmlns="http://schemas.microsoft.com/windows/2004/02/mit/task">
  <Triggers><TimeTrigger><StartBoundary>2026-01-01T00:00:00</StartBoundary><Enabled>true</Enabled>
    <Repetition><Interval>PT5M</Interval><StopAtDurationEnd>false</StopAtDurationEnd></Repetition></TimeTrigger></Triggers>
  <Principals><Principal id="Author"><UserId>{user}</UserId><LogonType>InteractiveToken</LogonType>
    <RunLevel>LeastPrivilege</RunLevel></Principal></Principals>
  <Settings><MultipleInstancesPolicy>IgnoreNew</MultipleInstancesPolicy>
    <DisallowStartIfOnBatteries>false</DisallowStartIfOnBatteries><StopIfGoingOnBatteries>false</StopIfGoingOnBatteries>
    <StartWhenAvailable>true</StartWhenAvailable><ExecutionTimeLimit>PT0S</ExecutionTimeLimit><Enabled>true</Enabled></Settings>
  <Actions Context="Author"><Exec><Command>{escape(str(pythonw))}</Command><Arguments>{escape(args)}</Arguments></Exec></Actions>
</Task>
"""


def nbkr_ensure_autostart() -> bool:
    """Ярлык в автозагрузке Windows: был у ПК подписи (10.10.2026), с 25.11.2026 — на всех ПК (заказчик: «пусть
    Толубай отчёты будут у всех в автостарте»), вызывает main(). С 19.10.2026 ярлык не START.bat
    (тот при входе не находил R: — сеть ещё не поднялась — и молча не запускался, OU-RBO заводили руками), а
    autostart.bat в папке этого ПК: до 60 мин ждёт сервер по пути \\\\сервер\\... (пишет autostart.log), потом
    запускает приложение без страницы. (Скрытый PowerShell с закодированной командой антивирус не пускает.)
    24.10.2026: после включения всё равно не запускалось (заказчик), и приложение могли закрыть днём — добавлено
    задание планировщика «Tolubay» (nbkr_task_xml). Старое заменяется один раз (отметка autostart-3). Возвращает: ярлык на месте."""
    startup = Path(os.environ.get("APPDATA", "")) / "Microsoft" / "Windows" / "Start Menu" / "Programs" / "Startup"
    link, app = startup / "Tolubay.lnk", unc_path(APP_DIR)
    pythonw = app.parent / "runtime" / "pythonw.exe"
    bat = NBKR_AUTOSTART_MARK.with_name("autostart.bat")
    try:  # что было при последнем включении — в общий app.log (сам ПК подписи с ОВО не посмотреть)
        tail = bat.with_name("autostart.log").read_text(encoding="cp866", errors="replace").splitlines()[-3:]
        print(f"[Нацбанк] {COMPUTER}: autostart.log: " + " | ".join(s.strip() for s in tail), flush=True)
    except OSError:
        pass
    if not startup.is_dir() or not pythonw.is_file():
        return link.exists()
    if link.exists() and NBKR_AUTOSTART_MARK.is_file():
        return True
    import ctypes

    bat.parent.mkdir(parents=True, exist_ok=True)
    flags = " --passive-only" if "--passive-only" in sys.argv else ""
    oem = ctypes.windll.kernel32.GetOEMCP()
    bat.write_text("\n".join([  # cmd читает .bat в OEM-кодировке (cp866) — иначе русские буквы пути испортятся
        "@echo off", f"chcp {oem} >nul", f'set "APP={app}"', 'set "LOG=%~dp0autostart.log"', "set /a N=0",
        'echo %date% %time% start>>"%LOG%"', ":wait",
        'if exist "%APP%\\tolubay_reports_app.py" goto run', "set /a N+=1", "if %N% geq 360 goto run",
        "ping -n 11 127.0.0.1 >nul", "goto wait", ":run",
        'echo %date% %time% run, waited %N%x10s>>"%LOG%"',
        f'start "" "%APP%\\..\\runtime\\pythonw.exe" -X utf8 "%APP%\\tolubay_reports_app.py" --insecure{flags} --no-browser',
        ""]), encoding=f"cp{oem}")
    make = ("$s=(New-Object -ComObject WScript.Shell).CreateShortcut($env:TB_LINK);$s.TargetPath=$env:TB_BAT;"
            "$s.WorkingDirectory=Split-Path $env:TB_BAT;$s.WindowStyle=7;$s.Save()")
    subprocess.run(["powershell", "-NoProfile", "-Command", make], timeout=60, capture_output=True,
                   env={**os.environ, "TB_LINK": str(link), "TB_BAT": str(bat)},
                   creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    xml = bat.with_name("task.xml")
    xml.write_text(nbkr_task_xml(pythonw, f'-X utf8 "{app / "tolubay_reports_app.py"}" --insecure{flags} --no-browser'),
                   encoding="utf-16")
    task = subprocess.run(["schtasks", "/create", "/tn", "Tolubay", "/xml", str(xml), "/f"], timeout=60,
                          capture_output=True, creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    task_ok = task.returncode == 0
    if link.exists():
        NBKR_AUTOSTART_MARK.parent.mkdir(parents=True, exist_ok=True)
        NBKR_AUTOSTART_MARK.write_text(f"{datetime.now():%d.%m.%Y %H:%M:%S} {app} task={task_ok}", encoding="utf-8")
    err = "" if task_ok else " — " + (task.stdout + task.stderr).decode(f"cp{oem}", "replace").strip()
    print(f"[автозагрузка] {COMPUTER}: {'ярлык записан' if link.exists() else 'ярлык НЕ записан'} {link}; "
          f"задание планировщика {'записано' if task_ok else 'НЕ записано' + err}", flush=True)
    return link.exists()


def ensure_autostart_later() -> None:
    time.sleep(60)  # сначала — запуск и вход в АБС
    try:
        nbkr_ensure_autostart()
    except Exception as exc:  # noqa: BLE001
        print(f"[автозагрузка] {COMPUTER}: {exc}", flush=True)


def app_version() -> float:
    """Версия программы = самое позднее время изменения её файлов (выкладка на сервер их обновляет)."""
    hub = SCRIPT_DIR / "src" / "automation_hub"  # .ps1 тоже: правка одного скрипта печати — тоже новая версия (16.10.2026)
    files = [Path(__file__), *hub.glob("*.py"), *hub.glob("*.ps1")]
    return max((f.stat().st_mtime for f in files if f.is_file()), default=0.0)


def auto_update(presence: "Presence") -> None:
    """На всех ПК: выложена новая версия — перезапуск сам, когда ничего не выполняется (решение заказчика 13.10.2026).
    Новый процесс стартует через 3 с с --restarted; открытая страница перезагрузится сама (версия в ответе на ping).
    Ждёт дольше минуты — один раз пишет в app.log, чем занят (28.10.2026: 03 сам не перезапустился, причины не видно)."""
    waiting, told = 0.0, False  # с какого времени новая версия ждёт; уже написали в app.log
    while True:
        time.sleep(20)
        try:
            # фон ПК подписи завис вне задания (17.10.2026: OU-RBO молчал с вечера, ожил только от перезапуска) — тоже перезапуск
            stalled = NBKR_ALIVE["sign"] and not NBKR_ALIVE["job"] and time.monotonic() - NBKR_ALIVE["t"] > NBKR_STALL
            if not stalled and app_version() == presence.version:
                continue
        except OSError:
            continue  # сервер недоступен — попробуем позже
        busy = [f"{j['route']} {j['elapsed']:.0f} с" for j in progress.snapshot()] if presence.busy else []
        busy += [name for name, on in (("Нацбанк", NBKR_LOCK.locked()), ("Формы Нацбанка", NBF_LOCK.locked()),
                                       ("пополнение после перехода дня", bool(TOPUP_LATER) or TOPUP_LATER_RUN.locked())) if on]
        if presence.busy or busy:
            waiting = waiting or time.monotonic()
            if not told and time.monotonic() - waiting > 60:
                told = True
                print(f"--- новая версия ждёт: {', '.join(busy) or 'запрос'} {datetime.now():%d.%m.%Y %H:%M:%S} {COMPUTER}", flush=True)
            continue
        print(f"--- {'фон ПК подписи завис' if stalled else 'новая версия'}, перезапуск {datetime.now():%d.%m.%Y %H:%M:%S} {COMPUTER}", flush=True)
        utf8 = ["-X", "utf8"] if sys.flags.utf8_mode else []
        argv = [a for a in sys.argv if a not in ("--no-browser", "--restarted")]
        args = " ".join(f'"{a}"' for a in [sys.executable, *utf8, *argv] if a)
        try:
            subprocess.Popen(f'cmd /c ping -n 4 127.0.0.1 >nul & start "" {args} --no-browser --restarted',
                             creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
        except OSError as exc:  # 31.10.2026 OPO_04: WinError 5 — фон умирал, ПК оставался на старой версии; ждём и снова
            print(f"--- перезапуск не удался ({exc}), повтор через минуту {COMPUTER}", flush=True)
            time.sleep(40)
            continue
        os._exit(0)


class MnAuto:
    """«После перехода дня» на «Главном» (16.10.2026). Состояние — в файле этого ПК (не в папке приложения на R:, она общая):
    {"base", "opts", "seen", "msg"} — ждём; {"fire": {...}, "msg"} — переход был, страница заберёт задание ОДИН раз.
    Пока что-то есть — приложение не закрывается вместе со страницей; проверка — само приложение, раз в минуту, с 17:00."""

    FROM_HOUR = 17  # по часам этого ПК; после полуночи (день позже base) — проверяем в любое время

    def __init__(self) -> None:
        self.path = Path(os.environ.get("LOCALAPPDATA") or str(APP_DIR)) / "Tolubay" / "mn-auto.json"
        self.lock = threading.Lock()
        self.opened = 0.0  # когда последний раз открывали страницу сами
        self.enabled = False  # main(): только основное приложение

    def get(self) -> dict[str, Any] | None:
        if not self.enabled:
            return None
        try:
            value = json.loads(self.path.read_text(encoding="utf-8"))
            return value if isinstance(value, dict) and (value.get("base") or value.get("fire")) else None
        except (OSError, ValueError):
            return None

    def put(self, state: dict[str, Any] | None) -> None:
        self.path.parent.mkdir(parents=True, exist_ok=True)
        self.path.write_text(json.dumps(state, ensure_ascii=False), encoding="utf-8")

    def msg(self, text: str, cls: str = "note") -> None:
        with self.lock:
            state = self.get()
            if state:
                state["msg"] = [text, cls]
                self.put(state)

    def claim(self) -> dict[str, Any] | None:
        """Страница забирает сработавшее задание — один раз: после этого файла нет."""
        with self.lock:
            state = self.get()
            if not state or not state.get("fire"):
                return None
            self.put(None)
            return state["fire"]

    def tick(self, service: "ReportService", presence: "Presence", url: str) -> None:
        state = self.get()
        hm = f"{datetime.now():%H:%M}"
        if state and state.get("fire"):  # страница не открыта — открыть (повтор через 10 мин, если так и не пришла)
            if time.monotonic() - presence.last_ping > 70 and time.monotonic() - self.opened > 600:
                self.opened = time.monotonic()
                webbrowser.open(url)
            return
        if not state:
            return
        base = str(state["base"])
        now = datetime.now()
        if now.hour < self.FROM_HOUR and now.date() <= datetime.strptime(base, "%d.%m.%Y").date():
            self.msg(f"Жду перехода дня: опердень {base}. Проверять начну в {self.FROM_HOUR}:00")
            return
        try:
            day = service.opday_check(base)["day"]
        except Exception:  # noqa: BLE001 — АБС вечером бывает недоступна
            self.msg(f"Жду перехода дня (опердень {base}). В {hm} АБС не ответила — проверю через минуту")
            return
        pending = None
        with self.lock:
            state = self.get()
            if not state or state.get("fire") or state.get("base") != base:
                return  # пока проверяли — выключили или включили заново
            if day == base:
                tp = f". Пополнение ({state['topup']} пров.) проведу после перехода" if state.get("topup") else ""
                state.update(seen=0, msg=[f"Жду перехода дня: опердень {base}, проверено в {hm}{tp}", "note"])
            elif not state.get("seen"):
                state.update(seen=1, msg=[f"Опердень сменился: {base} → {day}. Через минуту проверю ещё раз и запущу", "note"])
            else:
                fire = {"day": base, "new": day, "opts": state.get("opts") or {}}
                opened = [f"Переход дня {base} → {day} в {hm} — открываю страницу, создаю отчёты…", "ok"]
                if state.get("topup") and state.get("topup_run"):  # начинали проводить, а процесс прервался (23.10.2026)
                    fire["topup"] = {"error": "Пополнение прервалось посреди проведения (приложение перезапустилось) — "
                                              "часть могла провестись: посмотрите «Провёл ГО» и проведите оставшееся вручную"}
                    state = {"fire": fire, "msg": opened}
                elif state.get("topup"):
                    pending = fire
                    state.update(topup_run=1, msg=[f"Переход дня {base} → {day} в {hm} — провожу пополнение…", "ok"])
                else:
                    state = {"fire": fire, "msg": opened}
            self.put(state)
        if pending:  # пополнение (19.10.2026) — само приложение, до страницы: пароль только в его памяти
            pending["topup"] = service.topup_later_run(base) or {
                "error": "Пополнение НЕ проведено: приложение перезапускалось, а пароль нигде не хранится — проведите вручную"}
            state = {"fire": pending, "msg": opened}
            with self.lock:
                self.put(state)
        if state.get("fire"):
            self.tick(service, presence, url)

    def worker(self, service: "ReportService", presence: "Presence", url: str) -> None:
        while True:
            time.sleep(60)
            try:
                self.tick(service, presence, url)
            except Exception as exc:  # noqa: BLE001
                print(f"[{datetime.now():%H:%M:%S}] после перехода: {type(exc).__name__}: {exc}", flush=True)


MN_AUTO = MnAuto()
# Пополнение «после перехода дня» (19.10.2026, просьба заказчика): суммы, подпись проверки, логин и пароль проводящего —
# ТОЛЬКО в памяти этого процесса до проведения (на диск не пишем); пока есть — приложение не перезапускается само.
TOPUP_LATER: dict[str, Any] = {}
TOPUP_LATER_RUN = threading.Lock()  # проводим запомненное: TOPUP_LATER уже пуст, но перезапускаться нельзя (23.10.2026)


def nbkr_worker(presence: "Presence") -> None:
    """Фон на ПК подписи: отмечается «на связи», берёт задания по одному, пишет результат. На других ПК — молчит."""
    recovered, autostart, was, lock = False, None, None, threading.Lock()

    def beat(**extra: Any) -> None:
        """worker.json «на связи». Другие ПК в этот миг его читают — замена бывает «Отказано в доступе» (17.10.2026), повторяем."""
        with lock:
            hb = NBKR_QUEUE_DIR / "worker.tmp"
            hb.write_text(json.dumps({"computer": COMPUTER, "time": time.time(), "started": STARTED,
                                      "autostart": autostart, **extra}), encoding="utf-8")
            for i in range(5):
                try:
                    os.replace(hb, NBKR_QUEUE_DIR / "worker.json")
                    return
                except PermissionError:
                    if i == 4:
                        raise
                    time.sleep(0.5)

    def beat_in_job() -> None:
        """Пока идёт задание (подпись, портал — минуты), основной цикл стоит — отмечаемся отсюда, иначе другие ПК
        видят «не на связи» (19.10.2026)."""
        while True:
            time.sleep(NBKR_HEARTBEAT)
            if NBKR_ALIVE["job"]:
                try:
                    beat(busy=True)
                except Exception:  # noqa: BLE001
                    pass

    threading.Thread(target=beat_in_job, daemon=True).start()

    while True:
        time.sleep(NBKR_HEARTBEAT)
        NBKR_ALIVE["t"] = time.monotonic()
        try:
            NBKR_ALIVE["sign"] = nbkr_is_sign_pc()
            if was is not None and NBKR_ALIVE["sign"] != was:  # в app.log видно, когда флешку вынули/вставили
                print(f"[Нацбанк] {COMPUTER}: {'флешка с ключом есть' if NBKR_ALIVE['sign'] else 'флешки с ключом нет'} "
                      f"{datetime.now():%d.%m.%Y %H:%M:%S}", flush=True)
            was = NBKR_ALIVE["sign"]
            if not NBKR_ALIVE["sign"]:
                # ПК подписи (последним отмечался он), а флешки сейчас нет (17.10.2026): отмечаемся «на связи, без
                # ключа», а не молчим — иначе на других ПК это выглядит как выключенный ПК
                try:
                    old = json.loads((NBKR_QUEUE_DIR / "worker.json").read_text(encoding="utf-8"))
                except (OSError, ValueError):
                    old = {}
                # раз был ПК подписи — так и остаётся до выхода: проверка флешки или чтение worker.json может
                # сорваться, и приложение не должно из-за этого закрыться вместе со страницей (19.10.2026)
                presence.keep_alive = presence.keep_alive or (bool(COMPUTER) and old.get("computer") == COMPUTER)
                if presence.keep_alive:
                    _sign_pc["ever"] = True  # флешку вставят — увидим через 30 с, а не через 3 мин
                    beat(nokey=True)
                continue
            presence.keep_alive = True  # ПК подписи: приложение не закрывается вместе со страницей
            NBKR_QUEUE_DIR.mkdir(parents=True, exist_ok=True)
            if not recovered:  # задания, прерванные выключением/перезапуском, — снова в очередь
                try:
                    autostart = nbkr_ensure_autostart()
                except Exception as exc:  # noqa: BLE001
                    print(f"[Нацбанк] автозагрузка: {exc}", flush=True)
                for w in NBKR_QUEUE_DIR.glob("*.work.json"):
                    os.replace(w, w.with_name(w.name.replace(".work.json", ".job.json")))
                recovered = True
            beat()
            for old in NBKR_QUEUE_DIR.glob("*.result.json"):  # результаты храним 2 дня
                if time.time() - old.stat().st_mtime > 2 * 86400:
                    old.unlink(missing_ok=True)
            for job in sorted(NBKR_QUEUE_DIR.glob("*.job.json")):
                if NBKR_LOCK.locked():  # здесь сейчас подписывают/отправляют вручную — задание подождёт
                    break
                work = job.with_name(job.name.replace(".job.json", ".work.json"))
                try:
                    os.replace(job, work)  # взяли задание
                except OSError:
                    continue
                info = json.loads(work.read_text(encoding="utf-8"))
                NBKR_ALIVE["job"] = True
                try:  # uploads — «Статусы на портале» (только чтение); иначе — подпись и отправка
                    kind = info.get("kind")
                    if kind == "uploads":
                        res = nbkr_portal_uploads()
                    elif kind == "plan":  # что не импортировано на портале — для плана дат (только чтение)
                        res = nbkr_plan_portal(date.fromisoformat(str(info.get("opday"))))
                    elif kind == "find":  # поиск отчётов по имени в загрузках портала за ~2 месяца (только чтение)
                        res = nbkr_portal_find([str(n) for n in info.get("files") or []])
                    elif kind == "fetch":  # принятые порталом, но не в архиве — скачать в архив
                        res = nbkr_portal_fetch([str(n) for n in info.get("files") or []])
                    else:
                        res = nbkr_sign_and_send([str(n) for n in info.get("files") or []]
                                                 + nbkr_take_archived([str(r) for r in info.get("archived") or []]),
                                                 bool(info.get("force")))
                except Exception as exc:  # noqa: BLE001 — ошибку отдаём на страницу заказавшего
                    res = {"error": str(exc), "signed": [], "sent": []}
                finally:
                    NBKR_ALIVE.update(job=False, t=time.monotonic())
                res.update(id=info.get("id"), done=datetime.now().isoformat(timespec="seconds"),
                           computer=os.environ.get("COMPUTERNAME", ""))
                tmp = work.with_name(work.name.replace(".work.json", ".tmp"))
                tmp.write_text(json.dumps(res, ensure_ascii=False, default=str), encoding="utf-8")
                os.replace(tmp, work.with_name(work.name.replace(".work.json", ".result.json")))
                work.unlink(missing_ok=True)
                print(f"[Нацбанк] задание {info.get('id')} от {info.get('computer')} выполнено", flush=True)
        except Exception as exc:  # noqa: BLE001 — фон не должен умирать (сеть моргнула и т.п.)
            print(f"[Нацбанк] фон: {exc}", flush=True)


def nbkr_folder(folder: str) -> Path:
    if not folder.strip():
        NBKR_SIGNED_DIR.mkdir(parents=True, exist_ok=True)
    path = Path(folder.strip() or NBKR_SIGNED_DIR)
    if not path.is_dir():
        raise ValueError(f"Нет папки {path}")
    return path


def nbkr_files(folder: str) -> dict[str, Any]:
    """Отчёты для Нацбанка (R….BNK….xlsx) за последнюю неделю: новые сверху, с отметкой о подписи."""
    from automation_hub.nbkr_sign import is_signed

    path = nbkr_folder(folder)
    signed_dir = NBKR_SIGNED_DIR
    files = []
    for f in path.glob("R*.BNK.*.xlsx"):  # всё, что ещё не отправлено (отправленные уходят в архив)
        stat = f.stat()
        copy = signed_dir / f.name
        try:
            signed = (copy.is_file() and is_signed(copy)) or is_signed(f)
        except Exception:  # noqa: BLE001 — не книга Excel / открыт: покажем, подписать не дадим
            signed = None
        files.append({"name": f.name, "time": datetime.fromtimestamp(stat.st_mtime).strftime("%d.%m.%Y %H:%M"),
                      "mtime": stat.st_mtime, "signed": signed})
    files.sort(key=lambda x: -x["mtime"])
    return {"folder": str(path), "signed_folder": str(signed_dir), "files": files}


NBKR_PORTAL = "https://172.16.224.14:8443"
NBKR_CAPTURE_DIR = APP_DIR / "nbkr-portal"  # снимок страницы входа портала — для разработки загрузки


def nbkr_portal_capture() -> dict[str, Any]:
    """Снимок портала для разработки загрузки: страница входа, а если в .env есть NBKR_PORTAL_LOGIN/PASSWORD —
    один вход и страница после входа со скриптами. Только просмотр: ничего не загружает. Пароль не пишется."""
    import http.cookiejar
    import re
    import ssl
    import urllib.parse
    import urllib.request

    ctx = ssl._create_unverified_context()  # noqa: S323 — у портала внутренний сертификат НБКР
    opener = urllib.request.build_opener(urllib.request.HTTPSHandler(context=ctx),
                                         urllib.request.HTTPCookieProcessor(http.cookiejar.CookieJar()))
    out = NBKR_CAPTURE_DIR / datetime.now().strftime("%Y%m%d-%H%M%S")
    log: list[str] = []
    saved = 0

    def fetch(url: str, form: dict[str, str] | None = None) -> tuple[str, bytes]:
        body = urllib.parse.urlencode(form).encode() if form else None
        req = urllib.request.Request(url, data=body, headers={"User-Agent": "Mozilla/5.0"})
        with opener.open(req, timeout=30) as r:
            log.append(f"{r.status} {'POST' if form else 'GET'} {url} -> {r.geturl()}\n"
                       + "".join(f"  {k}: {v}\n" for k, v in r.getheaders() if k.lower() != "set-cookie"))
            return r.geturl(), r.read(5_000_000)

    def save_page(prefix: str, final: str, page: bytes) -> None:
        nonlocal saved
        out.mkdir(parents=True, exist_ok=True)
        (out / f"{prefix}.html").write_bytes(page)
        saved += 1
        links = re.findall(rb'(?:src|href)\s*=\s*["\']([^"\'#]+\.(?:js|css)(?:\?[^"\']*)?)["\']', page)
        for i, link in enumerate(dict.fromkeys(links)):
            url = urllib.parse.urljoin(final, link.decode("utf-8", "replace"))
            if not url.startswith(NBKR_PORTAL):
                continue
            try:
                _, body = fetch(url)
                name = re.sub(r"[^\w.-]", "_", url.split("?")[0].rsplit("/", 1)[-1])[:80]
                (out / f"{prefix}-{i:02d}-{name}").write_bytes(body)
                saved += 1
            except Exception as exc:  # noqa: BLE001
                log.append(f"ошибка {url}: {exc}\n")

    try:
        final, page = fetch(NBKR_PORTAL + "/sp/public/login")
        save_page("login", final, page)
        login, password = os.environ.get("NBKR_PORTAL_LOGIN", ""), os.environ.get("NBKR_PORTAL_PASSWORD", "")
        if not (login and password):
            note = "без входа: в .env нет NBKR_PORTAL_LOGIN / NBKR_PORTAL_PASSWORD"
        else:  # одна попытка входа — как форма на странице (username, password)
            final, page = fetch(NBKR_PORTAL + "/sp/public/login", {"username": login, "password": password})
            if "error" in urllib.parse.urlparse(final).query or "/public/login" in final:
                note = "портал не принял логин/пароль из .env — проверьте их (повторно не пробую)"
            else:
                save_page("after-login", final, page)
                note = "вход выполнен, страница после входа сохранена"
        log.append(note + "\n")
    finally:
        if out.exists() or log:
            out.mkdir(parents=True, exist_ok=True)
            (out / "log.txt").write_text("".join(log), encoding="utf-8")
    return {"folder": str(out), "saved": saved, "note": note}

def nbkr_portal_uploads() -> dict[str, Any]:
    """Последние загрузки на портале со статусами — только чтение. Сырой ответ — в nbkr-portal (для разработки)."""
    from automation_hub.nbkr_portal import IMPORTED, Portal, status_name

    portal = Portal()
    portal.login()
    uploads = portal.uploads(100)  # неделя загрузок — для обратной сверки с архивом
    NBKR_CAPTURE_DIR.mkdir(parents=True, exist_ok=True)
    (NBKR_CAPTURE_DIR / f"uploads-{datetime.now():%Y%m%d-%H%M%S}.json").write_text(
        json.dumps({"uploads": uploads}, ensure_ascii=False, indent=1), encoding="utf-8")
    from automation_hub import nbkr_reports

    archive = nbkr_archive()
    rows = []
    for u in (uploads or {}).get("list", []) if isinstance(uploads, dict) else []:
        name, ok = u.get("fileName", ""), str(u.get("status")) == IMPORTED
        archived = ""
        if ok and nbkr_reports.section_of(name):  # наши разделы: импортированный должен лежать в архиве
            try:
                archived = "да" if (nbkr_reports.archive_folder(archive, name) / name).is_file() else "НЕТ"
            except Exception:  # noqa: BLE001
                archived = "?"
        rows.append({"file": name, "status": status_name(u.get("status")), "ok": ok, "archived": archived, "at": u.get("uploadedTime"),
                     "time": u.get("uploadedTimeString") or u.get("uploadedTime") or "", "user": u.get("userLogin", "")})
    # Обратная сверка: отчёты РБО за последнюю неделю, лежащие в архиве, но не импортированные на портале
    week_ago = date.today() - timedelta(days=7)
    imported = {r["file"] for r in rows if r["ok"]}
    last = {}
    for r in reversed(rows):  # список с портала — новые сверху; берём последний статус по имени
        last[r["file"]] = r["status"]
    not_sent = []
    for year in {date.today().year, week_ago.year}:
        for f in (archive / f"РБО {year}").rglob("R*.BNK.*.xlsx") if (archive / f"РБО {year}").is_dir() else []:
            day = nbkr_reports.name_date(f.name)
            if day and day >= week_ago and nbkr_reports.section_of(f.name) and f.name not in imported:
                not_sent.append({"file": f.name, "portal": last.get(f.name, "не отправлялся"),
                                 "folder": str(f.parent.relative_to(archive))})
    since = datetime.now(timezone.utc) - timedelta(days=7)  # показываем загрузки за ту же неделю, что и сверка

    def recent(r: dict[str, Any]) -> bool:
        try:
            return datetime.fromisoformat(str(r.pop("at"))) >= since
        except (TypeError, ValueError):
            return False
    return {"rows": [r for r in rows if recent(r)], "not_sent": sorted(not_sent, key=lambda x: x["file"])}


def nbkr_save_to_archive(name: str, data: bytes, archive: Path) -> Path:
    from automation_hub.nbkr_reports import archive_folder

    target = archive_folder(archive, name) / name
    target.parent.mkdir(parents=True, exist_ok=True)
    tmp = target.with_name(name + ".tmp")
    tmp.write_bytes(data)
    os.replace(tmp, target)
    return target


def nbkr_portal_fetch(names: list[str]) -> dict[str, Any]:
    """Скачать с портала принятые («Импортирован») файлы, которых нет в архиве, — прямо в архив. Существующие не трогаем."""
    from automation_hub.nbkr_portal import IMPORTED, Portal
    from automation_hub.nbkr_reports import archive_folder

    portal = Portal()
    portal.login()
    rows = portal.history(6)
    archive = nbkr_archive()
    out = {}
    for name in names:
        target = archive_folder(archive, name) / name
        ok = [u for u in rows if u.get("fileName") == name and str(u.get("status")) == IMPORTED]
        if target.is_file():
            out[name] = f"уже в архиве: {target}"
        elif not ok:
            out[name] = "на портале нет принятого файла с таким именем"
        else:
            row = max(ok, key=lambda u: u.get("id", 0))
            out[name] = f"скачан с портала (принят {row.get('uploadedTimeString', '')}) → {nbkr_save_to_archive(name, portal.download(row.get('id')), archive)}"
    return {"fetched": out}


def nbkr_portal_find(names: list[str]) -> dict[str, Any]:
    """Какие из этих файлов есть в загрузках портала (за ~2 месяца) и с каким статусом — только чтение."""
    from automation_hub.nbkr_portal import Portal, status_name

    portal = Portal()
    portal.login()
    rows = portal.history(6)
    found = {n: [{"status": status_name(u.get("status")), "time": u.get("uploadedTimeString", ""), "user": u.get("userLogin", "")}
                 for u in rows if u.get("fileName") == n] for n in names}
    oldest = rows[-1].get("uploadedTimeString", "") if rows else ""
    return {"found": found, "searched": len(rows), "oldest": oldest}


def nbkr_ready() -> dict[str, Any]:
    """Подписанные файлы в ready-reports\\Нацбанк — готовы к отправке на портал."""
    from automation_hub.nbkr_sign import is_signed

    files = []
    for f in sorted(NBKR_SIGNED_DIR.glob("*.xlsx"), key=lambda p: -p.stat().st_mtime) if NBKR_SIGNED_DIR.is_dir() else []:
        try:
            if is_signed(f):
                files.append({"name": f.name, "time": datetime.fromtimestamp(f.stat().st_mtime).strftime("%d.%m.%Y %H:%M")})
        except Exception:  # noqa: BLE001 — не книга / открыт
            pass
    return {"folder": str(NBKR_SIGNED_DIR), "files": files}


def nbkr_send(names: list[Any], force: bool = False) -> dict[str, Any]:
    """Отправить подписанные файлы на портал (как «Загрузить файл»), затем до 2 минут ждать статуса каждого.
    Каждый файл уходит один раз, без повторов. Неподписанные не отправляем."""
    from automation_hub.nbkr_portal import IMPORTED, IN_PROGRESS, Portal, error_text, status_name
    from automation_hub.nbkr_reports import archive_folder, move_to_archive
    from automation_hub.nbkr_sign import is_signed

    chosen = []
    for name in names:
        f = NBKR_SIGNED_DIR / str(name)
        if f.parent != NBKR_SIGNED_DIR or not f.is_file():
            raise ValueError(f"Нет файла {name}")
        if not is_signed(f):
            raise ValueError(f"{f.name} не подписан — не отправляю")
        chosen.append(f)
    if not chosen:
        raise ValueError("Отметьте файлы для отправки")
    if not NBKR_LOCK.acquire(blocking=False):
        raise ValueError("Подпись или отправка уже идёт — дождитесь окончания")
    raw: dict[str, Any] = {"sent": {}, "polls": [], "errors": {}}
    try:
        portal = Portal()
        portal.login()
        started = datetime.now(timezone.utc) - timedelta(minutes=2)  # запас на расхождение часов с порталом
        results: dict[str, dict[str, Any]] = {}

        def newest(page: Any, name: str, since: datetime) -> dict[str, Any] | None:
            rows = [u for u in (page or {}).get("list", []) if u.get("fileName") == name
                    and datetime.fromisoformat(str(u.get("uploadedTime"))) >= since]
            return max(rows, key=lambda u: u.get("id", 0)) if rows else None

        # Сверка до отправки — по последним 100 загрузкам (~2 недели, как окно плана дат 10 дней): отчёт с этим именем «В обработке» — ждём его статус;
        # уже «Импортирован» — не шлём второй раз (если только не «Сформировать заново» = force), кладём в архив.
        # После «Отказано»/ошибки — отправляем снова (портал в выходные отказывает, в понедельник принимает).
        history = portal.history(1)
        raw["before"] = history
        archive = nbkr_archive()
        to_upload = []
        for f in chosen:
            same = [u for u in history if u.get("fileName") == f.name]
            prev = max(same, key=lambda u: u.get("id", 0)) if same else None
            code = str(prev.get("status")) if prev else ""
            if code in IN_PROGRESS:
                since = datetime.fromisoformat(str(prev.get("uploadedTime"))) - timedelta(seconds=1)
                results[f.name] = {"file": f.name, "status": status_name(code), "wait": True, "since": since,
                                   "note": "уже был на портале — повторно не отправлял"}
            elif code == IMPORTED and not force:
                r = results[f.name] = {"file": f.name, "status": status_name(code), "ok": True,
                                       "details": f"уже принят порталом {prev.get('uploadedTimeString', '')} — повторно не отправлял"}
                try:
                    kept = archive_folder(archive, f.name) / f.name
                    if kept.is_file():  # в архиве уже лежит отправленный — его не трогаем, копию убираем
                        f.unlink()
                    else:
                        try:  # в архив — тот самый файл, что принял Нацбанк (с портала), а не сформированный заново
                            nbkr_save_to_archive(f.name, portal.download(prev.get("id")), archive)
                            f.unlink()
                            r["details"] += "; в архив скачан файл с портала"
                        except Exception as exc:  # noqa: BLE001
                            move_to_archive(f, archive)
                            r["details"] += f"; с портала не скачался ({exc}) — в архив положен сформированный"
                    r["archived"] = str(kept)
                    r["details"] += "; в архиве: " + r["archived"]
                except Exception as exc:  # noqa: BLE001
                    r["details"] += f"; в архив не перенесён: {exc}"
            else:
                to_upload.append(f)
        for f in to_upload:
            try:
                raw["sent"][f.name] = portal.upload(f.name, f.read_bytes()).decode("utf-8", "replace")[:2000]
                results[f.name] = {"file": f.name, "status": "отправлен, жду статус", "wait": True, "since": started}
            except Exception as exc:  # noqa: BLE001 — остальные не отправляем: связь/сессия под вопросом
                results[f.name] = {"file": f.name, "status": f"не отправлен: {exc}", "error": True}
                for rest in to_upload[to_upload.index(f) + 1:]:
                    results[rest.name] = {"file": rest.name, "status": "не отправлен (остановлено после ошибки)", "error": True}
                break
        deadline = time.time() + 120
        while any(r.get("wait") for r in results.values()) and time.time() < deadline:
            time.sleep(5)
            page = portal.uploads(50)
            raw["polls"].append(page)
            for name, r in results.items():
                if not r.get("wait"):
                    continue
                row = newest(page, name, r["since"])
                if row is None:
                    continue
                code = str(row.get("status"))
                r.update(status=status_name(code), time=row.get("uploadedTimeString", ""))
                if code in IN_PROGRESS:
                    continue
                r["wait"] = False
                if code == IMPORTED:
                    r["ok"] = True
                    try:  # отправленный подписанный — в архив РБО, в папку своего месяца
                        r["archived"] = str(move_to_archive(NBKR_SIGNED_DIR / name, nbkr_archive()))
                    except Exception as exc:  # noqa: BLE001
                        r["details"] = f"в архив не перенесён: {exc}"
                else:
                    r["error"] = True
                    try:
                        details = portal.import_status(row.get("id"), row.get("type"))
                        raw["errors"][name] = details
                        r["details"] = error_text(details)
                    except Exception as exc:  # noqa: BLE001
                        r["details"] = f"текст ошибки не получен: {exc}"
        for r in results.values():
            r.pop("since", None)
            if r.get("note") and not r.get("error"):
                r["details"] = r.pop("note") + ("; " + r["details"] if r.get("details") else "") + (
                    "; в архиве: " + r["archived"] if r.get("archived") else "")
            if r.pop("wait", False):
                r["status"] = (r["status"] if r["status"] != "отправлен, жду статус" else "отправлен") + " — статус не дождался за 2 мин, проверьте «Статусы на портале»"
        return {"results": list(results.values())}
    finally:
        NBKR_LOCK.release()
        NBKR_CAPTURE_DIR.mkdir(parents=True, exist_ok=True)
        (NBKR_CAPTURE_DIR / f"send-{datetime.now():%Y%m%d-%H%M%S}.json").write_text(
            json.dumps(raw, ensure_ascii=False, indent=1, default=str), encoding="utf-8")


def nbkr_sign_files(folder: str, names: list[Any]) -> dict[str, Any]:
    from automation_hub.nbkr_reports import fill_formula_values
    from automation_hub.nbkr_sign import is_signed, sign_files

    path = nbkr_folder(folder)
    chosen = []
    for name in names:
        f = path / str(name)
        if f.parent != path or not f.is_file() or not f.name.lower().endswith(".xlsx"):
            raise ValueError(f"Нет файла {name}")
        chosen.append(f)
    if not chosen:
        raise ValueError("Отметьте отчёты для подписи")
    if not NBKR_LOCK.acquire(blocking=False):
        raise ValueError("Подпись уже идёт — дождитесь окончания")
    try:
        for f in chosen:  # формулы без значений Excel пересчитает при открытии — и назовёт подпись недействительной
            try:
                if not is_signed(f):
                    fill_formula_values(f)
            except Exception as exc:  # noqa: BLE001 — не мешаем подписи, подпишем как есть
                print(f"[Нацбанк] значения формул {f.name}: {exc}", flush=True)
        with tempfile.TemporaryDirectory() as work:
            results = sign_files(chosen, NBKR_SIGNED_DIR, Path(work))
    finally:
        NBKR_LOCK.release()
    return {"results": results, "signed_folder": str(NBKR_SIGNED_DIR)}


def prune_memorial_orders(folder: Path, pattern: str = "Сводный мемориальный ордер*.xls*") -> None:
    """Скачанные ордера старше суток удаляем; остальные файлы в папке не трогаем."""
    limit = time.time() - 86400
    for old in folder.glob(pattern) if folder.is_dir() else []:
        try:
            if old.is_file() and old.stat().st_mtime < limit:
                old.unlink()
        except OSError:
            pass  # открыт в Excel — удалим в другой раз


# ---------- «Формы Нацбанка» (формы 1, 2 + пробный баланс и выписки — письмом в Outlook) ----------

NBF_SETTINGS = APP_DIR / "nbkr-forms-settings.json"  # адрес «Кому» (данные пользователя, выкладка не трогает)
NBF_TEMPLATES = APP_DIR / "nbkr-forms-templates"
NBF_LOCK = threading.Lock()


def nbf_all_dir() -> Path:
    """Папка R:\\ALL, куда казначейство и кредитный отдел кладут свои части формы 1."""
    local = Path("R:/ALL")
    return local if local.is_dir() else Path(r"\\192.168.0.55\Server\ALL")


def nbf_settings() -> dict[str, Any]:
    try:
        return json.loads(NBF_SETTINGS.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return {}


def nbf_save_to(to: str, wait: int | None = None) -> str:
    settings = nbf_settings()
    settings["to"] = to.strip()
    if wait is not None:
        settings["wait"] = wait
    tmp = NBF_SETTINGS.with_suffix(".tmp")
    tmp.write_text(json.dumps(settings, ensure_ascii=False, indent=1), encoding="utf-8")
    os.replace(tmp, NBF_SETTINGS)
    return settings["to"]


def nbf_wait() -> int:
    """Сколько секунд ждать каждую выписку групп (поле на вкладке, запоминается; по умолчанию 90)."""
    try:
        return min(900, max(30, int(nbf_settings().get("wait", 90))))
    except (TypeError, ValueError):
        return 90


def nbf_report_day(service: "ReportService") -> date:
    """День отчёта: последний рабочий день до опердня АБС (вечером после перехода — сегодня, утром — вчера)."""
    form = service.with_relogin(lambda: service.require_client().transaction_form())
    day = datetime.fromisoformat(form["date"][:19]).date() - timedelta(days=1)
    while day.weekday() >= 5:
        day -= timedelta(days=1)
    return day


def nbf_state(service: "ReportService", text: str = "") -> dict[str, Any]:
    from automation_hub import nbkr_forms

    day = datetime.strptime(text.strip(), "%d.%m.%Y").date() if text.strip() else nbf_report_day(service)
    treasury, loans = nbkr_forms.find_sources(nbf_all_dir(), day)
    return {"day": day.strftime("%d.%m.%Y"), "to": nbf_settings().get("to", ""),
            "treasury": treasury.name if treasury else "", "loans": loans.name if loans else "",
            "monday": day.weekday() == 0, "groups": list(nbkr_forms.GROUPS), "wait": nbf_wait()}


# ---------- мини-вкладка «Выписка в ALL»: выписка по счёту из «Массива лицевых счетов» → R:\ALL ----------

ACC_STATEMENT_ACCOUNT = "1166090100000684"  # 60901 «Доходы(убытки) по валюте» (курсовая разница)
ACC_STATEMENT_NAME = "Доходы(убытки) по валюте"


def acc_file(day: date) -> str:
    return f"{ACC_STATEMENT_NAME} KGS {ACC_STATEMENT_ACCOUNT} за {day:%d.%m.%Y}.xls"


def acc_state(service: "ReportService", text: str = "", corr_text: str = "") -> dict[str, Any]:
    """Даты частей вкладки: выписка 60901 — закрытый день (после перехода); корсчета — текущий опердень (днём)."""
    day = datetime.strptime(text.strip(), "%d.%m.%Y").date() if text.strip() else nbf_report_day(service)
    corr_day = datetime.strptime(corr_text.strip(), "%d.%m.%Y").date() if corr_text.strip() else _acc_opday(service)
    target = nbf_all_dir() / acc_file(day)
    return {"day": day.strftime("%d.%m.%Y"), "corr_day": corr_day.strftime("%d.%m.%Y"), "account": ACC_STATEMENT_ACCOUNT,
            "folder": str(nbf_all_dir()), "name": target.name, "exists": target.exists()}


def _acc_opday(service: "ReportService") -> date:
    form = service.with_relogin(lambda: service.require_client().transaction_form())
    return datetime.fromisoformat(form["date"][:19]).date()


def _acc_ready(service: "ReportService", text: str, open_day: bool = False) -> tuple[date, Path]:
    """День закрыт в АБС (меньше опердня; open_day — можно и текущий опердень) и папка ALL доступна — иначе отказ."""
    day = datetime.strptime(text.strip(), "%d.%m.%Y").date()
    opday = _acc_opday(service)
    if open_day and day > opday:
        raise ValueError(f"День {day:%d.%m.%Y} в АБС ещё не наступил (опердень {opday:%d.%m.%Y})")
    if not open_day and day >= opday:
        raise ValueError(f"День {day:%d.%m.%Y} в АБС ещё не закрыт (опердень {opday:%d.%m.%Y}) — выписка будет неполной. "
                         "Дождитесь перехода дня.")
    folder = nbf_all_dir()
    if not folder.is_dir():
        raise ValueError(f"Нет доступа к {folder} — файл не загружен")
    return day, folder


def _acc_check(path: Path, day: date, must_have: str = "") -> int:
    """Выписка АБС: период ровно этот день (и есть нужный счёт) — вернуть число проводок за день."""
    import xlrd

    sheet = xlrd.open_workbook(str(path)).sheet_by_index(0)
    if must_have and not any(must_have in str(sheet.cell_value(r, c)) for r in range(sheet.nrows) for c in range(sheet.ncols)):
        raise ValueError(f"В скачанной выписке нет счёта {must_have} — файл не загружен")
    period = [xlrd.xldate_as_datetime(v, 0).date() for v in sheet.row_values(2) if isinstance(v, float)]
    if period != [day, day]:
        raise ValueError(f"Выписка сформирована за другой период ({period}) — файл не загружен")
    return sum(1 for r in range(sheet.nrows) if str(sheet.cell_value(r, 0)).startswith(f"{day:%Y-%m-%d}"))


def _acc_put(src: Path, target: Path) -> bool:
    replaced = target.exists()
    part = target.with_name(target.name + ".part")
    shutil.copyfile(src, part)
    os.replace(part, target)
    return replaced


def acc_run(service: "ReportService", text: str) -> dict[str, Any]:
    """Выписка по счёту 1166090100000684 (сом) за день отчёта → R:\\ALL (только чтение АБС; запись — один файл в ALL)."""
    day, folder = _acc_ready(service, text)
    with tempfile.TemporaryDirectory() as tmp:
        got = service.with_relogin(lambda: service.require_client().account_statement_xls(ACC_STATEMENT_ACCOUNT, day, tmp, 417))
        moves = _acc_check(got, day, ACC_STATEMENT_ACCOUNT)
        target = folder / acc_file(day)
        replaced = _acc_put(got, target)
    print(f"[Выписка в ALL] {day:%d.%m.%Y}: {target} ({moves} проводок{', заменён' if replaced else ''})", flush=True)
    return {"day": day.strftime("%d.%m.%Y"), "path": str(target), "name": target.name, "moves": moves, "replaced": replaced}


CORR_GROUPS = "10102, 10103"  # корсчета в банках-нерезидентах и резидентах
CORR_CURRENCY_IDS = {"KGS": 417, "USD": 840, "EUR": 978, "RUB": 643, "KZT": 398, "CNY": 156}


def _file_safe(text: str) -> str:
    """Название счёта для имени файла: без символов, запрещённых в Windows (кавычки и т.п.)."""
    text = re.sub(r"\bК/с\b", "Корр. счет", text)  # «К/с в РНКО…» — косая черта в имени файла запрещена
    return " ".join(re.sub(r'[\\/:*?"<>|«»]', "", text).split())


def corr_accounts(service: "ReportService", day: date) -> list[dict[str, Any]]:
    """Все счета групп 10102, 10103 (все валюты, и без движения) с числом проводок за день — одна сводная выписка АБС."""
    import xlrd
    from automation_hub.tolubay import ROOT

    d = day.strftime("%d.%m.%Y")
    fields = {"Branch.All": "True", "Branch.Value": "5", "Office.All": "True", "Office.Value": "19",
              "BalanceGroups.Value": CORR_GROUPS, "Currency.All": "True", "Currency.Value": "417",
              "Period.StartDate": d, "Period.EndDate": d, "DisplaySummaryBalancesEachDay.Value": "false",
              "DisplaySummaryTurnoversEachDay.Value": "false", "ExcludeAccountsWithoutTurnovers.Value": "false",
              "ExcludeRevaluationTransactions.Value": "true", "Value": "XLS"}
    with tempfile.TemporaryDirectory() as tmp:
        got = service.with_relogin(lambda: service.require_client().execute_report(
            f"{ROOT}/BalanceGroupsStatementReport/Execute", fields, tmp, fallback_name="corr")).path
        _acc_check(got, day)
        sheet = xlrd.open_workbook(str(got)).sheet_by_index(0)
        accounts: list[dict[str, Any]] = []
        for r in range(sheet.nrows):
            first = str(sheet.cell_value(r, 0))
            if first == "Счет":
                m = re.match(r"\s*(\d{16}),\s*(\d{5}),\s*([A-Z]{3})", str(sheet.cell_value(r, 2)))
                if m:
                    name = str(sheet.cell_value(r + 1, 2)) if r + 1 < sheet.nrows else ""
                    accounts.append({"account": m.group(1), "group": m.group(2), "currency": m.group(3),
                                     "name": " ".join(name.split()), "moves": 0})
            elif accounts and first.startswith(f"{day:%Y-%m-%d}"):
                accounts[-1]["moves"] += 1
    return accounts


def corr_file(acc: dict[str, Any], day: date) -> str:
    return f"{_file_safe(acc['name'])} {acc['currency']} {acc['account']} за {day:%d.%m.%Y}.xls"


def corr_list(service: "ReportService", text: str) -> dict[str, Any]:
    """Счета 10102, 10103 и движения за день — только показать (в ALL ничего не пишет)."""
    day = datetime.strptime(text.strip(), "%d.%m.%Y").date()
    folder = nbf_all_dir()
    accounts = corr_accounts(service, day)
    for a in accounts:
        a["file"] = corr_file(a, day)
        a["exists"] = (folder / a["file"]).exists()
    return {"day": day.strftime("%d.%m.%Y"), "accounts": accounts}


def corr_run(service: "ReportService", text: str) -> dict[str, Any]:
    """Корсчета 10102, 10103 за день: по каждому счёту с движением — «Выписка по счету» (как в «Массиве лицевых счетов»)
    в его валюте → R:\\ALL, в имени файла название счёта (только чтение АБС; запись — файлы в ALL)."""
    day, folder = _acc_ready(service, text, open_day=True)  # корсчета смотрят и посреди рабочего дня
    accounts = corr_accounts(service, day)
    with tempfile.TemporaryDirectory() as tmp:
        for i, a in enumerate(accounts):
            a["file"] = corr_file(a, day)
            if not a["moves"]:
                continue
            cur = CORR_CURRENCY_IDS.get(a["currency"])
            got = service.with_relogin(lambda: service.require_client().account_statement_xls(
                a["account"], day, Path(tmp) / str(i), cur))
            a["moves"] = _acc_check(got, day, a["account"])
            a["replaced"] = _acc_put(got, folder / a["file"])
            a["uploaded"] = True
    print(f"[Корсчета в ALL] {day:%d.%m.%Y}: " + ", ".join(f"{a['account']} {a['currency']} {a['moves']}"
                                                         for a in accounts if a.get("uploaded")), flush=True)
    return {"day": day.strftime("%d.%m.%Y"), "folder": str(folder), "accounts": accounts}


# ---------- вкладка «Сверка казначейства»: книга «…akp….xlsx» из R:\ALL ↔ АБС (только чтение, ничего не пишет) ----------

def tc_state(path_text: str = "") -> dict[str, Any]:
    from automation_hub import treasury_check as tc

    book = Path(path_text) if path_text.strip() else tc.find_book(nbf_all_dir())
    if book is None or not book.is_file():
        return {"file": "", "name": "", "days": [], "day": "", "folder": str(nbf_all_dir())}
    days = tc.sheet_days(book)
    return {"file": str(book), "name": book.name, "days": [f"{d:%d.%m.%Y}" for d in days],
            "day": f"{days[-1]:%d.%m.%Y}" if days else "", "folder": str(nbf_all_dir())}


def tc_run(service: "ReportService", path_text: str, text: str) -> dict[str, Any]:
    """Корсчета 10102/10103 и «Итого обязательств» (кроме сома) с листа дня ↔ остатки и «Общий отчет по депозитам» АБС."""
    from automation_hub import treasury_check as tc
    from automation_hub.tolubay import ROOT

    book = Path(path_text)
    if not book.is_file():
        raise ValueError("Файл казначейства не найден — выберите его кнопкой «…»")
    day = tc.parse_day(text)
    opday = _acc_opday(service)
    if day > opday:
        raise ValueError(f"День {day:%d.%m.%Y} в АБС ещё не наступил (опердень {opday:%d.%m.%Y})")
    sheet = tc.read_treasury(book, day)
    d = day.strftime("%d.%m.%Y")
    with tempfile.TemporaryDirectory() as tmp:
        fields = {"Branch.All": "True", "Branch.Value": "5", "Office.All": "True", "Office.Value": "19",
                  "BalanceGroups.Value": CORR_GROUPS, "Currency.All": "True", "Currency.Value": "417",
                  "Period.StartDate": d, "Period.EndDate": d, "DisplaySummaryBalancesEachDay.Value": "false",
                  "DisplaySummaryTurnoversEachDay.Value": "false", "ExcludeAccountsWithoutTurnovers.Value": "false",
                  "ExcludeRevaluationTransactions.Value": "true", "Value": "XLS"}
        # отчёты независимы — одновременно на нескольких сессиях АБС (по очереди ~30 с, дольше всех — депозиты ~19 с);
        # у каждой выписки своя папка, чтобы одноимённые файлы не затёрли друг друга
        pnl_accounts = [("income", a) for a in tc.INCOME_ACCOUNTS] + [("expense", a) for a in tc.EXPENSE_ACCOUNTS]

        # ошибка одного отчёта АБС (03.11.2026: «Общий отчет по депозитам» падал в самой АБС) не роняет всю сверку —
        # остальные части показываем, у сломанной — пометка с текстом ошибки
        def soft(task: Any) -> Any:
            def run(c: Any) -> Any:
                try:
                    return task(c)
                except AuthenticationError:
                    raise
                except Exception as exc:  # noqa: BLE001
                    return exc
            return run

        tasks = [soft(lambda c: c.deposits_full_report(day, Path(tmp) / "dep", tc.REPORT_COLUMNS)),
                 soft(lambda c: c.execute_report(f"{ROOT}/BalanceGroupsStatementReport/Execute", fields,
                                                 Path(tmp) / "corr", fallback_name="corr").path),
                 *[soft(lambda c, i=i, a=a: c.account_statement_xls(a, day, Path(tmp) / f"pnl-{i}", None))
                   for i, (_, a) in enumerate(pnl_accounts)]]
        report, stmt, *statements = service.with_relogin(lambda: service.require_client().parallel(tasks))

        def part(name: str, read: Any) -> tuple[Any, str]:
            try:
                return read(), ""
            except Exception as exc:  # noqa: BLE001
                print(f"[Сверка казначейства] {d}: {name}: {exc}", flush=True)
                text = str(exc).removeprefix(name + ": ")
                return None, f"{name} из АБС не получен: {text}"

        def corr_read() -> Any:
            if isinstance(stmt, Exception):
                raise stmt
            _acc_check(stmt, day)
            return tc.abs_corr_balances(stmt)

        def liab_read() -> Any:
            if isinstance(report, Exception):
                raise report
            return tc.abs_liabilities(report)

        def pnl_read() -> Any:
            sums = {"income": 0.0, "expense": 0.0}
            for (key, acc), xls in zip(pnl_accounts, statements):
                if isinstance(xls, Exception):
                    raise xls
                sums[key] += tc.statement_turnover(xls, acc)
            return sums

        balances, corr_error = part("Остатки корсчетов («Сводная выписка по балансовым группам»)", corr_read)
        liabilities, liab_error = part("«Общий отчет по депозитам»", liab_read)
        pnl_abs, pnl_error = part("Выписки по счетам доходов/расходов", pnl_read)

    def row(base: dict[str, Any], t: float, a: float | None) -> dict[str, Any]:
        t = round(t, 2)
        if a is None:
            return {**base, "treasury": t, "abs": None, "diff": None}
        return {**base, "treasury": t, "abs": round(a, 2), "diff": round(a - t, 2)}

    pnl = []
    for key, label in (("income", "Операционные доходы за день (сом)"), ("expense", "Операционные расходы за день (сом)")):
        pnl.append(row({"label": label}, sheet["pnl"].get(key, 0.0), None if pnl_abs is None else pnl_abs[key]))
    corr = []
    for (bank, cur), value in sorted(sheet["corr"].items(), key=lambda kv: (kv[0][0], kv[0][1])):
        corr.append(row({"bank": bank, "currency": cur}, value, None if balances is None else balances.get((bank, cur), 0.0)))
    liab = []
    if liabilities is not None:
        totals, clients, branches = liabilities
        tre_clients = tc.treasury_clients(book, day)
    for cur, value in sheet["liabilities"].items():
        if liabilities is None:
            liab.append(row({"currency": cur, "branches": 0.0, "details": []}, value, None))
            continue
        a = round(totals.get(cur, 0.0), 2)
        b = round(branches.get(cur, 0.0), 2)
        liab.append({"currency": cur, "treasury": round(value, 2), "abs": a, "diff": round(a - value, 2),
                     "branches": b, "diff_no_branches": round(a - b - value, 2),
                     "details": tc.differences(clients.get(cur, {}), tre_clients.get(cur, {})) if abs(a - value) >= 0.01 else []})
    errors = [e for e in (corr_error, liab_error, pnl_error) if e]
    if len(errors) == 3:
        raise ValueError("АБС не отдала ни одного отчёта: " + "; ".join(errors))
    ok =all(x["diff"] is None or abs(x["diff"]) < 0.01 for x in corr + liab + pnl)
    print(f"[Сверка казначейства] {d}: {'всё сошлось' if ok else 'есть расхождения'}"
          f"{' (частично: ' + str(len(errors)) + ' отчёт(а) АБС не получено)' if errors else ''}", flush=True)
    return {"day": d, "file": book.name, "ok": ok, "corr": corr, "liabilities": liab, "pnl": pnl,
            "errors": {"corr": corr_error, "liabilities": liab_error, "pnl": pnl_error}}


# ---------- вкладка «Поиск по ИНН»: список из Excel — есть ли клиент в АБС (только поиск клиента) ----------

INN_SESSIONS = 8  # 05.11.2026 на АБС: 4 сессии — 6000 ИНН за 2,5 мин, 8 — за 1,3 мин


def inn_state(path_text: str, sheet: str = "") -> dict[str, Any]:
    from automation_hub import inn_check

    path = Path(path_text)
    if not path.is_file():
        raise ValueError("Файл не найден — выберите его кнопкой «Выбрать файл»")
    names, name, rows = inn_check.read_sheets(path, sheet)
    cols = inn_check.columns(rows)
    best = max(cols, key=lambda c: c["inn"], default=None)  # столбец, где больше всего ИНН, — выбран сразу
    return {"file": str(path), "name": path.name, "sheets": names, "sheet": name, "rows": len(rows), "columns": cols,
            "col": best["index"] if best and best["inn"] else None, "fill": inn_check.guess_fill_columns(cols)}


def _inn_day(text: Any, what: str) -> date:
    text = str(text or "").strip()
    for fmt in ("%Y-%m-%d", "%d.%m.%Y"):
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            pass
    raise ValueError(f"Укажите дату «{what}» периода")


def inn_fill(service: "ReportService", data: dict[str, Any]) -> dict[str, Any]:
    """«Заполнить ответ» (заказчик 25.11.2026): по каждому ИНН — есть ли у клиента счёт нужных групп, существовавший в
    периоде; в КОПИЮ файла вписываем да/нет, номер, даты открытия и закрытия, банк — только в выбранные столбцы.
    Вход — отдельная учётка АБС (счета филиалов видны не всем); логин и пароль нигде не сохраняются. Только чтение."""
    from automation_hub import inn_check

    path, sheet, col = Path(str(data.get("file", ""))), str(data.get("sheet", "")), int(data.get("col", -1))
    if not path.is_file():
        raise ValueError("Файл не найден — выберите его кнопкой «Выбрать файл»")
    if path.suffix.lower() != ".xlsx":
        raise ValueError("Заполнять можно только .xlsx — сохраните список в Excel как «Книга Excel (.xlsx)»")
    if col < 0:
        raise ValueError("Выберите столбец с ИНН")
    start, end = _inn_day(data.get("from"), "с"), _inn_day(data.get("to"), "по")
    if start > end:
        raise ValueError("Начало периода позже конца")
    groups = inn_check.parse_groups(str(data.get("groups", "")))
    raw = data.get("cols") or {}
    cols = {k: (int(raw[k]) if str(raw.get(k, "")).strip() not in ("", "-1") else None) for k in inn_check.FILL_COLUMNS}
    if cols["yes"] is None:
        raise ValueError("Выберите столбец, куда писать «да / нет»")
    chosen = [c for c in cols.values() if c is not None]
    if col in chosen or len(chosen) != len(set(chosen)):
        raise ValueError("Столбцы для записи должны быть разными и не столбцом с ИНН")
    bank = " ".join(str(data.get("bank", "")).split())
    if cols["bank"] is not None and not bank:
        raise ValueError("Впишите наименование банка (или выберите «не заполнять»)")
    names, name, rows = inn_check.read_sheets(path, sheet)
    if sheet and name != sheet:
        raise ValueError(f"В книге нет листа «{sheet}» — выберите файл ещё раз")
    cells = [r[col] if col < len(r) else None for r in rows][1 if inn_check.has_header(rows, col) else 0:]
    inns = list(dict.fromkeys(i for i in map(inn_check.norm_inn, cells) if i))
    if not inns:
        raise ValueError("В выбранном столбце нет ИНН (14 цифр) — выберите другой столбец")
    target = inn_check.result_path(path, APP_DIR / "ready-reports", suffix=inn_check.FILL_SUFFIX)
    login, password = str(data.get("login", "")), str(data.get("password", ""))
    if not login.strip() or not password:
        raise ValueError("Введите логин и пароль учётки АБС, у которой есть доступ к филиалам")
    try:
        personal = service._personal_client(login, password)  # noqa: SLF001 — тот же вход, что у «Провести»
    except ValueError as exc:
        raise ValueError(str(exc).replace("ничего не проведено", "ничего не заполнено")) from exc

    def day(text: str) -> date | None:
        return datetime.strptime(text, "%d.%m.%Y").date() if text else None

    def accounts(client: TolubayClient, c: Any) -> list[dict[str, Any]]:
        out = [{"account": a.account_no, "currency": str(a.currency_id or ""), "opened": service._abs_date(a.data.get("OpenDate")),
                "closed": service._abs_date(a.data.get("CloseDate"))} for a in client.get_accounts(c.customer_id, include_closed=True)]
        out += service._array_accounts(client, c, {(x["account"], x["currency"]) for x in out})  # noqa: SLF001 — счета филиалов
        # балансовая группа — 4–8 знаки номера: 116 20002 00039156 → 20002 (у счетов карточки группы нет)
        return [{"account": x["account"], "group": x["account"][3:8], "opened": day(x["opened"]), "closed": day(x["closed"])}
                for x in out if x["account"]]

    def task(inn: str) -> Any:
        def run(client: TolubayClient) -> list[dict[str, Any]] | None:
            for attempt in range(2):
                try:
                    found = inn_check.match(inn, client.search_customers({"SearchIdentificationNo": inn}, page_size=20))
                    return inn_check.merge_accounts([a for c in found for a in accounts(client, c)
                                                     if inn_check.fits(a, start, end, groups)])
                except (ProtocolError, OSError):  # сбой по одному ИНН не роняет всю проверку — строку не трогаем
                    if attempt:
                        return None
            return None
        return run

    t0 = time.time()
    try:
        answers = dict(zip(inns, personal.parallel([task(i) for i in inns], sessions=INN_SESSIONS)))
    except AuthenticationError as exc:
        raise ValueError("Вход в АБС оборвался — заполните ещё раз") from exc
    counts = inn_check.fill_copy(path, target, name, rows, col, answers, cols, bank)
    failed = [i for i, a in answers.items() if a is None]
    secs = round(time.time() - t0)
    print(f"[Поиск по ИНН — заполнить] {path.name} / {name}: {len(inns)} ИНН, да {counts['yes']}, ошибок {len(failed)}, "
          f"{secs} с", flush=True)
    listed = [{"inn": i, "accounts": [{"account": x["account"], "opened": f"{x['opened']:%d.%m.%Y}",
                                       "closed": f"{x['closed']:%d.%m.%Y}" if x["closed"] else ""} for x in a]}
              for i, a in answers.items() if a]
    return {"file": str(target), "name": target.name, "sheet": name, "total": len(inns), "yes": counts["yes"],
            "no": counts["no"], "failed": failed, "secs": secs, "list": listed}


def inn_run(service: "ReportService", path_text: str, sheet: str, col: int) -> dict[str, Any]:
    from automation_hub import inn_check

    path = Path(path_text)
    if not path.is_file():
        raise ValueError("Файл не найден — выберите его кнопкой «Выбрать файл»")
    if col < 0:
        raise ValueError("Выберите столбец с ИНН")
    names, name, rows = inn_check.read_sheets(path, sheet)
    if sheet and name != sheet:
        raise ValueError(f"В книге нет листа «{sheet}» — выберите файл ещё раз")
    cells =[r[col] if col < len(r) else None for r in rows][1 if inn_check.has_header(rows, col) else 0:]
    inns = list(dict.fromkeys(i for i in map(inn_check.norm_inn, cells) if i))
    if not inns:
        raise ValueError("В выбранном столбце нет ИНН (14 цифр) — выберите другой столбец")
    target = inn_check.result_path(path, APP_DIR / "ready-reports", name if len(names) > 1 else "")  # до долгой проверки

    def task(inn: str) -> Any:
        def run(client: TolubayClient) -> list[Any] | None:
            for attempt in range(2):
                try:
                    return inn_check.match(inn, client.search_customers({"SearchIdentificationNo": inn}, page_size=20))
                except (ProtocolError, OSError):  # один сбой из тысяч не роняет всю проверку — ИНН помечается
                    if attempt:
                        return None
            return None
        return run

    t0 = time.time()
    hits = service.with_relogin(lambda: service.require_client().parallel([task(i) for i in inns], sessions=INN_SESSIONS))
    found = dict(zip(inns, hits))
    inn_check.write_result(target, name, rows, col, found)
    failed = [i for i, h in found.items() if h is None]
    bad = sum(1 for v in cells if v not in (None, "") and not inn_check.norm_inn(v))
    secs = round(time.time() - t0)
    listed = [{"inn": i, "code": c.customer_id, "name": " ".join(c.name.split()), "doc": c.identity.strip(" /")}
              for i, h in found.items() if h for c in h]
    print(f"[Поиск по ИНН] {path.name}: {len(inns)} ИНН, есть {sum(1 for h in hits if h)}, ошибок {len(failed)}, {secs} с",
          flush=True)
    return {"file": str(target), "name": target.name, "total": len(inns), "found": sum(1 for h in hits if h),
            "failed": failed, "bad": bad, "secs": secs, "list": listed}


def inn_open(path_text: str) -> dict[str, Any]:
    from automation_hub import inn_check

    path = Path(path_text)
    if not path.name.endswith((inn_check.SUFFIX, inn_check.FILL_SUFFIX)) or not path.is_file():  # открываем только свой итог
        raise ValueError("Файл итога не найден — проверьте список ещё раз")
    os.startfile(path)  # noqa: S606
    return {"ok": True}


# ---------- вкладка «ОВО»: отчёт по депозитам ГО за день из выписок в «Загрузках» (перенос макросов Диспетчер_ОВО) ----------
OVO_SETTINGS = APP_DIR / "ovo-settings.json"  # общие для всех ПК: папка отчётов, шаблон, исполнители (выкладка не трогает)
OVO_TEMPLATE = SCRIPT_DIR / "ovo-templates" / "шаблон.xlsx"
OVO_RS_TEMPLATE = SCRIPT_DIR / "ovo-templates" / "РОБ СТАРК.xlsx"  # шаблон АБС «Роб Старк» (+ строка «Курсы»)
OVO_DL_DIR = APP_DIR / "ready-reports" / "ОВО"  # скачанные из АБС выписки и «Роб Старк» (по дням, 14 дней)
# группы сводной выписки: депозиты физлиц/ФКУ, 60612 (комиссия за ячейки), 21023–21027 (начисленные проценты → «АВТОМАТИЧ.ПЕРЕЧ.%%%»)
OVO_GROUPS = "20201, 20202, 20203, 20204, 20303, 20212, 20513, 20507, 60612"
OVO_OSV_GROUPS = "21021, 21023, 21024, 21025, 21027"  # ОСВ: начисленные проценты, дебет → «АВТОМАТИЧ.ПЕРЕЧ.%%%»


def ovo_settings() -> dict[str, Any]:
    try:
        saved = json.loads(OVO_SETTINGS.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        saved = {}
    return {"save_dir": str(saved.get("save_dir") or ""), "template": str(saved.get("template") or ""),
            "rs_template": str(saved.get("rs_template") or ""), "groups": str(saved.get("groups") or OVO_GROUPS),
            "osv_groups": str(saved.get("osv_groups") or OVO_OSV_GROUPS),
            "executors": [str(x) for x in saved.get("executors") or [] if str(x).strip()]}


def ovo_state() -> dict[str, Any]:
    from automation_hub.statements import printers

    s = ovo_settings()
    return {**s, "default_template": str(OVO_TEMPLATE), "default_rs_template": str(OVO_RS_TEMPLATE),
            "downloads": str(Path.home() / "Downloads"), **printers()}


def ovo_download(service: "ReportService", day: date, folder: Path) -> dict[str, Path]:
    """Две выгрузки из АБС за день (только чтение): «Сводная выписка по балансовым группам» (ГО, группы из настроек,
    все валюты, счета с оборотами) и отчёт по шаблону «Роб Старк». Имена — с датой, чтобы дни не затирали друг друга."""
    from automation_hub.tolubay import ROOT

    s = ovo_settings()
    rs_template = Path(s["rs_template"] or OVO_RS_TEMPLATE)
    if not rs_template.is_file():
        raise ValueError(f"Нет шаблона «Роб Старк»: {rs_template}")
    folder.mkdir(parents=True, exist_ok=True)
    for old in folder.glob("*.xls*"):  # уборка: старше 14 дней
        try:
            if old.stat().st_mtime < time.time() - 14 * 86400:
                old.unlink()
        except OSError:
            pass
    d = day.strftime("%d.%m.%Y")
    fields = {"Branch.All": "False", "Branch.Value": "5", "Office.All": "False", "Office.Value": "19",
              "BalanceGroups.Value": s["groups"], "Currency.All": "True", "Currency.Value": "417",
              "Period.StartDate": d, "Period.EndDate": d, "DisplaySummaryBalancesEachDay.Value": "false",
              "DisplaySummaryTurnoversEachDay.Value": "false", "ExcludeAccountsWithoutTurnovers.Value": "true",
              "ExcludeRevaluationTransactions.Value": "true", "Value": "XLS"}
    with tempfile.TemporaryDirectory() as tmp:
        st = service.with_relogin(lambda: service.require_client().execute_report(
            f"{ROOT}/BalanceGroupsStatementReport/Execute", fields, tmp, fallback_name="statement")).path
        st_to = folder / f"Сводная выписка по балансовым группам ГО {d}{st.suffix or '.xls'}"
        shutil.move(str(st), st_to)
        rs = service.with_relogin(lambda: service.require_client().generate_template_report(rs_template, d, tmp)).path
        rs_to = folder / f"РОБ СТАРК ГО {d}{rs.suffix or '.xlsx'}"
        shutil.move(str(rs), rs_to)
        osv_fields = {"Branch.All": "False", "Branch.Value": "5", "Office.All": "False", "Office.Value": "19",
                      "Currency.All": "True", "Currency.Value": "417", "BalanceGroups.Value": s["osv_groups"],
                      "AccountGroups.Value": "", "IncludeFinalTurnovers.Value": "false",
                      "IncludeSummariesByAllAccounts.Value": "false", "DisplayCalculationsInNationalCurrency.Value": "false",
                      "Period.StartDate": d, "Period.EndDate": d, "Value": "XLS"}
        osv = service.with_relogin(lambda: service.require_client().execute_report(
            f"{ROOT}/TurnoverBalanceSheetByGroupsReport/Execute", osv_fields, tmp, fallback_name="osv")).path
        osv_to = folder / f"ОСВ ГО {d}{osv.suffix or '.xls'}"
        shutil.move(str(osv), osv_to)
    return {"statement": st_to, "robstark": rs_to, "osv": osv_to}


def ovo_save_settings(data: dict[str, Any]) -> dict[str, Any]:
    save_dir = str(data.get("save_dir") or "").strip()
    template = str(data.get("template") or "").strip()
    if save_dir and not Path(save_dir).is_dir():
        raise ValueError(f"Папка для отчётов не найдена: {save_dir}")
    if template and not Path(template).is_file():
        raise ValueError(f"Файл шаблона не найден: {template}")
    rs_template = str(data.get("rs_template") or "").strip()
    if rs_template and not Path(rs_template).is_file():
        raise ValueError(f"Файл шаблона «Роб Старк» не найден: {rs_template}")
    groups = ", ".join(g for g in re.split(r"[\s,;]+", str(data.get("groups") or "")) if g) or OVO_GROUPS
    osv_groups = ", ".join(g for g in re.split(r"[\s,;]+", str(data.get("osv_groups") or "")) if g) or OVO_OSV_GROUPS
    if save_dir:
        probe = Path(save_dir) / ".ovo-write-test"
        try:
            probe.write_text("1", encoding="utf-8")
            probe.unlink()
        except OSError as exc:
            raise ValueError(f"В папку {save_dir} нельзя записать: {exc}") from exc
    names = list(dict.fromkeys(str(x).strip() for x in data.get("executors") or [] if str(x).strip()))
    OVO_SETTINGS.write_text(json.dumps({"save_dir": save_dir, "template": template, "rs_template": rs_template,
                                        "groups": groups, "osv_groups": osv_groups, "executors": names},
                                       ensure_ascii=False, indent=2), encoding="utf-8")
    return ovo_state()


def ovo_run(service: "ReportService", data: dict[str, Any]) -> dict[str, Any]:
    from automation_hub import ovo_report

    s = ovo_settings()
    day = datetime.strptime(str(data.get("date") or "").strip(), "%Y-%m-%d").date()
    if not s["save_dir"]:
        raise ValueError("Укажите в «Настройках» вкладки папку для отчётов ОВО")
    download = bool(data.get("download"))
    extracts = OVO_DL_DIR if download else Path(str(data.get("extracts") or "").strip() or Path.home() / "Downloads")
    if not download and not extracts.is_dir():
        raise ValueError(f"Папка с выписками не найдена: {extracts}")
    executor = " ".join(str(data.get("executor") or "").split())
    if not executor:
        raise ValueError("Впишите исполнителя")
    if executor not in s["executors"]:  # вписанный впервые — в общий список подсказок
        ovo_save_settings({**s, "executors": s["executors"] + [executor]})
    log: list[str] = []
    if download:
        ovo_download(service, day, extracts)
    try:
        res = ovo_report.build_report(day, extracts, Path(s["save_dir"]), Path(s["template"] or OVO_TEMPLATE),
                                      log=log.append, overwrite=bool(data.get("overwrite")),
                                      executor=executor)
    except ovo_report.SheetExists as exc:
        return {"exists": True, "message": str(exc), "log": log}
    if download and res.checks and not res.ok and res.data is not None:
        prev_day = ovo_report.cell_date(res.prev_name)  # не сошлось — скачать и прошлый день, чтобы найти движение
        if prev_day and prev_day < day:
            try:
                if ovo_report.find_robstark(extracts, prev_day) is None:
                    ovo_download(service, prev_day, extracts)
                res.causes = ovo_report.find_causes(res.book, res.sheet, res.prev_name, res.data, extracts, day, res.checks)
            except Exception as exc:  # noqa: BLE001 — отчёт уже собран; без прошлого дня просто меньше подсказок
                log(f"ВНИМАНИЕ: не скачались выписки за {prev_day:%d.%m.%Y}: {exc}")
    printed, print_error = False, ""
    if res.ok and data.get("print", True):  # сверка сошлась — сразу на принтер (заказчик 08.11.2026)
        try:
            ovo_print(str(res.book), res.sheet, str(data.get("printer") or ""))
            printed = True
        except Exception as exc:  # noqa: BLE001 — отчёт собран, о печати просто сообщаем
            print_error = str(exc)
    bad = sum(1 for c in res.checks if not c["ok"])
    print(f"[ОВО] {day:%d.%m.%Y}: {res.book.name}, расхождений сверки {bad}, печать {'да' if printed else 'нет'}", flush=True)
    return {"book": str(res.book), "sheet": res.sheet, "new_month": res.new_month, "ok": res.ok, "checks": res.checks,
            "causes": res.causes, "printed": printed, "print_error": print_error, "log": log,
            "files": {k: v.name for k, v in res.files.items()}}


def _ovo_book(path_text: str) -> Path:
    path = Path(path_text)
    if not (path.name.startswith("ОВО_") and path.suffix.lower() == ".xlsx" and path.is_file()):
        raise ValueError("Книга ОВО не найдена — соберите отчёт ещё раз")
    return path


def ovo_open(path_text: str) -> dict[str, Any]:
    os.startfile(_ovo_book(path_text))  # noqa: S606
    return {"ok": True}


def ovo_print(path_text: str, sheet: str, printer: str = "") -> dict[str, Any]:
    """Лист дня — на выбранный принтер (пусто — по умолчанию) самим Excel без окна (как печать «Пассива»): поля и масштаб
    из листа. Выбор принтера — 11.11.2026: у физиков печать «шла», но на принтер по умолчанию, не на их."""
    from automation_hub.passive_run import print_sheet

    book = _ovo_book(path_text)
    with tempfile.TemporaryDirectory() as tmp:
        print_sheet(book, sheet, printer, Path(tmp))
    return {"ok": True}


# ---------- вкладка «Прогноз»: остатки срочных депозитов по месяцу окончания (перенос «формула прогноз.xlsm») ----------
FC_SETTINGS = APP_DIR / "forecast-settings.json"  # общая папка для прогнозов (выкладка не трогает)
FC_TEMPLATE = SCRIPT_DIR / "prognoz-templates" / "прогноз.xlsx"  # образец, сохранённый Excel-ом (АБС не берёт пересохранённый)
FC_DEFAULT_DIR = APP_DIR / "ready-reports" / "Прогноз"


# Архив отдела: <корень>\ПРОГНОЗ ГГГГ\ММ месяц\ДД.ММ.ГГГГ.xlsx (сырой шаблон) и «ДД.ММ.ГГГГ прогноз.xlsx» (готовый от АБС).
FC_ARCHIVE_ROOT = r"R:\Банк\Управление депозитных операций\Отдел вкладных операций"
FC_ALL_DIR = r"R:\ALL\Прогноз"  # копия для кредитчиков (заказчик 10.11.2026)
FC_MONTHS = ["январь", "февраль", "март", "апрель", "май", "июнь", "июль", "август", "сентябрь", "октябрь", "ноябрь", "декабрь"]


def fc_state() -> dict[str, Any]:
    try:
        saved = json.loads(FC_SETTINGS.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        saved = {}
    return {"save_dir": str(saved.get("save_dir") or ""), "default_dir": FC_ARCHIVE_ROOT,
            "all_dir": str(saved.get("all_dir") or ""), "default_all_dir": FC_ALL_DIR}


def fc_save_settings(data: dict[str, Any]) -> dict[str, Any]:
    keep = {"save_dir": str(data.get("save_dir") or "").strip(), "all_dir": str(data.get("all_dir") or "").strip()}
    for folder in keep.values():
        if folder:
            probe = Path(folder) / ".forecast-write-test"
            try:
                probe.write_text("1", encoding="utf-8")
                probe.unlink()
            except OSError as exc:
                raise ValueError(f"В папку {folder} нельзя записать: {exc}") from exc
    FC_SETTINGS.write_text(json.dumps(keep, ensure_ascii=False, indent=2), encoding="utf-8")
    return fc_state()


def fc_put(src: Path, dst: Path) -> None:
    """Копия через временный файл + os.replace: читающий не увидит недописанный файл."""
    dst.parent.mkdir(parents=True, exist_ok=True)
    tmp = dst.with_name(".~" + dst.name)
    shutil.copyfile(src, tmp)
    try:
        os.replace(tmp, dst)
    except PermissionError:
        tmp.unlink(missing_ok=True)
        raise ValueError(f"Файл {dst.name} открыт в Excel — закройте его и повторите") from None


def fc_run(service: "ReportService", data: dict[str, Any]) -> dict[str, Any]:
    """Шаблон за дату → (если abs) отчёт АБС по шаблону → файл в папке → открыть в Excel; сверка итога с общим остатком."""
    from automation_hub import forecast

    day = datetime.strptime(str(data.get("date") or "").strip(), "%Y-%m-%d").date()
    d = day.strftime("%d.%m.%Y")
    state = fc_state()
    local = FC_DEFAULT_DIR
    saved: list[str] = []
    errors: list[str] = []
    with tempfile.TemporaryDirectory() as tmp:
        template = forecast.make_template(FC_TEMPLATE, day, Path(tmp) / "work" / f"{d}.xlsx")
        if not data.get("abs"):
            target = local / f"Шаблон прогноза {d}.xlsx"
            local.mkdir(parents=True, exist_ok=True)
            fc_put(template, target)
            print(f"[Прогноз] {d}: {target.name}", flush=True)
            return {"file": str(target), "checks": [], "bad": [], "saved": [str(target)], "errors": []}
        made = service.with_relogin(lambda: service.require_client().generate_template_report(
            template, d, Path(tmp) / "abs")).path
        ready = Path(tmp) / "work" / f"{d} прогноз{made.suffix or '.xlsx'}"
        shutil.copyfile(made, ready)
        checks, bad = forecast.check_result(ready)
        # сырой (шаблон) и готовый (отчёт АБС): архив по месяцам, затем копия кредитчикам в ALL
        month = Path(state["save_dir"] or state["default_dir"]) / f"ПРОГНОЗ {day.year}" / f"{day.month:02d} {FC_MONTHS[day.month - 1]}"
        places = [("архив", month), ("ALL", Path(state["all_dir"] or state["default_all_dir"]))]
        opened = None
        for label, folder in places:
            if label == "архив" and not folder.parent.parent.is_dir():
                errors.append(f"архив: нет папки {folder.parent.parent}")
                continue
            try:
                for src, name in ((template, f"{d}.xlsx"), (ready, f"{d} прогноз{ready.suffix}")):
                    fc_put(src, folder / name)
                    saved.append(str(folder / name))
                opened = opened or folder / f"{d} прогноз{ready.suffix}"
            except (OSError, ValueError) as exc:
                errors.append(f"{label}: {exc}")
        if not opened:  # ни одна общая папка не доступна — не теряем файл
            local.mkdir(parents=True, exist_ok=True)
            opened = local / f"Прогноз депозитов {d}{ready.suffix}"
            fc_put(ready, opened)
            saved.append(str(opened))
    os.startfile(opened)  # noqa: S606 — как в «ОВО»: готовое сразу открывается в Excel
    print(f"[Прогноз] {d}: {opened.name}; сохранено {len(saved)}; ошибки: {'; '.join(errors) or 'нет'}", flush=True)
    return {"file": str(opened), "checks": [{"cur": c.cur, "months": c.by_months, "total": c.total, "diff": c.diff,
                                             "ok": abs(c.diff) < 0.01} for c in checks], "bad": bad,
            "saved": saved, "errors": errors}


def fc_open(path_text: str) -> dict[str, Any]:
    path = Path(path_text)
    if not (re.match(r"(Прогноз депозитов |Шаблон прогноза |\d\d\.\d\d\.\d{4}( прогноз)?\.)", path.name)
            and path.suffix.lower() in (".xlsx", ".xls") and path.is_file()):
        raise ValueError("Файл прогноза не найден — сформируйте ещё раз")
    os.startfile(path)  # noqa: S606
    return {"ok": True}


# ---------- отделы: какие вкладки показывать (заказчик 10.11.2026) ----------
DEPT_FILE = APP_DIR / "dept-settings.json"  # общий для всех ПК (выкладка не трогает); какой отдел у ПК — в браузере этого ПК
DEPT_TABS = [("main", "Главное"), ("passive", "Пассив"), ("statements", "Выписки"), ("topup", "Пополнение филиалов"),
             ("nbkr", "Нацбанк"), ("accstmt", "Выписка в ALL"), ("tcheck", "Сверка казначейства"), ("payments", "Проплаты"),
             ("gross", "Гросс/исходящие"), ("komis", "Комиссии"), ("daydocs", "Документы дня"), ("gsfr", "Запросы ГСФР"),
             ("pssi", "Запросы ПССИ"), ("inn", "Поиск по ИНН"), ("ovo", "ОВО"), ("fc", "Прогноз")]
DEPT_ALL = "Все вкладки"
# папки, которые у отдела свои (заказчик 10.11.2026: «не вписывать намертво — менять самим»); пусто — как было
DEPT_FOLDERS = [("gsfr_inbox", "ГСФР: откуда брать новые запросы", gsfr, "INBOX"),
                ("gsfr_root", "ГСФР: архив запросов и ответов", gsfr, "GSFR_ROOT"),
                ("pssi_inbox", "ПССИ: откуда брать новые партии", pssi, "INBOX"),
                ("pssi_root", "ПССИ: архив партий и ответов", pssi, "PSSI_ROOT"),
                ("payments", "Проплаты: папка книг ({year} — год)", sys.modules[__name__], "PAYMENTS_BOOKS_DIR")]
DEPT_DEFAULTS = {k: getattr(mod, attr) for k, _, mod, attr in DEPT_FOLDERS}


def dept_read() -> dict[str, Any]:
    try:
        saved = json.loads(DEPT_FILE.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        saved = {}
    return saved if isinstance(saved, dict) else {}


def dept_state() -> dict[str, Any]:
    ids = [i for i, _ in DEPT_TABS]
    saved = dept_read()
    deps = {str(n): [i for i in v if i in ids] for n, v in (saved.get("departments") or {}).items()
            if isinstance(v, list) and n != DEPT_ALL}
    return {"tabs": [{"id": i, "title": t} for i, t in DEPT_TABS], "all": DEPT_ALL,
            "departments": {DEPT_ALL: ids, **deps},
            "folders": [{"key": k, "title": t, "default": str(DEPT_DEFAULTS[k])} for k, t, _, _ in DEPT_FOLDERS],
            "paths": saved.get("folders") or {}}


def dept_save(data: dict[str, Any]) -> dict[str, Any]:
    ids = {i for i, _ in DEPT_TABS}
    deps = {}
    for name, v in (data.get("departments") or {}).items():
        name = str(name).strip()
        if name and name != DEPT_ALL and isinstance(v, list):
            deps[name] = [i for i in v if i in ids]
    keys = {k for k, *_ in DEPT_FOLDERS}
    paths = {}
    for name, v in (data.get("paths") or {}).items():
        if (name in deps or name == DEPT_ALL) and isinstance(v, dict):
            v = {k: str(p).strip() for k, p in v.items() if k in keys and str(p).strip()}
            for k, p in v.items():
                if not Path(p.replace("{year}", str(date.today().year))).is_dir():
                    raise ValueError(f"Папка не найдена: {p}")
            if v:
                paths[name] = v
    DEPT_FILE.write_text(json.dumps({"departments": deps, "folders": paths}, ensure_ascii=False, indent=2), encoding="utf-8")
    return dept_state()


def dept_use(name: str) -> None:
    """Папки отдела этого ПК — перед каждым запросом страницы (приложение у каждого ПК своё, отдел один)."""
    mine = (dept_read().get("folders") or {}).get(name) or {}
    for k, _, mod, attr in DEPT_FOLDERS:
        p = str(mine.get(k) or "").strip() if isinstance(mine, dict) else ""
        default = DEPT_DEFAULTS[k]
        setattr(mod, attr, (Path(p) if isinstance(default, Path) else p) if p else default)

def nbf_outlook(to: str, subject: str, body: str, files: list[Path]) -> None:
    """Письмо в Outlook этого ПК с вложениями — только открыть; «Отправить» нажимает человек."""
    with tempfile.TemporaryDirectory() as tmp:
        spec = Path(tmp) / "mail.json"
        spec.write_text(json.dumps({"to": to, "subject": subject, "body": body, "files": [str(f) for f in files]},
                                   ensure_ascii=False), encoding="utf-8")
        script = SCRIPT_DIR / "src" / "automation_hub" / "outlook_mail.ps1"
        result = subprocess.run(["powershell.exe", "-NoProfile", "-ExecutionPolicy", "Bypass", "-STA", "-File", str(script),
                                 "-Spec", str(spec)], capture_output=True, timeout=120,
                                creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
        out = result.stdout.decode("utf-8", errors="replace").strip()
        if "NO_OUTLOOK" in out:
            raise ValueError("На этом компьютере нет Outlook — письмо не создано, файлы сохранены в папке")
        if not out.startswith("OK"):
            raise ValueError("Outlook не создал письмо: " + (result.stderr.decode("cp866", errors="replace").strip()[-300:] or out))


def nbf_run(service: "ReportService", text: str, to: str, login: str, password: str,
            parts: list[str] | None = None, wait: Any = None) -> dict[str, Any]:
    """Формы 1, 2, пробный баланс и 10 сводных выписок за день → письмо в Outlook (только чтение АБС).

    Вход — личный (у общего входа нет карточек депозитов филиалов); логин и пароль нигде не сохраняются.
    parts — что формировать (галочки: form1, form2, trial, номера групп); None — всё.
    wait — сколько секунд ждать каждую выписку групп (30–900; None — как в прошлый раз).
    """
    from automation_hub import nbkr_forms as nf
    from automation_hub.tolubay import ROOT

    want = set(["form1", "form2", "trial", *nf.GROUPS] if parts is None else parts)
    if not want:
        raise ValueError("Отметьте галочкой хотя бы один отчёт")
    if wait is None or str(wait).strip() == "":
        wait = nbf_wait()
    else:
        try:
            wait = int(str(wait).strip())
        except ValueError:
            raise ValueError("Ожидание выписки — число секунд (от 30 до 900)") from None
        if not 30 <= wait <= 900:
            raise ValueError("Ожидание выписки — от 30 до 900 секунд")
    day = datetime.strptime(text.strip(), "%d.%m.%Y").date()
    to = to.strip()
    if not re.fullmatch(r"[^@\s;,]+@[^@\s;,]+\.[^@\s;,]+([;,]\s*[^@\s;,]+@[^@\s;,]+\.[^@\s;,]+)*", to):
        raise ValueError("Укажите адрес почты «Кому» (несколько — через точку с запятой)")
    treasury, loans = nf.find_sources(nbf_all_dir(), day)
    missing = [what for what, path in (("казначейства «Форма №1 за ДД.ММ»", treasury),
                                       ("кредитного отдела «Форма №1 ---ДД.ММ.ГГ»", loans)) if path is None]
    if missing and "form1" in want:
        raise ValueError(f"В {nbf_all_dir()} нет файла " + " и ".join(missing) + f" за {day:%d.%m.%Y} — ничего не сделано")
    if not NBF_LOCK.acquire(blocking=False):
        raise ValueError("Формы уже формируются — дождитесь окончания")
    started = time.monotonic()
    notes: list[str] = []
    try:
        if not login.strip() or not password:
            raise ValueError("Введите свой логин и пароль АБС")
        try:
            client = service._personal_client(login, password)  # noqa: SLF001 — тот же вход, что у «Провести»
        except ValueError as exc:
            raise ValueError(str(exc).replace("ничего не проведено", "формы не сформированы")) from exc
        tmp_holder = tempfile.TemporaryDirectory()
        tmp = Path(tmp_holder.name)
        d = day.strftime("%d.%m.%Y")
        files: list[Path] = []

        def report(path: str, fields: dict[str, Any], name: str, *, quick: bool = False) -> Path:
            # 03.11.2026: выписка 20201 за 02.11 (6570 строк, обычно ~2000) — АБС 4+ мин, утром рвёт/502.
            # quick (выписки): одна попытка, ждём wait с (поле, по умолчанию 90) — не успела, письмо без неё
            if quick:
                got = client.execute_report(f"{ROOT}/{path}/Execute", fields, tmp, fallback_name=name, timeout=wait, once=True)
            else:
                for attempt in range(3):
                    try:
                        got = client.execute_report(f"{ROOT}/{path}/Execute", fields, tmp, fallback_name=name)
                        break
                    except ProtocolError:
                        if attempt == 2:
                            raise
                        print(f"[Формы НБ] {name}: АБС оборвала ответ, повтор через 30 с", flush=True)
                        time.sleep(30)
            target = tmp / name
            got.path.replace(target)
            return target

        accepted: list[Any] = []
        closed: list[Any] = []
        info: dict[str, Any] = {"loans": 0}
        days = 0
        trial = None
        if want & {"form1", "trial"}:  # пробный баланс нужен и форме 1 (итого активы, остатки пн)
            trial = report("GeneralBook/TrialBalanceReport", {"Branch.All": "True", "Branch.Value": "5", "Period.StartDate": d,
                                                              "Period.EndDate": d, "IncludeFinalTurnovers.Value": "false",
                                                              "Value": "XLS"}, nf.trial_name(day))
        if "form1" in want:
            accepted, closed, info = nbf_form1(client, nf, trial, treasury, loans, day, d, tmp, notes, files)
        if "form2" in want:
            days = nbf_form2(client, nf, day, tmp, notes, files)
        if trial and "trial" in want:
            files.append(trial)
        for group in [g for g in nf.GROUPS if g in want]:
            try:
                files.append(report("BalanceGroupsStatementReport", {
                    "Branch.All": "True", "Branch.Value": "5", "Office.All": "True", "Office.Value": "19",
                    "BalanceGroups.Value": group, "Currency.All": "True", "Currency.Value": "417",
                    "Period.StartDate": d, "Period.EndDate": d, "DisplaySummaryBalancesEachDay.Value": "false",
                    "DisplaySummaryTurnoversEachDay.Value": "false", "ExcludeAccountsWithoutTurnovers.Value": "true",
                    "ExcludeRevaluationTransactions.Value": "true", "Value": "XLS"}, nf.statement_name(group), quick=True))
            except (ProtocolError, JobFailedError) as exc:
                print(f"[Формы НБ] выписка {group} не сформирована: {str(exc)[:100]}", flush=True)
                notes.append(f"Выписка {group} не сформировалась за {wait} с (АБС не успела) — сформируйте её в АБС сами "
                             f"и приложите к письму")
        if not files:
            raise ValueError("Ни один отчёт не сформировался — письмо не создано")
        body = (f"Добрый день.\n\nЗа {d} во вложении:\n" + "\n".join(f"{i}. {f.name}" for i, f in enumerate(files, 1)))
        try:
            nbf_outlook(to, nf.mail_subject(day), body, files)
        finally:
            tmp_holder.cleanup()
        if nbf_settings().get("to") != to or nbf_settings().get("wait", 90) != wait:
            nbf_save_to(to, wait)
        print(f"[Формы НБ] {d}: {len(files)} файлов за {time.monotonic() - started:.0f} с", flush=True)
        return {"day": d, "files": [f.name for f in files], "notes": notes, "accepted": len(accepted),
                "closed": len(closed), "loans": info["loans"], "form2_days": days, "seconds": round(time.monotonic() - started)}
    except BaseException:
        if "tmp_holder" in locals():
            tmp_holder.cleanup()
        raise
    finally:
        NBF_LOCK.release()


def nbf_form1(client: Any, nf: Any, trial: Path, treasury: Path, loans: Path, day: date, d: str, tmp: Path,
              notes: list[str], files: list[Path]) -> tuple[list[Any], list[Any], dict[str, Any]]:
    tb = nf.read_trial_balance(trial)
    # форма 1: шаблон — в АБС байт в байт (пересохранённый АБС не принимает), под своим именем на каждый запуск:
    # АБС узнаёт задание по имени файла и дате — иначе можно получить результат прошлого запуска
    template = NBF_TEMPLATES / nf.FORM1_TEMPLATE
    sent = tmp / "work" / f"Форма №1 {datetime.now():%H%M%S%f}.xlsx"
    sent.parent.mkdir()
    shutil.copyfile(template, sent)
    made = client.generate_template_report(sent, day, tmp / "abs")
    form1 = tmp / nf.form1_name(day)
    made.path.replace(form1)
    opening = nf.opening_groups(template) if day.weekday() == 0 else None
    if opening:
        notes.append("понедельник: остатки на начало дня — по пробному балансу")
    views: dict[tuple[Any, Any], dict[str, Any]] = {}

    def som(t: dict[str, Any], account: str) -> float:
        key = (t.get("Position"), t.get("Positionn") or 0)
        if key not in views:
            views[key] = client.transaction_view(*key)
        return nf.som_from_view(views[key], account)

    accepted, closed = nf.deposit_moves(client.day_transactions(d), som)
    cards: dict[str, list[Any]] = {}
    for items, is_closed in ((accepted, False), (closed, True)):
        for dep in items:
            owner = client.account_owner(dep.account)
            dep.name = owner[1] if owner else dep.account
            card = None
            if owner:
                if owner[0] not in cards:
                    cards[owner[0]] = client.get_accounts(owner[0], include_closed=True)
                card = next((a.data for a in cards[owner[0]] if a.account_no == dep.account), None)
            nf.fill_card(dep, card, day, is_closed)
            if dep.note == "карточка депозита не найдена":
                notes.append(f"{dep.name} ({dep.account}): карточка депозита не видна этому входу — ставку и срок впишите сами")
                dep.note = ""
    info = nf.fill_form1(form1, treasury, loans, tb, opening, accepted, closed)
    files.append(form1)
    return accepted, closed, info


def nbf_form2(client: Any, nf: Any, day: date, tmp: Path, notes: list[str], files: list[Path]) -> int:
    # форма 2: К3 за каждый день с понедельника по день отчёта (ничего не храним); праздник — АБС ничего не даёт
    new_days = [nf.read_k3(client.k3_report(day, tmp / "k3"), day)]
    skipped = []
    for back in range(day.weekday()):
        other = day - timedelta(days=day.weekday() - back)
        try:
            k3 = nf.read_k3(client.k3_report(other, tmp / "k3"), other)
        except (ValueError, IndexError, JobFailedError):
            k3 = None
        if k3 and (k3.vla or k3.kob):
            new_days.append(k3)
        else:
            skipped.append(f"{other:%d.%m}")
    if skipped:
        notes.append("Форма 2: за " + ", ".join(skipped) + " АБС ничего не дала — эти дни оставлены пустыми")
    form2 = tmp / nf.form2_name(day)
    days = nf.build_form2(NBF_TEMPLATES / nf.FORM2_SAMPLE, new_days, form2)
    files.append(form2)
    return days


def load_env(path: Path) -> None:
    """Читает .env рядом с приложением (строки КЛЮЧ=значение). Уже заданные переменные не трогает."""
    if not path.is_file():
        return
    for line in path.read_text(encoding="utf-8-sig").splitlines():
        line = line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, value = line.split("=", 1)
        value = value.strip()
        if len(value) >= 2 and value[0] == value[-1] and value[0] in "\"'":
            value = value[1:-1]
        os.environ.setdefault(key.strip(), value)


class NeedLogin(RuntimeError):
    """Нужно (заново) войти в АБС: страница покажет окно входа."""


class NeedOldLogin(RuntimeError):
    """«Запросы ГСФР»: нужен логин/пароль старой АБС (ОДБ) — страница покажет своё окно входа."""


def save_env(path: Path, updates: dict[str, str]) -> None:
    """Обновляет КЛЮЧ=значение в .env, остальные строки оставляет как есть."""
    lines = path.read_text(encoding="utf-8-sig").splitlines() if path.is_file() else []
    left = dict(updates)
    for index, line in enumerate(lines):
        key = line.split("=", 1)[0].strip()
        if "=" in line and key in left:
            lines[index] = f"{key}={left.pop(key)}"
    lines += [f"{key}={value}" for key, value in left.items()]
    temp = path.with_suffix(".tmp")
    temp.write_text("\n".join(lines) + "\n", encoding="utf-8")
    temp.replace(path)


@dataclass(frozen=True)
class ReportTask:
    kind: str
    title: str
    values: dict[str, Any]


def today_text() -> str:
    return date.today().strftime("%d.%m.%Y")


def pick_path(kind: str, initial: str = "", filter: str = "Excel|*.xlsx;*.xls|Все файлы|*.*") -> str:
    """Окно Windows «Выбрать папку/файл» на этом ПК (через PowerShell). Пустая строка — пользователь отменил."""
    import base64
    import subprocess

    start = initial.replace("'", "''")
    if kind == "file":
        body = (
            f"$d=New-Object System.Windows.Forms.OpenFileDialog;$d.Filter='{filter}';"
            f"$p='{start}';if(Test-Path -LiteralPath $p -PathType Leaf){{$d.InitialDirectory=Split-Path -LiteralPath $p;$d.FileName=Split-Path -Leaf $p}}"
            "elseif(Test-Path -LiteralPath $p){$d.InitialDirectory=$p};$ok=$d.ShowDialog($o);$r=$d.FileName"
        )
    else:
        # окно Проводника (с адресной строкой) в режиме выбора папки: имя файла не проверяется, берём папку
        body = (
            "$d=New-Object System.Windows.Forms.OpenFileDialog;$d.Title='Выберите папку и нажмите «Открыть»';"
            "$d.CheckFileExists=$false;$d.ValidateNames=$false;$d.FileName='Выбор папки';"
            f"$p='{start}';if(Test-Path -LiteralPath $p){{$d.InitialDirectory=$p}};$ok=$d.ShowDialog($o);"
            "$r=Split-Path -Parent $d.FileName"
        )
    # Окно запускает фоновый процесс, поэтому Windows не пускает его поверх браузера. Делаем невидимое окно-владельца
    # «поверх всех», короткое нажатие Alt снимает запрет на смену активного окна, и диалог открывается впереди.
    script = (
        "[Console]::OutputEncoding=[Text.Encoding]::UTF8;Add-Type -AssemblyName System.Windows.Forms;"
        "Add-Type -Namespace W -Name U -MemberDefinition '[DllImport(\"user32.dll\")] public static extern bool SetForegroundWindow(IntPtr h);"
        "[DllImport(\"user32.dll\")] public static extern void keybd_event(byte k,byte s,uint f,UIntPtr e);';"
        # владелец — в левом верхнем углу будущего окна, чтобы диалог встал примерно по центру экрана
        "$a=[System.Windows.Forms.Screen]::PrimaryScreen.WorkingArea;"
        "$o=New-Object System.Windows.Forms.Form -Property @{TopMost=$true;ShowInTaskbar=$false;FormBorderStyle='None';"
        "StartPosition='Manual';Width=1;Height=1;Opacity=0;"
        "Location=New-Object System.Drawing.Point([Math]::Max(0,$a.Left+[int](($a.Width-900)*0.5)),[Math]::Max(0,$a.Top+[int](($a.Height-600)*0.5)))};$o.Show();"
        "[W.U]::keybd_event(0x12,0,0,[UIntPtr]::Zero);[W.U]::keybd_event(0x12,0,2,[UIntPtr]::Zero);"
        "[void][W.U]::SetForegroundWindow($o.Handle);$o.Activate();"
        + body + ";$o.Close();if($ok -eq 'OK'){[Console]::Out.Write($r)}"
    )
    encoded = base64.b64encode(script.encode("utf-16-le")).decode("ascii")
    result = subprocess.run(
        ["powershell.exe", "-NoProfile", "-STA", "-EncodedCommand", encoded],
        capture_output=True, timeout=600, creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
    )
    return result.stdout.decode("utf-8", errors="replace").strip()


def memorial_order_dates(start_date: str, end_date: str) -> list[str]:
    """Return each inclusive report date, in chronological order."""
    try:
        start = datetime.strptime(start_date.strip(), "%d.%m.%Y").date()
        end = datetime.strptime(end_date.strip(), "%d.%m.%Y").date()
    except ValueError as exc:
        raise ValueError("Укажите даты в формате ДД.ММ.ГГГГ") from exc
    if end < start:
        raise ValueError("Дата «по» не может быть раньше даты «с»")
    if (end - start).days > 30:
        raise ValueError("За один запуск можно подготовить не более 31 дня")
    return [(start + timedelta(days=offset)).strftime("%d.%m.%Y") for offset in range((end - start).days + 1)]


def form_defaults(fields: list[dict[str, Any]]) -> dict[str, str]:
    """Produce editable defaults from the observed ABS form schema."""
    values: dict[str, str] = {}
    for field in fields:
        if field.get("disabled") or not (name := field.get("name")):
            continue
        field_type = field.get("type", "text")
        if field_type == "radio":
            if field.get("checked"):
                values[name] = str(field.get("value", ""))
        elif field_type == "checkbox":
            values[name] = str(field.get("value", "true")) if field.get("checked") else "false"
        elif field_type == "select-one":
            options = field.get("options") or []
            if options:
                values[name] = str(options[0].get("value", ""))
        elif field_type == "hidden":
            values.setdefault(name, str(field.get("value", "")))
        else:
            values[name] = today_text() if "Date" in name else str(field.get("value", ""))
    return values


def load_report_forms(path: Path) -> dict[str, dict[str, Any]]:
    spec = json.loads(path.read_text(encoding="utf-8"))
    reports = [*spec.get("main_reports", []), *spec.get("loans_reports", [])]
    result: dict[str, dict[str, Any]] = {}
    for report in reports:
        forms = report.get("forms") or []
        if forms and forms[0].get("action"):
            result[str(report.get("label") or report.get("heading"))] = report
    if not result:
        raise ValueError("В спецификации не найдены формы отчётов")
    return result


def memorial_order_fields(
    report: dict[str, Any],
    *,
    branch_id: str,
    office_id: str,
    user_id: str,
    report_date: str,
) -> dict[str, str]:
    """Build the read-only fields for one selected employee's memorial order."""
    if not all(value.strip() for value in (branch_id, office_id, user_id, report_date)):
        raise ValueError("Для мемориального ордера заполните филиал, отделение, сотрудника и дату")
    fields = form_defaults(report["forms"][0]["fields"])
    fields.update(
        {
            "Branch.All": "False",
            "Branch.Value": branch_id.strip(),
            "Office.All": "False",
            "Office.Value": office_id.strip(),
            "User.All": "False",
            "User.Value": user_id.strip(),
            "Currency.All": "True",
            "OfficeUsersOperations.Value": "False",
            "IncludeFinalTurnovers.Value": "false",
            "ReportDate.Date": report_date.strip(),
            "Value": "XLS",
        }
    )
    return fields


def report_select_options(report: dict[str, Any], field_name: str) -> list[dict[str, str]]:
    """Return non-sensitive name/code pairs captured for an ABS select field."""
    fields = report["forms"][0]["fields"]
    for field in fields:
        if field.get("name") == field_name and field.get("type") == "select-one":
            return [
                {"value": str(option["value"]), "label": str(option["text"])}
                for option in field.get("options") or []
            ]
    return []


def pssi_first_file(p: dict[str, Any]) -> str:
    """Письмо, где лицо встретилось впервые (как pqFirst на странице)."""
    k = pssi_first(p)
    return k[3] if k else ""


def pssi_first(p: dict[str, Any]) -> tuple | None:
    src = [s for s in p.get("sources") or [] if isinstance(s, dict)]
    if not src:
        return None
    s = min(src, key=lambda s: (int(re.sub(r"\D", "", str(s.get("letter") or "")) or 0), s.get("page") or 0, s.get("pos") or 0))
    return (str(s.get("letter") or ""), s.get("page") or 0, s.get("pos") or 0, str(s.get("file") or ""))


PSSI_FIELDS = ("name", "birth", "inn", "use")


def pssi_migrate(base: list[dict[str, Any]], local: list[dict[str, Any]]) -> dict[str, Any]:
    """Правки этого ПК, сделанные до общего списка (файл в %LOCALAPPDATA%), — как правки поверх общего списка: строку
    узнаём по месту, где лицо встретилось впервые (+ ФИО, если на одном месте двое)."""
    by: dict[Any, list[dict[str, Any]]] = {}
    for r in base:
        by.setdefault(pssi_first(r), []).append(r)
    edits, add, used, clock, prev = {}, [], set(), 0, ""
    for r in local:
        cand = [b for b in by.get(pssi_first(r), []) if b["id"] not in used] if pssi_first(r) else []
        b = next((b for b in cand if b.get("name") == r.get("name")), cand[0] if cand else None)
        if b is None:
            clock += 1
            rid = f"{COMPUTER}:{clock}"
            add.append({"id": rid, "after": prev, "c": clock, "row": {k: v for k, v in r.items() if k != "id"}})
            prev = rid
            continue
        used.add(b["id"])
        for f in PSSI_FIELDS:
            if (r.get(f) if r.get(f) is not None else "") != (b.get(f) if b.get(f) is not None else ""):
                clock += 1
                edits.setdefault(b["id"], {})[f] = [r.get(f), clock]
        prev = b["id"]
    clock += 1
    dele = {b["id"]: clock for b in base if b["id"] not in used}
    return {"pc": COMPUTER, "seq": 0, "clock": clock, "at": "", "edits": edits, "del": dele, "add": add, "seen": {}}


class ReportService:
    def __init__(self, *, insecure: bool) -> None:
        self.insecure = insecure
        self.forms = load_report_forms(SCRIPT_DIR / "specs" / "tolubay-report-forms.json")
        self.client: TolubayClient | None = None
        self.tasks: list[ReportTask] = []
        self.additional: list[AdditionalReportItem] = []
        self.memorial_users: list[MemorialOrderUser] = []
        self.memorial_branch_id: str | None = None
        self.lock = threading.RLock()
        self.login_error = ""
        self.statements_preview = b""  # последний собранный PDF «Выписок» для просмотра (только в памяти)
        self.topup_lock = threading.Lock()  # «Провести» — только один запуск за раз (двойное нажатие)
        self.komis_lock = threading.Lock()  # то же для «Комиссий»

    def connect(self, login: str, password: str, *, remember: bool = False) -> None:
        if not login.strip() or not password:
            raise ValueError("Введите логин и пароль")
        client = self.new_client()
        try:
            client.login(login.strip(), password)
        except AuthenticationError as exc:
            self.login_error = "Неверный логин или пароль (возможно, пароль в АБС поменялся). Введите новые данные."
            raise NeedLogin(self.login_error) from exc
        except (ProtocolError, OSError) as exc:
            self.login_error = "АБС сейчас недоступна. Проверьте сеть и попробуйте войти ещё раз."
            raise NeedLogin(self.login_error) from exc
        with self.lock:
            self.client = client
            self.memorial_users = []
            self.memorial_branch_id = None
            self.login_error = ""
        if remember:  # дальше вход автоматический, пока пароль подходит
            save_env(APP_DIR / ".env", {"ABS_LOGIN": login.strip(), "ABS_PASSWORD": password})
            os.environ["ABS_LOGIN"], os.environ["ABS_PASSWORD"] = login.strip(), password

    def new_client(self) -> TolubayClient:
        config = TolubayConfig(verify_tls=not self.insecure)
        abs_url = os.environ.get("ABS_URL", "").strip()
        if abs_url:
            config = TolubayConfig(base_url=abs_url.rstrip("/"), verify_tls=not self.insecure)
        return TolubayClient(config)

    def opday_check(self, base: str) -> dict[str, Any]:
        """«После перехода дня» на «Главном» (16.10.2026): опердень — НОВЫМ входом (сессия помнит опердень своего входа).
        Только чтение. Опердень не тот, что base, — этот вход становится общим: отчёты пойдут уже после перехода."""
        login, password = os.environ.get("ABS_LOGIN", ""), os.environ.get("ABS_PASSWORD", "")
        if not login.strip() or not password:
            raise NeedLogin("Войдите в АБС")
        client = self.new_client()
        client.login(login.strip(), password)
        day = datetime.fromisoformat(client.transaction_form()["date"][:19]).strftime("%d.%m.%Y")
        if base and day != base:
            with self.lock:
                self.client = client
        return {"day": day, "today": date.today().strftime("%d.%m.%Y")}

    def status(self) -> dict[str, Any]:
        with self.lock:
            connected = self.client is not None and getattr(self.client, "_authenticated", False)
        return {"connected": connected, "login": os.environ.get("ABS_LOGIN", ""), "message": self.login_error}

    def with_relogin(self, action: Any) -> Any:
        """Если сессия АБС истекла — тихо войти заново по сохранённому паролю и повторить один раз."""
        try:
            return action()
        except AuthenticationError:
            with self.lock:
                self.client = None
            self.auto_connect()
            return action()

    def auto_connect(self) -> None:
        """Входит в АБС по ABS_LOGIN/ABS_PASSWORD из .env. Если вход уже выполнен, ничего не делает."""
        with self.lock:
            if self.client is not None and getattr(self.client, "_authenticated", False):
                return
        login = os.environ.get("ABS_LOGIN", "")
        password = os.environ.get("ABS_PASSWORD", "")
        if not login.strip() or not password:
            self.login_error = ""
            print("Автовход выключен: логин и пароль ещё не сохранены (войдите на странице)")
            return
        try:
            self.connect(login, password)
            print("Вход в АБС выполнен автоматически")
        except NeedLogin as error:  # без значений логина/пароля в тексте
            print(f"Автовход не удался: {error}")

    def fresh_login(self) -> None:
        """Обновление страницы — новый вход в АБС: сессия помнит опердень входа, после смены дня он устаревает
        (раньше для этого перезапускали приложение; решение заказчика 15.10.2026). Не вышло — остаётся старый вход."""
        login, password = os.environ.get("ABS_LOGIN", ""), os.environ.get("ABS_PASSWORD", "")
        if not login.strip() or not password:
            return
        try:
            self.connect(login, password)
        except NeedLogin as error:
            print(f"Перевход при обновлении страницы не удался: {error}")

    def passive_settings(self) -> dict[str, Any]:
        settings = load_settings(PASSIVE_SETTINGS_FILE)
        resolved = {key: str(value) for key, value in resolve_paths(settings, APP_DIR).items()}
        return {"settings": settings, "resolved_paths": resolved}

    def save_passive_settings(self, settings: dict[str, Any]) -> dict[str, Any]:
        save_settings(PASSIVE_SETTINGS_FILE, settings)
        return self.passive_settings()

    def passive_users(self) -> list[dict[str, str]]:
        branch_id = str(load_settings(PASSIVE_SETTINGS_FILE)["rules"]["branch_id"])
        return self.load_memorial_users(branch_id)

    def _statements_data(self) -> dict[str, Any]:
        data: dict[str, Any] = {}
        if STATEMENTS_FILE.is_file():
            try:
                data = json.loads(STATEMENTS_FILE.read_text(encoding="utf-8-sig"))
            except ValueError as exc:
                raise ValueError(f"Файл {STATEMENTS_FILE.name} повреждён: {exc}") from exc
        groups = data.get("groups") or load_settings(PASSIVE_SETTINGS_FILE)["rules"]["client_groups"]
        return {"groups": [str(g) for g in groups], "transfer_groups": [str(g) for g in data.get("transfer_groups") or TRANSFER_GROUPS],
                "templates": data.get("templates") or {}}

    def _statements_write(self, data: dict[str, Any]) -> None:
        temp = STATEMENTS_FILE.with_suffix(".tmp")
        temp.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
        temp.replace(STATEMENTS_FILE)

    def statements_state(self) -> dict[str, Any]:
        return {**self._statements_data(), **printers()}

    def statements_clients(self, groups: list[str]) -> list[dict[str, Any]]:
        groups = [g.strip() for g in groups if g.strip()]
        if not groups:
            raise ValueError("Укажите балансовые группы")
        rules = load_settings(PASSIVE_SETTINGS_FILE)["rules"]
        clients = self.with_relogin(lambda: load_clients(self.require_client(), rules, groups, date.today()))
        data = self._statements_data()
        data["groups"] = groups
        self._statements_write(data)
        return clients

    def statements_template_save(self, name: str, clients: list[dict[str, Any]]) -> dict[str, Any]:
        name = name.strip()
        if not name:
            raise ValueError("Введите название шаблона")
        clean = [{"name": str(c.get("name", "")).strip(), "accounts": [str(a).strip() for a in c.get("accounts", []) if str(a).strip()],
                  "daily": bool(c.get("daily", True)), "monthly": bool(c.get("monthly")), "nopay": bool(c.get("nopay"))}
                 for c in clients if str(c.get("name", "")).strip() and (c.get("daily", True) or c.get("monthly"))]
        if not clean:
            raise ValueError("Отметьте хотя бы одного клиента")
        data = self._statements_data()
        data["templates"][name] = clean
        self._statements_write(data)
        return data

    def statements_template_delete(self, name: str) -> dict[str, Any]:
        data = self._statements_data()
        data["templates"].pop(name, None)
        self._statements_write(data)
        return data

    def statements_run(self, day_text: str, clients: list[dict[str, Any]], printer: str, preview: bool,
                       transfer_groups: list[str], month: str = "") -> dict[str, Any]:
        rules = load_settings(PASSIVE_SETTINGS_FILE)["rules"]
        data = self._statements_data()
        transfer_groups = [g.strip() for g in transfer_groups if g.strip()]
        if not transfer_groups:
            raise ValueError("Укажите балансовые группы счетов клиентов для переводов")
        if transfer_groups != data["transfer_groups"]:
            data["transfer_groups"] = transfer_groups
            self._statements_write(data)
        target = Path(tempfile.gettempdir()) / "tolubay-vypiski-preview.pdf" if preview else None
        result = self.with_relogin(lambda: run_statements(
            self.require_client(), rules=rules, groups=data["groups"], clients=clients,
            day_text=day_text.strip(), printer=printer, preview=target, transfer_groups=transfer_groups, month=month.strip(),
        ))
        if target is not None and result.get("pages"):
            self.statements_preview = target.read_bytes()
            target.unlink(missing_ok=True)
        return result

    def payments_list(self, day_text: str, kind: str = "clearing") -> dict[str, Any]:
        biks = payments.load_biks(PAYMENTS_BIK_FILE)
        found = self.with_relogin(lambda: payments.list_payments(self.require_client(), day_text.strip(), biks, kind))
        return {**found, "biks": biks}

    @staticmethod
    def payments_state() -> dict[str, Any]:
        """При открытии вкладки — перечень БИК и принтеры сразу, до «Показать платежи»."""
        return {"biks": payments.load_biks(PAYMENTS_BIK_FILE), **printers()}

    def payments_print(self, day_text: str, ids: list[Any], printer: str, preview: bool,
                       kind: str = "clearing") -> dict[str, Any]:
        target = Path(tempfile.gettempdir()) / "tolubay-vypiski-preview.pdf" if preview else None
        result = self.with_relogin(lambda: payments.print_payments(
            self.require_client(), day_text.strip(), [int(i) for i in ids], printer, target, kind))
        if target is not None:
            self.statements_preview = target.read_bytes()
            target.unlink(missing_ok=True)
        return result

    def daydocs_state(self, day_text: str = "") -> dict[str, Any]:
        """«Документы дня»: день (по умолчанию — последний закрытый рабочий), сотрудники ордера, принтеры."""
        day = datetime.strptime(day_text.strip(), "%d.%m.%Y").date() if day_text.strip() else nbf_report_day(self)
        try:
            saved = json.loads(DAY_DOCS_SETTINGS.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            saved = {}
        try:  # пока сотрудники не выбраны — исполнители РКО (юр. лица) из настроек Пассива
            rko = [u["name"] for u in load_settings(PASSIVE_SETTINGS_FILE).get("rko", [])]
        except Exception:  # noqa: BLE001
            rko = []
        return {"day": day.strftime("%d.%m.%Y"), "users": saved.get("users"), "default_names": rko, **printers()}

    def daydocs_run(self, day_text: str, parts: list[str], users: list[dict[str, Any]], printer: str,
                    preview: bool, last_text: str = "") -> dict[str, Any]:
        from automation_hub import day_docs

        if not preview:  # заказчик 21.10.2026: пока только просмотр — печать включим после его проверки
            raise ValueError("Печать пока отключена — только просмотр")
        day = datetime.strptime(day_text.strip(), "%d.%m.%Y").date()
        last = datetime.strptime(last_text.strip(), "%d.%m.%Y").date() if last_text.strip() else None
        if last is not None and last < day:
            raise ValueError("«По» раньше, чем «С»")
        if last is not None and (last - day).days > 31:
            raise ValueError("Период больше месяца — разбейте на части")
        opday = _acc_opday(self)
        if (last or day) > opday:
            raise ValueError(f"День {last or day:%d.%m.%Y} в АБС ещё не наступил (опердень {opday:%d.%m.%Y})")
        wanted = {p for p in parts if p in day_docs.PARTS}
        if not wanted:
            raise ValueError("Отметьте, что печатать")
        users = [{"id": str(u.get("id", "")).strip(), "name": str(u.get("name", "")).strip()} for u in users
                 if str(u.get("id", "")).strip().isdigit()]
        tmp = DAY_DOCS_SETTINGS.with_suffix(".tmp")
        tmp.write_text(json.dumps({"users": users}, ensure_ascii=False, indent=1), encoding="utf-8")
        os.replace(tmp, DAY_DOCS_SETTINGS)
        report = self.forms[MEMORIAL_ORDER_REPORT]
        target = Path(tempfile.gettempdir()) / "tolubay-docday-preview.pdf" if preview else None
        started = time.monotonic()
        common = dict(parts=wanted, users=users, printer=printer, preview=target, memorial_action=report["forms"][0]["action"],
                      memorial_fields=lambda user_id, d: memorial_order_fields(report, branch_id="5", office_id="19",
                                                                               user_id=user_id, report_date=d))
        if last is None or last == day:
            result = self.with_relogin(lambda: day_docs.run_day_docs(self.require_client(), day=day, **common))
        else:  # «с … по …»: пачка за каждый рабочий день по порядку
            days = [day + timedelta(days=i) for i in range((last - day).days + 1)]
            many = self.with_relogin(lambda: day_docs.run_days(self.require_client(), days=days, **common))
            rows: list[dict[str, str]] = []
            notes: list[str] = []
            for one in many["days"]:
                rows.append({"part": f"— {one['day']} —", "status": one.get("skipped") or "в пачке"})
                if not one.get("skipped"):
                    rows += one["parts"]
                notes += [f"{one['day']}: {n}" for n in one["notes"]]
            result = {"day": f"{day:%d.%m.%Y} – {last:%d.%m.%Y}", "parts": rows, "notes": notes, "pages": many["pages"]}
        if target is not None and result.get("pages"):
            self.statements_preview = target.read_bytes()
            target.unlink(missing_ok=True)
        result["seconds"] = round(time.monotonic() - started)
        print(f"[Документы дня] {result['day']}: листов {result.get('pages', 0)} за {result['seconds']} с; "
              + "; ".join(f"{p['part']} — {p['status']}" for p in result["parts"]), flush=True)
        return result

    def payments_book(self, day_text: str, ids: list[Any], overwrite: bool) -> dict[str, Any]:
        """Отчёт «Проплаты» в книгу месяца: отмеченные платёжки клиентов ГО + итоги филиалов."""
        day = datetime.strptime(day_text.strip(), "%d.%m.%Y").date()
        items = self.with_relogin(lambda: self.require_client().list_clearing_gross(day))
        data = payments_book.summary(items, {int(i) for i in ids})
        result = payments_book.write(PAYMENTS_BOOKS_DIR, day, data, APP_DIR / "payments-backup", overwrite)
        if not result.get("filled"):
            try:
                os.startfile(result["book"])  # noqa: S606 — открыть готовую книгу в Excel (на листе дня)
            except OSError as exc:
                result["open_error"] = str(exc)
        return {**result, "branches": data["branches"]}

    def run_passive_report(self, day_text: str, skip_vu: bool = False, overwrite: bool = False,
                           printer: str = "") -> dict[str, Any]:
        """Лист «Пассив» за день по сохранённым настройкам (по умолчанию пишет в тестовую папку passive-test)."""
        report = self.forms[MEMORIAL_ORDER_REPORT]
        settings = load_settings(PASSIVE_SETTINGS_FILE)
        rules = settings["rules"]
        return run_passive(
            client=self.require_client(),
            day_text=day_text.strip(),
            memorial_fields=lambda user_id, day: memorial_order_fields(
                report, branch_id=rules["branch_id"], office_id=rules["office_id"], user_id=user_id, report_date=day
            ),
            memorial_action=report["forms"][0]["action"],
            settings=settings,
            app_dir=APP_DIR,
            skip_vu=skip_vu,
            overwrite=overwrite,
            printer=printer,
        )

    def topup_saved(self) -> dict[str, list[list[str]]]:
        """Ранее выбранные кассиры по филиалам (последний — первым)."""
        try:
            data = json.loads(TOPUP_CASHIERS_FILE.read_text(encoding="utf-8"))
        except (OSError, json.JSONDecodeError):
            return {}
        return {str(k): [[str(x[0]), str(x[1])] for x in v if isinstance(x, list) and len(x) == 2]
                for k, v in data.items() if isinstance(v, list)} if isinstance(data, dict) else {}

    def topup_remember(self, branch: str, cashier_id: str, text: str) -> dict[str, list[list[str]]]:
        """Запомнить выбранного кассира (в начало списка филиала). Пишем через временный файл — без порчи при сбое."""
        branch, cashier_id, text = branch.strip(), cashier_id.strip(), text.strip()
        if not branch or not cashier_id.isdigit() or not text:
            raise ValueError("Не выбран кассир")
        with self.lock:
            data = self.topup_saved()
            data[branch] = [[cashier_id, text], *[x for x in data.get(branch, []) if x[0] != cashier_id]][:300]
            tmp = TOPUP_CASHIERS_FILE.with_suffix(".tmp")
            tmp.write_text(json.dumps(data, ensure_ascii=False, indent=1), encoding="utf-8")
            os.replace(tmp, TOPUP_CASHIERS_FILE)
            return data

    def _personal_client(self, login: str, password: str) -> TolubayClient:
        """Вход в ЛИЧНЫЙ аккаунт АБС для одного «Провести». Подключение и пароль нигде не сохраняются."""
        if not login.strip() or not password:
            raise ValueError("Введите свой логин и пароль АБС — проводки идут от вашего имени")
        config = TolubayConfig(verify_tls=not self.insecure)
        abs_url = os.environ.get("ABS_URL", "").strip()
        if abs_url:
            config = TolubayConfig(base_url=abs_url.rstrip("/"), verify_tls=not self.insecure)
        client = TolubayClient(config)
        try:
            client.login(login.strip(), password)
        except AuthenticationError as exc:
            raise ValueError("Неверный логин или пароль АБС — ничего не проведено") from exc
        except (ProtocolError, OSError) as exc:
            raise ValueError("АБС сейчас недоступна — ничего не проведено, попробуйте ещё раз") from exc
        return client

    def _customer_name(self, client: TolubayClient, customer_id: str) -> str:
        found = [c for c in client.search_customers({"SearchCustomerID": customer_id}) if c.customer_id == customer_id]
        if len(found) != 1:
            raise ValueError(f"Кассир с кодом {customer_id} в АБС не найден")
        return found[0].name

    def topup_cashiers(self, text: str) -> list[dict[str, str]]:
        """Поиск кассира (доверенного лица) по «Фамилия [Имя]»: код, ФИО, дата рождения."""
        words = text.split()
        if not words or len(words[0]) < 2:
            raise ValueError("Введите фамилию кассира (хотя бы 2 буквы), можно с именем")
        criteria = {"SearchSurname": words[0]}
        if len(words) > 1:
            criteria["SearchCustomerName"] = words[1]
        found = self.require_client().search_customers(criteria)
        return [{"id": c.customer_id, "name": c.name, "birth": c.birth_date} for c in found[:30]]

    def topup_branch(self, kind: str) -> dict[str, Any]:
        """Опердень формы АБС; по каждому филиалу — его встречные проводки и уже сделанные проводки ГО за этот день."""
        if kind not in branch_topup.KINDS:
            raise ValueError("Выберите операцию")
        client = self.require_client()
        form = client.transaction_form()
        day = datetime.fromisoformat(form["date"][:19]).strftime("%d.%m.%Y")
        transactions = client.day_transactions(day)
        names: dict[str, str] = {}
        result = {}
        for branch in branch_topup.BRANCHES:
            text = branch_topup.comment(branch, kind).lower()
            head = [{"currency": (t.get("Currency") or {}).get("ID"), "amount": f"{t.get('Summ'):.2f}",
                     "time": str(t.get("OperationDate", ""))[11:16], "user": t.get("UserFullName")}
                    for t in transactions if t.get("OfficeID") == 19
                    and str(t.get("Comment") or "").strip().lower().replace("\\", "/") == text]
            postings = branch_topup.branch_postings(transactions, branch, kind)
            for p in postings:
                code = str(p["attorney_id"] or "")
                if code and code not in names:
                    try:
                        names[code] = self._customer_name(client, code)
                    except ValueError:
                        names[code] = ""
                p["attorney_name"] = names.get(code, "")
            result[branch] = {"postings": postings, "head": head}
        return {"day": day, "today": date.today().strftime("%d.%m.%Y"), "branches": result}

    def topup_preview(self, kind: str, items: list[dict[str, Any]]) -> dict[str, Any]:
        """Проводки обоих филиалов и тела запросов к АБС — только просмотр, в АБС ничего не отправляется."""
        day, _form, rows = self._topup_build(self.require_client(), kind, items)
        return {"day": day, "rows": rows, "signature": self._topup_signature(day, rows)}

    @staticmethod
    def _topup_signature(day: str, rows: list[dict[str, Any]]) -> list[str]:
        return [f"{day}|{r['branch']}|{r['currency']}|{r['amount']}|{r['attorney_id']}|{r['debit']}|{r['credit']}|{r['duplicates']}"
                for r in rows]

    def topup_post(self, kind: str, items: list[dict[str, Any]], signature: list[str], print_orders: bool,
                   printer: str, login: str, password: str, repeat: bool = False, later_base: str = "") -> dict[str, Any]:
        """ЗАПИСЬ в АБС по кнопке «Провести» — под личной учёткой (вход каждый раз, ничего не запоминаем).
        По одной проводке, после каждой — сверка с опердневником и ордер. На первой ошибке останавливается.
        Повторов нет: при сомнении — «проверьте опердневник».
        later_base — «после перехода дня»: опердень уже не later_base, подпись — без дня и числа повторов,
        таких проводок в новом опердне быть не должно."""
        if not self.topup_lock.acquire(blocking=False):
            raise ValueError("Проводки уже проводятся — дождитесь окончания")
        try:
            client = self._personal_client(login, password)
            day, form, rows = self._topup_build(client, kind, items)
            if later_base:
                if day == later_base:
                    raise ValueError(f"Опердень АБС всё ещё {day} — ничего не проведено")
                if self._topup_later_signature(day, rows) != list(signature):
                    raise ValueError("Суммы, кассир или счета не совпали с подтверждёнными — ничего не проведено")
                if any(r["duplicates"] for r in rows):
                    raise ValueError(f"В опердне {day} такие проводки уже есть — ничего не проведено, проверьте опердневник")
            elif self._topup_signature(day, rows) != list(signature):
                raise ValueError("После проверки что-то поменялось (суммы, кассир или опердень) — нажмите «Проверить» ещё раз")
            if any(r["duplicates"] for r in rows) and not repeat:  # повтор — только с галочкой «повторное пополнение»
                raise ValueError("Такие проводки уже есть в опердне — если это повторное пополнение, отметьте галочку и проводите")
            out_dir = TOPUP_ORDERS_DIR
            out_dir.mkdir(parents=True, exist_ok=True)
            prune_memorial_orders(out_dir, "doc-*.pdf")  # ордера старше суток не храним
            order = "Расходный кассовый ордер" if kind == "ok" else "Приходный кассовый ордер"
            done: list[dict[str, Any]] = []
            for row in rows:
                body = row["payload"]
                item = {"branch": row["branch"], "currency": row["currency"], "amount": row["amount"]}
                done.append(item)
                fresh = client.transaction_form()  # новый ключ формы на каждую проводку, как после обновления страницы
                if fresh["date"] != form["date"] or fresh["rates"].get(body["OperationDebits"]["CurrencyID"]) != body["OperationDebits"]["Rate"]:
                    item["error"] = "В АБС сменился опердень или курс — остановлено, нажмите «Проверить» ещё раз"
                    break
                debit, credit = body["OperationDebits"]["Data"][0]["AccountNo"], body["OperationCredits"]["Data"][0]["AccountNo"]
                before = client.find_transactions(day, debit=debit, credit=credit)
                if len(branch_topup.same_postings(before, body)) != row["duplicates"] + row["earlier"]:  # двойное нажатие / провёл кто-то ещё
                    item["error"] = "После «Проверить» в опердне появилась такая же проводка — остановлено, проверьте опердневник"
                    break
                try:
                    answer = client.create_transaction(body, fresh["token"])
                except Exception as exc:  # обрыв связи и т.п.: проведена ли — неизвестно
                    item["error"] = f"Ответ АБС не получен ({exc}). Проверьте эту проводку в опердневнике, остальные не проводились"
                    break
                if answer.get("State") != 0:
                    item["error"] = f"АБС не провела: {answer.get('Message') or answer.get('error') or 'без пояснения'}"
                    break
                old = {t.get("Position") for t in before}
                for wait in (0, 1, 2, 3, 4, 5):  # 19.10 и 20.10.2026: АБС показала проводку в опердневнике не сразу
                    time.sleep(wait)
                    new = [t for t in client.find_transactions(day, debit=debit, credit=credit)
                           if t.get("Position") not in old and branch_topup.posted_matches(t, body)]
                    if new:
                        break
                moved = ""
                if not new:  # 19.10.2026: во время перехода дня форма ещё показывала старый опердень, а проводка ушла в новый
                    top = max((int(t.get("Position") or 0) for t in before), default=0)
                    for shift in range(1, 5):
                        other = (datetime.strptime(day, "%d.%m.%Y") + timedelta(days=shift)).strftime("%d.%m.%Y")
                        found = [t for t in client.find_transactions(other, debit=debit, credit=credit)
                                 if int(t.get("Position") or 0) > top and branch_topup.posted_matches(t, body)]
                        if found:
                            new, moved = found, other
                            break
                if len(new) != 1:
                    item["error"] = "АБС ответила «проведено», но проводка не найдена в опердневнике — проверьте вручную; остановлено"
                    break
                posted = new[0]
                if moved:
                    item["error"] = (f"Проведена, но в опердень {moved}: в АБС прошёл переход дня. Остальные не проводились — "
                                     "проверьте опердневник и решите, проводить ли их в новом дне")
                item.update(position=posted.get("Position"), document=str(posted.get("DocumentNo") or "").strip(), ok=not moved,
                            user=str(posted.get("UserFullName") or "").strip())  # исполнитель — кто вошёл в окне «Провести»
                try:
                    pdf = client.transaction_document_pdf(posted, out_dir, kinds=(order,))
                    item["pdf"] = str(pdf)
                    if print_orders:
                        with tempfile.TemporaryDirectory() as work:
                            print_pdf(pdf, printer, Path(work), actual_size=True)  # ордера — 100%, как «По умолчанию» в Chrome
                        item["printed"] = True
                except Exception as exc:  # проводка уже есть — печать можно повторить
                    item["print_error"] = str(exc)
                if moved:
                    break
            # «Ранее выбранные» — только кассиры, через которых проводка прошла полный цикл (проведена и сверена)
            for row, item in zip(rows, done):
                if item.get("ok"):
                    try:
                        self.topup_remember(TOPUP_BRANCH_KEYS[row["branch"]], row["attorney_id"],
                                            f"{row['attorney']} (код {row['attorney_id']})")
                    except (OSError, ValueError) as exc:  # проводки уже в АБС — из-за списка не падаем
                        print(f"[Пополнение] кассир не запомнился: {exc}", flush=True)
            for item in done:  # что провелось — в app.log, чтобы потом разобраться
                print(f"[{datetime.now():%H:%M:%S}] [Пополнение {day}] {COMPUTER} {item['branch']} {item['currency']} {item['amount']}: "
                      f"{'проведена ' + str(item.get('position')) if item.get('ok') else item.get('error') or item.get('position')}", flush=True)
            return {"day": day, "results": done, "order": order, "saved": self.topup_saved()}
        finally:
            self.topup_lock.release()

    def _topup_later_signature(self, day: str, rows: list[dict[str, Any]]) -> list[str]:
        """Подпись без дня и числа таких проводок: после перехода опердень другой."""
        return [s.split("|", 1)[1].rsplit("|", 1)[0] for s in self._topup_signature(day, rows)]

    def topup_later_set(self, kind: str, items: list[dict[str, Any]], signature: list[str], print_orders: bool,
                        printer: str, login: str, password: str, base: str) -> dict[str, Any]:
        """«После перехода дня» с пополнением (19.10.2026): вход проверяем СЕЙЧАС (личная учётка), запоминаем в памяти
        процесса; проведёт MnAuto после перехода (topup_later_run). Сейчас в АБС ничего не пишется."""
        TOPUP_LATER.clear()
        client = self._personal_client(login, password)
        day, _form, rows = self._topup_build(client, kind, items)
        if day != base:
            raise ValueError(f"Опердень АБС уже {day} — проведите пополнение сейчас, кнопкой «Провести»")
        if self._topup_signature(day, rows) != list(signature):
            raise ValueError("После проверки что-то поменялось — снимите галочку и включите снова")
        TOPUP_LATER.update(kind=kind, items=items, signature=self._topup_later_signature(day, rows), print=print_orders,
                           printer=printer, login=login, password=password, base=base)
        return {"n": len(rows)}

    def topup_later_run(self, base: str) -> dict[str, Any] | None:
        """Проводит запомненное пополнение ОДИН раз (пароль стирается сразу). None — запомненного нет."""
        with TOPUP_LATER_RUN:  # пока проводим — auto_update не перезапускает (23.10.2026 перезапуск оборвал на 1-й из 8)
            return self._topup_later_run(base)

    def _topup_later_run(self, base: str) -> dict[str, Any] | None:
        if not TOPUP_LATER:
            return None
        job = dict(TOPUP_LATER)
        TOPUP_LATER.clear()
        result: dict[str, Any] = {"kind": job["kind"], "printer": job["printer"]}
        try:
            if job["base"] != base:
                raise ValueError("Пополнение было для другого опердня — ничего не проведено")
            result.update(self.topup_post(job["kind"], job["items"], job["signature"], job["print"], job["printer"],
                                          job["login"], job["password"], later_base=base))
        except AuthenticationError:
            result["error"] = "Сессия АБС оборвалась во время проведения — проверьте опердневник, что успело провестись"
        except Exception as exc:  # noqa: BLE001 — отчёты после перехода всё равно делаем
            result["error"] = f"Пополнение: {exc}"
        finally:
            job.clear()
        print(f"[{datetime.now():%H:%M:%S}] после перехода: пополнение — "
              f"{result.get('error') or sum(1 for r in result.get('results', []) if r.get('ok'))} {COMPUTER}", flush=True)
        return result

    def topup_print(self, day: str, positions: list[Any], kind: str, printer: str) -> dict[str, Any]:
        """Повторная печать ордеров уже проведённых проводок (по номеру проводки)."""
        client = self.require_client()
        order = "Расходный кассовый ордер" if kind == "ok" else "Приходный кассовый ордер"
        out_dir = TOPUP_ORDERS_DIR
        out_dir.mkdir(parents=True, exist_ok=True)
        prune_memorial_orders(out_dir, "doc-*.pdf")
        printed = 0
        for position in positions:
            found = [t for t in client.find_transactions(day, position=str(position)) if str(t.get("Position")) == str(position)]
            if len(found) != 1:
                raise ValueError(f"Проводка {position} за {day} не найдена")
            pdf = client.transaction_document_pdf(found[0], out_dir, kinds=(order,))
            with tempfile.TemporaryDirectory() as work:
                print_pdf(pdf, printer, Path(work), actual_size=True)  # ордера — 100%, как «По умолчанию» в Chrome
            printed += 1
        return {"printed": printed}

    def _topup_build(self, client: TolubayClient, kind: str, items: list[dict[str, Any]]) -> tuple[str, dict[str, Any], list[dict[str, Any]]]:
        plans = []
        for item in items:
            branch = str(item.get("branch", ""))
            amounts = {k: v for k, v in (item.get("amounts") or {}).items() if str(v).strip()}
            if not amounts:
                continue
            rows = branch_topup.plan(branch, kind, amounts)
            attorney = str(item.get("attorney", "")).strip()
            if not attorney.isdigit():
                raise ValueError(f"{branch}: выберите кассира")
            plans.append((branch, attorney, rows))
        if not plans:
            raise ValueError("Введите хотя бы одну сумму")
        form = client.transaction_form()
        if not form["rights"].get("IsCreateTransactionAllowed"):
            raise ValueError("У этой учётки АБС нет права создавать проводки")
        accounts = {branch_topup.HEAD_CASH, *(acc for _, _, rows in plans for r in rows for acc in (r["debit"], r["credit"]))}
        infos = {account: client.account_info(account) for account in sorted(accounts)}
        day = datetime.fromisoformat(form["date"][:19]).strftime("%d.%m.%Y")
        transactions = client.day_transactions(day)
        result = []
        batch: dict[tuple[Any, ...], int] = {}  # одинаковые проводки в этом же пополнении (доп. сумма по валюте)
        for branch, attorney, rows in plans:
            attorney_name = self._customer_name(client, attorney)
            for row in rows:
                body = branch_topup.payload(row, int(attorney), form, infos)
                key = (row["debit"], row["credit"], row["currency"], row["amount"])
                earlier = batch.get(key, 0)
                batch[key] = earlier + 1
                name = lambda acc: next(i["AccountName"].strip() for i in infos[acc] if i["CurrencyID"] == row["currency"])  # noqa: E731
                result.append({
                    "branch": branch, "attorney": attorney_name, "attorney_id": attorney,
                    "currency": branch_topup.CURRENCIES[row["currency"]], "amount": str(row["amount"]),
                    "equivalent": body["OperationDebits"]["Data"][0]["AmountAffectedByRate"],
                    "rate": body["OperationDebits"]["Rate"],
                    "debit": row["debit"], "debit_name": name(row["debit"]),
                    "credit": row["credit"], "credit_name": name(row["credit"]),
                    "comment": row["comment"], "cash_symbol": row["cash_symbol"],
                    "duplicates": len(branch_topup.same_postings(transactions, body)), "earlier": earlier, "payload": body,
                })
        return day, form, result

    def komis_day(self) -> dict[str, Any]:
        form = self.require_client().transaction_form()
        return {"day": datetime.fromisoformat(form["date"][:19]).strftime("%d.%m.%Y"), "rate": form["rates"].get(commissions.RUB)}

    def komis_account(self, account: Any) -> dict[str, Any]:
        """Название счёта дебета, как форма АБС показывает при вводе номера (только чтение)."""
        account = re.sub(r"\s", "", str(account or ""))
        if not re.fullmatch(r"\d{16}", account):
            raise ValueError("Счёт — 16 цифр")
        infos = {account: self.require_client().account_info(account)}
        rub = next((i for i in infos[account] if i.get("CurrencyID") == commissions.RUB), None)
        if rub is None:
            names = [str(i.get("AccountName") or "").strip() for i in infos[account]]
            return {"name": names[0] if names else "", "error": "рублёвого счёта нет" if names else "счёт не найден"}
        bad = rub["IsCashAccount"] or rub["IsSpecialBalanceGroupMember"] or not str(rub["BalanceGroup"]).startswith("20") \
            or rub["OfficeID"] != commissions.HEAD_OFFICE
        return {"name": str(rub.get("AccountName") or "").strip(), "error": "не расчётный счёт клиента ГО" if bad else ""}

    def _komis_build(self, client: TolubayClient, items: list[dict[str, Any]]) -> tuple[str, dict[str, Any], list[dict[str, Any]]]:
        """Комиссии по строкам вкладки: справки по счетам, тела запросов, такие же проводки за день. Ничего не пишет."""
        plans = commissions.plan(items)
        form = client.transaction_form()
        if not form["rights"].get("IsCreateTransactionAllowed"):
            raise ValueError("У этой учётки АБС нет права создавать проводки")
        infos = {account: client.account_info(account) for account in sorted({commissions.CREDIT, *(r["debit"] for r in plans)})}
        day = datetime.fromisoformat(form["date"][:19]).strftime("%d.%m.%Y")
        seen: dict[str, list[dict[str, Any]]] = {}
        result = []
        for row in plans:
            body = commissions.payload(row, form, infos)
            if row["debit"] not in seen:
                seen[row["debit"]] = client.find_transactions(day, debit=row["debit"])
            result.append({
                "debit": row["debit"], "debit_name": commissions._info(infos, row["debit"], commissions.RUB)["AccountName"].strip(),  # noqa: SLF001
                "credit": commissions.CREDIT, "credit_name": commissions._info(infos, commissions.CREDIT, commissions.KGS)["AccountName"].strip(),  # noqa: SLF001
                "amount": str(row["amount"]), "equivalent": body["OperationCredits"]["Data"][0]["SumV"],
                "rate": body["IndividualCurrencyRate"], "comment": row["comment"],
                "duplicates": len(commissions.same_postings(client, day, seen[row["debit"]], body)), "payload": body,
            })
        return day, form, result

    def komis_preview(self, items: list[dict[str, Any]]) -> dict[str, Any]:
        day, _form, rows = self._komis_build(self.require_client(), items)
        return {"day": day, "rows": rows, "signature": self._komis_signature(day, rows)}

    @staticmethod
    def _komis_signature(day: str, rows: list[dict[str, Any]]) -> list[str]:
        return [f"{day}|{r['debit']}|{r['amount']}|{r['rate']}|{r['equivalent']}|{r['comment']}|{r['duplicates']}" for r in rows]

    def komis_post(self, items: list[dict[str, Any]], signature: list[str], login: str, password: str,
                   repeat: bool = False) -> dict[str, Any]:
        """ЗАПИСЬ в АБС по «Провести» — под личной учёткой, по одной, после каждой — сверка с опердневником.
        На первой ошибке стоп, повторов нет (как «Пополнение филиалов»)."""
        if not self.komis_lock.acquire(blocking=False):
            raise ValueError("Проводки уже проводятся — дождитесь окончания")
        try:
            client = self._personal_client(login, password)
            day, form, rows = self._komis_build(client, items)
            if self._komis_signature(day, rows) != list(signature):
                raise ValueError("После проверки что-то поменялось (суммы, курс, назначение или опердень) — нажмите «Проверить» ещё раз")
            if any(r["duplicates"] for r in rows) and not repeat:
                raise ValueError("Такие комиссии уже есть в опердне — если это не ошибка, отметьте галочку и проводите")
            done: list[dict[str, Any]] = []
            for row in rows:
                body = row["payload"]
                item = {"debit": row["debit"], "amount": row["amount"], "equivalent": row["equivalent"]}
                done.append(item)
                fresh = client.transaction_form()  # новый ключ формы на каждую проводку
                if fresh["date"] != form["date"] or fresh["rates"].get(commissions.RUB) != body["IndividualCurrencyRate"]:
                    item["error"] = "В АБС сменился опердень или курс рубля — остановлено, нажмите «Проверить» ещё раз"
                    break
                before = client.find_transactions(day, debit=row["debit"])
                if len(commissions.same_postings(client, day, before, body)) != row["duplicates"]:
                    item["error"] = "После «Проверить» в опердне появилась такая же проводка — остановлено, проверьте опердневник"
                    break
                try:
                    answer = client.create_transaction(body, fresh["token"], purpose="commission")
                except Exception as exc:  # обрыв связи и т.п.: проведена ли — неизвестно
                    item["error"] = f"Ответ АБС не получен ({exc}). Проверьте эту проводку в опердневнике, остальные не проводились"
                    break
                if answer.get("State") != 0:
                    item["error"] = f"АБС не провела: {answer.get('Message') or answer.get('error') or 'без пояснения'}"
                    break
                old = {t.get("Position") for t in before}
                new = [t for t in client.find_transactions(day, debit=row["debit"])
                       if t.get("Position") not in old and commissions.posted_matches(client, day, t, body)]
                if len(new) != 1:
                    item["error"] = "АБС ответила «проведено», но проводка не найдена в опердневнике — проверьте вручную; остановлено"
                    break
                item.update(position=new[0].get("Position"), document=str(new[0].get("DocumentNo") or "").strip(), ok=True,
                            user=str(new[0].get("UserFullName") or "").strip())
            return {"day": day, "results": done}
        finally:
            self.komis_lock.release()

    # --- «Запросы ГСФР»: только чтение (АБС и старая АБС); пишем лишь новый ворд ответа рядом с запросом ---------
    @staticmethod
    def _gsfr_request(path: str) -> Path:
        p = Path(path)
        roots = (gsfr.GSFR_ROOT.resolve(), gsfr.INBOX.resolve())
        if p.suffix.lower() != ".docx" or not p.is_file() or not any(r in p.resolve().parents for r in roots):
            raise ValueError("Выберите ворд запроса из папки ГСФР или R:\\ALL\\СКК")
        return p

    def gsfr_list(self) -> dict[str, Any]:
        return {"requests": gsfr.list_requests(), "root": str(gsfr.year_dir()),
                "old_login": bool(os.environ.get("OD_LOGIN") and os.environ.get("OD_PASSWORD"))}

    def gsfr_parse(self, path: str) -> dict[str, Any]:
        return gsfr.parse_request(self._gsfr_request(path))

    @staticmethod
    def _abs_date(value: Any) -> str:
        text = str(value or "")
        m = re.search(r"/Date\((-?\d+)", text)
        if m:
            when = datetime.fromtimestamp(int(m.group(1)) / 1000)
            return "" if when.year < 1950 else when.strftime("%d.%m.%Y")
        m = re.match(r"(\d{4})-(\d\d)-(\d\d)", text)
        return f"{m.group(3)}.{m.group(2)}.{m.group(1)}" if m and m.group(1) > "1950" else ""

    def _gsfr_abs_person(self, client: TolubayClient, person: dict[str, Any]) -> list[dict[str, Any]]:
        """Новая АБС: сначала ИНН и счёт; нашли по ним — ФИО не ищем (ФИО меняется, ИНН — нет, заказчик 26.10.2026).
        Иначе — по ФИО (фамилия + имя) или названию фирмы. До 10 клиентов со счетами."""
        inn = re.sub(r"\D", "", str(person.get("inn") or ""))
        acc = re.sub(r"\D", "", str(person.get("account") or ""))
        name, kind = str(person.get("name") or ""), str(person.get("kind") or "")
        found: dict[str, Any] = {}
        if kind == "тел":  # запросы по номерам телефонов: «0700 544 512»; в АБС «+996 552 520297», ищется по «0552520297»
            local = re.sub(r"\D", "", name)[-9:]
            for variant in ["0" + local] if len(local) == 9 else []:
                for c in client.search_customers({"SearchPhoneNumber": variant}, page_size=20):
                    found.setdefault(c.customer_id, ("телефон " + variant, c))
            name = ""
        first: list[tuple[str, dict[str, str]]] = []
        if len(inn) >= 12:
            first.append(("ИНН", {"SearchIdentificationNo": inn}))
        if len(acc) == 16:
            first.append(("счёт", {"SearchAccountNo": acc}))
        for how, criteria in first:
            for c in client.search_customers(criteria, page_size=20):
                found.setdefault(c.customer_id, (how, c))
        if kind == "юр" and gsfr.is_entrepreneur(name):  # «ИП Джумагулов К» — человек: ИП в поиск не пишем
            kind = "ИП"
        tries: list[tuple[str, dict[str, str]]] = []
        sur, given, otch = gsfr.fio_search(name) if kind != "юр" else ("", "", "")
        term, words = gsfr.org_search(name) if kind == "юр" else ("", [])
        if term and not found:
            # название АБС ищет внутри, без ОсОО и кавычек: «Боффо» найдёт и ОсОО "Боффо", и ОсОО Боффо
            for c in client.search_customers({"SearchCompanyName": term}, page_size=100):
                if gsfr.org_has(c.name, words):
                    found.setdefault(c.customer_id, ("название", c))
        elif sur and given and not found:
            # фамилия и имя в АБС ищутся по началу: «Жунус» находит и «Жунус уулу», и «Жунус кызы»; «К» — все имена на К
            fio = {"SearchSurname": sur, "SearchCustomerName": given, "SearchOtchestvo": otch}
            tries.append(("ФИО", fio))
            if gsfr.plain_kg(sur + given + otch) != sur + given + otch:  # ү/ө/ң в АБС часто записаны как у/о/н
                tries.append(("ФИО", {k: gsfr.plain_kg(v) for k, v in fio.items()}))
        particle = gsfr.has_particle(name)
        for how, criteria in tries:
            for c in client.search_customers(criteria, page_size=50):
                # «Жакып уулу Тилек»: по началу «Жакып» найдётся и «Жакыпов Тилек» — это другой человек
                if particle and [w.lower() for w in gsfr.name_parts(gsfr.plain_kg(c.name))[:1]] != [gsfr.plain_kg(sur).lower()]:
                    continue
                found.setdefault(c.customer_id, (how, c))
        if sur and given and gsfr.has_particle(name) and not found:
            # бывает, «уулу/кызы» записали в имя («кызы Бегимай») — ищем по фамилии, имя сверяем сами
            want = gsfr.plain_kg(given).lower().replace("ё", "е")
            for c in client.search_customers({"SearchSurname": gsfr.plain_kg(sur)}, page_size=100):
                if want in gsfr.plain_kg(c.name).lower().replace("ё", "е").split():
                    found.setdefault(c.customer_id, ("ФИО", c))
        return self._abs_hits(client, found)

    def _abs_hits(self, client: TolubayClient, found: dict[str, Any]) -> list[dict[str, Any]]:
        """Найденные клиенты (до 10) со всеми счетами, и закрытыми: {код: (как нашли, клиент)} → строки для страницы.
        Счета — и из карточки клиента, и из «Массива лицевых счетов» по наименованию из анкеты АБС: счета других
        филиалов в карточке нашего филиала не видны (ПССИ 02.11.2026; ГСФР и все — заказчик 05.11.2026)."""
        hits = []
        for how, c in list(found.values())[:10]:
            accounts = []
            for a in client.get_accounts(c.customer_id, include_closed=True):
                d = a.data
                accounts.append({"account": a.account_no, "currency": str(d.get("CurrencySymbol") or a.currency_id or ""),
                                 "opened": self._abs_date(d.get("OpenDate")), "closed": self._abs_date(d.get("CloseDate")),
                                 "name": str(d.get("AccountName") or "").strip(), "is_closed": a.is_closed,
                                 "balance": d.get("MainBalance")})
            accounts += self._array_accounts(client, c, {(x["account"], x["currency"]) for x in accounts})
            hits.append({"code": c.customer_id, "name": " ".join(c.name.split()), "inn": c.identity.strip(" /"),
                         "birth": c.birth_date.strip(), "how": how, "accounts": accounts})
        return hits

    ACCOUNT_OFFICES = {"19": "ГО", "1055": "Толубай-Запад", "1056": "Бишкекский филиал", "1057": "СК №1", "1058": "СК №3"}

    def _array_accounts(self, client: TolubayClient, c: Any, have: set[tuple[str, str]]) -> list[dict[str, Any]]:
        """Счета клиента из «Массива лицевых счетов»: ищем по наименованию из АБС (фирма — суть названия без ОсОО и
        кавычек, человек — фамилия и имя), берём только его счета (код клиента) счетов клиентов (бал. группа 20…);
        «Начисл. %», «Расходы», комиссии — не счета клиента."""
        name = " ".join(c.name.split())
        org = re.search(r"(?i)\b(ОсОО|ОАО|ЗАО|ООО|ОО|ТОО|ГП|ИП)\b|[\"«]", name)
        term = (gsfr.org_core(name) or name) if org else " ".join(name.split()[:2])
        cache = client.__dict__.setdefault("_array_cache", {})
        if term not in cache:
            cache[term] = client.account_array(term)
        out = []
        for a in cache[term]:
            cur = str(a.get("CurrencyId") or (a.get("Currency") or {}).get("Symbol") or "")  # как в карточке: 840
            no = str(a.get("AccountNo") or "")
            if (str(a.get("CustomerId")) != str(int(c.customer_id)) or not str(a.get("BalanceGroup") or "").startswith("20")
                    or (no, cur) in have):
                continue
            have.add((no, cur))
            out.append({"account": no, "currency": cur, "opened": self._abs_date(a.get("OpenDate")),
                        "closed": self._abs_date(a.get("CloseDate")), "name": str(a.get("AccountName") or "").strip(),
                        "is_closed": bool(a.get("CloseDate")), "balance": a.get("CurrentBalance"),
                        "office": self.ACCOUNT_OFFICES.get(str(a.get("OfficeID")), str(a.get("OfficeID") or ""))})
        return out

    def gsfr_check(self, people: list[dict[str, Any]], old: bool) -> dict[str, Any]:
        """По каждому лицу — что нашлось в АБС и (если надо по периоду) в старой АБС. Ничего не пишет."""
        people = [p for p in people if any(str(p.get(k) or "").strip() for k in ("name", "inn", "account"))]
        if not people:
            raise ValueError("Список лиц пуст")
        if len(people) > 300:
            raise ValueError("Больше 300 строк — разбейте запрос")
        client = self.require_client()
        abs_hits = client.parallel([lambda c, p=p: self._gsfr_abs_person(c, p) for p in people])
        old_hits: list[Any] = [None] * len(people)
        old_error = ""
        warnings: list[str] = []
        if old:
            login, password = os.environ.get("OD_LOGIN", ""), os.environ.get("OD_PASSWORD", "")
            if not (login and password):
                raise NeedOldLogin("Нужен вход в старую АБС")
            try:
                old_hits, warnings = gsfr.old_abs_search(people, login, password)
            except RuntimeError as exc:
                if "Login failed" in str(exc) or "Ошибка входа" in str(exc):
                    raise NeedOldLogin("Старая АБС не приняла логин/пароль — введите заново") from exc
                old_error = str(exc)
        return {"people": [{**p, "abs": a, "old": o} for p, a, o in zip(people, abs_hits, old_hits)], "old_error": old_error,
                "warnings": warnings}

    def gsfr_old_login(self, login: str, password: str) -> dict[str, Any]:
        if not login.strip() or not password:
            raise ValueError("Введите логин и пароль старой АБС")
        try:
            gsfr.old_abs_search([], login.strip(), password)
        except RuntimeError as exc:
            raise ValueError(str(exc)) from exc
        save_env(APP_DIR / ".env", {"OD_LOGIN": login.strip(), "OD_PASSWORD": password})
        os.environ["OD_LOGIN"], os.environ["OD_PASSWORD"] = login.strip(), password
        return {"ok": True}

    def gsfr_answer(self, path: str, lines: list[str], open_doc: bool, print_doc: bool = False,
                    replace: bool = False) -> dict[str, Any]:
        """Запрос из ALL\\СКК сначала копируется в архив (папка месяца), ответ ложится рядом с ним; по галочке — печать.
        Ответ уже есть — {"exists"}: страница спрашивает «заменить?» и шлёт replace."""
        request = gsfr.archive_request(self._gsfr_request(path))
        no, when = gsfr.request_no(request.name)
        try:
            out = gsfr.make_answer(request, no, when, [str(x) for x in lines], replace)
        except FileExistsError:
            return {"exists": True, "name": gsfr.answer_path(request, no).name, "request": str(request)}
        print_error = ""
        if print_doc:
            try:
                gsfr.print_doc(out)  # через Word на принтер по умолчанию
            except (OSError, RuntimeError, subprocess.SubprocessError) as exc:
                print_error = str(exc)
        if open_doc:
            try:
                gsfr.open_doc(out)
            except OSError:
                pass
        return {"path": str(out), "name": out.name, "request": str(request), "printed": print_doc and not print_error,
                "print_error": print_error}

    def gsfr_print(self, path: str) -> dict[str, Any]:
        """Ещё раз напечатать готовый ответ к этому запросу."""
        request = self._gsfr_request(path)
        no, when = gsfr.request_no(request.name)
        if gsfr.INBOX.resolve() in request.resolve().parents:
            request = gsfr.month_dir(when) / request.name
        out = gsfr.answer_path(request, no)
        if not out.exists():
            raise FileNotFoundError(f"Ответа {out.name} ещё нет — сначала сохраните")
        gsfr.print_doc(out)
        return {"path": str(out)}

    # --- «Запросы ПССИ»: только чтение (PDF на R:, поиск в АБС); пишем лишь новый «ОТВЕТ ПССИ.docx» в папку партии ---
    @staticmethod
    def _pssi_folder(path: str, archived: bool = False) -> Path:
        """Папка партии: архив ...\\Запросы\\ПССИ или новая «ПССИ от …» в R:\\ALL (archived — только архив)."""
        p = Path(path)
        inbox = p.parent.resolve() == pssi.INBOX.resolve() and re.match(r"(?i)псси", p.name)
        if not p.is_dir() or not (pssi.PSSI_ROOT.resolve() in p.resolve().parents or inbox):
            raise ValueError("Выберите папку партии из R:\\...\\Запросы\\ПССИ")
        if archived and inbox:
            raise ValueError("Партия ещё в R:\\ALL — сначала нажмите «Перенести в архив» (или «Скачать ответ»)")
        return p

    def pssi_archive(self, path: str) -> dict[str, Any]:
        """Кнопка «Перенести в архив»: копия папки из R:\\ALL в ...\\ПССИ\\<год>; из ALL не удаляем."""
        target = pssi.archive_batch(self._pssi_folder(path))
        return {"path": str(target), "name": target.name}

    def pssi_answer_file(self, path: str, names: list[str], extra: list[str]) -> dict[str, Any]:
        """Кнопка «Скачать ответ»: ворд отдаём странице (скачается в «Загрузки»), на R: ничего не пишем."""
        folder = self._pssi_folder(path)
        nos = [pssi.letter_no(p.name) for p in pssi.letters(folder)]
        head = pssi.answer_head(pssi.numbers_text(nos), pssi.folder_date(folder.name))
        data = pssi.answer_bytes(folder, head, names, extra)
        return {"name": f"ОТВЕТ {folder.name}.docx", "data": base64.b64encode(data).decode("ascii")}

    def pssi_list(self) -> dict[str, Any]:
        """Партии из R:\\ALL сразу копируются в архив (заказчик 04.11.2026: ALL чистят каждый день), работаем оттуда."""
        errors = []
        for p in pssi.inbox_batches(all_=True):
            try:
                pssi.archive_batch(p)
            except OSError as exc:
                errors.append(f"{p.name}: не скопировал в архив ({exc})")
        return {"batches": pssi.list_batches(), "root": str(pssi.year_dir()), "errors": errors}

    def pssi_parse(self, path: str) -> dict[str, Any]:
        folder = self._pssi_folder(path)
        if pssi.archive_dir(folder) != folder:
            folder = pssi.archive_batch(folder)
        out = pssi.parse_batch(folder)
        out["head"] = pssi.answer_head(out["numbers"], out["date"]).strip()
        out["inbox"] = False
        out["people"], out["mine"] = self._pssi_base(folder, out)
        out["me"] = {"pc": COMPUTER, "user": os.environ.get("USERNAME", "") or COMPUTER}
        return out

    # --- ПССИ вдвоём-втроём (заказчик 04.11.2026): общий список партии и правки каждого ПК — в папке партии архива
    #     (pssi.SHARED). base.json — список лиц с номерами строк (пишется один раз, первым открывшим); <ПК>.json — правки,
    #     просмотренные строки и где человек сейчас; пишет только сам ПК. Правки сводит страница (pqMerge).
    def _pssi_base(self, folder: Path, out: dict[str, Any]) -> tuple[list[dict[str, Any]], dict[str, Any] | None]:
        shared = folder / pssi.SHARED
        base_file = shared / "base.json"
        letters = [x["file"] for x in out["letters"]]
        local = None
        try:
            local = json.loads(self._pssi_state_file(folder.name).read_text(encoding="utf-8"))
        except (OSError, ValueError):
            pass
        local_rows = local.get("rows") if isinstance(local, dict) and isinstance(local.get("rows"), list) else None
        base, from_local = self._pssi_read(base_file), False
        if base is None:
            # первым открыл — список из разбора; правки этого ПК прежних дней (до 04.11) — и есть общий список
            rows = [dict(r) for r in local_rows] if local_rows else [{**p, "use": True} for p in out["people"]]
            for k, r in enumerate(rows):
                r["id"] = f"b{k}"
            base = {"letters": letters, "rows": rows, "pc": COMPUTER, "made": time.strftime("%d.%m.%Y %H:%M")}
            shared.mkdir(parents=True, exist_ok=True)
            tmp = shared / f"~base-{COMPUTER}.tmp"
            tmp.write_text(json.dumps(base, ensure_ascii=False), encoding="utf-8")
            try:
                os.rename(tmp, base_file)  # не replace: открыли двое разом — остаётся первый
                from_local = bool(local_rows)
            except FileExistsError:
                tmp.unlink(missing_ok=True)
                base = self._pssi_read(base_file) or base
        elif [f for f in letters if f not in base.get("letters", [])]:
            # в папку доложили письма — их лица в конец общего списка, прежние строки и номера не трогаем
            new = set(letters) - set(base.get("letters", []))
            n = len(base["rows"])
            add = [{**p, "use": True, "id": f"b{n + k}"} for k, p in
                   enumerate(p for p in out["people"] if (pssi_first_file(p) in new))]
            base = {**base, "letters": letters, "rows": base["rows"] + add}
            tmp = shared / f"~base-{COMPUTER}.tmp"
            tmp.write_text(json.dumps(base, ensure_ascii=False), encoding="utf-8")
            os.replace(tmp, base_file)
        mine = self._pssi_read(shared / f"{COMPUTER}.json")
        if mine is None and local_rows and not from_local:
            mine = pssi_migrate(base["rows"], local_rows)  # общий список начал другой ПК — свои правки поверх
        return base["rows"], mine

    @staticmethod
    def _pssi_read(path: Path) -> dict[str, Any] | None:
        for _ in range(3):  # файл как раз переписывают — ещё раз
            try:
                data = json.loads(path.read_text(encoding="utf-8"))
                return data if isinstance(data, dict) else None
            except FileNotFoundError:
                return None
            except (OSError, ValueError):
                time.sleep(0.2)
        return None

    def pssi_mine(self, path: str, mine: Any) -> dict[str, Any]:
        """Правки этого ПК по партии — свой файл в папке партии (чужие не пишем)."""
        if not isinstance(mine, dict):
            raise ValueError("Ожидаются правки партии")
        folder = self._pssi_folder(path, archived=True)
        shared = folder / pssi.SHARED
        shared.mkdir(exist_ok=True)
        data = json.dumps({**mine, "pc": COMPUTER}, ensure_ascii=False)
        if len(data) > 5_000_000:
            raise ValueError("Слишком большие правки")
        tmp = shared / f"~{COMPUTER}.tmp"
        tmp.write_text(data, encoding="utf-8")
        os.replace(tmp, shared / f"{COMPUTER}.json")
        return {"ok": True, "saved": time.strftime("%d.%m.%Y %H:%M")}

    def pssi_peers(self, path: str) -> dict[str, Any]:
        """Правки других ПК по партии (читаем заново только изменившиеся файлы)."""
        shared = self._pssi_folder(path, archived=True) / pssi.SHARED
        cache = self.__dict__.setdefault("_pssi_peer_cache", {})
        peers = []
        try:
            files = [p for p in shared.glob("*.json") if p.name != "base.json" and p.stem.upper() != COMPUTER.upper()]
        except OSError:
            files = []
        for p in files:
            try:
                st = p.stat()
            except OSError:
                continue
            key = (st.st_mtime_ns, st.st_size)
            hit = cache.get(str(p))
            if not hit or hit[0] != key:
                data = self._pssi_read(p)
                if data is None:
                    continue
                hit = cache[str(p)] = (key, data)
            peers.append(hit[1])
        return {"peers": peers}

    def _pssi_abs_person(self, client: TolubayClient, person: dict[str, Any]) -> list[dict[str, Any]]:
        """Как в ГСФР (ИНН, ФИО, название фирмы), плюс «Акматов А.К.» — по фамилии, имя/отчество сверяем по первым буквам;
        узбекское «Канаев Илесбек Сотволди угли» — по фамилии и имени."""
        name = str(person.get("name") or "")
        if person.get("kind") == "юр" and gsfr.is_entrepreneur(name):  # «ЧП Асанов А.» — человек
            person = {**person, "kind": "ИП"}
        words = gsfr.name_parts(name)
        if person.get("kind") != "юр" and len(words) == 4 and words[-1].lower() in pssi.PARTICLES:
            person = {**person, "name": " ".join(words[:2])}
        sur, given, otch = gsfr.fio_search(name) if person.get("kind") != "юр" else ("", "", "")
        initials = [given.upper()] + ([otch.upper()] if otch else []) if len(given) == 1 else []
        if not initials or len(re.sub(r"\D", "", str(person.get("inn") or ""))) >= 12:
            return self._gsfr_abs_person(client, person)
        found: dict[str, Any] = {}
        # фамилия ищется по началу: без падежного окончания «Исманкулова» найдёт и «Исманкулов», и «Исманкулова»
        stem = re.sub(r"(?:ой|ым|ом|ому|ого|а|у|е|ы)$", "", sur) if len(sur) > 5 else sur
        for sur in dict.fromkeys([stem, gsfr.plain_kg(stem)]):
            hint = "" if initials[0] in "ӨҮҢ" else initials[0]  # «Ө.» в АБС бывает и «Ө», и «О» — имя сверяем сами
            for c in client.search_customers({"SearchSurname": sur, "SearchCustomerName": hint}, page_size=200):
                parts = [w for w in gsfr.name_parts(gsfr.plain_kg(c.name)) if w.lower() not in gsfr.PARTICLES]
                if len(parts) > 1 and all(len(parts) <= k + 1 or parts[k + 1][:1].upper() == gsfr.plain_kg(ch)
                                          for k, ch in enumerate(initials)):
                    found.setdefault(c.customer_id, ("фамилия и инициалы", c))
        return self._abs_hits(client, found)

    def pssi_check(self, people: list[dict[str, Any]]) -> dict[str, Any]:
        """Лица партии в новой АБС (только поиск). Страница шлёт кусками — видно, сколько проверено."""
        people = [p for p in people if str(p.get("name") or "").strip() or str(p.get("inn") or "").strip()]
        if len(people) > 80:
            raise ValueError("Больше 80 лиц за раз — страница шлёт их кусками")
        client = self.require_client()
        hits = client.parallel([lambda c, p=p: self._pssi_abs_person(c, p) for p in people])
        return {"people": [{**p, "abs": h} for p, h in zip(people, hits)]}

    def pssi_answer(self, path: str, names: list[str], extra: list[str], open_doc: bool,
                    replace: bool = False) -> dict[str, Any]:
        folder = self._pssi_folder(path, archived=True)
        nos = [pssi.letter_no(p.name) for p in pssi.letters(folder)]
        head = pssi.answer_head(pssi.numbers_text(nos), pssi.folder_date(folder.name))
        try:
            out = pssi.make_answer(folder, head, names, extra, replace)
        except FileExistsError:
            return {"exists": True, "name": pssi.ANSWER_NAME}
        if open_doc:
            try:
                gsfr.open_doc(out)
            except OSError:
                pass
        return {"path": str(out), "name": out.name}

    @staticmethod
    def _pssi_state_file(path: str) -> Path:
        """Правки партии — в файле этого ПК (не на R:): ключ — имя папки, она та же в R:\\ALL и в архиве."""
        name = re.sub(r'[\\/:*?"<>|]', "_", Path(str(path)).name).strip()
        if not name:
            raise ValueError("Не выбрана партия")
        return PSSI_STATE_DIR / f"{name}.json"

    def pssi_state(self, path: str, state: Any = None, drop: bool = False) -> dict[str, Any]:
        """ПССИ (заказчик 03.11.2026): что человек поправил по партии — строки, галочки, проверка АБС, текст ответа."""
        target = self._pssi_state_file(path)
        if drop:
            target.unlink(missing_ok=True)
            return {"ok": True}
        if state is None:
            try:
                return {"state": json.loads(target.read_text(encoding="utf-8"))}
            except (OSError, ValueError):
                return {"state": None}
        if not isinstance(state, dict):
            raise ValueError("Ожидается состояние партии")
        saved = time.strftime("%d.%m.%Y %H:%M")
        target.parent.mkdir(parents=True, exist_ok=True)
        tmp = target.with_suffix(".tmp")
        tmp.write_text(json.dumps({**state, "saved": saved}, ensure_ascii=False), encoding="utf-8")
        os.replace(tmp, target)
        return {"ok": True, "saved": saved}

    def pssi_open(self, path: str, file: str = "") -> dict[str, Any]:
        """Открыть письмо (PDF) или готовый ответ партии — только из папки ПССИ."""
        folder = self._pssi_folder(path)
        target = folder / Path(file).name if file else folder / pssi.ANSWER_NAME
        if not target.is_file():
            if not file:  # 02.11.2026: «Открыть ответ» нажали раньше, чем сохранили
                raise FileNotFoundError("Ответа в этой папке ещё нет — сначала нажмите внизу «Сохранить в папку партии»")
            raise FileNotFoundError(f"Нет файла {target.name}")
        if target.suffix.lower() == ".docx":
            gsfr.open_doc(target)
        else:
            os.startfile(target)  # noqa: S606
        return {"ok": True}

    def pssi_pdf(self, path: str, file: str) -> bytes:
        """Письмо партии для просмотра в браузере — только PDF из папки ПССИ."""
        target = self._pssi_folder(path) / Path(file).name
        if target.suffix.lower() != ".pdf" or not target.is_file():
            raise FileNotFoundError(file)
        return target.read_bytes()

    def pssi_page(self, path: str, file: str, page: int) -> dict[str, Any]:
        """Окошко письма: слова страницы с местами (картинка — /pssi-page.jpg)."""
        target = self._pssi_folder(path) / Path(file).name
        if target.suffix.lower() != ".pdf" or not target.is_file():
            raise FileNotFoundError(f"Нет файла {Path(file).name}")
        return pssi.page_view(target, page)

    def pssi_page_jpg(self, path: str, file: str, page: int) -> bytes:
        target = self._pssi_folder(path) / Path(file).name
        if target.suffix.lower() != ".pdf" or not target.is_file():
            raise FileNotFoundError(file)
        return pssi.page_image(target, page).read_bytes()

    def require_client(self) -> TolubayClient:
        with self.lock:
            if self.client is None:
                raise NeedLogin(self.login_error or "Войдите в АБС")
            return self.client

    def queue(self) -> list[dict[str, Any]]:
        with self.lock:
            return [{"index": index, **asdict(task)} for index, task in enumerate(self.tasks)]

    def load_memorial_users(self, branch_id: str) -> list[dict[str, str]]:
        normalized_branch_id = str(branch_id).strip()
        users = self.require_client().list_memorial_order_users(normalized_branch_id)
        with self.lock:
            self.memorial_users = users
            self.memorial_branch_id = normalized_branch_id
        return [{"id": user.user_id, "name": user.name} for user in users]

    def add(self, kind: str, values: dict[str, Any]) -> dict[str, int]:
        if kind == "statement":
            required = ("customer_id", "account_no", "currency_id", "start_date", "end_date")
            if not all(str(values.get(key, "")).strip() for key in required):
                raise ValueError("Для выписки заполните ID клиента, счёт, валюту и период")
            title = f"Выписка: {values['account_no']} ({values['start_date']} — {values['end_date']})"
        elif kind == "standard":
            report_name = str(values.get("report_name", ""))
            if report_name not in self.forms or not isinstance(values.get("fields"), dict):
                raise ValueError("Некорректный стандартный отчёт или параметры")
            title = f"Отчёт: {report_name}"
        elif kind == "memorial_order":
            if MEMORIAL_ORDER_REPORT not in self.forms:
                raise ValueError("В спецификации не найден Сводный мемориальный ордер")
            branch_id = str(values.get("branch_id", "")).strip()
            office_id = str(values.get("office_id", "")).strip()
            dates = memorial_order_dates(
                str(values.get("start_date", "")), str(values.get("end_date", ""))
            )
            selected = values.get("users")
            if not isinstance(selected, list) or not selected:
                raise ValueError("Выберите хотя бы одного сотрудника")
            with self.lock:
                directory = {user.user_id: user.name for user in self.memorial_users}
                loaded_branch_id = self.memorial_branch_id
            if loaded_branch_id != branch_id:
                raise ValueError("После смены филиала загрузите список сотрудников заново")
            selected_ids = [str(user_id).strip() for user_id in selected]
            if len(selected_ids) != len(set(selected_ids)) or any(user_id not in directory for user_id in selected_ids):
                raise ValueError("Список сотрудников устарел. Загрузите его из ABS повторно")
            report = self.forms[MEMORIAL_ORDER_REPORT]
            client = self.require_client()
            tasks: list[ReportTask] = []
            skipped = 0
            for report_date in dates:
                for user_id in selected_ids:
                    if client.operational_transaction_count(
                        branch_id=branch_id,
                        office_id=office_id,
                        user_id=user_id,
                        transaction_date=report_date,
                    ) == 0:
                        skipped += 1
                        continue
                    tasks.append(
                        ReportTask(
                            "memorial_order",
                            f"Мемориальный ордер: {directory[user_id]} ({report_date})",
                            {
                                "fields": memorial_order_fields(
                                    report,
                                    branch_id=branch_id,
                                    office_id=office_id,
                                    user_id=user_id,
                                    report_date=report_date,
                                ),
                                "user_name": directory[user_id],
                                "print_after_download": bool(values.get("print_after_download")),
                            },
                        )
                    )
            with self.lock:
                self.tasks.extend(tasks)
            return {"added": len(tasks), "skipped": skipped}
        elif kind == "template":
            if not Path(str(values.get("path", ""))).is_file() or not str(values.get("date", "")).strip():
                raise ValueError("Выберите существующий XLSX-шаблон и укажите дату")
            title = f"Шаблон: {Path(str(values['path'])).name}"
        elif kind == "additional":
            if not all(str(values.get(key, "")).strip() for key in ("name", "type", "start", "end")):
                raise ValueError("Выберите дополнительный отчёт и период")
            title = f"Доп. отчёт: {values['name']}"
        else:
            raise ValueError("Неизвестный вид задания")
        with self.lock:
            self.tasks.append(ReportTask(kind, title, values))
        return {"added": 1, "skipped": 0}

    # ---------- Шаблоны «в один клик» ----------
    def list_templates(self) -> list[dict[str, Any]]:
        if not TEMPLATES_FILE.is_file():
            return []
        try:
            data = json.loads(TEMPLATES_FILE.read_text(encoding="utf-8"))
        except ValueError:
            raise ValueError("Файл templates.json повреждён. Удалите его и сохраните шаблон заново")
        return data if isinstance(data, list) else []

    def _write_templates(self, templates: list[dict[str, Any]]) -> None:
        TEMPLATES_FILE.write_text(json.dumps(templates, ensure_ascii=False, indent=2), encoding="utf-8")

    def save_template(self, data: dict[str, Any]) -> None:
        name = str(data.get("name", "")).strip()
        users = [
            {"id": str(u.get("id", "")).strip(), "name": str(u.get("name", "")).strip()}
            for u in data.get("users", []) if str(u.get("id", "")).strip()
        ]
        period = str(data.get("period", "today"))
        if not name:
            raise ValueError("Введите название шаблона")
        if not str(data.get("branch_id", "")).strip() or not str(data.get("office_id", "")).strip():
            raise ValueError("Выберите филиал и отделение")
        if not users:
            raise ValueError("Отметьте хотя бы одного сотрудника")
        if period not in ("today", "yesterday"):
            raise ValueError("Период: сегодня или вчера")
        template = {
            "name": name,
            "branch_id": str(data["branch_id"]).strip(),
            "office_id": str(data["office_id"]).strip(),
            "users": users,
            "period": period,
            "print": bool(data.get("print")),
            "output_dir": str(data.get("output_dir", "")).strip() or "ready-reports",
        }
        templates = [t for t in self.list_templates() if t.get("name") != name]
        templates.append(template)
        self._write_templates(templates)

    def delete_template(self, name: str) -> None:
        self._write_templates([t for t in self.list_templates() if t.get("name") != name])

    def run_template(self, name: str) -> dict[str, Any]:
        template = next((t for t in self.list_templates() if t.get("name") == name), None)
        if template is None:
            raise ValueError("Выберите шаблон")
        if self.client is None:
            self.auto_connect()
        self.load_memorial_users(template["branch_id"])
        with self.lock:
            directory = {user.user_id: user.name for user in self.memorial_users}
            self.tasks.clear()
        by_name = {user_name: user_id for user_id, user_name in directory.items()}
        ids: list[str] = []
        missing: list[str] = []
        for saved_user in template["users"]:
            if saved_user["id"] in directory:
                ids.append(saved_user["id"])
            elif saved_user["name"] in by_name:
                ids.append(by_name[saved_user["name"]])
            else:
                missing.append(saved_user["name"])
        if not ids:
            raise ValueError("Сотрудники из шаблона не найдены в АБС. Пересохраните шаблон")
        day = date.today() - timedelta(days=1 if template["period"] == "yesterday" else 0)
        day_text = day.strftime("%d.%m.%Y")
        summary = self.add("memorial_order", {
            "branch_id": template["branch_id"],
            "office_id": template["office_id"],
            "start_date": day_text,
            "end_date": day_text,
            "users": ids,
            "print_after_download": template["print"],
        })
        saved: list[str] = []
        if summary["added"]:
            output = Path(template["output_dir"]).expanduser()
            if not output.is_absolute():
                output = APP_DIR / output
            saved = self.download(str(output))
            with self.lock:
                self.tasks.clear()
        return {"date": day_text, "added": summary["added"], "skipped": summary["skipped"], "saved": len(saved), "missing": missing}

    def prune_all_memorial_orders(self) -> None:
        """При запуске: ордера старше суток — из всех папок, куда приложение их сохраняет (шаблоны и разовый запуск)."""
        folders = {APP_DIR / "ready-reports"}
        try:
            for template in self.list_templates():
                folder = Path(str(template.get("output_dir") or "ready-reports")).expanduser()
                folders.add(folder if folder.is_absolute() else APP_DIR / folder)
        except ValueError:
            pass  # повреждённый templates.json — почистим хотя бы папку по умолчанию
        for folder in folders:
            prune_memorial_orders(folder)
        prune_memorial_orders(TOPUP_ORDERS_DIR, "doc-*.pdf")  # кассовые ордера пополнений (в них данные проводок)

    def move(self, index: int, direction: int) -> None:
        with self.lock:
            target = index + direction
            if not 0 <= index < len(self.tasks) or not 0 <= target < len(self.tasks):
                raise ValueError("Нельзя изменить порядок выбранного задания")
            self.tasks[index], self.tasks[target] = self.tasks[target], self.tasks[index]

    def remove(self, index: int) -> None:
        with self.lock:
            if not 0 <= index < len(self.tasks):
                raise ValueError("Задание не найдено")
            del self.tasks[index]

    def load_additional(self) -> list[dict[str, str]]:
        items = self.require_client().list_additional_reports()
        with self.lock:
            self.additional = items
        return [{"name": item.report_name, "type": item.report_type, "group": item.report_group} for item in items]

    def download(self, output_dir: str) -> list[str]:
        if not output_dir.strip():
            raise ValueError("Выберите папку для отчётов")
        output = Path(output_dir).expanduser()
        if not output.is_absolute():  # как у шаблонов: относительный путь — от папки приложения
            output = APP_DIR / output
        prune_memorial_orders(output)
        client = self.require_client()
        with self.lock:
            tasks = list(self.tasks)
        if not tasks:
            raise ValueError("Очередь пуста")
        saved: list[str] = []
        for task in tasks:
            if task.kind == "statement":
                result = client.generate_main_account_statement(output_dir=output, **task.values)
            elif task.kind == "standard":
                report = self.forms[task.values["report_name"]]
                result = client.execute_report(
                    report["forms"][0]["action"],
                    task.values["fields"],
                    output,
                    fallback_name=task.values["report_name"],
                )
            elif task.kind == "memorial_order":
                result = client.execute_report(
                    self.forms[MEMORIAL_ORDER_REPORT]["forms"][0]["action"],
                    task.values["fields"],
                    output,
                    fallback_name=f"memorial-order-{task.values['user_name']}",
                )
                process_memorial_order_xls(
                    result.path,
                    print_after_processing=bool(task.values["print_after_download"]),
                )
            elif task.kind == "template":
                result = client.generate_template_report(
                    task.values["path"],
                    task.values["date"],
                    output,
                    use_cache=bool(task.values.get("cache")),
                    include_formula_as_comment=bool(task.values.get("formula")),
                )
            else:
                result = client.generate_additional_report(
                    report_name=task.values["name"],
                    report_type=task.values["type"],
                    start_date=task.values["start"],
                    end_date=task.values["end"],
                    output_dir=output,
                )
            saved.append(str(result.path))
        return saved


PAGE = r"""<!doctype html><html lang="ru"><meta charset="utf-8">
<title>Tolubay — отчёты</title>
<style>
body{font:12px Segoe UI,Arial,sans-serif;margin:8px 12px;max-width:1280px;color:#17212b}body.wide{max-width:none}
h1{font-size:15px;margin:0}h2{font-size:13px;margin:0 0 4px}
section{border:1px solid #d6dce5;border-radius:6px;padding:8px 10px;margin:6px 0}label{display:block;margin:3px 0}.hidden{display:none}
input,select,textarea,button{font:inherit;padding:3px 6px}input,select,textarea{width:100%;box-sizing:border-box}textarea{height:120px;font-family:Consolas,monospace}
button{cursor:pointer}.grid{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:0 10px}.row{display:flex;gap:8px;align-items:center;flex-wrap:wrap}.row>*{width:auto}
.top{display:flex;align-items:center;gap:14px;flex-wrap:wrap}.two{display:grid;grid-template-columns:minmax(0,1fr) minmax(0,1fr);gap:0 8px}
.note{color:#56616f;margin:2px 0}.ok{color:#187342}.error{color:#b42318}ol{padding-left:22px;margin:4px 0}li{margin:2px 0}
.users{border:1px solid #d6dce5;height:300px;overflow-y:auto;overflow-x:hidden;padding:4px;display:grid;grid-template-columns:repeat(2,minmax(0,1fr));column-gap:12px;align-content:start}.users label{padding:1px 2px;margin:0;break-inside:avoid;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}.users input{width:auto}.st-row{display:flex;align-items:center;gap:4px;break-inside:avoid;padding:1px 2px}.users .st-flag{flex:none;font-size:11px;color:#667;overflow:visible;padding:0}.st-name{flex:1;min-width:0;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.tabs{display:flex;gap:4px;margin:6px 0;border-bottom:1px solid #d6dce5}.tabs button{border:1px solid #d6dce5;border-bottom:0;border-radius:6px 6px 0 0;background:#f3f5f8;padding:5px 14px}.tabs button.on{background:#fff;font-weight:600}
details>summary{cursor:pointer;color:#56616f}
.modal{position:fixed;inset:0;background:rgba(23,33,43,.45);display:flex;align-items:center;justify-content:center;z-index:10}.modal.hidden{display:none}.dept-off{display:none!important}.modal form{background:#fff;padding:16px 20px;border-radius:8px;width:320px;box-shadow:0 8px 30px rgba(0,0,0,.25)}.modal button{margin-top:8px;padding:6px 18px}
.passive-only #tabbtn_memorial,.passive-only #tab_memorial,.passive-only .top details{display:none!important}
body:not(.nb-forms) #tabbtn_nbforms,body:not(.nb-forms) #tab_nbforms{display:none!important}
.nbf-only .tabs,.nbf-only .top details{display:none!important}
.tp-kind{display:flex;align-items:center;gap:10px;padding:8px 12px;border:3px solid #b42318;border-radius:8px;background:#fdecea;font-size:15px}.tp-kind select{font-size:15px;font-weight:600;width:auto;min-width:380px}.tp-kind.ks{border-color:#187342;background:#e7f5ec}
.tp-small{font-size:11px;padding:2px 8px}.tp-day{font-size:17px;font-weight:700;margin:0 0 8px;color:#17212b}
#tp_branches{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:10px;margin:6px 0}
.tp-br{border:1px solid #d6dce5;border-radius:6px;padding:8px 10px}.tp-br h2{margin:0 0 6px;font-size:15px}
.tp-cash{display:flex;gap:6px}.tp-cash button{width:auto}.tp-ac{position:relative;flex:1}.tp-ac input{width:100%}
.tp-list{position:absolute;z-index:5;left:0;right:0;top:100%;background:#fff;border:1px solid #9aa7b8;border-radius:0 0 4px 4px;max-height:280px;overflow-y:auto;box-shadow:0 6px 18px rgba(0,0,0,.15)}.tp-list.hidden{display:none}
.tp-li{padding:5px 8px;cursor:pointer}.tp-li:hover{background:#eef3fb}.tp-lh{font-size:11px;color:#56616f;padding:3px 8px;background:#f3f5f8}
.tp-sel{margin:4px 0 8px;padding:5px 8px;border:1px solid #d6dce5;border-radius:4px;color:#8a94a3}.tp-sel.on{color:#17212b;font-weight:600;background:#e7f5ec;border-color:#187342}
.tp-done{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:8px;margin-top:6px}.tp-done>div{border-top:1px solid #d6dce5;padding-top:4px}.tp-done button{margin-top:4px}
.tp-curs label{display:flex;align-items:center;gap:8px;margin:3px 0}.tp-curs span{width:38px;font-weight:600}.tp-curs input{flex:1;max-width:220px;text-align:right}.tp-curs .tp-plus{padding:2px 9px;min-width:0;font-weight:700}
.tp{border-collapse:collapse;margin:6px 0}.tp td,.tp th{border:1px solid #d6dce5;padding:3px 6px;text-align:left}.tp td.n{text-align:right;white-space:nowrap}#mn_topup_slot .tp-own{display:none}.mn-opts label{display:flex;align-items:center;gap:4px;margin-right:6px}.mn-opts input{width:auto}.mn-opts select{width:auto;min-width:140px}#abs_user{font-size:11px;color:#8a8f98;margin-left:10px}.tp tr.dup td{background:#fdecea}.tp tr.rep td{background:#fff4cc}
#pq_vbar{display:flex;flex-wrap:wrap;align-items:center;gap:4px;padding:4px 6px}#pq_vbar button{padding:2px 9px}.pq-pg{position:relative}.pq-pg img{display:block;width:100%;user-select:none}.pq-no,.pq-m b{user-select:none}.pq-tx{position:absolute;left:0;top:0;width:1000px;z-index:2;pointer-events:none;transform-origin:0 0;transform:scale(var(--k,1));contain:strict}.pq-tx span{position:absolute;white-space:pre;color:transparent;pointer-events:auto;cursor:text;line-height:1;font-family:Arial,sans-serif;transform-origin:0 0}.pq-tx span::selection,.pq-tx br::selection{background:rgba(0,90,255,.3);color:transparent}.pq-pg{border-bottom:6px solid #c9d0db}.pq-no{position:absolute;left:4px;top:4px;background:#6f7f99;color:#fff;font-size:11px;padding:0 5px;border-radius:3px;opacity:.8}#pq_vnote{padding:0 6px 4px}#pq_vnote:empty{display:none}.pq-m{position:absolute;box-sizing:border-box;border:1px solid #2f6fd6;background:rgba(47,111,214,.13);cursor:pointer}.pq-m.pq-more{border-width:1px;background:rgba(47,111,214,.07)}.pq-m.pq-rep{border:1px dashed #6f7f99;background:rgba(111,127,153,.16)}.pq-m.pq-chk{border-color:#d33;background:rgba(255,80,80,.16)}.pq-m.pq-cur{border:2px solid #0b3d91;background:rgba(11,61,145,.2)}.pq-m b{position:absolute;right:100%;top:-2px;margin-right:2px;opacity:.85;font:bold 10px Arial;line-height:13px;color:#fff;padding:0 3px;white-space:nowrap;background:#2f6fd6}.pq-m.pq-rep b{background:#6f7f99}.pq-m.pq-chk b{background:#d33}.pq-m.pq-cur b{background:#0b3d91}.tp tr.pq-on td:first-child{box-shadow:inset 4px 0 #2f6fd6}.tp tr.pq-sel td{background:#dce8fa !important}#tab_pssi .tp tr.rep td{background:#fbe9e9}#tab_pssi tr.pq-oth td{background:#e6f4ea}#tab_pssi tr.pq-me td:first-child{color:#1b7a3a}#tab_pssi tr.pq-at td{box-shadow:inset 0 2px #1b7a3a,inset 0 -2px #1b7a3a}.pq-who{font-size:10px;color:#1b7a3a;font-weight:normal;max-width:62px;line-height:1.1}#pq_vbar select{min-width:0;padding:2px 4px}#pq_table td a{white-space:nowrap}#pq_table textarea.pq_n{resize:none;overflow:hidden;white-space:normal;font:inherit;line-height:1.3;vertical-align:middle;min-height:0;display:inline-block}#pq_table .pq_inn{transition:font-size .15s}#pq_table tr.pq-sel .pq_n{font-size:14px;font-weight:bold;width:215px !important;padding:3px 5px;border-color:#0b3d91}#pq_table tr.pq-sel .pq_inn{font-size:14px;font-weight:bold;width:132px !important;padding:3px 5px;border-color:#0b3d91}#pq_table.pq-wide .pq_n{width:160px !important}#pq_table.pq-wide tr.pq-sel .pq_n{width:195px !important}#pq_table.pq-wide th:nth-child(2){font-size:0}#pq_table tr.pq-sel td:first-child{font-weight:bold;font-size:14px}#pq_table .tp td{padding:1px 4px}#pq_table .tp th{padding:2px 4px}#pq_table td input,#pq_table td textarea{padding:2px 4px;font-size:13px}#pq_table td input[type=checkbox]{padding:0}.pq-m.pq-inn{border-style:solid;background:rgba(47,111,214,.1)}.pq-lbl{position:absolute;left:-2px;bottom:100%;margin-bottom:3px;z-index:3;pointer-events:none;white-space:nowrap;font:bold 15px Arial;color:#0b3d91;background:#fffbe0;border:1px solid #0b3d91;padding:1px 6px;border-radius:3px;box-shadow:0 1px 3px rgba(0,0,0,.3)}#pq_table tr[data-i]{cursor:pointer}
.pm-t{font-size:12px}.pm-t td,.pm-t th{padding:2px 5px}.pm-t td{max-width:260px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}.pm-t th{position:sticky;top:0;background:#eef2f7}
.tp tr.pm-done td{color:#888}.tp tr.pm-fresh td{background:#e8f5e9}.warn{color:#8a5a00}.run select{width:auto;min-width:300px}.run button{padding:6px 16px;font-size:13px}
html{background:#f4f6fa}body{background:#f4f6fa}
.top{padding:4px 0 2px}.top h1{display:flex;align-items:center;gap:7px;font-size:16px}.top h1:before{content:"";width:12px;height:14px;border-radius:50% 50% 45% 45%;background:#3a72e6;box-shadow:inset -3px -3px 0 #2f5fc4}
section{background:#fff;border-color:#e3e8ef;border-radius:10px;box-shadow:0 1px 2px rgba(23,33,43,.05)}section section{box-shadow:none}
.tabs{gap:2px;border-bottom:1px solid #dfe4ec;margin:8px 0}.tabs button{background:none;border:0;border-bottom:3px solid transparent;border-radius:6px 6px 0 0;color:#56616f;padding:7px 12px 5px}.tabs button:hover{color:#17212b;background:#eaf0fb}.tabs button.on{background:none;color:#2f5fc4;border-bottom-color:#3a72e6;font-weight:600}
button{background:#fff;border:1px solid #cfd6e0;border-radius:6px;color:#17212b}button:hover{background:#eef3fb;border-color:#9fb6e6}button:active{background:#dfe8f8}button:disabled{opacity:.55;cursor:default}
button:has(>b:only-child){background:#3a72e6;border-color:#3a72e6;color:#fff}button:has(>b:only-child):hover{background:#2f5fc4;border-color:#2f5fc4}.tabs button:has(>b){background:none;border-color:transparent;color:#56616f}.tabs button.on:has(>b){color:#2f5fc4;border-bottom-color:#3a72e6}
input,select,textarea{border:1px solid #cfd6e0;border-radius:5px;background:#fff}input:focus,select:focus,textarea:focus,button:focus-visible{outline:2px solid #9fbdf3;outline-offset:0;border-color:#3a72e6}input[type=checkbox],input[type=radio]{accent-color:#3a72e6}
.tp th,.pm-t th{background:#f0f3f8}.tp td,.tp th{border-color:#e3e8ef}details>summary:hover{color:#2f5fc4}
</style><body><div id="login_box" class="modal hidden"><form onsubmit="doLogin(event)"><h2>Вход в АБС</h2><p id="login_msg" class="error"></p><label>Логин<input id="lg_login" autocomplete="username"></label><label>Пароль<input id="lg_password" type="password" autocomplete="current-password"></label><p class="note">Логин и пароль сохраняются на этом компьютере; дальше вход автоматический, пока пароль подходит.</p><button><b>Войти</b></button> <button type="button" onclick="noAbsOn()" title="Без входа: работают вкладки, которые берут данные из файлов (например, ОВО «Из папки»)">Работать без АБС</button></form></div><div id="dept_box" class="modal hidden"><form onsubmit="deptChoose(event)" style="width:480px;max-height:90vh;overflow:auto"><h2>Ваш отдел</h2><label>Отдел<select id="dept_sel" onchange="deptEdit()"></select></label><p class="note">Выбор запоминается на этом компьютере — показываются только вкладки отдела.</p><button><b>Выбрать</b></button> <button type="button" id="dept_cancel" onclick="deptClose()">Отмена</button>
<details style="margin-top:10px"><summary>Настроить отделы: вкладки и папки</summary><div id="dept_tabs" style="margin:6px 0;display:grid;grid-template-columns:1fr 1fr"></div><p class="note" style="margin:8px 0 4px">Папки отдела. Пусто — как сейчас (серым видно, какая).</p><div id="dept_paths"></div><button type="button" onclick="deptSave()">Сохранить</button> <button type="button" onclick="deptDel()">Удалить отдел</button><label style="margin-top:8px">Новый отдел<input id="dept_new" placeholder="например, РКО физ. лиц"></label><button type="button" onclick="deptAdd()">Добавить отдел</button> <span id="dept_info" class="note"></span></details></form></div><div class="top"><h1>Tolubay: отчёты</h1><span id="status"></span><span id="abs_user"></span><button id="dept_btn" type="button" onclick="deptOpen()" style="margin-left:8px">Отдел</button>
<details><summary>Подключение (вход идёт сам из .env; открыть для ручного входа)</summary><div class="grid"><label>Логин<input id="login"></label><label>Пароль<input id="password" type="password"></label></div>
<label>Папка для скачанных отчётов<input id="output" value="ready-reports"></label><button onclick="connect()">Подключиться</button></details></div>
<div class="tabs"><button id="tabbtn_main" onclick="showTab('main')"><b>Главное</b></button><button id="tabbtn_memorial" class="on" onclick="showTab('memorial')">Мемориальный ордер</button><button id="tabbtn_passive" onclick="showTab('passive')">Пассив</button><button id="tabbtn_statements" onclick="showTab('statements')">Выписки</button><button id="tabbtn_topup" onclick="showTab('topup')">Пополнение филиалов</button><button id="tabbtn_nbkr" onclick="showTab('nbkr')">Нацбанк</button><button id="tabbtn_nbforms" onclick="showTab('nbforms')">Формы Нацбанка</button><button id="tabbtn_accstmt" onclick="showTab('accstmt')">Выписка в ALL</button><button id="tabbtn_tcheck" onclick="showTab('tcheck')">Сверка казначейства</button><button id="tabbtn_payments" onclick="showTab('payments')">Проплаты</button><button id="tabbtn_gross" onclick="showTab('gross')">Гросс/исходящие</button><button id="tabbtn_komis" onclick="showTab('komis')">Комиссии</button><button id="tabbtn_daydocs" onclick="showTab('daydocs')">Документы дня</button>
<button id="tabbtn_gsfr" onclick="showTab('gsfr')">Запросы ГСФР</button><button id="tabbtn_pssi" onclick="showTab('pssi')">Запросы ПССИ</button><button id="tabbtn_inn" onclick="showTab('inn')">Поиск по ИНН</button><button id="tabbtn_ovo" onclick="showTab('ovo')">ОВО</button><button id="tabbtn_fc" onclick="showTab('fc')">Прогноз</button><button id="tabbtn_mail" class="hidden" onclick="showTab('mail')">Почта</button><button id="tabbtn_pn" class="hidden" onclick="showTab('pn')">Печать и скан</button></div>
<div id="tab_pn" class="hidden"><section class="run"><h2>Печать на принтер другого ПК <span class="note" style="font-weight:normal">на ПК, где открыта «Толубай отчёты»</span></h2>
<div class="note">В любой программе: Печать → принтер <b>Microsoft XPS Document Writer</b> → сохранить в папку <b>«Печать на другой ПК»</b> (в «Документах»). Файл появится здесь. Можно положить туда и PDF или картинку.</div>
<div class="row"><button onclick="pnApi('/api/pn-inbox-open',{})">Открыть папку «Печать на другой ПК»</button><span id="pn_info" class="note"></span></div>
<div id="pn_inbox"></div></section>
<section class="run"><h2>Скан на сканере другого ПК</h2>
<div class="note">Лист на стекло сканера кладёт человек у того ПК. Каждое «Сканировать лист» — один лист в пачку; потом «Сохранить».</div>
<div class="row"><label>Сканер<select style="width:auto;min-width:0" id="pn_scanner" onchange="pnSave()"></select></label>
<label>Качество (точек на дюйм)<select style="width:auto;min-width:0" id="pn_dpi" onchange="pnSave()"><option value="100">100 — черновик</option><option value="150">150 — обычный</option><option value="200" selected>200 — хороший</option><option value="300">300 — высокий</option><option value="600">600 — очень высокий (медленно)</option></select></label>
<label>Цвет<select style="width:auto;min-width:0" id="pn_mode" onchange="pnSave()"><option value="bw">чёрно-белый (текст)</option><option value="gray" selected>оттенки серого</option><option value="color">цветной</option></select></label>
<label>Яркость<select style="width:auto;min-width:0" id="pn_bright" onchange="pnSave()"><option value="-40">−40 темнее</option><option value="-20">−20</option><option value="0" selected>0</option><option value="20">+20</option><option value="40">+40 светлее</option></select></label>
<label>Контраст<select style="width:auto;min-width:0" id="pn_contrast" onchange="pnSave()"><option value="-40">−40</option><option value="-20">−20</option><option value="0" selected>0</option><option value="20">+20</option><option value="40">+40</option></select></label>
<label>Область<select style="width:auto;min-width:0" id="pn_area" onchange="pnSave()"><option value="a4" selected>лист A4</option><option value="glass">всё стекло</option></select></label>
<label>Сохранить как<select style="width:auto;min-width:0" id="pn_format" onchange="pnSave()"><option value="pdf" selected>PDF (все листы в одном)</option><option value="jpg">JPG (лист — файл)</option></select></label></div>
<div class="row"><button id="pn_scan_btn" onclick="pnScan()" style="padding:8px 18px;font-size:14px"><b>Сканировать лист</b></button><span id="pn_batch"></span></div></section>
<section class="run"><h2>Задания <span class="note" style="font-weight:normal">отсюда на другие ПК</span></h2><div id="pn_jobs" class="note">пока нет</div></section></div><div id="tab_mail" class="hidden"><section class="run"><h2>Почта ubuio@ <span class="note" style="font-weight:normal">через Outlook на TOL-GO-RKO-1</span></h2>
<div class="row"><button id="ml_f_inbox" onclick="mlFolder('inbox')">Входящие</button><button id="ml_f_sent" onclick="mlFolder('sent')">Отправленные</button><input id="ml_q" placeholder="поиск: от кого, тема" oninput="mlDraw()" style="min-width:240px"><button onclick="mlCompose()"><b>Написать</b></button><span id="ml_info" class="note"></span></div>
<div id="ml_out"></div>
<div style="display:flex;gap:10px;align-items:flex-start"><div id="ml_list" style="flex:1 1 45%;max-height:72vh;overflow:auto"></div><div id="ml_view" style="flex:1 1 55%;min-width:0"></div></div>
</section></div>
<div id="tab_fc" class="hidden"><section class="run"><h2>Прогноз депозитов</h2>
<div class="row"><label>Дата<input type="date" id="fc_date"></label>
<button id="fc_go" onclick="fcRun(true)" style="padding:8px 18px;font-size:14px"><b>Создать</b></button><span id="fc_btns" class="hidden"><button onclick="fcOpen()">Открыть в Excel</button></span><span id="fc_info" class="note"></span></div>
<div id="fc_result" style="margin-top:6px"></div>
<details style="margin-top:8px"><summary>Настройки</summary>
<label>Архив отдела (внутри — ПРОГНОЗ ГГГГ\ММ месяц)<span class="row" style="flex-wrap:nowrap"><input id="fc_save" style="flex:1"><button type="button" title="Выбрать" onclick="fcPick('fc_save')">…</button></span></label>
<label>Копия для кредитчиков (ALL)<span class="row" style="flex-wrap:nowrap"><input id="fc_all" style="flex:1"><button type="button" title="Выбрать" onclick="fcPick('fc_all')">…</button></span></label>
<div class="row"><button onclick="fcSave()"><b>Сохранить</b></button><span id="fc_cfg_info" class="note"></span></div></details>
</section></div>
<div id="tab_ovo" class="hidden"><section class="run"><h2>ОВО</h2>
<div class="row"><label>День<input type="date" id="ovo_date"></label><label>Исполнитель<input id="ovo_exec" list="ovo_exec_list" placeholder="впишите ФИО" autocomplete="off" style="min-width:220px"><datalist id="ovo_exec_list"></datalist></label><label>Принтер<select id="ovo_printer" style="min-width:200px" onchange="ovoLS('ovo_printer',this.value)"></select></label>
<button id="ovo_go" onclick="ovoRun(false,true)" style="padding:8px 18px;font-size:14px"><b>Скачать из АБС и собрать</b></button><button id="ovo_go2" onclick="ovoRun(false,false)" title="Из выписок, уже лежащих в папке (если АБС недоступна)">Из папки</button><span id="ovo_btns" class="hidden"><button onclick="ovoOpen()">Открыть в Excel</button><button onclick="ovoPrint()">Печать</button></span><span id="ovo_info" class="note"></span></div>
<div id="ovo_result" style="margin-top:6px"></div>
<details style="margin-top:8px"><summary>Настройки</summary>
<label>Папка с выписками для «Из папки» (на этом ПК)<span class="row" style="flex-wrap:nowrap"><input id="ovo_extracts" style="flex:1"><button type="button" title="Выбрать" onclick="ovoPick('ovo_extracts','folder')">…</button></span></label>
<label>Папка для отчётов ОВО (общая для всех ПК)<span class="row" style="flex-wrap:nowrap"><input id="ovo_save" style="flex:1"><button type="button" title="Выбрать" onclick="ovoPick('ovo_save','folder')">…</button></span></label>
<label>Шаблон ОВО (пусто — встроенный)<span class="row" style="flex-wrap:nowrap"><input id="ovo_tpl" style="flex:1"><button type="button" title="Выбрать" onclick="ovoPick('ovo_tpl','file')">…</button></span></label>
<label>Шаблон «Роб Старк» (пусто — встроенный)<span class="row" style="flex-wrap:nowrap"><input id="ovo_rstpl" style="flex:1"><button type="button" title="Выбрать" onclick="ovoPick('ovo_rstpl','file')">…</button></span></label>
<label>Группы сводной выписки<input id="ovo_groups"></label>
<label>Исполнители (по одному в строке)<textarea id="ovo_execs" spellcheck="false" style="height:70px"></textarea></label>
<div class="row"><button onclick="ovoSave()"><b>Сохранить</b></button><span id="ovo_cfg_info" class="note"></span></div></details>
</section></div>
<div id="tab_inn" class="hidden"><section class="run"><h2>Поиск по ИНН: есть ли у нас клиент</h2>
<div class="note">Список в Excel (.xlsx, .xls): выберите файл и столбец с ИНН. Каждый ИНН ищется в АБС (поиск клиента, только чтение), 6000 ИНН — около 1,5 минуты. Итог — новый файл рядом со списком: все строки как были, справа «Клиент в АБС» (Есть/Нет), код и наименование; найденные строки зелёные.</div>
<div class="row" style="margin-top:6px"><button onclick="inPick()">Выбрать файл…</button><b id="in_name"></b><label id="in_sheet_l" class="hidden">Лист<select id="in_sheet" onchange="inSheet()"></select></label></div>
<div class="row" style="margin-top:6px"><label>Столбец с ИНН<select id="in_col" style="min-width:420px"></select></label><button id="in_go" onclick="inRun()" style="padding:8px 18px;font-size:14px" disabled><b>Проверить в АБС</b></button><span id="in_info" class="note"></span></div>
<details id="in_fill_d" style="margin-top:8px"><summary><b>Заполнить ответ в копии этого файла</b> (период, балансовые группы, отдельная учётка АБС)</summary>
<div class="note">Счёт считается, если его группа из списка, открыт не позже «по» и не закрыт или закрыт не раньше «с». Копия — тот же файл: строки и столбцы не добавляются, вписывается только в выбранные столбцы.</div>
<div class="row" style="margin-top:6px"><label>Период с<input type="date" id="in_from"></label><label>по<input type="date" id="in_to"></label><label>Балансовые группы<input id="in_groups" style="min-width:260px" placeholder="20212, 20216 (пусто — все 20…)"></label></div>
<div class="row" style="margin-top:6px"><label>«да / нет»<select id="in_c_yes" style="max-width:230px"></select></label><label>Номер счёта<select id="in_c_account" style="max-width:230px"></select></label><label>Дата открытия<select id="in_c_opened" style="max-width:230px"></select></label><label>Дата закрытия<select id="in_c_closed" style="max-width:230px"></select></label></div>
<div class="row" style="margin-top:6px"><label>Наименование банка<select id="in_c_bank" style="max-width:230px"></select></label><label>Банк (вписать)<input id="in_bank" style="min-width:260px"></label></div>
<div class="row" style="margin-top:6px"><label>Логин АБС (с доступом к филиалам)<input id="in_login" autocomplete="off"></label><label>Пароль<input id="in_pass" type="password" autocomplete="new-password"></label><button id="in_fill_go" onclick="inFill()" style="padding:8px 18px;font-size:14px" disabled><b>Заполнить</b></button></div></details>
<div id="in_result"></div></section></div>
<div id="tab_pssi" class="hidden"><section class="run"><h2>Запросы ПССИ</h2>
<div class="row"><label style="flex:1" title="Папка в ...\Запросы\ПССИ. «НОВЫЙ» — лежит в R:\ALL, ещё не в архиве; «✓» — ответ уже лежит">Партия писем<select id="pq_batch" onchange="pqParse(this.value)"></select></label><button type="button" id="pq_arch" class="hidden" onclick="pqArchive()" title="Скопировать папку партии из R:\ALL в ...\Запросы\ПССИ\год (в ALL остаётся)"><b>Перенести в архив</b></button><button type="button" onclick="pqOpenAns()">Открыть ответ</button></div>
<div id="pq_head" class="note"></div><div id="pq_info" class="note"></div>
<div style="display:flex;gap:8px;align-items:flex-start"><div id="pq_view" class="hidden" style="flex:0 0 55%;min-width:0;border:1px solid #d6dce5;background:#f7f8fa"><div id="pq_vbar"></div><div id="pq_vnote" class="note"></div><div id="pq_vbox" onscroll="pqViewScroll()" onwheel="pqEdge(event)" style="height:calc(100vh - 50px);min-height:400px;overflow:auto;position:relative;background:#fff"></div></div>
<div id="pq_table" style="flex:1;min-width:0;max-height:calc(100vh - 20px);overflow:auto" onscroll="pqListScroll()" onwheel="PQ.v.hand=Date.now()" ontouchstart="PQ.v.hand=Date.now()" onmousedown="if(event.target===this)PQ.v.drag=1" onkeydown="if(!/^Arrow(Up|Down)$/.test(event.key))PQ.v.hand=Date.now();pqKey(event)"></div></div>
<div class="row" style="margin-top:6px"><button type="button" onclick="pqAdd()">+ строка</button><button onclick="pqCheck()" style="padding:8px 18px;font-size:14px"><b>Проверить в АБС</b></button><span id="pq_count" class="note"></span> <b id="pq_team" class="note"></b><span id="pq_saved" class="note"></span></div>
</section>
<section class="run hidden" id="pq_found_box"><h2>Найдено в АБС</h2><div id="pq_found"></div></section>
<section class="run hidden" id="pq_ans_box"><h2>Ответ</h2><div class="note" id="pq_ans_head"></div>
<label>Не располагаем сведениями<textarea id="pq_names" style="height:200px;width:100%" oninput="pqSave()"></textarea></label>
<label>Кроме (есть счета)<textarea id="pq_extra" style="height:110px;width:100%" oninput="pqSave()"></textarea></label>
<div class="row"><button onclick="pqDownload()"><b>Скачать .docx</b></button><button onclick="pqAnswer()">Сохранить и открыть в Word</button><span id="pq_ans_info" class="note"></span></div>
</section></div>
<div id="tab_payments" class="hidden"><section class="run"><h2>Проплаты: исходящий клиринг</h2>
<div class="note">Журнал «Клиринг/гросс» АБС: филиал ЗАО АКБ Толубай, исполнитель — все, тип — Клиринг, вид — Исходящие. Платёжки с БИК из перечня ниже выделены и по умолчанию не отмечены — решаете сами. Печать — от старых к новым, по две на лист (верхняя копия), как платёжки в «Выписках».</div>
<div class="row" style="margin-top:6px"><label>За день<input id="pm_date" style="width:110px"></label><label>Принтер<select id="pm_printer" style="min-width:200px"></select></label><button onclick="pmLoad('pm')" style="padding:8px 18px;font-size:14px"><b>Показать платежи</b></button><span id="pm_info" class="note"></span></div></section>
<section id="pm_box" class="hidden"><div class="row"><button onclick="pmRun('pm',false)"><b>Печатать отмеченные</b></button><button onclick="pmRun('pm',true)">Просмотр без печати</button><button onclick="pmBook(false)" title="Отмеченные платёжки клиентов + итоги филиалов — в книгу «Проплаты» месяца (лист дня)"><b>Записать в «Проплаты»</b></button><span id="pm_count" class="note"></span></div><div id="pm_new" style="margin:4px 0"></div><div id="pm_table" style="max-height:62vh;overflow:auto"></div></section>
<section id="pm_br_box" class="hidden"><h3 style="margin:0 0 4px">Филиалы — проверка (не печатаются)</h3><div id="pm_br_info" style="margin:4px 0"></div><div id="pm_branches" style="max-height:40vh;overflow:auto"></div></section>
<section><details><summary>Перечень БИК (не берут или есть проблемы)</summary><div class="note">По строке: БИК и название. Сверяется только БИК, название — подсказка для себя (можно не писать). Сейчас — филиалы Оптима Банка из присланных реквизитов. Можно править и дописывать.</div>
<textarea id="pm_biks" rows="10" style="width:100%"></textarea><div class="row"><button onclick="pmSaveBiks('pm')"><b>Сохранить перечень</b></button><span id="pm_biks_info" class="note"></span></div></details></section></div>
<div id="tab_gross" class="hidden"><section class="run"><h2>Гросс: исходящие</h2>
<div class="note">Журнал «Клиринг/гросс» АБС: филиал ЗАО АКБ Толубай, исполнитель — все, тип — Гросс, вид — Исходящие, статусы Создан, Подтверждён и Отправлен. Платёжки с БИК из перечня выделены и по умолчанию не отмечены — решаете сами. Печать — как в «Проплатах»: от старых к новым, по две на лист (верхняя копия).</div>
<div class="row" style="margin-top:6px"><label>За день<input id="gr_date" style="width:110px"></label><label>Принтер<select id="gr_printer" style="min-width:200px"></select></label><button onclick="pmLoad('gr')" style="padding:8px 18px;font-size:14px"><b>Показать платежи</b></button><span id="gr_info" class="note"></span></div></section>
<section id="gr_box" class="hidden"><div class="row"><button onclick="pmRun('gr',false)"><b>Печатать отмеченные</b></button><button onclick="pmRun('gr',true)">Просмотр без печати</button><span id="gr_count" class="note"></span></div><div id="gr_new" style="margin:4px 0"></div><div id="gr_table" style="max-height:62vh;overflow:auto"></div></section>
<section><details><summary>Перечень БИК (тот же, что в «Проплатах»)</summary><div class="note">По строке: БИК и название. Сверяется только БИК. Перечень один на «Проплаты» и «Гросс» — правка здесь меняет и там.</div>
<textarea id="gr_biks" rows="10" style="width:100%"></textarea><div class="row"><button onclick="pmSaveBiks('gr')"><b>Сохранить перечень</b></button><span id="gr_biks_info" class="note"></span></div></details></section></div>
<div id="tab_daydocs" class="hidden"><section class="run"><h2>Документы дня РКО ю/л ОУ</h2>
<div class="note">Одной пачкой по порядку: титульный лист, сводный мемориальный ордер (по сотрудникам ниже), ордер по переоценке позиционных счетов, документы проводок «конвертация» (кроме iBank), клиринг-гросс входящие (подтверждён) и исходящие (отправлен), SWIFT в рублях, выписки счетов 606 в сомах (только с движением; короткие — по две на лист). Отчёты оформляются в Excel сами (лишние столбцы, исполнитель и контролер, вписать по ширине).</div>
<div class="row" style="margin-top:6px"><label>За день<input id="dd_date" style="width:110px"></label><label style="display:none">Принтер<select id="dd_printer" style="min-width:200px"></select></label><button onclick="ddRun(true)" style="padding:8px 18px;font-size:14px"><b>Просмотр без печати</b></button><span id="dd_info" class="note"></span></div>
<div class="row" style="margin-top:6px"><label>За период с<input id="dd_from" style="width:110px"></label><label>по<input id="dd_to" style="width:110px"></label><button onclick="ddRun(true,1)" style="padding:8px 18px;font-size:14px"><b>Просмотр за период</b></button><span class="note">дни по порядку, у каждого свой титульный лист; половинки разных дней — на одном листе; выходные и дни без операций пропускаются</span></div>
<div class="row mn-opts" id="dd_parts"><label><input type="checkbox" value="title" checked>Титульный лист</label><label><input type="checkbox" value="memorial" checked>Мемориальный ордер</label><label><input type="checkbox" value="reval" checked>Ордер по переоценке</label><label><input type="checkbox" value="conv" checked>Конвертации</label><label><input type="checkbox" value="cg_in" checked>Клиринг-гросс входящие</label><label><input type="checkbox" value="cg_out" checked>Клиринг-гросс исходящие</label><label><input type="checkbox" value="swift" checked>SWIFT</label><label><input type="checkbox" value="accounts" checked>Выписки счетов 606</label></div>
<div id="dd_result"></div></section>
<section><details><summary>Сотрудники для мемориального ордера (<span id="dd_users_n">…</span>)</summary><input id="dd_filter" placeholder="Поиск сотрудника" oninput="ddRender()"><div id="dd_users" class="users" style="grid-auto-rows:max-content"></div><p class="note">Ордер — отдельно по каждому отмеченному (как на вкладке «Мемориальный ордер»). Выбор запоминается при печати/просмотре.</p></details></section></div>
<div id="tab_tcheck" class="hidden"><section class="run"><h2>Сверка отчёта казначейства с АБС</h2>
<div class="note">Корсчета 10102, 10103 по валютам (USD, EUR, RUB, KZT, юань) и «Итого обязательств» по валютам кроме сома — с «Общим отчетом по депозитам» АБС (ЗАО АКБ Толубай, все валюты, 5 продуктов «Расчетный счет для …»). Можно посреди рабочего дня. Ничего не меняет и никуда не пишет.</div>
<div class="row" style="margin-top:6px"><span>Файл:</span><b id="tc_name">ищу в ALL…</b><button class="tp-small" onclick="tcPick()" title="Выбрать файл казначейства">…</button><label>Лист за день<select id="tc_day" style="min-width:120px"></select></label><button onclick="tcRun()" style="padding:8px 18px;font-size:14px"><b>Сверить</b></button><span id="tc_info" class="note"></span></div>
<div id="tc_result"></div></section></div>
<div id="tab_accstmt" class="hidden"><section class="run"><h2>Выписка по счёту в папку ALL</h2>
<div class="note">Файлы кладутся на сервер в <span id="as_folder">R:\ALL</span>.</div></section>
<section class="run"><h2>Счёт 1166090100000684 (60901, курсовая разница)</h2>
<div class="note">«Массив лицевых счетов» → «Выписка по счету», в сомах. Делать после перехода дня в АБС.</div>
<div class="row" style="margin-top:6px"><label>За день<input id="as_date" style="width:110px" onchange="asState()"></label><button onclick="asRun()" style="padding:8px 18px;font-size:14px"><b>Скачать и загрузить в ALL</b></button><span id="as_info" class="note"></span></div>
<div id="as_name" class="note"></div></section>
<section class="run"><h2>Корсчета 10102, 10103</h2>
<div class="note">По каждому счёту, где за день было движение, — «Выписка по счету» (как в «Массиве лицевых счетов») в его валюте, отдельным файлом с названием счёта. Можно в течение рабочего дня (по умолчанию — текущий опердень).</div>
<div class="row" style="margin-top:6px"><label>За день<input id="cs_date" style="width:110px" onchange="csList()"></label><button onclick="csRun()" style="padding:8px 18px;font-size:14px"><b>Проверить и загрузить в ALL</b></button><span id="cs_info" class="note"></span></div>
<div id="cs_result"></div></section></div>
<div id="nf_login_box" class="modal hidden"><form onsubmit="nfRunWithLogin(event)" autocomplete="off"><h2>Вход в АБС</h2><p class="note">Нужен вход, которому видны депозиты всех филиалов. Логин и пароль нигде не сохраняются.</p><label>Ваш логин АБС<input id="nf_lg" autocomplete="off"></label><label>Пароль<input id="nf_pw" type="password" autocomplete="new-password"></label><button><b>Войти и сформировать</b></button> <button type="button" onclick="nfLoginCancel()">Отмена</button></form></div>
<div id="tab_nbforms" class="hidden"><section class="run"><h2>Формы 1, 2, пробный баланс и выписки — письмом в Outlook</h2>
<div class="row"><label>За день<input id="nf_date" style="width:110px" onchange="nfState()"></label><label style="flex:1">Кому (почта; несколько — через ;)<input id="nf_to" placeholder="адрес@nbkr.kg"></label></div>
<div id="nf_src" class="note"></div>
<div id="nf_parts" class="row" style="flex-wrap:wrap;gap:4px 14px"></div>
<div class="row"><label>Ждать каждую выписку, секунд<input id="nf_wait" type="number" min="30" max="900" step="10" style="width:80px"></label><span class="note">не успела за это время — письмо без неё, сформируете сами (от 30 до 900; запоминается)</span></div>
<div class="row"><button onclick="nfRun()" style="padding:8px 18px;font-size:14px"><b>Сформировать и создать письмо</b></button><span id="nf_info" class="note">Формируются только отмеченные галочками. Письмо откроется в Outlook — проверьте и нажмите «Отправить» сами.</span></div>
<div id="nf_result"></div></section></div>
<div id="tp_login_box" class="modal hidden"><form onsubmit="tpPostWithLogin(event)" autocomplete="off"><h2>Вход для проведения</h2><p id="tp_login_msg" class="note"></p><label>Ваш логин АБС<input id="tp_lg" autocomplete="off"></label><label>Пароль<input id="tp_pw" type="password" autocomplete="new-password"></label><button><b>Войти и провести</b></button> <button type="button" onclick="tpLoginCancel()">Отмена</button></form></div>
<div id="tab_komis" class="hidden"><section class="run"><div class="tp-day">Опердень АБС: <span id="km_day">…</span> <span id="km_rate" class="note"></span></div>
<div class="note">Каждая строка — отдельная проводка: дебет — рублёвый расчётный счёт клиента (вводите сами), кредит — 1166060100016294 «Комиссия за перевод-юр.лица» в сомах на эквивалент по курсу АБС. «+» — ещё строка: счёт, № с/р и назначение копируются, сумма — нет. № с/р сам встаёт в назначение после «с/р».</div>
<table class="tp" id="km_rows"><tr><th>Счёт по дебету (RUB)</th><th>Название счёта (из АБС)</th><th>Сумма, руб</th><th>Эквивалент, сом</th><th>№ с/р</th><th>Назначение (можно править)</th><th></th></tr></table>
<div class="row" style="margin-top:6px"><button onclick="kmPreview()"><b>Проверить</b></button></div>
<div id="km_info" class="note"></div><div id="km_result"></div>
<p class="note">Сначала «Проверить» — затем появится кнопка «Провести». Проводки уходят по одной под вашей учёткой АБС; после каждой — сверка с опердневником.</p></section></div>
<div id="km_login_box" class="modal hidden"><form onsubmit="kmPostWithLogin(event)" autocomplete="off"><h2>Вход для проведения</h2><p id="km_login_msg" class="note"></p><label>Ваш логин АБС<input id="km_lg" autocomplete="off"></label><label>Пароль<input id="km_pw" type="password" autocomplete="new-password"></label><button><b>Войти и провести</b></button> <button type="button" onclick="kmLoginCancel()">Отмена</button></form></div>
<div id="tab_gsfr" class="hidden"><section class="run"><h2>Запрос ГСФР</h2>
<div class="row"><label style="flex:1">Запрос («НОВЫЙ» — лежит в R:\ALL\СКК; «✓» — ответ уже есть) <b id="gf_new" class="ok"></b><select id="gf_req" onchange="gfParse(this.value)"></select></label><button type="button" onclick="gfPick()">Другой файл…</button><button type="button" onclick="gfOpen()">Открыть ворд</button></div>
<div id="gf_head" class="note"></div>
<table class="tp" id="gf_rows"><tr><th>Вид</th><th>ФИО / наименование</th><th>ИНН</th><th>Дата рожд.</th><th>Счёт</th><th title="Телефоны, карты, паспорта из строки запроса — по ним не ищем">Прочее</th><th></th></tr></table>
<div class="row" style="margin-top:6px"><button type="button" onclick="gfRow({kind:'физ'})">+ строка</button><label title="Старая АБС (ОДБ) хранит данные с 2000 г. по сентябрь 2019 г. Галочка ставится сама, если период запроса начинается до октября 2019 г. или не указан"><input type="checkbox" id="gf_old" style="width:auto"> искать и в старой АБС (2000–2019)</label><button onclick="gfCheck()" style="padding:8px 18px;font-size:14px"><b>Проверить в АБС</b></button></div>
<div id="gf_info" class="note"></div><div id="gf_result"></div>
<p class="note">Список вытаскивается из ворда сам — проверьте его глазами (в запросах бывают опечатки в ИНН и датах), поправьте и нажмите «Проверить». В АБС только поиск, ничего не меняется.</p></section>
<section class="run hidden" id="gf_ans_box"><h2>Ответ в СКК</h2><div class="note">Текст собирается из отмеченных галочкой «в ответ» — можно править. Шапка и подписи — как в последнем ответе, дата — сегодня. Новый запрос из R:\ALL\СКК копируется в архив (папка месяца), «Ответ ГСФР №…» ложится рядом с ним (существующий не перезаписывается). Печать — на принтер по умолчанию.</div>
<textarea id="gf_ans" style="height:170px;width:100%"></textarea>
<div class="row"><button onclick="gfAnswer(1)"><b>Сохранить и напечатать</b></button><button onclick="gfAnswer()">Сохранить и открыть в Word</button><button type="button" onclick="gfReprint()" title="Ответ уже сохранён — напечатать ещё раз">Напечатать ещё раз</button><span id="gf_ans_info" class="note"></span></div></section></div>
<div id="gf_login_box" class="modal hidden"><form onsubmit="gfOldLogin(event)" autocomplete="off"><h2>Вход в старую АБС</h2><p id="gf_login_msg" class="note">Логин и пароль старой АБС (ОДБ) — как при входе в программу. Запомню для следующих проверок.</p><label>Имя<input id="gf_lg" autocomplete="off"></label><label>Пароль<input id="gf_pw" type="password" autocomplete="new-password"></label><button><b>Войти и проверить</b></button> <button type="button" onclick="document.getElementById('gf_login_box').classList.add('hidden')">Отмена</button></form></div>
<div id="tab_topup" class="hidden"><section class="run"><div class="tp-day">Опердень АБС: <span id="tp_day">…</span></div><div class="row"><div id="tp_kind_box" class="tp-kind"><b>Операция:</b><select id="tp_kind" onchange="tpKindChanged()"><option value="ok">Пополнение о/к — ВЫДАЧА из кассы ГО</option><option value="ks">Пополнение к/с — ПРИЁМ в кассу ГО</option></select></div><button class="tp-small" onclick="tpBranch()" title="Что филиалы и ГО уже провели за опердень">Проводки филиалов</button></div>
<div id="tp_branches"></div>
<div class="row tp-own" style="margin-top:6px"><button onclick="tpPreview()"><b>Проверить</b></button></div>
<div id="tp_info" class="note"></div><div id="tp_result"></div>
<p class="note tp-own">Сначала «Проверить» — затем появится кнопка «Провести». Проводки уходят по одной; после каждой — сверка с опердневником и кассовый ордер.</p></section></div>
<div id="tab_main" class="hidden"><section class="run"><div id="mn_topup_slot"></div>
<div class="row mn-opts"><label><input type="checkbox" id="mn_passive" checked>Пассив</label><label title="Лист Пассива сразу на принтер, книгу не открывать"><input type="checkbox" id="mn_passive_print" checked>на печать</label><label><input type="checkbox" id="mn_st" checked>Выписки</label><select id="mn_st_tpl" title="Шаблон выписок"></select><label><input type="checkbox" id="mn_st_print" checked>на печать</label><label><input type="checkbox" id="mn_nbkr" checked>РБО</label><span id="mn_nbkr_plan" class="note"></span><label title="Выписка по счёту 1166090100000684 «Доходы(убытки) по валюте» за закрытый день → R:\ALL"><input type="checkbox" id="mn_acc" checked>Выписка доходов в ALL</label></div>
<div class="row"><button onclick="mainRun()" style="padding:8px 26px;font-size:15px;background:#187342;color:#fff;border:0;border-radius:4px"><b>Создать отчёты</b></button><span id="mn_info" class="note"></span></div>
<div class="row mn-opts"><label title="Раз в минуту смотрит опердень АБС; сменился — «Создать отчёты» с отмеченным выше, без вопросов и без пополнения. Один раз: потом галочка снимается"><input type="checkbox" id="mn_auto" onchange="mnAutoToggle()">После перехода дня — создать отчёты само (один раз)</label><span id="mn_auto_info" class="note"></span></div>
<table class="tp" id="mn_log"></table></section></div>
<div id="tab_nbkr" class="hidden"><section class="run"><h2>Сформировать в АБС</h2><div class="tp-day">Опердень АБС: <span id="nb_opday">…</span></div><div id="nb_plan_info" class="note"></div><div><span id="nb_pc" class="note"></span> <button type="button" class="tp-small" onclick="nbPc()">Проверить статус</button></div>
<div class="row"><label style="flex:1">Ежедневные (разделы 1 и 2) за даты<input id="nb_daily" placeholder="дд.мм.гггг, дд.мм.гггг"></label></div>
<div class="row"><label style="display:flex;align-items:center;gap:6px"><input type="checkbox" id="nb_week_on" style="width:auto">Еженедельные (4.9 и 15) за неделю</label><label>с<input id="nb_w1" style="width:100px"></label><label>по<input id="nb_w2" style="width:100px"></label></div>
<div class="row"><label style="display:flex;align-items:center;gap:6px" title="Только если Нацбанк попросил переотправить исправленный отчёт"><input type="checkbox" id="nb_force" style="width:auto">Сформировать заново, даже если уже отправлен (переотправка)</label></div>
<div class="row"><button onclick="nbAuto()" style="padding:8px 18px;font-size:14px"><b>Сформировать, подписать и отправить</b></button><span id="nb_auto_info" class="note">Даты подставлены сами — что ещё не в архиве. Правки 4.9 и 15, подпись, отправка, ожидание статуса и перенос в архив — автоматически.</span></div><div id="nb_auto_result"></div></section>
<details><summary>По шагам (если что-то пошло не так)</summary>
<section class="run"><div class="row"><button onclick="nbGenerate()">Только сформировать</button><span id="nb_gen_info" class="note"></span></div><div id="nb_gen_result"></div></section>
<section class="run"><div class="row"><h2>Подпись</h2><button onclick="nbLoad()">Обновить</button></div>
<div id="nb_files"></div>
<div class="row" style="margin-top:6px"><button onclick="nbSign()"><b>Подписать отмеченные</b></button><span class="note">Флешка должна быть вставлена. Нажали не на ПК подписи — подпишет и сразу отправит ПК подписи.</span></div>
<div id="nb_info" class="note"></div><div id="nb_result"></div></section>
<section><h2>Отправка на портал</h2><div id="nb_ready"></div>
<div class="row" style="margin-top:6px"><button onclick="nbSend()"><b>Отправить отмеченные на портал</b></button><span id="nb_send_info" class="note">После отправки жду статус до 2 минут.</span></div><div id="nb_send_result"></div></section>
<section><div class="row"><h2>Портал Нацбанка</h2><button onclick="nbUploads()">Статусы на портале</button><span id="nb_up_info" class="note">Загрузки за неделю и сверка с архивом (только просмотр)</span></div><div id="nb_uploads"></div></section>
<section><div class="row"><button onclick="nbCapture()">Снять страницу портала (для разработки)</button><span id="nb_cap" class="note">Сохраняет страницы портала в папку программы на сервере (входит, если в .env есть логин и пароль портала; ничего не отправляет).</span></div></section></details></div>
<div id="tab_statements" class="hidden"><section class="run"><div class="row"><b>Шаблон:</b><select id="st_tpl" onchange="stPickTemplate()"></select><label>Дата<input id="st_date" style="width:110px" onchange="stDateChanged()"></label><label title="В последний рабочий день месяца (пн–пт) текущий месяц выбирается сам">Выписки за месяц<select id="st_month" style="min-width:150px"></select></label><label>Принтер<select id="st_printer"></select></label><button onclick="stRun(false)"><b>Получить выписки</b></button><button onclick="stRun(true)">Просмотр без печати</button></div><div id="st_result" class="note"></div></section>
<section><details><summary>Настройка шаблона (группы счетов, название, удаление)</summary><label>Балансовые группы юр. лиц (через запятую)<input id="st_groups" onchange="stLoadClients()"></label>
<label>Группы счетов клиентов для переводов (счёт-корреспондент в справке)<input id="st_tgroups"></label>
<label>Название шаблона (для нового шаблона впишите новое)<input id="st_name" placeholder="Например: Забирают выписки"></label>
<div class="row" style="margin-top:6px"><button onclick="stDelete()">Удалить шаблон</button></div>
<p class="note">Печатается по клиентам с движением за день: сводная выписка по их счетам верхняя копия платёжки каждого перевода гросс/клиринг и платёжка каждого перевода с/на счёт другого клиента банка (строка справки, где счёт-корреспондент из групп выше → проводка в опердневнике). Половинки — по две на лист, с линией отреза.</p></details></section>
<section><div class="row" style="justify-content:space-between"><h2>Клиенты <span id="st_count" class="note"></span></h2><button onclick="stSave()"><b>Сохранить шаблон</b></button></div><input id="st_filter" placeholder="Поиск клиента" oninput="stRender()"><div id="st_clients" class="users"></div></section></div>
<div id="tab_passive" class="hidden"><section><h2>Пассив</h2><div class="row"><label>Дата<input id="passive_date"></label><button onclick="runPassive()"><b>Сформировать Пассив</b></button><label title="Сразу напечатать лист, книгу не открывать"><input type="checkbox" id="passive_print" onchange="psSave()">на печать</label><label>Принтер<select id="passive_printer" onchange="psSave()"></select></label><button onclick="passivePrint()">Печатать готовый лист</button><span id="passive_result" class="note"></span></div>
<p class="note">Всё берётся из АБС и файла «ву» само. Заявки: два самых крупных поступления через корсчёт. Внутренние проплаты — из опердневника (р/с клиента ↔ счёт клиента или расходы банка). «Неработающие системы» впишите в готовый лист.</p></section>
<section><details id="passive_cfg" ontoggle="if(this.open)loadPassiveSettings()"><summary>Настройки Пассива (пути, сотрудники, правила)</summary>
<div id="passive_paths" class="grid"></div>
<div class="two"><div><h2>Исполнители РКО (юр. лица)</h2><div id="passive_rko" class="users"></div></div><div><h2>Исполнители ОКА (физлица)</h2><div id="passive_oka" class="users"></div></div></div>
<div class="row"><button onclick="loadPassiveUsers()">Загрузить сотрудников из АБС</button><input id="passive_filter" placeholder="Поиск сотрудника" oninput="renderPassiveUsers()" style="width:220px"></div>
<details><summary>Правила (пороги, группы счетов, коды АБС)</summary><div id="passive_rules" class="grid"></div></details>
<div class="row"><button onclick="savePassiveSettings()"><b>Сохранить настройки</b></button><span id="passive_cfg_result" class="note"></span></div></details></section></div>
<div id="tab_memorial">
<section class="hidden" aria-hidden="true"><h2>Выписка по счёту</h2><div class="grid">
<label>ID клиента<input id="customer_id"></label><label>Номер счёта<input id="account_no"></label>
<label>Код валюты<input id="currency_id" value="417"></label><label>Валюта<input id="currency_name" value="KGS"></label>
<label>Дата с<input id="statement_start"></label><label>Дата по<input id="statement_end"></label>
<label>Формат<select id="statement_format"><option>PDF</option><option>XLS</option></select></label></div>
<button onclick="addStatement()">Добавить в очередь</button></section>
<section class="hidden" aria-hidden="true"><h2>Стандартный отчёт</h2><label>Вид отчёта<select id="standard" onchange="setDefaults()"></select></label>
<label>Параметры JSON (предзаполнены по форме ABS; их можно отредактировать)<textarea id="fields"></textarea></label>
<button onclick="addStandard()">Добавить в очередь</button></section>
<section class="run"><div class="row"><b>Шаблон:</b><select id="tpl_select" onchange="fillTemplate()"></select><button onclick="runTemplate()"><b>Сформировать по шаблону</b></button><span id="tpl_result" class="note"></span></div></section>
<div class="two"><section><h2>Настройка шаблона</h2><div class="grid">
<label>Название<input id="tpl_name"></label><label>Период<select id="tpl_period"><option value="today">Сегодня</option><option value="yesterday">Вчера</option></select></label>
<label>Филиал<select id="memorial_branch"></select></label><label>Отделение<select id="memorial_office"></select></label>
<label>Папка для отчётов<input id="tpl_output" value="ready-reports"></label><label>&nbsp;<span><input type="checkbox" id="memorial_print" style="width:auto"> Печатать на принтере по умолчанию</span></label></div>
<div class="row" style="margin-top:6px"><button onclick="loadMemorialUsers()">Загрузить сотрудников</button><button onclick="saveTemplate()"><b>Сохранить шаблон</b></button><button onclick="deleteTemplate()">Удалить шаблон</button></div>
<p class="note">Выберите шаблон вверху, чтобы изменить его; отметьте сотрудников справа и сохраните.</p></section>
<section><h2>Сотрудники</h2><input id="memorial_filter" placeholder="Поиск сотрудника" oninput="renderMemorialUsers()"><div id="memorial_users" class="users"></div></section></div>
<section><details><summary>Разовый запуск за другие даты и очередь</summary><div class="row"><label>Дата с<input id="memorial_start_date"></label><label>Дата по<input id="memorial_end_date"></label><button onclick="addMemorialOrder()">Проверить проводки и добавить в очередь</button></div>
<p class="note">Берёт филиал, отделение, сотрудников и печать из настройки выше. Для обычной работы не нужно.</p><ol id="queue"></ol><div class="row"><button onclick="download()">Скачать по порядку</button><span id="result"></span></div></details></section>
<section class="hidden" aria-hidden="true"><h2>Отчёт по XLSX-шаблону</h2><div class="grid"><label>Путь к XLSX-шаблону<input id="template_path"></label><label>Дата отчёта<input id="template_date"></label></div>
<label><input type="checkbox" id="template_cache"> Использовать кэш ABS</label><label><input type="checkbox" id="template_formula"> Формулы как комментарии</label><button onclick="addTemplate()">Добавить в очередь</button></section>
<section class="hidden" aria-hidden="true"><h2>Дополнительный отчёт</h2><button onclick="loadAdditional()">Загрузить каталог ABS</button><label>Отчёт<select id="additional"></select></label>
<div class="grid"><label>Дата с<input id="additional_start"></label><label>Дата по<input id="additional_end"></label></div><button onclick="addAdditional()">Добавить в очередь</button></section>
</div>
<script>
let forms={}, additional=[], memorialUsers=[];
function absUser(l){let e=document.getElementById('abs_user');e.textContent='АБС подключена';e.title='Общий вход (чтение отчётов): '+l+'. Проводки пополнения — под тем, кто входит в окне «Провести».'}
const today=()=>new Date().toLocaleDateString('ru-RU');
// В субботу и воскресенье «сегодня» для Пассива и выписок не подставляем — берём пятницу
const isWeekend=()=>[0,6].includes(new Date().getDay());
const workday=()=>{let d=new Date();while([0,6].includes(d.getDay()))d.setDate(d.getDate()-1);return d.toLocaleDateString('ru-RU')};
for(const id of ['statement_start','statement_end','template_date','additional_start','additional_end','memorial_start_date','memorial_end_date'])document.getElementById(id).value=today();document.getElementById('passive_date').value=workday();
function deptHdr(){return {'Content-Type':'application/json','X-Dept':encodeURIComponent(deptName())}}
async function api(path,data={}){let r=await fetch(path,{method:'POST',headers:deptHdr(),body:JSON.stringify(data)});let x=await r.json();if(r.status===401&&path!=='/api/login'){if(noAbs())throw Error(NOABS_MSG);showLogin(x.error)}if(!r.ok)throw Error(x.error||'Ошибка');return x}
const NOABS_MSG='Работаем без АБС — для этого нужен вход. Нажмите «Войти в АБС» вверху.';
function noAbs(){try{return localStorage.getItem('no_abs')==='1'}catch(e){return false}}
function noAbsOn(){try{localStorage.setItem('no_abs','1')}catch(e){}document.cookie='no_abs=1;path=/;max-age=31536000';document.getElementById('login_box').classList.add('hidden');noAbsShow()}
function noAbsShow(){let e=document.getElementById('abs_user');e.innerHTML='Без АБС <button type="button" onclick="noAbsOff()" style="font-size:11px;padding:1px 6px">Войти в АБС</button>';e.title='Вход в АБС не делается; работают функции из файлов'}
function noAbsOff(){try{localStorage.removeItem('no_abs')}catch(e){}document.cookie='no_abs=;path=/;max-age=0';showLogin('')}
function showLogin(m){document.getElementById('login_msg').textContent=m||'';let l=document.getElementById('lg_login');if(!l.value)l.value=window.__login||'';document.getElementById('login_box').classList.remove('hidden');(l.value?document.getElementById('lg_password'):l).focus()}
async function doLogin(e){e.preventDefault();let m=document.getElementById('login_msg');m.className='note';m.textContent='Вход…';try{let s=await api('/api/login',{login:v('lg_login'),password:document.getElementById('lg_password').value});window.__login=s.login;try{localStorage.removeItem('no_abs')}catch(e){}document.cookie='no_abs=;path=/;max-age=0';absUser(s.login);document.getElementById('lg_password').value='';document.getElementById('login_box').classList.add('hidden');msg('Вход выполнен: '+s.login);preload()}catch(err){m.className='error';m.textContent=err.message}}
if(document.body.classList.contains('passive-only')){setTimeout(()=>showTab('main'));document.querySelector('h1').textContent='Tolubay';document.title='Tolubay — Пассив и выписки'}
try{if(!/passive-only|nbf-only/.test(document.body.className)&&localStorage.getItem('last_tab')==='pssi')setTimeout(()=>showTab('pssi'))}catch(e){}/* ПССИ — где закрыли (заказчик 04.11.2026) */
if(document.body.classList.contains('nbf-only')){setTimeout(()=>showTab('nbforms'));document.querySelector('h1').textContent='Tolubay';document.title='Tolubay — Формы Нацбанка'}
let __act=Date.now(),__ver=null,__newVer=false;for(const e of ['keydown','mousedown','input','wheel'])addEventListener(e,()=>{__act=Date.now()},true);
const ping=()=>fetch('/api/ping',{method:'POST',body:'{}'}).then(r=>r.json()).then(x=>{if(__ver===null)__ver=x.version;else if(x.version!==__ver)__newVer=true;mnAutoShow(x.mn_auto)}).catch(()=>{});ping();setInterval(ping,20000);
setInterval(()=>{if(__newVer&&!window.__mnBusy&&Date.now()-__act>60000&&!document.querySelector('.modal:not(.hidden)'))location.reload()},5000);addEventListener('pagehide',()=>navigator.sendBeacon('/api/bye','{}'));
(async()=>{try{let s=await api('/api/status');window.__login=s.login;if(s.connected){absUser(s.login);setTimeout(preload,300)}else if(noAbs())noAbsShow();else showLogin(s.message)}catch(e){}})()
// Вкладки подгружаются заранее, по очереди, пока человек смотрит на страницу: открыл вкладку — всё уже на месте
async function preload(){if(window.__preload||document.body.classList.contains('nbf-only'))return;window.__preload=1;for(const f of [stInit,psInit,pmState,()=>{if(!window.__tcInit){window.__tcInit=1;return tcState()}}])try{await f()}catch(e){}}
function msg(t,c='ok'){let e=document.getElementById('status');e.className=c;e.textContent=t}
function v(id){return document.getElementById(id).value.trim()}
let stClients=[],stSel={},stTemplates={},stLoaded=false;
let stStateP=null;
function stState(){return stStateP||(stStateP=api('/api/statements-state').then(x=>{stTemplates=x.templates;document.getElementById('st_groups').value=x.groups.join(', ');document.getElementById('st_tgroups').value=x.transfer_groups.join(', ');let p=document.getElementById('st_printer');p.innerHTML='';x.printers.forEach(n=>p.add(new Option(n,n)));p.value=x.default;let saved=null;try{saved=localStorage.getItem('st_printer')}catch(e){}if(saved&&x.printers.includes(saved))p.value=saved;stFillTemplates();return x}).catch(e=>{stStateP=null;throw e}))}
async function stInit(){if(stLoaded)return;stLoaded=true;document.getElementById('st_date').value=workday();stDateChanged();try{await stState();await stLoadClients()}catch(e){stLoaded=false;stMsg(e.message,'error')}}
function stMsg(t,c='note'){let e=document.getElementById('st_result');e.className=c;e.textContent=t}
function stFillTemplates(sel){let s=document.getElementById('st_tpl');s.innerHTML='';let names=Object.keys(stTemplates);names.forEach(n=>s.add(new Option(n,n)));if(!names.length)s.add(new Option('— шаблонов пока нет —',''));if(sel)s.value=sel;stPickTemplate()}
const stKey=s=>s.toLowerCase().replace(/ё/g,'е').replace(/[^0-9a-zа-я]/g,'');
function stMerge(name,accounts,daily,monthly,nopay){let k=stKey(name),c=stClients.find(x=>stKey(x.name)===k);if(!c){c={name,accounts:[]};stClients.push(c)}c.accounts=[...new Set([...c.accounts,...accounts])];let s=stSel[c.name]||{accounts:[],daily:false,monthly:false,nopay:false};stSel[c.name]={accounts:c.accounts,daily:s.daily||daily,monthly:s.monthly||monthly,nopay:s.nopay||!!nopay}}
function stPickTemplate(){let n=v('st_tpl'),t=stTemplates[n];if(!t)return;document.getElementById('st_name').value=n;stSel={};for(const c of t)stMerge(c.name,c.accounts,c.daily!==false,!!c.monthly,!!c.nopay);stRender()}
function stRender(){let q=v('st_filter').toLowerCase(),box=document.getElementById('st_clients');box.innerHTML='';[...stClients].sort((a,b)=>(stSel[b.name]?1:0)-(stSel[a.name]?1:0)||a.name.localeCompare(b.name)).forEach(c=>{if(q&&!c.name.toLowerCase().includes(q)&&!stSel[c.name])return;let row=document.createElement('div'),s=stSel[c.name]||{},box2=(k,txt,tip)=>{let l=document.createElement('label'),i=document.createElement('input');i.type='checkbox';i.checked=!!s[k];i.onchange=()=>{let cur=stSel[c.name]||{accounts:c.accounts,daily:false,monthly:false,nopay:false};cur[k]=i.checked;if(cur.daily||cur.monthly)stSel[c.name]=cur;else{delete stSel[c.name];if(k==='nopay'&&i.checked){i.checked=false;stMsg('«без пл.» — сначала отметьте «день» или «мес.»','note')}}stCount()};l.className='st-flag';l.title=tip;l.append(i,txt);return l},name=document.createElement('span');row.className='st-row';name.className='st-name';name.title=c.name+'\n'+c.accounts.join(', ');name.textContent=c.name;row.append(box2('daily','день','Забирает выписки за день'),box2('monthly','мес.','Забирает выписку за месяц'),box2('nopay','без пл.','Только выписки, без платёжек и документов переводов'),name);box.append(row)});stCount()}
function stCount(){let s=Object.values(stSel);document.getElementById('st_count').textContent='отмечено: '+s.length+' из '+stClients.length+' (день: '+s.filter(x=>x.daily).length+', месяц: '+s.filter(x=>x.monthly).length+')'}
function stChosen(){return Object.entries(stSel).map(([name,s])=>({name,accounts:s.accounts,daily:!!s.daily,monthly:!!s.monthly,nopay:!!s.nopay}))}
const MONTHS=['январь','февраль','март','апрель','май','июнь','июль','август','сентябрь','октябрь','ноябрь','декабрь'];
function stDate(t){let m=/^(\d\d)\.(\d\d)\.(\d{4})$/.exec(t);return m?new Date(+m[3],+m[2]-1,+m[1]):null}
function stMonthEnd(d){let n=new Date(d);do n.setDate(n.getDate()+1);while(n.getDay()===0||n.getDay()===6);return n.getMonth()!==d.getMonth()}
function stDateChanged(){let d=stDate(v('st_date')),s=document.getElementById('st_month');s.innerHTML='';s.add(new Option('— нет —',''));if(!d)return;for(let k=0;k<12;k++){let m=new Date(d.getFullYear(),d.getMonth()-k,1);s.add(new Option('за '+MONTHS[m.getMonth()]+' '+m.getFullYear(),String(m.getMonth()+1).padStart(2,'0')+'.'+m.getFullYear()))}s.value=stMonthEnd(d)?s.options[1].value:''}
async function stLoadClients(){try{stMsg('Загружаю клиентов из АБС (ведомость с начала года)…');let x=await api('/api/statements-clients',{groups:v('st_groups').split(/[,;\s]+/).filter(Boolean)});let old=stSel;stClients=x.clients;stSel={};for(const [n,s] of Object.entries(old))stMerge(n,s.accounts,s.daily,s.monthly,s.nopay);stRender();stMsg('Клиентов: '+x.clients.length)}catch(e){stMsg(e.message,'error')}}
async function stSave(){try{let n=v('st_name');let x=await api('/api/statements-template-save',{name:n,clients:stChosen()});stTemplates=x.templates;stFillTemplates(n);stMsg('Шаблон «'+n+'» сохранён','ok')}catch(e){stMsg(e.message,'error')}}
async function stDelete(){let n=v('st_tpl');if(!n||!confirm('Удалить шаблон «'+n+'»?'))return;try{let x=await api('/api/statements-template-delete',{name:n});stTemplates=x.templates;stFillTemplates();stMsg('Шаблон удалён','ok')}catch(e){stMsg(e.message,'error')}}
async function stRun(preview){let p=v('st_printer');try{localStorage.setItem('st_printer',p)}catch(e){}let w=preview?window.open('about:blank'):null;try{stMsg(preview?'Собираю…':'Собираю и печатаю…');let x=await api('/api/statements-run',{date:v('st_date'),clients:stChosen(),printer:p,preview,transfer_groups:v('st_tgroups').split(/[,;\s]+/).filter(Boolean),month:v('st_month')});if(!x.pages){if(w)w.close();stMsg(x.message,'note');return}let t=(preview?'Собрано':'Отправлено на печать')+': '+x.pages+' стр. (клиентов: '+x.clients+'; выписок '+x.statements+(x.monthly?', за месяц '+x.monthly:'')+', платёжек '+(x.payments+x.internal)+')'+(x.notes&&x.notes.length?'. Не напечатано: '+x.notes.join('; '):'');stMsg(t,x.notes&&x.notes.length?'error':'ok');if(x.quiet.length){let d=document.createElement('details'),s=document.createElement('summary');s.textContent='Без движения: '+x.quiet.length;d.append(s,document.createTextNode(x.quiet.join(', ')));d.style.color='#667';document.getElementById('st_result').append(' ',d)}if(w)w.location='/statements-preview.pdf?'+Date.now()}catch(e){if(w)w.close();stMsg(e.message,'error')}}
const TP_CUR=[[417,'KGS'],[840,'USD'],[978,'EUR'],[643,'RUB'],[398,'KZT']],TP_BR=[['FTZ','ФТЗ'],['BF','БФ']];
document.getElementById('tp_branches').innerHTML=TP_BR.map(([k,n])=>'<div class="tp-br"><h2>'+n+'</h2><div class="tp-cash"><div class="tp-ac"><input id="tp_q_'+k+'" placeholder="Кассир: начните вводить фамилию" autocomplete="off" oninput="tpType(\''+k+'\')" onfocus="tpOpenList(\''+k+'\')" onkeydown="if(event.key===\'Enter\'){event.preventDefault();tpFind(\''+k+'\')}"><div id="tp_list_'+k+'" class="tp-list hidden"></div></div><button onclick="tpFind(\''+k+'\')">Найти</button></div><input type="hidden" id="tp_att_'+k+'"><div id="tp_sel_'+k+'" class="tp-sel">— кассир не выбран —</div><div class="tp-curs">'+TP_CUR.map(([c,s])=>'<div id="tp_c_'+k+'_'+c+'"><label><span>'+s+'</span><input id="tp_'+k+'_'+c+'" class="money" inputmode="decimal"><button class="tp-plus" title="Ещё отдельная проводка по '+s+'" onclick="tpAddSum(\''+k+'\','+c+')">+</button></label></div>').join('')+'</div><div id="tp_br_'+k+'" class="note"></div></div>').join('');
const tpCur=id=>(TP_CUR.find(x=>x[0]===id)||[0,id])[1];
// суммы как в АБС: «100 000 000,00» (неразрывный пробел; сами, без toLocaleString — на ПК браузеры разные, 16.10.2026)
function tpFmt(x){let n=Number(x);if(x===''||x==null||!isFinite(n))return x==null?'':String(x);let [a,b]=Math.abs(n).toFixed(2).split('.');return (n<0?'-':'')+a.replace(/\B(?=(\d{3})+(?!\d))/g,' ')+','+b}
// поле суммы: после ввода — тоже «1 500,00»
document.addEventListener('change',e=>{let i=e.target;if(!i.matches||!i.matches('.money'))return;let s=i.value.replace(/[\s ]/g,'').replace(',','.');if(/^\d+(\.\d{1,2})?$/.test(s))i.value=tpFmt(s)});
document.addEventListener('input',e=>{let i=e.target;if(!i.matches||!i.matches('.money'))return;let v=i.value,p=i.selectionStart==null?v.length:i.selectionStart,d=v.slice(0,p).replace(/[^\d,.]/g,'').length,s=v.replace(/[^\d,.]/g,''),k=s.search(/[,.]/),a=(k<0?s:s.slice(0,k)).replace(/^0+(?=\d)/,''),b=k<0?null:s.slice(k+1).replace(/[,.]/g,'').slice(0,2),r=a.replace(/\B(?=(\d{3})+(?!\d))/g,' ')+(b==null?'':','+b);if(r===v)return;i.value=r;let q=0,n=0;while(q<r.length&&n<d){if(r[q]!==' ')n++;q++}i.setSelectionRange(q,q)},true);
function nbRows(list,ok,text,note){return list.map(r=>'<tr'+(ok(r)?'':' class="dup"')+'><td>'+esc(r.label||r.file)+'</td><td>'+(ok(r)?'✔ ':'✖ ')+esc(text(r))+'</td><td>'+esc(note(r)||'')+'</td></tr>').join('')}
function tpMoveTo(id){let dst=document.getElementById(id),src=dst.id==='tab_topup'?document.getElementById('mn_topup_slot'):document.getElementById('tab_topup');while(src.firstChild)dst.appendChild(src.firstChild)}
async function mainInit(){if(isWeekend()&&!window.__mnWeekend){window.__mnWeekend=1;for(const id of ['mn_passive','mn_st'])document.getElementById(id).checked=false;let i=document.getElementById('mn_info');i.className='note';i.textContent='Выходной: Пассив и выписки не делаются (галочки сняты; при необходимости — за пятницу)'}mainNbPlan();stInit();try{await stState()}catch(e){}let s=document.getElementById('mn_st_tpl'),names=Object.keys(stTemplates||{});s.innerHTML='';names.forEach(n=>s.add(new Option(n,n)));let saved='';try{saved=localStorage.getItem('mn_st_tpl')||''}catch(e){}if(names.includes(saved))s.value=saved}
async function mainNbPlan(){let e=document.getElementById('mn_nbkr_plan');e.textContent='смотрю, что не отправлено…';try{await nbPlan();let d=v('nb_daily'),w=document.getElementById('nb_week_on').checked,pi=document.getElementById('nb_plan_info');e.textContent=((d||w)?(d?'дни: '+d:'')+(d&&w?'; ':'')+(w?'неделя '+v('nb_w1')+'–'+v('nb_w2'):''):'всё отправлено')+(pi.className==='error'?' ('+pi.textContent+')':'');return !!(d||w)}catch(err){e.textContent='— '+err.message;return false}}
function mainLog(name,state,text){let tb=document.getElementById('mn_log'),id='mn_row_'+name,r=document.getElementById(id);if(!r){r=tb.insertRow();r.id=id;r.insertCell();r.insertCell();r.insertCell()}r.className=state==='error'?'dup':state==='ok'?'':'rep';r.cells[0].textContent=name;r.cells[1].textContent=state==='ok'?'✔ готово':state==='error'?'✖ ошибка':'…';r.cells[2].textContent=text||''}
function mainOut(id){let e=document.getElementById(id);return {ok:!e.classList.contains('error'),text:e.textContent}}
async function mainRun(auto){if(auto)mnAutoApply(auto.opts);let doP=document.getElementById('mn_passive').checked,doS=document.getElementById('mn_st').checked,doN=document.getElementById('mn_nbkr').checked,tpl=v('mn_st_tpl'),pr=document.getElementById('mn_st_print').checked,info=document.getElementById('mn_info');
let doT=!auto&&tpBody().branches.some(b=>Object.keys(b.amounts).length),doA=document.getElementById('mn_acc').checked,acc=null;info.className='note';
if(!doT&&!doP&&!doS&&!doN&&!doA&&!(auto&&auto.topup))return;if(doA){try{acc=await api('/api/accstmt-state',{})}catch(e){acc={error:e.message}}}if(doS&&!tpl){info.className='error';info.textContent='Выберите шаблон выписок';return}
document.getElementById('mn_log').innerHTML='';let tp=null,tpErr='';if(auto&&auto.topup)mnTopupShow(auto.topup);
if(doT){info.textContent='Проверяю проводки…';await tpPreview();tp=window.__tpPrev;if(!tp){tpErr=document.getElementById('tp_info').textContent||'проводки не прошли проверку'}}
info.textContent='Смотрю, что не отправлено в Нацбанк…';let nbHas=doN?await mainNbPlan():false;info.textContent='';
let K={ok:'о/к',ks:'к/с'}[v('tp_kind')];
if(!auto&&!confirm('Создать:\n\n'+(doT?(tp?'• Пополнение '+K+': '+tp.n+' пров. датой '+tp.day+(tp.reps?' (из них ПОВТОРНЫХ: '+tp.reps+')':'')+' — провести и напечатать ордера\n':'• Пополнение — НЕ будет проведено: '+tpErr+'\n'):'')+(doP?'• Пассив за '+workday()+'\n':'')+(doS?'• Выписки за '+workday()+' «'+tpl+'»'+(pr?' — на печать':'')+'\n':'')+(doN?'• РБО: '+(nbHas?document.getElementById('mn_nbkr_plan').textContent+' — сформировать, подписать и ОТПРАВИТЬ':'всё отправлено')+'\n':'')+(doA?'• Выписка доходов (60901) за '+(acc.day||'?')+' → '+(acc.folder||'ALL')+(acc.exists?' (файл уже есть — заменится)':'')+'\n':'')+(tp?'\nПроводки появятся в АБС сразу; удалить их будет нельзя.':'')))return;
try{localStorage.setItem('mn_st_tpl',tpl)}catch(e){}
if(doT){if(!tp)mainLog('Пополнение','error',tpErr);else{mainLog('Пополнение','run','введите логин и пароль АБС…');let p=document.getElementById('tp_printer');window.__tpRun={pr:tp,printer:p?p.value:'',doPrint:!!(document.getElementById('tp_print')||{}).checked};let saved='';try{saved=localStorage.getItem('tp_login')||''}catch(e){}document.getElementById('tp_lg').value=saved;document.getElementById('tp_pw').value='';document.getElementById('tp_login_msg').textContent=tp.n+' пров. датой '+tp.day;document.getElementById('tp_login_box').classList.remove('hidden');document.getElementById(saved?'tp_pw':'tp_lg').focus();
await new Promise(r=>window.__tpWait=r);let o=mainOut('tp_info');mainLog('Пополнение',o.ok?'ok':'error',o.text)}}
if(doP){mainLog('Пассив','run','формирую…');try{document.getElementById('passive_date').value=auto?auto.day:workday();await psInit();await runPassive(false,false,document.getElementById('mn_passive_print').checked?v('passive_printer'):'');let o=mainOut('passive_result');mainLog('Пассив',o.ok&&!/Отменено/.test(o.text)?'ok':'error',o.text)}catch(e){mainLog('Пассив','error',e.message)}}
if(doS){mainLog('Выписки','run','собираю'+(pr?' и печатаю':'')+'…');try{if(!stClients.length)await stLoadClients();document.getElementById('st_tpl').value=tpl;stPickTemplate();document.getElementById('st_date').value=auto?auto.day:workday();stDateChanged();await stRun(!pr);let o=mainOut('st_result');mainLog('Выписки',o.ok?'ok':'error',o.text)}catch(e){mainLog('Выписки','error',e.message)}}
if(doN){if(!nbHas)mainLog('РБО','ok','всё уже отправлено');else{mainLog('РБО','run','формирую, подписываю, отправляю…');try{await nbAuto(true);let o=mainOut('nb_auto_info');mainLog('РБО',o.ok?'ok':'error',o.text)}catch(e){mainLog('РБО','error',e.message)}}}
if(doA){if(acc.error)mainLog('Выписка доходов','error',acc.error);else{mainLog('Выписка доходов','run','скачиваю за '+acc.day+'…');try{let r=await api('/api/accstmt-run',{date:acc.day});mainLog('Выписка доходов','ok',r.name+' — проводок: '+r.moves+(r.replaced?' (заменён)':''))}catch(e){mainLog('Выписка доходов','error',e.message)}}}
info.className='ok';info.textContent='Готово'}
// «После перехода дня» (16.10.2026): раз в минуту — опердень АБС новым входом; другой две проверки подряд — «Создать отчёты»
// без вопросов и без пополнения, ОДИН раз: отметка стирается ДО запуска (повторного запуска/петли нет). Настройка — в localStorage
function mnAutoInfo(t,c='note'){let e=document.getElementById('mn_auto_info');e.className=c;e.textContent=t;try{localStorage.setItem('mn_auto_msg',JSON.stringify([t,c]))}catch(err){}}
const hm=()=>new Date().toTimeString().slice(0,5);
const MN_OPTS=['mn_passive','mn_passive_print','mn_st','mn_st_print','mn_nbkr','mn_acc'];
function mnTopupShow(t){if(t.kind)document.getElementById('tp_kind').value=t.kind;if(t.error||!t.results){let m=t.error||'нет ответа';mainLog('Пополнение','error',m);tpInfo(m,'error');return}tpShowResults(t,t.printer||'');let ok=t.results.filter(r=>r.ok).length,bad=t.results.find(r=>r.error);mainLog('Пополнение',bad?'error':'ok','проведено датой '+t.day+': '+ok+' пров.'+(bad?' Остановлено: '+bad.error:''))}
function mnAutoOpts(){let o={tpl:v('mn_st_tpl')};for(const k of MN_OPTS)o[k]=document.getElementById(k).checked;return o}
function mnAutoApply(o){for(const k of MN_OPTS)document.getElementById(k).checked=!!o[k];let s=document.getElementById('mn_st_tpl');if(o.tpl&&![...s.options].some(x=>x.value===o.tpl))s.add(new Option(o.tpl,o.tpl));s.value=o.tpl}
function mnAutoList(o){return (o.mn_passive?'• Пассив'+(o.mn_passive_print?' — на печать':'')+'\n':'')+(o.mn_st?'• Выписки «'+o.tpl+'»'+(o.mn_st_print?' — на печать':'')+'\n':'')+(o.mn_nbkr?'• РБО — сформировать, подписать и ОТПРАВИТЬ\n':'')+(o.mn_acc?'• Выписка доходов в ALL\n':'')}
async function mnAutoToggle(){window.__mnTog=1;try{await mnAutoToggle2()}finally{window.__mnTog=0}}
async function mnAutoToggle2(){let b=document.getElementById('mn_auto');if(!b.checked){try{await api('/api/mn-auto',{action:'off'});mnAutoInfo('Выключено')}catch(e){b.checked=true;mnAutoInfo(e.message,'error')}return}
let o=mnAutoOpts(),hasT=tpBody().branches.some(r=>Object.keys(r.amounts).length);if(!o.mn_passive&&!o.mn_st&&!o.mn_nbkr&&!o.mn_acc&&!hasT){b.checked=false;mnAutoInfo('Сначала отметьте выше, что делать','error');return}if(o.mn_st&&!o.tpl){b.checked=false;mnAutoInfo('Выберите шаблон выписок','error');return}
mnAutoInfo('Смотрю опердень АБС…');let x;try{x=await api('/api/opday-check',{})}catch(e){b.checked=false;mnAutoInfo(e.message,'error');return}
let was=stDate(x.day)>stDate(x.today),pr=null,K={ok:'о/к',ks:'к/с'}[v('tp_kind')];
if(hasT){if(was){b.checked=false;mnAutoInfo('Переход дня уже был (опердень '+x.day+') — пополнение проведите сейчас кнопкой «Создать отчёты» или на вкладке пополнения','error');return}mnAutoInfo('Проверяю пополнение в АБС…');await tpPreview();pr=window.__tpPrev;if(!pr){b.checked=false;mnAutoInfo('Пополнение не прошло проверку: '+document.getElementById('tp_info').textContent,'error');return}}
if(!confirm('После перехода дня в АБС (сейчас опердень '+x.day+') — само, без вопросов, ОДИН раз'+(pr?'':', за '+x.day)+':\n\n'+(pr?'• Пополнение '+K+': '+pr.n+' пров. — провести под вашим логином датой НОВОГО опердня'+(document.getElementById('tp_print').checked?' и напечатать ордера':'')+'\n':'')+(mnAutoList(o)?(pr?'• отчёты за '+x.day+':\n':'')+mnAutoList(o):'')+'\nПроверять начнёт в 17:00 (по часам этого компьютера). '+(pr?'Сейчас спрошу ваш логин и пароль АБС: пароль хранится только в памяти приложения до проведения, на диск не пишется. Если приложение закроется или компьютер перезагрузится — пополнение НЕ проведётся (сообщу). Проводки появятся в АБС после перехода; удалить их будет нельзя.':'Пополнение филиалов само не проводится (впишите суммы ДО включения галочки — тогда проведёт).')+' Пока галочка включена, приложение не закроется: страницу можно закрыть — после перехода оно откроет её само. Компьютер можно заблокировать, но не в сон.'+(was?'\n\nВНИМАНИЕ: переход уже был (опердень '+x.day+' позже сегодняшнего '+x.today+') — сработает только после СЛЕДУЮЩЕГО перехода. Отчёты за сегодня — кнопкой «Создать отчёты».':''))){b.checked=false;mnAutoInfo('');return}
if(pr){let p=document.getElementById('tp_printer'),saved='';window.__tpLater=null;window.__tpRun={pr,printer:p?p.value:'',doPrint:document.getElementById('tp_print').checked,later:x.day};try{saved=localStorage.getItem('tp_login')||''}catch(e){}document.getElementById('tp_lg').value=saved;document.getElementById('tp_pw').value='';document.getElementById('tp_login_msg').textContent='Пополнение '+pr.n+' пров. — проведу после перехода дня';document.getElementById('tp_login_box').classList.remove('hidden');document.getElementById(saved?'tp_pw':'tp_lg').focus();
await new Promise(r=>window.__tpWait=r);let L=window.__tpLater;window.__tpLater=null;if(!L||L.error){b.checked=false;mnAutoInfo(L?L.error:'Отменено — галочка не включена','error');return}}
let t='Жду перехода дня: опердень '+x.day+(new Date().getHours()<17?'. Проверять начну в 17:00':', проверю через минуту')+(pr?'. Пополнение '+K+' ('+pr.n+' пров.) проведу после перехода':'');try{await api('/api/mn-auto',{action:'on',base:x.day,opts:o,topup:pr?pr.n:0,msg:t});mnAutoInfo(t)}catch(e){b.checked=false;mnAutoInfo(e.message,'error');api('/api/mn-auto',{action:'off'}).catch(()=>{})}}
function mnAutoShow(m){if(!m||window.__mnBusy||window.__mnTog)return;document.getElementById('mn_auto').checked=m.on;if(m.on&&m.msg)mnAutoInfo(m.msg[0],m.msg[1]);if(m.fire)mnAutoFire()}
async function mnAutoFire(){if(window.__mnBusy)return;window.__mnBusy=1;let f=null;try{await new Promise(r=>setTimeout(r,5000));f=(await api('/api/mn-auto',{action:'claim'})).fire}catch(e){}if(!f){window.__mnBusy=0;return}
document.getElementById('mn_auto').checked=false;mnAutoInfo('Переход дня '+f.day+' → '+f.new+' — в '+hm()+' создаю отчёты (результат ниже)…','ok');
try{showTab('main');await mainInit();await mainRun({day:f.day,opts:f.opts,topup:f.topup});mnAutoInfo('Сработало после перехода '+f.day+' → '+f.new+' в '+hm()+' (результат ниже). Галочка снята — на следующий день включите снова','ok')}
catch(e){mnAutoInfo('После перехода '+f.day+' → '+f.new+' в '+hm()+': '+e.message,'error')}finally{window.__mnBusy=0}}
(()=>{let m=null;try{m=JSON.parse(localStorage.getItem('mn_auto_msg')||'null')}catch(e){}if(m)mnAutoInfo(m[0],m[1]);
let a=null;try{a=JSON.parse(localStorage.getItem('mn_auto')||'null');localStorage.removeItem('mn_auto')}catch(e){}if(a&&a.base)api('/api/mn-auto',{action:'on',base:a.base,opts:a.opts,msg:'Жду перехода дня: опердень '+a.base}).catch(()=>{})})();async function nbWaitJob(id,e,what,limit){let t0=Date.now(),lost=0;what=what||'подписывает и отправляет';for(;;){await new Promise(r=>setTimeout(r,3000));if(limit&&Date.now()-t0>limit)throw Error('ПК подписи не ответил за '+Math.round(limit/60000)+' мин');let s;try{s=await api('/api/nbkr-job',{id})}catch(err){continue}
let w=s.worker,on=w&&w.age<60&&!w.nokey,who=w?w.computer:'';if(s.state==='done')return s.result;if(s.state==='lost'){if(++lost>=20)throw Error('Задание пропало из папки — проверьте «Статусы на портале»');continue}lost=0;
let min=Math.floor((Date.now()-t0)/60000);e.className='note';e.textContent=(s.state==='working'?'ПК подписи '+who+' '+what+'…':on?'Отправлено заданием ПК подписи '+who+' — сейчас возьмёт…':'Задание ждёт ПК подписи'+(who?' '+who:'')+(w&&w.age<60&&w.nokey?': он на связи, но не видит флешку с ключом — вставьте флешку.':': он не на связи (выключен, спит или приложение не запущено).')+' Можно закрыть страницу — задание выполнится, когда он появится.')+(min?' ('+min+' мин)':'')}}
async function nbAuto(quiet){let daily=v('nb_daily').split(/[ ,;]+/).filter(Boolean),week=document.getElementById('nb_week_on').checked?[v('nb_w1'),v('nb_w2')]:null,e=document.getElementById('nb_auto_info');
if(!daily.length&&!week){e.className='error';e.textContent='Укажите даты или неделю — отправляются только отчёты за них';return}
if(!quiet&&!confirm('Сформировать в АБС, подписать и отправить на портал Нацбанка?\n\nЕжедневные: '+(daily.join(', ')||'нет')+'\nЕженедельные: '+(week?week.join(' – '):'нет')+'\n\nПодписываются и отправляются только отчёты за эти даты. Уже отправленные — не повторно'+(document.getElementById('nb_force').checked?'\n\nВНИМАНИЕ: «Сформировать заново» — уже отправленные будут сформированы и отправлены ПОВТОРНО':'')))return;
e.className='note';e.textContent='Формирую, подписываю (пароль флешки — из .env), отправляю и жду статусы… до нескольких минут';document.getElementById('nb_auto_result').innerHTML='';
try{let x=await api('/api/nbkr-auto',{daily,week,force:document.getElementById('nb_force').checked});document.getElementById('nb_force').checked=false;if(x.job){let r=await nbWaitJob(x.job,e);x.signed=r.signed||[];x.sent=r.sent||[];if(r.error){x.signed.push({file:'ПК подписи '+(r.computer||''),error:r.error})}if(r.note)x.note=r.note}let h='<table class="tp">';
if(x.generated.length)h+='<tr><th colspan="3">Сформировано в АБС</th></tr>'+nbRows(x.generated,r=>r.ok,r=>r.ok?r.file:r.error,r=>r.note);
if(x.signed.length)h+='<tr><th colspan="3">Подпись</th></tr>'+nbRows(x.signed,r=>r.ok,r=>r.ok?'подписан':r.error,r=>'');
if(x.sent.length)h+='<tr><th colspan="3">Портал</th></tr>'+nbRows(x.sent,r=>r.ok,r=>r.status,r=>r.details||(r.archived?'в архиве: '+r.archived:''));if(x.note)h+='<tr><td colspan="3">'+esc(x.note)+'</td></tr>';
document.getElementById('nb_auto_result').innerHTML=h+'</table>';let bad=[...x.generated,...x.signed,...x.sent].filter(r=>!r.ok).length;
e.className=bad?'error':'ok';e.textContent=bad?'Есть ошибки: '+bad+' — см. таблицу':'Готово: всё импортировано и разложено по архиву'}catch(err){e.className='error';e.textContent=err.message}
nbLoad();nbReady();nbPlan()}
async function nbReady(){try{let x=await api('/api/nbkr-ready');document.getElementById('nb_ready').innerHTML=x.files.length?'<table class="tp"><tr><th></th><th>Подписанный файл</th><th>Подписан</th></tr>'+x.files.map(r=>'<tr><td><input type="checkbox" class="nb_send_chk" value="'+esc(r.name)+'"></td><td>'+esc(r.name)+'</td><td>'+esc(r.time)+'</td></tr>').join('')+'</table>':'<p class="note">Подписанных файлов к отправке нет.</p>'}catch(e){document.getElementById('nb_ready').innerHTML='<p class="error">'+esc(e.message)+'</p>'}}
async function nbSend(){let files=[...document.querySelectorAll('.nb_send_chk:checked')].map(c=>c.value),e=document.getElementById('nb_send_info');if(!files.length){e.className='error';e.textContent='Отметьте файлы для отправки';return}
if(!confirm('Отправить на портал Нацбанка '+files.length+' файл(ов)?\n\n'+files.join('\n')))return;
e.className='note';e.textContent='Отправляю и жду статусы (до 2 минут)…';document.getElementById('nb_send_result').innerHTML='';
try{let x=await api('/api/nbkr-send',{files});if(x.job){let r=await nbWaitJob(x.job,e,'отправляет');if(r.error)throw Error(r.error);x.results=[...(r.signed||[]).filter(s=>!s.ok).map(s=>({file:s.file,error:1,status:s.error})),...(r.sent||[])]}let bad=x.results.filter(r=>!r.ok).length;
document.getElementById('nb_send_result').innerHTML='<table class="tp"><tr><th>Файл</th><th>Статус</th><th>Подробности</th></tr>'+x.results.map(r=>'<tr'+(r.error?' class="dup"':'')+'><td>'+esc(r.file)+'</td><td>'+(r.ok?'✔ ':r.error?'✖ ':'')+esc(r.status)+'</td><td>'+esc(r.details||(r.archived?'в архиве: '+r.archived:''))+'</td></tr>').join('')+'</table>';
e.className=bad?'error':'ok';e.textContent=bad?'Не импортировано: '+bad:'Все файлы импортированы и перенесены в архив';nbReady();nbLoad();nbPlan()}catch(err){e.className='error';e.textContent=err.message}}
async function nbUploads(){let e=document.getElementById('nb_up_info');e.className='note';e.textContent='Вхожу на портал…';try{let x=await api('/api/nbkr-portal-uploads');if(x.job){x=await nbWaitJob(x.job,e,'смотрит портал');e.className='note';if(x.error)throw Error(x.error)}let miss=x.rows.filter(r=>r.archived==='НЕТ').length;e.className=miss?'error':'note';e.textContent='Загрузок за неделю: '+x.rows.length+(miss?' — импортированных НЕТ в архиве: '+miss+' (нажмите «Сформировать, подписать и отправить» с пустыми датами — перенесёт без повторной отправки, если файл ещё в папке программы)':'');document.getElementById('nb_uploads').innerHTML='<table class="tp"><tr><th>Файл</th><th>Статус</th><th>Время</th><th>Кто</th><th>В архиве</th></tr>'+x.rows.map(r=>'<tr'+(r.ok?'':' class="dup"')+'><td>'+esc(r.file)+'</td><td>'+esc(r.status)+'</td><td>'+esc(r.time)+'</td><td>'+esc(r.user)+'</td><td'+(r.archived==='НЕТ'?' class="error"':'')+'>'+esc(r.archived)+'</td></tr>').join('')+'</table>'+(x.not_sent.length?'<p class="error"><b>В архиве, но не импортировано на портале (за неделю): '+x.not_sent.length+'</b></p><table class="tp"><tr><th>Файл</th><th>На портале</th><th>Папка архива</th></tr>'+x.not_sent.map(r=>'<tr class="dup"><td>'+esc(r.file)+'</td><td>'+esc(r.portal)+'</td><td>'+esc(r.folder)+'</td></tr>').join('')+'</table>':'<p class="ok">Всё из архива за неделю импортировано на портале.</p>');if(x.not_sent.length){e.className='error';e.textContent+=' — в архиве есть неимпортированные: '+x.not_sent.length}}catch(err){e.className='error';e.textContent=err.message}}
async function nbCapture(){let e=document.getElementById('nb_cap');e.className='note';e.textContent='Снимаю…';try{let x=await api('/api/nbkr-portal-capture');e.className='ok';e.textContent='Готово ('+x.note+'): файлов '+x.saved+' → '+x.folder}catch(err){e.className='error';e.textContent=err.message}}
function nbInfo(t,c='note'){let e=document.getElementById('nb_info');e.className=c;e.textContent=t}
function nbInit(){nbReady();nbLoad();nbPlan()}
function nbPcShow(x){let w=x.worker,pc=document.getElementById('nb_pc');pc.className=x.sign_pc||(w&&w.age<60&&!w.nokey)?'ok':'error';pc.textContent=x.sign_pc?'Этот компьютер — ПК подписи (флешка): подписывает и отправляет здесь, а также задания с других компьютеров.':w&&w.age<60&&w.nokey?'ПК подписи '+w.computer+' на связи, но не видит флешку с ключом — вставьте флешку в '+w.computer+' (через 30 с подхватит сам). Отчёты сформируются, подпись и отправка — когда флешка появится.':w&&w.age<60?'Подпись и отправка — заданием на ПК подписи '+w.computer+' (на связи).':'ПК подписи не на связи'+(w?' ('+w.computer+', последний раз '+Math.round(w.age/60)+' мин назад)':'')+' — отчёты сформируются, а подпись и отправка выполнятся, когда он появится.';pc.textContent+=' (проверено в '+new Date().toLocaleTimeString('ru-RU')+')'}async function nbPc(){let pc=document.getElementById('nb_pc');pc.className='note';pc.textContent='Проверяю…';try{nbPcShow(await api('/api/nbkr-pc'))}catch(e){pc.className='error';pc.textContent=e.message}}function nbPlanSet(x){document.getElementById('nb_daily').value=x.daily.join(', ');let on=!!x.week;document.getElementById('nb_week_on').checked=on;document.getElementById('nb_w1').value=on?x.week[0]:'';document.getElementById('nb_w2').value=on?x.week[1]:''}
async function nbPlan(){let pi=document.getElementById('nb_plan_info');pi.className='note';pi.textContent='';try{let x=await api('/api/nbkr-plan');nbPcShow(x);document.getElementById('nb_opday').textContent=x.opday;nbPlanSet(x);
let w=x.worker,why=x.portal_error||'';if(x.job){if(!(w&&w.age<60&&!w.nokey))why='ПК подписи'+(w?' '+w.computer:'')+(w&&w.age<60?' не видит флешку':' не на связи');else{pi.textContent='Сверяю с порталом Нацбанка…';try{let r=await nbWaitJob(x.job,pi,'сверяет с порталом',180000);if(r.error)throw Error(r.error);if(!Array.isArray(r.daily))throw Error('ПК подписи ещё на старой версии');x=r;nbPlanSet(x)}catch(err){why=err.message}}}
if(x.source!=='portal'){pi.className='error';pi.textContent='Портал НЕ проверен ('+why+') — список по архиву, он может ошибаться. Проверьте позже кнопкой «Статусы на портале».';return}
let na=x.not_archived||[];pi.className=na.length?'error':'ok';pi.textContent='Сверено с порталом: '+(x.daily.length||x.week?'не импортировано — даты ниже':'всё импортировано (каждый раздел)')+((x.fetched||[]).length?'. Скачано с портала в архив: '+x.fetched.join(', '):'')+(na.length?'. Принято порталом, но НЕ скачалось в архив: '+na.join(', '):'')}catch(e){document.getElementById('nb_opday').textContent='не получен: '+e.message}}
async function nbGenerate(){let daily=v('nb_daily').split(/[ ,;]+/).filter(Boolean),week=document.getElementById('nb_week_on').checked?[v('nb_w1'),v('nb_w2')]:null,e=document.getElementById('nb_gen_info');if(!daily.length&&!week){e.className='error';e.textContent='Укажите даты или неделю';return}e.className='note';e.textContent='Формирую в АБС…';document.getElementById('nb_gen_result').innerHTML='';try{let x=await api('/api/nbkr-generate',{daily,week});let bad=x.results.filter(r=>!r.ok).length;document.getElementById('nb_gen_result').innerHTML='<table class="tp">'+x.results.map(r=>'<tr'+(r.ok?'':' class="dup"')+'><td>'+esc(r.label)+'</td><td>'+(r.ok?'✔ '+esc(r.file):'✖ '+esc(r.error))+'</td><td>'+esc(r.note||'')+'</td></tr>').join('')+'</table>';e.className=bad?'error':'ok';e.textContent=bad?'Не сформировано: '+bad:'Готово — ниже отметьте и подпишите';nbLoad()}catch(err){e.className='error';e.textContent=err.message}}
async function nbLoad(){try{let x=await api('/api/nbkr-files');
document.getElementById('nb_files').innerHTML=x.files.length?'<table class="tp"><tr><th></th><th>Отчёт</th><th>Время файла</th><th>Подпись</th></tr>'+x.files.map(r=>'<tr><td><input type="checkbox" class="nb_chk" value="'+esc(r.name)+'"'+(r.signed===false?' checked':' disabled')+'></td><td>'+esc(r.name)+'</td><td>'+esc(r.time)+'</td><td>'+(r.signed?'✔ подписан':r.signed===false?'нет':'файл не открывается')+'</td></tr>').join('')+'</table>':'<p class="note">Сформированных отчётов нет — нажмите «Сформировать».</p>';
nbInfo('Папка: '+x.folder)}catch(e){nbInfo(e.message,'error')}}
async function nbSign(){let files=[...document.querySelectorAll('.nb_chk:checked')].map(c=>c.value);if(!files.length){nbInfo('Отметьте отчёты для подписи','error');return}
nbInfo('Подписываю '+files.length+' — введите пароль флешки в окне eToken (оно может открыться за браузером)…');document.getElementById('nb_result').innerHTML='';
try{let x=await api('/api/nbkr-sign',{files});if(x.job){let e=document.getElementById('nb_info'),r=await nbWaitJob(x.job,e,'подписывает и отправляет');if(r.error)throw Error(r.error);let sg=r.signed||[],sn=r.sent||[];document.getElementById('nb_result').innerHTML='<table class="tp">'+nbRows(sg,s=>s.ok,s=>s.ok?'подписан':s.error,s=>'')+nbRows(sn,s=>s.ok,s=>s.status,s=>s.details||(s.archived?'в архиве: '+s.archived:''))+'</table>';let bad=[...sg,...sn].filter(s=>!s.ok).length;nbInfo(r.note||(bad?'Есть ошибки: '+bad+' — см. таблицу':'Подписал и отправил ПК подписи '+(r.computer||'')+': всё импортировано'),bad||r.note?'error':'ok');await nbLoad();return}let bad=x.results.filter(r=>!r.ok).length;
document.getElementById('nb_result').innerHTML='<table class="tp">'+x.results.map(r=>'<tr><td>'+esc(r.file)+'</td><td>'+(r.ok?'✔ подписан':'✖ '+esc(r.error))+'</td></tr>').join('')+'</table>';
nbInfo(bad?'Не подписано: '+bad+'. Подписанные — в '+x.signed_folder:'Готово. Подписанные — в '+x.signed_folder,bad?'error':'ok');await nbLoad();nbReady();if(bad)nbInfo('Не подписано: '+bad,'error')}catch(e){nbInfo(e.message,'error')}}
function kmDef(sr){let d=new Date(),p=n=>String(n).padStart(2,'0');return 'Комиссия за перевод с/р '+(sr||'')+' от '+p(d.getDate())+'/'+p(d.getMonth()+1)+'/'+d.getFullYear()}
function kmKgs(tr){let s=tr.querySelector('.km_sum').value.replace(/[\s ]/g,'').replace(',','.'),r=window.__kmRate,c=tr.querySelector('.km_kgs');c.textContent=(r&&/^\d+(\.\d{1,2})?$/.test(s)&&+s>0)?tpFmt(parseFloat((+s*r).toFixed(2))):''}
const KM_NAMES={};
async function kmName(tr){let a=tr.querySelector('.km_dt').value.replace(/\s/g,''),c=tr.querySelector('.km_nm');c.textContent='';c.style.color='';if(!/^\d{16}$/.test(a))return;
if(!KM_NAMES[a]){c.textContent='…';KM_NAMES[a]=api('/api/komis-account',{account:a}).catch(e=>{delete KM_NAMES[a];return {name:'',error:e.message}})}
let x=await KM_NAMES[a];if(tr.querySelector('.km_dt').value.replace(/\s/g,'')!==a)return;c.textContent=x.name+(x.error?(x.name?' — ':'')+x.error:'');c.style.color=x.error?'#b00020':''}
function kmInfo(t,c='note'){let e=document.getElementById('km_info');e.className=c;e.textContent=t}
function kmClear(){window.__kmPrev=null;document.getElementById('km_result').innerHTML=''}
function kmRow(dt,cm,after,sr){let tr=document.createElement('tr');tr.innerHTML='<td><input class="km_dt" style="width:170px" placeholder="16 цифр"></td><td class="km_nm" style="width:300px;font-size:12px"></td><td><input class="km_sum money" style="width:120px;text-align:right" inputmode="decimal"></td><td class="km_kgs" style="width:120px;text-align:right" title="Рубли × курс RUB из АБС, как считает форма АБС; окончательно — при «Проверить»"></td><td><input class="km_sr" style="width:90px" placeholder="06/1192"></td><td><input class="km_cm" style="width:420px"></td><td style="white-space:nowrap"><button class="tp-small" title="Ещё строка: счёт, № с/р и назначение копируются, сумма — нет"><b>+</b></button> <button class="tp-small" title="Убрать строку">×</button></td>';tr.querySelector('.km_dt').value=dt||'';tr.querySelector('.km_sr').value=sr||'';tr.querySelector('.km_cm').value=cm==null?kmDef(sr):cm;let [p,x]=tr.querySelectorAll('button');p.onclick=()=>{kmClear();kmRow(tr.querySelector('.km_dt').value,tr.querySelector('.km_cm').value,tr,tr.querySelector('.km_sr').value)};x.onclick=()=>{if(document.querySelectorAll('#km_rows .km_dt').length>1){tr.remove();kmClear()}};tr.querySelectorAll('input').forEach(i=>i.oninput=kmClear);tr.querySelector('.km_sum').addEventListener('input',()=>kmKgs(tr));tr.querySelector('.km_dt').addEventListener('input',()=>kmName(tr));tr.querySelector('.km_sr').addEventListener('input',()=>{let c=tr.querySelector('.km_cm');c.value=c.value.replace(/(с\/р)\s*.*?(\s+от\s)/,'$1 '+tr.querySelector('.km_sr').value.trim()+'$2')});kmName(tr);if(after)after.after(tr);else document.getElementById('km_rows').appendChild(tr);(dt?tr.querySelector('.km_sum'):tr.querySelector('.km_dt')).focus()}
function kmBody(){return {rows:[...document.querySelectorAll('#km_rows .km_dt')].map(i=>{let tr=i.closest('tr');return {debit:i.value.trim(),amount:tr.querySelector('.km_sum').value.trim(),comment:tr.querySelector('.km_cm').value}})}}
async function kmInit(){if(!document.querySelector('#km_rows .km_dt'))kmRow('',null);try{let x=await api('/api/komis-day');document.getElementById('km_day').textContent=x.day;document.getElementById('km_rate').textContent='курс RUB '+x.rate;window.__kmRate=x.rate;document.querySelectorAll('#km_rows .km_kgs').forEach(c=>kmKgs(c.closest('tr')))}catch(e){document.getElementById('km_day').textContent='не загрузился'}}
async function kmPreview(){kmClear();try{if([...document.querySelectorAll('#km_rows .km_sr')].some(i=>!i.value.trim()))throw new Error('Введите № с/р в каждой строке');kmInfo('Проверяю в АБС…');let body=kmBody(),x=await api('/api/komis-preview',body);document.getElementById('km_day').textContent=x.day;let reps=x.rows.filter(r=>r.duplicates).length,h='<table class="tp"><tr><th>Дебет (RUB)</th><th>Сумма, руб</th><th>Курс</th><th>Эквивалент, сом</th><th>Кредит (KGS)</th><th>Назначение</th></tr>'+x.rows.map(r=>'<tr'+(r.duplicates?' class="rep" title="Такая же комиссия уже есть в опердне: '+r.duplicates+'"':'')+'><td>'+r.debit+'<br><span class="note">'+esc(r.debit_name)+'</span></td><td class="n">'+tpFmt(r.amount)+'</td><td class="n">'+r.rate+'</td><td class="n">'+tpFmt(r.equivalent)+'</td><td>'+r.credit+'<br><span class="note">'+esc(r.credit_name)+'</span></td><td>'+esc(r.comment)+'</td></tr>').join('')+'</table>';if(reps)h+='<p class="warn">Жёлтые строки: с этого счёта такая же сумма в рублях на 1166060100016294 уже проведена сегодня. Если это не ошибка — отметьте галочку у кнопки «Провести».</p>';h+='<details><summary>Запросы в АБС (для сверки)</summary><textarea readonly style="height:260px">'+esc(x.rows.map(r=>JSON.stringify(r.payload,null,1)).join('\n\n'))+'</textarea></details>';let box=document.getElementById('km_result');box.innerHTML=h;window.__kmPrev={body,signature:x.signature,day:x.day,n:x.rows.length,reps};let p=document.createElement('div');p.className='row';p.style.margin='8px 0';p.innerHTML=(reps?'<label class="warn"><input type="checkbox" id="km_repeat" style="width:auto"> Да, провести ещё раз ('+reps+' пров.)</label>':'')+'<button id="km_go" style="padding:6px 18px;font-size:13px;background:#187342;color:#fff;border:0;border-radius:4px"><b>Провести '+x.rows.length+' пров. датой '+x.day+'</b></button>';box.prepend(p);document.getElementById('km_go').onclick=kmPost;kmInfo('Проверено проводок: '+x.rows.length+'. В АБС пока ничего не отправлялось.','ok')}catch(e){kmInfo(e.message,'error')}}
function kmPost(){let pr=window.__kmPrev;if(!pr)return;if(JSON.stringify(kmBody())!==JSON.stringify(pr.body)){kmClear();kmInfo('Поля поменялись после проверки — нажмите «Проверить» ещё раз','error');return}if(pr.reps&&!document.getElementById('km_repeat').checked){kmInfo('Такие комиссии уже есть в опердне (жёлтые строки). Если это не ошибка — отметьте галочку.','error');return}if(!confirm('Провести в АБС '+pr.n+' проводок комиссии датой '+pr.day+'?'+(pr.reps?'\nИз них ПОВТОРНЫХ: '+pr.reps:'')+'\n\nПроводки появятся в балансе сразу; удалить их будет нельзя.'))return;window.__kmRun=pr;let saved='';try{saved=localStorage.getItem('tp_login')||''}catch(e){}document.getElementById('km_lg').value=saved;document.getElementById('km_pw').value='';document.getElementById('km_login_msg').textContent=pr.n+' пров. датой '+pr.day;document.getElementById('km_login_box').classList.remove('hidden');document.getElementById(saved?'km_pw':'km_lg').focus()}
function kmLoginCancel(){document.getElementById('km_pw').value='';window.__kmRun=null;document.getElementById('km_login_box').classList.add('hidden');kmInfo('Отменено, ничего не проведено','error')}
async function kmPostWithLogin(ev){ev.preventDefault();let pr=window.__kmRun,pw=document.getElementById('km_pw'),login=v('km_lg'),password=pw.value;pw.value='';document.getElementById('km_login_box').classList.add('hidden');window.__kmRun=null;if(!pr)return;try{localStorage.setItem('tp_login',login)}catch(e){}let go=document.getElementById('km_go');go.disabled=true;go.textContent='Провожу…';kmInfo('Вход под '+login+' и проведение по одной, не закрывайте страницу…');try{let x=await api('/api/komis-post',{...pr.body,signature:pr.signature,login,password,repeat:!!pr.reps});window.__kmPrev=null;let ok=x.results.filter(r=>r.ok),bad=x.results.find(r=>r.error);document.getElementById('km_result').innerHTML='<h2>Результат ('+x.day+')</h2><table class="tp"><tr><th>Дебет</th><th>Сумма, руб</th><th>Эквивалент, сом</th><th>№ проводки</th><th>№ док.</th><th>Исполнитель</th><th>Итог</th></tr>'+x.results.map(r=>'<tr'+(r.error?' class="dup"':'')+'><td>'+r.debit+'</td><td class="n">'+tpFmt(r.amount)+'</td><td class="n">'+tpFmt(r.equivalent)+'</td><td>'+(r.position||'')+'</td><td>'+esc(r.document||'')+'</td><td>'+esc(r.user||'')+'</td><td>'+(r.ok?'<span class="ok">проведена, сверена</span>':'<span class="error">'+esc(r.error)+'</span>')+'</td></tr>').join('')+'</table>';kmInfo(bad?'Проведено: '+ok.length+'. Остановлено на ошибке — остальные не проводились.':'Проведено и сверено: '+ok.length+'.',bad?'error':'ok')}catch(e){kmInfo(e.message,'error');go.disabled=false;go.textContent='Провести ещё раз (вход)'}finally{password=''}}
function tpInfo(t,c='note'){let e=document.getElementById('tp_info');e.className=c;e.textContent=t}
function tpSetDay(d){if(d)document.getElementById('tp_day').textContent=d}
async function tpDayLoad(){try{let x=await api('/api/topup-day');tpSetDay(x.day)}catch(e){document.getElementById('tp_day').textContent='не загрузился'}}
document.getElementById('tp_branches').addEventListener('input',ev=>{if(ev.target.id.startsWith('tp_q_'))return;let p=document.getElementById('tp_post');if(p){p.remove();window.__tpPrev=null;tpInfo('Поля поменялись — нажмите «Проверить» ещё раз')}});
function tpClear(){window.__tpPrev=null;document.getElementById('tp_result').innerHTML='';for(const [k] of TP_BR)document.getElementById('tp_br_'+k).innerHTML='';tpInfo('')}
function tpKindChanged(){tpClear();document.getElementById('tp_kind_box').classList.toggle('ks',v('tp_kind')==='ks')}
window.__tpFound={};window.__tpExtra={};window.__tpTimer={};window.__tpSavedAll={};
function tpSaved(k){return window.__tpSavedAll[k]||[]}
async function tpSavedLoad(){try{let x=await api('/api/topup-saved');window.__tpSavedAll=x.saved;for(const [k] of TP_BR){try{localStorage.removeItem('tp_cash_'+k);localStorage.removeItem('tp_att_'+k)}catch(e){}let last=tpSaved(k)[0];if(last&&!v('tp_att_'+k))tpShowSel(k,last[0],last[1])}}catch(e){}}
function tpShowSel(k,id,text){document.getElementById('tp_att_'+k).value=id||'';let s=document.getElementById('tp_sel_'+k);s.textContent=id?text:'— кассир не выбран —';s.classList.toggle('on',!!id)}
function tpPick(k,id,text){let changed=v('tp_att_'+k)!==id;tpShowSel(k,id,text);document.getElementById('tp_q_'+k).value='';document.getElementById('tp_list_'+k).classList.add('hidden');if(changed)document.getElementById('tp_att_'+k).dispatchEvent(new Event('input',{bubbles:true}))}
function tpRenderList(k){let box=document.getElementById('tp_list_'+k),found=window.__tpFound[k],seen=new Set(),h='',group=(title,items)=>{items=items.filter(x=>!seen.has(x[0]));items.forEach(x=>seen.add(x[0]));if(!items.length)return;h+='<div class="tp-lh">'+title+'</div>'+items.map(x=>'<div class="tp-li" data-id="'+esc(x[0])+'">'+esc(x[1])+'</div>').join('')};if(found)group(found.length?'Найдено':'Никого не нашлось',found);group('Кассир филиала',window.__tpExtra[k]||[]);group('Ранее выбранные',tpSaved(k));if(found&&!found.length&&!h)h='<div class="tp-lh">Никого не нашлось</div>';box.innerHTML=h;box.querySelectorAll('.tp-li').forEach(el=>el.onmousedown=e=>{e.preventDefault();tpPick(k,el.dataset.id,el.textContent)});box.classList.toggle('hidden',!h)}
function tpOpenList(k){if(!v('tp_q_'+k))window.__tpFound[k]=null;tpRenderList(k)}
function tpType(k){clearTimeout(window.__tpTimer[k]);let t=v('tp_q_'+k);if(t.length<3){window.__tpFound[k]=null;tpRenderList(k);return}window.__tpTimer[k]=setTimeout(()=>tpFind(k),400)}
for(const [k] of TP_BR){document.getElementById('tp_q_'+k).addEventListener('blur',()=>setTimeout(()=>document.getElementById('tp_list_'+k).classList.add('hidden'),150))}
function tpAddCashier(k,id,text){let x=window.__tpExtra[k]=window.__tpExtra[k]||[];if(!x.some(c=>c[0]===id))x.push([id,text])}
async function tpFind(k){let t=v('tp_q_'+k);if(t.length<2){tpRenderList(k);return}try{let x=await api('/api/topup-cashiers',{surname:t});if(v('tp_q_'+k)!==t)return;window.__tpFound[k]=x.cashiers.map(c=>[c.id,c.name+(c.birth?', '+c.birth:'')+' (код '+c.id+')']);tpRenderList(k)}catch(e){tpInfo(e.message,'error')}}
function tpSums(k,c){return[...document.getElementById('tp_c_'+k+'_'+c).querySelectorAll('input.money')].map(e=>e.value.trim()).filter(x=>x)}
function tpAddSum(k,c){let s=tpCur(c),d=document.createElement('label');d.className='tp-x';d.innerHTML='<span>'+s+' +</span><input class="money" inputmode="decimal" title="Отдельная проводка '+s+'"><button class="tp-plus" title="Убрать эту сумму" onclick="tpDelSum(this)">×</button>';document.getElementById('tp_c_'+k+'_'+c).appendChild(d);d.querySelector('input').focus()}
function tpDelSum(b){let p=document.getElementById('tp_branches');b.parentNode.remove();p.dispatchEvent(new Event('input',{bubbles:true}))}
function tpBody(){return{kind:v('tp_kind'),branches:TP_BR.map(([k,n])=>{let amounts={};for(const [c] of TP_CUR){let x=tpSums(k,c);if(x.length)amounts[c]=x.length>1?x:x[0]}return{branch:n,attorney:v('tp_att_'+k),amounts}})}}
async function tpBranch(){tpClear();try{tpInfo('Смотрю опердневник…');let x=await api('/api/topup-branch',{kind:v('tp_kind')});window.__tpBranch=x.branches;let op=v('tp_kind')==='ok'?'о/к':'к/с';for(const [k,n] of TP_BR){let b=x.branches[n],ok=v('tp_kind')==='ok',line=s=>'<div>'+s+'</div>',fil=b.postings.map(p=>line(p.time+' '+tpCur(p.currency)+' <b>'+tpFmt(p.amount)+'</b>'+(p.attorney_name?' (кассир '+esc(p.attorney_name)+')':''))).join(''),go=b.head.map(p=>line(p.time+' '+tpCur(p.currency)+' <b>'+tpFmt(p.amount)+'</b> ('+esc(p.user)+')')).join('');let left='<div><b>Провёл ГО «'+op+' '+n+'»</b>'+(go||line('пока ничего'))+'</div>',right='<div><b>Провёл филиал'+(ok?' (после ГО)':'')+'</b>'+(fil||line(ok?'филиал проводит о/к после ГО — суммы берите из распоряжения':'пока ничего'))+(!ok&&fil?'<button class="tp-small" onclick="tpTake(\''+k+'\')">Взять эти суммы</button>':'')+'</div>';document.getElementById('tp_br_'+k).innerHTML='<div class="tp-done">'+left+right+'</div>';for(const p of b.postings)if(p.attorney_id&&p.attorney_name)tpAddCashier(k,String(p.attorney_id),p.attorney_name+' (код '+p.attorney_id+', кассир филиала)')}tpSetDay(x.day);tpInfo('')}catch(e){tpInfo(e.message,'error')}}
function tpTake(k){let n=(TP_BR.find(x=>x[0]===k)||[])[1],sums={};for(const p of ((window.__tpBranch||{})[n]||{}).postings||[]){let q=sums[p.currency],a=p.at||'',b=q?q.at||'':'';if(!q||a>b||a===b&&(Number(p.position)||0)>(Number(q.position)||0))sums[p.currency]=p}for(const [c] of TP_CUR){document.getElementById('tp_c_'+k+'_'+c).querySelectorAll('.tp-x').forEach(e=>e.remove());document.getElementById('tp_'+k+'_'+c).value=sums[c]?tpFmt(sums[c].amount):''}tpInfo(n+': взяты последние проводки филиала по каждой валюте. Кассира выберите сами.')}
async function tpPreview(){let box=document.getElementById('tp_result');box.innerHTML='';try{tpInfo('Проверяю в АБС…');let x=await api('/api/topup-preview',tpBody());let dup=x.rows.some(r=>r.duplicates);tpSetDay(x.day);let h='';h+='<table class="tp"><tr><th>Филиал</th><th>Кассир</th><th>Валюта</th><th>Сумма</th><th>Эквивалент, сом</th><th>Дебет</th><th>Кредит</th><th>Назначение</th><th>Символ</th></tr>'+x.rows.map(r=>'<tr'+(r.duplicates?' class="rep" title="Такая же проводка уже есть в опердне: '+r.duplicates+'"':'')+'><td>'+esc(r.branch)+'</td><td>'+esc(r.attorney)+'</td><td>'+r.currency+'</td><td class="n">'+tpFmt(r.amount)+'</td><td class="n">'+tpFmt(r.equivalent)+(r.currency!=='KGS'?' <span class="note">(курс '+r.rate+')</span>':'')+'</td><td>'+r.debit+'<br><span class="note">'+esc(r.debit_name)+'</span></td><td>'+r.credit+'<br><span class="note">'+esc(r.credit_name)+'</span></td><td>'+esc(r.comment)+'</td><td>'+r.cash_symbol+'</td></tr>').join('')+'</table>';if(dup)h+='<p class="warn">Жёлтые строки: такая же проводка (те же счета, валюта и сумма) уже есть в опердне — '+x.rows.filter(r=>r.duplicates).map(r=>esc(r.branch)+' '+r.currency+' '+tpFmt(r.amount)+' — уже '+r.duplicates).join('; ')+'. Если это повторное пополнение, отметьте галочку у кнопки «Провести».</p>';h+='<details><summary>Запросы в АБС (для сверки)</summary><textarea readonly style="height:260px">'+esc(x.rows.map(r=>JSON.stringify(r.payload,null,1)).join('\n\n'))+'</textarea></details>';box.innerHTML=h;tpInfo('Проверено проводок: '+x.rows.length+'. В АБС пока ничего не отправлялось.','ok');tpPostPanel(x)}catch(e){tpInfo(e.message,'error')}}
function tpPostPanel(x){let reps=x.rows.filter(r=>r.duplicates).length;window.__tpPrev={body:tpBody(),signature:x.signature,day:x.day,n:x.rows.length,reps};let saved=null;try{saved=localStorage.getItem('tp_printer')}catch(e){}let p=document.createElement('div');p.id='tp_post';p.className='row';p.style.margin='8px 0';p.innerHTML=(reps?'<label class="warn"><input type="checkbox" id="tp_repeat" style="width:auto"> Да, это повторное пополнение ('+reps+' пров.)</label>':'')+'<label><input type="checkbox" id="tp_print" style="width:auto" checked> Печатать ордера</label><label>Принтер<select id="tp_printer"></select></label><button id="tp_go" style="padding:6px 18px;font-size:13px;background:#187342;color:#fff;border:0;border-radius:4px"><b>Провести '+x.rows.length+' пров. датой '+x.day+'</b></button>';document.getElementById('tp_result').prepend(p);let s=document.getElementById('tp_printer');(x.printers.printers||[]).forEach(n=>s.add(new Option(n,n)));s.value=saved&&x.printers.printers.includes(saved)?saved:x.printers.default;document.getElementById('tp_go').onclick=tpPost}
async function tpPost(){let pr=window.__tpPrev;if(!pr)return;if(JSON.stringify(tpBody())!==JSON.stringify(pr.body)){tpClear();tpInfo('Поля поменялись после проверки — нажмите «Проверить» ещё раз','error');return}if(pr.reps&&!document.getElementById('tp_repeat').checked){tpInfo('Такие проводки уже есть в опердне (жёлтые строки). Если это повторное пополнение — отметьте галочку «Да, это повторное пополнение».','error');return}let printer=v('tp_printer'),doPrint=document.getElementById('tp_print').checked;try{localStorage.setItem('tp_printer',printer)}catch(e){}if(!confirm('Провести в АБС '+pr.n+' проводок датой '+pr.day+'?'+(pr.reps?'\nИз них ПОВТОРНЫХ (такие уже есть в опердне): '+pr.reps:'')+'\n\nПроводки появятся в балансе сразу; удалить их будет нельзя.'))return;window.__tpRun={pr,printer,doPrint};let saved='';try{saved=localStorage.getItem('tp_login')||''}catch(e){}document.getElementById('tp_lg').value=saved;document.getElementById('tp_pw').value='';document.getElementById('tp_login_msg').textContent=pr.n+' пров. датой '+pr.day;document.getElementById('tp_login_box').classList.remove('hidden');document.getElementById(saved?'tp_pw':'tp_lg').focus()}
function tpLoginCancel(){let p=document.getElementById('tp_pw');p.value='';window.__tpRun=null;document.getElementById('tp_login_box').classList.add('hidden');tpInfo('Отменено, ничего не проведено','error');if(window.__tpWait){let f=window.__tpWait;window.__tpWait=null;f()}}
async function tpPostWithLogin(ev){ev.preventDefault();let run=window.__tpRun,pw=document.getElementById('tp_pw'),login=v('tp_lg'),password=pw.value;pw.value='';document.getElementById('tp_login_box').classList.add('hidden');window.__tpRun=null;if(!run)return;try{localStorage.setItem('tp_login',login)}catch(e){}
if(run.later){mnAutoInfo('Проверяю вход под '+login+'…');try{window.__tpLater=await api('/api/topup-later',{...run.pr.body,signature:run.pr.signature,print:run.doPrint,printer:run.printer,login,password,base:run.later})}catch(e){window.__tpLater={error:e.message}}finally{password='';if(window.__tpWait){let f=window.__tpWait;window.__tpWait=null;f()}}return}let {pr,printer,doPrint}=run,go=document.getElementById('tp_go');go.disabled=true;go.textContent='Провожу…';tpInfo('Вход под '+login+' и проведение по одной, не закрывайте страницу…');try{let x=await api('/api/topup-post',{...pr.body,signature:pr.signature,print:doPrint,printer,login,password,repeat:!!pr.reps});window.__tpPrev=null;tpShowResults(x,printer)}catch(e){tpInfo(e.message,'error');go.disabled=false;go.textContent='Провести ещё раз (вход)'}finally{password='';if(window.__tpWait){let f=window.__tpWait;window.__tpWait=null;f()}}}
function tpShowResults(x,printer){if(x.saved)window.__tpSavedAll=x.saved;let ok=x.results.filter(r=>r.ok),bad=x.results.find(r=>r.error),h='<h2>Результат ('+x.day+')</h2><table class="tp"><tr><th>'+(ok.length?'<input type="checkbox" id="tp_rp_all" checked title="Отметить все / снять все" onchange="tpRpAll(this.checked)">':'')+'</th><th>Филиал</th><th>Валюта</th><th>Сумма</th><th>№ проводки</th><th>№ док.</th><th>Исполнитель</th><th>Итог</th><th>'+esc(x.order)+'</th></tr>'+x.results.map(r=>'<tr'+(r.error?' class="dup"':'')+'><td>'+(r.ok?'<input type="checkbox" class="tp_rp" checked data-p="'+esc(String(r.position))+'" onchange="tpRpCount()">':'')+'</td><td>'+esc(r.branch)+'</td><td>'+r.currency+'</td><td class="n">'+tpFmt(r.amount)+'</td><td>'+(r.position||'')+'</td><td>'+esc(r.document||'')+'</td><td>'+esc(r.user||'')+'</td><td>'+(r.ok?'<span class="ok">проведена, сверена</span>':'<span class="error">'+esc(r.error)+'</span>')+'</td><td>'+(r.printed?'напечатан':r.print_error?'<span class="error">'+esc(r.print_error)+'</span>':r.pdf?'сохранён':'')+'</td></tr>').join('')+'</table>';let rest=window.__tpLast=x.results.length;if(ok.length)h+='<button id="tp_rp_go" onclick="tpReprint()">Напечатать отмеченные ордера ещё раз ('+ok.length+')</button>';document.getElementById('tp_result').innerHTML=h;window.__tpDone={day:x.day,positions:ok.map(r=>r.position),kind:v('tp_kind'),printer};tpInfo(bad?'Проведено: '+ok.length+'. Остановлено на ошибке — остальные не проводились.':'Проведено и сверено: '+ok.length+'.',bad?'error':'ok')}
function tpRpAll(on){document.querySelectorAll('.tp_rp').forEach(c=>c.checked=on);tpRpCount()}
function tpRpCount(){let all=[...document.querySelectorAll('.tp_rp')],n=all.filter(c=>c.checked).length,a=document.getElementById('tp_rp_all'),b=document.getElementById('tp_rp_go');if(a){a.checked=n&&n==all.length;a.indeterminate=n>0&&n<all.length}if(b){b.textContent='Напечатать отмеченные ордера ещё раз ('+n+')';b.disabled=!n}}
async function tpReprint(){let d=window.__tpDone;if(!d)return;let sel=new Set([...document.querySelectorAll('.tp_rp:checked')].map(c=>c.dataset.p)),positions=d.positions.filter(p=>sel.has(String(p)));if(!positions.length){tpInfo('Отметьте ордера для печати','error');return}try{tpInfo('Печатаю…');let x=await api('/api/topup-print',{...d,positions});tpInfo('Напечатано ордеров: '+x.printed,'ok')}catch(e){tpInfo(e.message,'error')}}
function nfEsc(s){return String(s).replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]))}
function nfInfo(t,c){let e=document.getElementById('nf_info');e.className=c||'note';e.textContent=t}
async function nfInit(){if(window.__nfInit)return;window.__nfInit=1;await nfState()}
async function nfState(){let s=document.getElementById('nf_src');s.className='note';s.textContent='Проверяю файлы в R:\\ALL…';try{let x=await api('/api/nbforms-state',{date:v('nf_date')});document.getElementById('nf_date').value=x.day;let to=document.getElementById('nf_to');if(!to.value)to.value=x.to;let wt=document.getElementById('nf_wait');if(!wt.value)wt.value=x.wait;
let pb=document.getElementById('nf_parts');if(!pb.innerHTML)pb.innerHTML=[['form1','Форма №1'],['form2','Форма №2'],['trial','Пробный баланс'],...x.groups.map(g=>[g,'Выписка '+g])].map(([k,t])=>'<label style="display:inline;font-weight:normal"><input type="checkbox" class="nf_part" value="'+k+'" checked style="width:auto"> '+t+'</label>').join('');
let part=(t,n)=>n?'✓ '+t+': '+nfEsc(n):'<span class="error">✗ '+t+': файла ещё нет</span>';
s.innerHTML=part('казначейство',x.treasury)+'<br>'+part('кредитный отдел',x.loans)+'<br>'+(x.monday?'Понедельник: остатки на начало дня — по пробному балансу.':'Форма 2 — К3 за каждый день с понедельника.')}catch(e){s.className='error';s.textContent=e.message}}
function nfParts(){return [...document.querySelectorAll('.nf_part:checked')].map(c=>c.value)}
function nfRun(){if(!v('nf_to')){nfInfo('Укажите адрес «Кому»','error');return}if(!nfParts().length){nfInfo('Отметьте галочкой хотя бы один отчёт','error');return}let w=+v('nf_wait');if(!(w>=30&&w<=900)){nfInfo('Ожидание выписки — от 30 до 900 секунд','error');return}if(!confirm('Сформировать отмеченные ('+nfParts().length+') за '+v('nf_date')+' и создать письмо на '+v('nf_to')+'?\nПисьмо только откроется в Outlook — отправляете вы сами.'))return;document.getElementById('nf_pw').value='';document.getElementById('nf_login_box').classList.remove('hidden');document.getElementById(document.getElementById('nf_lg').value?'nf_pw':'nf_lg').focus()}
function nfLoginCancel(){document.getElementById('nf_pw').value='';document.getElementById('nf_login_box').classList.add('hidden');nfInfo('Отменено','error')}
async function nfRunWithLogin(e){e.preventDefault();let lg=v('nf_lg'),pw=document.getElementById('nf_pw').value;document.getElementById('nf_pw').value='';document.getElementById('nf_login_box').classList.add('hidden');let r=document.getElementById('nf_result');r.innerHTML='';nfInfo('Формирую отмеченные… (до 2–4 минут)');
try{let x=await api('/api/nbforms-run',{date:v('nf_date'),to:v('nf_to'),login:lg,password:pw,parts:nfParts(),wait:v('nf_wait')});nfInfo('Готово за '+x.seconds+' с — письмо открыто в Outlook, проверьте и нажмите «Отправить»','ok');
r.innerHTML='<ol>'+x.files.map(f=>'<li>'+nfEsc(f)+'</li>').join('')+'</ol><p class="note">Кредитов: '+x.loans+'; принятых вкладов: '+x.accepted+'; закрытых: '+x.closed+'; дней в форме 2: '+x.form2_days+'</p>'+x.notes.map(n=>'<p class="warn">'+nfEsc(n)+'</p>').join('')}catch(e){nfInfo(e.message,'error')}}
function asInfo(t,c){let e=document.getElementById('as_info');e.className=c||'note';e.textContent=t}
async function asState(){try{let x=await api('/api/accstmt-state',{date:v('as_date'),corr_date:v('cs_date')});document.getElementById('as_date').value=x.day;document.getElementById('cs_date').value=x.corr_day;document.getElementById('as_folder').textContent=x.folder;document.getElementById('as_name').textContent='Файл: '+x.name+(x.exists?' — за этот день уже есть, будет заменён':'');window.__asAsk=x}catch(e){asInfo(e.message,'error')}}
async function asRun(){await asState();let x=window.__asAsk;if(!x)return;if(!confirm('Скачать выписку по счёту '+x.account+' за '+x.day+' и положить в '+x.folder+'?'+(x.exists?'\nФайл за этот день уже есть — он будет заменён.':'')))return;asInfo('Скачиваю…');try{let r=await api('/api/accstmt-run',{date:x.day});asInfo('Готово: '+r.name+' — проводок за день: '+r.moves+(r.replaced?' (заменил прежний файл)':''),'ok')}catch(e){asInfo(e.message,'error')}}
function csTable(y,done){return '<table class="tp"><tr><th>Счёт</th><th>Вал.</th><th>Название</th><th>Движений</th><th>Файл в ALL</th></tr>'+y.accounts.map(a=>'<tr><td>'+a.account+'</td><td>'+a.currency+'</td><td>'+nfEsc(a.name)+'</td><td class="n">'+(a.moves||'—')+'</td><td>'+(a.uploaded?'<span class="ok">загружен'+(a.replaced?' (заменён)':'')+'</span>: '+nfEsc(a.file):(a.moves?(a.exists?'уже есть: '+nfEsc(a.file):(done?'':'будет: '+nfEsc(a.file))):'<span class="note">без движения</span>'))+'</td></tr>').join('')+'</table>'}
async function csList(){let i=document.getElementById('cs_info'),r=document.getElementById('cs_result');i.className='note';i.textContent='Смотрю счета 10102, 10103…';try{let y=await api('/api/corrstmt-list',{date:v('cs_date')});let n=y.accounts.filter(a=>a.moves).length;i.textContent='Счетов: '+y.accounts.length+', с движением за '+y.day+': '+n;r.innerHTML=csTable(y,false)}catch(e){i.className='error';i.textContent=e.message}}
async function csRun(){await asState();let x=window.__asAsk;if(!x)return;if(!confirm('Скачать выписки по корсчетам 10102, 10103 с движением за '+x.corr_day+' и положить в '+x.folder+'?'))return;let i=document.getElementById('cs_info'),r=document.getElementById('cs_result');i.className='note';i.textContent='Скачиваю…';
try{let y=await api('/api/corrstmt-run',{date:x.corr_day});let n=y.accounts.filter(a=>a.uploaded).length;i.className='ok';i.textContent=n?'Загружено в ALL: '+n:'Движений не было — ничего не загружено';r.innerHTML=csTable(y,true)}catch(e){i.className='error';i.textContent=e.message}}
let ddUsers=[],ddSel=new Set();
function ddInfo(t,c){let e=document.getElementById('dd_info');e.className=c||'note';e.textContent=t}
function ddRender(){let box=document.getElementById('dd_users'),q=v('dd_filter').toLocaleLowerCase('ru-RU');box.innerHTML='';ddUsers.filter(u=>u.name.toLocaleLowerCase('ru-RU').includes(q)).sort((a,b)=>ddSel.has(b.id)-ddSel.has(a.id)).forEach(u=>{let l=document.createElement('label'),i=document.createElement('input');i.type='checkbox';i.checked=ddSel.has(u.id);i.onchange=()=>{i.checked?ddSel.add(u.id):ddSel.delete(u.id);ddCount()};l.append(i,document.createTextNode(' '+u.name));box.append(l)});ddCount()}
function ddCount(){document.getElementById('dd_users_n').textContent='отмечено: '+ddSel.size+' — '+ddUsers.filter(u=>ddSel.has(u.id)).map(u=>u.name).join(', ')}
async function ddInit(){if(window.__ddInit)return;window.__ddInit=1;try{let x=await api('/api/daydocs-state',{});document.getElementById('dd_date').value=x.day;document.getElementById('dd_from').value=x.day;document.getElementById('dd_to').value=x.day;let p=document.getElementById('dd_printer');p.innerHTML='';x.printers.forEach(n=>p.add(new Option(n,n)));p.value=x.default;try{let s=localStorage.getItem('dd_printer')||localStorage.getItem('st_printer');if(s&&x.printers.includes(s))p.value=s}catch(e){}
let u=await api('/api/memorial-users',{branch_id:'5'});ddUsers=u.users;ddSel=new Set(x.users?x.users.map(s=>s.id):ddUsers.filter(s=>x.default_names.includes(s.name.trim())).map(s=>s.id));ddRender()}catch(e){window.__ddInit=0;ddInfo(e.message,'error')}}
async function ddRun(preview,period){let d=v(period?'dd_from':'dd_date'),to=period?v('dd_to'):'',p=v('dd_printer'),parts=[...document.querySelectorAll('#dd_parts input:checked')].map(i=>i.value);if(!parts.length){ddInfo('Отметьте, что печатать','error');return}if(!preview&&!confirm('Напечатать документы дня за '+d+' на «'+p+'»?'))return;try{localStorage.setItem('dd_printer',p)}catch(e){}let users=ddUsers.filter(u=>ddSel.has(u.id));let w=preview?window.open('about:blank'):null;let r=document.getElementById('dd_result');r.innerHTML='';ddInfo((preview?'Собираю':'Собираю и печатаю')+' за '+d+(to&&to!=d?' – '+to:'')+'… (1–3 минуты на день: отчёты АБС и Excel)');
try{let x=await api('/api/daydocs-run',{date:d,date_to:to,parts,users,printer:p,preview});if(w){if(x.pages)w.location='/statements-preview.pdf?'+Date.now();else w.close()}ddInfo(x.pages?(preview?'Собрано':'Отправлено на печать')+': листов '+x.pages+' за '+x.seconds+' с':'Печатать нечего',x.notes.length?'error':'ok');r.innerHTML='<table class="tp">'+x.parts.map(s=>'<tr><td>'+esc(s.part)+'</td><td'+(/ошибка/.test(s.status)?' class="error"':'')+'>'+esc(s.status)+'</td></tr>').join('')+'</table>'+x.notes.map(n=>'<p class="warn">'+esc(n)+'</p>').join('')}catch(e){if(w)w.close();ddInfo(e.message,'error')}}
function tcFmt(x){return tpFmt(x)}
function tcInfo(t,c){let e=document.getElementById('tc_info');e.className=c||'note';e.textContent=t}
function tcShow(x){window.__tcFile=x.file||'';document.getElementById('tc_name').textContent=x.name||('нет файла «…akp…» в '+x.folder+' — выберите кнопкой «…»');let s=document.getElementById('tc_day');s.innerHTML='';(x.days||[]).slice().reverse().forEach(d=>s.add(new Option(d,d)));if(x.day)s.value=x.day}
async function tcState(){try{tcShow(await api('/api/tcheck-state',{file:window.__tcFile||''}))}catch(e){tcInfo(e.message,'error')}}
let INN={};
function inInfo(t,c){let e=document.getElementById('in_info');e.className=c||'note';e.textContent=t}
function inShow(x){INN=x;document.getElementById('in_name').textContent=x.name+' — строк: '+x.rows;document.getElementById('in_result').innerHTML='';
let s=document.getElementById('in_sheet');s.innerHTML=x.sheets.map(n=>'<option>'+nfEsc(n)+'</option>').join('');s.value=x.sheet;document.getElementById('in_sheet_l').classList.toggle('hidden',x.sheets.length<2);
let c=document.getElementById('in_col');c.innerHTML=x.columns.map(k=>'<option value="'+k.index+'">'+k.letter+(k.title?' — '+nfEsc(k.title):'')+(k.sample?' (напр. '+nfEsc(k.sample)+')':'')+' · ИНН: '+k.inn+'</option>').join('');if(x.col!=null)c.value=x.col;
let o='<option value="-1">— не заполнять —</option>'+x.columns.map(k=>'<option value="'+k.index+'">'+k.letter+(k.title?' — '+nfEsc(k.title.slice(0,40)):'')+'</option>').join('');
['yes','account','opened','closed','bank'].forEach(n=>{let e=document.getElementById('in_c_'+n);e.innerHTML=o;e.value=x.fill&&x.fill[n]!=null?x.fill[n]:-1});
['from','to','groups','bank','login'].forEach(n=>{let e=document.getElementById('in_'+n);if(!e.value)e.value=ovoLS('in_'+n)});
document.getElementById('in_go').disabled=document.getElementById('in_fill_go').disabled=!x.columns.length;inInfo(x.col!=null?'Столбец с ИНН выбран сам — проверьте':'Столбец с ИНН не найден — выберите сами',x.col!=null?'note':'error')}
async function inPick(){try{let x=await api('/api/inn-pick',{file:INN.file||''});if(!x.cancel)inShow(x)}catch(e){inInfo(e.message,'error')}}
async function inSheet(){let go=document.getElementById('in_go');go.disabled=true;inInfo('Читаю лист «'+v('in_sheet')+'»…');try{inShow(await api('/api/inn-state',{file:INN.file,sheet:v('in_sheet')}))}catch(e){inInfo(e.message,'error')}}
async function inRun(){if(INN.sheets&&v('in_sheet')!==INN.sheet){await inSheet();if(v('in_sheet')!==INN.sheet)return}
let col=+v('in_col'),k=(INN.columns||[]).find(c=>c.index===col),total=k?k.inn:0,go=document.getElementById('in_go'),r=document.getElementById('in_result');r.innerHTML='';go.disabled=true;inInfo('Проверяю в АБС…');
let t=setInterval(async()=>{try{let p=await (await fetch('/api/progress',{method:'POST',headers:{'Content-Type':'application/json'},body:'{}'})).json(),j=(p.jobs||[]).find(j=>j.route==='/api/inn-run');if(j)inInfo('Проверяю в АБС: '+Math.min(j.done,total)+' из '+total+' ИНН, '+Math.round(j.elapsed)+' с')}catch(e){}},1000);
try{let x=await api('/api/inn-run',{file:INN.file,sheet:INN.sheet,col:col});clearInterval(t);
inInfo('Готово за '+x.secs+' с','ok');let h='<p>ИНН в списке: <b>'+x.total+'</b>, есть клиент в АБС: <b class="ok">'+x.found+'</b>, нет: <b>'+(x.total-x.found-x.failed.length)+'</b>'+(x.bad?', неверных ИНН (не 14 цифр): <b>'+x.bad+'</b>':'')+'</p>';
if(x.failed.length)h+='<p class="error">АБС не ответила по '+x.failed.length+' ИНН (в файле помечены) — нажмите «Проверить в АБС» ещё раз: '+nfEsc(x.failed.slice(0,10).join(', '))+(x.failed.length>10?'…':'')+'</p>';
h+='<div class="row"><span>Итог: <b>'+nfEsc(x.name)+'</b></span><button onclick="inOpen()"><b>Открыть в Excel</b></button><span class="note">'+nfEsc(x.file)+'</span></div>';INN.result=x.file;
if(x.list.length)h+='<h2 style="margin-top:8px">Есть в АБС ('+x.found+')</h2><div style="max-height:55vh;overflow:auto"><table class="tp pm-t"><tr><th>ИНН</th><th>Код</th><th>ФИО / наименование в АБС</th><th>Документ / ИНН в АБС</th></tr>'+x.list.map(c=>'<tr><td>'+c.inn+'</td><td>'+c.code+'</td><td>'+nfEsc(c.name)+'</td><td>'+nfEsc(c.doc)+'</td></tr>').join('')+'</table></div>';
r.innerHTML=h}catch(e){clearInterval(t);inInfo(e.message,'error')}go.disabled=false}
async function inFill(){if(INN.sheets&&v('in_sheet')!==INN.sheet){await inSheet();if(v('in_sheet')!==INN.sheet)return}
let col=+v('in_col'),k=(INN.columns||[]).find(c=>c.index===col),total=k?k.inn:0,go=document.getElementById('in_fill_go'),r=document.getElementById('in_result');
['from','to','groups','bank','login'].forEach(n=>ovoLS('in_'+n,v('in_'+n)));let cols={};['yes','account','opened','closed','bank'].forEach(n=>cols[n]=+v('in_c_'+n));
r.innerHTML='';go.disabled=document.getElementById('in_go').disabled=true;inInfo('Вхожу в АБС и заполняю…');
let t=setInterval(async()=>{try{let p=await (await fetch('/api/progress',{method:'POST',headers:{'Content-Type':'application/json'},body:'{}'})).json(),j=(p.jobs||[]).find(j=>j.route==='/api/inn-fill');if(j)inInfo('Проверяю счета в АБС: '+Math.min(j.done,total)+' из '+total+' ИНН, '+Math.round(j.elapsed)+' с')}catch(e){}},1000);
try{let x=await api('/api/inn-fill',{file:INN.file,sheet:INN.sheet,col:col,from:v('in_from'),to:v('in_to'),groups:v('in_groups'),cols:cols,bank:v('in_bank'),login:v('in_login'),password:document.getElementById('in_pass').value});clearInterval(t);
inInfo('Готово за '+x.secs+' с','ok');let h='<p>Лист «'+nfEsc(x.sheet)+'»: ИНН <b>'+x.total+'</b>, «да» — <b class="ok">'+x.yes+'</b> строк, «нет» — <b>'+x.no+'</b></p>';
if(x.failed.length)h+='<p class="error">АБС не ответила по '+x.failed.length+' ИНН — эти строки не заполнены, нажмите «Заполнить» ещё раз: '+nfEsc(x.failed.slice(0,10).join(', '))+(x.failed.length>10?'…':'')+'</p>';
h+='<div class="row"><span>Копия: <b>'+nfEsc(x.name)+'</b></span><button onclick="inOpen()"><b>Открыть в Excel</b></button><span class="note">'+nfEsc(x.file)+'</span></div>';INN.result=x.file;
if(x.list.length)h+='<h2 style="margin-top:8px">«да» ('+x.list.length+' ИНН)</h2><div style="max-height:55vh;overflow:auto"><table class="tp pm-t"><tr><th>ИНН</th><th>Счёт</th><th>Открыт</th><th>Закрыт</th></tr>'+x.list.map(c=>c.accounts.map((a,i)=>'<tr><td>'+(i?'':c.inn)+'</td><td>'+a.account+'</td><td>'+a.opened+'</td><td>'+a.closed+'</td></tr>').join('')).join('')+'</table></div>';
r.innerHTML=h}catch(e){clearInterval(t);inInfo(e.message,'error')}go.disabled=document.getElementById('in_go').disabled=false}
let OVO={};
function ovoInfo(t,c){let e=document.getElementById('ovo_info');e.className='note'+(c?' '+c:'');e.textContent=t}
function ovoLS(k,v){try{if(v===undefined)return localStorage.getItem(k)||'';localStorage.setItem(k,v)}catch(e){return ''}}
async function ovoInit(){let d=document.getElementById('ovo_date');if(!d.value)d.value=new Date().toLocaleDateString('sv-SE');try{let x=await api('/api/ovo-state');OVO.cfg=x;document.getElementById('ovo_extracts').value=ovoLS('ovo_extracts')||x.downloads;document.getElementById('ovo_extracts').placeholder=x.downloads;document.getElementById('ovo_save').value=x.save_dir;document.getElementById('ovo_tpl').value=x.template;document.getElementById('ovo_tpl').placeholder=x.default_template;document.getElementById('ovo_rstpl').value=x.rs_template;document.getElementById('ovo_rstpl').placeholder=x.default_rs_template;document.getElementById('ovo_groups').value=x.groups;document.getElementById('ovo_execs').value=x.executors.join('\n');let p=document.getElementById('ovo_printer');p.innerHTML='';x.printers.forEach(n=>p.add(new Option(n,n)));p.value=x.default;let sp=ovoLS('ovo_printer')||ovoLS('st_printer');if(sp&&x.printers.includes(sp))p.value=sp;document.getElementById('ovo_exec_list').innerHTML=x.executors.map(n=>'<option value="'+esc(n)+'">').join('');let s=document.getElementById('ovo_exec');if(!s.value)s.value=ovoLS('ovo_exec')||x.executors[0]||'';if(!x.save_dir)ovoInfo('Сначала укажите в «Настройках» папку для отчётов ОВО','error')}catch(e){ovoInfo(e.message,'error')}}
async function ovoPick(id,kind){let el=document.getElementById(id);try{let x=await api('/api/pick-path',{kind,initial:el.value||el.placeholder});if(x.path)el.value=x.path}catch(e){document.getElementById('ovo_cfg_info').textContent=e.message}}
async function ovoSave(){let inf=document.getElementById('ovo_cfg_info');ovoLS('ovo_extracts',v('ovo_extracts'));try{await api('/api/ovo-settings',{save_dir:v('ovo_save'),template:v('ovo_tpl'),rs_template:v('ovo_rstpl'),groups:v('ovo_groups'),executors:v('ovo_execs').split('\n')});inf.className='note ok';inf.textContent='Сохранено';ovoInit()}catch(e){inf.className='note error';inf.textContent=e.message}}
function ovoMoney(n){return n==null?'ошибка':Number(n).toLocaleString('ru-RU',{minimumFractionDigits:2,maximumFractionDigits:2})}
function ovoShow(x){let h='<div class="note" title="'+esc(x.book)+'">'+esc(x.book.split(/[\\/]/).pop())+' · лист '+esc(x.sheet)+(x.new_month?' (новый месяц)':'')+'</div>';
let warn=(x.log||[]).filter(s=>s.startsWith('ВНИМАНИЕ'));if(warn.length)h+='<div class="note error">'+warn.map(s=>esc(s.replace('ВНИМАНИЕ: ',''))).join('<br>')+'</div>';
let bad=x.checks.filter(c=>!c.ok);if(bad.length){h+='<table class="tp" style="margin-top:6px"><tr><th></th><th></th><th>ОВО</th><th>Роб Старк</th><th>Разница</th></tr>'+bad.map(c=>'<tr><td>'+c.kind+'</td><td>'+c.cur+'</td><td style="text-align:right">'+ovoMoney(c.ovo)+'</td><td style="text-align:right">'+ovoMoney(c.rs)+'</td><td style="text-align:right;color:#c62828"><b>'+ovoMoney(c.diff)+'</b></td></tr>').join('')+'</table>';if(bad.length<x.checks.length)h+='<div class="note">Остальное сходится</div>'}
(x.causes||[]).forEach(c=>{h+='<div style="margin-top:10px"><b>'+esc(c.text)+'</b></div>';if(c.items.length)h+='<table class="tp"><tr><th>Клиент</th><th></th><th>Сумма</th><th></th><th>Счёт</th></tr>'+c.items.map(i=>'<tr><td>'+esc(i.name)+'</td><td>'+i.cur+'</td><td style="text-align:right">'+ovoMoney(i.amount)+'</td><td>'+i.kind+'</td><td>'+esc(i.account)+'</td></tr>').join('')+'</table>'});
if(bad.length&&!(x.causes||[]).length)h+='<div class="note" style="margin-top:8px">Причину не нашла — проверьте вручную.</div>';
document.getElementById('ovo_result').innerHTML=h}
async function ovoRun(overwrite,download){let b=document.getElementById('ovo_go'),b2=document.getElementById('ovo_go2');if(!v('ovo_exec')){ovoInfo('Впишите исполнителя','error');document.getElementById('ovo_exec').focus();return}ovoLS('ovo_exec',v('ovo_exec'));b.disabled=b2.disabled=true;document.getElementById('ovo_btns').classList.add('hidden');document.getElementById('ovo_result').innerHTML='';ovoInfo(download?'Скачиваю из АБС и собираю…':'Собираю…');try{let x=await api('/api/ovo-run',{date:v('ovo_date'),download:!!download,extracts:v('ovo_extracts')||ovoLS('ovo_extracts'),executor:v('ovo_exec'),printer:v('ovo_printer'),overwrite:!!overwrite});if(x.exists){b.disabled=b2.disabled=false;if(confirm(x.message))return ovoRun(true,download);ovoInfo('Лист не тронут');return}let dl=document.getElementById('ovo_exec_list');if(![...dl.options].some(o=>o.value===v('ovo_exec'))){dl.insertAdjacentHTML('beforeend','<option value="'+esc(v('ovo_exec'))+'">');let t=document.getElementById('ovo_execs');t.value=(t.value.trim()?t.value.trim()+'\n':'')+v('ovo_exec')}OVO.book=x.book;OVO.sheet=x.sheet;document.getElementById('ovo_btns').classList.remove('hidden');ovoShow(x);
if(!x.checks.length)ovoInfo('Нет «Роб Старк» за этот день — не сверено, не печатаю','error');else if(!x.ok)ovoInfo('Не сходится с «Роб Старк» — не печатаю','error');else if(x.printed)ovoInfo('Сошлось — отправлено на печать: '+v('ovo_printer'),'ok');else ovoInfo('Сошлось, но не напечаталось: '+x.print_error,'error')}catch(e){ovoInfo(e.message,'error')}b.disabled=b2.disabled=false}
let FC={};
function fcInfo(t,c){let e=document.getElementById('fc_info');e.className='note'+(c?' '+c:'');e.textContent=t}
/* «Почта» (docs/mail.md): список с TOL, письмо — по «Открыть», отправка — заданием для Outlook на TOL */
let ML={folder:'inbox',data:null,timer:0,cur:null,wait:0};
async function mlCheck(){try{let x=await api('/api/mail-state',{light:true});if(x.enabled)document.getElementById('tabbtn_mail').classList.remove('hidden')}catch(e){}}
function mlInit(){mlLoad();clearInterval(ML.timer);ML.timer=setInterval(()=>{if(!document.getElementById('tab_mail').classList.contains('hidden'))mlLoad()},30000)}
function mlInfo(t,c){let e=document.getElementById('ml_info');e.className='note '+(c||'');e.textContent=t||''}
async function mlLoad(){try{ML.data=await api('/api/mail-state',{});let t=ML.data.tol||{};mlInfo(t.problem||('TOL на связи'+(t.outbox?', в Исходящих Outlook: '+t.outbox:'')),t.problem?'error':'ok');mlDraw();mlOut()}catch(e){mlInfo(e.message,'error')}}
function mlFolder(f){ML.folder=f;mlDraw()}
function mlD(s){return s?s.slice(8,10)+'.'+s.slice(5,7)+' '+s.slice(11,16):''}
function mlDraw(){if(!ML.data)return;for(const f of ['inbox','sent'])document.getElementById('ml_f_'+f).classList.toggle('on',ML.folder===f);let sent=ML.folder==='sent',q=v('ml_q').toLowerCase(),rows=(ML.data[ML.folder]||[]).filter(r=>!q||(r.from+' '+r.email+' '+r.to+' '+r.subject).toLowerCase().includes(q));let h='<table class="tp pm-t" style="width:100%"><tr><th>Дата</th><th>'+(sent?'Кому':'От кого')+'</th><th>Тема</th><th>Влож.</th></tr>';for(const r of rows.slice(0,300)){let who=sent?r.to:(r.from||r.email);h+='<tr style="cursor:pointer'+(r.unread&&!sent?';font-weight:bold':'')+(ML.cur&&ML.cur.key===r.key?';background:#e3ecfb':'')+'" title="'+esc(r.email||'')+'" onclick="mlOpen(\''+r.key+'\')"><td>'+mlD(r.date)+'</td><td>'+esc(who)+'</td><td>'+esc(r.subject||'(без темы)')+'</td><td>'+(r.att?'✓':'')+'</td></tr>'}h+='</table>';if(rows.length>300)h+='<div class="note">Показаны 300 из '+rows.length+' — уточните поиск</div>';if(!rows.length)h='<div class="note">'+(q?'Ничего не найдено':'Писем за 30 дней нет')+'</div>';document.getElementById('ml_list').innerHTML=h}
function mlOut(){let o=(ML.data.outgoing||[]).slice(0,10),h='';if(o.length){h='<details'+(o.some(r=>!/^отправлено/.test(r.state))?' open':'')+'><summary>Отправлено отсюда ('+o.length+')</summary><table class="tp pm-t">';for(const r of o){let ok=r.state==='отправлено',bad=/ошибка|не отвечает|не может/.test(r.state);h+='<tr><td>'+esc(r.at)+'</td><td>'+esc(r.to)+'</td><td>'+esc(r.subject)+((r.files||[]).length?' <span class="note" title="'+esc(r.files.join(', '))+'">📎 '+r.files.length+'</span>':'')+'</td><td style="color:'+(ok?'#1a7f37':bad?'#b42318':'#8a5a00')+'"><b>'+esc(r.state)+'</b>'+(ok&&r.sent?' '+mlD(r.sent):'')+'</td></tr>'}h+='</table></details>'}document.getElementById('ml_out').innerHTML=h}
function mlRow(key){for(const f of ['inbox','sent'])for(const r of (ML.data[f]||[]))if(r.key===key)return r}
async function mlOpen(key,wait){let r=mlRow(key);if(!r)return;if(!wait){ML.cur=r;ML.wait=Date.now();mlDraw()}if(!ML.cur||ML.cur.key!==key)return;let box=document.getElementById('ml_view');try{let x=await api('/api/mail-open',{key,id:r.id,wait:wait||''});if(x.wait){if(Date.now()-ML.wait>180000){box.innerHTML='<div class="note error">TOL-GO-RKO-1 не выгрузил письмо за 3 минуты'+(ML.data.tol&&ML.data.tol.problem?' — '+esc(ML.data.tol.problem):'')+'</div>';return}box.innerHTML='<div class="note">Скачиваю письмо с TOL-GO-RKO-1…</div>';setTimeout(()=>mlOpen(key,x.wait),2000);return}mlShow(x.letter)}catch(e){box.innerHTML='<div class="note error">'+esc(e.message)+'</div>'}}
function mlShow(m){ML.letter=m;let files=(m.files||[]).filter(f=>!f.inline),h='<div style="border:1px solid #d6dce5;border-radius:6px;padding:6px 8px"><div style="font-size:15px"><b>'+esc(m.subject||'(без темы)')+'</b></div><div>От: '+esc(m.from)+(m.email?' &lt;'+esc(m.email)+'&gt;':'')+'</div><div>Кому: '+esc(m.to)+'</div>'+(m.cc?'<div>Копия: '+esc(m.cc)+'</div>':'')+'<div class="note">'+mlD(m.received||m.sent)+'</div><div class="row" style="margin:4px 0"><button onclick="mlReply()"><b>Ответить</b></button><button onclick="mlFile(\'\')" title="'+esc(m.folder)+'">Папка письма</button></div>';if(files.length){h+='<div>';for(const f of files)h+='<button onclick="mlFile(this.dataset.n)" data-n="'+esc(f.name)+'" style="margin:2px">Файл: '+esc(f.name)+' <span class="note">'+Math.max(1,Math.round(f.size/1024))+' КБ</span></button>';h+='</div>'}h+='<iframe id="ml_frame" sandbox="allow-same-origin" style="width:100%;height:60vh;border:1px solid #e3e8ef;margin-top:4px" src="/mail-file/'+m.key+'/'+encodeURIComponent('письмо.html')+'"></iframe></div>';document.getElementById('ml_view').innerHTML=h}
async function mlFile(name){try{await api('/api/mail-file-open',{key:ML.letter.key,name})}catch(e){mlInfo(e.message,'error')}}
function mlCompose(to,subject,body){ML.cur=null;mlDraw();document.getElementById('ml_view').innerHTML='<div style="border:1px solid #d6dce5;border-radius:6px;padding:6px 8px"><b>Новое письмо</b> <span class="note">уйдёт из Outlook на TOL-GO-RKO-1 с ubuio@</span><label>Кому<input id="ml_to" style="width:100%" placeholder="адрес@почта; второй@почта"></label><label>Копия<input id="ml_cc" style="width:100%"></label><label>Тема<input id="ml_subj" style="width:100%"></label><label>Текст<textarea id="ml_body" style="width:100%;height:30vh"></textarea></label><div style="margin:4px 0">Вложения <button onclick="document.getElementById(\'ml_files\').click()">Добавить файлы</button><input type="file" id="ml_files" multiple style="display:none" onchange="mlAdd(this)"><div id="ml_att" style="margin-top:2px"></div></div><div class="row"><button id="ml_send" onclick="mlSend()"><b>Отправить</b></button><button onclick="document.getElementById(\'ml_view\').innerHTML=\'\'">Отмена</button><span id="ml_send_info" class="note"></span></div></div>';document.getElementById('ml_to').value=to||'';document.getElementById('ml_subj').value=subject||'';document.getElementById('ml_body').value=body||'';ML.att=[];mlAtt()}
function mlSize(n){return n<1048576?Math.max(1,Math.round(n/1024))+' КБ':(n/1048576).toFixed(1).replace('.',',')+' МБ'}
function mlAdd(inp){for(const f of inp.files)if(!ML.att.some(x=>x.name===f.name&&x.size===f.size))ML.att.push(f);inp.value='';mlAtt()}
function mlDel(i){ML.att.splice(i,1);mlAtt()}
function mlAtt(){let e=document.getElementById('ml_att');if(!e)return;let sum=ML.att.reduce((s,f)=>s+f.size,0),h='';ML.att.forEach((f,i)=>{h+='<div>📎 '+esc(f.name)+' <span class="note">'+mlSize(f.size)+'</span> <button onclick="mlDel('+i+')" title="Убрать файл">✕</button></div>'});h+='<div class="note'+(sum>20971520?' error':'')+'">'+(ML.att.length?'Файлов: '+ML.att.length+', всего '+mlSize(sum)+(sum>20971520?' — больше 20 МБ, уберите часть файлов':' из 20 МБ'):'Файлов нет')+'</div>';e.innerHTML=h}
function mlReply(){let m=ML.letter,t='';try{t=document.getElementById('ml_frame').contentDocument.body.innerText}catch(e){}let s=m.subject||'';if(!/^(re|ответ)\s*:/i.test(s))s='Re: '+s;mlCompose(m.email||m.from,s,'\n\n-----\nОт: '+(m.from||'')+(m.email?' <'+m.email+'>':'')+'\nДата: '+mlD(m.received||m.sent)+'\nТема: '+(m.subject||'')+'\n\n'+t)}
function mlRead(f){return new Promise((ok,no)=>{let r=new FileReader();r.onload=()=>ok({name:f.name,data:String(r.result).split(',')[1]||''});r.onerror=()=>no(Error('Не прочитать файл '+f.name));r.readAsDataURL(f)})}
async function mlSend(){let b=document.getElementById('ml_send'),inf=document.getElementById('ml_send_info');b.disabled=true;inf.className='note';inf.textContent='Кладу письмо для TOL…';try{let files=[];for(const f of ML.att)files.push(await mlRead(f));await api('/api/mail-send',{to:v('ml_to'),cc:v('ml_cc'),subject:v('ml_subj'),body:document.getElementById('ml_body').value,files});document.getElementById('ml_view').innerHTML='<div class="note ok">Письмо передано TOL-GO-RKO-1 — ход отправки вверху, в «Отправлено отсюда»</div>';mlLoad()}catch(e){inf.className='note error';inf.textContent=e.message;b.disabled=false}}
mlCheck();
let PN={data:null,timer:null,seen:-1};
async function pnApi(u,b){try{return await api(u,b)}catch(e){pnInfo(e.message,'error');throw e}}
function pnInfo(t,c){let e=document.getElementById('pn_info');e.className='note '+(c||'');e.textContent=t||''}
async function pnCheck(){try{let x=await api('/api/pn-state',{light:true});if(!x.enabled)return;document.getElementById('tabbtn_pn').classList.remove('hidden');let n=x.inbox;if(PN.seen>=0&&n>PN.seen&&document.getElementById('tab_pn').classList.contains('hidden'))showTab('pn');PN.seen=n;setTimeout(pnCheck,4000)}catch(e){setTimeout(pnCheck,10000)}}
function pnInit(){pnRestore();pnLoad();clearInterval(PN.timer);PN.timer=setInterval(()=>{if(!document.getElementById('tab_pn').classList.contains('hidden'))pnLoad()},3000)}
function pnSet(){try{return JSON.parse(localStorage.getItem('pn_set')||'{}')}catch(e){return {}}}
function pnSave(){let s=pnSet();for(const k of ['scanner','dpi','mode','bright','contrast','area','format'])s[k]=v('pn_'+k);try{localStorage.setItem('pn_set',JSON.stringify(s))}catch(e){}}
function pnRestore(){let s=pnSet();for(const k of ['dpi','mode','bright','contrast','area','format'])if(s[k]!=null)document.getElementById('pn_'+k).value=s[k]}
function pnPrinters(){let h='',last=pnSet().printer||'';for(const p of PN.data.pcs)for(const r of p.printers){let val=p.pc+'|'+r.name;h+='<option value="'+esc(val)+'"'+(p.alive?'':' disabled')+(val===last?' selected':'')+'>'+esc(p.pc+' — '+r.name+(p.alive?'':' (не на связи)')+(r.offline?' (принтер отключён)':''))+'</option>'}return h||'<option value="">нет принтеров на связи</option>'}
async function pnLoad(){try{PN.data=await api('/api/pn-state',{});pnDraw()}catch(e){pnInfo(e.message,'error')}}
function pnDraw(){let d=PN.data,h='',key=JSON.stringify(d.inbox)+d.pcs.map(p=>p.pc+p.alive).join();if(!d.inbox.length)h='<div class="note">Новых документов на печать нет.</div>';else{let opts=pnPrinters();h='<table class="tp pm-t"><tr><th>Документ</th><th>Принтер</th><th>Копий</th><th></th></tr>';d.inbox.forEach((f,i)=>{h+='<tr style="background:#fff8e1"><td><b>'+esc(f.name)+'</b> <span class="note">'+esc(f.time)+'</span></td><td><select style="width:auto;min-width:0" id="pn_p'+i+'">'+opts+'</select></td><td><input id="pn_c'+i+'" type="number" min="1" max="20" value="1" style="width:50px"></td><td><button onclick="pnPrint('+i+')"><b>Печатать</b></button> <button onclick="pnDrop('+i+')">Убрать</button></td></tr>'});h+='</table>'}let box=document.getElementById('pn_inbox');if(box.dataset.k!==key){box.innerHTML=h;box.dataset.k=key}
let sc=document.getElementById('pn_scanner'),want=sc.value||pnSet().scanner||'',o='';for(const p of d.pcs)for(const s of p.scanners){let val=p.pc+'|'+s.id;o+='<option value="'+esc(val)+'"'+(p.alive?'':' disabled')+(val===want?' selected':'')+'>'+esc(p.pc+' — '+s.name+(p.alive?'':' (не на связи)'))+'</option>'}o=o||'<option value="">нет сканеров на связи</option>';if(sc.dataset.k!==o){sc.innerHTML=o;sc.dataset.k=o}
let b=d.batch,bh=b.length?'<b>В пачке листов: '+b.length+'</b> ':'<span class="note">Пачка пуста</span>';b.forEach((n,i)=>{bh+=' <button onclick="pnBatch(\'view\',\''+esc(n)+'\')" title="посмотреть">лист '+(i+1)+'</button><button onclick="pnBatch(\'drop\',\''+esc(n)+'\')" title="убрать лист">×</button>'});if(b.length)bh+=' <button onclick="pnBatch(\'save\')"><b>Сохранить</b></button> <button onclick="pnBatch(\'clear\')">Начать заново</button>';let bb=document.getElementById('pn_batch');if(bb.dataset.k!==bh){bb.innerHTML=bh;bb.dataset.k=bh}
let j='';if(d.jobs.length){j='<table class="tp pm-t"><tr><th>Время</th><th>Что</th><th>Где</th><th>Состояние</th></tr>';for(const r of d.jobs){let ok=r.state==='напечатано'||r.state==='готово',bad=r.state==='ошибка';j+='<tr><td>'+esc(r.time)+'</td><td>'+(r.kind==='print'?'печать: ':'')+esc(r.title)+'</td><td>'+esc(r.pc+' — '+r.device)+'</td><td style="color:'+(ok?'#1a7f37':bad?'#b42318':'#8a5a00')+'"><b>'+esc(r.state)+'</b>'+(r.error?' '+esc(r.error):'')+'</td></tr>'}j+='</table>'}document.getElementById('pn_jobs').innerHTML=j||'пока нет'}
async function pnPrint(i){let f=PN.data.inbox[i],p=v('pn_p'+i);if(!p){pnInfo('Выберите принтер','error');return}let s=pnSet();s.printer=p;try{localStorage.setItem('pn_set',JSON.stringify(s))}catch(e){}let [pc,...rest]=p.split('|');try{await pnApi('/api/pn-print',{file:f.name,pc,printer:rest.join('|'),copies:+v('pn_c'+i)||1});pnInfo('Отправлено на '+pc,'ok');pnLoad()}catch(e){}}
async function pnDrop(i){try{await pnApi('/api/pn-inbox-drop',{file:PN.data.inbox[i].name});pnLoad()}catch(e){}}
async function pnScan(){let s=v('pn_scanner');if(!s){pnInfo('Нет сканера на связи','error');return}pnSave();let [pc,...rest]=s.split('|');let b=document.getElementById('pn_scan_btn');b.disabled=true;setTimeout(()=>b.disabled=false,3000);try{await pnApi('/api/pn-scan',{pc,scanner:rest.join('|'),dpi:+v('pn_dpi'),mode:v('pn_mode'),bright:+v('pn_bright'),contrast:+v('pn_contrast'),area:v('pn_area')});pnInfo('Скан заказан на '+pc+' — лист появится в пачке','ok');pnLoad()}catch(e){}}
async function pnBatch(action,name){try{let x=await pnApi('/api/pn-batch',{action,name:name||'',format:v('pn_format')});if(x.file)pnInfo('Сохранено: '+x.file,'ok');pnLoad()}catch(e){}}
pnCheck();
async function fcInit(){let d=document.getElementById('fc_date');if(!d.value)d.value=new Date().toLocaleDateString('sv-SE');try{let x=await api('/api/fc-state');let s=document.getElementById('fc_save');s.value=x.save_dir;s.placeholder=x.default_dir;s=document.getElementById('fc_all');s.value=x.all_dir;s.placeholder=x.default_all_dir}catch(e){fcInfo(e.message,'error')}}
async function fcPick(id){let el=document.getElementById(id);try{let x=await api('/api/pick-path',{kind:'folder',initial:el.value||el.placeholder});if(x.path)el.value=x.path}catch(e){document.getElementById('fc_cfg_info').textContent=e.message}}
async function fcSave(){let inf=document.getElementById('fc_cfg_info');try{await api('/api/fc-settings',{save_dir:v('fc_save'),all_dir:v('fc_all')});inf.className='note ok';inf.textContent='Сохранено'}catch(e){inf.className='note error';inf.textContent=e.message}}
async function fcRun(abs){let b=document.getElementById('fc_go');b.disabled=true;document.getElementById('fc_btns').classList.add('hidden');document.getElementById('fc_result').innerHTML='';fcInfo('Формирую в АБС…');try{let x=await api('/api/fc-run',{date:v('fc_date'),abs:!!abs});FC.file=x.file;document.getElementById('fc_btns').classList.remove('hidden');let name=x.file.split(/[\\/]/).pop();
let bad=x.checks.filter(c=>!c.ok),h='';if(bad.length)h='<div class="note error">Разница не 0: '+bad.map(c=>c.cur+' '+ovoMoney(c.diff)).join(', ')+'</div>';if(x.bad.length)h+='<div class="note error">АБС не дала число в ячейках: '+esc(x.bad.join(', '))+'</div>';if(x.errors&&x.errors.length)h+='<div class="note error">Не сохранено: '+esc(x.errors.join('; '))+'</div>';document.getElementById('fc_result').innerHTML=h;
if(!abs)fcInfo(name+' — загрузите его в АБС «по шаблону»','ok');else fcInfo(name+' — сохранён: '+(x.saved||[]).length+' файла(ов), открыт в Excel','ok')}catch(e){fcInfo(e.message,'error')}b.disabled=false}
async function fcOpen(){try{await api('/api/fc-open',{file:FC.file})}catch(e){fcInfo(e.message,'error')}}
async function ovoOpen(){try{await api('/api/ovo-open',{book:OVO.book})}catch(e){ovoInfo(e.message,'error')}}
async function ovoPrint(){ovoInfo('Печатаю…');try{await api('/api/ovo-print',{book:OVO.book,sheet:OVO.sheet,printer:v('ovo_printer')});ovoInfo('Отправлено на печать: '+v('ovo_printer'),'ok')}catch(e){ovoInfo(e.message,'error')}}
async function inOpen(){try{await api('/api/inn-open',{file:INN.result})}catch(e){inInfo(e.message,'error')}}
async function tcPick(){try{let x=await api('/api/tcheck-pick',{file:window.__tcFile||''});if(!x.cancel)tcShow(x)}catch(e){tcInfo(e.message,'error')}}
function tcCells(c){if(c.diff==null)return '<td class="n">'+tcFmt(c.treasury)+'</td><td class="n">—</td><td class="n">нет отчёта АБС</td>';let ok=Math.abs(c.diff)<0.01;return '<td class="n">'+tcFmt(c.treasury)+'</td><td class="n">'+tcFmt(c.abs)+'</td><td class="n">'+(ok?'<span class="ok">✔ сошлось</span>':tcFmt(c.diff))+'</td>'}
function tcCls(c){return c.diff==null||Math.abs(c.diff)<0.01?'':'dup'}
function tcErr(t){return t?'<p class="error">'+nfEsc(t)+'. Эта часть не сверена — остальное ниже сверено.</p>':''}
function tcRow(c,label){return '<tr class="'+tcCls(c)+'"><td>'+label+'</td><td>'+c.currency+'</td>'+tcCells(c)+'</tr>'}
async function tcRun(){let d=v('tc_day');if(!window.__tcFile||!d){tcInfo('Выберите файл и день','error');return}let r=document.getElementById('tc_result');r.innerHTML='';tcInfo('Сверяю: остатки корсчетов и «Общий отчет по депозитам» (до минуты)…');
try{let x=await api('/api/tcheck-run',{file:window.__tcFile,date:d});let er=x.errors||{},part=er.corr||er.liabilities||er.pnl;tcInfo((x.ok?(part?'Сверено частично, в сверенном всё сошлось':'Всё сошлось'):'Есть расхождения'+(part?' (сверено частично)':''))+' ('+x.file+', '+x.day+')',x.ok&&!part?'ok':'error');
let h='<h2>Корсчета</h2>'+tcErr(er.corr)+'<table class="tp"><tr><th>Банк</th><th>Вал.</th><th>Казначейство</th><th>АБС</th><th>Разница (АБС − казн.)</th></tr>'+x.corr.map(c=>tcRow(c,nfEsc(c.bank))).join('')+'</table>';
h+='<h2>Итого обязательств</h2>'+tcErr(er.liabilities)+'<table class="tp"><tr><th></th><th>Вал.</th><th>Казначейство</th><th>АБС (5 продуктов)</th><th>Разница (АБС − казн.)</th></tr>'+x.liabilities.map(c=>tcRow(c,'Итого')).join('')+'</table>';
h+='<h2>Операционные доходы и расходы</h2>'+tcErr(er.pnl)+'<table class="tp"><tr><th></th><th>Казначейство</th><th>АБС (выписки)</th><th>Разница (АБС − казн.)</th></tr>'+x.pnl.map(c=>'<tr class="'+tcCls(c)+'"><td>'+c.label+'</td>'+tcCells(c)+'</tr>').join('')+'</table>';
x.liabilities.filter(c=>c.details.length).forEach(c=>{h+='<details><summary>Откуда разница по '+c.currency+' (клиенты, у кого суммы не совпали)</summary><p class="note">Счета филиалов (Запад, БФ) в сверку не входят — в АБС они на '+tcFmt(c.branches)+'</p><table class="tp"><tr><th>Клиент</th><th>Казначейство</th><th>АБС</th><th>Разница</th></tr>'+c.details.map(t=>'<tr><td>'+nfEsc(t.name)+'</td><td class="n">'+tcFmt(t.treasury)+'</td><td class="n">'+tcFmt(t.abs)+'</td><td class="n">'+tcFmt(t.diff)+'</td></tr>').join('')+'</table></details>'});
r.innerHTML=h}catch(e){tcInfo(e.message,'error')}}
let pmRows={pm:[],gr:[]},pmStateP=null;const PM_KIND={pm:'clearing',gr:'gross'};
function pmInfo(k,t,c='note'){let e=document.getElementById(k+'_info');e.className=c;e.textContent=t}
function pmAll(k,on){document.querySelectorAll('.'+k+'_ck').forEach(c=>c.checked=on);pmCount(k)}
function pmCount(k){let rows=pmRows[k],n=document.querySelectorAll('.'+k+'_ck:checked').length,all=document.getElementById(k+'_all');if(all){all.checked=rows.length>0&&n===rows.length;all.indeterminate=n>0&&n<rows.length}document.getElementById(k+'_count').textContent='отмечено: '+n+' из '+rows.length+', с БИК из перечня: '+rows.filter(r=>r.flag).length}
function pmPrinted(k){try{return JSON.parse(localStorage.getItem(k+'_printed_'+v(k+'_date'))||'[]')}catch(e){return[]}}
function pmIds(k){return[...document.querySelectorAll('.'+k+'_ck:checked')].map(c=>+c.dataset.i).sort((a,b)=>a-b).map(i=>pmRows[k][i].id)}
function pmOnlyNew(k){let p=pmPrinted(k);document.querySelectorAll('.'+k+'_ck').forEach(c=>{let r=pmRows[k][+c.dataset.i];c.checked=!r.flag&&!p.includes(r.id)});pmCount(k)}
function pmRender(k){let rows=pmRows[k],box=document.getElementById(k+'_box');box.classList.toggle('hidden',!rows.length);let p=pmPrinted(k),fresh=p.length?rows.filter(r=>!p.includes(r.id)).length:0;
document.getElementById(k+'_new').innerHTML=p.length?(fresh?'<b class="error">Новых после печати: '+fresh+'</b> <button class="tp-small" data-k="'+k+'" onclick="pmOnlyNew(this.dataset.k)">Отметить только новые</button>':'<span class="ok">Новых после печати нет</span>'):'';
document.getElementById(k+'_table').innerHTML='<table class="tp pm-t"><tr><th><input type="checkbox" id="'+k+'_all" data-k="'+k+'" title="Отметить все / снять все" onchange="pmAll(this.dataset.k,this.checked)"></th><th>Время</th><th>№</th><th>Отправитель</th><th>Получатель</th><th>БИК</th><th>Сумма</th><th>Статус</th></tr>'+rows.map((r,i)=>[r,i]).reverse().map(([r,i])=>{let done=p.includes(r.id),cls=r.flag?'dup':done?'pm-done':p.length?'pm-fresh':'';return '<tr'+(cls?' class="'+cls+'"':'')+'><td><input type="checkbox" class="'+k+'_ck" data-k="'+k+'" data-i="'+i+'"'+(r.flag?'':' checked')+' onchange="pmCount(this.dataset.k)"></td><td>'+esc(r.time)+'</td><td>'+esc(r.no)+'</td><td title="'+esc(r.account)+'">'+esc(r.sender)+'</td><td title="'+esc(r.receiver_account)+'">'+esc(r.receiver)+'</td><td>'+esc(r.bik)+(r.flag?' <b>⚠ '+esc(r.flag||'в перечне')+'</b>':'')+'</td><td class="n">'+tpFmt(r.amount)+'</td><td>'+esc(r.status)+(r.no_print?' · <b>не печатается — приносят сами</b>':'')+(done?' · напечатана':p.length?' · <b>новая</b>':'')+'</td></tr>'}).join('')+'</table>';pmCount(k)}
function pmBranches(b){document.getElementById('pm_br_box').classList.toggle('hidden',!b.length);let un=b.filter(r=>r.unconfirmed).length,bad=b.filter(r=>r.flag).length;
document.getElementById('pm_br_info').innerHTML='Платежей филиалов: '+b.length+'. '+(un?'<b class="error">Не подтверждены: '+un+'</b>':'<span class="ok">Все подтверждены</span>')+'. '+(bad?'<b class="error">С БИК из перечня: '+bad+'</b>':'<span class="ok">БИК из перечня нет</span>');
document.getElementById('pm_branches').innerHTML='<table class="tp pm-t"><tr><th>Филиал</th><th>Время</th><th>№</th><th>Отправитель</th><th>Получатель</th><th>БИК</th><th>Сумма</th><th>Статус</th></tr>'+b.slice().reverse().map(r=>'<tr'+(r.flag?' class="dup"':'')+'><td>'+esc(r.office)+'</td><td>'+esc(r.time)+'</td><td>'+esc(r.no)+'</td><td title="'+esc(r.account)+'">'+esc(r.sender)+'</td><td title="'+esc(r.receiver_account)+'">'+esc(r.receiver)+'</td><td>'+esc(r.bik)+(r.flag?' <b>⚠ '+esc(r.flag)+'</b>':'')+'</td><td class="n">'+tpFmt(r.amount)+'</td><td>'+(r.unconfirmed?'<b class="error">'+esc(r.status)+' — не подтверждена</b>':esc(r.status))+'</td></tr>').join('')+'</table>'}
function pmBiksShow(b){['pm','gr'].forEach(k=>document.getElementById(k+'_biks').value=Object.entries(b).map(([n,s])=>n+' '+s).join(String.fromCharCode(10)))}
function pmState(){return pmStateP||(pmStateP=api('/api/payments-state').then(x=>{['pm','gr'].forEach(k=>{let p=document.getElementById(k+'_printer');p.innerHTML='';x.printers.forEach(n=>p.add(new Option(n,n)));p.value=x.default;try{let s=localStorage.getItem('st_printer');if(s&&x.printers.includes(s))p.value=s}catch(e){}});pmBiksShow(x.biks);return x}).catch(e=>{pmStateP=null;['pm','gr'].forEach(k=>pmInfo(k,e.message,'error'))}))}
async function pmLoad(k){try{pmInfo(k,'Загружаю журнал из АБС…');await pmState();let x=await api('/api/payments-list',{date:v(k+'_date'),kind:PM_KIND[k]});pmRows[k]=x.rows;pmBiksShow(x.biks);pmRender(k);if(k==='pm')pmBranches(x.branches||[]);let rows=pmRows[k],bad=rows.filter(r=>r.flag).length;pmInfo(k,rows.length?'Платежей: '+rows.length+(bad?'. С БИК из перечня: '+bad+' — выделены, не отмечены':'. БИК из перечня нет'):'За этот день исходящего '+(k==='gr'?'гросса':'клиринга')+' нет',bad?'error':'ok')}catch(e){pmInfo(k,e.message,'error')}}
async function pmSaveBiks(k){let e=document.getElementById(k+'_biks_info');try{let x=await api('/api/payments-biks-save',{text:v(k+'_biks')});e.className='ok';e.textContent='Сохранено: '+Object.keys(x.biks).length+' БИК';pmBiksShow(x.biks);for(const t of ['pm','gr'])if(pmRows[t].length)pmLoad(t)}catch(er){e.className='error';e.textContent=er.message}}
async function pmRun(k,preview){let ids=pmIds(k);if(!ids.length){pmInfo(k,'Ничего не отмечено','error');return}let p=v(k+'_printer');try{localStorage.setItem('st_printer',p)}catch(e){}let w=preview?window.open('about:blank'):null;try{pmInfo(k,preview?'Собираю…':'Собираю и печатаю…');let x=await api('/api/payments-print',{date:v(k+'_date'),ids,printer:p,preview,kind:PM_KIND[k]});if(w)w.location='/statements-preview.pdf?'+Date.now();if(!preview){try{localStorage.setItem(k+'_printed_'+v(k+'_date'),JSON.stringify([...new Set([...pmPrinted(k),...ids])]))}catch(e){}pmRender(k)}pmInfo(k,(preview?'Собрано':'Отправлено на печать')+': платёжек '+x.payments+', листов '+x.pages+(x.own?', не печатались (приносят сами): '+x.own:'')+(x.notes.length?'. Не получилось: '+x.notes.join('; '):''),x.notes.length?'error':'ok')}catch(e){if(w)w.close();pmInfo(k,e.message,'error')}}
async function pmBook(overwrite){let ids=pmIds('pm');try{pmInfo('pm','Записываю в книгу «Проплаты»…');let x=await api('/api/payments-book',{date:v('pm_date'),ids,overwrite});if(x.filled){if(confirm('Лист '+x.sheet+' в книге «Проплаты» уже заполнен. Заменить его данные?'))return pmBook(true);pmInfo('pm','Не записано: лист уже заполнен');return}let b=Object.entries(x.branches).map(([n,s])=>n+' '+s.count+' шт.').join(', ');pmInfo('pm','Записано в лист '+x.sheet+(x.created?' (лист создан)':'')+': клиентов '+x.clients+', платёжек '+x.payments+'; '+b+(x.open_error?'. Книга не открылась сама: '+x.open_error:'. Книга открыта в Excel.'),'ok')}catch(e){pmInfo('pm',e.message,'error')}}
// «Запросы ГСФР»
let GF={req:null,res:null};
async function gfApi(p,d){let r=await fetch(p,{method:'POST',headers:deptHdr(),body:JSON.stringify(d||{})});let x=await r.json();if(r.status===401){if(noAbs())throw Error(NOABS_MSG);showLogin(x.error)}if(!r.ok){let e=Error(x.error||'Ошибка');e.old=!!x.need_old_login;throw e}return x}
function gfInfo(t,c){let e=document.getElementById('gf_info');e.textContent=t||'';e.className='note'+(c?' '+c:'')}
async function gfInit(){/* список обновляем при каждом заходе на вкладку: СКК кладёт новые запросы в R:\ALL\СКК */try{let x=await api('/api/gsfr-list'),s=document.getElementById('gf_req'),keep=GF.req&&GF.req.path;s.innerHTML=x.requests.map(r=>'<option value="'+esc(r.path)+'">'+(r.inbox?'НОВЫЙ: ':r.answered?'✓ ':'')+esc(r.name.replace(/\.docx$/i,''))+' — '+esc(r.folder)+'</option>').join('');let n=x.requests.filter(r=>r.inbox).length;document.getElementById('gf_new').textContent=n?'Новых в ALL\\СКК: '+n:'';if(keep&&[...s.options].some(o=>o.value===keep)){s.value=keep;return}if(!x.requests.length)gfInfo('В папке '+x.root+' запросов не нашёл','error');else if(!keep)gfParse(s.value)}catch(e){gfInfo(e.message,'error')}}
async function gfPick(){try{let x=await api('/api/gsfr-pick');if(x.path)gfParse(x.path)}catch(e){gfInfo(e.message,'error')}}
async function gfOpen(){if(GF.req)try{await api('/api/gsfr-open',{path:GF.req.path})}catch(e){gfInfo(e.message,'error')}}
function gfRow(p){let t=document.getElementById('gf_rows'),tr=t.insertRow(-1);tr.innerHTML='<td><select class="gf_k" style="width:70px">'+['физ','юр','ИП','счёт','тел'].map(k=>'<option'+(k===p.kind?' selected':'')+'>'+k+'</option>').join('')+'</select></td><td><input class="gf_n" style="width:300px"></td><td><input class="gf_i" style="width:130px"></td><td><input class="gf_b" style="width:90px"></td><td><input class="gf_a" style="width:140px"></td><td><input class="gf_x" style="width:150px" title="Не ищется — только для справки"></td><td><button type="button" title="Убрать строку" onclick="this.closest(\'tr\').remove()">✕</button></td>';tr.querySelector('.gf_n').value=p.name||'';tr.querySelector('.gf_i').value=p.inn||'';tr.querySelector('.gf_b').value=p.birth||'';tr.querySelector('.gf_a').value=p.account||'';tr.querySelector('.gf_x').value=p.other||''}
async function gfParse(path){document.getElementById('gf_result').innerHTML='';document.getElementById('gf_ans_box').classList.add('hidden');gfInfo('Читаю запрос…');try{let x=await api('/api/gsfr-parse',{path});GF.req=x;GF.res=null;let s=document.getElementById('gf_req');if(![...s.options].some(o=>o.value===path)){let o=document.createElement('option');o.value=path;o.textContent=x.name;s.prepend(o)}s.value=path;document.getElementById('gf_head').innerHTML='<b>№'+esc(x.no||'?')+' от '+esc(x.date||'?')+'</b> · период: '+esc(x.period||'не указан (все сведения)')+' · лиц: '+x.items.length;document.getElementById('gf_old').checked=!!x.old_abs;let t=document.getElementById('gf_rows');while(t.rows.length>1)t.deleteRow(1);x.items.forEach(gfRow);if(!x.items.length)gfRow({kind:'физ'});if(x.keywords){gfInfo('Это запрос по ключевым словам (мониторинг сообщений в переводах), лиц в нём нет — программа такое не ищет. Ниже готов обычный ответ «не выявлены»; если что-то нашли — поправьте текст.','warn');GF.res=null;document.getElementById('gf_ans').value='Настоящим на запрос ГСФР №'+(x.no||'')+' от '+(x.date||'')+'г., сообщаем, что указанные в запросе ключевые слова в данных не выявлены.';document.getElementById('gf_ans_box').classList.remove('hidden')}else gfInfo(x.items.length?'':'Лиц в ворде не нашёл — впишите вручную','warn')}catch(e){gfInfo(e.message,'error')}}
function gfPeople(){return [...document.querySelectorAll('#gf_rows tr')].slice(1).map(tr=>({kind:tr.querySelector('.gf_k').value,name:tr.querySelector('.gf_n').value.trim(),inn:tr.querySelector('.gf_i').value.replace(/\D/g,''),birth:tr.querySelector('.gf_b').value.trim(),account:tr.querySelector('.gf_a').value.replace(/\D/g,'')})).filter(p=>p.name||p.inn||p.account)}
const GF_PART=['уулу','уулы','улуу','улы','кызы','кизи','гызы','угли','оглы','оглу'];function gfNorm(s){return String(s||'').toLowerCase().replace(/ё/g,'е').replace(/ө/g,'о').replace(/ү/g,'у').replace(/ң/g,'н').replace(/\(.*?\)/g,' ').replace(/[^a-zа-яөүң0-9 ]/g,' ').split(/\s+/).filter(w=>w&&!GF_PART.includes(w))}
const GF_CUR={'417':'KGS','840':'USD','643':'RUB','978':'EUR','398':'KZT','156':'CNY','860':'UZS','949':'TRY','826':'GBP','756':'CHF'};function gfCur(c){c=String(c||'').trim();return GF_CUR[c]||c}
function gfInn(s){let m=String(s||'').match(/\d{12,}/g);return m?m[m.length-1]:''}/* в АБС «AN3256912 / 21706199500035» — берём ИНН, без паспорта */
function gfBirthInn(inn){inn=String(inn||'').replace(/\D/g,'');return inn.length===14&&'12'.includes(inn[0])?inn.slice(1,3)+'.'+inn.slice(3,5)+'.'+inn.slice(5,9):''}
function gfInnClose(a,b){if(a.length!==b.length)return false;let d=0;for(let i=0;i<a.length;i++)if(a[i]!==b[i])d++;return d===1}
function gfMatch(p,h){/* приоритет (заказчик 26.10.2026): 1) ИНН/ПИН, 2) ФИО/название, 3) дата рождения; ИНН другой — другой человек */if(p.kind==='тел')return String(h.how||'').startsWith('телефон')?{r:1,ok:1,t:'телефон совпал'}:{r:6,ok:0,t:'похож'};let pi=String(p.inn||''),hi=gfInn(h.inn);if(pi.length>=12&&pi===hi)return {r:1,ok:1,t:'ИНН совпал'+(gfSameName(p,h)?'':' (ФИО в АБС другое — могло смениться)')};if(p.account&&(h.accounts||[]).some(a=>a.account===p.account))return {r:2,ok:1,t:'счёт совпал'};let same=gfSameName(p,h),pb=p.birth||gfBirthInn(pi),hb=h.birth||gfBirthInn(hi),yr=hb.length===4||pb.length===4;let bd=pb&&hb&&(pb===hb||(yr&&pb.slice(-4)===hb.slice(-4)));if(pi.length>=12&&hi.length>=12)return {r:gfInnClose(pi,hi)?3:8,ok:0,t:gfInnClose(pi,hi)?'ИНН отличается на 1 цифру — опечатка?':'ИНН другой — скорее тёзка'};if(same&&bd)return {r:4,ok:1,t:yr?'ФИО и год рождения совпали':'ФИО и дата рождения совпали'};if(same)return {r:5,ok:0,t:pb&&hb?'ФИО совпало, дата рождения другая':'совпало только ФИО'};return {r:6,ok:0,t:'похож'}}
const GF_IP=['ип','чп','индивидуальный','предприниматель'],GF_ORG=['осоо','ооо','оао','зао','тоо','оо','одо','ао','ип','чп','общество','с','ограниченной','дополнительной','ответственностью','открытое','закрытое','акционерное','общественное','объединение'];
function gfSameName(p,h){/* ИП/ЧП и «Общество с ограниченной ответственностью» не мешают; «Исакова К.А.» — инициалы по первым буквам (заказчик 04.11.2026) */let pn=gfNorm(p.name),hn=gfNorm(h.name);if(p.kind==='юр'&&!GF_IP.includes(pn[0])){let core=pn.filter(w=>!GF_ORG.includes(w)).join(' ');return !!core&&hn.filter(w=>!GF_ORG.includes(w)).join(' ').includes(core)}pn=pn.filter(w=>!GF_IP.includes(w));hn=hn.filter(w=>!GF_IP.includes(w));let eq=(a,b)=>a===b||a.length===1&&b[0]===a;return pn.length>=2&&hn.length>=2&&(pn[0]===hn[0]&&eq(pn[1],hn[1])&&(!pn[2]||pn[2].length>1||!hn[2]||hn[2][0]===pn[2])||pn[0]===hn[1]&&pn[1]===hn[0])}
function gfHits(p){return [...(p.abs||[]).map(a=>({...a,src:'АБС'})),...(p.old||[]).map(a=>({...a,src:'старая АБС '+a.branch}))].map((a,k)=>({a,k,m:gfMatch(p,a)})).sort((x,y)=>x.m.r-y.m.r||x.k-y.k).map(x=>x.a)}
function gfAccText(h,old){let a=h.accounts||[];if(h.payer)return 'плательщик без счёта: '+h.docs+' док. с '+h.first+' по '+h.last;if(!a.length)return 'счетов нет';let by={};a.forEach(x=>{let k=x.account;(by[k]=by[k]||{account:k,cur:[],opened:x.opened,closed:x.closed,office:x.office,docs:0,first:x.first||'',last:x.last||''});let cu=gfCur(x.currency);if(cu&&!by[k].cur.includes(cu))by[k].cur.push(cu);if(old){by[k].docs+=x.docs||0;if(x.last>by[k].last)by[k].last=x.last}});return Object.values(by).map(x=>'№ '+x.account+(x.cur.length?' ('+x.cur.join(', ')+')':'')+(x.opened?' откр. '+x.opened:'')+(x.closed?', закр. '+x.closed:'')+(x.office?' — '+x.office+' (массив счетов)':'')+(old?(x.docs?', документов '+x.docs+', последний '+x.last:', движений нет'):'')).join('; ')}
async function gfCheck(){let people=gfPeople();if(!people.length)return gfInfo('Список пуст','error');let old=document.getElementById('gf_old').checked;gfInfo('Ищу '+people.length+' в АБС'+(old?' и в старой АБС':'')+'…');document.getElementById('gf_result').innerHTML='';try{let x=await gfApi('/api/gsfr-check',{people,old});GF.res=x;gfShow()}catch(e){if(e.old){document.getElementById('gf_login_msg').textContent=e.message;document.getElementById('gf_login_box').classList.remove('hidden');document.getElementById('gf_lg').focus();gfInfo('')}else gfInfo(e.message,'error')}}
async function gfOldLogin(ev){ev.preventDefault();let pw=document.getElementById('gf_pw'),login=v('gf_lg'),password=pw.value;pw.value='';document.getElementById('gf_login_box').classList.add('hidden');gfInfo('Вход в старую АБС…');try{await api('/api/gsfr-old-login',{login,password});gfCheck()}catch(e){gfInfo(e.message,'error')}}
function gfShow(){let x=GF.res,found=0,h='<table class="tp"><tr><th>#</th><th>Из запроса</th><th>Где</th><th>Найдено</th><th>Счета</th><th>в ответ</th></tr>';x.people.forEach((p,i)=>{let hits=gfHits(p);let who='<b>'+esc(p.name||'—')+'</b><br><span class="note">'+esc([p.kind,p.inn&&'ИНН '+p.inn,p.birth&&p.birth+' г.р.',p.account&&'счёт '+p.account].filter(Boolean).join(', '))+'</span>';if(!hits.length){h+='<tr><td>'+(i+1)+'</td><td>'+who+'</td><td colspan="4"><span class="ok">не найден</span>'+(p.old===null?' <span class="note">(старую АБС не смотрел)</span>':'')+'</td></tr>';return}found++;hits.forEach((a,j)=>{let mm=gfMatch(p,a),s=mm.ok?mm.t:'';h+='<tr'+(s?'':' class="rep" title="Совпало только частично — проверьте, тот ли это человек"')+'>'+(j?'':'<td rowspan="'+hits.length+'">'+(i+1)+'</td><td rowspan="'+hits.length+'">'+who+'</td>')+'<td>'+esc(a.src)+'</td><td>'+esc(a.name)+'<br><span class="note">'+esc([a.code&&'код '+a.code,a.inn&&'ИНН '+a.inn,(a.birth||gfBirthInn(a.inn))&&(a.birth||gfBirthInn(a.inn))+(String(a.birth).length===4?' г. рожд.':' г.р.'),mm.t].filter(Boolean).join(', '))+'</span></td><td>'+esc(gfAccText(a,a.src!=='АБС'))+'</td><td><input type="checkbox" class="gf_use" data-p="'+i+'" data-h="'+j+'" style="width:auto"'+(s?' checked':'')+' onchange="gfText()"></td></tr>'})});h+='</table>';if(x.old_error)h+='<p class="error">'+esc(x.old_error)+'</p>';if((x.warnings||[]).length)h+='<p class="note">Старая АБС, не все базы ответили: '+esc(x.warnings.join('; '))+'</p>';document.getElementById('gf_result').innerHTML=h;gfInfo('Готово: найдено по '+found+' из '+x.people.length+'. Порядок: сначала совпавшие по ИНН, потом по ФИО и дате рождения. Жёлтые — совпало только частично, проверьте.','ok');document.getElementById('gf_ans_box').classList.remove('hidden');gfText()}
function gfKind(x,h){/* «ЗАО СК "АЛМА-ИНШУРЕНС", Накопительный депозит Злато ФКУ , USD, 24 мес.» → «Накопительный депозит Злато ФКУ» */let nm=gfNorm(h.name).join(' ');let k=String(x.name||'').split(',').map(s=>s.trim()).filter(s=>s&&!/^[A-Z]{3}$/.test(s)&&!/^\d+\s*мес/.test(s)&&!(nm&&gfNorm(s).join(' ')===nm)&&!/^(ОсОО|ООО|ОАО|ЗАО|ИП|ОО|ТОО)\b/i.test(s)).join(', ');return k||'счет'}
function gfAnsAcc(h,old){if(h.payer)return ['проходит плательщиком: '+h.docs+' док. с '+h.first+' по '+h.last];let by={};(h.accounts||[]).forEach(x=>{let k=x.account;let b=by[k]=by[k]||{account:k,cur:[],opened:x.opened,closed:x.closed,kind:gfKind(x,h),docs:0,last:''};let cu=gfCur(x.currency);if(cu&&!b.cur.includes(cu))b.cur.push(cu);if(x.opened&&(!b.opened||gfYmd(x.opened)<gfYmd(b.opened)))b.opened=x.opened;if(old){b.docs+=x.docs||0;if((x.last||'')>b.last)b.last=x.last}});return Object.values(by).map(b=>{let s=b.kind.charAt(0).toUpperCase()+b.kind.slice(1)+' за №'+b.account+(b.cur.length?' ('+b.cur.join(', ')+')':'')+(b.opened?' был открыт '+b.opened+'г.':'')+(b.closed?' и закрыт '+b.closed+'г.':'');if(old)s+=b.docs?' Документов по счету '+b.docs+', последний '+b.last+'.':' Операций по счету не было.';return s})}
function gfYmd(d){d=String(d||'');return d.slice(6)+d.slice(3,5)+d.slice(0,2)}
function gfText(){let x=GF.res,r=GF.req||{},blocks=[],found=0;x.people.forEach((p,i)=>{let hits=gfHits(p);let use=[...document.querySelectorAll('.gf_use[data-p="'+i+'"]:checked')].map(c=>hits[+c.dataset.h]);if(!use.length)return;found++;let a0=use[0],b=p.birth||a0.birth||gfBirthInn(p.inn||a0.inn),inn=p.inn||gfInn(a0.inn);let who=p.kind==='тел'?'Номер телефона '+p.name+' указан у клиента '+a0.name+(a0.birth?', '+a0.birth+' г.р.':'')+(gfInn(a0.inn)?', ИНН '+gfInn(a0.inn):''):(p.name||a0.name)+(b&&p.kind!=='юр'?', '+b+' г.р.':'')+(inn?', ИНН '+inn:'');let acc=[];use.forEach(a=>{let old=a.src!=='АБС',ph=gfAnsAcc(a,old);let pre=old?'В старой АБС (ОДБ'+(a.branch?', '+a.branch:'')+'): ':'';if(!ph.length)acc.push(pre+(old?'есть в системе, однако данных по счетам нет.':'есть в системе, счетов нет.'));else ph.forEach((s,k)=>acc.push((k?'':pre)+s))});if(acc.length===1)blocks.push(who+': '+acc[0].charAt(0).toLowerCase()+acc[0].slice(1));else blocks.push(who+':',...acc)});let head='Настоящим на запрос ГСФР №'+(r.no||'')+' от '+(r.date||'')+'г., сообщаем, что относительно лиц, указанных в данном запросе ';document.getElementById('gf_ans').value=!found?head+'никаких сведений не имеется.':found===x.people.length?head+'сведения имеются:\n'+blocks.join('\n'):head+'никаких сведений не имеется, кроме:\n'+blocks.join('\n')}
async function gfAnswer(pr,rep){let r=GF.req,inf=document.getElementById('gf_ans_info');if(!r)return;inf.className='note';inf.textContent='Сохраняю…';try{let x=await api('/api/gsfr-answer',{path:r.path,lines:document.getElementById('gf_ans').value.split('\n').map(s=>s.trim()).filter(Boolean),open:!pr,print:!!pr,replace:!!rep});if(x.exists){if(x.request&&x.request!==r.path){r.path=x.request;gfInit()}if(confirm('Ответ '+x.name+' уже есть. Заменить его новым?\n(Если старый правили в Word — эти правки пропадут.)'))return gfAnswer(pr,true);inf.className='note';inf.textContent='Не заменял: '+x.name+' остался прежним';return}if(x.request&&x.request!==r.path){r.path=x.request;gfInit()}inf.className='note ok';inf.textContent='Сохранено в архив: '+x.path+(pr?(x.printed?' — отправлено на печать':' — напечатать не удалось ('+x.print_error+'), откройте и напечатайте сами'):' — открываю в Word')}catch(e){inf.className='note error';inf.textContent=e.message}}
async function gfReprint(){let r=GF.req,inf=document.getElementById('gf_ans_info');if(!r)return;try{let x=await api('/api/gsfr-print',{path:r.path});inf.className='note ok';inf.textContent='Отправлено на печать: '+x.path}catch(e){inf.className='note error';inf.textContent=e.message}}
// «Запросы ПССИ»: партия писем (папка PDF) → должники → новая АБС → «ОТВЕТ ПССИ.docx»
let PQ={b:null,rows:[],res:null,v:{i:-1,z:0,cache:{},got:{},mk:{},prog:0}};
const PQ_ORG=/^(ОсОО|ОАО|ЗАО|ООО|ОО|КХ|ЧП|ОДО|ТОО|ГП)(\s|«|$)/;
function pqInfo(t,c){let e=document.getElementById('pq_info');e.textContent=t||'';e.className='note'+(c?' '+c:'')}
async function pqInit(){try{let x=await api('/api/pssi-list'),s=document.getElementById('pq_batch'),keep=PQ.b&&PQ.b.path;s.innerHTML=x.batches.map(b=>'<option value="'+esc(b.path)+'">'+(b.inbox?'НОВЫЙ (R:\\ALL) ':'')+(b.answered.length?'✓ ':'')+esc(b.name)+' — писем '+b.letters+(b.numbers?' (№'+esc(b.numbers)+')':'')+'</option>').join('');if(x.errors&&x.errors.length)pqInfo(x.errors.join('; '),'error');if(keep&&[...s.options].some(o=>o.value===keep)){s.value=keep;return}if(!x.batches.length)return pqInfo('В папке '+x.root+' партий не нашёл','error');let last=pqLast();/* где закрыли — туда и возвращаемся (заказчик 04.11.2026) */if(last&&x.batches.some(b=>b.name===last.name))return pqParse(x.batches.find(b=>b.name===last.name).path,last);if(!x.batches[0].answered.length)pqParse(x.batches[0].path);else{s.selectedIndex=-1;pqInfo('Выберите партию')}}catch(e){pqInfo(e.message,'error')}}
async function pqParse(path,last){if(PQ.v.sv)pqSaveNow();clearTimeout(PQ.v.ms);PQ.base=null;PQ.res=null;PQ.rows=[];PQ.v={i:-1,z:0,cache:{},got:{},mk:{},prog:0};document.getElementById('pq_view').classList.add('hidden');['pq_found_box','pq_ans_box'].forEach(i=>document.getElementById(i).classList.add('hidden'));document.getElementById('pq_table').innerHTML='';document.getElementById('pq_head').textContent='';pqInfo('Читаю письма…');try{let x=await api('/api/pssi-parse',{path});PQ.b=x;document.getElementById('pq_batch').value=path;document.getElementById('pq_arch').classList.toggle('hidden',!x.inbox);PQ.base=x.people;PQ.me=x.me;PQ.mine=Object.assign({pc:x.me.pc,seq:0,clock:0,at:'',edits:{},del:{},add:[],seen:{}},x.mine||{},{user:x.me.user});PQ.peers={};PQ.alive={};PQ.rows=pqMerge();if(x.mine&&!x.mine.seq)pqSaveMine(0);document.getElementById('pq_saved').textContent='';let lift=PQ.rows.filter(p=>p.lift_only).length,chk=PQ.rows.filter(p=>p.check).length,bads=[];/* по документам: «с.3 определение — лиц 2» / «лиц: не определён (ручная проверка)» (заказчик 02.11.2026) */let dl=x.letters.map((l,li)=>'<b>ПССИ '+esc(l.no)+'</b>: '+l.docs.map(d=>{let bad=/ручная/.test(d.status),s='<a target="_blank" href="'+pqHref(l.file,d.page)+'" onclick="pqGo(PQ.b.letters['+li+'].file,'+d.page+');return false">с.'+d.page+(d.pages>1?'–'+(d.page+d.pages-1):'')+'</a> '+esc(d.kind)+' — '+esc(d.status);if(bad)bads.push('ПССИ '+esc(l.no)+' '+s.split('</a>')[0]+'</a>');return bad?'<span class="error">'+s+'</span>':s}).join('; ')).join('<br>'),man=bads.length;document.getElementById('pq_head').innerHTML='<b>№'+esc(x.numbers||'?')+' от '+esc(x.date||'?')+'</b> · писем '+x.letters.length+' · лиц '+PQ.rows.length+(lift?' (снятие ареста '+lift+')':'')+(x.answered.length?' · <span class="ok">✓ ответ есть</span>':'')+(man?' · <span class="error">вручную: '+bads.join(', ')+'</span>':'')+(Object.keys(PQ.mine.edits).length||Object.keys(PQ.mine.del).length||PQ.mine.add.length?' · <a href="#" onclick="pqReset();return false">убрать мои правки</a>':'')+' · <details style="display:inline"><summary style="display:inline;cursor:pointer;color:#2457a6">документы</summary><div>'+dl+'</div></details>';pqTable();/* «Проверить в АБС» — разово, не сохраняется: старый итог мешал листать письма (заказчик 05.11.2026) */let li=last?PQ.rows.findIndex(r=>r.id===last.id):-1;if(li>=0&&last.file&&x.letters.some(l=>l.file===last.file)){PQ.v.i=li;pqGo(last.file,last.page||1);setTimeout(()=>pqScrollRow(li),300)}else if(PQ.rows.length)pqSel(0);else if(x.letters.length)pqGo(x.letters[0].file,1);setTimeout(()=>document.getElementById('pq_view').scrollIntoView({block:'start'}),50);pqPoll();pqInfo(!PQ.rows.length?'Должников не нашёл':chk?'Проверить по письму: '+chk:'',PQ.rows.length&&!chk?'':'error')}catch(e){pqInfo(e.message,'error')}}
function pqSave(){/* правки партии — в файл этого ПК, через 0,7 с после последней (заказчик 03.11.2026) */pqLbl();clearTimeout(PQ.v.sv);PQ.v.sv=setTimeout(pqSaveNow,700)}
function pqSaveNow(){let v=PQ.v;clearTimeout(v.sv);v.sv=0;if(!PQ.b||!PQ.base)return;let path=PQ.b.path;if(pqDiff())pqSaveMine(0)}
addEventListener('pagehide',()=>{if(!PQ.b||!PQ.base)return;let ch=pqDiff();if(ch||PQ.v.ms){PQ.mine.seq++;navigator.sendBeacon('/api/pssi-mine',JSON.stringify({path:PQ.b.path,mine:PQ.mine}))}});
/* ПССИ вдвоём-втроём (заказчик 04.11.2026): общий список партии (PQ.base, с номерами строк id) + правки каждого ПК
   (PQ.mine — свои, PQ.peers — чужие, файлы в папке партии на R:). Поле строки — по последней правке (часы Лэмпорта c:
   у 03 часы отстают, время ПК не годится); удалённая кем-то строка убрана у всех; просмотренные строки — seen. */
const PQ_F=['name','birth','inn','use'];
function pqMerge(){let fs=[PQ.mine,...Object.values(PQ.peers)],rows=PQ.base.map(r=>({...r})),dl={},ad=[];fs.forEach(f=>{Object.keys(f.del||{}).forEach(id=>dl[id]=1);(f.add||[]).forEach(a=>ad.push({...a,pc:f.pc}))});ad.sort((a,b)=>a.c-b.c||(a.pc<b.pc?-1:a.pc>b.pc?1:0));ad.forEach(a=>{let k=rows.findIndex(r=>r.id===a.after);if(a.after&&k<0)k=rows.length-1;rows.splice(k+1,0,{...a.row,id:a.id,_add:a.pc})});let at={};rows.forEach(r=>at[r.id]=r);fs.forEach(f=>{Object.entries(f.edits||{}).forEach(([id,e])=>{let r=at[id];if(!r)return;Object.entries(e).forEach(([k,[val,c]])=>{let w=r['_c'+k];if(!w||c>w[0]||c===w[0]&&f.pc>w[1]){r['_c'+k]=[c,f.pc];r[k]=val}})})});rows.forEach(r=>{let by=null;PQ_F.forEach(k=>{let w=r['_c'+k];delete r['_c'+k];if(w&&(!by||w[0]>by[0]))by=w});r._by=by?by[1]:'';r._seen=fs.filter(f=>f.seen&&f.seen[r.id]||f.edits&&f.edits[r.id]||r._add===f.pc).map(f=>f.pc)});PQ.snap={};rows=rows.filter(r=>!dl[r.id]);rows.forEach(r=>{let o={};PQ_F.forEach(k=>o[k]=r[k]);PQ.snap[r.id]=o});return rows}
function pqDiff(){/* что человек поменял в списке после последнего сведения — в свои правки */let m=PQ.mine,sn=PQ.snap,ch=0,ids=new Set(),prev='',v=(x,k)=>x[k]==null?'':x[k];if(!sn)return 0;PQ.rows.forEach(r=>{if(!r.id){r.id=m.pc+':'+(++m.clock);let row={};Object.keys(r).forEach(k=>{if(k[0]!=='_'&&k!=='id')row[k]=r[k]});m.add.push({id:r.id,after:prev,c:m.clock,row});let o={};PQ_F.forEach(k=>o[k]=r[k]);sn[r.id]=o;r._seen=[m.pc];ch=1}else{let o=sn[r.id];if(o)PQ_F.forEach(k=>{if(v(r,k)!==v(o,k)){(m.edits[r.id]=m.edits[r.id]||{})[k]=[r[k],++m.clock];o[k]=r[k];r._by=m.pc;ch=1}})}ids.add(r.id);prev=r.id});Object.keys(sn).forEach(id=>{if(!ids.has(id)){m.del[id]=++m.clock;delete sn[id];ch=1}});return ch}
function pqSaveMine(ms){/* свой файл правок на R:; ms — подождать (выбор строки меняется часто) */let v=PQ.v;clearTimeout(v.ms);v.ms=setTimeout(()=>{v.ms=0;if(!PQ.b||!PQ.base)return;let path=PQ.b.path,e=document.getElementById('pq_saved');PQ.mine.seq++;v.wrote=Date.now();api('/api/pssi-mine',{path,mine:PQ.mine}).then(x=>{if(PQ.b&&PQ.b.path===path){e.className='note';e.textContent=' · сохранено '+x.saved.slice(-5)}},er=>{e.className='note error';e.textContent=' · правки не сохранились: '+er.message})},ms)}
function pqName(pc){if(pc===PQ.mine.pc)return 'вы';let f=PQ.peers[pc],u=(f&&f.user)||pc;return u.split(/\s+/)[0]}
async function pqPoll(){/* раз в 5 с — чужие правки; свой файл — хотя бы раз в 20 с (по нему другие видят, что вы здесь) */let v=PQ.v;clearTimeout(PQ.poll);PQ.poll=setTimeout(pqPoll,5000);if(!PQ.b||!PQ.base||document.hidden||document.getElementById('tab_pssi').classList.contains('hidden'))return;let path=PQ.b.path;if(Date.now()-(v.wrote||0)>20000&&!v.ms)pqSaveMine(0);let x;try{x=await api('/api/pssi-peers',{path})}catch(e){return}if(!PQ.b||PQ.b.path!==path||!PQ.base)return;let ch=0,now=Date.now();x.peers.forEach(f=>{if(!f.pc||f.pc===PQ.mine.pc)return;let o=PQ.peers[f.pc],a=PQ.alive[f.pc];if(!a||a.seq!==f.seq)PQ.alive[f.pc]={seq:f.seq,t:a?now:0};if(!o||o.clock!==f.clock)ch=1;PQ.peers[f.pc]=f;PQ.mine.clock=Math.max(PQ.mine.clock,f.clock||0)});if(ch){if(pqDiff())pqSaveMine(0);pqApply(pqMerge())}else pqPeerMarks()}
function pqApply(rows){/* сведённый список на экран: строки те же — меняем только поля (кроме того, где сейчас курсор), иначе перерисовка */let old=PQ.rows,v=PQ.v,cur=old[v.i]&&old[v.i].id,same=old.length===rows.length&&old.every((r,k)=>r.id===rows[k].id),t=document.getElementById('pq_table');if(same){rows.forEach((r,k)=>{let o=old[k],tr=t.querySelector('tr[data-i="'+k+'"]');if(!tr)return;let ins=tr.querySelectorAll('textarea,input:not([type=checkbox])'),cb=tr.querySelector('input[type=checkbox]');[['name',ins[0]],['birth',ins[1]],['inn',ins[2]]].forEach(([f,el])=>{if(el&&(r[f]||'')!==(o[f]||'')&&document.activeElement!==el){el.value=r[f]||'';if(f==='name')pqNameFit(el)}});if(cb&&!!r.use!==!!o.use)cb.checked=!!r.use});PQ.rows=rows;pqCount();pqPeerMarks()}else{PQ.rows=rows;let k=rows.findIndex(r=>r.id===cur);v.i=k>=0?k:Math.min(v.i,rows.length-1);pqTable()}}
function pqPeerMarks(){/* кто что проверил и кто где сейчас; счёт «проверено … из …» */let t=document.getElementById('pq_table'),now=Date.now(),here={},cnt={},all=0;Object.entries(PQ.peers).forEach(([pc,f])=>{let a=PQ.alive[pc];if(f.at&&a&&a.t&&now-a.t<60000)(here[f.at]=here[f.at]||[]).push(pqName(pc))});let trs={};t.querySelectorAll('tr[data-i]').forEach(tr=>trs[tr.dataset.i]=tr);PQ.rows.forEach((r,k)=>{let sn=r._seen||[],oth=sn.filter(pc=>pc!==PQ.mine.pc);if(sn.length)all++;sn.forEach(pc=>cnt[pc]=(cnt[pc]||0)+1);let tr=trs[k];if(!tr)return;tr.classList.toggle('pq-me',sn.includes(PQ.mine.pc));tr.classList.toggle('pq-oth',oth.length>0);tr.classList.toggle('pq-at',!!here[r.id]);let w=tr.querySelector('.pq-who'),txt=(here[r.id]?'смотрит: '+here[r.id].join(', '):'')+(r._by&&r._by!==PQ.mine.pc?(here[r.id]?'; ':'')+'правил: '+pqName(r._by):!here[r.id]&&oth.length?'проверил: '+oth.map(pqName).join(', '):'');if(w&&w.textContent!==txt)w.textContent=txt});let names=Object.keys(cnt).sort((a,b)=>a===PQ.mine.pc?-1:b===PQ.mine.pc?1:cnt[b]-cnt[a]),e=document.getElementById('pq_team');if(e)e.textContent=all?'проверено '+all+' из '+PQ.rows.length+(names.length>1||names[0]!==PQ.mine.pc?': '+names.map(pc=>pqName(pc)+' '+cnt[pc]).join(', '):''):''}
function pqLast(){try{return JSON.parse(localStorage.getItem('pq_last')||'null')}catch(e){return null}}
function pqSeen(){/* открыли строку и перешли к другой — она просмотрена; где вы сейчас — видят другие */let v=PQ.v,m=PQ.mine,r=PQ.rows[v.i];if(!m||!PQ.b)return;let id=r&&r.id||'';if(id===m.at)return;let pr=PQ.rows.find(x=>x.id===m.at);if(pr&&!m.seen[pr.id]){m.seen[pr.id]=++m.clock;if(!(pr._seen||[]).includes(m.pc))pr._seen=[...(pr._seen||[]),m.pc]}m.at=id;pqPeerMarks();pqSaveMine(2000);try{localStorage.setItem('pq_last',JSON.stringify({name:PQ.b.name,id,file:v.file,page:v.page}))}catch(e){}}
async function pqReset(){if(!PQ.b||!confirm('Убрать ваши правки по этой партии (правки коллег останутся)?'))return;clearTimeout(PQ.v.sv);PQ.v.sv=0;let m=PQ.mine;m.edits={};m.del={};m.add=[];try{m.seq++;await api('/api/pssi-mine',{path:PQ.b.path,mine:m});await api('/api/pssi-state',{path:PQ.b.path,drop:true})}catch(e){return pqInfo(e.message,'error')}pqParse(PQ.b.path)}
function pqHref(file,page){return '/pssi.pdf?path='+encodeURIComponent(PQ.b.path)+'&file='+encodeURIComponent(file)+'#page='+page}
function pqTable(){let h='<table class="tp"><tr><th>#</th><th title="Брать в ответ">✓</th><th>ФИО / наименование</th><th>Дата рожд.</th><th>ИНН</th><th title="Письмо и страница; нажмите — покажет слева">Откуда</th><th></th></tr>';PQ.rows.forEach((p,i)=>{let src=pqSrc(p.sources,i);h+='<tr data-i="'+i+'" onclick="pqSel('+i+')"'+(p.check?' class="rep" title="Проверьте по письму вручную"':'')+'><td>'+(i+1)+'<div class="pq-who"></div></td><td><input type="checkbox" style="width:auto"'+(p.use?' checked':'')+' onchange="PQ.rows['+i+'].use=this.checked;pqCount();pqSave()"></td><td><textarea class="pq_n" rows="1" style="width:190px" placeholder="ФИО" oninput="pqNameFit(this);PQ.rows['+i+'].name=this.value;pqSave()" onchange="PQ.rows['+i+'].name=this.value.replace(/\\s+/g,\' \').trim();pqSave()">'+esc(p.name)+'</textarea>'+(p.check?' <span class="error" title="'+esc(p.check)+'">⚠</span>':'')+'</td><td><input style="width:76px" value="'+esc(p.birth||'')+'" oninput="PQ.rows['+i+'].birth=this.value.trim();pqSave()"></td><td><input class="pq_inn" style="width:108px" value="'+esc(p.inn||'')+'" oninput="PQ.rows['+i+'].inn=this.value.replace(/\\D/g,\'\');pqSave()"></td><td>'+src+'</td><td><button type="button" title="Убрать строку" onclick="event.stopPropagation();PQ.rows.splice('+i+',1);pqTable();pqSave()">✕</button></td></tr>'});let box=document.getElementById('pq_table'),st=box.scrollTop;PQ.v.prog=Date.now();box.innerHTML=h+'</table>';pqFitAll(box);box.scrollTop=st;pqCount();pqMarkRows();pqPeerMarks();if(PQ.v.file)pqDraw()}
/* окошко письма слева (заказчик 02.11.2026): строка списка ↔ обведённое место на странице PDF; серая рамка — лицо уже выше в списке */
function pqFirst(p){let b=null;(p.sources||[]).forEach(s=>{if(!b||+s.letter<+b.letter||s.letter===b.letter&&(s.page<b.page||s.page===b.page&&(s.pos||0)<(b.pos||0)))b=s});return b}
function pqSel(i,k){let p=PQ.rows[i];if(!p)return;PQ.v.i=i;let s=k!=null?(p.sources||[])[k]:pqFirst(p);if(s)pqGo(s.file,s.page);else{pqMarkRows();pqCur()}}
function pqPick(i){PQ.v.i=i;pqCur();pqMarkRows();pqScrollRow(i)}
function pqUrl(f,p){return '/pssi-page.jpg?path='+encodeURIComponent(PQ.b.path)+'&file='+encodeURIComponent(f)+'&page='+p}
function pqData(f,p){let v=PQ.v,k=f+'|'+p;if(!v.cache[k])v.cache[k]=api('/api/pssi-page',{path:PQ.b.path,file:f,page:p}).then(d=>v.got[k]=d,e=>{delete v.cache[k];throw e});return v.cache[k]}
async function pqGo(file,page){/* письмо листается подряд, как PDF: все страницы одна под другой, картинки грузятся по мере прокрутки */let v=PQ.v;if(!PQ.b||!file)return;document.getElementById('pq_view').classList.remove('hidden');v.page=page;v.go=page;if(v.file!==file){v.file=file;pqBar(1);let d;try{d=await pqData(file,page)}catch(e){v.file=null;document.getElementById('pq_vnote').innerHTML='<span class="error">'+esc(e.message)+'</span>';return}if(v.file!==file)return;v.land=d.landscape;v.ratios=d.ratios||[];v.wide=null;let h='';(d.ratios||[]).forEach((r,k)=>{h+='<div class="pq-pg" data-p="'+(k+1)+'"><img loading="lazy" decoding="async" style="aspect-ratio:'+r+'" src="'+pqUrl(file,k+1)+'" onload="pqImg(this,'+(k+1)+')" alt=""><div class="pq-mk"></div><div class="pq-tx" onclick="pqTxClick(event)"></div><span class="pq-no">с.'+(k+1)+'</span></div>'});let L=PQ.b.letters,li=L.findIndex(l=>l.file===file),nx=L[li+1];h+='<div class="note" style="text-align:center;padding:14px;cursor:pointer"'+(nx?' onclick="pqNext(1)">Конец письма. Крутите дальше или нажмите — <b>ПССИ '+esc(nx.no)+'</b>':'>Конец последнего письма партии')+'</div>';document.getElementById('pq_vbox').innerHTML=h;pqWidth()}pqFit(page);pqBar();pqNote();pqMarkRows();pqCur();pqScroll();pqData(file,page).then(()=>{pqDrawPage(page);pqNote();pqScroll()},()=>{})}
function pqImg(img,p){let v=PQ.v,f=v.file;pqData(f,p).then(()=>{if(v.file!==f)return;pqDrawPage(p);if(p===v.page)pqNote();pqScroll()},()=>{})}
function pqRects(ws,offs,at,len){let g=[];ws.forEach((w,k)=>{if(!w[4]||offs[k]>=at+len||offs[k]+w[4]<=at)return;let b=g[g.length-1];if(b&&Math.abs(w[1]-b[1])<(b[3]-b[1])*.6&&w[0]>=b[0]){b[1]=Math.min(b[1],w[1]);b[2]=Math.max(b[2],w[2]);b[3]=Math.max(b[3],w[3])}else g.push(w.slice(0,4))});return g}
function pqDrawPage(pg){let v=PQ.v,d=v.got[v.file+'|'+pg],el=document.querySelector('#pq_vbox .pq-pg[data-p="'+pg+'"] .pq-mk');if(!d||!el)return;let offs=[],n=0;d.words.forEach(w=>{offs.push(n);n+=w[4]});let h='',mk=[];PQ.rows.forEach((p,i)=>{let f=pqFirst(p);(p.sources||[]).forEach(s=>{if(s.file!==v.file||s.page!==pg)return;let r=f&&f!==s;(s.marks||[]).forEach((m,j)=>pqRects(d.words,offs,m[0],m[1]).forEach((b,q)=>{if(!j&&!q)mk.push([b[1]/1000,i]);h+='<div data-i="'+i+'" class="pq-m'+(r?' pq-rep':'')+(p.check?' pq-chk':'')+(i===v.i?' pq-cur':'')+(j?' pq-more':'')+'"'+(!j&&!q?' data-f="1"':'')+' style="left:'+(b[0]/10-.4)+'%;top:'+(b[1]/10-.3)+'%;width:'+((b[2]-b[0])/10+.8)+'%;height:'+((b[3]-b[1])/10+.6)+'%" title="'+esc('№'+(i+1)+' '+(p.name||'ПИН '+p.inn)+(r?' — уже выше в списке (впервые: ПССИ '+f.letter+' с.'+f.page+')':''))+'" onclick="pqPick('+i+')">'+(!j&&!q?'<b>№'+(i+1)+(r?' — уже выше':'')+'</b>':'')+'</div>'}))})});PQ.rows.forEach((p,i)=>{/* ИНН из списка — тоже обвести на странице, где лицо (заказчик 05.11.2026) */let n=(p.inn||'').replace(/\D/g,'');if(n.length<10||!(p.sources||[]).some(s=>s.file===v.file&&s.page===pg))return;d.words.forEach(w=>{if(w[5]&&String(w[5]).replace(/\D/g,'').includes(n))h+='<div data-i="'+i+'" class="pq-m pq-inn'+(i===v.i?' pq-cur':'')+'" style="left:'+(w[0]/10-.4)+'%;top:'+(w[1]/10-.3)+'%;width:'+((w[2]-w[0])/10+.8)+'%;height:'+((w[3]-w[1])/10+.6)+'%" title="ИНН №'+(i+1)+'" onclick="pqPick('+i+')"></div>'})});el.innerHTML=h;v.mk[v.file+'|'+pg]=mk;pqLbl();pqWords(pg)}
function pqLbl(){/* над рамкой выбранного лица в письме — ФИО и ИНН из списка, чтобы сравнить с текстом скана (заказчик 05.11.2026) */let v=PQ.v,p=PQ.rows[v.i],box=document.getElementById('pq_vbox');box.querySelectorAll('.pq-lbl').forEach(e=>e.remove());if(!p)return;let sel='[data-i="'+v.i+'"]',lb=t=>'<span class="pq-lbl">'+esc(t)+'</span>',done=new Set();box.querySelectorAll('.pq-m[data-f]'+sel).forEach(m=>{m.insertAdjacentHTML('beforeend',lb(p.name||'(нет ФИО)'));/* ИНН подписываем один раз — у ближайшего к ФИО */let t=parseFloat(m.style.top),l=parseFloat(m.style.left),best=null,bd=1e9;m.parentNode.querySelectorAll('.pq-m.pq-inn'+sel).forEach(x=>{let d=Math.abs(parseFloat(x.style.top)-t)+Math.abs(parseFloat(x.style.left)-l)/2;if(d<bd){bd=d;best=x}});if(best&&!done.has(best)){done.add(best);best.insertAdjacentHTML('beforeend',lb(p.inn))}})}
function pqWords(pg){/* слова страницы прозрачным текстом поверх картинки — один раз на страницу; ширина слова подгоняется под картинку */let v=PQ.v,d=v.got[v.file+'|'+pg],el=document.querySelector('#pq_vbox .pq-pg[data-p="'+pg+'"] .pq-tx'),r=(v.ratios||[])[pg-1]||.7;if(!d||!el||el.dataset.on)return;el.dataset.on=1;el.style.height=(1000/r).toFixed(1)+'px';let h='',y=-1;d.words.forEach(w=>{if(!w[5])return;if(y>=0&&Math.abs(w[1]-y)>(w[3]-w[1])*.6)h+='<br>';y=w[1];h+='<span style="left:'+w[0]+'px;top:'+(w[1]/r).toFixed(1)+'px;font-size:'+((w[3]-w[1])/r*.92).toFixed(1)+'px" data-w="'+(w[2]-w[0])+'">'+esc(w[5])+' </span>'});el.innerHTML=h;requestAnimationFrame(()=>{let sp=[...el.children].filter(e=>e.dataset.w),ws=sp.map(e=>e.offsetWidth);sp.forEach((e,k)=>{if(ws[k])e.style.transform='scaleX('+(e.dataset.w/ws[k]).toFixed(3)+')'})})}
function pqTxClick(e){/* щелчок без выделения — как по рамке под словом */if(String(getSelection()).trim())return;let m=document.elementsFromPoint(e.clientX,e.clientY).find(x=>x.classList&&x.classList.contains('pq-m'));if(m)pqPick(+m.dataset.i)}
function pqDraw(){let v=PQ.v;Object.keys(v.got).forEach(k=>{let [f,p]=k.split('|');if(f===v.file)pqDrawPage(+p)});pqNote();pqMarkRows()}
function pqNote(){/* надпись — только когда надо смотреть глазами */let v=PQ.v,d=v.got[v.file+'|'+v.page],L=PQ.b.letters.find(l=>l.file===v.file)||{},doc=(L.docs||[]).find(x=>x.page<=v.page&&v.page<x.page+x.pages),bad=doc&&/ручная/.test(doc.status),on=PQ.rows.some(p=>(p.sources||[]).some(s=>s.file===v.file&&s.page===v.page)),t='';if(d&&!d.words.length)t='<span class="error">с.'+v.page+': скан без текста</span>';else if(d&&!on)t='<span class="'+(bad?'error':'')+'">с.'+v.page+': лиц нет'+(doc&&doc.kind?' ('+esc(doc.kind)+')':'')+'</span>';else if(bad)t='<span class="error">распознано не всё</span>';document.getElementById('pq_vnote').innerHTML=t}
function pqScroll(){/* после выбора строки — к её рамке (страница ещё грузится — пока к странице) */let v=PQ.v,box=document.getElementById('pq_vbox'),pg=box.querySelector('.pq-pg[data-p="'+v.go+'"]');if(!v.go||!pg)return;let img=pg.querySelector('img'),c=pg.querySelector('.pq-cur')||pg.querySelector('.pq-m'),ready=img.complete&&img.naturalWidth&&v.got[v.file+'|'+v.go];v.vprog=Date.now();if(c&&ready){box.scrollTop=pg.offsetTop+c.offsetTop-box.clientHeight/3;box.scrollLeft=Math.max(0,c.offsetLeft-30)}else box.scrollTop=pg.offsetTop;if(ready)v.go=0}
function pqViewScroll(){/* прокрутка письма — расчёт раз за кадр, не на каждое событие */let v=PQ.v;if(!v.raf)v.raf=requestAnimationFrame(pqLive)}
function pqTops(){/* верх и высота страниц — запоминаем; сбрасываем при смене письма, масштаба, размера окна */let v=PQ.v;if(!v.tops)v.tops=[...document.querySelectorAll('#pq_vbox .pq-pg')].map(d=>[d.offsetTop,d.offsetHeight]);return v.tops}
function pqLive(){/* живой список: у линии чтения (1/3 окошка) — страница и ближайшее лицо; строка этого лица выделена и крупнее */let v=PQ.v;v.raf=0;let now=Date.now();if(now-(v.vprog||0)<400||v.go&&now-(v.vprog||0)<3000)return;v.go=0;let box=document.getElementById('pq_vbox'),top=box.scrollTop,hh=box.clientHeight,y=top+hh/3,T=pqTops();if(!T.length)return;let lo=0,hi=T.length-1;while(lo<hi){let m=(lo+hi+1)>>1;if(T[m][0]<=y)lo=m;else hi=m-1}let p=lo+1,best=-1,bd=1e9;[p-1,p,p+1].forEach(q=>{let t=T[q-1],mk=v.mk[v.file+'|'+q];if(!t||!mk)return;mk.forEach(([f,i])=>{let a=t[0]+f*t[1];if(a<top||a>top+hh)return;let d=Math.abs(a-y);if(d<bd){bd=d;best=i}})});let pc=p!==v.page,ic=best>=0&&best!==v.i;if(!pc&&!ic)return;v.page=p;if(pc)pqFit(p);if(ic){v.i=best;pqCur()}if(pc){pqBar();pqNote()}pqMarkRows();if(ic)pqScrollRow(best);else pqFollow()}
function pqCur(){/* тёмно-синяя рамка — у выбранного лица на всех страницах, без перерисовки */let i=PQ.v.i,box=document.getElementById('pq_vbox');box.querySelectorAll('.pq-m.pq-cur').forEach(e=>{if(+e.dataset.i!==i)e.classList.remove('pq-cur')});box.querySelectorAll('.pq-m[data-i="'+i+'"]').forEach(e=>e.classList.add('pq-cur'));pqLbl();pqSeen()}
window.addEventListener('resize',()=>{PQ.v.tops=null});window.addEventListener('mouseup',()=>{if(PQ.v.drag){PQ.v.drag=0;PQ.v.hand=Date.now()}})
function pqFollow(){let v=PQ.v,k=PQ.rows.findIndex(p=>(p.sources||[]).some(s=>s.file===v.file&&s.page===v.page));if(k>=0)pqScrollRow(k)}
function pqBar(wait){/* письмо выбирается из списка; при листании меняется только номер страницы */let v=PQ.v,L=PQ.b.letters.find(l=>l.file===v.file)||{},bar=document.getElementById('pq_vbar'),key=PQ.b.path+'|'+v.file+(wait?'|w':''),pn='с.'+v.page+' из '+(L.pages||'?');if(bar.dataset.k===key){bar.querySelector('.pq-pn').textContent=pn;return}bar.dataset.k=key;bar.innerHTML='<select title="Письмо партии" onchange="pqGo(this.value,1);pqFollow()">'+PQ.b.letters.map(l=>'<option value="'+esc(l.file)+'"'+(l.file===v.file?' selected':'')+'>ПССИ '+esc(l.no)+' — '+l.pages+' с., лиц '+(l.people||0)+'</option>').join('')+'</select><button type="button" onclick="pqStep(-1)" title="Предыдущая страница">‹</button><b class="pq-pn">'+pn+'</b><button type="button" onclick="pqStep(1)" title="Следующая страница">›</button><button type="button" onclick="pqZoom(.8)" title="Мельче">−</button><button type="button" onclick="pqZoom(1.25)" title="Крупнее">+</button><button type="button" onclick="pqAddHere()" title="Добавить лицо с этой страницы">+ лицо</button><a target="_blank" href="'+pqHref(v.file,v.page)+'" title="Открыть PDF в новой вкладке">PDF</a>'+(wait?' <span class="note">…</span>':'')}
function pqEdge(e){/* дошли до низа письма и крутят дальше — следующее письмо (вверх у начала — предыдущее; заказчик 05.11.2026) */let v=PQ.v,box=e.currentTarget,L=PQ.b&&PQ.b.letters;if(!L||!v.file||!e.deltaY)return;let li=L.findIndex(l=>l.file===v.file),dn=e.deltaY>0,at=dn?box.scrollTop+box.clientHeight>=box.scrollHeight-2:box.scrollTop<=0,now=Date.now();if(!at||li<0||(dn?li>=L.length-1:li<=0)){v.edge=0;return}if(now-(v.edgeAt||0)>800)v.edge=0;v.edgeAt=now;if(++v.edge<3)return;v.edge=0;pqNext(dn?1:-1)}
function pqNext(k){let v=PQ.v,L=PQ.b.letters,n=L[L.findIndex(l=>l.file===v.file)+k];if(!n)return;pqGo(n.file,k>0?1:n.pages);pqFollow()}
function pqStep(k){let v=PQ.v,L=PQ.b.letters,li=L.findIndex(l=>l.file===v.file),p=v.page+k;if(li<0)return;if(p<1){if(!li)return;li--;p=L[li].pages}else if(p>L[li].pages){if(li>=L.length-1)return;li++;p=1}pqGo(L[li].file,p);pqFollow()}
function pqFit(p){/* альбомная страница — окошко шире (список уже), книжная — обычное; та же точка страницы остаётся у линии чтения */let v=PQ.v,w=((v.ratios||[])[p-1]||0)>1;if(w===v.wide)return;let box=document.getElementById('pq_vbox'),pg=box.querySelector('.pq-pg[data-p="'+p+'"]'),y=box.clientHeight/3,fr=pg?(box.scrollTop+y-pg.offsetTop)/(pg.offsetHeight||1):0;v.wide=w;PQ.v.prog=Date.now();document.getElementById('pq_view').style.flexBasis=w?'66%':'55%';document.getElementById('pq_table').classList.toggle('pq-wide',w);pqFitAll(document.getElementById('pq_table'));pqK();v.tops=null;if(pg)box.scrollTop=pg.offsetTop+fr*pg.offsetHeight-y}
function pqK(){/* размер прозрачного текста — от ширины страниц на экране */let v=PQ.v,box=document.getElementById('pq_vbox');box.style.setProperty('--k',(box.clientWidth*(v.z||1)/1000).toFixed(4))}
window.addEventListener('resize',()=>{if(PQ.v.file)pqK()})
function pqWidth(){let v=PQ.v,box=document.getElementById('pq_vbox'),pg=box.querySelector('.pq-pg[data-p="'+v.page+'"]'),fr=pg?(box.scrollTop-pg.offsetTop)/(pg.offsetHeight||1):0,z=v.z||1;box.querySelectorAll('.pq-pg').forEach(d=>d.style.width=(z*100)+'%');pqK();v.tops=null;if(pg){v.vprog=Date.now();box.scrollTop=pg.offsetTop+fr*pg.offsetHeight}}
function pqZoom(k){let v=PQ.v;if(!v.file)return;v.z=Math.min(4,Math.max(.5,(v.z||1)*k));pqWidth()}
function pqMarkRows(){/* меняем только строки, у которых отметка правда меняется */let v=PQ.v,t=document.getElementById('pq_table'),on=new Set();PQ.rows.forEach((p,i)=>{if((p.sources||[]).some(s=>s.file===v.file&&s.page===v.page))on.add(i)});t.querySelectorAll('tr.pq-on,tr.pq-sel').forEach(tr=>{let i=+tr.dataset.i;if(!on.has(i))tr.classList.remove('pq-on');if(i!==v.i)tr.classList.remove('pq-sel')});on.forEach(i=>{let tr=t.querySelector('tr[data-i="'+i+'"]');if(tr)tr.classList.add('pq-on')});let s=t.querySelector('tr[data-i="'+v.i+'"]');if(s)s.classList.add('pq-sel');if(v.fitI!==v.i){/* выбранная строка крупнее — пересчитать высоту ФИО */let o=t.querySelector('tr[data-i="'+v.fitI+'"] .pq_n');if(o)pqNameFit(o);if(s)pqNameFit(s.querySelector('.pq_n'));v.fitI=v.i}}
function pqNameFit(el){if(!el)return;el.style.height='auto';el.style.height=el.scrollHeight+2+'px'}
function pqFitAll(box){let a=[...box.querySelectorAll('.pq_n')];a.forEach(e=>e.style.height='auto');let h=a.map(e=>e.scrollHeight);a.forEach((e,k)=>e.style.height=h[k]+2+'px')}
function pqScrollRow(i){let box=document.getElementById('pq_table'),t=box.querySelector('tr[data-i="'+i+'"]');if(!t)return;let r=t.getBoundingClientRect(),b=box.getBoundingClientRect();if(r.top<b.top||r.bottom>b.bottom){PQ.v.prog=Date.now();box.scrollTop+=r.top-b.top-b.height/3}}
function pqListScroll(){/* листаете список — слева страница верхней видимой строки; только прокрутка рукой: окошко шире/уже перестраивает список, и он сам сдвигается (03.11.2026: 115→117 прыгало на 107) */let v=PQ.v;if(Date.now()-v.prog<800||!v.drag&&Date.now()-(v.hand||0)>1500)return;clearTimeout(PQ.v.t);PQ.v.t=setTimeout(()=>{let box=document.getElementById('pq_table'),b=box.getBoundingClientRect(),hit=[...box.querySelectorAll('tr[data-i]')].find(tr=>tr.getBoundingClientRect().top>=b.top-2);if(hit&&+hit.dataset.i!==PQ.v.i)pqSel(+hit.dataset.i)},300)}
function pqKey(e){let tr=e.target.closest&&e.target.closest('tr[data-i]');if(!tr||(e.key!=='ArrowDown'&&e.key!=='ArrowUp'))return;e.preventDefault();let j=+tr.dataset.i+(e.key==='ArrowDown'?1:-1);if(!PQ.rows[j])return;let col=[...tr.querySelectorAll('input')].indexOf(e.target);pqSel(j);pqScrollRow(j);let ins=document.querySelectorAll('#pq_table tr[data-i="'+j+'"] input');(ins[col]||ins[1]).focus()}
function pqAddHere(){/* должник на странице есть, а программа не нашла — строка с этой страницы, на своё место по порядку */let v=PQ.v,L=PQ.b.letters.find(l=>l.file===v.file)||{},no=+L.no||0,at=0;PQ.rows.forEach((p,i)=>{let f=pqFirst(p);if(f&&(+f.letter<no||+f.letter===no&&f.page<=v.page))at=i+1});PQ.rows.splice(at,0,{name:'',birth:'',inn:'',use:true,sources:[{letter:L.no,file:v.file,page:v.page,kind:'',check:'',pos:1e9,marks:[]}]});v.i=at;pqTable();pqSave();pqScrollRow(at);let t=document.querySelector('#pq_table tr[data-i="'+at+'"] .pq_n');if(t)t.focus()}
function pqCount(){document.getElementById('pq_count').textContent='в ответ: '+PQ.rows.filter(p=>p.use).length+' из '+PQ.rows.length}
function pqAdd(){PQ.rows.push({name:'',birth:'',inn:'',use:true,sources:[]});pqTable();pqSave();let t=document.querySelectorAll('#pq_table .pq_n');t[t.length-1].focus()}
function pqSrc(list,i){/* «1550 с.3» — в списке лиц: покажет слева (i — строка); ниже, в «Найдено в АБС», — письмо в новой вкладке */return (list||[]).map((s,k)=>'<a target="_blank" href="'+pqHref(s.file,s.page)+'"'+(i!=null?' onclick="event.stopPropagation();pqSel('+i+','+k+');return false"':'')+' title="'+esc((s.kind?s.kind+': ':'')+(s.snippet||''))+'">'+esc(s.letter)+' с.'+s.page+'</a>').join(', ')}
async function pqArchive(){if(!PQ.b)return;try{let x=await api('/api/pssi-archive',{path:PQ.b.path});PQ.b.path=x.path;PQ.b.inbox=false;document.getElementById('pq_arch').classList.add('hidden');await pqInit();pqInfo('Перенесено в архив: '+x.path+' (в R:\\ALL папка осталась)','ok')}catch(e){pqInfo(e.message,'error')}}
async function pqDownload(){let inf=document.getElementById('pq_ans_info'),lines=id=>document.getElementById(id).value.split('\n').map(s=>s.trim()).filter(Boolean);if(!PQ.b)return;inf.className='note';inf.textContent='Готовлю файл…';try{let x=await api('/api/pssi-answer-file',{path:PQ.b.path,names:lines('pq_names'),extra:lines('pq_extra')});let bin=atob(x.data),u=new Uint8Array(bin.length);for(let k=0;k<bin.length;k++)u[k]=bin.charCodeAt(k);let a=document.createElement('a');a.href=URL.createObjectURL(new Blob([u],{type:'application/vnd.openxmlformats-officedocument.wordprocessingml.document'}));a.download=x.name;document.body.appendChild(a);a.click();setTimeout(()=>{URL.revokeObjectURL(a.href);a.remove()},2000);inf.className='note ok';inf.textContent='Скачано: '+x.name+' — смотрите «Загрузки» браузера'}catch(e){inf.className='note error';inf.textContent=e.message}}
async function pqOpenAns(){let s=document.getElementById('pq_batch').value;if(s)try{await api('/api/pssi-open',{path:s})}catch(e){pqInfo(e.message,'error')}}
async function pqCheck(){let rows=PQ.rows.filter(p=>p.use&&(p.name.trim()||p.inn));if(!rows.length)return pqInfo('Список пуст','error');let res=[];document.getElementById('pq_found_box').classList.add('hidden');try{for(let k=0;k<rows.length;k+=40){pqInfo('Ищу в АБС: '+k+' из '+rows.length+'…');let part=rows.slice(k,k+40).map(p=>({name:p.name.trim(),birth:p.birth||'',inn:String(p.inn||'').replace(/\D/g,''),kind:PQ_ORG.test(p.name.trim())?'юр':'физ'}));let x=await api('/api/pssi-check',{people:part});x.people.forEach((p,j)=>p.sources=rows[k+j].sources||[]);res=res.concat(x.people)}PQ.res=res;pqShow()}catch(e){pqInfo(e.message,'error')}}
function pqMatch(p,a){/* как в ГСФР; «Акматов А.К.» — фамилия целиком и инициалы; другое отчество — скорее тёзка */let pn=gfNorm(p.name),hn=gfNorm(a.name),m=gfMatch(p,a);if(m.ok||p.kind==='юр')return m;if(pn.length>=2&&pn[1].length===1){if(pn[0]!==hn[0])return {r:8,ok:0,t:'фамилия другая'};let ini=pn.slice(1).every((c,k)=>!hn[k+1]||hn[k+1][0]===c);return ini?{r:5,ok:0,t:'совпали фамилия и инициалы'}:{r:8,ok:0,t:'инициалы другие'}}if(pn.length>=3&&hn.length>=3&&pn[2].slice(0,5)!==hn[2].slice(0,5)&&m.r>=4)return {r:7,ok:0,t:'отчество другое — скорее тёзка'};return m}
function pqShow(){let x=PQ.res,rows=[],idle=[];x.forEach((p,i)=>{(p.abs||[]).forEach(a=>{if(/^01\.01\.1900/.test(a.birth||''))a.birth=''});let hits=(p.abs||[]).map((a,k)=>({a,k,m:pqMatch(p,a)})).sort((u,w)=>u.m.r-w.m.r||u.k-w.k);if(!hits.length)return;/* ИНН совпал — клиент точно есть, даже без счетов (заказчик 02.11.2026): показываем, галочки нет — идёт в «не располагаем» */if(hits.some(y=>(y.a.accounts||[]).length||/^ИНН совпал/.test(y.m.t)))rows.push({p,i,hits});else idle.push(p.name+' → '+hits.map(y=>y.a.name+' ('+y.m.t+')').join('; '))});/* по порядку писем и страниц, как список лиц (заказчик 02.11.2026) */let h='<table class="tp"><tr><th>Из письма</th><th>В АБС</th><th>Счета</th><th>Кроме</th></tr>';rows.forEach(({p,i,hits})=>hits.forEach((y,j)=>{let a=y.a,mm=y.m,bd=a.birth||gfBirthInn(a.inn);h+='<tr'+(mm.ok?'':' class="rep" title="Совпало только частично — проверьте, тот ли это человек"')+'>'+(j?'':'<td rowspan="'+hits.length+'"><b>'+esc(p.name)+'</b><br><span class="note">'+esc(p.birth||'')+'</span> '+pqSrc(p.sources)+'</td>')+'<td>'+esc(a.name)+'<br><span class="note">'+esc(bd||'')+'</span> <span class="'+(mm.ok?'ok':'error')+'">'+esc(mm.t||'')+'</span></td><td>'+pqAccShort(a)+'</td><td><input type="checkbox" class="pq_use" data-p="'+i+'" data-h="'+y.k+'" style="width:auto" onchange="pqText();pqSave()"></td></tr>'}));h=rows.length?h+'</table>':'<p class="ok">Счетов ни у кого нет</p>';if(idle.length)h+='<details><summary>Без счетов: '+idle.length+'</summary><div class="note">'+idle.map(esc).join('<br>')+'</div></details>';document.getElementById('pq_found').innerHTML=h;document.getElementById('pq_found_box').classList.remove('hidden');document.getElementById('pq_ans_box').classList.remove('hidden');pqInfo('Проверено '+x.length+', со счетами '+rows.length,'ok');pqText()}
const PQ_MON=['января','февраля','марта','апреля','мая','июня','июля','августа','сентября','октября','ноября','декабря'];
function pqDob(d){let m=String(d||'').match(/^(\d\d)\.(\d\d)\.(\d{4})$/);return m?(+m[1])+' '+PQ_MON[+m[2]-1]+' '+m[3]+' года рождения':d?d+' г.р.':''}
function pqAcc(h){/* как в ответах отдела: есть открытые счета — пишем их; все закрыты — закрытые */let by={};(h.accounts||[]).forEach(x=>{let k=x.account;let b=by[k]=by[k]||{account:k,cur:[],opened:x.opened,closed:x.closed,kind:gfKind(x,h)};if(b.kind==='счет')b.kind=gfKind(x,h);let cu=gfCur(x.currency);if(cu&&!b.cur.includes(cu))b.cur.push(cu);if(x.opened&&(!b.opened||gfYmd(x.opened)<gfYmd(b.opened)))b.opened=x.opened});let all=Object.values(by),open=all.filter(b=>!b.closed);return (open.length?open:all).map(b=>(b.closed?'был открыт счет':'имеет счет')+' «'+b.kind+'»'+(b.cur.length?' ('+b.cur.join(', ')+')':'')+' за №'+b.account+(b.opened?(b.closed?' '+b.opened+'г.':', открыт '+b.opened+'г.'):'')+(b.closed?' и закрыт '+b.closed+'г.':''))}
function pqAccShort(h){/* счёт на строку: номер, валюта, открыт/закрыт */let by={};(h.accounts||[]).forEach(x=>{let b=by[x.account]=by[x.account]||{cur:[],opened:x.opened,closed:x.closed},cu=gfCur(x.currency);if(cu&&!b.cur.includes(cu))b.cur.push(cu)});let k=Object.keys(by);return k.length?k.map(n=>{let b=by[n];return '<b>'+esc(n)+'</b> '+esc(b.cur.join(', '))+(b.closed?' <span class="note">закрыт '+esc(b.closed)+'</span>':' <span class="ok">открыт'+(b.opened?' '+esc(b.opened):'')+'</span>')}).join('<br>'):'<span class="note">счетов нет</span>'}
function pqText(){/* «не располагаем» — лица без галочки «в Кроме»; отмеченные «в Кроме» — только там (заказчик 02.11.2026) */let x=PQ.res||[],extra=[],names=[];x.forEach((p,i)=>{let hits=p.abs||[],use=[...document.querySelectorAll('.pq_use[data-p="'+i+'"]:checked')].map(c=>hits[+c.dataset.h]);if(!use.length){let byInn=hits.find(a=>/^ИНН совпал/.test(pqMatch(p,a).t));names.push(p.name||(byInn&&byInn.name)||'ПИН '+p.inn);return}let a0=use[0],org=p.kind==='юр',b=p.birth||a0.birth||gfBirthInn(p.inn||a0.inn),inn=p.inn||gfInn(a0.inn);let acc=[];use.forEach(a=>acc.push(...pqAcc(a)));let s=(p.name||a0.name)+(!org&&b?', '+pqDob(b):'')+(org&&inn?', ИНН '+inn:'')+', '+(acc.length?acc.join('; '):'клиент банка, счетов нет');extra.push(/\.$/.test(s)?s:s+'.')});document.getElementById('pq_names').value=names.join('\n');document.getElementById('pq_extra').value=extra.join('\n');document.getElementById('pq_ans_head').textContent=(PQ.b&&PQ.b.head)||''}async function pqAnswer(rep){let inf=document.getElementById('pq_ans_info'),lines=id=>document.getElementById(id).value.split('\n').map(s=>s.trim()).filter(Boolean);if(!PQ.b)return;inf.className='note';inf.textContent='Сохраняю…';try{let x=await api('/api/pssi-answer',{path:PQ.b.path,names:lines('pq_names'),extra:lines('pq_extra'),open:true,replace:rep===true});if(x.exists){if(confirm('Ответ '+x.name+' уже есть. Заменить его новым?\n(Если старый правили в Word — эти правки пропадут.)'))return pqAnswer(true);inf.className='note';inf.textContent='Не заменял: '+x.name+' остался прежним';return}inf.className='note ok';inf.textContent='Сохранено: '+x.path+' — открываю в Word'}catch(e){inf.className='note error';inf.textContent=e.message}}
let DEPT={deps:{},tabs:[],all:''};
function deptName(){try{return localStorage.getItem('dept')||''}catch(e){return ''}}
function deptApply(){let n=deptName(),ids=DEPT.deps[n];document.getElementById('dept_btn').textContent='Отдел: '+(ids?n:'не выбран');if(!ids)return;let off=false;for(const t of DEPT.tabs){let b=document.getElementById('tabbtn_'+t.id),show=t.id==='main'||ids.includes(t.id);b.classList.toggle('dept-off',!show);if(!show&&b.classList.contains('on'))off=true}if(off)showTab('main')}
async function deptInit(){try{let x=await api('/api/dept-state',{});DEPT={deps:x.departments,tabs:x.tabs,all:x.all,folders:x.folders,paths:x.paths};deptApply();if(!DEPT.deps[deptName()])deptOpen()}catch(e){}}
function deptFill(sel){let s=document.getElementById('dept_sel');s.innerHTML=Object.keys(DEPT.deps).map(n=>'<option>'+esc(n)+'</option>').join('');s.value=sel in DEPT.deps?sel:DEPT.all;deptEdit()}
function deptOpen(){deptFill(deptName());document.getElementById('dept_cancel').classList.toggle('hidden',!DEPT.deps[deptName()]);document.getElementById('dept_info').textContent='';document.getElementById('dept_box').classList.remove('hidden')}
function deptClose(){document.getElementById('dept_box').classList.add('hidden')}
function deptEdit(){let n=document.getElementById('dept_sel').value,ids=DEPT.deps[n]||[],all=n===DEPT.all;document.getElementById('dept_tabs').innerHTML=DEPT.tabs.map(t=>'<label style="display:flex;flex-direction:row;align-items:center;gap:6px;font-weight:normal;margin:2px 0"><input type="checkbox" class="dept-cb" style="width:auto;margin:0" value="'+t.id+'"'+(ids.includes(t.id)||t.id==='main'?' checked':'')+(all||t.id==='main'?' disabled':'')+'> '+esc(t.title)+'</label>').join('');let p=DEPT.paths[n]||{};document.getElementById('dept_paths').innerHTML=DEPT.folders.map(f=>'<label style="font-weight:normal">'+esc(f.title)+'<span style="display:flex;gap:4px"><input class="dept-p" data-k="'+f.key+'" value="'+esc(p[f.key]||'')+'" placeholder="'+esc(f.default)+'" style="flex:1"><button type="button" onclick="deptPick(this)">…</button></span></label>').join('')}
async function deptPick(b){let el=b.previousElementSibling;try{let x=await api('/api/pick-path',{kind:'folder',initial:el.value||el.placeholder.replace('{year}',new Date().getFullYear())});if(x.path)el.value=x.path}catch(e){document.getElementById('dept_info').textContent=e.message}}
function deptChoose(e){e.preventDefault();try{localStorage.setItem('dept',document.getElementById('dept_sel').value)}catch(x){}deptClose();deptApply()}
async function deptPut(msg){let inf=document.getElementById('dept_info');try{let d={};for(const[k,v]of Object.entries(DEPT.deps))if(k!==DEPT.all)d[k]=v;let x=await api('/api/dept-save',{departments:d,paths:DEPT.paths});DEPT.deps=x.departments;DEPT.paths=x.paths;deptApply();inf.className='note ok';inf.textContent=msg}catch(e){inf.className='note error';inf.textContent=e.message}}
async function deptSave(){let n=document.getElementById('dept_sel').value;if(n!==DEPT.all)DEPT.deps[n]=[...document.querySelectorAll('.dept-cb:checked')].map(c=>c.value);let p={};for(const i of document.querySelectorAll('.dept-p'))if(i.value.trim())p[i.dataset.k]=i.value.trim();DEPT.paths[n]=p;await deptPut('Сохранено')}
async function deptAdd(){let n=document.getElementById('dept_new').value.trim();if(!n||n===DEPT.all)return;DEPT.deps[n]=DEPT.tabs.map(t=>t.id);await deptPut('Добавлен — отметьте вкладки и сохраните');document.getElementById('dept_new').value='';deptFill(n)}
async function deptDel(){let n=document.getElementById('dept_sel').value;if(n===DEPT.all)return;delete DEPT.deps[n];delete DEPT.paths[n];if(deptName()===n){try{localStorage.removeItem('dept')}catch(e){}}await deptPut('Удалён');deptFill(deptName());if(!DEPT.deps[deptName()])deptOpen()}
deptInit();function showTab(n){if(n==='passive')psInit();if(n==='payments'||n==='gross'){let d=document.getElementById(n==='gross'?'gr_date':'pm_date');if(!d.value)d.value=workday();pmState()}if(n==='tcheck'&&!window.__tcInit){window.__tcInit=1;tcState()}if(n==='accstmt')asState().then(csList);if(n==='statements')stInit();if(n==='topup'){tpDayLoad();tpSavedLoad()}if(n==='nbkr')nbInit();if(n==='main'){tpMoveTo('mn_topup_slot');tpDayLoad();tpSavedLoad();mainInit()}if(n==='topup')tpMoveTo('tab_topup');if(n==='nbforms')nfInit();if(n==='komis')kmInit();if(n==='daydocs')ddInit();if(n==='gsfr')gfInit();if(n==='pssi')pqInit();if(n==='ovo')ovoInit();if(n==='fc')fcInit();if(n==='mail')mlInit();if(n==='pn')pnInit();try{localStorage.setItem('last_tab',n)}catch(e){}document.body.classList.toggle('wide',n==='pssi'||n==='mail');for(const t of ['main','memorial','passive','statements','topup','nbkr','nbforms','accstmt','tcheck','payments','gross','komis','daydocs','gsfr','pssi','inn','ovo','fc','mail','pn']){document.getElementById('tab_'+t).classList.toggle('hidden',t!==n);document.getElementById('tabbtn_'+t).classList.toggle('on',t===n)}}
function setDefaults(){document.getElementById('fields').value=JSON.stringify(forms[v('standard')].defaults,null,2)}
function setOptions(id,options){let s=document.getElementById(id);s.innerHTML='';options.forEach(o=>s.add(new Option(o.label,o.value)))}
function render(q){let e=document.getElementById('queue');e.innerHTML='';q.forEach(t=>{let li=document.createElement('li');li.textContent=t.title+' ';for(const [s,d] of [['↑',-1],['↓',1],['Убрать',0]]){let b=document.createElement('button');b.textContent=s;b.onclick=async()=>{try{await api(d?'/api/move':'/api/remove',{index:t.index,direction:d});refresh()}catch(e){msg(e.message,'error')}};li.append(b)}e.append(li)})}
async function refresh(){let x=await api('/api/queue');render(x.queue)}
async function connect(){try{msg('Подключение…');await api('/api/connect',{login:v('login'),password:document.getElementById('password').value});document.getElementById('password').value='';msg('Подключено. Выберите филиал и загрузите сотрудников.')}catch(e){msg(e.message,'error')}}
async function add(kind,values){try{let x=await api('/api/add',{kind,values});refresh();if(x.summary)msg('В очередь: '+x.summary.added+'. Без проводок: '+x.summary.skipped+'.')}catch(e){msg(e.message,'error')}}
function addStatement(){add('statement',{customer_id:v('customer_id'),account_no:v('account_no'),currency_id:v('currency_id'),currency_name:v('currency_name'),start_date:v('statement_start'),end_date:v('statement_end'),output_format:v('statement_format')})}
function addStandard(){try{add('standard',{report_name:v('standard'),fields:JSON.parse(document.getElementById('fields').value)})}catch(e){msg('Некорректный JSON','error')}}
function renderMemorialUsers(){let box=document.getElementById('memorial_users'),selected=new Set([...box.querySelectorAll('input:checked')].map(x=>x.value)),q=v('memorial_filter').toLocaleLowerCase('ru-RU');box.innerHTML='';memorialUsers.filter(u=>u.name.toLocaleLowerCase('ru-RU').includes(q)).forEach(u=>{let label=document.createElement('label'),input=document.createElement('input');input.type='checkbox';input.value=u.id;input.checked=selected.has(u.id);label.append(input,document.createTextNode(' '+u.name));box.append(label)})}
async function loadMemorialUsers(){try{msg('Загрузка сотрудников…');let x=await api('/api/memorial-users',{branch_id:v('memorial_branch')});memorialUsers=x.users;renderMemorialUsers();msg('Сотрудники загружены')}catch(e){msg(e.message,'error')}}
function addMemorialOrder(){let users=[...document.querySelectorAll('#memorial_users input:checked')].map(x=>x.value);add('memorial_order',{branch_id:v('memorial_branch'),office_id:v('memorial_office'),start_date:v('memorial_start_date'),end_date:v('memorial_end_date'),users,print_after_download:document.getElementById('memorial_print').checked})}
let templates=[];
async function loadTemplates(){let x=await api('/api/templates');templates=x.templates;let s=document.getElementById('tpl_select');s.innerHTML='';templates.forEach(t=>s.add(new Option(t.name,t.name)));if(!templates.length)s.add(new Option('— шаблонов пока нет —',''));fillTemplate()}
async function fillTemplate(){let t=templates.find(x=>x.name===v('tpl_select'));if(!t)return;document.getElementById('tpl_name').value=t.name;document.getElementById('tpl_period').value=t.period;document.getElementById('tpl_output').value=t.output_dir;document.getElementById('memorial_branch').value=t.branch_id;document.getElementById('memorial_office').value=t.office_id;document.getElementById('memorial_print').checked=t.print;try{await loadMemorialUsers();let ids=new Set(t.users.map(u=>u.id));document.querySelectorAll('#memorial_users input').forEach(i=>i.checked=ids.has(i.value))}catch(e){}}
async function saveTemplate(){try{let ids=[...document.querySelectorAll('#memorial_users input:checked')].map(x=>x.value);let users=ids.map(id=>({id,name:(memorialUsers.find(u=>u.id===id)||{}).name||''}));await api('/api/template-save',{name:v('tpl_name'),branch_id:v('memorial_branch'),office_id:v('memorial_office'),users,period:v('tpl_period'),print:document.getElementById('memorial_print').checked,output_dir:v('tpl_output')});let n=v('tpl_name');let s=document.getElementById('tpl_select');let x=await api('/api/templates');templates=x.templates;s.innerHTML='';templates.forEach(t=>s.add(new Option(t.name,t.name)));s.value=n;msg('Шаблон «'+n+'» сохранён')}catch(e){msg(e.message,'error')}}
async function deleteTemplate(){try{if(!v('tpl_select'))return;await api('/api/template-delete',{name:v('tpl_select')});await loadTemplates();msg('Шаблон удалён')}catch(e){msg(e.message,'error')}}
async function runTemplate(){let r=document.getElementById('tpl_result');r.className='note';try{r.textContent='Формирую…';let x=await api('/api/template-run',{name:v('tpl_select')});r.className='ok';r.textContent=x.saved?('Готово за '+x.date+': скачано файлов — '+x.saved+(x.missing.length?'. Не найдены в АБС: '+x.missing.join(', '):'')+'.'):('За '+x.date+' проводок нет, файлы не скачивались.');refresh()}catch(e){r.className='error';r.textContent=e.message}}
function addTemplate(){add('template',{path:v('template_path'),date:v('template_date'),cache:document.getElementById('template_cache').checked,formula:document.getElementById('template_formula').checked})}
async function loadAdditional(){try{let x=await api('/api/additional');additional=x.items;let s=document.getElementById('additional');s.innerHTML='';additional.forEach((a,i)=>s.add(new Option((a.group? a.group+': ':'')+a.name,i)));msg('Каталог загружен')}catch(e){msg(e.message,'error')}}
function addAdditional(){let a=additional[+v('additional')];if(!a){msg('Сначала загрузите каталог','error');return}add('additional',{name:a.name,type:a.type,start:v('additional_start'),end:v('additional_end')})}
let passiveCfg=null,passiveUsers=[],passiveSel={rko:{},oka:{}};
const PASSIVE_PATHS=[['vu_dir','Папка файла «ву»','folder'],['vu_file','Имя файла «ву» ({date} = ДД.ММ.ГГГГ)',''],['books_dir','Папка книг «пассив …»','folder'],['book_file','Имя книги ({month} = месяц)',''],['actpass_file','Книга Actpass, куда копируется лист (пусто — не копировать)',''],['rates_template','Шаблон курсов и доходов (вал.xlsx)','file'],['backup_dir','Папка резервных копий','folder'],['work_dir','Папка временных отчётов','folder']];
const PASSIVE_RULES=[['vu_threshold','Порог клиентов из «ву»'],['balance_threshold','Порог остатков на р/с'],['requests_top','Сколько заявок брать'],['requests_exclude','Не брать в заявки (часть названия, через запятую)'],['client_groups','Группы р/счетов юр. лиц (через запятую)'],['ip_group','Группа счетов ИП («ИП» к ФИО)'],['person_groups','Внутр. проплаты: группы счетов физ. лиц (через запятую)'],['bank_groups','Внутр. проплаты: группы счетов банка (через запятую)'],['branch_id','Код филиала в АБС'],['office_id','Код отделения в АБС'],['currency_id','Код валюты (сом)'],['head_office','Головной офис в журнале «Клиринг/гросс»'],['statuses','Статусы переводов (через запятую)'],['exclude_balance_names','Не брать счета, в названии которых (через запятую)'],['branch_order','Порядок филиалов в остатках (по строке)'],['open_after','Открывать книгу после формирования (да/нет)'],['writer','Чем сохранять книгу: python (быстро) или excel']];
const esc=s=>String(s==null?'':s).replace(/&/g,'&amp;').replace(/"/g,'&quot;').replace(/</g,'&lt;');
async function pickPath(k,kind){let el=document.getElementById('pp_'+k);try{let x=await api('/api/pick-path',{kind,initial:el.value||el.placeholder});if(x.path)el.value=x.path}catch(e){document.getElementById('passive_cfg_result').textContent=e.message}}
async function loadPassiveSettings(){try{let x=await api('/api/passive-settings');passiveCfg=x.settings;let h='';for(const [k,l,kind] of PASSIVE_PATHS)h+='<label>'+l+'<span class="row" style="flex-wrap:nowrap"><input id="pp_'+k+'" value="'+esc(passiveCfg.paths[k])+'" placeholder="'+esc(x.resolved_paths[k])+'" style="flex:1">'+(kind?'<button type="button" title="Выбрать" onclick="pickPath(\''+k+'\',\''+kind+'\')">…</button>':'')+'</span></label>';document.getElementById('passive_paths').innerHTML=h;let r='';for(const [k,l] of PASSIVE_RULES){let v=passiveCfg.rules[k];r+='<label>'+l+(k==='branch_order'?'<textarea id="pr_'+k+'" spellcheck="false" style="height:70px">'+esc((v||[]).join('\n'))+'</textarea>':'<input id="pr_'+k+'" spellcheck="false" value="'+esc(Array.isArray(v)?v.join(', '):v)+'">')+'</label>'}document.getElementById('passive_rules').innerHTML=r;passiveSel={rko:{},oka:{}};for(const kind of ['rko','oka'])for(const p of passiveCfg[kind]){passiveSel[kind][p.name]=p.label}passiveUsers=[...passiveCfg.rko,...passiveCfg.oka].map(p=>({user_id:p.user_id||p.name,name:p.name}));renderPassiveUsers()}catch(e){document.getElementById('passive_cfg_result').textContent=e.message}}
function passiveLabel(name){let w=name.split(/\s+/);return w[0]+(w.length>1?' '+w.slice(1).map(x=>x[0].toUpperCase()+'.').join(''):'')}
function renderPassiveUsers(){let q=document.getElementById('passive_filter').value.toLowerCase();for(const kind of ['rko','oka']){let box=document.getElementById('passive_'+kind);box.innerHTML='';const seen=new Set();[...passiveUsers].sort((a,b)=>(passiveSel[kind][b.name]?1:0)-(passiveSel[kind][a.name]?1:0)||a.name.localeCompare(b.name)).forEach(u=>{if(seen.has(u.name))return;seen.add(u.name);if(q&&!u.name.toLowerCase().includes(q)&&!passiveSel[kind][u.name])return;let l=document.createElement('label'),c=document.createElement('input');c.type='checkbox';c.checked=!!passiveSel[kind][u.name];c.onchange=()=>{if(c.checked){let old=(passiveCfg[kind].find(p=>p.name===u.name)||{}).label;passiveSel[kind][u.name]=old||passiveLabel(u.name)}else delete passiveSel[kind][u.name]};l.append(c,' '+u.name);box.append(l)})}}
async function loadPassiveUsers(){try{let x=await api('/api/passive-users');passiveUsers=[...passiveUsers,...x.users.map(u=>({user_id:u.user_id,name:u.name}))];renderPassiveUsers();document.getElementById('passive_cfg_result').textContent='Сотрудники загружены'}catch(e){document.getElementById('passive_cfg_result').textContent=e.message}}
async function savePassiveSettings(){let r=document.getElementById('passive_cfg_result');try{let paths={};for(const [k] of PASSIVE_PATHS)paths[k]=document.getElementById('pp_'+k).value.trim();let rules={};for(const [k] of PASSIVE_RULES){let v=document.getElementById('pr_'+k).value;rules[k]=k==='branch_order'?v.split('\n').map(s=>s.trim()).filter(Boolean):v.trim()}let people=kind=>Object.entries(passiveSel[kind]).map(([name,label])=>({name,label}));let x=await api('/api/passive-settings-save',{settings:{paths,rules,rko:people('rko'),oka:people('oka')}});passiveCfg=x.settings;r.className='ok';r.textContent='Настройки сохранены'}catch(e){r.className='error';r.textContent=e.message}}
let psLoaded=null;function psInit(){if(!psLoaded)psLoaded=(async()=>{let x=await api('/api/passive-printers',{}),p=document.getElementById('passive_printer');p.innerHTML='';x.printers.forEach(n=>p.add(new Option(n,n)));p.value=x.default;try{let s=localStorage.getItem('passive_printer')||localStorage.getItem('st_printer');if(s&&x.printers.includes(s))p.value=s;document.getElementById('passive_print').checked=localStorage.getItem('passive_print')!=='0'}catch(e){}})().catch(e=>{psLoaded=null});return psLoaded}
function psSave(){try{localStorage.setItem('passive_printer',v('passive_printer'));localStorage.setItem('passive_print',document.getElementById('passive_print').checked?'1':'0')}catch(e){}}
async function passivePrint(){let r=document.getElementById('passive_result');r.className='note';try{await psInit();psSave();r.textContent='Печатаю…';let x=await api('/api/passive-print',{date:v('passive_date'),printer:v('passive_printer')});r.className='ok';r.textContent='Отправлен на печать лист '+x.sheet+' ('+x.file+')'}catch(e){r.className='error';r.textContent=e.message}}
async function runPassive(overwrite=false,no_vu=false,printer){if(printer===undefined){await psInit();printer=document.getElementById('passive_print').checked?v('passive_printer'):''}let r=document.getElementById('passive_result');r.className='note';try{r.textContent='Формирую…';let x=await api('/api/passive-run',{date:v('passive_date'),overwrite,no_vu,printer});if(x.confirm_vu){if(confirm(x.confirm_vu))return runPassive(overwrite,true,printer);r.textContent='Отменено: ждём файл «ву»';return}if(x.confirm){if(confirm(x.confirm))return runPassive(true,no_vu,printer);r.textContent='Отменено, книга не изменена';return}r.className='ok';const N={block1:'клиенты «ву»',balances:'остатки',incoming:'поступления корсчёт',outgoing:'проплаты корсчёт',unclear:'невыясненные',requests:'заявки',cash_in:'приход кассы',cash_out:'расход кассы'};r.textContent='Готово: лист '+x.sheet+' в '+x.file+(x.printed?' — отправлен на печать':'')+'. Строк: '+Object.entries(x.rows).filter(e=>N[e[0]]).map(e=>N[e[0]]+' — '+e[1]).join(', ')+(x.notes&&x.notes.length?'. Внимание: '+x.notes.join('; '):'')}catch(e){r.className='error';r.textContent=e.message}}
async function download(){try{msg('Скачивание…');let x=await api('/api/download',{output_dir:v('output')});document.getElementById('result').textContent='Скачано файлов: '+x.paths.length;msg('Готово')}catch(e){msg(e.message,'error')}}
(async()=>{let x=await api('/api/forms');forms=x.forms;let s=document.getElementById('standard');Object.keys(forms).forEach(n=>s.add(new Option(n,n)));setOptions('memorial_branch',x.memorial.branch_options);setOptions('memorial_office',x.memorial.office_options);setDefaults();refresh();loadTemplates()})()
</script><script src="/tolik.js" defer></script></body></html>"""


class Presence:
    """Закрывает приложение, когда страница закрыта: вкладка шлёт ping раз в 20 с и /api/bye при закрытии."""

    AFTER_BYE = 25  # с: больше интервала ping, чтобы обновление страницы или вторая вкладка не закрыли приложение
    SILENCE = 150  # с: браузер может реже будить фоновую вкладку (до раза в минуту)

    def __init__(self) -> None:
        self.lock = threading.Lock()
        self.deadline = 0.0  # 0 — страница ещё не открывалась, не закрываем
        self.busy = 0  # запросы в работе (формирование отчёта, выбор папки) — не прерываем
        self.keep_alive = False  # основное приложение (с 25.11.2026, А2) и ПК подписи — не закрываемся со страницей
        self.version = app_version()  # с какой версией запущены (сравнивает auto_update, видит страница)
        self.last_ping = 0.0  # когда страница последний раз отозвалась (MnAuto: открыта ли она)

    def seen(self, bye: bool = False) -> None:
        with self.lock:
            self.deadline = time.monotonic() + (self.AFTER_BYE if bye else self.SILENCE)
            self.last_ping = 0.0 if bye else time.monotonic()

    def watch(self, server: ThreadingHTTPServer) -> None:
        while True:
            time.sleep(2)
            with self.lock:
                if self.deadline and not self.busy and not self.keep_alive and time.monotonic() > self.deadline \
                        and not MN_AUTO.get():  # включена «После перехода дня» — ждём перехода и без страницы
                    break
        print(f"--- страница закрыта, выход {datetime.now():%d.%m.%Y %H:%M:%S} {COMPUTER}")
        server.shutdown()


def make_handler(service: ReportService, passive_only: bool = False, presence: Presence | None = None,
                 nb_forms: bool | str = False) -> type[BaseHTTPRequestHandler]:
    presence = presence or Presence()

    class Handler(BaseHTTPRequestHandler):
        def _json(self, status: HTTPStatus, payload: dict[str, Any]) -> None:
            body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
            self._status = status
            self.send_response(status)
            self.send_header("Content-Type", "application/json; charset=utf-8")
            self.send_header("Content-Length", str(len(body)))
            self.end_headers()
            self.wfile.write(body)

        def _body(self) -> dict[str, Any]:
            size = int(self.headers.get("Content-Length", "0"))
            if not 0 <= size <= 30_000_000:  # ПССИ: правки партии с проверкой АБС — несколько МБ
                raise ValueError("Некорректный размер запроса")
            value = json.loads(self.rfile.read(size).decode("utf-8"))
            if not isinstance(value, dict):
                raise ValueError("Ожидается JSON-объект")
            return value

        def do_GET(self) -> None:  # noqa: N802
            if urlparse(self.path).path == "/":
                if "no_abs=1" not in (self.headers.get("Cookie") or ""):  # «Работать без АБС» — не ждать вход
                    service.fresh_login()  # до страницы: все её запросы к АБС пойдут уже с новым опердне
                classes = " ".join(c for c, on in (("passive-only", passive_only), ("nb-forms", nb_forms),
                                                   ("nbf-only", nb_forms == "only")) if on)
                page = PAGE.replace("<body>", f'<body class="{classes}">', 1) if classes else PAGE
                body = page.encode("utf-8")
                self.send_response(HTTPStatus.OK)
                self.send_header("Content-Type", "text/html; charset=utf-8")
                self.send_header("Content-Length", str(len(body)))
                self.end_headers()
                self.wfile.write(body)
            elif urlparse(self.path).path == "/tolik.js":  # маскот, только украшение
                body = TOLIK_JS.encode("utf-8")
                self.send_response(HTTPStatus.OK)
                self.send_header("Content-Type", "application/javascript; charset=utf-8")
                self.send_header("Cache-Control", "no-cache")
                self.send_header("Content-Length", str(len(body)))
                self.end_headers()
                self.wfile.write(body)
            elif urlparse(self.path).path == "/statements-preview.pdf" and service.statements_preview:
                body = service.statements_preview
                self.send_response(HTTPStatus.OK)
                self.send_header("Content-Type", "application/pdf")
                self.send_header("Content-Length", str(len(body)))
                self.end_headers()
                self.wfile.write(body)
            elif urlparse(self.path).path == "/pssi.pdf":  # письмо ПССИ в браузере (ссылка «…#page=N» — сразу на странице)
                query = parse_qs(urlparse(self.path).query)
                try:
                    body = service.pssi_pdf(query.get("path", [""])[0], query.get("file", [""])[0])
                except (OSError, ValueError):
                    self.send_error(HTTPStatus.NOT_FOUND)
                    return
                self.send_response(HTTPStatus.OK)
                self.send_header("Content-Type", "application/pdf")
                self.send_header("Content-Length", str(len(body)))
                self.end_headers()
                self.wfile.write(body)
            elif urlparse(self.path).path == "/pssi-page.jpg":  # окошко письма на вкладке ПССИ — страница картинкой
                query = parse_qs(urlparse(self.path).query)
                try:
                    body = service.pssi_page_jpg(query.get("path", [""])[0], query.get("file", [""])[0],
                                                 int(query.get("page", ["1"])[0]))
                except (OSError, ValueError):
                    self.send_error(HTTPStatus.NOT_FOUND)
                    return
                self.send_response(HTTPStatus.OK)
                self.send_header("Content-Type", "image/jpeg")
                self.send_header("Content-Length", str(len(body)))
                self.send_header("Cache-Control", "max-age=3600")
                self.end_headers()
                self.wfile.write(body)
            elif urlparse(self.path).path.startswith("/mail-file/"):  # «Почта»: /mail-file/<ключ>/<файл> — письмо и его картинки из копии на этом ПК
                parts = urlparse(self.path).path.split("/")
                try:
                    file = mail_bridge.letter_file(parts[2], unquote("/".join(parts[3:])))
                    body = file.read_bytes()
                except (OSError, ValueError):
                    self.send_error(HTTPStatus.NOT_FOUND)
                    return
                kind = mimetypes.guess_type(file.name)[0] or "application/octet-stream"
                self.send_response(HTTPStatus.OK)
                self.send_header("Content-Type", kind + ("; charset=utf-8" if kind == "text/html" else ""))
                self.send_header("Content-Length", str(len(body)))
                self.end_headers()
                self.wfile.write(body)
            else:
                self.send_error(HTTPStatus.NOT_FOUND)

        def do_POST(self) -> None:  # noqa: N802
            path = urlparse(self.path).path
            if path in ("/api/ping", "/api/bye"):
                presence.seen(bye=path == "/api/bye")
                state = MN_AUTO.get()
                self._json(HTTPStatus.OK, {"ok": True, "version": presence.version, "mn_auto": {
                    "on": bool(state), "fire": bool(state and state.get("fire")), "msg": (state or {}).get("msg")}})
                return
            if path == "/api/progress":  # ход работы для полосы Толика (сколько шагов АБС из скольких в прошлый раз)
                self._json(HTTPStatus.OK, {"jobs": progress.snapshot()})
                return
            with presence.lock:
                presence.busy += 1
            self._status = None
            progress.start(path)
            try:
                self._post(path)
            finally:
                progress.finish(self._status == HTTPStatus.OK)
                with presence.lock:
                    presence.busy -= 1

        def _post(self, path: str) -> None:
            try:
                data = self._body()
                if "X-Dept" in self.headers:  # без заголовка (sendBeacon) — папки прошлого запроса
                    dept_use(unquote(self.headers["X-Dept"]))
                if path == "/api/forms":
                    memorial = service.forms[MEMORIAL_ORDER_REPORT]
                    payload = {
                        "forms": {name: {"defaults": form_defaults(report["forms"][0]["fields"])} for name, report in service.forms.items()},
                        "memorial": {
                            "branch_options": report_select_options(memorial, "Branch.Value"),
                            "office_options": report_select_options(memorial, "Office.Value"),
                        },
                    }
                elif path == "/api/connect":
                    service.connect(str(data.get("login", "")), str(data.get("password", "")))
                    payload = {"ok": True}
                elif path == "/api/status":
                    payload = service.status()
                elif path == "/api/login":
                    service.connect(str(data.get("login", "")), str(data.get("password", "")), remember=True)
                    payload = service.status()
                elif path == "/api/memorial-users":
                    payload = {"users": service.load_memorial_users(str(data.get("branch_id", "")))}
                elif path == "/api/queue":
                    payload = {"queue": service.queue()}
                elif path == "/api/add":
                    summary = service.add(str(data.get("kind", "")), data.get("values", {}))
                    payload = {"queue": service.queue(), "summary": summary}
                elif path == "/api/move":
                    service.move(int(data["index"]), int(data["direction"]))
                    payload = {"queue": service.queue()}
                elif path == "/api/remove":
                    service.remove(int(data["index"]))
                    payload = {"queue": service.queue()}
                elif path == "/api/additional":
                    payload = {"items": service.load_additional()}
                elif path == "/api/templates":
                    payload = {"templates": service.list_templates()}
                elif path == "/api/template-save":
                    service.save_template(data)
                    payload = {"ok": True}
                elif path == "/api/template-delete":
                    service.delete_template(str(data.get("name", "")))
                    payload = {"ok": True}
                elif path == "/api/template-run":
                    payload = service.run_template(str(data.get("name", "")))
                elif path == "/api/passive-settings":
                    payload = service.passive_settings()
                elif path == "/api/passive-settings-save":
                    payload = service.save_passive_settings(data.get("settings", {}))
                elif path == "/api/pick-path":
                    payload = {"path": pick_path(str(data.get("kind", "folder")), str(data.get("initial", "")))}
                elif path == "/api/passive-users":
                    payload = {"users": service.with_relogin(service.passive_users)}
                elif path == "/api/passive-run":
                    payload = service.with_relogin(lambda: service.run_passive_report(
                        str(data.get("date", "")), bool(data.get("no_vu", False)), bool(data.get("overwrite", False)),
                        str(data.get("printer", ""))
                    ))
                elif path == "/api/passive-print":  # готовый лист за день — на принтер без открытия книги
                    payload = print_passive(str(data.get("date", "")).strip(), load_settings(PASSIVE_SETTINGS_FILE),
                                            APP_DIR, str(data.get("printer", "")))
                elif path == "/api/passive-printers":
                    payload = printers()
                elif path == "/api/nbkr-files":  # отчёты для Нацбанка в папке (АБС не нужна)
                    payload = nbkr_files("")
                elif path == "/api/nbkr-auto":  # всё одной кнопкой (отправка на портал — после confirm на странице)
                    payload = nbkr_auto(service, list(data.get("daily") or []), data.get("week") or None, bool(data.get("force")))
                elif path == "/api/nbkr-job":  # состояние задания, отданного ПК подписи
                    payload = nbkr_job(str(data.get("id", "")))
                elif path == "/api/nbkr-pc":  # кнопка «Проверить статус» ПК подписи
                    payload = nbkr_pc_state()
                elif path == "/api/nbkr-plan":  # что пора формировать (опер. день АБС + архив)
                    payload = nbkr_plan(service)
                elif path == "/api/nbkr-generate":  # формирование отчётов РБО в АБС (только отчёты)
                    payload = nbkr_generate(service, list(data.get("daily") or []), data.get("week") or None)
                elif path == "/api/nbkr-ready":
                    payload = nbkr_ready()
                elif path == "/api/nbkr-send":  # отправка на портал Нацбанка — только по кнопке с подтверждением
                    files = list(data.get("files") or [])  # портал виден только с ПК подписи — иначе заданием ему
                    payload = nbkr_send(files) if nbkr_is_sign_pc() else {"job": nbkr_enqueue("send", files)}
                elif path == "/api/nbkr-portal-uploads":  # только чтение: последние загрузки на портале
                    payload = nbkr_portal_uploads() if nbkr_is_sign_pc() else {"job": nbkr_enqueue("uploads")}
                elif path == "/api/nbkr-portal-capture":
                    if not nbkr_is_sign_pc():  # портал виден только с ПК подписи
                        raise ValueError("Портал открывается только с ПК подписи — нажмите там")
                    payload = nbkr_portal_capture()
                elif path == "/api/nbkr-sign":
                    # 12.11.2026: на 03 «Подписать» искало флешку на самом 03 («Не найден сертификат… вставьте флешку»),
                    # а она в ПК подписи — здесь её нет: подпись и отправку делает ПК подписи заданием
                    files = list(data.get("files") or [])
                    payload = nbkr_sign_files("", files) if nbkr_is_sign_pc() else {"job": nbkr_enqueue("send", files)}
                elif path == "/api/accstmt-state":  # мини-вкладка «Выписка в ALL»
                    payload = acc_state(service, str(data.get("date", "")), str(data.get("corr_date", "")))
                elif path == "/api/accstmt-run":
                    payload = acc_run(service, str(data.get("date", "")))
                elif path == "/api/tcheck-state":  # «Сверка казначейства»: книга и её дни
                    payload = tc_state(str(data.get("file", "")))
                elif path == "/api/tcheck-pick":
                    picked = pick_path("file", str(data.get("file", "")) or str(nbf_all_dir()))
                    payload = tc_state(picked) if picked else {"cancel": True}
                elif path == "/api/tcheck-run":
                    payload = tc_run(service, str(data.get("file", "")), str(data.get("date", "")))
                elif path == "/api/inn-pick":  # «Поиск по ИНН»: выбрать Excel со списком
                    picked = pick_path("file", str(data.get("file", "")) or str(Path.home() / "Desktop"))
                    payload = inn_state(picked) if picked else {"cancel": True}
                elif path == "/api/inn-state":  # другой лист той же книги
                    payload = inn_state(str(data.get("file", "")), str(data.get("sheet", "")))
                elif path == "/api/inn-run":
                    payload = inn_run(service, str(data.get("file", "")), str(data.get("sheet", "")), int(data.get("col", -1)))
                elif path == "/api/inn-fill":  # заполнить ответ в копии файла — под отдельной учёткой АБС
                    payload = inn_fill(service, data)
                elif path == "/api/inn-open":
                    payload = inn_open(str(data.get("file", "")))
                elif path == "/api/ovo-state":  # «ОВО»: настройки и папка «Загрузки» этого ПК
                    payload = ovo_state()
                elif path == "/api/ovo-settings":
                    payload = ovo_save_settings(data)
                elif path == "/api/ovo-run":
                    payload = ovo_run(service, data)
                elif path == "/api/ovo-open":
                    payload = ovo_open(str(data.get("book", "")))
                elif path == "/api/ovo-print":
                    payload = ovo_print(str(data.get("book", "")), str(data.get("sheet", "")), str(data.get("printer") or ""))
                elif path == "/api/dept-state":  # отделы и их вкладки
                    payload = dept_state()
                elif path == "/api/dept-save":
                    payload = dept_save(data)
                elif path == "/api/mail-state":  # «Почта» (docs/mail.md)
                    payload = {"enabled": mail_bridge.enabled()} if data.get("light") else mail_bridge.state()
                elif path == "/api/mail-open":
                    payload = mail_bridge.open_letter(data)
                elif path == "/api/mail-file-open":
                    payload = mail_bridge.open_file(data)
                elif path == "/api/mail-send":
                    payload = mail_bridge.send(data)
                elif path == "/api/pn-state":  # «Печать и скан» (docs/print-net.md)
                    payload = ({"enabled": remote_print.enabled(), "inbox": len(remote_print._inbox()) if remote_print.enabled() else 0}
                               if data.get("light") else remote_print.state())
                elif path == "/api/pn-print":
                    payload = remote_print.send_print(data)
                elif path == "/api/pn-scan":
                    payload = remote_print.send_scan(data)
                elif path == "/api/pn-batch":
                    payload = remote_print.batch_action(data)
                elif path == "/api/pn-inbox-open":
                    payload = remote_print.open_inbox()
                elif path == "/api/pn-inbox-drop":
                    payload = remote_print.drop_inbox(data)
                elif path == "/api/fc-state":  # «Прогноз»
                    payload = fc_state()
                elif path == "/api/fc-settings":
                    payload = fc_save_settings(data)
                elif path == "/api/fc-run":
                    payload = fc_run(service, data)
                elif path == "/api/fc-open":
                    payload = fc_open(str(data.get("file", "")))
                elif path == "/api/corrstmt-list":  # счета 10102, 10103 и движения за день — только показать
                    payload = corr_list(service, str(data.get("date", "")))
                elif path == "/api/corrstmt-run":  # корсчета 10102, 10103 — каждый счёт с движением отдельным файлом
                    payload = corr_run(service, str(data.get("date", "")))
                elif path == "/api/nbforms-state":  # «Формы Нацбанка»: день отчёта, есть ли файлы в R:\ALL, адрес
                    payload = nbf_state(service, str(data.get("date", "")))
                elif path == "/api/nbforms-run":  # личный вход каждый раз; письмо только открывается в Outlook
                    payload = nbf_run(service, str(data.get("date", "")), str(data.get("to", "")),
                                      str(data.get("login", "")), str(data.get("password", "")),
                                      None if data.get("parts") is None else [str(p) for p in data["parts"]],
                                      data.get("wait"))
                elif path == "/api/topup-day":  # опердень формы «Новая проводка» — им уйдут проводки
                    form = service.with_relogin(lambda: service.require_client().transaction_form())
                    payload = {"day": datetime.fromisoformat(form["date"][:19]).strftime("%d.%m.%Y")}
                elif path == "/api/opday-check":  # «После перехода дня»: опердень новым входом (раз в минуту)
                    payload = service.opday_check(str(data.get("base", "")))
                elif path == "/api/mn-auto":  # «После перехода дня»: включить/выключить; страница забирает сработавшее
                    action = str(data.get("action", ""))
                    if action == "on":
                        datetime.strptime(str(data.get("base", "")), "%d.%m.%Y")  # опердень — ДД.ММ.ГГГГ
                        topup = int(data.get("topup") or 0)
                        if topup and not TOPUP_LATER:
                            raise ValueError("Вход для пополнения не сохранился — включите галочку снова")
                        if not topup:
                            TOPUP_LATER.clear()
                        MN_AUTO.put({"base": str(data.get("base", "")), "opts": data.get("opts") or {}, "seen": 0,
                                     "topup": topup, "msg": [str(data.get("msg", "")), "note"]})
                    elif action == "off":
                        TOPUP_LATER.clear()
                        MN_AUTO.put(None)
                    payload = {"fire": MN_AUTO.claim() if action == "claim" else None, "state": MN_AUTO.get()}
                elif path == "/api/topup-saved":
                    payload = {"saved": service.topup_saved()}
                elif path == "/api/topup-cashiers":
                    payload = {"cashiers": service.with_relogin(lambda: service.topup_cashiers(str(data.get("surname", ""))))}
                elif path == "/api/topup-branch":
                    payload = service.with_relogin(lambda: service.topup_branch(str(data.get("kind", ""))))
                elif path == "/api/topup-preview":
                    payload = service.with_relogin(lambda: service.topup_preview(
                        str(data.get("kind", "")), list(data.get("branches") or [])))
                    payload["printers"] = printers()
                elif path == "/api/topup-later":  # «После перехода дня»: проверить вход сейчас, провести после перехода
                    payload = service.topup_later_set(str(data.get("kind", "")), list(data.get("branches") or []),
                                                      [str(s) for s in data.get("signature") or []],
                                                      bool(data.get("print", False)), str(data.get("printer", "")),
                                                      str(data.get("login", "")), str(data.get("password", "")),
                                                      str(data.get("base", "")))
                elif path == "/api/topup-post":  # личный вход каждый раз; без перевхода посреди проведения
                    try:
                        payload = service.topup_post(str(data.get("kind", "")), list(data.get("branches") or []),
                                                     [str(s) for s in data.get("signature") or []],
                                                     bool(data.get("print", False)), str(data.get("printer", "")),
                                                     str(data.get("login", "")), str(data.get("password", "")),
                                                     bool(data.get("repeat", False)))
                    except AuthenticationError as exc:  # сессия личной учётки оборвалась — общий вход тут ни при чём
                        raise ValueError("Сессия АБС оборвалась во время проведения — проверьте опердневник, что успело провестись") from exc
                elif path == "/api/komis-day":
                    payload = service.with_relogin(service.komis_day)
                elif path == "/api/komis-account":
                    payload = service.with_relogin(lambda: service.komis_account(data.get("account")))
                elif path == "/api/komis-preview":
                    payload = service.with_relogin(lambda: service.komis_preview(list(data.get("rows") or [])))
                elif path == "/api/komis-post":  # личный вход каждый раз; без перевхода посреди проведения
                    try:
                        payload = service.komis_post(list(data.get("rows") or []), [str(s) for s in data.get("signature") or []],
                                                     str(data.get("login", "")), str(data.get("password", "")),
                                                     bool(data.get("repeat", False)))
                    except AuthenticationError as exc:
                        raise ValueError("Сессия АБС оборвалась во время проведения — проверьте опердневник, что успело провестись") from exc
                elif path == "/api/gsfr-list":  # «Запросы ГСФР»
                    payload = service.gsfr_list()
                elif path == "/api/gsfr-parse":
                    payload = service.gsfr_parse(str(data.get("path", "")))
                elif path == "/api/gsfr-pick":
                    payload = {"path": pick_path("file", str(gsfr.year_dir()), "Word|*.docx|Все файлы|*.*")}
                elif path == "/api/gsfr-check":
                    payload = service.with_relogin(lambda: service.gsfr_check(list(data.get("people") or []),
                                                                              bool(data.get("old", False))))
                elif path == "/api/gsfr-old-login":
                    payload = service.gsfr_old_login(str(data.get("login", "")), str(data.get("password", "")))
                elif path == "/api/gsfr-answer":
                    payload = service.gsfr_answer(str(data.get("path", "")), [str(x) for x in data.get("lines") or []],
                                                  bool(data.get("open", True)), bool(data.get("print", False)),
                                                  bool(data.get("replace", False)))
                elif path == "/api/gsfr-print":
                    payload = service.gsfr_print(str(data.get("path", "")))
                elif path == "/api/gsfr-open":
                    target = service._gsfr_request(str(data.get("path", "")))
                    gsfr.open_doc(target)  # в Word (на 03 .docx по умолчанию открывает OpenOffice)
                    payload = {"ok": True}
                elif path == "/api/pssi-list":  # «Запросы ПССИ»
                    payload = service.pssi_list()
                elif path == "/api/pssi-parse":
                    payload = service.pssi_parse(str(data.get("path", "")))
                elif path == "/api/pssi-page":
                    payload = service.pssi_page(str(data.get("path", "")), str(data.get("file", "")),
                                                int(data.get("page") or 1))
                elif path == "/api/pssi-check":
                    payload = service.with_relogin(lambda: service.pssi_check(list(data.get("people") or [])))
                elif path == "/api/pssi-mine":
                    payload = service.pssi_mine(str(data.get("path", "")), data.get("mine"))
                elif path == "/api/pssi-peers":
                    payload = service.pssi_peers(str(data.get("path", "")))
                elif path == "/api/pssi-answer":
                    payload = service.pssi_answer(str(data.get("path", "")), [str(x) for x in data.get("names") or []],
                                                  [str(x) for x in data.get("extra") or []], bool(data.get("open", True)),
                                                  bool(data.get("replace", False)))
                elif path == "/api/pssi-answer-file":
                    payload = service.pssi_answer_file(str(data.get("path", "")), [str(x) for x in data.get("names") or []],
                                                       [str(x) for x in data.get("extra") or []])
                elif path == "/api/pssi-archive":
                    payload = service.pssi_archive(str(data.get("path", "")))
                elif path == "/api/pssi-state":
                    payload = service.pssi_state(str(data.get("path", "")), data.get("state"), bool(data.get("drop")))
                elif path == "/api/pssi-open":
                    payload = service.pssi_open(str(data.get("path", "")), str(data.get("file", "")))
                elif path == "/api/topup-print":
                    payload = service.with_relogin(lambda: service.topup_print(
                        str(data.get("day", "")), list(data.get("positions") or []), str(data.get("kind", "")),
                        str(data.get("printer", ""))))
                elif path == "/api/statements-state":
                    payload = service.statements_state()
                elif path == "/api/statements-clients":
                    payload = {"clients": service.statements_clients([str(g) for g in data.get("groups", [])])}
                elif path == "/api/statements-template-save":
                    payload = service.statements_template_save(str(data.get("name", "")), data.get("clients", []))
                elif path == "/api/statements-template-delete":
                    payload = service.statements_template_delete(str(data.get("name", "")))
                elif path == "/api/statements-run":
                    payload = service.statements_run(str(data.get("date", "")), data.get("clients", []),
                                                     str(data.get("printer", "")), bool(data.get("preview", False)),
                                                     [str(g) for g in data.get("transfer_groups", [])],
                                                     str(data.get("month", "")))
                elif path == "/api/payments-list":  # «Проплаты» / «Гросс»: исходящие за день + проверка БИК
                    payload = service.payments_list(str(data.get("date", "")), str(data.get("kind") or "clearing"))
                elif path == "/api/payments-state":
                    payload = service.payments_state()
                elif path == "/api/payments-biks-save":
                    payload = {"biks": payments.save_biks(PAYMENTS_BIK_FILE, str(data.get("text", "")))}
                elif path == "/api/payments-print":
                    payload = service.payments_print(str(data.get("date", "")), list(data.get("ids") or []),
                                                     str(data.get("printer", "")), bool(data.get("preview", False)),
                                                     str(data.get("kind") or "clearing"))
                elif path == "/api/payments-book":  # «Проплаты»: запись отчёта в книгу месяца на R:
                    payload = service.payments_book(str(data.get("date", "")), list(data.get("ids") or []),
                                                    bool(data.get("overwrite", False)))
                elif path == "/api/daydocs-state":  # «Документы дня»: день, сотрудники ордера, принтеры
                    payload = service.daydocs_state(str(data.get("date", "")))
                elif path == "/api/daydocs-run":  # пачка за день: просмотр или печать (АБС — только чтение)
                    payload = service.daydocs_run(str(data.get("date", "")), [str(p) for p in data.get("parts") or []],
                                                  list(data.get("users") or []), str(data.get("printer", "")),
                                                  bool(data.get("preview", False)), str(data.get("date_to", "")))
                elif path == "/api/download":
                    payload = {"paths": service.download(str(data.get("output_dir", "")))}
                else:
                    self._json(HTTPStatus.NOT_FOUND, {"error": "Маршрут не найден"})
                    return
                self._json(HTTPStatus.OK, payload)
            except NeedOldLogin as exc:  # «Запросы ГСФР»: окно входа в старую АБС (не путать с входом в АБС)
                self._json(HTTPStatus.CONFLICT, {"error": str(exc), "need_old_login": True})
            except (NeedLogin, AuthenticationError) as exc:
                message = str(exc) if isinstance(exc, NeedLogin) else "Сессия АБС закончилась, войдите заново"
                self._json(HTTPStatus.UNAUTHORIZED, {"error": message, "need_login": True})
            except Exception as exc:
                print(f"[{datetime.now():%H:%M:%S}] ошибка {path}: {type(exc).__name__}: {exc}", flush=True)
                self._json(HTTPStatus.BAD_REQUEST, {"error": str(exc)})

        def log_message(self, format: str, *args: Any) -> None:
            return

    return Handler


def main() -> None:
    parser = argparse.ArgumentParser(description="Tolubay: скачивание отчётов и очередь печати")
    parser.add_argument("--insecure", action="store_true", help="Совместимый TLS-режим ABS")
    parser.add_argument("--port", type=int, default=8765)
    parser.add_argument("--no-browser", action="store_true")
    parser.add_argument("--passive-only", action="store_true", help="Только вкладка «Пассив» (выпуск для сотрудников)")
    parser.add_argument("--nb-forms", action="store_true", help="Показать вкладку «Формы Нацбанка» (пока в разработке)")
    parser.add_argument("--nb-forms-only", action="store_true", help="Отдельное приложение: только «Формы Нацбанка»")
    parser.add_argument("--restarted", action="store_true", help="Перезапуск после обновления (сам, без открытия страницы)")
    args = parser.parse_args()
    # До журнала: задание планировщика ПК подписи запускает нас раз в 5 мин — уже работаем, молча выходим.
    # Порт может быть занят чужой программой (у приложения «Письма ГНС» тоже 8765) — тогда берём следующий.
    ThreadingHTTPServer.allow_reuse_address = False  # иначе Windows даёт второму экземпляру занять тот же порт
    server = None
    for port in range(args.port, args.port + 10):
        url = f"http://127.0.0.1:{port}/"
        try:
            server = ThreadingHTTPServer(("127.0.0.1", port), None)
            break
        except OSError:
            pass
        try:  # порт занят: если это мы — просто открыть страницу
            with urllib.request.urlopen(url + "tolik.js", timeout=3) as resp:
                ours = resp.status == 200
        except Exception:
            ours = False
        if ours:
            if not args.no_browser:
                webbrowser.open(url)
            return
    if server is None:
        print(f"Порты {args.port}–{args.port + 9} заняты другими программами", flush=True)
        return
    if sys.stdout is None or sys.stderr is None:  # запуск без окна (pythonw): сообщения и ошибки — в app.log
        log_path = APP_DIR / "app.log"
        try:  # журнал больше 2 МБ откладываем в app.log.1 и начинаем заново
            if log_path.stat().st_size > 2_000_000:
                os.replace(log_path, log_path.with_name("app.log.1"))
        except OSError:
            pass
        log = open(log_path, "a", encoding="utf-8", buffering=1)  # noqa: SIM115 — открыт на всё время работы
        sys.stdout = sys.stderr = log
        faulthandler.enable(file=log)  # если процесс упадёт в нативной библиотеке — след останется в app.log
        print(f"--- запуск {datetime.now():%d.%m.%Y %H:%M:%S} {COMPUTER}")
    load_env(APP_DIR / ".env")
    service = ReportService(insecure=args.insecure)
    service.auto_connect()
    service.prune_all_memorial_orders()
    presence = Presence()
    if args.restarted:  # страница была открыта — она сама найдёт нас; если её уже нет — закроемся как обычно
        presence.seen()
    threading.Thread(target=auto_update, args=(presence,), daemon=True).start()
    server.RequestHandlerClass = make_handler(service, args.passive_only, presence,
                                              "only" if args.nb_forms_only else args.nb_forms)
    threading.Thread(target=presence.watch, args=(server,), daemon=True).start()
    threading.Thread(target=nbkr_worker, args=(presence,), daemon=True).start()  # на ПК подписи — задания Нацбанка
    if os.name == "nt":  # окно «Мастер активации Microsoft Office» — закрываем сами
        threading.Thread(target=excel_run.watch_activation, args=(lambda m: print(f"{datetime.now():%d.%m.%Y %H:%M:%S} {m} {COMPUTER}"),),
                         daemon=True).start()
    if os.name == "nt" and COMPUTER.upper() in outlook_cert.PCS:  # окно сертификата Outlook — «Да» сами (25.11.2026)
        threading.Thread(target=outlook_cert.watch, args=(lambda m: print(f"{datetime.now():%d.%m.%Y %H:%M:%S} {m} {COMPUTER}", flush=True),),
                         daemon=True).start()
    if not args.nb_forms_only:  # «После перехода дня» — только у основного приложения (у «Форм Нацбанка» свой порт)
        MN_AUTO.enabled = True
        # А1, А2 (25.11.2026): у всех в автозагрузке и работает без страницы — печать/скан/почта для других ПК
        presence.keep_alive = True
        threading.Thread(target=ensure_autostart_later, daemon=True).start()
        threading.Thread(target=MN_AUTO.worker, args=(service, presence, url), daemon=True).start()
        threading.Thread(target=remote_print.worker, daemon=True).start()  # «Печать и скан»: принтеры этого ПК — для 03
    print(f"Откройте {url}; для остановки нажмите Ctrl+C")
    if not args.no_browser:
        webbrowser.open(url)
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        server.server_close()


if __name__ == "__main__":
    main()






