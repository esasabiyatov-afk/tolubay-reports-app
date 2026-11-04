"""«Запросы ПССИ»: разбор PDF-сканов писем ПССИ и судов, поиск должников в АБС, ворд ответа (служебная записка).

Письма: R:\\Банк\\...\\Запросы\\ПССИ\\ГГГГ\\ПССИ от ДД.ММ.ГГ\\ПССИ NNNN.pdf (NNNN — входящий номер банка, сквозной за год);
рядом один ответ на всю папку «ОТВЕТ ПССИ.docx»: «Настоящим на входящие письма №A-B от ДД.ММ.ГГГГг. сообщаем, что не
располагаем … принадлежащих:» + список лиц, «Кроме:» — у кого есть/были счета. У всех PDF есть текстовый слой (сканер
распознаёт сам). Один PDF — пачка документов разных дел: определения судов, постановления ПССИ, судебные приказы,
сопроводительные письма. Должник стоит рядом со словами «принадлежащих», «должника», «ответчика», «в отношении»,
«о взыскании с», с датой рождения или ИНН. Снятие ареста (заказчик, 27.10.2026) — в ответ не берём.
"""
from __future__ import annotations

import hashlib
import html
import io
import json
import os
import re
import shutil
import tempfile
import threading
import time
import zipfile
from datetime import date
from pathlib import Path
from typing import Any

PSSI_ROOT = Path(r"R:\Банк\Управление бухгалтерского учета и отчетности\Операционный отдел\Запросы\ПССИ")
INBOX = Path(r"R:\ALL")  # сюда кладут новые партии («ПССИ от 30.10.26»); ALL чистят каждый день — в архив копируем сами
SHARED = "_правки программы"  # в папке партии архива: общий список (base.json) и правки каждого ПК (<ПК>.json)
ANSWER_NAME = "ОТВЕТ ПССИ.docx"
FOLDER_DATE = re.compile(r"(\d{1,2})\.(\d{1,2})\.(\d{2,4})")
MONTHS_GEN = ("января", "февраля", "марта", "апреля", "мая", "июня", "июля", "августа", "сентября", "октября", "ноября",
              "декабря")


def year_dir(year: int | None = None) -> Path:
    return PSSI_ROOT / str(year or date.today().year)


def folder_date(name: str) -> str:
    """«ПССИ от 15.10.26» → «15.10.2026»."""
    m = FOLDER_DATE.search(name)
    if not m:
        return ""
    y = int(m.group(3))
    return f"{int(m.group(1)):02d}.{int(m.group(2)):02d}.{y + 2000 if y < 100 else y}"


def letter_no(name: str) -> str:
    """«ПССИ 1487.pdf» → «1487» (как в имени файла, с нулями: «0999»)."""
    m = re.search(r"(\d{3,5})", Path(name).stem)
    return m.group(1) if m else ""


def letters(folder: Path) -> list[Path]:
    pdfs = [p for p in folder.glob("*.pdf") if not p.name.startswith("~$")]
    return sorted(pdfs, key=lambda p: (int(letter_no(p.name) or 0), p.name))


def answers_in(folder: Path) -> list[Path]:
    return [p for p in folder.iterdir() if p.is_file() and not p.name.startswith("~$")
            and re.search(r"(?i)ответ", p.name) and p.suffix.lower() in (".doc", ".docx", ".odt")]


def numbers_text(nos: list[str]) -> str:
    """Номера писем для ответа: «1487-1500» (подряд), «1487» (одно), иначе через запятую."""
    nos = [n for n in nos if n]
    if not nos:
        return ""
    vals = sorted(set(nos), key=int)
    if len(vals) == 1:
        return vals[0]
    if int(vals[-1]) - int(vals[0]) == len(vals) - 1:
        return f"{vals[0]}-{vals[-1]}"
    return ", ".join(vals)


def archive_dir(folder: Path) -> Path:
    """Куда переносить партию из R:\\ALL: «...\\ПССИ\\<год из даты папки>\\<то же имя>». Архивная — она сама."""
    if PSSI_ROOT.resolve() in folder.resolve().parents:
        return folder
    when = folder_date(folder.name)
    return year_dir(int(when[6:]) if when else None) / folder.name


def inbox_batches(all_: bool = False) -> list[Path]:
    """Партии в R:\\ALL («ПССИ от 30.10.26» с PDF), которых ещё нет в архиве (all_ — все)."""
    try:
        dirs = [p for p in INBOX.iterdir() if p.is_dir() and re.match(r"(?i)псси", p.name)]
    except OSError:
        return []
    return [p for p in dirs if letters(p) and (all_ or not archive_dir(p).exists())]


def archive_batch(folder: Path) -> Path:
    """Копия всех файлов папки из R:\\ALL в архив (что уже есть — не трогаем). Из ALL не удаляем. Зовём при каждом
    открытии вкладки (заказчик 04.11.2026: ALL чистят каждый день — работаем сразу из архива)."""
    target = archive_dir(folder)
    if target == folder:
        return folder
    target.mkdir(parents=True, exist_ok=True)
    for p in folder.iterdir():
        dst = target / p.name
        if p.is_file() and not p.name.startswith("~$") and not dst.exists():
            tmp = dst.with_name("~tmp-" + dst.name)
            shutil.copy2(p, tmp)
            os.replace(tmp, dst)
    return target


def list_batches(year: int | None = None) -> list[dict[str, Any]]:
    """Папки партий (новые сверху): дата из имени, сколько писем, номера, лежит ли уже ответ. В январе — и прошлый год.
    Самыми первыми — новые из R:\\ALL (inbox), ещё не перенесённые в архив."""
    years = [year] if year else [date.today().year] + ([date.today().year - 1] if date.today().month == 1 else [])
    items = []
    for p in inbox_batches():
        pdfs = letters(p)
        items.append({"path": str(p), "name": p.name, "date": folder_date(p.name), "letters": len(pdfs), "inbox": True,
                      "numbers": numbers_text([letter_no(x.name) for x in pdfs]), "answered": [], "sort": "9"})
    for y in years:
        root = year_dir(y)
        try:
            folders = [p for p in root.iterdir() if p.is_dir()] if root.is_dir() else []
        except OSError:
            folders = []
        for p in folders:
            when = folder_date(p.name)
            pdfs = letters(p)
            if not pdfs and not when:
                continue
            nos = [letter_no(x.name) for x in pdfs]
            answered = [a.name for a in answers_in(p)]
            items.append({"path": str(p), "name": p.name, "date": when, "letters": len(pdfs),
                          "numbers": numbers_text(nos), "answered": answered,
                          "sort": when[6:] + when[3:5] + when[:2] if when else "0"})
    items.sort(key=lambda x: (x["sort"], x["name"]), reverse=True)
    return items


# --- текст PDF ----------------------------------------------------------------------------------------------------

_TEXT_CACHE: dict[str, tuple[float, int, list[str]]] = {}


def read_texts(paths: list[Path]) -> dict[str, list[str]]:
    """Текстовый слой PDF по страницам. PDF читает отдельный процесс (как в «Выписках»: на Windows 8.1 новая
    библиотека PDF может упасть — тогда берётся запасная). Прочитанное помним, пока файл не изменился."""
    out: dict[str, list[str]] = {}
    todo = []
    for p in paths:
        st = p.stat()
        hit = _TEXT_CACHE.get(str(p))
        if hit and hit[0] == st.st_mtime and hit[1] == st.st_size:
            out[str(p)] = hit[2]
        else:
            todo.append(p)
    if todo:
        from automation_hub import statements
        with tempfile.TemporaryDirectory(prefix="pssi-") as tmp:
            job = Path(tmp) / "pdfs.json"
            job.write_text(json.dumps([str(p) for p in todo], ensure_ascii=False), encoding="utf-8")
            got = statements._worker("texts", str(job), timeout=900)
        for p in todo:
            pages = [str(t or "") for t in got.get(str(p)) or []]
            st = p.stat()
            _TEXT_CACHE[str(p)] = (st.st_mtime, st.st_size, pages)
            out[str(p)] = pages
    return out


# --- окошко письма: страница картинкой + слова с местами (заказчик 02.11.2026: «в списке лицо — на PDF строка») ---------

VIEW_ROOT = Path(tempfile.gettempdir()) / "tolubay-pssi"  # на этом ПК, не на R: (там мало места)
_VIEW_LOCK = threading.Lock()


def _view_dir(pdf: Path) -> Path:
    st = pdf.stat()
    return VIEW_ROOT / hashlib.sha1(f"{pdf.resolve()}|{st.st_mtime}|{st.st_size}".encode()).hexdigest()[:16]


def page_image(pdf: Path, page: int) -> Path:
    """JPEG страницы (рисует отдельный процесс, сразу эту и 3 следующие; слова — всех страниц). Старше 3 дней — удаляем."""
    folder = _view_dir(pdf)
    image = folder / f"p{page:03}.jpg"
    with _VIEW_LOCK:
        if not image.is_file() or not (folder / "words.json").is_file():
            if not folder.is_dir():
                for old in VIEW_ROOT.glob("*") if VIEW_ROOT.is_dir() else []:
                    if time.time() - old.stat().st_mtime > 3 * 86400:
                        shutil.rmtree(old, ignore_errors=True)
                folder.mkdir(parents=True, exist_ok=True)
            from automation_hub import statements
            statements._worker("pages", str(pdf), str(folder), ",".join(str(n) for n in range(page, page + 4)), timeout=180)
    if not image.is_file():
        raise FileNotFoundError(f"{pdf.name}: нет страницы {page}")
    return image


def page_view(pdf: Path, page: int) -> dict[str, Any]:
    """Слова страницы: [x0, y0, x1, y1, букв] в тысячных долях ширины/высоты, по порядку текста (как в read_texts) —
    по marks источника окошко находит, какие слова обвести."""
    page_image(pdf, page)
    pages = json.loads((_view_dir(pdf) / "words.json").read_text(encoding="utf-8"))
    w, h, words = pages[page - 1]
    return {"pages": len(pages), "landscape": w > h, "ratios": [round(a / b, 4) for a, b, _ in pages],  # окошко листается подряд
            "words": [[round(x0 * 1000 / w), round(y0 * 1000 / h), round(x1 * 1000 / w), round(y1 * 1000 / h), len(_nc(t)), t]
                      for x0, y0, x1, y1, t in words]}


LAT2CYR = str.maketrans("AaBCcEeHKMOoPpTXxyY", "АаВСсЕеНКМОоРрТХхуУ")
CYR = "А-Яа-яЁёӨөҮүҢң"


def _nc(s: str) -> str:
    """Только буквы и цифры (латиница-двойники — русскими, строчные): clean() их не добавляет и не теряет, поэтому место
    в очищенном тексте страницы = место среди слов PDF (окошко письма обводит строку)."""
    return "".join(ch for ch in s.translate(LAT2CYR).lower() if ch.isalnum())


def clean(text: str) -> str:
    """Текст страницы одной строкой: переносы склеены, «О П Р Е Д Е Л Е Н И Е» → «ОПРЕДЕЛЕНИЕ», латинские буквы-двойники
    внутри русских слов (OCR) — русскими."""
    text = re.sub(rf"([{CYR}])-\s*\n\s*([а-яёөүң])", r"\1\2", text)
    text = " ".join(text.split())
    text = re.sub(r"(?<![А-ЯЁA-Za-zа-яё])(?:[А-ЯЁ] ){3,}[А-ЯЁ](?![А-ЯЁA-Za-zа-яё])", lambda m: m.group(0).replace(" ", ""), text)
    # инициалы латиницей после русской фамилии: «Юсупову P.P.» → «Р.Р.»
    text = re.sub(rf"(?<=[{CYR}] )((?:[ABCEHKMOPTX]\.\s?){{1,2}})", lambda m: m.group(1).translate(LAT2CYR), text)
    # «судья о п р е д е л и л :», «Постановил:» (1550/2026) — заголовок решения как «ОПРЕДЕЛИЛ»
    text = re.sub(r"(?<![А-Яа-яЁё])(?:[а-яё] ){4,}[а-яё](?![А-Яа-яЁё])", lambda m: m.group(0).replace(" ", ""), text)
    text = re.sub(r"(?<![А-Яа-яЁё])(определил|постановил|установил|Определил|Постановил|Установил)(?=\s*:)",
                  lambda m: m.group(1).upper(), text)
    # «САФА'РОВа» — апостроф внутри слова от OCR; «AKMATOB НУРГАЗЫ» — фамилия латиницей перед русскими заглавными
    text = re.sub(rf"(?<=[{CYR}])['’`](?=[{CYR}])", "", text)
    text = re.sub(r"(?<![A-Za-z])[ABCEHKMOPTXY]{3,}(?= [А-ЯЁ]{3,})", lambda m: m.group(0).translate(LAT2CYR), text)
    # длинные списки ПССИ (1560/2026): «с ТУЙГУНОВа РУСЛАНа МЫЙМАНБАЕВИЧа» — заглавные с окончанием строчными → «Туйгунова»
    text = re.sub(rf"(?<![{CYR}A-Za-z])([А-ЯЁӨҮҢ])([А-ЯЁӨҮҢ]+[а-яёөүң]{{1,3}})(?![{CYR}A-Za-z])",
                  lambda m: m.group(1) + m.group(2).lower(), text)
    return re.sub(rf"[A-Za-z{CYR}]+", lambda m: m.group(0).translate(LAT2CYR)
                  if re.search(rf"[{CYR}]", m.group(0)) and re.search(r"[A-Za-z]", m.group(0)) else m.group(0), text)


# --- документы внутри PDF -------------------------------------------------------------------------------------------

TITLE = re.compile(r"(?<![А-ЯЁа-яё])(ОПРЕДЕЛЕНИЕ|ПОСТАНОВЛЕНИЕ|СУДЕБНЫЙ ПРИКАЗ|ИСПОЛНИТЕЛЬНЫЙ ЛИСТ|АНЫКТАМА|ТОКТОМ|"
                   r"СОТТУК БУЙРУК|ЧЕЧИМ)(?![А-ЯЁа-яё])")
RESOLVE = re.compile(r"(?<![А-ЯЁа-яё])(ОПРЕДЕЛИЛ|ПОСТАНОВИЛ|ПОСТАНОВЛЯЮ|ОПРЕДЕЛЯЮ|РЕШИЛ|АНЫКТАДЫ|ТОКТОМ КЫЛДЫ|ТОКТОМ КЫЛАТ|ЧЕЧТИ)")
LIFT = re.compile(r"сн[яи]\w*\s+(?:с\s+)?арест|сняти\w*\s+(?:с\s+)?арест|отмен\w*\s+(?:\w+\s+){0,2}(?:арест|мер\w*\s+по\s+обеспеч|"
                  r"обеспечени\w*\s+иска|мер\w*\s+обеспеч)|освобо\w+\s+(?:\w+\s+){0,4}от\s+арест|камак\w*\s+(?:алып|алуу|бошот|кайтар)",
                  re.I)
OPENING = re.compile(r"(?:Судебный\s+исполнитель|Судья|судья)\b.{0,250}?рассмотрев")


def split_docs(pages: list[str]) -> list[dict[str, Any]]:
    """Документы PDF: новый начинается со страницы, где в начале заголовок (ОПРЕДЕЛЕНИЕ, ПОСТАНОВЛЕНИЕ, СУДЕБНЫЙ ПРИКАЗ…);
    страница без заголовка — продолжение предыдущего. Первая страница (штамп, сопроводительное) — свой документ."""
    docs: list[dict[str, Any]] = []
    for i, raw in enumerate(pages):
        text = clean(raw)
        m = TITLE.search(text[:700])
        # постановления ПССИ без распознанного заголовка (1555/2026: 20 штук подряд слились в один «документ»):
        # «30.09.2026 г. Бишкек Судебный исполнитель …, рассмотрев» в начале страницы — тоже начало документа
        if not docs or m or OPENING.search(text[:400]):
            docs.append({"page": i + 1, "pages": [i + 1], "starts": [0], "title": m.group(1) if m else "", "text": text})
        else:
            docs[-1]["pages"].append(i + 1)
            docs[-1]["starts"].append(len(docs[-1]["text"]) + 1)
            docs[-1]["text"] += " " + text
    for d in docs:
        d["kind"] = doc_kind(d["text"], d["title"])
    return docs


def doc_kind(text: str, title: str) -> str:
    """Снятие ареста — по началу документа (до «УСТАНОВИЛ») или по первым строкам решения («ОПРЕДЕЛИЛ: Снять арест…»)."""
    head = text[:1500]
    u = re.search(r"УСТАНОВИЛ|У С Т А Н О В И Л|Установил", head)
    if u:
        head = head[:u.start()]
    tails = [m.end() for m in RESOLVE.finditer(text)]
    tail = text[tails[-1]:tails[-1] + 500] if tails else ""
    if LIFT.search(head) or LIFT.search(tail):
        return "снятие ареста"
    if title == "СУДЕБНЫЙ ПРИКАЗ":
        return "судебный приказ"
    if re.search(r"обеспечени\w*\s+иска", head + tail, re.I):
        return "обеспечение иска"
    if re.search(r"арест", head + tail, re.I):
        return "арест"
    if re.search(r"истребова", head + tail, re.I):
        return "истребование"
    return {"ОПРЕДЕЛЕНИЕ": "определение", "ПОСТАНОВЛЕНИЕ": "постановление", "ИСПОЛНИТЕЛЬНЫЙ ЛИСТ": "исп. лист"}.get(
        title, "письмо" if not title else title.lower())


# --- лица -------------------------------------------------------------------------------------------------------------

TOKEN = re.compile(rf"[A-Za-z{CYR}]+(?:-[A-Za-z{CYR}]+)*|\d+|\S")
PARTICLES = {"уулу", "уулы", "улуу", "улы", "углу", "кызы", "кызына", "уулуна", "уулунун", "кызынын", "уулуга", "кызыга",
             "угли", "оглы", "кизи", "гызы"}
# не имена: начала длинных слов (фамилий так не начинают) и короткие слова целиком
NOT_NAME = re.compile(
    r"^(обществ|кыргызск|кыргызстан|республик|бишкек|банк|судебн|судом|судей|закона?$|законом|районн|района?$|областн|"
    r"области|городск|города?$|государствен|налогов|управлени|служб|министерств|исполнител|исполнительн|постановлени|"
    r"постановил|определени|определил|приказ|решени|гражданск|кодекс|статьи|статья|задолженн|взыскани|взыскател|"
    r"учреждени|кредитн|финансов|микрофинанс|компани|агентств|департамент|мэри|муниципальн|предприяти|предпринимател|"
    r"акционерн|ограниченн|ответственност|индивидуальн|социальн|согласно|истребова|обязать|наложить|сведени|денежн|"
    r"средств|копию|копия|подлинник|председател|секретар|заявлени|заявител|ходатайств|представлени|представител|"
    r"октябрьск|первомайск|ленинск|свердловск|аламудунск|сокулукск|жайылск|панфиловск|московск|ысык-атинск|кеминск|"
    r"токмокск|нарынск|чуйск|ноокенск|жалал-абад|баткенск|таласск|иссык-кульск|ошск|подразделени|прокуратур|"
    r"генеральн|бишкектепло|бишкекгаз|теплосет|водоканал|северэлектро|электрическ|тазалык|руководств|рассмотрев|"
    r"изучив|учитывая|поскольку|алимент|электрондук|санарип|тамгасы|векитилген|документ|несовершеннолетн|содержани|заработн|госпошлин|исполнительск|приложени|"
    r"мыйзам|республикасы|кыргыз республ|соттун|аткаруучу|мамлекет|ответчик|должник|истец|истца|истцу|гражданин|"
    r"гражданк|кредитор|залог|договор|ипотек|лизинг|казначейств|центральн|налогоплательщ|"
    r"(?:суд|суда|суде|судья|судьи|иск|иска|иском|сом|сомов|банка|банку|ип|осоо|оао|зао|ооо|мп|пссп|псси|ссп|гкнб|мвд|"
    r"гнс|угнс|при|по|на|от|для|ул|мкр|кв|дом|тел|факс|исх|вх|пр|село|айыл|ак|кроме|также|однако|таким|всего|итого|"
    r"акт|лист|долг|дело|счет|счета|счёт|арест|ареста|ош|талас|баткен|нарын|чуй|кара|срок|ушул|верно|настоящее|"
    r"определил|установил|постановил|копия|адрес|улица|проспект|приложение|основание|исполнению|сведению|"
    r"кыргызской|республики|жогорку|кеңеш|кенеш|уюм|оон|ссi|мфк|мфо|оф|ао|тоо|кх|чп|ооо|г|гр|им|ли|менен|кол|инн|пин)$)",
    re.I)
ANCHOR = re.compile(r"(принадлежащ\w*|должник\w*|ответчик\w*|в\s+отношении|взыскани\w*\s+с|взыскать\s+с|с\s+должник\w*|"
                    r"на\s+имя|гражданин\w*|гражданк\w*|сч[её]т\w*|средств\w*|имуществ\w*|туулган|ИП|предпринимател\w*|"
                    r"физическ\w*\s+лиц\w*|к\s+ответчик\w*|карызкор\w*|жоопкер\w*|атына|(?<![А-Яа-яЁё])к(?=\s))", re.I)
NEG = re.compile(r"(судь\w*|секретар\w*|председател\w*|исполнител\w*|представител\w*|истц\w*|истец|взыскател\w*|"
                 r"в\s+пользу|прокурор\w*|адвокат\w*|нотариус\w*|в\s+составе|доверенност\w*|заявител\w*|руководител\w*|"
                 r"директор\w*|начальник\w*|специалист\w*|инспектор\w*|юрист\w*|кассир\w*|бухгалтер\w*|ребен\w*|детей|"
                 r"дети|детям|несовершеннолетн\w*|сын\w*|доч[ье]\w*|в\s+интересах|матер\w*|отц\w*|отец)", re.I)
MONTH_RE = r"(?:январ|феврал|март|апрел|ма[яй]|июн|июл|август|сентябр|октябр|ноябр|декабр)[а-я]*"
# перед датой/ИНН бывают «.», «(Муратбекова Азамата Муратбековича),» (прежнее ФИО) — 1561/2026
LEAD = r"^[\s,;:(\-–.]*(?:\([^()]{3,80}\)[\s,;:.]*)?"
DOB_AFTER = re.compile(rf"{LEAD}(?:\d{{1,2}}[\s.,/\-]+(?:\d{{1,2}}|{MONTH_RE})[\s.,/\-]+\d{{4}}|\d{{4}})\s*"
                       r"(?:-?\s*(?:года?|г\.?)\s*(?:р|рожд)|г\.?\s*р|жылы|ж\.\s*т|гр\b|года\s+рождения)", re.I)
DOB_ANY = re.compile(rf"(\d{{1,2}})[\s.,/\-]+(\d{{1,2}}|{MONTH_RE})[\s.,/\-]+(\d{{4}})", re.I)
INN_AFTER = re.compile(LEAD + r"(?:[а-яё]+\s+|\d{1,2}\s+){0,2}(?:ИНН|ПИН|инн|пин|И\.Н\.Н\.?|ИНН/ПИН)\s*[:№.\-]?\s*(\d[\d\s]{11,16}\d)")
TIESH = re.compile(r"^(?:\S+\s+){0,1}тиешел", re.I)
# ПИН сразу после имени без слова «ПИН»: «…с Мамбеталиева Асана Сейталиевича, 21606196110027.» (1560/2026)
INN_BARE = re.compile(r"^[\s,;:]*([12]\d{13})(?!\d)")


def _norm(w: str) -> str:
    return w.lower().replace("ё", "е").translate(str.maketrans("өүң", "оун"))


def _is_name(w: str) -> bool:
    if len(w) < 2 or not re.match(rf"^[{CYR}][{CYR}\-]*$", w) or NOT_NAME.match(w):
        return False
    if w.isupper():
        return len(w) >= 3
    # «Джерват-Оглы», «Ибрагимов-Салих» — каждая часть с большой буквы
    return w[0].isupper() and (w[1:].replace("-", "").islower() or all(p[:1].isupper() and p[1:].islower()
                                                                       for p in w.split("-")))


def _cap(w: str) -> str:
    return "-".join(p[:1].upper() + p[1:].lower() for p in w.split("-")) if w.isupper() else w


# кыргызские окончания падежей, приклеенные к отчеству: «Турумбековнага», «Дильмуратовнадан»
KG_SUFFIX = r"(?:га|ге|ка|ке|нын|нин|дын|дин|тын|тин|ны|ни|ды|ди|дан|ден|тан|тен|нан|нен|да|де|та|те|ла|ле|тен|дын)"
PATR = re.compile(rf"(?:вич|ич|вн|чн)(?:а|у|ем|е|ы|ой|ою)?(?:лар|лер)?{KG_SUFFIX}?$")
# «Алларахмановичтен», «Курбановналардан» (1554/2026) → «Алларахманович», «Курбановна»
KG_TAIL = re.compile(rf"(вна|чна|вич|ич)(?:лар|лер)?{KG_SUFFIX}$")


def _is_patr(w: str) -> bool:
    return len(w) >= 6 and bool(PATR.search(_norm(w))) and _is_name(w)


def _initials(toks: list[tuple[str, int, int]], i: int) -> tuple[str, int]:
    """«А.К.» / «А. К.» / «А.» с позиции i → («А.К.», индекс после)."""
    out, j = "", i
    while j + 1 < len(toks) and len(out) < 4 and re.fullmatch(r"[А-ЯЁӨҮҢ]", toks[j][0]) and toks[j + 1][0] == ".":
        out += toks[j][0] + "."
        j += 2
    return out, j


def _context_case(before: str) -> str:
    """Падеж по слову перед именем: «принадлежащих Иванову» — дательный, «с должника Иванова» — родительный."""
    if re.search(r"(?<![А-Яа-яЁё])с\s*$", before):  # «взыскание 1000 сом с Суйунбек уулу Болотбека»
        return "gen"
    m = None
    for m in ANCHOR.finditer(before):
        pass
    if not m:
        return ""
    w = m.group(1).lower()
    if w.startswith("принадлежащ") or w == "к" or w.startswith("к ") or w.endswith("у") or w.endswith("е"):
        return "dat"
    if w.startswith("в") and "отношени" in w or w.startswith("взыск") or w.startswith("с ") or w.endswith("а") \
            or w.startswith("на") or w.startswith("сч") or w.startswith("средств") or w.startswith("имуществ"):
        return "gen"
    return ""


def _anchored(text: str, start: int, end: int) -> tuple[bool, str]:
    """Есть ли рядом признак должника: слово-якорь до имени (ближе, чем «судья», «истец», «в пользу»…), дата рождения
    или ИНН после, кыргызское «…га тиешелүү». Возвращает (да/нет, падеж по якорю)."""
    before = text[max(0, start - 60):start]
    after = text[end:end + 70]
    pos = [m for m in ANCHOR.finditer(before)]
    neg = [m for m in NEG.finditer(before)]
    last_pos = pos[-1] if pos else None
    ok = False
    if last_pos is not None:
        gap = before[last_pos.end():]
        if len(re.findall(r"\S+", gap)) <= 3 and not (neg and neg[-1].start() > last_pos.start()):
            word = last_pos.group(1).lower()
            # «счетов/средств/имущества» — только вплотную к имени (слабые якоря)
            ok = not re.match(r"сч|средств|имуществ", word) or len(re.findall(r"\S+", gap)) <= 1
        # «представителя ответчика Лукьяновой М.В.» — представитель, не должник
        if ok and re.search(r"(?:представител|адвокат)\w*\s+$", before[:last_pos.start()], re.I):
            ok = False
    if not ok and (DOB_AFTER.search(after) or INN_AFTER.search(after) or INN_BARE.search(after) or TIESH.search(after)):
        ok = not (neg and len(re.findall(r"\S+", before[neg[-1].end():])) <= 2)
    # «Судья … Назирдинова Ч.Ж., рассмотрев…» — судья/исполнитель; «по иску ИП Кычановой А.И. к ОсОО…» — истец
    if ok and re.match(r"[\s,.]*(?:рассмотрев|изучив)|[\s,]*к\s+(?:ОсОО|ОАО|ЗАО|ОО|ООО|ИП\b|[А-ЯЁ][а-яё]+\w*\s+[А-ЯЁ])", after):
        ok = False
    return ok, _context_case(before) if ok else ""


def _dob(text: str) -> str:
    m = DOB_ANY.search(text)
    if not m:
        return ""
    d, mo, y = m.group(1), m.group(2), m.group(3)
    if not mo.isdigit():
        mo = str(next((i + 1 for i, name in enumerate(MONTHS_GEN) if _norm(mo)[:3] == name[:3]), 0))
    if not (1 <= int(d) <= 31 and 1 <= int(mo) <= 12 and 1900 < int(y) < 2030):
        return ""
    return f"{int(d):02d}.{int(mo):02d}.{y}"


SURNAME = re.compile(r"(ов|ев|ёв|ин|ын|ск|цк|енко|ко|ук|юк|ич|ых|их)(а|у|ой|ым|ом|ую|ая|ий|ого|ому|им)?$", re.I)
QUOTED = re.compile(r"[«\"“„][^«»\"“”„]{1,80}[»\"”“]")


def _adult(birth: str) -> bool:
    """Дети (алименты: «на содержание детей: …, 12.04.2010 г.р.») — не должники: моложе 18 лет не берём."""
    if len(birth) != 10:
        return True
    d, m, y = int(birth[:2]), int(birth[3:5]), int(birth[6:])
    t = date.today()
    return (t.year - y) - ((t.month, t.day) < (m, d)) >= 18


def birth_from_inn(inn: str) -> str:
    """ПИН физлица КР: 1-я цифра — пол (1/2), дальше ДДММГГГГ."""
    if len(inn) != 14 or inn[0] not in "12":
        return ""
    b = _dob(f"{inn[1:3]}.{inn[3:5]}.{inn[5:9]}")
    return b


def find_people(text: str) -> list[dict[str, Any]]:
    """Упоминания лиц и фирм в тексте документа с признаком должника. Каждое: parts (слова имени как в тексте),
    form ('fio' полное, 'kg' с уулу/кызы, 'two' фамилия+имя, 'init' фамилия+инициалы, 'org'), case, birth, inn."""
    # названия в кавычках («Бир Топ», «Марвел Групп») — фирмы, их ищет find_orgs; для поиска людей прячем
    masked = QUOTED.sub(lambda m: " " * len(m.group(0)), text)
    toks = [(m.group(0), m.start(), m.end()) for m in TOKEN.finditer(masked)]
    found: list[dict[str, Any]] = []
    i = 0
    while i < len(toks):
        w = toks[i][0]
        item = None
        nxt = [t[0] for t in toks[i + 1:i + 4]]
        if _is_name(w) and nxt and _norm(nxt[0]) in PARTICLES and len(nxt) > 1:
            if _is_name(nxt[1]):
                item, j = {"form": "kg", "parts": [_cap(w), nxt[0].lower(), _cap(nxt[1])]}, i + 3
            else:
                ini, j = _initials(toks, i + 2)
                if ini:
                    item = {"form": "init", "parts": [_cap(w), nxt[0].lower(), ini]}
        elif _is_name(w) and len(nxt) >= 3 and _is_name(nxt[0]) and _is_name(nxt[1]) and _norm(nxt[2]) in PARTICLES:
            # узбекское/казахское отчество: «Канаеву Илесбеку Сотволди угли», «Дехкан Адилет Иброхим улы»
            item, j = {"form": "uz", "parts": [_cap(w), _cap(nxt[0]), _cap(nxt[1]), nxt[2].lower()]}, i + 4
        elif _is_name(w) and len(nxt) >= 2 and _is_name(nxt[0]) and _is_patr(nxt[1]) and not _is_patr(nxt[0]):
            item, j = {"form": "fio", "parts": [_cap(w), _cap(nxt[0]), _cap(nxt[1])]}, i + 3
        elif _is_name(w) and len(nxt) >= 3 and (SURNAME.search(w) or w.isupper()) and _is_name(nxt[0]) \
                and _is_name(nxt[1]) and not _is_patr(nxt[1]) and _is_patr(nxt[2]):
            # двойное имя: «ЧАЛОВА АЗИРЕТ АЛИ ЧАЛОВИЧА»
            item, j = {"form": "fio", "parts": [_cap(w), _cap(nxt[0]) + " " + _cap(nxt[1]), _cap(nxt[2])]}, i + 4
        elif _is_name(w):
            ini, j = _initials(toks, i + 1) if not w.isupper() else ("", i)
            if ini and SURNAME.search(w):  # «Акматову А.К.»; «Ахмеда Г.», «Назире М.» — это имена, не фамилии
                item = {"form": "init", "parts": [w, ini]}
            elif len(nxt) > 1 and _is_name(nxt[0]) and _norm(nxt[1]) == _norm(w) and not _is_patr(nxt[0]):
                item, j = {"form": "two", "parts": [_cap(w), _cap(nxt[0])]}, i + 3  # «Алмазбекову Самату Алмазбекову»
            elif nxt and _is_name(nxt[0]) and w.isupper() == nxt[0].isupper() and not (len(nxt) > 1 and _is_name(nxt[1])) \
                    and not _is_patr(nxt[0]) and not (i > 0 and _is_name(toks[i - 1][0]) and not toks[i - 1][0].isupper()
                                                      and SURNAME.search(toks[i - 1][0])):
                # не «…дауниной Натальи Николаевны» (фамилию съело распознавание) и не хвост «Велямова Рахметжана Ахматовина»
                # фамилия + имя без отчества: похоже на фамилию — или сразу дата рождения/ИНН («Асылан Актану, 22 июля…»)
                close = masked[toks[i + 1][2]:toks[i + 1][2] + 60]
                if SURNAME.search(w) and not SURNAME.search(nxt[0]) or DOB_AFTER.search(close) or INN_AFTER.search(close):
                    item, j = {"form": "two", "parts": [_cap(w), _cap(nxt[0])]}, i + 2
        elif re.fullmatch(r"[А-ЯЁ]", w) and i + 1 < len(toks) and toks[i + 1][0] == ".":
            ini, j = _initials(toks, i)
            if ini and j < len(toks) and _is_name(toks[j][0]) and not toks[j][0].isupper() and SURNAME.search(toks[j][0]):
                item, j = {"form": "init", "parts": [toks[j][0], ini]}, j + 1
        if item is None:
            i += 1
            continue
        start, end = toks[i][1], toks[j - 1][2]
        ok, case = _anchored(text, start, end)
        # перечень: «принадлежащих Догтурбекову У.Д. и Джамалкиянову Т.С.», кыргызское «… жана …»; прежнее ФИО в скобках
        if not ok and found and re.fullmatch(r"[\s,;]*(?:и|,|жана|\()?[\s,;]*", text[found[-1]["end"]:start]):
            ok, case = True, found[-1]["case"]
        if item["form"] == "two" and not ok:
            i += 1
            continue
        if ok and not case and item["form"] != "fio" and found and start - found[-1]["end"] < 120:
            # список «Атышева Алтынбека Намырбековича. ПИН: … Абдыжапар уулу Алишера. ПИН: …» — падеж как у соседа
            prev = found[-1]
            case = prev["case"] or (_gender_case(KG_TAIL.sub(r"\1", prev["parts"][2]))[1].replace("nom", "")
                                    if prev["form"] == "fio" else "")
        if ok:
            after = text[end:end + 70]
            m = DOB_AFTER.search(after)
            before = text[max(0, start - 45):start]
            item["birth"] = _dob(m.group(0)) if m else (_dob(before) if re.search(r"туулган", before) else "")
            if not item["birth"]:  # дата сразу после имени без «г.р.»: «…Акыл Маратовича 28.04.1999 При наличии…»
                m = re.match(r"[\s,.]*(\d{1,2}\.\d{1,2}\.\d{4})(?![\d.]*\s*(?:года?|г\.)\s*(?:№|за|вынес|выдан))", after)
                b = _dob(m.group(1)) if m else ""
                item["birth"] = b if b and int(b[6:]) <= date.today().year - 18 else ""
            m = INN_AFTER.search(after) or INN_BARE.search(after)
            if not m:  # «…, 26 июля 1996 года рождения, ПИН 12607199600149» — ПИН после даты рождения
                d = DOB_AFTER.search(after)
                m = d and INN_AFTER.search(text[end + d.end():end + d.end() + 50])
            item["inn"] = re.sub(r"\D", "", m.group(1)) if m and len(re.sub(r"\D", "", m.group(1))) == 14 else ""
            item["birth"] = item["birth"] or birth_from_inn(item["inn"])
            item.update(case=case, pos=start, end=end)
            if _adult(item["birth"]):
                found.append(item)
        i = j
    found += find_orgs(text)
    found.sort(key=lambda x: x["pos"])
    return found


ORG = re.compile(r"(Обществ\w*\s+с\s+ограниченной\s+ответственностью|Открыт\w*\s+акционерн\w*\s+обществ\w*|"
                 r"Закрыт\w*\s+акционерн\w*\s+обществ\w*|Общественн\w*\s+объединени\w*|Обществ\w*\s+с\s+дополнительной\s+"
                 r"ответственностью|Крестьянск\w*\s+(?:фермерск\w*\s+)?хозяйств\w*|Товариществ\w*\s+с\s+ограниченной\s+"
                 r"ответственностью|Государственн\w*\s+предприяти\w*|ОсОО|ОАО|ЗАО|ООО|ОДО|ОО|КХ|ЧП|ТОО|ГП)\s*"
                 # «ОсОО Строительная компания "Олимп"» (1562/2026) — до трёх слов перед кавычкой
                 rf"((?:[{CYR}][а-яё]+\s+){{0,3}}?)[«\"“„”']+\s*([^«»\"“”„]{{2,60}}?)\s*[»\"”“']")
ORG_SHORT = (("обществ", "ОсОО"), ("открыт", "ОАО"), ("закрыт", "ЗАО"), ("общественн", "ОО"), ("крестьянск", "КХ"),
             ("товариществ", "ТОО"), ("государствен", "ГП"))


def find_orgs(text: str) -> list[dict[str, Any]]:
    out = []
    for m in ORG.finditer(text):
        name = " ".join(m.group(3).split()).strip(" ,.")
        gap = " ".join(m.group(2).split())
        if not name or re.search(r"(?i)банк|bank|толубай|финанс|кредит|микро|страхов|ломбард", gap + " " + name):
            continue
        ok, _ = _anchored(text, m.start(), m.end())
        if not ok:
            continue
        form = m.group(1)
        short = next((s for k, s in ORG_SHORT if form.lower().startswith(k)), form)
        after = text[m.end():m.end() + 70]
        inn = INN_AFTER.search(after)
        out.append({"form": "org", "parts": [f"{short} {gap + ' ' if gap else ''}«{name}»"], "case": "", "birth": "",
                    "inn": re.sub(r"\D", "", inn.group(1)) if inn and len(re.sub(r"\D", "", inn.group(1))) == 14 else "",
                    "pos": m.start(), "end": m.end()})
    return out


# --- именительный падеж -------------------------------------------------------------------------------------------

def _gender_case(patr: str) -> tuple[str, str]:
    p = _norm(patr)
    for pat, g, c in ((r"(?:вич|ич)$", "m", "nom"), (r"(?:вич|ич)а$", "m", "gen"), (r"(?:вич|ич)у$", "m", "dat"),
                      (r"(?:вич|ич)ем$", "m", "ins"), (r"(?:вич|ич)е$", "m", "pre"), (r"(?:вн|чн)а$", "f", "nom"),
                      (r"(?:вн|чн)ы$", "f", "gen"), (r"(?:вн|чн)е$", "f", "dat"), (r"(?:вн|чн)у$", "f", "acc"),
                      (r"(?:вн|чн)(?:ой|ою)$", "f", "ins")):
        if re.search(pat, p):
            return g, c
    return "", ""


def _sub(word: str, pattern: str, repl: str) -> str:
    """Замена окончания с сохранением регистра первой буквы."""
    return re.sub(pattern, repl, word, flags=re.I)


def surname_nom(s: str, g: str, c: str) -> str:
    if not c or c == "nom" or "-" in s and len(s) < 4:
        return s
    if g == "m":
        if c == "gen":
            for a, b in ((r"(ск|цк)ого$", r"\1ий"), (r"(ов|ев|ёв|ин|ын)а$", r"\1"), (r"([бвгджзклмнпрстфхцчшщ])а$", r"\1"),
                         (r"ия$", "ий")):
                if re.search(a, s, re.I):
                    return _sub(s, a, b)
        if c == "dat":
            for a, b in ((r"(ск|цк)ому$", r"\1ий"), (r"(ов|ев|ёв|ин|ын)у$", r"\1"), (r"([бвгджзклмнпрстфхцчшщ])у$", r"\1"),
                         (r"ию$", "ий")):
                if re.search(a, s, re.I):
                    return _sub(s, a, b)
        if c == "ins":
            for a, b in ((r"(ск|цк)им$", r"\1ий"), (r"(ов|ев|ёв|ин|ын)ым$", r"\1"), (r"([бвгджзклмнпрстфхцчшщ])ом$", r"\1")):
                if re.search(a, s, re.I):
                    return _sub(s, a, b)
        if c == "pre" and re.search(r"([бвгджзклмнпрстфхцчшщ])е$", s, re.I):
            return s[:-1]
        return s
    if g == "f":
        for a, b in ((r"(ск|цк)ой$", r"\1ая"), (r"(ск|цк)ую$", r"\1ая"), (r"(ов|ев|ёв|ин|ын)(?:ой|ою)$", r"\1а"),
                     (r"(ов|ев|ёв|ин|ын)у$", r"\1а")):
            if re.search(a, s, re.I):
                return _sub(s, a, b)
    return s


def name_nom(n: str, g: str, c: str) -> str:
    if not c or c == "nom":
        return n
    rules: tuple[tuple[str, str], ...] = ()
    if g == "m":
        rules = {"gen": ((r"ия$", "ий"), (r"([ае])я$", r"\1й"), (r"ьи$", "ья"), (r"([бвгджзклмнпрстфхцчшщ])а$", r"\1")),
                 "dat": ((r"ию$", "ий"), (r"([ае])ю$", r"\1й"), (r"ье$", "ья"), (r"([бвгджзклмнпрстфхцчшщ])у$", r"\1"),
                         (r"([бвгджзклмнпрстфхцчшщ])е$", r"\1а")),  # «Денисову Никите» → «Никита»
                 "ins": ((r"ием$", "ий"), (r"([ае])ем$", r"\1й"), (r"([бвгджзклмнпрстфхцчшщ])ом$", r"\1")),
                 "pre": ((r"ии$", "ий"), (r"([бвгджзклмнпрстфхцчшщ])е$", r"\1"))}.get(c, ())
    elif g == "f":
        rules = {"gen": ((r"ии$", "ия"), (r"([гкхжшчщ])и$", r"\1а"), (r"ы$", "а"), (r"([лн])и$", r"\1ь"), (r"ьи$", "ья")),
                 "dat": ((r"ии$", "ия"), (r"ье$", "ья"), (r"([бвгджзклмнпрстфхцчшщ])е$", r"\1а"), (r"([лн])и$", r"\1ь")),
                 "acc": ((r"ию$", "ия"), (r"([бвгджзклмнпрстфхцчшщ])у$", r"\1а"), (r"ю$", "я")),
                 "ins": ((r"ией$", "ия"), (r"ой$", "а"), (r"ей$", "я"), (r"ью$", "ь"))}.get(c, ())
    for a, b in rules:
        if re.search(a, n, re.I):
            return _sub(n, a, b)
    return n


def patr_nom(p: str, g: str) -> str:
    p = KG_TAIL.sub(r"\1", p)
    if g == "m":
        return re.sub(r"(вич|ич)(а|у|ем|е)$", r"\1", p)
    if g == "f":
        return re.sub(r"(вн|чн)(ы|е|у|ой|ою)$", r"\1а", p)
    return p


def nominative(item: dict[str, Any]) -> str:
    """Имя в именительном падеже, как пишет отдел в ответе: «Исманкулов Каныбек Осмоналиевич», «Тилек уулу Алымбек»,
    «Акматов А.К.». Падеж берём по отчеству, нет отчества — по слову перед именем («принадлежащих» — дательный)."""
    parts, form, case = list(item["parts"]), item["form"], item.get("case") or ""
    if form == "org":
        return parts[0]
    if form == "fio":
        g, c = _gender_case(KG_TAIL.sub(r"\1", parts[2]))
        if not g:
            return " ".join(parts)
        if c == "nom" and g == "f" and re.search(r"(ов|ев|ин|ын)ой$", _norm(parts[0])):
            c = case or "gen"  # отчество распознано без падежа: «с Мокушовой Зарины Мокушовна»
        return " ".join([surname_nom(parts[0], g, c), name_nom(parts[1], g, c), patr_nom(parts[2], g)])
    if form == "uz":
        g = "f" if _norm(parts[3]) in ("кизи", "кызы", "гызы") else "m"
        return " ".join([surname_nom(parts[0], g, case), name_nom(parts[1], g, case), parts[2], parts[3]])
    if form == "kg" or (form == "init" and len(parts) == 3):
        g = "f" if _norm(parts[1]).startswith("кыз") else "m"
        part = "кызы" if g == "f" else "уулу"
        given = parts[2] if form == "init" else name_nom(parts[2], g, case)
        return " ".join([parts[0], part, given])
    sur = parts[0]
    s = _norm(sur)
    if re.search(r"(ов|ев|ин|ын|ск|цк)ой$", s):
        g, c = "f", case or "gen"
    elif case == "dat" and re.search(r"у$", s):
        g, c = "m", "dat"
    elif case == "gen" and re.search(r"(ов|ев|ин|ын)а$", s):
        g, c = "m", "gen"
    elif case == "dat" and form == "two" and re.search(r"[бвгджзклмнпрстфхцчшщ]у$", _norm(parts[1])):
        g, c = "m", "dat"  # «принадлежащих Асылан Актану» → «Асылан Актан»
    elif form == "two" and re.search(r"(ов|ев|ин|ын)у$", s) and re.search(r"[бвгджзклмнпрстфхцчшщ]у$", _norm(parts[1])):
        g, c = "m", "dat"  # «…, и Абдимажитову Абдулазизу, 04.04.2000 г.р.» — падеж по самим словам
    else:
        g, c = "", ""
    rest = parts[1] if form == "init" else name_nom(parts[1], g, c) if g else parts[1]
    return " ".join([surname_nom(sur, g, c) if g else sur, rest])


def person_key(name: str) -> tuple[str, str]:
    """Ключ для склейки упоминаний одного лица: 5 букв фамилии и 3 буквы имени (или инициал)."""
    words = [w for w in re.split(r"[\s.]+", name) if w and _norm(w) not in PARTICLES]
    if not words:
        return "", ""
    if re.match(r"^(ОсОО|ОАО|ЗАО|ООО|ОО|КХ|ЧП|ОДО|ТОО|ГП)\b", name):
        return _norm(re.sub(r"[«»\"]", "", name)), ""
    return _norm(words[0])[:5], _norm(words[1])[:3] if len(words) > 1 else ""


# --- разбор партии ------------------------------------------------------------------------------------------------

RANK = {"fio": 3, "kg": 3, "uz": 3, "org": 3, "two": 2, "init": 1, "inn": 0}


ORG_NAME = re.compile(r"^(ОсОО|ОАО|ЗАО|ООО|ОО|КХ|ЧП|ОДО|ТОО|ГП)\b")


def _close(a: str, b: str, limit: int = 1) -> bool:
    """Слова почти одинаковы (ошибка распознавания): не больше limit замен/вставок/пропусков букв."""
    if abs(len(a) - len(b)) > limit:
        return False
    prev = list(range(len(b) + 1))
    for i, ca in enumerate(a, 1):
        cur = [i] + [0] * len(b)
        for j, cb in enumerate(b, 1):
            cur[j] = min(prev[j] + 1, cur[j - 1] + 1, prev[j - 1] + (ca != cb))
        if min(cur) > limit:
            return False
        prev = cur
    return prev[-1] <= limit


def _words(name: str) -> list[str]:
    return [w for w in re.split(r"[\s.]+", name) if w and _norm(w) not in PARTICLES]


def _org_core(name: str) -> str:
    q = re.search(r"«(.+)»", name)  # «ОсОО Строительная компания «Олимп»» = «ОсОО Строительная фирма «Олимп»»
    return re.sub(r"[^а-яa-z0-9]", "", _norm(q.group(1) if q else ORG_NAME.sub("", name)))


def same_person(a: dict[str, Any], b: dict[str, Any], loose: bool = False) -> bool:
    """Одно ли лицо. ИНН у обоих — решает ИНН. Иначе фамилия (5 букв или одна опечатка) и имя (3 буквы, или инициал);
    разные даты рождения — тёзки. Одна дата рождения и то же имя — одно лицо, даже если распознавание исказило фамилию
    («Доолетапиев»/«Деолоталиев»). loose — внутри одного документа «Редин О.В.» = «Редин Владлен Олегович»."""
    if a.get("inn") and b.get("inn"):
        return a["inn"] == b["inn"]
    if bool(ORG_NAME.match(a["name"])) != bool(ORG_NAME.match(b["name"])):
        return False
    if ORG_NAME.match(a["name"]):
        ca, cb = _org_core(a["name"]), _org_core(b["name"])
        return bool(ca) and _close(ca, cb, 2 if len(ca) > 6 else 0)
    wa, wb = _words(a["name"]), _words(b["name"])
    if not wa or not wb:
        return False
    ba, bb = a.get("birth") or "", b.get("birth") or ""
    if ba and bb and ba != bb:
        return False
    sa, sb = _norm(wa[0]), _norm(wb[0])
    na, nb = (_norm(wa[1]) if len(wa) > 1 else ""), (_norm(wb[1]) if len(wb) > 1 else "")
    sur_ok = sa[:5] == sb[:5] or len(sa) >= 6 and _close(sa[:8], sb[:8], 1)
    if na and nb:
        name_ok = na[0] == nb[0] if min(len(na), len(nb)) == 1 else na[:3] == nb[:3] or _close(na[:6], nb[:6], 1)
    else:
        name_ok = True
    if sur_ok and name_ok:
        return True
    if ba and ba == bb and name_ok and len(na) > 1 and len(nb) > 1 and _close(sa[:8], sb[:8], 3):
        return True
    return loose and sur_ok


def _join(rows: list[dict[str, Any]], row: dict[str, Any], loose: bool = False) -> dict[str, Any]:
    """Добавить лицо в список или склеить с уже найденным (полное ФИО главнее «Фамилия И.О.»)."""
    for r in rows:
        if same_person(r, row, loose and "init" in (r["form"], row["form"])):
            if RANK[row["form"]] > RANK[r["form"]]:
                r.update(name=row["name"], form=row["form"])
            r["birth"] = r["birth"] or row["birth"]
            r["inn"] = r["inn"] or row["inn"]
            if "_names" in r and row is not r:  # разбор письма: какие написания ФИО встречались и сколько раз
                r["_ends"] += row.get("_ends", [])
                for nm, (rank, w) in row.get("_names", {}).items():
                    r["_names"][nm] = [rank, r["_names"].get(nm, [rank, 0])[1] + w]
                row["_names"] = {}
            for s in row.get("sources") or []:
                x = next((x for x in r["sources"] if x["letter"] == s["letter"] and x["page"] == s["page"]), None)
                if x is None:
                    r["sources"].append(s)
                elif x is not s:  # то же лицо ещё раз на той же странице — подсветим и это место
                    x.setdefault("marks", []).extend(m for m in s.get("marks") or [] if m not in x["marks"])
            return r
    rows.append(row)
    return row

def _page_of(doc: dict[str, Any], pos: int) -> int:
    """Страница PDF, на которой стоит место текста документа."""
    return next(p for p, s in reversed(list(zip(doc["pages"], doc["starts"]))) if s <= pos)


ESTABLISH = re.compile(r"УСТАНОВИЛ|У С Т А Н О В И Л")
# с чего начинается само решение: «Истребовать…», «Наложить арест…», «Представление … удовлетворить»
ACT = re.compile(r"истребова|наложи|обяза|сн[яи]т|отмен|обрати|удовлетвор|предостав|запрет|взыска|арест|выда|направ|"
                 r"разреши|приня|отказ|освобод|приостан|возобнов|ходатайств|представлени|заявлени", re.I)


def resolve_parts(text: str) -> list[tuple[int, int]]:
    """Резолютивные части: от «ОПРЕДЕЛИЛ:» / «ПОСТАНОВИЛ:» до следующего «УСТАНОВИЛ» или конца. В склеенной пачке их
    несколько; кусок от «УСТАНОВИЛ» без своего «ОПРЕДЕЛИЛ» (не распознан — 1550/2026) берём целиком. Нет ни одного
    «ОПРЕДЕЛИЛ» — пусто (письма, приказы: смотрим весь документ)."""
    # OCR часто ставит «ОПРЕДЕЛИЛ:» не на место — после самого решения, перед «Судья: … Копия верна» (1556, 1005/2026):
    # такое не считаем; ни одного настоящего — смотрим весь документ. Уголовные дела (выемка у банков) — тоже весь.
    # кыргызские («АНЫКТАДЫ», «ТАПТЫ») OCR раскладывает совсем вперемешку (1024/2026) — там весь документ
    real = [m for m in RESOLVE.finditer(text) if m.group(1)[0] in "ОПР" and ACT.search(text[m.end():m.end() + 150])
            and not re.search(r"(?i)судья|председательств|копия\s+верна", text[m.end():m.end() + 40])]
    if not real or re.search(r"уголовн\w*\s+дел", text, re.I):
        return []
    cuts = [0] + [m.start() for m in ESTABLISH.finditer(text)] + [len(text)]
    parts = []
    for a, b in zip(cuts, cuts[1:]):
        r = [m.start() for m in real if a <= m.start() < b]
        if r:
            parts.append((r[0], b))
        elif a:
            parts.append((a, b))
    return parts


def _in_part(row: dict[str, Any], item: dict[str, Any], res_text: str) -> bool:
    """Фамилия (как в тексте, первые 5 букв) или название фирмы есть в резолютивной части. Первую букву OCR портит
    («29.0сукеевой») — тогда ищем буквы со 2-й по 6-ю. Короткие («Хэ», «Ли») — считаем, что есть."""
    w = _org_core(row["name"]) if item["form"] == "org" else _norm(item["parts"][0].split()[0])
    if len(w) < 3 or w[:5] in res_text or len(w) >= 6 and w[1:6] in res_text:
        return True
    # фамилию в части OCR съел, имя и отчество остались: «fea ДАНИЯРа САРЛЫКОВИЧа» (1560/2026)
    return item["form"] == "fio" and f" {_norm(item['parts'][1])} {_norm(item['parts'][2])}" in res_text


def parse_letter(name: str, pages: list[str]) -> dict[str, Any]:
    """Одно письмо (PDF): документы и лица в них, по документам (лицо в документе — один раз). Как отдел (02.11.2026):
    должник — тот, чья фамилия есть в резолютивной части («ОПРЕДЕЛИЛ:», «ПОСТАНОВИЛ:»); полное ФИО, дата рождения и
    ИНН — из любого места документа (в части OCR часто рвёт список: «Джаманкулова Эльну»). В части никого не нашли
    (или её нет — письма, приказы) — весь документ."""
    docs = split_docs(pages)
    people: list[dict[str, Any]] = []
    for d in docs:
        parts = resolve_parts(d["text"])
        res_text = _norm(" ".join(d["text"][a:b] for a, b in parts))
        res_text += " " + re.sub(r"[^а-яa-z0-9]", "", res_text)  # для фирм — без пробелов и кавычек
        def src(pos: int, end: int, check: str = "", d: dict[str, Any] = d) -> dict[str, Any]:
            page = _page_of(d, pos)
            start = d["starts"][d["pages"].index(page)]
            # marks — место на странице в буквах (без пробелов и знаков): окошко письма обводит эти слова
            return {"letter": letter_no(name), "file": name, "page": page, "kind": d["kind"], "check": check, "pos": pos,
                    "snippet": d["text"][max(0, pos - 100):end + 100],
                    "marks": [[len(_nc(d["text"][start:pos])), len(_nc(d["text"][pos:end]))]]}
        rows = []
        for item in find_people(d["text"]):
            # само упоминание стоит в резолютивной части — его ФИО, дата и ИНН главнее (заказчик 02.11.2026)
            inside = any(a <= item["pos"] < b for a, b in parts)
            nm = nominative(item)
            row = {"name": nm, "form": item["form"], "birth": item.get("birth") or "", "inn": item.get("inn") or "",
                   "sources": [src(item["pos"], item["end"])], "_ends": [item["end"]],
                   "_names": {nm: [RANK[item["form"]], 1.5 if inside else 1.0]}}
            if person_key(row["name"])[0]:
                rows.append((bool(parts) and _in_part(row, item, res_text), inside, row))
        in_res = any(res for res, _, _ in rows)
        named = [r for res, _, r in rows if res]
        local: list[dict[str, Any]] = []
        for res, _, row in sorted(rows, key=lambda x: not x[1]):
            # то же лицо, но в части OCR исказил фамилию («Жалаловой» вместо «Жапаловой», 1554) — тоже берём
            if res or not in_res or any(same_person(r, row, True) for r in named):
                if parts and not in_res:  # решение есть, а лица в нём не нашёл — взяли из всего текста
                    row["sources"][0]["check"] = "в решении никого не нашёл — взято из всего текста"
                _join(local, row, loose=True)
        # ПИН/ИНН должника есть, а ФИО OCR разорвал («…с Краснобородкина 21910198701453») — строка для ручной проверки
        lost = bad = 0
        for a, b in parts or [(0, len(d["text"]))]:
            for m in re.finditer(r"(?<!\d)([12]\d{13})(?!\d)", d["text"][a:b]):
                inn, pos = m.group(1), a + m.start()
                birth = birth_from_inn(inn)
                if not birth or any(r["inn"] == inn for r in local) or not _adult(birth):
                    continue
                before = d["text"][max(0, pos - 80):pos]
                if re.search(r"(?i)истц|истец|взыскател|представител|судь|в\s+пользу|секретар", before) or not re.search(
                        r"(?i)пин|инн|взыскани|должник|рождени|г\.\s*р|с\s+\S+\s*$", before):
                    continue
                # ПИН в решении, а ФИО — выше, в «УСТАНОВИЛ» (в решении строку порвал OCR) — берём то лицо
                other = next((r for _, _, r in rows if r["inn"] == inn), None)
                if other:
                    _join(local, other, loose=True)
                    continue
                # «Асановой Арууке Толобековне, 26 июля 1996 года рождения, ПИН …» — ПИН к лицу прямо перед ним (тот же
                # пол), иначе к единственному лицу с той же датой рождения
                near = [(e, r) for r in local if not r["inn"] and r["form"] != "org" for e in r["_ends"]
                        if pos - 120 <= e < pos and _gender(r["name"]) in ("", "f" if inn[0] == "1" else "m")]
                same = [r for r in local if not r["inn"] and r["birth"] == birth and r["form"] != "org"]
                hit = max(near, key=lambda x: x[0])[1] if near else same[0] if len(same) == 1 else None
                if hit is not None:
                    hit["inn"] = inn
                    s = src(pos, pos + 14)  # и ПИН обвести в окошке письма (если на той же странице)
                    x = next((x for x in hit["sources"] if x["page"] == s["page"]), None)
                    if x is not None:
                        x["marks"] += s["marks"]
                    if hit["birth"] and hit["birth"] != birth:
                        hit["sources"][0]["check"] = f"дата рождения {hit['birth']}, а по ПИН {birth} — проверьте"
                        bad += 1
                    hit["birth"] = hit["birth"] or birth
                    continue
                lost += 1
                local.append({"name": "", "form": "inn", "birth": birth, "inn": inn, "_ends": [], "_names": {},
                              "sources": [src(pos, pos + 14, "ФИО не распознано — есть только ПИН")]})
        for r in local:
            # ФИО — как чаще написано в документе (OCR портит по-разному), при равенстве — как в решении
            if r["_names"]:
                r["name"] = max(r["_names"].items(), key=lambda x: (x[1][0], x[1][1]))[0]
            del r["_ends"], r["_names"]
            pb = birth_from_inn(r["inn"])
            if pb and r["birth"] and pb != r["birth"] and not r["sources"][0]["check"]:
                r["sources"][0]["check"] = f"дата рождения {r['birth']}, а по ПИН {pb} — проверьте"
                bad += 1
        # по порядку в письме (страница, место на странице) — удобно сверять с PDF (заказчик 02.11.2026)
        local.sort(key=lambda r: r["sources"][0]["pos"])
        d["people"], d["lost"], d["bad"], d["res"] = len(local), lost, bad, bool(parts)
        d["fallback"] = bool(parts) and not in_res
        people += local
    return {"file": name, "no": letter_no(name), "pages": len(pages),
            "docs": [{"page": d["page"], "pages": len(d["pages"]), "title": d["title"], "kind": d["kind"],
                      "people": d["people"], "lost": d["lost"], "status": doc_status(d)} for d in docs],
            "people": people}


COVER = re.compile(r"(?i)направля\w*|к\s+исполнению|reception|сопроводительн|приложени\w*\s*:")


def doc_status(d: dict[str, Any]) -> str:
    """Что показать человеку по документу: «лиц 3» / ручная проверка. Должник должен быть в решении («ОПРЕДЕЛИЛ»,
    «ПОСТАНОВИЛ»); никого не нашли — «не определён (ручная проверка)» (заказчик 02.11.2026). Пустой лист-штамп или
    сопроводительное — без проверки."""
    n, lost = d["people"], d["lost"]
    if not n:
        if not d["res"] and COVER.search(d["text"]) and d["kind"] == "письмо":
            return "сопроводительное, лиц нет"
        return "лиц: не определён (ручная проверка)"
    s = f"лиц {n}"
    if lost:
        s += f", из них {lost} — только ПИН, ФИО не распознано (ручная проверка)"
    if d["bad"]:
        s += f", у {d['bad']} дата рождения и ПИН разные (ручная проверка)"
    if d["fallback"]:
        s += " — в решении никого не нашёл, взято из всего текста (ручная проверка)"
    elif not d["res"]:
        s += " (решение не выделено — по всему тексту)"
    return s


def _gender(name: str) -> str:
    """Пол по отчеству / «уулу», «кызы»: 'm', 'f' или '' (не понять)."""
    n = _norm(name)
    if re.search(r"(вна|чна)$|\bкызы\b", n):
        return "f"
    if re.search(r"(вич|ич)$|\bуулу\b", n):
        return "m"
    return ""


def merge_people(parsed: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Одно лицо в разных документах и письмах — одной строкой; откуда взято — списком. lift_only — лицо только в
    документах о снятии ареста (в ответ не берём, заказчик 27.10.2026)."""
    out: list[dict[str, Any]] = []
    for letter in parsed:
        for p in letter["people"]:
            _join(out, {**p, "sources": list(p["sources"])})
    for row in out:
        row["kind"] = "юр" if row["form"] == "org" else "физ"
        row["lift_only"] = all(s["kind"] == "снятие ареста" for s in row["sources"])
        # ручная проверка — если ни в одном документе лицо не нашлось нормально (в решении, с ФИО)
        row["check"] = "ФИО не распознано — есть только ПИН" if row["form"] == "inn" else \
            next((s["check"] for s in row["sources"] if s.get("check")), "") \
            if all(s.get("check") for s in row["sources"]) else ""
        row["letters"] = sorted({s["letter"] for s in row["sources"]}, key=lambda x: int(x or 0))
    # по порядку файлов и страниц — где лицо встретилось впервые (заказчик 02.11.2026: сверяю по PDF постранично)
    first = lambda r: min((int(s["letter"] or 0), s["page"], s.get("pos", 0)) for s in r["sources"])
    return sorted(out, key=first)

def parse_batch(folder: str | Path) -> dict[str, Any]:
    folder = Path(folder)
    pdfs = letters(folder)
    texts = read_texts(pdfs)
    parsed = [parse_letter(p.name, texts[str(p)]) for p in pdfs]
    nos = [letter_no(p.name) for p in pdfs]
    return {"path": str(folder), "name": folder.name, "date": folder_date(folder.name), "numbers": numbers_text(nos),
            "letters": [{k: v for k, v in x.items() if k != "people"} | {"people": len(x["people"])} for x in parsed],
            "people": merge_people(parsed), "answered": [a.name for a in answers_in(folder)]}


# --- ответ ------------------------------------------------------------------------------------------------------------

def answer_template(folder: Path) -> Path | None:
    """Последний по времени ответ-служебка (.docx с «Настоящим» и «Кроме»/списком) этого или прошлого года."""
    cands: list[Path] = []
    for root in (folder.parent, folder.parent.parent / str(int(folder.parent.name) - 1) if folder.parent.name.isdigit() else None):
        if root is None or not root.is_dir():
            continue
        cands += [p for p in root.rglob("*.docx") if not p.name.startswith("~$") and re.search(r"(?i)ответ", p.name)]
        if cands:
            break
    cands.sort(key=lambda p: p.stat().st_mtime, reverse=True)
    for p in cands[:20]:
        try:
            xml = zipfile.ZipFile(p).read("word/document.xml").decode("utf8")
        except (OSError, KeyError, zipfile.BadZipFile):
            continue
        paras = [_para_text(x) for x in re.findall(r"<w:p[ >].*?</w:p>", xml, re.S)]
        main = next((i for i, t in enumerate(paras) if t.strip().startswith("Настоящим")), None)
        if main is not None and "принадлежащих:" in paras[main] and any(t.strip() for t in paras[main + 1:main + 3]):
            return p
    return None


def _para_text(p: str) -> str:
    return html.unescape("".join(re.findall(r"<w:t[^>]*>([^<]*)</w:t>", p)))


def _para(ppr: str, rpr: str, text: str) -> str:
    return f'<w:p>{ppr}<w:r>{rpr}<w:t xml:space="preserve">{html.escape(text, quote=False)}</w:t></w:r></w:p>'


def _ppr_rpr(p: str) -> tuple[str, str]:
    ppr = re.search(r"<w:pPr>.*?</w:pPr>", p, re.S)
    rpr = re.search(r"<w:r[ >](?:(?!</w:r>).)*?(<w:rPr>.*?</w:rPr>)", p, re.S)
    return (ppr.group(0) if ppr else ""), (rpr.group(1) if rpr else "")


# подпись: должность и отдел в одной строке («Зам. начальник ОУ …», «Мл.специалист РКО ю/л ОУ …»); фамилия «Замирбеков» — не подпись
SIGN = re.compile(r"^\s*(?:Зам\.|Заместитель|Начальник|Специалист|Мл\.\s*специалист|Главный|Ведущий)\s*.*?(?<![А-Яа-яЁё])(?:ОУ|РКО)"
                  r"(?![А-Яа-яЁё])", re.I)


def make_answer(folder: str | Path, head: str, names: list[str], extra: list[str], replace: bool = False) -> Path:
    """«ОТВЕТ ПССИ.docx» в папке партии (см. answer_bytes). Существующий файл заменяем только с replace (человек
    подтвердил на странице)."""
    folder = Path(folder)
    out = folder / ANSWER_NAME
    if out.exists() and not replace:
        raise FileExistsError(f"Ответ уже есть: {out.name} — откройте его в папке партии")
    data = answer_bytes(folder, head, names, extra)
    tmp = out.with_name("~tmp-" + out.name)
    tmp.write_bytes(data)
    if out.exists() and not replace:
        tmp.unlink()
        raise FileExistsError(f"Ответ уже есть: {out.name}")
    replace_file(tmp, out)
    return out


def replace_file(tmp: Path, out: Path) -> None:
    """Готовый ~tmp на место ответа; открытый в Word ответ заменить нельзя — понятная ошибка."""
    try:
        os.replace(tmp, out)
    except PermissionError:
        tmp.unlink(missing_ok=True)
        raise PermissionError(f"{out.name} сейчас открыт в Word — закройте этот ворд и нажмите ещё раз") from None


def answer_bytes(folder: str | Path, head: str, names: list[str], extra: list[str]) -> bytes:
    """Ворд ответа по образцу последнего ответа-служебки года: шапка и подписи — оттуда, дата — сегодня; абзац
    «Настоящим…», нумерованный список лиц, «Кроме:» и найденные счета. Для кнопки «Скачать» — без записи на R:."""
    tpl = answer_template(archive_dir(Path(folder)))
    if tpl is None:
        raise FileNotFoundError("Нет ни одного прошлого ответа-служебки (.docx) — не с чего взять шапку и подписи")
    z = zipfile.ZipFile(tpl)
    xml = z.read("word/document.xml").decode("utf8")
    paras = list(re.finditer(r"<w:p[ >].*?</w:p>", xml, re.S))
    texts = [_para_text(m.group(0)) for m in paras]
    main = next(i for i, t in enumerate(texts) if t.strip().startswith("Настоящим"))
    sign = next((i for i in range(main + 1, len(texts)) if SIGN.match(texts[i])), len(texts))
    last = max((i for i in range(main + 1, sign) if texts[i].strip()), default=main)
    item_i = next((i for i in range(main + 1, sign) if texts[i].strip() and not texts[i].strip().startswith("Кроме")), None)
    krome_i = next((i for i in range(main + 1, sign) if texts[i].strip().startswith("Кроме")), None)
    kitem_i = next((i for i in range((krome_i or sign) + 1, sign) if texts[i].strip()), None) if krome_i is not None else None
    ppr_main, rpr_main = _ppr_rpr(paras[main].group(0))
    ppr_item, rpr_item = _ppr_rpr(paras[item_i].group(0)) if item_i is not None else (ppr_main, rpr_main)
    ppr_k, rpr_k = _ppr_rpr(paras[krome_i].group(0)) if krome_i is not None else (ppr_main, rpr_main)
    ppr_ki, rpr_ki = _ppr_rpr(paras[kitem_i].group(0)) if kitem_i is not None else (ppr_item, rpr_item)
    body = [_para(ppr_main, rpr_main, head)] + [_para(ppr_item, rpr_item, n) for n in names if n.strip()]
    if extra:
        body += [_para(ppr_k, rpr_k, "Кроме:")] + [_para(ppr_ki, rpr_ki, e) for e in extra if e.strip()]
    new_xml = xml[:paras[main].start()] + "".join(body) + xml[paras[last].end():]
    new_xml = _set_date(new_xml)
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as dst:
        for info in z.infolist():
            dst.writestr(info, new_xml.encode("utf8") if info.filename == "word/document.xml" else z.read(info.filename))
    z.close()
    return buf.getvalue()


def _set_date(xml: str) -> str:
    """«Дата 22.10.2026 г.» (дата бывает разбита на куски) → сегодняшняя; остальное в абзаце не трогаем."""
    for m in re.finditer(r"<w:p[ >].*?</w:p>", xml, re.S):
        if not _para_text(m.group(0)).strip().startswith("Дата"):
            continue
        p, done = m.group(0), False
        for t in re.findall(r"<w:t[^>]*>[^<]*</w:t>", p):
            content = _para_text(t)
            if not done and re.search(r"\d", content):
                head = content[:re.search(r"\d", content).start()]
                p = p.replace(t, '<w:t xml:space="preserve">' + head + date.today().strftime("%d.%m.%Y") + " г.</w:t>", 1)
                done = True
            elif done and re.fullmatch(r"[\d.\sг]*", content):
                p = p.replace(t, "<w:t></w:t>", 1)
        return xml[:m.start()] + p + xml[m.end():]
    return xml


def answer_head(numbers: str, when: str) -> str:
    return (f"     Настоящим на входящие письма №{numbers} от {when}г. сообщаем, что не располагаем какими-либо "
            "сведениями относительно расчетных счетов в национальной и иностранной валютах, принадлежащих:")
