"""«Запросы ГСФР»: разбор ворда запроса СКК, поиск лиц в старой АБС, ворд ответа (служебная записка в СКК).

Запросы: R:\\Банк\\...\\ГСФР\\Запросы ГГГГ\\Запросы <месяц> ГГГГ\\Запрос ГСФР №NNN от ДД.ММ.ГГ.docx, рядом ответ
«Ответ ГСФР №NNN.docx». Текст запроса почти всегда один: «…предоставить все имеющиеся сведения [за период …] в отношении:»,
дальше блоки «Физические лица» / «Юридические лица» / «Номер счета» с нумерованным списком, конец — «предоставить в
электронном формате Excel…». Опечатки (ИНН 13/15 цифр, даты) — человек правит список на странице.
"""
from __future__ import annotations

import html
import json
import os
import re
import subprocess
import tempfile
import zipfile
from datetime import date, datetime
from pathlib import Path
from typing import Any

GSFR_ROOT = Path(r"R:\Банк\Управление бухгалтерского учета и отчетности\Операционный отдел\Запросы\ГСФР")
OLD_ABS_END = date(2019, 9, 30)  # старая АБС (ОДБ): данные со 2000 г. по сентябрь 2019 г.
OLD_ABS_PS1 = Path(__file__).with_name("gsfr_old_abs.ps1")

INN = re.compile(r"(?<!\d)(\d{14})(?!\d)|ИНН\s*[:№]?\s*(\d{10,12})(?!\d)")  # КР — 14 цифр; РФ и др. — 10/12 после «ИНН»
ACC = re.compile(r"(?<!\d)(\d{16})(?!\d)")
DOB = re.compile(r"(\d{1,2})\s*[./,]\s*(\d{1,2})\s*[./,]\s*(\d{4})\s*(?:г\.?\s*р\.?|года рождения)?", re.I)
SECTION = re.compile(r"^(физическ|юридическ|индивидуальн|номер[а]? сч[её]т|сч[её]та?\b)", re.I)
ORG = re.compile(r"\b(ОсОО|ОАО|ЗАО|ООО|ТОО|ОО|ИП|LLC|LTD|LLP|Ltd|A\.S|GmbH|Inc|кооператив|фонд|компания)\b|«|\"", re.I)
FILE_NO = re.compile(r"№\s*([\d\-]+)\s*от\s*(\d{1,2})\.(\d{1,2})\.(\d{2,4})")


def year_dir(year: int | None = None) -> Path:
    return GSFR_ROOT / f"Запросы {year or date.today().year}"


def list_requests(year: int | None = None, limit: int = 60) -> list[dict[str, Any]]:
    """Запросы года, новые сверху; answered — рядом уже есть «Ответ ГСФР №N»."""
    root = year_dir(year)
    if not root.exists():
        return []
    items = []
    for p in root.rglob("*.docx"):
        if p.name.startswith("~$") or not re.match(r"(?i)запрос", p.name):
            continue
        no, when = request_no(p.name)
        answered = bool(no) and any(re.search(r"№?\s*0*%s(?!\d)" % re.escape(no.lstrip("0") or "0"), a.stem)
                                    for a in p.parent.glob("*твет*.docx"))
        items.append({"path": str(p), "name": p.name, "folder": p.parent.name, "no": no, "date": when,
                      "answered": answered, "mtime": p.stat().st_mtime})
    items.sort(key=lambda x: x["mtime"], reverse=True)
    return items[:limit]


def request_no(name: str) -> tuple[str, str]:
    """«Запрос ГСФР №365 от 23.10.26.docx» → ("365", "23.10.2026")."""
    m = FILE_NO.search(name)
    if not m:
        return "", ""
    y = m.group(4)
    y = "20" + y if len(y) == 2 else y
    return m.group(1), f"{int(m.group(2)):02d}.{int(m.group(3)):02d}.{y}"


def _txt(chunk: str) -> str:
    chunk = re.sub(r"<w:tab/>|<w:br/>", " ", chunk)
    return html.unescape(re.sub(r"<[^>]+>", "", chunk))


def docx_lines(path: Path) -> list[str]:
    """Строки документа: абзацы; строка таблицы — одной строкой (ячейки через « | »)."""
    x = zipfile.ZipFile(path).read("word/document.xml").decode("utf8")
    body = re.search(r"<w:body>(.*)</w:body>", x, re.S)
    out = []
    for m in re.finditer(r"<w:tbl>.*?</w:tbl>|<w:p[ >].*?</w:p>", body.group(1) if body else x, re.S):
        chunk = m.group(0)
        if chunk.startswith("<w:tbl>"):
            for tr in re.findall(r"<w:tr[ >].*?</w:tr>", chunk, re.S):
                out.append(" | ".join(_txt(tc) for tc in re.findall(r"<w:tc>.*?</w:tc>", tr, re.S)))
        else:
            out.append(_txt(chunk))
    lines: list[str] = []
    for r in (" ".join(r.split()) for r in out):
        # дата рождения, разорванная переносом: «… 21.» + «01.1991 г.р.» — склеиваем с предыдущей строкой
        if lines and re.search(r"\d[.,]?$", lines[-1]) and re.match(r"^(\d{1,2}[.,]\s*)?\d{4}\s*(г|$)", r):
            lines[-1] += r
        else:
            lines.append(r)
    return lines


def period_start(text: str) -> date | None:
    """Начало периода из «за период с 01.01.2010 …», «с января 2021 года», «с 2024 года»; нет — None (весь период)."""
    m = re.search(r"(?:период|начиная|с)\s*(?:с\s*)?(\d{1,2})\.(\d{1,2})\.(\d{2,4})", text)
    if m:
        y = int(m.group(3))
        return date(y + 2000 if y < 100 else y, int(m.group(2)), int(m.group(1)))
    m = re.search(r"(?:период|начиная|\bс)\s*(?:с\s*)?(?:[а-я]+\s+)?((?:19|20)\d\d)\s*г", text)
    return date(int(m.group(1)), 1, 1) if m else None


def parse_request(path: str | Path) -> dict[str, Any]:
    path = Path(path)
    lines = docx_lines(path)
    full = " ".join(lines)
    start = next((i for i, line in enumerate(lines) if "в отношении" in line), -1)
    head = full[:full.find("в отношении")] if "в отношении" in full else ""
    m = re.search(r"((?:за\s+)?период.*|начиная.*|\bс\s+(?:\d|[а-я]+\s+\d).*)", head)
    period = " ".join(m.group(1).split()).strip(" ,") if m else ""
    ps = period_start(period) if period else None
    items, kind = [], ""
    for line in lines[start + 1:]:
        low = line.lower().strip(" |")
        if re.match(r"^(сведения\s+)?(предостав|представ)", low):
            break
        if not low:
            continue
        sec = SECTION.match(low.strip(":"))
        if sec and len(line) < 45:
            w = sec.group(1)
            kind = "физ" if w.startswith("физ") else "юр" if w.startswith("юр") else "ИП" if w.startswith("инд") else "счёт"
            continue
        if low.startswith("№") or (("фио" in low or "наименование" in low) and len(line) < 80):
            continue  # шапка таблицы
        t = line if DOB.match(line.strip(" |")) else re.sub(r"^\s*\|?\s*\d{1,3}\s*[.)]?\s*\|?\s*", "", line)  # номер п/п
        inns, accs, dob = [a or b for a, b in INN.findall(t)], ACC.findall(t), DOB.search(t)
        name = INN.sub(" ", ACC.sub(" ", DOB.sub(" ", t)))
        name = re.sub(r"(?i)\b(ИНН|ПИН)\b[:.№]?|(?<![А-Яа-я])г\.?\s*р(?:\.(?![А-Яа-я])|(?![А-Яа-я.]))", " ", name)
        name = re.sub(r"\(\s*[.,;:]*\s*\)|\(\s*$", " ", name)  # скобки, оставшиеся пустыми
        name = " ".join(name.replace("|", " ").split()).strip(" ,.-–—;:")
        name = re.sub(r"(?:[\s,;:\"'“”]+[vV✓√]?)+$", "", name)  # хвосты-галочки «, : v»
        if not (name or inns or accs or dob):
            continue
        k = kind or ("юр" if ORG.search(t) else "физ")
        if k == "счёт" and not accs:
            k = "юр" if ORG.search(t) else "физ"
        if k == "счёт" and name:
            k = "юр" if ORG.search(name) else "физ"
        birth = "%02d.%02d.%s" % (int(dob.group(1)), int(dob.group(2)), dob.group(3)) if dob else ""
        other = ""
        if k != "юр" and re.search(r"\d", name):  # в ФИО цифр не бывает — разбираем, что это
            name, b2, i2, other = split_person(name)
            birth = birth or b2
            if i2 and not inns:
                inns = [i2]
        elif k == "юр":  # налоговый номер иностранной фирмы после названия: «ООО «Турвам» 6686134817»
            m = re.search(r"[\s,\-–]+(\d[\d.\s]{7,16}\d)\s*$", name)
            if m and len(re.sub(r"\D", "", m.group(1))) >= 9 and re.search(r"[A-Za-zА-Яа-я]{3}", name[:m.start()]):
                name = name[:m.start()].strip(" ,-–")
                if inns:
                    other = m.group(1)
                else:
                    inns = [re.sub(r"\D", "", m.group(1))]
        if not (name or inns or accs or birth or other):
            continue
        if not birth and inns and k == "физ":
            birth = birth_from_inn(inns[0])
        if not name and not accs and not other and items and not items[-1]["birth"] and not items[-1]["inn"]:
            items[-1].update(birth=birth, inn=inns[0] if inns else "")  # дата/ИНН перенесены на следующую строку
            continue
        items.append({"kind": k, "name": name, "inn": inns[0] if inns else "", "birth": birth,
                      "account": accs[0] if accs else "", "other": other})
        for extra in accs[1:]:
            items.append({"kind": "счёт", "name": "", "inn": "", "birth": "", "account": extra, "other": ""})
    no, when = request_no(path.name)
    return {"path": str(path), "name": path.name, "no": no, "date": when, "period": period,
            "period_start": ps.strftime("%d.%m.%Y") if ps else "",
            "old_abs": ps is None or ps <= OLD_ABS_END, "items": items}


def birth_from_inn(inn: str) -> str:
    """ПИН физлица КР: 1-я цифра пол, дальше ДДММГГГГ."""
    inn = re.sub(r"\D", "", inn or "")
    if len(inn) != 14 or inn[0] not in "12":
        return ""
    try:
        return datetime.strptime(inn[1:9], "%d%m%Y").strftime("%d.%m.%Y")
    except ValueError:
        return ""


OCR_DIGITS = str.maketrans("IlОOоoСCсЗ", "1100000003")  # «I960», «01.С5.1967» — буквы вместо цифр в датах
DOB_LOOSE = re.compile(r"(?<!\d)(\d{1,2})\s*[./,\-\s]\s*(\d{1,2})\s*[./,\-\s]\s*((?:19|20)\d\d)(?!\d)")
YEAR = re.compile(r"(?<!\d)((?:19|20)\d\d)(?!\d)")
INN_SPACED = re.compile(r"(?<!\d)([12](?:\s?\d){13})(?!\d)")  # ИНН с лишним пробелом: «2010919740073 4»
NUMBER = re.compile(r"\+?\d[\d\s\-.()]*\d|\d")


def split_person(name: str) -> tuple[str, str, str, str]:
    """ФИО физлица — только буквы. Из цифр в строке: дата рождения (или год), ИНН с пробелом, остальное
    (телефоны, карты, паспорта) — в «прочее». Возвращает (ФИО, дата, ИНН, прочее)."""
    other: list[str] = []

    def keep(m: re.Match) -> str:
        other.append(" ".join(m.group(0).strip("() ,").split()))
        return " "

    s = re.sub(r"\([^()]*\d[^()]*\)?", keep, name)  # скобки с цифрами (паспорта, карты, ОКПО)
    s = re.sub(r"\S*\d\S*", lambda m: m.group(0).translate(OCR_DIGITS), s)
    birth, inn = "", ""
    m = DOB_LOOSE.search(s)
    if m and 1 <= int(m.group(1)) <= 31 and 1 <= int(m.group(2)) <= 12:
        birth = "%02d.%02d.%s" % (int(m.group(1)), int(m.group(2)), m.group(3))
        s = s[:m.start()] + " " + s[m.end():]
    m = INN_SPACED.search(s)
    if m:
        inn = re.sub(r"\D", "", m.group(1))
        s = s[:m.start()] + " " + s[m.end():]
    m = None if birth else YEAR.search(s)
    if m:
        birth = m.group(1)  # только год рождения
        s = s[:m.start()] + " " + s[m.end():]
    if not inn:  # ИНН с опечаткой (13/15 цифр) — в графу ИНН, человек поправит
        m = re.search(r"(?<![\d.])([12][\d.\s]{11,16}\d)(?![\d.])", s)
        if m and 13 <= len(re.sub(r"\D", "", m.group(1))) <= 15:
            inn = re.sub(r"\D", "", m.group(1))
            s = s[:m.start()] + " " + s[m.end():]
    s = NUMBER.sub(keep, s)
    s = re.sub(r"(?i)(?<![А-Яа-яA-Za-z])(д|г)\.?\s*[рpо]\b\.?|\b(ИНН|ПИН|паспорт[а-я]*|выдан[а-я]*)\b[:.]?|№|\*+|(?<!\S)(г\.?|[Il])(?!\S)", " ", s)
    s = " ".join(s.replace("|", " ").replace("/", " ").split()).strip(" ,.-–—;:()")
    return s, birth, inn, ", ".join(o for o in other if o)


def name_parts(name: str) -> list[str]:
    """ФИО без скобок/латиницы: [фамилия, имя, отчество…]."""
    clean = re.sub(r"\(.*?\)|/.*$", " ", name)
    return [w for w in re.split(r"[\s,]+", clean) if re.match(r"^[А-Яа-яЁёӨөҮүҢң\-]+$", w)]


PARTICLES = {"уулу", "уулы", "улуу", "улы", "кызы", "кизи", "гызы", "угли", "оглы", "оглу"}


def fio_key(name: str) -> tuple[str, str]:
    """(фамилия, имя) для поиска. Кыргызские «Жунус уулу Алтынбек»: в АБС «уулу/кызы» то в фамилии, то в имени,
    то нет вовсе — поэтому ищем по первому слову фамилии («Жунус») и имени («Алтынбек»), частицу пропускаем.
    Порядок «Алтынбек Жунус уулу» тоже понимаем."""
    parts = name_parts(name)
    low = [w.lower() for w in parts]
    i = next((k for k, w in enumerate(low) if w in PARTICLES), -1)
    if i >= 1:
        if i + 1 < len(parts):
            return parts[0], parts[i + 1]
        return (parts[i - 1], parts[0]) if i >= 2 else (parts[0], "")
    return (parts[0], parts[1]) if len(parts) >= 2 else ("", "")


KG_PLAIN = str.maketrans("ӨөҮүҢң", "ОоУуНн")


def plain_kg(text: str) -> str:
    """ө/ү/ң → о/у/н: в АБС «Суйунали», в запросе «Суйүнали»; в старой АБС кыргызских букв нет вовсе."""
    return text.translate(KG_PLAIN)


def has_particle(name: str) -> bool:
    return any(w.lower() in PARTICLES for w in name_parts(name))


def org_core(name: str) -> str:
    """Суть названия фирмы для поиска: без ОсОО/ООО/кавычек; короче 4 букв — не ищем."""
    core = re.sub(r"\(.*?\)", " ", name)
    core = re.sub(r"(?i)\b(ОсОО|ОАО|ЗАО|ООО|ТОО|ОО|ИП|LLC|LTD|LLP|филиал)\b", " ", core)
    core = " ".join(re.sub(r"[«»\"'“”]", " ", core).split())
    return core if len(core) >= 4 else ""


def old_abs_search(people: list[dict[str, Any]], login: str, password: str) -> tuple[list[list[dict[str, Any]]], list[str]]:
    """Ищет лиц в старой АБС (только чтение, через gsfr_old_abs.ps1): найденное по каждому лицу и какие базы не ответили."""
    query = []
    for p in people:
        sur, given = map(plain_kg, fio_key(p.get("name", ""))) if p.get("kind") != "юр" else ("", "")
        # обычное ФИО — «Фамилия Имя%»; с уулу/кызы — «Жунус %Алтынбек%» (частица где угодно или её нет)
        fio = "" if not (sur and given) else f"{sur} %{given}%" if has_particle(p.get("name", "")) else f"{sur} {given}%"
        org = "%" + org_core(p.get("name", "")) + "%" if p.get("kind") == "юр" and org_core(p.get("name", "")) else ""
        query.append({"inn": re.sub(r"\D", "", p.get("inn", "")) if len(re.sub(r"\D", "", p.get("inn", ""))) >= 12 else "",
                      "fio": fio, "org": org})
    with tempfile.TemporaryDirectory(prefix="gsfr-") as tmp:
        src, dst = Path(tmp) / "in.json", Path(tmp) / "out.json"
        src.write_text(json.dumps({"people": query}, ensure_ascii=False), encoding="utf-8")
        env = dict(os.environ, OD_LOGIN=login, OD_PASSWORD=password)
        run = subprocess.run(["powershell.exe", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(OLD_ABS_PS1),
                              "-In", str(src), "-Out", str(dst)], env=env, capture_output=True, timeout=600,
                             creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
        if not dst.exists():
            err = (run.stderr or b"").decode("cp866", errors="replace").strip()
            raise RuntimeError("Старая АБС не ответила: " + (err.splitlines()[0] if err else f"код {run.returncode}"))
        result = json.loads(dst.read_text(encoding="utf-8-sig"))
    if result.get("error"):
        raise RuntimeError(result["error"])
    return [p.get("hits") or [] for p in result.get("people") or []], [str(w) for w in result.get("warnings") or []]


# --- ответ: служебная записка в СКК по образцу последнего ответа ------------------------------------------------

def answer_template(request_path: Path) -> Path | None:
    """Последний по времени «Ответ ГСФР*.docx» этого года (там нужные подписи)."""
    root = request_path.parent.parent
    answers = [p for p in root.rglob("*твет*ГСФР*.docx") if not p.name.startswith("~$")]
    return max(answers, key=lambda p: p.stat().st_mtime) if answers else None


def answer_path(request_path: Path, no: str) -> Path:
    return request_path.parent / f"Ответ ГСФР №{no}.docx"


def _para_text(p: str) -> str:
    return "".join(re.findall(r"<w:t[^>]*>([^<]*)</w:t>", p))


def _runs(ppr: str, rpr: str, text: str) -> str:
    return f'<w:p>{ppr}<w:r>{rpr}<w:t xml:space="preserve">{html.escape(text, quote=False)}</w:t></w:r></w:p>'


def make_answer(request_path: str | Path, no: str, req_date: str, lines: list[str]) -> Path:
    """Ворд ответа рядом с запросом: шапка и подписи — из последнего ответа, дата — сегодня, текст — lines
    (первый абзац «Настоящим…», дальше — по абзацу на лицо). Существующий файл не перезаписываем."""
    request_path = Path(request_path)
    if not no:
        raise ValueError("Не знаю номер запроса")
    out = answer_path(request_path, no)
    if out.exists():
        raise FileExistsError(f"Ответ уже есть: {out.name} — откройте его в папке запроса")
    tpl = answer_template(request_path)
    if tpl is None:
        raise FileNotFoundError("Нет ни одного прошлого «Ответ ГСФР…docx» — не с чего взять шапку и подписи")
    z = zipfile.ZipFile(tpl)
    xml = z.read("word/document.xml").decode("utf8")
    paras = list(re.finditer(r"<w:p[ >].*?</w:p>", xml, re.S))
    main = next((m for m in paras if _para_text(m.group(0)).strip().startswith("Настоящим")), None)
    dated = next((m for m in paras if _para_text(m.group(0)).strip().startswith("Дата")), None)
    if main is None:
        raise ValueError(f"В образце {tpl.name} нет абзаца «Настоящим…»")
    p = main.group(0)
    ppr_m = re.search(r"<w:pPr>.*?</w:pPr>", p, re.S)
    ppr = ppr_m.group(0) if ppr_m else ""
    rpr_m = re.search(r"<w:r[ >](?:(?!</w:r>).)*?(<w:rPr>.*?</w:rPr>)", p, re.S)  # оформление первого куска текста
    rpr = rpr_m.group(1) if rpr_m else ""
    new_main = "".join(_runs(ppr, rpr, t) for t in lines if t.strip())
    pieces, pos = [], 0
    for m, repl in sorted(((main, new_main),) + (((dated, None),) if dated else ()), key=lambda x: x[0].start()):
        pieces.append(xml[pos:m.start()])
        if repl is None:  # «Дата:   23.10.2026г.» — меняем только саму дату (она бывает разбита на куски), отступы остаются
            repl, done = m.group(0), False
            for t in re.findall(r"<w:t[^>]*>[^<]*</w:t>", repl):
                content = _para_text(t)
                if not done and re.search(r"\d", content):
                    head = content[:re.search(r"\d", content).start()]
                    repl = repl.replace(t, '<w:t xml:space="preserve">' + head + date.today().strftime("%d.%m.%Y") + "г.</w:t>", 1)
                    done = True
                elif done and re.fullmatch(r"[\d.\sг]*", content):
                    repl = repl.replace(t, "<w:t></w:t>", 1)
        pieces.append(repl)
        pos = m.end()
    pieces.append(xml[pos:])
    new_xml = "".join(pieces)
    tmp = out.with_name("~tmp-" + out.name)
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as dst:
        for item in z.infolist():
            dst.writestr(item, new_xml.encode("utf8") if item.filename == "word/document.xml" else z.read(item.filename))
    z.close()
    if out.exists():
        tmp.unlink()
        raise FileExistsError(f"Ответ уже есть: {out.name}")
    os.replace(tmp, out)
    return out


def answer_lines(no: str, req_date: str, found: list[str]) -> list[str]:
    head = f"Настоящим на запрос ГСФР №{no} от {req_date}г., сообщаем, что относительно лиц, указанных в данном запросе "
    if not found:
        return [head + "никаких сведений не имеется."]
    return [head + "сведения имеются:"] + found
