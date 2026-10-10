"""Портал Нацбанка FINA Submission Portal (https://172.16.224.14:8443/sp) — как его страница «Загруженные файлы».

Снято с кода портала (app/static/js/main.*.js): вход — форма POST /sp/public/login (username, password),
дальше JSON API /sp/api/v1/: uploadFile/load (список загрузок, страницы с 1), uploadFile/statuses (названия
статусов), uploadFile/importStatus/{id}/{type} (ошибки импорта), загрузка — POST uploadFile телом файла
с заголовком X-File-Name. Логин и пароль — из .env (NBKR_PORTAL_LOGIN / NBKR_PORTAL_PASSWORD), одна попытка входа.
"""
from __future__ import annotations

import http.cookiejar
import json
import os
import ssl
import urllib.error
import urllib.parse
import urllib.request
from typing import Any

PORTAL = "https://172.16.224.14:8443"
API = PORTAL + "/sp/api/v1/"


# Коды статусов загрузки (как на странице портала, русские подписи оттуда же)
STATUS_NAMES = {
    "-1": "Не загружен", "0": "Загружен", "1": "Конвертирован", "2": "Отказано", "9": "Неверное имя файла", "10": "Неверный тип файла",
    "11": "Неверный Финансовый Институт", "12": "Неверное содержимое файла", "13": "Неверная подпись",
    "14": "Неверная структура", "15": "Ошибка загрузки", "16": "Ошибка матрицы", "17": "Неверная версия",
    "18": "Импортирован", "19": "Выходные отчеты уже предоставлены", "20": "Отклонен: уже предоставлен",
    "21": "Ошибка", "22": "Неверная версия OST", "23": "Удален", "24": "В обработке",
}
IMPORTED = "18"
IN_PROGRESS = {"0", "1", "24"}  # портал ещё обрабатывает


def status_name(code: Any) -> str:
    return STATUS_NAMES.get(str(code), f"статус {code}")


class PortalError(RuntimeError):
    pass


class Portal:
    def __init__(self) -> None:
        ctx = ssl._create_unverified_context()  # noqa: S323 — у портала внутренний сертификат НБКР
        self.jar = http.cookiejar.CookieJar()
        self.opener = urllib.request.build_opener(urllib.request.HTTPSHandler(context=ctx),
                                                  urllib.request.HTTPCookieProcessor(self.jar))

    def _open(self, url: str, data: bytes | None = None, headers: dict[str, str] | None = None,
              method: str | None = None, timeout: int = 60) -> tuple[str, bytes]:
        head = {"User-Agent": "Mozilla/5.0", "Accept-Language": "ru_RU", "Accept": "application/json, text/plain, */*"}
        xsrf = next((c.value for c in self.jar if c.name == "XSRF-TOKEN"), "")
        if xsrf:  # как axios страницы: токен из cookie — в заголовок
            head["X-XSRF-TOKEN"] = xsrf
        head.update(headers or {})
        req = urllib.request.Request(url, data=data, headers=head, method=method)
        try:
            with self.opener.open(req, timeout=timeout) as r:
                return r.geturl(), r.read()
        except urllib.error.HTTPError as exc:
            raise PortalError(f"Портал ответил {exc.code} на {url.replace(PORTAL, '')}") from exc

    def login(self) -> None:
        login, password = os.environ.get("NBKR_PORTAL_LOGIN", ""), os.environ.get("NBKR_PORTAL_PASSWORD", "")
        if not (login and password):
            raise PortalError("В .env нет NBKR_PORTAL_LOGIN / NBKR_PORTAL_PASSWORD")
        self._open(PORTAL + "/sp/public/login")
        final, _ = self._open(PORTAL + "/sp/public/login",
                              urllib.parse.urlencode({"username": login, "password": password}).encode(),
                              {"Content-Type": "application/x-www-form-urlencoded"})
        if "/public/login" in final:
            raise PortalError("Портал не принял логин/пароль из .env — проверьте их (повторно не пробую)")

    def _json(self, path: str, body: Any = None, method: str | None = None) -> Any:
        data = None if body is None else json.dumps(body).encode()
        final, raw = self._open(API + path, data, {"Content-Type": "application/json"} if data else None, method)
        if "/public/login" in final:
            raise PortalError("Сессия портала закончилась — нажмите ещё раз")
        return json.loads(raw.decode("utf-8")) if raw.strip() else None

    def statuses(self) -> Any:
        return self._json("uploadFile/statuses")

    def uploads(self, page_size: int = 20, page: int = 1) -> Any:
        # как страница при открытии: page, pageSize, sortDir (без sortField и пустого filter — на них портал отвечает 400)
        return self._json("uploadFile/load", {"page": page, "pageSize": page_size, "sortDir": "desc"})

    def history(self, pages: int = 3, page_size: int = 100) -> list[dict[str, Any]]:
        """Загрузки за ~месяц (новые сверху): несколько страниц по 100."""
        rows: list[dict[str, Any]] = []
        for page in range(1, pages + 1):
            got = (self.uploads(page_size, page) or {}).get("list", [])
            rows += got
            if len(got) < page_size:
                break
        return rows

    def import_status(self, file_id: Any, kind: Any) -> Any:
        return self._json(f"uploadFile/importStatus/{file_id}/{kind}")

    def download(self, file_id: Any) -> bytes:
        """Загруженный файл как на портале по нажатию на название (uploadFile/download/<id>) — только чтение."""
        final, data = self._open(f"{API}uploadFile/download/{int(file_id)}?locale=ru_RU", timeout=120)
        if "/public/login" in final or not data.startswith(b"PK"):
            raise PortalError("Портал не отдал файл")
        return data

    def upload(self, name: str, data: bytes) -> bytes:
        """Как кнопка «Загрузить файл»: тело — сам файл, имя — в X-File-Name. Одна попытка, без повторов."""
        final, raw = self._open(API + "uploadFile", data, {"Content-Type": "application/octet-stream", "X-File-Name": name},
                                timeout=300)
        if "/public/login" in final:
            raise PortalError("Сессия портала закончилась — файл не отправлен")
        return raw


def error_text(details: Any) -> str:
    """Текст ошибок импорта из ответа importStatus (формат точно не известен — собираем все сообщения)."""
    found: list[str] = []

    def walk(x: Any) -> None:
        if isinstance(x, dict):
            for k, v in x.items():
                if isinstance(v, str) and v.strip() and k.lower() in ("message", "description", "error", "text", "name", "value"):
                    found.append(v.strip())
                else:
                    walk(v)
        elif isinstance(x, list):
            for v in x:
                walk(v)
    walk(details)
    return "; ".join(dict.fromkeys(found))[:1500]
