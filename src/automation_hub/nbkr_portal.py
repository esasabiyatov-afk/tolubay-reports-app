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

    def uploads(self, page_size: int = 20, file_name: str = "") -> Any:
        # как страница при открытии: page, pageSize, sortDir (без sortField и пустого filter — на них портал отвечает 400)
        body: dict[str, Any] = {"page": 1, "pageSize": page_size, "sortDir": "desc"}
        if file_name:
            body["filter"] = {"fileName": file_name}
        return self._json("uploadFile/load", body)

    def import_status(self, file_id: Any, kind: Any) -> Any:
        return self._json(f"uploadFile/importStatus/{file_id}/{kind}")
