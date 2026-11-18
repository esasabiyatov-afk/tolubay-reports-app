from __future__ import annotations

import base64
import gzip
import html
import json
import queue
import re
import ssl
import threading
import time
import zlib
from concurrent.futures import ThreadPoolExecutor
from dataclasses import dataclass
from datetime import date, datetime, timedelta, timezone
from email.message import Message
from http.cookiejar import CookieJar
from html.parser import HTMLParser
from pathlib import Path
from typing import Any, Callable, Mapping
from urllib.error import HTTPError
from urllib.parse import parse_qs, urlencode, urljoin, urlparse
from urllib.request import HTTPCookieProcessor, HTTPSHandler, Request, build_opener

from . import progress
from .readonly import ActionApproval, ReadOnlyPolicy

import socket as _socket

# DNS банка (192.168.0.55) бывает недоступен — тогда ob.tolubay.kg не находится, хотя АБС работает.
# Запоминаем последний удачный адрес, а без него берём известный 192.168.0.25 (18.11.2026).
_ABS_FALLBACK_IP = {"ob.tolubay.kg": "192.168.0.25"}
_dns_cache: dict = {}
_orig_getaddrinfo = _socket.getaddrinfo


def _getaddrinfo_with_fallback(host, port, *args, **kwargs):
    key = (host, port) + tuple(args)
    try:
        result = _orig_getaddrinfo(host, port, *args, **kwargs)
        if isinstance(host, str) and host.lower() in _ABS_FALLBACK_IP:
            _dns_cache[key] = result
        return result
    except _socket.gaierror:
        name = host.lower() if isinstance(host, str) else host
        if name not in _ABS_FALLBACK_IP:
            raise
        if key in _dns_cache:
            return _dns_cache[key]
        return _orig_getaddrinfo(_ABS_FALLBACK_IP[name], port, *args, **kwargs)


if getattr(_socket.getaddrinfo, "__name__", "") != "_getaddrinfo_with_fallback":
    _socket.getaddrinfo = _getaddrinfo_with_fallback


ROOT = "/OnlineBank.Management.MVC"
SIGN_IN = f"{ROOT}/Account/SignIn"
TEMPLATE_REPORT = f"{ROOT}/Management/ExcelTemplatesReport"
TEMPLATE_JOB = f"{ROOT}/Management/ExcelTemplatesReportJob"
CHECK_SERVICE = f"{TEMPLATE_JOB}/CheckService"
RUN_JOB = f"{TEMPLATE_JOB}/Run"
JOB_INDEX = f"{ROOT}/Job"
JOB_LOAD = f"{ROOT}/Job/Load"
JOB_DOWNLOAD = f"{ROOT}/Job/Download"
CUSTOMER_SEARCH_RESULT = f"{ROOT}/Customers/SearchResult"
CUSTOMER_DETAILS = f"{ROOT}/Customers/Details"
CUSTOMER_VIEW = f"{ROOT}/Customers/Edit"
CUSTOMER_ACCOUNTS = f"{ROOT}/Deposits/Customer/GetDepositsByCustomerId"
ADDITIONAL_REPORT = f"{ROOT}/Management/AdditionalReport"
ADDITIONAL_REPORT_LOAD = f"{ADDITIONAL_REPORT}/Load"
CLEARING_GROSS_JOURNAL = f"{ROOT}/ClearingGross/ClearingGross/Journal"
CLEARING_GROSS_LOAD = f"{ROOT}/ClearingGross/ClearingGross/LoadData"
CLEARING_GROSS_PRINT = f"{ROOT}/ClearingGross/ClearingGross/PaymentApplication"  # печатная форма платёжки (только печать)
MAIN_STATEMENT_FORM = f"{ROOT}/Deposits/MainAccountStatementCommand/Index"  # окно «Справка по счету» (POST открывает форму)
ADDITIONAL_REPORT_JOB = f"{ROOT}/Management/AdditionalReportJob"
ADDITIONAL_CHECK_SERVICE = f"{ADDITIONAL_REPORT_JOB}/CheckService"
ADDITIONAL_RUN_JOB = f"{ADDITIONAL_REPORT_JOB}/Run"
MEMORIAL_ORDER_REPORT = f"{ROOT}/MemorialOrderReport"
BRANCH_USERS_SELECT_OPTIONS = f"{ROOT}/Common/CommonParams/GetBranchUsersParamSelectOptions"
GENERAL_BOOK_TRANSACTIONS = f"{ROOT}/GeneralBook/Transactions"
GENERAL_BOOK_TRANSACTIONS_LIST = f"{GENERAL_BOOK_TRANSACTIONS}/List"
GENERAL_BOOK_PRINT = f"{GENERAL_BOOK_TRANSACTIONS}/PrintDocument"  # кнопка «Документ» опердневника (только печать)
GENERAL_BOOK_CREATE = f"{GENERAL_BOOK_TRANSACTIONS}/Create"  # форма «Новая проводка»: только открыть (GET), не отправлять
GENERAL_BOOK_ACCOUNT_INFO = f"{GENERAL_BOOK_TRANSACTIONS}/GetAccountInfo"  # справка формы по счёту (название, группа, остаток)
MEMORIAL_ORDER_PAGE_HEADERS = {
    # ABS returns the populated report form to its ordinary browser navigation.
    # Supplying these non-sensitive representation headers keeps the HTTP adapter
    # on that same response path; no data is sent and the form is never submitted.
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    "User-Agent": "Tolubay-ABS-Reports-Reader/1.0",
}

CUSTOMER_SEARCH_FIELDS = frozenset(
    {
        "SearchCustomerID",
        "SearchSurname",
        "SearchCustomerName",
        "SearchOtchestvo",
        "SearchAgreementNo",
        "SearchAccountNo",
        "SearchCompanyName",
        "SearchIdentificationNo",
        "SearchGroupName",
        "SearchStreetName",
        "SearchHouseNo",
        "SearchFlatNo",
        "SearchPhoneNumber",
    }
)

REPORT_EXECUTE_PATHS = frozenset(
    {
        f"{ROOT}/CashIncomeJournalReport/Execute",
        f"{ROOT}/CashWithdrawalJournalReport/Execute",
        f"{ROOT}/MemorialOrderReport/Execute",
        f"{ROOT}/BalanceGroupsTurnoversReport/Execute",
        f"{ROOT}/TransactionsJournalReport/Execute",
        f"{ROOT}/AccountsStatementReport/Execute",
        f"{ROOT}/TransactionsByBalanceGroupsReport/Execute",
        f"{ROOT}/BalanceGroupsStatementReport/Execute",
        f"{ROOT}/BalanceSheetStatementReport/Execute",
        f"{ROOT}/TurnoverBalanceSheetByAccountsReport/Execute",
        f"{ROOT}/TurnoverBalanceSheetByGroupsReport/Execute",
        f"{ROOT}/Loans/OverduesDepartmentsReport/Execute",
        f"{ROOT}/Deposits/MainAccountStatementCommand/Execute",
        f"{ROOT}/Deposits/DetailedStatementCommand/Execute",
        f"{ROOT}/Deposits/PercentAccountStatementCommand/Execute",
        # РБО для Нацбанка (вкладка «Нацбанк»): разделы 1, 2, 4.9, 15 — только формирование отчёта
        f"{ROOT}/GeneralBook/Chapter1Report/Execute",
        f"{ROOT}/GeneralBook/Chapter2Report/Execute",
        f"{ROOT}/GeneralBook/RBO_4_9_Report/Execute",
        f"{ROOT}/GeneralBook/RBO_15_Report/Execute",
        # формы 1, 2 для Нацбанка: «Пробный баланс» (только формирование отчёта)
        f"{ROOT}/GeneralBook/TrialBalanceReport/Execute",
        # «Документы дня»: ордер по переоценке позиционных счетов, общий отчёт по SWIFT-переводам (только отчёты)
        f"{ROOT}/GeneralBook/RevaluationPositionAccountsReport/Execute",
        f"{ROOT}/Swift/CommonSwiftTransfersReport/Execute",
    }
)
# «Документы дня»: окна отчётов (POST отдаёт форму окна, как меню АБС) и задание «Общий отчёт по клиринг-гросс переводам»
DAY_DOCS_FORMS = frozenset({f"{ROOT}/GeneralBook/RevaluationPositionAccountsReport", f"{ROOT}/Swift/CommonSwiftTransfersReport"})
CLEARING_GROSS_REPORT = f"{ROOT}/ClearingGross/CommonClearingGrossReport"
CLEARING_GROSS_REPORT_PATHS = frozenset({f"{CLEARING_GROSS_REPORT}/CheckService", f"{CLEARING_GROSS_REPORT}/Run"})

# «Отчёт К3» (К 3.2 для формы 2): окно отчёта и запуск задания — только формирование отчёта
K3_REPORT = f"{ROOT}/GeneralBook/K3Report"
K3_REPORT_PATHS = frozenset({K3_REPORT, f"{K3_REPORT}/CheckService", f"{K3_REPORT}/Run"})
DEPOSITS_FULL_REPORT = f"{ROOT}/Deposits/DepositsFullReport"  # «Общий отчет по депозитам» (XML-отчёт с выбором столбцов)
DEPOSITS_FULL_GENERATE = f"{DEPOSITS_FULL_REPORT}/Generate"  # запуск формирования — только отчёт, ничего не меняет
ACCOUNT_STATEMENT = f"{ROOT}/GeneralBook/Account/StatementReport"  # «Массив лицевых счетов» → «Выписка по счету» (GET, ответ — ссылка на XLS)
GENERAL_BOOK_VIEW = f"{GENERAL_BOOK_TRANSACTIONS}/View"  # кнопка «Просмотр» опердневника (GET, только показ)
ACCOUNT_ARRAY = f"{ROOT}/GeneralBook/Account/GetAccounts"  # «Массив лицевых счетов» → «Сформировать» (GET, только список)

# The client-lookup launcher needs only these POST endpoints.  Although the
# legacy ABS uses POST for AJAX reads, no report/job endpoint is needed for a
# customer lookup and is therefore deliberately excluded from this profile.
# Окна отчётов РБО: АБС отдаёт форму окна на POST (как jQuery .load у меню) — это только показ формы
RBO_REPORT_FORMS = frozenset(
    {
        f"{ROOT}/GeneralBook/Chapter1Report",
        f"{ROOT}/GeneralBook/Chapter2Report",
        f"{ROOT}/GeneralBook/RBO_4_9_Report",
        f"{ROOT}/GeneralBook/RBO_15_Report",
    }
)

LOOKUP_ALLOWED_POST_PATHS = frozenset(
    {
        SIGN_IN,
        CUSTOMER_SEARCH_RESULT,
        CUSTOMER_ACCOUNTS,
    }
)


class TolubayError(RuntimeError):
    pass


class AuthenticationError(TolubayError):
    pass


class ProtocolError(TolubayError):
    pass


class JobTimeoutError(TolubayError):
    pass


class JobFailedError(TolubayError):
    pass


class _LoginFormParser(HTMLParser):
    def __init__(self) -> None:
        super().__init__()
        self.token: str | None = None

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        if tag.lower() != "input":
            return
        values = dict(attrs)
        if values.get("name") == "__RequestVerificationToken":
            self.token = values.get("value")


class _HtmlTablesParser(HTMLParser):
    """Small dependency-free table parser used for customer search results."""

    def __init__(self) -> None:
        super().__init__()
        self.tables: list[dict[str, Any]] = []
        self._table: dict[str, Any] | None = None
        self._section = ""
        self._row: list[str] | None = None
        self._row_links: list[str] = []
        self._cell: list[str] | None = None

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        values = dict(attrs)
        tag = tag.lower()
        if tag == "table" and self._table is None:
            self._table = {"id": values.get("id") or "", "headers": [], "rows": []}
        elif self._table is not None and tag in {"thead", "tbody"}:
            self._section = tag
        elif self._table is not None and tag == "tr":
            self._row = []
            self._row_links = []
        elif self._row is not None and tag in {"th", "td"}:
            self._cell = []
        elif self._row is not None and tag == "a" and values.get("href"):
            self._row_links.append(str(values["href"]))

    def handle_data(self, data: str) -> None:
        if self._cell is not None:
            self._cell.append(data)

    def handle_endtag(self, tag: str) -> None:
        tag = tag.lower()
        if self._table is None:
            return
        if tag in {"th", "td"} and self._cell is not None and self._row is not None:
            self._row.append(" ".join("".join(self._cell).split()))
            self._cell = None
        elif tag == "tr" and self._row is not None:
            if self._section == "thead":
                self._table["headers"] = self._row
            elif self._section == "tbody" and any(self._row):
                self._table["rows"].append((self._row, tuple(self._row_links)))
            self._row = None
            self._row_links = []
        elif tag in {"thead", "tbody"}:
            self._section = ""
        elif tag == "table":
            self.tables.append(self._table)
            self._table = None


class _FormValuesParser(HTMLParser):
    """Extracts current form values without ever submitting the form."""

    def __init__(self) -> None:
        super().__init__()
        self.fields: dict[str, Any] = {}
        self.action = ""
        self._in_target_form = False
        self._select: dict[str, Any] | None = None
        self._option: dict[str, Any] | None = None
        self._textarea_name: str | None = None
        self._textarea: list[str] = []

    def _add(self, name: str, value: Any) -> None:
        if not name or name == "__RequestVerificationToken":
            return
        if name not in self.fields:
            self.fields[name] = value
        elif not isinstance(self.fields[name], list):
            self.fields[name] = [self.fields[name], value]
        else:
            self.fields[name].append(value)

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        values = dict(attrs)
        tag = tag.lower()
        if tag == "form" and not self._in_target_form:
            action = values.get("action") or ""
            if "/Customers/Edit" in action:
                self._in_target_form = True
                self.action = action
            return
        if not self._in_target_form:
            return
        if tag == "input":
            name = values.get("name") or ""
            input_type = (values.get("type") or "text").lower()
            if input_type in {"submit", "button", "file", "password", "image", "reset"}:
                return
            if input_type in {"checkbox", "radio"} and "checked" not in values:
                return
            self._add(name, values.get("value", "on" if input_type in {"checkbox", "radio"} else ""))
        elif tag == "select":
            self._select = {"name": values.get("name") or "", "options": []}
        elif tag == "option" and self._select is not None:
            self._option = {
                "value": values.get("value", ""),
                "selected": "selected" in values,
                "text": [],
            }
        elif tag == "textarea":
            self._textarea_name = values.get("name") or ""
            self._textarea = []

    def handle_data(self, data: str) -> None:
        if self._option is not None:
            self._option["text"].append(data)
        if self._textarea_name is not None:
            self._textarea.append(data)

    def handle_endtag(self, tag: str) -> None:
        tag = tag.lower()
        if tag == "option" and self._option is not None and self._select is not None:
            self._option["text"] = " ".join("".join(self._option["text"]).split())
            self._select["options"].append(self._option)
            self._option = None
        elif tag == "select" and self._select is not None:
            options = self._select["options"]
            chosen = [option for option in options if option["selected"]]
            if not chosen and options:
                chosen = [options[0]]
            values = [{"value": option["value"], "text": option["text"]} for option in chosen]
            if values:
                self._add(self._select["name"], values[0] if len(values) == 1 else values)
            self._select = None
        elif tag == "textarea" and self._textarea_name is not None:
            self._add(self._textarea_name, "".join(self._textarea))
            self._textarea_name = None
            self._textarea = []
        elif tag == "form" and self._in_target_form:
            self._in_target_form = False


class _NamedSelectOptionsParser(HTMLParser):
    """Read options from one ABS select element without submitting a form."""

    def __init__(self, select_name: str, *, accept_options_without_select: bool = False) -> None:
        super().__init__()
        self.select_name = select_name
        self.accept_options_without_select = accept_options_without_select
        self.options: list[tuple[str, str]] = []
        self._in_target_select = False
        self._option_value: str | None = None
        self._option_text: list[str] = []

    def _finish_option(self) -> None:
        if self._option_value is None:
            return
        label = " ".join("".join(self._option_text).split())
        if self._option_value and label:
            self.options.append((self._option_value, label))
        self._option_value = None
        self._option_text = []

    def finish(self) -> None:
        """Finish a trailing option in a partial HTML response."""
        self._finish_option()

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        values = dict(attrs)
        tag = tag.lower()
        if tag == "select":
            self._in_target_select = values.get("name") == self.select_name
        elif tag == "option" and (
            self._in_target_select or self.accept_options_without_select
        ):
            # HTML allows an option end tag to be omitted.  Finish the preceding
            # item before beginning the next one so both MVC renderings work.
            self._finish_option()
            self._option_value = values.get("value") or ""
            self._option_text = []

    def handle_data(self, data: str) -> None:
        if self._option_value is not None:
            self._option_text.append(data)

    def handle_endtag(self, tag: str) -> None:
        tag = tag.lower()
        if tag == "option":
            self._finish_option()
        elif tag == "select":
            self._finish_option()
            self._in_target_select = False


class _LinksParser(HTMLParser):
    def __init__(self) -> None:
        super().__init__()
        self.links: list[str] = []

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        if tag.lower() != "a":
            return
        href = dict(attrs).get("href")
        if href:
            self.links.append(href)


@dataclass(frozen=True)
class TolubayConfig:
    base_url: str = "https://ob.tolubay.kg"
    ca_file: str | Path | None = None
    verify_tls: bool = True
    timeout_seconds: float = 30.0
    poll_interval_seconds: float = 1.0
    lookup_only: bool = False


@dataclass(frozen=True)
class TemplateReportResult:
    job_id: int | str
    result_id: int | str
    file_name: str
    path: Path
    completed_with_messages: bool


@dataclass(frozen=True)
class CustomerSummary:
    customer_id: str
    name: str
    identity: str
    birth_date: str
    address: str
    phones: str
    details_url: str | None = None
    questionnaire_url: str | None = None


@dataclass(frozen=True)
class CustomerQuestionnaire:
    customer_id: str
    customer_type: str
    fields: Mapping[str, Any]
    source_url: str


@dataclass(frozen=True)
class AccountRecord:
    customer_id: str
    account_no: str
    currency_id: int | str | None
    status_id: int | str | None
    is_closed: bool
    data: Mapping[str, Any]


@dataclass(frozen=True)
class ReportDownloadResult:
    file_name: str
    path: Path
    content_type: str
    source_url: str


@dataclass(frozen=True)
class AdditionalReportItem:
    report_name: str
    report_type: str
    report_group: str
    data: Mapping[str, Any]


@dataclass(frozen=True)
class MemorialOrderUser:
    user_id: str
    name: str


class TolubayClient:
    """HTTP-only, fail-closed adapter for Tolubay read/report operations."""

    def __init__(
        self,
        config: TolubayConfig | None = None,
        *,
        sleeper: Callable[[float], None] = time.sleep,
    ) -> None:
        self.config = config or TolubayConfig()
        parsed = urlparse(self.config.base_url)
        if parsed.scheme not in {"http", "https"} or not parsed.netloc:
            raise ValueError("base_url must be an absolute HTTP(S) URL")

        self.cookies = CookieJar()
        handlers: list[Any] = [HTTPCookieProcessor(self.cookies)]
        if parsed.scheme == "https":
            if self.config.verify_tls:
                context = ssl.create_default_context(
                    cafile=str(self.config.ca_file) if self.config.ca_file else None
                )
            else:
                context = ssl._create_unverified_context()  # noqa: SLF001 - explicit opt-in only
            handlers.append(HTTPSHandler(context=context))
        self._opener = build_opener(*handlers)
        self._sleep = sleeper
        self._authenticated = False
        self._credentials: tuple[str, str] | None = None  # только в памяти — для дополнительных сессий (parallel)
        self._spares: list[TolubayClient] = []
        self._spares_lock = threading.Lock()
        allowed_post_paths = (
            LOOKUP_ALLOWED_POST_PATHS
            if self.config.lookup_only
            else frozenset(
                {
                    SIGN_IN,
                    TEMPLATE_JOB,
                    CHECK_SERVICE,
                    RUN_JOB,
                    JOB_LOAD,
                    CUSTOMER_ACCOUNTS,
                    CUSTOMER_SEARCH_RESULT,
                    ADDITIONAL_REPORT_LOAD,
                    CLEARING_GROSS_LOAD,
                    CLEARING_GROSS_PRINT,
                    MAIN_STATEMENT_FORM,
                    ADDITIONAL_REPORT_JOB,
                    ADDITIONAL_CHECK_SERVICE,
                    ADDITIONAL_RUN_JOB,
                    GENERAL_BOOK_TRANSACTIONS_LIST,
                    GENERAL_BOOK_PRINT,
                    GENERAL_BOOK_ACCOUNT_INFO,
                    *REPORT_EXECUTE_PATHS,
                    *RBO_REPORT_FORMS,
                    *K3_REPORT_PATHS,
                    DEPOSITS_FULL_GENERATE,
                    *DAY_DOCS_FORMS,
                    *CLEARING_GROSS_REPORT_PATHS,
                }
            )
        )
        self._policy = ReadOnlyPolicy(
            self.config.base_url,
            allowed_post_paths=allowed_post_paths,
            view_only_get_routes=(
                (CUSTOMER_VIEW, (("isShow", "true"),)),
                (ADDITIONAL_REPORT, ()),
            ),
            form_get_paths=frozenset() if self.config.lookup_only else frozenset({GENERAL_BOOK_CREATE}),
        )

    def _request(
        self,
        method: str,
        path: str,
        *,
        data: bytes | None = None,
        headers: dict[str, str] | None = None,
        field_names: tuple[str, ...] = (),
        approval: ActionApproval | None = None,
        timeout: float | None = None,
        once: bool = False,
    ) -> tuple[bytes, Message, str]:
        url = self._policy.validate(method, path, field_names=field_names, approval=approval)
        # Ответ АБС иногда обрывается — повторяем чтение и формирование отчётов (вход тоже можно повторить).
        # Запрос по разовому разрешению (запись) не повторяем никогда: повтор мог бы провести проводку дважды.
        # once — без повторов (тяжёлый отчёт: повтор только нагружает АБС, Формы НБ 03.11.2026)
        attempts = 1 if approval is not None or once else 3
        for attempt in range(1, attempts + 1):
            request = Request(url, data=data, headers=headers or {}, method=method.upper())
            try:
                with self._opener.open(request, timeout=timeout or self.config.timeout_seconds) as response:
                    body = response.read()
                    final_url = response.geturl()
                    response_headers = response.headers
                    content_encoding = response_headers.get("Content-Encoding", "").casefold()
                    if content_encoding == "gzip":
                        body = gzip.decompress(body)
                    elif content_encoding == "deflate":
                        body = zlib.decompress(body)
                progress.step()  # шаг для полосы Толика
                break
            except HTTPError as exc:
                payload = exc.read(1024).decode("utf-8", errors="replace")
                if exc.code == 401 and approval is None and path != SIGN_IN:
                    # поиск клиента и др. AJAX при истёкшей сессии отвечают 401, а не переходом на вход —
                    # это тоже «вход истёк»: with_relogin/parallel войдут заново и повторят (только чтение)
                    self._authenticated = False
                    raise AuthenticationError("Tolubay session expired or authentication is required") from exc
                raise ProtocolError(f"HTTP {exc.code} for {url}: {payload[:300]}") from exc
            except (OSError, zlib.error) as exc:
                if attempt < attempts:
                    self._sleep(1.5 * attempt)
                    continue
                raise ProtocolError(f"Cannot decode response from {url}") from exc

        final_path = urlparse(final_url).path
        if path != SIGN_IN and final_path == SIGN_IN:
            self._authenticated = False
            raise AuthenticationError("Tolubay session expired or authentication is required")
        return body, response_headers, final_url

    def _get_text(self, path: str, *, headers: dict[str, str] | None = None) -> str:
        body, _, _ = self._request("GET", path, headers=headers)
        return body.decode("utf-8", errors="replace")

    def _post_form(
        self,
        path: str,
        fields: dict[str, Any],
        *,
        headers: Mapping[str, str] | None = None,
        timeout: float | None = None,
        once: bool = False,
    ) -> tuple[bytes, Message, str]:
        normalized = {
            key: "" if value is None else str(value).lower() if isinstance(value, bool) else str(value)
            for key, value in fields.items()
        }
        encoded = urlencode(normalized).encode("utf-8")
        request_headers = {
            "Content-Type": "application/x-www-form-urlencoded; charset=UTF-8"
        }
        if headers:
            request_headers.update(headers)
        return self._request(
            "POST",
            path,
            data=encoded,
            headers=request_headers,
            field_names=tuple(fields),
            timeout=timeout,
            once=once,
        )

    def _post_json(self, path: str, payload: dict[str, Any]) -> dict[str, Any]:
        encoded = json.dumps(payload, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
        body, _, _ = self._request(
            "POST",
            path,
            data=encoded,
            headers={"Content-Type": "application/json; charset=UTF-8"},
            field_names=tuple(payload),
        )
        try:
            decoded = json.loads(body.decode("utf-8"))
        except (UnicodeDecodeError, json.JSONDecodeError) as exc:
            raise ProtocolError(f"Expected JSON from {path}") from exc
        if not isinstance(decoded, dict):
            raise ProtocolError(f"Expected a JSON object from {path}")
        return decoded

    @staticmethod
    def _extract_js_json(html: str, variable: str) -> dict[str, Any]:
        marker = re.search(rf"\bvar\s+{re.escape(variable)}\s*=\s*", html)
        if marker is None:
            raise ProtocolError(f"JavaScript model {variable} was not found")
        try:
            value, _ = json.JSONDecoder().raw_decode(html[marker.end() :])
        except json.JSONDecodeError as exc:
            raise ProtocolError(f"JavaScript model {variable} is invalid") from exc
        if not isinstance(value, dict):
            raise ProtocolError(f"JavaScript model {variable} must be an object")
        return value

    @staticmethod
    def _status_ok(payload: dict[str, Any], operation: str) -> None:
        if str(payload.get("status", "")).lower() != "ok":
            message = str(payload.get("message") or f"{operation} failed")
            raise ProtocolError(message)

    def login(self, username: str, password: str) -> None:
        if not username or not password:
            raise ValueError("username and password are required")
        parser = _LoginFormParser()
        parser.feed(self._get_text(SIGN_IN))
        if not parser.token:
            raise AuthenticationError("Login CSRF token was not found")
        _, _, final_url = self._post_form(
            SIGN_IN,
            {
                "__RequestVerificationToken": parser.token,
                "UserName": username,
                "Password": password,
            },
        )
        if urlparse(final_url).path == SIGN_IN:
            raise AuthenticationError("Login was rejected")
        self._authenticated = True
        self._credentials = (username, password)

    SESSIONS = 4  # опердневник 15.10.2026 (70 страниц): одна сессия 12 с, четыре — 3 с

    def parallel(self, tasks: list[Callable[[TolubayClient], Any]], sessions: int = SESSIONS) -> list[Any]:
        """Независимые задачи ТОЛЬКО ЧТЕНИЯ — одновременно на нескольких сессиях АБС под той же учёткой.

        АБС выполняет запросы одной сессии строго по очереди, а разных — параллельно. Задаче передаётся клиент-сессия
        (первая — эта же); результаты — в порядке задач; ошибка любой задачи — ошибка всего вызова. Запасные сессии
        живут вместе с клиентом; истекла — входим заново и повторяем задачу (это только чтение)."""
        if len(tasks) <= 1 or sessions <= 1 or self._credentials is None:
            return [task(self) for task in tasks]
        free: queue.SimpleQueue[TolubayClient] = queue.SimpleQueue()
        for client in [self, *self._spare_sessions(min(sessions, len(tasks)) - 1)]:
            free.put(client)

        job = progress.current()

        def run(task: Callable[[TolubayClient], Any]) -> Any:
            progress.attach(job)
            client = free.get()
            try:
                try:
                    return task(client)
                except AuthenticationError:
                    if client is self or self._credentials is None:
                        raise
                    client.login(*self._credentials)
                    return task(client)
            finally:
                free.put(client)

        with ThreadPoolExecutor(min(sessions, len(tasks))) as pool:
            return list(pool.map(run, tasks))

    def _spare_sessions(self, count: int) -> list[TolubayClient]:
        with self._spares_lock:
            missing = count - len(self._spares)
            if missing > 0 and self._credentials is not None:
                credentials = self._credentials

                def spare(_: int) -> TolubayClient:
                    client = TolubayClient(self.config, sleeper=self._sleep)
                    client.login(*credentials)
                    return client

                with ThreadPoolExecutor(missing) as pool:
                    self._spares += list(pool.map(spare, range(missing)))
            return self._spares[:count]

    def _require_authenticated(self) -> None:
        if not self._authenticated:
            raise AuthenticationError("Call login() before accessing Tolubay data")

    @staticmethod
    def _customer_id(value: int | str) -> str:
        normalized = str(value).strip()
        if not normalized or not normalized.isdigit():
            raise ValueError("customer_id must contain digits only")
        return normalized

    def search_customers(
        self,
        criteria: Mapping[str, Any],
        *,
        page: int = 1,
        page_size: int = 50,
    ) -> list[CustomerSummary]:
        """Search customers through the same read-only AJAX endpoint as the UI."""
        self._require_authenticated()
        unknown = set(criteria) - CUSTOMER_SEARCH_FIELDS
        if unknown:
            raise ValueError(f"Unsupported customer search fields: {', '.join(sorted(unknown))}")
        normalized = {
            key: str(value).strip()
            for key, value in criteria.items()
            if value is not None and str(value).strip()
        }
        if not normalized:
            raise ValueError("At least one customer search criterion is required")
        if page < 1 or not 1 <= page_size <= 500:
            raise ValueError("page must be >= 1 and page_size must be between 1 and 500")
        fields = {name: "" for name in CUSTOMER_SEARCH_FIELDS}
        fields.update(normalized)
        fields.update({"ShowLinks": "True", "page": page, "pageSize": page_size})
        body, _, _ = self._post_form(
            CUSTOMER_SEARCH_RESULT,
            fields,
            headers={
                "Accept": "text/html, */*; q=0.01",
                "X-Requested-With": "XMLHttpRequest",
                "Referer": urljoin(self.config.base_url, ROOT + "/"),
            },
        )
        response_text = body.decode("utf-8", errors="replace")
        parser = _HtmlTablesParser()
        parser.feed(response_text)
        table = next(
            (
                item
                for item in parser.tables
                if "ID" in item["headers"]
                and any("ФИО" in header for header in item["headers"])
            ),
            None,
        )
        if table is None:
            if "Клиенты с заданными параметрами не найдены" in response_text:
                return []
            raise ProtocolError(
                "ABS вернула некорректную страницу поиска; "
                "нельзя определить, найден клиент или нет"
            )
        results: list[CustomerSummary] = []
        # колонка «ФИО/Наименование» — по заголовку (при ShowLinks слева есть колонка ссылок, позиции сдвигаются)
        name_index = next((i for i, header in enumerate(table["headers"]) if "ФИО" in header), 1)
        for cells, links in table["rows"]:
            padded = [*cells, "", "", "", "", "", ""]
            if len(cells) == len(table["headers"]) and name_index != 1:
                padded = [padded[0], *padded[name_index:]]  # выравниваем: дальше поля идут как при name_index == 1
            details_url = next((urljoin(self.config.base_url, link) for link in links if "/Customers/Details" in link), None)
            view_url = next((urljoin(self.config.base_url, link) for link in links if "/Customers/Edit" in link), None)
            customer_id = ""
            for candidate_url in (details_url, view_url):
                if not candidate_url:
                    continue
                query_values = parse_qs(urlparse(candidate_url).query)
                values = query_values.get("customerID") or query_values.get("customerId") or []
                if values and str(values[0]).isdigit():
                    customer_id = str(values[0])
                    break
            if not customer_id:
                match = re.search(r"\b\d+\b", padded[0])
                customer_id = match.group(0) if match else ""
            if not customer_id:
                raise ProtocolError("Customer search row does not contain customerID")
            results.append(
                CustomerSummary(
                    customer_id=customer_id,
                    name=padded[1],
                    identity=padded[2],
                    birth_date=padded[3],
                    address=padded[4],
                    phones=padded[5],
                    details_url=details_url,
                    questionnaire_url=view_url,
                )
            )
        return results

    def account_owner(self, account_no: str) -> tuple[str, str] | None:
        """Владелец счёта, как в поиске клиента по номеру счёта: (код клиента, ФИО/наименование). Запоминается."""
        cache = self.__dict__.setdefault("_owner_cache", {})
        if account_no not in cache:
            found = self.search_customers({"SearchAccountNo": account_no})
            cache[account_no] = (found[0].customer_id, " ".join(found[0].name.split())) if found else None
        return cache[account_no]

    def search_customers_batch(
        self,
        criteria_items: list[Mapping[str, Any]],
        *,
        page_size: int = 50,
    ) -> list[CustomerSummary]:
        """Run multiple searches and return a de-duplicated customer list."""
        combined: dict[str, CustomerSummary] = {}
        for criteria in criteria_items:
            for customer in self.search_customers(criteria, page_size=page_size):
                combined[customer.customer_id] = customer
        return list(combined.values())

    def get_customer_questionnaire(self, customer_id: int | str) -> CustomerQuestionnaire:
        """Read the full questionnaire through the legacy view-mode GET route."""
        self._require_authenticated()
        normalized_id = self._customer_id(customer_id)
        path = f"{CUSTOMER_VIEW}?{urlencode({'customerID': normalized_id, 'isShow': 'True'})}"
        body, _, final_url = self._request("GET", path)
        parser = _FormValuesParser()
        parser.feed(body.decode("utf-8", errors="replace"))
        if not parser.fields:
            raise ProtocolError("Customer questionnaire form was not found")
        final_path = urlparse(final_url).path
        customer_type = final_path.rsplit("/", 1)[-1].removeprefix("Edit").removesuffix("Customer")
        return CustomerQuestionnaire(
            customer_id=normalized_id,
            customer_type=customer_type or "Unknown",
            fields=parser.fields,
            source_url=final_url,
        )

    @staticmethod
    def _account_records(customer_id: str, model: Mapping[str, Any]) -> list[AccountRecord]:
        deposits = model.get("Deposits") or []
        if not isinstance(deposits, list):
            raise ProtocolError("Accounts response does not contain a Deposits list")
        records: list[AccountRecord] = []
        for raw in deposits:
            if not isinstance(raw, dict):
                continue
            close_date = raw.get("CloseDate")
            records.append(
                AccountRecord(
                    customer_id=customer_id,
                    account_no=str(raw.get("MainAccountNo") or raw.get("AccountNo") or ""),
                    currency_id=raw.get("CurrencyID"),
                    status_id=raw.get("DepositAccountStatusID"),
                    is_closed=close_date not in (None, "", False),
                    data=raw,
                )
            )
        return records

    def get_accounts(
        self,
        customer_id: int | str,
        *,
        include_closed: bool = False,
    ) -> list[AccountRecord]:
        """Read active accounts, optionally including closed accounts."""
        self._require_authenticated()
        normalized_id = self._customer_id(customer_id)
        if include_closed:
            payload = self._post_json(
                CUSTOMER_ACCOUNTS,
                {"customerId": int(normalized_id), "showAll": False},
            )
            if payload.get("error"):
                raise ProtocolError(str(payload["error"]))
            model = payload.get("data", payload)
            if not isinstance(model, dict):
                raise ProtocolError("Accounts endpoint returned invalid data")
        else:
            html = self._get_text(
                f"{CUSTOMER_DETAILS}?{urlencode({'customerID': normalized_id})}"
            )
            model = self._extract_js_json(html, "vmDepositsJs")
        return self._account_records(normalized_id, model)

    def list_additional_reports(self) -> list[AdditionalReportItem]:
        """Return the additional-report catalogue loaded by the management UI."""
        self._require_authenticated()
        html = self._get_text(ADDITIONAL_REPORT)
        model = self._extract_js_json(html, "vmUniReferenceJs")
        payload = self._unwrap_load_response(
            self._post_json(ADDITIONAL_REPORT_LOAD, self._job_load_payload(model))
        )
        items = payload.get("Items") or []
        if not isinstance(items, list):
            raise ProtocolError("Additional report list does not contain Items")
        result: list[AdditionalReportItem] = []
        for item in items:
            if not isinstance(item, dict):
                continue
            result.append(
                AdditionalReportItem(
                    report_name=str(item.get("ReportName") or ""),
                    report_type=str(item.get("ReportType") or ""),
                    report_group=str(item.get("ReportGroup") or ""),
                    data=item,
                )
            )
        return result

    def list_clearing_gross(self, day: str | date) -> list[dict[str, Any]]:
        """Клиринг/гросс журнал за день: все филиалы, исполнители, типы и статусы (только чтение)."""
        self._require_authenticated()
        html = self._get_text(CLEARING_GROSS_JOURNAL)
        model = self._extract_js_json(html, "vmClearingGrossTransfersJs")
        if isinstance(day, str):
            day = datetime.strptime(day, "%d.%m.%Y").date()
        stamp = datetime.combine(day, datetime.min.time()).isoformat()
        filters = model.get("Filter") or {}
        for name in ("BranchID", "UserID"):
            if name in filters:
                filters[name]["Value"] = None
        filters["PaymentDateFrom"]["Value"] = stamp
        filters["PaymentDateTo"]["Value"] = stamp
        model["Filter"] = filters
        model["Pagination"] = {"Page": 1, "PageSize": 2000, "TotalItems": 0}
        payload = self._unwrap_load_response(
            self._post_json(CLEARING_GROSS_LOAD, self._job_load_payload(model))
        )
        items = payload.get("Items") or []
        if not isinstance(items, list):
            raise ProtocolError("Clearing/gross journal does not contain Items")
        return [item for item in items if isinstance(item, dict)]
    def payment_order_pdf(self, transfer: dict[str, Any], output_dir: Path, kind: str = "Платежное поручение") -> Path:
        """Печатная форма перевода из журнала клиринг/гросс (кнопка «Печать»): PDF платёжного поручения."""
        self._require_authenticated()
        result = self._post_json(CLEARING_GROSS_PRINT, {
            "paymentID": transfer["PaymentID"], "summa": transfer["TransferSumm"],
            "recallReasonCodeForRBO": None, "reasonForDelete": None,
        })
        if result.get("State"):
            raise ProtocolError(str(result.get("Message") or "АБС не выдала печатную форму перевода"))
        document = next((d for d in result.get("Documents") or [] if kind.casefold() in str(d.get("FileName", "")).casefold()), None)
        if document is None:
            raise ProtocolError(f"В печатных формах перевода {transfer['PaymentID']} нет «{kind}»")
        body, _, _ = self._request("GET", document["Url"])
        if not body.startswith(b"%PDF"):
            raise ProtocolError("Печатная форма перевода пришла не в PDF")
        path = Path(output_dir) / f"payment-{transfer['PaymentID']}.pdf"
        path.write_bytes(body)
        return path

    def find_transactions(self, day: str, *, document_no: str = "", debit: str = "", credit: str = "",
                          position: str = "", comment: str = "", max_pages: int = 100) -> list[dict[str, Any]]:
        """Поиск проводок опердневника за день (все, не только неподтверждённые): по № документа и/или счетам.
        АБС отдаёт по 20 строк на страницу — читаем все страницы (15.10.2026 проводка по счёту клиента была на 3-й)."""
        self._require_authenticated()
        result: list[dict[str, Any]] = []
        for page in range(1, max_pages + 1):
            fields = {
                "PagingInfo.Page": str(page), "Branch.All": "True", "Branch.Value": "", "Office.All": "True", "Office.Value": "",
                "User.All": "True", "User.Value": "", "User.Text": "", "TransactionDate.Date": day,
                "Currency.All": "True", "Currency.Value": "417", "ProgramModule.All": "True", "ProgramModule.Value": "Accountant",
                "AllAccounts": "True", "trnsactionParam.DebetAccountNo": debit, "trnsactionParam.CreditAccountNo": credit,
                "trnsactionParam.Sumn": "", "trnsactionParam.Position": position, "trnsactionParam.DocumentNo": document_no,
                "trnsactionParam.Comment": comment,
            }
            payload = self._general_book_post(GENERAL_BOOK_TRANSACTIONS_LIST, fields)
            if payload.get("State") != 0 or not isinstance(payload.get("Transactions"), list):
                raise ProtocolError(f"АБС не загрузила опердневник: {payload.get('Message') or 'неизвестная ошибка'}")
            items = [t for t in payload["Transactions"] if isinstance(t, dict)]
            if not items:
                return result
            result += items
        raise ProtocolError(f"Опердневник за {day}: больше {max_pages} страниц по поиску, остановлено")

    def day_transactions(self, day: str, max_pages: int = 300) -> list[dict[str, Any]]:
        """Все проводки опердневника за день (по всем филиалам и пользователям). Страниц (по 20 строк) бывает 70+ —
        число берём с первой (PagingInfo.NextPageCount), остальные читаем одновременно (parallel), затем дочитываем
        по одной, пока не придёт пустая (если АБС посчитала страницы неточно или проводки добавились)."""
        def page(number: int) -> Callable[[TolubayClient], list[dict[str, Any]]]:
            def load(client: TolubayClient) -> list[dict[str, Any]]:
                fields = {
                    "PagingInfo.Page": str(number), "Branch.All": "True", "Branch.Value": "", "Office.All": "True",
                    "Office.Value": "", "User.All": "True", "User.Value": "", "User.Text": "", "TransactionDate.Date": day,
                    "Currency.All": "True", "Currency.Value": "417", "ProgramModule.All": "True",
                    "ProgramModule.Value": "Accountant", "AllAccounts": "True", "trnsactionParam.DebetAccountNo": "",
                    "trnsactionParam.CreditAccountNo": "", "trnsactionParam.Sumn": "", "trnsactionParam.Position": "",
                    "trnsactionParam.DocumentNo": "", "trnsactionParam.Comment": "",
                }
                payload = client._general_book_post(GENERAL_BOOK_TRANSACTIONS_LIST, fields)
                if payload.get("State") != 0:
                    raise ProtocolError(f"АБС не загрузила опердневник: {payload.get('Message') or 'неизвестная ошибка'}")
                if number == 1:
                    total[0] = int((payload.get("PagingInfo") or {}).get("NextPageCount") or 1)
                return [t for t in payload.get("Transactions") or [] if isinstance(t, dict)]
            return load

        total = [1]
        pages = [page(1)(self)]
        if pages[0] and total[0] > 1:
            pages += self.parallel([page(n) for n in range(2, min(total[0], max_pages) + 1)])
        while pages[-1]:
            if len(pages) >= max_pages:
                raise ProtocolError(f"Опердневник за {day}: больше {max_pages} страниц, остановлено")
            pages.append(page(len(pages) + 1)(self))
        return [t for items in pages for t in items]

    def transaction_document_pdf(
        self, transaction: dict[str, Any], output_dir: Path, kinds: tuple[str, ...] = ("Платежное поручение", "Мемориальный ордер"),
    ) -> Path:
        """Кнопка «Документ» опердневника по проводке: первый найденный из kinds (iBank даёт платёжку, ручная проводка — ордер)."""
        def flat(value: Any, prefix: str) -> dict[str, Any]:  # как jQuery.param: Currency[ID]=417
            if isinstance(value, dict):
                return {k: v for key, item in value.items() for k, v in flat(item, f"{prefix}[{key}]" if prefix else key).items()}
            return {prefix: "" if value is None else str(value).lower() if isinstance(value, bool) else value}

        result = self._general_book_post(GENERAL_BOOK_PRINT, flat(transaction, ""))
        if result.get("State"):
            raise ProtocolError(str(result.get("Message") or "АБС не выдала документ проводки"))
        documents = result.get("Documents") or []
        document = next((d for kind in kinds for d in documents if kind.casefold() in str(d.get("FileName", "")).casefold()), None)
        if document is None:
            names = ", ".join(str(d.get("FileName", "")) for d in documents) or "нет документов"
            raise ProtocolError(f"проводка {str(transaction.get('DocumentNo', '')).strip()}: нет платёжки/ордера ({names})")
        body, _, _ = self._request("GET", document["Url"])
        if not body.startswith(b"%PDF"):
            raise ProtocolError("Документ проводки пришёл не в PDF")
        path = Path(output_dir) / f"doc-{transaction.get('Position')}-{transaction.get('Positionn')}.pdf"
        path.write_bytes(body)
        return path

    def transaction_form(self) -> dict[str, Any]:
        """Открывает форму «Новая проводка» (только чтение): опердень, учётные курсы и ключ формы."""
        self._require_authenticated()
        page = self._get_text(GENERAL_BOOK_CREATE)
        token = re.search(r'name="__RequestVerificationToken"[^>]*value="([^"]+)"', page)
        model = self._extract_js_json(page, "vmTransactionJs")
        rates = model.get("Rates")
        if token is None or not isinstance(rates, dict) or not model.get("FinalTurnoverDate"):
            raise ProtocolError("Форма «Новая проводка» открылась не полностью (нет ключа, курсов или даты)")
        return {"token": token.group(1), "rates": {int(k): float(v) for k, v in rates.items()},
                "date": str(model["FinalTurnoverDate"]), "rights": model.get("Rights") or {}}

    def create_transaction(self, body: dict[str, Any], token: str, purpose: str = "topup") -> dict[str, Any]:
        """ЗАПИСЬ в АБС: одна проводка, как кнопка «Провести проводку» формы. Только два вида (согласованы заказчиком):
        purpose="topup" — «Пополнение о/к|к/с ФТЗ|БФ» (branch_topup.validate_payload: 4 операции, зашитые счета/символы);
        purpose="commission" — комиссия Дт рубли клиента ГО → Кт 1166060100016294 (commissions.validate_payload).
        Разрешение — на один POST этого адреса с этими полями, без повторов.
        """
        from . import branch_topup, commissions  # здесь, чтобы правила записи были рядом с запросом

        rules = {"topup": (branch_topup.validate_payload, "Пополнение филиала"),
                 "commission": (commissions.validate_payload, "Комиссия за перевод")}
        if purpose not in rules:
            raise PermissionError("Проводка не отправлена: неизвестный вид проводки")
        validate, title = rules[purpose]
        self._require_authenticated()
        validate(body)
        encoded = json.dumps(body, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
        approval = ActionApproval(
            "POST", GENERAL_BOOK_CREATE, frozenset(body), datetime.now(timezone.utc) + timedelta(seconds=30),
            f"{title} по кнопке «Провести» (подтверждено пользователем)",
        )
        response, _, _ = self._request("POST", GENERAL_BOOK_CREATE, data=encoded, approval=approval, field_names=tuple(body), headers={
            "Content-Type": "application/json; charset=utf-8",
            "Accept": "application/json, text/javascript, */*; q=0.01",
            "X-Requested-With": "XMLHttpRequest",
            "__RequestVerificationToken": token,
            "Referer": urljoin(self.config.base_url, GENERAL_BOOK_CREATE),
        })
        try:
            result = json.loads(response.decode("utf-8"))
        except (UnicodeDecodeError, json.JSONDecodeError) as exc:
            raise ProtocolError("АБС ответила на проводку не JSON — проверьте опердневник") from exc
        if not isinstance(result, dict):
            raise ProtocolError("АБС ответила на проводку непонятно — проверьте опердневник")
        return result

    def account_info(self, account_no: str) -> list[dict[str, Any]]:
        """Справка формы по счёту (все валюты счёта): название, балансовая группа, касса ли, отделение, остаток."""
        self._require_authenticated()
        body, _, _ = self._post_form(GENERAL_BOOK_ACCOUNT_INFO, {"accountNo": account_no}, headers={
            "Accept": "application/json, text/javascript, */*; q=0.01",
            "X-Requested-With": "XMLHttpRequest",
            "Referer": urljoin(self.config.base_url, GENERAL_BOOK_CREATE),
        })
        try:
            result = json.loads(body.decode("utf-8"))
        except (UnicodeDecodeError, json.JSONDecodeError) as exc:
            raise ProtocolError(f"АБС вернула некорректную справку по счёту {account_no}") from exc
        if isinstance(result, dict) and result.get("error"):
            raise ProtocolError(f"Счёт {account_no}: {result['error']}")
        if not isinstance(result, list):
            raise ProtocolError(f"АБС вернула некорректную справку по счёту {account_no}")
        return [item for item in result if isinstance(item, dict)]

    def account_array(self, name: str, max_pages: int = 5) -> list[dict[str, Any]]:
        """«Массив лицевых счетов» по наименованию счёта (все филиалы, и закрытые). Там видны счета других филиалов,
        которых нет в карточке клиента нашего филиала. Только чтение."""
        self._require_authenticated()
        out: list[dict[str, Any]] = []
        for page in range(1, max_pages + 1):
            query = urlencode({"Page": page, "Branch.All": "True", "Office.All": "True", "Currency.All": "True",
                               "AccountType.All": "True", "AllAccounts": "True", "AccountNumber": "",
                               "AccountName": name, "BalanceGroup": "", "AccountGroup": ""})
            try:
                payload = json.loads(self._get_text(f"{ACCOUNT_ARRAY}?{query}"))
            except json.JSONDecodeError as exc:
                raise ProtocolError("АБС вернула некорректный массив лицевых счетов") from exc
            if not isinstance(payload, dict) or payload.get("State") != 0:
                raise ProtocolError(f"Массив лицевых счетов: {(payload or {}).get('Message') or 'ошибка'}")
            out += [a for a in payload.get("Accounts") or [] if isinstance(a, dict)]
            if not payload.get("NextPageCount"):
                break
        return out

    def _general_book_post(self, path: str, fields: dict[str, Any]) -> dict[str, Any]:
        body, _, _ = self._post_form(path, fields, headers={
            "Accept": "application/json, text/javascript, */*; q=0.01",
            "X-Requested-With": "XMLHttpRequest",
            "Referer": urljoin(self.config.base_url, GENERAL_BOOK_TRANSACTIONS),
        })
        try:
            payload = json.loads(body.decode("utf-8"))
        except (UnicodeDecodeError, json.JSONDecodeError) as exc:
            raise ProtocolError("АБС вернула некорректный ответ опердневника") from exc
        if not isinstance(payload, dict):
            raise ProtocolError("АБС вернула некорректный ответ опердневника")
        return payload

    def account_statement_pdf(self, account_no: str, currency_id: int | str, day_from: str, day_to: str, output_dir: Path) -> Path:
        """«Справка по счету» из карточки клиента (Сводная выписка по счету, PDF): форма отправляется на свой action."""
        self._require_authenticated()
        query = urlencode({"AccountNo": account_no, "CurrencyID": currency_id, "AttorneysUserID": 0,
                           "IsNewDeposit": "False", "DepositDate": "01/01/0001 00:00:00"})
        body, _, final_url = self._post_form(f"{ROOT}/Deposits/MainAccountStatementCommand/Execute?{query}", {
            "Deposit.AccountNo": account_no, "Deposit.CurrencyName": "", "Deposit.CurrencyID": currency_id,
            "Period.StartDate": day_from, "Period.EndDate": day_to, "FileFormat.Value": "PDF",
        }, headers={"X-Requested-With": "XMLHttpRequest"})
        text = body.decode("utf-8", errors="replace")
        match = re.search(r'href="([^"]*/MainAccountStatementCommand/Report\?reportID=[^"]+)"', text)
        if not match:
            message = re.search(r'"Message":"([^"]*)"', text)
            raise ProtocolError(f"Справка по счёту {account_no} не сформирована: {message.group(1) if message else 'нет ссылки'}")
        pdf, _, _ = self._request("GET", html.unescape(match.group(1)))
        if not pdf.startswith(b"%PDF"):
            raise ProtocolError(f"Справка по счёту {account_no} пришла не в PDF")
        # дневная и месячная — разные файлы; валюта в имени: один номер бывает в сомах и рублях (МИА, 15.10.2026)
        path = Path(output_dir) / f"spravka-{account_no}-{currency_id}-{day_from}-{day_to}.pdf"
        path.write_bytes(pdf)
        return path

    def list_memorial_order_users(self, branch_id: str) -> list[MemorialOrderUser]:
        """Read the current branch's employee directory used by the report form."""
        self._require_authenticated()
        normalized_branch_id = str(branch_id).strip()
        if not normalized_branch_id.isdigit():
            raise ValueError("branch_id must be a numeric ABS identifier")
        parser = _NamedSelectOptionsParser(
            "User.Value", accept_options_without_select=True
        )
        response_html = self._get_text(
            f"{BRANCH_USERS_SELECT_OPTIONS}?{urlencode({'branchID': normalized_branch_id})}",
            headers=MEMORIAL_ORDER_PAGE_HEADERS,
        )
        parser.feed(response_html)
        parser.finish()
        users: list[MemorialOrderUser] = []
        seen: set[str] = set()
        for user_id, name in parser.options:
            if not user_id.isdigit() or user_id in seen:
                continue
            seen.add(user_id)
            users.append(MemorialOrderUser(user_id=user_id, name=name))
        if not users:
            raise ProtocolError("ABS не вернула список сотрудников для выбранного филиала")
        return users

    def operational_transaction_count(
        self,
        *,
        branch_id: str,
        office_id: str,
        user_id: str,
        transaction_date: str,
    ) -> int:
        """Return the number of displayed operational-journal postings for one user/day."""
        self._require_authenticated()
        identifiers = {
            "branch_id": str(branch_id).strip(),
            "office_id": str(office_id).strip(),
            "user_id": str(user_id).strip(),
        }
        if any(not value.isdigit() for value in identifiers.values()):
            raise ValueError("branch_id, office_id and user_id must be numeric ABS identifiers")
        normalized_date = str(transaction_date).strip()
        if not normalized_date:
            raise ValueError("transaction_date is required")
        fields = {
            "PagingInfo.Page": "1",
            "Branch.All": "False",
            "Branch.Value": identifiers["branch_id"],
            "Office.All": "False",
            "Office.Value": identifiers["office_id"],
            "User.All": "False",
            "User.Value": identifiers["user_id"],
            "User.Text": "",
            "TransactionDate.Date": normalized_date,
            "Currency.All": "True",
            "Currency.Value": "417",
            "ProgramModule.All": "True",
            "ProgramModule.Value": "Accountant",
            "AllAccounts": "True",
            "trnsactionParam.DebetAccountNo": "",
            "trnsactionParam.CreditAccountNo": "",
            "trnsactionParam.Sumn": "",
            "trnsactionParam.Position": "",
            "trnsactionParam.DocumentNo": "",
            "trnsactionParam.Comment": "",
        }
        body, _, _ = self._post_form(
            GENERAL_BOOK_TRANSACTIONS_LIST,
            fields,
            headers={
                "Accept": "application/json, text/javascript, */*; q=0.01",
                "X-Requested-With": "XMLHttpRequest",
                "Referer": urljoin(self.config.base_url, GENERAL_BOOK_TRANSACTIONS),
            },
        )
        try:
            payload = json.loads(body.decode("utf-8"))
        except json.JSONDecodeError as exc:
            raise ProtocolError("ABS вернула некорректный ответ операционного дневника") from exc
        if not isinstance(payload, dict) or payload.get("State") != 0:
            message = payload.get("Message") if isinstance(payload, dict) else None
            raise ProtocolError(f"ABS не загрузила операционный дневник: {message or 'неизвестная ошибка'}")
        transactions = payload.get("Transactions")
        if not isinstance(transactions, list):
            raise ProtocolError("ABS не вернула список проводок операционного дневника")
        return len(transactions)

    def _create_additional_report_job(
        self,
        report_name: str,
        report_type: str,
        start_date: str,
        end_date: str,
    ) -> dict[str, Any]:
        if not report_name.strip() or not report_type.strip():
            raise ValueError("report_name and report_type are required")
        body, _, _ = self._post_form(
            ADDITIONAL_REPORT_JOB,
            {
                "ReportName": report_name,
                "ReportType": report_type,
                "DateFrom": start_date,
                "DateTo": end_date,
                "returnUrl": urljoin(self.config.base_url, ADDITIONAL_REPORT),
            },
        )
        return self._extract_js_json(body.decode("utf-8", errors="replace"), "vmJobJs")

    def generate_additional_report(
        self,
        *,
        report_name: str,
        report_type: str,
        start_date: str,
        end_date: str,
        output_dir: str | Path,
        timeout_seconds: float = 180.0,
    ) -> ReportDownloadResult:
        """Generate a configured additional report through the shared job queue."""
        self._require_authenticated()
        model = self._create_additional_report_job(
            report_name,
            report_type,
            start_date,
            end_date,
        )
        context_key = self._run_job(
            model,
            check_service_path=ADDITIONAL_CHECK_SERVICE,
            run_path=ADDITIONAL_RUN_JOB,
        )
        job = self._wait_for_job(context_key, timeout_seconds)
        result = (job.get("JobResults") or [])[0]
        result_id, result_name = self._result_identity(result)
        body, headers, source_url = self._request(
            "GET", f"{JOB_DOWNLOAD}?{urlencode({'id': result_id})}"
        )
        safe_stem = re.sub(r'[<>:"/\\|?*]+', "_", report_name).strip(" .") or "report"
        return self._save_download(
            body,
            headers,
            source_url,
            Path(output_dir).expanduser().resolve(),
            result_name or safe_stem,
        )

    @staticmethod
    def _report_date(value: str | date | datetime) -> str:
        if isinstance(value, datetime):
            return value.replace(microsecond=0).isoformat()
        if isinstance(value, date):
            return datetime.combine(value, datetime.min.time()).isoformat()
        text = value.strip()
        if not text:
            raise ValueError("report_date is required")
        return text

    @staticmethod
    def _data_url(template_path: Path) -> str:
        if template_path.suffix.lower() != ".xlsx":
            raise ValueError("Template must be an .xlsx file")
        encoded = base64.b64encode(template_path.read_bytes()).decode("ascii")
        mime = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        return f"data:{mime};base64,{encoded}"

    def _create_job_model(
        self,
        template_path: Path,
        report_date: str | date | datetime,
        *,
        use_cache: bool,
        include_formula_as_comment: bool,
    ) -> dict[str, Any]:
        fields = {
            "fileName": template_path.name,
            "data": self._data_url(template_path),
            "reportDate": self._report_date(report_date),
            "includeFormulaAsComment": include_formula_as_comment,
            "useCache": use_cache,
            "returnUrl": urljoin(self.config.base_url.rstrip("/") + "/", TEMPLATE_REPORT.lstrip("/")),
        }
        body, _, _ = self._post_form(TEMPLATE_JOB, fields)
        return self._extract_js_json(body.decode("utf-8", errors="replace"), "vmJobJs")

    def _run_job(
        self,
        model: dict[str, Any],
        *,
        check_service_path: str = CHECK_SERVICE,
        run_path: str = RUN_JOB,
    ) -> str:
        context = model.get("Context")
        data_model = model.get("Data")
        if not isinstance(context, dict):
            raise ProtocolError("Job Context is missing")
        context_key = str(context.get("ContextKey") or "")
        if not context_key:
            raise ProtocolError("Job ContextKey is missing")

        check_body, _, _ = self._post_form(check_service_path, {})
        try:
            self._status_ok(json.loads(check_body.decode("utf-8")), "CheckService")
        except json.JSONDecodeError as exc:
            raise ProtocolError("CheckService returned invalid JSON") from exc

        fields = {
            "contextData": json.dumps(context, ensure_ascii=False, separators=(",", ":")),
            "contextDataType": model.get("ContextDataType"),
            "dataViewModel": json.dumps(data_model, ensure_ascii=False, separators=(",", ":")),
            "dataViewModelType": model.get("DataType"),
            "tryReconnectToJob": False,
        }
        run_body, _, _ = self._post_form(run_path, fields)
        try:
            run_result = json.loads(run_body.decode("utf-8"))
        except json.JSONDecodeError as exc:
            raise ProtocolError("Run returned invalid JSON") from exc
        self._status_ok(run_result, "Run")
        return context_key

    @staticmethod
    def _job_load_payload(model: dict[str, Any]) -> dict[str, Any]:
        filters = model.get("Filter") or {}
        if isinstance(filters, dict):
            filters = list(filters.values())
        context = model.get("Context") or []
        if isinstance(context, dict):
            context = list(context.values())
        return {
            "Filter": filters,
            "ReferenceType": model.get("ReferenceType"),
            "context": context,
            "descriptorType": model.get("DescriptorType"),
            "Pagination": model.get("Pagination"),
        }

    @staticmethod
    def _unwrap_load_response(payload: dict[str, Any]) -> dict[str, Any]:
        if payload.get("error"):
            raise ProtocolError(str(payload["error"]))
        data = payload.get("data", payload)
        if not isinstance(data, dict):
            raise ProtocolError("Job/Load response does not contain data")
        return data

    def _job_ids(self) -> frozenset[str]:
        """ID заданий, уже видимых в списке «Задачи» — чтобы не принять старое задание с тем же ключом за новое."""
        grid_model = self._extract_js_json(self._get_text(JOB_INDEX), "vmUniReferenceJs")
        data = self._unwrap_load_response(self._post_json(JOB_LOAD, self._job_load_payload(grid_model)))
        return frozenset(str(item.get("ID")) for item in data.get("Items") or [])

    def _wait_for_job(self, context_key: str, timeout_seconds: float, skip_ids: frozenset[str] = frozenset()) -> dict[str, Any]:
        index_html = self._get_text(JOB_INDEX)
        grid_model = self._extract_js_json(index_html, "vmUniReferenceJs")
        deadline = time.monotonic() + timeout_seconds
        while True:
            data = self._unwrap_load_response(
                self._post_json(JOB_LOAD, self._job_load_payload(grid_model))
            )
            items = data.get("Items") or []
            job = next(
                (item for item in items if str(item.get("ContextKey") or "") == context_key
                 and str(item.get("ID")) not in skip_ids),
                None,
            )
            if job is not None:
                state = int(job.get("JobState", 0))
                if state == 1:
                    results = job.get("JobResults") or []
                    if not results:
                        raise JobFailedError("Job completed without downloadable results")
                    return job
                if state == 2:
                    raise JobFailedError("Job was cancelled")
            if time.monotonic() >= deadline:
                raise JobTimeoutError(f"Job did not finish within {timeout_seconds:g} seconds")
            self._sleep(self.config.poll_interval_seconds)

    @staticmethod
    def _result_identity(result: dict[str, Any]) -> tuple[int | str, str | None]:
        result_id = result.get("ID", result.get("Id", result.get("id")))
        if result_id in (None, ""):
            raise ProtocolError("Job result does not contain an ID")
        name = result.get("Name") or result.get("FileName") or result.get("File")
        return result_id, str(name) if name else None

    @staticmethod
    def _content_disposition_name(headers: Message) -> str | None:
        value = headers.get("Content-Disposition")
        if not value:
            return None
        message = Message()
        message["content-disposition"] = value
        name = message.get_filename()
        return Path(name).name if name else None

    @staticmethod
    def _unique_destination(directory: Path, file_name: str) -> Path:
        safe_name = Path(file_name).name or "report.xlsx"
        candidate = directory / safe_name
        counter = 1
        while candidate.exists() or candidate.with_suffix(candidate.suffix + ".part").exists():
            candidate = directory / f"{Path(safe_name).stem} ({counter}){Path(safe_name).suffix}"
            counter += 1
        return candidate

    @staticmethod
    def _report_link(html: str, base_url: str) -> str | None:
        parser = _LinksParser()
        parser.feed(html)
        candidates = [urljoin(base_url, link) for link in parser.links]
        return next(
            (
                link
                for link in candidates
                if "reportID=" in link
                or "/Job/Download" in link
                or urlparse(link).path.lower().endswith((".xls", ".xlsx", ".pdf", ".csv"))
            ),
            None,
        )

    @staticmethod
    def _default_report_extension(content_type: str) -> str:
        return {
            "application/pdf": ".pdf",
            "application/vnd.ms-excel": ".xls",
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet": ".xlsx",
            "text/csv": ".csv",
        }.get(content_type, ".bin")

    def _save_download(
        self,
        body: bytes,
        headers: Message,
        source_url: str,
        output_dir: Path,
        fallback_name: str,
    ) -> ReportDownloadResult:
        content_type = headers.get_content_type()
        if content_type == "text/html" or body.lstrip().lower().startswith(b"<!doctype html"):
            raise ProtocolError("Report download returned HTML instead of a file")
        name = self._content_disposition_name(headers)
        if not name:
            url_name = Path(urlparse(source_url).path).name
            name = url_name if "." in url_name else fallback_name
        if not Path(name).suffix:
            name += self._default_report_extension(content_type)
        output_dir.mkdir(parents=True, exist_ok=True)
        destination = self._unique_destination(output_dir, Path(name).name)
        temporary = destination.with_suffix(destination.suffix + ".part")
        temporary.write_bytes(body)
        temporary.replace(destination)
        return ReportDownloadResult(
            file_name=destination.name,
            path=destination,
            content_type=content_type,
            source_url=source_url,
        )

    def execute_report(
        self,
        execute_path: str,
        fields: Mapping[str, Any],
        output_dir: str | Path,
        *,
        fallback_name: str = "report",
        timeout: float = 300,
        once: bool = False,
    ) -> ReportDownloadResult:
        """Generate and download a catalogued read-only report form."""
        self._require_authenticated()
        normalized_path = execute_path
        if not normalized_path.startswith("/"):
            normalized_path = f"{ROOT}/{normalized_path.lstrip('/')}"
        if not normalized_path.endswith("/Execute"):
            normalized_path += "/Execute"
        if normalized_path not in REPORT_EXECUTE_PATHS:
            raise PermissionError(f"Report route is not in the read-only allowlist: {normalized_path}")

        # АБС формирует отчёт, пока держит запрос: 4.9 за неделю — 110 с (26.10.2026), 30 с не хватало
        body, headers, final_url = self._post_form(normalized_path, dict(fields), timeout=timeout, once=once)
        content_type = headers.get_content_type()
        destination_dir = Path(output_dir).expanduser().resolve()
        if content_type != "text/html":
            return self._save_download(body, headers, final_url, destination_dir, fallback_name)

        current_html = body.decode("utf-8", errors="replace")
        current_url = final_url
        for _ in range(3):
            link = self._report_link(current_html, current_url)
            if not link:
                raise ProtocolError("Generated report response does not contain a download link")
            next_body, next_headers, next_url = self._request("GET", link)
            if next_headers.get_content_type() != "text/html":
                return self._save_download(
                    next_body,
                    next_headers,
                    next_url,
                    destination_dir,
                    fallback_name,
                )
            current_html = next_body.decode("utf-8", errors="replace")
            current_url = next_url
        raise ProtocolError("Report download link did not resolve to a file")

    def generate_main_account_statement(
        self,
        *,
        customer_id: int | str,
        account_no: str,
        currency_id: int | str,
        start_date: str,
        end_date: str,
        output_dir: str | Path,
        output_format: str = "XLS",
        currency_name: str = "",
    ) -> ReportDownloadResult:
        output_format = output_format.upper()
        if output_format not in {"PDF", "XLS"}:
            raise ValueError("output_format must be PDF or XLS")
        if not account_no.strip():
            raise ValueError("account_no is required")
        fields = {
            "Deposit.AccountNo": account_no.strip(),
            "Deposit.CurrencyName": currency_name,
            "Deposit.CurrencyID": currency_id,
            "Period.StartDate": start_date,
            "Period.EndDate": end_date,
            "FileFormat.Value": output_format,
        }
        return self.execute_report(
            f"{ROOT}/Deposits/MainAccountStatementCommand/Execute",
            fields,
            output_dir,
            fallback_name=f"statement-{self._customer_id(customer_id)}-{account_no}",
        )

    def _download_result(
        self,
        result: dict[str, Any],
        output_dir: Path,
        fallback_name: str,
    ) -> tuple[int | str, str, Path]:
        result_id, result_name = self._result_identity(result)
        body, headers, _ = self._request("GET", f"{JOB_DOWNLOAD}?{urlencode({'id': result_id})}")
        content_type = headers.get_content_type()
        if content_type == "text/html" or not body.startswith(b"PK"):
            raise ProtocolError("Download did not return an XLSX file")
        name = self._content_disposition_name(headers) or result_name or fallback_name
        if not name.lower().endswith(".xlsx"):
            name += ".xlsx"
        output_dir.mkdir(parents=True, exist_ok=True)
        destination = self._unique_destination(output_dir, name)
        temporary = destination.with_suffix(destination.suffix + ".part")
        temporary.write_bytes(body)
        temporary.replace(destination)
        return result_id, destination.name, destination

    def generate_template_report(
        self,
        template_path: str | Path,
        report_date: str | date | datetime,
        output_dir: str | Path,
        *,
        use_cache: bool = False,
        include_formula_as_comment: bool = False,
        timeout_seconds: float = 180.0,
    ) -> TemplateReportResult:
        if not self._authenticated:
            raise AuthenticationError("Call login() before generating a report")
        template = Path(template_path).expanduser().resolve()
        if not template.is_file():
            raise FileNotFoundError(template)
        model = self._create_job_model(
            template,
            report_date,
            use_cache=use_cache,
            include_formula_as_comment=include_formula_as_comment,
        )
        old = self._job_ids()  # ключ = имя шаблона + дата: старое задание с тем же ключом не принимать за новое
        context_key = self._run_job(model)
        job = self._wait_for_job(context_key, timeout_seconds, old)
        result = (job.get("JobResults") or [])[0]
        result_id, file_name, destination = self._download_result(
            result,
            Path(output_dir).expanduser().resolve(),
            template.name,
        )
        messages = bool(job.get("Result"))
        return TemplateReportResult(
            job_id=job.get("ID", ""),
            result_id=result_id,
            file_name=file_name,
            path=destination,
            completed_with_messages=messages,
        )

    def k3_report(self, day: date, output_dir: str | Path, *, k3_type: int = 2, timeout_seconds: float = 300.0) -> Path:
        """«Отчёт К3» за один день (тип 2 = «K 3.2», валюта «Все») — как окно АБС; файл XLSX."""
        self._require_authenticated()
        body, _, _ = self._post_form(K3_REPORT, {})
        model = self._extract_js_json(body.decode("utf-8", errors="replace"), "vmJobJs")
        stamp = day.strftime("%Y-%m-%dT00:00:00")
        data, context = model.get("Data") or {}, model.get("Context") or {}
        data.update({"K3TypeID": k3_type, "StartDate": stamp, "EndDate": stamp})
        (data.get("Currency") or {})["All"] = True
        context.update({"K3TypeID": k3_type, "StartDate": stamp, "EndDate": stamp})
        old = self._job_ids()  # ключ задания К3 одинаков для любых дат — ждём только новое
        key = self._run_job(model, check_service_path=f"{K3_REPORT}/CheckService", run_path=f"{K3_REPORT}/Run")
        job = self._wait_for_job(key, timeout_seconds, old)
        _, _, path = self._download_result((job.get("JobResults") or [])[0], Path(output_dir).expanduser().resolve(), "Отчет К3")
        return path

    def deposits_full_report(self, day: date, output_dir: str | Path, columns: tuple[str, ...], *, branch: str = "5",
                             office: str = "19", currency: str = "-1", timeout_seconds: float = 300.0) -> Path:
        """«Общий отчет по депозитам» на дату: параметры и галочки столбцов как в окне АБС → XLSX (только отчёт)."""
        self._require_authenticated()
        model = self._extract_js_json(self._get_text(DEPOSITS_FULL_REPORT), "viewModelJs")
        names = [c.get("Text") for c in model.get("Columns") or []]
        missing = [c for c in columns if c not in names]
        if missing:
            raise ProtocolError("В «Общем отчете по депозитам» нет столбцов: " + ", ".join(missing))
        for col in model["Columns"]:
            col["Selected"] = col.get("Text") in columns
        values = {"Филиал": branch, "Отделение": office, "Валюта": currency, "Дата": day.strftime("%d.%m.%Y")}
        for p in model.get("Parameters") or []:
            if p.get("Name") in values:
                p["Value"], p["Values"] = values[p["Name"]], [values[p["Name"]]]

        def flat(prefix: str, value: Any, out: list[tuple[str, str]]) -> None:  # как jQuery.param для $.post
            if isinstance(value, dict):
                for k, v in value.items():
                    flat(f"{prefix}[{k}]" if prefix else str(k), v, out)
            elif isinstance(value, list):
                for i, v in enumerate(value):
                    flat(f"{prefix}[{i}]" if isinstance(v, (dict, list)) else f"{prefix}[]", v, out)
            elif isinstance(value, bool):
                out.append((prefix, "true" if value else "false"))
            else:
                out.append((prefix, "" if value is None else str(value)))

        pairs: list[tuple[str, str]] = []
        flat("", model, pairs)
        old = self._job_ids()
        body, _, _ = self._request("POST", DEPOSITS_FULL_GENERATE, data=urlencode(pairs).encode("utf-8"), headers={
            "Content-Type": "application/x-www-form-urlencoded; charset=UTF-8", "X-Requested-With": "XMLHttpRequest"})
        answer = json.loads(body.decode("utf-8") or "{}")
        if answer.get("error") or answer.get("status") not in (None, "ok"):
            raise ProtocolError(f"«Общий отчет по депозитам» не запущен: {answer.get('error') or answer.get('message')}")
        grid_model = self._extract_js_json(self._get_text(JOB_INDEX), "vmUniReferenceJs")
        deadline = time.monotonic() + timeout_seconds
        while True:
            items = self._unwrap_load_response(self._post_json(JOB_LOAD, self._job_load_payload(grid_model))).get("Items") or []
            job = next((i for i in items if str(i.get("ID")) not in old and "Депозитная база" in str(i.get("Name") or "")), None)
            if job is not None and int(job.get("JobState", 0)) == 1:
                if not job.get("JobResults"):
                    raise JobFailedError(f"«Общий отчет по депозитам»: {job.get('Result') or 'без файла'}")
                _, _, path = self._download_result(job["JobResults"][0], Path(output_dir).expanduser().resolve(), "Депозитная база")
                return path
            if job is not None and int(job.get("JobState", 0)) == 2:
                raise JobFailedError("«Общий отчет по депозитам»: задача отменена")
            if time.monotonic() >= deadline:
                raise JobTimeoutError("«Общий отчет по депозитам» не сформировался за 5 минут")
            self._sleep(self.config.poll_interval_seconds)

    def account_statement_xls(self, account_no: str, day: date, output_dir: str | Path, currency: int | None = 417) -> Path:
        """«Массив лицевых счетов» → «Выписка по счету» за один день (валюта; None — все) — XLS, как кнопка АБС; только чтение."""
        self._require_authenticated()
        stamp = f"{day:%d.%m.%Y} 0:00:00"
        query = urlencode({
            "Accounts": account_no.strip(), "StartDate": stamp, "EndDate": stamp,
            **({"Currency.All": "True"} if currency is None else {"Currency.All": "False", "Currency.Value": str(currency)}),
            "DisplaySummaryBalancesEachDay": "false", "DisplaySummaryTurnoversEachDay": "false",
            "ExcludeAccountsWithoutTurnovers": "false", "ExcludeRevaluationTransactions": "true",
        })
        body, _, _ = self._request("GET", f"{ACCOUNT_STATEMENT}?{query}")
        try:
            answer = json.loads(body.decode("utf-8"))
        except json.JSONDecodeError as exc:
            raise ProtocolError("Выписка по счёту: АБС вернула не JSON") from exc
        docs = answer.get("Documents") or []
        if answer.get("State") != 0 or not docs:
            raise ProtocolError(f"Выписка по счёту не сформирована: {answer.get('Message') or 'АБС не дала файл'}")
        data, headers, _ = self._request("GET", str(docs[0]["Url"]))
        if headers.get_content_type() == "text/html" or not data:
            raise ProtocolError("Выписка по счёту: вместо файла пришла страница АБС")
        name = self._content_disposition_name(headers) or str(docs[0].get("FileName") or f"AccountStatementReport-{account_no}.xls")
        folder = Path(output_dir).expanduser().resolve()
        folder.mkdir(parents=True, exist_ok=True)
        target = folder / name
        part = target.with_suffix(target.suffix + ".part")
        part.write_bytes(data)
        part.replace(target)
        return target

    def revaluation_order_xls(self, day: date, output_dir: str | Path, branch: str = "5") -> Path:
        """«Ордер по переоценке позиционных счетов» за день, филиал ЗАО АКБ Толубай — XLS (только отчёт)."""
        return self.execute_report(f"{ROOT}/GeneralBook/RevaluationPositionAccountsReport/Execute", {
            "FileFormat.Value": "0", "Branch.All": "False", "Branch.Value": branch,
            "ReportDate.Date": f"{day:%d.%m.%Y}", "Value": "XLS"}, output_dir, fallback_name="Ордер по переоценке").path

    def swift_report_xls(self, day: date, output_dir: str | Path, currency: int = 643) -> Path:
        """«Общий отчет по SWIFT-переводам» за день, как окно заказчика: ГО, все пользователи/системы/статусы/направления,
        одна валюта (RUB) — XLS (только отчёт)."""
        d = f"{day:%d.%m.%Y}"
        return self.execute_report(f"{ROOT}/Swift/CommonSwiftTransfersReport/Execute", {
            "Branch.All": "False", "Branch.Value": "5", "Office.All": "False", "Office.Value": "19",
            "User.All": "True", "User.Value": "", "Currency.All": "False", "Currency.Value": str(currency),
            "System.All": "True", "System.Value": "1", "Status.All": "True", "Status.Value": "1",
            "DirectionType.All": "True", "DirectionType.Value": "0", "Period.StartDate": d, "Period.EndDate": d,
            "Value": "XLS"}, output_dir, fallback_name="Общий отчет по SWIFT переводам").path

    def clearing_gross_report(self, day: date, direction: int, status: int, output_dir: str | Path,
                              timeout_seconds: float = 300.0) -> Path:
        """«Общий отчёт по клиринг-гросс переводам» (задание АБС): ГО, все пользователи/авторизаторы/типы, статус и
        направление (1 — входящий, 2 — исходящий), за день → XLSX (только отчёт)."""
        self._require_authenticated()
        model = self._extract_js_json(self._get_text(CLEARING_GROSS_REPORT), "vmJobJs")
        stamp = day.strftime("%Y-%m-%dT00:00:00")
        data, context = model.get("Data") or {}, model.get("Context") or {}
        for key, value in (("Branch", 5), ("Office", 19)):
            data[key]["All"], data[key]["Value"] = False, value
        for key in ("User", "ApproveUser"):
            data[key]["All"] = True
        data.update({"ClearingGrossPaymentType": None, "ClearingGrossPaymentOperationStatus": status,
                     "ClearingGrossPaymentDirection": direction, "StartDate": stamp, "EndDate": stamp})
        context.update({"BranchID": 5, "OfficeID": 19, "ReportUserID": None, "ApprovedUserID": None,
                        "ClearingGrossPaymentType": None, "ClearingGrossPaymentOperationStatus": status,
                        "ClearingGrossPaymentDirection": direction, "StartDate": stamp, "EndDate": stamp})
        old = self._job_ids()  # ключ задания одинаков для любых параметров — ждём только новое
        key = self._run_job(model, check_service_path=f"{CLEARING_GROSS_REPORT}/CheckService",
                            run_path=f"{CLEARING_GROSS_REPORT}/Run")
        job = self._wait_for_job(key, timeout_seconds, old)
        _, _, path = self._download_result((job.get("JobResults") or [])[0], Path(output_dir).expanduser().resolve(),
                                           "Общий_отчет_по_клиринг_гросс_переводам")
        return path

    def transaction_view(self, position: int | str, positionn: int | str = 0) -> dict[str, Any]:
        """Окно «Просмотр» проводки опердневника (суммы в валюте и в сомах) — только показ."""
        self._require_authenticated()
        html = self._get_text(f"{GENERAL_BOOK_VIEW}?{urlencode({'position': position, 'positionn': positionn})}")
        return self._extract_js_json(html, "vmTransactionJs")


