"""Google の REST（Sheets v4・Gmail）を委任の権限で呼ぶ薄い口。sagyo-nippo-app の sheets_api.py・gmail_api.py の
考え方を写して小さくしたもの。

- 書く関数（SheetsApi.update_values）は、毎回書く直前に safety.assert_writable_spreadsheet を通す。
- 429・5xx は指数的に待って 4 回まで送り直す（読むときだけ。書くときは送り直さない）。
- 試験: HTTP_SESSION_FACTORY に偽物を入れると Google へつながずに動く。
"""
from __future__ import annotations

import base64
import time
import urllib.parse
from collections.abc import Callable, Sequence
from email.message import EmailMessage
from typing import Any

from app import safety
from app.config import Settings

SHEETS_BASE = "https://sheets.googleapis.com/v4/spreadsheets"
GMAIL_SEND_URL = "https://gmail.googleapis.com/gmail/v1/users/me/messages/send"
RETRY_STATUS = (429, 500, 502, 503, 504)

HTTP_SESSION_FACTORY: Callable[[Any], Any] | None = None


class GoogleApiError(RuntimeError):
    def __init__(self, message: str, status: int | None = None):
        super().__init__(message)
        self.status = status


class GoogleHttp:
    def __init__(self, credentials_provider: Callable[[], Any], *, timeout: float = 60.0, retries: int = 4,
                 sleep: Callable[[float], None] = time.sleep):
        self._provider = credentials_provider
        self._timeout = timeout
        self._retries = retries
        self._sleep = sleep
        self._session: Any = None

    def session(self) -> Any:
        if self._session is None:
            creds = self._provider()
            if HTTP_SESSION_FACTORY is not None:
                self._session = HTTP_SESSION_FACTORY(creds)
            else:
                from google.auth.transport.requests import AuthorizedSession

                self._session = AuthorizedSession(creds)
        return self._session

    def json(self, method: str, url: str, *, params: Any = None, body: Any = None, retry: bool = True) -> dict:
        attempts = self._retries if retry else 0
        for attempt in range(attempts + 1):
            kwargs: dict[str, Any] = {"params": params, "timeout": self._timeout}
            if body is not None:
                kwargs["json"] = body
            resp = self.session().request(method, url, **kwargs)
            if resp.status_code in RETRY_STATUS and attempt < attempts:
                self._sleep(min(2 ** attempt, 30))
                continue
            if resp.status_code >= 400:
                raise GoogleApiError(f"Google API {method} {resp.status_code}: {resp.text[:300]}", resp.status_code)
            return resp.json() if resp.content else {}
        raise GoogleApiError("Google API の再試行が尽きました")  # pragma: no cover


def delegate_provider(settings: Settings, db: Any) -> Callable[[], Any]:
    from app.google_delegate import get_delegate_credentials

    cache: dict[str, Any] = {}

    def provider() -> Any:
        if "c" not in cache:
            cache["c"] = get_delegate_credentials(db, settings)
        return cache["c"]

    return provider


def a1(tab: str, cells: str) -> str:
    return "'" + tab.replace("'", "''") + "'!" + cells


class SheetsApi:
    def __init__(self, http: GoogleHttp, settings: Settings):
        self.http = http
        self.settings = settings

    @classmethod
    def for_settings(cls, settings: Settings, db: Any) -> "SheetsApi":
        return cls(GoogleHttp(delegate_provider(settings, db)), settings)

    def batch_get(self, spreadsheet_id: str, ranges: Sequence[str], render: str = "UNFORMATTED_VALUE") -> list[list]:
        url = f"{SHEETS_BASE}/{urllib.parse.quote(spreadsheet_id)}/values:batchGet"
        params = [("ranges", r) for r in ranges] + [("valueRenderOption", render),
                                                    ("dateTimeRenderOption", "SERIAL_NUMBER")]
        data = self.http.json("GET", url, params=params)
        return [vr.get("values", []) for vr in data.get("valueRanges", [])]

    def sheet_titles(self, spreadsheet_id: str) -> list[str]:
        url = f"{SHEETS_BASE}/{urllib.parse.quote(spreadsheet_id)}"
        data = self.http.json("GET", url, params={"fields": "sheets(properties(title))"})
        return [s["properties"]["title"] for s in data.get("sheets", [])]

    def update_values(self, spreadsheet_id: str, data: list[dict]) -> dict:
        """values.batchUpdate（RAW）。書く直前に安全装置を通す。送り直さない。"""
        sid = safety.assert_writable_spreadsheet(spreadsheet_id, self.settings)
        url = f"{SHEETS_BASE}/{urllib.parse.quote(sid)}/values:batchUpdate"
        return self.http.json("POST", url, body={"valueInputOption": "RAW", "data": data}, retry=False)


class GmailApi:
    def __init__(self, http: GoogleHttp, settings: Settings):
        self.http = http
        self.settings = settings

    @classmethod
    def for_settings(cls, settings: Settings, db: Any) -> "GmailApi":
        return cls(GoogleHttp(delegate_provider(settings, db), timeout=30.0), settings)

    def send_text(self, to: list[str], subject: str, body: str) -> str:
        msg = EmailMessage()
        msg["To"] = ", ".join(to)
        msg["Subject"] = ("【ステージング】" if self.settings.is_staging else "") + subject
        msg.set_content(body, charset="utf-8")
        raw = base64.urlsafe_b64encode(msg.as_bytes()).decode("ascii")
        data = self.http.json("POST", GMAIL_SEND_URL, body={"raw": raw}, retry=False)
        return str(data.get("id", ""))
