"""テストの土台（参照実装の conftest の型）。SQLite（メモリー）に表を作り、FastAPI を https://testserver で動かす。

- TEST_DATABASE_URL を渡すと PostgreSQL で動く（DB 名に test を含まないものは拒む）。
- `client`: TestClient。`web(user)` でその社員の画面のセッション（クッキー＋CSRF）を付けた client を返す。
- `device(user)`: 登録コード → /api/device/register で deviceToken を得て、Bearer の headers を返す。
"""
from __future__ import annotations

import os
import uuid

from cryptography.fernet import Fernet

PROD_SHEET = "1LHO8WMPUx1jKK7siZpxEiJjEhISMkyTpNFOZj5Wy120"
MASTER_SOURCE = "1iu5HoaknlW1W1HheeYv0jqcRq-aY0SyEE2seQd2pHkQ"

TEST_ENV = {
    "APP_ENV": "staging",
    "DATABASE_URL": "sqlite+pysqlite:///:memory:",
    "PUBLIC_ORIGIN": "https://task.lineworks-local.net",
    "GOOGLE_OAUTH_CLIENT_ID": "test-client-id.apps.googleusercontent.com",
    "GOOGLE_OAUTH_CLIENT_SECRET": "test-client-secret",
    "SESSION_SECRET": "test-session-secret-0123456789abcdef0123456789",
    "ALLOWED_DOMAIN": "lineworks-local.info",
    "BOOTSTRAP_ADMINS": "owner@lineworks-local.info",
    "FERNET_KEY": Fernet.generate_key().decode(),
    "DELEGATE_EMAIL": "owner@lineworks-local.info",
    "MASTER_SOURCE_SPREADSHEET_ID": MASTER_SOURCE,
    "PROD_SPREADSHEET_ID": PROD_SHEET,
    "STAGING_SPREADSHEET_ID": "staging-sheet-id",
    "WRITEBACK_UNTIL": "",
    "NIPPO_API_BASE": "https://daily-report.lineworks-local.net",
    "NIPPO_API_TOKEN": "",
    "NIPPO_SUBMIT_ENABLED": "false",
    "ANTHROPIC_API_KEY": "",
}
for _k, _v in TEST_ENV.items():
    os.environ[_k] = _v

from datetime import date  # noqa: E402

import pytest  # noqa: E402
from fastapi.testclient import TestClient  # noqa: E402
from sqlalchemy.orm import Session, sessionmaker  # noqa: E402

from app import models as _models  # noqa: E402,F401
from app.config import Settings, get_settings  # noqa: E402
from app.db import Base, get_db, make_engine  # noqa: E402
from app.main import create_app  # noqa: E402
from app.models import MCalendar, MGyomu, MKoban, User  # noqa: E402
from app.services import ai as _ai  # noqa: E402
from app.services import device_watch as _watch  # noqa: E402
from app.services import google_api as _google  # noqa: E402
from app.services import nippo as _nippo  # noqa: E402
from app.timeutil import now_utc  # noqa: E402


def make_settings(**overrides) -> Settings:
    values = {k.lower(): v for k, v in TEST_ENV.items()}
    values.update(overrides)
    return Settings(_env_file=None, **values)  # type: ignore[call-arg]


@pytest.fixture
def settings_holder():
    return {"s": make_settings()}


@pytest.fixture
def settings(settings_holder) -> Settings:
    return settings_holder["s"]


def _test_database_url() -> str:
    url = os.environ.get("TEST_DATABASE_URL", "").strip()
    if not url:
        return "sqlite+pysqlite:///:memory:"
    dbname = url.rsplit("/", 1)[-1].split("?", 1)[0]
    if "test" not in dbname.lower():
        raise RuntimeError("TEST_DATABASE_URL の DB 名には test を含めてください（表を消すため）")
    return url


@pytest.fixture
def engine():
    eng = make_engine(_test_database_url())
    Base.metadata.drop_all(eng)
    Base.metadata.create_all(eng)
    yield eng
    Base.metadata.drop_all(eng)
    eng.dispose()


@pytest.fixture
def session_factory(engine):
    return sessionmaker(bind=engine, expire_on_commit=False)


@pytest.fixture
def db(session_factory) -> Session:
    s = session_factory()
    yield s
    s.close()


@pytest.fixture(autouse=True)
def _reset_hooks():
    yield
    _nippo.HTTP_POST = None
    _ai.CLIENT_FACTORY = None
    _watch.MAILER_FACTORY = None
    _google.HTTP_SESSION_FACTORY = None


@pytest.fixture
def app(session_factory, settings_holder):
    application = create_app()

    def _db():
        s = session_factory()
        try:
            yield s
        finally:
            s.close()

    application.dependency_overrides[get_db] = _db
    application.dependency_overrides[get_settings] = lambda: settings_holder["s"]
    return application


def new_client(app) -> TestClient:
    return TestClient(app, base_url="https://testserver", follow_redirects=False)


@pytest.fixture
def client(app) -> TestClient:
    return new_client(app)


def make_user(db: Session, name: str = "今泉", email: str = "imaizumi@lineworks.co.jp", worker_code: str = "1038",
              dept: str = "機械設計", report_required: bool = True, **kw) -> User:
    now = now_utc()
    u = User(name=name, email=email, worker_code=worker_code, dept=dept, report_required=report_required,
             is_recipient=kw.pop("is_recipient", True), active=kw.pop("active", True), display_order=kw.pop("order", 0),
             signature_name=kw.pop("signature_name", ""), signature_email=kw.pop("signature_email", ""),
             created_at=now, updated_at=now, **kw)
    db.add(u)
    db.commit()
    return u


@pytest.fixture
def masters(db):
    """工番 2 件・業務 2 件（機械設計）・カレンダー（2026-12 の例）。"""
    db.add_all([
        MKoban(code="LW26041", customer="A社", delivery="", product="搬送装置"),
        MKoban(code="LW26050", customer="B社", delivery="", product="治具"),
        MGyomu(id="g1", no="6423", name="承認図作成", dept="機械設計"),
        MGyomu(id="g2", no="6402", name="設計検討", dept="機械設計"),
        MGyomu(id="g3", no="6402", name="設計検討", dept="電気設計"),
        MCalendar(day=date(2026, 12, 5), kind="出勤土曜", note=""),
        MCalendar(day=date(2026, 12, 3), kind="休日", note=""),
    ])
    db.commit()


def register_device(client: TestClient, db: Session, user: User, outlook: list[str] | None = None) -> str:
    from app import device_auth

    code = device_auth.new_registration_code(db, user, "owner@lineworks-local.info")
    db.commit()
    res = client.post("/api/device/register", json={
        "code": code, "machineName": "PC-01",
        "outlookAccounts": outlook if outlook is not None else [user.email], "appVersion": "1.0.0"})
    assert res.status_code == 200, res.text
    return res.json()["deviceToken"]


def bearer(token: str) -> dict[str, str]:
    return {"Authorization": "Bearer " + token}


def open_web(app, db: Session, user: User) -> tuple[TestClient, str, str]:
    """端末を登録 → ticket → /auth/device でセッションを作る。(client, csrf, deviceToken) を返す。"""
    c = new_client(app)
    token = register_device(c, db, user)
    url = c.post("/api/device/session", headers=bearer(token)).json()["url"]
    path = url.split("task.lineworks-local.net", 1)[1]
    res = c.get(path)
    assert res.status_code == 302, res.text
    csrf = c.get("/api/me").json()["csrf"]
    c.headers["X-TT-CSRF"] = csrf
    return c, csrf, token


@pytest.fixture
def web(app, db):
    return lambda user: open_web(app, db, user)


def idem() -> dict[str, str]:
    return {"Idempotency-Key": str(uuid.uuid4())}
