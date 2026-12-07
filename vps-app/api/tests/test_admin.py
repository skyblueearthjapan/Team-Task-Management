"""管理画面（実装仕様 10 章）: 入口の拒否・登録コードの発行・送れたか分からないメールの決定・端末の停止。
Google のログインはテストでは通らないので、セッションを直に作る。"""
from __future__ import annotations

import re
import uuid
from datetime import date

import pytest
from fastapi import Response
from sqlalchemy import select

from app import auth
from app.models import Device, MailJob, RegistrationCode
from app.services import mail_jobs
from app.timeutil import now_utc
from conftest import make_user, new_client


def login(app, db, settings, email):
    res = Response()
    auth.create_session(db, res, email, settings)
    cookie = res.headers["set-cookie"].split(";", 1)[0]
    name, value = cookie.split("=", 1)
    c = new_client(app)
    c.cookies.set(name, value)
    return c


def csrf_of(page: str) -> str:
    m = re.search(r'name="csrf" value="([^"]+)"', page)
    assert m, "csrf がフォームにありません"
    return m.group(1)


@pytest.fixture
def admin(app, db, settings):
    return login(app, db, settings, "owner@lineworks-local.info")


def test_entry_rejections(app, db, settings, client):
    res = client.get("/admin")
    assert res.status_code == 302 and res.headers["location"].startswith("/auth/login")
    other = login(app, db, settings, "someone@lineworks-local.info")
    assert other.get("/admin").status_code == 403
    assert other.get("/admin/users").status_code == 403


def test_pages_render(admin, db):
    make_user(db)
    for path in ("/admin", "/admin/users", "/admin/devices", "/admin/mail", "/admin/submissions"):
        res = admin.get(path)
        assert res.status_code == 200, path
        assert "text/html" in res.headers["content-type"]


def test_issue_code_needs_csrf_and_origin(admin, db):
    user = make_user(db)
    page = admin.get("/admin/users").text
    token = csrf_of(page)
    assert admin.post(f"/admin/users/{user.id}/code", data={"csrf": "x"}).status_code == 403
    bad_origin = admin.post(f"/admin/users/{user.id}/code", data={"csrf": token},
                            headers={"Origin": "https://evil.example"})
    assert bad_origin.status_code == 403
    res = admin.post(f"/admin/users/{user.id}/code", data={"csrf": token})
    assert res.status_code == 200
    code = re.search(r"\b([A-Z2-9]{8})\b", res.text).group(1)
    row = db.scalars(select(RegistrationCode)).one()
    assert row.code_hash != code and len(row.code_hash) == 64  # 平文は残さない


def test_resolve_uncertain_mail(admin, db):
    user = make_user(db)
    sent = mail_jobs.create_job(db, user, date(2026, 12, 7), "send", ["sato@lineworks.co.jp"], uuid.uuid4())
    again = mail_jobs.create_job(db, user, date(2026, 12, 7), "send", ["sato@lineworks.co.jp"], uuid.uuid4())
    sent.status = again.status = "uncertain"
    db.commit()
    token = csrf_of(admin.get("/admin/mail").text)
    assert admin.post(f"/admin/mail/{sent.id}/resolve", data={"csrf": token, "outcome": "sent"}).status_code == 303
    assert admin.post(f"/admin/mail/{again.id}/resolve",
                      data={"csrf": token, "outcome": "resend"}).status_code == 303
    db.expire_all()
    assert db.get(MailJob, sent.id).status == "sent"
    assert db.get(MailJob, again.id).status == "failed"
    new = db.scalars(select(MailJob).where(MailJob.previous_id == again.id)).one()
    assert new.status == "pending"


def test_revoke_device(admin, db):
    user = make_user(db)
    d = Device(user_id=user.id, token_hash="h" * 64, machine_name="PC-01", created_at=now_utc())
    db.add(d)
    db.commit()
    token = csrf_of(admin.get("/admin/devices").text)
    assert admin.post(f"/admin/devices/{d.id}/revoke", data={"csrf": token}).status_code == 303
    db.expire_all()
    assert db.get(Device, d.id).revoked_at is not None
