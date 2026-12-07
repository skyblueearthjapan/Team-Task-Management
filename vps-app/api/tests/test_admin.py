"""管理画面（実装仕様 10 章）: 入口の拒否・登録コードの発行・送れたか分からないメールの決定・端末の停止。
Google のログインはテストでは通らないので、セッションを直に作る。"""
from __future__ import annotations

import re
import uuid
from datetime import date, timedelta

import pytest
from fastapi import Response
from sqlalchemy import select

from app import auth
from app.models import DailySubmission, Device, MailJob, RegistrationCode, User, WorkItem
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
    make_user(db, name="佐藤", email="sato@lineworks.co.jp", worker_code="1040")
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
    # ステージングでは下書きにし、件名に【ステージング】を付ける
    assert new.mode == "draft" and new.subject.startswith("【ステージング】")


def test_resolve_resend_skips_recipients_no_longer_allowed(admin, db):
    user = make_user(db)
    make_user(db, name="佐藤", email="sato@lineworks.co.jp", worker_code="1040")
    make_user(db, name="退職", email="gone@lineworks.co.jp", worker_code="1099", active=False)
    make_user(db, name="外した", email="off@lineworks.co.jp", worker_code=None, is_recipient=False)
    job = mail_jobs.create_job(db, user, date(2026, 12, 7), "send",
                               ["sato@lineworks.co.jp", "gone@lineworks.co.jp", "off@lineworks.co.jp"], uuid.uuid4())
    only_gone = mail_jobs.create_job(db, user, date(2026, 12, 7), "send", ["gone@lineworks.co.jp"], uuid.uuid4())
    job.status = only_gone.status = "uncertain"
    db.commit()
    token = csrf_of(admin.get("/admin/mail").text)
    admin.post(f"/admin/mail/{job.id}/resolve", data={"csrf": token, "outcome": "resend"})
    admin.post(f"/admin/mail/{only_gone.id}/resolve", data={"csrf": token, "outcome": "resend"})
    db.expire_all()
    new = db.scalars(select(MailJob).where(MailJob.previous_id == job.id)).one()
    assert new.to_addresses == ["sato@lineworks.co.jp"]
    assert db.scalars(select(MailJob).where(MailJob.previous_id == only_gone.id)).first() is None
    assert db.get(MailJob, only_gone.id).status == "failed"


def test_save_user_rejects_bad_email(admin, db):
    token = csrf_of(admin.get("/admin/users").text)
    for bad in ("a@b.jp;c@d.jp", "a b@c.jp", "<a@b.jp>", "a@b.jp,c@d.jp", 'a"@b.jp', "noat"):
        res = admin.post("/admin/users", data={"csrf": token, "name": "x", "email": bad, "display_order": "1"})
        assert res.status_code == 400, bad
    assert db.scalars(select(User)).first() is None
    res = admin.post("/admin/users", data={"csrf": token, "name": "x", "email": "New@Lineworks.co.jp",
                                           "signature_email": "bad;x@y.jp"})
    assert res.status_code == 400
    res = admin.post("/admin/users", data={"csrf": token, "name": "x", "email": "New@Lineworks.co.jp"})
    assert res.status_code == 303
    assert db.scalars(select(User)).one().email == "new@lineworks.co.jp"


def test_issue_code_expires_in_72_hours(admin, db):
    user = make_user(db)
    token = csrf_of(admin.get("/admin/users").text)
    before = now_utc()
    assert admin.post(f"/admin/users/{user.id}/code", data={"csrf": token}).status_code == 200
    row = db.scalars(select(RegistrationCode)).one()
    assert timedelta(hours=71, minutes=59) < row.expires_at - before <= timedelta(hours=72, minutes=1)


# ===== 日報の提出の再送 =====


def _failed_sub(db, user, response, n=1):
    from app.services import nippo

    now = now_utc()
    items = [WorkItem(user_id=user.id, report_date=date(2026, 12, 5), section="prev", position=i, detail=f"作業{i}",
                      kouban="LW26041", gyomu_no="6423", hours=1, created_at=now, updated_at=now) for i in range(n)]
    db.add_all(items)
    db.flush()
    sid = uuid.uuid4()
    ref = nippo.build_external_ref(sid, "2026-12-05")
    sub = DailySubmission(id=sid, user_id=user.id, work_date=date(2026, 12, 5), external_ref=ref,
                          idempotency_key=uuid.uuid4(), status="failed", attempts=1, created_at=now,
                          response=response, last_error="x",
                          payload={"body": {"externalRef": ref, "workDate": "2026-12-05", "workerCode": "1038",
                                            "entries": [{"kouban": "LW26041", "gyomuNo": "6423", "hours": 1,
                                                         "remark": ""}] * n},
                                   "itemIds": [str(i.id) for i in items]})
    db.add(sub)
    for i in items:
        i.submission_id = sid
    db.commit()
    return sub, items


def test_submission_resend_refusals_and_ok(admin, db):
    user = make_user(db)
    token = csrf_of(admin.get("/admin/users").text)
    # 400 で失敗した提出: ボタンを出さず、送っても断る
    bad, _ = _failed_sub(db, user, {"status": 400, "errors": []})
    page = admin.get("/admin/submissions").text
    assert f"/admin/submissions/{bad.id}/retry" not in page
    res = admin.post(f"/admin/submissions/{bad.id}/retry", data={"csrf": token})
    assert res.status_code == 200 and "再送できません" in res.text
    # 社員がやり直した別の提出に入っている行
    moved, items = _failed_sub(db, user, {"status": 503})
    items[0].submission_id = uuid.uuid4()
    db.commit()
    res = admin.post(f"/admin/submissions/{moved.id}/retry", data={"csrf": token})
    assert "別の提出" in res.text
    # 提出済みの行
    done, items = _failed_sub(db, user, {"status": 503})
    items[0].submitted_at = now_utc()
    db.commit()
    assert "提出済み" in admin.post(f"/admin/submissions/{done.id}/retry", data={"csrf": token}).text
    db.expire_all()
    assert {db.get(DailySubmission, s.id).status for s in (bad, moved, done)} == {"failed"}
    # 送れなかっただけの提出は再送できる（ステージングは dryRun で sent）
    ok, items = _failed_sub(db, user, {"status": 503})
    assert admin.post(f"/admin/submissions/{ok.id}/retry", data={"csrf": token}).status_code == 303
    db.expire_all()
    assert db.get(DailySubmission, ok.id).status == "sent" and db.get(WorkItem, items[0].id).submitted_at


def test_revoke_device(admin, db):
    user = make_user(db)
    d = Device(user_id=user.id, token_hash="h" * 64, machine_name="PC-01", created_at=now_utc())
    db.add(d)
    db.commit()
    token = csrf_of(admin.get("/admin/devices").text)
    assert admin.post(f"/admin/devices/{d.id}/revoke", data={"csrf": token}).status_code == 303
    db.expire_all()
    assert db.get(Device, d.id).revoked_at is not None
