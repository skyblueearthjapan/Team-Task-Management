"""PC のアプリ用 API（実装仕様 2-1・5 章）: 登録・Bearer の拒否・heartbeat・claim の取り合い・結果・lease 切れ。"""
from __future__ import annotations

import uuid
from datetime import date, timedelta

import pytest
from sqlalchemy import select

from app import device_auth
from app.models import Device, MailEvent, MailJob, RegistrationCode
from app.services import mail_jobs
from app.timeutil import now_utc
from conftest import bearer, make_user, register_device


@pytest.fixture
def owner(db, masters):
    return make_user(db)


def queue(db, user, mode="draft", n=1):
    jobs = []
    for _ in range(n):
        jobs.append(mail_jobs.create_job(db, user, date(2026, 12, 7), mode, ["sato@lineworks.co.jp"], uuid.uuid4()))
        db.commit()
    return jobs


# ===== 登録 =====


def test_register_ok_and_token_hash_only(client, db, owner):
    code = device_auth.new_registration_code(db, owner, "owner@lineworks-local.info")
    db.commit()
    assert len(code) == 8 and not set(code) & set("0O1I")
    res = client.post("/api/device/register", json={"code": code.lower(), "machineName": "PC-01",
                                                    "outlookAccounts": ["Imaizumi@lineworks.co.jp"],
                                                    "appVersion": "1.0.0"})
    assert res.status_code == 200
    body = res.json()
    assert len(body["deviceToken"]) >= 43 and "warning" not in body
    assert body["user"] == {"name": "今泉", "email": "imaizumi@lineworks.co.jp", "dept": "機械設計"}
    device = db.scalars(select(Device)).one()
    assert device.token_hash == device_auth.sha256(body["deviceToken"]) and device.outlook_ok
    assert body["deviceToken"] not in device.token_hash
    # 1 回だけ
    again = client.post("/api/device/register", json={"code": code})
    assert again.status_code == 400 and again.json() == {"error": "code_invalid"}


def test_register_rejects_wrong_and_expired(client, db, owner):
    assert client.post("/api/device/register", json={"code": "ABCD2345"}).json() == {"error": "code_invalid"}
    code = device_auth.new_registration_code(db, owner, "x")
    row = db.scalars(select(RegistrationCode)).one()
    row.expires_at = now_utc() - timedelta(seconds=1)
    db.commit()
    assert client.post("/api/device/register", json={"code": code}).status_code == 400


def test_new_code_invalidates_old(client, db, owner):
    old = device_auth.new_registration_code(db, owner, "x")
    db.commit()
    new = device_auth.new_registration_code(db, owner, "x")
    db.commit()
    assert client.post("/api/device/register", json={"code": old}).status_code == 400
    assert client.post("/api/device/register", json={"code": new}).status_code == 200


def test_register_warns_when_outlook_account_missing(client, db, owner):
    code = device_auth.new_registration_code(db, owner, "x")
    db.commit()
    res = client.post("/api/device/register", json={"code": code, "outlookAccounts": ["other@lineworks.co.jp"]})
    assert res.status_code == 200 and res.json()["warning"] == "outlook_account_missing"


def test_bearer_rejections(client, db, owner):
    for headers in ({}, {"Authorization": "Bearer nope"}, {"Authorization": "Basic abc"}):
        res = client.post("/api/agent/heartbeat", json={}, headers=headers)
        assert res.status_code == 401 and res.json() == {"error": "device_revoked"}
    token = register_device(client, db, owner)
    assert client.post("/api/agent/claim", json={}, headers=bearer(token)).status_code == 204
    for d in db.scalars(select(Device)):
        d.revoked_at = now_utc()
    db.commit()
    assert client.post("/api/agent/claim", json={}, headers=bearer(token)).status_code == 401
    assert client.post("/api/device/session", headers=bearer(token)).status_code == 401


def test_heartbeat(client, db, owner, settings_holder, tmp_path, monkeypatch):
    from app import api_agent
    from conftest import make_settings

    monkeypatch.setattr(api_agent, "INSTALL_DIR", tmp_path)  # version.json が無い → .env の値
    settings_holder["s"] = make_settings(desktop_latest_version="1.0.2", desktop_update_sha256="ab" * 32)
    token = register_device(client, db, owner)
    res = client.post("/api/agent/heartbeat", headers=bearer(token), json={
        "appVersion": "1.0.1", "outlookOk": True, "outlookAccounts": ["imaizumi@lineworks.co.jp"],
        "machineName": "PC-02"})
    assert res.json() == {"ok": True, "pollSeconds": 10, "latestVersion": "1.0.2",
                          "updateUrl": "https://task.lineworks-local.net/install/TeamTask.zip",
                          "updateSha256": "ab" * 32}
    device = db.scalars(select(Device)).one()
    db.refresh(device)
    assert device.app_version == "1.0.1" and device.machine_name == "PC-02" and device.outlook_ok
    client.post("/api/agent/heartbeat", headers=bearer(token), json={"outlookOk": True, "outlookAccounts": []})
    db.refresh(device)
    assert device.outlook_ok is False


def test_heartbeat_reads_version_json(client, db, owner, tmp_path, monkeypatch):
    from app import api_agent

    monkeypatch.setattr(api_agent, "INSTALL_DIR", tmp_path)
    (tmp_path / "version.json").write_text(
        '{"version":"1.2.3","sha256":"' + "cd" * 32 + '","size":123,"url":"/install/TeamTask.zip","signed":true}\n',
        encoding="utf-8")
    token = register_device(client, db, owner)
    res = client.post("/api/agent/heartbeat", headers=bearer(token), json={}).json()
    assert res["latestVersion"] == "1.2.3" and res["updateSha256"] == "cd" * 32
    assert res["updateUrl"] == "https://task.lineworks-local.net/install/TeamTask.zip"
    # 署名の無い包みは配らない（.env の値に戻る。空なら null）
    (tmp_path / "version.json").write_text('{"version":"9.9.9","sha256":"ee","signed":false}', encoding="utf-8")
    res = client.post("/api/agent/heartbeat", headers=bearer(token), json={}).json()
    assert res["latestVersion"] is None and res["updateSha256"] is None


# ===== claim と結果 =====


def test_claim_oldest_own_pending(client, db, owner):
    other = make_user(db, name="佐藤", email="sato@lineworks.co.jp", worker_code="1040")
    queue(db, other)
    first, second = queue(db, owner, n=2)
    token = register_device(client, db, owner)
    res = client.post("/api/agent/claim", json={}, headers=bearer(token))
    assert res.status_code == 200
    job = res.json()["job"]
    assert job["id"] == str(first.id) and job["mode"] == "draft" and job["fromEmail"] == "imaizumi@lineworks.co.jp"
    assert job["leaseSeconds"] == 300 and job["to"] == ["sato@lineworks.co.jp"]
    assert job["subject"] == "【技術部】今泉 業務報告 2026/12/07"
    assert client.post("/api/agent/claim", json={}, headers=bearer(token)).json()["job"]["id"] == str(second.id)
    assert client.post("/api/agent/claim", json={}, headers=bearer(token)).status_code == 204


def test_claim_race_two_devices_get_different_jobs(client, db, owner):
    queue(db, owner, n=1)
    t1 = register_device(client, db, owner)
    t2 = register_device(client, db, owner)
    r1 = client.post("/api/agent/claim", json={}, headers=bearer(t1))
    r2 = client.post("/api/agent/claim", json={}, headers=bearer(t2))
    assert sorted([r1.status_code, r2.status_code]) == [200, 204]
    job = db.scalars(select(MailJob)).one()
    db.refresh(job)
    assert job.status == "claimed" and job.attempts == 1


def test_result_idempotent_and_conflicts(client, db, owner):
    (job,) = queue(db, owner)
    t1 = register_device(client, db, owner)
    t2 = register_device(client, db, owner)
    client.post("/api/agent/claim", json={}, headers=bearer(t1))
    url = f"/api/agent/jobs/{job.id}/result"
    assert client.post(url, json={"status": "drafted"}, headers=bearer(t2)).status_code == 409  # 違う端末
    ok = client.post(url, json={"status": "drafted", "clientMailId": "m-1"}, headers=bearer(t1))
    assert ok.status_code == 200
    assert client.post(url, json={"status": "drafted"}, headers=bearer(t1)).status_code == 200  # 同じ結果の再送
    assert client.post(url, json={"status": "failed", "error": "x"}, headers=bearer(t1)).status_code == 409
    assert client.post(url, json={"status": "bogus"}, headers=bearer(t1)).status_code == 400
    db.refresh(job)
    assert job.status == "drafted" and job.client_mail_id == "m-1" and job.processed_at is not None
    events = [e.event for e in db.scalars(select(MailEvent).where(MailEvent.mail_job_id == job.id))]
    assert events == ["queued", "claimed", "drafted"]


def test_result_for_other_users_job_is_404(client, db, owner):
    other = make_user(db, name="佐藤", email="sato@lineworks.co.jp", worker_code="1040")
    (job,) = queue(db, other)
    token = register_device(client, db, owner)
    assert client.post(f"/api/agent/jobs/{job.id}/result", json={"status": "sent"},
                       headers=bearer(token)).status_code == 404


def test_failed_result_keeps_error(client, db, owner):
    (job,) = queue(db, owner, mode="send")
    token = register_device(client, db, owner)
    client.post("/api/agent/claim", json={}, headers=bearer(token))
    client.post(f"/api/agent/jobs/{job.id}/result", json={"status": "failed", "error": "Outlook が無い"},
                headers=bearer(token))
    db.refresh(job)
    assert job.status == "failed" and job.error == "Outlook が無い"


# ===== lease 切れ =====


def test_lease_sweep_draft_back_send_uncertain(client, db, owner):
    draft, send = queue(db, owner, mode="draft")[0], queue(db, owner, mode="send")[0]
    token = register_device(client, db, owner)
    client.post("/api/agent/claim", json={}, headers=bearer(token))
    client.post("/api/agent/claim", json={}, headers=bearer(token))
    later = now_utc() + timedelta(seconds=301)
    assert mail_jobs.lease_sweep(db, later) == {"requeued": 1, "uncertain": 1}
    db.commit()
    db.refresh(draft)
    db.refresh(send)
    assert draft.status == "pending" and draft.claimed_device_id is None
    assert send.status == "uncertain" and send.error
    # 期限の前なら何もしない
    assert mail_jobs.lease_sweep(db, now_utc()) == {"requeued": 0, "uncertain": 0}


def test_late_result_after_lease_expiry_is_accepted_from_same_device(client, db, owner):
    """lease 切れで uncertain にした後、管理者が決める前に同じ端末から届いた結果は受ける（200）。"""
    sent, failed, other, decided = queue(db, owner, mode="send", n=4)
    t1 = register_device(client, db, owner)
    t2 = register_device(client, db, owner)
    for _ in range(4):
        client.post("/api/agent/claim", json={}, headers=bearer(t1))
    mail_jobs.lease_sweep(db, now_utc() + timedelta(seconds=301))
    decided.status, decided.processed_at = "sent", now_utc()  # 管理者が「送れていた」に決めた
    db.commit()

    res = client.post(f"/api/agent/jobs/{sent.id}/result", json={"status": "sent", "clientMailId": "m"},
                      headers=bearer(t1))
    assert res.status_code == 200 and res.json()["status"] == "sent"
    res = client.post(f"/api/agent/jobs/{failed.id}/result", json={"status": "failed", "error": "x"},
                      headers=bearer(t1))
    assert res.status_code == 200
    # 違う端末からは受けない
    res = client.post(f"/api/agent/jobs/{other.id}/result", json={"status": "sent"}, headers=bearer(t2))
    assert res.status_code == 409 and res.json()["code"] == "other_device"
    # 管理者が決めた後は受けない
    res = client.post(f"/api/agent/jobs/{decided.id}/result", json={"status": "failed"}, headers=bearer(t1))
    assert res.status_code == 409 and res.json() == {"error": "conflict", "code": "already_finished",
                                                     "status": "sent"}
    db.expire_all()
    assert db.get(MailJob, sent.id).status == "sent" and db.get(MailJob, sent.id).error is None
    assert db.get(MailJob, failed.id).status == "failed" and db.get(MailJob, failed.id).error == "x"
    events = [e.event for e in db.scalars(select(MailEvent).where(MailEvent.mail_job_id == sent.id))]
    assert events[-1] == "late_result"
    # 同じ結果の再送は 200 のまま
    assert client.post(f"/api/agent/jobs/{sent.id}/result", json={"status": "sent"},
                       headers=bearer(t1)).status_code == 200


def test_failed_registration_is_audited(client, db, owner):
    from app.models import AuditLog

    res = client.post("/api/device/register", json={"code": "ZZZZZZZZ", "machineName": "PC-X"},
                      headers={"X-Real-IP": "203.0.113.5"})
    assert res.status_code == 400
    row = db.scalars(select(AuditLog).where(AuditLog.action == "device_register_failed")).one()
    assert row.actor == "ip:203.0.113.5" and row.target == "PC-X" and "ZZZZ" not in str(row.detail)


def test_no_session_page_is_401_so_the_desktop_app_reauthenticates(client):
    # nginx は /app/ でセッションが無いとこの頁を返す。PC のアプリは読み込みが 401 のときだけ取り直すので、200 にしない。
    r = client.get("/auth/no-session")
    assert r.status_code == 401
    assert "PC のアプリから開いてください" in r.text
