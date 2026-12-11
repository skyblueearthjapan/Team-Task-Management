"""画面用 API（実装仕様 4 章）: 全パス・認証の拒否・CSRF・版の衝突・提出済みの鍵・冪等。"""
from __future__ import annotations

import uuid
from datetime import date

import pytest
from sqlalchemy import select

from app import api_web
from app.models import MailJob, WorkItem
from conftest import idem, make_user, new_client

TODAY = date(2026, 12, 7)  # 月曜。前の稼働日は 12/5（出勤土曜）


@pytest.fixture(autouse=True)
def fixed_today(monkeypatch):
    monkeypatch.setattr(api_web, "today_jst", lambda: TODAY)


@pytest.fixture
def owner(db, masters):
    return make_user(db, signature_name="今泉 太郎")


@pytest.fixture
def others(db):
    return [make_user(db, name="佐藤", email="sato@lineworks.co.jp", worker_code="1040", order=1),
            make_user(db, name="社長", email="tamura@lineworks.co.jp", worker_code=None, report_required=False,
                      dept="", order=2),
            make_user(db, name="外した人", email="off@lineworks.co.jp", worker_code=None, is_recipient=False),
            make_user(db, name="退職", email="gone@lineworks.co.jp", worker_code="1099", active=False)]


def add(c, **body):
    payload = {"date": "2026-12-07", "section": "today", "detail": "承認図作成", "kouban": "LW26041",
               "hours": None, "hoursLabel": "2時間", "continued": False, "gyomuNo": None}
    if body.get("section") == "prev" and "date" not in body:
        payload["date"] = "2026-12-05"  # prev の行は前の稼働日を送る（画面と同じ）
    payload.update(body)
    return c.post("/api/items", json=payload, headers=idem())


# ===== 認証 =====


def test_web_api_without_session_is_401(client):
    for method, path in [("get", "/api/me"), ("get", "/api/masters"), ("get", "/api/day"),
                         ("get", "/api/history"), ("get", "/api/mail/preview")]:
        res = getattr(client, method)(path)
        assert res.status_code == 401 and res.json() == {"error": "session_required"}, path


def test_write_without_csrf_is_403(web, owner):
    c, csrf, _ = web(owner)
    del c.headers["X-TT-CSRF"]
    assert add(c).status_code == 403
    c.headers["X-TT-CSRF"] = "wrong"
    res = add(c)
    assert res.status_code == 403 and res.json() == {"error": "csrf"}
    c.headers["X-TT-CSRF"] = csrf
    assert add(c).status_code == 201


def test_session_cookie_flags_and_redirect(app, db, owner):
    from conftest import bearer, register_device

    c = new_client(app)
    token = register_device(c, db, owner)
    url = c.post("/api/device/session", headers=bearer(token)).json()["url"]
    assert url.startswith("https://task.lineworks-local.net/auth/device?ticket=")
    res = c.get(url.split(".net", 1)[1])
    assert res.status_code == 302 and res.headers["location"].startswith("/app")
    cookie = res.headers["set-cookie"]
    assert cookie.startswith("tt_session=") and "HttpOnly" in cookie and "Secure" in cookie
    assert "samesite=lax" in cookie.lower() and "Max-Age=2592000" in cookie
    # ticket は 1 回きり
    again = new_client(app).get(url.split(".net", 1)[1])
    assert again.status_code == 403
    assert c.get("/auth/check").status_code == 204
    assert new_client(app).get("/auth/check").status_code == 401


def test_revoked_device_kills_web_session(web, db, owner):
    from app.models import Device

    c, _, _ = web(owner)
    assert c.get("/api/me").status_code == 200
    for d in db.scalars(select(Device)):
        from app.timeutil import now_utc

        d.revoked_at = now_utc()
    db.commit()
    assert c.get("/api/me").status_code == 401


# ===== /api/me・/api/masters =====


def test_me(web, owner):
    c, csrf, _ = web(owner)
    me = c.get("/api/me").json()
    assert me["user"] == {"name": "今泉", "email": "imaizumi@lineworks.co.jp", "dept": "機械設計",
                          "workerCode": "1038", "reportRequired": True}
    assert me["csrf"] == csrf
    assert me["today"] == "2026-12-07" and me["prevWorkingDay"] == "2026-12-05" and me["prevKind"] == "出勤土曜"
    assert me["server"] == {"ok": True}
    assert me["device"]["outlookOk"] is True and me["device"]["outlookEmail"] == "imaizumi@lineworks.co.jp"
    assert me["device"]["lastSeenAt"].endswith("+09:00")


def test_masters(web, owner, others):
    c, _, _ = web(owner)
    m = c.get("/api/masters").json()
    assert {k["code"] for k in m["koban"]} == {"LW26041", "LW26050"}
    assert {g["no"] for g in m["gyomu"]} == {"6423", "6402"} and len(m["gyomu"]) == 2  # 本人の部署だけ
    assert m["recipients"] == [{"name": "佐藤", "email": "sato@lineworks.co.jp"},
                               {"name": "社長", "email": "tamura@lineworks.co.jp"}]


def test_masters_gyomu_empty_without_report(web, db, masters):
    user = make_user(db, name="在庫", email="zaiko@lineworks.co.jp", worker_code="1050", dept="在庫管理",
                     report_required=False)
    c, _, _ = web(user)
    assert c.get("/api/masters").json()["gyomu"] == []


# ===== items =====


def test_create_item_and_day(web, owner):
    c, _, _ = web(owner)
    res = add(c, kouban="ｌｗ２６０４１")
    assert res.status_code == 201, res.text
    item = res.json()
    assert item["kouban"] == "LW26041" and item["customer"] == "A社" and item["product"] == "搬送装置"
    assert item["hours"] == 4 or item["hours"] == 2
    assert item["hoursLabel"] == "2時間" and item["hours"] == 2 and item["rowVersion"] == 1
    assert set(item) == {"id", "date", "section", "position", "kouban", "customer", "product", "detail", "hours",
                         "hoursLabel", "legacyDuration", "continued", "gyomuNo", "gyomuName", "submittedAt",
                         "rowVersion"}
    prev = add(c, section="prev", hoursLabel=None, hours=1.5, gyomuNo="6423", continued=True, kouban="")
    assert prev.status_code == 201 and prev.json()["date"] == "2026-12-05"
    assert prev.json()["gyomuName"] == "承認図作成" and prev.json()["kouban"] is None
    day = c.get("/api/day?date=2026-12-07").json()
    assert day["date"] == "2026-12-07" and day["prevDate"] == "2026-12-05"
    assert [i["detail"] for i in day["today"]] == ["承認図作成"] and len(day["prev"]) == 1
    assert day["prevHours"] == 1.5 and day["submission"] is None and day["mail"] == []
    assert c.get("/api/day").json()["date"] == "2026-12-07"


def test_create_item_validation(web, owner):
    c, _, _ = web(owner)
    res = add(c, detail="", kouban="XX999", hours=0.3, hoursLabel=None, gyomuNo="9999")
    assert res.status_code == 400
    fields = {e["field"] for e in res.json()["errors"]}
    assert fields == {"detail", "kouban", "hours", "gyomuNo"}
    assert all(e["message"] for e in res.json()["errors"])
    assert add(c, detail="あ" * 501).status_code == 400
    assert add(c, hours=24.5, hoursLabel=None).status_code == 400
    assert add(c, hoursLabel="1日").status_code == 400
    assert add(c, section="x").status_code == 400
    assert add(c, hours=None, hoursLabel=None).status_code == 201  # 時間は空でよい
    assert add(c, kouban="（一般作業）").json()["kouban"] is None
    assert add(c, kouban=None).json()["kouban"] is None


def test_create_item_requires_idempotency_key_and_replays(web, owner, db):
    c, _, _ = web(owner)
    body = {"date": "2026-12-07", "section": "today", "detail": "x"}
    assert c.post("/api/items", json=body).status_code == 400
    h = idem()
    a = c.post("/api/items", json=body, headers=h)
    b = c.post("/api/items", json=body, headers=h)
    assert a.status_code == b.status_code == 201 and a.json() == b.json()
    assert len(db.scalars(select(WorkItem)).all()) == 1


def test_patch_conflict_and_submitted_lock(web, owner, db):
    c, _, _ = web(owner)
    item = add(c).json()
    res = c.patch(f"/api/items/{item['id']}", json={"detail": "直した", "rowVersion": 1})
    assert res.status_code == 200 and res.json()["detail"] == "直した" and res.json()["rowVersion"] == 2
    stale = c.patch(f"/api/items/{item['id']}", json={"detail": "古い", "rowVersion": 1})
    assert stale.status_code == 409 and stale.json()["error"] == "conflict"
    assert stale.json()["item"]["detail"] == "直した"
    bad = c.patch(f"/api/items/{item['id']}", json={"hours": 0.7, "hoursLabel": None, "rowVersion": 2})
    assert bad.status_code == 400
    row = db.get(WorkItem, uuid.UUID(item["id"]))
    db.refresh(row)
    assert row.row_version == 2  # 400 は保存しない
    from app.timeutil import now_utc

    row.submitted_at = now_utc()
    db.commit()
    assert c.patch(f"/api/items/{item['id']}", json={"detail": "y", "rowVersion": 2}).status_code == 423
    assert c.delete(f"/api/items/{item['id']}?rowVersion=2").json() == {"error": "submitted"}


def test_delete_is_logical(web, owner, db):
    c, _, _ = web(owner)
    item = add(c).json()
    assert c.delete(f"/api/items/{item['id']}?rowVersion=9").status_code == 409
    assert c.delete(f"/api/items/{item['id']}?rowVersion=1").status_code == 204
    assert c.get("/api/day").json()["today"] == []
    row = db.get(WorkItem, uuid.UUID(item["id"]))
    db.refresh(row)
    assert row.deleted_at is not None


def test_other_users_item_is_404(web, owner, db):
    c, _, _ = web(owner)
    item = add(c).json()
    other = make_user(db, name="佐藤", email="sato@lineworks.co.jp", worker_code="1040")
    c2, _, _ = web(other)
    assert c2.patch(f"/api/items/{item['id']}", json={"detail": "x", "rowVersion": 1}).status_code == 404
    assert c2.delete(f"/api/items/{item['id']}?rowVersion=1").status_code == 404


def test_copy(web, owner):
    c, _, _ = web(owner)
    item = add(c).json()
    res = c.post(f"/api/items/{item['id']}/copy", json={"to": "prev"})
    assert res.status_code == 201
    copied = res.json()
    assert copied["section"] == "prev" and copied["date"] == "2026-12-05" and copied["continued"] is True
    dup = c.post(f"/api/items/{item['id']}/copy", json={"to": "prev"})
    assert dup.status_code == 200 and dup.json() == {"duplicate": True}
    back = c.post(f"/api/items/{copied['id']}/copy", json={"to": "today"})
    assert back.status_code == 200 and back.json() == {"duplicate": True}
    assert c.post(f"/api/items/{item['id']}/copy", json={"to": "x"}).status_code == 400


def test_copy_prev_to_today_keeps_hours_valid(web, owner):
    c, _, _ = web(owner)
    empty = add(c, section="prev", hoursLabel=None, hours=None, detail="時間なし").json()
    long = add(c, section="prev", hoursLabel=None, hours=15, detail="長い作業").json()
    half = add(c, section="prev", hoursLabel=None, hours=4, detail="半日").json()
    got = {}
    for src in (empty, long, half):
        res = c.post(f"/api/items/{src['id']}/copy", json={"to": "today"})
        assert res.status_code == 201
        got[src["detail"]] = res.json()
    assert got["時間なし"]["hours"] == 1 and got["長い作業"]["hours"] == 12 and got["半日"]["hours"] == 4
    assert all(g["hoursLabel"] is None and g["section"] == "today" for g in got.values())
    # 本日 → 本日の札はそのまま（本日の行どうし）
    today = add(c, detail="札あり").json()
    back = c.post(f"/api/items/{today['id']}/copy", json={"to": "prev"}).json()
    assert back["hoursLabel"] is None


# ===== メール =====


def test_mail_preview_and_create(web, owner, others, db):
    c, _, _ = web(owner)
    add(c)
    add(c, section="prev", hoursLabel=None, hours=3, continued=True, detail="バラシ図作成")
    pv = c.get("/api/mail/preview?date=2026-12-07").json()
    assert pv["subject"] == "【技術部】今泉 業務報告 2026/12/07"
    assert pv["from"] == {"email": "imaizumi@lineworks.co.jp"}
    assert [t["email"] for t in pv["to"]] == ["sato@lineworks.co.jp", "tamura@lineworks.co.jp"]
    assert "▼ 12/7 (月) の作業内容" in pv["body"] and "▼ 12/5 (土) の作業報告" in pv["body"]
    assert "   承認図作成（予定工数: 2時間）" in pv["body"] and "   バラシ図作成(3時間)\n" in pv["body"] and "継続中" not in pv["body"]
    assert "　　　　　　　　　今泉 太郎" in pv["body"]

    h = idem()
    res = c.post("/api/mail", json={"date": "2026-12-07", "mode": "draft", "to": ["sato@lineworks.co.jp"]}, headers=h)
    assert res.status_code == 201
    job = res.json()
    assert set(job) == {"id", "date", "mode", "status", "to", "subject", "body", "error", "createdAt", "processedAt",
                        "previousId"}
    assert job["status"] == "pending" and job["to"] == ["sato@lineworks.co.jp"] and job["body"] == pv["body"]
    again = c.post("/api/mail", json={"date": "2026-12-07", "mode": "draft", "to": ["sato@lineworks.co.jp"]},
                   headers=h)
    assert again.status_code == 201 and again.json()["id"] == job["id"]
    assert len(db.scalars(select(MailJob)).all()) == 1
    assert c.get("/api/day").json()["mail"][0]["id"] == job["id"]


def test_mail_rejects_bad_recipients(web, owner, others):
    c, _, _ = web(owner)
    for to in (["off@lineworks.co.jp"], ["gone@lineworks.co.jp"], ["imaizumi@lineworks.co.jp"], [],
               ["evil@example.com"]):
        res = c.post("/api/mail", json={"date": "2026-12-07", "mode": "send", "to": to}, headers=idem())
        assert res.status_code == 400, to
    assert c.post("/api/mail", json={"date": "2026-12-07", "mode": "x", "to": ["sato@lineworks.co.jp"]},
                  headers=idem()).status_code == 400


def test_mail_retry_rebuilds_body(web, owner, others, db):
    c, _, _ = web(owner)
    job = c.post("/api/mail", json={"date": "2026-12-07", "mode": "draft", "to": ["sato@lineworks.co.jp"]},
                 headers=idem()).json()
    assert c.post(f"/api/mail/{job['id']}/retry", headers=idem()).status_code == 409  # pending の間は 409
    row = db.get(MailJob, uuid.UUID(job["id"]))
    row.status = "failed"
    db.commit()
    add(c, detail="後から足した作業")
    res = c.post(f"/api/mail/{job['id']}/retry", headers=idem())
    assert res.status_code == 201
    new = res.json()
    assert new["previousId"] == job["id"] and "後から足した作業" in new["body"] and new["to"] == job["to"]


def test_mail_staging_forces_draft_and_marks_subject(web, owner, others, db, settings_holder):
    from conftest import make_settings

    c, _, _ = web(owner)
    job = c.post("/api/mail", json={"date": "2026-12-07", "mode": "send", "to": ["sato@lineworks.co.jp"]},
                 headers=idem()).json()
    assert job["mode"] == "draft" and job["subject"] == "【ステージング】【技術部】今泉 業務報告 2026/12/07"
    settings_holder["s"] = make_settings(app_env="production", staging_spreadsheet_id="")
    prod_job = c.post("/api/mail", json={"date": "2026-12-07", "mode": "send", "to": ["sato@lineworks.co.jp"]},
                      headers=idem()).json()
    assert prod_job["mode"] == "send" and prod_job["subject"] == "【技術部】今泉 業務報告 2026/12/07"


def test_mail_retry_uses_current_recipients(web, owner, others, db):
    c, _, _ = web(owner)
    job = c.post("/api/mail", json={"date": "2026-12-07", "mode": "draft",
                                    "to": ["sato@lineworks.co.jp", "tamura@lineworks.co.jp"]}, headers=idem()).json()
    row = db.get(MailJob, uuid.UUID(job["id"]))
    row.status = "failed"
    sato = others[0]
    sato.is_recipient = False
    db.commit()
    res = c.post(f"/api/mail/{job['id']}/retry", headers=idem())
    assert res.status_code == 201 and res.json()["to"] == ["tamura@lineworks.co.jp"]
    new = db.get(MailJob, uuid.UUID(res.json()["id"]))
    new.status = "failed"
    others[1].active = False
    db.commit()
    res = c.post(f"/api/mail/{new.id}/retry", headers=idem())
    assert res.status_code == 400 and res.json()["errors"][0]["field"] == "to"


# ===== 日報の提出 =====


def submit_body(item_id, **row):
    r = {"itemId": item_id, "kouban": "LW26041", "gyomuNo": "6423", "hours": 2, "remark": ""}
    r.update(row)
    return {"date": "2026-12-05", "rows": [r]}


def test_submit_staging_is_dry_run_and_locks(web, owner, db):
    c, _, _ = web(owner)
    item = add(c, section="prev", hoursLabel=None, hours=2, gyomuNo="6423").json()
    res = c.post("/api/report/submit", json=submit_body(item["id"]), headers=idem())
    assert res.status_code == 200, res.text
    assert res.json()["status"] == "sent" and res.json()["submittedAt"].endswith("+09:00")
    day = c.get("/api/day").json()
    assert day["submission"]["status"] == "sent"
    assert day["prev"][0]["submittedAt"] is not None
    from app.models import DailySubmission

    sub = db.scalars(select(DailySubmission)).one()
    assert sub.response == {"dryRun": True}
    assert sub.external_ref == f"teamtask:{sub.id}:2026-12-05" and len(sub.external_ref) <= 179
    assert sub.payload["body"]["entries"] == [{"kouban": "LW26041", "gyomuNo": "6423", "hours": 2, "remark": ""}]
    assert sub.payload["body"]["workerCode"] == "1038" and "dateConfirmed" not in sub.payload["body"]
    # 提出済みの行は直せない
    assert c.patch(f"/api/items/{item['id']}", json={"detail": "x", "rowVersion": 2}).status_code == 423
    again = c.post("/api/report/submit", json=submit_body(item["id"]), headers=idem())
    assert again.status_code == 423


def test_submit_validation_and_forbidden(web, owner, db):
    c, _, _ = web(owner)
    item = add(c, section="prev", hoursLabel=None, hours=None).json()
    res = c.post("/api/report/submit", json=submit_body(item["id"], gyomuNo="", hours=None), headers=idem())
    assert res.status_code == 400
    assert {e["field"] for e in res.json()["errors"]} == {"rows[0].gyomuNo", "rows[0].hours"}
    today_item = add(c).json()
    res = c.post("/api/report/submit", json=submit_body(today_item["id"]), headers=idem())
    assert res.status_code == 400
    zaiko = make_user(db, name="在庫", email="zaiko@lineworks.co.jp", worker_code="1050", dept="在庫管理",
                      report_required=False)
    c2, _, _ = web(zaiko)
    assert c2.post("/api/report/submit", json=submit_body(item["id"]), headers=idem()).status_code == 403


# ===== AI =====


def test_ai_disabled_is_503(web, owner):
    c, _, _ = web(owner)
    res = c.post("/api/ai/parse", json={"text": "今日は承認図", "section": "today"})
    assert res.status_code == 503 and res.json() == {"error": "ai_disabled"}


# ===== これまでの記録 =====


def test_history(web, owner, db):
    c, _, _ = web(owner)
    add(c)
    add(c, section="prev", hoursLabel=None, hours=1, gyomuNo="6423")
    item = WorkItem(user_id=owner.id, report_date=date(2026, 12, 1), section="today", position=1, detail="古い",
                    created_at=api_web.now_utc(), updated_at=api_web.now_utc())
    db.add(item)
    db.commit()
    res = c.get("/api/history?limit=3").json()
    assert [d["date"] for d in res["days"]] == ["2026-12-07", "2026-12-05", "2026-12-04"]  # 12/6 日曜は出ない
    first = res["days"][0]
    assert first == {"date": "2026-12-07", "kind": None, "todayCount": 1, "prevCount": 1, "submitted": False,
                     "mailStatus": None}
    assert res["days"][1]["kind"] == "出勤土曜"
    assert res["nextBefore"] == "2026-12-04"
    more = c.get("/api/history?before=2026-12-04&limit=14").json()
    assert [d["date"] for d in more["days"]] == ["2026-12-02", "2026-12-01"]  # 12/3 は休日
    assert more["nextBefore"] is None


def test_day_gap_days(web, owner):
    c, _, _ = web(owner)
    day = c.get("/api/day?date=2026-12-07").json()
    assert day["prevKind"] == "出勤土曜" and day["gapDays"] == [{"date": "2026-12-06", "kind": "週末"}]
    day = c.get("/api/day?date=2026-12-04").json()  # 12/3 は休日 → 前の稼働日は 12/2
    assert day["prevDate"] == "2026-12-02" and day["prevKind"] == "休日"
    assert day["gapDays"] == [{"date": "2026-12-03", "kind": "休日"}]
    assert c.get("/api/day?date=2026-12-02").json()["gapDays"] == []


def test_previous_days_today_rows_become_prev_report_once(web, owner, db):
    # GAS 版と同じく、前の稼働日の「本日の作業」が今日の画面の「前日の報告」に出る（業務も一緒に。提出に使う）。
    from decimal import Decimal

    from app.models import WorkItem
    from app.timeutil import now_utc
    c, _, _ = web(owner)
    now = now_utc()
    prev = date(2026, 12, 5)
    db.add(WorkItem(user_id=owner.id, report_date=prev, section="today", position=1, kouban="LW26041",
                    customer="A社", product="搬送装置", detail="承認図作成", hours=Decimal("2"),
                    hours_label="2時間", continued=False, gyomu_no="6423", row_version=1,
                    created_at=now, updated_at=now))
    db.add(WorkItem(user_id=owner.id, report_date=prev, section="today", position=2, kouban=None,
                    detail="打合せ", hours=Decimal("1"), continued=False, row_version=1,
                    created_at=now, updated_at=now, deleted_at=now))
    db.commit()
    day = c.get("/api/day").json()
    assert [(r["kouban"], r["gyomuNo"], r["hours"], r["continued"], r["detail"]) for r in day["prev"]] == \
        [("LW26041", "6423", 2, True, "承認図作成")]                      # 消した行は写さない
    assert day["prevHours"] == 2
    assert len(c.get("/api/day").json()["prev"]) == 1                      # 開き直しても増えない
    rid = day["prev"][0]["id"]
    assert c.delete(f"/api/items/{rid}?rowVersion=1").status_code == 204
    assert c.get("/api/day").json()["prev"] == []                          # 消したら戻らない
    assert c.get("/api/day?date=2026-12-08").json()["prev"] == []          # 今日でない日は写さない


def test_submit_today_rows_then_carry_keeps_them_submitted(web, owner, db, monkeypatch):
    # 2026-12-10 オーナー決定（案 A）: 当日の分を帰る前に出せる。翌日に前日の報告へ写った行は提出済みのまま（二重に送らない）
    c, _, _ = web(owner)
    item = add(c, gyomuNo="6423").json()
    body = {"date": "2026-12-07", "section": "today",
            "rows": [{"itemId": item["id"], "kouban": "LW26041", "gyomuNo": "6423", "hours": 1, "remark": ""}]}
    # 前日の報告として出すと断る（欄が違う）
    assert c.post("/api/report/submit", json={**body, "section": "prev"}, headers=idem()).status_code == 400
    # 今日でない日の当日の分は断る
    assert c.post("/api/report/submit", json={**body, "date": "2026-12-05"}, headers=idem()).status_code == 400
    assert c.post("/api/report/submit", json={**body, "section": "x"}, headers=idem()).status_code == 400
    res = c.post("/api/report/submit", json=body, headers=idem())
    assert res.status_code == 200 and res.json()["status"] == "sent", res.text
    day = c.get("/api/day").json()
    assert day["todaySubmission"]["status"] == "sent"
    assert day["today"][0]["submittedAt"] is not None
    assert c.patch(f"/api/items/{item['id']}", json={"detail": "x", "rowVersion": 2}).status_code == 423
    assert c.post("/api/report/submit", json=body, headers=idem()).status_code == 423
    # 次の稼働日に開く: 前日の報告に写り、提出済みで鍵がかかったまま
    monkeypatch.setattr(api_web, "today_jst", lambda: date(2026, 12, 8))
    day2 = c.get("/api/day?date=2026-12-08").json()
    assert day2["prevDate"] == "2026-12-07"
    assert len(day2["prev"]) == 1 and day2["prev"][0]["submittedAt"] is not None
    assert day2["submission"]["status"] == "sent"
    pid = day2["prev"][0]["id"]
    assert c.patch(f"/api/items/{pid}", json={"hours": 3, "rowVersion": 1}).status_code == 423
    assert c.delete(f"/api/items/{pid}?rowVersion=1").status_code == 423
    again = {"date": "2026-12-07", "rows": [{"itemId": pid, "kouban": "LW26041", "gyomuNo": "6423", "hours": 1}]}
    assert c.post("/api/report/submit", json=again, headers=idem()).status_code == 423


def test_client_name_is_delivery_destination(web, owner, db):
    # 2026-12-11 オーナー決定: 画面・メールの客先名は納入先（空なら受注先）
    from app.models import MKoban
    db.add(MKoban(code="TS26179", customer="受注の会社", delivery="納入の会社", product="装置"))
    db.commit()
    c, _, _ = web(owner)
    item = add(c, kouban="TS26179").json()
    assert item["customer"] == "納入の会社"
    k = next(m for m in c.get("/api/masters").json()["koban"] if m["code"] == "TS26179")
    assert k["customer"] == "納入の会社" and k["orderer"] == "受注の会社"
    lw = next(m for m in c.get("/api/masters").json()["koban"] if m["code"] == "LW26041")
    assert lw["customer"] == "A社"  # 納入先が空なら受注先
    assert "TS26179 納入の会社 装置" in c.get("/api/mail/preview").json()["body"]
