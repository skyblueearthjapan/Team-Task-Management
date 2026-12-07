"""日報の提出（実装仕様 8 章）。作業日報アプリの受け口の文書（sagyo-nippo-app/docs/integration-api-teamtask.md）の
本文・答えの例で、送る形・答えの扱いを確かめる。"""
from __future__ import annotations

import uuid
from datetime import date, timedelta

import httpx
import pytest
from sqlalchemy import select

from app.models import DailySubmission, MGyomu, WorkItem
from app.services import nippo
from app.timeutil import now_utc
from conftest import make_settings, make_user

TOKEN = "t" * 40


def prod(**kw):
    values = {"app_env": "production", "nippo_submit_enabled": True, "nippo_api_token": TOKEN}
    values.update(kw)
    return make_settings(**values)


class FakeResp:
    def __init__(self, status: int, body):
        self.status_code = status
        self._body = body

    def json(self):
        if isinstance(self._body, Exception):
            raise self._body
        return self._body


class Recorder:
    def __init__(self, *answers):
        self.answers = list(answers)
        self.calls = []

    def __call__(self, url, json, headers, timeout):
        self.calls.append({"url": url, "json": json, "headers": headers, "timeout": timeout})
        a = self.answers.pop(0)
        if isinstance(a, Exception):
            raise a
        return a


@pytest.fixture
def owner(db, masters):
    return make_user(db)


def make_sub(db, user, entries, n_items=None):
    now = now_utc()
    items = []
    for i in range(n_items or len(entries)):
        it = WorkItem(user_id=user.id, report_date=date(2026, 12, 2), section="prev", position=i + 1,
                      detail=f"作業{i}", created_at=now, updated_at=now)
        db.add(it)
        items.append(it)
    db.flush()
    sid = uuid.uuid4()
    ref = nippo.build_external_ref(sid, "2026-12-02")
    sub = DailySubmission(id=sid, user_id=user.id, work_date=date(2026, 12, 2), external_ref=ref,
                          idempotency_key=uuid.uuid4(), status="pending", attempts=0, created_at=now,
                          payload={"body": {"externalRef": ref, "workDate": "2026-12-02", "workerCode": "1006",
                                            "entries": entries},
                                   "itemIds": [str(i.id) for i in items]})
    db.add(sub)
    db.commit()
    return sub, items


DOC_ENTRIES = [{"kouban": "LW26041", "gyomuNo": "6423", "hours": 1.5, "remark": ""}]


def test_documented_request_and_200(db, owner):
    sub, items = make_sub(db, owner, DOC_ENTRIES)
    rec = Recorder(FakeResp(200, {"ok": True, "submissionId": "S-1", "entryIds": ["E-1"]}))
    nippo.HTTP_POST = rec
    nippo.send_once(db, sub, prod())
    db.commit()
    call = rec.calls[0]
    assert call["url"] == "https://daily-report.lineworks-local.net/api/integrations/submissions"
    assert call["headers"]["Authorization"] == "Bearer " + TOKEN
    assert call["headers"]["Content-Type"] == "application/json"
    assert str(uuid.UUID(call["headers"]["X-Idempotency-Key"])) == str(sub.idempotency_key)
    assert call["timeout"] == 10.0
    assert set(call["json"]) == {"externalRef", "workDate", "workerCode", "entries"}
    assert call["json"]["externalRef"].startswith("teamtask:") and call["json"]["externalRef"].endswith(":2026-12-02")
    assert len(call["json"]["externalRef"]) <= 179
    assert call["json"]["entries"] == DOC_ENTRIES and "gyomuId" not in call["json"]["entries"][0]
    assert sub.status == "sent" and sub.response["submissionId"] == "S-1"
    db.refresh(items[0])
    assert items[0].submitted_at is not None and items[0].submission_id == sub.id


def test_documented_400_maps_entry_to_row(db, owner):
    sub, items = make_sub(db, owner, DOC_ENTRIES * 2)
    nippo.HTTP_POST = Recorder(FakeResp(400, {"ok": False, "errors": [
        {"field": "hours", "entry": "1", "message": "時間が正しくありません。"}]}))
    nippo.send_once(db, sub, prod())
    db.commit()
    assert sub.status == "failed"
    assert sub.response["errors"] == [{"itemId": str(items[1].id), "entry": "1", "field": "hours",
                                       "message": "時間が正しくありません。"}]
    assert "時間が正しくありません" in sub.last_error
    db.refresh(items[1])
    assert items[1].submitted_at is None  # 鍵は外したまま


def test_ambiguous_gyomu_no_resends_with_gyomu_id_only(db, owner):
    sub, _ = make_sub(db, owner, DOC_ENTRIES)
    rec = Recorder(
        FakeResp(400, {"ok": False, "errors": [{"field": "gyomuNo", "entry": "0",
                                                "message": "この業務NO に当たる業務が 2 つ以上あります。gyomuId で送ってください。"}]}),
        FakeResp(200, {"ok": True, "submissionId": "S-2", "entryIds": ["E"]}),
    )
    nippo.HTTP_POST = rec
    first_key = sub.idempotency_key
    nippo.send_once(db, sub, prod())
    db.commit()
    assert sub.status == "sent"
    second = rec.calls[1]["json"]["entries"][0]
    assert second == {"kouban": "LW26041", "gyomuId": "g1", "hours": 1.5, "remark": ""}  # 両方は送らない
    assert rec.calls[1]["json"]["externalRef"] == rec.calls[0]["json"]["externalRef"]
    assert rec.calls[1]["headers"]["X-Idempotency-Key"] != str(first_key)


def test_gyomu_no_not_resolvable_locally_fails(db, owner):
    db.add(MGyomu(id="g9", no="6423", name="重複", dept="機械設計"))
    db.commit()
    sub, _ = make_sub(db, owner, DOC_ENTRIES)
    nippo.HTTP_POST = Recorder(FakeResp(400, {"ok": False, "errors": [
        {"field": "gyomuNo", "entry": "0", "message": "この業務NO は、この作業員の業務にありません。"}]}))
    nippo.send_once(db, sub, prod())
    assert sub.status == "failed"


@pytest.mark.parametrize("answer", [
    FakeResp(404, {}), FakeResp(409, {"ok": False}), FakeResp(500, ValueError("html")), FakeResp(401, {}),
    httpx.ReadTimeout("slow"), httpx.ConnectError("down"),
])
def test_not_ready_or_transient_keeps_pending(db, owner, answer):
    sub, items = make_sub(db, owner, DOC_ENTRIES)
    nippo.HTTP_POST = Recorder(answer)
    before = now_utc()
    nippo.send_once(db, sub, prod())
    assert sub.status == "pending" and sub.attempts == 1 and sub.last_error
    assert before + timedelta(seconds=55) <= sub.next_attempt_at <= now_utc() + timedelta(minutes=1, seconds=5)
    assert items[0].submitted_at is None


def test_external_ref_taken_fails(db, owner):
    sub, _ = make_sub(db, owner, DOC_ENTRIES)
    nippo.HTTP_POST = Recorder(FakeResp(409, {"ok": False, "error": "external_ref_taken"}))
    nippo.send_once(db, sub, prod())
    assert sub.status == "failed" and "409" in sub.last_error


def test_duplicate_external_ref_returns_first_result(db, owner):
    """同じ externalRef を 2 回送ると、受け口は検査をせずに最初の 200 を返す（二重にならない）。"""
    sub, _ = make_sub(db, owner, DOC_ENTRIES)
    first = {"ok": True, "submissionId": "S-1", "entryIds": ["E-1"]}
    rec = Recorder(FakeResp(200, first))
    nippo.HTTP_POST = rec
    nippo.send_once(db, sub, prod())
    assert sub.status == "sent" and sub.response == first


def test_retry_schedule_1_5_15_60(db, owner):
    assert [nippo.next_delay(n).total_seconds() / 60 for n in (1, 2, 3, 4, 5, 9)] == [1, 5, 15, 60, 60, 60]
    sub, _ = make_sub(db, owner, DOC_ENTRIES)
    nippo.HTTP_POST = Recorder(FakeResp(503, {}), FakeResp(200, {"ok": True}))
    s = prod()
    nippo.send_once(db, sub, s)
    db.commit()
    # 時刻が来る前は送らない
    assert nippo.retry_due(db, now_utc(), s) == {"sent": 0, "failed": 0, "pending": 0}
    assert nippo.retry_due(db, now_utc() + timedelta(minutes=2), s) == {"sent": 1, "failed": 0, "pending": 0}


def test_staging_never_sends(db, owner):
    sub, items = make_sub(db, owner, DOC_ENTRIES)
    rec = Recorder()
    nippo.HTTP_POST = rec
    nippo.send_once(db, sub, make_settings(nippo_submit_enabled=False))
    assert rec.calls == [] and sub.status == "sent" and sub.response == {"dryRun": True}


def test_production_disabled_waits(db, owner):
    sub, _ = make_sub(db, owner, DOC_ENTRIES)
    rec = Recorder()
    nippo.HTTP_POST = rec
    nippo.send_once(db, sub, prod(nippo_submit_enabled=False))
    assert rec.calls == [] and sub.status == "pending" and "NIPPO_SUBMIT_ENABLED" in sub.last_error


def test_submit_api_production_failed_returns_row_errors(web, owner, db, settings_holder, monkeypatch):
    from app import api_web

    monkeypatch.setattr(api_web, "today_jst", lambda: date(2026, 12, 7))
    settings_holder["s"] = prod()
    c, _, _ = web(owner)
    item = c.post("/api/items", json={"date": "2026-12-05", "section": "prev", "detail": "x", "hours": 1,
                                      "gyomuNo": "6423"}, headers={"Idempotency-Key": str(uuid.uuid4())}).json()
    nippo.HTTP_POST = Recorder(FakeResp(400, {"ok": False, "errors": [
        {"field": "kouban", "entry": "0", "message": "工番が正しくありません。"}]}))
    res = c.post("/api/report/submit", headers={"Idempotency-Key": str(uuid.uuid4())},
                 json={"date": "2026-12-05", "rows": [{"itemId": item["id"], "kouban": "LW26041", "gyomuNo": "6423",
                                                       "hours": 1, "remark": ""}]})
    assert res.status_code == 200
    body = res.json()
    assert body["status"] == "failed" and body["submittedAt"] is None and "工番" in body["error"]
    assert body["rowErrors"][0]["itemId"] == item["id"]
    # 鍵は外したまま: 直せる
    assert c.patch(f"/api/items/{item['id']}", json={"detail": "直す", "rowVersion": 1}).status_code == 200
    assert db.scalars(select(DailySubmission)).one().status == "failed"


def test_pending_submission_locks_rows_until_failed(web, owner, db, settings_holder, monkeypatch):
    """送っている途中（pending）の行は直せない（423）。failed になれば外れる。"""
    from app import api_web

    monkeypatch.setattr(api_web, "today_jst", lambda: date(2026, 12, 7))
    settings_holder["s"] = prod()
    c, _, _ = web(owner)
    item = c.post("/api/items", json={"date": "2026-12-05", "section": "prev", "detail": "x", "hours": 1,
                                      "gyomuNo": "6423"}, headers={"Idempotency-Key": str(uuid.uuid4())}).json()
    nippo.HTTP_POST = Recorder(FakeResp(503, {}))
    body = {"date": "2026-12-05", "rows": [{"itemId": item["id"], "kouban": "LW26041", "gyomuNo": "6423", "hours": 1}]}
    res = c.post("/api/report/submit", headers={"Idempotency-Key": str(uuid.uuid4())}, json=body)
    assert res.json()["status"] == "pending" and res.json()["error"]
    assert c.patch(f"/api/items/{item['id']}", json={"detail": "y", "rowVersion": 1}).status_code == 423
    assert c.delete(f"/api/items/{item['id']}?rowVersion=1").status_code == 423
    again = c.post("/api/report/submit", headers={"Idempotency-Key": str(uuid.uuid4())}, json=body)
    assert again.status_code == 423
    sub = db.scalars(select(DailySubmission)).one()
    sub.status = "failed"
    db.commit()
    assert c.patch(f"/api/items/{item['id']}", json={"detail": "y", "rowVersion": 1}).status_code == 200


def _prod_web(web, owner, settings_holder, monkeypatch):
    from app import api_web

    monkeypatch.setattr(api_web, "today_jst", lambda: date(2026, 12, 7))
    settings_holder["s"] = prod()
    c, _, _ = web(owner)

    def add(**kw):
        body = {"date": "2026-12-05", "section": "prev", "detail": "x", "hours": 1, "gyomuNo": "6423",
                "kouban": "LW26041"}
        body.update(kw)
        return c.post("/api/items", json=body, headers={"Idempotency-Key": str(uuid.uuid4())}).json()

    return c, add


def _submit(c, rows):
    return c.post("/api/report/submit", headers={"Idempotency-Key": str(uuid.uuid4())},
                  json={"date": "2026-12-05", "rows": rows})


def test_submit_rejects_rows_without_kouban_and_duplicates(web, owner, db, settings_holder, monkeypatch):
    c, add = _prod_web(web, owner, settings_holder, monkeypatch)
    nippo.HTTP_POST = Recorder()
    general = add(kouban="")
    res = _submit(c, [{"itemId": general["id"], "gyomuNo": "6423", "hours": 1}])
    assert res.status_code == 400
    (err,) = res.json()["errors"]
    assert err["field"] == "rows[0].kouban" and "工番" in err["message"]
    item = add()
    row = {"itemId": item["id"], "gyomuNo": "6423", "hours": 1}
    res = _submit(c, [row, dict(row)])
    assert res.status_code == 400 and res.json()["errors"][0]["field"] == "rows[1].itemId"
    assert nippo.HTTP_POST.calls == [] and db.scalars(select(DailySubmission)).first() is None


def test_submit_normalizes_remark(web, owner, db, settings_holder, monkeypatch):
    c, add = _prod_web(web, owner, settings_holder, monkeypatch)
    rec = Recorder(FakeResp(200, {"ok": True, "submissionId": "s", "entryIds": ["e"]}))
    nippo.HTTP_POST = rec
    item = add()
    remark = "1行目\r\n2行目\n3 x\x00y\tz" + "あ" * 2000
    res = _submit(c, [{"itemId": item["id"], "gyomuNo": "6423", "hours": 1, "remark": remark}])
    assert res.json()["status"] == "sent"
    sent = rec.calls[0]["json"]["entries"][0]["remark"]
    assert sent.startswith("1行目  2行目 3 x y\tz") and len(sent) == nippo.REMARK_MAX
    assert "\n" not in sent and "\r" not in sent and "\x00" not in sent


def test_submit_holds_worker_and_second_concurrent_submit_fails(web, owner, db, settings_holder, monkeypatch):
    """その場で送っている間: worker は拾わない（next_attempt_at が先）。同じ行の 2 本目の提出は通らない。"""
    c, add = _prod_web(web, owner, settings_holder, monkeypatch)
    item = add()
    rows = [{"itemId": item["id"], "gyomuNo": "6423", "hours": 1}]
    seen = {}

    def during_send(url, json, headers, timeout):
        sub = db.scalars(select(DailySubmission).execution_options(populate_existing=True)).one()
        seen["hold"] = sub.next_attempt_at - now_utc()
        seen["worker"] = nippo.retry_due(db, now_utc(), prod())
        db.commit()
        seen["second"] = _submit(c, rows).status_code
        return FakeResp(200, {"ok": True, "submissionId": "s", "entryIds": ["e"]})

    nippo.HTTP_POST = during_send
    res = _submit(c, rows)
    assert res.json()["status"] == "sent"
    assert seen["hold"] > timedelta(seconds=nippo.SEND_TIMEOUT)
    assert seen["worker"] == {"sent": 0, "failed": 0, "pending": 0}
    assert seen["second"] == 423
    assert len(db.scalars(select(DailySubmission)).all()) == 1
