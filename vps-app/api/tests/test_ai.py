"""AI 補助（実装仕様 12 章）。Anthropic API は偽物に差し替える（外へはつながない）。"""
from __future__ import annotations

import json
from datetime import date
from types import SimpleNamespace

import pytest

from app import api_web
from app.services import ai
from conftest import make_settings, make_user


class FakeMessages:
    def __init__(self, payload, stop_reason="end_turn", error=None):
        self.payload = payload
        self.stop_reason = stop_reason
        self.error = error
        self.calls = []

    def create(self, **kw):
        self.calls.append(kw)
        if self.error:
            raise self.error
        text = self.payload if isinstance(self.payload, str) else json.dumps(self.payload, ensure_ascii=False)
        return SimpleNamespace(stop_reason=self.stop_reason, content=[SimpleNamespace(type="text", text=text)])


@pytest.fixture
def owner(db, masters):
    return make_user(db)


@pytest.fixture
def ai_on(settings_holder, monkeypatch):
    monkeypatch.setattr(api_web, "today_jst", lambda: date(2026, 12, 7))
    settings_holder["s"] = make_settings(anthropic_api_key="sk-test", ai_rate_per_min=2)

    def install(messages):
        ai.CLIENT_FACTORY = lambda s: SimpleNamespace(messages=messages)
        return messages

    return install


def test_parse_maps_entries_and_master(web, owner, ai_on):
    fake = ai_on(FakeMessages({"entries": [
        {"kouban": "lw26041", "detail": "承認図作成", "hours": 1.3, "hoursLabel": "", "continued": True},
        {"kouban": "ZZ999", "detail": "見積もり", "hours": 0, "hoursLabel": "半日（午後）", "continued": False},
        {"kouban": "", "detail": "  ", "hours": 1, "hoursLabel": "", "continued": False},
    ]}))
    c, _, _ = web(owner)
    res = c.post("/api/ai/parse", json={"text": "承認図 1.3h、午後は見積もり", "section": "prev"})
    assert res.status_code == 200, res.text
    body = res.json()
    assert body["unrecognized"] == ["ZZ999"]
    assert body["entries"] == [
        {"kouban": "LW26041", "customer": "A社", "product": "搬送装置", "detail": "承認図作成", "hours": 1.5,
         "hoursLabel": None, "continued": True},
        {"kouban": "", "customer": "", "product": "", "detail": "見積もり", "hours": 4, "hoursLabel": "半日（午後）",
         "continued": False},
    ]
    call = fake.calls[0]
    assert call["model"] == "claude-haiku-5-5"
    assert call["output_config"]["format"]["type"] == "json_schema"
    assert call["output_config"]["format"]["schema"]["additionalProperties"] is False
    content = call["messages"][0]["content"]
    assert "2026-12-07" in content and "機械設計" in content and "LW26041\tA社\t搬送装置" in content


def test_section_is_optional_and_continued_is_kept(web, owner, ai_on):
    """section は省いてよい。continued は読んだまま返し、本日・前日は画面が後で選ぶ。"""
    fake = ai_on(FakeMessages({"entries": [{"kouban": "", "detail": "a", "hours": 2, "hoursLabel": "2時間",
                                            "continued": True}]}))
    c, _, _ = web(owner)
    res = c.post("/api/ai/parse", json={"text": "a"})
    assert res.status_code == 200
    e = res.json()["entries"][0]
    assert e["continued"] is True and e["hours"] == 2 and e["hoursLabel"] == "2時間" and "section" not in e
    assert "決まっていない" in fake.calls[0]["messages"][0]["content"]
    assert c.post("/api/ai/parse", json={"text": "a", "section": "x"}).status_code == 400


def test_rate_limit_per_user(web, owner, ai_on):
    ai_on(FakeMessages({"entries": []}))
    c, _, _ = web(owner)
    assert c.post("/api/ai/parse", json={"text": "a", "section": "today"}).status_code == 200
    assert c.post("/api/ai/parse", json={"text": "a", "section": "today"}).status_code == 200
    res = c.post("/api/ai/parse", json={"text": "a", "section": "today"})
    assert res.status_code == 429 and res.json() == {"error": "rate_limited"}


def test_daily_cap(web, owner, ai_on, settings_holder, db, monkeypatch):
    from datetime import datetime, timedelta

    from app.models import AuditLog
    from app.timeutil import JST

    noon = datetime(2026, 12, 7, 12, 0, tzinfo=JST)
    monkeypatch.setattr(ai, "now_utc", lambda: noon)
    ai_on(FakeMessages({"entries": []}))
    settings_holder["s"] = make_settings(anthropic_api_key="sk-test", ai_rate_per_min=100, ai_daily_cap=3)
    # 同じ日（JST）の朝に 2 回。前の日の夜の分は数えない
    db.add_all([AuditLog(at=noon - timedelta(hours=3), actor=f"user:{owner.id}", action="ai_parse", target="today"),
                AuditLog(at=noon - timedelta(hours=3), actor=f"user:{owner.id}", action="ai_parse", target="today"),
                AuditLog(at=noon - timedelta(hours=13), actor=f"user:{owner.id}", action="ai_parse", target="")])
    db.commit()
    c, _, _ = web(owner)
    first = c.post("/api/ai/parse", json={"text": "a", "section": "today"})
    second = c.post("/api/ai/parse", json={"text": "a", "section": "today"})
    assert first.status_code == 200
    assert second.status_code == 429 and second.json() == {"error": "daily_limit"}
    count = db.query(AuditLog).filter(AuditLog.action == "ai_parse").count()
    assert count == 4  # 断った回は記録しない


def test_api_errors_and_refusal_are_502(web, owner, ai_on):
    c, _, _ = web(owner)
    ai_on(FakeMessages({}, error=RuntimeError("boom")))
    assert c.post("/api/ai/parse", json={"text": "a", "section": "today"}).json() == {"error": "ai_failed"}
    ai_on(FakeMessages("not json"))
    assert c.post("/api/ai/parse", json={"text": "a", "section": "prev"}).status_code == 502


def test_round_half():
    assert [ai.round_half(v) for v in (0, -1, 0.2, 0.25, 0.74, 0.75, 7.9, 30, "x")] == \
        [None, None, 0.5, 0.5, 0.5, 1, 8, 24, None]
