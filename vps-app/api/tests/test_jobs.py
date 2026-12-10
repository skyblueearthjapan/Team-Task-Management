"""worker の仕事（実装仕様 9 章）: master_sync・writeback・device_watch・予定の枠。Google へはつながない。"""
from __future__ import annotations

from datetime import date, datetime, timedelta

import pytest
from sqlalchemy import select

from app import worker
from app.models import JobRun, MCalendar, MGyomu, MKoban, MWorker, WorkItem
from app.services import device_watch, master_sync, writeback
from app.timeutil import JST, now_utc
from conftest import PROD_SHEET, make_settings, make_user

KOBAN = [["工番", "受注先", "納入先", "品名", "数量"], ["lw26041", "A社", "", "搬送装置", 1],
         ["LW26050", "B社", "C社", "治具", ""], ["", "空", "", "", ""]]
GYOMU = [["業務ＩＤ", "業務NO", "業務名", "部署", "説明"], ["49f28d25", 6423.0, "承認図作成", "機械設計", ""],
         ["a1", "6402", "設計検討", "機械設計", "x"]]
CAL = [["日付", "区分", "曜日", "備考"], [46361, "出勤土曜", "土", ""], ["2026/12/03", "休日", "木", "創立記念"],
       ["bad", "休日", "", ""]]
WORKERS = [["作業員コード", "氏名", "部署"], [1038.0, "今泉", "機械設計"], ["1050", "在庫", "在庫管理"]]


class FakeSheets:
    def __init__(self, values):
        self.values = values
        self.writes = []

    def batch_get(self, sid, ranges, render="UNFORMATTED_VALUE"):
        self.sid = sid
        return self.values

    def update_values(self, sid, data):
        from app import safety

        safety.assert_writable_spreadsheet(sid, self.settings)
        self.writes.append((sid, data))
        return {}


def test_master_sync_reads_four_tabs(db):
    user = make_user(db, dept="")
    api = FakeSheets([KOBAN, GYOMU, CAL, WORKERS])
    result = master_sync.sync_masters(db, make_settings(), api)
    db.commit()
    assert result["ok"] and api.sid == "1iu5HoaknlW1W1HheeYv0jqcRq-aY0SyEE2seQd2pHkQ"
    assert {k.code for k in db.scalars(select(MKoban))} == {"LW26041", "LW26050"}
    assert db.get(MGyomu, "49f28d25").no == "6423"
    assert db.get(MCalendar, date(2026, 12, 5)).kind == "出勤土曜"  # シリアル値 46361 = 2026-12-05
    assert db.get(MCalendar, date(2026, 12, 3)).note == "創立記念"
    assert db.get(MWorker, "1038").name == "今泉"
    db.refresh(user)
    assert user.dept == "機械設計"  # 作業員マスタの部署にそろえる


def test_master_sync_guards_keep_previous(db):
    master_sync.sync_masters(db, make_settings(), FakeSheets([KOBAN, GYOMU, CAL, WORKERS]))
    db.commit()
    bad_header = [["工番X", "受注先", "品名"], ["A", "B", "C"]]
    result = master_sync.sync_masters(db, make_settings(), FakeSheets([bad_header, GYOMU[:1], CAL, WORKERS[:2]]))
    db.commit()
    assert not result["ok"]
    assert result["tabs"]["工番マスタ"]["ok"] is False and result["tabs"]["業務NO.マスタ"]["ok"] is False
    assert result["tabs"]["作業員マスタ"]["ok"] is False  # 2 → 1 行（3 割以上減った）
    assert len(db.scalars(select(MKoban)).all()) == 2 and len(db.scalars(select(MGyomu)).all()) == 2


def test_master_sync_read_failure_keeps_everything(db):
    class Broken:
        def batch_get(self, *a, **k):
            raise RuntimeError("down")

    result = master_sync.sync_masters(db, make_settings(), Broken())
    assert result["ok"] is False and all(not t["ok"] for t in result["tabs"].values())


# ===== writeback =====


def _item(db, user, **kw):
    now = now_utc()
    values = dict(user_id=user.id, report_date=date(2026, 12, 7), section="today", position=1, detail="作業",
                  hours_label="2時間", created_at=now, updated_at=now)
    values.update(kw)
    it = WorkItem(**values)
    db.add(it)
    db.commit()
    return it


def test_writeback_production_only_and_shape(db):
    user = make_user(db, legacy_staff_id="staff01")
    new = _item(db, user)
    _item(db, user, legacy_id="dr_old", detail="移行した行")
    existing = _item(db, user, section="prev", hours=1.5, hours_label=None, continued=True)
    gone = _item(db, user, deleted_at=now_utc())
    header = writeback.HEADER
    sheet = [header, ["dr_old"] + [""] * 15, [str(existing.id)] + [""] * 15, [str(gone.id)] + [""] * 15]
    s = make_settings(app_env="production", writeback_until="2099-01-01")
    api = FakeSheets([sheet])
    api.settings = s
    assert writeback.run(db, make_settings(writeback_until="2099-01-01"), api)["skipped"]  # staging は書かない
    assert writeback.run(db, make_settings(app_env="production", writeback_until="2000-01-01"), api)["skipped"]
    result = writeback.run(db, s, api)
    assert result == {"written": 2, "cleared": 1}
    sid, data = api.writes[0]
    assert sid == PROD_SHEET
    by_range = {d["range"]: d["values"][0] for d in data}
    assert by_range["'DailyReports'!A5:P5"][:12] == [str(new.id), "staff01", "2026-12-07", "today", str(new.id), "2026-12-07",
                                                    "2026-12-07", "", "", "作業", "2時間", "false"]
    assert by_range["'DailyReports'!A3:P3"][3] == "yesterday" and by_range["'DailyReports'!A3:P3"][10] == "1.5時間"
    assert by_range["'DailyReports'!A4:P4"] == [""] * 16


def test_writeback_seq_is_unique_per_row(db):
    # GAS は「人＋seq」で行を探す。並びの番号（人・日ごとに 1 から）を seq にすると、戻した後の直しが別の行に当たる。
    user = make_user(db, legacy_staff_id="staff01")
    a = _item(db, user, position=1)
    b = _item(db, user, position=1, report_date=date(2026, 12, 8))
    c = _item(db, user, position=1, section="prev")
    s = make_settings(app_env="production", writeback_until="2099-01-01")
    api = FakeSheets([[writeback.HEADER]])
    api.settings = s
    writeback.run(db, s, api)
    seqs = {d["values"][0][0]: d["values"][0][4] for d in api.writes[0][1]}
    assert seqs == {str(a.id): str(a.id), str(b.id): str(b.id), str(c.id): str(c.id)}


def test_writeback_refuses_unexpected_header(db):
    s = make_settings(app_env="production", writeback_until="2099-01-01")
    api = FakeSheets([[["id", "x"]]])
    api.settings = s
    with pytest.raises(RuntimeError):
        writeback.run(db, s, api)


# ===== device_watch =====


class FakeMailer:
    def __init__(self):
        self.sent = []

    def send_text(self, to, subject, body):
        self.sent.append((to, subject, body))


def test_device_watch_once_a_day_in_window(db):
    from app.models import Device

    user = make_user(db)
    db.add(Device(user_id=user.id, token_hash="h", machine_name="PC-01", created_at=now_utc(),
                  last_seen_at=datetime(2026, 12, 5, 10, 0, tzinfo=JST)))  # 固定の日付（今の時刻だと日がたつと落ちる）
    db.commit()
    mailer = FakeMailer()
    device_watch.MAILER_FACTORY = lambda s, d: mailer
    monday_10 = datetime(2026, 12, 7, 10, 0, tzinfo=JST)
    assert device_watch.run(db, make_settings(), datetime(2026, 12, 6, 10, tzinfo=JST))["skipped"]  # 日曜
    assert device_watch.run(db, make_settings(), datetime(2026, 12, 7, 20, tzinfo=JST))["skipped"]  # 19 時以降
    assert device_watch.run(db, make_settings(), monday_10)["notified"]
    db.commit()
    assert device_watch.run(db, make_settings(), monday_10 + timedelta(hours=1)) == {"skipped": "already_notified"}
    assert len(mailer.sent) == 1
    to, subject, body = mailer.sent[0]
    assert to == ["owner@lineworks-local.info"] and "PC-01" in body


# ===== 予定の枠 =====


def test_worker_schedule(session_factory, monkeypatch):
    calls = []
    for name in worker.TASKS:
        task = worker.TASKS[name]
        monkeypatch.setitem(worker.TASKS, name, worker.Task(
            lambda db, n=name: calls.append(n) or {}, every_minutes=task.every_minutes, daily_at=task.daily_at,
            hourly=task.hourly, skip_at_startup=task.skip_at_startup, record_always=task.record_always))
    t = datetime(2026, 12, 7, 6, 15, tzinfo=JST)
    w = worker.Worker(session_factory=session_factory, now=lambda: t)
    w.tick()
    assert sorted(calls) == sorted(["master_sync", "lease_sweep", "nippo_retry", "device_watch", "purge"])
    with session_factory() as db:
        skipped = db.scalars(select(JobRun).where(JobRun.job == "writeback")).one()
        assert skipped.detail == {"skipped": "worker started in this slot"}  # 起動直後の枠は書き戻さない
        assert db.scalars(select(JobRun).where(JobRun.job == "lease_sweep")).all() == []  # 何もしなければ残さない
    calls.clear()
    t = datetime(2026, 12, 7, 6, 15, 30, tzinfo=JST)
    w.tick()
    assert calls == []  # 同じ枠・1 分たっていない
    t = datetime(2026, 12, 7, 7, 0, 30, tzinfo=JST)
    w.tick()
    assert sorted(calls) == ["device_watch", "lease_sweep", "nippo_retry", "writeback"]


def test_run_task_records_failure(session_factory, monkeypatch):
    def boom(db):
        raise RuntimeError("x")

    monkeypatch.setitem(worker.TASKS, "lease_sweep", worker.Task(boom, every_minutes=1, record_always=False))
    row = worker.run_task(session_factory, "lease_sweep")
    assert row is not None and row.ok is False and "RuntimeError" in row.detail["error"]


def test_writeback_maps_columns_by_header_name_like_production(db):
    # 本番の DailyReports（2026-12-08 に確かめた見出し）: duration・continued が後ろに足され、間に空の見出しが 2 つある。
    prod_header = ["id", "staffId", "reportDate", "section", "seq", "periodStart", "periodEnd", "kobanCode", "workTypeId",
                   "detail", "linkedScheduleId", "createdAt", "updatedAt", "", "", "duration", "continued",
                   "dailyReportSubmittedAt"]
    user = make_user(db, legacy_staff_id="staff01")
    new = _item(db, user, kouban="TS26179", continued=True)
    old = _item(db, user, section="prev", hours=1.5, hours_label=None)
    gone = _item(db, user, deleted_at=now_utc())
    keep = ["x"] * 18
    sheet = [prod_header, [str(old.id)] + keep[1:], [str(gone.id)] + keep[1:]]
    s = make_settings(app_env="production", writeback_until="2099-01-01")
    api = FakeSheets([sheet])
    api.settings = s
    assert writeback.run(db, s, api) == {"written": 2, "cleared": 1}
    by_range = {d["range"]: d["values"][0] for d in api.writes[0][1]}
    row = by_range["'DailyReports'!A4:R4"]
    assert len(row) == 18
    assert row[0] == str(new.id) and row[7] == "TS26179" and row[9] == "作業"
    assert row[15] == "2時間" and row[16] == "true"          # duration・continued は P・Q 列
    assert row[13] == "" and row[14] == ""                   # 見出しの無い列は空のまま
    upd = by_range["'DailyReports'!A2:R2"]
    assert upd[15] == "1.5時間" and upd[3] == "yesterday"
    assert upd[13] == "x" and upd[14] == "x"                 # 知らない列の中身は残す
    cleared = by_range["'DailyReports'!A3:R3"]
    assert cleared[0] == "" and cleared[15] == "" and cleared[13] == "x"
