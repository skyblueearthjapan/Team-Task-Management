"""移行の道具（実装仕様 13 章）: 型の変換・止める条件・DB への入れ方・照合。シートは読まない（値を渡す）。"""
from __future__ import annotations

import json
import sys
from datetime import date, datetime, timezone
from decimal import Decimal
from pathlib import Path

import pytest
from sqlalchemy import select

sys.path.insert(0, str(Path(__file__).resolve().parents[2] / "tools"))

import migrate_from_sheets as mig  # noqa: E402

from app.models import MailEvent, MailJob, User, WorkItem  # noqa: E402

STAFF = [["id", "name", "email", "role", "displayOrder", "active", "signatureName", "signatureEmail", "staffCode",
          "dept", "reportRequired"],
         ["staff01", "今泉", "Imaizumi@lineworks.co.jp", "admin", 1, True, "今泉 太郎", "", 38.0, "機械設計", "TRUE"],
         ["staff02", "社長", "tamura@lineworks.co.jp", "external", 9, "TRUE", "", "", "1001", "", True],
         ["staff03", "", "", "staff", 3, True, "", "", "", "", ""]]
DR_HEAD = ["id", "staffId", "reportDate", "section", "seq", "periodStart", "periodEnd", "kobanCode", "workTypeId",
           "detail", "duration", "continued", "linkedScheduleId", "createdAt", "updatedAt", "dailyReportSubmittedAt"]
DR = [DR_HEAD,
      ["dr1", "staff01", "2026-12-07", "today", 1, "", "", "lw26041", "", "承認図", "2時間", "false", "",
       "2026-12-07T08:00:00+09:00", "2026-12-07T08:10:00Z", ""],
      ["dr2", "staff01", 46361, "yesterday", 1, "", "", "", "", "現場", "半日（午後）", "true", "",
       "2026-12-07T08:00:00", "", "2026-12-07T09:00:00.000Z"],
      ["dr3", "staff01", "2026/12/7", "today", 2, "", "", "", "", "長い仕事", "2日", "", "", "", "", ""],
      ["dr4", "staff01", "2026-12-04", "yesterday", 2, "", "", "", "", "見積", "1.5h", "TRUE", "", "", "", ""],
      ["", "", "", "", "", "", "", "", "", "", "", "", "", "", "", ""]]
MQ_HEAD = ["id", "requestedBy", "targetStaffId", "targetStaffName", "targetStaffEmail", "reportDate", "mode",
           "toAddresses", "ccAddresses", "subjectVars", "bodyVars", "status", "pickedBy", "pickedAt", "processedAt",
           "errorMessage", "previousRequestId", "createdAt"]
MQ = [MQ_HEAD,
      ["mq1", "x", "staff01", "今泉", "", "2026-12-07", "draft", "a@lineworks.co.jp, B@lineworks.co.jp", "", "{}",
       json.dumps({"fullBody": "本文です"}), "drafted", "", "", "2026-12-07T09:00:00+09:00", "", "",
       "2026-12-07T08:59:00+09:00"],
      ["mq2", "x", "staff01", "今泉", "", "2026-12-07", "send", "a@lineworks.co.jp", "", "{}", "{}", "pending", "",
       "", "", "", "mq1", "2026-12-07T10:00:00+09:00"]]
ARCH = [MQ_HEAD,
        ["mq0", "x", "staff01", "今泉", "", "2026-11-30", "send", "a@lineworks.co.jp", "", "{}", "{}", "picked", "",
         "", "", "", "", "2026-11-30T10:00:00+09:00"]]
LOG = [["id", "mailQueueId", "timestamp", "level", "event", "message"],
       ["l1", "mq1", "2026-12-07T09:00:00+09:00", "info", "drafted", "ok"],
       ["l2", "gone", "2026-12-01T09:00:00+09:00", "warn", "timeout_recover", "x"]]


def data(**over):
    d = {"Staff": STAFF, "DailyReports": DR, "MailQueue": MQ, "MailQueue_Archive": ARCH, "MailLog": LOG}
    d.update(over)
    return d


@pytest.mark.parametrize("raw,expected", [
    ("2時間", (Decimal(2), "2時間", None)), ("1.5h", (Decimal("1.5"), None, None)), ("3 時間", (Decimal(3), None, None)),
    ("半日（午前）", (Decimal(4), "半日（午前）", None)), ("半日", (Decimal(4), None, "半日")),
    ("2日", (None, None, "2日")), ("午前中", (None, None, "午前中")), ("", (None, None, None)), (None, (None, None, None)),
])
def test_parse_duration(raw, expected):
    assert mig.parse_duration(raw) == expected


def test_dates_and_bools():
    assert mig.to_date(46361) == date(2026, 12, 5)
    assert mig.to_date("2026/12/7") == date(2026, 12, 7)
    assert mig.to_date("2026-12-06T16:00:00Z") == date(2026, 12, 7)  # JST の日付
    assert mig.to_datetime("2026-12-07T08:00:00") == datetime(2026, 12, 6, 23, 0, tzinfo=timezone.utc)
    assert mig.to_datetime("") is None
    with pytest.raises(ValueError):
        mig.to_date("12月7日")
    assert mig.to_bool("TRUE") and mig.to_bool(True) and not mig.to_bool("false") and not mig.to_bool("")
    assert mig.worker_code(38.0) == "0038" and mig.worker_code("1038") == "1038" and mig.worker_code("") is None


def test_transform():
    plan = mig.transform(data(), known_workers={"0038"})
    assert plan.problems == []
    assert [u["legacy_staff_id"] for u in plan.users] == ["staff01", "staff02"]  # 空の枠は移さない
    me, boss = plan.users
    assert me["email"] == "imaizumi@lineworks.co.jp" and me["worker_code"] == "0038" and me["report_required"]
    assert boss["worker_code"] is None and boss["report_required"] is False and boss["is_recipient"]
    items = {i["legacy_id"]: i for i in plan.items}
    assert len(items) == 4
    assert items["dr1"]["kouban"] == "LW26041" and items["dr1"]["hours"] == 2 and items["dr1"]["position"] == 2
    assert items["dr2"]["section"] == "prev" and items["dr2"]["report_date"] == date(2026, 12, 5)
    assert items["dr2"]["continued"] is True and items["dr2"]["hours_label"] == "半日（午後）"
    assert items["dr2"]["submitted_at"] == datetime(2026, 12, 7, 9, 0, tzinfo=timezone.utc)
    assert items["dr2"]["kouban"] is None
    assert items["dr3"]["legacy_duration"] == "2日" and items["dr3"]["hours"] is None
    jobs = {j["legacy_id"]: j for j in plan.mail_jobs}
    assert jobs["mq1"]["body"] == "本文です" and jobs["mq1"]["status"] == "drafted"
    assert jobs["mq1"]["subject"] == "【技術部】今泉 業務報告 2026/12/07"
    assert jobs["mq1"]["to_addresses"] == ["a@lineworks.co.jp", "b@lineworks.co.jp"]
    assert jobs["mq2"]["status"] == "failed" and mig.UNPROCESSED_NOTE in jobs["mq2"]["error"]  # 送り直させない
    assert jobs["mq2"]["previous_id"] == jobs["mq1"]["id"]
    assert jobs["mq0"]["status"] == "uncertain"
    assert plan.mail_events[0]["mail_job_id"] == jobs["mq1"]["id"]
    assert plan.mail_events[1]["mail_job_id"] is None and "gone" in plan.mail_events[1]["message"]
    rec = mig.reconciliation(plan)
    assert rec["work_items"] == 4 and rec["work_items_submitted"] == 1 and rec["staff_days"] == 3  # dr1・dr3 は同じ日
    assert rec["mail_jobs_by_status"] == {"drafted": 1, "failed": 1, "uncertain": 1}


def test_transform_collects_problems():
    bad = [DR_HEAD,
           ["d1", "nobody", "2026-12-07", "today", 1] + [""] * 11,
           ["d2", "staff01", "2026-12-07", "tomorrow", 1] + [""] * 11,
           ["d3", "staff01", "12月7日", "today", 1] + [""] * 11,
           ["d3", "staff01", "2026-12-07", "today", 1] + [""] * 11]
    plan = mig.transform(data(DailyReports=bad))
    assert len(plan.problems) == 4
    with pytest.raises(mig.MigrationStop, match="見出し"):
        mig.transform(data(Staff=[["id", "name"]]))
    dup = mig.transform(data(Staff=STAFF + [["staff09", "重複", "d@x", "staff", 1, True, "", "", "38", "", True]]))
    assert any("0038" in p for p in dup.problems)


def test_archive_tab_is_optional():
    d = data()
    del d["MailQueue_Archive"]
    assert mig.transform(d).problems == []


def test_only_prod_sheet_is_read():
    with pytest.raises(mig.MigrationStop):
        mig.read_sheets(None, None, "1iu5HoaknlW1W1HheeYv0jqcRq-aY0SyEE2seQd2pHkQ")


def test_write_and_refuse_non_empty(db):
    plan = mig.transform(data())
    mig.write(db, plan)
    db.commit()
    assert len(db.scalars(select(User)).all()) == 2
    items = db.scalars(select(WorkItem)).all()
    assert len(items) == 4 and all(i.row_version == 1 for i in items)
    me = db.scalars(select(User).where(User.legacy_staff_id == "staff01")).one()
    assert {i.user_id for i in items} == {me.id}
    assert len(db.scalars(select(MailJob)).all()) == 3 and len(db.scalars(select(MailEvent)).all()) == 2
    with pytest.raises(mig.MigrationStop, match="users"):
        mig.write(db, mig.transform(data()))
