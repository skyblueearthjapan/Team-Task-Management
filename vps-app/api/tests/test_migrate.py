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

from app.models import MailEvent, MailJob, MKoban, User, WorkItem  # noqa: E402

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
    assert len(items) == 6  # today の行（dr1・dr3）には prev の写しが付く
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
    assert rec["work_items"] == 6 and rec["work_items_submitted"] == 1 and rec["staff_days"] == 3  # dr1・dr3 は同じ日
    assert rec["work_items_prev_copies"] == 2
    assert rec["mail_jobs_by_status"] == {"drafted": 1, "failed": 1, "uncertain": 1}


def test_transform_collects_problems():
    bad = [DR_HEAD,
           ["d1", "nobody", "2026-12-07", "today", 1] + [""] * 11,
           ["d2", "staff01", "2026-12-07", "tomorrow", 1] + [""] * 11,
           ["d3", "staff01", "12月7日", "today", 1] + [""] * 11,
           ["d3", "staff01", "2026-12-07", "today", 1] + [""] * 11]
    plan = mig.transform(data(DailyReports=bad))
    assert len(plan.problems) == 3  # 決まりに無い section・読めない日付・重なった id（Staff に無い人は仮の社員にする）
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
    assert len(items) == 6 and all(i.row_version == 1 for i in items)
    me = db.scalars(select(User).where(User.legacy_staff_id == "staff01")).one()
    assert {i.user_id for i in items} == {me.id}
    assert len(db.scalars(select(MailJob)).all()) == 3 and len(db.scalars(select(MailEvent)).all()) == 2
    with pytest.raises(mig.MigrationStop, match="users"):
        mig.write(db, mig.transform(data()))


# ===== 見直しで足したもの =====


def test_today_rows_get_prev_copies_like_gas_prev_view():
    """GAS は reportDate だけで前日の報告を選ぶ。today の行 X には prev の写し X を作り、時間・継続・提出済みを移す。"""
    rows = [DR_HEAD,
            ["t1", "staff01", "2026-12-04", "today", 1, "", "", "LW26041", "", "承認図", "2時間", "TRUE", "",
             "", "", "2026-12-05T08:00:00+09:00"],
            ["t2", "staff01", "2026-12-04", "today", 2, "", "", "", "", "打合せ", "1", "", "", "", "", ""],
            # t2 と同じ工番・作業内容の prev の行がもともとある → t2 の写しは作らない
            ["p1", "staff01", "2026-12-04", "yesterday", 3, "", "", "", "", "打合せ ", "1時間", "", "", "", "", ""]]
    plan = mig.transform(data(DailyReports=rows))
    assert plan.problems == []
    items = {i["legacy_id"]: i for i in plan.items}
    assert set(items) == {"t1", "t2", "p1", "t1#prev"}
    copy, orig = items["t1#prev"], items["t1"]
    assert copy["section"] == "prev" and copy["report_date"] == date(2026, 12, 4)
    assert copy["hours"] == 2 and copy["continued"] is True and copy["kouban"] == "LW26041"
    assert copy["submitted_at"] == datetime(2026, 12, 4, 23, 0, tzinfo=timezone.utc)
    assert orig["section"] == "today" and orig["submitted_at"] is None  # 提出済みの印は prev の行だけ
    assert items["t2"]["hours"] == 1  # 単位の無い数は時間
    assert any("t2" in n and "写し" in n for n in plan.notes)


def test_customer_product_from_koban_master():
    plan = mig.transform(data(), koban_master={"LW26041": ("A社", "搬送装置")})
    items = {i["legacy_id"]: i for i in plan.items}
    assert (items["dr1"]["customer"], items["dr1"]["product"]) == ("A社", "搬送装置")
    assert (items["dr1#prev"]["customer"], items["dr1#prev"]["product"]) == ("A社", "搬送装置")
    assert items["dr3"]["customer"] == "" and items["dr3"]["product"] == ""


def test_empty_koban_master_stops_unless_allowed(db):
    with pytest.raises(mig.MigrationStop, match="master_sync"):
        mig.load_koban_master(db)
    assert mig.load_koban_master(db, allow_empty=True) == {}
    db.add(MKoban(code="LW26041", customer="A社", delivery="", product="搬送装置"))
    db.commit()
    assert mig.load_koban_master(db) == {"LW26041": ("A社", "搬送装置")}


def test_strict_true_and_sanitize_and_display_order():
    staff = [STAFF[0],
             ["s1", "有効", "　<\"Yamada@Lineworks.co.jp\">\n", "staff", "abc", "true", "", " 'sig@x.jp' ", "", "",
              "yes"],
             ["s2", "無効", "b@x.jp", "staff", 2, "1", "", "", "", "", "○"],
             ["s3", "空", "c@x.jp", "staff", "", "", "", "", "", "", ""]]
    plan = mig.transform(data(Staff=staff, DailyReports=[DR_HEAD], MailQueue=[MQ_HEAD], MailQueue_Archive=[MQ_HEAD],
                              MailLog=LOG[:1]))
    users = {u["legacy_staff_id"]: u for u in plan.users}
    assert users["s1"]["email"] == "yamada@lineworks.co.jp" and users["s1"]["signature_email"] == "sig@x.jp"
    assert users["s1"]["active"] is True and users["s1"]["report_required"] is False  # 'yes' は真にしない
    assert users["s1"]["display_order"] == 0 and any("displayOrder" in n for n in plan.notes)
    assert users["s2"]["active"] is False and users["s2"]["report_required"] is False  # '1'・'○' は真にしない
    assert users["s3"]["active"] is False  # 空は無効（GAS は TRUE だけを有効にする）
    assert mig.sanitize_email(" <a@b.jp>' ") == "a@b.jp" and mig.sanitize_email(None) == ""


@pytest.mark.parametrize("raw,expected", [
    ("2", (Decimal(2), None, None)), (1.5, (Decimal("1.5"), None, None)), ("0", (None, None, "0")),
    ("30", (None, None, "30")),
])
def test_parse_duration_unitless(raw, expected):
    assert mig.parse_duration(raw) == expected


def test_unknown_staff_becomes_inactive_placeholder(db):
    rows = [DR_HEAD, ["x1", "staff99", "2026-12-07", "today", 1] + [""] * 11]
    mq = [MQ_HEAD, ["mqx", "x", "staff98", "辞めた人", "", "2026-12-07", "send", "a@lineworks.co.jp", "", "{}", "{}",
                    "sent", "", "", "", "", "", "2026-12-07T10:00:00+09:00"]]
    plan = mig.transform(data(DailyReports=rows, MailQueue=mq, MailQueue_Archive=[MQ_HEAD]))
    assert plan.problems == []
    ph = {u["legacy_staff_id"]: u for u in plan.users if u["legacy_staff_id"] in ("staff98", "staff99")}
    assert set(ph) == {"staff98", "staff99"}
    for u in ph.values():
        assert u["active"] is False and u["is_recipient"] is False and u["report_required"] is False
        assert u["worker_code"] is None and u["email"] == ""
    assert ph["staff98"]["name"] == "辞めた人"
    assert mig.reconciliation(plan)["placeholder_users"] == 2
    mig.write(db, plan)
    db.commit()
    assert db.scalars(select(User).where(User.legacy_staff_id == "staff99")).one().active is False


def test_duplicate_mail_id_between_queue_and_archive_keeps_terminal():
    mq = [MQ_HEAD, ["dup", "x", "staff01", "今泉", "", "2026-12-07", "send", "a@lineworks.co.jp", "", "{}", "{}",
                    "picked", "", "", "", "", "", "2026-12-07T10:00:00+09:00"]]
    arch = [MQ_HEAD, ["dup", "x", "staff01", "今泉", "", "2026-12-07", "send", "a@lineworks.co.jp", "", "{}", "{}",
                      "sent", "", "", "2026-12-07T10:01:00+09:00", "", "", "2026-12-07T10:00:00+09:00"]]
    plan = mig.transform(data(MailQueue=mq, MailQueue_Archive=arch))
    assert plan.problems == []
    (job,) = [j for j in plan.mail_jobs if j["legacy_id"] == "dup"]
    assert job["status"] == "sent" and job["error"] is None
    assert any("dup" in n and "MailQueue_Archive" in n for n in plan.notes)
    # 同じタブの中で重なるのは止める
    same = mig.transform(data(MailQueue=mq + mq[1:], MailQueue_Archive=[MQ_HEAD]))
    assert any("重なっています" in p for p in same.problems)
