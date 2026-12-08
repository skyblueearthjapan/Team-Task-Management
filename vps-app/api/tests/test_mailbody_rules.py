"""メール本文の一字一句（GAS の buildMailBody を node で動かした正解と比べる）と、GAS から写した決まり。"""
from __future__ import annotations

import json
import re
from datetime import date
from decimal import Decimal
from pathlib import Path

import pytest

from app import rules
from app.mailbody import MailLine, build_mail_body, build_subject, format_ja_date_label, format_prev_hours_label
from app.models import MCalendar

GOLDEN = json.loads((Path(__file__).parent / "fixtures" / "mailbody_golden.json").read_text(encoding="utf-8"))


def _line(d: dict) -> MailLine:
    return MailLine(detail=d["detail"], kouban=d.get("kouban", ""), customer=d.get("customer", ""),
                    product=d.get("product", ""), hours=Decimal(d["hours"]) if d.get("hours") is not None else None,
                    hours_label=d.get("hoursLabel"), continued=bool(d.get("continued")))


@pytest.mark.parametrize("case", GOLDEN, ids=[c["name"] for c in GOLDEN])
def test_body_matches_gas_char_for_char(case):
    py = case["py"]
    body = build_mail_body(
        staff_name=py["staffName"],
        today_items=[_line(i) for i in py["todayItems"]],
        prev_items=[_line(i) for i in py["prevItems"]],
        signature_name=py["signatureName"],
        signature_email=py["signatureEmail"],
        today_date=date.fromisoformat(py["todayDate"]),
        prev_date=date.fromisoformat(py["prevDate"]),
    )
    assert body == with_blank_after_headings(case["expected"])


def with_blank_after_headings(gas_body: str) -> str:
    """GAS との違い（2026-12-08 オーナーの指摘で直した）: 「▼ …」の見出しの後に空の行を 1 行入れる。

    受け取る Outlook が長い見出しの行と次の「1. 工番…」の行を「余分な改行」と見てつないで表示していたため。
    同じ日のオーナー決定で、前日の報告の行の後ろの「完了」「継続中」も書かない。
    """
    out = []
    for line in gas_body.split("\n"):
        line = re.sub(r" (完了|継続中)$", "", line)
        out.append(line)
        if line.startswith("▼ "):
            out.append("")
    return "\n".join(out)


def test_golden_has_the_two_differences():
    full = next(c for c in GOLDEN if c["name"] == "full")["expected"]
    assert "設計検討（予定工数: 1.5時間）" in full  # hours だけ → {hours}時間
    assert "   資料整理\n" not in full and "1. 資料整理\n" not in full or "資料整理（予定工数" not in full
    assert "   現場対応 完了" in full  # 前日の時間が無い行は (N時間) なし
    assert "第三者チェック(8時間) 継続中" in full


def test_helpers():
    assert format_ja_date_label(date(2026, 5, 8)) == "5/8 (金)"
    assert format_prev_hours_label(Decimal("8.0")) == "(8時間)"
    assert format_prev_hours_label(Decimal("0.5")) == "(0.5時間)"
    assert format_prev_hours_label(None) == "" and format_prev_hours_label(0) == ""
    assert build_subject("今泉", date(2026, 12, 7)) == "【技術部】今泉 業務報告 2026/12/07"


@pytest.mark.parametrize("raw,expected", [
    ("lw26041", "LW26041"), ("ＬＷ２６０４１", "LW26041"), (" se－26 ", "SE-26"), ("A―1ー2", "A-1-2"),
    (None, ""), ("　lw1　", "LW1"),
])
def test_normalize_koban(raw, expected):
    assert rules.normalize_koban(raw) == expected


def test_previous_working_day_rules(db):
    db.add_all([
        MCalendar(day=date(2026, 4, 29), kind="祝日", note=""),
        MCalendar(day=date(2026, 5, 9), kind="出勤土曜", note=""),
        MCalendar(day=date(2026, 5, 6), kind="休日", note=""),
    ])
    db.commit()
    assert rules.previous_working_day(db, date(2026, 4, 30)) == date(2026, 4, 28)  # 祝日を飛ばす
    assert rules.previous_working_day(db, date(2026, 5, 11)) == date(2026, 5, 9)  # 出勤土曜
    assert rules.previous_working_day(db, date(2026, 5, 7)) == date(2026, 5, 5)  # 休日を飛ばす
    assert rules.previous_working_day(db, date(2026, 5, 18)) == date(2026, 5, 15)  # 土日
    assert rules.prev_kind(db, date(2026, 5, 11), date(2026, 5, 9)) == "出勤土曜"
    assert rules.prev_kind(db, date(2026, 5, 18), date(2026, 5, 15)) == "休日"
    assert rules.prev_kind(db, date(2026, 5, 13), date(2026, 5, 12)) is None
