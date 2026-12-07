"""GAS 版から写した決まり: 工番のそろえ方・時間の札・前の稼働日（社内カレンダー）。

- normalize_koban: src/scripts.html の normalizeKobanCode と同じ（全角英数→半角、ー－―→-、大文字、前後の空白を取る）
- previous_working_day / is_working_day: src/MasterService.gs の getPreviousWorkingDay・isWorkingDay と同じ
  （出勤土曜は稼働日、休日・祝日は休み、カレンダーに無い土日は休み、それ以外は稼働日。365 日までさかのぼる）
"""
from __future__ import annotations

from datetime import date, timedelta
from decimal import Decimal

from sqlalchemy import select
from sqlalchemy.orm import Session

from app.models import MCalendar

HOURS_LABELS: dict[str, Decimal] = {
    "0.5時間": Decimal("0.5"),
    "1時間": Decimal("1"),
    "2時間": Decimal("2"),
    "3時間": Decimal("3"),
    "半日（午前）": Decimal("4"),
    "半日（午後）": Decimal("4"),
}


def normalize_koban(value: object) -> str:
    if value is None:
        return ""
    out = []
    for ch in str(value):
        code = ord(ch)
        if ("Ａ" <= ch <= "Ｚ") or ("ａ" <= ch <= "ｚ") or ("０" <= ch <= "９"):
            ch = chr(code - 0xFEE0)
        elif ch in "ー－―":
            ch = "-"
        out.append(ch)
    # JS の trim と同じく、全角の空白も前後から取る
    return "".join(out).upper().strip()


def calendar_map(db: Session, start: date, end: date) -> dict[date, str]:
    rows = db.execute(select(MCalendar.day, MCalendar.kind).where(MCalendar.day >= start, MCalendar.day <= end))
    return {d: k for d, k in rows}


def is_working(day: date, cal: dict[date, str]) -> bool:
    kind = cal.get(day)
    if kind == "出勤土曜":
        return True
    if kind in ("休日", "祝日"):
        return False
    if kind is not None:
        return False  # 知らない区分は GAS と同じく休み扱い（isWorkingDay は 出勤土曜 以外を false にする）
    return day.weekday() < 5


def is_working_day(db: Session, day: date) -> bool:
    return is_working(day, calendar_map(db, day, day))


def previous_working_day(db: Session, ref: date) -> date:
    cal = calendar_map(db, ref - timedelta(days=366), ref)
    cur = ref
    for _ in range(365):
        cur -= timedelta(days=1)
        kind = cal.get(cur)
        if kind == "出勤土曜":
            return cur
        if kind in ("休日", "祝日"):
            continue
        if cur.weekday() >= 5:
            continue
        return cur
    raise ValueError(f"365 日以内に稼働日が見つかりません: {ref.isoformat()}")


def prev_kind(db: Session, ref: date, prev: date) -> str | None:
    """/api/me の prevKind。前の稼働日が出勤土曜なら「出勤土曜」、間に休みがあれば「休日」、どちらでもなければ None。"""
    cal = calendar_map(db, prev, ref)
    if cal.get(prev) == "出勤土曜":
        return "出勤土曜"
    if (ref - prev).days > 1:
        return "休日"
    return None


def gap_days(db: Session, ref: date, prev: date) -> list[dict[str, str]]:
    """前の稼働日と ref の間の休み（/api/day の gapDays）。カレンダーの区分（休日・祝日）が無い土日は「週末」。"""
    cal = calendar_map(db, prev, ref)
    out = []
    cur = prev + timedelta(days=1)
    while cur < ref:
        kind = cal.get(cur)
        out.append({"date": cur.isoformat(), "kind": kind if kind in ("休日", "祝日") else "週末" if kind is None else "休日"})
        cur += timedelta(days=1)
    return out


def hours_from_label(label: str | None) -> Decimal | None:
    return HOURS_LABELS.get(label or "")
