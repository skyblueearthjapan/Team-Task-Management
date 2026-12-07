"""戻せる期間の書き戻し（実装仕様 9 章 writeback）。新しいアプリで作った work_items を、GAS のシート
PROD_SPREADSHEET_ID の DailyReports に今の列の形（src/Config.gs の SHEET_SCHEMA）で書く。

- production だけ、WRITEBACK_UNTIL（日本時間）まで。毎時。キーは A 列の id（新しい行は work_items.id）。
- 移行で持ってきた行（legacy_id あり）はシートに既にあるので書かない。
- 既にある行は同じ行を上書き、無い行は「どれかの列に値がある最後の行」の次に足す（values.append は使わない）。
- 消した行（deleted_at）がシートにあれば、その行を空にする（行の数・位置は変えない）。
"""
from __future__ import annotations

from datetime import datetime
from typing import Any

from sqlalchemy import select
from sqlalchemy.orm import Session

from app import safety
from app.config import Settings, get_settings
from app.models import User, WorkItem
from app.serialize import hours_value
from app.timeutil import iso_jst, now_utc, parse_jst_until, ymd

TAB = "DailyReports"
HEADER = ["id", "staffId", "reportDate", "section", "seq", "periodStart", "periodEnd", "kobanCode", "workTypeId",
          "detail", "duration", "continued", "linkedScheduleId", "createdAt", "updatedAt", "dailyReportSubmittedAt"]
LAST_COL = "P"


def duration_text(item: WorkItem) -> str:
    if item.hours_label:
        return item.hours_label
    if item.hours is not None:
        return f"{hours_value(item.hours)}時間"
    return item.legacy_duration or ""


def row_values(item: WorkItem, staff_id: str) -> list[Any]:
    # seq は GAS で「人＋seq」だけで行を探す鍵（upsertDailyReport・画面の直し）。GAS と同じく行ごとに一意の値にする。
    # 並びの番号（position）は人・日ごとに 1 から振り直すので、使うと戻した後に別の日の行を上書きしてしまう。
    d = ymd(item.report_date)
    return [str(item.id), staff_id, d, "today" if item.section == "today" else "yesterday", str(item.id), d, d,
            item.kouban or "", "", item.detail, duration_text(item), "true" if item.continued else "false", "",
            iso_jst(item.created_at) or "", iso_jst(item.updated_at) or "", iso_jst(item.submitted_at) or ""]


def due(settings: Settings, now: datetime) -> bool:
    until = parse_jst_until(settings.writeback_until)
    return settings.is_production and until is not None and now < until


def run(db: Session, settings: Settings | None = None, api: Any = None, now: datetime | None = None) -> dict:
    s = settings or get_settings()
    now = now or now_utc()
    if not due(s, now):
        return {"skipped": True, "reason": "production でない、または WRITEBACK_UNTIL を過ぎた"}
    sid = safety.writeback_spreadsheet_id(s)
    from app.services.google_api import SheetsApi, a1

    api = api or SheetsApi.for_settings(s, db)
    sheet = api.batch_get(sid, [a1(TAB, f"A1:{LAST_COL}")])[0]
    if not sheet or [str(h) for h in sheet[0][:len(HEADER)]] != HEADER:
        raise RuntimeError("DailyReports の見出しが思っていた形と違います。書き戻しを止めました")
    row_of = {str(r[0]): i + 1 for i, r in enumerate(sheet) if r and str(r[0] if r else "")}
    last = max((i + 1 for i, r in enumerate(sheet) if any(str(c) != "" for c in r)), default=1)
    staff = {u.id: (u.legacy_staff_id or f"u{u.id}") for u in db.scalars(select(User))}
    items = db.scalars(select(WorkItem).where(WorkItem.legacy_id.is_(None)).order_by(WorkItem.created_at)).all()
    data: list[dict] = []
    written = cleared = 0
    for item in items:
        key = str(item.id)
        if item.deleted_at is not None:
            if key in row_of:
                data.append({"range": a1(TAB, f"A{row_of[key]}:{LAST_COL}{row_of[key]}"),
                             "values": [[""] * len(HEADER)]})
                cleared += 1
            continue
        row = row_of.get(key)
        if row is None:
            last += 1
            row = last
        data.append({"range": a1(TAB, f"A{row}:{LAST_COL}{row}"), "values": [row_values(item, staff[item.user_id])]})
        written += 1
    if data:
        api.update_values(sid, data)
    return {"written": written, "cleared": cleared}
