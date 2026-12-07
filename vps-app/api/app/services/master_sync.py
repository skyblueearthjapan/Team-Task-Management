"""マスタの読み込み（実装仕様 9 章 master_sync）。外部ブック MASTER_SOURCE_SPREADSHEET_ID の 4 タブを Sheets API で
読み（**読むだけ。シートには一切書かない**）、DB の写し m_koban・m_gyomu・m_calendar・m_workers を入れ替える。

- タブは名前で探し、列は 1 行目の見出しの文字で対応させる（sagyo-nippo-app の master_sync と同じ考え方）。
- 守り（タブごと）: 読めない・見出しが無い・行が無い・有効な行が前回より 3 割以上減った → そのタブは前の値のまま。
- 作業員マスタの部署で users.dept をそろえる（作業員コードが合う人だけ。部署が空なら変えない）。
"""
from __future__ import annotations

import logging
import re
from datetime import date, datetime
from typing import Any

from sqlalchemy import delete, func, select
from sqlalchemy.orm import Session

from app.config import Settings, get_settings
from app.models import MCalendar, MGyomu, MKoban, MWorker, User
from app.rules import normalize_koban
from app.timeutil import now_utc, serial_to_date

log = logging.getLogger(__name__)

TAB_KOBAN = "工番マスタ"
TAB_GYOMU = "業務NO.マスタ"
TAB_CALENDAR = "社内カレンダーマスタ"
TAB_WORKER = "作業員マスタ"
TABS = (TAB_KOBAN, TAB_GYOMU, TAB_CALENDAR, TAB_WORKER)
DROP_GUARD = (7, 10)

# タブ → 見出し → 列（最初がキー）。業務ＩＤ の「Ｉ」は全角（GAS の MasterService.gs と同じ）。
COLUMNS: dict[str, dict[str, str]] = {
    TAB_KOBAN: {"工番": "code", "受注先": "customer", "納入先": "delivery", "品名": "product"},
    TAB_GYOMU: {"業務ＩＤ": "id", "業務NO": "no", "業務名": "name", "部署": "dept", "説明": "description"},
    TAB_CALENDAR: {"日付": "day", "区分": "kind", "備考": "note"},
    TAB_WORKER: {"作業員コード": "code", "氏名": "name", "部署": "dept"},
}
OPTIONAL = {(TAB_KOBAN, "納入先"), (TAB_GYOMU, "説明"), (TAB_CALENDAR, "備考")}
_DATE_TEXT = re.compile(r"^\s*(\d{4})[/-](\d{1,2})[/-](\d{1,2})")


class TabRejected(Exception):
    pass


def cell_text(value: Any) -> str:
    """セルの値を文字に（1001.0 → "1001"）。"""
    if value is None:
        return ""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def calendar_date(value: Any) -> date | None:
    if isinstance(value, bool) or value in (None, ""):
        return None
    if isinstance(value, (int, float)):
        try:
            return serial_to_date(float(value))
        except (OverflowError, ValueError):
            return None
    m = _DATE_TEXT.match(str(value))
    if not m:
        return None
    try:
        return date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    except ValueError:
        return None


def parse_tab(tab: str, rows: list[list[Any]]) -> dict[Any, dict[str, Any]]:
    if not rows:
        raise TabRejected("読めた行がありません")
    header = [cell_text(h) for h in rows[0]]
    index: dict[str, int] = {}
    for name in COLUMNS[tab]:
        if name in header:
            index[name] = header.index(name)
        elif (tab, name) not in OPTIONAL:
            raise TabRejected(f"見出し「{name}」がありません")
    key_name = next(iter(COLUMNS[tab]))
    out: dict[Any, dict[str, Any]] = {}
    for r in rows[1:]:
        r = r or []
        values = {col: (r[index[name]] if name in index and index[name] < len(r) else None)
                  for name, col in COLUMNS[tab].items()}
        if tab == TAB_CALENDAR:
            key: Any = calendar_date(values["day"])
            kind = cell_text(values["kind"])
            if key is None or not kind:
                continue
            data = {"kind": kind, "note": cell_text(values["note"])}
        else:
            raw_key = values[COLUMNS[tab][key_name]]
            key = normalize_koban(cell_text(raw_key)) if tab == TAB_KOBAN else cell_text(raw_key)
            if not key:
                continue
            data = {col: cell_text(v) for col, v in values.items() if col != COLUMNS[tab][key_name]}
        out[key] = data  # 同じキーは下の行が勝つ
    if not out:
        raise TabRejected("見出しだけです（行がありません）")
    return out


def _previous_count(db: Session, tab: str) -> int:
    model = {TAB_KOBAN: MKoban, TAB_GYOMU: MGyomu, TAB_CALENDAR: MCalendar, TAB_WORKER: MWorker}[tab]
    q = select(func.count()).select_from(model)
    if tab == TAB_WORKER:
        q = q.where(MWorker.active.is_(True))
    return int(db.scalar(q) or 0)


def _apply(db: Session, tab: str, rows: dict[Any, dict[str, Any]], now: datetime) -> None:
    if tab == TAB_KOBAN:
        db.execute(delete(MKoban))
        for code, d in rows.items():
            db.add(MKoban(code=code, customer=d["customer"], delivery=d.get("delivery", ""), product=d["product"],
                          synced_at=now))
    elif tab == TAB_GYOMU:
        db.execute(delete(MGyomu))
        for gid, d in rows.items():
            db.add(MGyomu(id=gid, no=d["no"], name=d["name"], dept=d["dept"], description=d.get("description", "")))
    elif tab == TAB_CALENDAR:
        db.execute(delete(MCalendar))
        for day, d in rows.items():
            db.add(MCalendar(day=day, kind=d["kind"], note=d["note"]))
    else:
        existing = {w.code: w for w in db.scalars(select(MWorker))}
        for code, d in rows.items():
            w = existing.get(code) or MWorker(code=code)
            w.name, w.dept, w.active = d["name"], d["dept"], True
            db.add(w)
        for code, w in existing.items():
            if code not in rows:
                w.active = False
        db.flush()
        for user in db.scalars(select(User).where(User.worker_code.is_not(None))):
            d = rows.get(user.worker_code or "")
            if d and d["dept"] and user.dept != d["dept"]:
                user.dept = d["dept"]
                user.updated_at = now
    db.flush()


def apply_tabs(db: Session, data: dict[str, Any], now: datetime | None = None) -> dict[str, Any]:
    """読んだ値（タブ → 行、読めなければ例外か None）を DB に入れる。commit しない。"""
    now = now or now_utc()
    result: dict[str, Any] = {}
    for tab in TABS:
        got = data.get(tab)
        try:
            if got is None or isinstance(got, Exception):
                raise TabRejected("読めませんでした" + (f": {type(got).__name__}" if got is not None else ""))
            rows = parse_tab(tab, got)
            prev = _previous_count(db, tab)
            if prev and len(rows) * DROP_GUARD[1] <= prev * DROP_GUARD[0]:
                raise TabRejected(f"有効な行が前回の {prev} 行から {len(rows)} 行に減りました（3 割以上）")
            _apply(db, tab, rows, now)
            result[tab] = {"ok": True, "rows": len(rows)}
        except TabRejected as exc:
            log.warning("master_sync: %s kept previous values: %s", tab, exc)
            result[tab] = {"ok": False, "reason": str(exc)}
    return {"ok": all(r["ok"] for r in result.values()), "tabs": result}


def sync_masters(db: Session, settings: Settings | None = None, api: Any = None) -> dict[str, Any]:
    s = settings or get_settings()
    data: dict[str, Any] = {}
    try:
        from app.services.google_api import SheetsApi, a1

        api = api or SheetsApi.for_settings(s, db)
        values = api.batch_get(s.master_source_spreadsheet_id, [a1(t, "A1:Z") for t in TABS])
        data = dict(zip(TABS, values))
    except Exception as exc:  # noqa: BLE001 - 読めなければ全部前の値のまま
        log.warning("master_sync: read failed: %s", type(exc).__name__)
        data = {t: exc for t in TABS}
    return apply_tabs(db, data)
