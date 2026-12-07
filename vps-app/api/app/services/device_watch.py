"""端末の見回り（実装仕様 9 章 device_watch）。平日 8〜19 時に、登録済みの端末が 1 日以上連絡なし、
または failed / uncertain のメールがあれば、管理者に Gmail（委任）で 1 日 1 回まで知らせる。"""
from __future__ import annotations

from datetime import datetime, timedelta
from typing import Any, Callable

from sqlalchemy import select
from sqlalchemy.orm import Session

from app.config import Settings, get_settings
from app.models import AppSetting, Device, MailJob, User
from app.timeutil import iso_jst, now_utc, to_jst

SILENT_AFTER = timedelta(days=1)
LAST_NOTIFIED_KEY = "device_watch_last_notified"

# 試験で差し替える: (settings, db) → send_text(to, subject, body) を持つもの
MAILER_FACTORY: Callable[[Settings, Session], Any] | None = None


def in_window(now: datetime) -> bool:
    jst = to_jst(now)
    return jst.weekday() < 5 and 8 <= jst.hour < 19


def findings(db: Session, now: datetime) -> list[str]:
    lines: list[str] = []
    users = {u.id: u for u in db.scalars(select(User))}
    for d in db.scalars(select(Device).where(Device.revoked_at.is_(None))):
        if d.last_seen_at is None or d.last_seen_at < now - SILENT_AFTER:
            name = users[d.user_id].name if d.user_id in users else "?"
            lines.append(f"・端末が 1 日以上連絡なし: {name}（{d.machine_name}、最後 {iso_jst(d.last_seen_at) or 'なし'}）")
    for j in db.scalars(select(MailJob).where(MailJob.status.in_(("failed", "uncertain")),
                                              MailJob.created_at >= now - timedelta(days=7))):
        name = users[j.user_id].name if j.user_id in users else "?"
        lines.append(f"・メール {j.status}: {name} {j.report_date.isoformat()} {j.error or ''}".rstrip())
    return lines


def run(db: Session, settings: Settings | None = None, now: datetime | None = None) -> dict:
    s = settings or get_settings()
    now = now or now_utc()
    if not in_window(now):
        return {"skipped": "outside_window"}
    today = to_jst(now).date().isoformat()
    row = db.get(AppSetting, LAST_NOTIFIED_KEY)
    if row is not None and row.value == today:
        return {"skipped": "already_notified"}
    lines = findings(db, now)
    if not lines:
        return {"findings": 0}
    if MAILER_FACTORY is not None:
        mailer = MAILER_FACTORY(s, db)
    else:
        from app.services.google_api import GmailApi

        mailer = GmailApi.for_settings(s, db)
    body = "Team Task の見回りで次のことが見つかりました。管理画面で確かめてください。\n\n" + "\n".join(lines) + \
        f"\n\n管理画面: {s.public_origin}/admin\n"
    mailer.send_text(s.admin_notify_list, "【Team Task】端末・メールの確認のお願い", body)
    if row is None:
        db.add(AppSetting(key=LAST_NOTIFIED_KEY, value=today))
    else:
        row.value = today
    return {"findings": len(lines), "notified": True}
