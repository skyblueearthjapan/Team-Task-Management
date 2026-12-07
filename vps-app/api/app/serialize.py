"""DB の行 → 画面へ返す JSON（実装仕様 4 章の item・mailJob の形）。"""
from __future__ import annotations

from decimal import Decimal
from typing import Any

from sqlalchemy import select
from sqlalchemy.orm import Session

from app.models import MailJob, MGyomu, WorkItem
from app.timeutil import iso_jst, ymd


def hours_value(value: Decimal | None) -> float | None:
    if value is None:
        return None
    f = float(value)
    return int(f) if f.is_integer() else f


def gyomu_name(db: Session, no: str | None, dept: str = "") -> str | None:
    if not no:
        return None
    rows = db.execute(select(MGyomu.name, MGyomu.dept).where(MGyomu.no == no)).all()
    if not rows:
        return None
    for name, d in rows:
        if d == dept:
            return name
    return rows[0][0]


def item_json(db: Session, item: WorkItem, dept: str = "") -> dict[str, Any]:
    return {
        "id": str(item.id),
        "date": ymd(item.report_date),
        "section": item.section,
        "position": item.position,
        "kouban": item.kouban or None,  # 一般作業（工番なし）は null
        "customer": item.customer,
        "product": item.product,
        "detail": item.detail,
        "hours": hours_value(item.hours),
        "hoursLabel": item.hours_label,
        "legacyDuration": item.legacy_duration,
        "continued": bool(item.continued),
        "gyomuNo": item.gyomu_no,
        "gyomuName": gyomu_name(db, item.gyomu_no, dept),
        "submittedAt": iso_jst(item.submitted_at),
        "rowVersion": item.row_version,
    }


def mail_json(job: MailJob) -> dict[str, Any]:
    return {
        "id": str(job.id),
        "date": ymd(job.report_date),
        "mode": job.mode,
        "status": job.status,
        "to": list(job.to_addresses or []),
        "subject": job.subject,
        "body": job.body,
        "error": job.error,
        "createdAt": iso_jst(job.created_at),
        "processedAt": iso_jst(job.processed_at),
        "previousId": str(job.previous_id) if job.previous_id else None,
    }
