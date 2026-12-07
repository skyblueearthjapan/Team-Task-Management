"""メールの送信待ち（実装仕様 1・5・7 章）。画面が依頼 → mail_jobs → PC のアプリが claim → 結果を返す。

- 件名・本文は依頼の時点で作る（app/mailbody.py）。再送はその時点で作り直す。
- claim は本人の pending を古い順に 1 件、SELECT … FOR UPDATE SKIP LOCKED で claimed にする。
- 預かり期限（lease）切れ: mode=draft は pending に戻す。mode=send は戻さず uncertain（二重送信を防ぐ）。
  その後、管理者が決める前に同じ端末から結果が届けば受ける（mail_events に late_result を残す）。
- 再送（画面・管理画面）は、前の宛先のうち今も宛先に選べる人（is_recipient・active）にだけ送る。
"""
from __future__ import annotations

import uuid
from datetime import date, datetime, timedelta

from sqlalchemy import select
from sqlalchemy.orm import Session

from app import rules
from app.config import Settings
from app.mailbody import MailLine, build_mail_body, build_subject
from app.models import Device, MailEvent, MailJob, User, WorkItem
from app.timeutil import now_utc

LEASE_SECONDS = 300
STAGING_PREFIX = "【ステージング】"


def recipients(db: Session, user: User) -> list[User]:
    """宛先の候補: 本人以外で is_recipient かつ active、メールのある人（表示順）。"""
    rows = db.scalars(
        select(User).where(User.id != user.id, User.active.is_(True), User.is_recipient.is_(True))
        .order_by(User.display_order, User.id)
    ).all()
    return [u for u in rows if u.email]


def day_items(db: Session, user: User, report_date: date, section: str) -> list[WorkItem]:
    return list(db.scalars(
        select(WorkItem).where(WorkItem.user_id == user.id, WorkItem.report_date == report_date,
                               WorkItem.section == section, WorkItem.deleted_at.is_(None))
        .order_by(WorkItem.position, WorkItem.created_at)
    ).all())


def _line(item: WorkItem) -> MailLine:
    return MailLine(detail=item.detail, kouban=item.kouban or "", customer=item.customer, product=item.product,
                    hours=item.hours, hours_label=item.hours_label, continued=bool(item.continued))


def build_mail(db: Session, user: User, day: date) -> tuple[str, str]:
    """その日のメールの件名と本文（本日 = day、前日 = day の前の稼働日）。"""
    prev = rules.previous_working_day(db, day)
    body = build_mail_body(
        staff_name=user.name,
        today_items=[_line(i) for i in day_items(db, user, day, "today")],
        prev_items=[_line(i) for i in day_items(db, user, prev, "prev")],
        signature_name=user.signature_name or user.name,
        signature_email=user.signature_email or user.email,
        today_date=day,
        prev_date=prev,
    )
    return build_subject(user.name, day), body


def add_event(db: Session, job_id: uuid.UUID | None, event: str, message: str = "", level: str = "info") -> None:
    db.add(MailEvent(mail_job_id=job_id, at=now_utc(), level=level, event=event, message=message[:2000]))


def still_allowed(db: Session, user: User, addresses: list[str]) -> list[str]:
    """再送の宛先: 前の宛先のうち、今も宛先に選べる人（is_recipient かつ active）だけ。"""
    allowed = {u.email.lower(): u.email for u in recipients(db, user)}
    out: list[str] = []
    for a in addresses or []:
        email = allowed.get(str(a or "").strip().lower())
        if email and email not in out:
            out.append(email)
    return out


def create_job(db: Session, user: User, day: date, mode: str, to: list[str], key: uuid.UUID,
               previous_id: uuid.UUID | None = None, settings: Settings | None = None) -> MailJob:
    """settings を渡し、それが production でなければ、すぐ送るを下書きに変え、件名に【ステージング】を付ける。"""
    subject, body = build_mail(db, user, day)
    note = ""
    if settings is not None and not settings.is_production:
        if mode == "send":
            note = "（ステージングのため下書きにしました）"
        mode = "draft"
        subject = STAGING_PREFIX + subject
    job = MailJob(user_id=user.id, report_date=day, mode=mode, to_addresses=list(to), subject=subject, body=body,
                  status="pending", attempts=0, previous_id=previous_id, idempotency_key=key, created_at=now_utc())
    db.add(job)
    db.flush()
    add_event(db, job.id, "queued", f"mode={mode} to={len(to)}{note}")
    return job


def claim(db: Session, device: Device, user: User, now: datetime | None = None) -> MailJob | None:
    """本人の pending を古い順に 1 件 claimed にする。無ければ None。commit は呼び出し側。"""
    now = now or now_utc()
    job = db.scalars(
        select(MailJob).where(MailJob.user_id == user.id, MailJob.status == "pending")
        .order_by(MailJob.created_at, MailJob.id).limit(1).with_for_update(skip_locked=True)
        .execution_options(populate_existing=True)
    ).first()
    if job is None:
        return None
    job.status = "claimed"
    job.claimed_device_id = device.id
    job.claimed_at = now
    job.lease_until = now + timedelta(seconds=LEASE_SECONDS)
    job.attempts = (job.attempts or 0) + 1
    add_event(db, job.id, "claimed", f"device={device.id} machine={device.machine_name}")
    return job


RESULT_STATES = ("drafted", "sent", "failed", "uncertain")


def apply_result(db: Session, job: MailJob, device: Device, status: str, error: str | None,
                 client_mail_id: str | None) -> bool:
    """結果を受ける。True=受けた（同じ結果の再送も True）。False=409（違う端末・終わった件）。"""
    if job.status == "claimed" and job.claimed_device_id == device.id:
        job.status = status
        job.error = (error or None) if status in ("failed", "uncertain") else None
        job.client_mail_id = client_mail_id or job.client_mail_id
        job.processed_at = now_utc()
        job.lease_until = None
        add_event(db, job.id, status, error or "", "error" if status == "failed" else "info")
        return True
    if job.status == status and job.claimed_device_id == device.id:
        return True  # 同じ結果の再送（冪等）
    if (job.status == "uncertain" and job.claimed_device_id == device.id and job.processed_at is None
            and status in ("drafted", "sent", "failed")):
        # 預かり期限が切れて uncertain にした後に、同じ端末から結果が届いた（管理者はまだ決めていない）。
        # 管理者が決めると sent・failed に変わるので、ここには来ない。端末が自分で uncertain と返した件は processed_at がある。
        job.status = status
        job.error = (error or None) if status == "failed" else None
        job.client_mail_id = client_mail_id or job.client_mail_id
        job.processed_at = now_utc()
        add_event(db, job.id, "late_result", f"預かり期限の後に結果が届きました: {status}" + (f"（{error}）" if error else ""),
                  "error" if status == "failed" else "warn")
        return True
    return False


def lease_sweep(db: Session, now: datetime | None = None) -> dict:
    """預かり期限切れの件を戻す（draft→pending、send→uncertain）。commit しない。"""
    now = now or now_utc()
    rows = db.scalars(
        select(MailJob).where(MailJob.status == "claimed", MailJob.lease_until < now).with_for_update(skip_locked=True)
        .execution_options(populate_existing=True)
    ).all()
    back = uncertain = 0
    for job in rows:
        if job.mode == "draft":
            job.status = "pending"
            job.claimed_device_id = None
            job.lease_until = None
            back += 1
            add_event(db, job.id, "lease_expired", "pending に戻しました", "warn")
        else:
            job.status = "uncertain"
            job.lease_until = None
            job.error = "PC のアプリから結果が届きませんでした。Outlook の送信済みを確かめてください。"
            uncertain += 1
            add_event(db, job.id, "lease_expired", "uncertain にしました（自動では送り直しません）", "warn")
    return {"requeued": back, "uncertain": uncertain}
