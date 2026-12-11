"""DB の表（実装仕様 3 章）。

仕様の表に足したもの（どれも土台のため。業務の形は変えない）:
- google_credentials: 委任トークン（参照実装のまま）
- admin_sessions: 管理画面のログイン（参照実装の sessions のまま）
- device_tickets: /api/device/session の 1 回きり・60 秒の ticket
- idempotency_keys: Idempotency-Key の 2 回目に 1 回目の答えを返すため
- daily_submissions.next_attempt_at: worker の再試行の時刻（1・5・15・60 分）
- mail_jobs.client_mail_id: PC のアプリが返す clientMailId
"""
from __future__ import annotations

import uuid
from datetime import date, datetime
from decimal import Decimal
from typing import Any

from sqlalchemy import (
    JSON,
    BigInteger,
    Boolean,
    CheckConstraint,
    Date,
    ForeignKey,
    Index,
    Integer,
    Numeric,
    String,
    Text,
    Uuid,
)
from sqlalchemy.dialects.postgresql import ARRAY, JSONB
from sqlalchemy.orm import Mapped, mapped_column

from app.db import Base, UTCDateTime

BigIntPK = BigInteger().with_variant(Integer, "sqlite")
JsonB = JSON().with_variant(JSONB(), "postgresql")
TextArray = JSON().with_variant(ARRAY(Text()), "postgresql")

SECTIONS = ("today", "prev")
SUBMISSION_STATES = ("pending", "sent", "failed")
MAIL_MODES = ("draft", "send")
MAIL_STATES = ("pending", "claimed", "drafted", "sent", "failed", "uncertain")
MAIL_FINAL_STATES = ("drafted", "sent", "failed", "uncertain")
CALENDAR_KINDS = ("休日", "出勤土曜", "祝日")


def _in(column: str, values: tuple[str, ...]) -> str:
    return f"{column} IN (" + ", ".join("'" + v + "'" for v in values) + ")"


def _created():
    return mapped_column(UTCDateTime, nullable=False)


class User(Base):
    __tablename__ = "users"

    id: Mapped[int] = mapped_column(Integer, primary_key=True, autoincrement=True)
    worker_code: Mapped[str | None] = mapped_column(Text, unique=True, nullable=True)
    name: Mapped[str] = mapped_column(Text, nullable=False, default="")
    dept: Mapped[str] = mapped_column(Text, nullable=False, default="")
    email: Mapped[str] = mapped_column(Text, nullable=False, default="")
    signature_name: Mapped[str] = mapped_column(Text, nullable=False, default="")
    signature_email: Mapped[str] = mapped_column(Text, nullable=False, default="")
    report_required: Mapped[bool] = mapped_column(Boolean, nullable=False, default=False)
    is_recipient: Mapped[bool] = mapped_column(Boolean, nullable=False, default=True, server_default="true")
    active: Mapped[bool] = mapped_column(Boolean, nullable=False, default=True)
    display_order: Mapped[int] = mapped_column(Integer, nullable=False, default=0)
    legacy_staff_id: Mapped[str | None] = mapped_column(Text, nullable=True, index=True)
    created_at: Mapped[datetime] = _created()
    updated_at: Mapped[datetime] = _created()


class Device(Base):
    __tablename__ = "devices"

    id: Mapped[uuid.UUID] = mapped_column(Uuid, primary_key=True, default=uuid.uuid4)
    user_id: Mapped[int] = mapped_column(ForeignKey("users.id"), nullable=False, index=True)
    token_hash: Mapped[str] = mapped_column(Text, nullable=False, unique=True)
    machine_name: Mapped[str] = mapped_column(Text, nullable=False, default="")
    outlook_email: Mapped[str] = mapped_column(Text, nullable=False, default="")
    outlook_ok: Mapped[bool] = mapped_column(Boolean, nullable=False, default=False)
    app_version: Mapped[str] = mapped_column(Text, nullable=False, default="")
    last_seen_at: Mapped[datetime | None] = mapped_column(UTCDateTime, nullable=True)
    revoked_at: Mapped[datetime | None] = mapped_column(UTCDateTime, nullable=True)
    created_at: Mapped[datetime] = _created()


class RegistrationCode(Base):
    __tablename__ = "registration_codes"

    id: Mapped[int] = mapped_column(Integer, primary_key=True, autoincrement=True)
    user_id: Mapped[int] = mapped_column(ForeignKey("users.id"), nullable=False, index=True)
    code_hash: Mapped[str] = mapped_column(Text, nullable=False, unique=True)
    expires_at: Mapped[datetime] = mapped_column(UTCDateTime, nullable=False)
    used_at: Mapped[datetime | None] = mapped_column(UTCDateTime, nullable=True)
    created_by: Mapped[str] = mapped_column(Text, nullable=False, default="")
    created_at: Mapped[datetime] = _created()


class DeviceTicket(Base):
    """/api/device/session が出す 1 回きり・60 秒の ticket（SHA-256 だけを持つ）。"""

    __tablename__ = "device_tickets"

    id: Mapped[str] = mapped_column(String(64), primary_key=True)
    device_id: Mapped[uuid.UUID] = mapped_column(ForeignKey("devices.id"), nullable=False)
    user_id: Mapped[int] = mapped_column(ForeignKey("users.id"), nullable=False)
    expires_at: Mapped[datetime] = mapped_column(UTCDateTime, nullable=False)
    used_at: Mapped[datetime | None] = mapped_column(UTCDateTime, nullable=True)


class WebSession(Base):
    __tablename__ = "web_sessions"

    id: Mapped[str] = mapped_column(String(64), primary_key=True)  # クッキーの値の SHA-256
    user_id: Mapped[int] = mapped_column(ForeignKey("users.id"), nullable=False, index=True)
    device_id: Mapped[uuid.UUID | None] = mapped_column(ForeignKey("devices.id"), nullable=True)
    csrf: Mapped[str] = mapped_column(Text, nullable=False)
    expires_at: Mapped[datetime] = mapped_column(UTCDateTime, nullable=False, index=True)
    last_seen_at: Mapped[datetime] = mapped_column(UTCDateTime, nullable=False)


class AdminSession(Base):
    """管理画面のログイン（参照実装の sessions のまま）。"""

    __tablename__ = "admin_sessions"

    token_hash: Mapped[str] = mapped_column(String(64), primary_key=True)
    email: Mapped[str] = mapped_column(String(256), nullable=False, index=True)
    name: Mapped[str] = mapped_column(Text, nullable=False, default="")
    created_at: Mapped[datetime] = _created()
    expires_at: Mapped[datetime] = mapped_column(UTCDateTime, nullable=False, index=True)


class WorkItem(Base):
    __tablename__ = "work_items"

    id: Mapped[uuid.UUID] = mapped_column(Uuid, primary_key=True, default=uuid.uuid4)
    user_id: Mapped[int] = mapped_column(ForeignKey("users.id"), nullable=False)
    report_date: Mapped[date] = mapped_column(Date, nullable=False)
    section: Mapped[str] = mapped_column(Text, nullable=False)
    position: Mapped[int] = mapped_column(Integer, nullable=False, default=0)
    kouban: Mapped[str | None] = mapped_column(Text, nullable=True)
    customer: Mapped[str] = mapped_column(Text, nullable=False, default="")
    product: Mapped[str] = mapped_column(Text, nullable=False, default="")
    detail: Mapped[str] = mapped_column(Text, nullable=False, default="")
    hours: Mapped[Decimal | None] = mapped_column(Numeric(4, 1), nullable=True)
    hours_label: Mapped[str | None] = mapped_column(Text, nullable=True)
    legacy_duration: Mapped[str | None] = mapped_column(Text, nullable=True)
    continued: Mapped[bool] = mapped_column(Boolean, nullable=False, default=False, server_default="false")
    gyomu_no: Mapped[str | None] = mapped_column(Text, nullable=True)
    submitted_at: Mapped[datetime | None] = mapped_column(UTCDateTime, nullable=True)
    submission_id: Mapped[uuid.UUID | None] = mapped_column(Uuid, nullable=True)
    row_version: Mapped[int] = mapped_column(Integer, nullable=False, default=1, server_default="1")
    legacy_id: Mapped[str | None] = mapped_column(Text, nullable=True, unique=True)
    legacy_seq: Mapped[str | None] = mapped_column(Text, nullable=True)
    created_at: Mapped[datetime] = _created()
    updated_at: Mapped[datetime] = _created()
    deleted_at: Mapped[datetime | None] = mapped_column(UTCDateTime, nullable=True)

    __table_args__ = (
        CheckConstraint(_in("section", SECTIONS), name="ck_work_items_section"),
        Index("ix_work_items_user_date", "user_id", "report_date", "section"),
        Index("ix_work_items_updated", "updated_at"),
    )


class DailySubmission(Base):
    __tablename__ = "daily_submissions"

    id: Mapped[uuid.UUID] = mapped_column(Uuid, primary_key=True, default=uuid.uuid4)
    user_id: Mapped[int] = mapped_column(ForeignKey("users.id"), nullable=False, index=True)
    work_date: Mapped[date] = mapped_column(Date, nullable=False)
    external_ref: Mapped[str] = mapped_column(Text, nullable=False, unique=True)
    idempotency_key: Mapped[uuid.UUID] = mapped_column(Uuid, nullable=False)
    status: Mapped[str] = mapped_column(Text, nullable=False, default="pending")
    payload: Mapped[Any] = mapped_column(JsonB, nullable=False)
    response: Mapped[Any] = mapped_column(JsonB, nullable=True)
    attempts: Mapped[int] = mapped_column(Integer, nullable=False, default=0, server_default="0")
    last_error: Mapped[str | None] = mapped_column(Text, nullable=True)
    next_attempt_at: Mapped[datetime | None] = mapped_column(UTCDateTime, nullable=True)
    created_at: Mapped[datetime] = _created()
    sent_at: Mapped[datetime | None] = mapped_column(UTCDateTime, nullable=True)

    __table_args__ = (
        CheckConstraint(_in("status", SUBMISSION_STATES), name="ck_daily_submissions_status"),
        Index("ix_daily_submissions_status", "status", "next_attempt_at"),
    )


class MailJob(Base):
    __tablename__ = "mail_jobs"

    id: Mapped[uuid.UUID] = mapped_column(Uuid, primary_key=True, default=uuid.uuid4)
    user_id: Mapped[int] = mapped_column(ForeignKey("users.id"), nullable=False)
    report_date: Mapped[date] = mapped_column(Date, nullable=False)
    mode: Mapped[str] = mapped_column(Text, nullable=False)
    to_addresses: Mapped[list[str]] = mapped_column(TextArray, nullable=False)
    subject: Mapped[str] = mapped_column(Text, nullable=False, default="")
    body: Mapped[str] = mapped_column(Text, nullable=False, default="")
    status: Mapped[str] = mapped_column(Text, nullable=False, default="pending")
    claimed_device_id: Mapped[uuid.UUID | None] = mapped_column(Uuid, nullable=True)
    lease_until: Mapped[datetime | None] = mapped_column(UTCDateTime, nullable=True)
    attempts: Mapped[int] = mapped_column(Integer, nullable=False, default=0, server_default="0")
    error: Mapped[str | None] = mapped_column(Text, nullable=True)
    previous_id: Mapped[uuid.UUID | None] = mapped_column(Uuid, nullable=True)
    idempotency_key: Mapped[uuid.UUID] = mapped_column(Uuid, nullable=False, unique=True)
    client_mail_id: Mapped[str | None] = mapped_column(Text, nullable=True)
    created_at: Mapped[datetime] = _created()
    claimed_at: Mapped[datetime | None] = mapped_column(UTCDateTime, nullable=True)
    processed_at: Mapped[datetime | None] = mapped_column(UTCDateTime, nullable=True)
    legacy_id: Mapped[str | None] = mapped_column(Text, nullable=True, unique=True)

    __table_args__ = (
        CheckConstraint(_in("mode", MAIL_MODES), name="ck_mail_jobs_mode"),
        CheckConstraint(_in("status", MAIL_STATES), name="ck_mail_jobs_status"),
        Index("ix_mail_jobs_user_status", "user_id", "status", "created_at"),
        Index("ix_mail_jobs_user_date", "user_id", "report_date"),
    )


class MailEvent(Base):
    __tablename__ = "mail_events"

    id: Mapped[int] = mapped_column(BigIntPK, primary_key=True, autoincrement=True)
    mail_job_id: Mapped[uuid.UUID | None] = mapped_column(Uuid, nullable=True, index=True)
    at: Mapped[datetime] = mapped_column(UTCDateTime, nullable=False)
    level: Mapped[str] = mapped_column(Text, nullable=False, default="info")
    event: Mapped[str] = mapped_column(Text, nullable=False, default="")
    message: Mapped[str] = mapped_column(Text, nullable=False, default="")


class MKoban(Base):
    __tablename__ = "m_koban"

    code: Mapped[str] = mapped_column(Text, primary_key=True)
    customer: Mapped[str] = mapped_column(Text, nullable=False, default="")
    delivery: Mapped[str] = mapped_column(Text, nullable=False, default="")
    product: Mapped[str] = mapped_column(Text, nullable=False, default="")
    synced_at: Mapped[datetime | None] = mapped_column(UTCDateTime, nullable=True)

    @property
    def client(self) -> str:
        """画面・メールに出す客先名。2026-12-11 オーナー決定で納入先（空なら受注先）。"""
        return self.delivery or self.customer


class MGyomu(Base):
    __tablename__ = "m_gyomu"

    id: Mapped[str] = mapped_column(Text, primary_key=True)  # 業務ＩＤ
    no: Mapped[str] = mapped_column(Text, nullable=False, default="")
    name: Mapped[str] = mapped_column(Text, nullable=False, default="")
    dept: Mapped[str] = mapped_column(Text, nullable=False, default="")
    description: Mapped[str] = mapped_column(Text, nullable=False, default="")


class MCalendar(Base):
    __tablename__ = "m_calendar"

    day: Mapped[date] = mapped_column("date", Date, primary_key=True)
    kind: Mapped[str] = mapped_column(Text, nullable=False)
    note: Mapped[str] = mapped_column(Text, nullable=False, default="")


class MWorker(Base):
    __tablename__ = "m_workers"

    code: Mapped[str] = mapped_column(Text, primary_key=True)
    name: Mapped[str] = mapped_column(Text, nullable=False, default="")
    dept: Mapped[str] = mapped_column(Text, nullable=False, default="")
    active: Mapped[bool] = mapped_column(Boolean, nullable=False, default=True)


class AppSetting(Base):
    __tablename__ = "app_settings"

    key: Mapped[str] = mapped_column(Text, primary_key=True)
    value: Mapped[Any] = mapped_column(JsonB, nullable=True)


class JobRun(Base):
    __tablename__ = "job_runs"

    id: Mapped[int] = mapped_column(BigIntPK, primary_key=True, autoincrement=True)
    job: Mapped[str] = mapped_column(Text, nullable=False)
    started_at: Mapped[datetime] = mapped_column(UTCDateTime, nullable=False)
    finished_at: Mapped[datetime | None] = mapped_column(UTCDateTime, nullable=True)
    ok: Mapped[bool | None] = mapped_column(Boolean, nullable=True)
    detail: Mapped[Any] = mapped_column(JsonB, nullable=True)

    __table_args__ = (Index("ix_job_runs_job_started", "job", "started_at"),)


class AuditLog(Base):
    __tablename__ = "audit_log"

    id: Mapped[int] = mapped_column(BigIntPK, primary_key=True, autoincrement=True)
    at: Mapped[datetime] = mapped_column(UTCDateTime, nullable=False)
    actor: Mapped[str] = mapped_column(Text, nullable=False, default="")
    action: Mapped[str] = mapped_column(Text, nullable=False)
    target: Mapped[str] = mapped_column(Text, nullable=False, default="")
    detail: Mapped[Any] = mapped_column(JsonB, nullable=True)

    __table_args__ = (Index("ix_audit_log_action_actor_at", "action", "actor", "at"),)


class GoogleCredential(Base):
    """委任トークン（DELEGATE_EMAIL の Gmail・Sheets の権限）。リフレッシュトークンは Fernet で暗号化。"""

    __tablename__ = "google_credentials"

    name: Mapped[str] = mapped_column(String(32), primary_key=True)  # 'delegate'
    account_email: Mapped[str] = mapped_column(String(256), nullable=False, default="")
    refresh_token_encrypted: Mapped[str] = mapped_column(Text, nullable=False)
    scopes: Mapped[str] = mapped_column(Text, nullable=False, default="")
    granted_by_email: Mapped[str] = mapped_column(String(256), nullable=False, default="")
    granted_at: Mapped[datetime] = _created()
    updated_at: Mapped[datetime] = _created()


class IdempotencyKey(Base):
    """Idempotency-Key の記録。同じ人・同じキーの 2 回目には 1 回目の答え（status と本文）を返す。"""

    __tablename__ = "idempotency_keys"

    user_id: Mapped[int] = mapped_column(Integer, primary_key=True)
    key: Mapped[str] = mapped_column(String(128), primary_key=True)
    endpoint: Mapped[str] = mapped_column(Text, nullable=False)
    status_code: Mapped[int] = mapped_column(Integer, nullable=False)
    response: Mapped[Any] = mapped_column(JsonB, nullable=True)
    created_at: Mapped[datetime] = mapped_column(UTCDateTime, nullable=False, index=True)
