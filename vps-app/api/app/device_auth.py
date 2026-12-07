"""社員の認証（実装仕様 2-1・2-2）。

- 登録コード: 英数 8 文字（大文字、0/O/1/I を除く）、72 時間で失効（REGISTRATION_CODE_TTL_HOURS）、1 回だけ。
  DB にはコードの SHA-256 だけを置く。使えなかった登録は audit_log に device_register_failed で残す。
- deviceToken: 43 文字以上の乱数。DB には SHA-256 だけ。PC のアプリは Authorization: Bearer で送る。
- ticket: /api/device/session が出す 1 回きり・60 秒の合い言葉。/auth/device?ticket= で画面のセッションに換える。
- 画面のセッション: クッキー tt_session（HttpOnly・Secure・SameSite=Lax、30 日、最後の利用から 14 日で失効）。
  書き込み系はヘッダー X-TT-CSRF（GET /api/me の csrf）が要る。
"""
from __future__ import annotations

import hashlib
import hmac
import secrets
from dataclasses import dataclass
from datetime import timedelta
from typing import Any

from fastapi import Depends, Request
from sqlalchemy import delete, select
from sqlalchemy.orm import Session

from app.db import get_db
from app.models import Device, DeviceTicket, RegistrationCode, User, WebSession
from app.timeutil import now_utc

CODE_ALPHABET = "ABCDEFGHJKLMNPQRSTUVWXYZ23456789"  # 0・O・1・I を除く
CODE_LENGTH = 8
CODE_TTL = timedelta(hours=72)  # 既定。管理画面は REGISTRATION_CODE_TTL_HOURS（既定 72）を使う
TICKET_TTL = timedelta(seconds=60)
SESSION_COOKIE = "tt_session"
SESSION_MAX_AGE = timedelta(days=30)
SESSION_IDLE = timedelta(days=14)
SESSION_TOUCH_INTERVAL = timedelta(minutes=5)
CSRF_HEADER = "X-TT-CSRF"
SAFE_METHODS = ("GET", "HEAD", "OPTIONS")


class ApiError(Exception):
    """JSON の誤りの答え。main.py の例外ハンドラーが status と body をそのまま返す。"""

    def __init__(self, status: int, body: dict[str, Any]):
        super().__init__(str(body))
        self.status = status
        self.body = body


def sha256(text: str) -> str:
    return hashlib.sha256(text.encode()).hexdigest()


def normalize_code(code: str) -> str:
    return "".join((code or "").split()).upper().replace("-", "")


def new_registration_code(db: Session, user: User, created_by: str, ttl: timedelta = CODE_TTL) -> str:
    """登録コードを発行する（その場で 1 回だけ見せる）。同じ社員の使っていないコードは無効にする。commit しない。"""
    now = now_utc()
    for row in db.scalars(select(RegistrationCode).where(RegistrationCode.user_id == user.id,
                                                         RegistrationCode.used_at.is_(None))):
        row.expires_at = min(row.expires_at, now)
    while True:
        code = "".join(secrets.choice(CODE_ALPHABET) for _ in range(CODE_LENGTH))
        if db.scalar(select(RegistrationCode.id).where(RegistrationCode.code_hash == sha256(code))) is None:
            break
    db.add(RegistrationCode(user_id=user.id, code_hash=sha256(code), expires_at=now + ttl,
                            created_by=created_by, created_at=now))
    db.flush()
    return code


def consume_registration_code(db: Session, code: str) -> User:
    """コードを使う。違う・期限切れ・使用済みは ApiError(400 code_invalid)。commit しない。"""
    norm = normalize_code(code)
    if len(norm) != CODE_LENGTH:
        raise ApiError(400, {"error": "code_invalid"})
    now = now_utc()
    row = db.scalars(
        select(RegistrationCode).where(RegistrationCode.code_hash == sha256(norm)).with_for_update()
    ).first()
    if row is None or row.used_at is not None or row.expires_at <= now:
        raise ApiError(400, {"error": "code_invalid"})
    user = db.get(User, row.user_id)
    if user is None or not user.active:
        raise ApiError(400, {"error": "code_invalid"})
    row.used_at = now
    return user


def new_device_token() -> str:
    return secrets.token_urlsafe(32)  # 43 文字


# ===== PC のアプリ（Bearer） =====


@dataclass
class DeviceContext:
    device: Device
    user: User


def require_device(request: Request, db: Session = Depends(get_db)) -> DeviceContext:
    header = request.headers.get("authorization", "")
    scheme, _, token = header.partition(" ")
    token = token.strip()
    if scheme.lower() != "bearer" or not token:
        raise ApiError(401, {"error": "device_revoked"})
    device = db.scalars(select(Device).where(Device.token_hash == sha256(token))).first()
    if device is None or device.revoked_at is not None:
        raise ApiError(401, {"error": "device_revoked"})
    user = db.get(User, device.user_id)
    if user is None or not user.active:
        raise ApiError(401, {"error": "device_revoked"})
    return DeviceContext(device=device, user=user)


def new_ticket(db: Session, ctx: DeviceContext) -> str:
    now = now_utc()
    db.execute(delete(DeviceTicket).where(DeviceTicket.expires_at < now - timedelta(days=1)))
    ticket = secrets.token_urlsafe(32)
    db.add(DeviceTicket(id=sha256(ticket), device_id=ctx.device.id, user_id=ctx.user.id,
                        expires_at=now + TICKET_TTL))
    db.flush()
    return ticket


def consume_ticket(db: Session, ticket: str) -> DeviceTicket | None:
    if not ticket:
        return None
    now = now_utc()
    row = db.scalars(select(DeviceTicket).where(DeviceTicket.id == sha256(ticket)).with_for_update()).first()
    if row is None or row.used_at is not None or row.expires_at <= now:
        return None
    device = db.get(Device, row.device_id)
    user = db.get(User, row.user_id)
    if device is None or device.revoked_at is not None or user is None or not user.active:
        return None
    row.used_at = now
    return row


# ===== 画面のセッション（クッキー＋CSRF） =====


def create_web_session(db: Session, user_id: int, device_id: Any) -> tuple[str, WebSession]:
    now = now_utc()
    db.execute(delete(WebSession).where(WebSession.expires_at < now))
    token = secrets.token_urlsafe(32)
    row = WebSession(id=sha256(token), user_id=user_id, device_id=device_id, csrf=secrets.token_urlsafe(24),
                     expires_at=now + SESSION_MAX_AGE, last_seen_at=now)
    db.add(row)
    db.flush()
    return token, row


def set_session_cookie(response: Any, token: str) -> None:
    response.set_cookie(SESSION_COOKIE, token, max_age=int(SESSION_MAX_AGE.total_seconds()), path="/",
                        secure=True, httponly=True, samesite="lax")


@dataclass
class WebContext:
    session: WebSession
    user: User


def load_web_session(request: Request, db: Session) -> WebContext | None:
    token = request.cookies.get(SESSION_COOKIE)
    if not token:
        return None
    now = now_utc()
    row = db.get(WebSession, sha256(token))
    if row is None or row.expires_at <= now or row.last_seen_at <= now - SESSION_IDLE:
        return None
    user = db.get(User, row.user_id)
    if user is None or not user.active:
        return None
    if row.device_id is not None:
        device = db.get(Device, row.device_id)
        if device is None or device.revoked_at is not None:
            return None
    if now - row.last_seen_at >= SESSION_TOUCH_INTERVAL:
        row.last_seen_at = now
        db.commit()
    return WebContext(session=row, user=user)


def require_web(request: Request, db: Session = Depends(get_db)) -> WebContext:
    """画面用 API の入口。セッションが無ければ 401、書き込み系で CSRF が合わなければ 403。"""
    ctx = load_web_session(request, db)
    if ctx is None:
        raise ApiError(401, {"error": "session_required"})
    if request.method not in SAFE_METHODS:
        sent = request.headers.get(CSRF_HEADER, "")
        if not sent or not hmac.compare_digest(sent, ctx.session.csrf):
            raise ApiError(403, {"error": "csrf"})
    return ctx
