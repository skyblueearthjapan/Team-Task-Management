"""Idempotency-Key（画面の書き込みと同じ操作の 2 回目）。同じ人・同じキーの 2 回目は、1 回目の答えをそのまま返す。

キーは UUID の形（画面は操作ごとに 1 つ作る）。無い・形が違うは 400。
"""
from __future__ import annotations

import uuid
from datetime import timedelta
from typing import Any, Callable

from fastapi import Request
from fastapi.responses import JSONResponse, Response
from sqlalchemy import delete
from sqlalchemy.exc import IntegrityError
from sqlalchemy.orm import Session

from app.device_auth import ApiError
from app.models import IdempotencyKey
from app.timeutil import now_utc

HEADER = "Idempotency-Key"
KEEP = timedelta(days=7)


def require_key(request: Request) -> uuid.UUID:
    raw = (request.headers.get(HEADER) or "").strip()
    try:
        return uuid.UUID(raw)
    except ValueError:
        raise ApiError(400, {"errors": [{"field": HEADER, "message": "Idempotency-Key（UUID）が要ります。"}]}) from None


def run(db: Session, user_id: int, key: uuid.UUID, endpoint: str,
        fn: Callable[[], tuple[int, Any]]) -> Response:
    """fn() → (status, body)。成功（2xx）の答えだけを覚える（誤りは直して同じキーで送り直せる）。"""
    row = db.get(IdempotencyKey, (user_id, str(key)))
    if row is not None:
        if row.endpoint != endpoint:
            raise ApiError(409, {"error": "idempotency_key_reused"})
        return _response(row.status_code, row.response)
    status, body = fn()
    if 200 <= status < 300:
        db.add(IdempotencyKey(user_id=user_id, key=str(key), endpoint=endpoint, status_code=status,
                              response=body, created_at=now_utc()))
        try:
            db.commit()
        except IntegrityError:  # 同時に 2 本来た: 先に入った方の答えを返す
            db.rollback()
            row = db.get(IdempotencyKey, (user_id, str(key)))
            if row is not None:
                return _response(row.status_code, row.response)
            raise
    else:
        db.commit()
    return _response(status, body)


def _response(status: int, body: Any) -> Response:
    if status == 204:
        return Response(status_code=204)
    return JSONResponse(body, status_code=status)


def purge(db: Session) -> int:
    return int(db.execute(delete(IdempotencyKey).where(IdempotencyKey.created_at < now_utc() - KEEP)).rowcount or 0)
