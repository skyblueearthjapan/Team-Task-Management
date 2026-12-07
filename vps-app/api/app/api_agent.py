"""PC のアプリ用 API（実装仕様 2-1・2-2・5 章）と、画面のセッションの入口（/auth/device・/auth/check）。"""
from __future__ import annotations

import json
import os
import uuid
from pathlib import Path
from typing import Any

from fastapi import APIRouter, Body, Depends, Request
from fastapi.responses import HTMLResponse, JSONResponse, RedirectResponse, Response
from sqlalchemy.orm import Session

from app import device_auth
from app.config import Settings, get_settings
from app.db import get_db
from app.device_auth import ApiError, DeviceContext, require_device
from app.models import AuditLog, Device, MailJob
from app.services import mail_jobs
from app.timeutil import now_utc

router = APIRouter()

POLL_SECONDS = 10
# 配布の置き場（vps-app/web/static/install/ を api コンテナに読むだけで付ける）。desktop/build.ps1 が version.json を書く。
INSTALL_DIR = Path(os.environ.get("INSTALL_DIR", "/srv/install"))


def latest_desktop(settings: Settings) -> dict[str, Any]:
    """PC のアプリの最新版。version.json（{version, sha256, size, url, signed}）があればそれ、無ければ .env。

    署名の無い包み（signed=false）は配らない（入っている版が自分で更新できないため）。
    """
    try:
        info = json.loads((INSTALL_DIR / "version.json").read_text(encoding="utf-8-sig"))
    except (OSError, ValueError):
        info = None
    if isinstance(info, dict) and info.get("version") and info.get("sha256") and info.get("signed") is not False:
        url = str(info.get("url") or "/install/TeamTask.zip")
        if url.startswith("/"):
            url = settings.public_origin + url
        return {"latestVersion": str(info["version"]), "updateUrl": url, "updateSha256": str(info["sha256"])}
    return {"latestVersion": settings.desktop_latest_version or None,
            "updateUrl": settings.desktop_update_url or (settings.public_origin + "/install/TeamTask.zip"),
            "updateSha256": settings.desktop_update_sha256 or None}


def _emails(value: Any) -> list[str]:
    if not isinstance(value, list):
        return []
    return [str(v).strip().lower() for v in value if str(v or "").strip()]


def _text(value: Any, limit: int = 200) -> str:
    return str(value or "").strip()[:limit]


@router.post("/api/device/register")
def register(request: Request, body: dict = Body(...), db: Session = Depends(get_db)) -> Response:
    try:
        user = device_auth.consume_registration_code(db, str(body.get("code") or ""))
    except ApiError:
        # 使えなかった登録（違う・期限切れ・使用済み）を残す。コードそのものは残さない。
        db.rollback()
        ip = request.headers.get("x-real-ip") or (request.client.host if request.client else "")
        db.add(AuditLog(at=now_utc(), actor=f"ip:{_text(ip, 64)}", action="device_register_failed",
                        target=_text(body.get("machineName")), detail={"appVersion": _text(body.get("appVersion"), 40)}))
        db.commit()
        raise
    accounts = _emails(body.get("outlookAccounts"))
    has_account = bool(user.email) and user.email.lower() in accounts
    token = device_auth.new_device_token()
    now = now_utc()
    device = Device(user_id=user.id, token_hash=device_auth.sha256(token), machine_name=_text(body.get("machineName")),
                    outlook_email=user.email if has_account else "", outlook_ok=has_account,
                    app_version=_text(body.get("appVersion"), 40), last_seen_at=now, created_at=now)
    db.add(device)
    db.add(AuditLog(at=now, actor=f"user:{user.id}", action="device_register", target=device.machine_name,
                    detail={"outlookOk": has_account}))
    db.commit()
    answer: dict[str, Any] = {"deviceToken": token,
                              "user": {"name": user.name, "email": user.email, "dept": user.dept}}
    if not has_account:
        answer["warning"] = "outlook_account_missing"
    return JSONResponse(answer)


@router.post("/api/device/session")
def device_session(ctx: DeviceContext = Depends(require_device), db: Session = Depends(get_db),
                   settings: Settings = Depends(get_settings)) -> dict:
    ticket = device_auth.new_ticket(db, ctx)
    ctx.device.last_seen_at = now_utc()
    db.commit()
    return {"url": f"{settings.public_origin}/auth/device?ticket={ticket}"}


NO_SESSION_PAGE = (
    "<!doctype html><html lang=\"ja\"><head><meta charset=\"utf-8\">"
    "<meta name=\"viewport\" content=\"width=device-width, initial-scale=1\"><title>Team Task</title></head>"
    "<body style=\"font-family:'Yu Gothic UI','Meiryo',sans-serif;max-width:32em;margin:4em auto;padding:0 16px;"
    "line-height:1.8;color:#1f2937\"><h1 style=\"font-size:1.2em\">PC のアプリから開いてください</h1>"
    "<p>この画面は、各 PC に入れた Team Task のアプリから開きます。ブラウザからは使えません。</p>"
    "<p>アプリが無いときは <a href=\"/install/\">入れ方</a> を見てください。</p></body></html>"
)


def no_session_page(status: int = 401) -> HTMLResponse:
    return HTMLResponse(NO_SESSION_PAGE, status_code=status, headers={"Cache-Control": "no-store"})


@router.get("/auth/device")
def auth_device(ticket: str = "", db: Session = Depends(get_db)) -> Response:
    row = device_auth.consume_ticket(db, ticket)
    if row is None:
        db.rollback()
        return no_session_page(403)
    token, _ = device_auth.create_web_session(db, row.user_id, row.device_id)
    db.commit()
    response = RedirectResponse("/app/", status_code=302)
    device_auth.set_session_cookie(response, token)
    response.headers["Cache-Control"] = "no-store"
    return response


@router.get("/auth/check")
def auth_check(request: Request, db: Session = Depends(get_db)) -> Response:
    """nginx の auth_request 用。セッションがあれば 204、無ければ 401（/app の静的ファイルの前に呼ぶ）。"""
    ctx = device_auth.load_web_session(request, db)
    return Response(status_code=204 if ctx is not None else 401)


@router.get("/auth/no-session")
def auth_no_session() -> HTMLResponse:
    # 401 のまま返す: PC のアプリは画面の読み込みが 401 なら、端末の合い言葉で新しいセッションを取り直す。
    return no_session_page(401)


@router.post("/api/agent/heartbeat")
def heartbeat(body: dict = Body(default_factory=dict), ctx: DeviceContext = Depends(require_device),
              db: Session = Depends(get_db), settings: Settings = Depends(get_settings)) -> dict:
    device = ctx.device
    accounts = _emails(body.get("outlookAccounts"))
    # outlookOk は「Classic Outlook が入っている」。本人のアドレスのアカウントがあることも合わせて見る。
    outlook_ok = bool(body.get("outlookOk")) and bool(ctx.user.email) and ctx.user.email.lower() in accounts
    device.outlook_ok = outlook_ok
    device.outlook_email = ctx.user.email if outlook_ok else ""
    if body.get("appVersion"):
        device.app_version = _text(body.get("appVersion"), 40)
    if body.get("machineName"):
        device.machine_name = _text(body.get("machineName"))
    device.last_seen_at = now_utc()
    db.commit()
    return {"ok": True, "pollSeconds": POLL_SECONDS, **latest_desktop(settings)}


@router.post("/api/agent/claim")
def claim(ctx: DeviceContext = Depends(require_device), db: Session = Depends(get_db)) -> Response:
    ctx.device.last_seen_at = now_utc()
    job = mail_jobs.claim(db, ctx.device, ctx.user)
    db.commit()
    if job is None:
        return Response(status_code=204)
    return JSONResponse({"job": {"id": str(job.id), "mode": job.mode, "to": list(job.to_addresses or []),
                                 "subject": job.subject, "body": job.body, "fromEmail": ctx.user.email,
                                 "leaseSeconds": mail_jobs.LEASE_SECONDS}})


@router.post("/api/agent/jobs/{job_id}/result")
def job_result(job_id: str, body: dict = Body(...), ctx: DeviceContext = Depends(require_device),
               db: Session = Depends(get_db)) -> Response:
    status = body.get("status")
    if status not in mail_jobs.RESULT_STATES:
        raise ApiError(400, {"errors": [{"field": "status", "message": "status が正しくありません。"}]})
    try:
        jid = uuid.UUID(job_id)
    except ValueError:
        raise ApiError(404, {"error": "not_found"}) from None
    job = db.get(MailJob, jid, with_for_update=True)
    if job is None or job.user_id != ctx.user.id:
        raise ApiError(404, {"error": "not_found"})
    ctx.device.last_seen_at = now_utc()
    ok = mail_jobs.apply_result(db, job, ctx.device, status, _text(body.get("error"), 2000) or None,
                                _text(body.get("clientMailId"), 200) or None)
    if not ok:
        if job.claimed_device_id != ctx.device.id:
            code = "other_device"
        elif job.status in ("pending", "claimed"):
            code = "not_claimed"
        elif job.status == "uncertain" and job.processed_at is None:
            code = "lease_expired"  # 管理者が決める前でも、届いた status が受けられないもの
        else:
            code = "already_finished"
        current = job.status
        db.rollback()
        raise ApiError(409, {"error": "conflict", "code": code, "status": current})
    db.commit()
    return JSONResponse({"ok": True, "status": job.status})
