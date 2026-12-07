"""管理画面（実装仕様 10 章、/admin）。Google ログインで BOOTSTRAP_ADMINS の人だけ。

画面はサーバーで作る簡素な HTML（app/templates/admin/）。書き込みは POST のフォームで、
フォームの合い言葉（auth.admin_csrf_token）と Origin を確かめる。
"""
from __future__ import annotations

import os
import re
import uuid
from datetime import datetime, timedelta, timezone
from pathlib import Path
from typing import Any

from fastapi import APIRouter, Depends, Form, Request
from fastapi.responses import HTMLResponse, RedirectResponse, Response
from fastapi.templating import Jinja2Templates
from sqlalchemy import func, select
from sqlalchemy.orm import Session

from app import auth, device_auth
from app.config import Settings, get_settings
from app.db import get_db
from app.google_delegate import get_delegate_status
from app.models import AuditLog, DailySubmission, Device, JobRun, MailJob, MWorker, User
from app.services import mail_jobs, nippo
from app.timeutil import iso_jst, now_utc

router = APIRouter()
templates = Jinja2Templates(directory=str(Path(__file__).parent / "templates"))
templates.env.filters["jst"] = lambda v: (iso_jst(v) or "")[:16].replace("T", " ") if v else ""

BACKUP_DIR = Path(os.environ.get("BACKUP_DIR", "/backups"))
# 宛先・送信元に入るので、区切りや山かっこで別の宛先を混ぜられない形だけを通す
EMAIL_RE = re.compile(r'^[^@\s;,<>"]+@[^@\s;,<>"]+$')


def _check_form(request: Request, csrf: str, settings: Settings) -> None:
    origin = request.headers.get("origin")
    if origin and origin.rstrip("/") != settings.public_origin:
        raise auth.AdminForbidden()
    if not csrf or csrf != auth.admin_csrf_token(request, settings):
        raise auth.AdminForbidden()


def _render(request: Request, name: str, settings: Settings, admin: auth.CurrentUser, status_code: int = 200,
            **ctx: Any) -> HTMLResponse:
    ctx.update({"request": request, "admin": admin, "env": settings.app_env,
                "csrf": auth.admin_csrf_token(request, settings)})
    return templates.TemplateResponse(request, f"admin/{name}", ctx, status_code=status_code,
                                      headers={"Cache-Control": "no-store"})


def _audit(db: Session, admin: auth.CurrentUser, action: str, target: str, detail: Any = None) -> None:
    db.add(AuditLog(at=now_utc(), actor=admin.email, action=action, target=target, detail=detail))


def _last_runs(db: Session) -> list[dict]:
    out = []
    for job in ("master_sync", "writeback", "device_watch", "nippo_retry", "lease_sweep", "purge"):
        row = db.scalars(select(JobRun).where(JobRun.job == job).order_by(JobRun.started_at.desc()).limit(1)).first()
        out.append({"job": job, "row": row})
    return out


def _latest_backup() -> dict | None:
    try:
        files = sorted(BACKUP_DIR.glob("teamtask_*.dump"), key=lambda p: p.stat().st_mtime, reverse=True)
    except OSError:
        return None
    if not files:
        return None
    st = files[0].stat()
    return {"name": files[0].name, "size": st.st_size,
            "at": datetime.fromtimestamp(st.st_mtime, tz=timezone.utc)}


@router.get("/admin")
def dashboard(request: Request, admin: auth.CurrentUser = Depends(auth.require_admin), db: Session = Depends(get_db),
              settings: Settings = Depends(get_settings)) -> HTMLResponse:
    counts = dict(db.execute(select(MailJob.status, func.count()).group_by(MailJob.status)).all())
    subs = dict(db.execute(select(DailySubmission.status, func.count()).group_by(DailySubmission.status)).all())
    return _render(request, "dashboard.html", settings, admin, runs=_last_runs(db), delegate=get_delegate_status(db),
                   mail_counts=counts, sub_counts=subs, backup=_latest_backup(),
                   nippo_enabled=settings.nippo_submit_enabled, ai_enabled=settings.ai_enabled)


@router.post("/admin/master-sync")
def run_master_sync(request: Request, csrf: str = Form(""), admin: auth.CurrentUser = Depends(auth.require_admin),
                    db: Session = Depends(get_db), settings: Settings = Depends(get_settings)) -> Response:
    _check_form(request, csrf, settings)
    from app.services.master_sync import sync_masters

    started = now_utc()
    try:
        result = sync_masters(db, settings)
        ok = bool(result.get("ok"))
    except Exception as exc:  # noqa: BLE001
        db.rollback()
        result, ok = {"error": f"{type(exc).__name__}: {exc}"[:500]}, False
    db.add(JobRun(job="master_sync", started_at=started, finished_at=now_utc(), ok=ok,
                  detail={"by": admin.email, **result}))
    db.commit()
    return RedirectResponse("/admin", status_code=303)


# ===== 社員 =====


@router.get("/admin/users")
def users(request: Request, admin: auth.CurrentUser = Depends(auth.require_admin), db: Session = Depends(get_db),
          settings: Settings = Depends(get_settings)) -> HTMLResponse:
    rows = db.scalars(select(User).order_by(User.active.desc(), User.display_order, User.id)).all()
    workers = {w.code: w for w in db.scalars(select(MWorker))}
    return _render(request, "users.html", settings, admin, users=rows, workers=workers)


def _bool(v: str | None) -> bool:
    return v in ("on", "true", "1")


@router.post("/admin/users")
def save_user(request: Request, csrf: str = Form(""), id: str = Form(""), worker_code: str = Form(""),
              name: str = Form(""), dept: str = Form(""), email: str = Form(""), signature_name: str = Form(""),
              signature_email: str = Form(""), report_required: str | None = Form(None),
              is_recipient: str | None = Form(None), active: str | None = Form(None),
              display_order: str = Form("0"), admin: auth.CurrentUser = Depends(auth.require_admin),
              db: Session = Depends(get_db), settings: Settings = Depends(get_settings)) -> Response:
    _check_form(request, csrf, settings)
    bad = [label for label, v in (("メール", email), ("署名のメール", signature_email))
           if v.strip() and not EMAIL_RE.match(v.strip())]
    if bad:
        return _render(request, "message.html", settings, admin, title="保存できません",
                       message="・".join(bad) + " がメールアドレスの形ではありません（空白・; , < > \" は使えません）。",
                       status_code=400)
    now = now_utc()
    user = db.get(User, int(id)) if id.isdigit() else None
    if user is None:
        user = User(created_at=now, updated_at=now)
        db.add(user)
    code = worker_code.strip()
    user.worker_code = code.zfill(4) if code.isdigit() else (code or None)
    user.name, user.dept = name.strip(), dept.strip()
    user.email = email.strip().lower()
    user.signature_name, user.signature_email = signature_name.strip(), signature_email.strip().lower()
    user.report_required, user.is_recipient, user.active = _bool(report_required), _bool(is_recipient), _bool(active)
    user.display_order = int(display_order) if display_order.strip().lstrip("-").isdigit() else 0
    user.updated_at = now
    db.flush()
    _audit(db, admin, "user_save", str(user.id))
    db.commit()
    return RedirectResponse("/admin/users", status_code=303)


@router.post("/admin/users/{user_id}/code")
def issue_code(user_id: int, request: Request, csrf: str = Form(""),
               admin: auth.CurrentUser = Depends(auth.require_admin), db: Session = Depends(get_db),
               settings: Settings = Depends(get_settings)) -> HTMLResponse:
    _check_form(request, csrf, settings)
    user = db.get(User, user_id)
    if user is None or not user.active:
        return _render(request, "message.html", settings, admin, title="発行できません",
                       message="社員が見つからないか、無効になっています。")
    code = device_auth.new_registration_code(db, user, admin.email,
                                             timedelta(hours=settings.registration_code_ttl_hours))
    _audit(db, admin, "registration_code", str(user.id))
    db.commit()
    return _render(request, "code.html", settings, admin, user=user, code=code)


# ===== 端末 =====


@router.get("/admin/devices")
def devices(request: Request, admin: auth.CurrentUser = Depends(auth.require_admin), db: Session = Depends(get_db),
            settings: Settings = Depends(get_settings)) -> HTMLResponse:
    rows = db.scalars(select(Device).order_by(Device.revoked_at.is_not(None), Device.last_seen_at.desc())).all()
    users_by_id = {u.id: u for u in db.scalars(select(User))}
    return _render(request, "devices.html", settings, admin, devices=rows, users=users_by_id)


@router.post("/admin/devices/{device_id}/revoke")
def revoke_device(device_id: str, request: Request, csrf: str = Form(""),
                  admin: auth.CurrentUser = Depends(auth.require_admin), db: Session = Depends(get_db),
                  settings: Settings = Depends(get_settings)) -> Response:
    _check_form(request, csrf, settings)
    device = db.get(Device, uuid.UUID(device_id))
    if device is not None and device.revoked_at is None:
        device.revoked_at = now_utc()
        _audit(db, admin, "device_revoke", device_id)
        db.commit()
    return RedirectResponse("/admin/devices", status_code=303)


# ===== メール =====


@router.get("/admin/mail")
def mail(request: Request, admin: auth.CurrentUser = Depends(auth.require_admin), db: Session = Depends(get_db),
         settings: Settings = Depends(get_settings)) -> HTMLResponse:
    rows = db.scalars(select(MailJob).where(MailJob.status.in_(("pending", "claimed", "failed", "uncertain")))
                      .order_by(MailJob.created_at.desc()).limit(200)).all()
    users_by_id = {u.id: u for u in db.scalars(select(User))}
    return _render(request, "mail.html", settings, admin, jobs=rows, users=users_by_id)


@router.post("/admin/mail/{job_id}/resolve")
def resolve_mail(job_id: str, request: Request, csrf: str = Form(""), outcome: str = Form(""),
                 admin: auth.CurrentUser = Depends(auth.require_admin), db: Session = Depends(get_db),
                 settings: Settings = Depends(get_settings)) -> Response:
    """uncertain を「送れていた」（sent）か「送れていない（もう一度）」（failed にして新しい依頼）に決める。"""
    _check_form(request, csrf, settings)
    job = db.get(MailJob, uuid.UUID(job_id), with_for_update=True)  # 遅れて届く端末の結果と取り合わない
    if job is None or job.status != "uncertain" or outcome not in ("sent", "resend"):
        return RedirectResponse("/admin/mail", status_code=303)
    now = now_utc()
    if outcome == "sent":
        job.status = "sent"
        job.processed_at = job.processed_at or now
        mail_jobs.add_event(db, job.id, "resolved_sent", f"管理者 {admin.email} が「送れていた」に決めました")
    else:
        job.status = "failed"
        job.error = (job.error or "") + "（管理者が「送れていない」に決めました）"
        mail_jobs.add_event(db, job.id, "resolved_resend", f"管理者 {admin.email} が「送れていない」に決めました")
        user = db.get(User, job.user_id)
        to = mail_jobs.still_allowed(db, user, list(job.to_addresses or [])) if user else []
        if to and user.active:
            mail_jobs.create_job(db, user, job.report_date, job.mode, to, uuid.uuid4(), previous_id=job.id,
                                 settings=settings)
        else:
            mail_jobs.add_event(db, job.id, "resend_skipped", "今の宛先に選べる人がいない（または社員が無効）ため、送り直していません",
                                "warn")
    _audit(db, admin, "mail_resolve", job_id, {"outcome": outcome})
    db.commit()
    return RedirectResponse("/admin/mail", status_code=303)


# ===== 日報の提出 =====


@router.get("/admin/submissions")
def submissions(request: Request, admin: auth.CurrentUser = Depends(auth.require_admin),
                db: Session = Depends(get_db), settings: Settings = Depends(get_settings)) -> HTMLResponse:
    rows = db.scalars(select(DailySubmission).where(DailySubmission.status.in_(("pending", "failed")))
                      .order_by(DailySubmission.created_at.desc()).limit(200)).all()
    users_by_id = {u.id: u for u in db.scalars(select(User))}
    return _render(request, "submissions.html", settings, admin, subs=rows, users=users_by_id)


@router.post("/admin/submissions/{sub_id}/retry")
def retry_submission(sub_id: str, request: Request, csrf: str = Form(""),
                     admin: auth.CurrentUser = Depends(auth.require_admin), db: Session = Depends(get_db),
                     settings: Settings = Depends(get_settings)) -> Response:
    _check_form(request, csrf, settings)
    sub = db.scalars(select(DailySubmission).where(DailySubmission.id == uuid.UUID(sub_id)).with_for_update()
                     .execution_options(populate_existing=True)).first()
    if sub is None or sub.status not in ("pending", "failed"):
        return RedirectResponse("/admin/submissions", status_code=303)
    reason = nippo.resend_blocker(db, sub)
    if reason:
        db.rollback()
        return _render(request, "message.html", settings, admin, title="再送できません", message=reason)
    sub.status = "pending"
    sub.next_attempt_at = now_utc() + nippo.SYNC_HOLD  # 送っている間に worker が同じ件を送らないように
    db.commit()  # 行の鍵（submission_id）を付け直したことを先に残す
    nippo.send_once(db, sub, settings)
    _audit(db, admin, "submission_retry", sub_id,
           {"items": len((sub.payload or {}).get("itemIds") or []), "status": sub.status})
    db.commit()
    return RedirectResponse("/admin/submissions", status_code=303)

