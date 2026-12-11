"""画面用 API（実装仕様 4 章）。クッキーのセッション＋CSRF。JSON。日付は YYYY-MM-DD、時刻は ISO（+09:00）。

仕様で決めきれていなかったところの解釈（報告済み）:
- POST /api/items の date は「画面で開いている日」。section=today なら report_date=date、
  section=prev なら report_date=date の前の稼働日（GET /api/day と同じ対応）。返す item.date は report_date。
- prevKind: 前の稼働日が出勤土曜なら「出勤土曜」、今日との間に休みがあれば「休日」、どちらでもなければ null。
"""
from __future__ import annotations

import unicodedata
import uuid
from datetime import date, timedelta
from decimal import Decimal, InvalidOperation
from typing import Any

from fastapi import APIRouter, Body, Depends, Request
from fastapi.responses import JSONResponse, Response
from sqlalchemy import func, select
from sqlalchemy.orm import Session

from app import idempotency, rules
from app.config import Settings, get_settings
from app.db import get_db
from app.device_auth import ApiError, WebContext, require_web
from app.models import DailySubmission, Device, MailJob, MGyomu, MKoban, User, WorkItem
from app.serialize import hours_value, item_json, mail_json
from app.services import ai as ai_service
from app.services import mail_jobs, nippo
from app.timeutil import iso_jst, now_utc, parse_ymd, today_jst, ymd

router = APIRouter()

APP_VERSION = "1.0.0"
DETAIL_MAX = 500
HISTORY_MAX = 60
GENERAL_WORK = "（一般作業）"


def _errors(*pairs: tuple[str, str]) -> ApiError:
    return ApiError(400, {"errors": [{"field": f, "message": m} for f, m in pairs]})


def _date_param(value: str | None, field: str = "date", default: date | None = None) -> date:
    if value in (None, ""):
        if default is not None:
            return default
        raise _errors((field, "日付が要ります。"))
    d = parse_ymd(value)
    if d is None:
        raise _errors((field, "日付は YYYY-MM-DD で入れてください。"))
    return d


# ===== /api/me・/api/masters =====


@router.get("/api/me")
def me(ctx: WebContext = Depends(require_web), db: Session = Depends(get_db)) -> dict:
    user = ctx.user
    today = today_jst()
    prev = rules.previous_working_day(db, today)
    device = db.get(Device, ctx.session.device_id) if ctx.session.device_id else None
    return {
        "user": {"name": user.name, "email": user.email, "dept": user.dept, "workerCode": user.worker_code,
                 "reportRequired": bool(user.report_required)},
        "csrf": ctx.session.csrf,
        "today": ymd(today),
        "prevWorkingDay": ymd(prev),
        "prevKind": rules.prev_kind(db, today, prev),
        "server": {"ok": True},
        "device": {
            "outlookOk": bool(device.outlook_ok) if device else False,
            "outlookEmail": device.outlook_email if device else "",
            "lastSeenAt": iso_jst(device.last_seen_at) if device else None,
        },
        "appVersion": APP_VERSION,
    }


@router.get("/api/masters")
def masters(ctx: WebContext = Depends(require_web), db: Session = Depends(get_db)) -> dict:
    user = ctx.user
    koban = [{"code": m.code, "customer": m.client, "orderer": m.customer, "product": m.product}
             for m in db.scalars(select(MKoban).order_by(MKoban.code))]
    gyomu: list[dict] = []
    if user.report_required:
        gyomu = [{"no": g.no, "name": g.name, "description": g.description}
                 for g in db.scalars(select(MGyomu).where(MGyomu.dept == user.dept).order_by(MGyomu.no, MGyomu.id))]
    recipients = [{"name": u.name, "email": u.email} for u in mail_jobs.recipients(db, user)]
    return {"koban": koban, "gyomu": gyomu, "recipients": recipients}


# ===== /api/day =====


def _items(db: Session, user: User, report_date: date, section: str) -> list[WorkItem]:
    return mail_jobs.day_items(db, user, report_date, section)


def carry_today_to_prev(db: Session, user: User, prev: date) -> int:
    """前の稼働日の「本日の作業」を、その日の「前日の報告」へ 1 回だけ写す（GAS 版と同じく、前日の報告に出す）。

    GAS の画面は前日の報告を日付だけで選んでいたので、本日の行が次の稼働日にそのまま出ていた。
    工番・業務・時間・作業内容を写し、状態は「継続」にする。その日の前日の報告に行が 1 つでもあれば
    （消した行も含む）写さない。消した行が開き直すたびに戻らないようにするため。
    """
    db.scalars(select(User).where(User.id == user.id).with_for_update()).one()  # 同時に開いても 1 回だけ写す
    has_prev = db.scalar(select(func.count()).select_from(WorkItem).where(
        WorkItem.user_id == user.id, WorkItem.report_date == prev, WorkItem.section == "prev"))
    if has_prev:
        return 0
    src = db.scalars(select(WorkItem).where(
        WorkItem.user_id == user.id, WorkItem.report_date == prev, WorkItem.section == "today",
        WorkItem.deleted_at.is_(None)).order_by(WorkItem.position, WorkItem.created_at)).all()
    now = now_utc()
    for i, it in enumerate(src, start=1):
        db.add(WorkItem(user_id=user.id, report_date=prev, section="prev", position=i, kouban=it.kouban,
                        customer=it.customer, product=it.product, detail=it.detail, hours=it.hours,
                        hours_label=None, continued=True,
                        gyomu_no=it.gyomu_no if user.report_required else None,
                        # 当日の分として提出済みの行は、写した先も提出済みにする（同じ日の分を二重に送らない）
                        submitted_at=it.submitted_at, submission_id=it.submission_id,
                        row_version=1, created_at=now, updated_at=now))
    return len(src)


def _last_submission(db: Session, user: User, work_date: date) -> DailySubmission | None:
    return db.scalars(select(DailySubmission).where(DailySubmission.user_id == user.id,
                                                    DailySubmission.work_date == work_date)
                      .order_by(DailySubmission.created_at.desc()).limit(1)).first()


def _submission_json(sub: DailySubmission | None) -> dict | None:
    return {"status": sub.status, "submittedAt": iso_jst(sub.sent_at), "error": sub.last_error} if sub else None


@router.get("/api/day")
def day(date: str | None = None, ctx: WebContext = Depends(require_web), db: Session = Depends(get_db)) -> dict:
    user = ctx.user
    d = _date_param(date, default=today_jst())
    prev = rules.previous_working_day(db, d)
    if d == today_jst():
        carry_today_to_prev(db, user, prev)
        db.commit()
    today_items = _items(db, user, d, "today")
    prev_items = _items(db, user, prev, "prev")
    sub = _last_submission(db, user, prev)
    today_sub = _last_submission(db, user, d)
    mails = db.scalars(select(MailJob).where(MailJob.user_id == user.id, MailJob.report_date == d)
                       .order_by(MailJob.created_at.desc())).all()
    prev_hours = sum((i.hours or Decimal(0)) for i in prev_items)
    return {
        "date": ymd(d),
        "prevDate": ymd(prev),
        "prevKind": rules.prev_kind(db, d, prev),
        "gapDays": rules.gap_days(db, d, prev),
        "today": [item_json(db, i, user.dept) for i in today_items],
        "prev": [item_json(db, i, user.dept) for i in prev_items],
        "prevHours": hours_value(Decimal(prev_hours)) or 0,
        "submission": _submission_json(sub),
        "todaySubmission": _submission_json(today_sub),
        "mail": [mail_json(m) for m in mails],
    }


# ===== 入力の検査 =====


def _hours(value: Any, label: Any) -> tuple[Decimal | None, str | None, list[tuple[str, str]]]:
    errs: list[tuple[str, str]] = []
    if label not in (None, ""):
        if label not in rules.HOURS_LABELS:
            return None, None, [("hoursLabel", "時間の札が正しくありません。")]
        return rules.HOURS_LABELS[label], str(label), []
    if value in (None, ""):
        return None, None, []
    try:
        d = Decimal(str(value))
    except (InvalidOperation, ValueError):
        return None, None, [("hours", "時間は数で入れてください。")]
    if isinstance(value, bool) or d < Decimal("0.5") or d > Decimal("24") or (d * 2) % 1 != 0:
        errs.append(("hours", "時間は 0.5〜24 の 0.5 刻みで入れてください。"))
    return d, None, errs


def _kouban(db: Session, value: Any) -> tuple[str | None, MKoban | None, list[tuple[str, str]]]:
    code = rules.normalize_koban(value)
    if not code or code == GENERAL_WORK:
        return None, None, []
    master = db.get(MKoban, code)
    if master is None:
        return code, None, [("kouban", f"工番「{code}」は工番マスタにありません。")]
    return code, master, []


def _detail(value: Any) -> tuple[str, list[tuple[str, str]]]:
    text = str(value or "").strip()
    if not text:
        return text, [("detail", "作業内容を入れてください。")]
    if len(text) > DETAIL_MAX:
        return text, [("detail", f"作業内容は {DETAIL_MAX} 文字までです。")]
    return text, []


def _gyomu(db: Session, user: User, value: Any) -> tuple[str | None, list[tuple[str, str]]]:
    text = str(value or "").strip()
    if not text:
        return None, []
    exists = db.scalar(select(MGyomu.id).where(MGyomu.no == text).limit(1))
    if exists is None:
        return text, [("gyomuNo", f"業務NO「{text}」は業務NO.マスタにありません。")]
    return text, []


def _own_item(db: Session, user: User, item_id: str) -> WorkItem:
    try:
        iid = uuid.UUID(item_id)
    except ValueError:
        raise ApiError(404, {"error": "not_found"}) from None
    item = db.get(WorkItem, iid)
    if item is None or item.user_id != user.id or item.deleted_at is not None:
        raise ApiError(404, {"error": "not_found"})
    return item


def _locked(db: Session, item: WorkItem) -> bool:
    """提出済み、または提出を送っている途中（pending）の行は直せない。failed になれば外れる。"""
    if item.submitted_at is not None:
        return True
    if item.submission_id is None:
        return False
    sub = db.get(DailySubmission, item.submission_id)
    return sub is not None and sub.status in ("pending", "sent")


def _next_position(db: Session, user: User, report_date: date, section: str) -> int:
    cur = db.scalar(select(func.max(WorkItem.position)).where(
        WorkItem.user_id == user.id, WorkItem.report_date == report_date, WorkItem.section == section,
        WorkItem.deleted_at.is_(None)))
    return int(cur or 0) + 1


def _section(value: Any) -> str:
    if value not in ("today", "prev"):
        raise _errors(("section", "section は today か prev です。"))
    return str(value)


# ===== /api/items =====


@router.post("/api/items")
def create_item(request: Request, body: dict = Body(...), ctx: WebContext = Depends(require_web),
                db: Session = Depends(get_db)) -> Response:
    key = idempotency.require_key(request)
    user = ctx.user

    def work() -> tuple[int, Any]:
        section = _section(body.get("section"))
        d = _date_param(body.get("date"))
        report_date = d  # 行の日付そのもの（prev の行は前の稼働日を送る。画面と同じ）
        errs: list[tuple[str, str]] = []
        detail, e = _detail(body.get("detail"))
        errs += e
        code, master, e = _kouban(db, body.get("kouban"))
        errs += e
        hours, label, e = _hours(body.get("hours"), body.get("hoursLabel"))
        errs += e
        gyomu_no, e = _gyomu(db, user, body.get("gyomuNo"))
        errs += e
        if errs:
            raise _errors(*errs)
        now = now_utc()
        item = WorkItem(user_id=user.id, report_date=report_date, section=section,
                        position=_next_position(db, user, report_date, section), kouban=code,
                        customer=master.client if master else "", product=master.product if master else "",
                        detail=detail, hours=hours, hours_label=label, continued=bool(body.get("continued")),
                        gyomu_no=gyomu_no, row_version=1, created_at=now, updated_at=now)
        db.add(item)
        db.flush()
        return 201, item_json(db, item, user.dept)

    return idempotency.run(db, user.id, key, "POST /api/items", work)


@router.patch("/api/items/{item_id}")
def update_item(item_id: str, body: dict = Body(...), ctx: WebContext = Depends(require_web),
                db: Session = Depends(get_db)) -> Response:
    user = ctx.user
    item = _own_item(db, user, item_id)
    if _locked(db, item):
        raise ApiError(423, {"error": "submitted"})
    if body.get("rowVersion") != item.row_version:
        return JSONResponse({"error": "conflict", "item": item_json(db, item, user.dept)}, status_code=409)
    errs: list[tuple[str, str]] = []
    if "detail" in body:
        item.detail, e = _detail(body.get("detail"))
        errs += e
    if "kouban" in body:
        code, master, e = _kouban(db, body.get("kouban"))
        errs += e
        item.kouban = code
        item.customer = master.client if master else ""
        item.product = master.product if master else ""
    if "hours" in body or "hoursLabel" in body:
        hours, label, e = _hours(body.get("hours"), body.get("hoursLabel"))
        errs += e
        item.hours, item.hours_label = hours, label
    if "continued" in body:
        item.continued = bool(body.get("continued"))
    if "gyomuNo" in body:
        item.gyomu_no, e = _gyomu(db, user, body.get("gyomuNo"))
        errs += e
    if "position" in body:
        try:
            item.position = int(body.get("position"))
        except (TypeError, ValueError):
            errs.append(("position", "並びの番号が正しくありません。"))
    if errs:
        db.rollback()
        raise _errors(*errs)
    item.row_version += 1
    item.updated_at = now_utc()
    db.commit()
    return JSONResponse(item_json(db, item, user.dept))


@router.delete("/api/items/{item_id}")
def delete_item(item_id: str, rowVersion: int | None = None, ctx: WebContext = Depends(require_web),
                db: Session = Depends(get_db)) -> Response:
    user = ctx.user
    item = _own_item(db, user, item_id)
    if _locked(db, item):
        raise ApiError(423, {"error": "submitted"})
    if rowVersion != item.row_version:
        return JSONResponse({"error": "conflict", "item": item_json(db, item, user.dept)}, status_code=409)
    now = now_utc()
    item.deleted_at = now
    item.updated_at = now
    item.row_version += 1
    db.commit()
    return Response(status_code=204)


@router.post("/api/items/{item_id}/copy")
def copy_item(item_id: str, body: dict = Body(...), ctx: WebContext = Depends(require_web),
              db: Session = Depends(get_db)) -> Response:
    user = ctx.user
    src = _own_item(db, user, item_id)
    to = body.get("to")
    if to not in ("today", "prev"):
        raise _errors(("to", "to は today か prev です。"))
    today = today_jst()
    report_date = today if to == "today" else rules.previous_working_day(db, today)
    dup = db.scalar(select(WorkItem.id).where(
        WorkItem.user_id == user.id, WorkItem.report_date == report_date, WorkItem.section == to,
        WorkItem.deleted_at.is_(None), WorkItem.detail == src.detail,
        (WorkItem.kouban == src.kouban) if src.kouban else WorkItem.kouban.is_(None)).limit(1))
    if dup is not None:
        return JSONResponse({"duplicate": True}, status_code=200)
    now = now_utc()
    hours, label = src.hours, None
    if to == "today":
        # 本日の作業は 0.5〜12 時間（画面と同じ）。時間の無い行（移行の古い行など）は 1 時間にする。
        hours = min(max(hours, Decimal("0.5")), Decimal("12")) if hours is not None and hours > 0 else Decimal("1")
        if src.section == "today" and rules.HOURS_LABELS.get(src.hours_label or "") == hours:
            label = src.hours_label
    item = WorkItem(user_id=user.id, report_date=report_date, section=to,
                    position=_next_position(db, user, report_date, to), kouban=src.kouban, customer=src.customer,
                    product=src.product, detail=src.detail, hours=hours, hours_label=label,
                    continued=True if to == "prev" else False, gyomu_no=src.gyomu_no, row_version=1,
                    created_at=now, updated_at=now)
    db.add(item)
    db.commit()
    return JSONResponse(item_json(db, item, user.dept), status_code=201)


# ===== /api/ai/parse =====


@router.post("/api/ai/parse")
def ai_parse(body: dict = Body(...), ctx: WebContext = Depends(require_web), db: Session = Depends(get_db),
             settings: Settings = Depends(get_settings)) -> Response:
    # section は省いてよい（画面は読んだ後に本日・前日を選ぶ）。
    section = _section(body.get("section")) if body.get("section") not in (None, "") else None
    text = str(body.get("text") or "").strip()
    if not text:
        raise _errors(("text", "読み取る文を入れてください。"))
    try:
        result = ai_service.parse(db, ctx.user, text, section, today_jst(), settings)
    except ai_service.AiDisabled:
        raise ApiError(503, {"error": "ai_disabled"}) from None
    except ai_service.AiRateLimited as exc:
        raise ApiError(429, {"error": "daily_limit" if str(exc) == "day" else "rate_limited"}) from None
    except ai_service.AiFailed:
        raise ApiError(502, {"error": "ai_failed"}) from None
    return JSONResponse(result)


# ===== メール =====


@router.get("/api/mail/preview")
def mail_preview(date: str | None = None, ctx: WebContext = Depends(require_web),
                 db: Session = Depends(get_db)) -> dict:
    user = ctx.user
    d = _date_param(date, default=today_jst())
    subject, body = mail_jobs.build_mail(db, user, d)
    return {"subject": subject, "body": body,
            "to": [{"name": u.name, "email": u.email} for u in mail_jobs.recipients(db, user)],
            "from": {"email": user.email}}


@router.post("/api/mail")
def create_mail(request: Request, body: dict = Body(...), ctx: WebContext = Depends(require_web),
                db: Session = Depends(get_db), settings: Settings = Depends(get_settings)) -> Response:
    key = idempotency.require_key(request)
    user = ctx.user

    def work() -> tuple[int, Any]:
        existing = db.scalars(select(MailJob).where(MailJob.idempotency_key == key)).first()
        if existing is not None and existing.user_id == user.id:
            return 201, mail_json(existing)
        d = _date_param(body.get("date"))
        mode = body.get("mode")
        if mode not in ("draft", "send"):
            raise _errors(("mode", "mode は draft か send です。"))
        if not user.email:
            raise _errors(("from", "あなたのメールアドレスが登録されていません。管理者に連絡してください。"))
        allowed = {u.email.lower(): u.email for u in mail_jobs.recipients(db, user)}
        to_raw = body.get("to")
        if not isinstance(to_raw, list) or not to_raw:
            raise _errors(("to", "宛先を 1 人以上選んでください。"))
        to: list[str] = []
        for addr in to_raw:
            a = str(addr or "").strip().lower()
            if a not in allowed:
                raise _errors(("to", f"宛先「{addr}」は選べません。"))
            if allowed[a] not in to:
                to.append(allowed[a])
        # production 以外は下書きだけ・件名に【ステージング】（本物の宛先へ送らない）
        job = mail_jobs.create_job(db, user, d, mode, to, key, settings=settings)
        return 201, mail_json(job)

    return idempotency.run(db, user.id, key, "POST /api/mail", work)


@router.post("/api/mail/{job_id}/retry")
def retry_mail(job_id: str, request: Request, ctx: WebContext = Depends(require_web),
               db: Session = Depends(get_db), settings: Settings = Depends(get_settings)) -> Response:
    key = idempotency.require_key(request)
    user = ctx.user

    def work() -> tuple[int, Any]:
        try:
            jid = uuid.UUID(job_id)
        except ValueError:
            raise ApiError(404, {"error": "not_found"}) from None
        old = db.get(MailJob, jid)
        if old is None or old.user_id != user.id:
            raise ApiError(404, {"error": "not_found"})
        if old.status in ("pending", "claimed"):
            raise ApiError(409, {"error": "in_progress"})
        to = mail_jobs.still_allowed(db, user, list(old.to_addresses or []))
        if not to:
            raise _errors(("to", "前の宛先に、今選べる人がいません。メールの画面で宛先を選んで頼み直してください。"))
        job = mail_jobs.create_job(db, user, old.report_date, old.mode, to, key, previous_id=old.id,
                                   settings=settings)
        return 201, mail_json(job)

    return idempotency.run(db, user.id, key, "POST /api/mail/retry", work)


# ===== 日報の提出 =====


@router.post("/api/report/submit")
def submit_report(request: Request, body: dict = Body(...), ctx: WebContext = Depends(require_web),
                  db: Session = Depends(get_db), settings: Settings = Depends(get_settings)) -> Response:
    user = ctx.user
    if not user.report_required:
        raise ApiError(403, {"error": "report_not_required"})
    key = idempotency.require_key(request)

    def work() -> tuple[int, Any]:
        existing = db.scalars(select(DailySubmission).where(DailySubmission.idempotency_key == key,
                                                            DailySubmission.user_id == user.id)).first()
        if existing is not None:
            return 200, _submit_answer(existing)
        d = _date_param(body.get("date"))
        # section: "prev"（前日の報告の行。今までどおり）か "today"（当日の分を帰る前に出す。2026-12-10 追加）
        section = body.get("section") or "prev"
        if section not in ("prev", "today"):
            raise _errors(("section", "提出する分が正しくありません。"))
        if section == "today" and d != today_jst():
            raise _errors(("date", "当日の分は、その日のうちに提出してください。"))
        rows = body.get("rows")
        if not isinstance(rows, list) or not rows:
            raise _errors(("rows", "提出する行がありません。"))
        if not user.worker_code:
            raise _errors(("workerCode", "作業員コードが登録されていません。管理者に連絡してください。"))
        errs: list[dict] = []
        items: list[WorkItem] = []
        entries: list[dict] = []
        # 行に FOR UPDATE をかけて読む。同じ行の提出が 2 本同時に来ても、後の方は先の方の commit を待ってから
        # 「送っている途中（423）」を見る（SQLite では何もしない）。
        wanted: list[uuid.UUID | None] = []
        for r in rows:
            try:
                wanted.append(uuid.UUID(str((r if isinstance(r, dict) else {}).get("itemId") or "")))
            except ValueError:
                wanted.append(None)
        found = {i.id: i for i in db.scalars(
            select(WorkItem).where(WorkItem.id.in_([w for w in wanted if w]), WorkItem.user_id == user.id,
                                   WorkItem.deleted_at.is_(None))
            .order_by(WorkItem.id).with_for_update().execution_options(populate_existing=True))}
        seen: set[uuid.UUID] = set()
        for idx, r in enumerate(rows):
            r = r if isinstance(r, dict) else {}
            item = found.get(wanted[idx]) if wanted[idx] else None
            if item is None:
                errs.append({"field": f"rows[{idx}].itemId", "message": "行が見つかりません。"})
                continue
            if item.id in seen:
                errs.append({"field": f"rows[{idx}].itemId", "message": "同じ行が 2 回入っています。"})
                continue
            seen.add(item.id)
            if item.section != section or item.report_date != d:
                errs.append({"field": f"rows[{idx}].itemId",
                             "message": "この日の本日の作業の行ではありません。" if section == "today"
                             else "この日の前日の報告の行ではありません。"})
                continue
            if _locked(db, item):
                raise ApiError(423, {"error": "submitted"})
            code, _master, e = _kouban(db, r.get("kouban") if "kouban" in r else item.kouban)
            gyomu_no, e2 = _gyomu(db, user, r.get("gyomuNo") if "gyomuNo" in r else item.gyomu_no)
            hours, _label, e3 = _hours(r.get("hours") if "hours" in r else item.hours, None)
            for f, m in e + e2 + e3:
                errs.append({"field": f"rows[{idx}].{f}", "message": m})
            if not code and not e:
                errs.append({"field": f"rows[{idx}].kouban",
                             "message": "工番が入っていません。作業日報アプリには工番が要ります。工番を入れてください。"})
            if not gyomu_no:
                errs.append({"field": f"rows[{idx}].gyomuNo", "message": "業務を選んでください。"})
            if hours is None:
                errs.append({"field": f"rows[{idx}].hours", "message": "時間を入れてください。"})
            remark = normalize_remark(r.get("remark"))
            if errs:
                continue
            items.append(item)
            entries.append({"kouban": code or "", "gyomuNo": gyomu_no, "hours": hours_value(hours),
                            "remark": remark})
        if errs:
            raise ApiError(400, {"errors": errs})
        now = now_utc()
        for item, entry in zip(items, entries):
            changed = item.gyomu_no != entry["gyomuNo"] or hours_value(item.hours) != entry["hours"]
            if changed:
                if hours_value(item.hours) != entry["hours"]:
                    item.hours = Decimal(str(entry["hours"]))
                    item.hours_label = None
                item.gyomu_no = entry["gyomuNo"]
                item.row_version += 1
                item.updated_at = now
        sub_id = uuid.uuid4()
        external_ref = nippo.build_external_ref(sub_id, ymd(d))
        payload = {
            "body": {"externalRef": external_ref, "workDate": ymd(d), "workerCode": user.worker_code,
                     "entries": entries},
            "itemIds": [str(i.id) for i in items],
        }
        # その場で 1 回送る間は、worker の再試行に拾わせない（commit の後、送り終わる前に worker が送らないように）
        sub = DailySubmission(id=sub_id, user_id=user.id, work_date=d, external_ref=external_ref,
                              idempotency_key=key, status="pending", payload=payload, attempts=0, created_at=now,
                              next_attempt_at=now + nippo.SYNC_HOLD)
        db.add(sub)
        db.flush()
        for item in items:
            item.submission_id = sub_id  # 送り終わるまで行を鍵にする（failed で外れる）
        db.commit()  # 送る前に記録を残す（送った後に落ちても worker が続きをする）
        nippo.send_once(db, sub, settings)
        db.flush()
        return 200, _submit_answer(sub)

    return idempotency.run(db, user.id, key, "POST /api/report/submit", work)


def normalize_remark(value: Any) -> str:
    """受け口は備考の改行・制御文字を拒み、1000 字までにする。改行と制御文字（タブ以外）は空白にし、長さを切る。"""
    out = []
    for ch in str(value or ""):
        if ch in "\r\n  " or (ch != "\t" and unicodedata.category(ch) == "Cc"):
            ch = " "
        out.append(ch)
    return "".join(out).strip()[:nippo.REMARK_MAX]


def _submit_answer(sub: DailySubmission) -> dict:
    resp = sub.response if isinstance(sub.response, dict) else {}
    return {"status": sub.status, "submittedAt": iso_jst(sub.sent_at),
            "error": sub.last_error if sub.status != "sent" else None,
            "rowErrors": resp.get("errors", []) if sub.status == "failed" else []}


# ===== これまでの記録 =====


@router.get("/api/history")
def history(before: str | None = None, limit: int = 14, ctx: WebContext = Depends(require_web),
            db: Session = Depends(get_db)) -> dict:
    user = ctx.user
    limit = max(1, min(int(limit or 14), HISTORY_MAX))
    start = _date_param(before, "before", default=today_jst() + timedelta(days=1))
    earliest = db.scalar(select(func.min(WorkItem.report_date)).where(WorkItem.user_id == user.id,
                                                                      WorkItem.deleted_at.is_(None)))
    earliest_mail = db.scalar(select(func.min(MailJob.report_date)).where(MailJob.user_id == user.id))
    floor = min([d for d in (earliest, earliest_mail) if d is not None], default=None)
    cal = rules.calendar_map(db, (floor or start) - timedelta(days=400), start)
    days: list[dict] = []
    cur = start
    next_before = None
    while floor is not None and cur > floor and len(days) < limit:
        cur -= timedelta(days=1)
        if not rules.is_working(cur, cal):
            continue
        prev = rules.previous_working_day(db, cur)
        today_count = _count(db, user, cur, "today")
        prev_count = _count(db, user, prev, "prev")
        submitted: bool | None = None
        if user.report_required and prev_count:
            unsent = db.scalar(select(func.count()).select_from(WorkItem).where(
                WorkItem.user_id == user.id, WorkItem.report_date == prev, WorkItem.section == "prev",
                WorkItem.deleted_at.is_(None), WorkItem.submitted_at.is_(None)))
            submitted = not unsent
        mail = db.scalars(select(MailJob.status).where(MailJob.user_id == user.id, MailJob.report_date == cur)
                          .order_by(MailJob.created_at.desc()).limit(1)).first()
        days.append({"date": ymd(cur), "kind": cal.get(cur), "todayCount": today_count, "prevCount": prev_count,
                     "submitted": submitted, "mailStatus": mail})
        next_before = ymd(cur)
    if floor is None or cur <= floor:
        next_before = None
    return {"days": days, "nextBefore": next_before}


def _count(db: Session, user: User, d: date, section: str) -> int:
    return int(db.scalar(select(func.count()).select_from(WorkItem).where(
        WorkItem.user_id == user.id, WorkItem.report_date == d, WorkItem.section == section,
        WorkItem.deleted_at.is_(None))) or 0)
