"""日報の提出（実装仕様 8 章）。作業日報アプリの受け口 POST {NIPPO_API_BASE}/api/integrations/submissions へ送る。

受け口の決まり（D:\\projects\\sagyo-nippo-app\\docs\\integration-api-teamtask.md）:
- 本文 {externalRef, workDate, workerCode, entries:[{kouban, gyomuNo|gyomuId, hours, remark}]}。dateConfirmed は送らない。
- ヘッダー Authorization: Bearer、X-Idempotency-Key（UUID）、Content-Type: application/json。
- 200 {ok, submissionId, entryIds} / 400 {ok:false, errors:[{field, entry, message}]}（entry は明細の並びの番号の文字）
  / 401 token 違い / 404 受け口が閉じている（token 未設定）/ 409 同じ key を処理中 / 5xx。
- gyomuNo はその作業員の候補の中で引かれる。決められない 400 のときは gyomuId で 1 回だけ送り直す。

扱い:
- 200 → sent。対象の work_items に submitted_at と submission_id を付ける。
- 400 → failed（行の鍵は外したまま）。errors の entry を行（itemId）に戻して画面に出す。
- 409 external_ref_taken → failed（人が見る）。
- 404・409（処理中）・5xx・通信の失敗・時間切れ → pending のまま。worker が 1・5・15・60 分で再試行（その後も 60 分ごと）。
- 401 → pending のまま（token の設定の誤り。管理画面に出る）。
- APP_ENV!=production: 送らずに {"dryRun": true} を記録して sent 扱い。
- NIPPO_SUBMIT_ENABLED=false（production）: 送らずに pending のまま（受け口ができるまで）。
"""
from __future__ import annotations

import logging
import uuid
from datetime import datetime, timedelta
from typing import Any, Callable

import httpx
from sqlalchemy import select
from sqlalchemy.orm import Session

from app import safety
from app.config import Settings, get_settings
from app.models import DailySubmission, MGyomu, User, WorkItem
from app.timeutil import now_utc

log = logging.getLogger(__name__)

SUBMIT_PATH = "/api/integrations/submissions"
SEND_TIMEOUT = 10.0
# その場で送る間（画面の提出・管理画面の再送）、worker の再試行に拾わせない時間（時間切れ＋余裕）
SYNC_HOLD = timedelta(seconds=SEND_TIMEOUT + 20)
REMARK_MAX = 1000  # 受け口の備考の上限（sagyo-nippo-app の validation.REMARK_MAX）
RETRY_DELAYS = (timedelta(minutes=1), timedelta(minutes=5), timedelta(minutes=15), timedelta(minutes=60))

# 試験で差し替える: (url, json, headers, timeout) → httpx.Response に似たもの
HTTP_POST: Callable[..., Any] | None = None


def _post(url: str, body: dict, headers: dict, timeout: float) -> Any:
    if HTTP_POST is not None:
        return HTTP_POST(url, json=body, headers=headers, timeout=timeout)
    return httpx.post(url, json=body, headers=headers, timeout=timeout)


def next_delay(attempts: int) -> timedelta:
    return RETRY_DELAYS[min(max(attempts, 1), len(RETRY_DELAYS)) - 1]


def build_external_ref(submission_id: uuid.UUID, work_date: str) -> str:
    return f"teamtask:{submission_id}:{work_date}"


def _gyomu_id_for(db: Session, user: User, gyomu_no: str) -> str | None:
    """業務NO → 業務ＩＤ（本人の部署で 1 つに決まるときだけ）。"""
    ids = [r for r in db.scalars(select(MGyomu.id).where(MGyomu.no == gyomu_no, MGyomu.dept == user.dept))]
    return ids[0] if len(ids) == 1 else None


def _row_errors(sub: DailySubmission, errors: list[dict]) -> list[dict]:
    """受け口の errors の entry（明細の並びの番号）を、こちらの行（itemId）に戻す。"""
    item_ids = list((sub.payload or {}).get("itemIds") or [])
    out = []
    for e in errors or []:
        if not isinstance(e, dict):
            continue
        entry = e.get("entry")
        item_id = None
        try:
            if entry is not None and str(entry).strip() != "":
                idx = int(str(entry))
                if 0 <= idx < len(item_ids):
                    item_id = item_ids[idx]
        except ValueError:
            item_id = None
        out.append({"itemId": item_id, "entry": entry, "field": e.get("field"), "message": e.get("message") or ""})
    return out


def _mark_sent(db: Session, sub: DailySubmission, response: Any, now: datetime) -> None:
    sub.status = "sent"
    sub.response = response
    sub.sent_at = now
    sub.last_error = None
    sub.next_attempt_at = None
    ids = [uuid.UUID(i) for i in (sub.payload or {}).get("itemIds") or []]
    if ids:
        for item in db.scalars(select(WorkItem).where(WorkItem.id.in_(ids))):
            item.submitted_at = now
            item.submission_id = sub.id
            item.row_version += 1
            item.updated_at = now


def _keep_pending(sub: DailySubmission, error: str, now: datetime, response: Any = None) -> None:
    sub.status = "pending"
    sub.last_error = error[:2000]
    if response is not None:
        sub.response = response
    sub.next_attempt_at = now + next_delay(sub.attempts)


def send_once(db: Session, sub: DailySubmission, settings: Settings | None = None,
              now: datetime | None = None) -> DailySubmission:
    """1 回送る（安全装置つき）。状態を書き換えるだけで commit しない。"""
    s = settings or get_settings()
    now = now or now_utc()
    if sub.status != "pending":
        return sub
    if not s.is_production:
        sub.attempts += 1
        _mark_sent(db, sub, {"dryRun": True}, now)
        return sub
    if not safety.nippo_send_allowed(s):
        sub.last_error = "NIPPO_SUBMIT_ENABLED=false のため送っていません（受け口ができるまで待ちます）"
        sub.next_attempt_at = now + RETRY_DELAYS[0]
        return sub

    body = dict((sub.payload or {}).get("body") or {})
    headers = {
        "Authorization": "Bearer " + s.nippo_api_token,
        "X-Idempotency-Key": str(sub.idempotency_key),
        "Content-Type": "application/json",
    }
    url = s.nippo_api_base + SUBMIT_PATH
    sub.attempts += 1
    try:
        resp = _post(url, body, headers, SEND_TIMEOUT)
    except Exception as exc:  # noqa: BLE001 - 通信の失敗・時間切れは pending のまま再試行
        _keep_pending(sub, f"送れませんでした（{type(exc).__name__}）", now)
        return sub
    status = resp.status_code
    data = _json(resp)
    if status == 200:
        _mark_sent(db, sub, data, now)
        return sub
    if status == 400:
        errors = data.get("errors") if isinstance(data, dict) else None
        retried = _retry_with_gyomu_id(db, sub, errors or [])
        if retried:
            return send_once(db, sub, s, now)
        sub.status = "failed"
        sub.response = {"status": 400, "errors": _row_errors(sub, errors or [])}
        sub.last_error = "; ".join(e.get("message", "") for e in (errors or []) if isinstance(e, dict))[:2000] \
            or "作業日報アプリが受け付けませんでした"
        sub.next_attempt_at = None
        return sub
    if status == 409 and isinstance(data, dict) and data.get("error") == "external_ref_taken":
        # その印がアプリ以外の提出に使われている。待っても通らないので人が見る。
        sub.status = "failed"
        sub.response = {"status": 409, "error": "external_ref_taken"}
        sub.last_error = "作業日報アプリで、この提出の印がほかの提出に使われています（409）"
        sub.next_attempt_at = None
        return sub
    if status == 404:
        _keep_pending(sub, "作業日報アプリの受け口がまだ開いていません（404）", now, {"status": 404})
    elif status == 401:
        _keep_pending(sub, "作業日報アプリの token が違います（401）。NIPPO_API_TOKEN を確かめてください", now,
                      {"status": 401})
    else:
        _keep_pending(sub, f"作業日報アプリの応答が {status} でした", now, {"status": status})
    return sub


def _json(resp: Any) -> Any:
    try:
        return resp.json()
    except Exception:  # noqa: BLE001
        return {}


def _retry_with_gyomu_id(db: Session, sub: DailySubmission, errors: list) -> bool:
    """gyomuNo の誤りがある明細を gyomuId に変えられたら True（1 回だけ）。"""
    payload = dict(sub.payload or {})
    if payload.get("gyomuIdRetried"):
        return False
    bad = {str(e.get("entry")) for e in errors if isinstance(e, dict) and e.get("field") == "gyomuNo"}
    if not bad or len(bad) != len([e for e in errors if isinstance(e, dict)]):
        return False
    user = db.get(User, sub.user_id)
    body = dict(payload.get("body") or {})
    entries = [dict(e) for e in body.get("entries") or []]
    for idx in bad:
        if not idx.isdigit() or int(idx) >= len(entries):
            return False
        entry = entries[int(idx)]
        gid = _gyomu_id_for(db, user, str(entry.get("gyomuNo") or "")) if user else None
        if not gid:
            return False
        entry.pop("gyomuNo", None)
        entry["gyomuId"] = gid
    body["entries"] = entries
    payload["body"] = body
    payload["gyomuIdRetried"] = True
    sub.payload = payload
    # 本文が変わるので冪等キーを新しくする（受け口は 400 のキーを残さないので同じでもよいが、明示する）
    sub.idempotency_key = uuid.uuid4()
    return True


def is_validation_failure(sub: DailySubmission) -> bool:
    """作業日報アプリが内容を受け付けなかった（400）提出。同じ内容で送り直しても通らない。"""
    resp = sub.response if isinstance(sub.response, dict) else {}
    return sub.status == "failed" and resp.get("status") == 400


def resend_blocker(db: Session, sub: DailySubmission) -> str | None:
    """管理画面の再送を止める理由（無ければ None）。対象の行に FOR UPDATE をかける（commit まで持つ）。"""
    if is_validation_failure(sub):
        return "作業日報アプリが内容を受け付けなかった提出（400）は再送できません。社員が行を直して、もう一度提出します。"
    ids = [uuid.UUID(i) for i in (sub.payload or {}).get("itemIds") or []]
    if not ids:
        return "この提出には行がありません。"
    items = {i.id: i for i in db.scalars(
        select(WorkItem).where(WorkItem.id.in_(ids)).with_for_update().execution_options(populate_existing=True))}
    for iid in ids:
        item = items.get(iid)
        if item is None or item.deleted_at is not None:
            return "この提出の行が削除されています。社員がもう一度提出します。"
        if item.submitted_at is not None:
            return "この提出の行は、すでに作業日報アプリへ提出済みです（二重に入るため再送しません）。"
        if item.submission_id != sub.id:
            return "この提出の行は、社員がやり直した別の提出に入っています（二重に入るため再送しません）。"
        if sub.status == "failed" and item.updated_at > sub.created_at:
            return "失敗の後に行が直されています。古い内容で送らないよう、社員がもう一度提出します。"
    return None


def retry_due(db: Session, now: datetime | None = None, settings: Settings | None = None) -> dict:
    """worker の nippo_retry: pending で再試行の時刻が来たものを送る。commit は呼び出し側。"""
    now = now or now_utc()
    rows = db.scalars(
        select(DailySubmission).where(DailySubmission.status == "pending",
                                      (DailySubmission.next_attempt_at.is_(None))
                                      | (DailySubmission.next_attempt_at <= now))
        .order_by(DailySubmission.created_at).limit(50).with_for_update(skip_locked=True)
        .execution_options(populate_existing=True)
    ).all()
    counts = {"sent": 0, "failed": 0, "pending": 0}
    for sub in rows:
        send_once(db, sub, settings, now)
        counts[sub.status] += 1
        db.flush()
    return counts
