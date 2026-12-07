"""ステージングの受け入れテスト（api コンテナの中で動かす。参照実装の型）。

  docker compose exec -T api env PYTHONPATH=/app python - < tools/qa/acceptance.py

- APP_ENV=staging でなければ何もしない（本番で動かさない）。
- 受け入れ用の社員（【受け入れテスト】）を 1 人作り、登録コード → 端末 → 画面のセッションの順に
  http://localhost:8000 の API を一通り呼ぶ。終わったらその社員の行・端末・セッションを消す。
- メールは下書きの依頼を作るだけ（PC のアプリが取りに来ないよう、作ったらすぐ failed にして消す）。
- 日報の提出は staging なので dryRun（作業日報アプリへは送らない）。
"""
import sys
import time
import uuid

import httpx
from sqlalchemy import delete, select

from app import device_auth
from app.config import get_settings
from app.db import get_sessionmaker
from app.models import (AuditLog, DailySubmission, Device, DeviceTicket, IdempotencyKey, MailEvent, MailJob,
                        RegistrationCode, User, WebSession, WorkItem)
from app.timeutil import now_utc, today_jst

S = get_settings()
if S.app_env != "staging":
    sys.exit("staging でだけ動かします")

db = get_sessionmaker()()
now = now_utc()
user = User(name="【受け入れテスト】", email=f"qa-{uuid.uuid4().hex[:8]}@lineworks.co.jp", worker_code=None,
            dept="機械設計", report_required=False, is_recipient=False, active=True, display_order=999,
            created_at=now, updated_at=now)
db.add(user)
db.commit()
code = device_auth.new_registration_code(db, user, "acceptance")
db.commit()

c = httpx.Client(base_url="http://localhost:8000", timeout=60, headers={"X-Forwarded-Proto": "https"})
results = []


def check(name, cond, detail=""):
    results.append((name, bool(cond)))
    print(("OK  " if cond else "NG  ") + name + ("  [" + str(detail)[:400] + "]" if not cond else ""))


def idem():
    return {"Idempotency-Key": str(uuid.uuid4())}


try:
    r = c.get("/healthz")
    check("healthz", r.status_code == 200 and r.json() == {"ok": True, "env": "staging"}, r.text)
    check("画面 API はセッションなしで 401", c.get("/api/me").status_code == 401)
    check("/auth/check はセッションなしで 401", c.get("/auth/check").status_code == 401)

    r = c.post("/api/device/register", json={"code": code, "machineName": "QA", "outlookAccounts": [user.email],
                                             "appVersion": "0.0.0"})
    check("端末の登録", r.status_code == 200, r.text)
    token = r.json()["deviceToken"]
    bearer = {"Authorization": "Bearer " + token}
    check("同じコードは 2 回使えない", c.post("/api/device/register", json={"code": code}).status_code == 400)
    r = c.post("/api/agent/heartbeat", headers=bearer, json={"appVersion": "0.0.0", "outlookOk": True,
                                                             "outlookAccounts": [user.email]})
    check("heartbeat", r.status_code == 200 and r.json()["pollSeconds"] == 10, r.text)
    check("claim（依頼なし）は 204", c.post("/api/agent/claim", headers=bearer, json={}).status_code == 204)

    url = c.post("/api/device/session", headers=bearer).json()["url"]
    r = c.get(url.split(S.public_origin, 1)[1], follow_redirects=False)
    check("/auth/device で画面へ", r.status_code == 302 and r.headers["location"].startswith("/app"), r.text)
    # クッキーは Secure なので http://localhost では自動で送られない。ヘッダーで渡す。
    c.cookies.clear()
    c.headers["Cookie"] = r.headers["set-cookie"].split(";", 1)[0]
    check("/auth/check はセッションありで 204", c.get("/auth/check").status_code == 204)
    me = c.get("/api/me").json()
    c.headers["X-TT-CSRF"] = me["csrf"]
    check("/api/me", me["user"]["name"] == "【受け入れテスト】" and me["today"] == today_jst().isoformat(), me)
    m = c.get("/api/masters").json()
    check("マスタ（工番が入っている）", len(m["koban"]) > 0, len(m["koban"]))

    t = time.perf_counter()
    day = c.get("/api/day").json()
    check("/api/day", day["date"] == me["today"] and day["prevDate"] == me["prevWorkingDay"], day)
    r = c.post("/api/items", headers=idem(), json={"date": me["today"], "section": "today", "detail": "受け入れ",
                                                   "hoursLabel": "1時間"})
    check("行を足す", r.status_code == 201, r.text)
    item = r.json()
    r = c.patch(f"/api/items/{item['id']}", json={"detail": "受け入れ（直した）", "rowVersion": 1})
    check("行を直す", r.status_code == 200 and r.json()["rowVersion"] == 2, r.text)
    check("古い版は 409", c.patch(f"/api/items/{item['id']}", json={"detail": "x", "rowVersion": 1})
          .status_code == 409)
    r = c.post(f"/api/items/{item['id']}/copy", json={"to": "prev"})
    check("前日へコピー", r.status_code == 201, r.text)
    pv = c.get("/api/mail/preview").json()
    check("メールの見本", "受け入れ（直した）" in pv["body"], pv)
    check("CSRF が無いと 403", c.post("/api/items", headers={**idem(), "X-TT-CSRF": "x"},
                                     json={"date": me["today"], "section": "today", "detail": "x"})
          .status_code == 403)
    check("履歴", c.get("/api/history?limit=3").status_code == 200)
    check("AI（鍵が無ければ 503、あれば 200）",
          c.post("/api/ai/parse", json={"text": "承認図 2 時間"}).status_code in (200, 503))
    check("提出は日報なしの人だと 403", c.post("/api/report/submit", headers=idem(),
                                              json={"date": day["prevDate"], "rows": []}).status_code == 403)
    print("画面 API ひと回り: %.0f ms" % ((time.perf_counter() - t) * 1000))
finally:
    uid = user.id
    jobs = [j.id for j in db.scalars(select(MailJob).where(MailJob.user_id == uid))]
    if jobs:
        db.execute(delete(MailEvent).where(MailEvent.mail_job_id.in_(jobs)))
    for model in (MailJob, WorkItem, DailySubmission, WebSession, DeviceTicket, RegistrationCode, IdempotencyKey):
        db.execute(delete(model).where(model.user_id == uid))
    db.execute(delete(Device).where(Device.user_id == uid))
    db.execute(delete(AuditLog).where(AuditLog.actor == f"user:{uid}"))
    db.execute(delete(User).where(User.id == uid))
    db.commit()

ng = [n for n, ok in results if not ok]
print(f"\n{len(results) - len(ng)}/{len(results)} OK")
sys.exit(1 if ng else 0)
