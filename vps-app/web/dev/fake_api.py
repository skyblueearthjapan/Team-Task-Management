"""画面（vps-app/web/static/app/）を手元で試すための、にせの API サーバー。

Python の標準ライブラリだけで動く。データはメモリの中だけ（止めると消える）。
API の形は docs/vps-implementation-spec.md 4 章のとおり。本物の API（担当 B）の代わりにはならない。

使い方:
    python vps-app/web/dev/fake_api.py            # http://127.0.0.1:8765/
    python vps-app/web/dev/fake_api.py --port 9000 --today 2026-12-07

開き方:
    http://127.0.0.1:8765/dev/login?user=imaizumi   日報ありの人（機械設計）として開く
    http://127.0.0.1:8765/dev/login?user=morishita  メールだけの人（在庫管理）として開く
    http://127.0.0.1:8765/dev/logout                セッションを消す（「PC のアプリから開いてください。」を見る）

試すための切り替え（GET。いくつでも並べられる。今の値は /dev/state）:
    /dev/set?mailFail=1        次に頼むメールを失敗させる
    /dev/set?outlook=0         PC のアプリ（Outlook）を止める。止めている間のメールは送信待ちのまま
    /dev/set?submit=pending    日報の提出を pending にする（8 秒後に sent になる）。failed・error400 も選べる
    /dev/set?ai=disabled       AI 補助を 503 にする。ai=rate で 429
    /dev/set?latency=800       すべての API の答えを遅らせる（ミリ秒）
    /dev/bump?id=<itemId>      行の版を 1 つ上げる（次の保存で 409 を見る）
    /dev/rotate-csrf           CSRF の値を変える（画面が /api/me で取り直して 1 回やり直すかを見る）
    /dev/reset                 データを最初に戻す
"""
from __future__ import annotations

import argparse
import datetime as dt
import json
import mimetypes
import re
import secrets
import threading
import time
import uuid
from http import HTTPStatus
from http.cookies import SimpleCookie
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import parse_qs, urlparse

STATIC_DIR = (Path(__file__).resolve().parent.parent / "static" / "app").resolve()
JST = dt.timezone(dt.timedelta(hours=9))
LOCK = threading.RLock()

# ---------------------------------------------------------------- 見本のマスタ
KOBAN = [
    {"code": "LW25041", "customer": "住友建機㈱", "product": "油圧ディスクブレーキ HB6000"},
    {"code": "LW25038", "customer": "東和精機㈱", "product": "旋回減速機 SR-420"},
    {"code": "LW25052", "customer": "北陸油圧工業㈱", "product": "ウインチドラム WD-12"},
    {"code": "LW24117", "customer": "丸山産機㈱", "product": "走行モーター TM-35 改造"},
    {"code": "LW25060", "customer": "三和ブレーキ㈱", "product": "ブレーキ試験台 BT-2"},
    {"code": "LW-2501", "customer": "社内", "product": "設備保全"},
]
GYOMU = [
    {"no": "6421", "name": "構想設計", "dept": "機械設計", "description": "構想図・仕様の検討"},
    {"no": "6423", "name": "詳細設計", "dept": "機械設計", "description": "詳細設計・強度計算"},
    {"no": "6425", "name": "組立図作成", "dept": "機械設計", "description": ""},
    {"no": "6427", "name": "部品図作成", "dept": "機械設計", "description": ""},
    {"no": "6430", "name": "設計変更対応", "dept": "機械設計", "description": ""},
    {"no": "6440", "name": "打合せ・客先対応", "dept": "機械設計", "description": ""},
    {"no": "6450", "name": "社内業務（一般）", "dept": "機械設計", "description": ""},
    {"no": "7102", "name": "盤図作成", "dept": "電気設計", "description": ""},
]
USERS = {
    "imaizumi": {"name": "今泉", "email": "imaizumi@example.co.jp", "dept": "機械設計", "workerCode": "0101", "reportRequired": True},
    "morishita": {"name": "森下", "email": "morishita@example.co.jp", "dept": "在庫管理", "workerCode": "0307", "reportRequired": False},
}
RECIPIENTS = [
    {"name": "田村 社長", "email": "tamura@example.co.jp", "key": "tamura"},
    {"name": "今泉", "email": "imaizumi@example.co.jp", "key": "imaizumi"},
    {"name": "森下", "email": "morishita@example.co.jp", "key": "morishita"},
    {"name": "佐藤", "email": "sato@example.co.jp", "key": "sato"},
    {"name": "鈴木", "email": "suzuki@example.co.jp", "key": "suzuki"},
    {"name": "中村", "email": "nakamura@example.co.jp", "key": "nakamura"},
]
CAL = {"2026-12-05": "出勤土曜", "2026-11-23": "祝日", "2026-11-03": "祝日", "2026-09-21": "祝日", "2026-09-22": "祝日", "2026-09-23": "祝日"}
HOUR_LABELS = {"0.5時間": 0.5, "1時間": 1, "2時間": 2, "3時間": 3, "半日（午前）": 4, "半日（午後）": 4}

# ---------------------------------------------------------------- 状態
CFG = {"today": "2026-12-07"}
FLAGS = {"mailFail": False, "outlook": True, "submit": "sent", "ai": "ok", "latency": 0}
DB: dict = {}


def pdate(s: str) -> dt.date:
    return dt.date.fromisoformat(s)


def day_kind(s: str) -> str:
    if s in CAL:
        return CAL[s]
    return "休日" if pdate(s).weekday() >= 5 else "出勤"


def is_work(s: str) -> bool:
    return day_kind(s) in ("出勤", "出勤土曜")


def prev_work(s: str) -> str:
    d = pdate(s) - dt.timedelta(days=1)
    for _ in range(40):
        if is_work(d.isoformat()):
            break
        d -= dt.timedelta(days=1)
    return d.isoformat()


def now_iso() -> str:
    return dt.datetime.now(JST).replace(microsecond=0).isoformat()


def at_iso(date: str, hm: str) -> str:
    return f"{date}T{hm}:00+09:00"


def normalize_koban(s) -> str:
    if s is None:
        return ""
    s = str(s).strip()
    if s in ("", "（一般作業）", "一般作業"):
        return ""
    s = "".join(chr(ord(c) - 0xFEE0) if ("Ａ" <= c <= "Ｚ" or "ａ" <= c <= "ｚ" or "０" <= c <= "９") else c for c in s)
    s = re.sub(r"[ー－―‐‑–—−]", "-", s)
    return s.upper().strip()


# ---------------------------------------------------------------- 見本データ
PLAN_IMAIZUMI = [
    [("LW24117", "6427", 4, 4.5, "走行モーター 部品図（ハウジング）", 1), ("LW25041", "6421", 3, 3, "ブレーキ 構想レビュー指摘の整理", 0), ("", "6450", 1, 0.5, "図面管理システムへの登録", 0)],
    [("LW24117", "6427", "半日（午前）", 4, "走行モーター 部品図（カバー・シャフト）", 1), ("LW25041", "6423", 3, 3.5, "キャリパー部 詳細設計の着手", 1), ("", "6440", 1, 1, "週次の設計打合せ", 0)],
    [("LW25052", "6421", "半日（午前）", 4, "ウインチドラム 構想設計の着手", 1), ("LW25041", "6423", 3, 3, "キャリパー部 強度計算の準備", 1), ("", "6440", 1, 1, "週次の設計打合せ", 0)],
    [("LW25038", "6430", 3, 3, "減速機ケース 設計変更の検討", 1), ("LW25041", "6423", 3, 4, "キャリパー部 強度計算", 1), ("", "6440", 1, 1, "DR の事前打合せ", 0)],
    [("LW25038", "6440", 3, 3, "旋回減速機 客先打合せ（Web）と議事録", 0), ("LW25041", "6423", "半日（午後）", 4.5, "キャリパー部 詳細設計", 1)],
]
PLAN_MORISHITA = [
    [("", "", 3, 3, "部品の入出庫処理", 0), ("", "", "半日（午後）", None, "月末棚卸しの準備（棚札の印刷）", 1), ("LW25041", "", 1, 1, "購入部品の受入れ確認", 0)],
    [("", "", "半日（午前）", 4, "発注点の見直し（電気部品）", 1), ("", "", 2, None, "部品の入出庫処理", 0)],
    [("", "", 3, 3, "不動在庫のリスト作成", 0), ("LW25052", "", 2, 2, "ウインチドラム用 鋼材の手配", 0)],
]


def new_item(user, date, section, pos, kouban, detail, hours=None, label=None, continued=False, gyomu=None, submitted_at=None, legacy=None):
    k = normalize_koban(kouban)
    return {
        "id": str(uuid.uuid4()), "user": user, "date": date, "section": section, "position": pos,
        "kouban": k or None, "detail": detail, "hours": hours, "hoursLabel": label, "legacyDuration": legacy,
        "continued": bool(continued), "gyomuNo": gyomu or None, "submittedAt": submitted_at,
        "rowVersion": 1, "deleted": False,
    }


def seed():
    DB.clear()
    DB.update({"items": {}, "subs": [], "mail": [], "idem": {}, "sessions": {}, "events": []})
    today = CFG["today"]
    for user, plan in (("imaizumi", PLAN_IMAIZUMI), ("morishita", PLAN_MORISHITA)):
        rr = USERS[user]["reportRequired"]
        # 今日から 90 稼働日ぶん、さかのぼって作る（「前の 2 週間」を何度も押して試せるように）
        d = today
        days = []
        for _ in range(90):
            d = prev_work(d)
            days.append(d)
        for n, day in enumerate(days):
            rows = plan[n % len(plan)]
            nxt = today if n == 0 else days[n - 1]  # この日の「前日の報告」は次の稼働日に書く
            for pos, (k, g, plan_h, act_h, detail, cont) in enumerate(rows, start=1):
                label = plan_h if isinstance(plan_h, str) else None
                hours = HOUR_LABELS[label] if label else plan_h
                if n >= 60 and pos == 1:
                    # 古い移行データには「2日」のような元の期間だけが残っている
                    DB_add(new_item(user, day, "today", pos, k, detail, None, None, legacy="2日"))
                else:
                    DB_add(new_item(user, day, "today", pos, k, detail, hours, label))
                if n == 0:
                    continue  # 前の稼働日の「前日の報告」は今日の画面で入れるので、ここでは作らない（下で作る）
                submitted = None
                sub_id = None
                if rr and n % 4 != 2:
                    submitted = at_iso(nxt, f"08:{30 + n % 25:02d}")
                if submitted and pos == 1:
                    sub_id = str(uuid.uuid4())
                    DB["subs"].append({"id": sub_id, "user": user, "workDate": day, "status": "sent", "submittedAt": submitted})
                DB_add(new_item(user, day, "prev", pos, k, detail, act_h, None, cont, g if rr else None, submitted))
            # その日のメール
            if n % 5 != 3:
                mode = "draft" if n % 3 == 0 else "send"
                job = make_job(user, day, mode, [r["email"] for r in recipients_for(user)], at_iso(day, f"08:{40 + n % 15:02d}"))
                job["subject"] = subject_for(user, day)
                job["_lazyBody"] = True  # 本文は items がそろってから作る（下の仕上げ）
                if n % 7 == 4:
                    job["status"] = "failed"
                    job["error"] = "Outlook が応答しませんでした。"
                    retry = make_job(user, day, mode, job["to"], at_iso(day, f"08:{56:02d}"))
                    retry["previousId"] = job["id"]
                    retry["subject"] = job["subject"]
                    retry["_lazyBody"] = True
                    retry["status"] = "drafted" if mode == "draft" else "sent"
                    retry["processedAt"] = retry["createdAt"]
                    DB["mail"].append(job)
                    DB["mail"].append(retry)
                else:
                    job["status"] = "drafted" if mode == "draft" else "sent"
                    job["processedAt"] = job["createdAt"]
                    DB["mail"].append(job)
        # 今日の画面の初めの状態
        pdy = days[0]
        if rr:
            todays = [("LW25041", "キャリパー部の強度計算（計算書の仕上げ）", 3, None), ("LW25038", "減速機ケース 設計変更図の出図準備", 4, "半日（午後）"), ("", "設計審査（DR）資料の準備", 1, "1時間")]
            prevs = [("LW25041", "6423", 4, "キャリパー部の強度計算", 1), ("LW25038", "6430", 2.5, "減速機ケースの設計変更・図面修正", 0), ("LW-2501", "6440", 0.5, "週次の設計打合せ", 0)]
        else:
            todays = [("", "発注点の見直し（電気部品）のまとめ", 4, "半日（午前）"), ("", "部品の入出庫処理", 2, "2時間"), ("LW25041", "ブレーキ部品の出庫", 1, "1時間")]
            prevs = [("", "", 3, "発注点の見直し（電気部品）", 1), ("LW25060", "", None, "試験台用 計測機器の貸出し手続き", 0), ("", "", 2, "部品の入出庫処理", 0)]
        for pos, (k, detail, h, label) in enumerate(todays, start=1):
            DB_add(new_item(user, today, "today", pos, k, detail, h, label))
        for pos, (k, g, h, detail, cont) in enumerate(prevs, start=1):
            DB_add(new_item(user, pdy, "prev", pos, k, detail, h, None, cont, g or None))
    for j in DB["mail"]:
        if j.pop("_lazyBody", False):
            j["body"] = build_body(j["user"], j["date"])


def DB_add(item):
    DB["items"][item["id"]] = item


def recipients_for(user):
    return [{"name": r["name"], "email": r["email"]} for r in RECIPIENTS if r["key"] != user]


def make_job(user, date, mode, to, created=None):
    return {
        "id": str(uuid.uuid4()), "user": user, "date": date, "mode": mode, "status": "pending",
        "to": list(to), "subject": "", "body": "", "error": None,
        "createdAt": created or now_iso(), "processedAt": None, "previousId": None,
        "_t": time.time(), "_fail": False,
    }


# ---------------------------------------------------------------- 時間で進むもの（Outlook と作業日報アプリのふり）
def tick():
    t = time.time()
    for j in DB["mail"]:
        if j["status"] == "pending" and FLAGS["outlook"] and t - j["_t"] > 2:
            j["status"] = "claimed"
            j["_t"] = t
        elif j["status"] == "claimed" and t - j["_t"] > 2:
            if j["_fail"]:
                j["status"] = "failed"
                j["error"] = "Outlook で下書きを作れませんでした（見本の失敗）。"
            else:
                j["status"] = "drafted" if j["mode"] == "draft" else "sent"
            j["processedAt"] = now_iso()
    for s in DB["subs"]:
        if s["status"] == "pending" and t - s.get("_t", t) > 8:
            s["status"] = "sent"
            s["submittedAt"] = now_iso()
            for it in DB["items"].values():
                if it.get("_subPending") == s["id"]:
                    it["submittedAt"] = s["submittedAt"]
                    it.pop("_subPending", None)


# ---------------------------------------------------------------- 答えの形
def gyomu_name(no):
    for g in GYOMU:
        if g["no"] == no:
            return g["name"]
    return None


def item_out(it):
    k = next((x for x in KOBAN if x["code"] == it["kouban"]), None)
    return {
        "id": it["id"], "date": it["date"], "section": it["section"], "position": it["position"],
        "kouban": it["kouban"], "customer": k["customer"] if k else "", "product": k["product"] if k else "",
        "detail": it["detail"], "hours": it["hours"], "hoursLabel": it["hoursLabel"], "legacyDuration": it["legacyDuration"],
        "continued": it["continued"], "gyomuNo": it["gyomuNo"], "gyomuName": gyomu_name(it["gyomuNo"]),
        "submittedAt": it["submittedAt"], "rowVersion": it["rowVersion"],
    }


def job_out(j):
    return {k: j[k] for k in ("id", "date", "mode", "status", "to", "subject", "body", "error", "createdAt", "processedAt", "previousId")}


def items_of(user, date, section):
    rows = [it for it in DB["items"].values() if it["user"] == user and it["date"] == date and it["section"] == section and not it["deleted"]]
    return sorted(rows, key=lambda x: x["position"])


def submission_for(user, work_date):
    subs = [s for s in DB["subs"] if s["user"] == user and s["workDate"] == work_date]
    if not subs:
        return None
    s = subs[-1]
    return {"status": s["status"], "submittedAt": s.get("submittedAt")}


def day_out(user, date):
    pdy = prev_work(date)
    prev = items_of(user, pdy, "prev")
    return {
        "date": date, "prevDate": pdy,
        "today": [item_out(i) for i in items_of(user, date, "today")],
        "prev": [item_out(i) for i in prev],
        "prevHours": sum(float(i["hours"] or 0) for i in prev),
        "submission": submission_for(user, pdy) if USERS[user]["reportRequired"] else None,
        "todaySubmission": submission_for(user, date) if USERS[user]["reportRequired"] else None,
        "mail": [job_out(j) for j in DB["mail"] if j["user"] == user and j["date"] == date],
    }


def fmt_hours(h):
    h = float(h)
    return str(int(h)) if h == int(h) else str(h)


def mdw(s):
    d = pdate(s)
    return f"{d.month}/{d.day} ({'月火水木金土日'[d.weekday()]})"


def build_body(user, date):
    """spec 7 章の形（GAS の buildMailBody を写したもの）の見本。一字一句の確かめは担当 B のテストで行う。"""
    u = USERS[user]
    lines = ["田村社長", "関係各位", "", f"お疲れ様です。{u['name']} です。", "本日の業務をご報告いたします。", ""]
    dash = "　" + "―" * 27
    lines += [f"▼ {mdw(date)} の作業内容{dash}", ""]
    t = [i for i in items_of(user, date, "today") if i["detail"].strip()]
    if t:
        for n, it in enumerate(t, start=1):
            k = next((x for x in KOBAN if x["code"] == it["kouban"]), None)
            if it["kouban"]:
                lines.append(f"{n}. " + " ".join([it["kouban"]] + ([k["customer"], k["product"]] if k else [])))
            label = it["hoursLabel"] or (fmt_hours(it["hours"]) + "時間" if it["hours"] else "")
            tail = f"（予定工数: {label}）" if label else ""
            lines.append(("   " if it["kouban"] else f"{n}. ") + it["detail"].strip() + tail)
            lines.append("")
    else:
        lines += ["（なし）", ""]
    pdy = prev_work(date)
    lines += [f"▼ {mdw(pdy)} の作業報告{dash}", ""]
    p = [i for i in items_of(user, pdy, "prev") if i["detail"].strip()]
    if p:
        for n, it in enumerate(p, start=1):
            k = next((x for x in KOBAN if x["code"] == it["kouban"]), None)
            if it["kouban"]:
                lines.append(f"{n}. " + " ".join([it["kouban"]] + ([k["customer"], k["product"]] if k else [])))
            h = f"({fmt_hours(it['hours'])}時間)" if it["hours"] else ""
            lines.append(("   " if it["kouban"] else f"{n}. ") + it["detail"].strip() + h)
            lines.append("")
    else:
        lines.append("（なし）")
    lines.append("")
    rule = "-" * 59
    lines += ["以上、よろしくお願いいたします。", "", rule, "               株式会社ラインワークス", "　　　　　　　　　" + u["name"], "　　　　Mail:" + u["email"], rule]
    return "\n".join(lines)


def subject_for(user, date):
    return f"【技術部】{USERS[user]['name']} 業務報告 {date.replace('-', '/')}"


# ---------------------------------------------------------------- 入力の確かめ
def validate_item(body, partial=False, section="today"):
    errs = []
    if not partial or "detail" in body:
        d = str(body.get("detail") or "").strip()
        if not d:
            errs.append({"field": "detail", "message": "作業内容を入れてください。"})
        elif len(d) > 500:
            errs.append({"field": "detail", "message": "作業内容は 500 文字までです。"})
    if "hours" in body and body["hours"] not in (None, ""):
        try:
            h = float(body["hours"])
            if h < 0.5 or h > 24 or abs(h * 2 - round(h * 2)) > 1e-9:
                errs.append({"field": "hours", "message": "時間は 0.5 刻みで、0.5〜24 の間で入れてください。"})
        except (TypeError, ValueError):
            errs.append({"field": "hours", "message": "時間は数で入れてください。"})
    if "kouban" in body:
        k = normalize_koban(body.get("kouban"))
        if k and not any(x["code"] == k for x in KOBAN):
            errs.append({"field": "kouban", "message": f"工番 {k} は工番マスタにありません。"})
    if body.get("hoursLabel") and body["hoursLabel"] not in HOUR_LABELS:
        errs.append({"field": "hoursLabel", "message": "時間の札が正しくありません。"})
    if body.get("gyomuNo") and not gyomu_name(body["gyomuNo"]):
        errs.append({"field": "gyomuNo", "message": "業務 NO が業務マスタにありません。"})
    if not partial and body.get("section") not in ("today", "prev"):
        errs.append({"field": "section", "message": "区分は today か prev です。"})
    return errs


def apply_fields(it, body):
    for f in ("detail", "hours", "hoursLabel", "continued", "gyomuNo"):
        if f in body:
            v = body[f]
            if f == "detail":
                v = str(v).strip()
            if f == "hours":
                v = None if v in (None, "") else float(v)
            if f == "continued":
                v = bool(v)
            it[f] = v if v != "" else None
    if "kouban" in body:
        it["kouban"] = normalize_koban(body["kouban"]) or None
    if it["hoursLabel"]:
        it["hours"] = HOUR_LABELS[it["hoursLabel"]]


# ---------------------------------------------------------------- AI 補助のふり
def ai_parse(text):
    entries, unrec = [], []
    for line in re.split(r"\n|。", text or ""):
        line = line.strip()
        if not line:
            continue
        km = re.search(r"[A-Za-zＡ-Ｚａ-ｚ]{2}[-]?\d{4,5}", line)
        kouban = normalize_koban(km.group(0)) if km else ""
        if kouban and not any(x["code"] == kouban for x in KOBAN):
            unrec.append(kouban)
            kouban = ""
        hm = re.search(r"(\d+(?:\.\d+)?)\s*(?:時間|h)", line, re.I)
        label = "半日（午前）" if "午前" in line else "半日（午後）" if "午後" in line else None
        hours = 4 if label else (round(float(hm.group(1)) * 2) / 2 if hm else None)
        detail = re.sub(r"[A-Za-z]{2}-?\d{4,5}", "", line)
        detail = re.sub(r"(\d+(?:\.\d+)?)\s*(?:時間|h)", "", detail, flags=re.I)
        detail = re.sub(r"半日|午前|午後", "", detail)
        detail = re.sub(r"\s+", " ", detail).strip(" 、,") or line
        k = next((x for x in KOBAN if x["code"] == kouban), None)
        entries.append({"kouban": kouban, "customer": k["customer"] if k else "", "product": k["product"] if k else "",
                        "detail": detail, "hours": hours, "hoursLabel": label, "continued": "継続" in line})
    return {"entries": entries, "unrecognized": unrec}


# ---------------------------------------------------------------- HTTP
class Handler(BaseHTTPRequestHandler):
    server_version = "TeamTaskFake/1.0"

    def log_message(self, fmt, *args):  # 静かにする（失敗だけ出す）
        if args and str(args[1]).startswith(("4", "5")) and str(args[1]) not in ("401",):
            super().log_message(fmt, *args)

    # -- 小道具
    def send_json(self, status, obj=None, headers=None):
        body = b"" if obj is None else json.dumps(obj, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        if obj is not None:
            self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        for k, v in (headers or {}).items():
            self.send_header(k, v)
        self.end_headers()
        if body and self.command != "HEAD":
            self.wfile.write(body)

    def redirect(self, to, cookie=None):
        self.send_response(302)
        self.send_header("Location", to)
        if cookie is not None:
            self.send_header("Set-Cookie", cookie)
        self.send_header("Content-Length", "0")
        self.end_headers()

    def session(self):
        c = SimpleCookie(self.headers.get("Cookie") or "")
        tok = c["tt_session"].value if "tt_session" in c else None
        return DB["sessions"].get(tok) if tok else None

    def read_body(self):
        n = int(self.headers.get("Content-Length") or 0)
        if not n:
            return {}
        try:
            return json.loads(self.rfile.read(n).decode("utf-8"))
        except ValueError:
            return None

    # -- 入口
    def do_GET(self):
        self.route("GET")

    def do_POST(self):
        self.route("POST")

    def do_PATCH(self):
        self.route("PATCH")

    def do_DELETE(self):
        self.route("DELETE")

    def route(self, method):
        u = urlparse(self.path)
        q = {k: v[-1] for k, v in parse_qs(u.query).items()}
        path = u.path
        if path.startswith("/dev/"):
            return self.dev(path, q)
        if path == "/" or path == "/app":
            return self.redirect("/app/")
        if path.startswith("/app/"):
            return self.static(path[len("/app/"):])
        if path.startswith("/api/"):
            if FLAGS["latency"]:
                time.sleep(FLAGS["latency"] / 1000)
            with LOCK:
                tick()
                return self.api(method, path, q)
        self.send_json(404, {"error": "not_found"})

    def static(self, rel):
        rel = rel or "index.html"
        f = (STATIC_DIR / rel).resolve()
        if STATIC_DIR not in f.parents and f != STATIC_DIR or not f.is_file():
            return self.send_json(404, {"error": "not_found"})
        data = f.read_bytes()
        ctype = mimetypes.guess_type(f.name)[0] or "application/octet-stream"
        if ctype.startswith("text/") or ctype in ("application/javascript",):
            ctype += "; charset=utf-8"
        self.send_response(200)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(data)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(data)

    def dev(self, path, q):
        with LOCK:
            if path == "/dev/login":
                user = q.get("user", "imaizumi")
                if user not in USERS:
                    return self.send_json(400, {"error": "unknown_user", "users": list(USERS)})
                tok = secrets.token_urlsafe(24)
                DB["sessions"][tok] = {"user": user, "csrf": secrets.token_urlsafe(16)}
                return self.redirect("/app/", f"tt_session={tok}; Path=/; HttpOnly; SameSite=Lax")
            if path == "/dev/logout":
                return self.redirect("/app/", "tt_session=; Path=/; Max-Age=0")
            if path == "/dev/set":
                for k, v in q.items():
                    if k in ("mailFail", "outlook"):
                        FLAGS[k] = v in ("1", "true", "on")
                    elif k == "latency":
                        FLAGS[k] = int(v)
                    elif k in FLAGS:
                        FLAGS[k] = v
                return self.send_json(200, FLAGS)
            if path == "/dev/state":
                return self.send_json(200, {"flags": FLAGS, "today": CFG["today"], "items": len(DB["items"]), "mail": len(DB["mail"]), "events": DB["events"][-30:]})
            if path == "/dev/bump":
                it = DB["items"].get(q.get("id", ""))
                if not it:
                    return self.send_json(404, {"error": "not_found"})
                it["rowVersion"] += 1
                it["detail"] = it["detail"] + "（ほかの PC で直した）"
                return self.send_json(200, item_out(it))
            if path == "/dev/rotate-csrf":
                for s in DB["sessions"].values():
                    s["csrf"] = secrets.token_urlsafe(16)
                return self.send_json(200, {"ok": True})
            if path == "/dev/reset":
                FLAGS.update({"mailFail": False, "outlook": True, "submit": "sent", "ai": "ok", "latency": 0})
                sessions = DB.get("sessions", {})
                seed()
                DB["sessions"] = sessions
                return self.send_json(200, {"ok": True})
        self.send_json(404, {"error": "not_found"})

    # -- API（4 章）
    def api(self, method, path, q):
        sess = self.session()
        if not sess:
            return self.send_json(401, {"error": "no_session"})
        user = sess["user"]
        U = USERS[user]
        today = CFG["today"]
        if method != "GET" and self.headers.get("X-TT-CSRF") != sess["csrf"]:
            return self.send_json(403, {"error": "csrf"})
        body = self.read_body() if method in ("POST", "PATCH") else {}
        if body is None:
            return self.send_json(400, {"errors": [{"field": None, "message": "JSON が読めません。"}]})
        DB["events"].append(f"{method} {path}")

        idem = self.headers.get("Idempotency-Key")
        needs_idem = method == "POST" and (path in ("/api/items", "/api/mail", "/api/report/submit") or re.fullmatch(r"/api/mail/[^/]+/retry", path))
        if needs_idem:
            if not idem:
                return self.send_json(400, {"errors": [{"field": "Idempotency-Key", "message": "Idempotency-Key がありません。"}]})
            key = (user, path, idem)
            if key in DB["idem"]:
                st, obj = DB["idem"][key]
                return self.send_json(st, obj)

        def done(status, obj):
            if needs_idem:
                DB["idem"][(user, path, idem)] = (status, obj)
            return self.send_json(status, obj)

        if method == "GET" and path == "/api/me":
            pdy = prev_work(today)
            kind = "出勤土曜" if day_kind(pdy) == "出勤土曜" else ("休日" if (pdate(today) - pdate(pdy)).days > 1 else None)
            seen = (dt.datetime.now(JST) - dt.timedelta(seconds=20 if FLAGS["outlook"] else 600)).replace(microsecond=0).isoformat()
            return self.send_json(200, {
                "user": {"name": U["name"], "email": U["email"], "dept": U["dept"], "workerCode": U["workerCode"], "reportRequired": U["reportRequired"]},
                "csrf": sess["csrf"], "today": today, "prevWorkingDay": pdy, "prevKind": kind, "server": {"ok": True},
                "device": {"outlookOk": FLAGS["outlook"], "outlookEmail": U["email"], "lastSeenAt": seen}, "appVersion": "1.0.0",
            })
        if method == "GET" and path == "/api/masters":
            return self.send_json(200, {
                "koban": [{"code": k["code"], "customer": k["customer"], "product": k["product"]} for k in KOBAN],
                "gyomu": [{"no": g["no"], "name": g["name"], "description": g["description"]} for g in GYOMU if g["dept"] == U["dept"]] if U["reportRequired"] else [],
                "recipients": recipients_for(user),
            })
        if method == "GET" and path == "/api/day":
            date = q.get("date") or today
            if not re.fullmatch(r"\d{4}-\d{2}-\d{2}", date):
                return self.send_json(400, {"errors": [{"field": "date", "message": "日付の形が正しくありません。"}]})
            return self.send_json(200, day_out(user, date))
        if method == "GET" and path == "/api/history":
            before = q.get("before") or dt.date.fromisoformat(today) + dt.timedelta(days=1)
            before = before if isinstance(before, str) else before.isoformat()
            limit = max(1, min(100, int(q.get("limit") or 14)))
            oldest = min(it["date"] for it in DB["items"].values() if it["user"] == user)
            out = []
            d = pdate(before) - dt.timedelta(days=1)
            while len(out) < limit and d.isoformat() >= oldest:
                s = d.isoformat()
                if is_work(s):
                    sub = submission_for(user, prev_work(s)) if U["reportRequired"] else None
                    mails = [j for j in DB["mail"] if j["user"] == user and j["date"] == s]
                    out.append({
                        "date": s, "kind": day_kind(s),
                        "todayCount": len(items_of(user, s, "today")), "prevCount": len(items_of(user, prev_work(s), "prev")),
                        "submitted": (bool(sub and sub["status"] == "sent") if U["reportRequired"] else None),
                        "mailStatus": mails[-1]["status"] if mails else None,
                    })
                d -= dt.timedelta(days=1)
            more = d.isoformat() >= oldest
            return self.send_json(200, {"days": out, "nextBefore": out[-1]["date"] if out and more else None})

        if method == "POST" and path == "/api/items":
            errs = validate_item(body)
            if body.get("date") not in (today, prev_work(today)):
                errs.append({"field": "date", "message": "今日か前の稼働日だけに足せます。"})
            if errs:
                return done(400, {"errors": errs})
            section = body["section"]
            pos = max([i["position"] for i in items_of(user, body["date"], section)] or [0]) + 1
            it = new_item(user, body["date"], section, pos, None, "")
            apply_fields(it, body)
            if not U["reportRequired"]:
                it["gyomuNo"] = None
            DB_add(it)
            return done(201, item_out(it))

        m = re.fullmatch(r"/api/items/([^/]+)", path)
        if m and method in ("PATCH", "DELETE"):
            it = DB["items"].get(m.group(1))
            if not it or it["user"] != user or it["deleted"]:
                return self.send_json(404, {"error": "not_found"})
            if it["submittedAt"]:
                return self.send_json(423, {"error": "submitted"})
            rv = body.get("rowVersion") if method == "PATCH" else q.get("rowVersion")
            if str(rv) != str(it["rowVersion"]):
                return self.send_json(409, {"error": "conflict", "item": item_out(it)})
            if method == "DELETE":
                it["deleted"] = True
                return self.send_json(204)
            errs = validate_item(body, partial=True)
            if errs:
                return self.send_json(400, {"errors": errs})
            apply_fields(it, body)
            it["rowVersion"] += 1
            return self.send_json(200, item_out(it))

        m = re.fullmatch(r"/api/items/([^/]+)/copy", path)
        if m and method == "POST":
            src = DB["items"].get(m.group(1))
            if not src or src["user"] != user or src["deleted"]:
                return self.send_json(404, {"error": "not_found"})
            to = body.get("to")
            if to not in ("today", "prev"):
                return self.send_json(400, {"errors": [{"field": "to", "message": "コピー先は today か prev です。"}]})
            date = today if to == "today" else prev_work(today)
            for x in items_of(user, date, to):
                if x["kouban"] == src["kouban"] and x["detail"] == src["detail"]:
                    return self.send_json(200, {"duplicate": True})
            pos = max([i["position"] for i in items_of(user, date, to)] or [0]) + 1
            h = src["hours"]
            if to == "today" and h and h > 12:
                h = 12
            it = new_item(user, date, to, pos, src["kouban"], src["detail"], h,
                          src["hoursLabel"] if to == "today" and src["section"] == "today" else None,
                          to == "prev", None)
            if to == "today" and not it["hours"]:
                it["hours"] = 1
            DB_add(it)
            return self.send_json(201, item_out(it))

        if method == "POST" and path == "/api/ai/parse":
            if FLAGS["ai"] == "disabled":
                return self.send_json(503, {"error": "ai_disabled"})
            if FLAGS["ai"] == "rate":
                return self.send_json(429, {"error": "rate_limited"})
            time.sleep(0.4)
            return self.send_json(200, ai_parse(body.get("text", "")))

        if method == "GET" and path == "/api/mail/preview":
            date = q.get("date") or today
            return self.send_json(200, {"subject": subject_for(user, date), "body": build_body(user, date),
                                        "to": recipients_for(user), "from": {"email": U["email"]}})
        if method == "POST" and path == "/api/mail":
            to = body.get("to") or []
            if not to:
                return done(400, {"errors": [{"field": "to", "message": "宛先を 1 人以上選んでください。"}]})
            if body.get("mode") not in ("draft", "send"):
                return done(400, {"errors": [{"field": "mode", "message": "送り方が正しくありません。"}]})
            date = body.get("date") or today
            j = make_job(user, date, body["mode"], to)
            j["subject"], j["body"] = subject_for(user, date), build_body(user, date)
            j["_fail"] = FLAGS["mailFail"]
            DB["mail"].append(j)
            return done(201, job_out(j))
        m = re.fullmatch(r"/api/mail/([^/]+)/retry", path)
        if m and method == "POST":
            old = next((j for j in DB["mail"] if j["id"] == m.group(1) and j["user"] == user), None)
            if not old:
                return done(404, {"error": "not_found"})
            if old["status"] in ("pending", "claimed"):
                return done(409, {"error": "in_progress"})
            j = make_job(user, old["date"], old["mode"], old["to"])
            j["subject"], j["body"] = subject_for(user, old["date"]), build_body(user, old["date"])
            j["previousId"] = old["id"]
            j["_fail"] = FLAGS["mailFail"]
            DB["mail"].append(j)
            return done(201, job_out(j))

        if method == "POST" and path == "/api/report/submit":
            if not U["reportRequired"]:
                return done(403, {"error": "report_not_required"})
            rows = body.get("rows") or []
            errs = []
            for r in rows:
                it = DB["items"].get(r.get("itemId"))
                if not it or it["user"] != user or it["deleted"]:
                    errs.append({"field": "rows", "message": "見つからない行があります。画面を読み直してください。"})
                elif it["submittedAt"]:
                    errs.append({"field": "rows", "message": "すでに提出した行が入っています。"})
                elif it["section"] != (body.get("section") or "prev") or it["date"] != body.get("date"):
                    errs.append({"field": "rows", "message": "この日のこの欄の行ではありません。"})
                elif not normalize_koban(r.get("kouban")):
                    errs.append({"field": "rows", "message": "工番が入っていません。作業日報アプリには工番が要ります。工番を入れてください。"})
                elif not r.get("gyomuNo") or not r.get("hours"):
                    errs.append({"field": "rows", "message": "業務と時間はすべての行に必要です。"})
            if not rows:
                errs.append({"field": "rows", "message": "提出する行がありません。"})
            if FLAGS["submit"] == "error400":
                errs.append({"field": "rows", "message": "作業日報アプリが受け付けませんでした（作業員コードが見つかりません）。"})
            if errs:
                return done(400, {"errors": errs})
            time.sleep(0.6)
            sid = str(uuid.uuid4())
            mode = FLAGS["submit"]
            if mode == "failed":
                DB["subs"].append({"id": sid, "user": user, "workDate": body.get("date"), "status": "failed", "submittedAt": None})
                return done(200, {"status": "failed", "submittedAt": None, "error": "作業日報アプリにつながりませんでした（見本の失敗）。"})
            if mode == "pending":
                DB["subs"].append({"id": sid, "user": user, "workDate": body.get("date"), "status": "pending", "submittedAt": None, "_t": time.time()})
                for r in rows:
                    DB["items"][r["itemId"]]["_subPending"] = sid
                return done(200, {"status": "pending", "submittedAt": None, "error": None})
            at = now_iso()
            DB["subs"].append({"id": sid, "user": user, "workDate": body.get("date"), "status": "sent", "submittedAt": at})
            for r in rows:
                DB["items"][r["itemId"]]["submittedAt"] = at
            return done(200, {"status": "sent", "submittedAt": at, "error": None})

        return self.send_json(404, {"error": "not_found"})


def main():
    ap = argparse.ArgumentParser(description="Team Task Management の画面を試すための、にせの API サーバー")
    ap.add_argument("--host", default="127.0.0.1")
    ap.add_argument("--port", type=int, default=8765)
    ap.add_argument("--today", default=CFG["today"], help="今日として扱う日（YYYY-MM-DD、稼働日）")
    a = ap.parse_args()
    CFG["today"] = a.today
    seed()
    srv = ThreadingHTTPServer((a.host, a.port), Handler)
    print(f"fake API: http://{a.host}:{a.port}/dev/login?user=imaizumi  (static: {STATIC_DIR})", flush=True)
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        pass


if __name__ == "__main__":
    main()
