"""本番スプレッドシート → DB の移行（スプレッドシートは読むだけ。実装仕様 13 章）。

移すタブ: Staff・DailyReports・MailQueue・MailQueue_Archive・MailLog。
Schedules・WorkTypes・Settings は移さない。工番マスタ・業務マスタ・カレンダー・作業員マスタは worker の master_sync が入れる
（Staff の作業員コードを作業員マスタと突き合わせ、行の受注先・品名を工番マスタから入れるので、先に master_sync を
1 回動かしておく。工番マスタが空なら止める。わざと空で進めるときだけ --allow-empty-master）。

GAS との違いを埋めるところ:
  - GAS の画面は「前日の報告」を reportDate だけで選ぶ（src/scripts.html _getPrevReps）。section=today の行も、
    次の稼働日には前日の報告に出ていた。VPS は section で分けるので、today の行（日付 X）ごとに prev の行（日付 X、
    legacy_id は「<id>#prev」）も作る。時間・継続・提出済みの印は prev の行へ移す。同じ人・同じ日に同じ工番と
    作業内容の prev の行がもともとあれば作らない。
  - Staff の active・reportRequired は TRUE（真偽値か文字の TRUE）のときだけ真（GAS と同じ）。
  - staffId・targetStaffId が Staff に無いときは、無効で宛先に入らない仮の社員を作って行を移す。
  - MailQueue と MailQueue_Archive で id が重なるときは、終わった状態（drafted・sent・failed）の方を残す。
  - メールアドレスは GAS の sanitizeEmail_ と同じく、空白を消し、前後の < > ' " ` を剥がす。

使い方（VPS。tools はイメージに入っていないので付けて動かす）:
  docker compose run --rm -e PYTHONPATH=/app -v /opt/teamtask/tools:/app/tools:ro api \
      python tools/migrate_from_sheets.py --dry-run
  docker compose run --rm -e PYTHONPATH=/app -v /opt/teamtask/tools:/app/tools:ro api \
      python tools/migrate_from_sheets.py --commit

読むのは委任のトークン（管理画面で同意したもの）なので、--dry-run でも DB と .env の値が要る。

安全の決まり:
  - 読み込み元は PROD_SPREADSHEET_ID（決まった ID）だけ。ほかの ID は止める。書き込みはしない。
  - 見出しの文字で列を対応させる。要る見出しが欠けていれば止める。
  - 読めない日付・時刻、決まりに無い section・mode・status は止める（--dry-run では全部を一覧にする）。
  - 移行先の users・work_items・mail_jobs・mail_events のどれかに行があれば止める。1 トランザクションで入れる。
  - GAS で処理していないメール（pending）は failed、処理の途中（picked）は uncertain で入れる（VPS が送り直さないため）。
終了コード: 0＝成功、2＝止めた、1＝入れた後の照合が合わない。
"""
from __future__ import annotations

import argparse
import json
import re
import sys
import uuid
from collections import Counter
from dataclasses import dataclass, field
from datetime import date, datetime, timezone
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "api"))

from app.config import PROD_SPREADSHEET_ID_FIXED  # noqa: E402
from app.mailbody import build_subject  # noqa: E402
from app.rules import HOURS_LABELS, normalize_koban  # noqa: E402
from app.timeutil import JST, serial_to_date, serial_to_datetime  # noqa: E402

TABS = ("Staff", "DailyReports", "MailQueue", "MailQueue_Archive", "MailLog")
REQUIRED = {
    "Staff": ("id", "name", "email", "role", "displayOrder", "active", "signatureName", "signatureEmail",
              "staffCode", "dept", "reportRequired"),
    "DailyReports": ("id", "staffId", "reportDate", "section", "seq", "kobanCode", "detail", "duration",
                     "continued", "createdAt", "updatedAt", "dailyReportSubmittedAt"),
    "MailQueue": ("id", "targetStaffId", "targetStaffName", "reportDate", "mode", "toAddresses", "bodyVars",
                  "status", "processedAt", "errorMessage", "previousRequestId", "createdAt"),
    "MailLog": ("id", "mailQueueId", "timestamp", "level", "event", "message"),
}
REQUIRED["MailQueue_Archive"] = REQUIRED["MailQueue"]
OPTIONAL_TABS = {"MailQueue_Archive"}  # 古い行の片付けを 1 回も動かしていなければ無い

SECTION_MAP = {"today": "today", "yesterday": "prev", "prev": "prev"}
MAIL_STATUS_MAP = {"pending": "failed", "picked": "uncertain", "claimed": "uncertain", "drafted": "drafted",
                   "sent": "sent", "failed": "failed"}
UNPROCESSED_NOTE = "GAS で処理しないまま移行しました（VPS では送り直しません）"
TERMINAL_MAIL = ("drafted", "sent", "failed")
PREV_SUFFIX = "#prev"


class MigrationStop(RuntimeError):
    """移行を止める理由（安全装置）。"""


# ===== 値の変換（純粋な関数。テストで確かめる）=====


def text(v: Any) -> str:
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def to_bool(v: Any) -> bool:
    """GAS と同じ: 真偽値の True か、文字の TRUE（大文字・小文字は問わない）だけを真にする。"""
    if isinstance(v, bool):
        return v
    return text(v).lower() == "true"


def sanitize_email(v: Any) -> str:
    """GAS の sanitizeEmail_ と同じ（全角を含む空白・改行を消し、前後の < > ' " ` を剥がす）。小文字にする。"""
    s = re.sub(r"[\s　]+", "", "" if v is None else str(v))
    s = re.sub(r"^[<'\"`]+", "", s)
    s = re.sub(r"[>'\"`]+$", "", s)
    return s.lower()


def display_order(v: Any) -> int | None:
    """数でなければ None（呼ぶ側で既定の 0 にする）。"""
    try:
        return int(float(text(v)))
    except (TypeError, ValueError, OverflowError):
        return None


def to_date(v: Any) -> date | None:
    """シリアル値・"2026-12-07"・"2026/12/7"・ISO の日時（JST の日付にする）。空は None。読めなければ ValueError。"""
    if v in (None, ""):
        return None
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return serial_to_date(float(v))
    s = text(v)
    m = re.fullmatch(r"(\d{4})[-/](\d{1,2})[-/](\d{1,2})", s)
    if m:
        return date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    dt = to_datetime(s)
    if dt is None:
        raise ValueError(f"日付が読めません: {s!r}")
    return dt.astimezone(JST).date()


def to_datetime(v: Any) -> datetime | None:
    """ISO（Z・+09:00 つき、または時差なし＝JST）・シリアル値。空は None。読めなければ ValueError。"""
    if v in (None, ""):
        return None
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return serial_to_datetime(float(v)).astimezone(timezone.utc)
    s = text(v).replace("/", "-")
    if s.endswith("Z"):
        s = s[:-1] + "+00:00"
    try:
        dt = datetime.fromisoformat(s)
    except ValueError:
        raise ValueError(f"日時が読めません: {text(v)!r}") from None
    if dt.tzinfo is None:
        dt = dt.replace(tzinfo=JST)
    return dt.astimezone(timezone.utc)


_HOURS_RE = re.compile(r"^(\d+(?:\.\d+)?)\s*(?:時間|h|H|ｈ)?$")
HOURS_MAX = Decimal(24)


def parse_duration(v: Any) -> tuple[Decimal | None, str | None, str | None]:
    """duration → (hours, hours_label, legacy_duration)。

    - 「N時間」「Nh」・単位の無い数「N」→ hours=N（札の文字と同じなら hours_label にも入れる。0 より大きく 24 まで）
    - 「半日…」→ hours=4、hours_label に元の文字（札にあるときだけ。無ければ legacy_duration にも残す）
    - 日数・「午前中」など時間にできないもの → legacy_duration にだけ残す
    """
    s = text(v)
    if not s:
        return None, None, None
    if s in HOURS_LABELS:
        return HOURS_LABELS[s], s, None
    m = _HOURS_RE.match(s)
    if m:
        try:
            h = Decimal(m.group(1))
        except InvalidOperation:
            return None, None, s
        if not (0 < h <= HOURS_MAX):
            return None, None, s
        return h, None, None
    if s.startswith("半日"):
        return Decimal(4), (s if s in HOURS_LABELS else None), (None if s in HOURS_LABELS else s)
    return None, None, s


def worker_code(v: Any) -> str | None:
    s = text(v)
    if not s:
        return None
    return s.zfill(4) if s.isdigit() else s


def table_rows(tab: str, values: list[list[Any]]) -> list[dict[str, Any]]:
    """見出しで列を対応させる。各行に _row（シートの行番号）を付ける。空行は飛ばす。"""
    if not values:
        raise MigrationStop(f"{tab}: 見出しがありません")
    header = [text(h) for h in values[0]]
    missing = [h for h in REQUIRED[tab] if h not in header]
    if missing:
        raise MigrationStop(f"{tab}: 見出しが足りません: {missing}")
    rows = []
    for n, raw in enumerate(values[1:], start=2):
        if not any(text(c) for c in raw):
            continue
        row = {h: (raw[i] if i < len(raw) else "") for i, h in enumerate(header) if h}
        row["_row"] = n
        rows.append(row)
    return rows


@dataclass
class Plan:
    users: list[dict] = field(default_factory=list)
    items: list[dict] = field(default_factory=list)
    mail_jobs: list[dict] = field(default_factory=list)
    mail_events: list[dict] = field(default_factory=list)
    problems: list[str] = field(default_factory=list)
    notes: list[str] = field(default_factory=list)


def _placeholder_user(sid: str, name: str, now: datetime) -> dict:
    """Staff に無い staffId の仮の社員（無効・宛先に入らない・日報なし）。"""
    return {"legacy_staff_id": sid, "name": name or f"（移行）不明な社員 {sid}", "email": "", "worker_code": None,
            "dept": "", "signature_name": "", "signature_email": "", "report_required": False,
            "is_recipient": False, "active": False, "display_order": 0, "created_at": now, "updated_at": now}


def transform(data: dict[str, list[list[Any]]], known_workers: set[str] | None = None,
              koban_master: dict[str, tuple[str, str]] | None = None) -> Plan:
    """読んだ表 → 入れる行（dict）。誤りは problems に集め、最後にまとめて止める。

    koban_master: 工番 → (受注先, 品名)。行の customer・product に入れる（GAS は画面で工番マスタから引いていた）。
    """
    plan = Plan()
    now = datetime.now(timezone.utc)
    masters = koban_master or {}
    staff_by_id: dict[str, dict] = {}

    def ensure_staff(sid: str, name: str, where: str) -> None:
        if sid in staff_by_id:
            return
        u = _placeholder_user(sid, name, now)
        staff_by_id[sid] = u
        plan.users.append(u)
        plan.notes.append(f"{where}: staffId {sid!r} が Staff に無いので、無効の仮の社員を作りました")

    # ---- Staff → users ----
    for r in table_rows("Staff", data["Staff"]):
        sid = text(r["id"])
        if not sid:
            plan.problems.append(f"Staff 行 {r['_row']}: id が空です")
            continue
        if not text(r["name"]) and not text(r["email"]):
            plan.notes.append(f"Staff 行 {r['_row']}（{sid}）: 名前もメールも空なので移しません")
            continue
        role = text(r["role"]) or "staff"
        external = role == "external"
        code = None if external else worker_code(r["staffCode"])
        if code and known_workers is not None and code not in known_workers:
            plan.notes.append(f"Staff {sid}: 作業員コード {code} は作業員マスタにありません")
        order = display_order(r["displayOrder"])
        if order is None:
            if text(r["displayOrder"]):
                plan.notes.append(f"Staff {sid}: displayOrder {text(r['displayOrder'])!r} が数でないので 0 にしました")
            order = 0
        u = {"legacy_staff_id": sid, "name": text(r["name"]), "email": sanitize_email(r["email"]),
             "worker_code": code, "dept": text(r["dept"]),
             "signature_name": text(r["signatureName"]), "signature_email": sanitize_email(r["signatureEmail"]),
             "report_required": False if external else to_bool(r["reportRequired"]),
             "is_recipient": True, "active": to_bool(r["active"]),
             "display_order": order, "created_at": now, "updated_at": now}
        if sid in staff_by_id:
            plan.problems.append(f"Staff: id {sid} が重なっています")
            continue
        staff_by_id[sid] = u
        plan.users.append(u)
    codes = Counter(u["worker_code"] for u in plan.users if u["worker_code"])
    for c, n in codes.items():
        if n > 1:
            plan.problems.append(f"Staff: 作業員コード {c} が {n} 人に付いています")

    # ---- DailyReports → work_items ----
    seen_ids: set[str] = set()
    for r in table_rows("DailyReports", data["DailyReports"]):
        where = f"DailyReports 行 {r['_row']}"
        rid = text(r["id"])
        sid = text(r["staffId"])
        if rid in seen_ids:
            plan.problems.append(f"{where}: id {rid} が重なっています")
            continue
        seen_ids.add(rid)
        if not sid:
            plan.problems.append(f"{where}: staffId が空です")
            continue
        section = SECTION_MAP.get(text(r["section"]))
        if section is None:
            plan.problems.append(f"{where}: section {text(r['section'])!r} が決まりにありません")
            continue
        try:
            report_date = to_date(r["reportDate"])
            created = to_datetime(r["createdAt"]) or now
            updated = to_datetime(r["updatedAt"]) or created
            submitted = to_datetime(r["dailyReportSubmittedAt"])
        except ValueError as exc:
            plan.problems.append(f"{where}: {exc}")
            continue
        if report_date is None:
            plan.problems.append(f"{where}: reportDate が空です")
            continue
        ensure_staff(sid, "", where)
        hours, label, legacy = parse_duration(r["duration"])
        kouban = normalize_koban(r["kobanCode"]) or None
        if kouban and masters and kouban not in masters:
            plan.notes.append(f"{where}: 工番 {kouban} は工番マスタにありません（受注先・品名は空）")
        customer, product = masters.get(kouban or "", ("", ""))
        plan.items.append({
            "legacy_id": rid or None, "legacy_seq": text(r["seq"]) or None, "_staff": sid,
            "report_date": report_date, "section": section, "position": r["_row"],
            "kouban": kouban, "customer": customer, "product": product, "detail": text(r["detail"]),
            "hours": hours, "hours_label": label, "legacy_duration": legacy,
            "continued": to_bool(r["continued"]), "submitted_at": submitted,
            "created_at": created, "updated_at": updated,
        })
    _add_prev_copies(plan)

    # ---- MailQueue + MailQueue_Archive → mail_jobs ----
    # 同じ id が両方のタブにあるとき（片付けの途中で止まったなど）は、終わった状態の方を残す（どちらも同じなら先の方）。
    picked: dict[str, tuple[str, dict]] = {}
    for tab in ("MailQueue", "MailQueue_Archive"):
        if tab not in data:
            continue
        for r in table_rows(tab, data[tab]):
            mid = text(r["id"])
            if mid not in picked:
                picked[mid] = (tab, r)
                continue
            first_tab, first = picked[mid]
            where = f"{tab} 行 {r['_row']}"
            if first_tab == tab:
                plan.problems.append(f"{where}: id {mid} が重なっています")
                continue
            take_new = text(r["status"]) in TERMINAL_MAIL and text(first["status"]) not in TERMINAL_MAIL
            kept_tab, kept = (tab, r) if take_new else (first_tab, first)
            plan.notes.append(f"{where}: id {mid} が {first_tab} にもあります。{kept_tab} の行"
                              f"（status={text(kept['status'])}）を残しました")
            picked[mid] = (kept_tab, kept)

    job_ids: dict[str, uuid.UUID] = {}
    for tab, r in picked.values():
        where = f"{tab} 行 {r['_row']}"
        mid = text(r["id"])
        sid = text(r["targetStaffId"])
        if not sid:
            plan.problems.append(f"{where}: targetStaffId が空です")
            continue
        mode = text(r["mode"])
        status_raw = text(r["status"])
        if mode not in ("draft", "send"):
            plan.problems.append(f"{where}: mode {mode!r} が決まりにありません")
            continue
        if status_raw not in MAIL_STATUS_MAP:
            plan.problems.append(f"{where}: status {status_raw!r} が決まりにありません")
            continue
        try:
            report_date = to_date(r["reportDate"])
            created = to_datetime(r["createdAt"]) or now
            processed = to_datetime(r["processedAt"])
        except ValueError as exc:
            plan.problems.append(f"{where}: {exc}")
            continue
        if report_date is None:
            plan.problems.append(f"{where}: reportDate が空です")
            continue
        ensure_staff(sid, text(r["targetStaffName"]), where)
        try:
            body_vars = json.loads(text(r["bodyVars"]) or "{}")
        except ValueError:
            body_vars = {}
        body = str(body_vars.get("fullBody") or "") if isinstance(body_vars, dict) else ""
        if not body:
            plan.notes.append(f"{where}: bodyVars に fullBody がありません（本文は空で移します）")
        name = text(r["targetStaffName"]) or staff_by_id[sid]["name"]
        status = MAIL_STATUS_MAP[status_raw]
        error = text(r["errorMessage"]) or None
        if status_raw in ("pending", "picked"):
            error = (error + " / " if error else "") + UNPROCESSED_NOTE
        jid = uuid.uuid5(uuid.NAMESPACE_URL, f"teamtask-legacy-mail:{mid}")
        job_ids[mid] = jid
        plan.mail_jobs.append({
            "id": jid, "legacy_id": mid, "_staff": sid, "report_date": report_date, "mode": mode,
            "to_addresses": [a for a in (sanitize_email(x) for x in text(r["toAddresses"]).split(",")) if a],
            "subject": build_subject(name, report_date), "body": body, "status": status, "error": error,
            "_previous": text(r["previousRequestId"]) or None, "idempotency_key": uuid.uuid4(),
            "attempts": 0, "created_at": created, "processed_at": processed,
        })
    for j in plan.mail_jobs:
        prev = j.pop("_previous")
        j["previous_id"] = job_ids.get(prev) if prev else None
        if prev and prev not in job_ids:
            plan.notes.append(f"MailQueue {j['legacy_id']}: previousRequestId {prev} が見つかりません")

    # ---- MailLog → mail_events ----
    for r in table_rows("MailLog", data["MailLog"]):
        try:
            at = to_datetime(r["timestamp"]) or now
        except ValueError as exc:
            plan.problems.append(f"MailLog 行 {r['_row']}: {exc}")
            continue
        qid = text(r["mailQueueId"])
        plan.mail_events.append({"mail_job_id": job_ids.get(qid), "at": at, "level": text(r["level"]) or "info",
                                 "event": text(r["event"]),
                                 "message": text(r["message"]) + ("" if not qid or qid in job_ids
                                                                  else f" (mailQueueId={qid})")})
    return plan


def _add_prev_copies(plan: Plan) -> None:
    """today の行（日付 X）ごとに、GAS の画面が前日の報告に出していた prev の行（日付 X）を作る。

    時間・継続・提出済みの印は prev の行へ移す（VPS の提出と前日の報告は prev の行で扱うため）。
    同じ人・同じ日に、同じ工番と作業内容の prev の行がもともとあれば作らない。
    """
    def key(i: dict) -> tuple:
        return (i["_staff"], i["report_date"], i["kouban"] or "", i["detail"].strip())

    have = {key(i) for i in plan.items if i["section"] == "prev"}
    copies = []
    for i in plan.items:
        if i["section"] != "today":
            continue
        if key(i) in have:
            plan.notes.append(f"DailyReports {i['legacy_id']}: 同じ内容の前日の報告の行があるので、写しは作りません")
            continue
        have.add(key(i))  # 同じ日に同じ内容の today の行が 2 つあっても、写しは 1 つ
        c = dict(i)
        c["legacy_id"] = (i["legacy_id"] + PREV_SUFFIX) if i["legacy_id"] else None
        c["section"] = "prev"
        i["submitted_at"] = None  # 提出済みの印は prev の行だけに付ける
        copies.append(c)
    plan.items.extend(copies)


def reconciliation(plan: Plan) -> dict[str, Any]:
    """照合: 社員×日の件数、提出済みの件数、メールの状態ごとの件数。"""
    per_day = Counter((i["_staff"], i["report_date"].isoformat()) for i in plan.items)
    return {
        "users": len(plan.users),
        "work_items": len(plan.items),
        "work_items_prev_copies": sum(1 for i in plan.items if (i["legacy_id"] or "").endswith(PREV_SUFFIX)),
        "placeholder_users": sum(1 for u in plan.users if not u["active"] and not u["is_recipient"]),
        "work_items_submitted": sum(1 for i in plan.items if i["submitted_at"]),
        "work_items_legacy_duration": sum(1 for i in plan.items if i["legacy_duration"]),
        "staff_days": len(per_day),
        "per_staff_day": {f"{s} {d}": n for (s, d), n in sorted(per_day.items())},
        "mail_jobs_by_status": dict(Counter(j["status"] for j in plan.mail_jobs)),
        "mail_events": len(plan.mail_events),
    }


# ===== 読む・入れる =====


def read_sheets(db: Any, settings: Any, spreadsheet_id: str) -> dict[str, list[list[Any]]]:
    from app.services.google_api import SheetsApi, a1

    if spreadsheet_id != PROD_SPREADSHEET_ID_FIXED:
        raise MigrationStop(f"移行元が本番データのシートの ID ではありません: {spreadsheet_id}")
    api = SheetsApi.for_settings(settings, db)
    titles = set(api.sheet_titles(spreadsheet_id))
    tabs = [t for t in TABS if t in titles]
    for t in TABS:
        if t not in titles and t not in OPTIONAL_TABS:
            raise MigrationStop(f"タブ「{t}」がありません")
    values = api.batch_get(spreadsheet_id, [a1(t, "A1:Z") for t in tabs])
    return dict(zip(tabs, values))


def load_koban_master(db: Any, allow_empty: bool = False) -> dict[str, tuple[str, str]]:
    """工番マスタ（master_sync が入れたもの）→ {工番: (受注先, 品名)}。空なら止める（先に master_sync を動かす）。"""
    from sqlalchemy import select

    from app.models import MKoban

    rows = {m.code: (m.customer, m.product) for m in db.scalars(select(MKoban))}
    if not rows and not allow_empty:
        raise MigrationStop("工番マスタ（m_koban）が空です。先に master_sync を 1 回動かしてください"
                            "（空のまま進めるときだけ --allow-empty-master）")
    return rows


def write(db: Any, plan: Plan) -> None:
    from sqlalchemy import func, select

    from app.models import MailEvent, MailJob, User, WorkItem

    for model in (User, WorkItem, MailJob, MailEvent):
        if db.scalar(select(func.count()).select_from(model)):
            raise MigrationStop(f"移行先の {model.__tablename__} に行があります（消してから書く機能は作りません）")
    user_ids: dict[str, int] = {}
    for u in plan.users:
        row = User(**u)
        db.add(row)
        db.flush()
        user_ids[u["legacy_staff_id"]] = row.id
    for i in plan.items:
        values = {k: v for k, v in i.items() if not k.startswith("_")}
        db.add(WorkItem(user_id=user_ids[i["_staff"]], row_version=1, **values))
    for j in plan.mail_jobs:
        values = {k: v for k, v in j.items() if not k.startswith("_")}
        db.add(MailJob(user_id=user_ids[j["_staff"]], **values))
    db.flush()
    for e in plan.mail_events:
        db.add(MailEvent(**e))
    db.flush()


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    mode = ap.add_mutually_exclusive_group(required=True)
    mode.add_argument("--dry-run", action="store_true", help="読んで変換し、件数と問題を出すだけ（DB に入れない）")
    mode.add_argument("--commit", action="store_true", help="DB に入れる（1 トランザクション）")
    ap.add_argument("--spreadsheet-id", default=PROD_SPREADSHEET_ID_FIXED)
    ap.add_argument("--report-out", help="照合の結果を JSON で書く")
    ap.add_argument("--allow-empty-master", action="store_true",
                    help="工番マスタ（m_koban）が空でも進める（行の受注先・品名は空のまま入る）")
    args = ap.parse_args(argv)

    from sqlalchemy import select

    from app.config import get_settings
    from app.db import get_sessionmaker
    from app.models import MWorker

    settings = get_settings()
    session = get_sessionmaker()()
    try:
        koban = load_koban_master(session, args.allow_empty_master)
        data = read_sheets(session, settings, args.spreadsheet_id)
        known = {w.code for w in session.scalars(select(MWorker))} or None
        plan = transform(data, known, koban)
        report = reconciliation(plan)
        report["problems"] = plan.problems
        report["notes"] = plan.notes
        summary = {k: v for k, v in report.items() if k != "per_staff_day"}
        print(json.dumps(summary, ensure_ascii=False, indent=2, default=str))
        if args.report_out:
            Path(args.report_out).write_text(json.dumps(report, ensure_ascii=False, indent=2, default=str),
                                             encoding="utf-8")
        if plan.problems:
            raise MigrationStop(f"問題が {len(plan.problems)} 件あります（上の problems）")
        if not plan.users:
            raise MigrationStop("Staff が 0 人です")
        if args.dry_run:
            print("dry-run: DB には入れていません")
            return 0
        write(session, plan)
        session.commit()
        from sqlalchemy import func

        from app.models import MailJob, User, WorkItem

        after = {"users": session.scalar(select(func.count()).select_from(User)),
                 "work_items": session.scalar(select(func.count()).select_from(WorkItem)),
                 "mail_jobs": session.scalar(select(func.count()).select_from(MailJob))}
        print("入れた後:", json.dumps(after, ensure_ascii=False))
        ok = after == {"users": report["users"], "work_items": report["work_items"],
                       "mail_jobs": len(plan.mail_jobs)}
        print("照合:", "一致" if ok else "不一致")
        return 0 if ok else 1
    except MigrationStop as exc:
        session.rollback()
        print(f"STOP: {exc}", file=sys.stderr)
        return 2
    finally:
        session.close()


if __name__ == "__main__":
    sys.exit(main())
