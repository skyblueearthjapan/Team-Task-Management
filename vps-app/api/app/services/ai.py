"""AI 補助（実装仕様 12 章）。自由文から本日・前日の作業行を読み取る。Anthropic API（Messages、構造化出力）。

- モデルは AI_MODEL（既定 claude-haiku-5-5）。鍵 ANTHROPIC_API_KEY が無ければ使えない（API は 503）。
- 入力: 自由文・本日の日付・本人の部署・工番マスタ（工番・受注先・品名の上位 300 件）。
- 出力は output_config.format（json_schema）で JSON に固定する。工番はマスタにあるものだけ採用し、
  無ければ空にして unrecognized に入れる。時間は 0.5 刻みに丸める。
- 1 人 1 分 AI_RATE_PER_MIN 回・1 日 AI_DAILY_CAP 回まで（audit_log の action='ai_parse' を数える。
  数えて記録するまでを社員ごとの advisory lock の中で行う）。
"""
from __future__ import annotations

import json
import logging
from datetime import date, datetime, time, timedelta
from decimal import ROUND_HALF_UP, Decimal
from typing import Any, Callable

from sqlalchemy import func, select, text
from sqlalchemy.orm import Session

from app import rules
from app.config import Settings
from app.models import AuditLog, MKoban, User
from app.timeutil import JST, now_utc

log = logging.getLogger(__name__)

MASTER_LIMIT = 300
MAX_TEXT = 4000
LABELS = list(rules.HOURS_LABELS)

ENTRY_SCHEMA: dict[str, Any] = {
    "type": "object",
    "properties": {
        "entries": {
            "type": "array",
            "items": {
                "type": "object",
                "properties": {
                    "kouban": {"type": "string", "description": "工番。マスタに無い・分からないときは空文字"},
                    "detail": {"type": "string", "description": "作業内容（短く）"},
                    "hours": {"type": "number", "description": "時間。分からないときは 0"},
                    "hoursLabel": {"type": "string", "enum": [""] + LABELS},
                    "continued": {"type": "boolean", "description": "前日の報告で、作業が続いているなら true"},
                },
                "required": ["kouban", "detail", "hours", "hoursLabel", "continued"],
                "additionalProperties": False,
            },
        },
    },
    "required": ["entries"],
    "additionalProperties": False,
}

SYSTEM_PROMPT = (
    "あなたは機械設計・電気設計の技術部の業務報告を整理する係です。社員が書いた自由文から、作業の行を取り出して "
    "JSON で返します。1 つの作業を 1 行にします。工番は渡した工番マスタにあるものだけを使い、無いときや分からない "
    "ときは空文字にします。時間は書いてあるときだけ数で入れ（0.5 刻み）、無ければ 0 にします。午前の半日は "
    "hoursLabel を「半日（午前）」、午後の半日は「半日（午後）」にし、それ以外で 0.5・1・2・3 時間ちょうどのときは "
    "その札（例「2時間」）、ほかは空文字にします。作業内容は社員の言葉を生かして短く書きます。"
)

# 試験で差し替える: settings → client（messages.create を持つもの）
CLIENT_FACTORY: Callable[[Settings], Any] | None = None


class AiDisabled(Exception):
    pass


class AiRateLimited(Exception):
    pass


class AiFailed(Exception):
    pass


def _client(settings: Settings) -> Any:
    if CLIENT_FACTORY is not None:
        return CLIENT_FACTORY(settings)
    import anthropic

    return anthropic.Anthropic(api_key=settings.anthropic_api_key, timeout=30.0, max_retries=1)


RATE_LOCK_CLASS = 7301  # pg_advisory_xact_lock(class, user_id) の class（ほかの用途と重ねない）


def _count_since(db: Session, user: User, since: Any) -> int:
    return int(db.scalar(select(func.count()).select_from(AuditLog).where(
        AuditLog.action == "ai_parse", AuditLog.actor == f"user:{user.id}", AuditLog.at >= since)) or 0)


def check_and_record(db: Session, user: User, section: str | None, chars: int, settings: Settings) -> None:
    """回数を数えて記録するまでを 1 つのトランザクションで行う（同じ人の同時の呼び出しを並ばせる）。commit する。

    PostgreSQL では pg_advisory_xact_lock で社員ごとに並ばせる（commit で外れる）。SQLite では何もしない。
    1 分に AI_RATE_PER_MIN 回、1 日（JST）に AI_DAILY_CAP 回まで。
    """
    if db.get_bind().dialect.name == "postgresql":
        db.execute(text("SELECT pg_advisory_xact_lock(:c, :u)"), {"c": RATE_LOCK_CLASS, "u": user.id})
    now = now_utc()
    try:
        if _count_since(db, user, now - timedelta(minutes=1)) >= settings.ai_rate_per_min:
            raise AiRateLimited("minute")
        day_start = datetime.combine(now.astimezone(JST).date(), time.min, tzinfo=JST)
        if _count_since(db, user, day_start) >= settings.ai_daily_cap:
            raise AiRateLimited("day")
    except AiRateLimited:
        db.rollback()
        raise
    db.add(AuditLog(at=now, actor=f"user:{user.id}", action="ai_parse", target=section, detail={"chars": chars}))
    db.commit()


def round_half(value: Any) -> float | None:
    try:
        d = Decimal(str(value))
    except Exception:  # noqa: BLE001
        return None
    if d <= 0:
        return None
    r = (d * 2).quantize(Decimal("1"), rounding=ROUND_HALF_UP) / 2
    if r <= 0:
        r = Decimal("0.5")
    r = min(r, Decimal("24"))
    f = float(r)
    return int(f) if f.is_integer() else f


def _master(db: Session) -> list[MKoban]:
    return list(db.scalars(select(MKoban).order_by(MKoban.code.desc()).limit(MASTER_LIMIT)))


def parse(db: Session, user: User, text: str, section: str | None, today: date, settings: Settings) -> dict[str, Any]:
    if not settings.ai_enabled:
        raise AiDisabled()
    check_and_record(db, user, section, len(text), settings)

    masters = _master(db)
    by_code = {m.code: m for m in db.scalars(select(MKoban))}
    master_text = "\n".join(f"{m.code}\t{m.customer}\t{m.product}" for m in masters)
    kind = {"today": "本日の作業内容（これからする予定）", "prev": "前日の作業報告（済んだ作業）"}.get(
        section or "", "本日の予定か前日の報告か決まっていない（どちらにも使えるように読む）")
    user_text = (
        f"本日の日付: {today.isoformat()}\n部署: {user.dept or '不明'}\n読み取る欄: {kind}\n\n"
        f"工番マスタ（工番\t受注先\t品名）:\n{master_text}\n\n自由文:\n{text[:MAX_TEXT]}"
    )
    try:
        response = _client(settings).messages.create(
            model=settings.ai_model,
            max_tokens=4096,
            system=SYSTEM_PROMPT,
            messages=[{"role": "user", "content": user_text}],
            output_config={"format": {"type": "json_schema", "schema": ENTRY_SCHEMA}},
        )
    except Exception as exc:  # noqa: BLE001 - 画面には「読み取れませんでした」を返す
        log.warning("ai parse failed: %s", type(exc).__name__)
        raise AiFailed(type(exc).__name__) from exc
    if getattr(response, "stop_reason", "") in ("refusal", "max_tokens"):
        raise AiFailed(str(response.stop_reason))
    raw = next((b.text for b in response.content if getattr(b, "type", "") == "text"), "")
    try:
        data = json.loads(raw)
    except (TypeError, ValueError) as exc:
        raise AiFailed("invalid_json") from exc

    entries: list[dict[str, Any]] = []
    unrecognized: list[str] = []
    for e in data.get("entries") or []:
        if not isinstance(e, dict):
            continue
        detail = str(e.get("detail") or "").strip()[:500]
        if not detail:
            continue
        code = rules.normalize_koban(e.get("kouban"))
        master = by_code.get(code) if code else None
        if code and master is None:
            unrecognized.append(code)
            code = ""
        label = e.get("hoursLabel") if e.get("hoursLabel") in rules.HOURS_LABELS else None
        hours = float(rules.HOURS_LABELS[label]) if label else round_half(e.get("hours"))
        if isinstance(hours, float) and hours.is_integer():
            hours = int(hours)
        entries.append({
            "kouban": code,
            "customer": master.customer if master else "",
            "product": master.product if master else "",
            "detail": detail,
            "hours": hours,
            "hoursLabel": label,
            "continued": bool(e.get("continued")),
        })
    return {"entries": entries, "unrecognized": unrecognized}
