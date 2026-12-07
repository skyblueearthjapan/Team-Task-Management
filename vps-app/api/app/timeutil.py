"""時刻。DB には UTC の時刻を入れ、画面へは日本時間（+09:00）の ISO で返す。"""
from __future__ import annotations

import math
from datetime import date, datetime, timedelta, timezone
from zoneinfo import ZoneInfo

JST = ZoneInfo("Asia/Tokyo")
UTC = timezone.utc
# スプレッドシートの日付のシリアル値の 0（1899-12-30）
SHEET_EPOCH = datetime(1899, 12, 30)


def now_utc() -> datetime:
    return datetime.now(UTC)


def now_jst() -> datetime:
    return datetime.now(JST)


def today_jst() -> date:
    return now_jst().date()


def to_jst(value: datetime) -> datetime:
    """時差付きの日時を日本時間に。時差のない値は UTC とみなす。"""
    if value.tzinfo is None:
        value = value.replace(tzinfo=UTC)
    return value.astimezone(JST)


def iso_jst(value: datetime | None) -> str | None:
    """画面へ返す時刻（ISO、+09:00）。"""
    if value is None:
        return None
    return to_jst(value).isoformat(timespec="seconds")


def ymd(value: date | None) -> str | None:
    return value.isoformat() if value is not None else None


def parse_ymd(value: str | None) -> date | None:
    """YYYY-MM-DD → date。形が違えば None。"""
    text = (value or "").strip()
    try:
        return date.fromisoformat(text) if len(text) == 10 else None
    except ValueError:
        return None


def serial_to_date(x: float) -> date:
    """日付のセル（シリアル値）を日付にする（端数の時刻は捨てる）。"""
    return (SHEET_EPOCH + timedelta(days=math.floor(float(x)))).date()


def serial_to_datetime(x: float, tz: str = "Asia/Tokyo") -> datetime:
    """日時のセル（シリアル値）を、シートの時間帯の壁時計として読んで時差付きにする。"""
    return (SHEET_EPOCH + timedelta(days=float(x))).replace(tzinfo=ZoneInfo(tz))


def parse_jst_until(value: str | None) -> datetime | None:
    """「この日時まで」の設定（日本時間）を datetime にする。空なら None、形が違えば ValueError。

    yyyy-MM-dd HH:mm[:ss]（T 区切りも可）はその時刻まで。yyyy-MM-dd だけならその日の終わりまで。
    """
    text = (value or "").strip()
    if not text:
        return None
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%Y-%m-%dT%H:%M:%S", "%Y-%m-%dT%H:%M"):
        try:
            return datetime.strptime(text, fmt).replace(tzinfo=JST)
        except ValueError:
            pass
    try:
        day = datetime.strptime(text, "%Y-%m-%d").replace(tzinfo=JST)
    except ValueError:
        raise ValueError(f"日本時間の日時（yyyy-MM-dd HH:mm）の形ではありません: {text}") from None
    return day + timedelta(days=1)
