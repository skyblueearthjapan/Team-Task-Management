"""メールの件名と本文（実装仕様 7 章）。src/MailQueueService.gs の buildMailBody・formatPrevHoursLabel_・
formatJaDateLabel_ を一字一句同じ形で写したもの。違いは 2 つだけ:

1. 本日の行の「（予定工数: …）」は hours_label があればそれ、無ければ「{hours}時間」、どちらも無ければ付けない。
2. 前日の行の「(N時間)」は hours があるときだけ（hours > 0）。

GAS と同じ出力になることは tests/test_mailbody.py（GAS の関数を node で動かして作った正解）で確かめる。
"""
from __future__ import annotations

from dataclasses import dataclass
from datetime import date
from decimal import Decimal
from typing import Any

SIGNATURE_COMPANY = "株式会社ラインワークス"
SECTION_DASH = "　" + "―" * 25  # GAS の SECTION_DASH（全角空白 1 ＋ ―）と同じ文字列
WEEKDAYS_JA = ["月", "火", "水", "木", "金", "土", "日"]  # date.weekday() の順

# JS の String.prototype.trim が取る空白（ECMAScript の WhiteSpace と LineTerminator）
_JS_WS = (
    "\u0009\u000a\u000b\u000c\u000d          "
    "        　﻿"
)


def js_trim(value: Any) -> str:
    return str(value).strip(_JS_WS)


@dataclass(frozen=True)
class MailLine:
    """本文の 1 項目。hours は Decimal か None。"""

    detail: str
    kouban: str = ""
    customer: str = ""
    product: str = ""
    hours: Decimal | float | None = None
    hours_label: str | None = None
    continued: bool = False


def js_number_text(value: Decimal | float | int) -> str:
    """JS の String(Number) と同じ見た目（4 → "4"、1.5 → "1.5"、0.5 → "0.5"）。0.5 刻みの値で使う。"""
    d = Decimal(str(value)).normalize()
    text = format(d, "f")
    if "." in text:
        text = text.rstrip("0").rstrip(".")
    return text or "0"


def format_ja_date_label(day: date | None) -> str:
    """formatJaDateLabel_: "M/D (曜)"。"""
    if day is None:
        return ""
    return f"{day.month}/{day.day} ({WEEKDAYS_JA[day.weekday()]})"


def format_prev_hours_label(hours: Decimal | float | None) -> str:
    """formatPrevHoursLabel_: hours > 0 のときだけ "(N時間)"。"""
    if hours is None:
        return ""
    if Decimal(str(hours)) <= 0:
        return ""
    return "(" + js_number_text(hours) + "時間)"


def today_duration_text(line: MailLine) -> str:
    """本日の行の予定工数の文字（違い 1）。無ければ ''。"""
    if line.hours_label and js_trim(line.hours_label):
        return js_trim(line.hours_label)
    if line.hours is not None and Decimal(str(line.hours)) > 0:
        return js_number_text(line.hours) + "時間"
    return ""


def build_subject(name: str, today: date) -> str:
    return f"【技術部】{name} 業務報告 {today:%Y/%m/%d}"


def build_mail_body(
    *,
    staff_name: str,
    today_items: list[MailLine],
    prev_items: list[MailLine],
    signature_name: str,
    signature_email: str,
    today_date: date | None = None,
    prev_date: date | None = None,
    signature_company: str = SIGNATURE_COMPANY,
) -> str:
    lines: list[str] = []
    for g in ("田村社長", "関係各位"):
        lines.append(g)
    lines.append("")

    lines.append("お疲れ様です。" + (staff_name or "") + " です。")
    lines.append("本日の業務をご報告いたします。")
    lines.append("")

    today_label = ("▼ " + format_ja_date_label(today_date) + " の作業内容") if today_date else "▼ 本日の作業内容"
    lines.append(today_label + SECTION_DASH)
    # 受け取る Outlook が「余分な改行」と見て見出しと 1 行目をつながないよう、空の行を挟む（2026-12-08）
    lines.append("")
    valid_today = [i for i in today_items if i.detail and js_trim(i.detail) != ""]
    if valid_today:
        for idx, item in enumerate(valid_today):
            koban_parts = [p for p in (item.kouban, item.customer, item.product) if p]
            if koban_parts:
                lines.append(f"{idx + 1}. " + " ".join(koban_parts))
            detail = js_trim(item.detail)
            duration = today_duration_text(item)
            duration_str = "（予定工数: " + duration + "）" if duration else ""
            prefix = "   " if koban_parts else f"{idx + 1}. "
            lines.append(prefix + detail + duration_str)
            lines.append("")
    else:
        lines.append("（なし）")
        lines.append("")

    prev_label = ("▼ " + format_ja_date_label(prev_date) + " の作業報告") if prev_date else "▼ 前日までの作業報告"
    lines.append(prev_label + SECTION_DASH)
    # 受け取る Outlook が「余分な改行」と見て見出しと 1 行目をつながないよう、空の行を挟む（2026-12-08）
    lines.append("")
    valid_prev = [i for i in prev_items if i.detail and js_trim(i.detail) != ""]
    if valid_prev:
        for idx, item in enumerate(valid_prev):
            koban_parts = [p for p in (item.kouban, item.customer, item.product) if p]
            if koban_parts:
                lines.append(f"{idx + 1}. " + " ".join(koban_parts))
            detail = js_trim(item.detail)
            prefix = "   " if koban_parts else f"{idx + 1}. "
            # 「完了」「継続中」はメールに書かない（2026-12-08 オーナー決定）。継続・完了の印は画面と日報にだけ残す
            lines.append(prefix + detail + format_prev_hours_label(item.hours))
            lines.append("")
    else:
        lines.append("（なし）")
    lines.append("")

    lines.append("以上、よろしくお願いいたします。")
    lines.append("")
    lines.append("-----------------------------------------------------------")
    lines.append("               " + (signature_company or SIGNATURE_COMPANY))
    lines.append("　　　　　　　　　" + (signature_name or ""))
    lines.append("　　　　Mail:" + (signature_email or ""))
    lines.append("-----------------------------------------------------------")
    return "\n".join(lines)
