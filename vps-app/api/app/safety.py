"""安全装置（実装仕様 11 章）。参照実装の safety.py の型を写したもの。

- どの環境でも、マスタ元（MASTER_SOURCE_SPREADSHEET_ID）へは書かない（読むだけ）。
- staging: 本番データのシート（PROD_SPREADSHEET_ID）へは書かない。書いてよいのは STAGING_SPREADSHEET_ID だけ。
- production: 書いてよいのは PROD_SPREADSHEET_ID だけ（writeback の書き先）。
- writeback と作業日報アプリへの送信は production だけ（writeback_allowed / nippo_send_allowed）。

呼ぶ場所: 起動時（verify_startup。api と worker）と、シートへ書く直前（services/sheets.SheetsApi.write_values）。
"""
from __future__ import annotations

from app.config import MASTER_SOURCE_SPREADSHEET_ID_FIXED, Settings, get_settings


class UnsafeWriteError(RuntimeError):
    """許可していない書き込み先。処理を止める（握りつぶさない）。"""


NEVER_WRITABLE_SPREADSHEET_IDS = frozenset({MASTER_SOURCE_SPREADSHEET_ID_FIXED})


def _settings(settings: Settings | None) -> Settings:
    return settings or get_settings()


def writable_spreadsheet_ids(settings: Settings | None = None) -> frozenset[str]:
    s = _settings(settings)
    if s.is_staging:
        return frozenset({s.staging_spreadsheet_id} - {""})
    return frozenset({s.prod_spreadsheet_id})


def assert_writable_spreadsheet(spreadsheet_id: str, settings: Settings | None = None) -> str:
    """書き込んでよいスプレッドシートか（許可リスト）。ほかは UnsafeWriteError。"""
    s = _settings(settings)
    sid = (spreadsheet_id or "").strip()
    if not sid:
        raise UnsafeWriteError("書き込み先のスプレッドシート ID が空です")
    if sid in NEVER_WRITABLE_SPREADSHEET_IDS:
        raise UnsafeWriteError("読むだけのスプレッドシート（マスタ元）へは書き込めません")
    if s.is_staging and sid == s.prod_spreadsheet_id:
        raise UnsafeWriteError("ステージングから本番のスプレッドシートへは書き込めません")
    if sid not in writable_spreadsheet_ids(s):
        raise UnsafeWriteError("書き込みを許可していないスプレッドシートです")
    return sid


def writeback_spreadsheet_id(settings: Settings | None = None) -> str:
    """writeback の書き先。production だけ（staging は UnsafeWriteError）。"""
    s = _settings(settings)
    if not s.is_production:
        raise UnsafeWriteError("writeback は production だけで動かします")
    return assert_writable_spreadsheet(s.prod_spreadsheet_id, s)


def writeback_allowed(settings: Settings | None = None) -> bool:
    return _settings(settings).is_production


def nippo_send_allowed(settings: Settings | None = None) -> bool:
    """作業日報アプリへ本当に送ってよいか（production かつ NIPPO_SUBMIT_ENABLED かつ token あり）。"""
    s = _settings(settings)
    return s.is_production and s.nippo_submit_enabled and bool(s.nippo_api_token)


def verify_startup(settings: Settings | None = None) -> None:
    """起動時の確認（api と worker）。危ない組み合わせなら UnsafeWriteError で起動しない。"""
    s = _settings(settings)
    if s.is_staging:
        if s.staging_spreadsheet_id:
            assert_writable_spreadsheet(s.staging_spreadsheet_id, s)
        if s.nippo_submit_enabled and s.nippo_api_base.rstrip("/") == "https://daily-report.lineworks-local.net":
            # staging では送らない（dryRun）。設定の取り違えに気づけるよう止める。
            raise UnsafeWriteError("ステージングで NIPPO_SUBMIT_ENABLED=true にはできません（本番の作業日報に入るため）")
    else:
        writeback_spreadsheet_id(s)
