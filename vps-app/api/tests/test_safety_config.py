"""設定の fail-closed と安全装置（実装仕様 11 章）、/healthz。"""
from __future__ import annotations

import pytest
from pydantic import ValidationError

from app import safety
from conftest import MASTER_SOURCE, PROD_SHEET, make_settings


def test_wrong_fixed_ids_refuse_to_start():
    with pytest.raises(ValidationError):
        make_settings(prod_spreadsheet_id="other")
    with pytest.raises(ValidationError):
        make_settings(master_source_spreadsheet_id="other")
    with pytest.raises(ValidationError):
        make_settings(staging_spreadsheet_id=PROD_SHEET)
    with pytest.raises(ValidationError):
        make_settings(public_origin="http://task.lineworks-local.net")
    with pytest.raises(ValidationError):
        make_settings(fernet_key="not-a-key")
    with pytest.raises(ValidationError):
        make_settings(writeback_until="12/14")


def test_defaults():
    s = make_settings()
    assert s.ai_model == "claude-haiku-5-5" and s.ai_rate_per_min == 5 and s.bootstrap_admin_list
    assert s.nippo_api_base == "https://daily-report.lineworks-local.net"


def test_staging_never_writes_prod_or_master():
    s = make_settings()
    with pytest.raises(safety.UnsafeWriteError, match="本番"):
        safety.assert_writable_spreadsheet(PROD_SHEET, s)
    with pytest.raises(safety.UnsafeWriteError, match="マスタ元"):
        safety.assert_writable_spreadsheet(MASTER_SOURCE, s)
    with pytest.raises(safety.UnsafeWriteError):
        safety.assert_writable_spreadsheet("somewhere-else", s)
    assert safety.assert_writable_spreadsheet("staging-sheet-id", s) == "staging-sheet-id"
    with pytest.raises(safety.UnsafeWriteError):
        safety.writeback_spreadsheet_id(s)
    assert not safety.writeback_allowed(s) and not safety.nippo_send_allowed(s)


def test_production_writes_only_prod():
    s = make_settings(app_env="production")
    assert safety.writeback_spreadsheet_id(s) == PROD_SHEET
    with pytest.raises(safety.UnsafeWriteError):
        safety.assert_writable_spreadsheet("staging-sheet-id", s)
    with pytest.raises(safety.UnsafeWriteError):
        safety.assert_writable_spreadsheet(MASTER_SOURCE, s)
    assert not safety.nippo_send_allowed(s)
    assert safety.nippo_send_allowed(make_settings(app_env="production", nippo_submit_enabled=True,
                                                   nippo_api_token="t" * 40))


def test_verify_startup():
    safety.verify_startup(make_settings())
    safety.verify_startup(make_settings(app_env="production"))
    with pytest.raises(safety.UnsafeWriteError):
        safety.verify_startup(make_settings(nippo_submit_enabled=True))


def test_sheets_write_goes_through_safety(db):
    from app.services.google_api import GoogleHttp, SheetsApi

    called = []
    api = SheetsApi(GoogleHttp(lambda: None), make_settings())
    api.http.json = lambda *a, **k: called.append(a) or {}
    with pytest.raises(safety.UnsafeWriteError):
        api.update_values(PROD_SHEET, [])
    with pytest.raises(safety.UnsafeWriteError):
        api.update_values(MASTER_SOURCE, [])
    assert called == []
    api.update_values("staging-sheet-id", [])
    assert len(called) == 1


def test_healthz(client):
    res = client.get("/healthz")
    assert res.status_code == 200 and res.json() == {"ok": True, "env": "staging"}
