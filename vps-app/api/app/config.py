"""環境変数の読み込み（実装仕様 11 章）。必須の値が欠けている・危ない組み合わせのときは起動しない（fail-closed）。

参照実装（kouban-buhin-shinsei の app/config.py）を写して Team Task 用に直したもの。
本番データのシート（GAS に付いたスプレッドシート）とマスタ元の ID はコードにも定数として持ち、
.env の値と違えば起動しない。
"""
from __future__ import annotations

import re
from functools import lru_cache
from typing import Literal

from cryptography.fernet import Fernet
from pydantic import Field, field_validator, model_validator
from pydantic_settings import BaseSettings, SettingsConfigDict

from app.timeutil import parse_jst_until

# 本番データのスプレッドシート（GAS 版 Team Task が今使っているもの）。移行の元と戻しの書き先。
PROD_SPREADSHEET_ID_FIXED = "1LHO8WMPUx1jKK7siZpxEiJjEhISMkyTpNFOZj5Wy120"
# マスタ元（工番・業務NO・社内カレンダー・作業員マスタ）。読むだけ。どの環境からも書かない。
MASTER_SOURCE_SPREADSHEET_ID_FIXED = "1iu5HoaknlW1W1HheeYv0jqcRq-aY0SyEE2seQd2pHkQ"

_EMAIL_RE = re.compile(r"^[^@\s]+@[^@\s]+$")


def split_emails(value: str | None) -> list[str]:
    """カンマ・改行・セミコロン区切りのメール。小文字にして空を除く。"""
    return [e.strip().lower() for e in re.split(r"[,\n;]", value or "") if e.strip()]


class Settings(BaseSettings):
    model_config = SettingsConfigDict(env_file=None, extra="ignore", case_sensitive=False)

    app_env: Literal["staging", "production"]
    database_url: str = Field(min_length=1)
    public_origin: str = Field(min_length=1)

    # 管理画面の Google ログインと委任
    google_oauth_client_id: str = Field(min_length=1)
    google_oauth_client_secret: str = Field(min_length=1)
    session_secret: str = Field(min_length=32)
    admin_session_max_age_days: int = Field(default=14, ge=1, le=90)
    admin_session_idle_hours: int = Field(default=12, ge=1, le=24 * 90)
    allowed_domain: str = Field(min_length=1)
    bootstrap_admins: str = "imaizumi@lineworks-local.info"
    fernet_key: str = Field(min_length=1)
    delegate_email: str = Field(min_length=1)

    # シート
    master_source_spreadsheet_id: str = Field(min_length=1)
    prod_spreadsheet_id: str = Field(min_length=1)
    staging_spreadsheet_id: str = ""
    writeback_until: str = ""

    # 作業日報アプリの受け口（8 章）
    nippo_api_base: str = "https://daily-report.lineworks-local.net"
    nippo_api_token: str = ""
    nippo_submit_enabled: bool = False

    # AI 補助（12 章）
    anthropic_api_key: str = ""
    ai_model: str = "claude-haiku-5-5"
    ai_rate_per_min: int = Field(default=5, ge=1, le=100)
    ai_daily_cap: int = Field(default=100, ge=1, le=10000)  # 1 人 1 日（JST）の上限

    # PC のアプリの登録コードの有効時間
    registration_code_ttl_hours: int = Field(default=72, ge=1, le=24 * 7)

    # 管理者への知らせ（9 章 device_watch）
    admin_notify_to: str = ""

    # PC のアプリの最新版（5 章 heartbeat）
    desktop_latest_version: str = ""
    desktop_update_url: str = ""
    desktop_update_sha256: str = ""

    @field_validator("public_origin")
    @classmethod
    def _origin(cls, v: str) -> str:
        v = v.strip().rstrip("/")
        if not v.startswith("https://"):
            raise ValueError("PUBLIC_ORIGIN は https:// で始めてください")
        return v

    @field_validator("allowed_domain", "delegate_email", "admin_notify_to")
    @classmethod
    def _lower(cls, v: str) -> str:
        return v.strip().lower()

    @field_validator("master_source_spreadsheet_id", "prod_spreadsheet_id", "staging_spreadsheet_id",
                     "nippo_api_token", "anthropic_api_key", "ai_model")
    @classmethod
    def _strip(cls, v: str) -> str:
        return v.strip()

    @field_validator("nippo_api_base")
    @classmethod
    def _base(cls, v: str) -> str:
        v = v.strip().rstrip("/")
        if v and not v.startswith("https://"):
            raise ValueError("NIPPO_API_BASE は https:// で始めてください")
        return v

    @field_validator("writeback_until")
    @classmethod
    def _until(cls, v: str) -> str:
        parse_jst_until(v)  # 形が違えば起動しない
        return v.strip()

    @field_validator("fernet_key")
    @classmethod
    def _fernet(cls, v: str) -> str:
        try:
            Fernet(v.encode())
        except Exception as exc:  # noqa: BLE001 - 形式違いはすべて起動失敗にする
            raise ValueError("FERNET_KEY が Fernet の鍵の形式ではありません") from exc
        return v

    @model_validator(mode="after")
    def _safety(self) -> "Settings":
        if self.prod_spreadsheet_id != PROD_SPREADSHEET_ID_FIXED:
            raise ValueError("PROD_SPREADSHEET_ID が本番データのスプレッドシートの ID と違います")
        if self.master_source_spreadsheet_id != MASTER_SOURCE_SPREADSHEET_ID_FIXED:
            raise ValueError("MASTER_SOURCE_SPREADSHEET_ID がマスタ元の ID と違います")
        if not self.bootstrap_admin_list:
            raise ValueError("BOOTSTRAP_ADMINS が空です")
        if not self.delegate_email.endswith("@" + self.allowed_domain):
            raise ValueError("DELEGATE_EMAIL は社内ドメインのアドレスにしてください")
        if self.staging_spreadsheet_id and self.staging_spreadsheet_id in (
            self.prod_spreadsheet_id, self.master_source_spreadsheet_id
        ):
            raise ValueError("STAGING_SPREADSHEET_ID が本番（またはマスタ元）のスプレッドシートを指しています")
        if self.admin_notify_to and not all(_EMAIL_RE.match(e) for e in split_emails(self.admin_notify_to)):
            raise ValueError("ADMIN_NOTIFY_TO がメールアドレスの形ではありません")
        return self

    @property
    def bootstrap_admin_list(self) -> list[str]:
        return split_emails(self.bootstrap_admins)

    @property
    def admin_notify_list(self) -> list[str]:
        return split_emails(self.admin_notify_to) or self.bootstrap_admin_list

    @property
    def is_staging(self) -> bool:
        return self.app_env == "staging"

    @property
    def is_production(self) -> bool:
        return self.app_env == "production"

    @property
    def ai_enabled(self) -> bool:
        return bool(self.anthropic_api_key)

    @property
    def oauth_redirect_uri(self) -> str:
        return self.public_origin + "/auth/callback"

    @property
    def delegate_redirect_uri(self) -> str:
        return self.public_origin + "/auth/google-delegate/callback"


@lru_cache(maxsize=1)
def get_settings() -> Settings:
    return Settings()  # type: ignore[call-arg]
