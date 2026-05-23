"""
config.py - TeamTaskMail 設定モジュール

設定値の読み込み優先順位:
  1. ビルド時埋め込み (_baked_config.py) — build.bat で生成
  2. 環境変数 (TEAMTASK_WEBAPP_URL / TEAMTASK_API_TOKEN)

ビルド時に値が埋め込まれた EXE は、配布先 PC で環境変数を設定せずに
そのまま実行できる。開発時に Python で直接動かす場合は環境変数を使う。

担当者ルーティング (v2):
  各 PC の Outlook アカウントメールを OUTLOOK_EMAIL として保持する。
  解決順 (main.py 起動時):
    1. 環境変数 TEAMTASK_OUTLOOK_EMAIL（明示オーバーライド）
    2. EXE と同じフォルダにある outlook_email.txt（任意の上書き）
    3. Outlook COM から既定アカウントを自動検出（既定動作）
  すべて取れなかったときは main.py 側で起動拒否する。
  config.py 時点では 1, 2 のみ解決し、3 は main.py で補完する
  （config.py が outlook COM に依存しないため）。

環境変数（埋め込みがない場合のみ参照）:
    TEAMTASK_WEBAPP_URL    : GAS WebApp デプロイ URL（必須）
    TEAMTASK_API_TOKEN     : EXE 認証トークン（必須）

環境変数（任意。Outlook 自動検出を上書きしたい場合のみ）:
    TEAMTASK_OUTLOOK_EMAIL : EXE が動作する PC の Outlook 既定アカウント
                             メール（outlook_email.txt でも可）

オプション環境変数（埋め込み有無に関わらず常に参照）:
    TEAMTASK_POLLING_INTERVAL : ポーリング間隔（秒）。既定 30
    TEAMTASK_DEBUG            : "1" で DEBUG ログを有効化
"""

import os
import socket
import sys

# ─── ビルド時埋め込み設定の読み込み（存在すれば優先） ──────────────
# _baked_config.py は build.bat が生成し、PyInstaller でバイナリへ取り込まれる。
# Git には含めない（機密のため .gitignore で除外）。
try:
    from . import _baked_config as _baked  # type: ignore
    _BAKED_WEBAPP_URL: str = getattr(_baked, "WEBAPP_URL", "") or ""
    _BAKED_API_TOKEN: str = getattr(_baked, "API_TOKEN", "") or ""
except ImportError:
    _BAKED_WEBAPP_URL = ""
    _BAKED_API_TOKEN = ""

# ─── GAS WebApp URL（埋め込み優先、無ければ環境変数） ─────────────
WEBAPP_URL: str = _BAKED_WEBAPP_URL or os.environ.get(
    "TEAMTASK_WEBAPP_URL",
    ""
)

# ─── EXE 認証トークン（埋め込み優先、無ければ環境変数） ──────────
EXE_API_TOKEN: str = _BAKED_API_TOKEN or os.environ.get(
    "TEAMTASK_API_TOKEN",
    ""
)


def _resolve_exe_dir() -> str:
    """
    EXE（または開発時は python スクリプト）が置かれているフォルダを返す。
    PyInstaller --onefile では sys.executable が EXE 自身のパスを指す。
    """
    if getattr(sys, "frozen", False):
        return os.path.dirname(os.path.abspath(sys.executable))
    return os.path.dirname(os.path.abspath(__file__))


def _read_outlook_email_sidecar() -> str:
    """
    EXE と同じフォルダに置かれた outlook_email.txt から
    Outlook アカウントメールを読み取る（1 行記入想定）。
    ファイルが無い・空・読み取り失敗の場合は空文字を返す。
    """
    sidecar_path = os.path.join(_resolve_exe_dir(), "outlook_email.txt")
    try:
        if not os.path.isfile(sidecar_path):
            return ""
        with open(sidecar_path, "r", encoding="utf-8") as fh:
            for line in fh:
                stripped = line.strip()
                # 空行・コメント (# で始まる) はスキップ
                if not stripped or stripped.startswith("#"):
                    continue
                return stripped
    except OSError:
        pass
    return ""


# ─── 担当者ルーティング: Outlook アカウントメール ────────────────
# 環境変数優先、無ければサイドカーファイル outlook_email.txt から読む。
OUTLOOK_EMAIL: str = (
    os.environ.get("TEAMTASK_OUTLOOK_EMAIL", "").strip()
    or _read_outlook_email_sidecar()
).lower()

# ─── ポーリング間隔（秒） ──────────────────────────────────────────
POLL_INTERVAL_SECONDS: int = int(
    os.environ.get("TEAMTASK_POLLING_INTERVAL", "30")
)

# ─── ハートビート送信間隔（秒）。仕様 §7.4.4 : 60 秒ごと ────────
HEARTBEAT_INTERVAL_SECONDS: int = 60

# ─── このマシンのホスト名 ──────────────────────────────────────────
HOSTNAME: str = socket.gethostname()

# ─── DEBUG フラグ（CLI 引数でも切り替え可） ───────────────────────
DEBUG: bool = os.environ.get("TEAMTASK_DEBUG", "0") == "1"

# ─── EXE バージョン ────────────────────────────────────────────────
VERSION: str = "1.1.0"


def validate() -> None:
    """
    必須設定の存在を検証する。
    いずれか未設定の場合はエラーメッセージを表示して sys.exit(1) する。
    OUTLOOK_EMAIL は Outlook 自動検出のフォールバックがあるため main.py 側で検証する。
    """
    missing = []
    if not WEBAPP_URL:
        missing.append("TEAMTASK_WEBAPP_URL")
    if not EXE_API_TOKEN:
        missing.append("TEAMTASK_API_TOKEN")

    if missing:
        print(
            f"[TeamTaskMail] 起動エラー: 以下の設定が未設定です。\n"
            f"  - " + "\n  - ".join(missing) + "\n"
            f"設定を行ってから再起動してください。",
            file=sys.stderr,
        )
        sys.exit(1)
