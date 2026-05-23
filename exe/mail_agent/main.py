"""
main.py - TeamTaskMail EXE エージェント エントリポイント

起動方法（開発時）:
    cd "C:\\Users\\<user>\\Documents\\Team Task Management\\exe"
    python -m mail_agent.main

    オプション:
        --debug   DEBUG レベルのログを出力する

本番（PyInstaller ビルド後）:
    dist\\v1.0.0\\TeamTaskMail.exe

メインループの挙動（仕様 §8.1）:
    - 30 秒ごとに pickMailItem をポーリング
    - 60 秒ごとに heartbeat を送信
    - KeyboardInterrupt / SIGTERM でグレースフルシャットダウン
    - 例外発生時はログ出力後にループ継続（クラッシュしない）
"""

import argparse
import json
import signal
import sys
import time
from typing import Optional

# ─── 相対インポート（パッケージ実行時）、直接実行時の互換処理 ──────
try:
    from .config import (
        EXE_API_TOKEN,
        HEARTBEAT_INTERVAL_SECONDS,
        HOSTNAME,
        OUTLOOK_EMAIL as OUTLOOK_EMAIL_OVERRIDE,
        POLL_INTERVAL_SECONDS,
        VERSION,
        validate,
    )
    from .logger import logger, setup_logger
    from .outlook_client import create_draft, get_default_email_address, send_directly
    from .poller import complete_mail_item, heartbeat, pick_mail_item
    from .template import build_body, build_subject
except ImportError:
    # PyInstaller でバンドルされた場合や sys.path が通っている場合のフォールバック
    from config import (  # type: ignore[no-redef]
        EXE_API_TOKEN,
        HEARTBEAT_INTERVAL_SECONDS,
        HOSTNAME,
        OUTLOOK_EMAIL as OUTLOOK_EMAIL_OVERRIDE,
        POLL_INTERVAL_SECONDS,
        VERSION,
        validate,
    )
    from logger import logger, setup_logger  # type: ignore[no-redef]
    from outlook_client import create_draft, get_default_email_address, send_directly  # type: ignore[no-redef]
    from poller import complete_mail_item, heartbeat, pick_mail_item  # type: ignore[no-redef]
    from template import build_body, build_subject  # type: ignore[no-redef]


# ─── グレースフルシャットダウン用フラグ ───────────────────────────
_shutdown_requested = False


# ─── 担当者ルーティング: Outlook メール解決 ───────────────────────

def _resolve_outlook_email() -> str:
    """
    EXE が利用する Outlook 既定アカウントメールを解決する。
    優先順位:
      1. 環境変数 TEAMTASK_OUTLOOK_EMAIL（config 側で先に読み込み済み）
      2. outlook_email.txt サイドカーファイル（同上）
      3. Outlook COM から自動検出
    上記すべてで取得できなかった場合は空文字を返す。
    """
    if OUTLOOK_EMAIL_OVERRIDE:
        logger.info(
            f"OUTLOOK_EMAIL: 環境変数/outlook_email.txt から取得 "
            f"({OUTLOOK_EMAIL_OVERRIDE})"
        )
        return OUTLOOK_EMAIL_OVERRIDE
    try:
        detected = get_default_email_address()
        if detected:
            logger.info(f"OUTLOOK_EMAIL: Outlook 既定アカウントから自動検出 ({detected})")
            return detected
    except RuntimeError as exc:
        logger.error(f"OUTLOOK_EMAIL: Outlook 自動検出に失敗: {exc}")
    return ""


def _handle_signal(signum, frame) -> None:  # noqa: ANN001
    """SIGTERM / SIGINT ハンドラ。ループを止めるフラグを立てる。"""
    global _shutdown_requested
    logger.info(f"シャットダウン要求を受信しました (signal={signum})。次のループ後に停止します。")
    _shutdown_requested = True


# ─── アイテム処理 ─────────────────────────────────────────────────

def process_item(item: dict) -> None:
    """
    MailQueue の 1 レコードを処理する。

    フロー（仕様 §8.1）:
        1. toAddresses（カンマ区切り文字列）を split でリスト化
        2. subjectVars / bodyVars（JSON 文字列）を json.loads でパース
        3. EXE 内ハードコードテンプレートで件名・本文を生成
        4. mode='draft' → create_draft → completeMailItem('drafted')
           mode='send'  → プロファイル一致確認 → send_directly → completeMailItem('sent')
           不一致       → completeMailItem('failed', 'outlook_profile_mismatch')
        5. 例外時       → completeMailItem('failed', エラーメッセージ)

    :param item: MailQueue レコード dict
    """
    item_id: str = item.get("id", "")
    mode: str = item.get("mode", "draft")
    logger.info(f"処理開始: id={item_id} mode={mode}")

    # GAS pickMailItem が §7.4.2③ email_mismatch で failed にしたレコードはスキップ
    if item.get("status") == "failed":
        logger.warning(
            f"GAS 側で既に failed: id={item_id} "
            f"errorMessage={item.get('errorMessage', '')}"
        )
        return  # GAS 側で既に状態確定しているので何もしない

    try:
        # 宛先の展開（仕様 §6.3: toAddresses はカンマ区切り string）
        raw_to: str = item.get("toAddresses", "") or ""
        to_addresses: list[str] = [a.strip() for a in raw_to.split(",") if a.strip()]

        if not to_addresses:
            raise ValueError(f"toAddresses が空です: '{raw_to}'")

        # subjectVars / bodyVars は JSON 文字列
        subject_vars: dict = json.loads(item.get("subjectVars") or "{}")
        body_vars: dict = json.loads(item.get("bodyVars") or "{}")

        subject: str = build_subject(subject_vars)
        body: str = build_body(body_vars)

        if mode == "draft":
            create_draft(to_addresses, subject, body)
            complete_mail_item(item_id, "drafted")
            logger.info(f"下書き作成完了: id={item_id}")

        elif mode == "send":
            # ④ 直接送信前のプロファイル一致確認（仕様 §7.4.2 ④）
            target_email: str = (item.get("targetStaffEmail") or "").lower().strip()
            current_email: str = get_default_email_address()

            if current_email != target_email:
                logger.warning(
                    f"Outlook プロファイル不一致: "
                    f"現在のプロファイル={current_email!r} "
                    f"対象スタッフ={target_email!r} "
                    f"id={item_id}"
                )
                complete_mail_item(item_id, "failed", "outlook_profile_mismatch")
                return

            send_directly(to_addresses, subject, body)
            complete_mail_item(item_id, "sent")
            logger.info(f"送信完了: id={item_id}")

        else:
            error_msg = f"unknown mode: {mode}"
            logger.error(f"不明なモード: {error_msg} id={item_id}")
            complete_mail_item(item_id, "failed", error_msg)

    except Exception as exc:  # noqa: BLE001
        error_msg = str(exc)[:500]
        logger.exception(f"処理失敗: id={item_id} error={error_msg}")
        # completeMailItem で GAS 側に通知（failed に遷移）
        try:
            complete_mail_item(item_id, "failed", error_msg)
        except Exception as notify_exc:  # noqa: BLE001
            logger.error(f"completeMailItem 通知にも失敗しました: {notify_exc}")


# ─── メインループ ─────────────────────────────────────────────────

def main_loop(outlook_email: str) -> None:
    """
    30 秒ごとに MailQueue をポーリングし、60 秒ごとにハートビートを送信する。
    例外が発生してもループを継続する（クラッシュしない設計）。
    """
    logger.info(
        f"TeamTaskMail v{VERSION} 起動 hostname={HOSTNAME} "
        f"outlookEmail={outlook_email}"
    )
    last_heartbeat_at: float = 0.0

    while not _shutdown_requested:
        loop_start = time.time()

        try:
            # ─ ハートビート（60 秒ごと） ───────────────────────────
            if loop_start - last_heartbeat_at >= HEARTBEAT_INTERVAL_SECONDS:
                if heartbeat(HOSTNAME):
                    logger.debug("ハートビート送信 OK")
                else:
                    logger.warning("ハートビート送信失敗（次回ループで再試行）")
                last_heartbeat_at = loop_start

            # ─ MailQueue ポーリング ────────────────────────────────
            # 担当者ルーティング (v2): outlookEmail を渡し、自分の Outlook
            # と一致するレコードのみ取得する。
            item: Optional[dict] = pick_mail_item(HOSTNAME, outlook_email)

            if item is not None:
                process_item(item)
            else:
                logger.debug("pending なし。次のポーリングまで待機します。")

        except Exception as exc:  # noqa: BLE001
            # メインループ自体の例外は記録してループ継続（クラッシュしない）
            logger.exception(f"メインループで予期せぬ例外が発生しました: {exc}")

        # ─ 次のポーリングまで待機 ─────────────────────────────────
        elapsed = time.time() - loop_start
        remaining = max(0.0, POLL_INTERVAL_SECONDS - elapsed)
        while remaining > 0 and not _shutdown_requested:
            time.sleep(min(1.0, remaining))
            remaining -= 1.0

    logger.info("TeamTaskMail を正常終了しました。")


# ─── エントリポイント ─────────────────────────────────────────────

def main() -> None:
    """
    コマンドライン引数をパースし、ロガーをセットアップしてメインループを起動する。
    """
    parser = argparse.ArgumentParser(
        prog="TeamTaskMail",
        description="機械設計技術部 タスク管理 メールエージェント",
    )
    parser.add_argument(
        "--debug",
        action="store_true",
        help="DEBUG レベルのログを出力する",
    )
    args = parser.parse_args()

    # ロガー初期化（config.DEBUG または --debug フラグ）
    try:
        from .config import DEBUG as CONFIG_DEBUG  # type: ignore[assignment]
    except ImportError:
        from config import DEBUG as CONFIG_DEBUG  # type: ignore[no-redef,assignment]

    setup_logger(debug=args.debug or CONFIG_DEBUG)

    # 必須環境変数の検証（未設定なら sys.exit）
    validate()

    # 担当者ルーティング: Outlook メールを解決（env / sidecar / 自動検出）
    outlook_email = _resolve_outlook_email()
    if not outlook_email:
        print(
            "[TeamTaskMail] 起動エラー: Outlook メールアドレスを解決できませんでした。\n"
            "  - Outlook の既定アカウントが設定されていること、\n"
            "  - または環境変数 TEAMTASK_OUTLOOK_EMAIL を設定するか、\n"
            "  - EXE と同じフォルダに outlook_email.txt を 1 行記入してください。",
            file=sys.stderr,
        )
        sys.exit(1)

    # シグナルハンドラ登録（SIGTERM / SIGINT）
    signal.signal(signal.SIGTERM, _handle_signal)
    signal.signal(signal.SIGINT, _handle_signal)

    try:
        main_loop(outlook_email)
    except KeyboardInterrupt:
        logger.info("KeyboardInterrupt を受信しました。終了します。")
        sys.exit(0)


if __name__ == "__main__":
    main()
