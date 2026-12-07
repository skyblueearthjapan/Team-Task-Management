# タスク管理 PC のアプリ（desktop/）

.NET Framework 4.8 と WebView2 で作った Windows のアプリです。窓・登録・Outlook の操作だけを持ち、画面は VPS の `https://task.lineworks-local.net/app` を WebView2 で出します。取り決めは `docs/vps-implementation-spec.md` の 2-1・2-2・5・6 章です。

## 作り方

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File desktop\build.ps1 [-Version 1.0.1]
```

- 試験 → 署名 → 署名した exe での試験 → zip の順に進みます。どれかが失敗すると止まります。
- 署名はファイル便と同じ証明書（拇印 `145BD5EC749A85E0FAB995866FD1D80A5E619A6F`）です。pfx とパスワードのファイルは `D:\projects\LW_ FILE Transfer\.secrets` から読みます（`TEAMTASK_SIGN_PFX`・`TEAMTASK_SIGN_PASSWORD_FILE` で替えられます）。どちらも git に入れません。
- 時刻の証明は `http://timestamp.digicert.com` です。使えないときは時刻の証明なしで署名し、警告を出します（`TEAMTASK_TIMESTAMP_URL` で替えられます）。
- できるもの（git には入れません）: `vps-app/web/static/install/TeamTask.zip`、`TeamTask.zip.sha256`、`version.json`（`{"version","sha256","size","url","signed"}`）。VPS の heartbeat が返す `latestVersion`・`updateUrl`・`updateSha256` は、この `version.json` の値を使ってください。
- 必要なもの: .NET 8 SDK（`dotnet`）だけです。Visual Studio と signtool は使いません。

試験だけを動かすとき: `dotnet run --project desktop\TeamTask.Tests\TeamTask.Tests.csproj -c Release`（環境変数 `TEAMTASK_SIGNED_EXE` に署名済みの exe を入れると、署名の比べ方も試します）。

## 配り方

社員は `https://task.lineworks-local.net/install/` を開き、`TeamTask-Setup.cmd` を保存して開きます（共有フォルダには置きません）。セットアップは次のことをします。

1. 証明書を CurrentUser の「信頼された発行元」と「信頼されたルート証明機関」に入れる（ファイル便を入れた PC では済んでいます）。
2. `TeamTask.zip` を取り、`TeamTask.zip.sha256` と比べ、exe の署名を確かめる。
3. `%LOCALAPPDATA%\Programs\TeamTask\app` に入れ、スタートメニュー・デスクトップ・スタートアップ（`--minimized`、通知領域で起動）にショートカットを作る。

## 自動の更新

heartbeat の `latestVersion` が今の版より新しいと、zip を取って SHA-256 を比べ、`%LOCALAPPDATA%\Programs\TeamTask\app-new-{版}` に展開します。新しい exe の署名が有効で、署名した証明書の拇印が今の exe と同じときだけ、アプリを閉じて小さな cmd が `app` と入れ替え、起動し直します。メールの処理の途中では更新しません。`app` 以外の場所（作った直後の bin など）から動かしたアプリは更新しません。

## PC に置くもの（`%LOCALAPPDATA%\TeamTask`）

| ファイル | 中身 |
|---|---|
| `device.dat` | 端末の合い言葉（DPAPI・CurrentUser で暗号化） |
| `journal.jsonl` | メールの記録（PREPARED → CALLING → DONE → REPORTED）。同じ依頼を二度処理しないためのもの |
| `state.json` | 登録した人の名前とメール、窓の位置 |
| `settings.json` | 試験のときだけ人が書く。`{"baseUrl":"http://127.0.0.1:8000"}` |
| `logs\` | 14 日分の記録（合い言葉・本文・宛先は書きません） |
| `WebView2\` | WebView2 のデータ |

## 決めたこと

- `set-title` の `title` は窓のタイトル全体として使います（例 `タスク管理 — 今泉`）。
- Outlook が閉じているときの heartbeat は Outlook を起動せず、`outlookOk` は「クラシックの Outlook が入っているか」で返します。依頼を処理するときは Outlook を起動します。
- 送信の途中で落ちた件（CALLING のまま）は `uncertain`、Outlook に触る前に落ちた件（PREPARED のまま）は `failed` で知らせ、自動で送り直しません。
