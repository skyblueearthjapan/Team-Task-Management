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

1. 証明書を CurrentUser の「信頼されたルート証明機関」だけに入れる（ファイル便を入れた PC では済んでいます）。前の版のセットアップが「信頼された発行元」に入れた同じ拇印の証明書は外します。ただし、ファイル便のアプリ（ClickOnce）が入っている PC では、ファイル便が使うのでそのままにします。
2. `TeamTask.zip` を取り、`TeamTask.zip.sha256` と比べ、中のファイルを一つずつ確かめる（下の「中身の確かめ方」）。
3. `%LOCALAPPDATA%\Programs\TeamTask\app` に入れ、スタートメニュー・デスクトップ・スタートアップ（`--minimized`、通知領域で起動）にショートカットを作る。

## 自動の更新

heartbeat の `latestVersion` が今の版より新しいと、zip を取って SHA-256 を比べ、`%LOCALAPPDATA%\Programs\TeamTask\app-new-{版}` に展開します。中身の確かめ方に合うときだけ、アプリを閉じて小さな cmd が `app` と入れ替え、起動し直します。メールの処理の途中では更新しません。`app` 以外の場所（作った直後の bin など）から動かしたアプリは更新しません。

### 中身の確かめ方（自動の更新とセットアップで同じ）

- zip の中は `TeamTask.exe`・`TeamTask.exe.config`・`Microsoft.Web.WebView2.Core.dll`・`Microsoft.Web.WebView2.WinForms.dll`・`WebView2Loader.dll` の 5 つだけです。ほかのファイルやフォルダーがあれば入れません。
- `TeamTask.exe` は署名が有効で、拇印が今の exe（セットアップでは中に入っている証明書）と同じこと。
- WebView2 の 3 つは署名が有効で、署名者に `O=Microsoft Corporation` があること。
- `TeamTask.exe.config` は SHA-256 が exe に埋めた値と同じこと。値はビルドのとき `TeamTask.csproj` の `EmbedConfigHash` が `BuildInfo.ConfigSha256` に書きます。
- 自動の更新では、新しい exe のファイルの版が `latestVersion` と同じで、今の版より新しいこと（古い版には戻しません）。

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
- 宛先は 1 件ずつ `Recipients.Add` で入れ、`ResolveAll` で確かめます。`;` `,` `<` `>` や空白を含むもの、`@` が 1 つでないものは `failed` にします。
- 送信アカウントは入れた後に読み直し、`fromEmail` と違えば送らずに `failed`（送信アカウントを設定できませんでした）にします。
- Outlook の処理で起きた失敗は、Save/Send を始める前なら `failed`、始めた後なら下書き・送信とも `uncertain` にします。
- 結果の報告に 409 が返ったときは、本文の `code`（または `error`）が `lease_expired_accepting` なら一度だけ送り直します。それ以外は送り直さず、送信済み・下書き済みの件は記録（journal）を残したまま、その旨を logs に書きます。
