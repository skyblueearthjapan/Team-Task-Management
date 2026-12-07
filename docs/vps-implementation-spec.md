# Team Task Management VPS 版 実装仕様（段階 2）

作成 2026-12-07 夜。ディレクター（Claude）。計画書 `docs/vps-migration-plan.md` の決定に従う。画面の正本は `docs/mock-v2/`（案B）。
この文書は並行して作る担当（B=VPS の API と worker、W=VPS の画面、P=PC のアプリ）の取り決め。**担当をまたぐ形（API・メッセージ・ファイル名）はここに書いたとおりに作る。** 変えたいときはディレクターに言う。

## 0. 置き場所と名前

| 項目 | 値 |
|---|---|
| リポジトリ内の置き場 | `vps-app/`（VPS 版一式）、`desktop/`（PC のアプリ） |
| VPS | `srv1508169`、置き場 `/opt/teamtask`、compose の name `teamtask`、コンテナ `teamtask-db/api/worker/web/backup/cloudflared` |
| docker ネットワーク | `teamtask-net`、サブネット `10.103.0.0/24`、web の固定 IP `10.103.0.10` |
| 公開 URL | `https://task.lineworks-local.net`（Tunnel `task-vps` → `http://web:80`） |
| 参照実装 | `D:\projects\kouban-buhin-shinsei\vps-app`（工番購入部品。これを写す）、`D:\projects\kyuka-todoke-app\repo\vps-app`、`D:\projects\sagyo-nippo-app\vps-app`（作業日報。sheet 読み・委任・row-sync の例） |
| 写した後 | 参照元の固有の文字列（parts・supplies・kyuka・nippo の URL・ID・名前）を grep で 0 件にする |

## 1. 全体の流れ

- PC のアプリ（P）は WebView2 で `https://task.lineworks-local.net/app` を表示する。PC のアプリは、窓・登録・Outlook の操作だけを持つ。
- 画面（W）はブラウザの中で動く静的な HTML/JS（`vps-app/web/static/app/`）。API（B）をクッキーのセッションで呼ぶ。
- メールは、画面 → API が `mail_jobs` に入れる → P が預かって Outlook で下書き／送信 → P が結果を API に返す。
- 日報の提出は、画面 → API が `daily_submissions` を作り、その場で作業日報アプリへ送る（失敗したら worker が再試行）。

## 2. 認証

### 2-1. PC のアプリ（端末の合い言葉）

- 管理者が管理画面で社員ごとに**登録コード**（英数 8 文字、大文字、紛らわしい文字 0/O/1/I を除く、7 日で失効、1 回だけ）を発行する。
- `POST /api/device/register` 本文 `{"code":"ABCD2345","machineName":"PC-01","outlookAccounts":["a@lineworks.co.jp"],"appVersion":"1.0.0"}` → 200 `{"deviceToken":"<43 文字以上の乱数>","user":{"name":"今泉","email":"...","dept":"機械設計"}}`。コードが違う・期限切れ・使用済みは 400 `{"error":"code_invalid"}`。登録した社員の `email` が `outlookAccounts` に無ければ 200 は返すが `"warning":"outlook_account_missing"` を付ける。
- DB には deviceToken の SHA-256 だけを持つ。P は DPAPI（CurrentUser）で保存する。
- 以降の P からの呼び出しは `Authorization: Bearer <deviceToken>`。無効・取り消し済みは 401 `{"error":"device_revoked"}`（P は登録画面に戻る）。

### 2-2. 画面のセッション

- P は起動時に `POST /api/device/session`（Bearer）→ 200 `{"url":"https://task.lineworks-local.net/auth/device?ticket=<1 回きり・60 秒>"}`。P は WebView2 をこの URL へ移す。
- `GET /auth/device?ticket=` はセッションのクッキー（`tt_session`、HttpOnly・Secure・SameSite=Lax、30 日、最後の利用から 14 日で失効）を付けて `/app` へ 302。
- 画面の書き込み系の API は、ヘッダー `X-TT-CSRF: <GET /api/me が返す csrf>` が要る（無い・違うは 403）。
- セッションが無いときの `/app` は「PC のアプリから開いてください」という短いページを返す（ブラウザからは使わない決定）。

### 2-3. 管理画面

- `/admin`。Google ログイン（OAuth、`ALLOWED_DOMAIN=lineworks-local.info`）で、`BOOTSTRAP_ADMINS`（既定 `imaizumi@lineworks-local.info`）だけが入れる。参照実装の `auth.py` を写す。
- 委任（delegate）: `/auth/google-delegate/start`・`/auth/google-delegate/callback`。スコープは `gmail.send` と `spreadsheets`。持ち主は `DELEGATE_EMAIL=imaizumi@lineworks-local.info`。リフレッシュトークンは `FERNET_KEY` で暗号化して DB に置く（参照実装のまま）。

## 3. DB（PostgreSQL 16、alembic）

```
users            id serial, worker_code text unique, name, dept, email, signature_name, signature_email,
                 report_required bool, is_recipient bool default true, active bool, display_order int,
                 legacy_staff_id text, created_at, updated_at
devices          id uuid, user_id, token_hash text unique, machine_name, outlook_email, outlook_ok bool,
                 app_version, last_seen_at, revoked_at, created_at
registration_codes  id, user_id, code_hash unique, expires_at, used_at, created_by, created_at
web_sessions     id (token hash), user_id, csrf, expires_at, last_seen_at
admin_sessions   参照実装のまま
work_items       id uuid, user_id, report_date date, section text ('today'|'prev'), position int,
                 kouban text null, customer text, product text, detail text,
                 hours numeric(4,1) null, hours_label text null, legacy_duration text null,
                 continued bool default false, gyomu_no text null,
                 submitted_at timestamptz null, submission_id uuid null,
                 row_version int default 1, legacy_id text null, legacy_seq text null,
                 created_at, updated_at, deleted_at null
daily_submissions id uuid, user_id, work_date date, external_ref text unique, idempotency_key uuid,
                 status ('pending'|'sent'|'failed'), payload jsonb, response jsonb, attempts int,
                 last_error text, created_at, sent_at
mail_jobs        id uuid, user_id, report_date date, mode ('draft'|'send'), to_addresses text[],
                 subject text, body text, status ('pending'|'claimed'|'drafted'|'sent'|'failed'|'uncertain'),
                 claimed_device_id uuid null, lease_until timestamptz null, attempts int,
                 error text, previous_id uuid null, idempotency_key uuid unique,
                 created_at, claimed_at, processed_at, legacy_id text null
mail_events      id, mail_job_id, at, level, event, message
m_koban          code pk, customer, delivery, product, synced_at
m_gyomu          id pk(業務ＩＤ), no text, name, dept, description
m_calendar       date pk, kind ('休日'|'出勤土曜'|'祝日'), note
m_workers        code pk, name, dept, active
app_settings     key pk, value jsonb
job_runs         id, job, started_at, finished_at, ok bool, detail
audit_log        id, at, actor, action, target, detail jsonb
```

- 削除は `deleted_at` を付ける（論理削除）。一覧は `deleted_at is null`。
- `hours_label` は選んだ札（`0.5時間`・`1時間`・`2時間`・`3時間`・`半日（午前）`・`半日（午後）`）。数値で入れたときは null。`半日` は `hours=4`。
- `legacy_duration` は GAS の `duration` の元の文字列（移行した行だけ）。

## 4. 画面用 API（クッキー＋CSRF。JSON。日付は `YYYY-MM-DD`、時刻は ISO（+09:00））

| メソッドとパス | 本文・引数 | 答え |
|---|---|---|
| `GET /api/me` | — | `{user:{name,email,dept,workerCode,reportRequired}, csrf, today, prevWorkingDay, prevKind:("出勤土曜"|"休日"|null), server:{ok:true}, device:{outlookOk, outlookEmail, lastSeenAt}, appVersion}` |
| `GET /api/masters` | — | `{koban:[{code,customer,product}], gyomu:[{no,name,description}]（本人の部署だけ。reportRequired=false なら []）, recipients:[{name,email}]（本人以外で is_recipient かつ active）}` |
| `GET /api/day?date=` | 既定は今日 | `{date, prevDate, today:[item], prev:[item], prevHours, submission:{status, submittedAt}|null, mail:[mailJob]}`。`today` は `report_date=date, section=today`、`prev` は `report_date=prevDate, section=prev` |
| `POST /api/items` | `{date, section, kouban, detail, hours, hoursLabel, continued, gyomuNo}`、ヘッダー `Idempotency-Key` | 201 `item` |
| `PATCH /api/items/{id}` | 変える項目＋`rowVersion` | 200 `item`。版が違えば 409 `{error:"conflict", item}`。提出済みは 423 `{error:"submitted"}` |
| `DELETE /api/items/{id}?rowVersion=` | — | 204。提出済みは 423 |
| `POST /api/items/{id}/copy` | `{to:"today"|"prev"}` | 201 `item`（today へは今日の日付、prev へは前の稼働日。prev へのコピーは `continued=true`。同じ工番・同じ内容が既にあれば 200 `{duplicate:true}`） |
| `POST /api/ai/parse` | `{text, section}` | `{entries:[{kouban, customer, product, detail, hours, hoursLabel, continued}], unrecognized:[]}`。鍵が無いと 503 `{error:"ai_disabled"}`、上限で 429 |
| `GET /api/mail/preview?date=` | — | `{subject, body, to:[{name,email}], from:{email}}` |
| `POST /api/mail` | `{date, mode:"draft"|"send", to:[email]}`、`Idempotency-Key` | 201 `mailJob` |
| `POST /api/mail/{id}/retry` | `Idempotency-Key` | 201 `mailJob`（本文はその時点で作り直す） |
| `POST /api/report/submit` | `{date:prevDate, rows:[{itemId, kouban, gyomuNo, hours, remark}]}`、`Idempotency-Key` | 200 `{status:"sent"|"pending"|"failed", submittedAt, error}`。日報なしの人は 403 |
| `GET /api/history?before=&limit=14` | — | `{days:[{date, kind, todayCount, prevCount, submitted:(true|false|null), mailStatus}] , nextBefore}`（稼働日だけ。日付の新しい順） |

- `item` = `{id, date, section, position, kouban, customer, product, detail, hours, hoursLabel, legacyDuration, continued, gyomuNo, gyomuName, submittedAt, rowVersion}`
- `mailJob` = `{id, date, mode, status, to:[email], subject, body, error, createdAt, processedAt, previousId}`
- 入力の決まり: `detail` 1〜500 文字。`hours` は 0.5 刻み、0.5〜24、空可。`kouban` は工番マスタにあるか空（空は「（一般作業）」）。工番は全角→半角・大文字・ダッシュ類→`-` にそろえる（今の `normalizeKoban`）。
- 誤りの答えは 400 `{errors:[{field, message}]}`（message は日本語）。

## 5. PC のアプリ用 API（Bearer の deviceToken）

| メソッドとパス | 本文 | 答え |
|---|---|---|
| `POST /api/device/register` | 2-1 | 2-1 |
| `POST /api/device/session` | — | `{url}` |
| `POST /api/agent/heartbeat` | `{appVersion, outlookOk, outlookAccounts:[email], machineName}` | `{ok:true, pollSeconds:10, latestVersion, updateUrl, updateSha256}` |
| `POST /api/agent/claim` | `{}` | 200 `{job:{id, mode, to:[email], subject, body, fromEmail, leaseSeconds:300}}` か 204。本人の `pending` を古い順に 1 件、`SELECT … FOR UPDATE SKIP LOCKED` で `claimed` にする |
| `POST /api/agent/jobs/{id}/result` | `{status:"drafted"|"sent"|"failed"|"uncertain", error, clientMailId}` | 200。`claimed` かつ同じ端末のときだけ受ける。同じ結果の再送は 200（冪等）。違う端末・終わった件は 409 |

- 預かり期限（lease）切れの扱い: `mode=draft` は `pending` に戻す。`mode=send` は戻さず `uncertain` にする（二重送信を防ぐ）。worker が 1 分ごとに見る。
- `pollSeconds` の間隔で P が `claim` する。画面でメールを頼んだ直後は、画面が `window.chrome.webview.postMessage({type:"mail-queued"})` を送り、P はすぐ `claim` する。
- 端末の生存: `heartbeat` を 60 秒ごと。画面の状態の行は `/api/me` の `device` を見る（最後の連絡が 3 分以内なら「接続中」）。

## 6. 画面と PC のアプリのあいだのメッセージ（WebView2）

- 画面 → P: `{type:"mail-queued"}`、`{type:"open-outlook"}`（Outlook を前に出す）、`{type:"set-title", title}`。
- P → 画面: `window.dispatchEvent(new CustomEvent("tt-host", {detail:{type:"outlook-status", ok, email}}))`、`{type:"mail-result", id, status}`。
- 画面は `window.chrome?.webview` が無いとき（ブラウザ）でも壊れずに動くこと。

## 7. メールの件名と本文（今の GAS と同じ）

- 件名: `【技術部】{name} 業務報告 {YYYY/MM/DD}`（日付は本日）。
- 本文: `src/MailQueueService.gs` の `buildMailBody`（155〜258 行）と `formatPrevHoursLabel_`・`formatJaDateLabel_` を Python に写す。違いは 2 つだけ。
  1. 本日の行の「（予定工数: …）」は `hours_label` があればそれ、無ければ `{hours}時間`、どちらも無ければ付けない。
  2. 前日の行の `(N時間)` は `hours` があるときだけ。
- 署名は `users.signature_name`（無ければ name）と `signature_email`（無ければ email）、会社名 `株式会社ラインワークス`。
- 宛先は依頼の時点の `to`（画面で外した人を除く）。CC は無し。
- テスト: GAS の `buildMailBody` と同じ入力で、一字一句同じ出力になることを確かめるテストを書く（本日の項目は時間の書き方だけ違う）。

## 8. 日報の提出（作業日報アプリへ）

- 受け口: `POST {NIPPO_API_BASE}/api/integrations/submissions`（`NIPPO_API_BASE=https://daily-report.lineworks-local.net`）、`Authorization: Bearer {NIPPO_API_TOKEN}`、`X-Idempotency-Key`。仕様は `D:\projects\sagyo-nippo-app\docs\integration-api-teamtask.md`。
- 本文 `{externalRef:"teamtask:<submission_id>:<date>", workDate, workerCode, entries:[{kouban, gyomuNo, hours, remark}]}`。
- 1 回の提出 = 1 日（前日の報告の日付）= 1 回の呼び出し。API がその場で 1 回送り（10 秒で切る）、だめなら `pending` のまま worker が 1・5・15・60 分で再試行。400 は `failed`（画面に理由を出し、行の鍵は外したまま）。
- 成功したら対象の `work_items.submitted_at` と `submission_id` を付ける。
- 安全装置: `APP_ENV!=production` のときは送らず、`{"dryRun":true}` を記録して成功扱い（ステージングでは本番の作業日報に入らない）。
- `NIPPO_SUBMIT_ENABLED=false` のときも送らない（受け口ができるまで）。

## 9. worker の仕事

| 仕事 | いつ | 中身 |
|---|---|---|
| master_sync | 毎日 6:10 と管理画面のボタン | 外部ブック `MASTER_SOURCE_SPREADSHEET_ID` の 工番マスタ・業務NO.マスタ・社内カレンダーマスタ・作業員マスタを Sheets API（委任）で読む。名前で探し、見出しで列を対応。読むだけ |
| lease_sweep | 1 分ごと | 5 章の預かり期限切れ |
| nippo_retry | 1 分ごと | `daily_submissions` の pending を再試行 |
| device_watch | 10 分ごと | 平日 8〜19 時に、登録済みの端末が 1 日以上連絡なし、または `failed`/`uncertain` のメールがあれば、管理者に Gmail（委任）で 1 日 1 回まで知らせる |
| writeback | 毎時（`WRITEBACK_UNTIL` まで） | 戻せる期間だけ、新しい `work_items` を GAS のシート `PROD_SPREADSHEET_ID` の `DailyReports` に今の列の形で書く（upsert、キーは id）。`APP_ENV=production` のときだけ |
| backup | 毎晩 2:30 | backup コンテナの pg_dump（参照実装のまま） |

## 10. 管理画面（`/admin`、今泉オーナーだけ）

- 社員: 一覧（作業員マスタと突き合わせた名前・部署・メール・署名・日報あり・宛先に入れる・有効）、編集、登録コードの発行（その場で 1 回だけ表示）。
- 端末: 一覧（社員・PC 名・Outlook・版・最後の連絡）、取り消し。
- メール: 送信待ち・預かり中・失敗・確認待ち（uncertain）の一覧。uncertain を「送れていた」「送れていない（もう一度）」に決めるボタン。
- 日報の提出: pending・failed の一覧と再送。
- 動き: master_sync・writeback・backup の最後の実行と成否、委任の状態、`APP_ENV`。
- 見た目は案B に寄せた簡素なもの（参照実装の admin テンプレートを写してよい）。

## 11. 設定（`.env`。見本は `.env.example`、値は git に入れない）

`APP_ENV`（staging|production）、`PUBLIC_ORIGIN`、`POSTGRES_*`、`SESSION_SECRET`、`FERNET_KEY`、`GOOGLE_OAUTH_CLIENT_ID/SECRET`、`ALLOWED_DOMAIN`、`BOOTSTRAP_ADMINS`、`DELEGATE_EMAIL`、`MASTER_SOURCE_SPREADSHEET_ID`（`1iu5HoaknlW1W1HheeYv0jqcRq-aY0SyEE2seQd2pHkQ`）、`PROD_SPREADSHEET_ID`（`1LHO8WMPUx1jKK7siZpxEiJjEhISMkyTpNFOZj5Wy120`）、`STAGING_SPREADSHEET_ID`、`WRITEBACK_UNTIL`、`NIPPO_API_BASE`、`NIPPO_API_TOKEN`、`NIPPO_SUBMIT_ENABLED`、`ANTHROPIC_API_KEY`、`AI_MODEL`（既定 `claude-haiku-5-5`）、`AI_RATE_PER_MIN`（5）、`ADMIN_NOTIFY_TO`、`DESKTOP_LATEST_VERSION`、`TEAMTASK_WEB_IP`。

安全装置（`safety.py`、参照実装の型）: 起動時と書き込みの直前に、`APP_ENV=staging` で `PROD_SPREADSHEET_ID` へ書こうとしたら止める。`writeback` と作業日報への送信は production だけ。

## 12. AI 補助（Claude）

- Anthropic API（`/v1/messages`）を VPS から呼ぶ。モデルは `AI_MODEL`。作るときに `claude-api` スキルを読み、構造化出力（JSON）の正しい書き方に従う。
- 入力: 自由文、本日の日付、本人の部署、工番マスタ（工番・受注先・品名の上位 300 件程度。全件は送らない）。
- 出力: 4 章 `/api/ai/parse` の `entries`。工番はマスタにあるものだけ採用し、無ければ空にして `unrecognized` に入れる。時間は 0.5 刻みに丸める。
- 1 人 1 分 5 回まで（DB で数える）。

## 13. 移行の道具（`vps-app/tools/migrate_from_sheets.py`）

- 移す元は `PROD_SPREADSHEET_ID` だけ（それ以外の ID は拒む）。委任のトークンで Sheets API を読む（`UNFORMATTED_VALUE`、見出しで列を対応）。
- Staff → users（`staffCode` を 4 桁の文字列にそろえ、作業員マスタと突き合わせ。`role=external` は `is_recipient=true` の宛先専用の人として、`report_required=false`、端末なし）。
- DailyReports → work_items（`section` の `yesterday` は `prev`。`duration` が「N時間」なら `hours=N`、「半日…」なら `hours=4`・`hours_label` に元の文字列、日数などは `legacy_duration` に残す。`continued` の文字列を真偽値に。`dailyReportSubmittedAt` → `submitted_at`。行の並びは元の行番号を `position` に）。
- MailQueue＋MailQueue_Archive → mail_jobs（`bodyVars.fullBody` を body、件名は `【技術部】{targetStaffName} 業務報告 {reportDate}` を組み立て）。MailLog → mail_events。
- Schedules・WorkTypes・Settings は移さない。
- `--dry-run` で件数と型の問題を出す。本番は `--commit`。終わりに照合（社員×日の件数、提出済みの件数、メールの状態ごとの件数）を出す。

## 14. テストと受け入れ

- B: pytest（API の全パス、認証の拒否、CSRF、版の衝突、提出済みの鍵、claim の取り合い、lease 切れ、メール本文の一字一句、移行の型変換、安全装置）。
- W: 見本の動きを本物の API につないだうえで、ヘッドレス Chrome で全ボタン（664×880・600×640・幅 390）。
- P: 単体テスト（ジャーナル、更新の検証）と、この PC の Outlook での下書き 1 通（宛先は今泉オーナーだけ）。
- 受け入れの道具 `vps-app/tools/qa/acceptance.py`（参照実装の型）で、デプロイの後に外から一通り流す。
