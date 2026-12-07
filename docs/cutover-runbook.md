# 本番切り替え手順書（Team Task Management GAS 版 → task.lineworks-local.net）

作成 2026-12-07。型は共通スキル `gas-to-vps-migration` の `references/06-cutover-and-rollback.md` と、工番購入部品の手順書（`D:\projects\kouban-buhin-shinsei\docs\cutover-runbook.md`）です。値はこのアプリのものに置き換えてあります。
**この順番で行います。各手順の「確かめ」が通らなければ先へ進みません。** 日時など、まだ決まっていない値は 〇〇 にしています。

## 値

| 項目 | 値 |
|---|---|
| VPS | `srv1508169`（`ssh lineworks-vps-user`）、置き場 `/opt/teamtask`（`vps-app/` の中身を直置き。git のフォルダではない） |
| コンテナ | `teamtask-db`・`-api`・`-worker`・`-web`・`-cloudflared`・`-backup`（compose のサービス名は `db`・`api`・`worker`・`web`・`cloudflared`・`backup`）。DB の利用者名と DB 名は `.env` の `POSTGRES_USER`・`POSTGRES_DB`（見本は `teamtask`。違えば下のコマンドを読み替える） |
| 新しい URL | `https://task.lineworks-local.net`（配布ページ `/install/`、管理画面 `/admin`） |
| GAS | scriptId `1v1P1s5T1L9E7snpsRQT4Wpm2qJTzvt0-kkmgEZ1ec-81lUW0qdBVMlDX`。持ち主は今泉オーナーの社内アカウント |
| GAS のデプロイ | 本番 `AKfycbwgIMKh…`（2026-12-07 時点で @53。これが**戻す版**）、ほかに @HEAD の `AKfycbyXg5ET…`（HEAD のコードで動く） |
| 本番シート | `1LHO8WMPUx1jKK7siZpxEiJjEhISMkyTpNFOZj5Wy120`（タブ: Schedules・DailyReports・MailQueue・MailQueue_Archive・MailLog・Staff・WorkTypes・Settings） |
| 作業日報アプリ | `https://daily-report.lineworks-local.net`（担当 木下さん）。GAS は今、マスタブックの「作業日報」タブに直接書き足し、作業日報アプリの `sheet_intake` が取り込んでいる（期限 2027-03-31 23:59） |
| 社内ポータル | APP_MASTER の 〇〇 行（key 〇〇）の url 列 |
| 移転モードの値 | GAS のスクリプトプロパティ `MIGRATED_TO` = `https://task.lineworks-local.net`。案内のボタンは `https://task.lineworks-local.net/install/` |

VPS のコマンドは、先頭で必ず `test "$(hostname)" = srv1508169 || exit 9;` を通します。docker は `sg docker -c "…"`、作業の場所は `cd /opt/teamtask` です。下のコマンドの一部は、この 3 つを省いて書いています。

## GAS の入口の一覧（閉じた一覧）

`src/*.gs` で、名前が `_` で終わらない関数は、どれも画面（`google.script.run`）から呼べます。シンプルトリガー（`onOpen`・`onEdit`・`onFormSubmit`）とメニューは、このアプリにはありません（2026-12-07 に grep で確かめ済み）。リポジトリに `.github/workflows/` は無く、`src/` を push しても自動の `clasp push` は動きません。

移転モードでの扱いは次の 4 通りです。

- **案内**: 画面の代わりに「タスク管理は新しいアプリに移りました」の案内を返す。
- **止める**: 何も書かず、`タスク管理は新しいアプリに移りました。新しいアプリ（https://task.lineworks-local.net/install/）をお使いください。` のエラーを投げる（古い画面にはトーストで出る）。
- **何もしない**: ログに `migrated … skipped` を残して戻る。送信も書き込みもしない。
- **今までどおり**: 読むだけなので変えない。

| ファイル | 関数 | 呼ばれ方 | 移転モード |
|---|---|---|---|
| Code.gs | `doGet` | Web アプリ（`/exec`） | 案内 |
| Code.gs | `doPost` → `pickMailItem` | EXE | 何も預けない（`null`。EXE は「待ちなし」として扱う） |
| Code.gs | `doPost` → `completeMailItem` | EXE | **記録する**（移転の前に預けた件の結果を残し、流しきりで 0 件にするため。`doPost` の中だけで許す） |
| Code.gs | `doPost` → `heartbeat` | EXE | 書かずに `{ok:true, migrated:true}` を返す |
| Code.gs | `include` | 画面の部品 | 今までどおり（`doGet` が案内を返すので使われない） |
| DataService.gs | `createSchedule`・`updateSchedule`・`deleteSchedule`・`upsertDailyReport`・`deleteDailyReportBySeq`・`deleteDailyReportsByScheduleId` | 画面 | 止める |
| DataService.gs | `appendRow`・`updateRow`・`deleteRow`・`setSetting` | 画面から呼べる汎用の関数 | 止める |
| DataService.gs | `listAll`・`getById`・`listWhere`・`getSchedules`・`getDailyReports`・`getDailyReportsByDate`・`getActiveStaff`・`getUiStaff`・`getWorkTypes`・`getSetting` | 画面 | 今までどおり |
| DailyReportService.gs | `submitDailyReports` | 画面（日報の提出） | 止める（「作業日報」タブへの書き足しもしない） |
| DailyReportService.gs | `resetAllDailyReportSubmissionFlags` | エディタ | 止める |
| AIService.gs | `aiParseNaturalLanguage`・`aiSuggestForReport` | 画面 | 止める（Gemini を呼ばない） |
| MailQueueService.gs | `enqueueMailRequest`・`retryMailItem` | 画面 | 止める |
| MailQueueService.gs | `completeMailItem` | 画面から呼べる | 止める（EXE の `doPost` 経由だけ記録する） |
| MailQueueService.gs | `recoverStalePicked`・`checkExeAlive`・`archiveOldMailQueue` | 時間主導トリガー | 何もしない |
| MailQueueService.gs | `notifyAdminOnFailure` | 上から呼ばれる | 何もしない（管理者へメールを送らない） |
| MailQueueService.gs | `buildMailBody`・`previewMailBody`・`getLatestMailRequestFor`・`getLatestMailRequestsForDate`・`getMailQueueStats` | 画面 | 今までどおり |
| MasterService.gs | `getKobanMaster`・`getWorkTaskMaster`・`getCompanyCalendar`・`isWorkingDay`・`getPreviousWorkingDay`・`getMasterPayload`・`refreshMasterCache` | 画面・エディタ | 今までどおり（外部ブックを読むだけ。`refreshMasterCache` はキャッシュを消すだけ） |
| SetupService.gs | `setupAll`・`setupScriptProperties`・`setupInitialSheets`・`setupInitialMasters`・`resetAllSheets`・`migrateSchema`・`createMailQueueArchiveIfMissing`・`seedAdminSettingsIfMissing`・`dedupeDailyReports`・`fixDateColumnsToText` | エディタ | 止める |
| SetupService.gs | `verifySchemaIntegrity` | エディタ | 今までどおり（読むだけ） |
| Cutover.gs | `enterMigrationMode(url)`・`enterMigrationModeForTeamTask`・`exitMigrationMode`・`showMigrationStatus`・`listTriggersForMigration`・`removeTriggersForMigration`・`restoreTriggersAfterRollback`・`reportMailQueueForMigration` | エディタ（持ち主だけ） | 移転モードに関係なく動く。操作している人とスクリプトの持ち主が同じときだけ通す（画面からは呼べない） |

漏れ止めとして、シートへ書く土台（`appendRow_`・`updateRow_`・`deleteRow`）も、移転モードなら同じエラーにします。上の一覧から漏れた関数があっても、シートには書けません。外のブック（「作業日報」タブ）へ書くのは `submitDailyReports` だけで、先頭で止めます。

プロパティ `MIGRATED_TO` が無い間は、すべて今までと同じ動きです（`doGet` と書き込みのたびに、プロパティを 1 回読むだけ増えます）。

## A. 前もって済ませること（切り替えの前日まで）

| # | 手順 | 確かめ | 戻す範囲 |
|---|---|---|---|
| A-1 | ステージングの受け入れテスト（`tools/qa/acceptance.py`）が全部 OK。pytest が全件通る。本番からの移行のリハーサル（`--dry-run`）が 2 回以上通っている。 | `problems` 0 件 | — |
| A-2 | 社員の PC にアプリを入れ、登録を済ませてもらう。**切り替えの連絡までは、新しいアプリで作業を入れないよう伝える**（ステージングで入れた分は B-8 で消えるため）。 | 管理画面の「端末」に全員の PC が出る | — |
| A-3 | `src/` の移転モード入りのコードを `clasp push`（`.clasp.json` の rootDir は `./src`）。push の瞬間から時間主導トリガーは HEAD のコードで動く（罠 61）。プロパティが無いので動きは変わらない。 | 本番の `/exec` が今までどおり開く。GAS の「実行数」で、push の後のトリガーが成功している | 前のコミットの `src/` を push し直す |
| A-4 | Apps Script API で版を作る: `POST https://script.googleapis.com/v1/projects/<scriptId>/versions`、本文 `{"description":"cutover mode"}`（説明は英数字。罠 27）。認証は clasp の認証ファイルのトークン（切れていたらオーナーに `! npx clasp login` を頼む。罠 28）。 | 返事の `versionNumber`（以下 N）を控える | — |
| A-5 | 版 N のマニフェストに Web アプリの設定があることを確かめる: 別のフォルダで `clasp pull --versionNumber N` し、`appsscript.json` の `webapp` が `executeAs: USER_DEPLOYING`・`access: ANYONE_ANONYMOUS` であること（罠 45）。 | 手元の `src/appsscript.json` と同じ | — |
| A-6 | `GET …/projects/<scriptId>/deployments` で `AKfycbwgIMKh` で始まる deploymentId を探し、今の版（@53）を控える。`PUT …/deployments/<deploymentId>`、本文 `{"deploymentConfig":{"scriptId":"<scriptId>","versionNumber":N,"manifestFileName":"appsscript","description":"cutover mode"}}`。**`clasp update-deployment` は使わない**（版が変わらないことがある。罠 60）。 | 返事と `GET deployments` の両方で、本番の `versionNumber` が N。本番の `/exec` が今までどおり開き、EXE の `doPost` も通る（MailQueue の新しい依頼が処理される） | 同じ `PUT` で `versionNumber` を 53 に戻す |
| A-7 | GAS エディタ（`https://script.google.com/u/1/home/projects/<scriptId>/edit`。右上が持ち主のアカウントであること）で `showMigrationStatus` を 1 回実行（何も変えない。初回の許可もここで済ませる）。続けて `listTriggersForMigration`。**トリガー画面で各トリガーの間隔を控える**（API では間隔を読めないため。戻すときに比べる）。エディタの関数の選択欄が開いたことを画面で確かめてから実行する（罠 63・82）。 | ログに「移転モード: （なし）」とトリガーの一覧。`recoverStalePicked`・`checkExeAlive`・`archiveOldMailQueue` が「消す」、それ以外は「残す」 | — |
| A-8 | 戻せる期間の最後の日（`WRITEBACK_UNTIL`）を決める。切り替えの日の翌日から数えて 5 稼働日目（下の SQL）。 | 日付を控える: 〇〇 | — |
| A-9 | オーナーに当日の流れと、送り直しのメールの扱い（B-4・B-10）を確かめ、了承をもらう。木下さんに、当日の試しの提出（B-15）と消すお願いを前もって伝える。 | — | — |

A-8 の SQL（VPS の DB。社内カレンダーマスタに沿って数える。`出勤土曜` は稼働日、`休日`・`祝日` は休み、カレンダーに無い土日は休み。`app/rules.py` と同じ決まり）:

```sh
sg docker -c "docker compose exec -T db psql -U teamtask -d teamtask" <<'EOF'
SELECT d::date AS business_day
FROM generate_series((now() AT TIME ZONE 'Asia/Tokyo')::date + 1, (now() AT TIME ZONE 'Asia/Tokyo')::date + 40, interval '1 day') d
LEFT JOIN m_calendar c ON c.date = d::date
WHERE CASE WHEN c.kind IS NOT NULL THEN c.kind = '出勤土曜' ELSE extract(isodow FROM d) < 6 END
ORDER BY 1 LIMIT 5;
EOF
```

切り替えの日に流し、5 行目の日付を `WRITEBACK_UNTIL` にします（その日の終わりまで書き戻す）。年末年始が挟まるときは、カレンダーマスタに休みが入っていることを先に確かめます。

## B. 切り替え（当日。業務の後）

| # | 手順 | 確かめ | 戻す範囲 |
|---|---|---|---|
| B-0 | `ssh lineworks-vps-user hostname` | `srv1508169` | — |
| B-1 | **お知らせ**: 社員に切り替えの時刻を知らせる（文面は下の「社員への案内」）。 | — | — |
| B-2 | **VPS の api と worker を止める**: `sg docker -c "docker compose stop worker api"`。移転の案内から社員が新しいアプリ（まだステージング）に入り、消える前のデータに書き込むのを防ぐため（罠 75）。web は動かしたまま（`/install/` は web が返す）。 | `docker compose ps` で api・worker が exited、web・db が up | `docker compose start api worker` |
| B-3 | GAS エディタで `enterMigrationModeForTeamTask` を実行（持ち主のアカウントで）。この時刻を控える。**GAS から「作業日報」タブへの直接の書き足しが止まった時刻**として B-18 で木下さんに伝える: 〇〇:〇〇 | 本番の `/exec` を開き直すと「タスク管理は新しいアプリに移りました」とボタンが出る。ボタンの先が `https://task.lineworks-local.net/install/`。`showMigrationStatus` で `移転モード: https://task.lineworks-local.net` | `exitMigrationMode` |
| B-4 | **流しきり**: 1〜2 分待ってから `reportMailQueueForMigration` を実行。picked が残っていれば、さらに数分待ってもう一度（EXE が結果を返せば記録される）。pending は EXE に渡さないので減らない。 | picked 0 件（10 分待っても残るものは id を控える）。pending の件数と id を控える | — |
| B-5 | `listTriggersForMigration`（dry-run）で消す 3 つを確かめてから、`removeTriggersForMigration` を実行。 | ログの「消したトリガー」が期待どおり。残っているのは一覧に無いものだけ（あれば中身を見てオーナーと決める）。GAS のトリガー画面でも確かめる | `restoreTriggersAfterRollback` |
| B-6 | もう一度 `reportMailQueueForMigration`。 | B-4 と同じか少ない数（増えていない） | — |
| B-7 | **本番シートの控え**: ブラウザで本番シートを開き「ファイル → コピーを作成」。名前「【切替前の控え】Team Task Management 〇〇（日付と時刻）」、共有しない。GAS が最後に書いた後（B-6 の後）に取る（罠 24c）。 | 控えの ID を控える。控えの DailyReports・MailQueue・MailQueue_Archive・MailLog・Staff の行数が本番と同じ | — |
| B-8 | **DB の控えと、表を空にする**（下の「B-8 の SQL」）。先に `pg_dump` を `cutover/` に置き、端末と登録コードを横の表に移してから空にする。 | ダンプが 1KB を超える。空にした表が 0 件、`cutover_keep_devices` の件数＝空にする前の `devices` の件数、委任 1 件 | ダンプから `pg_restore`（`vps-app/docs/RUNBOOK.md` の「DB を戻す」） |
| B-9 | （任意）マスタを読み直す: `sg docker -c "docker compose run --rm --no-deps -T api python -m app.worker run master_sync"`。マスタの表は空にしていないので、ステージングで読んだ分が残っている。 | `job_runs` の最新の `master_sync` が ok | — |
| B-10 | **移行をやり直す**: `--dry-run --report-out /tmp/report.json` で数字を見てから `--commit`（コマンドは下）。 | 終了コード 0、`problems` 0 件。照合（社員×日の件数、提出済みの件数、メールの状態ごとの件数）が dry-run と同じ。`work_items` から `work_items_prev_copies` を引いた数が、B-7 の控えの DailyReports の行数（見出しを除く）と同じ。`mail_jobs_by_status` の `failed`・`uncertain` に B-4 の pending・picked が入っている | B-8 からやり直す |
| B-11 | **端末と登録コードを戻す**（下の「B-11 の SQL」）。新しい `users` に、`legacy_staff_id`（無ければ作業員コード）で付け直す。 | 「付け直せなかった端末」が 0 件（出たら名前と PC 名を控え、その人には登録し直してもらう）。`devices` の件数＝`cutover_keep_devices` の件数 | B-8 からやり直す |
| B-12 | **ステージングの試しの直しが消えたことを確かめる**。ステージングだけの宛先 `テスト宛先（試験版のみ）` と、管理画面で `is_recipient=false`（宛先に入れない）にした直しは、B-8 で消え、B-10 で Staff から入れ直した（Staff から来た人は全員 `is_recipient=true`）。 | `SELECT name, is_recipient, active FROM users WHERE name LIKE '%試験版%' OR (NOT is_recipient AND active);` が 0 行（移行の仮の社員は `active=false`・宛先外なので出ない）。B-8 で控えた `is_recipient=false` の一覧のうち、本番でも外したい人がいれば、オーナーに確かめてから管理画面で外す | — |
| B-13 | **本番の設定にする**: `cp -p .env .env.before-cutover` の後、`.env` を書き換える: `APP_ENV=production`、`NIPPO_SUBMIT_ENABLED=true`、`WRITEBACK_UNTIL=<A-8 の日付>`。`APP_IMAGE_TAG` が最新の版のタグであること（罠 24e）。`NIPPO_API_TOKEN` が入っていること（値は見ない）。 | `grep -E '^(APP_ENV\|APP_IMAGE_TAG\|NIPPO_SUBMIT_ENABLED\|WRITEBACK_UNTIL)=' .env`、`grep -c '^NIPPO_API_TOKEN=.' .env` が 1、権限 600 | `.env.before-cutover` を戻す |
| B-14 | **api だけ起動**して安全装置を確かめる: `sg docker -c "docker compose up -d api"`、下の「B-14 の確かめ」。 | healthz が `{"ok":true,"env":"production"}`。書き戻し先が本番シート、作業日報へ送れる、マスタ元・ステージングのシートは `OK: refused`。`daily_submissions` 0 件、`mail_jobs` の pending・claimed 0 件 | api を止めて B-13 を戻し、C へ |
| B-15 | **作業日報アプリへの試しの提出を 1 件**（作業員 1038、今日の日付、下の「B-15 の試し」）。 | `sent`、返事に `submissionId`。作業日報アプリで 1038 の今日の行が 1 件見える。**木下さんに、明日 7:01 より前にこの 1 件を消してもらう**（消したら知らせてもらう） | 消してもらう（VPS 側には送った記録だけが残る） |
| B-16 | **worker を起動**: `sg docker -c "docker compose up -d"`（全部）。起動した枠では書き戻さない（罠 24）。書き戻しを手で 1 回: `sg docker -c "docker compose exec -T worker python -m app.worker run writeback"`。 | `{"written": 0, "cleared": 0}`（移した行は書かない。新しい行はまだ無い）。`docker compose logs worker` の起動の行に 6 つの仕事（master_sync・lease_sweep・nippo_retry・device_watch・writeback・purge）が出る | worker を止めて C へ |
| B-17 | **社内ポータルの差し替え**: APP_MASTER の 〇〇 行の url 列を `https://task.lineworks-local.net/install/` に書き換える（前にオーナーに声をかける。key で行を探し、url 列が今の GAS の `/exec` のときだけ書く）。 | ポータルを開き直してボタンの先が配布ページ | 元の `/exec` に戻す |
| B-18 | **木下さんに知らせる**: 「Team Task から『作業日報』タブへの直接の書き足しは 〇〇（B-3 の時刻）で止まりました。これからの提出は受け口（`/api/integrations/submissions`）から届きます。`sheet_intake_until` は、戻せる期間（`WRITEBACK_UNTIL` 〇〇）が過ぎてから縮めてください（戻したときに GAS がまたタブへ書くため）」。 | 返事をもらう | — |
| B-19 | **社員への案内**（下の「社員への案内」）。登録が済んでいない人の登録コードは、管理画面（`/admin` → 社員 → 登録コードを発行）で出し、1 人ずつ渡す（コードはその場で 1 回だけ表示。発行から 72 時間で失効。`.env` の `REGISTRATION_CODE_TTL_HOURS`）。登録済みの人はコードが要らない（B-11 で端末を残したため）。 | 管理画面の「端末」で、翌朝までに全員の最後の連絡が新しい時刻になる | — |
| B-20 | 最終確認: 全コンテナ up、外から `curl -s https://task.lineworks-local.net/healthz` が 200、`/install/` が 200、`docker compose logs --since 30m api worker` にエラーなし。GAS の「実行数」で、B-5 の後にトリガーの関数が動いていない。翌朝、最初のメール（Outlook）と最初の提出を確かめる。 | — | — |
| B-21 | 引継ぎメモとメモリを更新し、オーナーへ報告（控えの場所: シートのコピーの ID、`cutover/` のダンプ、`.env.before-cutover`。戻せる期限 〇〇）。 | — | — |

### B-8 の SQL

先にダンプを取ります。

```sh
mkdir -p cutover
sg docker -c "docker compose exec -T db pg_dump -U teamtask -Fc teamtask" > cutover/teamtask_before_cutover_$(date +%Y%m%d_%H%M).dump
ls -l cutover/
```

次に、消える前の宛先の設定を控え、端末と登録コードを横の表に移してから空にします（空にするところは 1 つのトランザクション）。

```sh
sg docker -c "docker compose exec -T db psql -U teamtask -d teamtask -v ON_ERROR_STOP=1" <<'EOF'
-- 控え: 宛先から外していた人（本番でも外すかは B-12 でオーナーに確かめる）
SELECT id, name, legacy_staff_id, active FROM users WHERE NOT is_recipient ORDER BY id;
-- 控え: 外部キーの一覧（users・devices を指す表が、下の TRUNCATE に全部入っていること）
SELECT conrelid::regclass AS from_table, confrelid::regclass AS to_table FROM pg_constraint WHERE contype = 'f' ORDER BY 1;
BEGIN;
CREATE TABLE cutover_keep_devices AS
  SELECT d.*, u.legacy_staff_id AS keep_staff_id, u.worker_code AS keep_worker_code, u.name AS keep_name
  FROM devices d JOIN users u ON u.id = d.user_id;
CREATE TABLE cutover_keep_registration_codes AS
  SELECT r.*, u.legacy_staff_id AS keep_staff_id, u.worker_code AS keep_worker_code, u.name AS keep_name
  FROM registration_codes r JOIN users u ON u.id = r.user_id;
TRUNCATE users, work_items, daily_submissions, mail_jobs, mail_events,
         devices, registration_codes, device_tickets, web_sessions, admin_sessions, idempotency_keys;
COMMIT;
SELECT (SELECT count(*) FROM cutover_keep_devices) AS kept_devices,
       (SELECT count(*) FROM cutover_keep_registration_codes) AS kept_codes,
       (SELECT count(*) FROM users) AS users, (SELECT count(*) FROM work_items) AS work_items,
       (SELECT count(*) FROM daily_submissions) AS submissions, (SELECT count(*) FROM mail_jobs) AS mail_jobs,
       (SELECT count(*) FROM google_credentials) AS delegate;
EOF
```

空にする表と残す表は、次の理由で決めました。

| 表 | 扱い | 理由 |
|---|---|---|
| `users`・`work_items`・`mail_jobs`・`mail_events` | 空にする | 移行の道具は、どれかに行があると止まる。ステージングの試しの行（試しの宛先・宛先の切り替え・受け入れテストの行）もここで消える |
| `daily_submissions` | 空にする | ステージングの提出（`dryRun`）が残ると、本番で worker の再試行が本物の作業日報アプリへ送るおそれがある。`users` を指しているので、どのみち残せない |
| `idempotency_keys` | 空にする | 社員の番号（`users.id`）が変わるので、残すと別の人に前の答えを返すおそれがある |
| `web_sessions`・`device_tickets`・`admin_sessions` | 空にする | 受け入れテストで DB に作ったセッションを本番で生かさない（罠 24b）。社員は PC のアプリを開き直せば、端末の合い言葉で新しいセッションができる。オーナーは管理画面にログインし直す |
| `devices`・`registration_codes` | **残す**（横の表に移し、B-11 で付け直す） | 社員が前もって済ませた登録を、切り替えでやり直させないため。`users` を指す外部キーがあるので、そのままでは `users` を空にできない。端末の id と合い言葉（`token_hash`）は変えない |
| `m_koban`・`m_gyomu`・`m_calendar`・`m_workers` | 残す | 移行の道具が工番マスタを使う。`master_sync` で読み直せる |
| `google_credentials`・`alembic_version` | 残す | 委任の許可と DB の版 |
| `app_settings`・`job_runs`・`audit_log` | 残す | 社員を指す外部キーが無い。仕事と操作の記録は、切り替えの前後を追うために残す |

`RESTART IDENTITY` は付けません。新しい社員の番号は前の番号の続きになり、`audit_log` の `user:<番号>` がステージングの別の人と重なりません。

### B-10 のコマンド

```sh
sg docker -c "docker compose run --rm --no-deps -T -e PYTHONPATH=/app -v /opt/teamtask/tools:/app/tools:ro api python tools/migrate_from_sheets.py --dry-run --report-out /tmp/report.json"
sg docker -c "docker compose run --rm --no-deps -T -e PYTHONPATH=/app -v /opt/teamtask/tools:/app/tools:ro api python tools/migrate_from_sheets.py --commit"
```

GAS で pending のメールは `failed`、picked は `uncertain` で入ります（VPS が送り直さないため）。B-4 で控えた pending のうち今日の報告のものは、本人に新しいアプリからもう一度頼んでもらいます。`uncertain` は、管理画面のメールの一覧で、本人の Outlook の送信済みを見てから「送れていた」「送れていない」を決めます。

### B-11 の SQL

```sh
sg docker -c "docker compose exec -T db psql -U teamtask -d teamtask -v ON_ERROR_STOP=1" <<'EOF'
BEGIN;
INSERT INTO devices (id, user_id, token_hash, machine_name, outlook_email, outlook_ok, app_version, last_seen_at, revoked_at, created_at)
  SELECT k.id, u.id, k.token_hash, k.machine_name, k.outlook_email, k.outlook_ok, k.app_version, k.last_seen_at, k.revoked_at, k.created_at
  FROM cutover_keep_devices k
  JOIN users u ON (k.keep_staff_id IS NOT NULL AND u.legacy_staff_id = k.keep_staff_id)
               OR (k.keep_staff_id IS NULL AND k.keep_worker_code IS NOT NULL AND u.worker_code = k.keep_worker_code);
INSERT INTO registration_codes (id, user_id, code_hash, expires_at, used_at, created_by, created_at)
  SELECT k.id, u.id, k.code_hash, k.expires_at, k.used_at, k.created_by, k.created_at
  FROM cutover_keep_registration_codes k
  JOIN users u ON (k.keep_staff_id IS NOT NULL AND u.legacy_staff_id = k.keep_staff_id)
               OR (k.keep_staff_id IS NULL AND k.keep_worker_code IS NOT NULL AND u.worker_code = k.keep_worker_code);
SELECT setval(pg_get_serial_sequence('registration_codes', 'id'), (SELECT coalesce(max(id), 0) + 1 FROM registration_codes), false);
COMMIT;
-- 付け直せなかった端末（0 件であること。出たらその人には登録し直してもらう）
SELECT keep_name, machine_name, keep_staff_id, keep_worker_code FROM cutover_keep_devices
  WHERE id NOT IN (SELECT id FROM devices);
SELECT (SELECT count(*) FROM devices) AS devices, (SELECT count(*) FROM cutover_keep_devices) AS kept_devices,
       (SELECT count(*) FROM registration_codes) AS codes, (SELECT count(*) FROM cutover_keep_registration_codes) AS kept_codes;
EOF
```

付け直しが済み、件数が合えば横の表を消します（中身は B-8 のダンプに残っています）: `DROP TABLE cutover_keep_devices, cutover_keep_registration_codes;`

ステージングだけの人（`テスト宛先（試験版のみ）` など、Staff に無い人）に付いていた端末と登録コードは付け直しません。

### B-14 の確かめ（api コンテナの中で）

```sh
sg docker -c "docker compose exec -T web wget -qO- http://127.0.0.1/healthz"
sg docker -c "docker compose exec -T api env PYTHONPATH=/app python -" <<'EOF'
from sqlalchemy import func, select
from app import safety
from app.config import get_settings
from app.db import get_sessionmaker
from app.models import DailySubmission, MailJob
S = get_settings()
print("env", S.app_env, "| writeback until", S.writeback_until)
print("writeback -> prod sheet:", safety.writeback_spreadsheet_id(S) == S.prod_spreadsheet_id, "(True であること)")
print("nippo send allowed:", safety.nippo_send_allowed(S), "(True であること)")
def refuse(label, fn):
    try:
        fn(); print("NG: allowed", label)
    except safety.UnsafeWriteError:
        print("OK: refused", label)
refuse("master source", lambda: safety.assert_writable_spreadsheet(S.master_source_spreadsheet_id, S))
if S.staging_spreadsheet_id:
    refuse("staging sheet", lambda: safety.assert_writable_spreadsheet(S.staging_spreadsheet_id, S))
with get_sessionmaker()() as db:
    print("daily_submissions", db.scalar(select(func.count()).select_from(DailySubmission)), "(0 であること)")
    print("mail_jobs pending/claimed",
          db.scalar(select(func.count()).select_from(MailJob).where(MailJob.status.in_(["pending", "claimed"]))),
          "(0 であること)")
EOF
```

### B-15 の試し（api コンテナの中で）

工番と業務NO は、作業員 1038 の部署で作業日報アプリが受け付ける実在の値にします（〇〇 を埋める）。備考で試しと分かるようにします。画面からの提出は前日の報告の日付で送るので、今日の日付の試しはこの方法で送ります（作業日報アプリへの送り方は画面からの提出と同じ `nippo.send_once` です）。

```sh
sg docker -c "docker compose exec -T api env PYTHONPATH=/app python -" <<'EOF'
import uuid
from sqlalchemy import select
from app.db import get_sessionmaker
from app.models import DailySubmission, User
from app.services import nippo
from app.timeutil import now_utc, today_jst, ymd
with get_sessionmaker()() as db:
    user = db.scalars(select(User).where(User.worker_code == "1038")).one()
    today = today_jst()
    sid = uuid.uuid4()
    ref = nippo.build_external_ref(sid, ymd(today))
    body = {"externalRef": ref, "workDate": ymd(today), "workerCode": "1038",
            "entries": [{"kouban": "〇〇", "gyomuNo": "〇〇", "hours": 0.5,
                         "remark": "Team Task 切り替えの試し。木下さんが消します"}]}
    sub = DailySubmission(id=sid, user_id=user.id, work_date=today, external_ref=ref, idempotency_key=uuid.uuid4(),
                          status="pending", payload={"body": body, "itemIds": []}, attempts=0, created_at=now_utc(),
                          next_attempt_at=now_utc() + nippo.SYNC_HOLD)
    db.add(sub); db.commit()
    nippo.send_once(db, sub); db.commit()
    print(sub.status, sub.response, sub.last_error, ref)
EOF
```

`sent` にならず `pending` のときは、`last_error` を見て直します（401 は token、404 は受け口が閉じている）。`pending` のままだと worker が再試行するので、直せないときは `UPDATE daily_submissions SET status='failed', next_attempt_at=NULL WHERE external_ref='<ref>';` で止めます。`failed`（400）は工番・業務NO を直して、もう一度流します。

## 社員への案内

切り替えの前（B-1）:

> 本日 〇時から、タスク管理を新しいアプリに切り替えます。終わるまで（〇時ごろまで）、古い画面と新しいアプリのどちらも使わないでください。終わったらお知らせします。

切り替えの後（B-19）:

> タスク管理は新しいアプリに移りました。明日からは、PC に入れた「Team Task」のアプリをお使いください。
> - まだ入れていない方: `https://task.lineworks-local.net/install/` を開いて入れてください。登録コードは今泉が個別にお渡しします。
> - すでに入れて登録した方: アプリを一度閉じて開き直してください。登録のやり直しは要りません。
> - これまでの作業の報告・提出・送ったメールは、新しいアプリの「これまでの記録」で見られます。
> - 古いタスク管理の画面を開くと「新しいアプリに移りました」と出ます。社内ポータルのボタンも新しいアプリの配布ページに変わっています。

## C. 元に戻す（ロールバック。`WRITEBACK_UNTIL` まで）

戻すと決めるのはオーナーです。書き戻しは DailyReports だけです（下の「書き戻しの範囲と抜け」）。

| # | 手順 | 確かめ |
|---|---|---|
| C-1 | **VPS の api を止める**: `sg docker -c "docker compose stop api"`。PC のアプリはメールを預かれなくなり、画面も開けなくなる。worker は最後の書き戻しのために動かしたまま。 | `docker compose ps` で api が exited |
| C-2 | **最後の書き戻し**: `sg docker -c "docker compose exec -T worker python -m app.worker run writeback"`。続けて worker を止める: `sg docker -c "docker compose stop worker"`（止めないと、GAS が書いた行を次の書き戻しが上書きする）。 | 結果が ok、本番シートの DailyReports に VPS の最新の行がある。`job_runs` の最新の `writeback` が ok |
| C-3 | **VPS で止まったものを控える**（下の「C-3 の SQL」）: 期間中のメール、作業日報へ送れていない提出、移した行への直しと提出。 | 一覧を控える |
| C-4 | GAS エディタで `exitMigrationMode` → `restoreTriggersAfterRollback` → `showMigrationStatus`。 | 移転モード「なし」。トリガーが 3 つ戻り、間隔が A-7 で控えたものと同じ（違えばトリガー画面で直す）。本番の `/exec` で、VPS で最後に入れた行が見える |
| C-5 | 社内ポータルの url 列を元の GAS の `/exec` に戻す。 | ポータルのボタンが GAS の画面を開く |
| C-6 | 必要なら `.env` を `.env.before-cutover` に戻す。api と worker は、次に切り替えると決めるまで止めたまま。 | — |
| C-7 | 木下さんに「GAS から『作業日報』タブへの直接の書き足しを 〇〇 から再開しました」と知らせる（`sheet_intake` がまだ動いていることを確かめてもらう）。 | — |
| C-8 | 社員へ「元の画面に戻しました」と知らせる（オーナーと相談）。C-3 の一覧に載った人には、個別に下のとおり伝える。 | — |

### メールの扱い（戻すとき）

- 戻せる期間に新しいアプリで送ったメールは、各 PC の Outlook から本当に送られています。取り消しはできず、取り消す必要もありません。
- ただし **MailQueue は書き戻していません**。GAS の画面では、その日のメールが「未送信」に見えます。C-3 の一覧（`sent`・`drafted`）を見て、その日のメールを GAS から送り直さないよう本人に伝えます。
- VPS で `pending` のまま止まったメールは送られていません。本人に GAS の画面から（または Outlook で手で）送ってもらいます。
- `claimed`・`uncertain` は、送れたかどうか分かりません。本人の Outlook の送信済みフォルダを見てもらってから決めます。
- GAS 版のメールは EXE が送ります。EXE は MT のセキュリティソフトに隔離されたのが移行のきっかけなので、戻しても EXE が動かないおそれがあります。動かなければ、メールは各自 Outlook から手で送ってもらいます。

### C-3 の SQL

`cutover` には B-3 の時刻を入れます。

```sh
sg docker -c "docker compose exec -T db psql -U teamtask -d teamtask -v cutover='〇〇-〇〇-〇〇 〇〇:〇〇+09'" <<'EOF'
-- 戻せる期間に作ったメール（状態ごと）
SELECT u.name, j.report_date, j.mode, j.status, j.processed_at FROM mail_jobs j JOIN users u ON u.id = j.user_id
  WHERE j.created_at >= :'cutover' ORDER BY j.status, u.name, j.report_date;
-- 作業日報へ送れていない提出
SELECT u.name, s.work_date, s.status, s.last_error FROM daily_submissions s JOIN users u ON u.id = s.user_id
  WHERE s.status <> 'sent' ORDER BY s.work_date;
-- 移した行（legacy_id あり）への直し・提出・削除。書き戻されないので、GAS のシートに手で反映するか本人に伝える
SELECT u.name, w.report_date, w.section, w.legacy_id, w.detail, w.hours, w.continued, w.submitted_at, w.deleted_at
  FROM work_items w JOIN users u ON u.id = w.user_id
  WHERE w.legacy_id IS NOT NULL AND (w.updated_at >= :'cutover' OR w.submitted_at >= :'cutover' OR w.deleted_at IS NOT NULL)
  ORDER BY u.name, w.report_date;
EOF
```

## 書き戻しの範囲と抜け（2026-12-07 にコードを読んで確かめたこと）

書き戻しは `vps-app/api/app/services/writeback.py`（worker の `writeback`、毎時、`APP_ENV=production` かつ `WRITEBACK_UNTIL` まで）です。

- 書くタブは本番シートの **DailyReports だけ**です。見出しが `src/Config.gs` の 16 列（`id`〜`dailyReportSubmittedAt`）と違えば止まります。
- 書く行は、新しいアプリで作った行（`legacy_id` が空の `work_items`）だけです。キーは A 列の `id`（= `work_items.id`）です。あれば同じ行を上書き、無ければ「どれかの列に値がある最後の行」の次に足します。消した行は、行の中身を空にします（行の数と位置は変えません）。
- 列の中身: `staffId` は `users.legacy_staff_id`（管理画面で足した人は `u<番号>`）、`reportDate`・`periodStart`・`periodEnd` は日付、`section` は `today`／`yesterday`、`seq` は行の id、`kobanCode`、`detail`、`duration` は札（`2時間`・`半日（午前）` など）か `N時間`、`continued` は `true`／`false`、`createdAt`・`updatedAt`・`dailyReportSubmittedAt` は日本時間の ISO。`workTypeId`・`linkedScheduleId` は空です。

戻したときに GAS が今のデータで動くための抜けは、次のとおりです。

- **seq の重なり（直しました）**: 前は `seq` に並びの番号（人・日ごとに 1 から）を書いていました。GAS の `upsertDailyReport` は「人＋seq」だけで行を探すので、戻した後に行を直すと、別の日の同じ番号の行を上書きするおそれがありました。`seq` を行の id（GAS と同じく行ごとに一意）にし、試験を足しました（`vps-app/api/tests/test_jobs.py` の `test_writeback_seq_is_unique_per_row`）。
- **MailQueue・MailLog は書き戻しません**（仕様 9 章のとおり）。戻した後、GAS の画面では期間中のメールが「未送信」に見えます。上の「メールの扱い」で補います。
- **移した行への直しは書き戻しません**。切り替えの翌朝に多いのは、切り替えの日の行（移した行の写し `<id>#prev`）を前日の報告として直し、提出することです。その時間・継続・提出済みの印は GAS のシートに戻りません。GAS は提出済みの印で二重の提出を止めているので、戻した後に同じ日をもう一度提出すると、作業日報に二重に入るおそれがあります。C-3 の 3 つ目の一覧で、元の行（`legacy_id` から `#prev` を除いた id）の `dailyReportSubmittedAt` を手で入れるか、本人に「〇日は提出済み」と伝えます。
- **前日の報告が二重に見えることがある**: GAS の画面は「前日の報告」を日付だけで選びます。新しいアプリで本日の行を前日の報告へコピーした日は、GAS に戻すと同じ内容が 2 行（`today` と `yesterday`）見えます。提出済みの印は `yesterday` の行に付いています。提出の前に本人に確かめてもらいます。
- 書き戻しは毎時なので、C-2 で手で 1 回動かしてから worker を止めます。

## 戻せる期間の見守り（`WRITEBACK_UNTIL` まで毎日）

- 管理画面のダッシュボード: `writeback` が毎時 ok、送れていないメール（failed・uncertain）、作業日報への提出の pending・failed、各 PC の最後の連絡。
- `backups/` のダンプの大きさ（1KB 未満は失敗）。
- 期間が過ぎたら、書き戻しは自動で止まります。木下さんに `sheet_intake_until` を縮めてよいと伝えます。GAS 版は消さずに残します（移転モードのまま）。
