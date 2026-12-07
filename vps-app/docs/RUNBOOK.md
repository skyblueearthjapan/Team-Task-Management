# Team Task Management VPS 版 運用手順

デプロイ・設定・移行・戻しの手順です。決まりの正は `docs/vps-implementation-spec.md` と `docs/vps-migration-plan.md`（リポジトリ直下の docs）です。作業の前に読み合わせます。

## 毎回はじめに確かめること

- `ssh lineworks-vps-user "hostname"` が `srv1508169` を返すこと。違えばすぐ中止します。
- `srv1300618` には触れません（別会社の本番が同居しています）。
- 置き場は `/opt/teamtask` です。リポジトリの `vps-app/` の中身を直置きします（`.env` も直下）。
- docker は `sg docker -c '...'` で動かします（lineworks ユーザーは sudo を使えません）。
- 扱うのは `teamtask-` で始まるコンテナ・ボリューム・ネットワークだけです。
- ネットワークは `10.103.0.0/24`、web の IP は `10.103.0.10` です。初めて出す前に `docker network ls` と `ip route` で重なりが無いことを確かめます。

## 秘密の置き場

| もの | 置き場 | 備考 |
|---|---|---|
| `.env`（DB のパスワード、OAuth の secret、SESSION_SECRET、FERNET_KEY、NIPPO_API_TOKEN、ANTHROPIC_API_KEY、TUNNEL_TOKEN） | VPS の `/opt/teamtask/.env`（`chmod 600`） | git に入れません。チャットに貼りません。確かめるときは `grep -E '^(APP_ENV\|APP_IMAGE_TAG\|NIPPO_SUBMIT_ENABLED)=' .env` のように秘密でない値だけを出します |
| 手元の控え | `C:\Users\imaizumi.LINEWORKS-NET\.secrets\teamtask\` | git の外 |
| 委任トークン（DELEGATE_EMAIL の Gmail 送信・スプレッドシート） | DB の `google_credentials` 表（FERNET_KEY で暗号化） | FERNET_KEY を変えたら同意し直します |

## 設定（.env）

見本は `.env.example` です。主な値の意味は次のとおりです。

- `APP_ENV`: 最初は `staging`。切り替えの日に `production` にします。
- `MASTER_SOURCE_SPREADSHEET_ID`・`PROD_SPREADSHEET_ID`: 決まった ID です。違うと起動しません。
- `STAGING_SPREADSHEET_ID`: staging で書いてよい写しのシートです。staging は本番のシートとマスタ元に書きません。
- `WRITEBACK_UNTIL`: 切り替えの後、この日（`YYYY-MM-DD`）まで毎時 DailyReports に書き戻します（production だけ）。GAS 版へ戻せる期間です。
- `NIPPO_API_TOKEN`: 作業日報アプリの `INTEGRATION_TEAMTASK_TOKEN` と同じ値です。`NIPPO_SUBMIT_ENABLED=true` は production のときだけ効きます。staging は送らずに `dryRun` を記録します。
- `ANTHROPIC_API_KEY`: 空なら AI 補助は止まります（画面には「今は使えません」と出ます）。
- `DESKTOP_LATEST_VERSION` など: `web/static/install/version.json`（`desktop/build.ps1` が書く）が無いときだけ使います。

## 初回の準備（ディレクターが行います。値を見せてオーナーに一声かけてから）

1. `/opt/teamtask` を作り、lineworks ユーザーに渡します（root の作業）。
2. `.env` を送ります: `ssh lineworks-vps-user 'umask 077; cat > /opt/teamtask/.env && chmod 600 /opt/teamtask/.env' < vps.env`
3. Cloudflare Tunnel `task-vps` を作ります。手元で `python vps-app/cloudflare/setup_tunnel.py --dry-run` を見てから `--out <秘密の置き場>/tunnel.env` で作ります（`task.lineworks-local.net` → `http://web:80`）。トークンを `.env` の `TUNNEL_TOKEN` に入れます。
4. Google Cloud の OAuth クライアントに、リダイレクト URI を 2 つ登録します。
   - `https://task.lineworks-local.net/auth/callback`
   - `https://task.lineworks-local.net/auth/google-delegate/callback`
5. 下の「デプロイ」で起動します。
6. 委任の同意: オーナーが管理画面（`/admin`）にログインしてから `https://task.lineworks-local.net/auth/google-delegate/start` を開き、Gmail の送信とスプレッドシートを許可します。未ログインで開くと 1 回目はログインだけで終わるので、もう一度開きます。
7. 管理画面の「ダッシュボード」から「マスタを今読み込む」を押し、工番・業務・カレンダー・作業員が入ったことを確かめます。

## デプロイ（git archive 方式）

コミット済みの `vps-app/` を送ります。未コミットの変更は送られません。手元で消したファイルは VPS に残るので、要らなくなったものは VPS でも消します。

```sh
cd "/d/projects/Team Task Management"
git archive --format=tar HEAD vps-app | ssh lineworks-vps-user 'test "$(hostname)" = srv1508169 || exit 9; rm -rf /tmp/teamtask-sync && mkdir -p /tmp/teamtask-sync && tar -x -C /tmp/teamtask-sync && cp -a /tmp/teamtask-sync/vps-app/. /opt/teamtask/ && rm -rf /tmp/teamtask-sync && echo synced'
```

PC のアプリの配布物（`TeamTask.zip`・`TeamTask.zip.sha256`・`version.json`）は git に入っていません。`desktop/build.ps1` で作った後、`scp` で `/opt/teamtask/web/static/install/` に置きます。

イメージにタグを付け、タグは `.env` の `APP_IMAGE_TAG` に書きます。

```sh
TAG=$(git rev-parse --short HEAD)
ssh lineworks-vps-user 'grep -E "^APP_IMAGE_TAG=" /opt/teamtask/.env; sg docker -c "docker image ls teamtask-app"'   # 今のタグを控える
ssh lineworks-vps-user "test \"\$(hostname)\" = srv1508169 || exit 9; cd /opt/teamtask && sed -i 's/^APP_IMAGE_TAG=.*/APP_IMAGE_TAG=$TAG/' .env && sg docker -c 'docker compose up -d --build' && sg docker -c 'docker compose ps'"
```

- 必ず `up -d --build` で上げます。api と worker は同じイメージ（`teamtask-app:<タグ>`）で、どちらにも `build` を書いてあります。`build api` だけや `--build` なしで上げると、worker が古い版のまま残ることがあります。

- api は起動のたびに `alembic upgrade head` を流します。DB の構成とアプリの版は一緒に出します。
- 設定が欠けている・危ない組み合わせ（例: staging で `NIPPO_SUBMIT_ENABLED=true` と本物の送り先）のときは、api と worker は起動しません。
- 確かめ: `sg docker -c "docker compose exec -T web wget -qO- http://127.0.0.1/healthz"` が `{"ok":true,"env":"staging"}`。外から `curl -s https://task.lineworks-local.net/healthz` が 200。
- 入口の確かめ: `/app/` はセッションなしで案内の頁（401）、`/api/me` は 401、`/install/` は 200、`/admin` は `/auth/login` へ 302。
- 受け入れの道具（staging だけ）: `sg docker -c "docker compose exec -T api env PYTHONPATH=/app python -" < tools/qa/acceptance.py`。全部 OK になることを確かめます。

## worker の仕事

| 名前 | いつ | 中身 |
|---|---|---|
| `master_sync` | 毎日 6:10 | マスタ元の 4 タブ → m_koban・m_gyomu・m_calendar・m_workers。読めない・見出しが違う・3 割以上減ったタブは前の値のまま |
| `lease_sweep` | 毎分 | 取りに来たまま 5 分たった下書きは pending に戻し、送信は uncertain（人が決める）にする |
| `nippo_retry` | 毎分 | 日報の提出の再試行（1・5・15・60 分。その後も 60 分ごと） |
| `device_watch` | 10 分ごと（平日 8〜19 時） | 1 日以上つながらない PC、7 日以内の failed・uncertain のメールを、1 日 1 回管理者に知らせる |
| `writeback` | 毎時 | production で `WRITEBACK_UNTIL` まで、新しい行を DailyReports に書き戻す。worker を起動した枠では書かない |
| `purge` | 毎日 3:00 | 期限の切れたセッション・チケット・冪等キーを消す |

手で 1 回動かすとき: `sg docker -c "docker compose exec -T worker python -m app.worker run master_sync"`。結果は `job_runs` 表に残ります。

## 移行（GAS → VPS）

先に `master_sync` を 1 回動かしておきます（Staff の作業員コードを作業員マスタと突き合わせ、行の受注先・品名を工番マスタから入れるため）。工番マスタ（`m_koban`）が空なら移行の道具は止まります。わざと空のまま進めるときだけ `--allow-empty-master` を付けます。移行の道具はイメージに入っていないので、付けて動かします。

```sh
cd /opt/teamtask
sg docker -c "docker compose run --rm -e PYTHONPATH=/app -v /opt/teamtask/tools:/app/tools:ro api python tools/migrate_from_sheets.py --dry-run --report-out /tmp/report.json"
sg docker -c "docker compose run --rm -e PYTHONPATH=/app -v /opt/teamtask/tools:/app/tools:ro api python tools/migrate_from_sheets.py --commit"
```

- 読むのは本番のシート（`PROD_SPREADSHEET_ID`）だけで、書き込みはしません。
- `problems` が 1 件でもあれば止まります（終了コード 2）。移行先の表に行があるときも止まります。
- 終わりに照合（社員×日の件数、提出済みの件数、メールの状態ごとの件数）を出します。入れた後の件数が合わなければ終了コード 1 です。
- GAS で未処理（pending）のメールは failed、処理の途中（picked）は uncertain で入れます。VPS が送り直さないためです。切り替えの前に GAS のキューを空にしておきます。
- GAS は「前日の報告」を日付だけで選んでいたので、本日の行（日付 X）ごとに前日の報告の行（日付 X、`legacy_id` は `<id>#prev`）も作ります。時間・継続・提出済みの印はその行へ移します。同じ人・同じ日に同じ工番と作業内容の前日の行があれば作りません。件数は照合の `work_items_prev_copies` に出ます。
- Staff に無い社員の行・メールは、無効で宛先に入らない仮の社員（`placeholder_users`）に付けて移します。MailQueue と MailQueue_Archive で id が重なれば、終わった状態の方を残します（`notes` に出ます）。
- Staff の `active`・`reportRequired` は TRUE のときだけ真です（GAS と同じ）。空欄の社員は無効で入ります。

## ロールバック

### アプリの版を戻す

```sh
cd /opt/teamtask
sg docker -c "docker image ls teamtask-app"          # 前のタグを探す
sed -i 's/^APP_IMAGE_TAG=.*/APP_IMAGE_TAG=<前のタグ>/' .env
sg docker -c "docker compose up -d api worker"
```

DB の構成を変えた版を戻すときは、先に `alembic downgrade <前の revision>` が要ります。戻せない変更の前にはダンプを取ります。

### DB を戻す（バックアップから）

```sh
cd /opt/teamtask
ls -l backups/                                       # 0 バイトや極端に小さいものは使わない
sg docker -c "docker compose stop api worker"
sg docker -c "docker compose exec -T db pg_restore -U teamtask -d teamtask --clean --if-exists" < backups/teamtask_YYYYMMDD_HHMM.dump
sg docker -c "docker compose start api worker"
```

### GAS 版へ戻す（`WRITEBACK_UNTIL` まで）

毎時の書き戻しで、DailyReports は最大 1 時間前の状態です。PC のアプリを止め、GAS 版のトリガーと EXE を戻します。書き戻しの結果は `job_runs` 表（`job='writeback'`）で確かめます。手順（移転モードの解除、書き戻さない MailQueue と移した行の扱い）は `docs/cutover-runbook.md` の C 章です。

## バックアップ

- `backup` コンテナが毎日 2:30 に `backups/teamtask_YYYYMMDD_HHMM.dump` を作り、14 日より古いものを消します。起動直後にも 1 回取ります。
- 1KB 未満のダンプは失敗として消し、ログに `[backup] FAILED` を出します。`sg docker -c "docker compose logs backup"` で確かめます。管理画面のダッシュボードにも最新のダンプが出ます。
- 手で取ったダンプは `backups/` ではなく `cutover/` に置きます（`backups/` は 14 日で消えます）。

## 安全装置（`app/safety.py`）

- staging: スプレッドシートは `STAGING_SPREADSHEET_ID` にだけ書きます。Gmail の件名の頭に【ステージング】を付けます。作業日報アプリへは送りません。
- production: スプレッドシートは `PROD_SPREADSHEET_ID` にだけ書きます（`WRITEBACK_UNTIL` まで）。
- マスタ元にはどの環境からも書きません。2 つの ID はコードの定数と照合し、違えば起動しません。
