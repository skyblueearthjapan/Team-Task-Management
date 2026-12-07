/**
 * Cutover.gs - VPS 版への切り替え（移転モード）
 *
 * スクリプトプロパティ MIGRATED_TO に新しいアプリの URL（例 https://task.lineworks-local.net）が
 * 入っている間は「移転モード」になる。プロパティが無ければ、今までとまったく同じ動き（戻すときは消すだけ）。
 *
 * 移転モードの動き（入口の一覧は docs/cutover-runbook.md の「GAS の入口の一覧」）:
 *   - doGet: 画面の代わりに「タスク管理は新しいアプリに移りました」の案内を返す（ボタンは <URL>/install/）。
 *   - 画面から呼ぶ書き込みの関数: 何も書かずに、同じ文言のエラーを投げる（assertNotMigrated_）。
 *   - シートへ書く 3 つの土台（appendRow_ / updateRow_ / deleteRow）: 漏れ止めとして同じエラー（assertWritable_）。
 *   - doPost（EXE）: pickMailItem は null（預けない）、heartbeat は書かずに ok、completeMailItem だけは記録する
 *     （移転の前に預けた件の結果を残し、流しきりで 0 件にするため。doPost の中だけで許す）。
 *   - トリガー（recoverStalePicked・checkExeAlive・archiveOldMailQueue）と管理者へのメール: 何もしない。
 *
 * 止める理由: 切り替えの後は VPS が正で、戻せる期間は毎時 DailyReports へ書き戻す。
 * GAS から書かれると、その書き戻しで上書きされるか、VPS に無い行が残って戻したときに食い違う。
 *
 * 下の運用関数は、スクリプトの持ち主が GAS エディタから手で実行する。手順は docs/cutover-runbook.md。
 */

var MIGRATED_TO_KEY = 'MIGRATED_TO';
var MIGRATION_REMOVED_TRIGGERS_KEY = 'MIGRATION_REMOVED_TRIGGERS';
var MIGRATED_MESSAGE = 'タスク管理は新しいアプリに移りました';
var MIGRATED_TO_URL_PATTERN = /^https:\/\/[^\s"'<>]+$/;

// 切り替えで止めるトリガーと、戻すときに作り直す間隔（MailQueueService.gs のコメントの想定）。
// トリガーの API は時間の間隔を読めないので、消す前に GAS エディタの「トリガー」画面で実物の間隔を控える。
var MIGRATION_TRIGGER_SPECS = {
  recoverStalePicked:  { everyMinutes: 5 },
  checkExeAlive:       { everyMinutes: 1 },
  archiveOldMailQueue: { everyDays: 1, atHour: 3 }
};

// 1 回の実行の中では同じ値を使う（書き込みのたびにプロパティを読まない）。
var migratedToCache_ = null;
// doPost の completeMailItem の間だけ true にする（移転モードでも結果の記録だけは許す）。
var migrationWriteAllowed_ = false;

function getMigratedTo_() {
  if (migratedToCache_ === null) {
    migratedToCache_ = String(PropertiesService.getScriptProperties().getProperty(MIGRATED_TO_KEY) || '').trim();
  }
  return migratedToCache_;
}

function isMigrated_() {
  return getMigratedTo_() !== '';
}

function migratedInstallUrl_() {
  var base = getMigratedTo_().replace(/\/+$/, '');
  return MIGRATED_TO_URL_PATTERN.test(base) ? base + '/install/' : '';
}

function migratedMessage_() {
  var install = migratedInstallUrl_();
  return MIGRATED_MESSAGE + '。' + (install ? '新しいアプリ（' + install + '）をお使いください。' : '');
}

// 画面から呼ぶ書き込みの関数の先頭で呼ぶ。移転モードなら何もせずにエラーにする。
function assertNotMigrated_() {
  if (isMigrated_()) {
    throw new Error(migratedMessage_());
  }
}

// シートへ書く土台（DataService の appendRow_ / updateRow_ / deleteRow）で呼ぶ。漏れ止め。
function assertWritable_() {
  if (migrationWriteAllowed_) return;
  assertNotMigrated_();
}

// トリガー用。移転モードなら true（呼び出し側は何もせずに戻る）。
function skipBecauseMigrated_(fnName) {
  if (!isMigrated_()) return false;
  Logger.log(fnName + ': migrated to ' + getMigratedTo_() + ', skipped');
  return true;
}

function escapeMigrationHtml_(s) {
  return String(s == null ? '' : s)
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;').replace(/'/g, '&#39;');
}

// doGet の代わりに返す案内。GAS の iframe の外へ出るため target=_top。
function renderMigratedPage_() {
  var install = migratedInstallUrl_();
  var button = install
    ? '<p><a class="go" href="' + escapeMigrationHtml_(install) + '" target="_top">新しいアプリを入れる・開く</a></p>' +
      '<p class="url">' + escapeMigrationHtml_(install) + '</p>'
    : '<p>新しいアプリの入れ方は、管理者にお問い合わせください。</p>';
  var html = [
    '<!DOCTYPE html><html lang="ja"><head><meta charset="utf-8">',
    '<meta name="viewport" content="width=device-width, initial-scale=1">',
    '<title>' + MIGRATED_MESSAGE + '</title>',
    '<style>body{font-family:"Yu Gothic UI","Noto Sans JP",sans-serif;background:#f1ebe0;color:#2a2520;',
    'padding:48px 16px;line-height:1.8;max-width:640px;margin:0 auto}',
    'h1{font-size:22px;font-weight:600;margin:0 0 16px}',
    '.go{display:inline-block;padding:14px 28px;font-size:18px;font-weight:600;color:#fff;background:#0a4d73;',
    'border-radius:8px;text-decoration:none}.url{font-size:13px;color:#6b6257;word-break:break-all}</style>',
    '</head><body>',
    '<h1>' + MIGRATED_MESSAGE + '</h1>',
    button,
    '<p>これまでのデータ（作業の報告・提出・送ったメール）は、新しいアプリの「これまでの記録」で見られます。</p>',
    '</body></html>'
  ].join('');
  return HtmlService.createHtmlOutput(html)
    .setTitle(MIGRATED_MESSAGE)
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// 運用関数を動かしてよい人の確認。「操作している人＝スクリプトの持ち主」のときだけ通す。
// エディタから実行すれば成り立つ。Web アプリ（google.script.run）からは利用者か匿名になるので通らない。
function assertCutoverOperator_() {
  var active = '';
  var effective = '';
  try { active = String(Session.getActiveUser().getEmail() || '').toLowerCase(); } catch (e) { active = ''; }
  try { effective = String(Session.getEffectiveUser().getEmail() || '').toLowerCase(); } catch (e2) { effective = ''; }
  if (!active || !effective || active !== effective) {
    throw new Error('この操作は、スクリプトの持ち主が GAS エディタから実行してください。');
  }
}

// ===== GAS エディタから実行する運用関数 =====

// 例: enterMigrationMode('https://task.lineworks-local.net')
// URL は必ず引数で渡す（既定値を持たない。ほかのアプリへ利用者を送らないため）。
function enterMigrationMode(url) {
  assertCutoverOperator_();
  var value = String(url || '').trim().replace(/\/+$/, '');
  if (!MIGRATED_TO_URL_PATTERN.test(value)) {
    throw new Error('URL は https:// で始まる形で、引数に渡してください: ' + value);
  }
  PropertiesService.getScriptProperties().setProperty(MIGRATED_TO_KEY, value);
  migratedToCache_ = value;
  Logger.log('移転モードにしました: ' + value + '（案内のボタン: ' + migratedInstallUrl_() + '）');
  return value;
}

// エディタの実行ボタンは引数を渡せないので、切り替えの日はこれを実行する。
function enterMigrationModeForTeamTask() {
  return enterMigrationMode('https://task.lineworks-local.net');
}

// 戻すとき。プロパティを消して、今までと同じ動きに戻す。トリガーは restoreTriggersAfterRollback で戻す。
function exitMigrationMode() {
  assertCutoverOperator_();
  PropertiesService.getScriptProperties().deleteProperty(MIGRATED_TO_KEY);
  migratedToCache_ = '';
  Logger.log('移転モードを外しました。');
  return true;
}

// 今の状態（移転モードか、トリガーの一覧）をログに出す。何も変えない。
function showMigrationStatus() {
  assertCutoverOperator_();
  var status = {
    migratedTo: getMigratedTo_(),
    triggers: listTriggersForMigration_(),
    removedTriggers: PropertiesService.getScriptProperties().getProperty(MIGRATION_REMOVED_TRIGGERS_KEY) || ''
  };
  Logger.log('移転モード: ' + (status.migratedTo || '（なし。今までと同じ動き）') +
    '\n' + formatTriggerList_(status.triggers) +
    '\n前に消したトリガー: ' + (status.removedTriggers || 'なし'));
  return status;
}

function listTriggersForMigration_() {
  return ScriptApp.getProjectTriggers().map(function(trigger) {
    var fn = trigger.getHandlerFunction();
    return {
      handler: fn,
      eventType: String(trigger.getEventType()),
      source: String(trigger.getTriggerSource()),
      id: trigger.getUniqueId(),
      willRemove: Object.prototype.hasOwnProperty.call(MIGRATION_TRIGGER_SPECS, fn)
    };
  });
}

function formatTriggerList_(list) {
  if (!list.length) return 'トリガー: なし';
  return 'トリガー（' + list.length + ' 件）:\n' + list.map(function(t) {
    return '  ' + t.handler + ' [' + t.eventType + ', ' + t.source + ', ' + t.id + '] → ' +
      (t.willRemove ? '消す' : '残す（一覧に無い。中身を見て判断）');
  }).join('\n');
}

// 消す前の確かめ。何も変えない（dry-run）。
function listTriggersForMigration() {
  assertCutoverOperator_();
  var list = listTriggersForMigration_();
  Logger.log(formatTriggerList_(list));
  return list;
}

// MIGRATION_TRIGGER_SPECS に書いた名前のトリガーだけを消す。消した名前は戻すときのために残す。
function removeTriggersForMigration() {
  assertCutoverOperator_();
  var removed = [];
  ScriptApp.getProjectTriggers().forEach(function(trigger) {
    var fn = trigger.getHandlerFunction();
    if (Object.prototype.hasOwnProperty.call(MIGRATION_TRIGGER_SPECS, fn)) {
      ScriptApp.deleteTrigger(trigger);
      removed.push(fn);
    }
  });
  if (removed.length) {
    var props = PropertiesService.getScriptProperties();
    var before = String(props.getProperty(MIGRATION_REMOVED_TRIGGERS_KEY) || '').split(',').filter(String);
    var merged = before.concat(removed).filter(function(fn, i, all) { return all.indexOf(fn) === i; });
    props.setProperty(MIGRATION_REMOVED_TRIGGERS_KEY, merged.join(','));
  }
  Logger.log('消したトリガー: ' + (removed.length ? removed.join(', ') : 'なし') +
    '\n残っている' + formatTriggerList_(listTriggersForMigration_()));
  return removed;
}

// 戻すとき（exitMigrationMode の後）。removeTriggersForMigration で消したトリガーだけを作り直す（あればそのまま）。
function restoreTriggersAfterRollback() {
  assertCutoverOperator_();
  var props = PropertiesService.getScriptProperties();
  var names = String(props.getProperty(MIGRATION_REMOVED_TRIGGERS_KEY) || '').split(',').filter(String);
  var existing = ScriptApp.getProjectTriggers().map(function(t) { return t.getHandlerFunction(); });
  var created = [];
  names.forEach(function(fn) {
    var spec = MIGRATION_TRIGGER_SPECS[fn];
    if (!spec || existing.indexOf(fn) !== -1) return;
    var builder = ScriptApp.newTrigger(fn).timeBased();
    if (spec.everyMinutes) {
      builder.everyMinutes(spec.everyMinutes);
    } else {
      builder.everyDays(spec.everyDays).atHour(spec.atHour);
    }
    builder.create();
    created.push(fn);
  });
  props.deleteProperty(MIGRATION_REMOVED_TRIGGERS_KEY);
  Logger.log('作り直したトリガー: ' + (created.length ? created.join(', ') : 'なし') +
    '\n' + formatTriggerList_(listTriggersForMigration_()));
  return created;
}

// 流しきりの確かめ。MailQueue の pending（まだ預けていない）と picked（EXE が預かり中）を数える。何も変えない。
function reportMailQueueForMigration() {
  assertCutoverOperator_();
  var now = Date.now();
  var pending = [];
  var picked = [];
  listAll(SHEET_NAMES.MAIL_QUEUE).forEach(function(r) {
    var line = r.id + ' ' + (r.targetStaffName || r.targetStaffId) + ' ' + String(r.reportDate || '').slice(0, 10) +
      ' ' + r.mode;
    if (r.status === 'pending') {
      pending.push(line + ' 作成 ' + r.createdAt);
    } else if (r.status === 'picked') {
      var ageMin = r.pickedAt ? Math.floor((now - new Date(r.pickedAt).getTime()) / 60000) : -1;
      picked.push(line + ' 預かり ' + r.pickedBy + '（' + ageMin + ' 分前）');
    }
  });
  Logger.log('移転モード: ' + (getMigratedTo_() || '（なし）') +
    '\npending: ' + pending.length + ' 件' + (pending.length ? '\n  ' + pending.join('\n  ') : '') +
    '\npicked: ' + picked.length + ' 件' + (picked.length ? '\n  ' + picked.join('\n  ') : ''));
  return { pending: pending.length, picked: picked.length, pendingItems: pending, pickedItems: picked };
}
