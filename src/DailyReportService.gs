/**
 * DailyReportService.gs
 *
 * スタッフカードの「前日までの報告」を実績として外部マスタブックの
 * 「作業日報」シートへ提出する。併せて内部 DailyReports の該当行に
 * dailyReportSubmittedAt（提出時刻 ISO）を記録する。
 *
 * 設計方針:
 *   - 外部「作業日報」シートは 11 列固定（実データに合わせる）。
 *   - 部分成功は扱わない: 途中で append が失敗した場合は例外を伝播させて停止する。
 *   - 提出対象は Staff.reportRequired = TRUE のスタッフのみ（部署: 機械設計 / 電気設計）。
 *   - LockService で他リクエスト（メールキュー処理等）と排他制御する。
 *   - 二重提出ガード: 内部 DailyReports.dailyReportSubmittedAt が既に入っている seq は拒否する。
 */

// ════════════════════════════════════════════════════════════════
// A. 公開関数
// ════════════════════════════════════════════════════════════════

/**
 * 「前日までの報告」を外部「作業日報」シートに提出する。
 *
 * 各 row は内部 DailyReport 1 件（または UI 上の 1 行）を表す:
 *   { date, kobanCode, workTaskNo, hours, note, internalReportSeq }
 *
 * 処理:
 *   1. Staff マスタ照合（staffCode / dept / reportRequired）。
 *   2. LockService 取得後、DailyReports を 1 回 listAll して二重提出チェック。
 *   3. 外部「作業日報」シートに 11 列を append。
 *   4. 内部 DailyReports の該当 seq 行に dailyReportSubmittedAt を記録。
 *   5. 失敗時は途中で停止（部分成功サポートなし）。
 *
 * @param {string} staffId - 内部 Staff.id（例 'staff04'）
 * @param {Array<Object>} rows - 提出行の配列
 *   row.date              {string} 'YYYY-MM-DD'
 *   row.kobanCode         {string} 工番（空可）
 *   row.workTaskNo        {string|number} 業務NO（例 '6423'）
 *   row.hours             {number} 0.5 刻みの工数
 *   row.note              {string} 自由文（空可）
 *   row.internalReportSeq {string} 内部 DailyReport.seq（提出済みフラグ更新用）
 * @returns {{ success: true, ids: string[] } | { success: false, reason: string, submittedSeqs?: string[] }}
 */
function submitDailyReports(staffId, rows) {
  assertNotMigrated_();
  if (!rows || rows.length === 0) {
    return { success: false, reason: 'NO_ROWS' };
  }

  // ── Staff マスタ照合 ─────────────────────────────────────────
  var staff = getById(SHEET_NAMES.STAFF, staffId);
  if (!staff) {
    return { success: false, reason: 'STAFF_NOT_FOUND' };
  }
  var reportRequired = (staff.reportRequired === true ||
    String(staff.reportRequired).trim().toLowerCase() === 'true');
  if (!reportRequired) {
    return { success: false, reason: 'NOT_REPORT_REQUIRED' };
  }
  if (!staff.staffCode && staff.staffCode !== 0) {
    return { success: false, reason: 'STAFF_CODE_NOT_SET' };
  }

  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
  } catch (e) {
    return { success: false, reason: 'LOCK_BUSY' };
  }

  try {
    // ── 内部 DailyReports を 1 回だけ取得（二重提出ガード + 提出済みフラグ更新で再利用）
    var allReports = listAll(SHEET_NAMES.DAILY_REPORTS);

    // ── 二重提出ガード: 既に dailyReportSubmittedAt が入っている seq は拒否
    var submittedSeqs = [];
    for (var g = 0; g < rows.length; g++) {
      var gRow = rows[g];
      if (!gRow.internalReportSeq) continue;
      var found = allReports.find(function(r) {
        return String(r.staffId) === String(staffId) &&
               String(r.seq)     === String(gRow.internalReportSeq);
      });
      if (found && found.dailyReportSubmittedAt) {
        submittedSeqs.push(String(gRow.internalReportSeq));
      }
    }
    if (submittedSeqs.length > 0) {
      return { success: false, reason: 'ALREADY_SUBMITTED', submittedSeqs: submittedSeqs };
    }

    // ── 業務NO → 業務ＩＤ マップを構築（外部「作業日報」シートには業務ＩＤ(8桁hex)を書く）
    // 既存運用との一貫性のため、業務NO ではなく業務ＩＤ を保存する。
    // 注: 列名「業務ＩＤ」の「Ｉ」は全角（U+FF29）。
    var workTaskMaster = getWorkTaskMaster();
    var workTaskNoToId = {};
    workTaskMaster.forEach(function(w) {
      var no = String(w['業務NO'] || '').trim();
      var id = String(w['業務ＩＤ'] || '').trim();
      if (no && id) workTaskNoToId[no] = id;
    });

    // ── 入力バリデーション（全行を先にチェックして部分成功を防ぐ）
    for (var v = 0; v < rows.length; v++) {
      var vRow = rows[v];
      if (!vRow.date || !/^\d{4}-\d{2}-\d{2}$/.test(String(vRow.date))) {
        return { success: false, reason: 'Invalid date: ' + vRow.date };
      }
      // 工番は必須（作業日報として工番なしの行は許可しない）
      if (!vRow.kobanCode || String(vRow.kobanCode).trim() === '') {
        return { success: false, reason: 'KOBAN_REQUIRED' };
      }
      var vTaskNo = Number(vRow.workTaskNo);
      if (!vTaskNo || isNaN(vTaskNo)) {
        return { success: false, reason: 'Invalid workTaskNo: ' + vRow.workTaskNo };
      }
      var vHours = Number(vRow.hours);
      if (!(vHours > 0)) {
        return { success: false, reason: 'Invalid hours: ' + vRow.hours };
      }
      // 業務NO がマスタに存在することを確認
      if (!workTaskNoToId[String(vRow.workTaskNo).trim()]) {
        return { success: false, reason: 'WORK_TASK_NOT_FOUND: ' + vRow.workTaskNo };
      }
    }

    // ── 外部「作業日報」シート取得 ────────────────────────────
    var ss = openMasterSpreadsheet_();
    var sheet = ss.getSheetByName(DAILY_REPORT_SHEET_NAME);
    if (!sheet) {
      throw new Error('DailyReportService.submitDailyReports: Sheet not found: ' + DAILY_REPORT_SHEET_NAME);
    }

    var ids = [];
    // 作業員コードは「4桁数値文字列」運用なのでゼロ落ちを避けるため文字列のまま渡す。
    // さらに、appendRow に "1057" のような数字文字列を渡すと Sheets が自動で
    // 数値型に変換してしまい、既存行（左寄せ＝テキスト）と表示が揃わなくなる。
    // 先頭にアポストロフィを付けることで強制的にテキストとして保存する
    // （セルには「'」は表示されない、Sheets の慣習）。
    var staffCodeRaw = String(staff.staffCode).trim();
    if (!staffCodeRaw) {
      return { success: false, reason: 'STAFF_CODE_NOT_SET' };
    }
    var staffCodeStr = "'" + staffCodeRaw;
    var dept = staff.dept || '';
    // 外部シートの「更新日時」列は Date オブジェクト（既存運用に合わせる）。
    // 内部 DailyReports.dailyReportSubmittedAt は ISO 文字列のまま使用する。
    var submittedAtDate = new Date();
    var submittedAtIso  = submittedAtDate.toISOString();

    // ── 各行 append ─────────────────────────────────────────
    for (var i = 0; i < rows.length; i++) {
      var row = rows[i];
      var jissekiId  = Utilities.getUuid().replace(/-/g, '').substring(0, 8);
      var dateObj    = new Date(row.date + 'T00:00:00');
      var workTaskId = workTaskNoToId[String(row.workTaskNo).trim()];
      var hours      = Number(row.hours);

      // 11 列: 実績ID | フォームID | 日付 | 作業員 | 工番 | 部署 | 業務 | 時間 | 送信履歴 | 備考 | 更新日時
      sheet.appendRow([
        jissekiId,
        '',                          // フォームID: 空
        dateObj,                     // Date オブジェクト（シート側で日付フォーマット）
        staffCodeStr,                // 作業員（文字列のまま append。Sheets が表示型に変換）
        row.kobanCode || '',         // 工番
        dept,                        // 部署
        workTaskId,                  // 業務（8桁hex の業務ＩＤ）
        hours,                       // 時間
        '',                          // 送信履歴: 空（後で人手で「送信済」記入可）
        row.note || '',              // 備考
        submittedAtDate              // 更新日時（Date オブジェクト）
      ]);

      ids.push(jissekiId);
    }

    // ── 内部 DailyReports に提出済みフラグを反映（先頭で取得済みの allReports を再利用）
    rows.forEach(function(row) {
      if (!row.internalReportSeq) return;
      var existing = allReports.find(function(r) {
        return String(r.staffId) === String(staffId) &&
               String(r.seq)     === String(row.internalReportSeq);
      });
      if (existing) {
        updateRow_(SHEET_NAMES.DAILY_REPORTS, existing.id, {
          dailyReportSubmittedAt: submittedAtIso
        });
      }
    });

    return { success: true, ids: ids };

  } finally {
    lock.releaseLock();
  }
}

// ════════════════════════════════════════════════════════════════
// B. 運用ユーティリティ（GAS エディタから手動実行）
// ════════════════════════════════════════════════════════════════

/**
 * 全スタッフの内部 DailyReports.dailyReportSubmittedAt をクリアして
 * 「提出済み」状態を未提出に戻す。テスト用途のワンタイム関数。
 *
 * 使い方: GAS エディタで本関数を選択 → 実行 → ログで件数を確認
 *
 * 注: 外部「作業日報」シートに append された行は削除しない。
 *     必要なら該当行をスプレッドシートで手動削除してください。
 *
 * @returns {{ cleared: number }} クリアした行数
 */
function resetAllDailyReportSubmissionFlags() {
  assertNotMigrated_();
  var rows = listAll(SHEET_NAMES.DAILY_REPORTS);
  var cleared = 0;
  rows.forEach(function(r) {
    if (r.dailyReportSubmittedAt) {
      updateRow_(SHEET_NAMES.DAILY_REPORTS, r.id, { dailyReportSubmittedAt: '' });
      cleared++;
    }
  });
  Logger.log('resetAllDailyReportSubmissionFlags: cleared ' + cleared + ' row(s)');
  return { cleared: cleared };
}
