/* =========================================================
   タスク管理 新デザイン見本 v2 — 作業日報とメールに特化
   すべて見本データ。保存はメモリの中だけ。
   ========================================================= */
(function () {
  'use strict';

  /* ---------- 小道具 ---------- */
  var $ = function (s, r) { return (r || document).querySelector(s); };
  function esc(s) {
    return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) {
      return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c];
    });
  }
  var seq = 100;
  function uid(p) { seq += 1; return (p || 'x') + seq; }
  function nowHM() {
    var d = new Date();
    return String(d.getHours()).padStart(2, '0') + ':' + String(d.getMinutes()).padStart(2, '0');
  }
  function fmtH(n) { return String(Math.round(Number(n) * 10) / 10); }
  function half(n) { return Math.round(Number(n) * 2) / 2; }
  function isPhone() { return document.body.classList.contains('is-phone'); }

  /* ---------- 見本データ ---------- */
  /* 使う人。reportRequired は今の GAS の Staff.reportRequired と同じ意味（false は「メールだけ」で日報なし） */
  var USERS = {
    imaizumi: { sid: 's0', key: 'imaizumi', name: '今泉', dept: '機械設計技術部', email: 'imaizumi@example.co.jp', company: '株式会社ラインワークス', reportRequired: true, kind: '機械設計・日報あり' },
    morishita: { sid: 's7', key: 'morishita', name: '森下', dept: '在庫管理', email: 'morishita@example.co.jp', company: '株式会社ラインワークス', reportRequired: false, kind: '在庫管理・メールだけ' }
  };
  var ME = USERS.imaizumi;
  var TODAY = '2026-12-07';
  var GENERAL = '（一般作業）';
  var KOBAN = [
    { code: 'LW25041', customer: '住友建機㈱', product: '油圧ディスクブレーキ HB6000' },
    { code: 'LW25038', customer: '東和精機㈱', product: '旋回減速機 SR-420' },
    { code: 'LW25052', customer: '北陸油圧工業㈱', product: 'ウインチドラム WD-12' },
    { code: 'LW24117', customer: '丸山産機㈱', product: '走行モーター TM-35 改造' },
    { code: 'LW25060', customer: '三和ブレーキ㈱', product: 'ブレーキ試験台 BT-2' }
  ];
  var GYOMU = [
    { no: '6421', name: '構想設計', dept: '機械設計技術部' },
    { no: '6423', name: '詳細設計', dept: '機械設計技術部' },
    { no: '6425', name: '組立図作成', dept: '機械設計技術部' },
    { no: '6427', name: '部品図作成', dept: '機械設計技術部' },
    { no: '6430', name: '設計変更対応', dept: '機械設計技術部' },
    { no: '6440', name: '打合せ・客先対応', dept: '機械設計技術部' },
    { no: '6450', name: '社内業務（一般）', dept: '機械設計技術部' },
    { no: '7102', name: '盤図作成', dept: '電気設計部' },
    { no: '7105', name: '配線図作成', dept: '電気設計部' },
    { no: '8201', name: '機械加工', dept: '製造部' }
  ];
  function myGyomu() { return GYOMU.filter(function (g) { return g.dept === ME.dept; }); }
  var STAFF = [
    { id: 's0', name: '今泉', email: 'imaizumi@example.co.jp' },
    { id: 's7', name: '森下', email: 'morishita@example.co.jp' },
    { id: 's1', name: '田村', role: '社長', email: 'tamura@example.co.jp' },
    { id: 's2', name: '佐藤', email: 'sato@example.co.jp' },
    { id: 's3', name: '鈴木', email: 'suzuki@example.co.jp' },
    { id: 's4', name: '中村', email: 'nakamura@example.co.jp' },
    { id: 's5', name: '小林', email: 'kobayashi@example.co.jp' },
    { id: 's6', name: '加藤', email: 'kato@example.co.jp' }
  ];
  /* 作業時間の選び方（その日だけ。何日もまたがる期間はない） */
  var DUR_CHIPS = [
    { v: '0.5', label: '0.5時間' }, { v: '1', label: '1時間' }, { v: '2', label: '2時間' }, { v: '3', label: '3時間' },
    { v: 'am', label: '半日（午前）' }, { v: 'pm', label: '半日（午後）' }
  ];
  function accounts() {
    return [{ email: ME.email, label: ME.name + '（個人）' }, { email: 'gijutsu@example.co.jp', label: '技術部 共有' }];
  }
  function others() { return STAFF.filter(function (s) { return s.id !== ME.sid; }); }

  /* ---------- 会社カレンダー ---------- */
  var CAL_BASE = { '2026-11-23': '祝日' };
  var SCEN = {
    a: { '2026-12-05': '出勤土曜' },
    b: { '2026-12-05': '休日' },
    c: { '2026-12-05': '休日', '2026-12-04': '祝日' }
  };
  var DOW = '日月火水木金土';
  function pd(s) { var p = s.split('-').map(Number); return new Date(p[0], p[1] - 1, p[2]); }
  function ymd(d) {
    return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0');
  }
  function addDays(s, n) { var d = pd(s); d.setDate(d.getDate() + n); return ymd(d); }
  function md(s) { var d = pd(s); return (d.getMonth() + 1) + '/' + d.getDate(); }
  function dow(s) { return DOW[pd(s).getDay()]; }
  function mdw(s) { return md(s) + ' (' + dow(s) + ')'; }
  function dayType(s) {
    var sc = SCEN[S.debug.scen] || SCEN.a;
    if (sc[s]) return sc[s];
    if (CAL_BASE[s]) return CAL_BASE[s];
    var w = pd(s).getDay();
    return (w === 0 || w === 6) ? '休日' : '出勤';
  }
  function isWork(s) { var t = dayType(s); return t === '出勤' || t === '出勤土曜'; }
  function prevWork(from) { var d = addDays(from, -1); for (var i = 0; i < 30 && !isWork(d); i++) d = addDays(d, -1); return d; }
  function prevDay() { return prevWork(TODAY); }

  /* ---------- これまでの記録（見本の過去データ） ----------
     1 行 = [工番, 業務NO, 予定（時間 または 'am' / 'pm'）, 実績時間, 作業内容, 継続なら 1]
     その日の「本日の作業内容」は予定、次の出勤日の「前日の報告」は実績として使う。 */
  var LOG_IMAIZUMI = {
    '2026-11-20': [['LW24117', '6427', 4, 4.5, '走行モーター 部品図（ハウジング）', 1], ['LW25041', '6421', 3, 3, 'ブレーキ 構想レビュー指摘の整理', 0], [GENERAL, '6450', 1, 0.5, '図面管理システムへの登録', 0]],
    '2026-11-24': [['LW24117', '6427', 'am', 4, '走行モーター 部品図（カバー・シャフト）', 1], ['LW25041', '6423', 3, 3.5, 'キャリパー部 詳細設計の着手', 1], [GENERAL, '6440', 1, 1, '週次の設計打合せ', 0]],
    '2026-11-25': [['LW24117', '6427', 3, 3, '走行モーター 部品図の仕上げ', 0], ['LW25041', '6423', 'pm', 4, 'ピストン・シール周りの詳細設計', 1], [GENERAL, '6450', 0.5, 1, '購入部品の手配依頼', 0]],
    '2026-11-26': [['LW25041', '6423', 'am', 4, 'キャリパー部 ボルト締結の検討', 1], ['LW25041', '6423', 2, 2.5, 'キャリパー部 詳細設計', 1], ['LW25038', '6440', 2, 1.5, '旋回減速機 客先打合せの準備', 0]],
    '2026-11-27': [['LW25038', '6440', 3, 3, '旋回減速機 客先打合せ（Web）と議事録', 0], ['LW25041', '6423', 'pm', 4.5, 'キャリパー部 詳細設計', 1]],
    '2026-11-30': [['LW25052', '6421', 'am', 4, 'ウインチドラム 構想設計の着手', 1], ['LW25041', '6423', 3, 3, 'キャリパー部 強度計算の準備', 1], [GENERAL, '6440', 1, 1, '週次の設計打合せ', 0]],
    '2026-12-01': [['LW25052', '6421', 'am', 4, 'ウインチドラム 構想図', 1], ['LW25038', '6425', 3, 3.5, '旋回減速機 組立図の修正', 1], [GENERAL, '6450', 0.5, 0.5, '安全衛生委員会', 0]],
    '2026-12-02': [['LW25052', '6421', 3, 3.5, 'ウインチドラム 構想図のまとめ', 0], ['LW25038', '6425', 'pm', 4.5, '旋回減速機 組立図の修正', 1]],
    '2026-12-03': [['LW25038', '6430', 3, 3, '減速機ケース 設計変更の検討', 1], ['LW25041', '6423', 3, 4, 'キャリパー部 強度計算', 1], [GENERAL, '6440', 1, 1, 'DR の事前打合せ', 0]],
    '2026-12-04': [['LW25041', '6423', 'am', 4, 'キャリパー部 強度計算', 1], ['LW25041', '6423', 2, 2, 'キャリパー部 計算書のまとめ', 1], ['LW25060', '6440', 2, 2, '試験台 仕様の確認', 0]],
    '2026-12-05': [['LW25041', '6423', 'am', 4, 'キャリパー部の強度計算', 1], ['LW25038', '6430', 3, 2.5, '減速機ケースの設計変更・図面修正', 0], [GENERAL, '6440', 1, 0.5, '週次の設計打合せ', 0]]
  };
  var SUBMIT_IMAIZUMI = {
    '2026-11-24': '08:35', '2026-11-25': '08:41', '2026-11-27': '08:30', '2026-11-30': '09:02',
    '2026-12-01': '08:38', '2026-12-02': '08:44', '2026-12-03': '08:33', '2026-12-04': '08:51', '2026-12-05': '08:40'
  };
  var MAIL_IMAIZUMI = {
    '2026-11-24': [{ at: '08:42', mode: 'send', status: 'sent' }],
    '2026-11-25': [{ at: '08:47', mode: 'send', status: 'sent' }],
    '2026-11-26': [{ at: '08:52', mode: 'draft', status: 'drafted' }],
    '2026-11-27': [{ at: '08:36', mode: 'send', status: 'sent' }],
    '2026-12-01': [{ at: '08:45', mode: 'send', status: 'sent' }],
    '2026-12-02': [{ at: '08:49', mode: 'send', status: 'failed' }, { at: '08:55', mode: 'send', status: 'sent' }],
    '2026-12-03': [{ at: '08:39', mode: 'send', status: 'sent' }],
    '2026-12-04': [{ at: '08:58', mode: 'draft', status: 'drafted' }],
    '2026-12-05': [{ at: '08:46', mode: 'send', status: 'sent' }]
  };
  /* 在庫管理（メールだけ）の見本。業務NOはなく、時間が空の行もある */
  var LOG_MORISHITA = {
    '2026-11-20': [['', '', 3, 3, '部品の入出庫処理', 0], [GENERAL, '', 'pm', null, '月末棚卸しの準備（棚札の印刷）', 1], ['LW25041', '', 1, 1, '購入部品の受入れ確認', 0]],
    '2026-11-24': [['', '', 'am', 4, '月末棚卸しの準備（棚札の貼り付け）', 1], ['', '', 2, null, '部品の入出庫処理', 0], ['LW24117', '', 1, 1, '改造用部品の出庫', 0]],
    '2026-11-25': [['', '', 3, 3, '発注点の見直し（消耗品）', 1], ['', '', 3, null, '部品の入出庫処理', 0]],
    '2026-11-26': [['', '', 'am', 4, '発注点の見直し（油圧部品）', 0], ['LW25038', '', 2, 2, '旋回減速機 購入部品の検収', 0], [GENERAL, '', 1, null, '在庫表の更新', 0]],
    '2026-11-27': [['', '', 'pm', 4, '月末棚卸し（第 1 倉庫）', 1], ['', '', 2, null, '部品の入出庫処理', 0]],
    '2026-11-30': [['', '', 'am', 4.5, '月末棚卸し（第 2 倉庫）', 0], ['', '', 1, null, '棚卸し差異の確認', 1]],
    '2026-12-01': [['', '', 3, 3, '棚卸し差異の調査と報告', 0], ['LW25052', '', 2, 2, 'ウインチドラム用 鋼材の手配', 0], ['', '', 2, null, '部品の入出庫処理', 0]],
    '2026-12-02': [['', '', 'am', 4, '不動在庫のリスト作成', 1], ['', '', 2, null, '部品の入出庫処理', 0]],
    '2026-12-03': [['', '', 3, 3, '不動在庫のリスト作成', 0], ['LW25041', '', 2, 1.5, 'ブレーキ部品の出庫準備', 0], [GENERAL, '', 2, null, '部品の入出庫処理', 0]],
    '2026-12-04': [['', '', 'am', 4, '発注点の見直し（電気部品）', 1], ['', '', 2, null, '部品の入出庫処理', 0]],
    '2026-12-05': [['', '', 3, 3, '発注点の見直し（電気部品）', 1], ['LW25060', '', 1, null, '試験台用 計測機器の貸出し手続き', 0], ['', '', 2, null, '部品の入出庫処理', 0]]
  };
  var MAIL_MORISHITA = {
    '2026-11-24': [{ at: '08:31', mode: 'send', status: 'sent' }],
    '2026-11-25': [{ at: '08:29', mode: 'send', status: 'sent' }],
    '2026-11-26': [{ at: '08:40', mode: 'send', status: 'sent' }],
    '2026-11-27': [{ at: '08:33', mode: 'draft', status: 'drafted' }],
    '2026-11-30': [{ at: '08:35', mode: 'send', status: 'sent' }],
    '2026-12-01': [{ at: '08:44', mode: 'send', status: 'failed' }, { at: '08:50', mode: 'send', status: 'sent' }],
    '2026-12-03': [{ at: '08:30', mode: 'send', status: 'sent' }],
    '2026-12-04': [{ at: '08:37', mode: 'send', status: 'sent' }],
    '2026-12-05': [{ at: '08:32', mode: 'send', status: 'sent' }]
  };
  var LOG = LOG_IMAIZUMI, SUBMIT_AT = SUBMIT_IMAIZUMI, MAIL_LOG = MAIL_IMAIZUMI;
  function setUser(key) {
    ME = USERS[key] || USERS.imaizumi;
    LOG = ME.key === 'morishita' ? LOG_MORISHITA : LOG_IMAIZUMI;
    SUBMIT_AT = ME.reportRequired ? SUBMIT_IMAIZUMI : {};
    MAIL_LOG = ME.key === 'morishita' ? MAIL_MORISHITA : MAIL_IMAIZUMI;
    var wt = document.getElementById('winTitle'); if (wt) wt.textContent = 'タスク管理 — ' + ME.name;
  }
  function planOf(row) {
    var p = row[2];
    return { koban: row[0], detail: row[4], hours: (p === 'am' || p === 'pm') ? 4 : p, half: (p === 'am' || p === 'pm') ? p : null };
  }
  function actualOf(row) { return { koban: row[0], gyomu: row[1], hours: row[3], detail: row[4], cont: !!row[5] }; }
  function record(d) {
    if (!isWork(d)) return { off: true, type: dayType(d) };
    var p = prevWork(d);
    return {
      today: (LOG[d] || []).map(planOf),
      prevDate: p,
      prev: (LOG[p] || []).map(actualOf),
      submittedAt: SUBMIT_AT[d] || null,
      mails: MAIL_LOG[d] || [],
      n: others().length
    };
  }
  function seedPrev(d) {
    return (LOG[d] || []).map(function (row) { var a = actualOf(row); a.id = uid('r'); a.locked = false; return a; });
  }

  /* ---------- 工番・時間 ---------- */
  function kobanInfo(code) {
    if (!code || code === GENERAL) return null;
    for (var i = 0; i < KOBAN.length; i++) if (KOBAN[i].code === code) return KOBAN[i];
    return null;
  }
  function normKoban(raw) {
    var v = String(raw || '').trim();
    if (!v || v === GENERAL) return GENERAL;
    return v.split(/\s+/)[0].toUpperCase();
  }
  function kobanParts(code) {
    if (!code || code === GENERAL) return [];
    var k = kobanInfo(code);
    return k ? [k.code, k.customer, k.product] : [code];
  }
  function kobanHint(code) {
    var c = normKoban(code);
    if (c === GENERAL) return '工番のない作業として扱います';
    var k = kobanInfo(c);
    return k ? k.customer + '　' + k.product : '工番マスタに見つかりません（このまま保存できます）';
  }
  function gyomuLabel(no) {
    for (var i = 0; i < GYOMU.length; i++) if (GYOMU[i].no === no) return GYOMU[i].no + ' ' + GYOMU[i].name;
    return '';
  }
  function durLabel(it) {
    if (it.half === 'am') return '半日（午前）';
    if (it.half === 'pm') return '半日（午後）';
    return fmtH(it.hours) + '時間';
  }
  function chipChecked(d, v) {
    if (v === 'am' || v === 'pm') return d.half === v;
    return !d.half && Number(d.hours) === Number(v);
  }

  /* ---------- 状態 ---------- */
  var S;
  function initState(keepDebug) {
    var debug = keepDebug && S ? S.debug : { user: 'imaizumi', scen: 'a', submitFail: false, mailFail: false, serverNG: false, outlookNG: false };
    setUser(debug.user);
    var items = ME.reportRequired ? [
      { id: 't1', koban: 'LW25041', detail: 'キャリパー部の強度計算（計算書の仕上げ）', hours: 3, half: null },
      { id: 't2', koban: 'LW25038', detail: '減速機ケース 設計変更図の出図準備', hours: 4, half: 'pm' },
      { id: 't3', koban: GENERAL, detail: '設計審査（DR）資料の準備', hours: 1, half: null }
    ] : [
      { id: 't1', koban: '', detail: '発注点の見直し（電気部品）のまとめ', hours: 4, half: 'am' },
      { id: 't2', koban: '', detail: '部品の入出庫処理', hours: 2, half: null },
      { id: 't3', koban: 'LW25041', detail: 'ブレーキ部品の出庫', hours: 1, half: null }
    ];
    S = {
      debug: debug, view: 'today', histDate: null, histMailOpen: false,
      items: items,
      prev: [],
      recipients: others().map(function (s) { return s.id; }),
      mailMode: 'draft', mailQueue: [],
      submittedAt: null,
      edit: null, sheet: null, confirm: null, menu: false, reg: null, toast: null,
      lastSaved: '08:52', dirty: false, focus: null
    };
    S.prev = seedPrev(prevDay());
  }
  function findById(arr, id) { for (var i = 0; i < arr.length; i++) if (arr[i].id === id) return arr[i]; return null; }
  function removeById(arr, id) { for (var i = 0; i < arr.length; i++) if (arr[i].id === id) { arr.splice(i, 1); return; } }

  function saved() {
    S.dirty = true;
    if (!S.debug.serverNG) { S.lastSaved = nowHM(); S.dirty = false; }
  }
  var toastTimer = null;
  function toast(msg) {
    S.toast = msg;
    var a = $('#announcer'); if (a) a.textContent = msg;
    clearTimeout(toastTimer);
    toastTimer = setTimeout(function () { S.toast = null; render(); }, 2800);
  }

  /* ---------- 印・絵 ---------- */
  var LW_LOGO = '<span class="lw-logo" aria-label="LINEWORKS">LINEWORKS<i></i></span>';
  var EMPTY_ART = '<svg viewBox="0 0 120 80" aria-hidden="true">' +
    '<rect x="38" y="10" width="44" height="60" rx="4" fill="#fff" stroke="#cdd4de" stroke-width="1.5"/>' +
    '<rect x="50" y="6" width="20" height="8" rx="2" fill="#dbe6f5" stroke="#1556b0" stroke-width="1.2"/>' +
    '<rect x="46" y="26" width="28" height="3" rx="1.5" fill="#1556b0"/><rect x="46" y="35" width="22" height="3" rx="1.5" fill="#cdd4de"/>' +
    '<rect x="46" y="44" width="25" height="3" rx="1.5" fill="#cdd4de"/><rect x="46" y="58" width="10" height="3" fill="#e2382f"/></svg>';

  function ic(d) { return '<svg class="ico" viewBox="0 0 16 16" aria-hidden="true">' + d + '</svg>'; }
  var I = {
    plus: ic('<path d="M8 3v10M3 8h10"/>'),
    trash: ic('<path d="M3 4.5h10M6.5 4.5V3h3v1.5M4.5 4.5l.6 8.5h5.8l.6-8.5"/>'),
    toPrev: ic('<path d="M7 4L3 8l4 4M3 8h7a3 3 0 0 1 3 3"/>'),
    toToday: ic('<path d="M9 4l4 4-4 4M13 8H6a3 3 0 0 0-3 3"/>'),
    more: ic('<circle cx="3.5" cy="8" r=".6"/><circle cx="8" cy="8" r=".6"/><circle cx="12.5" cy="8" r=".6"/>'),
    x: ic('<path d="M4 4l8 8M12 4l-8 8"/>'),
    spark: ic('<path d="M8 2l1.4 3.6L13 7l-3.6 1.4L8 12l-1.4-3.6L3 7l3.6-1.4z"/>'),
    mail: ic('<rect x="2" y="3.5" width="12" height="9" rx="1.5"/><path d="M2.5 4.5 8 9l5.5-4.5"/>'),
    send: ic('<path d="M2.5 8 13.5 3l-3 10-2.5-4z M8 9l5.5-6"/>'),
    check: ic('<path d="M3 8.5l3 3 7-7"/>'),
    lock: ic('<rect x="3.5" y="7" width="9" height="6.5" rx="1"/><path d="M5.5 7V5a2.5 2.5 0 0 1 5 0v2"/>'),
    warn: ic('<path d="M8 2.5 14 13H2z M8 6.5v3M8 11.2v.1"/>'),
    left: ic('<path d="M10 3.5 5.5 8l4.5 4.5"/>'),
    right: ic('<path d="M6 3.5 10.5 8 6 12.5"/>'),
    key: ic('<circle cx="5.5" cy="10.5" r="2.5"/><path d="M7.3 8.7 13 3M11 5l1.5 1.5"/>'),
    sliders: ic('<path d="M3 4h10M3 8h10M3 12h10"/><circle cx="6" cy="4" r="1.3"/><circle cx="10" cy="8" r="1.3"/><circle cx="5" cy="12" r="1.3"/>'),
    reset: ic('<path d="M3 8a5 5 0 1 0 1.5-3.5M3 3v2.5h2.5"/>'),
    retry: ic('<path d="M13 8a5 5 0 1 1-1.5-3.5M13 3v2.5h-2.5"/>')
  };

  /* ---------- 描画 ---------- */
  var appEl, winEl;

  function render() {
    var main = S.view === 'history' ? renderHistory() : renderToday() + renderPrev();
    var html = renderHeader() + renderTabs() +
      '<div class="scroll" id="scroll">' + main + '</div>' +
      (S.view === 'today' ? renderActions() : '') + renderStatus() +
      renderSheet() + renderConfirm() + renderReg() +
      (S.toast ? '<div class="toast" role="status">' + I.check + '<span>' + esc(S.toast) + '</span></div>' : '') +
      '<datalist id="dl-koban"><option value="' + GENERAL + '">工番なし</option>' +
      KOBAN.map(function (k) { return '<option value="' + k.code + '">' + esc(k.customer + ' ' + k.product) + '</option>'; }).join('') +
      '</datalist>';
    var sc = $('#scroll', appEl); var top = sc ? sc.scrollTop : 0;
    var shBd = $('.sheet-bd', appEl); var shTop = shBd ? shBd.scrollTop : 0;
    appEl.innerHTML = html;
    sc = $('#scroll', appEl); if (sc) sc.scrollTop = S.resetScroll ? 0 : top;
    S.resetScroll = false;
    shBd = $('.sheet-bd', appEl); if (shBd) shBd.scrollTop = shTop;
    if (S.focus) {
      var f = $(S.focus, appEl);
      if (f) { f.focus(); if (f.tagName === 'INPUT' && f.type === 'text') { try { f.setSelectionRange(f.value.length, f.value.length); } catch (e) { /* noop */ } } }
      S.focus = null;
    }
  }

  function renderHeader() {
    var menu = S.menu ? (
      '<ul class="menu" role="menu" aria-label="メニュー">' +
      '<li role="none"><button role="menuitem" data-act="open-reg">' + I.key + '<span>この PC の登録<small>初めて使うときの画面を見る</small></span></button></li>' +
      '<li role="none"><button role="menuitem" data-act="open-debug">' + I.sliders + '<span>見本の操作<small>失敗や接続切れを試す（見本だけ）</small></span></button></li>' +
      '<li role="none"><button role="menuitem" data-act="reset">' + I.reset + '<span>見本を最初に戻す</span></button></li>' +
      '</ul>') : '';
    return '<header class="hd">' +
      '<div class="brand">' + LW_LOGO + '<span class="lw-divider"></span><span class="brand-name">タスク管理</span></div>' +
      '<div class="hd-sp"></div>' +
      '<span class="who-name" title="' + esc(ME.dept) + '">' + esc(ME.name) + '<small>さん</small></span>' +
      '<button class="icon-btn" data-act="menu" aria-haspopup="menu" aria-expanded="' + S.menu + '" aria-label="メニュー" id="menuBtn">' + I.more + '</button>' +
      menu + '</header>';
  }
  function renderTabs() {
    return '<div class="tabs" role="tablist" aria-label="表示の切り替え">' +
      '<button class="tab" role="tab" data-act="view" data-v="today" aria-selected="' + (S.view === 'today') + '" id="tab-today">今日<span class="tab-date">' + mdw(TODAY) + '</span></button>' +
      '<button class="tab" role="tab" data-act="view" data-v="history" aria-selected="' + (S.view === 'history') + '" id="tab-history">これまでの記録</button></div>';
  }

  function kobanLine(code) {
    if (!code || code === GENERAL) return '<div class="item-koban"><span class="is-general">' + GENERAL + '</span></div>';
    var k = kobanInfo(code);
    return '<div class="item-koban"><code>' + esc(code) + '</code><span>' + (k ? esc(k.customer + ' ' + k.product) : '工番マスタ外') + '</span></div>';
  }
  function emptyState(text, small) {
    return '<div class="empty' + (small ? ' is-small' : '') + '">' + EMPTY_ART + '<p>' + esc(text) + '</p></div>';
  }

  /* 本日の作業内容 */
  function renderToday() {
    var ed = S.edit && S.edit.list === 'today' ? S.edit : null;
    var rows = '';
    if (ed && ed.id === 'new') rows += editorToday(ed);
    S.items.forEach(function (it, i) { rows += (ed && ed.id === it.id) ? editorToday(ed) : itemToday(it, i); });
    var body = rows ? '<ol class="list">' + rows + '</ol>' : emptyState('本日の作業はまだありません。「追加」から入れてください。');
    return '<section class="sec" aria-labelledby="h-today"><div class="sec-hd">' +
      '<h2 class="sec-title" id="h-today">本日の作業内容</h2><span class="sec-sp"></span>' +
      '<button class="btn btn-ghost btn-sm" data-act="add-today">' + I.plus + '追加</button></div>' + body + '</section>';
  }
  function itemToday(it, i) {
    return '<li class="item">' +
      '<div class="item-num">' + (i + 1) + '</div>' +
      '<div class="item-main" role="button" tabindex="0" data-act="edit-today" data-id="' + it.id + '" aria-label="' + (i + 1) + ' 行目を直す">' + kobanLine(it.koban) +
      '<p class="item-detail">' + esc(it.detail) + '</p>' +
      '<div class="item-meta"><span class="tag tag-hours">' + esc(durLabel(it)) + '</span></div></div>' +
      '<div class="item-acts"><button class="icon-btn" data-act="copy-to-prev" data-id="' + it.id + '" aria-label="前日の報告へコピー" title="前日の報告へコピー">' + I.toPrev + '</button></div></li>';
  }
  function durField(d) {
    var chips = DUR_CHIPS.map(function (c) {
      return '<button type="button" class="chip" role="radio" aria-checked="' + chipChecked(d, c.v) + '" data-act="pick-dur" data-v="' + c.v + '">' + c.label + '</button>';
    }).join('');
    return '<div class="f-row"><span class="f-label" id="lbl-dur">予定時間</span><div style="display:grid;gap:6px">' +
      '<div class="chips" role="radiogroup" aria-labelledby="lbl-dur">' + chips + '</div>' +
      '<div class="stepper"><button type="button" class="icon-btn" data-act="hours-step" data-v="-0.5" aria-label="0.5 時間へらす">−</button>' +
      '<input id="ed-hours" class="inp" type="number" min="0.5" max="12" step="0.5" data-f="hours" value="' + esc(d.hours) + '" aria-label="予定時間（0.5 刻み）">' +
      '<button type="button" class="icon-btn" data-act="hours-step" data-v="0.5" aria-label="0.5 時間ふやす">＋</button><span class="stepper-unit">時間（0.5 刻みで自由に）</span></div></div></div>';
  }
  function editorToday(ed) {
    var d = ed.draft;
    var len = (d.detail || '').length;
    return '<li class="editor" data-editor="today" aria-label="本日の作業の入力">' +
      '<div class="f-row"><label for="ed-koban">工番</label><input id="ed-koban" class="inp is-code" list="dl-koban" data-f="koban" value="' + esc(d.koban) + '" placeholder="LW25041 または （一般作業）" autocomplete="off">' +
      '<span class="f-hint" data-hint="koban">' + esc(kobanHint(d.koban)) + '</span></div>' +
      durField(d) +
      '<div class="f-row"><label for="ed-detail">作業内容</label><div class="ta-wrap"><textarea id="ed-detail" class="ta" data-f="detail" maxlength="500" rows="3" placeholder="何をするか">' + esc(d.detail) + '</textarea>' +
      '<span class="count" data-count>' + len + ' / 500</span></div></div>' +
      (ed.err ? '<p class="ed-err" role="alert">' + esc(ed.err) + '</p>' : '') +
      '<div class="ed-ft"><span class="kbd">Enter で保存・Esc で取り消し（改行は Shift+Enter）</span>' +
      (ed.id !== 'new' ? '<button class="btn btn-danger btn-sm" data-act="del-today" data-id="' + ed.id + '">' + I.trash + '削除</button>' : '') +
      '<button class="btn btn-ghost btn-sm" data-act="cancel-edit">取り消し</button>' +
      '<button class="btn btn-primary btn-sm" data-act="save-edit">保存</button></div></li>';
  }

  /* 前日の報告 */
  function sumHours(rows) { return rows.reduce(function (a, r) { return a + (Number(r.hours) || 0); }, 0); }
  function hoursMeter(total) {
    var pct = Math.min(100, total / 8 * 100);
    return '<div class="hours ' + (total < 8 ? 'is-short' : 'is-full') + '" role="img" aria-label="合計 ' + fmtH(total) + ' 時間（目安 8 時間）">' +
      '<span class="hours-bar"><i style="width:' + pct + '%"></i></span>' +
      '<span class="hours-num"><b>' + fmtH(total) + '</b>/ 8 時間</span></div>';
  }
  function skippedLabel(pdy, to) {
    var out = []; var d = addDays(pdy, 1);
    while (d < to) { if (pd(d).getDay() !== 0) out.push(md(d) + ' ' + dayType(d)); d = addDays(d, 1); }
    return out.length ? out.join('・') + 'を除く' : '';
  }
  function renderPrev() {
    var pdy = prevDay(); var t = dayType(pdy);
    var ed = S.edit && S.edit.list === 'prev' ? S.edit : null;
    var rows = '';
    if (ed && ed.id === 'new') rows += editorPrev(ed);
    S.prev.forEach(function (r, i) { rows += (ed && ed.id === r.id) ? editorPrev(ed) : itemPrev(r, i); });
    var body = rows ? '<ol class="list">' + rows + '</ol>' : emptyState(mdw(pdy) + ' の報告はまだありません。', true);
    var skip = skippedLabel(pdy, TODAY);
    return '<section class="sec" aria-labelledby="h-prev"><div class="sec-hd">' +
      '<h2 class="sec-title" id="h-prev">前日の報告</h2><span class="sec-date">' + mdw(pdy) + '</span>' +
      (t === '出勤土曜' ? '<span class="badge">出勤土曜</span>' : '') +
      (skip ? '<span class="badge is-cal" title="会社カレンダーの休日・祝日は前日に数えません">' + skip + '</span>' : '') +
      '<span class="sec-sp"></span>' + (ME.reportRequired ? hoursMeter(sumHours(S.prev)) : '') +
      '<button class="btn btn-ghost btn-sm" data-act="add-prev">' + I.plus + '追加</button></div>' + body + '</section>';
  }
  function stMark(cont, asButton, id, disabled) {
    var inner = '<i class="st-mark"></i>' + (cont ? '継続' : '完了');
    if (!asButton) return '<span class="st ' + (cont ? 'is-cont' : 'is-done') + '">' + inner + '</span>';
    return '<button class="st ' + (cont ? 'is-cont' : 'is-done') + '" data-act="toggle-cont" data-id="' + id + '" aria-pressed="' + !cont + '"' + (disabled ? ' disabled' : '') +
      ' title="押すと 継続 / 完了 を切り替えます">' + inner + '</button>';
  }
  function itemPrev(r, i) {
    var main = r.locked
      ? '<div class="item-main">'
      : '<div class="item-main" role="button" tabindex="0" data-act="edit-prev" data-id="' + r.id + '" aria-label="' + (i + 1) + ' 行目を直す">';
    return '<li class="item' + (r.locked ? ' is-locked' : '') + '">' +
      '<div class="item-num">' + (i + 1) + '</div>' + main + kobanLine(r.koban) +
      '<p class="item-detail">' + esc(r.detail) + '</p>' +
      '<div class="item-meta">' + stMark(r.cont, !r.locked, r.id, false) + hoursTag(r.hours) +
      (!ME.reportRequired ? '' : r.gyomu ? '<span class="tag">' + esc(gyomuLabel(r.gyomu)) + '</span>' : '<span class="badge is-ng">業務が未選択</span>') +
      (r.locked ? '<span class="badge is-ok">' + I.lock + '提出済 <code>' + esc(r.submittedAt) + '</code></span>' : '') +
      '</div></div>' +
      '<div class="item-acts"><button class="icon-btn" data-act="copy-to-today" data-id="' + r.id + '" aria-label="本日の作業へコピー" title="本日の作業へコピー">' + I.toToday + '</button></div></li>';
  }
  function hoursTag(h) { return Number(h) > 0 ? '<span class="tag tag-hours">' + fmtH(h) + '時間</span>' : ''; }
  function editorPrev(ed) {
    var d = ed.draft;
    var opts = '<option value="">選んでください</option>' + myGyomu().map(function (g) {
      return '<option value="' + g.no + '"' + (d.gyomu === g.no ? ' selected' : '') + '>' + g.no + ' ' + esc(g.name) + '</option>';
    }).join('');
    var len = (d.detail || '').length;
    return '<li class="editor" data-editor="prev" aria-label="前日の報告の入力">' +
      '<div class="f-row"><span class="f-label" id="lbl-cont">状態</span><div class="seg" role="radiogroup" aria-labelledby="lbl-cont">' +
      '<button type="button" role="radio" aria-checked="' + d.cont + '" data-act="pick-cont" data-v="1">継続</button>' +
      '<button type="button" role="radio" aria-checked="' + !d.cont + '" data-act="pick-cont" data-v="0">完了</button></div></div>' +
      '<div class="f-row"><label for="ed-koban">工番</label><input id="ed-koban" class="inp is-code" list="dl-koban" data-f="koban" value="' + esc(d.koban) + '" autocomplete="off">' +
      '<span class="f-hint" data-hint="koban">' + esc(kobanHint(d.koban)) + '</span></div>' +
      (ME.reportRequired ? '<div class="f-row"><label for="ed-gyomu">業務</label><select id="ed-gyomu" class="sel" data-f="gyomu">' + opts + '</select>' +
      '<span class="f-hint">' + esc(ME.dept) + 'の業務だけを出しています</span></div>' : '') +
      '<div class="f-row"><label for="ed-hours">時間</label><div class="stepper">' +
      '<button type="button" class="icon-btn" data-act="hours-step" data-v="-0.5" aria-label="0.5 時間へらす">−</button>' +
      '<input id="ed-hours" class="inp" type="number" min="0.5" max="24" step="0.5" data-f="hours" value="' + esc(d.hours) + '">' +
      '<button type="button" class="icon-btn" data-act="hours-step" data-v="0.5" aria-label="0.5 時間ふやす">＋</button><span class="stepper-unit">時間（0.5 刻み）</span></div>' +
      (ME.reportRequired ? '' : '<span class="f-hint">空のままでもかまいません（メールに時間を書きません）</span>') + '</div>' +
      '<div class="f-row"><label for="ed-detail">作業内容</label><div class="ta-wrap"><textarea id="ed-detail" class="ta" data-f="detail" maxlength="500" rows="2">' + esc(d.detail) + '</textarea>' +
      '<span class="count" data-count>' + len + ' / 500</span></div></div>' +
      (ed.err ? '<p class="ed-err" role="alert">' + esc(ed.err) + '</p>' : '') +
      '<div class="ed-ft"><span class="kbd">Enter で保存・Esc で取り消し</span>' +
      (ed.id !== 'new' ? '<button class="btn btn-danger btn-sm" data-act="del-prev" data-id="' + ed.id + '">' + I.trash + '削除</button>' : '') +
      '<button class="btn btn-ghost btn-sm" data-act="cancel-edit">取り消し</button>' +
      '<button class="btn btn-primary btn-sm" data-act="save-edit">保存</button></div></li>';
  }

  /* これまでの記録（見るだけ。行を本日にコピーすることだけできる） */
  function histDays() { var out = []; for (var i = 14; i >= 1; i--) out.push(addDays(TODAY, -i)); return out; }
  function histStep(dir) {
    var days = histDays(); var i = days.indexOf(S.histDate) + dir;
    while (i >= 0 && i < days.length && !isWork(days[i])) i += dir;
    return (i >= 0 && i < days.length) ? days[i] : null;
  }
  function renderHistory() {
    var days = histDays();
    if (!S.histDate || !isWork(S.histDate) || days.indexOf(S.histDate) < 0) S.histDate = prevDay();
    var D = S.histDate; var rec = record(D);
    var before = histStep(-1), after = histStep(1);
    var strip = days.map(function (d) {
      var t = dayType(d); var w = isWork(d);
      var cls = 'day' + (ME.reportRequired && w && !SUBMIT_AT[d] ? ' is-unsub' : '') + (t === '祝日' ? ' is-hol' : '');
      var lab = w ? (ME.reportRequired ? (SUBMIT_AT[d] ? '日報 提出済' : '日報 未提出') : '出勤日') : t;
      return '<button class="' + cls + '" data-act="hist-pick" data-v="' + d + '" aria-pressed="' + (d === D) + '"' + (w ? '' : ' disabled') +
        ' aria-label="' + mdw(d) + ' ' + lab + '" title="' + mdw(d) + ' ' + lab + '"><b>' + pd(d).getDate() + '</b>' + dow(d) + '<i></i></button>';
    }).join('');
    var nav = '<section class="sec" aria-label="日付を選ぶ"><div class="hist-nav">' +
      '<button class="icon-btn" data-act="hist-step" data-v="-1" aria-label="前の出勤日"' + (before ? '' : ' disabled') + '>' + I.left + '</button>' +
      '<span class="hist-date" aria-live="polite">' + mdw(D) + '</span>' +
      '<button class="icon-btn" data-act="hist-step" data-v="1" aria-label="次の出勤日"' + (after ? '' : ' disabled') + '>' + I.right + '</button>' +
      (dayType(D) === '出勤土曜' ? '<span class="badge">出勤土曜</span>' : '') +
      '<span class="sec-sp"></span><span class="badge is-cal">見るだけ</span></div>' +
      '<div class="days' + (ME.reportRequired ? '' : ' no-dots') + '">' + strip + '</div>' +
      '<div class="legend">' + (ME.reportRequired ? '<span><i style="background:var(--ok)"></i>日報 提出済</span><span><i style="background:var(--warm)"></i>日報 未提出</span>' : '') + '<span><i style="background:var(--off-bg);border:1px solid var(--line-2)"></i>休日・祝日</span></div></section>';

    var todayList = rec.today.length ? '<ol class="list">' + rec.today.map(function (it, i) {
      return '<li class="item"><div class="item-num">' + (i + 1) + '</div><div class="item-main">' + kobanLine(it.koban) +
        '<p class="item-detail">' + esc(it.detail) + '</p><div class="item-meta"><span class="tag tag-hours">' + esc(durLabel(it)) + '</span></div></div>' +
        '<div class="item-acts">' + copyBtn('today', i) + '</div></li>';
    }).join('') + '</ol>' : emptyState('この日の作業内容はありません。', true);
    var secToday = '<section class="sec" aria-labelledby="h-h-today"><div class="sec-hd"><h2 class="sec-title" id="h-h-today">この日の作業内容</h2>' +
      '<span class="sec-date">' + mdw(D) + '</span></div>' + todayList + '</section>';

    var prevList = rec.prev.length ? '<ol class="list">' + rec.prev.map(function (r, i) {
      return '<li class="item"><div class="item-num">' + (i + 1) + '</div><div class="item-main">' + kobanLine(r.koban) +
        '<p class="item-detail">' + esc(r.detail) + '</p><div class="item-meta">' + stMark(r.cont, false) + hoursTag(r.hours) +
        (ME.reportRequired ? '<span class="tag">' + esc(gyomuLabel(r.gyomu)) + '</span>' : '') + '</div></div>' +
        '<div class="item-acts">' + copyBtn('prev', i) + '</div></li>';
    }).join('') + '</ol>' : emptyState('この日の報告はありません。', true);
    var subBadge = !ME.reportRequired ? '' : rec.submittedAt
      ? '<span class="badge is-ok">' + I.lock + '提出済 <code>' + rec.submittedAt + '</code></span>'
      : '<span class="badge is-warn">' + I.warn + '未提出</span>';
    var secPrev = '<section class="sec" aria-labelledby="h-h-prev"><div class="sec-hd"><h2 class="sec-title" id="h-h-prev">前日の報告</h2>' +
      '<span class="sec-date">' + mdw(rec.prevDate) + ' 分</span>' + subBadge + '<span class="sec-sp"></span>' + (ME.reportRequired ? hoursMeter(sumHours(rec.prev)) : '') + '</div>' + prevList + '</section>';

    var last = rec.mails.length ? rec.mails[rec.mails.length - 1] : null;
    var mailBadge = last
      ? '<span class="badge ' + (last.status === 'failed' ? 'is-ng' : 'is-ok') + '">' + esc(MAIL_LABEL[last.status]) + ' <code>' + last.at + '</code></span>'
      : '<span class="badge is-cal">送っていません</span>';
    var mailBody = '';
    if (last) {
      var hist = rec.mails.length > 1 ? '（' + rec.mails.map(function (m) { return m.at + ' ' + MAIL_LABEL[m.status]; }).join(' → ') + '）' : '';
      mailBody = '<p class="mail-meta">件名：' + esc(mailSubject(D)) + '・宛先 ' + rec.n + ' 名' + esc(hist) + '</p>' +
        (S.histMailOpen ? '<pre class="mail-pre" tabindex="0" aria-label="この日のメール本文">' + esc(buildMailBody(D, rec.today, rec.prevDate, rec.prev)) + '</pre>' : '');
    }
    var secMail = '<section class="sec" aria-labelledby="h-h-mail"><div class="sec-hd"><h2 class="sec-title" id="h-h-mail">メール</h2>' + mailBadge +
      '<span class="sec-sp"></span>' + (last ? '<button class="btn btn-ghost btn-sm" data-act="hist-mail" aria-expanded="' + S.histMailOpen + '">' + (S.histMailOpen ? '本文を閉じる' : '本文を見る') + '</button>' : '') +
      '</div>' + mailBody + '</section>';
    return nav + secToday + secPrev + secMail;
  }
  function copyBtn(src, i) {
    return '<button class="btn btn-quiet btn-sm copy-btn" data-act="hist-copy" data-src="' + src + '" data-i="' + i + '" title="この内容を本日の作業にコピー">' + I.toToday + '本日へ</button>';
  }

  /* 下のボタン列と状態の行 */
  var MAIL_LABEL = { queued: '送信待ち', drafted: 'Outlook で下書き作成済', sent: '送信済', failed: '失敗' };
  function renderActions() {
    var lastMail = S.mailQueue.length ? S.mailQueue[S.mailQueue.length - 1] : null;
    var unsub = S.prev.filter(function (r) { return !r.locked; });
    var submitBtn;
    if (S.submittedAt && unsub.length === 0) {
      submitBtn = '<button class="act is-done" data-act="open-submit">' + I.check + '<span class="act-txt">日報は提出済<span class="act-sub">' + esc(S.submittedAt) + ' に送りました</span></span></button>';
    } else {
      submitBtn = '<button class="act is-primary" data-act="open-submit">' + I.send + '<span class="act-txt">' + (S.submittedAt ? '追加分を提出' : '日報を提出') +
        '<span class="act-sub">' + md(prevDay()) + ' 分・' + unsub.length + ' 行・' + fmtH(sumHours(unsub)) + '時間</span></span></button>';
    }
    if (!ME.reportRequired) {
      return '<nav class="actions is-two" aria-label="おもな操作">' +
        '<button class="act" data-act="open-ai">' + I.spark + '<span class="act-txt">AI 補助<span class="act-sub">文から行を作る</span></span></button>' +
        '<button class="act is-primary" data-act="open-mail">' + I.mail + '<span class="act-txt">メール<span class="act-sub">' + (lastMail ? esc(MAIL_LABEL[lastMail.status]) : '本文を確かめて送る') + '</span></span></button></nav>';
    }
    return '<nav class="actions" aria-label="おもな操作">' +
      '<button class="act" data-act="open-ai">' + I.spark + '<span class="act-txt">AI 補助<span class="act-sub">文から行を作る</span></span></button>' +
      '<button class="act" data-act="open-mail">' + I.mail + '<span class="act-txt">メール<span class="act-sub">' + (lastMail ? esc(MAIL_LABEL[lastMail.status]) : '本文を確かめて送る') + '</span></span></button>' +
      submitBtn + '</nav>';
  }
  function renderStatus() {
    var srv = S.debug.serverNG
      ? '<span class="is-ng"><i class="dot"></i>サーバー 接続できません</span>'
      : '<span><i class="dot"></i>サーバー 接続中</span>';
    var ol = S.debug.outlookNG
      ? '<span class="is-ng"><i class="dot"></i>Outlook 停止中</span>'
      : '<span><i class="dot"></i>Outlook <code class="ol-mail">' + esc(ME.email) + '</code></span>';
    var sv = S.dirty ? '<span class="is-ng">未保存の変更あり</span>' : '<span>最終保存 <code>' + esc(S.lastSaved) + '</code></span>';
    return '<footer class="status" aria-label="接続の状態">' + srv + ol + '<span class="st-sp"></span>' + sv + '</footer>';
  }

  /* ---------- シート ---------- */
  function sheetFrame(title, sub, body, foot) {
    return '<div class="layer" data-act="layer-close"><section class="sheet" role="dialog" aria-modal="true" aria-labelledby="sh-title">' +
      '<div class="sheet-hd"><div style="flex:1;min-width:0"><h2 id="sh-title">' + title + '</h2>' + (sub ? '<p>' + sub + '</p>' : '') + '</div>' +
      '<button class="icon-btn" data-act="close-sheet" aria-label="閉じる">' + I.x + '</button></div>' +
      '<div class="sheet-bd">' + body + '</div>' + (foot ? '<div class="sheet-ft">' + foot + '</div>' : '') + '</section></div>';
  }
  function renderSheet() {
    if (!S.sheet) return '';
    if (S.sheet.type === 'submit') return sheetSubmit();
    if (S.sheet.type === 'mail') return sheetMail();
    if (S.sheet.type === 'ai') return sheetAI();
    return '';
  }

  function sheetSubmit() {
    var sh = S.sheet; var pdy = prevDay();
    var rows = S.prev.filter(function (r) { return !r.locked; });
    var title = '日報を提出';
    var sub = mdw(pdy) + ' 分を作業日報アプリへ送ります';
    if (sh.phase === 'sending') {
      return sheetFrame(title, sub, '<div class="result"><div class="spinner" aria-hidden="true"></div><h3>送っています…</h3><p>作業日報アプリに ' + rows.length + ' 行を登録しています。</p></div>', '');
    }
    if (sh.phase === 'done') {
      return sheetFrame(title, sub, '<div class="result"><span style="color:var(--ok)">' + I.check.replace('class="ico"', 'class="ico big"') + '</span><h3>提出しました</h3>' +
        '<p>作業日報アプリに ' + sh.count + ' 行を登録しました（' + esc(S.submittedAt) + '）。<br>提出した行は鍵をかけ、直せないようにしました。</p></div>',
        '<button class="btn btn-primary" data-act="close-sheet">閉じる</button>');
    }
    if (sh.phase === 'fail') {
      return sheetFrame(title, sub, '<div class="notice is-ng" role="alert">' + I.warn + '<div><p><b>提出できませんでした。</b></p><p>作業日報アプリにつながりませんでした。入力した内容は残っています。少し待ってから、もう一度送ってください。</p></div></div>',
        '<span class="ft-note">見本の操作で「失敗させる」を外すと成功します</span><button class="btn btn-ghost" data-act="close-sheet">閉じる</button><button class="btn btn-primary" data-act="do-submit">' + I.retry + 'もう一度送る</button>');
    }
    if (!rows.length) {
      return sheetFrame(title, sub, '<div class="notice is-ok">' + I.check + '<p>' + mdw(pdy) + ' 分は ' + esc(S.submittedAt || '') + ' に提出済みです。行を足すと、追加分だけを送れます。</p></div>',
        '<button class="btn btn-primary" data-act="close-sheet">閉じる</button>');
    }
    var phone = isPhone();
    var total = sumHours(rows);
    var missing = rows.filter(function (r) { return !r.gyomu || !(Number(r.hours) > 0); });
    var tr = rows.map(function (r) {
      var miss = !r.gyomu || !(Number(r.hours) > 0);
      return '<tr' + (miss ? ' class="is-missing"' : '') + '>' + (phone ? '' : '<td>' + md(pdy) + '</td>') +
        '<td>' + (r.koban === GENERAL ? '一般' : '<code>' + esc(r.koban) + '</code>') + '</td>' +
        '<td>' + (r.gyomu ? esc(gyomuLabel(r.gyomu)) : '<b style="color:var(--ng)">未選択</b>') + '</td><td class="num">' + fmtH(r.hours) + '</td><td><span class="note">' + esc(r.detail) + '</span></td></tr>';
    }).join('');
    var body = '<table class="tbl"><colgroup>' + (phone ? '' : '<col style="width:44px">') + '<col style="width:72px"><col style="width:' + (phone ? 96 : 128) + 'px"><col style="width:40px"><col></colgroup>' +
      '<thead><tr>' + (phone ? '' : '<th>日付</th>') + '<th>工番</th><th>業務</th><th class="num">時間</th><th>備考</th></tr></thead><tbody>' + tr + '</tbody>' +
      '<tfoot><tr><td colspan="' + (phone ? 2 : 3) + '">合計（' + rows.length + ' 行）</td><td class="num" style="color:' + (total < 8 ? 'var(--warn)' : 'var(--ink)') + '">' + fmtH(total) + '</td><td></td></tr></tfoot></table>';
    if (total < 8) body += '<div class="notice is-warn">' + I.warn + '<p>合計が 8 時間に足りません（あと ' + fmtH(8 - total) + ' 時間）。このまま提出もできます。</p></div>';
    if (missing.length) body += '<div class="notice is-ng" role="alert">' + I.warn + '<p>業務か時間が入っていない行が ' + missing.length + ' 行あります。直してから提出してください。</p></div>';
    var foot = '<button class="btn btn-ghost" data-act="close-sheet">取り消し</button>' +
      (missing.length ? '<button class="btn btn-primary" data-act="fix-missing" data-id="' + missing[0].id + '">行を直す</button>'
        : '<button class="btn btn-primary" data-act="do-submit" id="submitGo">' + I.send + '提出する</button>');
    return sheetFrame(title, sub, body, foot);
  }

  function mailSubject(d) { return '【技術部】' + ME.name + ' 業務報告 ' + d.replace(/-/g, '/'); }
  /* 本文の形は MailQueueService.gs の buildMailBody と同じ */
  function buildMailBody(todayDate, todayItems, prevDate, prevItems) {
    var L = ['田村社長', '関係各位', '', 'お疲れ様です。' + ME.name + ' です。', '本日の業務をご報告いたします。', ''];
    var DASH = '　' + new Array(28).join('―');
    L.push('▼ ' + mdw(todayDate) + ' の作業内容' + DASH);
    var t = todayItems.filter(function (i) { return String(i.detail || '').trim(); });
    if (t.length) {
      t.forEach(function (it, idx) {
        var k = kobanParts(it.koban);
        if (k.length) L.push((idx + 1) + '. ' + k.join(' '));
        L.push((k.length ? '   ' : (idx + 1) + '. ') + String(it.detail).trim() + '（予定工数: ' + durLabel(it) + '）');
        L.push('');
      });
    } else { L.push('（なし）', ''); }
    L.push('▼ ' + mdw(prevDate) + ' の作業報告' + DASH);
    var p = prevItems.filter(function (r) { return String(r.detail || '').trim(); });
    if (p.length) {
      p.forEach(function (r, idx) {
        var k = kobanParts(r.koban);
        if (k.length) L.push((idx + 1) + '. ' + k.join(' '));
        var h = Number(r.hours) > 0 ? '(' + String(Number(r.hours)) + '時間)' : '';
        L.push((k.length ? '   ' : (idx + 1) + '. ') + String(r.detail).trim() + h + ' ' + (r.cont ? '継続中' : '完了'));
        L.push('');
      });
    } else { L.push('（なし）'); }
    L.push('');
    var rule = new Array(60).join('-');
    L.push('以上、よろしくお願いいたします。', '', rule, '               ' + ME.company, '　　　　　　　　　' + ME.name, '　　　　Mail:' + ME.email, rule);
    return L.join('\n');
  }
  function sheetMail() {
    var removed = others().filter(function (s) { return S.recipients.indexOf(s.id) < 0; });
    var chips = S.recipients.map(function (id) {
      var s = findById(STAFF, id);
      return '<span class="rcpt" title="' + esc(s.email) + '">' + esc(s.name + (s.role ? ' ' + s.role : '')) +
        '<button data-act="rm-rcpt" data-id="' + s.id + '" aria-label="' + esc(s.name) + ' を宛先から外す">' + I.x + '</button></span>';
    }).join('');
    var add = removed.length ? '<select class="rcpt-add" data-act-change="add-rcpt" aria-label="宛先を戻す"><option value="">＋ 宛先を戻す</option>' +
      removed.map(function (s) { return '<option value="' + s.id + '">' + esc(s.name + (s.role ? ' ' + s.role : '')) + '</option>'; }).join('') + '</select>' : '';
    var from = S.debug.outlookNG
      ? '<span class="badge is-ng">Outlook が止まっています。起動すると、たまった分を処理します。</span>'
      : '<span class="from">' + I.lock + esc(ME.email) + ' <small>（この PC の Outlook・固定）</small></span>';
    var q = S.mailQueue.slice().reverse().map(function (m) {
      var cls = m.status === 'failed' ? 'is-ng' : (m.status === 'queued' ? 'is-warn' : 'is-ok');
      return '<li><time>' + esc(m.at) + '</time><span class="badge ' + cls + '">' + esc(MAIL_LABEL[m.status]) + '</span>' +
        '<span class="q-msg">' + (m.mode === 'draft' ? '下書き' : 'すぐ送る') + '・宛先 ' + m.n + ' 名' + (m.status === 'queued' && S.debug.outlookNG ? '・Outlook の起動待ち' : '') + '</span>' +
        (m.status === 'failed' ? '<button class="btn btn-ghost btn-sm" data-act="mail-retry" data-id="' + m.id + '">' + I.retry + '再送</button>' : '') + '</li>';
    }).join('');
    var body =
      '<dl class="kv">' +
      '<dt>送信元</dt><dd>' + from + '</dd>' +
      '<dt>宛先</dt><dd><div class="rcpts">' + (chips || '<span class="badge is-ng">宛先がありません</span>') + add + '</div></dd>' +
      '<dt>件名</dt><dd class="subject">' + esc(mailSubject(TODAY)) + '</dd>' +
      '<dt>方法</dt><dd><div class="seg" role="radiogroup" aria-label="送り方">' +
      '<button type="button" role="radio" aria-checked="' + (S.mailMode === 'draft') + '" data-act="mail-mode" data-v="draft">下書きを作る</button>' +
      '<button type="button" role="radio" aria-checked="' + (S.mailMode === 'send') + '" data-act="mail-mode" data-v="send">すぐ送る</button></div></dd>' +
      '</dl>' +
      '<div><p class="block-label">本文（このとおりに作ります）</p><pre class="mail-pre" tabindex="0" aria-label="メール本文">' + esc(buildMailBody(TODAY, S.items, prevDay(), S.prev)) + '</pre></div>' +
      (q ? '<div><p class="block-label">今日の処理</p><ul class="queue">' + q + '</ul></div>' : '');
    var go = S.mailMode === 'draft' ? I.mail + '下書きを作る' : I.send + '送信する';
    var foot = '<span class="ft-note">' + (S.mailMode === 'draft' ? 'Outlook の下書きに入ります。確かめてから送れます。' : 'Outlook からそのまま送ります。') + '</span>' +
      '<button class="btn btn-ghost" data-act="close-sheet">閉じる</button>' +
      '<button class="btn btn-primary" data-act="mail-go"' + (S.recipients.length ? '' : ' disabled') + '>' + go + '</button>';
    return sheetFrame('メール', '本日の作業報告メールを Outlook で作ります', body, foot);
  }

  var AI_SAMPLE = 'LW25041 ブレーキキャリパー 詳細設計 3時間\nLW25060 試験台の打合せ資料作成 午前\n設計変更 LW25038 ケース図面の修正 1.5h';
  function sheetAI() {
    var sh = S.sheet;
    var parsed = sh.parsed || [];
    var list = parsed.length ? '<div><p class="block-label">読み取った行（追加する行に印を付けます）</p><ul class="parsed">' + parsed.map(function (p, i) {
      return '<li><label><input type="checkbox" data-act-change="ai-pick" data-i="' + i + '"' + (p.on ? ' checked' : '') + '>' +
        '<div>' + kobanLine(p.koban) + '<p class="item-detail">' + esc(p.detail) + '</p><div class="p-meta">' +
        '<span class="tag tag-hours">' + esc(durLabel(p)) + '</span>' + (ME.reportRequired ? '<span class="tag">' + esc(gyomuLabel(p.gyomu)) + '</span>' : '') + '</div></div></label></li>';
    }).join('') + '</ul></div>' : (sh.tried ? '<div class="notice is-warn">' + I.warn + '<p>行を読み取れませんでした。1 行に 1 つの作業を書いてください。</p></div>' : '');
    var on = parsed.filter(function (p) { return p.on; }).length;
    var body = '<div><label class="block-label" for="ai-text">作業を文で書いてください（1 行に 1 つ）</label>' +
      '<textarea id="ai-text" class="ta" rows="4" data-s="text" placeholder="例: LW25041 キャリパー 詳細設計 3時間">' + esc(sh.text) + '</textarea>' +
      '<div style="display:flex;gap:6px;margin-top:6px"><button class="btn btn-quiet btn-sm" data-act="ai-sample">例を入れる</button><span style="flex:1"></span>' +
      '<button class="btn btn-ghost btn-sm" data-act="ai-parse">' + I.spark + '読み取る</button></div></div>' + list;
    var dis = on ? '' : ' disabled';
    var foot = '<span class="ft-note">' + (parsed.length ? on + ' 行を選んでいます' : '時間がない行は 1 時間にします') + '</span>' +
      '<button class="btn btn-ghost" data-act="ai-add" data-v="prev"' + dis + '>前日に追加</button>' +
      '<button class="btn btn-primary" data-act="ai-add" data-v="today"' + dis + '>本日に追加</button>';
    return sheetFrame('AI 補助', '書いた文を、作業の行に分けます', body, foot);
  }
  function aiParse(text) {
    return String(text || '').split(/\n|。/).map(function (s) { return s.trim(); }).filter(Boolean).map(function (line) {
      var km = line.match(/LW\d{5}/i);
      var hm = line.match(/(\d+(?:\.\d+)?)\s*(?:時間|h)/i);
      var hv = /午前/.test(line) ? 'am' : /午後/.test(line) ? 'pm' : null;
      var hours = hv ? 4 : (hm ? Math.min(12, Math.max(0.5, half(hm[1]))) : 1);
      var gy = /設計変更/.test(line) ? '6430' : /打合せ|打ち合わせ|客先/.test(line) ? '6440' : /組立図/.test(line) ? '6425'
        : /部品図/.test(line) ? '6427' : /構想/.test(line) ? '6421' : /設計|計算/.test(line) ? '6423' : '6450';
      var detail = line.replace(/LW\d{5}/ig, '').replace(/(\d+(?:\.\d+)?)\s*(?:時間|h)/ig, '').replace(/半日|午前|午後/g, '')
        .replace(/[（(]\s*[）)]/g, '').replace(/\s+/g, ' ').replace(/[、,\s]+$/, '').trim() || line;
      return { koban: km ? km[0].toUpperCase() : GENERAL, detail: detail, hours: hours, half: hv, gyomu: gy, on: true };
    });
  }

  function renderConfirm() {
    if (!S.confirm) return '';
    return '<div class="layer is-center"><div class="dialog" role="alertdialog" aria-modal="true" aria-labelledby="cf-t" aria-describedby="cf-m">' +
      '<h2 id="cf-t">' + esc(S.confirm.title) + '</h2><p id="cf-m">' + esc(S.confirm.msg) + '</p>' +
      '<div class="row"><button class="btn btn-ghost" data-act="cf-no" id="cfNo">やめる</button>' +
      '<button class="btn btn-primary" data-act="cf-yes" style="background:var(--ng);border-color:var(--ng)">' + esc(S.confirm.ok) + '</button></div></div></div>';
  }

  function renderReg() {
    if (!S.reg) return '';
    var r = S.reg;
    var steps = ['登録コード', 'Outlook の確認', '完了'].map(function (s, i) {
      return '<li class="' + (i + 1 === r.step ? 'is-now' : (i + 1 < r.step ? 'is-done' : '')) + '">' + (i + 1) + '. ' + s + '</li>';
    }).join('');
    var inner;
    if (r.step === 1) {
      inner = '<h2>この PC を登録します</h2><p>管理者から受け取った登録コードを入れてください。<br>一度登録すると、次からは名前を選ばずに開きます。</p>' +
        '<div class="reg-card"><label class="block-label" for="reg-code">登録コード（8 文字）</label>' +
        '<input id="reg-code" class="inp reg-code" data-r="code" maxlength="9" value="' + esc(r.code) + '" placeholder="ABCD-1234" autocomplete="off">' +
        (r.err ? '<p class="ed-err" role="alert">' + esc(r.err) + '</p>' : '<p style="font-size:11.5px;color:var(--ink-3);margin:0">見本なので、英数字 8 文字なら何でも通ります。</p>') + '</div>' +
        '<div class="reg-ft"><button class="btn btn-ghost" data-act="reg-close">あとで</button><button class="btn btn-primary" data-act="reg-next">次へ</button></div>';
    } else if (r.step === 2) {
      inner = '<h2>Outlook のアカウントを見つけました</h2><p>報告メールは、ここで選んだアカウントから作ります。<br>あとから勝手に変わることはありません。</p>' +
        '<div class="reg-card" role="radiogroup" aria-label="送信元のアカウント">' + accounts().map(function (a, i) {
          return '<label class="acct"><input type="radio" name="acct" data-act-change="reg-acct" value="' + i + '"' + (r.acct === i ? ' checked' : '') + '>' +
            '<span><code>' + esc(a.email) + '</code><small>' + esc(a.label) + (i === 0 ? '・この PC でふだん使っています' : '') + '</small></span></label>';
        }).join('') + '</div>' +
        '<div class="reg-ft"><button class="btn btn-ghost" data-act="reg-back">戻る</button><button class="btn btn-primary" data-act="reg-next">この内容で登録</button></div>';
    } else {
      inner = '<h2>登録しました</h2><p><b>' + esc(ME.name) + '</b> さん（' + esc(ME.dept) + '）として登録しました。<br>送信元は <code>' + esc(accounts()[r.acct].email) + '</code> に固定しました。</p>' +
        '<div class="reg-ft"><button class="btn btn-primary" data-act="reg-close" id="regDone">はじめる</button></div>';
    }
    return '<div class="reg" role="dialog" aria-modal="true" aria-label="この PC の登録"><div class="reg-bd"><div class="reg-mark">' + LW_LOGO + '</div>' +
      '<ol class="reg-steps">' + steps + '</ol>' + inner + '</div></div>';
  }

  /* ---------- 操作 ---------- */
  function openEdit(list, id) {
    var d;
    if (list === 'today') {
      var it = id === 'new' ? null : findById(S.items, id);
      d = it ? { koban: it.koban, hours: it.hours, half: it.half, detail: it.detail } : { koban: '', hours: 1, half: null, detail: '' };
    } else {
      var r = id === 'new' ? null : findById(S.prev, id);
      if (r && r.locked) { toast('提出済みの行は直せません'); render(); return; }
      d = r ? { koban: r.koban, gyomu: r.gyomu, hours: r.hours, detail: r.detail, cont: r.cont } : { koban: '', gyomu: '', hours: ME.reportRequired ? 1 : '', detail: '', cont: true };
    }
    S.edit = { list: list, id: id, draft: d, err: '' };
    S.focus = id === 'new' ? '#ed-koban' : '#ed-detail';
    render();
  }
  function saveEdit() {
    var ed = S.edit; if (!ed) return;
    var d = ed.draft;
    if (!String(d.detail || '').trim()) { ed.err = '作業内容を入れてください。'; S.focus = '#ed-detail'; render(); return; }
    var emptyOk = ed.list === 'prev' && !ME.reportRequired && (d.hours === '' || d.hours == null);
    var h = emptyOk ? null : half(d.hours);
    if (!emptyOk && !(h > 0)) { ed.err = '時間は 0.5 以上で入れてください。'; S.focus = '#ed-hours'; render(); return; }
    if (ed.list === 'today') {
      if (h > 12) { ed.err = '1 日の作業なので、12 時間までで入れてください。'; S.focus = '#ed-hours'; render(); return; }
      var it = ed.id === 'new' ? { id: uid('t') } : findById(S.items, ed.id);
      it.koban = normKoban(d.koban); it.hours = h; it.half = d.half || null; it.detail = String(d.detail).trim();
      if (ed.id === 'new') S.items.push(it);
    } else {
      var row = ed.id === 'new' ? { id: uid('r'), locked: false } : findById(S.prev, ed.id);
      row.koban = normKoban(d.koban); row.gyomu = d.gyomu; row.hours = h === null ? null : Math.min(24, h); row.detail = String(d.detail).trim(); row.cont = !!d.cont;
      if (ed.id === 'new') S.prev.push(row);
    }
    S.edit = null; saved(); toast('保存しました'); render();
  }
  function askConfirm(title, msg, ok, fn) { S.confirm = { title: title, msg: msg, ok: ok, fn: fn }; S.focus = '#cfNo'; render(); }
  function refreshDur(ed) {
    var d = S.edit.draft;
    ed.querySelectorAll('[data-act="pick-dur"]').forEach(function (b) { b.setAttribute('aria-checked', String(chipChecked(d, b.getAttribute('data-v')))); });
  }

  function doSubmit() {
    S.sheet.phase = 'sending'; render();
    setTimeout(function () {
      if (!S.sheet || S.sheet.type !== 'submit') return;
      if (S.debug.submitFail || S.debug.serverNG) { S.sheet.phase = 'fail'; render(); return; }
      var at = nowHM(); var c = 0;
      S.prev.forEach(function (r) { if (!r.locked) { r.locked = true; r.submittedAt = at; c += 1; } });
      S.submittedAt = at; S.sheet.phase = 'done'; S.sheet.count = c;
      if (S.edit && S.edit.list === 'prev') S.edit = null;
      saved(); render();
    }, 1200);
  }

  function mailGo() {
    var m = { id: uid('m'), at: nowHM(), mode: S.mailMode, status: 'queued', n: S.recipients.length };
    S.mailQueue.push(m); render();
    setTimeout(function () { processMail(m); }, 1500);
  }
  function processMail(m) {
    if (m.status !== 'queued' || S.debug.outlookNG) { render(); return; }
    m.status = S.debug.mailFail ? 'failed' : (m.mode === 'draft' ? 'drafted' : 'sent');
    toast(m.status === 'failed' ? 'メールの処理に失敗しました' : (m.status === 'drafted' ? 'Outlook に下書きを作りました' : 'メールを送りました'));
    render();
  }
  function flushQueue() { S.mailQueue.forEach(function (m) { if (m.status === 'queued') setTimeout(function () { processMail(m); }, 900); }); }

  function aiAdd(where) {
    var picked = (S.sheet.parsed || []).filter(function (p) { return p.on; });
    if (!picked.length) return;
    picked.forEach(function (p) {
      if (where === 'today') S.items.push({ id: uid('t'), koban: p.koban, detail: p.detail, hours: p.hours, half: p.half });
      else S.prev.push({ id: uid('r'), koban: p.koban, gyomu: ME.reportRequired ? p.gyomu : '', hours: p.hours, detail: p.detail, cont: true, locked: false });
    });
    S.sheet = null; saved();
    toast(picked.length + ' 行を' + (where === 'today' ? '本日の作業' : '前日の報告') + 'に追加しました');
    render();
  }
  function histCopy(src, i) {
    var rec = record(S.histDate);
    var row = src === 'today' ? rec.today[i] : rec.prev[i];
    if (!row) return;
    var hrs = Number(row.hours) > 0 ? Math.min(12, Number(row.hours)) : 1;
    S.items.push({ id: uid('t'), koban: row.koban, detail: row.detail, hours: hrs, half: src === 'today' ? row.half : null });
    saved(); toast('本日の作業にコピーしました（' + mdw(S.histDate) + ' の内容）'); render();
  }

  function closeTop() {
    if (S.confirm) { S.confirm = null; render(); return true; }
    if (S.reg) { S.reg = null; render(); return true; }
    if (S.sheet) {
      if (S.sheet.type === 'submit' && S.sheet.phase === 'sending') return true;
      S.sheet = null; render(); return true;
    }
    if (S.menu) { S.menu = false; S.focus = '#menuBtn'; render(); return true; }
    if (S.edit) { S.edit = null; render(); return true; }
    return false;
  }

  function onClick(e) {
    var el = e.target.closest('[data-act]');
    if (!el || !appEl.contains(el)) { if (S.menu && !e.target.closest('.menu')) { S.menu = false; render(); } return; }
    var act = el.getAttribute('data-act'); var id = el.getAttribute('data-id'); var v = el.getAttribute('data-v');
    if (act === 'layer-close') { if (e.target === el) closeTop(); return; }
    if (act !== 'menu' && S.menu && !el.closest('.menu')) S.menu = false;
    switch (act) {
      case 'menu': S.menu = !S.menu; if (S.menu) S.focus = '.menu button'; render(); break;
      case 'open-reg': S.menu = false; S.reg = { step: 1, code: '', acct: 0, err: '' }; S.focus = '#reg-code'; render(); break;
      case 'open-debug': S.menu = false; render(); setDebug(true); break;
      case 'reset': S.menu = false; resetAll(); break;
      case 'view': S.view = v; S.edit = null; S.resetScroll = true; S.focus = '#tab-' + v; render(); break;
      case 'hist-pick': S.histDate = v; S.histMailOpen = false; render(); break;
      case 'hist-step': { var nd = histStep(Number(v)); if (nd) { S.histDate = nd; S.histMailOpen = false; render(); } break; }
      case 'hist-mail': S.histMailOpen = !S.histMailOpen; render(); break;
      case 'hist-copy': histCopy(el.getAttribute('data-src'), Number(el.getAttribute('data-i'))); break;
      case 'add-today': openEdit('today', 'new'); break;
      case 'edit-today': if (!(S.edit && S.edit.id === id)) openEdit('today', id); break;
      case 'add-prev': openEdit('prev', 'new'); break;
      case 'edit-prev': if (!(S.edit && S.edit.id === id)) openEdit('prev', id); break;
      case 'save-edit': saveEdit(); break;
      case 'cancel-edit': S.edit = null; render(); break;
      case 'del-today': {
        var it = findById(S.items, id); if (!it) break;
        askConfirm('作業を削除しますか', '「' + it.detail + '」を削除します。', '削除する', function () {
          removeById(S.items, id); S.edit = null; saved(); toast('削除しました');
        });
        break;
      }
      case 'del-prev': {
        var r = findById(S.prev, id); if (!r) break;
        askConfirm('報告の行を削除しますか', '「' + r.detail + '」（' + fmtH(r.hours) + ' 時間）を削除します。', '削除する', function () {
          removeById(S.prev, id); S.edit = null; saved(); toast('削除しました');
        });
        break;
      }
      case 'pick-dur': {
        var dr = S.edit.draft; var edEl = el.closest('[data-editor]');
        if (v === 'am' || v === 'pm') { dr.half = v; dr.hours = 4; } else { dr.half = null; dr.hours = Number(v); }
        edEl.querySelector('#ed-hours').value = dr.hours;
        refreshDur(edEl);
        break;
      }
      case 'pick-cont': {
        S.edit.draft.cont = v === '1';
        el.parentNode.querySelectorAll('button').forEach(function (b) { b.setAttribute('aria-checked', String(b === el)); });
        break;
      }
      case 'hours-step': {
        var inp = el.parentNode.querySelector('input');
        var max = S.edit.list === 'today' ? 12 : 24;
        var nv = Math.max(0.5, Math.min(max, half(inp.value || 0) + Number(v)));
        inp.value = nv; S.edit.draft.hours = nv;
        if (S.edit.list === 'today') { S.edit.draft.half = null; refreshDur(el.closest('[data-editor]')); }
        break;
      }
      case 'toggle-cont': {
        var row = findById(S.prev, id); if (!row || row.locked) break;
        row.cont = !row.cont; saved(); render(); break;
      }
      case 'copy-to-prev': {
        var t = findById(S.items, id); if (!t) break;
        S.prev.push({ id: uid('r'), koban: t.koban, gyomu: '', hours: t.hours, detail: t.detail, cont: true, locked: false });
        saved(); toast('前日の報告にコピーしました（業務を選んでください）'); render(); break;
      }
      case 'copy-to-today': {
        var src = findById(S.prev, id); if (!src) break;
        S.items.push({ id: uid('t'), koban: src.koban, detail: src.detail, hours: Number(src.hours) > 0 ? Math.min(12, Number(src.hours)) : 1, half: null });
        saved(); toast('本日の作業にコピーしました'); render(); break;
      }
      case 'open-submit': if (!ME.reportRequired) break; S.edit = null; S.sheet = { type: 'submit', phase: 'confirm' }; S.focus = '#submitGo'; render(); break;
      case 'do-submit': doSubmit(); break;
      case 'fix-missing': S.sheet = null; openEdit('prev', id); if (S.edit) { S.focus = '#ed-gyomu'; render(); } break;
      case 'open-mail': S.sheet = { type: 'mail' }; S.focus = '.sheet [data-act="mail-go"]'; render(); break;
      case 'rm-rcpt': S.recipients = S.recipients.filter(function (x) { return x !== id; }); render(); break;
      case 'mail-mode': S.mailMode = v; render(); break;
      case 'mail-go': mailGo(); break;
      case 'mail-retry': {
        var m = findById(S.mailQueue, id); if (!m) break;
        m.status = 'queued'; m.at = nowHM(); render(); setTimeout(function () { processMail(m); }, 1500); break;
      }
      case 'open-ai': S.sheet = { type: 'ai', text: '', parsed: null, tried: false }; S.focus = '#ai-text'; render(); break;
      case 'ai-sample': S.sheet.text = AI_SAMPLE; S.focus = '#ai-text'; render(); break;
      case 'ai-parse': S.sheet.parsed = aiParse(S.sheet.text); S.sheet.tried = true; render(); break;
      case 'ai-add': aiAdd(v); break;
      case 'close-sheet': S.sheet = null; render(); break;
      case 'cf-no': S.confirm = null; render(); break;
      case 'cf-yes': { var fn = S.confirm.fn; S.confirm = null; fn(); render(); break; }
      case 'reg-next': {
        var rg = S.reg;
        if (rg.step === 1) {
          var code = String(rg.code || '').replace(/[^0-9a-z]/ig, '');
          if (code.length !== 8) { rg.err = '登録コードは英数字 8 文字です（ハイフンはあってもなくてもかまいません）。'; S.focus = '#reg-code'; render(); break; }
          rg.err = ''; rg.step = 2; render(); break;
        }
        rg.step = 3; S.focus = '#regDone'; render(); break;
      }
      case 'reg-back': S.reg.step = 1; render(); break;
      case 'reg-close': S.reg = null; if (S.toast == null) toast('この PC は ' + ME.name + ' さんとして登録済みです'); render(); break;
      default: break;
    }
  }

  function onInput(e) {
    var t = e.target;
    var f = t.getAttribute('data-f');
    if (f && S.edit) {
      S.edit.draft[f] = t.value;
      var ed = t.closest('[data-editor]');
      if (f === 'koban') { var h = ed.querySelector('[data-hint="koban"]'); if (h) h.textContent = kobanHint(t.value); }
      if (f === 'hours' && S.edit.list === 'today') { S.edit.draft.half = null; refreshDur(ed); }
      if (f === 'detail') { var c = ed.querySelector('[data-count]'); c.textContent = t.value.length + ' / 500'; c.classList.toggle('is-over', t.value.length >= 500); }
      return;
    }
    if (t.getAttribute('data-s') === 'text' && S.sheet && S.sheet.type === 'ai') { S.sheet.text = t.value; return; }
    if (t.getAttribute('data-r') === 'code' && S.reg) S.reg.code = t.value;
  }
  function onChange(e) {
    var t = e.target; var a = t.getAttribute('data-act-change');
    if (a === 'add-rcpt' && t.value) { S.recipients.push(t.value); S.recipients.sort(); render(); }
    if (a === 'ai-pick') { S.sheet.parsed[Number(t.getAttribute('data-i'))].on = t.checked; render(); }
    if (a === 'reg-acct') { S.reg.acct = Number(t.value); }
    if (t.getAttribute('data-f') === 'gyomu' && S.edit) S.edit.draft.gyomu = t.value;
  }
  function onKey(e) {
    if (e.isComposing || e.keyCode === 229) return;
    if (e.key === 'Escape') { if (closeTop()) e.preventDefault(); return; }
    var t = e.target;
    /* 行（role=button の div）は Enter / Space で開く */
    if ((e.key === 'Enter' || e.key === ' ') && t.getAttribute && t.getAttribute('role') === 'button' && t.tagName !== 'BUTTON' && t.hasAttribute('data-act')) {
      e.preventDefault(); t.click(); return;
    }
    if (e.key !== 'Enter') return;
    if (t.closest && t.closest('[data-editor]') && !e.shiftKey && t.tagName !== 'BUTTON') { e.preventDefault(); saveEdit(); return; }
    if (S.sheet && S.sheet.type === 'ai' && t.id === 'ai-text' && (e.ctrlKey || e.metaKey)) { e.preventDefault(); S.sheet.parsed = aiParse(S.sheet.text); S.sheet.tried = true; render(); return; }
    if (S.reg && t.getAttribute && t.getAttribute('data-r') === 'code') { e.preventDefault(); var b = appEl.querySelector('[data-act="reg-next"]'); if (b) b.click(); }
  }

  /* ---------- 窓の外の操作 ---------- */
  var size = '664x880';
  function setSize(sz) {
    size = sz === '600x640' ? sz : '664x880';
    var p = size.split('x');
    winEl.style.width = p[0] + 'px'; winEl.style.height = p[1] + 'px';
    winEl.classList.toggle('is-compact', size === '600x640');
    document.querySelectorAll('#sizeSeg button').forEach(function (b) { b.setAttribute('aria-checked', String(b.getAttribute('data-size') === size)); });
    try { localStorage.setItem('ttm-mock-size', size); } catch (e) { /* noop */ }
    fit();
  }
  /* 画面が小さいときは窓ごと縮めて全体を見せる（中身の配置は変えない） */
  var wasPhone = null;
  function fit() {
    var p = size.split('x').map(Number);
    var wrap = $('#winWrap');
    /* スマホなど幅の狭い画面では、縮めずに画面の幅いっぱいで見せる */
    var phone = window.innerWidth < 700;
    document.body.classList.toggle('is-phone', phone);
    if (wasPhone !== null && wasPhone !== phone && S) render();
    wasPhone = phone;
    if (phone) {
      var t0 = wrap.getBoundingClientRect().top + window.scrollY;
      var h = Math.max(560, window.innerHeight - t0 - 8);
      winEl.style.transform = '';
      winEl.style.width = '100%'; winEl.style.height = h + 'px';
      wrap.style.width = '100%'; wrap.style.height = h + 'px';
      return;
    }
    winEl.style.width = p[0] + 'px'; winEl.style.height = p[1] + 'px';
    var top = wrap.getBoundingClientRect().top + window.scrollY;
    var availH = window.innerHeight - top - 20;
    var dbg = $('#debug');
    var availW = window.innerWidth - 32 - (dbg.hidden || window.innerWidth <= 1000 ? 0 : 280);
    var sc = Math.min(1, availH / p[1], availW / p[0]);
    sc = Math.max(sc, 0.5);
    winEl.style.transform = sc < 1 ? 'scale(' + sc.toFixed(3) + ')' : '';
    wrap.style.width = Math.round(p[0] * sc) + 'px'; wrap.style.height = Math.round(p[1] * sc) + 'px';
  }
  function setDebug(open) {
    var d = $('#debug'); d.hidden = !open;
    $('#debugToggle').setAttribute('aria-expanded', String(open));
    syncDebugInputs(); fit();
    if (open) { var f = $('#dbg-scen'); if (f) f.focus(); }
  }
  function syncDebugInputs() {
    $('#dbg-scen').value = S.debug.scen;
    $('#dbg-user').value = S.debug.user;
    $('#dbg-submitFail').disabled = !ME.reportRequired;
    ['submitFail', 'mailFail', 'serverNG', 'outlookNG'].forEach(function (k) { $('#dbg-' + k).checked = !!S.debug[k]; });
  }
  function resetAll() {
    initState(true); S.toast = null; render(); toast('見本を最初の状態に戻しました'); render();
  }

  function boot() {
    appEl = $('#app'); winEl = $('#win');
    initState(false);
    var sz = '664x880';
    try { sz = localStorage.getItem('ttm-mock-size') || '664x880'; } catch (e) { /* noop */ }
    appEl.addEventListener('click', onClick);
    appEl.addEventListener('input', onInput);
    appEl.addEventListener('change', onChange);
    document.addEventListener('keydown', onKey);
    document.addEventListener('click', function (e) { if (S.menu && e.target.isConnected && !appEl.contains(e.target)) { S.menu = false; render(); } });

    $('#sizeSeg').addEventListener('click', function (e) { var b = e.target.closest('button'); if (b) setSize(b.getAttribute('data-size')); });
    $('#debugToggle').addEventListener('click', function () { setDebug($('#debug').hidden); });
    $('#dbg-user').addEventListener('change', function (e) {
      S.debug.user = e.target.value;
      var view = S.view;
      initState(true); S.view = view; S.histDate = null;
      syncDebugInputs(); render(); toast(ME.name + ' さん（' + ME.kind + '）の画面にしました'); render();
    });
    $('#dbg-scen').addEventListener('change', function (e) {
      S.debug.scen = e.target.value;
      /* まだ何も提出していなければ、前日の報告をその日の見本に入れ替える */
      if (!S.prev.some(function (r) { return r.locked; })) { S.prev = seedPrev(prevDay()); S.edit = null; }
      render(); toast('前日は ' + mdw(prevDay()) + ' になりました'); render();
    });
    ['submitFail', 'mailFail', 'serverNG', 'outlookNG'].forEach(function (k) {
      $('#dbg-' + k).addEventListener('change', function (e) {
        S.debug[k] = e.target.checked;
        if (k === 'serverNG' && !e.target.checked && S.dirty) { S.lastSaved = nowHM(); S.dirty = false; toast('再接続し、変更を保存しました'); }
        if (k === 'outlookNG' && !e.target.checked) flushQueue();
        render();
      });
    });
    $('#debug').addEventListener('click', function (e) {
      var b = e.target.closest('[data-dbg]'); if (!b) return;
      var a = b.getAttribute('data-dbg');
      if (a === 'empty') { S.items = []; S.edit = null; S.view = 'today'; saved(); toast('本日の作業を空にしました'); render(); }
      if (a === 'register') { S.sheet = null; S.reg = { step: 1, code: '', acct: 0, err: '' }; S.focus = '#reg-code'; render(); }
      if (a === 'reset') resetAll();
    });
    window.addEventListener('resize', fit);

    setSize(sz);
    render();
    syncDebugInputs();
  }

  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', boot); else boot();
})();
