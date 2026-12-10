/* =========================================================
   タスク管理（VPS 版の画面）— 作業日報の提出と本日の作業報告メール
   見た目と動きの正本: docs/mock-v2/（案B）。API の取り決め: docs/vps-implementation-spec.md 4 章・6 章。
   セッションはクッキー。書き込みは X-TT-CSRF、作る系の POST は Idempotency-Key を付ける。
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
  function uuid() {
    if (window.crypto && typeof window.crypto.randomUUID === 'function') return window.crypto.randomUUID();
    var b = new Uint8Array(16); window.crypto.getRandomValues(b);
    b[6] = (b[6] & 15) | 64; b[8] = (b[8] & 63) | 128;
    var h = Array.prototype.map.call(b, function (x) { return (x + 256).toString(16).slice(1); }).join('');
    return h.slice(0, 8) + '-' + h.slice(8, 12) + '-' + h.slice(12, 16) + '-' + h.slice(16, 20) + '-' + h.slice(20);
  }
  function nowHM() {
    var d = new Date();
    return String(d.getHours()).padStart(2, '0') + ':' + String(d.getMinutes()).padStart(2, '0');
  }
  function fmtH(n) { return String(Math.round(Number(n) * 10) / 10); }
  function half(n) { return Math.round(Number(n) * 2) / 2; }
  function isNarrow() { return window.matchMedia && window.matchMedia('(max-width: 599px)').matches; }
  function hasHours(h) { return h !== null && h !== undefined && h !== '' && Number(h) > 0; }

  /* 日付（YYYY-MM-DD はその日のまま扱う） */
  var DOW = '日月火水木金土';
  function pd(s) { var p = String(s).split('-').map(Number); return new Date(p[0], p[1] - 1, p[2]); }
  function ymd(d) {
    return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0');
  }
  function addDays(s, n) { var d = pd(s); d.setDate(d.getDate() + n); return ymd(d); }
  function md(s) { var d = pd(s); return (d.getMonth() + 1) + '/' + d.getDate(); }
  function dow(s) { return DOW[pd(s).getDay()]; }
  function mdw(s) { return md(s) + ' (' + dow(s) + ')'; }
  /* ISO 時刻（+09:00）から、書かれたままの HH:MM を取る */
  function hmOf(iso) { var m = /T(\d{2}):(\d{2})/.exec(String(iso || '')); return m ? m[1] + ':' + m[2] : ''; }
  function dateOf(iso) { var m = /^(\d{4}-\d{2}-\d{2})/.exec(String(iso || '')); return m ? m[1] : ''; }
  function whenOf(iso, base) {
    var d = dateOf(iso); var t = hmOf(iso);
    return d && base && d !== base ? md(d) + ' ' + t : t;
  }

  /* ---------- 決まりごと ---------- */
  var GENERAL = '（一般作業）';
  var HOUR_CHIPS = [
    { label: '0.5時間', h: 0.5 }, { label: '1時間', h: 1 }, { label: '2時間', h: 2 }, { label: '3時間', h: 3 },
    { label: '半日（午前）', h: 4 }, { label: '半日（午後）', h: 4 }
  ];
  var MAIL_LABEL = {
    pending: '送信待ち', claimed: 'Outlook で処理中', drafted: 'Outlook で下書き作成済', sent: '送信済',
    failed: '失敗', uncertain: '確認待ち'
  };
  var MAIL_BUSY = { pending: 1, claimed: 1 };
  var POLL_FAST = 5000, POLL_SLOW = 60000;

  /* 工番をそろえる（今の normalizeKobanCode と同じ: 全角→半角・ダッシュ類→-・大文字） */
  function normKoban(raw) {
    var v = String(raw == null ? '' : raw).trim();
    if (!v || v === GENERAL || v === '一般作業') return '';
    v = v.replace(/[Ａ-Ｚａ-ｚ０-９]/g, function (c) { return String.fromCharCode(c.charCodeAt(0) - 0xFEE0); })
      .replace(/[ー－―‐‑–—−]/g, '-').toUpperCase().trim();
    return v.split(/\s+/)[0];
  }

  /* 工番の検索用にそろえる: 全角・半角の英数とカナを NFKC でそろえ、大文字にし、空白とダッシュ類を取る */
  function kobanKey(raw) {
    var v = String(raw == null ? '' : raw);
    try { v = v.normalize('NFKC'); } catch (e) { /* 古い環境は下の置き換えだけ */ }
    return v.replace(/[Ａ-Ｚａ-ｚ０-９]/g, function (c) { return String.fromCharCode(c.charCodeAt(0) - 0xFEE0); })
      .replace(/[\s\u3000]/g, '').replace(/[-ー－―‐‑–—−]/g, '').toUpperCase();
  }
  /* 工番の候補: 数字だけ・一部だけ・全角でも当たる。工番の頭が合うもの → 工番に含むもの → 客先・品名に含むもの の順 */
  function kobanMatches(raw, limit) {
    var q = kobanKey(raw);
    if (!q) return [];
    var a = [], b = [], c = [];
    S.masters.koban.forEach(function (k) {
      if (!k._key) { k._key = kobanKey(k.code); k._text = kobanKey((k.customer || '') + (k.product || '')); }
      var i = k._key.indexOf(q);
      if (i === 0) a.push(k);
      else if (i > 0) b.push(k);
      else if (k._text.indexOf(q) >= 0) c.push(k);
    });
    return a.concat(b, c).slice(0, limit || 1e9);
  }
  /* 入れた文字を工番に決める: マスタにそのままあればそれ、工番の一部として 1 件だけ当たればその工番 */
  function resolveKoban(raw) {
    var c = normKoban(raw);
    if (!c || S.kobanMap[c]) return c;
    var q = kobanKey(raw);
    var hit = S.masters.koban.filter(function (k) { return kobanKey(k.code).indexOf(q) >= 0; });
    return hit.length === 1 ? hit[0].code : c;
  }

  /* ---------- 状態 ---------- */
  var S = {
    phase: 'boot',           // boot | ready | gate | down
    me: null, csrf: '', masters: { koban: [], gyomu: [], recipients: [] }, kobanMap: {},
    day: null, view: 'today',
    edit: null, sheet: null, confirm: null, menu: false, toast: null,
    hist: { days: [], nextBefore: null, loaded: false, loading: false, date: null, cache: {}, mailOpen: false, jumpErr: '' },
    conn: { server: true }, host: { outlook: null },
    mailMode: 'draft', lastSaved: null, focus: null, resetScroll: false
  };
  var appEl;
  var composing = false, renderWaiting = false;
  var pollTimer = null, lastMeAt = 0;

  function reportRequired() { return !!(S.me && S.me.user && S.me.user.reportRequired); }
  function todayDate() { return S.day ? S.day.date : (S.me ? S.me.today : ''); }
  function prevDate() { return S.day ? S.day.prevDate : (S.me ? S.me.prevWorkingDay : ''); }

  /* ---------- PC のアプリ（WebView2）とのやり取り ---------- */
  function hasHost() { return !!(window.chrome && window.chrome.webview && typeof window.chrome.webview.postMessage === 'function'); }
  function toHost(msg) {
    try { if (hasHost()) window.chrome.webview.postMessage(msg); } catch (e) { /* ブラウザでは何もしない */ }
  }

  /* ---------- API ---------- */
  function ApiError(status, data, network) { this.status = status; this.data = data || {}; this.network = !!network; }
  function api(method, path, body, opt) {
    opt = opt || {};
    var headers = { 'Accept': 'application/json' };
    if (body !== undefined) headers['Content-Type'] = 'application/json';
    if (method !== 'GET') headers['X-TT-CSRF'] = S.csrf || '';
    if (opt.idem) headers['Idempotency-Key'] = opt.idem;
    return fetch(path, {
      method: method, headers: headers, credentials: 'same-origin', cache: 'no-store',
      body: body === undefined ? undefined : JSON.stringify(body)
    }).then(function (res) {
      return res.text().then(function (txt) {
        var data = null;
        if (txt) { try { data = JSON.parse(txt); } catch (e) { data = { raw: txt }; } }
        return { status: res.status, data: data };
      });
    }, function () {
      setServer(false);
      throw new ApiError(0, null, true);
    }).then(function (r) {
      /* つながらないと見るのは、サーバーの JSON の答えが無い 5xx だけ（AI の 502・503 や回数制限の 429 は、つながっている） */
      setServer(r.status < 500 || r.status === 503 || !!(r.data && typeof r.data.error === 'string'));
      if (r.status === 401) { showGate(); throw new ApiError(401, r.data); }
      /* CSRF が古いとき（403）は /api/me で取り直して 1 回だけやり直す */
      if (r.status === 403 && method !== 'GET' && !opt.retried && r.data && /csrf/i.test(String(r.data.error || ''))) {
        return loadMe().then(function () { opt.retried = true; return api(method, path, body, opt); });
      }
      if (r.status >= 400) throw new ApiError(r.status, r.data);
      return r;
    });
  }
  function setServer(ok) {
    if (S.conn.server !== ok) { S.conn.server = ok; if (S.phase === 'ready') render(); }
  }
  /* 誤りを日本語の一文にする（API の errors[].message を優先） */
  function errText(err, fallback) {
    if (!err) return fallback || 'うまくいきませんでした。';
    if (err.network) return 'サーバーにつながりませんでした。ネットワークを確かめて、もう一度お試しください。';
    var d = err.data || {};
    if (d.errors && d.errors.length) return d.errors.map(function (x) { return x.message; }).filter(Boolean).join('\n');
    var code = String(d.error || '');
    if (code === 'in_progress') return 'このメールはまだ処理中です。終わってから再送してください。';
    if (code === 'idempotency_key_reused') return '同じ操作の印がほかの操作に使われていました。画面を読み直して、もう一度お試しください。';
    if (err.status === 409 || code === 'conflict') return 'ほかの画面で先に直されていました。最新の内容を読み直しました。';
    if (err.status === 423 || code === 'submitted') return '提出済みの行なので直せません。';
    if (code === 'ai_disabled') return 'AI 補助は今は使えません（サーバーで止めています）。';
    if (code === 'daily_limit') return '今日の AI 補助の回数の上限に達しました。明日また使えます。';
    if (code === 'rate_limited') return 'AI 補助の回数の上限に達しました。1 分ほど待ってから、もう一度お試しください。';
    if (err.status === 429) return '操作が続いたため、少し止めています。少し待ってから、もう一度お試しください。';
    if (err.status === 403) return code === 'report_not_required' ? 'この方は日報の提出がありません。' : 'この操作はできません。画面を読み直してください。';
    if (err.status === 404) return '見つかりませんでした。ほかで削除された可能性があります。';
    if (d.message) return String(d.message);
    if (err.status >= 500) return 'サーバーで問題が起きました。少し待ってから、もう一度お試しください。';
    return fallback || 'うまくいきませんでした。';
  }

  function loadMe() {
    return api('GET', '/api/me').then(function (r) {
      S.me = r.data; S.csrf = r.data.csrf || ''; lastMeAt = Date.now();
      return r.data;
    });
  }
  function loadMasters() {
    return api('GET', '/api/masters').then(function (r) {
      var m = r.data || {};
      S.masters = { koban: m.koban || [], gyomu: m.gyomu || [], recipients: m.recipients || [] };
      S.kobanMap = {};
      S.masters.koban.forEach(function (k) { S.kobanMap[k.code] = k; });
    });
  }
  function loadDay() {
    return api('GET', '/api/day').then(function (r) {
      var before = S.day ? JSON.stringify(S.day) : '';
      noteMailChanges(S.day, r.data);
      S.day = r.data;
      return before !== JSON.stringify(r.data);
    });
  }

  /* ---------- 定期の読み直し（送信待ちがあれば 5 秒、なければ 60 秒） ---------- */
  function anyBusy() {
    var d = S.day; if (!d) return false;
    var mail = (d.mail || []).some(function (m) { return MAIL_BUSY[m.status]; });
    var sub = d.submission && d.submission.status === 'pending';
    return mail || !!sub;
  }
  function schedulePoll(ms) {
    clearTimeout(pollTimer);
    if (S.phase !== 'ready') return;
    pollTimer = setTimeout(poll, ms != null ? ms : (anyBusy() ? POLL_FAST : POLL_SLOW));
  }
  /* 画面の新しい版が出たら、入力していないときに読み直す（PC のアプリは閉じても裏で動き続けるため） */
  var appVer = null, appVerAt = 0;
  function checkNewVersion() {
    if (Date.now() - appVerAt < 120000 || !window.fetch) return;
    appVerAt = Date.now();
    fetch('/app/app.js', { method: 'HEAD', cache: 'no-store', credentials: 'same-origin' }).then(function (r) {
      if (!r.ok) return;
      var v = (r.headers.get('ETag') || '') + '|' + (r.headers.get('Last-Modified') || '');
      if (v === '|') return;
      if (appVer === null) { appVer = v; return; }
      if (v !== appVer && !S.edit && !S.sheet && !S.confirm && !S.menu) location.reload();
    }, function () { /* つながらないときは次の回に */ });
  }
  function poll() {
    if (S.phase !== 'ready') return;
    checkNewVersion();
    var jobs = [loadDay()];
    if (Date.now() - lastMeAt > 55000) jobs.push(loadMe().then(function () { return true; }));
    Promise.all(jobs).then(function (changed) {
      if (changed.some(Boolean)) render();
    }, function (err) {
      if (err && err.status === 401) return;
      render();
    }).then(function () { schedulePoll(); });
  }
  /* メールの状態が変わったら知らせる */
  function noteMailChanges(oldDay, newDay) {
    if (!oldDay || !newDay) return;
    var old = {};
    (oldDay.mail || []).forEach(function (m) { old[m.id] = m.status; });
    (newDay.mail || []).forEach(function (m) {
      var was = old[m.id];
      if (was && was !== m.status && !MAIL_BUSY[m.status]) mailToast(m.status);
    });
    var os = oldDay.submission, ns = newDay.submission;
    if (os && ns && os.status === 'pending' && ns.status !== 'pending') {
      if (ns.status === 'sent') toast('日報を作業日報アプリに届けました');
      else toast('日報を送れませんでした。もう一度提出してください', true);
    }
  }
  function mailToast(status) {
    if (status === 'drafted') toast('Outlook に下書きを作りました');
    else if (status === 'sent') toast('メールを送りました');
    else if (status === 'failed') toast('メールの処理に失敗しました', true);
    else if (status === 'uncertain') toast('送れたか確かめられませんでした。管理者が確かめます', true);
  }

  /* ---------- お知らせ ---------- */
  var toastTimer = null;
  function toast(msg, ng) {
    S.toast = { msg: msg, ng: !!ng };
    var a = $('#announcer'); if (a) a.textContent = msg;
    clearTimeout(toastTimer);
    toastTimer = setTimeout(function () { S.toast = null; render(); }, ng ? 4500 : 2800);
  }
  function saved() { S.lastSaved = nowHM(); }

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
    reset: ic('<path d="M3 8a5 5 0 1 0 1.5-3.5M3 3v2.5h2.5"/>'),
    retry: ic('<path d="M13 8a5 5 0 1 1-1.5-3.5M13 3v2.5h-2.5"/>'),
    window: ic('<rect x="2" y="3" width="12" height="10" rx="1.5"/><path d="M2 6h12"/>')
  };

  /* ---------- 描画 ---------- */
  function render() {
    if (!appEl) return;
    if (composing) { renderWaiting = true; return; }
    if (S.phase === 'gate') { appEl.innerHTML = gateHtml(); appEl.setAttribute('aria-busy', 'false'); return; }
    if (S.phase === 'down') { appEl.innerHTML = downHtml(); appEl.setAttribute('aria-busy', 'false'); return; }
    if (S.phase !== 'ready') return;
    appEl.setAttribute('aria-busy', 'false');

    var main = S.view === 'history' ? renderHistory() : renderToday() + renderPrev();
    var html = renderHeader() + renderTabs() +
      '<div class="scroll" id="scroll">' + main + '</div>' +
      (S.view === 'today' ? renderActions() : '') + renderStatus() +
      renderSheet() + renderConfirm() +
      (S.toast ? '<div class="toast' + (S.toast.ng ? ' is-ng' : '') + '" role="status">' + (S.toast.ng ? I.warn : I.check) + '<span>' + esc(S.toast.msg) + '</span></div>' : '');

    /* 入力中の欄とカーソルの位置を残す（定期の読み直しで打っている文字が消えないように） */
    var ae = document.activeElement; var fid = null, ss = null, se = null;
    if (ae && ae !== document.body && appEl.contains(ae) && ae.id) {
      fid = ae.id;
      try { ss = ae.selectionStart; se = ae.selectionEnd; } catch (e) { /* noop */ }
    }
    var sc = $('#scroll', appEl); var top = sc ? sc.scrollTop : 0;
    var shBd = $('.sheet-bd', appEl); var shTop = shBd ? shBd.scrollTop : 0;
    var pre = $('.mail-pre', appEl); var preTop = pre ? pre.scrollTop : 0;
    appEl.innerHTML = html;
    sc = $('#scroll', appEl); if (sc) sc.scrollTop = S.resetScroll ? 0 : top;
    S.resetScroll = false;
    shBd = $('.sheet-bd', appEl); if (shBd) shBd.scrollTop = shTop;
    pre = $('.mail-pre', appEl); if (pre) pre.scrollTop = preTop;
    if (S.focus) {
      var f = $(S.focus, appEl);
      if (f) { f.focus(); if (f.tagName === 'INPUT' && f.type === 'text') { try { f.setSelectionRange(f.value.length, f.value.length); } catch (e) { /* noop */ } } }
      S.focus = null;
    } else if (fid) {
      var g = document.getElementById(fid);
      if (g) {
        g.focus({ preventScroll: true });
        if (ss != null) { try { g.setSelectionRange(ss, se); } catch (e) { /* noop */ } }
      }
    }
  }

  function gateHtml() {
    return '<div class="gate" role="main">' + LW_LOGO + '<h1>PC のアプリから開いてください。</h1>' +
      '<p>この画面は、登録した PC の「タスク管理」アプリの中で使います。</p></div>';
  }
  function downHtml() {
    return '<div class="gate" role="main">' + LW_LOGO + '<h1>サーバーにつながりません。</h1>' +
      '<p>ネットワークを確かめてから、もう一度読み込んでください。</p>' +
      '<button class="btn btn-primary" data-act="reload-all" id="retryBoot">' + I.retry + 'もう一度読み込む</button></div>';
  }
  function showGate() {
    if (S.phase === 'gate') return;
    /* PC のアプリの中でセッションが切れたら、頁を読み直す。読み直しが 401 になると、
       アプリが端末の合い言葉で新しいセッションを取り直す（1 分に 1 回まで）。 */
    if (window.chrome && window.chrome.webview) {
      var last = 0;
      try { last = Number(sessionStorage.getItem('tt-reauth') || 0); } catch (e) { /* 使えなくても読み直す */ }
      if (Date.now() - last > 60000) {
        try { sessionStorage.setItem('tt-reauth', String(Date.now())); } catch (e) { /* 同上 */ }
        location.reload();
        return;
      }
    }
    S.phase = 'gate'; clearTimeout(pollTimer); render();
  }

  function renderHeader() {
    var menu = S.menu ? (
      '<ul class="menu" role="menu" aria-label="メニュー">' +
      '<li role="none"><button role="menuitem" data-act="reload-all">' + I.reset + '<span>最新の内容を読み直す<small>ほかの PC で直した分も出します</small></span></button></li>' +
      (hasHost() ? '<li role="none"><button role="menuitem" data-act="open-outlook">' + I.window + '<span>Outlook を前に出す</span></button></li>' : '') +
      '<li role="none" class="menu-ver">' + esc(S.me.user.name) + '（' + esc(S.me.user.dept || '') + '）' + (S.me.appVersion ? '・版 ' + esc(S.me.appVersion) : '') + '</li>' +
      '</ul>') : '';
    return '<header class="hd">' +
      '<div class="brand">' + LW_LOGO + '<span class="lw-divider"></span><span class="brand-name">タスク管理</span></div>' +
      '<div class="hd-sp"></div>' +
      '<span class="who-name" title="' + esc(S.me.user.dept || '') + '">' + esc(S.me.user.name) + '<small>さん</small></span>' +
      '<button class="icon-btn" data-act="menu" aria-haspopup="menu" aria-expanded="' + S.menu + '" aria-label="メニュー" id="menuBtn">' + I.more + '</button>' +
      menu + '</header>';
  }
  function renderTabs() {
    return '<div class="tabs" role="tablist" aria-label="表示の切り替え">' +
      '<button class="tab" role="tab" data-act="view" data-v="today" aria-selected="' + (S.view === 'today') + '" id="tab-today">今日<span class="tab-date">' + mdw(todayDate()) + '</span></button>' +
      '<button class="tab" role="tab" data-act="view" data-v="history" aria-selected="' + (S.view === 'history') + '" id="tab-history">これまでの記録</button></div>';
  }

  function kobanLine(it) {
    var code = it.kouban;
    if (!code) return '<div class="item-koban"><span class="is-general">' + GENERAL + '</span></div>';
    var k = S.kobanMap[code];
    var cust = it.customer || (k && k.customer) || '';
    var prod = it.product || (k && k.product) || '';
    var info = (cust || prod) ? (cust + ' ' + prod).trim() : '工番マスタ外';
    return '<div class="item-koban"><code>' + esc(code) + '</code><span>' + esc(info) + '</span></div>';
  }
  function kobanHint(raw) {
    var c = resolveKoban(raw);
    if (!c) return '工番のない作業として扱います';
    var k = S.kobanMap[c];
    if (k) return (c !== normKoban(raw) ? c + '　' : '') + (k.customer || '') + '　' + (k.product || '');
    var n = kobanMatches(raw).length;
    return n ? '候補 ' + n + ' 件。下の一覧から選んでください' : '工番マスタに見つかりません（保存できません）';
  }
  function kobanSugHtml(raw) {
    var list = kobanMatches(raw, 30);
    var gen = '<li role="option" data-act="pick-koban" data-v="">（一般作業）<small>工番なし</small></li>';
    if (!kobanKey(raw)) return gen;
    return list.map(function (k, i) {
      return '<li role="option" id="ksug-' + i + '" data-act="pick-koban" data-v="' + esc(k.code) + '"><code>' + esc(k.code) + '</code><small>' +
        esc(((k.customer || '') + ' ' + (k.product || '')).trim()) + '</small></li>';
    }).join('');
  }
  function showKobanSug(inp, open) {
    var ul = inp.parentNode.querySelector('.koban-sug');
    if (!ul) return;
    var html = open ? kobanSugHtml(inp.value) : '';
    ul.innerHTML = html; ul.hidden = !html; ul.removeAttribute('data-sel');
    inp.setAttribute('aria-expanded', String(!!html));
    inp.removeAttribute('aria-activedescendant');
  }
  function pickKoban(inp, code) {
    inp.value = code;
    if (S.edit) S.edit.draft.kouban = code;
    var ed = inp.closest('[data-editor]'); var h = ed && ed.querySelector('[data-hint="koban"]'); if (h) h.textContent = kobanHint(code);
    showKobanSug(inp, false);
  }
  function durText(it) {
    if (it.hoursLabel) return it.hoursLabel;
    if (hasHours(it.hours)) return fmtH(it.hours) + '時間';
    if (it.legacyDuration) return it.legacyDuration;
    return '時間なし';
  }
  function gyomuText(it) {
    if (!it.gyomuNo) return '';
    if (it.gyomuName) return it.gyomuNo + ' ' + it.gyomuName;
    var g = S.masters.gyomu.filter(function (x) { return x.no === it.gyomuNo; })[0];
    return g ? g.no + ' ' + g.name : it.gyomuNo;
  }
  function emptyState(text, small) {
    return '<div class="empty' + (small ? ' is-small' : '') + '">' + EMPTY_ART + '<p>' + esc(text) + '</p></div>';
  }
  function findItem(id) {
    var d = S.day; if (!d) return null;
    var all = (d.today || []).concat(d.prev || []);
    for (var i = 0; i < all.length; i++) if (all[i].id === id) return all[i];
    return null;
  }
  function putItem(item) {
    var d = S.day; if (!d || !item) return;
    var key = item.section === 'prev' ? 'prev' : 'today';
    var list = d[key] || (d[key] = []);
    for (var i = 0; i < list.length; i++) if (list[i].id === item.id) { list[i] = item; return; }
    var otherKey = key === 'prev' ? 'today' : 'prev';
    d[otherKey] = (d[otherKey] || []).filter(function (x) { return x.id !== item.id; });
    list.push(item);
    list.sort(function (a, b) { return (a.position || 0) - (b.position || 0); });
  }
  function dropItem(id) {
    var d = S.day; if (!d) return;
    d.today = (d.today || []).filter(function (x) { return x.id !== id; });
    d.prev = (d.prev || []).filter(function (x) { return x.id !== id; });
  }

  /* 本日の作業内容 */
  function renderToday() {
    var items = S.day.today || [];
    var ed = S.edit && S.edit.list === 'today' ? S.edit : null;
    var rows = '';
    if (ed && ed.id === 'new') rows += editorToday(ed);
    items.forEach(function (it, i) { rows += (ed && ed.id === it.id) ? editorToday(ed) : itemToday(it, i); });
    var body = rows ? '<ol class="list">' + rows + '</ol>' : emptyState('本日の作業はまだありません。「追加」から入れてください。');
    return '<section class="sec" aria-labelledby="h-today"><div class="sec-hd">' +
      '<h2 class="sec-title" id="h-today">本日の作業内容</h2><span class="sec-sp"></span>' +
      '<button class="btn btn-ghost btn-sm" data-act="add-today" id="addToday">' + I.plus + '追加</button></div>' + body + '</section>';
  }
  function itemToday(it, i) {
    return '<li class="item">' +
      '<div class="item-num">' + (i + 1) + '</div>' +
      '<div class="item-main" role="button" tabindex="0" data-act="edit-today" data-id="' + esc(it.id) + '" aria-label="' + (i + 1) + ' 行目を直す">' + kobanLine(it) +
      '<p class="item-detail">' + esc(it.detail) + '</p>' +
      '<div class="item-meta"><span class="tag tag-hours">' + esc(durText(it)) + '</span>' +
      (reportRequired() && gyomuText(it) ? '<span class="tag">' + esc(gyomuText(it)) + '</span>' : '') +
      (it.submittedAt ? '<span class="badge is-ok">' + I.lock + '提出済 <code>' + esc(hmOf(it.submittedAt)) + '</code></span>' : '') + '</div></div>' +
      '<div class="item-acts"><button class="icon-btn" data-act="copy-to-prev" data-id="' + esc(it.id) + '" aria-label="前日の報告へコピー" title="前日の報告へコピー">' + I.toPrev + '</button></div></li>';
  }
  function durField(d) {
    var chips = HOUR_CHIPS.map(function (c, i) {
      return '<button type="button" class="chip" role="radio" aria-checked="' + (d.hoursLabel === c.label) + '" data-act="pick-dur" data-v="' + i + '">' + c.label + '</button>';
    }).join('');
    return '<div class="f-row"><span class="f-label" id="lbl-dur">予定時間</span><div style="display:grid;gap:6px">' +
      '<div class="chips" role="radiogroup" aria-labelledby="lbl-dur">' + chips + '</div>' +
      '<div class="stepper"><button type="button" class="icon-btn" data-act="hours-step" data-v="-0.5" aria-label="0.5 時間へらす">−</button>' +
      '<input id="ed-hours" class="inp" type="number" min="0.5" max="12" step="0.5" data-f="hours" value="' + esc(d.hours) + '" aria-label="予定時間（0.5 刻み）">' +
      '<button type="button" class="icon-btn" data-act="hours-step" data-v="0.5" aria-label="0.5 時間ふやす">＋</button><span class="stepper-unit">時間（0.5 刻みで自由に）</span></div></div></div>';
  }
  function edFooter(ed, kbd) {
    return (ed.err ? '<p class="ed-err" role="alert">' + esc(ed.err) + '</p>' : '') +
      '<div class="ed-ft"><span class="kbd">' + kbd + '</span>' +
      (ed.id !== 'new' ? '<button class="btn btn-danger btn-sm" data-act="del-item" data-id="' + esc(ed.id) + '"' + (ed.saving ? ' disabled' : '') + '>' + I.trash + '削除</button>' : '') +
      '<button class="btn btn-ghost btn-sm" data-act="cancel-edit">取り消し</button>' +
      '<button class="btn btn-primary btn-sm' + (ed.saving ? ' btn-busy' : '') + '" data-act="save-edit" id="saveEdit"' + (ed.saving ? ' disabled' : '') + '>保存</button></div>';
  }
  function editorToday(ed) {
    var d = ed.draft;
    var len = (d.detail || '').length;
    return '<li class="editor" data-editor="today" aria-label="本日の作業の入力">' +
      '<div class="f-row"><label for="ed-koban">工番</label><span class="koban-box"><input id="ed-koban" class="inp is-code" data-f="kouban" value="' + esc(d.kouban) + '" placeholder="数字だけでも探せます（例 26179）" autocomplete="off" role="combobox" aria-autocomplete="list" aria-expanded="false" aria-controls="koban-sug">' +
      '<ul class="koban-sug" id="koban-sug" role="listbox" hidden></ul></span>' +
      '<span class="f-hint" data-hint="koban">' + esc(kobanHint(d.kouban)) + '</span></div>' +
      gyomuField(d, '空でもかまいません。前日の報告へコピーすると一緒に移ります') +
      durField(d) +
      '<div class="f-row"><label for="ed-detail">作業内容</label><div class="ta-wrap"><textarea id="ed-detail" class="ta" data-f="detail" maxlength="500" rows="3" placeholder="何をするか">' + esc(d.detail) + '</textarea>' +
      '<span class="count' + (len >= 500 ? ' is-over' : '') + '" data-count>' + len + ' / 500</span></div></div>' +
      edFooter(ed, 'Enter で保存・Esc で取り消し（改行は Shift+Enter）') + '</li>';
  }

  /* 前日の報告 */
  function sumHours(rows) { return rows.reduce(function (a, r) { return a + (Number(r.hours) || 0); }, 0); }
  function hoursMeter(total) {
    var pct = Math.min(100, total / 8 * 100);
    return '<div class="hours ' + (total < 8 ? 'is-short' : 'is-full') + '" role="img" aria-label="合計 ' + fmtH(total) + ' 時間（目安 8 時間）">' +
      '<span class="hours-bar"><i style="width:' + pct + '%"></i></span>' +
      '<span class="hours-num"><b>' + fmtH(total) + '</b>/ 8 時間</span></div>';
  }
  /* 前の稼働日と今日のあいだの休み（日曜は書かない）。会社カレンダーの種類は API に無いので「休み」とだけ出す */
  function skippedLabel(pdy, to) {
    var out = []; var d = addDays(pdy, 1);
    while (d < to) { if (pd(d).getDay() !== 0) out.push(md(d)); d = addDays(d, 1); }
    return out.length ? out.join('・') + ' は休み' : '';
  }
  function renderPrev() {
    var pdy = prevDate();
    var rows0 = S.day.prev || [];
    var ed = S.edit && S.edit.list === 'prev' ? S.edit : null;
    var rows = '';
    if (ed && ed.id === 'new') rows += editorPrev(ed);
    rows0.forEach(function (r, i) { rows += (ed && ed.id === r.id) ? editorPrev(ed) : itemPrev(r, i); });
    var body = rows ? '<ol class="list">' + rows + '</ol>' : emptyState(mdw(pdy) + ' の報告はまだありません。', true);
    var skip = skippedLabel(pdy, todayDate());
    var total = typeof S.day.prevHours === 'number' ? S.day.prevHours : sumHours(rows0);
    return '<section class="sec" aria-labelledby="h-prev"><div class="sec-hd">' +
      '<h2 class="sec-title" id="h-prev">前日の報告</h2><span class="sec-date">' + mdw(pdy) + '</span>' +
      (S.me.prevKind === '出勤土曜' ? '<span class="badge">出勤土曜</span>' : '') +
      (skip ? '<span class="badge is-cal" title="会社カレンダーの休日・祝日は前日に数えません">' + esc(skip) + '</span>' : '') +
      '<span class="sec-sp"></span>' + (reportRequired() ? hoursMeter(total) : '') +
      '<button class="btn btn-ghost btn-sm" data-act="add-prev" id="addPrev">' + I.plus + '追加</button></div>' + body + '</section>';
  }
  function stMark(cont, asButton, id, disabled) {
    var inner = '<i class="st-mark"></i>' + (cont ? '継続' : '完了');
    if (!asButton) return '<span class="st ' + (cont ? 'is-cont' : 'is-done') + '">' + inner + '</span>';
    return '<button class="st ' + (cont ? 'is-cont' : 'is-done') + '" data-act="toggle-cont" data-id="' + esc(id) + '" aria-pressed="' + !cont + '"' + (disabled ? ' disabled' : '') +
      ' title="押すと 継続 / 完了 を切り替えます">' + inner + '</button>';
  }
  function hoursTag(h) { return hasHours(h) ? '<span class="tag tag-hours">' + fmtH(h) + '時間</span>' : ''; }
  function itemPrev(r, i) {
    var locked = !!r.submittedAt;
    var main = locked
      ? '<div class="item-main">'
      : '<div class="item-main" role="button" tabindex="0" data-act="edit-prev" data-id="' + esc(r.id) + '" aria-label="' + (i + 1) + ' 行目を直す">';
    var gy = gyomuText(r);
    return '<li class="item' + (locked ? ' is-locked' : '') + '">' +
      '<div class="item-num">' + (i + 1) + '</div>' + main + kobanLine(r) +
      '<p class="item-detail">' + esc(r.detail) + '</p>' +
      '<div class="item-meta">' + stMark(r.continued, !locked, r.id, false) + hoursTag(r.hours) +
      (!hasHours(r.hours) && r.legacyDuration ? '<span class="tag">' + esc(r.legacyDuration) + '</span>' : '') +
      (!reportRequired() ? '' : gy ? '<span class="tag">' + esc(gy) + '</span>' : '<span class="badge is-ng">業務が未選択</span>') +
      (locked ? '<span class="badge is-ok">' + I.lock + '提出済 <code>' + esc(hmOf(r.submittedAt)) + '</code></span>' : '') +
      '</div></div>' +
      '<div class="item-acts"><button class="icon-btn" data-act="copy-to-today" data-id="' + esc(r.id) + '" aria-label="本日の作業へコピー" title="本日の作業へコピー">' + I.toToday + '</button></div></li>';
  }
  /* 業務（作業工程）の欄。日報のある部署だけ。本日の作業では空でもよく、前日の報告へコピーすると一緒に運ばれる */
  function gyomuField(d, hint) {
    if (!reportRequired()) return '';
    var opts = '<option value="">選んでください</option>' + S.masters.gyomu.map(function (g) {
      return '<option value="' + esc(g.no) + '"' + (d.gyomuNo === g.no ? ' selected' : '') + ' title="' + esc(g.description || '') + '">' + esc(g.no + ' ' + g.name) + '</option>';
    }).join('');
    return '<div class="f-row"><label for="ed-gyomu">業務</label><select id="ed-gyomu" class="sel" data-f="gyomuNo">' + opts + '</select>' +
      '<span class="f-hint">' + esc(hint) + '</span></div>';
  }
  function editorPrev(ed) {
    var d = ed.draft;
    var len = (d.detail || '').length;
    return '<li class="editor" data-editor="prev" aria-label="前日の報告の入力">' +
      '<div class="f-row"><span class="f-label" id="lbl-cont">状態</span><div class="seg" role="radiogroup" aria-labelledby="lbl-cont">' +
      '<button type="button" role="radio" aria-checked="' + !!d.continued + '" data-act="pick-cont" data-v="1">継続</button>' +
      '<button type="button" role="radio" aria-checked="' + !d.continued + '" data-act="pick-cont" data-v="0">完了</button></div></div>' +
      '<div class="f-row"><label for="ed-koban">工番</label><span class="koban-box"><input id="ed-koban" class="inp is-code" data-f="kouban" value="' + esc(d.kouban) + '" placeholder="数字だけでも探せます（例 26179）" autocomplete="off" role="combobox" aria-autocomplete="list" aria-expanded="false" aria-controls="koban-sug">' +
      '<ul class="koban-sug" id="koban-sug" role="listbox" hidden></ul></span>' +
      '<span class="f-hint" data-hint="koban">' + esc(kobanHint(d.kouban)) + '</span></div>' +
      gyomuField(d, (S.me.user.dept || '') + 'の業務だけを出しています') +
      '<div class="f-row"><label for="ed-hours">時間</label><div class="stepper">' +
      '<button type="button" class="icon-btn" data-act="hours-step" data-v="-0.5" aria-label="0.5 時間へらす">−</button>' +
      '<input id="ed-hours" class="inp" type="number" min="0.5" max="24" step="0.5" data-f="hours" value="' + esc(d.hours) + '">' +
      '<button type="button" class="icon-btn" data-act="hours-step" data-v="0.5" aria-label="0.5 時間ふやす">＋</button><span class="stepper-unit">時間（0.5 刻み）</span></div>' +
      (reportRequired() ? '' : '<span class="f-hint">空のままでもかまいません（メールに時間を書きません）</span>') + '</div>' +
      '<div class="f-row"><label for="ed-detail">作業内容</label><div class="ta-wrap"><textarea id="ed-detail" class="ta" data-f="detail" maxlength="500" rows="2">' + esc(d.detail) + '</textarea>' +
      '<span class="count' + (len >= 500 ? ' is-over' : '') + '" data-count>' + len + ' / 500</span></div></div>' +
      edFooter(ed, 'Enter で保存・Esc で取り消し') + '</li>';
  }

  /* ---------- これまでの記録（見るだけ。行を本日にコピーすることだけできる） ---------- */
  var PAGE = 14;
  function histIndex(d) {
    var days = S.hist.days;
    for (var i = 0; i < days.length; i++) if (days[i].date === d) return i;
    return -1;
  }
  function renderHistory() {
    var H = S.hist;
    if (!H.loaded) return '<section class="sec"><div class="hist-loading"><div class="spinner" aria-label="読み込み中"></div></div></section>';
    if (!H.days.length) return '<section class="sec">' + emptyState('まだ記録がありません。', true) + '</section>';
    var D = H.date; var idx = histIndex(D);
    var page = Math.max(0, Math.floor(Math.max(idx, 0) / PAGE));
    var slice = H.days.slice(page * PAGE, page * PAGE + PAGE).slice().reverse();   // 古い → 新しい
    var rr = reportRequired();
    var strip = slice.map(function (x) {
      var dot = !rr || x.submitted === null || x.submitted === undefined ? ' is-none' : (x.submitted ? '' : ' is-unsub');
      var lab = rr ? (x.submitted === true ? '日報 提出済' : x.submitted === false ? '日報 未提出' : '') : '出勤日';
      if (x.kind === '出勤土曜') lab = '出勤土曜 ' + lab;
      return '<button class="day' + dot + '" data-act="hist-pick" data-v="' + esc(x.date) + '" aria-pressed="' + (x.date === D) + '"' +
        ' aria-label="' + mdw(x.date) + ' ' + esc(lab) + '" title="' + mdw(x.date) + ' ' + esc(lab) + '"><b>' + pd(x.date).getDate() + '</b>' + dow(x.date) + '<i></i></button>';
    }).join('');
    var olderOk = idx < H.days.length - 1 || !!H.nextBefore;
    var newerOk = idx > 0;
    var olderPageOk = (page + 1) * PAGE < H.days.length || !!H.nextBefore;
    var kind = idx >= 0 ? H.days[idx].kind : null;
    var nav = '<section class="sec" aria-label="日付を選ぶ"><div class="hist-nav">' +
      '<button class="icon-btn" data-act="hist-step" data-v="1" aria-label="前の出勤日"' + (olderOk && !H.loading ? '' : ' disabled') + '>' + I.left + '</button>' +
      '<span class="hist-date" aria-live="polite">' + (D ? mdw(D) : '') + '</span>' +
      '<button class="icon-btn" data-act="hist-step" data-v="-1" aria-label="次の出勤日"' + (newerOk ? '' : ' disabled') + '>' + I.right + '</button>' +
      (kind === '出勤土曜' ? '<span class="badge">出勤土曜</span>' : '') +
      (D && D.slice(0, 4) !== todayDate().slice(0, 4) ? '<span class="badge is-cal">' + esc(D.slice(0, 4)) + ' 年</span>' : '') +
      '<span class="sec-sp"></span><span class="badge is-cal">見るだけ</span></div>' +
      '<div class="days' + (rr ? '' : ' no-dots') + '" style="grid-template-columns:repeat(' + Math.max(slice.length, 1) + ',minmax(0,1fr))">' + strip + '</div>' +
      '<div class="hist-more"><div class="legend">' + (rr ? '<span><i style="background:var(--ok)"></i>日報 提出済</span><span><i style="background:var(--warm)"></i>日報 未提出</span>' : '<span>出勤日だけを並べています</span>') + '</div>' +
      '<button class="btn btn-quiet btn-sm" data-act="hist-page" data-v="1"' + (olderPageOk && !H.loading ? '' : ' disabled') + '>' + I.left + '前の 2 週間</button>' +
      '<button class="btn btn-quiet btn-sm" data-act="hist-page" data-v="-1"' + (page > 0 ? '' : ' disabled') + '>次の 2 週間' + I.right + '</button>' +
      '<label class="hist-jump">日付で開く<input type="date" class="inp" id="hist-jump" data-act-change="hist-jump" max="' + esc(todayDate()) + '" value="' + esc(D || '') + '" aria-label="日付を選んで開く"></label></div>' +
      (H.jumpErr ? '<p class="ed-err" role="alert">' + esc(H.jumpErr) + '</p>' : '') +
      (H.loading ? '<div class="hist-loading"><div class="spinner" aria-label="読み込み中"></div></div>' : '') + '</section>';

    var rec = D ? H.cache[D] : null;
    if (!rec) return nav + '<section class="sec"><div class="hist-loading"><div class="spinner" aria-label="読み込み中"></div></div></section>';
    if (rec.error) return nav + '<section class="sec"><div class="notice is-ng" role="alert">' + I.warn + '<p>' + esc(rec.error) + '</p></div></section>';

    var todayList = (rec.today || []).length ? '<ol class="list">' + rec.today.map(function (it, i) {
      return '<li class="item"><div class="item-num">' + (i + 1) + '</div><div class="item-main">' + kobanLine(it) +
        '<p class="item-detail">' + esc(it.detail) + '</p><div class="item-meta"><span class="tag tag-hours">' + esc(durText(it)) + '</span></div></div>' +
        '<div class="item-acts">' + copyBtn(it.id) + '</div></li>';
    }).join('') + '</ol>' : emptyState('この日の作業内容はありません。', true);
    var secToday = '<section class="sec" aria-labelledby="h-h-today"><div class="sec-hd"><h2 class="sec-title" id="h-h-today">この日の作業内容</h2>' +
      '<span class="sec-date">' + mdw(D) + '</span></div>' + todayList + '</section>';

    var prevList = (rec.prev || []).length ? '<ol class="list">' + rec.prev.map(function (r, i) {
      var gy = gyomuText(r);
      return '<li class="item"><div class="item-num">' + (i + 1) + '</div><div class="item-main">' + kobanLine(r) +
        '<p class="item-detail">' + esc(r.detail) + '</p><div class="item-meta">' + stMark(r.continued, false) + hoursTag(r.hours) +
        (!hasHours(r.hours) && r.legacyDuration ? '<span class="tag">' + esc(r.legacyDuration) + '</span>' : '') +
        (rr && gy ? '<span class="tag">' + esc(gy) + '</span>' : '') + '</div></div>' +
        '<div class="item-acts">' + copyBtn(r.id) + '</div></li>';
    }).join('') + '</ol>' : emptyState('この日の報告はありません。', true);
    var sub = rec.submission;
    var subBadge = !rr ? '' : sub && sub.status === 'sent'
      ? '<span class="badge is-ok">' + I.lock + '提出済 <code>' + esc(whenOf(sub.submittedAt, D)) + '</code></span>'
      : sub && sub.status === 'pending' ? '<span class="badge is-info">送信中</span>'
      : '<span class="badge is-warn">' + I.warn + '未提出</span>';
    var secPrev = '<section class="sec" aria-labelledby="h-h-prev"><div class="sec-hd"><h2 class="sec-title" id="h-h-prev">前日の報告</h2>' +
      '<span class="sec-date">' + (rec.prevDate ? mdw(rec.prevDate) + ' 分' : '') + '</span>' + subBadge + '<span class="sec-sp"></span>' +
      (rr ? hoursMeter(sumHours(rec.prev || [])) : '') + '</div>' + prevList + '</section>';

    var mails = (rec.mail || []).slice().sort(function (a, b) { return String(a.createdAt).localeCompare(String(b.createdAt)); });
    var last = mails.length ? mails[mails.length - 1] : null;
    var mailBadge = last
      ? '<span class="badge ' + mailCls(last.status) + '">' + esc(MAIL_LABEL[last.status] || last.status) + ' <code>' + esc(whenOf(last.processedAt || last.createdAt, D)) + '</code></span>'
      : '<span class="badge is-cal">送っていません</span>';
    var mailBody = '';
    if (last) {
      var hist = mails.length > 1 ? '（' + mails.map(function (m) { return whenOf(m.createdAt, D) + ' ' + (MAIL_LABEL[m.status] || m.status); }).join(' → ') + '）' : '';
      mailBody = '<p class="mail-meta" title="' + esc((last.to || []).join(', ')) + '">件名：' + esc(last.subject || '') + '・宛先 ' + (last.to || []).length + ' 名' + esc(hist) + '</p>' +
        (H.mailOpen ? '<pre class="mail-pre" tabindex="0" aria-label="この日のメール本文">' + esc(last.body || '') + '</pre>' : '');
    }
    var secMail = '<section class="sec" aria-labelledby="h-h-mail"><div class="sec-hd"><h2 class="sec-title" id="h-h-mail">メール</h2>' + mailBadge +
      '<span class="sec-sp"></span>' + (last ? '<button class="btn btn-ghost btn-sm" data-act="hist-mail" aria-expanded="' + H.mailOpen + '">' + (H.mailOpen ? '本文を閉じる' : '本文を見る') + '</button>' : '') +
      '</div>' + mailBody + '</section>';
    return nav + secToday + secPrev + secMail;
  }
  function copyBtn(id) {
    return '<button class="btn btn-quiet btn-sm copy-btn" data-act="hist-copy" data-id="' + esc(id) + '" title="この内容を本日の作業にコピー">' + I.toToday + '本日へ</button>';
  }
  function mailCls(st) { return st === 'failed' ? 'is-ng' : st === 'uncertain' ? 'is-warn' : MAIL_BUSY[st] ? 'is-warn' : 'is-ok'; }

  function histOpen() {
    var H = S.hist;
    if (H.loaded || H.loading) { if (H.date) histLoadDay(H.date); return; }
    H.loading = true;
    api('GET', '/api/history?limit=' + PAGE).then(function (r) {
      H.days = (r.data && r.data.days) || []; H.nextBefore = r.data ? r.data.nextBefore || null : null;
      H.loaded = true; H.loading = false;
      var pick = null;
      for (var i = 0; i < H.days.length; i++) if (H.days[i].date < todayDate()) { pick = H.days[i].date; break; }
      H.date = pick || (H.days[0] && H.days[0].date) || null;
      render();
      if (H.date) histLoadDay(H.date);
    }, function (err) {
      H.loading = false; H.loaded = true; H.jumpErr = errText(err, '記録を読めませんでした。'); render();
    });
  }
  function histMore() {
    var H = S.hist;
    if (!H.nextBefore || H.loading) return Promise.resolve(false);
    H.loading = true; render();
    return api('GET', '/api/history?before=' + encodeURIComponent(H.nextBefore) + '&limit=' + PAGE).then(function (r) {
      var seen = {}; H.days.forEach(function (x) { seen[x.date] = 1; });
      ((r.data && r.data.days) || []).forEach(function (x) { if (!seen[x.date]) H.days.push(x); });
      H.nextBefore = r.data ? r.data.nextBefore || null : null;
      H.loading = false;
      return true;
    }, function (err) {
      H.loading = false; toast(errText(err, '記録を読めませんでした。'), true); render();
      return false;
    });
  }
  function histLoadDay(d, force) {
    var H = S.hist;
    if (H.cache[d] && !force && !H.cache[d].error) return;
    api('GET', '/api/day?date=' + encodeURIComponent(d)).then(function (r) {
      H.cache[d] = r.data; if (S.view === 'history') render();
    }, function (err) {
      H.cache[d] = { error: errText(err, 'この日の記録を読めませんでした。') }; if (S.view === 'history') render();
    });
  }
  function histSelect(d) {
    S.hist.date = d; S.hist.mailOpen = false; S.hist.jumpErr = '';
    render(); histLoadDay(d);
  }
  /* dir=1 は古い方へ、-1 は新しい方へ */
  function histStep(dir) {
    var H = S.hist; var i = histIndex(H.date) + dir;
    if (i < 0) return;
    if (i < H.days.length) { histSelect(H.days[i].date); return; }
    histMore().then(function (ok) { if (ok && i < H.days.length) histSelect(H.days[i].date); else render(); });
  }
  function histPage(dir) {
    var H = S.hist; var idx = Math.max(0, histIndex(H.date));
    var page = Math.floor(idx / PAGE) + dir;
    if (page < 0) return;
    var go = function () {
      var j = Math.min(H.days.length - 1, page * PAGE + (dir > 0 ? 0 : PAGE - 1));
      if (j >= page * PAGE && j >= 0) histSelect(H.days[j].date); else render();
    };
    if (page * PAGE < H.days.length) go(); else histMore().then(go);
  }
  /* 日付を選んで開く。その日まで記録を読み進める（稼働日でなければ、その前の稼働日を開く） */
  function histJump(d) {
    var H = S.hist;
    if (!/^\d{4}-\d{2}-\d{2}$/.test(d)) return;
    if (d > todayDate()) { H.jumpErr = '今日より先の日は選べません。'; render(); return; }
    H.jumpErr = '';
    var guard = 0;
    var step = function () {
      var oldest = H.days.length ? H.days[H.days.length - 1].date : null;
      if ((oldest && oldest <= d) || !H.nextBefore || guard++ > 60) {
        var hit = null;
        for (var i = 0; i < H.days.length; i++) if (H.days[i].date <= d) { hit = H.days[i].date; break; }
        if (!hit) { H.jumpErr = 'その日より前の記録はありません。'; render(); return; }
        if (hit !== d) toast(mdw(d) + ' は出勤日ではないため、' + mdw(hit) + ' を開きました');
        histSelect(hit); return;
      }
      histMore().then(function (ok) { if (ok) step(); else render(); });
    };
    step();
  }

  /* ---------- 下のボタン列と状態の行 ---------- */
  function lastMail() {
    var m = (S.day.mail || []).slice().sort(function (a, b) { return String(a.createdAt).localeCompare(String(b.createdAt)); });
    return m.length ? m[m.length - 1] : null;
  }
  function renderActions() {
    var lm = lastMail();
    var mailSub = lm ? (MAIL_LABEL[lm.status] || lm.status) : '本文を確かめて送る';
    var ai = '<button class="act" data-act="open-ai" id="actAi">' + I.spark + '<span class="act-txt">AI 補助<span class="act-sub">文から行を作る</span></span></button>';
    if (!reportRequired()) {
      return '<nav class="actions is-two" aria-label="おもな操作">' + ai +
        '<button class="act is-primary" data-act="open-mail" id="actMail">' + I.mail + '<span class="act-txt">メール<span class="act-sub">' + esc(mailSub) + '</span></span></button></nav>';
    }
    var unsub = submitRows('prev');
    var unsubToday = isTodayView() ? submitRows('today') : [];
    var sub = S.day.submission;
    var submitBtn;
    if (unsub.length === 0 && !sub && unsubToday.length > 0) {
      // 前日の報告が無く、今日の行がある: 当日の分を出せる（押すと今日／前日を選ぶ）
      submitBtn = '<button class="act is-primary" data-act="open-submit" id="actSubmit">' + I.send + '<span class="act-txt">日報を提出' +
        '<span class="act-sub">' + esc(md(todayDate()) + ' 分・' + unsubToday.length + ' 行・' + fmtH(sumHours(unsubToday)) + '時間') + '</span></span></button>';
    } else if (sub && sub.status === 'pending') {
      submitBtn = '<button class="act" data-act="open-submit" id="actSubmit">' + I.send + '<span class="act-txt">日報を送信中<span class="act-sub">作業日報アプリへ送っています</span></span></button>';
    } else if (sub && sub.status === 'sent' && unsub.length === 0) {
      submitBtn = '<button class="act is-done" data-act="open-submit" id="actSubmit">' + I.check + '<span class="act-txt">日報は提出済<span class="act-sub">' + esc(hmOf(sub.submittedAt)) + ' に送りました' + (unsubToday.length ? '・今日の分も出せます' : '') + '</span></span></button>';
    } else {
      var label = sub && sub.status === 'sent' ? '追加分を提出' : '日報を提出';
      var subTxt = sub && sub.status === 'failed' ? '前回は送れませんでした' : md(prevDate()) + ' 分・' + unsub.length + ' 行・' + fmtH(sumHours(unsub)) + '時間';
      submitBtn = '<button class="act is-primary" data-act="open-submit" id="actSubmit">' + I.send + '<span class="act-txt">' + label +
        '<span class="act-sub">' + esc(subTxt) + '</span></span></button>';
    }
    return '<nav class="actions" aria-label="おもな操作">' + ai +
      '<button class="act" data-act="open-mail" id="actMail">' + I.mail + '<span class="act-txt">メール<span class="act-sub">' + esc(mailSub) + '</span></span></button>' +
      submitBtn + '</nav>';
  }
  /* Outlook の状態: PC のアプリからの知らせ（tt-host）が最優先。なければ /api/me の device を見る */
  function outlookState() {
    var h = S.host.outlook;
    if (h) return { ok: !!h.ok, email: h.email || '', text: h.ok ? '' : 'Outlook 停止中' };
    var dv = S.me && S.me.device;
    if (!dv) return { ok: false, email: '', text: 'PC のアプリ 未登録' };
    var seen = dv.lastSeenAt ? Date.parse(dv.lastSeenAt) : NaN;
    if (!(seen > 0) || Date.now() - seen > 3 * 60 * 1000) return { ok: false, email: dv.outlookEmail || '', text: 'PC のアプリ 連絡なし' };
    if (!dv.outlookOk) return { ok: false, email: dv.outlookEmail || '', text: 'Outlook 停止中' };
    return { ok: true, email: dv.outlookEmail || '', text: '' };
  }
  function renderStatus() {
    var srv = S.conn.server
      ? '<span><i class="dot"></i>サーバー 接続中</span>'
      : '<span class="is-ng"><i class="dot"></i>サーバー 接続できません</span>';
    var o = outlookState();
    var ol = o.ok
      ? '<span><i class="dot"></i>Outlook <code class="ol-mail">' + esc(o.email) + '</code></span>'
      : '<span class="is-ng"><i class="dot"></i>' + esc(o.text) + '</span>';
    var sv = '<span>最終保存 <code>' + esc(S.lastSaved || '—') + '</code></span>';
    return '<footer class="status" aria-label="接続の状態">' + srv + ol + '<span class="st-sp"></span>' + sv + '</footer>';
  }

  /* ---------- シート ---------- */
  function sheetFrame(title, sub, body, foot) {
    return '<div class="layer" data-act="layer-close"><section class="sheet" role="dialog" aria-modal="true" aria-labelledby="sh-title">' +
      '<div class="sheet-hd"><div style="flex:1;min-width:0"><h2 id="sh-title">' + title + '</h2>' + (sub ? '<p>' + sub + '</p>' : '') + '</div>' +
      '<button class="icon-btn" data-act="close-sheet" aria-label="閉じる" id="sheetClose">' + I.x + '</button></div>' +
      '<div class="sheet-bd">' + body + '</div>' + (foot ? '<div class="sheet-ft">' + foot + '</div>' : '') + '</section></div>';
  }
  function renderSheet() {
    if (!S.sheet) return '';
    if (S.sheet.type === 'submit') return sheetSubmit();
    if (S.sheet.type === 'mail') return sheetMail();
    if (S.sheet.type === 'ai') return sheetAI();
    return '';
  }

  /* 日報の提出: 作業日報アプリは工番・業務・時間のどれも要る */
  function rowMissing(r) { return !r.kouban || !r.gyomuNo || !hasHours(r.hours); }
  /* 提出する分: 'today'（当日の分を帰る前に出す）か 'prev'（前日の報告。今までどおり） */
  function isTodayView() { return !!(S.day && S.me && S.day.date === S.me.today); }
  function submitRows(which) {
    return ((which === 'today' ? S.day.today : S.day.prev) || []).filter(function (r) { return !r.submittedAt; });
  }
  function submitDate(which) { return which === 'today' ? todayDate() : prevDate(); }
  function submitState(which) { return which === 'today' ? S.day.todaySubmission : S.day.submission; }
  function pickChoice(which, label) {
    var rows = submitRows(which), st = submitState(which), dy = submitDate(which);
    var note = rows.length ? rows.length + ' 行・' + fmtH(sumHours(rows)) + ' 時間'
      : st && st.status === 'sent' ? '提出済（' + hmOf(st.submittedAt) + '）'
      : st && st.status === 'pending' ? '送っています' : '行がありません';
    return '<button class="act' + (rows.length ? ' is-primary' : '') + '" data-act="submit-pick" data-v="' + which + '" id="submitPick-' + which + '"' +
      (rows.length ? '' : ' disabled') + ' style="width:100%;justify-content:flex-start">' + I.send +
      '<span class="act-txt">' + esc(label + ' ' + mdw(dy) + ' の分') + '<span class="act-sub">' + esc(note) + '</span></span></button>';
  }
  function sheetSubmit() {
    var sh = S.sheet;
    var title = '日報を提出';
    if (sh.phase === 'choose') {
      return sheetFrame(title, 'どちらの日の分を作業日報アプリへ送りますか', '<div style="flex:1;min-width:0;display:grid;gap:10px">' +
        pickChoice('today', '今日') + pickChoice('prev', '前日') +
        '<p class="f-hint" style="margin:2px 0 0">今日の分を出した行は、翌日「前日の報告」に写っても提出済みのままです（二重には送りません）。</p></div>',
        '<button class="btn btn-ghost" data-act="close-sheet" id="submitClose">取り消し</button>');
    }
    var which = sh.which || 'prev';
    var pdy = submitDate(which);
    var rows = submitRows(which);
    var sub = mdw(pdy) + ' 分を作業日報アプリへ送ります';
    var subm = submitState(which);
    if (sh.phase === 'sending') {
      return sheetFrame(title, sub, '<div class="result"><div class="spinner" aria-hidden="true"></div><h3>送っています…</h3><p>作業日報アプリに ' + rows.length + ' 行を登録しています。</p></div>', '');
    }
    if (sh.phase === 'done') {
      return sheetFrame(title, sub, '<div class="result"><span style="color:var(--ok)">' + I.check.replace('class="ico"', 'class="ico big"') + '</span><h3>提出しました</h3>' +
        '<p>作業日報アプリに ' + sh.count + ' 行を登録しました（' + esc(hmOf(sh.at)) + '）。<br>提出した行は鍵をかけ、直せないようにしました。</p></div>',
        '<button class="btn btn-primary" data-act="close-sheet" id="submitClose">閉じる</button>');
    }
    if (sh.phase === 'pending' || (subm && subm.status === 'pending' && sh.phase === 'confirm')) {
      return sheetFrame(title, sub, '<div class="result"><div class="spinner" aria-hidden="true"></div><h3>受け付けました</h3>' +
        '<p>作業日報アプリに届くまで、自動でくり返し送ります。<br>この画面を閉じてもかまいません。届いたら行に鍵がかかります。</p></div>',
        '<button class="btn btn-primary" data-act="close-sheet" id="submitClose">閉じる</button>');
    }
    if (sh.phase === 'fail') {
      return sheetFrame(title, sub, '<div class="notice is-ng" role="alert">' + I.warn + '<div><p><b>提出できませんでした。</b></p><p style="white-space:pre-wrap">' + esc(sh.error || '作業日報アプリにつながりませんでした。') + '</p><p>入力した内容は残っています。直してから、もう一度送ってください。</p></div></div>',
        '<button class="btn btn-ghost" data-act="close-sheet">閉じる</button><button class="btn btn-primary" data-act="do-submit" id="submitGo">' + I.retry + 'もう一度送る</button>');
    }
    if (!rows.length) {
      var msg = subm && subm.status === 'sent'
        ? mdw(pdy) + ' 分は ' + hmOf(subm.submittedAt) + ' に提出済みです。行を足すと、追加分だけを送れます。'
        : mdw(pdy) + ' の行がありません。' + (which === 'today' ? '「本日の作業内容」' : '「前日の報告」') + 'に行を足してから提出してください。';
      return sheetFrame(title, sub, '<div class="notice ' + (subm && subm.status === 'sent' ? 'is-ok' : 'is-warn') + '">' + (subm && subm.status === 'sent' ? I.check : I.warn) + '<p>' + esc(msg) + '</p></div>',
        '<button class="btn btn-primary" data-act="close-sheet" id="submitClose">閉じる</button>');
    }
    var narrow = isNarrow();
    var total = sumHours(rows);
    var missing = rows.filter(rowMissing);
    var tr = rows.map(function (r) {
      var miss = rowMissing(r);
      return '<tr' + (miss ? ' class="is-missing"' : '') + '>' + (narrow ? '' : '<td>' + md(pdy) + '</td>') +
        '<td>' + (!r.kouban ? '<b style="color:var(--ng)">未入力</b>' : '<code>' + esc(r.kouban) + '</code>') + '</td>' +
        '<td>' + (r.gyomuNo ? esc(gyomuText(r)) : '<b style="color:var(--ng)">未選択</b>') + '</td><td class="num">' + (hasHours(r.hours) ? fmtH(r.hours) : '<b style="color:var(--ng)">—</b>') + '</td><td><span class="note">' + esc(r.detail) + '</span></td></tr>';
    }).join('');
    var body = '<table class="tbl"><colgroup>' + (narrow ? '' : '<col style="width:44px">') + '<col style="width:72px"><col style="width:' + (narrow ? 96 : 128) + 'px"><col style="width:40px"><col></colgroup>' +
      '<thead><tr>' + (narrow ? '' : '<th>日付</th>') + '<th>工番</th><th>業務</th><th class="num">時間</th><th>備考</th></tr></thead><tbody>' + tr + '</tbody>' +
      '<tfoot><tr><td colspan="' + (narrow ? 2 : 3) + '">合計（' + rows.length + ' 行）</td><td class="num" style="color:' + (total < 8 ? 'var(--warn)' : 'var(--ink)') + '">' + fmtH(total) + '</td><td></td></tr></tfoot></table>';
    if (subm && subm.status === 'failed') body += '<div class="notice is-ng">' + I.warn + '<p>前回の提出は作業日報アプリに届きませんでした。もう一度提出してください。</p></div>';
    if (total < 8) body += '<div class="notice is-warn">' + I.warn + '<p>合計が 8 時間に足りません（あと ' + fmtH(8 - total) + ' 時間）。このまま提出もできます。</p></div>';
    if (missing.length) body += '<div class="notice is-ng" role="alert">' + I.warn + '<p>工番・業務・時間のどれかが入っていない行が ' + missing.length + ' 行あります。作業日報アプリには工番も要ります。直してから提出してください。</p></div>';
    var foot = '<button class="btn btn-ghost" data-act="close-sheet">取り消し</button>' +
      (missing.length ? '<button class="btn btn-primary" data-act="fix-missing" data-id="' + esc(missing[0].id) + '" id="fixMissing">行を直す</button>'
        : '<button class="btn btn-primary" data-act="do-submit" id="submitGo">' + I.send + '提出する</button>');
    return sheetFrame(title, sub, body, foot);
  }

  /* メール */
  function rcptName(email) {
    var sh = S.sheet;
    var p = (sh.pool || []).filter(function (x) { return x.email === email; })[0];
    return p ? p.name : email;
  }
  function sheetMail() {
    var sh = S.sheet;
    var o = outlookState();
    var from = o.ok
      ? '<span class="from">' + I.lock + esc((sh.preview && sh.preview.from && sh.preview.from.email) || o.email) + ' <small>（この PC の Outlook・固定）</small></span>'
      : '<span class="badge is-ng">' + esc(o.text) + '。PC のアプリと Outlook が動くと、たまった分を処理します。</span>' +
        (sh.preview && sh.preview.from ? ' <span class="from">' + esc(sh.preview.from.email) + '</span>' : '');
    var body;
    if (sh.loading) {
      body = '<div class="hist-loading"><div class="spinner" aria-label="本文を作っています"></div></div>';
    } else if (sh.error) {
      body = '<div class="notice is-ng" role="alert">' + I.warn + '<p>' + esc(sh.error) + '</p></div>' +
        '<div><button class="btn btn-ghost btn-sm" data-act="mail-reload">' + I.retry + 'もう一度読み込む</button></div>';
    } else {
      var removed = (sh.pool || []).filter(function (p) { return sh.to.indexOf(p.email) < 0; });
      var chips = sh.to.map(function (email) {
        var nm = rcptName(email);
        return '<span class="rcpt" title="' + esc(email) + '">' + esc(nm) +
          '<button data-act="rm-rcpt" data-v="' + esc(email) + '" aria-label="' + esc(nm) + ' を宛先から外す">' + I.x + '</button></span>';
      }).join('');
      var add = removed.length ? '<select class="rcpt-add" id="rcptAdd" data-act-change="add-rcpt" aria-label="宛先を戻す"><option value="">＋ 宛先を戻す</option>' +
        removed.map(function (p) { return '<option value="' + esc(p.email) + '">' + esc(p.name) + '</option>'; }).join('') + '</select>' : '';
      body = '<dl class="kv">' +
        '<dt>送信元</dt><dd>' + from + '</dd>' +
        '<dt>宛先</dt><dd><div class="rcpts">' + (chips || '<span class="badge is-ng">宛先がありません</span>') + add + '</div></dd>' +
        '<dt>件名</dt><dd class="subject">' + esc(sh.preview.subject) + '</dd>' +
        '<dt>方法</dt><dd><div class="seg" role="radiogroup" aria-label="送り方">' +
        '<button type="button" role="radio" aria-checked="' + (S.mailMode === 'draft') + '" data-act="mail-mode" data-v="draft" id="modeDraft">下書きを作る</button>' +
        '<button type="button" role="radio" aria-checked="' + (S.mailMode === 'send') + '" data-act="mail-mode" data-v="send" id="modeSend">すぐ送る</button></div></dd>' +
        '</dl>' +
        '<div><p class="block-label">本文（このとおりに作ります）</p><pre class="mail-pre" tabindex="0" aria-label="メール本文">' + esc(sh.preview.body) + '</pre></div>';
      if (sh.sendErr) body += '<div class="notice is-ng" role="alert">' + I.warn + '<p style="white-space:pre-wrap">' + esc(sh.sendErr) + '</p></div>';
    }
    var jobs = (S.day.mail || []).slice().sort(function (a, b) { return String(b.createdAt).localeCompare(String(a.createdAt)); });
    var q = jobs.map(function (m) {
      var wait = MAIL_BUSY[m.status] && !o.ok ? '・PC のアプリと Outlook の起動待ち' : '';
      var acts = '';
      if (m.status === 'failed') acts = '<button class="btn btn-ghost btn-sm" data-act="mail-retry" data-id="' + esc(m.id) + '"' + (sh.busy ? ' disabled' : '') + '>' + I.retry + '再送</button>';
      if (m.status === 'drafted' && hasHost()) acts = '<button class="btn btn-ghost btn-sm" data-act="open-outlook">' + I.window + 'Outlook を開く</button>';
      var note = m.status === 'uncertain' ? '・送れたか確かめています（管理者が決めます）' : '';
      return '<li data-job="' + esc(m.id) + '"><time>' + esc(hmOf(m.createdAt)) + '</time><span class="badge ' + mailCls(m.status) + '">' + esc(MAIL_LABEL[m.status] || m.status) + '</span>' +
        '<span class="q-msg">' + (m.mode === 'draft' ? '下書き' : 'すぐ送る') + '・宛先 ' + (m.to || []).length + ' 名' + wait + note + '</span>' + acts +
        (m.status === 'failed' && m.error ? '<span class="q-err">' + esc(m.error) + '</span>' : '') + '</li>';
    }).join('');
    if (q) body += '<div><p class="block-label">今日の処理</p><ul class="queue" aria-live="polite">' + q + '</ul></div>';
    var ready = !sh.loading && !sh.error;
    var go = S.mailMode === 'draft' ? I.mail + '下書きを作る' : I.send + '送信する';
    var foot = '<span class="ft-note">' + (S.mailMode === 'draft' ? 'Outlook の下書きに入ります。確かめてから送れます。' : 'Outlook からそのまま送ります。') + '</span>' +
      '<button class="btn btn-ghost" data-act="close-sheet">閉じる</button>' +
      '<button class="btn btn-primary' + (sh.busy ? ' btn-busy' : '') + '" data-act="mail-go" id="mailGo"' + (ready && sh.to.length && !sh.busy ? '' : ' disabled') + '>' + go + '</button>';
    return sheetFrame('メール', '本日の作業報告メールを Outlook で作ります', body, foot);
  }

  /* AI 補助 */
  var AI_SAMPLE = 'LW25041 ブレーキキャリパー 詳細設計 3時間\nLW25060 試験台の打合せ資料作成 午前\n設計変更 LW25038 ケース図面の修正 1.5h';
  function aiDur(p) {
    if (p.hoursLabel) return p.hoursLabel;
    if (hasHours(p.hours)) return fmtH(p.hours) + '時間';
    return '時間なし';
  }
  function sheetAI() {
    var sh = S.sheet;
    var parsed = sh.parsed || [];
    var list = parsed.length ? '<div><p class="block-label">読み取った行（追加する行に印を付けます）</p><ul class="parsed">' + parsed.map(function (p, i) {
      return '<li><label><input type="checkbox" id="ai-pick-' + i + '" data-act-change="ai-pick" data-i="' + i + '"' + (p.on ? ' checked' : '') + '>' +
        '<div>' + kobanLine(p) + '<p class="item-detail">' + esc(p.detail) + '</p><div class="p-meta">' +
        '<span class="tag tag-hours">' + esc(aiDur(p)) + '</span>' + stMark(p.continued !== false, false) + '</div></div></label></li>';
    }).join('') + '</ul></div>' : (sh.tried && !sh.error ? '<div class="notice is-warn">' + I.warn + '<p>行を読み取れませんでした。1 行に 1 つの作業を書いてください。</p></div>' : '');
    if (sh.unrecognized && sh.unrecognized.length) {
      list += '<div class="notice is-warn">' + I.warn + '<div><p>次のものは工番マスタに見つからないため、工番を空にしました。</p><ul class="p-unrec">' +
        sh.unrecognized.map(function (u) { return '<li>' + esc(typeof u === 'string' ? u : (u.text || u.kouban || JSON.stringify(u))) + '</li>'; }).join('') + '</ul></div></div>';
    }
    if (sh.error) list += '<div class="notice is-ng" role="alert">' + I.warn + '<p style="white-space:pre-wrap">' + esc(sh.error) + '</p></div>';
    var on = parsed.filter(function (p) { return p.on; }).length;
    var body = '<div><label class="block-label" for="ai-text">作業を文で書いてください（1 行に 1 つ）</label>' +
      '<textarea id="ai-text" class="ta" rows="4" data-s="text" placeholder="例: LW25041 キャリパー 詳細設計 3時間">' + esc(sh.text) + '</textarea>' +
      '<div style="display:flex;gap:6px;margin-top:6px"><button class="btn btn-quiet btn-sm" data-act="ai-sample" id="aiSample">例を入れる</button><span style="flex:1"></span>' +
      '<button class="btn btn-ghost btn-sm' + (sh.parsing ? ' btn-busy' : '') + '" data-act="ai-parse" id="aiParse"' + (sh.parsing || sh.adding ? ' disabled' : '') + '>' + I.spark + '読み取る</button></div></div>' + list;
    var dis = on && !sh.adding ? '' : ' disabled';
    var foot = '<span class="ft-note">' + (parsed.length ? on + ' 行を選んでいます' : 'Ctrl+Enter でも読み取れます') + '</span>' +
      '<button class="btn btn-ghost" data-act="ai-add" data-v="prev" id="aiAddPrev"' + dis + '>前日に追加</button>' +
      '<button class="btn btn-primary' + (sh.adding ? ' btn-busy' : '') + '" data-act="ai-add" data-v="today" id="aiAddToday"' + dis + '>本日に追加</button>';
    return sheetFrame('AI 補助', '書いた文を、作業の行に分けます', body, foot);
  }

  function renderConfirm() {
    if (!S.confirm) return '';
    return '<div class="layer is-center"><div class="dialog" role="alertdialog" aria-modal="true" aria-labelledby="cf-t" aria-describedby="cf-m">' +
      '<h2 id="cf-t">' + esc(S.confirm.title) + '</h2><p id="cf-m">' + esc(S.confirm.msg) + '</p>' +
      '<div class="row"><button class="btn btn-ghost" data-act="cf-no" id="cfNo">やめる</button>' +
      '<button class="btn btn-primary" data-act="cf-yes" id="cfYes" style="background:var(--ng);border-color:var(--ng)">' + esc(S.confirm.ok) + '</button></div></div></div>';
  }

  /* ---------- 操作 ---------- */
  function openEdit(list, id) {
    var d;
    if (id === 'new') {
      d = list === 'today'
        ? { kouban: '', gyomuNo: '', hours: 1, hoursLabel: '1時間', detail: '' }
        : { kouban: '', gyomuNo: '', hours: reportRequired() ? 1 : '', detail: '', continued: true };
    } else {
      var it = findItem(id); if (!it) return;
      if (it.submittedAt) { toast('提出済みの行は直せません'); render(); return; }
      d = { kouban: it.kouban || '', hours: hasHours(it.hours) ? Number(it.hours) : '', hoursLabel: it.hoursLabel || null, detail: it.detail || '', continued: !!it.continued, gyomuNo: it.gyomuNo || '' };
    }
    S.edit = { list: list, id: id, draft: d, err: '', idem: id === 'new' ? uuid() : null, saving: false };
    S.focus = id === 'new' ? '#ed-koban' : '#ed-detail';
    render();
  }
  function draftFrom(it) {
    return { kouban: it.kouban || '', hours: hasHours(it.hours) ? Number(it.hours) : '', hoursLabel: it.hoursLabel || null, detail: it.detail || '', continued: !!it.continued, gyomuNo: it.gyomuNo || '' };
  }
  function editError(ed, msg, focus) { ed.err = msg; ed.saving = false; if (focus) S.focus = focus; render(); }
  function saveEdit() {
    var ed = S.edit; if (!ed || ed.saving) return;
    var d = ed.draft;
    var detail = String(d.detail || '').trim();
    if (!detail) return editError(ed, '作業内容を入れてください。', '#ed-detail');
    if (detail.length > 500) return editError(ed, '作業内容は 500 文字までです。', '#ed-detail');
    var empty = d.hours === '' || d.hours == null;
    var emptyOk = ed.list === 'prev' && !reportRequired() && empty;
    var h = emptyOk ? null : half(d.hours);
    if (!emptyOk && !(h > 0)) return editError(ed, '時間は 0.5 以上で入れてください。', '#ed-hours');
    if (ed.list === 'today' && h > 12) return editError(ed, '1 日の作業なので、12 時間までで入れてください。', '#ed-hours');
    if (h != null && h > 24) return editError(ed, '時間は 24 時間までです。', '#ed-hours');
    var kouban = resolveKoban(d.kouban);
    if (kouban && S.masters.koban.length && !S.kobanMap[kouban]) return editError(ed, '工番 ' + kouban + ' は工番マスタにありません。候補から選ぶか、空（（一般作業））にしてください。', '#ed-koban');
    var label = ed.list === 'today' && d.hoursLabel && HOUR_CHIPS.some(function (c) { return c.label === d.hoursLabel && c.h === h; }) ? d.hoursLabel : null;
    var body = {
      kouban: kouban || null, detail: detail, hours: h, hoursLabel: label,
      continued: ed.list === 'prev' ? !!d.continued : false,
      gyomuNo: reportRequired() ? (d.gyomuNo || null) : null
    };
    var req;
    if (ed.id === 'new') {
      body.date = ed.list === 'today' ? todayDate() : prevDate();
      body.section = ed.list;
      req = api('POST', '/api/items', body, { idem: ed.idem });
    } else {
      var cur = findItem(ed.id);
      if (!cur) { S.edit = null; toast('この行はほかで削除されました', true); render(); return; }
      body.rowVersion = cur.rowVersion;
      req = api('PATCH', '/api/items/' + encodeURIComponent(ed.id), body);
    }
    ed.saving = true; ed.err = ''; render();
    req.then(function (r) {
      putItem(r.data); saved();
      if (S.edit === ed) S.edit = null;
      toast('保存しました'); render();
    }, function (err) {
      if (S.edit !== ed) return;
      if (err.status === 409 && err.data && err.data.item) {
        putItem(err.data.item); ed.draft = draftFrom(err.data.item);
        return editError(ed, 'ほかの画面で先に直されていたため、最新の内容に入れ替えました。もう一度直して保存してください。');
      }
      if (err.status === 423) { S.edit = null; toast('提出済みの行なので直せません', true); refreshDay(); return; }
      if (err.status === 404) { S.edit = null; dropItem(ed.id); toast('この行はほかで削除されました', true); render(); return; }
      editError(ed, errText(err, '保存できませんでした。'));
    });
  }
  function refreshDay() {
    return loadDay().then(function () { render(); schedulePoll(); }, function () { render(); });
  }
  function askConfirm(title, msg, ok, fn) { S.confirm = { title: title, msg: msg, ok: ok, fn: fn }; S.focus = '#cfNo'; render(); }
  function deleteItem(id) {
    var it = findItem(id); if (!it) return;
    var msg = '「' + it.detail + '」' + (it.section === 'prev' && hasHours(it.hours) ? '（' + fmtH(it.hours) + ' 時間）' : '') + 'を削除します。';
    askConfirm(it.section === 'prev' ? '報告の行を削除しますか' : '作業を削除しますか', msg, '削除する', function () {
      api('DELETE', '/api/items/' + encodeURIComponent(id) + '?rowVersion=' + encodeURIComponent(it.rowVersion)).then(function () {
        dropItem(id); if (S.edit && S.edit.id === id) S.edit = null; saved(); toast('削除しました'); render();
      }, function (err) {
        if (err.status === 409) { if (S.edit && S.edit.id === id) S.edit = null; toast('ほかの画面で先に直されていました。最新の内容を読み直しました', true); refreshDay(); return; }
        if (err.status === 423) { if (S.edit && S.edit.id === id) S.edit = null; toast('提出済みの行なので削除できません', true); refreshDay(); return; }
        if (err.status === 404) { dropItem(id); S.edit = null; toast('この行はすでに削除されていました'); render(); return; }
        toast(errText(err, '削除できませんでした。'), true); render();
      });
    });
  }
  function toggleCont(id) {
    var it = findItem(id); if (!it || it.submittedAt || it._busy) return;
    it._busy = true;
    api('PATCH', '/api/items/' + encodeURIComponent(id), { continued: !it.continued, rowVersion: it.rowVersion }).then(function (r) {
      putItem(r.data); saved(); render();
    }, function (err) {
      it._busy = false;
      if (err.status === 409 && err.data && err.data.item) { putItem(err.data.item); toast('ほかの画面で先に直されていました。最新の内容を出しています', true); render(); return; }
      if (err.status === 423) { toast('提出済みの行なので直せません', true); refreshDay(); return; }
      toast(errText(err, '切り替えられませんでした。'), true); render();
    });
  }
  function copyItem(id, to, fromHistory) {
    api('POST', '/api/items/' + encodeURIComponent(id) + '/copy', { to: to }, { idem: uuid() }).then(function (r) {
      if (r.data && r.data.duplicate) { toast(to === 'today' ? '同じ内容が本日の作業にすでにあります' : '同じ内容が前日の報告にすでにあります'); render(); return; }
      putItem(r.data); saved();
      if (fromHistory) toast('本日の作業にコピーしました（' + mdw(S.hist.date) + ' の内容）');
      else toast(to === 'prev' ? (reportRequired() ? '前日の報告にコピーしました（業務を選んでください）' : '前日の報告にコピーしました') : '本日の作業にコピーしました');
      render();
    }, function (err) { toast(errText(err, 'コピーできませんでした。'), true); render(); });
  }

  /* 日報の提出 */
  function openSubmit() {
    if (!reportRequired()) return;
    var choose = isTodayView();
    S.edit = null; S.sheet = { type: 'submit', phase: choose ? 'choose' : 'confirm', which: choose ? null : 'prev', idem: uuid() };
    if (choose) {
      S.focus = submitRows('prev').length || !submitRows('today').length ? '#submitPick-prev' : '#submitPick-today';
      if (!submitRows('prev').length && !submitRows('today').length) S.focus = '#submitClose';
      render(); return;
    }
    S.focus = '#submitGo'; render();
    if (!$('#submitGo', appEl)) { S.focus = '#fixMissing'; render(); }
    if (!$('#submitGo', appEl) && !$('#fixMissing', appEl)) { S.focus = '#submitClose'; render(); }
  }
  function pickSubmit(which) {
    var sh = S.sheet; if (!sh || sh.type !== 'submit' || sh.phase !== 'choose') return;
    if (!submitRows(which).length) return;
    sh.which = which; sh.phase = 'confirm';
    S.focus = '#submitGo'; render();
    if (!$('#submitGo', appEl)) { S.focus = '#fixMissing'; render(); }
  }
  function doSubmit() {
    var sh = S.sheet; if (!sh || sh.type !== 'submit' || sh.phase === 'sending' || sh.phase === 'choose') return;
    var which = sh.which || 'prev';
    var rows = submitRows(which);
    if (!rows.length) return;
    if (sh.phase === 'fail' && !sh.networkFail) sh.idem = uuid();   // 失敗と決まった後は新しい依頼として送る
    sh.phase = 'sending'; sh.count = rows.length; render();
    api('POST', '/api/report/submit', {
      date: submitDate(which), section: which,
      rows: rows.map(function (r) { return { itemId: r.id, kouban: r.kouban || null, gyomuNo: r.gyomuNo, hours: Number(r.hours), remark: r.detail }; })
    }, { idem: sh.idem }).then(function (r) {
      var res = r.data || {};
      if (S.sheet !== sh) { refreshDay(); return; }
      if (res.status === 'sent') { sh.phase = 'done'; sh.at = res.submittedAt; saved(); }
      else if (res.status === 'pending') { sh.phase = 'pending'; }
      else { sh.phase = 'fail'; sh.networkFail = false; sh.error = res.error ? String(res.error) : '作業日報アプリが受け付けませんでした。'; }
      if (S.edit && S.edit.list === which) S.edit = null;
      render(); refreshDay();
      if (sh.phase === 'done') S.focus = '#submitClose';
    }, function (err) {
      if (S.sheet !== sh) return;
      sh.phase = 'fail'; sh.networkFail = !!err.network;
      sh.error = errText(err, '提出できませんでした。');
      render(); refreshDay();
    });
  }

  /* メール */
  function openMail() {
    S.edit = null;
    S.sheet = { type: 'mail', loading: true, preview: null, to: [], pool: [], error: '', sendErr: '', busy: false, idem: uuid() };
    S.focus = '#sheetClose'; render();
    loadPreview(S.sheet);
  }
  function loadPreview(sh) {
    sh.loading = true; sh.error = '';
    api('GET', '/api/mail/preview?date=' + encodeURIComponent(todayDate())).then(function (r) {
      if (S.sheet !== sh) return;
      var p = r.data || {};
      sh.preview = { subject: p.subject || '', body: p.body || '', from: p.from || null };
      var pool = []; var seen = {};
      (p.to || []).concat(S.masters.recipients || []).forEach(function (x) {
        if (x && x.email && !seen[x.email]) { seen[x.email] = 1; pool.push({ name: x.name || x.email, email: x.email }); }
      });
      sh.pool = pool;
      sh.to = (p.to || []).map(function (x) { return x.email; });
      sh.loading = false;
      S.focus = '#mailGo'; render();
    }, function (err) {
      if (S.sheet !== sh) return;
      sh.loading = false; sh.error = errText(err, '本文を作れませんでした。'); render();
    });
  }
  /* 同じ日にすでに送った・送る途中のメールがあるのに「すぐ送る」を頼むときは、先に確かめる（二重に届かないように） */
  function mailGo(confirmed) {
    var sh = S.sheet; if (!sh || sh.type !== 'mail' || sh.busy || !sh.to.length) return;
    if (S.mailMode === 'send' && confirmed !== true) {
      var dupe = (S.day.mail || []).filter(function (m) { return m.status === 'pending' || m.status === 'claimed' || m.status === 'sent'; })[0];
      if (dupe) {
        askConfirm('もう一度送りますか', mdw(todayDate()) + ' のメールは「' + (MAIL_LABEL[dupe.status] || dupe.status) + '」です。もう一度頼むと、同じ報告が 2 通届きます。',
          'もう一度送る', function () { mailGo(true); });
        return;
      }
    }
    sh.busy = true; sh.sendErr = ''; render();
    api('POST', '/api/mail', { date: todayDate(), mode: S.mailMode, to: sh.to.slice() }, { idem: sh.idem }).then(function (r) {
      sh.busy = false; sh.idem = uuid();
      upsertMail(r.data);
      toHost({ type: 'mail-queued' });
      toast(S.mailMode === 'draft' ? '下書きの作成を Outlook に頼みました' : '送信を Outlook に頼みました');
      render(); schedulePoll(POLL_FAST);
    }, function (err) {
      sh.busy = false;
      if (!err.network) sh.idem = uuid();
      sh.sendErr = errText(err, 'メールを頼めませんでした。'); render();
    });
  }
  function mailRetry(id) {
    var sh = S.sheet; if (sh && sh.busy) return;
    if (sh) { sh.busy = true; render(); }
    api('POST', '/api/mail/' + encodeURIComponent(id) + '/retry', undefined, { idem: uuid() }).then(function (r) {
      if (sh) sh.busy = false;
      upsertMail(r.data); toHost({ type: 'mail-queued' });
      toast('もう一度 Outlook に頼みました'); render(); schedulePoll(POLL_FAST);
    }, function (err) {
      if (sh) sh.busy = false;
      toast(errText(err, '再送できませんでした。'), true); render();
    });
  }
  function upsertMail(job) {
    if (!job || !S.day) return;
    var list = S.day.mail || (S.day.mail = []);
    for (var i = 0; i < list.length; i++) if (list[i].id === job.id) { list[i] = job; return; }
    list.push(job);
  }

  /* AI 補助 */
  function aiParse() {
    var sh = S.sheet; if (!sh || sh.type !== 'ai' || sh.parsing) return;
    if (!String(sh.text || '').trim()) { sh.error = '読み取る文を書いてください。'; sh.parsed = null; S.focus = '#ai-text'; render(); return; }
    sh.parsing = true; sh.error = ''; render();
    api('POST', '/api/ai/parse', { text: sh.text, section: 'today' }).then(function (r) {
      if (S.sheet !== sh) return;
      var d = r.data || {};
      sh.parsed = (d.entries || []).map(function (e) {
        var k = normKoban(e.kouban);
        return { kouban: k, customer: e.customer || '', product: e.product || '', detail: e.detail || '', hours: e.hours, hoursLabel: e.hoursLabel || null, continued: e.continued !== false, on: true };
      });
      sh.unrecognized = d.unrecognized || [];
      sh.tried = true; sh.parsing = false; render();
    }, function (err) {
      if (S.sheet !== sh) return;
      sh.parsing = false; sh.tried = true; sh.parsed = null; sh.error = errText(err, '読み取れませんでした。'); render();
    });
  }
  function aiAdd(where) {
    var sh = S.sheet; if (!sh || sh.adding) return;
    var picked = (sh.parsed || []).filter(function (p) { return p.on; });
    if (!picked.length) return;
    sh.adding = true; sh.error = ''; render();
    var done = 0, errs = [];
    var chain = Promise.resolve();
    picked.forEach(function (p) {
      chain = chain.then(function () {
        var h = hasHours(p.hours) ? Math.min(where === 'today' ? 12 : 24, half(p.hours)) : (where === 'today' || reportRequired() ? 1 : null);
        var label = where === 'today' && p.hoursLabel && HOUR_CHIPS.some(function (c) { return c.label === p.hoursLabel && c.h === h; }) ? p.hoursLabel : null;
        return api('POST', '/api/items', {
          date: where === 'today' ? todayDate() : prevDate(), section: where,
          kouban: p.kouban || null, detail: p.detail, hours: h, hoursLabel: label,
          continued: where === 'prev' ? p.continued !== false : false, gyomuNo: null
        }, { idem: p.idem || (p.idem = uuid()) }).then(function (r) {
          putItem(r.data); done += 1; p.on = false;
        }, function (err) { errs.push(errText(err, '追加できませんでした。')); });
      });
    });
    chain.then(function () {
      sh.adding = false;
      if (done) saved();
      var where2 = where === 'today' ? '本日の作業' : '前日の報告';
      if (!errs.length) { S.sheet = null; toast(done + ' 行を' + where2 + 'に追加しました'); }
      else { sh.error = (done ? done + ' 行は追加しました。' : '') + '追加できなかった行があります。\n' + errs.join('\n'); }
      render();
    });
  }

  function closeTop() {
    if (S.confirm) { S.confirm = null; render(); return true; }
    if (S.sheet) {
      if (S.sheet.type === 'submit' && S.sheet.phase === 'sending') return true;
      S.sheet = null; render(); return true;
    }
    if (S.menu) { S.menu = false; S.focus = '#menuBtn'; render(); return true; }
    if (S.edit) { S.edit = null; render(); return true; }
    return false;
  }

  function reloadAll() {
    S.menu = false; S.hist.cache = {};
    var first = S.phase !== 'ready';
    if (first) { S.phase = 'boot'; appEl.innerHTML = '<div class="gate"><span class="lw-logo" aria-label="LINEWORKS">LINEWORKS<i></i></span><p>読み込んでいます…</p></div>'; }
    return start();
  }

  function onClick(e) {
    var el = e.target.closest('[data-act]');
    if (!el || !appEl.contains(el)) { if (S.menu && !e.target.closest('.menu')) { S.menu = false; render(); } return; }
    var act = el.getAttribute('data-act'); var id = el.getAttribute('data-id'); var v = el.getAttribute('data-v');
    if (act === 'layer-close') { if (e.target === el) closeTop(); return; }
    if (act !== 'menu' && S.menu && !el.closest('.menu')) S.menu = false;
    switch (act) {
      case 'pick-koban': { var ki = el.closest('.f-row').querySelector('#ed-koban'); if (ki) { pickKoban(ki, v || ''); ki.focus(); } break; }
      case 'menu': S.menu = !S.menu; if (S.menu) S.focus = '.menu button'; render(); break;
      case 'reload-all': reloadAll().then(function () { if (S.phase === 'ready') toast('最新の内容を読み直しました'); render(); }); break;
      case 'open-outlook': S.menu = false; toHost({ type: 'open-outlook' }); render(); break;
      case 'view':
        S.view = v; S.edit = null; S.resetScroll = true; S.focus = '#tab-' + v; render();
        if (v === 'history') histOpen();
        break;
      case 'hist-pick': histSelect(v); break;
      case 'hist-step': histStep(Number(v)); break;
      case 'hist-page': histPage(Number(v)); break;
      case 'hist-mail': S.hist.mailOpen = !S.hist.mailOpen; render(); break;
      case 'hist-copy': copyItem(id, 'today', true); break;
      case 'add-today': openEdit('today', 'new'); break;
      case 'edit-today': if (!(S.edit && S.edit.id === id)) openEdit('today', id); break;
      case 'add-prev': openEdit('prev', 'new'); break;
      case 'edit-prev': if (!(S.edit && S.edit.id === id)) openEdit('prev', id); break;
      case 'save-edit': saveEdit(); break;
      case 'cancel-edit': S.edit = null; render(); break;
      case 'del-item': deleteItem(id); break;
      case 'pick-dur': {
        if (!S.edit) break;
        var c = HOUR_CHIPS[Number(v)]; var dr = S.edit.draft; var edEl = el.closest('[data-editor]');
        dr.hoursLabel = c.label; dr.hours = c.h;
        edEl.querySelector('#ed-hours').value = c.h;
        refreshDur(edEl);
        break;
      }
      case 'pick-cont': {
        if (!S.edit) break;
        S.edit.draft.continued = v === '1';
        el.parentNode.querySelectorAll('button').forEach(function (b) { b.setAttribute('aria-checked', String(b === el)); });
        break;
      }
      case 'hours-step': {
        if (!S.edit) break;
        var inp = el.parentNode.querySelector('input');
        var max = S.edit.list === 'today' ? 12 : 24;
        var nv = Math.max(0.5, Math.min(max, half(inp.value || 0) + Number(v)));
        inp.value = nv; S.edit.draft.hours = nv;
        if (S.edit.list === 'today') { S.edit.draft.hoursLabel = null; refreshDur(el.closest('[data-editor]')); }
        break;
      }
      case 'toggle-cont': toggleCont(id); break;
      case 'copy-to-prev': copyItem(id, 'prev'); break;
      case 'copy-to-today': copyItem(id, 'today'); break;
      case 'open-submit': openSubmit(); break;
      case 'do-submit': doSubmit(); break;
      case 'submit-pick': pickSubmit(v); break;
      case 'fix-missing':
        S.sheet = null; openEdit((findItem(id) || {}).section === 'today' ? 'today' : 'prev', id);
        if (S.edit && reportRequired()) {
          var fx = findItem(id);
          S.focus = fx && !fx.kouban ? '#ed-koban' : fx && !fx.gyomuNo ? '#ed-gyomu' : '#ed-hours'; render();
        }
        break;
      case 'open-mail': openMail(); break;
      case 'mail-reload': if (S.sheet) loadPreview(S.sheet); render(); break;
      case 'rm-rcpt': if (S.sheet) { S.sheet.to = S.sheet.to.filter(function (x) { return x !== v; }); S.focus = '#rcptAdd'; render(); } break;
      case 'mail-mode': S.mailMode = v; render(); break;
      case 'mail-go': mailGo(); break;
      case 'mail-retry': mailRetry(id); break;
      case 'open-ai': S.edit = null; S.sheet = { type: 'ai', text: '', parsed: null, tried: false }; S.focus = '#ai-text'; render(); break;
      case 'ai-sample': S.sheet.text = AI_SAMPLE; S.focus = '#ai-text'; render(); break;
      case 'ai-parse': aiParse(); break;
      case 'ai-add': aiAdd(v); break;
      case 'close-sheet': S.sheet = null; render(); break;
      case 'cf-no': S.confirm = null; render(); break;
      case 'cf-yes': { var fn = S.confirm.fn; S.confirm = null; render(); fn(); break; }
      default: break;
    }
  }
  function refreshDur(ed) {
    var d = S.edit.draft;
    ed.querySelectorAll('[data-act="pick-dur"]').forEach(function (b) {
      b.setAttribute('aria-checked', String(HOUR_CHIPS[Number(b.getAttribute('data-v'))].label === d.hoursLabel));
    });
  }

  function onInput(e) {
    var t = e.target;
    var f = t.getAttribute('data-f');
    if (f && S.edit) {
      S.edit.draft[f] = t.value;
      var ed = t.closest('[data-editor]');
      if (f === 'kouban') { var h = ed.querySelector('[data-hint="koban"]'); if (h) h.textContent = kobanHint(t.value); showKobanSug(t, true); }
      if (f === 'hours' && S.edit.list === 'today') { S.edit.draft.hoursLabel = null; refreshDur(ed); }
      if (f === 'detail') { var c = ed.querySelector('[data-count]'); c.textContent = t.value.length + ' / 500'; c.classList.toggle('is-over', t.value.length >= 500); }
      return;
    }
    if (t.getAttribute('data-s') === 'text' && S.sheet && S.sheet.type === 'ai') { S.sheet.text = t.value; }
  }
  function onChange(e) {
    var t = e.target; var a = t.getAttribute('data-act-change');
    if (a === 'add-rcpt' && t.value && S.sheet) {
      var em = t.value;
      if (S.sheet.to.indexOf(em) < 0) S.sheet.to.push(em);
      var order = S.sheet.pool.map(function (p) { return p.email; });
      S.sheet.to.sort(function (x, y) { return order.indexOf(x) - order.indexOf(y); });
      S.focus = '#mailGo'; render();
    }
    if (a === 'ai-pick' && S.sheet && S.sheet.parsed) { S.sheet.parsed[Number(t.getAttribute('data-i'))].on = t.checked; render(); }
    if (a === 'hist-jump') histJump(t.value);
    if (t.getAttribute('data-f') === 'gyomuNo' && S.edit) S.edit.draft.gyomuNo = t.value;
  }
  function onKey(e) {
    /* 日本語の変換中の Enter / Esc は変換のためのもの */
    if (e.isComposing || e.keyCode === 229 || composing) return;
    if (S.phase !== 'ready') return;
    var t = e.target;
    if (t && t.id === 'ed-koban') {
      var ul = t.parentNode.querySelector('.koban-sug');
      var items = ul && !ul.hidden ? ul.querySelectorAll('li') : [];
      if (e.key === 'ArrowDown' && !items.length) { showKobanSug(t, true); e.preventDefault(); return; }
      if (items.length && (e.key === 'ArrowDown' || e.key === 'ArrowUp')) {
        var n = Number(ul.getAttribute('data-sel'));
        n = isNaN(n) || !ul.hasAttribute('data-sel') ? (e.key === 'ArrowDown' ? 0 : items.length - 1) : (n + (e.key === 'ArrowDown' ? 1 : items.length - 1)) % items.length;
        ul.setAttribute('data-sel', n);
        items.forEach(function (li, i) { li.setAttribute('aria-selected', String(i === n)); });
        items[n].scrollIntoView({ block: 'nearest' });
        if (items[n].id) t.setAttribute('aria-activedescendant', items[n].id);
        e.preventDefault(); return;
      }
      if (items.length && e.key === 'Enter' && ul.hasAttribute('data-sel')) {
        pickKoban(t, items[Number(ul.getAttribute('data-sel'))].getAttribute('data-v')); e.preventDefault(); return;
      }
      if (items.length && e.key === 'Escape') { showKobanSug(t, false); e.preventDefault(); return; }
    }
    if (e.key === 'Escape') { if (closeTop()) e.preventDefault(); return; }
    /* 行（role=button の div）は Enter / Space で開く */
    if ((e.key === 'Enter' || e.key === ' ') && t.getAttribute && t.getAttribute('role') === 'button' && t.tagName !== 'BUTTON' && t.hasAttribute('data-act')) {
      e.preventDefault(); t.click(); return;
    }
    if (e.key !== 'Enter') return;
    if (t.closest && t.closest('[data-editor]') && !e.shiftKey && t.tagName !== 'BUTTON') { e.preventDefault(); saveEdit(); return; }
    if (S.sheet && S.sheet.type === 'ai' && t.id === 'ai-text' && (e.ctrlKey || e.metaKey)) { e.preventDefault(); aiParse(); }
  }

  /* PC のアプリ → 画面（6 章） */
  function onHost(e) {
    var d = (e && e.detail) || {};
    if (d.type === 'outlook-status') {
      S.host.outlook = { ok: !!d.ok, email: d.email || '' };
      render();
    } else if (d.type === 'mail-result' && d.id) {
      var found = false;
      (S.day && S.day.mail || []).forEach(function (m) {
        if (m.id === d.id) { found = true; if (m.status !== d.status) { m.status = d.status; mailToast(d.status); } }
      });
      render();
      if (found || S.phase === 'ready') { loadDay().then(function () { render(); schedulePoll(); }, function () { /* 次の読み直しに任せる */ }); }
    }
  }

  /* ---------- 起動 ---------- */
  function start() {
    return loadMe().then(function () {
      return Promise.all([loadMasters(), loadDay()]);
    }).then(function () {
      S.phase = 'ready';
      checkNewVersion();
      toHost({ type: 'set-title', title: 'タスク管理 — ' + S.me.user.name });
      render();
      if (S.view === 'history') { S.hist.loaded = false; histOpen(); }
      schedulePoll();
    }, function (err) {
      if (err && err.status === 401) { showGate(); return; }
      if (S.phase === 'ready') { toast(errText(err, '読み直せませんでした。'), true); render(); return; }
      S.phase = 'down'; render();
      var b = $('#retryBoot'); if (b) b.focus();
    });
  }
  function boot() {
    appEl = $('#app');
    appEl.addEventListener('click', onClick);
    appEl.addEventListener('input', onInput);
    /* 工番の候補を押しても入力欄からフォーカスを外さない。欄を離れたら候補を閉じる */
    appEl.addEventListener('mousedown', function (e) { if (e.target.closest && e.target.closest('.koban-sug')) e.preventDefault(); });
    appEl.addEventListener('focusout', function (e) { if (e.target.id === 'ed-koban') showKobanSug(e.target, false); });
    appEl.addEventListener('focusin', function (e) { if (e.target.id === 'ed-koban' && e.target.value) showKobanSug(e.target, true); });
    appEl.addEventListener('change', onChange);
    appEl.addEventListener('compositionstart', function () { composing = true; });
    appEl.addEventListener('compositionend', function () {
      composing = false;
      if (renderWaiting) { renderWaiting = false; setTimeout(render, 0); }
    });
    document.addEventListener('keydown', onKey);
    document.addEventListener('click', function (e) { if (S.menu && e.target.isConnected && !appEl.contains(e.target)) { S.menu = false; render(); } });
    window.addEventListener('tt-host', onHost);
    document.addEventListener('visibilitychange', function () { if (!document.hidden && S.phase === 'ready') schedulePoll(0); });
    var narrow = isNarrow();
    window.addEventListener('resize', function () { var n = isNarrow(); if (n !== narrow) { narrow = n; render(); } });
    start();
  }

  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', boot); else boot();
})();
