/* Yakulingo V92.00 — 画面の状態管理・本体との通信・数値保護つき編集
   外部通信なし。本体（同一オリジン）とのみ通信する。 */
(function () {
  'use strict';

  var D = document;
  var R = D.documentElement;
  var RAW = window.__YAKU_BOOT__;
  var LIVE = !!(RAW && typeof RAW === 'object');
  var BOOT = LIVE ? RAW : {};
  var TOKEN = String(BOOT.token || '');
  var MAX_UPLOAD = Number(BOOT.maxUploadBytes) > 0 ? Number(BOOT.maxUploadBytes) : 104857600;

  var RUNNING = ['queued', 'extracting', 'translating_pass1', 'auditing_pass2', 'writing_openxml', 'verifying_openxml'];
  var DONE = ['completed', 'completed_incomplete'];
  var VALID = {
    direction: ['auto', 'ja_to_en', 'en_to_ja'],
    unitMode: ['oku', 'bn', '100M_yen'],
    overflowMode: ['wrap_and_report', 'allow_shrink_7pt'],
    register: ['auto', 'table', 'body']
  };
  var DIR_LABEL = { ja_to_en: '日→英', en_to_ja: '英→日' };
  var SYM = { ok: '✔', warn: '△', err: '✖' };

  function pick(key, v, dflt) { return VALID[key].indexOf(v) >= 0 ? v : dflt; }
  var bs = BOOT.settings || {};

  var S = {
    tab: R.getAttribute('data-tab') === 'text' ? 'text' : 'file',
    stage: 's1',
    closed: false,
    copilot: { state: R.getAttribute('data-copilot') || 'launching', message: (BOOT.copilot && BOOT.copilot.message) || '' },
    settings: {
      direction: pick('direction', bs.direction, 'auto'),
      unitMode: pick('unitMode', bs.unitMode, 'oku'),
      overflowMode: pick('overflowMode', bs.overflowMode, 'wrap_and_report')
    },
    register: 'auto',
    resumable: BOOT.resumableJob && BOOT.resumableJob.jobId ? BOOT.resumableJob : null,
    recent: Array.isArray(BOOT.recentJobs) ? BOOT.recentJobs.slice(0, 5) : [],
    s1Busy: false,
    useInputPicker: !LIVE,
    inspect: null,
    sources: [],
    selection: {},
    outputDirOverride: null,
    s2Busy: false,
    job: null,
    jobId: null,
    pollTimer: 0,
    pollFail: 0,
    progressSig: '',
    progressRows: {},
    s4: null,
    tx: { busy: false, res: null, sentText: '', stale: false, error: null },
    healthTimer: 0,
    healthFail: 0,
    authAsked: false
  };

  /* ================= 小道具 ================= */
  function $(id) { return D.getElementById(id); }

  function h(tag, props, kids) {
    var e = D.createElement(tag);
    var k, v, ev;
    if (props) {
      for (k in props) {
        if (!Object.prototype.hasOwnProperty.call(props, k)) { continue; }
        v = props[k];
        if (v === null || v === undefined || v === false) { continue; }
        if (k === 'class') { e.className = v; }
        else if (k === 'text') { e.textContent = v; }
        else if (k === 'on') { for (ev in v) { if (Object.prototype.hasOwnProperty.call(v, ev)) { e.addEventListener(ev, v[ev]); } } }
        else if (k === 'disabled' || k === 'hidden' || k === 'checked') { e[k] = !!v; }
        else { e.setAttribute(k, v === true ? '' : String(v)); }
      }
    }
    add(e, kids);
    return e;
  }
  function add(parent, kids) {
    if (kids === null || kids === undefined || kids === false) { return; }
    if (Array.isArray(kids)) { kids.forEach(function (c) { add(parent, c); }); return; }
    parent.appendChild(typeof kids === 'string' || typeof kids === 'number' ? D.createTextNode(String(kids)) : kids);
  }
  function clear(el) { while (el.firstChild) { el.removeChild(el.firstChild); } return el; }
  function mk(level) { return h('span', { class: 'mk mk-' + level, 'aria-hidden': 'true', text: SYM[level] || '' }); }
  function badge(level, text, plain) {
    return h('span', { class: 'badge' + (level ? ' b-' + level : '') + (plain ? ' b-plain' : '') }, [SYM[level] ? mk(level) : null, text]);
  }
  function btn(label, cls, fn, extra) {
    var p = { type: 'button', class: 'btn' + (cls ? ' ' + cls : ''), text: label, on: { click: fn } };
    var k;
    if (extra) { for (k in extra) { if (Object.prototype.hasOwnProperty.call(extra, k)) { p[k] = extra[k]; } } }
    return h('button', p);
  }

  function num(v) { var x = Number(v); return isFinite(x) ? x.toLocaleString('en-US') : '0'; }
  function pad2(x) { return (x < 10 ? '0' : '') + x; }
  function toDate(iso) { var d = iso ? new Date(iso) : null; return d && !isNaN(d.getTime()) ? d : null; }
  function hhmm(iso) { var d = toDate(iso); return d ? pad2(d.getHours()) + ':' + pad2(d.getMinutes()) : '--:--'; }
  function mdhm(iso) { var d = toDate(iso); return d ? pad2(d.getMonth() + 1) + '/' + pad2(d.getDate()) + ' ' + hhmm(iso) : '—'; }
  function baseName(p) { var s = String(p || ''); var i = Math.max(s.lastIndexOf('\\'), s.lastIndexOf('/')); return i >= 0 ? s.slice(i + 1) : s; }
  function dirName(p) { var s = String(p || ''); var i = Math.max(s.lastIndexOf('\\'), s.lastIndexOf('/')); return i >= 0 ? s.slice(0, i) : ''; }
  function samePath(a, b) { return String(a || '').replace(/[\\/]+$/, '').toLowerCase() === String(b || '').replace(/[\\/]+$/, '').toLowerCase(); }
  function prettyDir(p) { return /[\\/]Documents[\\/]Yakulingo[\\/]?$/i.test(String(p || '')) ? 'ドキュメント\\Yakulingo' : String(p || ''); }
  function sizeText(b) { var x = Number(b) || 0; return x >= 1048576 ? (x / 1048576).toFixed(1) + ' MB' : Math.max(1, Math.round(x / 1024)) + ' KB'; }
  function isRunning(st) { return RUNNING.indexOf(st) >= 0; }
  function isDone(st) { return DONE.indexOf(st) >= 0; }
  function store(key, val) {
    try {
      if (val === undefined) { var t = sessionStorage.getItem(key); return t ? JSON.parse(t) : null; }
      if (val === null) { sessionStorage.removeItem(key); } else { sessionStorage.setItem(key, JSON.stringify(val)); }
      return true;
    } catch (e) { return val === undefined ? null : false; }
  }

  /* 本体から届いた表示用の文に、内部向けの語が混ざっていたら既定文に置き換える */
  var INTERNAL_WORDS = /\b(TSV|OpenXML|CDP|JSON|API|HTTP|DOM|XML|SHA-?\d*|Pass ?[0-9])\b|checkpoint|⟦|⟪/;
  function safeText(s, fallback) {
    var t = typeof s === 'string' ? s.trim() : '';
    return t && !INTERNAL_WORDS.test(t) ? t : (fallback || '');
  }

  /* ================= 本体との通信 ================= */
  var ERR_TEXT = {
    ERR_AUTH_FORBIDDEN: '画面の有効期限が切れました。画面を再読み込みしてください。',
    ERR_FILE_UNSUPPORTED_FORMAT: 'この形式のファイルは翻訳できません。Excel で .xlsx（マクロ付きは .xlsm）に保存し直してください。',
    ERR_FILE_PASSWORD_PROTECTED: '開封パスワードが設定されたブックは翻訳できません。Excel でパスワードを解除したコピーを投入してください。',
    ERR_FILE_CORRUPT: 'ファイルを読み取れませんでした。Excel で開けるか確認し、開ける場合は別名で保存し直してからお試しください。',
    ERR_FILE_TOO_LARGE: 'ファイルが大きすぎます（1 ファイルの上限は ' + Math.round(MAX_UPLOAD / 1048576) + ' MB です）。',
    ERR_FILE_NOT_FOUND: 'ファイルが見つかりません。場所を確認して、もう一度選んでください。',
    ERR_NO_TRANSLATABLE_ITEMS: '選んだシートに翻訳する文字がありません。シートの選択を確認してください。',
    ERR_JOB_ALREADY_RUNNING: 'ほかのファイル翻訳が進行中です。完了してからお試しください。',
    ERR_OUTPUT_LOCKED_BY_EXCEL: 'このファイルは現在 Excel で開かれているため上書きできません。',
    ERR_REVIEW_NUMBER_MISSING: '原文の数値・符号が訳文から抜けているため、反映できません。数値を戻してからお試しください。',
    ERR_NUMERIC_MASK_LEAK: '数値を保護できない箇所が見つかったため、安全のため翻訳を止めました。数値は外部に送られていません。',
    ERR_COPILOT_SIGNIN_REQUIRED: 'Copilot へのサインインが必要です。',
    ERR_COPILOT_UNREACHABLE: 'Copilot に接続できませんでした。右上の表示が「準備完了」になってから、もう一度お試しください。',
    ERR_COPILOT_LIMIT: 'Copilot の利用上限に達しました。しばらく時間をおいてから、もう一度お試しください。',
    ERR_COPILOT_CAPTCHA: 'Copilot の画面でセキュリティ確認が求められています。Copilot 用の Edge の画面で確認を済ませてから、もう一度お試しください。',
    ERR_COPILOT_BUSY: 'Copilot が混雑しているため、応答を得られませんでした。少し待ってから、もう一度お試しください。',
    ERR_COPILOT_ERROR: 'Copilot の画面にエラーが表示されたため、中断しました。少し待ってからもう一度お試しください。続く場合は Copilot の画面を確認してください。',
    ERR_PATH_NOT_ALLOWED: 'このファイルは Yakulingo から開けません。翻訳結果のブックは、完了画面の［Excel で開く］から開いてください。',
    ERR_UPLOAD_LENGTH_REQUIRED: 'ファイルを受け取れませんでした。画面を再読み込みしてから、もう一度ファイルを選んでください。',
    ERR_OPENXML_INTEGRITY_FAILED: '仕上がりの検証で原本との違いが見つかったため、出力を中止しました。元のファイルは変更されていません。',
    ERR_NETWORK: 'アプリ本体と通信できませんでした。少し待ってから、もう一度お試しください。',
    ERR_PREVIEW: 'プレビュー表示のため、この操作は実行できません。Yakulingo を起動してお使いください。'
  };
  function errText(err) {
    var e = err || {};
    return ERR_TEXT[e.code] || safeText(e.message, '処理を完了できませんでした。もう一度お試しください。');
  }
  // サインイン・セキュリティ確認は Copilot 用の Edge 画面で利用者が済ませる必要がある。
  // その文言を出すすべての箇所で、画面を開くボタンを同じ名前で添える。
  function copilotFixAction(err) {
    var code = err && err.code;
    if (code === 'ERR_COPILOT_SIGNIN_REQUIRED') { return { label: 'サインイン画面を開く', fn: signin }; }
    if (code === 'ERR_COPILOT_CAPTCHA') { return { label: 'Copilot の画面を開く', fn: signin }; }
    return null;
  }

  function api(method, path, body, raw) {
    if (!LIVE) { return Promise.reject({ status: 0, code: 'ERR_PREVIEW', message: '', meta: {} }); }
    var headers = { 'X-Yaku-Session': TOKEN };
    var init = { method: method, headers: headers, cache: 'no-store', credentials: 'same-origin' };
    var k;
    if (raw) {
      init.body = raw.body;
      for (k in raw.headers) { if (Object.prototype.hasOwnProperty.call(raw.headers, k)) { headers[k] = raw.headers[k]; } }
    } else if (method !== 'GET') {
      headers['Content-Type'] = 'application/json';
      init.body = JSON.stringify(body || {});
    }
    return fetch(path, init).then(function (res) {
      return res.text().then(function (t) {
        var j = null;
        try { j = t ? JSON.parse(t) : null; } catch (e) { j = null; }
        if (res.ok && j && j.ok !== false) { store('yaku.reloaded', null); return j; }
        var e2 = (j && j.error) || {};
        var err = {
          status: res.status,
          code: e2.code || (res.status === 403 ? 'ERR_AUTH_FORBIDDEN' : 'ERR_STATUS_' + res.status),
          message: e2.message || '',
          meta: e2.meta || {}
        };
        if (err.code === 'ERR_AUTH_FORBIDDEN') { onAuthLost(); }
        throw err;
      });
    }, function () {
      throw { status: 0, code: 'ERR_NETWORK', message: '', meta: {} };
    });
  }

  function onAuthLost() {
    if (S.authAsked || S.closed) { return; }
    S.authAsked = true;
    if (store('yaku.reloaded') !== '1' && store('yaku.reloaded', '1')) { location.reload(); return; }
    dialog({
      title: '画面を更新してください',
      body: '安全のため、この画面の有効期限が切れました。［再読み込み］を押すと、直前の状態から続けられます。',
      ok: '再読み込み', single: true
    }).then(function () { location.reload(); });
  }

  /* ================= ダイアログ・お知らせ帯 ================= */
  var dlgDone = null;
  function dialog(o) {
    /* 開いているダイアログに重ねて呼ばれたら、先の呼び出しを「キャンセル」（false）で解決してから差し替える */
    if (dlgDone) { dlgDone(false); }
    return new Promise(function (resolve) {
      var d = $('dlg'), ok = $('dlgOk'), cancel = $('dlgCancel');
      $('dlgTitle').textContent = o.title || '';
      $('dlgBody').textContent = o.body || '';
      ok.textContent = o.ok || 'OK';
      cancel.textContent = o.cancel || 'キャンセル';
      cancel.hidden = !!o.single;
      function done(v) {
        if (dlgDone === done) { dlgDone = null; }
        ok.onclick = null; cancel.onclick = null; d.oncancel = null;
        if (d.open) { d.close(); }
        resolve(v);
      }
      dlgDone = done;
      ok.onclick = function () { done(true); };
      cancel.onclick = function () { done(false); };
      d.oncancel = function (e) { e.preventDefault(); done(!!o.single); };
      if (d.open) { d.close(); }
      if (typeof d.showModal === 'function') { d.showModal(); } else { d.setAttribute('open', ''); }
      (o.single ? ok : cancel).focus();
    });
  }
  function notify(title, body) { return dialog({ title: title, body: body, ok: '閉じる', single: true }); }

  function stripe(id, level, text, actions) {
    var el = clear($(id));
    if (!text) { el.hidden = true; return; }
    el.className = 'stripe s-' + level;
    el.setAttribute('role', level === 'err' ? 'alert' : 'status');
    add(el, [SYM[level] ? mk(level) : null, h('p', { text: text })]);
    (actions || []).forEach(function (a) { el.appendChild(btn(a.label, 'btn-sm', a.fn)); });
    el.appendChild(btn('閉じる', 'btn-sm btn-quiet', function () { stripe(id); }));
    el.hidden = false;
  }

  /* ================= ヘッダー：タブ・Copilot 状態・終了 ================= */
  function setTab(name, focus) {
    S.tab = name === 'text' ? 'text' : 'file';
    R.setAttribute('data-tab', S.tab);
    ['file', 'text'].forEach(function (t) {
      var b = $('tab-' + t), on = t === S.tab;
      b.setAttribute('aria-selected', on ? 'true' : 'false');
      b.tabIndex = on ? 0 : -1;
      if (on && focus) { b.focus(); }
    });
  }
  function setStage(st) {
    S.stage = st;
    R.setAttribute('data-stage', st);
  }

  function setCopilot(c) {
    if (!c || !c.state) { return; }
    var st = ['ready', 'launching', 'signin_required', 'error', 'mock'].indexOf(c.state) >= 0 ? c.state : 'launching';
    S.copilot = { state: st, message: safeText(c.message, '') };
    R.setAttribute('data-copilot', st);
    $('copStatus').title = S.copilot.message;
  }
  function copilotUsable() { return S.copilot.state === 'ready' || S.copilot.state === 'mock'; }

  function pollHealth() {
    clearTimeout(S.healthTimer);
    if (!LIVE || S.closed) { return; }
    api('GET', '/api/health').then(function (j) {
      S.healthFail = 0;
      setCopilot(j.copilot);
    }, function () {
      S.healthFail += 1;
      if (S.healthFail >= 3) { setCopilot({ state: 'error', message: 'アプリ本体と通信できません' }); }
    }).then(function () {
      if (S.closed) { return; }
      S.healthTimer = setTimeout(pollHealth, S.copilot.state === 'launching' ? 1500 : 5000);
    });
  }

  function signin() {
    return requestCopilot('/api/copilot/signin', 'Copilot の画面を開いています');
  }
  function reconnect() {
    return requestCopilot('/api/copilot/reconnect', '接続を確認中…');
  }
  function requestCopilot(path, message) {
    if (!LIVE) { notify('プレビュー表示です', ERR_TEXT.ERR_PREVIEW); return Promise.resolve(); }
    setCopilot({ state: 'launching', message: message });
    return api('POST', path, {}).then(function (j) {
      setCopilot(j.copilot);
      pollHealth();
    }, function (err) {
      if (err.code !== 'ERR_AUTH_FORBIDDEN') { setCopilot({ state: 'error', message: errText(err) }); }
    });
  }

  function showClosed() {
    S.closed = true;
    clearTimeout(S.healthTimer); clearTimeout(S.pollTimer);
    R.setAttribute('data-closed', '1');
    try { window.close(); } catch (e) { /* 閉じられない環境では案内表示のみ */ }
  }
  function requestQuit(force) {
    if (!LIVE) { notify('プレビュー表示です', ERR_TEXT.ERR_PREVIEW); return; }
    api('POST', '/api/shutdown', force ? { force: true } : {}).then(showClosed, function (err) {
      if (err.code === 'ERR_JOB_ALREADY_RUNNING' && !force) { confirmQuitRunning(); }
      else if (err.code === 'ERR_NETWORK') { showClosed(); }
      else if (err.code !== 'ERR_AUTH_FORBIDDEN') { notify('終了できませんでした', errText(err)); }
    });
  }
  function confirmQuitRunning() {
    dialog({
      title: '翻訳の途中です。中断して終了しますか？',
      body: 'ここまでに終わった分は保存されます。次回の起動時に［続きから再開］で残りを翻訳できます。',
      ok: '中断して終了', cancel: '翻訳を続ける'
    }).then(function (yes) { if (yes) { requestQuit(true); } });
  }
  function onQuit() {
    if (S.job && S.jobId && isRunning(S.job.status)) { confirmQuitRunning(); } else { requestQuit(false); }
  }

  /* ================= 設定（翻訳方向・単位・枠・文体） ================= */
  function resolvedDirection() {
    if (S.settings.direction !== 'auto') { return S.settings.direction; }
    return S.inspect && DIR_LABEL[S.inspect.detectedDirection] ? S.inspect.detectedDirection : 'ja_to_en';
  }
  function syncSettingsUI() {
    Array.prototype.forEach.call(D.querySelectorAll('[data-setting]'), function (group) {
      var key = group.getAttribute('data-setting');
      var val = key === 'register' ? S.register : S.settings[key];
      var inS2 = !!group.closest('.s2-rail');
      var off = key === 'unitMode' && (inS2 ? resolvedDirection() === 'en_to_ja' : S.settings.direction === 'en_to_ja');
      Array.prototype.forEach.call(group.querySelectorAll('input[type="radio"]'), function (r) {
        r.checked = r.value === val;
        r.disabled = off;
      });
    });
    var det = S.inspect && DIR_LABEL[S.inspect.detectedDirection] ? DIR_LABEL[S.inspect.detectedDirection] : '';
    var dh = $('s2DirHint');
    if (S.settings.direction === 'auto') { dh.textContent = det ? '自動判定の結果：' + det : '既定：日→英'; }
    else { dh.textContent = '手動で指定中' + (det ? '（自動判定の結果：' + det + '）' : ''); }
    var uh = $('s2UnitHint');
    uh.className = 'field-hint';
    if (resolvedDirection() === 'en_to_ja') { uh.textContent = '英→日のときは使いません。'; }
    else if (S.settings.unitMode === 'bn') {
      uh.textContent = '例：12億円 → 1.2bn。表の単位見出しは、表の数値を変えないため (100M yen) と表記します。';
      uh.className = 'field-hint h-warn';
    }
    else if (S.settings.unitMode === '100M_yen') { uh.textContent = '例：12億円 → 12 (100M yen)'; }
    else { uh.textContent = '例：12億円 → 12 oku（既定）'; }
  }
  function onSettingChange(e) {
    var t = e.target;
    if (!t || t.type !== 'radio') { return; }
    var group = t.closest('[data-setting]');
    if (!group) { return; }
    var key = group.getAttribute('data-setting');
    if (VALID[key].indexOf(t.value) < 0) { return; }
    if (key === 'register') { S.register = t.value; syncSettingsUI(); markTxStale(); return; }
    S.settings[key] = t.value;
    syncSettingsUI();
    if (S.inspect) { updateS2Summary(); }
    if (key === 'direction') { reinspectForDirection(); }
    markTxStale();
    var body = {}; body[key] = t.value;
    api('POST', '/api/settings', body).catch(function () { /* 保存できなくても今回の翻訳には反映される */ });
  }

  /* ================= S1：ホーム ================= */
  function setS1Msg(level, text, action) {
    var el = clear($('s1Msg'));
    el.className = 'drop-msg' + (level === 'err' || level === 'warn' ? ' m-' + level : '');
    if (!text) { return; }
    add(el, [SYM[level] ? mk(level) : null, text, action ? btn(action.label, 'btn-sm', action.fn) : null]);
  }
  function setS1Busy(on) {
    S.s1Busy = on;
    $('btnPick').disabled = on; $('btnPath').disabled = on; $('btnResume').disabled = on; $('btnDiscard').disabled = on;
  }
  function s1Fail(err) {
    setS1Busy(false);
    if (err.code === 'ERR_AUTH_FORBIDDEN') { return; }
    if (err.code === 'ERR_COPILOT_SIGNIN_REQUIRED') {
      setS1Msg('warn', ERR_TEXT.ERR_COPILOT_SIGNIN_REQUIRED, { label: 'サインイン画面を開く', fn: signin });
    } else { setS1Msg('err', errText(err), copilotFixAction(err)); }
  }

  function inspectSources(sources, override, keep) {
    var dir = S.settings.direction;
    return api('POST', '/api/files/inspect', { sources: sources, outputDirOverride: override || null, direction: dir }).then(function (j) {
      var prev = keep ? S.selection : null;
      S.inspect = j;
      S.inspectDir = dir;
      S.sources = sources;
      S.outputDirOverride = override || null;
      initSelection(prev);
      saveSelection();
      renderS2();
      /* 確認中に翻訳方向が変わっていたら、選択を保ったまま新しい方向で確認し直す */
      if (S.settings.direction !== dir) { return inspectSources(sources, override, true); }
      return j;
    });
  }
  /* 翻訳方向を切り替えたら、選択を保ったまま対象件数を数え直す */
  function reinspectForDirection() {
    if (!LIVE || !S.inspect || !S.sources.length || S.s2Busy) { return; }
    if (S.inspectDir === S.settings.direction) { return; }
    S.s2Busy = true; updateS2Summary();
    inspectSources(S.sources, S.outputDirOverride, true).then(function () {
      S.s2Busy = false; updateS2Summary(); stripe('s2Stripe');
    }, s2Fail);
  }
  function openFromS1(sources) {
    if (!sources || !sources.length) { setS1Busy(false); setS1Msg('', ''); return Promise.resolve(); }
    setS1Busy(true);
    setS1Msg('busy', 'ファイルの内容を確認しています…');
    return inspectSources(sources, null, false).then(function () {
      setS1Busy(false); setS1Msg('', '');
      stripe('s2Stripe');
      setStage('s2');
    }, s1Fail);
  }

  function handleFiles(list) {
    var files = Array.prototype.slice.call(list || []);
    if (S.s1Busy) { return; }
    if (!files.length) { setS1Msg('warn', 'Excel ファイル（.xlsx / .xlsm）をドロップしてください。'); return; }
    var bad = files.filter(function (f) { return !/\.(xlsx|xlsm)$/i.test(f.name); })[0];
    if (bad) { setS1Msg('err', '「' + bad.name + '」は翻訳できない形式です。Excel で .xlsx（マクロ付きは .xlsm）に保存し直してください。'); return; }
    var big = files.filter(function (f) { return f.size > MAX_UPLOAD; })[0];
    if (big) { setS1Msg('err', '「' + big.name + '」は大きすぎます（1 ファイルの上限は ' + Math.round(MAX_UPLOAD / 1048576) + ' MB です）。'); return; }
    if (!LIVE) { setS1Msg('warn', ERR_TEXT.ERR_PREVIEW); return; }
    setS1Busy(true);
    var sources = [];
    var chain = Promise.resolve();
    files.forEach(function (f, i) {
      chain = chain.then(function () {
        setS1Msg('busy', '読み込んでいます…（' + (i + 1) + ' / ' + files.length + '）' + f.name);
        return api('POST', '/api/files/upload', null, {
          body: f,
          headers: {
            'Content-Type': 'application/octet-stream',
            'X-Yaku-File-Name': encodeURIComponent(f.name),
            'X-Yaku-Last-Modified': String(f.lastModified || Date.now())
          }
        }).then(function (j) { sources.push(j.source); });
      });
    });
    chain.then(function () { return openFromS1(sources); }, s1Fail);
  }

  function onPick() {
    if (S.s1Busy) { return; }
    if (S.useInputPicker) { $('fileInput').click(); return; }
    setS1Busy(true);
    setS1Msg('busy', 'ファイルを選ぶ画面を開いています…');
    api('POST', '/api/files/pick', { multi: true }).then(function (j) {
      if (j.cancelled || !j.sources || !j.sources.length) { setS1Busy(false); setS1Msg('', ''); return null; }
      return openFromS1(j.sources);
    }, function (err) {
      setS1Busy(false);
      if (err.code === 'ERR_AUTH_FORBIDDEN') { return; }
      /* 専用の選択画面が使えない環境では、標準の選択画面に切り替える */
      S.useInputPicker = true;
      setS1Msg('', '選択画面が開かない場合は、もう一度［ファイルを選ぶ］を押してください。');
      try { $('fileInput').click(); } catch (e) { /* 次のクリックで開く */ }
    });
  }

  function onPathSubmit(e) {
    e.preventDefault();
    if (S.s1Busy) { return; }
    var p = $('pathInput').value.trim().replace(/^["'“”]+|["'“”]+$/g, '').trim();
    if (!p) { setS1Msg('warn', 'Excel ファイルの場所を貼り付けてください。'); return; }
    if (!/\.(xlsx|xlsm)$/i.test(p)) { setS1Msg('err', ERR_TEXT.ERR_FILE_UNSUPPORTED_FORMAT); return; }
    if (!LIVE) { setS1Msg('warn', ERR_TEXT.ERR_PREVIEW); return; }
    openFromS1([{ kind: 'local_path', path: p }]);
  }

  function renderResume() {
    var r = S.resumable;
    if (!r) { R.removeAttribute('data-resume'); return; }
    R.setAttribute('data-resume', '1');
    var names = Array.isArray(r.fileNames) ? r.fileNames : [];
    var name = names.length ? names[0] + (names.length > 1 ? ' ほか ' + (names.length - 1) + ' 件' : '') : 'ファイル';
    var txt = name + ' — ' + num(r.completedItems) + ' / ' + num(r.totalItems) + ' 箇所完了' + (r.updatedAtIso ? '（' + mdhm(r.updatedAtIso) + ' に保存）' : '');
    var el = $('resumeText');
    el.textContent = txt;
    el.title = txt;
  }
  function onResume() {
    if (!S.resumable || S.s1Busy) { return; }
    if (!LIVE) { setS1Msg('warn', ERR_TEXT.ERR_PREVIEW); return; }
    if (!copilotUsable()) { setS1Msg('warn', copilotBlockText(), copilotBlockAction()); return; }
    var r = S.resumable;
    setS1Busy(true);
    setS1Msg('busy', '続きから再開しています…');
    api('POST', '/api/jobs/file', { resumeJobId: r.jobId }).then(function (j) {
      setS1Busy(false); setS1Msg('', '');
      S.resumable = null; renderResume();
      startJobView(j.jobId, {
        jobId: j.jobId, status: 'queued', sheetsProgress: [],
        currentPreview: '前回の続きから再開しています…'
      });
    }, s1Fail);
  }
  function onDiscard() {
    if (!S.resumable || S.s1Busy) { return; }
    var r = S.resumable;
    dialog({
      title: '途中までの翻訳を破棄しますか？',
      body: 'ここまでに翻訳した内容は消えます。元の Excel ファイルは変更されません。',
      ok: '破棄する', cancel: '残しておく'
    }).then(function (yes) {
      if (!yes) { return; }
      if (!LIVE) { S.resumable = null; renderResume(); return; }
      setS1Busy(true);
      api('POST', '/api/jobs/' + encodeURIComponent(r.jobId) + '/discard', {}).then(function () {
        setS1Busy(false); S.resumable = null; renderResume(); setS1Msg('', '');
      }, s1Fail);
    });
  }

  function recentBadge(j) {
    if (j.status === 'completed_incomplete') { return badge('err', '未完了箇所あり'); }
    if (Number(j.reviewCount) > 0) { return badge('warn', '確認候補あり（' + num(j.reviewCount) + '）'); }
    return badge('ok', '完了');
  }
  function renderRecent() {
    var body = clear($('recentBody'));
    var list = S.recent.slice(0, 5);
    R.setAttribute('data-recent', String(list.length));
    R.style.setProperty('--recent-n', String(list.length));
    list.forEach(function (j) {
      body.appendChild(h('tr', null, [
        h('td', { class: 'c-date', text: mdhm(j.completedAtIso) }),
        h('td', { class: 'c-name', text: j.outputName || baseName(j.outputPath), title: j.outputPath || '' }),
        h('td', { class: 'c-badge' }, recentBadge(j)),
        h('td', { class: 'c-act' }, [
          btn('検品票を見る', 'btn-sm', function () { openHistory(j.jobId); }),
          btn('Excel で開く', 'btn-sm', function () { openInExcel(j.outputPath, false); })
        ])
      ]));
    });
  }
  function openHistory(jobId) {
    if (S.s1Busy) { return; }
    if (!LIVE) { setS1Msg('warn', ERR_TEXT.ERR_PREVIEW); return; }
    setS1Busy(true);
    setS1Msg('busy', '検品票を開いています…');
    api('GET', '/api/jobs/' + encodeURIComponent(jobId)).then(function (j) {
      setS1Busy(false); setS1Msg('', '');
      if (j.job && isDone(j.job.status)) { enterS4(j.job, false); }
      else { setS1Msg('warn', 'この翻訳の検品票は表示できません。'); }
    }, s1Fail);
  }
  function openInExcel(path, reveal) {
    if (!path) { return Promise.resolve(); }
    if (!LIVE) { notify('プレビュー表示です', ERR_TEXT.ERR_PREVIEW); return Promise.resolve(); }
    var body = { path: path };
    if (reveal) { body.revealInExplorer = true; }
    return api('POST', '/api/excel/open', body).catch(function (err) {
      if (err.code !== 'ERR_AUTH_FORBIDDEN') { notify(reveal ? 'フォルダを開けませんでした' : 'Excel で開けませんでした', errText(err)); }
    });
  }

  /* ドラッグ＆ドロップ（ウィンドウ全面で受け、ホーム以外では無視する） */
  var dragDepth = 0;
  function dragHasFiles(e) {
    var t = e.dataTransfer && e.dataTransfer.types;
    return !!t && Array.prototype.indexOf.call(t, 'Files') >= 0;
  }
  function canDropHere() { return S.tab === 'file' && S.stage === 's1' && !S.s1Busy && !$('dlg').open; }
  function bindDrag() {
    window.addEventListener('dragenter', function (e) {
      if (!dragHasFiles(e)) { return; }
      e.preventDefault();
      dragDepth += 1;
      if (canDropHere()) { $('dropZone').classList.add('is-drag'); }
    });
    window.addEventListener('dragover', function (e) {
      if (!dragHasFiles(e)) { return; }
      e.preventDefault();
      e.dataTransfer.dropEffect = canDropHere() ? 'copy' : 'none';
    });
    window.addEventListener('dragleave', function (e) {
      if (!dragHasFiles(e)) { return; }
      dragDepth = Math.max(0, dragDepth - 1);
      if (!dragDepth) { $('dropZone').classList.remove('is-drag'); }
    });
    window.addEventListener('drop', function (e) {
      if (!dragHasFiles(e)) { return; }
      e.preventDefault();
      dragDepth = 0;
      $('dropZone').classList.remove('is-drag');
      if (canDropHere()) { handleFiles(e.dataTransfer.files); }
    });
  }

  /* ================= S2：内容確認 ================= */
  function files() { return (S.inspect && Array.isArray(S.inspect.files)) ? S.inspect.files : []; }
  function sheetsOf(f) { return Array.isArray(f.sheets) ? f.sheets : []; }
  function initSelection(prev) {
    var sel = {};
    files().forEach(function (f) {
      sel[f.fileKey] = {};
      sheetsOf(f).forEach(function (s) {
        var old = prev && prev[f.fileKey];
        sel[f.fileKey][s.name] = old && Object.prototype.hasOwnProperty.call(old, s.name) ? !!old[s.name] : !!s.defaultSelected;
      });
    });
    S.selection = sel;
  }
  function saveSelection() {
    if (S.inspect && S.inspect.inspectId) { store('yaku.sel', { id: S.inspect.inspectId, sel: S.selection, dir: S.outputDirOverride }); }
  }
  function isSel(f, s) { return !!(S.selection[f.fileKey] && S.selection[f.fileKey][s.name]); }
  function itemsOf(s) {
    var n = Number(s.itemCount);
    if (s.itemCount !== undefined && s.itemCount !== null && s.itemCount !== '' && isFinite(n) && n >= 0) { return n; }
    return (Number(s.textCells) || 0) + (Number(s.shapesAndCharts) || 0);
  }
  function targetCount() {
    var t = 0;
    files().forEach(function (f) { sheetsOf(f).forEach(function (s) { if (isSel(f, s)) { t += itemsOf(s); } }); });
    return t;
  }
  function plannedName(f) {
    var name = String(f.plannedOutputName || '');
    var det = S.inspect && S.inspect.detectedDirection;
    var res = resolvedDirection();
    if (det && res !== det) { name = name.replace(/_(EN|JA)(\.[A-Za-z]+)$/, (res === 'en_to_ja' ? '_JA' : '_EN') + '$2'); }
    return name;
  }

  var LOCK_SVG = '<svg viewBox="0 0 12 12" width="12" height="12" aria-hidden="true" focusable="false"><rect x="2" y="5.5" width="8" height="5.5" rx="1" fill="currentColor"/><path d="M4 5.5V4a2 2 0 0 1 4 0v1.5" fill="none" stroke="currentColor" stroke-width="1.3"/></svg>';

  function renderS2() {
    var fs = files();
    var sheetTotal = 0;
    fs.forEach(function (f) { sheetTotal += sheetsOf(f).length; });
    $('s2Sub').textContent = fs.length + ' ファイル・' + sheetTotal + ' シート — 翻訳するシートを確認してください。';

    var body = clear($('sheetBody'));
    fs.forEach(function (f) {
      body.appendChild(h('tr', { class: 'f-row' }, h('td', { colspan: '4' }, [
        h('b', { text: f.name }),
        h('span', { class: 'meta', text: [sizeText(f.sizeBytes), '最終保存 ' + mdhm(f.savedAtIso), f.hasMacros ? 'マクロ付き（マクロはそのまま残します）' : null].filter(Boolean).join(' ・ ') })
      ])));
      sheetsOf(f).forEach(function (s) {
        var cb = h('input', { type: 'checkbox', checked: isSel(f, s) });
        var tr = h('tr', { class: isSel(f, s) ? '' : 'off' });
        cb.addEventListener('change', function () {
          S.selection[f.fileKey][s.name] = cb.checked;
          tr.className = cb.checked ? '' : 'off';
          saveSelection();
          updateS2Summary();
        });
        var state = [];
        if (s.visible === false) { state.push(badge('', '非表示シート', true)); }
        if (s.sheetProtected) {
          var b = h('span', { class: 'badge b-plain', title: 'シートの保護はそのまま維持して翻訳します。不要ならチェックを外してください。' });
          b.innerHTML = LOCK_SVG;
          b.appendChild(D.createTextNode('シート保護あり（維持して翻訳）'));
          state.push(b);
        }
        add(tr, [
          h('td', null, h('label', { class: 'chk' }, [cb, h('span', { text: s.name, title: s.name })])),
          h('td', { class: 'num', text: num(s.textCells) }),
          h('td', { class: 'num', text: num(s.shapesAndCharts) }),
          h('td', { class: 'c-state' }, state.length ? state : h('span', { class: 'meta', text: '—' }))
        ]);
        body.appendChild(tr);
      });
    });
    syncSettingsUI();
    updateS2Summary();
    R.setAttribute('data-s2ready', '1');
  }

  function renderNotices() {
    var box = clear($('s2Notices'));
    var fs = files();
    var multi = fs.length > 1;
    function push(level, text, action) {
      box.appendChild(h('div', { class: 'notice n-' + level }, [
        SYM[level] ? mk(level) : h('span', { class: 'mk', 'aria-hidden': 'true', text: '・' }),
        h('p', { text: text }),
        action ? btn(action.label, 'btn-sm', action.fn) : null
      ]));
    }
    fs.forEach(function (f) {
      var pre = multi ? f.name + '：' : '';
      var notes = Array.isArray(f.notices) ? f.notices : [];
      var open = !!f.openInExcel || notes.some(function (x) { return x && x.code === 'OPEN_IN_EXCEL'; });
      if (open) {
        push('warn', pre + '現在 Excel で開かれています。最終保存（' + hhmm(f.savedAtIso) + '）時点の内容で翻訳します。未保存の編集がある場合は、Excel で保存してから［再読み込み］を押してください。',
          { label: '再読み込み', fn: reloadInspect });
      }
      if (f.outputDirWritable === false) {
        push('warn', pre + '元のフォルダには保存できないため、' + prettyDir(f.effectiveOutputDir) + ' に保存します。');
      }
      var m = 0, fo = 0, p = 0, g = 0;
      sheetsOf(f).forEach(function (s) {
        if (!isSel(f, s)) { return; }
        m += Number(s.protectedLookupKeys) || 0; fo += Number(s.protectedFormulaStrings) || 0;
        p += Number(s.pivots) || 0; g += Number(s.images) || 0;
      });
      var parts = [];
      if (m) { parts.push('数式の検索キー（' + num(m) + ' 件）'); }
      if (fo) { parts.push('文字列を作る数式（' + num(fo) + ' 件）'); }
      if (p) { parts.push('ピボットテーブル（' + num(p) + ' 件）'); }
      if (g) { parts.push('画像（' + num(g) + ' 件）'); }
      if (parts.length) { push('info', pre + parts.join('・') + 'は、ブックを壊さないようそのまま残します。'); }
      notes.forEach(function (x) {
        if (!x || x.code === 'OPEN_IN_EXCEL' || x.code === 'PROTECTED_ITEMS') { return; }
        var t = safeText(x.text, '');
        if (t) { push(x.level === 'warn' ? 'warn' : (x.level === 'error' ? 'err' : 'info'), pre + t); }
      });
    });
  }

  function updateS2Summary() {
    var fs = files();
    var n = targetCount();
    var selCount = 0, visTotal = 0, visSel = 0, hiddenSel = 0;
    fs.forEach(function (f) {
      sheetsOf(f).forEach(function (s) {
        var on = isSel(f, s);
        if (on) { selCount += 1; }
        if (s.visible !== false) { visTotal += 1; if (on) { visSel += 1; } } else if (on) { hiddenSel += 1; }
      });
    });
    $('s2Count').textContent = '選択中 ' + selCount + ' シート・翻訳対象 ' + num(n) + ' 箇所';
    var allVisible = visTotal > 0 && visSel === visTotal && hiddenSel === 0;
    var bulk = $('btnSelectVisible');
    bulk.textContent = allVisible ? '選択をすべて外す' : '表示シートをすべて選択';
    bulk.setAttribute('data-mode', allVisible ? 'none' : 'visible');
    var start = $('btnStart');
    start.textContent = S.s2Busy ? '開始しています…' : '翻訳を始める（対象 ' + num(n) + ' 箇所）';
    start.disabled = n === 0 || S.s2Busy;
    start.title = n === 0 ? '翻訳するシートを 1 つ以上選んでください' : '';
    renderNotices();

    var dest = $('s2Dest'), text = '', full = '';
    if (fs.length) {
      var same = fs.every(function (f) {
        return f.source && f.source.kind === 'local_path' && f.outputDirWritable !== false && samePath(f.effectiveOutputDir, f.defaultOutputDir);
      });
      if (same) {
        text = fs.length === 1 ? '保存先：元ファイルと同じフォルダ（' + plannedName(fs[0]) + '）' : '保存先：それぞれ元ファイルと同じフォルダ';
        full = fs.map(function (f) { return f.effectiveOutputDir + '\\' + plannedName(f); }).join('\n');
      } else {
        var dirs = [];
        fs.forEach(function (f) { if (dirs.indexOf(f.effectiveOutputDir) < 0) { dirs.push(f.effectiveOutputDir); } });
        text = '保存先：' + (dirs.length === 1 ? prettyDir(dirs[0]) : '複数のフォルダ') + (fs.length === 1 ? '（' + plannedName(fs[0]) + '）' : '');
        full = fs.map(function (f) { return f.effectiveOutputDir + '\\' + plannedName(f); }).join('\n');
      }
    }
    dest.textContent = text; dest.title = full;
  }

  function onBulkSelect() {
    var mode = $('btnSelectVisible').getAttribute('data-mode');
    files().forEach(function (f) {
      sheetsOf(f).forEach(function (s) { S.selection[f.fileKey][s.name] = mode === 'visible' ? s.visible !== false : false; });
    });
    saveSelection();
    renderS2();
  }
  function s2Fail(err) {
    S.s2Busy = false; updateS2Summary();
    if (err.code === 'ERR_AUTH_FORBIDDEN') { return; }
    if (err.code === 'ERR_COPILOT_SIGNIN_REQUIRED') {
      stripe('s2Stripe', 'warn', '翻訳を始めるには Copilot へのサインインが必要です。', [{ label: 'サインイン画面を開く', fn: signin }]);
    } else if (S.inspect && S.inspectDir !== S.settings.direction) {
      /* 方向切替後の数え直しに失敗：件数が古いままなので、やり直しの手段を添える */
      stripe('s2Stripe', 'err', '翻訳方向の変更を対象件数に反映できませんでした。' + errText(err), [{ label: 'もう一度確認する', fn: reinspectForDirection }]);
    } else {
      var s2Fix = copilotFixAction(err);
      stripe('s2Stripe', 'err', errText(err), s2Fix ? [s2Fix] : undefined);
    }
  }
  function reloadInspect() {
    if (S.s2Busy || !S.sources.length) { return; }
    S.s2Busy = true; updateS2Summary();
    inspectSources(S.sources, S.outputDirOverride, true).then(function () {
      S.s2Busy = false; updateS2Summary();
      stripe('s2Stripe', 'ok', '最新の保存内容を読み込み直しました。');
    }, s2Fail);
  }
  function onChangeDest() {
    if (S.s2Busy || !files().length) { return; }
    if (!LIVE) { stripe('s2Stripe', 'warn', ERR_TEXT.ERR_PREVIEW); return; }
    S.s2Busy = true; updateS2Summary();
    api('POST', '/api/folders/pick', { initialDir: files()[0].effectiveOutputDir || undefined }).then(function (j) {
      if (j.cancelled || !j.folderPath) { S.s2Busy = false; updateS2Summary(); reinspectForDirection(); return null; }
      return inspectSources(S.sources, j.folderPath, true).then(function () {
        S.s2Busy = false; updateS2Summary(); stripe('s2Stripe');
      });
    }).catch(s2Fail);
  }
  function resetView() {
    return LIVE ? api('POST', '/api/session/reset-view', {}).catch(function () { /* 表示だけ先に戻す */ }) : Promise.resolve();
  }
  function onBackToS1() {
    if (S.s2Busy) { return; }
    resetView();
    S.inspect = null; S.sources = []; S.selection = {}; S.outputDirOverride = null;
    store('yaku.sel', null);
    stripe('s2Stripe');
    setStage('s1');
  }
  function copilotBlockText() {
    if (S.copilot.state === 'signin_required') { return '翻訳を始めるには Copilot へのサインインが必要です。'; }
    if (S.copilot.state === 'error') { return 'Copilot に接続できていません。再接続してから、もう一度お試しください。'; }
    return 'Copilot の準備中です。右上の表示が「準備完了」になってから、もう一度押してください。';
  }
  function copilotBlockAction() {
    if (S.copilot.state === 'signin_required') { return { label: 'サインイン画面を開く', fn: signin }; }
    if (S.copilot.state === 'error') { return { label: '再接続', fn: reconnect }; }
    return null;
  }
  function onStart() {
    if (S.s2Busy || !S.inspect) { return; }
    if (!LIVE) { stripe('s2Stripe', 'warn', ERR_TEXT.ERR_PREVIEW); return; }
    if (!copilotUsable()) {
      var a = copilotBlockAction();
      stripe('s2Stripe', 'warn', copilotBlockText(), a ? [a] : []);
      return;
    }
    var selected = {}, skeleton = [];
    files().forEach(function (f) {
      var names = [];
      sheetsOf(f).forEach(function (s) {
        if (!isSel(f, s)) { return; }
        names.push(s.name);
        skeleton.push({
          fileKey: f.fileKey, fileName: f.name, sheetName: s.name, doneItems: 0,
          totalItems: itemsOf(s),
          numbersMatched: 0, numbersTotal: 0, state: 'pending'
        });
      });
      if (names.length) { selected[f.fileKey] = names; }
    });
    S.s2Busy = true; updateS2Summary(); stripe('s2Stripe');
    api('POST', '/api/jobs/file', {
      inspectId: S.inspect.inspectId,
      selectedSheetsByFile: selected,
      direction: S.settings.direction,
      unitMode: S.settings.unitMode,
      overflowMode: S.settings.overflowMode,
      outputDirOverride: S.outputDirOverride || null
    }).then(function (j) {
      S.s2Busy = false;
      S.inspect = null; store('yaku.sel', null);
      startJobView(j.jobId, { jobId: j.jobId, status: 'queued', sheetsProgress: skeleton, currentPreview: '' });
    }, s2Fail);
  }

  /* ================= S3：進行中 ================= */
  var STEP_OF = { queued: 1, extracting: 1, translating_pass1: 2, auditing_pass2: 3, writing_openxml: 4, verifying_openxml: 4 };
  function stepOf(job) {
    if (STEP_OF[job.status]) { return STEP_OF[job.status]; }
    var p = Number(job.phaseStep);
    return p >= 1 && p <= 4 ? p : 1;
  }
  function startJobView(jobId, skeleton) {
    S.jobId = jobId; S.job = skeleton; S.pollFail = 0; S.s4 = null;
    S.progressSig = ''; S.progressRows = {};
    stripe('s3Stripe');
    $('btnPause').disabled = false; $('btnPause').textContent = '中断して一時保存';
    renderS3();
    setStage('s3');
    schedulePoll(300);
  }
  function schedulePoll(ms) {
    clearTimeout(S.pollTimer);
    if (S.closed) { return; }
    S.pollTimer = setTimeout(pollJob, ms);
  }
  function pollJob() {
    var id = S.jobId;
    if (!id || !LIVE) { return; }
    api('GET', '/api/jobs/' + encodeURIComponent(id)).then(function (j) {
      if (S.jobId !== id) { return; }
      if (S.pollFail) { S.pollFail = 0; stripe('s3Stripe'); }
      onJob(j.job || {});
    }, function (err) {
      if (S.jobId !== id || err.code === 'ERR_AUTH_FORBIDDEN') { return; }
      if (err.status === 404) {
        S.job = null; S.jobId = null; setStage('s1');
        setS1Msg('warn', '翻訳の状態を確認できませんでした。もう一度ファイルを選んでください。');
        return;
      }
      S.pollFail += 1;
      if (S.pollFail >= 3) { stripe('s3Stripe', 'warn', 'アプリ本体の応答を待っています。翻訳は中断されていません。'); }
      schedulePoll(Math.min(800 * S.pollFail, 4000));
    });
  }
  function onJob(job) {
    S.job = job;
    var st = job.status;
    if (isDone(st)) { enterS4(job, true); return; }
    if (st === 'paused') { backToS1Paused(job, false); return; }
    if (st === 'cancelled') { S.job = null; S.jobId = null; setStage('s1'); return; }
    renderS3();
    if (S.stage !== 's3') { setStage('s3'); }
    if (st !== 'failed') { schedulePoll(800); }
  }

  function renderS3() {
    var job = S.job || {};
    var failed = job.status === 'failed';
    var step = stepOf(job);
    Array.prototype.forEach.call($('steps').children, function (li) {
      var i = Number(li.getAttribute('data-step'));
      var cls = 'step', markText = '', sr = '未着手';
      if (failed && i === step) { cls += ' is-fail'; markText = SYM.err; sr = '中止'; }
      else if (i < step) { cls += ' is-done'; markText = SYM.ok; sr = '完了'; }
      else if (i === step) { cls += ' is-now'; markText = '●'; sr = '進行中'; }
      li.className = cls;
      li.querySelector('.step-m').textContent = markText;
      li.querySelector('.step-sr').textContent = '（' + sr + '）';
      if (i === step && !failed) { li.setAttribute('aria-current', 'step'); } else { li.removeAttribute('aria-current'); }
    });

    var list = Array.isArray(job.sheetsProgress) ? job.sheetsProgress : [];
    var done = 0, total = 0;
    list.forEach(function (r) { done += Number(r.doneItems) || 0; total += Number(r.totalItems) || 0; });
    $('s3Title').textContent = failed ? '翻訳を中止しました' : '翻訳しています';
    $('s3Total').textContent = total ? '全体 ' + num(done) + ' / ' + num(total) + ' 箇所' : ' ';

    var now = $('s3Now');
    now.className = 'now' + (failed ? ' is-fail' : '');
    now.firstElementChild.textContent = failed ? '中止' : '処理中';
    var preview = $('s3Preview');
    preview.hidden = job.status === 'writing_openxml' || job.status === 'verifying_openxml';
    var pv = '';
    if (failed) { pv = errText(job.error || { code: 'ERR_OPENXML_INTEGRITY_FAILED' }); }
    else if (!preview.hidden) { pv = safeText(job.currentPreview, '') || '準備しています…'; }
    preview.textContent = pv;
    preview.title = pv;

    var sig = list.map(function (r) { return r.fileKey + '::' + r.sheetName; }).join('|');
    var body = $('progressBody');
    if (sig !== S.progressSig) {
      S.progressSig = sig; S.progressRows = {};
      clear(body);
      var multi = false, lastKey = null;
      list.forEach(function (r) { if (list[0] && r.fileKey !== list[0].fileKey) { multi = true; } });
      list.forEach(function (r) {
        if (multi && r.fileKey !== lastKey) {
          lastKey = r.fileKey;
          body.appendChild(h('tr', { class: 'f-row' }, h('td', { colspan: '3', text: r.fileName || '' })));
        }
        var fill = h('span', { class: 'pfill' });
        var pnum = h('span', { class: 'pnum' });
        var match = h('td', { class: 'c-match' });
        var tr = h('tr', null, [
          h('td', { class: 'c-sheet', text: r.sheetName, title: r.sheetName }),
          h('td', null, h('div', { class: 'prog' }, [h('span', { class: 'pbar' }, fill), pnum])),
          match
        ]);
        body.appendChild(tr);
        S.progressRows[r.fileKey + '::' + r.sheetName] = { tr: tr, fill: fill, pnum: pnum, match: match };
      });
    }
    list.forEach(function (r) {
      var row = S.progressRows[r.fileKey + '::' + r.sheetName];
      if (!row) { return; }
      var d = Number(r.doneItems) || 0, t = Number(r.totalItems) || 0;
      var m = Number(r.numbersMatched) || 0, nt = Number(r.numbersTotal) || 0;
      row.tr.className = (r.state === 'done' || (t > 0 && d >= t)) ? 'is-done' : '';
      row.fill.style.width = (t > 0 ? Math.min(100, Math.round(d / t * 100)) : 0) + '%';
      row.pnum.textContent = num(d) + ' / ' + num(t) + ' 箇所';
      clear(row.match);
      if (nt > 0 && m === nt) { add(row.match, h('span', { class: 'match-ok' }, [mk('ok'), num(m) + ' / ' + num(nt) + ' 一致'])); }
      else if (nt > 0) { add(row.match, h('span', { class: 'match-wait', text: '照合中 ' + num(m) + ' / ' + num(nt) })); }
      else { add(row.match, h('span', { class: 'match-wait', text: '—' })); }
    });

    $('btnPause').hidden = failed;
    $('btnS3Home').hidden = !failed;
    $('s3Note').textContent = failed
      ? '出力ファイルは作成していません。元のファイルは変更されていません。'
      : 'ほかの作業をしていても翻訳は続きます。このウィンドウは閉じずにお待ちください。';
  }

  function resumableFromJob(job) {
    var names = [], done = 0, total = 0;
    (Array.isArray(job.sheetsProgress) ? job.sheetsProgress : []).forEach(function (r) {
      if (r.fileName && names.indexOf(r.fileName) < 0) { names.push(r.fileName); }
      done += Number(r.doneItems) || 0; total += Number(r.totalItems) || 0;
    });
    return { jobId: job.jobId || S.jobId, fileNames: names, completedItems: done, totalItems: total, updatedAtIso: new Date().toISOString() };
  }
  function backToS1Paused(job, byUser) {
    clearTimeout(S.pollTimer);
    S.resumable = resumableFromJob(job);
    S.job = null; S.jobId = null;
    renderResume();
    setStage('s1');
    if (byUser) { setS1Msg('', 'ここまでの翻訳を保存しました。［続きから再開］で残りを翻訳できます。'); return; }
    /* Copilot 側の理由（サインイン・利用上限・セキュリティ確認・混雑・画面のエラー）が分かるときは、原因と次の行動を示す */
    var e = (job && job.error) || null, code = (e && e.code) || '';
    var saved = 'ここまでの翻訳は保存済みです。［続きから再開］で続けられます。';
    if (code === 'ERR_COPILOT_SIGNIN_REQUIRED') {
      setS1Msg('warn', ERR_TEXT.ERR_COPILOT_SIGNIN_REQUIRED + saved, { label: 'サインイン画面を開く', fn: signin });
    } else if (code === 'ERR_COPILOT_CAPTCHA') {
      setS1Msg('warn', ERR_TEXT.ERR_COPILOT_CAPTCHA + saved, copilotFixAction({ code: code }));
    } else if (code === 'ERR_COPILOT_LIMIT' || code === 'ERR_COPILOT_BUSY' || code === 'ERR_COPILOT_ERROR') {
      setS1Msg('warn', errText(e) + saved);
    } else {
      setS1Msg('warn', '通信が不安定なため一時停止しました。' + saved);
    }
  }
  function onPause() {
    var id = S.jobId, b = $('btnPause');
    if (!id || b.disabled) { return; }
    b.disabled = true; b.textContent = '保存しています…';
    api('POST', '/api/jobs/' + encodeURIComponent(id) + '/cancel', {}).then(function (j) {
      if (S.jobId !== id || S.stage === 's4') { return null; }
      var st = (j && (j.status || (j.job && j.job.status))) || '';
      if (!isDone(st)) { backToS1Paused(S.job || { jobId: id }, true); return null; }
      /* 中断より先に翻訳が終わっていた：一時保存ではなく完了画面へ進む */
      clearTimeout(S.pollTimer);
      if (j.job && isDone(j.job.status) && j.job.jobId) { enterS4(j.job, true); return null; }
      return api('GET', '/api/jobs/' + encodeURIComponent(id)).then(function (d) {
        if (S.jobId !== id || S.stage === 's4') { return; }
        if (d.job && isDone(d.job.status)) { enterS4(d.job, true); } else { schedulePoll(300); }
      }, function () {
        if (S.jobId === id && S.stage !== 's4') { schedulePoll(300); }
      });
    }, function (err) {
      b.disabled = false; b.textContent = '中断して一時保存';
      if (S.jobId !== id || err.code === 'ERR_AUTH_FORBIDDEN') { return; }
      stripe('s3Stripe', 'err', '中断できませんでした。' + errText(err));
      schedulePoll(300);
    });
  }
  function onLeaveJob() {
    clearTimeout(S.pollTimer);
    resetView();
    S.job = null; S.jobId = null; S.s4 = null;
    setStage('s1');
  }

  /* ================= S4：完了・検品票 ================= */
  var REASON = {
    length_overflow: ['warn', '長め訳'],
    height_overflow_risk: ['warn', '長め訳（高さ）'],
    font_shrunk: ['warn', 'サイズ調整済'],
    style_span_fallback: ['warn', '文字装飾'],
    audit_flagged_manual_check: ['warn', '監査メモ'],
    unresolved_term: ['warn', '用語の確認'],
    numeric_mismatch_kept_source: ['err', '数値未決']
  };
  var KIND_LABEL = { cell: 'セル', shape: '図形', chart: 'グラフ', comment: 'コメント', header_footer: 'ヘッダー・フッター' };
  var ROLE_LABEL = { table_label: '表見出し', body: '本文', note: '注記' };

  function reviewItems() { return S.job && Array.isArray(S.job.reviewItems) ? S.job.reviewItems : []; }
  function outputs() { return S.job && Array.isArray(S.job.outputs) ? S.job.outputs : []; }
  function outputOf(fileKey) { return outputs().filter(function (o) { return o.fileKey === fileKey; })[0] || outputs()[0] || null; }
  function unresolvedCount() { return reviewItems().filter(function (i) { return !i.resolved; }).length; }
  function sortedItems() {
    return reviewItems().map(function (it, i) { return { it: it, i: i }; }).sort(function (a, b) {
      var ra = (a.it.resolved ? 2 : 0) + (a.it.severity === 'error' ? 0 : 1);
      var rb = (b.it.resolved ? 2 : 0) + (b.it.severity === 'error' ? 0 : 1);
      return ra - rb || a.i - b.i;
    }).map(function (x) { return x.it; });
  }
  function itemById(id) { return reviewItems().filter(function (i) { return i.itemId === id; })[0] || null; }
  function itemLoc(it) {
    var multi = outputs().length > 1;
    var o = multi ? outputOf(it.fileKey) : null;
    return (o ? (o.sourceName || o.outputName) + ' — ' : '') + it.sheetName + ' ! ' + (it.address || KIND_LABEL[it.targetKind] || '');
  }
  function lockOf(fileKey) {
    if (S.s4 && S.s4.lock[fileKey]) { return S.s4.lock[fileKey]; }
    var o = outputs().filter(function (x) { return x.fileKey === fileKey; })[0];
    return o && o.pendingUnpublishedChanges ? { lockedPath: o.outputPath, suggestedCopyPath: '' } : null;
  }

  function enterS4(job, fresh) {
    clearTimeout(S.pollTimer);
    var same = S.s4 && S.s4.jobId === job.jobId;
    S.job = job; S.jobId = job.jobId;
    if (!same) {
      S.s4 = { jobId: job.jobId, selected: null, drafts: {}, proposals: {}, how: {}, lock: {}, msgs: {}, untransOpen: false, busy: false };
    }
    var list = sortedItems();
    if (!S.s4.selected || !itemById(S.s4.selected)) { S.s4.selected = list.length ? list[0].itemId : null; }
    renderS4();
    setStage('s4');
    if (fresh) {
      var o = outputs()[0];
      if (o) {
        S.recent = [{
          jobId: job.jobId, outputName: o.outputName, outputPath: o.outputPath, status: job.status,
          reviewCount: unresolvedCount(), completedAtIso: new Date().toISOString()
        }].concat(S.recent.filter(function (r) { return r.jobId !== job.jobId; })).slice(0, 5);
        renderRecent();
      }
      $('s4Scroll').scrollTop = 0;
    }
  }

  function renderS4() {
    var job = S.job || {};
    var ledger = job.ledger || {};
    var outs = outputs();
    var items = reviewItems();
    var open = unresolvedCount();
    var incomplete = job.status === 'completed_incomplete' || outs.some(function (o) { return o.incomplete; });

    /* 総合判定 */
    var v = $('s4Verdict'), level = 'ok', head = '翻訳が完了しました', sub = '数値・数式・マクロは原本と一致しています';
    if (!job.ledger && !outs.length) { level = ''; head = '検品票を読み込んでいます…'; sub = ''; }
    else if (incomplete) { level = 'err'; head = '未完了の箇所があります'; sub = '数値を確認できなかった箇所は、原文のまま残しています'; }
    else if (open > 0) { level = 'warn'; head = '翻訳が完了しました'; sub = '確認候補が ' + num(open) + ' 箇所あります（訳は書き込み済みです）'; }
    else if (items.length) { sub = '確認候補はすべて対応済みです'; }
    v.className = 'verdict' + (level ? ' v-' + level : '');
    v.firstElementChild.textContent = SYM[level] || ' ';
    var vt = clear(v.lastElementChild);
    add(vt, [head, sub ? h('small', { text: sub }) : null]);
    v.title = head + (sub ? ' — ' + sub : '');

    /* 出力ファイル */
    var box = $('s4Outputs');
    if (outs.length) {
      clear(box);
      outs.forEach(function (o) {
        var note = '保存先：' + dirName(o.outputPath), noteCls = 'out-path';
        var nameText = o.outputName || baseName(o.outputPath);
        if (o.pendingUnpublishedChanges || (S.s4 && S.s4.lock[o.fileKey])) { note = '未反映の調整があります。下の確認候補で保存方法を選んでください。'; noteCls += ' p-note'; }
        else if (o.fallbackUsed) { note = '元のフォルダに保存できなかったため、こちらに保存しました：' + dirName(o.outputPath); noteCls += ' p-note'; }
        else if (o.renamedDueToLock) { note = '同じ名前のファイルが Excel で開かれていたため、別名で保存しました：' + dirName(o.outputPath); noteCls += ' p-note'; }
        box.appendChild(h('div', { class: 'out-row' }, [
          h('div', { class: 'out-info' }, [
            h('div', { class: 'out-name' }, h('b', { text: nameText, title: o.outputPath || nameText })),
            h('div', { class: 'out-sub' }, [
              o.incomplete ? badge('err', '未完了箇所あり（_INCOMPLETE）') : null,
              h('p', { class: noteCls, text: note, title: note })
            ])
          ]),
          btn('Excel で開く', 'btn-primary', function () { openInExcel(o.outputPath, false); }),
          btn('保存先フォルダを開く', '', function () { openInExcel(o.outputPath, true); })
        ]));
      });
    }

    /* 検品票 5 行 */
    Array.prototype.forEach.call($('proofTable').querySelectorAll('tr[data-key]'), function (tr) {
      var key = tr.getAttribute('data-key');
      var e = ledger[key];
      var valCell = tr.querySelector('.p-val'), mkCell = tr.querySelector('.p-mk');
      if (!e) { tr.className = ''; mkCell.textContent = ''; valCell.textContent = '—'; return; }
      var cnt = Number(e.count) || 0;
      var st = e.state === 'error' ? 'err' : (e.state === 'ok' || ((e.state === 'info' || e.state === 'warn') && e.count === 0)) ? 'ok' : 'warn';
      tr.className = 'st-' + st;
      mkCell.textContent = SYM[st];
      var label = safeText(e.label, '');
      if (!label) {
        if (key === 'structureFormulaVba') { label = num(e.matched) + ' / ' + num(e.total) + ' 不変'; }
        else if (key === 'inlineNumbersAndSigns') { label = num(e.matched) + ' / ' + num(e.total) + ' 一致'; }
        else if (key === 'completenessAudit') { label = '別パス監査 完了（自動補正 ' + num(e.autoFixed) + ' 件・要確認 ' + num(e.flagged) + ' 件）'; }
        else { label = num(cnt) + ' 箇所'; }
      }
      clear(valCell);
      add(valCell, [h('span', { class: 'sr', text: st === 'ok' ? '問題なし：' : (st === 'err' ? '未完了：' : '確認：') }), label]);
      if (key === 'untranslatedProtected' && Array.isArray(job.untranslatedItems) && job.untranslatedItems.length) {
        valCell.appendChild(h('button', {
          type: 'button', class: 'btn btn-link', 'aria-expanded': S.s4.untransOpen ? 'true' : 'false', 'aria-controls': 'untransBox',
          text: S.s4.untransOpen ? '内訳を閉じる' : '内訳を見る',
          on: { click: function () { S.s4.untransOpen = !S.s4.untransOpen; renderS4(); } }
        }));
      }
    });

    var ub = clear($('untransBox'));
    var ul = Array.isArray(job.untranslatedItems) ? job.untranslatedItems : [];
    ub.hidden = !(S.s4.untransOpen && ul.length);
    if (!ub.hidden) {
      var UNT = { formula_lookup_key: '数式の検索キー（保護）', formula_string: '文字列を作る数式', image_skipped: '画像', pivot_table: 'ピボットテーブル', table_header: 'テーブルの見出し', data_validation_key: '入力規則のリスト' };
      ub.appendChild(h('table', { class: 'ledger' }, h('tbody', null, ul.map(function (u) {
        var o = outs.length > 1 ? outputOf(u.fileKey) : null;
        return h('tr', null, [
          h('td', { class: 'u-loc', text: (o ? (o.sourceName || '') + ' — ' : '') + u.sheetName + ' ! ' + u.address, title: u.sheetName + ' ! ' + u.address }),
          h('td', { text: safeText(u.reasonLabel, UNT[u.reasonCode] || '保護のため原文のまま') }),
          h('td', { class: 'u-cnt', text: num(u.count) + ' 件' })
        ]);
      }))));
    }
    var un = $('s4UnitNote');
    un.hidden = !(job.unitMode === 'bn' && job.directionResolved !== 'en_to_ja');
    un.textContent = '金額の単位 1.2bn：表の単位見出しは、表の数値を変えないため (100M yen) と表記しています。';

    /* 確認候補 */
    var bench = $('bench');
    bench.hidden = items.length === 0;
    if (!items.length) { return; }
    var hd = clear($('benchH'));
    add(hd, ['確認候補', h('span', { class: 'sec-n', text: '未確認 ' + num(open) + ' / 全 ' + num(items.length) + ' 箇所' })]);
    var listEl = clear($('benchList'));
    sortedItems().forEach(function (it) {
      var r = REASON[it.reasonCode] || [it.severity === 'error' ? 'err' : 'warn', '確認'];
      var stText = '未確認', stCls = 'bl-state';
      if (it.resolved) { stText = itemHow(it) === 'adjusted' ? '調整済' : '確認済'; stCls += ' st-done'; }
      listEl.appendChild(h('button', {
        type: 'button', class: 'bl-item', role: 'option', 'aria-selected': it.itemId === S.s4.selected ? 'true' : 'false',
        on: { click: function () { S.s4.selected = it.itemId; renderS4(); } }
      }, [
        h('span', { class: 'bl-loc', text: itemLoc(it), title: itemLoc(it) }),
        h('span', { class: 'bl-sub' }, [badge(r[0], r[1]), h('span', { class: stCls }, [it.resolved ? mk('ok') : null, stText])])
      ]));
    });
    renderDetail();
  }

  function itemHow(it) {
    if (S.s4.how[it.itemId]) { return S.s4.how[it.itemId]; }
    var shrunk = Number(it.currentFontSizePt) < Number(it.originalFontSizePt);
    return it.wrapApplied || shrunk ? 'adjusted' : 'confirmed';
  }

  /* 数値保護：保護対象の数値・符号が訳文に残っているかを、長い順に消し込みながら確認する */
  function escapeRe(s) { return s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'); }
  function missingTokens(tokens, text) {
    var work = String(text === null || text === undefined ? '' : text);
    var miss = [];
    var list = (Array.isArray(tokens) ? tokens : []).map(String).filter(function (t) { return t.trim() !== ''; });
    var order = list.slice().sort(function (a, b) { return b.length - a.length; });
    order.forEach(function (tok) {
      var re = new RegExp((/^\d/.test(tok) ? '(?<![\\d.,])' : '') + escapeRe(tok) + (/\d$/.test(tok) ? '(?!\\d|[.,]\\d)' : ''));
      var m = re.exec(work);
      if (!m) { miss.push(tok); return; }
      work = work.slice(0, m.index) + new Array(tok.length + 1).join('\u0000') + work.slice(m.index + tok.length);
    });
    return miss;
  }

  function setItemMsg(id, level, text, action) {
    if (!S.s4) { return; }
    if (text) { S.s4.msgs[id] = { level: level, text: text, action: action || null }; } else { delete S.s4.msgs[id]; }
  }

  function renderDetail() {
    var box = clear($('benchDetail'));
    var it = itemById(S.s4.selected);
    if (!it) { return; }
    var en = (S.job.directionResolved || 'ja_to_en') !== 'en_to_ja';
    var r = REASON[it.reasonCode] || [it.severity === 'error' ? 'err' : 'warn', '確認'];
    var tokens = Array.isArray(it.protectedTokens) ? it.protectedTokens.map(String) : [];
    var busy = S.s4.busy;
    var draft = Object.prototype.hasOwnProperty.call(S.s4.drafts, it.itemId) ? S.s4.drafts[it.itemId] : String(it.currentText || '');
    var prop = S.s4.proposals[it.itemId];
    var out = outputOf(it.fileKey);

    add(box, h('div', { class: 'bd-head' }, [
      h('h3', { class: 'bd-loc', text: itemLoc(it) }),
      h('span', { class: 'meta', text: [KIND_LABEL[it.targetKind], ROLE_LABEL[it.role], it.resolved ? (itemHow(it) === 'adjusted' ? '調整済' : '確認済') : null].filter(Boolean).join(' ・ ') })
    ]));
    add(box, h('div', { class: 'bd-reason' }, [badge(r[0], r[1]), h('p', { text: safeText(it.reasonLabel, '') })]));

    add(box, h('dl', { class: 'cmp' }, [
      h('dt', { text: '原文' }), h('dd', { text: String(it.sourceText || '') }),
      h('dt', { text: '現在の訳文' }), h('dd', { class: en ? 'en' : '', text: String(it.currentText || '') }),
      h('dt', { text: '保護数値' }), h('dd', null, tokens.length
        ? tokens.map(function (t) { return h('span', { class: 'tok', text: t }); })
        : h('span', { class: 'meta', text: 'この箇所に保護対象の数値はありません' }))
    ]));

    if (prop) {
      var propMiss = missingTokens(tokens, prop);
      add(box, h('div', { class: 'proposal' }, [
        h('p', { class: 'proposal-l', text: '短縮案（まだ Excel には反映していません）' }),
        h('p', { class: 'proposal-t' + (en ? ' en' : ''), text: prop }),
        h('div', { class: 'proposal-a' }, [
          btn('この案を反映', 'btn-sm btn-strong', function () { doAction(it, 'apply_text', { newText: prop }); }, { disabled: busy || propMiss.length > 0 }),
          btn('編集欄に入れて手直し', 'btn-sm', function () { S.s4.drafts[it.itemId] = prop; delete S.s4.proposals[it.itemId]; renderDetail(); var eb = $('editBox'); if (eb) { eb.focus(); } }, { disabled: busy }),
          btn('案を捨てる', 'btn-sm btn-quiet', function () { delete S.s4.proposals[it.itemId]; renderDetail(); }, { disabled: busy })
        ])
      ]));
    }

    var ta = h('textarea', { class: 'edit-box' + (en ? ' en' : ''), id: 'editBox', spellcheck: 'false', rows: '3', 'aria-describedby': 'editGuard' });
    ta.value = draft;
    var guard = h('p', { class: 'guard', id: 'editGuard', role: 'status', 'aria-live': 'polite' });
    var applyBtn = btn('編集を反映', 'btn-strong', function () {
      var text = ta.value;
      if (missingTokens(tokens, text).length || !text.trim()) { return; }
      doAction(it, 'apply_text', { newText: text });
    });
    var revertBtn = btn('元に戻す', 'btn-quiet', function () { delete S.s4.drafts[it.itemId]; renderDetail(); });
    function checkGuard() {
      var text = ta.value;
      var miss = missingTokens(tokens, text);
      var changed = text !== String(it.currentText || '');
      clear(guard);
      if (miss.length) {
        guard.className = 'guard g-bad';
        add(guard, [mk('warn'), '原文の数値「' + miss.join('」「') + '」が抜けています。数値を戻すと反映できます。']);
      } else if (!text.trim()) {
        guard.className = 'guard g-bad';
        add(guard, [mk('warn'), '訳文が空です。']);
      } else if (changed && tokens.length) {
        guard.className = 'guard g-ok';
        add(guard, [mk('ok'), '保護数値 ' + tokens.length + ' 個はすべて残っています。']);
      } else {
        guard.className = 'guard';
        guard.textContent = tokens.length ? '数値を消すと反映できないよう保護しています。' : '';
      }
      ta.classList.toggle('is-bad', miss.length > 0);
      applyBtn.disabled = busy || miss.length > 0 || !changed || !text.trim();
      revertBtn.disabled = busy || !changed;
    }
    ta.addEventListener('input', function () { S.s4.drafts[it.itemId] = ta.value; checkGuard(); });
    ta.disabled = busy;
    add(box, [h('label', { class: 'edit-l', for: 'editBox', text: '訳文を直接編集' }), ta, guard,
      h('div', { class: 'bd-row' }, [applyBtn, revertBtn])]);
    checkGuard();

    var adjust = [btn('さらに短く再提案', '', function () { doAction(it, 'propose_short', {}); }, { disabled: busy })];
    if (it.targetKind === 'cell') {
      adjust.push(btn(it.wrapApplied ? '2行折り返しは適用済み' : '2行折り返しを適用', '', function () { doAction(it, 'apply_wrap', {}); },
        { disabled: busy || !!it.wrapApplied || it.canWrap === false }));
      var cur = Number(it.currentFontSizePt);
      if (isFinite(cur) && cur > 0) {
        var next = Math.round((cur - 0.5) * 10) / 10;
        var okShrink = it.canShrink !== false && next >= 7.0;
        adjust.push(btn('0.5pt 縮小を適用（現在 ' + cur.toFixed(1) + 'pt → ' + next.toFixed(1) + 'pt）', '', function () { doAction(it, 'apply_shrink', { fontSizePt: next }); },
          { disabled: busy || !okShrink, title: okShrink ? '' : '7.0pt より小さくは縮小しません' }));
      }
    }
    add(box, h('div', { class: 'bd-row' }, [h('p', { class: 'bd-row-l', text: 'その場で調整' })].concat(adjust)));
    add(box, h('div', { class: 'bd-row' }, [
      btn('Excel で見る', '', function () { jumpToItem(it); }, { disabled: busy || !out || !!S.s4.jumping }),
      h('span', { class: 'bar-gap' }),
      btn(it.resolved ? '確認済み' : 'このまま確認済みにする', '', function () { doAction(it, 'dismiss', {}); }, { disabled: busy || !!it.resolved })
    ]));

    var msg = S.s4.msgs[it.itemId];
    var msgEl = h('p', { class: 'bd-msg' + (msg ? ' m-' + msg.level : ''), role: 'status', 'aria-live': 'polite' });
    if (msg) { add(msgEl, [SYM[msg.level] ? mk(msg.level) : null, msg.text]); }
    if (msg && msg.action) { add(msgEl, [' ', btn(msg.action.label, 'btn-sm', msg.action.fn)]); }
    add(box, msgEl);

    var lock = lockOf(it.fileKey);
    if (lock) {
      var ext = (/\.xlsm$/i.test((out && out.outputName) || '') ? '.xlsm' : '.xlsx');
      add(box, h('div', { class: 'lockbar', id: 'lockBar', role: 'alert' }, [
        h('p', { class: 'lockbar-t' }, [mk('warn'), ' このファイルは現在 Excel で開かれているため上書きできません']),
        h('p', { class: 'lockbar-s', text: '調整した内容は失われていません。Excel で「' + ((out && out.outputName) || baseName(lock.lockedPath)) + '」を閉じてから上書きするか、別のファイルとして保存してください。' }),
        h('div', { class: 'lockbar-a' }, [
          btn('Excel を閉じたので上書き保存', 'btn-strong', function () { publishPending(it, 'overwrite'); }, { disabled: busy }),
          btn('別ファイル（_調整済' + ext + '）に保存して開く', '', function () { publishPending(it, 'save_as_new'); },
            { disabled: busy, title: lock.suggestedCopyPath || '' })
        ])
      ]));
    }
  }

  function mergeOutputs(list) {
    if (!Array.isArray(list) || !S.job) { return; }
    var cur = outputs().slice();
    list.forEach(function (o) {
      var idx = -1;
      cur.forEach(function (c, i) { if (c.fileKey === o.fileKey) { idx = i; } });
      if (idx >= 0) { cur[idx] = o; } else { cur.push(o); }
    });
    S.job.outputs = cur;
  }
  function syncRecentCount() {
    if (!S.job) { return; }
    S.recent.forEach(function (r) {
      if (r.jobId === S.job.jobId) {
        r.reviewCount = unresolvedCount();
        if (S.job.status) { r.status = S.job.status; }
      }
    });
    renderRecent();
  }
  function refetchJob() {
    var id = S.jobId;
    return api('GET', '/api/jobs/' + encodeURIComponent(id)).then(function (j) {
      if (S.jobId === id && j.job && isDone(j.job.status)) { S.job = j.job; }
    }).catch(function () { /* 手元の表示を保つ */ });
  }

  function doAction(it, action, extra) {
    if (!S.s4 || S.s4.busy) { return; }
    if (!LIVE) { setItemMsg(it.itemId, 'warn', ERR_TEXT.ERR_PREVIEW); renderDetail(); return; }
    var id = S.jobId, itemId = it.itemId;
    var body = { itemId: itemId, action: action };
    if (extra && typeof extra.newText === 'string') { body.newText = extra.newText; }
    if (extra && typeof extra.fontSizePt === 'number') { body.fontSizePt = extra.fontSizePt; }
    S.s4.busy = true;
    setItemMsg(itemId, 'busy', action === 'propose_short' ? '短い表現を考えています…' : '反映しています…');
    renderDetail();
    api('POST', '/api/jobs/' + encodeURIComponent(id) + '/review-action', body).then(function (j) {
      if (S.jobId !== id || !S.s4) { return; }
      S.s4.busy = false;
      var before = String(it.currentText || '');
      if (j.item) {
        S.job.reviewItems = reviewItems().map(function (x) { return x.itemId === itemId ? j.item : x; });
      }
      if (j.status) { S.job.status = j.status; }
      if (j.ledger) { S.job.ledger = j.ledger; }
      mergeOutputs(j.outputs);
      var now = itemById(itemId) || it;
      if (action === 'propose_short') {
        var p = now.proposedShortText;
        if (p && String(p).trim() && String(p) !== before) {
          S.s4.proposals[itemId] = String(p);
          setItemMsg(itemId, 'ok', '短縮案を表示しました。内容を確かめてから反映してください。');
        } else {
          setItemMsg(itemId, 'warn', 'これ以上短くすると数値・条件が欠落するため、現在の訳を保ちました。');
        }
      } else {
        delete S.s4.drafts[itemId]; delete S.s4.proposals[itemId]; delete S.s4.lock[now.fileKey];
        S.s4.how[itemId] = action === 'dismiss' ? 'confirmed' : 'adjusted';
        setItemMsg(itemId, 'ok', action === 'dismiss' ? '確認済みにしました。'
          : action === 'apply_wrap' ? '折り返しを Excel ファイルに反映しました。'
          : action === 'apply_shrink' ? '文字サイズを Excel ファイルに反映しました。'
          : '訳文を Excel ファイルに反映しました。');
      }
      syncRecentCount();
      renderS4();
    }, function (err) {
      if (S.jobId !== id || !S.s4) { return; }
      if (err.code === 'ERR_AUTH_FORBIDDEN') { S.s4.busy = false; return; }
      if (err.code === 'ERR_OUTPUT_LOCKED_BY_EXCEL') {
        var meta = err.meta || {};
        S.s4.lock[it.fileKey] = { lockedPath: meta.lockedPath || '', suggestedCopyPath: meta.suggestedCopyPath || '' };
        if (action !== 'dismiss') { S.s4.how[itemId] = 'adjusted'; }
        delete S.s4.drafts[itemId]; delete S.s4.proposals[itemId];
        setItemMsg(itemId, 'warn', '調整は保存済みです。下の方法で Excel ファイルに反映してください。');
        return refetchJob().then(function () {
          S.s4.busy = false;
          renderS4();
          var lb = $('lockBar');
          if (lb && lb.scrollIntoView) { lb.scrollIntoView({ block: 'nearest' }); }
        });
      }
      S.s4.busy = false;
      setItemMsg(itemId, 'err', errText(err), copilotFixAction(err));
      renderDetail();
      return null;
    });
  }

  function publishPending(it, mode) {
    if (!S.s4 || S.s4.busy) { return; }
    if (!LIVE) { setItemMsg(it.itemId, 'warn', ERR_TEXT.ERR_PREVIEW); renderDetail(); return; }
    var id = S.jobId, itemId = it.itemId, fileKey = it.fileKey;
    var body = { fileKey: fileKey, mode: mode };
    if (mode === 'save_as_new') { body.openInExcel = true; }
    S.s4.busy = true;
    setItemMsg(itemId, 'busy', '保存しています…');
    renderDetail();
    api('POST', '/api/jobs/' + encodeURIComponent(id) + '/publish-pending', body).then(function (j) {
      if (S.jobId !== id || !S.s4) { return; }
      S.s4.busy = false;
      delete S.s4.lock[fileKey];
      mergeOutputs(j.outputs);
      (S.job.outputs || []).forEach(function (o) { if (o.fileKey === fileKey && !Array.isArray(j.outputs)) { o.pendingUnpublishedChanges = false; } });
      var o2 = outputOf(fileKey);
      setItemMsg(itemId, 'ok', mode === 'overwrite' ? '上書き保存しました。'
        : '別ファイル「' + ((o2 && o2.outputName) || '') + '」に保存して Excel で開きました。');
      var first = outputs()[0];
      S.recent.forEach(function (r) { if (r.jobId === S.job.jobId && first) { r.outputName = first.outputName; r.outputPath = first.outputPath; } });
      renderRecent();
      renderS4();
    }, function (err) {
      if (S.jobId !== id || !S.s4) { return; }
      S.s4.busy = false;
      if (err.code === 'ERR_AUTH_FORBIDDEN') { return; }
      if (err.code === 'ERR_OUTPUT_LOCKED_BY_EXCEL') {
        var meta = err.meta || {};
        S.s4.lock[fileKey] = { lockedPath: meta.lockedPath || '', suggestedCopyPath: meta.suggestedCopyPath || '' };
        setItemMsg(itemId, 'warn', 'まだ Excel で開かれています。Excel でこのファイルを閉じてから、もう一度押してください。別ファイルへの保存も選べます。');
      } else { setItemMsg(itemId, 'err', errText(err)); }
      renderDetail();
    });
  }

  function jumpToItem(it) {
    var o = outputOf(it.fileKey);
    if (!o) { return; }
    if (!S.s4 || S.s4.jumping) { return; }
    if (!LIVE) { setItemMsg(it.itemId, 'warn', ERR_TEXT.ERR_PREVIEW); renderDetail(); return; }
    var s4 = S.s4;
    s4.jumping = true;
    setItemMsg(it.itemId, 'busy', 'Excel で開いています…');
    renderDetail();
    api('POST', '/api/excel/jump', {
      path: o.outputPath, sheetName: it.sheetName,
      targetKind: it.targetKind === 'shape' || it.targetKind === 'chart' ? 'shape' : 'cell',
      address: it.address
    }).then(function () {
      s4.jumping = false;
      if (S.s4 !== s4) { return; }
      setItemMsg(it.itemId, '', 'Excel で該当箇所を表示しました。'); renderDetail();
    }, function (err) {
      s4.jumping = false;
      if (S.s4 !== s4) { return; }
      if (err.code !== 'ERR_AUTH_FORBIDDEN') {
        setItemMsg(it.itemId, 'err', 'Excel で該当箇所を表示できませんでした。Excel でセルの編集中やダイアログの表示中の場合は、それを終えてからもう一度押してください。（' + errText(err) + '）');
      } else { setItemMsg(it.itemId, '', ''); }
      renderDetail();
    });
  }

  function onAnother() {
    var pending = outputs().some(function (o) { return o.pendingUnpublishedChanges; }) || (S.s4 && Object.keys(S.s4.lock).length > 0);
    var go = pending ? dialog({
      title: 'まだ Excel ファイルに反映していない調整があります',
      body: 'このまま別のファイルへ進むと、未反映の調整は Excel ファイルに入りません（履歴の［検品票を見る］から後で反映できます）。',
      ok: '別のファイルへ進む', cancel: '戻って保存する'
    }) : Promise.resolve(true);
    go.then(function (yes) { if (yes) { onLeaveJob(); } });
  }

  /* ================= テキスト翻訳 ================= */
  function analyzeInput(text) {
    var s = String(text || '').replace(/\r\n?/g, '\n').replace(/\n$/, '');
    if (!s.trim()) { return { kind: 'empty' }; }
    if (s.indexOf('\t') >= 0) {
      var rows = 1, cols = 1, maxCols = 1, i = 0, inQ = false, atStart = true, c;
      for (i = 0; i < s.length; i += 1) {
        c = s.charAt(i);
        if (inQ) {
          if (c === '"') { if (s.charAt(i + 1) === '"') { i += 1; } else { inQ = false; } }
        } else if (c === '"' && atStart) { inQ = true; atStart = false; }
        else if (c === '\t') { cols += 1; atStart = true; }
        else if (c === '\n') { if (cols > maxCols) { maxCols = cols; } rows += 1; cols = 1; atStart = true; }
        else { atStart = false; }
      }
      if (cols > maxCols) { maxCols = cols; }
      return { kind: 'tsv', rows: rows, cols: maxCols };
    }
    if (/^"[\s\S]*"$/.test(s) && s.indexOf('\n') >= 0 && !/(^|[^"])"([^"]|$)/.test(s.slice(1, -1).replace(/""/g, ''))) { return { kind: 'cell' }; }
    if (s.indexOf('\n') >= 0) { return { kind: 'multiline' }; }
    return { kind: 'plain' };
  }
  function updateTxDetect() {
    var text = $('txInput').value;
    var a = analyzeInput(text);
    var el = $('txDetect');
    var len = text.replace(/\s/g, '').length;
    $('txCount').textContent = len ? num(len) + ' 文字' : '';
    if (a.kind === 'tsv') {
      el.className = 'tx-line l-info';
      el.textContent = '表形式（' + a.rows + ' 行 × ' + a.cols + ' 列）を検出しました — 行・列の位置と空欄を保ったまま訳します';
    } else if (a.kind === 'cell') {
      el.className = 'tx-line l-info';
      el.textContent = 'Excel の 1 セル（セル内改行あり）を検出しました — 改行を保ったまま訳します';
    } else {
      el.className = 'tx-line';
      el.textContent = 'Ctrl+Enter で翻訳';
    }
    el.title = el.textContent;
    $('btnTranslate').disabled = S.tx.busy || a.kind === 'empty';
    $('btnClear').disabled = S.tx.busy || (!text && !S.tx.res && !S.tx.error);
  }
  function markTxStale() {
    if (!S.tx.res || S.tx.busy) { return; }
    var stale = $('txInput').value !== S.tx.sentText || S.tx.sentKey !== txKey();
    if (stale !== S.tx.stale) { S.tx.stale = stale; renderTx(); }
  }
  function txKey() { return [S.settings.direction, S.settings.unitMode, S.register].join('|'); }
  function quoteCell(s) { return '"' + String(s).replace(/\r\n?/g, '\n').replace(/"/g, '""') + '"'; }

  function txCopyTexts(res) {
    var plain = typeof res.plainCopyText === 'string' ? res.plainCopyText : String(res.displayText || '');
    var grid = typeof res.excelTsvCopyText === 'string' ? res.excelTsvCopyText : null;
    if (grid === null && Array.isArray(res.previewRows)) {
      grid = res.previewRows.map(function (row) {
        return (Array.isArray(row) ? row : []).map(function (c) { var v = String(c === null || c === undefined ? '' : c); return /[\t\n"]/.test(v) ? quoteCell(v) : v; }).join('\t');
      }).join('\r\n');
    }
    var one = typeof res.excelOneCellCopyText === 'string' ? res.excelOneCellCopyText : quoteCell(res.displayText || '');
    return { plain: plain, grid: grid === null ? plain : grid, one: one };
  }

  function renderTx() {
    var tx = S.tx, res = tx.res;
    var out = clear($('txOut')), badges = clear($('txBadges')), note = $('txNote');
    var main = $('btnCopyMain'), alt = $('btnCopyAlt'), shorten = $('btnShorten');
    note.className = 'tx-line'; note.textContent = ''; note.title = '';
    out.className = 'tx-out';
    main.style.minWidth = ''; alt.style.minWidth = '';

    if (tx.busy) {
      add(out, h('p', { class: 'tx-busy', text: tx.shortening ? '短めの表現を作っています…（数値と条件は保ちます）' : '翻訳しています…（数値と条件を照合しながら進めます）' }));
    } else if (tx.error) {
      var p = h('p', { class: 'tx-err' }, [mk('err'), ' ' + errText(tx.error)]);
      var txFix = copilotFixAction(tx.error);
      if (txFix) { p.appendChild(btn(txFix.label, 'btn-sm', txFix.fn)); }
      add(out, p);
    } else if (!res) {
      add(out, h('p', { class: 'tx-empty', text: 'ここに訳文が表示されます。数値は原文と自動で照合します。' }));
    }

    var kind = res ? (res.inputKind === 'tsv' || res.inputKind === 'multiline' ? res.inputKind : 'plain') : 'plain';
    if (res && !tx.busy && !tx.error) {
      var en = res.directionResolved !== 'en_to_ja';
      if (tx.stale) { out.className = 'tx-out is-stale'; }
      if (kind === 'tsv' && Array.isArray(res.previewRows) && res.previewRows.length) {
        var width = 0;
        res.previewRows.forEach(function (row) { if (Array.isArray(row) && row.length > width) { width = row.length; } });
        add(out, h('table', { class: 'grid-t' + (en ? ' en' : '') }, h('tbody', null, res.previewRows.map(function (row) {
          var cells = [], i, v;
          for (i = 0; i < width; i += 1) {
            v = Array.isArray(row) && row[i] !== null && row[i] !== undefined ? String(row[i]) : '';
            cells.push(h('td', { class: v === '' ? 'g-empty' : (/^[\s(（+\-−▲△$¥€£]*[\d][\d,.]*\s*[%）)]*$/.test(v) ? 'g-num' : ''), text: v }));
          }
          return h('tr', null, cells);
        }))));
      } else {
        add(out, h('p', { class: 'tx-text' + (en ? ' en' : ''), text: String(res.displayText || '') }));
      }

      var nc = res.numberCheck || {};
      if (Number(nc.total) > 0) {
        badges.appendChild(nc.ok ? badge('ok', '数値 ' + num(nc.matched) + ' / ' + num(nc.total) + ' 一致')
          : badge('err', '数値 ' + num(nc.matched) + ' / ' + num(nc.total) + ' — 要確認'));
      } else { badges.appendChild(badge('', '数値なし', true)); }
      if (res.auditTier === 'pass2_verified') { badges.appendChild(badge('ok', '抜け漏れ監査済')); }
      else if (res.auditTier === 'glossary_only') { badges.appendChild(badge('', '用語集どおり', true)); }
      if (DIR_LABEL[res.directionResolved]) { badges.appendChild(badge('', DIR_LABEL[res.directionResolved], true)); }

      var warns = (Array.isArray(res.warnings) ? res.warnings : []).map(function (w) {
        return safeText(typeof w === 'string' ? w : (w && (w.text || w.message)), '');
      }).filter(Boolean);
      if (tx.stale) {
        note.className = 'tx-line l-warn';
        note.textContent = '△ 原文または条件が変わりました。［翻訳する］を押すと訳文を更新します。';
      } else if (warns.length) {
        note.className = 'tx-line l-warn';
        note.textContent = '△ ' + warns.join(' ／ ');
      } else if (kind === 'tsv' && res.gridDimensions) {
        note.textContent = res.gridDimensions.rows + ' 行 × ' + res.gridDimensions.cols + ' 列 — そのまま Excel の同じ範囲に貼り付けられます';
      } else if (kind === 'multiline') {
        note.textContent = 'セルを選んだまま貼るときは［Excel の 1 セル用にコピー］が便利です';
      }
      note.title = note.textContent;
    }

    var ready = !!res && !tx.busy && !tx.error;
    main.disabled = !ready; shorten.disabled = !ready || tx.stale;
    if (kind === 'tsv') { main.textContent = 'Excel 形式でコピー'; alt.textContent = 'テキストとしてコピー'; alt.hidden = false; }
    else if (kind === 'multiline') { main.textContent = 'コピー'; alt.textContent = 'Excel の 1 セル用にコピー'; alt.hidden = false; }
    else { main.textContent = 'コピー'; alt.hidden = true; }
    alt.disabled = !ready;
    main.setAttribute('data-kind', kind);
    $('btnTranslate').textContent = tx.busy && !tx.shortening ? '翻訳しています…' : '翻訳する';
    updateTxDetect();
  }

  function runTranslate(shorten) {
    var tx = S.tx;
    if (tx.busy) { return; }
    var text = shorten ? tx.sentText : $('txInput').value;
    if (!text.trim()) { return; }
    if (shorten && !tx.res) { return; }
    /* 表形式はセル内改行を保った TSV を渡す（表示用テキストでは行と改行の区別が失われる） */
    var prev = shorten ? String((tx.res.inputKind === 'tsv' && tx.res.excelTsvCopyText) || tx.res.displayText || '') : null;
    var key = txKey();
    tx.busy = true; tx.shortening = !!shorten; tx.error = null;
    renderTx();
    api('POST', '/api/translate/text', {
      text: text,
      direction: S.settings.direction,
      unitMode: S.settings.unitMode,
      register: S.register,
      shorten: !!shorten,
      previousTranslation: prev
    }).then(function (j) {
      tx.busy = false; tx.shortening = false;
      tx.res = j; tx.sentText = text; tx.sentKey = key;
      tx.stale = $('txInput').value !== text || key !== txKey();
      renderTx();
    }, function (err) {
      tx.busy = false; tx.shortening = false;
      if (err.code === 'ERR_AUTH_FORBIDDEN') { renderTx(); return; }
      if (shorten) {
        renderTx();
        var note = $('txNote');
        note.className = 'tx-line l-warn';
        note.textContent = '△ 短い表現を作れませんでした。' + errText(err);
        note.title = note.textContent;
        var shortFix = copilotFixAction(err);
        if (shortFix) { note.appendChild(D.createTextNode(' ')); note.appendChild(btn(shortFix.label, 'btn-sm', shortFix.fn)); }
        return;
      }
      tx.error = err; tx.res = null;
      renderTx();
    });
  }
  function onClearText() {
    if (S.tx.busy) { return; }
    $('txInput').value = '';
    S.tx = { busy: false, res: null, sentText: '', stale: false, error: null };
    renderTx();
    $('txInput').focus();
  }

  function legacyCopy(text) {
    return new Promise(function (resolve, reject) {
      var ta = h('textarea', { class: 'sr', 'aria-hidden': 'true', tabindex: '-1' });
      ta.value = text;
      D.body.appendChild(ta);
      ta.select();
      var ok = false;
      try { ok = D.execCommand('copy'); } catch (e) { ok = false; }
      D.body.removeChild(ta);
      if (ok) { resolve(); } else { reject(new Error('copy')); }
    });
  }
  function copyText(text, button) {
    var p = (navigator.clipboard && window.isSecureContext)
      ? navigator.clipboard.writeText(text).catch(function () { return legacyCopy(text); })
      : legacyCopy(text);
    p.then(function () {
      var label = button.textContent;
      if (button.getAttribute('data-flash')) { return; }
      button.style.minWidth = button.offsetWidth + 'px';
      button.setAttribute('data-flash', '1');
      button.textContent = '✔ コピーしました';
      setTimeout(function () {
        button.removeAttribute('data-flash');
        if (button.textContent === '✔ コピーしました') { button.textContent = label; }
      }, 1400);
    }, function () {
      var note = $('txNote');
      note.className = 'tx-line l-warn';
      note.textContent = '△ コピーできませんでした。訳文を選択して Ctrl+C でコピーしてください。';
    });
  }
  function onCopy(which) {
    var res = S.tx.res;
    if (!res || S.tx.busy) { return; }
    var t = txCopyTexts(res);
    var kind = $('btnCopyMain').getAttribute('data-kind');
    if (which === 'main') { copyText(kind === 'tsv' ? t.grid : t.plain, $('btnCopyMain')); }
    else { copyText(kind === 'tsv' ? t.plain : t.one, $('btnCopyAlt')); }
  }

  /* ================= 起動 ================= */
  function bind() {
    Array.prototype.forEach.call(D.querySelectorAll('.tab'), function (b) {
      b.addEventListener('click', function () { setTab(b.getAttribute('data-tab'), false); });
      b.addEventListener('keydown', function (e) {
        var k = e.key;
        if (k === 'ArrowRight' || k === 'ArrowLeft') { e.preventDefault(); setTab(S.tab === 'file' ? 'text' : 'file', true); }
        else if (k === 'Home') { e.preventDefault(); setTab('file', true); }
        else if (k === 'End') { e.preventDefault(); setTab('text', true); }
      });
    });
    $('btnSignin').addEventListener('click', signin);
    $('btnReconnect').addEventListener('click', reconnect);
    $('btnQuit').addEventListener('click', onQuit);
    D.addEventListener('change', onSettingChange);

    $('btnPick').addEventListener('click', onPick);
    $('fileInput').addEventListener('change', function () {
      var list = Array.prototype.slice.call(this.files || []);
      this.value = '';
      if (list.length) { handleFiles(list); }
    });
    $('pathForm').addEventListener('submit', onPathSubmit);
    $('btnResume').addEventListener('click', onResume);
    $('btnDiscard').addEventListener('click', onDiscard);
    bindDrag();

    $('btnSelectVisible').addEventListener('click', onBulkSelect);
    $('btnBackS1').addEventListener('click', onBackToS1);
    $('btnDest').addEventListener('click', onChangeDest);
    $('btnStart').addEventListener('click', onStart);

    $('btnPause').addEventListener('click', onPause);
    $('btnS3Home').addEventListener('click', onLeaveJob);
    $('btnAnother').addEventListener('click', onAnother);

    var input = $('txInput');
    input.addEventListener('input', function () { updateTxDetect(); markTxStale(); });
    input.addEventListener('keydown', function (e) {
      if (e.key === 'Enter' && (e.ctrlKey || e.metaKey)) { e.preventDefault(); runTranslate(false); }
    });
    $('btnTranslate').addEventListener('click', function () { runTranslate(false); });
    $('btnClear').addEventListener('click', onClearText);
    $('btnShorten').addEventListener('click', function () { runTranslate(true); });
    $('btnCopyMain').addEventListener('click', function () { onCopy('main'); });
    $('btnCopyAlt').addEventListener('click', function () { onCopy('alt'); });
  }

  function start() {
    bind();
    setTab(S.tab, false);
    syncSettingsUI();
    renderResume();
    renderRecent();
    renderTx();
    if (!LIVE) { setS1Msg('', 'プレビュー表示です。Yakulingo を起動すると翻訳できます。'); }

    var aj = BOOT.activeJob, ai = BOOT.activeInspect;
    if (aj && aj.jobId && isDone(aj.status)) {
      enterS4(aj, false);
      if (!aj.ledger || !Array.isArray(aj.outputs)) {
        refetchJob().then(function () { if (S.job && S.stage === 's4') { enterS4(S.job, false); } });
      }
    } else if (aj && aj.jobId && (isRunning(aj.status) || aj.status === 'failed')) {
      S.jobId = aj.jobId; S.job = aj;
      renderS3();
      setStage('s3');
      if (aj.status !== 'failed') { schedulePoll(0); }
    } else if (ai && Array.isArray(ai.files) && ai.files.length) {
      S.inspect = ai;
      S.sources = ai.files.map(function (f) { return f.source; }).filter(Boolean);
      var saved = store('yaku.sel');
      var mine = saved && saved.id === ai.inspectId ? saved : null;
      initSelection(mine ? mine.sel : null);
      var changed = ai.files.filter(function (f) { return !samePath(f.effectiveOutputDir, f.defaultOutputDir) && f.outputDirWritable !== false; })[0];
      S.outputDirOverride = mine && mine.dir ? mine.dir : (changed ? changed.effectiveOutputDir : null);
      renderS2();
      setStage('s2');
    } else {
      setStage('s1');
    }
    pollHealth();
  }

  start();
})();
