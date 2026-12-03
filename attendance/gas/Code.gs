/**
 * 出席簿アプリ（Google Apps Script 版）
 *
 * データはこのスプレッドシートの「data」シートに、1件ずつ（クラス・講座・クラスの1日分の記録・連絡など）
 * JSON で保存します。複数の先生が同時に入力しても上書きし合わないよう、画面からは
 * 「変わった項目だけ」が送られ、ここでロックを取ってから反映します。
 *
 * 使える人：スプレッドシートの持ち主と、「users」シートにメールアドレスを書いた先生だけ。
 */

const DATA_SHEET = 'data';
const USERS_SHEET = 'users';
const NONE = '_none'; // クラスが特定できなかった連絡の置き場

// ---------------- Web アプリ ----------------
function doGet() {
  try {
    checkUser_();
  } catch (e) {
    return HtmlService.createHtmlOutput(
      '<p style="font-family:sans-serif;padding:24px;line-height:1.8">' + escapeHtml_(e.message) + '</p>'
    ).setTitle('出席簿');
  }
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('出席簿')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/**
 * 画面からの同期。ops を反映し、since 以降に変わった行を返す。
 * op: { k: キー, set: 値 } / { k, init: true }（なければ空で作る） / { k, del: true } / { k, p: [パス], v: 値（null で削除） }
 */
function sync(ops, since) {
  const user = checkUser_();
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sh = dataSheet_();
    const n = sh.getLastRow() - 1;
    const vals = n > 0 ? sh.getRange(2, 1, n, 4).getValues() : [];
    const idx = {};
    vals.forEach(function (r, i) { idx[String(r[0])] = i; });
    const now = Date.now();
    const dirty = [];

    (ops || []).forEach(function (op) {
      let i = idx[op.k];
      let cur = (i !== undefined && vals[i][1]) ? JSON.parse(vals[i][1]) : undefined;
      if (op.del) cur = undefined;
      else if (op.init) { if (!cur || typeof cur !== 'object') cur = {}; }
      else if (Object.prototype.hasOwnProperty.call(op, 'set')) cur = op.set;
      else if (!op.p || !op.p.length) cur = (op.v === null ? undefined : op.v);
      else {
        if (!cur || typeof cur !== 'object') cur = {};
        setPath_(cur, op.p, op.v);
      }
      const json = cur === undefined ? '' : JSON.stringify(cur);
      if (json.length > 49000) throw new Error('1件のデータが大きすぎます（' + op.k + '）');
      if (i === undefined) {
        vals.push([op.k, json, now, user]);
        i = vals.length - 1;
        idx[op.k] = i;
      } else {
        vals[i][1] = json; vals[i][2] = now; vals[i][3] = user;
      }
      if (dirty.indexOf(i) < 0) dirty.push(i);
    });

    // 変わった行だけ、連続する範囲ごとに書き込む
    dirty.sort(function (a, b) { return a - b; });
    let start = null, prev = null;
    const write = function (s, e) { sh.getRange(s + 2, 1, e - s + 1, 4).setValues(vals.slice(s, e + 1)); };
    dirty.forEach(function (i) {
      if (start === null) { start = prev = i; }
      else if (i === prev + 1) { prev = i; }
      else { write(start, prev); start = prev = i; }
    });
    if (start !== null) write(start, prev);

    const rows = vals
      .filter(function (r) { return Number(r[2]) >= (since || 0); })
      .map(function (r) { return { k: String(r[0]), v: String(r[1] || '') }; });
    return { now: now, rows: rows, user: user };
  } finally {
    lock.releaseLock();
  }
}

// ---------------- 保護者からの連絡フォーム ----------------
/** フォーム送信時（インストール型トリガー）。回答を「連絡」として data に追加する。 */
function onFormSubmit(e) {
  const nv = (e && e.namedValues) || {};
  const get = function (hints) {
    for (const k in nv) {
      if (k.indexOf('タイムスタンプ') >= 0) continue;
      if (hints.some(function (h) { return k.indexOf(h) >= 0; })) return String((nv[k] || [''])[0] || '').trim();
    }
    return '';
  };
  const raw = {
    date: get(['日付', '欠席日', '日にち']),
    cls: get(['クラス', '組']),
    no: get(['番号']),
    name: get(['氏名', '名前']),
    type: get(['区分', '種別']),
    period: get(['時限', '何限']),
    reason: get(['理由', '症状', '備考']),
  };

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sh = dataSheet_();
    const n = sh.getLastRow() - 1;
    const vals = n > 0 ? sh.getRange(2, 1, n, 2).getValues() : [];
    const classes = vals
      .filter(function (r) { return String(r[0]).indexOf('class:') === 0 && r[1]; })
      .map(function (r) { return JSON.parse(r[1]); });
    const c = classes.filter(function (x) { return norm_(x.name) === norm_(raw.cls); })[0];
    const s = c ? matchStudent_(c, raw.no, raw.name) : null;
    const id = Utilities.getUuid().replace(/-/g, '').slice(0, 16);
    const ct = {
      id: id,
      date: parseDate_(raw.date) || Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd'),
      sid: s ? s.id : null,
      rawCls: raw.cls, rawNo: raw.no, rawName: raw.name,
      type: parseType_(raw.type), period: raw.period, reason: raw.reason,
      via: '連絡フォーム', receivedAt: new Date().toISOString(), applied: false,
    };
    sh.appendRow(['ct:' + (c ? c.id : NONE) + ':' + id, JSON.stringify(ct), Date.now(), 'form']);
  } finally {
    lock.releaseLock();
  }
}

// ---------------- 初期設定・メニュー ----------------
function onOpen() {
  SpreadsheetApp.getUi().createMenu('出席簿')
    .addItem('初期設定（最初に1回）', 'setup')
    .addItem('連絡フォームのクラス一覧を更新', 'updateFormClasses')
    .addToUi();
}

/** シート・保護者用フォーム・フォーム送信トリガーを用意する。何度実行しても大丈夫。 */
function setup() {
  const ss = SpreadsheetApp.getActive();
  dataSheet_();
  let us = ss.getSheetByName(USERS_SHEET);
  if (!us) {
    us = ss.insertSheet(USERS_SHEET);
    us.getRange(1, 1, 1, 2).setValues([['メールアドレス（この出席簿を使える先生）', 'メモ']]);
  }

  const props = PropertiesService.getScriptProperties();
  let form = null;
  const fid = props.getProperty('FORM_ID');
  if (fid) { try { form = FormApp.openById(fid); } catch (err) { form = null; } }
  if (!form) {
    const names = classNames_();
    form = FormApp.create('欠席・遅刻・早退の連絡');
    form.setDescription('お子さんが欠席・遅刻・早退するときは、こちらからご連絡ください。');
    form.addDateItem().setTitle('日付').setRequired(true);
    form.addListItem().setTitle('クラス').setChoiceValues(names.length ? names : ['1-1']).setRequired(true);
    form.addTextItem().setTitle('出席番号');
    form.addTextItem().setTitle('生徒氏名').setRequired(true);
    form.addMultipleChoiceItem().setTitle('区分').setChoiceValues(['欠席', '遅刻', '早退', '忌引']).setRequired(true);
    form.addTextItem().setTitle('時限（遅刻・早退の場合。例：3限から）');
    form.addParagraphTextItem().setTitle('理由');
    form.setDestination(FormApp.DestinationType.SPREADSHEET, ss.getId());
    props.setProperty('FORM_ID', form.getId());
  }
  try { form.setRequireLogin(false); } catch (err) { /* 学校の設定で変更できない場合はそのまま */ }

  const has = ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'onFormSubmit'; });
  if (!has) ScriptApp.newTrigger('onFormSubmit').forSpreadsheet(ss).onFormSubmit().create();

  const msg = '初期設定が完了しました。\n\n■ 保護者用フォーム（このURLを保護者に案内）\n' + form.getPublishedUrl() +
    '\n\n■ フォームの編集\n' + form.getEditUrl();
  try { SpreadsheetApp.getUi().alert(msg); } catch (err) { Logger.log(msg); }
}

/** 出席簿のクラス名を、保護者用フォームの「クラス」の選択肢に反映する。 */
function updateFormClasses() {
  const fid = PropertiesService.getScriptProperties().getProperty('FORM_ID');
  if (!fid) throw new Error('先に「初期設定」を実行してください');
  const names = classNames_();
  if (!names.length) throw new Error('出席簿にクラスが登録されていません');
  const form = FormApp.openById(fid);
  const item = form.getItems(FormApp.ItemType.LIST).filter(function (it) { return it.getTitle().indexOf('クラス') >= 0; })[0];
  if (!item) throw new Error('フォームに「クラス」の質問が見つかりません');
  item.asListItem().setChoiceValues(names);
  try { SpreadsheetApp.getUi().alert('フォームのクラス一覧を更新しました：' + names.join('、')); } catch (err) { /* 実行ログのみ */ }
}

// ---------------- 内部関数 ----------------
function checkUser_() {
  const email = String(Session.getActiveUser().getEmail() || '').toLowerCase();
  if (!email) throw new Error('学校のGoogleアカウントでログインしてから開いてください。');
  const owner = String(Session.getEffectiveUser().getEmail() || '').toLowerCase();
  if (email === owner) return email;
  const sh = SpreadsheetApp.getActive().getSheetByName(USERS_SHEET);
  const n = sh ? sh.getLastRow() - 1 : 0;
  const list = n > 0 ? sh.getRange(2, 1, n, 1).getValues().map(function (r) { return String(r[0]).trim().toLowerCase(); }) : [];
  if (list.indexOf(email) < 0) {
    throw new Error('この出席簿を使う権限がありません（' + email + '）。管理者に、スプレッドシートの「users」シートへの登録を依頼してください。');
  }
  return email;
}

function dataSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(DATA_SHEET);
  if (!sh) {
    sh = ss.insertSheet(DATA_SHEET);
    sh.getRange(1, 1, 1, 4).setValues([['key', 'json', 'updatedAt', 'updatedBy']]);
    sh.getRange(1, 1, sh.getMaxRows(), 2).setNumberFormat('@');
  }
  return sh;
}

function classNames_() {
  const sh = dataSheet_();
  const n = sh.getLastRow() - 1;
  const vals = n > 0 ? sh.getRange(2, 1, n, 2).getValues() : [];
  return vals
    .filter(function (r) { return String(r[0]).indexOf('class:') === 0 && r[1]; })
    .map(function (r) { return JSON.parse(r[1]).name; })
    .sort(function (a, b) { return a.localeCompare(b, 'ja', { numeric: true }); });
}

function setPath_(obj, path, v) {
  let o = obj;
  for (let i = 0; i < path.length - 1; i++) {
    const k = path[i];
    if (!o[k] || typeof o[k] !== 'object' || Array.isArray(o[k])) o[k] = {};
    o = o[k];
  }
  const last = path[path.length - 1];
  if (v === null) delete o[last]; else o[last] = v;
}

function norm_(s) { return String(s == null ? '' : s).normalize('NFKC').replace(/[\s　]/g, ''); }

function matchStudent_(c, no, name) {
  const ss = c.students || [];
  const n = parseInt(norm_(no), 10);
  const nm = norm_(name);
  if (nm) { const s = ss.filter(function (x) { return norm_(x.name) === nm; })[0]; if (s) return s; }
  if (!isNaN(n)) {
    const s = ss.filter(function (x) { return x.no === n; })[0];
    if (s && (!nm || norm_(s.name).indexOf(nm.slice(0, 2)) >= 0)) return s;
  }
  return null;
}

function parseType_(v) {
  const s = norm_(v);
  if (s.indexOf('忌引') >= 0) return 'mourning';
  if (s.indexOf('遅刻') >= 0) return 'late';
  if (s.indexOf('早退') >= 0) return 'early';
  return 'absent';
}

function parseDate_(v) {
  const s = norm_(v);
  const pad = function (x) { return ('0' + x).slice(-2); };
  let m = s.match(/(\d{4})[\/\-年.](\d{1,2})[\/\-月.](\d{1,2})/);
  if (m) return m[1] + '-' + pad(m[2]) + '-' + pad(m[3]);
  m = s.match(/(\d{1,2})[\/月](\d{1,2})/);
  if (m) {
    const now = new Date();
    let y = now.getFullYear();
    const mo = Number(m[1]);
    if (mo - (now.getMonth() + 1) > 6) y--; else if ((now.getMonth() + 1) - mo > 6) y++;
    return y + '-' + pad(mo) + '-' + pad(m[2]);
  }
  return null;
}

function escapeHtml_(s) {
  return String(s).replace(/[&<>"']/g, function (c) {
    return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c];
  });
}
