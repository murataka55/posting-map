/**
 * ポスティング記録アプリ API（Google Apps Script）
 *
 * 画面（index.html）は GitHub Pages に置き、このスクリプトは
 * スプレッドシートへの読み書きだけを担当します。
 *
 * 初期設定：
 *  1. スプレッドシートの「拡張機能 > Apps Script」にこのコードを貼り付ける
 *  2. 「プロジェクトの設定 > スクリプト プロパティ」に次の2つを追加する
 *       PASSCODE       … メンバー用の合言葉
 *       ADMIN_PASSCODE … 管理者用の合言葉（メンバー用とは別のもの）
 *  3. 「デプロイ > デプロイを管理 > 編集 > バージョン：新バージョン > デプロイ」
 *     実行するユーザー：自分 / アクセスできるユーザー：全員
 */

const SHEETS = {
  records:     ['日時', '記録者', '建物ID', '緯度', '経度', '状態', '部数', 'メモ', '形状'],
  users:       ['名前', '登録日時'],
  assignments: ['日時', '建物ID', '担当者', '緯度', '経度', '形状', '操作者']
};

// ===== 入口 =====

function doGet(e) {
  const p = (e && e.parameter) || {};
  const role = role_(p.key);
  if (!role) return json_({ ok: false, error: 'auth' });

  if (p.action === 'login' || p.action === 'ping') return json_({ ok: true, role: role });
  if (p.action === 'list') {
    return json_({
      ok: true,
      role: role,
      records: getRecords_(),
      users: getUsers_(),
      assignments: getAssignments_()
    });
  }
  return json_({ ok: false, error: 'unknown action' });
}

function doPost(e) {
  let body;
  try {
    body = JSON.parse(e.postData.contents);
  } catch (err) {
    return json_({ ok: false, error: 'bad request' });
  }
  const role = role_(body.key);
  if (!role) return json_({ ok: false, error: 'auth' });

  if (body.action === 'register') return json_(withLock_(() => registerUser_(body.name)));
  if (body.action === 'save')     return json_(withLock_(() => saveRecord_(body.rec || {})));
  if (body.action === 'assign') {
    if (role !== 'admin') return json_({ ok: false, error: 'forbidden' });
    return json_(withLock_(() => saveAssignments_(body.items || [], body.assignee, body.by)));
  }
  return json_({ ok: false, error: 'unknown action' });
}

// ===== 認証 =====

function role_(key) {
  if (!key) return '';
  const props = PropertiesService.getScriptProperties();
  const admin = props.getProperty('ADMIN_PASSCODE');
  const member = props.getProperty('PASSCODE');
  if (admin && key === admin) return 'admin';
  if (member && key === member) return 'member';
  return '';
}

// ===== シート共通 =====

function sheet_(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(SHEETS[name]);
    sh.setFrozenRows(1);
  }
  return sh;
}

function rows_(name) {
  const sh = sheet_(name);
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, SHEETS[name].length).getValues();
}

function time_(v) {
  return v instanceof Date ? v.getTime() : new Date(v).getTime();
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    return fn();
  } finally {
    lock.releaseLock();
  }
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function count_(v) {
  const n = parseInt(v, 10);
  return isNaN(n) || n < 0 ? '' : Math.min(n, 9999);
}

function clean_(s, max) {
  return String(s == null ? '' : s).trim().slice(0, max);
}

// ===== ユーザー =====

function getUsers_() {
  return rows_('users')
    .map(r => ({ name: String(r[0]), time: time_(r[1]) }))
    .filter(u => u.name);
}

function registerUser_(name) {
  name = clean_(name, 30);
  if (!name) return { ok: false, error: 'name required' };
  const exists = getUsers_().some(u => u.name === name);
  if (!exists) sheet_('users').appendRow([name, new Date()]);
  return { ok: true, exists: exists };
}

// ===== 配布記録 =====

function getRecords_() {
  return rows_('records').map(r => ({
    time: time_(r[0]),
    user: String(r[1]),
    id: String(r[2]),
    lat: Number(r[3]),
    lng: Number(r[4]),
    status: String(r[5]),
    count: r[6] === '' ? '' : Number(r[6]),
    memo: String(r[7]),
    shape: String(r[8])
  }));
}

function saveRecord_(rec) {
  if (!rec.id || !rec.status) return { ok: false, error: 'missing fields' };
  const now = new Date();
  sheet_('records').appendRow([
    now,
    clean_(rec.user || '不明', 30),
    clean_(rec.id, 50),
    Number(rec.lat) || '',
    Number(rec.lng) || '',
    clean_(rec.status, 20),
    count_(rec.count),
    clean_(rec.memo, 500),
    clean_(rec.shape, 40000)
  ]);
  return { ok: true, time: now.getTime() };
}

// ===== 建物の割り当て =====

function getAssignments_() {
  return rows_('assignments').map(r => ({
    time: time_(r[0]),
    id: String(r[1]),
    assignee: String(r[2]),
    lat: Number(r[3]),
    lng: Number(r[4]),
    shape: String(r[5])
  }));
}

/** assignee が空文字なら割り当て解除 */
function saveAssignments_(items, assignee, by) {
  assignee = clean_(assignee, 30);
  if (!items.length) return { ok: true, count: 0 };
  const now = new Date();
  const values = items.slice(0, 500).map(it => [
    now,
    clean_(it.id, 50),
    assignee,
    Number(it.lat) || '',
    Number(it.lng) || '',
    clean_(it.shape, 40000),
    clean_(by, 30)
  ]);
  const sh = sheet_('assignments');
  sh.getRange(sh.getLastRow() + 1, 1, values.length, values[0].length).setValues(values);
  return { ok: true, count: values.length, time: now.getTime() };
}
