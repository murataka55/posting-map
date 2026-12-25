/**
 * ポスティング記録アプリ API（Google Apps Script）
 *
 * 画面（index.html）は GitHub Pages に置き、このスクリプトは
 * スプレッドシートへの読み書きだけを担当します。
 *
 * 初期設定：
 *  1. スプレッドシートの「拡張機能 > Apps Script」にこのコードを貼り付ける
 *  2. 「プロジェクトの設定 > スクリプト プロパティ」で
 *     プロパティ名 PASSCODE、値にチームの合言葉 を追加する
 *  3. 「デプロイ > 新しいデプロイ > ウェブアプリ」
 *     実行するユーザー：自分 / アクセスできるユーザー：全員
 *  4. 発行された /exec のURLを index.html の GAS_URL に貼る
 */

const SHEET_NAME = 'records';
const HEADERS = ['日時', '記録者', '建物ID', '緯度', '経度', '状態', '部数', 'メモ', '形状'];

/** 記録の一覧を返す：GET ?action=list&key=合言葉 */
function doGet(e) {
  const p = (e && e.parameter) || {};
  if (!checkKey_(p.key)) return json_({ ok: false, error: 'auth' });
  if (p.action === 'ping') return json_({ ok: true });
  if (p.action === 'list') return json_({ ok: true, records: getRecords_() });
  return json_({ ok: false, error: 'unknown action' });
}

/** 記録を1件追加：POST（本文は text/plain の JSON）{ key, action:'save', rec } */
function doPost(e) {
  let body;
  try {
    body = JSON.parse(e.postData.contents);
  } catch (err) {
    return json_({ ok: false, error: 'bad request' });
  }
  if (!checkKey_(body.key)) return json_({ ok: false, error: 'auth' });
  if (body.action === 'save') return json_(saveRecord_(body.rec || {}));
  return json_({ ok: false, error: 'unknown action' });
}

// ===== 内部処理 =====

function checkKey_(key) {
  const pass = PropertiesService.getScriptProperties().getProperty('PASSCODE');
  return !!pass && key === pass;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(HEADERS);
    sh.setFrozenRows(1);
  }
  return sh;
}

function getRecords_() {
  const sh = getSheet_();
  const last = sh.getLastRow();
  if (last < 2) return [];
  const values = sh.getRange(2, 1, last - 1, HEADERS.length).getValues();
  return values.map(function (r) {
    return {
      time: r[0] instanceof Date ? r[0].getTime() : new Date(r[0]).getTime(),
      user: String(r[1]),
      id: String(r[2]),
      lat: Number(r[3]),
      lng: Number(r[4]),
      status: String(r[5]),
      count: r[6],
      memo: String(r[7]),
      shape: String(r[8])
    };
  });
}

function saveRecord_(rec) {
  if (!rec.id || !rec.status) return { ok: false, error: 'missing fields' };
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const now = new Date();
    getSheet_().appendRow([
      now,
      String(rec.user || '不明').slice(0, 50),
      String(rec.id).slice(0, 50),
      Number(rec.lat) || '',
      Number(rec.lng) || '',
      String(rec.status).slice(0, 20),
      rec.count === '' || rec.count == null ? '' : Number(rec.count),
      String(rec.memo || '').slice(0, 500),
      String(rec.shape || '').slice(0, 40000)
    ]);
    return { ok: true, time: now.getTime() };
  } finally {
    lock.releaseLock();
  }
}
