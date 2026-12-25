/**
 * ポスティング記録アプリ API（Google Apps Script）
 *
 * 画面（index.html）は GitHub Pages に置き、このスクリプトは
 * スプレッドシートへの読み書きと、建物の住所の取得を担当します。
 *
 * 初期設定：
 *  1. スプレッドシートの「拡張機能 > Apps Script」にこのコードを貼り付ける
 *  2. 「プロジェクトの設定 > スクリプト プロパティ」に次の2つを追加する
 *       PASSCODE       … メンバー用の合言葉
 *       ADMIN_PASSCODE … 管理者用の合言葉（メンバー用とは別のもの）
 *  3. エディタで関数「testAddress」を選んで「実行」し、権限を許可する
 *     （住所の取得に地図と外部通信の権限が必要なため。初回だけ）
 *  4. 「デプロイ > デプロイを管理 > 編集 > バージョン：新バージョン > デプロイ」
 *     実行するユーザー：自分 / アクセスできるユーザー：全員
 */

const SHEETS = {
  records:     ['日時', '記録者', '建物ID', '緯度', '経度', '状態', '部数', 'メモ', '形状', '住所'],
  users:       ['名前', '登録日時'],
  assignments: ['日時', '建物ID', '担当者', '緯度', '経度', '形状', '操作者', '住所'],
  addresses:   ['建物ID', '住所', '取得元', '取得日時']
};

const ADDRESS_TIME_BUDGET_MS = 60 * 1000;  // 割り当て1回あたり、住所の取得に使う時間の上限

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
  if (body.action === 'save')     return json_(saveRecord_(body.rec || {}));
  if (body.action === 'assign') {
    if (role !== 'admin') return json_({ ok: false, error: 'forbidden' });
    return json_(saveAssignments_(body.items || [], body.assignee, body.by));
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
  const headers = SHEETS[name];
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(headers);
    sh.setFrozenRows(1);
  } else if (sh.getLastColumn() < headers.length) {
    // 列が増えたときは見出しを付け直す（既存のデータはそのまま）
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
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

function clean_(s, max) {
  return String(s == null ? '' : s).trim().slice(0, max);
}

function count_(v) {
  const n = parseInt(v, 10);
  return isNaN(n) || n < 0 ? '' : Math.min(n, 9999);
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
    shape: String(r[8]),
    address: String(r[9] || '')
  }));
}

function saveRecord_(rec) {
  if (!rec.id || !rec.status) return { ok: false, error: 'missing fields' };
  const id = clean_(rec.id, 50);
  // 住所の取得はロックの外で行う（時間がかかるため）
  const address = rec.status === '取消' ? '' : addressOf_(id, Number(rec.lat), Number(rec.lng));
  return withLock_(() => {
    const now = new Date();
    sheet_('records').appendRow([
      now,
      clean_(rec.user || '不明', 30),
      id,
      Number(rec.lat) || '',
      Number(rec.lng) || '',
      clean_(rec.status, 20),
      count_(rec.count),
      clean_(rec.memo, 500),
      clean_(rec.shape, 40000),
      address
    ]);
    return { ok: true, time: now.getTime(), address: address };
  });
}

// ===== 建物の割り当て =====

function getAssignments_() {
  return rows_('assignments').map(r => ({
    time: time_(r[0]),
    id: String(r[1]),
    assignee: String(r[2]),
    lat: Number(r[3]),
    lng: Number(r[4]),
    shape: String(r[5]),
    address: String(r[7] || '')
  }));
}

/** assignee が空文字なら割り当て解除 */
function saveAssignments_(items, assignee, by) {
  assignee = clean_(assignee, 30);
  items = items.slice(0, 500);
  if (!items.length) return { ok: true, count: 0, addresses: {} };

  // 割り当てるときだけ住所を取る（時間の上限を超えた分は、記録したときに取る）
  const addresses = {};
  if (assignee) {
    const start = Date.now();
    items.forEach(it => {
      const id = clean_(it.id, 50);
      const cached = cachedAddress_(id);
      if (cached) addresses[id] = cached;
      else if (Date.now() - start < ADDRESS_TIME_BUDGET_MS) addresses[id] = addressOf_(id, Number(it.lat), Number(it.lng));
    });
  }

  return withLock_(() => {
    const now = new Date();
    const values = items.map(it => {
      const id = clean_(it.id, 50);
      return [now, id, assignee, Number(it.lat) || '', Number(it.lng) || '',
        clean_(it.shape, 40000), clean_(by, 30), addresses[id] || ''];
    });
    const sh = sheet_('assignments');
    sh.getRange(sh.getLastRow() + 1, 1, values.length, values[0].length).setValues(values);
    return { ok: true, count: values.length, time: now.getTime(), addresses: addresses };
  });
}

// ===== 住所の取得 =====

/** 建物IDの住所を返す。保存済みならそれを使い、なければ調べて保存する */
function addressOf_(id, lat, lng) {
  const cached = cachedAddress_(id);
  if (cached) return cached;
  if (!lat || !lng) return '';

  let address = '', source = '';
  try {
    address = googleAddress_(lat, lng);
    source = 'google';
  } catch (err) {
    console.warn('Googleの住所取得に失敗: ' + err);
  }
  if (!address) {
    try {
      address = gsiAddress_(lat, lng);
      source = 'gsi';
    } catch (err) {
      console.warn('地理院の住所取得に失敗: ' + err);
    }
  }
  if (address) {
    withLock_(() => sheet_('addresses').appendRow([id, address, source, new Date()]));
    addrMap_[id] = address;
  }
  return address;
}

let addrMap_ = null;  // 1回のリクエスト内で使う住所の一覧

function cachedAddress_(id) {
  if (!addrMap_) {
    addrMap_ = {};
    rows_('addresses').forEach(r => { if (r[0] && r[1]) addrMap_[String(r[0])] = String(r[1]); });
  }
  return addrMap_[id] || '';
}

/** Googleマップで番地まで調べる（1日の件数に上限あり） */
function googleAddress_(lat, lng) {
  const res = Maps.newGeocoder().setLanguage('ja').setRegion('jp').reverseGeocode(lat, lng);
  if (!res || res.status !== 'OK' || !res.results.length) {
    if (res && res.status === 'OVER_QUERY_LIMIT') throw new Error('OVER_QUERY_LIMIT');
    return '';
  }
  const preferred = ['premise', 'street_address', 'subpremise', 'establishment'];
  const best = res.results.find(r => r.types.some(t => preferred.indexOf(t) >= 0)) || res.results[0];
  return normalizeAddress_(best.formatted_address);
}

/** 国土地理院で町丁目まで調べる（番地は取れない） */
function gsiAddress_(lat, lng) {
  const url = 'https://mreversegeocoder.gsi.go.jp/reverse-geocoder/LonLatToAddress?lat=' + lat + '&lon=' + lng;
  const json = JSON.parse(UrlFetchApp.fetch(url, { muteHttpExceptions: true }).getContentText() || '{}');
  if (!json.results) return '';
  return municipality_(json.results.muniCd) + (json.results.lv01Nm || '');
}

/** 市区町村コード → 「東京都杉並区」（地理院の一覧を読み、結果を保存しておく） */
function municipality_(code) {
  if (!code) return '';
  code = String(code).replace(/^0+/, '');
  const props = PropertiesService.getScriptProperties();
  const saved = props.getProperty('MUNI_' + code);
  if (saved) return saved;
  const text = UrlFetchApp.fetch('https://maps.gsi.go.jp/js/muni.js', { muteHttpExceptions: true }).getContentText();
  const m = text.match(new RegExp('\\["0*' + code + '"\\]\\s*=\\s*\'[^,]*,([^,]*),[^,]*,([^\']*)\''));
  const name = m ? (m[1] + m[2]).replace(/\s/g, '') : '';
  if (name) props.setProperty('MUNI_' + code, name);
  return name;
}

/** 「日本、〒166-0004 東京都杉並区阿佐谷南１丁目１５−１」→「東京都杉並区阿佐谷南1丁目15-1」 */
function normalizeAddress_(s) {
  return String(s || '')
    .replace(/^日本[、,]\s*/, '')
    .replace(/〒?\d{3}-?\d{4}\s*/, '')
    .replace(/[０-９]/g, c => String.fromCharCode(c.charCodeAt(0) - 0xFEE0))
    .replace(/[−－‐ー―]/g, (c, i, str) => /\d/.test(str[i - 1] || '') ? '-' : c)
    .trim();
}

/** 権限の許可と動作確認用（エディタから1回実行してください） */
function testAddress() {
  const lat = 35.6995, lng = 139.6364;  // 杉並区役所付近
  console.log('Google: ' + googleAddress_(lat, lng));
  console.log('地理院: ' + gsiAddress_(lat, lng));
}
