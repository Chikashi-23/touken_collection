/**
 * とうけん — API（Google Apps Script）
 * 画面（index.html）は GitHub Pages に置き、このスクリプトはデータの読み書きだけを担当します。
 *
 * 前提：「とうけん」スプレッドシートの［拡張機能］→［Apps Script］から作成した
 *       （スプレッドシートに紐づいた）スクリプトとして使います。
 *       別のスクリプトから使う場合は SPREADSHEET_ID にIDを入れてください。
 *
 * スクリプトプロパティ：
 *   API_TOKEN … 画面から送られる合言葉（createToken() を一度実行すると作成されます）
 */
const CONFIG = {
  SPREADSHEET_ID: '', // 空 = 紐づいているスプレッドシートを使う
  MEI_SHEET: '銘',
  // 画面に並べる収集項目（列見出しと同じ名前のシートを選択肢マスタとして読みます）
  STATUS_COLUMNS: [
    { key: '所持flg',     short: '持', label: '所持' },
    { key: '中傷flg',     short: '傷', label: '中傷' },
    { key: '真剣必殺flg', short: '必', label: '真剣必殺' },
    { key: '内番flg',     short: '内', label: '内番' },
    { key: '軽装',        short: '軽', label: '軽装' },
    { key: '祝装',        short: '祝', label: '祝装' },
    { key: '楽曲',        short: '曲', label: '楽曲' },
  ],
  SOGEN_MASTER: '蘇言機',     // No. / ソート順 / 記念
  SOGEN_LOG: '蘇言機実績',    // No. / 銘(=銘シートのNo.) / 蘇言機(=蘇言機のNo.)
};

const OWN_KEY = '所持flg';

/* ---------- API入口 ---------- */

/** 動作確認用：ブラウザでURLを開くと {"ok":true,...} が表示されます */
function doGet() {
  return json_({ ok: true, service: 'touken-api' });
}

/**
 * 画面からの呼び出しを受け付けます。
 * 送信形式：{ token, fn, args }（Content-Type: text/plain）
 * 画面側の call('関数名', 引数...) が、そのままここに届きます。
 */
const API_FUNCTIONS = {
  getData: () => getData(),
  updateStatus: (row, name, key, value) => updateStatus(row, name, key, value),
  setOwned: (row, name, value) => setOwned(row, name, value),
  setSogen: (meiNo, name, sogenCode, on) => setSogen(meiNo, name, sogenCode, on),
};

function doPost(e) {
  let req;
  try { req = JSON.parse(e.postData.contents); }
  catch (err) { return json_({ ok: false, error: 'bad_request' }); }

  const token = PropertiesService.getScriptProperties().getProperty('API_TOKEN');
  if (!token || req.token !== token) return json_({ ok: false, error: 'unauthorized' });

  const fn = API_FUNCTIONS[req.fn];
  if (!fn) return json_({ ok: false, error: 'unknown_function' });

  try {
    return json_({ ok: true, data: fn.apply(null, Array.isArray(req.args) ? req.args : []) });
  } catch (err) {
    // 「所持していない刀剣は…」などのメッセージは、そのまま画面のトーストに表示される
    return json_({ ok: false, error: 'server_error', message: String(err.message || err) });
  }
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/** 合言葉を作成してスクリプトプロパティに保存します（初回に一度だけ実行） */
function createToken() {
  const token = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '').slice(0, 8);
  PropertiesService.getScriptProperties().setProperty('API_TOKEN', token);
  Logger.log('合言葉：' + token);
}

/* ---------- 読み込み ---------- */

function getData() {
  const ss = ss_();
  const sh = sheet_(ss, CONFIG.MEI_SHEET);
  const col = meiColumns_(sh);
  const lastRow = sh.getLastRow();
  const values = lastRow > 1 ? sh.getRange(2, 1, lastRow - 1, sh.getLastColumn()).getValues() : [];

  const items = [];
  values.forEach((r, i) => {
    const name = String(r[col['銘'] - 1]).trim();
    if (!name) return;
    const status = {};
    CONFIG.STATUS_COLUMNS.forEach(c => {
      const v = r[col[c.key] - 1];
      status[c.key] = v === '' ? null : Number(v);
    });
    const row = i + 2;
    items.push({
      row: row,
      no: row - 1, // 銘シートの No.（=ROW()-1）。蘇言機実績の「銘」列はこの番号
      touken: r[col['刀帳番号'] - 1],
      name: name,
      type: Number(r[col['刀種'] - 1]),
      kiwame: Number(r[col['修行flg'] - 1]),
      status: status,
    });
  });

  const masters = {};
  ['刀種', '修行flg'].concat(CONFIG.STATUS_COLUMNS.map(c => c.key)).forEach(k => {
    masters[k] = readMaster_(ss, k);
  });

  return { items: items, masters: masters, columns: CONFIG.STATUS_COLUMNS, sogen: readSogen_(ss) };
}

function readMaster_(ss, name) {
  const sh = ss.getSheetByName(name);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues()
    .filter(r => r[0] !== '' && r[1] !== '')
    .map(r => ({ code: Number(r[0]), label: String(r[1]) }));
}

function readSogen_(ss) {
  const m = ss.getSheetByName(CONFIG.SOGEN_MASTER);
  const l = ss.getSheetByName(CONFIG.SOGEN_LOG);
  if (!m || !l) return null;
  const list = m.getLastRow() < 2 ? [] : m.getRange(2, 1, m.getLastRow() - 1, 3).getValues()
    .filter(r => r[0] !== '' && r[2] !== '')
    .map(r => ({ code: Number(r[0]), sort: Number(r[1]) || Number(r[0]), label: String(r[2]) }))
    .sort((a, b) => a.sort - b.sort);
  const done = {};
  if (l.getLastRow() >= 2) {
    l.getRange(2, 2, l.getLastRow() - 1, 2).getValues().forEach(r => {
      if (r[0] === '' || r[1] === '') return;
      const key = Number(r[0]);
      if (!done[key]) done[key] = [];
      done[key].push(Number(r[1]));
    });
  }
  return { list: list, done: done };
}

/* ---------- 更新 ---------- */

function updateStatus(row, name, key, value) {
  if (!CONFIG.STATUS_COLUMNS.some(c => c.key === key)) throw new Error('不明な項目です：' + key);
  const ss = ss_();
  const codes = readMaster_(ss, key).map(m => m.code);
  if (codes.length && codes.indexOf(Number(value)) < 0) throw new Error('選択肢にない値です');

  const sh = sheet_(ss, CONFIG.MEI_SHEET);
  const col = meiColumns_(sh);
  withLock_(() => {
    assertName_(sh, col, row, name);
    // 所持していない刀剣は、所持以外の項目を変更できない
    if (key !== OWN_KEY) {
      const own = Number(sh.getRange(row, col[OWN_KEY]).getValue());
      const ownLabel = (readMaster_(ss, OWN_KEY).find(m => m.code === own) || {}).label;
      if (ownLabel !== '所持') throw new Error('所持していない刀剣は「所持」以外を変更できません');
    }
    sh.getRange(row, col[key]).setValue(Number(value));
  });
  return true;
}

// 所持の切り替え。未所持→所持のときは、他の項目（未実装は除く）を未所持に、蘇言機を空にする
function setOwned(row, name, value) {
  const ss = ss_();
  const ownMaster = readMaster_(ss, OWN_KEY);
  const labelOf = (master, code) => (master.find(m => m.code === Number(code)) || {}).label;
  if (ownMaster.length && !labelOf(ownMaster, value)) throw new Error('選択肢にない値です');

  const sh = sheet_(ss, CONFIG.MEI_SHEET);
  const col = meiColumns_(sh);
  withLock_(() => {
    assertName_(sh, col, row, name);
    const was = labelOf(ownMaster, sh.getRange(row, col[OWN_KEY]).getValue()) === '所持';
    const will = labelOf(ownMaster, value) === '所持';
    sh.getRange(row, col[OWN_KEY]).setValue(Number(value));
    if (was || !will) return;

    CONFIG.STATUS_COLUMNS.forEach(c => {
      if (c.key === OWN_KEY) return;
      const master = readMaster_(ss, c.key);
      const cell = sh.getRange(row, col[c.key]);
      if (labelOf(master, cell.getValue()) === '未実装') return;
      const none = master.find(m => m.label === '未所持');
      cell.setValue(none ? none.code : 1);
    });

    const log = ss.getSheetByName(CONFIG.SOGEN_LOG);
    if (log && log.getLastRow() >= 2) {
      const meiNo = row - 1;
      log.getRange(2, 2, log.getLastRow() - 1, 1).getValues()
        .map((r, i) => (r[0] !== '' && Number(r[0]) === meiNo) ? i + 2 : 0)
        .filter(Boolean).reverse()
        .forEach(r => log.deleteRow(r));
    }
  });
  return true;
}

function setSogen(meiNo, name, sogenCode, on) {
  const ss = ss_();
  const sh = sheet_(ss, CONFIG.MEI_SHEET);
  const log = sheet_(ss, CONFIG.SOGEN_LOG);
  const col = meiColumns_(sh);
  meiNo = Number(meiNo);
  sogenCode = Number(sogenCode);

  withLock_(() => {
    assertName_(sh, col, meiNo + 1, name);
    const own = Number(sh.getRange(meiNo + 1, col[OWN_KEY]).getValue());
    const ownLabel = (readMaster_(ss, OWN_KEY).find(m => m.code === own) || {}).label;
    if (ownLabel !== '所持') throw new Error('所持していない刀剣は蘇言機を変更できません');
    const last = log.getLastRow();
    const pairs = last >= 2 ? log.getRange(2, 2, last - 1, 2).getValues() : [];
    const hits = [];
    pairs.forEach((p, i) => {
      if (Number(p[0]) === meiNo && Number(p[1]) === sogenCode && p[0] !== '') hits.push(i + 2);
    });
    if (on && hits.length === 0) {
      log.getRange(last + 1, 2, 1, 2).setValues([[meiNo, sogenCode]]);
    } else if (!on) {
      hits.reverse().forEach(r => log.deleteRow(r));
    }
  });
  return true;
}

/* ---------- 共通 ---------- */

function ss_() {
  const ss = CONFIG.SPREADSHEET_ID
    ? SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID)
    : SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('スプレッドシートが見つかりません。CONFIG.SPREADSHEET_ID を設定してください');
  return ss;
}

function sheet_(ss, name) {
  const sh = ss.getSheetByName(name);
  if (!sh) throw new Error('「' + name + '」シートがありません');
  return sh;
}

function meiColumns_(sh) {
  const header = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  const col = {};
  header.forEach((h, i) => { h = String(h).trim(); if (h) col[h] = i + 1; });
  ['銘', '刀帳番号', '刀種', '修行flg'].concat(CONFIG.STATUS_COLUMNS.map(c => c.key)).forEach(k => {
    if (!col[k]) throw new Error('「' + CONFIG.MEI_SHEET + '」シートに「' + k + '」列がありません');
  });
  return col;
}

// 画面を開いた後にシートの行が並べ替えられていたら、誤った行を書き換えないよう止める
function assertName_(sh, col, row, name) {
  const cur = String(sh.getRange(row, col['銘']).getValue()).trim();
  if (cur !== name) throw new Error('シートの行が変わっています。再読み込みしてください');
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try { fn(); } finally { lock.releaseLock(); }
}