/**
 * 教具進銷存報表：後端（Google Apps Script）
 *
 * 用法：在 Google 試算表中按「擴充功能 > Apps Script」，把這個檔案的內容全部貼上。
 * 詳細步驟請看 inventory/README.md。
 */

// ★ 請改成你自己的密碼（電腦、手機連線時要輸入同一組密碼）
const PIN = '1234';

const SH_ITEMS = '教具品項';
const SH_TXNS = '教具紀錄';
const SH_SET = '教具設定';

const ITEM_COLS = ['ID', '分類', '品名', '成本', '售價', '單位', '包裝名稱', '每包數量', '停用'];
const TXN_COLS = ['ID', '日期', '類型', '品項ID', '品名', '數量', '單價', '折扣', '金額', '備註', '排序', '修改時間'];
const SET_COLS = ['項目', '值'];

const TYPE_ZH = { sale: '銷售', in: '進貨', use: '贈送自用', open: '期初存貨' };
const SET_ZH = { title: '報表標題' };

/* ---------- 第一次使用：建立工作表 ---------- */

/** 在 Apps Script 編輯器選擇 setup 然後按「執行」，只需執行一次（同時完成授權）。 */
function setup() {
  ensureSheets_();
}

function ensureSheets_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  makeSheet_(ss, SH_ITEMS, ITEM_COLS, ['A:A']);
  makeSheet_(ss, SH_TXNS, TXN_COLS, ['A:A', 'B:B', 'D:D']);
  makeSheet_(ss, SH_SET, SET_COLS, ['A:B']);
}

function makeSheet_(ss, name, header, textCols) {
  if (ss.getSheetByName(name)) return;
  const sh = ss.insertSheet(name);
  sh.getRange(1, 1, 1, header.length).setValues([header]).setFontWeight('bold');
  sh.setFrozenRows(1);
  // ID、日期設成純文字，避免被試算表自動轉成數字或日期
  textCols.forEach(a1 => sh.getRange(a1).setNumberFormat('@'));
}

/* ---------- Web API ---------- */

function doGet(e) {
  return respond_((e && e.parameter) || {});
}

function doPost(e) {
  let p = {};
  try { p = JSON.parse(e.postData.contents); } catch (err) { /* 下面會回錯誤 */ }
  return respond_(p);
}

function respond_(p) {
  let out;
  try {
    if (String(p.pin || '') !== String(PIN)) throw new Error('密碼錯誤');
    ensureSheets_();
    switch (p.action) {
      case 'data': out = getData_(); break;
      case 'apply': out = apply_(p.ops); break;
      default: throw new Error('未知的動作');
    }
    out.ok = true;
  } catch (err) {
    out = { ok: false, error: err.message || String(err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out))
    .setMimeType(ContentService.MimeType.JSON);
}

/* ---------- 讀取 ---------- */

function sheet_(name) { return SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name); }

function rows_(sh) {
  const v = sh.getDataRange().getValues();
  v.shift();
  return v;
}

const num_ = v => { const n = Number(v); return isFinite(n) ? n : 0; };
const str_ = v => (v === null || v === undefined) ? '' : String(v).trim();
const yes_ = v => v === true || /^(是|y|yes|true|v|✓|停用)$/i.test(str_(v));

function dateStr_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone(), 'yyyy-MM-dd');
  const s = str_(v).replace(/\//g, '-');
  const m = s.match(/^(\d{2,4})-(\d{1,2})-(\d{1,2})/);
  if (!m) return s;
  let y = +m[1]; if (y < 1000) y += 1911;   // 也接受民國年，例如 115/12/1
  return y + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2);
}

function readItems_() {
  const sh = sheet_(SH_ITEMS);
  const rows = rows_(sh);
  const items = [];
  rows.forEach((r, i) => {
    let id = str_(r[0]);
    const name = str_(r[2]);
    if (!name) return;
    if (!id) {   // 直接在試算表新增的品項：自動補上 ID
      id = 'i' + Utilities.getUuid().slice(0, 8);
      sh.getRange(i + 2, 1).setValue(id);
    }
    items.push({ id: id, group: str_(r[1]), name: name, cost: num_(r[3]), price: num_(r[4]), unit: str_(r[5]),
      packName: str_(r[6]), packSize: Math.floor(num_(r[7])), hidden: yes_(r[8]) });
  });
  return items;
}

function readTxns_() {
  const zh2type = {};
  Object.keys(TYPE_ZH).forEach(k => { zh2type[TYPE_ZH[k]] = k; zh2type[k] = k; });
  zh2type['贈送／自用'] = 'use';
  return rows_(sheet_(SH_TXNS)).filter(r => str_(r[0])).map(r => ({
    id: str_(r[0]), date: dateStr_(r[1]), type: zh2type[str_(r[2])] || 'sale', itemId: str_(r[3]),
    qty: num_(r[5]), price: num_(r[6]), disc: num_(r[7]), note: str_(r[9]), n: num_(r[10]),
  }));
}

function readSettings_() {
  const zh2key = {};
  Object.keys(SET_ZH).forEach(k => { zh2key[SET_ZH[k]] = k; });
  const s = {};
  rows_(sheet_(SH_SET)).forEach(r => { const k = zh2key[str_(r[0])] || str_(r[0]); if (k) s[k] = str_(r[1]); });
  return s;
}

function getData_() {
  return { items: readItems_(), txns: readTxns_(), settings: readSettings_() };
}

/* ---------- 寫入 ---------- */

/**
 * ops 是一串動作，依序執行：
 *   { op:'upsertItems', items:[...] }   新增或修改品項
 *   { op:'deleteItem', id }             刪除品項（連同它的紀錄）
 *   { op:'upsertTxns', txns:[...] }     新增或修改紀錄
 *   { op:'deleteTxn', id }              刪除紀錄
 *   { op:'setSettings', values:{...} }  修改設定
 *   { op:'replaceAll', data:{items, txns, settings} }  用備份取代全部資料
 * 每筆都有網頁產生的 ID，所以網路不穩重送也不會重複新增。
 */
function apply_(ops) {
  if (!Array.isArray(ops)) throw new Error('資料格式不對');
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    ops.forEach(o => {
      switch (o.op) {
        case 'upsertItems': upsert_(SH_ITEMS, (o.items || []).map(itemRow_)); break;
        case 'upsertTxns': upsertTxns_(o.txns || []); break;
        case 'deleteItem':
          deleteWhere_(SH_TXNS, r => str_(r[3]) === str_(o.id));
          deleteWhere_(SH_ITEMS, r => str_(r[0]) === str_(o.id));
          break;
        case 'deleteTxn': deleteWhere_(SH_TXNS, r => str_(r[0]) === str_(o.id)); break;
        case 'setSettings': setSettings_(o.values || {}); break;
        case 'replaceAll': replaceAll_(o.data || {}); break;
        default: throw new Error('未知的動作：' + o.op);
      }
    });
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  return getData_();
}

function itemRow_(it) {
  if (!str_(it.id) || !str_(it.name)) throw new Error('品項缺少 ID 或品名');
  return [str_(it.id), str_(it.group), str_(it.name), num_(it.cost), num_(it.price), str_(it.unit),
    str_(it.packName), num_(it.packSize) || '', it.hidden ? '是' : ''];
}

function txnRows_(txns) {
  const items = {};
  readItems_().forEach(it => { items[it.id] = it; });
  return txns.map(t => {
    if (!str_(t.id) || !TYPE_ZH[t.type]) throw new Error('紀錄格式不對');
    const it = items[str_(t.itemId)];
    const qty = num_(t.qty), price = num_(t.price), disc = num_(t.disc);
    const amount = t.type === 'use' ? 0 : Math.max(0, qty * price - disc);
    return [str_(t.id), dateStr_(t.date), TYPE_ZH[t.type], str_(t.itemId), it ? (it.group ? it.group + ' ' : '') + it.name : '',
      qty, price, disc || '', Math.round(amount * 100) / 100, str_(t.note), num_(t.n), new Date()];
  });
}

function upsertTxns_(txns) { upsert_(SH_TXNS, txnRows_(txns)); }

/** 依 ID（第一欄）更新已有的列，沒有的加在最後 */
function upsert_(name, rows) {
  if (!rows.length) return;
  const sh = sheet_(name);
  const width = rows[0].length;
  const last = sh.getLastRow();
  const ids = last > 1 ? sh.getRange(2, 1, last - 1, 1).getValues().map(r => str_(r[0])) : [];
  const where = {};
  ids.forEach((id, i) => { if (id) where[id] = i + 2; });
  const append = [];
  rows.forEach(r => {
    if (where[r[0]]) sh.getRange(where[r[0]], 1, 1, width).setValues([r]);
    else append.push(r);
  });
  if (append.length) sh.getRange(Math.max(last, 1) + 1, 1, append.length, width).setValues(append);
}

function deleteWhere_(name, pred) {
  const sh = sheet_(name);
  const rows = rows_(sh);
  for (let i = rows.length - 1; i >= 0; i--) if (pred(rows[i])) sh.deleteRow(i + 2);
}

function setSettings_(values) {
  const sh = sheet_(SH_SET);
  const rows = rows_(sh);
  Object.keys(values).forEach(k => {
    const label = SET_ZH[k] || k;
    const i = rows.findIndex(r => str_(r[0]) === label || str_(r[0]) === k);
    if (i >= 0) sh.getRange(i + 2, 2).setValue(str_(values[k]));
    else { sh.appendRow([label, str_(values[k])]); rows.push([label, values[k]]); }
  });
}

function clearBody_(name) {
  const sh = sheet_(name);
  const last = sh.getLastRow();
  if (last > 1) sh.getRange(2, 1, last - 1, sh.getLastColumn()).clearContent();
}

function replaceAll_(d) {
  clearBody_(SH_TXNS);
  clearBody_(SH_ITEMS);
  clearBody_(SH_SET);
  const items = (d.items || []).map(itemRow_);
  if (items.length) sheet_(SH_ITEMS).getRange(2, 1, items.length, ITEM_COLS.length).setValues(items);
  const txns = txnRows_(d.txns || []);
  if (txns.length) sheet_(SH_TXNS).getRange(2, 1, txns.length, TXN_COLS.length).setValues(txns);
  const s = d.settings || {};
  const keep = {};
  Object.keys(SET_ZH).forEach(k => { if (s[k] !== undefined) keep[k] = s[k]; });
  setSettings_(keep);
}
