/**
 * 小孩點數換獎系統：後端（Google Apps Script）
 *
 * 用法：在 Google 試算表中按「擴充功能 > Apps Script」，把這個檔案的內容全部貼上。
 * 詳細步驟請看 README.md。
 */

// ★ 請改成你自己的密碼（掃描手機要輸入同一組密碼才能讀取或扣點）
const PIN = '1234';

// （選填）管理名單用的密碼：新增、修改、刪除小孩時需要。留空 '' 表示跟上面的 PIN 一樣。
const ADMIN_PIN = '';

const SHEET_KIDS = '小孩';
const SHEET_LOG = '紀錄';

// 「小孩」工作表的欄位位置（第幾欄，從 1 開始）
const COL_ID = 1;      // 編號
const COL_NAME = 2;    // 姓名
const COL_POINTS = 3;  // 點數

// 點數 QR Code 的內容是 PT 加上點數，例如 PT50 代表扣 50 點
const MAX_ITEM_POINTS = 100000;

/* ---------- 第一次使用：建立工作表與範例資料 ---------- */

/** 在 Apps Script 編輯器選擇 setup 然後按「執行」，只需執行一次。 */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  makeSheet_(ss, SHEET_KIDS, ['編號', '姓名', '點數', '備註'], [
    ['K001', '王小明', 120, ''],
    ['K002', '陳小美', 80, ''],
    ['K003', '林大寶', 200, ''],
  ]);
  makeSheet_(ss, SHEET_LOG, ['時間', '交易編號', '裝置', '小孩編號', '姓名', '明細', '扣點', '扣點前', '扣點後'], []);
}

function makeSheet_(ss, name, header, rows) {
  if (ss.getSheetByName(name)) return;
  const sh = ss.insertSheet(name);
  sh.getRange(1, 1, 1, header.length).setValues([header]).setFontWeight('bold');
  sh.setFrozenRows(1);
  // 編號欄設成純文字，避免 001 之類的編號被轉成數字
  sh.getRange('A:A').setNumberFormat('@');
  if (rows.length) sh.getRange(2, 1, rows.length, header.length).setValues(rows);
}

/* ---------- Web API ---------- */

function doGet(e) {
  return respond_((e && e.parameter) || {});
}

function doPost(e) {
  let p = {};
  try { p = JSON.parse(e.postData.contents); } catch (err) { /* 留空，下面會回錯誤 */ }
  return respond_(p);
}

function respond_(p) {
  let out;
  try {
    if (String(p.pin || '') !== String(PIN)) throw new Error('密碼錯誤');
    switch (p.action) {
      case 'data': out = getData_(); break;
      case 'kid': out = getKid_(p.id); break;
      case 'checkout': out = checkout_(p); break;
      case 'saveKid': checkAdmin_(p); out = saveKid_(p); break;
      case 'deleteKid': checkAdmin_(p); out = deleteKid_(p); break;
      default: throw new Error('未知的動作');
    }
    out.ok = true;
  } catch (err) {
    out = { ok: false, error: err.message || String(err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out))
    .setMimeType(ContentService.MimeType.JSON);
}

/* ---------- 資料讀取 ---------- */

function normId_(v) {
  return String(v == null ? '' : v).trim().toUpperCase();
}

function readTable_(name) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (!sh) throw new Error('找不到工作表「' + name + '」，請先執行 setup');
  const values = sh.getDataRange().getValues();
  const rows = [];
  for (let i = 1; i < values.length; i++) {
    const r = values[i];
    const id = normId_(r[COL_ID - 1]);
    if (!id) continue;
    rows.push({
      row: i + 1,
      id: id,
      name: String(r[COL_NAME - 1] || ''),
      points: Number(r[COL_POINTS - 1]) || 0,
    });
  }
  return { sheet: sh, rows: rows };
}

function getData_() {
  const kids = readTable_(SHEET_KIDS).rows.map(k => ({ id: k.id, name: k.name, points: k.points }));
  return { kids: kids };
}

function getKid_(id) {
  const key = normId_(id);
  const kid = readTable_(SHEET_KIDS).rows.find(k => k.id === key);
  if (!kid) throw new Error('找不到小孩編號 ' + key);
  return { kid: { id: kid.id, name: kid.name, points: kid.points } };
}

/* ---------- 結帳（扣點） ---------- */

function checkout_(p) {
  const kidId = normId_(p.kidId);
  const items = Array.isArray(p.items) ? p.items.map(normId_).filter(Boolean) : [];
  const txId = String(p.txId || '').slice(0, 60);
  if (!kidId) throw new Error('缺少小孩編號');
  if (!items.length) throw new Error('沒有要扣的點數');
  if (items.length > 200) throw new Error('項目數量過多');

  // 同一筆交易重送時（例如網路不穩按了重試），直接回傳上次結果，不會重複扣點
  const cache = CacheService.getScriptCache();
  if (txId) {
    const done = cache.get('tx_' + txId);
    if (done) return JSON.parse(done);
  }

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) throw new Error('系統忙碌中，請再試一次');
  try {
    if (txId) {
      const done = cache.get('tx_' + txId);
      if (done) return JSON.parse(done);
    }

    const kidsT = readTable_(SHEET_KIDS);
    const kid = kidsT.rows.find(k => k.id === kidId);
    if (!kid) throw new Error('找不到小孩編號 ' + kidId);

    // 統計每種點數掃了幾次
    const count = {};
    items.forEach(code => {
      const m = /^PT(\d{1,6})$/.exec(code);
      const pts = m ? Number(m[1]) : 0;
      if (!(pts >= 1 && pts <= MAX_ITEM_POINTS)) throw new Error('無法辨識的 QR Code：' + code);
      count[pts] = (count[pts] || 0) + 1;
    });
    let total = 0;
    const values = Object.keys(count).map(Number).sort((x, y) => y - x);
    values.forEach(v => { total += v * count[v]; });

    if (total > kid.points) {
      throw new Error(kid.name + ' 點數不足：需要 ' + total + ' 點，目前只有 ' + kid.points + ' 點');
    }

    const after = kid.points - total;
    kidsT.sheet.getRange(kid.row, COL_POINTS).setValue(after);

    const detail = values.map(v => v + '點×' + count[v]).join('、');
    const log = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_LOG);
    if (log) {
      log.appendRow([new Date(), txId, String(p.device || '').slice(0, 30), kid.id, kid.name, detail, total, kid.points, after]);
    }
    SpreadsheetApp.flush();

    const result = {
      kid: { id: kid.id, name: kid.name, points: after },
      before: kid.points,
      total: total,
      detail: detail,
      ok: true,
    };
    if (txId) cache.put('tx_' + txId, JSON.stringify(result), 21600);
    return result;
  } finally {
    lock.releaseLock();
  }
}

/* ---------- 名單管理（新增 / 修改 / 刪除） ---------- */

function checkAdmin_(p) {
  const need = String(ADMIN_PIN || PIN);
  if (String(p.adminPin || p.pin || '') !== need) throw new Error('需要管理密碼');
}

function cleanName_(v) {
  const name = String(v == null ? '' : v).replace(/\s+/g, ' ').trim();
  if (!name) throw new Error('請輸入姓名');
  if (name.length > 30) throw new Error('姓名太長');
  return name;
}

function cleanPoints_(v) {
  const n = Number(v);
  if (!(Number.isInteger(n) && n >= 0 && n <= 1000000)) throw new Error('點數必須是 0 以上的整數');
  return n;
}

function writeLog_(p, kid, detail, before, after) {
  const log = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_LOG);
  if (log) log.appendRow([new Date(), '', String(p.device || '').slice(0, 30), kid.id, kid.name, detail, before - after, before, after]);
}

/**
 * 新增（沒有 id）或修改（有 id）小孩。
 * 修改時要帶 oldPoints：如果這段時間別台手機已經扣過點，會拒絕並請使用者重新整理，避免蓋掉扣點。
 */
function saveKid_(p) {
  const name = cleanName_(p.name);
  const points = cleanPoints_(p.points);
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) throw new Error('系統忙碌中，請再試一次');
  try {
    const t = readTable_(SHEET_KIDS);
    const id = normId_(p.id);
    let kid;
    if (!id) {
      // 新增：編號自動取 K + 最大號碼 + 1。
      // 也記住曾經發過的最大號碼，刪掉的小孩編號不會再被別人用到（舊 QR Code 不會叫出別人）。
      const props = PropertiesService.getScriptProperties();
      let max = Number(props.getProperty('lastKidNo')) || 0;
      t.rows.forEach(r => { const m = /^K(\d+)$/.exec(r.id); if (m) max = Math.max(max, Number(m[1])); });
      props.setProperty('lastKidNo', String(max + 1));
      kid = { id: 'K' + String(max + 1).padStart(3, '0'), name: name, points: points };
      t.sheet.appendRow([kid.id, name, points, '']);
      writeLog_(p, kid, '管理：新增', 0, points);
    } else {
      const row = t.rows.find(r => r.id === id);
      if (!row) throw new Error('找不到這位小孩，可能已被刪除，請重新整理');
      if (p.oldPoints !== undefined && p.oldPoints !== null && Number(p.oldPoints) !== row.points) {
        throw new Error(row.name + ' 的點數剛剛被其他手機改成 ' + row.points + ' 點，請重新整理後再改');
      }
      const changes = [];
      if (row.name !== name) { t.sheet.getRange(row.row, COL_NAME).setValue(name); changes.push('姓名 ' + row.name + '→' + name); }
      if (row.points !== points) { t.sheet.getRange(row.row, COL_POINTS).setValue(points); changes.push('點數 ' + row.points + '→' + points); }
      kid = { id: id, name: name, points: points };
      if (changes.length) writeLog_(p, kid, '管理：修改 ' + changes.join('；'), row.points, points);
    }
    SpreadsheetApp.flush();
    return { kid: kid };
  } finally {
    lock.releaseLock();
  }
}

function deleteKid_(p) {
  const id = normId_(p.id);
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) throw new Error('系統忙碌中，請再試一次');
  try {
    const t = readTable_(SHEET_KIDS);
    const row = t.rows.find(r => r.id === id);
    if (!row) throw new Error('找不到這位小孩，可能已被刪除');
    t.sheet.deleteRow(row.row);
    writeLog_(p, row, '管理：刪除', row.points, 0);
    SpreadsheetApp.flush();
    return { deleted: id };
  } finally {
    lock.releaseLock();
  }
}
