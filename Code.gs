/**
 * 小孩點數換獎系統：後端（Google Apps Script）
 *
 * 用法：在 Google 試算表中按「擴充功能 > Apps Script」，把這個檔案的內容全部貼上。
 * 詳細步驟請看 README.md。
 */

// ★ 請改成你自己的密碼（掃描手機要輸入同一組密碼才能讀取或扣點）
const PIN = '1234';

const SHEET_KIDS = '小孩';
const SHEET_PRIZES = '獎品';
const SHEET_LOG = '紀錄';

// 欄位位置（第幾欄，從 1 開始）
const COL_ID = 1;      // 編號
const COL_NAME = 2;    // 姓名 / 品名
const COL_POINTS = 3;  // 點數
const COL_STOCK = 4;   // 庫存（僅獎品；空白代表不限）

/* ---------- 第一次使用：建立工作表與範例資料 ---------- */

/** 在 Apps Script 編輯器選擇 setup 然後按「執行」，只需執行一次。 */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  makeSheet_(ss, SHEET_KIDS, ['編號', '姓名', '點數', '備註'], [
    ['K001', '王小明', 120, ''],
    ['K002', '陳小美', 80, ''],
    ['K003', '林大寶', 200, ''],
  ]);
  makeSheet_(ss, SHEET_PRIZES, ['編號', '品名', '點數', '庫存(空白=不限)'], [
    ['P001', '貼紙', 10, ''],
    ['P002', '鉛筆', 20, 50],
    ['P003', '玩具車', 60, 10],
    ['P004', '布偶', 100, 5],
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
    const stockRaw = r[COL_STOCK - 1];
    rows.push({
      row: i + 1,
      id: id,
      name: String(r[COL_NAME - 1] || ''),
      points: Number(r[COL_POINTS - 1]) || 0,
      stock: (stockRaw === '' || stockRaw == null) ? null : (Number(stockRaw) || 0),
    });
  }
  return { sheet: sh, rows: rows };
}

function getData_() {
  const kids = readTable_(SHEET_KIDS).rows.map(k => ({ id: k.id, name: k.name, points: k.points }));
  const prizes = readTable_(SHEET_PRIZES).rows.map(p => ({ id: p.id, name: p.name, points: p.points, stock: p.stock }));
  return { kids: kids, prizes: prizes };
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
  if (!items.length) throw new Error('沒有任何獎品');
  if (items.length > 200) throw new Error('獎品數量過多');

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

    const prizesT = readTable_(SHEET_PRIZES);
    const count = {};
    items.forEach(id => { count[id] = (count[id] || 0) + 1; });

    let total = 0;
    const lines = [];
    Object.keys(count).forEach(id => {
      const prize = prizesT.rows.find(x => x.id === id);
      if (!prize) throw new Error('找不到獎品編號 ' + id);
      if (prize.stock !== null && prize.stock < count[id]) {
        throw new Error('「' + prize.name + '」庫存不足（剩 ' + prize.stock + '）');
      }
      total += prize.points * count[id];
      lines.push({ prize: prize, qty: count[id] });
    });

    if (total > kid.points) {
      throw new Error(kid.name + ' 點數不足：需要 ' + total + ' 點，目前只有 ' + kid.points + ' 點');
    }

    const after = kid.points - total;
    kidsT.sheet.getRange(kid.row, COL_POINTS).setValue(after);
    lines.forEach(l => {
      if (l.prize.stock !== null) {
        prizesT.sheet.getRange(l.prize.row, COL_STOCK).setValue(l.prize.stock - l.qty);
      }
    });

    const detail = lines.map(l => l.prize.name + '×' + l.qty).join('、');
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
