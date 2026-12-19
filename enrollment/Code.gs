/**
 * 書包及讀本管理系統：後端（Google Apps Script）
 *
 * 管理：學生名單、品項（書包、英文讀本…）、入庫數量、發放／領用紀錄。
 * 用法：在 Google 試算表中按「擴充功能 > Apps Script」，把這個檔案的內容全部貼上。
 * 詳細步驟請看 enrollment/README.md。
 */

// ★ 請改成你自己的密碼（網頁要輸入同一組密碼才能讀取或修改資料）
const PIN = '1234';

// 工作表名稱與欄位（欄位順序請不要改；可以在最右邊自行加欄位）
const SHEETS = {
  stu:  { name: '學生',     head: ['學號', '姓名', '入學學年', '備註', '名單'],
          keys: ['id', 'name', 'year', 'note', 'list'] },
  item: { name: '品項',     head: ['品項編號', '名稱', '類別', '每人限領一次', '備註'],
          keys: ['id', 'name', 'type', 'once', 'note'] },
  inn:  { name: '入庫紀錄', head: ['紀錄編號', '日期', '品項編號', '品項名稱', '數量', '經手人', '備註', '登記時間'],
          keys: ['id', 'date', 'itemId', 'itemName', 'qty', 'by', 'note', 'ts'] },
  out:  { name: '領用紀錄', head: ['紀錄編號', '發放日期', '學號', '姓名', '品項編號', '品項名稱', '數量', '經手人', '備註', '登記時間'],
          keys: ['id', 'date', 'stuId', 'stuName', 'itemId', 'itemName', 'qty', 'by', 'note', 'ts'] },
};

// 英文讀本的等級（依照紙本領用表的欄位順序）。setup 會自動建立成品項。
const READER_LEVELS = ['7A', '6A', '5A', '4A', '3A', '2A', 'J', 'K', 'L', 'M', 'N', 'O'];

/* ---------- 第一次使用：建立工作表與範例資料 ---------- */

/** 在 Apps Script 編輯器選擇 setup 然後按「執行」，只需執行一次。 */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  makeSheet_(ss, SHEETS.stu, [
    ['S0001', '王小明', '115', '', '書包'],
    ['S0002', '陳小美', '115', '', '書包'],
    ['S0003', '林大寶', '115', '', '讀本'],
  ]);
  makeSheet_(ss, SHEETS.item, [['I001', '新生書包', '書包', '是', '']].concat(
    READER_LEVELS.map((lv, i) => ['I' + String(i + 2).padStart(3, '0'), lv, '英文讀本', '是', ''])));
  makeSheet_(ss, SHEETS.inn, []);
  makeSheet_(ss, SHEETS.out, []);
}

function makeSheet_(ss, def, rows) {
  if (ss.getSheetByName(def.name)) return;
  const sh = ss.insertSheet(def.name);
  sh.getRange(1, 1, 1, def.head.length).setValues([def.head]).setFontWeight('bold');
  sh.setFrozenRows(1);
  // 除了「數量」以外都設成純文字，避免學號 0012 變成 12、日期被轉換格式
  def.head.forEach((h, i) => {
    if (h !== '數量') sh.getRange(1, i + 1, sh.getMaxRows(), 1).setNumberFormat('@');
  });
  if (rows.length) sh.getRange(2, 1, rows.length, def.head.length).setValues(rows);
}

/* ---------- Web API ---------- */

function doGet(e) { return respond_((e && e.parameter) || {}); }

function doPost(e) {
  let p = {};
  try { p = JSON.parse(e.postData.contents); } catch (err) { /* 下面會回錯誤 */ }
  return respond_(p);
}

function respond_(p) {
  let out;
  try {
    if (String(p.pin || '') !== String(PIN)) throw new Error('密碼錯誤');
    if (p.action === 'data') {
      out = { data: data_() };
    } else {
      out = mutate_(p);
    }
    out.ok = true;
  } catch (err) {
    out = { ok: false, error: err.message || String(err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out))
    .setMimeType(ContentService.MimeType.JSON);
}

/** 所有會修改資料的動作：排隊處理，並支援重送不重複（txId）。完成後回傳最新的全部資料。 */
function mutate_(p) {
  const handlers = {
    saveStudent: saveStudent_, deleteStudent: deleteStudent_, importStudents: importStudents_,
    saveItem: saveItem_, deleteItem: deleteItem_,
    stockIn: stockIn_, issue: issue_, deleteRecord: deleteRecord_, importRecords: importRecords_,
  };
  const fn = handlers[p.action];
  if (!fn) throw new Error('未知的動作');

  const txId = String(p.txId || '').slice(0, 80);
  const cache = CacheService.getScriptCache();
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) throw new Error('系統忙碌中，請再試一次');
  try {
    if (txId && cache.get('tx_' + txId)) {
      return { result: JSON.parse(cache.get('tx_' + txId)), data: data_(), repeated: true };
    }
    const result = fn(p) || {};
    SpreadsheetApp.flush();
    if (txId) cache.put('tx_' + txId, JSON.stringify(result), 21600);
    return { result: result, data: data_() };
  } finally {
    lock.releaseLock();
  }
}

/* ---------- 讀寫工具 ---------- */

function tz_() { return SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone(); }

function cell_(v, key) {
  if (v instanceof Date) {
    return Utilities.formatDate(v, tz_(), key === 'ts' ? 'yyyy-MM-dd HH:mm:ss' : 'yyyy-MM-dd');
  }
  if (key === 'qty') return Number(v) || 0;
  if (key === 'once') return v === true || /^(是|y|yes|true|1|v|✓)$/i.test(String(v).trim());
  return String(v == null ? '' : v).trim();
}

function table_(k) {
  const def = SHEETS[k];
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(def.name);
  if (!sh) throw new Error('找不到工作表「' + def.name + '」，請先執行 setup');
  // 舊版的工作表少了後來新增的欄位（例如「名單」）時，自動補上標題
  const lastCol = sh.getLastColumn();
  if (lastCol < def.head.length) {
    sh.getRange(1, lastCol + 1, 1, def.head.length - lastCol).setValues([def.head.slice(lastCol)]).setFontWeight('bold');
  }
  const values = sh.getRange(1, 1, Math.max(sh.getLastRow(), 1), def.head.length).getValues();
  const rows = [];
  for (let i = 1; i < values.length; i++) {
    const o = { _row: i + 1 };
    def.keys.forEach((key, c) => { o[key] = cell_(values[i][c], key); });
    if (!o.id) continue;
    rows.push(o);
  }
  return { sheet: sh, def: def, rows: rows };
}

function toRow_(t, o) {
  return t.def.keys.map(k => {
    if (k === 'once') return o.once ? '是' : '';
    if (k === 'qty') return Number(o.qty) || 0;
    return o[k] == null ? '' : String(o[k]);
  });
}

function append_(t, objs) {
  if (!objs.length) return;
  const start = t.sheet.getLastRow() + 1;
  t.sheet.getRange(start, 1, objs.length, t.def.keys.length).setValues(objs.map(o => toRow_(t, o)));
}

function strip_(rows) {
  return rows.map(r => { const o = Object.assign({}, r); delete o._row; return o; });
}

function data_() {
  const items = table_('item').rows;
  const outs = table_('out').rows;
  const students = table_('stu').rows;
  students.forEach(s => { s.list = listOf_(s, outs, items); });
  return {
    students: strip_(students),
    items: strip_(items),
    ins: strip_(table_('inn').rows),
    outs: strip_(outs),
  };
}

/** 品項屬於哪一頁：類別是「書包」的在書包頁，其他都在讀本頁 */
function pageOf_(item) { return item && item.type === '書包' ? '書包' : '讀本'; }

/** 學生在哪一份名單。舊資料沒有填「名單」時，只領過書包的算書包名單，其他算讀本名單。 */
function listOf_(s, outs, items) {
  if (s.list === '書包' || s.list === '讀本') return s.list;
  const byId = new Map(items.map(i => [i.id, i]));
  const pages = new Set(outs.filter(r => r.stuId === s.id).map(r => pageOf_(byId.get(r.itemId))));
  return pages.has('書包') && !pages.has('讀本') ? '書包' : '讀本';
}

function now_() { return Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd HH:mm:ss'); }
function newId_(prefix) { return prefix + Date.now().toString(36).toUpperCase() + Math.random().toString(36).slice(2, 6).toUpperCase(); }

function text_(v, label, max, required) {
  const s = String(v == null ? '' : v).replace(/\s+/g, ' ').trim();
  if (required && !s) throw new Error('請輸入' + label);
  if (s.length > max) throw new Error(label + '太長（最多 ' + max + ' 字）');
  return s;
}

function date_(v) {
  const s = String(v || '').trim();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(s)) throw new Error('日期格式錯誤');
  return s;
}

function qty_(v, allowNegative) {
  const n = Number(v);
  if (!Number.isInteger(n) || n === 0 || Math.abs(n) > 100000 || (!allowNegative && n < 0)) {
    throw new Error(allowNegative ? '數量必須是不為 0 的整數' : '數量必須是 1 以上的整數');
  }
  return n;
}

function stockOf_(itemId, ins, outs) {
  let s = 0;
  ins.forEach(r => { if (r.itemId === itemId) s += r.qty; });
  outs.forEach(r => { if (r.itemId === itemId) s -= r.qty; });
  return s;
}

/* ---------- 學生 ---------- */

function cleanStudent_(p) {
  return {
    name: text_(p.name, '姓名', 30, true),
    year: text_(p.year, '入學學年', 10, false),
    note: text_(p.note, '備註', 100, false),
    list: p.list === '書包' ? '書包' : '讀本',
  };
}

function nextStudentId_(rows) {
  let max = 0;
  rows.forEach(r => { const m = /^S(\d+)$/.exec(r.id); if (m) max = Math.max(max, Number(m[1])); });
  return 'S' + String(max + 1).padStart(4, '0');
}

/** 新增（沒有 origId）或修改（有 origId）學生。學號不可修改，空白時自動產生。 */
function saveStudent_(p) {
  const t = table_('stu');
  const s = cleanStudent_(p);
  if (p.origId) {
    const row = t.rows.find(r => r.id === String(p.origId));
    if (!row) throw new Error('找不到這位學生，可能已被刪除');
    Object.assign(row, s);
    t.sheet.getRange(row._row, 1, 1, t.def.keys.length).setValues([toRow_(t, row)]);
    return { id: row.id };
  }
  const id = text_(p.id, '學號', 20, false) || nextStudentId_(t.rows);
  if (t.rows.some(r => r.id === id)) throw new Error('學號 ' + id + ' 已經存在');
  append_(t, [Object.assign({ id: id }, s)]);
  return { id: id };
}

function deleteStudent_(p) {
  const t = table_('stu');
  const row = t.rows.find(r => r.id === String(p.id));
  if (!row) throw new Error('找不到這位學生，可能已被刪除');
  const n = table_('out').rows.filter(r => r.stuId === row.id).length;
  if (n) throw new Error(row.name + ' 還有 ' + n + ' 筆領用紀錄，請先刪除紀錄再刪除學生');
  t.sheet.deleteRow(row._row);
  return { deleted: row.id };
}

/** 批次匯入：rows = [{id, name, year}]。學號重複的略過。 */
function importStudents_(p) {
  const list = Array.isArray(p.rows) ? p.rows : [];
  if (!list.length) throw new Error('沒有要匯入的資料');
  if (list.length > 3000) throw new Error('一次最多匯入 3000 位');
  const t = table_('stu');
  const have = new Set(t.rows.map(r => r.id));
  const add = [], skipped = [];
  list.forEach(x => {
    const s = cleanStudent_(x);
    let id = text_(x.id, '學號', 20, false);
    if (!id) id = nextStudentId_(t.rows.concat(add));
    if (have.has(id)) { skipped.push(id + ' ' + s.name); return; }
    have.add(id);
    add.push(Object.assign({ id: id }, s));
  });
  append_(t, add);
  return { added: add.length, skipped: skipped };
}

/* ---------- 品項 ---------- */

function saveItem_(p) {
  const t = table_('item');
  const o = {
    name: text_(p.name, '品項名稱', 50, true),
    type: text_(p.type, '類別', 20, false),
    once: !!p.once,
    note: text_(p.note, '備註', 100, false),
  };
  if (t.rows.some(r => r.name === o.name && r.id !== String(p.id || ''))) throw new Error('已經有「' + o.name + '」這個品項');
  if (p.id) {
    const row = t.rows.find(r => r.id === String(p.id));
    if (!row) throw new Error('找不到這個品項');
    Object.assign(row, o);
    t.sheet.getRange(row._row, 1, 1, t.def.keys.length).setValues([toRow_(t, row)]);
    return { id: row.id };
  }
  let max = 0;
  t.rows.forEach(r => { const m = /^I(\d+)$/.exec(r.id); if (m) max = Math.max(max, Number(m[1])); });
  const id = 'I' + String(max + 1).padStart(3, '0');
  append_(t, [Object.assign({ id: id }, o)]);
  return { id: id };
}

function deleteItem_(p) {
  const t = table_('item');
  const row = t.rows.find(r => r.id === String(p.id));
  if (!row) throw new Error('找不到這個品項');
  const used = table_('inn').rows.some(r => r.itemId === row.id) || table_('out').rows.some(r => r.itemId === row.id);
  if (used) throw new Error('「' + row.name + '」已有入庫或領用紀錄，不能刪除');
  t.sheet.deleteRow(row._row);
  return { deleted: row.id };
}

/* ---------- 入庫 ---------- */

/** 數量可以是負數（報廢、遺失、盤點調整）。 */
function stockIn_(p) {
  const item = table_('item').rows.find(r => r.id === String(p.itemId));
  if (!item) throw new Error('請選擇品項');
  const t = table_('inn');
  const rec = {
    id: newId_('N'), date: date_(p.date), itemId: item.id, itemName: item.name,
    qty: qty_(p.qty, true), by: text_(p.by, '經手人', 30, false), note: text_(p.note, '備註', 100, false), ts: now_(),
  };
  if (rec.qty < 0) {
    const stock = stockOf_(item.id, t.rows, table_('out').rows);
    if (stock + rec.qty < 0) throw new Error('「' + item.name + '」目前庫存只有 ' + stock + '，不能減少 ' + (-rec.qty));
  }
  append_(t, [rec]);
  return { id: rec.id };
}

/* ---------- 發放 ---------- */

/**
 * 發放給多位學生：stuIds、itemId、date、qty（每人數量）。
 * 「每人限領一次」的品項，已經領過的學生會略過並回報。庫存不夠時整筆不發放。
 */
function issue_(p) {
  const ids = Array.isArray(p.stuIds) ? Array.from(new Set(p.stuIds.map(String))) : [];
  if (!ids.length) throw new Error('請選擇學生');
  if (ids.length > 3000) throw new Error('一次最多 3000 位');
  const item = table_('item').rows.find(r => r.id === String(p.itemId));
  if (!item) throw new Error('請選擇品項');
  const date = date_(p.date);
  const qty = qty_(p.qty || 1, false);
  const by = text_(p.by, '經手人', 30, false);
  const note = text_(p.note, '備註', 100, false);

  const stuById = new Map(table_('stu').rows.map(r => [r.id, r]));
  const t = table_('out');
  const got = new Set(t.rows.filter(r => r.itemId === item.id).map(r => r.stuId));
  const ts = now_();
  const add = [], skipped = [];
  ids.forEach(id => {
    const s = stuById.get(id);
    if (!s) throw new Error('找不到學號 ' + id + '，請重新整理');
    if (item.once && got.has(id)) { skipped.push(s.name); return; }
    add.push({ id: newId_('R'), date: date, stuId: s.id, stuName: s.name,
               itemId: item.id, itemName: item.name, qty: qty, by: by, note: note, ts: ts });
  });
  const need = add.length * qty;
  const stock = stockOf_(item.id, table_('inn').rows, t.rows);
  if (need > stock) {
    throw new Error('「' + item.name + '」庫存不足：需要 ' + need + '，目前只剩 ' + stock + '。請先到「庫存」登記入庫。');
  }
  append_(t, add);
  return { added: add.length, skipped: skipped, itemName: item.name };
}

/** kind = 'out'（領用紀錄）或 'in'（入庫紀錄） */
function deleteRecord_(p) {
  const k = p.kind === 'in' ? 'inn' : 'out';
  const t = table_(k);
  const row = t.rows.find(r => r.id === String(p.id));
  if (!row) throw new Error('找不到這筆紀錄，可能已被刪除');
  if (k === 'inn') {
    const stock = stockOf_(row.itemId, t.rows, table_('out').rows);
    if (stock - row.qty < 0) throw new Error('刪除這筆入庫後「' + row.itemName + '」庫存會變成負數，請先刪除相關領用紀錄');
  }
  t.sheet.deleteRow(row._row);
  return { deleted: row.id };
}

/**
 * 匯入舊的（紙本）領用紀錄：rows = [{name, item, date, qty}]。
 * 用姓名在該品項的名單（書包或讀本）找學生（找不到就自動新增到那份名單）；品項用名稱對應。
 * 同一位學生、同一品項、同一天已經有紀錄的會略過。舊紀錄不檢查庫存，之後請補登入庫。
 */
function importRecords_(p) {
  const list = Array.isArray(p.rows) ? p.rows : [];
  if (!list.length) throw new Error('沒有要匯入的資料');
  if (list.length > 5000) throw new Error('一次最多匯入 5000 筆');
  const items = table_('item').rows;
  const stuT = table_('stu');
  const out = table_('out');
  stuT.rows.forEach(s => { s.list = listOf_(s, out.rows, items); });
  const by = text_(p.by, '經手人', 30, false);
  const ts = now_();

  // 先檢查全部，有錯就整批不匯入
  const prepared = list.map((x, i) => {
    const name = text_(x.name, '姓名', 30, true);
    const itemName = text_(x.item, '品項', 50, true);
    const item = items.find(r => r.name.toUpperCase() === itemName.toUpperCase());
    if (!item) throw new Error('第 ' + (i + 1) + ' 筆：找不到品項「' + itemName + '」');
    const same = stuT.rows.filter(r => r.name === name && r.list === pageOf_(item));
    if (same.length > 1) throw new Error('第 ' + (i + 1) + ' 筆：' + pageOf_(item) + '名單有 ' + same.length + ' 位叫「' + name + '」，請在網頁上手動登記');
    return { name: name, item: item, date: date_(x.date), qty: qty_(x.qty || 1, false), note: text_(x.note, '備註', 100, false) };
  });

  const newStu = [], add = [], skipped = [];
  prepared.forEach(x => {
    const page = pageOf_(x.item);
    let s = stuT.rows.concat(newStu).find(r => r.name === x.name && r.list === page);
    if (!s) {
      s = { id: nextStudentId_(stuT.rows.concat(newStu)), name: x.name, year: '', note: '', list: page };
      newStu.push(s);
    }
    const dup = out.rows.concat(add).some(r => r.stuId === s.id && r.itemId === x.item.id && r.date === x.date);
    if (dup) { skipped.push(x.name + ' ' + x.item.name); return; }
    add.push({ id: newId_('R'), date: x.date, stuId: s.id, stuName: s.name, itemId: x.item.id,
               itemName: x.item.name, qty: x.qty, by: by, note: x.note || '匯入舊紀錄', ts: ts });
  });
  append_(stuT, newStu);
  append_(out, add);
  return { added: add.length, newStudents: newStu.map(s => s.name), skipped: skipped };
}
