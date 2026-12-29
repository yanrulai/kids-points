/**
 * 教材領用管理：後端（Google Apps Script）
 *
 * 用法：在 Google 試算表中按「擴充功能 > Apps Script」，把這個檔案的內容全部貼上。
 * 詳細步驟請看 materials/README.md。
 */

// ★ 請改成你自己的密碼（每台裝置連線時要輸入同一組密碼）
const PIN = '1234';

const SH = '教材領用紀錄';
const COLS = ['領用編號', '日期', '科目', '階段', '單位', '需要數量', '備註', '修改時間', '用庫存', '實際領用'];
// 庫存 = 這個工作表的增減加總，再扣掉每次領用的「用庫存」
const SH_STOCK = '教材庫存異動';
const STOCK_COLS = ['異動編號', '日期', '科目', '階段', '單位', '增減數量', '備註', '修改時間'];

const LETTERS = 'BCDEFGHIJKLMNO'.split('');
const SUBJECTS = {
  '數學': ['6A', '5A', '4A', '3A', '2A', 'A'].concat(LETTERS, ['XP', 'XV', 'XM']),
  '國語': ['7A', '6A', '5A', '4A', '3A', '2A', 'AI', 'AII', 'BI', 'BII', 'CI', 'CII'].concat(LETTERS.slice(2, 11),   // D 到 L
    ['A', 'B', 'C']),   // 改名前的舊階段，只為了讀得到以前的紀錄
  '英文': ['7A', '6A', '5A', '4A', '3A', '2A', 'A'].concat(LETTERS),
  '運筆': ['ZI', 'ZII', 'ZIII'],
};
const MAX_NO = { '運筆': 100 };   // 其他科目都是 1～200

/** 第一次使用：在 Apps Script 編輯器選擇 setup 然後按「執行」（同時完成授權）。 */
function setup() { sheet_(); stockSheet_(); }

function sheet_() { return makeSheet_(SH, COLS); }
function stockSheet_() { return makeSheet_(SH_STOCK, STOCK_COLS); }

function makeSheet_(name, cols) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.setFrozenRows(1);
    // 設成純文字，避免編號、日期、單位、備註被試算表自動轉換
    ['A:E', 'G:G'].forEach(a1 => sh.getRange(a1).setNumberFormat('@'));
  }
  // 新建立的，或是舊版（還沒有庫存欄位）的工作表：寫上標題列
  const head = sh.getRange(1, 1, 1, cols.length);
  if (str_(head.getValues()[0][cols.length - 1]) !== cols[cols.length - 1]) {
    head.setValues([cols]).setFontWeight('bold');
    const n = sh.getLastRow() - 1;
    if (name === SH && n > 0) {   // 舊紀錄都沒有用到庫存，實際領用 = 需要數量
      sh.getRange(2, 9, n, 2).setValues(sh.getRange(2, 6, n, 1).getValues().map(r => [0, r[0]]));
    }
  }
  return sh;
}

/* ---------- Web API ---------- */

function doGet() {
  return json_({ ok: false, error: '這是教材領用管理的後端，請從網頁連線使用' });
}

function doPost(e) {
  let out;
  try {
    const p = JSON.parse(e.postData.contents);
    if (String(p.pin || '') !== String(PIN)) throw new Error('密碼錯誤');
    const lock = LockService.getScriptLock();
    lock.waitLock(30000);
    try {
      if (p.action === 'save') saveUse_((p.batches || []).map(b => check_(b, false)));
      else if (p.action === 'saveStock') saveStock_(check_(p.batch, true));
      else if (p.action === 'import') {   // 還原備份、上傳原本存在裝置上的資料
        const stock = (p.stock || []).map(b => check_(b, true)), uses = (p.batches || []).map(b => check_(b, false));
        stock.forEach(b => write_(stockSheet_(), b, true));
        uses.forEach(b => write_(sheet_(), b, false));
      }
      else if (p.action === 'delete') remove_(str_(p.id));
      else if (p.action !== 'data') throw new Error('未知的動作');
      SpreadsheetApp.flush();
      out = read_();
    } finally {
      lock.releaseLock();
    }
    out.ok = true;
    out.ver = 2;
  } catch (err) {
    out = { ok: false, error: err.message || String(err) };
  }
  return json_(out);
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/* ---------- 讀寫 ---------- */

const str_ = v => (v === null || v === undefined) ? '' : String(v).trim();

function dateStr_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone(), 'yyyy-MM-dd');
  const m = str_(v).match(/^(\d{2,4})[-\/.](\d{1,2})[-\/.](\d{1,2})/);
  if (!m) return '';
  let y = +m[1]; if (y < 1000) y += 1911;   // 也接受民國年，例如 115/12/1
  return y + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2);
}

/** 「11～20」→ 11（單位用開頭的號碼表示）；看不懂就回傳 0 */
function unit_(v) {
  const m = str_(v).match(/^\d+/);
  const n = m ? +m[0] : 0;
  return n >= 1 && n <= 200 ? Math.floor((n - 1) / 10) * 10 + 1 : 0;
}

/** stock：庫存異動的數量可以是負的；k 是領用時用掉的庫存 */
function validItem_(s, g, u, q, k, stock) {
  if (stock ? q === 0 : !(q > 0 && Math.floor(k) === k && k >= 0 && k <= q)) return false;
  return !!SUBJECTS[s] && SUBJECTS[s].indexOf(g) >= 0 && u > 0 && u <= (MAX_NO[s] || 200) && Math.floor(q) === q;
}

/** 讀取全部紀錄；bad 是內容看不懂、沒有列入統計的列 */
function read_() {
  const bad = [];
  return { batches: readSheet_(sheet_(), false, bad), stock: readSheet_(stockSheet_(), true, bad), bad: bad };
}

function readSheet_(sh, stock, bad) {
  const rows = sh.getDataRange().getValues();
  const map = {}, batches = [];
  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    if (!r.slice(0, 7).some(v => str_(v))) continue;
    const date = dateStr_(r[1]), s = str_(r[2]), g = str_(r[3]).toUpperCase(), u = unit_(r[4]), q = Number(r[5]), k = stock ? 0 : Number(r[8] || 0);
    if (!date || !validItem_(s, g, u, q, k, stock)) { bad.push((stock ? SH_STOCK : SH) + '第 ' + (i + 1) + ' 列'); continue; }
    let id = str_(r[0]);
    if (!id) {   // 直接在試算表新增的列：自動補上編號
      id = 's' + Utilities.getUuid().slice(0, 8);
      sh.getRange(i + 1, 1).setValue(id);
    }
    if (!map[id]) { map[id] = { id: id, date: date, note: str_(r[6]), items: [] }; batches.push(map[id]); }
    const x = { s: s, g: g, u: u, q: q };
    if (k) x.k = k;
    map[id].items.push(x);
  }
  return batches;
}

function check_(b, stock) {
  const id = str_(b && b.id), date = dateStr_(b && b.date);
  if (!id || !date || !Array.isArray(b.items) || !b.items.length) throw new Error('紀錄格式不對');
  b.items.forEach(x => {
    if (!validItem_(x.s, x.g, unit_(x.u), x.q, x.k || 0, stock)) throw new Error('教材內容不對：' + [x.s, x.g, x.u, x.q].join(' '));
  });
  return { id: id, date: date, note: str_(b.note), items: b.items };
}

/* 儲存前用最新的庫存核對，避免兩台裝置同時用掉同一批庫存 */

const key_ = x => [x.s, x.g, unit_(x.u)].join('|');
const STALE = '庫存剛被其他裝置更動過，已重新計算，請核對後再儲存一次';

/** 目前庫存（不算 id 這一筆本身，所以修改或重送時不會重複扣） */
function stockNow_(d, id) {
  const t = {};
  d.stock.forEach(b => { if (b.id !== id) b.items.forEach(x => { t[key_(x)] = (t[key_(x)] || 0) + x.q; }); });
  d.batches.forEach(b => { if (b.id !== id) b.items.forEach(x => { t[key_(x)] = (t[key_(x)] || 0) - (x.k || 0); }); });
  return t;
}

function saveUse_(list) {
  list.forEach(b => {
    const d = read_(), t = stockNow_(d, b.id), old = {};
    d.batches.filter(o => o.id === b.id).forEach(o => o.items.forEach(x => { old[key_(x)] = (old[key_(x)] || 0) + (x.k || 0); }));
    b.items.forEach(x => {
      const k = x.k || 0;
      if (k > (old[key_(x)] || 0) && k > (t[key_(x)] || 0)) throw new Error(STALE);
    });
    write_(sheet_(), b, false);
  });
}

/** 每一項的 was 是網頁上看到的原庫存，和現在不同就請使用者重新核對 */
function saveStock_(b) {
  const t = stockNow_(read_(), b.id);
  b.items.forEach(x => { if (x.was !== (t[key_(x)] || 0)) throw new Error(STALE); });
  write_(stockSheet_(), b, true);
}

function rowsOf_(sh, id) {
  const last = sh.getLastRow(), out = [];
  if (last < 2) return out;
  sh.getRange(2, 1, last - 1, 1).getValues().forEach((r, i) => { if (str_(r[0]) === id) out.push(i + 2); });
  return out;
}

/** 新增或整筆取代；編號由網頁產生，所以網路不穩重送也不會重複 */
function write_(sh, b, stock) {
  const old = rowsOf_(sh, b.id);
  const now = new Date();
  const rows = b.items.map(x => { const u = unit_(x.u); const r = [b.id, b.date, x.s, x.g, u + '～' + (u + 9), x.q, b.note, now];
    return stock ? r : r.concat([x.k || 0, x.q - (x.k || 0)]); });
  const at = sh.getLastRow() + 1, need = at + rows.length - 1 - sh.getMaxRows();
  if (need > 0) sh.insertRowsAfter(sh.getMaxRows(), need);
  sh.getRange(at, 1, rows.length, rows[0].length).setValues(rows);
  old.reverse().forEach(n => sh.deleteRow(n));   // 新的寫好才刪舊的
}

function remove_(id) {
  if (!id) throw new Error('缺少編號');
  [sheet_(), stockSheet_()].forEach(sh => rowsOf_(sh, id).reverse().forEach(n => sh.deleteRow(n)));
}
