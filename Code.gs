/**
 * Floward Daily Count – Google Apps Script backend
 * Paste this into: Google Sheet > Extensions > Apps Script
 * Deploy > New deployment > Web app  (Execute as: Me, Who has access: Anyone)
 */
const SHEET_COUNT = 'cycle';   // count plan tab
const SHEET_USERS = 'User';    // users tab: User | Password | City

function doGet(e)  { return handle_((e && e.parameter) || {}); }
function doPost(e) {
  let p = {};
  try { p = JSON.parse(e.postData.contents); } catch (err) {}
  return handle_(p);
}

function handle_(p) {
  let out;
  try {
    const user = auth_(p.user, p.pass);
    if (!user)                     out = { ok: false, error: 'AUTH' };
    else if (p.action === 'login') out = { ok: true, user: user.name, city: user.cities.join(', '), date: today_() };
    else if (p.action === 'items') out = { ok: true, user: user.name, city: user.cities.join(', '), date: today_(), items: items_(user) };
    else if (p.action === 'submit') out = { ok: true, results: submit_(user, p.counts || []) };
    else                           out = { ok: false, error: 'ACTION' };
  } catch (err) {
    out = { ok: false, error: String(err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/* ---------- helpers ---------- */
function ss_() { return SpreadsheetApp.getActiveSpreadsheet(); }
function tz_() { return ss_().getSpreadsheetTimeZone(); }
function today_() { return Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd'); }
function norm_(v) { return String(v == null ? '' : v).toLowerCase().replace(/[^a-z0-9]/g, ''); }
function low_(v) { return String(v == null ? '' : v).trim().toLowerCase(); }

function dateKey_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, tz_(), 'yyyy-MM-dd');
  const s = String(v || '').trim();
  if (/^\d{4}-\d{2}-\d{2}/.test(s)) return s.slice(0, 10);
  const d = new Date(s);
  return isNaN(d) ? s : Utilities.formatDate(d, tz_(), 'yyyy-MM-dd');
}

function txt_(v) {
  if (typeof v === 'number') return Number.isInteger(v) ? v.toFixed(0) : String(v);
  return String(v == null ? '' : v).trim();
}

/** find columns by header name, so column order can change safely */
function countCols_(headers) {
  const h = headers.map(norm_);
  const find = (fn, label) => {
    const i = h.findIndex(fn);
    if (i < 0) throw new Error('Column not found: ' + label);
    return i;
  };
  return {
    date:     find(x => x === 'countdate', 'Count Date'),
    item:     find(x => x === 'itemnumber', 'Item Number'),
    barcode:  find(x => x === 'barcode', 'Barcode'),
    name:     find(x => x === 'productname', 'Product Name'),
    ops:      find(x => x === 'ops', 'Ops'),
    physical: find(x => x.indexOf('countdayphysical') === 0, 'Count-Day Physical Count'),
    by:       find(x => x === 'countedby', 'Counted By')
  };
}

function auth_(user, pass) {
  if (!user || pass == null) return null;
  const data = ss_().getSheetByName(SHEET_USERS).getDataRange().getValues();
  const h = data[0].map(norm_);
  const cu = h.indexOf('user'), cp = h.indexOf('password'), cc = h.indexOf('city');
  for (let i = 1; i < data.length; i++) {
    if (low_(data[i][cu]) === low_(user) && txt_(data[i][cp]) === String(pass).trim()) {
      return {
        name: txt_(data[i][cu]),
        cities: String(data[i][cc]).split(',').map(s => s.trim()).filter(String)
      };
    }
  }
  return null;
}

/* ---------- today's uncounted items for the user's city ---------- */
function items_(user) {
  const sh = ss_().getSheetByName(SHEET_COUNT);
  const data = sh.getDataRange().getValues();
  const c = countCols_(data[0]);
  const today = today_();
  const cities = user.cities.map(low_);
  const out = [];
  for (let i = 1; i < data.length; i++) {
    const r = data[i];
    if (dateKey_(r[c.date]) !== today) continue;              // today only
    if (cities.indexOf(low_(r[c.ops])) < 0) continue;          // user's city only
    if (txt_(r[c.physical]) !== '') continue;                  // already counted -> hide
    out.push({ row: i + 1, item: txt_(r[c.item]), barcode: txt_(r[c.barcode]), name: txt_(r[c.name]) });
  }
  return out;
}

/* ---------- write counts ---------- */
function submit_(user, counts) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = ss_().getSheetByName(SHEET_COUNT);
    const data = sh.getDataRange().getValues();
    const c = countCols_(data[0]);
    const cities = user.cities.map(low_);
    return counts.map(k => {
      const r = data[k.row - 1];
      const qty = Number(k.qty);
      if (!r || txt_(r[c.item]) !== String(k.item)) return { row: k.row, item: k.item, status: 'notfound' };
      if (cities.indexOf(low_(r[c.ops])) < 0)        return { row: k.row, item: k.item, status: 'notfound' };
      if (k.qty === '' || k.qty == null || isNaN(qty) || qty < 0) return { row: k.row, item: k.item, status: 'invalid' };
      if (txt_(r[c.physical]) !== '')                return { row: k.row, item: k.item, status: 'already' };
      sh.getRange(k.row, c.physical + 1).setValue(qty);
      sh.getRange(k.row, c.by + 1).setValue(user.name);
      r[c.physical] = qty;
      return { row: k.row, item: k.item, status: 'ok' };
    });
  } finally {
    lock.releaseLock();
  }
}
