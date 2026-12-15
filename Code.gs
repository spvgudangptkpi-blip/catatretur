/** @OnlyCurrentDoc */
// CatatRetur - Apps Script JSON API for the page on GitHub Pages.
// Paste this as Code.gs in Extensions > Apps Script of the CatatRetur sheet. Setup steps: README.md.
//
// Tabs used:
//   Template            : the BAST form. Dropdown lists for Keterangan (G14) and Gudang (H14) are read from it.
//   List Barang & Cust  : A Barang, B Kode, D Customer.
//   List All            : one row per form retur (overview). A No, B Tanggal Form, C No Form Retur, D No NRB,
//                         E Customer, F Checklist Dhiba, G BAS ke Finance, H Checklist Syifa, I Diinput Oleh, J Waktu Input.
//   List Detail         : one row per item.
//   Users               : A Email, one allowed Google account per row (the script owner is always allowed).

const COMPANY = 'PT.KELOLA PANGAN INDONESIA';
const T_ALL = 'List All', T_DET = 'List Detail', T_RES = 'List Barang & Cust', T_TPL = 'Template';
const ALL_HEAD = ['No', 'Tanggal Form', 'No Form Retur', 'No NRB', 'Customer', 'Checklist Dhiba', 'BAS ke Finance',
  'Checklist Syifa', 'Diinput Oleh', 'Waktu Input'];
const DET_HEAD = ['No', 'Tanggal Form', 'No Form Retur', 'No NRB', 'Customer', 'No Item', 'Nama Barang', 'Kode Barang',
  'Alasan Retur', 'Qty', 'Size', 'Keterangan', 'Gudang', 'Diinput Oleh', 'Waktu Input'];
const CHECK_COLS = { dhiba: 6, finance: 7, syifa: 8 };   // List All columns F, G, H
const KET_DEFAULT = ['BAD STOCK', 'GOOD STOCK', 'SALAH ORDER'];
const GUDANG_DEFAULT = ['CS 1', 'CS 2', 'CT 2', 'CHILLER', 'DRIED', 'CLAIM', 'PROSES', 'CT 3', 'TRANSIT', 'BARANG RUSAK',
  'BNA - YPT', 'CT IV', 'CT V', 'LSM - CLAIM', 'Gudang Retur Marketing'];
const MAX_LINES = 50;
// true: anyone who signs in with a Google account can use the app (their email is still recorded).
// false: only emails in the Users tab (and the script owner).
const ALLOW_ANYONE = true;

function doGet() {
  return HtmlService.createHtmlOutput('<p style="font:16px sans-serif;padding:20px">CatatRetur runs at https://spvgudangptkpi-blip.github.io/catatretur/</p>')
    .setTitle('CatatRetur');
}

var REQ_EMAIL = '';
function me_() { return REQ_EMAIL || Session.getActiveUser().getEmail() || Session.getEffectiveUser().getEmail() || ''; }
function norm_(s) { return String(s == null ? '' : s).replace(/\s+/g, ' ').trim().toUpperCase(); }
function clean_(s, max) { return String(s == null ? '' : s).replace(/\s+/g, ' ').trim().slice(0, max || 200); }
function tz_() { return SpreadsheetApp.getActive().getSpreadsheetTimeZone(); }

// ---------- master data ----------
function listFromValidation_(a1, fallback) {
  try {
    const dv = SpreadsheetApp.getActive().getSheetByName(T_TPL).getRange(a1).getDataValidation();
    if (dv && dv.getCriteriaType() === SpreadsheetApp.DataValidationCriteria.VALUE_IN_LIST) {
      const v = dv.getCriteriaValues()[0].map(x => clean_(x)).filter(String);
      if (v.length) return v;
    }
  } catch (e) {}
  return fallback;
}
function resource_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(T_RES), n = sh.getLastRow() - 1;
  const vals = n > 0 ? sh.getRange(2, 1, n, 4).getValues() : [];
  const barang = [], seenB = {}, cust = [], seenC = {};
  vals.forEach(r => {
    const b = clean_(r[0]), k = clean_(r[1]), c = clean_(r[3]);
    if (b && !seenB[norm_(b)]) { seenB[norm_(b)] = 1; barang.push({ n: b, c: k }); }
    if (c && !seenC[norm_(c)]) { seenC[norm_(c)] = 1; cust.push(c); }
  });
  return { barang: barang, cust: cust };
}
function getData() {
  const r = resource_();
  return {
    email: me_(), company: COMPANY, tz: tz_(),
    barang: r.barang, cust: r.cust,
    ket: listFromValidation_('G14', KET_DEFAULT),
    gudang: listFromValidation_('H14', GUDANG_DEFAULT)
  };
}

// ---------- headers ----------
function ensureHead_(sh, head) {
  const cur = sh.getRange(1, 1, 1, head.length).getDisplayValues()[0];
  const out = head.map((h, i) => String(cur[i]).trim() ? cur[i] : h);
  if (out.some((h, i) => h !== cur[i])) sh.getRange(1, 1, 1, head.length).setValues([out]).setFontWeight('bold');
}

// ---------- save ----------
// h = { tgl:'yyyy-MM-dd', form, nrb, cust }, lines = [{ n, c, a, q, s, k, g }]
function saveRetur(h, lines) {
  h = h || {};
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(h.tgl || ''))) throw new Error('Tanggal form retur wajib diisi.');
  const form = clean_(h.form, 80), nrb = clean_(h.nrb, 80);
  if (!form) throw new Error('No Form Retur wajib diisi.');
  if (!Array.isArray(lines) || !lines.length) throw new Error('Tambahkan minimal satu barang.');
  if (lines.length > MAX_LINES) throw new Error('Maksimal ' + MAX_LINES + ' barang per form.');
  const email = me_();
  if (!email) throw new Error('Email tidak terdeteksi. Silakan masuk dengan akun Google.');

  const res = resource_();
  const cust = res.cust.find(c => norm_(c) === norm_(h.cust));
  if (!cust) throw new Error('Customer "' + clean_(h.cust) + '" tidak ada di daftar customer (tab ' + T_RES + ').');
  const byName = {};
  res.barang.forEach(b => { byName[norm_(b.n)] = b; });
  const ket = listFromValidation_('G14', KET_DEFAULT), gud = listFromValidation_('H14', GUDANG_DEFAULT);
  const pick = (list, v) => list.find(x => norm_(x) === norm_(v)) || '';

  const rows = lines.map((l, i) => {
    const b = byName[norm_(l && l.n)];
    if (!b) throw new Error('Baris ' + (i + 1) + ': barang "' + clean_(l && l.n) + '" tidak ada di daftar barang.');
    const q = Number(String(l.q).replace(',', '.'));
    if (!(q > 0)) throw new Error('Baris ' + (i + 1) + ': Qty harus lebih dari 0.');
    const k = pick(ket, l.k), g = pick(gud, l.g);
    if (l.k && !k) throw new Error('Baris ' + (i + 1) + ': Keterangan tidak valid.');
    if (l.g && !g) throw new Error('Baris ' + (i + 1) + ': Gudang tidak valid.');
    return { n: b.n, c: b.c, a: clean_(l.a, 200), q: q, s: clean_(l.s, 40), k: k, g: g };
  });

  const p = h.tgl.split('-').map(Number), tgl = new Date(p[0], p[1] - 1, p[2]), now = new Date();
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = SpreadsheetApp.getActive(), all = ss.getSheetByName(T_ALL), det = ss.getSheetByName(T_DET);
    ensureHead_(all, ALL_HEAD); ensureHead_(det, DET_HEAD);
    const last = Math.max(all.getLastRow(), 1);
    const vals = last > 1 ? all.getRange(2, 1, last - 1, 5).getDisplayValues() : [];
    if (vals.some(r => norm_(r[2]) === norm_(form)))
      throw new Error('No Form Retur ' + form + ' sudah tercatat.');
    // First row with nothing in B to E (column A "No" may already be numbered), else a new row at the end.
    let idx = vals.findIndex(r => !r[1] && !r[2] && !r[3] && !r[4]);
    let rowNo, no;
    if (idx >= 0) {
      rowNo = idx + 2;
      no = Number(vals[idx][0]) || (idx + 1);
    } else {
      rowNo = last + 1;
      no = (Number(vals.length ? vals[vals.length - 1][0] : 0) || vals.length) + 1;
    }
    all.getRange(rowNo, 1, 1, 10).setValues([[no, tgl, form, nrb, cust, false, false, false, email, now]]);
    all.getRange(rowNo, 2).setNumberFormat('dd MMM yy');
    all.getRange(rowNo, 10).setNumberFormat('dd MMM yy HH:mm');
    all.getRange(rowNo, 6, 1, 3).insertCheckboxes();

    const out = rows.map((x, i) => [no, tgl, form, nrb, cust, i + 1, x.n, x.c, x.a, x.q, x.s, x.k, x.g, email, now]);
    const start = Math.max(det.getLastRow(), 1) + 1;
    det.getRange(start, 1, out.length, DET_HEAD.length).setValues(out);
    det.getRange(start, 2, out.length, 1).setNumberFormat('dd MMM yy');
    det.getRange(start, 15, out.length, 1).setNumberFormat('dd MMM yy HH:mm');
    SpreadsheetApp.flush();
    return { no: no, form: form, lines: out.length };
  } finally { lock.releaseLock(); }
}

// ---------- list ----------
function asBool_(v) { return v === true || String(v).toUpperCase() === 'TRUE'; }
function getList() {
  const ss = SpreadsheetApp.getActive(), tz = tz_();
  const all = ss.getSheetByName(T_ALL), det = ss.getSheetByName(T_DET);
  const fmt = v => v instanceof Date ? Utilities.formatDate(v, tz, 'yyyy-MM-dd') : String(v || '');
  const nA = all.getLastRow() - 1, nD = det.getLastRow() - 1;
  const A = nA > 0 ? all.getRange(2, 1, nA, 10).getValues() : [];
  const D = nD > 0 ? det.getRange(2, 1, nD, 15).getValues() : [];
  const items = {};
  D.forEach(r => {
    const k = norm_(r[2]);
    if (!k) return;
    (items[k] = items[k] || []).push({ i: Number(r[5]) || 0, n: String(r[6]), c: String(r[7]), a: String(r[8]),
      q: r[9], s: String(r[10]), k: String(r[11]), g: String(r[12]) });
  });
  const rows = [];
  A.forEach((r, i) => {
    const form = String(r[2]).trim();
    if (!form && !r[1] && !r[4]) return;
    const it = (items[norm_(form)] || []).sort((a, b) => a.i - b.i);
    rows.push({ row: i + 2, no: r[0], tgl: fmt(r[1]), form: form, nrb: String(r[3]), cust: String(r[4]),
      dhiba: asBool_(r[5]), finance: asBool_(r[6]), syifa: asBool_(r[7]),
      by: String(r[8] || ''), at: r[9] instanceof Date ? Utilities.formatDate(r[9], tz, 'yyyy-MM-dd HH:mm') : String(r[9] || ''),
      items: it });
  });
  rows.reverse();   // newest first
  return { rows: rows, email: me_(), at: Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm') };
}

// key = 'dhiba' | 'finance' | 'syifa'
function setCheck(form, key, value) {
  const col = CHECK_COLS[key];
  if (!col) throw new Error('Kolom checklist tidak dikenal.');
  form = norm_(form);
  if (!form) throw new Error('No Form Retur kosong.');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = SpreadsheetApp.getActive().getSheetByName(T_ALL), n = sh.getLastRow() - 1;
    const vals = n > 0 ? sh.getRange(2, 3, n, 1).getDisplayValues() : [];
    const i = vals.findIndex(r => norm_(r[0]) === form);
    if (i < 0) throw new Error('Form ' + form + ' tidak ditemukan di ' + T_ALL + '.');
    const cell = sh.getRange(i + 2, col);
    if (!cell.getDataValidation()) cell.insertCheckboxes();
    cell.setValue(!!value);
    SpreadsheetApp.flush();
    return !!value;
  } finally { lock.releaseLock(); }
}

// =====================================================================
// JSON API. Deploy > New deployment > Web app, Execute as: Me, Who has access: Anyone.
// Every request carries a Google sign-in token, checked with Google; the email must be in the Users tab.
// Script property OAUTH_CLIENT_ID = the OAuth Web client ID used by the page.
// =====================================================================
const API_FNS = { getData: getData, saveRetur: saveRetur, getList: getList, setCheck: setCheck };

function doPost(e) {
  let body;
  try { body = JSON.parse(e && e.postData ? e.postData.contents : '{}'); }
  catch (err) { return json_({ ok: false, error: 'Bad request.' }); }
  let email;
  try { email = verifyToken_(String(body.token || '')); }
  catch (err) { return json_({ ok: false, auth: true, error: err.message }); }
  if (!isAllowed_(email)) return json_({ ok: false, auth: true, denied: true,
    error: email + ' belum diizinkan memakai CatatRetur. Minta admin menambahkannya di tab Users.' });
  const fn = API_FNS[String(body.fn || '')];
  if (!fn) return json_({ ok: false, error: 'Unknown action.' });
  REQ_EMAIL = email;
  try { return json_({ ok: true, result: fn.apply(null, Array.isArray(body.args) ? body.args : []) }); }
  catch (err) { return json_({ ok: false, error: err && err.message ? err.message : String(err) }); }
  finally { REQ_EMAIL = ''; }
}
function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function verifyToken_(tok) {
  if (!tok || tok.length > 4096) throw new Error('Silakan masuk dulu.');
  const clientId = PropertiesService.getScriptProperties().getProperty('OAUTH_CLIENT_ID');
  if (!clientId) throw new Error('Server belum disetel: script property OAUTH_CLIENT_ID belum ada.');
  const key = 'tok:' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, tok));
  const cache = CacheService.getScriptCache(), hit = cache.get(key);
  if (hit) return hit;
  const res = UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo?id_token=' + encodeURIComponent(tok),
    { muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) throw new Error('Sesi masuk sudah habis. Silakan masuk lagi.');
  const t = JSON.parse(res.getContentText()), now = Math.floor(Date.now() / 1000), exp = Number(t.exp) || 0;
  if (t.aud !== clientId) throw new Error('Sign-in was for a different app.');
  if (['accounts.google.com', 'https://accounts.google.com'].indexOf(t.iss) < 0) throw new Error('Bad sign-in.');
  if (String(t.email_verified) !== 'true' || !t.email) throw new Error('Email Google belum terverifikasi.');
  if (exp <= now + 30) throw new Error('Sesi masuk sudah habis. Silakan masuk lagi.');
  const email = String(t.email).toLowerCase();
  cache.put(key, email, Math.min(exp - now - 30, 3000));
  return email;
}
// Users tab: A Email (header in row 1). Cached for 5 minutes.
function isAllowed_(email) {
  email = String(email || '').toLowerCase();
  if (!email) return false;
  if (ALLOW_ANYONE) return true;
  if (email === String(Session.getEffectiveUser().getEmail()).toLowerCase()) return true;
  const cache = CacheService.getScriptCache();
  let list = cache.get('users');
  if (list === null) {
    const sh = SpreadsheetApp.getActive().getSheetByName('Users');
    const n = sh ? sh.getLastRow() - 1 : 0;
    list = n > 0 ? sh.getRange(2, 1, n, 1).getValues().map(r => String(r[0]).trim().toLowerCase()).filter(String).join('\n') : '';
    cache.put('users', list, 300);
  }
  return list.split('\n').indexOf(email) >= 0;
}

// Run once from the editor (choose testSetup, Run, allow everything). Result is in the execution log.
function testSetup() {
  const out = [], ss = SpreadsheetApp.getActive();
  const cid = PropertiesService.getScriptProperties().getProperty('OAUTH_CLIENT_ID');
  out.push('OAUTH_CLIENT_ID: ' + (cid ? 'OK (' + cid.slice(0, 12) + '...)' : 'MISSING'));
  try {
    const r = UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo?id_token=test', { muteHttpExceptions: true });
    out.push('Google sign-in check: OK (HTTP ' + r.getResponseCode() + ')');
  } catch (e) { out.push('Google sign-in check: FAILED ' + e.message); }
  [T_ALL, T_DET, T_RES, T_TPL, 'Users'].forEach(t => out.push('Tab ' + t + ': ' + (ss.getSheetByName(t) ? 'OK' : 'MISSING')));
  const r = resource_();
  out.push('Barang: ' + r.barang.length + ', Customer: ' + r.cust.length);
  out.push('Owner: ' + Session.getEffectiveUser().getEmail());
  Logger.log(out.join('\n'));
  return out.join('\n');
}
