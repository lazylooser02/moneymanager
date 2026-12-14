/**
 * Money Tracker — Code.gs
 * Google Apps Script backend. Creates one sheet for every month of every active year (plus the current year, e.g. "2026 Jan" .. "2026 Dec") with:
 *   Date | Description | Category | Account | Type | Amount | <balance of every account: Bank 1, Bank 2, ..., Cash>
 * plus an opening-balance row at the top and closing balance / total income / TOTAL EXPENSE rows at the bottom.
 *
 * Setup: run setup(), run showToken() and copy the token, then Deploy > New deployment > Web app
 * (Execute as: Me, Who has access: Anyone). Paste the /exec URL and the token into the app: Settings > Google Sheet sync.
 *
 * The "Data" tab is the source of truth (one row per transaction). Month sheets are rebuilt from it,
 * and edits or pasted rows in month sheets automatically sync back into "Data" (or run
 * Money Tracker > Sync this month sheet / Sync all month sheets).
 */

var APP_NAME = 'Money Tracker';
var MON = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
var MAX_OPS = 60;
var MAX_BODY = 2000000;
var TXN_HEAD = ['id', 'date', 'desc', 'cat', 'acct', 'type', 'amount', 'to', 'note', 'rid', 'ts'];
var TYPES = ['Income', 'Expense', 'Transfer'];

/* ------------------------------------------------------------------ *
 * Web app endpoints
 * ------------------------------------------------------------------ */

/** GET ?action=load&token=...&callback=fn  -> JSONP with all data. */
function doGet(e) {
  var p = (e && e.parameter) || {};
  if (p.action === 'load') {
    var out;
    try {
      if (!auth_(p.token)) throw new Error('Invalid token.');
      out = { ok: true, data: getData_() };
    } catch (err) {
      out = { ok: false, error: String(err.message || err) };
    }
    return respond_(out, p.callback);
  }
  return HtmlService.createHtmlOutput('<!DOCTYPE html><meta name="viewport" content="width=device-width,initial-scale=1">' +
    '<body style="font:16px system-ui;padding:32px;color:#1f2d2b"><h2>Money Tracker sync is running</h2>' +
    '<p>Paste this page\'s URL into the app: Settings &rarr; Google Sheet sync.</p></body>').setTitle(APP_NAME);
}

/** POST {token, action:'ops', ops:[{m:'saveTxn', a:[txn]}, ...]} (sent with no-cors, so no reply is read). */
function doPost(e) {
  var out;
  try {
    var raw = (e && e.postData && e.postData.contents) || '';
    if (raw.length > MAX_BODY) throw new Error('Request too large.');
    var b = JSON.parse(raw);
    if (!auth_(b.token)) throw new Error('Invalid token.');
    if (b.action !== 'ops' || !Array.isArray(b.ops)) throw new Error('Bad request.');
    if (b.ops.length > MAX_OPS) throw new Error('Too many operations.');
    runOps_(b.ops);
    out = { ok: true, applied: b.ops.length };
  } catch (err) {
    out = { ok: false, error: String(err.message || err) };
  }
  return respond_(out);
}

/* ------------------------------------------------------------------ *
 * One-time setup (run from the Apps Script editor)
 * ------------------------------------------------------------------ */
function setup() {
  var ss = getSS_();
  dataSheet_(); settingsSheet_();
  rebuildAll();
  var def = ss.getSheetByName('Sheet1');
  if (def && ss.getSheets().length > 1 && def.getLastRow() === 0) ss.deleteSheet(def);
  if (!props_().getProperty('SYNC_TOKEN')) rotateToken();
  Logger.log('Spreadsheet: ' + ss.getUrl());
  showToken();
}
function showToken() { Logger.log('Sync token: ' + props_().getProperty('SYNC_TOKEN')); }
/** New token; the old one stops working immediately. */
function rotateToken() {
  props_().setProperty('SYNC_TOKEN', Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, ''));
  showToken();
}
/** Rebuilds every month sheet from the Data tab (use after manual repairs). */
function rebuildAll() { withLock_(function () { rebuildFrom_('0000-00'); }); }

/** Adds a custom menu when the spreadsheet is opened (for bound scripts). */
function onOpen() {
  try {
    SpreadsheetApp.getUi().createMenu('Money Tracker')
      .addItem('Sync this month sheet', 'syncActiveSheet')
      .addItem('Sync all month sheets', 'syncAllMonthSheets')
      .addSeparator()
      .addItem('Rebuild all sheets from Data', 'rebuildAll')
      .addToUi();
  } catch (e) {}
}

/** Auto-syncs pasted or completed transaction rows / opening balances edited in a month sheet. */
function onEdit(e) {
  if (!e || !e.range) return;
  var sh = e.range.getSheet();
  if (!isMonthSheet_(sh.getName())) return;
  var r = e.range.getRow(), nr = e.range.getNumRows();
  if (nr === 1 && r === 1 && e.range.getColumn() < 7) return;
  if (nr === 1 && r >= 3) {
    var row = sh.getRange(r, 1, 1, 6).getDisplayValues()[0];
    var allBlank = row.every(function (v) { return !String(v || '').trim(); });
    if (!allBlank) {
      var ym = sheetNameToYm_(sh.getName());
      var vals = sh.getRange(r, 1, 1, 6).getValues()[0];
      if (!parseSheetDate_(vals[0], row[0], ym) || !String(row[3] || '').trim() || !parseType_(row[4]) || !(parseNum_(vals[5]) > 0)) return;
    }
  }
  withLock_(function () { syncMonthSheets_([sh]); });
}

/** Imports/syncs the currently active month sheet into Data & Settings and recalculates balances. */
function syncActiveSheet() {
  var ss = getSS_(), sh = ss.getActiveSheet();
  if (!sh || !isMonthSheet_(sh.getName())) throw new Error('Open a month sheet (e.g. "2026 Jan") first.');
  withLock_(function () { syncMonthSheets_([sh]); });
}

/** Imports/syncs every month sheet into Data & Settings and recalculates balances. */
function syncAllMonthSheets() {
  withLock_(function () {
    var sheets = getSS_().getSheets().filter(function (sh) { return isMonthSheet_(sh.getName()); });
    sheets.sort(function (a, b) { return sheetNameToYm_(a.getName()) < sheetNameToYm_(b.getName()) ? -1 : 1; });
    if (sheets.length) syncMonthSheets_(sheets, true);
  });
}

/* ------------------------------------------------------------------ *
 * Operations
 * ------------------------------------------------------------------ */
function runOps_(ops) {
  withLock_(function () {
    var from = '9999-99';
    ops.forEach(function (op) {
      var name = op && op.m, a = (op && op.a) || [];
      if (name === 'saveTxn') {
        var t = cleanTxn_(a[0]), old = findTxn_(t.id);
        if (old) from = min_(from, old.date.slice(0, 7));
        from = min_(from, t.date.slice(0, 7));
        upsertTxn_(t);
      } else if (name === 'deleteTxn') {
        var id = String(a[0] || ''), o = findTxn_(id);
        if (o) { from = min_(from, o.date.slice(0, 7)); deleteTxn_(id); }
      } else if (name === 'saveSettings') {
        saveSettings_(cleanSettings_(a[0]));
        from = '0000-00';
      } else if (name === 'importAll') {
        importAll_(a[0]);
        from = '0000-00';
      } else {
        throw new Error('Unknown operation.');
      }
    });
    if (from !== '9999-99') rebuildFrom_(from);
  });
}

function getData_() { return { txns: readTxns_(), settings: readSettings_() }; }

function importAll_(d) {
  if (!d || typeof d !== 'object') throw new Error('Bad import.');
  var txns = (d.txns || []).map(cleanTxn_);
  if (txns.length > 20000) throw new Error('Too many transactions.');
  var sh = dataSheet_();
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, TXN_HEAD.length).clearContent();
  if (txns.length) sh.getRange(2, 1, txns.length, TXN_HEAD.length).setNumberFormat('@').setValues(txns.map(txnRow_));
  saveSettings_(cleanSettings_(d.settings));
}

/* ------------------------------------------------------------------ *
 * Validation
 * ------------------------------------------------------------------ */
function s_(v, n) { return String(v == null ? '' : v).slice(0, n || 200); }

function cleanTxn_(o) {
  if (!o || typeof o !== 'object') throw new Error('Bad transaction.');
  var t = {
    id: s_(o.id, 60), date: s_(o.date, 10), desc: s_(o.desc, 120), cat: s_(o.cat, 60), acct: s_(o.acct, 60),
    type: s_(o.type, 10), amount: Number(o.amount), to: s_(o.to, 60), note: s_(o.note, 300), rid: s_(o.rid, 60), ts: Number(o.ts) || 0
  };
  if (!/^[\w-]{1,60}$/.test(t.id)) throw new Error('Bad id.');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(t.date)) throw new Error('Bad date.');
  if (TYPES.indexOf(t.type) < 0) throw new Error('Bad type.');
  if (!isFinite(t.amount) || t.amount <= 0 || t.amount > 1e12) throw new Error('Bad amount.');
  if (!t.acct) throw new Error('Missing account.');
  if (t.type === 'Transfer' && (!t.to || t.to === t.acct)) throw new Error('Bad transfer.');
  return t;
}

function cleanSettings_(s) {
  s = s || {};
  var accounts = (s.accounts || []).slice(0, 20).map(function (a) {
    if (!/^[\w-]{1,40}$/.test(String(a.id))) throw new Error('Bad account id.');
    return { id: String(a.id), name: s_(a.name, 40) || 'Account', open: Number(a.open) || 0 };
  });
  if (!accounts.length) accounts = [{ id: 'a1', name: 'Bank 1', open: 0 }, { id: 'a2', name: 'Bank 2', open: 0 }, { id: 'a3', name: 'Cash', open: 0 }];
  var cats = s.categories || {};
  var list = function (x) { return (x || []).slice(0, 60).map(function (c) { return s_(c, 40); }).filter(String); };
  var defExp = ['Food', 'Groceries', 'Rent', 'Transport', 'Fuel', 'Bills', 'Shopping', 'Health', 'Entertainment', 'Travel', 'Education', 'Gift', 'Split', 'Other'];
  var defInc = ['Salary', 'Other Income'];
  var exp = list(cats.exp), inc = list(cats.inc);
  if (!exp.length) exp = defExp;
  if (!inc.length) inc = defInc;
  var budgets = {};
  Object.keys(s.budgets || {}).slice(0, 80).forEach(function (k) { var v = Number(s.budgets[k]); if (isFinite(v) && v > 0) budgets[s_(k, 40)] = v; });
  var rec = (s.recurring || []).slice(0, 80).map(function (r) {
    return { id: s_(r.id, 40), desc: s_(r.desc, 120), cat: s_(r.cat, 60), acct: s_(r.acct, 60), type: TYPES.indexOf(r.type) >= 0 ? r.type : 'Expense',
      amount: Number(r.amount) || 0, day: Math.min(31, Math.max(1, Number(r.day) || 1)), start: s_(r.start, 7), skip: (r.skip || []).slice(0, 240).map(function (x) { return s_(x, 7); }) };
  });
  return { accounts: accounts, categories: { exp: exp, inc: inc }, budgets: budgets, recurring: rec, currency: s_(s.currency, 4) || '₹' };
}

/* ------------------------------------------------------------------ *
 * Storage (Data tab = one row per transaction, Settings tab = key/value JSON)
 * ------------------------------------------------------------------ */
function props_() { return PropertiesService.getScriptProperties(); }

function getSS_() {
  var active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) return active;
  var id = props_().getProperty('SS_ID');
  if (id) { try { return SpreadsheetApp.openById(id); } catch (e) {} }
  var ss = SpreadsheetApp.create(APP_NAME + ' Data');
  props_().setProperty('SS_ID', ss.getId());
  return ss;
}

function dataSheet_() {
  var ss = getSS_(), sh = ss.getSheetByName('Data');
  if (!sh) {
    sh = ss.insertSheet('Data');
    sh.getRange(1, 1, sh.getMaxRows(), TXN_HEAD.length).setNumberFormat('@');
    sh.getRange(1, 1, 1, TXN_HEAD.length).setValues([TXN_HEAD]).setFontWeight('bold').setBackground('#e6eefc');
    sh.setFrozenRows(1);
    sh.setTabColor('#94a3a0');
  }
  return sh;
}

function settingsSheet_() {
  var ss = getSS_(), sh = ss.getSheetByName('Settings');
  if (!sh) {
    sh = ss.insertSheet('Settings');
    sh.getRange(1, 1, 1, 2).setValues([['key', 'value (managed by the app)']]).setFontWeight('bold').setBackground('#e6eefc');
    sh.setTabColor('#94a3a0');
  }
  return sh;
}

function txnRow_(t) { return TXN_HEAD.map(function (h) { return t[h] === undefined || t[h] === null ? '' : String(t[h]); }); }

function readTxns_() {
  var sh = dataSheet_();
  if (sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, TXN_HEAD.length).getDisplayValues()
    .filter(function (r) { return r[0] !== ''; })
    .map(function (r) {
      var o = {}; TXN_HEAD.forEach(function (h, i) { o[h] = r[i]; });
      o.amount = parseFloat(o.amount) || 0; o.ts = Number(o.ts) || 0;
      return o;
    });
}

function findTxn_(id) {
  var sh = dataSheet_(), last = sh.getLastRow();
  if (last < 2) return null;
  var rows = sh.getRange(2, 1, last - 1, 2).getDisplayValues();
  for (var i = 0; i < rows.length; i++) { if (rows[i][0] === id) return { row: i + 2, date: rows[i][1] }; }
  return null;
}

function upsertTxn_(t) {
  var sh = dataSheet_(), found = findTxn_(t.id), row = found ? found.row : Math.max(sh.getLastRow(), 1) + 1;
  sh.getRange(row, 1, 1, TXN_HEAD.length).setNumberFormat('@').setValues([txnRow_(t)]);
}
function deleteTxn_(id) { var f = findTxn_(id); if (f) dataSheet_().deleteRow(f.row); }

function readSettings_() {
  var sh = settingsSheet_(), out = {};
  if (sh.getLastRow() >= 2) {
    sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(function (r) {
      try { out[r[0]] = JSON.parse(r[1]); } catch (e) {}
    });
  }
  return cleanSettings_(out);
}

function saveSettings_(s) {
  var sh = settingsSheet_(), keys = ['accounts', 'categories', 'budgets', 'recurring', 'currency'];
  sh.getRange(2, 1, keys.length, 2).setNumberFormat('@').setValues(keys.map(function (k) { return [k, JSON.stringify(s[k])]; }));
}

/* ------------------------------------------------------------------ *
 * Month sheets
 * ------------------------------------------------------------------ */
function sheetName_(ym) { var p = ym.split('-'); return p[0] + ' ' + MON[Number(p[1]) - 1]; }
function sheetNameToYm_(name) {
  var m = /^(\d{4}) (Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)$/.exec(name);
  if (!m) return '';
  var idx = MON.indexOf(m[2]) + 1;
  return m[1] + '-' + (idx < 10 ? '0' + idx : '' + idx);
}
function isMonthSheet_(name) { return /^\d{4} (Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)$/.test(name); }
function min_(a, b) { return a < b ? a : b; }
function parseNum_(v) {
  if (typeof v === 'number') return v;
  var s = String(v == null ? '' : v).replace(/[,₹$€£¥\s]/g, '');
  return s === '' ? NaN : Number(s);
}
function parseType_(v) {
  var s = String(v == null ? '' : v).trim().toLowerCase();
  if (s === 'in' || s === 'income') return 'Income';
  if (s === 'out' || s === 'expense') return 'Expense';
  if (s === 'transfer') return 'Transfer';
  return '';
}
function parseSheetDate_(val, disp, ym) {
  var day = 0;
  if (val instanceof Date && !isNaN(val.getTime())) {
    day = val.getDate();
  } else {
    var s = String(disp == null ? '' : disp).trim();
    if (!s) return '';
    var iso = /^(\d{4})-(\d{1,2})-(\d{1,2})$/.exec(s);
    var m1 = /^[A-Za-z]{3,}\s+(\d{1,2})(?:\D.*)?$/.exec(s);
    var m2 = /^(\d{1,2})\s+[A-Za-z]{3,}(?:\D.*)?$/.exec(s);
    var dmy = /^(\d{1,2})[\/-](\d{1,2})(?:[\/-]\d{2,4})?$/.exec(s);
    var num = /^(\d{1,2})$/.exec(s);
    if (iso) day = Number(iso[3]);
    else if (m1) day = Number(m1[1]);
    else if (m2) day = Number(m2[1]);
    else if (dmy) day = Number(dmy[1]);
    else if (num) day = Number(num[1]);
  }
  if (!day || day < 1 || day > 31) return '';
  return ym + '-' + (day < 10 ? '0' + day : '' + day);
}
function resolveAccountId_(name, set) {
  var q = s_(name, 40).trim();
  if (!q) return '';
  var ql = q.toLowerCase();
  for (var i = 0; i < set.accounts.length; i++) {
    if (set.accounts[i].name.toLowerCase() === ql) return set.accounts[i].id;
  }
  var subMatches = set.accounts.filter(function (a) {
    var an = a.name.toLowerCase(), j = 0;
    if (!an || an[0] !== ql[0]) return false;
    for (var k = 0; k < an.length && j < ql.length; k++) { if (an[k] === ql[j]) j++; }
    return j === ql.length;
  });
  if (subMatches.length === 1) return subMatches[0].id;
  if (set.accounts.length >= 20) return set.accounts[0].id;
  var id = 'a' + Utilities.getUuid().replace(/-/g, '').slice(0, 8);
  set.accounts.push({ id: id, name: q, open: 0 });
  return id;
}
function addCat_(set, type, cat) {
  if (!cat || type === 'Transfer') return false;
  var list = type === 'Income' ? set.categories.inc : set.categories.exp;
  var cl = cat.toLowerCase();
  if (list.some(function (x) { return x.toLowerCase() === cl; })) return false;
  if (list.length < 60) { list.push(cat); return true; }
  return false;
}
function writeAllTxns_(txns) {
  var sh = dataSheet_();
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, TXN_HEAD.length).clearContent();
  if (txns.length) sh.getRange(2, 1, txns.length, TXN_HEAD.length).setNumberFormat('@').setValues(txns.map(txnRow_));
}
function syncMonthSheets_(sheets, isBulk) {
  var set = readSettings_(), existing = readTxns_(), setChanged = false, syncedYms = {}, parsedByYm = {}, minYm = '9999-99';
  sheets.forEach(function (sh) {
    var ym = sheetNameToYm_(sh.getName());
    if (!ym) return;
    syncedYms[ym] = true;
    if (ym < minYm) minYm = ym;
    var hasEarlier = existing.some(function (t) { var tym = t.date.slice(0, 7); return tym < ym && !syncedYms[tym]; });
    var res = parseMonthSheet_(sh, set, hasEarlier, !isBulk);
    if (res.setChanged) setChanged = true;
    parsedByYm[ym] = res.txns;
  });
  if (minYm === '9999-99') return;
  var merged = existing.filter(function (t) { return !syncedYms[t.date.slice(0, 7)]; });
  Object.keys(parsedByYm).sort().forEach(function (ym) { merged = merged.concat(parsedByYm[ym]); });
  merged.sort(function (a, b) { return a.date < b.date ? -1 : a.date > b.date ? 1 : (a.ts - b.ts) || (a.id < b.id ? -1 : 1); });
  writeAllTxns_(merged);
  if (setChanged) saveSettings_(cleanSettings_(set));
  rebuildFrom_(setChanged ? '0000-00' : minYm);
}
function parseMonthSheet_(sh, set, hasEarlierTxns, allowHeaderRename) {
  var ym = sheetNameToYm_(sh.getName()), lastRow = sh.getLastRow(), lastCol = sh.getLastColumn();
  if (lastRow < 2 || lastCol < 6) return { txns: [], setChanged: false };
  var vals = sh.getRange(1, 1, lastRow, lastCol).getValues();
  var disp = sh.getRange(1, 1, lastRow, lastCol).getDisplayValues();
  var setChanged = false, hdrCount = 0;
  for (var c = 6; c < lastCol; c++) { if (s_(disp[0][c], 40).trim()) hdrCount = c - 5; }
  var hasTxns = false;
  for (var r = 1; r < disp.length; r++) {
    if (s_(disp[r][3], 20).trim() && parseType_(disp[r][4]) && parseNum_(vals[r][5]) > 0) { hasTxns = true; break; }
  }
  var canRename = allowHeaderRename || hasTxns;
  var colAcctIds = [], usedIds = {};
  for (var i = 0; i < hdrCount; i++) {
    var hn = s_(disp[0][6 + i], 40).trim(), id = '';
    for (var j = 0; j < set.accounts.length; j++) {
      if (set.accounts[j].name.toLowerCase() === hn.toLowerCase()) { id = set.accounts[j].id; break; }
    }
    if (!id && hn && canRename && i < set.accounts.length && !usedIds[set.accounts[i].id]) {
      set.accounts[i].name = hn; id = set.accounts[i].id; setChanged = true;
    } else if (!id && hn && canRename) {
      id = resolveAccountId_(hn, set); setChanged = true;
    }
    if (id) usedIds[id] = true;
    colAcctIds.push(id);
  }
  var r1b = s_(disp[1][1], 40).trim().toLowerCase();
  var isOpenRow = !s_(disp[1][0], 20).trim() && (!r1b || r1b === 'opening balance') && !s_(disp[1][3], 20).trim() && !s_(disp[1][4], 20).trim();
  if (isOpenRow && !hasEarlierTxns) {
    for (var i = 0; i < colAcctIds.length; i++) {
      var id = colAcctIds[i], rawOpen = disp[1][6 + i];
      if (!id || !String(rawOpen || '').trim()) continue;
      var ov = parseNum_(vals[1][6 + i]);
      if (isFinite(ov)) {
        var r2ov = Math.round(ov * 100) / 100;
        for (var j = 0; j < set.accounts.length; j++) {
          if (set.accounts[j].id === id && Number(set.accounts[j].open) !== r2ov) { set.accounts[j].open = r2ov; setChanged = true; }
        }
      }
    }
  }
  var txns = [], startRow = isOpenRow ? 2 : 1;
  for (var r = startRow; r < vals.length; r++) {
    var colB = s_(disp[r][1], 120).trim().toLowerCase();
    if (!s_(disp[r][0], 20).trim() && (colB === 'closing balance' || colB === 'total income' || colB === 'other income' || colB === 'total expense' || colB === 'opening balance')) continue;
    var isoDate = parseSheetDate_(vals[r][0], disp[r][0], ym);
    if (!isoDate) continue;
    var type = parseType_(disp[r][4]), amount = parseNum_(vals[r][5]), acctText = s_(disp[r][3], 60).trim();
    if (!type || !isFinite(amount) || amount <= 0 || amount > 1e12 || !acctText) continue;
    var prevLen = set.accounts.length, acctId = resolveAccountId_(acctText, set);
    if (set.accounts.length !== prevLen) setChanged = true;
    var desc = s_(disp[r][1], 120).trim(), cat = s_(disp[r][2], 40).trim() || (type === 'Transfer' ? 'Transfer' : type === 'Income' ? 'Other Income' : 'Other'), toId = '';
    if (type === 'Transfer') {
      var tp = desc.split(/\s*(?:→|->)\s*/);
      if (tp.length >= 2) {
        var toName = tp[tp.length - 1].trim();
        prevLen = set.accounts.length;
        toId = resolveAccountId_(toName, set);
        if (set.accounts.length !== prevLen) setChanged = true;
        if (toId && toId !== acctId) desc = tp.slice(0, -1).join(' → ').trim();
      }
      if (!toId || toId === acctId) type = 'Expense';
    }
    if (addCat_(set, type, cat)) setChanged = true;
    txns.push({
      id: 's' + ym.replace('-', '') + '_' + (txns.length + 1) + '_' + Utilities.getUuid().replace(/-/g, '').slice(0, 6),
      date: isoDate, desc: desc, cat: cat, acct: acctId, type: type, amount: Math.round(amount * 100) / 100,
      to: toId, note: '', rid: '', ts: Date.parse(isoDate + 'T00:00:00Z') + txns.length
    });
  }
  return { txns: txns, setChanged: setChanged };
}

/** Recomputes running balances and rewrites every month sheet from `fromYm` onward (all 12 months per year). */
function rebuildFrom_(fromYm) {
  var ss = getSS_(), set = readSettings_(), accts = set.accounts, txns = readTxns_();
  txns.sort(function (a, b) { return a.date < b.date ? -1 : a.date > b.date ? 1 : (a.ts - b.ts) || (a.id < b.id ? -1 : 1); });
  var bal = {}; accts.forEach(function (a) { bal[a.id] = Number(a.open) || 0; });
  var names = {}; accts.forEach(function (a) { names[a.id] = a.name; });

  var curYear = new Date().getFullYear(), minYear = curYear, maxYear = curYear;
  txns.forEach(function (t) {
    var y = Number(t.date.slice(0, 4));
    if (y < minYear) minYear = y;
    if (y > maxYear) maxYear = y;
  });
  var order = [];
  if (maxYear - minYear <= 15) {
    for (var y = minYear; y <= maxYear; y++) {
      for (var mo = 1; mo <= 12; mo++) order.push(y + '-' + (mo < 10 ? '0' + mo : '' + mo));
    }
  } else {
    var yearSet = {}; yearSet[curYear] = true;
    txns.forEach(function (t) { yearSet[Number(t.date.slice(0, 4))] = true; });
    Object.keys(yearSet).map(Number).sort(function (a, b) { return a - b; }).forEach(function (y) {
      for (var mo = 1; mo <= 12; mo++) order.push(y + '-' + (mo < 10 ? '0' + mo : '' + mo));
    });
  }

  var byYm = {};
  txns.forEach(function (t) {
    var ym = t.date.slice(0, 7);
    if (!byYm[ym]) byYm[ym] = [];
    byYm[ym].push(t);
  });

  var months = {}, r2 = function (x) { return Math.round(x * 100) / 100; };
  order.forEach(function (ym) {
    var m = { open: copy_(bal), rows: [], inc: 0, otherInc: 0, exp: 0, close: copy_(bal) };
    (byYm[ym] || []).forEach(function (t) {
      if (t.type === 'Income') {
        bal[t.acct] = r2((bal[t.acct] || 0) + t.amount);
        if (String(t.cat || '').toLowerCase() === 'salary') m.inc = r2(m.inc + t.amount);
        else m.otherInc = r2(m.otherInc + t.amount);
      }
      else if (t.type === 'Expense') { bal[t.acct] = r2((bal[t.acct] || 0) - t.amount); m.exp = r2(m.exp + t.amount); }
      else { bal[t.acct] = r2((bal[t.acct] || 0) - t.amount); bal[t.to] = r2((bal[t.to] || 0) + t.amount); }
      m.rows.push({ t: t, bal: copy_(bal) });
    });
    m.close = copy_(bal);
    months[ym] = m;
  });

  var created = false;
  order.forEach(function (ym) {
    if (ym < fromYm) return;
    var name = sheetName_(ym), sh = ss.getSheetByName(name);
    if (!sh) { sh = ss.insertSheet(name); created = true; }
    writeMonth_(sh, months[ym], accts, names);
  });

  // remove month sheets belonging to years outside the active range
  ss.getSheets().forEach(function (sh) {
    var n = sh.getName();
    if (isMonthSheet_(n) && !order.some(function (ym) { return sheetName_(ym) === n; }) && ss.getSheets().length > 1) ss.deleteSheet(sh);
  });

  if (created) {                                   // keep month tabs in chronological order first
    order.forEach(function (ym, i) {
      var sh = ss.getSheetByName(sheetName_(ym));
      if (sh) { ss.setActiveSheet(sh); ss.moveActiveSheet(i + 1); }
    });
  }
}

function copy_(o) { var c = {}; Object.keys(o).forEach(function (k) { c[k] = o[k]; }); return c; }

function writeMonth_(sh, m, accts, names) {
  var nA = accts.length, cols = 6 + nA, rows = [];
  var head = ['Date', 'Description', 'Category', 'Account', 'Type', 'Amount'].concat(accts.map(function (a) { return a.name; }));
  var blank = function () { var r = []; for (var i = 0; i < cols; i++) r.push(''); return r; };
  var bals = function (b) { return accts.map(function (a) { return Number(b[a.id]) || 0; }); };
  rows.push(head);
  var open = blank(); bals(m.open).forEach(function (v, i) { open[6 + i] = v; }); rows.push(open);
  m.rows.forEach(function (x) {
    var t = x.t, p = t.date.split('-'), r = [];
    var desc = t.desc || (t.type === 'Transfer' ? 'Transfer' : t.cat);
    if (t.type === 'Transfer') desc += ' → ' + (names[t.to] || t.to);
    r.push(new Date(Number(p[0]), Number(p[1]) - 1, Number(p[2])), desc, t.type === 'Transfer' ? 'Transfer' : t.cat, names[t.acct] || t.acct,
      t.type === 'Income' ? 'In' : t.type === 'Expense' ? 'Out' : 'Transfer', t.amount);
    bals(x.bal).forEach(function (v) { r.push(v); });
    rows.push(r);
  });
  rows.push(blank());
  var close = blank(); close[1] = 'Closing balance'; bals(m.close).forEach(function (v, i) { close[6 + i] = v; }); rows.push(close);
  var inc = blank(); inc[1] = 'Total income'; inc[5] = m.inc; rows.push(inc);
  var oinc = blank(); oinc[1] = 'Other income'; oinc[5] = m.otherInc; rows.push(oinc);
  var exp = blank(); exp[1] = 'TOTAL EXPENSE'; exp[5] = m.exp; rows.push(exp);

  sh.clear();
  sh.getRange(1, 1, rows.length, cols).setValues(rows);
  sh.setFrozenRows(1);
  sh.getRange(1, 1, 1, cols).setFontWeight('bold').setFontColor('#ffffff').setBackground('#1d4ed8');
  var n = rows.length;
  sh.getRange(2, 1, n - 1, 1).setNumberFormat('mmm d');
  sh.getRange(2, 6, n - 1, 1 + nA).setNumberFormat('#,##0.00');
  sh.getRange(2, 1, 1, cols).setFontStyle('italic').setBackground('#e6eefc');
  sh.getRange(n - 3, 1, 1, cols).setFontWeight('bold').setBackground('#e6eefc');          // closing
  sh.getRange(n - 2, 1, 1, cols).setFontWeight('bold').setFontColor('#2f9e6a');            // total income (Salary)
  sh.getRange(n - 1, 1, 1, cols).setFontWeight('bold').setFontColor('#475569');            // other income
  sh.getRange(n, 1, 1, cols).setFontWeight('bold').setFontColor('#c62828').setBackground('#fde8e8'); // total expense
  // colour the Type/Amount cells of each transaction
  if (m.rows.length) {
    var colors = m.rows.map(function (x) {
      var c = x.t.type === 'Income' ? '#2f9e6a' : x.t.type === 'Expense' ? '#c62828' : '#d97706';
      return [c, c];
    });
    sh.getRange(3, 5, m.rows.length, 2).setFontColors(colors);
  }
  sh.setColumnWidth(1, 95); sh.setColumnWidth(2, 230); sh.setColumnWidth(3, 120); sh.setColumnWidth(4, 110); sh.setColumnWidth(5, 100);
  sh.setColumnWidths(6, 1 + nA, 110);
}

/* ------------------------------------------------------------------ *
 * Helpers
 * ------------------------------------------------------------------ */
function auth_(token) {                       // constant-time token comparison
  var saved = props_().getProperty('SYNC_TOKEN');
  if (!saved || typeof token !== 'string' || token.length !== saved.length) return false;
  var diff = 0;
  for (var i = 0; i < saved.length; i++) diff |= saved.charCodeAt(i) ^ token.charCodeAt(i);
  return diff === 0;
}

function respond_(obj, callback) {
  var json = JSON.stringify(obj);
  if (callback && /^[A-Za-z_$][\w$]*$/.test(callback)) {
    return ContentService.createTextOutput(callback + '(' + json + ')').setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(json).setMimeType(ContentService.MimeType.JSON);
}

function withLock_(fn) {
  var lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try { fn(); } finally { lock.releaseLock(); }
}
