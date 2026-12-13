/**
 * Wedding planner <-> Google Sheet sync.
 * Paste into Extensions > Apps Script of the Sheet you want to use, set TOKEN,
 * then Deploy > New deployment > Web app (Execute as: Me, Who has access: Anyone).
 * Anyone can reach the URL, but every request must carry TOKEN, so keep both private.
 * Last write wins: whichever side saved most recently becomes the shared copy.
 */
const TOKEN = 'CHANGE-ME-TO-A-LONG-RANDOM-STRING';
const TABS = {settings: 'Settings', items: 'Checklist', suppliers: 'Suppliers', roles: 'Roles', guests: 'Guests'};

function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function ss() { return SpreadsheetApp.getActiveSpreadsheet(); }
function sheet(name) { return ss().getSheetByName(name) || ss().insertSheet(name); }
function getRev() {
  const v = sheet('_meta').getRange('A1').getValue();
  return v ? String(v) : '0';
}
function bump() {
  const rev = String(Date.now());
  const m = sheet('_meta');
  m.getRange('A1').setNumberFormat('@').setValue(rev);
  m.hideSheet();
  return rev;
}

// A cell holds plain text when the value is a string, otherwise JSON. A string that
// itself looks like JSON (such as "123") is quoted so it reads back unchanged.
function enc(v) {
  if (typeof v === 'string') {
    try { JSON.parse(v); return JSON.stringify(v); } catch (e) { return v; }
  }
  return JSON.stringify(v);
}
function dec(c) {
  if (c instanceof Date) return Utilities.formatDate(c, 'UTC', "yyyy-MM-dd'T'HH:mm:ss'Z'");
  if (typeof c !== 'string') return c;
  try { return JSON.parse(c); } catch (e) { return c; }
}

function writeTable(name, docs) {
  const sh = sheet(name);
  sh.clear();
  const ids = Object.keys(docs || {});
  const keys = [];
  ids.forEach(id => Object.keys(docs[id] || {}).forEach(k => { if (keys.indexOf(k) < 0) keys.push(k); }));
  const header = ['id'].concat(keys);
  const rows = ids.map(id => [id].concat(keys.map(k => (k in docs[id]) ? enc(docs[id][k]) : '')));
  const all = [header].concat(rows);
  const r = sh.getRange(1, 1, all.length, header.length);
  r.setNumberFormat('@');
  r.setValues(all);
  sh.getRange(1, 1, 1, header.length).setFontWeight('bold');
  sh.setFrozenRows(1);
}
function readTable(name) {
  const sh = ss().getSheetByName(name), docs = {};
  if (!sh || sh.getLastRow() < 2) return docs;
  const v = sh.getDataRange().getValues(), header = v[0].map(String);
  for (let i = 1; i < v.length; i++) {
    const id = String(v[i][0]).trim();
    if (!id) continue;
    const d = {};
    for (let c = 1; c < header.length; c++) {
      if (v[i][c] === '' || !header[c]) continue;
      d[header[c]] = dec(v[i][c]);
    }
    docs[id] = d;
  }
  return docs;
}
function writeSettings(s) {
  const sh = sheet(TABS.settings);
  sh.clear();
  const rows = [['setting', 'value']].concat(Object.keys(s || {}).map(k => [k, enc(s[k])]));
  const r = sh.getRange(1, 1, rows.length, 2);
  r.setNumberFormat('@');
  r.setValues(rows);
  sh.getRange(1, 1, 1, 2).setFontWeight('bold');
  sh.setFrozenRows(1);
}
function readSettings() {
  const sh = ss().getSheetByName(TABS.settings), s = {};
  if (!sh || sh.getLastRow() < 2) return s;
  sh.getDataRange().getValues().slice(1).forEach(r => { if (r[0] !== '' && r[1] !== '') s[String(r[0])] = dec(r[1]); });
  return s;
}

function doPost(e) {
  let req;
  try { req = JSON.parse(e.postData.contents); } catch (err) { return out({ok: false, error: 'bad request'}); }
  if (!req || req.token !== TOKEN) return out({ok: false, error: 'unauthorized'});
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (req.action === 'rev') return out({ok: true, rev: getRev()});
    if (req.action === 'pull') {
      return out({ok: true, rev: getRev(), data: {
        settings: readSettings(), items: readTable(TABS.items), suppliers: readTable(TABS.suppliers),
        roles: readTable(TABS.roles), guests: readTable(TABS.guests)}});
    }
    if (req.action === 'push' && req.data) {
      writeSettings(req.data.settings);
      ['items', 'suppliers', 'roles', 'guests'].forEach(k => writeTable(TABS[k], req.data[k]));
      return out({ok: true, rev: bump()});
    }
    return out({ok: false, error: 'unknown action'});
  } finally { lock.releaseLock(); }
}

// Edits typed straight into the Sheet bump the revision so the page picks them up.
function onEdit(e) {
  if (e && e.range && e.range.getSheet().getName() === '_meta') return;
  bump();
}
