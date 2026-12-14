/**
 * Wedding planner <-> Google Sheet sync.
 * Paste into Extensions > Apps Script of the Sheet you want to use, set TOKEN,
 * then Deploy > New deployment > Web app (Execute as: Me, Who has access: Anyone).
 * Anyone can reach the URL, but every request must carry TOKEN, so keep both private.
 * Last write wins: whichever side saved most recently becomes the shared copy.
 */
const TOKEN = 'CHANGE-ME-TO-A-LONG-RANDOM-STRING';
// Guests type this on the invitation page. Share it only with the people you invite.
const PASSPHRASE = 'CHANGE-ME-GUEST-PASSPHRASE';
const TABS = {settings: 'Settings', items: 'Checklist', suppliers: 'Suppliers', roles: 'Roles', guests: 'Guests', extras: 'Day of'};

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
  if (req && (req.action === 'invite' || req.action === 'rsvp')) return guestAction(req);
  if (!req || req.token !== TOKEN) return out({ok: false, error: 'unauthorized'});
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (req.action === 'rev') return out({ok: true, rev: getRev()});
    if (req.action === 'pull') {
      return out({ok: true, rev: getRev(), data: {
        settings: readSettings(), items: readTable(TABS.items), suppliers: readTable(TABS.suppliers),
        roles: readTable(TABS.roles), guests: readTable(TABS.guests), extras: readTable(TABS.extras)}});
    }
    if (req.action === 'push' && req.data) {
      writeSettings(req.data.settings);
      ['items', 'suppliers', 'roles', 'guests'].forEach(k => writeTable(TABS[k], req.data[k]));
      if (req.data.extras) writeTable(TABS.extras, req.data.extras);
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


/* ---------------- Guest invitation and RSVP ---------------- */
const INVITE_DEFAULTS = [
  ['names', 'Mark & Kathryn'],
  ['headline', 'You are invited to our wedding'],
  ['date', ''],  // leave blank: the invitation uses the wedding date from the planner
  ['time', ''],
  ['ceremonyVenue', 'To be announced'],
  ['ceremonyAddress', ''],
  ['receptionVenue', ''],
  ['receptionAddress', ''],
  ['schedule', ''],
  ['dressCode', ''],
  ['note', ''],
  ['rsvpBy', ''],
  ['mapUrl', ''],
  ['contact', '']
];
const RSVP_HEADER = ['Received', 'Name', 'Attending', 'Guests', 'Who is coming', 'Dietary needs', 'Message'];

function samePass(a, b) {
  a = String(a || '').trim().toLowerCase();
  b = String(b || '').trim().toLowerCase();
  if (!b || a.length !== b.length) return false;
  let d = 0;
  for (let i = 0; i < a.length; i++) d |= a.charCodeAt(i) ^ b.charCodeAt(i);
  return d === 0;
}
function clip(v, n) { return String(v == null ? '' : v).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '').trim().slice(0, n); }
function cleanRsvp(r) {
  r = r || {};
  const attending = r.attending === 'yes' ? 'Yes' : r.attending === 'no' ? 'No' : '';
  let guests = parseInt(r.guests, 10);
  if (!(guests >= 1 && guests <= 20)) guests = 1;
  if (attending !== 'Yes') guests = 0;
  return {name: clip(r.name, 120), attending: attending, guests: guests,
    who: clip(r.who, 400), diet: clip(r.diet, 300), message: clip(r.message, 1000)};
}
function inviteSheet() {
  let sh = ss().getSheetByName('Invite');
  if (!sh) {
    sh = ss().insertSheet('Invite');
    const rows = [['setting', 'value (edit these; the invitation page shows them after the passphrase)']].concat(INVITE_DEFAULTS);
    const r = sh.getRange(1, 1, rows.length, 2);
    r.setNumberFormat('@');
    r.setValues(rows);
    sh.getRange(1, 1, 1, 2).setFontWeight('bold');
    sh.setColumnWidth(2, 480);
  }
  return sh;
}
// "2027-07-12" -> "Monday, July 12, 2027" (no time zone shifting).
function longDate(iso) {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(iso || ''));
  if (!m) return '';
  const d = new Date(Date.UTC(+m[1], +m[2] - 1, +m[3]));
  if (d.getUTCMonth() !== +m[2] - 1) return '';
  return Utilities.formatDate(d, 'GMT', 'EEEE, MMMM d, yyyy');
}
function readInvite() {
  const out = {};
  inviteSheet().getDataRange().getValues().slice(1).forEach(r => {
    if (r[0] !== '' && r[1] !== '') out[String(r[0])] = String(r[1]);
  });
  // The wedding date always follows the planner's Settings, so the two never disagree.
  const planned = longDate(readSettings().date);
  if (planned) out.date = planned;
  return out;
}
function saveRsvp(c) {
  let sh = ss().getSheetByName('RSVPs');
  if (!sh) {
    sh = ss().insertSheet('RSVPs');
    sh.getRange(1, 1, 1, RSVP_HEADER.length).setValues([RSVP_HEADER]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  const row = [new Date().toISOString(), c.name, c.attending, c.guests, c.who, c.diet, c.message];
  let target = 0;
  const last = sh.getLastRow();
  if (last > 1) {
    const names = sh.getRange(2, 2, last - 1, 1).getValues();
    for (let i = names.length - 1; i >= 0; i--) {
      if (String(names[i][0]).trim().toLowerCase() === c.name.toLowerCase()) { target = i + 2; break; }
    }
  }
  if (!target) target = last + 1;
  const r = sh.getRange(target, 1, 1, row.length);
  r.setNumberFormat('@');
  r.setValues([row]);
  return target > last ? 'new' : 'updated';
}
function guestAction(req) {
  if (!samePass(req.passphrase, PASSPHRASE)) return out({ok: false, error: 'passphrase'});
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (req.action === 'invite') return out({ok: true, invite: readInvite()});
    const c = cleanRsvp(req.rsvp);
    if (!c.name) return out({ok: false, error: 'Please enter your name.'});
    if (!c.attending) return out({ok: false, error: 'Please choose whether you can come.'});
    return out({ok: true, status: saveRsvp(c)});
  } finally { lock.releaseLock(); }
}
