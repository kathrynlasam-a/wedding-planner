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
  if (req && (req.action === 'invite' || req.action === 'lookup' || req.action === 'rsvp' || req.action === 'photo')) return guestAction(req);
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
      clearInviteCache();
      return out({ok: true, rev: bump()});
    }
    return out({ok: false, error: 'unknown action'});
  } finally { lock.releaseLock(); }
}

// Edits typed straight into the Sheet bump the revision so the page picks them up.
function onEdit(e) {
  if (e && e.range && e.range.getSheet().getName() === '_meta') return;
  clearInviteCache();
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
function cleanRsvp(r, seats) {
  r = r || {};
  const attending = r.attending === 'yes' ? 'Yes' : r.attending === 'no' ? 'No' : '';
  let guests = parseInt(r.guests, 10);
  if (!(guests >= 1 && guests <= (seats || 1))) guests = Math.min(Math.max(guests || 1, 1), seats || 1);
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
// The invitation's text is kept for a few minutes so guests' pages answer quickly;
// editing the Sheet or saving from the planner clears it straight away.
function inviteCached() {
  const c = CacheService.getScriptCache(), hit = c.get('invite');
  if (hit) { try { return JSON.parse(hit); } catch (e) {} }
  const v = readInvite();
  try { c.put('invite', JSON.stringify(v), 300); } catch (e) {}
  return v;
}
function clearInviteCache() { try { CacheService.getScriptCache().remove('invite'); } catch (e) {} }
function readInvite() {
  const out = {};
  inviteSheet().getDataRange().getValues().slice(1).forEach(r => {
    if (r[0] !== '' && r[1] !== '') out[String(r[0])] = String(r[1]);
  });
  // The wedding date always follows the planner's Settings, so the two never disagree.
  const st = readSettings();
  const planned = longDate(st.date);
  if (planned) out.date = planned;
  // The entourage comes from the planner's Entourage tab (names of the people in each role).
  if (Array.isArray(st.entourage) && st.entourage.length) out.entourage = JSON.stringify(st.entourage);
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
  // changing a reply: names, dietary needs and the message they left blank keep what they sent before
  if (target <= last) {
    const prev = sh.getRange(target, 1, 1, row.length).getValues()[0];
    if (!row[4] && c.attending === 'Yes') row[4] = String(prev[4] || '');
    if (!row[5] && c.attending === 'Yes') row[5] = String(prev[5] || '');
    if (!row[6]) row[6] = String(prev[6] || '');
  }
  const r = sh.getRange(target, 1, 1, row.length);
  r.setNumberFormat('@');
  r.setValues([row]);
  return target > last ? 'new' : 'updated';
}
// A personal invitation link carries the guest's code (kirei-7k2qhx); it works in place of the passphrase.
function guestByCode(code) {
  code = String(code || '').trim().toLowerCase();
  if (!/^[a-z0-9-]{6,40}$/.test(code)) return null;
  const docs = readTable(TABS.guests);
  for (const id in docs) {
    const g = docs[id];
    if (g && g.name && String(g.code || '').toLowerCase() === code) return {id: id, name: String(g.name), seats: guestSeats(g), table: clip(g.table, 40), seat: parseInt(g.seat, 10) || 0, rsvp: String(g.rsvp || '')};
  }
  return null;
}
// What a guest sees about their own invitation. Their table and seat only show once the couple types yes
// in the Invite tab's showSeats row, and only to guests who have accepted.
function seatsOpen(inv) { return /^(yes|on|open|true)$/i.test(String((inv || inviteCached()).showSeats || '').trim()); }
function guestInfo(f, inv) {
  const show = seatsOpen(inv) && f.rsvp === 'yes';
  return {id: f.id, name: f.name, seats: f.seats, table: show ? f.table : '', seat: show && f.table ? f.seat || 0 : 0, reply: findReply(f)};
}
function guestAction(req) {
  const me = req.code ? guestByCode(req.code) : null;
  if (!me && !samePass(req.passphrase, PASSPHRASE)) return out({ok: false, error: req.code && !req.passphrase ? 'code' : 'passphrase'});
  if (req.action === 'photo') return savePhoto(req.photo || {});
  // reading needs no lock, so guests never wait behind each other or the planner
  if (req.action === 'invite') {
    const inv = inviteCached();
    return out(me ? {ok: true, invite: inv, guest: guestInfo(me, inv)} : {ok: true, invite: inv});
  }
  if (req.action === 'lookup') {
    const f = findGuest(req.name);
    if (f.error) return out({ok: false, error: f.error, code: f.code});
    return out({ok: true, guest: guestInfo(f)});
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    // An RSVP must name an invitation from the guest list, and can't use more seats than it has.
    const docs = readTable(TABS.guests), g = docs[String((req.rsvp || {}).id || '')];
    if (!g || !g.name) return out({ok: false, error: 'Please find your invitation first.', code: 'lookup'});
    const seats = guestSeats(g);
    const c = cleanRsvp(req.rsvp, seats);
    c.name = clip(g.name, 120);
    if (!c.attending) return out({ok: false, error: 'Please choose whether you can come.'});
    const status = saveRsvp(c);
    markGuest(String(req.rsvp.id), c.attending === 'Yes' ? 'yes' : 'no');
    // once they accept, they can see their table and seat straight away
    const show = c.attending === 'Yes' && seatsOpen();
    return out({ok: true, status: status, seats: seats, table: show ? clip(g.table, 40) : '', seat: show && g.table ? parseInt(g.seat, 10) || 0 : 0});
  } finally { lock.releaseLock(); }
}

// Finding a guest by name: every word they type must be in one guest-list entry.
// Short words and titles are ignored, and at least two words are needed, so the
// list can't be browsed one letter at a time. Only the matching entry comes back.
const NAME_SKIP = ['and', 'mr', 'mrs', 'ms', 'miss', 'dr', 'jr', 'sr', 'the', 'family', 'fam', 'of'];
function nameWords(s) {
  return String(s || '').toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '')
    .replace(/[^a-z0-9]+/g, ' ').trim().split(' ').filter(w => w.length > 1 && NAME_SKIP.indexOf(w) < 0);
}
function guestSeats(g) { const n = parseInt(g.party, 10); return n >= 1 && n <= 20 ? n : 1; }
function findGuest(typed) {
  const want = nameWords(typed);
  if (want.length < 2) return {error: 'Please type your first and last name.', code: 'short'};
  const docs = readTable(TABS.guests), hits = [];
  Object.keys(docs).forEach(id => {
    const g = docs[id]; if (!g || !g.name) return;
    const have = nameWords(g.name);
    if (want.every(w => have.indexOf(w) >= 0)) hits.push({id: id, name: String(g.name), seats: guestSeats(g), table: clip(g.table, 40), seat: parseInt(g.seat, 10) || 0, rsvp: String(g.rsvp || '')});
  });
  if (hits.length === 1) return hits[0];
  if (hits.length > 1) {
    const exact = hits.filter(h => nameWords(h.name).join(' ') === want.join(' '));
    if (exact.length === 1) return exact[0];
    return {error: 'More than one invitation matches that name. Please type your full name as it appears on your invitation.', code: 'many'};
  }
  return {error: 'We couldn\u2019t find that name on our guest list. Please type it as it appears on your invitation, or message us.', code: 'notfound'};
}
// A guest's earlier reply, so the invitation can show it: whether they're coming, how many, when, and the
// names of the people they're bringing (so their seats can be shown). Their dietary needs and message are never sent back.
function findReply(g) {
  const sh = ss().getSheetByName('RSVPs');
  if (sh && sh.getLastRow() > 1) {
    const v = sh.getRange(2, 1, sh.getLastRow() - 1, 5).getValues(), name = String(g.name).trim().toLowerCase();
    for (let i = v.length - 1; i >= 0; i--) {
      if (String(v[i][1]).trim().toLowerCase() !== name) continue;
      const yes = String(v[i][2]) === 'Yes';
      const own = nameWords(g.name).join(' ');
      const others = yes ? String(v[i][4] || '').split(/\n+/).map(x => clip(x, 80)).filter(x => x && nameWords(x).join(' ') !== own).slice(0, 19) : [];
      return {attending: yes ? 'yes' : 'no', guests: yes ? (parseInt(v[i][3], 10) || 1) : 0, date: String(v[i][0]).slice(0, 10), with: others};
    }
  }
  // marked in the planner without an RSVP from the invitation
  if (g.rsvp === 'yes' || g.rsvp === 'no') return {attending: g.rsvp, guests: 0, date: ''};
  return null;
}
// Photos from guests go into one Drive folder that only the couple can see.
function photoFolder() {
  const props = PropertiesService.getScriptProperties(), id = props.getProperty('PHOTO_FOLDER');
  if (id) { try { const f = DriveApp.getFolderById(id); if (!f.isTrashed()) return f; } catch (e) {} }
  const f = DriveApp.createFolder((readSettings().names || 'Our wedding') + ' - photos from guests');
  props.setProperty('PHOTO_FOLDER', f.getId());
  return f;
}
// Run this once from the editor (Run > setupPhotos) to let the script save photos to your Drive.
function setupPhotos() { Logger.log('Guest photos go to: ' + photoFolder().getUrl()); }
const PHOTO_TYPES = {'image/jpeg': 'jpg', 'image/png': 'png', 'image/webp': 'webp', 'image/gif': 'gif', 'image/heic': 'heic', 'image/heif': 'heif'};
function savePhoto(p) {
  const name = clip(p.name, 80).replace(/[\\/:*?"<>|]+/g, ' ').replace(/\s+/g, ' ').trim();
  if (!name) return out({ok: false, error: 'Please type your name.'});
  const type = String(p.type || '').toLowerCase(), ext = PHOTO_TYPES[type];
  if (!ext) return out({ok: false, error: 'Only photos can be shared here.'});
  let bytes;
  try { bytes = Utilities.base64Decode(String(p.data || '')); } catch (e) { return out({ok: false, error: 'That photo couldn\u2019t be read.'}); }
  if (!bytes.length) return out({ok: false, error: 'That photo couldn\u2019t be read.'});
  if (bytes.length > 20 * 1024 * 1024) return out({ok: false, error: 'That photo is too large to send.'});
  const stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH.mm.ss');
  const file = photoFolder().createFile(Utilities.newBlob(bytes, type, stamp + ' ' + name + '.' + ext));
  file.setDescription('Shared by ' + name);
  return out({ok: true});
}

// Record the reply on the guest list, so the planner shows it.
function markGuest(id, rsvp) {
  const sh = ss().getSheetByName(TABS.guests);
  if (!sh || sh.getLastRow() < 2) return;
  const v = sh.getDataRange().getValues(), col = v[0].map(String).indexOf('rsvp');
  if (col < 0) return;
  for (let i = 1; i < v.length; i++) {
    if (String(v[i][0]) === id) { sh.getRange(i + 1, col + 1).setNumberFormat('@').setValue(rsvp); bump(); return; }
  }
}
