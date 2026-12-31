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
const TABS = {settings: 'Settings', items: 'Checklist', suppliers: 'Suppliers', roles: 'Roles', guests: 'Guests', extras: 'Day of', expenses: 'Expenses'};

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
  if (req && (req.action === 'invite' || req.action === 'lookup' || req.action === 'rsvp' || req.action === 'photo' || req.action === 'mail')) return guestAction(req);
  if (!req || req.token !== TOKEN) return out({ok: false, error: 'unauthorized'});
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (req.action === 'rev') return out({ok: true, rev: getRev()});
    if (req.action === 'pull') {
      return out({ok: true, rev: getRev(), data: {
        settings: readSettings(), items: readTable(TABS.items), suppliers: readTable(TABS.suppliers),
        roles: readTable(TABS.roles), guests: readTable(TABS.guests), extras: readTable(TABS.extras), expenses: readTable(TABS.expenses)}});
    }
    if (req.action === 'push' && req.data) {
      writeSettings(req.data.settings);
      ['items', 'suppliers', 'roles', 'guests'].forEach(k => writeTable(TABS[k], req.data[k]));
      if (req.data.extras) writeTable(TABS.extras, req.data.extras);
      // the Expenses tab: only planners that know about expenses send it, so older copies never wipe it
      if (req.data.expenses) writeTable(TABS.expenses, req.data.expenses);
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
const RSVP_HEADER = ['Received', 'Name', 'Attending', 'Guests', 'Who is coming', 'Dietary needs', 'Message', 'Email'];
// Where the invitation lives, for links in emails.
const SITE_URL = 'https://markandkathryn.com/';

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
  const email = clip(r.email, 120).toLowerCase();
  return {name: clip(r.name, 120), attending: attending, guests: guests,
    who: clip(r.who, 400), diet: clip(r.diet, 300), message: clip(r.message, 1000),
    email: /^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(email) ? email : ''};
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
// The invitation's text is kept for an hour so guests' pages answer quickly;
// editing the Sheet or saving from the planner clears it straight away.
// The saved copy also remembers the revision in _meta!A1, so a change made outside the Sheet's
// own editor (another app writing to it) only needs that cell bumped to show up at once.
function inviteCached() {
  const c = CacheService.getScriptCache(), hit = c.get('invite'), rev = getRev();
  if (hit) { try { const h = JSON.parse(hit); if (h && h.rev === rev && h.v) return h.v; } catch (e) {} }
  const v = readInvite();
  try { c.put('invite', JSON.stringify({rev: rev, v: v}), 3600); } catch (e) {}
  return v;
}
function clearInviteCache() { try { CacheService.getScriptCache().removeAll(['invite', 'guests', 'replies']); } catch (e) {} }
// The guest list and the replies are kept for a few minutes too, so finding a name is quick.
function cachedJson(key, make) {
  const c = CacheService.getScriptCache(), hit = c.get(key);
  if (hit) { try { return JSON.parse(hit); } catch (e) {} }
  const v = make();
  try { const t = JSON.stringify(v); if (t.length < 95000) c.put(key, t, 3600); } catch (e) {}
  return v;
}
function guestDocs() { return cachedJson('guests', () => readTable(TABS.guests)); }
function clearGuestCache() { try { CacheService.getScriptCache().removeAll(['guests', 'replies']); } catch (e) {} }
// the newest reply for each name on the RSVPs tab
function replyMap() {
  return cachedJson('replies', () => {
    const sh = ss().getSheetByName('RSVPs'), map = {};
    // dietary needs (the last value) are only for the reply emails; guests never get them back
    if (sh && sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 6).getValues().forEach(r => {
      const k = String(r[1]).trim().toLowerCase(); if (k) map[k] = [String(r[0]).slice(0, 10), String(r[2]), String(r[3]), String(r[4] || ''), String(r[5] || '')];
    });
    return map;
  });
}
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
  if (sh.getLastColumn() < RSVP_HEADER.length) sh.getRange(1, 1, 1, RSVP_HEADER.length).setValues([RSVP_HEADER]).setFontWeight('bold');
  const row = [new Date().toISOString(), c.name, c.attending, c.guests, c.who, c.diet, c.message, c.email];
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
    if (!row[7]) row[7] = String(prev[7] || '');
  }
  const r = sh.getRange(target, 1, 1, row.length);
  r.setNumberFormat('@');
  r.setValues([row]);
  clearGuestCache();
  return target > last ? 'new' : 'updated';
}
// A personal invitation link carries the guest's code (kirei-7k2qhx); it works in place of the passphrase.
function guestByCode(code) {
  code = String(code || '').trim().toLowerCase();
  if (!/^[a-z0-9-]{6,40}$/.test(code)) return null;
  const docs = guestDocs();
  for (const id in docs) {
    const g = docs[id];
    if (g && g.name && String(g.list || '') !== 'B' && String(g.code || '').toLowerCase() === code) return {id: id, name: String(g.name), seats: guestSeats(g), table: clip(g.table, 40), seat: parseInt(g.seat, 10) || 0, rsvp: String(g.rsvp || ''), email: String(g.email || '')};
  }
  return null;
}
// What a guest sees about their own invitation. Their table and seat only show once the couple types yes
// in the Invite tab's showSeats row, and only to guests who have accepted.
function seatsOpen(inv) { return /^(yes|on|open|true)$/i.test(String((inv || inviteCached()).showSeats || '').trim()); }
function guestInfo(f, inv) {
  const show = seatsOpen(inv) && f.rsvp === 'yes';
  return {id: f.id, name: f.name, seats: f.seats, table: show ? f.table : '', seat: show && f.table ? f.seat || 0 : 0, reply: findReply(f), emailHint: maskEmail(f.email)};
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
  // Guests find their invitation only by its own code (from their personal link or printed invitation),
  // never by a name, so nobody can open or answer someone else's invitation.
  if (req.action === 'lookup') {
    if (!me) return out({ok: false, error: 'Please type the invitation code from your invitation, or open your personal link.', code: 'lookup'});
    return out({ok: true, guest: guestInfo(me)});
  }
  // The reply email goes out in its own request, right after the guest sees their thank-you, so they never wait
  // for it. mailDetails keeps a log, so sending the same reply again sends nothing; a changed reply gets a new email.
  if (req.action === 'mail') {
    if (!me) return out({ok: false, error: 'lookup', code: 'lookup'});
    const g = readTable(TABS.guests)[me.id], r = g && replyMap()[String(g.name).trim().toLowerCase()];
    if (!g || !g.email || !r) return out({ok: true, sent: false});
    const yes = r[1] === 'Yes';
    const c = {attending: yes ? 'Yes' : 'No', guests: yes ? (parseInt(r[2], 10) || 1) : 0, who: yes ? (r[3] || String(g.name)) : '', diet: yes ? (r[4] || '') : ''};
    let sent = false;
    try { sent = !!mailDetails(Object.assign({id: me.id}, g), c); } catch (e) { return out({ok: false}); }
    return out({ok: true, sent: sent});
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    // An RSVP must come with that invitation's own code, and can't use more seats than it has.
    if (!me || String((req.rsvp || {}).id || '') !== me.id) return out({ok: false, error: 'Please find your invitation with the invitation code first.', code: 'lookup'});
    // the invitation code was already checked (and B-list guests left out) when finding the guest above
    const g = me;
    if (!g || !g.name) return out({ok: false, error: 'Please find your invitation with the invitation code first.', code: 'lookup'});
    const seats = g.seats;
    const c = cleanRsvp(req.rsvp, seats);
    c.name = clip(g.name, 120);
    if (!c.attending) return out({ok: false, error: 'Please choose whether you can come.'});
    if (c.attending === 'Yes' && !c.email && !String(g.email || '')) return out({ok: false, error: 'Please type your email so we can send you the details.'});
    // Read everything first, then write everything together: a read in between makes Google save the sheet first, which is slow.
    const show = c.attending === 'Yes' && seatsOpen();   // once they accept, they can see their table and seat straight away
    // the reply, how many are actually coming (so the planner frees seats they won't use) and their email
    const fields = {rsvp: c.attending === 'Yes' ? 'yes' : 'no', coming: c.attending === 'Yes' ? c.guests : 0};
    if (c.email) fields.email = c.email;
    const writeGuest = guestWriter(me.id, fields);
    const status = saveRsvp(c);
    writeGuest();
    const mailTo = c.email || String(g.email || '');
    return out({ok: true, status: status, seats: seats, mail: !!mailTo, table: show ? clip(g.table, 40) : '', seat: show && g.table ? parseInt(g.seat, 10) || 0 : 0});
  } finally { lock.releaseLock(); }
}

// Names compared word by word (accents, titles and short words ignored), for matching replies to guests.
const NAME_SKIP = ['and', 'mr', 'mrs', 'ms', 'miss', 'dr', 'jr', 'sr', 'the', 'family', 'fam', 'of'];
function nameWords(s) {
  return String(s || '').toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '')
    .replace(/[^a-z0-9]+/g, ' ').trim().split(' ').filter(w => w.length > 1 && NAME_SKIP.indexOf(w) < 0);
}
function guestSeats(g) { const n = parseInt(g.party, 10); return n >= 1 && n <= 20 ? n : 1; }
// A guest's earlier reply, so the invitation can show it: whether they're coming, how many, when, and the
// names of the people they're bringing (so their seats can be shown). Their dietary needs and message are never sent back.
function findReply(g) {
  const r = replyMap()[String(g.name).trim().toLowerCase()];
  if (r) {
    const yes = r[1] === 'Yes', own = nameWords(g.name).join(' ');
    const others = yes ? r[3].split(/\n+/).map(x => clip(x, 80)).filter(x => x && nameWords(x).join(' ') !== own).slice(0, 19) : [];
    return {attending: yes ? 'yes' : 'no', guests: yes ? (parseInt(r[2], 10) || 1) : 0, date: r[0], with: others};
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

// Several fields of one guest, with a single read of the guest list (adding any new column), so the planner shows them.
// guestWriter reads now and returns a function that writes later, so a reply can do all its reading before any writing.
function guestWriter(id, fields) {
  const sh = ss().getSheetByName(TABS.guests);
  if (!sh || sh.getLastRow() < 2) return () => {};
  const v = sh.getDataRange().getValues(), head = v[0].map(String), keys = Object.keys(fields);
  let row = 0;
  for (let i = 1; i < v.length; i++) if (String(v[i][0]) === id) { row = i + 1; break; }
  if (!row) return () => {};
  return () => {
    keys.forEach(k => { if (head.indexOf(k) < 0) { head.push(k); sh.getRange(1, head.length).setValue(k).setFontWeight('bold'); } });
    const cells = keys.map(k => sh.getRange(row, head.indexOf(k) + 1));
    sh.getRangeList(cells.map(c => c.getA1Notation())).setNumberFormat('@');
    cells.forEach((c, j) => c.setValue(fields[keys[j]]));
    clearGuestCache(); bump();
  };
}
function updateGuest(id, fields) { guestWriter(id, fields)(); }
// Write one field of a guest on the guest list (adding the column if it's new), so the planner shows it.
function setGuestField(id, key, value) {
  const sh = ss().getSheetByName(TABS.guests);
  if (!sh || sh.getLastRow() < 2) return;
  const v = sh.getDataRange().getValues();
  let col = v[0].map(String).indexOf(key);
  if (col < 0) { col = v[0].length; sh.getRange(1, col + 1).setValue(key).setFontWeight('bold'); }
  for (let i = 1; i < v.length; i++) {
    if (String(v[i][0]) === id) { sh.getRange(i + 1, col + 1).setNumberFormat('@').setValue(value); clearGuestCache(); bump(); return; }
  }
}
function maskEmail(e) {
  const m = /^([^@]+)@(.+)$/.exec(String(e || ''));
  return m ? m[1].slice(0, 1) + '\u2022\u2022\u2022@' + m[2] : '';
}

/* ---------------- Emails to guests ----------------
 * Sent from the Gmail account that owns this script:
 *  - the invitation details, when a guest accepts and gives an email
 *  - their table and seat, once the Invite tab's seatingFinal row says yes (and again if it changes)
 *  - a reminder one month and one week before the wedding
 * Run setupEmails once from the editor: it allows sending email, starts the daily check at 9 AM,
 * and sends you a sample so you can see how they look.
 */
function setupEmails() {
  ScriptApp.getProjectTriggers().forEach(t => { if (t.getHandlerFunction() === 'dailyMail') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('dailyMail').timeBased().everyDays(1).atHour(9).inTimezone('Asia/Manila').create();
  const me = Session.getEffectiveUser().getEmail();
  // the sample uses a real guest's personal link, so its button opens a real invitation
  const docs = readTable(TABS.guests), withCode = Object.keys(docs).map(k => docs[k]).find(x => x && x.code);
  const sample = {id: 'sample', name: 'Sample Guest', party: 2, table: '3', seat: 4, code: withCode ? String(withCode.code) : '', email: me};
  mailDetails(sample, {attending: 'Yes', guests: 2, who: 'Sample Guest\nPlus One'}, true);
  Logger.log('Daily emails are on. A sample was sent to ' + me + '. Emails left today: ' + MailApp.getRemainingDailyQuota());
}
function mailLog(id) { try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('mail:' + id) || '{}'); } catch (e) { return {}; } }
function mailMark(id, patch) { const p = PropertiesService.getScriptProperties(), v = Object.assign(mailLog(id), patch); p.setProperty('mail:' + id, JSON.stringify(v)); }
function weddingDate() {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(readSettings().date || ''));
  return m ? new Date(Date.UTC(+m[1], +m[2] - 1, +m[3])) : null;
}
function daysToGo() {
  const w = weddingDate(); if (!w) return null;
  const t = Utilities.formatDate(new Date(), 'Asia/Manila', 'yyyy-MM-dd').split('-');
  return Math.round((w - Date.UTC(+t[0], +t[1] - 1, +t[2])) / 86400000);
}
function esc(s) { return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); }
function tableName(t) { return /^\d+$/.test(String(t)) ? 'Table ' + t : String(t); }
// "Seat 4", "Seats 4–5" for a couple named together, and each plus one by name when we know it
function seatLines(g, reply) {
  const s = parseInt(g.seat, 10) || 0, n = guestSeats(g); if (!g.table || !s) return [];
  const fam = /\b(family|pamilya|household)\b/i.test(g.name);
  const named = fam ? n : Math.max(1, Math.min(String(g.name).split(/\s*(?:&|\+|,|\/|\band\b|\bat\b)\s*/i).filter(Boolean).length, n));
  const used = reply && reply.guests ? Math.min(n, reply.guests) : n, own = Math.min(named, used);
  const out = [tableName(g.table) + ', ' + (own > 1 ? 'seats ' + s + '\u2013' + (s + own - 1) : 'seat ' + s)];
  const others = reply && reply.with || [];
  for (let i = own; i < used; i++) out.push((others[i - own] || 'Your guest') + ': seat ' + (s + i));
  return out;
}
// The dress code in emails: just its first word or phrase ("Formal"), then the colors as small swatches.
// Gmail can't overlap circles with CSS, so the email shows them as a picture drawn from exactly these colors
// (art/swatches-email.png). If the Invite tab's colors change, the email falls back to plain dots until it's redrawn.
const SWATCH_COLORS = 'pale sage #c5d3b9,sage #9fb496,fern #5e8c61,moss #566b3c,forest green #2f5740,deep forest #1e3a2b,champagne #e6cfa6,beige #d2bfa6,soft burgundy #9e4b5b,burgundy #751b2b,deep burgundy #4b1222';
const SWATCH_IMG = SITE_URL + 'art/swatches-email.png?v=1';
function dressHtml(inv) {
  const kind = String(inv.dressCode || '').split(/[:.\n]/)[0].trim();
  const norm = String(inv.colors || '').split(',').map(x => x.trim().toLowerCase().replace(/\s+/g, ' ')).filter(Boolean).join(',');
  if (norm && norm === SWATCH_COLORS) {
    const names = String(inv.colors).split(',').map(x => x.replace(/#[0-9a-f]{6}/i, '').trim()).filter(Boolean).join(', ');
    return (kind ? esc(kind) : '') + '<img src="' + SWATCH_IMG + '" width="308" height="38" alt="Our colors: ' + esc(names) + '" style="display:block;margin-top:10px;width:308px;max-width:100%;height:auto;border:0">';
  }
  const dots = String(inv.colors || '').split(',').map(c => {
    const m = /^(.*?)\s*(#[0-9a-f]{6})\s*$/i.exec(c.trim());
    return m ? '<span title="' + esc(m[1]) + '" style="display:inline-block;width:13px;height:13px;border-radius:50%;background:' + m[2] + ';margin:0 2px 0 0"></span>' : '';
  }).join('');
  // the swatches stay on one line, even on a narrow phone
  return (kind ? esc(kind) : '') + (dots ? (kind ? '<br>' : '') + '<span style="display:inline-block;margin-top:6px;line-height:13px">' + dots + '</span>' : '');
}
function mailHtml(g, inv, title, intro, parts) {
  const link = g.code ? SITE_URL + '#' + g.code : SITE_URL;
  // each detail is a small label with its value underneath, so it reads well at any screen width or text size
  const row = (k, v) => v ? '<div style="margin:0 0 14px"><div style="font:600 11px/1.4 Arial,sans-serif;letter-spacing:.14em;text-transform:uppercase;color:#8a6420">' + esc(k) + '</div><div style="margin-top:3px;color:#17251d">' + v + '</div></div>' : '';
  const place = (n, a) => n ? esc(n) + (a ? '<br><span style="color:#6b7a70">' + esc(a) + '</span>' : '') : '';
  const details = '<div style="margin:16px 0 0;padding:16px 0 2px;border-top:1px solid #e6ebe4;font-size:15px">' +
    row('When', esc(inv.date || '') + (inv.time ? ' at ' + esc(inv.time) : '')) +
    (inv.receptionVenue && String(inv.receptionVenue).trim().toLowerCase() !== String(inv.ceremonyVenue || '').trim().toLowerCase()
      ? row('Ceremony', place(inv.ceremonyVenue, inv.ceremonyAddress)) + row('Reception', place(inv.receptionVenue, inv.receptionAddress))
      : row('Ceremony & Reception', place(inv.ceremonyVenue, inv.ceremonyAddress))) +
    row('Dress code', dressHtml(inv)) +
    (parts.who && parts.who.length ? row('Who\u2019s coming', parts.who.map(esc).join('<br>')) : '') +
    (parts.diet ? row('Dietary needs', esc(parts.diet)) : '') +
    (parts.seat && parts.seat.length ? row('Your seat', parts.seat.map(esc).join('<br>')) : '') +
    '</div>';
  return '<div style="background:#f3f5f1;padding:24px 12px;font-family:Georgia,serif">' +
    '<div style="max-width:560px;margin:0 auto;background:#ffffff;border-radius:14px;padding:28px 24px;border:1px solid #dfe6dd">' +
    '<p style="margin:0;text-align:center;letter-spacing:.18em;font:600 11px Arial,sans-serif;color:#8a6420;text-transform:uppercase">' + esc(inv.names || '') + '</p>' +
    '<h1 style="margin:10px 0 14px;text-align:center;font-weight:normal;font-style:italic;font-size:28px;color:#2f5740">' + esc(title) + '</h1>' +
    '<div style="font:15px/1.6 Arial,sans-serif;color:#17251d">' + intro + (parts.noDetails ? '' : details) + (parts.extra || '') + '</div>' +
    '<p style="text-align:center;margin:24px 0 6px"><a href="' + esc(link) + '" style="display:inline-block;background:#2f5740;color:#ffffff;text-decoration:none;padding:12px 26px;border-radius:999px;font:600 15px Arial,sans-serif">Open your invitation</a></p>' +
    (inv.contact ? '<p style="text-align:center;font:13px Arial,sans-serif;color:#6b7a70;margin:14px 0 0">Questions? ' + esc(inv.contact) + '</p>' : '') +
    '</div></div>';
}
function sendMail(to, subject, html) {
  if (MailApp.getRemainingDailyQuota() < 1) return false;
  MailApp.sendEmail({to: to, subject: subject, htmlBody: html, name: inviteCached().names || 'Our wedding'});
  return true;
}
// Your own address (or a +alias of it) always gets the email, so you can test the RSVP as often as you like
function isOwnerEmail(to) {
  let me = ''; try { me = String(Session.getEffectiveUser().getEmail() || '').toLowerCase(); } catch (e) {}
  return !!me && String(to || '').trim().toLowerCase().replace(/\+[^@]*@/, '@') === me;
}
// The email after a guest replies: the details when they say yes, a short note when they can't come (if they
// gave an email, which is optional then), and a new email whenever they change their reply (how many are coming,
// who, their dietary needs, or yes/no). Sending the same reply again sends nothing. Your own address always gets one, for testing.
function replySig(c) { return c.attending === 'Yes' ? ['Yes', c.guests, String(c.who || '').trim(), String(c.diet || '').trim()].join('|') : 'No'; }
function mailDetails(g, c, sample) {
  const to = String(g.email || ''); if (!to) return false;
  const log = sample ? {} : mailLog(g.id), sig = replySig(c);
  const lastTo = String(log.to || log.details || '');   // where their last reply email went (older logs kept only "details")
  if (!sample && lastTo === to && log.sig === sig && !isOwnerEmail(to)) return false;
  const inv = inviteCached(), first = String(g.name).split(/\s+/)[0];
  const hi = '<p style="margin:0 0 10px">Dear ' + esc(first) + ',</p>';
  let subject, title, intro, parts;
  if (c.attending !== 'Yes') {
    subject = 'We\u2019ll miss you, ' + first; title = 'We\u2019ll miss you';
    intro = hi + '<p style="margin:0 0 10px">Thank you for letting us know you can\u2019t make it' + (lastTo ? '. We\u2019ve updated your reply, and' : '. We\u2019ve received your reply, and') + ' we\u2019ll miss you!</p>' +
      '<p style="margin:0">If your plans change, you can still change your reply from your invitation.</p>';
    parts = {noDetails: true};
  } else {
    const names = String(c.who || '').split(/\n+/).map(x => x.trim()).filter(Boolean);
    const reply = {guests: c.guests, with: names.filter(x => nameWords(x).join(' ') !== nameWords(g.name).join(' '))};
    const showSeat = /^(yes|on|true)$/i.test(String(inv.seatingFinal || '').trim());
    const seats = c.guests === 1 ? '1 seat' : esc(c.guests) + ' seats';
    const update = !sample && String(log.details || '') === to;   // they've had the details here before; a new address, or a first yes, gets the full first email
    subject = update ? 'Your reply is updated, ' + first : 'See you at our wedding, ' + first + '!';
    title = update ? 'Your reply is updated' : 'You\u2019re coming!';
    intro = hi + '<p style="margin:0 0 10px">' + (update
      ? 'Thanks for letting us know. We now have ' + seats + ' ready for you. Here are your updated details.'
      : 'Thank you for saying yes! We have ' + seats + ' ready for you. Here are the details for the day.') + '</p>';
    parts = {who: c.guests > 1 ? names : [], diet: String(c.diet || '').trim(), seat: showSeat ? seatLines(g, reply) : [],
      extra: showSeat ? '' : '<p style="margin:16px 0 0">We\u2019ll email you your table and seat once our seating is final.</p>'};
  }
  const ok = sendMail(to, (sample ? '[Sample] ' : '') + subject, mailHtml(g, inv, title, intro, parts));
  if (ok && !sample) mailMark(g.id, {to: to, sig: sig, details: c.attending === 'Yes' ? to : String(log.details || '')});
  return ok;
}
// Every morning: seat emails once seating is final, and the one-month and one-week reminders.
function dailyMail() {
  const inv = readInvite(), days = daysToGo(), docs = readTable(TABS.guests);
  const seatsFinal = /^(yes|on|true)$/i.test(String(inv.seatingFinal || '').trim());
  if (days !== null && days < 0) return;
  for (const id in docs) {
    if (MailApp.getRemainingDailyQuota() < 2) return;   // the rest go out tomorrow
    const g = Object.assign({id: id}, docs[id]);
    if (g.rsvp !== 'yes' || !g.email || !g.name) continue;
    const log = mailLog(id), reply = findReply(g) || {}, seat = seatLines(g, reply), first = String(g.name).split(/\s+/)[0];
    const seatKey = seat.join('|');
    if (seatsFinal && seat.length && log.seat !== seatKey) {
      const changed = !!log.seat;
      const intro = '<p style="margin:0 0 10px">Dear ' + esc(first) + ',</p><p style="margin:0 0 10px">' + (changed ? 'Your seat has changed. Here is where you\u2019ll be sitting now.' : 'Our seating is ready, and we\u2019ve saved you a place.') + '</p>';
      if (sendMail(g.email, changed ? 'Your seat has changed' : 'Your seat at our wedding', mailHtml(g, inv, changed ? 'Your new seat' : 'Your seat', intro, {seat: seat}))) mailMark(id, {seat: seatKey});
    }
    if (days !== null && days <= 30 && days > 7 && !log.m30) {
      const intro = '<p style="margin:0 0 10px">Dear ' + esc(first) + ',</p><p style="margin:0 0 10px">One month to go! We can\u2019t wait to celebrate with you. Here are the details again.</p>';
      if (sendMail(g.email, 'One month to go!', mailHtml(g, inv, 'One month to go', intro, {seat: seatsFinal ? seat : []}))) mailMark(id, {m30: 1});
    }
    if (days !== null && days <= 7 && !log.m7) {
      const intro = '<p style="margin:0 0 10px">Dear ' + esc(first) + ',</p><p style="margin:0 0 10px">' + (days <= 1 ? 'The day is almost here!' : 'Just one week to go!') + ' We\u2019re so happy you\u2019ll be with us. Here is everything you need for the day.</p>';
      if (sendMail(g.email, days <= 1 ? 'See you tomorrow!' : 'One week to go!', mailHtml(g, inv, days <= 1 ? 'See you tomorrow' : 'One week to go', intro, {seat: seatsFinal ? seat : []}))) mailMark(id, {m7: 1, m30: 1});
    }
  }
}

// Record the reply on the guest list, so the planner shows it.
function markGuest(id, rsvp) {
  const sh = ss().getSheetByName(TABS.guests);
  if (!sh || sh.getLastRow() < 2) return;
  const v = sh.getDataRange().getValues(), col = v[0].map(String).indexOf('rsvp');
  if (col < 0) return;
  for (let i = 1; i < v.length; i++) {
    if (String(v[i][0]) === id) { sh.getRange(i + 1, col + 1).setNumberFormat('@').setValue(rsvp); clearGuestCache(); bump(); return; }
  }
}
