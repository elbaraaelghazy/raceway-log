/* ECUBED raceway log: receives entries from the web page and keeps them in this Google Sheet.
   First run "setup" once. Then Deploy > New deployment > Web app,
   Execute as: Me, Who has access: Anyone. People sign in with the IDs in the Users tab. */
var TZ = 'Africa/Cairo';
var PHOTOS = { photo3: 'bottle', photo: 'strip', photo2: 'paddlewheel' };
// For each tab: its columns, and the only fields accepted from the page
var TABS = {
  readings: { name: 'Readings',
    head: ['Date', 'Time', 'Name', 'pH', 'Water temp (C)', 'Depth (cm)', 'Paddlewheel', 'Notes', 'Bottle photo', 'Strip photo', 'Paddlewheel photo', 'ID', 'Data'],
    num: ['at', 'ph', 'temp', 'depth'], text: ['who', 'paddle', 'notes'],
    row: function (d) { return [ymd(d.at), hm(d.at), d.who, d.ph, d.temp, d.depth, d.paddle === 'off' ? 'Stopped' : 'Running', d.notes, link(d.photo3), link(d.photo), link(d.photo2)]; } },
  additions: { name: 'Additions',
    head: ['Date', 'Time', 'Name', 'Reason', 'pH before', 'Item', 'Amount', 'Unit', 'ID', 'Data'],
    num: ['at', 'before', 'amount'], text: ['who', 'why', 'item', 'name', 'unit'],
    row: function (d) { return [ymd(d.at), hm(d.at), d.who, { ph: 'Adjust pH', feed: 'Feed' }[d.why] || 'Other', d.before, d.item === 'other' ? d.name : ITEMS[d.item] || d.item, d.amount, d.unit]; } },
  harvests: { name: 'Harvests',
    head: ['Date', 'Start', 'End', 'Minutes', 'Wet paste (kg)', 'Name', 'ID', 'Data'],
    num: ['at', 'end', 'mins', 'kg'], text: ['who'],
    row: function (d) { return [ymd(d.at), hm(d.at), d.end ? hm(d.end) : 'Running', d.end ? Math.round((d.end - d.at) / 6e4) : '', d.kg, d.who]; } }
};
var ITEMS = { urea: 'Urea', npk: 'NPK fertilizer', ammonium: 'Ammonium fertilizer', nitrate: 'Nitrate fertilizer', phosphate: 'Phosphate fertilizer', mgso4: 'Magnesium sulfate', micro: 'Iron or micronutrients', soda: 'Soda ash', bicarb: 'Sodium bicarbonate', co2: 'CO2', acid: 'Acid', water: 'Water' };

function setup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  ss.setSpreadsheetTimeZone(TZ);
  Object.keys(TABS).forEach(function (c) { tab(c); });
  var s = ss.getSheetByName('Settings');
  if (!s) {
    s = ss.insertSheet('Settings');
    s.getRange(1, 1, 2, 2).setValues([['', ''], ['Photo folder', "'" + DriveApp.createFolder('ECUBED raceway photos').getId()]]);
  } else s.getRange(1, 1, 1, 2).setValues([['', '']]);
  if (!ss.getSheetByName('Users')) {
    var u = ss.insertSheet('Users');
    u.getRange(1, 1, 200, 7).setNumberFormat('@');
    u.getRange(1, 1, 3, 7).setValues([['ID', 'Name', 'Role', 'Active', 'New password', 'Status', 'Key (do not edit)'],
      ['1001', 'البراء', 'Manager', 'Yes', '', 'No password yet', ''], ['1002', 'مؤمن', 'Technician', 'Yes', '', 'No password yet', '']]);
    u.getRange(1, 1, 1, 7).setFontWeight('bold'); u.setFrozenRows(1); u.hideColumns(7);
  }
  if (!PropertiesService.getScriptProperties().getProperty('secret')) PropertiesService.getScriptProperties().setProperty('secret', Utilities.getUuid() + Utilities.getUuid());
}
/* ---------- people ---------- */
// Arabic digits count as the same digits
function norm(v) { return String(v === null || v === undefined ? '' : v).trim().replace(/[٠-٩]/g, function (d) { return '٠١٢٣٤٥٦٧٨٩'.indexOf(d); }); }
function hex(b) { return b.map(function (x) { return ('0' + (x & 255).toString(16)).slice(-2); }).join(''); }
function hash(pw, salt) {
  var h = salt + pw;
  for (var i = 0; i < 300; i++) h = hex(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, h + salt, Utilities.Charset.UTF_8));
  return h;
}
// A password typed in the Users tab is replaced by a key that cannot be read back
function absorb() {
  var s = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Users'), n = s ? s.getLastRow() : 0; if (n < 2) return;
  s.getRange(2, 1, n - 1, 7).getValues().forEach(function (v, i) {
    var pw = norm(v[4]); if (!pw) return;
    if (pw.length < 6) { s.getRange(i + 2, 5, 1, 2).setValues([['', 'Too short: use 6 or more characters']]); return; }
    var salt = Utilities.getUuid();
    s.getRange(i + 2, 5, 1, 3).setValues([['', 'Password set ' + ymd(Date.now()) + ' ' + hm(Date.now()), salt + ':' + hash(pw, salt)]]);
  });
}
function onEdit(e) { if (e && e.range && e.range.getSheet().getName() === 'Users') absorb(); }
function user(id) {
  var s = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Users'), n = s ? s.getLastRow() : 0; id = norm(id).toLowerCase(); if (n < 2 || !id) return null;
  var v = s.getRange(2, 1, n - 1, 7).getValues().filter(function (x) { return norm(x[0]).toLowerCase() === id; })[0];
  if (!v || !v[6] || String(v[3]).trim().toLowerCase() !== 'yes') return null;
  return { id: norm(v[0]), name: String(v[1]).trim() || norm(v[0]), manager: String(v[2]).trim().toLowerCase() === 'manager', key: String(v[6]) };
}
function sign(u, exp) { return hex(Utilities.computeHmacSha256Signature(u.id + '~' + exp + '~' + u.key, PropertiesService.getScriptProperties().getProperty('secret'))); }
function login(q) {
  var id = norm(q.id).toLowerCase().slice(0, 40), c = CacheService.getScriptCache(), k = 'fail' + id, f = +(c.get(k) || 0);
  if (f >= 5) return { ok: false, error: 'wait' };
  absorb();
  var u = user(id), p = u ? u.key.split(':') : ['x', ''], h = hash(norm(q.password).slice(0, 100), p[0]);
  if (!u || h !== p[1]) { c.put(k, String(f + 1), 600); return { ok: false, error: 'login' }; }
  c.remove(k);
  var exp = Date.now() + 30 * 864e5;
  return { ok: true, token: encodeURIComponent(u.id) + '~' + exp + '~' + sign(u, exp), me: { id: u.id, name: u.name, manager: u.manager } };
}
function who(token) {
  var p = String(token || '').split('~'), u = p.length === 3 && +p[1] > Date.now() ? user(decodeURIComponent(p[0])) : null;
  return u && sign(u, p[1]) === p[2] ? u : null;
}
function setting(row) { var s = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Settings'); return s ? String(s.getRange(row, 2).getValue()).trim() : ''; }
function tab(c) {
  var ss = SpreadsheetApp.getActiveSpreadsheet(), t = TABS[c], s = ss.getSheetByName(t.name);
  if (!s) { s = ss.insertSheet(t.name); s.getRange(1, 1, 1, t.head.length).setValues([t.head]).setFontWeight('bold'); s.setFrozenRows(1); }
  return s;
}
function ymd(n) { return Utilities.formatDate(new Date(n), TZ, 'yyyy-MM-dd'); }
function hm(n) { return Utilities.formatDate(new Date(n), TZ, 'HH:mm'); }
function link(id) { return id ? 'https://drive.google.com/file/d/' + id + '/view' : ''; }
// Text typed on the phone must never run as a formula
function safe(v) { return v === null || v === undefined ? '' : typeof v === 'string' && /^[=+\-@\t\r']/.test(v) ? "'" + v : v; }
function find(s, c, id) {
  var n = s.getLastRow(); if (n < 2) return 0;
  var ids = s.getRange(2, TABS[c].head.length - 1, n - 1, 1).getValues();
  for (var i = ids.length - 1; i >= 0; i--) if (String(ids[i][0]) === id) return i + 2;
  return 0;
}
function readRow(s, c, r) { return JSON.parse(s.getRange(r, TABS[c].head.length).getValue()); }
function writeRow(s, c, r, id, d) {
  var v = TABS[c].row(d).map(safe).concat(["'" + id, JSON.stringify(d)]);
  s.getRange(r || s.getLastRow() + 1, 1, 1, v.length).setValues([v]);
}
function clean(c, x) {
  var d = {};
  TABS[c].num.forEach(function (k) { d[k] = typeof x[k] === 'number' && isFinite(x[k]) ? x[k] : null; });
  TABS[c].text.forEach(function (k) { d[k] = String(x[k] === undefined || x[k] === null ? '' : x[k]).slice(0, 600); });
  if (!d.at) throw 'bad';
  return d;
}
function photoFolder(day) {
  var root = DriveApp.getFolderById(setting(2)), f = root.getFoldersByName(day);
  return f.hasNext() ? f.next() : root.createFolder(day);
}
function handle(q) {
  if (q.action === 'login') return login(q);
  var me = who(q.token);
  if (!me) return { ok: false, error: 'auth' };
  if (q.action === 'list') {
    var out = { ok: true, me: { id: me.id, name: me.name, manager: me.manager } };
    Object.keys(TABS).forEach(function (c) {
      var s = tab(c), n = s.getLastRow(), k = Math.min(400, n - 1), w = TABS[c].head.length; out[c] = {};
      if (k > 0) s.getRange(n - k + 1, w - 1, k, 2).getValues().forEach(function (r) { try { out[c][r[0]] = JSON.parse(r[1]); } catch (e) {} });
    });
    return out;
  }
  if (!TABS.hasOwnProperty(q.col) || !/^[a-z0-9]{6,40}$/.test(String(q.id))) return { ok: false, error: 'bad' };
  var c = q.col, s = tab(c), r = find(s, c, q.id), old = r ? readRow(s, c, r) : null;
  var mine = me.manager || !old || old.who === me.name;
  if (q.action !== 'getphoto' && !mine) return { ok: false, error: 'notyours' };
  if (q.action === 'save') {
    var d = clean(c, q.data || {});
    d.who = old ? old.who : me.name;
    // Photo ids are set only here, so the page can never point at another Drive file
    if (c === 'readings') Object.keys(PHOTOS).forEach(function (k) { d[k] = old && old[k] || ''; });
    writeRow(s, c, r, q.id, d);
    return { ok: true, data: d };
  }
  if (!old) return q.action === 'delete' ? { ok: true } : { ok: false, error: 'missing' };
  if (q.action === 'delete') {
    var ss = SpreadsheetApp.getActiveSpreadsheet(), x = ss.getSheetByName('Deleted') || ss.insertSheet('Deleted');
    x.getRange(x.getLastRow() + 1, 1, 1, 5).setValues([[ymd(Date.now()) + ' ' + hm(Date.now()), TABS[c].name, "'" + q.id, JSON.stringify(old), 'Deleted by ' + me.name]]);
    s.deleteRow(r);
    return { ok: true };
  }
  if (c !== 'readings' || !PHOTOS.hasOwnProperty(q.field)) return { ok: false, error: 'bad' };
  if (q.action === 'photo') {
    var bytes = Utilities.base64Decode(String(q.b64)), name = ymd(old.at) + ' ' + hm(old.at).replace(':', '') + ' ' + PHOTOS[q.field] + '.jpg', was = old[q.field];
    old[q.field] = photoFolder(ymd(old.at)).createFile(Utilities.newBlob(bytes, 'image/jpeg', name)).getId();
    writeRow(s, c, r, q.id, old);
    if (was) try { DriveApp.getFileById(was).setTrashed(true); } catch (e) {}
    return { ok: true, data: old };
  }
  if (q.action === 'getphoto') return old[q.field] ? { ok: true, b64: Utilities.base64Encode(DriveApp.getFileById(old[q.field]).getBlob().getBytes()) } : { ok: false, error: 'missing' };
  return { ok: false, error: 'bad' };
}
function doPost(e) {
  var out, lock = LockService.getScriptLock();
  try {
    var q = JSON.parse(e.postData.contents);
    if (q.action !== 'list' && q.action !== 'getphoto') lock.waitLock(20000);
    out = handle(q);
    SpreadsheetApp.flush();
  } catch (err) { out = { ok: false, error: 'server' }; } finally { lock.releaseLock(); }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}
function doGet() { return ContentService.createTextOutput('ECUBED raceway log is ready.'); }
