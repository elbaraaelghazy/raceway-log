/* ECUBED raceway log: receives entries from the web page and keeps them in this Google Sheet.
   First run "setup" once. Then Deploy > New deployment > Web app,
   Execute as: Me, Who has access: Anyone. The PIN is in the Settings tab. */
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
    var pin = String(10000000 + Math.floor(Math.random() * 90000000));
    s.getRange(1, 1, 2, 2).setValues([['PIN for technicians', "'" + pin], ['Photo folder', "'" + DriveApp.createFolder('ECUBED raceway photos').getId()]]);
  }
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
  var pin = setting(1);
  if (!pin || String(q.pin || '') !== pin) { Utilities.sleep(1000); return { ok: false, error: 'pin' }; }
  if (q.action === 'list') {
    var out = { ok: true };
    Object.keys(TABS).forEach(function (c) {
      var s = tab(c), n = s.getLastRow(), k = Math.min(400, n - 1), w = TABS[c].head.length; out[c] = {};
      if (k > 0) s.getRange(n - k + 1, w - 1, k, 2).getValues().forEach(function (r) { try { out[c][r[0]] = JSON.parse(r[1]); } catch (e) {} });
    });
    return out;
  }
  if (!TABS.hasOwnProperty(q.col) || !/^[a-z0-9]{6,40}$/.test(String(q.id))) return { ok: false, error: 'bad' };
  var c = q.col, s = tab(c), r = find(s, c, q.id), old = r ? readRow(s, c, r) : null;
  if (q.action === 'save') {
    var d = clean(c, q.data || {});
    // Photo ids are set only here, so the page can never point at another Drive file
    if (c === 'readings') Object.keys(PHOTOS).forEach(function (k) { d[k] = old && old[k] || ''; });
    writeRow(s, c, r, q.id, d);
    return { ok: true, data: d };
  }
  if (!old) return q.action === 'delete' ? { ok: true } : { ok: false, error: 'missing' };
  if (q.action === 'delete') {
    var ss = SpreadsheetApp.getActiveSpreadsheet(), x = ss.getSheetByName('Deleted') || ss.insertSheet('Deleted');
    x.getRange(x.getLastRow() + 1, 1, 1, 4).setValues([[ymd(Date.now()) + ' ' + hm(Date.now()), TABS[c].name, "'" + q.id, JSON.stringify(old)]]);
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
