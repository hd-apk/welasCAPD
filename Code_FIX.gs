var TOKEN = 'eeZX1QbyrfcJBwhslD8lZJip';
var FOLDER_NAME = 'WELAS CAPD';
var SS_NAME = 'WELAS CAPD - Database';
var PHOTO_FOLDER = 'Foto exit site';
var NCHUNK = 10, CHUNK = 45000, COLS = 2 + NCHUNK;
var MAX_PHOTO = 150 * 1024;
var MERGE_KEYS = { pin: true };

function setup() {
  sheet_(); photoFolder_();
  Logger.log('Spreadsheet: ' + SpreadsheetApp.openById(prop_('SSID')).getUrl());
}

function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function prop_(k, v) { var p = PropertiesService.getScriptProperties(); if (v === undefined) return p.getProperty(k); p.setProperty(k, v); return v; }

function folder_() {
  var id = prop_('FID');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  var it = DriveApp.getFoldersByName(FOLDER_NAME), f = it.hasNext() ? it.next() : DriveApp.createFolder(FOLDER_NAME);
  prop_('FID', f.getId()); return f;
}
function photoFolder_() {
  var id = prop_('PID');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  var par = folder_(), it = par.getFoldersByName(PHOTO_FOLDER), f = it.hasNext() ? it.next() : par.createFolder(PHOTO_FOLDER);
  prop_('PID', f.getId()); return f;
}
function sheet_() {
  var id = prop_('SSID'), ss = null;
  if (id) { try { ss = SpreadsheetApp.openById(id); } catch (e) {} }
  if (!ss) {
    ss = SpreadsheetApp.create(SS_NAME);
    DriveApp.getFileById(ss.getId()).moveTo(folder_());
    var sh = ss.getSheets()[0]; sh.setName('data');
    sh.getRange(1, 1, sh.getMaxRows(), COLS).setNumberFormat('@');
    sh.getRange(1, 1, 1, 2).setValues([['key', 'ts']]);
    prop_('SSID', ss.getId());
  }
  return ss.getSheets()[0];
}

function rowToVal_(r) { var v = ''; for (var i = 2; i < COLS; i++) { if (r[i] === '' || r[i] === null) break; v += String(r[i]); } return v; }
function valToRow_(k, ts, v) {
  var row = [k, String(ts)];
  for (var i = 0; i < NCHUNK; i++) row.push(v.substr(i * CHUNK, CHUNK));
  return row;
}

function doGet(e) {
  var p = (e && e.parameter) || {};
  if (p.t !== TOKEN) return out_({ error: 'token' });
  var since = Number(p.since) || 0, now = Date.now() - 3000;
  var sh = sheet_(), n = sh.getLastRow() - 1, d = {};
  if (n > 0) {
    var rows = sh.getRange(2, 1, n, COLS).getValues();
    for (var i = 0; i < rows.length; i++) {
      var r = rows[i];
      if (!r[0] || Number(r[1]) <= since) continue;
      d[r[0]] = rowToVal_(r);
    }
  }
  return out_({ ts: now, d: d });
}

function doPost(e) {
  var b;
  try { b = JSON.parse(e.postData.contents); } catch (x) { return out_({ error: 'bad' }); }
  if (!b || b.t !== TOKEN) return out_({ error: 'token' });
  if (b.foto) return savePhoto_(b.foto);
  var items = b.items || [], skip = 0;
  var lock = LockService.getScriptLock(); lock.waitLock(25000);
  try {
    var sh = sheet_(), n = sh.getLastRow() - 1, idx = {};
    if (n > 0) { var ks = sh.getRange(2, 1, n, 1).getValues(); for (var i = 0; i < ks.length; i++) idx[ks[i][0]] = i + 2; }
    var next = n + 2, now = Date.now(), append = [];
    for (var j = 0; j < items.length; j++) {
      var k = String(items[j].k), v = String(items[j].v);
      if (!/^[A-Za-z0-9_\-]{1,60}$/.test(k) || v.length > CHUNK * NCHUNK) { skip++; continue; }
      if (MERGE_KEYS[k] && idx[k]) {
        try {
          var old = JSON.parse(rowToVal_(sh.getRange(idx[k], 1, 1, COLS).getValues()[0]));
          var nw = JSON.parse(v); for (var q in nw) old[q] = nw[q]; v = JSON.stringify(old);
        } catch (x) {}
      }
      var row = valToRow_(k, now, v);
      if (idx[k]) sh.getRange(idx[k], 1, 1, COLS).setValues([row]);
      else { append.push(row); idx[k] = next++; }
    }
    if (append.length) sh.getRange(n + 2, 1, append.length, COLS).setValues(append);
    SpreadsheetApp.flush();
  } finally { lock.releaseLock(); }
  return out_({ ok: 1, skip: skip });
}

function savePhoto_(f) {
  var name = String(f.n || ''), m = String(f.d || '').match(/^data:image\/jpeg;base64,([A-Za-z0-9+\/=]+)$/);
  if (!/^[\w.\-]{1,80}$/.test(name) || !m) return out_({ error: 'foto' });
  var bytes = Utilities.base64Decode(m[1]);
  if (bytes.length > MAX_PHOTO) return out_({ error: 'besar' });
  var fo = photoFolder_(), old = fo.getFilesByName(name);
  while (old.hasNext()) old.next().setTrashed(true);
  var file = fo.createFile(Utilities.newBlob(bytes, 'image/jpeg', name));
  try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (x) {}
  return out_({ id: file.getId() });
}
