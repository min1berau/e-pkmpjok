/**
 * e-PKM PJOK — Server database online (Google Apps Script + Google Sheets)
 * Gratis, tanpa kartu kredit. Tempel seluruh isi berkas ini di Apps Script
 * yang dibuka dari Google Sheets (Extensions > Apps Script).
 *
 * @OnlyCurrentDoc
 */

var CHUNK = 40000;            // batas aman per sel Google Sheets (maks. 50.000 karakter)
var SHEET_DATA = 'Data';      // key | bagian | isi (JSON dipecah per bagian)
var SHEET_META = 'Meta';      // key | revisi | waktu | perangkat | panjang | jumlah bagian
var SHEET_LOG  = 'Log';       // riwayat penyimpanan
var LOG_MAX    = 500;

/** Jalankan SEKALI dari editor (tombol Run) untuk memberi izin dan menyiapkan sheet. */
function setup() {
  siapkan_();
  Logger.log('Siap. Sheet Data, Meta, dan Log sudah tersedia. Lanjutkan ke langkah Deploy.');
}

/** Opsional: jalankan bila kata sandi aplikasi diganti, agar kode akses direset. */
function resetKodeAkses() {
  PropertiesService.getScriptProperties().deleteProperty('TOKEN_HASH');
  Logger.log('Kode akses direset. Login pertama berikutnya akan mendaftarkan kode akses baru.');
}

function doGet() {
  return json_({ ok: true, app: 'e-PKM PJOK API', waktu: new Date().toISOString() });
}

function doPost(e) {
  var req;
  try { req = JSON.parse(e.postData.contents); }
  catch (err) { return json_({ ok: false, error: 'bad-request' }); }

  var lock = LockService.getScriptLock();
  try { lock.waitLock(25000); }
  catch (err) { return json_({ ok: false, error: 'busy' }); }

  try {
    var key = String(req.key || '');
    if (!/^[A-Za-z0-9:_\/\-]{1,60}$/.test(key)) return json_({ ok: false, error: 'bad-key' });

    // --- Kode akses: SHA-256 turunan kata sandi aplikasi, didaftarkan pada penyimpanan pertama ---
    var tok = String(req.token || '');
    if (!/^[a-f0-9]{64}$/.test(tok)) return json_({ ok: false, error: 'auth' });
    var props = PropertiesService.getScriptProperties();
    var stored = props.getProperty('TOKEN_HASH');
    if (!stored) {
      if (req.action !== 'set') return json_({ ok: true, rev: 0, data: null });
      props.setProperty('TOKEN_HASH', tok);
    } else if (!samaAman_(stored, tok)) {
      return json_({ ok: false, error: 'auth' });
    }

    var ss = siapkan_();
    var meta = bacaMeta_(ss, key);

    if (req.action === 'rev') {
      return json_({ ok: true, rev: meta ? meta.rev : 0 });
    }

    if (req.action === 'get') {
      if (!meta) return json_({ ok: true, rev: 0, data: null });
      var data = bacaData_(ss, key, meta);
      if (data === null) return json_({ ok: false, error: 'corrupt' });
      return json_({ ok: true, rev: meta.rev, data: data, updatedAt: meta.time });
    }

    if (req.action === 'set') {
      if (typeof req.data !== 'string' || req.data.length < 2 || req.data.length > 4000000) {
        return json_({ ok: false, error: 'bad-data' });
      }
      var rev = meta ? meta.rev : 0;
      if (Number(req.baseRev) !== rev) {
        // Ada perangkat lain yang menyimpan lebih dulu: kirim data terbaru agar digabung di klien
        var cur = meta ? bacaData_(ss, key, meta) : null;
        return json_({ ok: false, conflict: true, rev: rev, data: cur });
      }
      var parts = [];
      for (var i = 0; i < req.data.length; i += CHUNK) parts.push('~' + req.data.substr(i, CHUNK));
      tulisBagian_(ss.getSheetByName(SHEET_DATA), key, parts);
      var baru = rev + 1;
      tulisMeta_(ss, key, { rev: baru, time: new Date().toISOString(), device: String(req.device || '').slice(0, 40), len: req.data.length, parts: parts.length });
      catatLog_(ss, key, baru, String(req.device || '').slice(0, 40), req.data.length);
      return json_({ ok: true, rev: baru });
    }

    return json_({ ok: false, error: 'bad-action' });
  } catch (err) {
    return json_({ ok: false, error: 'server: ' + (err && err.message ? err.message : err) });
  } finally {
    lock.releaseLock();
  }
}

// ---------------- Pembantu ----------------

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function samaAman_(a, b) {
  if (a.length !== b.length) return false;
  var d = 0;
  for (var i = 0; i < a.length; i++) d |= a.charCodeAt(i) ^ b.charCodeAt(i);
  return d === 0;
}

function siapkan_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  [[SHEET_DATA, ['key', 'bagian', 'isi']],
   [SHEET_META, ['key', 'revisi', 'waktu', 'perangkat', 'panjang', 'bagian']],
   [SHEET_LOG,  ['waktu', 'key', 'revisi', 'perangkat', 'ukuran (karakter)']]].forEach(function (s) {
    var sh = ss.getSheetByName(s[0]);
    if (!sh) { sh = ss.insertSheet(s[0]); sh.getRange(1, 1, 1, s[1].length).setValues([s[1]]); }
  });
  return ss;
}

function bacaMeta_(ss, key) {
  var sh = ss.getSheetByName(SHEET_META), last = sh.getLastRow();
  if (last < 2) return null;
  var v = sh.getRange(2, 1, last - 1, 6).getValues();
  for (var i = 0; i < v.length; i++) {
    if (String(v[i][0]) === key) {
      return { row: i + 2, rev: Number(v[i][1]), time: String(v[i][2]), device: String(v[i][3]), len: Number(v[i][4]), parts: Number(v[i][5]) };
    }
  }
  return null;
}

function tulisMeta_(ss, key, m) {
  var sh = ss.getSheetByName(SHEET_META), old = bacaMeta_(ss, key);
  var row = [key, m.rev, m.time, m.device, m.len, m.parts];
  if (old) sh.getRange(old.row, 1, 1, 6).setValues([row]);
  else sh.getRange(sh.getLastRow() + 1, 1, 1, 6).setValues([row]);
}

function bacaData_(ss, key, meta) {
  var sh = ss.getSheetByName(SHEET_DATA), last = sh.getLastRow();
  if (last < 2) return null;
  var v = sh.getRange(2, 1, last - 1, 3).getValues(), got = {}, n = 0;
  for (var i = 0; i < v.length; i++) {
    if (String(v[i][0]) === key) { got[Number(v[i][1])] = String(v[i][2]); n++; }
  }
  if (n !== meta.parts) return null;
  var out = '';
  for (var p = 0; p < meta.parts; p++) {
    if (got[p] === undefined || got[p].charAt(0) !== '~') return null;
    out += got[p].substr(1);
  }
  return out.length === meta.len ? out : null;
}

function tulisBagian_(sh, key, parts) {
  var last = sh.getLastRow();
  var keys = last > 1 ? sh.getRange(2, 1, last - 1, 1).getValues() : [];
  var rows = [];
  for (var i = 0; i < keys.length; i++) if (String(keys[i][0]) === key) rows.push(i + 2);
  var n = Math.min(rows.length, parts.length);
  for (var j = 0; j < n; j++) sh.getRange(rows[j], 1, 1, 3).setValues([[key, j, parts[j]]]);
  if (parts.length > rows.length) {
    var add = [];
    for (var k = rows.length; k < parts.length; k++) add.push([key, k, parts[k]]);
    sh.getRange(sh.getLastRow() + 1, 1, add.length, 3).setValues(add);
  }
  for (var d = rows.length - 1; d >= parts.length; d--) sh.deleteRow(rows[d]);
}

function catatLog_(ss, key, rev, device, len) {
  var sh = ss.getSheetByName(SHEET_LOG);
  sh.getRange(sh.getLastRow() + 1, 1, 1, 5).setValues([[new Date().toISOString(), key, rev, device, len]]);
  var last = sh.getLastRow();
  if (last > LOG_MAX + 1) sh.deleteRows(2, last - LOG_MAX - 1);
}
