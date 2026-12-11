/** PCC backend. Jalankan setup() sekali, lalu setPin() sekali. Deploy sebagai Web App (Execute as: Me, Access: Anyone). */
var H = {
  WO: ['id', 'sekolah', 'npsn', 'tgl', 'id_transaksi', 'lokasi', 'kab', 'teknisi', 'provinsi', 'status', 'dibayar'],
  Sekolah: ['id', 'nama', 'npsn', 'provinsi', 'kabupaten', 'lokasi', 'jenjang', 'lat', 'lng'],
  Teknisi: ['id', 'nama', 'hp', 'provinsi', 'status'],
  Korwil: ['id', 'nama', 'hp', 'provinsi', 'kabupaten', 'status'],
  Provinsi: ['id', 'nama', 'sla_jam', 'tarif_teknisi', 'tarif_korwil']
};

function ss_() {
  var p = PropertiesService.getScriptProperties(), id = p.getProperty('SSID');
  if (id) return SpreadsheetApp.openById(id);
  var a = SpreadsheetApp.getActive();
  if (a) return a;
  var n = SpreadsheetApp.create('PCC_DATABASE_MASTER'); p.setProperty('SSID', n.getId()); return n;
}
function sh_(k) { var s = ss_(), x = s.getSheetByName(k); if (!x) { x = s.insertSheet(k); x.appendRow(k === 'Log' ? ['waktu', 'aksi', 'jenis', 'id'] : H[k]); } return x; }

function setup() {
  Object.keys(H).concat(['Log']).forEach(function (k) {
    var sh = sh_(k); sh.setFrozenRows(1);
    sh.getRange(1, 1, sh.getMaxRows(), 30).setNumberFormat('@'); // semua teks: tanggal tidak berubah, rumus tidak dievaluasi
    sh.getRange(1, 1, 1, sh.getLastColumn()).setFontWeight('bold').setBackground('#0b1f4d').setFontColor('#ffffff');
  });
  Logger.log('Siap: ' + ss_().getUrl());
}

/** Ubah PIN di bawah (min. 4 karakter), jalankan sekali, lalu kembalikan ke teks semula. */
function setPin() {
  var pin = 'GANTI_PIN';
  if (pin === 'GANTI_PIN' || pin.length < 4) throw new Error('Isi PIN dulu (min. 4 karakter).');
  PropertiesService.getScriptProperties().setProperty('PIN', hash_(pin));
}
function hash_(s) { return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, 'pcc|' + s)); }

function auth_(pin) {
  var c = CacheService.getScriptCache(), fails = Number(c.get('fails') || 0), saved = PropertiesService.getScriptProperties().getProperty('PIN');
  if (!saved) throw new Error('PIN belum diatur (jalankan setPin di Apps Script)');
  if (fails >= 10) throw new Error('PIN: terlalu banyak percobaan, coba 15 menit lagi');
  if (hash_(String(pin || '')) !== saved) { c.put('fails', String(fails + 1), 900); throw new Error('PIN salah'); }
  c.remove('fails');
}

function doGet() { return ContentService.createTextOutput('PCC API aktif'); }
function doPost(e) {
  var out;
  try {
    var q = JSON.parse(e.postData.contents); auth_(q.pin);
    if (!FN[q.fn]) throw new Error('Fungsi tidak dikenal');
    out = { ok: true, data: FN[q.fn].apply(null, q.args || []) };
  } catch (x) { out = { ok: false, error: String(x.message || x) }; }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function chk_(k) { if (!H[k]) throw new Error('Data tidak dikenal'); }
function clean_(v) { return v == null ? '' : String(v).slice(0, 500); }
function lock_(f) { var l = LockService.getScriptLock(); l.waitLock(20000); try { return f(); } finally { l.releaseLock(); } }
function log_(a, k, id) { sh_('Log').appendRow([Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd HH:mm:ss'), a, k, String(id || '')]); }
function rows_(k) {
  var v = sh_(k).getDataRange().getValues(); if (v.length < 2) return [];
  var h = v.shift();
  return v.filter(function (r) { return r.some(function (c) { return c !== ''; }); }).map(function (r) { var o = {}; h.forEach(function (c, i) { o[c] = r[i]; }); return o; });
}
function heads_(sh, keys) { // tambah kolom bila ada field baru
  var h = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  keys.forEach(function (c) { if (h.indexOf(c) < 0) { h.push(c); sh.getRange(1, h.length).setValue(c); } });
  return h;
}
function put_(sh, row, hd, vals) { var rg = sh.getRange(row, 1, vals.length, hd.length); rg.setNumberFormat('@'); rg.setValues(vals); }

var FN = {
  getAllData: function () { var o = {}; Object.keys(H).forEach(function (k) { o[k] = rows_(k); }); return o; },
  save: function (k, r) {
    chk_(k); if (!r || !r.id) throw new Error('ID kosong');
    return lock_(function () {
      var sh = sh_(k), hd = heads_(sh, Object.keys(r)), v = sh.getDataRange().getValues(), ci = hd.indexOf('id');
      for (var i = 1; i < v.length; i++) {
        if (String(v[i][ci]) === String(r.id)) {
          put_(sh, i + 1, hd, [hd.map(function (c, j) { return r[c] === undefined ? v[i][j] : clean_(r[c]); })]);
          log_('UBAH', k, r.id); return true;
        }
      }
      put_(sh, Math.max(sh.getLastRow(), 1) + 1, hd, [hd.map(function (c) { return clean_(r[c]); })]);
      log_('TAMBAH', k, r.id); return true;
    });
  },
  remove: function (k, id) {
    chk_(k);
    return lock_(function () {
      var sh = sh_(k), v = sh.getDataRange().getValues(), ci = v[0].indexOf('id');
      for (var i = 1; i < v.length; i++) if (String(v[i][ci]) === String(id)) { sh.deleteRow(i + 1); log_('HAPUS', k, id); return true; }
      return false;
    });
  },
  importRows: function (k, rows) {
    chk_(k); if (!rows || !rows.length) return 0; if (rows.length > 3000) throw new Error('Maksimal 3000 baris per impor');
    return lock_(function () {
      var sh = sh_(k), keys = {}; rows.forEach(function (r) { Object.keys(r).forEach(function (c) { keys[c] = 1; }); });
      var hd = heads_(sh, Object.keys(keys));
      put_(sh, Math.max(sh.getLastRow(), 1) + 1, hd, rows.map(function (r) { return hd.map(function (c) { return clean_(r[c]); }); }));
      log_('IMPOR ' + rows.length, k, ''); return rows.length;
    });
  }
};
