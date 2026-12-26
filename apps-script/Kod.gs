/** PORTAL AJK KePAK. Tampal dalam Google Sheet kelab: Extensions > Apps Script. */
var ZON = 'Asia/Kuala_Lumpur';
var BAHAGIAN = ['umum', 'prog', 'akt', 'krit', 'cerita', 'minit', 'carta'];
var LAJUR_AHLI = ['ID', 'Nama', 'Jenis', 'Unit', 'No KP'];
var LAJUR_TRX = ['Jenis', 'No Resit', 'Tarikh', 'Jumlah RM', 'Cara', 'ID Ahli', 'Nama', 'Program', 'Keterangan', 'Pelulus', 'Nama Fail', 'ID Fail', 'Sebab Batal', 'Masa Rekod'];
var LAJUR_TETAPAN = ['Perkara', 'Nilai RM'];
var LAJUR_DATA = ['Bahagian', 'Versi', 'Data'];

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Portal').setTitle('Portal AJK')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}
function onOpen() {
  SpreadsheetApp.getUi().createMenu('KePAK')
    .addItem('1. Sediakan sistem', 'sediakan')
    .addItem('2. Kata laluan KEPAK2027', 'kataLaluanAJK')
    .addItem('3. Kata laluan Bendahari', 'kataLaluanBendahari').addToUi();
}
function sediakan() {
  helaian_('Ahli', LAJUR_AHLI); helaian_('Transaksi', LAJUR_TRX);
  helaian_('Tetapan', LAJUR_TETAPAN); helaian_('Data', LAJUR_DATA); folder_('');
  SpreadsheetApp.getUi().alert('Sistem sedia. Seterusnya, tetapkan dua kata laluan melalui menu KePAK.');
}
function kataLaluanAJK() { tetapKata_('admin', 'KEPAK2027'); }
function kataLaluanBendahari() { tetapKata_('fin', 'Bendahari'); }
function tetapKata_(peranan, nama) {
  var ui = SpreadsheetApp.getUi();
  var r = ui.prompt('Kata laluan baharu untuk ' + nama, 'Sekurang-kurangnya 8 aksara. Jangan guna KEPAK2027.', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  var p = r.getResponseText().trim();
  if (p.length < 8 || p.toUpperCase() === 'KEPAK2027') { ui.alert('Kata laluan terlalu pendek atau mudah diteka. Cuba lagi.'); return; }
  var P = PropertiesService.getScriptProperties(), garam = Utilities.getUuid(), lain = peranan === 'admin' ? 'fin' : 'admin';
  if (P.getProperty('pw_' + lain) && cincang_(p, P.getProperty('garam_' + lain)) === P.getProperty('pw_' + lain)) { ui.alert('Kata laluan ini sudah digunakan untuk akses lain. Pilih yang berbeza.'); return; }
  P.setProperty('garam_' + peranan, garam); P.setProperty('pw_' + peranan, cincang_(p, garam));
  P.setProperty('kunci_' + peranan, Utilities.getUuid());
  ui.alert('Kata laluan ' + nama + ' disimpan. Sesiapa yang sedang log masuk perlu masuk semula.');
}
function cincang_(p, garam) {
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, garam + '|' + p, Utilities.Charset.UTF_8));
}

/* ---------- Log masuk ---------- */
function masuk(pw) {
  var C = CacheService.getScriptCache(), P = PropertiesService.getScriptProperties();
  if (!P.getProperty('pw_admin') && !P.getProperty('pw_fin')) throw new Error('Kata laluan belum ditetapkan. Buka Google Sheet dan guna menu KePAK.');
  var gagal = Number(C.get('gagal') || 0);
  if (gagal >= 15) throw new Error('Terlalu banyak cubaan. Cuba lagi selepas 5 minit.');
  var kena = ['admin', 'fin'].filter(function (r) { return P.getProperty('pw_' + r) && cincang_(String(pw || '').trim(), P.getProperty('garam_' + r)) === P.getProperty('pw_' + r); })[0];
  if (!kena) { C.put('gagal', String(gagal + 1), 300); throw new Error('Kata laluan salah. Cuba lagi.'); }
  var token = Utilities.getUuid() + Utilities.getUuid();
  C.put('t_' + token, kena + '|' + P.getProperty('kunci_' + kena), 21600);
  return { token: token, peranan: kena, data: data_() };
}
function keluar(token) { CacheService.getScriptCache().remove('t_' + token); return true; }
function sah_(token, peranan) {
  var v = CacheService.getScriptCache().get('t_' + token);
  if (!v) throw new Error('Sesi tamat. Sila log masuk semula.');
  var b = v.split('|');
  if (PropertiesService.getScriptProperties().getProperty('kunci_' + b[0]) !== b[1]) throw new Error('Sesi tamat. Sila log masuk semula.');
  if (peranan && b[0] !== peranan) throw new Error('Akses ini tidak dibenarkan untuk tindakan tersebut.');
  return b[0];
}
function muat(token) { sah_(token); return data_(); }

/* ---------- Baca ---------- */
function helaian_(n, lajur) {
  var b = SpreadsheetApp.getActiveSpreadsheet(), h = b.getSheetByName(n);
  if (!h) h = b.insertSheet(n);
  if (h.getLastRow() === 0) { h.getRange(1, 1, 1, lajur.length).setValues([lajur]).setFontWeight('bold'); h.setFrozenRows(1); }
  return h;
}
function baris_(h) { return h.getLastRow() < 2 ? [] : h.getRange(2, 1, h.getLastRow() - 1, h.getLastColumn()).getValues(); }
function tarikh_(v) { return v instanceof Date ? Utilities.formatDate(v, ZON, 'yyyy-MM-dd') : String(v).trim(); }
function hariIni_() { return Utilities.formatDate(new Date(), ZON, 'yyyy-MM-dd'); }
function sen_(v) { var n = Math.round(Number(v) * 100); return isFinite(n) ? n : 0; }
function selamat_(v) { v = String(v == null ? '' : v).slice(0, 500); return /^[=+\-@']/.test(v) ? "'" + v : v; }
function tetapan_() {
  var o = {}; baris_(helaian_('Tetapan', LAJUR_TETAPAN)).forEach(function (r) { o[r[0]] = sen_(r[1]); });
  return { yuran: { Guru: o['Yuran Guru'] || 0, AKP: o['Yuran AKP'] || 0 }, buka: { Tunai: o['Baki Tunai Dibawa'] || 0, Bank: o['Baki Bank Dibawa'] || 0 } };
}
function trx_() {
  return baris_(helaian_('Transaksi', LAJUR_TRX)).filter(function (r) { return r[1]; }).map(function (r) {
    return { k: r[0], no: String(r[1]), t: tarikh_(r[2]), j: sen_(r[3]), cara: r[4], s: String(r[5]), prog: String(r[7]), ket: String(r[8]), lulus: String(r[9]), fail: String(r[10]), fid: String(r[11]), batal: String(r[12]) };
  });
}
/* Nama program daripada lajur Jenis. Ejaan biasa yang tersilap dibetulkan pada paparan sahaja. */
var EJAAN = { 'eletronik': 'Elektronik', 'elektrtik': 'Elektrik', 'binaan banggunan': 'Binaan Bangunan', 'permesinan industri': 'Pemesinan Industri' };
function program_(r) {
  var j = String(r[2]).trim().replace(/\s+/g, ' '), u = String(r[3] || '').trim();
  if (j.toUpperCase() === 'AKP') return 'AKP';
  if (!j || j.toLowerCase() === 'guru') j = u || 'Belum ditetapkan';
  return EJAAN[j.toLowerCase()] || j;
}
/* No KP tidak pernah dihantar ke portal. */
function ahli_() {
  return baris_(helaian_('Ahli', LAJUR_AHLI)).filter(function (r) { return r[0] && r[1]; }).map(function (r) {
    var p = program_(r); return { id: String(r[0]), nama: String(r[1]).trim(), jenis: p === 'AKP' ? 'AKP' : 'Guru', unit: p };
  });
}
function data_() {
  var t = tetapan_(), o = { yuran: t.yuran, buka: t.buka, staf: ahli_(), trx: trx_(), versi: {} };
  BAHAGIAN.forEach(function (b) { o[b] = []; o.versi[b] = 0; });
  baris_(helaian_('Data', LAJUR_DATA)).forEach(function (r) {
    if (BAHAGIAN.indexOf(r[0]) < 0) return;
    o.versi[r[0]] = Number(r[1]) || 0; o[r[0]] = JSON.parse(r.slice(2).map(function (x) { return String(x).replace(/^~/, ''); }).join('') || '[]');
  });
  return o;
}

/* ---------- Tulis: KEPAK2027 ---------- */
function kunci_(f) {
  var L = LockService.getScriptLock(); L.waitLock(20000);
  try { var r = f(); SpreadsheetApp.flush(); return r; } finally { L.releaseLock(); }
}
function simpanBahagian(token, b, isi, versi) {
  sah_(token, 'admin');
  if (BAHAGIAN.indexOf(b) < 0 || !Array.isArray(isi)) throw new Error('Data tidak sah.');
  return kunci_(function () {
    var h = helaian_('Data', LAJUR_DATA), R = baris_(h), i = R.map(function (r) { return r[0]; }).indexOf(b), kini = i < 0 ? 0 : Number(R[i][1]) || 0;
    if (kini !== Number(versi)) throw new Error('AJK lain baru sahaja mengubah bahagian ini. Paparan dikemas kini, sila cuba semula.');
    var s = JSON.stringify(isi), P = [], brs = i < 0 ? h.getLastRow() + 1 : i + 2;
    if (s.length > 900000) throw new Error('Data bahagian ini terlalu besar.');
    for (var k = 0; k < s.length; k += 40000) P.push('~' + s.substr(k, 40000));
    if (h.getMaxColumns() < P.length + 2) h.insertColumnsAfter(h.getMaxColumns(), P.length + 2 - h.getMaxColumns());
    h.getRange(brs, 1, 1, h.getMaxColumns()).clearContent();
    h.getRange(brs, 1, 1, P.length + 2).setValues([[b, kini + 1].concat(P)]);
    return kini + 1;
  });
}

/* ---------- Tulis: Bendahari ---------- */
function simpanTetapan(token, yuran, buka) {
  sah_(token, 'fin');
  var v = [yuran.Guru, yuran.AKP, buka.Tunai, buka.Bank];
  if (v.some(function (x) { return !(Number(x) >= 0) || x % 1; }) || !v[0] || !v[1]) throw new Error('Jumlah tidak sah.');
  return kunci_(function () {
    helaian_('Tetapan', LAJUR_TETAPAN).getRange(2, 1, 4, 2).setValues([['Yuran Guru', v[0] / 100], ['Yuran AKP', v[1] / 100], ['Baki Tunai Dibawa', v[2] / 100], ['Baki Bank Dibawa', v[3] / 100]]);
    return true;
  });
}
function tambahAhli(token, x) {
  sah_(token, 'fin');
  var kp = String(x.kp || '').replace(/\D/g, '');
  if (!String(x.nama || '').trim() || !String(x.unit || '').trim() || kp.length !== 12) throw new Error('Nama dan no. KP 12 digit diperlukan.');
  return kunci_(function () {
    var h = helaian_('Ahli', LAJUR_AHLI);
    if (baris_(h).some(function (r) { return String(r[4]).replace(/\D/g, '') === kp; })) throw new Error('No. KP ini sudah ada dalam senarai ahli.');
    h.getRange(h.getLastRow() + 1, 1, 1, 5).setNumberFormat('@').setValues([[selamat_(x.id), selamat_(x.nama), selamat_(x.unit), '', kp]]);
    return true;
  });
}
function rekodTransaksi(token, x, fail) {
  sah_(token, 'fin');
  var no = String(x.no || '').trim().toUpperCase(), j = Number(x.j);
  if (['Yuran', 'Sumbangan', 'Belanja'].indexOf(x.k) < 0 || !no || !(j > 0) || j % 1) throw new Error('Maklumat transaksi tidak lengkap.');
  if (['Tunai', 'Bank'].indexOf(x.cara) < 0 || !/^\d{4}-\d\d-\d\d$/.test(x.t) || x.t > hariIni_()) throw new Error('Tarikh atau cara bayaran tidak sah.');
  if (!fail || !fail.b64) throw new Error('Resit wajib dilampirkan.');
  return kunci_(function () {
    var T = trx_(), nama = '';
    if (T.some(function (y) { return y.no.toUpperCase() === no; })) throw new Error('No. resit ' + no + ' sudah direkod. Semak buku resit.');
    var H = T.filter(function (y) { return !y.batal; }), S = tetapan_();
    if (x.k === 'Yuran') {
      var a = ahli_().filter(function (y) { return y.id === x.s; })[0]; if (!a) throw new Error('Ahli tidak dijumpai.');
      nama = a.nama;
      var baki = S.yuran[a.jenis] - H.filter(function (y) { return y.k === 'Yuran' && y.s === a.id; }).reduce(function (n, y) { return n + y.j; }, 0);
      if (j > baki) throw new Error('Jumlah melebihi baki yuran ahli ini.');
    }
    if (x.k === 'Belanja') {
      var ada = H.filter(function (y) { return y.cara === x.cara; }).reduce(function (n, y) { return n + (y.k === 'Belanja' ? -y.j : y.j); }, S.buka[x.cara]);
      if (j > ada) throw new Error('Baki ' + x.cara.toLowerCase() + ' tidak mencukupi.');
    }
    var f = simpanFail_(fail, 'Resit', no + ' ');
    var h = helaian_('Transaksi', LAJUR_TRX), b = h.getLastRow() + 1;
    h.getRange(b, 2, 1, 2).setNumberFormat('@');
    h.getRange(b, 1, 1, 14).setValues([[x.k, selamat_(no), x.t, j / 100, x.cara, x.k === 'Yuran' ? x.s : '', selamat_(nama), selamat_(x.prog), selamat_(x.ket), selamat_(x.lulus), selamat_(f.n), f.id, '', new Date()]]);
    return f;
  });
}
function batalTransaksi(token, no, sebab) {
  sah_(token, 'fin');
  if (!String(sebab || '').trim()) throw new Error('Sebab pembatalan diperlukan.');
  return kunci_(function () {
    var h = helaian_('Transaksi', LAJUR_TRX), i = baris_(h).map(function (r) { return String(r[1]); }).indexOf(String(no));
    if (i < 0) throw new Error('Transaksi tidak dijumpai.');
    if (h.getRange(i + 2, 13).getValue()) throw new Error('Transaksi ini sudah dibatalkan.');
    h.getRange(i + 2, 13).setValue(selamat_(sebab)); return true;
  });
}

/* ---------- Fail di Google Drive ---------- */
function folder_(sub) {
  var P = PropertiesService.getScriptProperties(), id = P.getProperty('folder'), f;
  if (id) f = DriveApp.getFolderById(id); else { f = DriveApp.createFolder('KePAK Portal (jangan kongsi)'); P.setProperty('folder', f.getId()); }
  if (!sub) return f;
  var c = f.getFoldersByName(sub); return c.hasNext() ? c.next() : f.createFolder(sub);
}
function simpanFail_(x, sub, awal) {
  var B = Utilities.base64Decode(x.b64);
  if (B.length > 10 * 1024 * 1024) throw new Error('Fail melebihi 10 MB.');
  var n = String(x.n || 'fail').replace(/[\\\/:*?"<>|]/g, ' ').slice(-90);
  return { n: n, id: folder_(sub).createFile(Utilities.newBlob(B, x.mime || 'application/octet-stream', awal + n)).getId() };
}
function muatNaik(token, sub, x) {
  sah_(token, 'admin');
  if (['Gambar Aktiviti', 'Bahan Program', 'Minit Mesyuarat'].indexOf(sub) < 0) throw new Error('Folder tidak sah.');
  return simpanFail_(x, sub, '');
}
function ambilFail(token, id) {
  sah_(token);
  var f = DriveApp.getFileById(id), akar = folder_('').getId(), p = f.getParents(), ok = false;
  while (p.hasNext()) { var q = p.next().getParents(); while (q.hasNext()) if (q.next().getId() === akar) ok = true; }
  if (!ok) throw new Error('Fail tidak dibenarkan.');
  var b = f.getBlob(); return { n: f.getName(), mime: b.getContentType(), b64: Utilities.base64Encode(b.getBytes()) };
}

/* ---------- Pintu masuk untuk laman di GitHub Pages ---------- */
var DIBENARKAN = { masuk: masuk, keluar: keluar, muat: muat, simpanBahagian: simpanBahagian, simpanTetapan: simpanTetapan, tambahAhli: tambahAhli, rekodTransaksi: rekodTransaksi, batalTransaksi: batalTransaksi, muatNaik: muatNaik, ambilFail: ambilFail };
function doPost(e) {
  var o;
  try {
    var r = JSON.parse(e.postData.contents);
    if (!Object.prototype.hasOwnProperty.call(DIBENARKAN, r.f)) throw new Error('Permintaan tidak dibenarkan.');
    o = { ok: true, data: DIBENARKAN[r.f].apply(null, r.a || []) };
  } catch (x) { o = { ok: false, ralat: String(x && x.message || x) }; }
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
