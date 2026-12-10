/*****************************************************************
 * PORTAL KARYAWAN - Backend Google Apps Script (Web app)
 * Deploy: Execute as "Me", Who has access "Anyone".
 * Langkah awal: jalankan setup() SEKALI dari editor Apps Script.
 * Kode ditulis ES5 agar aman di runtime mana pun.
 *****************************************************************/

// ====================== KONFIGURASI ======================
var TZ = 'Asia/Jakarta';
var HAPUS_HARI = 365;               // foto lebih tua dari ini dihapus otomatis (ubah sesuai kebijakan; 320 bila perlu)
var JATAH_CUTI_TAHUNAN = 12;        // jatah cuti per tahun (hari kerja)
var HRD_EMAIL = 'hrdpiksma@gmail.com';   // Manager HRD (validasi akhir cuti; juga dideteksi dari Jabatan)
var HRD_EMAILS = ['hrdpiksma@gmail.com', 'ferikrisdianto@wwwhumanresource.com'];
var KEUANGAN_EMAIL = '';                 // Opsional: email Manager Keuangan (otomatis terdeteksi dari Jabatan "Manager Keuangan")
var ANGGOTA_KEUANGAN_NAMA = ['devita istasari', 'irdhina']; // Anggota keuangan yang menerima notifikasi pengajuan Reimburse
var ANGGOTA_KEUANGAN_EMAILS = [];        // Opsional: email tambahan anggota keuangan
var NAMA_FOLDER = 'Foto Portal';
var NAMA_FOLDER_PROFIL = 'Foto Profil';  // subfolder: tidak ikut dihapus otomatis
var SCAN_BARIS = 1500;              // jumlah baris terbaru yang dipindai per sheet
var MAKS_FOTO_BYTE = 600 * 1024;
var MAKS_FOTO_PER_FORM = 10;        // kuota maksimal foto per pengajuan (Dinas Luar, Reimburse, Pengaduan, Saran Masukan)
var MAKS_GAGAL_LOGIN = 5;
var BLOKIR_DETIK = 900;
var MIN_SANDI = 6;
var BATAS_REIMBURSE_HARI = 1;       // maksimal 24 jam setelah tanggal Dinas Luar (hari H dan H+1)
var MIN_HARI_RESIGN = 21;

var S_KARYAWAN = 'Karyawan';
var S_KENDARAAN = 'KENDARAAN_OPERASIONAL';
var S_LIBUR = 'Hari Libur';
var S_LOG = 'Log Aktivitas';
var S_RESET = 'Reset Akun';

var KARYAWAN_HEADERS = ['Nama', 'Email', 'Jabatan', 'Divisi', 'Atasan Langsung', 'Aktif', 'Jatah Cuti', 'Foto Profil', 'Sandi (hash)', 'ID Perangkat', 'Status Akun', 'Update Sandi Terakhir'];
var LOG_HEADERS = ['Waktu', 'Email', 'Nama', 'Aksi', 'Detail'];
var RESET_HEADERS = ['ID', 'Waktu', 'Email', 'Nama', 'Alasan', 'Status', 'Diproses Oleh', 'Waktu Proses', 'Catatan'];

var KENDARAAN_AWAL = ['N 1206 HS', 'N 1294 GS', 'N 1231 FS', 'N 1459 FO', 'N 1465 HX', 'N 1341 EO', 'N 1283 FM', 'N 1571 GC', 'N 1596 GG', 'N 1698 EN', 'N 1566 GW', 'N 1496 AG', 'N 2146 EAV', 'Kendaraan Pribadi'];

var VAL = ['Validasi', 'Divalidasi Oleh', 'Waktu Validasi', 'Catatan Validasi'];
var REKOM = ['Rekomendasi Co.Leader', 'Direkomendasi Oleh', 'Waktu Rekomendasi'];
var FORMS = {
  'Dinas Luar': { validasi: true, headers: ['ID', 'Waktu', 'Email', 'Nama', 'Latitude', 'Longitude', 'Akurasi (m)', 'Nama Ruas', 'Kecamatan', 'Kendaraan', 'Keterangan Dinas', 'Foto'].concat(VAL) },
  'Reimburse': { validasi: true, headers: ['ID', 'Waktu', 'Email', 'Nama', 'Tanggal Dinas', 'Nama Dinas', 'Nama Ruas', 'Uang Operasional (Kasir)', 'Uang Pribadi Terpakai', 'Catatan', 'Foto Nota'].concat(REKOM, VAL) },
  'Cuti': { validasi: true, headers: ['ID', 'Waktu', 'Email', 'Nama', 'Tanggal Mulai', 'Tanggal Selesai', 'Jumlah Hari', 'Alasan'].concat(REKOM, VAL, ['Jatah Dipotong']) },
  'Resign': { validasi: true, headers: ['ID', 'Waktu', 'Email', 'Nama', 'Tanggal Efektif', 'Alasan', 'Komunikasi Co.Leader'].concat(VAL) },
  'Pengaduan': { validasi: true, headers: ['ID', 'Waktu', 'Email', 'Nama', 'Isi Pengaduan', 'Anonim', 'Foto'].concat(VAL) },
  'Saran Masukan': { validasi: false, headers: ['ID', 'Waktu', 'Email', 'Nama', 'Isi Saran', 'Foto'] }
};
var URUTAN_FORM = ['Dinas Luar', 'Reimburse', 'Cuti', 'Resign', 'Pengaduan', 'Saran Masukan'];
var KOL_ANGKA = { 'Latitude': '0.########', 'Longitude': '0.########', 'Akurasi (m)': '0', 'Uang Operasional (Kasir)': '#,##0', 'Uang Pribadi Terpakai': '#,##0', 'Jumlah Hari': '0' };
var KOL_TEKS_TANGGAL = ['Waktu', 'Tanggal Dinas', 'Tanggal Mulai', 'Tanggal Selesai', 'Tanggal Efektif', 'Waktu Validasi', 'Waktu Rekomendasi'];

// ====================== ERROR & UTILITAS ======================
function ApiError(message, code) { this.name = 'ApiError'; this.message = message; this.code = code || ''; }
ApiError.prototype = Object.create(Error.prototype);
ApiError.prototype.constructor = ApiError;

var _ss = null;
var _usersMemo = null;

function getSS() {
  if (_ss) return _ss;
  var id = PropertiesService.getScriptProperties().getProperty('SS_ID');
  _ss = id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActiveSpreadsheet();
  if (!_ss) throw new ApiError('Spreadsheet tidak ditemukan. Pasang skrip lewat Ekstensi > Apps Script dari Google Sheets, lalu jalankan setup().');
  return _ss;
}

function json(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
function trimCell(v) { return String(v == null ? '' : v).replace(/[\u00A0\u200B-\u200D\uFEFF]/g, '').trim(); }
function lower(v) { return trimCell(v).replace(/\s+/g, ' ').toLowerCase(); }
function normEmail(v) {
  var s = String(v == null ? '' : v).replace(/[\s\u00A0\u200B-\u200D\uFEFF]+/g, '').toLowerCase();
  var m = /<([^<>@\s]+@[^<>@\s]+)>/.exec(s);
  return m ? m[1] : s;
}
function txt(v, maks) {
  var s = String(v == null ? '' : v).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '').trim();
  return s.length > maks ? s.slice(0, maks) : s;
}
function nowStr(d) { return Utilities.formatDate(d || new Date(), TZ, 'yyyy-MM-dd HH:mm:ss'); }
function todayStr(d) { return Utilities.formatDate(d || new Date(), TZ, 'yyyy-MM-dd'); }

function cekTgl(s) {
  s = String(s || '').trim();
  var m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(s);
  if (!m) return null;
  var d = new Date(Date.UTC(+m[1], +m[2] - 1, +m[3]));
  if (d.getUTCFullYear() !== +m[1] || d.getUTCMonth() !== +m[2] - 1 || d.getUTCDate() !== +m[3]) return null;
  return s;
}
function utcMs(s) { var p = s.split('-'); return Date.UTC(+p[0], +p[1] - 1, +p[2]); }
function selisihHari(a, b) { return Math.round((utcMs(b) - utcMs(a)) / 86400000); }

// Waktu pengajuan: pakai jam HP bila wajar (data antrean offline), selain itu jam server
function waktuEfektif(str, now) {
  var m = /^(\d{4}-\d{2}-\d{2}) (\d{2}:\d{2}:\d{2})$/.exec(String(str || ''));
  if (!m || !cekTgl(m[1])) return now;
  var t = new Date(m[1] + 'T' + m[2] + '+07:00');
  if (isNaN(t.getTime())) return now;
  var sel = now.getTime() - t.getTime();
  if (sel < -10 * 60000 || sel > 14 * 86400000) return now;
  return t;
}

function hitungHariKerja(mulai, selesai, libur) {
  var a = utcMs(mulai), b = utcMs(selesai);
  if (b < a) return 0;
  if ((b - a) / 86400000 > 366) throw new ApiError('Rentang cuti maksimal 1 tahun.');
  var set = {};
  (libur || []).forEach(function (x) { set[x] = true; });
  var n = 0;
  for (var t = a; t <= b; t += 86400000) {
    var d = new Date(t);
    var w = d.getUTCDay();
    if (w === 0 || w === 6) continue;
    if (set[Utilities.formatDate(d, 'UTC', 'yyyy-MM-dd')]) continue;
    n++;
  }
  return n;
}

function sha256Hex(s) {
  var b = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s, Utilities.Charset.UTF_8);
  return b.map(function (x) { var h = (x < 0 ? x + 256 : x).toString(16); return h.length < 2 ? '0' + h : h; }).join('');
}
function garam() {
  var p = PropertiesService.getScriptProperties();
  var g = p.getProperty('SALT');
  if (!g) { g = Utilities.getUuid() + Utilities.getUuid(); p.setProperty('SALT', g); }
  return g;
}
function hashSandi(email, sandi) { return sha256Hex(garam() + '|s|' + email + '|' + sandi); }
function hashPerangkat(id) { return sha256Hex(garam() + '|d|' + id); }

function denganKunci(fn) {
  var lock = LockService.getScriptLock();
  try { lock.waitLock(25000); } catch (e) { throw new ApiError('Server sedang sibuk. Coba lagi sebentar lagi.'); }
  try { return fn(); } finally { lock.releaseLock(); }
}

function ensureLogSheet() {
  var ss = getSS();
  var sh = ss.getSheetByName(S_LOG);
  if (!sh) {
    sh = ss.insertSheet(S_LOG);
    sh.getRange(1, 1, 1, LOG_HEADERS.length).setValues([LOG_HEADERS]);
    gayaHeader(sh, LOG_HEADERS.length);
    sh.getRange('A2:E').setNumberFormat('@');
  } else {
    var cur = bacaHeader(sh);
    if (!cur.length) {
      sh.getRange(1, 1, 1, LOG_HEADERS.length).setValues([LOG_HEADERS]);
      gayaHeader(sh, LOG_HEADERS.length);
    } else {
      pastikanKolomSheet(sh, LOG_HEADERS);
      gayaHeader(sh, bacaHeader(sh).length);
    }
  }
  return sh;
}

function catatLog(email, aksi, detail, namaOpt) {
  try {
    var sh = ensureLogSheet();
    var headers = bacaHeader(sh);
    var nama = trimCell(namaOpt);
    if (!nama && email && email !== 'sistem') {
      try {
        var u = findUser(email);
        if (u) nama = String(u['Nama'] || '');
      } catch (ex) {}
    }
    var map = {
      'Waktu': nowStr(),
      'Email': String(email || ''),
      'Nama': nama,
      'Aksi': String(aksi || ''),
      'Detail': String(detail || '').slice(0, 300)
    };
    var row = sh.getLastRow() + 1;
    var rng = sh.getRange(row, 1, 1, headers.length);
    rng.setNumberFormats([headers.map(function () { return '@'; })]);
    rng.setValues([headers.map(function (h) { return map.hasOwnProperty(h) ? map[h] : ''; })]);
  } catch (e) {
    console.error('catatLog error: ' + (e && e.message ? e.message : e));
  }
}

function colLetter(n) {
  var s = '';
  while (n > 0) { var m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
  return s;
}

// ====================== AKSES SHEET (BERDASARKAN NAMA HEADER) ======================
function sheetWajib(name) {
  var s = getSS().getSheetByName(name);
  if (!s) throw new ApiError('Sheet "' + name + '" belum ada. Jalankan setup() di Apps Script.');
  return s;
}
function bacaHeader(sh) {
  var n = sh.getLastColumn();
  if (n < 1) return [];
  return sh.getRange(1, 1, 1, n).getValues()[0].map(function (h) { return String(h).trim(); });
}
// Tambahkan kolom baru yang belum ada (mis. kolom Rekomendasi Co.Leader pada Reimburse lama) tanpa menghapus data
function pastikanKolomSheet(sh, expectedHeaders) {
  var cur = bacaHeader(sh);
  var added = false;
  expectedHeaders.forEach(function (h) {
    if (cur.indexOf(h) < 0) {
      var col = sh.getLastColumn() + 1;
      var hdrCell = sh.getRange(1, col);
      hdrCell.setValue(h).setFontWeight('bold').setBackground('#1565c0').setFontColor('#ffffff');
      var L = colLetter(col), rng = sh.getRange(L + '2:' + L);
      rng.setNumberFormat(KOL_ANGKA[h] || '@');
      if (h === 'Validasi') rng.setDataValidation(aturanDaftar(['Menunggu', 'Disetujui', 'Ditolak']));
      if (h === 'Rekomendasi Co.Leader') rng.setDataValidation(aturanDaftar(['Menunggu', 'Direkomendasikan', 'Ditolak', 'Dilewati']));
      cur.push(h);
      added = true;
    }
  });
  return added ? bacaHeader(sh) : cur;
}
function cellStr(v) {
  if (v instanceof Date) {
    var s = Utilities.formatDate(v, TZ, 'yyyy-MM-dd HH:mm:ss');
    return s.replace(' 00:00:00', '');
  }
  return v;
}
function rowObj(headers, arr) {
  var o = {};
  for (var i = 0; i < headers.length; i++) { if (headers[i]) o[headers[i]] = cellStr(arr[i]); }
  return o;
}
function bacaTerakhir(sh, n) {
  var headers = bacaHeader(sh), last = sh.getLastRow(), rows = [];
  if (last >= 2 && headers.length) {
    var start = Math.max(2, last - n + 1);
    var vals = sh.getRange(start, 1, last - start + 1, headers.length).getValues();
    for (var i = 0; i < vals.length; i++) {
      var o = rowObj(headers, vals[i]);
      if (o['ID'] || o['Email']) rows.push({ row: start + i, v: o });
    }
  }
  return { headers: headers, rows: rows };
}
function cariBarisId(sh, headers, id) {
  var c = headers.indexOf('ID') + 1, last = sh.getLastRow();
  if (c < 1 || last < 2) return 0;
  var f = sh.getRange(2, c, last - 1, 1).createTextFinder(id).matchEntireCell(true).matchCase(true).findNext();
  return f ? f.getRow() : 0;
}
function setCells(sh, headers, row, map) {
  Object.keys(map).forEach(function (k) {
    var c = headers.indexOf(k) + 1;
    if (c > 0) {
      var rng = sh.getRange(row, c);
      rng.setNumberFormat(KOL_ANGKA[k] || '@');
      rng.setValue(map[k]);
    }
  });
}
function aturanDaftar(list) {
  return SpreadsheetApp.newDataValidation().requireValueInList(list, true).setAllowInvalid(false).build();
}
function tambahBaris(sh, headers, vals) {
  var row = sh.getLastRow() + 1;
  if (row > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 50);
  var rng = sh.getRange(row, 1, 1, headers.length);
  rng.setNumberFormats([headers.map(function (h) { return KOL_ANGKA[h] || '@'; })]);
  rng.setValues([headers.map(function (h) { return vals.hasOwnProperty(h) ? vals[h] : ''; })]);
  var cV = headers.indexOf('Validasi') + 1, cR = headers.indexOf('Rekomendasi Co.Leader') + 1;
  if (cV > 0) sh.getRange(row, cV).setDataValidation(aturanDaftar(['Menunggu', 'Disetujui', 'Ditolak']));
  if (cR > 0) sh.getRange(row, cR).setDataValidation(aturanDaftar(['Menunggu', 'Direkomendasikan', 'Ditolak', 'Dilewati']));
  return row;
}

// ====================== DATA KARYAWAN ======================
function loadUsers() {
  if (_usersMemo) return _usersMemo;
  var sh = sheetWajib(S_KARYAWAN), headers = bacaHeader(sh), last = sh.getLastRow(), list = [];
  if (last >= 2) {
    var vals = sh.getRange(2, 1, last - 1, headers.length).getValues();
    for (var i = 0; i < vals.length; i++) {
      var o = rowObj(headers, vals[i]);
      o._row = i + 2;
      if (o['Email']) list.push(o);
    }
  }
  _usersMemo = { sh: sh, headers: headers, list: list };
  return _usersMemo;
}
function findUser(email) {
  var e = normEmail(email), L = loadUsers().list;
  for (var i = 0; i < L.length; i++) { if (normEmail(L[i]['Email']) === e) return L[i]; }
  return null;
}
function ensureKaryawanCols() {
  var U = loadUsers(), missing = false;
  KARYAWAN_HEADERS.forEach(function (h) {
    if (U.headers.indexOf(h) < 0) {
      var col = U.sh.getLastColumn() + 1;
      U.sh.getRange(1, col).setValue(h).setFontWeight('bold').setBackground('#1565c0').setFontColor('#ffffff');
      var L = colLetter(col);
      if (h !== 'Jatah Cuti') U.sh.getRange(L + '2:' + L).setNumberFormat('@');
      missing = true;
    }
  });
  if (missing) { _usersMemo = null; U = loadUsers(); }
  return U;
}
function setUserCell(u, kolom, nilai) {
  var U = ensureKaryawanCols(), c = U.headers.indexOf(kolom) + 1;
  if (c < 1) throw new ApiError('Kolom "' + kolom + '" belum ada di sheet Karyawan. Jalankan setup().');
  var rng = U.sh.getRange(u._row, c);
  if (kolom !== 'Jatah Cuti') rng.setNumberFormat('@');
  rng.setValue(nilai);
  _usersMemo = null;
}
function labelStatusAkun(u) {
  if (isNonaktif(u)) return 'Nonaktif';
  if (!trimCell(u['Sandi (hash)'])) return 'Belum Daftar / Siap Daftar Ulang';
  if (!trimCell(u['ID Perangkat'])) return 'Terdaftar (Menunggu Ikat HP)';
  return 'Aktif & Terikat HP';
}
function syncUserMeta(email, sandiLogLabel) {
  try {
    var u = findUser(email);
    if (!u) return;
    var U = ensureKaryawanCols();
    if (U.headers.indexOf('Status Akun') >= 0) setUserCell(u, 'Status Akun', labelStatusAkun(u));
    if (sandiLogLabel) {
      u = findUser(email);
      if (u && U.headers.indexOf('Update Sandi Terakhir') >= 0) {
        setUserCell(u, 'Update Sandi Terakhir', nowStr() + ' (' + sandiLogLabel + ')');
      }
    }
  } catch (e) {}
}
function isNonaktif(u) { return lower(u['Aktif']) === 'tidak'; }
function isCoLeader(u) { return /co[\s.\-]*leader/i.test(String(u['Jabatan'] || '')); }
function isHRD(u) {
  var em = normEmail(u['Email']);
  for (var i = 0; i < HRD_EMAILS.length; i++) {
    if (em === normEmail(HRD_EMAILS[i])) return true;
  }
  var jab = String(u['Jabatan'] || '');
  return /\b(mgr|manag?er|manajer|kepala|head)[\s.\-]*(hrd|hr|human\s*resource)\b|\b(hrd|human\s*resource)[\s.\-]*(mgr|manag?er|manajer|kepala|head)\b/i.test(jab);
}
function isKeuangan(u) {
  var jab = String(u['Jabatan'] || '');
  return (!!KEUANGAN_EMAIL && normEmail(u['Email']) === normEmail(KEUANGAN_EMAIL)) ||
    /\b(mgr|manag?er|manajer|kepala|head)[\s.\-]*(keuangan|finance|accounting)\b|\b(keuangan|finance|accounting)[\s.\-]*(mgr|manag?er|manajer)\b/i.test(jab);
}
function isAnggotaKeuangan(u) {
  if (isKeuangan(u)) return false;
  var em = normEmail(u['Email']);
  for (var i = 0; i < ANGGOTA_KEUANGAN_EMAILS.length; i++) {
    if (em === normEmail(ANGGOTA_KEUANGAN_EMAILS[i])) return true;
  }
  var nm = lower(u['Nama']);
  for (var j = 0; j < ANGGOTA_KEUANGAN_NAMA.length; j++) {
    var target = lower(ANGGOTA_KEUANGAN_NAMA[j]);
    if (target && (nm === target || nm.indexOf(target + ' ') === 0 || (' ' + nm + ' ').indexOf(' ' + target + ' ') >= 0)) return true;
  }
  var jab = lower(u['Jabatan']);
  return /\b(staf|staff|anggota|admin|kasir)[\s.\-]*(keuangan|finance|accounting)\b|\b(keuangan|finance|accounting)[\s.\-]*(staf|staff|anggota|admin)\b/.test(jab);
}
function canValidate(u) { return isCoLeader(u) || isHRD(u) || isKeuangan(u); }
function canSeeNotif(u) { return canValidate(u) || isAnggotaKeuangan(u); }
function sisaCuti(u) {
  var raw = String(u['Jatah Cuti'] == null ? '' : u['Jatah Cuti']).trim();
  var n = Number(raw);
  return raw === '' || isNaN(n) ? JATAH_CUTI_TAHUNAN : n;
}
function isAtasanDari(atasan, pengaju) {
  var a = lower(pengaju['Atasan Langsung']);
  var emAtasan = normEmail(atasan['Email']);
  var nmAtasan = lower(atasan['Nama']);
  var divAtasan = lower(atasan['Divisi']);
  var divPengaju = lower(pengaju['Divisi']);
  var sameDiv = !!divAtasan && !!divPengaju && divAtasan === divPengaju;

  if (a) {
    if (a === emAtasan || a === nmAtasan) return true;
    // Jika admin mengisi kolom Atasan Langsung dengan nama jabatan (mis. "Co.Leader") pada divisi yang sama
    if (sameDiv && a === lower(atasan['Jabatan'])) return true;
    return false;
  }
  // Fallback bila kolom Atasan Langsung belum diisi: Co.Leader di divisi yang sama
  return isCoLeader(atasan) && sameDiv;
}
function cariAtasan(u) {
  var L = loadUsers().list;
  // Prioritaskan kecocokan eksplisit Email / Nama pada kolom Atasan Langsung
  var a = lower(u['Atasan Langsung']);
  if (a) {
    for (var i = 0; i < L.length; i++) {
      if (normEmail(L[i]['Email']) !== normEmail(u['Email']) && !isNonaktif(L[i]) &&
          (a === normEmail(L[i]['Email']) || a === lower(L[i]['Nama']))) {
        return L[i];
      }
    }
  }
  for (var j = 0; j < L.length; j++) {
    if (normEmail(L[j]['Email']) !== normEmail(u['Email']) && !isNonaktif(L[j]) && isAtasanDari(L[j], u)) return L[j];
  }
  return null;
}

function authUser(req, email) {
  var u = findUser(email);
  if (!u) throw new ApiError('Email tidak terdaftar di data Karyawan.', 'AUTH');
  if (isNonaktif(u)) throw new ApiError('Akun dinonaktifkan. Hubungi HRD.', 'INACTIVE');
  if (!trimCell(u['Sandi (hash)'])) throw new ApiError('Akun belum didaftarkan. Silakan daftar terlebih dahulu.', 'NOREG');
  var dev = trimCell(u['ID Perangkat']);
  if (!dev) throw new ApiError('Ikatan perangkat telah direset. Silakan masuk kembali dengan sandi.', 'DEVICE');
  var id = String(req.deviceId || '');
  if (id.length < 16 || dev !== hashPerangkat(id)) throw new ApiError('Akun ini terikat ke smartphone lain. Hubungi HRD untuk mereset perangkat.', 'DEVICE');
  return u;
}

function userView(u, fotoRefKlien) {
  var ref = String(u['Foto Profil'] || '');
  var v = {
    nama: String(u['Nama']), email: normEmail(u['Email']), jabatan: String(u['Jabatan'] || ''),
    divisi: String(u['Divisi'] || ''), atasan: String(u['Atasan Langsung'] || ''),
    sisaCuti: sisaCuti(u), jatahTahunan: JATAH_CUTI_TAHUNAN,
    isCoLeader: isCoLeader(u), isHRD: isHRD(u), isKeuangan: isKeuangan(u),
    isAnggotaKeuangan: isAnggotaKeuangan(u),
    canNotifKeuangan: isKeuangan(u) || isAnggotaKeuangan(u),
    canValidasi: canValidate(u), fotoRef: ref
  };
  if (ref !== String(fotoRefKlien || '')) v.fotoData = ref ? ambilFotoData(ref) : '';
  return v;
}

function listKendaraan() {
  var sh = getSS().getSheetByName(S_KENDARAAN), out = [];
  if (sh && sh.getLastRow() >= 2) {
    sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().forEach(function (r) {
      var s = String(r[0] || '').trim();
      if (s && out.indexOf(s) < 0) out.push(s);
    });
  }
  return out.length ? out : KENDARAAN_AWAL.slice();
}
function listLibur() {
  var sh = getSS().getSheetByName(S_LIBUR), out = [];
  if (sh && sh.getLastRow() >= 2) {
    sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().forEach(function (r) {
      var s = cekTgl(String(cellStr(r[0])).slice(0, 10));
      if (s && out.indexOf(s) < 0) out.push(s);
    });
  }
  return out;
}

// ====================== FOTO (DRIVE) ======================
function folderFoto() {
  var p = PropertiesService.getScriptProperties(), id = p.getProperty('FOLDER_ID'), f = null;
  if (id) { try { f = DriveApp.getFolderById(id); } catch (e) { f = null; } }
  if (!f) {
    var it = DriveApp.getFoldersByName(NAMA_FOLDER);
    f = it.hasNext() ? it.next() : DriveApp.createFolder(NAMA_FOLDER);
    p.setProperty('FOLDER_ID', f.getId());
  }
  return f;
}
function folderProfil() {
  var induk = folderFoto(), it = induk.getFoldersByName(NAMA_FOLDER_PROFIL);
  return it.hasNext() ? it.next() : induk.createFolder(NAMA_FOLDER_PROFIL);
}
function simpanFoto(dataUrl, nama, folder) {
  var m = /^data:image\/jpeg;base64,([A-Za-z0-9+\/=]+)$/.exec(String(dataUrl || ''));
  if (!m) throw new ApiError('Format foto tidak valid (harus JPEG).');
  var bytes = Utilities.base64Decode(m[1]);
  if (bytes.length > MAKS_FOTO_BYTE) throw new ApiError('Ukuran foto terlalu besar.');
  if (bytes.length < 4 || bytes[0] !== -1 || bytes[1] !== -40) throw new ApiError('Berkas bukan gambar JPEG yang valid.');
  var file = (folder || folderFoto()).createFile(Utilities.newBlob(bytes, 'image/jpeg', nama + '.jpg'));
  try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}
  return 'https://drive.google.com/file/d/' + file.getId() + '/view';
}
function idDariUrl(url) {
  var m = /\/d\/([A-Za-z0-9_\-]+)/.exec(String(url || '')) || /[?&]id=([A-Za-z0-9_\-]+)/.exec(String(url || ''));
  return m ? m[1] : '';
}
function ambilFotoData(url) {
  try {
    var id = idDariUrl(url);
    if (!id) return '';
    var blob = DriveApp.getFileById(id).getBlob(), bytes = blob.getBytes();
    if (bytes.length > 150 * 1024) return '';
    var mime = String(blob.getContentType() || 'image/jpeg');
    if (mime !== 'image/png' && mime !== 'image/jpeg') mime = 'image/jpeg';
    return 'data:' + mime + ';base64,' + Utilities.base64Encode(bytes);
  } catch (e) { return ''; }
}

// Dijalankan trigger harian
function hapusFotoLama() {
  var batas = Date.now() - HAPUS_HARI * 86400000, mulai = Date.now(), n = 0;
  var it = folderFoto().getFiles();   // hanya berkas di folder utama (subfolder profil aman)
  while (it.hasNext()) {
    if (Date.now() - mulai > 270000) break;
    var f = it.next();
    if (f.getDateCreated().getTime() < batas) { f.setTrashed(true); n++; }
  }
  Logger.log('Foto lama dihapus: ' + n);
}

function reverseGeocode(lat, lng) {
  try {
    var r = Maps.newGeocoder().setLanguage('id').reverseGeocode(lat, lng);
    if (r.status !== 'OK') return {};
    var ruas = '', kec = '';
    for (var i = 0; i < r.results.length; i++) {
      var comps = r.results[i].address_components || [];
      for (var j = 0; j < comps.length; j++) {
        var t = comps[j].types || [];
        if (!ruas && t.indexOf('route') >= 0) ruas = comps[j].long_name;
        if (!kec && t.indexOf('administrative_area_level_3') >= 0) kec = comps[j].long_name;
      }
      if (ruas && kec) break;
    }
    return { namaRuas: ruas, kecamatan: kec };
  } catch (e) { return {}; }
}

// ====================== ENTRY POINT ======================
function doGet() { return json({ ok: true, app: 'Portal Karyawan API', waktu: nowStr() }); }

function doPost(e) {
  var out;
  try {
    var req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    out = handle(req);
  } catch (err) {
    if (err instanceof ApiError) out = { ok: false, error: err.message, code: err.code || '' };
    else { console.error(err && err.stack ? err.stack : err); out = { ok: false, error: 'Kesalahan server: ' + (err && err.message ? err.message : err) }; }
  }
  return json(out);
}

function handle(req) {
  var aksi = String(req.action || '');
  if (aksi === 'ping') return { ok: true, waktu: nowStr() };
  var email = normEmail(req.email);
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) throw new ApiError('Format email tidak valid.');
  switch (aksi) {
    case 'daftar': return denganKunci(function () { return aksiDaftar(req, email); });
    case 'login': return denganKunci(function () { return aksiLogin(req, email); });
    case 'lupa_sandi': return denganKunci(function () { return aksiLupaSandi(req, email); });
    case 'refresh': return aksiRefresh(req, email);
    case 'geocode': return aksiGeocode(req, email);
    case 'submit': return denganKunci(function () { return aksiSubmit(req, email); });
    case 'riwayat': return { ok: true, items: buildRiwayat(authUser(req, email), 60) };
    case 'list_validasi': return aksiListValidasi(req, email);
    case 'validasi': return denganKunci(function () { return aksiValidasi(req, email); });
    case 'ganti_sandi': return denganKunci(function () { return aksiGantiSandi(req, email); });
    case 'foto_profil': return denganKunci(function () { return aksiFotoProfil(req, email); });
    case 'hrd_panel_data': return aksiHrdPanelData(req, email);
    case 'hrd_reset_akun': return denganKunci(function () { return aksiHrdResetAkun(req, email); });
    default: throw new ApiError('Aksi tidak dikenal.');
  }
}

function cekSandiBaru(s) {
  s = String(s || '');
  if (s.length < MIN_SANDI) throw new ApiError('Sandi minimal ' + MIN_SANDI + ' karakter.');
  if (s.length > 100) throw new ApiError('Sandi terlalu panjang.');
}
function cekDeviceId(id) {
  if (!/^[A-Za-z0-9\-]{16,80}$/.test(String(id || ''))) throw new ApiError('ID perangkat tidak valid. Muat ulang aplikasi.');
}
function cekBlokir(email) {
  if (Number(CacheService.getScriptCache().get('gagal_' + email) || 0) >= MAKS_GAGAL_LOGIN) {
    catatLog(email, 'Login Gagal', 'Akun diblokir sementara 15 menit karena terlalu banyak gagal');
    throw new ApiError('Terlalu banyak percobaan salah. Coba lagi dalam 15 menit atau minta HRD mereset akun.', 'LOCKED');
  }
}
function catatGagal(email) {
  var c = CacheService.getScriptCache(), n = Number(c.get('gagal_' + email) || 0) + 1;
  c.put('gagal_' + email, String(n), BLOKIR_DETIK);
  return n;
}
function hapusGagal(email) {
  try { CacheService.getScriptCache().remove('gagal_' + email); } catch (e) {}
}

function hitungPendingReset() {
  try {
    var sh = getSS().getSheetByName(S_RESET);
    if (!sh) return 0;
    var n = 0;
    bacaTerakhir(sh, SCAN_BARIS).rows.forEach(function (r) {
      if (String(r.v['Status'] || '').trim() === 'Menunggu') n++;
    });
    return n;
  } catch (e) { return 0; }
}

function paketData(u, req) {
  var val = canSeeNotif(u) ? daftarValidasiLengkap(u) : { items: [], infoItems: [] };
  return {
    ok: true,
    user: userView(u, req.fotoRef),
    kendaraan: listKendaraan(),
    libur: listLibur(),
    riwayat: buildRiwayat(u, 20),
    validasi: val.items,
    infoValidasi: val.infoItems,
    pendingValidasi: val.items.length,
    pendingReset: isHRD(u) ? hitungPendingReset() : 0
  };
}

// ====================== PENDAFTARAN, LOGIN, PROFIL, RESET AKUN ======================
function aksiDaftar(req, email) {
  var u = findUser(email);
  if (!u) {
    catatLog(email, 'Daftar Gagal', 'Email belum terdaftar di sheet Karyawan');
    throw new ApiError('Email belum terdaftar di data Karyawan. Hubungi HRD.', 'AUTH');
  }
  if (isNonaktif(u)) {
    catatLog(email, 'Daftar Gagal', 'Akun dinonaktifkan', u['Nama']);
    throw new ApiError('Akun dinonaktifkan. Hubungi HRD.', 'INACTIVE');
  }
  if (trimCell(u['Sandi (hash)'])) {
    catatLog(email, 'Daftar Gagal', 'Akun sudah terdaftar sebelumnya', u['Nama']);
    throw new ApiError('Akun sudah terdaftar. Gunakan menu Masuk (atau Lupa Sandi bila lupa).', 'ALREADY_REG');
  }
  cekSandiBaru(req.sandi);
  cekDeviceId(req.deviceId);
  setUserCell(u, 'Sandi (hash)', hashSandi(email, String(req.sandi)));
  setUserCell(u, 'ID Perangkat', hashPerangkat(String(req.deviceId)));
  hapusGagal(email);
  syncUserMeta(email, 'Daftar Pertama Kali');
  catatLog(email, 'Daftar', 'Pendaftaran akun & ikatan perangkat berhasil', u['Nama']);
  return paketData(findUser(email), { fotoRef: '' });
}

function aksiLogin(req, email) {
  cekBlokir(email);
  cekDeviceId(req.deviceId);
  var u = findUser(email);
  if (!u) {
    catatGagal(email);
    catatLog(email, 'Login Gagal', 'Email belum terdaftar di sheet Karyawan');
    throw new ApiError('Email belum terdaftar di data Karyawan. Pastikan penulisan email benar atau hubungi HRD.', 'AUTH');
  }
  if (isNonaktif(u)) {
    catatLog(email, 'Login Gagal', 'Akun dinonaktifkan', u['Nama']);
    throw new ApiError('Akun dinonaktifkan. Hubungi HRD.', 'INACTIVE');
  }
  var hashTersimpan = trimCell(u['Sandi (hash)']);
  if (!hashTersimpan) {
    catatLog(email, 'Login Gagal', 'Akun belum Daftar Pertama Kali (Sandi kosong)', u['Nama']);
    throw new ApiError('Akun belum didaftarkan. Gunakan tab Daftar Pertama Kali.', 'NOREG');
  }
  if (hashSandi(email, String(req.sandi || '')) !== hashTersimpan) {
    var ke = catatGagal(email);
    catatLog(email, 'Login Gagal', 'Sandi salah (percobaan ke-' + ke + ')', u['Nama']);
    throw new ApiError('Sandi salah. Periksa kembali sandi atau ajukan Lupa Sandi ke HRD.');
  }
  var dev = trimCell(u['ID Perangkat']), mine = hashPerangkat(String(req.deviceId));
  if (!dev) {
    setUserCell(u, 'ID Perangkat', mine);        // ikatan direset admin/HRD: ikat ke perangkat ini
    syncUserMeta(email, '');
    catatLog(email, 'Ikat Perangkat', 'Perangkat baru diikat setelah reset HRD', u['Nama']);
    u = findUser(email);
  } else if (dev !== mine) {
    catatLog(email, 'Login Ditolak', 'Mencoba masuk dari perangkat berbeda', u['Nama']);
    throw new ApiError('Akun ini terikat ke smartphone lain. Ajukan Reset Perangkat ke HRD.', 'DEVICE');
  } else {
    syncUserMeta(email, '');
  }
  hapusGagal(email);
  catatLog(email, 'Login', 'Berhasil masuk aplikasi', u['Nama']);
  return paketData(u, { fotoRef: '' });
}

function aksiRefresh(req, email) { return paketData(authUser(req, email), req); }

function aksiGeocode(req, email) {
  authUser(req, email);
  var lat = Number(req.lat), lng = Number(req.lng);
  if (!isFinite(lat) || !isFinite(lng) || Math.abs(lat) > 90 || Math.abs(lng) > 180) throw new ApiError('Koordinat tidak valid.');
  var g = reverseGeocode(lat, lng);
  return { ok: true, namaRuas: g.namaRuas || '', kecamatan: g.kecamatan || '' };
}

function aksiGantiSandi(req, email) {
  var u = authUser(req, email);
  cekBlokir(email);
  if (hashSandi(email, String(req.sandiLama || '')) !== trimCell(u['Sandi (hash)'])) {
    var ke = catatGagal(email);
    catatLog(email, 'Ganti Sandi Gagal', 'Sandi lama tidak sesuai (percobaan ke-' + ke + ')', u['Nama']);
    throw new ApiError('Sandi lama tidak sesuai.');
  }
  cekSandiBaru(req.sandiBaru);
  if (String(req.sandiBaru) === String(req.sandiLama)) throw new ApiError('Sandi baru harus berbeda dari sandi lama.');
  setUserCell(u, 'Sandi (hash)', hashSandi(email, String(req.sandiBaru)));
  hapusGagal(email);
  syncUserMeta(email, 'Ganti Sandi');
  catatLog(email, 'Ganti Sandi', 'Sandi berhasil diubah melalui menu Profil (tersimpan terenkripsi SHA-256)', u['Nama']);
  return { ok: true, message: 'Sandi berhasil diganti dan tercatat di Log Aktivitas.' };
}

function ensureResetSheet() {
  return pastikanSheet(getSS(), S_RESET, RESET_HEADERS).sh;
}

function aksiLupaSandi(req, email) {
  var cache = CacheService.getScriptCache();
  var key = 'reset_req_' + email;
  var cnt = Number(cache.get(key) || 0);
  if (cnt >= 3) throw new ApiError('Permintaan reset sudah dikirim. Tunggu konfirmasi Manager HRD atau coba lagi 15 menit lagi.');
  var u = findUser(email);
  if (!u) {
    catatLog(email, 'Minta Reset Gagal', 'Email belum terdaftar di sheet Karyawan');
    throw new ApiError('Email belum terdaftar di data Karyawan. Hubungi Manager HRD.');
  }
  if (isNonaktif(u)) throw new ApiError('Akun dinonaktifkan. Hubungi HRD.', 'INACTIVE');
  var alasan = txt(req.alasan, 300) || 'Lupa sandi / ganti perangkat';
  var sh = ensureResetSheet();
  var headers = bacaHeader(sh);
  var id = 'RST-' + Date.now() + '-' + Math.random().toString(36).slice(2, 6).toUpperCase();
  tambahBaris(sh, headers, {
    'ID': id,
    'Waktu': nowStr(),
    'Email': normEmail(u['Email']),
    'Nama': String(u['Nama'] || ''),
    'Alasan': alasan,
    'Status': 'Menunggu',
    'Diproses Oleh': '',
    'Waktu Proses': '',
    'Catatan': ''
  });
  cache.put(key, String(cnt + 1), BLOKIR_DETIK);
  catatLog(email, 'Minta Reset Sandi', alasan, u['Nama']);
  return { ok: true, message: 'Permintaan reset akun dikirim ke Manager HRD dan tercatat di spreadsheet. Hubungi HRD untuk tindak lanjut.' };
}

function buatSandiSementara() {
  var chars = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';
  var out = '';
  for (var i = 0; i < 8; i++) {
    out += chars.charAt(Math.floor(Math.random() * chars.length));
  }
  return out;
}

function aksiHrdPanelData(req, email) {
  var u = authUser(req, email);
  if (!isHRD(u)) throw new ApiError('Menu ini khusus Manager HRD.');
  var shR = ensureResetSheet();
  var requests = [];
  bacaTerakhir(shR, SCAN_BARIS).rows.forEach(function (r) {
    var v = r.v;
    if (String(v['Status'] || '').trim() === 'Menunggu') {
      requests.push({
        id: String(v['ID'] || ''),
        waktu: String(v['Waktu'] || ''),
        email: normEmail(v['Email']),
        nama: String(v['Nama'] || ''),
        alasan: String(v['Alasan'] || '')
      });
    }
  });
  requests.reverse();

  var employees = loadUsers().list.map(function (emp) {
    var reg = !!trimCell(emp['Sandi (hash)']);
    var dev = !!trimCell(emp['ID Perangkat']);
    return {
      nama: String(emp['Nama'] || ''),
      email: normEmail(emp['Email']),
      jabatan: String(emp['Jabatan'] || ''),
      divisi: String(emp['Divisi'] || ''),
      aktif: !isNonaktif(emp),
      terdaftar: reg,
      terikat: dev,
      statusAkun: String(emp['Status Akun'] || labelStatusAkun(emp)),
      updateSandi: String(emp['Update Sandi Terakhir'] || '')
    };
  });

  var shL = ensureLogSheet();
  var authActions = ['Daftar', 'Daftar Gagal', 'Login', 'Login Gagal', 'Login Ditolak', 'Ikat Perangkat', 'Ganti Sandi', 'Ganti Sandi Gagal', 'Minta Reset Sandi', 'Minta Reset Gagal', 'Reset Sandi (HRD)', 'Reset Perangkat (HRD)', 'Tolak Reset (HRD)'];
  var logs = [];
  bacaTerakhir(shL, 300).rows.forEach(function (r) {
    var v = r.v;
    if (authActions.indexOf(String(v['Aksi'] || '')) >= 0) {
      logs.push({
        waktu: String(v['Waktu'] || ''),
        email: String(v['Email'] || ''),
        nama: String(v['Nama'] || ''),
        aksi: String(v['Aksi'] || ''),
        detail: String(v['Detail'] || '')
      });
    }
  });
  logs.reverse();
  return { ok: true, requests: requests, employees: employees, logs: logs.slice(0, 50), pendingReset: requests.length };
}

function selesaikanRequestReset(targetEmail, status, hrNama, catatan) {
  try {
    var sh = ensureResetSheet();
    var headers = bacaHeader(sh);
    var now = nowStr();
    bacaTerakhir(sh, SCAN_BARIS).rows.forEach(function (r) {
      if (normEmail(r.v['Email']) === targetEmail && String(r.v['Status'] || '').trim() === 'Menunggu') {
        setCells(sh, headers, r.row, {
          'Status': status,
          'Diproses Oleh': hrNama,
          'Waktu Proses': now,
          'Catatan': catatan || ''
        });
      }
    });
  } catch (e) {}
}

function aksiHrdResetAkun(req, email) {
  var hr = authUser(req, email);
  if (!isHRD(hr)) throw new ApiError('Menu ini khusus Manager HRD.');
  var targetEmail = normEmail(req.targetEmail);
  var mode = String(req.mode || '');
  var catatan = txt(req.catatan, 250);
  var target = findUser(targetEmail);
  if (!target) throw new ApiError('Karyawan dengan email "' + targetEmail + '" tidak ditemukan di sheet Karyawan.');

  var hrNama = String(hr['Nama'] || email);
  var pesan = '', tempSandi = '';

  if (mode === 'daftar_ulang') {
    setUserCell(target, 'Sandi (hash)', '');
    setUserCell(target, 'ID Perangkat', '');
    hapusGagal(targetEmail);
    syncUserMeta(targetEmail, 'Reset Daftar Ulang oleh HRD');
    selesaikanRequestReset(targetEmail, 'Disetujui', hrNama, 'Diizinkan Daftar Pertama Kali ulang');
    catatLog(targetEmail, 'Reset Sandi (HRD)', 'HRD (' + hrNama + ') mereset sandi & perangkat (Daftar Ulang)', target['Nama']);
    pesan = 'Akun ' + target['Nama'] + ' direset. Minta karyawan membuka tab "Daftar Pertama Kali" untuk membuat sandi baru.';
  } else if (mode === 'sandi_sementara') {
    tempSandi = buatSandiSementara();
    setUserCell(target, 'Sandi (hash)', hashSandi(targetEmail, tempSandi));
    setUserCell(target, 'ID Perangkat', '');
    hapusGagal(targetEmail);
    syncUserMeta(targetEmail, 'Sandi Sementara oleh HRD');
    selesaikanRequestReset(targetEmail, 'Disetujui', hrNama, 'Diberikan sandi sementara oleh HRD');
    catatLog(targetEmail, 'Reset Sandi (HRD)', 'HRD (' + hrNama + ') membuat sandi sementara & mereset perangkat', target['Nama']);
    pesan = 'Sandi sementara untuk ' + target['Nama'] + ' dibuat. Berikan sandi sementara ini kepada karyawan agar masuk lalu segera ganti sandi.';
  } else if (mode === 'reset_perangkat') {
    setUserCell(target, 'ID Perangkat', '');
    hapusGagal(targetEmail);
    syncUserMeta(targetEmail, '');
    selesaikanRequestReset(targetEmail, 'Disetujui', hrNama, 'Ikatan perangkat direset oleh HRD');
    catatLog(targetEmail, 'Reset Perangkat (HRD)', 'HRD (' + hrNama + ') mereset ikatan perangkat', target['Nama']);
    pesan = 'Ikatan perangkat ' + target['Nama'] + ' direset. Karyawan dapat langsung Masuk dari HP barunya.';
  } else if (mode === 'tolak_request') {
    selesaikanRequestReset(targetEmail, 'Ditolak', hrNama, catatan || 'Ditolak HRD');
    catatLog(targetEmail, 'Tolak Reset (HRD)', 'HRD (' + hrNama + ') menolak permintaan reset' + (catatan ? ': ' + catatan : ''), target['Nama']);
    pesan = 'Permintaan reset ditolak.';
  } else {
    throw new ApiError('Mode reset tidak dikenal.');
  }
  return { ok: true, message: pesan, tempSandi: tempSandi, targetNama: String(target['Nama'] || ''), targetEmail: targetEmail };
}

function aksiFotoProfil(req, email) {
  var u = authUser(req, email);
  if (!req.fotoBase64) throw new ApiError('Foto profil wajib dipilih.');
  var lama = String(u['Foto Profil'] || '');
  var url = simpanFoto(req.fotoBase64, 'PROFIL_' + sha256Hex(email).slice(0, 12) + '_' + Date.now(), folderProfil());
  setUserCell(u, 'Foto Profil', url);
  if (lama && idDariUrl(lama) !== idDariUrl(url)) {
    try { DriveApp.getFileById(idDariUrl(lama)).setTrashed(true); } catch (e) {}
  }
  catatLog(email, 'Foto Profil', 'Diperbarui');
  var baru = findUser(email), v = userView(baru, '');
  return { ok: true, message: 'Foto profil diperbarui.', user: v };
}

// ====================== PENGAJUAN (SUBMIT) ======================
function aksiSubmit(req, email) {
  var u = authUser(req, email);
  var form = String(req.form || ''), cfg = FORMS[form];
  if (!cfg) throw new ApiError('Jenis form tidak dikenal.');
  var id = String(req.id || '');
  if (!/^[A-Za-z0-9_\-]{8,64}$/.test(id)) throw new ApiError('ID pengajuan tidak valid.');
  var d = req.data || {};
  var sh = sheetWajib(form);
  var headers = pastikanKolomSheet(sh, cfg.headers);
  if (cariBarisId(sh, headers, id)) return { ok: true, duplicate: true, message: 'Data sudah tercatat sebelumnya.' };

  var now = new Date(), wk = waktuEfektif(d.waktuClient, now);
  var hasil = BUILDERS[form](u, d, wk, id);
  var vals = hasil.vals;
  vals['ID'] = id; vals['Waktu'] = nowStr(wk); vals['Email'] = normEmail(u['Email']); vals['Nama'] = String(u['Nama']);
  if (cfg.validasi) { vals['Validasi'] = 'Menunggu'; vals['Divalidasi Oleh'] = ''; vals['Waktu Validasi'] = ''; vals['Catatan Validasi'] = ''; }
  tambahBaris(sh, headers, vals);
  catatLog(email, 'Pengajuan', form + ' ' + id);
  return { ok: true, message: hasil.message || 'Data tersimpan.', id: id };
}

function kumpulFotoInput(d) {
  var list = [];
  if (Object.prototype.toString.call(d.fotoList) === '[object Array]') {
    for (var i = 0; i < d.fotoList.length; i++) {
      if (d.fotoList[i]) list.push(String(d.fotoList[i]));
    }
  } else if (d.fotoBase64) {
    list.push(String(d.fotoBase64));
  }
  return list;
}
function simpanBanyakFoto(d, prefix, wajib) {
  var list = kumpulFotoInput(d);
  if (wajib && !list.length) throw new ApiError('Foto wajib dilampirkan (minimal 1, maksimal ' + MAKS_FOTO_PER_FORM + ' foto).');
  if (list.length > MAKS_FOTO_PER_FORM) throw new ApiError('Maksimal ' + MAKS_FOTO_PER_FORM + ' foto per pengajuan.');
  var urls = [];
  for (var i = 0; i < list.length; i++) {
    urls.push(simpanFoto(list[i], prefix + '_' + (i + 1)));
  }
  return urls.join('\n');
}
var BUILDERS = {
  'Dinas Luar': function (u, d, wk, id) {
    var lat = Number(d.lat), lng = Number(d.lng);
    if (!isFinite(lat) || !isFinite(lng) || Math.abs(lat) > 90 || Math.abs(lng) > 180) throw new ApiError('Koordinat GPS tidak valid.');
    var kend = txt(d.kendaraan, 60);
    if (!kend || listKendaraan().indexOf(kend) < 0) throw new ApiError('Kendaraan tidak ada dalam daftar.');
    var ket = txt(d.keperluan, 1000);
    if (!ket) throw new ApiError('Keterangan dinas wajib diisi.');
    var ruas = txt(d.namaRuas, 150), kec = txt(d.kecamatan, 100);
    if (!ruas || !kec) {                       // data offline: server melengkapi dari koordinat
      var g = reverseGeocode(lat, lng);
      ruas = ruas || g.namaRuas || '(tidak terdeteksi)';
      kec = kec || g.kecamatan || '(tidak terdeteksi)';
    }
    var foto = simpanBanyakFoto(d, 'DL_' + id, true);
    return { message: 'Presensi dinas luar tersimpan.', vals: { 'Latitude': lat, 'Longitude': lng, 'Akurasi (m)': Math.round(Number(d.akurasi) || 0), 'Nama Ruas': ruas, 'Kecamatan': kec, 'Kendaraan': kend, 'Keterangan Dinas': ket, 'Foto': foto } };
  },
  'Reimburse': function (u, d, wk, id) {
    var tgl = cekTgl(d.tanggal);
    if (!tgl) throw new ApiError('Tanggal Dinas Luar tidak valid.');
    var umur = selisihHari(tgl, todayStr(wk));
    if (umur < 0) throw new ApiError('Tanggal Dinas Luar tidak boleh di masa depan.');
    if (umur > BATAS_REIMBURSE_HARI) throw new ApiError('Ditolak sistem: Reimburse melewati batas 24 jam setelah tanggal Dinas Luar.');
    var namaDinas = txt(d.namaDinas, 150), ruas = txt(d.namaRuas, 150), cat = txt(d.catatan, 1000);
    var op = Number(d.uangOperasional), pr = Number(d.uangPribadi);
    if (!namaDinas || !ruas || !cat) throw new ApiError('Nama Dinas, Nama Ruas, dan Catatan wajib diisi.');
    if (!isFinite(op) || !isFinite(pr) || op < 0 || pr < 0 || op + pr <= 0) throw new ApiError('Nominal uang tidak valid.');
    var foto = simpanBanyakFoto(d, 'RB_' + id, true);
    var atasan = cariAtasan(u);
    var perluRekom = !!(atasan && isCoLeader(atasan));
    return {
      message: perluRekom
        ? 'Pengajuan reimburse tersimpan. Menunggu rekomendasi Co.Leader.'
        : 'Pengajuan reimburse tersimpan. Menunggu validasi Manager Keuangan.',
      vals: {
        'Tanggal Dinas': tgl, 'Nama Dinas': namaDinas, 'Nama Ruas': ruas,
        'Uang Operasional (Kasir)': Math.round(op), 'Uang Pribadi Terpakai': Math.round(pr),
        'Catatan': cat, 'Foto Nota': foto,
        'Rekomendasi Co.Leader': perluRekom ? 'Menunggu' : 'Dilewati'
      }
    };
  },
  'Cuti': function (u, d, wk, id) {
    var m = cekTgl(d.tanggalMulai), s = cekTgl(d.tanggalSelesai), alasan = txt(d.alasan, 1000);
    if (!m || !s) throw new ApiError('Tanggal cuti tidak valid.');
    if (s < m) throw new ApiError('Tanggal selesai tidak boleh sebelum tanggal mulai.');
    if (!alasan) throw new ApiError('Alasan cuti wajib diisi.');
    var hari = hitungHariKerja(m, s, listLibur());
    if (hari < 1) throw new ApiError('Rentang tanggal tidak memuat hari kerja.');
    var sisa = sisaCuti(u);
    if (hari > sisa) throw new ApiError('Jumlah hari kerja (' + hari + ') melebihi sisa jatah cuti (' + sisa + ' hari).');
    // tolak cuti yang bertabrakan dengan pengajuan lain yang belum ditolak
    var sh = sheetWajib('Cuti'), t = bacaTerakhir(sh, SCAN_BARIS);
    t.rows.forEach(function (r) {
      var v = r.v;
      if (normEmail(v['Email']) !== normEmail(u['Email']) || v['Validasi'] === 'Ditolak' || v['Rekomendasi Co.Leader'] === 'Ditolak') return;
      var vm = String(v['Tanggal Mulai'] || '').slice(0, 10);
      var vs = String(v['Tanggal Selesai'] || '').slice(0, 10);
      if (vm && vs && !(s < vm || m > vs)) {
        throw new ApiError('Tanggal bertabrakan dengan pengajuan cuti lain (' + vm + ' s/d ' + vs + ').');
      }
    });
    var atasan = cariAtasan(u);
    var perluRekom = !!(atasan && isCoLeader(atasan));
    return { message: perluRekom ? 'Pengajuan cuti terkirim. Menunggu rekomendasi Co.Leader.' : 'Pengajuan cuti terkirim. Menunggu validasi HRD.', vals: { 'Tanggal Mulai': m, 'Tanggal Selesai': s, 'Jumlah Hari': hari, 'Alasan': alasan, 'Rekomendasi Co.Leader': perluRekom ? 'Menunggu' : 'Dilewati', 'Jatah Dipotong': 'Tidak' } };
  },
  'Resign': function (u, d, wk, id) {
    var tgl = cekTgl(d.tanggalEfektif), alasan = txt(d.alasan, 1000);
    if (!tgl || !alasan) throw new ApiError('Tanggal efektif dan alasan wajib diisi.');
    if (d.komunikasiCoLeader !== true) throw new ApiError('Wajib konfirmasi sudah berkomunikasi dengan Co.Leader.');
    if (selisihHari(todayStr(wk), tgl) < MIN_HARI_RESIGN) throw new ApiError('Resign minimal ' + MIN_HARI_RESIGN + ' hari sebelum tanggal efektif.');
    return { message: 'Pengajuan resign tersimpan.', vals: { 'Tanggal Efektif': tgl, 'Alasan': alasan, 'Komunikasi Co.Leader': 'Ya' } };
  },
  'Pengaduan': function (u, d, wk, id) {
    var isi = txt(d.isi, 2000);
    if (!isi) throw new ApiError('Isi pengaduan wajib diisi.');
    var foto = simpanBanyakFoto(d, 'PG_' + id, false);
    return { message: 'Pengaduan terkirim.', vals: { 'Isi Pengaduan': isi, 'Anonim': d.anonim === true ? 'Ya' : 'Tidak', 'Foto': foto } };
  },
  'Saran Masukan': function (u, d, wk, id) {
    var isi = txt(d.isi, 2000);
    if (!isi) throw new ApiError('Isi saran wajib diisi.');
    var foto = simpanBanyakFoto(d, 'SR_' + id, false);
    return { message: 'Saran masukan terkirim.', vals: { 'Isi Saran': isi, 'Foto': foto } };
  }
};

// ====================== RIWAYAT & RINGKASAN ======================
function potong(s, n) { s = String(s == null ? '' : s); return s.length > n ? s.slice(0, n - 1) + '…' : s; }
function rp(n) { return 'Rp ' + String(Math.round(Number(n) || 0)).replace(/\B(?=(\d{3})+(?!\d))/g, '.'); }

function ringkasan(form, v) {
  switch (form) {
    case 'Dinas Luar': return potong(v['Kendaraan'] + ' • ' + v['Nama Ruas'] + ', ' + v['Kecamatan'] + ' — ' + v['Keterangan Dinas'], 220);
    case 'Reimburse': return potong(v['Nama Dinas'] + ' (' + v['Tanggal Dinas'] + ', ' + v['Nama Ruas'] + ') • Operasional ' + rp(v['Uang Operasional (Kasir)']) + ' • Pribadi ' + rp(v['Uang Pribadi Terpakai']) + ' — ' + v['Catatan'], 260);
    case 'Cuti': return potong(v['Tanggal Mulai'] + ' s/d ' + v['Tanggal Selesai'] + ' (' + v['Jumlah Hari'] + ' hari kerja): ' + v['Alasan'], 220);
    case 'Resign': return potong('Efektif ' + v['Tanggal Efektif'] + ': ' + v['Alasan'], 220);
    case 'Pengaduan': return potong(v['Isi Pengaduan'], 260);
    default: return potong(v['Isi Saran'], 220);
  }
}
function fotoDari(form, v) { return String(form === 'Reimburse' ? v['Foto Nota'] : (v['Foto'] || '')); }
function parseFotoUrls(raw) {
  var s = String(raw || '').trim();
  if (!s) return [];
  return s.split(/[\r\n]+/).map(function (x) { return x.trim(); }).filter(function (x) {
    return /^https:\/\/(drive|docs)\.google\.com\//.test(x);
  });
}

function hasTwoStageRekom(form) { return form === 'Cuti' || form === 'Reimburse'; }

function tentukanTahap(form, v) {
  var st = String(v['Validasi'] || 'Menunggu').trim() || 'Menunggu';
  if (st !== 'Menunggu') return 'selesai';
  if (hasTwoStageRekom(form)) {
    var r = String(v['Rekomendasi Co.Leader'] || '').trim();
    if (r === 'Ditolak') return 'selesai';
    if (r === 'Direkomendasikan' || r === 'Dilewati') return form === 'Cuti' ? 'hrd' : 'keuangan';
    if (r === 'Menunggu') return 'rekom';
    // Data lama (sebelum kolom Rekomendasi Co.Leader ada pada Reimburse): periksa atasan pengaju
    var pengaju = findUser(v['Email']);
    var atasan = pengaju ? cariAtasan(pengaju) : null;
    if (atasan && isCoLeader(atasan)) return 'rekom';
    return form === 'Cuti' ? 'hrd' : 'keuangan';
  }
  return 'atasan';
}
function labelStatus(form, v) {
  if (!FORMS[form].validasi) return 'Terkirim';
  if (v['Validasi'] === 'Disetujui') return 'Disetujui';
  if (v['Validasi'] === 'Ditolak') return 'Ditolak';
  if (hasTwoStageRekom(form)) {
    if (v['Rekomendasi Co.Leader'] === 'Ditolak') return 'Ditolak';
    var tahap = tentukanTahap(form, v);
    if (tahap === 'rekom') return 'Menunggu Rekomendasi';
    if (tahap === 'hrd') return 'Menunggu HRD';
    if (tahap === 'keuangan') return 'Menunggu Keuangan';
  }
  return 'Menunggu';
}

function itemRiwayat(form, v) {
  var oleh = String(v['Divalidasi Oleh'] || ''), info = '';
  if (hasTwoStageRekom(form)) {
    if (v['Rekomendasi Co.Leader'] === 'Ditolak' && !oleh) oleh = String(v['Direkomendasi Oleh'] || '');
    if (v['Rekomendasi Co.Leader'] === 'Direkomendasikan') info = 'Direkomendasikan oleh ' + v['Direkomendasi Oleh'];
  }
  var fotos = parseFotoUrls(fotoDari(form, v));
  if (fotos.length > 1) info = (info ? info + ' • ' : '') + fotos.length + ' foto terlampir';
  return { form: form, id: String(v['ID']), waktu: String(v['Waktu']), ringkasan: ringkasan(form, v), status: labelStatus(form, v), divalidasiOleh: oleh, catatanValidasi: String(v['Catatan Validasi'] || ''), info: info };
}

function buildRiwayat(u, batas) {
  var items = [], me = normEmail(u['Email']);
  URUTAN_FORM.forEach(function (form) {
    var sh = getSS().getSheetByName(form);
    if (!sh) return;
    bacaTerakhir(sh, SCAN_BARIS).rows.forEach(function (r) {
      if (normEmail(r.v['Email']) === me) items.push(itemRiwayat(form, r.v));
    });
  });
  items.sort(function (a, b) { return a.waktu < b.waktu ? 1 : (a.waktu > b.waktu ? -1 : 0); });
  return items.slice(0, batas);
}

// ====================== VALIDASI ======================
function itemValidasi(form, v, tahap) {
  var anonim = form === 'Pengaduan' && v['Anonim'] === 'Ya';
  var info = '';
  if (form === 'Cuti') {
    var p = findUser(v['Email']);
    info = 'Sisa jatah pengaju: ' + (p ? sisaCuti(p) : '-') + ' hari';
    if (tahap === 'hrd' && v['Rekomendasi Co.Leader'] === 'Direkomendasikan') info = 'Direkomendasikan oleh ' + v['Direkomendasi Oleh'] + ' • ' + info;
    if (tahap === 'hrd' && v['Rekomendasi Co.Leader'] === 'Dilewati') info = 'Tanpa rekomendasi Co.Leader • ' + info;
  } else if (form === 'Reimburse') {
    if (tahap === 'keuangan' && v['Rekomendasi Co.Leader'] === 'Direkomendasikan') info = 'Direkomendasikan oleh ' + v['Direkomendasi Oleh'];
    else if (tahap === 'keuangan' && v['Rekomendasi Co.Leader'] === 'Dilewati') info = 'Tanpa rekomendasi Co.Leader';
    else if (tahap === 'rekom') {
      info = 'Diteruskan ke Manager Keuangan & tim Keuangan setelah direkomendasikan';
    }
  }
  var labelTahap = 'Validasi Atasan';
  if (tahap === 'rekom') labelTahap = 'Rekomendasi Co.Leader';
  else if (tahap === 'hrd') labelTahap = 'Validasi Akhir HRD';
  else if (tahap === 'keuangan') labelTahap = 'Validasi Akhir Keuangan';
  var fotos = parseFotoUrls(fotoDari(form, v));

  return {
    form: form, id: String(v['ID']), waktu: String(v['Waktu']),
    nama: anonim ? 'Anonim' : String(v['Nama']),
    ringkasan: ringkasan(form, v), foto: fotos[0] || '', fotos: fotos,
    tahap: tahap, tahapLabel: labelTahap,
    info: info
  };
}

function itemInfoMenunggu(form, v, statusOverride, pillOverride) {
  var p = findUser(v['Email']);
  var atasan = p ? cariAtasan(p) : null;
  var nmAtasan = atasan ? String(atasan['Nama']) : (p && p['Atasan Langsung'] ? String(p['Atasan Langsung']) : 'Co.Leader');
  var fotos = parseFotoUrls(fotoDari(form, v));
  return {
    form: form, id: String(v['ID']), waktu: String(v['Waktu']),
    nama: String(v['Nama']),
    ringkasan: ringkasan(form, v), foto: fotos[0] || '', fotos: fotos,
    statusLabel: statusOverride || ('Menunggu Rekomendasi ' + nmAtasan),
    pillLabel: pillOverride || 'Menunggu Co.Leader'
  };
}

function daftarValidasiLengkap(u) {
  var co = isCoLeader(u), hrd = isHRD(u), keu = isKeuangan(u), angKeu = isAnggotaKeuangan(u), me = normEmail(u['Email']);
  var items = [], infoItems = [];
  if (!co && !hrd && !keu && !angKeu) return { items: items, infoItems: infoItems };

  URUTAN_FORM.forEach(function (form) {
    if (!FORMS[form].validasi) return;
    var sh = getSS().getSheetByName(form);
    if (!sh) return;
    bacaTerakhir(sh, SCAN_BARIS).rows.forEach(function (r) {
      var v = r.v;
      if (!v['ID'] || normEmail(v['Email']) === me) return;       // tidak pernah melihat pengajuan sendiri
      var tahap = tentukanTahap(form, v);
      if (tahap === 'selesai') return;
      var ok = false;
      if (tahap === 'hrd') {
        ok = hrd;
      } else if (tahap === 'keuangan') {
        ok = keu;
      } else {
        var p = findUser(v['Email']);
        ok = !!(p && isAtasanDari(u, p));
      }
      if (ok) {
        items.push(itemValidasi(form, v, tahap));
      } else if (tahap === 'rekom' && ((form === 'Reimburse' && (keu || angKeu)) || (form === 'Cuti' && hrd))) {
        // Manager Keuangan, Anggota Keuangan (Devita Istasari & Irdhina), dan Manager HRD mendapat notifikasi pengajuan masuk yang menunggu Co.Leader
        infoItems.push(itemInfoMenunggu(form, v));
      } else if (tahap === 'keuangan' && form === 'Reimburse' && angKeu) {
        // Anggota Keuangan juga mendapat notifikasi saat Reimburse menunggu validasi akhir Manager Keuangan
        var ketRekom = v['Rekomendasi Co.Leader'] === 'Direkomendasikan' && v['Direkomendasi Oleh']
          ? ' • Direkomendasikan ' + v['Direkomendasi Oleh']
          : '';
        infoItems.push(itemInfoMenunggu(form, v, 'Menunggu Validasi Akhir Manager Keuangan' + ketRekom, 'Menunggu Keuangan'));
      }
    });
  });
  items.sort(function (a, b) { return a.waktu < b.waktu ? -1 : (a.waktu > b.waktu ? 1 : 0); });
  infoItems.sort(function (a, b) { return a.waktu < b.waktu ? -1 : (a.waktu > b.waktu ? 1 : 0); });
  return { items: items, infoItems: infoItems };
}

function daftarValidasi(u) { return daftarValidasiLengkap(u).items; }

function aksiListValidasi(req, email) {
  var u = authUser(req, email);
  if (!canSeeNotif(u)) throw new ApiError('Anda tidak memiliki hak validasi atau notifikasi.');
  var res = daftarValidasiLengkap(u);
  return { ok: true, items: res.items, infoItems: res.infoItems };
}

function gabungCatatan(lama, label, baru) {
  if (!baru) return lama || '';
  return (lama ? lama + ' | ' : '') + label + baru;
}

function aksiValidasi(req, email) {
  var u = authUser(req, email);
  var form = String(req.form || ''), cfg = FORMS[form];
  if (!cfg || !cfg.validasi) throw new ApiError('Form ini tidak memerlukan validasi.');
  var keputusan = String(req.keputusan || '');
  if (keputusan !== 'Disetujui' && keputusan !== 'Ditolak') throw new ApiError('Keputusan tidak valid.');
  var catatan = txt(req.catatan, 300), id = String(req.id || '');
  var sh = sheetWajib(form);
  var headers = pastikanKolomSheet(sh, cfg.headers);
  var row = cariBarisId(sh, headers, id);
  if (!row) throw new ApiError('Pengajuan tidak ditemukan.');
  var v = rowObj(headers, sh.getRange(row, 1, 1, headers.length).getValues()[0]);
  if (normEmail(v['Email']) === normEmail(u['Email'])) throw new ApiError('Anda tidak dapat memvalidasi pengajuan sendiri.');
  var tahap = tentukanTahap(form, v);
  if (tahap === 'selesai') throw new ApiError('Pengajuan ini sudah divalidasi atau tidak lagi menunggu.');

  // Hak validator diperiksa ulang di server
  if (tahap === 'hrd') {
    if (!isHRD(u)) throw new ApiError('Hanya Manager HRD yang dapat melakukan validasi akhir cuti.');
  } else if (tahap === 'keuangan') {
    if (!isKeuangan(u)) throw new ApiError('Hanya Manager Keuangan yang dapat melakukan validasi akhir reimburse.');
  } else {
    var p = findUser(v['Email']);
    if (!canValidate(u) || !p || !isAtasanDari(u, p)) {
      throw new ApiError('Anda bukan atasan langsung pengaju ini, sehingga tidak berhak memvalidasi.');
    }
  }

  var now = nowStr(), set = {}, pesan = '';
  if (tahap === 'rekom') {
    set['Rekomendasi Co.Leader'] = keputusan === 'Disetujui' ? 'Direkomendasikan' : 'Ditolak';
    set['Direkomendasi Oleh'] = String(u['Nama']);
    set['Waktu Rekomendasi'] = now;
    set['Catatan Validasi'] = gabungCatatan(v['Catatan Validasi'], 'Co.Leader: ', catatan);
    if (keputusan === 'Ditolak') { set['Validasi'] = 'Ditolak'; set['Divalidasi Oleh'] = String(u['Nama']); set['Waktu Validasi'] = now; }
    pesan = keputusan === 'Disetujui'
      ? ('Rekomendasi tersimpan. Pengajuan diteruskan ke ' + (form === 'Reimburse' ? 'Manager Keuangan.' : 'Manager HRD.'))
      : ('Pengajuan ' + form + ' ditolak.');
  } else if (tahap === 'hrd') {
    if (keputusan === 'Disetujui') {
      var pengaju = findUser(v['Email']), hari = Number(v['Jumlah Hari']) || 0;
      if (!pengaju) throw new ApiError('Data karyawan pengaju tidak ditemukan.');
      if (String(v['Jatah Dipotong']) !== 'Ya') {
        var sisa = sisaCuti(pengaju);
        if (hari > sisa) throw new ApiError('Ditolak sistem: sisa jatah cuti pengaju ' + sisa + ' hari, sedangkan diajukan ' + hari + ' hari.');
        setUserCell(pengaju, 'Jatah Cuti', sisa - hari);
        set['Jatah Dipotong'] = 'Ya';
      }
    }
    set['Validasi'] = keputusan; set['Divalidasi Oleh'] = String(u['Nama']); set['Waktu Validasi'] = now;
    set['Catatan Validasi'] = gabungCatatan(v['Catatan Validasi'], 'HRD: ', catatan);
    pesan = keputusan === 'Disetujui' ? 'Cuti disetujui. Jatah cuti pengaju sudah dikurangi.' : 'Cuti ditolak.';
  } else if (tahap === 'keuangan') {
    set['Validasi'] = keputusan; set['Divalidasi Oleh'] = String(u['Nama']); set['Waktu Validasi'] = now;
    set['Catatan Validasi'] = gabungCatatan(v['Catatan Validasi'], 'Keuangan: ', catatan);
    pesan = keputusan === 'Disetujui' ? 'Reimburse disetujui.' : 'Reimburse ditolak.';
  } else {
    set['Validasi'] = keputusan; set['Divalidasi Oleh'] = String(u['Nama']); set['Waktu Validasi'] = now;
    set['Catatan Validasi'] = catatan;
    pesan = keputusan === 'Disetujui' ? 'Pengajuan disetujui.' : 'Pengajuan ditolak.';
  }
  setCells(sh, headers, row, set);
  catatLog(email, 'Validasi', form + ' ' + id + ' → ' + keputusan + ' (' + tahap + ')');
  return { ok: true, message: pesan };
}

// ====================== VALIDASI LANGSUNG DI SHEET (installable onEdit) ======================
function namaEditor(e) {
  var em = '';
  try { em = (e.user && e.user.getEmail && e.user.getEmail()) || Session.getActiveUser().getEmail() || ''; } catch (x) {}
  if (!em) return 'Admin Spreadsheet';
  var u = findUser(em);
  return (u ? u['Nama'] : em) + ' (via sheet)';
}

function onEditValidasi(e) {
  try {
    if (!e || !e.range) return;
    var sh = e.range.getSheet(), cfg = FORMS[sh.getName()];
    if (!cfg || !cfg.validasi) return;
    var headers = bacaHeader(sh);
    var cV = headers.indexOf('Validasi') + 1, cR = headers.indexOf('Rekomendasi Co.Leader') + 1;
    var c1 = e.range.getColumn(), c2 = c1 + e.range.getNumColumns() - 1;
    var r1 = Math.max(2, e.range.getRow()), r2 = e.range.getRow() + e.range.getNumRows() - 1;
    if (!((cV >= c1 && cV <= c2) || (cR && cR >= c1 && cR <= c2))) return;
    var lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      _usersMemo = null;
      var editor = namaEditor(e);
      for (var r = r1; r <= r2; r++) {
        if (cR && cR >= c1 && cR <= c2) prosesRekomEdit(sh, headers, r, editor);
        if (cV >= c1 && cV <= c2) prosesValidasiEdit(sh, headers, r, editor);
      }
    } finally { lock.releaseLock(); }
  } catch (err) { console.error(err && err.stack ? err.stack : err); }
}

function prosesRekomEdit(sh, headers, r, editor) {
  var v = rowObj(headers, sh.getRange(r, 1, 1, headers.length).getValues()[0]);
  if (!v['ID']) return;
  var val = String(v['Rekomendasi Co.Leader']).trim(), set = {};
  if (val === 'Direkomendasikan' || val === 'Ditolak' || val === 'Dilewati') {
    set['Direkomendasi Oleh'] = editor; set['Waktu Rekomendasi'] = nowStr();
  } else {
    if (!val) set['Rekomendasi Co.Leader'] = 'Menunggu';
    set['Direkomendasi Oleh'] = ''; set['Waktu Rekomendasi'] = '';
  }
  if (val === 'Ditolak' && v['Validasi'] !== 'Ditolak') {
    if (sh.getName() === 'Cuti' && String(v['Jatah Dipotong']) === 'Ya') {
      var p = findUser(v['Email']), hari = Number(v['Jumlah Hari']) || 0;
      if (p) setUserCell(p, 'Jatah Cuti', sisaCuti(p) + hari);
      set['Jatah Dipotong'] = 'Tidak';
    }
    set['Validasi'] = 'Ditolak'; set['Divalidasi Oleh'] = editor; set['Waktu Validasi'] = nowStr();
  }
  setCells(sh, headers, r, set);
}

function prosesValidasiEdit(sh, headers, r, editor) {
  var v = rowObj(headers, sh.getRange(r, 1, 1, headers.length).getValues()[0]);
  if (!v['ID']) return;
  var val = String(v['Validasi']).trim(), set = {};
  if (val === 'Disetujui' || val === 'Ditolak') {
    set['Divalidasi Oleh'] = editor; set['Waktu Validasi'] = nowStr();
  } else {
    if (!val) set['Validasi'] = 'Menunggu';
    set['Divalidasi Oleh'] = ''; set['Waktu Validasi'] = '';
  }

  if (sh.getName() === 'Cuti') {
    var dipotong = String(v['Jatah Dipotong']) === 'Ya', hari = Number(v['Jumlah Hari']) || 0, p = findUser(v['Email']);
    if (p) {
      if (val === 'Disetujui' && !dipotong) {
        var sisa = sisaCuti(p);
        if (hari > sisa) {                       // jatah tidak cukup: batalkan persetujuan
          set['Validasi'] = 'Menunggu'; set['Divalidasi Oleh'] = ''; set['Waktu Validasi'] = '';
          set['Catatan Validasi'] = 'Gagal disetujui: sisa jatah ' + sisa + ' hari < ' + hari + ' hari diajukan.';
          try { getSS().toast('Persetujuan dibatalkan: sisa jatah cuti tidak cukup.', 'Portal Karyawan', 8); } catch (x) {}
        } else {
          setUserCell(p, 'Jatah Cuti', sisa - hari);   // tanpa pemotongan ganda: ditandai Jatah Dipotong = Ya
          set['Jatah Dipotong'] = 'Ya';
        }
      } else if (val !== 'Disetujui' && dipotong) {
        setUserCell(p, 'Jatah Cuti', sisaCuti(p) + hari);  // persetujuan dicabut: jatah dikembalikan
        set['Jatah Dipotong'] = 'Tidak';
      }
    }
  }
  setCells(sh, headers, r, set);
}

// ====================== RESET JATAH TAHUNAN ======================
function resetJatahCutiTahunan() {
  if (Utilities.formatDate(new Date(), TZ, 'M') !== '1') return;   // trigger bulanan: hanya berlaku Januari
  denganKunci(function () {
    _usersMemo = null;
    var U = loadUsers(), c = U.headers.indexOf('Jatah Cuti') + 1;
    if (c < 1) return;
    U.list.forEach(function (u) { U.sh.getRange(u._row, c).setValue(JATAH_CUTI_TAHUNAN); });
    catatLog('sistem', 'Reset Jatah Cuti', 'Jatah tahunan di-reset ke ' + JATAH_CUTI_TAHUNAN);
  });
}

// ====================== SETUP (jalankan SEKALI) ======================
function setup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet() || getSS();
  PropertiesService.getScriptProperties().setProperty('SS_ID', ss.getId());
  _ss = ss;
  garam();

  buatKaryawan(ss);
  URUTAN_FORM.forEach(function (nama) {
    var r = pastikanSheet(ss, nama, FORMS[nama].headers);
    formatSheetForm(r.sh, bacaHeader(r.sh), FORMS[nama].validasi);
  });
  var rk = pastikanSheet(ss, S_KENDARAAN, ['Kendaraan']);
  rk.sh.getRange('A2:A').setNumberFormat('@');
  if (rk.baru || rk.sh.getLastRow() < 2) {
    rk.sh.getRange(2, 1, KENDARAAN_AWAL.length, 1).setValues(KENDARAAN_AWAL.map(function (k) { return [k]; }));
  }
  var rl = pastikanSheet(ss, S_LIBUR, ['Tanggal', 'Keterangan']);
  rl.sh.getRange('A2:A').setNumberFormat('yyyy-mm-dd');
  rl.sh.getRange('B2:B').setNumberFormat('@');
  var rlog = pastikanSheet(ss, S_LOG, LOG_HEADERS);
  rlog.sh.getRange('A2:E').setNumberFormat('@');
  var rrst = pastikanSheet(ss, S_RESET, RESET_HEADERS);
  rrst.sh.getRange('A2:I').setNumberFormat('@');

  ['Sheet1', 'Lembar1'].forEach(function (n) {
    var s = ss.getSheetByName(n);
    if (s && s.getLastRow() === 0 && ss.getSheets().length > 1) { try { ss.deleteSheet(s); } catch (e) {} }
  });

  folderFoto(); folderProfil();
  pasangTrigger();
  Logger.log('Setup selesai. Langkah berikut: Deploy > New deployment > Web app (Execute as: Me, Access: Anyone), lalu salin URL /exec.');
  try { ss.toast('Setup selesai. Silakan deploy sebagai Web app.', 'Portal Karyawan', 8); } catch (e) {}
}

function headerOk(cur, exp) {
  if (cur.length < exp.length) return false;
  for (var i = 0; i < exp.length; i++) { if (cur[i] !== exp[i]) return false; }
  return true;
}
function gayaHeader(sh, n) {
  sh.getRange(1, 1, 1, n).setFontWeight('bold').setBackground('#1565c0').setFontColor('#ffffff');
  sh.setFrozenRows(1);
}
// Pertahankan data yang sudah ada dengan menambahkan kolom yang belum ada; ganti nama hanya bila sheet kosong atau struktur dasar berbeda total
function pastikanSheet(ss, nama, headers) {
  var sh = ss.getSheetByName(nama), baru = false;
  if (sh) {
    var cur = bacaHeader(sh);
    if (!cur.length) {
      sh.getRange(1, 1, 1, headers.length).setValues([headers]);
      gayaHeader(sh, headers.length);
      baru = true;
    } else if (cur.indexOf(headers[0]) >= 0) {
      pastikanKolomSheet(sh, headers);
      gayaHeader(sh, bacaHeader(sh).length);
    } else if (!headerOk(cur, headers)) {
      var stamp = Utilities.formatDate(new Date(), TZ, 'yyyyMMdd'), nn = nama + 'lama' + stamp, k = 1;
      while (ss.getSheetByName(nn)) { k++; nn = nama + 'lama' + stamp + '_' + k; }
      sh.setName(nn);
      sh = null;
    }
  }
  if (!sh) {
    sh = ss.insertSheet(nama);
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
    gayaHeader(sh, headers.length);
    baru = true;
  }
  return { sh: sh, baru: baru };
}
function formatSheetForm(sh, headers, adaValidasi) {
  headers.forEach(function (h, i) {
    var L = colLetter(i + 1), rng = sh.getRange(L + '2:' + L);
    rng.setNumberFormat(KOL_ANGKA[h] || '@');
  });
  if (adaValidasi) {
    var cV = headers.indexOf('Validasi') + 1;
    if (cV > 0) {
      var L = colLetter(cV), rng = sh.getRange(L + '2:' + L);
      rng.setDataValidation(aturanDaftar(['Menunggu', 'Disetujui', 'Ditolak']));
      var rules = [['Disetujui', '#dcfce7'], ['Ditolak', '#fee2e2'], ['Menunggu', '#fef3c7']].map(function (p) {
        return SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(p[0]).setBackground(p[1]).setRanges([rng]).build();
      });
      sh.setConditionalFormatRules(rules);
    }
    var cR = headers.indexOf('Rekomendasi Co.Leader') + 1;
    if (cR > 0) { var LR = colLetter(cR); sh.getRange(LR + '2:' + LR).setDataValidation(aturanDaftar(['Menunggu', 'Direkomendasikan', 'Ditolak', 'Dilewati'])); }
  }
}
// Karyawan: tidak diganti nama (agar daftar karyawan aman); kolom yang belum ada ditambahkan di kanan
function buatKaryawan(ss) {
  var sh = ss.getSheetByName(S_KARYAWAN);
  if (!sh) {
    sh = ss.insertSheet(S_KARYAWAN);
    sh.getRange(1, 1, 1, KARYAWAN_HEADERS.length).setValues([KARYAWAN_HEADERS]);
  } else {
    var cur = bacaHeader(sh);
    KARYAWAN_HEADERS.forEach(function (h) {
      if (cur.indexOf(h) < 0) { sh.getRange(1, sh.getLastColumn() + 1).setValue(h); cur.push(h); }
    });
  }
  var headers = bacaHeader(sh);
  gayaHeader(sh, headers.length);
  ['Email', 'Foto Profil', 'Sandi (hash)', 'ID Perangkat', 'Status Akun', 'Update Sandi Terakhir'].forEach(function (h) {
    var c = headers.indexOf(h) + 1;
    if (c > 0) { var L = colLetter(c); sh.getRange(L + '2:' + L).setNumberFormat('@'); }
  });
  var cA = headers.indexOf('Aktif') + 1;
  if (cA > 0) { var LA = colLetter(cA); sh.getRange(LA + '2:' + LA).setDataValidation(aturanDaftar(['Ya', 'Tidak'])); }
  if (sh.getLastRow() < 2) {
    var contoh = [
      { 'Nama': 'Feri Krisdianto', 'Email': HRD_EMAIL, 'Jabatan': 'Manager HRD', 'Divisi': 'HRD', 'Atasan Langsung': '', 'Aktif': 'Ya', 'Jatah Cuti': JATAH_CUTI_TAHUNAN, 'Status Akun': 'Belum Daftar / Siap Daftar Ulang' },
      { 'Nama': 'Feri Krisdianto (HR)', 'Email': 'ferikrisdianto@wwwhumanresource.com', 'Jabatan': 'Manager HRD', 'Divisi': 'HRD', 'Atasan Langsung': '', 'Aktif': 'Ya', 'Jatah Cuti': JATAH_CUTI_TAHUNAN, 'Status Akun': 'Belum Daftar / Siap Daftar Ulang' },
      { 'Nama': 'Contoh Co.Leader', 'Email': 'coleader@contoh.com', 'Jabatan': 'Co.Leader Operasional', 'Divisi': 'Operasional', 'Atasan Langsung': 'Feri Krisdianto', 'Aktif': 'Ya', 'Jatah Cuti': JATAH_CUTI_TAHUNAN, 'Status Akun': 'Belum Daftar / Siap Daftar Ulang' },
      { 'Nama': 'Contoh Karyawan', 'Email': 'karyawan@contoh.com', 'Jabatan': 'Staf Lapangan', 'Divisi': 'Operasional', 'Atasan Langsung': 'Contoh Co.Leader', 'Aktif': 'Ya', 'Jatah Cuti': JATAH_CUTI_TAHUNAN, 'Status Akun': 'Belum Daftar / Siap Daftar Ulang' }
    ];
    sh.getRange(2, 1, contoh.length, headers.length).setValues(contoh.map(function (o) {
      return headers.map(function (h) { return o.hasOwnProperty(h) ? o[h] : ''; });
    }));
  } else {
    _usersMemo = null;
    loadUsers().list.forEach(function (u) {
      if (!trimCell(u['Status Akun'])) setUserCell(u, 'Status Akun', labelStatusAkun(u));
    });
  }
}
function pasangTrigger() {
  var tangani = ['hapusFotoLama', 'onEditValidasi', 'resetJatahCutiTahunan'];
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (tangani.indexOf(t.getHandlerFunction()) >= 0) ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('hapusFotoLama').timeBased().everyDays(1).atHour(2).create();
  ScriptApp.newTrigger('onEditValidasi').forSpreadsheet(getSS()).onEdit().create();
  ScriptApp.newTrigger('resetJatahCutiTahunan').timeBased().onMonthDay(1).atHour(3).create();
}
