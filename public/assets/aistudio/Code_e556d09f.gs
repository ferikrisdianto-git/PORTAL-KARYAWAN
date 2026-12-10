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
var HRD_EMAIL = 'hrdpiksma@gmail.com';   // Manager HRD (validasi akhir cuti)
var NAMA_FOLDER = 'Foto Portal';
var NAMA_FOLDER_PROFIL = 'Foto Profil';  // subfolder: tidak ikut dihapus otomatis
var SCAN_BARIS = 1500;              // jumlah baris terbaru yang dipindai per sheet
var MAKS_FOTO_BYTE = 600 * 1024;
var MAKS_GAGAL_LOGIN = 5;
var BLOKIR_DETIK = 900;
var MIN_SANDI = 6;
var BATAS_REIMBURSE_HARI = 1;       // maksimal 24 jam setelah tanggal Dinas Luar (hari H dan H+1)
var MIN_HARI_RESIGN = 21;

var S_KARYAWAN = 'Karyawan';
var S_KENDARAAN = 'KENDARAAN_OPERASIONAL';
var S_LIBUR = 'Hari Libur';
var S_LOG = 'Log Aktivitas';

var KARYAWAN_HEADERS = ['Nama', 'Email', 'Jabatan', 'Divisi', 'Atasan Langsung', 'Aktif', 'Jatah Cuti', 'Foto Profil', 'Sandi (hash)', 'ID Perangkat'];

var KENDARAAN_AWAL = ['N 1206 HS', 'N 1294 GS', 'N 1231 FS', 'N 1459 FO', 'N 1465 HX', 'N 1341 EO', 'N 1283 FM', 'N 1571 GC', 'N 1596 GG', 'N 1698 EN', 'N 1566 GW', 'N 1496 AG', 'N 2146 EAV', 'Kendaraan Pribadi'];

var VAL = ['Validasi', 'Divalidasi Oleh', 'Waktu Validasi', 'Catatan Validasi'];
var FORMS = {
  'Dinas Luar': { validasi: true, headers: ['ID', 'Waktu', 'Email', 'Nama', 'Latitude', 'Longitude', 'Akurasi (m)', 'Nama Ruas', 'Kecamatan', 'Kendaraan', 'Keterangan Dinas', 'Foto'].concat(VAL) },
  'Reimburse': { validasi: true, headers: ['ID', 'Waktu', 'Email', 'Nama', 'Tanggal Dinas', 'Nama Dinas', 'Nama Ruas', 'Uang Operasional (Kasir)', 'Uang Pribadi Terpakai', 'Catatan', 'Foto Nota'].concat(VAL) },
  'Cuti': { validasi: true, headers: ['ID', 'Waktu', 'Email', 'Nama', 'Tanggal Mulai', 'Tanggal Selesai', 'Jumlah Hari', 'Alasan', 'Rekomendasi Co.Leader', 'Direkomendasi Oleh', 'Waktu Rekomendasi'].concat(VAL, ['Jatah Dipotong']) },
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
function lower(v) { return String(v == null ? '' : v).trim().toLowerCase(); }
function normEmail(v) { return lower(v); }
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

function catatLog(email, aksi, detail) {
  try {
    var sh = getSS().getSheetByName(S_LOG);
    if (sh) sh.appendRow([nowStr(), email, aksi, String(detail || '').slice(0, 300)]);
  } catch (e) {}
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
      if (o['ID']) rows.push({ row: start + i, v: o });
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
    if (c > 0) sh.getRange(row, c).setValue(map[k]);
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
function setUserCell(u, kolom, nilai) {
  var U = loadUsers(), c = U.headers.indexOf(kolom) + 1;
  if (c < 1) throw new ApiError('Kolom "' + kolom + '" belum ada di sheet Karyawan. Jalankan setup().');
  var rng = U.sh.getRange(u._row, c);
  if (kolom !== 'Jatah Cuti') rng.setNumberFormat('@');
  rng.setValue(nilai);
  _usersMemo = null;
}
function isNonaktif(u) { return lower(u['Aktif']) === 'tidak'; }
function isCoLeader(u) { return /co[\s.\-]*leader/i.test(String(u['Jabatan'] || '')); }
function isHRD(u) { return normEmail(u['Email']) === normEmail(HRD_EMAIL); }
function sisaCuti(u) {
  var raw = String(u['Jatah Cuti'] == null ? '' : u['Jatah Cuti']).trim();
  var n = Number(raw);
  return raw === '' || isNaN(n) ? JATAH_CUTI_TAHUNAN : n;
}
function isAtasanDari(atasan, pengaju) {
  var a = lower(pengaju['Atasan Langsung']);
  return !!a && (a === normEmail(atasan['Email']) || a === lower(atasan['Nama']));
}
function cariAtasan(u) {
  var L = loadUsers().list;
  for (var i = 0; i < L.length; i++) {
    if (normEmail(L[i]['Email']) !== normEmail(u['Email']) && !isNonaktif(L[i]) && isAtasanDari(L[i], u)) return L[i];
  }
  return null;
}

function authUser(req, email) {
  var u = findUser(email);
  if (!u) throw new ApiError('Email tidak terdaftar di data Karyawan.', 'AUTH');
  if (isNonaktif(u)) throw new ApiError('Akun dinonaktifkan. Hubungi HRD.', 'INACTIVE');
  if (!String(u['Sandi (hash)'] || '')) throw new ApiError('Akun belum didaftarkan. Silakan daftar terlebih dahulu.', 'NOREG');
  var dev = String(u['ID Perangkat'] || '');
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
    isCoLeader: isCoLeader(u), isHRD: isHRD(u), canValidasi: isCoLeader(u) || isHRD(u), fotoRef: ref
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
      if (s) out.push(s);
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
    return 'data:image/jpeg;base64,' + Utilities.base64Encode(bytes);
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
    case 'refresh': return aksiRefresh(req, email);
    case 'geocode': return aksiGeocode(req, email);
    case 'submit': return denganKunci(function () { return aksiSubmit(req, email); });
    case 'riwayat': return { ok: true, items: buildRiwayat(authUser(req, email), 60) };
    case 'list_validasi': return aksiListValidasi(req, email);
    case 'validasi': return denganKunci(function () { return aksiValidasi(req, email); });
    case 'ganti_sandi': return denganKunci(function () { return aksiGantiSandi(req, email); });
    case 'foto_profil': return denganKunci(function () { return aksiFotoProfil(req, email); });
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
    throw new ApiError('Terlalu banyak percobaan salah. Coba lagi dalam 15 menit.');
  }
}
function catatGagal(email) {
  var c = CacheService.getScriptCache(), n = Number(c.get('gagal_' + email) || 0);
  c.put('gagal_' + email, String(n + 1), BLOKIR_DETIK);
}

function paketData(u, req) {
  var pend = (isCoLeader(u) || isHRD(u)) ? daftarValidasi(u).length : 0;
  return { ok: true, user: userView(u, req.fotoRef), kendaraan: listKendaraan(), libur: listLibur(), riwayat: buildRiwayat(u, 20), pendingValidasi: pend };
}

// ====================== PENDAFTARAN, LOGIN, PROFIL ======================
function aksiDaftar(req, email) {
  var u = findUser(email);
  if (!u) throw new ApiError('Email belum terdaftar di data Karyawan. Hubungi HRD.');
  if (isNonaktif(u)) throw new ApiError('Akun dinonaktifkan. Hubungi HRD.', 'INACTIVE');
  if (String(u['Sandi (hash)'] || '')) throw new ApiError('Akun sudah terdaftar. Gunakan menu Masuk.');
  cekSandiBaru(req.sandi);
  cekDeviceId(req.deviceId);
  setUserCell(u, 'Sandi (hash)', hashSandi(email, String(req.sandi)));
  setUserCell(u, 'ID Perangkat', hashPerangkat(String(req.deviceId)));
  catatLog(email, 'Daftar', 'Pendaftaran akun & ikatan perangkat');
  return paketData(findUser(email), { fotoRef: '' });
}

function aksiLogin(req, email) {
  cekBlokir(email);
  cekDeviceId(req.deviceId);
  var u = findUser(email);
  if (!u) { catatGagal(email); throw new ApiError('Email atau sandi salah.'); }
  if (isNonaktif(u)) throw new ApiError('Akun dinonaktifkan. Hubungi HRD.', 'INACTIVE');
  if (!String(u['Sandi (hash)'] || '')) throw new ApiError('Akun belum didaftarkan. Gunakan tab Daftar.', 'NOREG');
  if (hashSandi(email, String(req.sandi || '')) !== String(u['Sandi (hash)'])) {
    catatGagal(email);
    catatLog(email, 'Login Gagal', 'Sandi salah');
    throw new ApiError('Email atau sandi salah.');
  }
  var dev = String(u['ID Perangkat'] || ''), mine = hashPerangkat(String(req.deviceId));
  if (!dev) {
    setUserCell(u, 'ID Perangkat', mine);        // ikatan direset admin: ikat ke perangkat ini
    catatLog(email, 'Ikat Perangkat', 'Perangkat baru diikat setelah reset');
    u = findUser(email);
  } else if (dev !== mine) {
    catatLog(email, 'Login Ditolak', 'Perangkat berbeda');
    throw new ApiError('Akun ini terikat ke smartphone lain. Hubungi HRD untuk mereset perangkat.', 'DEVICE');
  }
  CacheService.getScriptCache().remove('gagal_' + email);
  return paketData(u, { fotoRef: '' });
}

function aksiRefresh(req, email) { return paketData(authUser(req, email), req); }

function aksiGeocode(req, email) {
  authUser(req, email);
  var lat = Number(req.lat), lng = Number(req.lng);
  if (!isFinite(lat) || !isFinite(lng)) throw new ApiError('Koordinat tidak valid.');
  var g = reverseGeocode(lat, lng);
  return { ok: true, namaRuas: g.namaRuas || '', kecamatan: g.kecamatan || '' };
}

function aksiGantiSandi(req, email) {
  var u = authUser(req, email);
  cekBlokir(email);
  if (hashSandi(email, String(req.sandiLama || '')) !== String(u['Sandi (hash)'])) {
    catatGagal(email);
    throw new ApiError('Sandi lama tidak sesuai.');
  }
  cekSandiBaru(req.sandiBaru);
  if (String(req.sandiBaru) === String(req.sandiLama)) throw new ApiError('Sandi baru harus berbeda dari sandi lama.');
  setUserCell(u, 'Sandi (hash)', hashSandi(email, String(req.sandiBaru)));
  catatLog(email, 'Ganti Sandi', '');
  return { ok: true, message: 'Sandi berhasil diganti.' };
}

function aksiFotoProfil(req, email) {
  var u = authUser(req, email);
  var lama = String(u['Foto Profil'] || '');
  var url = simpanFoto(req.fotoBase64, 'PROFIL_' + sha256Hex(email).slice(0, 12) + '_' + Date.now(), folderProfil());
  setUserCell(u, 'Foto Profil', url);
  if (lama) { try { DriveApp.getFileById(idDariUrl(lama)).setTrashed(true); } catch (e) {} }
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
  var sh = sheetWajib(form), headers = bacaHeader(sh);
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

function wajibFoto(d, kunci) {
  if (!d[kunci]) throw new ApiError('Foto wajib dilampirkan.');
}
var BUILDERS = {
  'Dinas Luar': function (u, d, wk, id) {
    var lat = Number(d.lat), lng = Number(d.lng);
    if (!isFinite(lat) || !isFinite(lng) || Math.abs(lat) > 90 || Math.abs(lng) > 180) throw new ApiError('Koordinat GPS tidak valid.');
    var kend = txt(d.kendaraan, 60);
    if (!kend || listKendaraan().indexOf(kend) < 0) throw new ApiError('Kendaraan tidak ada dalam daftar.');
    var ket = txt(d.keperluan, 1000);
    if (!ket) throw new ApiError('Keterangan dinas wajib diisi.');
    wajibFoto(d, 'fotoBase64');
    var ruas = txt(d.namaRuas, 150), kec = txt(d.kecamatan, 100);
    if (!ruas || !kec) {                       // data offline: server melengkapi dari koordinat
      var g = reverseGeocode(lat, lng);
      ruas = ruas || g.namaRuas || '(tidak terdeteksi)';
      kec = kec || g.kecamatan || '(tidak terdeteksi)';
    }
    var foto = simpanFoto(d.fotoBase64, 'DL_' + id);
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
    wajibFoto(d, 'fotoBase64');
    var foto = simpanFoto(d.fotoBase64, 'RB_' + id);
    return { message: 'Pengajuan reimburse tersimpan.', vals: { 'Tanggal Dinas': tgl, 'Nama Dinas': namaDinas, 'Nama Ruas': ruas, 'Uang Operasional (Kasir)': Math.round(op), 'Uang Pribadi Terpakai': Math.round(pr), 'Catatan': cat, 'Foto Nota': foto } };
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
      if (!(s < String(v['Tanggal Mulai']) || m > String(v['Tanggal Selesai']))) throw new ApiError('Tanggal bertabrakan dengan pengajuan cuti lain (' + v['Tanggal Mulai'] + ' s/d ' + v['Tanggal Selesai'] + ').');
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
    var foto = d.fotoBase64 ? simpanFoto(d.fotoBase64, 'PG_' + id) : '';
    return { message: 'Pengaduan terkirim.', vals: { 'Isi Pengaduan': isi, 'Anonim': d.anonim === true ? 'Ya' : 'Tidak', 'Foto': foto } };
  },
  'Saran Masukan': function (u, d, wk, id) {
    var isi = txt(d.isi, 2000);
    if (!isi) throw new ApiError('Isi saran wajib diisi.');
    var foto = d.fotoBase64 ? simpanFoto(d.fotoBase64, 'SR_' + id) : '';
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

function tentukanTahap(form, v) {
  if (String(v['Validasi']) !== 'Menunggu') return 'selesai';
  if (form === 'Cuti') {
    var r = String(v['Rekomendasi Co.Leader']);
    if (r === 'Menunggu') return 'rekom';
    if (r === 'Direkomendasikan' || r === 'Dilewati') return 'hrd';
    return 'selesai';
  }
  return 'atasan';
}
function labelStatus(form, v) {
  if (!FORMS[form].validasi) return 'Terkirim';
  if (v['Validasi'] === 'Disetujui') return 'Disetujui';
  if (v['Validasi'] === 'Ditolak') return 'Ditolak';
  if (form === 'Cuti') {
    if (v['Rekomendasi Co.Leader'] === 'Ditolak') return 'Ditolak';
    if (v['Rekomendasi Co.Leader'] === 'Menunggu') return 'Menunggu Rekomendasi';
    return 'Menunggu HRD';
  }
  return 'Menunggu';
}

function itemRiwayat(form, v) {
  var oleh = String(v['Divalidasi Oleh'] || ''), info = '';
  if (form === 'Cuti') {
    if (v['Rekomendasi Co.Leader'] === 'Ditolak' && !oleh) oleh = String(v['Direkomendasi Oleh'] || '');
    if (v['Rekomendasi Co.Leader'] === 'Direkomendasikan') info = 'Direkomendasikan oleh ' + v['Direkomendasi Oleh'];
  }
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
  }
  return {
    form: form, id: String(v['ID']), waktu: String(v['Waktu']),
    nama: anonim ? 'Anonim' : String(v['Nama']),
    ringkasan: ringkasan(form, v), foto: fotoDari(form, v),
    tahap: tahap, tahapLabel: tahap === 'rekom' ? 'Rekomendasi Co.Leader' : (tahap === 'hrd' ? 'Validasi Akhir HRD' : 'Validasi Atasan'),
    info: info
  };
}

function daftarValidasi(u) {
  var co = isCoLeader(u), hrd = isHRD(u), me = normEmail(u['Email']), items = [];
  if (!co && !hrd) return items;
  URUTAN_FORM.forEach(function (form) {
    if (!FORMS[form].validasi || (!co && form !== 'Cuti')) return;
    var sh = getSS().getSheetByName(form);
    if (!sh) return;
    bacaTerakhir(sh, SCAN_BARIS).rows.forEach(function (r) {
      var v = r.v;
      if (normEmail(v['Email']) === me) return;       // tidak pernah melihat pengajuan sendiri
      var tahap = tentukanTahap(form, v);
      if (tahap === 'selesai') return;
      var ok = false;
      if (tahap === 'hrd') ok = hrd;
      else if (co) { var p = findUser(v['Email']); ok = !!(p && isAtasanDari(u, p)); }
      if (ok) items.push(itemValidasi(form, v, tahap));
    });
  });
  items.sort(function (a, b) { return a.waktu < b.waktu ? -1 : (a.waktu > b.waktu ? 1 : 0); });
  return items;
}

function aksiListValidasi(req, email) {
  var u = authUser(req, email);
  if (!isCoLeader(u) && !isHRD(u)) throw new ApiError('Anda tidak memiliki hak validasi.');
  return { ok: true, items: daftarValidasi(u) };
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
  var sh = sheetWajib(form), headers = bacaHeader(sh), row = cariBarisId(sh, headers, id);
  if (!row) throw new ApiError('Pengajuan tidak ditemukan.');
  var v = rowObj(headers, sh.getRange(row, 1, 1, headers.length).getValues()[0]);
  if (normEmail(v['Email']) === normEmail(u['Email'])) throw new ApiError('Anda tidak dapat memvalidasi pengajuan sendiri.');
  var tahap = tentukanTahap(form, v);
  if (tahap === 'selesai') throw new ApiError('Pengajuan ini sudah divalidasi atau tidak lagi menunggu.');

  // Hak validator diperiksa ulang di server
  if (tahap === 'hrd') {
    if (!isHRD(u)) throw new ApiError('Hanya Manager HRD yang dapat melakukan validasi akhir cuti.');
  } else {
    var p = findUser(v['Email']);
    if (!isCoLeader(u) || !p || !isAtasanDari(u, p)) throw new ApiError('Anda bukan atasan langsung pengaju ini, sehingga tidak berhak memvalidasi.');
  }

  var now = nowStr(), set = {}, pesan = '';
  if (tahap === 'rekom') {
    set['Rekomendasi Co.Leader'] = keputusan === 'Disetujui' ? 'Direkomendasikan' : 'Ditolak';
    set['Direkomendasi Oleh'] = String(u['Nama']);
    set['Waktu Rekomendasi'] = now;
    set['Catatan Validasi'] = gabungCatatan(v['Catatan Validasi'], 'Co.Leader: ', catatan);
    if (keputusan === 'Ditolak') { set['Validasi'] = 'Ditolak'; set['Divalidasi Oleh'] = String(u['Nama']); set['Waktu Validasi'] = now; }
    pesan = keputusan === 'Disetujui' ? 'Rekomendasi tersimpan. Pengajuan diteruskan ke HRD.' : 'Pengajuan cuti ditolak.';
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
  if (val === 'Direkomendasikan' || val === 'Ditolak' || val === 'Dilewati') { set['Direkomendasi Oleh'] = editor; set['Waktu Rekomendasi'] = nowStr(); }
  else { set['Direkomendasi Oleh'] = ''; set['Waktu Rekomendasi'] = ''; }
  if (val === 'Ditolak' && v['Validasi'] !== 'Ditolak') { set['Validasi'] = 'Ditolak'; set['Divalidasi Oleh'] = editor; set['Waktu Validasi'] = nowStr(); }
  setCells(sh, headers, r, set);
}

function prosesValidasiEdit(sh, headers, r, editor) {
  var v = rowObj(headers, sh.getRange(r, 1, 1, headers.length).getValues()[0]);
  if (!v['ID']) return;
  var val = String(v['Validasi']).trim(), set = {};
  if (val === 'Disetujui' || val === 'Ditolak') { set['Divalidasi Oleh'] = editor; set['Waktu Validasi'] = nowStr(); }
  else { set['Divalidasi Oleh'] = ''; set['Waktu Validasi'] = ''; }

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
    formatSheetForm(r.sh, FORMS[nama].headers, FORMS[nama].validasi);
  });
  var rk = pastikanSheet(ss, S_KENDARAAN, ['Kendaraan']);
  if (rk.baru) rk.sh.getRange(2, 1, KENDARAAN_AWAL.length, 1).setValues(KENDARAAN_AWAL.map(function (k) { return [k]; }));
  var rl = pastikanSheet(ss, S_LIBUR, ['Tanggal', 'Keterangan']);
  if (rl.baru) rl.sh.getRange('A2:A').setNumberFormat('yyyy-mm-dd');
  pastikanSheet(ss, S_LOG, ['Waktu', 'Email', 'Aksi', 'Detail']);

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
// Jika header lama berbeda: ganti nama menjadi "<nama>lama<tanggal>" lalu buat sheet baru
function pastikanSheet(ss, nama, headers) {
  var sh = ss.getSheetByName(nama), baru = false;
  if (sh && !headerOk(bacaHeader(sh), headers)) {
    var stamp = Utilities.formatDate(new Date(), TZ, 'yyyyMMdd'), nn = nama + 'lama' + stamp, k = 1;
    while (ss.getSheetByName(nn)) { k++; nn = nama + 'lama' + stamp + '_' + k; }
    sh.setName(nn);
    sh = null;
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
    var cV = headers.indexOf('Validasi') + 1, L = colLetter(cV), rng = sh.getRange(L + '2:' + L);
    rng.setDataValidation(aturanDaftar(['Menunggu', 'Disetujui', 'Ditolak']));
    var rules = [['Disetujui', '#dcfce7'], ['Ditolak', '#fee2e2'], ['Menunggu', '#fef3c7']].map(function (p) {
      return SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(p[0]).setBackground(p[1]).setRanges([rng]).build();
    });
    sh.setConditionalFormatRules(rules);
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
  ['Email', 'Foto Profil', 'Sandi (hash)', 'ID Perangkat'].forEach(function (h) {
    var c = headers.indexOf(h) + 1;
    if (c > 0) { var L = colLetter(c); sh.getRange(L + '2:' + L).setNumberFormat('@'); }
  });
  var cA = headers.indexOf('Aktif') + 1;
  if (cA > 0) { var LA = colLetter(cA); sh.getRange(LA + '2:' + LA).setDataValidation(aturanDaftar(['Ya', 'Tidak'])); }
  if (sh.getLastRow() < 2) {
    var contoh = [
      { 'Nama': 'Feri Krisdianto', 'Email': HRD_EMAIL, 'Jabatan': 'Manager HRD', 'Divisi': 'HRD', 'Atasan Langsung': '', 'Aktif': 'Ya', 'Jatah Cuti': JATAH_CUTI_TAHUNAN },
      { 'Nama': 'Contoh Co.Leader', 'Email': 'coleader@contoh.com', 'Jabatan': 'Co.Leader Operasional', 'Divisi': 'Operasional', 'Atasan Langsung': 'Feri Krisdianto', 'Aktif': 'Ya', 'Jatah Cuti': JATAH_CUTI_TAHUNAN },
      { 'Nama': 'Contoh Karyawan', 'Email': 'karyawan@contoh.com', 'Jabatan': 'Staf Lapangan', 'Divisi': 'Operasional', 'Atasan Langsung': 'Contoh Co.Leader', 'Aktif': 'Ya', 'Jatah Cuti': JATAH_CUTI_TAHUNAN }
    ];
    sh.getRange(2, 1, contoh.length, headers.length).setValues(contoh.map(function (o) {
      return headers.map(function (h) { return o.hasOwnProperty(h) ? o[h] : ''; });
    }));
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
