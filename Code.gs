/**
 * Presensi Karyawan GPS + Selfie — Google Apps Script + Google Sheets
 * Dibagikan gratis oleh Papicode (https://papicode.id)
 *
 * Langkah awal: jalankan fungsi setup() sekali dari editor, lalu Deploy > New deployment > Web app.
 */

const SHEET = { SET: 'Pengaturan', KAR: 'Karyawan', PRE: 'Presensi', LIB: 'Libur' };
const HEAD_PRE = ['ID', 'Tanggal', 'NIP', 'Nama', 'Jenis', 'Waktu', 'Status', 'Telat (menit)', 'Latitude', 'Longitude', 'Jarak (m)', 'Akurasi (m)', 'Foto', 'Keterangan', 'Perangkat'];
const SESI_KARYAWAN_HARI = 30; // karyawan cukup login sekali di HP-nya selama 30 hari
const SESI_ADMIN_JAM = 12;
const MAKS_SALAH_PIN = 5;      // percobaan PIN salah sebelum dikunci 15 menit

/* ============================== WEB APP ============================== */

function doGet(e) {
  const page = (e && e.parameter && e.parameter.page) === 'admin' ? 'Admin' : 'Index';
  const t = HtmlService.createTemplateFromFile(page);
  t.instansi = getConfig_().nama_instansi;
  t.serverTime = new Date().getTime();
  return t.evaluate()
    .setTitle((page === 'Admin' ? 'Admin · ' : 'Presensi · ') + t.instansi)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/** Dipakai di file HTML: <?!= include('Css') ?> */
function include(name) {
  return HtmlService.createHtmlOutputFromFile(name).getContent();
}

/* ============================== SETUP ============================== */

/** Jalankan sekali: membuat sheet, header, pengaturan awal, contoh karyawan, dan folder foto. */
function setup() {
  const ss = SpreadsheetApp.getActive();
  const buat = (nama, header, widths) => {
    let sh = ss.getSheetByName(nama);
    if (!sh) sh = ss.insertSheet(nama);
    if (sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, header.length).setValues([header]).setFontWeight('bold').setBackground('#0b1b3f').setFontColor('#ffffff');
      sh.setFrozenRows(1);
      (widths || []).forEach((w, i) => w && sh.setColumnWidth(i + 1, w));
    }
    return sh;
  };

  const set = buat(SHEET.SET, ['Kunci', 'Nilai', 'Keterangan'], [170, 260, 420]);
  if (set.getLastRow() === 1) {
    // Format teks DULU agar "08:00" tidak diubah Sheets menjadi nilai jam (yang bisa bergeser beberapa menit saat dibaca script)
    set.getRange('B:B').setNumberFormat('@');
    set.getRange(2, 1, 11, 3).setValues([
      ['nama_instansi', 'PT Maju Bersama', 'Tampil di halaman presensi'],
      ['lat_kantor', -7.782889, 'Latitude kantor (klik kanan di Google Maps untuk menyalin)'],
      ['lng_kantor', 110.367083, 'Longitude kantor'],
      ['radius_meter', 150, 'Jarak maksimal dari kantor agar bisa absen'],
      ['jam_masuk', '08:00', 'Format HH:mm'],
      ['jam_pulang', '16:00', 'Format HH:mm'],
      ['toleransi_menit', 10, 'Datang sampai jam_masuk + toleransi masih dihitung tepat waktu'],
      ['buka_absen', '05:00', 'Absen masuk baru bisa dilakukan setelah jam ini'],
      ['wajib_selfie', 'YA', 'YA / TIDAK'],
      ['hari_kerja', '1,2,3,4,5', '0=Minggu, 1=Senin ... 6=Sabtu'],
      ['password_admin', 'admin123', 'Password halaman admin (?page=admin). SEGERA GANTI!'],
    ]);
  }

  const kar = buat(SHEET.KAR, ['NIP', 'Nama', 'Jabatan', 'Unit', 'PIN', 'Aktif'], [110, 200, 160, 140, 80, 70]);
  kar.getRange('A:A').setNumberFormat('@');
  kar.getRange('E:E').setNumberFormat('@');
  if (kar.getLastRow() === 1) {
    kar.getRange(2, 1, 3, 6).setValues([
      ['1001', 'Contoh Karyawan Satu', 'Staf Admin', 'Umum', '1234', 'YA'],
      ['1002', 'Contoh Karyawan Dua', 'Staf Keuangan', 'Keuangan', '1234', 'YA'],
      ['1003', 'Contoh Karyawan Tiga', 'Teknisi', 'Operasional', '1234', 'YA'],
    ]);
  }

  const pre = buat(SHEET.PRE, HEAD_PRE, [150, 95, 70, 180, 70, 75, 120, 90, 95, 95, 75, 85, 110, 200, 160]);
  pre.getRange('B:C').setNumberFormat('@');
  pre.getRange('F:F').setNumberFormat('@');

  const lib = buat(SHEET.LIB, ['Tanggal', 'Keterangan'], [110, 260]);
  lib.getRange('A:A').setNumberFormat('@');

  folderFoto_();
  const def = ss.getSheetByName('Sheet1') || ss.getSheetByName('Lembar1');
  if (def && def.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(def);
  return 'Setup selesai. Isi data karyawan & lokasi kantor, lalu Deploy sebagai Web app.';
}

/* ============================== UTIL ============================== */

function tz_() { return Session.getScriptTimeZone() || 'Asia/Jakarta'; }
function fmt_(d, f) { return Utilities.formatDate(d, tz_(), f); }
function today_() { return fmt_(new Date(), 'yyyy-MM-dd'); }
function str_(v, f) { return v instanceof Date ? fmt_(v, f || 'yyyy-MM-dd') : String(v == null ? '' : v).trim(); }
function menit_(hhmm) { const p = str_(hhmm, 'HH:mm').split(':'); return (+p[0]) * 60 + (+p[1] || 0); }

function getConfig_() {
  const cache = CacheService.getScriptCache();
  const c = cache.get('config');
  if (c) return JSON.parse(c);
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEET.SET);
  const cfg = {};
  if (sh && sh.getLastRow() > 1) {
    sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(r => { if (r[0]) cfg[str_(r[0])] = r[1] instanceof Date ? fmt_(r[1], 'HH:mm') : r[1]; });
  }
  const out = {
    nama_instansi: str_(cfg.nama_instansi) || 'Presensi Online',
    lat: Number(cfg.lat_kantor), lng: Number(cfg.lng_kantor),
    radius: Number(cfg.radius_meter) || 100,
    jam_masuk: str_(cfg.jam_masuk) || '08:00', jam_pulang: str_(cfg.jam_pulang) || '16:00',
    toleransi: Number(cfg.toleransi_menit) || 0, buka_absen: str_(cfg.buka_absen) || '05:00',
    wajib_selfie: str_(cfg.wajib_selfie).toUpperCase() !== 'TIDAK',
    hari_kerja: str_(cfg.hari_kerja || '1,2,3,4,5').split(',').map(Number),
    password_admin: str_(cfg.password_admin),
    folder_foto_id: str_(cfg.folder_foto_id),
  };
  cache.put('config', JSON.stringify(out), 300);
  return out;
}

/** Hapus cache pengaturan otomatis saat sheet Pengaturan diedit (trigger sederhana). */
function onEdit(e) {
  if (e && e.range && e.range.getSheet().getName() === SHEET.SET) CacheService.getScriptCache().remove('config');
}

/** Jarak dua koordinat dalam meter (rumus Haversine). */
function jarak_(lat1, lng1, lat2, lng2) {
  const R = 6371000, rad = x => x * Math.PI / 180;
  const dLat = rad(lat2 - lat1), dLng = rad(lng2 - lng1);
  const a = Math.sin(dLat / 2) ** 2 + Math.cos(rad(lat1)) * Math.cos(rad(lat2)) * Math.sin(dLng / 2) ** 2;
  return Math.round(2 * R * Math.asin(Math.sqrt(a)));
}

/* Token sesi ditandatangani HMAC (tidak bergantung CacheService yang maksimal 6 jam).
   "kunci" ikut ditandatangani: mengganti PIN / password admin otomatis membatalkan token lama. */
function rahasia_() {
  const p = PropertiesService.getScriptProperties();
  let s = p.getProperty('RAHASIA_TOKEN');
  if (!s) { s = Utilities.getUuid() + Utilities.getUuid(); p.setProperty('RAHASIA_TOKEN', s); }
  return s;
}
function tandaTangan_(teks) {
  return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(teks, rahasia_())).replace(/=+$/, '');
}
function buatToken_(jenis, id, kunci, ms) {
  const isi = [jenis, Utilities.base64EncodeWebSafe(id).replace(/=+$/, ''), Date.now() + ms].join('.');
  return isi + '.' + tandaTangan_(isi + '|' + kunci);
}
/** Mengembalikan id pemilik token bila valid; kunciDari(id) memberi PIN/password terkini. */
function bacaToken_(token, jenis, kunciDari) {
  const p = String(token || '').split('.');
  if (p.length !== 4 || p[0] !== jenis || !(Number(p[2]) > Date.now())) return null;
  const id = Utilities.newBlob(Utilities.base64DecodeWebSafe(p[1])).getDataAsString();
  const kunci = kunciDari(id);
  if (kunci == null || tandaTangan_(p.slice(0, 3).join('.') + '|' + kunci) !== p[3]) return null;
  return id;
}

function folderFoto_() {
  const cfg = getConfig_();
  if (cfg.folder_foto_id) {
    try { return DriveApp.getFolderById(cfg.folder_foto_id); } catch (e) { /* folder terhapus, buat ulang */ }
  }
  const folder = DriveApp.createFolder('Foto Presensi - ' + cfg.nama_instansi);
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEET.SET);
  const rows = sh.getRange(2, 1, Math.max(1, sh.getLastRow() - 1), 1).getValues();
  const idx = rows.findIndex(r => r[0] === 'folder_foto_id');
  if (idx >= 0) sh.getRange(idx + 2, 2).setValue(folder.getId());
  else sh.appendRow(['folder_foto_id', folder.getId(), 'Dibuat otomatis, jangan diubah']);
  CacheService.getScriptCache().remove('config');
  return folder;
}

function karyawan_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEET.KAR);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 6).getValues()
    .filter(r => str_(r[0]))
    .map(r => ({ nip: str_(r[0]), nama: str_(r[1]), jabatan: str_(r[2]), unit: str_(r[3]), pin: str_(r[4]), aktif: str_(r[5]).toUpperCase() !== 'TIDAK' }));
}

/** Semua baris presensi (opsional difilter tanggal awalan, contoh '2026-10' atau '2026-10-20'). */
function presensi_(prefix) {
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEET.PRE);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, HEAD_PRE.length).getValues()
    .map(r => ({ id: str_(r[0]), tanggal: str_(r[1]), nip: str_(r[2]), nama: str_(r[3]), jenis: str_(r[4]), waktu: str_(r[5], 'HH:mm:ss'), status: str_(r[6]),
      telat: Number(r[7]) || 0, lat: r[8], lng: r[9], jarak: r[10], akurasi: r[11], foto: str_(r[12]), ket: str_(r[13]) }))
    .filter(r => !prefix || r.tanggal.indexOf(prefix) === 0);
}

function libur_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEET.LIB);
  if (!sh || sh.getLastRow() < 2) return {};
  const m = {};
  sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(r => { if (r[0]) m[str_(r[0])] = str_(r[1]); });
  return m;
}

function statusHariIni_(nip) {
  const rows = presensi_(today_()).filter(r => r.nip === nip);
  const pick = j => rows.filter(r => r.jenis === j)[0] || null;
  return { masuk: pick('MASUK'), pulang: pick('PULANG'), izin: rows.filter(r => r.jenis === 'IZIN' || r.jenis === 'SAKIT')[0] || null };
}

/* ============================== KARYAWAN ============================== */

/** Login karyawan dengan NIP + PIN. Mengembalikan token sesi dan status hari ini. */
function login(nip, pin) {
  nip = String(nip || '').trim();
  const cache = CacheService.getScriptCache();
  const kSalah = 'salah_' + nip;
  const salah = Number(cache.get(kSalah)) || 0;
  if (salah >= MAKS_SALAH_PIN) throw new Error('Terlalu banyak PIN salah. Coba lagi 15 menit lagi.');
  const k = karyawan_().filter(x => x.nip === nip)[0];
  if (!k || k.pin !== String(pin || '').trim()) {
    cache.put(kSalah, String(salah + 1), 900);
    throw new Error('NIP atau PIN salah.');
  }
  if (!k.aktif) throw new Error('Akun Anda tidak aktif. Hubungi admin.');
  cache.remove(kSalah);
  return infoKaryawan_(k, buatToken_('k', k.nip, k.pin, SESI_KARYAWAN_HARI * 86400000));
}

function infoKaryawan_(k, token) {
  const cfg = getConfig_();
  const now = new Date();
  return {
    token: token,
    nip: k.nip, nama: k.nama, jabatan: k.jabatan, unit: k.unit,
    hariIni: statusHariIni_(k.nip),
    hariKerja: cfg.hari_kerja.indexOf(+fmt_(now, 'u') % 7) >= 0 && !libur_()[today_()],
    kantor: { lat: cfg.lat, lng: cfg.lng, radius: cfg.radius },
    jam: { masuk: cfg.jam_masuk, pulang: cfg.jam_pulang, toleransi: cfg.toleransi, buka: cfg.buka_absen },
    wajibSelfie: cfg.wajib_selfie,
    serverTime: now.getTime(),
  };
}

function sesiKaryawan_(token) {
  const daftar = karyawan_();
  const cari = nip => daftar.filter(x => x.nip === nip)[0];
  const nip = bacaToken_(token, 'k', nip => (cari(nip) || {}).pin);
  if (!nip) throw new Error('Sesi berakhir, silakan masuk lagi.');
  const k = cari(nip);
  if (!k.aktif) throw new Error('Akun Anda tidak aktif. Hubungi admin.');
  return k;
}

/** Refresh status (dipanggil setelah halaman dibuka ulang dengan token tersimpan). */
function cekSesi(token) {
  return infoKaryawan_(sesiKaryawan_(token), token);
}

/**
 * Simpan presensi masuk / pulang.
 * p = { token, jenis: 'MASUK'|'PULANG', lat, lng, akurasi, foto (base64 jpeg tanpa prefix), perangkat }
 */
function absen(p) {
  const k = sesiKaryawan_(p.token);
  const cfg = getConfig_();
  const jenis = p.jenis === 'PULANG' ? 'PULANG' : 'MASUK';
  const now = new Date();
  const tgl = fmt_(now, 'yyyy-MM-dd');
  const jamNow = fmt_(now, 'HH:mm:ss');
  const menitNow = menit_(fmt_(now, 'HH:mm'));
  const dow = +fmt_(now, 'u') % 7;   // u: 1=Senin..7=Minggu -> 0=Minggu

  if (cfg.hari_kerja.indexOf(dow) < 0) throw new Error('Hari ini bukan hari kerja.');
  const lib = libur_();
  if (lib[tgl]) throw new Error('Hari ini libur: ' + lib[tgl] + '.');

  // Validasi lokasi di server (nilai dari browser tetap dicek ulang di sini)
  const lat = Number(p.lat), lng = Number(p.lng), akurasi = Math.round(Number(p.akurasi) || 0);
  if (!isFinite(lat) || !isFinite(lng) || (lat === 0 && lng === 0)) throw new Error('Lokasi tidak terbaca. Aktifkan GPS lalu coba lagi.');
  if (akurasi > 200) throw new Error('Sinyal GPS kurang akurat (±' + akurasi + ' m). Pindah ke area terbuka lalu coba lagi.');
  const jarak = jarak_(lat, lng, cfg.lat, cfg.lng);
  if (jarak > cfg.radius) throw new Error('Anda berada ' + jarak + ' m dari kantor. Maksimal ' + cfg.radius + ' m.');

  if (cfg.wajib_selfie && !p.foto) throw new Error('Foto selfie wajib diambil.');
  if (p.foto && p.foto.length > 400000) throw new Error('Ukuran foto terlalu besar.');

  if (jenis === 'MASUK' && menitNow < menit_(cfg.buka_absen)) throw new Error('Absen masuk dibuka pukul ' + cfg.buka_absen + '.');

  // Kunci agar dua request bersamaan tidak sama-sama lolos cek "sudah absen"
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const st = statusHariIni_(k.nip);
    if (st.izin) throw new Error('Anda sudah mengajukan ' + st.izin.jenis.toLowerCase() + ' hari ini.');
    if (jenis === 'MASUK' && st.masuk) throw new Error('Anda sudah absen masuk pukul ' + st.masuk.waktu + '.');
    if (jenis === 'PULANG' && !st.masuk) throw new Error('Belum ada absen masuk hari ini.');
    if (jenis === 'PULANG' && st.pulang) throw new Error('Anda sudah absen pulang pukul ' + st.pulang.waktu + '.');

    let status = 'Tepat waktu', telat = 0;
    if (jenis === 'MASUK') {
      telat = Math.max(0, menitNow - menit_(cfg.jam_masuk));
      if (telat > cfg.toleransi) status = 'Terlambat'; else telat = 0;
    } else if (menitNow < menit_(cfg.jam_pulang)) {
      status = 'Pulang cepat';
    }

    let fotoId = '';
    if (p.foto) {
      const blob = Utilities.newBlob(Utilities.base64Decode(p.foto), 'image/jpeg', tgl + '_' + k.nip + '_' + jenis + '.jpg');
      fotoId = folderFoto_().createFile(blob).getId();
    }
    const id = 'P' + fmt_(now, 'yyMMddHHmmss') + k.nip;
    SpreadsheetApp.getActive().getSheetByName(SHEET.PRE).appendRow([
      id, tgl, k.nip, k.nama, jenis, jamNow, status, telat, lat, lng, jarak, akurasi, fotoId, String(p.ket || '').slice(0, 200), String(p.perangkat || '').slice(0, 120),
    ]);
    SpreadsheetApp.flush();
    return { ok: true, jenis: jenis, waktu: jamNow, status: status, telat: telat, jarak: jarak, nama: k.nama };
  } finally {
    lock.releaseLock();
  }
}

/** Pengajuan izin / sakit untuk hari ini (tanpa cek lokasi). */
function ajukanIzin(p) {
  const k = sesiKaryawan_(p.token);
  const jenis = p.jenis === 'SAKIT' ? 'SAKIT' : 'IZIN';
  const ket = String(p.ket || '').trim();
  if (ket.length < 5) throw new Error('Tuliskan keterangan minimal 5 karakter.');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const st = statusHariIni_(k.nip);
    if (st.masuk) throw new Error('Anda sudah absen masuk hari ini.');
    if (st.izin) throw new Error('Pengajuan hari ini sudah ada.');
    const now = new Date();
    SpreadsheetApp.getActive().getSheetByName(SHEET.PRE).appendRow([
      'P' + fmt_(now, 'yyMMddHHmmss') + k.nip, fmt_(now, 'yyyy-MM-dd'), k.nip, k.nama, jenis, fmt_(now, 'HH:mm:ss'), jenis === 'SAKIT' ? 'Sakit' : 'Izin', 0, '', '', '', '', '', ket.slice(0, 200), String(p.perangkat || '').slice(0, 120),
    ]);
    SpreadsheetApp.flush();
    return { ok: true, jenis: jenis };
  } finally {
    lock.releaseLock();
  }
}

/** Riwayat 31 hari terakhir milik karyawan yang login. */
function riwayatSaya(token) {
  const k = sesiKaryawan_(token);
  const batas = fmt_(new Date(Date.now() - 31 * 86400000), 'yyyy-MM-dd');
  const per = {};
  presensi_().filter(r => r.nip === k.nip && r.tanggal >= batas).forEach(r => {
    per[r.tanggal] = per[r.tanggal] || { tanggal: r.tanggal };
    per[r.tanggal][r.jenis.toLowerCase()] = { waktu: r.waktu, status: r.status, telat: r.telat, ket: r.ket };
  });
  return Object.keys(per).sort().reverse().map(t => per[t]);
}

/* ============================== ADMIN ============================== */

function adminLogin(password) {
  const cfg = getConfig_();
  const cache = CacheService.getScriptCache();
  const salah = Number(cache.get('salah_admin')) || 0;
  if (salah >= MAKS_SALAH_PIN) throw new Error('Terlalu banyak percobaan. Coba lagi 15 menit lagi.');
  if (!cfg.password_admin || String(password) !== cfg.password_admin) {
    cache.put('salah_admin', String(salah + 1), 900);
    throw new Error('Password salah.');
  }
  cache.remove('salah_admin');
  const token = buatToken_('a', 'admin', cfg.password_admin, SESI_ADMIN_JAM * 3600000);
  return { token: token, instansi: cfg.nama_instansi, sheetUrl: SpreadsheetApp.getActive().getUrl() };
}

function cekAdmin_(token) {
  if (!bacaToken_(token, 'a', () => getConfig_().password_admin || null)) throw new Error('Sesi admin berakhir, silakan masuk lagi.');
}

/** Ringkasan satu tanggal: siapa hadir, terlambat, izin, dan belum absen. */
function dashboard(token, tanggal) {
  cekAdmin_(token);
  const cfg = getConfig_();
  tanggal = tanggal || today_();
  const rows = presensi_(tanggal);
  const kar = karyawan_().filter(k => k.aktif);
  const list = kar.map(k => {
    const r = rows.filter(x => x.nip === k.nip);
    const g = j => r.filter(x => x.jenis === j)[0] || null;
    const iz = r.filter(x => x.jenis === 'IZIN' || x.jenis === 'SAKIT')[0] || null;
    return { nip: k.nip, nama: k.nama, jabatan: k.jabatan, unit: k.unit, masuk: g('MASUK'), pulang: g('PULANG'), izin: iz };
  });
  const hadir = list.filter(x => x.masuk);
  const dow = new Date(tanggal + 'T12:00:00').getDay();
  // Grafik 14 hari kerja terakhir: jumlah hadir & terlambat
  const tren = [];
  const semua = presensi_();
  const lib = libur_();
  for (let i = 0, d = new Date(tanggal + 'T12:00:00'); tren.length < 14 && i < 40; i++, d = new Date(d.getTime() - 86400000)) {
    const t = fmt_(d, 'yyyy-MM-dd');
    if (cfg.hari_kerja.indexOf(d.getDay()) < 0 || lib[t]) continue;
    const m = semua.filter(x => x.tanggal === t && x.jenis === 'MASUK');
    tren.unshift({ tanggal: t, hadir: m.length, terlambat: m.filter(x => x.status === 'Terlambat').length });
  }
  return {
    tanggal: tanggal,
    hariKerja: cfg.hari_kerja.indexOf(dow) >= 0 && !lib[tanggal],
    libur: lib[tanggal] || '',
    total: kar.length,
    hadir: hadir.length,
    terlambat: hadir.filter(x => x.masuk.status === 'Terlambat').length,
    izin: list.filter(x => x.izin).length,
    belum: list.filter(x => !x.masuk && !x.izin).length,
    rataJam: hadir.length ? Math.round(hadir.reduce((s, x) => s + menit_(x.masuk.waktu), 0) / hadir.length) : null,
    list: list,
    tren: tren,
    jam: { masuk: cfg.jam_masuk, pulang: cfg.jam_pulang },
  };
}

/** Rekap satu bulan (format 'yyyy-MM') per karyawan. */
function rekap(token, bulan) {
  cekAdmin_(token);
  const cfg = getConfig_();
  bulan = bulan || fmt_(new Date(), 'yyyy-MM');
  const lib = libur_();
  const hariIni = today_();
  // Hari kerja dalam bulan tsb (sampai hari ini jika bulan berjalan)
  const tgl = [];
  const [y, m] = bulan.split('-').map(Number);
  for (let d = 1; d <= new Date(y, m, 0).getDate(); d++) {
    const t = bulan + '-' + ('0' + d).slice(-2);
    if (t > hariIni) break;
    const dow = new Date(y, m - 1, d).getDay();
    if (cfg.hari_kerja.indexOf(dow) >= 0 && !lib[t]) tgl.push(t);
  }
  const rows = presensi_(bulan);
  const data = karyawan_().filter(k => k.aktif).map(k => {
    const r = rows.filter(x => x.nip === k.nip);
    const masuk = r.filter(x => x.jenis === 'MASUK');
    const izin = r.filter(x => x.jenis === 'IZIN').length;
    const sakit = r.filter(x => x.jenis === 'SAKIT').length;
    const adaData = {};
    r.forEach(x => { if (x.jenis !== 'PULANG') adaData[x.tanggal] = 1; });
    // Hari ini belum dihitung alpa karena masih bisa absen
    const alpa = tgl.filter(t => !adaData[t] && t !== hariIni).length;
    const terlambat = masuk.filter(x => x.status === 'Terlambat');
    return {
      nip: k.nip, nama: k.nama, jabatan: k.jabatan, unit: k.unit,
      hadir: masuk.length, terlambat: terlambat.length, menitTelat: terlambat.reduce((s, x) => s + x.telat, 0),
      pulangCepat: r.filter(x => x.status === 'Pulang cepat').length,
      tanpaPulang: masuk.filter(x => x.tanggal !== hariIni && !r.some(z => z.jenis === 'PULANG' && z.tanggal === x.tanggal)).length,
      izin: izin, sakit: sakit, alpa: alpa,
      // Hari ini hanya dihitung jika karyawan sudah ada catatan (belum datang ≠ tidak hadir)
      persen: (n => n ? Math.round(masuk.length / n * 100) : 0)(tgl.filter(t => t !== hariIni || adaData[t]).length),
    };
  });
  return { bulan: bulan, hariKerja: tgl.length, data: data };
}

/** Tulis rekap ke sheet baru "Rekap yyyy-MM" agar bisa dicetak / dibagikan dari Google Sheets. */
function simpanRekapKeSheet(token, bulan) {
  const r = rekap(token, bulan);
  const ss = SpreadsheetApp.getActive();
  const nama = 'Rekap ' + r.bulan;
  let sh = ss.getSheetByName(nama);
  if (sh) sh.clear(); else sh = ss.insertSheet(nama);
  const head = ['NIP', 'Nama', 'Jabatan', 'Unit', 'Hadir', 'Terlambat', 'Total telat (menit)', 'Pulang cepat', 'Tidak absen pulang', 'Izin', 'Sakit', 'Alpa', 'Kehadiran (%)'];
  sh.getRange(1, 1).setValue('Rekap presensi ' + r.bulan + ' · ' + r.hariKerja + ' hari kerja').setFontWeight('bold');
  sh.getRange(3, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#0b1b3f').setFontColor('#ffffff');
  if (r.data.length) {
    sh.getRange(4, 1, r.data.length, head.length).setValues(r.data.map(x => [x.nip, x.nama, x.jabatan, x.unit, x.hadir, x.terlambat, x.menitTelat, x.pulangCepat, x.tanpaPulang, x.izin, x.sakit, x.alpa, x.persen]));
  }
  sh.setFrozenRows(3);
  return { url: ss.getUrl() + '#gid=' + sh.getSheetId(), nama: nama };
}

/** Foto selfie diambil lewat server (bukan link publik) agar tetap privat. */
function fotoPresensi(token, fileId) {
  cekAdmin_(token);
  const file = DriveApp.getFileById(fileId);
  if (file.getParents().next().getId() !== folderFoto_().getId()) throw new Error('Foto tidak valid.');
  return 'data:image/jpeg;base64,' + Utilities.base64Encode(file.getBlob().getBytes());
}

/* ============================== DATA CONTOH ============================== */

/**
 * Opsional: isi 20 karyawan + presensi 30 hari terakhir agar dashboard & rekap langsung terlihat.
 * Jalankan dari editor setelah setup(). Hapus isi sheet Karyawan & Presensi sebelum dipakai sungguhan.
 */
function buatDataContoh() {
  const ss = SpreadsheetApp.getActive();
  const kar = ss.getSheetByName(SHEET.KAR), pre = ss.getSheetByName(SHEET.PRE);
  if (pre.getLastRow() > 1) throw new Error('Sheet Presensi sudah berisi data. Data contoh hanya untuk spreadsheet baru.');
  const nama = [['Rina Wulandari', 'Staf Admin', 'Umum'], ['Dimas Prasetyo', 'Supervisor', 'Operasional'], ['Ayu Lestari', 'Akuntan', 'Keuangan'], ['Bagus Santoso', 'Teknisi', 'Operasional'],
    ['Nadia Putri', 'Staf HR', 'SDM'], ['Fajar Nugroho', 'Teknisi', 'Operasional'], ['Sari Kusuma', 'Kasir', 'Keuangan'], ['Yoga Pratama', 'Staf Gudang', 'Logistik'],
    ['Intan Permata', 'Customer Service', 'Layanan'], ['Hendra Wijaya', 'Kepala Gudang', 'Logistik'], ['Laras Ayuningtyas', 'Desainer', 'Pemasaran'], ['Rizky Maulana', 'Sales', 'Pemasaran'],
    ['Maya Sari', 'Customer Service', 'Layanan'], ['Arif Hidayat', 'Driver', 'Logistik'], ['Tika Rahmawati', 'Staf Admin', 'Umum'], ['Galih Saputra', 'Teknisi', 'Operasional'],
    ['Wulan Dari', 'Sales', 'Pemasaran'], ['Eko Purnomo', 'Satpam', 'Umum'], ['Dewi Anggraini', 'Staf Keuangan', 'Keuangan'], ['Andi Firmansyah', 'Programmer', 'TI']];
  kar.getRange('A:A').setNumberFormat('@'); kar.getRange('E:E').setNumberFormat('@');
  if (kar.getLastRow() > 1) kar.getRange(2, 1, kar.getLastRow() - 1, 6).clearContent();
  const daftar = nama.map((n, i) => [String(1001 + i), n[0], n[1], n[2], '1234', 'YA']);
  kar.getRange(2, 1, daftar.length, 6).setValues(daftar);

  const cfg = getConfig_(), lib = libur_();
  const now = new Date(), hariIni = today_(), menitNow = menit_(fmt_(now, 'HH:mm'));
  const jm = menit_(cfg.jam_masuk), jp = menit_(cfg.jam_pulang);
  const rows = [];
  const pad = n => ('0' + n).slice(-2);
  const jam = m => pad(Math.floor(m / 60)) + ':' + pad(m % 60) + ':' + pad(Math.floor(Math.random() * 60));
  const titik = () => { const r = Math.random() * cfg.radius * 0.8, a = Math.random() * 2 * Math.PI; return [cfg.lat + r * Math.cos(a) / 111320, cfg.lng + r * Math.sin(a) / (111320 * Math.cos(cfg.lat * Math.PI / 180))]; };
  // Tiap karyawan punya "kebiasaan": rata-rata datang & peluang telat berbeda
  const gaya = daftar.map((_, i) => ({ rata: jm - 25 + (i * 7) % 30, telat: [0.02, 0.05, 0.1, 0.25][i % 4] }));
  for (let h = 30; h >= 0; h--) {
    const d = new Date(now.getTime() - h * 86400000), tgl = fmt_(d, 'yyyy-MM-dd');
    if (cfg.hari_kerja.indexOf(+fmt_(d, 'u') % 7) < 0 || lib[tgl]) continue;
    daftar.forEach((k, i) => {
      const r = Math.random();
      if (r < 0.03) { rows.push(['P' + tgl.replace(/-/g, '').slice(2) + '0730' + k[0], tgl, k[0], k[1], r < 0.015 ? 'SAKIT' : 'IZIN', '06:45:00', r < 0.015 ? 'Sakit' : 'Izin', 0, '', '', '', '', '', r < 0.015 ? 'Demam, surat dokter menyusul' : 'Keperluan keluarga', 'contoh']); return; }
      if (r < 0.05) return;   // alpa
      let m = gaya[i].rata + Math.round((Math.random() - 0.5) * 16);
      if (Math.random() < gaya[i].telat) m = jm + cfg.toleransi + 1 + Math.floor(Math.random() * 40);
      if (tgl === hariIni && m >= menitNow) return;   // belum datang
      const telat = Math.max(0, m - jm), st = telat > cfg.toleransi ? 'Terlambat' : 'Tepat waktu';
      let [la, ln] = titik();
      rows.push(['P' + tgl.replace(/-/g, '').slice(2) + jam(m).replace(/:/g, '') + k[0], tgl, k[0], k[1], 'MASUK', jam(m), st, st === 'Terlambat' ? telat : 0, la, ln, jarak_(la, ln, cfg.lat, cfg.lng), 8 + Math.floor(Math.random() * 25), '', '', 'contoh']);
      const mp = Math.random() < 0.04 ? jp - 30 - Math.floor(Math.random() * 60) : jp + Math.floor(Math.random() * 50);
      if (tgl === hariIni && mp >= menitNow) return;
      if (Math.random() < 0.02) return;   // lupa absen pulang
      [la, ln] = titik();
      rows.push(['P' + tgl.replace(/-/g, '').slice(2) + jam(mp).replace(/:/g, '') + k[0], tgl, k[0], k[1], 'PULANG', jam(mp), mp < jp ? 'Pulang cepat' : 'Tepat waktu', 0, la, ln, jarak_(la, ln, cfg.lat, cfg.lng), 8 + Math.floor(Math.random() * 25), '', '', 'contoh']);
    });
  }
  rows.sort((a, b) => (a[1] + a[5]).localeCompare(b[1] + b[5]));
  pre.getRange('B:C').setNumberFormat('@'); pre.getRange('F:F').setNumberFormat('@');
  if (rows.length) pre.getRange(2, 1, rows.length, HEAD_PRE.length).setValues(rows);
  return daftar.length + ' karyawan & ' + rows.length + ' baris presensi dibuat. PIN semua karyawan contoh: 1234';
}
