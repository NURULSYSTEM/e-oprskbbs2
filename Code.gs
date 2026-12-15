/**
 * =====================================================================
 *  e-OPR (Electronic One Page Report) — Code.gs
 *  Backend Google Apps Script
 *    • Google Sheets  = pangkalan data OPR
 *    • Google Drive   = simpanan gambar dokumentasi (PERIBADI, tidak awam)
 *
 *  LANGKAH PERTAMA: pilih fungsi  setup  di bar atas → tekan Run.
 *  setup() selamat dijalankan semula — ia TIDAK memadam data sedia ada.
 * =====================================================================
 */

const APP = {
  TZ: 'Asia/Kuala_Lumpur',
  DB_NAME: 'e-OPR - Database',
  FOLDER_NAME: 'e-OPR - Dokumentasi',
  SH_OPR: 'OPR',
  SH_USERS: 'Pengguna',
  SH_SET: 'Tetapan',
  SH_LOG: 'Log Akses',
  LOG_MAX_ROWS: 20000,
  MAX_PHOTO_BYTES: 6 * 1024 * 1024
};

const HEADERS = [
  'ID OPR', 'Tarikh Rekod', 'Tarikh Aktiviti', 'Masa', 'Tajuk Program / Aktiviti',
  'Bidang', 'Unit / Panitia', 'Jenis Aktiviti', 'Peringkat', 'Tempat', 'Penganjur',
  'Objektif', 'Ringkasan / Impak', 'Disediakan Oleh', 'Jawatan',
  'Foto 1', 'Foto 2', 'Foto 3', 'Foto 4', 'Tarikh Dikemas Kini', 'Dikemas Kini Oleh',
  'Kekuatan', 'Kelemahan', 'Impak', 'Tarikh Tamat', 'Bil. Murid', 'Bil. Guru'
];
const C = { ID: 0, CREATED: 1, FOTO1: 15 };
const LOG_HEADERS = ['Tarikh & Masa', 'Emel', 'Nama', 'Tindakan', 'ID OPR', 'Tajuk OPR', 'Catatan'];

const SETTINGS_DEFAULT = [
  ['Nama Sekolah', 'SK BANDAR BARU SELAYANG (2)'],
  ['Alamat Sekolah', 'PERSIARAN 2 FASA 2C, BANDAR BARU SELAYANG, 68100 BATU CAVES, SELANGOR DARUL EHSAN.'],
  ['Maklumat Tambahan', ''],
  ['ID Logo (Google Drive)', ''],
  ['Dibangunkan Oleh', 'Pn. Nurul Syuhada binti Ibrahim']
];
const BIDANG_LIST = ['Kurikulum', 'Hal Ehwal Murid', 'Kokurikulum'];

/* =====================================================================
   WEB APP
   ===================================================================== */
function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('e-OPR | Electronic One Page Report')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/* =====================================================================
   SETUP (jalankan sekali; selamat dijalankan semula)
   ===================================================================== */
function setup() {
  const props = PropertiesService.getScriptProperties();

  // 1) Google Sheet (pangkalan data)
  let ss = null, isNew = false;
  const sheetId = props.getProperty('SHEET_ID');
  if (sheetId) {
    try {
      if (!DriveApp.getFileById(sheetId).isTrashed()) ss = SpreadsheetApp.openById(sheetId);
    } catch (e) { ss = null; }
  }
  if (!ss) {
    ss = SpreadsheetApp.create(APP.DB_NAME);
    props.setProperty('SHEET_ID', ss.getId());
    isNew = true;
  }
  ss.setSpreadsheetTimeZone(APP.TZ);
  ensureOprSheet_(ss, isNew);
  ensureUsersSheet_(ss);
  ensureSettingsSheet_(ss);
  ensureLogSheet_(ss);

  // 2) Folder Google Drive utama
  let folder = null;
  const folderId = props.getProperty('FOLDER_ID');
  if (folderId) {
    try { folder = DriveApp.getFolderById(folderId); if (folder.isTrashed()) folder = null; } catch (e) { folder = null; }
  }
  if (!folder) {
    folder = DriveApp.createFolder(APP.FOLDER_NAME);
    props.setProperty('FOLDER_ID', folder.getId());
  }

  const msg = [
    '✅ SETUP e-OPR SELESAI',
    'Pangkalan data (Google Sheet): ' + ss.getUrl(),
    'Folder gambar (Google Drive) : ' + folder.getUrl(),
    'Bilangan OPR sedia ada       : ' + Math.max(ss.getSheetByName(APP.SH_OPR).getLastRow() - 1, 0),
    '',
    'Seterusnya:',
    '1. Buka Google Sheet di atas → helaian "Tetapan" → isi nama & alamat sekolah.',
    '2. Helaian "Pengguna" → senaraikan emel guru yang dibenarkan.',
    '3. Deploy sebagai Web App (lihat panduan).'
  ].join('\n');
  Logger.log(msg);
  return msg;
}

/** Semak sistem tanpa mengubah data. Jalankan selepas setup(). */
function ujiSistem() {
  const out = [];
  const ss = db_();
  out.push('✅ Sheet dibuka: ' + ss.getName());
  [APP.SH_OPR, APP.SH_USERS, APP.SH_SET].forEach(function (n) {
    out.push((ss.getSheetByName(n) ? '✅' : '❌') + ' Helaian "' + n + '"');
  });
  const root = rootFolder_();
  out.push('✅ Folder dibuka: ' + root.getName());
  out.push('ℹ️ Bilangan OPR: ' + readAll_().length);
  out.push('ℹ️ Pemilik skrip: ' + Session.getEffectiveUser().getEmail());
  const cfg = getConfig_();
  out.push('ℹ️ Nama sekolah: ' + cfg.schoolName + (cfg.logoUrl ? ' (logo OK)' : ' (logo placeholder)'));
  Logger.log(out.join('\n'));
  return out.join('\n');
}

/**
 * SUSUN SEMULA NO. RUJUKAN (jalankan sekali dari editor, selepas memadam OPR ujian)
 * Menomborkan semula semua OPR mengikut tahun program: OPR-2026-001, 002, ...
 * Susunan: yang paling awal disimpan (Tarikh Rekod) mendapat nombor terkecil.
 * Nama folder gambar dalam Drive turut ditukar. Gambar & data lain tidak terjejas.
 */
function susunSemulaNoRujukan() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) throw new Error('Sistem sedang sibuk. Cuba lagi sebentar.');
  try {
    const sh = sheet_(APP.SH_OPR);
    const last = sh.getLastRow();
    if (last < 2) { Logger.log('Tiada OPR dalam Sheet.'); return 'Tiada OPR.'; }
    const vals = sh.getRange(2, 1, last - 1, 3).getDisplayValues();
    const rows = vals.map(function (r, i) {
      return { row: i + 2, id: clean_(r[0]).trim(), created: clean_(r[1]), tarikh: clean_(r[2]) };
    }).filter(function (r) { return r.id; });
    const yearOf = function (r) { return /^\d{4}/.test(r.tarikh) ? r.tarikh.slice(0, 4) : Utilities.formatDate(new Date(), APP.TZ, 'yyyy'); };
    rows.sort(function (a, b) {
      return yearOf(a).localeCompare(yearOf(b)) || a.created.localeCompare(b.created) || a.row - b.row;
    });
    const count = {};
    rows.forEach(function (r) { const y = yearOf(r); count[y] = (count[y] || 0) + 1; r.newId = 'OPR-' + y + '-' + pad3_(count[y]); });
    const changes = rows.filter(function (r) { return r.newId !== r.id; });
    if (!changes.length) { Logger.log('✅ Semua No. Rujukan sudah tersusun. Tiada perubahan.'); return 'Tiada perubahan.'; }
    // Fasa 1: nama sementara (elak nama folder bertembung)
    const folders = {};
    changes.forEach(function (r) { const f = oprFolder_(r.id, false); if (f) { f.setName('TMP-' + r.newId); folders[r.newId] = f; } });
    // Fasa 2: nama & ID baharu
    const out = ['✅ No. Rujukan disusun semula:'];
    changes.forEach(function (r) {
      if (folders[r.newId]) folders[r.newId].setName(r.newId);
      sh.getRange(r.row, 1).setNumberFormat('@').setValue(r.newId);
      out.push('   ' + r.id + '  →  ' + r.newId);
    });
    SpreadsheetApp.flush();
    Logger.log(out.join('\n'));
    return out.join('\n');
  } finally {
    lock.releaseLock();
  }
}

function ensureOprSheet_(ss, isNew) {
  let sh = ss.getSheetByName(APP.SH_OPR);
  if (!sh) sh = isNew ? ss.getSheets()[0].setName(APP.SH_OPR) : ss.insertSheet(APP.SH_OPR, 0);
  if (sh.getMaxColumns() < HEADERS.length) sh.insertColumnsAfter(sh.getMaxColumns(), HEADERS.length - sh.getMaxColumns());
  const head = sh.getRange(1, 1, 1, HEADERS.length);
  const cur = head.getDisplayValues()[0];
  HEADERS.forEach(function (h, i) { if (!cur[i]) sh.getRange(1, i + 1).setValue(h); });
  head.setFontWeight('bold').setBackground('#0B1F3A').setFontColor('#FFFFFF').setVerticalAlignment('middle');
  sh.setFrozenRows(1);
  sh.setRowHeight(1, 32);
  if (sh.getMaxRows() > 1) {
    sh.getRange(2, 1, sh.getMaxRows() - 1, HEADERS.length)
      .setNumberFormat('@')
      .setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP)
      .setVerticalAlignment('top');
  }
  const widths = [130, 140, 105, 110, 280, 120, 170, 120, 100, 160, 160, 260, 320, 180, 170, 160, 160, 160, 160, 140, 200, 280, 280, 280, 110, 90, 90];
  widths.forEach(function (w, i) { sh.setColumnWidth(i + 1, w); });
}

function ensureUsersSheet_(ss) {
  const sh = ss.getSheetByName(APP.SH_USERS) || ss.insertSheet(APP.SH_USERS);
  if (!sh.getRange('A1').getDisplayValue()) {
    sh.getRange(1, 1, 1, 3).setValues([['Emel', 'Nama', 'Catatan']]);
  }
  if (!sh.getRange('D1').getDisplayValue()) sh.getRange('D1').setValue('Peranan');
  sh.getRange(1, 1, 1, 4).setFontWeight('bold').setBackground('#0B1F3A').setFontColor('#FFFFFF');
  sh.setFrozenRows(1);
  sh.setColumnWidth(1, 280); sh.setColumnWidth(2, 240); sh.setColumnWidth(3, 260); sh.setColumnWidth(4, 120);
  if (sh.getLastRow() < 2) {
    sh.appendRow([Session.getEffectiveUser().getEmail(), 'Pentadbir e-OPR', 'Ditambah automatik oleh setup()', 'Pentadbir']);
  }
  sh.getRange('D1').setNote('Tulis "Pentadbir" untuk membenarkan pengguna itu melihat menu Log Akses. Biarkan kosong untuk guru biasa. Pemilik sistem sentiasa dianggap Pentadbir.');
  sh.getRange('A1').setNote(
    'Senaraikan emel guru yang dibenarkan menggunakan e-OPR, satu emel bagi setiap baris.\n\n' +
    'Pilihan: tulis @domain (contoh @sekolahanda.edu.my) untuk membenarkan semua akaun domain itu.\n' +
    'JANGAN tulis @moe-dl.edu.my — itu akan membenarkan semua akaun DELIMa di seluruh negara.'
  );
}

function ensureLogSheet_(ss) {
  let sh = ss.getSheetByName(APP.SH_LOG);
  if (!sh) sh = ss.insertSheet(APP.SH_LOG);
  if (!sh.getRange('A1').getDisplayValue()) sh.getRange(1, 1, 1, LOG_HEADERS.length).setValues([LOG_HEADERS]);
  sh.getRange(1, 1, 1, LOG_HEADERS.length).setFontWeight('bold').setBackground('#0B1F3A').setFontColor('#FFFFFF');
  sh.setFrozenRows(1);
  [150, 260, 200, 130, 120, 280, 280].forEach(function (w, i) { sh.setColumnWidth(i + 1, w); });
  sh.getRange('A1').setNote('Direkod secara automatik oleh e-OPR. Jangan ubah tajuk lajur. Rekod paling lama dibuang secara automatik apabila melebihi ' + APP.LOG_MAX_ROWS + ' baris.');
  return sh;
}

function ensureSettingsSheet_(ss) {
  const sh = ss.getSheetByName(APP.SH_SET) || ss.insertSheet(APP.SH_SET);
  if (!sh.getRange('A1').getDisplayValue()) sh.getRange(1, 1, 1, 2).setValues([['Perkara', 'Nilai']]);
  sh.getRange(1, 1, 1, 2).setFontWeight('bold').setBackground('#0B1F3A').setFontColor('#FFFFFF');
  sh.setFrozenRows(1);
  sh.setColumnWidth(1, 200); sh.setColumnWidth(2, 520);
  const keys = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 1).getDisplayValues().map(function (r) { return r[0]; }) : [];
  SETTINGS_DEFAULT.forEach(function (kv) { if (keys.indexOf(kv[0]) < 0) sh.appendRow(kv); });
  sh.getRange('A1').setNote('ID Logo: muat naik logo sekolah ke Google Drive pemilik sistem, kemudian tampal pautan atau ID fail di sini.');
}

/* =====================================================================
   API — dipanggil oleh Index.html melalui google.script.run
   ===================================================================== */
function getBootstrap() {
  const user = currentUser_();
  log_(user, 'Masuk');
  return { user: user, config: getConfig_(), items: readAll_(), visitors: user.isAdmin ? visitorStats_() : null };
}

/** Statistik pengunjung (dikira daripada Log Akses) — untuk pentadbir sahaja */
function getVisitorStats() {
  const user = currentUser_();
  if (!user.isAdmin) throw new Error('Hanya pentadbir boleh melihat statistik pengunjung.');
  return visitorStats_();
}
function visitorStats_() {
  try {
    const sh = logSheet_();
    const last = sh.getLastRow();
    const out = { todayVisits: 0, todayUsers: 0, weekVisits: 0, weekUsers: 0, totalVisits: 0, totalUsers: 0, since: '' };
    if (last < 2) return out;
    const today = Utilities.formatDate(new Date(), APP.TZ, 'yyyy-MM-dd');
    const wk = Utilities.formatDate(new Date(Date.now() - 6 * 24 * 3600 * 1000), APP.TZ, 'yyyy-MM-dd');
    const tU = {}, wU = {}, aU = {};
    // 6 bulan terakhir (termasuk bulan semasa)
    const months = [], mU = {}, now = new Date();
    for (let k = 5; k >= 0; k--) {
      const key = Utilities.formatDate(new Date(now.getFullYear(), now.getMonth() - k, 15), APP.TZ, 'yyyy-MM');
      months.push({ m: key, visits: 0, users: 0 }); mU[key] = {};
    }
    sh.getRange(2, 1, last - 1, 4).getDisplayValues().forEach(function (r) {
      if (clean_(r[3]) !== 'Masuk') return;
      const d = clean_(r[0]).slice(0, 10), e = String(r[1]).toLowerCase();
      if (!out.since || d < out.since) out.since = d;
      out.totalVisits++; aU[e] = 1;
      if (d >= wk) { out.weekVisits++; wU[e] = 1; }
      if (d === today) { out.todayVisits++; tU[e] = 1; }
      const mk = d.slice(0, 7);
      if (mU[mk]) { mU[mk][e] = 1; months.forEach(function (x) { if (x.m === mk) x.visits++; }); }
    });
    months.forEach(function (x) { x.users = Object.keys(mU[x.m]).length; });
    out.monthly = months;
    out.todayUsers = Object.keys(tU).length; out.weekUsers = Object.keys(wU).length; out.totalUsers = Object.keys(aU).length;
    return out;
  } catch (e) { return null; }
}

/** Log Akses — untuk pentadbir sahaja */
function getAccessLog(limit, from, to) {
  const user = currentUser_();
  if (!user.isAdmin) throw new Error('Hanya pentadbir boleh melihat Log Akses.');
  const sh = logSheet_();
  const last = sh.getLastRow();
  if (last < 2) return { total: 0, rows: [], capped: false };
  const n = Math.min(Math.max(parseInt(limit, 10) || 1500, 1), 3000);
  const isDate = function (s) { return /^\d{4}-\d{2}-\d{2}$/.test(String(s || '')); };
  const toObj = function (r) {
    r = r.map(clean_);
    return { t: r[0], email: r[1], name: r[2], action: r[3], id: r[4], tajuk: r[5], note: r[6] };
  };
  if (isDate(from) || isDate(to)) {
    // Julat tarikh: imbas semua rekod, pulangkan yang terbaharu dahulu (maksimum n)
    const all = sh.getRange(2, 1, last - 1, LOG_HEADERS.length).getDisplayValues();
    const out = [];
    for (let i = all.length - 1; i >= 0; i--) {
      const d = clean_(all[i][0]).slice(0, 10);
      if (isDate(from) && d < from) continue;
      if (isDate(to) && d > to) continue;
      out.push(toObj(all[i]));
      if (out.length >= n) break;
    }
    return { total: last - 1, rows: out, capped: out.length >= n };
  }
  const start = Math.max(2, last - n + 1);
  const vals = sh.getRange(start, 1, last - start + 1, LOG_HEADERS.length).getDisplayValues();
  return { total: last - 1, rows: vals.reverse().map(toObj), capped: last - 1 > n };
}

function listOPR() {
  currentUser_();
  return readAll_();
}

function getOPR(id) {
  const user = currentUser_();
  const sh = sheet_(APP.SH_OPR);
  ensureCols_(sh, false);
  const row = findRow_(sh, id);
  if (!row) return null;
  const o = rowToObj_(sh.getRange(row, 1, 1, HEADERS.length).getDisplayValues()[0]);
  o.fotos = o.fotoIds.map(photoData_);
  log_(user, 'Lihat OPR', o.id, o.tajuk);
  return o;
}

function saveOPR(payload) {
  const user = currentUser_();
  const p = validate_(payload);
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) throw new Error('Sistem sedang sibuk menyimpan OPR lain. Sila cuba lagi sebentar.');
  try {
    const sh = sheet_(APP.SH_OPR);
    ensureCols_(sh, true);
    const now = now_();
    let row = 0, old = null;
    if (p.id) {
      row = findRow_(sh, p.id);
      if (!row) throw new Error('Rekod ' + p.id + ' tidak dijumpai. Mungkin telah dipadam oleh pengguna lain.');
      old = sh.getRange(row, 1, 1, HEADERS.length).getDisplayValues()[0].map(clean_);
    }
    const id = p.id || nextId_(sh, p.tarikh);
    const folder = oprFolder_(id, true);
    const fotos = [0, 1, 2, 3].map(function (i) {
      return savePhoto_(folder, i, p.fotos[i], old ? extractId_(old[C.FOTO1 + i]) : '');
    });
    const rec = [
      id, old ? old[C.CREATED] : now, p.tarikh, p.masa, p.tajuk, p.bidang, p.unit, p.jenis, p.peringkat,
      p.tempat, p.penganjur, p.objektif, p.ringkasan, p.disediakan, p.jawatan,
      fotos[0], fotos[1], fotos[2], fotos[3], now, user.email, p.kekuatan, p.kelemahan, p.impak, p.tarikhTamat, p.murid, p.guru
    ];
    if (!row) row = Math.max(sh.getLastRow(), 1) + 1;
    sh.getRange(row, 1, 1, HEADERS.length).setNumberFormat('@').setValues([rec.map(safeCell_)]);
    SpreadsheetApp.flush();
    log_(user, old ? 'Kemas Kini OPR' : 'Cipta OPR', id, p.tajuk);
    return { item: rowToObj_(rec) };
  } finally {
    lock.releaseLock();
  }
}

function deleteOPR(id) {
  const user = currentUser_();
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) throw new Error('Sistem sedang sibuk. Sila cuba lagi sebentar.');
  try {
    const sh = sheet_(APP.SH_OPR);
    const row = findRow_(sh, id);
    if (!row) throw new Error('Rekod ' + id + ' tidak dijumpai. Mungkin telah dipadam.');
    const r = rowToObj_(sh.getRange(row, 1, 1, HEADERS.length).getDisplayValues()[0]);
    sh.deleteRow(row);
    r.fotoIds.forEach(trash_);
    const f = oprFolder_(id, false);
    if (f) f.setTrashed(true); // boleh dipulihkan dari Sampah Drive pemilik dalam 30 hari
    log_(user, 'Padam OPR', id, r.tajuk);
    return { ok: true, id: id };
  } finally {
    lock.releaseLock();
  }
}

/* =====================================================================
   AKSES — hanya emel dalam helaian "Pengguna"
   ===================================================================== */
function currentUser_() {
  const email = String(Session.getActiveUser().getEmail() || '').trim().toLowerCase();
  if (!email) {
    log_({ email: '', name: '' }, 'Ditolak', '', '', 'Akaun tidak dapat dikenal pasti');
    throw new Error('AKSES: Akaun Google anda tidak dapat dikenal pasti. Pastikan anda log masuk dengan akaun sekolah/organisasi yang sama dengan pemilik sistem.');
  }
  const owner = String(Session.getEffectiveUser().getEmail() || '').trim().toLowerCase();
  const sh = sheet_(APP.SH_USERS);
  const rows = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 4).getDisplayValues() : [];
  let ok = email === owner, name = '', isAdmin = email === owner;
  rows.forEach(function (r) {
    const e = String(r[0]).trim().toLowerCase();
    if (!e) return;
    if (e === email) {
      ok = true; name = String(r[1] || '').trim();
      if (/pentadbir|admin/i.test(String(r[3] || ''))) isAdmin = true;
    }
    else if (e.charAt(0) === '@' && email.slice(-e.length) === e) { ok = true; }
  });
  if (!ok) {
    log_({ email: email, name: '' }, 'Ditolak', '', '', 'Emel tidak didaftarkan dalam helaian Pengguna');
    throw new Error('AKSES: Akaun ' + email + ' belum didaftarkan sebagai pengguna e-OPR. Sila hubungi pentadbir sistem untuk menambah emel anda dalam helaian "Pengguna".');
  }
  return { email: email, name: name, isAdmin: isAdmin };
}

/* =====================================================================
   UTILITI DALAMAN
   ===================================================================== */
let SS_CACHE_ = null;
function db_() {
  if (SS_CACHE_) return SS_CACHE_;
  const id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  if (!id) throw new Error('Sistem belum disediakan. Pentadbir perlu menjalankan fungsi setup() dalam editor Apps Script.');
  try { SS_CACHE_ = SpreadsheetApp.openById(id); } catch (e) {
    throw new Error('Pangkalan data e-OPR tidak dapat dibuka. Pentadbir perlu menjalankan setup() semula.');
  }
  return SS_CACHE_;
}
function sheet_(name) {
  const sh = db_().getSheetByName(name);
  if (!sh) throw new Error('Helaian "' + name + '" tidak dijumpai. Pentadbir perlu menjalankan setup() semula.');
  return sh;
}
function logSheet_() {
  const sh = db_().getSheetByName(APP.SH_LOG);
  return sh || ensureLogSheet_(db_());
}
/** Rekod satu aktiviti. Ralat di sini tidak akan menggagalkan operasi utama. */
function log_(user, action, id, tajuk, note) {
  try {
    const sh = logSheet_();
    // tanda ' di depan supaya tarikh & ID disimpan sebagai teks (bukan ditukar oleh Sheets)
    sh.appendRow(["'" + now_(), user.email || '(tidak dikenal pasti)', user.name || '', action, id ? "'" + id : '', safeCell_(tajuk || ''), safeCell_(note || '')]);
    if (sh.getLastRow() > APP.LOG_MAX_ROWS + 1) sh.deleteRows(2, 2000);
  } catch (e) { /* abaikan */ }
}

function rootFolder_() {
  const id = PropertiesService.getScriptProperties().getProperty('FOLDER_ID');
  if (!id) throw new Error('Folder dokumentasi belum disediakan. Jalankan setup().');
  try { return DriveApp.getFolderById(id); } catch (e) {
    throw new Error('Folder dokumentasi tidak dapat dibuka. Jalankan setup() semula.');
  }
}
function oprFolder_(id, create) {
  const root = rootFolder_();
  const it = root.getFoldersByName(id);
  while (it.hasNext()) { const f = it.next(); if (!f.isTrashed()) return f; }
  return create ? root.createFolder(id) : null;
}

/** Pastikan lajur & tajuk baharu wujud (untuk Sheet yang dicipta oleh versi lama) */
function ensureCols_(sh, writeHeaders) {
  if (sh.getMaxColumns() < HEADERS.length) sh.insertColumnsAfter(sh.getMaxColumns(), HEADERS.length - sh.getMaxColumns());
  if (!writeHeaders) return;
  const head = sh.getRange(1, 1, 1, HEADERS.length);
  const cur = head.getDisplayValues()[0];
  let changed = false;
  HEADERS.forEach(function (h, i) { if (!cur[i]) { sh.getRange(1, i + 1).setValue(h); changed = true; } });
  if (changed) head.setFontWeight('bold').setBackground('#0B1F3A').setFontColor('#FFFFFF');
}

function readAll_() {
  const sh = sheet_(APP.SH_OPR);
  ensureCols_(sh, false);
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, HEADERS.length).getDisplayValues()
    .filter(function (r) { return r[0]; })
    .map(rowToObj_);
}
function rowToObj_(r) {
  r = r.map(clean_);
  return {
    id: r[0], createdAt: r[1], tarikh: r[2], masa: r[3], tajuk: r[4], bidang: r[5], unit: r[6],
    jenis: r[7], peringkat: r[8], tempat: r[9], penganjur: r[10], objektif: r[11], ringkasan: r[12],
    disediakan: r[13], jawatan: r[14], fotoIds: [r[15], r[16], r[17], r[18]].map(extractId_),
    updatedAt: r[19], updatedBy: r[20] || '', kekuatan: r[21] || '', kelemahan: r[22] || '', impak: r[23] || '', tarikhTamat: r[24] || '', murid: r[25] || '', guru: r[26] || ''
  };
}
function findRow_(sh, id) {
  if (!id) return 0;
  const last = sh.getLastRow();
  if (last < 2) return 0;
  const cell = sh.getRange(2, 1, last - 1, 1).createTextFinder(String(id)).matchEntireCell(true).findNext();
  return cell ? cell.getRow() : 0;
}
function nextId_(sh, tarikh) {
  // No. Rujukan: OPR-TAHUN-001, bermula semula setiap tahun (ikut tahun program)
  const y = /^\d{4}/.test(tarikh) ? tarikh.slice(0, 4) : Utilities.formatDate(new Date(), APP.TZ, 'yyyy');
  const last = sh.getLastRow();
  const ids = last > 1 ? sh.getRange(2, 1, last - 1, 1).getDisplayValues() : [];
  let max = 0;
  ids.forEach(function (r) {
    const m = /^OPR-(\d{4})-(\d+)$/.exec(clean_(r[0]).trim());
    if (m && m[1] === y) max = Math.max(max, parseInt(m[2], 10));
  });
  return 'OPR-' + y + '-' + pad3_(max + 1);
}
function pad3_(n) { n = String(n); while (n.length < 3) n = '0' + n; return n; }

function savePhoto_(folder, i, spec, oldId) {
  const name = 'Foto ' + (i + 1);
  // Kekalkan gambar lama (hanya jika ia memang gambar lama slot yang sama)
  if (spec && spec.keep) {
    if (oldId && String(spec.keep) === oldId && exists_(oldId)) return fileUrl_(oldId);
    if (oldId) trash_(oldId);
    return '';
  }
  // Gambar baharu
  if (spec && spec.data) {
    const m = /^data:(image\/(?:jpeg|png|webp|gif));base64,([A-Za-z0-9+/=]+)$/.exec(String(spec.data));
    if (!m) throw new Error('Format Gambar ' + (i + 1) + ' tidak sah.');
    const bytes = Utilities.base64Decode(m[2]);
    if (bytes.length > APP.MAX_PHOTO_BYTES) throw new Error('Gambar ' + (i + 1) + ' terlalu besar.');
    const ext = { 'image/jpeg': '.jpg', 'image/png': '.png', 'image/webp': '.webp', 'image/gif': '.gif' }[m[1]];
    const file = folder.createFile(Utilities.newBlob(bytes, m[1], name + ext));
    if (oldId) trash_(oldId);
    return fileUrl_(file.getId());
  }
  // Slot dikosongkan
  if (oldId) trash_(oldId);
  return '';
}
/** Baca gambar dari Drive peribadi & hantar sebagai data URL (tiada perkongsian awam). */
function photoData_(fid) {
  if (!fid) return null;
  try {
    const f = DriveApp.getFileById(fid);
    if (f.isTrashed()) return null;
    const b = f.getBlob();
    return { id: fid, dataUrl: 'data:' + b.getContentType() + ';base64,' + Utilities.base64Encode(b.getBytes()) };
  } catch (e) { return null; }
}
function exists_(fid) { try { return !DriveApp.getFileById(fid).isTrashed(); } catch (e) { return false; } }
function trash_(fid) { if (!fid) return; try { DriveApp.getFileById(fid).setTrashed(true); } catch (e) { /* abaikan */ } }
function fileUrl_(fid) { return 'https://drive.google.com/file/d/' + fid + '/view'; }
function extractId_(s) {
  s = String(s || '').trim();
  const m = /\/d\/([-\w]{20,})/.exec(s) || /[?&]id=([-\w]{20,})/.exec(s) || /^([-\w]{20,})$/.exec(s);
  return m ? m[1] : '';
}

function getConfig_() {
  const sh = sheet_(APP.SH_SET);
  const map = {};
  if (sh.getLastRow() > 1) {
    sh.getRange(2, 1, sh.getLastRow() - 1, 2).getDisplayValues().forEach(function (r) { map[String(r[0]).trim()] = String(r[1]).trim(); });
  }
  const logo = photoData_(extractId_(map['ID Logo (Google Drive)']));
  return {
    schoolName: map['Nama Sekolah'] || 'SK BANDAR BARU SELAYANG (2)',
    schoolAddress: map['Alamat Sekolah'] || 'PERSIARAN 2 FASA 2C, BANDAR BARU SELAYANG, 68100 BATU CAVES, SELANGOR DARUL EHSAN.',
    schoolMeta: map['Maklumat Tambahan'] || '',
    logoUrl: logo ? logo.dataUrl : '',
    ownerName: map['Dibangunkan Oleh'] || 'Pn. Nurul Syuhada binti Ibrahim'
  };
}

function validate_(p) {
  if (!p || typeof p !== 'object') throw new Error('Data borang tidak sah.');
  const s = function (k, max) { return String(p[k] == null ? '' : p[k]).trim().slice(0, max); };
  const o = {
    id: s('id', 40), tajuk: s('tajuk', 150), tarikh: s('tarikh', 10), tarikhTamat: s('tarikhTamat', 10), masa: s('masa', 20),
    tempat: s('tempat', 120), penganjur: s('penganjur', 120), bidang: s('bidang', 40),
    unit: s('unit', 80), jenis: s('jenis', 80), peringkat: s('peringkat', 80),
    objektif: s('objektif', 1000), ringkasan: s('ringkasan', 2000),
    disediakan: s('disediakan', 100), jawatan: s('jawatan', 100),
    kekuatan: s('kekuatan', 1200), kelemahan: s('kelemahan', 1200), impak: s('impak', 1200),
    murid: /^\d{1,5}$/.test(s('murid', 5)) ? s('murid', 5) : '', guru: /^\d{1,5}$/.test(s('guru', 5)) ? s('guru', 5) : '',
    fotos: Array.isArray(p.fotos) ? p.fotos.slice(0, 4) : []
  };
  const req = { tajuk: 'Tajuk', tarikh: 'Tarikh', masa: 'Masa', tempat: 'Tempat', penganjur: 'Penganjur', bidang: 'Bidang',
    unit: 'Unit / Panitia', jenis: 'Jenis Aktiviti', peringkat: 'Peringkat', objektif: 'Objektif',
    ringkasan: 'Ringkasan / Impak', disediakan: 'Disediakan Oleh', jawatan: 'Jawatan' };
  const missing = Object.keys(req).filter(function (k) { return !o[k]; }).map(function (k) { return req[k]; });
  if (missing.length) throw new Error('Ruangan wajib belum diisi: ' + missing.join(', ') + '.');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(o.tarikh)) throw new Error('Format tarikh tidak sah.');
  if (o.tarikhTamat && (!/^\d{4}-\d{2}-\d{2}$/.test(o.tarikhTamat) || o.tarikhTamat < o.tarikh)) throw new Error('Tarikh tamat tidak sah.');
  if (o.tarikhTamat === o.tarikh) o.tarikhTamat = '';
  if (BIDANG_LIST.indexOf(o.bidang) < 0) throw new Error('Bidang tidak sah.');
  if (o.id && !/^OPR-\d{4}-\d{3,}$/.test(o.id)) throw new Error('ID OPR tidak sah.');
  while (o.fotos.length < 4) o.fotos.push(null);
  return o;
}

function now_() { return Utilities.formatDate(new Date(), APP.TZ, 'yyyy-MM-dd HH:mm:ss'); }
/** Elak teks ditafsir sebagai formula Sheets */
function safeCell_(v) { v = String(v == null ? '' : v); return /^[=+\-@]/.test(v) ? "'" + v : v; }
function clean_(v) { v = String(v == null ? '' : v); return v.charAt(0) === "'" ? v.slice(1) : v; }
