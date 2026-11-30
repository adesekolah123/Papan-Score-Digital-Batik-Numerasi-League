/**
 * ============================================================
 *  PAPAN SKOR CERDAS CERMAT  -  Code.gs (BACKEND)
 *  Google Apps Script + Google Sheets (tanpa backend eksternal)
 * ============================================================
 *  Fungsi berakhiran "_" bersifat privat (tidak bisa dipanggil
 *  dari browser). Fungsi lain dipanggil via google.script.run.
 */

var CFG = {
  APP_TITLE: 'Papan Skor Cerdas Cermat',
  SHEET_KELOMPOK: 'DATA_KELOMPOK',
  SHEET_RIWAYAT: 'RIWAYAT_SKOR',
  SHEET_PENGATURAN: 'PENGATURAN',
  GROUP_IDS: ['K1', 'K2', 'K3'],
  DEFAULT_PIN: '1234',
  PIN_SALT: 'cerdas-cermat-v1',
  MAX_NOMINAL: 100000,
  MAX_TIMER_SEC: 5999,
  LOCK_WAIT_MS: 20000,
  HISTORY_LIMIT: 100,
  MAX_PIN_FAILS: 5,
  PIN_FAIL_TTL: 300
};

var JENIS = {
  TAMBAH: 'Penambahan Skor',
  KURANG: 'Pengurangan Skor',
  TARUHAN_BENAR: 'Taruhan Benar',
  TARUHAN_SALAH: 'Taruhan Salah',
  TARUHAN_BATAL: 'Pembatalan Taruhan',
  SKOR_AWAL: 'Pengaturan Skor Awal',
  RESET: 'Reset Skor'
};

/* ============================================================
 *  1. ENTRY POINT WEB APP
 * ============================================================ */

function doGet(e) {
  var t = HtmlService.createTemplateFromFile('Index');
  t.mode = (e && e.parameter && e.parameter.mode) ? String(e.parameter.mode) : '';
  return t.evaluate()
    .setTitle(CFG.APP_TITLE)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/** Menyisipkan file HTML lain (Style, Script) ke Index.html */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/** Menu di Google Sheets (hanya bila script dibuat dari dalam Sheets) */
function onOpen() {
  try {
    SpreadsheetApp.getUi()
      .createMenu('Papan Skor')
      .addItem('Inisialisasi / Perbaiki Database', 'initDatabase')
      .addItem('Reset PIN operator ke 1234', 'resetPinKeDefault')
      .addToUi();
  } catch (e) { /* abaikan */ }
}

/* ============================================================
 *  2. DATABASE (GOOGLE SHEETS)
 * ============================================================ */

/** Jalankan SEKALI dari editor Apps Script. Aman dijalankan ulang. */
function initDatabase() {
  var lock = LockService.getScriptLock();
  lock.waitLock(CFG.LOCK_WAIT_MS);
  try {
    initDatabaseInternal_();
  } finally {
    lock.releaseLock();
  }
  var msg = 'Database siap. Sheet: ' + CFG.SHEET_KELOMPOK + ', ' + CFG.SHEET_RIWAYAT + ', ' + CFG.SHEET_PENGATURAN +
    '. PIN operator awal: ' + CFG.DEFAULT_PIN + ' (segera ganti di menu Pengaturan).';
  Logger.log(msg);
  try { SpreadsheetApp.getActive().toast(msg, 'Papan Skor', 8); } catch (e) { /* abaikan */ }
  return msg;
}

/** Jika lupa PIN: jalankan fungsi ini dari editor Apps Script. */
function resetPinKeDefault() {
  PropertiesService.getScriptProperties().setProperty('PIN_HASH', hashPin_(CFG.DEFAULT_PIN));
  CacheService.getScriptCache().remove('PIN_FAILS');
  var msg = 'PIN operator dikembalikan ke ' + CFG.DEFAULT_PIN;
  Logger.log(msg);
  try { SpreadsheetApp.getActive().toast(msg, 'Papan Skor', 6); } catch (e) { /* abaikan */ }
  return msg;
}

function initDatabaseInternal_() {
  var ss = getSS_();
  var shK = getOrCreateSheet_(ss, CFG.SHEET_KELOMPOK, ['ID Kelompok', 'Nama Kelompok', 'Skor', 'Status']);
  var shR = getOrCreateSheet_(ss, CFG.SHEET_RIWAYAT,
    ['Timestamp', 'ID Transaksi', 'Kelompok', 'Jenis Transaksi', 'Nominal', 'Skor Sebelum', 'Skor Sesudah', 'Keterangan']);
  var shP = getOrCreateSheet_(ss, CFG.SHEET_PENGATURAN, ['Parameter', 'Nilai']);

  // Format kolom: teks (anti rumus) dan angka
  shK.getRange('A:B').setNumberFormat('@');
  shK.getRange('D:D').setNumberFormat('@');
  shK.getRange('C:C').setNumberFormat('0');
  shR.getRange('A:A').setNumberFormat('yyyy-mm-dd hh:mm:ss');
  shR.getRange('B:D').setNumberFormat('@');
  shR.getRange('H:H').setNumberFormat('@');
  shR.getRange('E:G').setNumberFormat('0');
  shP.getRange('A:A').setNumberFormat('@');

  // Data kelompok awal
  if (shK.getLastRow() < 4) {
    shK.getRange(2, 1, 3, 4).setValues([
      ['K1', 'Kelompok 1', 0, 'AKTIF'],
      ['K2', 'Kelompok 2', 0, 'AKTIF'],
      ['K3', 'Kelompok 3', 0, 'AKTIF']
    ]);
  }

  // Pengaturan default (hanya yang belum ada)
  var defaults = [
    ['NAMA_PERTANDINGAN', 'Cerdas Cermat'],
    ['STATUS_PERTANDINGAN', 'BERJALAN'],
    ['DURASI_PERMAINAN_MENIT', 30],
    ['WAKTU_TIMER_DETIK', 60],
    ['SUARA', 'ON'],
    ['SKOR_AWAL_K1', 0],
    ['SKOR_AWAL_K2', 0],
    ['SKOR_AWAL_K3', 0],
    ['MULAI_PERTANDINGAN', Date.now()]
  ];
  var existing = readSettings_();
  var toAdd = defaults.filter(function (d) { return !existing.hasOwnProperty(d[0]); });
  if (toAdd.length) {
    shP.getRange(shP.getLastRow() + 1, 1, toAdd.length, 2).setValues(toAdd);
  }

  var props = PropertiesService.getScriptProperties();
  if (!props.getProperty('PIN_HASH')) {
    props.setProperty('PIN_HASH', hashPin_(CFG.DEFAULT_PIN));
  }
  if (!props.getProperty('TIMER_STATE')) {
    var sec = Number(readSettings_().WAKTU_TIMER_DETIK) || 60;
    saveTimer_({ status: 'IDLE', durationMs: sec * 1000, remainingMs: sec * 1000, endAt: 0 });
  }

  SpreadsheetApp.flush();
  CacheService.getScriptCache().put('DB_OK', '1', 21600);
}

function getOrCreateSheet_(ss, name, headers) {
  var sh = ss.getSheetByName(name) || ss.insertSheet(name);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers])
      .setFontWeight('bold')
      .setBackground('#0a6b3a')
      .setFontColor('#ffffff');
    sh.setFrozenRows(1);
  }
  return sh;
}

function getSS_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (ss) return ss;
  var id = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  if (id) return SpreadsheetApp.openById(id);
  throw fail_('Spreadsheet tidak ditemukan. Buat script dari menu Ekstensi > Apps Script di dalam Google Sheets.');
}

function sheet_(name) {
  var sh = getSS_().getSheetByName(name);
  if (!sh) {
    CacheService.getScriptCache().remove('DB_OK');
    throw fail_('Sheet "' + name + '" tidak ditemukan. Muat ulang halaman (database dibuat ulang otomatis) atau jalankan initDatabase.');
  }
  return sh;
}

/** Membuat sheet secara otomatis jika belum tersedia. */
function ensureDatabase_() {
  var cache = CacheService.getScriptCache();
  if (cache.get('DB_OK')) return;
  var ss = getSS_();
  var ok = ss.getSheetByName(CFG.SHEET_KELOMPOK) && ss.getSheetByName(CFG.SHEET_RIWAYAT) &&
    ss.getSheetByName(CFG.SHEET_PENGATURAN) &&
    PropertiesService.getScriptProperties().getProperty('PIN_HASH');
  if (!ok) {
    var lock = LockService.getScriptLock();
    if (!lock.tryLock(CFG.LOCK_WAIT_MS)) throw fail_('Server sedang menyiapkan database. Coba lagi sebentar.');
    try { initDatabaseInternal_(); } finally { lock.releaseLock(); }
  }
  cache.put('DB_OK', '1', 21600);
}

function readGroups_() {
  var v = sheet_(CFG.SHEET_KELOMPOK).getRange(2, 1, 3, 4).getValues();
  return v.map(function (r, i) {
    return { id: String(r[0]), nama: String(r[1]), skor: Number(r[2]) || 0, status: String(r[3]), row: i + 2 };
  });
}

function getGroup_(id) {
  var gs = readGroups_();
  for (var i = 0; i < gs.length; i++) if (gs[i].id === String(id)) return gs[i];
  throw fail_('Kelompok tidak ditemukan.');
}

function publicGroup_(g) {
  return { id: g.id, nama: g.nama, skor: g.skor, status: g.status };
}

function readSettings_() {
  var sh = getSS_().getSheetByName(CFG.SHEET_PENGATURAN);
  var o = {};
  if (!sh) return o;
  var last = sh.getLastRow();
  if (last < 2) return o;
  sh.getRange(2, 1, last - 1, 2).getValues().forEach(function (r) {
    if (r[0] !== '') o[String(r[0])] = r[1];
  });
  return o;
}

function writeSettings_(obj) {
  var sh = sheet_(CFG.SHEET_PENGATURAN);
  var last = sh.getLastRow();
  var keys = last >= 2 ? sh.getRange(2, 1, last - 1, 1).getValues().map(function (r) { return String(r[0]); }) : [];
  Object.keys(obj).forEach(function (k) {
    var idx = keys.indexOf(k);
    if (idx >= 0) {
      sh.getRange(idx + 2, 2).setValue(obj[k]);
    } else {
      sh.getRange(sh.getLastRow() + 1, 1, 1, 2).setValues([[k, obj[k]]]);
      keys.push(k);
    }
  });
}

function publicSettings_(s) {
  return {
    namaPertandingan: String(s.NAMA_PERTANDINGAN || 'Cerdas Cermat'),
    status: String(s.STATUS_PERTANDINGAN || 'BERJALAN'),
    durasiPermainanMenit: Number(s.DURASI_PERMAINAN_MENIT) || 0,
    waktuTimerDetik: Number(s.WAKTU_TIMER_DETIK) || 0,
    suara: String(s.SUARA || 'ON') !== 'OFF',
    mulai: Number(s.MULAI_PERTANDINGAN) || 0,
    skorAwal: {
      K1: Number(s.SKOR_AWAL_K1) || 0,
      K2: Number(s.SKOR_AWAL_K2) || 0,
      K3: Number(s.SKOR_AWAL_K3) || 0
    }
  };
}

function readHistory_(limit) {
  var sh = sheet_(CFG.SHEET_RIWAYAT);
  var last = sh.getLastRow();
  if (last < 2) return [];
  var n = Math.min(limit, last - 1);
  var vals = sh.getRange(last - n + 1, 1, n, 8).getValues();
  var tz = Session.getScriptTimeZone();
  return vals.reverse().map(function (r) {
    return {
      waktu: (r[0] instanceof Date) ? Utilities.formatDate(r[0], tz, 'dd/MM/yyyy HH:mm:ss') : String(r[0]),
      id: String(r[1]),
      kelompok: String(r[2]),
      jenis: String(r[3]),
      nominal: Number(r[4]) || 0,
      sebelum: Number(r[5]) || 0,
      sesudah: Number(r[6]) || 0,
      ket: String(r[7] || '')
    };
  });
}

/* ============================================================
 *  3. KEAMANAN OPERATOR (PIN) + UTILITAS
 * ============================================================ */

function fail_(msg, code) {
  var e = new Error(msg);
  e.userError = true;
  e.code = code || '';
  return e;
}

/** Pembungkus: semua fungsi publik mengembalikan {ok:false,error} bila gagal. */
function safe_(fn) {
  try {
    return fn();
  } catch (e) {
    var msg = (e && e.message) ? e.message : String(e);
    if (!e || !e.userError) {
      console.error(e && e.stack ? e.stack : msg);
      msg = 'Terjadi kesalahan di server: ' + msg;
    }
    return { ok: false, error: msg, code: (e && e.code) || '' };
  }
}

function withLock_(fn) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(CFG.LOCK_WAIT_MS)) {
    throw fail_('Server sedang sibuk. Silakan tekan tombol sekali lagi.');
  }
  try {
    return fn();
  } finally {
    lock.releaseLock();
  }
}

function hashPin_(pin) {
  var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, CFG.PIN_SALT + String(pin), Utilities.Charset.UTF_8);
  return Utilities.base64Encode(bytes);
}

function isDefaultPin_() {
  return PropertiesService.getScriptProperties().getProperty('PIN_HASH') === hashPin_(CFG.DEFAULT_PIN);
}

function requireOperator_(pin) {
  ensureDatabase_();
  var cache = CacheService.getScriptCache();
  var fails = parseInt(cache.get('PIN_FAILS') || '0', 10);
  if (fails >= CFG.MAX_PIN_FAILS) {
    throw fail_('Terlalu banyak PIN salah. Coba lagi dalam 5 menit.', 'LOCKOUT');
  }
  var stored = PropertiesService.getScriptProperties().getProperty('PIN_HASH');
  if (!pin || hashPin_(pin) !== stored) {
    cache.put('PIN_FAILS', String(fails + 1), CFG.PIN_FAIL_TTL);
    throw fail_('PIN operator salah.', 'PIN');
  }
  if (fails > 0) cache.remove('PIN_FAILS');
}

function toInt_(v, label) {
  if (v === null || v === undefined || String(v).trim() === '') {
    throw fail_((label || 'Nilai') + ' tidak boleh kosong.');
  }
  var n = Number(v);
  if (!isFinite(n) || Math.floor(n) !== n) {
    throw fail_((label || 'Nilai') + ' harus berupa angka bulat.');
  }
  return n;
}

function cleanText_(v, label, max, required) {
  var s = String(v === null || v === undefined ? '' : v).replace(/[\u0000-\u001f]/g, ' ').trim();
  if (required && !s) throw fail_(label + ' tidak boleh kosong.');
  if (s.length > max) throw fail_(label + ' maksimal ' + max + ' karakter.');
  return s;
}

function cleanTrxId_(id) {
  var s = String(id || '');
  return /^[A-Za-z0-9\-]{6,40}$/.test(s) ? s : '';
}

function newTrxId_() {
  return 'TRX-' + Utilities.getUuid().replace(/-/g, '').slice(0, 10).toUpperCase();
}

function isDuplicateTrx_(id) {
  if (!id) return false;
  var sh = sheet_(CFG.SHEET_RIWAYAT);
  var last = sh.getLastRow();
  if (last < 2) return false;
  var n = Math.min(300, last - 1);
  var vals = sh.getRange(last - n + 1, 2, n, 1).getValues();
  for (var i = 0; i < vals.length; i++) if (String(vals[i][0]) === id) return true;
  return false;
}

function ensureMatchActive_() {
  var s = readSettings_();
  if (String(s.STATUS_PERTANDINGAN) === 'SELESAI') {
    throw fail_('Pertandingan sudah berakhir. Mulai pertandingan baru untuk melanjutkan.');
  }
}

/* ============================================================
 *  4. TRANSAKSI SKOR (ATOMIK)
 * ============================================================ */

/**
 * Menulis riwayat + skor sekaligus. Bila ada kegagalan, riwayat yang sudah
 * ditulis dihapus dan skor dikembalikan sehingga tidak ada perubahan parsial.
 * Harus dipanggil di dalam withLock_.
 */
function applyBatch_(changes, singleTrxId) {
  if (!changes.length) return [];
  var shK = sheet_(CFG.SHEET_KELOMPOK);
  var shR = sheet_(CFG.SHEET_RIWAYAT);
  var all = readGroups_();
  var now = new Date();

  var rows = changes.map(function (c) {
    var id = (changes.length === 1 && singleTrxId) ? singleTrxId : newTrxId_();
    return [now, id, c.g.nama, c.jenis, c.nominal, c.g.skor, c.after, c.ket || ''];
  });

  var map = {};
  changes.forEach(function (c) { map[c.g.id] = c.after; });
  var newScores = all.map(function (g) { return [map.hasOwnProperty(g.id) ? map[g.id] : g.skor]; });
  var oldScores = all.map(function (g) { return [g.skor]; });

  var startRow = shR.getLastRow() + 1;
  try {
    shR.getRange(startRow, 1, rows.length, 8).setValues(rows);
    shK.getRange(2, 3, all.length, 1).setValues(newScores);
    SpreadsheetApp.flush();
  } catch (e) {
    console.error(e);
    try {
      shK.getRange(2, 3, all.length, 1).setValues(oldScores);
      shR.deleteRows(startRow, rows.length);
      SpreadsheetApp.flush();
    } catch (e2) { console.error(e2); }
    throw fail_('Transaksi gagal disimpan. Skor tidak berubah. Silakan ulangi.');
  }
  return rows.map(function (r) { return r[1]; });
}

function buildState_(withHistory) {
  var res = {
    ok: true,
    groups: readGroups_().map(publicGroup_),
    settings: publicSettings_(readSettings_()),
    timer: getTimer_()
  };
  if (withHistory) res.history = readHistory_(CFG.HISTORY_LIMIT);
  res.serverNow = Date.now();
  return res;
}

/* ============================================================
 *  5. API PUBLIK (dipanggil dari browser)
 * ============================================================ */

/** Status terbaru (dipanggil berkala oleh semua layar). Tanpa PIN. */
function getState(withHistory) {
  return safe_(function () {
    ensureDatabase_();
    return buildState_(!!withHistory);
  });
}

function verifyPin(pin) {
  return safe_(function () {
    requireOperator_(pin);
    return { ok: true, pinDefault: isDefaultPin_() };
  });
}

function changePin(pin, newPin) {
  return safe_(function () {
    requireOperator_(pin);
    var np = String(newPin || '');
    if (!/^\d{4,8}$/.test(np)) throw fail_('PIN baru harus 4-8 digit angka.');
    PropertiesService.getScriptProperties().setProperty('PIN_HASH', hashPin_(np));
    return { ok: true, serverNow: Date.now() };
  });
}

function changeScore(pin, groupId, delta, trxId) {
  return safe_(function () {
    requireOperator_(pin);
    var d = toInt_(delta, 'Nilai skor');
    if (d === 0 || Math.abs(d) > CFG.MAX_NOMINAL) throw fail_('Nilai skor tidak valid.');
    withLock_(function () {
      ensureMatchActive_();
      var id = cleanTrxId_(trxId);
      if (isDuplicateTrx_(id)) return; // permintaan ganda (retry) diabaikan
      var g = getGroup_(groupId);
      applyBatch_([{
        g: g,
        after: g.skor + d,
        nominal: d,
        jenis: d > 0 ? JENIS.TAMBAH : JENIS.KURANG,
        ket: (d > 0 ? 'Tambah ' : 'Kurang ') + Math.abs(d) + ' poin (manual)'
      }], id);
    });
    return buildState_(false);
  });
}

function processWager(pin, groupId, nominal, hasil, keterangan, trxId) {
  return safe_(function () {
    requireOperator_(pin);
    var n = toInt_(nominal, 'Nominal taruhan');
    if (n <= 0) throw fail_('Nominal taruhan harus lebih dari 0.');
    if (n > CFG.MAX_NOMINAL) throw fail_('Nominal taruhan terlalu besar.');
    var h = String(hasil);
    if (['BENAR', 'SALAH', 'BATAL'].indexOf(h) < 0) throw fail_('Hasil taruhan tidak valid.');
    var note = cleanText_(keterangan, 'Keterangan', 120, false);

    withLock_(function () {
      ensureMatchActive_();
      var id = cleanTrxId_(trxId);
      if (isDuplicateTrx_(id)) return;
      var g = getGroup_(groupId);
      var base = 'Taruhan ' + n + ' poin';
      var c;
      if (h === 'BENAR') {
        c = { g: g, after: g.skor + n, nominal: n, jenis: JENIS.TARUHAN_BENAR, ket: base + ' - BENAR' };
      } else if (h === 'SALAH') {
        c = { g: g, after: g.skor - n, nominal: -n, jenis: JENIS.TARUHAN_SALAH, ket: base + ' - SALAH' };
      } else {
        c = { g: g, after: g.skor, nominal: 0, jenis: JENIS.TARUHAN_BATAL, ket: base + ' - DIBATALKAN' };
      }
      if (note) c.ket += ' (' + note + ')';
      applyBatch_([c], id);
    });
    return buildState_(false);
  });
}

function renameGroup(pin, groupId, nama) {
  return safe_(function () {
    requireOperator_(pin);
    var name = cleanText_(nama, 'Nama kelompok', 30, true);
    withLock_(function () {
      var g = getGroup_(groupId);
      sheet_(CFG.SHEET_KELOMPOK).getRange(g.row, 2).setValue(name);
      SpreadsheetApp.flush();
    });
    return buildState_(false);
  });
}

function saveSettings(pin, data) {
  return safe_(function () {
    requireOperator_(pin);
    data = data || {};
    var names = data.nama || {};
    var init = data.skorAwal || {};
    var matchName = cleanText_(data.namaPertandingan, 'Nama pertandingan', 60, true);
    var waktu = toInt_(data.waktuTimerDetik, 'Waktu timer');
    if (waktu < 0 || waktu > CFG.MAX_TIMER_SEC) throw fail_('Waktu timer harus antara 00:00 dan 99:59.');
    var durasi = toInt_(data.durasiPermainanMenit, 'Durasi permainan');
    if (durasi < 0 || durasi > 600) throw fail_('Durasi permainan harus 0-600 menit.');

    var upd = {
      NAMA_PERTANDINGAN: matchName,
      WAKTU_TIMER_DETIK: waktu,
      DURASI_PERMAINAN_MENIT: durasi,
      SUARA: data.suara ? 'ON' : 'OFF'
    };
    var nameRows = [];
    CFG.GROUP_IDS.forEach(function (id) {
      nameRows.push([cleanText_(names[id], 'Nama ' + id, 30, true)]);
      var s = toInt_(init[id], 'Skor awal ' + id);
      if (Math.abs(s) > CFG.MAX_NOMINAL) throw fail_('Skor awal terlalu besar.');
      upd['SKOR_AWAL_' + id] = s;
    });

    withLock_(function () {
      var prev = Number(readSettings_().WAKTU_TIMER_DETIK);
      writeSettings_(upd);
      sheet_(CFG.SHEET_KELOMPOK).getRange(2, 2, 3, 1).setValues(nameRows);
      var t = getTimer_();
      if (prev !== waktu && t.status !== 'RUNNING') {
        saveTimer_({ status: 'IDLE', durationMs: waktu * 1000, remainingMs: waktu * 1000, endAt: 0 });
      }
      SpreadsheetApp.flush();
    });
    return buildState_(false);
  });
}

/** Menyimpan skor awal lalu menerapkannya ke skor saat ini (tercatat di riwayat). */
function applyInitialScores(pin, skorAwal) {
  return safe_(function () {
    requireOperator_(pin);
    skorAwal = skorAwal || {};
    var upd = {};
    CFG.GROUP_IDS.forEach(function (id) {
      var s = toInt_(skorAwal[id], 'Skor awal ' + id);
      if (Math.abs(s) > CFG.MAX_NOMINAL) throw fail_('Skor awal terlalu besar.');
      upd['SKOR_AWAL_' + id] = s;
    });
    withLock_(function () {
      ensureMatchActive_();
      writeSettings_(upd);
      var changes = [];
      readGroups_().forEach(function (g) {
        var target = upd['SKOR_AWAL_' + g.id];
        if (target !== g.skor) {
          changes.push({ g: g, after: target, nominal: target - g.skor, jenis: JENIS.SKOR_AWAL, ket: 'Skor awal diterapkan: ' + target });
        }
      });
      applyBatch_(changes);
    });
    return buildState_(false);
  });
}

function resetScores(pin) {
  return safe_(function () {
    requireOperator_(pin);
    withLock_(function () {
      ensureMatchActive_();
      var changes = [];
      readGroups_().forEach(function (g) {
        if (g.skor !== 0) {
          changes.push({ g: g, after: 0, nominal: -g.skor, jenis: JENIS.RESET, ket: 'Reset skor menjadi 0' });
        }
      });
      applyBatch_(changes);
    });
    return buildState_(false);
  });
}

function endMatch(pin) {
  return safe_(function () {
    requireOperator_(pin);
    withLock_(function () {
      var s = readSettings_();
      if (String(s.STATUS_PERTANDINGAN) === 'SELESAI') throw fail_('Pertandingan sudah berakhir.');
      var gs = readGroups_();
      var max = Math.max.apply(null, gs.map(function (g) { return g.skor; }));
      var tops = gs.filter(function (g) { return g.skor === max; });
      var statuses = gs.map(function (g) {
        return [g.skor === max ? (tops.length > 1 ? 'SERI' : 'JUARA') : 'SELESAI'];
      });
      sheet_(CFG.SHEET_KELOMPOK).getRange(2, 4, gs.length, 1).setValues(statuses);
      writeSettings_({ STATUS_PERTANDINGAN: 'SELESAI' });
      var t = getTimer_();
      if (t.status === 'RUNNING') {
        t.remainingMs = Math.max(0, t.endAt - Date.now());
        t.status = 'PAUSED';
        t.endAt = 0;
        saveTimer_(t);
      }
      SpreadsheetApp.flush();
    });
    return buildState_(false);
  });
}

function newMatch(pin) {
  return safe_(function () {
    requireOperator_(pin);
    withLock_(function () {
      var s = readSettings_();
      var changes = [];
      readGroups_().forEach(function (g) {
        var target = Number(s['SKOR_AWAL_' + g.id]) || 0;
        if (target !== g.skor) {
          changes.push({
            g: g, after: target, nominal: target - g.skor, jenis: JENIS.SKOR_AWAL,
            ket: 'Pertandingan baru: ' + String(s.NAMA_PERTANDINGAN || '')
          });
        }
      });
      applyBatch_(changes);
      sheet_(CFG.SHEET_KELOMPOK).getRange(2, 4, 3, 1).setValues([['AKTIF'], ['AKTIF'], ['AKTIF']]);
      writeSettings_({ STATUS_PERTANDINGAN: 'BERJALAN', MULAI_PERTANDINGAN: Date.now() });
      var sec = Number(s.WAKTU_TIMER_DETIK) || 60;
      saveTimer_({ status: 'IDLE', durationMs: sec * 1000, remainingMs: sec * 1000, endAt: 0 });
      SpreadsheetApp.flush();
    });
    return buildState_(false);
  });
}

/* ============================================================
 *  6. TIMER (berbasis timestamp, disimpan di server)
 * ============================================================
 *  status: IDLE | RUNNING | PAUSED | FINISHED
 *  RUNNING  -> endAt = waktu selesai (epoch ms)
 *  lainnya  -> remainingMs = sisa waktu
 */

function getTimerRaw_() {
  var p = PropertiesService.getScriptProperties().getProperty('TIMER_STATE');
  if (p) {
    try { return JSON.parse(p); } catch (e) { /* jatuh ke default */ }
  }
  return { status: 'IDLE', durationMs: 60000, remainingMs: 60000, endAt: 0 };
}

function getTimer_() {
  var t = getTimerRaw_();
  if (t.status === 'RUNNING' && Date.now() >= t.endAt) {
    t.status = 'FINISHED';
    t.remainingMs = 0;
  }
  return t;
}

function saveTimer_(t) {
  PropertiesService.getScriptProperties().setProperty('TIMER_STATE', JSON.stringify(t));
}

function timerCommand(pin, cmd, value, clientAt) {
  return safe_(function () {
    requireOperator_(pin);
    return withLock_(function () {
      var now = Date.now();
      // pakai waktu klik dari browser bila selisihnya wajar, agar tidak ada "loncatan" akibat latensi
      var at = (typeof clientAt === 'number' && Math.abs(clientAt - now) <= 5000) ? clientAt : now;
      var t = getTimer_();
      var dur = t.durationMs;
      var sec;

      switch (String(cmd)) {
        case 'SET':
          sec = toInt_(value, 'Waktu');
          if (sec < 0 || sec > CFG.MAX_TIMER_SEC) throw fail_('Waktu harus antara 00:00 dan 99:59.');
          if (t.status === 'RUNNING') throw fail_('Jeda timer (PAUSE) sebelum mengubah waktu.');
          t = { status: 'IDLE', durationMs: sec * 1000, remainingMs: sec * 1000, endAt: 0 };
          break;

        case 'START':
          if (t.status === 'RUNNING') throw fail_('Timer sudah berjalan.');
          if (t.status === 'PAUSED') throw fail_('Timer sedang dijeda. Gunakan RESUME.');
          if (value !== null && value !== undefined && value !== '') {
            sec = toInt_(value, 'Waktu');
            if (sec < 0 || sec > CFG.MAX_TIMER_SEC) throw fail_('Waktu harus antara 00:00 dan 99:59.');
            t.durationMs = sec * 1000;
            t.remainingMs = sec * 1000;
          } else if (t.status === 'FINISHED') {
            t.remainingMs = t.durationMs;
          }
          if (t.remainingMs <= 0) throw fail_('Atur waktu timer terlebih dahulu.');
          t.status = 'RUNNING';
          t.endAt = at + t.remainingMs;
          break;

        case 'PAUSE':
          if (t.status !== 'RUNNING') throw fail_('Timer tidak sedang berjalan.');
          t.remainingMs = Math.max(0, t.endAt - at);
          t.status = 'PAUSED';
          t.endAt = 0;
          break;

        case 'RESUME':
          if (t.status !== 'PAUSED') throw fail_('Timer tidak sedang dijeda.');
          t.status = 'RUNNING';
          t.endAt = at + t.remainingMs;
          break;

        case 'RESET':
          t = { status: 'IDLE', durationMs: dur, remainingMs: dur, endAt: 0 };
          break;

        case 'ADJUST':
          sec = toInt_(value, 'Penyesuaian');
          if (Math.abs(sec) > 3600) throw fail_('Penyesuaian terlalu besar.');
          var dms = sec * 1000;
          if (t.status === 'RUNNING') {
            if (t.endAt + dms - at <= 0) {
              t.status = 'FINISHED';
              t.remainingMs = 0;
              t.endAt = at;
            } else {
              t.endAt = t.endAt + dms;
            }
          } else if (t.status === 'FINISHED') {
            if (dms > 0) { t.status = 'PAUSED'; t.remainingMs = dms; t.endAt = 0; }
          } else {
            t.remainingMs = Math.max(0, t.remainingMs + dms);
          }
          break;

        default:
          throw fail_('Perintah timer tidak dikenal.');
      }
      saveTimer_(t);
      return { ok: true, timer: t, serverNow: Date.now() };
    });
  });
}