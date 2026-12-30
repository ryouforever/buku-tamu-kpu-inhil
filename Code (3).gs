/**
 * BUKU TAMU DIGITAL - KPU Kabupaten Indragiri Hilir
 *
 * Script ini terikat (container-bound) ke Google Spreadsheet dan berfungsi sebagai API.
 * Cara pasang: buka Spreadsheet > Extensions > Apps Script, lalu tempel
 * Code.gs dan appsscript.json. Tampilan (index.html) dihosting di GitHub Pages.
 *
 * Sheet "Tamu"    : data tamu (ID, tanggal, jam, nama, instansi, link TTD, link foto, petugas)
 * Sheet "Petugas" : akun petugas KPU (password disimpan sebagai hash, bukan teks asli)
 * Drive           : folder "Buku Tamu KPU Inhil" berisi subfolder "Foto" dan "Tanda Tangan"
 */

const CFG = {
  TZ: 'Asia/Jakarta',
  SHEET_TAMU: 'Tamu',
  SHEET_PETUGAS: 'Petugas',
  APP_TITLE: 'Buku Tamu KPU Kabupaten Indragiri Hilir',
  SESSION_TTL: 21600,   // 6 jam (batas maksimum CacheService)
  MAX_FAIL: 5,          // salah password maksimal 5x ...
  LOCK_SECONDS: 300,    // ... lalu dikunci 5 menit
  MAX_IMG_BYTES: 3 * 1024 * 1024
};

const TAMU_HEADERS = ['ID', 'Tanggal', 'Jam', 'Nama', 'Asal Instansi', 'Tanda Tangan', 'Foto', 'Petugas'];
const PETUGAS_HEADERS = ['Username', 'Nama Lengkap', 'Hash', 'Salt', 'Aktif'];

/* ========================= WEB APP ========================= */

function jsonOut_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/** Dibuka langsung lewat browser: hanya menampilkan status. Halaman buku tamu ada di GitHub Pages. */
function doGet() {
  return jsonOut_({ ok: true, app: CFG.APP_TITLE, info: 'API aktif. Buka halaman buku tamu di GitHub Pages.' });
}

/** Semua permintaan dari halaman GitHub Pages masuk lewat sini: {action, args:[...]} */
function doPost(e) {
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const actions = {
      login: login, logout: logout, checkSession: checkSession,
      getPetugasList: getPetugasList, submitTamu: submitTamu,
      getTamu: getTamu, getLaporan: getLaporan, getImage: getImage
    };
    if (!Object.prototype.hasOwnProperty.call(actions, req.action)) {
      return jsonOut_({ ok: false, error: 'Aksi tidak dikenal.' });
    }
    const args = Array.isArray(req.args) ? req.args : [];
    return jsonOut_(actions[req.action].apply(null, args));
  } catch (err) {
    return jsonOut_({ ok: false, error: 'Kesalahan server: ' + err.message });
  }
}

/* ========================= SETUP & MENU ========================= */

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Buku Tamu')
    .addItem('1. Setup awal', 'setupMenu')
    .addItem('2. Tambah / reset petugas', 'tambahPetugasMenu')
    .addItem('3. Nonaktifkan petugas', 'nonaktifkanPetugasMenu')
    .addToUi();
}

function setupMenu() {
  setup();
  SpreadsheetApp.getUi().alert(
    'Setup selesai.\n\nSheet "Tamu" dan "Petugas" sudah siap, folder Drive sudah dibuat.\n' +
    'Langkah berikutnya: tambahkan akun petugas lewat menu Buku Tamu > Tambah / reset petugas.'
  );
}

/** Aman dijalankan berulang kali. */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ensureSheet_(ss, CFG.SHEET_TAMU, TAMU_HEADERS);
  const sp = ensureSheet_(ss, CFG.SHEET_PETUGAS, PETUGAS_HEADERS);
  sp.hideColumns(3, 2); // sembunyikan kolom Hash & Salt

  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('FOLDER_FOTO') || !props.getProperty('FOLDER_TTD')) {
    const root = DriveApp.createFolder('Buku Tamu KPU Inhil');
    props.setProperty('FOLDER_FOTO', root.createFolder('Foto').getId());
    props.setProperty('FOLDER_TTD', root.createFolder('Tanda Tangan').getId());
  }
}

function ensureSheet_(ss, name, headers) {
  const sh = ss.getSheetByName(name) || ss.insertSheet(name);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers])
      .setFontWeight('bold').setBackground('#b71c24').setFontColor('#ffffff');
    sh.setFrozenRows(1);
  }
  // Semua kolom berformat teks agar "001-161226" tidak diubah menjadi angka/tanggal.
  sh.getRange(1, 1, sh.getMaxRows(), headers.length).setNumberFormat('@');
  return sh;
}

function tambahPetugasMenu() {
  const ui = SpreadsheetApp.getUi();
  const u = ui.prompt('Tambah / reset petugas', 'Username (huruf kecil, tanpa spasi):', ui.ButtonSet.OK_CANCEL);
  if (u.getSelectedButton() !== ui.Button.OK) return;
  const username = u.getResponseText().trim().toLowerCase();
  if (!/^[a-z0-9._-]{3,30}$/.test(username)) {
    ui.alert('Username harus 3-30 karakter: huruf kecil, angka, titik, garis bawah, atau strip.');
    return;
  }
  const n = ui.prompt('Tambah / reset petugas', 'Nama lengkap petugas:', ui.ButtonSet.OK_CANCEL);
  if (n.getSelectedButton() !== ui.Button.OK) return;
  const nama = clean_(n.getResponseText());
  if (!nama) { ui.alert('Nama lengkap wajib diisi.'); return; }
  const p = ui.prompt('Tambah / reset petugas', 'Kata sandi (minimal 8 karakter):', ui.ButtonSet.OK_CANCEL);
  if (p.getSelectedButton() !== ui.Button.OK) return;
  const pw = p.getResponseText();
  if (pw.length < 8) { ui.alert('Kata sandi minimal 8 karakter.'); return; }

  setup();
  simpanPetugas_(username, nama, pw);
  ui.alert('Petugas "' + nama + '" (' + username + ') tersimpan dan aktif.');
}

function nonaktifkanPetugasMenu() {
  const ui = SpreadsheetApp.getUi();
  const u = ui.prompt('Nonaktifkan petugas', 'Username petugas:', ui.ButtonSet.OK_CANCEL);
  if (u.getSelectedButton() !== ui.Button.OK) return;
  const username = u.getResponseText().trim().toLowerCase();
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CFG.SHEET_PETUGAS);
  const rows = sh ? sh.getDataRange().getValues() : [];
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]).toLowerCase() === username) {
      sh.getRange(i + 1, 5).setValue('TIDAK');
      ui.alert('Petugas "' + username + '" dinonaktifkan.');
      return;
    }
  }
  ui.alert('Username tidak ditemukan.');
}

function simpanPetugas_(username, nama, password) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CFG.SHEET_PETUGAS);
  const salt = Utilities.getUuid();
  const row = [username, nama, hash_(password, salt), salt, 'YA'];
  const rows = sh.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]).toLowerCase() === username) {
      sh.getRange(i + 1, 1, 1, 5).setValues([row]);
      return;
    }
  }
  sh.getRange(sh.getLastRow() + 1, 1, 1, 5).setValues([row]);
}

/* ========================= AUTENTIKASI ========================= */

function hash_(password, salt) {
  const raw = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256, salt + ':' + password, Utilities.Charset.UTF_8);
  return raw.map(function (b) { return ('0' + (b & 0xff).toString(16)).slice(-2); }).join('');
}

function findPetugas_(username) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CFG.SHEET_PETUGAS);
  if (!sh) return null;
  const rows = sh.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]).trim().toLowerCase() === username) {
      return {
        username: String(rows[i][0]).trim().toLowerCase(),
        nama: String(rows[i][1]),
        hash: String(rows[i][2]),
        salt: String(rows[i][3]),
        aktif: String(rows[i][4]).trim().toUpperCase()
      };
    }
  }
  return null;
}

function login(username, password) {
  username = String(username || '').trim().toLowerCase();
  password = String(password || '');
  if (!username || !password) return { ok: false, error: 'Username dan kata sandi wajib diisi.' };

  const cache = CacheService.getScriptCache();
  const failKey = 'fail_' + username;
  if (Number(cache.get(failKey) || 0) >= CFG.MAX_FAIL) {
    return { ok: false, error: 'Terlalu banyak percobaan. Coba lagi dalam 5 menit.' };
  }

  const p = findPetugas_(username);
  if (!p || p.aktif !== 'YA' || hash_(password, p.salt) !== p.hash) {
    cache.put(failKey, String(Number(cache.get(failKey) || 0) + 1), CFG.LOCK_SECONDS);
    return { ok: false, error: 'Username atau kata sandi salah.' };
  }

  cache.remove(failKey);
  const token = Utilities.getUuid() + Utilities.getUuid();
  cache.put('sess_' + token, JSON.stringify({ u: p.username, n: p.nama }), CFG.SESSION_TTL);
  return { ok: true, token: token, user: { username: p.username, nama: p.nama } };
}

function logout(token) {
  CacheService.getScriptCache().remove('sess_' + token);
  return { ok: true };
}

function session_(token) {
  if (!token) return null;
  const raw = CacheService.getScriptCache().get('sess_' + token);
  return raw ? JSON.parse(raw) : null;
}

function checkSession(token) {
  const s = session_(token);
  return s ? { ok: true, user: { username: s.u, nama: s.n } } : { ok: false };
}

function getPetugasList(token) {
  if (!session_(token)) return { ok: false, error: 'SESSION' };
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CFG.SHEET_PETUGAS);
  const rows = sh.getDataRange().getValues();
  const list = [];
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][4]).trim().toUpperCase() === 'YA') list.push(String(rows[i][1]));
  }
  return { ok: true, list: list };
}

/* ========================= SIMPAN TAMU ========================= */

function clean_(v) {
  let s = String(v == null ? '' : v).replace(/\s+/g, ' ').trim();
  if (/^[=+\-@]/.test(s)) s = "'" + s; // cegah formula injection di Spreadsheet
  return s;
}

function parseDataUrl_(value, allowedMimes) {
  const str = String(value || '');
  const i = str.indexOf(',');
  if (i < 0) return null;
  const m = /^data:([\w\/+.-]+);base64$/.exec(str.slice(0, i));
  if (!m || allowedMimes.indexOf(m[1]) < 0) return null;
  const bytes = Utilities.base64Decode(str.slice(i + 1));
  if (!bytes.length || bytes.length > CFG.MAX_IMG_BYTES) return null;
  return { mime: m[1], bytes: bytes };
}

/** Nomor urut direset setiap hari. Format: 001-ddMMyy (contoh 001-161226). */
function nextId_(sh, now) {
  const suffix = Utilities.formatDate(now, CFG.TZ, 'ddMMyy');
  const last = sh.getLastRow();
  let max = 0;
  if (last >= 2) {
    const ids = sh.getRange(2, 1, last - 1, 1).getValues();
    for (let i = 0; i < ids.length; i++) {
      const parts = String(ids[i][0]).split('-');
      if (parts[1] === suffix) max = Math.max(max, parseInt(parts[0], 10) || 0);
    }
  }
  return ('00' + (max + 1)).slice(-3) + '-' + suffix;
}

function submitTamu(token, d) {
  const s = session_(token);
  if (!s) return { ok: false, error: 'SESSION' };
  d = d || {};

  const nama = clean_(d.nama);
  const instansi = clean_(d.instansi);
  if (!nama || !instansi) return { ok: false, error: 'Nama dan asal instansi wajib diisi.' };
  if (nama.length > 100 || instansi.length > 150) return { ok: false, error: 'Nama atau instansi terlalu panjang.' };

  const foto = parseDataUrl_(d.foto, ['image/jpeg', 'image/png']);
  const ttd = parseDataUrl_(d.ttd, ['image/png']);
  if (!foto) return { ok: false, error: 'Foto belum diambil atau formatnya tidak valid.' };
  if (!ttd) return { ok: false, error: 'Tanda tangan belum diisi atau formatnya tidak valid.' };

  // Petugas penanggung jawab harus salah satu petugas aktif; jika tidak, pakai akun yang sedang login.
  let petugas = clean_(d.petugas);
  const aktif = getPetugasList(token).list || [];
  if (aktif.indexOf(petugas) < 0) petugas = s.n;

  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('FOLDER_FOTO')) return { ok: false, error: 'Setup belum dijalankan (menu Buku Tamu > Setup awal).' };

  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
  } catch (e) {
    return { ok: false, error: 'Server sedang sibuk, coba lagi.' };
  }
  try {
    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CFG.SHEET_TAMU);
    const now = new Date();
    const tanggal = Utilities.formatDate(now, CFG.TZ, 'dd/MM/yyyy');
    const jam = Utilities.formatDate(now, CFG.TZ, 'HH:mm:ss');
    const id = nextId_(sh, now);

    const fotoExt = foto.mime === 'image/png' ? '.png' : '.jpg';
    const fotoFile = DriveApp.getFolderById(props.getProperty('FOLDER_FOTO'))
      .createFile(Utilities.newBlob(foto.bytes, foto.mime, id + '_foto' + fotoExt));
    const ttdFile = DriveApp.getFolderById(props.getProperty('FOLDER_TTD'))
      .createFile(Utilities.newBlob(ttd.bytes, ttd.mime, id + '_ttd.png'));

    const r = sh.getLastRow() + 1;
    sh.getRange(r, 1, 1, TAMU_HEADERS.length).setNumberFormat('@')
      .setValues([[id, tanggal, jam, nama, instansi, ttdFile.getUrl(), fotoFile.getUrl(), petugas]]);
    SpreadsheetApp.flush();
    return { ok: true, id: id, tanggal: tanggal, jam: jam };
  } catch (e) {
    return { ok: false, error: 'Gagal menyimpan: ' + e.message };
  } finally {
    lock.releaseLock();
  }
}

/* ========================= DATA TAMU ========================= */

/** isoDate = "yyyy-MM-dd" */
function getTamu(token, isoDate) {
  if (!session_(token)) return { ok: false, error: 'SESSION' };
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(isoDate || ''));
  if (!m) return { ok: false, error: 'Tanggal tidak valid.' };
  const target = m[3] + '/' + m[2] + '/' + m[1];

  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CFG.SHEET_TAMU);
  const last = sh.getLastRow();
  const out = [];
  if (last >= 2) {
    const rows = sh.getRange(2, 1, last - 1, TAMU_HEADERS.length).getValues();
    for (let i = rows.length - 1; i >= 0; i--) {
      if (String(rows[i][1]) === target) {
        out.push({
          id: String(rows[i][0]), tanggal: String(rows[i][1]), jam: String(rows[i][2]),
          nama: String(rows[i][3]), instansi: String(rows[i][4]),
          ttd: String(rows[i][5]), foto: String(rows[i][6]), petugas: String(rows[i][7])
        });
      }
    }
  }
  return { ok: true, rows: out };
}

/** Untuk laporan cetak. dariIso & sampaiIso = "yyyy-MM-dd". Mengembalikan tamu dalam rentang tanggal (tanpa gambar). */
function getLaporan(token, dariIso, sampaiIso) {
  if (!session_(token)) return { ok: false, error: 'SESSION' };
  const a = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(dariIso || ''));
  const b = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(sampaiIso || ''));
  if (!a || !b) return { ok: false, error: 'Tanggal tidak valid.' };
  const from = a[1] + a[2] + a[3], to = b[1] + b[2] + b[3];
  if (from > to) return { ok: false, error: 'Tanggal awal tidak boleh setelah tanggal akhir.' };
  const days = (Date.UTC(+b[1], +b[2] - 1, +b[3]) - Date.UTC(+a[1], +a[2] - 1, +a[3])) / 86400000;
  if (days > 366) return { ok: false, error: 'Rentang tanggal maksimal 1 tahun.' };

  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CFG.SHEET_TAMU);
  const last = sh.getLastRow();
  const out = [];
  if (last >= 2) {
    const rows = sh.getRange(2, 1, last - 1, TAMU_HEADERS.length).getValues();
    for (let i = 0; i < rows.length; i++) {
      const t = String(rows[i][1]).split('/');
      if (t.length !== 3) continue;
      const key = t[2] + t[1] + t[0];
      if (key >= from && key <= to) {
        out.push({
          id: String(rows[i][0]), tanggal: String(rows[i][1]), jam: String(rows[i][2]),
          nama: String(rows[i][3]), instansi: String(rows[i][4]), petugas: String(rows[i][7])
        });
      }
    }
  }
  return { ok: true, rows: out };
}

/** Gambar tidak dibuat publik; dibaca server lalu dikirim ke petugas yang sedang login. */
function getImage(token, url) {
  if (!session_(token)) return { ok: false, error: 'SESSION' };
  const m = /\/d\/([\w-]+)/.exec(String(url || ''));
  if (!m) return { ok: false, error: 'Link file tidak valid.' };
  try {
    const file = DriveApp.getFileById(m[1]);
    const props = PropertiesService.getScriptProperties();
    const allowed = [props.getProperty('FOLDER_FOTO'), props.getProperty('FOLDER_TTD')];
    const parents = file.getParents();
    let valid = false;
    while (parents.hasNext()) {
      if (allowed.indexOf(parents.next().getId()) >= 0) { valid = true; break; }
    }
    if (!valid) return { ok: false, error: 'File bukan bagian dari buku tamu.' };
    const blob = file.getBlob();
    return { ok: true, dataUrl: 'data:' + blob.getContentType() + ';base64,' + Utilities.base64Encode(blob.getBytes()) };
  } catch (e) {
    return { ok: false, error: 'Gambar tidak dapat dibuka.' };
  }
}
