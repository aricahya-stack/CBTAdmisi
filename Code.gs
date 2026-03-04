/**
 * WEB APP: Dashboard Laporan Praktikum (Google Apps Script)
 * Catatan: Semua fungsi publik (tanpa akhiran _) dapat dipanggil via google.script.run dari HTML Service.
 * Referensi: Fungsi privat berakhiran "_" tidak bisa dipanggil dari client.
 */

/** ===================== KONFIGURASI ===================== */
const SPREADSHEET_ID   = '1rNgRCa58n9E7lJxh3sjW1IJEouzQRfK9zxFKHRpPsHY';
const UPLOAD_FOLDER_ID = '1jjMJ_o-PdtpRk4GSVeiw9g_L-w7jHl6x';

// Logo opsional (Google Drive file ID gambar). Kosongkan jika tidak dipakai.
const LOGO_ID = '';

// Nama sheet
const SHEET_USER     = 'User';
const SHEET_JUDUL    = 'JudulPraktikum';
const SHEET_PANDUAN  = 'PanduanPraktikum';
const SHEET_LAPORAN  = 'Laporan';

// TTL sesi (CacheService max 21600 detik = 6 jam).
const SESSION_TTL_SEC = 21600;

/**
 * Kolom laporan final yang disarankan (harus ada di header sheet "Laporan").
 * Normalisasi header dilakukan dengan norm_(), jadi spasi dan kapital tidak sensitif.
 */
const LAPORAN_FINAL_FIELDS = [
  '1.1 Latar Belakang',
  '1.2 Tujuan Praktikum',
  '2.1 Teori yang Relevan',
  '2.2 Studi Terkait',
  '3.1 Alat dan Bahan',
  '3.2 Prosedur Praktikum',
  '3.3 Metode Analisa Data',
  '4.1 Hasil Percobaan dan Perhitungan',
  '4.2 Pembahasan',
  '5.1 Kesimpulan',
  '5.2 Saran',
  'Daftar Pustaka',
  'Lampiran',
];

/** ===================== ROUTER (WEB APP) ===================== */
/**
 * Router sederhana berbasis URL param: ?page=login|daftar|dasboardPraktikum|panduanPraktikum|laporanSementara|laporanPraktikum|preview
 */
function doGet(e) {
  const page = String((e && e.parameter && e.parameter.page) || 'login');

  const routes = {
    login: 'login',
    daftar: 'daftar',
    dasboardPraktikum: 'dasboardPraktikum',
    panduanPraktikum: 'panduanPraktikum',
    laporanSementara: 'laporanSementara',
    laporanPraktikum: 'laporanPraktikum',
    preview: 'preview',
  };

  const file = routes[page] || 'login';

  const t = HtmlService.createTemplateFromFile(file);
  t.appUrl = ScriptApp.getService().getUrl();
  t.logoId = LOGO_ID;

  // parameter umum
  t.kode  = String((e && e.parameter && e.parameter.kode) || '');
  t.judul = String((e && e.parameter && e.parameter.judul) || '');

  return t.evaluate()
    .setTitle('Dashboard Laporan Praktikum')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/**
 * Endpoint JSON sederhana (opsional) untuk integrasi non-HTML-service.
 * NOTE: Web App GAS hanya menjalankan doGet/doPost untuk request HTTP.
 */
function doPost(e) {
  try {
    const body = (e && e.postData && e.postData.contents) ? String(e.postData.contents) : '';
    const payload = body ? JSON.parse(body) : {};
    const action = String(payload.action || '');

    let result = { ok: false, message: 'Action tidak dikenali.' };

    if (action === 'ping') {
      result = { ok: true, now: new Date().toISOString() };
    }

    return ContentService
      .createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    const out = { ok: false, error: String(err && err.message ? err.message : err) };
    return ContentService
      .createTextOutput(JSON.stringify(out))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/** ===================== UTILITAS DASAR ===================== */
function norm_(s) {
  return String(s ?? '')
    .trim()
    .toLowerCase()
    .replace(/\s+/g, ' ');
}

function headerMap_(headerRow) {
  const m = {};
  (headerRow || []).forEach((h, idx) => {
    const k = norm_(h);
    if (k) m[k] = idx;
  });
  return m;
}

function openSS_() {
  if (String(SPREADSHEET_ID || '').trim()) return SpreadsheetApp.openById(SPREADSHEET_ID);
  return SpreadsheetApp.getActiveSpreadsheet();
}

function mustSheet_(name) {
  const ss = openSS_();
  const sh = ss.getSheetByName(name);
  if (!sh) throw new Error(`Sheet "${name}" tidak ditemukan.`);
  return sh;
}

function safeCell_(v) {
  return String(v ?? '').trim();
}

function serializeForClient_(v) {
  if (v instanceof Date) return v.toISOString();
  if (v === null || v === undefined) return '';
  return String(v);
}

function nowWib_() {
  return new Date(); // simpan Date object; render sesuai timezone spreadsheet/script
}

/** ===================== SETUP SHEET (OPSIONAL) ===================== */
/**
 * Jalankan sekali dari editor untuk membuat sheet & header minimal.
 * Tidak dipanggil otomatis, agar tidak mengganggu spreadsheet yang sudah ada.
 */
function initSheetsIfMissing() {
  const ss = openSS_();

  ensureSheet_(ss, SHEET_USER, [
    'No', 'Timestamp', 'Username', 'Password', 'Nama', 'Email', 'No WA'
  ]);

  ensureSheet_(ss, SHEET_JUDUL, [
    'No', 'Kode Praktikum', 'Judul Praktikum'
  ]);

  ensureSheet_(ss, SHEET_PANDUAN, [
    'Kode Praktikum', 'Judul Praktikum', 'Link Video', 'Link PDF', 'Deskripsi dan Panduan'
  ]);

  ensureSheet_(ss, SHEET_LAPORAN, [
    'Timestamp', 'Username', 'Kode Praktikum', 'Judul Praktikum',
    'Laporan Sementara',
    ...LAPORAN_FINAL_FIELDS,
    'PDF File ID', 'PDF Preview URL', 'PDF Download URL'
  ]);

  return { ok: true };
}

function ensureSheet_(ss, name, headers) {
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);

  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
    sh.setFrozenRows(1);
  }
}

/** ===================== LOGO (OPSIONAL) ===================== */
function getDriveImagesDataUrl(ids) {
  ids = Array.isArray(ids) ? ids : [];
  const out = {};
  const cache = CacheService.getScriptCache();

  const uniq = [];
  const seen = {};
  for (let i = 0; i < ids.length; i++) {
    const id = String(ids[i] || '').trim();
    if (!id || seen[id]) continue;
    seen[id] = true;
    uniq.push(id);
  }
  if (uniq.length === 0) return out;

  for (let k = 0; k < uniq.length; k++) {
    const id2 = uniq[k];
    const key = 'img64_' + id2;

    const cached = cache.get(key);
    if (cached) {
      out[id2] = cached;
      continue;
    }

    try {
      const file = DriveApp.getFileById(id2);
      const blob = file.getBlob();
      const mime = blob.getContentType() || 'image/png';

      if (!/^image\//i.test(mime)) {
        out[id2] = '';
        continue;
      }

      const b64 = Utilities.base64Encode(blob.getBytes());
      const dataUrl = 'data:' + mime + ';base64,' + b64;
      out[id2] = dataUrl;

      // cache kecil saja agar tidak melewati limit
      if (dataUrl.length < 80000) cache.put(key, dataUrl, 60 * 30);

    } catch (err) {
      out[id2] = '';
    }
  }
  return out;
}

/** ===================== AUTH + SESSION ===================== */
/**
 * Format password di sheet:
 * - Disarankan: "sha256:<salt>:<hashB64>"
 * - Legacy: plaintext (akan tetap didukung untuk kompatibilitas)
 */
function simpanPengguna(username, password, nama, email, noWa) {
  username = safeCell_(username);
  password = safeCell_(password);
  nama     = safeCell_(nama);
  email    = safeCell_(email);
  noWa     = safeCell_(noWa);

  if (!username || !password || !nama || !email) {
    return { success: false, message: 'Field wajib diisi: Username, Password, Nama, Email.' };
  }

  // validasi ringan
  if (!/^[a-zA-Z0-9._-]{3,30}$/.test(username)) {
    return { success: false, message: 'Username minimal 3 karakter. Gunakan huruf/angka/titik/underscore/minus.' };
  }
  if (password.length < 6) {
    return { success: false, message: 'Password minimal 6 karakter.' };
  }
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) {
    return { success: false, message: 'Format email tidak valid.' };
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {
    const sh = mustSheet_(SHEET_USER);
    const values = sh.getDataRange().getValues();
    const hm = headerMap_(values[0] || []);

    const idxUsername = hm['username'];
    const idxPassword = hm['password'];
    const idxNama     = hm['nama'];
    const idxEmail    = hm['email'];
    const idxNoWa     = hm['no wa'] ?? hm['no wa (opsional)'] ?? hm['no whatsapp'];
    const idxTs       = hm['timestamp'];
    const idxNo       = hm['no'];

    if (idxUsername == null || idxPassword == null || idxNama == null || idxEmail == null) {
      return { success: false, message: 'Header sheet "User" tidak sesuai. Pastikan ada: Username, Password, Nama, Email.' };
    }

    const uLower = username.toLowerCase();
    const eLower = email.toLowerCase();

    for (let i = 1; i < values.length; i++) {
      const u = String(values[i][idxUsername] || '').trim();
      const em = String(values[i][idxEmail] || '').trim();
      if (u && u.toLowerCase() === uLower) {
        return { success: false, message: 'Username sudah digunakan.' };
      }
      if (em && em.toLowerCase() === eLower) {
        return { success: false, message: 'Email sudah digunakan.' };
      }
    }

    const headerLen = (values[0] || []).length || 7;
    const row = new Array(headerLen).fill('');

    if (idxNo != null) row[idxNo] = Math.max(1, sh.getLastRow()); // nomor urut sederhana
    if (idxTs != null) row[idxTs] = nowWib_();

    row[idxUsername] = username;
    row[idxPassword] = hashPassword_(password);
    row[idxNama]     = nama;
    row[idxEmail]    = email;
    if (idxNoWa != null) row[idxNoWa] = noWa;

    sh.appendRow(row);
    return { success: true };

  } catch (err) {
    return { success: false, message: String(err && err.message ? err.message : err) };
  } finally {
    lock.releaseLock();
  }
}

function authLogin(username, password) {
  username = safeCell_(username);
  password = safeCell_(password);

  if (!username || !password) return { success: false, message: 'Username/password wajib diisi.' };

  const sh = mustSheet_(SHEET_USER);
  const values = sh.getDataRange().getValues();
  const hm = headerMap_(values[0] || []);

  const idxUsername = hm['username'];
  const idxPassword = hm['password'];
  const idxNama     = hm['nama'];
  const idxEmail    = hm['email'];
  const idxNoWa     = hm['no wa'] ?? hm['no whatsapp'];

  if (idxUsername == null || idxPassword == null) return { success: false, message: 'Header sheet "User" tidak sesuai.' };

  for (let i = 1; i < values.length; i++) {
    const u = String(values[i][idxUsername] || '').trim();
    const stored = String(values[i][idxPassword] || '').trim();

    if (u !== username) continue;

    const ok = verifyPassword_(password, stored);
    if (!ok) return { success: false, message: 'Login gagal.' };

    // Upgrade legacy plaintext -> hashed, kalau perlu
    if (stored && !stored.startsWith('sha256:')) {
      sh.getRange(i + 1, idxPassword + 1).setValue(hashPassword_(password));
    }

    const name = String(values[i][idxNama] || u).trim();
    const email = idxEmail != null ? String(values[i][idxEmail] || '').trim() : '';
    const noWa  = idxNoWa != null ? String(values[i][idxNoWa] || '').trim() : '';

    const token = createSession_(u, name);

    return {
      success: true,
      token,
      user: { username: u, name, email, noWa },
    };
  }

  return { success: false, message: 'Login gagal.' };
}

function authWhoAmI(token) {
  const sess = getSession_(token);
  if (!sess) return { authenticated: false };
  const profile = getUserProfile_(sess.username);
  return { authenticated: true, user: profile };
}

function authLogout(token) {
  token = safeCell_(token);
  if (!token) return { ok: true };

  const cache = CacheService.getScriptCache();
  cache.remove(sessionKey_(token));
  return { ok: true };
}

/** ===================== AUTH HELPERS (PRIVATE) ===================== */
function hashPassword_(plain) {
  // CATATAN: Untuk produksi, idealnya gunakan KDF (bcrypt/scrypt/argon2/pbkdf2).
  // Dalam Apps Script murni, pendekatan yang paling realistis adalah salt + SHA-256.
  const salt = Utilities.getUuid().replace(/-/g, '').slice(0, 16); // 16 char (hex)
  const digest = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    salt + ':' + String(plain),
    Utilities.Charset.UTF_8
  );
  const hashB64 = Utilities.base64Encode(digest);
  return `sha256:${salt}:${hashB64}`;
}

function verifyPassword_(plain, stored) {
  stored = String(stored || '').trim();
  if (!stored) return false;

  if (!stored.startsWith('sha256:')) {
    // legacy plaintext
    return stored === String(plain);
  }

  const parts = stored.split(':');
  if (parts.length !== 3) return false;

  const salt = parts[1];
  const digest = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    salt + ':' + String(plain),
    Utilities.Charset.UTF_8
  );
  const hashB64 = Utilities.base64Encode(digest);
  return hashB64 === parts[2];
}

function createSession_(username, name) {
  const token = Utilities.getUuid() + '_' + Utilities.getUuid();

  const cache = CacheService.getScriptCache();
  const payload = JSON.stringify({
    username: String(username),
    name: String(name || ''),
    createdAt: Date.now(),
    lastSeenAt: Date.now(),
  });

  cache.put(sessionKey_(token), payload, SESSION_TTL_SEC);
  return token;
}

function getSession_(token) {
  token = safeCell_(token);
  if (!token) return null;

  const cache = CacheService.getScriptCache();
  const raw = cache.get(sessionKey_(token));
  if (!raw) return null;

  try {
    const sess = JSON.parse(raw);
    // refresh idle TTL
    sess.lastSeenAt = Date.now();
    cache.put(sessionKey_(token), JSON.stringify(sess), SESSION_TTL_SEC);
    return sess;
  } catch (err) {
    return null;
  }
}

function requireSession_(token) {
  const sess = getSession_(token);
  if (!sess || !sess.username) {
    const e = new Error('UNAUTH: sesi tidak valid atau kedaluwarsa. Silakan login ulang.');
    e.name = 'UNAUTH';
    throw e;
  }
  return sess;
}

function sessionKey_(token) {
  return 'sess_' + token;
}

function getUserProfile_(username) {
  username = safeCell_(username);
  if (!username) return null;

  const sh = mustSheet_(SHEET_USER);
  const values = sh.getDataRange().getValues();
  const hm = headerMap_(values[0] || []);

  const idxUsername = hm['username'];
  const idxNama     = hm['nama'];
  const idxEmail    = hm['email'];
  const idxNoWa     = hm['no wa'] ?? hm['no whatsapp'];

  for (let i = 1; i < values.length; i++) {
    const u = String(values[i][idxUsername] || '').trim();
    if (u === username) {
      return {
        username: u,
        name: String(values[i][idxNama] || u).trim(),
        email: idxEmail != null ? String(values[i][idxEmail] || '').trim() : '',
        noWa:  idxNoWa != null ? String(values[i][idxNoWa] || '').trim() : '',
      };
    }
  }
  return { username, name: username, email: '', noWa: '' };
}

/** ===================== DATA: JUDUL PRAKTIKUM ===================== */
function getJudulPraktikumList() {
  const sh = mustSheet_(SHEET_JUDUL);
  const values = sh.getDataRange().getValues();
  const hm = headerMap_(values[0] || []);

  const idxNo    = hm['no'];
  const idxKode  = hm['kode praktikum'];
  const idxJudul = hm['judul praktikum'];

  if (idxKode == null || idxJudul == null) return [];

  const out = [];
  for (let i = 1; i < values.length; i++) {
    const kode = String(values[i][idxKode] || '').trim();
    const judul = String(values[i][idxJudul] || '').trim();
    if (!kode || !judul) continue;

    out.push({
      no: idxNo != null ? values[i][idxNo] : i,
      kode,
      judul,
    });
  }

  out.sort((a, b) => Number(a.no) - Number(b.no));
  return out;
}

function getDashboardData(token) {
  const sess = requireSession_(token);
  const username = sess.username;

  const profile = getUserProfile_(username);
  const list = getJudulPraktikumList();
  const statusMap = getLaporanStatusMap_(username);

  let done = 0;
  let progress = 0;
  let todo = 0;

  const out = list.map(x => {
    const st = statusMap[x.kode] || { sementaraFilled: false, finalPct: 0 };
    let label = 'Belum dikerjakan';
    let tone = 'todo';

    if (st.finalPct >= 80) { label = 'Selesai'; tone = 'done'; done++; }
    else if (st.finalPct > 0 || st.sementaraFilled) { label = 'Sedang dikerjakan'; tone = 'progress'; progress++; }
    else { todo++; }

    return {
      ...x,
      statusLabel: label,
      statusTone: tone,
      finalPct: st.finalPct || 0,
      sementaraFilled: !!st.sementaraFilled,
      lastUpdated: st.lastUpdated || '',
    };
  });

  return {
    user: profile,
    summary: { total: out.length, done, progress, todo },
    praktikum: out,
  };
}

function getLaporanStatusMap_(username) {
  username = safeCell_(username);
  const sh = mustSheet_(SHEET_LAPORAN);
  if (sh.getLastRow() < 2) return {};

  const values = sh.getDataRange().getValues();
  const hm = headerMap_(values[0] || []);

  const idxUser = hm['username'];
  const idxKode = hm['kode praktikum'];

  const idxSementara =
    hm['laporan sementara'] ??
    hm['laporan sementar'] ??
    hm['laporan-sementara'];

  const idxTs = hm['timestamp'];

  const idxFinal = LAPORAN_FINAL_FIELDS.map(f => hm[norm_(f)]);

  if (idxUser == null || idxKode == null) return {};

  const map = {};
  for (let i = 1; i < values.length; i++) {
    const u = String(values[i][idxUser] || '').trim();
    if (u !== username) continue;

    const kode = String(values[i][idxKode] || '').trim();
    if (!kode) continue;

    const sementaraFilled = idxSementara != null && safeCell_(values[i][idxSementara]) !== '';

    let filled = 0;
    let total = 0;
    for (let k = 0; k < idxFinal.length; k++) {
      if (idxFinal[k] == null) continue;
      total++;
      if (safeCell_(values[i][idxFinal[k]]) !== '') filled++;
    }

    const finalPct = total ? Math.round((filled / total) * 100) : 0;

    map[kode] = {
      sementaraFilled,
      finalPct,
      lastUpdated: idxTs != null ? serializeForClient_(values[i][idxTs]) : '',
    };
  }
  return map;
}

/** ===================== DATA: PANDUAN ===================== */
function getPanduanPraktikum(token, kode) {
  requireSession_(token);

  kode = safeCell_(kode);
  if (!kode) return null;

  const sh = mustSheet_(SHEET_PANDUAN);
  if (sh.getLastRow() < 2) return null;

  const values = sh.getDataRange().getValues();
  const hm = headerMap_(values[0] || []);

  const idxKode  = hm['kode praktikum'];
  const idxJudul = hm['judul praktikum'];
  const idxVideo = hm['link video'];
  const idxPdf   = hm['link pdf'];
  const idxDesc  = hm['deskripsi dan panduan'];

  if (idxKode == null) return null;

  for (let i = 1; i < values.length; i++) {
    const k = String(values[i][idxKode] || '').trim();
    if (k !== kode) continue;

    return {
      kode,
      judul: idxJudul != null ? String(values[i][idxJudul] || '').trim() : '',
      linkVideo: idxVideo != null ? String(values[i][idxVideo] || '').trim() : '',
      linkPdf: idxPdf != null ? String(values[i][idxPdf] || '').trim() : '',
      deskripsi: idxDesc != null ? String(values[i][idxDesc] || '').trim() : '',
    };
  }
  return null;
}

/** ===================== LAPORAN (UPSERT + GET/SAVE) ===================== */
function getLaporanSementara(token, kode) {
  const sess = requireSession_(token);
  const username = sess.username;

  kode = safeCell_(kode);
  if (!kode) return { html: '' };

  const sh = mustSheet_(SHEET_LAPORAN);
  if (sh.getLastRow() < 2) return { html: '' };

  const values = sh.getDataRange().getValues();
  const hm = headerMap_(values[0] || []);

  const idxUser = hm['username'];
  const idxKode = hm['kode praktikum'];
  const idxSementara = hm['laporan sementara'] ?? hm['laporan sementar'];

  if (idxUser == null || idxKode == null || idxSementara == null) return { html: '' };

  const rowIndex = findRowIndex_(values, idxUser, username, idxKode, kode);
  if (!rowIndex) return { html: '' };

  const row = values[rowIndex - 1];
  return { html: String(row[idxSementara] || '') };
}

function saveLaporanSementara(token, kode, judul, html) {
  const sess = requireSession_(token);
  const username = sess.username;

  kode  = safeCell_(kode);
  judul = safeCell_(judul);
  html  = String(html || '');

  const sh = mustSheet_(SHEET_LAPORAN);
  const values = sh.getDataRange().getValues();
  const hm = headerMap_(values[0] || []);

  const idxSementara = hm['laporan sementara'] ?? hm['laporan sementar'];
  if (idxSementara == null) return { success: false, message: 'Kolom "Laporan Sementara" tidak ditemukan.' };

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {
    const rowIndex = upsertLaporanRow_(sh, values, hm, username, kode, judul);
    sh.getRange(rowIndex, idxSementara + 1).setValue(html);
    return { success: true };
  } finally {
    lock.releaseLock();
  }
}

function getLaporanPraktikum(token, kode) {
  const sess = requireSession_(token);
  const username = sess.username;

  kode = safeCell_(kode);
  if (!kode) return { data: {} };

  const sh = mustSheet_(SHEET_LAPORAN);
  if (sh.getLastRow() < 2) return { data: {} };

  const values = sh.getDataRange().getValues();
  const hm = headerMap_(values[0] || []);

  const idxUser = hm['username'];
  const idxKode = hm['kode praktikum'];

  if (idxUser == null || idxKode == null) return { data: {} };

  const rowIndex = findRowIndex_(values, idxUser, username, idxKode, kode);
  if (!rowIndex) return { data: {} };

  const row = values[rowIndex - 1];
  const data = {};
  LAPORAN_FINAL_FIELDS.forEach(f => {
    const idx = hm[norm_(f)];
    data[f] = (idx == null) ? '' : String(row[idx] || '');
  });

  // Metadata export (jika ada)
  const idxPdfId = hm['pdf file id'];
  const idxPdfPrev = hm['pdf preview url'];
  const idxPdfDl = hm['pdf download url'];

  return {
    data,
    meta: {
      pdfFileId: idxPdfId != null ? String(row[idxPdfId] || '') : '',
      pdfPreviewUrl: idxPdfPrev != null ? String(row[idxPdfPrev] || '') : '',
      pdfDownloadUrl: idxPdfDl != null ? String(row[idxPdfDl] || '') : '',
    }
  };
}

function saveLaporanPraktikum(token, kode, judul, payload) {
  const sess = requireSession_(token);
  const username = sess.username;

  kode  = safeCell_(kode);
  judul = safeCell_(judul);
  payload = payload || {};

  if (!kode) return { success: false, message: 'Kode praktikum kosong.' };

  const sh = mustSheet_(SHEET_LAPORAN);
  const values = sh.getDataRange().getValues();
  const hm = headerMap_(values[0] || []);

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {
    const rowIndex = upsertLaporanRow_(sh, values, hm, username, kode, judul);

    for (let i = 0; i < LAPORAN_FINAL_FIELDS.length; i++) {
      const field = LAPORAN_FINAL_FIELDS[i];
      const idx = hm[norm_(field)];
      if (idx == null) continue;
      sh.getRange(rowIndex, idx + 1).setValue(String(payload[field] || ''));
    }

    // update timestamp jika ada
    const idxTs = hm['timestamp'];
    if (idxTs != null) sh.getRange(rowIndex, idxTs + 1).setValue(nowWib_());

    return { success: true };
  } finally {
    lock.releaseLock();
  }
}

function upsertLaporanRow_(sh, values, hm, username, kode, judul) {
  const idxUser  = hm['username'];
  const idxKode  = hm['kode praktikum'];
  const idxJudul = hm['judul praktikum'];
  const idxTs    = hm['timestamp'];

  if (idxUser == null || idxKode == null) throw new Error('Header sheet "Laporan" tidak sesuai.');

  const rowIndex = findRowIndex_(values, idxUser, username, idxKode, kode);
  if (rowIndex) {
    if (idxJudul != null && judul) sh.getRange(rowIndex, idxJudul + 1).setValue(judul);
    if (idxTs != null) sh.getRange(rowIndex, idxTs + 1).setValue(nowWib_());
    return rowIndex;
  }

  const headerLen = (values[0] || []).length || 18;
  const row = new Array(headerLen).fill('');

  if (idxTs != null) row[idxTs] = nowWib_();
  row[idxUser] = username;
  row[idxKode] = kode;
  if (idxJudul != null) row[idxJudul] = judul;

  sh.appendRow(row);
  return sh.getLastRow();
}

function findRowIndex_(values, idxA, a, idxB, b) {
  const A = String(a || '').trim();
  const B = String(b || '').trim();
  for (let i = 1; i < values.length; i++) {
    const vA = String(values[i][idxA] || '').trim();
    const vB = String(values[i][idxB] || '').trim();
    if (vA === A && vB === B) return i + 1; // row index (1-based)
  }
  return 0;
}

/** ===================== UPLOAD UNTUK TINYMCE ===================== */
/**
 * Upload gambar dari TinyMCE (base64 data URL) ke folder Drive.
 * Mengembalikan {location, fileId} sesuai format images_upload_handler TinyMCE.
 */
function uploadImage(token, dataUrl, filename, kode) {
  const sess = requireSession_(token);
  const username = sess.username;

  filename = safeCell_(filename) || 'image.png';
  kode = safeCell_(kode);

  if (!UPLOAD_FOLDER_ID) throw new Error('UPLOAD_FOLDER_ID belum diisi.');
  if (!dataUrl) throw new Error('Data gambar kosong.');

  const m = String(dataUrl).match(/^data:(.+?);base64,(.+)$/);
  if (!m) throw new Error('Format dataUrl tidak valid.');

  const mime = m[1];
  const b64  = m[2];

  const bytes = Utilities.base64Decode(b64);
  const blob = Utilities.newBlob(bytes, mime, filename);

  const folder = DriveApp.getFolderById(UPLOAD_FOLDER_ID);
  const stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd_HHmmss');
  const safeUser = (username || 'user').replace(/[^\w.-]+/g, '_');
  const safeKode = (kode || 'praktikum').replace(/[^\w.-]+/g, '_');

  const file = folder.createFile(blob).setName(`${safeKode}_${safeUser}_${stamp}_${filename}`);

  const share = safeSetSharingView_(file);
  const urlView = `https://drive.google.com/uc?export=view&id=${file.getId()}`;

  return { location: urlView, fileId: file.getId(), sharing: share };
}

/**
 * Upload file generik (mis. lampiran) via dataUrl base64 dari browser.
 * Return: {fileId, previewUrl, downloadUrl}
 */
function uploadFile(token, dataUrl, filename, kode) {
  const sess = requireSession_(token);
  const username = sess.username;

  filename = safeCell_(filename) || 'file';
  kode = safeCell_(kode) || '';

  if (!UPLOAD_FOLDER_ID) throw new Error('UPLOAD_FOLDER_ID belum diisi.');
  if (!dataUrl) throw new Error('Data file kosong.');

  const m = String(dataUrl).match(/^data:(.+?);base64,(.+)$/);
  if (!m) throw new Error('Format dataUrl tidak valid.');

  const mime = m[1];
  const b64  = m[2];

  const bytes = Utilities.base64Decode(b64);
  const blob = Utilities.newBlob(bytes, mime, filename);

  const folder = DriveApp.getFolderById(UPLOAD_FOLDER_ID);
  const stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd_HHmmss');
  const safeUser = (username || 'user').replace(/[^\w.-]+/g, '_');
  const safeKode = (kode || 'praktikum').replace(/[^\w.-]+/g, '_');

  const file = folder.createFile(blob).setName(`${safeKode}_${safeUser}_${stamp}_${filename}`);
  const share = safeSetSharingView_(file);

  const fileId = file.getId();
  return {
    fileId,
    sharing: share,
    previewUrl: `https://drive.google.com/file/d/${fileId}/preview`,
    downloadUrl: `https://drive.google.com/uc?export=download&id=${fileId}`,
    openUrl: file.getUrl(),
  };
}

function safeSetSharingView_(file) {
  // Default: anyone with link (VIEW). Jika domain melarang, fallback ke PRIVATE.
  try {
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    return 'ANYONE_WITH_LINK:VIEW';
  } catch (err) {
    // fallback: PRIVATE (butuh sharing manual per user)
    try {
      file.setSharing(DriveApp.Access.PRIVATE, DriveApp.Permission.VIEW);
      return 'PRIVATE:VIEW';
    } catch (err2) {
      // jika tetap gagal, biarkan apa adanya
      return 'UNCHANGED';
    }
  }
}

/** ===================== PREVIEW + EXPORT PDF ===================== */
/**
 * Menghasilkan HTML "rapi" untuk preview dari data laporan final.
 * Return: {html, title}
 */
function getPreviewHtml(token, kode) {
  const sess = requireSession_(token);
  const username = sess.username;

  kode = safeCell_(kode);
  if (!kode) return { html: '<p>Kode praktikum tidak ada.</p>', title: 'Preview' };

  const judul = getJudulByKode_(kode) || kode;
  const laporan = getLaporanPraktikum(token, kode); // sudah auth
  const data = (laporan && laporan.data) ? laporan.data : {};

  const title = `Laporan Praktikum - ${kode} - ${judul}`;
  const html = buildReportHtml_(username, kode, judul, data);

  return { html, title };
}

/**
 * Export PDF (server-side) lalu simpan ke Drive. Mengembalikan link preview & download.
 * Return: {success, fileId, previewUrl, downloadUrl, openUrl, sharing}
 */
function exportLaporanPdf(token, kode) {
  const sess = requireSession_(token);
  const username = sess.username;

  kode = safeCell_(kode);
  if (!kode) return { success: false, message: 'Kode praktikum kosong.' };

  const judul = getJudulByKode_(kode) || kode;
  const laporan = getLaporanPraktikum(token, kode);
  const data = (laporan && laporan.data) ? laporan.data : {};

  const html = buildReportHtml_(username, kode, judul, data);

  // Konversi HTML -> PDF (Blob.getAs('application/pdf'))
  const base = Utilities.newBlob(html, 'text/html', `laporan_${kode}_${username}.html`);
  const pdfBlob = base.getAs('application/pdf').setName(`Laporan_${kode}_${username}.pdf`);

  const parent = DriveApp.getFolderById(UPLOAD_FOLDER_ID);
  const exportFolder = getOrCreateSubfolder_(parent, 'EXPORT_LAPORAN');
  const file = exportFolder.createFile(pdfBlob);

  const sharing = safeSetSharingView_(file);

  const fileId = file.getId();
  const previewUrl  = `https://drive.google.com/file/d/${fileId}/preview`;
  const downloadUrl = `https://drive.google.com/uc?export=download&id=${fileId}`;
  const openUrl = file.getUrl();

  // simpan metadata ke sheet (opsional bila kolom tersedia)
  try {
    savePdfMetaToSheet_(username, kode, fileId, previewUrl, downloadUrl);
  } catch (err) {
    // silent: export tetap sukses
  }

  return { success: true, fileId, previewUrl, downloadUrl, openUrl, sharing };
}

function getOrCreateSubfolder_(parentFolder, name) {
  const it = parentFolder.getFoldersByName(name);
  if (it.hasNext()) return it.next();
  const folder = parentFolder.createFolder(name);
  return folder;
}

function getJudulByKode_(kode) {
  const sh = mustSheet_(SHEET_JUDUL);
  if (sh.getLastRow() < 2) return '';

  const values = sh.getDataRange().getValues();
  const hm = headerMap_(values[0] || []);
  const idxKode  = hm['kode praktikum'];
  const idxJudul = hm['judul praktikum'];
  if (idxKode == null || idxJudul == null) return '';

  for (let i = 1; i < values.length; i++) {
    const k = String(values[i][idxKode] || '').trim();
    if (k === kode) return String(values[i][idxJudul] || '').trim();
  }
  return '';
}

function savePdfMetaToSheet_(username, kode, fileId, previewUrl, downloadUrl) {
  const sh = mustSheet_(SHEET_LAPORAN);
  if (sh.getLastRow() < 2) return;

  const values = sh.getDataRange().getValues();
  const hm = headerMap_(values[0] || []);

  const idxUser = hm['username'];
  const idxKode = hm['kode praktikum'];
  const rowIndex = findRowIndex_(values, idxUser, username, idxKode, kode);
  if (!rowIndex) return;

  const idxPdfId = hm['pdf file id'];
  const idxPrev  = hm['pdf preview url'];
  const idxDl    = hm['pdf download url'];

  if (idxPdfId != null) sh.getRange(rowIndex, idxPdfId + 1).setValue(fileId);
  if (idxPrev != null)  sh.getRange(rowIndex, idxPrev + 1).setValue(previewUrl);
  if (idxDl != null)    sh.getRange(rowIndex, idxDl + 1).setValue(downloadUrl);
}

function buildReportHtml_(username, kode, judul, data) {
  // HTML sederhana untuk preview/PDF. CSS dibuat inline agar relatif stabil saat konversi.
  const escape = (s) => String(s ?? '')
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;').replace(/'/g, '&#39;');

  const header = `
  <html>
    <head>
      <meta charset="UTF-8">
      <meta name="viewport" content="width=device-width, initial-scale=1">
      <title>${escape(`Laporan ${kode}`)}</title>
      <style>
        body{ font-family: Arial, sans-serif; color:#111827; line-height:1.6; padding:24px; }
        h1{ font-size:20px; margin:0 0 10px; }
        .meta{ color:#6b7280; font-size:12px; margin-bottom:18px; }
        .sec{ margin:14px 0; padding:12px; border:1px solid #e5e7eb; border-radius:10px; }
        .sec h2{ font-size:14px; margin:0 0 8px; }
        .content{ font-size:13px; }
        table{ border-collapse:collapse; width:100%; }
        td,th{ border:1px solid #e5e7eb; padding:6px; font-size:12px; }
        img{ max-width:100%; height:auto; }
        .empty{ color:#9ca3af; font-style:italic; }
      </style>
    </head>
    <body>
  `;

  const meta = `
    <h1>Laporan Praktikum</h1>
    <div class="meta">
      <div><b>Kode:</b> ${escape(kode)} | <b>Judul:</b> ${escape(judul)}</div>
      <div><b>Username:</b> ${escape(username)} | <b>Tanggal export:</b> ${escape(new Date().toLocaleString())}</div>
    </div>
  `;

  const parts = LAPORAN_FINAL_FIELDS.map((k) => {
    const raw = String(data && data[k] ? data[k] : '').trim();
    const body = raw ? raw : '<div class="empty">Belum diisi.</div>';
    // raw diasumsikan berasal dari TinyMCE (HTML).
    return `
      <div class="sec">
        <h2>${escape(k)}</h2>
        <div class="content">${body}</div>
      </div>
    `;
  }).join('\n');

  const footer = `
    </body>
  </html>
  `;

  return header + meta + parts + footer;
}
