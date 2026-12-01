/**
 * JagoTrack v3 — Google Apps Script Backend (Kode.gs)
 * Fitur: Server Login Lintas HP, Verifikasi OTP Email 6 Digit, OpenRouter AI Proxy, & 2-Way Sync
 * Deployment: Web App | Execute as: Me | Who has access: Anyone
 *
 * PENTING (API Key AI):
 * Simpan kunci di Project Settings (ikon roda gigi) -> Script Properties -> tambah properti
 *   OPENROUTER_API_KEY = sk-or-v1-...
 * Jangan menulis kunci langsung di file ini bila kode ini akan dibagikan/diunggah ke GitHub.
 */

// Cadangan (TIDAK disarankan). Biarkan kosong dan pakai Script Properties.
const OPENROUTER_API_KEY = '';

// Model OpenRouter (ID dicek di openrouter.ai/models). Ganti di sini bila ID berubah.
// Teks, skor kesehatan finansial, pemecahan kalimat transaksi -> NVIDIA Nemotron 3 Ultra
const OPENROUTER_TEXT_MODEL = 'nvidia/nemotron-3-ultra-550b-a55b:free';
// Foto struk belanja (gambar) -> inclusionAI Ling 3.2 Flash. Juga cadangan bila Nemotron gagal.
const OPENROUTER_VISION_MODEL = 'inclusionai/ling-3.2-flash:free';

// Batas pemakaian (melindungi kuota API & email Anda)
const AI_LIMIT_PER_HOUR = 30;          // permintaan AI per pengguna per jam
const OTP_LIMIT_PER_HOUR = 30;         // total email OTP per jam (kuota MailApp harian terbatas)
const MAX_PROMPT_CHARS = 20000;
const MAX_IMAGE_B64_CHARS = 4000000;   // ~3 MB gambar

const SCHEMAS = {
  Users: ['userId', 'nama', 'email', 'passwordHash', 'sessionToken', 'createdAt', 'apiKey'],
  OTP: ['email', 'code', 'expiresAt'],
  Accounts: ['accountId', 'userId', 'name', 'type', 'initialBalance', 'color', 'updatedAt'],
  Transactions: ['txId', 'userId', 'tanggal', 'tipe', 'kategori', 'nominal', 'catatan', 'accountId', 'toAccountId', 'savingMode', 'assetTicker', 'assetUnits', 'isOpeningAsset', 'updatedAt'],
  Wishlists: ['wishId', 'userId', 'nama', 'icon', 'target', 'saved', 'priority', 'updatedAt'],
  Budgets: ['budgetKey', 'userId', 'kategori', 'limit', 'updatedAt'],
  Recurring: ['recId', 'userId', 'nama', 'tipe', 'accountId', 'kategori', 'nominal', 'dayOfMonth', 'lastRunMonth', 'updatedAt'],
  Deleted: ['userId', 'type', 'id', 'deletedAt']
};

// Kolom yang harus berformat TEKS agar Google Sheets tidak mengubahnya jadi tanggal/angka
// (mis. "2026-12-01" -> tanggal, "2026-12" -> 1 Des 2026, yang menggeser hari/bulan).
const TEXT_COLUMNS = {
  Users: ['passwordHash'],
  Transactions: ['tanggal'],
  Recurring: ['lastRunMonth']
};

const VALID_DELETE_TYPES = { account: 1, transaction: 1, wishlist: 1, budget: 1, recurring: 1 };

// Jalankan SEKALI dari editor Apps Script (pilih fungsi ini lalu klik Run) untuk menyetujui izin
// email (OTP), spreadsheet, penyimpanan sementara, dan koneksi ke layanan AI.
function authorizeOnce() {
  MailApp.getRemainingDailyQuota();
  SpreadsheetApp.getActiveSpreadsheet().getName();
  CacheService.getScriptCache().get('authorize_check');
  PropertiesService.getScriptProperties().getKeys();
  UrlFetchApp.fetch('https://openrouter.ai/api/v1/models', { muteHttpExceptions: true });
  Logger.log('Izin sudah disetujui. Sekarang deploy versi baru Web App.');
}

function doPost(e) {
  var payload;
  try {
    payload = JSON.parse((e && e.postData && e.postData.contents) || '{}');
  } catch (parseErr) {
    return jsonOut_({ status: 'error', message: 'Permintaan tidak valid.' });
  }
  var action = payload.action || '';

  // Kunci skrip: mencegah dua perangkat menulis Sheet bersamaan (data bisa rusak/hilang).
  // Panggilan AI bisa memakan puluhan detik, jadi TIDAK memegang kunci agar sinkronisasi lain tidak terblokir.
  var needsLock = action !== 'askAI' && action !== 'ping';
  var lock = LockService.getScriptLock();
  if (needsLock) {
    try {
      lock.waitLock(25000);
    } catch (lockErr) {
      return jsonOut_({ status: 'error', message: 'Server sedang sibuk, coba lagi sebentar.' });
    }
  }
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    ensureSheets_(ss);

    if (action === 'ping') return jsonOut_({ status: 'ok', message: 'JagoTrack GAS v3 Live' });
    if (action === 'askAI') return handleAskAi_(ss, payload);
    if (action === 'sendOtp') return handleSendOtp_(ss, payload);
    if (action === 'register') return handleRegister_(ss, payload);
    if (action === 'login') return handleLogin_(ss, payload);
    if (action === 'loginWithOtp') return handleLoginWithOtp_(ss, payload);
    if (action === 'syncUserKey') return handleSyncUserKey_(ss, payload);
    if (action === 'updateProfile') return handleUpdateProfile_(ss, payload);
    if (action === 'changePassword') return handleChangePassword_(ss, payload);
    if (action === 'syncTwoWay') return handleSyncTwoWay_(ss, payload);
    if (action === 'getMarketPrices') return handleMarketPrices_(ss, payload);

    return jsonOut_({ status: 'error', message: 'Aksi tidak dikenal: ' + action });
  } catch (err) {
    return jsonOut_({ status: 'error', message: err.toString() });
  } finally {
    if (needsLock) lock.releaseLock();
  }
}

function getOpenRouterKey_() {
  var fromProps = '';
  try {
    fromProps = PropertiesService.getScriptProperties().getProperty('OPENROUTER_API_KEY') || '';
  } catch (e) {}
  return String(fromProps || OPENROUTER_API_KEY || '').trim();
}

function handleAskAi_(ss, p) {
  var userId = String(p.userId || '');
  if (!verifyToken_(ss, userId, p.sessionToken)) {
    return jsonOut_({ status: 'error', message: 'Sesi tidak valid. Silakan masuk ulang.' });
  }
  var apiKey = getOpenRouterKey_();
  if (!apiKey) {
    return jsonOut_({ status: 'error', message: 'OPENROUTER_API_KEY belum diisi (Script Properties) di server.' });
  }

  var promptText = String(p.prompt || '');
  if (promptText.length > MAX_PROMPT_CHARS) {
    return jsonOut_({ status: 'error', message: 'Permintaan AI terlalu panjang.' });
  }
  var hasImage = !!(p.imagePart && p.imagePart.data);
  if (hasImage && String(p.imagePart.data).length > MAX_IMAGE_B64_CHARS) {
    return jsonOut_({ status: 'error', message: 'Ukuran gambar terlalu besar.' });
  }

  // Batas pemakaian per pengguna agar kuota OpenRouter tidak terkuras
  var aiKey = 'ai_' + userId;
  if (tooManyAttempts_(aiKey, AI_LIMIT_PER_HOUR)) {
    return jsonOut_({ status: 'error', message: 'Batas pemakaian AI per jam tercapai. Coba lagi nanti.' });
  }
  addAttempt_(aiKey, 3600);

  // Foto struk -> Ling (vision). Teks -> Nemotron; bila gagal (limit gratis/error), Ling mengambil alih.
  var models = hasImage
    ? [OPENROUTER_VISION_MODEL]
    : [OPENROUTER_TEXT_MODEL, OPENROUTER_VISION_MODEL];

  var mime = String((p.imagePart && p.imagePart.mimeType) || 'image/jpeg');
  if (!/^image\/(jpeg|png|webp|gif)$/.test(mime)) mime = 'image/jpeg';

  var content = hasImage
    ? [
        { type: 'text', text: promptText },
        {
          type: 'image_url',
          image_url: { url: 'data:' + mime + ';base64,' + String(p.imagePart.data) }
        }
      ]
    : promptText;

  var lastErr = 'Layanan AI tidak merespons.';
  for (var m = 0; m < models.length; m++) {
    try {
      var res = UrlFetchApp.fetch('https://openrouter.ai/api/v1/chat/completions', {
        method: 'post',
        contentType: 'application/json',
        muteHttpExceptions: true,
        headers: {
          'Authorization': 'Bearer ' + apiKey,
          'HTTP-Referer': 'https://jagotrack.app',
          'X-Title': 'JagoTrack'
        },
        payload: JSON.stringify({
          model: models[m],
          messages: [{ role: 'user', content: content }],
          temperature: 0.25
        })
      });
      var code = res.getResponseCode();
      var data = {};
      try { data = JSON.parse(res.getContentText() || '{}'); } catch (parseErr) {}
      if (code >= 200 && code < 300) {
        var replyText = (data.choices && data.choices[0] && data.choices[0].message && data.choices[0].message.content) || '';
        if (replyText) return jsonOut_({ status: 'ok', reply: replyText, model: models[m] });
        lastErr = 'AI mengembalikan jawaban kosong.';
        continue;
      }
      lastErr = (data.error && data.error.message) ? data.error.message : ('OpenRouter HTTP ' + code);
    } catch (fetchErr) {
      lastErr = String(fetchErr);
    }
  }
  return jsonOut_({ status: 'error', message: lastErr });
}

// Membuat sheet yang belum ada dan menyetel format TEKS pada kolom sensitif.
// Hasil pengecekan di-cache 6 jam agar tidak membebani setiap permintaan.
function ensureSheets_(ss) {
  var cache = CacheService.getScriptCache();
  if (cache.get('sheets_ok_v3')) return;
  Object.keys(SCHEMAS).forEach(function(name) {
    var sh = ss.getSheetByName(name);
    if (!sh) {
      sh = ss.insertSheet(name);
      sh.appendRow(SCHEMAS[name]);
      sh.setFrozenRows(1);
    }
    (TEXT_COLUMNS[name] || []).forEach(function(colName) {
      var idx = SCHEMAS[name].indexOf(colName);
      if (idx >= 0) sh.getRange(1, idx + 1, sh.getMaxRows(), 1).setNumberFormat('@');
    });
  });
  cache.put('sheets_ok_v3', '1', 21600);
}

function handleSendOtp_(ss, p) {
  var email = String(p.email || '').toLowerCase().trim();
  if (!email || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) {
    return jsonOut_({ status: 'error', message: 'Masukkan alamat email yang valid.' });
  }

  if (MailApp.getRemainingDailyQuota() < 1) {
    return jsonOut_({ status: 'error', message: 'Kuota pengiriman email harian Google Apps Script telah habis.' });
  }
  // Batas global per jam (mencegah orang menghabiskan kuota email Anda)
  if (tooManyAttempts_('otp_all_h', OTP_LIMIT_PER_HOUR)) {
    return jsonOut_({ status: 'error', message: 'Terlalu banyak permintaan OTP. Coba lagi sekitar 1 jam lagi.' });
  }

  var usersSh = ss.getSheetByName('Users');
  var userRows = usersSh.getDataRange().getValues();
  var exists = false;
  for (var i = 1; i < userRows.length; i++) {
    if (String(userRows[i][2]).toLowerCase().trim() === email) {
      exists = true;
      break;
    }
  }
  if (p.purpose === 'register' && exists) {
    return jsonOut_({ status: 'error', message: 'Email sudah terdaftar. Silakan masuk di tab Masuk Akun.' });
  }
  if (p.purpose === 'login' && !exists) {
    return jsonOut_({ status: 'error', message: 'Email belum terdaftar. Silakan buat akun di tab Daftar Baru.' });
  }

  var cdKey = 'otpcd_' + email;
  if (CacheService.getScriptCache().get(cdKey)) {
    return jsonOut_({ status: 'error', message: 'Tunggu 60 detik sebelum meminta OTP baru.' });
  }
  CacheService.getScriptCache().put(cdKey, '1', 60);
  addAttempt_('otp_all_h', 3600);

  // OTP dari UUID acak (lebih sulit ditebak daripada Math.random)
  var code = String(parseInt(Utilities.getUuid().replace(/-/g, '').substring(0, 8), 16) % 900000 + 100000);
  var expiresAt = Date.now() + 5 * 60 * 1000;

  var otpSh = ss.getSheetByName('OTP');
  var rows = otpSh.getDataRange().getValues();
  var updated = false;
  for (var r = 1; r < rows.length; r++) {
    if (String(rows[r][0]).toLowerCase().trim() === email) {
      otpSh.getRange(r + 1, 2, 1, 2).setValues([["'" + code, expiresAt]]);
      updated = true;
      break;
    }
  }
  if (!updated) {
    otpSh.appendRow([email, "'" + code, expiresAt]);
  }

  MailApp.sendEmail({
    to: email,
    subject: 'Kode Verifikasi OTP JagoTrack: ' + code,
    body: 'Kode OTP JagoTrack Anda adalah: ' + code + ' (Berlaku 5 menit). Jangan bagikan kode ini kepada siapa pun.',
    name: 'JagoTrack Security'
  });

  return jsonOut_({
    status: 'ok',
    message: 'Kode OTP 6 digit telah dikirim ke ' + email + '. Silakan cek Kotak Masuk atau folder Spam.'
  });
}

function verifyOtpValid_(ss, email, code) {
  var otpSh = ss.getSheetByName('OTP');
  var rows = otpSh.getDataRange().getValues();
  var cleanInput = String(code || '').trim();
  for (var i = 1; i < rows.length; i++) {
    if (String(rows[i][0]).toLowerCase().trim() === email) {
      var savedCode = String(rows[i][1]).replace(/^'/, '').trim();
      var exp = Number(rows[i][2]) || 0;
      return savedCode === cleanInput && Date.now() <= exp;
    }
  }
  return false;
}

function deleteOtpRow_(ss, email) {
  var otpSh = ss.getSheetByName('OTP');
  var rows = otpSh.getDataRange().getValues();
  for (var i = rows.length - 1; i >= 1; i--) {
    if (String(rows[i][0]).toLowerCase().trim() === email) {
      otpSh.deleteRow(i + 1);
    }
  }
}

function consumeOtp_(ss, email, code) {
  var key = 'otp_' + email;
  if (tooManyAttempts_(key, 5)) return false;
  if (!verifyOtpValid_(ss, email, code)) { addAttempt_(key, 600); return false; }
  CacheService.getScriptCache().remove(key);
  deleteOtpRow_(ss, email);
  return true;
}

// ---------- Kata sandi: klien mengirim SHA-256, server menyimpan ulang dengan salt acak ----------
function sha256Hex_(text) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, text, Utilities.Charset.UTF_8)
    .map(function(b) { return ('0' + (b & 0xff).toString(16)).slice(-2); })
    .join('');
}

function makeStoredHash_(clientHash) {
  var salt = Utilities.getUuid().replace(/-/g, '');
  return 'v2$' + salt + '$' + sha256Hex_(salt + ':' + clientHash);
}

function passwordMatches_(stored, clientHash) {
  stored = String(stored || '').trim();
  clientHash = String(clientHash || '').trim();
  if (!clientHash) return false;
  if (stored.indexOf('v2$') === 0) {
    var parts = stored.split('$');
    return parts.length === 3 && parts[2] === sha256Hex_(parts[1] + ':' + clientHash);
  }
  return stored === clientHash; // format lama (akan di-upgrade saat login berhasil)
}

function isValidClientHash_(h) {
  return /^[a-f0-9]{64}$/.test(String(h || ''));
}

function handleRegister_(ss, p) {
  p = p || {};
  var u = p.user || p;
  var sh = ss.getSheetByName('Users');
  var rows = sh.getDataRange().getValues();
  var email = String(u.email || '').toLowerCase().trim();
  if (!email || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) {
    return jsonOut_({ status: 'error', message: 'Email wajib diisi dengan format yang valid.' });
  }
  for (var i = 1; i < rows.length; i++) {
    if (String(rows[i][2]).toLowerCase().trim() === email) {
      return jsonOut_({ status: 'error', message: 'Email sudah terdaftar.' });
    }
  }
  var otpCode = p.otp || u.otp || '';
  var regKey = 'otp_' + email;
  if (tooManyAttempts_(regKey, 5) || !verifyOtpValid_(ss, email, otpCode)) {
    addAttempt_(regKey, 600);
    return jsonOut_({ status: 'error', message: 'Kode OTP salah atau sudah kedaluwarsa.' });
  }
  var clientHash = String(u.passwordHash || '').trim();
  if (!isValidClientHash_(clientHash)) {
    return jsonOut_({ status: 'error', message: 'Kata sandi tidak valid. Gunakan browser terbaru lewat HTTPS.' });
  }

  // userId SELALU dibuat server (jangan percaya kiriman klien: bisa dipakai membajak data akun lain)
  var userId = '';
  for (var attempt = 0; attempt < 5 && !userId; attempt++) {
    var candidate = 'USR-' + Utilities.getUuid().replace(/-/g, '').substring(0, 20).toUpperCase();
    var taken = false;
    for (var j = 1; j < rows.length; j++) {
      if (String(rows[j][0]) === candidate) { taken = true; break; }
    }
    if (!taken) userId = candidate;
  }
  if (!userId) return jsonOut_({ status: 'error', message: 'Gagal membuat akun, coba lagi.' });

  var token = Utilities.getUuid();
  var nama = String(u.nama || '').trim().substring(0, 80) || email.split('@')[0];
  sh.appendRow([userId, safeCell_(nama), email, makeStoredHash_(clientHash), token, new Date().toISOString(), '']);
  deleteOtpRow_(ss, email);
  return jsonOut_({ status: 'ok', user: { userId: userId, nama: nama, email: email, sessionToken: token, apiKey: '' } });
}

function handleLogin_(ss, p) {
  p = p || {};
  var u = p.user || p;
  var sh = ss.getSheetByName('Users');
  var rows = sh.getDataRange().getValues();
  var email = String(u.email || '').toLowerCase().trim();
  var passHash = String(u.passwordHash || '').trim();
  var loginKey = 'login_' + email;
  if (tooManyAttempts_(loginKey, 8)) {
    return jsonOut_({ status: 'error', message: 'Terlalu banyak percobaan. Coba lagi dalam 15 menit.' });
  }
  for (var i = 1; i < rows.length; i++) {
    if (String(rows[i][2]).toLowerCase().trim() === email && passwordMatches_(rows[i][3], passHash)) {
      // Upgrade otomatis dari hash lama (tanpa salt server) ke format baru
      if (String(rows[i][3]).indexOf('v2$') !== 0 && isValidClientHash_(passHash)) {
        sh.getRange(i + 1, 4).setValue(makeStoredHash_(passHash));
      }
      CacheService.getScriptCache().remove(loginKey);
      var token = issueToken_(sh, i + 1, rows[i][4]);
      return jsonOut_({
        status: 'ok',
        user: { userId: rows[i][0], nama: rows[i][1], email: rows[i][2], sessionToken: token, apiKey: '' }
      });
    }
  }
  addAttempt_(loginKey, 900);
  return jsonOut_({ status: 'error', message: 'Email atau kata sandi salah.' });
}

function handleLoginWithOtp_(ss, p) {
  var email = String(p.email || '').toLowerCase().trim();
  if (!consumeOtp_(ss, email, p.otp)) {
    return jsonOut_({ status: 'error', message: 'Kode OTP salah atau sudah kedaluwarsa.' });
  }
  var sh = ss.getSheetByName('Users');
  var rows = sh.getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    if (String(rows[i][2]).toLowerCase().trim() === email) {
      var token = issueToken_(sh, i + 1, rows[i][4]);
      return jsonOut_({
        status: 'ok',
        user: { userId: rows[i][0], nama: rows[i][1], email: rows[i][2], sessionToken: token, apiKey: '' }
      });
    }
  }
  return jsonOut_({ status: 'error', message: 'Akun tidak ditemukan.' });
}

// API Key pribadi TIDAK lagi disimpan di Sheet (rawan terbaca). Kunci hanya disimpan di perangkat.
// Aksi ini dipertahankan agar klien lama tidak error, sekaligus menghapus kunci lama yang pernah tersimpan.
function handleSyncUserKey_(ss, p) {
  var sh = ss.getSheetByName('Users');
  var rows = sh.getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === String(p.userId) && tokenMatches_(rows[i][4], p.sessionToken)) {
      if (rows[i][6]) sh.getRange(i + 1, 7).setValue('');
      return jsonOut_({ status: 'ok' });
    }
  }
  return jsonOut_({ status: 'error', message: 'Sesi tidak valid.' });
}

function handleUpdateProfile_(ss, p) {
  var sh = ss.getSheetByName('Users');
  var rows = sh.getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === String(p.userId) && tokenMatches_(rows[i][4], p.sessionToken)) {
      var nama = String(p.nama || '').trim().substring(0, 80) || rows[i][1];
      sh.getRange(i + 1, 2).setValue(safeCell_(nama));
      return jsonOut_({ status: 'ok' });
    }
  }
  return jsonOut_({ status: 'error', message: 'Sesi tidak valid.' });
}

function handleChangePassword_(ss, p) {
  var sh = ss.getSheetByName('Users');
  var rows = sh.getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === String(p.userId) && tokenMatches_(rows[i][4], p.sessionToken)) {
      var chgKey = 'chg_' + String(p.userId);
      if (tooManyAttempts_(chgKey, 5)) {
        return jsonOut_({ status: 'error', message: 'Terlalu banyak percobaan. Coba lagi dalam 15 menit.' });
      }
      if (!passwordMatches_(rows[i][3], p.oldPasswordHash)) {
        addAttempt_(chgKey, 900);
        return jsonOut_({ status: 'error', message: 'Kata sandi lama salah.' });
      }
      if (!isValidClientHash_(p.newPasswordHash)) {
        return jsonOut_({ status: 'error', message: 'Kata sandi baru tidak valid.' });
      }
      sh.getRange(i + 1, 4).setValue(makeStoredHash_(String(p.newPasswordHash)));
      // Keluarkan semua perangkat lain: hanya sesi yang sedang dipakai yang dipertahankan
      sh.getRange(i + 1, 5).setValue(String(p.sessionToken).trim());
      return jsonOut_({ status: 'ok' });
    }
  }
  return jsonOut_({ status: 'error', message: 'Sesi tidak valid.' });
}

// ---------- Sinkronisasi 2 arah ----------
function loadTombstones_(delSh, userId) {
  var map = {};
  var last = delSh.getLastRow();
  if (last < 2) return map;
  var vals = delSh.getRange(2, 1, last - 1, 4).getValues();
  vals.forEach(function(r) {
    if (String(r[0]) === userId) map[String(r[1]) + ':' + String(r[2])] = Number(r[3]) || 1;
  });
  return map;
}

function handleSyncTwoWay_(ss, p) {
  var userId = String(p.userId || '');
  if (!verifyToken_(ss, userId, p.sessionToken)) {
    return jsonOut_({ status: 'error', message: 'Sesi tidak valid.' });
  }
  var tz = ss.getSpreadsheetTimeZone();

  // Catatan penghapusan disimpan permanen di sheet "Deleted" supaya data yang sudah dihapus
  // di satu HP tidak "hidup kembali" saat HP lain (yang belum sinkron) mengirim data lamanya.
  var delSh = ss.getSheetByName('Deleted');
  var deletedMap = loadTombstones_(delSh, userId);
  var newTombstones = [];
  (p.deleted || []).forEach(function(d) {
    if (!d || !VALID_DELETE_TYPES[String(d.type)] || !d.id) return;
    var k = String(d.type) + ':' + String(d.id);
    if (!deletedMap[k]) {
      var nowTs = Date.now();
      deletedMap[k] = nowTs;
      newTombstones.push([userId, String(d.type), safeCell_(String(d.id)), nowTs]);
    }
  });
  if (newTombstones.length) {
    delSh.getRange(delSh.getLastRow() + 1, 1, newTombstones.length, 4).setValues(newTombstones);
  }

  var accs = mergeEntity_(ss.getSheetByName('Accounts'), userId, p.accounts || [], 'accountId', deletedMap, 'account', SCHEMAS.Accounts, tz);
  var txs = mergeEntity_(ss.getSheetByName('Transactions'), userId, p.transactions || [], 'txId', deletedMap, 'transaction', SCHEMAS.Transactions, tz);
  var wishes = mergeEntity_(ss.getSheetByName('Wishlists'), userId, p.wishlists || [], 'wishId', deletedMap, 'wishlist', SCHEMAS.Wishlists, tz);
  var budgets = mergeEntity_(ss.getSheetByName('Budgets'), userId, p.budgets || [], 'budgetKey', deletedMap, 'budget', SCHEMAS.Budgets, tz);
  var recs = mergeEntity_(ss.getSheetByName('Recurring'), userId, p.recurring || [], 'recId', deletedMap, 'recurring', SCHEMAS.Recurring, tz);

  return jsonOut_({ status: 'ok', data: { accounts: accs, transactions: txs, wishlists: wishes, budgets: budgets, recurring: recs } });
}

// Nilai sel dari Sheet -> nilai bersih. Tanggal yang terlanjur diubah Sheets jadi objek Date
// dikembalikan ke teks (yyyy-MM-dd / yyyy-MM) sesuai zona waktu spreadsheet.
function normalizeCell_(v, colName, tz) {
  if (v instanceof Date) {
    return Utilities.formatDate(v, tz, colName === 'lastRunMonth' ? 'yyyy-MM' : 'yyyy-MM-dd');
  }
  return v;
}

// Apakah item ini sudah dihapus? Khusus anggaran, item yang dibuat ulang SETELAH penghapusan boleh hidup lagi
// (nama kategori yang sama bisa dipakai lagi). Jenis lain: penghapusan bersifat permanen.
function isDeleted_(deletedMap, delType, idVal, updatedAt) {
  var t = deletedMap[delType + ':' + idVal];
  if (!t) return false;
  if (delType === 'budget') return !(Number(updatedAt || 0) > Number(t));
  return true;
}

function mergeEntity_(sh, userId, clientItems, idKey, deletedMap, delType, cols, tz) {
  var lastRow = sh.getLastRow();
  var width = Math.max(cols.length, sh.getLastColumn());
  var values = lastRow > 0 ? sh.getRange(1, 1, lastRow, width).getValues() : [];
  var otherRows = [];
  var map = {};
  for (var i = 1; i < values.length; i++) {
    var row = values[i].slice(0, cols.length);
    while (row.length < cols.length) row.push('');
    if (row[0] === '' && row[1] === '') continue; // baris kosong
    if (String(row[1]) !== userId) {
      otherRows.push(row);
    } else {
      var obj = {};
      cols.forEach(function(c, idx) { obj[c] = normalizeCell_(row[idx], c, tz); });
      var idVal = String(obj[idKey]);
      if (!isDeleted_(deletedMap, delType, idVal, obj.updatedAt)) map[idVal] = obj;
    }
  }
  (clientItems || []).forEach(function(item) {
    if (!item || typeof item !== 'object') return;
    var idVal = String(item[idKey] || '');
    if (!/^[A-Za-z0-9_.-]{1,120}$/.test(idVal)) return; // ID tidak aman/kosong -> abaikan
    item.userId = userId;
    if (isDeleted_(deletedMap, delType, idVal, item.updatedAt)) return;
    var existing = map[idVal];
    if (!existing || Number(item.updatedAt || 0) >= Number(existing.updatedAt || 0)) {
      map[idVal] = item;
    }
  });
  var merged = Object.keys(map).map(function(k) { return map[k]; });
  var body = otherRows.concat(merged.map(function(obj) {
    return cols.map(function(c) { return safeCell_(obj[c] !== undefined && obj[c] !== null ? obj[c] : ''); });
  }));
  var total = body.length + 1; // + header

  // Format teks SEBELUM menulis agar "2026-12-01" tidak diubah menjadi tanggal oleh Sheets
  var textCols = TEXT_COLUMNS[sh.getName()] || [];
  textCols.forEach(function(colName) {
    var idx = cols.indexOf(colName);
    if (idx >= 0) sh.getRange(2, idx + 1, Math.max(total - 1, 1), 1).setNumberFormat('@');
  });

  // Tulis dulu, baru bersihkan sisa baris lama. (Dulu: hapus semua dulu lalu tulis -> bila gagal di tengah,
  // seluruh data semua pengguna hilang.)
  sh.getRange(1, 1, total, cols.length).setValues([cols].concat(body));
  if (lastRow > total) {
    sh.getRange(total + 1, 1, lastRow - total, sh.getMaxColumns()).clearContent();
  }
  return merged;
}

function handleMarketPrices_(ss, p) {
  if (!verifyToken_(ss, String(p.userId || ''), p.sessionToken)) {
    return jsonOut_({ status: 'error', message: 'Sesi tidak valid. Silakan masuk ulang.' });
  }
  var tickers = (p.tickers || []).map(function(t) { return String(t || '').toUpperCase(); })
    .filter(function(t) { return /^[A-Z0-9._-]{1,20}$/.test(t); })
    .slice(0, 30);
  var sh = ss.getSheetByName('MarketCache') || ss.insertSheet('MarketCache');
  var prices = {};
  tickers.forEach(function(tk, idx) {
    var symbol = tk.length === 4 ? 'IDX:' + tk : tk;
    sh.getRange(idx + 1, 1).setValue(tk);
    sh.getRange(idx + 1, 2).setFormula('=IFERROR(GOOGLEFINANCE("' + symbol + '","price"),0)');
  });
  SpreadsheetApp.flush();
  tickers.forEach(function(tk, idx) {
    prices[tk] = Number(sh.getRange(idx + 1, 2).getValue()) || 0;
  });
  return jsonOut_({ status: 'ok', prices: prices });
}

// Satu akun boleh login di beberapa HP: token disimpan sebagai daftar (maks 5) dipisah koma
function tokenMatches_(cell, token) {
  token = String(token || '').trim();
  if (!token) return false;
  return String(cell || '').split(',').indexOf(token) !== -1;
}

function issueToken_(sh, rowIndex, currentCell) {
  var token = Utilities.getUuid();
  var list = String(currentCell || '').split(',').filter(function(t) { return t; });
  list.push(token);
  if (list.length > 5) list = list.slice(list.length - 5);
  sh.getRange(rowIndex, 5).setValue(list.join(','));
  return token;
}

function verifyToken_(ss, userId, token) {
  var rows = ss.getSheetByName('Users').getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === userId && tokenMatches_(rows[i][4], token)) return true;
  }
  return false;
}

// Pembatas percobaan (anti tebak OTP / kata sandi, anti penyalahgunaan AI)
function tooManyAttempts_(key, max) {
  var n = Number(CacheService.getScriptCache().get(key) || 0);
  return n >= max;
}
function addAttempt_(key, seconds) {
  var cache = CacheService.getScriptCache();
  var n = Number(cache.get(key) || 0) + 1;
  cache.put(key, String(n), seconds);
}

// Cegah formula injection: teks diawali = + - @ diperlakukan sebagai teks biasa oleh Sheets.
// Teks yang terlalu panjang dipotong agar satu sel tidak membengkak.
function safeCell_(v) {
  if (typeof v === 'string') {
    if (v.length > 2000) v = v.substring(0, 2000);
    if (/^[=+\-@]/.test(v) && isNaN(Number(v))) return "'" + v;
  }
  return v;
}

function jsonOut_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
