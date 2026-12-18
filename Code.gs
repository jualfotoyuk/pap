// =====================================================================
//  JualFoto - Backend Google Apps Script (v2)
//  Otomatis membuat: Spreadsheet database (5 sheet) + 2 folder Google Drive
//  Fitur: login bertoken, verifikasi wajah, upload foto, ACC/tolak oleh admin,
//         edit profil, banyak rekening + pilih rekening pembayaran,
//         chat user <-> admin (pengembalian foto & uang)
// =====================================================================

// ================= KONFIGURASI =================
const DB_NAME = 'JualFoto_Database';
const FOLDER_NAME = 'JualFoto_Uploads';
const FACE_FOLDER_NAME = 'JualFoto_VerifikasiWajah';

const PROP_KEY_SS_ID = 'JUALFOTO_SPREADSHEET_ID';
const PROP_KEY_FOLDER_ID = 'JUALFOTO_DRIVE_FOLDER_ID';
const PROP_KEY_FACE_FOLDER_ID = 'JUALFOTO_FACE_FOLDER_ID';
const PROP_KEY_SALT = 'JUALFOTO_PW_SALT';

const MAX_ACCOUNTS = 5;
const MAX_CHAT_LEN = 1000;
const CHAT_CATEGORIES = ['Pengembalian Foto', 'Pengembalian Uang', 'Lainnya'];

const ADMIN_DEFAULT = {
  id: 'ADM-001',
  nama: 'Admin Utama',
  email: 'admin@jualfoto.com',
  password: 'admin123',
  bank: 'BCA',
  rekening: '0000000000'
};
// ===============================================

// Struktur kolom tiap sheet (URUTAN PENTING, dipakai sebagai indeks)
const SCHEMA = {
  Users: ['id', 'nama', 'email', 'password', 'nama_bank', 'no_rekening',
          'role', 'face_verified', 'face_photo_url', 'face_verified_at', 'created_at', 'token'],
  Photos: ['id', 'user_id', 'user_nama', 'user_bank', 'user_rek', 'judul',
           'harga_diminta', 'image_url', 'face_photo_url', 'status',
           'nominal_dibayar', 'catatan_admin', 'created_at', 'paid_at'],
  Notifications: ['id', 'user_id', 'pesan', 'nominal', 'is_read', 'created_at'],
  Accounts: ['id', 'user_id', 'nama_bank', 'no_rekening', 'atas_nama', 'is_primary', 'created_at'],
  Messages: ['id', 'thread_user_id', 'sender_role', 'sender_nama', 'kategori',
             'photo_id', 'pesan', 'is_read', 'created_at']
};

// Kolom (1-based) yang harus berformat teks
const TEXT_COLS = { Users: 6, Photos: 5, Accounts: 4 };

// ---------------------------------------------------------------------
//  ENTRY POINT
// ---------------------------------------------------------------------
function doGet(e) { return handleRequest(e); }
function doPost(e) { return handleRequest(e); }

function handleRequest(e) {
  e = e || {};
  const lock = LockService.getScriptLock();
  let locked = false;

  try {
    lock.waitLock(30000);
    locked = true;

    const ss = ensureSetup();

    let params = {};
    if (e.postData && e.postData.contents) {
      params = JSON.parse(e.postData.contents);
    } else if (e.parameter) {
      params = e.parameter;
    }

    const action = params.action || '';

    if (action === '' || action === 'init') {
      return jsonOut({ status: 'success', message: 'JualFoto API aktif. Database & folder Drive siap.' });
    }
    if (action === 'register') return jsonOut(registerUser(ss, params));
    if (action === 'login') return jsonOut(loginUser(ss, params));

    // Semua aksi lain wajib login (id + token)
    const auth = authenticate(ss, params);
    if (!auth) {
      return jsonOut({ status: 'error', code: 'AUTH', message: 'Sesi tidak valid. Silakan login kembali.' });
    }

    let result;
    switch (action) {
      case 'verifyFace':        result = verifyFace(ss, auth, params); break;
      case 'uploadPhoto':       result = uploadPhoto(ss, auth, params); break;
      case 'getDashboard':      result = getDashboard(ss, auth); break;
      case 'approveAndPay':     result = approveAndPay(ss, auth, params); break;
      case 'rejectPhoto':       result = rejectPhoto(ss, auth, params); break;
      case 'markNotifRead':     result = markNotifRead(ss, auth); break;
      case 'updateProfile':     result = updateProfile(ss, auth, params); break;
      case 'addAccount':        result = addAccount(ss, auth, params); break;
      case 'updateAccount':     result = updateAccount(ss, auth, params); break;
      case 'deleteAccount':     result = deleteAccount(ss, auth, params); break;
      case 'setPrimaryAccount': result = setPrimaryAccount(ss, auth, params); break;
      case 'getChat':           result = getChat(ss, auth, params); break;
      case 'getChatThreads':    result = getChatThreads(ss, auth); break;
      case 'sendChat':          result = sendChat(ss, auth, params); break;
      case 'markChatRead':      result = markChatRead(ss, auth, params); break;
      case 'getChatUnread':     result = { status: 'success', chat_unread: chatUnread(ss, auth) }; break;
      default:
        result = { status: 'error', message: 'Aksi tidak dikenali' };
    }
    return jsonOut(result);

  } catch (err) {
    return jsonOut({ status: 'error', message: err.toString() });
  } finally {
    if (locked) lock.releaseLock();
  }
}

function jsonOut(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// ---------------------------------------------------------------------
//  SETUP OTOMATIS (spreadsheet + sheet + folder)
// ---------------------------------------------------------------------

// Jalankan sekali dari editor (Run > setupDatabase) untuk memberi izin.
function setupDatabase() {
  CacheService.getScriptCache().remove('jualfoto_setup_ok_v2');
  const ss = ensureSetup();
  Logger.log('Spreadsheet: ' + ss.getUrl());
  Logger.log('Folder foto: ' + getOrCreateFolder(FOLDER_NAME, PROP_KEY_FOLDER_ID).getUrl());
  Logger.log('Folder selfie: ' + getOrCreateFolder(FACE_FOLDER_NAME, PROP_KEY_FACE_FOLDER_ID).getUrl());
}

function ensureSetup() {
  const ss = getSpreadsheet();
  const cache = CacheService.getScriptCache();
  if (!cache.get('jualfoto_setup_ok_v2')) {
    initSheets(ss);
    getOrCreateFolder(FOLDER_NAME, PROP_KEY_FOLDER_ID);
    getOrCreateFolder(FACE_FOLDER_NAME, PROP_KEY_FACE_FOLDER_ID);
    cache.put('jualfoto_setup_ok_v2', '1', 300);
  }
  return ss;
}

function getSpreadsheet() {
  let ss = null;
  try { ss = SpreadsheetApp.getActiveSpreadsheet(); } catch (e) {}
  if (ss) return ss;

  const props = PropertiesService.getScriptProperties();
  const savedId = props.getProperty(PROP_KEY_SS_ID);
  if (savedId) {
    try { return SpreadsheetApp.openById(savedId); } catch (e) {}
  }
  ss = SpreadsheetApp.create(DB_NAME);
  props.setProperty(PROP_KEY_SS_ID, ss.getId());
  return ss;
}

function getOrCreateFolder(folderName, propKey) {
  const props = PropertiesService.getScriptProperties();
  const savedId = props.getProperty(propKey);

  if (savedId) {
    try {
      const f = DriveApp.getFolderById(savedId);
      if (!f.isTrashed()) return f;
    } catch (e) {}
  }

  const folders = DriveApp.getFoldersByName(folderName);
  let folder = null;
  while (folders.hasNext()) {
    const f = folders.next();
    if (!f.isTrashed()) { folder = f; break; }
  }
  if (!folder) folder = DriveApp.createFolder(folderName);

  props.setProperty(propKey, folder.getId());
  return folder;
}

function initSheets(ss) {
  Object.keys(SCHEMA).forEach(function (name) { ensureSheet(ss, name); });

  const def = ss.getSheetByName('Sheet1') || ss.getSheetByName('Sheet 1') || ss.getSheetByName('Lembar1');
  if (def && def.getLastRow() === 0 && ss.getSheets().length > 1) {
    try { ss.deleteSheet(def); } catch (e) {}
  }

  const uSheet = ss.getSheetByName('Users');
  if (uSheet.getLastRow() < 2) {
    const nowIso = new Date().toISOString();
    uSheet.appendRow([
      ADMIN_DEFAULT.id, ADMIN_DEFAULT.nama, ADMIN_DEFAULT.email, hashPw(ADMIN_DEFAULT.password),
      ADMIN_DEFAULT.bank, ADMIN_DEFAULT.rekening,
      'admin', true, '', nowIso, nowIso, ''
    ]);
  }
}

function ensureSheet(ss, name) {
  const headers = SCHEMA[name];
  let sheet = ss.getSheetByName(name);
  if (!sheet) sheet = ss.insertSheet(name);

  const width = headers.length;
  if (sheet.getMaxColumns() < width) {
    sheet.insertColumnsAfter(sheet.getMaxColumns(), width - sheet.getMaxColumns());
  }

  const current = sheet.getRange(1, 1, 1, width).getValues()[0];
  const same = headers.every(function (h, i) { return String(current[i]) === h; });
  if (!same) sheet.getRange(1, 1, 1, width).setValues([headers]);
  sheet.getRange(1, 1, 1, width).setFontWeight('bold').setBackground('#e0e7ff');
  sheet.setFrozenRows(1);

  const textCol = TEXT_COLS[name];
  if (textCol) {
    const rows = Math.max(sheet.getMaxRows() - 1, 1);
    sheet.getRange(2, textCol, rows, 1).setNumberFormat('@');
  }
  return sheet;
}

function sheetOf(ss, name) {
  return ss.getSheetByName(name) || ensureSheet(ss, name);
}

// ---------------------------------------------------------------------
//  HELPER UMUM
// ---------------------------------------------------------------------
function isTrue(v) { return v === true || String(v).toUpperCase() === 'TRUE'; }
function toIso(v) { return v instanceof Date ? v.toISOString() : (v ? String(v) : ''); }
function cleanRek(v) { return String(v == null ? '' : v).replace(/^'/, ''); }
function newId(prefix) { return prefix + '-' + Date.now() + '-' + Math.floor(Math.random() * 1000); }

// Cegah "formula injection" di Google Sheets pada teks buatan user
function safeText(s) {
  s = String(s == null ? '' : s);
  return /^[=+\-@]/.test(s) ? ' ' + s : s;
}

function findUserById(ss, userId) {
  const data = sheetOf(ss, 'Users').getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(userId)) return { row: i + 1, v: data[i] };
  }
  return null;
}

function saveBase64ToDrive(base64Data, mimeType, fileName, folderName, propKey) {
  const folder = getOrCreateFolder(folderName, propKey);
  const parts = String(base64Data).split(',');
  const rawBase64 = parts.length > 1 ? parts[1] : parts[0];
  const bytes = Utilities.base64Decode(rawBase64);
  const blob = Utilities.newBlob(bytes, mimeType || 'image/jpeg', fileName);
  const file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return 'https://drive.google.com/thumbnail?id=' + file.getId() + '&sz=w800';
}

function safeFileName(name) {
  return String(name || 'foto.jpg').replace(/[^\w.\-]+/g, '_');
}

// ---------------------------------------------------------------------
//  PASSWORD & AUTENTIKASI
// ---------------------------------------------------------------------
function saltValue() {
  const props = PropertiesService.getScriptProperties();
  let s = props.getProperty(PROP_KEY_SALT);
  if (!s) { s = Utilities.getUuid(); props.setProperty(PROP_KEY_SALT, s); }
  return s;
}

function hashPw(pw) {
  const d = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256, saltValue() + String(pw), Utilities.Charset.UTF_8);
  return 'h1$' + Utilities.base64Encode(d);
}

function isHashed(s) { return String(s).indexOf('h1$') === 0; }

// Mendukung password lama (teks biasa) dan yang sudah di-hash
function checkPw(stored, pw) {
  return isHashed(stored) ? String(stored) === hashPw(pw) : String(stored) === String(pw);
}

function newToken() { return Utilities.getUuid() + Utilities.getUuid(); }

function authenticate(ss, p) {
  if (!p.auth_id || !p.token) return null;
  const u = findUserById(ss, p.auth_id);
  if (!u || !u.v[11] || String(u.v[11]) !== String(p.token)) return null;
  return { row: u.row, v: u.v, id: String(u.v[0]), nama: u.v[1], role: u.v[6] };
}

function registerUser(ss, p) {
  const sheet = sheetOf(ss, 'Users');
  const email = String(p.email || '').trim().toLowerCase();
  const nama = String(p.nama || '').trim();
  const password = String(p.password || '');

  if (!nama || !email) return { status: 'error', message: 'Semua data pendaftaran wajib diisi.' };
  if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) return { status: 'error', message: 'Format email tidak valid.' };
  if (password.length < 6) return { status: 'error', message: 'Password minimal 6 karakter.' };

  const acc = validateAccount(p, nama);
  if (acc.error) return { status: 'error', message: acc.error };

  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][2]).toLowerCase() === email) {
      return { status: 'error', message: 'Email sudah terdaftar!' };
    }
  }

  const id = 'USR-' + Date.now();
  sheet.appendRow([
    id, safeText(nama), email, hashPw(password), acc.bank, acc.rek,
    'user', false, '', '', new Date().toISOString(), ''
  ]);
  createAccount(ss, id, acc.bank, acc.rek, acc.atas, true);

  return { status: 'success', message: 'Pendaftaran berhasil! Silakan login lalu verifikasi wajah.' };
}

function loginUser(ss, p) {
  const sheet = sheetOf(ss, 'Users');
  const data = sheet.getDataRange().getValues();
  const email = String(p.email || '').trim().toLowerCase();
  const password = String(p.password || '');

  for (let i = 1; i < data.length; i++) {
    if (String(data[i][2]).toLowerCase() === email && checkPw(data[i][3], password)) {
      const row = i + 1;
      const id = String(data[i][0]);
      const role = data[i][6];

      let token = data[i][11];
      if (!token) {
        token = newToken();
        sheet.getRange(row, 12).setValue(token);
      }
      if (!isHashed(data[i][3])) sheet.getRange(row, 4).setValue(hashPw(password)); // upgrade ke hash

      let bank = data[i][4], rek = cleanRek(data[i][5]);
      if (role !== 'admin') {
        const prim = getPrimaryAccount(ss, id);
        if (prim) { bank = prim.nama_bank; rek = prim.no_rekening; }
      }

      return {
        status: 'success',
        user: {
          id: id,
          nama: data[i][1],
          email: data[i][2],
          nama_bank: bank,
          no_rekening: rek,
          role: role,
          face_verified: role === 'admin' ? true : isTrue(data[i][7]),
          face_photo_url: data[i][8] || '',
          token: token
        }
      };
    }
  }
  return { status: 'error', message: 'Email atau password salah!' };
}

// ---------------------------------------------------------------------
//  PROFIL
// ---------------------------------------------------------------------
function updateProfile(ss, auth, p) {
  const nama = String(p.nama || '').trim();
  const email = String(p.email || '').trim().toLowerCase();
  const passLama = String(p.password_lama || '');
  const passBaru = String(p.password_baru || '');

  if (nama.length < 2 || nama.length > 60) return { status: 'error', message: 'Nama harus 2-60 karakter.' };
  if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) return { status: 'error', message: 'Format email tidak valid.' };

  const sheet = sheetOf(ss, 'Users');
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) !== auth.id && String(data[i][2]).toLowerCase() === email) {
      return { status: 'error', message: 'Email sudah dipakai akun lain.' };
    }
  }

  let newTokenValue = '';
  if (passBaru) {
    if (!checkPw(auth.v[3], passLama)) return { status: 'error', message: 'Password lama salah.' };
    if (passBaru.length < 6) return { status: 'error', message: 'Password baru minimal 6 karakter.' };
    sheet.getRange(auth.row, 4).setValue(hashPw(passBaru));
    newTokenValue = newToken(); // sesi di perangkat lain otomatis keluar
    sheet.getRange(auth.row, 12).setValue(newTokenValue);
  }

  sheet.getRange(auth.row, 2).setValue(safeText(nama));
  sheet.getRange(auth.row, 3).setValue(email);

  // Sinkronkan nama pada daftar foto milik user
  const pSheet = sheetOf(ss, 'Photos');
  const pData = pSheet.getDataRange().getValues();
  for (let i = 1; i < pData.length; i++) {
    if (String(pData[i][1]) === auth.id && pData[i][2] !== nama) {
      pSheet.getRange(i + 1, 3).setValue(safeText(nama));
    }
  }

  const user = { nama: nama, email: email };
  if (newTokenValue) user.token = newTokenValue;
  return { status: 'success', message: 'Profil berhasil diperbarui.', user: user };
}

// ---------------------------------------------------------------------
//  REKENING (banyak rekening, satu dipilih untuk pembayaran)
// ---------------------------------------------------------------------
function validateAccount(p, defaultName) {
  const bank = String(p.nama_bank || '').trim();
  const rek = String(p.no_rekening || '').replace(/[\s\-]/g, '');
  const atas = String(p.atas_nama || '').trim() || String(defaultName || '');
  if (bank.length < 2 || bank.length > 40) return { error: 'Nama bank / e-wallet harus 2-40 karakter.' };
  if (!/^\d{5,25}$/.test(rek)) return { error: 'Nomor rekening harus berupa angka (5-25 digit).' };
  if (atas.length > 60) return { error: 'Nama pemilik rekening maksimal 60 karakter.' };
  return { bank: safeText(bank), rek: rek, atas: safeText(atas) };
}

function createAccount(ss, userId, bank, rek, atas, isPrimary) {
  const id = newId('ACC');
  sheetOf(ss, 'Accounts').appendRow([id, userId, bank, rek, atas, !!isPrimary, new Date().toISOString()]);
  return id;
}

function readAccounts(ss, userId) {
  const data = sheetOf(ss, 'Accounts').getDataRange().getValues();
  const out = [];
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][1]) === String(userId)) {
      out.push({
        row: i + 1,
        id: data[i][0],
        nama_bank: data[i][2],
        no_rekening: cleanRek(data[i][3]),
        atas_nama: data[i][4] || '',
        is_primary: isTrue(data[i][5])
      });
    }
  }
  return out;
}

// Untuk user lama yang belum punya data di sheet Accounts: pindahkan dari sheet Users
function listAccounts(ss, userId) {
  let accs = readAccounts(ss, userId);
  if (accs.length === 0) {
    const u = findUserById(ss, userId);
    if (u && u.v[6] !== 'admin' && String(u.v[4]).trim() && cleanRek(u.v[5]).trim()) {
      createAccount(ss, userId, u.v[4], cleanRek(u.v[5]), u.v[1], true);
      accs = readAccounts(ss, userId);
    }
  }
  return accs;
}

function getPrimaryAccount(ss, userId) {
  const accs = listAccounts(ss, userId);
  return accs.filter(function (a) { return a.is_primary; })[0] || accs[0] || null;
}

function publicAccounts(accs) {
  return accs.map(function (a) {
    return { id: a.id, nama_bank: a.nama_bank, no_rekening: a.no_rekening, atas_nama: a.atas_nama, is_primary: a.is_primary };
  });
}

function setPrimaryFlag(ss, userId, accountId) {
  const sheet = sheetOf(ss, 'Accounts');
  readAccounts(ss, userId).forEach(function (a) {
    sheet.getRange(a.row, 6).setValue(a.id === accountId);
  });
}

// Pastikan tepat satu rekening utama & cerminkan ke sheet Users
function syncUserPrimary(ss, userId) {
  let accs = readAccounts(ss, userId);
  const prims = accs.filter(function (a) { return a.is_primary; });
  if (accs.length && prims.length !== 1) {
    setPrimaryFlag(ss, userId, (prims[0] || accs[0]).id);
    accs = readAccounts(ss, userId);
  }
  const prim = accs.filter(function (a) { return a.is_primary; })[0] || null;
  const u = findUserById(ss, userId);
  if (u) {
    sheetOf(ss, 'Users').getRange(u.row, 5, 1, 2)
      .setValues([[prim ? prim.nama_bank : '', prim ? prim.no_rekening : '']]);
  }
  return accs;
}

function accountResult(ss, userId, message) {
  const accs = syncUserPrimary(ss, userId);
  return { status: 'success', message: message, accounts: publicAccounts(accs) };
}

function countPendingPhotos(ss, userId) {
  const data = sheetOf(ss, 'Photos').getDataRange().getValues();
  let n = 0;
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][1]) === String(userId) && data[i][9] === 'Menunggu ACC') n++;
  }
  return n;
}

function addAccount(ss, auth, p) {
  if (auth.role === 'admin') return { status: 'error', message: 'Akun admin tidak memerlukan rekening.' };
  const acc = validateAccount(p, auth.nama);
  if (acc.error) return { status: 'error', message: acc.error };

  const existing = listAccounts(ss, auth.id);
  if (existing.length >= MAX_ACCOUNTS) {
    return { status: 'error', message: 'Maksimal ' + MAX_ACCOUNTS + ' rekening per akun.' };
  }
  const dup = existing.some(function (a) {
    return a.no_rekening === acc.rek && String(a.nama_bank).toLowerCase() === acc.bank.toLowerCase();
  });
  if (dup) return { status: 'error', message: 'Rekening tersebut sudah ada.' };

  const makePrimary = existing.length === 0 || isTrue(p.jadikan_utama);
  const id = createAccount(ss, auth.id, acc.bank, acc.rek, acc.atas, false);
  if (makePrimary) setPrimaryFlag(ss, auth.id, id);
  return accountResult(ss, auth.id, 'Rekening berhasil ditambahkan.');
}

function findOwnedAccount(ss, userId, accountId) {
  return readAccounts(ss, userId).filter(function (a) { return String(a.id) === String(accountId); })[0] || null;
}

function updateAccount(ss, auth, p) {
  const acc = findOwnedAccount(ss, auth.id, p.account_id);
  if (!acc) return { status: 'error', message: 'Rekening tidak ditemukan.' };
  const v = validateAccount(p, auth.nama);
  if (v.error) return { status: 'error', message: v.error };

  sheetOf(ss, 'Accounts').getRange(acc.row, 3, 1, 3).setValues([[v.bank, v.rek, v.atas]]);
  if (isTrue(p.jadikan_utama)) setPrimaryFlag(ss, auth.id, acc.id);
  return accountResult(ss, auth.id, 'Rekening berhasil diperbarui.');
}

function deleteAccount(ss, auth, p) {
  const accs = listAccounts(ss, auth.id);
  const acc = accs.filter(function (a) { return String(a.id) === String(p.account_id); })[0];
  if (!acc) return { status: 'error', message: 'Rekening tidak ditemukan.' };

  if (accs.length === 1 && countPendingPhotos(ss, auth.id) > 0) {
    return { status: 'error', message: 'Tidak bisa menghapus rekening terakhir selama masih ada foto yang menunggu ACC. Tambahkan rekening lain dulu.' };
  }
  sheetOf(ss, 'Accounts').deleteRow(acc.row);
  return accountResult(ss, auth.id, 'Rekening berhasil dihapus.');
}

function setPrimaryAccount(ss, auth, p) {
  const acc = findOwnedAccount(ss, auth.id, p.account_id);
  if (!acc) return { status: 'error', message: 'Rekening tidak ditemukan.' };
  setPrimaryFlag(ss, auth.id, acc.id);
  return accountResult(ss, auth.id, 'Rekening pembayaran diganti ke ' + acc.nama_bank + '.');
}

// Peta rekening aktif semua user (dipakai admin di dashboard)
function primaryAccountMap(ss) {
  const data = sheetOf(ss, 'Accounts').getDataRange().getValues();
  const prim = {}, first = {};
  for (let i = 1; i < data.length; i++) {
    const uid = String(data[i][1]);
    const a = { nama_bank: data[i][2], no_rekening: cleanRek(data[i][3]), atas_nama: data[i][4] || '' };
    if (!first[uid]) first[uid] = a;
    if (isTrue(data[i][5])) prim[uid] = a;
  }
  Object.keys(first).forEach(function (k) { if (!prim[k]) prim[k] = first[k]; });
  return prim;
}

// ---------------------------------------------------------------------
//  VERIFIKASI WAJAH
// ---------------------------------------------------------------------
function verifyFace(ss, auth, p) {
  if (!p.faceBase64) {
    return { status: 'error', message: 'Foto selfie verifikasi wajah wajib diambil.' };
  }
  const faceUrl = saveBase64ToDrive(
    p.faceBase64,
    p.faceMime || 'image/jpeg',
    'SELFIE_' + auth.id + '_' + Date.now() + '.jpg',
    FACE_FOLDER_NAME,
    PROP_KEY_FACE_FOLDER_ID
  );
  sheetOf(ss, 'Users').getRange(auth.row, 8, 1, 3).setValues([[true, faceUrl, new Date().toISOString()]]);

  return {
    status: 'success',
    message: 'Verifikasi wajah berhasil! Anda sekarang dapat mengunggah dan menjual foto.',
    face_photo_url: faceUrl,
    face_verified: true
  };
}

function getUserFaceStatus(ss, userId) {
  const u = findUserById(ss, userId);
  if (!u) return { verified: false, face_photo_url: '' };
  return {
    verified: u.v[6] === 'admin' ? true : isTrue(u.v[7]),
    face_photo_url: u.v[8] || ''
  };
}

// ---------------------------------------------------------------------
//  FOTO
// ---------------------------------------------------------------------
function uploadPhoto(ss, auth, p) {
  const face = getUserFaceStatus(ss, auth.id);
  if (!face.verified) {
    return { status: 'error', message: 'Anda harus verifikasi wajah terlebih dahulu sebelum mengunggah foto!' };
  }

  const prim = getPrimaryAccount(ss, auth.id);
  if (!prim) {
    return { status: 'error', message: 'Tambahkan rekening pembayaran terlebih dahulu di menu Profil.' };
  }

  const judul = String(p.judul || '').trim();
  if (!judul) return { status: 'error', message: 'Judul foto wajib diisi.' };

  let imageUrl = '';
  if (p.base64Data) {
    imageUrl = saveBase64ToDrive(
      p.base64Data,
      p.mimeType || 'image/jpeg',
      'IMG_' + Date.now() + '_' + safeFileName(p.fileName),
      FOLDER_NAME,
      PROP_KEY_FOLDER_ID
    );
  } else if (p.imageUrl) {
    imageUrl = p.imageUrl;
  } else {
    return { status: 'error', message: 'File foto tidak ditemukan.' };
  }

  // user_bank/user_rek hanya snapshot awal; saat ACC dipakai rekening aktif terbaru
  sheetOf(ss, 'Photos').appendRow([
    'FTO-' + Date.now(),
    auth.id,
    auth.nama,
    prim.nama_bank,
    prim.no_rekening,
    safeText(judul),
    0,
    imageUrl,
    face.face_photo_url,
    'Menunggu ACC',
    0,
    '',
    new Date().toISOString(),
    ''
  ]);

  return { status: 'success', message: 'Foto berhasil diunggah! Menunggu ACC dan penentuan pembayaran oleh admin.' };
}

function getDashboard(ss, auth) {
  const isAdmin = auth.role === 'admin';
  const face = getUserFaceStatus(ss, auth.id);
  const primMap = isAdmin ? primaryAccountMap(ss) : {};

  const pData = sheetOf(ss, 'Photos').getDataRange().getValues();
  const photos = [];
  for (let i = 1; i < pData.length; i++) {
    if (!pData[i][0]) continue;
    if (!isAdmin && String(pData[i][1]) !== auth.id) continue;

    let bank = pData[i][3], rek = cleanRek(pData[i][4]), atas = '';
    if (isAdmin && pData[i][9] === 'Menunggu ACC') {
      const a = primMap[String(pData[i][1])];
      if (a) { bank = a.nama_bank; rek = a.no_rekening; atas = a.atas_nama; }
    }

    photos.push({
      id: pData[i][0],
      user_id: pData[i][1],
      user_nama: pData[i][2],
      user_bank: bank,
      user_rek: rek,
      user_atas_nama: atas,
      no_account: !(String(bank).trim() && String(rek).trim()),
      judul: pData[i][5],
      harga_diminta: Number(pData[i][6]) || 0,
      image_url: pData[i][7],
      face_photo_url: pData[i][8] || '',
      status: pData[i][9],
      nominal_dibayar: Number(pData[i][10]) || 0,
      catatan_admin: pData[i][11] || '',
      created_at: toIso(pData[i][12]),
      paid_at: toIso(pData[i][13])
    });
  }
  photos.reverse();

  const nData = sheetOf(ss, 'Notifications').getDataRange().getValues();
  const notifications = [];
  for (let i = 1; i < nData.length; i++) {
    if (String(nData[i][1]) === auth.id) {
      notifications.push({
        id: nData[i][0],
        pesan: nData[i][2],
        nominal: Number(nData[i][3]) || 0,
        is_read: isTrue(nData[i][4]),
        created_at: toIso(nData[i][5])
      });
    }
  }
  notifications.reverse();

  return {
    status: 'success',
    photos: photos,
    notifications: notifications,
    accounts: isAdmin ? [] : publicAccounts(syncUserPrimary(ss, auth.id)),
    profile: { nama: auth.nama, email: auth.v[2] },
    chat_unread: chatUnread(ss, auth),
    face_verified: face.verified,
    face_photo_url: face.face_photo_url
  };
}

function findPhotoRow(ss, photoId) {
  const pSheet = sheetOf(ss, 'Photos');
  const pData = pSheet.getDataRange().getValues();
  for (let i = 1; i < pData.length; i++) {
    if (String(pData[i][0]) === String(photoId)) {
      return { sheet: pSheet, row: i + 1, userId: pData[i][1], judul: pData[i][5], status: pData[i][9] };
    }
  }
  return null;
}

function addNotification(ss, userId, pesan, nominal) {
  sheetOf(ss, 'Notifications').appendRow([
    newId('NTF'), userId, pesan, nominal || 0, false, new Date().toISOString()
  ]);
}

function approveAndPay(ss, auth, p) {
  if (auth.role !== 'admin') return { status: 'error', message: 'Hanya admin yang dapat melakukan aksi ini.' };

  const nominal = Number(p.nominal_dibayar);
  if (!nominal || nominal <= 0) {
    return { status: 'error', message: 'Masukkan nominal pembayaran yang valid (lebih dari 0).' };
  }

  const photo = findPhotoRow(ss, p.photo_id);
  if (!photo) return { status: 'error', message: 'Foto tidak ditemukan.' };
  if (photo.status !== 'Menunggu ACC') {
    return { status: 'error', message: 'Foto ini sudah diproses sebelumnya (' + photo.status + ').' };
  }

  const acc = getPrimaryAccount(ss, photo.userId);
  if (!acc) return { status: 'error', message: 'Penjual belum memiliki rekening pembayaran aktif.' };

  photo.sheet.getRange(photo.row, 4, 1, 2).setValues([[acc.nama_bank, acc.no_rekening]]);
  photo.sheet.getRange(photo.row, 10, 1, 3).setValues([[
    'Terjual & Dibayar',
    nominal,
    safeText(p.catatan_admin || 'Pembayaran telah ditransfer ke rekening terdaftar.')
  ]]);
  photo.sheet.getRange(photo.row, 14).setValue(new Date().toISOString());

  const masked = '****' + String(acc.no_rekening).slice(-4);
  addNotification(
    ss,
    photo.userId,
    'Foto "' + photo.judul + '" telah di-ACC & TERJUAL! Pembayaran sebesar Rp ' +
      nominal.toLocaleString('id-ID') + ' telah dikirim ke rekening ' + acc.nama_bank + ' ' + masked + '.',
    nominal
  );

  return { status: 'success', message: 'Foto di-ACC, ditandai terbayar & notifikasi terkirim ke user.' };
}

function rejectPhoto(ss, auth, p) {
  if (auth.role !== 'admin') return { status: 'error', message: 'Hanya admin yang dapat melakukan aksi ini.' };

  const alasan = String(p.catatan_admin || '').trim();
  if (!alasan) return { status: 'error', message: 'Alasan tidak ACC wajib diisi oleh admin.' };

  const photo = findPhotoRow(ss, p.photo_id);
  if (!photo) return { status: 'error', message: 'Foto tidak ditemukan.' };
  if (photo.status !== 'Menunggu ACC') {
    return { status: 'error', message: 'Foto ini sudah diproses sebelumnya (' + photo.status + ').' };
  }

  photo.sheet.getRange(photo.row, 10).setValue('Ditolak');
  photo.sheet.getRange(photo.row, 12).setValue(safeText(alasan));

  addNotification(ss, photo.userId, 'Foto "' + photo.judul + '" TIDAK DI-ACC. Alasan admin: ' + alasan, 0);
  return { status: 'success', message: 'Foto ditolak & alasan berhasil dikirim ke user.' };
}

function markNotifRead(ss, auth) {
  const nSheet = sheetOf(ss, 'Notifications');
  const nData = nSheet.getDataRange().getValues();
  for (let i = 1; i < nData.length; i++) {
    if (String(nData[i][1]) === auth.id && !isTrue(nData[i][4])) {
      nSheet.getRange(i + 1, 5).setValue(true);
    }
  }
  return { status: 'success' };
}

// ---------------------------------------------------------------------
//  CHAT USER <-> ADMIN
// ---------------------------------------------------------------------
// Setiap user punya satu "thread" (thread_user_id = id user). Admin bisa membalas semua thread.

function chatUnread(ss, auth) {
  const data = sheetOf(ss, 'Messages').getDataRange().getValues();
  let n = 0;
  for (let i = 1; i < data.length; i++) {
    if (isTrue(data[i][7])) continue;
    if (auth.role === 'admin') {
      if (data[i][2] === 'user') n++;
    } else if (String(data[i][1]) === auth.id && data[i][2] === 'admin') {
      n++;
    }
  }
  return n;
}

function resolveThreadId(auth, p) {
  return auth.role === 'admin' ? String(p.thread_user_id || '') : auth.id;
}

function getChat(ss, auth, p) {
  const threadId = resolveThreadId(auth, p);
  if (!threadId) return { status: 'error', message: 'Percakapan tidak dipilih.' };

  const owner = findUserById(ss, threadId);
  if (!owner) return { status: 'error', message: 'User tidak ditemukan.' };

  const titles = {};
  const pData = sheetOf(ss, 'Photos').getDataRange().getValues();
  for (let i = 1; i < pData.length; i++) {
    if (String(pData[i][1]) === threadId) titles[String(pData[i][0])] = pData[i][5];
  }

  const data = sheetOf(ss, 'Messages').getDataRange().getValues();
  const myRole = auth.role === 'admin' ? 'admin' : 'user';
  const messages = [];
  let unread = 0;
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][1]) !== threadId) continue;
    const isRead = isTrue(data[i][7]);
    if (data[i][2] !== myRole && !isRead) unread++;
    messages.push({
      id: data[i][0],
      sender_role: data[i][2],
      sender_nama: data[i][3],
      kategori: data[i][4] || '',
      photo_id: data[i][5] || '',
      photo_judul: titles[String(data[i][5])] || '',
      pesan: data[i][6],
      is_read: isRead,
      created_at: toIso(data[i][8])
    });
  }

  return { status: 'success', thread_user_id: threadId, thread_nama: owner.v[1], messages: messages, unread: unread };
}

function getChatThreads(ss, auth) {
  if (auth.role !== 'admin') return { status: 'error', message: 'Hanya admin yang dapat melihat daftar chat.' };

  const users = {};
  const uData = sheetOf(ss, 'Users').getDataRange().getValues();
  for (let i = 1; i < uData.length; i++) users[String(uData[i][0])] = uData[i][1];

  const data = sheetOf(ss, 'Messages').getDataRange().getValues();
  const map = {};
  for (let i = 1; i < data.length; i++) {
    const tid = String(data[i][1]);
    if (!tid) continue;
    const t = map[tid] || (map[tid] = {
      user_id: tid, nama: users[tid] || '(user dihapus)', last_message: '', last_at: '', last_sender: '', unread: 0, _ts: 0
    });
    const iso = toIso(data[i][8]);
    const ts = new Date(iso).getTime() || 0;
    if (ts >= t._ts) {
      t._ts = ts;
      t.last_message = String(data[i][6]).slice(0, 80);
      t.last_at = iso;
      t.last_sender = data[i][2];
    }
    if (data[i][2] === 'user' && !isTrue(data[i][7])) t.unread++;
  }

  const threads = Object.keys(map).map(function (k) { return map[k]; })
    .sort(function (a, b) { return b._ts - a._ts; })
    .map(function (t) { delete t._ts; return t; });

  return { status: 'success', threads: threads, chat_unread: chatUnread(ss, auth) };
}

function sendChat(ss, auth, p) {
  const threadId = resolveThreadId(auth, p);
  if (!threadId) return { status: 'error', message: 'Percakapan tidak dipilih.' };
  if (!findUserById(ss, threadId)) return { status: 'error', message: 'User tidak ditemukan.' };

  const pesan = String(p.pesan || '').trim();
  if (!pesan) return { status: 'error', message: 'Pesan tidak boleh kosong.' };
  if (pesan.length > MAX_CHAT_LEN) return { status: 'error', message: 'Pesan maksimal ' + MAX_CHAT_LEN + ' karakter.' };

  let kategori = '';
  if (auth.role !== 'admin') {
    kategori = String(p.kategori || '');
    if (CHAT_CATEGORIES.indexOf(kategori) === -1) kategori = 'Lainnya';
  }

  let photoId = '';
  if (p.photo_id && auth.role !== 'admin') {
    const photo = findPhotoRow(ss, p.photo_id);
    if (!photo || String(photo.userId) !== threadId) {
      return { status: 'error', message: 'Foto referensi tidak valid.' };
    }
    photoId = photo.sheet.getRange(photo.row, 1).getValue();
  }

  sheetOf(ss, 'Messages').appendRow([
    newId('MSG'),
    threadId,
    auth.role === 'admin' ? 'admin' : 'user',
    auth.nama,
    kategori,
    photoId,
    safeText(pesan),
    false,
    new Date().toISOString()
  ]);

  return { status: 'success', message: 'Pesan terkirim.' };
}

function markChatRead(ss, auth, p) {
  const threadId = resolveThreadId(auth, p);
  if (!threadId) return { status: 'error', message: 'Percakapan tidak dipilih.' };

  const sheet = sheetOf(ss, 'Messages');
  const data = sheet.getDataRange().getValues();
  const myRole = auth.role === 'admin' ? 'admin' : 'user';
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][1]) === threadId && data[i][2] !== myRole && !isTrue(data[i][7])) {
      sheet.getRange(i + 1, 8).setValue(true);
    }
  }
  return { status: 'success', chat_unread: chatUnread(ss, auth) };
}
