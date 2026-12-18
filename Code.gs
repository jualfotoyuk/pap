// =====================================================================
//  JualFoto - Backend Google Apps Script
//  Otomatis membuat: Spreadsheet database (3 sheet) + 2 folder Google Drive
//  Cocok dengan index.html (action: register, login, verifyFace, uploadPhoto,
//  getDashboard, approveAndPay, rejectPhoto, markNotifRead)
// =====================================================================

// ================= KONFIGURASI =================
const DB_NAME = 'JualFoto_Database';              // nama spreadsheet (dipakai jika script tidak terikat ke spreadsheet)
const FOLDER_NAME = 'JualFoto_Uploads';           // folder foto jualan
const FACE_FOLDER_NAME = 'JualFoto_VerifikasiWajah'; // folder selfie verifikasi

const PROP_KEY_SS_ID = 'JUALFOTO_SPREADSHEET_ID';
const PROP_KEY_FOLDER_ID = 'JUALFOTO_DRIVE_FOLDER_ID';
const PROP_KEY_FACE_FOLDER_ID = 'JUALFOTO_FACE_FOLDER_ID';

const ADMIN_DEFAULT = {
  id: 'ADM-001',
  nama: 'Admin Utama',
  email: 'admin@jualfoto.com',
  password: 'admin123',
  bank: 'BCA',
  rekening: '0000000000'
};
// ===============================================

// Struktur kolom tiap sheet (URUTAN PENTING, dipakai sebagai indeks di bawah)
const SCHEMA = {
  Users: ['id', 'nama', 'email', 'password', 'nama_bank', 'no_rekening',
          'role', 'face_verified', 'face_photo_url', 'face_verified_at', 'created_at'],
  Photos: ['id', 'user_id', 'user_nama', 'user_bank', 'user_rek', 'judul',
           'harga_diminta', 'image_url', 'face_photo_url', 'status',
           'nominal_dibayar', 'catatan_admin', 'created_at', 'paid_at'],
  Notifications: ['id', 'user_id', 'pesan', 'nominal', 'is_read', 'created_at']
};

// ---------------------------------------------------------------------
//  ENTRY POINT
// ---------------------------------------------------------------------
function doGet(e) {
  return handleRequest(e);
}

function doPost(e) {
  return handleRequest(e);
}

function handleRequest(e) {
  e = e || {};
  const lock = LockService.getScriptLock();
  let locked = false;

  try {
    lock.waitLock(30000);
    locked = true;

    // Otomatis membuat spreadsheet, sheet, header, dan folder Drive bila belum ada
    const ss = ensureSetup();

    let params = {};
    if (e.postData && e.postData.contents) {
      params = JSON.parse(e.postData.contents);
    } else if (e.parameter) {
      params = e.parameter;
    }

    const action = params.action;
    let result;

    switch (action) {
      case undefined:
      case '':
        result = { status: 'success', message: 'JualFoto API aktif. Database & folder Drive siap.' };
        break;
      case 'init':
        result = { status: 'success', message: 'Database & folder Drive siap!' };
        break;
      case 'register':      result = registerUser(ss, params); break;
      case 'login':         result = loginUser(ss, params); break;
      case 'verifyFace':    result = verifyFace(ss, params); break;
      case 'uploadPhoto':   result = uploadPhoto(ss, params); break;
      case 'getDashboard':  result = getDashboard(ss, params); break;
      case 'approveAndPay': result = approveAndPay(ss, params); break;
      case 'rejectPhoto':   result = rejectPhoto(ss, params); break;
      case 'markNotifRead': result = markNotifRead(ss, params); break;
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

// Bisa dijalankan manual dari editor (Run > setupDatabase) untuk memberi izin pertama kali.
function setupDatabase() {
  CacheService.getScriptCache().remove('jualfoto_setup_ok');
  const ss = ensureSetup();
  Logger.log('Spreadsheet: ' + ss.getUrl());
  Logger.log('Folder foto: ' + getOrCreateFolder(FOLDER_NAME, PROP_KEY_FOLDER_ID).getUrl());
  Logger.log('Folder selfie: ' + getOrCreateFolder(FACE_FOLDER_NAME, PROP_KEY_FACE_FOLDER_ID).getUrl());
}

function ensureSetup() {
  const ss = getSpreadsheet();
  const cache = CacheService.getScriptCache();

  if (!cache.get('jualfoto_setup_ok')) {
    initSheets(ss);
    getOrCreateFolder(FOLDER_NAME, PROP_KEY_FOLDER_ID);
    getOrCreateFolder(FACE_FOLDER_NAME, PROP_KEY_FACE_FOLDER_ID);
    cache.put('jualfoto_setup_ok', '1', 300); // cek ulang tiap 5 menit
  }
  return ss;
}

// Memakai spreadsheet yang terikat ke script; jika script berdiri sendiri, buat spreadsheet baru otomatis.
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
  const names = Object.keys(SCHEMA);
  names.forEach(function (name) {
    ensureSheet(ss, name);
  });

  // Hapus "Sheet1" bawaan bila kosong
  const def = ss.getSheetByName('Sheet1') || ss.getSheetByName('Sheet 1') || ss.getSheetByName('Lembar1');
  if (def && def.getLastRow() === 0 && ss.getSheets().length > 1) {
    try { ss.deleteSheet(def); } catch (e) {}
  }

  // Admin default hanya dibuat jika sheet Users belum punya data
  const uSheet = ss.getSheetByName('Users');
  if (uSheet.getLastRow() < 2) {
    const nowIso = new Date().toISOString();
    uSheet.appendRow([
      ADMIN_DEFAULT.id, ADMIN_DEFAULT.nama, ADMIN_DEFAULT.email, ADMIN_DEFAULT.password,
      ADMIN_DEFAULT.bank, ADMIN_DEFAULT.rekening,
      'admin', true, '', nowIso, nowIso
    ]);
  }
}

// Pastikan sheet ada + header sesuai skema + kolom rekening berformat teks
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
  if (!same) {
    sheet.getRange(1, 1, 1, width).setValues([headers]);
  }
  sheet.getRange(1, 1, 1, width).setFontWeight('bold').setBackground('#e0e7ff');
  sheet.setFrozenRows(1);

  // Nomor rekening harus disimpan sebagai teks agar angka 0 di depan tidak hilang
  const rekCol = name === 'Users' ? 6 : (name === 'Photos' ? 5 : 0);
  if (rekCol) {
    const rows = Math.max(sheet.getMaxRows() - 1, 1);
    sheet.getRange(2, rekCol, rows, 1).setNumberFormat('@');
  }
  return sheet;
}

function sheetOf(ss, name) {
  return ss.getSheetByName(name) || ensureSheet(ss, name);
}

// ---------------------------------------------------------------------
//  HELPER
// ---------------------------------------------------------------------
function isTrue(v) {
  return v === true || String(v).toUpperCase() === 'TRUE';
}

function toIso(v) {
  if (v instanceof Date) return v.toISOString();
  return v ? String(v) : '';
}

function cleanRek(v) {
  return String(v == null ? '' : v).replace(/^'/, '');
}

function findUserById(ss, userId) {
  const sheet = sheetOf(ss, 'Users');
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(userId)) {
      return { row: i + 1, v: data[i] };
    }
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
  // Agar bisa tampil di <img> pada aplikasi
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return 'https://drive.google.com/thumbnail?id=' + file.getId() + '&sz=w800';
}

function safeFileName(name) {
  return String(name || 'foto.jpg').replace(/[^\w.\-]+/g, '_');
}

// ---------------------------------------------------------------------
//  AUTH
// ---------------------------------------------------------------------
function registerUser(ss, p) {
  const sheet = sheetOf(ss, 'Users');
  const email = String(p.email || '').trim().toLowerCase();
  const nama = String(p.nama || '').trim();
  const password = String(p.password || '');
  const bank = String(p.nama_bank || '').trim();
  const rek = String(p.no_rekening || '').trim();

  if (!nama || !email || !bank || !rek) {
    return { status: 'error', message: 'Semua data pendaftaran wajib diisi.' };
  }
  if (password.length < 6) {
    return { status: 'error', message: 'Password minimal 6 karakter.' };
  }

  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][2]).toLowerCase() === email) {
      return { status: 'error', message: 'Email sudah terdaftar!' };
    }
  }

  const id = 'USR-' + Date.now();
  sheet.appendRow([
    id, nama, email, password, bank, rek,
    'user', false, '', '', new Date().toISOString()
  ]);

  return { status: 'success', message: 'Pendaftaran berhasil! Silakan login lalu verifikasi wajah.' };
}

function loginUser(ss, p) {
  const sheet = sheetOf(ss, 'Users');
  const data = sheet.getDataRange().getValues();
  const email = String(p.email || '').trim().toLowerCase();
  const password = String(p.password || '');

  for (let i = 1; i < data.length; i++) {
    if (String(data[i][2]).toLowerCase() === email && String(data[i][3]) === password) {
      const role = data[i][6];
      const faceVerified = role === 'admin' ? true : isTrue(data[i][7]);
      return {
        status: 'success',
        user: {
          id: data[i][0],
          nama: data[i][1],
          email: data[i][2],
          nama_bank: data[i][4],
          no_rekening: cleanRek(data[i][5]),
          role: role,
          face_verified: faceVerified,
          face_photo_url: data[i][8] || ''
        }
      };
    }
  }
  return { status: 'error', message: 'Email atau password salah!' };
}

// ---------------------------------------------------------------------
//  VERIFIKASI WAJAH
// ---------------------------------------------------------------------
function verifyFace(ss, p) {
  if (!p.user_id || !p.faceBase64) {
    return { status: 'error', message: 'Foto selfie verifikasi wajah wajib diambil.' };
  }

  const user = findUserById(ss, p.user_id);
  if (!user) {
    return { status: 'error', message: 'Akun user tidak ditemukan.' };
  }

  const faceUrl = saveBase64ToDrive(
    p.faceBase64,
    p.faceMime || 'image/jpeg',
    'SELFIE_' + p.user_id + '_' + Date.now() + '.jpg',
    FACE_FOLDER_NAME,
    PROP_KEY_FACE_FOLDER_ID
  );

  const sheet = sheetOf(ss, 'Users');
  sheet.getRange(user.row, 8, 1, 3).setValues([[true, faceUrl, new Date().toISOString()]]);

  return {
    status: 'success',
    message: 'Verifikasi wajah berhasil! Anda sekarang dapat mengunggah dan menjual foto.',
    face_photo_url: faceUrl,
    face_verified: true
  };
}

function getUserFaceStatus(ss, userId) {
  const user = findUserById(ss, userId);
  if (!user) return { verified: false, face_photo_url: '' };
  const role = user.v[6];
  return {
    verified: role === 'admin' ? true : isTrue(user.v[7]),
    face_photo_url: user.v[8] || ''
  };
}

// ---------------------------------------------------------------------
//  FOTO
// ---------------------------------------------------------------------
function uploadPhoto(ss, p) {
  const user = findUserById(ss, p.user_id);
  if (!user) {
    return { status: 'error', message: 'Akun user tidak ditemukan.' };
  }

  const faceStatus = getUserFaceStatus(ss, p.user_id);
  if (!faceStatus.verified) {
    return { status: 'error', message: 'Anda harus verifikasi wajah terlebih dahulu sebelum mengunggah foto!' };
  }

  const judul = String(p.judul || '').trim();
  if (!judul) {
    return { status: 'error', message: 'Judul foto wajib diisi.' };
  }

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

  const sheet = sheetOf(ss, 'Photos');
  const id = 'FTO-' + Date.now();

  // Data penjual diambil dari database (bukan dari klien) agar tidak bisa dipalsukan.
  // harga_diminta = 0 karena harga ditentukan admin saat ACC & bayar.
  sheet.appendRow([
    id,
    user.v[0],
    user.v[1],
    user.v[4],
    cleanRek(user.v[5]),
    judul,
    0,
    imageUrl,
    faceStatus.face_photo_url,
    'Menunggu ACC',
    0,
    '',
    new Date().toISOString(),
    ''
  ]);

  return { status: 'success', message: 'Foto berhasil diunggah! Menunggu ACC dan penentuan pembayaran oleh admin.' };
}

function getDashboard(ss, p) {
  const user = findUserById(ss, p.user_id);
  if (!user) {
    return { status: 'error', message: 'Akun user tidak ditemukan.' };
  }

  // Role dibaca dari database, bukan dari kiriman klien
  const isAdmin = user.v[6] === 'admin';
  const faceStatus = getUserFaceStatus(ss, p.user_id);

  const pData = sheetOf(ss, 'Photos').getDataRange().getValues();
  const photos = [];
  for (let i = 1; i < pData.length; i++) {
    if (!pData[i][0]) continue;
    if (isAdmin || String(pData[i][1]) === String(p.user_id)) {
      photos.push({
        id: pData[i][0],
        user_id: pData[i][1],
        user_nama: pData[i][2],
        user_bank: pData[i][3],
        user_rek: cleanRek(pData[i][4]),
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
  }
  photos.reverse();

  const nData = sheetOf(ss, 'Notifications').getDataRange().getValues();
  const notifications = [];
  for (let i = 1; i < nData.length; i++) {
    if (String(nData[i][1]) === String(p.user_id)) {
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
    face_verified: faceStatus.verified,
    face_photo_url: faceStatus.face_photo_url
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
    'NTF-' + Date.now() + '-' + Math.floor(Math.random() * 1000),
    userId,
    pesan,
    nominal || 0,
    false,
    new Date().toISOString()
  ]);
}

function approveAndPay(ss, p) {
  const nominal = Number(p.nominal_dibayar);
  if (!nominal || nominal <= 0) {
    return { status: 'error', message: 'Masukkan nominal pembayaran yang valid (lebih dari 0).' };
  }

  const photo = findPhotoRow(ss, p.photo_id);
  if (!photo) return { status: 'error', message: 'Foto tidak ditemukan.' };
  if (photo.status !== 'Menunggu ACC') {
    return { status: 'error', message: 'Foto ini sudah diproses sebelumnya (' + photo.status + ').' };
  }

  // kolom 10..12 = status, nominal_dibayar, catatan_admin ; kolom 14 = paid_at
  photo.sheet.getRange(photo.row, 10, 1, 3).setValues([[
    'Terjual & Dibayar',
    nominal,
    p.catatan_admin || 'Pembayaran telah ditransfer ke rekening terdaftar.'
  ]]);
  photo.sheet.getRange(photo.row, 14).setValue(new Date().toISOString());

  const formatRp = 'Rp ' + nominal.toLocaleString('id-ID');
  addNotification(
    ss,
    photo.userId,
    'Foto "' + photo.judul + '" telah di-ACC & TERJUAL! Pembayaran sebesar ' + formatRp + ' telah dikirim ke rekening Anda.',
    nominal
  );

  return { status: 'success', message: 'Foto di-ACC, ditandai terbayar & notifikasi terkirim ke user.' };
}

function rejectPhoto(ss, p) {
  const alasan = String(p.catatan_admin || '').trim();
  if (!alasan) {
    return { status: 'error', message: 'Alasan tidak ACC wajib diisi oleh admin.' };
  }

  const photo = findPhotoRow(ss, p.photo_id);
  if (!photo) return { status: 'error', message: 'Foto tidak ditemukan.' };
  if (photo.status !== 'Menunggu ACC') {
    return { status: 'error', message: 'Foto ini sudah diproses sebelumnya (' + photo.status + ').' };
  }

  photo.sheet.getRange(photo.row, 10).setValue('Ditolak');
  photo.sheet.getRange(photo.row, 12).setValue(alasan);

  addNotification(
    ss,
    photo.userId,
    'Foto "' + photo.judul + '" TIDAK DI-ACC. Alasan admin: ' + alasan,
    0
  );

  return { status: 'success', message: 'Foto ditolak & alasan berhasil dikirim ke user.' };
}

// ---------------------------------------------------------------------
//  NOTIFIKASI
// ---------------------------------------------------------------------
function markNotifRead(ss, p) {
  const nSheet = sheetOf(ss, 'Notifications');
  const nData = nSheet.getDataRange().getValues();
  for (let i = 1; i < nData.length; i++) {
    if (String(nData[i][1]) === String(p.user_id) && !isTrue(nData[i][4])) {
      nSheet.getRange(i + 1, 5).setValue(true);
    }
  }
  return { status: 'success' };
}
