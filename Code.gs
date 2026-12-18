// ================= KONFIGURASI =================
const FOLDER_NAME = 'JualFoto_Uploads';
const FACE_FOLDER_NAME = 'JualFoto_VerifikasiWajah';
const PROP_KEY_FOLDER_ID = 'JUALFOTO_DRIVE_FOLDER_ID';
const PROP_KEY_FACE_FOLDER_ID = 'JUALFOTO_FACE_FOLDER_ID';
// ===============================================

function doGet(e) {
  return handleRequest(e);
}

function doPost(e) {
  return handleRequest(e);
}

function handleRequest(e) {
  const lock = LockService.getScriptLock();
  lock.tryLock(10000);

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let params = {};

    if (e.postData && e.postData.contents) {
      params = JSON.parse(e.postData.contents);
    } else if (e.parameter) {
      params = e.parameter;
    }

    const action = params.action;
    let result = { status: 'error', message: 'Aksi tidak dikenali' };

    if (action === 'init') {
      initSheets(ss);
      getOrCreateFolder(FOLDER_NAME, PROP_KEY_FOLDER_ID);
      getOrCreateFolder(FACE_FOLDER_NAME, PROP_KEY_FACE_FOLDER_ID);
      result = { status: 'success', message: 'Database & folder Drive siap!' };
    }
    else if (action === 'register') {
      result = registerUser(ss, params);
    }
    else if (action === 'login') {
      result = loginUser(ss, params);
    }
    else if (action === 'verifyFace') {
      result = verifyFace(ss, params);
    }
    else if (action === 'uploadPhoto') {
      result = uploadPhoto(ss, params);
    }
    else if (action === 'getDashboard') {
      result = getDashboard(ss, params);
    }
    else if (action === 'approveAndPay') {
      result = approveAndPay(ss, params);
    }
    else if (action === 'rejectPhoto') {
      result = rejectPhoto(ss, params);
    }
    else if (action === 'markNotifRead') {
      result = markNotifRead(ss, params);
    }

    return ContentService
      .createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ status: 'error', message: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}

function getOrCreateFolder(folderName, propKey) {
  const props = PropertiesService.getScriptProperties();
  const savedId = props.getProperty(propKey);

  if (savedId) {
    try {
      return DriveApp.getFolderById(savedId);
    } catch (e) {}
  }

  const folders = DriveApp.getFoldersByName(folderName);
  const folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(folderName);
  props.setProperty(propKey, folder.getId());
  return folder;
}

function saveBase64ToDrive(base64Data, mimeType, fileName, folderName, propKey) {
  const folder = getOrCreateFolder(folderName, propKey);
  const parts = base64Data.split(',');
  const rawBase64 = parts.length > 1 ? parts[1] : parts[0];
  const byteCharacters = Utilities.base64Decode(rawBase64);
  const blob = Utilities.newBlob(byteCharacters, mimeType || 'image/jpeg', fileName);
  const file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return 'https://drive.google.com/thumbnail?id=' + file.getId() + '&sz=w800';
}

function setupDatabase() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  initSheets(ss);
  getOrCreateFolder(FOLDER_NAME, PROP_KEY_FOLDER_ID);
  getOrCreateFolder(FACE_FOLDER_NAME, PROP_KEY_FACE_FOLDER_ID);
}

function initSheets(ss) {
  let uSheet = ss.getSheetByName('Users') || ss.insertSheet('Users');
  if (uSheet.getLastRow() === 0) {
    uSheet.appendRow([
      'id', 'nama', 'email', 'password', 'nama_bank', 'no_rekening',
      'role', 'face_verified', 'face_photo_url', 'face_verified_at', 'created_at'
    ]);
    uSheet.appendRow([
      'ADM-001', 'Admin Utama', 'admin@jualfoto.com', 'admin123', 'BCA', '0000000000',
      'admin', true, '', new Date().toISOString(), new Date().toISOString()
    ]);
  } else {
    const headers = uSheet.getRange(1, 1, 1, uSheet.getLastColumn()).getValues()[0];
    if (headers.indexOf('face_verified') === -1) {
      uSheet.getRange(1, 8, 1, 3).setValues([['face_verified', 'face_photo_url', 'face_verified_at']]);
    }
  }

  let pSheet = ss.getSheetByName('Photos') || ss.insertSheet('Photos');
  if (pSheet.getLastRow() === 0) {
    pSheet.appendRow([
      'id', 'user_id', 'user_nama', 'user_bank', 'user_rek', 'judul',
      'harga_diminta', 'image_url', 'face_photo_url', 'status',
      'nominal_dibayar', 'catatan_admin', 'created_at', 'paid_at'
    ]);
  }

  let nSheet = ss.getSheetByName('Notifications') || ss.insertSheet('Notifications');
  if (nSheet.getLastRow() === 0) {
    nSheet.appendRow(['id', 'user_id', 'pesan', 'nominal', 'is_read', 'created_at']);
  }
}

function registerUser(ss, p) {
  const sheet = ss.getSheetByName('Users');
  const data = sheet.getDataRange().getValues();
  const email = (p.email || '').trim().toLowerCase();

  for (let i = 1; i < data.length; i++) {
    if (String(data[i][2]).toLowerCase() === email) {
      return { status: 'error', message: 'Email sudah terdaftar!' };
    }
  }

  const id = 'USR-' + Date.now();
  sheet.appendRow([
    id,
    p.nama,
    email,
    p.password,
    p.nama_bank,
    "'" + p.no_rekening,
    'user',
    false,
    '',
    '',
    new Date().toISOString()
  ]);

  return { status: 'success', message: 'Pendaftaran berhasil! Silakan login lalu verifikasi wajah.' };
}

function loginUser(ss, p) {
  const sheet = ss.getSheetByName('Users');
  const data = sheet.getDataRange().getValues();
  const email = (p.email || '').trim().toLowerCase();
  const password = String(p.password || '');

  for (let i = 1; i < data.length; i++) {
    if (String(data[i][2]).toLowerCase() === email && String(data[i][3]) === password) {
      const role = data[i][6];
      const faceVerified = role === 'admin' ? true : (data[i][7] === true || String(data[i][7]).toUpperCase() === 'TRUE');
      return {
        status: 'success',
        user: {
          id: data[i][0],
          nama: data[i][1],
          email: data[i][2],
          nama_bank: data[i][4],
          no_rekening: String(data[i][5]).replace(/^'/, ''),
          role: role,
          face_verified: faceVerified,
          face_photo_url: data[i][8] || ''
        }
      };
    }
  }
  return { status: 'error', message: 'Email atau password salah!' };
}

function verifyFace(ss, p) {
  if (!p.user_id || !p.faceBase64) {
    return { status: 'error', message: 'Foto selfie verifikasi wajah wajib diambil.' };
  }

  const sheet = ss.getSheetByName('Users');
  const data = sheet.getDataRange().getValues();
  let targetRow = -1;

  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(p.user_id)) {
      targetRow = i + 1;
      break;
    }
  }

  if (targetRow === -1) {
    return { status: 'error', message: 'Akun user tidak ditemukan.' };
  }

  const faceUrl = saveBase64ToDrive(
    p.faceBase64,
    p.faceMime || 'image/jpeg',
    'SELFIE_' + p.user_id + '_' + Date.now() + '.jpg',
    FACE_FOLDER_NAME,
    PROP_KEY_FACE_FOLDER_ID
  );

  const nowIso = new Date().toISOString();
  sheet.getRange(targetRow, 8).setValue(true);
  sheet.getRange(targetRow, 9).setValue(faceUrl);
  sheet.getRange(targetRow, 10).setValue(nowIso);

  return {
    status: 'success',
    message: 'Verifikasi wajah berhasil! Anda sekarang dapat mengunggah dan menjual foto.',
    face_photo_url: faceUrl,
    face_verified: true
  };
}

function getUserFaceStatus(ss, userId) {
  const sheet = ss.getSheetByName('Users');
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(userId)) {
      const role = data[i][6];
      const verified = role === 'admin' ? true : (data[i][7] === true || String(data[i][7]).toUpperCase() === 'TRUE');
      return { verified: verified, face_photo_url: data[i][8] || '' };
    }
  }
  return { verified: false, face_photo_url: '' };
}

function uploadPhoto(ss, p) {
  const faceStatus = getUserFaceStatus(ss, p.user_id);
  if (!faceStatus.verified) {
    return { status: 'error', message: 'Anda harus verifikasi wajah terlebih dahulu sebelum mengunggah foto!' };
  }

  let imageUrl = '';
  if (p.base64Data) {
    imageUrl = saveBase64ToDrive(
      p.base64Data,
      p.mimeType || 'image/jpeg',
      'IMG_' + Date.now() + '_' + (p.fileName || 'foto.jpg'),
      FOLDER_NAME,
      PROP_KEY_FOLDER_ID
    );
  } else if (p.imageUrl) {
    imageUrl = p.imageUrl;
  }

  const sheet = ss.getSheetByName('Photos');
  const id = 'FTO-' + Date.now();
  // harga_diminta diset 0 karena harga ditentukan sepenuhnya oleh admin saat ACC & bayar
  sheet.appendRow([
    id,
    p.user_id,
    p.user_nama,
    p.user_bank,
    "'" + p.user_rek,
    p.judul,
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
  const faceStatus = getUserFaceStatus(ss, p.user_id);
  const pSheet = ss.getSheetByName('Photos');
  const pData = pSheet.getDataRange().getValues();
  const photos = [];

  for (let i = 1; i < pData.length; i++) {
    if (p.role === 'admin' || String(pData[i][1]) === String(p.user_id)) {
      photos.push({
        id: pData[i][0],
        user_id: pData[i][1],
        user_nama: pData[i][2],
        user_bank: pData[i][3],
        user_rek: String(pData[i][4]).replace(/^'/, ''),
        judul: pData[i][5],
        harga_diminta: Number(pData[i][6]),
        image_url: pData[i][7],
        face_photo_url: pData[i][8] || '',
        status: pData[i][9],
        nominal_dibayar: Number(pData[i][10]),
        catatan_admin: pData[i][11] || '',
        created_at: pData[i][12],
        paid_at: pData[i][13]
      });
    }
  }
  photos.reverse();

  const nSheet = ss.getSheetByName('Notifications');
  const nData = nSheet.getDataRange().getValues();
  const notifications = [];

  for (let i = 1; i < nData.length; i++) {
    if (String(nData[i][1]) === String(p.user_id)) {
      notifications.push({
        id: nData[i][0],
        pesan: nData[i][2],
        nominal: Number(nData[i][3]),
        is_read: nData[i][4] === true || nData[i][4] === 'TRUE',
        created_at: nData[i][5]
      });
    }
  }
  notifications.reverse();

  return {
    status: 'success',
    photos,
    notifications,
    face_verified: faceStatus.verified,
    face_photo_url: faceStatus.face_photo_url
  };
}

function approveAndPay(ss, p) {
  const nominal = Number(p.nominal_dibayar);
  if (!nominal || nominal <= 0) {
    return { status: 'error', message: 'Masukkan nominal pembayaran yang valid (lebih dari 0).' };
  }

  const pSheet = ss.getSheetByName('Photos');
  const pData = pSheet.getDataRange().getValues();
  let targetRow = -1;
  let photoUserId = '';
  let photoJudul = '';

  for (let i = 1; i < pData.length; i++) {
    if (String(pData[i][0]) === String(p.photo_id)) {
      targetRow = i + 1;
      photoUserId = pData[i][1];
      photoJudul = pData[i][5];
      break;
    }
  }

  if (targetRow === -1) return { status: 'error', message: 'Foto tidak ditemukan.' };

  pSheet.getRange(targetRow, 10).setValue('Terjual & Dibayar');
  pSheet.getRange(targetRow, 11).setValue(nominal);
  pSheet.getRange(targetRow, 12).setValue(p.catatan_admin || 'Pembayaran telah ditransfer ke rekening terdaftar.');
  pSheet.getRange(targetRow, 14).setValue(new Date().toISOString());

  const nSheet = ss.getSheetByName('Notifications');
  const formatRp = 'Rp ' + nominal.toLocaleString('id-ID');
  nSheet.appendRow([
    'NTF-' + Date.now(),
    photoUserId,
    `Foto "${photoJudul}" telah di-ACC & TERJUAL! Pembayaran sebesar ${formatRp} telah dikirim ke rekening Anda.`,
    nominal,
    false,
    new Date().toISOString()
  ]);

  return { status: 'success', message: 'Foto di-ACC, ditandai terbayar & notifikasi terkirim ke user.' };
}

function rejectPhoto(ss, p) {
  const alasan = String(p.catatan_admin || '').trim();
  if (!alasan) {
    return { status: 'error', message: 'Alasan tidak ACC wajib diisi oleh admin.' };
  }

  const pSheet = ss.getSheetByName('Photos');
  const pData = pSheet.getDataRange().getValues();
  let targetRow = -1;
  let photoUserId = '';
  let photoJudul = '';

  for (let i = 1; i < pData.length; i++) {
    if (String(pData[i][0]) === String(p.photo_id)) {
      targetRow = i + 1;
      photoUserId = pData[i][1];
      photoJudul = pData[i][5];
      break;
    }
  }

  if (targetRow === -1) return { status: 'error', message: 'Foto tidak ditemukan.' };

  pSheet.getRange(targetRow, 10).setValue('Ditolak');
  pSheet.getRange(targetRow, 12).setValue(alasan);

  const nSheet = ss.getSheetByName('Notifications');
  nSheet.appendRow([
    'NTF-' + Date.now(),
    photoUserId,
    `Foto "${photoJudul}" TIDAK DI-ACC. Alasan admin: ${alasan}`,
    0,
    false,
    new Date().toISOString()
  ]);

  return { status: 'success', message: 'Foto ditolak & alasan berhasil dikirim ke user.' };
}

function markNotifRead(ss, p) {
  const nSheet = ss.getSheetByName('Notifications');
  const nData = nSheet.getDataRange().getValues();
  for (let i = 1; i < nData.length; i++) {
    if (String(nData[i][1]) === String(p.user_id)) {
      nSheet.getRange(i + 1, 5).setValue(true);
    }
  }
  return { status: 'success' };
}
