/**
 * Code.gs - SIPILKADES Desa Sampang 2027 (Full CRUD Manajemen Petugas + Keamanan Login)
 */
const SPREADSHEET_ID = '1sjSG0DbJdNiWZG0tGvVarTihckCa4OKLL0N9b_8omYA'; // <-- Ganti dengan ID Google Sheets Anda

const SHEET_DPS = 'DPS';
const SHEET_KANDIDAT = 'Kandidat';
const SHEET_PETUGAS = 'Petugas';
const DEFAULT_CENTER = { lat: -7.5625, lng: 109.1985 };

function getDb_() {
  if (SPREADSHEET_ID && SPREADSHEET_ID !== 'TEMPEL_ID_SPREADSHEET_ANDA_DI_SINI') {
    return SpreadsheetApp.openById(SPREADSHEET_ID);
  }
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (!active) {
    throw new Error('ID Spreadsheet belum diisi di baris 4 Code.gs!');
  }
  return active;
}

function doGet(e) {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('SIPILKADES Desa Sampang 2027')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no');
}

function loginUser(username, pin) {
  try {
    const ss = getDb_();
    const sheet = ss.getSheetByName(SHEET_PETUGAS);
    if (!sheet) {
      return { success: false, message: 'Sheet "Petugas" tidak ditemukan di Spreadsheet.' };
    }

    const data = sheet.getDataRange().getDisplayValues();
    const uInput = String(username || '').trim().toLowerCase();
    const pInput = String(pin || '').trim();

    for (let i = 1; i < data.length; i++) {
      const rowUser = String(data[i][0]).trim().toLowerCase();
      const rowPin = String(data[i][1]).trim();
      if (rowUser === uInput && rowPin === pInput) {
        const userObj = {
          username: data[i][0].trim(),
          nama: data[i][2].trim(),
          role: String(data[i][3]).trim().toUpperCase(),
          wilayah_rw: String(data[i][4]).trim()
        };
        const initData = getInitialAppData(userObj);
        return { success: true, user: userObj, data: initData };
      }
    }
    return { success: false, message: 'Username atau PIN yang Anda masukkan salah!' };
  } catch (err) {
    return { success: false, message: 'Error: ' + err.message };
  }
}

function getInitialAppData(userObj) {
  const ss = getDb_();

  const kandSheet = ss.getSheetByName(SHEET_KANDIDAT);
  const kandRaw = kandSheet ? kandSheet.getDataRange().getDisplayValues() : [];
  const kandidat = [];
  for (let i = 1; i < kandRaw.length; i++) {
    if (kandRaw[i][0]) {
      kandidat.push({
        id: kandRaw[i][0].trim(),
        no_urut: kandRaw[i][1].trim(),
        nama: kandRaw[i][2].trim(),
        warna: kandRaw[i][3].trim() || '#64748b'
      });
    }
  }

  const sheet = ss.getSheetByName(SHEET_DPS);
  if (!sheet) throw new Error('Sheet "DPS" tidak ditemukan.');
  const values = sheet.getDataRange().getDisplayValues();

  const voters = [];
  const filterRw = (userObj.role !== 'ADMIN' && userObj.wilayah_rw !== 'ALL') ? userObj.wilayah_rw : null;

  for (let i = 1; i < values.length; i++) {
    const r = values[i];
    if (!r[0]) continue;
    if (filterRw && r[13] !== filterRw) continue;

    voters.push({
      row: i + 1,
      no: Number(r[0]),
      hh: r[1],
      nama: r[2],
      usia: Number(r[7]) || 0,
      kat_usia: r[8],
      jk: r[10],
      alamat: r[11],
      rt: r[12],
      rw: r[13],
      calon: r[14],
      mantap: r[15],
      hadir: r[16],
      lat: r[17] ? parseFloat(r[17]) : null,
      lng: r[18] ? parseFloat(r[18]) : null
    });
  }

  let petugasList = [];
  if (userObj.role === 'ADMIN') {
    petugasList = getPetugasList_(ss);
  }

  return {
    kandidat: kandidat,
    voters: voters,
    petugas: petugasList,
    center: DEFAULT_CENTER
  };
}

function getPetugasList_(ss) {
  const sheet = ss.getSheetByName(SHEET_PETUGAS);
  if (!sheet) return [];
  const data = sheet.getDataRange().getDisplayValues();
  const list = [];
  for (let i = 1; i < data.length; i++) {
    if (data[i][0]) {
      list.push({
        row: i + 1,
        username: data[i][0].trim(),
        pin: data[i][1].trim(),
        nama: data[i][2].trim(),
        role: String(data[i][3]).trim().toUpperCase(),
        wilayah_rw: String(data[i][4]).trim()
      });
    }
  }
  return list;
}

/**
 * Validasi apakah pemanggil adalah ADMIN sah
 */
function verifyAdmin_(ss, authUser) {
  if (!authUser || authUser.role !== 'ADMIN') {
    throw new Error('Akses ditolak: Hanya Admin Utama yang diizinkan mengelola akun petugas.');
  }
  const sheet = ss.getSheetByName(SHEET_PETUGAS);
  const data = sheet.getDataRange().getDisplayValues();
  const uTarget = String(authUser.username || '').trim().toLowerCase();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim().toLowerCase() === uTarget && String(data[i][3]).trim().toUpperCase() === 'ADMIN') {
      return sheet;
    }
  }
  throw new Error('Verifikasi kredensial Admin gagal.');
}

/**
 * Tambah atau Edit Akun Petugas (Khusus ADMIN)
 */
function savePetugasAccount(authUser, accountData) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const ss = getDb_();
    const sheet = verifyAdmin_(ss, authUser);

    const newUsername = String(accountData.username || '').trim();
    const newPin = String(accountData.pin || '').trim();
    const newNama = String(accountData.nama || '').trim();
    const newRole = String(accountData.role || 'SURVEYOR').trim().toUpperCase();
    const newWilayah = newRole === 'ADMIN' ? 'ALL' : String(accountData.wilayah_rw || '001').trim();
    const editRow = Number(accountData.row || 0);

    if (!newUsername || !newPin || !newNama) {
      return { success: false, message: 'Username, PIN, dan Nama Petugas wajib diisi!' };
    }
    if (newUsername.indexOf(' ') !== -1) {
      return { success: false, message: 'Username tidak boleh mengandung spasi.' };
    }

    const existing = getPetugasList_(ss);
    const duplicate = existing.find(function(p) {
      return p.username.toLowerCase() === newUsername.toLowerCase() && p.row !== editRow;
    });
    if (duplicate) {
      return { success: false, message: 'Username "' + newUsername + '" sudah digunakan oleh petugas lain!' };
    }

    if (editRow >= 2) {
      const range = sheet.getRange(editRow, 1, 1, 5);
      range.setNumberFormat('@');
      range.setValues([[newUsername, newPin, newNama, newRole, newWilayah]]);
    } else {
      const nextRow = sheet.getLastRow() + 1;
      const range = sheet.getRange(nextRow, 1, 1, 5);
      range.setNumberFormat('@');
      range.setValues([[newUsername, newPin, newNama, newRole, newWilayah]]);
    }

    SpreadsheetApp.flush();
    return {
      success: true,
      message: editRow >= 2 ? 'Akun petugas berhasil diperbarui!' : 'Akun petugas baru berhasil ditambahkan!',
      petugas: getPetugasList_(ss)
    };
  } catch (err) {
    return { success: false, message: err.message };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Hapus Akun Petugas (Khusus ADMIN)
 */
function deletePetugasAccount(authUser, targetRow) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const ss = getDb_();
    const sheet = verifyAdmin_(ss, authUser);
    const rowNum = Number(targetRow);

    if (rowNum < 2) {
      return { success: false, message: 'Baris akun tidak valid.' };
    }

    const targetUser = String(sheet.getRange(rowNum, 1).getDisplayValue()).trim().toLowerCase();
    if (targetUser === String(authUser.username).trim().toLowerCase()) {
      return { success: false, message: 'Anda tidak dapat menghapus akun Admin yang sedang digunakan login!' };
    }

    sheet.deleteRow(rowNum);
    SpreadsheetApp.flush();

    return {
      success: true,
      message: 'Akun petugas berhasil dihapus!',
      petugas: getPetugasList_(ss)
    };
  } catch (err) {
    return { success: false, message: err.message };
  } finally {
    lock.releaseLock();
  }
}

function saveHouseholdSurvey(payload) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    const ss = getDb_();
    const sheet = ss.getSheetByName(SHEET_DPS);
    const timestamp = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd HH:mm:ss');

    const latVal = (payload.lat !== null && payload.lat !== '') ? Number(payload.lat) : '';
    const lngVal = (payload.lng !== null && payload.lng !== '') ? Number(payload.lng) : '';
    const surveyorName = String(payload.surveyor || 'Petugas');

    payload.members.forEach(function(m) {
      const rowNum = Number(m.row);
      if (rowNum >= 2) {
        sheet.getRange(rowNum, 15, 1, 7).setValues([[
          m.calon || '',
          m.mantap || '',
          m.hadir || '',
          latVal,
          lngVal,
          surveyorName,
          timestamp
        ]]);
      }
    });

    SpreadsheetApp.flush();
    return {
      success: true,
      timestamp: timestamp,
      message: 'Berhasil menyimpan data ' + payload.members.length + ' pemilih!'
    };
  } catch (err) {
    return { success: false, message: 'Gagal menyimpan: ' + err.message };
  } finally {
    lock.releaseLock();
  }
}

function refreshServerData(userObj) {
  return getInitialAppData(userObj);
}
