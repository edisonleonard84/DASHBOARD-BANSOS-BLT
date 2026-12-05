// Nama Sheet sesuai struktur database Anda
const SHEET_DB = 'db_wvi_01';
const SHEET_DANOM = 'kode_danom';
const SHEET_USER = 'user';
const REGISTRATION_SESSION_TTL = 21600;
const DASHBOARD_SESSION_TTL = 21600;
const PAYOUT_SESSION_TTL = 21600;
const PAYOUT_ALLOWED_ROLES = new Set(['petugas']);
const FAILED_ENTRY_ALLOWED_ROLES = new Set(['super_user', 'admin.pos']);
const FAILED_PAYMENT_REASONS = new Set(['Meninggal Dunia', 'Diluar Kota', 'Penerima Menolak']);
const PAYOUT_DRIVE_PARENT_FOLDER_ID = '107H6-VKJiMpG9698MEzHs6ms5as2Kprt';

function doGet(e) {
  return ContentService.createTextOutput(JSON.stringify({ status: 'API Aktif' }))
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  try {
    const req = JSON.parse(e.postData.contents);
    const action = req.action;
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    if (action === 'payoutLogin') {
      return jsonResponse(loginPayoutUser(ss, req));
    }

    if (action === 'payoutFindKpm') {
      return jsonResponse(findPayoutKpm(ss, req));
    }

    if (action === 'payoutSyncData') {
      return jsonResponse(syncPayoutData(ss, req));
    }

    if (action === 'payoutSubmit') {
      return jsonResponse(submitPayout(ss, req));
    }

    if (action === 'payoutGetDetails') {
      return jsonResponse(getPayoutDetails(ss, req));
    }

    if (action === 'failedEntryFind') {
      return jsonResponse(findFailedEntryKpm(ss, req));
    }

    if (action === 'failedEntrySubmit') {
      return jsonResponse(submitFailedEntry(ss, req));
    }

    if (action === 'findDataResetCandidate') {
      return jsonResponse(findDataResetCandidate(ss, req));
    }

    if (action === 'clearPayoutData') {
      return jsonResponse(clearPayoutData(ss, req));
    }

    if (action === 'payoutLogout') {
      const sessionToken = String(req.sessionToken || '').trim();
      if (sessionToken) CacheService.getScriptCache().remove(payoutSessionKey(sessionToken));
      return jsonResponse({ status: 'success' });
    }

    if (action === 'dashboardLogout') {
      const sessionToken = String(req.dashboardSessionToken || '').trim();
      if (sessionToken) CacheService.getScriptCache().remove(dashboardSessionKey(sessionToken));
      return jsonResponse({ status: 'success' });
    }

    // 1. PROSES LOGIN
    if (action === 'login') {
      const sheet = ss.getSheetByName(SHEET_USER);
      if (!sheet) throw new Error(`Sheet "${SHEET_USER}" tidak ditemukan.`);
      const columns = getUserColumns(sheet);
      const data = sheet.getDataRange().getValues();
      const username = String(req.username || '').trim();
      const password = String(req.password || '').trim();
      
      for (let i = 1; i < data.length; i++) {
        const row = data[i];
        const u = String(row[columns.username] || '').trim();
        const p = String(row[columns.password] || '').trim();
        const role = String(row[columns.role] || '').trim();
        
        if (u === username && p === password) {
          // Ambil daftar program unik dari db_wvi_01 setelah login berhasil
          const programs = getUniquePrograms(ss);
          const sessionToken = role.toLowerCase() === 'super_user'
            ? createRegistrationSession(u)
            : '';
          const dashboardSessionToken = createDashboardSession(u);
          return jsonResponse({ 
            status: 'success', 
            user: {
              username: u,
              nama_petugas: String(row[columns.name] || '').trim(),
              kantor: String(row[columns.office] || '').trim(),
              role: role,
              sessionToken: sessionToken,
              dashboardSessionToken: dashboardSessionToken
            },
            programs: programs
          });
        }
      }
      return jsonResponse({ status: 'error', message: 'Username atau Password salah!' });
    }

    // Registrasi akun petugas hanya untuk super_user yang terverifikasi
    if (action === 'registerUser') {
      return jsonResponse(registerPetugas(ss, req));
    }

    // 2. AMBIL DATA BERDASARKAN PROGRAM YANG DIPILIH
    if (action === 'getData') {
      const sheet = ss.getSheetByName(SHEET_DB);
      const data = sheet.getDataRange().getValues();
      const headers = data[0];
      const programIdx = headers.indexOf('NAMA_PROGRAM');
      
      const rows = [];
      for (let i = 1; i < data.length; i++) {
        if (String(data[i][programIdx]).trim() === req.program) {
          let obj = { _rowIndex: i + 1 }; // Simpan nomor baris untuk keperluan update
          headers.forEach((h, idx) => {
            obj[h] = data[i][idx];
          });
          rows.push(obj);
        }
      }
      return jsonResponse({ status: 'success', data: rows });
    }

    // 3. AMBIL REFERENSI KODE DANOM UNTUK REKAP KANTOR
    if (action === 'getOfficeLookup') {
      return jsonResponse({ status: 'success', data: getOfficeLookup(ss) });
    }

    if (action === 'getOfficeOptions') {
      return jsonResponse({ status: 'success', data: getOfficeOptions(ss) });
    }

    // 4. UPDATE STATUS PEMBAYARAN (OPSIONAL UNTUK LOKET / PETUGAS BAYAR)
    if (action === 'updateBayar') {
      const sheet = ss.getSheetByName(SHEET_DB);
      const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
      
      const colTgl = headers.indexOf('TGL_BAYAR') + 1;
      const colStatus = headers.indexOf('STATUS_BAYAR') + 1;
      const colLokasi = headers.indexOf('LOKASI_BAYAR') + 1;
      
      const rowIndex = req.rowIndex;
      const now = Utilities.formatDate(new Date(), "GMT+8", "yyyy-MM-dd HH:mm:ss");
      
      if (colTgl > 0) sheet.getRange(rowIndex, colTgl).setValue(now);
      if (colStatus > 0) sheet.getRange(rowIndex, colStatus).setValue('SUDAH BAYAR');
      if (colLokasi > 0) sheet.getRange(rowIndex, colLokasi).setValue(req.lokasi || 'Kantor Pos / Komunitas');
      
      return jsonResponse({ status: 'success', message: 'Pembayaran berhasil dicatat!' });
    }

    return jsonResponse({ status: 'error', message: 'Aksi tidak dikenali' });

  } catch (err) {
    return jsonResponse({ status: 'error', message: err.toString() });
  }
}

function registerPetugas(ss, req) {
  const sheet = ss.getSheetByName(SHEET_USER);
  if (!sheet) return { status: 'error', message: `Sheet "${SHEET_USER}" tidak ditemukan.` };

  const columns = getUserColumns(sheet);
  const sessionToken = String(req.sessionToken || '').trim();
  const username = String(req.username || '').trim();
  const password = String(req.password || '').trim();
  const namaPetugas = String(req.namaPetugas || '').trim();
  const kantor = String(req.kantor || '').trim();
  if (!sessionToken) {
    return { status: 'error', message: 'Sesi superuser tidak ditemukan. Silakan login kembali.' };
  }

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {
    return { status: 'error', message: 'Sistem sedang sibuk. Silakan coba kembali.' };
  }

  try {
    const actorUsername = CacheService.getScriptCache().get(registrationSessionKey(sessionToken));
    if (!actorUsername) {
      return { status: 'error', message: 'Sesi superuser sudah berakhir. Silakan login kembali.' };
    }

    const data = sheet.getDataRange().getValues();
    const authorized = data.slice(1).some(row =>
      String(row[columns.username] || '').trim() === actorUsername &&
      String(row[columns.role] || '').trim().toLowerCase() === 'super_user'
    );
    if (!authorized) {
      return { status: 'error', message: 'Hanya akun super_user yang dapat mendaftarkan petugas.' };
    }

    if (!/^[A-Za-z0-9._-]{3,30}$/.test(username)) {
      return { status: 'error', message: 'Username harus 3–30 karakter dan hanya boleh berisi huruf, angka, titik, garis bawah, atau tanda hubung.' };
    }
    if (password.length < 8) {
      return { status: 'error', message: 'Password petugas minimal 8 karakter.' };
    }
    if (!namaPetugas || namaPetugas.length > 100) {
      return { status: 'error', message: 'Nama petugas wajib diisi dan maksimal 100 karakter.' };
    }
    if (!kantor || kantor.length > 100) {
      return { status: 'error', message: 'Kantor wajib diisi dan maksimal 100 karakter.' };
    }
    if (!getOfficeOptions(ss).includes(kantor)) {
      return { status: 'error', message: 'Kantor harus dipilih dari daftar sheet kode_danom.' };
    }

    const duplicate = data.slice(1).some(row =>
      String(row[columns.username] || '').trim().toLowerCase() === username.toLowerCase()
    );
    if (duplicate) {
      return { status: 'error', message: 'Username sudah digunakan. Pilih username lain.' };
    }

    const newRow = Array(sheet.getLastColumn()).fill('');
    newRow[columns.username] = username;
    newRow[columns.password] = password;
    newRow[columns.name] = namaPetugas;
    newRow[columns.office] = kantor;
    newRow[columns.role] = 'petugas';
    sheet.appendRow(newRow);
    return { status: 'success', message: `Akun petugas "${username}" berhasil didaftarkan.` };
  } finally {
    lock.releaseLock();
  }
}

function loginPayoutUser(ss, req) {
  const sheet = ss.getSheetByName(SHEET_USER);
  if (!sheet) throw new Error(`Sheet "${SHEET_USER}" tidak ditemukan.`);

  const columns = getUserColumns(sheet);
  const username = String(req.username || '').trim();
  const password = String(req.password || '').trim();
  const data = sheet.getDataRange().getValues();
  const row = data.slice(1).find(userRow =>
    String(userRow[columns.username] || '').trim() === username &&
    String(userRow[columns.password] || '').trim() === password
  );
  if (!row) return { status: 'error', message: 'Username atau password salah.' };

  const role = String(row[columns.role] || '').trim();
  if (!PAYOUT_ALLOWED_ROLES.has(role.toLowerCase())) {
    return { status: 'error', message: 'Aplikasi ini hanya dapat digunakan oleh akun petugas.' };
  }

  const sessionToken = Utilities.getUuid();
  CacheService.getScriptCache().put(payoutSessionKey(sessionToken), String(row[columns.username]).trim(), PAYOUT_SESSION_TTL);
  return {
    status: 'success',
    user: {
      username: String(row[columns.username]).trim(),
      nama_petugas: String(row[columns.name] || '').trim(),
      kantor: String(row[columns.office] || '').trim(),
      role: role,
      sessionToken: sessionToken
    }
  };
}

function findPayoutKpm(ss, req) {
  authorizePayoutSession(ss, req.sessionToken);
  const identifier = normalizeNIK(req.nik);
  if (!/^\d{16}$/.test(identifier)) {
    return { status: 'error', message: 'NIK atau voucher harus terdiri dari 16 angka.' };
  }

  const sheet = ss.getSheetByName(SHEET_DB);
  if (!sheet) throw new Error(`Sheet "${SHEET_DB}" tidak ditemukan.`);
  const range = sheet.getDataRange();
  const values = range.getValues();
  const displayValues = range.getDisplayValues();
  const columns = getPayoutColumns(displayValues[0]);
  const matchingRows = [];
  for (let i = 1; i < displayValues.length; i++) {
    if (normalizeNIK(displayValues[i][columns.nik]) === identifier ||
        normalizeNIK(displayValues[i][columns.voucher]) === identifier) {
      matchingRows.push({ rowIndex: i + 1, values: values[i], display: displayValues[i] });
    }
  }

  if (matchingRows.length === 0) {
    return { status: 'error', message: 'Data penerima dengan NIK atau voucher tersebut tidak ditemukan.' };
  }
  if (matchingRows.length > 1) {
    return { status: 'error', message: 'NIK atau voucher ditemukan lebih dari satu kali. Hubungi administrator untuk memeriksa data.' };
  }

  const match = matchingRows[0];
  const status = String(match.display[columns.status] || '').trim();
  return {
    status: 'success',
    data: makePayoutBeneficiary(match.values, match.display, columns)
  };
}

function syncPayoutData(ss, req) {
  authorizePayoutSession(ss, req.sessionToken);
  const offset = Number(req.offset || 0);
  const pageSize = Number(req.pageSize || 250);
  if (!Number.isInteger(offset) || offset < 0 ||
      !Number.isInteger(pageSize) || pageSize < 1) {
    return { status: 'error', message: 'Offset dan ukuran halaman sinkronisasi tidak valid.' };
  }

  const sheet = ss.getSheetByName(SHEET_DB);
  if (!sheet) throw new Error(`Sheet "${SHEET_DB}" tidak ditemukan.`);
  const range = sheet.getDataRange();
  const values = range.getValues();
  const displayValues = range.getDisplayValues();
  const columns = getPayoutColumns(displayValues[0]);
  const total = Math.max(0, displayValues.length - 1);
  const end = Math.min(offset + Math.min(pageSize, 500), total);
  const data = [];
  for (let i = offset + 1; i <= end; i++) {
    data.push(makePayoutBeneficiary(values[i], displayValues[i], columns));
  }

  return {
    status: 'success',
    data,
    total,
    nextOffset: end,
    hasMore: end < total
  };
}

function makePayoutBeneficiary(values, display, columns) {
  const status = String(display[columns.status] || '').trim();
  return {
    nik: String(display[columns.nik] || '').trim(),
    voucher: String(display[columns.voucher] || '').trim(),
    nama: String(display[columns.name] || '').trim(),
    alamat: String(display[columns.address] || '').trim(),
    desa: String(display[columns.village] || '').trim(),
    kec: String(display[columns.district] || '').trim(),
    kab: String(display[columns.regency] || '').trim(),
    nominal: Number(values[columns.nominal]) || 0,
    statusBayar: status,
    alreadyPaid: isPayoutAlreadyPaid(status)
  };
}

function findFailedEntryKpm(ss, req) {
  authorizeFailedEntrySession(ss, req.dashboardSessionToken);
  const program = String(req.program || '').trim();
  const identifier = String(req.identifier || '').trim();
  if (!program) return { status: 'error', message: 'Pilih program sebelum mencari data penerima.' };
  if (!identifier) return { status: 'error', message: 'Masukkan NIK atau nomor voucher.' };

  const searchNik = normalizeNIK(identifier);
  const searchVoucher = identifier.toUpperCase();
  const canSearchNik = /^\d{16}$/.test(searchNik);
  const sheet = ss.getSheetByName(SHEET_DB);
  if (!sheet) throw new Error(`Sheet "${SHEET_DB}" tidak ditemukan.`);

  const range = sheet.getDataRange();
  const values = range.getValues();
  const displayValues = range.getDisplayValues();
  const columns = getPayoutColumns(displayValues[0]);
  const matchingRows = [];
  for (let i = 1; i < displayValues.length; i++) {
    if (String(displayValues[i][columns.program] || '').trim() !== program) continue;
    const rowNik = normalizeNIK(displayValues[i][columns.nik]);
    const rowVoucher = String(displayValues[i][columns.voucher] || '').trim().toUpperCase();
    if ((canSearchNik && rowNik === searchNik) || rowVoucher === searchVoucher) {
      matchingRows.push({ values: values[i], display: displayValues[i] });
    }
  }

  if (matchingRows.length === 0) {
    return { status: 'error', message: 'Data penerima dengan NIK atau nomor voucher tersebut tidak ditemukan.' };
  }
  if (matchingRows.length > 1) {
    return { status: 'error', message: 'NIK atau nomor voucher ditemukan lebih dari satu kali. Hubungi administrator untuk memeriksa data.' };
  }

  const match = matchingRows[0];
  const status = String(match.display[columns.status] || '').trim();
  if (isPayoutAlreadyPaid(status)) {
    return { status: 'error', message: 'Penerima sudah berstatus Terbayar dan tidak dapat dientri sebagai gagal bayar.' };
  }
  if (isFailedPaymentStatus(status)) {
    return { status: 'error', message: 'Penerima sudah berstatus Gagal Bayar. Entri ulang tidak diizinkan.' };
  }

  return {
    status: 'success',
    data: {
      nik: String(match.display[columns.nik] || '').trim(),
      voucher: String(match.display[columns.voucher] || '').trim(),
      nama: String(match.display[columns.name] || '').trim(),
      alamat: String(match.display[columns.address] || '').trim(),
      desa: String(match.display[columns.village] || '').trim(),
      kec: String(match.display[columns.district] || '').trim(),
      kab: String(match.display[columns.regency] || '').trim(),
      nominal: Number(match.values[columns.nominal]) || 0
    }
  };
}

function isFailedPaymentStatus(status) {
  const normalized = String(status || '').replace(/\u00a0/g, ' ').trim().toUpperCase().replace(/\s+/g, ' ');
  return normalized.includes('GAGAL') || normalized.includes('FAILED') || normalized === 'FAIL' || normalized === 'ERROR';
}

function submitFailedEntry(ss, req) {
  const program = String(req.program || '').trim();
  if (!program) return { status: 'error', message: 'Pilih program sebelum menyimpan data.' };
  const nik = normalizeNIK(req.nik);
  if (!/^\d{16}$/.test(nik)) {
    return { status: 'error', message: 'NIK penerima tidak valid. Cari ulang data sebelum menyimpan.' };
  }

  const reason = String(req.reason || '').trim();
  if (!FAILED_PAYMENT_REASONS.has(reason)) {
    return { status: 'error', message: 'Pilih alasan gagal bayar yang tersedia.' };
  }
  const documentDataUrl = String(req.documentDataUrl || '');
  if (!documentDataUrl) return { status: 'error', message: 'Pilih berkas PDF sebelum menyimpan.' };

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) {
    return { status: 'error', message: 'Sistem sedang sibuk. Silakan coba kembali.' };
  }

  let createdFile = null;
  try {
    const actor = authorizeFailedEntrySession(ss, req.dashboardSessionToken);
    if (!actor.office) {
      return { status: 'error', message: 'Akun Anda belum memiliki data kantor. Hubungi administrator sebelum menyimpan.' };
    }
    const sheet = ss.getSheetByName(SHEET_DB);
    if (!sheet) throw new Error(`Sheet "${SHEET_DB}" tidak ditemukan.`);

    const range = sheet.getDataRange();
    const values = range.getValues();
    const displayValues = range.getDisplayValues();
    const columns = getPayoutColumns(displayValues[0]);
    const matchingRows = [];
    for (let i = 1; i < displayValues.length; i++) {
      if (String(displayValues[i][columns.program] || '').trim() === program &&
          normalizeNIK(displayValues[i][columns.nik]) === nik) {
        matchingRows.push({ rowIndex: i + 1, values: values[i], display: displayValues[i] });
      }
    }
    if (matchingRows.length === 0) {
      return { status: 'error', message: 'Data penerima tidak ditemukan. Silakan cari ulang.' };
    }
    if (matchingRows.length > 1) {
      return { status: 'error', message: 'NIK ditemukan lebih dari satu kali. Penyimpanan dibatalkan.' };
    }

    const match = matchingRows[0];
    const status = String(match.display[columns.status] || '').trim();
    if (isPayoutAlreadyPaid(status)) {
      return { status: 'error', message: 'Penerima sudah berstatus Terbayar dan tidak dapat dientri sebagai gagal bayar.' };
    }
    if (isFailedPaymentStatus(status)) {
      return { status: 'error', message: 'Penerima sudah berstatus Gagal Bayar. Entri ulang tidak diizinkan.' };
    }

    const now = new Date();
    const dateStamp = Utilities.formatDate(now, 'GMT+8', 'yyyyMMdd');
    const namePart = safeDriveFilePart(match.display[columns.name]).replace(/\s+/g, '_');
    const reasonPart = safeDriveFilePart(reason).replace(/\s+/g, '_');
    const fileBaseName = `${dateStamp}_${safeDriveFilePart(nik)}_${namePart}_${reasonPart}`;
    const pdfBlob = createFailedPaymentPdfBlob(documentDataUrl, fileBaseName);
    const folder = getUniqueOrCreateDriveFolder('GAGAL BAYAR');
    createdFile = folder.createFile(pdfBlob);

    try {
      const timestamp = Utilities.formatDate(now, 'GMT+8', 'yyyy-MM-dd HH:mm:ss');
      sheet.getRange(match.rowIndex, columns.paymentDate + 1).setValue(timestamp);
      sheet.getRange(match.rowIndex, columns.officer + 1).setValue(actor.name || actor.username);
      sheet.getRange(match.rowIndex, columns.paymentOffice + 1).setValue(actor.office);
      sheet.getRange(match.rowIndex, columns.kpmPhoto + 1).setValue('');
      sheet.getRange(match.rowIndex, columns.ktpPhoto + 1).setValue('');
      sheet.getRange(match.rowIndex, columns.documentPhoto + 1).setValue(createdFile.getUrl());
      sheet.getRange(match.rowIndex, columns.location + 1).setValue('');
      sheet.getRange(match.rowIndex, columns.failedReason + 1).setValue(reason);
      sheet.getRange(match.rowIndex, columns.status + 1).setValue('Gagal Bayar');
    } catch (error) {
      try {
        createdFile.setTrashed(true);
      } catch (cleanupError) {
        console.error(`Gagal membersihkan PDF gagal bayar sementara: ${cleanupError}`);
      }
      throw error;
    }

    return { status: 'success', message: 'Data gagal bayar berhasil disimpan.' };
  } finally {
    lock.releaseLock();
  }
}

function findDataResetCandidate(ss, req) {
  authorizeDashboardSuperUser(ss, req.dashboardSessionToken);
  const program = String(req.program || '').trim();
  const identifier = String(req.identifier || '').trim();
  const match = findPayoutRowByIdentifier(ss, program, identifier);
  const columns = match.columns;
  return {
    status: 'success',
    data: {
      nik: String(match.display[columns.nik] || '').trim(),
      voucher: String(match.display[columns.voucher] || '').trim(),
      nama: String(match.display[columns.name] || '').trim(),
      program,
      statusBayar: String(match.display[columns.status] || '').trim(),
      kantor: String(match.display[columns.paymentOffice] || '').trim(),
      keterangan: String(match.display[columns.failedReason] || '').trim(),
      hasKpmPhoto: Boolean(String(match.display[columns.kpmPhoto] || '').trim()),
      hasKtpPhoto: Boolean(String(match.display[columns.ktpPhoto] || '').trim()),
      hasDocument: Boolean(String(match.display[columns.documentPhoto] || '').trim())
    }
  };
}

function clearPayoutData(ss, req) {
  const program = String(req.program || '').trim();
  const nik = normalizeNIK(req.nik);
  if (!program) return { status: 'error', message: 'Pilih program sebelum menghapus data.' };
  if (!/^\d{16}$/.test(nik)) return { status: 'error', message: 'NIK penerima tidak valid. Cari ulang data sebelum menghapus.' };

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) {
    return { status: 'error', message: 'Sistem sedang sibuk. Silakan coba kembali.' };
  }

  try {
    authorizeDashboardSuperUser(ss, req.dashboardSessionToken);
    const match = findPayoutRowByIdentifier(ss, program, nik);
    const columns = match.columns;
    const resetColumns = [
      columns.paymentDate,
      columns.status,
      columns.officer,
      columns.paymentOffice,
      columns.kpmPhoto,
      columns.ktpPhoto,
      columns.documentPhoto,
      columns.location,
      columns.failedReason
    ].sort((a, b) => a - b);
    const firstColumn = resetColumns[0];
    if (resetColumns.some((column, index) => column !== firstColumn + index)) {
      throw new Error('Kolom pembayaran tidak berurutan sesuai skema. Tidak ada data yang dihapus.');
    }

    const filesToTrash = getPayoutFilesToTrash(match.display, columns);
    const resetRange = match.sheet.getRange(match.rowIndex, firstColumn + 1, 1, resetColumns.length);
    const trashedFiles = [];
    try {
      filesToTrash.forEach(file => {
        file.setTrashed(true);
        trashedFiles.push(file);
      });
      resetRange.clearContent();
    } catch (error) {
      const restoreErrors = [];
      trashedFiles.forEach(file => {
        try {
          file.setTrashed(false);
        } catch (restoreError) {
          restoreErrors.push(restoreError.toString());
          console.error(`Gagal memulihkan file Drive setelah reset data dibatalkan: ${restoreError}`);
        }
      });
      if (restoreErrors.length) {
        throw new Error(`Reset data gagal dan ${restoreErrors.length} file Drive tidak dapat dipulihkan otomatis. Periksa folder Sampah Drive.`);
      }
      throw error;
    }

    return {
      status: 'success',
      message: `Data pembayaran berhasil dikosongkan. ${trashedFiles.length} file dipindahkan ke Sampah Drive.`,
      trashedFileCount: trashedFiles.length
    };
  } finally {
    lock.releaseLock();
  }
}

function findPayoutRowByIdentifier(ss, program, identifier) {
  if (!program) throw new Error('Pilih program sebelum mencari data penerima.');
  if (!identifier) throw new Error('Masukkan NIK atau nomor voucher.');

  const sheet = ss.getSheetByName(SHEET_DB);
  if (!sheet) throw new Error(`Sheet "${SHEET_DB}" tidak ditemukan.`);
  const range = sheet.getDataRange();
  const values = range.getValues();
  const displayValues = range.getDisplayValues();
  const columns = getPayoutColumns(displayValues[0]);
  const searchNik = normalizeNIK(identifier);
  const searchVoucher = identifier.toUpperCase();
  const canSearchNik = /^\d{16}$/.test(searchNik);
  const matchingRows = [];
  for (let i = 1; i < displayValues.length; i++) {
    if (String(displayValues[i][columns.program] || '').trim() !== program) continue;
    const rowNik = normalizeNIK(displayValues[i][columns.nik]);
    const rowVoucher = String(displayValues[i][columns.voucher] || '').trim().toUpperCase();
    if ((canSearchNik && rowNik === searchNik) || rowVoucher === searchVoucher) {
      matchingRows.push({
        rowIndex: i + 1,
        values: values[i],
        display: displayValues[i]
      });
    }
  }
  if (matchingRows.length === 0) throw new Error('Data penerima tidak ditemukan pada program yang dipilih.');
  if (matchingRows.length > 1) throw new Error('NIK atau nomor voucher ditemukan lebih dari satu kali. Hubungi administrator.');

  return {
    sheet,
    columns,
    ...matchingRows[0]
  };
}

function getPayoutFilesToTrash(displayRow, columns) {
  const references = [
    { column: columns.kpmPhoto, folderName: 'KPM' },
    { column: columns.ktpPhoto, folderName: 'KTP' },
    { column: columns.documentPhoto, folderName: 'GAGAL BAYAR' }
  ];
  const folders = new Map();
  const seenFileIds = new Map();
  const files = [];

  references.forEach(reference => {
    const url = String(displayRow[reference.column] || '').trim();
    if (!url) return;

    const fileId = extractDriveFileId(url);
    const previousFolder = seenFileIds.get(fileId);
    if (previousFolder) {
      if (previousFolder !== reference.folderName) {
        throw new Error('Satu file Drive tercatat pada beberapa kolom foto. Tidak ada data yang dihapus.');
      }
      return;
    }
    seenFileIds.set(fileId, reference.folderName);

    const folder = folders.get(reference.folderName) || getExistingPayoutDriveFolder(reference.folderName);
    folders.set(reference.folderName, folder);
    const file = DriveApp.getFileById(fileId);
    if (file.isTrashed()) return;

    const parents = file.getParents();
    let hasExpectedParent = false;
    while (parents.hasNext()) {
      if (parents.next().getId() === folder.getId()) {
        hasExpectedParent = true;
        break;
      }
    }
    if (!hasExpectedParent) {
      throw new Error(`File pada kolom ${reference.column === columns.kpmPhoto ? 'KPM_FOTO' : reference.column === columns.ktpPhoto ? 'KTP_FOTO' : 'DOK_FOTO'} bukan berada di folder Drive yang sesuai.`);
    }
    files.push(file);
  });

  return files;
}

function extractDriveFileId(value) {
  const url = String(value || '').trim();
  const match = url.match(/\/d\/([A-Za-z0-9_-]{10,})/) || url.match(/[?&]id=([A-Za-z0-9_-]{10,})/);
  if (!match) throw new Error('Link foto atau dokumen tidak berisi ID file Drive yang valid. Tidak ada data yang dihapus.');
  return match[1];
}

function getExistingPayoutDriveFolder(name) {
  const parent = DriveApp.getFolderById(PAYOUT_DRIVE_PARENT_FOLDER_ID);
  const folders = parent.getFoldersByName(name);
  if (!folders.hasNext()) throw new Error(`Folder Drive "${name}" tidak ditemukan. Tidak ada data yang dihapus.`);
  const folder = folders.next();
  if (folders.hasNext()) throw new Error(`Ditemukan lebih dari satu folder "${name}" di Drive root. Tidak ada data yang dihapus.`);
  return folder;
}

function submitPayout(ss, req) {
  const sessionToken = String(req.sessionToken || '').trim();
  const nik = normalizeNIK(req.nik);
  if (!/^\d{16}$/.test(nik)) {
    return { status: 'error', message: 'NIK harus terdiri dari 16 angka.' };
  }
  const latitude = req.latitude;
  const longitude = req.longitude;
  if (typeof latitude !== 'number' || !isFinite(latitude) || latitude < -90 || latitude > 90 ||
      typeof longitude !== 'number' || !isFinite(longitude) || longitude < -180 || longitude > 180) {
    return { status: 'error', message: 'Koordinat lokasi tidak valid. Aktifkan izin lokasi lalu coba kembali.' };
  }
  if (!sessionToken) return { status: 'error', message: 'Sesi petugas tidak ditemukan. Silakan login kembali.' };

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) {
    return { status: 'error', message: 'Sistem sedang sibuk. Silakan coba kembali.' };
  }

  const createdFiles = [];
  try {
    const payoutOfficer = authorizePayoutSession(ss, sessionToken);
    const sheet = ss.getSheetByName(SHEET_DB);
    if (!sheet) throw new Error(`Sheet "${SHEET_DB}" tidak ditemukan.`);

    const range = sheet.getDataRange();
    const values = range.getValues();
    const displayValues = range.getDisplayValues();
    const columns = getPayoutColumns(displayValues[0]);
    const matchingRows = [];
    for (let i = 1; i < displayValues.length; i++) {
      if (normalizeNIK(displayValues[i][columns.nik]) === nik) {
        matchingRows.push({ rowIndex: i + 1, display: displayValues[i] });
      }
    }
    if (matchingRows.length === 0) {
      return { status: 'error', message: 'Data penerima tidak ditemukan. Silakan scan ulang.' };
    }
    if (matchingRows.length > 1) {
      return { status: 'error', message: 'NIK ditemukan lebih dari satu kali. Pembayaran dibatalkan.' };
    }

    const match = matchingRows[0];
    if (isPayoutAlreadyPaid(match.display[columns.status])) {
      return { status: 'error', message: 'Penerima ini sudah berstatus Terbayar. Pembayaran ulang dibatalkan.' };
    }

    const nama = String(match.display[columns.name] || '').trim();
    const ktpBlob = createPayoutPhotoBlob(req.ktpPhoto, `KTP_${nik}_${safeDriveFilePart(nama)}`);
    const kpmBlob = createPayoutPhotoBlob(req.kpmPhoto, `KPM_${nik}_${safeDriveFilePart(nama)}`);
    const ktpFolder = getUniqueOrCreateDriveFolder('KTP');
    const kpmFolder = getUniqueOrCreateDriveFolder('KPM');

    try {
      const ktpFile = ktpFolder.createFile(ktpBlob);
      createdFiles.push(ktpFile);
      const kpmFile = kpmFolder.createFile(kpmBlob);
      createdFiles.push(kpmFile);

      const now = Utilities.formatDate(new Date(), 'GMT+8', 'yyyy-MM-dd HH:mm:ss');
      const locationValue = `${latitude}, ${longitude}`;
      const locationLink = `https://www.google.com/maps?q=${encodeURIComponent(locationValue)}`;
      sheet.getRange(match.rowIndex, columns.ktpPhoto + 1).setValue(ktpFile.getUrl());
      sheet.getRange(match.rowIndex, columns.kpmPhoto + 1).setValue(kpmFile.getUrl());
      sheet.getRange(match.rowIndex, columns.paymentDate + 1).setValue(now);
      sheet.getRange(match.rowIndex, columns.location + 1).setRichTextValue(
        SpreadsheetApp.newRichTextValue()
          .setText(locationValue)
          .setLinkUrl(locationLink)
          .build()
      );
      sheet.getRange(match.rowIndex, columns.officer + 1).setValue(payoutOfficer.name || payoutOfficer.username);
      sheet.getRange(match.rowIndex, columns.paymentOffice + 1).setValue(payoutOfficer.office);
      sheet.getRange(match.rowIndex, columns.failedReason + 1).setValue('');
      sheet.getRange(match.rowIndex, columns.status + 1).setValue('Terbayar');
      return { status: 'success', message: 'Pembayaran berhasil dicatat beserta lokasi dan kedua foto.' };
    } catch (error) {
      createdFiles.forEach(file => {
        try {
          file.setTrashed(true);
        } catch (cleanupError) {
          console.error(`Gagal membersihkan file pembayaran sementara: ${cleanupError}`);
        }
      });
      throw error;
    }
  } finally {
    lock.releaseLock();
  }
}

function getPayoutDetails(ss, req) {
  const actor = authorizePayoutSession(ss, req.sessionToken);
  const startDate = String(req.startDate || '').trim();
  const endDate = String(req.endDate || '').trim();
  if (!isValidPayoutReportDate(startDate) || !isValidPayoutReportDate(endDate)) {
    return { status: 'error', message: 'Tanggal awal dan tanggal akhir wajib diisi dengan tanggal yang valid.' };
  }
  if (startDate > endDate) {
    return { status: 'error', message: 'Tanggal awal tidak boleh melewati tanggal akhir.' };
  }

  const sheet = ss.getSheetByName(SHEET_DB);
  if (!sheet) throw new Error(`Sheet "${SHEET_DB}" tidak ditemukan.`);
  const range = sheet.getDataRange();
  const values = range.getValues();
  const displayValues = range.getDisplayValues();
  const columns = getPayoutColumns(displayValues[0]);
  const officerName = actor.name || actor.username;
  const search = String(req.search || '').trim().toLowerCase();
  const searchDigits = normalizeNIK(search);
  const records = [];

  for (let i = 1; i < displayValues.length; i++) {
    const row = displayValues[i];
    if (String(row[columns.officer] || '').trim() !== officerName ||
        !isPayoutAlreadyPaid(row[columns.status])) {
      continue;
    }

    const rawPaymentDate = values[i][columns.paymentDate];
    const paymentDate = rawPaymentDate instanceof Date
      ? Utilities.formatDate(rawPaymentDate, 'GMT+8', 'yyyy-MM-dd')
      : normalizePayoutReportDate(row[columns.paymentDate]);
    if (!paymentDate || paymentDate < startDate || paymentDate > endDate) continue;

    const nik = String(row[columns.nik] || '').trim();
    const voucher = String(row[columns.voucher] || '').trim();
    const matchesNik = searchDigits && normalizeNIK(nik).includes(searchDigits);
    const matchesVoucher = voucher.toLowerCase().includes(search);
    if (search && !matchesNik && !matchesVoucher) {
      continue;
    }

    const rawNominal = values[i][columns.nominal];
    const nominal = typeof rawNominal === 'number'
      ? rawNominal
      : Number(String(rawNominal || '').replace(/[^\d-]/g, ''));
    records.push({
      nik,
      voucher,
      nama: String(row[columns.name] || '').trim(),
      alamat: [
        row[columns.address],
        row[columns.village],
        row[columns.district],
        row[columns.regency]
      ].map(value => String(value || '').trim()).filter(Boolean).join(', '),
      nominal: Number.isFinite(nominal) ? nominal : 0,
      tanggalBayar: String(row[columns.paymentDate] || '').trim()
    });
  }

  records.sort((a, b) => String(b.tanggalBayar).localeCompare(String(a.tanggalBayar)));
  return { status: 'success', data: records };
}

function isValidPayoutReportDate(value) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(value)) return false;
  const parts = value.split('-').map(Number);
  const date = new Date(Date.UTC(parts[0], parts[1] - 1, parts[2]));
  return date.getUTCFullYear() === parts[0] &&
    date.getUTCMonth() === parts[1] - 1 &&
    date.getUTCDate() === parts[2];
}

function normalizePayoutReportDate(value) {
  const text = String(value || '').trim();
  const isoDate = text.match(/^(\d{4}-\d{2}-\d{2})/);
  if (isoDate) return isoDate[1];
  const localDate = text.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/);
  if (!localDate) return '';
  return `${localDate[3]}-${String(localDate[2]).padStart(2, '0')}-${String(localDate[1]).padStart(2, '0')}`;
}

function authorizePayoutSession(ss, sessionToken) {
  const token = String(sessionToken || '').trim();
  if (!token) throw new Error('Sesi petugas tidak ditemukan. Silakan login kembali.');

  const username = CacheService.getScriptCache().get(payoutSessionKey(token));
  if (!username) throw new Error('Sesi petugas sudah berakhir. Silakan login kembali.');

  const sheet = ss.getSheetByName(SHEET_USER);
  if (!sheet) throw new Error(`Sheet "${SHEET_USER}" tidak ditemukan.`);
  const columns = getUserColumns(sheet);
  const data = sheet.getDataRange().getValues();
  const authorizedUser = data.slice(1).find(row =>
    String(row[columns.username] || '').trim() === username &&
    PAYOUT_ALLOWED_ROLES.has(String(row[columns.role] || '').trim().toLowerCase())
  );
  if (!authorizedUser) throw new Error('Akun tidak lagi memiliki akses ke aplikasi pembayaran.');
  return {
    username,
    name: String(authorizedUser[columns.name] || '').trim(),
    office: String(authorizedUser[columns.office] || '').trim()
  };
}

function getPayoutColumns(headerRow) {
  const headers = headerRow.map(normalizeHeader);
  const columns = {
    nik: headers.indexOf('NIK'),
    voucher: headers.indexOf('NO_VOUCHER'),
    program: headers.indexOf('NAMA_PROGRAM'),
    name: headers.indexOf('NAMA'),
    address: headers.indexOf('ALAMAT_DTKS') !== -1 ? headers.indexOf('ALAMAT_DTKS') : headers.indexOf('ALAMAT'),
    village: headers.indexOf('NMDESA_DTKS'),
    district: headers.indexOf('NMKEC_DTKS'),
    regency: headers.indexOf('NMKAB_DTKS'),
    nominal: headers.indexOf('NOMINAL'),
    status: headers.indexOf('STATUS_BAYAR'),
    paymentDate: headers.indexOf('TGL_BAYAR'),
    ktpPhoto: headers.indexOf('KTP_FOTO'),
    kpmPhoto: headers.indexOf('KPM_FOTO'),
    documentPhoto: headers.indexOf('DOK_FOTO'),
    officer: headers.indexOf('PETUGAS_BAYAR'),
    paymentOffice: headers.indexOf('KANTOR_BAYAR'),
    location: headers.indexOf('LOKASI_BAYAR'),
    failedReason: headers.indexOf('KET_GAGAL BAYAR')
  };
  if (Object.values(columns).some(index => index === -1)) {
    throw new Error('Sheet db_wvi_01 wajib memiliki kolom NIK, NO_VOUCHER, NAMA_PROGRAM, NAMA, ALAMAT_DTKS/ALAMAT, NMDESA_DTKS, NMKEC_DTKS, NMKAB_DTKS, NOMINAL, TGL_BAYAR, STATUS_BAYAR, PETUGAS_BAYAR, KANTOR_BAYAR, KPM_FOTO, KTP_FOTO, DOK_FOTO, LOKASI_BAYAR, dan KET_GAGAL BAYAR.');
  }
  return columns;
}

function isPayoutAlreadyPaid(status) {
  const normalized = String(status || '').replace(/\u00a0/g, ' ').trim().toUpperCase().replace(/\s+/g, ' ');
  return normalized === 'TERBAYAR' || normalized.includes('SUDAH') || normalized === 'PAID' || normalized === '1';
}

function normalizeNIK(value) {
  return String(value == null ? '' : value).replace(/\D/g, '');
}

function createPayoutPhotoBlob(dataUrl, name) {
  const match = String(dataUrl || '').match(/^data:(image\/(?:jpeg|png|webp));base64,([A-Za-z0-9+/=]+)$/i);
  if (!match) throw new Error('Foto harus berupa gambar JPEG, PNG, atau WebP yang valid.');

  const mimeType = match[1].toLowerCase();
  const bytes = Utilities.base64Decode(match[2]);
  if (bytes.length === 0 || bytes.length > 4 * 1024 * 1024) {
    throw new Error('Ukuran setiap foto harus lebih kecil dari 4 MB.');
  }
  const extension = mimeType === 'image/png' ? '.png' : mimeType === 'image/webp' ? '.webp' : '.jpg';
  return Utilities.newBlob(bytes, mimeType, `${name}${extension}`);
}

function createFailedPaymentPdfBlob(dataUrl, name) {
  const match = String(dataUrl || '').match(/^data:application\/pdf;base64,([A-Za-z0-9+/=]+)$/i);
  if (!match) throw new Error('Berkas harus berupa PDF yang valid.');
  if (match[1].length > 14 * 1024 * 1024) {
    throw new Error('Ukuran PDF tidak boleh melebihi 10 MB.');
  }

  const bytes = Utilities.base64Decode(match[1]);
  const pdfSignature = String.fromCharCode.apply(null, bytes.slice(0, 5));
  if (bytes.length < 5 || bytes.length > 10 * 1024 * 1024 || pdfSignature !== '%PDF-') {
    throw new Error('PDF tidak valid atau ukurannya melebihi 10 MB.');
  }
  return Utilities.newBlob(bytes, 'application/pdf', `${name}.pdf`);
}

function safeDriveFilePart(value) {
  return String(value || 'Tanpa Nama')
    .trim()
    .replace(/[\\/:*?"<>|\u0000-\u001f]/g, '_')
    .replace(/\s+/g, ' ');
}

function getUniqueOrCreateDriveFolder(name) {
  const parent = DriveApp.getFolderById(PAYOUT_DRIVE_PARENT_FOLDER_ID);
  const folders = parent.getFoldersByName(name);
  if (!folders.hasNext()) return parent.createFolder(name);

  const folder = folders.next();
  if (folders.hasNext()) throw new Error(`Ditemukan lebih dari satu folder "${name}" di Drive root. Sisakan satu folder agar foto tersimpan di lokasi yang benar.`);
  return folder;
}

function authorizePayoutDrive() {
  const parent = DriveApp.getFolderById(PAYOUT_DRIVE_PARENT_FOLDER_ID);
  const ktpFolder = getUniqueOrCreateDriveFolder('KTP');
  const kpmFolder = getUniqueOrCreateDriveFolder('KPM');
  const failedPaymentFolder = getUniqueOrCreateDriveFolder('GAGAL BAYAR');
  const message = `Izin Drive siap. Folder induk: ${parent.getName()}; subfolder: ${ktpFolder.getName()}, ${kpmFolder.getName()}, dan ${failedPaymentFolder.getName()}.`;
  Logger.log(message);
  return message;
}

function payoutSessionKey(token) {
  return `payout-session:${token}`;
}

function dashboardSessionKey(token) {
  return `dashboard-session:${token}`;
}

function createDashboardSession(username) {
  const token = Utilities.getUuid();
  CacheService.getScriptCache().put(dashboardSessionKey(token), username, DASHBOARD_SESSION_TTL);
  return token;
}

function createRegistrationSession(username) {
  const token = Utilities.getUuid();
  CacheService.getScriptCache().put(registrationSessionKey(token), username, REGISTRATION_SESSION_TTL);
  return token;
}

function registrationSessionKey(token) {
  return `registration-session:${token}`;
}

function authorizeFailedEntrySession(ss, token) {
  const username = CacheService.getScriptCache().get(dashboardSessionKey(String(token || '').trim()));
  if (!username) throw new Error('Sesi dashboard tidak berlaku. Silakan keluar lalu login kembali.');

  const userSheet = ss.getSheetByName(SHEET_USER);
  if (!userSheet) throw new Error(`Sheet "${SHEET_USER}" tidak ditemukan.`);
  const columns = getUserColumns(userSheet);
  const users = userSheet.getDataRange().getValues();
  const user = users.slice(1).find(row =>
    String(row[columns.username] || '').trim() === username &&
    FAILED_ENTRY_ALLOWED_ROLES.has(String(row[columns.role] || '').trim().toLowerCase())
  );
  if (!user) throw new Error('Akun tidak lagi memiliki akses ke menu Entri Gagal Bayar.');

  return {
    username,
    name: String(user[columns.name] || '').trim(),
    office: String(user[columns.office] || '').trim(),
    role: String(user[columns.role] || '').trim().toLowerCase()
  };
}

function authorizeDashboardSuperUser(ss, token) {
  const actor = authorizeFailedEntrySession(ss, token);
  if (actor.role !== 'super_user') {
    throw new Error('Hanya role super_user yang dapat menghapus data pembayaran.');
  }
  return actor;
}

function getUserColumns(sheet) {
  const lastColumn = sheet.getLastColumn();
  if (lastColumn === 0) throw new Error(`Sheet "${SHEET_USER}" tidak memiliki header.`);

  const headers = sheet.getRange(1, 1, 1, lastColumn).getDisplayValues()[0].map(normalizeHeader);
  const columns = {
    username: headers.indexOf('USERNAME'),
    password: headers.indexOf('PASSWORD'),
    name: headers.indexOf('NAMA_PETUGAS'),
    office: headers.indexOf('KANTOR'),
    role: headers.indexOf('ROLE_USER')
  };
  if (Object.values(columns).some(index => index === -1)) {
    throw new Error('Header sheet user wajib memuat: username, password, nama_petugas, kantor, role_user.');
  }
  return columns;
}

function getOfficeLookup(ss) {
  const sheet = ss.getSheetByName(SHEET_DANOM);
  if (!sheet) throw new Error(`Sheet "${SHEET_DANOM}" tidak ditemukan.`);

  const data = sheet.getDataRange().getDisplayValues();
  if (data.length === 0) throw new Error(`Sheet "${SHEET_DANOM}" kosong.`);

  const headers = data[0].map(normalizeHeader);
  const officeIndex = headers.indexOf('KPRK / KCP');
  const danomIndex = headers.indexOf('KODE DANOM');
  if (officeIndex === -1 || danomIndex === -1) {
    throw new Error(`Kolom "KPRK / KCP" dan "Kode Danom" wajib tersedia di sheet "${SHEET_DANOM}".`);
  }

  return data.slice(1)
    .map(row => ({
      office: String(row[officeIndex] || '').trim(),
      danom: String(row[danomIndex] || '').trim()
    }))
    .filter(row => row.danom);
}

function getOfficeOptions(ss) {
  const sheet = ss.getSheetByName(SHEET_DANOM);
  if (!sheet) throw new Error(`Sheet "${SHEET_DANOM}" tidak ditemukan.`);

  const data = sheet.getDataRange().getDisplayValues();
  if (data.length === 0) throw new Error(`Sheet "${SHEET_DANOM}" kosong.`);

  const headers = data[0].map(normalizeHeader);
  const officeIndex = headers.indexOf('KPRK / KCP');
  if (officeIndex === -1) {
    throw new Error(`Kolom "KPRK / KCP" wajib tersedia di sheet "${SHEET_DANOM}".`);
  }

  return Array.from(new Set(data.slice(1)
    .map(row => String(row[officeIndex] || '').trim())
    .filter(Boolean)))
    .sort((a, b) => a.localeCompare(b, 'id'));
}

function normalizeHeader(value) {
  return String(value || '')
    .trim()
    .toUpperCase()
    .replace(/\s*\/\s*/g, ' / ')
    .replace(/\s+/g, ' ');
}

function getUniquePrograms(ss) {
  const sheet = ss.getSheetByName(SHEET_DB);
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const progIdx = headers.indexOf('NAMA_PROGRAM');
  if (progIdx === -1) return [];
  
  const set = new Set();
  for (let i = 1; i < data.length; i++) {
    const val = String(data[i][progIdx]).trim();
    if (val) set.add(val);
  }
  return Array.from(set).sort();
}

function jsonResponse(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}