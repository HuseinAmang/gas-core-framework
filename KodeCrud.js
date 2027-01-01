/** 
 * ==========================================================================
 * OPERASI CRUD INTI (SCHEMA-DRIVEN)
 * ==========================================================================
 */

/**
 * Mengambil data dari sheet dan memformat objek Date menjadi string "yyyy-MM-dd".
 * @param {string} spreadsheetId - ID Spreadsheet.
 * @param {string} sheetName - Nama sheet yang dibaca.
 * @returns {Array<Array<any>>} Array dua dimensi berisi data sheet.
 */
function getData(spreadsheetId, sheetName) {
  const sheet = getTargetSheet(spreadsheetId, sheetName);
  const values = sheet.getDataRange().getValues().slice(1);

  return values.map(row =>
    row.map(cell =>
      cell instanceof Date
        ? Utilities.formatDate(cell, Session.getScriptTimeZone(), "yyyy-MM-dd")
        : cell
    )
  );
}

/**
 * Mengambil satu baris data berdasarkan ID unik dan mengembalikannya dalam bentuk objek.
 * @param {string} spreadsheetId - ID Spreadsheet.
 * @param {string} sheetName - Nama sheet target.
 * @param {string|number} id - ID unik yang dicari.
 * @returns {Object|null} Objek data (berdasarkan header) jika ditemukan, atau null jika tidak ada.
 */
function getDataById(spreadsheetId, sheetName, id) {
  const sheet = getTargetSheet(spreadsheetId, sheetName);

  // Menggunakan helper bawaanmu untuk mencari indeks baris
  const rowIndex = findRowIndexById(sheet, id);
  if (rowIndex === -1) {
    return null; // Atau throw new Error("Data dengan ID tersebut tidak ditemukan");
  }

  // Mengambil baris pertama sebagai daftar keys/header
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];

  // Mengambil nilai spesifik pada baris yang sesuai dengan ID
  const rowValues = sheet.getRange(rowIndex, 1, 1, sheet.getLastColumn()).getValues()[0];

  // Memetakan array nilai menjadi objek
  const dataObj = {};
  headers.forEach((header, index) => {
    if (header !== "") {
      let cellValue = rowValues[index];

      // Memastikan format tipe Date konsisten dengan fungsi getData()
      if (cellValue instanceof Date) {
        cellValue = Utilities.formatDate(cellValue, Session.getScriptTimeZone(), "yyyy-MM-dd");
      }

      dataObj[header] = cellValue;
    }
  });

  return dataObj;
}

/**
 * Menambahkan data baru ke sheet dengan ID unik dan validasi skema.
 * Menggunakan LockService untuk mencegah konflik saat penulisan bersamaan.
 * @param {string} spreadsheetId - ID Spreadsheet.
 * @param {string} sheetName - Nama sheet target.
 * @param {Object} itemObj - Objek data (key harus sesuai dengan nama header).
 * @returns {Object} Status keberhasilan dan ID yang baru dibuat.
 */
function addData(spreadsheetId, sheetName, itemObj) {
  // Debug: tangkap detail penyebab gagal agar tidak terasa "silent"
  try {
    validateData(sheetName, itemObj);
  } catch (e) {
    // Catat log error validasi (log sheet dibuat otomatis)
    try {
      logError(spreadsheetId, sheetName, "", "CREATE", e.message);
    } catch (logE) {
      Logger.log("Warning: Gagal mencatat log ERROR validasi addData: " + logE.message);
    }
    throw e;
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(5000);
  // if (!lock.waitLock(5000)) throw new Error("Sistem sibuk, gagal mendapatkan akses. Coba lagi.");

  try {
    const sheet = getTargetSheet(spreadsheetId, sheetName);
    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];

    const newId = generateCustomId(spreadsheetId, sheetName);

    // Mapping keys object ke posisi header spreadsheet
    const row = headers.map((h, i) => i === 0 ? newId : (itemObj[h] !== undefined ? itemObj[h] : ''));
    sheet.appendRow(row);

    // LOGGING: Catat aksi CREATE
    try {
      logCreate(spreadsheetId, sheetName, newId, itemObj);
    } catch (logError) {
      Logger.log("Warning: Gagal mencatat log CREATE: " + logError.message);
    }

    return { status: true, id: newId };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Memperbarui nilai pada baris tertentu berdasarkan ID unik secara parsial.
 * @param {string} spreadsheetId - ID Spreadsheet.
 * @param {string} sheetName - Nama sheet target.
 * @param {string|number} id - ID unik baris yang akan diupdate.
 * @param {Object} dataObj - Objek berisi field yang ingin diubah saja.
 * @returns {Object} Status keberhasilan operasi.
 */
function updateData(spreadsheetId, sheetName, id, dataObj) {
  const lock = LockService.getScriptLock();
  lock.waitLock(5000);

  try {
    const sheet = getTargetSheet(spreadsheetId, sheetName);
    const headers = sheet.getDataRange().getValues()[0];

    const rowIndex = findRowIndexById(sheet, id);
    if (rowIndex === -1) {
      const errMsg = "ID tidak ditemukan atau data sudah dihapus";
      try {
        logError(spreadsheetId, sheetName, String(id), "UPDATE", errMsg);
      } catch (logErr) {
        Logger.log("Warning: Gagal mencatat log ERROR updateData: " + logErr.message);
      }
      throw new Error(errMsg);
    }

    const range = sheet.getRange(rowIndex, 1, 1, sheet.getLastColumn());
    const currentValues = range.getValues()[0];
    const tz = Session.getScriptTimeZone();

    const normalizeForCompare = (val) => {
      if (val instanceof Date) return Utilities.formatDate(val, tz, "yyyy-MM-dd");
      if (val === null || val === undefined) return "";
      return String(val);
    };

    // LOGGING: Simpan nilai lama untuk perbandingan
    const oldData = {};
    const changedColumns = [];
    headers.forEach((h, i) => {
      if (h !== "") {
        oldData[h] = currentValues[i] instanceof Date
          ? Utilities.formatDate(currentValues[i], tz, "yyyy-MM-dd")
          : currentValues[i];
      }
    });

    // Buat objek gabungan untuk divalidasi
    const mergedObj = {};
    headers.forEach((h, i) => {
      if (h !== "") {
        mergedObj[h] = currentValues[i];
      }
    });

    // Tulis update ke mergedObj
    for (let key in dataObj) {
      if (dataObj[key] !== undefined) {
        // Pengecualian khusus: jika key adalah Password dan nilainya kosong/null, pertahankan password lama
        if (key === "Password" && (dataObj[key] === "" || dataObj[key] === null)) {
          continue;
        }
        // LOGGING: Track kolom yang berubah setelah normalisasi Date
        if (normalizeForCompare(oldData[key]) !== normalizeForCompare(dataObj[key])) {
          changedColumns.push(key);
        }
        mergedObj[key] = dataObj[key];
      }
    }

    // Validasi objek gabungan yang sudah utuh
    validateData(sheetName, mergedObj);

    // Salin kembali nilai dari mergedObj ke currentValues berdasarkan posisi header
    headers.forEach((h, i) => {
      if (h !== "" && i > 0) { // Indeks 0 adalah ID, jangan diubah
        currentValues[i] = mergedObj[h] !== undefined ? mergedObj[h] : '';
      }
    });

    range.setValues([currentValues]);

    // LOGGING: Catat aksi UPDATE dengan perubahan yang terjadi
    if (changedColumns.length > 0) {
      try {
        const oldChangedData = {};
        const newChangedData = {};
        changedColumns.forEach(col => {
          oldChangedData[col] = oldData[col];
          newChangedData[col] = mergedObj[col];
        });
        logUpdate(spreadsheetId, sheetName, id, changedColumns, oldChangedData, newChangedData);
      } catch (logError) {
        Logger.log("Warning: Gagal mencatat log UPDATE: " + logError.message);
      }
    }

    return { status: true, message: "Data berhasil diperbarui" };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Menghapus baris secara permanen dari sheet berdasarkan ID unik.
 * @param {string} spreadsheetId - ID Spreadsheet.
 * @param {string} sheetName - Nama sheet target.
 * @param {string|number} id - ID unik baris yang akan dihapus.
 * @returns {Object} Status keberhasilan operasi.
 */
function deleteData(spreadsheetId, sheetName, id) {
  const lock = LockService.getScriptLock();
  lock.waitLock(5000);
  // if (!lock.waitLock(5000)) throw new Error("Sistem sibuk, gagal mendapatkan akses. Coba lagi.");

  try {
    const sheet = getTargetSheet(spreadsheetId, sheetName);
    const rowIndex = findRowIndexById(sheet, id);
    if (rowIndex === -1) {
      const errMsg = "ID tidak ditemukan atau sudah dihapus";
      try {
        logError(spreadsheetId, sheetName, String(id), "DELETE", errMsg);
      } catch (logErr) {
        Logger.log("Warning: Gagal mencatat log ERROR deleteData: " + logErr.message);
      }
      throw new Error(errMsg);
    }

    // LOGGING: Simpan data sebelum dihapus
    const range = sheet.getRange(rowIndex, 1, 1, sheet.getLastColumn());
    const deletedValues = range.getValues()[0];
    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];

    const deletedData = {};
    headers.forEach((h, i) => {
      if (h !== "") {
        deletedData[h] = deletedValues[i];
      }
    });

    sheet.deleteRow(rowIndex);

    // LOGGING: Catat aksi DELETE
    try {
      logDelete(spreadsheetId, sheetName, id, deletedData);
    } catch (logError) {
      Logger.log("Warning: Gagal mencatat log DELETE: " + logError.message);
    }

    return { status: true, message: "Data berhasil dihapus" };
  } finally {
    lock.releaseLock();
  }
}
