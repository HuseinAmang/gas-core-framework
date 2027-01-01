/** 
 * ==========================================================================
 * SERVICES
 * ==========================================================================
 */

/**
 * Menyimpan data baru beserta file lampiran ke Drive dan Spreadsheet.
 * Menggunakan mekanisme rollback untuk menghapus file di Drive jika penulisan ke Spreadsheet gagal.
 * @param {string} spreadsheetId - ID Spreadsheet.
 * @param {string} sheetName - Nama sheet target.
 * @param {string} baseFolderId - ID folder induk penyimpanan file.
 * @param {Object} itemObj - Objek data.
 * @param {Object} fileObj - Objek file {base64, name, mime}.
 * @param {string} fileHeaderName - Nama header kolom untuk menyimpan ID file.
 * @returns {Object} Status operasi dan ID file/data.
 */
function submitDataAndFile(spreadsheetId, sheetName, baseFolderId, itemObj, fileObj, fileHeaderName) {
  let uploadedFileId = null;

  try {
    // Fail-Fast: Validasi dulu sebelum memproses Drive/Spreadsheet
    validateData(sheetName, itemObj);

    if (fileObj && fileObj.base64) {
      const targetFolderId = getOrCreateMonthFolder(baseFolderId);
      uploadedFileId = uploadFile(fileObj.base64, fileObj.name, fileObj.mime, targetFolderId);
      itemObj[fileHeaderName] = uploadedFileId; 
    }
    
    // Proses tulis ke Spreadsheet (akan memanggil logCreate secara otomatis)
    const result = addData(spreadsheetId, sheetName, itemObj);
    
    // LOGGING: Catat file upload jika ada
    if (uploadedFileId) {
      try {
        logUploadFile(spreadsheetId, sheetName, result.id, fileObj.name, uploadedFileId);
      } catch (logError) {
        Logger.log("Warning: Gagal mencatat log UPLOAD: " + logError.message);
      }
    }
    
    return { status: "success", message: `Data tersimpan dengan ID: ${result.id}`, fileId: uploadedFileId };
    
  } catch (error) {
    // LOGGING: Catat error jika ada
    try {
      logError(spreadsheetId, sheetName, "", "SUBMIT_DATA_AND_FILE", error.message);
    } catch (logError) {
      Logger.log("Warning: Gagal mencatat log ERROR: " + logError.message);
    }
    
    // Rollback jika terjadi error
    if (uploadedFileId) DriveApp.getFileById(uploadedFileId).setTrashed(true);
    return { status: "error", message: `Gagal Submit: ${error.message}` };
  }
}

/**
 * Memperbarui data dan mengganti file lampiran di Drive.
 * Melakukan rollback file baru jika update Spreadsheet gagal, dan menghapus file lama jika update berhasil.
 * @param {string} spreadsheetId - ID Spreadsheet.
 * @param {string} sheetName - Nama sheet target.
 * @param {string} baseFolderId - ID folder induk.
 * @param {string|number} recordId - ID unik baris data.
 * @param {Object} dataObj - Data yang diperbarui.
 * @param {Object} newFileObj - Objek file baru {base64, name, mime}.
 * @param {string} oldFileId - ID file lama (untuk dibuang).
 * @param {string} fileHeaderName - Nama header kolom file.
 * @returns {Object} Status operasi.
 */
function updateDataAndFile(spreadsheetId, sheetName, baseFolderId, recordId, dataObj, newFileObj, oldFileId, fileHeaderName) {
  let newUploadedFileId = null;

  try {
    if (newFileObj && newFileObj.base64) {
      const targetFolderId = getOrCreateMonthFolder(baseFolderId);
      newUploadedFileId = uploadFile(newFileObj.base64, newFileObj.name, newFileObj.mime, targetFolderId);
      dataObj[fileHeaderName] = newUploadedFileId; 
    }

    // Proses tulis ke Spreadsheet (validasi gabungan terjadi di sini, akan memanggil logUpdate secara otomatis)
    updateData(spreadsheetId, sheetName, recordId, dataObj);

    // LOGGING: Catat file upload jika ada
    if (newUploadedFileId) {
      try {
        logUploadFile(spreadsheetId, sheetName, recordId, newFileObj.name, newUploadedFileId);
      } catch (logError) {
        Logger.log("Warning: Gagal mencatat log UPLOAD: " + logError.message);
      }
    }

    // Cleanup: Buang file lama jika file baru berhasil diproses
    if (newUploadedFileId && oldFileId) {
      try {
        DriveApp.getFileById(oldFileId).setTrashed(true);
      } catch(e) { /* Abaikan jika file lama sudah terhapus manual */ }
    }

    return { status: "success", message: "Data dan berkas berhasil diperbarui.", fileId: newUploadedFileId };

  } catch (error) {
    // LOGGING: Catat error jika ada
    try {
      logError(spreadsheetId, sheetName, recordId, "UPDATE_DATA_AND_FILE", error.message);
    } catch (logError) {
      Logger.log("Warning: Gagal mencatat log ERROR: " + logError.message);
    }
    
    // Rollback file baru jika gagal tulis Spreadsheet (file lama aman)
    if (newUploadedFileId) DriveApp.getFileById(newUploadedFileId).setTrashed(true);
    return { status: "error", message: `Gagal Update: ${error.message}` };
  }
}

/**
 * Menghapus Data di Spreadsheet sekaligus membuang file lampirannya ke Trash
 * @param {string} spreadsheetId - ID target Spreadsheet
 * @param {string} sheetName - Nama target Sheet
 * @param {string} recordId - ID Unik baris yang akan dihapus (misal: MOU-0001)
 * @param {string} fileHeaderName - Nama header tempat ID File disimpan (opsional, jika ada file)
 */
function deleteDataAndFile(spreadsheetId, sheetName, recordId, fileHeaderName) {
  const lock = LockService.getScriptLock();
  
  // Menggunakan tryLock 15 detik sesuai perbaikan sebelumnya
  if (!lock.tryLock(15000)) {
    return { status: "error", message: "Sistem sibuk (Lock Timeout). Gagal menghapus data." };
  }

  let fileIdToDelete = null;

  try {
    const sheet = getTargetSheet(spreadsheetId, sheetName);
    const headers = sheet.getDataRange().getValues()[0];
    
    // 1. Cari baris target
    const rowIndex = findRowIndexById(sheet, recordId);
    if (rowIndex === -1) throw new Error("ID tidak ditemukan atau sudah terhapus sebelumnya.");

    // 2. Ekstrak data dan File ID sebelum baris dihapus
    const range = sheet.getRange(rowIndex, 1, 1, sheet.getLastColumn());
    const deletedValues = range.getValues()[0];
    const deletedData = {};
    headers.forEach((h, i) => {
      if (h !== "") deletedData[h] = deletedValues[i];
    });

    if (fileHeaderName) {
      const fileColIndex = headers.indexOf(fileHeaderName);
      if (fileColIndex > -1) {
        fileIdToDelete = deletedValues[fileColIndex];
      }
    }

    // 3. Hapus data baris di Spreadsheet
    sheet.deleteRow(rowIndex);

    // LOGGING: Catat aksi DELETE
    try {
      logDelete(spreadsheetId, sheetName, recordId, deletedData);
    } catch (logError) {
      Logger.log("Warning: Gagal mencatat log DELETE: " + logError.message);
    }
    
    // 4. CLEANUP DRIVE (Hanya dieksekusi jika deleteRow di atas berhasil tanpa error)
    if (fileIdToDelete && String(fileIdToDelete).trim() !== "") {
      try {
        DriveApp.getFileById(fileIdToDelete).setTrashed(true);
      } catch(e) {
        // Error di-catch secara diam-diam agar status utama tetap 'success' 
        // Ini terjadi jika file ternyata sudah dihapus manual dari Drive oleh user
        Logger.log(`File ID ${fileIdToDelete} gagal di-trash: ${e.message}`);
      }
    }

    return { status: "success", message: `Data ${recordId} dan lampirannya berhasil dihapus.` };

  } catch (error) {
    // LOGGING: Catat error jika ada
    try {
      logError(spreadsheetId, sheetName, recordId, "DELETE_DATA_AND_FILE", error.message);
    } catch (logError) {
      Logger.log("Warning: Gagal mencatat log ERROR: " + logError.message);
    }
    
    return { status: "error", message: `Gagal Menghapus: ${error.message}` };
  } finally {
    lock.releaseLock(); // Selalu lepaskan kunci
  }
}