/** 
 * ==========================================================================
 * FUNGSI BANTUAN (HELPER)
 * ==========================================================================
 */

/**
 * Mengambil objek sheet berdasarkan ID dan nama sheet.
 * @param {string} spreadsheetId - ID unik dari Google Spreadsheet.
 * @param {string} sheetName - Nama sheet yang dituju.
 * @returns {GoogleAppsScript.Spreadsheet.Sheet} Objek sheet.
 * @throws {Error} Jika sheet tidak ditemukan.
 */
function getTargetSheet(spreadsheetId, sheetName) {
  const ss = SpreadsheetApp.openById(spreadsheetId);
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) throw new Error(`Sheet '${sheetName}' tidak ditemukan.`);
  return sheet;
}

/**
 * Mencari nomor baris (1-based index) berdasarkan ID unik pada kolom pertama (indeks 0).
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet - Objek sheet target.
 * @param {string|number} id - Nilai ID yang dicari.
 * @returns {number} Nomor baris jika ditemukan, atau -1 jika tidak ada.
 */
function findRowIndexById(sheet, id) {
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(id)) return i + 1; // +1 karena array mulai dari 0
  }
  return -1;
}

/**
 * Menghasilkan prefix 3 huruf dari nama sheet.
 * @param {string} sheetName - Nama sheet yang digunakan sebagai basis prefix.
 * @returns {string} String 3 huruf kapital.
 */
function generatePrefix(sheetName) {
  return sheetName.substring(0, 3).toUpperCase();
}

/**
 * Menghasilkan ID unik berurutan berdasarkan nilai maksimum di kolom pertama.
 * @param {string} spreadsheetId - ID Spreadsheet.
 * @param {string} sheetName - Nama sheet target.
 * @returns {string} ID unik baru (format: XXX-0000).
 */
function generateCustomId(spreadsheetId, sheetName) {
  const sheet = getTargetSheet(spreadsheetId, sheetName);
  const prefix = generatePrefix(sheetName);
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return `${prefix}-0001`;

  const colA = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  let maxNum = 0;

  for (let i = 0; i < colA.length; i++) {
    const currentId = String(colA[i][0]);
    if (currentId.startsWith(prefix)) {
      const parts = currentId.split('-');
      if (parts.length > 1) {
        const numPart = parseInt(parts[1], 10);
        if (!isNaN(numPart) && numPart > maxNum) {
          maxNum = numPart;
        }
      }
    }
  }
  return `${prefix}-${(maxNum + 1).toString().padStart(4, '0')}`;
}

/**
 * Memvalidasi objek data berdasarkan konfigurasi skema yang ditentukan.
 * @param {string} sheetName - Nama sheet untuk menentukan skema validasi.
 * @param {Object} itemObj - Objek data yang akan divalidasi dan dimodifikasi (casting tipe).
 * @throws {Error} Jika validasi (required/type) gagal.
 */
function validateData(sheetName, itemObj) {
  const schema = CONFIG.SCHEMAS[sheetName];
  if (!schema) return; // Loloskan jika sheet tidak memiliki aturan skema

  for (const key in schema) {
    const rules = schema[key];
    const value = itemObj[key];

    // Cek atribut required
    if (rules.required && (value === undefined || value === null || value === '')) {
      throw new Error(`Validasi Gagal: Kolom '${key}' wajib diisi.`);
    }

    if (value === undefined || value === null || value === '') continue;

    // Cek dan paksakan tipe data
    if (rules.type === 'number') {
      if (isNaN(Number(value))) throw new Error(`Validasi Gagal: '${key}' harus berupa angka.`);
      itemObj[key] = Number(value);
    }
    else if (rules.type === 'date') {
      if (isNaN(Date.parse(value))) throw new Error(`Validasi Gagal: '${key}' format tanggal tidak valid.`);
    }
    else if (rules.type === 'string') {
      itemObj[key] = String(value); // Cegah nol di depan hilang (misal: NIK/NIP)
    }
  }
}

/**
 * Mencari atau membuat folder bulanan dengan format "MM YYYY" di dalam folder induk.
 * @param {string} parentFolderId - ID folder induk tempat folder bulan berada.
 * @returns {string} ID folder (folder yang ada atau folder baru).
 */
function getOrCreateMonthFolder(parentFolderId) {
  const parentFolder = DriveApp.getFolderById(parentFolderId);
  const folderName = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "MM yyyy");

  const folders = parentFolder.getFoldersByName(folderName);
  if (folders.hasNext()) return folders.next().getId();

  const newFolder = parentFolder.createFolder(folderName);
  return newFolder.getId();
}

/**
 * Mengonversi data base64 menjadi file Blob dan menyimpannya ke Google Drive.
 * @param {string} base64Data - String data base64.
 * @param {string} fileName - Nama file yang akan dibuat.
 * @param {string} mimeType - Tipe MIME file (misal: "image/png").
 * @param {string} folderId - ID folder tujuan.
 * @returns {string} ID file yang baru saja diunggah.
 */
function uploadFile(base64Data, fileName, mimeType, folderId) {
  const folder = DriveApp.getFolderById(folderId);
  const decodedData = Utilities.base64Decode(base64Data);
  const blob = Utilities.newBlob(decodedData, mimeType, fileName);
  const file = folder.createFile(blob);
  return file.getId();
}

/**
 * Mengambil data konfigurasi aplikasi untuk Front-end
 * @return {Object} Data konfigurasi dari sheet 'config'
 */
function getAppConfig() {
  try {
    const data = getDataById(CONFIG.SPREADSHEET.USER_AND_CONFIG, "applist", "APP-0004");

    // getDataById mengembalikan Object atau null. Kita cukup periksa apakah data ada (truthy).
    if (data) {
      return {
        // Akses nilai menggunakan key yang sesuai dengan nama HEADER di spreadsheet
        namaAplikasi: data["Nama"] || "REQRUIT",
        deskripsi: data["Deskripsi"] || "Data Kebutuhan Tenaga Kerja",
        logoId: data["Logo"] || "",
        versi: data["Versi"] || "1.0"
      };
    }
  } catch (e) {
    Logger.log("Gagal memuat config: " + e.message);
  }

  // Fallback jika terjadi error atau data null
  return { namaAplikasi: "Data Kebutuhan Tenaga Kerja", deskripsi: "", logoId: "" };
}

/**
 * Export sheet data to various formats and return as base64 string.
 * @param {string} spreadsheetId - Spreadsheet ID.
 * @param {string} sheetName - Sheet name.
 * @param {string} format - Export format ('pdf', 'xlsx', 'csv').
 * @param {string} [orientation='landscape'] - PDF orientation ('portrait', 'landscape').
 * @param {string} [pageSize='A4'] - PDF paper size ('A4', 'LETTER', 'LEGAL').
 * @returns {Object} Object containing base64 content, mimeType, and filename.
 */
function exportSheet(spreadsheetId, sheetName, format, orientation, pageSize) {
  const spreadsheet = SpreadsheetApp.openById(spreadsheetId);
  const sheet = spreadsheet.getSheetByName(sheetName);
  if (!sheet) {
    throw new Error("Sheet '" + sheetName + "' tidak ditemukan.");
  }
  const sheetId = sheet.getSheetId();

  let url = spreadsheet.getUrl().replace(/edit$/, '') + 'export?';
  let mimeType = '';
  let ext = '';

  format = String(format).toLowerCase();
  orientation = orientation || 'landscape';
  pageSize = pageSize || 'A4';

  let params = [];
  params.push('gid=' + sheetId);

  if (format === 'pdf') {
    mimeType = 'application/pdf';
    ext = 'pdf';

    const paperSizes = {
      'letter': 0,
      'legal': 1,
      'a4': 4,
      'a3': 3,
      'b4': 5,
      'b5': 6
    };

    let sizeCode = paperSizes[String(pageSize).toLowerCase()] !== undefined
      ? paperSizes[String(pageSize).toLowerCase()]
      : 4; // default A4

    let isPortrait = String(orientation).toLowerCase() === 'portrait' ? 'true' : 'false';

    params.push('exportFormat=pdf');
    params.push('format=pdf');
    params.push('size=' + sizeCode);
    params.push('portrait=' + isPortrait);
    params.push('fitw=true');         // Fit to width
    params.push('gridlines=true');    // Show gridlines
    params.push('printtitle=false');
    params.push('sheetnames=false');
    params.push('fzr=false');

  } else if (format === 'xlsx' || format === 'excel') {
    mimeType = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
    ext = 'xlsx';
    params.push('exportFormat=xlsx');

  } else if (format === 'csv') {
    mimeType = 'text/csv';
    ext = 'csv';
    params.push('exportFormat=csv');

  } else {
    throw new Error("Format ekspor '" + format + "' tidak didukung.");
  }

  let exportUrl = url + params.join('&');

  let response = UrlFetchApp.fetch(exportUrl, {
    headers: {
      'Authorization': 'Bearer ' + ScriptApp.getOAuthToken()
    },
    muteHttpExceptions: true
  });

  if (response.getResponseCode() !== 200) {
    const errMsg = "Gagal mengambil data dari Google export server. HTTP Status: " + response.getResponseCode();
    try {
      logError(spreadsheetId, sheetName, "-", "DOWNLOAD", errMsg);
    } catch (logErr) {
      Logger.log("Warning: Gagal mencatat log ERROR exportSheet: " + logErr.message);
    }
    throw new Error(errMsg);
  }

  let blob = response.getBlob();
  let base64 = Utilities.base64Encode(blob.getBytes());
  const filename = sheetName + '_' + Utilities.formatDate(new Date(), "Asia/Jakarta", "yyyyMMdd_HHmmss") + '.' + ext;

  // LOGGING: Catat aksi ekspor data
  try {
    recordLog(spreadsheetId, sheetName, "-", "DOWNLOAD", {
      newValues: { format: format, filename: filename },
      description: `Mengekspor data ${sheetName} ke format ${format.toUpperCase()} (${filename})`,
      status: "SUCCESS"
    });
  } catch (logErr) {
    Logger.log("Warning: Gagal mencatat log DOWNLOAD: " + logErr.message);
  }

  return {
    status: true,
    mimeType: mimeType,
    filename: filename,
    base64: base64
  };
}

/**
 * Import CSV data (base64) into a sheet by appending new rows with unique sequential IDs.
 * @param {string} spreadsheetId - Spreadsheet ID.
 * @param {string} sheetName - Sheet name.
 * @param {string} csvBase64 - Base64 encoded CSV data.
 * @returns {Object} Status result.
 */
function importCsvToSheet(spreadsheetId, sheetName, csvBase64) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {
    const sheet = getTargetSheet(spreadsheetId, sheetName);
    const csv = Utilities.base64Decode(csvBase64);
    const csvString = Utilities.newBlob(csv).getDataAsString();

    // Parse CSV properly using Apps Script's native parser
    const rows = Utilities.parseCsv(csvString);

    if (rows.length <= 1) {
      return { status: false, message: "Tidak ada data untuk diimpor atau file CSV kosong." };
    }

    // Header is row 0, data is rows 1+
    const csvHeaders = rows[0];
    const dataRows = rows.slice(1);
    const prefix = generatePrefix(sheetName);

    // Find current max sequential ID to continue incrementing (read column A only)
    const lastRow = sheet.getLastRow();
    let maxNum = 0;
    if (lastRow > 1) {
      const colA = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
      for (let i = 0; i < colA.length; i++) {
        const currentId = String(colA[i][0]);
        if (currentId.startsWith(prefix)) {
          const parts = currentId.split('-');
          if (parts.length > 1) {
            const numPart = parseInt(parts[1], 10);
            if (!isNaN(numPart) && numPart > maxNum) maxNum = numPart;
          }
        }
      }
    }

    const lastColumn = sheet.getLastColumn() || 6;
    const sheetHeaders = sheet.getRange(1, 1, 1, lastColumn).getValues()[0];

    // Map CSV header name (lowercase trimmed) to its column index
    const headerMap = {};
    csvHeaders.forEach((h, idx) => {
      if (h) headerMap[String(h).trim().toLowerCase()] = idx;
    });

    const hasMatchingHeaders = sheetHeaders.slice(1).some(h => headerMap[String(h).trim().toLowerCase()] !== undefined);
    const rowsToAppend = [];

    for (let r = 0; r < dataRows.length; r++) {
      const row = dataRows[r];
      if (row.length === 0 || (row.length === 1 && row[0] === "")) {
        continue;
      }

      // Generate new sequential unique ID
      maxNum++;
      const newId = prefix + '-' + String(maxNum).padStart(4, '0');

      let mappedRow;
      if (hasMatchingHeaders) {
        // Map exact columns by sheet header name; Column 0 is reserved for ID
        mappedRow = sheetHeaders.map((header, colIdx) => {
          if (colIdx === 0) return newId;
          const csvColIdx = headerMap[String(header).trim().toLowerCase()];
          return (csvColIdx !== undefined && row[csvColIdx] !== undefined) ? row[csvColIdx] : '';
        });
      } else {
        // Fallback: If CSV contains ID column, replace column 0; otherwise unshift newId
        if (row.length >= lastColumn) {
          mappedRow = [newId, ...row.slice(1, lastColumn)];
        } else {
          mappedRow = [newId, ...row];
          while (mappedRow.length < lastColumn) mappedRow.push('');
        }
      }

      rowsToAppend.push(mappedRow);
    }

    if (rowsToAppend.length > 0) {
      const startRow = sheet.getLastRow() + 1;
      sheet.getRange(startRow, 1, rowsToAppend.length, lastColumn).setValues(rowsToAppend);

      // LOGGING: Catat aksi impor massal CSV
      try {
        recordLog(spreadsheetId, sheetName, `BATCH (${rowsToAppend.length})`, "IMPORT", {
          newValues: { totalRows: rowsToAppend.length },
          description: `Mengimpor ${rowsToAppend.length} baris data CSV ke ${sheetName}`,
          status: "SUCCESS"
        });
      } catch (logErr) {
        Logger.log("Warning: Gagal mencatat log IMPORT: " + logErr.message);
      }
    }

    return {
      status: true,
      message: "Data berhasil diimpor. Menambahkan " + rowsToAppend.length + " baris data baru."
    };

  } catch (err) {
    try {
      logError(spreadsheetId, sheetName, "", "IMPORT", err.message);
    } catch (logErr) {
      Logger.log("Warning: Gagal mencatat log ERROR IMPORT: " + logErr.message);
    }
    return { status: false, message: "Gagal memproses impor: " + err.message };
  } finally {
    lock.releaseLock();
  }
}

/**
 * ==========================================================================
 * SISTEM LOGGING AKSI & PERUBAHAN DATA
 * ==========================================================================
 */

/**
 * Memastikan sheet "log" ada, jika tidak ada maka membuat dengan header default.
 * @param {string} spreadsheetId - ID Spreadsheet.
 * @returns {GoogleAppsScript.Spreadsheet.Sheet} Objek sheet "log".
 */
function getOrCreateLogSheet(spreadsheetId) {
  const ss = SpreadsheetApp.openById(spreadsheetId);
  let logSheet = ss.getSheetByName("log");

  if (!logSheet) {
    // Buat sheet baru dengan nama "log"
    logSheet = ss.insertSheet("log");

    // Set header dengan urutan yang jelas untuk dokumentasi perubahan
    const headers = [
      "Log_ID",
      "Timestamp",
      "User_ID",
      "Username",
      "Sheet_Target",
      "Record_ID",
      "Aksi",
      "Kolom_Berubah",
      "Nilai_Lama",
      "Nilai_Baru",
      "Deskripsi_Aksi",
      "Status",
      "Error_Message"
    ];

    logSheet.appendRow(headers);

    // Format header: bold, background warna
    const headerRange = logSheet.getRange(1, 1, 1, headers.length);
    headerRange.setFontWeight("bold");
    headerRange.setBackground("#4285F4");
    headerRange.setFontColor("#ffffff");

    // Set column width
    logSheet.setColumnWidth(1, 100);  // Log_ID
    logSheet.setColumnWidth(2, 150);  // Timestamp
    logSheet.setColumnWidth(3, 80);   // User_ID
    logSheet.setColumnWidth(4, 120);  // Username
    logSheet.setColumnWidth(5, 120);  // Sheet_Target
    logSheet.setColumnWidth(6, 120);  // Record_ID
    logSheet.setColumnWidth(7, 80);   // Aksi
    logSheet.setColumnWidth(8, 200);  // Kolom_Berubah
    logSheet.setColumnWidth(9, 200);  // Nilai_Lama
    logSheet.setColumnWidth(10, 200); // Nilai_Baru
    logSheet.setColumnWidth(11, 300); // Deskripsi_Aksi
    logSheet.setColumnWidth(12, 80);  // Status
    logSheet.setColumnWidth(13, 200); // Error_Message
  }

  return logSheet;
}

/**
 * Mendapatkan informasi user yang sedang aktif dari session Google Apps Script.
 * Jika tidak ada user session, akan mencoba mengambil dari form data atau mengembalikan default.
 * @returns {Object} Objek user dengan struktur {id, username, nama}
 */
let _cachedCurrentUser = null;

/**
 * Menetapkan identitas user aktif dari sesi frontend untuk pencatatan log server.
 * @param {Object|null} actorUser - Objek identitas user {id, username, nama}.
 */
function setCurrentLogUser(actorUser) {
  if (actorUser && (actorUser.id || actorUser.username)) {
    _cachedCurrentUser = {
      id: actorUser.id || "SYSTEM",
      username: actorUser.username || "system",
      nama: actorUser.nama || actorUser.username || "System"
    };
  }
}

function getCurrentUser() {
  if (_cachedCurrentUser) return _cachedCurrentUser;

  try {
    const email = Session.getEffectiveUser().getEmail();

    if (email) {
      const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET.USER_AND_CONFIG);
      const sheet = ss.getSheetByName("Users");
      if (sheet) {
        const data = sheet.getDataRange().getValues();
        if (data.length > 1) {
          const headers = data[0].map(h => String(h).toLowerCase().trim());
          const usernameIdx = headers.indexOf("username");
          const namaIdx = headers.indexOf("nama");
          const targetUser = email.split("@")[0].toLowerCase();

          for (let i = 1; i < data.length; i++) {
            const username = String(data[i][usernameIdx] || "").trim();
            if (username.toLowerCase() === targetUser) {
              _cachedCurrentUser = {
                id: data[i][0],
                username: username,
                nama: (namaIdx > -1 && data[i][namaIdx]) ? data[i][namaIdx] : username
              };
              return _cachedCurrentUser;
            }
          }
        }
      }
    }
  } catch (e) {
    Logger.log("Error mendapatkan current user: " + e.message);
  }

  _cachedCurrentUser = {
    id: "SYSTEM",
    username: "system",
    nama: "System"
  };
  return _cachedCurrentUser;
}

/**
 * Memeriksa apakah nama kolom termasuk data sensitif yang harus disamarkan di log.
 * @param {string} colName - Nama kolom/field.
 * @returns {boolean} True jika kolom sensitif.
 */
function isSensitiveLogField(colName) {
  const key = String(colName || "").toLowerCase();
  return key.includes("password") || key.includes("token") || key.includes("secret");
}

/**
 * Memformat satu nilai kolom untuk pencatatan log (menyamarkan field sensitif & menormalisasi Date).
 * @param {string} colName - Nama kolom/field.
 * @param {any} val - Nilai kolom.
 * @returns {string} Nilai terformat untuk log.
 */
function formatLogValue(colName, val) {
  if (val === undefined || val === null || val === "") return "";
  if (isSensitiveLogField(colName)) return "***";
  if (val instanceof Date) {
    return Utilities.formatDate(val, Session.getScriptTimeZone(), "yyyy-MM-dd");
  }
  return String(val);
}

/**
 * Menyalin objek data sambil menyamarkan field sensitif dan memformat Date sebelum diserialisasi ke JSON.
 * @param {Object} obj - Objek data sumber.
 * @returns {Object} Objek aman untuk dicatat ke log.
 */
function sanitizeLogObject(obj) {
  if (!obj || typeof obj !== "object") return {};
  const clean = {};
  Object.keys(obj).forEach(key => {
    const val = obj[key];
    if (isSensitiveLogField(key)) {
      clean[key] = (val !== undefined && val !== null && val !== "") ? "***" : "";
    } else if (val instanceof Date) {
      clean[key] = Utilities.formatDate(val, Session.getScriptTimeZone(), "yyyy-MM-dd");
    } else {
      clean[key] = val;
    }
  });
  return clean;
}

/**
 * Mencatat aksi dan perubahan data ke sheet "log".
 * Fungsi utama untuk logging semua operasi CRUD dan file.
 * 
 * @param {string} spreadsheetId - ID Spreadsheet tempat log disimpan.
 * @param {string} sheetTarget - Nama sheet yang dimodifikasi.
 * @param {string} recordId - ID record yang diubah/dibuat/dihapus.
 * @param {string} aksi - Jenis aksi: "CREATE", "UPDATE", "DELETE", "UPLOAD", "DOWNLOAD", "IMPORT", "ERROR".
 * @param {Object} options - Opsi tambahan:
 *   - {Array<string>} changedColumns - Kolom yang berubah (untuk UPDATE).
 *   - {Object} oldValues - Nilai lama (untuk UPDATE/DELETE).
 *   - {Object} newValues - Nilai baru (untuk UPDATE/CREATE).
 *   - {string} description - Deskripsi detail aksi.
 *   - {string} errorMessage - Pesan error jika aksi gagal.
 *   - {string} status - Status: "SUCCESS" atau "ERROR" (default: "SUCCESS").
 * @returns {Object} Hasil penyimpanan log.
 */
function recordLog(spreadsheetId, sheetTarget, recordId, aksi, options = {}) {
  try {
    const logSheet = getOrCreateLogSheet(spreadsheetId);
    const currentUser = getCurrentUser();
    const tz = Session.getScriptTimeZone();
    const now = new Date();

    // Format timestamp
    const timestamp = Utilities.formatDate(now, tz, "yyyy-MM-dd HH:mm:ss");

    // Generate Log ID dengan sufiks acak pendek untuk mencegah duplikasi di luar LockService
    const randomSuffix = Math.random().toString(36).substring(2, 5).toUpperCase();
    const logId = "LOG-" + Utilities.formatDate(now, tz, "yyyyMMdd") +
      "-" + String(logSheet.getLastRow()).padStart(5, '0') + "-" + randomSuffix;

    // Ekstrak opsi dengan default values
    const changedColumns = (options.changedColumns || []).join(", ");

    // Format nilai lama dan baru untuk display yang jelas
    const oldValues = options.oldValues || {};
    const newValues = options.newValues || {};

    let valueLama = "";
    let valueBaru = "";
    let description = options.description || "";

    // Jika ada changedColumns, bangun nilai lama/baru langsung tanpa split(":") agar URL/jam tidak terpotong
    if (options.changedColumns && options.changedColumns.length > 0) {
      const beforeAfter = [];
      const lamaList = [];
      const baruList = [];
      options.changedColumns.forEach(col => {
        const lama = formatLogValue(col, oldValues[col]);
        const baru = formatLogValue(col, newValues[col]);
        if (lama !== "") lamaList.push(lama);
        if (baru !== "") baruList.push(baru);
        beforeAfter.push(`${col}: ${lama} → ${baru}`);
      });
      valueLama = lamaList.join("; ");
      valueBaru = baruList.join("; ");
      if (!description) {
        description = beforeAfter.join(" | ");
      }
    }

    // Fallback untuk valueLama dan valueBaru (dengan penyamaran field sensitif)
    if (!valueLama && oldValues && Object.keys(oldValues).length > 0) {
      valueLama = JSON.stringify(sanitizeLogObject(oldValues)).substring(0, 500);
    }
    if (!valueBaru && newValues && Object.keys(newValues).length > 0) {
      valueBaru = JSON.stringify(sanitizeLogObject(newValues)).substring(0, 500);
    }

    const status = options.status || "SUCCESS";
    const errorMessage = options.errorMessage || "";

    // Buat baris log
    const logRow = [
      logId,
      timestamp,
      currentUser.id,
      currentUser.username,
      sheetTarget,
      recordId,
      aksi,
      changedColumns,
      valueLama,
      valueBaru,
      description,
      status,
      errorMessage
    ];

    // Append log ke sheet
    logSheet.appendRow(logRow);

    return { status: true, logId: logId };

  } catch (error) {
    Logger.log("Error dalam recordLog: " + error.message);
    return { status: false, message: error.message };
  }
}

/**
 * Helper untuk logging CREATE aksi (penambahan data baru).
 * @param {string} spreadsheetId - ID Spreadsheet.
 * @param {string} sheetTarget - Nama sheet target.
 * @param {string} recordId - ID record yang baru dibuat.
 * @param {Object} newData - Data baru yang ditambahkan.
 * @returns {Object} Hasil penyimpanan log.
 */
function logCreate(spreadsheetId, sheetTarget, recordId, newData) {
  return recordLog(spreadsheetId, sheetTarget, recordId, "CREATE", {
    newValues: newData,
    description: `Menambahkan record baru ke ${sheetTarget}`,
    status: "SUCCESS"
  });
}

/**
 * Helper untuk logging UPDATE aksi (perubahan data).
 * @param {string} spreadsheetId - ID Spreadsheet.
 * @param {string} sheetTarget - Nama sheet target.
 * @param {string} recordId - ID record yang diubah.
 * @param {Array<string>} changedColumns - Kolom yang berubah.
 * @param {Object} oldData - Data sebelum perubahan (hanya kolom yang berubah).
 * @param {Object} newData - Data setelah perubahan (hanya kolom yang berubah).
 * @returns {Object} Hasil penyimpanan log.
 */
function logUpdate(spreadsheetId, sheetTarget, recordId, changedColumns, oldData, newData) {
  return recordLog(spreadsheetId, sheetTarget, recordId, "UPDATE", {
    changedColumns: changedColumns,
    oldValues: oldData,
    newValues: newData,
    status: "SUCCESS"
  });
}

/**
 * Helper untuk logging DELETE aksi (penghapusan data).
 * @param {string} spreadsheetId - ID Spreadsheet.
 * @param {string} sheetTarget - Nama sheet target.
 * @param {string} recordId - ID record yang dihapus.
 * @param {Object} deletedData - Data yang dihapus (untuk referensi).
 * @returns {Object} Hasil penyimpanan log.
 */
function logDelete(spreadsheetId, sheetTarget, recordId, deletedData) {
  return recordLog(spreadsheetId, sheetTarget, recordId, "DELETE", {
    oldValues: deletedData,
    description: `Menghapus record dari ${sheetTarget}`,
    status: "SUCCESS"
  });
}

/**
 * Helper untuk logging UPLOAD FILE aksi (upload file attachment).
 * @param {string} spreadsheetId - ID Spreadsheet.
 * @param {string} sheetTarget - Nama sheet target.
 * @param {string} recordId - ID record terkait file.
 * @param {string} fileName - Nama file yang diupload.
 * @param {string} fileId - ID file di Google Drive.
 * @returns {Object} Hasil penyimpanan log.
 */
function logUploadFile(spreadsheetId, sheetTarget, recordId, fileName, fileId) {
  return recordLog(spreadsheetId, sheetTarget, recordId, "UPLOAD", {
    newValues: { "File": fileName, "FileID": fileId },
    description: `Mengupload file: ${fileName} (ID: ${fileId})`,
    status: "SUCCESS"
  });
}

/**
 * Helper untuk logging ERROR aksi (kesalahan operasi).
 * @param {string} spreadsheetId - ID Spreadsheet.
 * @param {string} sheetTarget - Nama sheet target.
 * @param {string} recordId - ID record terkait.
 * @param {string} aksi - Jenis aksi yang gagal.
 * @param {string} errorMessage - Pesan error.
 * @returns {Object} Hasil penyimpanan log.
 */
function logError(spreadsheetId, sheetTarget, recordId, aksi, errorMessage) {
  return recordLog(spreadsheetId, sheetTarget, recordId, aksi, {
    errorMessage: errorMessage,
    description: `Error pada aksi ${aksi}`,
    status: "ERROR"
  });
}
