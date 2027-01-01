/**
 * ==========================================================================
 * KONFIGURASI GLOBAL & SKEMA VALIDASI
 * ==========================================================================
 */

/**
 * Konfigurasi sistem global yang memuat ID spreadsheet, ID folder Drive,
 * dan aturan validasi (skema) untuk setiap entitas data.
 * @constant {Object} CONFIG
 * @property {Object} SPREADSHEET - ID Google Spreadsheet untuk berbagai keperluan.
 * @property {Object} FOLDER - ID Google Drive untuk penyimpanan aset.
 * @property {Object} SCHEMAS - Definisi aturan validasi kolom untuk tiap sheet.
 */
const CORE_CONFIG = {
  SPREADSHEET: {
    USER_AND_CONFIG: "1nX5SjHs8Eqz3HMwZ8vLYLNCg_bsqetLlP3NtyPZCU54"
  },
  FOLDER: {
    USERS: "12Hmg-IQtgbPWTTmbeH0Qp72ExHjkzVpW"
  },
  SCHEMAS: {
    "Users": {
      "Nama": { type: "string", required: true },
      "Username": { type: "string", required: true },
      "Password": { type: "string", required: true },
      "Divisi": { type: "string", required: true },
      "image": { type: "string", required: false }
    },
    "config": {
      "Nama Aplikasi": { type: "string", required: true },
      "Deskripsi": { type: "string", required: true },
      "Logo ID": { type: "string", required: false }
    },
    "log": {
      "Log_ID": { type: "string", required: true },
      "Timestamp": { type: "string", required: true },
      "User_ID": { type: "string", required: true },
      "Username": { type: "string", required: true },
      "Sheet_Target": { type: "string", required: true },
      "Record_ID": { type: "string", required: true },
      "Aksi": { type: "string", required: true },
      "Kolom_Berubah": { type: "string", required: false },
      "Nilai_Lama": { type: "string", required: false },
      "Nilai_Baru": { type: "string", required: false },
      "Deskripsi_Aksi": { type: "string", required: false },
      "Status": { type: "string", required: true },
      "Error_Message": { type: "string", required: false }
    }
  }
};

if (typeof CONFIG !== "undefined") {
  CONFIG.SPREADSHEET = Object.assign({}, CORE_CONFIG.SPREADSHEET, CONFIG.SPREADSHEET);
  CONFIG.FOLDER = Object.assign({}, CORE_CONFIG.FOLDER, CONFIG.FOLDER);
  CONFIG.SCHEMAS = Object.assign({}, CORE_CONFIG.SCHEMAS, CONFIG.SCHEMAS);
}
