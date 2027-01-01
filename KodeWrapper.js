/**
 * Spreadsheet ID untuk modul User & Configuration.
 * @constant {string}
 */
const USERS_SSID = CONFIG.SPREADSHEET.USER_AND_CONFIG;

/* ========================================================================== */
/*                           PROFIL / USER UPDATE                             */
/* ========================================================================== */

/**
 * Memperbarui data profil User sekaligus mengelola file terkait (digunakan oleh Profil).
 *
 * @param {string} sheetName Nama sheet.
 * @param {string|number} id ID data.
 * @param {Object} payload Data yang akan diperbarui.
 * @param {Object} fileObj Objek file baru.
 * @param {string} oldFileId ID file lama.
 * @param {string} fileHeaderName Nama kolom file.
 * @param {Object} [actorUser] Identitas user aktif untuk log.
 * @returns {*} Hasil proses update.
 */
function updateDataUsersAndFile(sheetName, id, payload, fileObj, oldFileId, fileHeaderName, actorUser) {
  setCurrentLogUser(actorUser);
  if (payload && payload.Password && String(payload.Password).trim() !== "") {
    payload.Password = hashPassword(payload.Password);
  }
  return updateDataAndFile(USERS_SSID, sheetName, CONFIG.FOLDER.USERS, id, payload, fileObj, oldFileId, fileHeaderName);
}
