/**
 * ==========================================================================
 * HANDLER WEB APP & TEMPLATING
 * ==========================================================================
 */

/**
 * Menyisipkan konten file HTML ke dalam template utama.
 * @param {string} filename - Nama file HTML.
 * @return {string} Konten HTML.
 */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/**
 * Memuat konten halaman HTML secara dinamis.
 * @param {string} page - Nama file HTML (contoh: "Dashboard" atau "List_MOU").
 * @return {string} Konten HTML atau pesan error.
 */
function loadPage(page) {
  try {
    return HtmlService.createHtmlOutputFromFile(page).getContent();
  } catch (e) {
    try {
      return HtmlService.createHtmlOutputFromFile("core/" + page).getContent();
    } catch (e2) {
    return `<div class="alert alert-danger">Halaman <strong>${page}</strong> tidak ditemukan.</div>`;
  }
}
}

/**
 * Handler utama untuk Web App (EntryPoint).
 * Membaca parameter ?token=... untuk diteruskan ke frontend SPA.
 * @param {Object} e - Event object.
 * @return {GoogleAppsScript.HTML.HtmlOutput}
 */
function doGet(e) {
  let appName = "Sistem Informasi"; // Nama default jika konfigurasi tidak ditemukan

  try {
    const appConfig = getAppConfig();
    if (appConfig && appConfig.namaAplikasi) {
      appName = appConfig.namaAplikasi;
    }
  } catch (err) {
    Logger.log("Gagal memuat konfigurasi nama aplikasi: " + err.message);
  }

  const template = HtmlService.createTemplateFromFile("core/Index");
  template.ssoToken = (e && e.parameter && e.parameter.token) ? String(e.parameter.token).trim() : "";

  return template
    .evaluate()
    .setTitle(appName)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}
