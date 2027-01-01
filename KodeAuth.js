/**
 * ==========================================================================
 * OTENTIKASI & OTORISASI USER (SSO TOKEN)
 * ==========================================================================
 */

const SSO_TOKEN_EXPIRY_MINUTES = 30;
const SSO_SESSION_SHEET_NAME = "USessions";

/**
 * Memastikan sheet sesi SSO ('USessions') tersedia di spreadsheet USER_AND_CONFIG.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ssAuth - Objek spreadsheet USER_AND_CONFIG.
 * @returns {GoogleAppsScript.Spreadsheet.Sheet} Sheet USessions.
 */
function getOrCreateSessionSheet(ssAuth) {
  let sheet = ssAuth.getSheetByName(SSO_SESSION_SHEET_NAME);
  if (!sheet) {
    sheet = ssAuth.insertSheet(SSO_SESSION_SHEET_NAME);
    const headers = ["Token", "Id_User", "Username", "Created_At", "Expires_At", "Status"];
    sheet.appendRow(headers);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight("bold");
  }
  return sheet;
}

/**
 * Membuat token SSO baru dengan masa berlaku 30 menit dan menyimpannya ke sheet USessions.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ssAuth - Spreadsheet USER_AND_CONFIG.
 * @param {Object} user - Data user terverifikasi.
 * @returns {{token: string, expiresAt: number}} Token dan timestamp kedaluwarsa (ms).
 */
function createSsoToken(ssAuth, user) {
  const lock = LockService.getScriptLock();
  lock.waitLock(5000);

  try {
    const sheet = getOrCreateSessionSheet(ssAuth);
    const now = Date.now();
    const expiresAt = now + (SSO_TOKEN_EXPIRY_MINUTES * 60 * 1000);
    const token = Utilities.getUuid().replace(/-/g, "");
    const createdStr = Utilities.formatDate(new Date(now), Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm:ss");

    sheet.appendRow([
      token,
      String(user.id),
      String(user.username),
      createdStr,
      expiresAt,
      "ACTIVE"
    ]);

    return { token: token, expiresAt: expiresAt };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Mengambil hak akses role dan daftar halaman user pada aplikasi saat ini dari sheet 'UAccess'.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ssAuth - Spreadsheet USER_AND_CONFIG.
 * @param {string|number} userId - ID user.
 * @returns {{role: string|null, pages: string[]}}
 */
function getUserAppAccess(ssAuth, userId) {
  const sheetAccess = ssAuth.getSheetByName("UAccess");
  if (!sheetAccess) throw new Error("Sheet 'UAccess' tidak ditemukan.");

  const dataAccess = sheetAccess.getDataRange().getValues();
  if (dataAccess.length <= 1) {
    return { role: null, pages: [] };
  }

  const headersAccess = dataAccess[0].map(h => String(h).toLowerCase().trim());
  const accUserIdx  = headersAccess.indexOf("id_user");
  const accAppIdx   = headersAccess.indexOf("appname");
  const accRoleIdx  = headersAccess.indexOf("role");
  const accPagesIdx = headersAccess.indexOf("pages");

  if (accUserIdx === -1 || accAppIdx === -1) {
    throw new Error("Kolom 'id_user' atau 'AppName' tidak ditemukan pada sheet UAccess.");
  }

  let userRole = null;
  let userPages = [];

  for (let i = 1; i < dataAccess.length; i++) {
    const accUserId  = String(dataAccess[i][accUserIdx]).trim();
    const accAppName = String(dataAccess[i][accAppIdx]).trim();

    if (accUserId === String(userId).trim() && accAppName === CURRENT_APP_NAME) {
      userRole  = accRoleIdx  > -1 ? String(dataAccess[i][accRoleIdx]).trim()  : "User";
      const raw = accPagesIdx > -1 ? String(dataAccess[i][accPagesIdx]).trim() : "";
      userPages = raw ? raw.split(',').map(p => p.trim()) : [];
      break;
    }
  }

  return { role: userRole, pages: userPages };
}

/**
 * Memvalidasi kredensial login dari dua sumber data:
 * sheet 'Users' (data profil) dan sheet 'UAccess' (hak akses per aplikasi),
 * lalu menerbitkan token SSO berlaku 30 menit.
 *
 * @param {string} username - Input username dari form login.
 * @param {string} password - Input password dari form login.
 * @return {Object} Objek hasil autentikasi beserta token SSO.
 */
function login(username, password) {
  try {
    const ssAuth = SpreadsheetApp.openById(CONFIG.SPREADSHEET.USER_AND_CONFIG);

    // ── 1. VALIDASI SHEET 'Users' ─────────────────────────────────────────────
    const sheetUsers = ssAuth.getSheetByName("Users");
    if (!sheetUsers) throw new Error("Sheet 'Users' tidak ditemukan.");

    const dataUsers = sheetUsers.getDataRange().getValues();
    if (dataUsers.length <= 1) return { status: false, message: "Data user kosong." };

    const headersUsers = dataUsers[0].map(h => String(h).toLowerCase().trim());

    const userIdx  = headersUsers.indexOf("username");
    const passIdx  = headersUsers.indexOf("password");
    const namaIdx  = headersUsers.indexOf("nama");
    const divIdx   = headersUsers.indexOf("divisi");
    const imageIdx = headersUsers.indexOf("image");

    if (userIdx === -1 || passIdx === -1) {
      throw new Error("Kolom 'Username' atau 'Password' tidak ditemukan pada sheet Users.");
    }

    // ── 2. COCOKKAN KREDENSIAL (SHA-256 / Fallback Plaintext) ────────────────
    let validUser = null;
    const inputHash = hashPassword(password);
    const inputRaw = String(password).trim();
    const cleanUser = String(username).toLowerCase().trim();

    for (let i = 1; i < dataUsers.length; i++) {
      const dbUsername = String(dataUsers[i][userIdx]).trim();
      const dbPassword = String(dataUsers[i][passIdx]).trim();

      if (dbUsername.toLowerCase() === cleanUser && (dbPassword === inputHash || dbPassword === inputRaw)) {
        validUser = {
          id      : dataUsers[i][0],
          username: dbUsername,
          nama    : namaIdx  > -1 ? dataUsers[i][namaIdx]                  : "",
          divisi  : divIdx   > -1 ? dataUsers[i][divIdx]                   : "",
          image   : imageIdx > -1 ? String(dataUsers[i][imageIdx]).trim()  : ""
        };
        break;
      }
    }

    if (!validUser) {
      return { status: false, message: "Username atau password salah." };
    }

    // ── 3. CEK HAK AKSES DI SHEET 'UAccess' ──────────────────────────────────
    const access = getUserAppAccess(ssAuth, validUser.id);
    if (!access.role) {
      return {
        status  : false,
        message : `Kredensial benar, tetapi Anda tidak memiliki hak akses untuk masuk ke aplikasi ${CURRENT_APP_NAME}.`
      };
    }

    // ── 4. TERBITKAN TOKEN SSO (30 MENIT) ─────────────────────────────────────
    const tokenData = createSsoToken(ssAuth, validUser);

    // ── 5. GABUNGKAN & KEMBALIKAN DATA USER ───────────────────────────────────
    validUser.role           = access.role;
    validUser.pages          = access.pages;
    validUser.token          = tokenData.token;
    validUser.tokenExpiresAt = tokenData.expiresAt;

    return {
      status    : true,
      user      : validUser,
      token     : tokenData.token,
      expiresAt : tokenData.expiresAt
    };

  } catch (error) {
    return { status: false, message: `Error Autentikasi: ${error.message}` };
  }
}

/**
 * Memvalidasi token SSO dari parameter URL dan mengembalikan profil + hak akses user
 * untuk aplikasi yang sedang dibuka.
 *
 * @param {string} token - Token SSO dari parameter URL (?token=...).
 * @return {Object} Hasil validasi token dan objek user jika valid.
 */
function loginWithToken(token) {
  try {
    const cleanToken = String(token || "").trim();
    if (!cleanToken) {
      return { status: false, expired: true, message: "Token SSO tidak ditemukan." };
    }

    const ssAuth = SpreadsheetApp.openById(CONFIG.SPREADSHEET.USER_AND_CONFIG);
    const sessionSheet = getOrCreateSessionSheet(ssAuth);
    const sessionData = sessionSheet.getDataRange().getValues();

    let foundRowIndex = -1;
    let sessionUserId = null;
    let expiresAtMs = 0;
    let sessionStatus = "";

    for (let i = 1; i < sessionData.length; i++) {
      if (String(sessionData[i][0]).trim() === cleanToken) {
        foundRowIndex = i + 1;
        sessionUserId = String(sessionData[i][1]).trim();
        const rawExp = sessionData[i][4];
        expiresAtMs = rawExp instanceof Date ? rawExp.getTime() : Number(rawExp);
        sessionStatus = String(sessionData[i][5] || "").trim().toUpperCase();
        break;
      }
    }

    if (foundRowIndex === -1 || sessionStatus !== "ACTIVE") {
      return {
        status: false,
        expired: true,
        message: "Token SSO tidak valid atau sesi telah berakhir. Silakan login ulang."
      };
    }

    if (!expiresAtMs || Date.now() >= expiresAtMs) {
      sessionSheet.getRange(foundRowIndex, 6).setValue("EXPIRED");
      return {
        status: false,
        expired: true,
        message: "Masa berlaku token SSO telah habis (30 menit). Silakan login ulang."
      };
    }

    // Ambil data profil user dari sheet 'Users'
    const sheetUsers = ssAuth.getSheetByName("Users");
    if (!sheetUsers) throw new Error("Sheet 'Users' tidak ditemukan.");

    const dataUsers = sheetUsers.getDataRange().getValues();
    const headersUsers = dataUsers[0].map(h => String(h).toLowerCase().trim());
    const userIdx  = headersUsers.indexOf("username");
    const namaIdx  = headersUsers.indexOf("nama");
    const divIdx   = headersUsers.indexOf("divisi");
    const imageIdx = headersUsers.indexOf("image");

    let validUser = null;
    for (let i = 1; i < dataUsers.length; i++) {
      if (String(dataUsers[i][0]).trim() === sessionUserId) {
        validUser = {
          id      : dataUsers[i][0],
          username: userIdx  > -1 ? String(dataUsers[i][userIdx]).trim()  : "",
          nama    : namaIdx  > -1 ? dataUsers[i][namaIdx]                 : "",
          divisi  : divIdx   > -1 ? dataUsers[i][divIdx]                  : "",
          image   : imageIdx > -1 ? String(dataUsers[i][imageIdx]).trim() : ""
        };
        break;
      }
    }

    if (!validUser) {
      return { status: false, expired: true, message: "Data user untuk token ini tidak ditemukan." };
    }

    // Cek hak akses pada aplikasi tujuan
    const access = getUserAppAccess(ssAuth, validUser.id);
    if (!access.role) {
      return {
        status: false,
        expired: false,
        message: `Anda tidak memiliki hak akses untuk masuk ke aplikasi ${CURRENT_APP_NAME}.`
      };
    }

    validUser.role           = access.role;
    validUser.pages          = access.pages;
    validUser.token          = cleanToken;
    validUser.tokenExpiresAt = expiresAtMs;

    return {
      status    : true,
      user      : validUser,
      token     : cleanToken,
      expiresAt : expiresAtMs
    };

  } catch (error) {
    return { status: false, message: `Error Validasi Token: ${error.message}` };
  }
}

/**
 * Menonaktifkan token SSO di sheet USessions saat user logout atau sesi habis.
 * @param {string} token - Token SSO yang akan dinonaktifkan.
 * @returns {boolean} True jika berhasil dinonaktifkan.
 */
function revokeSsoToken(token) {
  try {
    const cleanToken = String(token || "").trim();
    if (!cleanToken) return false;

    const ssAuth = SpreadsheetApp.openById(CONFIG.SPREADSHEET.USER_AND_CONFIG);
    const sessionSheet = ssAuth.getSheetByName(SSO_SESSION_SHEET_NAME);
    if (!sessionSheet) return false;

    const data = sessionSheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim() === cleanToken) {
        sessionSheet.getRange(i + 1, 6).setValue("REVOKED");
        return true;
      }
    }
    return false;
  } catch (e) {
    Logger.log("Gagal revoke token SSO: " + e.message);
    return false;
  }
}

/**
 * Menambahkan parameter token SSO secara aman ke URL aplikasi Apps Script.
 * @param {string} baseUrl - URL Web App tujuan.
 * @param {string} token - Token SSO aktif.
 * @returns {string} URL dengan parameter token.
 */
function appendTokenToUrl(baseUrl, token) {
  const cleanUrl = String(baseUrl || "").trim();
  const cleanToken = String(token || "").trim();
  if (!cleanUrl || !cleanToken) return cleanUrl;

  const separator = cleanUrl.indexOf("?") !== -1 ? "&" : "?";
  return cleanUrl + separator + "token=" + encodeURIComponent(cleanToken);
}

/**
 * Mengambil daftar aplikasi dari sheet 'applist' sesuai hak akses user di 'UAccess',
 * dengan token SSO otomatis disisipkan ke setiap URL aplikasi.
 *
 * @param {string|number} userId - ID user yang login.
 * @param {string} token - Token SSO aktif milik user.
 * @returns {Array<Object>} Daftar objek aplikasi {id, appName, nama, deskripsi, logoId, url}.
 */
function getAuthorizedApps(userId, token) {
  try {
    const ssAuth = SpreadsheetApp.openById(CONFIG.SPREADSHEET.USER_AND_CONFIG);
    const sheetAccess = ssAuth.getSheetByName("UAccess");
    const sheetAppList = ssAuth.getSheetByName("applist");
    if (!sheetAccess || !sheetAppList) return [];

    // 1. Kumpulkan AppName yang diizinkan untuk userId
    const dataAccess = sheetAccess.getDataRange().getValues();
    const headersAcc = dataAccess[0].map(h => String(h).toLowerCase().trim());
    const accUserIdx = headersAcc.indexOf("id_user");
    const accAppIdx  = headersAcc.indexOf("appname");
    if (accUserIdx === -1 || accAppIdx === -1) return [];

    const allowedApps = {};
    for (let i = 1; i < dataAccess.length; i++) {
      if (String(dataAccess[i][accUserIdx]).trim() === String(userId).trim()) {
        const appKey = String(dataAccess[i][accAppIdx]).trim();
        if (appKey) allowedApps[appKey.toLowerCase()] = true;
      }
    }

    // 2. Baca sheet 'applist' dan filter sesuai allowedApps
    const dataApps = sheetAppList.getDataRange().getValues();
    if (dataApps.length <= 1) return [];

    const headersApps = dataApps[0].map(h => String(h).toLowerCase().trim());
    const namaIdx     = headersApps.indexOf("nama");
    const appNameIdx  = headersApps.indexOf("appname");
    const descIdx     = headersApps.indexOf("deskripsi");
    const logoIdx     = headersApps.indexOf("logo");
    let urlIdx        = headersApps.indexOf("url");
    if (urlIdx === -1) urlIdx = headersApps.indexOf("link");

    const results = [];
    for (let i = 1; i < dataApps.length; i++) {
      const row = dataApps[i];
      const nama = namaIdx > -1 ? String(row[namaIdx] || "").trim() : "";
      const appCode = appNameIdx > -1 ? String(row[appNameIdx] || "").trim() : nama;

      const isAllowed = allowedApps[appCode.toLowerCase()] || allowedApps[nama.toLowerCase()];
      if (!isAllowed) continue;

      const rawUrl = urlIdx > -1 ? String(row[urlIdx] || "").trim() : "";
      results.push({
        id: row[0],
        appName: appCode || nama,
        nama: nama || appCode,
        deskripsi: descIdx > -1 ? String(row[descIdx] || "") : "",
        logoId: logoIdx > -1 ? String(row[logoIdx] || "").trim() : "",
        url: appendTokenToUrl(rawUrl, token)
      });
    }

    return results;
  } catch (e) {
    Logger.log("Gagal memuat daftar aplikasi SSO: " + e.message);
    return [];
  }
}

/**
 * Memverifikasi hak akses admin untuk gerbang keamanan halaman khusus.
 * @param {string} username
 * @param {string} password
 * @return {boolean} True jika kredensial benar dan role adalah admin.
 */
function verifyAdmin(username, password) {
  const loginAttempt = login(username, password);
  
  if (loginAttempt.status && loginAttempt.user.role.toLowerCase().includes('admin')) {
    return true;
  }
  return false;
}

/**
 * Menghasilkan hash SHA-256 dari string password.
 * @param {string} str - String password.
 * @return {string} Hex string hasil hash SHA-256.
 */
function hashPassword(str) {
  if (!str) return "";
  const rawHash = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    String(str).trim(),
    Utilities.Charset.UTF_8
  );
  let output = "";
  for (let i = 0; i < rawHash.length; i++) {
    let byteVal = rawHash[i];
    if (byteVal < 0) byteVal += 256;
    let byteHex = byteVal.toString(16);
    if (byteHex.length === 1) byteHex = "0" + byteHex;
    output += byteHex;
  }
  return output;
}
