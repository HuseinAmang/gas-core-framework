/**
 * ==========================================================================
 * KONFIGURASI GLOBAL & SKEMA VALIDASI
 * ==========================================================================
 */

const CURRENT_APP_NAME = "Reqruit";

/**
 * Konfigurasi sistem global yang memuat ID spreadsheet, ID folder Drive,
 * dan aturan validasi (skema) untuk setiap entitas data.
 * @constant {Object} CONFIG
 * @property {Object} SPREADSHEET - ID Google Spreadsheet untuk berbagai keperluan.
 * @property {Object} FOLDER - ID Google Drive untuk penyimpanan aset.
 * @property {Object} SCHEMAS - Definisi aturan validasi kolom untuk tiap sheet.
 */
const CONFIG = {
  SPREADSHEET: {
    USER_AND_CONFIG: "1nX5SjHs8Eqz3HMwZ8vLYLNCg_bsqetLlP3NtyPZCU54",
    ARSIP_KEGIATAN: "1K8JaKbthwx12SidSW3ixu0XtbuZJO-qS20QZd4ZPyWY",
    // DATA_LAIN: "ID Google Spreadsheet lainnya jika diperlukan"
  },
  FOLDER: {
    USERS: "12Hmg-IQtgbPWTTmbeH0Qp72ExHjkzVpW",
    // LAINNYA: "ID Google Drive lainnya jika diperlukan"
  },

  // Schema-driven validation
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
    },
    "KebutuhanTenagaKerja": {
      "Tanggal FGD": { type: "string", required: true },
      "Nama Perusahaan": { type: "string", required: true },
      "Kabupaten/Kota": { type: "string", required: false },
      "Sektor Industri": { type: "string", required: false },
      "Subsektor/Produk": { type: "string", required: false },
      "Nama PIC/HRD": { type: "string", required: false },
      "Jabatan PIC": { type: "string", required: false },
      "No. Kontak": { type: "string", required: false },
      "Email": { type: "string", required: false },
      "Status Kebutuhan": { type: "string", required: true },
      "Nama Jabatan/Okupasi": { type: "string", required: true },
      "Jumlah Dibutuhkan": { type: "number", required: true },
      "Jumlah Mendesak (0-3 bln)": { type: "number", required: false },
      "Jumlah 4-6 bln": { type: "number", required: false },
      "Jumlah 7-12 bln": { type: "number", required: false },
      "Bulan Pemenuhan": { type: "string", required: false },
      "Tahun Pemenuhan": { type: "number", required: false },
      "Status Rekrutmen": { type: "string", required: false },
      "Pendidikan Minimal": { type: "string", required: false },
      "Pengalaman Minimal (Tahun)": { type: "number", required: false },
      "Kompetensi Teknis Utama": { type: "string", required: false },
      "Kompetensi Nonteknis": { type: "string", required: false },
      "Sertifikasi/Standar Wajib": { type: "string", required: false },
      "Kisaran Upah (opsional)": { type: "string", required: false },
      "Bersedia Fresh Graduate?": { type: "string", required: false },
      "Bersedia Magang?": { type: "string", required: false },
      "Bersedia Rekrut Alumni BPVP?": { type: "string", required: false },
      "Bersedia Terlibat Kurikulum/Instruktur?": { type: "string", required: false },
      "Kuota Magang (Jumlah Orang)": { type: "number", required: false },
      "Komitmen Rekrutmen (Jumlah Orang)": { type: "number", required: false },
      "Bukti/Dasar Kebutuhan": { type: "string", required: false },
      "Catatan/Tindak Lanjut": { type: "string", required: false },
      "Tanggal Update": { type: "string", required: false }
    }
  }
};
