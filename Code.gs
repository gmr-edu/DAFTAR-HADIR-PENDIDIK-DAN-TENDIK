/**
 * ============================================================================
 * PORTAL ADMINISTRASI GURU - SDI HIDAYATULLAH TAMAN HUDAYA
 * Backend Google Apps Script (Code.gs)
 * ============================================================================
 * Fitur:
 * - Penyimpanan terpusat di Google Spreadsheet (jika terhubung/di-deploy).
 * - Mode manual jam kedatangan & kepulangan (tanpa validasi GPS).
 * - Password Guru bawaan: "SDI 1028" (mendukung password kustom per guru).
 * - Password Admin: "Tahura*1028".
 */

const SCRIPT_PROP = PropertiesService.getScriptProperties();
const DEFAULT_TEACHER_PW = "SDI 1028";
const ADMIN_PW = "Tahura*1028";

const SHEET_NAMES = {
  ATTENDANCE: "Rekap_Kehadiran",
  JOURNAL: "Jurnal_Pengganti",
  SETTINGS: "Pengaturan_Portal",
  PASSWORDS: "Password_Guru"
};

/**
 * Merender antarmuka web aplikasi saat URL Web App diakses.
 */
function doGet(e) {
  return HtmlService.createHtmlOutputFromFile("index")
    .setTitle("Portal Administrasi Guru - SDI Hidayatullah Taman Hudaya")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag("viewport", "width=device-width, initial-scale=1.0");
}

/**
 * Mengambil atau membuat objek Spreadsheet aktif/tersimpan.
 */
function getTargetSpreadsheet() {
  try {
    const active = SpreadsheetApp.getActiveSpreadsheet();
    if (active) return active;
  } catch (err) {
    // Abaikan jika dijalankan dari standalone script tanpa active spreadsheet
  }

  let ssId = SCRIPT_PROP.getProperty("PORTAL_SPREADSHEET_ID");
  if (ssId) {
    try {
      return SpreadsheetApp.openById(ssId);
    } catch (err) {
      ssId = null;
    }
  }

  if (!ssId) {
    const created = SpreadsheetApp.create("Database Portal Administrasi SDI Hidayatullah Taman Hudaya");
    SCRIPT_PROP.setProperty("PORTAL_SPREADSHEET_ID", created.getId());
    return created;
  }
}

/**
 * Memastikan sheet dengan nama dan header tertentu tersedia.
 */
function ensureSheet(ss, sheetName, headers) {
  let sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
  }
  if (headers && headers.length > 0 && sheet.getLastRow() === 0) {
    sheet.appendRow(headers);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight("bold");
  }
  return sheet;
}

/**
 * Normalisasi teks nama untuk pencocokan yang konsisten.
 */
function normalizeNameKey(text) {
  return String(text || "")
    .toLowerCase()
    .replace(/[\u2018\u2019`\u00b4]/g, "'")
    .replace(/[^a-z0-9]/g, "");
}

/**
 * Normalisasi password (mengabaikan spasi dan huruf besar/kecil).
 */
function normalizePassword(pw) {
  return String(pw || "").replace(/\s+/g, "").toLowerCase();
}

/**
 * Mengambil password tersimpan untuk guru tertentu (jika sudah pernah diganti).
 */
function getCustomTeacherPassword(teacherName) {
  try {
    const ss = getTargetSpreadsheet();
    const sheet = ensureSheet(ss, SHEET_NAMES.PASSWORDS, [
      "NameKey",
      "Nama_Guru",
      "Password",
      "Diperbarui_Pada"
    ]);
    const rows = sheet.getDataRange().getValues();
    const key = normalizeNameKey(teacherName);
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0] || "") === key && String(rows[i][2] || "").trim() !== "") {
        return String(rows[i][2]).trim();
      }
    }
    return "";
  } catch (err) {
    return "";
  }
}

/**
 * Memverifikasi kredensial masuk Guru atau Admin.
 */
function verifyPortalLogin(payload) {
  try {
    const role = (payload && payload.role) || "guru";
    const rawPass = (payload && payload.password) || "";

    if (role === "admin") {
      if (String(rawPass).trim() !== ADMIN_PW) {
        return { ok: false, message: "Password Admin salah!" };
      }
      return {
        ok: true,
        role: "admin",
        name: "Admin / Piket",
        message: "Berhasil masuk sebagai Admin."
      };
    }

    const teacherName = String((payload && payload.name) || "").replace(/\s+/g, " ").trim();
    if (!teacherName) {
      return { ok: false, message: "Nama lengkap wajib diisi." };
    }

    const customPw = getCustomTeacherPassword(teacherName);
    const expectedPw = customPw || DEFAULT_TEACHER_PW;

    if (normalizePassword(rawPass) !== normalizePassword(expectedPw)) {
      return { ok: false, message: "Password salah!" };
    }

    return {
      ok: true,
      role: "guru",
      name: teacherName,
      message: "Berhasil masuk sebagai Guru."
    };
  } catch (err) {
    return { ok: false, message: "Terjadi kesalahan sistem: " + err.message };
  }
}

/**
 * Mengganti password guru dan menyimpannya ke sheet Password_Guru.
 */
function updateTeacherPassword(payload) {
  try {
    const name = String((payload && payload.name) || "").replace(/\s+/g, " ").trim();
    const oldPassword = (payload && payload.oldPassword) || "";
    const newPassword = String((payload && payload.newPassword) || "").trim();

    if (!name) {
      return { ok: false, message: "Nama guru wajib diisi." };
    }
    if (newPassword.length < 4) {
      return { ok: false, message: "Password baru minimal 4 karakter." };
    }

    const currentPw = getCustomTeacherPassword(name) || DEFAULT_TEACHER_PW;
    if (normalizePassword(oldPassword) !== normalizePassword(currentPw)) {
      return { ok: false, message: "Password lama salah!" };
    }

    const ss = getTargetSpreadsheet();
    const sheet = ensureSheet(ss, SHEET_NAMES.PASSWORDS, [
      "NameKey",
      "Nama_Guru",
      "Password",
      "Diperbarui_Pada"
    ]);

    const key = normalizeNameKey(name);
    const nowStr = Utilities.formatDate(new Date(), "Asia/Makassar", "yyyy-MM-dd HH:mm:ss");
    const rows = sheet.getDataRange().getValues();
    let foundRow = -1;

    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0] || "") === key) {
        foundRow = i + 1;
        break;
      }
    }

    if (foundRow > 0) {
      sheet.getRange(foundRow, 1, 1, 4).setValues([[key, name, newPassword, nowStr]]);
    } else {
      sheet.appendRow([key, name, newPassword, nowStr]);
    }

    return { ok: true, message: "Password berhasil diperbarui." };
  } catch (err) {
    return { ok: false, message: "Gagal memperbarui password: " + err.message };
  }
}

/**
 * Menyimpan data kehadiran manual (tanpa GPS) ke Google Spreadsheet.
 */
function saveManualAttendance(entry) {
  try {
    const ss = getTargetSpreadsheet();
    const sheet = ensureSheet(ss, SHEET_NAMES.ATTENDANCE, [
      "Timestamp",
      "DateKey",
      "Nama_Guru",
      "Jabatan",
      "Jam_Datang",
      "Jam_Pulang",
      "Status",
      "Keterangan"
    ]);

    const nowStr = Utilities.formatDate(new Date(), "Asia/Makassar", "yyyy-MM-dd HH:mm:ss");
    const dateKey = String(entry.dateKey || "").trim();
    const name = String(entry.name || "").trim();
    const role = String(entry.role || "").trim();
    const timeIn = String(entry.timeIn || "").trim();
    const timeOut = String(entry.timeOut || "").trim();
    const status = String(entry.status || "Hadir").trim();
    const note = String(entry.note || "").trim();

    if (!name || !dateKey) {
      return { ok: false, message: "Nama dan tanggal wajib diisi." };
    }

    const data = sheet.getDataRange().getValues();
    let targetRow = -1;
    const normTargetName = normalizeNameKey(name);

    for (let i = 1; i < data.length; i++) {
      if (String(data[i][1] || "") === dateKey && normalizeNameKey(data[i][2]) === normTargetName) {
        targetRow = i + 1;
        break;
      }
    }

    const rowValues = [nowStr, dateKey, name, role, timeIn, timeOut, status, note];
    if (targetRow > 0) {
      sheet.getRange(targetRow, 1, 1, rowValues.length).setValues([rowValues]);
    } else {
      sheet.appendRow(rowValues);
    }

    return { ok: true, message: "Kehadiran manual tersimpan ke Spreadsheet." };
  } catch (err) {
    return { ok: false, message: "Gagal menyimpan kehadiran: " + err.message };
  }
}

/**
 * Menyimpan entri Jurnal Guru Pengganti ke Google Spreadsheet.
 */
function saveSubstituteJournal(entry) {
  try {
    const ss = getTargetSpreadsheet();
    const sheet = ensureSheet(ss, SHEET_NAMES.JOURNAL, [
      "ID",
      "Timestamp",
      "Tanggal",
      "Jam_Ke",
      "Kelas",
      "Mata_Pelajaran",
      "Guru_Utama",
      "Guru_Pengganti",
      "Materi",
      "Absensi",
      "Catatan",
      "Status_Tugas",
      "Tindak_Lanjut",
      "Pengesahan_Lain"
    ]);

    const id = String(entry.id || Date.now());
    const nowStr = Utilities.formatDate(new Date(), "Asia/Makassar", "yyyy-MM-dd HH:mm:ss");
    const rowValues = [
      id,
      nowStr,
      String(entry.tanggal || ""),
      String(entry.jamKe || ""),
      String(entry.kelas || ""),
      String(entry.mapel || ""),
      String(entry.guruUtama || ""),
      String(entry.guruPengganti || ""),
      String(entry.materi || ""),
      String(entry.absensi || "Nihil"),
      String(entry.catatan || ""),
      String(entry.statusTugas || "Dikumpulkan Hari Ini"),
      String(entry.tindakLanjut || ""),
      String(entry.pengesahanLain || "")
    ];

    const data = sheet.getDataRange().getValues();
    let existingRow = -1;
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0] || "") === id) {
        existingRow = i + 1;
        break;
      }
    }

    if (existingRow > 0) {
      sheet.getRange(existingRow, 1, 1, rowValues.length).setValues([rowValues]);
    } else {
      sheet.appendRow(rowValues);
    }

    return { ok: true, message: "Jurnal guru pengganti tersimpan ke Spreadsheet." };
  } catch (err) {
    return { ok: false, message: "Gagal menyimpan jurnal: " + err.message };
  }
}

/**
 * Menghapus entri Jurnal Guru Pengganti berdasarkan ID.
 */
function deleteSubstituteJournal(id) {
  try {
    const ss = getTargetSpreadsheet();
    const sheet = ss.getSheetByName(SHEET_NAMES.JOURNAL);
    if (!sheet) return { ok: true, message: "Data sudah bersih." };

    const data = sheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0] || "") === String(id)) {
        sheet.deleteRow(i + 1);
        return { ok: true, message: "Data jurnal dihapus dari Spreadsheet." };
      }
    }
    return { ok: true, message: "Data tidak ditemukan." };
  } catch (err) {
    return { ok: false, message: "Gagal menghapus jurnal: " + err.message };
  }
}

/**
 * Mengambil seluruh data rekap kehadiran dan jurnal dari Spreadsheet.
 */
function getPortalSnapshot() {
  try {
    const ss = getTargetSpreadsheet();
    const attSheet = ensureSheet(ss, SHEET_NAMES.ATTENDANCE, [
      "Timestamp",
      "DateKey",
      "Nama_Guru",
      "Jabatan",
      "Jam_Datang",
      "Jam_Pulang",
      "Status",
      "Keterangan"
    ]);
    const jrnSheet = ensureSheet(ss, SHEET_NAMES.JOURNAL, [
      "ID",
      "Timestamp",
      "Tanggal",
      "Jam_Ke",
      "Kelas",
      "Mata_Pelajaran",
      "Guru_Utama",
      "Guru_Pengganti",
      "Materi",
      "Absensi",
      "Catatan",
      "Status_Tugas",
      "Tindak_Lanjut",
      "Pengesahan_Lain"
    ]);

    const attRows = attSheet.getDataRange().getValues().slice(1).map(r => ({
      timestamp: String(r[0] || ""),
      dateKey: String(r[1] || ""),
      name: String(r[2] || ""),
      role: String(r[3] || ""),
      timeIn: String(r[4] || ""),
      timeOut: String(r[5] || ""),
      status: String(r[6] || "Hadir"),
      note: String(r[7] || "")
    }));

    const jrnRows = jrnSheet.getDataRange().getValues().slice(1).map(r => ({
      id: r[0] || Date.now(),
      tanggal: String(r[2] || ""),
      jamKe: String(r[3] || ""),
      kelas: String(r[4] || ""),
      mapel: String(r[5] || ""),
      guruUtama: String(r[6] || ""),
      guruPengganti: String(r[7] || ""),
      materi: String(r[8] || ""),
      absensi: String(r[9] || "Nihil"),
      catatan: String(r[10] || ""),
      statusTugas: String(r[11] || "Dikumpulkan Hari Ini"),
      tindakLanjut: String(r[12] || ""),
      pengesahanLain: String(r[13] || ""),
      signatureDataUrl: ""
    }));

    return {
      ok: true,
      attendance: attRows,
      journals: jrnRows
    };
  } catch (err) {
    return {
      ok: false,
      message: err.message,
      attendance: [],
      journals: []
    };
  }
}
