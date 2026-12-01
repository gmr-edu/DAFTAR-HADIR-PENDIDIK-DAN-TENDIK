/**
 * ============================================================================
 * PORTAL ADMINISTRASI GURU - SDI HIDAYATULLAH TAMAN HUDAYA
 * Backend Google Apps Script (Code.gs) - Mode Kedatangan & Kepulangan Manual
 * ============================================================================
 * Konfigurasi:
 * - Password Guru bawaan : "SDI 1028" (mendukung password kustom per guru).
 * - Password Admin       : "Tahura*1028".
 * - Input jam datang & pulang dilakukan secara manual tanpa validasi GPS.
 */

const SCRIPT_PROP = PropertiesService.getScriptProperties();
const DEFAULT_TEACHER_PW = "SDI 1028";
const ADMIN_PW = "Tahura*1028";
const TIMEZONE_ID = "Asia/Makassar";

const SHEET_NAMES = {
  ATTENDANCE: "Rekap_Kehadiran",
  JOURNAL: "Jurnal_Pengganti",
  PASSWORDS: "Password_Guru",
  SETTINGS: "Pengaturan_Portal"
};

/**
 * Merender halaman web aplikasi saat Web App diakses.
 */
function doGet(e) {
  return HtmlService.createHtmlOutputFromFile("index")
    .setTitle("Portal Administrasi Guru - SDI Hidayatullah Taman Hudaya")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag("viewport", "width=device-width, initial-scale=1.0");
}

/**
 * Mengambil Spreadsheet aktif atau membuat/membuka Spreadsheet database portal.
 */
function getTargetSpreadsheet() {
  try {
    const active = SpreadsheetApp.getActiveSpreadsheet();
    if (active) return active;
  } catch (err) {
    // Abaikan jika skrip berdiri sendiri (standalone)
  }

  let ssId = SCRIPT_PROP.getProperty("PORTAL_SPREADSHEET_ID");
  if (ssId) {
    try {
      return SpreadsheetApp.openById(ssId);
    } catch (err) {
      ssId = null;
    }
  }

  const created = SpreadsheetApp.create("Database Portal Administrasi SDI Hidayatullah Taman Hudaya");
  SCRIPT_PROP.setProperty("PORTAL_SPREADSHEET_ID", created.getId());
  return created;
}

/**
 * Memastikan sheet beserta baris header-nya tersedia.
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
 * Normalisasi kunci nama untuk pencocokan konsisten.
 */
function normalizeNameKey(text) {
  return String(text || "")
    .toLowerCase()
    .replace(/[\u2018\u2019`\u00b4]/g, "'")
    .replace(/[^a-z0-9]/g, "");
}

/**
 * Normalisasi password (mengabaikan spasi berlebih dan huruf kapital).
 */
function normalizePassword(pw) {
  return String(pw || "").replace(/\s+/g, "").toLowerCase();
}

/**
 * Mengambil password kustom guru dari sheet Password_Guru bila sudah pernah diubah.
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

    const expectedPw = getCustomTeacherPassword(teacherName) || DEFAULT_TEACHER_PW;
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
 * Memperbarui password guru dan menyimpannya ke sheet Password_Guru.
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
    const nowStr = Utilities.formatDate(new Date(), TIMEZONE_ID, "yyyy-MM-dd HH:mm:ss");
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
 * Menyimpan atau memperbarui data kehadiran manual (kedatangan & kepulangan isi manual).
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

    const nowStr = Utilities.formatDate(new Date(), TIMEZONE_ID, "yyyy-MM-dd HH:mm:ss");
    const dateKey = String((entry && entry.dateKey) || "").trim();
    const name = String((entry && entry.name) || "").trim();
    const role = String((entry && entry.role) || "").trim();
    const timeIn = String((entry && entry.timeIn) || "").trim();
    const timeOut = String((entry && entry.timeOut) || "").trim();
    const status = String((entry && entry.status) || "Hadir").trim();
    const note = String((entry && entry.note) || "").trim();

    if (!name || !dateKey) {
      return { ok: false, message: "Nama dan tanggal wajib diisi." };
    }

    const data = sheet.getDataRange().getValues();
    const normTarget = normalizeNameKey(name);
    let targetRow = -1;

    for (let i = 1; i < data.length; i++) {
      if (String(data[i][1] || "") === dateKey && normalizeNameKey(data[i][2]) === normTarget) {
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
 * Menyimpan atau memperbarui entri Jurnal Guru Pengganti ke sheet Jurnal_Pengganti.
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

    const id = String((entry && entry.id) || Date.now());
    const nowStr = Utilities.formatDate(new Date(), TIMEZONE_ID, "yyyy-MM-dd HH:mm:ss");
    const rowValues = [
      id,
      nowStr,
      String((entry && entry.tanggal) || ""),
      String((entry && entry.jamKe) || ""),
      String((entry && entry.kelas) || ""),
      String((entry && entry.mapel) || ""),
      String((entry && entry.guruUtama) || ""),
      String((entry && entry.guruPengganti) || ""),
      String((entry && entry.materi) || ""),
      String((entry && entry.absensi) || "Nihil"),
      String((entry && entry.catatan) || ""),
      String((entry && entry.statusTugas) || "Dikumpulkan Hari Ini"),
      String((entry && entry.tindakLanjut) || ""),
      String((entry && entry.pengesahanLain) || "")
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
 * Menghapus satu entri Jurnal Guru Pengganti berdasarkan ID.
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
