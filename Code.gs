/**
 * ============================================================================
 * BACKEND GOOGLE APPS SCRIPT - PORTAL ADMINISTRASI GURU TERPADU
 * SDI Hidayatullah Taman Hudaya
 * ============================================================================
 */

const SHEET_ATTENDANCE = "Daftar_Hadir";
const SHEET_JOURNALS = "Jurnal_Pengganti";
const SHEET_PASSWORDS = "Password_Guru";

const DEFAULT_TEACHER_PW = "SDI 1028";
const ADMIN_PW = "Tahura*1028";

const OFFICIAL_STAFF = [
  "Siti Mariam, S.Pd., Gr.",
  "Siti Ubaidah, S.Pd.I., Gr.",
  "Hamidah, S.Pd., Gr.",
  "Gesit Muji Rahayu, S.S., Gr.",
  "Mariah Olfah, S.Pd., Gr.",
  "Halimatus Sa'diah, S.Pd., Gr.",
  "Ratna Sari, S.Pd., Gr.",
  "Naily Magfiroh, S.Pd., Gr.",
  "Siti Makiah, M.Pd.",
  "Fhaizah, S.Pd.",
  "Alpisah, S.Pd.",
  "Rabiatul Adawiah, S. Pd.",
  "Yuliana Hidayati, SE.",
  "Nur Ishmah, S.Pd."
];

function doGet() {
  try {
    ensureSheetsInitialized();
    return HtmlService.createHtmlOutputFromFile("index")
      .setTitle("Portal Administrasi Guru - SDI Hidayatullah Taman Hudaya")
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .addMetaTag("viewport", "width=device-width, initial-scale=1.0");
  } catch (err) {
    return HtmlService.createHtmlOutput(
      "<div style='font-family:sans-serif;padding:24px;color:#7f1d1d;'>" +
      "<h3>Terjadi Kesalahan Memuat Aplikasi</h3>" +
      "<p>" + String(err && err.message ? err.message : err) + "</p>" +
      "</div>"
    );
  }
}

function getSpreadsheet() {
  const props = PropertiesService.getScriptProperties();
  const savedId = props.getProperty("SPREADSHEET_ID");
  if (savedId) {
    try {
      return SpreadsheetApp.openById(savedId);
    } catch (e) {
      // Lanjut ke fallback apabila ID sebelumnya tidak dapat diakses
    }
  }

  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) {
    props.setProperty("SPREADSHEET_ID", active.getId());
    return active;
  }

  const created = SpreadsheetApp.create("Portal_Administrasi_SDI_Hidayatullah");
  props.setProperty("SPREADSHEET_ID", created.getId());
  return created;
}

function ensureSheetsInitialized() {
  const ss = getSpreadsheet();

  let attSheet = ss.getSheetByName(SHEET_ATTENDANCE);
  if (!attSheet) {
    attSheet = ss.insertSheet(SHEET_ATTENDANCE);
    attSheet.appendRow([
      "ID", "Date_Key", "Hari", "Nama", "Jabatan",
      "Jam_Datang", "Jam_Pulang", "Status", "Keterangan", "Updated_At"
    ]);
    attSheet.setFrozenRows(1);
  }

  let jurSheet = ss.getSheetByName(SHEET_JOURNALS);
  if (!jurSheet) {
    jurSheet = ss.insertSheet(SHEET_JOURNALS);
    jurSheet.appendRow([
      "ID", "Tanggal", "Jam_Ke", "Kelas", "Mapel",
      "Guru_Utama", "Guru_Pengganti", "Materi", "Absensi",
      "Catatan", "Status_Tugas", "Tindak_Lanjut", "Signature_Data_URL", "Updated_At"
    ]);
    jurSheet.setFrozenRows(1);
  }

  let pwSheet = ss.getSheetByName(SHEET_PASSWORDS);
  if (!pwSheet) {
    pwSheet = ss.insertSheet(SHEET_PASSWORDS);
    pwSheet.appendRow(["Nama_Resmi", "Nama_Key", "Password", "Updated_At"]);
    pwSheet.setFrozenRows(1);
  }
}

function normalizeNameKey(text) {
  return String(text || "")
    .toLowerCase()
    .replace(/[\u2018\u2019`\u00b4']/g, "")
    .replace(/[^a-z0-9]/g, "");
}

function normalizePassKey(text) {
  return String(text || "").replace(/\s+/g, "").toLowerCase();
}

function resolveOfficialStaffName(inputName) {
  const fullKey = normalizeNameKey(inputName);
  const baseKey = normalizeNameKey(String(inputName || "").split(",")[0]);
  if (baseKey.length < 2) return "";

  for (let i = 0; i < OFFICIAL_STAFF.length; i++) {
    const staff = OFFICIAL_STAFF[i];
    const sFull = normalizeNameKey(staff);
    const sBase = normalizeNameKey(staff.split(",")[0]);
    if (
      fullKey === sFull ||
      baseKey === sBase ||
      (fullKey.length >= 3 && (sFull.indexOf(fullKey) === 0 || fullKey.indexOf(sBase) === 0))
    ) {
      return staff;
    }
  }
  return "";
}

function getStoredPasswordForKey(nameKey) {
  ensureSheetsInitialized();
  const sheet = getSpreadsheet().getSheetByName(SHEET_PASSWORDS);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return "";

  const rows = sheet.getRange(2, 1, lastRow - 1, 3).getValues();
  for (let i = rows.length - 1; i >= 0; i--) {
    if (String(rows[i][1] || "") === nameKey && String(rows[i][2] || "").trim() !== "") {
      return String(rows[i][2]).trim();
    }
  }
  return "";
}

function verifyPortalLogin(payload) {
  try {
    ensureSheetsInitialized();
    const data = payload || {};
    const role = String(data.role || "guru").toLowerCase();
    const rawPass = String(data.password || "");

    if (role === "admin") {
      if (rawPass.trim() !== ADMIN_PW) {
        return { ok: false, message: "Password Admin salah." };
      }
      return { ok: true, role: "admin", name: "Admin / Piket" };
    }

    const official = resolveOfficialStaffName(data.name) || String(data.name || "").trim();
    if (!official) {
      return { ok: false, message: "Nama wajib diisi." };
    }

    const key = normalizeNameKey(official);
    const storedPw = getStoredPasswordForKey(key);
    const valid = storedPw
      ? (
          normalizePassKey(rawPass) === normalizePassKey(storedPw) ||
          normalizePassKey(rawPass) === normalizePassKey(DEFAULT_TEACHER_PW)
        )
      : normalizePassKey(rawPass) === normalizePassKey(DEFAULT_TEACHER_PW);

    if (!valid) {
      return { ok: false, message: "Password salah." };
    }

    return { ok: true, role: "guru", name: official };
  } catch (err) {
    return { ok: false, message: "Gagal memverifikasi login: " + err.message };
  }
}

function updateTeacherPassword(payload) {
  try {
    ensureSheetsInitialized();
    const data = payload || {};
    const official = resolveOfficialStaffName(data.name);
    if (!official) {
      return { ok: false, message: "Nama guru/tendik tidak ditemukan." };
    }

    const key = normalizeNameKey(official);
    const currentPw = getStoredPasswordForKey(key) || DEFAULT_TEACHER_PW;
    const oldPw = String(data.oldPassword || "");
    const newPw = String(data.newPassword || "").trim();

    if (
      normalizePassKey(oldPw) !== normalizePassKey(currentPw) &&
      normalizePassKey(oldPw) !== normalizePassKey(DEFAULT_TEACHER_PW)
    ) {
      return { ok: false, message: "Password lama tidak sesuai." };
    }

    if (newPw.length < 4) {
      return { ok: false, message: "Password baru minimal 4 karakter." };
    }

    const sheet = getSpreadsheet().getSheetByName(SHEET_PASSWORDS);
    const nowStr = new Date().toISOString();
    const lastRow = sheet.getLastRow();

    if (lastRow >= 2) {
      const keys = sheet.getRange(2, 2, lastRow - 1, 1).getValues();
      for (let i = 0; i < keys.length; i++) {
        if (String(keys[i][0] || "") === key) {
          sheet.getRange(i + 2, 1, 1, 4).setValues([[official, key, newPw, nowStr]]);
          return { ok: true, message: "Password berhasil diperbarui." };
        }
      }
    }

    sheet.appendRow([official, key, newPw, nowStr]);
    return { ok: true, message: "Password berhasil disimpan." };
  } catch (err) {
    return { ok: false, message: "Gagal memperbarui password: " + err.message };
  }
}

function formatClockHHMM(val) {
  const raw = String(val || "").trim().replace(/[^0-9:]/g, "");
  if (!raw) return "";
  let hStr = "00";
  let mStr = "00";
  if (raw.includes(":")) {
    const parts = raw.split(":");
    hStr = parts[0] || "00";
    mStr = parts[1] || "00";
  } else if (raw.length <= 2) {
    hStr = raw;
    mStr = "00";
  } else if (raw.length === 3) {
    hStr = "0" + raw.charAt(0);
    mStr = raw.slice(1);
  } else {
    hStr = raw.slice(0, 2);
    mStr = raw.slice(2, 4);
  }
  const hh = Math.min(23, Math.max(0, parseInt(hStr, 10) || 0));
  const mm = Math.min(59, Math.max(0, parseInt(mStr, 10) || 0));
  return String(hh).padStart(2, "0") + ":" + String(mm).padStart(2, "0");
}

function saveManualAttendance(record) {
  try {
    ensureSheetsInitialized();
    const rec = record || {};
    const sheet = getSpreadsheet().getSheetByName(SHEET_ATTENDANCE);
    const dateKey = String(rec.dateKey || "").trim();
    const name = String(rec.name || "").trim();
    const nameKey = normalizeNameKey(name);
    const nowStr = new Date().toISOString();
    const cleanTimeIn = formatClockHHMM(rec.timeIn);
    const cleanTimeOut = formatClockHHMM(rec.timeOut);

    const rowValues = [
      String(rec.id || ("att_" + new Date().getTime())),
      dateKey,
      String(rec.hari || ""),
      name,
      String(rec.role || ""),
      cleanTimeIn,
      cleanTimeOut,
      String(rec.status || "Hadir"),
      String(rec.note || ""),
      nowStr
    ];

    const lastRow = sheet.getLastRow();
    if (lastRow >= 2) {
      const existing = sheet.getRange(2, 1, lastRow - 1, 4).getValues();
      for (let i = 0; i < existing.length; i++) {
        if (String(existing[i][1] || "") === dateKey && normalizeNameKey(existing[i][3]) === nameKey) {
          rowValues[0] = String(existing[i][0] || rowValues[0]);
          sheet.getRange(i + 2, 1, 1, 10).setValues([rowValues]);
          return { ok: true, id: rowValues[0] };
        }
      }
    }

    sheet.appendRow(rowValues);
    return { ok: true, id: rowValues[0] };
  } catch (err) {
    return { ok: false, message: "Gagal menyimpan kehadiran: " + err.message };
  }
}

function getAttendanceRecords() {
  try {
    ensureSheetsInitialized();
    const sheet = getSpreadsheet().getSheetByName(SHEET_ATTENDANCE);
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return [];

    const rows = sheet.getRange(2, 1, lastRow - 1, 10).getValues();
    return rows
      .map(r => {
        const dk = String(r[1] || "");
        const parts = dk.split("-");
        const year = parseInt(parts[0], 10) || new Date().getFullYear();
        const month = parts[1] ? Math.max(0, (parseInt(parts[1], 10) || 1) - 1) : 0;
        const day = parseInt(parts[2], 10) || 1;
        return {
          id: String(r[0] || ""),
          dateKey: dk,
          year: year,
          month: month,
          day: day,
          hari: String(r[2] || ""),
          name: String(r[3] || ""),
          role: String(r[4] || ""),
          timeIn: String(r[5] || ""),
          timeOut: String(r[6] || ""),
          status: String(r[7] || "Hadir"),
          note: String(r[8] || "")
        };
      })
      .reverse();
  } catch (err) {
    return [];
  }
}

function deleteAttendanceRecord(id) {
  try {
    ensureSheetsInitialized();
    const sheet = getSpreadsheet().getSheetByName(SHEET_ATTENDANCE);
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return { ok: false };

    const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (let i = 0; i < ids.length; i++) {
      if (String(ids[i][0] || "") === String(id)) {
        sheet.deleteRow(i + 2);
        return { ok: true };
      }
    }
    return { ok: false };
  } catch (err) {
    return { ok: false, message: err.message };
  }
}

function saveSubstituteJournal(entry) {
  try {
    ensureSheetsInitialized();
    const item = entry || {};
    const sheet = getSpreadsheet().getSheetByName(SHEET_JOURNALS);
    const id = String(item.id || new Date().getTime());
    const nowStr = new Date().toISOString();

    const rowValues = [
      id,
      String(item.tanggal || ""),
      String(item.jamKe || ""),
      String(item.kelas || ""),
      String(item.mapel || ""),
      String(item.guruUtama || ""),
      String(item.guruPengganti || ""),
      String(item.materi || ""),
      String(item.absensi || "Nihil"),
      String(item.catatan || ""),
      String(item.statusTugas || ""),
      String(item.tindakLanjut || ""),
      String(item.signatureDataUrl || ""),
      nowStr
    ];

    const lastRow = sheet.getLastRow();
    if (lastRow >= 2) {
      const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
      for (let i = 0; i < ids.length; i++) {
        if (String(ids[i][0] || "") === id) {
          sheet.getRange(i + 2, 1, 1, 14).setValues([rowValues]);
          return { ok: true, id: id };
        }
      }
    }

    sheet.appendRow(rowValues);
    return { ok: true, id: id };
  } catch (err) {
    return { ok: false, message: "Gagal menyimpan jurnal: " + err.message };
  }
}

function getSubstituteJournals() {
  try {
    ensureSheetsInitialized();
    const sheet = getSpreadsheet().getSheetByName(SHEET_JOURNALS);
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return [];

    const rows = sheet.getRange(2, 1, lastRow - 1, 14).getValues();
    return rows
      .map(r => ({
        id: Number(r[0]) || String(r[0] || ""),
        tanggal: String(r[1] || ""),
        jamKe: String(r[2] || ""),
        kelas: String(r[3] || ""),
        mapel: String(r[4] || ""),
        guruUtama: String(r[5] || ""),
        guruPengganti: String(r[6] || ""),
        materi: String(r[7] || ""),
        absensi: String(r[8] || "Nihil"),
        catatan: String(r[9] || ""),
        statusTugas: String(r[10] || ""),
        tindakLanjut: String(r[11] || ""),
        signatureDataUrl: String(r[12] || "")
      }))
      .reverse();
  } catch (err) {
    return [];
  }
}

function deleteSubstituteJournal(id) {
  try {
    ensureSheetsInitialized();
    const sheet = getSpreadsheet().getSheetByName(SHEET_JOURNALS);
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return { ok: false };

    const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (let i = 0; i < ids.length; i++) {
      if (String(ids[i][0] || "") === String(id)) {
        sheet.deleteRow(i + 2);
        return { ok: true };
      }
    }
    return { ok: false };
  } catch (err) {
    return { ok: false, message: err.message };
  }
}
