const ADMIN_PIN = "Tahura*1028";
const DEFAULT_TEACHER_PASS = "SDI1028";
const TZ_NAME = "Asia/Makassar";

const STAFF_14 = [
  "Naily Magfiroh, S.Pd., Gr.",
  "Gesit Muji Rahayu, S.S., Gr.",
  "Siti Ubaidah, S.Pd.I., Gr.",
  "Hamidah, S.Pd., Gr.",
  "Mariah Olfah, S.Pd., Gr.",
  "Fhaizah, S.Pd.",
  "Ratna Sari, S.Pd., Gr.",
  "Siti Makiah, S.Pd.",
  "Nur Ishmah, S.Pd.",
  "Rabiatul Adawiah, S.Pd.",
  "Yuliana Hidayati, S.E.",
  "Halimatus Sa'diah, S.Pd.",
  "Siti Mariam, S.Pd., Gr.",
  "Alpisah, S.Pd."
];

/**
 * Formats an object as a JSON ContentService response.
 */
function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * Handles HTTP GET requests and returns initial staff, settings, and records.
 */
function doGet(e) {
  try {
    return jsonResponse_({
      ok: true,
      message: "Server Absensi SDI Hidayatullah Taman Hudaya aktif.",
      staffList: STAFF_14,
      settings: getSettingsMap_(),
      records: getAllAttendanceRows_()
    });
  } catch (err) {
    return jsonResponse_({ ok: false, message: "Error GET: " + err.message });
  }
}

/**
 * Handles HTTP POST requests and routes actions to API handlers.
 */
function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : "{}";
    const body = JSON.parse(raw);
    const action = body.action || "";
    const payload = body.payload || {};

    if (action === "login") return jsonResponse_(apiLogin_(payload));
    if (action === "changePassword") return jsonResponse_(apiChangeTeacherPassword_(payload));
    if (action === "getDashboard") return jsonResponse_(apiGetDashboardData_(payload));
    if (action === "recordAttendance") return jsonResponse_(apiRecordAttendance_(payload));
    if (action === "deleteAttendance") return jsonResponse_(apiDeleteAttendance_(payload));
    if (action === "saveSettings") return jsonResponse_(apiSaveSettings_(payload));

    return jsonResponse_({ ok: false, message: "Aksi tidak dikenali: " + action });
  } catch (err) {
    return jsonResponse_({ ok: false, message: "Error server: " + err.message });
  }
}

/**
 * Initializes and retrieves required Google Sheets tabs.
 */
function getSheets_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  let hadirSheet = ss.getSheetByName("Absensi");
  if (!hadirSheet) {
    hadirSheet = ss.insertSheet("Absensi");
    hadirSheet.appendRow([
      "Tanggal",
      "Hari",
      "Nama Guru / Tendik",
      "Jabatan",
      "Jam Datang",
      "Jam Pulang",
      "Status",
      "Keterangan",
      "Diperbarui"
    ]);
    hadirSheet.setFrozenRows(1);
  }

  let authSheet = ss.getSheetByName("Akun_Guru");
  if (!authSheet) {
    authSheet = ss.insertSheet("Akun_Guru");
    authSheet.appendRow(["Nama Resmi", "Password"]);
    STAFF_14.forEach(name => authSheet.appendRow([name, DEFAULT_TEACHER_PASS]));
    authSheet.setFrozenRows(1);
  } else if (authSheet.getLastRow() <= 1) {
    STAFF_14.forEach(name => authSheet.appendRow([name, DEFAULT_TEACHER_PASS]));
  }

  let cfgSheet = ss.getSheetByName("Pengaturan");
  if (!cfgSheet) {
    cfgSheet = ss.insertSheet("Pengaturan");
    cfgSheet.appendRow(["Kunci", "Nilai"]);
    cfgSheet.appendRow(["schoolName", "SDI HIDAYATULLAH TAMAN HUDAYA"]);
    cfgSheet.appendRow(["schoolAddr", "Jl. P. Hidayatullah Keraton Martapura • Kab. Banjar, Kalimantan Selatan"]);
    cfgSheet.appendRow(["principalName", "Kepala SDI Hidayatullah Taman Hudaya"]);
    cfgSheet.setFrozenRows(1);
  }

  return { ss, hadirSheet, authSheet, cfgSheet };
}

/**
 * Normalizes a string to alphanumeric lowercase for comparison.
 */
function normalizeNameKey_(str) {
  return String(str || "")
    .toLowerCase()
    .replace(/[\u2018\u2019`\u00b4']/g, "")
    .replace(/[^a-z0-9]/g, "");
}

/**
 * Matches user input against the official 14 staff list.
 */
function resolveOfficialStaffName_(inputName) {
  const raw = String(inputName || "").trim();
  if (!raw) return "";
  const fullKey = normalizeNameKey_(raw);
  const baseKey = normalizeNameKey_(raw.split(",")[0]);
  if (!baseKey) return "";

  const match = STAFF_14.find(item => {
    const itemFull = normalizeNameKey_(item);
    const itemBase = normalizeNameKey_(item.split(",")[0]);
    return fullKey === itemFull || baseKey === itemBase || itemFull.startsWith(baseKey) || fullKey.startsWith(itemBase);
  });
  return match || "";
}

/**
 * Builds a map of normalized staff keys to passwords.
 */
function getTeacherPasswordMap_() {
  const { authSheet } = getSheets_();
  const map = {};
  STAFF_14.forEach(n => {
    map[normalizeNameKey_(n)] = DEFAULT_TEACHER_PASS;
  });

  const lastRow = authSheet.getLastRow();
  if (lastRow >= 2) {
    const vals = authSheet.getRange(2, 1, lastRow - 1, 2).getValues();
    vals.forEach(r => {
      const n = String(r[0] || "").trim();
      const pw = String(r[1] || "").trim();
      if (n) {
        map[normalizeNameKey_(n)] = pw || DEFAULT_TEACHER_PASS;
      }
    });
  }
  return map;
}

/**
 * Retrieves school settings from the Pengaturan sheet.
 */
function getSettingsMap_() {
  const { cfgSheet } = getSheets_();
  const settings = {
    schoolName: "SDI HIDAYATULLAH TAMAN HUDAYA",
    schoolAddr: "Jl. P. Hidayatullah Keraton Martapura • Kab. Banjar, Kalimantan Selatan",
    principalName: "Kepala SDI Hidayatullah Taman Hudaya"
  };
  const lastRow = cfgSheet.getLastRow();
  if (lastRow >= 2) {
    const vals = cfgSheet.getRange(2, 1, lastRow - 1, 2).getValues();
    vals.forEach(r => {
      const k = String(r[0] || "").trim();
      if (k && Object.prototype.hasOwnProperty.call(settings, k)) {
        settings[k] = String(r[1] || "");
      }
    });
  }
  return settings;
}

/**
 * Formats a date value or string into YYYY-MM-DD.
 */
function formatCellDate_(val) {
  if (!val) return "";
  if (Object.prototype.toString.call(val) === "[object Date]" && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, TZ_NAME, "yyyy-MM-dd");
  }
  const s = String(val).trim();
  const m = s.match(/^(\d{4}-\d{2}-\d{2})/);
  return m ? m[1] : s;
}

/**
 * Normalizes a manual time string into HH:mm (or empty string if blank).
 */
function formatCellTime_(val) {
  if (val === null || val === undefined) return "";
  if (Object.prototype.toString.call(val) === "[object Date]" && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, TZ_NAME, "HH:mm");
  }
  const s = String(val).trim();
  if (!s) return "";
  const m = s.match(/^(\d{1,2}):(\d{2})/);
  if (!m) return s;
  const hh = Math.min(23, Math.max(0, parseInt(m[1], 10)));
  const mm = Math.min(59, Math.max(0, parseInt(m[2], 10)));
  return String(hh).padStart(2, "0") + ":" + String(mm).padStart(2, "0");
}

/**
 * Returns the Indonesian day name for a YYYY-MM-DD date string.
 */
function getDayNameIndo_(dateStr) {
  const parts = String(dateStr || "").split("-");
  if (parts.length !== 3) return "";
  const dt = new Date(Number(parts[0]), Number(parts[1]) - 1, Number(parts[2]), 12, 0, 0);
  const days = ["Minggu", "Senin", "Selasa", "Rabu", "Kamis", "Jumat", "Sabtu"];
  return days[dt.getDay()] || "";
}

/**
 * Reads all attendance rows from the Absensi sheet.
 */
function getAllAttendanceRows_() {
  const { hadirSheet } = getSheets_();
  const lastRow = hadirSheet.getLastRow();
  if (lastRow < 2) return [];
  const rows = hadirSheet.getRange(2, 1, lastRow - 1, 9).getValues();
  const list = [];
  for (let i = 0; i < rows.length; i++) {
    const tgl = formatCellDate_(rows[i][0]);
    const nama = String(rows[i][2] || "").trim();
    if (!tgl || !nama) continue;
    list.push({
      rowNumber: i + 2,
      dateKey: tgl,
      dayName: String(rows[i][1] || "").trim() || getDayNameIndo_(tgl),
      name: nama,
      role: String(rows[i][3] || "").trim(),
      timeIn: formatCellTime_(rows[i][4]),
      timeOut: formatCellTime_(rows[i][5]),
      status: String(rows[i][6] || "Hadir").trim(),
      note: String(rows[i][7] || "").trim(),
      updatedAt: String(rows[i][8] || "").trim()
    });
  }
  return list;
}

/**
 * Authenticates admin or staff login requests.
 */
function apiLogin_(payload) {
  const mode = (payload && payload.mode) || "guru";
  const pass = String((payload && payload.password) || "").trim();

  if (mode === "admin") {
    if (pass !== ADMIN_PIN) {
      return { ok: false, message: "Password Admin salah." };
    }
    return {
      ok: true,
      role: "admin",
      name: "Admin",
      staffList: STAFF_14,
      settings: getSettingsMap_(),
      records: getAllAttendanceRows_()
    };
  }

  const officialName = resolveOfficialStaffName_(payload && payload.name);
  if (!officialName) {
    return { ok: false, message: "Nama tidak terdaftar dalam 14 pendidik & tendik." };
  }

  const pwMap = getTeacherPasswordMap_();
  const expectedPw = pwMap[normalizeNameKey_(officialName)] || DEFAULT_TEACHER_PASS;
  if (pass.toLowerCase().replace(/\s+/g, "") !== expectedPw.toLowerCase().replace(/\s+/g, "")) {
    return { ok: false, message: "Password guru salah." };
  }

  return {
    ok: true,
    role: "guru",
    name: officialName,
    staffList: STAFF_14,
    settings: getSettingsMap_(),
    records: getAllAttendanceRows_()
  };
}

/**
 * Updates a teacher's password in Akun_Guru after verifying old password.
 */
function apiChangeTeacherPassword_(payload) {
  const officialName = resolveOfficialStaffName_(payload && payload.name);
  if (!officialName) {
    return { ok: false, message: "Nama guru/tendik tidak ditemukan." };
  }
  const oldPw = String((payload && payload.oldPassword) || "").trim();
  const newPw = String((payload && payload.newPassword) || "").trim();
  if (newPw.length < 4) {
    return { ok: false, message: "Password baru minimal 4 karakter." };
  }

  const pwMap = getTeacherPasswordMap_();
  const currentPw = pwMap[normalizeNameKey_(officialName)] || DEFAULT_TEACHER_PASS;
  if (oldPw.toLowerCase().replace(/\s+/g, "") !== currentPw.toLowerCase().replace(/\s+/g, "")) {
    return { ok: false, message: "Password lama salah." };
  }

  const { authSheet } = getSheets_();
  const lastRow = authSheet.getLastRow();
  let foundRow = -1;
  if (lastRow >= 2) {
    const names = authSheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (let i = 0; i < names.length; i++) {
      if (normalizeNameKey_(names[i][0]) === normalizeNameKey_(officialName)) {
        foundRow = i + 2;
        break;
      }
    }
  }
  if (foundRow > 0) {
    authSheet.getRange(foundRow, 2).setValue(newPw);
  } else {
    authSheet.appendRow([officialName, newPw]);
  }
  return { ok: true, message: "Password berhasil diperbarui." };
}

/**
 * Returns dashboard records and settings.
 */
function apiGetDashboardData_(payload) {
  const isAdmin = payload && payload.role === "admin" && String(payload.adminPin || "") === ADMIN_PIN;
  return {
    ok: true,
    isAdmin: isAdmin,
    staffList: STAFF_14,
    settings: getSettingsMap_(),
    records: getAllAttendanceRows_()
  };
}

/**
 * Records or updates attendance using strictly manual arrival and departure times
 * (never generating automatic clock times).
 */
function apiRecordAttendance_(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const officialName = resolveOfficialStaffName_(payload && payload.name);
    if (!officialName) {
      return { ok: false, message: "Nama pendidik/tendik tidak valid." };
    }

    const now = new Date();
    const todayKey = Utilities.formatDate(now, TZ_NAME, "yyyy-MM-dd");
    const stampStr = Utilities.formatDate(now, TZ_NAME, "yyyy-MM-dd HH:mm:ss");

    const isAdmin = payload && payload.role === "admin" && String(payload.adminPin || "") === ADMIN_PIN;
    const dateKey = isAdmin && payload.dateKey ? formatCellDate_(payload.dateKey) : todayKey;
    const dayName = getDayNameIndo_(dateKey);
    const roleTitle = String((payload && payload.roleTitle) || "Pendidik / Tendik").trim();
    const status = String((payload && payload.status) || "Hadir").trim();
    const note = String((payload && payload.note) || "").trim();

    const { hadirSheet } = getSheets_();
    const lastRow = hadirSheet.getLastRow();
    let targetRow = -1;
    let existing = {
      timeIn: "",
      timeOut: "",
      status: "Hadir",
      note: ""
    };

    if (lastRow >= 2) {
      const rows = hadirSheet.getRange(2, 1, lastRow - 1, 9).getValues();
      for (let i = 0; i < rows.length; i++) {
        const rDate = formatCellDate_(rows[i][0]);
        const rName = String(rows[i][2] || "").trim();
        if (rDate === dateKey && normalizeNameKey_(rName) === normalizeNameKey_(officialName)) {
          targetRow = i + 2;
          existing = {
            timeIn: formatCellTime_(rows[i][4]),
            timeOut: formatCellTime_(rows[i][5]),
            status: String(rows[i][6] || "Hadir").trim(),
            note: String(rows[i][7] || "").trim()
          };
          break;
        }
      }
    }

    // Strictly use manually provided timeIn and timeOut without any automatic clock fallback
    let finalTimeIn = payload.timeIn !== undefined ? formatCellTime_(payload.timeIn) : existing.timeIn;
    let finalTimeOut = payload.timeOut !== undefined ? formatCellTime_(payload.timeOut) : existing.timeOut;

    if (status !== "Hadir" && payload.timeIn === undefined && payload.timeOut === undefined) {
      finalTimeIn = "";
      finalTimeOut = "";
    }

    const rowValues = [
      dateKey,
      dayName,
      officialName,
      roleTitle,
      finalTimeIn,
      finalTimeOut,
      status,
      note,
      stampStr
    ];

    if (targetRow > 0) {
      hadirSheet.getRange(targetRow, 1, 1, 9).setValues([rowValues]);
    } else {
      hadirSheet.appendRow(rowValues);
    }

    return {
      ok: true,
      message: officialName + " (" + status + ") berhasil tersimpan.",
      records: getAllAttendanceRows_()
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Deletes attendance rows matching the specified date and name (Admin only).
 */
function apiDeleteAttendance_(payload) {
  if (!payload || payload.role !== "admin" || String(payload.adminPin || "") !== ADMIN_PIN) {
    return { ok: false, message: "Hanya Admin yang dapat menghapus data kehadiran." };
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const targetName = normalizeNameKey_(payload.name);
    const targetDate = formatCellDate_(payload.dateKey);
    const { hadirSheet } = getSheets_();
    const lastRow = hadirSheet.getLastRow();
    if (lastRow < 2) return { ok: true, records: [] };

    const rows = hadirSheet.getRange(2, 1, lastRow - 1, 9).getValues();
    for (let i = rows.length - 1; i >= 0; i--) {
      const rDate = formatCellDate_(rows[i][0]);
      const rName = normalizeNameKey_(rows[i][2]);
      if ((!targetDate || rDate === targetDate) && (!targetName || rName === targetName)) {
        hadirSheet.deleteRow(i + 2);
      }
    }
    return {
      ok: true,
      message: "Data kehadiran berhasil dihapus.",
      records: getAllAttendanceRows_()
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Saves school configuration settings (Admin only).
 */
function apiSaveSettings_(payload) {
  if (!payload || payload.role !== "admin" || String(payload.adminPin || "") !== ADMIN_PIN) {
    return { ok: false, message: "Hanya Admin yang dapat mengubah pengaturan sekolah." };
  }
  const { cfgSheet } = getSheets_();
  const pairs = [
    ["schoolName", String(payload.schoolName || "SDI HIDAYATULLAH TAMAN HUDAYA").trim()],
    ["schoolAddr", String(payload.schoolAddr || "").trim()],
    ["principalName", String(payload.principalName || "Kepala SDI Hidayatullah Taman Hudaya").trim()]
  ];

  cfgSheet.clear();
  cfgSheet.appendRow(["Kunci", "Nilai"]);
  pairs.forEach(p => cfgSheet.appendRow(p));

  return {
    ok: true,
    message: "Pengaturan sekolah berhasil disimpan.",
    settings: getSettingsMap_()
  };
}
