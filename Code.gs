/**
 * Konfigurasi Google Spreadsheet
 * Biarkan SPREADSHEET_ID kosong ("") jika script berada di dalam Google Spreadsheet aktif
 * (Extensions > Apps Script), atau isi dengan ID Spreadsheet jika script berdiri sendiri.
 */
const SPREADSHEET_ID = "";
const SHEET_ATTENDANCE_NAME = "Daftar_Kehadiran";
const SHEET_SUBSTITUTE_NAME = "Jurnal_Guru_Pengganti";
const TIMEZONE = "Asia/Makassar"; // WITA

/**
 * Menyajikan halaman web utama dari file HTML (index.html)
 */
function doGet(e) {
  let htmlOutput;
  try {
    htmlOutput = HtmlService.createTemplateFromFile("index").evaluate();
  } catch (err) {
    htmlOutput = HtmlService.createTemplateFromFile("1.DAFTAR_KEHADIRAN_PENDIDIK_DAN_TENDIK_v5").evaluate();
  }

  return htmlOutput
    .setTitle("Portal Administrasi Guru - SDI HIDAYATULLAH TAMAN HUDAYA")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag("viewport", "width=device-width, initial-scale=1.0");
}

/**
 * Mengambil instance Google Spreadsheet tujuan
 */
function getTargetSpreadsheet() {
  const ss = SPREADSHEET_ID
    ? SpreadsheetApp.openById(SPREADSHEET_ID)
    : SpreadsheetApp.getActiveSpreadsheet();

  if (!ss) {
    throw new Error("Google Spreadsheet tidak ditemukan. Isi SPREADSHEET_ID atau buka script dari menu Ekstensi Spreadsheet.");
  }
  return ss;
}

/**
 * Memastikan sheet Daftar_Kehadiran tersedia beserta baris header
 */
function ensureAttendanceSheet() {
  try {
    const ss = getTargetSpreadsheet();
    let sheet = ss.getSheetByName(SHEET_ATTENDANCE_NAME);
    if (!sheet) {
      sheet = ss.insertSheet(SHEET_ATTENDANCE_NAME);
    }

    const headers = [
      "ID",
      "Tanggal",
      "Hari",
      "Bulan",
      "Tahun",
      "Nama Guru / Tendik",
      "Jabatan",
      "Jam Kedatangan",
      "Jam Kepulangan",
      "Status",
      "Keterangan",
      "Waktu Simpan"
    ];

    if (sheet.getLastRow() === 0 || sheet.getLastColumn() < headers.length) {
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      sheet.setFrozenRows(1);
      sheet.getRange(1, 1, 1, headers.length)
        .setFontWeight("bold")
        .setBackground("#1e3a8a")
        .setFontColor("#ffffff");
    }

    return sheet;
  } catch (err) {
    throw new Error("Gagal menyiapkan sheet kehadiran: " + err.message);
  }
}

/**
 * Memastikan sheet Jurnal_Guru_Pengganti tersedia beserta baris header
 */
function ensureSubstituteSheet() {
  try {
    const ss = getTargetSpreadsheet();
    let sheet = ss.getSheetByName(SHEET_SUBSTITUTE_NAME);
    if (!sheet) {
      sheet = ss.insertSheet(SHEET_SUBSTITUTE_NAME);
    }

    const headers = [
      "ID",
      "Tanggal",
      "Jam Ke-",
      "Kelas",
      "Mata Pelajaran",
      "Guru Utama",
      "Guru Pengganti",
      "Materi Pembelajaran",
      "Absensi Siswa",
      "Catatan Kejadian",
      "Status Tugas",
      "Tindak Lanjut",
      "Pengesahan Lain",
      "Waktu Simpan"
    ];

    if (sheet.getLastRow() === 0 || sheet.getLastColumn() < headers.length) {
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      sheet.setFrozenRows(1);
      sheet.getRange(1, 1, 1, headers.length)
        .setFontWeight("bold")
        .setBackground("#0369a1")
        .setFontColor("#ffffff");
    }

    return sheet;
  } catch (err) {
    throw new Error("Gagal menyiapkan sheet jurnal guru pengganti: " + err.message);
  }
}

/**
 * Menormalkan input jam manual ke format 24 jam HH:mm
 */
function sanitizeManualClock(rawValue) {
  const trimmed = String(rawValue || "").trim();
  if (!trimmed) {
    return "";
  }

  let cleaned = trimmed.replace(/\./g, ":");
  if (!cleaned.includes(":")) {
    const digits = cleaned.replace(/\D/g, "");
    if (!digits) {
      throw new Error("Format jam tidak valid: " + trimmed);
    }
    if (digits.length <= 2) {
      cleaned = digits.padStart(2, "0") + ":00";
    } else if (digits.length === 3) {
      cleaned = "0" + digits[0] + ":" + digits.slice(1);
    } else {
      cleaned = digits.slice(0, 2) + ":" + digits.slice(2, 4);
    }
  }

  const parts = cleaned.split(":");
  if (parts.length !== 2) {
    throw new Error("Gunakan format jam HH:mm (contoh: 07:15 atau 14:00).");
  }

  const hh = Number(parts[0]);
  const mm = Number(parts[1]);

  if (!Number.isInteger(hh) || !Number.isInteger(mm) || hh < 0 || hh > 23 || mm < 0 || mm > 59) {
    throw new Error("Jam harus berada pada rentang 00:00 sampai 23:59.");
  }

  return String(hh).padStart(2, "0") + ":" + String(mm).padStart(2, "0");
}

/**
 * Mengambil nama hari Bahasa Indonesia dari tanggal YYYY-MM-DD
 */
function resolveDayNameIndo(dateStr) {
  const parts = String(dateStr || "").split("-");
  if (parts.length !== 3) {
    return "";
  }
  const dt = new Date(Number(parts[0]), Number(parts[1]) - 1, Number(parts[2]), 12, 0, 0);
  const days = ["Minggu", "Senin", "Selasa", "Rabu", "Kamis", "Jumat", "Sabtu"];
  return days[dt.getDay()] || "";
}

/**
 * Membaca seluruh data kehadiran dari Google Sheet
 */
function getSheetAttendanceRecords() {
  try {
    const sheet = ensureAttendanceSheet();
    const lastRow = sheet.getLastRow();
    if (lastRow <= 1) {
      return { success: true, records: [] };
    }

    const rows = sheet.getRange(2, 1, lastRow - 1, 12).getValues();
    const records = rows
      .filter((r) => String(r[0] || "").trim() !== "")
      .map((r) => {
        const dateStr = r[1] instanceof Date
          ? Utilities.formatDate(r[1], TIMEZONE, "yyyy-MM-dd")
          : String(r[1] || "").trim();

        const jamDatang = r[7] instanceof Date
          ? Utilities.formatDate(r[7], TIMEZONE, "HH:mm")
          : String(r[7] || "").replace(/^'/, "").trim();

        const jamPulang = r[8] instanceof Date
          ? Utilities.formatDate(r[8], TIMEZONE, "HH:mm")
          : String(r[8] || "").replace(/^'/, "").trim();

        return {
          id: String(r[0]).trim(),
          tanggal: dateStr,
          hari: String(r[2] || "").trim(),
          bulan: Number(r[3]) || 0,
          tahun: Number(r[4]) || new Date().getFullYear(),
          nama: String(r[5] || "").trim(),
          jabatan: String(r[6] || "").trim(),
          jamDatang: jamDatang,
          jamPulang: jamPulang,
          status: String(r[9] || "Hadir").trim(),
          keterangan: String(r[10] || "").trim(),
          waktuSimpan: r[11] instanceof Date
            ? Utilities.formatDate(r[11], TIMEZONE, "yyyy-MM-dd HH:mm:ss")
            : String(r[11] || "").trim()
        };
      });

    records.sort((a, b) => {
      if (a.tanggal !== b.tanggal) return b.tanggal.localeCompare(a.tanggal);
      return b.id.localeCompare(a.id);
    });

    return { success: true, records: records };
  } catch (err) {
    return { success: false, message: err.message, records: [] };
  }
}

/**
 * Menyimpan atau memperbarui data kehadiran (jam kedatangan & kepulangan manual) ke Google Sheet
 */
function saveSheetAttendanceRecord(payload) {
  try {
    if (!payload || typeof payload !== "object") {
      throw new Error("Payload kehadiran tidak valid.");
    }

    const nama = String(payload.nama || "").trim();
    const jabatan = String(payload.jabatan || "").trim();
    const tanggal = String(payload.tanggal || "").trim();
    const status = String(payload.status || "Hadir").trim();
    const keterangan = String(payload.keterangan || "").trim();

    if (!nama) {
      throw new Error("Nama Guru / Tendik wajib diisi.");
    }
    if (!jabatan) {
      throw new Error("Jabatan wajib diisi.");
    }
    if (!/^\d{4}-\d{2}-\d{2}$/.test(tanggal)) {
      throw new Error("Tanggal wajib dipilih dengan format YYYY-MM-DD.");
    }

    const jamDatang = sanitizeManualClock(payload.jamDatang);
    const jamPulang = sanitizeManualClock(payload.jamPulang);

    const dateParts = tanggal.split("-");
    const tahun = Number(dateParts[0]);
    const bulanIndex = Number(dateParts[1]) - 1;
    const hari = payload.hari ? String(payload.hari).trim() : resolveDayNameIndo(tanggal);
    const nowStamp = Utilities.formatDate(new Date(), TIMEZONE, "yyyy-MM-dd HH:mm:ss");

    const sheet = ensureAttendanceSheet();
    const lastRow = sheet.getLastRow();
    let targetRow = -1;
    let recordId = String(payload.id || "").trim();

    if (lastRow > 1) {
      const existing = sheet.getRange(2, 1, lastRow - 1, 6).getValues();
      for (let i = 0; i < existing.length; i++) {
        const rowId = String(existing[i][0] || "").trim();
        const rowDate = existing[i][1] instanceof Date
          ? Utilities.formatDate(existing[i][1], TIMEZONE, "yyyy-MM-dd")
          : String(existing[i][1] || "").trim();
        const rowName = String(existing[i][5] || "").trim().toLowerCase();

        if ((recordId && rowId === recordId) || (!recordId && rowDate === tanggal && rowName === nama.toLowerCase())) {
          targetRow = i + 2;
          recordId = rowId || ("ATT-" + new Date().getTime());
          break;
        }
      }
    }

    if (!recordId) {
      recordId = "ATT-" + new Date().getTime() + "-" + Math.floor(Math.random() * 1000);
    }

    const rowData = [
      recordId,
      tanggal,
      hari,
      bulanIndex,
      tahun,
      nama,
      jabatan,
      "'" + jamDatang,
      "'" + jamPulang,
      status,
      keterangan,
      nowStamp
    ];

    if (targetRow > 1) {
      sheet.getRange(targetRow, 1, 1, rowData.length).setValues([rowData]);
    } else {
      const nextRow = sheet.getLastRow() + 1;
      sheet.getRange(nextRow, 1, 1, rowData.length).setValues([rowData]);
    }

    return {
      success: true,
      message: "Kehadiran berhasil disimpan ke Google Sheet.",
      record: {
        id: recordId,
        tanggal: tanggal,
        hari: hari,
        bulan: bulanIndex,
        tahun: tahun,
        nama: nama,
        jabatan: jabatan,
        jamDatang: jamDatang,
        jamPulang: jamPulang,
        status: status,
        keterangan: keterangan,
        waktuSimpan: nowStamp
      }
    };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

/**
 * Menghapus baris kehadiran berdasarkan ID dari Google Sheet
 */
function deleteSheetAttendanceRecord(recordId) {
  try {
    const idStr = String(recordId || "").trim();
    if (!idStr) {
      throw new Error("ID kehadiran tidak valid.");
    }

    const sheet = ensureAttendanceSheet();
    const lastRow = sheet.getLastRow();
    if (lastRow <= 1) {
      throw new Error("Tidak ada data kehadiran di Google Sheet.");
    }

    const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (let i = 0; i < ids.length; i++) {
      if (String(ids[i][0] || "").trim() === idStr) {
        sheet.deleteRow(i + 2);
        return { success: true, message: "Data kehadiran berhasil dihapus dari Google Sheet." };
      }
    }

    throw new Error("Data kehadiran dengan ID tersebut tidak ditemukan.");
  } catch (err) {
    return { success: false, message: err.message };
  }
}

/**
 * Membaca seluruh jurnal guru pengganti dari Google Sheet
 */
function getSheetSubstituteEntries() {
  try {
    const sheet = ensureSubstituteSheet();
    const lastRow = sheet.getLastRow();
    if (lastRow <= 1) {
      return { success: true, entries: [] };
    }

    const rows = sheet.getRange(2, 1, lastRow - 1, 14).getValues();
    const entries = rows
      .filter((r) => String(r[0] || "").trim() !== "")
      .map((r) => {
        const dateStr = r[1] instanceof Date
          ? Utilities.formatDate(r[1], TIMEZONE, "yyyy-MM-dd")
          : String(r[1] || "").trim();

        return {
          id: String(r[0]).trim(),
          tanggal: dateStr,
          jamKe: String(r[2] || "").trim(),
          kelas: String(r[3] || "").trim(),
          mapel: String(r[4] || "").trim(),
          guruUtama: String(r[5] || "").trim(),
          guruPengganti: String(r[6] || "").trim(),
          materi: String(r[7] || "").trim(),
          absensi: String(r[8] || "Nihil").trim(),
          catatan: String(r[9] || "").trim(),
          statusTugas: String(r[10] || "Dikumpulkan Hari Ini").trim(),
          tindakLanjut: String(r[11] || "").trim(),
          pengesahanLain: String(r[12] || "").trim(),
          waktuSimpan: r[13] instanceof Date
            ? Utilities.formatDate(r[13], TIMEZONE, "yyyy-MM-dd HH:mm:ss")
            : String(r[13] || "").trim()
        };
      });

    entries.sort((a, b) => {
      if (a.tanggal !== b.tanggal) return b.tanggal.localeCompare(a.tanggal);
      return b.id.localeCompare(a.id);
    });

    return { success: true, entries: entries };
  } catch (err) {
    return { success: false, message: err.message, entries: [] };
  }
}

/**
 * Menyimpan atau memperbarui jurnal guru pengganti ke Google Sheet
 */
function saveSheetSubstituteEntry(payload) {
  try {
    if (!payload || typeof payload !== "object") {
      throw new Error("Payload jurnal guru pengganti tidak valid.");
    }

    const tanggal = String(payload.tanggal || "").trim();
    const jamKe = String(payload.jamKe || "").trim();
    const kelas = String(payload.kelas || "").trim();
    const mapel = String(payload.mapel || "").trim();
    const guruUtama = String(payload.guruUtama || "").trim();
    const guruPengganti = String(payload.guruPengganti || "").trim();
    const materi = String(payload.materi || "").trim();
    const absensi = String(payload.absensi || "Nihil").trim() || "Nihil";
    const catatan = String(payload.catatan || "").trim();
    const statusTugas = String(payload.statusTugas || "Dikumpulkan Hari Ini").trim();
    const tindakLanjut = String(payload.tindakLanjut || "").trim();
    const pengesahanLain = String(payload.pengesahanLain || "").trim();

    if (!/^\d{4}-\d{2}-\d{2}$/.test(tanggal)) {
      throw new Error("Tanggal pelaksanaan wajib diisi (YYYY-MM-DD).");
    }
    if (!jamKe || !kelas || !mapel || !guruUtama || !guruPengganti || !materi || !catatan) {
      throw new Error("Lengkapi semua kolom wajib jurnal guru pengganti.");
    }

    const sheet = ensureSubstituteSheet();
    const lastRow = sheet.getLastRow();
    let targetRow = -1;
    let entryId = String(payload.id || "").trim();

    if (entryId && lastRow > 1) {
      const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
      for (let i = 0; i < ids.length; i++) {
        if (String(ids[i][0] || "").trim() === entryId) {
          targetRow = i + 2;
          break;
        }
      }
    }

    if (!entryId) {
      entryId = "SUB-" + new Date().getTime() + "-" + Math.floor(Math.random() * 1000);
    }

    const nowStamp = Utilities.formatDate(new Date(), TIMEZONE, "yyyy-MM-dd HH:mm:ss");
    const rowData = [
      entryId,
      tanggal,
      jamKe,
      kelas,
      mapel,
      guruUtama,
      guruPengganti,
      materi,
      absensi,
      catatan,
      statusTugas,
      tindakLanjut,
      pengesahanLain,
      nowStamp
    ];

    if (targetRow > 1) {
      sheet.getRange(targetRow, 1, 1, rowData.length).setValues([rowData]);
    } else {
      const nextRow = sheet.getLastRow() + 1;
      sheet.getRange(nextRow, 1, 1, rowData.length).setValues([rowData]);
    }

    return {
      success: true,
      message: "Jurnal guru pengganti berhasil disimpan ke Google Sheet.",
      entry: {
        id: entryId,
        tanggal: tanggal,
        jamKe: jamKe,
        kelas: kelas,
        mapel: mapel,
        guruUtama: guruUtama,
        guruPengganti: guruPengganti,
        materi: materi,
        absensi: absensi,
        catatan: catatan,
        statusTugas: statusTugas,
        tindakLanjut: tindakLanjut,
        pengesahanLain: pengesahanLain,
        waktuSimpan: nowStamp
      }
    };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

/**
 * Menghapus jurnal guru pengganti berdasarkan ID dari Google Sheet
 */
function deleteSheetSubstituteEntry(entryId) {
  try {
    const idStr = String(entryId || "").trim();
    if (!idStr) {
      throw new Error("ID jurnal tidak valid.");
    }

    const sheet = ensureSubstituteSheet();
    const lastRow = sheet.getLastRow();
    if (lastRow <= 1) {
      throw new Error("Tidak ada data jurnal di Google Sheet.");
    }

    const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (let i = 0; i < ids.length; i++) {
      if (String(ids[i][0] || "").trim() === idStr) {
        sheet.deleteRow(i + 2);
        return { success: true, message: "Jurnal guru pengganti berhasil dihapus dari Google Sheet." };
      }
    }

    throw new Error("Data jurnal dengan ID tersebut tidak ditemukan.");
  } catch (err) {
    return { success: false, message: err.message };
  }
}
