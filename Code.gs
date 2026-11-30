/**
 * Menyiapkan database absensi dan jurnal
 * Jalankan satu kali dari Apps Script.
 */
function setupDatabase() {
  try {
    const absensi = ensureAttendanceSheet();
    const jurnal = ensureSubstituteSheet();

    return "Berhasil! Database siap digunakan.\n" +
      "Sheet absensi: " + absensi.getName() + "\n" +
      "Sheet jurnal: " + jurnal.getName();

  } catch (err) {
    throw new Error("Setup database gagal: " + err.message);
  }
}
