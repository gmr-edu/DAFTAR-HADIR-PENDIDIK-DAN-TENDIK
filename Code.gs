const SHEET_NAME = 'DataGPS';

function getOrCreateSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.appendRow(['ID', 'Keterangan', 'Latitude', 'Longitude', 'Diperbarui']);
  }
  return sheet;
}

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Kelola & Hapus Data GPS')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getGpsData() {
  const sheet = getOrCreateSheet();
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return [];

  const values = sheet.getRange(2, 1, lastRow - 1, 5).getValues();
  return values.map((row, idx) => ({
    rowNumber: idx + 2,
    id: row[0],
    keterangan: row[1],
    latitude: row[2],
    longitude: row[3],
    updatedAt: row[4] ? String(row[4]) : '-'
  }));
}

function simpanGps(keterangan, lat, lng) {
  const sheet = getOrCreateSheet();
  const id = 'GPS-' + new Date().getTime();
  const now = new Date().toLocaleString('id-ID');
  sheet.appendRow([id, keterangan || 'Titik Lokasi', Number(lat), Number(lng), now]);
  return { success: true, message: 'Data GPS berhasil disimpan.' };
}

// Menghapus nilai GPS (Latitude & Longitude) pada baris tertentu tanpa menghapus baris
function hapusGpsBaris(rowNumber) {
  const sheet = getOrCreateSheet();
  const lastRow = sheet.getLastRow();
  if (rowNumber < 2 || rowNumber > lastRow) {
    return { success: false, message: 'Baris tidak valid.' };
  }

  const now = new Date().toLocaleString('id-ID');
  sheet.getRange(rowNumber, 3, 1, 2).clearContent(); // Hapus Latitude & Longitude
  sheet.getRange(rowNumber, 5).setValue('GPS dihapus (' + now + ')');

  return { success: true, message: 'Data GPS pada baris ' + rowNumber + ' berhasil dihapus.' };
}

// Menghapus seluruh data GPS (Latitude & Longitude) pada semua baris data
function hapusSemuaGps() {
  const sheet = getOrCreateSheet();
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) {
    return { success: false, message: 'Tidak ada data GPS untuk dihapus.' };
  }

  const now = new Date().toLocaleString('id-ID');
  sheet.getRange(2, 3, lastRow - 1, 2).clearContent();
  sheet.getRange(2, 5, lastRow - 1, 1).setValue('Semua GPS dihapus (' + now + ')');

  return { success: true, message: 'Semua data GPS berhasil dihapus.' };
}
