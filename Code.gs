const SHEET_DATA = 'DataGPS';
const SHEET_LOG = 'RiwayatHapusGPS';

function getDataSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_DATA);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_DATA);
    sheet.appendRow(['ID', 'Keterangan', 'Latitude', 'Longitude', 'Status GPS', 'Diperbarui']);
  }
  return sheet;
}

function getLogSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_LOG);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_LOG);
    sheet.appendRow(['Waktu Hapus', 'ID', 'Keterangan', 'Lat Lama', 'Lng Lama', 'Catatan']);
  }
  return sheet;
}

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Status Setelah GPS Dihapus')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getDashboardData() {
  const dataSheet = getDataSheet();
  const logSheet = getLogSheet();

  const lastDataRow = dataSheet.getLastRow();
  const items = lastDataRow > 1
    ? dataSheet.getRange(2, 1, lastDataRow - 1, 6).getValues().map(function(row, idx) {
        return {
          rowNumber: idx + 2,
          id: row[0],
          keterangan: row[1],
          latitude: row[2],
          longitude: row[3],
          statusGps: row[4] || (row[2] !== '' && row[3] !== '' ? 'Aktif' : 'Dihapus'),
          updatedAt: row[5] ? String(row[5]) : '-'
        };
      })
    : [];

  const lastLogRow = logSheet.getLastRow();
  const logs = lastLogRow > 1
    ? logSheet.getRange(2, 1, lastLogRow - 1, 6).getValues().reverse().map(function(row) {
        return {
          deletedAt: row[0] ? String(row[0]) : '-',
          id: row[1],
          keterangan: row[2],
          oldLat: row[3],
          oldLng: row[4],
          note: row[5]
        };
      })
    : [];

  return { items: items, logs: logs };
}

// Hapus GPS pada satu baris + catat ke riwayat penghapusan
function hapusGpsBaris(rowNumber) {
  const sheet = getDataSheet();
  const logSheet = getLogSheet();
  const lastRow = sheet.getLastRow();

  if (rowNumber < 2 || rowNumber > lastRow) {
    return { success: false, message: 'Baris tidak ditemukan.' };
  }

  const rowVals = sheet.getRange(rowNumber, 1, 1, 6).getValues()[0];
  const id = rowVals[0];
  const ket = rowVals[1];
  const oldLat = rowVals[2];
  const oldLng = rowVals[3];

  if (oldLat === '' && oldLng === '') {
    return { success: false, message: 'GPS pada baris ini memang sudah dihapus.' };
  }

  const now = new Date().toLocaleString('id-ID');

  // Catat koordinat lama sebelum dihapus
  logSheet.appendRow([now, id, ket, oldLat, oldLng, 'Hapus per baris (Baris ' + rowNumber + ')']);

  // Kosongkan kolom Latitude (kolom 3) & Longitude (kolom 4), perbarui status & waktu
  sheet.getRange(rowNumber, 3, 1, 2).clearContent();
  sheet.getRange(rowNumber, 5).setValue('Dihapus');
  sheet.getRange(rowNumber, 6).setValue(now);

  return {
    success: true,
    message: 'GPS untuk "' + ket + '" telah dihapus pada ' + now + '.'
  };
}

// Hapus seluruh GPS pada semua baris + catat ke riwayat
function hapusSemuaGps() {
  const sheet = getDataSheet();
  const logSheet = getLogSheet();
  const lastRow = sheet.getLastRow();

  if (lastRow <= 1) {
    return { success: false, message: 'Tidak ada data untuk diproses.' };
  }

  const allRows = sheet.getRange(2, 1, lastRow - 1, 6).getValues();
  const now = new Date().toLocaleString('id-ID');
  let jumlahTerhapus = 0;

  for (let i = 0; i < allRows.length; i++) {
    const r = allRows[i];
    if (r[2] !== '' || r[3] !== '') {
      logSheet.appendRow([now, r[0], r[1], r[2], r[3], 'Hapus massal (Baris ' + (i + 2) + ')']);
      jumlahTerhapus++;
    }
  }

  sheet.getRange(2, 3, lastRow - 1, 2).clearContent();
  sheet.getRange(2, 5, lastRow - 1, 1).setValue('Dihapus');
  sheet.getRange(2, 6, lastRow - 1, 1).setValue(now);

  return {
    success: true,
    message: jumlahTerhapus + ' data GPS dihapus pada ' + now + '.'
  };
}

// Pulihkan koordinat GPS pada baris tertentu dari riwayat terakhir
function pulihkanGpsBaris(rowNumber) {
  const sheet = getDataSheet();
  const logSheet = getLogSheet();
  const lastRow = sheet.getLastRow();

  if (rowNumber < 2 || rowNumber > lastRow) {
    return { success: false, message: 'Baris tidak valid.' };
  }

  const targetId = sheet.getRange(rowNumber, 1).getValue();
  const lastLogRow = logSheet.getLastRow();
  if (lastLogRow <= 1) {
    return { success: false, message: 'Riwayat GPS kosong.' };
  }

  const logs = logSheet.getRange(2, 1, lastLogRow - 1, 6).getValues();
  for (let i = logs.length - 1; i >= 0; i--) {
    if (logs[i][1] === targetId && logs[i][3] !== '' && logs[i][4] !== '') {
      const now = new Date().toLocaleString('id-ID');
      sheet.getRange(rowNumber, 3).setValue(logs[i][3]);
      sheet.getRange(rowNumber, 4).setValue(logs[i][4]);
      sheet.getRange(rowNumber, 5).setValue('Dipulihkan');
      sheet.getRange(rowNumber, 6).setValue(now);
      return { success: true, message: 'GPS untuk ID ' + targetId + ' berhasil dipulihkan.' };
    }
  }

  return { success: false, message: 'Koordinat lama tidak ditemukan di riwayat.' };
}
