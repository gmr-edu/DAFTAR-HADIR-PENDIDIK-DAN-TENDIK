
const CFG = {
  TZ: 'Asia/Makassar',
  PTK: 'DATA_PTK',
  ABSEN: 'ABSENSI',
  SETTING: 'PENGATURAN'
};

function doGet() {
  setupSheets();
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('Absensi Online PTK')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function setupSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  let p = ss.getSheetByName(CFG.PTK);
  if (!p) p = ss.insertSheet(CFG.PTK);

  let a = ss.getSheetByName(CFG.ABSEN);
  if (!a) a = ss.insertSheet(CFG.ABSEN);

  let s = ss.getSheetByName(CFG.SETTING);
  if (!s) s = ss.insertSheet(CFG.SETTING);

  if (p.getLastRow() === 0) {
    p.appendRow(['ID', 'NAMA', 'JABATAN', 'STATUS']);
    p.getRange(1,1,1,4).setFontWeight('bold');
  }

  if (a.getLastRow() === 0) {
    a.appendRow([
      'TANGGAL','ID','NAMA','JABATAN',
      'JAM DATANG','STATUS DATANG',
      'JAM PULANG','STATUS PULANG','KETERANGAN'
    ]);
    a.getRange(1,1,1,9).setFontWeight('bold');
  }

  if (s.getLastRow() === 0) {
    s.appendRow(['PENGATURAN','NILAI']);
    s.appendRow(['BATAS TERLAMBAT','07:30']);
    s.appendRow(['NAMA SEKOLAH','SDI Hidayatullah Taman Hudaya']);
  }
  return true;
}

function today() {
  return Utilities.formatDate(new Date(), CFG.TZ, 'yyyy-MM-dd');
}

function getSettings() {
  const sh = SpreadsheetApp.getActiveSpreadsheet()
    .getSheetByName(CFG.SETTING);
  const data = sh.getDataRange().getValues();
  let result = {};
  for (let i=1; i<data.length; i++) {
    result[String(data[i][0])] = String(data[i][1]);
  }
  return result;
}

function getPTK() {
  setupSheets();
  const sh = SpreadsheetApp.getActiveSpreadsheet()
    .getSheetByName(CFG.PTK);
  const data = sh.getDataRange().getValues();

  return data.slice(1)
    .filter(r => r[1] && String(r[3]).toLowerCase() !== 'nonaktif')
    .map(r => ({
      id: String(r[0]),
      nama: String(r[1]),
      jabatan: String(r[2] || '')
    }));
}

function getRecords(date) {
  const sh = SpreadsheetApp.getActiveSpreadsheet()
    .getSheetByName(CFG.ABSEN);
  const data = sh.getDataRange().getValues();
  const result = [];

  data.slice(1).forEach(r => {
    const d = r[0] instanceof Date
      ? Utilities.formatDate(r[0], CFG.TZ, 'yyyy-MM-dd')
      : String(r[0]);

    if (d === date) {
      result.push({
        id: String(r[1]),
        nama: String(r[2]),
        jabatan: String(r[3]),
        datang: String(r[4] || ''),
        statusDatang: String(r[5] || ''),
        pulang: String(r[6] || ''),
        statusPulang: String(r[7] || '')
      });
    }
  });
  return result;
}

function getDashboard() {
  setupSheets();
  const ptk = getPTK();
  const records = getRecords(today());

  const hadir = records.filter(r => r.datang).length;
  const terlambat = records.filter(r => r.statusDatang === 'Terlambat').length;
  const pulang = records.filter(r => r.pulang).length;

  return {
    tanggal: today(),
    sekolah: getSettings()['NAMA SEKOLAH'] || 'Absensi PTK',
    total: ptk.length,
    hadir: hadir,
    terlambat: terlambat,
    belum: ptk.length - hadir,
    pulang: pulang,
    ptk: ptk,
    records: records
  };
}

function validTime(jam) {
  return typeof jam === 'string' &&
    /^([01]\d|2[0-3]):[0-5]\d$/.test(jam);
}

function saveAttendance(id, action, jam) {
  setupSheets();

  if (!validTime(jam)) {
    throw new Error('Format jam harus HH:MM.');
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {
    const ptk = getPTK().find(x => x.id === String(id));
    if (!ptk) throw new Error('Nama pegawai tidak ditemukan.');

    const sh = SpreadsheetApp.getActiveSpreadsheet()
      .getSheetByName(CFG.ABSEN);
    const data = sh.getDataRange().getValues();
    const date = today();
    let row = -1;

    for (let i=1; i<data.length; i++) {
      const d = data[i][0] instanceof Date
        ? Utilities.formatDate(data[i][0], CFG.TZ, 'yyyy-MM-dd')
        : String(data[i][0]);

      if (d === date && String(data[i][1]) === String(id)) {
        row = i+1;
        break;
      }
    }

    if (action === 'DATANG') {
      if (row !== -1 && data[row-1][4]) {
        throw new Error('Jam kedatangan sudah tersimpan.');
      }

      const batas = getSettings()['BATAS TERLAMBAT'] || '07:30';
      const status = jam > batas ? 'Terlambat' : 'Tepat Waktu';

      if (row === -1) {
        sh.appendRow([
          date, ptk.id, ptk.nama, ptk.jabatan,
          jam, status, '', '', ''
        ]);
      } else {
        sh.getRange(row,5).setValue(jam);
        sh.getRange(row,6).setValue(status);
      }

      return {message:'Kedatangan berhasil disimpan: '+jam};
    }

    if (action === 'PULANG') {
      if (row === -1 || !data[row-1][4]) {
        throw new Error('Isi jam kedatangan terlebih dahulu.');
      }
      if (data[row-1][6]) {
        throw new Error('Jam kepulangan sudah tersimpan.');
      }

      sh.getRange(row,7).setValue(jam);
      sh.getRange(row,8).setValue('Sudah Pulang');

      return {message:'Kepulangan berhasil disimpan: '+jam};
    }

    throw new Error('Jenis absensi tidak dikenal.');
  } finally {
    lock.releaseLock();
  }
}

function clockIn(id,jam) {
  return saveAttendance(id,'DATANG',jam);
}

function clockOut(id,jam) {
  return saveAttendance(id,'PULANG',jam);
}

function getMonthlyReport(month) {
  setupSheets();
  const sh = SpreadsheetApp.getActiveSpreadsheet()
    .getSheetByName(CFG.ABSEN);
  const data = sh.getDataRange().getValues();
  const ptk = getPTK();

  return ptk.map(p => {
    let hadir=0, terlambat=0, pulang=0;

    data.slice(1).forEach(r => {
      const d = r[0] instanceof Date
        ? Utilities.formatDate(r[0],CFG.TZ,'yyyy-MM-dd')
        : String(r[0]);

      if (String(r[1]) === p.id && d.startsWith(month)) {
        if (r[4]) hadir++;
        if (r[5] === 'Terlambat') terlambat++;
        if (r[6]) pulang++;
      }
    });

    return {
      nama:p.nama,
      jabatan:p.jabatan,
      hadir:hadir,
      terlambat:terlambat,
      pulang:pulang
    };
  });
}
