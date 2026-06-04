/* ══════════════════════════════════════════════════════════
   PRIMA — Google Apps Script  v2.0
   Backend untuk Machine Asset Intelligence System
   
   SHEETS YANG DIBUTUHKAN:
   1. LaporanKerusakan   — data laporan dari Requestor
   2. BreakdownMaintenance — data perbaikan dari Teknisi
   3. PreventiveMaintenance — data PM dari Teknisi
   4. Sparepart          — data sparepart
   ══════════════════════════════════════════════════════════ */

const SPREADSHEET_ID = '1CiGCiP52A3olcmtkwnSl7JdmPDCTzwnbJXoQ8wf32HA'; // <<< GANTI DENGAN ID SPREADSHEET ANDA
const ALLOWED_ORIGINS = '*'; // Atau ganti dengan domain spesifik Anda

/* ── Header masing-masing sheet ── */
const SHEET_HEADERS = {
  LaporanKerusakan: [
    'Timestamp', 'Nomor WR', 'Nama Mesin',
    'Jenis Kerusakan', 'Deskripsi', 'Sejak Kapan',
    'Nama Pelapor', 'Status'
  ],
  BreakdownMaintenance: [
    'Timestamp', 'Nomor WR', 'Nama Mesin',
    'Jenis Kerusakan', 'Durasi Downtime (jam)',
    'Deskripsi Tindakan', 'Nama Teknisi', 'Status'
  ],
  PreventiveMaintenance: [
    'Timestamp', 'Nama Mesin',
    'Checklist Selesai', 'Kondisi Mesin', 'Catatan',
    'Nama Teknisi', 'Status'
  ],
  Sparepart: [
    'Nama Sparepart', 'Nama Mesin',
    'Lifetime (hari)', 'Tanggal Penggantian Terakhir',
    'Tanggal Penggantian Berikutnya', 'Status', 'Sisa Life (%)',
    'Countdown (Hari)', 'Timestamp Dibuat'
  ]
};

/* ══════════════════════════════════════════════════════════
   CORS HELPER
   ══════════════════════════════════════════════════════════ */
function createCorsResponse(data) {
  const output = ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
  return output;
}

/* ══════════════════════════════════════════════════════════
   GET — Baca data dari sheet
   ══════════════════════════════════════════════════════════ */
function doGet(e) {
  try {
    const sheet = e.parameter.sheet;
    const callback = e.parameter.callback; // untuk JSONP support

    // Ping test
    if (e.parameter.test === 'ping') {
      return createResponse({ status: 'ok', message: 'PRIMA GAS connected' }, callback);
    }

    if (!sheet) {
      return createResponse({ status: 'error', message: 'Parameter sheet diperlukan' }, callback);
    }

    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    ensureSheetExists(ss, sheet);
    const sheetObj = ss.getSheetByName(sheet);
    const lastRow = sheetObj.getLastRow();

    if (lastRow <= 1) {
      return createResponse({ status: 'ok', data: [] }, callback);
    }

    const data = sheetObj.getRange(2, 1, lastRow - 1, sheetObj.getLastColumn()).getValues();
    const headers = sheetObj.getRange(1, 1, 1, sheetObj.getLastColumn()).getValues()[0];

    const rows = data.map(row => {
      const obj = {};
      headers.forEach((h, i) => { obj[h] = row[i]; });
      return obj;
    });

    return createResponse({ status: 'ok', data: rows }, callback);

  } catch (err) {
    return createResponse({ status: 'error', message: err.toString() }, null);
  }
}

/* Helper response — support JSON biasa dan JSONP (via callback param) */
function createResponse(data, callback) {
  const json = JSON.stringify(data);
  if (callback) {
    // JSONP: bungkus dengan nama fungsi callback
    return ContentService
      .createTextOutput(callback + '(' + json + ')')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return createCorsResponse(data);
}

/* ══════════════════════════════════════════════════════════
   POST — Tulis data ke sheet
   ══════════════════════════════════════════════════════════ */
function doPost(e) {
  try {
    const payload = JSON.parse(e.postData.contents);
    const { sheet, row, action, nomorWR, newStatus } = payload;

    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);

    /* ── ACTION: updateStatus ──
       Ubah kolom Status pada sheet LaporanKerusakan
       berdasarkan Nomor WR yang dikirim dari frontend.
       Payload: { action: 'updateStatus', sheet: 'LaporanKerusakan',
                  nomorWR: 'WR-2025-001', newStatus: 'Selesai' }
    ── */
    if (action === 'updateStatus') {
      if (!sheet || !nomorWR || !newStatus) {
        return createCorsResponse({ status: 'error', message: 'Parameter sheet, nomorWR, dan newStatus diperlukan' });
      }
      ensureSheetExists(ss, sheet);
      const sheetObj = ss.getSheetByName(sheet);
      const data     = sheetObj.getDataRange().getValues();
      const headers  = data[0];

      // Cari indeks kolom Nomor WR dan Status
      const colNomorWR = headers.indexOf('Nomor WR');
      const colStatus  = headers.indexOf('Status');

      if (colNomorWR === -1 || colStatus === -1) {
        return createCorsResponse({ status: 'error', message: 'Kolom Nomor WR atau Status tidak ditemukan di sheet ' + sheet });
      }

      let updated = false;
      for (let i = 1; i < data.length; i++) {
        if (String(data[i][colNomorWR]).trim() === String(nomorWR).trim()) {
          sheetObj.getRange(i + 1, colStatus + 1).setValue(newStatus);
          updated = true;
          break; // update baris pertama yang cocok, lalu keluar
        }
      }

      return createCorsResponse({
        status: updated ? 'ok' : 'not_found',
        message: updated
          ? `Status Nomor WR "${nomorWR}" berhasil diubah menjadi "${newStatus}"`
          : `Nomor WR "${nomorWR}" tidak ditemukan di sheet ${sheet}`
      });
    }

    /* ── ACTION: delete ── (Sparepart delete) */
    if (action === 'delete') {
      if (!sheet || !payload.id) {
        return createCorsResponse({ status: 'error', message: 'Parameter sheet dan id diperlukan' });
      }
      ensureSheetExists(ss, sheet);
      const sheetObj = ss.getSheetByName(sheet);
      const data     = sheetObj.getDataRange().getValues();
      const headers  = data[0];
      const colName  = headers.indexOf('Nama Sparepart');
      if (colName === -1) {
        return createCorsResponse({ status: 'error', message: 'Kolom Nama Sparepart tidak ditemukan' });
      }
      for (let i = 1; i < data.length; i++) {
        const rowId = data[i][colName] + '_' + (data[i][1] || '');
        if (rowId === payload.id || data[i][colName] === payload.id) {
          sheetObj.deleteRow(i + 1);
          return createCorsResponse({ status: 'ok', message: 'Sparepart berhasil dihapus' });
        }
      }
      return createCorsResponse({ status: 'not_found', message: 'Sparepart tidak ditemukan' });
    }

    /* ── DEFAULT: append row baru ── */
    if (!sheet || !row) {
      return createCorsResponse({ status: 'error', message: 'Parameter sheet dan row diperlukan' });
    }

    ensureSheetExists(ss, sheet);
    const sheetObj = ss.getSheetByName(sheet);

    // Untuk sheet Sparepart: hitung countdown otomatis
    let finalRow;
    if (sheet === 'Sparepart') {
      finalRow = buildSparepartRow(row);
    } else {
      finalRow = [...row];
    }

    sheetObj.appendRow(finalRow);

    // Auto-format timestamp column
    formatTimestampColumn(sheetObj);

    // Untuk Sparepart: format kolom tanggal
    if (sheet === 'Sparepart') {
      const newRowNum = sheetObj.getLastRow();
      // Format kolom tanggal (kolom 4 = Penggantian Terakhir, kolom 5 = Penggantian Berikutnya)
      sheetObj.getRange(newRowNum, 4).setNumberFormat('dd/MM/yyyy');
      sheetObj.getRange(newRowNum, 5).setNumberFormat('dd/MM/yyyy');
    }

    return createCorsResponse({
      status: 'ok',
      message: `Data berhasil disimpan ke sheet ${sheet}`
    });

  } catch (err) {
    return createCorsResponse({ status: 'error', message: err.toString() });
  }
}

/* ══════════════════════════════════════════════════════════
   HELPER: Build row untuk sheet Sparepart dengan countdown
   ══════════════════════════════════════════════════════════ */
function buildSparepartRow(row) {
  // row dari frontend:
  // [Nama Sparepart, Nama Mesin, Lifetime (hari),
  //  Tanggal Penggantian Terakhir, Tanggal Penggantian Berikutnya,
  //  Status, Sisa Life (%)]
  const namaSp        = row[0] || '';
  const namaMesin     = row[1] || '';
  const lifetimeDays  = parseInt(row[2]) || 1;
  const lastReplaceStr = row[3] || '';
  const nextReplaceStr = row[4] || '';
  const status        = row[5] || 'Baik';
  const sisaLifePct   = row[6] || 0;

  // Hitung sisa hari (countdown)
  let sisaHari = 0;
  if (lastReplaceStr) {
    try {
      const lastDate = new Date(lastReplaceStr);
      const now      = new Date();
      const daysPassed = Math.floor((now - lastDate) / (1000 * 60 * 60 * 24));
      sisaHari = Math.max(0, lifetimeDays - daysPassed);
    } catch (e) {
      sisaHari = lifetimeDays;
    }
  }

  const timestamp = new Date().toLocaleString('id-ID', {
    day: '2-digit', month: '2-digit', year: 'numeric',
    hour: '2-digit', minute: '2-digit', timeZone: 'Asia/Jakarta'
  });

  return [
    namaSp,         // Nama Sparepart
    namaMesin,      // Nama Mesin
    lifetimeDays,   // Lifetime (hari)
    lastReplaceStr, // Tanggal Penggantian Terakhir
    nextReplaceStr, // Tanggal Penggantian Berikutnya
    status,         // Status
    sisaLifePct,    // Sisa Life (%)
    sisaHari,       // Countdown (Hari) — dihitung saat input
    timestamp,      // Timestamp Dibuat
  ];
}

/* ══════════════════════════════════════════════════════════
   HELPER: Pastikan sheet dan header ada
   ══════════════════════════════════════════════════════════ */
function ensureSheetExists(ss, sheetName) {
  let sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
    const headers = SHEET_HEADERS[sheetName];
    if (headers) {
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      // Style header row
      const headerRange = sheet.getRange(1, 1, 1, headers.length);
      headerRange.setBackground('#1a1d2e');
      headerRange.setFontColor('#ffffff');
      headerRange.setFontWeight('bold');
      headerRange.setFontSize(10);
      sheet.setFrozenRows(1);
    }
  }
  return sheet;
}

/* ══════════════════════════════════════════════════════════
   HELPER: Format kolom timestamp agar terbaca
   ══════════════════════════════════════════════════════════ */
function formatTimestampColumn(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow > 1) {
    // Kolom timestamp ada di kolom 1 (index A)
    sheet.getRange(2, 1, lastRow - 1, 1)
      .setNumberFormat('dd/MM/yyyy HH:mm:ss');
  }
}

/* ══════════════════════════════════════════════════════════
   UPDATE STATUS — dipanggil lewat doPost action:'updateStatus'
   Fungsi ini tidak perlu dipanggil langsung; sudah terintegrasi
   di dalam doPost. Tetap tersedia jika dibutuhkan secara manual.
   ══════════════════════════════════════════════════════════ */
function updateStatusByNomorWR(sheetName, nomorWR, newStatus) {
  const ss      = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet   = ss.getSheetByName(sheetName);
  if (!sheet) return false;

  const data    = sheet.getDataRange().getValues();
  const headers = data[0];
  const colWR   = headers.indexOf('Nomor WR');
  const colSt   = headers.indexOf('Status');
  if (colWR === -1 || colSt === -1) return false;

  for (let i = 1; i < data.length; i++) {
    if (String(data[i][colWR]).trim() === String(nomorWR).trim()) {
      sheet.getRange(i + 1, colSt + 1).setValue(newStatus);
      return true;
    }
  }
  return false;
}

/* ══════════════════════════════════════════════════════════
   SETUP AWAL — Jalankan sekali untuk inisialisasi semua sheet
   Buka Apps Script Editor → Jalankan fungsi setupSheets()
   ══════════════════════════════════════════════════════════ */
function setupSheets() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);

  Object.keys(SHEET_HEADERS).forEach(sheetName => {
    ensureSheetExists(ss, sheetName);
  });

  SpreadsheetApp.getUi().alert(
    '✅ Setup Berhasil!\n\nSheet yang dibuat:\n• LaporanKerusakan\n• BreakdownMaintenance\n• PreventiveMaintenance\n• Sparepart\n\nDeploy sebagai Web App untuk menghubungkan ke website PRIMA.'
  );
}

/* ══════════════════════════════════════════════════════════
   UPDATE COUNTDOWN SPAREPART — Jalankan otomatis tiap hari
   atau manual dari Apps Script Editor
   ══════════════════════════════════════════════════════════ */
function updateSparepartCountdowns() {
  const ss        = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet     = ss.getSheetByName('Sparepart');
  if (!sheet) return;

  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return;

  const data    = sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).getValues();
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];

  // Cari indeks kolom
  const colIdx = {};
  headers.forEach((h, i) => { colIdx[h] = i; });

  const now = new Date();

  data.forEach((row, rowIndex) => {
    const lifetimeDays   = parseInt(row[colIdx['Lifetime (hari)']]) || 1;
    let lastReplaceVal   = row[colIdx['Tanggal Penggantian Terakhir']];

    let lastDate;
    if (lastReplaceVal instanceof Date) {
      lastDate = lastReplaceVal;
    } else if (typeof lastReplaceVal === 'string' && lastReplaceVal) {
      lastDate = new Date(lastReplaceVal);
    } else {
      return; // skip baris tidak valid
    }

    if (isNaN(lastDate.getTime())) return;

    const daysPassed  = Math.floor((now - lastDate) / (1000 * 60 * 60 * 24));
    const sisaHari    = Math.max(0, lifetimeDays - daysPassed);
    const sisaLifePct = Math.min(100, Math.max(0, Math.round(((lifetimeDays - daysPassed) / lifetimeDays) * 100)));
    const isOverdue   = daysPassed >= lifetimeDays;

    const nextDate = new Date(lastDate);
    nextDate.setDate(nextDate.getDate() + lifetimeDays);

    const statusStr   = isOverdue ? 'Kritis' : (sisaLifePct <= 30 ? 'Perlu Perhatian' : 'Baik');
    const nextReplace = isOverdue ? 'OVERDUE' : Utilities.formatDate(nextDate, 'Asia/Jakarta', 'yyyy-MM-dd');

    const sheetRow = rowIndex + 2; // +2 karena header di baris 1 dan index mulai 0

    // Update: Tanggal Penggantian Berikutnya, Status, Sisa Life (%), Countdown (Hari)
    if (colIdx['Tanggal Penggantian Berikutnya'] !== undefined) {
      sheet.getRange(sheetRow, colIdx['Tanggal Penggantian Berikutnya'] + 1).setValue(nextReplace);
    }
    if (colIdx['Status'] !== undefined) {
      sheet.getRange(sheetRow, colIdx['Status'] + 1).setValue(statusStr);
    }
    if (colIdx['Sisa Life (%)'] !== undefined) {
      sheet.getRange(sheetRow, colIdx['Sisa Life (%)'] + 1).setValue(sisaLifePct);
    }
    if (colIdx['Countdown (Hari)'] !== undefined) {
      sheet.getRange(sheetRow, colIdx['Countdown (Hari)'] + 1).setValue(sisaHari);
    }

    // Warnai baris berdasarkan status
    const rowRange = sheet.getRange(sheetRow, 1, 1, sheet.getLastColumn());
    if (isOverdue) {
      rowRange.setBackground('#3d1515'); // merah gelap
    } else if (sisaLifePct <= 30) {
      rowRange.setBackground('#3d2e00'); // kuning gelap
    } else {
      rowRange.setBackground(null); // reset ke default
    }
  });

  Logger.log('✅ Countdown sparepart berhasil diupdate: ' + new Date().toLocaleString());
}

/* ══════════════════════════════════════════════════════════
   TRIGGER: Setup trigger harian untuk update countdown
   & trigger onEdit untuk notifikasi
   Jalankan setupTriggers() SEKALI dari Apps Script Editor
   ══════════════════════════════════════════════════════════ */
function setupTriggers() {
  // Hapus trigger lama
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));

  // Trigger saat spreadsheet diedit
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  ScriptApp.newTrigger('onSheetEdit')
    .forSpreadsheet(ss)
    .onEdit()
    .create();

  // Trigger harian pukul 00:00 WIB untuk update countdown sparepart
  ScriptApp.newTrigger('updateSparepartCountdowns')
    .timeBased()
    .atHour(0)
    .everyDays(1)
    .inTimezone('Asia/Jakarta')
    .create();

  Logger.log('✅ Triggers berhasil dibuat:\n• onSheetEdit (on edit)\n• updateSparepartCountdowns (daily 00:00 WIB)');
}

function onSheetEdit(e) {
  const sheet = e.source.getActiveSheet();
  const sheetName = sheet.getName();

  // Kirim notifikasi hanya untuk sheet LaporanKerusakan
  if (sheetName === 'LaporanKerusakan') {
    const range = e.range;
    if (range.getRow() > 1 && range.getColumn() === 1) {
      // Baris baru ditambahkan
      const row = sheet.getRange(range.getRow(), 1, 1, sheet.getLastColumn()).getValues()[0];
      // Uncomment dan isi email jika ingin notifikasi:
      // sendNotificationEmail(row);
    }
  }
}

/* Opsional: Kirim email notifikasi */
/*
function sendNotificationEmail(row) {
  const TO_EMAIL = 'supervisor@perusahaan.com'; // <<< Ganti dengan email supervisor
  const subject = `[PRIMA] Laporan Kerusakan Baru: ${row[2]}`;
  const body = `
    Ada laporan kerusakan mesin baru yang masuk:
    
    Nomor WR: ${row[1]}
    Waktu: ${row[0]}
    Mesin: ${row[2]}
    Jenis Kerusakan: ${row[3]}
    Deskripsi: ${row[4]}
    Pelapor: ${row[6]}
    
    Silakan cek dashboard PRIMA untuk tindak lanjut.
  `;
  MailApp.sendEmail(TO_EMAIL, subject, body);
}
*/
