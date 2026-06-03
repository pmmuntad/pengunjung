// ============================================================
// BUKU TAMU PMM UNTAD - Google Apps Script
// ============================================================
// SETUP: 
// 1. Buka https://script.google.com dan buat proyek baru
// 2. Tempel kode ini
// 3. Ganti SPREADSHEET_ID dengan ID spreadsheet kamu
// 4. Deploy sebagai Web App (Execute as: Me, Who has access: Anyone)
// 5. Salin URL Web App ke index.html (variabel APPS_SCRIPT_URL)
// ============================================================

// Kosongkan jika ingin pakai spreadsheet yang aktif (direkomendasikan)
// Isi jika ingin menentukan spreadsheet tertentu via ID
const SPREADSHEET_ID = '1CRPdERR8gPbPTcGU9LIWxz8TROaMY-D3IKljsc7qx5I'; // ← Kosongkan = pakai spreadsheet aktif
const SHEET_TAMU     = 'Buku Tamu Baru';
const SHEET_RATING   = 'Rating';

// ── Kolom Buku Tamu ──────────────────────────────────────────
// A: Timestamp | B: ID_Unik | C: NIM/NIDN/NUPTK/NIP
// D: Nama | E: No WA | F: Keperluan | G: Deskripsi
// H: Status (Pending/Selesai) | I: Rating | J: Komentar Rating

function doGet(e) {
  return handleRequest(e);
}

function doPost(e) {
  return handleRequest(e);
}

function handleRequest(e) {
  const headers = {
    'Access-Control-Allow-Origin': '*',
    'Access-Control-Allow-Methods': 'GET, POST, OPTIONS',
    'Access-Control-Allow-Headers': 'Content-Type',
    'Content-Type': 'application/json'
  };

  try {
    const params = e.parameter || {};
    const action = params.action || (e.postData ? JSON.parse(e.postData.contents).action : null);
    let data = {};

    if (e.postData) {
      try { data = JSON.parse(e.postData.contents); } catch (_) { data = params; }
    } else {
      data = params;
    }

    let result;
    switch (action) {
      case 'submitTamu':   result = submitTamu(data);   break;
      case 'submitRating': result = submitRating(data); break;
      case 'getAll':       result = getAll(data);       break;
      case 'updateStatus': result = updateStatus(data); break;
      case 'getStats':     result = getStats(data);     break;
      default:
        result = { success: false, message: 'Action tidak dikenali: ' + action };
    }

    return ContentService
      .createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ success: false, message: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

// ── Helper: Ambil Spreadsheet ─────────────────────────────────
// Otomatis pakai spreadsheet aktif jika SPREADSHEET_ID kosong
function getSpreadsheet() {
  if (SPREADSHEET_ID && SPREADSHEET_ID.trim() !== '') {
    return SpreadsheetApp.openById(SPREADSHEET_ID);
  }
  return SpreadsheetApp.getActiveSpreadsheet();
}

// ── Trigger: onOpen ───────────────────────────────────────────
// Dipanggil otomatis setiap kali spreadsheet dibuka
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('⚙️ PMM UNTAD')
    .addItem('🚀 Inisialisasi Sheet', 'initSheets')
    .addItem('📊 Lihat Statistik', 'showStats')
    .addSeparator()
    .addItem('🗑️ Reset Data (Hati-hati!)', 'resetData')
    .addToUi();

  // Inisialisasi otomatis jika sheet belum ada
  autoInitIfNeeded();
}

// ── Auto-init jika Sheet Belum Ada ───────────────────────────
function autoInitIfNeeded() {
  const ss          = getSpreadsheet();
  const needsTamu   = !ss.getSheetByName(SHEET_TAMU);
  const needsRating = !ss.getSheetByName(SHEET_RATING);
  if (needsTamu || needsRating) {
    initSheets();
    SpreadsheetApp.getUi().alert(
      '✅ Sheet Dibuat Otomatis',
      'Sheet "' + SHEET_TAMU + '" dan "' + SHEET_RATING + '" berhasil dibuat.',
      SpreadsheetApp.getUi().ButtonSet.OK
    );
  }
}

// ── Inisialisasi Sheet ────────────────────────────────────────
function initSheets() {
  const ss = getSpreadsheet();

  // ── Sheet Buku Tamu ──
  let sheetTamu = ss.getSheetByName(SHEET_TAMU);
  if (!sheetTamu) sheetTamu = ss.insertSheet(SHEET_TAMU);

  // Header (hanya tulis jika baris 1 masih kosong)
  const headerTamu = ['Timestamp','ID','NIM/NIDN/NUPTK/NIP','Nama Lengkap',
                      'No WhatsApp','Keperluan','Deskripsi','Status','Rating','Komentar Rating'];
  const existingH  = sheetTamu.getRange(1, 1, 1, headerTamu.length).getValues()[0];
  if (existingH.every(v => v === '' || v === null)) {
    sheetTamu.getRange(1, 1, 1, headerTamu.length).setValues([headerTamu]);
  }

  // Styling header
  sheetTamu.getRange(1, 1, 1, headerTamu.length)
    .setFontWeight('bold')
    .setBackground('#1a3c6e')
    .setFontColor('#ffffff')
    .setHorizontalAlignment('center');

  // Lebar kolom
  sheetTamu.setFrozenRows(1);
  [160, 130, 160, 180, 130, 150, 250, 100, 80, 200].forEach((w, i) =>
    sheetTamu.setColumnWidth(i + 1, w)
  );

  // Validasi dropdown: Status
  sheetTamu.getRange(2, 8, 1000, 1).setDataValidation(
    SpreadsheetApp.newDataValidation()
      .requireValueInList(['Pending', 'Selesai'], true)
      .setAllowInvalid(false).build()
  );

  // Validasi dropdown: Keperluan
  sheetTamu.getRange(2, 6, 1000, 1).setDataValidation(
    SpreadsheetApp.newDataValidation()
      .requireValueInList(['Kampus Berdampak', 'SITAMPAN', 'SIGA-8'], true)
      .setAllowInvalid(true).build()
  );

  // Conditional formatting: Selesai=hijau, Pending=kuning
  const cfRules = sheetTamu.getConditionalFormatRules();
  cfRules.push(
    SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo('Selesai')
      .setBackground('#c8e6c9').setFontColor('#1b5e20')
      .setRanges([sheetTamu.getRange('H2:H1001')]).build()
  );
  cfRules.push(
    SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo('Pending')
      .setBackground('#fff9c4').setFontColor('#f57f17')
      .setRanges([sheetTamu.getRange('H2:H1001')]).build()
  );
  sheetTamu.setConditionalFormatRules(cfRules);

  // ── Sheet Rating ──
  let sheetRating = ss.getSheetByName(SHEET_RATING);
  if (!sheetRating) sheetRating = ss.insertSheet(SHEET_RATING);

  const headerRating = ['Timestamp', 'ID Tamu', 'Bintang', 'Komentar'];
  const existingHR   = sheetRating.getRange(1, 1, 1, 4).getValues()[0];
  if (existingHR.every(v => v === '' || v === null)) {
    sheetRating.getRange(1, 1, 1, 4).setValues([headerRating]);
  }
  sheetRating.getRange(1, 1, 1, 4)
    .setFontWeight('bold').setBackground('#1a3c6e')
    .setFontColor('#ffffff').setHorizontalAlignment('center');
  sheetRating.setFrozenRows(1);
  [160, 130, 80, 250].forEach((w, i) => sheetRating.setColumnWidth(i + 1, w));

  // ── Sheet Ringkasan ──
  let sheetSum = ss.getSheetByName('Ringkasan');
  if (!sheetSum) {
    sheetSum = ss.insertSheet('Ringkasan');
    sheetSum.getRange('A1').setValue('📊 RINGKASAN BUKU TAMU PMM UNTAD')
      .setFontWeight('bold').setFontSize(14).setFontColor('#1a3c6e');
    const rows = [
      ['Total Tamu',        "=COUNTA('Buku Tamu'!B2:B)"],
      ['Sudah Selesai',     "=COUNTIF('Buku Tamu'!H2:H,"Selesai")"],
      ['Masih Pending',     "=COUNTIF('Buku Tamu'!H2:H,"Pending")"],
      ['Rata-rata Rating',  "=IFERROR(AVERAGEIF('Buku Tamu'!I2:I,"<>",'Buku Tamu'!I2:I),"-")"],
    ];
    sheetSum.getRange(3, 1, rows.length, 2).setValues(rows);
    sheetSum.getRange('A7').setValue('Keperluan:').setFontWeight('bold');
    const kepRows = [
      ['Kampus Berdampak', "=COUNTIF('Buku Tamu'!F2:F,"Kampus Berdampak")"],
      ['SITAMPAN',         "=COUNTIF('Buku Tamu'!F2:F,"SITAMPAN")"],
      ['SIGA-8',           "=COUNTIF('Buku Tamu'!F2:F,"SIGA-8")"],
    ];
    sheetSum.getRange(8, 1, kepRows.length, 2).setValues(kepRows);
    sheetSum.setColumnWidth(1, 180);
    sheetSum.setColumnWidth(2, 120);
    sheetSum.getRange('B3:B10').setFontWeight('bold')
      .setFontColor('#1a3c6e').setHorizontalAlignment('right');
  }

  ss.setActiveSheet(sheetTamu);
  Logger.log('✅ initSheets selesai: ' + ss.getName());
  return { success: true, message: 'Sheet berhasil diinisialisasi di: ' + ss.getName() };
}

// ── Tampilkan Statistik via Dialog ───────────────────────────
function showStats() {
  const result = getStats({});
  if (!result.success) { SpreadsheetApp.getUi().alert('Gagal memuat statistik.'); return; }
  const s = result.stats;
  const msg =
    '📅 Hari ini    : ' + s.daily    + ' tamu\n' +
    '📅 Minggu ini  : ' + s.weekly   + ' tamu\n' +
    '📅 Bulan ini   : ' + s.monthly  + ' tamu\n' +
    '📅 Tahun ini   : ' + s.yearly   + ' tamu\n\n' +
    '✅ Selesai     : ' + s.selesai  + ' (' + s.pctSelesai + '%)\n' +
    '⏳ Pending     : ' + s.pending  + '\n\n' +
    '⭐ Avg Rating  : ' + s.avgRating + ' (' + s.ratingCount + ' penilaian)\n' +
    '🕐 Jam Sibuk   : ' + s.peakHour;
  SpreadsheetApp.getUi().alert('📊 Statistik PMM UNTAD', msg, SpreadsheetApp.getUi().ButtonSet.OK);
}

// ── Reset Data ────────────────────────────────────────────────
function resetData() {
  const ui = SpreadsheetApp.getUi();
  const konfirmasi = ui.alert(
    '⚠️ Konfirmasi Reset',
    'Yakin ingin menghapus SEMUA data tamu dan rating?\nAksi ini tidak bisa dibatalkan!',
    ui.ButtonSet.YES_NO
  );
  if (konfirmasi !== ui.Button.YES) return;

  const ss = getSpreadsheet();
  const sheetTamu   = ss.getSheetByName(SHEET_TAMU);
  const sheetRating = ss.getSheetByName(SHEET_RATING);
  if (sheetTamu   && sheetTamu.getLastRow()   > 1) sheetTamu.deleteRows(2,   sheetTamu.getLastRow()   - 1);
  if (sheetRating && sheetRating.getLastRow() > 1) sheetRating.deleteRows(2, sheetRating.getLastRow() - 1);
  ui.alert('✅ Data berhasil direset.');
}

// ── Pasang Trigger onOpen ─────────────────────────────────────
// Jalankan sekali manual dari editor untuk mendaftarkan trigger
function createTrigger() {
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === 'onOpen') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('onOpen')
    .forSpreadsheet(getSpreadsheet())
    .onOpen()
    .create();
  SpreadsheetApp.getUi().alert('✅ Trigger onOpen berhasil dipasang!');
}

// ── Submit Tamu ───────────────────────────────────────────────
function submitTamu(data) {
  const ss    = getSpreadsheet();
  let sheet   = ss.getSheetByName(SHEET_TAMU);
  if (!sheet) { initSheets(); sheet = ss.getSheetByName(SHEET_TAMU); }

  const id        = 'PMM-' + new Date().getTime();
  const timestamp = new Date().toLocaleString('id-ID', { timeZone: 'Asia/Makassar' });

  // Validasi
  if (!data.nim || !data.nama || !data.wa || !data.keperluan || !data.deskripsi)
    return { success: false, message: 'Semua field wajib diisi!' };

  if (!/^62\d{8,13}$/.test(data.wa))
    return { success: false, message: 'Nomor WA harus diawali 62 dan berupa angka (10-15 digit).' };

  sheet.appendRow([
    timestamp,
    id,
    data.nim.toUpperCase(),
    data.nama.toUpperCase(),
    data.wa,
    data.keperluan,
    data.deskripsi,
    'Pending',
    '',
    ''
  ]);

  // Auto-resize kolom
  sheet.autoResizeColumns(1, 10);

  return { success: true, message: 'Data berhasil disimpan!', id: id };
}

// ── Submit Rating ─────────────────────────────────────────────
function submitRating(data) {
  const ss         = getSpreadsheet();
  const sheetTamu  = ss.getSheetByName(SHEET_TAMU);
  let sheetRating  = ss.getSheetByName(SHEET_RATING);
  if (!sheetRating) { initSheets(); sheetRating = ss.getSheetByName(SHEET_RATING); }

  const timestamp = new Date().toLocaleString('id-ID', { timeZone: 'Asia/Makassar' });

  // Simpan ke sheet rating
  sheetRating.appendRow([timestamp, data.id || '', data.rating, data.komentar || '']);

  // Update kolom rating di sheet tamu
  if (data.id && sheetTamu) {
    const rows      = sheetTamu.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
      if (rows[i][1] === data.id) {
        sheetTamu.getRange(i + 1, 9).setValue(data.rating);
        sheetTamu.getRange(i + 1, 10).setValue(data.komentar || '');
        break;
      }
    }
  }

  return { success: true, message: 'Rating berhasil disimpan!' };
}

// ── Get All (untuk Admin) ─────────────────────────────────────
function getAll(data) {
  const ss    = getSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_TAMU);
  if (!sheet) return { success: true, data: [] };

  const rows   = sheet.getDataRange().getValues();
  const header = rows[0];
  const result = [];

  for (let i = 1; i < rows.length; i++) {
    const row = rows[i];
    result.push({
      row     : i + 1,
      timestamp: row[0],
      id      : row[1],
      nim     : row[2],
      nama    : row[3],
      wa      : row[4],
      keperluan: row[5],
      deskripsi: row[6],
      status  : row[7] || 'Pending',
      rating  : row[8] || '',
      komentar: row[9] || ''
    });
  }

  // Urutkan terbaru di atas
  result.reverse();

  return { success: true, data: result };
}

// ── Update Status ─────────────────────────────────────────────
function updateStatus(data) {
  const ss    = getSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_TAMU);
  if (!sheet) return { success: false, message: 'Sheet tidak ditemukan' };

  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][1] === data.id) {
      sheet.getRange(i + 1, 8).setValue(data.status);
      return { success: true, message: 'Status diperbarui!' };
    }
  }

  return { success: false, message: 'ID tidak ditemukan' };
}

// ── Statistik ─────────────────────────────────────────────────
function getStats(data) {
  const ss    = getSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_TAMU);
  if (!sheet) return { success: true, stats: {} };

  const rows  = sheet.getDataRange().getValues();
  const now   = new Date();
  const wita  = 'Asia/Makassar';

  const toDay   = d => Utilities.formatDate(new Date(d), wita, 'yyyy-MM-dd');
  const toWeek  = d => { const dt = new Date(d); const day = dt.getDay(); dt.setDate(dt.getDate() - day); return toDay(dt); };
  const toMonth = d => Utilities.formatDate(new Date(d), wita, 'yyyy-MM');
  const toYear  = d => Utilities.formatDate(new Date(d), wita, 'yyyy');

  const todayStr = toDay(now);
  const weekStr  = toWeek(now);
  const monthStr = toMonth(now);
  const yearStr  = toYear(now);

  let daily = 0, weekly = 0, monthly = 0, yearly = 0;
  let totalRating = 0, ratingCount = 0;
  let pending = 0, selesai = 0;
  const hourCount  = Array(24).fill(0);
  const keperluan  = {};

  for (let i = 1; i < rows.length; i++) {
    const row = rows[i];
    if (!row[0]) continue;
    const dt = new Date(row[0]);
    if (isNaN(dt)) continue;

    if (toDay(dt)   === todayStr) daily++;
    if (toWeek(dt)  === weekStr)  weekly++;
    if (toMonth(dt) === monthStr) monthly++;
    if (toYear(dt)  === yearStr)  yearly++;

    hourCount[dt.getHours()]++;

    if (row[7] === 'Selesai') selesai++;
    else pending++;

    if (row[8] && !isNaN(Number(row[8]))) {
      totalRating += Number(row[8]);
      ratingCount++;
    }

    const kep = row[5] || 'Lainnya';
    keperluan[kep] = (keperluan[kep] || 0) + 1;
  }

  const total      = rows.length - 1;
  const avgRating  = ratingCount > 0 ? (totalRating / ratingCount).toFixed(1) : 0;
  const pctSelesai = total > 0 ? ((selesai / total) * 100).toFixed(1) : 0;
  const peakHour   = hourCount.indexOf(Math.max(...hourCount));

  return {
    success: true,
    stats: {
      daily, weekly, monthly, yearly,
      total, selesai, pending,
      avgRating, ratingCount,
      pctSelesai,
      peakHour: peakHour + ':00 - ' + (peakHour + 1) + ':00',
      hourCount,
      keperluan
    }
  };
}