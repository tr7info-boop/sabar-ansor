/**
 * SABAR (Sistem Tabungan Ansor Ranting Bunbarat)
 * File: setup.gs
 * Fungsi: Inisialisasi Google Sheets dengan prinsip Safe Migration
 * (Idempoten, Non-Destruktif, Tanpa Underscore pada Nama Sheet).
 */

var SHEET_NAMES = {
  PENGURUS: 'AkunPengurus',
  ANGGOTA: 'DataAnggota',
  TRANSAKSI: 'TransaksiTabungan'
};

var HEADERS_PENGURUS = [
  'IdPengurus',
  'Username',
  'NamaLengkap',
  'PinHash',
  'Jabatan',
  'Status'
];

var HEADERS_ANGGOTA = [
  'IdAnggota',
  'NamaAnggota',
  'NoWhatsApp',
  'PinHash',
  'TotalSetor',
  'TotalTarik',
  'SaldoSaatIni',
  'Status',
  'TanggalDaftar'
];

var HEADERS_TRANSAKSI = [
  'IdTransaksi',
  'TanggalWaktu',
  'IdAnggota',
  'NamaAnggota',
  'NoWhatsApp',
  'JenisTransaksi',
  'Nominal',
  'SaldoSebelum',
  'SaldoSesudah',
  'Keterangan',
  'DicatatOleh'
];

/**
 * Mengambil Spreadsheet aktif (jika terikat di Google Sheets),
 * atau menggunakan SPREADSHEET_ID dari Script Properties,
 * atau membuat Spreadsheet baru secara otomatis jika belum ada.
 */
function getSabarSpreadsheet_() {
  var active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) {
    return active;
  }

  var props = PropertiesService.getScriptProperties();
  var savedId = props.getProperty('SPREADSHEET_ID');
  if (savedId) {
    try {
      return SpreadsheetApp.openById(savedId);
    } catch (err) {
      // Lanjut buat baru jika ID lama tidak valid/dihapus
    }
  }

  var newSs = SpreadsheetApp.create('Database SABAR - Ansor Ranting Bunbarat');
  props.setProperty('SPREADSHEET_ID', newSs.getId());
  return newSs;
}

/**
 * Menghitung hash SHA-256 untuk PIN agar tidak disimpan sebagai teks mentah.
 */
function hashPinSetup_(pin) {
  var raw = 'SABAR_BUNBARAT_' + String(pin).trim();
  var digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, raw, Utilities.Charset.UTF_8);
  var hex = '';
  for (var i = 0; i < digest.length; i++) {
    var byteVal = digest[i];
    if (byteVal < 0) byteVal += 256;
    var byteHex = byteVal.toString(16);
    if (byteHex.length === 1) byteHex = '0' + byteHex;
    hex += byteHex;
  }
  return hex;
}

/**
 * Jalankan fungsi ini satu kali dari Editor Apps Script (atau ulangi saat update versi).
 * Aman dijalankan berulang kali (Safe Migration): tidak menghapus data pengguna.
 */
function setupDatabaseSabar() {
  var ss = getSabarSpreadsheet_();
  var nowStr = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd HH:mm:ss');
  var ymStr = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyyMM');
  var ymdStr = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyyMMdd');

  var resPengurus = ensureSheetSafe_(ss, SHEET_NAMES.PENGURUS, HEADERS_PENGURUS, []);
  var resAnggota = ensureSheetSafe_(ss, SHEET_NAMES.ANGGOTA, HEADERS_ANGGOTA, [4, 5, 6]);
  var resTransaksi = ensureSheetSafe_(ss, SHEET_NAMES.TRANSAKSI, HEADERS_TRANSAKSI, [6, 7, 8]);

  // Data awal HANYA diisi jika sheet benar-benar baru dibuat atau kosong (tanpa baris data)
  if (resPengurus.isEmptyData) {
    resPengurus.sheet.appendRow([
      'ADM-' + ymStr + '-001',
      'bendahara',
      'Sahabat Bendahara',
      hashPinSetup_('123456'),
      'Bendahara Ranting',
      'Aktif'
    ]);
  }

  if (resAnggota.isEmptyData) {
    resAnggota.sheet.appendRow([
      'ANG-' + ymStr + '-001',
      'Sahabat Ahmad Fauzi',
      '6281234567891',
      hashPinSetup_('123456'),
      150000,
      0,
      150000,
      'Aktif',
      nowStr
    ]);
    resAnggota.sheet.appendRow([
      'ANG-' + ymStr + '-002',
      'Sahabat Budi Santoso',
      '6281234567892',
      hashPinSetup_('123456'),
      200000,
      50000,
      150000,
      'Aktif',
      nowStr
    ]);
    formatNumericColumns_(resAnggota.sheet, [4, 5, 6]);
  }

  if (resTransaksi.isEmptyData) {
    resTransaksi.sheet.appendRow([
      'TAB-' + ymdStr + '-001',
      nowStr,
      'ANG-' + ymStr + '-001',
      'Sahabat Ahmad Fauzi',
      '6281234567891',
      'Setor',
      150000,
      0,
      150000,
      'Setoran awal tabungan',
      'Sahabat Bendahara'
    ]);
    resTransaksi.sheet.appendRow([
      'TAB-' + ymdStr + '-002',
      nowStr,
      'ANG-' + ymStr + '-002',
      'Sahabat Budi Santoso',
      '6281234567892',
      'Setor',
      200000,
      0,
      200000,
      'Setoran awal tabungan',
      'Sahabat Bendahara'
    ]);
    resTransaksi.sheet.appendRow([
      'TAB-' + ymdStr + '-003',
      nowStr,
      'ANG-' + ymStr + '-002',
      'Sahabat Budi Santoso',
      '6281234567892',
      'Tarik',
      50000,
      200000,
      150000,
      'Keperluan mendesak',
      'Sahabat Bendahara'
    ]);
    formatNumericColumns_(resTransaksi.sheet, [6, 7, 8]);
  }

  // Hapus sheet default "Sheet1" hanya jika sheet baru lain sudah tersedia dan Sheet1 kosong
  var defaultSheet = ss.getSheetByName('Sheet1');
  if (defaultSheet && ss.getSheets().length > 1 && defaultSheet.getLastRow() === 0) {
    ss.deleteSheet(defaultSheet);
  }

  SpreadsheetApp.flush();
  Logger.log('Setup Database SABAR selesai. URL Spreadsheet: ' + ss.getUrl());
  return {
    ok: true,
    spreadsheetUrl: ss.getUrl(),
    message: 'Database SABAR siap digunakan.'
  };
}

/**
 * Memastikan sheet tersedia dan kolom header sinkron tanpa merusak data lama.
 */
function ensureSheetSafe_(ss, sheetName, expectedHeaders, numericColIndices) {
  var sheet = ss.getSheetByName(sheetName);
  var isNew = false;

  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
    isNew = true;
  }

  var lastRow = sheet.getLastRow();
  var lastCol = sheet.getLastColumn();

  if (lastRow === 0) {
    sheet.getRange(1, 1, 1, expectedHeaders.length).setValues([expectedHeaders]);
    styleHeaderRow_(sheet, expectedHeaders.length);
    if (numericColIndices && numericColIndices.length > 0) {
      formatNumericColumns_(sheet, numericColIndices);
    }
    return { sheet: sheet, isEmptyData: true, isNew: isNew };
  }

  // Safe Migration: cek header yang ada, tambahkan kolom baru hanya di posisi paling kanan
  var existingHeaders = sheet.getRange(1, 1, 1, lastCol).getDisplayValues()[0];
  var existingMap = {};
  for (var i = 0; i < existingHeaders.length; i++) {
    var h = String(existingHeaders[i]).trim();
    if (h) existingMap[h.toLowerCase()] = true;
  }

  var missingHeaders = [];
  for (var j = 0; j < expectedHeaders.length; j++) {
    if (!existingMap[expectedHeaders[j].toLowerCase()]) {
      missingHeaders.push(expectedHeaders[j]);
    }
  }

  if (missingHeaders.length > 0) {
    var startCol = lastCol + 1;
    sheet.getRange(1, startCol, 1, missingHeaders.length).setValues([missingHeaders]);
    styleHeaderRow_(sheet, lastCol + missingHeaders.length);
  }

  if (numericColIndices && numericColIndices.length > 0) {
    formatNumericColumns_(sheet, numericColIndices);
  }

  var isEmptyData = sheet.getLastRow() <= 1;
  return { sheet: sheet, isEmptyData: isEmptyData, isNew: isNew };
}

function styleHeaderRow_(sheet, totalCols) {
  var headerRange = sheet.getRange(1, 1, 1, totalCols);
  headerRange.setBackground('#064E3B');
  headerRange.setFontColor('#FFFFFF');
  headerRange.setFontWeight('bold');
  sheet.setFrozenRows(1);
}

function formatNumericColumns_(sheet, zeroBasedIndices) {
  var maxRows = Math.max(sheet.getMaxRows() - 1, 1);
  for (var i = 0; i < zeroBasedIndices.length; i++) {
    var colOneBased = zeroBasedIndices[i] + 1;
    sheet.getRange(2, colOneBased, maxRows, 1).setNumberFormat('0');
  }
}
