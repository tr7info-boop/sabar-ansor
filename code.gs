/**
 * SABAR (Sistem Tabungan Ansor Ranting Bunbarat)
 * File: code.gs
 * Fungsi: Backend controller, autentikasi, penomoran sekuensial anti-tabrakan,
 *         pencarian/filter/pagination backend, dan manajemen transaksi tabungan.
 */

var COL_PENGURUS = {
  ID: 0,           // Kolom A: IdPengurus
  USERNAME: 1,     // Kolom B: Username
  NAMA: 2,         // Kolom C: NamaLengkap
  PIN_HASH: 3,     // Kolom D: PinHash
  JABATAN: 4,      // Kolom E: Jabatan
  STATUS: 5        // Kolom F: Status
};

var COL_ANGGOTA = {
  ID: 0,           // Kolom A: IdAnggota
  NAMA: 1,         // Kolom B: NamaAnggota
  NO_WA: 2,        // Kolom C: NoWhatsApp
  PIN_HASH: 3,     // Kolom D: PinHash
  TOTAL_SETOR: 4,  // Kolom E: TotalSetor
  TOTAL_TARIK: 5,  // Kolom F: TotalTarik
  SALDO: 6,        // Kolom G: SaldoSaatIni
  STATUS: 7,       // Kolom H: Status
  TGL_DAFTAR: 8    // Kolom I: TanggalDaftar
};

var COL_TRANSAKSI = {
  ID: 0,           // Kolom A: IdTransaksi
  TANGGAL: 1,      // Kolom B: TanggalWaktu
  ID_ANGGOTA: 2,   // Kolom C: IdAnggota
  NAMA_ANGGOTA: 3, // Kolom D: NamaAnggota
  NO_WA: 4,        // Kolom E: NoWhatsApp
  JENIS: 5,        // Kolom F: JenisTransaksi
  NOMINAL: 6,      // Kolom G: Nominal
  SALDO_SEBELUM: 7,// Kolom H: SaldoSebelum
  SALDO_SESUDAH: 8,// Kolom I: SaldoSesudah
  KETERANGAN: 9,   // Kolom J: Keterangan
  DICATAT_OLEH: 10 // Kolom K: DicatatOleh
};

var SESSION_TTL_SECONDS = 21600; // 6 jam

/**
 * Entry point Web App Google Apps Script.
 */
function doGet(e) {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('SABAR - Tabungan Ansor Ranting Bunbarat')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// ============================================================================
// HELPER UTILITAS & KEAMANAN
// ============================================================================

function getSheetSafe_(sheetName) {
  var ss = getSabarSpreadsheet_();
  var sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    setupDatabaseSabar();
    sheet = ss.getSheetByName(sheetName);
  }
  return sheet;
}

function getAllDataRows_(sheet) {
  var lastRow = sheet.getLastRow();
  var lastCol = sheet.getLastColumn();
  if (lastRow <= 1 || lastCol === 0) {
    return [];
  }
  return sheet.getRange(2, 1, lastRow - 1, lastCol).getDisplayValues();
}

function parseAmount_(val) {
  if (typeof val === 'number') {
    return isNaN(val) ? 0 : Math.round(val);
  }
  var cleaned = String(val || '').replace(/[^0-9-]/g, '');
  var num = parseInt(cleaned, 10);
  return isNaN(num) ? 0 : num;
}

function sanitizeInputText_(val, maxLen) {
  var text = String(val || '').replace(/[\r\n\t]+/g, ' ').trim();
  if (maxLen && text.length > maxLen) {
    text = text.substring(0, maxLen);
  }
  // Cegah formula injection saat ditulis ke Google Sheets
  if (/^[=+\-@]/.test(text)) {
    text = "'" + text;
  }
  return text;
}

function normalizePhone_(rawPhone) {
  var digits = String(rawPhone || '').replace(/[^0-9]/g, '');
  if (!digits) return '';
  if (digits.indexOf('0') === 0) {
    digits = '62' + digits.substring(1);
  } else if (digits.indexOf('8') === 0) {
    digits = '62' + digits;
  }
  if (digits.indexOf('62') !== 0 || digits.length < 10 || digits.length > 15) {
    return '';
  }
  return digits;
}

function formatNowJakarta_() {
  return Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd HH:mm:ss');
}

function formatYmJakarta_() {
  return Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyyMM');
}

function formatYmdJakarta_() {
  return Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyyMMdd');
}

function formatMonthPrefixJakarta_() {
  return Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM');
}

function pad3_(num) {
  var s = String(num);
  while (s.length < 3) s = '0' + s;
  return s;
}

function generateNextId_(rows, idColIdx, prefixWithDash) {
  var maxSeq = 0;
  for (var i = 0; i < rows.length; i++) {
    var val = String(rows[i][idColIdx] || '').trim();
    if (val.indexOf(prefixWithDash) === 0) {
      var suffix = val.substring(prefixWithDash.length);
      var parsed = parseInt(suffix, 10);
      if (!isNaN(parsed) && parsed > maxSeq) {
        maxSeq = parsed;
      }
    }
  }
  return prefixWithDash + pad3_(maxSeq + 1);
}

function createSession_(sessionData) {
  var token = Utilities.getUuid();
  var cache = CacheService.getScriptCache();
  cache.put('SABAR_SESS_' + token, JSON.stringify(sessionData), SESSION_TTL_SECONDS);
  return token;
}

function requireSession_(token, requiredRole) {
  if (!token) {
    throw new Error('SESSION_EXPIRED: Sesi login tidak ditemukan. Silakan masuk kembali.');
  }
  var cache = CacheService.getScriptCache();
  var raw = cache.get('SABAR_SESS_' + String(token));
  if (!raw) {
    throw new Error('SESSION_EXPIRED: Sesi Anda telah berakhir. Silakan login kembali.');
  }
  var sess = JSON.parse(raw);
  if (requiredRole && sess.role !== requiredRole) {
    throw new Error('FORBIDDEN: Anda tidak memiliki hak akses untuk tindakan ini.');
  }
  // Perpanjang TTL sesi aktif
  cache.put('SABAR_SESS_' + String(token), raw, SESSION_TTL_SECONDS);
  return sess;
}

// ============================================================================
// AUTENTIKASI & PROFIL
// ============================================================================

function loginUser(role, identifier, pin) {
  try {
    var cleanRole = String(role || '').trim().toLowerCase();
    var cleanId = String(identifier || '').trim();
    var cleanPin = String(pin || '').trim();

    if (!cleanId || !cleanPin) {
      return { ok: false, message: 'Mohon isi Username/No. WA dan PIN Anda.' };
    }

    var pinHash = hashPinSetup_(cleanPin);

    if (cleanRole === 'pengurus') {
      var sheetP = getSheetSafe_(SHEET_NAMES.PENGURUS);
      var rowsP = getAllDataRows_(sheetP);
      for (var i = 0; i < rowsP.length; i++) {
        var row = rowsP[i];
        var uname = String(row[COL_PENGURUS.USERNAME] || '').trim().toLowerCase();
        var statusP = String(row[COL_PENGURUS.STATUS] || '').trim();
        if (uname === cleanId.toLowerCase() && row[COL_PENGURUS.PIN_HASH] === pinHash) {
          if (statusP !== 'Aktif') {
            return { ok: false, message: 'Akun pengurus berstatus Nonaktif.' };
          }
          var userObj = {
            id: row[COL_PENGURUS.ID],
            role: 'pengurus',
            nama: row[COL_PENGURUS.NAMA],
            jabatan: row[COL_PENGURUS.JABATAN],
            username: row[COL_PENGURUS.USERNAME]
          };
          var token = createSession_(userObj);
          return { ok: true, token: token, user: userObj };
        }
      }
      return { ok: false, message: 'Username atau PIN Pengurus salah.' };
    }

    if (cleanRole === 'anggota') {
      var sheetA = getSheetSafe_(SHEET_NAMES.ANGGOTA);
      var rowsA = getAllDataRows_(sheetA);
      var normalizedInputWa = normalizePhone_(cleanId);
      for (var j = 0; j < rowsA.length; j++) {
        var rA = rowsA[j];
        var idA = String(rA[COL_ANGGOTA.ID] || '').trim().toUpperCase();
        var waA = String(rA[COL_ANGGOTA.NO_WA] || '').trim();
        var statusA = String(rA[COL_ANGGOTA.STATUS] || '').trim();
        var isMatch = (normalizedInputWa && waA === normalizedInputWa) || (idA === cleanId.toUpperCase());

        if (isMatch && rA[COL_ANGGOTA.PIN_HASH] === pinHash) {
          if (statusA !== 'Aktif') {
            return { ok: false, message: 'Akun anggota berstatus Nonaktif. Hubungi bendahara.' };
          }
          var memberObj = {
            id: rA[COL_ANGGOTA.ID],
            role: 'anggota',
            nama: rA[COL_ANGGOTA.NAMA],
            noWa: rA[COL_ANGGOTA.NO_WA],
            jabatan: 'Anggota Ranting'
          };
          var tokenA = createSession_(memberObj);
          return { ok: true, token: tokenA, user: memberObj };
        }
      }
      return { ok: false, message: 'Nomor WA / ID Anggota atau PIN salah.' };
    }

    return { ok: false, message: 'Peran login tidak valid.' };
  } catch (err) {
    return { ok: false, message: 'Terjadi kesalahan login: ' + err.message };
  }
}

function logoutUser(token) {
  try {
    if (token) {
      CacheService.getScriptCache().remove('SABAR_SESS_' + String(token));
    }
    return { ok: true };
  } catch (err) {
    return { ok: true };
  }
}

function changeMyPin(token, oldPin, newPin) {
  var lock = LockService.getScriptLock();
  try {
    var sess = requireSession_(token);
    var cleanOld = String(oldPin || '').trim();
    var cleanNew = String(newPin || '').trim();

    if (!/^[0-9]{4,8}$/.test(cleanNew)) {
      return { ok: false, message: 'PIN baru harus berupa 4 sampai 8 digit angka.' };
    }

    lock.waitLock(15000);
    var oldHash = hashPinSetup_(cleanOld);
    var newHash = hashPinSetup_(cleanNew);

    if (sess.role === 'pengurus') {
      var sheetP = getSheetSafe_(SHEET_NAMES.PENGURUS);
      var rowsP = getAllDataRows_(sheetP);
      for (var i = 0; i < rowsP.length; i++) {
        if (rowsP[i][COL_PENGURUS.ID] === sess.id) {
          if (rowsP[i][COL_PENGURUS.PIN_HASH] !== oldHash) {
            return { ok: false, message: 'PIN lama tidak sesuai.' };
          }
          sheetP.getRange(i + 2, COL_PENGURUS.PIN_HASH + 1).setValue(newHash);
          SpreadsheetApp.flush();
          return { ok: true, message: 'PIN pengurus berhasil diperbarui.' };
        }
      }
    } else {
      var sheetA = getSheetSafe_(SHEET_NAMES.ANGGOTA);
      var rowsA = getAllDataRows_(sheetA);
      for (var j = 0; j < rowsA.length; j++) {
        if (rowsA[j][COL_ANGGOTA.ID] === sess.id) {
          if (rowsA[j][COL_ANGGOTA.PIN_HASH] !== oldHash) {
            return { ok: false, message: 'PIN lama tidak sesuai.' };
          }
          sheetA.getRange(j + 2, COL_ANGGOTA.PIN_HASH + 1).setValue(newHash);
          SpreadsheetApp.flush();
          return { ok: true, message: 'PIN Anda berhasil diperbarui.' };
        }
      }
    }
    return { ok: false, message: 'Akun tidak ditemukan.' };
  } catch (err) {
    return { ok: false, message: err.message };
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

// ============================================================================
// DASHBOARD & PENOMORAN OTOMATIS
// ============================================================================

function getDashboardData(token) {
  try {
    var sess = requireSession_(token);
    var sheetA = getSheetSafe_(SHEET_NAMES.ANGGOTA);
    var sheetT = getSheetSafe_(SHEET_NAMES.TRANSAKSI);
    var rowsA = getAllDataRows_(sheetA);
    var rowsT = getAllDataRows_(sheetT);
    var currentMonthPrefix = formatMonthPrefixJakarta_();

    if (sess.role === 'pengurus') {
      var totalSaldoKas = 0;
      var anggotaAktifCount = 0;
      var activeMembers = [];

      for (var i = 0; i < rowsA.length; i++) {
        var rA = rowsA[i];
        var saldoA = parseAmount_(rA[COL_ANGGOTA.SALDO]);
        totalSaldoKas += saldoA;
        if (String(rA[COL_ANGGOTA.STATUS] || '').trim() === 'Aktif') {
          anggotaAktifCount++;
          activeMembers.push({
            id: rA[COL_ANGGOTA.ID],
            nama: rA[COL_ANGGOTA.NAMA],
            noWa: rA[COL_ANGGOTA.NO_WA],
            saldo: saldoA
          });
        }
      }

      activeMembers.sort(function (a, b) {
        return a.nama.localeCompare(b.nama);
      });

      var setorBulanIni = 0;
      var tarikBulanIni = 0;
      var recentTx = [];

      for (var j = rowsT.length - 1; j >= 0; j--) {
        var rT = rowsT[j];
        var tgl = String(rT[COL_TRANSAKSI.TANGGAL] || '');
        var jenis = String(rT[COL_TRANSAKSI.JENIS] || '');
        var nominal = parseAmount_(rT[COL_TRANSAKSI.NOMINAL]);

        if (tgl.indexOf(currentMonthPrefix) === 0) {
          if (jenis === 'Setor') setorBulanIni += nominal;
          else if (jenis === 'Tarik') tarikBulanIni += nominal;
        }

        if (recentTx.length < 5) {
          recentTx.push(mapTransaksiRow_(rT));
        }
      }

      var nextTxId = generateNextId_(rowsT, COL_TRANSAKSI.ID, 'TAB-' + formatYmdJakarta_() + '-');

      return {
        ok: true,
        role: 'pengurus',
        metrics: {
          totalSaldoKas: totalSaldoKas,
          anggotaAktif: anggotaAktifCount,
          setorBulanIni: setorBulanIni,
          tarikBulanIni: tarikBulanIni
        },
        recentTransactions: recentTx,
        activeMembers: activeMembers,
        nextTxId: nextTxId
      };
    }

    // Mode Anggota: hanya data dirinya sendiri
    var myData = null;
    for (var k = 0; k < rowsA.length; k++) {
      if (rowsA[k][COL_ANGGOTA.ID] === sess.id) {
        myData = mapAnggotaRow_(rowsA[k]);
        break;
      }
    }

    if (!myData) {
      return { ok: false, message: 'Data anggota tidak ditemukan.' };
    }

    var myRecentTx = [];
    for (var m = rowsT.length - 1; m >= 0; m--) {
      if (rowsT[m][COL_TRANSAKSI.ID_ANGGOTA] === sess.id) {
        myRecentTx.push(mapTransaksiRow_(rowsT[m]));
        if (myRecentTx.length >= 5) break;
      }
    }

    return {
      ok: true,
      role: 'anggota',
      member: myData,
      recentTransactions: myRecentTx
    };
  } catch (err) {
    return { ok: false, message: err.message };
  }
}

function getNextTransactionId(token) {
  try {
    requireSession_(token, 'pengurus');
    var sheetT = getSheetSafe_(SHEET_NAMES.TRANSAKSI);
    var rowsT = getAllDataRows_(sheetT);
    var nextId = generateNextId_(rowsT, COL_TRANSAKSI.ID, 'TAB-' + formatYmdJakarta_() + '-');
    return { ok: true, nextId: nextId };
  } catch (err) {
    return { ok: false, message: err.message };
  }
}

function getNextMemberId(token) {
  try {
    requireSession_(token, 'pengurus');
    var sheetA = getSheetSafe_(SHEET_NAMES.ANGGOTA);
    var rowsA = getAllDataRows_(sheetA);
    var nextId = generateNextId_(rowsA, COL_ANGGOTA.ID, 'ANG-' + formatYmJakarta_() + '-');
    return { ok: true, nextId: nextId };
  } catch (err) {
    return { ok: false, message: err.message };
  }
}

// ============================================================================
// TRANSAKSI TABUNGAN (SEARCH, FILTER, PAGINATION & SAVE DENGAN LOCK)
// ============================================================================

function getTransaksiList(token, params) {
  try {
    var sess = requireSession_(token);
    var opt = params || {};
    var search = String(opt.search || '').trim().toLowerCase();
    var jenisFilter = String(opt.jenis || 'Semua').trim();
    var idAnggotaFilter = sess.role === 'anggota' ? sess.id : String(opt.idAnggota || '').trim();
    var limit = Math.min(Math.max(parseInt(opt.limit, 10) || 15, 1), 100);
    var offset = Math.max(parseInt(opt.offset, 10) || 0, 0);

    var sheetT = getSheetSafe_(SHEET_NAMES.TRANSAKSI);
    var rowsT = getAllDataRows_(sheetT);

    var matched = [];
    for (var i = rowsT.length - 1; i >= 0; i--) {
      var r = rowsT[i];
      if (idAnggotaFilter && r[COL_TRANSAKSI.ID_ANGGOTA] !== idAnggotaFilter) {
        continue;
      }
      if (jenisFilter !== 'Semua' && r[COL_TRANSAKSI.JENIS] !== jenisFilter) {
        continue;
      }
      if (search) {
        var hay = (
          String(r[COL_TRANSAKSI.ID] || '') + ' ' +
          String(r[COL_TRANSAKSI.NAMA_ANGGOTA] || '') + ' ' +
          String(r[COL_TRANSAKSI.NO_WA] || '') + ' ' +
          String(r[COL_TRANSAKSI.KETERANGAN] || '') + ' ' +
          String(r[COL_TRANSAKSI.TANGGAL] || '')
        ).toLowerCase();
        if (hay.indexOf(search) === -1) {
          continue;
        }
      }
      matched.push(mapTransaksiRow_(r));
    }

    var total = matched.length;
    var items = matched.slice(offset, offset + limit);
    return {
      ok: true,
      items: items,
      total: total,
      hasMore: (offset + items.length) < total
    };
  } catch (err) {
    return { ok: false, message: err.message };
  }
}

function saveTransaksi(token, payload) {
  var lock = LockService.getScriptLock();
  try {
    var sess = requireSession_(token, 'pengurus');
    var data = payload || {};
    var idAnggota = String(data.idAnggota || '').trim();
    var jenis = String(data.jenis || '').trim();
    var nominal = parseAmount_(data.nominal);
    var keterangan = sanitizeInputText_(data.keterangan || '', 160);

    if (!idAnggota) {
      return { ok: false, message: 'Silakan pilih anggota terlebih dahulu.' };
    }
    if (jenis !== 'Setor' && jenis !== 'Tarik') {
      return { ok: false, message: 'Jenis transaksi harus Setor atau Tarik.' };
    }
    if (!nominal || nominal <= 0) {
      return { ok: false, message: 'Nominal tabungan harus lebih dari Rp 0.' };
    }
    if (!keterangan) {
      keterangan = jenis === 'Setor' ? 'Setoran tabungan anggota' : 'Penarikan tabungan anggota';
    }

    lock.waitLock(15000);

    var sheetA = getSheetSafe_(SHEET_NAMES.ANGGOTA);
    var sheetT = getSheetSafe_(SHEET_NAMES.TRANSAKSI);
    var rowsA = getAllDataRows_(sheetA);
    var rowsT = getAllDataRows_(sheetT);

    var targetRowIndex = -1;
    var memberRow = null;
    for (var i = 0; i < rowsA.length; i++) {
      if (rowsA[i][COL_ANGGOTA.ID] === idAnggota) {
        targetRowIndex = i + 2; // baris sheet 1-based
        memberRow = rowsA[i];
        break;
      }
    }

    if (!memberRow) {
      return { ok: false, message: 'Data anggota tidak ditemukan.' };
    }
    if (String(memberRow[COL_ANGGOTA.STATUS] || '').trim() !== 'Aktif') {
      return { ok: false, message: 'Anggota berstatus Nonaktif dan tidak dapat bertransaksi.' };
    }

    var totalSetor = parseAmount_(memberRow[COL_ANGGOTA.TOTAL_SETOR]);
    var totalTarik = parseAmount_(memberRow[COL_ANGGOTA.TOTAL_TARIK]);
    var saldoSebelum = parseAmount_(memberRow[COL_ANGGOTA.SALDO]);

    if (jenis === 'Tarik' && nominal > saldoSebelum) {
      return {
        ok: false,
        message: 'Saldo tidak mencukupi untuk penarikan. Saldo saat ini: Rp ' + saldoSebelum.toLocaleString('id-ID')
      };
    }

    var newTotalSetor = jenis === 'Setor' ? totalSetor + nominal : totalSetor;
    var newTotalTarik = jenis === 'Tarik' ? totalTarik + nominal : totalTarik;
    var saldoSesudah = newTotalSetor - newTotalTarik;

    var prefix = 'TAB-' + formatYmdJakarta_() + '-';
    var idTransaksi = generateNextId_(rowsT, COL_TRANSAKSI.ID, prefix);
    var nowStr = formatNowJakarta_();
    var namaAnggota = memberRow[COL_ANGGOTA.NAMA];
    var noWa = memberRow[COL_ANGGOTA.NO_WA];

    var newRow = [
      idTransaksi,
      nowStr,
      idAnggota,
      namaAnggota,
      noWa,
      jenis,
      nominal,
      saldoSebelum,
      saldoSesudah,
      keterangan,
      sess.nama
    ];

    sheetT.appendRow(newRow);
    sheetA.getRange(targetRowIndex, COL_ANGGOTA.TOTAL_SETOR + 1, 1, 3).setValues([[
      newTotalSetor,
      newTotalTarik,
      saldoSesudah
    ]]);

    // Pastikan angka terformat bersih sebagai integer
    sheetT.getRange(sheetT.getLastRow(), COL_TRANSAKSI.NOMINAL + 1, 1, 3).setNumberFormat('0');
    sheetA.getRange(targetRowIndex, COL_ANGGOTA.TOTAL_SETOR + 1, 1, 3).setNumberFormat('0');

    SpreadsheetApp.flush();

    var savedTx = {
      id: idTransaksi,
      tanggal: nowStr,
      idAnggota: idAnggota,
      namaAnggota: namaAnggota,
      noWa: noWa,
      jenis: jenis,
      nominal: nominal,
      saldoSebelum: saldoSebelum,
      saldoSesudah: saldoSesudah,
      keterangan: keterangan,
      dicatatOleh: sess.nama
    };

    var nextTxIdAfter = prefix + pad3_(parseInt(idTransaksi.substring(prefix.length), 10) + 1);

    return {
      ok: true,
      message: 'Transaksi ' + idTransaksi + ' berhasil disimpan.',
      transaksi: savedTx,
      nextTxId: nextTxIdAfter,
      updatedMemberSaldo: {
        id: idAnggota,
        totalSetor: newTotalSetor,
        totalTarik: newTotalTarik,
        saldo: saldoSesudah
      }
    };
  } catch (err) {
    return { ok: false, message: err.message };
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

// ============================================================================
// KELOLA ANGGOTA (SEARCH, FILTER, PAGINATION & CREATE/UPDATE)
// ============================================================================

function getAnggotaList(token, params) {
  try {
    requireSession_(token, 'pengurus');
    var opt = params || {};
    var search = String(opt.search || '').trim().toLowerCase();
    var statusFilter = String(opt.status || 'Semua').trim();
    var limit = Math.min(Math.max(parseInt(opt.limit, 10) || 20, 1), 100);
    var offset = Math.max(parseInt(opt.offset, 10) || 0, 0);

    var sheetA = getSheetSafe_(SHEET_NAMES.ANGGOTA);
    var rowsA = getAllDataRows_(sheetA);

    var matched = [];
    for (var i = 0; i < rowsA.length; i++) {
      var r = rowsA[i];
      if (statusFilter !== 'Semua' && r[COL_ANGGOTA.STATUS] !== statusFilter) {
        continue;
      }
      if (search) {
        var hay = (
          String(r[COL_ANGGOTA.ID] || '') + ' ' +
          String(r[COL_ANGGOTA.NAMA] || '') + ' ' +
          String(r[COL_ANGGOTA.NO_WA] || '')
        ).toLowerCase();
        if (hay.indexOf(search) === -1) {
          continue;
        }
      }
      matched.push(mapAnggotaRow_(r));
    }

    matched.sort(function (a, b) {
      return a.nama.localeCompare(b.nama);
    });

    var total = matched.length;
    var items = matched.slice(offset, offset + limit);

    return {
      ok: true,
      items: items,
      total: total,
      hasMore: (offset + items.length) < total
    };
  } catch (err) {
    return { ok: false, message: err.message };
  }
}

function saveAnggota(token, payload) {
  var lock = LockService.getScriptLock();
  try {
    requireSession_(token, 'pengurus');
    var data = payload || {};
    var mode = String(data.mode || 'create').trim();
    var idAnggota = String(data.idAnggota || '').trim();
    var nama = sanitizeInputText_(data.nama || '', 80);
    var noWa = normalizePhone_(data.noWa || '');
    var status = String(data.status || 'Aktif').trim() === 'Nonaktif' ? 'Nonaktif' : 'Aktif';
    var pinInput = String(data.pin || '').trim();

    if (!nama || nama.length < 2) {
      return { ok: false, message: 'Nama anggota minimal 2 huruf.' };
    }
    if (!noWa) {
      return { ok: false, message: 'Nomor WhatsApp tidak valid. Gunakan format 08... atau 628...' };
    }
    if (pinInput && !/^[0-9]{4,8}$/.test(pinInput)) {
      return { ok: false, message: 'PIN anggota harus 4 sampai 8 digit angka.' };
    }

    lock.waitLock(15000);

    var sheetA = getSheetSafe_(SHEET_NAMES.ANGGOTA);
    var rowsA = getAllDataRows_(sheetA);

    if (mode === 'create') {
      for (var i = 0; i < rowsA.length; i++) {
        if (String(rowsA[i][COL_ANGGOTA.NO_WA] || '').trim() === noWa) {
          return { ok: false, message: 'Nomor WhatsApp sudah terdaftar atas nama ' + rowsA[i][COL_ANGGOTA.NAMA] + '.' };
        }
      }
      var newId = generateNextId_(rowsA, COL_ANGGOTA.ID, 'ANG-' + formatYmJakarta_() + '-');
      var pinToUse = pinInput || '123456';
      var nowStr = formatNowJakarta_();

      sheetA.appendRow([
        newId,
        nama,
        noWa,
        hashPinSetup_(pinToUse),
        0,
        0,
        0,
        status,
        nowStr
      ]);
      sheetA.getRange(sheetA.getLastRow(), COL_ANGGOTA.TOTAL_SETOR + 1, 1, 3).setNumberFormat('0');
      SpreadsheetApp.flush();

      return {
        ok: true,
        message: 'Anggota baru ' + nama + ' (' + newId + ') berhasil ditambahkan.',
        member: {
          id: newId,
          nama: nama,
          noWa: noWa,
          totalSetor: 0,
          totalTarik: 0,
          saldo: 0,
          status: status,
          tanggalDaftar: nowStr
        }
      };
    }

    // Mode Edit
    var targetRowIdx = -1;
    var existingRow = null;
    for (var j = 0; j < rowsA.length; j++) {
      if (rowsA[j][COL_ANGGOTA.ID] === idAnggota) {
        targetRowIdx = j + 2;
        existingRow = rowsA[j];
      } else if (String(rowsA[j][COL_ANGGOTA.NO_WA] || '').trim() === noWa) {
        return { ok: false, message: 'Nomor WhatsApp sudah digunakan anggota lain (' + rowsA[j][COL_ANGGOTA.NAMA] + ').' };
      }
    }

    if (targetRowIdx === -1) {
      return { ok: false, message: 'Anggota tidak ditemukan.' };
    }

    sheetA.getRange(targetRowIdx, COL_ANGGOTA.NAMA + 1).setValue(nama);
    sheetA.getRange(targetRowIdx, COL_ANGGOTA.NO_WA + 1).setValue(noWa);
    sheetA.getRange(targetRowIdx, COL_ANGGOTA.STATUS + 1).setValue(status);
    if (pinInput) {
      sheetA.getRange(targetRowIdx, COL_ANGGOTA.PIN_HASH + 1).setValue(hashPinSetup_(pinInput));
    }
    SpreadsheetApp.flush();

    return {
      ok: true,
      message: 'Data anggota ' + nama + ' berhasil diperbarui.',
      member: {
        id: idAnggota,
        nama: nama,
        noWa: noWa,
        totalSetor: parseAmount_(existingRow[COL_ANGGOTA.TOTAL_SETOR]),
        totalTarik: parseAmount_(existingRow[COL_ANGGOTA.TOTAL_TARIK]),
        saldo: parseAmount_(existingRow[COL_ANGGOTA.SALDO]),
        status: status,
        tanggalDaftar: existingRow[COL_ANGGOTA.TGL_DAFTAR]
      }
    };
  } catch (err) {
    return { ok: false, message: err.message };
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

// ============================================================================
// EKSPOR LAPORAN CSV
// ============================================================================

function exportLaporanCsv(token, params) {
  try {
    requireSession_(token, 'pengurus');
    var res = getTransaksiList(token, {
      search: params && params.search ? params.search : '',
      jenis: params && params.jenis ? params.jenis : 'Semua',
      limit: 5000,
      offset: 0
    });
    if (!res.ok) return res;

    var lines = [];
    lines.push('IdTransaksi,TanggalWaktu,IdAnggota,NamaAnggota,NoWhatsApp,JenisTransaksi,Nominal,SaldoSebelum,SaldoSesudah,Keterangan,DicatatOleh');

    for (var i = 0; i < res.items.length; i++) {
      var it = res.items[i];
      var cols = [
        csvCell_(it.id),
        csvCell_(it.tanggal),
        csvCell_(it.idAnggota),
        csvCell_(it.namaAnggota),
        csvCell_(it.noWa),
        csvCell_(it.jenis),
        it.nominal,
        it.saldoSebelum,
        it.saldoSesudah,
        csvCell_(it.keterangan),
        csvCell_(it.dicatatOleh)
      ];
      lines.push(cols.join(','));
    }

    var filename = 'Laporan_SABAR_' + formatYmdJakarta_() + '.csv';
    return {
      ok: true,
      filename: filename,
      csvContent: '\uFEFF' + lines.join('\r\n')
    };
  } catch (err) {
    return { ok: false, message: err.message };
  }
}

function csvCell_(val) {
  var s = String(val || '').replace(/"/g, '""');
  return '"' + s + '"';
}

// ============================================================================
// ROW MAPPERS
// ============================================================================

function mapAnggotaRow_(r) {
  return {
    id: r[COL_ANGGOTA.ID],
    nama: r[COL_ANGGOTA.NAMA],
    noWa: r[COL_ANGGOTA.NO_WA],
    totalSetor: parseAmount_(r[COL_ANGGOTA.TOTAL_SETOR]),
    totalTarik: parseAmount_(r[COL_ANGGOTA.TOTAL_TARIK]),
    saldo: parseAmount_(r[COL_ANGGOTA.SALDO]),
    status: r[COL_ANGGOTA.STATUS],
    tanggalDaftar: r[COL_ANGGOTA.TGL_DAFTAR]
  };
}

function mapTransaksiRow_(r) {
  return {
    id: r[COL_TRANSAKSI.ID],
    tanggal: r[COL_TRANSAKSI.TANGGAL],
    idAnggota: r[COL_TRANSAKSI.ID_ANGGOTA],
    namaAnggota: r[COL_TRANSAKSI.NAMA_ANGGOTA],
    noWa: r[COL_TRANSAKSI.NO_WA],
    jenis: r[COL_TRANSAKSI.JENIS],
    nominal: parseAmount_(r[COL_TRANSAKSI.NOMINAL]),
    saldoSebelum: parseAmount_(r[COL_TRANSAKSI.SALDO_SEBELUM]),
    saldoSesudah: parseAmount_(r[COL_TRANSAKSI.SALDO_SESUDAH]),
    keterangan: r[COL_TRANSAKSI.KETERANGAN],
    dicatatOleh: r[COL_TRANSAKSI.DICATAT_OLEH]
  };
}
