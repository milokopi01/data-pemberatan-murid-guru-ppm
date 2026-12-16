/**
 * SISTEM PENGURUSAN DATA PPKI — Code.gs v1.11
 * Backend Google Apps Script untuk index.html.
 */
var SPREADSHEET_ID = '1WSp4h3kuT1pRTvPn5dNX5mm4bbuIQqpJsIkcDsACfjw'; // ID Google Sheet data (baris ke-5)
/**
 * CARA PASANG (ringkas):
 * 1. Buka Google Sheet data anda. Pastikan ada tab bernama: guru, murid, ppm
 *    (baris pertama = tajuk kolum).
 * 2. Dalam tab "guru", WAJIB ada kolum KPUTAMA (no. kad pengenalan guru; nama kolum NOKP juga diterima)
 *    untuk log masuk guru. Formatkan kolum itu sebagai Teks (Plain text)
 *    supaya angka 0 di depan tidak hilang.
 *    Cipta juga tab "password" dan letak kata laluan Master Admin
 *    dalam sel A1 tab itu. Tukar kata laluan = edit A1.
 * 3. Extensions > Apps Script, padam kod lama, tampal semua kod ini.
 * 4. Deploy > New deployment > Web app
 *    - Execute as: Me
 *    - Who has access: Anyone
 * 5. Salin URL Web App dan tampal dalam index.html (baris WEB_APP_URL)
 *    atau tampal pada skrin Tetapan Sambungan dalam app.
 *
 * PENTING: Kata laluan Master Admin TIDAK ada dalam kod ini — ia dibaca
 * dari tab "password" sel A1 Google Sheet anda. Jangan kongsi Google
 * Sheet itu secara awam dan sembunyikan tab "password" jika mahu.
 */

// ===== TETAPAN =====
var SHEET_PASSWORD = 'password'; // Kata laluan Master Admin dibaca dari sel A1 tab ini.
                                 // Tukar kata laluan = edit sel A1, tidak perlu deploy semula.
var SHEET_GURU = 'guru';
var SHEET_MURID = 'murid';
var SHEET_PPM = 'ppm';
var SHEET_PENGESAHAN = 'pengesahan'; // dicipta automatik oleh app
var SHEET_TETAPAN = 'tetapan'; // tetapan nisbah Master Admin, dicipta automatik
var SHEET_TETAPAN_KELAS = 'tetapan_kelas'; // nama kelas setiap sekolah, dicipta automatik
var TOKEN_JAM = 12; // tempoh sah sesi log masuk (jam)

var IC_ALIASES = ['KPUTAMA', 'NOKP', 'NO_KP', 'NO_IC', 'IC', 'KAD_PENGENALAN', 'NO_KAD_PENGENALAN', 'MYKAD'];
var KOD_ALIASES = ['KODSEKOLAH', 'KOD_SEKOLAH', 'KOD'];
var NAMA_SEKOLAH_ALIASES = ['NAMA_SEKOLAH', 'SEKOLAH'];
var NAMA_ALIASES = ['NAMA', 'NAMA_PENUH'];

// ===== PINTU MASUK =====
function doGet(e) {
  try {
    var ss = getSpreadsheet_();
    var status = {};
    [SHEET_GURU, SHEET_MURID, SHEET_PPM].forEach(function (nama) {
      var sh = findSheet_(ss, nama);
      status[nama] = sh ? { ada: true, baris: Math.max(0, sh.getLastRow() - 1), header: readHeaders_(sh) } : { ada: false };
    });
    var guruSheet = findSheet_(ss, SHEET_GURU);
    var icAda = guruSheet ? !!findColumn_(readHeaders_(guruSheet), IC_ALIASES) : false;
    var passwordAda = false;
    try { passwordAda = kataLaluanMaster_() !== null; } catch (x) {}
    return jsonOut_({ ok: true, app: 'Sistem Pengurusan Data PPKI', versi: '1.0', sheet: status, kolumIcGuruAda: icAda, kataLaluanMasterAda: passwordAda });
  } catch (err) {
    return jsonOut_({ ok: false, ralat: String(err && err.message || err) });
  }
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    var body = {};
    try { body = JSON.parse((e && e.postData && e.postData.contents) || '{}'); } catch (x) { body = {}; }
    var action = String(body.action || '');
    var hasil;
    if (action === 'loginMaster') hasil = loginMaster_(body);
    else if (action === 'loginGuru') hasil = loginGuru_(body);
    else if (action === 'getData') hasil = getData_(body);
    else if (action === 'saveRecord') { lock.waitLock(30000); hasil = saveRecord_(body); }
    else if (action === 'deleteRecord') { lock.waitLock(30000); hasil = deleteRecord_(body); }
    else if (action === 'sahkan') { lock.waitLock(30000); hasil = sahkan_(body); }
    else if (action === 'simpanTetapan') { lock.waitLock(30000); hasil = simpanTetapan_(body); }
    else if (action === 'simpanTetapanKelas') { lock.waitLock(30000); hasil = simpanTetapanKelas_(body); }
    else hasil = { ok: false, ralat: 'Tindakan tidak dikenali: ' + action };
    return jsonOut_(hasil);
  } catch (err) {
    return jsonOut_({ ok: false, ralat: String(err && err.message || err) });
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

/** Jalankan sekali secara manual dari editor Apps Script untuk semak tetapan. */
function setupAwal() {
  var ss = getSpreadsheet_();
  var laporan = [];
  [SHEET_GURU, SHEET_MURID, SHEET_PPM].forEach(function (nama) {
    var sh = findSheet_(ss, nama);
    laporan.push(nama + ': ' + (sh ? ('ADA, ' + Math.max(0, sh.getLastRow() - 1) + ' rekod, header = ' + readHeaders_(sh).join(', ')) : 'TIADA — sila cipta tab ini'));
  });
  var guru = findSheet_(ss, SHEET_GURU);
  laporan.push('Kolum KPUTAMA (no. KP) dalam sheet guru: ' + (guru && findColumn_(readHeaders_(guru), IC_ALIASES) ? 'ADA' : 'TIADA — log masuk guru tidak akan berfungsi'));
  laporan.push('Tab password sel A1 (kata laluan Master Admin): ' + (kataLaluanMaster_() !== null ? 'ADA (nilai tidak dipaparkan)' : 'TIADA/KOSONG — cipta tab "password" dan isi kata laluan dalam sel A1'));
  ensurePengesahanSheet_(ss);
  laporan.push('Sheet pengesahan: sedia');
  Logger.log(laporan.join('\n'));
  return laporan.join('\n');
}

// ===== LOG MASUK =====
function kataLaluanMaster_() {
  var sh = findSheet_(getSpreadsheet_(), SHEET_PASSWORD);
  if (!sh) return null;
  var nilai = sh.getRange('A1').getValue();
  var teks = String(nilai === null || nilai === undefined ? '' : nilai).trim();
  return teks === '' ? null : teks;
}
function loginMaster_(body) {
  var kataLaluanSebenar = kataLaluanMaster_();
  if (kataLaluanSebenar === null) {
    return { ok: false, kodRalat: 'PASSWORD_TIADA', ralat: 'Kata laluan Master Admin belum ditetapkan. Cipta tab "password" dalam Google Sheet dan letak kata laluan dalam sel A1.' };
  }
  if (String(body.password || '').trim() !== kataLaluanSebenar) {
    Utilities.sleep(800);
    return { ok: false, ralat: 'Kata laluan Master Admin tidak tepat.' };
  }
  var user = { role: 'master', kod: '', nama: 'Master Admin', jawatan: 'Master Admin' };
  return { ok: true, token: buatToken_(user), user: user };
}

function loginGuru_(body) {
  var kod = normalizeKod_(body.kod);
  var ic = digitsOnly_(body.ic);
  if (!kod || !ic) return { ok: false, ralat: 'Sila masukkan Kod Sekolah dan No. Kad Pengenalan.' };
  var ss = getSpreadsheet_();
  var sh = findSheet_(ss, SHEET_GURU);
  if (!sh) return { ok: false, ralat: 'Sheet "guru" tidak dijumpai dalam Google Sheet.' };
  var headers = readHeaders_(sh);
  var icCol = findColumn_(headers, IC_ALIASES);
  if (!icCol) {
    return { ok: false, kodRalat: 'IC_TIADA', ralat: 'Kolum KPUTAMA (no. KP guru) belum ada dalam sheet "guru". Master Admin perlu pastikan kolum KPUTAMA ada (format Teks) dahulu sebelum guru boleh log masuk.' };
  }
  var kodCol = findColumn_(headers, KOD_ALIASES);
  if (!kodCol) return { ok: false, ralat: 'Kolum KODSEKOLAH tidak dijumpai dalam sheet "guru".' };
  var data = readRecords_(sh, headers);
  for (var i = 0; i < data.length; i++) {
    var r = data[i];
    if (normalizeKod_(r[kodCol]) === kod && digitsOnly_(r[icCol]) === ic && ic.length >= 6) {
      var namaCol = findColumn_(headers, NAMA_ALIASES) || 'NAMA';
      var user = { role: 'guru', kod: kod, nama: String(r[namaCol] || 'Guru'), jawatan: String(r['JAWATAN'] || 'Guru Pendidikan Khas') };
      return { ok: true, token: buatToken_(user), user: user };
    }
  }
  Utilities.sleep(800);
  return { ok: false, ralat: 'Kod Sekolah atau No. Kad Pengenalan tidak tepat. Pastikan IC itu milik salah seorang guru sekolah berkenaan dalam sheet "guru".' };
}

// ===== DATA =====
function getData_(body) {
  var user = sahkanToken_(body.token);
  if (!user) return { ok: false, kodRalat: 'SESI_TAMAT', ralat: 'Sesi log masuk sudah tamat. Sila log masuk semula.' };
  var ss = getSpreadsheet_();
  var hasil = { ok: true, user: user, headers: {}, records: {}, pengesahan: [], amaran: [] };
  var peta = { guru: SHEET_GURU, murid: SHEET_MURID, ppm: SHEET_PPM };
  Object.keys(peta).forEach(function (kunci) {
    var sh = findSheet_(ss, peta[kunci]);
    if (!sh) {
      hasil.headers[kunci] = [];
      hasil.records[kunci] = [];
      hasil.amaran.push('Sheet "' + peta[kunci] + '" tidak dijumpai dalam Google Sheet.');
      return;
    }
    var headers = readHeaders_(sh);
    hasil.headers[kunci] = headers;
    var rekod = readRecords_(sh, headers);
    if (user.role === 'guru') {
      var kodCol = findColumn_(headers, KOD_ALIASES);
      rekod = rekod.filter(function (r) { return kodCol && normalizeKod_(r[kodCol]) === user.kod; });
    }
    hasil.records[kunci] = rekod;
  });
  var guruHeaders = hasil.headers.guru || [];
  if (guruHeaders.length && !findColumn_(guruHeaders, IC_ALIASES)) {
    hasil.amaran.push('Kolum KPUTAMA (no. KP) tiada dalam sheet "guru" — guru belum boleh log masuk dengan IC. Pastikan kolum KPUTAMA ada (format Teks) dalam Google Sheet.');
  }
  var psh = ensurePengesahanSheet_(ss);
  var pHeaders = readHeaders_(psh);
  var pengesahan = readRecords_(psh, pHeaders);
  if (user.role === 'guru') {
    pengesahan = pengesahan.filter(function (r) { return normalizeKod_(r['KODSEKOLAH']) === user.kod; });
  }
  hasil.pengesahan = pengesahan;
  hasil.tetapan = bacaTetapan_(ss);
  hasil.tetapanKelas = bacaTetapanKelas_(ss, user);
  return hasil;
}

function saveRecord_(body) {
  var user = sahkanToken_(body.token);
  if (!user) return { ok: false, kodRalat: 'SESI_TAMAT', ralat: 'Sesi log masuk sudah tamat. Sila log masuk semula.' };
  var kunci = String(body.sheet || '');
  var peta = { guru: SHEET_GURU, murid: SHEET_MURID, ppm: SHEET_PPM };
  if (!peta[kunci]) return { ok: false, ralat: 'Jenis rekod tidak sah.' };
  var rekod = body.record || {};
  var ss = getSpreadsheet_();
  var sh = findSheet_(ss, peta[kunci]);
  if (!sh) return { ok: false, ralat: 'Sheet "' + peta[kunci] + '" tidak dijumpai.' };
  var headers = readHeaders_(sh);
  // Kolum baharu yang dihantar app (cth KELAS untuk murid) ditambah automatik
  // di hujung sheet jika belum wujud.
  Object.keys(rekod).forEach(function (k) {
    if (k.charAt(0) !== '_' && headers.indexOf(k) === -1) {
      sh.getRange(1, headers.length + 1).setValue(k);
      headers.push(k);
    }
  });
  var kodCol = findColumn_(headers, KOD_ALIASES);
  var namaCol = findColumn_(headers, NAMA_ALIASES);
  if (!kodCol) return { ok: false, ralat: 'Kolum KODSEKOLAH tidak dijumpai dalam sheet "' + peta[kunci] + '".' };

  var kodBaharu = normalizeKod_(rekod[kodCol]);
  if (user.role === 'guru') kodBaharu = user.kod; // guru hanya boleh simpan untuk sekolah sendiri
  if (!kodBaharu) return { ok: false, ralat: 'Kod Sekolah wajib diisi.' };
  if (namaCol && !String(rekod[namaCol] || '').trim()) return { ok: false, ralat: 'Nama wajib diisi.' };
  rekod[kodCol] = kodBaharu;

  var row = parseInt(rekod._row, 10);
  var kodLama = '';
  if (row && row >= 2 && row <= sh.getLastRow()) {
    var sediaAda = readRow_(sh, headers, row);
    kodLama = normalizeKod_(sediaAda[kodCol]);
    if (user.role === 'guru' && kodLama !== user.kod) {
      return { ok: false, ralat: 'Anda hanya boleh edit rekod sekolah anda sendiri.' };
    }
    // Kekalkan nilai kolum yang tidak dihantar oleh app
    headers.forEach(function (h) { if (rekod[h] === undefined) rekod[h] = sediaAda[h]; });
    tulisBaris_(sh, headers, row, rekod);
  } else {
    row = sh.getLastRow() + 1;
    tulisBaris_(sh, headers, row, rekod);
  }
  renumberBil_(sh, headers);
  tandaPerluSah_(ss, kodBaharu, user);
  if (kodLama && kodLama !== kodBaharu) tandaPerluSah_(ss, kodLama, user);
  return { ok: true, mesej: 'Rekod berjaya disimpan.', row: row };
}

function deleteRecord_(body) {
  var user = sahkanToken_(body.token);
  if (!user) return { ok: false, kodRalat: 'SESI_TAMAT', ralat: 'Sesi log masuk sudah tamat. Sila log masuk semula.' };
  var kunci = String(body.sheet || '');
  var peta = { guru: SHEET_GURU, murid: SHEET_MURID, ppm: SHEET_PPM };
  if (!peta[kunci]) return { ok: false, ralat: 'Jenis rekod tidak sah.' };
  var ss = getSpreadsheet_();
  var sh = findSheet_(ss, peta[kunci]);
  if (!sh) return { ok: false, ralat: 'Sheet "' + peta[kunci] + '" tidak dijumpai.' };
  var headers = readHeaders_(sh);
  var kodCol = findColumn_(headers, KOD_ALIASES);
  var row = parseInt(body.row, 10);
  if (!row || row < 2 || row > sh.getLastRow()) return { ok: false, ralat: 'Rekod tidak dijumpai. Sila segarkan data.' };
  var sediaAda = readRow_(sh, headers, row);
  var kod = kodCol ? normalizeKod_(sediaAda[kodCol]) : '';
  if (user.role === 'guru' && kod !== user.kod) return { ok: false, ralat: 'Anda hanya boleh padam rekod sekolah anda sendiri.' };
  sh.deleteRow(row);
  renumberBil_(sh, headers);
  if (kod) tandaPerluSah_(ss, kod, user);
  return { ok: true, mesej: 'Rekod berjaya dipadam.' };
}

// ===== PENGESAHAN =====
function sahkan_(body) {
  var user = sahkanToken_(body.token);
  if (!user) return { ok: false, kodRalat: 'SESI_TAMAT', ralat: 'Sesi log masuk sudah tamat. Sila log masuk semula.' };
  var kod = user.role === 'guru' ? user.kod : normalizeKod_(body.kod);
  var nama = String(body.nama || '').trim();
  var jawatan = String(body.jawatan || '').trim();
  if (!kod) return { ok: false, ralat: 'Kod Sekolah tidak dinyatakan.' };
  if (!nama || !jawatan) return { ok: false, ralat: 'Sila taip Nama dan Jawatan pengesah.' };
  var ss = getSpreadsheet_();
  var belumKelas = kiraMuridBelumKelas_(ss, kod);
  if (belumKelas > 0) {
    return { ok: false, ralat: belumKelas + ' murid belum ada nama kelas. Guru perlu isi kelas setiap murid dahulu sebelum sahkan data.' };
  }
  var kiraan = kiraSekolah_(ss, kod);
  var sekarang = Utilities.formatDate(new Date(), 'Asia/Kuala_Lumpur', 'dd/MM/yyyy HH:mm:ss');
  upsertPengesahan_(ss, {
    KODSEKOLAH: kod,
    NAMA_SEKOLAH: kiraan.namaSekolah,
    STATUS: 'DISAHKAN',
    NAMA_PENGESAH: nama,
    JAWATAN_PENGESAH: jawatan,
    TARIKH_SAH: sekarang,
    JUMLAH_MURID: kiraan.murid,
    JUMLAH_GURU: kiraan.guru,
    JUMLAH_PPM: kiraan.ppm,
    DIKEMASKINI_OLEH: nama,
    TARIKH_KEMASKINI: sekarang
  });
  return { ok: true, mesej: 'Data sekolah ' + kod + ' berjaya disahkan oleh ' + nama + '.' };
}

function kiraMuridBelumKelas_(ss, kod) {
  var sh = findSheet_(ss, SHEET_MURID);
  if (!sh) return 0;
  var headers = readHeaders_(sh);
  var kodCol = findColumn_(headers, KOD_ALIASES);
  if (!kodCol) return 0;
  var belum = 0;
  readRecords_(sh, headers).forEach(function (r) {
    if (normalizeKod_(r[kodCol]) === kod && !String(r.KELAS || '').trim()) belum++;
  });
  return belum;
}

function tandaPerluSah_(ss, kod, user) {
  var psh = ensurePengesahanSheet_(ss);
  var headers = readHeaders_(psh);
  var rekod = readRecords_(psh, headers);
  var sediaAda = null;
  for (var i = 0; i < rekod.length; i++) {
    if (normalizeKod_(rekod[i]['KODSEKOLAH']) === kod) { sediaAda = rekod[i]; break; }
  }
  var sekarang = Utilities.formatDate(new Date(), 'Asia/Kuala_Lumpur', 'dd/MM/yyyy HH:mm:ss');
  var kiraan = kiraSekolah_(ss, kod);
  upsertPengesahan_(ss, {
    KODSEKOLAH: kod,
    NAMA_SEKOLAH: kiraan.namaSekolah || (sediaAda ? sediaAda['NAMA_SEKOLAH'] : ''),
    STATUS: sediaAda && sediaAda['STATUS'] === 'DISAHKAN' ? 'PERLU_SAHKAN_SEMULA' : 'BELUM_DISAHKAN',
    NAMA_PENGESAH: sediaAda ? sediaAda['NAMA_PENGESAH'] : '',
    JAWATAN_PENGESAH: sediaAda ? sediaAda['JAWATAN_PENGESAH'] : '',
    TARIKH_SAH: sediaAda ? sediaAda['TARIKH_SAH'] : '',
    JUMLAH_MURID: kiraan.murid,
    JUMLAH_GURU: kiraan.guru,
    JUMLAH_PPM: kiraan.ppm,
    DIKEMASKINI_OLEH: user.nama + ' (' + (user.role === 'master' ? 'Master Admin' : user.kod) + ')',
    TARIKH_KEMASKINI: sekarang
  });
}

function upsertPengesahan_(ss, nilai) {
  var sh = ensurePengesahanSheet_(ss);
  var headers = readHeaders_(sh);
  var rekod = readRecords_(sh, headers);
  var row = 0;
  for (var i = 0; i < rekod.length; i++) {
    if (normalizeKod_(rekod[i]['KODSEKOLAH']) === normalizeKod_(nilai.KODSEKOLAH)) { row = rekod[i]._row; break; }
  }
  if (!row) row = sh.getLastRow() + 1;
  tulisBaris_(sh, headers, row, nilai);
}

function ensurePengesahanSheet_(ss) {
  var sh = findSheet_(ss, SHEET_PENGESAHAN);
  if (!sh) {
    sh = ss.insertSheet(SHEET_PENGESAHAN);
    sh.getRange(1, 1, 1, 11).setValues([['KODSEKOLAH', 'NAMA_SEKOLAH', 'STATUS', 'NAMA_PENGESAH', 'JAWATAN_PENGESAH', 'TARIKH_SAH', 'JUMLAH_MURID', 'JUMLAH_GURU', 'JUMLAH_PPM', 'DIKEMASKINI_OLEH', 'TARIKH_KEMASKINI']]);
    sh.setFrozenRows(1);
  }
  return sh;
}

function kiraSekolah_(ss, kod) {
  var hasil = { murid: 0, guru: 0, ppm: 0, namaSekolah: '' };
  var peta = { guru: SHEET_GURU, murid: SHEET_MURID, ppm: SHEET_PPM };
  Object.keys(peta).forEach(function (kunci) {
    var sh = findSheet_(ss, peta[kunci]);
    if (!sh) return;
    var headers = readHeaders_(sh);
    var kodCol = findColumn_(headers, KOD_ALIASES);
    var namaSekolahCol = findColumn_(headers, NAMA_SEKOLAH_ALIASES);
    if (!kodCol) return;
    readRecords_(sh, headers).forEach(function (r) {
      if (normalizeKod_(r[kodCol]) === kod) {
        hasil[kunci]++;
        if (!hasil.namaSekolah && namaSekolahCol) hasil.namaSekolah = String(r[namaSekolahCol] || '');
      }
    });
  });
  return hasil;
}

// ===== TOKEN SESI =====
function buatToken_(user) {
  var payload = { role: user.role, kod: user.kod, nama: user.nama, jawatan: user.jawatan, exp: Date.now() + TOKEN_JAM * 3600 * 1000 };
  var badan = Utilities.base64EncodeWebSafe(JSON.stringify(payload));
  return badan + '.' + tandatangan_(badan);
}
function sahkanToken_(token) {
  try {
    var bahagian = String(token || '').split('.');
    if (bahagian.length !== 2) return null;
    if (tandatangan_(bahagian[0]) !== bahagian[1]) return null;
    var payload = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(bahagian[0])).getDataAsString());
    if (!payload.exp || payload.exp < Date.now()) return null;
    return { role: payload.role, kod: payload.kod || '', nama: payload.nama || '', jawatan: payload.jawatan || '' };
  } catch (e) { return null; }
}
function tandatangan_(teks) {
  var props = PropertiesService.getScriptProperties();
  var rahsia = props.getProperty('TOKEN_SECRET');
  if (!rahsia) {
    rahsia = Utilities.getUuid() + Utilities.getUuid();
    props.setProperty('TOKEN_SECRET', rahsia);
  }
  var sig = Utilities.computeHmacSha256Signature(teks, rahsia);
  return sig.map(function (b) { return ('0' + (b & 0xff).toString(16)).slice(-2); }).join('');
}

// ===== UTILITI SHEET =====
function getSpreadsheet_() {
  if (SPREADSHEET_ID) return SpreadsheetApp.openById(SPREADSHEET_ID);
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('Google Sheet tidak dijumpai. Buka Apps Script dari Google Sheet data (Extensions > Apps Script) atau isi SPREADSHEET_ID dalam Code.gs.');
  return ss;
}
function findSheet_(ss, nama) {
  var sasaran = String(nama).toLowerCase();
  var sheets = ss.getSheets();
  for (var i = 0; i < sheets.length; i++) {
    if (sheets[i].getName().trim().toLowerCase() === sasaran) return sheets[i];
  }
  return null;
}
function normalizeHeader_(h) {
  return String(h || '').trim().toUpperCase().replace(/[\s\-\/]+/g, '_').replace(/[^A-Z0-9_]/g, '');
}
function readHeaders_(sh) {
  var lastCol = Math.max(1, sh.getLastColumn());
  var values = sh.getRange(1, 1, 1, lastCol).getValues()[0];
  var headers = [];
  values.forEach(function (v) {
    var h = normalizeHeader_(v);
    if (h) headers.push(h);
  });
  return headers;
}
function findColumn_(headers, aliases) {
  for (var i = 0; i < aliases.length; i++) {
    if (headers.indexOf(aliases[i]) >= 0) return aliases[i];
  }
  return '';
}
function readRecords_(sh, headers) {
  var lastRow = sh.getLastRow();
  if (lastRow < 2 || !headers.length) return [];
  var values = sh.getRange(2, 1, lastRow - 1, headers.length).getValues();
  var hasil = [];
  values.forEach(function (baris, idx) {
    var kosong = baris.every(function (v) { return v === '' || v === null; });
    if (kosong) return;
    var rekod = { _row: idx + 2 };
    headers.forEach(function (h, c) {
      var v = baris[c];
      rekod[h] = (v instanceof Date) ? Utilities.formatDate(v, 'Asia/Kuala_Lumpur', 'dd/MM/yyyy') : String(v === null || v === undefined ? '' : v).trim();
    });
    hasil.push(rekod);
  });
  return hasil;
}
function readRow_(sh, headers, row) {
  var values = sh.getRange(row, 1, 1, headers.length).getValues()[0];
  var rekod = { _row: row };
  headers.forEach(function (h, c) {
    var v = values[c];
    rekod[h] = (v instanceof Date) ? Utilities.formatDate(v, 'Asia/Kuala_Lumpur', 'dd/MM/yyyy') : String(v === null || v === undefined ? '' : v).trim();
  });
  return rekod;
}
function tulisBaris_(sh, headers, row, rekod) {
  var nilai = headers.map(function (h) {
    var v = rekod[h];
    return v === undefined || v === null ? '' : String(v);
  });
  var range = sh.getRange(row, 1, 1, headers.length);
  range.setNumberFormat('@'); // teks: kekalkan 0 di depan KPUTAMA/NOKP / telefon
  range.setValues([nilai]);
}
function renumberBil_(sh, headers) {
  var idx = headers.indexOf('BIL');
  if (idx < 0) return;
  var lastRow = sh.getLastRow();
  if (lastRow < 2) return;
  var nilai = [];
  for (var r = 2; r <= lastRow; r++) nilai.push([r - 1]);
  sh.getRange(2, idx + 1, nilai.length, 1).setValues(nilai);
}
function normalizeKod_(v) { return String(v || '').trim().toUpperCase().replace(/\s+/g, ''); }
function digitsOnly_(v) { return String(v || '').replace(/\D/g, ''); }
function jsonOut_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}




// ===== TETAPAN NISBAH (Master Admin sahaja boleh ubah) =====
// Disimpan dalam tab "tetapan" sebagai JSON dalam sel A1.
function bacaTetapan_(ss) {
  var sh = findSheet_(ss, SHEET_TETAPAN);
  if (!sh) return null;
  var teks = String(sh.getRange('A1').getValue() || '').trim();
  if (!teks) return null;
  try { return JSON.parse(teks); } catch (e) { return null; }
}
function simpanTetapan_(body) {
  var user = sahkanToken_(body.token);
  if (!user) return { ok: false, kodRalat: 'SESI_TAMAT', ralat: 'Sesi log masuk sudah tamat. Sila log masuk semula.' };
  if (user.role !== 'master') return { ok: false, ralat: 'Hanya Master Admin boleh ubah tetapan nisbah.' };
  var t = body.tetapan || {};
  var peringkat = ['RENDAH', 'MENENGAH'];
  var medanNombor = ['muridPerKelas', 'muridPerGuru', 'guruPerKelas', 'pkpkKelas', 'muridPerPpm'];
  for (var i = 0; i < peringkat.length; i++) {
    var p = t[peringkat[i]] || {};
    for (var j = 0; j < medanNombor.length; j++) {
      var nilai = Number(p[medanNombor[j]]);
      if (!isFinite(nilai) || nilai <= 0) {
        return { ok: false, ralat: 'Nilai tetapan ' + peringkat[i] + ' (' + medanNombor[j] + ') mesti nombor lebih daripada 0.' };
      }
      p[medanNombor[j]] = nilai;
    }
    p.modPpm = p.modPpm === 'nisbah' ? 'nisbah' : 'jadual';
    t[peringkat[i]] = p;
  }
  t.asasGuru = t.asasGuru === 'norma' ? 'norma' : 'ideal';
  var ss = getSpreadsheet_();
  var programBersih = {};
  // Jika medan program tidak dihantar (contoh: simpan Tetapan Nisbah dari
  // versi app lama), kekalkan tag Bukan Program PPKI sedia ada supaya
  // tag sekolah tidak hilang. Jika program dihantar (termasuk {} bila
  // tag terakhir dibuang), nilai yang dihantar itu yang dipakai.
  var programSumber = t.program;
  if (!Object.prototype.hasOwnProperty.call(t, 'program')) {
    var tetapanSediaAda = bacaTetapan_(ss);
    programSumber = tetapanSediaAda && tetapanSediaAda.program;
  }
  if (programSumber && typeof programSumber === 'object') {
    Object.keys(programSumber).forEach(function (kod) {
      if (programSumber[kod] === true) programBersih[String(kod).trim().toUpperCase()] = true;
    });
  }
  t.program = programBersih;
  var sh = findSheet_(ss, SHEET_TETAPAN);
  if (!sh) sh = ss.insertSheet(SHEET_TETAPAN);
  sh.getRange('A1').setValue(JSON.stringify(t));
  return { ok: true, mesej: 'Tetapan berjaya disimpan dalam Google Sheet.' };
}


// ===== TETAPAN KELAS SETIAP SEKOLAH =====
// Tab "tetapan_kelas": KODSEKOLAH | NAMA_KELAS (JSON senarai nama).
// Guru hanya boleh ubah tetapan kelas sekolah sendiri; Master semua.
function ensureTetapanKelasSheet_(ss) {
  var sh = findSheet_(ss, SHEET_TETAPAN_KELAS);
  if (!sh) {
    sh = ss.insertSheet(SHEET_TETAPAN_KELAS);
    sh.getRange(1, 1, 1, 2).setValues([['KODSEKOLAH', 'NAMA_KELAS']]);
  }
  return sh;
}
function bacaTetapanKelas_(ss, user) {
  var sh = findSheet_(ss, SHEET_TETAPAN_KELAS);
  var hasil = {};
  if (!sh) return hasil;
  var headers = readHeaders_(sh);
  readRecords_(sh, headers).forEach(function (r) {
    var kod = normalizeKod_(r.KODSEKOLAH);
    if (!kod) return;
    if (user && user.role === 'guru' && kod !== user.kod) return;
    try {
      var senarai = JSON.parse(String(r.NAMA_KELAS || '[]'));
      if (Array.isArray(senarai)) hasil[kod] = senarai.map(String).filter(Boolean);
    } catch (e) { hasil[kod] = []; }
  });
  return hasil;
}
function simpanTetapanKelas_(body) {
  var user = sahkanToken_(body.token);
  if (!user) return { ok: false, kodRalat: 'SESI_TAMAT', ralat: 'Sesi log masuk sudah tamat. Sila log masuk semula.' };
  var kod = user.role === 'guru' ? user.kod : normalizeKod_(body.kod);
  if (!kod) return { ok: false, ralat: 'Kod Sekolah tidak dinyatakan.' };
  var namaKelas = Array.isArray(body.namaKelas) ? body.namaKelas : [];
  var bersih = [];
  namaKelas.forEach(function (n) {
    var teks = String(n || '').trim();
    if (teks && bersih.indexOf(teks) === -1) bersih.push(teks);
  });
  var ss = getSpreadsheet_();
  var sh = ensureTetapanKelasSheet_(ss);
  var headers = readHeaders_(sh);
  var rekod = readRecords_(sh, headers);
  var sediaAda = null;
  rekod.forEach(function (r) { if (normalizeKod_(r.KODSEKOLAH) === kod) sediaAda = r; });
  var nilai = { KODSEKOLAH: kod, NAMA_KELAS: JSON.stringify(bersih) };
  tulisBaris_(sh, headers, sediaAda ? sediaAda._row : sh.getLastRow() + 1, nilai);
  return { ok: true, mesej: 'Tetapan kelas sekolah ' + kod + ' berjaya disimpan (' + bersih.length + ' nama kelas).' };
}
