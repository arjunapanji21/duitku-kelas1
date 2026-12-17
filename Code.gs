/**
 * DuitKu — Catatan Kas Usaha & Pribadi (Kelas 1: Apps Script + Spreadsheet)
 * Frontend Index.html dilayani doGet(); data di Google Spreadsheet.
 *
 * Cara pasang (member): tempel file ini utuh ke Code.gs, buat file HTML
 * bernama Index lalu tempel Index.html utuh, jalankan setupDatabase() sekali,
 * lalu Deploy > New deployment > Web app > Execute as: Me,
 * Who has access: Anyone. Alamat /exec adalah alamat aplikasinya.
 */

// PIN AWAL — WAJIB DIGANTI. Login pertama dengan PIN ini hanya membuka
// layar ganti PIN; data tidak bisa diakses sebelum PIN diganti. Hash
// salted-nya disimpan setupDatabase() ke Script Properties; PIN asli
// tidak pernah disimpan di Script Properties, spreadsheet, Index.html,
// atau log. Lupa PIN: pemilik menghapus PIN_HASH di Project Settings >
// Script properties, lalu PIN awal berlaku sekali lagi + ganti paksa.
var PIN_AWAL = '1234';

// Placeholder: ID spreadsheet TIDAK perlu diisi manual. setupDatabase()
// membuat spreadsheet di folder database/ dan menyimpan ID-nya di
// Script Properties. Nilai ini hanya penanda "belum disiapkan".
var ID_DATABASE_DUITKU = 'ID_DATABASE_DUITKU_KAMU';

var NAMA_APLIKASI = 'DuitKu';
var ZONA_WAKTU = 'Asia/Jakarta';
var SHEET_TRANSAKSI = 'Transaksi';
var SHEET_KATEGORI = 'Kategori';
var SHEET_TARGET = 'Target';

var HEADER_TRANSAKSI = ['ID', 'Tanggal', 'Jenis', 'Keterangan', 'Kategori', 'Jumlah'];
var HEADER_KATEGORI = ['ID', 'Nama', 'Jenis'];
var HEADER_TARGET = ['ID', 'Nama', 'Terkumpul', 'Target', 'Catatan'];

var KATEGORI_AWAL = [
  ['KAT-01', 'Penjualan', 'masuk'],
  ['KAT-02', 'Bahan', 'keluar'],
  ['KAT-03', 'Operasional', 'keluar'],
  ['KAT-04', 'Pribadi', 'keluar'],
  ['KAT-05', 'Lainnya', 'masuk']
];

// ---------------------------------------------------------------- halaman

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle(NAMA_APLIKASI + ' — Catatan Kas Usaha & Pribadi')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// ---------------------------------------------------------------- penyiapan

/**
 * Jalankan SEKALI dari editor. Membuat folder database/ di samping project,
 * spreadsheet DuitKu di dalamnya, sheet Transaksi/Kategori/Target, dan
 * menyimpan ID spreadsheet ke Script Properties. Aman dijalankan ulang:
 * database yang sudah ada dipakai lagi, tidak membuat duplikat.
 */
function setupDatabase() {
  var props = PropertiesService.getScriptProperties();
  pastikanPinAwal_(props);
  var idTersimpan = props.getProperty('DB_ID');
  if (idTersimpan) {
    var ssAda = SpreadsheetApp.openById(idTersimpan);
    pastikanSheet_(ssAda);
    return 'Database sudah ada dan dipakai lagi: ' + ssAda.getName() +
      ' (' + idTersimpan + '). Tidak ada file baru dibuat.';
  }

  var folderAplikasi = folderProject_();
  var folderDatabase = ambilAtauBuatFolder_(folderAplikasi, 'database');
  ambilAtauBuatFolder_(folderAplikasi, 'Cadangan');

  var ss = SpreadsheetApp.create(NAMA_APLIKASI + ' — Database');
  DriveApp.getFileById(ss.getId()).moveTo(folderDatabase);
  pastikanSheet_(ss);
  props.setProperty('DB_ID', ss.getId());
  return 'Selesai. Spreadsheet "' + ss.getName() + '" dibuat di folder ' +
    'database/ dengan sheet Transaksi, Kategori, dan Target. ' +
    'Berikutnya: Deploy > New deployment > Web app (Me + Anyone).';
}

function folderProject_() {
  var berkas = DriveApp.getFileById(ScriptApp.getScriptId());
  var induk = berkas.getParents();
  if (!induk.hasNext()) {
    throw new Error('Project belum berada di dalam folder aplikasi. ' +
      'Pindahkan project ini ke folder aplikasi di Drive, lalu jalankan lagi.');
  }
  return induk.next();
}

function ambilAtauBuatFolder_(induk, nama) {
  var ada = induk.getFoldersByName(nama);
  return ada.hasNext() ? ada.next() : induk.createFolder(nama);
}

function pastikanSheet_(ss) {
  buatSheetJikaBelumAda_(ss, SHEET_TRANSAKSI, HEADER_TRANSAKSI);
  var kategori = buatSheetJikaBelumAda_(ss, SHEET_KATEGORI, HEADER_KATEGORI);
  buatSheetJikaBelumAda_(ss, SHEET_TARGET, HEADER_TARGET);
  if (kategori.getLastRow() < 2) {
    kategori.getRange(2, 1, KATEGORI_AWAL.length, HEADER_KATEGORI.length)
      .setValues(KATEGORI_AWAL);
  }
  var bawaan = ss.getSheetByName('Sheet1');
  if (bawaan && ss.getSheets().length > 1 && bawaan.getLastRow() === 0) {
    ss.deleteSheet(bawaan);
  }
}

function buatSheetJikaBelumAda_(ss, nama, header) {
  var sheet = ss.getSheetByName(nama);
  if (!sheet) sheet = ss.insertSheet(nama);
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, header.length).setValues([header]);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function getDb_() {
  var id = PropertiesService.getScriptProperties().getProperty('DB_ID');
  if (!id || id === ID_DATABASE_DUITKU) {
    throw new Error('Database belum disiapkan. Jalankan fungsi ' +
      'setupDatabase() sekali dari editor Apps Script.');
  }
  return SpreadsheetApp.openById(id);
}

// ---------------------------------------------------------------- keamanan
// Sesuai master prompt Kelas 1 Section 9: PIN dicek server-side lewat
// cekPin, hash salted di Script Properties, token sesi di CacheService.

var PROP_PIN_HASH = 'PIN_HASH';
var PROP_PIN_SALT = 'PIN_SALT';
var PROP_PIN_MASIH_AWAL = 'PIN_MASIH_AWAL';
var MAKS_GAGAL_PIN = 5;
var SESI_DETIK = 21600; // 6 jam, batas CacheService

/** Hash salted SHA-256; hasil hex, PIN asli tidak pernah disimpan. */
function hashPin_(pin, salt) {
  var bytes = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256, salt + ':' + String(pin),
    Utilities.Charset.UTF_8);
  return bytes.map(function (b) {
    var hex = (b < 0 ? b + 256 : b).toString(16);
    return hex.length === 1 ? '0' + hex : hex;
  }).join('');
}

function simpanPin_(props, pin, masihAwal) {
  var salt = Utilities.getUuid();
  props.setProperty(PROP_PIN_SALT, salt);
  props.setProperty(PROP_PIN_HASH, hashPin_(pin, salt));
  props.setProperty(PROP_PIN_MASIH_AWAL, masihAwal ? '1' : '0');
}

/** Seed hash PIN awal sekali; juga jalur pemulihan bila hash dihapus pemilik. */
function pastikanPinAwal_(props) {
  if (!props.getProperty(PROP_PIN_HASH) || !props.getProperty(PROP_PIN_SALT)) {
    simpanPin_(props, PIN_AWAL, true);
  }
}

function pinCocok_(props, pin) {
  pastikanPinAwal_(props);
  return hashPin_(pin, props.getProperty(PROP_PIN_SALT)) ===
    props.getProperty(PROP_PIN_HASH);
}

function buatSesi_(wajibGantiPin) {
  var token = Utilities.getUuid() + Utilities.getUuid();
  CacheService.getScriptCache().put('sesi:' + token, JSON.stringify({
    peran: 'Pemilik', wajibGantiPin: !!wajibGantiPin
  }), SESI_DETIK);
  return token;
}

function sesiDariToken_(token) {
  if (!token) return null;
  var isi = CacheService.getScriptCache().get('sesi:' + String(token));
  if (!isi) return null;
  try { return JSON.parse(isi); } catch (e) { return null; }
}

/**
 * Login PIN. Benar -> token sesi acak. PIN awal -> token hanya boleh
 * memanggil gantiPin() sampai PIN diganti. Salah berulang diperlambat.
 */
function cekPin(pin) {
  var cache = CacheService.getScriptCache();
  var gagal = Number(cache.get('pin-gagal') || 0);
  if (gagal >= MAKS_GAGAL_PIN) {
    return { ok: false, pesan: 'PIN salah. Coba lagi sebentar lagi.' };
  }
  var props = PropertiesService.getScriptProperties();
  if (!pinCocok_(props, String(pin || ''))) {
    cache.put('pin-gagal', String(gagal + 1), 600);
    return { ok: false, pesan: gagal + 1 >= MAKS_GAGAL_PIN
      ? 'PIN salah. Coba lagi sebentar lagi.' : 'PIN salah. Coba lagi.' };
  }
  cache.remove('pin-gagal');
  var wajibGanti = props.getProperty(PROP_PIN_MASIH_AWAL) === '1';
  return { ok: true, token: buatSesi_(wajibGanti), wajibGantiPin: wajibGanti };
}

/** Validasi token tersimpan (refresh halaman tidak memaksa login ulang). */
function cekSesi(token) {
  var sesi = sesiDariToken_(token);
  if (!sesi) return { ok: false };
  return { ok: true, wajibGantiPin: !!sesi.wajibGantiPin };
}

function validasiPinBaru_(pinBaru) {
  var pin = String(pinBaru || '');
  if (!/^\d{4,8}$/.test(pin)) {
    throw new Error('PIN baru harus 4-8 angka.');
  }
  if (pin === PIN_AWAL) {
    throw new Error('PIN baru tidak boleh sama dengan PIN awal. Pilih PIN lain.');
  }
  return pin;
}

/** Ganti PIN paksa saat login pertama (token wajibGantiPin). */
function gantiPin(token, pinBaru) {
  var sesi = sesiDariToken_(token);
  if (!sesi) throw new Error('Sesi berakhir. Masuk lagi dengan PIN.');
  if (!sesi.wajibGantiPin) {
    throw new Error('PIN sudah diganti. Ganti PIN berikutnya lewat Pengaturan.');
  }
  var pin = validasiPinBaru_(pinBaru);
  simpanPin_(PropertiesService.getScriptProperties(), pin, false);
  CacheService.getScriptCache().put('sesi:' + String(token), JSON.stringify({
    peran: sesi.peran || 'Pemilik', wajibGantiPin: false
  }), SESI_DETIK);
  return { ok: true };
}

/** Ganti PIN dari Pengaturan: PIN lama diverifikasi server-side. */
function gantiPinDariPengaturan(token, pinLama, pinBaru) {
  wajibSesi_(token);
  var props = PropertiesService.getScriptProperties();
  if (!pinCocok_(props, String(pinLama || ''))) {
    throw new Error('PIN lama salah.');
  }
  simpanPin_(props, validasiPinBaru_(pinBaru), false);
  return { ok: true };
}

function logout(token) {
  if (token) CacheService.getScriptCache().remove('sesi:' + String(token));
  return { ok: true };
}

/** Setiap fungsi data memeriksa token dulu, sebelum baca/tulis apa pun. */
function wajibSesi_(token) {
  var sesi = sesiDariToken_(token);
  if (!sesi) throw new Error('Sesi berakhir. Masuk lagi dengan PIN.');
  if (sesi.wajibGantiPin) {
    throw new Error('Ganti PIN awal dulu sebelum membuka data.');
  }
  return sesi;
}

// ---------------------------------------------------------------- baca data

function bacaSheet_(ss, nama) {
  var sheet = ss.getSheetByName(nama);
  if (!sheet || sheet.getLastRow() < 2) return [];
  var nilai = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).getValues();
  return nilai.filter(function (baris) { return String(baris[0]).trim() !== ''; });
}

function barisKeTransaksi_(baris) {
  return {
    id: String(baris[0]),
    tanggal: normalTanggal_(baris[1]),
    jenis: String(baris[2]),
    keterangan: String(baris[3]),
    kategori: String(baris[4]),
    jumlah: Number(baris[5]) || 0
  };
}

/** Tanggal disimpan teks 'yyyy-MM-dd HH:mm' (Asia/Jakarta) agar urut & stabil. */
function normalTanggal_(nilai) {
  if (nilai instanceof Date) {
    return Utilities.formatDate(nilai, ZONA_WAKTU, 'yyyy-MM-dd HH:mm');
  }
  return String(nilai).slice(0, 16);
}

function bacaTransaksi_(ss) {
  return bacaSheet_(ss, SHEET_TRANSAKSI).map(barisKeTransaksi_)
    .sort(function (a, b) { return a.tanggal < b.tanggal ? 1 : -1; });
}

function bacaKategori_(ss) {
  return bacaSheet_(ss, SHEET_KATEGORI).map(function (b) {
    return { id: String(b[0]), nama: String(b[1]), jenis: String(b[2]) };
  });
}

function bacaTarget_(ss) {
  return bacaSheet_(ss, SHEET_TARGET).map(function (b) {
    return {
      id: String(b[0]), nama: String(b[1]),
      terkumpul: Number(b[2]) || 0, target: Number(b[3]) || 0,
      catatan: String(b[4] || '')
    };
  });
}

/**
 * Satu panggilan untuk seluruh layar awal: dashboard, tren 7 hari,
 * transaksi, kategori, target, dan laporan bulan berjalan.
 */
function getDataAwal(token) {
  wajibSesi_(token);
  var ss = getDb_();
  var transaksi = bacaTransaksi_(ss);
  var sekarang = new Date();
  return {
    dashboard: hitungDashboard_(transaksi, sekarang),
    tren7Hari: tren7Hari_(transaksi, sekarang),
    transaksi: transaksi,
    kategori: bacaKategori_(ss),
    target: bacaTarget_(ss),
    laporan: laporanBulanan_(transaksi, kunciBulan_(sekarang)),
    bulanIni: kunciBulan_(sekarang)
  };
}

// ---------------------------------------------------------------- agregat (murni, teruji unit)

function kunciBulan_(tanggal) {
  var t = tanggal instanceof Date ? tanggal : new Date(tanggal);
  var bulan = t.getMonth() + 1;
  return t.getFullYear() + '-' + (bulan < 10 ? '0' : '') + bulan;
}

function kunciHari_(tanggal) {
  var t = tanggal instanceof Date ? tanggal : new Date(tanggal);
  var bulan = t.getMonth() + 1;
  var hari = t.getDate();
  return t.getFullYear() + '-' + (bulan < 10 ? '0' : '') + bulan + '-' +
    (hari < 10 ? '0' : '') + hari;
}

function hitungDashboard_(transaksi, sekarang) {
  var bulanIni = kunciBulan_(sekarang);
  var bulanLaluDate = new Date(sekarang.getFullYear(), sekarang.getMonth() - 1, 1);
  var bulanLalu = kunciBulan_(bulanLaluDate);
  var saldo = 0, masuk = 0, keluar = 0, masukLalu = 0, keluarLalu = 0;
  var keluarTerbesar = { kategori: '', jumlah: 0 };
  var perKategoriKeluar = {};

  transaksi.forEach(function (t) {
    var tanda = t.jenis === 'masuk' ? t.jumlah : -t.jumlah;
    saldo += tanda;
    var bulan = t.tanggal.slice(0, 7);
    if (bulan === bulanIni) {
      if (t.jenis === 'masuk') masuk += t.jumlah;
      else {
        keluar += t.jumlah;
        perKategoriKeluar[t.kategori] = (perKategoriKeluar[t.kategori] || 0) + t.jumlah;
      }
    } else if (bulan === bulanLalu) {
      if (t.jenis === 'masuk') masukLalu += t.jumlah; else keluarLalu += t.jumlah;
    }
  });
  Object.keys(perKategoriKeluar).forEach(function (k) {
    if (perKategoriKeluar[k] > keluarTerbesar.jumlah) {
      keluarTerbesar = { kategori: k, jumlah: perKategoriKeluar[k] };
    }
  });

  return {
    saldo: saldo,
    masukBulanIni: masuk,
    keluarBulanIni: keluar,
    sisaBulanIni: masuk - keluar,
    masukBulanLalu: masukLalu,
    keluarBulanLalu: keluarLalu,
    persenMasuk: persenPerubahan_(masuk, masukLalu),
    persenKeluar: persenPerubahan_(keluar, keluarLalu),
    persenSisa: masuk > 0 ? Math.round((masuk - keluar) / masuk * 100) : 0,
    keluarTerbesar: keluarTerbesar
  };
}

function persenPerubahan_(sekarang, lalu) {
  if (!lalu) return null;
  return Math.round((sekarang - lalu) / lalu * 1000) / 10;
}

var NAMA_HARI = ['Min', 'Sen', 'Sel', 'Rab', 'Kam', 'Jum', 'Sab'];

function tren7Hari_(transaksi, sekarang) {
  var hasil = [];
  for (var i = 6; i >= 0; i--) {
    var tgl = new Date(sekarang.getFullYear(), sekarang.getMonth(), sekarang.getDate() - i);
    hasil.push({ hari: NAMA_HARI[tgl.getDay()], kunci: kunciHari_(tgl), masuk: 0, keluar: 0 });
  }
  var indeks = {};
  hasil.forEach(function (h, i) { indeks[h.kunci] = i; });
  transaksi.forEach(function (t) {
    var i = indeks[t.tanggal.slice(0, 10)];
    if (i === undefined) return;
    if (t.jenis === 'masuk') hasil[i].masuk += t.jumlah;
    else hasil[i].keluar += t.jumlah;
  });
  return hasil;
}

function laporanBulanan_(transaksi, bulan) {
  var masuk = 0, keluar = 0;
  var perKategori = {};
  var jumlahTransaksi = 0;
  transaksi.forEach(function (t) {
    if (t.tanggal.slice(0, 7) !== bulan) return;
    jumlahTransaksi++;
    if (t.jenis === 'masuk') masuk += t.jumlah;
    else {
      keluar += t.jumlah;
      perKategori[t.kategori] = (perKategori[t.kategori] || 0) + t.jumlah;
    }
  });
  var kategoriKeluar = Object.keys(perKategori).map(function (k) {
    return {
      kategori: k, jumlah: perKategori[k],
      persen: keluar > 0 ? Math.round(perKategori[k] / keluar * 100) : 0
    };
  }).sort(function (a, b) { return b.jumlah - a.jumlah; });
  return {
    bulan: bulan, masuk: masuk, keluar: keluar, sisa: masuk - keluar,
    jumlahTransaksi: jumlahTransaksi, kategoriKeluar: kategoriKeluar
  };
}

// ---------------------------------------------------------------- tulis data

function validasiTransaksi_(data) {
  if (!data) throw new Error('Data transaksi kosong.');
  if (data.jenis !== 'masuk' && data.jenis !== 'keluar') {
    throw new Error('Jenis harus uang masuk atau uang keluar.');
  }
  var jumlah = Math.round(Number(data.jumlah));
  if (!jumlah || jumlah <= 0) throw new Error('Jumlah harus lebih dari Rp0.');
  var keterangan = String(data.keterangan || '').trim();
  if (!keterangan) throw new Error('Keterangan wajib diisi.');
  var kategori = String(data.kategori || '').trim();
  if (!kategori) throw new Error('Kategori wajib dipilih.');
  return { jenis: data.jenis, jumlah: jumlah, keterangan: keterangan, kategori: kategori };
}

function idBaru_(awalan) {
  return awalan + '-' + Utilities.formatDate(new Date(), ZONA_WAKTU, 'yyyyMMdd-HHmmss') +
    '-' + Math.floor(Math.random() * 900 + 100);
}

function sekarangTeks_() {
  return Utilities.formatDate(new Date(), ZONA_WAKTU, 'yyyy-MM-dd HH:mm');
}

function denganKunci_(fn) {
  var kunci = LockService.getScriptLock();
  kunci.waitLock(10000);
  try { return fn(); } finally { kunci.releaseLock(); }
}

function tambahTransaksi(token, data) {
  wajibSesi_(token);
  var bersih = validasiTransaksi_(data);
  return denganKunci_(function () {
    var ss = getDb_();
    var id = idBaru_('TRX');
    ss.getSheetByName(SHEET_TRANSAKSI).appendRow(
      [id, sekarangTeks_(), bersih.jenis, bersih.keterangan, bersih.kategori, bersih.jumlah]);
    return { ok: true, id: id };
  });
}

function cariBaris_(sheet, id) {
  var nilai = sheet.getDataRange().getValues();
  for (var i = 1; i < nilai.length; i++) {
    if (String(nilai[i][0]) === String(id)) return i + 1;
  }
  return -1;
}

function ubahTransaksi(token, id, data) {
  wajibSesi_(token);
  var bersih = validasiTransaksi_(data);
  return denganKunci_(function () {
    var sheet = getDb_().getSheetByName(SHEET_TRANSAKSI);
    var baris = cariBaris_(sheet, id);
    if (baris < 0) throw new Error('Transaksi tidak ditemukan. Muat ulang halaman.');
    sheet.getRange(baris, 3, 1, 4)
      .setValues([[bersih.jenis, bersih.keterangan, bersih.kategori, bersih.jumlah]]);
    return { ok: true, id: id };
  });
}

function hapusTransaksi(token, id) {
  wajibSesi_(token);
  return denganKunci_(function () {
    var sheet = getDb_().getSheetByName(SHEET_TRANSAKSI);
    var baris = cariBaris_(sheet, id);
    if (baris < 0) throw new Error('Transaksi tidak ditemukan. Muat ulang halaman.');
    sheet.deleteRow(baris);
    return { ok: true, id: id };
  });
}

function tambahTarget(token, data) {
  wajibSesi_(token);
  var nama = String((data || {}).nama || '').trim();
  var target = Math.round(Number((data || {}).target));
  if (!nama) throw new Error('Nama target wajib diisi.');
  if (!target || target <= 0) throw new Error('Nominal target harus lebih dari Rp0.');
  return denganKunci_(function () {
    var id = idBaru_('TGT');
    getDb_().getSheetByName(SHEET_TARGET).appendRow([id, nama, 0, target, '']);
    return { ok: true, id: id };
  });
}

function isiTarget(token, id, jumlah) {
  wajibSesi_(token);
  var nominal = Math.round(Number(jumlah));
  if (!nominal || nominal <= 0) throw new Error('Jumlah isi harus lebih dari Rp0.');
  return denganKunci_(function () {
    var sheet = getDb_().getSheetByName(SHEET_TARGET);
    var baris = cariBaris_(sheet, id);
    if (baris < 0) throw new Error('Target tidak ditemukan. Muat ulang halaman.');
    var terkumpul = Number(sheet.getRange(baris, 3).getValue()) || 0;
    sheet.getRange(baris, 3).setValue(terkumpul + nominal);
    return { ok: true, terkumpul: terkumpul + nominal };
  });
}

// ---------------------------------------------------------------- ekspor

function csvAman_(nilai) {
  var teks = String(nilai === null || nilai === undefined ? '' : nilai);
  if (/[",\n]/.test(teks)) teks = '"' + teks.replace(/"/g, '""') + '"';
  return teks;
}

/** Mengembalikan isi CSV; Index.html yang mengunduhnya sebagai berkas. */
function eksporCsv(token, bulan) {
  wajibSesi_(token);
  var transaksi = bacaTransaksi_(getDb_()).filter(function (t) {
    return !bulan || t.tanggal.slice(0, 7) === bulan;
  }).reverse();
  var baris = [HEADER_TRANSAKSI.join(',')];
  transaksi.forEach(function (t) {
    baris.push([t.id, t.tanggal, t.jenis, t.keterangan, t.kategori, t.jumlah]
      .map(csvAman_).join(','));
  });
  return {
    nama: 'duitku-transaksi-' + (bulan || 'semua') + '.csv',
    isi: baris.join('\n')
  };
}
