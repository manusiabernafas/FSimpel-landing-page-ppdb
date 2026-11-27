/**
 * Backend Google Apps Script (Code.gs)
 * Landing Page PPDB (Penerimaan Peserta Didik Baru) + Formulir Pendaftaran + Cek Status & Panel Panitia
 * Otomatis membuat Google Spreadsheet database saat pertama kali dijalankan.
 */

const SHEET_NAME = 'Pendaftar_PPDB';
const ADMIN_PIN = '2026'; // PIN default untuk membuka tab Panel Panitia

function doGet(e) {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('PPDB Online 2026/2027 — Sekolah Unggulan Nusantara')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=5');
}

/**
 * Mengambil atau membuat otomatis Google Spreadsheet untuk database PPDB
 */
function getSheet_() {
  const props = PropertiesService.getScriptProperties();
  let ssId = props.getProperty('PPDB_SS_ID');
  let ss = null;

  if (ssId) {
    try {
      ss = SpreadsheetApp.openById(ssId);
    } catch (e) {
      ss = null;
    }
  }

  if (!ss) {
    ss = SpreadsheetApp.getActiveSpreadsheet();
  }

  if (!ss) {
    ss = SpreadsheetApp.create('Database_PPDB_2026_2027');
    props.setProperty('PPDB_SS_ID', ss.getId());
  }

  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.appendRow([
      'No_Registrasi', 'Waktu_Daftar', 'Nama_Lengkap', 'NISN',
      'Jenis_Kelamin', 'Tempat_Tgl_Lahir', 'Asal_Sekolah',
      'Jalur_Daftar', 'Jurusan_Pilihan', 'Nama_Ortu',
      'No_WA', 'Alamat', 'Status_Seleksi'
    ]);
    sheet.getRange('A1:M1').setFontWeight('bold').setBackground('#D1FAE5');

    // Data contoh awal agar fitur Cek Status & Panel Panitia langsung bisa diuji
    const sampleRows = [
      [
        'PPDB-2026-1001', '2026-11-28 08:15', 'Ahmad Fauzan Al-Ghifari', '0081234567',
        'Laki-laki', 'Jombang, 14 Mei 2011', 'MTs Negeri 1 Jombang',
        'Jalur Prestasi', 'IPA / Sains Terpadu', 'H. Abdul Rahman',
        '081234567890', 'Jl. Merdeka No. 12, Jombang', 'Diterima'
      ],
      [
        'PPDB-2026-1002', '2026-11-28 09:30', 'Nabila Putri Azzahra', '0087654321',
        'Perempuan', 'Mojokerto, 22 Agustus 2011', 'SMP Islam Terpadu Al-Hikmah',
        'Jalur Reguler', 'IPS / Sosial Humaniora', 'Siti Aminah',
        '085678901234', 'Perum Griya Indah Blok B-4, Mojokerto', 'Menunggu Verifikasi'
      ]
    ];
    sheet.getRange(2, 1, sampleRows.length, 13).setValues(sampleRows);
  }

  return sheet;
}

/**
 * CREATE: Mendaftarkan calon peserta didik baru
 */
function daftarPPDB(form) {
  try {
    const sheet = getSheet_();
    const lastRow = sheet.getLastRow();

    // Cek duplikasi NISN agar tidak mendaftar ganda
    if (lastRow >= 2 && form.nisn) {
      const existingNisn = sheet.getRange(2, 4, lastRow - 1, 1).getValues();
      for (let i = 0; i < existingNisn.length; i++) {
        if (String(existingNisn[i][0]).trim() === String(form.nisn).trim()) {
          return {
            status: 'duplicate',
            message: 'NISN ' + form.nisn + ' sudah terdaftar sebelumnya. Silakan cek pada menu Cek Status.'
          };
        }
      }
    }

    const noReg = 'PPDB-2026-' + Math.floor(1000 + Math.random() * 9000);
    const waktu = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd HH:mm');
    const ttl = form.tempatLahir.trim() + ', ' + form.tanggalLahir;

    const row = [
      noReg,
      waktu,
      form.nama.trim(),
      String(form.nisn).trim(),
      form.jenisKelamin,
      ttl,
      form.asalSekolah.trim(),
      form.jalur,
      form.jurusan,
      form.namaOrtu.trim(),
      String(form.noWa).trim(),
      form.alamat.trim(),
      'Menunggu Verifikasi'
    ];

    sheet.appendRow(row);

    return {
      status: 'ok',
      message: 'Pendaftaran PPDB berhasil dikirim!',
      record: {
        noReg: noReg,
        waktu: waktu,
        nama: form.nama.trim(),
        nisn: String(form.nisn).trim(),
        asalSekolah: form.asalSekolah.trim(),
        jalur: form.jalur,
        jurusan: form.jurusan,
        statusSeleksi: 'Menunggu Verifikasi'
      }
    };
  } catch (err) {
    return {
      status: 'error',
      message: 'Terjadi kesalahan server: ' + err.toString()
    };
  }
}

/**
 * READ (Public): Cek status pendaftaran berdasarkan No. Registrasi atau NISN
 */
function cekStatusPPDB(keyword) {
  const q = String(keyword || '').trim().toLowerCase();
  if (!q) return { status: 'error', message: 'Masukkan Nomor Registrasi atau NISN terlebih dahulu.' };

  const sheet = getSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return { status: 'not_found', message: 'Data pendaftaran belum tersedia.' };

  const rows = sheet.getRange(2, 1, lastRow - 1, 13).getValues();
  for (let i = 0; i < rows.length; i++) {
    const noReg = String(rows[i][0]).trim().toLowerCase();
    const nisn = String(rows[i][3]).trim().toLowerCase();
    if (noReg === q || nisn === q) {
      return {
        status: 'ok',
        data: {
          noReg: String(rows[i][0]),
          waktu: String(rows[i][1]),
          nama: String(rows[i][2]),
          nisn: String(rows[i][3]),
          asalSekolah: String(rows[i][6]),
          jalur: String(rows[i][7]),
          jurusan: String(rows[i][8]),
          statusSeleksi: String(rows[i][12])
        }
      };
    }
  }

  return {
    status: 'not_found',
    message: 'Data dengan Nomor Registrasi / NISN "' + keyword + '" tidak ditemukan.'
  };
}

/**
 * READ (Admin Panitia): Mengambil seluruh data pendaftar setelah verifikasi PIN
 */
function getSemuaPendaftar(pin) {
  if (String(pin) !== ADMIN_PIN) {
    return { status: 'unauthorized', message: 'PIN Panitia tidak valid.' };
  }

  const sheet = getSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return { status: 'ok', data: [] };

  const rows = sheet.getRange(2, 1, lastRow - 1, 13).getValues();
  const list = rows
    .filter(r => r[0] !== '')
    .map(r => ({
      noReg: String(r[0]),
      waktu: String(r[1]),
      nama: String(r[2]),
      nisn: String(r[3]),
      jenisKelamin: String(r[4]),
      ttl: String(r[5]),
      asalSekolah: String(r[6]),
      jalur: String(r[7]),
      jurusan: String(r[8]),
      namaOrtu: String(r[9]),
      noWa: String(r[10]),
      alamat: String(r[11]),
      statusSeleksi: String(r[12])
    }))
    .reverse(); // Terbaru di atas

  return { status: 'ok', data: list };
}

/**
 * UPDATE (Admin Panitia): Mengubah status seleksi pendaftar
 */
function updateStatusPendaftar(pin, noReg, statusBaru) {
  if (String(pin) !== ADMIN_PIN) {
    return { status: 'unauthorized', message: 'PIN Panitia tidak valid.' };
  }

  const sheet = getSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return { status: 'error', message: 'Data kosong.' };

  const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === String(noReg)) {
      sheet.getRange(i + 2, 13).setValue(statusBaru);
      return getSemuaPendaftar(pin);
    }
  }
  return { status: 'error', message: 'Nomor registrasi tidak ditemukan.' };
}

/**
 * DELETE (Admin Panitia): Menghapus data pendaftar
 */
function hapusPendaftar(pin, noReg) {
  if (String(pin) !== ADMIN_PIN) {
    return { status: 'unauthorized', message: 'PIN Panitia tidak valid.' };
  }

  const sheet = getSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return { status: 'error', message: 'Data kosong.' };

  const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === String(noReg)) {
      sheet.deleteRow(i + 2);
      return getSemuaPendaftar(pin);
    }
  }
  return { status: 'error', message: 'Nomor registrasi tidak ditemukan.' };
}
