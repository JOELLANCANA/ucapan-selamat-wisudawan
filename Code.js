/**
 * Google Apps Script untuk Menerima Data Ucapan Selamat & Menyimpannya ke Google Spreadsheet
 * 
 * Cara Penggunaan:
 * 1. Buka Google Sheets baru (sheets.new)
 * 2. Beri nama Sheet pertama menjadi "Ucapan" (atau sesuaikan variabel SHEET_NAME di bawah)
 * 3. Header akan dibuat otomatis dengan kolom Timestamp, Nama Lengkap, Hubungan, Nama Wisudawan, dan Ucapan
 * 4. Klik menu Ekstensi (Extensions) > Apps Script
 * 5. Hapus kode default dan paste seluruh kode ini ke file Code.gs
 * 6. Klik Deploy > New Deployment > pilih jenis "Web app"
 * 7. Execute as: "Me" (Email Anda) | Who has access: "Anyone" (Siapa saja)
 * 8. Salin Web App URL yang dihasilkan dan masukkan ke dalam file index.html
 */

const SHEET_NAME = 'Ucapan';
// Ganti password admin di bawah ini sesuai keinginan Anda
const ADMIN_PASSWORD = '1122';

const SHEET_HEADERS = ['Timestamp', 'Nama Lengkap', 'Hubungan', 'Nama Wisudawan', 'Ucapan'];

function ensureSheetSchema(sheet) {
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, SHEET_HEADERS.length).setValues([SHEET_HEADERS]);
    sheet.getRange('A1:E1').setFontWeight('bold');
    return;
  }

  const headerWidth = Math.max(sheet.getLastColumn(), 3);
  const headers = sheet.getRange(1, 1, 1, headerWidth).getDisplayValues()[0]
    .map(value => value.trim());
  const isLegacySchema = headers[0] === 'Timestamp'
    && headers[1] === 'Nama'
    && headers[2] === 'Ucapan'
    && headers.slice(3).every(value => !value);

  if (isLegacySchema) {
    sheet.insertColumnsAfter(2, 2);
    sheet.getRange(1, 1, 1, SHEET_HEADERS.length).setValues([SHEET_HEADERS]);
    sheet.getRange('A1:E1').setFontWeight('bold');
    return;
  }

  const hasCurrentSchema = SHEET_HEADERS.every((header, index) => headers[index] === header);
  if (!hasCurrentSchema) {
    throw new Error('Header spreadsheet tidak sesuai. Gunakan kolom: ' + SHEET_HEADERS.join(', '));
  }
}

/**
 * Fungsi untuk menangani HTTP POST request dari form HTML (Vercel)
 * Mendukung aksi: kirim ucapan baru, login admin, dan hapus ucapan
 */
function doPost(e) {
  // Mengunci script sementara agar tidak terjadi tabrakan data jika banyak yang mengirim bersamaan
  const lock = LockService.getScriptLock();
  lock.tryLock(10000);

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName(SHEET_NAME);

    // Jika sheet belum ada, otomatis buat sheet baru beserta headernya
    if (!sheet) {
      sheet = ss.insertSheet(SHEET_NAME);
    }
    ensureSheetSchema(sheet);

    // Parsing data yang dikirim (mendukung JSON maupun FormData)
    let action = 'create';
    let nama = '';
    let hubungan = '';
    let namaWisudawan = '';
    let ucapan = '';
    let password = '';
    let rowIndex = 0;

    if (e.postData && e.postData.contents) {
      try {
        const jsonData = JSON.parse(e.postData.contents);
        action = jsonData.action || 'create';
        nama = jsonData.nama || '';
        hubungan = jsonData.hubungan || '';
        namaWisudawan = jsonData.namaWisudawan || '';
        ucapan = jsonData.ucapan || '';
        password = jsonData.password || '';
        rowIndex = parseInt(jsonData.rowIndex, 10) || 0;
      } catch (err) {
        // Fallback jika dikirim sebagai parameter form standar
        action = e.parameter.action || 'create';
        nama = e.parameter.nama || '';
        hubungan = e.parameter.hubungan || '';
        namaWisudawan = e.parameter.namaWisudawan || '';
        ucapan = e.parameter.ucapan || '';
        password = e.parameter.password || '';
        rowIndex = parseInt(e.parameter.rowIndex, 10) || 0;
      }
    } else if (e.parameter) {
      action = e.parameter.action || 'create';
      nama = e.parameter.nama || '';
      hubungan = e.parameter.hubungan || '';
      namaWisudawan = e.parameter.namaWisudawan || '';
      ucapan = e.parameter.ucapan || '';
      password = e.parameter.password || '';
      rowIndex = parseInt(e.parameter.rowIndex, 10) || 0;
    }

    // --- AKSI 1: VERIFIKASI LOGIN ADMIN ---
    if (action === 'login') {
      if (password === ADMIN_PASSWORD) {
        return createJsonResponse({
          status: 'success',
          message: 'Login admin berhasil!'
        });
      } else {
        return createJsonResponse({
          status: 'error',
          message: 'Password admin salah!'
        });
      }
    }

    // --- AKSI 2: HAPUS UCAPAN (KHUSUS ADMIN) ---
    if (action === 'delete') {
      if (password !== ADMIN_PASSWORD) {
        return createJsonResponse({
          status: 'error',
          message: 'Akses ditolak: Password admin tidak valid.'
        });
      }
      if (rowIndex >= 2 && rowIndex <= sheet.getLastRow()) {
        sheet.deleteRow(rowIndex);
        return createJsonResponse({
          status: 'success',
          message: 'Ucapan berhasil dihapus dari Spreadsheet.'
        });
      } else {
        return createJsonResponse({
          status: 'error',
          message: 'Baris data tidak ditemukan.'
        });
      }
    }

    // --- AKSI 3: TAMBAH UCAPAN BARU ---
    // Validasi input sederhana di sisi server
    if (!nama.trim() || !hubungan.trim() || !namaWisudawan.trim() || !ucapan.trim()) {
      return createJsonResponse({
        status: 'error',
        message: 'Nama, hubungan, nama wisudawan, dan ucapan wajib diisi.'
      });
    }

    // Format waktu lokal Indonesia (WIB)
    const timestamp = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'dd/MM/yyyy HH:mm:ss');

    // Simpan data ke baris baru paling bawah
    sheet.appendRow([timestamp, nama.trim(), hubungan.trim(), namaWisudawan.trim(), ucapan.trim()]);

    return createJsonResponse({
      status: 'success',
      message: 'Ucapan berhasil disimpan!',
      data: {
        timestamp: timestamp,
        nama: nama.trim(),
        hubungan: hubungan.trim(),
        namaWisudawan: namaWisudawan.trim(),
        ucapan: ucapan.trim()
      }
    });

  } catch (error) {
    return createJsonResponse({
      status: 'error',
      message: 'Terjadi kesalahan server: ' + error.toString()
    });
  } finally {
    lock.releaseLock();
  }
}

/**
 * Fungsi untuk menangani HTTP GET request (Mengambil daftar ucapan untuk ditampilkan di web)
 */
function doGet(e) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(SHEET_NAME);

    if (!sheet) {
      return createJsonResponse({
        status: 'success',
        data: []
      });
    }

    ensureSheetSchema(sheet);
    const lastRow = sheet.getLastRow();
    // Jika hanya ada header atau kosong
    if (lastRow <= 1) {
      return createJsonResponse({
        status: 'success',
        data: []
      });
    }

    // Ambil semua data mulai baris ke-2 hingga terakhir
    const range = sheet.getRange(2, 1, lastRow - 1, SHEET_HEADERS.length);
    const values = range.getValues();

    // Ubah array 2D menjadi array of objects beserta nomor baris asli di Spreadsheet, lalu balik urutannya
    const ucapanList = values
      .map((row, idx) => ({
        rowIndex: idx + 2, // Baris asli di Spreadsheet (mulai dari baris 2)
        timestamp: row[0] instanceof Date
          ? Utilities.formatDate(row[0], 'Asia/Jakarta', 'dd MMM yyyy, HH:mm')
          : String(row[0]),
        nama: String(row[1] || ''),
        hubungan: String(row[2] || ''),
        namaWisudawan: String(row[3] || ''),
        ucapan: String(row[4] || '')
      }))
      .filter(item => item.nama && item.ucapan)
      .reverse();

    return createJsonResponse({
      status: 'success',
      data: ucapanList
    });

  } catch (error) {
    return createJsonResponse({
      status: 'error',
      message: 'Gagal memuat data: ' + error.toString()
    });
  }
}

/**
 * Helper untuk mengembalikan response berformat JSON
 */
function createJsonResponse(payload) {
  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}