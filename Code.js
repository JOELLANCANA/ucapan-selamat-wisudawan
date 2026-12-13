/**
 * Google Apps Script untuk Menerima Data Ucapan Selamat & Menyimpannya ke Google Spreadsheet
 * 
 * Cara Penggunaan:
 * 1. Buka Google Sheets baru (sheets.new)
 * 2. Beri nama Sheet pertama menjadi "Ucapan" (atau sesuaikan variabel SHEET_NAME di bawah)
 * 3. Header sheet "Ucapan" dibuat otomatis; sheet "Pengaturan" dibuat untuk nama kampus dan banner
 * 4. Klik menu Ekstensi (Extensions) > Apps Script
 * 5. Hapus kode default dan paste seluruh kode ini ke file Code.gs
 * 6. Klik Deploy > New Deployment > pilih jenis "Web app"
 * 7. Execute as: "Me" (Email Anda) | Who has access: "Anyone" (Siapa saja)
 * 8. Upload banner memerlukan izin Google Drive; file banner akan dibagikan dengan akses siapa saja yang memiliki link
 * 9. Salin Web App URL yang dihasilkan dan masukkan ke dalam file index.html
 */

const SHEET_NAME = 'Ucapan';
const SETTINGS_SHEET_NAME = 'Pengaturan';
const CAMPUS_NAME_HEADER = 'Nama Kampus';
const BANNER_IDS_HEADER = 'Banner IDs';
const BANNER_FOLDER_NAME = 'Banner Ucapan Wisuda';
const MAX_BANNER_BYTES = 5 * 1024 * 1024;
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

function getCampusName() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SETTINGS_SHEET_NAME);
  if (!sheet || sheet.getLastRow() === 0) {
    return '';
  }

  if (sheet.getRange('A1').getDisplayValue().trim() !== CAMPUS_NAME_HEADER) {
    throw new Error('Header sheet Pengaturan tidak sesuai. Gunakan kolom: ' + CAMPUS_NAME_HEADER);
  }

  return String(sheet.getRange('B1').getDisplayValue() || '').trim();
}

function saveCampusName(campusName) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SETTINGS_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SETTINGS_SHEET_NAME);
  }

  if (sheet.getLastRow() === 0) {
    sheet.getRange('A1:B1').setValues([[CAMPUS_NAME_HEADER, campusName]]);
    sheet.getRange('A1').setFontWeight('bold');
  } else {
    if (sheet.getRange('A1').getDisplayValue().trim() !== CAMPUS_NAME_HEADER) {
      throw new Error('Header sheet Pengaturan tidak sesuai. Gunakan kolom: ' + CAMPUS_NAME_HEADER);
    }
    sheet.getRange('B1').setValue(campusName);
  }

  return campusName;
}

function getBannerIds() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SETTINGS_SHEET_NAME);
  if (!sheet || sheet.getLastRow() < 3) {
    return [];
  }

  const header = sheet.getRange('A3').getDisplayValue().trim();
  const storedIds = sheet.getRange('B3').getDisplayValue().trim();
  if (!header && !storedIds) {
    return [];
  }
  if (header !== BANNER_IDS_HEADER) {
    throw new Error('Header banner pada sheet Pengaturan tidak sesuai.');
  }
  if (!storedIds) {
    return [];
  }

  let bannerIds;
  try {
    bannerIds = JSON.parse(storedIds);
  } catch (error) {
    throw new Error('Data banner pada sheet Pengaturan tidak valid.');
  }
  if (!Array.isArray(bannerIds) || !bannerIds.every(id => typeof id === 'string' && id)) {
    throw new Error('Daftar banner pada sheet Pengaturan tidak valid.');
  }

  return bannerIds;
}

function saveBannerIds(bannerIds) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SETTINGS_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SETTINGS_SHEET_NAME);
  }

  if (sheet.getLastRow() === 0) {
    sheet.getRange('A1:B1').setValues([[CAMPUS_NAME_HEADER, '']]);
    sheet.getRange('A1').setFontWeight('bold');
  } else if (sheet.getRange('A1').getDisplayValue().trim() !== CAMPUS_NAME_HEADER) {
    throw new Error('Header sheet Pengaturan tidak sesuai. Gunakan kolom: ' + CAMPUS_NAME_HEADER);
  }

  const bannerHeader = sheet.getRange('A3').getDisplayValue().trim();
  const bannerValue = sheet.getRange('B3').getDisplayValue().trim();
  if ((bannerHeader && bannerHeader !== BANNER_IDS_HEADER) || (!bannerHeader && bannerValue)) {
    throw new Error('Header banner pada sheet Pengaturan tidak sesuai.');
  }

  sheet.getRange('A3:B3').setValues([[BANNER_IDS_HEADER, JSON.stringify(bannerIds)]]);
  sheet.getRange('A3').setFontWeight('bold');
}

function getPublicBanners(bannerIds) {
  return bannerIds.map(id => {
    const encodedId = encodeURIComponent(id);
    const resourceKey = DriveApp.getFileById(id).getResourceKey() || '';
    const resourceKeyQuery = resourceKey
      ? '&resourcekey=' + encodeURIComponent(resourceKey)
      : '';

    return {
      id: id,
      resourceKey: resourceKey,
      url: 'https://drive.google.com/thumbnail?id=' + encodedId + '&sz=w1600' + resourceKeyQuery,
      fallbackUrl: 'https://drive.google.com/uc?export=view&id=' + encodedId + resourceKeyQuery
    };
  });
}

function getBannerFolder() {
  const folders = DriveApp.getFoldersByName(BANNER_FOLDER_NAME);
  return folders.hasNext() ? folders.next() : DriveApp.createFolder(BANNER_FOLDER_NAME);
}

/**
 * Fungsi untuk menangani HTTP POST request dari form HTML (Vercel)
 * Mendukung aksi: kirim ucapan, login admin, pengaturan kampus/banner, dan hapus data
 */
function doPost(e) {
  // Mengunci script sementara agar tidak terjadi tabrakan data jika banyak yang mengirim bersamaan
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {
    return createJsonResponse({
      status: 'error',
      message: 'Server sedang sibuk. Silakan coba lagi.'
    });
  }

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
    let campusName = '';
    let imageBase64 = '';
    let bannerId = '';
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
        campusName = jsonData.campusName || '';
        imageBase64 = jsonData.imageBase64 || '';
        bannerId = jsonData.bannerId || '';
        password = jsonData.password || '';
        rowIndex = parseInt(jsonData.rowIndex, 10) || 0;
      } catch (err) {
        // Fallback jika dikirim sebagai parameter form standar
        action = e.parameter.action || 'create';
        nama = e.parameter.nama || '';
        hubungan = e.parameter.hubungan || '';
        namaWisudawan = e.parameter.namaWisudawan || '';
        ucapan = e.parameter.ucapan || '';
        campusName = e.parameter.campusName || '';
        imageBase64 = e.parameter.imageBase64 || '';
        bannerId = e.parameter.bannerId || '';
        password = e.parameter.password || '';
        rowIndex = parseInt(e.parameter.rowIndex, 10) || 0;
      }
    } else if (e.parameter) {
      action = e.parameter.action || 'create';
      nama = e.parameter.nama || '';
      hubungan = e.parameter.hubungan || '';
      namaWisudawan = e.parameter.namaWisudawan || '';
      ucapan = e.parameter.ucapan || '';
      campusName = e.parameter.campusName || '';
      imageBase64 = e.parameter.imageBase64 || '';
      bannerId = e.parameter.bannerId || '';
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

    // --- AKSI 2: SIMPAN NAMA KAMPUS (KHUSUS ADMIN) ---
    if (action === 'saveSettings') {
      if (password !== ADMIN_PASSWORD) {
        return createJsonResponse({
          status: 'error',
          message: 'Akses ditolak: Password admin tidak valid.'
        });
      }

      campusName = String(campusName).trim();
      if (campusName.length > 100) {
        return createJsonResponse({
          status: 'error',
          message: 'Nama kampus maksimal 100 karakter.'
        });
      }

      saveCampusName(campusName);
      return createJsonResponse({
        status: 'success',
        message: 'Nama kampus berhasil disimpan.',
        data: { campusName: campusName }
      });
    }

    // --- AKSI 3: UPLOAD BANNER (KHUSUS ADMIN) ---
    if (action === 'uploadBanner') {
      if (password !== ADMIN_PASSWORD) {
        return createJsonResponse({
          status: 'error',
          message: 'Akses ditolak: Password admin tidak valid.'
        });
      }
      if (typeof imageBase64 !== 'string'
        || !/^[A-Za-z0-9+/]+={0,2}$/.test(imageBase64)
        || imageBase64.length % 4 !== 0
        || imageBase64.length > Math.ceil(MAX_BANNER_BYTES / 3) * 4) {
        return createJsonResponse({
          status: 'error',
          message: 'File JPG tidak valid atau melebihi batas 5 MB.'
        });
      }

      const imageBytes = Utilities.base64Decode(imageBase64);
      const isJpeg = imageBytes.length >= 3
        && (imageBytes[0] & 0xFF) === 0xFF
        && (imageBytes[1] & 0xFF) === 0xD8
        && (imageBytes[2] & 0xFF) === 0xFF;
      if (!isJpeg || imageBytes.length > MAX_BANNER_BYTES) {
        return createJsonResponse({
          status: 'error',
          message: 'File harus berupa gambar JPG berukuran maksimal 5 MB.'
        });
      }

      const bannerIds = getBannerIds();
      const fileName = 'banner-' + new Date().getTime() + '-' + Math.floor(Math.random() * 1000000) + '.jpg';
      const bannerFile = getBannerFolder().createFile(
        Utilities.newBlob(imageBytes, 'image/jpeg', fileName)
      );
      try {
        bannerFile.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
        bannerIds.push(bannerFile.getId());
        saveBannerIds(bannerIds);
      } catch (error) {
        bannerFile.setTrashed(true);
        throw error;
      }

      return createJsonResponse({
        status: 'success',
        message: 'Banner berhasil diunggah.',
        data: { banners: getPublicBanners(bannerIds) }
      });
    }

    // --- AKSI 4: HAPUS BANNER (KHUSUS ADMIN) ---
    if (action === 'deleteBanner') {
      if (password !== ADMIN_PASSWORD) {
        return createJsonResponse({
          status: 'error',
          message: 'Akses ditolak: Password admin tidak valid.'
        });
      }

      bannerId = String(bannerId);
      const bannerIds = getBannerIds();
      const bannerIndex = bannerIds.indexOf(bannerId);
      if (bannerIndex < 0) {
        return createJsonResponse({
          status: 'error',
          message: 'Banner tidak ditemukan.'
        });
      }

      DriveApp.getFileById(bannerId).setTrashed(true);
      bannerIds.splice(bannerIndex, 1);
      saveBannerIds(bannerIds);
      return createJsonResponse({
        status: 'success',
        message: 'Banner berhasil dihapus.',
        data: { banners: getPublicBanners(bannerIds) }
      });
    }

    // --- AKSI 5: HAPUS UCAPAN (KHUSUS ADMIN) ---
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

    // --- AKSI 6: TAMBAH UCAPAN BARU ---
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
 * Fungsi untuk mengambil ucapan, nama kampus, dan daftar banner untuk ditampilkan di web
 */
function doGet(e) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(SHEET_NAME);
    const campusName = getCampusName();
    const banners = getPublicBanners(getBannerIds());

    if (!sheet) {
      return createJsonResponse({
        status: 'success',
        data: [],
        settings: { campusName: campusName, banners: banners }
      });
    }

    ensureSheetSchema(sheet);
    const lastRow = sheet.getLastRow();
    // Jika hanya ada header atau kosong
    if (lastRow <= 1) {
      return createJsonResponse({
        status: 'success',
        data: [],
        settings: { campusName: campusName, banners: banners }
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
      data: ucapanList,
      settings: { campusName: campusName, banners: banners }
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