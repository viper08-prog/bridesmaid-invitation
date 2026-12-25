const SHEET_NAME = 'RSVP';
const SHEET_HEADERS = [
  'Timestamp',
  'Nama',
  'Kehadiran',
  'Ukuran',
  'Detail Ukuran',
  'Ucapan & Doa'
];

const ALLOWED_ATTENDANCE = [
  'Hadir — Siap jadi Bridesmaid Lailan! 💍',
  'Maaf belum bisa hadir, doa terbaik untuk Lailan & Arif 🤍'
];

const SIZE_DETAILS = {
  S: 'Ukuran S: panjang atasan 75 cm, lebar dada 88 cm',
  M: 'Ukuran M: panjang atasan 75 cm, lebar dada 94 cm',
  L: 'Ukuran L: panjang atasan 75 cm, lebar dada 100 cm',
  XL: 'Ukuran XL: panjang atasan 75 cm, lebar dada 106 cm',
  XXL: 'Ukuran XXL: panjang atasan 75 cm, lebar dada 112 cm',
  XXXL: 'Ukuran XXXL: panjang atasan 75 cm, lebar dada 118 cm',
  Custom: 'Ukuran Custom: detail ukuran akan dikonfirmasi langsung'
};

function setupSpreadsheet() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  if (!spreadsheet) {
    throw new Error('Apps Script harus terhubung ke spreadsheet RSVP.');
  }

  let sheet = spreadsheet.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = spreadsheet.insertSheet(SHEET_NAME);
  }

  if (sheet.getLastRow() === 0) {
    sheet.appendRow(SHEET_HEADERS);
    sheet.getRange(1, 1, 1, SHEET_HEADERS.length).setFontWeight('bold');
    sheet.setFrozenRows(1);
    sheet.autoResizeColumns(1, SHEET_HEADERS.length);
  }

  return sheet;
}

function doGet() {
  return jsonResponse({
    status: 'success',
    message: 'RSVP endpoint aktif.'
  });
}

function doPost(event) {
  try {
    if (!event || !event.postData || !event.postData.contents) {
      throw new Error('Data RSVP tidak ditemukan.');
    }

    const payload = JSON.parse(event.postData.contents);
    if (!payload || typeof payload !== 'object' || Array.isArray(payload)) {
      throw new Error('Format data RSVP tidak valid.');
    }

    const name = String(payload.name || '').trim();
    const attendance = String(payload.attendance || '').trim();
    const size = String(payload.size || '').trim();
    const wish = String(payload.wish || '').trim();

    if (!name) {
      throw new Error('Nama lengkap wajib diisi.');
    }
    if (name.length > 120) {
      throw new Error('Nama lengkap maksimal 120 karakter.');
    }
    if (ALLOWED_ATTENDANCE.indexOf(attendance) === -1) {
      throw new Error('Pilihan kehadiran tidak valid.');
    }
    if (!Object.prototype.hasOwnProperty.call(SIZE_DETAILS, size)) {
      throw new Error('Pilihan ukuran busana tidak valid.');
    }
    if (wish.length > 1000) {
      throw new Error('Ucapan maksimal 1000 karakter.');
    }

    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      const sheet = setupSpreadsheet();
      sheet.appendRow([
        new Date(),
        safeText(name),
        safeText(attendance),
        size,
        SIZE_DETAILS[size],
        safeText(wish)
      ]);
    } finally {
      lock.releaseLock();
    }

    return jsonResponse({ status: 'success', message: 'Konfirmasi RSVP berhasil disimpan.' });
  } catch (error) {
    console.error('Gagal menyimpan RSVP:', error);
    return jsonResponse({
      status: 'error',
      message: error && error.message ? error.message : String(error)
    });
  }
}

function safeText(value) {
  const text = String(value || '').trim();
  return /^[=+\-@]/.test(text) ? `'${text}` : text;
}

function jsonResponse(payload) {
  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}
