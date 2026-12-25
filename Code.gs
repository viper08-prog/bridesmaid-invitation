const SHEET_NAME = 'RSVP';

function setupSpreadsheet() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = spreadsheet.getSheetByName(SHEET_NAME);

  if (!sheet) {
    sheet = spreadsheet.insertSheet(SHEET_NAME);
  }

  const headers = [
    'Timestamp',
    'Nama',
    'Kehadiran',
    'Ukuran',
    'Detail Ukuran',
    'Ucapan & Doa'
  ];

  if (sheet.getLastRow() === 0) {
    sheet.appendRow(headers);
  }

  sheet.setFrozenRows(1);
  sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
  sheet.autoResizeColumns(1, headers.length);
}

function doPost(event) {
  try {
    setupSpreadsheet();

    const payload = JSON.parse(event.postData.contents);
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
    const timestamp = payload.timestamp
      ? new Date(payload.timestamp)
      : new Date();

    sheet.appendRow([
      timestamp,
      payload.name || '',
      payload.attendance || '',
      payload.size || '',
      payload.sizeDetail || '',
      payload.wish || ''
    ]);

    return ContentService
      .createTextOutput(JSON.stringify({ status: 'success' }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (error) {
    return ContentService
      .createTextOutput(JSON.stringify({
        status: 'error',
        message: error.toString()
      }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}
