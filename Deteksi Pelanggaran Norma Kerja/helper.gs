function getUrlFromCell() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Nota');
  const row = 4;
  const richText = sheet
    .getRange(row, 3) // kolom C
    .getRichTextValue();

  if (!richText) return null;

  const url = String(richText.getLinkUrl()).trim();
  Logger.log(url);

  const parts = url.split('/d/');
  if (parts.length < 2) return null;

  const tail = parts[1];
  const fileId = tail.split('/')[0];

  Logger.log(fileId);
}

function extractDriveFileId_(url) {
  if (!url) return '';

  // Format 1: /d/FILE_ID/
  if (url.includes('/d/')) {
    const parts = url.split('/d/');
    if (parts.length > 1) {
      return parts[1].split('/')[0];
    }
  }

  // Format 2: open?id=FILE_ID
  if (url.includes('id=')) {
    const parts = url.split('id=');
    if (parts.length > 1) {
      return parts[1].split('&')[0];
    }
  }

  return '';
}

function logOcrResult_(row, { richText, categories, employees }) {
  const ss = SpreadsheetApp.getActive();
  let sheet = ss.getSheetByName(RESULT_SHEET_NAME);

  // Kalau belum ada, buat + header
  if (!sheet) {
    sheet = ss.insertSheet(RESULT_SHEET_NAME);
    sheet.appendRow([
      "Timestamp",
      "Row Asal",
      "Rich Text",
      "Nama Lengkap",
      "Norma Kerja"
    ]);
  }

  const nextRow = sheet.getLastRow() + 1;

  sheet.getRange(nextRow, 1).setValue(new Date());
  sheet.getRange(nextRow, 2).setValue(row);
  sheet.getRange(nextRow, 3).setRichTextValue(richText);
  sheet.getRange(nextRow, 4).setValue(
    employees && employees.length ? employees.join(", ") : ""
  );
  sheet.getRange(nextRow, 5).setValue(
    categories && categories.length ? categories.join(", ") : ""
  );
}
