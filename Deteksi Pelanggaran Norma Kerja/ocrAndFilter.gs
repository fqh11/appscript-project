function runOcrByRow(row) {
  const sheet = SpreadsheetApp
    .getActive()
    .getSheetByName(SOURCE_SHEET_NAME);

  const richText = sheet
    .getRange(row, RICH_TEXT_COLUMN)
    .getRichTextValue();

  if (!richText || !richText.getLinkUrl()) {
    throw new Error(`Row ${row}: link tidak valid`);
  }

  const fileId = extractDriveFileId_(richText.getLinkUrl());
  if (!fileId) throw new Error('File ID tidak ditemukan');

  const docId = ocrToDocs_(fileId);
  const result = processOcrResult_(docId);

  // cleanup
  DriveApp.getFileById(docId).setTrashed(true);

  return {
    richText,
    categories: result.categories,
    employees: result.employees
  };
}

function ocrToDocs_(fileId) {
  const file = DriveApp.getFileById(fileId);
  const blob = file.getBlob();

  const doc = Drive.Files.create(
    {
      name: 'OCR - ' + file.getName(),
      mimeType: MimeType.GOOGLE_DOCS
    },
    blob,
    { ocr: true, ocrLanguage: 'id' }
  );

  return doc.id;
}

function processOcrResult_(docId) {
  const text = DocumentApp
    .openById(docId)
    .getBody()
    .getText()
    .toUpperCase();

  const categories = classifyByDictionary(text);
  const employees  = detectEmployees_(text);
  Logger.log(text);

  return {
    categories,
    employees
  };
}

function classifyByDictionary(text) {
  const result = [];

  for (const category in DICTIONARY) {
    if (DICTIONARY[category].some(k => text.includes(k))) {
      result.push(category);
    }
  }

  return result;
}

function writeNormaFlagToNota_(row, categories) {
  Logger.log("Writing norma flag (mapping mode)");

  const sheet = SpreadsheetApp
    .getActive()
    .getSheetByName(SOURCE_SHEET_NAME);

  categories.forEach(category => {
    const col = NORMA_COLUMN_MAP[category];

    if (col) {
      sheet.getRange(row, col).setValue(1);
      Logger.log(`Set 1 for ${category} at column ${col}`);
    } else {
      Logger.log(`Mapping tidak ditemukan untuk ${category}`);
    }
  });

  Logger.log("Norma flag writing selesai");
}
    