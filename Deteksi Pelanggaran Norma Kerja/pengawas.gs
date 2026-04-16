function detectEmployees_(text) {
  // Logger.log("=== detectEmployees_ START ===");
  const ss = SpreadsheetApp.getActive();
  const sheet = ss.getSheetByName("Nominatif");

  if (!sheet) return [];

  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  // Ambil kolom A dan B
  const data = sheet
    .getRange(2, 1, lastRow - 1, 2)
    .getValues();

  const cleanText = normalize_(text);
  const found = [];

  data.forEach(row => {
    const baseName = normalize_(row[0]);
    const fullName = row[1].trim();

    if (!baseName || !fullName) return;

    if (cleanText.indexOf(baseName) !== -1) {
      // Logger.log("MATCH FOUND: " + fullName);
      found.push(fullName);
    } 
    // else {
    //   Logger.log("NO MATCH");
    // }
  });
  Logger.log("FOUND RESULT: " + JSON.stringify(found));
  // Logger.log("=== detectEmployees_ END ===");

  return found;
}

function writePengawasToNota_(row, employees) {
  Logger.log("Writing pengawas...");

  const sheet = SpreadsheetApp
    .getActive()
    .getSheetByName(SOURCE_SHEET_NAME);

  if (!employees || employees.length === 0) {
    Logger.log("Tidak ada pengawas terdeteksi");
    return;
  }

    // Bungkus tiap nama dengan tanda kutip
  const formatted = employees.map(name => `"${name}"`);

  // Gabungkan dengan koma + spasi
  const finalValue = formatted.join(", ");

  sheet.getRange(row, EMPLOYEE_COLUMN).setValue(finalValue);

  Logger.log("Pengawas berhasil ditulis: " + finalValue);
  Logger.log("Writing pengawas selesai");
}

function normalize_(str) {
  return String(str)
    .replace(/\u00A0/g, " ")      // hapus non-breaking space
    .replace(/\s+/g, " ")         // rapikan semua spasi
    .replace(/[^\w\s]/g, "")      // hapus tanda baca
    .trim()
    .toUpperCase();
}