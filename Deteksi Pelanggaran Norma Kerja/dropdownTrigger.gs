const SOURCE_SHEET_NAME = "Nota";
const RESULT_SHEET_NAME = 'Hasil';
const STATUS_COLUMN = 2; // Kolom B
const RICH_TEXT_COLUMN = 3; // Kolom C
const EMPLOYEE_COLUMN = 4; // Kolom H

function onEditTrigger(e) {
  if (!e) return;

  const sheet = e.source.getActiveSheet();
  const row   = e.range.getRow();
  const col   = e.range.getColumn();

  if (sheet.getName() !== SOURCE_SHEET_NAME) return;
  if (row <= 2) return;
  if (col !== STATUS_COLUMN) return;
  if (e.range.getValue() !== 'GO') return;

  try {
    const ocrResult = runOcrByRow(row); // ← OCR only
    logOcrResult_(row, ocrResult);      // ← logging only
    writeNormaFlagToNota_(row,ocrResult.categories); 
    writePengawasToNota_(row, ocrResult.employees);

    e.range.setValue('DONE');
  } catch (err) {
    e.range.setValue('DRAFT');
    Logger.log(err);
  }
}

