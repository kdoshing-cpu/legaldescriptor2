// ============================================================
//  Legalfam — Apps Script para sincronización con Google Sheets
//  Pega este código en Extensions > Apps Script y despliega
//  como Aplicación web (Ejecutar como: Yo / Acceso: Cualquiera)
// ============================================================

const HOJA = 'Legalfam'; // nombre de la pestaña en tu Google Sheet

// ── Lee los datos guardados ───────────────────────────────────
function doGet(e) {
  try {
    const sheet = getSheet();
    const val   = sheet.getRange('A1').getValue();
    return json(val && val.trim() ? val : '[]');
  } catch(err) {
    return json(JSON.stringify({ error: err.message }));
  }
}

// ── Guarda los datos recibidos ────────────────────────────────
function doPost(e) {
  try {
    const payload = JSON.parse(e.postData.contents);
    const sheet   = getSheet();
    sheet.getRange('A1').setValue(payload.data);
    sheet.getRange('B1').setValue(new Date().toLocaleString('es-CL'));
    return json(JSON.stringify({ ok: true }));
  } catch(err) {
    return json(JSON.stringify({ error: err.message }));
  }
}

// ── Helpers ───────────────────────────────────────────────────
function getSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(HOJA);
  if (!sheet) {
    sheet = ss.insertSheet(HOJA);
    sheet.getRange('A1').setNote('JSON de descriptores de cargo — no editar manualmente');
    sheet.getRange('B1').setValue('Última sincronización');
  }
  return sheet;
}

function json(text) {
  return ContentService
    .createTextOutput(text)
    .setMimeType(ContentService.MimeType.JSON);
}
