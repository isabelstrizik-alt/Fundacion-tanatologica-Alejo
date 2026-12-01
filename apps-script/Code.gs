// Apps Script backend for the website's subscribe/unsubscribe forms.
// Configure the spreadsheet and sheet name below before deploying.
const SPREADSHEET_ID = "PEGAR_AQUI_ID_DE_LA_PLANILLA";
const SHEET_NAME = "Suscriptores";
const NOTIFY_EMAIL = "fta@fundaciontanatologicaalejo.org";
const HEADER_ROW = 3;
const FIRST_DATA_ROW = 4;
const HEADERS = ["Fecha", "Correo electrónico", "Autorización", "Aviso"];

function doGet() {
  return ContentService.createTextOutput("Servicio de novedades activo.");
}

function doPost(e) {
  let lock;
  const params = e && e.parameter ? e.parameter : {};
  const requestId = String(params.requestId || "");

  try {
    const email = String(params.email || "").trim().toLowerCase();
    const action = String(params.action || "subscribe").trim().toLowerCase();

    if (String(params.website || "").trim()) return responder("spam", requestId);
    if (!esCorreoValido(email)) return responder("invalido", requestId);
    if (action !== "subscribe" && action !== "unsubscribe") return responder("error", requestId);
    if (action === "subscribe" && params.consentimiento !== "si") return responder("consentimiento", requestId);
    if (action === "unsubscribe" && params.confirmarBaja !== "si") return responder("consentimiento", requestId);

    lock = LockService.getScriptLock();
    lock.waitLock(15000);

    const spreadsheet = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = obtenerHoja(spreadsheet);
    const existingRow = buscarFilaPorEmail(sheet, email);

    if (action === "unsubscribe") {
      if (!existingRow) return responder("no_encontrado", requestId);
      sheet.deleteRow(existingRow);
      return responder("eliminadobaja", requestId);
    }

    if (existingRow) return responder("duplicado", requestId);

    const row = buscarFilaLibre(sheet);
    const now = new Date();
    sheet.getRange(row, 1, 1, 4).setValues([[
      now,
      email,
      "Sí",
      "Aviso pendiente"
    ]]);

    let noticeStatus = "Registrado; revisar envío del aviso";
    try {
      GmailApp.sendEmail({
        to: NOTIFY_EMAIL,
        subject: "Nueva solicitud para recibir novedades",
        body: "Nueva solicitud de suscripción.\n\nCorreo: " + email + "\nFecha: " + now.toLocaleString("es-AR"),
        replyTo: email
      });
      noticeStatus = "Aviso enviado";
    } catch (mailError) {
      console.error("Suscripción guardada; falló el correo de aviso:", mailError);
    }
    sheet.getRange(row, 4).setValue(noticeStatus);
    return responder("registrado", requestId);
  } catch (error) {
    console.error("Error procesando novedades:", error);
    return responder("error", requestId);
  } finally {
    if (lock && lock.hasLock()) lock.releaseLock();
  }
}

function obtenerHoja(spreadsheet) {
  const sheet = spreadsheet.getSheetByName(SHEET_NAME);
  if (!sheet) throw new Error("No existe la pestaña " + SHEET_NAME);

  const headerRange = sheet.getRange(HEADER_ROW, 1, 1, HEADERS.length);
  const actual = headerRange.getDisplayValues()[0];
  if (actual.every(value => !String(value).trim())) {
    headerRange.setValues([HEADERS]);
    sheet.setFrozenRows(HEADER_ROW);
  }
  return sheet;
}

function buscarFilaPorEmail(sheet, email) {
  const lastRow = sheet.getLastRow();
  if (lastRow < FIRST_DATA_ROW) return null;
  const values = sheet.getRange(FIRST_DATA_ROW, 2, lastRow - FIRST_DATA_ROW + 1, 1).getDisplayValues().flat();
  const index = values.findIndex(value => String(value).trim().toLowerCase() === email);
  return index < 0 ? null : FIRST_DATA_ROW + index;
}

function buscarFilaLibre(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow < FIRST_DATA_ROW) return FIRST_DATA_ROW;
  const values = sheet.getRange(FIRST_DATA_ROW, 2, lastRow - FIRST_DATA_ROW + 1, 1).getDisplayValues().flat();
  const emptyIndex = values.findIndex(value => !String(value).trim());
  return emptyIndex < 0 ? lastRow + 1 : FIRST_DATA_ROW + emptyIndex;
}

function esCorreoValido(email) {
  return /^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(email);
}

function responder(estado, requestId) {
  const payload = JSON.stringify({
    type: "fta-novedades",
    estado: estado,
    requestId: requestId
  }).replace(/</g, "\\u003c");

  const html = "<!doctype html><html lang='es'><meta charset='utf-8'><body>" +
    "<script>window.top.postMessage(" + payload + ", '*');<\\/script>" +
    "</body></html>";

  return HtmlService.createHtmlOutput(html)
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}
