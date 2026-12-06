/**
 * Amigo Secreto Navidad 2026 – Backend en Google Apps Script
 * Guarda las respuestas en la hoja "Respuestas" de este mismo Google Sheet.
 */

// ⚠️ CAMBIA ESTA CONTRASEÑA (solo vive aquí, en el servidor; no es visible en GitHub)
const ADMIN_PASS = "Navidad2026";

const SHEET_NAME = "Respuestas";
const HEADER = ["Fecha", "ID", "Participante", "Tipo de regalo", "Color favorito",
                "Tiempo libre", "Detalle que lo haría feliz", "Regalo deseado"];

function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(HEADER);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, HEADER.length).setFontWeight("bold").setBackground("#c8102e").setFontColor("#ffffff");
    sh.setColumnWidths(1, HEADER.length, 180);
  }
  return sh;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// Devuelve SOLO los IDs de quienes ya respondieron (nunca las respuestas)
function doGet() {
  const sh = getSheet_();
  const last = sh.getLastRow();
  const ids = last > 1 ? sh.getRange(2, 2, last - 1, 1).getValues().map(r => String(r[0])) : [];
  return json_({ ok: true, done: ids });
}

function doPost(e) {
  let d;
  try { d = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, error: "bad_request" }); }

  // Panel de administración: valida la contraseña en el servidor
  if (d.action === "admin") {
    if (d.pass !== ADMIN_PASS) return json_({ ok: false, error: "auth" });
    const sh = getSheet_();
    const last = sh.getLastRow();
    const rows = last > 1 ? sh.getRange(2, 1, last - 1, HEADER.length).getDisplayValues() : [];
    return json_({ ok: true, header: HEADER, rows: rows });
  }

  // Envío de respuestas
  if (d.action === "submit") {
    if (!d.id || !d.nombre || !Array.isArray(d.respuestas) || d.respuestas.length !== 5) {
      return json_({ ok: false, error: "bad_request" });
    }
    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      const sh = getSheet_();
      const last = sh.getLastRow();
      const ids = last > 1 ? sh.getRange(2, 2, last - 1, 1).getValues().map(r => String(r[0])) : [];
      if (ids.indexOf(String(d.id)) !== -1) return json_({ ok: false, error: "duplicate" });
      const clean = s => String(s).slice(0, 2000).replace(/^([=+\-@])/, "'$1"); // evita fórmulas
      sh.appendRow([new Date(), String(d.id), clean(d.nombre)].concat(d.respuestas.map(clean)));
      return json_({ ok: true });
    } finally {
      lock.releaseLock();
    }
  }
  return json_({ ok: false, error: "unknown_action" });
}
