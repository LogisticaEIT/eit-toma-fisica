const HOJA_DEV_DEFAULT = "PRUEBAS_V913";

function doGet(e) {
  try {
    const accion = String((e && e.parameter && e.parameter.action) || "").toLowerCase();
    const hojaNombre = String((e && e.parameter && e.parameter.hoja) || HOJA_DEV_DEFAULT).trim();
    if (accion !== "list") return jsonOut({ ok: false, error: "ACCION_NO_SOPORTADA", action: accion });
    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(hojaNombre);
    if (!sh) return jsonOut({ ok: true, hoja: hojaNombre, rows: [] });
    const vals = sh.getDataRange().getValues();
    if (vals.length < 2) return jsonOut({ ok: true, hoja: hojaNombre, rows: [] });
    const headers = vals[0].map(h => String(h || "").trim());
    const rows = vals.slice(1).map(r => Object.fromEntries(headers.map((h, i) => [h || ("COL_" + (i + 1)), r[i]])));
    return jsonOut({ ok: true, hoja: hojaNombre, rows: rows });
  } catch (err) {
    return jsonOut({ ok: false, error: String(err) });
  }
}

function doPost(e) {
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || "{}");
    const accion = String(body.accion || "insertar").toLowerCase();
    const hojaNombre = String(body.hoja || HOJA_DEV_DEFAULT).trim();
    const idTx = String(body.id_tx || "").trim().toUpperCase();
    if (!idTx.startsWith("TX-")) return jsonOut({ ok: false, error: "ID_TX_INVALIDO", id_tx: idTx });
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName(hojaNombre) || ss.insertSheet(hojaNombre);
    const rowData = Array.isArray(body.row) ? body.row : [];
    if (accion === "sobreescribir") {
      const idxFila = buscarFilaPorTx_(sh, idTx);
      if (idxFila > 0) {
        sh.getRange(idxFila, 1, 1, rowData.length).setValues([rowData]);
        return jsonOut({ ok: true, accion: "sobreescribir", hoja: hojaNombre, actualizados: 1, fila: idxFila });
      }
    }
    sh.appendRow(rowData);
    return jsonOut({ ok: true, accion: "insertar", hoja: hojaNombre, insertados: 1 });
  } catch (err) {
    return jsonOut({ ok: false, error: String(err) });
  }
}

function buscarFilaPorTx_(sh, idTx) {
  const lastRow = sh.getLastRow();
  if (lastRow < 2) return -1;
  const vals = sh.getRange(2, 2, lastRow - 1, 1).getValues();
  for (let i = 0; i < vals.length; i++) {
    if (String(vals[i][0] || "").trim().toUpperCase() === idTx) return i + 2;
  }
  return -1;
}

function jsonOut(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
