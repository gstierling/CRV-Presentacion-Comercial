/**
 * CicloRecreoVía · Biblioteca de propuestas comerciales
 * Guarda cada propuesta (configuración) como una fila de la hoja "Propuestas".
 * Columnas: Nombre | Autor | Prospecto | Actualizada | Partes | Datos 1 | Datos 2 | ...
 * La configuración se reparte en varias celdas porque cada celda admite hasta 50.000 caracteres.
 */
const HOJA = "Propuestas";
const TROZO = 45000;

function hoja_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let h = ss.getSheetByName(HOJA);
  if (!h) {
    h = ss.insertSheet(HOJA);
    h.getRange(1, 1, 1, 6).setValues([["Nombre", "Autor", "Prospecto", "Actualizada", "Partes", "Datos"]]).setFontWeight("bold");
    h.setFrozenRows(1);
  }
  return h;
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function filaDe_(h, nombre) {
  const n = h.getLastRow();
  if (n < 2) return -1;
  const v = h.getRange(2, 1, n - 1, 1).getDisplayValues();
  for (let i = 0; i < v.length; i++) if (v[i][0] === nombre) return i + 2;
  return -1;
}

function doGet(e) {
  try {
    const p = e.parameter, h = hoja_(), n = h.getLastRow();
    if (p.accion === "lista") {
      if (n < 2) return out_({ ok: true, lista: [] });
      const v = h.getRange(2, 1, n - 1, 4).getValues();
      return out_({ ok: true, lista: v.filter(r => r[0] !== "").map(r => ({
        nombre: String(r[0]), autor: String(r[1]), prospecto: String(r[2]),
        fecha: r[3] instanceof Date ? r[3].getTime() : 0 })) });
    }
    if (p.accion === "abrir") {
      const f = filaDe_(h, p.nombre);
      if (f < 0) return out_({ ok: false, error: "La propuesta ya no existe" });
      const partes = Number(h.getRange(f, 5).getValue());
      const datos = h.getRange(f, 6, 1, partes).getValues()[0].join("");
      return out_({ ok: true, data: datos });
    }
    return out_({ ok: false, error: "Acción no válida" });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const p = JSON.parse(e.postData.contents), h = hoja_();
    let f = filaDe_(h, p.nombre);
    if (p.accion === "borrar") {
      if (f > 0) h.deleteRow(f);
      return out_({ ok: true });
    }
    if (p.accion === "guardar") {
      const d = String(p.data || ""), partes = [];
      for (let i = 0; i < d.length; i += TROZO) partes.push("'" + d.slice(i, i + TROZO));
      const fila = ["'" + p.nombre, "'" + (p.autor || ""), "'" + (p.prospecto || ""), new Date(), partes.length].concat(partes);
      if (h.getMaxColumns() < fila.length) h.insertColumnsAfter(h.getMaxColumns(), fila.length - h.getMaxColumns());
      if (f < 0) f = h.getLastRow() + 1;
      else h.getRange(f, 1, 1, h.getMaxColumns()).clearContent();
      h.getRange(f, 1, 1, fila.length).setValues([fila]);
      return out_({ ok: true });
    }
    return out_({ ok: false, error: "Acción no válida" });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}
