/**
 * Indicadores KPI · Centro de Servicio PDV Medellín — base de datos en Google Sheets.
 *
 * Guarda cada registro como clave/valor en la pestaña "datos":
 *   - "config"        → metas, TMO, listado de personal, NPS de referencia
 *   - "mes:2026-10"   → resultados calculados de un mes
 * Los valores largos se parten en varias celdas (límite de 50.000 caracteres por celda).
 * Cada guardado deja una copia en la pestaña "respaldos" (últimas 200).
 *
 * Instalación:
 *   1. Crea una hoja de Google Sheets (por ejemplo "KPI Indicadores PDV").
 *   2. Extensiones → Apps Script → borra lo que haya y pega este archivo completo.
 *   3. Implementar → Nueva implementación → Tipo: Aplicación web.
 *      Ejecutar como: Yo. Quién tiene acceso: Cualquier persona.
 *   4. Copia la URL que termina en /exec y pégala en config.js del repositorio.
 */
const HOJA = 'datos';
const HOJA_RESPALDO = 'respaldos';
const TROZO = 45000;
const MAX_RESPALDOS = 200;

function hoja_(nombre, encabezado) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(nombre);
  if (!sh) {
    sh = ss.insertSheet(nombre);
    sh.appendRow(encabezado);
  }
  return sh;
}
function datos_() { return hoja_(HOJA, ['clave', 'valor']); }

function fila_(sh, clave) {
  const ultima = sh.getLastRow();
  if (ultima < 2) return -1;
  const claves = sh.getRange(2, 1, ultima - 1, 1).getValues();
  for (let i = 0; i < claves.length; i++) if (String(claves[i][0]) === clave) return i + 2;
  return -1;
}

function leerTodo_() {
  const sh = datos_();
  const ultima = sh.getLastRow(), cols = sh.getLastColumn();
  const out = {};
  if (ultima < 2 || cols < 2) return out;
  const valores = sh.getRange(2, 1, ultima - 1, cols).getValues();
  valores.forEach(function (r) {
    const clave = String(r[0] || '');
    if (!clave) return;
    const texto = r.slice(1).join('');
    if (!texto) return;
    try { out[clave] = JSON.parse(texto); } catch (e) { /* valor dañado: se ignora */ }
  });
  return out;
}

function escribir_(clave, texto) {
  const sh = datos_();
  let fila = fila_(sh, clave);
  if (fila === -1) { fila = sh.getLastRow() + 1; sh.getRange(fila, 1).setValue(clave); }
  const trozos = [];
  for (let i = 0; i < texto.length; i += TROZO) trozos.push(texto.substring(i, i + TROZO));
  const cols = Math.max(sh.getLastColumn() - 1, trozos.length, 1);
  const fila_valores = [];
  for (let i = 0; i < cols; i++) fila_valores.push(trozos[i] || '');
  sh.getRange(fila, 2, 1, cols).setNumberFormat('@').setValues([fila_valores]);
}

function respaldar_(clave, texto) {
  const sh = hoja_(HOJA_RESPALDO, ['fecha', 'clave', 'valor']);
  sh.appendRow([new Date(), clave, texto.substring(0, TROZO)]);
  const sobran = sh.getLastRow() - 1 - MAX_RESPALDOS;
  if (sobran > 0) sh.deleteRows(2, sobran);
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const accion = (e && e.parameter && e.parameter.action) || 'getall';
    if (accion === 'info') return json_({ ok: true, app: 'kpi-pdv', version: 1 });
    return json_({ ok: true, values: leerTodo_() });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    try { lock.releaseLock(); } catch (e2) {}
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const body = JSON.parse(e.postData.contents);
    if (body.action !== 'set') return json_({ ok: false, error: 'Acción no reconocida' });
    const clave = String(body.key || '');
    if (!/^(config|mes:\d{4}-\d{2})$/.test(clave)) return json_({ ok: false, error: 'Clave no válida: ' + clave });
    if (!body.value || typeof body.value !== 'object') return json_({ ok: false, error: 'Valor vacío' });
    const texto = JSON.stringify(body.value);
    escribir_(clave, texto);
    respaldar_(clave, texto);
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    try { lock.releaseLock(); } catch (e2) {}
  }
}
