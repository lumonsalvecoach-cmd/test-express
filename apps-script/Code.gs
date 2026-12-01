/**
 * Test express: lo que no es tuyo · Lu Monsalve
 * Backend en Google Apps Script:
 *  - Muestra la página (Index.html)
 *  - Registra Fecha, Nombre, Correo y Teléfono en la hoja
 *  - Envía a la persona su informe de resultados en PDF
 *
 * Las respuestas de los ejercicios NO se guardan en la hoja: solo viajan en el informe que recibe la persona.
 */

const CONFIG = {
  // Déjalo vacío ('') si este script se creó desde la hoja (Extensiones → Apps Script): usará esa misma hoja.
  // Si el script está en otro lugar, pega aquí el ID de la hoja (lo que va entre /d/ y /edit en su link).
  SHEET_ID: '',
  SHEET_NAME: 'Sheet1',                 // nombre de la pestaña donde se guardan los registros
  TIMEZONE: 'America/Bogota',
  REMITENTE: 'Lu Monsalve',             // nombre que verá la persona en el correo
  ASUNTO: 'Tus resultados · Test express: lo que no es tuyo · Lu Monsalve',
  ARCHIVO_PDF: 'Mis resultados - Test express lo que no es tuyo.pdf'
};

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Test express: lo que no es tuyo · Lu Monsalve')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * Punto de entrada para la página alojada fuera de Google (Netlify, GitHub Pages…).
 * Recibe {action, data} en JSON y responde {ok:true} o {ok:false, error:'...'}.
 */
function doPost(e) {
  let out;
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (body.action === 'registrar') out = registrar(body.data);
    else if (body.action === 'enviarResultados') out = enviarResultados(body.data);
    else throw new Error('Acción no válida.');
  } catch (err) {
    out = { ok: false, error: String((err && err.message) || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out))
    .setMimeType(ContentService.MimeType.JSON);
}

/** Guarda el registro. La fecha se llena automáticamente. */
function registrar(d) {
  const nombre = limpiar_(d && d.nombre, 120);
  const correo = limpiar_(d && d.correo, 160).toLowerCase();
  const telefono = limpiar_(d && d.telefono, 40);
  if (!esNombre_(nombre)) throw new Error('Nombre no válido.');
  if (!esCorreo_(correo)) throw new Error('Correo no válido.');
  if (!esTelefono_(telefono)) throw new Error('Teléfono no válido.');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const hoja = obtenerHoja_();
    const fecha = Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'dd/MM/yyyy HH:mm');
    // El apóstrofo guarda cada dato como texto: evita fórmulas y conserva el + y los ceros del teléfono.
    hoja.appendRow([fecha, "'" + nombre, "'" + correo, "'" + telefono]);
  } finally {
    lock.releaseLock();
  }
  return { ok: true };
}

/** Convierte el informe a PDF y lo envía al correo de la persona. */
function enviarResultados(p) {
  const correo = limpiar_(p && p.correo, 160).toLowerCase();
  if (!esCorreo_(correo)) throw new Error('Correo no válido.');
  // Solo se envía a correos que ya se registraron (evita usar el formulario para enviar correos a terceros).
  if (!estaRegistrado_(correo)) throw new Error('Correo no registrado.');
  const html = String(p.html || '');
  if (!html || html.length > 3000000) throw new Error('Informe no válido.');

  const pdf = Utilities.newBlob(html, 'text/html', 'informe.html')
    .getAs('application/pdf')
    .setName(CONFIG.ARCHIVO_PDF);

  MailApp.sendEmail({
    to: correo,
    subject: CONFIG.ASUNTO,
    htmlBody: String(p.emailHtml || 'Adjunto encontrarás tus resultados.'),
    name: CONFIG.REMITENTE,
    attachments: [pdf]
  });
  return { ok: true };
}

/* ---------- utilidades ---------- */
function obtenerHoja_() {
  const libro = CONFIG.SHEET_ID ? SpreadsheetApp.openById(CONFIG.SHEET_ID) : SpreadsheetApp.getActiveSpreadsheet();
  if (!libro) throw new Error('No encuentro la hoja: crea el script desde la hoja (Extensiones → Apps Script) o pega su ID en SHEET_ID.');
  return libro.getSheetByName(CONFIG.SHEET_NAME) || libro.getSheets()[0];
}
function estaRegistrado_(correo) {
  const hoja = obtenerHoja_();
  const n = hoja.getLastRow();
  if (n < 2) return false;
  const desde = Math.max(2, n - 499);  // revisa los últimos 500 registros
  const correos = hoja.getRange(desde, 3, n - desde + 1, 1).getValues();
  return correos.some(function (r) { return String(r[0]).toLowerCase().trim() === correo; });
}
function limpiar_(v, max) {
  return String(v == null ? '' : v).replace(/[<>]/g, '').trim().slice(0, max);
}
function esCorreo_(c) {
  return /^[a-z0-9._%+\-]+@[a-z0-9\-]+(\.[a-z0-9\-]+)*\.[a-z]{2,}$/.test(c);
}
/** Solo letras (con tildes y ñ), al menos nombre y apellido. */
function esNombre_(n) {
  return /^[A-Za-zÁÉÍÓÚÜÑáéíóúüñ' \-]{5,60}$/.test(n) && n.trim().split(/\s+/).filter(function (w) { return w.length >= 2; }).length >= 2;
}
/** Formato: +código de país, espacio opcional y solo dígitos. Ej: +57 3001234567 */
function esTelefono_(t) {
  return /^\+\d{1,4} ?\d{6,14}$/.test(t);
}

/** Ejecuta esta función una vez desde el editor para autorizar los permisos (hoja + correo). */
function autorizar() {
  obtenerHoja_().getName();
  MailApp.getRemainingDailyQuota();
}

/**
 * DIAGNÓSTICO: ejecútala desde el editor. Escribe una fila de prueba y muestra en el
 * Registro de ejecución a qué hoja y pestaña está escribiendo. Borra la fila de prueba después.
 */
function probarRegistro() {
  const hoja = obtenerHoja_();
  Logger.log('Hoja: ' + hoja.getParent().getName() + ' · Pestaña: ' + hoja.getName() + ' · Link: ' + hoja.getParent().getUrl());
  registrar({ nombre: 'Prueba Diagnóstico', correo: 'prueba@ejemplo.com', telefono: '+57 3000000000' });
  Logger.log('✓ Fila de prueba escrita en la fila ' + hoja.getLastRow());
}