/**
 * The Coffee Experience · Reservas (Google Sheets + Apps Script)
 *
 * Pestañas:
 *  - Sesiones: Fecha | Hora | Cupos | Reservados | Disponibles | Activa
 *  - Reservas: Registrada | Fecha | Hora | Nombre | WhatsApp | Email | Lugares | Total | Estado | Código | Precio por persona
 *  - Config:   Clave | Valor
 *      Precio                         precio por persona, sin descuento
 *      Maximo por reserva             personas por reserva
 *      Descuento general %            ej. 10 (deja vacío o 0 para no usar)
 *      Descuento general $            ej. 5000 por persona (deja vacío o 0 para no usar)
 *      Mostrar codigo de descuento    casilla: tildada muestra el campo en la web
 *  - Codigos:  Código | Descuento % | Descuento $ | Activo
 *
 * Primera vez: elegí la función "configurarDescuentos" y tocá Ejecutar (crea lo que falta).
 * Después: Implementar > Administrar implementaciones > lápiz > Versión: Nueva versión > Implementar.
 * Así la URL /exec no cambia y la web sigue conectada.
 */

var HOJA_SESIONES = 'Sesiones';
var HOJA_RESERVAS = 'Reservas';
var HOJA_CONFIG = 'Config';
var HOJA_CODIGOS = 'Codigos';

/* ---------- Menú en la planilla ---------- */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('The Coffee Experience')
    .addItem('Mostrar u ocultar código de descuento', 'alternarCodigo')
    .addItem('Preparar pestañas de descuentos', 'configurarDescuentos')
    .addToUi();
}

function alternarCodigo() {
  var actual = leerConfig_()['mostrar codigo de descuento'];
  var nuevo = !esVerdadero_(actual === undefined ? true : actual);
  escribirConfig_('Mostrar codigo de descuento', nuevo);
  SpreadsheetApp.getActive().toast(nuevo ? 'El campo de código se muestra en la web.' : 'El campo de código queda oculto en la web.', 'Código de descuento');
}

/* ---------- Preparación (una vez) ---------- */
function configurarDescuentos() {
  var ss = SpreadsheetApp.getActive();
  var cfg = leerConfig_();
  if (!('descuento general %' in cfg)) escribirConfig_('Descuento general %', 0);
  if (!('descuento general $' in cfg)) escribirConfig_('Descuento general $', 0);
  if (!('mostrar codigo de descuento' in cfg)) escribirConfig_('Mostrar codigo de descuento', true);
  var cf = ss.getSheetByName(HOJA_CONFIG);
  var fila = filaConfig_(cf, 'mostrar codigo de descuento');
  if (fila) cf.getRange(fila, 2).insertCheckboxes();

  var cod = ss.getSheetByName(HOJA_CODIGOS);
  if (!cod) {
    cod = ss.insertSheet(HOJA_CODIGOS);
    cod.getRange(1, 1, 1, 4).setValues([['Código', 'Descuento %', 'Descuento $', 'Activo']]).setFontWeight('bold');
    cod.getRange(2, 1, 1, 4).setValues([['CAFE10', 10, '', true]]);
    cod.getRange('D2:D200').insertCheckboxes();
    cod.getRange('D2').check();
    cod.setFrozenRows(1);
  }

  var res = ss.getSheetByName(HOJA_RESERVAS);
  if (res) {
    var enc = res.getRange(1, 1, 1, Math.max(res.getLastColumn(), 11)).getValues()[0];
    if (!enc[9]) res.getRange(1, 10).setValue('Código');
    if (!enc[10]) res.getRange(1, 11).setValue('Precio por persona');
  }
  ss.toast('Listo: Config tiene los descuentos y existe la pestaña Codigos.', 'The Coffee Experience');
}

/* ---------- Web: leer ---------- */
function doGet(e) {
  try {
    var p = (e && e.parameter) || {};
    if (p.action === 'code') return json_(validarCodigoWeb_(p.code));
    return json_(datosPublicos_());
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  }
}

function datosPublicos_() {
  var cfg = leerConfig_();
  var precio = num_(cfg['precio']) || 0;
  var general = descuentoGeneral_(cfg);
  return {
    ok: true,
    price: precio,
    finalPrice: aplicar_(precio, general),
    discount: general,
    showCode: esVerdadero_(cfg['mostrar codigo de descuento'] === undefined ? true : cfg['mostrar codigo de descuento']),
    maxPerBooking: num_(cfg['maximo por reserva']) || 6,
    sessions: sesiones_()
  };
}

function validarCodigoWeb_(codigo) {
  var cfg = leerConfig_();
  var precio = num_(cfg['precio']) || 0;
  var base = aplicar_(precio, descuentoGeneral_(cfg));
  var d = buscarCodigo_(codigo);
  if (!d) return { ok: true, valid: false };
  return { ok: true, valid: true, code: d.code, codeDiscount: { percent: d.percent, amount: d.amount }, finalPrice: aplicar_(base, d) };
}

/* ---------- Web: reservar ---------- */
function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    var b = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (b.action !== 'book') return json_({ ok: false, error: 'Acción no válida.' });

    var nombre = String(b.name || '').trim(), tel = String(b.phone || '').trim(), email = String(b.email || '').trim();
    var lugares = Math.floor(num_(b.guests));
    if (nombre.length < 2 || tel.replace(/\D/g, '').length < 8) return json_({ ok: false, error: 'Faltan tu nombre o tu WhatsApp.' });

    var cfg = leerConfig_();
    var max = num_(cfg['maximo por reserva']) || 6;
    if (!(lugares >= 1 && lugares <= max)) return json_({ ok: false, error: 'Podés reservar de 1 a ' + max + ' lugares.' });

    var sh = SpreadsheetApp.getActive().getSheetByName(HOJA_SESIONES);
    var filas = sh.getDataRange().getValues();
    var tz = Session.getScriptTimeZone(), hoy = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
    var fila = -1;
    for (var i = 1; i < filas.length; i++) {
      if (fechaIso_(filas[i][0], tz) === b.date && hora_(filas[i][1], tz) === b.time) { fila = i; break; }
    }
    if (fila < 0) return json_({ ok: false, error: 'Ese horario ya no está disponible.', sessions: sesiones_() });
    var r = filas[fila];
    var cupos = num_(r[2]), reservados = num_(r[3]);
    if (!esVerdadero_(r[5]) || b.date < hoy) return json_({ ok: false, error: 'Ese horario ya no está disponible.', sessions: sesiones_() });
    if (cupos - reservados < lugares) {
      var q = Math.max(0, cupos - reservados);
      return json_({ ok: false, error: q ? 'Quedan ' + q + ' lugares en ese horario.' : 'Ese horario se completó.', sessions: sesiones_() });
    }

    var precio = num_(cfg['precio']) || 0;
    var unit = aplicar_(precio, descuentoGeneral_(cfg));
    var codigo = '';
    var mostrarCodigo = esVerdadero_(cfg['mostrar codigo de descuento'] === undefined ? true : cfg['mostrar codigo de descuento']);
    if (b.code && mostrarCodigo) {
      var d = buscarCodigo_(b.code);
      if (!d) return json_({ ok: false, error: 'El código de descuento no es válido.' });
      unit = aplicar_(unit, d);
      codigo = d.code;
    }
    var total = unit * lugares;

    sh.getRange(fila + 1, 4, 1, 2).setValues([[reservados + lugares, cupos - reservados - lugares]]);
    SpreadsheetApp.getActive().getSheetByName(HOJA_RESERVAS).appendRow([
      new Date(), Utilities.formatDate(r[0] instanceof Date ? r[0] : new Date(b.date + 'T12:00:00'), tz, 'dd/MM/yyyy'), b.time,
      nombre, "'" + tel, email, lugares, total, 'Pendiente', codigo, unit
    ]);
    return json_({ ok: true, total: total, unitPrice: unit, code: codigo, sessions: sesiones_() });
  } catch (err) {
    return json_({ ok: false, error: 'No pudimos guardar la reserva.' });
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

/* ---------- Datos ---------- */
function sesiones_() {
  var sh = SpreadsheetApp.getActive().getSheetByName(HOJA_SESIONES);
  var filas = sh.getDataRange().getValues();
  var tz = Session.getScriptTimeZone(), hoy = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  var out = [];
  for (var i = 1; i < filas.length; i++) {
    var r = filas[i];
    if (!r[0] || !esVerdadero_(r[5])) continue;
    var f = fechaIso_(r[0], tz), h = hora_(r[1], tz);
    if (!f || !h || f < hoy) continue;
    var cupos = num_(r[2]), disp = Math.max(0, cupos - num_(r[3]));
    out.push({ id: f + '_' + h, date: f, time: h, capacity: cupos, available: disp });
  }
  out.sort(function (a, b) { return a.id < b.id ? -1 : 1; });
  return out;
}

function descuentoGeneral_(cfg) {
  var pct = porcentaje_(cfg['descuento general %']), monto = num_(cfg['descuento general $']);
  if (!pct && !monto) return null;
  return { percent: pct, amount: monto };
}

function buscarCodigo_(codigo) {
  codigo = String(codigo || '').trim().toUpperCase();
  if (!codigo) return null;
  var sh = SpreadsheetApp.getActive().getSheetByName(HOJA_CODIGOS);
  if (!sh) return null;
  var filas = sh.getDataRange().getValues();
  for (var i = 1; i < filas.length; i++) {
    var r = filas[i];
    if (String(r[0]).trim().toUpperCase() !== codigo) continue;
    if (r[3] !== '' && !esVerdadero_(r[3])) return null;
    var pct = porcentaje_(r[1]), monto = num_(r[2]);
    if (!pct && !monto) return null;
    return { code: String(r[0]).trim().toUpperCase(), percent: pct, amount: monto };
  }
  return null;
}

/* precio por persona con descuento: primero %, después $ */
function aplicar_(precio, d) {
  if (!d) return precio;
  var v = precio * (1 - (d.percent || 0) / 100) - (d.amount || 0);
  return Math.max(0, Math.round(v));
}

/* ---------- Config ---------- */
function leerConfig_() {
  var sh = SpreadsheetApp.getActive().getSheetByName(HOJA_CONFIG);
  var out = {};
  if (!sh) return out;
  sh.getDataRange().getValues().forEach(function (r, i) {
    if (i === 0 || !r[0]) return;
    out[clave_(r[0])] = r[1];
  });
  return out;
}
function filaConfig_(sh, clave) {
  var v = sh.getRange(1, 1, Math.max(sh.getLastRow(), 1), 1).getValues();
  for (var i = 0; i < v.length; i++) if (clave_(v[i][0]) === clave) return i + 1;
  return 0;
}
function escribirConfig_(nombre, valor) {
  var sh = SpreadsheetApp.getActive().getSheetByName(HOJA_CONFIG);
  var fila = filaConfig_(sh, clave_(nombre));
  if (!fila) { fila = sh.getLastRow() + 1; sh.getRange(fila, 1).setValue(nombre); }
  sh.getRange(fila, 2).setValue(valor);
}
function clave_(s) {
  return String(s).trim().toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/\s+/g, ' ');
}

/* ---------- Utilidades ---------- */
function num_(v) {
  if (typeof v === 'number') return v;
  var n = parseFloat(String(v || '').replace(/[^\d,.-]/g, '').replace(/\./g, '').replace(',', '.'));
  return isNaN(n) ? 0 : n;
}
/* acepta 10, "10%" o 0,1 (celda con formato de porcentaje) */
function porcentaje_(v) {
  if (v === '' || v === null || v === undefined) return 0;
  var n = num_(v);
  if (typeof v === 'number' && n > 0 && n < 1) n = n * 100;
  return Math.min(100, Math.max(0, n));
}
function esVerdadero_(v) {
  if (v === true) return true;
  var s = String(v).trim().toLowerCase();
  return s === 'true' || s === 'verdadero' || s === 'si' || s === 'sí' || s === '1' || s === 'x';
}
function fechaIso_(v, tz) {
  if (v instanceof Date) return Utilities.formatDate(v, tz, 'yyyy-MM-dd');
  var m = String(v).match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (m) return m[3] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[1]).slice(-2);
  m = String(v).match(/^(\d{4})-(\d{2})-(\d{2})/);
  return m ? m[0] : '';
}
function hora_(v, tz) {
  if (v instanceof Date) return Utilities.formatDate(v, tz, 'HH:mm');
  var m = String(v).trim().match(/^(\d{1,2})[:.](\d{2})/);
  return m ? ('0' + m[1]).slice(-2) + ':' + m[2] : '';
}
function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
