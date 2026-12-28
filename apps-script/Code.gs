/**
 * Cierre de caja · Los Halcones
 * Guarda en este Sheet lo que se carga en la página web.
 *
 * La clave de ingreso NO está en este código. Se define desde el Sheet,
 * en el menú "Cierre de caja" > "Definir la clave", y se guarda cifrada.
 */
var DATOS = '_datos';
var CELDA = 45000;      // Google admite hasta 50.000 caracteres por celda
var PARTES = 22;        // celdas disponibles por fila para el contenido
var HORAS = 12;         // duración de cada ingreso
var INTENTOS = 10;      // claves equivocadas antes de frenar los ingresos
var ESPERA = 900;       // segundos que dura el freno

var MONTO = '#,##0.00';
var TABLAS = {
  'Cierres': ['Día', 'Estado', 'Tenía que haber', 'Contado', 'Diferencia',
    'Contado Efectivo', 'Contado MercadoPago', 'Contado MODO QR', 'Contado Débito', 'Contado Crédito',
    'Dif. Efectivo', 'Dif. MercadoPago', 'Dif. MODO QR', 'Dif. Débito', 'Dif. Crédito',
    'Fondo inicial', 'Gastos y retiros', 'Entregó', 'Recibió', 'Observaciones', 'Cerrada el', 'Veces reabierta'],
  'Ventas por día': ['Día', 'Comprobantes', 'Venta neta', 'Cobrado en el momento', 'Cuenta corriente',
    'Efectivo', 'MercadoPago', 'MODO QR', 'Tarjeta de débito', 'Tarjeta de crédito', 'Otros medios',
    'Combinado sin repartir', 'Sin medio de pago'],
  'Comprobantes': ['Día', 'Hora', 'Tipo', 'Número', 'Cliente', 'Medio de pago', 'Importe', 'En cuenta corriente', 'Saldo pendiente', 'Suma como venta'],
  'Productos vendidos': ['Día', 'Hora', 'Comprobante', 'Cliente', 'Código', 'Producto', 'Cantidad', 'Precio unitario', 'Importe'],
  'Cobros MercadoPago': ['Día', 'Hora', 'Canal', 'Forma de pago', 'Cobrado', 'Reembolsado', 'Tasa', 'ID'],
  'Diferencias MercadoPago': ['Día', 'Tipo de diferencia', 'Hora cobro', 'Canal', 'Forma de pago', 'ID', 'Cobrado', 'Hora venta', 'Comprobante', 'Cliente', 'Medio en Cuántico', 'Vendido', 'Diferencia']
};
var POR_DIA = ['Comprobantes', 'Productos vendidos', 'Cobros MercadoPago'];   // al cambiar un día se reemplazan todos sus renglones
var ENTERA = 'Diferencias MercadoPago';                                        // se rehace completa
var SIN_DECIMALES = ['Comprobantes', 'Veces reabierta'];
var TEXTO = ['Estado', 'Entregó', 'Recibió', 'Observaciones', 'Cerrada el', 'Hora', 'Tipo', 'Número', 'Cliente', 'Medio de pago',
  'En cuenta corriente', 'Suma como venta', 'Comprobante', 'Código', 'Producto', 'Canal', 'Forma de pago', 'ID',
  'Tipo de diferencia', 'Hora cobro', 'Hora venta', 'Medio en Cuántico'];
var ANCHAS = ['Observaciones', 'Producto', 'Cliente', 'Tipo de diferencia'];

/* ---------- menú del Sheet ---------- */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Cierre de caja').addItem('Definir la clave', 'definirClave').addToUi();
}

function definirClave() {
  var ui = SpreadsheetApp.getUi();
  var r = ui.prompt('Clave de ingreso', 'Escribí la clave que se va a pedir al abrir la página (8 caracteres o más).', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  var clave = r.getResponseText().trim();
  if (clave.length < 8) { ui.alert('La clave tiene que tener 8 caracteres o más. No se cambió nada.'); return; }
  guardarClave_(clave);
  preparar_();
  ui.alert('Clave guardada. Quien tenga la página abierta va a tener que ingresar de nuevo.');
}

function guardarClave_(clave) {
  var secreto = Utilities.getUuid() + Utilities.getUuid();   // al cambiarlo se cortan los ingresos anteriores
  PropertiesService.getScriptProperties().setProperties({ secreto: secreto, clave: firma_(clave, secreto) });
  CacheService.getScriptCache().remove('fallos');
}

/* ---------- pedidos de la página ---------- */
function doGet() { return responder_({ ok: true, servicio: 'cierre-de-caja', codigo: 2 }); }

function doPost(e) {
  try {
    var p = JSON.parse(e.postData.contents);
    if (p.op === 'entrar') return responder_(entrar_(p));
    if (!sesionValida_(p.sesion)) return responder_({ error: 'sesion' });
    if (p.op === 'leer') return responder_(leer_(p));
    if (p.op === 'guardar') return responder_(guardar_(p));
    return responder_({ error: 'pedido' });
  } catch (x) {
    console.error(x && x.stack || x);
    return responder_({ error: x && x.message === 'ocupado' ? 'ocupado' : 'interno' });
  }
}

function responder_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function conTurno_(f) {
  var turno = LockService.getScriptLock();
  if (!turno.tryLock(25000)) throw new Error('ocupado');
  try { return f(); } finally { turno.releaseLock(); }
}

/* ---------- ingreso ---------- */
function firma_(texto, secreto) {
  return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(texto, secreto, Utilities.Charset.UTF_8));
}

function entrar_(p) {
  var props = PropertiesService.getScriptProperties(), clave = props.getProperty('clave'), secreto = props.getProperty('secreto');
  if (!clave || !secreto) return { error: 'sinclave' };
  var bien = conTurno_(function () {
    var cache = CacheService.getScriptCache(), fallos = Number(cache.get('fallos') || 0);
    if (fallos >= INTENTOS) return null;
    if (firma_(String(p.clave || ''), secreto) === clave) { cache.remove('fallos'); return true; }
    cache.put('fallos', String(fallos + 1), ESPERA);
    return false;
  });
  if (bien === null) return { error: 'bloqueado' };
  if (!bien) return { error: 'clave' };
  var vence = Date.now() + HORAS * 3600 * 1000, r = leer_({ desde: 0 });
  r.sesion = vence + '.' + firma_('sesion|' + vence, secreto);
  return r;
}

function sesionValida_(s) {
  var secreto = PropertiesService.getScriptProperties().getProperty('secreto'), m = /^(\d{13})\.([\w=-]+)$/.exec(String(s || ''));
  return !!(secreto && m && Number(m[1]) > Date.now() && firma_('sesion|' + m[1], secreto) === m[2]);
}

/* ---------- datos ----------
 * Una fila por clave: clave | versión | actualizado | contenido (partido en celdas).
 * Una fila sin contenido es un dato borrado: queda para avisarle a las otras computadoras.
 */
function version_() { return Number(PropertiesService.getScriptProperties().getProperty('version') || 0); }

function leer_(p) {
  var desde = Number(p.desde) || 0;
  if (desde && desde === version_()) return { ok: true, version: desde, cambios: [] };
  return conTurno_(function () { return { ok: true, version: version_(), cambios: novedades_(filas_(preparar_()), desde) }; });
}

function filas_(hoja) {
  var n = hoja.getLastRow() - 1;
  return n > 0 ? hoja.getRange(2, 1, n, 3 + PARTES).getValues() : [];
}

function novedades_(filas, desde, menos) {
  var r = [];
  filas.forEach(function (f) {
    if (f[0] && Number(f[1]) > desde && !(menos && menos[f[0]])) r.push({ k: String(f[0]), v: Number(f[1]), d: f.slice(3).join('') || null });
  });
  return r;
}

function guardar_(p) {
  var cambios = p.cambios || [], vistos = {};
  for (var i = 0; i < cambios.length; i++) {
    var c = cambios[i];
    if (!/^((docs|cierre|borr|mp):\d{4}-\d\d-\d\d|mpper|marca|resp)$/.test(c.k) || vistos[c.k]) return { error: 'pedido' };
    if (c.d !== null && !/^z[A-Za-z0-9+\/=]+$/.test(c.d)) return { error: 'pedido' };
    if (c.d && c.d.length > CELDA * PARTES) return { error: 'grande' };
    vistos[c.k] = 1;
  }
  return conTurno_(function () {
    var hoja = preparar_(), filas = filas_(hoja), donde = {}, desde = Number(p.desde) || 0;
    filas.forEach(function (f, i) { donde[f[0]] = i; });
    var choque = cambios.some(function (c) { return (donde[c.k] === undefined ? 0 : Number(filas[donde[c.k]][1])) !== Number(c.base || 0); });
    if (choque) return { error: 'conflicto', version: version_(), cambios: novedades_(filas, desde) };

    // la versión sube antes de escribir: si algo se corta, nadie da por leído lo que faltó
    var v = version_() + 1, ahora = new Date(), nuevas = [];
    PropertiesService.getScriptProperties().setProperty('version', String(v));
    cambios.forEach(function (c) {
      var fila = [c.k, v, ahora];
      for (var j = 0; j < PARTES; j++) fila.push(c.d ? c.d.substr(j * CELDA, CELDA) : '');
      if (donde[c.k] === undefined) nuevas.push(fila);
      else hoja.getRange(donde[c.k] + 2, 1, 1, fila.length).setValues([fila]);
    });
    if (nuevas.length) {
      var ini = hoja.getLastRow() + 1, faltan = ini + nuevas.length - 1 - hoja.getMaxRows();
      if (faltan > 0) hoja.insertRowsAfter(hoja.getMaxRows(), faltan + 200);
      hoja.getRange(ini, 1, nuevas.length, nuevas[0].length).setValues(nuevas);
    }
    Object.keys(TABLAS).forEach(function (t) { tabla_(t, cambios.filter(function (c) { return c.tabla === t && c.fila; })); });
    POR_DIA.forEach(function (t) { porDia_(t, cambios.filter(function (c) { return c.renglones && c.renglones[t]; })); });
    if (p.diferencias) entera_(ENTERA, p.diferencias);
    SpreadsheetApp.flush();
    return { ok: true, version: v, cambios: novedades_(filas, desde, vistos) };
  });
}

/* ---------- hojas para leer a simple vista ---------- */
function tabla_(nombre, cambios) {
  if (!cambios.length) return;
  var cab = TABLAS[nombre], hoja = SpreadsheetApp.getActive().getSheetByName(nombre), n = hoja.getLastRow() - 1, donde = {};
  if (n > 0) hoja.getRange(2, 1, n, 1).getValues().forEach(function (f, i) { donde[dia_(f[0])] = i + 2; });
  cambios.forEach(function (c) {
    var fila = cab.map(function (t, i) { return celda_(c.fila[i]); }), f = String(c.fila[0]).split('-');
    fila[0] = new Date(Number(f[0]), Number(f[1]) - 1, Number(f[2]), 12);
    var r = donde[c.fila[0]];
    if (!r) {
      r = donde[c.fila[0]] = hoja.getLastRow() + 1;
      if (r > hoja.getMaxRows()) hoja.insertRowsAfter(hoja.getMaxRows(), 100);
    }
    hoja.getRange(r, 1, 1, cab.length).setValues([fila]);
  });
  hoja.getRange(2, 1, hoja.getLastRow() - 1, cab.length).sort({ column: 1, ascending: false });
}

function renglon_(cab, fila) {
  var f = String(fila[0]).split('-'), r = cab.map(function (t, i) { return celda_(fila[i]); });
  r[0] = new Date(Number(f[0]), Number(f[1]) - 1, Number(f[2]), 12);
  return r;
}

function agregar_(hoja, cab, filas) {
  if (!filas.length) return;
  var ini = hoja.getLastRow() + 1, faltan = ini + filas.length - 1 - hoja.getMaxRows();
  if (faltan > 0) hoja.insertRowsAfter(hoja.getMaxRows(), faltan + 200);
  hoja.getRange(ini, 1, filas.length, cab.length).setValues(filas);
}

function porDia_(nombre, cambios) {
  if (!cambios.length) return;
  var cab = TABLAS[nombre], hoja = SpreadsheetApp.getActive().getSheetByName(nombre), n = hoja.getLastRow() - 1, sacar = {}, filas = [];
  var viejas = n > 0 ? hoja.getRange(2, 1, n, 1).getValues().map(function (f) { return dia_(f[0]); }) : [];
  cambios.forEach(function (c) {
    sacar[c.k.split(':')[1]] = 1;
    c.renglones[nombre].forEach(function (r) { filas.push(renglon_(cab, r)); });
  });
  agregar_(hoja, cab, filas);
  for (var i = viejas.length - 1; i >= 0; i--) {
    if (!sacar[viejas[i]]) continue;
    var fin = i;
    while (i > 0 && sacar[viejas[i - 1]]) i--;
    if (fin - i + 1 >= hoja.getMaxRows() - 1) hoja.insertRowsAfter(hoja.getMaxRows(), 100);   // no se pueden borrar todas las filas
    hoja.deleteRows(i + 2, fin - i + 1);
  }
  n = hoja.getLastRow() - 1;
  if (n > 0) hoja.getRange(2, 1, n, cab.length).sort([{ column: 1, ascending: false }, { column: 2, ascending: true }]);
}

function entera_(nombre, filas) {
  var cab = TABLAS[nombre], hoja = SpreadsheetApp.getActive().getSheetByName(nombre), n = hoja.getLastRow() - 1;
  if (n > 0) hoja.getRange(2, 1, n, cab.length).clearContent();
  agregar_(hoja, cab, filas.map(function (f) { return renglon_(cab, f); }));
}

function dia_(x) { return x instanceof Date ? Utilities.formatDate(x, SpreadsheetApp.getActive().getSpreadsheetTimeZone(), 'yyyy-MM-dd') : String(x); }

/* un texto que empieza como fórmula se guarda como texto */
function celda_(x) {
  if (typeof x === 'number') return x;
  x = String(x === null || x === undefined ? '' : x).slice(0, 5000);
  return /^[=+\-@']/.test(x) ? "'" + x : x;
}

function preparar_() {
  var libro = SpreadsheetApp.getActive(), hoja = libro.getSheetByName(DATOS);
  Object.keys(TABLAS).forEach(function (t, i) {
    if (libro.getSheetByName(t)) return;
    var h = libro.insertSheet(t, i), cab = TABLAS[t];
    if (h.getMaxColumns() < cab.length) h.insertColumnsAfter(h.getMaxColumns(), cab.length - h.getMaxColumns());
    h.getRange(1, 1, 1, cab.length).setValues([cab]).setFontWeight('bold').setBackground('#14146b').setFontColor('#ffffff').setWrap(true);
    h.setFrozenRows(1);
    h.setFrozenColumns(1);
    cab.forEach(function (c, j) {
      h.getRange(2, j + 1, h.getMaxRows() - 1, 1).setNumberFormat(j === 0 ? 'dd/mm/yyyy' : TEXTO.indexOf(c) >= 0 ? '@' : SIN_DECIMALES.indexOf(c) >= 0 ? '0' : MONTO);
      h.setColumnWidth(j + 1, ANCHAS.indexOf(c) >= 0 ? 280 : 125);
    });
  });
  if (hoja) return hoja;
  hoja = libro.insertSheet(DATOS, libro.getSheets().length);
  if (hoja.getMaxColumns() < 3 + PARTES) hoja.insertColumnsAfter(hoja.getMaxColumns(), 3 + PARTES - hoja.getMaxColumns());
  hoja.getRange(1, 1, 1, 4).setValues([['clave', 'versión', 'actualizado', 'contenido (no editar)']]);
  hoja.getRange(1, 1, hoja.getMaxRows(), 1).setNumberFormat('@');
  hoja.getRange(1, 4, hoja.getMaxRows(), PARTES).setNumberFormat('@');
  hoja.protect().setDescription('Datos de la página de cierre de caja. No editar a mano.').setWarningOnly(true);
  hoja.hideSheet();
  return hoja;
}
