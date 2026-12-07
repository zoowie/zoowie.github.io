/**
 * Mis Finanzas: puente entre la app y esta hoja de Google (en los dos sentidos), más avisos diarios al celular.
 * Pégalo en Extensiones > Apps Script de la hoja "Control Finanzas".
 *
 * 1) Define tu clave y tu tema de ntfy. Recomendado: Configuración del proyecto (engranaje) >
 *    Propiedades de la secuencia de comandos > agrega CLAVE y NTFY_TEMA. Así no quedan escritas en el código.
 *    También puedes cambiarlas en las dos constantes de abajo.
 *    Si la hoja está vacía, el script crea solo las pestañas "Movimientos" y "Resumen".
 * 2) Implementar > Nueva implementación > Aplicación web
 *    (Ejecutar como: yo / Quién tiene acceso: cualquier usuario). Copia la URL que termina en /exec.
 * 3) El aviso diario de las 8:00 se instala solo en la primera sincronización. Los avisos llegan a tu correo
 *    (y a ntfy si defines NTFY_TEMA, que es opcional).
 */

const CLAVE_POR_DEFECTO = 'CAMBIA-ESTA-CLAVE';               // la misma que pegas en Ajustes de la app
const NTFY_TEMA_POR_DEFECTO = 'mis-finanzas-CAMBIA-ESTE-TEMA'; // tema privado de ntfy: largo y difícil de adivinar
const TZ = 'America/Lima';
const HORA_AVISO = 8;                             // hora del aviso diario (Lima)
const CATEGORIAS_CUOTA = ['Deudas', 'Servicios', 'Suscripciones'];
const ULTIMA_FILA = 1000;                         // la tabla Movimientos va de la fila 5 a la 1000
const ENCABEZADOS = ['ID', 'Fecha', 'Tipo', 'Categoría', 'Descripción', 'Monto (S/)', 'Estado', 'Monto US$', 'Tipo de cambio', 'Serie / deuda'];

function prop(nombre, porDefecto) {
  try {
    const v = PropertiesService.getScriptProperties().getProperty(nombre);
    if (v) return String(v).trim();
  } catch (err) {}
  return porDefecto;
}
function clave() { const c = prop('CLAVE', CLAVE_POR_DEFECTO); return c === 'CAMBIA-ESTA-CLAVE' ? '' : c; }
function temaNtfy() { const t = prop('NTFY_TEMA', NTFY_TEMA_POR_DEFECTO); return t === 'mis-finanzas-CAMBIA-ESTE-TEMA' ? '' : t; }

function doGet() {
  return ContentService.createTextOutput('Mis Finanzas: script activo');
}

function doPost(e) {
  let body;
  try { body = JSON.parse(e.postData.contents); } catch (err) { return salida({ ok: false, error: 'json' }); }
  const k = clave();
  if (!k) return salida({ ok: false, error: 'nokey' });
  if (!body || typeof body.token !== 'string' || body.token !== k) return salida({ ok: false, error: 'auth' });
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    if (body.action === 'ping') {
      if (!temaNtfy()) return salida({ ok: false, error: 'nontfy' });
      avisar('Prueba de aviso', 'Los avisos de Mis Finanzas funcionan.', 3);
      return salida({ ok: true });
    }
    if (body.action === 'sync') {
      sincronizar(body);
      asegurarAvisoDiario();
      if (typeof body.state === 'string') guardarEstado(body.state, Number(body.ts) || Date.now());
      return salida({ ok: true });
    }
    if (body.action === 'load') {
      const e = leerEstado();
      if (e.state) return salida({ ok: true, ts: e.ts, state: e.state });
      // Sin copia completa (por ejemplo, tras restaurar una versión de la hoja): se envían las filas para reconstruir.
      return salida(Object.assign({ ok: true, ts: 0, state: '' }, leerFilas()));
    }
    return salida({ ok: false, error: 'accion' });
  } catch (err) {
    return salida({ ok: false, error: String(err && err.message || err).slice(0, 80) });
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

function salida(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function aFecha(s) {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(s));
  if (!m) throw new Error('fecha');
  return new Date(+m[1], +m[2] - 1, +m[3]);
}

// Crea las pestañas que falten para que funcione con una hoja nueva y vacía.
// Si ya existen (por ejemplo, la plantilla "Control Finanzas"), no las toca.
function prepararHojas(ss) {
  let mov = ss.getSheetByName('Movimientos');
  if (!mov) {
    mov = ss.insertSheet('Movimientos');
    mov.getRange('A1').setValue('Movimientos (los escribe la app Mis Finanzas; no edites aquí)');
    mov.getRange(4, 1, 1, ENCABEZADOS.length).setValues([ENCABEZADOS]).setFontWeight('bold');
    mov.setFrozenRows(4);
  }
  let res = ss.getSheetByName('Resumen');
  if (!res) {
    res = ss.insertSheet('Resumen');
    res.getRange('B3:B4').setValues([['Saldo inicial'], ['Mes de inicio']]);
    res.getRange('C4').setNumberFormat('mmm yyyy');
    res.getRange('B31').setValue('Categoría').setFontWeight('bold');
    res.getRange('F31').setValue('Presupuesto mensual').setFontWeight('bold');
  }
  return { mov: mov, res: res };
}

function sincronizar(b) {
  const ss = SpreadsheetApp.getActive();
  const h = prepararHojas(ss);
  const mov = h.mov, res = h.res;
  const filas = Array.isArray(b.rows) ? b.rows : [];
  const n = filas.length;
  if (n > ULTIMA_FILA - 5) throw new Error('big');

  // Si la hoja tiene listas desplegables estrictas (por ejemplo Categoría solo con categorías de gasto),
  // un ingreso como "Sueldo" sería rechazado y la fila quedaría a medias. Se pasan a modo "solo advertir".
  relajarValidaciones(mov);

  // Lo que había antes, para avisar por correo solo de lo nuevo o de lo que pasó a Real.
  const antes = leerAnteriores(mov);
  // Protección: nunca vaciar una hoja con datos, salvo que el usuario haya borrado todo a propósito en la app.
  if (!n && Object.keys(antes).length && !b.borrar) throw new Error('vacio');

  // Columnas de texto: ID, Descripción, Serie (así un "=" o un número no se interpreta)
  ['A', 'E', 'J'].forEach(c => mov.getRange(c + '5:' + c + ULTIMA_FILA).setNumberFormat('@'));
  mov.getRange('B5:B' + ULTIMA_FILA).setNumberFormat('dd/mm/yyyy');

  if (n) {
    const vals = filas.map(r => [r[0], aFecha(r[1]), r[2], r[3], r[4], r[5], r[6], r[7], r[8], r[9]]);
    mov.getRange(5, 1, n, 10).setValues(vals);
  }
  const resto = ULTIMA_FILA - (5 + n) + 1;
  if (resto > 0) mov.getRange(5 + n, 1, resto, 10).clearContent();

  // Resumen: solo las celdas de entrada (saldo inicial, mes de inicio, categorías, presupuestos)
  res.getRange('C3').setValue(Number(b.s0) || 0);
  if (b.first) { const f = aFecha(b.first); res.getRange('C4').setValue(new Date(f.getFullYear(), f.getMonth(), 1)); }
  const cats = (b.cats || []).slice(0, 12);
  const lims = (b.lims || []).slice(0, 12);
  while (cats.length < 12) { cats.push(''); lims.push(''); }
  res.getRange('B32:B43').setValues(cats.map(c => [c]));
  res.getRange('F32:F43').setValues(lims.map(l => [l]));

  try { correoCambios(antes, filas); } catch (err) {}
}

function leerFilas() {
  const ss = SpreadsheetApp.getActive(), mov = ss.getSheetByName('Movimientos'), res = ss.getSheetByName('Resumen');
  const o = { rows: [], s0: 0, cats: [], lims: [] };
  if (mov) {
    const ult = Math.min(mov.getLastRow(), ULTIMA_FILA);
    if (ult >= 5) o.rows = mov.getRange(5, 1, ult - 4, 10).getValues().filter(r => r[0] !== '').map(r => {
      const f = r[1] instanceof Date ? Utilities.formatDate(r[1], TZ, 'yyyy-MM-dd') : String(r[1]);
      return [String(r[0]), f, r[2], r[3], r[4], Number(r[5]) || 0, r[6], r[7], r[8], r[9]];
    });
  }
  if (res) {
    o.s0 = Number(res.getRange('C3').getValue()) || 0;
    o.cats = res.getRange('B32:B43').getValues().map(r => String(r[0]));
    o.lims = res.getRange('F32:F43').getValues().map(r => r[0]);
  }
  return o;
}

function leerAnteriores(mov) {
  const m = {};
  const ult = Math.min(mov.getLastRow(), ULTIMA_FILA);
  if (ult < 5) return m;
  mov.getRange(5, 1, ult - 4, 7).getValues().forEach(r => { if (r[0] !== '') m[String(r[0])] = String(r[6]); });
  return m;
}

/* ---------- Avisos por correo ----------
 * Llegan al correo de la cuenta dueña del script (tú). Para usar otro correo agrega la propiedad CORREO;
 * para apagarlos agrega CORREO_AVISOS = no. Gmail gratuito permite unos 100 correos al día desde scripts. */
function correoDestino() {
  if (prop('CORREO_AVISOS', 'si').toLowerCase() === 'no') return '';
  let c = prop('CORREO', '');
  if (!c) { try { c = Session.getEffectiveUser().getEmail(); } catch (err) {} }
  return c || '';
}
function soles(n) { return 'S/ ' + (Number(n) || 0).toFixed(2); }
function fechaCorta(iso) { const p = String(iso).split('-'); return p.length === 3 ? p[2] + '/' + p[1] + '/' + p[0] : String(iso); }
function enviarCorreo(asunto, lineas) {
  const to = correoDestino();
  if (!to || !lineas.length) return;
  const html = '<div style="font-family:Arial,sans-serif;font-size:14px"><p><b>' + esc(asunto) + '</b></p><ul>' +
    lineas.map(l => '<li>' + esc(l) + '</li>').join('') + '</ul><p style="color:#6a7686;font-size:12px">Mis Finanzas</p></div>';
  MailApp.sendEmail({ to: to, subject: 'Mis Finanzas: ' + asunto, body: lineas.join('\n'), htmlBody: html });
}
function esc(s) { return String(s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[c]); }

function correoCambios(antes, filas) {
  const primeraVez = !Object.keys(antes).length && filas.length > 20; // no inundar el correo al conectar una hoja vacía con muchos datos
  if (primeraVez) return;
  const nuevos = [], hechos = [];
  filas.forEach(r => {
    const id = String(r[0]), previo = antes[id];
    const txt = r[2] + ' · ' + r[3] + ' · ' + (r[4] || r[3]) + ' · ' + soles(r[5]) + ' · ' + fechaCorta(r[1]);
    if (previo === undefined) nuevos.push((r[6] === 'Real' ? '' : 'Planeado: ') + txt);
    else if (previo === 'Planeado' && r[6] === 'Real') hechos.push((r[2] === 'Ingreso' ? 'Cobrado: ' : 'Pagado: ') + txt);
  });
  const L = nuevos.concat(hechos);
  if (!L.length) return;
  const ing = filas.filter(r => antes[String(r[0])] === undefined && r[2] === 'Ingreso').length;
  const gas = nuevos.length - ing;
  const partes = [];
  if (ing) partes.push(ing + (ing > 1 ? ' ingresos nuevos' : ' ingreso nuevo'));
  if (gas) partes.push(gas + (gas > 1 ? ' gastos nuevos' : ' gasto nuevo'));
  if (hechos.length) partes.push(hechos.length + (hechos.length > 1 ? ' pagos o cobros registrados' : ' pago o cobro registrado'));
  const lineas = L.slice(0, 15);
  if (L.length > 15) lineas.push('y ' + (L.length - 15) + ' más');
  enviarCorreo(partes.join(', '), lineas);
}

// Instala solo el aviso diario de las 8:00 si todavía no existe (así no hay que ejecutarlo a mano).
function asegurarAvisoDiario() {
  try {
    const p = PropertiesService.getScriptProperties();
    if (p.getProperty('AVISO_INSTALADO') === '1') return;
    if (!ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'avisoDiario')) instalarAvisoDiario();
    p.setProperty('AVISO_INSTALADO', '1');
  } catch (err) {}
}

function relajarValidaciones(mov) {
  for (let c = 1; c <= 10; c++) {
    const regla = mov.getRange(5, c).getDataValidation();
    if (regla && !regla.getAllowInvalid()) {
      mov.getRange(5, c, ULTIMA_FILA - 4, 1).setDataValidation(regla.copy().setAllowInvalid(true).build());
    }
  }
}

/* ---------- Copia completa de los datos de la app ----------
 * Para que la app muestre lo mismo en Safari, Chrome, Edge o en otro dispositivo, la hoja guarda
 * una copia completa (en una pestaña oculta "_app"). Al abrir la app en un navegador nuevo, se carga desde aquí.
 * A1 = fecha (ms) de la última versión; A2 en adelante = los datos en trozos de 40 000 caracteres. */
const TROZO = 40000;
function hojaEstado(crear) {
  const ss = SpreadsheetApp.getActive();
  let h = ss.getSheetByName('_app');
  if (!h && crear) { h = ss.insertSheet('_app'); try { h.hideSheet(); } catch (err) {} }
  return h;
}
function guardarEstado(estado, ts) {
  const h = hojaEstado(true);
  const partes = [];
  for (let i = 0; i < estado.length; i += TROZO) partes.push([estado.slice(i, i + TROZO)]);
  h.getRange('A:A').clearContent();
  h.getRange(1, 1).setValue(String(ts));
  if (partes.length) h.getRange(2, 1, partes.length, 1).setNumberFormat('@').setValues(partes);
}
function leerEstado() {
  const h = hojaEstado(false);
  if (!h) return { ts: 0, state: '' };
  const ult = h.getLastRow();
  if (ult < 2) return { ts: 0, state: '' };
  const ts = Number(h.getRange(1, 1).getValue()) || 0;
  const state = h.getRange(2, 1, ult - 1, 1).getValues().map(r => String(r[0])).join('');
  return { ts: ts, state: state };
}

/* ---------- Avisos ---------- */

function avisar(titulo, mensaje, prioridad) {
  const tema = temaNtfy();
  if (!tema) return;
  UrlFetchApp.fetch('https://ntfy.sh', {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify({ topic: tema, title: titulo, message: mensaje, priority: prioridad || 3, tags: ['moneybag'] }),
    muteHttpExceptions: true
  });
}

// Cada mañana: cuotas de deudas, servicios o suscripciones y también ingresos planificados
// que vencen hoy, mañana o ya vencieron. Llega por correo (y por ntfy si está configurado).
function avisoDiario() {
  const mov = SpreadsheetApp.getActive().getSheetByName('Movimientos');
  if (!mov) return;
  const ult = mov.getLastRow();
  if (ult < 5) return;
  const datos = mov.getRange(5, 1, ult - 4, 10).getValues();
  const hoy = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
  const t0 = aFecha(hoy).getTime();
  const pend = [];
  datos.forEach(r => {
    if (r[6] !== 'Planeado' || !(r[1] instanceof Date)) return;
    const esCuota = r[2] === 'Gasto' && CATEGORIAS_CUOTA.indexOf(r[3]) >= 0, esIngreso = r[2] === 'Ingreso';
    if (!esCuota && !esIngreso) return;
    const f = Utilities.formatDate(r[1], TZ, 'yyyy-MM-dd');
    const dias = Math.round((aFecha(f).getTime() - t0) / 864e5);
    if (dias <= 1) pend.push({ dias: dias, desc: r[4] || r[3], monto: Number(r[5]) || 0, ing: esIngreso });
  });
  if (!pend.length) return;
  pend.sort((a, b) => a.dias - b.dias);
  const cuando = p => p.ing ? (p.dias < 0 ? 'Cobro atrasado' : p.dias === 0 ? 'Cobras hoy' : 'Cobras mañana')
                            : (p.dias < 0 ? 'Vencida' : p.dias === 0 ? 'Vence hoy' : 'Vence mañana');
  const lineas = pend.slice(0, 15).map(p => cuando(p) + ' · ' + p.desc + ' · ' + soles(p.monto));
  if (pend.length > 15) lineas.push('y ' + (pend.length - 15) + ' más');
  const nc = pend.filter(p => !p.ing).length, ni = pend.length - nc;
  const asunto = [nc ? nc + (nc > 1 ? ' pagos pendientes' : ' pago pendiente') : '', ni ? ni + (ni > 1 ? ' cobros planificados' : ' cobro planificado') : ''].filter(Boolean).join(' y ');
  try { enviarCorreo(asunto, lineas); } catch (err) {}
  avisar(asunto.charAt(0).toUpperCase() + asunto.slice(1), lineas.slice(0, 8).join('\n'), pend[0].dias <= 0 ? 4 : 3);
}

function instalarAvisoDiario() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'avisoDiario').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('avisoDiario').timeBased().everyDays(1).atHour(HORA_AVISO).inTimezone(TZ).create();
}
