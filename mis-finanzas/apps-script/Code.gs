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
 * 3) El aviso diario de las 9:00 se instala solo en la primera sincronización. Los avisos llegan a tu correo
 *    (y a ntfy si defines NTFY_TEMA, que es opcional).
 */

const CLAVE_POR_DEFECTO = 'CAMBIA-ESTA-CLAVE';               // la misma que pegas en Ajustes de la app
const NTFY_TEMA_POR_DEFECTO = 'mis-finanzas-CAMBIA-ESTE-TEMA'; // tema privado de ntfy: largo y difícil de adivinar
const TZ = 'America/Lima';
const HORA_AVISO = 9;                             // hora del aviso diario (Lima)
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

// Lectura por GET (JSONP): la app carga esta respuesta como un <script>, que el iPhone recibe sin problemas
// aunque la respuesta de un POST (que Google redirige) a veces no le llega. Solo permite leer (load / ver).
function doGet(e) {
  const p = (e && e.parameter) || {};
  if (!p.cb) return ContentService.createTextOutput('Mis Finanzas: script activo');
  const cb = String(p.cb).replace(/[^A-Za-z0-9_$]/g, '').slice(0, 40) || 'cb';
  let body = null;
  try { body = JSON.parse(p.q || ''); } catch (err) {}
  const o = !body ? { ok: false, error: 'json' } : (body.action === 'load' || body.action === 'ver') ? atender(body) : { ok: false, error: 'accion' };
  return ContentService.createTextOutput(cb + '(' + JSON.stringify(o) + ')').setMimeType(ContentService.MimeType.JAVASCRIPT);
}

function doPost(e) {
  let body;
  try { body = JSON.parse(e.postData.contents); } catch (err) { return salida({ ok: false, error: 'json' }); }
  return salida(atender(body));
}

function atender(body) {
  const k = clave();
  if (!k) return { ok: false, error: 'nokey' };
  if (!body || typeof body.token !== 'string' || body.token !== k) return { ok: false, error: 'auth' };
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    if (body.action === 'ping') {
      if (!temaNtfy()) return { ok: false, error: 'nontfy' };
      avisar('Prueba de aviso', 'Los avisos de Mis Finanzas funcionan.', 3);
      return { ok: true };
    }
    if (body.action === 'sync') {
      sincronizar(body);
      asegurarAvisoDiario();
      if (typeof body.state === 'string') guardarEstado(body.state, Number(body.ts) || Date.now());
      return { ok: true };
    }
    if (body.action === 'ver') return { ok: true, ts: leerEstado().ts };
    if (body.action === 'load') {
      const e = leerEstado();
      let pend = [];
      try { pend = pendientes(); } catch (err) {}
      if (e.state) return { ok: true, ts: e.ts, state: e.state, pend: pend };
      // Sin copia completa (por ejemplo, tras restaurar una versión de la hoja): se envían las filas para reconstruir.
      return Object.assign({ ok: true, ts: 0, state: '', pend: pend }, leerFilas());
    }
    return { ok: false, error: 'accion' };
  } catch (err) {
    return { ok: false, error: String(err && err.message || err).slice(0, 80) };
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

// Instala solo el aviso diario de las 9:00 si todavía no existe (así no hay que ejecutarlo a mano).
function asegurarAvisoDiario() {
  try {
    const p = PropertiesService.getScriptProperties();
    if (p.getProperty('AVISO_INSTALADO') !== '1') {
      if (!ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'avisoDiario')) instalarAvisoDiario();
      p.setProperty('AVISO_INSTALADO', '1');
    }
  } catch (err) {}
  try { if (tgToken() && prop('TG_INSTALADO', '') !== '1') instalarTelegram(); } catch (err) {}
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
  try { tgRecordatorio(false); } catch (err) {}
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

/* ---------- Bot de Telegram: recordatorio de pagos con respuestas ----------
 * 1) En Telegram, @BotFather > /newbot. Copia el token.
 * 2) Propiedades de la secuencia de comandos > agrega TELEGRAM_TOKEN con ese token (nunca lo pegues en el código).
 * 3) Ejecuta una vez instalarTelegram (o abre la app: se instala sola en la siguiente sincronización).
 * 4) Escríbele /start a tu bot. Ese chat queda vinculado y el bot no responde a nadie más.
 * El bot revisa tus respuestas cada minuto. Lo que marques ("Ya pagué" o un abono) se guarda en la hoja y en la app,
 * igual que si lo hicieras desde la app. Nunca borra movimientos. */
const HORAS_REPASO = [14, 20]; // si respondes "No, todavía no" o no respondes, te vuelve a escribir a estas horas (Lima)
const NO_PARCIAL = ['Servicios']; // igual que en la app: en Servicios no hay pago parcial

function tgToken() { return prop('TELEGRAM_TOKEN', ''); }
function tgChat() { return prop('TELEGRAM_CHAT', ''); }
function tgHoy() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }
function tgHora() { return Number(Utilities.formatDate(new Date(), TZ, 'H')) || 0; }
function r2(x) { return Math.round(x * 100) / 100; }
function tgHoraTexto(h) { return (h % 12 || 12) + ':00 ' + (h < 12 ? 'a. m.' : 'p. m.'); }
// La siguiente hora de repaso después de la hora actual (o 0 si ya no hay más hoy).
function tgSiguienteRepaso() { const h = tgHora(); return HORAS_REPASO.filter(x => x > h)[0] || 0; }

function tgApi(metodo, datos) {
  const t = tgToken();
  if (!t) return null;
  try {
    const r = UrlFetchApp.fetch('https://api.telegram.org/bot' + t + '/' + metodo, {
      method: 'post', contentType: 'application/json', payload: JSON.stringify(datos || {}), muteHttpExceptions: true
    });
    return JSON.parse(r.getContentText());
  } catch (err) { return null; }
}
function tgEnviar(texto, botones) {
  const chat = tgChat();
  if (!chat) return null;
  const d = { chat_id: chat, text: texto };
  if (botones) d.reply_markup = { inline_keyboard: botones };
  const r = tgApi('sendMessage', d);
  return r && r.ok && r.result ? r.result.message_id : null;
}
function tgQuitarBotones(msgId) {
  if (msgId) tgApi('editMessageReplyMarkup', { chat_id: tgChat(), message_id: msgId, reply_markup: { inline_keyboard: [] } });
}

function tgConv() {
  try { const c = JSON.parse(prop('TG_CONV', '{}')); if (c && typeof c === 'object') return c; } catch (err) {}
  return {};
}
function tgGuardarConv(c) { PropertiesService.getScriptProperties().setProperty('TG_CONV', JSON.stringify(c)); }

// Los datos completos de la app (pestaña oculta _app), si existen.
function tgEstadoApp() {
  const e = leerEstado();
  if (!e.state) return null;
  try { const st = JSON.parse(e.state); return st && Array.isArray(st.mov) ? st : null; } catch (err) { return null; }
}

// modo 'pago': gastos "Planeado" de Deudas, Servicios o Suscripciones con fecha de hoy o anterior.
// modo 'cobro': los 3 ingresos "Planeado" más próximos (atrasados primero), sin contar el sueldo.
function tgPendientes(modo) {
  const cobro = modo === 'cobro';
  const hoy = tgHoy(), out = [], st = tgEstadoApp();
  if (st) {
    st.mov.forEach(v => {
      const ok = cobro ? v && v.t === 'I' && TG_COBROS_SIN.indexOf(v.c) < 0 : v && v.t === 'G' && !v.ab && CATEGORIAS_CUOTA.indexOf(v.c) >= 0;
      if (ok && v.s === 'P' && (cobro || String(v.d) <= hoy))
        out.push({ id: String(v.id), desc: String(v.x || v.c), cat: v.c, monto: Number(v.m) || 0, fecha: String(v.d), ing: cobro });
    });
  } else {
    const mov = SpreadsheetApp.getActive().getSheetByName('Movimientos');
    const ult = mov ? Math.min(mov.getLastRow(), ULTIMA_FILA) : 0;
    if (ult >= 5) mov.getRange(5, 1, ult - 4, 10).getValues().forEach(r => {
      const ok = cobro ? r[2] === 'Ingreso' && TG_COBROS_SIN.indexOf(r[3]) < 0 : r[2] === 'Gasto' && CATEGORIAS_CUOTA.indexOf(r[3]) >= 0;
      if (r[0] === '' || !ok || r[6] !== 'Planeado' || !(r[1] instanceof Date)) return;
      const f = Utilities.formatDate(r[1], TZ, 'yyyy-MM-dd');
      if (cobro || f <= hoy) out.push({ id: String(r[0]), desc: String(r[4] || r[3]), cat: r[3], monto: Number(r[5]) || 0, fecha: f, ing: cobro });
    });
  }
  out.sort((a, b) => a.fecha < b.fecha ? -1 : a.fecha > b.fecha ? 1 : 0);
  return cobro ? out.slice(0, TG_COBROS_MAX) : out;
}
function tgLinea(p, i) {
  const hoy = tgHoy();
  return (i + 1) + '. ' + p.desc + ': ' + soles(p.monto) + (p.fecha < hoy ? (p.ing ? ' (era para el ' : ' (venció el ') + fechaCorta(p.fecha) + ')' : p.ing ? (p.fecha === hoy ? ' (hoy)' : ' (' + fechaCorta(p.fecha) + ')') : '');
}
function tgTotal(lista) { return soles(lista.reduce((s, p) => s + p.monto, 0)); }

// Marca un pago como hecho, o registra un abono, en la copia de la app y en la tabla Movimientos.
// Solo cambia la fila de ese pago (y agrega la fila del abono); no reescribe ni borra nada más.
function tgAplicar(id, abono) {
  const hoy = tgHoy(), ahora = Date.now();
  const st = tgEstadoApp();
  let nuevo = null, restante = null, desc = '', completo = !(abono > 0);
  if (st) {
    const v = st.mov.find(x => String(x.id) === String(id));
    if (!v || v.s !== 'P') return null;
    desc = String(v.x || v.c);
    if (!completo && abono >= v.m - 0.005) completo = true;
    const fx = st.cfg && st.cfg.fx && Number(st.cfg.fx.r);
    if (completo) {
      v.s = 'R'; v.pa = ahora;
      if (v.u !== undefined && fx) { v.r = fx; v.m = r2(v.u * fx); }
    } else {
      let nid = ahora;
      while (st.mov.some(x => x.id === nid)) nid++;
      nuevo = { id: nid, pid: v.id, g: v.g, n: v.n, t: v.t, c: v.c, a: v.a, d: hoy, m: r2(abono), s: 'R', x: desc + ' · abono', ab: true };
      if (v.u !== undefined && fx) { nuevo.r = fx; nuevo.u = r2(abono / fx); v.r = fx; v.u = r2(v.u - nuevo.u); v.m = r2(v.u * fx); }
      else v.m = r2(v.m - abono);
      st.mov.push(nuevo);
      restante = v.m;
    }
    st.ts = ahora;
    guardarEstado(JSON.stringify(st), ahora);
  }
  const mov = SpreadsheetApp.getActive().getSheetByName('Movimientos');
  const ult = mov ? Math.min(mov.getLastRow(), ULTIMA_FILA) : 0;
  let fila = 0, datos = null;
  if (ult >= 5) {
    const ids = mov.getRange(5, 1, ult - 4, 1).getValues();
    for (let i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(id)) { fila = i + 5; break; }
  }
  if (fila) {
    datos = mov.getRange(fila, 1, 1, 10).getValues()[0];
    if (!st) {
      if (datos[6] !== 'Planeado') return null;
      desc = String(datos[4] || datos[3]);
      if (!completo && abono >= Number(datos[5]) - 0.005) completo = true;
      if (!completo) { restante = r2(Number(datos[5]) - abono); nuevo = { id: ahora, d: hoy, m: r2(abono), c: datos[3], x: desc + ' · abono', n: datos[9] }; }
    }
    if (completo) mov.getRange(fila, 7).setValue('Real');
    else mov.getRange(fila, 6).setValue(restante);
    if (st) { const v = st.mov.find(x => String(x.id) === String(id)); mov.getRange(fila, 6).setValue(v.m); if (v.u !== undefined) mov.getRange(fila, 8, 1, 2).setValues([[v.u, v.r]]); }
    if (nuevo && ult < ULTIMA_FILA) {
      mov.getRange(ult + 1, 1, 1, 10).setValues([[String(nuevo.id), aFecha(hoy), 'Gasto', nuevo.c, nuevo.x, nuevo.m, 'Real',
        nuevo.u !== undefined ? nuevo.u : '', nuevo.u !== undefined ? nuevo.r : '', String(nuevo.n || '')]]);
    }
  } else if (!st) return null;
  return { desc: desc, completo: completo, restante: restante };
}

// Mensaje 1: el recordatorio. repaso = true para los de la tarde y la noche.
function tgRecordatorio(repaso) {
  if (!tgToken() || !tgChat()) return false;
  const pend = tgPendientes(), hoy = tgHoy();
  const c = tgConv();
  if (repaso && !(c.fecha === hoy && ((c.paso === 'pregunta' && (c.modo || 'pago') === 'pago') || c.espera))) return false;
  if (!pend.length) return false;
  tgQuitarBotones(c.msg);
  const h = tgHora(), saludo = h < 12 ? 'Buenos días.' : h < 19 ? 'Buenas tardes.' : 'Buenas noches.';
  const texto = saludo + ' Recuerda que tienes pendientes estos pagos:\n\n' + pend.map(tgLinea).join('\n') +
    '\n\nTotal: ' + tgTotal(pend) + '\n\n¿Realizaste algún pago?';
  const msg = tgEnviar(texto, [[{ text: 'Sí', callback_data: 'si' }, { text: 'No, todavía no', callback_data: 'no' }]]);
  tgGuardarConv({ paso: 'pregunta', modo: 'pago', fecha: hoy, repaso: !!repaso, msg: msg, sel: [] });
  return true;
}
// /cobros: los 3 cobros planificados más próximos (sin el sueldo) para marcarlos como recibidos.
function tgCobros() {
  const pend = tgPendientes('cobro'), c = tgConv(), hoy = tgHoy();
  if (!pend.length) { tgEnviar('No tienes cobros planificados (aparte del sueldo) ✅'); return; }
  tgQuitarBotones(c.msg);
  const msg = tgEnviar('Tus próximos cobros (sin contar el sueldo):\n\n' + pend.map(tgLinea).join('\n') + '\n\nTotal: ' + tgTotal(pend) + '\n\n¿Ya recibiste alguno?',
    [[{ text: 'Sí', callback_data: 'si' }, { text: 'No, todavía no', callback_data: 'no' }]]);
  tgGuardarConv({ paso: 'pregunta', modo: 'cobro', fecha: hoy, msg: msg, sel: [], espera: c.fecha === hoy && !!c.espera });
}
function repasoTelegram() { try { tgRecordatorio(true); } catch (err) {} }

// Mensaje 2: elegir cuáles pagaste (casillas).
function tgBotonesSeleccion(pend, sel) {
  const filas = pend.map((p, i) => [{ text: (sel.indexOf(p.id) >= 0 ? '✅ ' : '⬜ ') + (i + 1) + '. ' + p.desc + ' · ' + soles(p.monto), callback_data: 't:' + p.id }]);
  filas.push([{ text: 'Todos', callback_data: 'todos' }, { text: 'Listo', callback_data: 'ok' }]);
  return filas;
}
function tgElegir(c) {
  const cobro = c.modo === 'cobro', pend = tgPendientes(c.modo);
  if (!pend.length) return tgFin(c);
  if (pend.length === 1) return cobro ? tgPagado(c, tgAplicar(pend[0].id)) : tgPreguntarTipo(c, pend[0]);
  c.paso = 'elegir'; c.sel = [];
  c.msg = tgEnviar(cobro ? '¿Cuáles recibiste? Marca uno o varios y toca "Listo".'
    : '¿Cuáles pagaste? Marca uno o varios y toca "Listo".\nSi marcas más de uno, se registran como pago completo.', tgBotonesSeleccion(pend, []));
  tgGuardarConv(c);
}
// Mensaje 3: un solo pago, ¿completo o parcial?
function tgPreguntarTipo(c, p) {
  c.paso = 'tipo'; c.id = p.id; c.sel = [];
  const parcial = NO_PARCIAL.indexOf(p.cat) < 0;
  const botones = [[{ text: 'Pago completo', callback_data: 'comp' }].concat(parcial ? [{ text: 'Pago parcial', callback_data: 'parc' }] : [])];
  c.msg = tgEnviar(p.desc + ' (' + soles(p.monto) + '). ¿Cómo lo pagaste?' + (parcial ? '' : '\nEn Servicios solo se registra el pago completo.'), botones);
  tgGuardarConv(c);
}
// Mensaje 4: ¿otro pago? (o cierre si ya no queda nada)
function tgSiguiente(c) {
  const pend = tgPendientes(c.modo);
  if (!pend.length) return tgFin(c);
  c.paso = 'otro'; c.id = ''; c.sel = [];
  c.msg = tgEnviar(c.modo === 'cobro' ? '¿Recibiste otro cobro?' : '¿Realizaste otro pago?', [[{ text: 'Sí', callback_data: 'si' }, { text: 'No', callback_data: 'otro_no' }]]);
  tgGuardarConv(c);
}
// Mensaje 5: cierre.
function tgFin(c) {
  const pend = tgPendientes(c.modo);
  if (c.modo === 'cobro') {
    c.paso = ''; c.id = ''; c.sel = []; c.msg = null; c.modo = 'pago';
    if (!pend.length) tgEnviar('¡Listo! No te quedan cobros planificados (aparte del sueldo) 🎉');
    else tgEnviar('Gracias. Tus próximos cobros:\n\n' + pend.map(tgLinea).join('\n') + '\n\nTotal: ' + tgTotal(pend) + '\n\nEscribe /cobros cuando lo recibas.');
    tgGuardarConv(c);
    return;
  }
  c.paso = ''; c.id = ''; c.sel = []; c.msg = null; c.espera = false;
  if (!pend.length) tgEnviar('¡Gracias! No te queda nada pendiente para hoy 🎉');
  else tgEnviar('Gracias. Te queda pendiente:\n\n' + pend.map(tgLinea).join('\n') + '\n\nTotal: ' + tgTotal(pend) +
    '\n\nMañana a las ' + tgHoraTexto(HORA_AVISO) + ' te lo vuelvo a recordar.');
  tgGuardarConv(c);
}
function tgPagado(c, r) {
  if (c.modo === 'cobro') {
    tgEnviar(r ? 'Listo, marqué ' + r.desc + ' como cobrado en tu app ✅' : 'Ese cobro ya estaba registrado o ya no existe en tu app.');
    return tgSiguiente(c);
  }
  if (!r) tgEnviar('Ese pago ya estaba registrado o ya no existe en tu app.');
  else if (r.completo) tgEnviar('Listo, marqué ' + r.desc + ' como pagado en tu app ✅');
  else tgEnviar('Registré un abono en ' + r.desc + '. Te quedan ' + soles(r.restante) + ' de este pago ✅');
  tgSiguiente(c);
}
function tgMonto(t) {
  const s = String(t).replace(/s\/|soles|sol/gi, '').replace(/\s/g, '');
  const m = /^(\d{1,7})(?:[.,](\d{1,2}))?$/.exec(s);
  return m ? Number(m[1] + '.' + (m[2] || '0')) : NaN;
}

/* ---------- Comandos de consulta y registro ---------- */
const TG_AYUDA = 'Comandos:\n/pagos: pagos de hoy y vencidos\n/cobros: tus 3 próximos cobros (sin el sueldo)\n/semana: pagos y cobros de los próximos 7 días (llega solo cada lunes a las ' + tgHoraTexto(HORA_AVISO) + ')\n/ingreso: registrar un ingreso con una captura o escribiéndolo (ej. 50 Juan Yape)\nTambién puedes mandarme una captura de un yapeo o plin cuando quieras.';
const TG_COMANDOS = [
  { command: 'pagos', description: 'Pagos de hoy y vencidos' },
  { command: 'cobros', description: 'Tus 3 próximos cobros (sin el sueldo)' },
  { command: 'semana', description: 'Pagos y cobros de los próximos 7 días' },
  { command: 'ingreso', description: 'Registrar un ingreso (captura o texto)' },
  { command: 'ayuda', description: 'Ver los comandos' }
];
const TG_COBROS_MAX = 3;                  // /cobros muestra los 3 más próximos
const TG_COBROS_SIN = ['Sueldo'];         // categorías que /cobros no muestra
const TG_DIAS = ['Dom', 'Lun', 'Mar', 'Mié', 'Jue', 'Vie', 'Sáb'];

// Todos los movimientos y el saldo inicial: de la copia de la app o, si no existe, de las hojas.
function tgDatos() {
  const st = tgEstadoApp();
  if (st) return { st: st, mov: st.mov.filter(Boolean), s0: Number(st.cfg && st.cfg.s0) || 0 };
  const ss = SpreadsheetApp.getActive(), mov = ss.getSheetByName('Movimientos'), res = ss.getSheetByName('Resumen');
  const out = [], ult = mov ? Math.min(mov.getLastRow(), ULTIMA_FILA) : 0;
  if (ult >= 5) mov.getRange(5, 1, ult - 4, 10).getValues().forEach(r => {
    if (r[0] === '' || !(r[1] instanceof Date)) return;
    out.push({ id: String(r[0]), t: r[2] === 'Ingreso' ? 'I' : 'G', c: r[3], x: String(r[4] || r[3]), m: Number(r[5]) || 0, s: r[6] === 'Real' ? 'R' : 'P', d: Utilities.formatDate(r[1], TZ, 'yyyy-MM-dd') });
  });
  return { st: null, mov: out, s0: res ? Number(res.getRange('C3').getValue()) || 0 : 0 };
}
function tgSumarDias(iso, n) { const f = aFecha(iso); return Utilities.formatDate(new Date(f.getFullYear(), f.getMonth(), f.getDate() + n), TZ, 'yyyy-MM-dd'); }

// Cada lunes a la hora del aviso: el resumen de la semana (lo mismo que /semana).
function semanaTelegram() { try { if (tgToken() && tgChat()) tgEnviar(tgSemana()); } catch (err) {} }

// /semana: pagos y cobros planificados de hoy a 6 días más, agrupados por día.
function tgSemana() {
  const D = tgDatos(), hoy = tgHoy(), fin = tgSumarDias(hoy, 6);
  const it = D.mov.filter(v => v.s === 'P' && v.d >= hoy && v.d <= fin).sort((a, b) => a.d < b.d ? -1 : a.d > b.d ? 1 : a.t === b.t ? 0 : a.t === 'I' ? -1 : 1);
  const vencidos = D.mov.filter(v => v.s === 'P' && v.t === 'G' && v.d < hoy && CATEGORIAS_CUOTA.indexOf(v.c) >= 0);
  const L = [];
  if (!it.length) L.push('No tienes pagos ni cobros planificados en los próximos 7 días ✅');
  else {
    L.push('Tus próximos 7 días:');
    let dia = '';
    it.forEach(v => {
      if (v.d !== dia) { dia = v.d; L.push(''); L.push((v.d === hoy ? 'Hoy' : TG_DIAS[aFecha(v.d).getDay()]) + ' ' + fechaCorta(v.d).slice(0, 5)); }
      L.push((v.t === 'I' ? '  + ' : '  − ') + (v.x || v.c) + ': ' + soles(v.m));
    });
    const p = it.filter(v => v.t === 'G').reduce((a, v) => a + v.m, 0), c = it.filter(v => v.t === 'I').reduce((a, v) => a + v.m, 0);
    L.push(''); L.push('Pagos: ' + soles(p) + ' · Cobros: ' + soles(c));
  }
  if (vencidos.length) { L.push(''); L.push('Además tienes ' + vencidos.length + (vencidos.length > 1 ? ' pagos vencidos' : ' pago vencido') + ' (' + soles(vencidos.reduce((a, v) => a + v.m, 0)) + '). Escribe /pagos.'); }
  return L.join('\n');
}

// Procesa una actualización de Telegram (mensaje o botón).
function tgProcesar(u) {
  const chatDueno = tgChat();
  if (u.message && u.message.chat) {
    const chat = String(u.message.chat.id), texto = String(u.message.text || '').trim();
    if (!chatDueno) {
      if (/^\/start\b/.test(texto)) {
        PropertiesService.getScriptProperties().setProperty('TELEGRAM_CHAT', chat);
        tgEnviar('Listo, este chat quedó vinculado a Mis Finanzas. Te escribiré a las ' + tgHoraTexto(HORA_AVISO) + ' los días que tengas pagos por vencer. Escribe /pagos para verlos cuando quieras.');
        try { enviarCorreo('Telegram vinculado', ['Tu bot de Telegram quedó vinculado al chat ' + chat + '. Si no fuiste tú, borra la propiedad TELEGRAM_CHAT del script.']); } catch (err) {}
      }
      return;
    }
    if (chat !== chatDueno) return;
    const c = tgConv();
    try { const n = String((u.message.from && u.message.from.first_name) || '').trim().split(/\s+/)[0]; if (n && n !== prop('TG_NOMBRE', '')) PropertiesService.getScriptProperties().setProperty('TG_NOMBRE', n.charAt(0).toUpperCase() + n.slice(1).toLowerCase()); } catch (err) {}
    if (/^\/(pagos|start)\b/i.test(texto)) {
      if (!tgRecordatorio(false)) tgEnviar('No tienes pagos pendientes para hoy ✅');
      return;
    }
    if (/^\/cobros\b/i.test(texto)) return tgCobros();
    if (/^\/semana\b/i.test(texto)) return tgEnviar(tgSemana());
    if (/^\/(ayuda|help)\b/i.test(texto)) return tgEnviar(TG_AYUDA);
    const esFoto = (Array.isArray(u.message.photo) && u.message.photo.length) || (u.message.document && /^image\//.test(u.message.document.mime_type || ''));
    if ((esFoto || /^\/ingreso\b/i.test(texto)) && tgIngMensaje(u.message)) return;
    if (c.paso === 'monto' && !tgIngEsperaTexto()) {
      const p = tgPendientes().find(x => x.id === c.id);
      if (!p) { tgEnviar('Ese pago ya no está pendiente.'); return tgSiguiente(c); }
      const n = tgMonto(texto);
      if (!(n > 0)) { tgEnviar('No entendí el monto. Escribe solo el número, por ejemplo 120'); return; }
      return tgPagado(c, tgAplicar(p.id, n));
    }
    if (tgIngMensaje(u.message)) return;
    tgEnviar('No entendí ese mensaje.\n\n' + TG_AYUDA);
    return;
  }
  const q = u.callback_query;
  if (!q || !q.message || !q.message.chat) return;
  if (!chatDueno || String(q.message.chat.id) !== chatDueno) return;
  const d = String(q.data || ''), c = tgConv(), msgId = q.message.message_id;
  const activo = msgId === c.msg;
  const responder = txt => tgApi('answerCallbackQuery', txt ? { callback_query_id: q.id, text: txt } : { callback_query_id: q.id });
  if (/^(in_|ic)/.test(d)) return tgIngBoton(d, msgId, responder);
  if (d.indexOf('mt:') === 0) return tgMatchBoton(d, msgId, responder);
  if (!activo && d !== 'si') { responder('Este mensaje ya no está activo. Escribe /pagos para empezar de nuevo.'); tgQuitarBotones(msgId); return; }
  if (d.indexOf('t:') === 0 && c.paso === 'elegir') {
    const id = d.slice(2), i = c.sel.indexOf(id);
    if (i >= 0) c.sel.splice(i, 1); else c.sel.push(id);
    tgGuardarConv(c);
    responder();
    tgApi('editMessageReplyMarkup', { chat_id: chatDueno, message_id: msgId, reply_markup: { inline_keyboard: tgBotonesSeleccion(tgPendientes(c.modo), c.sel) } });
    return;
  }
  responder();
  tgQuitarBotones(msgId);
  if (d === 'si') return tgElegir(c);
  if (d === 'no' && c.paso === 'pregunta' && c.modo === 'cobro') {
    c.paso = ''; c.msg = null; c.modo = 'pago'; tgGuardarConv(c);
    tgEnviar('Entendido. Escribe /cobros cuando lo recibas.');
    return;
  }
  if (d === 'no' && c.paso === 'pregunta') {
    const prox = tgSiguienteRepaso();
    c.paso = ''; c.msg = null; c.espera = !!prox;
    tgGuardarConv(c);
    tgEnviar(prox ? 'Entendido. Te lo recuerdo de nuevo a las ' + tgHoraTexto(prox) + '.' : 'Entendido. Mañana a las ' + tgHoraTexto(HORA_AVISO) + ' te lo vuelvo a recordar.');
    return;
  }
  if ((d === 'ok' || d === 'todos') && c.paso === 'elegir') {
    const cobro = c.modo === 'cobro', pend = tgPendientes(c.modo);
    const ids = d === 'todos' ? pend.map(p => p.id) : c.sel.filter(id => pend.some(p => p.id === id));
    if (!ids.length) { tgEnviar(cobro ? 'No marcaste ningún cobro.' : 'No marcaste ningún pago.'); return tgElegir(c); }
    if (ids.length === 1) return cobro ? tgPagado(c, tgAplicar(ids[0])) : tgPreguntarTipo(c, pend.find(p => p.id === ids[0]));
    const hechos = ids.map(id => tgAplicar(id)).filter(Boolean);
    tgEnviar((cobro ? 'Marqué como cobrados: ' : 'Marqué como pagados (pago completo): ') + hechos.map(r => r.desc).join(', ') + ' ✅');
    return tgSiguiente(c);
  }
  if (d === 'comp' && c.paso === 'tipo' && c.modo !== 'cobro') return tgPagado(c, tgAplicar(c.id));
  if (d === 'parc' && c.paso === 'tipo') {
    const p = tgPendientes().find(x => x.id === c.id);
    if (!p) return tgSiguiente(c);
    c.paso = 'monto'; c.msg = null; tgGuardarConv(c);
    tgEnviar('¿Cuánto pagaste de ' + p.desc + '? Escribe solo el número, por ejemplo 120');
    return;
  }
  if (d === 'otro_no' && c.paso === 'otro') return tgFin(c);
}

// Se ejecuta cada minuto: lee las respuestas nuevas del bot y las procesa una sola vez.
function revisarTelegram() {
  if (!tgToken()) return;
  const lock = LockService.getScriptLock();
  try { lock.waitLock(5000); } catch (err) { return; }
  try {
    const p = PropertiesService.getScriptProperties();
    const r = tgApi('getUpdates', { offset: Number(p.getProperty('TG_OFFSET')) || 0, timeout: 0, allowed_updates: ['message', 'callback_query'] });
    if (r && r.ok && Array.isArray(r.result)) r.result.forEach(u => {
      p.setProperty('TG_OFFSET', String(u.update_id + 1)); // antes de procesar: nunca se procesa dos veces
      try { tgProcesar(u); } catch (err) {}
    });
    try { tgMatchRevisar(); } catch (err) {}
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

function instalarTelegram() {
  tgApi('deleteWebhook', {});
  ScriptApp.getProjectTriggers().filter(t => ['revisarTelegram', 'repasoTelegram', 'semanaTelegram'].indexOf(t.getHandlerFunction()) >= 0).forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('revisarTelegram').timeBased().everyMinutes(1).create();
  ScriptApp.newTrigger('semanaTelegram').timeBased().onWeekDay(ScriptApp.WeekDay.MONDAY).atHour(HORA_AVISO).inTimezone(TZ).create();
  HORAS_REPASO.forEach(h => ScriptApp.newTrigger('repasoTelegram').timeBased().everyDays(1).atHour(h).inTimezone(TZ).create());
  instalarAvisoDiario(); // vuelve a crear el aviso diario con la hora actual de HORA_AVISO
  instalarIngresosTelegram(); // pregunta por tus ingresos a las 3 p. m. y 9 p. m.
  if (prop('LEER_CORREOS', 'si').toLowerCase() !== 'no') instalarLectorCorreos(); // lee los correos de Yape, Interbank y BCP cada 15 min
  tgApi('setMyCommands', { commands: TG_COMANDOS }); // menú de comandos en Telegram
  PropertiesService.getScriptProperties().setProperty('TG_INSTALADO', '1');
}

/* ---------- Movimientos detectados: por reconocer en la app ----------
 * 1) Cada 15 minutos el script lee los correos de Yape, Interbank y BCP de tu Gmail (solo lectura: no los borra
 *    ni los marca) y guarda cada salida en la pestaña oculta "_pend".
 * 2) Los ingresos que confirmas en Telegram (captura o texto) también van a "_pend": la app los registra sola y avisa
 *    en la campana (De acuerdo / Editar).
 * 3) Las salidas se muestran en la campana como "por reconocer". No cuentan en tu saldo hasta que tocas Reconocer.
 *    Lo que reconoces o descartas queda anotado en tus datos de la app (lista "ack"), así no vuelve a aparecer.
 * Propiedades opcionales: TITULAR (tu nombre, para detectar pases entre tus propias cuentas), LEER_CORREOS = no
 * (apaga el lector), GEMINI_KEY (clave de Google AI Studio para leer capturas) y GEMINI_MODELO. */
const PEND_HOJA = '_pend';
const PEND_COLS = ['ID', 'Origen', 'Tipo', 'Monto', 'Moneda', 'Fecha', 'Hora', 'Detalle', 'Categoría', 'Propio', 'Creado'];
const PEND_DIAS = 60;                      // se guardan 60 días
// Se leen todos los correos de estos bancos; solo se toman los que indican una salida de dinero.
const CORREO_REMITENTES = ['yape.pe', 'netinterbank.com.pe', 'interbank.pe', 'notificacionesbcp.com.pe', 'bcp.com.pe', 'viabcp.com'];
// Correos que no son una salida aunque traigan un monto (rechazos, publicidad, claves, avisos de cuenta).
const CORREO_NO_SALIDA = /entre mis cuentas|rechaz|cambio de moneda|clave|c[oó]digo de verificaci|afiliaci|registro|fue creada|t[eé]rminos|estado de cuenta|informaci[oó]n de tu cr[eé]dito|comprobante electr[oó]nico|te yapearon|recibiste|abono|dep[oó]sito recibido|promoci|descubre|beneficio|gana|sorteo|fraude/i;
// Palabras que indican que salió dinero.
const CORREO_SALIDA = /realizaste|acabas de yapear|pago exitoso|tu pago en|constancia de (pago|transferencia|yapeo|plin|operaci|retiro|env[ií]o)|transferiste|enviaste|pagaste|consumo|retiro|disposici[oó]n de efectivo|pago de servicio|pago de tarjeta|debitamos|cargo/i;
const HORAS_INGRESOS = [15, 21];           // Telegram pregunta por tus ingresos a estas horas (Lima)
const GEMINI_MODELO_POR_DEFECTO = 'gemini-flash-lite-latest';
const MESES_ES = { ene: 1, feb: 2, mar: 3, abr: 4, may: 5, jun: 6, jul: 7, ago: 8, set: 9, sep: 9, oct: 10, nov: 11, dic: 12 };

function hojaPend(crear) {
  const ss = SpreadsheetApp.getActive();
  let h = ss.getSheetByName(PEND_HOJA);
  if (!h && crear) {
    h = ss.insertSheet(PEND_HOJA);
    h.getRange(1, 1, 1, PEND_COLS.length).setValues([PEND_COLS]);
    try { h.hideSheet(); } catch (err) {}
  }
  return h;
}
function pendFilas() {
  const h = hojaPend(false);
  if (!h) return [];
  const ult = h.getLastRow();
  if (ult < 2) return [];
  return h.getRange(2, 1, ult - 1, PEND_COLS.length).getValues().filter(r => r[0] !== '').map(r => ({
    id: String(r[0]), o: String(r[1]), t: r[2] === 'Ingreso' ? 'I' : 'G', m: Number(r[3]) || 0, mo: String(r[4] || 'PEN'),
    d: r[5] instanceof Date ? Utilities.formatDate(r[5], TZ, 'yyyy-MM-dd') : String(r[5]), h: String(r[6] || ''),
    x: String(r[7] || ''), c: String(r[8] || ''), p: r[9] === true || r[9] === 'Sí', cr: Number(r[10]) || 0
  }));
}
// Agrega detectados nuevos (si su ID no existe ya). Devuelve los que de verdad se agregaron.
function pendAgregar(lista) {
  if (!lista.length) return [];
  const h = hojaPend(true), ya = {};
  pendFilas().forEach(p => { ya[p.id] = 1; });
  const nuevos = lista.filter(p => p && !ya[p.id] && (ya[p.id] = 1));
  if (!nuevos.length) return [];
  const ult = Math.max(h.getLastRow(), 1);
  h.getRange(ult + 1, 1, nuevos.length, 1).setNumberFormat('@');
  h.getRange(ult + 1, 6, nuevos.length, 2).setNumberFormat('@');
  h.getRange(ult + 1, 1, nuevos.length, PEND_COLS.length).setValues(nuevos.map(p => [
    p.id, p.o, p.t === 'I' ? 'Ingreso' : 'Gasto', p.m, p.mo || 'PEN', p.d, p.h || '', p.x || '', p.c || '', p.p ? 'Sí' : 'No', Date.now()]));
  return nuevos;
}
// Lo que la app ya reconoció o descartó (va dentro de la copia completa de la app).
function pendAck() {
  const e = leerEstado(), ack = {};
  try { const st = JSON.parse(e.state || '{}'); (st.ack || []).forEach(id => { ack[String(id)] = 1; }); (st.mov || []).forEach(v => { if (v && v.src) ack[String(v.src)] = 1; }); } catch (err) {}
  return ack;
}
// Lo que la app debe mostrar como "por reconocer".
function pendientes() {
  const ack = pendAck(), lim = Date.now() - PEND_DIAS * 864e5;
  const mt = tgMatch();
  return pendFilas().filter(p => !ack[p.id] && p.cr >= lim).map(p => { delete p.cr; if (mt[p.id] && mt[p.id].no) p.nm = 1; return p; });
}
function pendLimpiar() {
  const h = hojaPend(false);
  if (!h) return;
  const lim = Date.now() - PEND_DIAS * 864e5, todas = pendFilas(), quedan = todas.filter(p => p.cr >= lim);
  if (quedan.length === todas.length) return;
  h.getRange(2, 1, Math.max(todas.length, 1), PEND_COLS.length).clearContent();
  if (quedan.length) h.getRange(2, 1, quedan.length, PEND_COLS.length).setValues(quedan.map(p => [p.id, p.o, p.t === 'I' ? 'Ingreso' : 'Gasto', p.m, p.mo, p.d, p.h, p.x, p.c, p.p ? 'Sí' : 'No', p.cr]));
}

/* --- Lectura de los correos del banco --- */
function sinTildes(s) { return String(s || '').normalize('NFD').replace(/[̀-ͯ]/g, ''); }
function limpiarTexto(s) { return String(s || '').replace(/<[^>]+>/g, ' ').replace(/&nbsp;/g, ' ').replace(/[*|]/g, ' ').replace(/[ \t\r\f\v]+/g, ' ').replace(/\n\s*/g, '\n').trim(); }
// "08 de diciembre de 2026 - 02:27 PM", "04 Dic 2026 05:23 PM", "07 diciembre 2026 - 07:53 p. m."
function leerFechaHora(t) {
  const m = /(\d{1,2})\s+(?:de\s+)?([A-Za-zÁÉÍÓÚáéíóú]{3,10})\.?\s+(?:de(?:l)?\s+)?(\d{4})\s*-?\s*(\d{1,2}):(\d{2})\s*([ap])\.?\s*m\.?/i.exec(t);
  if (!m) return null;
  const mes = MESES_ES[sinTildes(m[2]).toLowerCase().slice(0, 3)];
  if (!mes) return null;
  let h = Number(m[4]) % 12;
  if (m[6].toLowerCase() === 'p') h += 12;
  return { d: m[3] + '-' + String(mes).padStart(2, '0') + '-' + String(m[1]).padStart(2, '0'), h: String(h).padStart(2, '0') + ':' + m[5] };
}
function leerMonto(t) {
  const m = /(S\/|US\$|\$)\s*([\d,]+(?:\.\d{1,2})?)/.exec(t);
  return m ? { m: Number(m[2].replace(/,/g, '')), mo: m[1] === 'S/' ? 'PEN' : 'USD' } : null;
}
function campo(t, etiqueta, fin) {
  // La etiqueta debe ser la palabra completa ("Monto" no debe tomar "Montos").
  const re = new RegExp(etiqueta + '(?![A-Za-zÁÉÍÓÚáéíóúñ])\\s*:?\\s*(.+?)\\s*(?:\\n|' + (fin || '$^') + ')', 'i');
  const m = re.exec(t);
  return m ? m[1].trim() : '';
}
function esPropio(nombre) {
  const tit = sinTildes(prop('TITULAR', '')).toLowerCase().split(/\s+/).filter(w => w.length > 1);
  if (tit.length < 2 || !nombre) return false;
  const pal = sinTildes(nombre).toLowerCase().replace(/[^a-z\s]/g, ' ').split(/\s+/).filter(Boolean);
  // Todas las palabras del titular aparecen (completas o como inicial / abreviatura) en el destinatario.
  return tit.every(w => pal.some(p => p === w || (p.length <= 3 && w.indexOf(p) === 0) || (w.length > 3 && p.indexOf(w.slice(0, 4)) === 0)));
}
// Convierte un correo del banco en un movimiento detectado (o null si no es una salida de dinero).
function leerCorreoBanco(de, asunto, cuerpo, msgId) {
  const r = leerCorreoConocido(de, asunto, cuerpo, msgId);
  if (r !== undefined) return r;
  return leerCorreoGenerico(de, asunto, cuerpo, msgId);
}
// Otros correos de BCP, Yape o Interbank que indiquen una salida (transferencias, pagos de servicios, retiros...).
function leerCorreoGenerico(de, asunto, cuerpo, msgId) {
  de = String(de || '').toLowerCase(); asunto = String(asunto || '');
  const banco = de.indexOf('yape.pe') >= 0 ? 'Yape' : de.indexOf('interbank') >= 0 ? 'Interbank' : de.indexOf('bcp') >= 0 ? 'BCP' : '';
  if (!banco) return null;
  const t = limpiarTexto(cuerpo), cab = asunto + ' ' + t.slice(0, 400);
  if (CORREO_NO_SALIDA.test(asunto) || CORREO_NO_SALIDA.test(t.slice(0, 200)) || !CORREO_SALIDA.test(cab)) return null;
  const f = leerFechaHora(t);
  const mon = leerMonto(campo(t, 'Monto total') || campo(t, 'Monto enviado') || campo(t, 'Monto transferido') || campo(t, 'Monto y moneda') || campo(t, 'Moneda y monto') || campo(t, 'Importe') || campo(t, 'Total') || campo(t, 'Monto') || t);
  if (!mon || !(mon.m > 0) || !f) return null;
  const dest = campo(t, 'Destinatario') || campo(t, 'Beneficiario') || campo(t, 'Nombre del Beneficiario');
  const x = (campo(t, 'Comercio') || campo(t, 'Empresa') || campo(t, 'Servicio') || dest || asunto).replace(/\b\d{6,}\b/g, '').replace(/\*+/g, '').replace(/\s+/g, ' ').trim().slice(0, 60);
  const tipo = /transfer/i.test(cab) ? 'Transferencia ' + banco : /servicio/i.test(cab) ? 'Pago de servicio ' + banco : /retiro|efectivo/i.test(cab) ? 'Retiro ' + banco : banco;
  return { id: 'c-' + msgId, o: tipo, t: 'G', m: mon.m, mo: mon.mo, d: f.d, h: f.h, x: x || tipo, c: '', p: !!dest && esPropio(dest) };
}
// Formatos conocidos. Devuelve undefined si no es uno de ellos (para probar el lector genérico).
function leerCorreoConocido(de, asunto, cuerpo, msgId) {
  de = String(de || '').toLowerCase(); asunto = String(asunto || '');
  const t = limpiarTexto(cuerpo), f = leerFechaHora(t);
  let o = '', x = '', mon = null, propio = false;
  if (de.indexOf('yape.pe') >= 0) {
    if (/acabas de yapear/i.test(t)) {
      o = 'Yape';
      mon = leerMonto(campo(t, 'Monto de yapeo', 'Yapero') || t);
      x = campo(t, 'Nombre del Beneficiario', 'N[ºo°] de operaci').replace(/\b\d{5,}\b/g, '').trim();
      propio = esPropio(x);
    } else if (/tu pago en/i.test(t) && /exitoso/i.test(t)) {
      o = 'Yape';
      const mm = /tu pago en\s+([\s\S]+?)\s+fue exitoso/i.exec(t);
      x = mm ? mm[1].replace(/\s+/g, ' ').trim() : 'Pago con Yape';
      mon = leerMonto(campo(t, 'Monto total') || t);
    } else return undefined;
  } else if (de.indexOf('interbank') >= 0) {
    if (CORREO_NO_SALIDA.test(asunto)) return null;
    if (/plin/i.test(asunto)) o = 'Plin';
    else if (/transferencia/i.test(asunto)) o = 'Transferencia Interbank';
    else if (/constancia de pago/i.test(asunto)) o = /servicio/i.test(t) ? 'Pago de servicio Interbank' : 'Débito Interbank';
    else if (/consumo|realizaste|constancia/i.test(asunto)) o = /cr[eé]dito/i.test(asunto + ' ' + t) ? 'Crédito Interbank' : 'Interbank';
    else return undefined;
    mon = leerMonto(campo(t, 'Monto y moneda') || campo(t, 'Moneda y monto') || campo(t, 'Monto') || t);
    x = (campo(t, 'Comercio') || campo(t, 'Destinatario') || campo(t, 'Empresa') || campo(t, 'Servicio')).replace(/\b\d{6,}\b/g, '').replace(/\*+/g, '').replace(/\s+/g, ' ').trim();
    propio = /plin|transferencia/i.test(o) && esPropio(campo(t, 'Destinatario'));
  } else if (de.indexOf('bcp') >= 0 && /realizaste un yapeo/i.test(t)) {
    // Yapeo hecho desde la app del BCP ("Constancia de Yapeo a Celular")
    o = 'Yape BCP';
    mon = leerMonto(campo(t, 'Monto enviado') || t);
    const dest = campo(t, 'Enviado a').replace(/\*+/g, ' ').replace(/\b\d[\d ]*\b/g, ' ').replace(/\s+/g, ' ').trim();
    x = dest ? 'Yapeo a ' + dest : 'Yapeo a celular';
    propio = esPropio(dest);
  } else if (de.indexOf('bcp') >= 0 && /realizaste un consumo/i.test(t)) {
    o = /cr[eé]dito/i.test(asunto + ' ' + t.slice(0, 300)) ? 'Crédito BCP' : 'Débito BCP';
    const mm = /consumo de\s+(?:S\/|US\$)\s*[\d,.]+\s+con tu\s+[^.]*?\s+en\s+(.+?)\.\s/i.exec(t);
    x = (campo(t, 'Empresa') || (mm ? mm[1] : '')).trim();
    mon = leerMonto(campo(t, 'Total del consumo') || t);
  } else return undefined;
  if (!mon || !(mon.m > 0) || !f) return undefined;
  return { id: 'c-' + msgId, o: o, t: 'G', m: mon.m, mo: mon.mo, d: f.d, h: f.h, x: x || o, c: '', p: propio };
}
/* --- Recibos de Claro y WIN ---
 * Cuando llega el recibo a tu nombre, va a la lista de la app (como recibo, no como salida) y la app lo registra solo
 * como pago planificado en Servicios, con la fecha de vencimiento. Claro: "Línea" + 3 últimos dígitos del número. */
const RECIBO_REMITENTES = ['mailclaro.com.pe', 'winet.com.pe'];
const MESES_LARGOS = { enero: 1, febrero: 2, marzo: 3, abril: 4, mayo: 5, junio: 6, julio: 7, agosto: 8, septiembre: 9, setiembre: 9, octubre: 10, noviembre: 11, diciembre: 12 };
function mesNum(txt) { const k = sinTildes(txt).toLowerCase(); return MESES_LARGOS[k] || MESES_ES[k.slice(0, 3)] || 0; }
// Año del vencimiento: el del correo, o el siguiente si vence en un mes "anterior" (recibo de diciembre que vence en enero).
function fechaVence(dia, mes, fechaCorreo) {
  const f = fechaCorreo instanceof Date ? fechaCorreo : new Date();
  const mc = Number(Utilities.formatDate(f, TZ, 'M')), yc = Number(Utilities.formatDate(f, TZ, 'yyyy'));
  const y = mes < mc - 6 ? yc + 1 : mes > mc + 6 ? yc - 1 : yc;
  return y + '-' + String(mes).padStart(2, '0') + '-' + String(dia).padStart(2, '0');
}
function leerRecibo(de, asunto, cuerpo, msgId, fechaCorreo) {
  de = String(de || '').toLowerCase(); asunto = String(asunto || '');
  let emp = '';
  if (de.indexOf('mailclaro.com.pe') >= 0 && /^\s*recibo claro/i.test(asunto)) emp = 'Claro';
  else if (de.indexOf('winet.com.pe') >= 0 && /recibo digital/i.test(asunto)) emp = 'WIN';
  else return null;
  const t = limpiarTexto(String(cuerpo || '').replace(/-{3,}/g, ' '));
  const quien = /hola,?\s+([A-Za-zÁÉÍÓÚÑáéíóúñ ]{4,80}?)\s*[,!]/i.exec(t);
  if (!quien || !esPropio(quien[1])) return null; // solo los recibos a tu nombre
  let mon = null, dia = 0, mes = 0, x = '';
  if (emp === 'Claro') {
    const mm = /monto (?:total )?a pagar(?: es)?\s*:?\s*S\/\s*([\d,]+(?:\.\d{1,2})?)/i.exec(t);
    mon = mm ? Number(mm[1].replace(/,/g, '')) : null;
    const mf = /[uú]ltimo d[ií]a de pago\s*:?\s*(\d{1,2})\s*\/\s*([A-Za-zÁÉÍÓÚáéíóú]{3,10})/i.exec(t);
    if (mf) { dia = Number(mf[1]); mes = mesNum(mf[2]); }
    const num = (/(\d{9})\s*$/.exec(asunto) || /m[oó]vil\s*-\s*(\d{9})/i.exec(t) || [])[1];
    x = num ? 'Línea ' + num.slice(-3) : 'Claro';
  } else {
    const mm = /total del mes\s*S\/\s*([\d,]+(?:\.\d{1,2})?)/i.exec(t) || /total\s*:?\s*S\/\s*([\d,]+(?:\.\d{1,2})?)/i.exec(t);
    mon = mm ? Number(mm[1].replace(/,/g, '')) : null;
    const mf = /fecha de vencimiento\s*:?\s*(?:[A-Za-zÁÉÍÓÚáéíóú]+\s+)?(\d{1,2})\s+(?:de\s+)?([A-Za-zÁÉÍÓÚáéíóú]{3,10})/i.exec(t);
    if (mf) { dia = Number(mf[1]); mes = mesNum(mf[2]); }
    x = 'Internet WIN';
  }
  if (!(mon > 0) || !dia || !mes) return null;
  return { id: 'r-' + msgId, o: 'Recibo ' + emp, t: 'G', m: mon, mo: 'PEN', d: fechaVence(dia, mes, fechaCorreo), h: '', x: x, c: 'Servicios', p: false };
}
function revisarCorreos() {
  if (prop('LEER_CORREOS', 'si').toLowerCase() === 'no') return [];
  const lock = LockService.getScriptLock();
  try { lock.waitLock(10000); } catch (err) { return []; }
  try {
    const desde = Number(prop('LECTOR_DESDE', '0')) || 0, ya = {}, lista = [], recYa = {};
    // Recibos: solo vale el primer correo de cada línea/servicio en el mes; los siguientes (recordatorios, reenvíos) se ignoran.
    const recKey = p => String(p.o || '') + '|' + String(p.x || '') + '|' + String(p.d || '').slice(0, 7);
    pendFilas().forEach(p => { ya[p.id] = 1; if (/^r-/.test(p.id)) recYa[recKey(p)] = 1; });
    const q = 'from:(' + CORREO_REMITENTES.join(' OR ') + ') newer_than:3d';
    const recibos = [];
    GmailApp.search('from:(' + RECIBO_REMITENTES.join(' OR ') + ') subject:recibo newer_than:7d', 0, 20).forEach(th => th.getMessages().forEach(m => {
      if (ya['r-' + m.getId()] || m.getDate().getTime() < desde) return;
      try { const r = leerRecibo(m.getFrom(), m.getSubject(), m.getPlainBody() || m.getBody(), m.getId(), m.getDate()); if (r) { r._t = m.getDate().getTime(); recibos.push(r); } } catch (err) {}
    }));
    recibos.sort((a, b) => a._t - b._t);
    for (let i = recibos.length - 1; i >= 0; i--) delete recibos[i]._t;
    const recUnicos = recibos.filter(r => { const k = recKey(r); if (recYa[k]) return false; recYa[k] = 1; return true; });
    GmailApp.search(q, 0, 50).forEach(th => th.getMessages().forEach(m => {
      if (ya['c-' + m.getId()] || m.getDate().getTime() < desde) return;
      try { const r = leerCorreoBanco(m.getFrom(), m.getSubject(), m.getPlainBody() || m.getBody(), m.getId()); if (r) lista.push(r); } catch (err) {}
    }));
    const nuevosRec = pendAgregar(recUnicos);
    if (nuevosRec.length && tgToken() && tgChat()) nuevosRec.forEach(p => {
      tgEnviar('🧾 Llegó tu recibo de ' + p.o.replace('Recibo ', '') + ' (' + p.x + '): ' + soles(p.m) + ', vence el ' + fechaCorta(p.d) + '.\n\nLo registré como pago planificado en Servicios. Lo verás en tu app la próxima vez que la abras.');
    });
    const nuevos = pendAgregar(lista);
    let sueltos = nuevos;
    if (nuevos.length && tgToken() && tgChat()) {
      const st = tgEstadoApp();
      sueltos = nuevos.filter(p => {
        const rec = coincidencias(st, p).find(v => v.rc);
        if (rec) {
          const r = confirmarCoincidencia(p, rec.id);
          if (r) { tgEnviar('✅ Pagaste tu recibo ' + r.desc + ' (' + soles(r.m) + '): vi la salida en el correo de tu banco (' + p.o + ') con el mismo monto. Ya lo resté de tu saldo.'); return false; }
        }
        return !tgPreguntarCoincidencia(st, p);
      });
    }
    if (sueltos.length && tgToken() && tgChat()) {
      const nuevos = sueltos;
      const L = nuevos.map(p => '• ' + p.o + ' · ' + p.x + ' · ' + monedaTexto(p) + ' · ' + fechaCorta(p.d) + ' ' + horaTexto(p.h) + (p.p ? ' (pase entre tus cuentas)' : ''));
      tgEnviar('🔔 ' + (nuevos.length > 1 ? 'Detecté ' + nuevos.length + ' salidas nuevas' : 'Detecté una salida nueva') + ':\n\n' + L.join('\n') + '\n\nReconócelas en la campana de tu app. No cuentan en tu saldo hasta que lo hagas.');
    }
    try { pendLimpiar(); } catch (err) {}
    return nuevos.concat(nuevosRec);
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}
/* --- Relacionar lo detectado con lo planificado ---
 * Si una salida (correo) o un ingreso (captura o texto) tiene EXACTAMENTE el mismo monto que un pago o cobro
 * "Planeado", el bot pregunta si es ese, sea o no la fecha. Si dices Sí, ese planificado pasa a Real con la fecha
 * del movimiento detectado. Si no respondes, también puedes confirmarlo en la campana de la app, y el bot te avisa
 * que quedó registrado desde la app. */
const MATCH_DIAS = 7; // la pregunta en Telegram sigue activa 7 días
function tgMatch() { try { const c = JSON.parse(prop('TG_MATCH', '{}')); if (c && typeof c === 'object') return c; } catch (err) {} return {}; }
function tgGuardarMatch(c) { PropertiesService.getScriptProperties().setProperty('TG_MATCH', JSON.stringify(c)); }
function diaMs(d) { try { return aFecha(String(d)).getTime(); } catch (err) { return 0; } }
// Planificados del mismo tipo con el mismo monto exacto, el más cercano a la fecha del movimiento primero (máx. 3).
function coincidencias(st, p) {
  if (!st || !Array.isArray(st.mov) || !p || p.p) return [];
  const usd = p.mo === 'USD', m = Number(p.m), t0 = diaMs(p.d || tgHoy()), dd = v => Math.abs(diaMs(v.d) - t0);
  // Solo lo de este mes y lo que quedó sin pagar de antes (nada de meses futuros). El sueldo no se empareja: lo registras tú.
  const fin = String(p.d || tgHoy()).slice(0, 7) + '-31';
  return st.mov.filter(v => v && v.s === 'P' && v.t === p.t && !v.ab && String(v.d) <= fin && !(p.t === 'I' && v.c === 'Sueldo') && Math.abs((usd ? (v.u !== undefined ? Number(v.u) : NaN) : Number(v.m)) - m) < 0.005)
    .sort((a, b) => dd(a) - dd(b)).slice(0, 3);
}
function planDesc(v) { return String(v.x || v.c || 'Planificado'); }
function ddmm(d) { const q = String(d).split('-'); return q.length === 3 ? q[2] + '/' + q[1] : String(d); }
function tgBotonesCoincidencia(prefijo, M, ing) {
  return M.map(v => [{ text: '✅ Sí, es ' + planDesc(v).slice(0, 34) + ' (' + ddmm(v.d) + ')', callback_data: prefijo + v.id }])
    .concat([[{ text: ing ? 'No, es otro ingreso' : 'No, es otro gasto', callback_data: prefijo + 'n' }]]);
}
// Mensaje cuando lo detectado coincide (mismo monto) con lo planificado. det = línea de lo detectado.
function tgTextoCoincidencia(M, ing, det, leido) {
  const cuando = v => (ing ? 'para el ' : 'vence el ') + fechaCorta(v.d);
  const cab = ing
    ? '🔗 Leí ' + leido + ' y encontré este ingreso que coincide con ' + (M.length > 1 ? M.length + ' cobros que tenías planificados (mismo monto):' : 'un cobro que tenías planificado:')
    : '🔗 Leí ' + leido + ': el monto que salió es igual a ' + (M.length > 1 ? M.length + ' gastos que tenías planificados:' : 'un gasto que tenías planificado:');
  const plan = M.length > 1
    ? 'Planificados:\n' + M.map((v, i) => (i + 1) + '. ' + planDesc(v) + ' · ' + soles(v.m) + ' · ' + cuando(v)).join('\n')
    : 'Planificado: ' + planDesc(M[0]) + ' · ' + soles(M[0].m) + ' · ' + cuando(M[0]);
  const preg = M.length > 1 ? (ing ? '¿Cuál de estos cobros es?' : '¿Cuál de estos gastos es?') : (ing ? '¿Es el mismo cobro?' : '¿Es el mismo gasto?');
  return cab + '\n\n' + (ing ? 'Recibiste: ' : 'Pagaste: ') + det + '\n' + plan + '\n\n' + preg;
}
// Salida detectada en un correo: si coincide, pregunta en Telegram. Devuelve true si preguntó.
function tgPreguntarCoincidencia(st, p) {
  const M = coincidencias(st, p);
  if (!M.length) return false;
  const msg = tgEnviar(tgTextoCoincidencia(M, false, monedaTexto(p) + ' · ' + p.x + ' (' + p.o + ') · ' + fechaCorta(p.d) + (p.h ? ' ' + horaTexto(p.h) : ''), 'el correo de tu banco') +
    '\n\nSi prefieres, confírmalo luego en la campana de tu app.', tgBotonesCoincidencia('mt:' + p.id + ':', M, false));
  if (!msg) return false;
  const mt = tgMatch();
  mt[p.id] = { msg: msg, ids: M.map(v => String(v.id)), t: p.t, at: Date.now() };
  tgGuardarMatch(mt);
  return true;
}
// Marca el planificado como Real con la fecha del movimiento detectado (en la app y en la tabla Movimientos).
function confirmarCoincidencia(pend, planId) {
  const st = tgEstadoApp();
  if (!st) return null;
  const v = st.mov.find(x => x && String(x.id) === String(planId));
  if (!v || v.s !== 'P') return null;
  if ((st.ack || []).map(String).indexOf(String(pend.id)) >= 0 || st.mov.some(x => x && x.src === pend.id)) return null;
  const ahora = Date.now(), fx = st.cfg && st.cfg.fx && Number(st.cfg.fx.r);
  if (v.src && v.src !== pend.id) { st.ack = (st.ack || []).filter(x => x !== v.src); st.ack.push(v.src); }
  v.s = 'R'; v.pa = ahora; v.d = /^\d{4}-\d{2}-\d{2}$/.test(pend.d || '') ? pend.d : tgHoy(); v.src = pend.id;
  v.ac = /efectivo/i.test(pend.o || '') ? 'Efectivo' : 'Bancos';
  if (pend.mo === 'USD' && v.u !== undefined && fx) { v.r = fx; v.m = r2(Number(pend.m) * fx); }
  st.ack = (st.ack || []).filter(x => x !== pend.id); st.ack.push(pend.id);
  if (st.ack.length > 400) st.ack = st.ack.slice(-400);
  st.ts = ahora;
  guardarEstado(JSON.stringify(st), ahora);
  const mov = SpreadsheetApp.getActive().getSheetByName('Movimientos');
  const ult = mov ? Math.min(mov.getLastRow(), ULTIMA_FILA) : 0;
  if (ult >= 5) {
    const ids = mov.getRange(5, 1, ult - 4, 1).getValues();
    for (let i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(v.id)) {
      mov.getRange(i + 5, 2).setValue(aFecha(v.d));
      mov.getRange(i + 5, 6, 1, 2).setValues([[v.m, 'Real']]);
      break;
    }
  }
  return { desc: planDesc(v), m: v.m, ing: v.t === 'I' };
}
// Botones "mt:<detectado>:<planificado>" o "mt:<detectado>:n".
function tgMatchBoton(d, msgId, responder) {
  const k = d.split(':'), pid = k[1], plan = k[2], mt = tgMatch(), e = mt[pid];
  tgQuitarBotones(msgId);
  if (!e || e.msg !== msgId) { responder('Este mensaje ya no está activo.'); return; }
  responder();
  if (plan === 'n') {
    mt[pid] = { no: 1, t: e.t, at: Date.now() }; tgGuardarMatch(mt);
    tgEnviar('Entendido. Queda en la campana de tu app para que lo reconozcas como otro gasto.');
    return;
  }
  const p = pendFilas().find(x => x.id === pid), r = p ? confirmarCoincidencia(p, plan) : null;
  delete mt[pid]; tgGuardarMatch(mt);
  tgEnviar(r ? '✅ Listo, marqué ' + r.desc + ' como pagado (' + soles(r.m) + '). Ya se ve en tu app.' : 'Ese pago ya no está pendiente o ya lo registraste en la app.');
}
// Cada minuto: si confirmaste en la app lo que el bot preguntó, quita los botones y te avisa.
function tgMatchRevisar() {
  const mt = tgMatch(), ids = Object.keys(mt);
  if (!ids.length) return;
  const abiertos = ids.filter(k => mt[k] && mt[k].msg);
  const st = abiertos.length ? tgEstadoApp() : null, ack = {}, ahora = Date.now();
  if (st) (st.ack || []).forEach(x => { ack[String(x)] = 1; });
  let cambio = false;
  ids.forEach(pid => {
    const e = mt[pid] || {};
    if (!e.msg) { if (ahora - (Number(e.at) || 0) > PEND_DIAS * 864e5) { delete mt[pid]; cambio = true; } return; }
    const ing = e.t === 'I', v = st ? st.mov.find(x => x && x.src === pid) : null;
    if (v || ack[pid]) {
      tgQuitarBotones(e.msg);
      if (v && (e.ids || []).indexOf(String(v.id)) >= 0) tgEnviar('✅ Registraste desde la app ' + (ing ? 'el cobro de ' : 'el pago de ') + planDesc(v) + ' (' + soles(v.m) + '). Ya quedó en tu hoja.');
      else if (v) tgEnviar('👍 Lo registraste desde la app como ' + (ing ? 'otro ingreso' : 'otro gasto') + ': ' + String(v.x || v.c) + ' (' + soles(v.m) + ').');
      else tgEnviar('👍 Lo descartaste desde la app.');
      delete mt[pid]; cambio = true;
    } else if (ahora - (Number(e.at) || 0) > MATCH_DIAS * 864e5) {
      tgQuitarBotones(e.msg); delete mt[pid]; cambio = true;
    }
  });
  if (cambio) tgGuardarMatch(mt);
}
function monedaTexto(p) { return (p.mo === 'USD' ? 'US$ ' + (Number(p.m) || 0).toFixed(2) : soles(p.m)); }
function horaTexto(h) { const m = /^(\d{1,2}):(\d{2})$/.exec(String(h || '')); if (!m) return ''; const n = Number(m[1]); return (n % 12 || 12) + ':' + m[2] + ' ' + (n < 12 ? 'a. m.' : 'p. m.'); }
// Revisa sin guardar nada: muestra en el registro de ejecución lo que detectaría (para probar después de instalar).
function probarLectorCorreos() {
  const out = [];
  GmailApp.search('from:(' + CORREO_REMITENTES.join(' OR ') + ') newer_than:3d', 0, 20).forEach(th => th.getMessages().forEach(m => {
    const r = leerCorreoBanco(m.getFrom(), m.getSubject(), m.getPlainBody() || m.getBody(), m.getId());
    out.push(m.getSubject() + ' -> ' + (r ? r.o + ' · ' + r.x + ' · ' + monedaTexto(r) + ' · ' + r.d + ' ' + r.h + (r.p ? ' · propio' : '') : 'no es salida'));
  }));
  Logger.log(out.join('\n'));
  return out;
}
// Instala la revisión cada 15 minutos. Solo cuenta correos desde el inicio del día de hoy.
function instalarLectorCorreos() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'revisarCorreos').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('revisarCorreos').timeBased().everyMinutes(15).create();
  const p = PropertiesService.getScriptProperties();
  if (!p.getProperty('LECTOR_DESDE')) p.setProperty('LECTOR_DESDE', String(aFecha(tgHoy()).getTime()));
}

/* --- Ingresos por Telegram: recordatorio de las 3 p. m. y 9 p. m., captura (Gemini) o texto --- */
function tgIng() { try { const c = JSON.parse(prop('TG_ING', '{}')); if (c && typeof c === 'object') return c; } catch (err) {} return {}; }
function tgGuardarIng(c) { c.at = Date.now(); PropertiesService.getScriptProperties().setProperty('TG_ING', JSON.stringify(c)); }
// El flujo de ingresos espera una captura o un texto (vale 30 minutos desde la última respuesta).
function tgIngEsperaTexto() { const c = tgIng(); return (c.paso === 'texto' || c.paso === 'foto') && Date.now() - (Number(c.at) || 0) < 30 * 60000; }
function tgNombre() { const n = prop('TG_NOMBRE', ''); return n ? ' ' + n : ''; }
function tgIngDesde(h) { const antes = [HORA_AVISO].concat(HORAS_INGRESOS).filter(x => x < h); return antes.length ? antes[antes.length - 1] : HORA_AVISO; }
const TG_ING_BOTONES = [[{ text: '📸 Sí, te mando la captura', callback_data: 'in_foto' }], [{ text: '✍️ Sí, lo escribo', callback_data: 'in_txt' }], [{ text: 'No, nada', callback_data: 'in_no' }]];

function ingresosTelegram() {
  try {
    if (!tgToken() || !tgChat()) return false;
    const h = tgHora(), c = tgIng();
    tgQuitarBotones(c.msg);
    const msg = tgEnviar('💰 Hola' + tgNombre() + ', ¿recibiste algún ingreso desde las ' + tgHoraTexto(tgIngDesde(h)) + '?\n(Yape, Plin, depósito o transferencia)', TG_ING_BOTONES);
    tgGuardarIng({ paso: 'pregunta', msg: msg, hora: h, fecha: tgHoy() });
    return true;
  } catch (err) { return false; }
}
function tgIngCierre(c) {
  const h = c.fecha === tgHoy() ? Number(c.hora) || tgHora() : tgHora(), prox = HORAS_INGRESOS.filter(x => x > h)[0];
  tgGuardarIng({ fecha: tgHoy(), hora: h });
  tgEnviar(prox ? 'Ok 👍 Te pregunto de nuevo a las ' + tgHoraTexto(prox) : 'Ok 👍 Hasta mañana 🌙');
}
function tgCatsIngreso() {
  const st = tgEstadoApp();
  const L = st && st.cats && Array.isArray(st.cats.I) && st.cats.I.length ? st.cats.I.slice() : ['Sueldo', 'Gratificación', 'Otros ingresos'];
  if (L.indexOf('Otros ingresos') < 0) L.push('Otros ingresos');
  return L;
}
function tgCatsGasto() {
  const st = tgEstadoApp();
  const L = st && st.cats && Array.isArray(st.cats.G) ? st.cats.G.map(g => g.n) : ['Otros'];
  if (L.indexOf('Otros') < 0) L.push('Otros');
  return L;
}
function tgFechaTexto(d) { return d === tgHoy() ? 'hoy' : fechaCorta(d); }
function tgBorradorTexto(b, intro) {
  const tipo = b.t === 'I' ? 'Ingreso' : 'Gasto';
  const quien = b.x ? (b.t === 'I' ? ' · de ' : ' · a ') + b.x : '';
  const dup = pendFilas().some(p => p.m === b.m && p.d === b.d && p.t === b.t && (!b.h || !p.h || p.h === b.h)) ? '\n\n⚠️ Ojo: ya tienes uno igual por reconocer. Si es el mismo, toca "Está mal".' : '';
  return (intro || 'Leí esto de tu captura:') + '\n\n' + tipo + ' · ' + monedaTexto(b) + quien + (b.medio ? ' · ' + b.medio : '') + ' · ' + tgFechaTexto(b.d) + (b.h ? ' ' + horaTexto(b.h) : '') +
    '\nCategoría: ' + b.c + dup;
}
const TG_BORRADOR_BOTONES = [[{ text: '✅ Confirmar', callback_data: 'ic_ok' }], [{ text: '✏️ Cambiar categoría', callback_data: 'ic_cat' }], [{ text: '❌ Está mal', callback_data: 'ic_mal' }]];
function tgMostrarBorrador(c, b, intro) {
  // Si el ingreso coincide (mismo monto) con un cobro planificado, pregunta directo si es ese, sin pedir "Confirmar".
  if (b.t === 'I' && coincidencias(tgEstadoApp(), b).length) { c.b = b; return tgIngGuardar(c); }
  tgQuitarBotones(c.msg);
  c.paso = 'confirmar'; c.b = b;
  c.msg = tgEnviar(tgBorradorTexto(b, intro), TG_BORRADOR_BOTONES);
  tgGuardarIng(c);
}
// "50 Juan Yape", "s/ 120.50 depósito de mamá"
function tgLeerIngresoTexto(t) {
  const m = /^\s*(?:s\/\s*)?(\d{1,7}(?:[.,]\d{1,2})?)\s*(?:soles|sol)?\s*(.*)$/i.exec(String(t || ''));
  if (!m) return null;
  const monto = Number(m[1].replace(',', '.'));
  if (!(monto > 0)) return null;
  let resto = m[2].trim(), medio = '';
  const mm = /\b(yape|plin|dep[oó]sito|transferencia|efectivo)\b/i.exec(resto);
  if (mm) { medio = mm[1].charAt(0).toUpperCase() + mm[1].slice(1).toLowerCase().replace('deposito', 'depósito'); resto = (resto.slice(0, mm.index) + resto.slice(mm.index + mm[0].length)).replace(/\s+/g, ' ').trim(); }
  resto = resto.replace(/^(de|del)\s+/i, '').trim();
  return { t: 'I', m: Math.round(monto * 100) / 100, mo: 'PEN', x: resto, medio: medio, d: tgHoy(), h: Utilities.formatDate(new Date(), TZ, 'HH:mm'), c: 'Otros ingresos' };
}
// Gemini lee la captura y devuelve los datos. Sin GEMINI_KEY devuelve {error:'nokey'}.
function tgLeerCaptura(fileId) {
  const key = prop('GEMINI_KEY', '');
  if (!key) return { error: 'nokey' };
  const f = tgApi('getFile', { file_id: fileId });
  if (!f || !f.ok || !f.result || !f.result.file_path) return { error: 'archivo' };
  const img = UrlFetchApp.fetch('https://api.telegram.org/file/bot' + tgToken() + '/' + f.result.file_path, { muteHttpExceptions: true });
  if (img.getResponseCode() !== 200) return { error: 'archivo' };
  const mime = /\.png$/i.test(f.result.file_path) ? 'image/png' : 'image/jpeg';
  // Las capturas son solo para ingresos: las salidas se detectan por los correos del banco.
  const pedido = 'Eres un lector de comprobantes peruanos (Yape, Plin, transferencias, depósitos). La captura la envía el dueño de la cuenta' + (prop('TITULAR', '') ? ' (' + prop('TITULAR', '') + ')' : '') + ' para registrar un INGRESO que recibió. ' +
    'Responde solo JSON: {"es_comprobante":bool,"monto":number,"moneda":"PEN"|"USD","fecha":"YYYY-MM-DD"|"","hora":"HH:MM"|"","persona":string,"medio":"Yape"|"Plin"|"Transferencia"|"Depósito"|"Otro"}. ' +
    'persona = quien envió el dinero; si no se ve, la otra persona del comprobante. Hoy es ' + tgHoy() + '.';
  const modelo = prop('GEMINI_MODELO', GEMINI_MODELO_POR_DEFECTO);
  const r = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + modelo + ':generateContent', {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true, headers: { 'x-goog-api-key': key },
    payload: JSON.stringify({ contents: [{ parts: [{ text: pedido }, { inline_data: { mime_type: mime, data: Utilities.base64Encode(img.getContent()) } }] }],
      generationConfig: { responseMimeType: 'application/json', temperature: 0 } })
  });
  let j;
  try { j = JSON.parse(r.getContentText()); } catch (err) { return { error: 'gemini' }; }
  const txt = j && j.candidates && j.candidates[0] && j.candidates[0].content && j.candidates[0].content.parts && j.candidates[0].content.parts[0] && j.candidates[0].content.parts[0].text;
  let o;
  try { o = JSON.parse(String(txt || '').replace(/^```(?:json)?|```$/g, '')); } catch (err) { return { error: 'gemini' }; }
  return tgBorradorDeCaptura(o);
}
function tgBorradorDeCaptura(o) {
  if (!o || o.es_comprobante === false || !(Number(o.monto) > 0)) return { error: 'nolei' };
  return { t: 'I', m: Math.round(Number(o.monto) * 100) / 100, mo: o.moneda === 'USD' ? 'USD' : 'PEN', x: String(o.persona || '').trim(), medio: String(o.medio || '').trim(),
    d: /^\d{4}-\d{2}-\d{2}$/.test(o.fecha || '') ? o.fecha : tgHoy(), h: /^\d{1,2}:\d{2}$/.test(o.hora || '') ? String(o.hora).padStart(5, '0') : '', c: 'Otros ingresos', cap: 1 };
}
function tgIngPend(b) { return { id: 't-' + Date.now() + '-' + Math.floor(Math.random() * 1e6), o: 'Telegram' + (b.medio ? ' · ' + b.medio : ''), t: b.t, m: b.m, mo: b.mo, d: b.d, h: b.h, x: b.x || (b.t === 'I' ? 'Ingreso' : 'Gasto'), c: b.c, p: false }; }
const TG_OTRO_BOTONES = [[{ text: 'Sí', callback_data: 'in_mas' }, { text: 'No, eso es todo', callback_data: 'in_fin' }]];
// sinMatch = true cuando ya dijiste que no es un cobro planificado.
function tgIngGuardar(c, sinMatch) {
  const b = c.b;
  if (!b) return;
  if (!sinMatch && b.t === 'I') {
    const M = coincidencias(tgEstadoApp(), b);
    if (M.length) {
      tgQuitarBotones(c.msg);
      c.paso = 'match';
      c.msg = tgEnviar(tgTextoCoincidencia(M, true, monedaTexto(b) + (b.x ? ' de ' + b.x : '') + (b.medio ? ' · ' + b.medio : '') + ' · ' + tgFechaTexto(b.d) + (b.h ? ' ' + horaTexto(b.h) : ''), b.cap ? 'tu captura' : 'tu mensaje'), tgBotonesCoincidencia('icm:', M, true));
      tgGuardarIng(c);
      return;
    }
  }
  const p = tgIngPend(b);
  pendAgregar([p]);
  if (sinMatch) { const mt = tgMatch(); mt[p.id] = { no: 1, t: p.t, at: Date.now() }; tgGuardarMatch(mt); }
  tgQuitarBotones(c.msg);
  c.b = null; c.paso = 'otro';
  c.msg = tgEnviar('Listo ✅ ' + (b.t === 'I' ? 'Lo registré en tu app: ya cuenta en tu saldo. Te aviso en la campana por si quieres editarlo.' : 'Quedó en tu app por reconocer (campana). No cuenta en tu saldo hasta que lo reconozcas.') + '\n\n¿Tuviste otro ingreso?', [[{ text: 'Sí', callback_data: 'in_mas' }, { text: 'No, eso es todo', callback_data: 'in_fin' }]]);
  tgGuardarIng(c);
}
// Mensajes de texto o fotos del flujo de ingresos. Devuelve true si lo atendió.
function tgIngMensaje(m) {
  const c = tgIng();
  const foto = Array.isArray(m.photo) && m.photo.length ? m.photo[m.photo.length - 1].file_id
    : m.document && /^image\//.test(m.document.mime_type || '') ? m.document.file_id : '';
  if (foto) {
    const b = tgLeerCaptura(foto);
    if (b.error) {
      c.paso = 'texto'; tgGuardarIng(c);
      tgEnviar(b.error === 'nokey' ? 'Todavía no está activada la lectura de capturas. Mientras tanto escríbelo así: 50 Juan Yape'
        : 'No pude leer esa captura 😕. Envíame otra más nítida o escríbelo así: 50 Juan Yape');
      return true;
    }
    tgMostrarBorrador(c, b);
    return true;
  }
  const texto = String(m.text || '').trim();
  if (/^\/ingreso\b/i.test(texto)) {
    tgQuitarBotones(c.msg);
    c.paso = 'pregunta'; c.hora = tgHora(); c.fecha = tgHoy();
    c.msg = tgEnviar('¿Cómo lo registramos?', [[{ text: '📸 Te mando la captura', callback_data: 'in_foto' }], [{ text: '✍️ Lo escribo', callback_data: 'in_txt' }]]);
    tgGuardarIng(c);
    return true;
  }
  if (tgIngEsperaTexto()) {
    const b = tgLeerIngresoTexto(texto);
    if (!b) { if (c.paso === 'texto') { tgEnviar('No entendí. Escríbelo así: 50 Juan Yape'); return true; } return false; }
    tgMostrarBorrador(c, b, 'Entendí esto:');
    return true;
  }
  return false;
}
// Botones del flujo de ingresos (callback_data que empieza con in_ o ic).
function tgIngBoton(d, msgId, responder) {
  const c = tgIng();
  if (msgId !== c.msg) { responder('Este mensaje ya no está activo.'); tgQuitarBotones(msgId); return; }
  responder();
  if (d === 'in_foto') { tgQuitarBotones(msgId); c.paso = 'foto'; c.msg = null; tgGuardarIng(c); tgEnviar('Listo, envíame la captura 📸'); return; }
  if (d === 'in_txt') { tgQuitarBotones(msgId); c.paso = 'texto'; c.msg = null; tgGuardarIng(c); tgEnviar('Escríbelo así: 50 Juan Yape'); return; }
  if (d === 'in_no' || d === 'in_fin') { tgQuitarBotones(msgId); return tgIngCierre(c); }
  if (d === 'in_mas') {
    tgQuitarBotones(msgId);
    c.paso = 'pregunta';
    c.msg = tgEnviar('¿Cómo lo registramos?', [[{ text: '📸 Te mando la captura', callback_data: 'in_foto' }], [{ text: '✍️ Lo escribo', callback_data: 'in_txt' }]]);
    tgGuardarIng(c);
    return;
  }
  if (!c.b) return;
  if (d === 'ic_ok') return tgIngGuardar(c);
  if (d.indexOf('icm:') === 0) {
    const plan = d.slice(4);
    if (plan === 'n') return tgIngGuardar(c, true);
    const p = tgIngPend(c.b);
    pendAgregar([p]);
    const r = confirmarCoincidencia(p, plan);
    tgQuitarBotones(msgId);
    c.b = null; c.paso = 'otro';
    c.msg = tgEnviar((r ? 'Listo ✅ Marqué ' + r.desc + ' como cobrado (' + soles(r.m) + '). Ya se ve en tu app.' : 'Ese cobro ya no estaba pendiente, así que lo dejé como ingreso nuevo en tu app.') + '\n\n¿Tuviste otro ingreso?', TG_OTRO_BOTONES);
    tgGuardarIng(c);
    return;
  }
  if (d === 'ic_mal') { tgQuitarBotones(msgId); c.b = null; c.paso = 'texto'; c.msg = null; tgGuardarIng(c); tgEnviar('Ok, lo descarté. Envíame otra captura o escríbelo así: 50 Juan Yape'); return; }
  if (d === 'ic_cat') {
    const L = c.b.t === 'I' ? tgCatsIngreso() : tgCatsGasto();
    tgApi('editMessageReplyMarkup', { chat_id: tgChat(), message_id: msgId, reply_markup: { inline_keyboard: L.map((n, i) => [{ text: (n === c.b.c ? '✅ ' : '') + n, callback_data: 'icc:' + i }]) } });
    return;
  }
  if (d.indexOf('icc:') === 0) {
    const L = c.b.t === 'I' ? tgCatsIngreso() : tgCatsGasto(), n = L[Number(d.slice(4))];
    if (n) c.b.c = n;
    tgGuardarIng(c);
    tgApi('editMessageText', { chat_id: tgChat(), message_id: msgId, text: tgBorradorTexto(c.b), reply_markup: { inline_keyboard: TG_BORRADOR_BOTONES } });
  }
}
function instalarIngresosTelegram() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'ingresosTelegram').forEach(t => ScriptApp.deleteTrigger(t));
  HORAS_INGRESOS.forEach(h => ScriptApp.newTrigger('ingresosTelegram').timeBased().everyDays(1).atHour(h).inTimezone(TZ).create());
}
