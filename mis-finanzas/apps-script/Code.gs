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

// Pendientes con fecha de hoy o anterior. modo 'pago': gastos "Planeado" de Deudas, Servicios o Suscripciones.
// modo 'cobro': ingresos "Planeado" (sueldo, gratificación, clases...).
function tgPendientes(modo) {
  const cobro = modo === 'cobro';
  const hoy = tgHoy(), out = [], st = tgEstadoApp();
  if (st) {
    st.mov.forEach(v => {
      const ok = cobro ? v && v.t === 'I' : v && v.t === 'G' && !v.ab && CATEGORIAS_CUOTA.indexOf(v.c) >= 0;
      if (ok && v.s === 'P' && String(v.d) <= hoy)
        out.push({ id: String(v.id), desc: String(v.x || v.c), cat: v.c, monto: Number(v.m) || 0, fecha: String(v.d), ing: cobro });
    });
  } else {
    const mov = SpreadsheetApp.getActive().getSheetByName('Movimientos');
    const ult = mov ? Math.min(mov.getLastRow(), ULTIMA_FILA) : 0;
    if (ult >= 5) mov.getRange(5, 1, ult - 4, 10).getValues().forEach(r => {
      const ok = cobro ? r[2] === 'Ingreso' : r[2] === 'Gasto' && CATEGORIAS_CUOTA.indexOf(r[3]) >= 0;
      if (r[0] === '' || !ok || r[6] !== 'Planeado' || !(r[1] instanceof Date)) return;
      const f = Utilities.formatDate(r[1], TZ, 'yyyy-MM-dd');
      if (f <= hoy) out.push({ id: String(r[0]), desc: String(r[4] || r[3]), cat: r[3], monto: Number(r[5]) || 0, fecha: f, ing: cobro });
    });
  }
  return out.sort((a, b) => a.fecha < b.fecha ? -1 : a.fecha > b.fecha ? 1 : 0);
}
function tgLinea(p, i) {
  const hoy = tgHoy();
  return (i + 1) + '. ' + p.desc + ': ' + soles(p.monto) + (p.fecha < hoy ? (p.ing ? ' (era para el ' : ' (venció el ') + fechaCorta(p.fecha) + ')' : '');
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
// /cobros: los ingresos planificados de hoy (o atrasados) para marcarlos como recibidos.
function tgCobros() {
  const pend = tgPendientes('cobro'), c = tgConv(), hoy = tgHoy();
  if (!pend.length) { tgEnviar('No tienes cobros planificados para hoy ✅'); return; }
  tgQuitarBotones(c.msg);
  const msg = tgEnviar('Estos cobros estaban planificados para hoy:\n\n' + pend.map(tgLinea).join('\n') + '\n\nTotal: ' + tgTotal(pend) + '\n\n¿Ya recibiste alguno?',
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
    if (!pend.length) tgEnviar('¡Listo! No te quedan cobros pendientes para hoy 🎉');
    else tgEnviar('Gracias. Te queda por cobrar:\n\n' + pend.map(tgLinea).join('\n') + '\n\nTotal: ' + tgTotal(pend) + '\n\nEscribe /cobros cuando lo recibas.');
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
const TG_AYUDA = 'Comandos:\n/pagos: pagos de hoy y vencidos\n/cobros: cobros planificados de hoy\n/saldo: saldo y libre para gastar\n/semana: pagos y cobros de los próximos 7 días\n/gasto 25 almuerzo: registra un gasto de hoy';
const TG_COMANDOS = [
  { command: 'pagos', description: 'Pagos de hoy y vencidos' },
  { command: 'cobros', description: 'Cobros planificados de hoy' },
  { command: 'saldo', description: 'Saldo y libre para gastar' },
  { command: 'semana', description: 'Pagos y cobros de los próximos 7 días' },
  { command: 'gasto', description: 'Registrar un gasto: /gasto 25 almuerzo' },
  { command: 'ayuda', description: 'Ver los comandos' }
];
const TG_FIJOS = ['Deudas', 'Ahorro', 'Servicios', 'Suscripciones']; // igual que la app: no cuentan para el ritmo diario
const TG_SIN_CHAT = ['Deudas', 'Ahorro'];  // se registran desde la app (cuotas y metas)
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

// /saldo: el mismo cálculo de "Libre para gastar" de la app (solo el saldo real; lo planificado se muestra aparte).
function tgSaldo() {
  const D = tgDatos(), hoy = tgHoy(), cm = hoy.slice(0, 7), f = aFecha(hoy);
  const dia = f.getDate(), dim = new Date(f.getFullYear(), f.getMonth() + 1, 0).getDate(), left = dim - dia + 1;
  const sr = r2(D.s0 + D.mov.filter(v => v.s === 'R').reduce((a, v) => a + (v.t === 'I' ? v.m : -v.m), 0));
  const libre = Math.max(0, sr), porDia = libre / left;
  const pagos = D.mov.filter(v => v.t === 'G' && v.s === 'P' && String(v.d).slice(0, 7) <= cm).reduce((a, v) => a + v.m, 0);
  const cobros = D.mov.filter(v => v.t === 'I' && v.s === 'P' && String(v.d).slice(0, 7) === cm).reduce((a, v) => a + v.m, 0);
  const vari = D.mov.filter(v => v.t === 'G' && v.s === 'R' && String(v.d).slice(0, 7) === cm && v.d <= hoy && TG_FIJOS.indexOf(v.c) < 0).reduce((a, v) => a + v.m, 0);
  const ritmo = vari / dia;
  const L = ['Tu saldo hoy: ' + soles(sr), 'Libre para gastar: ' + soles(libre)];
  if (libre > 0) L.push('≈ ' + soles(porDia) + ' por día · ' + left + (left === 1 ? ' día' : ' días') + ' hasta fin de mes');
  else L.push('Tu saldo real está en cero o negativo.');
  if (ritmo > 0) L.push(ritmo > porDia + 0.005 ? 'Ojo: vas gastando ' + soles(ritmo) + ' por día, más de lo que te alcanza.' : 'Vas gastando ' + soles(ritmo) + ' por día: estás dentro de lo planificado.');
  L.push('');
  L.push('Pagos planificados por hacer: ' + soles(pagos));
  L.push('Cobros planificados este mes: ' + soles(cobros));
  if (pagos > 0.005) L.push('Los pagos planificados se descuentan cuando los marcas como pagados.');
  return L.join('\n');
}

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

// /gasto 25 almuerzo: pide la categoría con botones y registra un gasto real de hoy.
function tgGasto(c, resto) {
  const partes = String(resto).trim().split(/\s+/).filter(Boolean);
  let m = NaN, i = -1;
  if (partes.length) { m = tgMonto(partes[0]); i = 0; if (!(m > 0)) { m = tgMonto(partes[partes.length - 1]); i = partes.length - 1; } }
  if (!(m > 0)) { tgEnviar('Escribe el monto y una descripción, por ejemplo:\n/gasto 25 almuerzo'); return; }
  if (m > 1000000) { tgEnviar('Ese monto parece muy alto. Revísalo y vuelve a intentarlo.'); return; }
  const x = partes.filter((_, k) => k !== i).join(' ').slice(0, 80);
  const D = tgDatos();
  let cats = D.st && D.st.cats && Array.isArray(D.st.cats.G) ? D.st.cats.G.map(g => String(g && g.n || g)) : ['Servicios', 'Ropa', 'Alimentación', 'Transporte', 'Salud', 'Educación', 'Hogar', 'Ocio', 'Suscripciones', 'Otros'];
  cats = cats.filter(n => n && TG_SIN_CHAT.indexOf(n) < 0).slice(0, 20);
  const filas = [];
  cats.forEach((n, k) => { if (k % 2 === 0) filas.push([]); filas[filas.length - 1].push({ text: n, callback_data: 'gc:' + k }); });
  filas.push([{ text: 'Cancelar', callback_data: 'gx' }]);
  tgQuitarBotones(c.msg);
  c.paso = 'gcat'; c.gasto = { m: r2(m), x: x, cats: cats }; c.sel = [];
  c.msg = tgEnviar('Gasto de ' + soles(m) + (x ? ' (' + x + ')' : '') + '. ¿En qué categoría?', filas);
  tgGuardarConv(c);
}
function tgCrearGasto(cat, monto, desc) {
  const hoy = tgHoy(), st = tgEstadoApp(), x = desc || cat;
  let id = Date.now();
  if (st) {
    while (st.mov.some(v => v && v.id === id)) id++;
    st.mov.push({ id: id, t: 'G', c: cat, d: hoy, m: monto, s: 'R', x: x, n: x });
    st.ts = Date.now();
    guardarEstado(JSON.stringify(st), st.ts);
  }
  const mov = SpreadsheetApp.getActive().getSheetByName('Movimientos');
  const ult = mov ? Math.min(mov.getLastRow(), ULTIMA_FILA) : 0;
  if (mov && ult < ULTIMA_FILA) mov.getRange(Math.max(ult, 4) + 1, 1, 1, 10).setValues([[String(id), aFecha(hoy), 'Gasto', cat, x, monto, 'Real', '', '', x]]);
  let libre = null;
  if (st) libre = Math.max(0, r2((Number(st.cfg && st.cfg.s0) || 0) + st.mov.filter(v => v && v.s === 'R').reduce((a, v) => a + (v.t === 'I' ? v.m : -v.m), 0)));
  return { desc: x, libre: libre };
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
    if (/^\/(pagos|start)\b/i.test(texto)) {
      if (!tgRecordatorio(false)) tgEnviar('No tienes pagos pendientes para hoy ✅');
      return;
    }
    if (/^\/cobros\b/i.test(texto)) return tgCobros();
    if (/^\/saldo\b/i.test(texto)) return tgEnviar(tgSaldo());
    if (/^\/semana\b/i.test(texto)) return tgEnviar(tgSemana());
    if (/^\/gasto\b/i.test(texto)) return tgGasto(c, texto.replace(/^\/gasto(@\w+)?/i, ''));
    if (/^\/(ayuda|help)\b/i.test(texto)) return tgEnviar(TG_AYUDA);
    if (c.paso === 'monto') {
      const p = tgPendientes().find(x => x.id === c.id);
      if (!p) { tgEnviar('Ese pago ya no está pendiente.'); return tgSiguiente(c); }
      const n = tgMonto(texto);
      if (!(n > 0)) { tgEnviar('No entendí el monto. Escribe solo el número, por ejemplo 120'); return; }
      return tgPagado(c, tgAplicar(p.id, n));
    }
    tgEnviar('No entendí ese mensaje.\n\n' + TG_AYUDA);
    return;
  }
  const q = u.callback_query;
  if (!q || !q.message || !q.message.chat) return;
  if (!chatDueno || String(q.message.chat.id) !== chatDueno) return;
  const d = String(q.data || ''), c = tgConv(), msgId = q.message.message_id;
  const activo = msgId === c.msg;
  const responder = txt => tgApi('answerCallbackQuery', txt ? { callback_query_id: q.id, text: txt } : { callback_query_id: q.id });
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
  if (d.indexOf('gc:') === 0 && c.paso === 'gcat' && c.gasto) {
    const g = c.gasto, cat = g.cats[Number(d.slice(3))];
    c.paso = ''; c.msg = null; c.gasto = null; tgGuardarConv(c);
    if (!cat) return;
    const r = tgCrearGasto(cat, g.m, g.x);
    tgEnviar('Registré el gasto: ' + r.desc + ' · ' + cat + ' · ' + soles(g.m) + ' ✅' + (r.libre !== null ? '\nLibre para gastar ahora: ' + soles(r.libre) : ''));
    return;
  }
  if (d === 'gx' && c.paso === 'gcat') { c.paso = ''; c.msg = null; c.gasto = null; tgGuardarConv(c); tgEnviar('Listo, no registré nada.'); return; }
  if (d === 'si') { c.gasto = null; return tgElegir(c); }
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
    if (!r || !r.ok || !Array.isArray(r.result)) return;
    r.result.forEach(u => {
      p.setProperty('TG_OFFSET', String(u.update_id + 1)); // antes de procesar: nunca se procesa dos veces
      try { tgProcesar(u); } catch (err) {}
    });
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

function instalarTelegram() {
  tgApi('deleteWebhook', {});
  ScriptApp.getProjectTriggers().filter(t => ['revisarTelegram', 'repasoTelegram'].indexOf(t.getHandlerFunction()) >= 0).forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('revisarTelegram').timeBased().everyMinutes(1).create();
  HORAS_REPASO.forEach(h => ScriptApp.newTrigger('repasoTelegram').timeBased().everyDays(1).atHour(h).inTimezone(TZ).create());
  instalarAvisoDiario(); // vuelve a crear el aviso diario con la hora actual de HORA_AVISO
  tgApi('setMyCommands', { commands: TG_COMANDOS }); // menú de comandos en Telegram
  PropertiesService.getScriptProperties().setProperty('TG_INSTALADO', '1');
}
