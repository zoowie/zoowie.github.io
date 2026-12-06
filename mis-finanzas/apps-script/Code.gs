/**
 * Mis Finanzas: puente entre la app y esta hoja de Google, más avisos diarios al celular.
 * Pégalo en Extensiones > Apps Script de la hoja "Control Finanzas".
 *
 * 1) Cambia CLAVE y NTFY_TEMA (más abajo).
 * 2) Implementar > Nueva implementación > Aplicación web
 *    (Ejecutar como: yo / Quién tiene acceso: cualquier usuario). Copia la URL que termina en /exec.
 * 3) Ejecuta una vez la función instalarAvisoDiario y acepta los permisos.
 */

const CLAVE = 'CAMBIA-ESTA-CLAVE';               // la misma que pegas en Ajustes de la app
const NTFY_TEMA = 'mis-finanzas-CAMBIA-ESTE-TEMA'; // tema privado de ntfy: largo y difícil de adivinar
const TZ = 'America/Lima';
const HORA_AVISO = 8;                             // hora del aviso diario (Lima)
const CATEGORIAS_CUOTA = ['Deudas', 'Servicios', 'Suscripciones'];
const ULTIMA_FILA = 1000;                         // la tabla Movimientos va de la fila 5 a la 1000

function doGet() {
  return ContentService.createTextOutput('Mis Finanzas: script activo');
}

function doPost(e) {
  let body;
  try { body = JSON.parse(e.postData.contents); } catch (err) { return salida({ ok: false, error: 'json' }); }
  if (!body || body.token !== CLAVE) return salida({ ok: false, error: 'auth' });
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    if (body.action === 'ping') {
      avisar('Prueba de aviso', 'Los avisos de Mis Finanzas funcionan.', 3);
      return salida({ ok: true });
    }
    if (body.action === 'sync') {
      sincronizar(body);
      return salida({ ok: true });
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
  const p = String(s).split('-');
  return new Date(+p[0], +p[1] - 1, +p[2]);
}

function sincronizar(b) {
  const ss = SpreadsheetApp.getActive();
  const mov = ss.getSheetByName('Movimientos');
  const res = ss.getSheetByName('Resumen');
  if (!mov || !res) throw new Error('faltan hojas');
  const filas = b.rows || [];
  const n = filas.length;
  if (n > ULTIMA_FILA - 5) throw new Error('big');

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
}

/* ---------- Avisos ---------- */

function avisar(titulo, mensaje, prioridad) {
  UrlFetchApp.fetch('https://ntfy.sh', {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify({ topic: NTFY_TEMA, title: titulo, message: mensaje, priority: prioridad || 3, tags: ['moneybag'] }),
    muteHttpExceptions: true
  });
}

function avisoDiario() {
  const mov = SpreadsheetApp.getActive().getSheetByName('Movimientos');
  const ult = mov.getLastRow();
  if (ult < 5) return;
  const datos = mov.getRange(5, 1, ult - 4, 10).getValues();
  const hoy = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
  const t0 = aFecha(hoy).getTime();
  const pend = [];
  datos.forEach(r => {
    if (r[6] !== 'Planeado' || r[2] !== 'Gasto' || CATEGORIAS_CUOTA.indexOf(r[3]) < 0 || !(r[1] instanceof Date)) return;
    const f = Utilities.formatDate(r[1], TZ, 'yyyy-MM-dd');
    const dias = Math.round((aFecha(f).getTime() - t0) / 864e5);
    if (dias <= 1) pend.push({ dias: dias, desc: r[4], monto: Number(r[5]) || 0 });
  });
  if (!pend.length) return;
  pend.sort((a, b) => a.dias - b.dias);
  const lineas = pend.slice(0, 8).map(p =>
    (p.dias < 0 ? 'Vencida' : p.dias === 0 ? 'Hoy' : 'Mañana') + ' · ' + p.desc + ' · S/ ' + p.monto.toFixed(2));
  if (pend.length > 8) lineas.push('y ' + (pend.length - 8) + ' más');
  avisar('Pagos pendientes (' + pend.length + ')', lineas.join('\n'), pend[0].dias <= 0 ? 4 : 3);
}

function instalarAvisoDiario() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'avisoDiario').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('avisoDiario').timeBased().everyDays(1).atHour(HORA_AVISO).inTimezone(TZ).create();
}
