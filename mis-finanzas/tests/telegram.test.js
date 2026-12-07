// Pruebas del bot de Telegram (apps-script/Code.gs) con Google Sheets y Telegram simulados. Solo datos de prueba.
const test = require('node:test');
const assert = require('node:assert');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

const CODE = fs.readFileSync(path.join(__dirname, '..', 'apps-script', 'Code.gs'), 'utf8');

function parseA1(a1) {
  const [a, b] = a1.split(':');
  const p = s => { const m = /^([A-Z])(\d+)$/.exec(s); return [+m[2], m[1].charCodeAt(0) - 64]; };
  const [r1, c1] = p(a); const [r2, c2] = b ? p(b) : [r1, c1];
  return { r: r1, c: c1, nr: r2 - r1 + 1, nc: c2 - c1 + 1 };
}
function makeSheet(name) {
  const cells = new Map();
  const sheet = {
    name, cells,
    get(r, c) { return cells.get(r + ',' + c); },
    getRange(a, b, nr, nc) {
      const g = a === 'A:A' ? { r: 1, c: 1, nr: 2000, nc: 1 } : typeof a === 'string' ? parseA1(a) : { r: a, c: b, nr: nr || 1, nc: nc || 1 };
      const range = {
        setValues(v) { assert.strictEqual(v.length, g.nr); v.forEach((row, i) => { assert.strictEqual(row.length, g.nc); row.forEach((x, j) => cells.set((g.r + i) + ',' + (g.c + j), x)); }); return range; },
        setValue(x) { cells.set(g.r + ',' + g.c, x); return range; },
        getValue() { const v = cells.get(g.r + ',' + g.c); return v === undefined ? '' : v; },
        getValues() { const o = []; for (let i = 0; i < g.nr; i++) { const row = []; for (let j = 0; j < g.nc; j++) { const v = cells.get((g.r + i) + ',' + (g.c + j)); row.push(v === undefined ? '' : v); } o.push(row); } return o; },
        clearContent() { for (let i = 0; i < g.nr; i++) for (let j = 0; j < g.nc; j++) cells.delete((g.r + i) + ',' + (g.c + j)); return range; },
        setNumberFormat() { return range; }, setFontWeight() { return range; }, getDataValidation() { return null; }
      };
      return range;
    },
    getLastRow() { let m = 0; for (const k of cells.keys()) m = Math.max(m, +k.split(',')[0]); return m; },
    setFrozenRows() {}, hideSheet() { sheet.hidden = true; }
  };
  return sheet;
}
const iso = x => x.getFullYear() + '-' + String(x.getMonth() + 1).padStart(2, '0') + '-' + String(x.getDate()).padStart(2, '0');
const HOY = new Date(), AYER = new Date(HOY.getFullYear(), HOY.getMonth(), HOY.getDate() - 1), LUEGO = new Date(HOY.getFullYear(), HOY.getMonth(), HOY.getDate() + 5);

function load(props = {}) {
  const book = new Map();
  const mails = [], triggers = [], tg = { calls: [], updates: [], nid: 100, uid: 1 };
  const clock = { hour: 9 };
  const ctx = {
    console,
    ContentService: { MimeType: { JSON: 'json' }, createTextOutput: t => ({ text: t, setMimeType() { return this; } }) },
    LockService: { getScriptLock: () => ({ waitLock() {}, releaseLock() {} }) },
    PropertiesService: { getScriptProperties: () => ({ getProperty: k => props[k] || null, setProperty: (k, v) => { props[k] = String(v); } }) },
    MailApp: { sendEmail: o => mails.push(o) },
    Session: { getEffectiveUser: () => ({ getEmail: () => 'dueno@example.com' }) },
    SpreadsheetApp: { getActive: () => ({ getSheetByName: n => book.get(n) || null, insertSheet: n => { const s = makeSheet(n); book.set(n, s); return s; } }) },
    UrlFetchApp: { fetch: (url, opt) => {
      const body = JSON.parse(opt.payload), metodo = url.split('/').pop();
      assert.ok(url.startsWith('https://api.telegram.org/botTOKEN-PRUEBA/'), 'usa el token de la propiedad');
      tg.calls.push({ metodo, body });
      let result = true;
      if (metodo === 'sendMessage') result = { message_id: ++tg.nid };
      if (metodo === 'getUpdates') result = tg.updates.filter(u => u.update_id >= (body.offset || 0));
      return { getContentText: () => JSON.stringify({ ok: true, result }) };
    } },
    Utilities: { formatDate: (d, tz, f) => f === 'H' ? String(clock.hour) : iso(d) },
    ScriptApp: {
      getProjectTriggers: () => triggers,
      deleteTrigger: t => { triggers.splice(triggers.indexOf(t), 1); },
      newTrigger: fn => { const t = { fn, getHandlerFunction: () => fn }; const chain = { timeBased: () => chain, everyDays: () => chain, everyMinutes: m => { t.min = m; return chain; }, atHour: h => { t.hour = h; return chain; }, inTimezone: () => chain, create: () => { triggers.push(t); return t; } }; return chain; }
    }
  };
  vm.createContext(ctx);
  vm.runInContext(CODE, ctx);
  const post = b => JSON.parse(ctx.doPost({ postData: { contents: JSON.stringify(b) } }).text);
  const conv = () => JSON.parse(props.TG_CONV || '{}');
  const enviados = () => tg.calls.filter(c => c.metodo === 'sendMessage');
  const ultimo = () => enviados().slice(-1)[0];
  const textos = desde => enviados().slice(desde).map(c => c.body.text).join('\n---\n');
  const push = u => { u.update_id = tg.uid++; tg.updates.push(u); ctx.revisarTelegram(); };
  const decir = (text, chat = 555) => push({ message: { chat: { id: chat }, text } });
  const tocar = (data, msg = conv().msg, chat = 555) => push({ callback_query: { id: 'q' + tg.uid, data, message: { message_id: msg, chat: { id: chat } } } });
  return { ctx, book, props, mails, triggers, tg, clock, post, conv, enviados, ultimo, textos, decir, tocar };
}

// Datos de prueba (dummy), con la misma forma que guarda la app.
function datosDummy() {
  return {
    cfg: { s0: 0, fx: { r: 3.5 } }, cats: {}, goals: [], ts: 1000,
    mov: [
      { id: 1, t: 'G', c: 'Deudas', d: iso(HOY), m: 300, s: 'P', x: 'Tarjeta cuota 2/3', n: 'Tarjeta', g: 9 },
      { id: 2, t: 'G', c: 'Servicios', d: iso(HOY), m: 95, s: 'P', x: 'Luz' },
      { id: 3, t: 'G', c: 'Suscripciones', d: iso(AYER), m: 50, s: 'P', x: 'Internet' },
      { id: 4, t: 'G', c: 'Deudas', d: iso(LUEGO), m: 450, s: 'P', x: 'Préstamo Juan' },
      { id: 5, t: 'G', c: 'Alimentación', d: iso(HOY), m: 20, s: 'P', x: 'Mercado' },
      { id: 6, t: 'I', c: 'Sueldo', d: iso(HOY), m: 3000, s: 'P', x: 'Sueldo' },
      { id: 7, t: 'G', c: 'Deudas', d: iso(HOY), m: 80, s: 'R', x: 'Celular' }
    ]
  };
}
const filas = st => st.mov.map(v => [String(v.id), v.d, v.t === 'I' ? 'Ingreso' : 'Gasto', v.c, v.x, v.m, v.s === 'R' ? 'Real' : 'Planeado', v.u !== undefined ? v.u : '', v.u !== undefined ? v.r : '', String(v.n || '')]);

function listo(extra = {}) {
  const s = load(Object.assign({ CLAVE: 'k', TELEGRAM_TOKEN: 'TOKEN-PRUEBA', TELEGRAM_CHAT: '555' }, extra));
  const st = datosDummy();
  assert.deepStrictEqual(s.post({ token: 'k', action: 'sync', rows: filas(st), state: JSON.stringify(st), ts: st.ts }), { ok: true });
  return s;
}
const estado = s => JSON.parse(s.post({ token: 'k', action: 'load' }).state);
const fila = (s, id) => { const m = s.book.get('Movimientos'); for (let r = 5; r < 40; r++) if (m.get(r, 1) === String(id)) return m.getRange(r, 1, 1, 10).getValues()[0]; return null; };

test('sin token no hace nada (ni llama a Telegram)', () => {
  const s = load({ CLAVE: 'k' });
  s.ctx.revisarTelegram();
  assert.strictEqual(s.ctx.tgRecordatorio(false), false);
  assert.strictEqual(s.tg.calls.length, 0);
});

test('con token, la sincronización instala la revisión cada minuto, el aviso de las 9 y los repasos de las 2 p. m. y 8 p. m.', () => {
  const s = listo();
  const fns = s.triggers.map(t => t.fn).sort();
  assert.deepStrictEqual(fns, ['avisoDiario', 'repasoTelegram', 'repasoTelegram', 'revisarTelegram']);
  assert.strictEqual(s.triggers.find(t => t.fn === 'revisarTelegram').min, 1);
  assert.strictEqual(s.triggers.find(t => t.fn === 'avisoDiario').hour, 9);
  assert.deepStrictEqual(s.triggers.filter(t => t.fn === 'repasoTelegram').map(t => t.hour), [14, 20]);
  s.post({ token: 'k', action: 'sync', rows: filas(datosDummy()) });
  assert.strictEqual(s.triggers.length, 4, 'no duplica');
  s.ctx.instalarTelegram();
  assert.strictEqual(s.triggers.length, 4, 'reinstalar tampoco duplica');
});

test('/start vincula el primer chat, avisa por correo y luego ignora a otros chats', () => {
  const s = listo({ TELEGRAM_CHAT: '' });
  s.decir('/start', 777);
  assert.strictEqual(s.props.TELEGRAM_CHAT, '777');
  assert.match(s.ultimo().body.text, /quedó vinculado/);
  assert.ok(s.mails.some(m => /Telegram vinculado/.test(m.subject)));
  const n = s.tg.calls.length;
  s.decir('/pagos', 999);
  s.tocar('si', 1, 999);
  assert.strictEqual(s.tg.calls.filter(c => c.metodo !== 'getUpdates').length, s.tg.calls.slice(0, n).filter(c => c.metodo !== 'getUpdates').length, 'un extraño no recibe nada');
});

test('el recordatorio de las 9:00 lista solo los pagos de hoy o vencidos, con total y botones', () => {
  const s = listo();
  s.ctx.avisoDiario();
  const m = s.enviados()[0].body;
  assert.strictEqual(m.chat_id, '555');
  assert.match(m.text, /Recuerda que tienes pendientes estos pagos/);
  assert.match(m.text, /1\. Internet: S\/ 50\.00 \(venció el /);
  assert.match(m.text, /Tarjeta cuota 2\/3: S\/ 300\.00/);
  assert.match(m.text, /Luz: S\/ 95\.00/);
  assert.match(m.text, /Total: S\/ 445\.00/);
  assert.match(m.text, /¿Realizaste algún pago\?/);
  assert.doesNotMatch(m.text, /Préstamo|Mercado|Sueldo|Celular/);
  assert.deepStrictEqual(m.reply_markup.inline_keyboard[0].map(b => b.text), ['Sí', 'No, todavía no']);
  assert.ok(s.mails.length >= 1, 'el correo diario sigue como respaldo');
});

test('un solo pago, completo: llega a la app y a la hoja, y pregunta por otro pago', () => {
  const s = listo();
  s.ctx.tgRecordatorio(false);
  s.tocar('si');
  assert.match(s.ultimo().body.text, /¿Cuáles pagaste\?/);
  const kb = s.ultimo().body.reply_markup.inline_keyboard;
  assert.strictEqual(kb.length, 4);
  assert.deepStrictEqual(kb[3].map(b => b.text), ['Todos', 'Listo']);
  s.tocar('t:1');
  const edit = s.tg.calls.filter(c => c.metodo === 'editMessageReplyMarkup').slice(-1)[0];
  assert.match(edit.body.reply_markup.inline_keyboard[1][0].text, /^✅ 2\. Tarjeta/);
  s.tocar('ok');
  assert.match(s.ultimo().body.text, /Tarjeta cuota 2\/3 \(S\/ 300\.00\)\. ¿Cómo lo pagaste\?/);
  assert.deepStrictEqual(s.ultimo().body.reply_markup.inline_keyboard[0].map(b => b.text), ['Pago completo', 'Pago parcial']);
  s.tocar('comp');
  const t = s.textos(-2);
  assert.match(t, /marqué Tarjeta cuota 2\/3 como pagado en tu app ✅/);
  assert.match(t, /¿Realizaste otro pago\?/);
  const v = estado(s).mov.find(x => x.id === 1);
  assert.strictEqual(v.s, 'R'); assert.ok(v.pa > 0);
  assert.strictEqual(fila(s, 1)[6], 'Real');
  assert.ok(JSON.parse(s.post({ token: 'k', action: 'load' }).ts) > 1000, 'la app verá que hay datos nuevos');
});

test('pago parcial: pide el monto, registra el abono y deja el resto pendiente', () => {
  const s = listo();
  s.ctx.tgRecordatorio(false);
  s.tocar('si'); s.tocar('t:1'); s.tocar('ok'); s.tocar('parc');
  assert.match(s.ultimo().body.text, /¿Cuánto pagaste de Tarjeta cuota 2\/3\? Escribe solo el número/);
  s.decir('hola');
  assert.match(s.ultimo().body.text, /No entendí el monto/);
  s.decir('S/ 120,50');
  assert.match(s.textos(-2), /Registré un abono en Tarjeta cuota 2\/3\. Te quedan S\/ 179\.50 de este pago ✅/);
  const st = estado(s), v = st.mov.find(x => x.id === 1), ab = st.mov.find(x => x.pid === 1);
  assert.strictEqual(v.s, 'P'); assert.strictEqual(v.m, 179.5);
  assert.deepStrictEqual([ab.ab, ab.s, ab.m, ab.x, ab.g, ab.c], [true, 'R', 120.5, 'Tarjeta cuota 2/3 · abono', 9, 'Deudas']);
  assert.strictEqual(fila(s, 1)[5], 179.5);
  const fa = fila(s, ab.id);
  assert.deepStrictEqual([fa[2], fa[3], fa[4], fa[5], fa[6], fa[9]], ['Gasto', 'Deudas', 'Tarjeta cuota 2/3 · abono', 120.5, 'Real', 'Tarjeta']);
  assert.strictEqual(s.book.get('Movimientos').getLastRow(), 5 + 7, 'solo agrega una fila; no borra nada');
});

test('un parcial que cubre todo cuenta como pago completo', () => {
  const s = listo();
  s.ctx.tgRecordatorio(false);
  s.tocar('si'); s.tocar('t:1'); s.tocar('ok'); s.tocar('parc'); s.decir('300');
  assert.match(s.textos(-2), /como pagado en tu app ✅/);
  assert.strictEqual(estado(s).mov.find(x => x.id === 1).s, 'R');
});

test('en Servicios no se ofrece pago parcial', () => {
  const s = listo();
  s.ctx.tgRecordatorio(false);
  s.tocar('si'); s.tocar('t:2'); s.tocar('ok');
  assert.deepStrictEqual(s.ultimo().body.reply_markup.inline_keyboard[0].map(b => b.text), ['Pago completo']);
  assert.match(s.ultimo().body.text, /En Servicios solo se registra el pago completo/);
  s.tocar('parc', s.conv().msg);
  assert.strictEqual(estado(s).mov.find(x => x.id === 2).s, 'P');
});

test('varios pagos: siempre pago completo, sin preguntar parcial', () => {
  const s = listo();
  s.ctx.tgRecordatorio(false);
  s.tocar('si'); s.tocar('t:1'); s.tocar('t:3'); s.tocar('ok');
  assert.match(s.textos(-2), /Marqué como pagados \(pago completo\): Tarjeta cuota 2\/3, Internet ✅/);
  assert.match(s.ultimo().body.text, /¿Realizaste otro pago\?/);
  const st = estado(s);
  assert.strictEqual(st.mov.find(x => x.id === 1).s, 'R');
  assert.strictEqual(st.mov.find(x => x.id === 3).s, 'R');
  assert.strictEqual(st.mov.find(x => x.id === 2).s, 'P');
});

test('desmarcar una casilla y "Listo" sin nada marcado', () => {
  const s = listo();
  s.ctx.tgRecordatorio(false);
  s.tocar('si'); s.tocar('t:1'); s.tocar('t:1'); s.tocar('ok');
  assert.match(s.textos(-2), /No marcaste ningún pago/);
  assert.match(s.ultimo().body.text, /¿Cuáles pagaste\?/);
});

test('"Todos" marca todo como pagado y cierra con agradecimiento', () => {
  const s = listo();
  s.ctx.tgRecordatorio(false);
  s.tocar('si'); s.tocar('todos');
  assert.match(s.textos(-2), /Marqué como pagados \(pago completo\): Internet, Tarjeta cuota 2\/3, Luz ✅/);
  assert.match(s.ultimo().body.text, /¡Gracias! No te queda nada pendiente para hoy 🎉/);
  assert.strictEqual(s.conv().paso, '');
});

test('"¿Realizaste otro pago?" Sí vuelve a mostrar solo lo pendiente; No agradece y recuerda lo que falta', () => {
  const s = listo();
  s.ctx.tgRecordatorio(false);
  s.tocar('si'); s.tocar('t:1'); s.tocar('ok'); s.tocar('comp');
  s.tocar('si');
  const kb = s.ultimo().body.reply_markup.inline_keyboard;
  assert.strictEqual(kb.length, 3, 'solo Internet y Luz + fila de Todos/Listo');
  assert.doesNotMatch(JSON.stringify(kb), /Tarjeta/);
  s.tocar('t:2'); s.tocar('ok'); s.tocar('comp');
  // queda un solo pendiente: "Sí" va directo a completo/parcial
  s.tocar('si');
  assert.match(s.ultimo().body.text, /Internet \(S\/ 50\.00\)\. ¿Cómo lo pagaste\?/);
  s.ctx.tgRecordatorio(false); // nuevo recordatorio
  s.tocar('si'); s.tocar('comp');
  assert.match(s.ultimo().body.text, /No te queda nada pendiente/);
});

test('"No" al final: gracias + lista de lo que queda y recordatorio para mañana', () => {
  const s = listo();
  s.ctx.tgRecordatorio(false);
  s.tocar('si'); s.tocar('t:1'); s.tocar('ok'); s.tocar('comp'); s.tocar('otro_no');
  const t = s.ultimo().body.text;
  assert.match(t, /^Gracias\. Te queda pendiente:/);
  assert.match(t, /Internet: S\/ 50\.00/); assert.match(t, /Luz: S\/ 95\.00/);
  assert.match(t, /Total: S\/ 145\.00/);
  assert.match(t, /Mañana a las 9:00 a\. m\./);
  const n = s.enviados().length;
  s.ctx.repasoTelegram();
  assert.strictEqual(s.enviados().length, n, 'si ya respondió, no repite a las 6 p. m.');
});

test('"No, todavía no": repite a las 2:00 p. m. y a las 8:00 p. m.; de noche, hasta mañana a las 9:00', () => {
  const s = listo();
  s.ctx.tgRecordatorio(false);
  assert.match(s.ultimo().body.text, /^Buenos días\./);
  s.tocar('no');
  assert.match(s.ultimo().body.text, /Te lo recuerdo de nuevo a las 2:00 p\. m\./);
  s.clock.hour = 14;
  s.ctx.repasoTelegram();
  assert.match(s.ultimo().body.text, /^Buenas tardes\. Recuerda que tienes pendientes/);
  s.tocar('no');
  assert.match(s.ultimo().body.text, /Te lo recuerdo de nuevo a las 8:00 p\. m\./);
  s.clock.hour = 20;
  s.ctx.repasoTelegram();
  assert.match(s.ultimo().body.text, /^Buenas noches\. Recuerda/);
  s.tocar('no');
  assert.match(s.ultimo().body.text, /Mañana a las 9:00 a\. m\. te lo vuelvo a recordar/);
  const n = s.enviados().length;
  s.ctx.repasoTelegram();
  assert.strictEqual(s.enviados().length, n, 'después del último repaso no insiste');
});

test('sin respuesta en la mañana, repite a las 2:00 p. m. y a las 8:00 p. m.', () => {
  const s = listo();
  s.ctx.tgRecordatorio(false);
  s.clock.hour = 14;
  s.ctx.repasoTelegram();
  assert.match(s.ultimo().body.text, /^Buenas tardes/);
  assert.ok(s.tg.calls.some(c => c.metodo === 'editMessageReplyMarkup' && c.body.message_id === 101), 'quita los botones del mensaje viejo');
  s.clock.hour = 20;
  s.ctx.repasoTelegram();
  assert.match(s.ultimo().body.text, /^Buenas noches/);
});

test('sin pagos pendientes no escribe, y /pagos lo dice', () => {
  const s = listo();
  s.ctx.tgRecordatorio(false); s.tocar('si'); s.tocar('todos');
  const n = s.enviados().length;
  s.ctx.avisoDiario();
  assert.strictEqual(s.enviados().length, n);
  s.decir('/pagos');
  assert.match(s.ultimo().body.text, /No tienes pagos pendientes para hoy ✅/);
});

test('botones viejos no hacen nada y cada respuesta se procesa una sola vez', () => {
  const s = listo();
  s.ctx.tgRecordatorio(false);
  const viejo = s.conv().msg;
  s.tocar('si'); s.tocar('t:1'); s.tocar('ok');
  s.tocar('comp', viejo);
  assert.strictEqual(estado(s).mov.find(x => x.id === 1).s, 'P');
  const resp = s.tg.calls.filter(c => c.metodo === 'answerCallbackQuery').slice(-1)[0];
  assert.match(resp.body.text, /ya no está activo/);
  const n = s.tg.calls.length;
  s.ctx.revisarTelegram(); // la misma actualización no vuelve a procesarse
  assert.strictEqual(s.tg.calls.filter(c => c.metodo !== 'getUpdates').length, s.tg.calls.slice(0, n).filter(c => c.metodo !== 'getUpdates').length);
  assert.ok(Number(s.props.TG_OFFSET) > 0);
});

test('pago en dólares: se registra con el tipo de cambio de la app', () => {
  const s = load({ CLAVE: 'k', TELEGRAM_TOKEN: 'TOKEN-PRUEBA', TELEGRAM_CHAT: '555' });
  const st = { cfg: { fx: { r: 3.8 } }, ts: 5, mov: [{ id: 1, t: 'G', c: 'Suscripciones', d: iso(HOY), m: 35, u: 10, r: 3.5, s: 'P', x: 'Streaming' }] };
  s.post({ token: 'k', action: 'sync', rows: filas(st), state: JSON.stringify(st), ts: 5 });
  s.ctx.tgRecordatorio(false); s.tocar('si'); s.tocar('comp');
  const v = estado(s).mov[0];
  assert.deepStrictEqual([v.s, v.r, v.m], ['R', 3.8, 38]);
  const f = fila(s, 1);
  assert.deepStrictEqual([f[5], f[6], f[7], f[8]], [38, 'Real', 10, 3.8]);
});

test('hoja sin copia de la app: usa la tabla Movimientos y solo cambia esa fila', () => {
  const s = load({ CLAVE: 'k', TELEGRAM_TOKEN: 'TOKEN-PRUEBA', TELEGRAM_CHAT: '555' });
  s.post({ token: 'k', action: 'sync', rows: filas(datosDummy()) });
  s.book.get('Movimientos').getRange('A2').setValue('nota del usuario');
  s.ctx.tgRecordatorio(false);
  assert.match(s.ultimo().body.text, /Total: S\/ 445\.00/);
  s.tocar('si'); s.tocar('t:1'); s.tocar('ok'); s.tocar('parc'); s.decir('100');
  assert.strictEqual(fila(s, 1)[5], 200);
  assert.strictEqual(fila(s, 1)[6], 'Planeado');
  assert.strictEqual(s.book.get('Movimientos').get(2, 1), 'nota del usuario');
  assert.strictEqual(s.book.get('Movimientos').getLastRow(), 12);
  assert.strictEqual(s.book.get('_app'), undefined, 'no crea la copia si no existía');
});

/* ---------- Comandos nuevos: /saldo, /semana, /gasto, /cobros ---------- */

test('/saldo: saldo real, libre para gastar por día y lo planificado aparte', () => {
  const s = listo();
  const st = datosDummy(); st.cfg.s0 = 1000; st.ts = 2000;
  st.mov.push({ id: 8, t: 'G', c: 'Alimentación', d: iso(HOY), m: 50, s: 'R', x: 'Almuerzos' });
  s.post({ token: 'k', action: 'sync', rows: filas(st), state: JSON.stringify(st), ts: 2000 });
  s.decir('/saldo');
  const t = s.ultimo().body.text;
  // 1000 - 80 (Celular real) - 50 = 870
  assert.match(t, /Tu saldo hoy: S\/ 870\.00/);
  assert.match(t, /Libre para gastar: S\/ 870\.00/);
  assert.match(t, /por día · \d+ días? hasta fin de mes/);
  assert.match(t, /Vas gastando|Ojo: vas gastando/);
  const pend = st.mov.filter(v => v.t === 'G' && v.s === 'P' && v.d.slice(0, 7) <= iso(HOY).slice(0, 7)).reduce((a, v) => a + v.m, 0);
  assert.ok(t.includes('Pagos planificados por hacer: S/ ' + pend.toFixed(2)), t);
  assert.match(t, /Cobros planificados este mes: S\/ 3000\.00/);
});

test('/saldo con saldo negativo lo dice', () => {
  const s = listo();
  s.decir('/saldo');
  assert.match(s.ultimo().body.text, /Tu saldo hoy: S\/ -80\.00/);
  assert.match(s.ultimo().body.text, /cero o negativo/);
});

test('/semana: próximos 7 días agrupados por día, totales y aviso de vencidos', () => {
  const s = listo();
  s.decir('/semana');
  const t = s.ultimo().body.text;
  assert.match(t, /^Tus próximos 7 días:/);
  assert.match(t, /\nHoy \d\d\/\d\d\n/);
  assert.match(t, /  \+ Sueldo: S\/ 3000\.00/);
  assert.match(t, /  − Tarjeta cuota 2\/3: S\/ 300\.00/);
  assert.match(t, /Préstamo Juan: S\/ 450\.00/, 'incluye lo de dentro de 5 días');
  assert.doesNotMatch(t, /Celular/, 'lo ya pagado no aparece');
  assert.match(t, /Pagos: S\/ 865\.00 · Cobros: S\/ 3000\.00/); // 300 + 95 + 20 + 450
  assert.match(t, /Además tienes 1 pago vencido \(S\/ 50\.00\)\. Escribe \/pagos\./);
  assert.ok(t.indexOf('Hoy') < t.indexOf('Préstamo'), 'en orden de fecha');
});

test('/gasto: pide categoría (sin Deudas ni Ahorro), registra en la app y en la hoja', () => {
  const s = listo();
  const st = datosDummy(); st.cats = { I: ['Sueldo'], G: [{ n: 'Ahorro' }, { n: 'Deudas' }, { n: 'Alimentación' }, { n: 'Transporte' }, { n: 'Ocio' }] };
  st.cfg.s0 = 500; st.ts = 3000;
  s.post({ token: 'k', action: 'sync', rows: filas(st), state: JSON.stringify(st), ts: 3000 });
  s.decir('/gasto 25,50 almuerzo con Ana');
  const m = s.ultimo().body;
  assert.match(m.text, /Gasto de S\/ 25\.50 \(almuerzo con Ana\)\. ¿En qué categoría\?/);
  const botones = m.reply_markup.inline_keyboard.flat().map(b => b.text);
  assert.deepStrictEqual(botones, ['Alimentación', 'Transporte', 'Ocio', 'Cancelar']);
  const filasAntes = s.book.get('Movimientos').getLastRow();
  s.tocar('gc:0');
  assert.match(s.ultimo().body.text, /Registré el gasto: almuerzo con Ana · Alimentación · S\/ 25\.50 ✅\nLibre para gastar ahora: S\/ 394\.50/);
  const nuevo = estado(s).mov.find(v => v.x === 'almuerzo con Ana');
  assert.deepStrictEqual([nuevo.t, nuevo.c, nuevo.m, nuevo.s, nuevo.d], ['G', 'Alimentación', 25.5, 'R', iso(HOY)]);
  assert.strictEqual(s.book.get('Movimientos').getLastRow(), filasAntes + 1, 'agrega una sola fila');
  const f = fila(s, nuevo.id);
  assert.deepStrictEqual([f[2], f[3], f[4], f[5], f[6]], ['Gasto', 'Alimentación', 'almuerzo con Ana', 25.5, 'Real']);
});

test('/gasto: monto al final, sin descripción, cancelar y errores', () => {
  const s = listo();
  s.decir('/gasto taxi 12');
  assert.match(s.ultimo().body.text, /Gasto de S\/ 12\.00 \(taxi\)/);
  s.tocar('gx');
  assert.match(s.ultimo().body.text, /no registré nada/);
  assert.ok(!estado(s).mov.some(v => v.x === 'taxi'));
  s.decir('/gasto');
  assert.match(s.ultimo().body.text, /Escribe el monto y una descripción/);
  s.decir('/gasto almuerzo');
  assert.match(s.ultimo().body.text, /Escribe el monto y una descripción/);
  s.decir('/gasto 8');
  s.tocar('gc:1');
  const n = estado(s).mov.find(v => v.m === 8 && v.s === 'R');
  assert.ok(n && n.x === n.c, 'sin descripción usa la categoría');
  s.tocar('gc:1', 1); // botón viejo
  assert.strictEqual(estado(s).mov.filter(v => v.m === 8).length, 1, 'no duplica');
});

test('/cobros: marca un cobro como recibido y pregunta por otro', () => {
  const s = listo();
  const st = datosDummy(); st.ts = 4000;
  st.mov.push({ id: 9, t: 'I', c: 'Otros ingresos', d: iso(AYER), m: 200, s: 'P', x: 'Clases' });
  s.post({ token: 'k', action: 'sync', rows: filas(st), state: JSON.stringify(st), ts: 4000 });
  s.decir('/cobros');
  const t = s.ultimo().body.text;
  assert.match(t, /Estos cobros estaban planificados para hoy:/);
  assert.match(t, /1\. Clases: S\/ 200\.00 \(era para el /);
  assert.match(t, /2\. Sueldo: S\/ 3000\.00/);
  assert.match(t, /¿Ya recibiste alguno\?/);
  s.tocar('si');
  assert.match(s.ultimo().body.text, /¿Cuáles recibiste\?/);
  s.tocar('t:6'); s.tocar('ok');
  assert.match(s.textos(-2), /marqué Sueldo como cobrado en tu app ✅/);
  assert.match(s.ultimo().body.text, /¿Recibiste otro cobro\?/);
  assert.strictEqual(estado(s).mov.find(v => v.id === 6).s, 'R');
  assert.strictEqual(fila(s, 6)[6], 'Real');
  s.tocar('otro_no');
  assert.match(s.ultimo().body.text, /Te queda por cobrar:\n\n1\. Clases/);
  assert.match(s.ultimo().body.text, /Escribe \/cobros cuando lo recibas/);
});

test('/cobros: "Todos", un solo cobro directo, "No, todavía no" y sin cobros', () => {
  const s = listo();
  s.decir('/cobros');
  s.tocar('si'); // un solo cobro: se marca directo
  assert.match(s.textos(-2), /marqué Sueldo como cobrado/);
  assert.match(s.ultimo().body.text, /No te quedan cobros pendientes para hoy 🎉/);
  s.decir('/cobros');
  assert.match(s.ultimo().body.text, /No tienes cobros planificados para hoy ✅/);
  const s2 = listo();
  s2.decir('/cobros'); s2.tocar('no');
  assert.match(s2.ultimo().body.text, /Escribe \/cobros cuando lo recibas/);
  assert.strictEqual(estado(s2).mov.find(v => v.id === 6).s, 'P');
});

test('/cobros no rompe el repaso de pagos pendiente', () => {
  const s = listo();
  s.ctx.tgRecordatorio(false); s.tocar('no');      // espera el repaso de las 2 p. m.
  s.decir('/cobros'); s.tocar('no');
  s.clock.hour = 14;
  s.ctx.repasoTelegram();
  assert.match(s.ultimo().body.text, /^Buenas tardes\. Recuerda que tienes pendientes estos pagos/);
});

test('/ayuda, texto suelto y menú de comandos al instalar', () => {
  const s = listo();
  s.decir('/ayuda');
  assert.match(s.ultimo().body.text, /\/saldo: saldo y libre para gastar/);
  s.decir('hola bot');
  assert.match(s.ultimo().body.text, /^No entendí ese mensaje\.[\s\S]*\/gasto 25 almuerzo/);
  s.ctx.instalarTelegram();
  const cmd = s.tg.calls.filter(c => c.metodo === 'setMyCommands').slice(-1)[0];
  assert.deepStrictEqual(cmd.body.commands.map(c => c.command), ['pagos', 'cobros', 'saldo', 'semana', 'gasto', 'ayuda']);
});
