// Pruebas del registro automático (apps-script/Code.gs): lector de correos del banco, lista "por reconocer"
// y el flujo de ingresos por Telegram (captura con Gemini simulado o texto). Solo datos de prueba.
const test = require('node:test');
const assert = require('node:assert');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

const CODE = fs.readFileSync(path.join(__dirname, '..', 'apps-script', 'Code.gs'), 'utf8');
const iso = x => x.getFullYear() + '-' + String(x.getMonth() + 1).padStart(2, '0') + '-' + String(x.getDate()).padStart(2, '0');
const HOY = iso(new Date());

function makeSheet(name) {
  const cells = new Map();
  const sheet = {
    name, cells,
    getRange(a, b, nr, nc) {
      const g = a === 'A:A' ? { r: 1, c: 1, nr: 2000, nc: 1 } : { r: a, c: b, nr: nr || 1, nc: nc || 1 };
      if (typeof a === 'string' && a !== 'A:A') { const m = /^([A-Z])(\d+)(?::([A-Z])(\d+))?$/.exec(a); g.r = +m[2]; g.c = m[1].charCodeAt(0) - 64; g.nr = m[4] ? +m[4] - g.r + 1 : 1; g.nc = m[3] ? m[3].charCodeAt(0) - 64 - g.c + 1 : 1; }
      const range = {
        setValues(v) { v.forEach((row, i) => row.forEach((x, j) => cells.set((g.r + i) + ',' + (g.c + j), x))); return range; },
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

// Correos de ejemplo con el mismo formato que mandan Yape, Interbank y BCP (nombres y números inventados).
const CORREOS = {
  bcp: { de: 'BCP Notificaciones <notificaciones@notificacionesbcp.com.pe>', asunto: 'Realizaste un consumo con tu Tarjeta de Débito BCP - Servicio de Notificaciones BCP',
    cuerpo: '| Hola *Ana Lucía,* Realizaste un consumo de *S/ 10.00* con tu *Tarjeta de Débito BCP* en *Okt*Tienda Prueba PE.* Por tu seguridad, te enviamos los *datos de tu operación.* |\n| *Monto* |\n| Total del consumo | *S/ 10.00* |\n| *Datos de la operación* |\n| Operación realizada | *Consumo Tarjeta de Débito* |\n| Fecha y hora | *08 de diciembre de 2026 - 02:27 PM* |\n| Número de Tarjeta de Débito | *************0000* |\n| Empresa | *Okt*Tienda Prueba PE* |\n| Número de operación | *111111* |' },
  yapeo: { de: 'YAPE Notificaciones <notificaciones@yape.pe>', asunto: 'Por tu seguridad, te notificaremos por cada yapeo que realices',
    cuerpo: '*¡Hola, ANA LUCIA PRUEBA T.!*\n\n*¡Acabas de yapear exitosamente!*\n\n*Monto de yapeo**\n\nS/ 5.00\n\nYapero ANA LUCIA PRUEBA T. Tu número de celular XXXXXXXXX000 Fecha y Hora de la operación 06 diciembre 2026 - 11:47 a. m. Celular del Beneficiario Nombre del Beneficiario PAGOEFECTIVO 445900000 Nº de operación 4440000\n\n*Por tu seguridad, te notificaremos por cada\nyapeo que realices.' },
  pagoYape: { de: 'notificaciones@yape.pe', asunto: 'Pago exitoso',
    cuerpo: 'Hola ANA,\n¡Tu pago en TIENDA-PRUEBA\n fue exitoso!\n\nMonto total S/ 15.82\n\nFecha y hora: 07 diciembre 2026 - 07:53 p. m.\n\nTitular: ANA LUCIA PRUEBA TORRES' },
  plinPropio: { de: 'Interbank Servicio al Cliente <servicioalcliente@netinterbank.com.pe>', asunto: 'Constancia de Pago Plin',
    cuerpo: ' Interbank | Constancia de Pago Plin\n| Hola, ANA, te enviamos tu Constancia de Pago Plin |\n| Código de operación | 70000000 |\n| Fecha y hora | 04 Dic 2026 05:23 PM |\n| Cuenta cargo | Cuenta Simple Soles 000 0000000000 |\n| Destinatario | Ana L Prueba T |\n| Destino | Yape |\n| Monto y moneda | S/ 5.74 |' },
  plinOtro: { de: 'servicioalcliente@netinterbank.com.pe', asunto: 'Constancia de Pago Plin',
    cuerpo: '| Fecha y hora | 03 Dic 2026 9:05 AM |\n| Destinatario | Juan Perez G |\n| Destino | Plin |\n| Monto y moneda | S/ 1,250.50 |' },
  transfUsd: { de: 'servicioalcliente@netinterbank.com.pe', asunto: 'Constancia de transferencia',
    cuerpo: '| Código de operación | 00000000 |\n| Fecha y hora | 04 Dic 2026 7:20 PM |\n| Cuenta cargo | Cuenta Simple Dólares 000 |\n| Destinatario | PEREZ JUA** GOM** 1073300000000 |\n| Moneda y monto | US$ 85.00 |' },
  debitoIbk: { de: 'servicioalcliente@netinterbank.com.pe', asunto: 'Constancia de Pago',
    cuerpo: '| Fecha y hora | 30 Nov 2026 10:14 PM |\n| Medio de pago | Débito Clásica 000000******0000 |\n| Comercio | IZI*RESTAURANTE PRUEBA |\n| Moneda y monto | S/ 12.00 |' },
  cambio: { de: 'servicioalcliente@netinterbank.com.pe', asunto: 'Constancia de Cambio de moneda', cuerpo: '| Fecha y hora | 04 Dic 2026 7:00 PM |\n| Monto | S/ 300.00 |' },
  transfBcp: { de: 'notificaciones@notificacionesbcp.com.pe', asunto: 'Constancia de Transferencia - Servicio de Notificaciones BCP',
    cuerpo: '| Hola *Ana,* realizaste una transferencia. |\n| Monto transferido | *S/ 200.00* |\n| Fecha y hora | *08 de diciembre de 2026 - 06:10 PM* |\n| Beneficiario | *Juan Perez G* |\n| Número de operación | *123* |' },
  servicioBcp: { de: 'notificaciones@notificacionesbcp.com.pe', asunto: 'Constancia de Pago de Servicio',
    cuerpo: '| Realizaste el pago de un servicio |\n| Empresa | *Luz del Sur* |\n| Importe | *S/ 95.40* |\n| Fecha y hora | *05 de diciembre de 2026 - 10:00 AM* |' },
  creditoIbk: { de: 'servicioalcliente@netinterbank.com.pe', asunto: 'Realizaste un consumo con tu Tarjeta de Crédito',
    cuerpo: '| Fecha y hora | 06 Dic 2026 8:15 PM |\n| Comercio | CINE PRUEBA |\n| Moneda y monto | S/ 32.00 |' },
  publicidad: { de: 'bcpcomunica@email.bcp.com.pe', asunto: '¡GANASTE CON TU APP! Descubre los beneficios de realizar un pago de servicios',
    cuerpo: 'Paga tus servicios desde S/ 28.90 y gana. Válido hasta el 08 de diciembre de 2026 - 11:59 PM' },
  claveBcp: { de: 'notificaciones@notificacionesbcp.com.pe', asunto: 'Constancia de Configuración de Clave', cuerpo: 'Realizaste el cambio de clave el 08 de diciembre de 2026 - 01:00 PM. Cargo S/ 0.00' },
  yapeoBcp: { de: 'BCP Notificaciones <notificaciones@notificacionesbcp.com.pe>', asunto: 'Constancia de Yapeo a Celular - Servicio de Notificaciones BCP',
    cuerpo: '| Hola *Ana Lucía,* Realizaste un yapeo a celular de *S/ 6.00* desde tu *Clasica Soles.* A continuación, te enviamos los datos de tu operación. |\n| |\n| *Montos* |\n| |\n\n| |\n| Monto enviado | *S/ 6.00* |\n\n| |\n| *Datos de la operación* |\n| Operación realizada | *Yapear a celular* |\n| Fecha y hora | *18 de diciembre de 2026 - 08:29 PM* |\n| Enviado a | *Ju*** Pe*** G.* *** **2 071 |\n| Destino | *Banco Prueba* |\n| Número de operación | [*00000000*](#) |' },
  entreMisCuentas: { de: 'notificaciones@notificacionesbcp.com.pe', asunto: 'Constancia de Transferencia Entre mis Cuentas - Servicio de Notificaciones BCP',
    cuerpo: '| Hola *Ana,* Realizaste una transferencia de *S/ 5.00* desde tu *Clasica.* |\n| *Montos* |\n| Monto transferido | *S/ 5.00* |\n| Fecha y hora | *17 de diciembre de 2026 - 02:50 PM* |' },
  rechazo: { de: 'notificaciones@notificacionesbcp.com.pe', asunto: 'Se rechazó tu compra por fondos insuficientes', cuerpo: 'Se rechazó tu compra de S/ 20.00 el 08 de diciembre de 2026 - 01:00 PM' }
};

function load(props0 = {}, opt = {}) {
  const props = Object.assign({}, props0);
  const book = new Map(), triggers = [], mails = [], logs = [];
  const tg = { calls: [], updates: [], nid: 100, uid: 1 }, gem = { calls: [], respuesta: opt.gemini };
  const clock = { hour: 15 };
  const bandeja = (opt.correos || []).map((k, i) => ({ id: 'm' + i, k, fecha: opt.fechaCorreo || new Date() }));
  const ctx = {
    console,
    Logger: { log: x => logs.push(x) },
    ContentService: { MimeType: { JSON: 'json', JAVASCRIPT: 'js' }, createTextOutput: t => ({ text: t, setMimeType() { return this; } }) },
    LockService: { getScriptLock: () => ({ waitLock() {}, releaseLock() {} }) },
    PropertiesService: { getScriptProperties: () => ({ getProperty: k => props[k] || null, setProperty: (k, v) => { props[k] = String(v); } }) },
    MailApp: { sendEmail: o => mails.push(o) },
    Session: { getEffectiveUser: () => ({ getEmail: () => 'dueno@example.com' }) },
    SpreadsheetApp: { getActive: () => ({ getSheetByName: n => book.get(n) || null, insertSheet: n => { const s = makeSheet(n); book.set(n, s); return s; } }) },
    GmailApp: { search: (q) => { gem.q = q; return [{ getMessages: () => bandeja.map(b => ({ getId: () => b.id, getDate: () => b.fecha, getFrom: () => CORREOS[b.k].de, getSubject: () => CORREOS[b.k].asunto, getPlainBody: () => CORREOS[b.k].cuerpo, getBody: () => '' })) }]; } },
    Utilities: {
      formatDate: (d, tz, f) => f === 'H' ? String(clock.hour) : f === 'HH:mm' ? String(clock.hour).padStart(2, '0') + ':10' : iso(d),
      base64Encode: () => 'BASE64'
    },
    UrlFetchApp: { fetch: (url, o) => {
      if (url.startsWith('https://api.telegram.org/file/')) return { getResponseCode: () => 200, getContent: () => [1, 2, 3] };
      if (url.startsWith('https://generativelanguage.googleapis.com/')) {
        gem.calls.push({ url, o });
        return { getContentText: () => JSON.stringify({ candidates: [{ content: { parts: [{ text: JSON.stringify(gem.respuesta) }] } }] }) };
      }
      const body = JSON.parse(o.payload), metodo = url.split('/').pop();
      tg.calls.push({ metodo, body });
      let result = true;
      if (metodo === 'sendMessage') result = { message_id: ++tg.nid };
      if (metodo === 'getUpdates') result = tg.updates.filter(u => u.update_id >= (body.offset || 0));
      if (metodo === 'getFile') result = { file_path: 'photos/file_1.jpg' };
      return { getContentText: () => JSON.stringify({ ok: true, result }) };
    } },
    ScriptApp: {
      WeekDay: { MONDAY: 'MONDAY' },
      getProjectTriggers: () => triggers,
      deleteTrigger: t => { triggers.splice(triggers.indexOf(t), 1); },
      newTrigger: fn => { const t = { fn, getHandlerFunction: () => fn }; const chain = { timeBased: () => chain, everyDays: () => chain, everyMinutes: m => { t.min = m; return chain; }, onWeekDay: w => { t.dia = w; return chain; }, atHour: h => { t.hour = h; return chain; }, inTimezone: () => chain, create: () => { triggers.push(t); return t; } }; return chain; }
    }
  };
  vm.createContext(ctx);
  vm.runInContext(CODE, ctx);
  const post = b => JSON.parse(ctx.doPost({ postData: { contents: JSON.stringify(b) } }).text);
  const ing = () => JSON.parse(props.TG_ING || '{}');
  const enviados = () => tg.calls.filter(c => c.metodo === 'sendMessage');
  const ultimo = () => enviados().slice(-1)[0];
  const push = u => { u.update_id = tg.uid++; tg.updates.push(u); ctx.revisarTelegram(); };
  const decir = (text, chat = 555) => push({ message: { chat: { id: chat }, from: { first_name: 'ANA' }, text } });
  const foto = (chat = 555) => push({ message: { chat: { id: chat }, from: { first_name: 'Ana' }, photo: [{ file_id: 'chica' }, { file_id: 'grande' }] } });
  const tocar = (data, msg = ing().msg, chat = 555) => push({ callback_query: { id: 'q' + tg.uid, data, message: { message_id: msg, chat: { id: chat } } } });
  const pend = () => post({ token: 'k', action: 'load' }).pend;
  return { ctx, book, props, triggers, tg, gem, clock, logs, post, ing, enviados, ultimo, decir, foto, tocar, pend };
}
const BASE = { CLAVE: 'k', TELEGRAM_TOKEN: 'TOKEN-PRUEBA', TELEGRAM_CHAT: '555', TITULAR: 'Ana Lucía Prueba Torres' };
const estadoApp = (s, extra = {}) => {
  const st = Object.assign({ cfg: { s0: 0 }, cats: { I: ['Sueldo', 'Freelance', 'Otros ingresos'], G: [{ n: 'Ocio' }, { n: 'Otros' }] }, goals: [], mov: [], ts: 10 }, extra);
  assert.deepStrictEqual(s.post({ token: 'k', action: 'sync', rows: [], state: JSON.stringify(st), ts: st.ts, borrar: true }), { ok: true });
};

test('lee el consumo con débito BCP (el ejemplo de S/ 10.00)', () => {
  const s = load(BASE);
  const c = CORREOS.bcp, r = s.ctx.leerCorreoBanco(c.de, c.asunto, c.cuerpo, 'abc');
  assert.deepStrictEqual(JSON.parse(JSON.stringify(r)), { id: 'c-abc', o: 'Débito BCP', t: 'G', m: 10, mo: 'PEN', d: '2026-12-08', h: '14:27', x: 'Okt Tienda Prueba PE', c: '', p: false });
});

test('lee yapeos, pagos con Yape, Plin, transferencias en dólares y débito Interbank', () => {
  const s = load(BASE), L = k => JSON.parse(JSON.stringify(s.ctx.leerCorreoBanco(CORREOS[k].de, CORREOS[k].asunto, CORREOS[k].cuerpo, k)));
  const y = L('yapeo');
  assert.deepStrictEqual([y.o, y.m, y.d, y.h, y.x, y.p], ['Yape', 5, '2026-12-06', '11:47', 'PAGOEFECTIVO', false]);
  const p = L('pagoYape');
  assert.deepStrictEqual([p.o, p.m, p.d, p.h, p.x], ['Yape', 15.82, '2026-12-07', '19:53', 'TIENDA-PRUEBA']);
  const o = L('plinOtro');
  assert.deepStrictEqual([o.o, o.m, o.d, o.h, o.x, o.p], ['Plin', 1250.5, '2026-12-03', '09:05', 'Juan Perez G', false]);
  const u = L('transfUsd');
  assert.deepStrictEqual([u.o, u.m, u.mo, u.h, u.x], ['Transferencia Interbank', 85, 'USD', '19:20', 'PEREZ JUA GOM']);
  const d = L('debitoIbk');
  assert.deepStrictEqual([d.o, d.m, d.d, d.h, d.x], ['Débito Interbank', 12, '2026-11-30', '22:14', 'IZI RESTAURANTE PRUEBA']);
});

test('marca los pases entre tus propias cuentas y no lee cambios de moneda ni compras rechazadas', () => {
  const s = load(BASE), L = k => s.ctx.leerCorreoBanco(CORREOS[k].de, CORREOS[k].asunto, CORREOS[k].cuerpo, k);
  assert.strictEqual(L('plinPropio').p, true, 'Plin a tu propio Yape');
  assert.strictEqual(L('plinOtro').p, false);
  assert.strictEqual(L('cambio'), null);
  assert.strictEqual(L('rechazo'), null);
  const sinTitular = load({ CLAVE: 'k' });
  assert.strictEqual(sinTitular.ctx.leerCorreoBanco(CORREOS.plinPropio.de, CORREOS.plinPropio.asunto, CORREOS.plinPropio.cuerpo, 'x').p, false, 'sin TITULAR no adivina');
});

test('cada 15 min guarda lo nuevo una sola vez, avisa por Telegram y la app lo recibe en load', () => {
  const s = load(BASE, { correos: ['bcp', 'plinPropio', 'cambio'] });
  estadoApp(s);
  const n = s.ctx.revisarCorreos();
  assert.strictEqual(n.length, 2);
  assert.match(s.gem.q, /^from:\(yape\.pe OR netinterbank\.com\.pe OR interbank\.pe OR notificacionesbcp\.com\.pe OR bcp\.com\.pe OR viabcp\.com\) newer_than:3d$/);
  assert.ok(s.book.get('_pend').hidden, 'la pestaña _pend queda oculta');
  assert.match(s.ultimo().body.text, /Detecté 2 salidas nuevas[\s\S]*Débito BCP · Okt Tienda Prueba PE · S\/ 10\.00 · 08\/12\/2026 2:27 p\. m\.[\s\S]*pase entre tus cuentas[\s\S]*No cuentan en tu saldo/);
  assert.strictEqual(s.ctx.revisarCorreos().length, 0, 'no duplica');
  const p = s.pend();
  assert.deepStrictEqual(p.map(x => [x.id, x.o, x.t, x.m, x.d, x.h, x.p]), [['c-m0', 'Débito BCP', 'G', 10, '2026-12-08', '14:27', false], ['c-m1', 'Plin', 'G', 5.74, '2026-12-04', '17:23', true]]);
});

test('lo reconocido o descartado en la app (ack o movimiento con src) ya no vuelve', () => {
  const s = load(BASE, { correos: ['bcp', 'plinPropio', 'yapeo'] });
  estadoApp(s);
  s.ctx.revisarCorreos();
  assert.strictEqual(s.pend().length, 3);
  estadoApp(s, { ack: ['c-m1'], mov: [{ id: 5, t: 'G', c: 'Ocio', d: '2026-12-08', m: 10, s: 'R', x: 'Okt Tienda Prueba PE', src: 'c-m0' }], ts: 20 });
  assert.deepStrictEqual(s.pend().map(p => p.id), ['c-m2']);
  s.ctx.revisarCorreos();
  assert.deepStrictEqual(s.pend().map(p => p.id), ['c-m2'], 'ni al volver a leer los correos');
});

test('no lee correos anteriores a la instalación ni si LEER_CORREOS = no', () => {
  const s = load(Object.assign({ LECTOR_DESDE: String(Date.now()) }, BASE), { correos: ['bcp'], fechaCorreo: new Date(Date.now() - 3600e3) });
  assert.strictEqual(s.ctx.revisarCorreos().length, 0);
  const apagado = load(Object.assign({ LEER_CORREOS: 'no' }, BASE), { correos: ['bcp'] });
  assert.strictEqual(apagado.ctx.revisarCorreos().length, 0);
  assert.strictEqual(apagado.gem.q, undefined, 'ni siquiera busca');
});

test('probarLectorCorreos solo muestra lo que detectaría, sin guardar', () => {
  const s = load(BASE, { correos: ['bcp', 'cambio'] });
  const out = s.ctx.probarLectorCorreos();
  assert.match(out[0], /Débito BCP · Okt Tienda Prueba PE · S\/ 10\.00 · 2026-12-08 14:27/);
  assert.match(out[1], /no es salida/);
  assert.strictEqual(s.book.get('_pend'), undefined);
});

test('3 p. m.: pregunta por ingresos; captura leída por Gemini, cambiar categoría y confirmar', () => {
  const s = load(Object.assign({ GEMINI_KEY: 'KEY-PRUEBA' }, BASE), { gemini: { es_comprobante: true, tipo: 'ingreso', monto: 50, moneda: 'PEN', fecha: HOY, hora: '13:20', persona: 'Juan Pérez', medio: 'Yape' } });
  estadoApp(s);
  s.decir('/ayuda'); // guarda el nombre
  s.clock.hour = 15;
  assert.strictEqual(s.ctx.ingresosTelegram(), true);
  assert.strictEqual(s.ultimo().body.text, '💰 Hola Ana, ¿recibiste algún ingreso desde las 9:00 a. m.?\n(Yape, Plin, depósito o transferencia)');
  assert.deepStrictEqual(s.ultimo().body.reply_markup.inline_keyboard.map(f => f[0].text), ['📸 Sí, te mando la captura', '✍️ Sí, lo escribo', 'No, nada']);
  s.tocar('in_foto');
  assert.strictEqual(s.ultimo().body.text, 'Listo, envíame la captura 📸');
  s.foto();
  assert.strictEqual(s.gem.calls.length, 1);
  assert.match(s.gem.calls[0].url, /models\/gemini-flash-lite-latest:generateContent$/);
  assert.strictEqual(s.gem.calls[0].o.headers['x-goog-api-key'], 'KEY-PRUEBA', 'la clave va en la cabecera, no en la URL');
  assert.strictEqual(s.ultimo().body.text, 'Leí esto de tu captura:\n\nIngreso · S/ 50.00 · de Juan Pérez · Yape · hoy 1:20 p. m.\nCategoría: Otros ingresos');
  s.tocar('ic_cat');
  const kb = s.tg.calls.filter(c => c.metodo === 'editMessageReplyMarkup').slice(-1)[0].body.reply_markup.inline_keyboard.map(f => f[0].text);
  assert.deepStrictEqual(kb, ['Sueldo', 'Freelance', '✅ Otros ingresos']);
  s.tocar('icc:1');
  assert.match(s.tg.calls.filter(c => c.metodo === 'editMessageText').slice(-1)[0].body.text, /Categoría: Freelance$/);
  s.tocar('ic_ok');
  assert.match(s.ultimo().body.text, /^Listo ✅ Lo registré en tu app: ya cuenta en tu saldo\. Te aviso en la campana por si quieres editarlo\.\n\n¿Tuviste otro ingreso\?$/);
  const p = s.pend();
  assert.strictEqual(p.length, 1);
  assert.deepStrictEqual([p[0].o, p[0].t, p[0].m, p[0].d, p[0].h, p[0].x, p[0].c], ['Telegram · Yape', 'I', 50, HOY, '13:20', 'Juan Pérez', 'Freelance']);
  s.tocar('in_fin');
  assert.strictEqual(s.ultimo().body.text, 'Ok 👍 Te pregunto de nuevo a las 9:00 p. m.');
});

test('9 p. m.: "desde las 3:00 p. m.", texto "50 Juan Yape", otro ingreso y cierre "Hasta mañana"', () => {
  const s = load(BASE);
  estadoApp(s);
  s.clock.hour = 21;
  s.ctx.ingresosTelegram();
  assert.match(s.ultimo().body.text, /desde las 3:00 p\. m\.\?/);
  s.tocar('in_txt');
  assert.strictEqual(s.ultimo().body.text, 'Escríbelo así: 50 Juan Yape');
  s.decir('hola');
  assert.strictEqual(s.ultimo().body.text, 'No entendí. Escríbelo así: 50 Juan Yape');
  s.decir('50 Juan Yape');
  assert.strictEqual(s.ultimo().body.text, 'Entendí esto:\n\nIngreso · S/ 50.00 · de Juan · Yape · hoy 9:10 p. m.\nCategoría: Otros ingresos');
  s.tocar('ic_ok');
  s.tocar('in_mas');
  assert.strictEqual(s.ultimo().body.text, '¿Cómo lo registramos?');
  s.tocar('in_txt');
  s.decir('s/ 120,50 depósito de mamá');
  assert.match(s.ultimo().body.text, /Ingreso · S\/ 120\.50 · de mamá · Depósito/);
  s.tocar('ic_mal');
  assert.match(s.ultimo().body.text, /^Ok, lo descarté/);
  assert.strictEqual(s.pend().length, 1, 'solo el confirmado');
  s.decir('120.50 mamá depósito');
  s.tocar('ic_ok');
  s.tocar('in_fin');
  assert.strictEqual(s.ultimo().body.text, 'Ok 👍 Hasta mañana 🌙');
  assert.deepStrictEqual(s.pend().map(p => p.m), [50, 120.5]);
});

test('"No, nada", botones viejos, sin clave de Gemini y captura que no es comprobante', () => {
  const s = load(BASE);
  estadoApp(s);
  s.clock.hour = 15;
  s.ctx.ingresosTelegram();
  const viejo = s.ing().msg;
  s.tocar('in_no');
  assert.strictEqual(s.ultimo().body.text, 'Ok 👍 Te pregunto de nuevo a las 9:00 p. m.');
  s.tocar('in_foto', viejo);
  assert.match(s.tg.calls.filter(c => c.metodo === 'answerCallbackQuery').slice(-1)[0].body.text, /ya no está activo/);
  s.foto();
  assert.match(s.ultimo().body.text, /^Todavía no está activada la lectura de capturas\. Mientras tanto escríbelo así: 50 Juan Yape$/);
  const g = load(Object.assign({ GEMINI_KEY: 'K' }, BASE), { gemini: { es_comprobante: false } });
  g.foto();
  assert.match(g.ultimo().body.text, /^No pude leer esa captura/);
});

test('el flujo de pagos sigue igual: el monto de un pago parcial no se confunde con un ingreso', () => {
  const s = load(BASE);
  const st = { cfg: { s0: 0 }, cats: {}, goals: [], ts: 1, mov: [{ id: 1, t: 'G', c: 'Deudas', d: HOY, m: 300, s: 'P', x: 'Tarjeta' }] };
  s.post({ token: 'k', action: 'sync', rows: [['1', HOY, 'Gasto', 'Deudas', 'Tarjeta', 300, 'Planeado', '', '', '']], state: JSON.stringify(st), ts: 1 });
  s.decir('/pagos');
  const conv = () => JSON.parse(s.props.TG_CONV);
  s.tocar('si', conv().msg);
  s.tocar('parc', conv().msg);
  s.decir('120');
  assert.match(s.enviados().map(c => c.body.text).join('\n'), /Registré un abono en Tarjeta\. Te quedan S\/ 180\.00/);
  assert.strictEqual(s.pend().length, 0);
});

test('una captura siempre se registra como ingreso (las salidas llegan por correo)', () => {
  const s = load(Object.assign({ GEMINI_KEY: 'K' }, BASE), { gemini: { es_comprobante: true, tipo: 'gasto', monto: 8.5, moneda: 'PEN', fecha: '', hora: '', persona: 'Juan Prueba', medio: 'Plin' } });
  estadoApp(s);
  s.foto();
  assert.strictEqual(s.ultimo().body.text, 'Leí esto de tu captura:\n\nIngreso · S/ 8.50 · de Juan Prueba · Plin · hoy\nCategoría: Otros ingresos');
  s.tocar('ic_ok');
  assert.deepStrictEqual(s.pend().map(p => [p.t, p.m, p.c]), [['I', 8.5, 'Otros ingresos']]);
  assert.ok(!/"tipo"/.test(s.gem.calls[0].body || JSON.stringify(s.gem.calls[0])), 'no pide tipo a Gemini');
});

test('toma cualquier salida de BCP, Yape o Interbank: transferencias, pagos de servicios y tarjeta de crédito', () => {
  const s = load(BASE), L = k => s.ctx.leerCorreoBanco(CORREOS[k].de, CORREOS[k].asunto, CORREOS[k].cuerpo, k);
  const t = L('transfBcp');
  assert.deepStrictEqual([t.o, t.m, t.d, t.h, t.x, t.p], ['Transferencia BCP', 200, '2026-12-08', '18:10', 'Juan Perez G', false]);
  const sv = L('servicioBcp');
  assert.deepStrictEqual([sv.o, sv.m, sv.d, sv.x], ['Pago de servicio BCP', 95.4, '2026-12-05', 'Luz del Sur']);
  const c = L('creditoIbk');
  assert.deepStrictEqual([c.o, c.m, c.x], ['Crédito Interbank', 32, 'CINE PRUEBA']);
  assert.strictEqual(L('publicidad'), null, 'la publicidad no es una salida');
  assert.strictEqual(L('claveBcp'), null, 'un aviso de clave no es una salida');
});

/* ---------- Relacionar lo detectado con lo planificado (mismo monto exacto) ---------- */
const appSt = s => JSON.parse(s.ctx.leerEstado().state);
const PLAN = [
  { id: 901, t: 'G', c: 'Servicios', d: '2026-12-20', m: 10, s: 'P', x: 'Cuota Celular' },
  { id: 902, t: 'G', c: 'Deudas', d: '2026-11-20', m: 10, s: 'P', x: 'Cuota Celular' },
  { id: 903, t: 'G', c: 'Deudas', d: '2026-12-08', m: 10.5, s: 'P', x: 'Otra cuota' },
  { id: 904, t: 'I', c: 'Freelance', d: '2026-12-30', m: 50, s: 'P', x: 'Pago web Juan' },
  { id: 905, t: 'G', c: 'Servicios', d: '2026-12-01', m: 10, s: 'R', x: 'Ya pagado' }
];

test('salida con el mismo monto que un pago planificado: el bot pregunta y "Sí" lo marca pagado con la fecha del correo', () => {
  const s = load(BASE, { correos: ['bcp', 'plinOtro'] });
  estadoApp(s, { mov: PLAN.map(x => Object.assign({}, x)) });
  s.ctx.revisarCorreos();
  const msgs = s.enviados().map(c => c.body);
  const q = msgs.find(b => /¿Cuál de estos gastos es\?/.test(b.text));
  assert.ok(q, 'pregunta por la salida de S/ 10.00');
  assert.strictEqual(q.text, '🔗 Leí el correo de tu banco: el monto que salió es igual a 2 gastos que tenías planificados:\n\nPagaste: S/ 10.00 · Okt Tienda Prueba PE (Débito BCP) · 08/12/2026 2:27 p. m.\nPlanificados:\n1. Cuota Celular · S/ 10.00 · vence el 20/12/2026\n2. Cuota Celular · S/ 10.00 · vence el 20/11/2026\n\n¿Cuál de estos gastos es?\n\nSi prefieres, confírmalo luego en la campana de tu app.');
  assert.deepStrictEqual(q.reply_markup.inline_keyboard.map(f => [f[0].text, f[0].callback_data]), [
    ['✅ Sí, es Cuota Celular (20/12)', 'mt:c-m0:901'], ['✅ Sí, es Cuota Celular (20/11)', 'mt:c-m0:902'], ['No, es otro gasto', 'mt:c-m0:n']]);
  assert.ok(msgs.some(b => /Detecté una salida nueva:[\s\S]*Juan Perez G · S\/ 1250\.50/.test(b.text)), 'la otra salida (sin coincidencia) se avisa como siempre');
  const msgId = JSON.parse(s.props.TG_MATCH)['c-m0'].msg;
  s.tocar('mt:c-m0:901', msgId);
  assert.match(s.ultimo().body.text, /^✅ Listo, marqué Cuota Celular como pagado \(S\/ 10\.00\)\. Ya se ve en tu app\.$/);
  const st = appSt(s), v = st.mov.find(x => x.id === 901);
  assert.deepStrictEqual([v.s, v.d, v.src, v.ac], ['R', '2026-12-08', 'c-m0', 'Bancos']);
  assert.strictEqual(st.mov.find(x => x.id === 902).s, 'P', 'el otro queda pendiente');
  assert.deepStrictEqual(s.pend().map(p => p.id), ['c-m1'], 'ya no aparece por reconocer');
  assert.deepStrictEqual(JSON.parse(s.props.TG_MATCH), {});
});

test('"No, es otro gasto": queda por reconocer en la app sin volver a sugerir el pago', () => {
  const s = load(BASE, { correos: ['bcp'] });
  estadoApp(s, { mov: [Object.assign({}, PLAN[0])] });
  s.ctx.revisarCorreos();
  assert.match(s.ultimo().body.text, /^🔗 Leí el correo de tu banco: el monto que salió es igual a un gasto que tenías planificado:\n\nPagaste: S\/ 10\.00 · Okt Tienda Prueba PE \(Débito BCP\) · 08\/12\/2026 2:27 p\. m\.\nPlanificado: Cuota Celular · S\/ 10\.00 · vence el 20\/12\/2026\n\n¿Es el mismo gasto\?/);
  s.tocar('mt:c-m0:n', s.ultimo().body && JSON.parse(s.props.TG_MATCH)['c-m0'].msg);
  assert.match(s.ultimo().body.text, /^Entendido\. Queda en la campana/);
  const p = s.pend();
  assert.deepStrictEqual([p[0].id, p[0].nm], ['c-m0', 1]);
  assert.strictEqual(appSt(s).mov[0].s, 'P');
});

test('si lo confirmas en la app, el bot quita los botones y avisa que se registró desde la app', () => {
  const s = load(BASE, { correos: ['bcp'] });
  estadoApp(s, { mov: [Object.assign({}, PLAN[0])] });
  s.ctx.revisarCorreos();
  const msgId = JSON.parse(s.props.TG_MATCH)['c-m0'].msg;
  s.ctx.revisarTelegram();
  assert.ok(!/Registraste/.test(s.ultimo().body.text), 'sin cambios en la app no dice nada');
  estadoApp(s, { ack: ['c-m0'], mov: [Object.assign({}, PLAN[0], { s: 'R', d: '2026-12-08', src: 'c-m0' })], ts: 30 });
  s.ctx.revisarTelegram();
  assert.strictEqual(s.ultimo().body.text, '✅ Registraste desde la app el pago de Cuota Celular (S/ 10.00). Ya quedó en tu hoja.');
  assert.ok(s.tg.calls.some(c => c.metodo === 'editMessageReplyMarkup' && c.body.message_id === msgId), 'quita los botones');
  const n = s.enviados().length;
  s.ctx.revisarTelegram();
  assert.strictEqual(s.enviados().length, n, 'avisa una sola vez');
  s.tocar('mt:c-m0:901', msgId);
  assert.strictEqual(appSt(s).mov.length, 1, 'un botón viejo no cambia nada');
});

test('si en la app lo reconoces como otro gasto o lo descartas, el bot también lo dice', () => {
  const s = load(BASE, { correos: ['bcp', 'yapeo'] });
  const plan5 = { id: 906, t: 'G', c: 'Deudas', d: '2026-12-15', m: 5, s: 'P', x: 'Cuota tienda' };
  estadoApp(s, { mov: [Object.assign({}, PLAN[0]), plan5] });
  s.ctx.revisarCorreos();
  estadoApp(s, { ack: ['c-m0', 'c-m1'], mov: [Object.assign({}, PLAN[0]), plan5, { id: 7, t: 'G', c: 'Ocio', d: '2026-12-08', m: 10, s: 'R', x: 'Okt Tienda', src: 'c-m0' }], ts: 30 });
  s.ctx.revisarTelegram();
  const t = s.enviados().slice(-2).map(c => c.body.text);
  assert.deepStrictEqual(t, ['👍 Lo registraste desde la app como otro gasto: Okt Tienda (S/ 10.00).', '👍 Lo descartaste desde la app.']);
});

test('ingreso por captura con el mismo monto que un cobro planificado: pregunta y "Sí" lo marca cobrado', () => {
  const s = load(Object.assign({ GEMINI_KEY: 'K' }, BASE), { gemini: { es_comprobante: true, monto: 50, moneda: 'PEN', fecha: HOY, hora: '13:20', persona: 'Juan', medio: 'Yape' } });
  estadoApp(s, { mov: PLAN.map(x => Object.assign({}, x)) });
  s.foto(); // coincide: pregunta directo, sin "Confirmar"
  assert.strictEqual(s.ultimo().body.text, '🔗 Leí tu captura y encontré este ingreso que coincide con un cobro que tenías planificado:\n\nRecibiste: S/ 50.00 de Juan · Yape · hoy 1:20 p. m.\nPlanificado: Pago web Juan · S/ 50.00 · para el 30/12/2026\n\n¿Es el mismo cobro?');
  assert.deepStrictEqual(s.ultimo().body.reply_markup.inline_keyboard.map(f => f[0].callback_data), ['icm:904', 'icm:n']);
  assert.strictEqual(s.pend().length, 0, 'todavía no guarda nada');
  s.tocar('icm:904');
  assert.match(s.ultimo().body.text, /^Listo ✅ Marqué Pago web Juan como cobrado \(S\/ 50\.00\)\. Ya se ve en tu app\.\n\n¿Tuviste otro ingreso\?$/);
  const v = appSt(s).mov.find(x => x.id === 904);
  assert.deepStrictEqual([v.s, v.d], ['R', HOY]);
  assert.strictEqual(s.pend().length, 0, 'no se registra un ingreso nuevo además');
});

test('ingreso: "No, es otro ingreso" lo registra como siempre y la app no vuelve a preguntar', () => {
  const s = load(BASE);
  estadoApp(s, { mov: [Object.assign({}, PLAN[3])] });
  s.decir('/ingreso'); s.tocar('in_txt'); s.decir('50 Juan Yape');
  assert.match(s.ultimo().body.text, /^🔗 Leí tu mensaje y encontré este ingreso que coincide con un cobro que tenías planificado:[\s\S]*Pago web Juan/);
  s.tocar('icm:n');
  assert.match(s.ultimo().body.text, /^Listo ✅ Lo registré en tu app/);
  const p = s.pend();
  assert.deepStrictEqual([p.length, p[0].t, p[0].m, p[0].nm], [1, 'I', 50, 1]);
  assert.strictEqual(appSt(s).mov[0].s, 'P');
});

test('sin el monto exacto no pregunta nada (ni con planificados ya pagados o abonos)', () => {
  const s = load(BASE, { correos: ['bcp'] });
  estadoApp(s, { mov: [PLAN[2], PLAN[4], { id: 907, t: 'G', c: 'Deudas', d: '2026-12-08', m: 10, s: 'P', ab: true, x: 'abono' }] });
  s.ctx.revisarCorreos();
  assert.match(s.ultimo().body.text, /Detecté una salida nueva/);
  assert.strictEqual(s.props.TG_MATCH, undefined);
});

test('lee los yapeos hechos desde la app del BCP ("Constancia de Yapeo a Celular") y no cuenta los pases entre tus cuentas BCP', () => {
  const s = load(BASE, { correos: ['yapeoBcp', 'entreMisCuentas', 'bcp', 'yapeo', 'pagoYape'] });
  estadoApp(s);
  const n = s.ctx.revisarCorreos();
  assert.deepStrictEqual(JSON.parse(JSON.stringify(n.map(p => [p.o, p.m, p.d, p.h, p.x]))), [
    ['Yape BCP', 6, '2026-12-18', '20:29', 'Yapeo a Ju Pe G.'],
    ['Débito BCP', 10, '2026-12-08', '14:27', 'Okt Tienda Prueba PE'],
    ['Yape', 5, '2026-12-06', '11:47', 'PAGOEFECTIVO'],
    ['Yape', 15.82, '2026-12-07', '19:53', 'TIENDA-PRUEBA']]);
  assert.match(s.ultimo().body.text, /Detecté 4 salidas nuevas/, 'varios correos juntos llegan todos en un solo aviso');
});

test('coincidencias: no ofrece pagos de meses futuros ni empareja un ingreso con el Sueldo', () => {
  const s = load(BASE).ctx;
  const st = { mov: [
    { id: 1, t: 'G', c: 'Hogar', d: '2026-12-05', m: 900, s: 'P', x: 'Alquiler dic' },
    { id: 2, t: 'G', c: 'Hogar', d: '2027-01-05', m: 900, s: 'P', x: 'Alquiler ene' },
    { id: 3, t: 'G', c: 'Hogar', d: '2026-11-05', m: 900, s: 'P', x: 'Alquiler nov sin pagar' },
    { id: 4, t: 'I', c: 'Sueldo', d: '2026-12-30', m: 3200, s: 'P', x: 'Sueldo' },
    { id: 5, t: 'I', c: 'Freelance', d: '2026-12-28', m: 3200, s: 'P', x: 'Proyecto' }] };
  const g = s.coincidencias(st, { t: 'G', m: 900, mo: 'PEN', d: '2026-12-10' }).map(v => v.id);
  assert.deepStrictEqual(JSON.parse(JSON.stringify(g)), [1, 3], 'diciembre y lo vencido de noviembre, no enero');
  const i = s.coincidencias(st, { t: 'I', m: 3200, mo: 'PEN', d: '2026-12-30' }).map(v => v.id);
  assert.deepStrictEqual(JSON.parse(JSON.stringify(i)), [5], 'el sueldo no se empareja');
});
