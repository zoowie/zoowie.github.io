// Pruebas del puente con Google Sheets (apps-script/Code.gs) con un Google Sheets simulado.
const test = require('node:test');
const assert = require('node:assert');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

const CODE = fs.readFileSync(path.join(__dirname, '..', 'apps-script', 'Code.gs'), 'utf8');

function colNum(c) { return c.charCodeAt(0) - 64; }
function parseA1(a1) {
  const [a, b] = a1.split(':');
  const p = s => { const m = /^([A-Z])(\d+)$/.exec(s); return [ +m[2], colNum(m[1]) ]; };
  const [r1, c1] = p(a); const [r2, c2] = b ? p(b) : [r1, c1];
  return { r: r1, c: c1, nr: r2 - r1 + 1, nc: c2 - c1 + 1 };
}
function makeSheet(name) {
  const cells = new Map();
  const sheet = {
    name, cells, rules: {}, ruleRanges: {},
    get(r, c) { return cells.get(r + ',' + c); },
    getRange(a, b, nr, nc) {
      const g = a === 'A:A' ? { r: 1, c: 1, nr: 2000, nc: 1 } : typeof a === 'string' ? parseA1(a) : { r: a, c: b, nr: nr || 1, nc: nc || 1 };
      const range = {
        setValues(v) { assert.strictEqual(v.length, g.nr); v.forEach((row, i) => { assert.strictEqual(row.length, g.nc); row.forEach((x, j) => cells.set((g.r + i) + ',' + (g.c + j), x)); }); return range; },
        setValue(x) { cells.set(g.r + ',' + g.c, x); return range; },
        getValue() { const v = cells.get(g.r + ',' + g.c); return v === undefined ? '' : v; },
        getValues() { const o = []; for (let i = 0; i < g.nr; i++) { const row = []; for (let j = 0; j < g.nc; j++) { const v = cells.get((g.r + i) + ',' + (g.c + j)); row.push(v === undefined ? '' : v); } o.push(row); } return o; },
        clearContent() { for (let i = 0; i < g.nr; i++) for (let j = 0; j < g.nc; j++) cells.delete((g.r + i) + ',' + (g.c + j)); return range; },
        setNumberFormat() { return range; }, setFontWeight() { return range; },
        getDataValidation() { return sheet.rules[g.c] || null; },
        setDataValidation(r) { sheet.rules[g.c] = r; sheet.ruleRanges[g.c] = [g.r, g.nr]; return range; }
      };
      return range;
    },
    getLastRow() { let m = 0; for (const k of cells.keys()) m = Math.max(m, +k.split(',')[0]); return m; },
    setFrozenRows() {}, hideSheet() { sheet.hidden = true; }
  };
  return sheet;
}
function load({ props = {}, sheets = [] } = {}) {
  const book = new Map(sheets.map(n => [n, makeSheet(n)]));
  const fetches = [], mails = [], triggers = [];
  const ctx = {
    console,
    ContentService: { MimeType: { JSON: 'json', JAVASCRIPT: 'js' }, createTextOutput: t => ({ text: t, setMimeType() { return this; } }) },
    LockService: { getScriptLock: () => ({ waitLock() {}, releaseLock() {} }) },
    PropertiesService: { getScriptProperties: () => ({ getProperty: k => props[k] || null, setProperty: (k, v) => { props[k] = v; } }) },
    MailApp: { sendEmail: o => mails.push(o) },
    Session: { getEffectiveUser: () => ({ getEmail: () => 'dueno@example.com' }) },
    SpreadsheetApp: { getActive: () => ({ getSheetByName: n => book.get(n) || null, insertSheet: n => { const s = makeSheet(n); book.set(n, s); return s; } }) },
    UrlFetchApp: { fetch: (url, opt) => { fetches.push({ url, body: JSON.parse(opt.payload) }); } },
    Utilities: { formatDate: d => d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0') },
    ScriptApp: {
      getProjectTriggers: () => triggers,
      deleteTrigger: t => { triggers.splice(triggers.indexOf(t), 1); },
      newTrigger: fn => { const t = { fn, getHandlerFunction: () => fn }; const chain = { timeBased: () => chain, everyDays: () => chain, atHour: h => { t.hour = h; return chain; }, inTimezone: () => chain, create: () => { triggers.push(t); return t; } }; return chain; }
    }
  };
  vm.createContext(ctx);
  vm.runInContext(CODE, ctx);
  const post = body => JSON.parse(ctx.doPost({ postData: { contents: JSON.stringify(body) } }).text);
  return { ctx, book, fetches, post, mails, triggers, props };
}

const ROWS = [
  ['1', '2026-12-01', 'Ingreso', 'Sueldo', 'Sueldo', 3000, 'Real', '', '', ''],
  ['2', '2026-12-05', 'Gasto', 'Deudas', '=HACK()', 150.5, 'Planeado', '', '', 'Celular']
];

test('rechaza si la clave del script sigue sin definir', () => {
  const { post } = load({ sheets: [] });
  assert.deepStrictEqual(post({ token: 'CAMBIA-ESTA-CLAVE', action: 'sync' }), { ok: false, error: 'nokey' });
});

test('rechaza una clave incorrecta y un cuerpo inválido', () => {
  const { post, ctx } = load({ props: { CLAVE: 'secreta-larga' } });
  assert.strictEqual(post({ token: 'otra', action: 'sync' }).error, 'auth');
  assert.strictEqual(post({ action: 'sync' }).error, 'auth');
  assert.strictEqual(JSON.parse(ctx.doPost({ postData: { contents: '{no json' } }).text).error, 'json');
  assert.strictEqual(post({ token: 'secreta-larga', action: 'xyz' }).error, 'accion');
});

test('con una hoja vacía crea Movimientos y Resumen y escribe los datos', () => {
  const { post, book } = load({ props: { CLAVE: 'k' } });
  const r = post({ token: 'k', action: 'sync', rows: ROWS, s0: 500, first: '2026-12-01', cats: ['Ahorro', 'Deudas'], lims: [200, ''] });
  assert.deepStrictEqual(r, { ok: true });
  const mov = book.get('Movimientos'), res = book.get('Resumen');
  assert.ok(mov && res);
  assert.strictEqual(mov.get(4, 1), 'ID');
  assert.strictEqual(mov.get(5, 4), 'Sueldo');
  assert.strictEqual(Object.prototype.toString.call(mov.get(5, 2)), '[object Date]');
  assert.strictEqual(mov.get(6, 5), '=HACK()');
  assert.strictEqual(res.get(3, 3), 500);
  assert.strictEqual(res.get(32, 2), 'Ahorro');
  assert.strictEqual(res.get(32, 6), 200);
  assert.strictEqual(res.get(43, 2), '');
});

test('una sincronización vacía limpia las filas anteriores', () => {
  const { post, book } = load({ props: { CLAVE: 'k' } });
  post({ token: 'k', action: 'sync', rows: ROWS, s0: 0, cats: [], lims: [] });
  post({ token: 'k', action: 'sync', rows: [], s0: 0, cats: [], lims: [], borrar: true });
  const mov = book.get('Movimientos');
  assert.strictEqual(mov.get(5, 1), undefined);
  assert.strictEqual(mov.get(4, 1), 'ID');
});

test('no toca hojas existentes de la plantilla salvo las celdas de entrada', () => {
  const { post, book } = load({ props: { CLAVE: 'k' }, sheets: ['Movimientos', 'Resumen'] });
  book.get('Resumen').getRange('D10').setValue('fórmula del usuario');
  post({ token: 'k', action: 'sync', rows: ROWS, s0: 1, cats: [], lims: [] });
  assert.strictEqual(book.get('Resumen').get(10, 4), 'fórmula del usuario');
});

test('rechaza fechas mal formadas y más de 995 filas', () => {
  const { post } = load({ props: { CLAVE: 'k' } });
  assert.strictEqual(post({ token: 'k', action: 'sync', rows: [['1', '01/12/2026', 'Gasto', 'Otros', '', 1, 'Real', '', '', '']] }).error, 'fecha');
  const many = Array.from({ length: 996 }, (_, i) => [String(i), '2026-12-01', 'Gasto', 'Otros', '', 1, 'Real', '', '', '']);
  assert.strictEqual(post({ token: 'k', action: 'sync', rows: many }).error, 'big');
});

test('el aviso de prueba exige tema de ntfy y lo usa', () => {
  let s = load({ props: { CLAVE: 'k' } });
  assert.strictEqual(s.post({ token: 'k', action: 'ping' }).error, 'nontfy');
  assert.strictEqual(s.fetches.length, 0);
  s = load({ props: { CLAVE: 'k', NTFY_TEMA: 'tema-privado-xyz' } });
  assert.deepStrictEqual(s.post({ token: 'k', action: 'ping' }), { ok: true });
  assert.strictEqual(s.fetches[0].body.topic, 'tema-privado-xyz');
});

test('el aviso diario lista cuotas planeadas que vencen hoy o mañana', () => {
  const s = load({ props: { CLAVE: 'k', NTFY_TEMA: 't' } });
  const d = new Date(), iso = x => x.getFullYear() + '-' + String(x.getMonth() + 1).padStart(2, '0') + '-' + String(x.getDate()).padStart(2, '0');
  const lejos = new Date(d.getFullYear(), d.getMonth(), d.getDate() + 10);
  s.post({ token: 'k', action: 'sync', rows: [
    ['1', iso(d), 'Gasto', 'Deudas', 'Cuota celular', 80, 'Planeado', '', '', ''],
    ['2', iso(lejos), 'Gasto', 'Servicios', 'Luz', 60, 'Planeado', '', '', ''],
    ['3', iso(d), 'Gasto', 'Ocio', 'Cine', 20, 'Planeado', '', '', '']
  ] });
  s.ctx.avisoDiario();
  assert.strictEqual(s.fetches.length, 1);
  assert.match(s.fetches[0].body.message, /Vence hoy · Cuota celular · S\/ 80\.00/);
  assert.doesNotMatch(s.fetches[0].body.message, /Luz|Cine/);
});

test('relaja las listas desplegables estrictas para que entren los ingresos', () => {
  const { post, book } = load({ props: { CLAVE: 'k' }, sheets: ['Movimientos', 'Resumen'] });
  const regla = allow => ({ allow, getAllowInvalid() { return this.allow; }, copy() { const o = this; return { setAllowInvalid(v) { return { build: () => regla(v) }; } }; } });
  const mov = book.get('Movimientos');
  mov.rules[4] = regla(false);   // Categoría estricta
  mov.rules[3] = regla(true);    // Tipo ya permisivo: no se toca
  const r = post({ token: 'k', action: 'sync', rows: [['1', '2026-12-15', 'Ingreso', 'Sueldo', 'Sueldo', 3000, 'Planeado', '', '', '']] });
  assert.deepStrictEqual(r, { ok: true });
  assert.strictEqual(mov.rules[4].getAllowInvalid(), true);
  assert.deepStrictEqual(mov.ruleRanges[4], [5, 996]);
  assert.strictEqual(mov.ruleRanges[3], undefined);
  assert.strictEqual(mov.get(5, 4), 'Sueldo');
});

test('guarda una copia completa y la devuelve con load (otro navegador)', () => {
  const { post, book } = load({ props: { CLAVE: 'k' } });
  const r0 = post({ token: 'k', action: 'load' });
  assert.strictEqual(r0.ts, 0); assert.strictEqual(r0.state, ''); assert.deepStrictEqual(r0.rows, []);
  const big = JSON.stringify({ mov: Array.from({ length: 1500 }, (_, i) => ({ id: i, x: "Descripción larga del movimiento " + i })) });
  assert.ok(big.length > 40000 * 1.5, 'prueba con más de un trozo');
  post({ token: 'k', action: 'sync', rows: [], state: big, ts: 1234 });
  assert.ok(book.get('_app').hidden);
  const r = post({ token: 'k', action: 'load' });
  assert.strictEqual(r.ts, 1234);
  assert.strictEqual(r.state, big);
  // Una versión más corta reemplaza a la anterior sin dejar restos
  post({ token: 'k', action: 'sync', rows: [], state: '{"mov":[]}', ts: 5678 });
  assert.deepStrictEqual(post({ token: 'k', action: 'load' }), { ok: true, ts: 5678, state: '{"mov":[]}', pend: [] });
});

test('load también exige la clave', () => {
  const { post } = load({ props: { CLAVE: 'k' } });
  assert.strictEqual(post({ token: 'x', action: 'load' }).error, 'auth');
});

const iso = x => x.getFullYear() + '-' + String(x.getMonth() + 1).padStart(2, '0') + '-' + String(x.getDate()).padStart(2, '0');

test('correo por cada ingreso o gasto nuevo y por cada pago registrado, solo de lo que cambió', () => {
  const s = load({ props: { CLAVE: 'k' } });
  const r1 = ['1', '2026-12-01', 'Ingreso', 'Sueldo', 'Sueldo dic', 3000, 'Real', '', '', ''];
  const r2 = ['2', '2026-12-20', 'Gasto', 'Deudas', 'Celular cuota 1/12', 80, 'Planeado', '', '', 'Celular'];
  s.post({ token: 'k', action: 'sync', rows: [r1, r2] });
  assert.strictEqual(s.mails.length, 1);
  assert.strictEqual(s.mails[0].to, 'dueno@example.com');
  assert.match(s.mails[0].subject, /1 ingreso nuevo, 1 gasto nuevo/);
  assert.match(s.mails[0].body, /Ingreso · Sueldo · Sueldo dic · S\/ 3000\.00 · 01\/12\/2026/);
  assert.match(s.mails[0].body, /Planeado: Gasto · Deudas · Celular cuota 1\/12 · S\/ 80\.00/);
  // Sin cambios: no hay correo
  s.post({ token: 'k', action: 'sync', rows: [r1, r2] });
  assert.strictEqual(s.mails.length, 1);
  // La cuota se paga: correo de pago
  s.post({ token: 'k', action: 'sync', rows: [r1, ['2', '2026-12-20', 'Gasto', 'Deudas', 'Celular cuota 1/12', 80, 'Real', '', '', 'Celular']] });
  assert.strictEqual(s.mails.length, 2);
  assert.match(s.mails[1].subject, /1 pago o cobro registrado/);
  assert.match(s.mails[1].body, /Pagado: Gasto · Deudas/);
  assert.match(s.mails[1].htmlBody, /<li>/);
});

test('los correos se pueden apagar o enviar a otra dirección', () => {
  let s = load({ props: { CLAVE: 'k', CORREO_AVISOS: 'no' } });
  s.post({ token: 'k', action: 'sync', rows: [['1', '2026-12-01', 'Gasto', 'Otros', 'x', 5, 'Real', '', '', '']] });
  assert.strictEqual(s.mails.length, 0);
  s = load({ props: { CLAVE: 'k', CORREO: 'otro@example.com' } });
  s.post({ token: 'k', action: 'sync', rows: [['1', '2026-12-01', 'Gasto', 'Otros', 'x', 5, 'Real', '', '', '']] });
  assert.strictEqual(s.mails[0].to, 'otro@example.com');
});

test('al conectar una hoja vacía con muchos datos no llena el correo', () => {
  const s = load({ props: { CLAVE: 'k' } });
  const rows = Array.from({ length: 30 }, (_, i) => [String(i), '2026-12-01', 'Gasto', 'Otros', 'x' + i, 1, 'Real', '', '', '']);
  s.post({ token: 'k', action: 'sync', rows });
  assert.strictEqual(s.mails.length, 0);
});

test('la primera sincronización instala sola el aviso diario de las 9:00', () => {
  const s = load({ props: { CLAVE: 'k' } });
  s.post({ token: 'k', action: 'sync', rows: [] });
  s.post({ token: 'k', action: 'sync', rows: [] });
  assert.strictEqual(s.triggers.length, 1);
  assert.strictEqual(s.triggers[0].fn, 'avisoDiario');
  assert.strictEqual(s.triggers[0].hour, 9);
});

test('el aviso diario manda por correo cuotas y cobros planificados que vencen', () => {
  const s = load({ props: { CLAVE: 'k' } });
  const d = new Date(), man = new Date(d.getFullYear(), d.getMonth(), d.getDate() + 1), ayer = new Date(d.getFullYear(), d.getMonth(), d.getDate() - 1);
  s.post({ token: 'k', action: 'sync', rows: [
    ['1', iso(ayer), 'Gasto', 'Deudas', 'Tarjeta', 200, 'Planeado', '', '', ''],
    ['2', iso(man), 'Ingreso', 'Sueldo', 'Sueldo', 3000, 'Planeado', '', '', ''],
    ['3', iso(d), 'Gasto', 'Ocio', 'Cine', 20, 'Planeado', '', '', '']
  ] });
  const n0 = s.mails.length;
  s.ctx.avisoDiario();
  const m = s.mails[n0];
  assert.ok(m, 'envía correo');
  assert.match(m.subject, /1 pago pendiente y 1 cobro planificado/);
  assert.match(m.body, /Vencida · Tarjeta · S\/ 200\.00/);
  assert.match(m.body, /Cobras mañana · Sueldo · S\/ 3000\.00/);
  assert.doesNotMatch(m.body, /Cine/);
  assert.strictEqual(s.fetches.length, 0, 'sin NTFY_TEMA no usa ntfy');
});

test('nunca vacía una hoja con datos, salvo borrado a propósito', () => {
  const s = load({ props: { CLAVE: 'k' } });
  const r1 = ['1', '2026-12-01', 'Ingreso', 'Sueldo', 'Sueldo', 3000, 'Real', '', '', ''];
  s.post({ token: 'k', action: 'sync', rows: [r1] });
  assert.strictEqual(s.post({ token: 'k', action: 'sync', rows: [] }).error, 'vacio');
  assert.strictEqual(s.book.get('Movimientos').get(5, 1), '1');
  assert.deepStrictEqual(s.post({ token: 'k', action: 'sync', rows: [], borrar: true }), { ok: true });
  assert.strictEqual(s.book.get('Movimientos').get(5, 1), undefined);
});

test('sin copia completa, load devuelve las filas para reconstruir (hoja restaurada)', () => {
  const s = load({ props: { CLAVE: 'k' }, sheets: ['Movimientos', 'Resumen'] });
  const mov = s.book.get('Movimientos'), res = s.book.get('Resumen');
  mov.getRange(5, 1, 1, 10).setValues([['77', vm.runInContext('new Date(2026, 11, 3)', s.ctx), 'Gasto', 'Deudas', 'Celular cuota 1/12', 80, 'Planeado', '', '', 'Celular']]);
  res.getRange('C3').setValue(628.82); res.getRange('B32').setValue('Ahorro'); res.getRange('F32').setValue(200);
  const r = s.post({ token: 'k', action: 'load' });
  assert.strictEqual(r.state, '');
  assert.deepStrictEqual(r.rows[0], ['77', '2026-12-03', 'Gasto', 'Deudas', 'Celular cuota 1/12', 80, 'Planeado', '', '', 'Celular']);
  assert.strictEqual(r.s0, 628.82);
  assert.strictEqual(r.cats[0], 'Ahorro');
  assert.strictEqual(r.lims[0], 200);
});

test('lectura por GET (JSONP) para el iPhone: load y ver responden, sync por GET no se permite', () => {
  const { post, ctx } = load({ props: { CLAVE: 'k' } });
  post({ token: 'k', action: 'sync', rows: ROWS, s0: 500, first: '2026-12-01', cats: [], lims: [], state: '{"mov":[]}', ts: 77 });
  const get = (q, cb = 'cb1') => { const t = ctx.doGet({ parameter: { cb, q: JSON.stringify(q) } }).text; const m = /^([\w$]+)\((.*)\)$/s.exec(t); return [m[1], JSON.parse(m[2])]; };
  const [n, r] = get({ token: 'k', action: 'load' });
  assert.strictEqual(n, 'cb1');
  assert.strictEqual(r.ts, 77); assert.strictEqual(r.state, '{"mov":[]}');
  assert.deepStrictEqual(get({ token: 'k', action: 'ver' })[1], { ok: true, ts: 77 });
  assert.strictEqual(get({ token: 'mala', action: 'load' })[1].error, 'auth');
  assert.strictEqual(get({ token: 'k', action: 'sync', rows: [] })[1].error, 'accion');
  assert.strictEqual(get({ token: 'k', action: 'load' }, 'x);alert(1)//')[0], 'xalert1');
  assert.match(ctx.doGet({ parameter: {} }).text, /script activo/);
});
