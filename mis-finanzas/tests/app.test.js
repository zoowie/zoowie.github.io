// Pruebas de la app en un navegador real (Chromium con Playwright).
// Ejecuta: npm install && npm test   (desde la carpeta mis-finanzas)
const test = require('node:test');
const assert = require('node:assert');
const http = require('node:http');
const fs = require('node:fs');
const path = require('node:path');
const { chromium, devices } = require('playwright');

const ROOT = path.join(__dirname, '..');
const TYPES = { '.html': 'text/html', '.js': 'text/javascript', '.webmanifest': 'application/manifest+json', '.png': 'image/png' };
const SCRIPT_URL = 'https://script.google.com/macros/s/PRUEBA/exec';
let server, base, browser;

test.before(async () => {
  server = http.createServer((req, res) => {
    const p = path.join(ROOT, decodeURIComponent(new URL(req.url, 'http://x').pathname));
    if (!p.startsWith(ROOT) || !fs.existsSync(p) || fs.statSync(p).isDirectory()) { res.writeHead(404); return res.end(); }
    res.writeHead(200, { 'Content-Type': TYPES[path.extname(p)] || 'application/octet-stream' });
    fs.createReadStream(p).pipe(res);
  });
  await new Promise(r => server.listen(0, '127.0.0.1', r));
  base = 'http://127.0.0.1:' + server.address().port + '/index.html';
  browser = await chromium.launch();
});
test.after(async () => { await browser.close(); server.close(); });

async function open(opts = {}) {
  const ctx = await browser.newContext({ serviceWorkers: 'block', acceptDownloads: true, reducedMotion: opts.motion ? 'no-preference' : 'reduce', ...(opts.device ? devices[opts.device] : {}) });
  const page = await ctx.newPage();
  if (opts.clock) { await page.clock.install(); await page.addInitScript(() => { window.GS_MAX_TEST = 2e9; }); } // con reloj simulado, los saltos de 15 min no son esperas reales de la red
  if (!opts.reg) await page.addInitScript(() => { try { localStorage.setItem('cf_reg_no', '1'); } catch (e) {} }); // el registro inicial se prueba aparte
  if (opts.init) await page.addInitScript(opts.init);
  const errors = [];
  page.on('pageerror', e => errors.push(e.message));
  page.on('console', m => { if (m.type() === 'error') errors.push(m.text()); });
  const posts = [];
  let reply = opts.reply || (() => ({ ok: true }));
  const delay = opts.delay || 0;
  const lost = opts.lost; // simula el iPhone: la hoja procesa el POST pero su respuesta nunca llega
  await page.route('https://script.google.com/**', async route => {
    const req = route.request();
    const u = new URL(req.url());
    const cb = u.searchParams.get('cb');
    const body = JSON.parse((cb ? u.searchParams.get('q') : req.postData()) || '{}');
    body._via = cb ? 'get' : 'post';
    posts.push(body);
    const r = reply(body);
    if (delay) await new Promise(res => setTimeout(res, delay));
    if (r === 'abort') return route.abort();
    if (cb) {
      if (opts.oldScript) return route.fulfill({ status: 200, contentType: 'text/plain', body: 'Mis Finanzas: script activo' });
      return route.fulfill({ status: 200, contentType: 'application/javascript', body: cb + '(' + JSON.stringify(r) + ')' });
    }
    if (lost) return; // nunca responde
    await route.fulfill({ status: 200, contentType: 'application/json', body: JSON.stringify(r) });
  });
  page.setDefaultTimeout(8000);
  await page.goto(base);
  // Al abrir por primera vez la app muestra sus avisos (por ejemplo "Configura tu saldo inicial"): se cierran.
  if (!opts.keepAvisos) await dismissAvisos(page);
  return { ctx, page, errors, posts, setReply: f => { reply = f; } };
}

// Avisos de hoy: hay que abrir cada categoría (menos Consejos) antes de poder cerrar.
async function cerrarAvisos(page) {
  await page.waitForSelector('.sh.avs');
  for (let i = 0; i < 12; i++) {
    const g = page.locator('.sh.avs .avgh:has(i.nw)');
    if (!await g.count()) break;
    await g.first().click();
  }
  await page.click('.sh.avs .pri[data-a="avx"]');
}
async function dismissAvisos(page) {
  if (await page.locator('.sh.avs').count()) await cerrarAvisos(page);
}
// Avanza el reloj simulado y deja que respondan las peticiones (que van en tiempo real).
async function tick(page, ms) {
  await page.clock.runFor(ms);
  await new Promise(r => setTimeout(r, 400));
}
// Regla: ninguna cuenta puede quedar en negativo. Si un gasto de prueba no alcanza, antes se sube el saldo inicial de Bancos.
// Movimientos (nuevo diseño): los días van cerrados y los botones salen al tocar el movimiento.
async function fondear(page, f) {
  await page.evaluate(f => { const a = st.cfg.acs; if (a && typeof a === 'object') a.Bancos = (+a.Bancos || 0) + f; else st.cfg.s0 = (+st.cfg.s0 || 0) + f; save(); render(); }, f);
}
async function movBtn(page, texto, a) {
  await page.evaluate(() => { st.mov.forEach(x => { ui.dop[x.d] = true; }); render(); });
  const w = page.locator('.m5w').filter({ has: page.locator('.m5i', { hasText: texto }) }).first();
  if (!(await w.locator('[data-a="' + a + '"]').count())) await w.locator('.m5i').click();
  return w.locator('[data-a="' + a + '"]').first();
}
async function addMovement(page, { tipo = 'G', monto, desc }) {
  if (tipo === 'G') {
    const falta = await page.evaluate(m => { try { return Math.max(0, m - saldoCta('Bancos')); } catch (e) { return -1; } }, Number(monto));
    if (falta > 0) await fondear(page, Math.ceil(falta));
  }
  await page.click('.tabs .plus');
  if (tipo === 'I') await page.click('.sh .seg button[data-v="I"]');
  await page.fill('#fm', String(monto));
  if (desc) await page.fill('#fx', desc);
  await page.click('.sh .pri[data-a="save"]');
}

test('arranca vacía: sin movimientos, metas ni configuración guardada', async () => {
  const { ctx, page, errors } = await open();
  assert.match(await page.textContent('.hero .big'), /S\/\s*0\.00/);
  assert.match(await page.textContent('#app'), /Empieza en 3 pasos/);
  const stored = await page.evaluate(() => [localStorage.getItem('cf_app_v1'), localStorage.getItem('cf_gs')]);
  assert.deepStrictEqual(stored, [null, null]);
  await page.click('.tabs button[data-v="mov"]');
  assert.match(await page.textContent('#app'), /Aún no hay movimientos/);
  await page.click('.tabs button[data-v="sav"]');
  assert.match(await page.textContent('#app'), /Aún no tienes metas/);
  await page.click('.tabs button[data-v="debt"]');
  assert.match(await page.textContent('#app'), /Aún no tienes deudas/);
  await page.click('.tabs button[data-v="mant"]');
  assert.strictEqual(await page.inputValue('#gsu'), '');
  assert.strictEqual(await page.inputValue('#gst'), '');
  assert.deepStrictEqual(errors, []);
  await ctx.close();
});

test('el campo de descripción tiene un placeholder válido', async () => {
  const { ctx, page } = await open();
  await page.click('.tabs .plus');
  assert.strictEqual(await page.getAttribute('#fx', 'placeholder'), 'Descripción (opcional)');
  await page.click('.sh .chip[data-v="Deudas"]');
  assert.strictEqual(await page.getAttribute('#fx', 'placeholder'), 'Nombre de la deuda (ej. Celular)');
  await ctx.close();
});

test('registra ingresos y gastos, calcula el saldo y lo guarda al recargar', async () => {
  const { ctx, page, errors } = await open();
  await addMovement(page, { tipo: 'I', monto: '2500', desc: 'Sueldo diciembre' });
  await addMovement(page, { monto: '120,50', desc: 'Mercado' });
  assert.match(await page.textContent('.hero .big'), /S\/\s*2,379\.50/);
  await page.reload();
  await dismissAvisos(page);
  assert.match(await page.textContent('.hero .big'), /S\/\s*2,379\.50/);
  await page.click('.tabs button[data-v="mov"]');
  const txt = await page.textContent('#app');
  assert.match(txt, /Sueldo diciembre/);
  assert.match(txt, /Mercado/);
  assert.deepStrictEqual(errors, []);
  await ctx.close();
});

test('una serie mensual crea los movimientos planeados', async () => {
  const { ctx, page } = await open();
  await page.click('.tabs .plus');
  await page.fill('#fm', '50');
  await page.click('.sh .seg button[data-a="rep"][data-v="M"]');
  await page.fill('#fn', '3');
  assert.match(await page.textContent('.sum'), /Se crearán 3/);
  await page.click('.sh .pri[data-a="save"]');
  const n = await page.evaluate(() => JSON.parse(localStorage.getItem('cf_app_v1')).mov.filter(v => v.s === 'P').length);
  assert.strictEqual(n, 3);
  await ctx.close();
});

test('Google Sheets: activa, envía los movimientos y queda al día', async () => {
  const { ctx, page, posts } = await open();
  await addMovement(page, { tipo: 'I', monto: '1000', desc: 'Pago' });
  await page.click('.tabs button[data-v="mant"]');
  await page.fill('#gsu', SCRIPT_URL);
  await page.fill('#gst', 'clave-de-prueba');
  await page.click('[data-a="gstog"]');
  await page.waitForFunction(() => /Al día/.test(document.querySelector('#gsst').textContent));
  const last = posts[posts.length - 1];
  assert.strictEqual(last.token, 'clave-de-prueba');
  assert.strictEqual(last.action, 'sync');
  assert.strictEqual(last.rows.length, 1);
  assert.deepStrictEqual(last.rows[0].slice(2, 7), ['Ingreso', 'Sueldo', 'Pago', 1000, 'Real']);
  assert.match(last.rows[0][1], /^\d{4}-\d{2}-\d{2}$/);
  assert.ok(last.cats.includes('Ahorro'));
  // Un cambio nuevo se copia solo a la hoja
  const before = posts.length;
  await addMovement(page, { monto: '30', desc: 'Taxi' });
  await page.waitForTimeout(3200);
  assert.ok(posts.length > before);
  assert.strictEqual(posts[posts.length - 1].rows.length, 2);
  await ctx.close();
});

test('Google Sheets: explica una clave incorrecta o una URL que no es de Google', async () => {
  const { ctx, page, posts } = await open({ reply: () => ({ ok: false, error: 'auth' }) });
  await page.click('.tabs button[data-v="mant"]');
  await page.fill('#gsu', 'https://ejemplo.com/exec');
  await page.fill('#gst', 'x');
  await page.click('[data-a="gstog"]');
  await page.waitForFunction(() => /script de Google/.test(document.querySelector('#gsst').textContent));
  assert.strictEqual(posts.length, 0);
  await page.fill('#gsu', SCRIPT_URL);
  await page.click('[data-a="gsnow"]');
  await page.waitForFunction(() => /La clave no coincide/.test(document.querySelector('#gsst').textContent));
  await ctx.close();
});

test('Google Sheets: si falla la red, reintenta al recuperar la conexión', async () => {
  const { ctx, page, posts, setReply } = await open();
  await page.click('.tabs button[data-v="mant"]');
  await page.fill('#gsu', SCRIPT_URL);
  await page.fill('#gst', 'k');
  await page.click('[data-a="gstog"]');
  await page.waitForFunction(() => /Al día/.test(document.querySelector('#gsst').textContent));
  setReply(() => 'abort');
  await addMovement(page, { monto: '10', desc: 'Café' });
  await page.waitForTimeout(3000);
  assert.strictEqual(await page.evaluate(() => localStorage.getItem('cf_gs_pend')), '1');
  setReply(() => ({ ok: true }));
  const before = posts.length;
  await page.evaluate(() => window.dispatchEvent(new Event('online')));
  await page.waitForTimeout(3000);
  assert.ok(posts.length > before);
  assert.strictEqual(await page.evaluate(() => localStorage.getItem('cf_gs_pend')), null);
  // Al reabrir con algo pendiente también se sincroniza
  setReply(() => 'abort');
  await addMovement(page, { monto: '5', desc: 'Pan' });
  await page.waitForTimeout(3000);
  setReply(() => ({ ok: true }));
  const b2 = posts.length;
  await page.reload();
  await dismissAvisos(page);
  await page.waitForTimeout(3000);
  assert.ok(posts.length > b2);
  assert.strictEqual(posts[posts.length - 1].rows.length, 2);
  await ctx.close();
});

test('exporta un archivo de Excel válido', async () => {
  const { ctx, page } = await open();
  await addMovement(page, { tipo: 'I', monto: '10', desc: 'Prueba <xml> & "comillas"' });
  await page.click('.tabs button[data-v="mant"]');
  const [dl] = await Promise.all([page.waitForEvent('download'), page.click('[data-a="xport"]')]);
  assert.match(dl.suggestedFilename(), /^Movimientos \d{4}-\d{2}-\d{2}\.xlsx$/);
  const buf = fs.readFileSync(await dl.path());
  assert.strictEqual(buf.slice(0, 2).toString(), 'PK');
  const s = buf.toString('utf8');
  assert.match(s, /Prueba &lt;xml&gt; &amp; &quot;comillas&quot;/);
  assert.match(s, /formatCode="0.0000"/);
  await ctx.close();
});

test('"Borrar todos mis datos" deja la app vacía otra vez', async () => {
  const { ctx, page } = await open();
  await addMovement(page, { monto: '99', desc: 'Algo' });
  await page.click('.tabs button[data-v="mov"]');
  assert.strictEqual(await page.locator('#app [data-a="reset"]').count(), 0, 'ya no está en Movimientos');
  await page.click('.tabs button[data-v="mant"]');
  await page.click('[data-a="reset"]');
  await page.click('[data-a="reset"]');
  await page.click('.tabs button[data-v="home"]');
  assert.match(await page.textContent('.hero .big'), /S\/\s*0\.00/);
  assert.strictEqual(await page.evaluate(() => JSON.parse(localStorage.getItem('cf_app_v1')).mov.length), 0);
  await ctx.close();
});

test('Google Sheets: se sincroniza sola cada 15 minutos y al abrir la app', async () => {
  // Simula una app ya configurada y sincronizada hace 20 minutos.
  const init = () => {
    if (sessionStorage.getItem('seeded')) return;
    sessionStorage.setItem('seeded', '1');
    localStorage.setItem('cf_gs', JSON.stringify({ on: true, url: 'https://script.google.com/macros/s/PRUEBA/exec', token: 'k' }));
    localStorage.setItem('cf_gs_at', String(Date.now() - 20 * 60 * 1000));
  };
  const { ctx, page, posts } = await open({ clock: true, init });
  const runs = () => posts.filter(p => p.action === 'load').length;
  await tick(page, 2000);
  assert.strictEqual(runs(), 1, 'al abrir revisa la hoja de inmediato');
  await tick(page, 10 * 60 * 1000);
  assert.strictEqual(runs(), 1, 'antes de 15 min no repite');
  await tick(page, 6 * 60 * 1000);
  assert.strictEqual(runs(), 2, 'a los 15 min sincroniza otra vez');
  await tick(page, 15 * 60 * 1000);
  assert.strictEqual(runs(), 3);
  assert.ok(posts.every(p => p.token === 'k'));
  await ctx.close();
});

test('Google Sheets: con error no insiste cada minuto, espera 15 min', async () => {
  const init = () => {
    if (sessionStorage.getItem('seeded')) return;
    sessionStorage.setItem('seeded', '1');
    localStorage.setItem('cf_gs', JSON.stringify({ on: true, url: 'https://script.google.com/macros/s/PRUEBA/exec', token: 'mala' }));
  };
  const { ctx, page, posts } = await open({ clock: true, init, reply: () => ({ ok: false, error: 'auth' }) });
  await tick(page, 2000);
  assert.strictEqual(posts.length, 1);
  await tick(page, 10 * 60 * 1000);
  assert.strictEqual(posts.length, 1);
  await tick(page, 6 * 60 * 1000);
  assert.strictEqual(posts.length, 2);
  assert.match(await page.textContent('#gsbar'), /No se pudo sincronizar/);
  await ctx.close();
});

for (const device of ['iPhone 8', 'iPhone 13']) {
  test('en ' + device + ' las ventanas se ven completas sin deslizar', async () => {
    const { ctx, page } = await open({ device });
    const fits = async name => {
      const r = await page.evaluate(() => {
        const s = document.querySelector('.sh'), btn = [...document.querySelectorAll('.sh .pri')].pop();
        const b = btn.getBoundingClientRect();
        return { scroll: s.scrollHeight - s.clientHeight, btnBottom: b.bottom, vh: innerHeight };
      });
      assert.ok(r.scroll <= 1, name + ': la ventana necesita deslizar ' + r.scroll + 'px');
      assert.ok(r.btnBottom <= r.vh, name + ': el botón queda fuera de la pantalla');
    };
    const close = () => page.click('.ov', { position: { x: 5, y: 5 } });
    await page.click('.tabs .plus'); await fits('nuevo gasto');
    await page.fill('#fm', '100'); await page.click('.sh .seg button[data-a="rep"][data-v="M"]'); await fits('gasto mensual con resumen');
    await page.click('.sh .chip[data-v="Deudas"]'); await page.fill('#fct', '12'); await fits('deuda en cuotas');
    await page.fill('#fx', 'Celular'); await page.click('.sh .pri[data-a="save"]');
    await page.click('.tabs button[data-v="mov"]');
    await (await movBtn(page, 'Celular', 'medit')).click(); await fits('editar movimiento'); await close();
    await page.click('.tabs button[data-v="debt"]');
    await page.locator('[data-a="dedit"]').first().click(); await fits('editar deuda'); await close();
    await page.click('.tabs button[data-v="home"]');
    await page.locator('[data-a="ppo"]').first().click(); await fits('pago parcial'); await close();
    await page.click('.tabs button[data-v="mant"]');
    await page.click('[data-a="set"]'); await fits('ajustes'); await close();
    await page.click('[data-a="cnew"]'); await fits('nueva categoría'); await close();
    await page.click('.tabs button[data-v="sav"]');
    await page.click('[data-a="gnew"]'); await fits('nueva meta'); await close();
    await ctx.close();
  });
}

test('"Probar aviso" sin ntfy aclara que la hoja sí está conectada', async () => {
  const { ctx, page } = await open({ reply: b => b.action === 'ping' ? { ok: false, error: 'nontfy' } : { ok: true } });
  await page.click('.tabs button[data-v="mant"]');
  await page.fill('#gsu', SCRIPT_URL);
  await page.fill('#gst', 'k');
  await page.click('[data-a="gsping"]');
  await page.waitForFunction(() => /La conexión con tu hoja funciona/.test(document.body.textContent));
  await ctx.close();
});

// Hoja simulada compartida: guarda filas y la copia completa, como el script real.
function sheetStore() {
  const db = { ts: 0, state: '', rows: [] };
  return { db, reply: b => {
    if (b.token !== 'k') return { ok: false, error: 'auth' };
    if (b.action === 'load') return { ok: true, ts: db.ts, state: db.state };
    if (b.action === 'ver') return { ok: true, ts: db.ts };
    if (b.action === 'sync') { db.rows = b.rows; if (typeof b.state === 'string') { db.state = b.state; db.ts = b.ts; } return { ok: true }; }
    return { ok: false, error: 'accion' };
  } };
}
async function connect(page) {
  await page.click('.tabs button[data-v="mant"]');
  await page.fill('#gsu', SCRIPT_URL);
  await page.fill('#gst', 'k');
  await page.click('[data-a="gstog"]');
  await page.waitForFunction(() => /Al día/.test(document.querySelector('#gsst').textContent));
}

test('mismos datos en otro navegador: al conectar la hoja se cargan', async () => {
  const sh = sheetStore();
  const A = await open({ reply: sh.reply });
  await connect(A.page);
  await addMovement(A.page, { tipo: 'I', monto: '1500', desc: 'Sueldo de Safari' });
  await A.page.waitForFunction(() => gs.status === 'ok' && !gs.busy && document.querySelector('#gsbar').textContent === '');
  await new Promise(r => setTimeout(r, 600));
  assert.match(sh.db.state, /Sueldo de Safari/);
  // "Edge": navegador nuevo, vacío
  const B = await open({ reply: sh.reply });
  assert.match(await B.page.textContent('.hero .big'), /S\/\s*0\.00/);
  await connect(B.page);
  await B.page.click('.tabs button[data-v="home"]');
  assert.match(await B.page.textContent('.hero .big'), /S\/\s*1,500\.00/);
  // Lo que se registra en B llega a A al volver a abrirla
  await addMovement(B.page, { monto: '200', desc: 'Compra desde Edge' });
  await new Promise(r => setTimeout(r, 1200));
  await A.page.reload();
  await new Promise(r => setTimeout(r, 1200));
  await dismissAvisos(A.page);
  await A.page.click('.tabs button[data-v="mov"]');
  assert.match(await A.page.textContent('#app'), /Compra desde Edge/);
  await A.ctx.close(); await B.ctx.close();
});

test('un navegador vacío nunca borra los datos de la hoja', async () => {
  const sh = sheetStore();
  sh.db.ts = Date.now() - 1000; sh.db.state = JSON.stringify({ cfg: { s0: 50 }, mov: [{ id: 1, t: 'I', c: 'Sueldo', d: '2026-12-01', m: 10, s: 'R', x: 'Previo' }] });
  const B = await open({ reply: sh.reply });
  await connect(B.page);
  assert.match(sh.db.state, /Previo/);
  assert.strictEqual(B.posts.filter(p => p.action === 'sync').length, 0);
  await B.ctx.close();
});

test('con el script anterior (sin "load") la copia a la hoja sigue funcionando', async () => {
  const { ctx, page, posts } = await open({ reply: b => b.action === 'load' ? { ok: false, error: 'accion' } : { ok: true } });
  await connect(page);
  await addMovement(page, { monto: '15', desc: 'Pan' });
  await new Promise(r => setTimeout(r, 1000));
  assert.ok(posts.some(p => p.action === 'sync' && p.rows.length === 1));
  assert.strictEqual(await page.textContent('#gsbar'), '', 'sin error no se muestra la franja');
  assert.strictEqual(await page.evaluate(() => gs.status), 'ok');
  await ctx.close();
});

test('se sincroniza al instante al registrar y al pagar una cuota', async () => {
  const sh = sheetStore();
  const { ctx, page, posts } = await open({ reply: sh.reply });
  await connect(page);
  const n0 = posts.filter(p => p.action === 'sync').length;
  await addMovement(page, { monto: '12', desc: 'Taxi' });
  await new Promise(r => setTimeout(r, 900));
  assert.strictEqual(posts.filter(p => p.action === 'sync').length, n0 + 1, 'registro');
  // Cuota planificada que vence hoy -> "Ya pagué"
  await fondear(page, 100);
  await page.click('.tabs .plus');
  await page.fill('#fm', '80');
  await page.click('.sh .chip[data-v="Deudas"]');
  await page.fill('#fct', '12');
  await page.fill('#fx', 'Celular');
  await page.click('.sh .pri[data-a="save"]');
  await new Promise(r => setTimeout(r, 900));
  const n1 = posts.filter(p => p.action === 'sync').length;
  await page.click('.tabs button[data-v="home"]');
  const ask = page.locator('[data-a="askyes"]');
  if (await ask.count()) await ask.click(); else await page.locator('[data-a="tog"]').first().click();
  await new Promise(r => setTimeout(r, 900));
  assert.strictEqual(posts.filter(p => p.action === 'sync').length, n1 + 1, 'pago de cuota');
  assert.ok(sh.db.rows.some(r => r[3] === 'Deudas' && r[6] === 'Real'));
  await ctx.close();
});

test('si la sincronización falla, se avisa en la pantalla principal', async () => {
  const { ctx, page, setReply } = await open();
  await connect(page);
  setReply(() => 'abort');
  await addMovement(page, { monto: '9', desc: 'Café' });
  await page.click('.tabs button[data-v="home"]');
  await page.waitForFunction(() => /No se pudo sincronizar/.test(document.querySelector('#gsbar').textContent));
  setReply(() => ({ ok: true }));
  await page.click('#gsbar [data-a="gsnow"]');
  await page.waitForFunction(() => gs.status === 'ok' && !gs.busy && document.querySelector('#gsbar').textContent === '');
  await ctx.close();
});

test('libre para gastar y análisis usan el saldo real, no lo planeado', async () => {
  const { ctx, page } = await open();
  await page.click('[data-a="set"]'); await page.fill('[data-ac0="Bancos"]', '100'); await page.click('[data-a="savecfg"]');
  // Ingreso futuro planeado y gasto futuro planeado: no deben cambiar el saldo real ni lo libre
  const d = new Date(); d.setDate(d.getDate() + 20);
  const fut = d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0');
  for (const [tipo, monto] of [['I', '3000'], ['G', '500']]) {
    await page.click('.tabs .plus');
    if (tipo === 'I') await page.click('.sh .seg button[data-v="I"]');
    await page.fill('#fm', monto); await page.fill('#fd', fut);
    await page.click('.sh .seg button[data-a="est"][data-v="P"]');
    await page.click('.sh .pri[data-a="save"]');
  }
  await page.click('.tabs button[data-v="home"]');
  await page.click('.nav [data-v="-1"]').catch(() => {});
  await page.evaluate(() => { ui.mes = todayS().slice(0, 7); render(); });
  const txt = await page.textContent('#app');
  assert.match(await page.textContent('.hero .big'), /S\/\s*100\.00/);
  const dias = await page.evaluate(() => { const t = new Date(); return new Date(t.getFullYear(), t.getMonth() + 1, 0).getDate() - t.getDate() + 1; });
  const libreEsp = 100; // lo planificado no se descuenta
  if (libreEsp > 0) {
    const porDia = (libreEsp / dias).toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
    assert.ok(txt.includes('S/ ' + porDia), 'por día = saldo real / días restantes (' + porDia + ')');
  }
  assert.doesNotMatch(txt, /3,100/, 'el ingreso planeado no se cuenta');
  assert.match(txt, /Aún no hay movimientos reales para analizar/);
  await ctx.close();
});

test('los meses se listan del más reciente al más antiguo', async () => {
  const { ctx, page } = await open();
  await fondear(page, 100);
  for (const [dia, desc] of [['2026-10-05', 'Viejo'], ['2026-12-20', 'Nuevo'], ['2026-11-10', 'Medio']]) {
    await page.click('.tabs .plus'); await page.fill('#fm', '5'); await page.fill('#fx', desc); await page.fill('#fd', dia);
    await page.click('.sh .pri[data-a="save"]');
  }
  await page.click('.tabs button[data-v="mov"]');
  await page.click('[data-a="fso"]');
  await page.click('.sh button:has-text("Todos los meses")');
  if (await page.locator('.sh [data-a="fsx"]').count()) await page.locator('.sh [data-a="fsx"]').first().click();
  await page.evaluate(() => { st.mov.forEach(x => { ui.dop[x.d] = true; }); render(); });
  const txt = await page.textContent('#app');
  assert.ok(txt.indexOf('Nuevo') < txt.indexOf('Medio') && txt.indexOf('Medio') < txt.indexOf('Viejo'));
  await ctx.close();
});

const seeded = () => {
  if (sessionStorage.getItem('seeded')) return;
  sessionStorage.setItem('seeded', '1');
  localStorage.setItem('cf_gs', JSON.stringify({ on: true, url: 'https://script.google.com/macros/s/PRUEBA/exec', token: 'k' }));
};

test('al abrir, la carga desde la hoja empieza al tocar "Entendido"', async () => {
  const sh = sheetStore();
  sh.db.ts = Date.now(); sh.db.state = JSON.stringify({ cfg: { s0: 75, ok: false }, mov: [] });
  const { ctx, page, posts } = await open({ reply: sh.reply, init: seeded, keepAvisos: true });
  await new Promise(r => setTimeout(r, 800));
  assert.strictEqual(posts.length, 0, 'no carga mientras se ven los avisos');
  await cerrarAvisos(page);
  await page.waitForFunction(() => /75\.00/.test(document.querySelector('.hero .big').textContent));
  assert.strictEqual(posts[0].action, 'load');
  await ctx.close();
});

test('si la carga tarda más de 2 segundos aparece el indicador, y se quita al terminar', async () => {
  const sh = sheetStore();
  sh.db.ts = Date.now(); sh.db.state = JSON.stringify({ cfg: { s0: 40 }, mov: [] });
  const { ctx, page } = await open({ reply: sh.reply, init: seeded, keepAvisos: true, delay: 3500 });
  await cerrarAvisos(page);
  await new Promise(r => setTimeout(r, 1500));
  assert.strictEqual(await page.locator('#gsload').count(), 0, 'antes de 2 s no aparece');
  await page.waitForSelector('#gsload', { timeout: 3000 });
  assert.match(await page.textContent('#gsload'), /Cargando tus datos/);
  await page.waitForSelector('#gsload', { state: 'detached', timeout: 6000 });
  assert.match(await page.textContent('.hero .big'), /40\.00/);
  await ctx.close();
});

test('si la carga es rápida no aparece el indicador', async () => {
  const sh = sheetStore();
  const { ctx, page } = await open({ reply: sh.reply, init: seeded, keepAvisos: true, delay: 300 });
  await cerrarAvisos(page);
  await new Promise(r => setTimeout(r, 2600));
  assert.strictEqual(await page.locator('#gsload').count(), 0);
  await ctx.close();
});

async function setSaldo(page, v) { await page.click('[data-a="set"]'); await page.fill('[data-ac0="Bancos"]', v); await page.click('[data-a="savecfg"]'); }
const hoyMas = n => { const d = new Date(); d.setDate(d.getDate() + n); return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0'); };

test('hoy puedes gastar: saldo real menos las deudas pendientes del mes, entre los días que quedan', async () => {
  const { ctx, page } = await open();
  await setSaldo(page, '1000');
  await page.click('.tabs .plus'); await page.fill('#fm', '750'); await page.click('.sh .chip[data-v="Deudas"]'); await page.fill('#fx', 'Ivan');
  await page.click('.sh .seg button[data-a="dm"][data-v="U"]'); await page.fill('#fd', hoy() + '-01'); await page.click('.sh .seg button[data-a="est"][data-v="P"]'); await page.click('.sh .pri[data-a="save"]');
  await page.click('.tabs button[data-v="home"]');
  const L = await page.evaluate(() => libre());
  assert.strictEqual(L.deu, 750);
  assert.strictEqual(L.free, 250);
  assert.ok(Math.abs(L.porDia - 250 / L.left) < 0.01);
  const txt = await page.textContent('#app');
  assert.match(txt, /Hoy puedes gastar.*S\/ 1,000\.00 − S\/ 750\.00 de pagos pendientes = S\/ 250\.00 libres/s);
  await ctx.close();
});

test('cuotas: el total de cuotas empieza vacío, es obligatorio y siempre parte de la cuota 1', async () => {
  const { ctx, page } = await open();
  await page.click('.tabs .plus'); await page.fill('#fm', '50'); await page.click('.sh .chip[data-v="Deudas"]'); await page.fill('#fx', 'Tablet');
  assert.strictEqual(await page.inputValue('#fct'), '');
  assert.strictEqual(await page.locator('#fc0').count(), 0, 'sin "Desde n°"');
  await page.click('.sh .pri[data-a="save"]');
  assert.match(await page.textContent('.sh #err'), /cuántas cuotas/);
  await page.fill('#fct', '3');
  assert.match(await page.textContent('.sh .sum'), /Se crearán 3 movimientos/);
  await page.click('.sh .pri[data-a="save"]');
  const x = await page.evaluate(() => st.mov.filter(v => /Tablet/.test(v.x)).map(v => v.x));
  assert.deepStrictEqual(x, ['Tablet · cuota 1/3', 'Tablet · cuota 2/3', 'Tablet · cuota 3/3']);
  await ctx.close();
});

test('avisa cuando el ritmo de gasto supera lo que alcanza por día', async () => {
  const { ctx, page } = await open();
  await setSaldo(page, '200');
  await addMovement(page, { monto: '150', desc: 'Compras grandes' });
  await page.click('.tabs button[data-v="home"]');
  const L = await page.evaluate(() => libre());
  if (L.ritmo > L.porDia) assert.match(await page.textContent('#app'), /gastas S\/ [\d,.]+ al día/);
  assert.ok(L.ritmo > 0);
  await ctx.close();
});

test('al registrar un gasto muestra el consejo de gasto diario', async () => {
  const { ctx, page } = await open();
  await setSaldo(page, '500');
  await addMovement(page, { monto: '20', desc: 'Almuerzo' });
  await page.waitForSelector('#tip');
  assert.match(await page.textContent('#tip'), /Consejo: desde hoy puedes gastar hasta S\/ [\d,.]+ por día/);
  await addMovement(page, { tipo: 'I', monto: '20', desc: 'Venta' });
  await ctx.close();
});

test('con el script anterior, un navegador vacío no borra la hoja aunque cambies ajustes', async () => {
  const { ctx, page, posts } = await open({ reply: b => b.action === 'load' ? { ok: false, error: 'accion' } : { ok: true } });
  await connect(page);
  await page.click('.tabs button[data-v="mant"]');
  await page.click('[data-a="set"]'); await page.fill('[data-ac0="Bancos"]', '50'); await page.click('[data-a="savecfg"]');
  await new Promise(r => setTimeout(r, 1000));
  assert.strictEqual(posts.filter(p => p.action === 'sync').length, 0, 'no envía una lista vacía');
  await ctx.close();
});

test('"Borrar todos mis datos" sí vacía la hoja a propósito', async () => {
  const sh = sheetStore();
  const { ctx, page, posts } = await open({ reply: sh.reply });
  await connect(page);
  await addMovement(page, { monto: '5', desc: 'x' });
  await new Promise(r => setTimeout(r, 900));
  await page.click('.tabs button[data-v="mant"]');
  await page.click('[data-a="reset"]'); await page.click('[data-a="reset"]');
  await new Promise(r => setTimeout(r, 900));
  const last = posts.filter(p => p.action === 'sync').pop();
  assert.strictEqual(last.rows.length, 0);
  assert.strictEqual(last.borrar, true);
  await ctx.close();
});

test('recupera tus datos desde las filas de una hoja restaurada', async () => {
  const sent = [];
  const reply = b => {
    if (b.action === 'load') return { ok: true, ts: 0, state: '', s0: 628.82, cats: ['Ahorro', 'Deudas'], lims: [200, ''], rows: [
      ['1001', '2026-12-01', 'Ingreso', 'Sueldo', 'Sueldo dic', 3000, 'Real', '', '', ''],
      ['1002', '2026-12-20', 'Gasto', 'Deudas', 'Celular · cuota 1/2', 80, 'Planeado', '', '', 'Celular'],
      ['1003', '2027-01-20', 'Gasto', 'Deudas', 'Celular · cuota 2/2', 80, 'Planeado', '', '', 'Celular'],
      ['1004', '2026-12-05', 'Gasto', 'Alimentación', 'Helados', 8, 'Real', '', '', 'Helados']] };
    if (b.action === 'sync') { sent.push(b); return { ok: true }; }
    return { ok: false, error: 'accion' };
  };
  const { ctx, page } = await open({ reply });
  await connect(page);
  await page.click('.tabs button[data-v="home"]');
  assert.match(await page.textContent('.hero .big'), /S\/\s*3,620\.82/);
  await page.click('.tabs button[data-v="debt"]');
  assert.match(await page.textContent('#app'), /Celular/);
  assert.match(await page.textContent('#app'), /2 cuotas/);
  await new Promise(r => setTimeout(r, 900));
  assert.ok(sent.length && sent[sent.length - 1].rows.length === 4 && sent[sent.length - 1].state, 'vuelve a guardar la copia completa');
  await ctx.close();
});

// ===== Nuevo diseño (diciembre 2026) =====
const hoy = () => { const d = new Date(); return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0'); };

test('movimientos: dentro del mes, del día 1 al último', async () => {
  const { ctx, page } = await open();
  await fondear(page, 100);
  const ym = hoy();
  for (const [dia, desc] of [[ym + '-15', 'Quince'], [ym + '-31'.replace(/-31$/, '-28'), 'Veintiocho'], [ym + '-10', 'Diez']]) {
    await page.click('.tabs .plus'); await page.fill('#fm', '10'); await page.fill('#fx', desc); await page.fill('#fd', dia);
    await page.click('.sh .seg button[data-a="est"][data-v="P"]');
    await page.click('.sh .pri[data-a="save"]');
  }
  await page.click('.tabs button[data-v="mov"]');
  await page.evaluate(() => { st.mov.forEach(x => { ui.dop[x.d] = true; }); render(); });
  let txt = await page.textContent('#app');
  assert.ok(txt.indexOf('Diez') < txt.indexOf('Quince') && txt.indexOf('Quince') < txt.indexOf('Veintiocho'), 'del día 1 al último');
  // Marcar uno como pagado no cambia el orden.
  await (await movBtn(page, 'Diez', 'tog')).click();
  txt = await page.textContent('#app');
  assert.ok(txt.indexOf('Diez') < txt.indexOf('Quince'), 'pagar no cambia el orden');
  await ctx.close();
});

test('nuevo diseño: sin emojis, íconos de línea, filtros en una línea y meses con mayúscula', async () => {
  const { ctx, page, errors } = await open({ device: 'iPhone SE' });
  await fondear(page, 100);
  await page.click('.tabs .plus'); await page.fill('#fm', '12'); await page.fill('#fx', 'Pan'); await page.click('.sh .pri[data-a="save"]');
  for (const tab of ['home', 'mov', 'debt', 'sav', 'plan', 'mant']) {
    await page.click('.tabs button[data-v="' + tab + '"]');
    const txt = await page.textContent('#app');
    assert.ok(!/[\u{1F300}-\u{1FAFF}\u{2600}-\u{27BF}]/u.test(txt), 'sin emojis en ' + tab);
  }
  assert.strictEqual(await page.locator('.tabs svg.ic').count(), 7, 'barra con 6 íconos y el botón +');
  await page.click('.tabs button[data-v="mov"]');
  // Movimientos: Todos/Planeados/Reales, la lupa y Filtros en una sola línea.
  const mids = await page.$$eval('.m5bar .m5seg button, .m5bar .m5ic', b => b.map(x => { const r = x.getBoundingClientRect(); return Math.round(r.top + r.height / 2); }));
  assert.strictEqual(mids.length, 5); assert.ok(Math.max(...mids) - Math.min(...mids) <= 3, 'selector, lupa y filtros en una sola línea: ' + mids);
  const mes = await page.evaluate(() => cap(ml(ui.mes)));
  assert.match(mes, /^[A-ZÁÉÍÓÚ]/, 'el mes empieza con mayúscula: ' + mes);
  assert.ok(await page.locator('.m5d .m5b').count() > 0, 'fecha grande a la izquierda de cada día');
  assert.deepStrictEqual(errors, []);
  await ctx.close();
});

test('ajustes: con presupuesto, Editar y Eliminar quedan en una sola fila', async () => {
  const { ctx, page, errors } = await open({ device: 'iPhone 13' });
  await page.click('.tabs button[data-v="mant"]');
  await page.locator('.cat', { hasText: 'Servicios' }).locator('[data-a="cedit"]').click();
  await page.fill('#cb', '201'); await page.click('.sh .pri[data-a="csave"]');
  const it = page.locator('.cat', { hasText: 'Servicios' });
  assert.match(await it.textContent(), /Presupuesto S\/\s?201\.00 al mes/);
  const [e, d] = await Promise.all([it.locator('[data-a="cedit"]').boundingBox(), it.locator('[data-a="cdl"]').boundingBox()]);
  assert.ok(Math.abs(e.y - d.y) < 2, 'Editar y Eliminar a la misma altura');
  const ropa = await page.locator('.cat', { hasText: 'Ropa' }).boundingBox(), serv = await it.boundingBox();
  assert.ok(serv.height <= ropa.height + 24, 'la fila no crece de más: ' + serv.height + ' vs ' + ropa.height);
  assert.deepStrictEqual(errors, []);
  await ctx.close();
});

test('movimientos: al tocar un planeado salen Marcar real, Editar, Duplicar y Eliminar', async () => {
  for (const device of ['iPhone 8', 'iPhone 13']) {
    const { ctx, page, errors } = await open({ device });
    await page.click('.tabs .plus'); await page.fill('#fm', '2650'); await page.fill('#fx', 'Sueldo de Diciembre');
    await page.click('.sh [data-a="est"][data-v="P"]'); await page.click('.sh .pri[data-a="save"]');
    await page.click('.tabs button[data-v="mov"]');
    assert.strictEqual(await page.locator('.m5bt').count(), 0, 'sin botones hasta tocar el movimiento');
    const tog = await movBtn(page, 'Sueldo de Diciembre', 'tog');
    assert.strictEqual((await tog.textContent()).trim(), 'Marcar real');
    assert.match(await page.textContent('.m5w.op'), /Planeado[\s\S]*Marcar real[\s\S]*Editar[\s\S]*Duplicar[\s\S]*Eliminar/);
    const sobra = await page.locator('.m5w.op').evaluate(el => el.scrollWidth - el.clientWidth);
    assert.ok(sobra <= 0, device + ': los botones no se salen de la pantalla');
    assert.deepStrictEqual(errors, []);
    await ctx.close();
  }
});

test('botón calendario: saldo a la fecha elegida y mes desde el día 01', async () => {
  const { ctx, page, errors } = await open({ clock: true });
  await page.clock.setFixedTime(new Date('2026-12-07T10:00:00'));
  await page.reload(); await dismissAvisos(page);
  await page.evaluate(() => { st.cfg.s0 = 1000; st.cfg.ok = true;
    st.mov.push({ id: 1, t: 'I', c: 'Sueldo', x: 'Sueldo nov', d: '2026-11-30', m: 500, s: 'R' },
      { id: 2, t: 'G', c: 'Servicios', x: 'Luz', d: '2026-12-03', m: 100, s: 'R' },
      { id: 3, t: 'I', c: 'Sueldo', x: 'Sueldo dic', d: '2026-12-15', m: 2000, s: 'P' },
      { id: 4, t: 'G', c: 'Ropa', x: 'Polo', d: '2026-12-20', m: 300, s: 'P' }); save(); render(); });
  await page.click('.tbtn [data-a="cal"]');
  assert.strictEqual(await page.inputValue('#cald'), '2026-12-07');
  let txt = await page.textContent('#calr');
  assert.match(txt, /S\/ 1,400\.00/, 'saldo hoy = 1000 + 500 − 100');
  const [bell, cal] = await Promise.all([page.locator('.tbtn [data-a="av"]').boundingBox(), page.locator('.tbtn [data-a="cal"]').boundingBox()]);
  assert.ok(cal.x > bell.x && Math.abs(cal.y - bell.y) < 2, 'el calendario está al lado de la campana, en la misma fila');
  assert.match(txt, /Del 01\/12\/2026 al 07\/12\/2026/);
  assert.match(txt, /S\/ 0\.00 − S\/ 100\.00 = -S\/ 100\.00/);
  await page.fill('#cald', '2026-12-31');
  txt = await page.textContent('#calr');
  assert.match(txt, /Saldo al 31\/12\/2026/);
  assert.match(txt, /Asumiendo que se cumplió todo lo planeado/);
  assert.match(txt, /S\/ 3,100\.00/, 'proyectado = 1400 + 2000 − 300');
  assert.match(txt, /S\/ 2,000\.00 − S\/ 400\.00 = S\/ 1,600\.00/);
  await page.fill('#cald', '2026-11-30');
  assert.match(await page.textContent('#calr'), /Del 01\/11\/2026 al 30\/11\/2026/);
  await page.fill('#cald', '2026-12-31');
  await page.click('.sh .pri[data-a="calok"]');
  assert.strictEqual(await page.locator('#cald').count(), 0);
  let hero = await page.textContent('.hero');
  assert.match(hero, /Saldo al 31\/12\/2026/); assert.match(hero, /S\/ 3,100\.00/, 'Inicio muestra el saldo de la fecha elegida');
  await page.click('.hero [data-a="vdx"]');
  hero = await page.textContent('.hero');
  assert.match(hero, /Saldo (real|total) hoy/); assert.match(hero, /S\/ 1,400\.00/);
  assert.deepStrictEqual(errors, []);
  await ctx.close();
});

test('al cambiar de sección siempre empieza desde arriba', async () => {
  const { ctx, page, errors } = await open({ device: 'iPhone 13' });
  await page.evaluate(() => { for (let k = 0; k < 30; k++) st.mov.push({ id: k + 1, t: 'G', c: 'Otros', x: 'Gasto ' + k, d: todayS(), m: 1, s: 'R' }); save(); render(); });
  await page.click('.tabs button[data-v="mov"]');
  await page.evaluate(() => window.scrollTo(0, 2000));
  assert.ok(await page.evaluate(() => window.scrollY) > 100);
  await page.click('.tabs button[data-v="mant"]');
  assert.strictEqual(await page.evaluate(() => window.scrollY), 0, 'Ajustes empieza arriba');
  await page.evaluate(() => window.scrollTo(0, 1500));
  await page.click('.tabs button[data-v="mov"]');
  assert.strictEqual(await page.evaluate(() => window.scrollY), 0, 'Movimientos empieza arriba');
  assert.deepStrictEqual(errors, []);
  await ctx.close();
});

test('escenario del calendario: lo planeado hasta esa fecha se ve pagado sin cambiar tus datos', async () => {
  const { ctx, page, errors } = await open({ clock: true });
  await page.clock.setFixedTime(new Date('2026-12-07T10:00:00'));
  await page.reload(); await dismissAvisos(page);
  await page.evaluate(() => { st.cfg.s0 = 1000; st.cfg.ok = true;
    st.mov.push({ id: 11, g: 11, n: 'Celular', t: 'G', c: 'Deudas', x: 'Celular · cuota 1/2', d: '2026-12-10', m: 100, s: 'P' },
      { id: 12, g: 11, n: 'Celular', t: 'G', c: 'Deudas', x: 'Celular · cuota 2/2', d: '2027-01-10', m: 100, s: 'P' },
      { id: 13, t: 'I', c: 'Sueldo', x: 'Sueldo dic', d: '2026-12-15', m: 2000, s: 'P' }); save(); render(); });
  await page.click('.tbtn [data-a="cal"]'); await page.fill('#cald', '2026-12-31'); await page.click('.sh .pri[data-a="calok"]');
  assert.strictEqual(await page.locator('.scn').count(), 0, 'sin franja naranja');
  assert.strictEqual(await page.locator('.top .bell.on[data-a="cal"]').count(), 1, 'el calendario se pinta de blanco');
  assert.match(await page.textContent('.hero'), /Saldo al 31\/12\/2026/);
  assert.match(await page.textContent('.hero'), /S\/ 2,900\.00/);
  await page.click('.tabs button[data-v="debt"]');
  const deb = await page.textContent('#app');
  assert.match(deb, /Celular/, 'la deuda se mantiene');
  assert.match(deb, /Pagado S\/ 100\.00/, 'la cuota de diciembre se ve pagada');
  await page.click('.tabs button[data-v="mov"]');
  await page.evaluate(() => { st.mov.forEach(x => { ui.dop[x.d] = true; }); render(); });
  const it = page.locator('.m5w', { hasText: 'Sueldo dic' });
  assert.match(await it.textContent(), /Cobrado · escenario/);
  await it.locator('.m5i').click();
  assert.strictEqual(await it.locator('[data-a="tog"]').count(), 0, 'en el escenario no se puede marcar');
  assert.deepStrictEqual(await page.evaluate(() => st.mov.map(v => v.s)), ['P', 'P', 'P'], 'tus datos siguen como planeados');
  await page.click('.top [data-a="cal"]'); await page.click('.sh [data-a="vdx"]');
  assert.strictEqual(await page.locator('.top .bell.on').count(), 0);
  assert.strictEqual(await page.locator('.sh').count(), 0);
  assert.match(await page.locator('.m5w', { hasText: 'Sueldo dic' }).textContent(), /Planeado/);
  assert.deepStrictEqual(errors, []);
  await ctx.close();
});

test('si la hoja no responde, la carga no se queda colgada: avisa y deja usar la app', async () => {
  const init = () => { window.GS_MAX_TEST = 1500; if (sessionStorage.getItem('s2')) return; sessionStorage.setItem('s2', '1');
    localStorage.setItem('cf_gs', JSON.stringify({ on: true, url: 'https://script.google.com/macros/s/PRUEBA/exec', token: 'k' }));
    localStorage.setItem('cf_app_v1', JSON.stringify({ cfg: { s0: 300, ok: true }, mov: [{ id: 1, t: 'G', c: 'Otros', x: 'Pan', d: '2026-12-01', m: 5, s: 'R' }], ts: 5 })); };
  const { ctx, page, errors } = await open({ init, reply: () => ({ ok: true, ts: 0, state: '' }), delay: 60000, keepAvisos: true });
  await cerrarAvisos(page);
  await new Promise(r => setTimeout(r, 2500));
  assert.strictEqual(await page.locator('#gsload').count(), 0, 'con datos en el teléfono no bloquea la pantalla');
  assert.match(await page.textContent('.hero .big'), /295\.00/, 'muestra lo guardado en el teléfono');
  await page.waitForFunction(() => /tardó demasiado/.test(document.querySelector('#gsbar').textContent), null, { timeout: 8000 });
  assert.strictEqual(await page.evaluate(() => gs.busy), false, 'no queda ocupada para siempre');
  await ctx.close();
});

test('la hoja es la fuente principal: al abrir se usan sus datos si aquí no hay cambios sin enviar', async () => {
  const sh = sheetStore();
  sh.db.ts = 10; sh.db.state = JSON.stringify({ cfg: { s0: 900, ok: true }, mov: [], ts: 10 });
  const init = () => { if (sessionStorage.getItem('s3')) return; sessionStorage.setItem('s3', '1');
    localStorage.setItem('cf_gs', JSON.stringify({ on: true, url: 'https://script.google.com/macros/s/PRUEBA/exec', token: 'k' }));
    localStorage.setItem('cf_app_v1', JSON.stringify({ cfg: { s0: 100, ok: true }, mov: [{ id: 1, t: 'G', c: 'Otros', x: 'Viejo', d: '2026-12-01', m: 5, s: 'R' }], ts: 99 })); };
  const { ctx, page, posts } = await open({ init, reply: sh.reply, keepAvisos: true });
  await cerrarAvisos(page);
  await page.waitForFunction(() => /900\.00/.test(document.querySelector('.hero .big').textContent));
  assert.ok(!posts.some(p => p.action === 'sync'), 'no pisa la hoja con lo del teléfono');
  await ctx.close();
});

test('la ventana de carga tiene una x para cerrarla y sincronizar después', async () => {
  const sh = sheetStore();
  sh.db.ts = Date.now(); sh.db.state = JSON.stringify({ cfg: { s0: 40 }, mov: [] });
  const { ctx, page, errors } = await open({ reply: sh.reply, init: seeded, keepAvisos: true, delay: 5000 });
  await cerrarAvisos(page);
  await page.waitForSelector('#gsload', { timeout: 4000 });
  await page.click('#gsload [data-a="gslx"]');
  assert.strictEqual(await page.locator('#gsload').count(), 0, 'se cierra con la x');
  await page.waitForFunction(() => /40\.00/.test(document.querySelector('.hero .big').textContent), null, { timeout: 8000 });
  assert.deepStrictEqual(errors, []);
  await ctx.close();
});

test('iPhone: las sincronizaciones normales no usan keepalive (con la redirección de Google se colgaban)', async () => {
  const sh = sheetStore();
  const init = () => { if (sessionStorage.getItem('s4')) return; sessionStorage.setItem('s4', '1');
    localStorage.setItem('cf_gs', JSON.stringify({ on: true, url: 'https://script.google.com/macros/s/PRUEBA/exec', token: 'k' })); };
  const { ctx, page, errors } = await open({ init, reply: sh.reply, keepAvisos: true });
  const ka = [];
  await page.exposeFunction('__ka', v => ka.push(v));
  await page.evaluate(() => { const f = window.fetch; window.__n = 0; window.fetch = (u, o) => { window.__n++; window.__ka(!!(o && o.keepalive)); return f(u, o); }; });
  await cerrarAvisos(page);
  await fondear(page, 100);
  await page.click('.tabs .plus'); await page.fill('#fm', '12'); await page.fill('#fx', 'Pan'); await page.click('.sh .pri[data-a="save"]');
  await page.waitForFunction(() => window.__n >= 1 && gs.status === 'ok' && !gs.busy);
  assert.ok(ka.length >= 1, 'hubo envío');
  assert.ok(ka.every(v => v === false), 'ninguna usa keepalive: ' + ka);
  assert.deepStrictEqual(errors, []);
  await ctx.close();
});

const GS_INIT = (key, extra) => `(() => { window.GS_MAX_TEST = 2000; if (sessionStorage.getItem('${key}')) return; sessionStorage.setItem('${key}', '1');
  localStorage.setItem('cf_gs', JSON.stringify({ on: true, url: 'https://script.google.com/macros/s/PRUEBA/exec', token: 'k' }));
  localStorage.setItem('cf_app_v1', JSON.stringify({ cfg: { s0: 100, ok: true }, mov: [], ts: 1 })); ${extra || ''} })()`;
async function registrar(page) {
  await addMovement(page, { tipo: 'I', monto: 2650, desc: 'Sueldo prueba' });
  await page.waitForFunction(() => gs.status === 'ok' && !gs.busy && !gs.dirty, null, { timeout: 15000 });
  await addMovement(page, { tipo: 'G', monto: 12.5, desc: 'Pan prueba' });
  await page.waitForFunction(() => gs.status === 'ok' && !gs.busy && !gs.dirty, null, { timeout: 15000 });
}

test('iPhone sin respuestas: lee la hoja por <script> y confirma lo enviado, sin mostrar error', async () => {
  const sh = sheetStore();
  sh.db.ts = 1; sh.db.state = JSON.stringify({ cfg: { s0: 100, ok: true }, mov: [], ts: 1 });
  const { ctx, page, errors, posts } = await open({ init: GS_INIT('l1'), reply: sh.reply, lost: true, keepAvisos: true });
  await dismissAvisos(page);
  await registrar(page);
  assert.ok(posts.some(p => p.action === 'load' && p._via === 'get'), 'la carga va por <script>');
  assert.ok(posts.some(p => p.action === 'ver' && p._via === 'get'), 'confirma leyendo la fecha de la hoja');
  assert.deepStrictEqual(sh.db.rows.map(r => [r[2], r[4], r[5], r[6]]).sort(), [['Gasto', 'Pan prueba', 12.5, 'Real'], ['Ingreso', 'Sueldo prueba', 2650, 'Real']]);
  assert.strictEqual(JSON.parse(sh.db.state).mov.length, 2, 'la copia completa también llegó');
  assert.strictEqual(await page.locator('#gsbar.bad').count(), 0, 'no aparece "No se pudo sincronizar"');
  assert.match(await page.textContent('.hero .big'), /2,737\.50/);
  assert.deepStrictEqual(errors, []);
  await ctx.close();
});

test('registros de ingresos y gastos llegan a la hoja (conexión normal)', async () => {
  const sh = sheetStore();
  const { ctx, page, errors, posts } = await open({ init: GS_INIT('l2'), reply: sh.reply, keepAvisos: true });
  await dismissAvisos(page);
  await registrar(page);
  assert.ok(!posts.some(p => p.action === 'ver'), 'con respuesta normal no hace falta confirmar');
  assert.deepStrictEqual(sh.db.rows.map(r => [r[2], r[3], r[5]]).sort(), [['Gasto', 'Otros', 12.5], ['Ingreso', 'Sueldo', 2650]].sort((a, b) => a[0] < b[0] ? -1 : 1));
  // Abrir en otro teléfono trae lo mismo desde la hoja.
  const B = await open({ reply: sh.reply });
  await connect(B.page);
  await B.page.waitForFunction(() => st.mov.length === 2, null, { timeout: 10000 });
  await B.page.click('.tabs button[data-v="home"]');
  assert.match(await B.page.textContent('.hero .big'), /2,737\.50/);
  assert.deepStrictEqual(errors, []);
  await B.ctx.close(); await ctx.close();
});

test('si el script de la hoja aún no está actualizado, sigue funcionando como antes', async () => {
  const sh = sheetStore();
  const { ctx, page, errors, posts } = await open({ init: GS_INIT('l4'), reply: sh.reply, oldScript: true, keepAvisos: true });
  await dismissAvisos(page);
  await registrar(page);
  assert.ok(posts.some(p => p.action === 'load' && p._via === 'post'), 'vuelve a leer por POST');
  assert.strictEqual(sh.db.rows.length, 2);
  assert.strictEqual(await page.locator('#gsbar.bad').count(), 0);
  await ctx.close();
});

test('encabezado compacto: campana y calendario más pequeños e indicador de sincronización bajo la fecha', async () => {
  const sh = sheetStore();
  const { ctx, page, errors } = await open({ init: GS_INIT('h1'), reply: sh.reply, keepAvisos: true, device: 'iPhone 13' });
  await dismissAvisos(page);
  await page.waitForFunction(() => gs.status === 'ok' && !gs.busy);
  assert.match(await page.textContent('#gssm'), /Hoja al día · \d/);
  const [a, b] = await Promise.all(['.tbtn [data-a="av"]', '.tbtn [data-a="cal"]'].map(s => page.locator(s).boundingBox()));
  assert.ok(b.x > a.x && Math.abs(a.y - b.y) < 2, 'campana, calendario y ajustes en una sola fila');
  assert.ok(a.height <= 44, 'botones compactos (máx. 44 px, tamaño táctil)');
  const top = await page.locator('.top').boundingBox();
  assert.ok(top.height < 100, 'encabezado bajo: ' + top.height);
  await page.evaluate(() => { gs.status = 'err'; gs.err = 'net'; gsPaint(); });
  assert.match(await page.textContent('#gssm'), /Sin sincronizar/);
  assert.deepStrictEqual(errors, []);
  await ctx.close();
});

// ---- Movimientos detectados por reconocer (correos del banco / Telegram). Datos de prueba. ----
const HOYS = (() => { const d = new Date(); return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0'); })();
const PEND = [
  { id: 'c-1', o: 'Débito BCP', t: 'G', m: 10, mo: 'PEN', d: HOYS, h: '14:27', x: 'Okt Betano PE', c: '', p: false },
  { id: 'c-2', o: 'Plin', t: 'G', m: 5.74, mo: 'PEN', d: HOYS, h: '09:05', x: 'Ana L Prueba T', c: '', p: true },
  { id: 't-3', o: 'Telegram · Yape', t: 'I', m: 50, mo: 'PEN', d: HOYS, h: '13:20', x: 'Juan Prueba', c: 'Otros ingresos', p: false }
];
function sheetConPend(pend) {
  const sh = sheetStore(), r0 = sh.reply;
  sh.pend = pend.slice();
  sh.reply = b => { const r = r0(b); if (b.action === 'load' && r.ok) r.pend = sh.pend; return r; };
  return sh;
}
// Lo detectado va en su propia cajita "Por reconocer", aparte de los avisos de la campana.
async function abrirGruposPq(page) {
  for (let i = 0; i < 5 && !(await page.locator('.sh.rqs').count()); i++) {
    if (await page.locator('.sh.avs').count()) {
      for (const g of await page.locator('.sh.avs .avg:not(.open) > .avgh').all()) await g.click();
      await page.click('.sh.avs .pri');
    } else await page.waitForTimeout(200);
  }
  await page.waitForSelector('.sh.rqs .av.pq');
}
async function abrirConPend(key, pend = PEND, extra) {
  const sh = sheetConPend(pend);
  sh.db.ts = 1; sh.db.state = JSON.stringify({ cfg: { s0: 100, ok: true }, mov: [], ts: 1 });
  const o = await open({ init: GS_INIT(key, extra), reply: sh.reply, keepAvisos: true });
  // Si al abrir había avisos, la hoja se carga al tocar "Entendido"; lo detectado vuelve a abrir la campana.
  if (!(await o.page.evaluate(() => pq.length))) await dismissAvisos(o.page);
  await o.page.waitForFunction(() => pq.length > 0 && gs.status === 'ok' && !gs.busy, null, { timeout: 10000 });
  await abrirGruposPq(o.page);
  return Object.assign(o, { sh });
}

test('por reconocer: va en su propia cajita (no en la campana) con el ingreso registrado y las salidas; Inicio no', async () => {
  const { ctx, page, errors } = await abrirConPend('pq1');
  const txt = await page.textContent('.sh.rqs');
  assert.match(txt, /^Por reconocer/);
  assert.match(txt, /Registré un ingreso · Juan Prueba[\s\S]*S\/\s*50\.00 · Telegram · Yape · hoy 1:20 p\. m\.[\s\S]*Categoría: Otros ingresos · Ya cuenta en tu saldo[\s\S]*De acuerdo[\s\S]*Editar/);
  assert.match(txt, /Tienes 2 salidas por reconocer/); assert.doesNotMatch(txt, /Las detecté en tus correos/);
  const items = await page.locator('.sh .av.pq:not(.ing)').allTextContents();
  assert.match(items[0], /Salida · Débito BCP · Okt Betano PE[\s\S]*S\/\s*10\.00 · hoy 2:27 p\. m\.[\s\S]*Categoría sugerida: Ocio[\s\S]*Reconocer[\s\S]*Editar[\s\S]*Descartar/);
  // Los tres botones de una salida van en una sola fila, también en pantallas de 320 px.
  for (const w of [320, 390]) {
    await page.setViewportSize({ width: w, height: 800 });
    const tops = await page.locator('.sh .av.pq:not(.ing)').first().locator('.pqb .pill').evaluateAll(b => b.map(x => Math.round(x.getBoundingClientRect().top)));
    assert.strictEqual(tops.length, 3);
    assert.ok(tops.every(t => t === tops[0]), 'una sola fila a ' + w + ' px: ' + tops);
    const sobra = await page.locator('.sh .av.pq:not(.ing)').first().evaluate(el => el.scrollWidth - el.clientWidth);
    assert.ok(sobra <= 0, 'sin desbordar a ' + w + ' px');
  }
  assert.match(items[1], /Pase entre tus cuentas · Ana L Prueba T[\s\S]*no se cuenta como gasto[\s\S]*Ok[\s\S]*Sí es un gasto/);
  assert.strictEqual(await page.textContent('.tbtn [data-a="av"] i'), '3', 'la campana cuenta lo que falta reconocer (sin pagos vencidos)');
  await page.click('.sh.rqs .pri[data-a="rqx"]');
  assert.strictEqual(await page.locator('.sh').count(), 0);
  // La campana ya no lista lo detectado: solo ofrece abrir la cajita.
  await page.click('.tbtn [data-a="av"]');
  assert.strictEqual(await page.locator('.sh.avs .av.pq').count(), 0);
  // Abierta a mano: "Entendido" solo cierra, no abre la cajita.
  await page.click('.sh.avs .pri');
  assert.strictEqual(await page.locator('.sh').count(), 0, 'Entendido de la campana manual no abre Por reconocer');
  await page.click('.tbtn [data-a="av"]');
  await page.click('.sh.avs .rqgo');
  assert.strictEqual(await page.locator('.sh.rqs .av.pq').count(), 3);
  await page.click('.sh.rqs .pri[data-a="rqx"]');
  assert.match(await page.textContent('.hero .big'), /S\/\s*150\.00/, 'el ingreso ya cuenta (100 + 50); las salidas no');
  assert.strictEqual(await page.locator('.card.pqc, #app .pqh').count(), 0, 'Inicio no muestra la lista');
  const m = await page.evaluate(() => st.mov.find(v => v.src === 't-3'));
  assert.deepStrictEqual([m.t, m.c, m.m, m.s, m.auto], ['I', 'Otros ingresos', 50, 'R', 1]);
  assert.deepStrictEqual(errors, []);
  await ctx.close();
});

test('por reconocer: "De acuerdo" quita el aviso del ingreso y Editar lo corrige', async () => {
  const { ctx, page, errors } = await abrirConPend('pq5');
  await page.click('.sh [data-a="ingok"][data-v="t-3"]');
  assert.doesNotMatch(await page.textContent('.sh'), /Registré un ingreso/);
  assert.strictEqual(await page.evaluate(() => st.mov.filter(v => v.src === 't-3').length), 1, 'el ingreso se queda');
  await page.evaluate(() => { st.ack = st.ack.filter(x => x !== 't-3'); render(); });
  await page.click('.sh [data-a="inged"]');
  await page.fill('#emm', '55');
  await page.click('.sh .pri[data-a="msave"]');
  const m = await page.evaluate(() => st.mov.find(v => v.src === 't-3'));
  assert.strictEqual(m.m, 55);
  assert.ok(await page.evaluate(() => st.ack.includes('t-3')), 'al guardar, el aviso se va');
  assert.deepStrictEqual(errors, []);
  await ctx.close();
});

test('por reconocer: Reconocer registra el gasto real, lo marca y no vuelve a aparecer', async () => {
  const { ctx, page, errors, sh } = await abrirConPend('pq2');
  await page.click('.sh [data-a="pqok"][data-v="c-1"]');
  const m = await page.evaluate(() => st.mov.find(v => v.src === 'c-1'));
  assert.deepStrictEqual([m.t, m.c, m.m, m.s, m.d, m.x], ['G', 'Ocio', 10, 'R', HOYS, 'Okt Betano PE']);
  assert.match(await page.textContent('#tip'), /Reconocido: Okt Betano PE/);
  await page.click('.sh [data-a="ingok"][data-v="t-3"]');
  await page.click('.sh [data-a="pqno"][data-v="c-2"]'); // pase propio: "Ok" sin confirmar
  assert.strictEqual(await page.locator('.sh .av.pq').count(), 0);
  assert.strictEqual(await page.locator('.sh.rqs').count(), 0, 'la cajita se cierra sola cuando no queda nada');
  assert.strictEqual(await page.locator('.tbtn [data-a="av"] i').count(), 0, 'la campana queda en 0');
  assert.match(await page.textContent('.hero .big'), /S\/\s*140\.00/, '100 − 10 + 50 (el ingreso entró solo)');
  await page.waitForFunction(() => gs.status === 'ok' && !gs.busy && !gs.dirty, null, { timeout: 15000 });
  const guardado = JSON.parse(sh.db.state);
  assert.deepStrictEqual(guardado.ack.sort(), ['c-1', 'c-2', 't-3'], 'la hoja recibe lo reconocido');
  assert.ok(sh.db.rows.some(r => r[3] === 'Ocio' && r[5] === 10 && r[6] === 'Real'));
  // Aunque la hoja vuelva a mandar la misma lista, ya no aparece.
  await page.evaluate(() => gsRun());
  await page.waitForFunction(() => gs.status === 'ok' && !gs.busy);
  assert.strictEqual(await page.evaluate(() => pqList().length), 0);
  assert.strictEqual(await page.locator('.card.pqc').count(), 0);
  assert.deepStrictEqual(errors, []);
  await ctx.close();
});

test('por reconocer: descartar pide confirmación y Editar abre el formulario lleno', async () => {
  const { ctx, page, errors } = await abrirConPend('pq3');
  await page.click('.sh [data-a="pqno"][data-v="c-1"]');
  assert.match(await page.textContent('.sh [data-a="pqno"][data-v="c-1"]'), /¿Seguro\?/);
  await page.click('.sh [data-a="pqno"][data-v="c-1"]');
  assert.strictEqual(await page.evaluate(() => st.mov.filter(v => v.src === 'c-1').length), 0, 'descartar no registra nada');
  assert.ok(await page.evaluate(() => st.ack.includes('c-1')));
  await page.click('.sh [data-a="pqed"][data-v="c-2"]');
  assert.match(await page.textContent('.sh h3'), /Revisa y reconoce/);
  assert.strictEqual(await page.inputValue('#fm'), '5.74');
  assert.strictEqual(await page.inputValue('#fx'), 'Ana L Prueba T');
  assert.strictEqual(await page.locator('.sh .seg button[data-v="G"].on').count(), 1);
  await page.fill('#fm', '6');
  await page.click('.sh .chip[data-v="Ocio"]');
  await page.click('.sh .pri[data-a="save"]');
  const m = await page.evaluate(() => st.mov.find(v => v.src === 'c-2'));
  assert.deepStrictEqual([m.t, m.c, m.m, m.s], ['G', 'Ocio', 6, 'R']);
  assert.ok(await page.evaluate(() => st.ack.includes('c-2')));
  assert.deepStrictEqual(errors, []);
  await ctx.close();
});

test('por reconocer: usa la categoría que ya usaste para ese comercio y convierte dólares', async () => {
  const extra = `localStorage.setItem('cf_app_v1', JSON.stringify({ cfg: { s0: 500, ok: true, fx: { r: 3.5, d: '2026-12-06' } }, mov: [{ id: 5, t: 'G', c: 'Transporte', d: '2026-12-01', m: 7, s: 'R', x: 'Uber viaje', n: 'Uber viaje' }], ts: 1 }));`;
  const pend = [{ id: 'c-9', o: 'Transferencia Interbank', t: 'G', m: 85, mo: 'USD', d: HOYS, h: '19:20', x: 'Proveedor Prueba', c: '', p: false },
    { id: 'c-8', o: 'Yape', t: 'G', m: 12, mo: 'PEN', d: HOYS, h: '08:00', x: 'UBER TRIP', c: '', p: false }];
  const sh = sheetConPend(pend);
  sh.db.ts = 1; sh.db.state = JSON.stringify({ cfg: { s0: 500, ok: true, fx: { r: 3.5, d: '2026-12-06' } }, mov: [{ id: 5, t: 'G', c: 'Transporte', d: '2026-12-01', m: 7, s: 'R', x: 'Uber viaje', n: 'Uber viaje' }], ts: 1 });
  const { ctx, page, errors } = await open({ init: GS_INIT('pq4', extra), reply: sh.reply, keepAvisos: true });
  await dismissAvisos(page);
  await abrirGruposPq(page);
  const t = await page.locator('.sh .av.pq').allTextContents();
  assert.match(t[0], /US\$ 85\.00 \(≈ S\/\s*297\.50\)/);
  assert.match(t[1], /UBER TRIP[\s\S]*Categoría sugerida: Transporte/);
  await page.click('.sh [data-a="pqok"][data-v="c-9"]');
  const m = await page.evaluate(() => st.mov.find(v => v.src === 'c-9'));
  assert.deepStrictEqual([m.m, m.x], [297.5, 'Proveedor Prueba (US$ 85.00)']);
  assert.deepStrictEqual(errors, []);
  await ctx.close();
});

// ---- Versión nueva (diseño de Dev/QA) en producción ----
test('producción: sin hoja ni bot simulados, mismas claves de siempre y service worker', async () => {
  const fs = require('fs'), path = require('path');
  const html = fs.readFileSync(path.join(__dirname, '..', 'index.html'), 'utf8');
  for (const s of ['dv4_', 'qa4_', 'QA.sheet', 'id="qa"', 'id="bot"']) assert.ok(!html.includes(s), 'no debe quedar: ' + s);
  assert.ok(html.includes("navigator.serviceWorker.register('sw.js')"));
  assert.ok(html.includes('rel="manifest"'));
  const { ctx, page, errors } = await open();
  await page.click('.tabs button[data-v="mant"]');
  const txt = await page.textContent('#app');
  assert.doesNotMatch(txt, /Atajo del iPhone|Abrir el bot/);
  assert.match(txt, /Tus cuentas/);
  assert.deepStrictEqual(errors, []);
  await ctx.close();
});

test('producción: tus datos de antes se leen igual y todo el saldo arranca en Bancos', async () => {
  const extra = `localStorage.setItem('cf_app_v1', JSON.stringify({ cfg: { s0: 300, ok: true }, mov: [{ id: 1, t: 'I', c: 'Sueldo', x: 'Sueldo', d: '2026-12-01', m: 1000, s: 'R' }, { id: 2, t: 'G', c: 'Servicios', x: 'Luz', d: '2026-12-02', m: 100, s: 'R' }], ts: 1 }));`;
  const { ctx, page, errors } = await open({ init: extra });
  assert.match(await page.textContent('.hero .big'), /S\/\s*1,200\.00/);
  assert.deepStrictEqual(await page.evaluate(() => [saldoCta('Bancos'), saldoCta('Efectivo')]), [1200, 0]);
  assert.deepStrictEqual(errors, []);
  await ctx.close();
});

test('producción: un pase entre cuentas no cambia el saldo total y llega a la hoja como "Entre cuentas"', async () => {
  const sh = sheetStore();
  const { ctx, page, errors } = await open({ init: GS_INIT('pc1'), reply: sh.reply, keepAvisos: true });
  await dismissAvisos(page);
  await page.evaluate(() => { st.cfg.s0 = 500; st.cfg.acs = { Bancos: 500, Efectivo: 0 }; st.cfg.ok = true;
    st.mov.push({ id: 77, t: 'T', c: 'Pase', x: 'Retiro cajero', n: 'Retiro cajero', d: todayS(), m: 200, s: 'R', ac: 'Bancos', ac2: 'Efectivo' }); save(); render(); gsRun(); });
  await page.waitForFunction(() => gs.status === 'ok' && !gs.busy && !gs.dirty, null, { timeout: 15000 });
  assert.match(await page.textContent('.hero .big'), /S\/\s*500\.00/);
  assert.deepStrictEqual(await page.evaluate(() => [saldoCta('Bancos'), saldoCta('Efectivo')]), [300, 200]);
  assert.ok(sh.db.rows.some(r => r[2] === 'Entre cuentas' && r[5] === 200), 'fila Entre cuentas en la hoja');
  assert.deepStrictEqual(errors, []);
  await ctx.close();
});

// ---- Lo detectado que coincide (monto exacto) con un pago o cobro planificado ----
async function abrirConPlan(key, pend, mov) {
  const sh = sheetConPend(pend);
  const est = JSON.stringify({ cfg: { s0: 100, ok: true }, mov, ts: 1 });
  sh.db.ts = 1; sh.db.state = est;
  const o = await open({ init: GS_INIT(key, `localStorage.setItem('cf_app_v1', ${JSON.stringify(est)});`), reply: sh.reply, keepAvisos: true });
  if (!(await o.page.evaluate(() => pq.length))) await dismissAvisos(o.page);
  await o.page.waitForFunction(() => pq.length > 0 && gs.status === 'ok' && !gs.busy, null, { timeout: 10000 });
  await abrirGruposPq(o.page);
  return Object.assign(o, { sh });
}
// Fechas dentro del mes actual: la coincidencia solo ofrece este mes y lo vencido.
const YM = HOYS.slice(0, 7), DMY = d => d.slice(8) + '\/' + d.slice(5, 7) + '\/' + d.slice(0, 4);
const PLANES = [
  { id: 801, t: 'G', c: 'Servicios', d: YM + '-15', m: 10, s: 'P', x: 'Cuota Celular', n: 'Cuota Celular' },
  { id: 802, t: 'G', c: 'Deudas', d: '2026-11-15', m: 12, s: 'P', x: 'Otra cuota', n: 'Otra cuota' },
  { id: 803, t: 'I', c: 'Freelance', d: YM + '-28', m: 50, s: 'P', x: 'Pago web Juan', n: 'Pago web Juan' }
];

test('coincidencia: la campana pregunta si la salida es el pago planificado y "Sí" lo marca pagado', async () => {
  const { ctx, page, errors, sh } = await abrirConPlan('mt1', [PEND[0]], PLANES.map(x => Object.assign({}, x)));
  const it = await page.textContent('.sh .av.pq');
  assert.match(it, new RegExp(String.raw`Salida · Débito BCP · Okt Betano PE[\s\S]*El monto que salió es igual a un gasto que tenías planificado\. ¿Es el mismo\?[\s\S]*Cuota Celular[\s\S]*Vence el @F[\s\S]*Sí, es ese pago[\s\S]*Es otro gasto[\s\S]*Editar[\s\S]*Descartar`.replace('@F', DMY(YM + '-15'))));
  assert.doesNotMatch(it, /Otra cuota/, 'solo con el monto exacto');
  for (const w of [320, 390]) {
    await page.setViewportSize({ width: w, height: 800 });
    const sobra = await page.locator('.sh .av.pq').first().evaluate(el => el.scrollWidth - el.clientWidth);
    assert.ok(sobra <= 0, 'sin desbordar a ' + w + ' px');
    const tops = await page.locator('.sh .av.pq .pqb .pill').evaluateAll(b => b.map(x => Math.round(x.getBoundingClientRect().top)));
    assert.ok(tops.every(t => t === tops[0]), 'botones en una fila a ' + w + ' px');
  }
  await page.click('.sh [data-a="pqmt"][data-v="c-1|801"]');
  const v = await page.evaluate(() => st.mov.find(x => x.id === 801));
  assert.deepStrictEqual([v.s, v.d, v.src, v.m], ['R', HOYS, 'c-1', 10]);
  assert.strictEqual(await page.evaluate(() => st.mov.length), 3, 'no crea un gasto nuevo');
  assert.match(await page.textContent('#tip'), /Pago registrado: Cuota Celular/);
  assert.strictEqual(await page.evaluate(() => pqList().length), 0);
  await page.waitForFunction(() => gs.status === 'ok' && !gs.busy && !gs.dirty, null, { timeout: 15000 });
  const g = JSON.parse(sh.db.state);
  assert.ok(g.ack.includes('c-1'));
  assert.strictEqual(g.mov.find(x => x.id === 801).src, 'c-1', 'la hoja recibe el pago con su origen (así el bot sabe que lo confirmaste en la app)');
  assert.deepStrictEqual(errors, []);
  await ctx.close();
});

test('coincidencia: "Es otro gasto" lo registra aparte y el pago planificado sigue pendiente', async () => {
  const { ctx, page, errors } = await abrirConPlan('mt2', [PEND[0]], PLANES.map(x => Object.assign({}, x)));
  await page.click('.sh [data-a="pqok"][data-v="c-1"]');
  assert.strictEqual(await page.evaluate(() => st.mov.find(x => x.id === 801).s), 'P');
  assert.strictEqual(await page.evaluate(() => st.mov.filter(x => x.src === 'c-1' && x.id !== 801).length), 1);
  assert.deepStrictEqual(errors, []);
  await ctx.close();
});

test('coincidencia: un ingreso con el monto de un cobro planificado espera confirmación (no entra solo)', async () => {
  const { ctx, page, errors } = await abrirConPlan('mt3', [PEND[2]], PLANES.map(x => Object.assign({}, x)));
  assert.strictEqual(await page.evaluate(() => st.mov.filter(x => x.src === 't-3').length), 0, 'no se registró solo');
  const it = await page.textContent('.sh .av.pq');
  assert.match(it, new RegExp(String.raw`Ingreso · Telegram · Yape · Juan Prueba[\s\S]*Encontré este ingreso que coincide con un cobro que tenías planificado\. ¿Es el mismo\?[\s\S]*Pago web Juan[\s\S]*Para el @F[\s\S]*Sí, es ese cobro[\s\S]*No, es otro ingreso`.replace('@F', DMY(YM + '-28'))));
  await page.click('.sh [data-a="pqmt"][data-v="t-3|803"]');
  const v = await page.evaluate(() => st.mov.find(x => x.id === 803));
  assert.deepStrictEqual([v.s, v.d, v.src], ['R', HOYS, 't-3']);
  assert.match(await page.textContent('#tip'), /Cobro registrado: Pago web Juan/);
  assert.deepStrictEqual(errors, []);
  await ctx.close();
});

test('coincidencia: "No, es otro ingreso" lo registra como ingreso nuevo; si ya dijiste No en Telegram, entra solo', async () => {
  const { ctx, page, errors } = await abrirConPlan('mt4', [PEND[2]], PLANES.map(x => Object.assign({}, x)));
  await page.click('.sh [data-a="pqin"][data-v="t-3"]');
  const m = await page.evaluate(() => st.mov.find(x => x.src === 't-3'));
  assert.deepStrictEqual([m.t, m.m, m.s, m.auto], ['I', 50, 'R', 1]);
  assert.strictEqual(await page.evaluate(() => st.mov.find(x => x.id === 803).s), 'P');
  await ctx.close();
  const b = await abrirConPlan('mt5', [Object.assign({}, PEND[2], { id: 't-4', nm: 1 }), PEND[0]], PLANES.map(x => Object.assign({}, x)));
  assert.strictEqual(await b.page.evaluate(() => st.mov.filter(x => x.src === 't-4').length), 1, 'con nm entra directo');
  assert.deepStrictEqual(errors.concat(b.errors), []);
  await b.ctx.close();
});

test('la campana cuenta solo los pagos ya vencidos y lo que falta reconocer', async () => {
  const d = k => { const x = new Date(); x.setDate(x.getDate() + k); return x.getFullYear() + '-' + String(x.getMonth() + 1).padStart(2, '0') + '-' + String(x.getDate()).padStart(2, '0'); };
  const mov = [
    { id: 1, t: 'G', c: 'Deudas', d: d(-3), m: 50, s: 'P', x: 'Cuota vencida' },
    { id: 2, t: 'G', c: 'Servicios', d: d(-1), m: 30, s: 'P', x: 'Luz vencida' },
    { id: 3, t: 'G', c: 'Deudas', d: d(0), m: 40, s: 'P', x: 'Vence hoy' },
    { id: 4, t: 'G', c: 'Deudas', d: d(5), m: 40, s: 'P', x: 'Futura' },
    { id: 5, t: 'G', c: 'Deudas', d: d(-2), m: 40, s: 'R', x: 'Ya pagada' },
    { id: 7, t: 'G', c: 'Alimentación', d: d(-2), m: 25, s: 'P', x: 'Mercado planeado' },
    { id: 6, t: 'I', c: 'Otros ingresos', d: d(-2), m: 90, s: 'P', x: 'Cobro atrasado' }];
  const { ctx, page, errors } = await abrirConPlan('bell1', [PEND[0]], mov);
  assert.strictEqual(await page.textContent('.tbtn [data-a="av"] i'), '3', '2 pagos vencidos + 1 salida por reconocer');
  await page.click('.sh.rqs [data-a="pqok"]');
  assert.strictEqual(await page.textContent('.tbtn [data-a="av"] i'), '2');
  assert.deepStrictEqual(errors, []);
  await ctx.close();
});

test('al cerrar la campana, la sincronización termina y solo se abre la cajita "Por reconocer" (los avisos no vuelven)', async () => {
  const sh = sheetConPend(PEND.slice(0, 2));
  const ay = new Date(Date.now() - 864e5), D = ay.getFullYear() + '-' + String(ay.getMonth() + 1).padStart(2, '0') + '-' + String(ay.getDate()).padStart(2, '0');
  const est = JSON.stringify({ cfg: { s0: 100, ok: true }, mov: [{ id: 1, t: 'G', c: 'Servicios', d: D, m: 30, s: 'P', x: 'Luz' }], ts: 1 });
  sh.db.ts = 1; sh.db.state = est;
  const { ctx, page, errors } = await open({ init: GS_INIT('rq1', `localStorage.setItem('cf_app_v1', ${JSON.stringify(est)});`), reply: sh.reply, keepAvisos: true });
  await page.waitForSelector('.sh.avs');
  assert.strictEqual(await page.locator('.sh.avs .av.pq').count(), 0, 'la campana no lista lo detectado');
  await cerrarAvisos(page);
  await page.waitForFunction(() => gs.status === 'ok' && !gs.busy, null, { timeout: 10000 });
  await page.waitForSelector('.sh.rqs .av.pq');
  assert.strictEqual(await page.locator('.sh.avs').count(), 0, 'los avisos no vuelven a aparecer');
  assert.strictEqual(await page.locator('.sh.rqs .av.pq').count(), 2);
  await page.click('.sh.rqs .pri[data-a="rqx"]');
  assert.strictEqual(await page.locator('.sh').count(), 0);
  assert.deepStrictEqual(errors, []);
  await ctx.close();
});

test('campana abierta a mano: "Entendido" sale activo sin abrir cada categoría (solo al entrar se pide)', async () => {
  const ay = new Date(Date.now() - 864e5), D = ay.getFullYear() + '-' + String(ay.getMonth() + 1).padStart(2, '0') + '-' + String(ay.getDate()).padStart(2, '0');
  const sh = sheetConPend([]);
  const est = JSON.stringify({ cfg: { s0: 100, ok: true }, mov: [{ id: 1, t: 'G', c: 'Servicios', d: D, m: 30, s: 'P', x: 'Luz' }], ts: 1 });
  sh.db.ts = 1; sh.db.state = est;
  const { ctx, page, errors } = await open({ init: GS_INIT('av1', `localStorage.setItem('cf_app_v1', ${JSON.stringify(est)});`), reply: sh.reply, keepAvisos: true });
  await page.waitForSelector('.sh.avs');
  assert.ok(await page.locator('.sh.avs .pri').isDisabled(), 'al entrar hay que abrir cada categoría');
  await cerrarAvisos(page);
  await page.waitForFunction(() => gs.status === 'ok' && !gs.busy, null, { timeout: 10000 });
  await page.click('.tbtn [data-a="av"]');
  assert.ok(await page.locator('.sh.avs .pri').isEnabled(), 'abierta a mano: Entendido activo');
  await page.click('.sh.avs .pri');
  assert.strictEqual(await page.locator('.sh').count(), 0);
  assert.deepStrictEqual(errors, []);
  await ctx.close();
});

test('recibo de Claro: entra solo como planeado y, al salir el monto exacto, se marca pagado sin preguntar', async () => {
  const d = k => { const x = new Date(); x.setDate(x.getDate() + k); return x.getFullYear() + '-' + String(x.getMonth() + 1).padStart(2, '0') + '-' + String(x.getDate()).padStart(2, '0'); };
  const sh = sheetConPend([{ id: 'r-1', o: 'Recibo Claro', t: 'G', m: 66.04, mo: 'PEN', d: d(4), h: '', x: 'Línea 071', c: 'Servicios', p: false }]);
  const est = JSON.stringify({ cfg: { s0: 500, ok: true }, mov: [], ts: 1 });
  sh.db.ts = 1; sh.db.state = est;
  const { ctx, page, errors } = await open({ init: GS_INIT('rc1', `localStorage.setItem('cf_app_v1', ${JSON.stringify(est)});`), reply: sh.reply, keepAvisos: true });
  await page.waitForFunction(() => st.mov.some(v => v.src === 'r-1'), null, { timeout: 10000 });
  const r = await page.evaluate(() => st.mov.find(v => v.src === 'r-1'));
  assert.deepStrictEqual([r.t, r.c, r.x, r.m, r.s], ['G', 'Servicios', 'Línea 071', 66.04, 'P'], 'planeado, aún no cuenta');
  assert.strictEqual(await page.evaluate(() => pqList().length), 0, 'el recibo no queda por reconocer');
  sh.pend.push({ id: 'c-50', o: 'Débito BCP', t: 'G', m: 66.04, mo: 'PEN', d: d(0), h: '10:00', x: 'PAGO CLARO', c: '', p: false });
  await page.evaluate(() => gsRun());
  await page.waitForFunction(() => st.mov.find(v => v.src === 'r-1' || (v.x === 'Línea 071' && v.s === 'R')) && st.mov.find(v => v.x === 'Línea 071').s === 'R', null, { timeout: 10000 });
  assert.strictEqual(await page.evaluate(() => st.mov.filter(v => v.x === 'Línea 071').length), 1, 'no se duplica');
  assert.strictEqual(await page.evaluate(() => saldoCta('Bancos')), 433.96, '500 − 66.04');
  assert.deepStrictEqual(errors, []);
  await ctx.close();
});

test('ninguna cuenta queda en negativo: un gasto mayor al saldo no se guarda y avisa', async () => {
  const { ctx, page, errors } = await open();
  await fondear(page, 50);
  await page.click('.tabs .plus'); await page.fill('#fm', '80'); await page.fill('#fx', 'Muy caro');
  await page.click('.sh .pri[data-a="save"]');
  assert.match(await page.textContent('body'), /No alcanza: Bancos quedaría en -S\/\s*30\.00/);
  assert.strictEqual(await page.evaluate(() => st.mov.filter(v => v.x === 'Muy caro').length), 0);
  assert.strictEqual(await page.evaluate(() => saldoCta('Bancos')), 50);
  assert.deepStrictEqual(errors, []);
  await ctx.close();
});

test('deudas sin persona: una sola ventana "¿A quién le pagas estas deudas?"; vacío = suelta', async () => {
  const est = JSON.stringify({ cfg: { s0: 500, ok: true }, mov: [
    { id: 1, g: 1, n: 'Tarjeta', t: 'G', c: 'Deudas', x: 'Tarjeta · cuota 1/2', d: '2099-01-10', m: 100, s: 'P' },
    { id: 2, g: 1, n: 'Tarjeta', t: 'G', c: 'Deudas', x: 'Tarjeta · cuota 2/2', d: '2099-02-10', m: 100, s: 'P' },
    { id: 3, n: 'Préstamo', t: 'G', c: 'Deudas', x: 'Préstamo', d: '2099-01-20', m: 300, s: 'P' }], ts: 1 });
  const { ctx, page, errors } = await open({ init: `localStorage.setItem('cf_app_v1', ${JSON.stringify(est)});`, keepAvisos: true });
  for (let i = 0; i < 5 && !(await page.locator('.sh.peqs').count()); i++) { if (await page.locator('.sh.avs').count()) await cerrarAvisos(page); else await page.waitForTimeout(200); }
  assert.match(await page.textContent('.sh.peqs h3'), /¿A quién le pagas estas deudas\?/);
  assert.strictEqual(await page.locator('.sh.peqs input[data-k]').count(), 2, 'las dos deudas en la misma ventana');
  await page.locator('.sh.peqs input[data-k]').first().fill('BCP');
  await page.click('.sh.peqs [data-a="peqok"]');
  assert.strictEqual(await page.locator('.sh').count(), 0);
  const r = await page.evaluate(() => st.mov.map(v => [v.id, v.pe || '', v.pe0 || 0]));
  assert.deepStrictEqual(r, [[1, 'BCP', 0], [2, 'BCP', 0], [3, '', 1]]);
  assert.deepStrictEqual(errors, []);
  await ctx.close();
});

test('deudas que parecen de la misma persona: un solo campo para todas; Pagos > Por persona las agrupa plegadas con barra', async () => {
  const YM0 = HOYS.slice(0, 7);
  const est = JSON.stringify({ cfg: { s0: 2000, ok: true }, mov: [
    { id: 1, n: 'Préstamo de mamá', t: 'G', c: 'Deudas', x: 'Préstamo de mamá', d: YM0 + '-10', m: 200, s: 'P' },
    { id: 2, g: 9, n: 'Celular de mamá', t: 'G', c: 'Deudas', x: 'Celular de mamá · cuota 1/2', d: YM0 + '-02', m: 150, s: 'R' },
    { id: 4, g: 9, n: 'Celular de mamá', t: 'G', c: 'Deudas', x: 'Celular de mamá · cuota 2/2', d: YM0 + '-12', m: 150, s: 'P' },
    { id: 3, n: 'Tarjeta', t: 'G', c: 'Deudas', x: 'Tarjeta', d: YM0 + '-20', m: 300, s: 'P' }], ts: 1 });
  const { ctx, page, errors } = await open({ init: `localStorage.setItem('cf_app_v1', ${JSON.stringify(est)});`, keepAvisos: true });
  for (let i = 0; i < 5 && !(await page.locator('.sh.peqs').count()); i++) { if (await page.locator('.sh.avs').count()) await cerrarAvisos(page); else await page.waitForTimeout(200); }
  assert.match(await page.textContent('.peqg'), /Estas 2 deudas parecen de la misma persona/);
  assert.strictEqual(await page.locator('.sh.peqs input[data-k]').count(), 2, 'un campo para las 2 de mamá y otro para Tarjeta');
  await page.fill('.peqg input', 'Mamá');
  await page.click('.sh.peqs [data-a="peqok"]');
  assert.deepStrictEqual(await page.evaluate(() => st.mov.map(v => v.pe || '')), ['Mamá', 'Mamá', 'Mamá', '']);
  await page.click('.tabs button[data-v="mov"]');
  assert.strictEqual(await page.locator('.m5g').count(), 0, 'Movimientos no agrupa por persona');
  await page.click('.tabs button[data-v="debt"]');
  await page.click('[data-a="pgt"][data-v="P"]');
  assert.strictEqual(await page.locator('.m5g').count(), 1);
  const t = await page.textContent('.m5g');
  assert.match(t, /Mamá/); assert.match(t, /Pagado S\/ 150\.00 de S\/ 500\.00 · Falta S\/ 350\.00/);
  assert.strictEqual(await page.locator('.m5g .m5i').count(), 0, 'plegado al inicio');
  await page.click('.m5gh');
  assert.strictEqual(await page.locator('.m5g .m5i').count(), 3);
  assert.deepStrictEqual(errors, []);
  await ctx.close();
});

test('"Son personas distintas" separa el grupo en un campo por deuda', async () => {
  const est = JSON.stringify({ cfg: { s0: 500, ok: true }, mov: [
    { id: 1, n: 'Préstamo Rosa', t: 'G', c: 'Deudas', x: 'Préstamo Rosa', d: '2099-01-10', m: 50, s: 'P' },
    { id: 2, n: 'Rosa pensión', t: 'G', c: 'Deudas', x: 'Rosa pensión', d: '2099-01-12', m: 60, s: 'P' }], ts: 1 });
  const { ctx, page, errors } = await open({ init: `localStorage.setItem('cf_app_v1', ${JSON.stringify(est)});`, keepAvisos: true });
  for (let i = 0; i < 5 && !(await page.locator('.sh.peqs').count()); i++) { if (await page.locator('.sh.avs').count()) await cerrarAvisos(page); else await page.waitForTimeout(200); }
  assert.strictEqual(await page.locator('.sh.peqs input[data-k]').count(), 1);
  await page.click('[data-a="peqsep"]');
  assert.strictEqual(await page.locator('.sh.peqs input[data-k]').count(), 2);
  assert.strictEqual(await page.locator('.peqg').count(), 0);
  assert.deepStrictEqual(errors, []);
  await ctx.close();
});

test('animaciones: el saldo cuenta hasta su nuevo valor y termina exacto; con «reducir movimiento» no se anima', async () => {
  const est = JSON.stringify({ cfg: { s0: 1000, ok: true }, mov: [{ id: 1, n: 'Luz', t: 'G', c: 'Servicios', x: 'Luz', d: HOYS, m: 100, s: 'P' }], ts: 1 });
  const { ctx, page, errors } = await open({ init: `localStorage.setItem('cf_app_v1', ${JSON.stringify(est)});`, motion: true });
  await page.evaluate(() => { ui.av = false; ui.rq = false; ui.peq = null; render() });
  await page.waitForTimeout(2200);
  assert.strictEqual(await page.textContent('.hero .big'), 'S/ 1,000.00');
  await page.evaluate(() => act('tog', '1'));
  await page.waitForTimeout(120);
  assert.ok(await page.locator('.hero .big.anx-dn').count(), 'el saldo se anima al bajar');
  await page.waitForTimeout(2000);
  assert.strictEqual(await page.textContent('.hero .big'), 'S/ 900.00');
  assert.deepStrictEqual(errors, []);
  await ctx.close();
  const b = await open({ init: `localStorage.setItem('cf_app_v1', ${JSON.stringify(est)});` });
  await b.page.evaluate(() => { ui.av = false; ui.rq = false; ui.peq = null; act('tog', '1') });
  assert.strictEqual(await b.page.locator('.anx-num').count(), 0);
  assert.strictEqual(await b.page.textContent('.hero .big'), 'S/ 900.00');
  await b.ctx.close();
});

test('Por persona: asignar deudas ya creadas a una persona (sin crear pagos nuevos)', async () => {
  const est = JSON.stringify({ cfg: { s0: 1000, ok: true }, mov: [
    { id: 1, g: 5, n: 'Celular', t: 'G', c: 'Deudas', x: 'Celular · cuota 1/2', d: '2099-01-10', m: 100, s: 'P', pe0: 1 },
    { id: 2, g: 5, n: 'Celular', t: 'G', c: 'Deudas', x: 'Celular · cuota 2/2', d: '2099-02-10', m: 100, s: 'P', pe0: 1 },
    { id: 3, n: 'Préstamo', t: 'G', c: 'Deudas', x: 'Préstamo', d: '2099-01-20', m: 300, s: 'P', pe0: 1 }], ts: 1 });
  const { ctx, page, errors } = await open({ init: `localStorage.setItem('cf_app_v1', ${JSON.stringify(est)});` });
  await page.evaluate(() => { ui.av = false; ui.rq = false; ui.peq = null; ui.tab = 'debt'; ui.pg = 'P'; render() });
  await page.click('[data-a="pasg"]');
  assert.strictEqual(await page.locator('.sh.pasgs input[data-k]').count(), 2);
  const n0 = await page.evaluate(() => st.mov.length);
  await page.click('.sh.pasgs [data-a="pasgok"]');
  assert.match(await page.textContent('#err'), /persona/);
  await page.fill('#pasgp', 'Mamá');
  await page.click('.sh.pasgs [data-a="pasgok"]');
  assert.match(await page.textContent('#err'), /al menos una deuda/);
  await page.locator('.pasgr:has-text("Celular") input').check();
  await page.click('.sh.pasgs [data-a="pasgok"]');
  assert.strictEqual(await page.locator('.sh').count(), 0);
  assert.deepStrictEqual(await page.evaluate(() => st.mov.map(v => v.pe || '')), ['Mamá', 'Mamá', '']);
  assert.strictEqual(await page.evaluate(() => st.mov.length), n0, 'no crea movimientos');
  assert.match(await page.textContent('.m5g'), /Mamá/);
  assert.deepStrictEqual(errors, []);
  await ctx.close();
});

test('registro inicial con Memo: sale con la app vacía, guarda cuentas, sueldo, pagos, ahorro, categorías, topes y color', async () => {
  const { ctx, page, errors } = await open({ reg: true });
  await page.waitForFunction(() => window.regMemo && regMemo.abierto());
  const go = () => page.click('#regm >> .go'), t = x => page.locator('#ph .bd button', { hasText: x }).first().click();
  const K = async x => { for (const c of x) await page.locator(`.kp [data-v="${c}"]`).click(); };
  await go(); await page.fill('#nom', 'Ana'); await go();
  assert.match(await page.locator('.co.on').innerText(), /Azul Memo/, 'el color de QA viene elegido');
  await t('Verde pino'); await go(); await t('BCP'); await go();
  await K('1000'); await go(); await K('50'); await go(); await go();
  await page.locator('#edad').fill('30'); await go(); await t('En planilla'); await t('Siempre lo mismo');
  await K('2500'); await go(); await t('28'); await go();
  await t('Luz'); await K('90'); await go(); await page.locator('.dy button').nth(9).click(); await go();
  await t('Préstamo'); await K('300'); await go(); await K('4'); await go(); await page.locator('.dy button').nth(19).click(); await go();
  await go(); await page.locator('#aho').fill('200'); await go();
  await t('Alimentación'); await go(); await page.locator('.cb input').first().fill('500'); await go();
  await go();
  await page.waitForFunction(() => !regMemo.abierto());
  const r = await page.evaluate(() => ({ cfg: st.cfg, mov: st.mov, goals: st.goals, cats: st.cats.G.map(c => c.n), ac: getComputedStyle(document.documentElement).getPropertyValue('--ac').trim() }));
  assert.deepStrictEqual(r.cfg.acs, { Bancos: 1000, Efectivo: 50 });
  assert.strictEqual(r.cfg.s0, 1050); assert.strictEqual(r.cfg.ok, true); assert.strictEqual(r.cfg.col, 'pino');
  assert.strictEqual(r.mov.filter(v => v.c === 'Sueldo').length, 12);
  assert.strictEqual(r.mov.filter(v => v.c === 'Servicios' && v.n === 'Luz').length, 12);
  assert.deepStrictEqual(r.mov.filter(v => v.c === 'Deudas').map(v => v.x), [1, 2, 3, 4].map(k => 'Préstamo · cuota ' + k + '/4'));
  assert.ok(r.mov.every(v => v.s === 'P'), 'todo queda planeado');
  assert.strictEqual(r.goals.length, 1); assert.strictEqual(r.mov.filter(v => v.c === 'Ahorro' && v.a === r.goals[0].id).length, 12);
  assert.ok(r.cats.includes('Alimentación') && !r.cats.includes('Ropa') && r.cats.includes('Deudas'));
  assert.deepStrictEqual(r.cfg.lim, { 'Alimentación': 500 });
  assert.strictEqual(r.ac, '#347a61', 'se aplica el color elegido');
  // En Ajustes se cambia el color
  await page.evaluate(() => { ui.av = false; ui.tab = 'mant'; render(); });
  await page.click('[data-a="apcol"][data-v="qa"]');
  assert.strictEqual(await page.evaluate(() => st.cfg.col), 'qa');
  assert.strictEqual(await page.evaluate(() => getComputedStyle(document.documentElement).getPropertyValue('--ac').trim()), '#2f54eb');
  assert.deepStrictEqual(errors, []);
  await ctx.close();
});

test('registro inicial: no sale si ya hay datos ni si la hoja no responde', async () => {
  const est = JSON.stringify({ cfg: { s0: 100, ok: true }, mov: [{ id: 1, t: 'G', c: 'Otros', x: 'x', d: '2099-01-01', m: 1, s: 'P' }], ts: 1 });
  let { ctx, page } = await open({ reg: true, init: `localStorage.setItem('cf_app_v1', ${JSON.stringify(est)});` });
  await page.waitForTimeout(1600);
  assert.strictEqual(await page.evaluate(() => regMemo.abierto()), false);
  await ctx.close();
  ({ ctx, page } = await open({ reg: true, reply: () => ({ ok: false, error: 'falla' }), init: `localStorage.setItem('cf_gs', JSON.stringify({on:true,url:'https://script.google.com/macros/s/X/exec',token:'t'}));` }));
  await page.waitForTimeout(2500);
  assert.strictEqual(await page.evaluate(() => regMemo.abierto()), false);
  await ctx.close();
});
