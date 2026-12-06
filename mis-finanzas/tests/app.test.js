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
  const ctx = await browser.newContext({ serviceWorkers: 'block', acceptDownloads: true, ...(opts.device ? devices[opts.device] : {}) });
  const page = await ctx.newPage();
  if (opts.clock) await page.clock.install();
  if (opts.init) await page.addInitScript(opts.init);
  const errors = [];
  page.on('pageerror', e => errors.push(e.message));
  page.on('console', m => { if (m.type() === 'error') errors.push(m.text()); });
  const posts = [];
  let reply = opts.reply || (() => ({ ok: true }));
  await page.route('https://script.google.com/**', async route => {
    const body = JSON.parse(route.request().postData() || '{}');
    posts.push(body);
    const r = reply(body);
    if (r === 'abort') return route.abort();
    await route.fulfill({ status: 200, contentType: 'application/json', body: JSON.stringify(r) });
  });
  page.setDefaultTimeout(8000);
  await page.goto(base);
  // Al abrir por primera vez la app muestra sus avisos (por ejemplo "Configura tu saldo inicial"): se cierran.
  const avx = page.locator('.sh .pri[data-a="avx"]');
  if (await avx.count()) await avx.click();
  return { ctx, page, errors, posts, setReply: f => { reply = f; } };
}

async function dismissAvisos(page) {
  const avx = page.locator('.sh .pri[data-a="avx"]');
  if (await avx.count()) await avx.click();
}
// Avanza el reloj simulado y deja que respondan las peticiones (que van en tiempo real).
async function tick(page, ms) {
  await page.clock.runFor(ms);
  await new Promise(r => setTimeout(r, 400));
}
async function addMovement(page, { tipo = 'G', monto, desc }) {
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
  await tick(page, 2000);
  assert.strictEqual(posts.length, 1, 'al abrir, si pasaron 15 min, sincroniza de inmediato');
  await tick(page, 10 * 60 * 1000);
  assert.strictEqual(posts.length, 1, 'antes de 15 min no repite');
  await tick(page, 6 * 60 * 1000);
  assert.strictEqual(posts.length, 2, 'a los 15 min sincroniza otra vez');
  await tick(page, 15 * 60 * 1000);
  assert.strictEqual(posts.length, 3);
  assert.ok(posts.every(p => p.action === 'sync' && p.token === 'k'));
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
  await ctx.close();
});

for (const device of ['iPhone SE', 'iPhone 13']) {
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
    await page.click('.sh .chip[data-v="Deudas"]'); await fits('deuda en cuotas');
    await page.fill('#fx', 'Celular'); await page.click('.sh .pri[data-a="save"]');
    await page.click('.tabs button[data-v="mov"]');
    await page.locator('[data-a="medit"]').first().click(); await fits('editar movimiento'); await close();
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
