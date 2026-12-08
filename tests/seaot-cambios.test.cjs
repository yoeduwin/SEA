// SEAOT → «Cambios pendientes» contra el backend real (BACKEND_FIXES.gs en el simulador).
// Ejecutar: node --test tests/seaot-cambios.test.cjs
const { test, before, after } = require('node:test');
const assert = require('node:assert/strict');
const http = require('http'), fs = require('fs'), path = require('path');
const { chromium } = require('playwright');
const { crear } = require('./gas-simulador.cjs');

const raiz = path.join(__dirname, '..');
const PIDE = 'aclientes@ejecutivambiental.com';
const APRUEBA = 'operaciones@ejecutivambiental.com';

const STUB_AUTH = `window.SEAAuth = {
  init: function (cb) { setTimeout(function () { cb('tok', {}); }, 0); },
  logout: function () {}, getToken: function () { return 'tok'; }, isExpired: function () { return false; },
  wrapFetch: function (url, o) { o = o || {}; return fetch(url, Object.assign({ method: 'POST' }, o)); } };
function onGISLoaded() {}`;

let server, browser, base;
before(async () => {
  server = http.createServer((req, res) => {
    const p = path.join(raiz, decodeURIComponent(req.url.split('?')[0]));
    if (!p.startsWith(raiz) || !fs.existsSync(p) || fs.statSync(p).isDirectory()) { res.writeHead(404); return res.end(); }
    res.writeHead(200, { 'Content-Type': p.endsWith('.html') ? 'text/html; charset=utf-8' : 'application/octet-stream' });
    fs.createReadStream(p).pipe(res);
  });
  await new Promise(r => server.listen(0, '127.0.0.1', r));
  base = `http://127.0.0.1:${server.address().port}`;
  browser = await chromium.launch();
});
after(async () => { await browser?.close(); server?.close(); });

function backend() {
  const g = crear({ aliases: ['notificaciones@ejecutivambiental.com'] });
  g.run('registrarAuditoria_ = function () {};');
  const carpeta = g.suc.createFolder('01_Cliente');
  const perfil = carpeta._agregarPerfil('261101_Perfil_EMPRESA DEMO_Planta Norte', { D30: 'compras@cliente-demo.com' }, new Date('2026-11-01'));
  const huella = g.ctx.huellaFilaCliente_(g.sheets.CLIENTES_MAESTRO._data[1].map(v => String(v)));
  g.ctx.solicitarModificacionCliente_({ huella, motivo: 'El cliente lo pidió por correo.',
    cambios: { correo_informe: 'informes@cliente-demo.com', giro: 'Textil' } }, PIDE);
  return { g, carpeta, perfil };
}

async function abrir(g, usuario) {
  const page = await browser.newPage({ viewport: { width: 1300, height: 900 } });
  const dialogos = []; page.on('dialog', d => { dialogos.push(d.message()); d.accept(); });
  const errores = []; page.on('pageerror', e => errores.push(e.message));
  await page.route(/accounts\.google\.com|cdn\.jsdelivr\.net|cdnjs\.cloudflare\.com|fonts\./, r => r.fulfill({ contentType: 'application/javascript', body: '' }));
  await page.route(/\/auth\.js$/, r => r.fulfill({ contentType: 'application/javascript', body: STUB_AUTH }));
  await page.route(/script\.google\.com/, async r => {
    let d = {}; try { d = JSON.parse(r.request().postData() || '{}'); } catch (_) {}
    const f = {
      getCambiosPendientes: () => g.ctx.getCambiosPendientes_(),
      resolverCambioPendiente: () => g.ctx.resolverCambioPendiente_(d, usuario),
      resolverCambiosCliente: () => g.ctx.resolverCambiosCliente_(d, usuario)
    }[d.action];
    await r.fulfill({ contentType: 'application/json', body: JSON.stringify(f ? f() : { success: true, data: [] }) });
  });
  await page.goto(`${base}/SEAOT.html`);
  await page.evaluate(() => openCambiosModal());
  await page.waitForFunction(() => !/Cargando/.test(document.getElementById('cambiosResult').textContent));
  page.dialogos = dialogos; page.errores = errores;
  return page;
}

test('«Aprobar todos» aplica los cambios del cliente y deja un solo perfil nuevo', async () => {
  const { g, carpeta, perfil } = backend();
  const page = await abrir(g, APRUEBA);
  assert.match(await page.textContent('#cambiosResult'), /EMPRESA DEMO SA DE CV — Planta Norte: 2 cambios/);
  assert.match(await page.textContent('#cambiosResult'), /SEADB · El cliente lo pidió/);
  await page.click('#cambiosResult button:has-text("Aprobar todos")');
  await page.waitForFunction(() => /No hay cambios pendientes/.test(document.getElementById('cambiosResult').textContent));
  assert.match(await page.textContent('#cambiosResult'), /Se resolvieron 2 de 2 cambios.*Perfil de datos actualizado/);
  assert.equal(g.sheets.CLIENTES_MAESTRO._data[1][8], 'informes@cliente-demo.com');
  assert.equal(carpeta._files.length, 2);
  assert.match(perfil.getName(), /^\[OBSOLETO\]/);
  assert.deepEqual(page.errores, []);
  await page.close();
});

test('quien pidió el cambio no puede aprobarlo desde SEAOT', async () => {
  const { g, carpeta } = backend();
  const page = await abrir(g, PIDE);
  await page.click('#cambiosResult table button:has-text("Aprobar")');
  for (let i = 0; i < 50 && !page.dialogos.some(m => /tú solicitaste/.test(m)); i++) await page.waitForTimeout(100);
  assert.ok(page.dialogos.some(m => /tú solicitaste/.test(m)));
  assert.equal(g.sheets.CLIENTES_MAESTRO._data[1][8], 'compras@cliente-demo.com');
  assert.equal(carpeta._files.length, 1);
  await page.close();
});
