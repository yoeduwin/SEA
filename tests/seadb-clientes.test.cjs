// Pestaña «Clientes» de SEADB contra el backend real (BACKEND_FIXES.gs en el simulador).
// Ejecutar: node --test tests/seadb-clientes.test.cjs
// La sesión de Google se reemplaza por un stub de auth.js; las llamadas al Apps Script
// se atienden con las funciones reales, como el usuario que la prueba elija.
const { test, before, after } = require('node:test');
const assert = require('node:assert/strict');
const http = require('http'), fs = require('fs'), path = require('path');
const { chromium } = require('playwright');
const { crear } = require('./gas-simulador.cjs');

const raiz = process.env.RAIZ || path.join(__dirname, '..');
const DIR = 'eduwin.ejecutiva@gmail.com';
const OPS = 'operaciones.ejecutivamx@gmail.com';
const OTRO = 'aclientes.ejecutiva@gmail.com';

const STUB_AUTH = `window.SEAAuth = {
  init: function (cb) { setTimeout(function () { cb('tok', {}); }, 0); },
  logout: function () {}, getToken: function () { return 'tok'; }, isExpired: function () { return false; },
  wrapFetch: function (url, o) {
    o = o || {};
    if ((o.method || 'GET').toUpperCase() === 'GET') {
      var u = new URL(url); var b = {}; u.searchParams.forEach(function (v, k) { b[k] = v; });
      return fetch(u.origin + u.pathname, { method: 'POST', body: JSON.stringify(b) });
    }
    return fetch(url, o);
  } };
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

// Backend simulado con 3 clientes: Planta Norte (OT abierta), Planta Sur y su duplicado.
function backend() {
  const g = crear();
  const fila = g.sheets.CLIENTES_MAESTRO._data[1];
  const sur = fila.slice(); sur[2] = 'Planta Sur'; sur[0] = '02/11/2026';
  const dup = sur.slice(); dup[0] = '03/11/2026'; dup[1] = 'Empresa Demo, S.A. de C.V.';
  g.sheets.CLIENTES_MAESTRO._data.push(sur, dup);
  return g;
}

async function abrir(g, estado) {
  const page = await browser.newPage({ viewport: { width: 1300, height: 900 } });
  page.on('dialog', d => d.accept());
  const errores = []; page.on('pageerror', e => errores.push(e.message));
  await page.route(/accounts\.google\.com|cdn\.jsdelivr\.net/, r => r.fulfill({ contentType: 'application/javascript', body: '' }));
  await page.route(/\/auth\.js$/, r => r.fulfill({ contentType: 'application/javascript', body: STUB_AUTH }));
  await page.route(/script\.google\.com/, async r => {
    const d = JSON.parse(r.request().postData() || '{}');
    const u = estado.usuario;
    const f = {
      listarClientesBajas: () => g.ctx.listarClientesBajas_(u),
      solicitarBajaCliente: () => g.ctx.solicitarBajaCliente_(d, u),
      solicitarReactivacionCliente: () => g.ctx.solicitarReactivacionCliente_(d, u),
      resolverBajaCliente: () => g.ctx.resolverBajaCliente_(d, u),
      obtenerFichaCliente: () => g.ctx.obtenerFichaCliente_(d),
      solicitarModificacionCliente: () => g.ctx.solicitarModificacionCliente_(d, u)
    }[d.action];
    const out = f ? f() : { success: true, data: [] };
    await r.fulfill({ contentType: 'application/json', body: JSON.stringify(out) });
  });
  await page.goto(`${base}/SEADB.html`);
  await page.click('.tab:has-text("Clientes")');
  await page.waitForFunction(() => document.querySelectorAll('#cli-tbody tr').length > 0);
  page.errores = errores;
  return page;
}
const filas = page => page.$$eval('#cli-tbody tr', t => t.map(tr => Array.from(tr.cells).map(c => c.innerText.trim())));
async function recargar(page) {
  await page.evaluate(() => cargarClientes());
  await page.waitForFunction(() => !/Cargando/.test(document.getElementById('cli-rol').textContent));
}

test('lista los clientes; el de OT abierta no se puede dar de baja', async () => {
  const g = backend(); const page = await abrir(g, { usuario: OTRO });
  const f = await filas(page);
  assert.equal(f.length, 3);
  const norte = f.find(r => r[1] === 'Planta Norte');
  assert.match(norte[4], /1 abierta/);
  assert.match(norte[5], /Tiene OT abiertas/);
  assert.equal((await page.$$('#cli-tbody .cli-btn.baja')).length, 2);
  assert.match(await page.textContent('#cli-rol'), /puedes solicitar/i);
  assert.deepEqual(page.errores, []);
  await page.close();
});

test('búsqueda tolerante: acentos, puntos, «S.A. de C.V.» y varias palabras', async () => {
  const g = backend(); const page = await abrir(g, { usuario: OTRO });
  for (const q of ['empresa demo sur', 'EMPRESA DEMO, S.A. DE C.V. planta súr', 'emp010101ab1 norte']) {
    await page.fill('#cli-filtro', q);
    const n = (await filas(page)).length;
    assert.equal(n, /norte/.test(q) ? 1 : 2, q);
  }
  await page.fill('#cli-filtro', 'no existe');
  assert.equal((await filas(page)).length, 0);
  await page.close();
});

test('flujo completo: otro usuario solicita (duplicado), dirección y operaciones aprueban', async () => {
  const g = backend(); const estado = { usuario: OTRO }; const page = await abrir(g, estado);
  // Solicitar baja del duplicado (registrado el 03/11) conservando el del 02/11.
  const idx = (await filas(page)).findIndex(r => r[1] === 'Planta Sur' && r[3] === '03/11/2026');
  await (await page.$$('#cli-tbody tr'))[idx].$('.cli-btn.baja').then(b => b.click());
  await page.check('input[name=cliMotivo][value=DUPLICADO]');
  assert.equal(await page.isVisible('#cliConservaCampo'), true);
  const conserva = await page.$eval('#cliConserva optgroup[label="Mismo RFC o mismo nombre"]', og =>
    Array.from(og.querySelectorAll('option')).find(o => /02\/11\/2026/.test(o.textContent)).value);
  await page.selectOption('#cliConserva', conserva);
  await page.fill('#cliDetalle', 'Se registró dos veces desde el portal');
  await page.click('#cliBajaModal .modal-btn-primary');
  await page.waitForSelector('#cliBajaModal', { state: 'detached' });
  await recargar(page);
  assert.equal(await page.textContent('#cli-badge'), '1');
  assert.equal((await page.$$('.cli-pend')).length, 1);
  assert.equal((await page.$$('.cli-pend .cli-btn')).length, 0, 'quien no aprueba no ve botones');
  assert.match(await page.textContent('.cli-pend'), /Se conserva:.*02\/11\/2026/);
  assert.ok((await filas(page)).some(r => r[5] === 'Baja pendiente de aprobación'));

  // Dirección aprueba.
  estado.usuario = DIR; await recargar(page);
  assert.match(await page.textContent('.cli-pend .cli-btn.aprobar'), /dirección/);
  await page.click('.cli-pend .cli-btn.aprobar');
  await page.waitForFunction(() => /✔ Dirección/.test(document.querySelector('.cli-pend')?.textContent || ''));
  assert.match(await page.textContent('.cli-pend'), /Ya aprobaste/);
  assert.equal((await filas(page)).length, 3, 'aún no se aplica');

  // Operaciones aprueba → se elimina.
  estado.usuario = OPS; await recargar(page);
  await page.click('.cli-pend .cli-btn.aprobar');
  await page.waitForFunction(() => document.querySelectorAll('#cli-tbody tr').length === 2);
  assert.equal(await page.isHidden('#cli-badge'), true);
  assert.equal(await page.isHidden('#cli-pendientes-sec'), true);
  assert.ok(!(await filas(page)).some(r => r[3] === '03/11/2026'));
  assert.equal(g.sheets.CLIENTES_ELIMINADOS._data[1][14], 'ELIMINADO');
  assert.deepEqual(page.errores, []);
  await page.close();
});

test('desactivar y reactivar desde la pestaña (rechazo incluido)', async () => {
  const g = backend(); const estado = { usuario: DIR };
  g.sheets.ORDENES_TRABAJO._data[1][11] = 'FINALIZADO'; // Planta Norte: única fila de su sucursal, sin OT abiertas
  const page = await abrir(g, estado);
  const idx = (await filas(page)).findIndex(r => r[1] === 'Planta Norte');
  await (await page.$$('#cli-tbody tr'))[idx].$('.cli-btn.baja').then(b => b.click());
  assert.match(await page.textContent('#cliBajaModal'), /cuenta como la aprobación de dirección/);
  await page.check('input[name=cliMotivo][value=CERRO]');
  assert.equal(await page.isHidden('#cliConservaCampo'), true);
  await page.fill('#cliDetalle', 'La planta cerró en octubre');
  await page.click('#cliBajaModal .modal-btn-primary');
  await page.waitForSelector('#cliBajaModal', { state: 'detached' });
  await recargar(page);
  assert.match(await page.textContent('.cli-pend'), /✔ Dirección/);

  estado.usuario = OPS; await recargar(page);
  await page.click('.cli-pend .cli-btn.aprobar');
  await page.waitForFunction(() => !document.getElementById('cli-desact-sec').hidden);
  assert.equal(await page.textContent('#cli-desact-count'), '1');

  // Reactivación: operaciones la solicita y dirección la rechaza.
  await page.click('#cli-desact-tbody .cli-btn.reactivar');
  await page.fill('#cliReactDetalle', 'Reabrió la planta en diciembre');
  await page.click('#cliReactModal .modal-btn:not(.modal-btn-secondary)');
  await page.waitForSelector('#cliReactModal', { state: 'detached' });
  estado.usuario = DIR; await recargar(page);
  assert.match(await page.textContent('#cli-desact-tbody'), /Reactivación pendiente/);
  await page.click('.cli-pend.reactivar .cli-btn.rechazar');
  await page.waitForFunction(() => document.querySelectorAll('.cli-pend').length === 0);
  assert.match(await page.textContent('#cli-hist-tbody'), /RECHAZADA/);
  assert.equal((await filas(page)).length, 2, 'sigue desactivado');
  assert.deepEqual(page.errores, []);
  await page.close();
});

test('el modal valida motivo, duplicado y detalle antes de enviar', async () => {
  const g = backend(); const page = await abrir(g, { usuario: OTRO });
  await page.click('#cli-tbody .cli-btn.baja');
  const enviar = () => page.click('#cliBajaModal .modal-btn-primary');
  await enviar(); assert.equal(await page.isVisible('#cliBajaModal'), true);
  await page.check('input[name=cliMotivo][value=DUPLICADO]');
  await page.fill('#cliDetalle', 'Se registró dos veces');
  await enviar(); assert.equal(await page.isVisible('#cliBajaModal'), true, 'falta elegir cuál se conserva');
  await page.check('input[name=cliMotivo][value=ERROR]');
  await page.fill('#cliDetalle', 'corto');
  await enviar(); assert.equal(await page.isVisible('#cliBajaModal'), true);
  assert.equal(g.sheets.CLIENTES_ELIMINADOS, undefined, 'no se envió nada');
  await page.close();
});

test('modificar: solo manda lo que cambió y queda pendiente para SEAOT', async () => {
  const g = backend(); g.run('registrarAuditoria_ = function () {};');
  const page = await abrir(g, { usuario: OTRO });
  assert.equal((await page.$$('#cli-tbody .cli-btn.modificar')).length, 3, 'también con OT abiertas');
  const idx = (await filas(page)).findIndex(r => r[1] === 'Planta Norte');
  await (await page.$$('#cli-tbody tr'))[idx].$('.cli-btn.modificar').then(b => b.click());
  await page.waitForSelector('#cliModCampos [data-campo="correo_informe"]');
  assert.match(await page.textContent('#cliModModal'), /RFC EMP010101AB1 · RFC y sucursal no se modifican/);
  assert.equal(await page.$('#cliModCampos [data-campo="rfc"]'), null);
  assert.equal(await page.inputValue('#cliModCampos [data-campo="correo_informe"]'), 'compras@cliente-demo.com');
  const enviar = () => page.click('#cliModModal .modal-btn:not(.modal-btn-secondary)');
  await enviar(); assert.equal(await page.isVisible('#cliModModal'), true, 'sin cambios no envía');
  await page.fill('#cliModCampos [data-campo="correo_informe"]', 'informes@cliente-demo.com');
  assert.equal(await page.$eval('#cliModCampos [data-campo="correo_informe"]', i => i.parentElement.classList.contains('cambiado')), true);
  await enviar(); assert.equal(await page.isVisible('#cliModModal'), true, 'falta el motivo');
  await page.fill('#cliModMotivo', 'El cliente lo pidió por correo el lunes');
  await enviar();
  await page.waitForSelector('#cliModModal', { state: 'detached' });
  const p = g.sheets.CAMBIOS_PENDIENTES._data.slice(1);
  assert.equal(p.length, 1);
  assert.deepEqual([p[0][5], p[0][8], p[0][10]], ['correo_informe', 'informes@cliente-demo.com', OTRO]);
  assert.equal(g.sheets.CLIENTES_MAESTRO._data[1][8], 'compras@cliente-demo.com', 'no se aplica hasta aprobar');
  // Al volver a abrir, avisa que ese dato ya tiene un cambio pendiente.
  await (await page.$$('#cli-tbody tr'))[idx].$('.cli-btn.modificar').then(b => b.click());
  await page.waitForSelector('#cliModCampos [data-campo="correo_informe"]');
  assert.match(await page.$eval('#cliModCampos [data-campo="correo_informe"]', i => i.parentElement.textContent), /cambio pendiente/);
  assert.deepEqual(page.errores, []);
  await page.close();
});
