// Precarga del Registro de Salida de Equipos (registro-equipos.html).
// Ejecutar: node --test tests/registro-equipos.test.cjs
//
// Cubre:
//   · Perfil por equipo (relación "Actividad 021226"): qué componentes se verifican,
//     accesorios y baterías (estas van en Observaciones de "Estado al salir").
//   · Componentes que el equipo NO tiene: atenuados, deshabilitados y con «N/A»,
//     tanto en "Estado al salir" como en "Estado al regresar".
//   · Mapeo NOM → equipos al llegar desde SEAOT (handoff por sessionStorage).
//   · Que los textos quepan en sus cajas (no se recorten en el PDF).
//   · Que lo ya existente siga funcionando (OT, solicitante, área, grupos, antiduplicado).
const { test, before, after } = require('node:test');
const assert = require('node:assert/strict');
const http = require('http'), fs = require('fs'), path = require('path');
const { chromium } = require('playwright');

const raiz = path.join(__dirname, '..');
const COMPONENTES = ['botones', 'perillas', 'pantalla', 'cables', 'terminales', 'tapas'];

// Perfil esperado por número de inventario.
const PERFILES = {
  'EA-LX25-12': { comp: ['botones', 'pantalla', 'cables', 'terminales'], acc: 'Estuche, partes para extensión y cable', bat: 'Baterías: 2 × 1.5 V' },
  'EA-SO11-01': { comp: ['botones', 'pantalla', 'terminales'], acc: 'Estuche, tripié y pantalla contra viento', bat: 'Baterías: 4 × 1.5 V AAA Energizer' },
  'EA-CA11-02': { comp: ['botones'], acc: 'Estuche (compartido con sonómetro)', bat: 'Baterías: 2 × 1.5 V AAA' },
  'EA-AN15-04': { comp: ['botones', 'tapas', 'pantalla'], acc: 'Estuche de piel', bat: 'Baterías: 2 × 1.5 V AAA' },
  'EA-MT15-05': { comp: ['botones', 'pantalla', 'cables', 'terminales'], acc: 'Estuche, cubre bulbos, cople de conexión y agua destilada', bat: 'Batería: 1 pila de 9 V' },
  'EA-TL15-06': { comp: [], acc: 'Estuche', bat: 'Baterías: no aplica' },
  'EA-TL15-07': { comp: [], acc: 'Estuche', bat: 'Baterías: no aplica' },
  'EA-TK22-08': { comp: ['botones', 'perillas', 'pantalla', 'cables', 'terminales', 'tapas'], acc: '3 rollos de cable (rojo, verde, amarillo), 4 picas y martillo', bat: 'Baterías: 8 × 1.5 V AA' },
  'EA-CV24-09': { comp: ['botones', 'terminales'], acc: 'Estuche y funda', bat: 'Baterías: 2 × 1.5 V' },
  'EA-TV24-10': { comp: ['botones', 'cables', 'terminales'], acc: 'Estuche, accesorio cuerpo completo (plato), accesorio mano-brazo y tablet', bat: 'Batería integrada recargable' },
  'EA-HG22-11': { comp: ['pantalla'], acc: 'Caja de cartón', bat: 'Baterías: 1 × 1.5 V AAA' },
  'EA-DR22-13': { comp: ['perillas'], acc: 'Sin accesorios', bat: 'Baterías: no aplica' },
  'EA-TD15-14': { comp: ['botones', 'pantalla'], acc: 'Estuche', bat: 'Batería: 1 pieza' },
  'EA-MO22-15': { comp: ['botones', 'pantalla', 'perillas', 'terminales'], acc: 'Estuche y dos cables', bat: 'Baterías: 2 × 1.5 V AA' },
  'EA-DO11-03': { comp: ['botones', 'pantalla', 'cables', 'terminales'], acc: 'Estuche (compartido con sonómetro), cable con micrófono y pantalla contra viento', bat: 'Batería: 1 pila de 9 V' }
};

// Stub de html2pdf (la CDN no se usa en pruebas): registra la última llamada.
const STUB_HTML2PDF = `window.__pdf = null; window.html2pdf = function () {
  var o = {}; var c = { set: function (x) { o = x; return c; }, from: function () { return c; },
  save: function () { window.__pdf = o; return Promise.resolve(); } }; return c; };`;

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

// Abre el formato. Con `ot`, simula el handoff de SEAOT (mismo formato que SEAOT.html).
async function abrir(ot) {
  const page = await browser.newPage();
  page.on('dialog', d => d.accept());
  await page.route(/cdnjs\.cloudflare\.com/, r => r.fulfill({ contentType: 'application/javascript', body: STUB_HTML2PDF }));
  let url = `${base}/registro-equipos.html`;
  if (ot) {
    await page.addInitScript(d => sessionStorage.setItem('sea_ot_handoff_tok', JSON.stringify({ exp: Date.now() + 300000, data: d })), ot);
    url += '?h=tok';
  }
  await page.goto(url);
  return page;
}

// Lee el estado de la fila i (0-based).
function leerFila(page, i) {
  return page.evaluate(({ i, COMP }) => {
    const tr = document.querySelectorAll('#tablaEquipos tbody tr')[i];
    const td = tr.querySelectorAll(':scope > td');
    const items = cell => Array.from(cell.querySelectorAll('.checkbox-item')).map((it, k) => {
      const cb = it.querySelector('input[type=checkbox]');
      return { comp: COMP[k], checked: cb.checked, disabled: cb.disabled, na: it.classList.contains('no-aplica'), label: it.textContent.trim() };
    });
    const obs = td[3].querySelector('textarea'), acc = td[4].querySelector('textarea');
    const cabe = t => t.scrollHeight <= t.clientHeight + 1;
    return {
      equipo: td[1].querySelector('select').value,
      inventario: td[2].querySelector('input').value,
      estado: td[3].querySelector('select').value,
      salida: items(td[3]), regreso: items(td[5]),
      obs: obs.value, acc: acc.value, obsCabe: cabe(obs), accCabe: cabe(acc)
    };
  }, { i, COMP: COMPONENTES });
}
const equiposEnTabla = page => page.$$eval('#tablaEquipos tbody .equipo-select', s => s.map(x => x.value).filter(Boolean));

function verificarPerfil(fila, clave) {
  const p = PERFILES[clave];
  assert.equal(fila.inventario, clave);
  assert.equal(fila.estado, 'bueno');
  for (const it of fila.salida) {
    const aplica = p.comp.includes(it.comp);
    assert.equal(it.checked, aplica, `${clave} salida/${it.comp}: marcado=${aplica}`);
    assert.equal(it.disabled, !aplica, `${clave} salida/${it.comp}: deshabilitado=${!aplica}`);
    assert.equal(it.na, !aplica, `${clave} salida/${it.comp}: clase no-aplica=${!aplica}`);
    assert.equal(/N\/A/.test(it.label), !aplica, `${clave} salida/${it.comp}: etiqueta N/A=${!aplica}`);
  }
  for (const it of fila.regreso) {
    const aplica = p.comp.includes(it.comp);
    assert.equal(it.checked, false, `${clave} regreso/${it.comp}: se llena a mano`);
    assert.equal(it.na, !aplica, `${clave} regreso/${it.comp}: clase no-aplica=${!aplica}`);
    assert.equal(/N\/A/.test(it.label), !aplica, `${clave} regreso/${it.comp}: etiqueta N/A=${!aplica}`);
  }
  assert.equal(fila.acc, p.acc, `${clave}: accesorios`);
  assert.equal(fila.obs, p.bat, `${clave}: baterías en observaciones`);
  assert.ok(fila.accCabe, `${clave}: el texto de accesorios no cabe en su caja`);
  assert.ok(fila.obsCabe, `${clave}: el texto de baterías no cabe en su caja`);
}

// ───────────────────────── Comportamiento existente (debe seguir igual) ─────────────────────────

test('existente: el handoff precarga OT, motivo, fecha, solicitante y área', async () => {
  const page = await abrir({ ot: 'OTB2612-0001', fecha: '2026-12-10', personal: 'Martin Luna, Jimmy Ayala', servicios: 'NOM-025-STPS-2008' });
  const v = await page.evaluate(() => ({
    ot: destino.value, motivo: motivoSalida.value, fecha: fechaSalida.value, sol: solicitante.value, area: area.value,
    recibio: salidaRecibioNombre.textContent
  }));
  assert.deepEqual(v, { ot: 'OTB2612-0001', motivo: 'trabajo-campo', fecha: '2026-12-10', sol: 'MARTÍN LUNA CÓRDOVA', area: 'AMBIENTE LABORAL', recibio: 'MARTÍN LUNA CÓRDOVA' });
  await page.close();
});

test('existente: grupo de tierras (NOM-022) sin cambios: medidor + década + multímetro, sin higrómetro', async () => {
  const page = await abrir({ ot: 'X', servicios: 'NOM-022-STPS-2015' });
  assert.deepEqual(await equiposEnTabla(page), ['EA-TK22-08', 'EA-DR22-13', 'EA-MO22-15']);
  await page.close();
});

test('existente: antiduplicado al elegir a mano un equipo que ya está', async () => {
  const page = await abrir();
  await page.selectOption('#tablaEquipos tbody tr:nth-child(1) .equipo-select', 'EA-LX25-12');
  await page.evaluate(() => agregarFilaEquipo());
  await page.selectOption('#tablaEquipos tbody tr:nth-child(2) .equipo-select', 'EA-LX25-12');
  assert.deepEqual(await equiposEnTabla(page), ['EA-LX25-12']);
  await page.close();
});

test('existente: Exportar PDF conserva el nombre "<OT> - SALIDA DE EQUIPO"', async () => {
  const page = await abrir({ ot: 'OTB2612-0001', fecha: '2026-12-10', servicios: 'NOM-025-STPS-2008' });
  await page.evaluate(() => exportarPDF());
  await page.waitForFunction(() => window.__pdf);
  assert.equal(await page.evaluate(() => window.__pdf.filename), 'OTB2612-0001 - SALIDA DE EQUIPO.pdf');
  await page.close();
});

// ───────────────────────── Nuevo: perfil por equipo ─────────────────────────

test('fila sin equipo: las 6 casillas disponibles y marcadas, sin N/A ni textos', async () => {
  const page = await abrir();
  const f = await leerFila(page, 0);
  assert.equal(f.equipo, '');
  assert.ok(f.salida.every(it => it.checked && !it.disabled && !it.na));
  assert.ok(f.regreso.every(it => !it.na));
  assert.equal(f.acc, ''); assert.equal(f.obs, '');
  await page.close();
});

for (const clave of Object.keys(PERFILES)) {
  test(`perfil al elegir a mano: ${clave}`, async () => {
    const page = await abrir();
    await page.selectOption('#tablaEquipos tbody tr:nth-child(1) .equipo-select', clave);
    const filas = await page.$$eval('#tablaEquipos tbody tr', t => t.length);
    for (let i = 0; i < filas; i++) {
      const f = await leerFila(page, i);
      verificarPerfil(f, f.equipo); // incluye los acompañantes de grupo
    }
    await page.close();
  });
}

test('cambiar el equipo de una fila reemplaza el perfil anterior por completo', async () => {
  const page = await abrir();
  const sel = '#tablaEquipos tbody tr:nth-child(1) .equipo-select';
  await page.selectOption(sel, 'EA-TK22-08');   // las 6 aplican
  await page.selectOption(sel, 'EA-HG22-11');   // solo pantalla
  verificarPerfil(await leerFila(page, 0), 'EA-HG22-11');
  await page.selectOption(sel, '');             // vuelve a fila genérica
  const f = await leerFila(page, 0);
  assert.ok(f.salida.every(it => it.checked && !it.disabled && !it.na));
  assert.equal(f.acc, ''); assert.equal(f.obs, '');
  await page.close();
});

test('termómetro de líquido en vidrio: ningún componente aplica (todo N/A)', async () => {
  const page = await abrir();
  await page.selectOption('#tablaEquipos tbody tr:nth-child(1) .equipo-select', 'EA-TL15-06');
  const f = await leerFila(page, 0);
  assert.ok(f.salida.every(it => !it.checked && it.disabled && it.na));
  await page.close();
});

test('Limpiar deja la tabla con una fila genérica sin N/A', async () => {
  const page = await abrir({ ot: 'X', servicios: 'NOM-015-STPS-2001' });
  await page.evaluate(() => limpiarFormulario());
  const f = await leerFila(page, 0);
  assert.equal(f.equipo, '');
  assert.ok(f.salida.every(it => !it.disabled && !it.na));
  assert.equal(f.acc, ''); assert.equal(f.obs, '');
  await page.close();
});

// ───────────────────────── Nuevo: mapeo NOM → equipos desde SEAOT ─────────────────────────

const casosNom = [
  ['NOM-011-STPS-2001', ['EA-SO11-01', 'EA-CA11-02', 'EA-DO11-03']],
  ['NOM-081-SEMARNAT-1994', ['EA-SO11-01', 'EA-CA11-02']],                 // sin dosímetro
  ['NOM-015-STPS-2001', ['EA-MT15-05', 'EA-AN15-04', 'EA-TL15-06', 'EA-TD15-14']], // sin TL15-07
  ['NOM-024-STPS-2001', ['EA-CV24-09', 'EA-TV24-10']],
  ['NOM-025-STPS-2008', ['EA-LX25-12']]
];
for (const [nom, esperado] of casosNom) {
  test(`desde SEAOT: ${nom} → ${esperado.join(', ')}`, async () => {
    const page = await abrir({ ot: 'X', servicios: nom });
    assert.deepEqual((await equiposEnTabla(page)).sort(), [...esperado].sort());
    const filas = await page.$$eval('#tablaEquipos tbody tr', t => t.length);
    assert.equal(filas, esperado.length, 'sin filas vacías sobrantes');
    for (let i = 0; i < filas; i++) { const f = await leerFila(page, i); verificarPerfil(f, f.equipo); }
    await page.close();
  });
}

test('desde SEAOT: OT con 011 + 081 no duplica sonómetro ni calibrador', async () => {
  const page = await abrir({ ot: 'X', servicios: 'NOM-011-STPS-2001, NOM-081-SEMARNAT-1994' });
  assert.deepEqual((await equiposEnTabla(page)).sort(), ['EA-CA11-02', 'EA-DO11-03', 'EA-SO11-01']);
  await page.close();
});
