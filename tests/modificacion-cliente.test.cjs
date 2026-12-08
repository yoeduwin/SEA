// Modificación de clientes desde SEADB → Clientes (se aprueba en SEAOT).
// Ejecutar: node --test tests/modificacion-cliente.test.cjs
const { test } = require('node:test');
const assert = require('node:assert/strict');
const { crear } = require('./gas-simulador.cjs');

const PIDE = 'aclientes@ejecutivambiental.com';
const APRUEBA = 'operaciones@ejecutivambiental.com';
const MOTIVO = 'El cliente pidió cambiar el correo de informes por teléfono.';

function preparar() {
  const g = crear({ aliases: ['operaciones@ejecutivambiental.com', 'notificaciones@ejecutivambiental.com'] });
  g.run('registrarAuditoria_ = function () {};');
  const huella = g.ctx.huellaFilaCliente_(g.sheets.CLIENTES_MAESTRO._data[1].map(v => String(v)));
  return { g, huella };
}
const pendientes = g => (g.sheets.CAMBIOS_PENDIENTES ? g.sheets.CAMBIOS_PENDIENTES._data.slice(1) : []);

test('la ficha trae los campos editables, sin RFC ni sucursal como campos', () => {
  const { g, huella } = preparar();
  const r = g.ctx.obtenerFichaCliente_({ huella });
  assert.equal(r.success, true);
  assert.equal(r.rfc, 'EMP010101AB1');
  assert.equal(r.sucursal, 'Planta Norte');
  const campos = r.campos.map(c => c.campo);
  assert.ok(campos.includes('correo_informe') && campos.includes('razon_social'));
  assert.ok(!campos.includes('rfc') && !campos.includes('sucursal'));
  assert.equal(r.campos.find(c => c.campo === 'correo_informe').valor, 'compras@cliente-demo.com');
});

test('solo registra lo que cambió, con origen SEADB, y avisa solo al equipo', () => {
  const { g, huella } = preparar();
  const r = g.ctx.solicitarModificacionCliente_({ huella, motivo: MOTIVO, cambios: {
    correo_informe: 'informes@cliente-demo.com', razon_social: 'EMPRESA DEMO SA DE CV', giro: 'Textil' } }, PIDE);
  assert.equal(r.success, true);
  assert.equal(r.total, 2);
  const filas = pendientes(g);
  assert.deepEqual(filas.map(f => f[5]).sort(), ['correo_informe', 'giro']);
  assert.ok(filas.every(f => f[9].startsWith('SEADB · ') && f[10] === PIDE && f[11] === 'PENDIENTE'));
  // El maestro no cambia hasta aprobar.
  assert.equal(g.sheets.CLIENTES_MAESTRO._data[1][8], 'compras@cliente-demo.com');
  // Un solo aviso, al equipo, desde notificaciones@; nada al cliente.
  assert.equal(g.enviados.length, 1);
  assert.ok(!g.enviados[0].to.includes('cliente-demo.com'));
  assert.equal(g.enviados[0].o.from, 'notificaciones@ejecutivambiental.com');
});

test('valida motivo, correo, campos obligatorios y que haya cambios', () => {
  const { g, huella } = preparar();
  const pedir = (cambios, motivo = MOTIVO) => g.ctx.solicitarModificacionCliente_({ huella, motivo, cambios }, PIDE);
  assert.match(pedir({ giro: 'x' }, 'corto').error, /al menos 10/);
  assert.match(pedir({ correo_informe: 'informes@cliente' }).error, /no es un correo válido/);
  assert.match(pedir({ razon_social: '  ' }).error, /no puede quedar vacío/);
  assert.match(pedir({ razon_social: 'empresa demo  sa de cv' }).error, /No cambiaste/);
  assert.equal(pedir({ correo_informe: 'a@b.com, c@d.com' }).success, true);
  assert.equal(pendientes(g).length, 1);
});

test('no acepta RFC ni sucursal aunque vengan en la solicitud', () => {
  const { g, huella } = preparar();
  const r = g.ctx.solicitarModificacionCliente_({ huella, motivo: MOTIVO, cambios: { rfc: 'XXX010101XX1', sucursal: 'Otra' } }, PIDE);
  assert.match(r.error, /No cambiaste/);
});

test('registro que cambió o duplicado más reciente: no registra nada', () => {
  const { g, huella } = preparar();
  assert.match(g.ctx.solicitarModificacionCliente_({ huella: 'otra', motivo: MOTIVO, cambios: { giro: 'x' } }, PIDE).error, /cambió o ya no existe/);
  const dup = g.sheets.CLIENTES_MAESTRO._data[1].slice(); dup[0] = '02/11/2026';
  g.sheets.CLIENTES_MAESTRO._data.push(dup);
  assert.match(g.ctx.solicitarModificacionCliente_({ huella, motivo: MOTIVO, cambios: { giro: 'x' } }, PIDE).error, /duplicado/);
  assert.equal(pendientes(g).length, 0);
});

test('en SEAOT: quien la pidió no puede aprobarla; otra persona sí, y se escribe en el maestro', () => {
  const { g, huella } = preparar();
  g.ctx.solicitarModificacionCliente_({ huella, motivo: MOTIVO, cambios: { correo_informe: 'informes@cliente-demo.com' } }, PIDE);
  const id = pendientes(g)[0][0];
  const propio = g.ctx.resolverCambioPendiente_({ id, decision: 'APROBAR' }, 'AClientes@ejecutivambiental.com');
  assert.match(propio.error, /tú solicitaste/);
  assert.equal(pendientes(g)[0][11], 'PENDIENTE');
  assert.equal(g.ctx.resolverCambioPendiente_({ id, decision: 'APROBAR' }, APRUEBA).success, true);
  assert.equal(g.sheets.CLIENTES_MAESTRO._data[1][8], 'informes@cliente-demo.com');
  assert.equal(pendientes(g)[0][11], 'APROBADO');
});

test('quien la pidió sí puede rechazarla (cancelarla)', () => {
  const { g, huella } = preparar();
  g.ctx.solicitarModificacionCliente_({ huella, motivo: MOTIVO, cambios: { giro: 'Textil' } }, PIDE);
  const id = pendientes(g)[0][0];
  assert.equal(g.ctx.resolverCambioPendiente_({ id, decision: 'RECHAZAR' }, PIDE).success, true);
  assert.equal(pendientes(g)[0][11], 'RECHAZADO');
});

test('los cambios que llegan de los portales se siguen aprobando como antes', () => {
  const { g } = preparar();
  g.ctx.registrarCambiosPendientes_({ rfc: 'EMP010101AB1', sucursal: 'Planta Norte', razon_social: 'EMPRESA DEMO SA DE CV' },
    [{ campo: 'correo_informe', etiqueta: 'Correo', anterior: 'compras@cliente-demo.com', nuevo: 'nuevo@cliente-demo.com' }],
    'PAIC', { nombre_solicitante: 'Asesor', correo_acuse: APRUEBA });
  const id = pendientes(g)[0][0];
  assert.equal(g.ctx.resolverCambioPendiente_({ id, decision: 'APROBAR' }, APRUEBA).success, true);
});

test('el correo de informes debe traer al menos un correo válido (no solo separadores)', () => {
  const { g, huella } = preparar();
  for (const valor of [', ; ,', ';', ' , ']) {
    const r = g.ctx.solicitarModificacionCliente_({ huella, motivo: MOTIVO, cambios: { correo_informe: valor } }, PIDE);
    assert.equal(r.success, false, valor);
    assert.match(r.error, /correo/i);
  }
  assert.equal(pendientes(g).length, 0);
  const ok = g.ctx.solicitarModificacionCliente_({ huella, motivo: MOTIVO, cambios: { correo_informe: 'a@demo.com; b@demo.com' } }, PIDE);
  assert.equal(ok.success, true, ok.error);
});
