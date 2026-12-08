// Bajas de clientes con doble aprobación (dirección + operaciones).
// Ejecutar: node --test tests/bajas-cliente.test.cjs
const { test } = require('node:test');
const assert = require('node:assert/strict');
const { crear } = require('./gas-simulador.cjs');

const DIR = 'eduwin.ejecutiva@gmail.com';
const OPS = 'operaciones.ejecutivamx@gmail.com';
const OTRO = 'aclientes.ejecutiva@gmail.com';

// Simulador con: EMPRESA DEMO / Planta Norte (OT abierta), EMPRESA DEMO / Planta Sur,
// y un duplicado de Planta Sur. Sin correos.
function escenario(opts) {
  const g = crear(opts);
  const base = g.sheets.CLIENTES_MAESTRO._data[1];
  const sur = base.slice(); sur[2] = 'Planta Sur'; sur[0] = '02/11/2026';
  const surDup = sur.slice(); surDup[0] = '03/11/2026'; surDup[8] = 'otro@cliente-demo.com';
  g.sheets.CLIENTES_MAESTRO._data.push(sur, surDup);
  const listar = (u = OTRO) => g.ctx.listarClientesBajas_(u);
  const huella = (suc, fecha) => listar().clientes.find(c => c.sucursal === suc && (!fecha || c.fecha_registro === fecha)).huella;
  const solicitar = (d, u = OTRO) => g.ctx.solicitarBajaCliente_(Object.assign({ _skipEmail: true }, d), u);
  const resolver = (id, decision, u) => g.ctx.resolverBajaCliente_({ id, decision }, u);
  const maestro = () => g.sheets.CLIENTES_MAESTRO._data.slice(1).map(r => r[2] + '|' + r[0]);
  const bajas = () => g.sheets.CLIENTES_ELIMINADOS ? g.sheets.CLIENTES_ELIMINADOS._data.slice(1) : [];
  return { g, listar, huella, solicitar, resolver, maestro, bajas };
}

test('listar: devuelve clientes con huella, OTs abiertas y el papel del usuario', () => {
  const e = escenario();
  const r = e.listar(DIR);
  assert.equal(r.success, true);
  assert.deepEqual({ ...r.yo }, { email: DIR, papel: 'DIRECCION' });
  assert.equal(e.listar(OPS).yo.papel, 'OPERACIONES');
  assert.equal(e.listar(OTRO).yo.papel, '');
  assert.equal(r.clientes.length, 3);
  const norte = r.clientes.find(c => c.sucursal === 'Planta Norte');
  assert.deepEqual([...norte.ots_abiertas], ['OTB2611-0012']);
  assert.equal(norte.total_ots, 1);
  assert.match(norte.huella, /^[0-9a-f]{32}$/);
});

test('desactivar: queda pendiente hasta que aprueban dirección y operaciones', () => {
  const e = escenario();
  const s = e.solicitar({ huella: e.huella('Planta Sur', '02/11/2026'), motivo: 'CERRO', detalle: 'La planta cerró en octubre' });
  assert.equal(s.success, true, s.error);
  assert.deepEqual([...s.faltan], ['DIRECCION', 'OPERACIONES']);
  assert.equal(e.maestro().length, 3, 'todavía no sale del maestro');

  const a1 = e.resolver(s.id, 'APROBAR', DIR);
  assert.equal(a1.estatus, 'PENDIENTE'); assert.deepEqual([...a1.faltan], ['OPERACIONES']);
  assert.equal(e.maestro().length, 3);

  const a2 = e.resolver(s.id, 'APROBAR', OPS);
  assert.equal(a2.success, true, a2.error); assert.equal(a2.estatus, 'DESACTIVADO');
  assert.deepEqual(e.maestro(), ['Planta Norte|01/11/2026', 'Planta Sur|03/11/2026'], 'sale solo la fila exacta');
  const b = e.bajas()[0];
  assert.equal(b[14], 'DESACTIVADO');
  assert.equal(b[10], DIR); assert.equal(b[12], OPS);
  assert.equal(JSON.parse(b[19])[2], 'Planta Sur', 'el registro completo queda respaldado');
  assert.equal(e.listar().desactivados.length, 1);
});

test('eliminar por error: mismo flujo y estatus ELIMINADO', () => {
  const e = escenario();
  const s = e.solicitar({ huella: e.huella('Planta Sur', '02/11/2026'), motivo: 'ERROR', detalle: 'Se capturó con RFC de otro cliente' });
  e.resolver(s.id, 'APROBAR', OPS);
  const r = e.resolver(s.id, 'APROBAR', DIR);
  assert.equal(r.estatus, 'ELIMINADO');
  assert.equal(e.bajas()[0][2], 'ELIMINAR');
  assert.equal(e.maestro().length, 2);
});

test('si solicita dirección u operaciones, su solicitud cuenta como su aprobación', () => {
  const e = escenario();
  const s = e.solicitar({ huella: e.huella('Planta Sur', '02/11/2026'), motivo: 'CERRO', detalle: 'La planta cerró en octubre' }, DIR);
  assert.deepEqual([...s.faltan], ['OPERACIONES']);
  const dup = e.resolver(s.id, 'APROBAR', DIR);
  assert.equal(dup.success, false, 'dirección no puede aprobar dos veces');
  assert.equal(e.resolver(s.id, 'APROBAR', OPS).estatus, 'DESACTIVADO');
});

test('solo dirección u operaciones pueden aprobar o rechazar', () => {
  const e = escenario();
  const s = e.solicitar({ huella: e.huella('Planta Sur', '02/11/2026'), motivo: 'CERRO', detalle: 'La planta cerró en octubre' });
  const r = e.resolver(s.id, 'APROBAR', OTRO);
  assert.equal(r.success, false); assert.match(r.error, /dirección u operaciones/);
  assert.equal(e.resolver(s.id, 'RECHAZAR', OTRO).success, false);
});

test('rechazo de cualquiera de los dos: no se aplica y ya no se puede aprobar', () => {
  const e = escenario();
  const s = e.solicitar({ huella: e.huella('Planta Sur', '02/11/2026'), motivo: 'ERROR', detalle: 'Se capturó con datos de prueba' });
  e.resolver(s.id, 'APROBAR', DIR);
  assert.equal(e.resolver(s.id, 'RECHAZAR', OPS).estatus, 'RECHAZADA');
  assert.equal(e.resolver(s.id, 'APROBAR', OPS).success, false);
  assert.equal(e.maestro().length, 3);
  assert.equal(e.bajas()[0][16], OPS);
});

test('duplicado: exige indicar cuál se conserva y elimina solo el otro', () => {
  const e = escenario();
  const hOrig = e.huella('Planta Sur', '02/11/2026'), hDup = e.huella('Planta Sur', '03/11/2026');
  assert.equal(e.solicitar({ huella: hDup, motivo: 'DUPLICADO', detalle: 'Se registró dos veces' }).success, false);
  assert.equal(e.solicitar({ huella: hDup, motivo: 'DUPLICADO', detalle: 'Se registró dos veces', conserva_huella: hDup }).success, false);
  const s = e.solicitar({ huella: hDup, motivo: 'DUPLICADO', detalle: 'Se registró dos veces', conserva_huella: hOrig });
  assert.equal(s.success, true, s.error);
  assert.match(e.bajas()[0][8], /Planta Sur.*02\/11\/2026/);
  e.resolver(s.id, 'APROBAR', DIR); e.resolver(s.id, 'APROBAR', OPS);
  assert.deepEqual(e.maestro(), ['Planta Norte|01/11/2026', 'Planta Sur|02/11/2026']);
});

test('no permite baja con OT abierta (ni al solicitar ni al aplicar)', () => {
  const e = escenario();
  const r = e.solicitar({ huella: e.huella('Planta Norte'), motivo: 'CERRO', detalle: 'La planta cerró en octubre' });
  assert.equal(r.success, false); assert.match(r.error, /OTB2611-0012/);
  // Con la OT cancelada sí se puede; si se reabre antes de la 2ª aprobación, no se aplica.
  const ot = e.g.sheets.ORDENES_TRABAJO._data[1];
  ot[11] = 'CANCELADO';
  const s = e.solicitar({ huella: e.huella('Planta Norte'), motivo: 'CERRO', detalle: 'La planta cerró en octubre' });
  assert.equal(s.success, true, s.error);
  e.resolver(s.id, 'APROBAR', DIR);
  ot[11] = 'EN PROCESO';
  const a = e.resolver(s.id, 'APROBAR', OPS);
  assert.equal(a.success, false); assert.match(a.error, /OT abiertas/);
  assert.equal(e.maestro().length, 3);
  assert.equal(e.bajas()[0][14], 'PENDIENTE', 'conserva las dos firmas');
  // Cerrada la OT, «Aprobar» de nuevo la aplica.
  ot[11] = 'FINALIZADO';
  const ok = e.resolver(s.id, 'APROBAR', DIR);
  assert.equal(ok.success, true, ok.error); assert.equal(ok.estatus, 'DESACTIVADO');
  assert.equal(e.maestro().length, 2);
});

test('validaciones: motivo, detalle mínimo, huella inexistente y solicitud duplicada', () => {
  const e = escenario();
  const h = e.huella('Planta Sur', '02/11/2026');
  assert.equal(e.solicitar({ huella: h, motivo: 'OTRO', detalle: 'xxxxxxxxxxxx' }).success, false);
  assert.equal(e.solicitar({ huella: h, motivo: 'CERRO', detalle: 'corto' }).success, false);
  assert.equal(e.solicitar({ huella: 'ffffffffffffffffffffffffffffffff', motivo: 'CERRO', detalle: 'La planta cerró en octubre' }).success, false);
  assert.equal(e.solicitar({ huella: h, motivo: 'CERRO', detalle: 'La planta cerró en octubre' }).success, true);
  const otra = e.solicitar({ huella: h, motivo: 'ERROR', detalle: 'La planta cerró en octubre' });
  assert.equal(otra.success, false); assert.match(otra.error, /pendiente/);
});

test('si el registro se edita después de solicitar, la baja queda obsoleta y no borra nada', () => {
  const e = escenario();
  const s = e.solicitar({ huella: e.huella('Planta Sur', '02/11/2026'), motivo: 'CERRO', detalle: 'La planta cerró en octubre' });
  e.g.sheets.CLIENTES_MAESTRO._data[2][8] = 'nuevo@cliente-demo.com';
  e.resolver(s.id, 'APROBAR', DIR);
  const r = e.resolver(s.id, 'APROBAR', OPS);
  assert.equal(r.success, false);
  assert.equal(e.bajas()[0][14], 'OBSOLETA');
  assert.equal(e.maestro().length, 3);
});

test('reactivar: también con doble aprobación; devuelve la fila al maestro', () => {
  const e = escenario();
  e.g.sheets.ORDENES_TRABAJO._data[1][11] = 'FINALIZADO';
  // Planta Norte: única fila de su sucursal (Planta Sur tiene un duplicado activo).
  const s = e.solicitar({ huella: e.huella('Planta Norte'), motivo: 'CERRO', detalle: 'La planta cerró en octubre' });
  e.resolver(s.id, 'APROBAR', DIR); e.resolver(s.id, 'APROBAR', OPS);
  assert.equal(e.maestro().length, 2);

  const rx = e.g.ctx.solicitarReactivacionCliente_({ id_baja: s.id, detalle: 'Reabrió la planta', _skipEmail: true }, OTRO);
  assert.equal(rx.success, true, rx.error);
  assert.equal(e.listar().desactivados[0].reactivacion_pendiente, rx.id);
  assert.equal(e.g.ctx.solicitarReactivacionCliente_({ id_baja: s.id, detalle: 'Reabrió la planta', _skipEmail: true }, OTRO).success, false, 'no dos veces');
  e.resolver(rx.id, 'APROBAR', OPS);
  assert.equal(e.maestro().length, 2);
  assert.equal(e.resolver(rx.id, 'APROBAR', DIR).estatus, 'APLICADA');
  assert.equal(e.maestro().length, 3);
  assert.ok(e.maestro().includes('Planta Norte|01/11/2026'));
  assert.equal(e.bajas()[0][14], 'REACTIVADO');
  assert.equal(e.listar().desactivados.length, 0);
});

test('no se puede reactivar algo eliminado', () => {
  const e = escenario();
  const s = e.solicitar({ huella: e.huella('Planta Sur', '02/11/2026'), motivo: 'ERROR', detalle: 'Se capturó con datos de prueba' });
  e.resolver(s.id, 'APROBAR', DIR); e.resolver(s.id, 'APROBAR', OPS);
  const rx = e.g.ctx.solicitarReactivacionCliente_({ id_baja: s.id, detalle: 'Reabrió la planta', _skipEmail: true }, OTRO);
  assert.equal(rx.success, false);
});

test('aviso por correo a quien falta aprobar', () => {
  const e = escenario();
  e.g.ctx.solicitarBajaCliente_({ huella: e.huella('Planta Sur', '02/11/2026'), motivo: 'CERRO', detalle: 'La planta cerró en octubre' }, DIR);
  assert.equal(e.g.enviados.length, 1);
  assert.equal(e.g.enviados[0].to, OPS);
  assert.match(e.g.enviados[0].subject, /desactivar/);
});

test('las cuentas aprobadoras se pueden cambiar en Script Properties', () => {
  const e = escenario({ props: { SEA_APROBADOR_DIRECCION: 'Nueva.Direccion@gmail.com' } });
  assert.equal(e.listar('nueva.direccion@gmail.com').yo.papel, 'DIRECCION');
  assert.equal(e.listar(DIR).yo.papel, '');
  assert.equal(e.listar(OPS).yo.papel, 'OPERACIONES');
});

test('las acciones nuevas exigen sesión Google y módulo SEADB', () => {
  const e = escenario();
  for (const a of ['listarClientesBajas', 'solicitarBajaCliente', 'solicitarReactivacionCliente', 'resolverBajaCliente', 'obtenerFichaCliente', 'solicitarModificacionCliente']) {
    assert.equal(e.g.run(`AUTH_MODE.${a}`), 'GOOGLE', a);
    assert.equal(e.g.run(`ACTION_MODULE.${a}`), 'SEADB', a);
  }
});

// ── Hallazgos de la revisión de Codex (PR #133) ──────────────────────────────

test('duplicados cruzados (A conserva B y B conserva A): la segunda se rechaza', () => {
  const e = escenario();
  const a = e.huella('Planta Sur', '02/11/2026'), b = e.huella('Planta Sur', '03/11/2026');
  assert.equal(e.solicitar({ huella: a, motivo: 'DUPLICADO', detalle: 'Se registró dos veces', conserva_huella: b }).success, true);
  const cruzada = e.solicitar({ huella: b, motivo: 'DUPLICADO', detalle: 'Se registró dos veces', conserva_huella: a });
  assert.equal(cruzada.success, false); assert.match(cruzada.error, /pendiente/);
  // Tampoco se puede dar de baja por otro motivo el registro que se conserva.
  const otra = e.solicitar({ huella: b, motivo: 'CERRO', detalle: 'La planta cerró en octubre' });
  assert.equal(otra.success, false); assert.match(otra.error, /se conserva/);
});

test('si el registro que se conserva desaparece antes de aplicar, no se elimina el duplicado', () => {
  const e = escenario();
  const s = e.solicitar({ huella: e.huella('Planta Sur', '03/11/2026'), motivo: 'DUPLICADO', detalle: 'Se registró dos veces',
    conserva_huella: e.huella('Planta Sur', '02/11/2026') });
  e.resolver(s.id, 'APROBAR', DIR);
  e.g.sheets.CLIENTES_MAESTRO._data.splice(2, 1); // alguien borró a mano el que se conservaba
  const r = e.resolver(s.id, 'APROBAR', OPS);
  assert.equal(r.success, false); assert.match(r.error, /conservar/);
  assert.equal(e.bajas()[0][14], 'OBSOLETA');
  assert.ok(e.maestro().includes('Planta Sur|03/11/2026'), 'el duplicado sigue: no se quedó sin ninguno');
});

test('filas idénticas: se puede eliminar una conservando la otra (y no ambas)', () => {
  const e = escenario();
  const D = e.g.sheets.CLIENTES_MAESTRO._data;
  D.push(D[2].slice()); // copia exacta de Planta Sur 02/11
  const h = e.huella('Planta Sur', '02/11/2026');
  assert.equal(e.listar().clientes.filter(c => c.huella === h).length, 2);
  const s = e.solicitar({ huella: h, motivo: 'DUPLICADO', detalle: 'Fila repetida idéntica', conserva_huella: h });
  assert.equal(s.success, true, s.error);
  e.resolver(s.id, 'APROBAR', DIR);
  assert.equal(e.resolver(s.id, 'APROBAR', OPS).estatus, 'ELIMINADO');
  assert.equal(e.maestro().filter(x => x === 'Planta Sur|02/11/2026').length, 1, 'queda exactamente una');
  // Con una sola fila, «conservar la misma» se rechaza.
  assert.equal(e.solicitar({ huella: h, motivo: 'DUPLICADO', detalle: 'Fila repetida idéntica', conserva_huella: h }).success, false);
});

test('reactivar no tapa un registro nuevo de la misma sucursal (al solicitar ni al aplicar)', () => {
  const e = escenario();
  const D = e.g.sheets.CLIENTES_MAESTRO._data;
  const s = e.solicitar({ huella: e.huella('Planta Sur', '02/11/2026'), motivo: 'CERRO', detalle: 'La planta cerró en octubre' });
  e.resolver(s.id, 'APROBAR', DIR); e.resolver(s.id, 'APROBAR', OPS);
  // Quitar el otro registro de Planta Sur para que la sucursal quede sin activos.
  const s2 = e.solicitar({ huella: e.huella('Planta Sur', '03/11/2026'), motivo: 'ERROR', detalle: 'Se capturó con datos de prueba' });
  e.resolver(s2.id, 'APROBAR', DIR); e.resolver(s2.id, 'APROBAR', OPS);
  assert.equal(e.maestro().length, 1);
  // Se solicita la reactivación y, antes de aprobarse, el cliente se registra de nuevo en el portal.
  const rx = e.g.ctx.solicitarReactivacionCliente_({ id_baja: s.id, detalle: 'Reabrió la planta', _skipEmail: true }, OTRO);
  assert.equal(rx.success, true, rx.error);
  const nuevo = D[1].slice(); nuevo[2] = 'Planta Sur'; nuevo[0] = '05/12/2026'; nuevo[8] = 'nuevo@cliente-demo.com'; D.push(nuevo);
  e.resolver(rx.id, 'APROBAR', DIR);
  const r = e.resolver(rx.id, 'APROBAR', OPS);
  assert.equal(r.success, false); assert.match(r.error, /registro activo/);
  assert.deepEqual(e.maestro(), ['Planta Norte|01/11/2026', 'Planta Sur|05/12/2026'], 'no se restauró el viejo');
  // Y una nueva solicitud se rechaza desde el inicio.
  const rx2 = e.g.ctx.solicitarReactivacionCliente_({ id_baja: s.id, detalle: 'Reabrió la planta', _skipEmail: true }, OTRO);
  assert.equal(rx2.success, false); assert.match(rx2.error, /registro activo/);
});

test('no se registra una OT nueva para un cliente dado de baja (formulario abierto antes)', () => {
  const e = escenario();
  const ot = e.g.sheets.ORDENES_TRABAJO._data[1];
  ot[11] = 'FINALIZADO';
  const datosOt = (suc) => ({ ot_folio: 'OTB2612-0099', tipo_orden: 'OTB', nom_servicio: 'NOM-035-STPS-2018',
    cliente_razon_social: 'EMPRESA DEMO SA DE CV', sucursal: suc, rfc: 'EMP010101AB1', link_drive_cliente: e.g.suc.getUrl() });
  // Planta Norte es la única fila de su sucursal: se desactiva.
  const s = e.solicitar({ huella: e.huella('Planta Norte'), motivo: 'CERRO', detalle: 'La planta cerró en octubre' });
  e.resolver(s.id, 'APROBAR', DIR); e.resolver(s.id, 'APROBAR', OPS);
  const r = e.g.ctx.fase2_RegistrarOT(datosOt('Planta Norte'));
  assert.equal(r.success, false); assert.equal(r.code, 'CLIENTE_DADO_DE_BAJA');
  assert.match(r.error, /desactivado.*reactivación/);
  assert.equal(e.g.sheets.ORDENES_TRABAJO._data.length, 2, 'no se escribió la OT');
  // Otra sucursal activa no se ve afectada por esta regla.
  assert.equal(e.g.ctx.sucursalDadaDeBaja_('EMP010101AB1', 'Planta Sur', 'EMPRESA DEMO SA DE CV'), '');
  // Si la sucursal vuelve a tener un registro activo, admite OT de nuevo.
  const D = e.g.sheets.CLIENTES_MAESTRO._data;
  const nuevo = D[1].slice(); nuevo[2] = 'Planta Norte'; nuevo[0] = '05/12/2026'; D.push(nuevo);
  assert.equal(e.g.ctx.sucursalDadaDeBaja_('EMP010101AB1', 'Planta Norte', 'EMPRESA DEMO SA DE CV'), '');
});

test('duplicado eliminado: el registro conservado sigue admitiendo OT', () => {
  const e = escenario();
  const s = e.solicitar({ huella: e.huella('Planta Sur', '03/11/2026'), motivo: 'DUPLICADO', detalle: 'Se registró dos veces',
    conserva_huella: e.huella('Planta Sur', '02/11/2026') });
  e.resolver(s.id, 'APROBAR', DIR); e.resolver(s.id, 'APROBAR', OPS);
  assert.equal(e.g.ctx.sucursalDadaDeBaja_('EMP010101AB1', 'Planta Sur', 'EMPRESA DEMO SA DE CV'), '');
});

test('cliente histórico sin bajas no se ve afectado', () => {
  const e = escenario();
  assert.equal(e.g.ctx.sucursalDadaDeBaja_('HIS010101AA1', 'Matriz', 'HISTORICO SA'), '');
});
