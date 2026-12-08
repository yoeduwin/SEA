// Perfil de datos al día después de aprobar cambios de un cliente.
// Ejecutar: node --test tests/perfil-actualizado.test.cjs
const { test } = require('node:test');
const assert = require('node:assert/strict');
const { crear } = require('./gas-simulador.cjs');

const PIDE = 'aclientes@ejecutivambiental.com';
const APRUEBA = 'operaciones@ejecutivambiental.com';
const MOTIVO = 'El cliente pidió actualizar sus datos por correo.';
const ORIGINAL = '261101_Perfil_EMPRESA DEMO_Planta Norte';

function preparar({ conPerfil = true, enRaiz = false } = {}) {
  const g = crear({ aliases: ['notificaciones@ejecutivambiental.com'] });
  g.run('registrarAuditoria_ = function () {};');
  const carpeta = enRaiz ? g.suc : g.suc.createFolder('01_Cliente');
  const perfil = conPerfil ? carpeta._agregarPerfil(ORIGINAL,
    { D5: 'EMPRESA DEMO SA DE CV', D30: 'compras@cliente-demo.com', D17: 'Fabricación de piezas' }, new Date('2026-11-01')) : null;
  const huella = g.ctx.huellaFilaCliente_(g.sheets.CLIENTES_MAESTRO._data[1].map(v => String(v)));
  const pedir = cambios => g.ctx.solicitarModificacionCliente_({ huella, motivo: MOTIVO, cambios }, PIDE);
  const ids = () => g.sheets.CAMBIOS_PENDIENTES._data.slice(1).filter(f => f[11] === 'PENDIENTE').map(f => f[0]);
  return { g, carpeta, perfil, pedir, ids };
}
const nombres = carpeta => carpeta._files.map(f => f.getName());
const vigentes = carpeta => carpeta._files.filter(f => !f.getName().startsWith('[OBSOLETO]'));

test('aprobar un cambio: copia el perfil, cambia solo ese dato con nota y marca el anterior como obsoleto', () => {
  const { g, carpeta, perfil, pedir, ids } = preparar();
  pedir({ correo_informe: 'informes@cliente-demo.com' });
  const r = g.ctx.resolverCambioPendiente_({ id: ids()[0], decision: 'APROBAR' }, APRUEBA);
  assert.equal(r.success, true);
  assert.equal(r.perfil[0].estado, 'ACTUALIZADO');
  assert.equal(perfil.getName(), '[OBSOLETO] ' + ORIGINAL);
  const nuevo = vigentes(carpeta);
  assert.equal(nuevo.length, 1);
  assert.match(nuevo[0].getName(), /_Perfil_EMPRESA DEMO_Planta Norte$/); // fecha yyMMdd en Apps Script
  assert.equal(nuevo[0]._valores.D30, 'informes@cliente-demo.com');
  assert.equal(nuevo[0]._valores.D17, 'Fabricación de piezas', 'conserva lo que no está en el maestro');
  assert.match(nuevo[0]._notas.D30, /por operaciones@ejecutivambiental\.com · antes: compras@cliente-demo\.com/);
  assert.equal(perfil._valores.D30, 'compras@cliente-demo.com', 'el original no se modifica');
});

test('aprobar todos los cambios de un cliente genera un solo perfil nuevo', () => {
  const { g, carpeta, pedir, ids } = preparar();
  pedir({ correo_informe: 'informes@cliente-demo.com', razon_social: 'EMPRESA DEMO NUEVA SA DE CV', giro: 'Textil' });
  const r = g.ctx.resolverCambiosCliente_({ ids: ids(), decision: 'APROBAR' }, APRUEBA);
  assert.equal(r.success, true);
  assert.equal(r.resueltos, 3);
  assert.equal(r.perfil.length, 1);
  const nuevo = vigentes(carpeta);
  assert.equal(nuevo.length, 1);
  assert.equal(carpeta._files.length, 2);
  assert.equal(nuevo[0]._valores.D5, 'EMPRESA DEMO NUEVA SA DE CV');
  assert.equal(nuevo[0]._valores.D15, 'Textil');
  assert.match(nuevo[0].getName(), /_Perfil_EMPRESA DEMO NUEVA_Planta Norte$/);
  assert.equal(g.sheets.CLIENTES_MAESTRO._data[1][8], 'informes@cliente-demo.com');
});

test('rechazar todos no toca el perfil', () => {
  const { g, carpeta, pedir, ids } = preparar();
  pedir({ correo_informe: 'informes@cliente-demo.com', giro: 'Textil' });
  const r = g.ctx.resolverCambiosCliente_({ ids: ids(), decision: 'RECHAZAR' }, PIDE);
  assert.equal(r.resueltos, 2);
  assert.deepEqual(nombres(carpeta), [ORIGINAL]);
});

test('en lote: los que ya no aplican se informan y los demás se aplican', () => {
  const { g, pedir, ids } = preparar();
  pedir({ correo_informe: 'informes@cliente-demo.com', giro: 'Textil' });
  const [a, b] = ids();
  g.ctx.resolverCambioPendiente_({ id: a, decision: 'RECHAZAR' }, APRUEBA);
  const r = g.ctx.resolverCambiosCliente_({ ids: [a, b], decision: 'APROBAR' }, APRUEBA);
  assert.equal(r.resueltos, 1);
  assert.equal(r.errores.length, 1);
  assert.match(r.errores[0], /ya fue resuelto/);
});

test('en lote: quien pidió no puede aprobar lo suyo', () => {
  const { g, carpeta, pedir, ids } = preparar();
  pedir({ correo_informe: 'informes@cliente-demo.com' });
  const r = g.ctx.resolverCambiosCliente_({ ids: ids(), decision: 'APROBAR' }, PIDE);
  assert.equal(r.success, false);
  assert.match(r.error, /tú solicitaste/);
  assert.deepEqual(nombres(carpeta), [ORIGINAL]);
});

test('cliente histórico con el perfil en la carpeta de la sucursal', () => {
  const { g, carpeta, pedir, ids } = preparar({ enRaiz: true });
  pedir({ giro: 'Textil' });
  g.ctx.resolverCambioPendiente_({ id: ids()[0], decision: 'APROBAR' }, APRUEBA);
  assert.equal(vigentes(carpeta).length, 1);
  assert.equal(vigentes(carpeta)[0]._valores.D15, 'Textil');
});

test('usa el perfil más reciente que no esté obsoleto', () => {
  const { g, carpeta, perfil, pedir, ids } = preparar();
  const viejo = carpeta._agregarPerfil('250101_Perfil_EMPRESA DEMO_Planta Norte', { D30: 'viejo@cliente-demo.com' }, new Date('2025-01-01'));
  pedir({ giro: 'Textil' });
  g.ctx.resolverCambioPendiente_({ id: ids()[0], decision: 'APROBAR' }, APRUEBA);
  assert.match(perfil.getName(), /^\[OBSOLETO\]/);
  assert.equal(viejo.getName(), '250101_Perfil_EMPRESA DEMO_Planta Norte', 'el viejo no se toca');
  const nuevo = carpeta._files.find(f => f !== perfil && f !== viejo);
  assert.equal(nuevo._valores.D30, 'compras@cliente-demo.com', 'parte del más reciente');
});

test('sin perfil o solo con datos que no están en el perfil: se aprueba igual y no se crea nada', () => {
  let e = preparar({ conPerfil: false });
  e.pedir({ giro: 'Textil' });
  let r = e.g.ctx.resolverCambioPendiente_({ id: e.ids()[0], decision: 'APROBAR' }, APRUEBA);
  assert.equal(r.success, true);
  assert.equal(r.perfil[0].estado, 'SIN_PERFIL');
  assert.equal(e.carpeta._files.length, 0);

  e = preparar();
  e.pedir({ asesor_consultor: 'Consultoría Demo' });
  r = e.g.ctx.resolverCambioPendiente_({ id: e.ids()[0], decision: 'APROBAR' }, APRUEBA);
  assert.equal(r.perfil[0].estado, 'SIN_DATOS_DE_PERFIL');
  assert.deepEqual(nombres(e.carpeta), [ORIGINAL]);
});

test('si falla Drive, la aprobación en el maestro se conserva', () => {
  const { g, perfil, pedir, ids } = preparar();
  perfil.makeCopy = () => { throw new Error('Drive no disponible'); };
  pedir({ correo_informe: 'informes@cliente-demo.com' });
  const r = g.ctx.resolverCambioPendiente_({ id: ids()[0], decision: 'APROBAR' }, APRUEBA);
  assert.equal(r.success, true);
  assert.equal(r.perfil[0].estado, 'ERROR');
  assert.equal(g.sheets.CLIENTES_MAESTRO._data[1][8], 'informes@cliente-demo.com');
  assert.equal(perfil.getName(), ORIGINAL, 'no se marca obsoleto si no hubo copia');
});

test('los cambios que llegan de los portales también actualizan el perfil', () => {
  const { g, carpeta } = preparar();
  g.ctx.registrarCambiosPendientes_({ rfc: 'EMP010101AB1', sucursal: 'Planta Norte', razon_social: 'EMPRESA DEMO SA DE CV' },
    [{ campo: 'correo_informe', etiqueta: 'Correo', anterior: 'compras@cliente-demo.com', nuevo: 'portal@cliente-demo.com' }],
    'PAIC', { nombre_solicitante: 'Asesor', correo_acuse: 'asesor@demo.com' });
  const id = g.sheets.CAMBIOS_PENDIENTES._data[1][0];
  g.ctx.resolverCambioPendiente_({ id, decision: 'APROBAR' }, APRUEBA);
  assert.equal(vigentes(carpeta)[0]._valores.D30, 'portal@cliente-demo.com');
});

test('la acción en lote exige sesión Google y módulo SEAOT', () => {
  const { g } = preparar();
  assert.equal(g.run('AUTH_MODE.resolverCambiosCliente'), 'GOOGLE');
  assert.equal(g.run('ACTION_MODULE.resolverCambiosCliente'), 'SEAOT');
  assert.match(g.ctx.resolverCambiosCliente_({ ids: [], decision: 'APROBAR' }, APRUEBA).error, /Solicitud inválida/);
});

// ── Hallazgos de la revisión de Codex (PR #134): clientes SIN_RFC ────────────
function dosSinRfc() {
  const g = crear({ aliases: ['notificaciones@ejecutivambiental.com'] });
  g.run('registrarAuditoria_ = function () {};');
  const base = g.sheets.CLIENTES_MAESTRO._data[1];
  const perfiles = {};
  const filas = ['TALLER ALFA', 'TALLER BETA'].map((razon, i) => {
    const carpeta = g.raiz.createFolder('SIN_RFC - ' + razon);
    const sub = carpeta.createFolder('01_Cliente');
    perfiles[razon] = { sub, perfil: sub._agregarPerfil('261101_Perfil_' + razon + '_Matriz', { D5: razon, D15: 'Giro ' + razon }, new Date('2026-11-01')) };
    const f = base.slice(); Object.assign(f, { 0: '0' + (i + 2) + '/11/2026', 1: razon, 2: 'Matriz', 3: 'SIN_RFC', 8: 'x' + i + '@demo.com', 20: carpeta.getUrl() });
    return f;
  });
  g.sheets.CLIENTES_MAESTRO._data.push(...filas);
  const huella = razon => g.ctx.huellaFilaCliente_(g.sheets.CLIENTES_MAESTRO._data.find(f => f[1] === razon).map(v => String(v)));
  const pedir = (razon, cambios) => g.ctx.solicitarModificacionCliente_({ huella: huella(razon), motivo: MOTIVO, cambios }, PIDE);
  const pend = () => g.sheets.CAMBIOS_PENDIENTES._data.slice(1).filter(f => f[11] === 'PENDIENTE');
  return { g, perfiles, pedir, pend };
}

test('SIN_RFC: dos empresas con la misma sucursal no se mezclan en un perfil', () => {
  const { g, perfiles, pedir, pend } = dosSinRfc();
  pedir('TALLER ALFA', { giro: 'Herrería' });
  pedir('TALLER BETA', { correo_informe: 'beta@demo.com' });
  const r = g.ctx.resolverCambiosCliente_({ ids: pend().map(f => f[0]), decision: 'APROBAR' }, APRUEBA);
  assert.equal(r.resueltos, 2);
  assert.equal(r.perfil.length, 2, 'un perfil por empresa');
  const alfa = perfiles['TALLER ALFA'].sub._files.find(f => !f.getName().startsWith('[OBSOLETO]'));
  const beta = perfiles['TALLER BETA'].sub._files.find(f => !f.getName().startsWith('[OBSOLETO]'));
  assert.equal(alfa._valores.D15, 'Herrería');
  assert.equal(alfa._valores.D30, undefined);
  assert.equal(beta._valores.D30, 'beta@demo.com');
  assert.equal(beta._valores.D15, 'Giro TALLER BETA');
});

test('SIN_RFC: cambiar la razón social junto con otro dato aplica todo el lote', () => {
  const { g, pedir, pend } = dosSinRfc();
  pedir('TALLER ALFA', { razon_social: 'TALLER ALFA NUEVO', giro: 'Herrería' });
  const r = g.ctx.resolverCambiosCliente_({ ids: pend().map(f => f[0]), decision: 'APROBAR' }, APRUEBA);
  assert.equal(r.errores.length, 0, r.errores.join(" "));
  assert.equal(r.resueltos, 2);
  const fila = g.sheets.CLIENTES_MAESTRO._data.find(f => f[1] === 'TALLER ALFA NUEVO');
  assert.equal(fila[9], 'Herrería');
});

test('SIN_RFC: aprobar un dato no deja obsoleto el mismo dato de otra empresa', () => {
  const { g, pedir, pend } = dosSinRfc();
  pedir('TALLER ALFA', { giro: 'Herrería' });
  pedir('TALLER BETA', { giro: 'Carpintería' });
  const [a, b] = pend().map(f => f[0]);
  assert.equal(g.ctx.resolverCambioPendiente_({ id: a, decision: 'APROBAR' }, APRUEBA).success, true);
  assert.equal(pend().length, 1, 'el de la otra empresa sigue pendiente');
  assert.equal(g.ctx.resolverCambioPendiente_({ id: b, decision: 'APROBAR' }, APRUEBA).success, true);
});

// ── Segunda revisión de Codex (PR #134) ──────────────────────────────────────
test('SIN_RFC: no se aprueba un cambio de razón social que la iguala a otra empresa de la sucursal', () => {
  const { g, pend } = dosSinRfc();
  // Llega desde un portal (SEADB ya lo rechaza al pedirlo, ver abajo).
  g.ctx.registrarCambiosPendientes_({ rfc: 'SIN_RFC', sucursal: 'Matriz', razon_social: 'TALLER ALFA' },
    [{ campo: 'razon_social', etiqueta: 'Razón social', anterior: 'TALLER ALFA', nuevo: 'Taller Beta' },
     { campo: 'giro', etiqueta: 'Giro', anterior: g.sheets.CLIENTES_MAESTRO._data.find(f => f[1] === 'TALLER ALFA')[9], nuevo: 'Herrería' }],
    'PAIC', { nombre_solicitante: 'Asesor', correo_acuse: 'asesor@demo.com' });
  const betaAntes = g.sheets.CLIENTES_MAESTRO._data.find(f => f[1] === 'TALLER BETA').slice();
  const r = g.ctx.resolverCambiosCliente_({ ids: pend().map(f => f[0]), decision: 'APROBAR' }, APRUEBA);
  assert.equal(r.resueltos, 1);
  assert.match(r.errores.join(' '), /ya existe otro cliente/i);
  const alfa = g.sheets.CLIENTES_MAESTRO._data.find(f => f[1] === 'TALLER ALFA');
  assert.ok(alfa, 'ALFA conserva su razón social');
  assert.equal(alfa[9], 'Herrería', 'el giro se aplica a ALFA');
  assert.deepEqual(g.sheets.CLIENTES_MAESTRO._data.find(f => f[1] === 'TALLER BETA').join('|'), betaAntes.join('|'), 'BETA no se toca');
  assert.equal(pend().length, 1, 'el cambio de razón social sigue pendiente para rechazarlo');
});

test('SIN_RFC: SEADB no deja pedir una razón social que ya usa otra empresa de la sucursal', () => {
  const { g, pedir } = dosSinRfc();
  const r = pedir('TALLER ALFA', { razon_social: 'TALLER BETA' });
  assert.equal(r.success, false);
  assert.match(r.error, /ya existe otro cliente/i);
  assert.equal(g.sheets.CAMBIOS_PENDIENTES, undefined, 'no se registró nada');
});

test('si falla la edición de la copia, la copia no queda como perfil vigente', () => {
  const { g, carpeta, perfil, pedir, ids } = preparar();
  const abrir = g.ctx.SpreadsheetApp.openById;
  g.ctx.SpreadsheetApp.openById = id => id === perfil.getId() || !/^S/.test(id) ? abrir(id) : (() => { throw new Error('Sheets no disponible'); })();
  pedir({ correo_informe: 'informes@cliente-demo.com' });
  const r = g.ctx.resolverCambioPendiente_({ id: ids()[0], decision: 'APROBAR' }, APRUEBA);
  assert.equal(r.success, true);
  assert.equal(r.perfil[0].estado, 'ERROR');
  assert.equal(g.sheets.CLIENTES_MAESTRO._data[1][8], 'informes@cliente-demo.com');
  assert.deepEqual(nombres(carpeta).join('|'), ORIGINAL, 'la copia incompleta se manda a la papelera');
  assert.equal(g.ctx.buscarPerfilVigente_(g.suc).archivo, perfil);
});

test('una copia que quedó en proceso nunca se toma como perfil vigente', () => {
  const { g, carpeta, perfil } = preparar();
  carpeta._agregarPerfil('[EN PROCESO] 261201_Perfil_EMPRESA DEMO_Planta Norte', {}, new Date('2026-12-01'));
  assert.equal(g.ctx.buscarPerfilVigente_(g.suc).archivo, perfil);
});

// ── Tercera revisión de Codex (PR #134) ──────────────────────────────────────
function registrarDesdePortal(g, datos) {
  // El perfil y el log de Drive no son parte de esta prueba.
  g.run('generarPerfilSheet = function () { return "https://docs.google.com/spreadsheets/d/nuevo"; }; guardarLogEnDrive = function () {};');
  return g.ctx.fase1_RegistrarCliente(Object.assign({ sucursal: 'Matriz', correo_informe: 'x0@demo.com', _skipEmail: true }, datos));
}

test('SIN_RFC renombrado: el siguiente registro desde el portal conserva su carpeta de Drive', () => {
  const { g, pedir, pend } = dosSinRfc();
  const linkAntes = g.sheets.CLIENTES_MAESTRO._data.find(f => f[1] === 'TALLER ALFA')[20];
  pedir('TALLER ALFA', { razon_social: 'TALLER ALFA NUEVO' });
  assert.equal(g.ctx.resolverCambioPendiente_({ id: pend()[0][0], decision: 'APROBAR' }, APRUEBA).success, true);
  const r = registrarDesdePortal(g, { razon_social: 'TALLER ALFA NUEVO', rfc: '' });
  assert.equal(r.success, true, r.error);
  assert.equal(r.actualizado, true);
  assert.equal(g.sheets.CLIENTES_MAESTRO._data.find(f => f[1] === 'TALLER ALFA NUEVO')[20], linkAntes, 'misma carpeta');
  assert.equal(g.raiz.getFoldersByName('SIN_RFC - TALLER ALFA NUEVO').hasNext(), false, 'no se crea otra carpeta');
});

test('SIN_RFC renombrado: un registro nuevo con el nombre anterior no comparte su carpeta', () => {
  const g = crear({ aliases: ['notificaciones@ejecutivambiental.com'] });
  g.run('registrarAuditoria_ = function () {};');
  assert.equal(registrarDesdePortal(g, { razon_social: 'TALLER ALFA', rfc: '' }).success, true);
  const fila = () => g.sheets.CLIENTES_MAESTRO._data.find(f => f[1] === 'TALLER NUEVO');
  const huella = g.ctx.huellaFilaCliente_(g.sheets.CLIENTES_MAESTRO._data.find(f => f[1] === 'TALLER ALFA').map(v => String(v)));
  assert.equal(g.ctx.solicitarModificacionCliente_({ huella, motivo: MOTIVO, cambios: { razon_social: 'TALLER NUEVO' } }, PIDE).success, true);
  const id = g.sheets.CAMBIOS_PENDIENTES._data[1][0];
  assert.equal(g.ctx.resolverCambioPendiente_({ id, decision: 'APROBAR' }, APRUEBA).success, true);
  const r = registrarDesdePortal(g, { razon_social: 'TALLER ALFA', rfc: '' });
  assert.equal(r.success, true, r.error);
  assert.equal(r.actualizado, false, 'es otro cliente');
  const alfa = g.sheets.CLIENTES_MAESTRO._data.find(f => f[1] === 'TALLER ALFA');
  assert.ok(alfa[20]);
  assert.notEqual(alfa[20], fila()[20], 'cada cliente con su carpeta');
});
