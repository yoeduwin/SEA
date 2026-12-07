// Correos automáticos desde notificaciones@ (acuses, avisos y alertas).
// Ejecutar: node --test tests/notificaciones.test.cjs
const { test } = require('node:test');
const assert = require('node:assert/strict');
const { crear } = require('./gas-simulador.cjs');

const NOTIF = 'notificaciones@ejecutivambiental.com';
const EQUIPO = 'direccion.general@ejecutivambiental.com,operaciones@ejecutivambiental.com,aclientes@ejecutivambiental.com';
const CON_CALIDAD = EQUIPO + ',calidad@ejecutivambiental.com';
const conAlias = () => crear({ aliases: ['operaciones@ejecutivambiental.com', NOTIF] });
const DATA = { razon_social: 'EMPRESA DEMO SA DE CV', sucursal: 'Planta Norte', rfc: 'EMP010101AB1',
  nombre_solicitante: 'Ana Torres / Directora', correo_acuse: 'ana@consultoria-demo.com', correo_informe: 'compras@cliente-demo.com' };
const CARPETA = { getUrl: () => 'https://drive.google.com/x' };

test('con el alias dado de alta: sale de notificaciones@ y responde al equipo', () => {
  const g = conAlias();
  g.ctx.enviarNotificacion_('alguien@cliente-demo.com', 'Asunto', 'Cuerpo', { htmlBody: '<p>x</p>' });
  assert.equal(g.enviados.length, 1);
  const o = g.enviados[0].o;
  assert.equal(o.from, NOTIF);
  assert.equal(o.name, 'Ejecutiva Ambiental');
  assert.equal(o.replyTo, EQUIPO);
  assert.equal(o.htmlBody, '<p>x</p>');
});

test('sin el alias: sale de la cuenta dueña, pero con respuesta al equipo', () => {
  const g = crear(); // solo tiene operaciones@
  g.ctx.enviarNotificacion_('alguien@cliente-demo.com', 'Asunto', 'Cuerpo', {});
  assert.equal(g.enviados.length, 1);
  assert.equal(g.enviados[0].o.from, undefined);
  assert.equal(g.enviados[0].o.replyTo, EQUIPO);
});

test('si Gmail rechaza el envío con notificaciones@, se manda como antes y no se pierde', () => {
  const g = conAlias();
  const enviar = g.ctx.GmailApp.sendEmail;
  g.ctx.GmailApp.sendEmail = (to, s, b, o) => { if (o.from) throw new Error('Invalid argument: from'); return enviar(to, s, b, o); };
  g.ctx.enviarNotificacion_('alguien@cliente-demo.com', 'Asunto', 'Cuerpo', { htmlBody: '<p>x</p>' });
  assert.equal(g.enviados.length, 1);
  const o = g.enviados[0].o;
  assert.equal(o.from, undefined);
  assert.equal(o.replyTo, undefined);
  assert.equal(o.htmlBody, '<p>x</p>');
});

test('registro PAIC (versión simple): equipo + calidad@, y acuse al asesor', () => {
  const g = conAlias();
  g.ctx.enviarEmailSimpleFallbackPaic(DATA, CARPETA, 'https://docs.google.com/x');
  assert.deepEqual(g.enviados.map(m => m.to), [CON_CALIDAD, 'ana@consultoria-demo.com']);
  assert.ok(g.enviados.every(m => m.o.from === NOTIF && m.o.replyTo === EQUIPO));
});

test('registro SEAPD (versión simple): equipo + calidad@', () => {
  const g = conAlias();
  g.ctx.enviarEmailSimpleFallback(DATA, CARPETA, 'https://docs.google.com/x');
  assert.deepEqual(g.enviados.map(m => m.to), [CON_CALIDAD]);
  assert.equal(g.enviados[0].o.from, NOTIF);
});

test('cambios por aprobar: equipo SIN calidad@, y aviso al correo registrado', () => {
  const g = conAlias();
  g.ctx.notificarCambiosPendientes_(DATA, [{ etiqueta: 'Correo', anterior: 'a@b.com', nuevo: 'c@d.com' }], 'PAIC');
  assert.deepEqual(g.enviados.map(m => m.to), [EQUIPO, 'compras@cliente-demo.com']);
  assert.ok(g.enviados.every(m => m.o.from === NOTIF));
});

test('OT cancelada o reprogramada: equipo + calidad@', () => {
  const g = conAlias();
  const fila = g.sheets.ORDENES_TRABAJO._data[1];
  g.ctx.notificarGestionOT_('CANCELACIÓN', fila, 'capturista@ejecutivambiental.com', ['Motivo: prueba']);
  assert.deepEqual(g.enviados.map(m => m.to), [CON_CALIDAD]);
  assert.equal(g.enviados[0].o.from, NOTIF);
});

test('error crítico: solo dirección general', () => {
  const g = conAlias();
  g.ctx.enviarEmailEmergencia(new Error('falla'), ['log 1']);
  assert.deepEqual(g.enviados.map(m => m.to), ['direccion.general@ejecutivambiental.com']);
  assert.equal(g.enviados[0].o.from, NOTIF);
});

test('la lista con calidad@ no repite direcciones', () => {
  const g = conAlias();
  g.run("CONFIG.EMAIL_CALIDAD = ['calidad@ejecutivambiental.com', 'Operaciones@ejecutivambiental.com'];");
  assert.equal(g.ctx.destinatariosConCalidad_(), CON_CALIDAD);
});

test('aprobación pendiente de baja de cliente: sale de notificaciones@', () => {
  const g = conAlias();
  g.ctx.notificarBajaCliente_({ tipo: 'ELIMINAR', rfc: 'EMP010101AB1', solicito: 'capturista@ejecutivambiental.com',
    razon_social: 'EMPRESA DEMO', sucursal: 'Matriz', motivo: 'Prueba', detalle: 'x' }, ['DIRECCION', 'OPERACIONES']);
  assert.equal(g.enviados.length, 1);
  assert.equal(g.enviados[0].o.from, NOTIF);
  assert.equal(g.enviados[0].o.replyTo, EQUIPO);
  assert.match(g.enviados[0].subject, /Aprobación pendiente: eliminar cliente/);
});
