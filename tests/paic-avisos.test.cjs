// Avisos del PAIC cuando el asesor parece registrar a su despacho.
// Ejecutar: node --test tests/paic-avisos.test.cjs
const { test } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('fs'), path = require('path'), vm = require('vm');

const ctx = vm.createContext({ window: {} });
vm.runInContext(fs.readFileSync(path.join(__dirname, '..', 'paic-avisos.js'), 'utf8'), ctx);
const A = ctx.window.PAIC_AVISOS;

// ── Casos basados en registros reales que llegaron mal ───────────────────
// Datos ficticios: conservan el mismo patrón de error, no los datos reales.
// Caso 1: el asesor se registró a sí mismo como cliente (persona física).
const ASESOR_SE_REGISTRA = {
  nombre_solicitante: 'José de Jesús Robles Durán / Director',
  asesor_consultor: 'PREVEN Seguridad laboral',
  correo_acuse: 'preven2021.safety@gmail.com',
  razon_social: 'Juan Manuel Robles Durán',
  rfc: 'RODJ900101AB1',
  responsable: 'José de Jesús Robles Durán',
  correo_informe: 'preven2021.safety@gmail.com'
};
// Caso 2: la consultoría se registró como cliente; acuse con error de dedo.
const DESPACHO_SE_REGISTRA = {
  nombre_solicitante: 'Lic. Ana  Torres  Medina / Representante legal',
  asesor_consultor: 'Grupo Alcion, S.A.S. de C.V.',
  correo_acuse: 'grupoalcio@gmail.co',
  razon_social: 'Grupo Alcion, S.A.S. de C.V.',
  rfc: 'GAL240101AB1',
  responsable: 'Jefe de Planta',
  correo_informe: 'grupoalcion@gmail.com'
};

test('caso 1 (asesor se registra): avisa en razón social, responsable y correo de informes', () => {
  const av = A.evaluar(ASESOR_SE_REGISTRA);
  assert.match(av.razon_social[0], /nombre del asesor/);
  assert.match(av.responsable[0], /coincide con el del asesor/);
  assert.match(av.correo_informe[0], /mismo correo del asesor/);
});

test('caso 2 (despacho se registra): avisa despacho, correo parecido, dominio mal escrito y puesto', () => {
  const av = A.evaluar(DESPACHO_SE_REGISTRA);
  assert.match(av.razon_social[0], /registraste a tu consultoría o despacho/);
  assert.match(av.correo_acuse[0], /grupoalcio@gmail\.com\?/);
  assert.ok(av.correo_informe.some(m => /Se parece mucho/.test(m)));
  assert.ok(av.responsable.some(m => /Parece un puesto/.test(m)));
});

// ── Registros normales: no deben avisar ──────────────────────────────────
test('registro correcto de un asesor no genera avisos', () => {
  const av = A.evaluar({
    nombre_solicitante: 'José de Jesús Robles Durán / Director',
    asesor_consultor: 'PREVEN Seguridad laboral',
    correo_acuse: 'preven2021.safety@gmail.com',
    razon_social: 'Textiles del Valle de Tehuacán, S.A. de C.V.',
    representante_legal: 'María Fernanda López Ruiz',
    responsable: 'Pedro Martínez Gómez',
    correo_informe: 'seguridad@textilesvalle.com.mx'
  });
  assert.deepEqual(Object.keys(av), []);
});

test('empresas que solo comparten palabras del giro no avisan', () => {
  assert.ok(A.similitudEmpresas('Servicios Ambientales del Centro', 'Servicios Ambientales Ruiz, S.C.') < A.UMBRAL_EMPRESA);
  assert.ok(A.similitudEmpresas('Grupo Industrial Norte', 'Grupo Alcion') < A.UMBRAL_EMPRESA);
});

test('mismo despacho con o sin terminación de sociedad sí avisa', () => {
  assert.equal(A.similitudEmpresas('Consultoría Ramírez', 'Consultoría Ramírez S.A. de C.V.'), 1);
  assert.equal(A.similitudEmpresas('ramirez', 'CONSULTORÍA RAMÍREZ, S. de R.L. de C.V.'), 1);
});

test('un nombre de pila en común no basta para avisar', () => {
  assert.equal(A.nombresCoinciden('Juan Pérez López', 'Juan Martínez / Gerente'), false);
});

test('nombres con puesto o título se comparan sin el puesto', () => {
  assert.deepEqual([...A.palabrasNombre('Lic. Ana Torres Medina / Representante legal')], ['ana', 'torres', 'medina']);
});

test('dominios mal escritos', () => {
  assert.equal(A.sugerenciaDominio('ana@gmial.com'), 'ana@gmail.com');
  assert.equal(A.sugerenciaDominio('ana@hotmal.com'), 'ana@hotmail.com');
  assert.equal(A.sugerenciaDominio('ana@outlook.con'), 'ana@outlook.com');
  assert.equal(A.sugerenciaDominio('ana@empresa.con'), 'ana@empresa.com');
  // Correctos o corporativos: sin sugerencia.
  assert.equal(A.sugerenciaDominio('ana@gmail.com'), '');
  assert.equal(A.sugerenciaDominio('ana@yahoo.com.mx'), '');
  assert.equal(A.sugerenciaDominio('ana@textilesvalle.com.mx'), '');
  assert.equal(A.sugerenciaDominio('ana@ejecutivambiental.com'), '');
});

test('mismo dominio corporativo avisa; mismo dominio gratuito no', () => {
  assert.equal(A.relacionCorreos('juan@consultoriaramirez.com', 'pedro@consultoriaramirez.com'), 'mismo_dominio');
  assert.equal(A.relacionCorreos('juan.perez@gmail.com', 'maria.lopez@gmail.com'), '');
});

test('responsable con nombre real no se toma como puesto', () => {
  assert.equal(A.pareceSoloPuesto('Ing. Pedro Martínez, jefe de planta'), false);
  assert.equal(A.pareceSoloPuesto('Gerente de mantenimiento'), true);
  assert.equal(A.pareceSoloPuesto('N/A'), true);
});
