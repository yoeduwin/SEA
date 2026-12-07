/**
 * paic-avisos.js — Avisos por coincidencia para el PAIC
 *
 * Detecta cuando un asesor parece registrar a su propia consultoría o despacho en lugar de
 * la empresa evaluada, y errores de dedo en los correos. Solo ADVIERTE: no
 * cambia ni bloquea lo que se envía. Los datos que recibe el backend son
 * exactamente los que el asesor capturó.
 *
 * Funciones puras (sin DOM) para poder probarlas con node:
 *   node --test tests/paic-avisos.test.cjs
 */
(function (root) {
  'use strict';

  // Coincidencia mínima entre razón social y despacho, sobre el nombre más corto.
  const UMBRAL_EMPRESA = 0.6;
  // Palabras del nombre de una persona que deben coincidir para avisar.
  const MIN_PALABRAS_NOMBRE = 2;

  // Conectores y terminaciones de sociedad (S.A. de C.V., S.A.S., S. de R.L.,
  // S.C., A.C., S.A.P.I., S.P.R. de R.I., ...). Tras quitar puntos quedan como
  // "sa", "sas", "cv", etc.; las letras sueltas se descartan aparte.
  const VACIAS = new Set([
    'de', 'del', 'la', 'las', 'los', 'el', 'y', 'e', 'en', 'con', 'para', 'por',
    'sa', 'sas', 'sab', 'sapi', 'sc', 'ac', 'cv', 'rl', 'srl', 'spr', 'ri', 'rs',
    'sociedad', 'anonima', 'variable', 'capital'
  ]);

  // Palabras típicas del giro: dos empresas distintas las comparten seguido.
  const GENERICAS = new Set([
    'grupo', 'servicio', 'servicios', 'consultoria', 'consultorias', 'consultores',
    'consultor', 'consulting', 'asesoria', 'asesorias', 'asesores', 'asesor',
    'ambiental', 'ambientales', 'industrial', 'industriales', 'seguridad', 'higiene',
    'mexico', 'mexicana', 'mexicano', 'ingenieria', 'ingenieros', 'soluciones',
    'corporativo', 'corporacion', 'compania', 'cia', 'empresa', 'empresas',
    'despacho', 'proteccion', 'civil', 'prevencion', 'gestion', 'integral',
    'integrales', 'internacional', 'comercial', 'comercializadora', 'sistemas',
    'group', 'capacitacion', 'medio', 'ambiente', 'salud', 'ocupacional',
    'laboral', 'calidad', 'riesgos', 'tecnica', 'tecnicos', 'especializados'
  ]);

  // Títulos y puestos: no son parte del nombre de una persona.
  const PUESTOS = new Set([
    'lic', 'licenciado', 'licenciada', 'ing', 'ingeniero', 'ingeniera', 'arq',
    'dr', 'dra', 'doctor', 'doctora', 'mtro', 'mtra', 'maestro', 'maestra',
    'sr', 'sra', 'srita', 'c', 'cp', 'qfb', 'tsu',
    'director', 'directora', 'gerente', 'representante', 'legal', 'asesor',
    'asesora', 'consultor', 'consultora', 'coordinador', 'coordinadora', 'jefe',
    'jefa', 'encargado', 'encargada', 'supervisor', 'supervisora', 'responsable',
    'administrador', 'administradora', 'auxiliar', 'asistente', 'tecnico',
    'tecnica', 'dueno', 'duena', 'propietario', 'propietaria', 'socio', 'socia',
    'general', 'planta', 'produccion', 'mantenimiento', 'seguridad', 'higiene',
    'recursos', 'humanos', 'rh', 'ehs', 'sso', 'sst', 'area', 'departamento',
    'depto', 'operaciones', 'calidad', 'almacen', 'recepcion', 'sucursal',
    'turno', 'sitio', 'cargo', 'personal', 'na', 'pendiente', 'definir',
    'quien', 'atienda', 'ambiental', 'proteccion', 'civil', 'medio', 'ambiente'
  ]);

  // Dominios de correo gratuitos: compartirlos no indica que sea la misma consultoría o despacho.
  const DOMINIOS_GRATUITOS = new Set([
    'gmail.com', 'hotmail.com', 'hotmail.es', 'outlook.com', 'outlook.es',
    'live.com', 'live.com.mx', 'yahoo.com', 'yahoo.com.mx', 'icloud.com',
    'me.com', 'msn.com', 'aol.com', 'prodigy.net.mx', 'protonmail.com',
    'proton.me', 'mail.com', 'email.com', 'gmx.com'
  ]);
  // Dominios con los que se comparan los errores de dedo.
  const DOMINIOS_COMUNES = [
    'gmail.com', 'hotmail.com', 'outlook.com', 'yahoo.com', 'yahoo.com.mx',
    'icloud.com', 'live.com', 'live.com.mx', 'hotmail.es', 'outlook.es',
    'prodigy.net.mx'
  ];

  // ── Normalización ───────────────────────────────────────────────────────
  function normalizar(texto) {
    return String(texto == null ? '' : texto)
      .normalize('NFD').replace(/[̀-ͯ]/g, '')
      .toLowerCase()
      .replace(/\./g, '')
      .replace(/[^a-z0-9ñ]+/g, ' ')
      .trim();
  }

  function palabras(texto, excluir) {
    return normalizar(texto).split(' ')
      .filter(p => p.length > 1 && !VACIAS.has(p) && !(excluir && excluir.has(p)));
  }

  // Palabras significativas de una razón social o despacho. Si al quitar las
  // genéricas no queda nada ("Servicios Ambientales"), se comparan completas.
  function palabrasEmpresa(texto) {
    const sin = palabras(texto, GENERICAS);
    return sin.length ? sin : palabras(texto);
  }

  // "José de Jesús Robles Durán / Director" → [jose, jesus, robles, duran]
  function palabrasNombre(texto) {
    const soloNombre = String(texto == null ? '' : texto).split(/[\/,;|(]| - /)[0];
    return palabras(soloNombre, PUESTOS);
  }

  function comunes(a, b) {
    const sb = new Set(b);
    return [...new Set(a)].filter(p => sb.has(p));
  }

  // ── Comparaciones ───────────────────────────────────────────────────────
  // Proporción de palabras compartidas sobre el nombre más corto.
  function similitudEmpresas(a, b) {
    const pa = palabrasEmpresa(a), pb = palabrasEmpresa(b);
    const menor = Math.min(new Set(pa).size, new Set(pb).size);
    if (!menor) return 0;
    return comunes(pa, pb).length / menor;
  }

  function nombresCoinciden(a, b) {
    return comunes(palabrasNombre(a), palabrasNombre(b)).length >= MIN_PALABRAS_NOMBRE;
  }

  // Una razón social puede ser el nombre de una persona física.
  function razonEsPersona(razon, nombreAsesor) {
    return comunes(palabras(razon), palabrasNombre(nombreAsesor)).length >= MIN_PALABRAS_NOMBRE;
  }

  // "Jefe de Planta", "Gerente", "N/A": ninguna palabra fuera de los puestos.
  function pareceSoloPuesto(texto) {
    const todas = palabras(texto);
    // "N/A", "x", "-": solo letras sueltas o signos, tampoco es un nombre.
    if (!todas.length) return String(texto == null ? '' : texto).trim().length > 0;
    return todas.every(p => PUESTOS.has(p));
  }

  // Distancia de edición con transposición (gmial → gmail cuenta 1).
  function distancia(a, b) {
    a = String(a); b = String(b);
    const d = [];
    for (let i = 0; i <= a.length; i++) { d[i] = [i]; }
    for (let j = 0; j <= b.length; j++) { d[0][j] = j; }
    for (let i = 1; i <= a.length; i++) {
      for (let j = 1; j <= b.length; j++) {
        const costo = a[i - 1] === b[j - 1] ? 0 : 1;
        d[i][j] = Math.min(d[i - 1][j] + 1, d[i][j - 1] + 1, d[i - 1][j - 1] + costo);
        if (i > 1 && j > 1 && a[i - 1] === b[j - 2] && a[i - 2] === b[j - 1]) {
          d[i][j] = Math.min(d[i][j], d[i - 2][j - 2] + 1);
        }
      }
    }
    return d[a.length][b.length];
  }

  function partesCorreo(correo) {
    const c = String(correo == null ? '' : correo).trim().toLowerCase();
    const at = c.lastIndexOf('@');
    if (at < 1 || at === c.length - 1) return null;
    return { usuario: c.slice(0, at), dominio: c.slice(at + 1), completo: c };
  }

  // Devuelve el correo corregido si el dominio parece un error de dedo
  // (gmail.co, gmial.com, hotmal.com, outlook.con...), o '' si se ve bien.
  function sugerenciaDominio(correo) {
    const p = partesCorreo(correo);
    if (!p || DOMINIOS_GRATUITOS.has(p.dominio) || DOMINIOS_COMUNES.includes(p.dominio)) return '';
    let mejor = '', mejorD = 3;
    for (const dom of DOMINIOS_COMUNES) {
      const dist = distancia(p.dominio, dom);
      if (dist < mejorD) { mejor = dom; mejorD = dist; }
    }
    // Hasta 2 cambios solo en dominios largos, para no confundir dominios reales cortos.
    const limite = mejor.length >= 9 ? 2 : 1;
    if (mejor && mejorD <= limite) return `${p.usuario}@${mejor}`;
    if (/\.con$/.test(p.dominio)) return `${p.usuario}@${p.dominio.replace(/\.con$/, '.com')}`;
    return '';
  }

  // 'igual' | 'parecido' | 'mismo_dominio' | ''
  function relacionCorreos(informe, acuse) {
    const a = partesCorreo(informe), b = partesCorreo(acuse);
    if (!a || !b) return '';
    if (a.completo === b.completo) return 'igual';
    if (distancia(a.completo, b.completo) <= 2) return 'parecido';
    if (a.dominio === b.dominio && !DOMINIOS_GRATUITOS.has(a.dominio)) return 'mismo_dominio';
    return '';
  }

  // ── Avisos por campo ────────────────────────────────────────────────────
  /**
   * Recibe los valores del formulario (por nombre de campo) y devuelve
   * { campo: [mensajes] } solo para los campos con algo que revisar.
   */
  function evaluar(v) {
    const val = k => String((v && v[k]) || '').trim();
    const avisos = {};
    const agregar = (campo, msg) => { (avisos[campo] = avisos[campo] || []).push(msg); };

    const asesor = val('nombre_solicitante');
    const despacho = val('asesor_consultor');
    const razon = val('razon_social');

    if (razon && despacho && similitudEmpresas(razon, despacho) >= UMBRAL_EMPRESA) {
      agregar('razon_social', 'Parece que registraste a tu consultoría o despacho. Aquí van los datos de la empresa que vamos a visitar.');
    } else if (razon && asesor && razonEsPersona(razon, asesor)) {
      agregar('razon_social', 'Esta razón social coincide con el nombre del asesor. Aquí van los datos de la empresa que vamos a visitar.');
    }

    ['representante_legal', 'responsable'].forEach(campo => {
      if (val(campo) && asesor && nombresCoinciden(val(campo), asesor)) {
        agregar(campo, 'Este nombre coincide con el del asesor. ¿Es correcto?');
      }
    });

    if (val('responsable') && pareceSoloPuesto(val('responsable'))) {
      agregar('responsable', 'Parece un puesto, no un nombre. Escribe el nombre de la persona que nos atenderá.');
    }

    ['correo_acuse', 'correo_informe'].forEach(campo => {
      const sug = sugerenciaDominio(val(campo));
      if (sug) agregar(campo, `¿Quisiste decir ${sug}? Revisa el correo: con ese dominio el mensaje no llegaría.`);
    });

    const acuse = val('correo_acuse');
    switch (relacionCorreos(val('correo_informe'), acuse)) {
      case 'igual':
        agregar('correo_informe', 'Es el mismo correo del asesor. Los informes llegarán a ti y tu correo aparecerá en el informe.');
        break;
      case 'parecido':
        agregar('correo_informe', `Se parece mucho al correo del asesor (${acuse}). Si es el mismo, los informes llegarán a ti y tu correo aparecerá en el informe.`);
        break;
      case 'mismo_dominio':
        agregar('correo_informe', `Tiene el mismo dominio que el correo del asesor (@${partesCorreo(acuse).dominio}). Verifica que sea de la empresa evaluada.`);
        break;
    }
    return avisos;
  }

  const api = {
    UMBRAL_EMPRESA, MIN_PALABRAS_NOMBRE,
    normalizar, palabrasEmpresa, palabrasNombre, similitudEmpresas,
    nombresCoinciden, razonEsPersona, pareceSoloPuesto, distancia,
    sugerenciaDominio, relacionCorreos, evaluar
  };
  root.PAIC_AVISOS = api;
})(typeof window !== 'undefined' ? window : this);
