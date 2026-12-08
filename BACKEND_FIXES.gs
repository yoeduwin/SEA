// =========================================================================
// API CENTRAL - EJECUTIVA AMBIENTAL (SISTEMA UNIFICADO v3.0 - MULTI-SUCURSAL)
// VERSIÓN CORREGIDA — Listo para copiar/pegar en Google Apps Script
// =========================================================================
// CAMBIOS aplicados sobre el backend actual:
//   1. fase1_RegistrarCliente()  → NO envía correo al registrar; sí crea carpeta
//   2. fase2_BuscarClienteRFC/Nombre() → corregido índice link_drive_cliente [22]→[20]
//      (nuevo esquema CLIENTES_MAESTRO tiene 22 columnas; Drive link en col 21 índice 20, Asesor/Consultor en col 22 índice 21)
//   3. fase3_CrearExpediente()   → resolución exacta RFC+sucursal, sin fallback a raíz
//   4. getOrdenesSafe_()         → ahora devuelve rfc, sucursal, personal, nom, fecha_visita
//      (sin rfc, SEAINF nunca podía buscar carpeta por RFC → expediente caía en raíz)
// =========================================================================
const CONFIG = {
  // ── Spreadsheet y Drive ─────────────────────────────────────────────────
  SPREADSHEET_ID: '1MoScea4CYg0NCjvPjHqZwV0cKhrd2nxfW8LYhz_4pDo',
  FOLDER_ID:      '1nHd-70uUeciClDm_3_pgbmqGF7II1lfQ',

  // ── Nombres de hojas ─────────────────────────────────────────────────────
  SHEET_CLIENTES:  'CLIENTES_MAESTRO',
  SHEET_OT:        'ORDENES_TRABAJO',
  SHEET_INFORMES:  'INFORMES',
  SHEET_USUARIOS:  'USUARIOS_AUTORIZADOS',
  SHEET_AUDITORIA: 'AUDITORIA',
  SHEET_CAMBIOS:   'CAMBIOS_PENDIENTES',
  SHEET_ENVIOS_OT: 'ENVIOS_OT',       // bitácora de envíos de OT por correo (se crea sola)

  // ── Registro de informes enviados (lo escribe el script local de envíos) ──
  // Archivo "PANEL DE EJECUTIVA". SEADB lo lee por getInformesEnviados en lugar
  // del CSV publicado en la web.
  INFORMES_ENVIADOS_SPREADSHEET_ID: '1pWIzrtLAh_YHow1LH55tIfgsCUoct-64JjPaBk5u10U',
  SHEET_INFORMES_ENVIADOS:          'INFORMES',

  // ── Zona horaria ─────────────────────────────────────────────────────────
  TIMEZONE: 'GMT-6',

  // ── Correos de notificación interna ──────────────────────────────────────
  EMAIL_TO: [
    'direccion.general@ejecutivambiental.com',
    'operaciones@ejecutivambiental.com',
    'aclientes@ejecutivambiental.com'
  ],

  // calidad@ recibe además los avisos de registros nuevos (PAIC y SEAPD) y de
  // OT canceladas o reprogramadas. No recibe cambios por aprobar ni alertas.
  EMAIL_CALIDAD: ['calidad@ejecutivambiental.com'],

  // ── Remitente de los correos automáticos (acuses, avisos y alertas) ───────
  // Debe estar dado de alta en la cuenta dueña del script: Gmail → Configuración
  // → Cuentas e importación → "Enviar como". Si no lo está, o si Gmail rechaza
  // el envío con él, el correo sale como antes (desde la cuenta dueña).
  // Las OT al cliente NO usan este remitente: salen de ENVIO_OT.REMITENTE.
  NOTIFICACIONES: {
    REMITENTE: 'notificaciones@ejecutivambiental.com',
    NOMBRE:    'Ejecutiva Ambiental',
    REPLY_TO: [
      'direccion.general@ejecutivambiental.com',
      'operaciones@ejecutivambiental.com',
      'aclientes@ejecutivambiental.com'
    ]
  },

  // ── Datos de contacto de soporte (aparecen en correos al cliente) ─────────
  SUPPORT_EMAIL: 'aclientes@ejecutivambiental.com',
  SUPPORT_PHONE: '222 941 7295',        // conmutador fijo: sólo para marcar
  SUPPORT_WHATSAPP: '56 5282 1561',     // línea móvil de Atención a Clientes

  // ── Identidad de la empresa ───────────────────────────────────────────────
  COMPANY_NAME: 'Ejecutiva Ambiental',

  // ── Envío de la OT al cliente desde el servidor (SEAOT → enviarOT) ───────
  // El correo sale de la cuenta dueña del script con el alias REMITENTE, que
  // debe estar dado de alta en Gmail → Configuración → Cuentas → "Enviar como".
  ENVIO_OT: {
    REMITENTE:        'operaciones@ejecutivambiental.com',
    NOMBRE_REMITENTE: 'Ejecutiva Ambiental - Operaciones',
    REPLY_TO:         'operaciones@ejecutivambiental.com',
    // Copias internas fijas: no dependen de quién captura la OT.
    // operaciones@ (el remitente) va en copia para recibir y confirmar cada OT.
    CC_FIJOS: [
      'aclientes@ejecutivambiental.com',
      'direccion.general@ejecutivambiental.com',
      'operaciones@ejecutivambiental.com'
    ],
    DOMINIO_INTERNO:  'ejecutivambiental.com',
    TELEFONO:         '222-941-7295',
    // Subcarpeta dentro de la carpeta de la sucursal del cliente en Drive.
    SUBCARPETA_DRIVE: 'ORDENES DE TRABAJO',
    // Envíos de prueba (folio PRUEBA-0001): no tocan ORDENES_TRABAJO ni
    // consumen folios, y sólo pueden ir a correos del dominio interno.
    PREFIJO_PRUEBA:   'PRUEBA-',
    CARPETA_PRUEBAS:  '_PRUEBAS_ENVIO_OT',
    MAX_PDF_BYTES:    8 * 1024 * 1024,
    MIN_MOTIVO_REENVIO: 10
  },

  // ── Reintentos de correo ──────────────────────────────────────────────────
  EMAIL_RETRY_ATTEMPTS: 3,
  EMAIL_RETRY_DELAY_MS: 2000,

  // ── Estructura de subcarpetas en cada expediente Drive ────────────────────
  FOLDER_STRUCTURE: {
    ORDEN_TRABAJO:   '1. ORDEN_TRABAJO',
    HOJAS_CAMPO:     '2. HDC',
    CROQUIS:         '3. CROQUIS',
    FOTOS:           '4. FOTOS',
    INFORMES_MEMORIA:'5. INFORMES Y MEMORIAS',
    INF_PRELIMINAR:  '6. INFORME PRELIMINAR'
  },

  // ── Índices de columna (0-based) por hoja ────────────────────────────────
  COLUMNS: {
    CLIENTES: {
      FECHA_REGISTRO:   0,
      RAZON_SOCIAL:     1,
      SUCURSAL:         2,
      RFC:              3,
      REPRESENTANTE:    4,
      DIRECCION:        5,
      TELEFONO:         6,
      SOLICITANTE:      7,
      CORREO:           8,
      GIRO:             9,
      REGISTRO_PATRONAL:10,
      CAP_INSTALADA:    11,
      CAP_OPERACION:    12,
      DIAS_TURNOS:      13,
      APLICA_NOM020:    14, // en desuso: NOM-020 y PIPC son del servicio solicitado,
      REQUIERE_PIPC:    15, // no del cliente; la columna se conserva sólo por el contrato de 22
      RESPONSABLE:      16,
      TEL_RESPONSABLE:  17,
      NOMBRE_DIRIGIDO:  18,
      PUESTO_DIRIGIDO:  19,
      LINK_DRIVE:       20,
      ASESOR_CONSULTOR: 21
    },
    ORDENES: {
      FECHA:              0,  // A
      OT:                 1,  // B
      TIPO:               2,  // C
      NOM:                3,  // D  (NUM_INFORME eliminado)
      CLIENTE:            4,  // E
      SUCURSAL:           5,  // F
      RFC:                6,  // G
      PERSONAL:           7,  // H
      FECHA_VISITA:       8,  // I
      FECHA_ENTREGA:      9,  // J
      FECHA_REAL:         10, // K
      ESTATUS_EXTERNO:    11, // L
      LINK_DRIVE:         12, // M
      OBSERVACIONES:      13, // N
      FECHA_PAUSA:        14, // O — fecha en que se puso EN PAUSA (última ocurrencia)
      MOTIVO_PAUSA:       15, // P — razón escrita por el operador
      FECHA_INFO_COMPLETA:16  // Q — fecha en que el cliente entregó info completa (base para recálculo)
    },
    INFORMES: {
      TIMESTAMP:        0,  // A
      NUM_INFORME:      1,  // B
      TIPO_ORDEN:       2,  // C
      OT:               3,  // D
      NOM:              4,  // E
      CLIENTE:          5,  // F
      SOLICITANTE:      6,  // G
      RFC:              7,  // H
      TELEFONO:         8,  // I
      DIRECCION:        9,  // J
      FECHA_SERVICIO:   10, // K
      FECHA_ENTREGA:    11, // L
      ES_CAPACITACION:  12, // M
      ESTATUS:          13, // N
      LINK_DRIVE:       14, // O
      RESPONSABLE:      15, // P
      SUCURSAL:         16  // Q
    },
    USUARIOS: {
      EMAIL:  0,
      NOMBRE: 1,
      ROL:    2,
      ACTIVO: 3
    }
  }
};
// Shorthands de columnas para legibilidad en funciones
const CL = CONFIG.COLUMNS.CLIENTES;
const CO = CONFIG.COLUMNS.ORDENES;
const CI = CONFIG.COLUMNS.INFORMES;
const CU = CONFIG.COLUMNS.USUARIOS;

// Valores válidos para INFORMES.Estatus (hoja INFORMES col N)
const ESTATUS_INFORME_VALIDOS_ = ['NO INICIADO', 'EN PROCESO', 'PARA REVISION', 'PARA IMPRESION', 'FINALIZADO', 'CANCELADO'];
const ESTATUS_INFORME_TERMINALES_ = ['FINALIZADO', 'CANCELADO'];
// Valores válidos para ORDENES_TRABAJO.EstatusExterno (col L)
// EN PAUSA es reversible — NO se agrega a la lista de terminales
const ESTATUS_EXTERNO_VALIDOS_   = ['NO INICIADO', 'EN PROCESO', 'EN PAUSA', 'ENTREGADO', 'FINALIZADO', 'CANCELADO'];
// Estatus externos con los que la OT ya no admite registrar número de informe
// en SEAINF: el servicio está cerrado (entregado, finalizado o cancelado).
const ESTATUS_EXTERNO_CERRADOS_SEAINF_ = ['ENTREGADO', 'FINALIZADO', 'CANCELADO'];
// Estatus desde los que se puede pausar una OT
const ESTATUS_PAUSABLES_          = ['NO INICIADO', 'EN PROCESO'];
// Series de OT (col C de ORDENES_TRABAJO y prefijo del folio):
//   OT / OTB → servicios con informe técnico y número de informe.
//   OTC      → servicios complementarios (capacitación, protección civil…):
//              llevan OT y expediente, pero NO número de informe.
const SERIES_OT_VALIDAS_ = ['OT', 'OTB', 'OTC'];
const SERIE_OTC_         = 'OTC';

function esSerieOTC_(tipo) {
  return String(tipo == null ? '' : tipo).trim().toUpperCase() === SERIE_OTC_;
}

// SEAINF reconoce la serie por el prefijo del folio y el backend por la col C:
// un folio OTC solo es válido con serie OTC, y viceversa.
// Folio de OT en forma canónica: el consecutivo del formato actual va a 4
// dígitos (OT2610-11 → OT2610-0011). Los formatos históricos no se tocan.
function normalizarFolioOT_(folio) {
  const f = String(folio == null ? '' : folio).trim().toUpperCase();
  const m = f.match(/^(OT[BC]?)(\d{4})-(\d+)$/);
  if (!m) return f;
  return m[1] + m[2] + '-' + String(parseInt(m[3], 10)).padStart(4, '0');
}

function folioCoincideConSerieOTC_(folio, tipo) {
  const f = String(folio == null ? '' : folio).trim().toUpperCase();
  return (f.indexOf(SERIE_OTC_) === 0) === esSerieOTC_(tipo);
}

// Servicios NOM (llevan informe) dentro de una lista de servicios. Solo cuenta
// el servicio que EMPIEZA con NOM: "CURSO NOM-020-STPS" es capacitación.
// NOM que Ejecutiva no ejecuta ni informa (las realiza un tercero): van en OTC
// con su nombre exacto. Debe coincidir con las marcadas `sinInforme: true` en
// catalogo-servicios.js (tests/catalogo.test.cjs lo verifica).
const NOM_SIN_INFORME_ = ['NOM-013-STPS-1993', 'NOM-043-SEMARNAT-1993', 'NOM-085-SEMARNAT-2011'];

function serviciosNomEnLista_(nomServicio) {
  return String(nomServicio == null ? '' : nomServicio)
    .split(/[,;|]/)
    .map(s => s.trim())
    .filter(s => /^NOM[\s-]?\d/i.test(s) && NOM_SIN_INFORME_.indexOf(s.toUpperCase()) === -1);
}
// =========================================================================
// MÓDULO DE SEGURIDAD — Autenticación Google OAuth + reCAPTCHA v3
// =========================================================================
// Modos de autenticación por acción:
//   GOOGLE    → requiere id_token válido + usuario en whitelist
//   RECAPTCHA → requiere recaptcha_token válido (portales públicos de clientes)
//   EITHER    → acepta id_token (Google) o recaptcha_token
//
// Páginas internas con Google Auth: SEADB, SEAOT, SEAINF
// Portales públicos con reCAPTCHA:  PAIC.html, SEAPD.html (registro de clientes)
//
// Módulos para control por columna en USUARIOS_AUTORIZADOS:
//   SEADB → Dashboard / control de entregas
//   SEAOT → Órdenes de trabajo
//   SEAINF → Expedientes e informes
// =========================================================================
const AUTH_MODE = {
  // ── Requiere Google Auth (herramientas internas) ─────────────────────────
  // SEADB
  getTablero:             'GOOGLE',
  getTableroInf:          'GOOGLE',
  updateEstatus:          'GOOGLE',
  pausarOT:               'GOOGLE',
  reanudarOT:             'GOOGLE',
  updateRespInf:          'GOOGLE',
  updateResponsable:      'GOOGLE',
  // SEAOT
  buscarClienteRFC:       'EITHER',   // SEAOT (Google) recibe la ficha completa; PAIC/SEAPD (reCAPTCHA) solo la vista pública enmascarada
  buscarClienteNombre:    'GOOGLE',   // sólo SEAOT: la búsqueda por nombre permitiría listar la base completa
  getCambiosPendientes:   'GOOGLE',   // SEAOT: cambios críticos de clientes enviados desde portales públicos
  resolverCambioPendiente:'GOOGLE',
  resolverCambiosCliente: 'GOOGLE',   // SEAOT: aprobar/rechazar todos los cambios de un cliente (un solo perfil nuevo)
  resolverCarpetaCliente:  'GOOGLE',   // resolución read-only para clientes históricos
  registrarOT:            'GOOGLE',
  getSiguienteFolioOT:    'GOOGLE',   // SEAOT: calcula el siguiente folio leyendo ORDENES_TRABAJO
  listarOTsGestion:       'GOOGLE',   // SEAOT: listado de OTs (sólo lectura)
  cancelarOT:             'GOOGLE',   // SEAOT: cancelación oficial
  reprogramarOT:          'GOOGLE',   // SEAOT: cambio de fecha de visita
  verificarFolioOT:       'GOOGLE',   // SEAOT: folio registrado antes de imprimir/enviar
  prepararEnvioOT:        'GOOGLE',   // SEAOT: datos del modal de preverificación (sólo lectura)
  enviarOT:               'GOOGLE',   // SEAOT: envía la OT con PDF desde operaciones@ y la registra
  // SEAINF
  getOrdenes:             'GOOGLE',
  getConsecutivo:         'GOOGLE',
  createExpediente:       'GOOGLE',
  addFilesToExpediente:   'GOOGLE',
  updateEstatusInforme:   'GOOGLE',
  getRenovaciones:        'GOOGLE',
  getInformesEnviados:    'GOOGLE',   // SEADB: Informes y Renovaciones (antes CSV público)
  listarClientesBajas:    'GOOGLE',   // SEADB → Clientes: maestro + solicitudes de baja
  solicitarBajaCliente:   'GOOGLE',   // SEADB → Clientes: desactivar/eliminar (requiere dirección + operaciones)
  solicitarReactivacionCliente: 'GOOGLE',
  resolverBajaCliente:    'GOOGLE',   // SEADB → Clientes: aprobar/rechazar (solo dirección u operaciones)
  obtenerFichaCliente:    'GOOGLE',   // SEADB → Clientes: datos editables de una sucursal
  solicitarModificacionCliente: 'GOOGLE', // SEADB → Clientes: cambios a CAMBIOS_PENDIENTES (se aprueban en SEAOT)
  // ── Requiere reCAPTCHA (portales públicos de registro de clientes) ────────
  // PAIC.html y SEAPD.html son portales donde los CLIENTES se registran
  registrarCliente:       'RECAPTCHA',
  // ── Ping de verificación previo a la carga de la app ────────────────────
  // auth.js llama esto ANTES de mostrar la UI, para bloquear no autorizados
  verificarAcceso:        'GOOGLE'
};

// Mapeo acción → módulo (para verificar acceso por columna en la hoja)
const ACTION_MODULE = {
  listarClientesBajas:    'SEADB',
  solicitarBajaCliente:   'SEADB',
  solicitarReactivacionCliente: 'SEADB',
  resolverBajaCliente:    'SEADB',
  obtenerFichaCliente:    'SEADB',
  solicitarModificacionCliente: 'SEADB',
  getTablero:             'SEADB',
  getTableroInf:          'SEAINF',
  updateEstatus:          'SEADB',
  pausarOT:               'SEADB',
  reanudarOT:             'SEADB',
  updateResponsable:      'SEADB',
  updateRespInf:          'SEAINF',
  buscarClienteRFC:       'SEAOT',
  buscarClienteNombre:    'SEAOT',
  resolverCarpetaCliente:  'SEAOT',
  getCambiosPendientes:   'SEAOT',
  resolverCambioPendiente:'SEAOT',
  resolverCambiosCliente: 'SEAOT',
  registrarOT:            'SEAOT',
  getSiguienteFolioOT:    'SEAOT',
  listarOTsGestion:       'SEAOT',
  cancelarOT:             'SEAOT',
  reprogramarOT:          'SEAOT',
  verificarFolioOT:       'SEAOT',
  prepararEnvioOT:        'SEAOT',
  enviarOT:               'SEAOT',
  getOrdenes:             'SEAINF',
  getConsecutivo:         'SEAINF',
  createExpediente:       'SEAINF',
  addFilesToExpediente:   'SEAINF',
  updateEstatusInforme:   'SEAINF',
  getRenovaciones:        'SEADB',
  getInformesEnviados:    'SEADB'
};

// ── verificarIdToken_ ──────────────────────────────────────────────────────
/**
 * Verifica el id_token con Google y retorna datos del usuario.
 * Usa CacheService 10 min para no llamar tokeninfo en cada request.
 * @param {string} idToken
 * @returns {{email:string, name:string, sub:string}|null}
 */
function verificarIdToken_(idToken) {
  if (!idToken || typeof idToken !== 'string' || idToken.length < 100) return null;

  const cacheKey = 'idtok_' + idToken.slice(-32);
  const cache = CacheService.getScriptCache();
  const cached = cache.get(cacheKey);
  if (cached) {
    try { return JSON.parse(cached); } catch (_) { /* continúa */ }
  }

  try {
    const url = 'https://www.googleapis.com/oauth2/v3/tokeninfo?id_token=' + encodeURIComponent(idToken);
    const resp = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
    if (resp.getResponseCode() !== 200) return null;

    const data = JSON.parse(resp.getContentText());
    if (data.error_description) return null;

    // Verificar audience contra nuestro Client ID (protege contra tokens de otras apps)
    const CLIENT_ID = PropertiesService.getScriptProperties().getProperty('GOOGLE_CLIENT_ID');
    if (CLIENT_ID && data.aud !== CLIENT_ID) {
      Logger.log('Token rechazado: aud=' + data.aud + ' esperado=' + CLIENT_ID);
      return null;
    }

    const userInfo = { email: data.email || '', name: data.name || '', sub: data.sub || '' };
    const ttl = Math.min(600, Math.max(5, Number(data.exp) - Math.floor(Date.now() / 1000) - 60));
    cache.put(cacheKey, JSON.stringify(userInfo), ttl);
    return userInfo;

  } catch (e) {
    Logger.log('verificarIdToken_ error: ' + e.message);
    return null;
  }
}

// ── verificarUsuarioAutorizado_ ───────────────────────────────────────────
/**
 * Verifica si el email está activo en USUARIOS_AUTORIZADOS y tiene acceso al módulo.
 * Columnas: Email | Nombre | Rol | Activo | FechaAlta | SEADB | SEAOT | SEAINF | Notas
 * Para crear/recrear la hoja con los datos iniciales, ejecutar crearHojaUsuarios() desde
 * el editor de GAS (una sola vez).
 * @param {string} email
 * @param {string} modulo  'SEADB' | 'SEAOT' | 'SEAINF' | '' (sin restricción de módulo)
 * @returns {boolean}
 */
function verificarUsuarioAutorizado_(email, modulo) {
  if (!email) return false;
  const emailLower = email.toLowerCase().trim();

  try {
    const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
    const sheet = ss.getSheetByName(CONFIG.SHEET_USUARIOS);

    if (!sheet) {
      Logger.log('Hoja ' + CONFIG.SHEET_USUARIOS + ' no existe. Ejecuta setupSheets() desde el editor GAS.');
      return false;
    }

    const data = sheet.getDataRange().getValues();
    if (data.length < 2) return false;

    // Leer encabezados para encontrar columnas de módulos dinámicamente
    const headers = data[0].map(h => String(h).toUpperCase().replace(/[^A-Z0-9]/g, ''));
    const moduloCol = modulo ? headers.indexOf(modulo.toUpperCase()) : -1;

    for (let i = 1; i < data.length; i++) {
      const rowEmail = String(data[i][CU.EMAIL]).toLowerCase().trim();
      const activo   = data[i][CU.ACTIVO];

      if (rowEmail !== emailLower) continue;
      if (activo !== true) {
        // Alerta de acceso con cuenta desactivada (máximo 1 email/hora por usuario)
        Logger.log('ALERTA: Usuario desactivado intentó acceder: ' + email + ' [' + new Date().toISOString() + ']');
        try {
          const alertKey = 'baja_alerta_' + emailLower.replace(/[^a-z0-9]/g, '').slice(-20);
          const alertCache = CacheService.getScriptCache();
          if (!alertCache.get(alertKey)) {
            enviarNotificacion_(
              CONFIG.EMAIL_TO[0],
              'ALERTA: Acceso de usuario desactivado — Sistema SEA',
              'El usuario ' + email + ' intentó acceder al sistema pero su cuenta está marcada como INACTIVA.\n' +
              'Fecha: ' + new Date().toISOString() + '\n\n' +
              'Si esta persona ya no trabaja en la empresa, no se requiere acción adicional.\n' +
              'Si fue un error, activa la cuenta en la hoja USUARIOS_AUTORIZADOS.\n\n' +
              'Sistema SEA — Ejecutiva Ambiental',
              {}
            );
            alertCache.put(alertKey, '1', 3600); // silencio de 1 hora para no saturar emails
          }
        } catch (e) { /* no interrumpir el flujo de autenticación */ }
        return false;
      }

      // Si hay columna para este módulo, verificar acceso
      if (moduloCol >= 0) {
        return data[i][moduloCol] === true;
      }
      return true; // sin columna de módulo → permitir
    }
    return false; // email no encontrado

  } catch (e) {
    Logger.log('verificarUsuarioAutorizado_ error: ' + e.message);
    return false;
  }
}

// ── crearHojaUsuarios ─────────────────────────────────────────────────────
/**
 * EJECUTAR UNA VEZ desde el editor de GAS (menú Ejecutar → crearHojaUsuarios).
 * Crea (o recrea) la hoja USUARIOS_AUTORIZADOS con las columnas correctas
 * y los 4 usuarios autorizados pre-cargados.
 *
 * Si la hoja ya existe, la elimina y la recrea para garantizar columnas actualizadas.
 */
function crearHojaUsuarios() {
  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);

  // Eliminar hoja existente si hay
  const existing = ss.getSheetByName(CONFIG.SHEET_USUARIOS);
  if (existing) {
    ss.deleteSheet(existing);
    Logger.log('Hoja anterior eliminada.');
  }

  // Crear nueva hoja
  const sheet = ss.insertSheet(CONFIG.SHEET_USUARIOS);

  // Encabezados — SEADB | SEAOT | SEAINF controlan acceso por módulo
  const headers = ['Email', 'Nombre', 'Rol', 'Activo (TRUE/FALSE)', 'Fecha Alta', 'SEADB', 'SEAOT', 'SEAINF', 'Notas'];
  sheet.appendRow(headers);

  // Usuarios autorizados iniciales (todos los módulos activos)
  const hoy = new Date();
  sheet.appendRow(['eduwin.ejecutiva@gmail.com',       'Administrador',        'admin',             true, hoy, true, true, true, '']);
  sheet.appendRow(['aclientes.ejecutiva@gmail.com',    'Operador A Clientes',  'operador',          true, hoy, true, true, true, '']);
  sheet.appendRow(['operaciones.ejecutivamx@gmail.com','Operador Operaciones', 'operador',          true, hoy, true, true, true, '']);
  sheet.appendRow(['calidad.ejecutivamx@gmail.com',    'Aux. Operador Calidad','auxiliar_operador', true, hoy, true, true, true, '']);

  // Formato encabezado
  const headerRange = sheet.getRange(1, 1, 1, headers.length);
  headerRange.setFontWeight('bold').setBackground('#1a73e8').setFontColor('#ffffff');
  sheet.setFrozenRows(1);

  // Ajustar ancho de columnas
  sheet.setColumnWidth(1, 280); // Email
  sheet.setColumnWidth(2, 200); // Nombre
  sheet.setColumnWidth(5, 120); // Fecha Alta

  Logger.log('✅ Hoja ' + CONFIG.SHEET_USUARIOS + ' creada con 4 usuarios.');
  Logger.log('   Para agregar/desactivar usuarios: edita directamente la hoja.');
  Logger.log('   Columnas SEADB/SEAOT/SEAINF: TRUE = acceso permitido, FALSE = bloqueado.');
  Logger.log('   El GAS refresca permisos en máximo 10 minutos (cache).');
}

// =========================================================================
// SETUP — Inicialización del Spreadsheet
// =========================================================================
/**
 * setupSheets()
 *
 * Crea todas las hojas necesarias para el sistema SEA si no existen.
 * Ejecutar UNA VEZ desde el editor de GAS (menú Ejecutar → setupSheets)
 * al desplegar el sistema en un Spreadsheet nuevo.
 *
 * Hojas que crea / verifica:
 *   1. CLIENTES_MAESTRO   — registro maestro de clientes y sucursales
 *   2. ORDENES_TRABAJO    — órdenes de trabajo (OTs)
 *   3. USUARIOS_AUTORIZADOS — control de acceso por módulo
 *   4. AUDITORIA          — log de cambios (se auto-crea al primer cambio,
 *                           pero aquí se puede precrear con formato)
 *
 * Las hojas ya existentes NO se tocan ni se eliminan.
 */
function setupSheets() {
  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  const headerStyle = (range) => range
    .setFontWeight('bold')
    .setBackground(CONFIG.COLUMNS ? '#1e5a3e' : '#1a73e8') // verde corporativo
    .setFontColor('#ffffff')
    .setFrozenRows(1);

  // ── 1. CLIENTES_MAESTRO ────────────────────────────────────────────────
  if (!ss.getSheetByName(CONFIG.SHEET_CLIENTES)) {
    const s = ss.insertSheet(CONFIG.SHEET_CLIENTES);
    const headers = [
      'Fecha Registro', 'Razón Social', 'Sucursal', 'RFC',
      'Representante Legal', 'Dirección Evaluación', 'Teléfono Empresa',
      'Contacto (Solicitante)', 'Email Contacto', 'Giro / Actividad',
      'Registro Patronal', 'Capacidad Instalada', 'Capacidad Operación',
      'Días / Turnos', 'Aplica NOM-020', 'Requiere PIPC',
      'Nombre quien Atiende', 'Teléfono quien Atiende',
      'A quien se dirige informe', 'Puesto a quien se dirige',
      'Link Drive', 'Asesor / Consultor'
    ];
    s.appendRow(headers);
    headerStyle(s.getRange(1, 1, 1, headers.length));
    s.setColumnWidth(2, 220); s.setColumnWidth(3, 160); s.setColumnWidth(4, 140);
    s.setColumnWidth(5, 200); s.setColumnWidth(6, 260); s.setColumnWidth(9, 220);
    Logger.log('✅ Hoja ' + CONFIG.SHEET_CLIENTES + ' creada.');
  } else {
    Logger.log('ℹ️  Hoja ' + CONFIG.SHEET_CLIENTES + ' ya existe — sin cambios.');
  }

  // ── 2. ORDENES_TRABAJO ─────────────────────────────────────────────────
  if (!ss.getSheetByName(CONFIG.SHEET_OT)) {
    const s = ss.insertSheet(CONFIG.SHEET_OT);
    // Contrato vigente A-Q. Esta función sólo crea una hoja inexistente:
    // nunca modifica, migra ni reordena una hoja productiva existente.
    const headers = [
      'Fecha Alta', 'OT Folio', 'Tipo Orden', 'NOM / Servicio',
      'Cliente Inicial (Razón Social)', 'Cliente Final (Sucursal)', 'RFC',
      'Personal Asignado', 'Fecha Visita', 'Fecha Entrega Límite',
      'Fecha Real Entrega', 'Estatus (Externo SEADB)', 'Link Drive',
      'Observaciones', 'Fecha Pausa', 'Motivo Pausa', 'Fecha Info Completa'
    ];
    s.appendRow(headers);
    headerStyle(s.getRange(1, 1, 1, headers.length));
    s.setColumnWidth(2, 130); s.setColumnWidth(6, 220); s.setColumnWidth(7, 180);
    s.setColumnWidth(9, 160); s.setColumnWidth(14, 280);
    Logger.log('✅ Hoja ' + CONFIG.SHEET_OT + ' creada.');
  } else {
    Logger.log('ℹ️  Hoja ' + CONFIG.SHEET_OT + ' ya existe — sin cambios.');
  }

  // ── 3. USUARIOS_AUTORIZADOS ────────────────────────────────────────────
  if (!ss.getSheetByName(CONFIG.SHEET_USUARIOS)) {
    crearHojaUsuarios(); // reutiliza la función existente que ya tiene usuarios iniciales
  } else {
    Logger.log('ℹ️  Hoja ' + CONFIG.SHEET_USUARIOS + ' ya existe — sin cambios.');
  }

  // ── 4. AUDITORIA ───────────────────────────────────────────────────────
  if (!ss.getSheetByName(CONFIG.SHEET_AUDITORIA)) {
    const s = ss.insertSheet(CONFIG.SHEET_AUDITORIA);
    const headers = ['Timestamp', 'Usuario', 'Accion', 'OT', 'Campo', 'Valor_Anterior', 'Valor_Nuevo'];
    s.appendRow(headers);
    const auditHeaderRange = s.getRange(1, 1, 1, headers.length);
    auditHeaderRange.setFontWeight('bold').setBackground('#1a73e8').setFontColor('#ffffff');
    s.setFrozenRows(1);
    s.setColumnWidth(1, 180); s.setColumnWidth(2, 220);
    Logger.log('✅ Hoja ' + CONFIG.SHEET_AUDITORIA + ' creada.');
  } else {
    Logger.log('ℹ️  Hoja ' + CONFIG.SHEET_AUDITORIA + ' ya existe — sin cambios.');
  }

  Logger.log('');
  Logger.log('=== setupSheets() completado ===');
  Logger.log('Hojas verificadas: ' + [CONFIG.SHEET_CLIENTES, CONFIG.SHEET_OT, CONFIG.SHEET_USUARIOS, CONFIG.SHEET_AUDITORIA].join(', '));
}

// ── verificarRecaptcha_ ───────────────────────────────────────────────────
/**
 * Verifica un token de reCAPTCHA Enterprise con la API de GCP.
 * Requiere tres Script Properties:
 *   RECAPTCHA_API_KEY  → API Key de GCP (restringida a reCAPTCHA Enterprise API)
 *   GCP_PROJECT_ID     → ID del proyecto GCP
 *   RECAPTCHA_SITE_KEY → Site Key pública (misma que en el frontend)
 * @param {string} rcToken  token enviado por el frontend
 * @param {number} minScore mínimo aceptable (0.0–1.0). Default 0.5
 * @returns {boolean}
 */
function verificarRecaptcha_(rcToken, minScore) {
  if (!rcToken || typeof rcToken !== 'string' || rcToken.length < 20) return false;

  const props    = PropertiesService.getScriptProperties();
  const API_KEY  = props.getProperty('RECAPTCHA_API_KEY');
  const PROJ_ID  = props.getProperty('GCP_PROJECT_ID');
  const SITE_KEY = props.getProperty('RECAPTCHA_SITE_KEY');

  if (!API_KEY || !PROJ_ID || !SITE_KEY) {
    Logger.log('reCAPTCHA Enterprise: faltan Script Properties (RECAPTCHA_API_KEY, GCP_PROJECT_ID, RECAPTCHA_SITE_KEY).');
    return false;
  }

  try {
    const url  = 'https://recaptchaenterprise.googleapis.com/v1/projects/' + PROJ_ID + '/assessments?key=' + API_KEY;
    const resp = UrlFetchApp.fetch(url, {
      method: 'post',
      contentType: 'application/json',
      payload: JSON.stringify({
        event: { token: rcToken, siteKey: SITE_KEY, expectedAction: 'sea_portal_submit' }
      }),
      muteHttpExceptions: true
    });
    if (resp.getResponseCode() !== 200) {
      Logger.log('reCAPTCHA Enterprise HTTP ' + resp.getResponseCode() + ': ' + resp.getContentText());
      return false;
    }
    const r         = JSON.parse(resp.getContentText());
    const tp        = r.tokenProperties || {};
    const valid     = tp.valid === true;
    const score     = (r.riskAnalysis && r.riskAnalysis.score) || 0;
    const threshold = (typeof minScore === 'number') ? minScore : 0.5;
    // El token debe venir de la acción de los portales; Google sólo informa
    // la acción, no la rechaza por sí mismo.
    const accionOk  = tp.action === 'sea_portal_submit';
    // RECAPTCHA_HOSTNAMES (opcional): dominios permitidos separados por coma,
    // p. ej. "yoeduwin.github.io,registro.midominio.com".
    const hosts     = String(props.getProperty('RECAPTCHA_HOSTNAMES') || '')
      .split(',').map(h => h.trim().toLowerCase()).filter(Boolean);
    const hostOk    = !hosts.length || hosts.indexOf(String(tp.hostname || '').toLowerCase()) !== -1;
    Logger.log('reCAPTCHA Enterprise: valid=' + valid + ' score=' + score + ' action=' + tp.action + ' hostname=' + tp.hostname);
    return valid && accionOk && hostOk && score >= threshold;

  } catch (e) {
    Logger.log('verificarRecaptcha_ error: ' + e.message);
    return false;
  }
}

// ── respuestaNoAutorizado_ ────────────────────────────────────────────────
function respuestaNoAutorizado_(detalle) {
  return ContentService
    .createTextOutput(JSON.stringify({
      success: false,
      error: 'AUTH_REQUIRED',
      message: detalle || 'Autenticación requerida. Por favor inicia sesión.'
    }))
    .setMimeType(ContentService.MimeType.JSON);
}

// ── verificarAcceso_ ──────────────────────────────────────────────────────
/**
 * Punto único de verificación de acceso para doGet y doPost.
 * Retorna null si el acceso es válido, o una respuesta de error si no.
 *
 * @param {string} action  nombre de la acción
 * @param {string|null} idToken  token Google (puede ser null)
 * @param {string|null} rcToken  token reCAPTCHA (puede ser null)
 * @returns {GoogleAppsScript.Content.TextOutput|null}
 */
function verificarAcceso_(action, idToken, rcToken) {
  const mode = AUTH_MODE[action];

  if (!mode) {
    // Acción no registrada → denegar por defecto
    return respuestaNoAutorizado_('Acción no autorizada.');
  }

  if (mode === 'GOOGLE' || mode === 'EITHER') {
    if (idToken) {
      const usuario = verificarIdToken_(idToken);
      if (!usuario) return respuestaNoAutorizado_('Token de sesión inválido o expirado.');
      const modulo = ACTION_MODULE[action] || '';
      if (!verificarUsuarioAutorizado_(usuario.email, modulo)) {
        return respuestaNoAutorizado_('Tu cuenta (' + usuario.email + ') no tiene acceso a este módulo.');
      }
      return null; // ✅ acceso permitido
    }
    if (mode === 'GOOGLE') {
      return respuestaNoAutorizado_('Se requiere iniciar sesión con Google.');
    }
    // Si mode === 'EITHER', intentar con reCAPTCHA
  }

  if (mode === 'RECAPTCHA' || mode === 'EITHER') {
    if (rcToken) {
      if (!verificarRecaptcha_(rcToken)) {
        return respuestaNoAutorizado_('Verificación de seguridad fallida. Intenta de nuevo.');
      }
      return null; // ✅ acceso permitido
    }
    return respuestaNoAutorizado_('Token de seguridad faltante. Recarga la página.');
  }

  return respuestaNoAutorizado_('Método de autenticación no soportado.');
}

// =========================================================================
// ENDPOINTS PRINCIPALES
// =========================================================================
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    const data = JSON.parse(e.postData.contents);
    const action = data.action;
    // Banderas internas de pruebas: nunca se aceptan desde una petición HTTP.
    // Los tests llaman las funciones directamente y no pasan por doPost.
    delete data._skipEmail;

    // ── Verificar autenticación antes de cualquier operación ──────────────
    const idToken = data.id_token || null;
    const rcToken = data.recaptcha_token || null;
    const authError = verificarAcceso_(action, idToken, rcToken);
    if (authError) return authError;

    // Obtener email del usuario para trazabilidad (cacheado, bajo costo)
    const _usuario = idToken ? ((verificarIdToken_(idToken) || {}).email || 'desconocido') : 'portal_publico';

    switch(action) {
      case 'registrarCliente': return output_(fase1_RegistrarCliente(data));
      case 'registrarOT': return output_(fase2_RegistrarOT(data));
      case 'getSiguienteFolioOT': return output_(getSiguienteFolioOT_(data));
      case 'createExpediente': return output_(fase3_CrearExpediente(data));
      case 'addFilesToExpediente': return output_(fase3_AddFilesToExpediente(data));
      case 'updateEstatus': return output_(updateEstatusSafe_(data, _usuario));
      case 'pausarOT': return output_(pausarOT_(data, _usuario));
      case 'reanudarOT': return output_(reanudarOT_(data, _usuario));
      case 'listarOTsGestion': return output_(listarOTsGestion_());
      case 'cancelarOT': return output_(cancelarOT_(data, _usuario));
      case 'reprogramarOT': return output_(reprogramarOT_(data, _usuario));
      case 'verificarFolioOT': return output_(verificarFolioOT_(data));
      case 'prepararEnvioOT': return output_(prepararEnvioOT_(data));
      case 'enviarOT': return output_(enviarOT_(data, _usuario));
      case 'updateEstatusInforme': return output_(updateEstatusInformeSafe_(data, _usuario));
      case 'updateResponsable': return output_(updateResponsableSafe_(data, _usuario));
      // Acciones GET migradas a POST para mantener token fuera de la URL (B-03)
      case 'verificarAcceso': {
        const u = verificarIdToken_(idToken || '');
        const mod = data.modulo || '';
        const ok = u && verificarUsuarioAutorizado_(u.email, mod);
        return output_({ success: !!ok, email: u ? u.email : '' });
      }
      // Con id_token (ya verificado arriba) la petición es interna; sin él, viene de un portal público.
      case 'buscarClienteRFC': return output_(idToken ? fase2_BuscarClienteRFC(data.rfc) : fase2_BuscarClienteRFCPublico_(data.rfc));
      case 'buscarClienteNombre': return output_(fase2_BuscarClienteNombre(data.nombre));
      case 'resolverCarpetaCliente': return output_(fase2_ResolverCarpetaCliente_(data.rfc, data.sucursal, data.razon_social || data.cliente));
      case 'getCambiosPendientes': return output_(getCambiosPendientes_());
      case 'resolverCambioPendiente': return output_(resolverCambioPendiente_(data, _usuario));
      case 'resolverCambiosCliente': return output_(resolverCambiosCliente_(data, _usuario));
      case 'getTablero': return output_(fase4_GetTablero());
      case 'getTableroInf': return output_(fase4_GetTableroInf());
      case 'getOrdenes': return output_(getOrdenesSafe_());
      case 'getInformes': return output_(getInformesSafe_());
      case 'getConsecutivo': return output_(getConsecutivoSafe_(data));
      case 'updateRespInf': return output_(updateResponsableInformeSafe_(data, _usuario));
      case 'getRenovaciones': return output_(getRenovaciones());
      case 'getInformesEnviados': return output_(getInformesEnviados_());
      case 'listarClientesBajas': return output_(listarClientesBajas_(_usuario));
      case 'solicitarBajaCliente': return output_(solicitarBajaCliente_(data, _usuario));
      case 'solicitarReactivacionCliente': return output_(solicitarReactivacionCliente_(data, _usuario));
      case 'resolverBajaCliente': return output_(resolverBajaCliente_(data, _usuario));
      case 'obtenerFichaCliente': return output_(obtenerFichaCliente_(data));
      case 'solicitarModificacionCliente': return output_(solicitarModificacionCliente_(data, _usuario));
      default: return output_({ success: false, error: 'Acción POST no reconocida.' });
    }
  } catch (err) {
    Logger.log('ERROR doPost [' + new Date().toISOString() + ']: ' + err.message + '\n' + (err.stack || ''));
    return output_({ success: false, error: 'Error en el servidor. Código: ERR-' + Date.now() });
  } finally {
    lock.releaseLock();
  }
}
function doGet(e) {
  if (!e || !e.parameter || !e.parameter.action) return ContentService.createTextOutput("API Ejecutiva Ambiental v3.0 - Multi-Sucursal Activa");
  const action = e.parameter.action;

  // ── Verificar autenticación ──────────────────────────────────────────────
  const idToken = e.parameter.id_token || null;
  const rcToken = e.parameter.recaptcha_token || null;
  const authError = verificarAcceso_(action, idToken, rcToken);
  if (authError) return authError;

  try {
    switch(action) {
      case 'verificarAcceso': {
        const u = verificarIdToken_(e.parameter.id_token || '');
        const mod = e.parameter.modulo || '';
        const ok = u && verificarUsuarioAutorizado_(u.email, mod);
        return output_({ success: !!ok, email: u ? u.email : '' });
      }
      case 'buscarClienteRFC': return output_(idToken ? fase2_BuscarClienteRFC(e.parameter.rfc) : fase2_BuscarClienteRFCPublico_(e.parameter.rfc));
      case 'buscarClienteNombre': return output_(fase2_BuscarClienteNombre(e.parameter.nombre));
      case 'resolverCarpetaCliente': return output_(fase2_ResolverCarpetaCliente_(e.parameter.rfc, e.parameter.sucursal, e.parameter.razon_social || e.parameter.cliente));
      case 'getSiguienteFolioOT': return output_(getSiguienteFolioOT_(e.parameter));
      case 'getTablero': return output_(fase4_GetTablero());
      case 'getTableroInf': return output_(fase4_GetTableroInf());
      case 'getOrdenes': return output_(getOrdenesSafe_());
      case 'getInformes': return output_(getInformesSafe_());
      case 'getConsecutivo': return output_(getConsecutivoSafe_(e.parameter));
      case 'getRenovaciones': return output_(getRenovaciones());
      case 'getInformesEnviados': return output_(getInformesEnviados_());
      default: return output_({ success: false, error: 'Acción GET no reconocida.' });
    }
  } catch (err) {
    Logger.log('ERROR doGet [' + new Date().toISOString() + ']: ' + err.message);
    return output_({ success: false, error: 'Error en el servidor. Código: ERR-' + Date.now() });
  }
}
// =========================================================================
// FASE 1: REGISTRO CLIENTE (22 Columnas; contrato existente)
// =========================================================================
function fase1_RegistrarCliente(data) {
  let logEntries = [];
  function addLog(message) { logEntries.push(`[${new Date().toISOString()}] ${message}`); Logger.log(message); }
  try {
    addLog('=== INICIO PROCESO MULTI-SUCURSAL ===');
    // Validar campos requeridos
    if (!data.razon_social || !String(data.razon_social).trim()) {
      return { success: false, error: 'El campo Razón Social es obligatorio.' };
    }
    const folderRaiz = DriveApp.getFolderById(CONFIG.FOLDER_ID);
    const rfcClean = (data.rfc || 'SIN_RFC').toUpperCase().trim();
    // Validar formato de RFC
    if (!validarRFC_(rfcClean)) {
      return { success: false, error: 'RFC inválido: "' + rfcClean + '". Formato requerido: 12 o 13 caracteres alfanuméricos (ej: XAXX010101000).' };
    }

    // Preflight de sólo lectura: si el contrato existente no está disponible,
    // se detiene antes de crear carpetas o archivos.
    const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
    const sheet = ss.getSheetByName(CONFIG.SHEET_CLIENTES);
    if (!sheet || sheet.getMaxColumns() < 22) {
      return { success: false, error: 'CLIENTES_MAESTRO no cumple el contrato existente de 22 campos. No se modificó Excel ni Drive.' };
    }

    const companyClean = cleanCompanyName(data.razon_social || 'Cliente');
    // Sin espacios al inicio ni al final: una sucursal capturada con espacio
    // final creaba una carpeta que después ya no coincidía con la búsqueda.
    const branchClean = sanitizeFileName(String(data.sucursal || '').trim() || 'Matriz');
    // Para BUSCAR carpeta y fila existentes se usa el valor original: el
    // recortado y truncado puede no coincidir con carpetas históricas.
    // branchClean sólo se usa para nombrar lo que se crea.
    const sucursalOriginal = data.sucursal || 'Matriz';
    const timestamp = Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'yyMMdd');
    const esPaic = String((data && data.portal_origen) || '').toUpperCase() === 'PAIC';

    // PAIC es el mismo alta/actualización de cliente-sucursal que SEAPD; lo único
    // propio del portal es que el acuse va al asesor, no al cliente final.
    if (esPaic) {
      if (!String(data.correo_acuse || '').trim()) {
        return { success: false, error: 'El correo del asesor/intermediario es obligatorio en PAIC.' };
      }
      if (['si','no'].indexOf(String(data.aplica_nom020 || '').toLowerCase()) === -1) {
        return { success: false, error: 'Indique si este registro requiere NOM-020.' };
      }
    }

    // 0. ¿Ya existe esta sucursal en el maestro? Entonces su carpeta es la que
    // tiene registrada: así un cliente SIN_RFC cuya razón social se cambió
    // (aprobada en SEAOT) no termina con otra carpeta ni pierde su historial.
    const allData = sheet.getDataRange().getValues();
    const rowIndex = buscarFilaClienteExistente_(allData, rfcClean, sucursalOriginal, data.razon_social);
    let carpetaCliente = null;
    if (rowIndex > -1) {
      const registrada = getFolderByDriveLinkSafe_(allData[rowIndex - 1][CL.LINK_DRIVE]);
      if (registrada && !(typeof registrada.isTrashed === 'function' && registrada.isTrashed())) {
        carpetaCliente = registrada;
        addLog(`Carpeta registrada en el maestro: ${registrada.getName()}`);
      }
    }

    // 1. LÓGICA DE CARPETA PADRE (Empresa)
    // El RFC es la identidad estable. Si la razón social cambió, reutilizamos la
    // carpeta existente del RFC y no fragmentamos el historial en otra carpeta.
    const parentFolderName = `${rfcClean} - ${companyClean}`;
    let parentFolder = null;
    if (!carpetaCliente) {
      const pIter = folderRaiz.getFoldersByName(parentFolderName);
      if (pIter.hasNext()) {
        parentFolder = pIter.next();
        addLog(`Carpeta Padre encontrada: ${parentFolderName}`);
      } else if (canReuseParentByRfc_(rfcClean)) {
        // SIN_RFC es un centinela compartido, no una identidad estable. Para ese
        // caso sólo se reutiliza la coincidencia exacta RFC+empresa.
        const allParents = folderRaiz.getFolders();
        while (allParents.hasNext()) {
          const candidate = allParents.next();
          if (isParentFolderForRfc_(candidate.getName(), rfcClean)) {
            parentFolder = candidate;
            addLog(`Carpeta Padre reutilizada por RFC: ${candidate.getName()}`);
            break;
          }
        }
      }
      if (!parentFolder) {
        parentFolder = folderRaiz.createFolder(parentFolderName);
        addLog(`Carpeta Padre creada: ${parentFolderName}`);
      }

      // 2. LÓGICA DE CARPETA HIJO (Sucursal)
      carpetaCliente = buscarSubcarpetaSucursal_(parentFolder, sucursalOriginal);
      if (carpetaCliente) {
        addLog(`Carpeta Sucursal encontrada: ${carpetaCliente.getName()}`);
      } else {
        carpetaCliente = parentFolder.createFolder(branchClean);
        addLog(`Carpeta Sucursal creada: ${branchClean}`);
      }
      // SIN_RFC: la carpeta encontrada por nombre puede ser de un cliente que
      // después cambió su razón social. Un cliente nuevo no la comparte.
      if (rfcClean === 'SIN_RFC' && carpetaAsignadaEnMaestro_(allData, carpetaCliente.getId())) {
        const nombreAparte = `${parentFolderName} (${timestamp})`;
        carpetaCliente = folderRaiz.createFolder(nombreAparte).createFolder(branchClean);
        addLog(`La carpeta ya es de otro cliente; se creó ${nombreAparte}/${branchClean}`);
      }
    }

    // 3. Perfil del cliente. No movemos archivos históricos: sólo las nuevas
    // cargas se organizan en /Sucursal/01_Cliente.
    let carpetaPerfil;
    const perfilIter = carpetaCliente.getFoldersByName('01_Cliente');
    carpetaPerfil = perfilIter.hasNext() ? perfilIter.next() : carpetaCliente.createFolder('01_Cliente');
    const processedFiles = guardarArchivos(data, carpetaPerfil, addLog);

    // 4. REGISTRAR O ACTUALIZAR EN CLIENTES_MAESTRO (22 Columnas)
    const rowData = construirFilaCliente_(data, carpetaCliente.getUrl());
    // En PAIC, nombre_solicitante es el asesor que envía, no el contacto del
    // cliente: al actualizar una sucursal no debe tocar ese campo del maestro.
    if (esPaic && rowIndex > -1) rowData[CL.SOLICITANTE] = '';

    // Los portales son públicos: en una sucursal existente, un campo vacío
    // conserva lo registrado y los campos críticos no se sobrescriben, se
    // envían a aprobación interna (CAMBIOS_PENDIENTES).
    let filaFinal = rowData;
    let pendientes = [];
    if (rowIndex > -1) {
      const fusion = fusionarActualizacionPublica_(allData[rowIndex - 1], rowData);
      filaFinal = fusion.fila;
      pendientes = fusion.pendientes;
    }
    const dataEfectiva = datosDesdeFilaCliente_(data, filaFinal);
    // El perfil y los correos de PAIC identifican al asesor que hizo este envío.
    if (esPaic) dataEfectiva.nombre_solicitante = data.nombre_solicitante;
    const sheetUrl = generarPerfilSheet(dataEfectiva, carpetaPerfil, companyClean, branchClean, timestamp, addLog);

    const filaSegura = filaFinal.map(textoSeguroSheet_);
    if (rowIndex > -1) {
      sheet.getRange(rowIndex, 1, 1, filaSegura.length).setValues([filaSegura]);
      addLog(`Registro actualizado en la fila ${rowIndex}`);
    } else {
      sheet.appendRow(filaSegura);
      addLog('Nuevo registro agregado en BD.');
    }
    if (pendientes.length) {
      registrarCambiosPendientes_(dataEfectiva, pendientes, esPaic ? 'PAIC' : 'SEAPD', data);
      addLog(`Cambios críticos enviados a aprobación: ${pendientes.map(p => p.campo).join(', ')}`);
    }

    // 5. Enviar correo de notificación (omitir si _skipEmail está activo, p.ej. en tests;
    // doPost elimina esa bandera de cualquier petición HTTP)
    if (!data._skipEmail) {
      const emailResult = enviarNotificacionRobusta(dataEfectiva, processedFiles, carpetaCliente, sheetUrl, addLog);
      if (emailResult && !emailResult.success) {
        addLog('WARNING: Email no enviado: ' + (emailResult.error || 'error desconocido'));
      }
      if (pendientes.length) {
        try { notificarCambiosPendientes_(dataEfectiva, pendientes, esPaic ? 'PAIC' : 'SEAPD'); }
        catch (eAviso) { addLog('WARNING: aviso de cambios pendientes no enviado: ' + eAviso.message); }
      }
    }
    guardarLogEnDrive(carpetaPerfil, logEntries, data);
    // La respuesta va a un portal público: no incluye la liga de Drive del cliente.
    return {
      success: true,
      message: 'Registro/Actualización exitosa',
      files: processedFiles.length,
      actualizado: rowIndex > -1,
      cambiosEnRevision: pendientes.map(p => p.etiqueta)
    };
  } catch (error) {
    try { enviarEmailEmergencia(error, logEntries); } catch (e4) {}
    return { success: false, error: error.toString() };
  }
}
// =========================================================================
// REGISTRO PÚBLICO: FUSIÓN SEGURA Y CAMBIOS PENDIENTES
// =========================================================================
// PAIC y SEAPD son portales públicos protegidos sólo con reCAPTCHA, que no
// acredita quién envía. Por eso, sobre una sucursal existente:
//   - un campo vacío conserva el valor registrado;
//   - los campos no críticos se actualizan directo;
//   - los campos críticos (a dónde llegan los informes y quién representa al
//     cliente) no se sobrescriben: quedan en CAMBIOS_PENDIENTES hasta que un
//     usuario interno los aprueba desde SEAOT, y se avisa al correo registrado.
// RFC y sucursal son la llave del registro y nunca se modifican por esta vía.
// NOM-020 y PIPC no están aquí a propósito: sólo indican qué documentos acompañan
// este registro (van al perfil, a los correos y a la carpeta), no son datos del
// cliente y no se guardan en CLIENTES_MAESTRO.
const CAMPOS_CLIENTE_PORTAL_ = [
  { campo: 'razon_social',         col: CL.RAZON_SOCIAL,      etiqueta: 'Razón social',                 critico: true },
  { campo: 'representante_legal',  col: CL.REPRESENTANTE,     etiqueta: 'Representante legal',          critico: true },
  { campo: 'direccion_evaluacion', col: CL.DIRECCION,         etiqueta: 'Dirección de evaluación' },
  { campo: 'telefono_empresa',     col: CL.TELEFONO,          etiqueta: 'Teléfono de la empresa',       critico: true },
  { campo: 'nombre_solicitante',   col: CL.SOLICITANTE,       etiqueta: 'Contacto (solicitante)',       critico: true },
  { campo: 'correo_informe',       col: CL.CORREO,            etiqueta: 'Correo para informes',         critico: true },
  { campo: 'giro',                 col: CL.GIRO,              etiqueta: 'Giro' },
  { campo: 'registro_patronal',    col: CL.REGISTRO_PATRONAL, etiqueta: 'Registro patronal' },
  { campo: 'capacidad_instalada',  col: CL.CAP_INSTALADA,     etiqueta: 'Capacidad instalada' },
  { campo: 'capacidad_operacion',  col: CL.CAP_OPERACION,     etiqueta: 'Capacidad de operación' },
  { campo: 'dias_turnos_horarios', col: CL.DIAS_TURNOS,       etiqueta: 'Días, turnos y horarios' },
  { campo: 'responsable',          col: CL.RESPONSABLE,       etiqueta: 'Responsable que atiende' },
  { campo: 'telefono_responsable', col: CL.TEL_RESPONSABLE,   etiqueta: 'Teléfono del responsable' },
  { campo: 'nombre_dirigido',      col: CL.NOMBRE_DIRIGIDO,   etiqueta: 'A quién se dirige el informe' },
  { campo: 'puesto_dirigido',      col: CL.PUESTO_DIRIGIDO,   etiqueta: 'Puesto a quién se dirige' },
  { campo: 'asesor_consultor',     col: CL.ASESOR_CONSULTOR,  etiqueta: 'Asesor / consultor' }
];
const COLUMNAS_CLIENTES_ = 22;

// Evita que un texto enviado por un portal se guarde como fórmula en Sheets.
// El apóstrofo inicial fuerza texto literal y Sheets no lo muestra.
function textoSeguroSheet_(valor) {
  if (typeof valor !== 'string') return valor;
  return /^[=+\-@\t\r]/.test(valor) ? "'" + valor : valor;
}

function normalizarValorCliente_(valor) {
  return String(valor == null ? '' : valor).trim().replace(/\s+/g, ' ').toUpperCase();
}

// Arma la fila de 22 columnas con lo enviado.
function construirFilaCliente_(data, linkDrive) {
  const fila = new Array(COLUMNAS_CLIENTES_).fill('');
  fila[CL.FECHA_REGISTRO] = Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'dd/MM/yyyy HH:mm:ss');
  fila[CL.SUCURSAL] = String(data.sucursal || '');
  fila[CL.RFC] = String(data.rfc || '');
  CAMPOS_CLIENTE_PORTAL_.forEach(c => {
    const v = data[c.campo];
    fila[c.col] = String(v == null ? '' : v).trim();
  });
  fila[CL.LINK_DRIVE] = linkDrive || '';
  return fila;
}

// Devuelve la fila (1-based) más reciente de la misma sucursal, o -1.
// SIN_RFC es un centinela compartido: además exige la misma razón social.
function buscarFilaClienteExistente_(allData, rfcClean, branchClean, razonSocial) {
  const razon = normalizarValorCliente_(razonSocial);
  for (let i = allData.length - 1; i >= 1; i--) {
    if (String(allData[i][CL.RFC]).toUpperCase().trim() !== rfcClean) continue;
    if (!mismaSucursal_(allData[i][CL.SUCURSAL], branchClean)) continue;
    if (rfcClean === 'SIN_RFC' && normalizarValorCliente_(allData[i][CL.RAZON_SOCIAL]) !== razon) continue;
    return i + 1;
  }
  return -1;
}

// Aplica una actualización pública sobre la fila existente.
// @returns {{fila: Array, pendientes: Array<{campo, col, etiqueta, anterior, nuevo}>}}
function fusionarActualizacionPublica_(filaExistente, filaNueva) {
  const fila = filaExistente.slice(0, COLUMNAS_CLIENTES_);
  while (fila.length < COLUMNAS_CLIENTES_) fila.push('');
  fila[CL.FECHA_REGISTRO] = filaNueva[CL.FECHA_REGISTRO];
  if (filaNueva[CL.LINK_DRIVE]) fila[CL.LINK_DRIVE] = filaNueva[CL.LINK_DRIVE];
  const pendientes = [];
  CAMPOS_CLIENTE_PORTAL_.forEach(c => {
    const nuevo = String(filaNueva[c.col] == null ? '' : filaNueva[c.col]).trim();
    if (!nuevo) return;
    const anterior = fila[c.col];
    if (normalizarValorCliente_(anterior) === normalizarValorCliente_(nuevo)) return;
    if (c.critico) {
      pendientes.push({ campo: c.campo, col: c.col, etiqueta: c.etiqueta, anterior: String(anterior == null ? '' : anterior), nuevo: nuevo });
    } else {
      fila[c.col] = nuevo;
    }
  });
  return { fila: fila, pendientes: pendientes };
}

// Copia de `data` con los valores que realmente quedaron en el maestro, para
// que el perfil y los correos usen lo vigente y no lo enviado sin aprobar.
function datosDesdeFilaCliente_(data, fila) {
  const efectiva = Object.assign({}, data);
  efectiva.sucursal = String(fila[CL.SUCURSAL] == null ? '' : fila[CL.SUCURSAL]);
  efectiva.rfc = String(fila[CL.RFC] == null ? '' : fila[CL.RFC]);
  CAMPOS_CLIENTE_PORTAL_.forEach(c => {
    efectiva[c.campo] = fila[c.col] == null ? '' : String(fila[c.col]);
  });
  return efectiva;
}

function enmascararCorreo_(correo) {
  const c = String(correo || '').trim();
  const at = c.indexOf('@');
  if (at < 1) return '';
  const dominio = c.slice(at + 1);
  const punto = dominio.lastIndexOf('.');
  if (punto < 1) return c.charAt(0) + '•••@•••';
  return c.charAt(0) + '•••@' + dominio.charAt(0) + '•••' + dominio.slice(punto);
}

function enmascararTelefono_(telefono) {
  const digitos = String(telefono == null ? '' : telefono).replace(/\D/g, '');
  return digitos.length >= 4 ? '••• ' + digitos.slice(-4) : '';
}

// Vista pública de un RFC: sólo lo necesario para elegir la sucursal a actualizar.
function fase2_BuscarClienteRFCPublico_(rfcBuscado) {
  const rfc = String(rfcBuscado || '').toUpperCase().trim();
  if (!rfc || rfc === 'SIN_RFC' || !validarRFC_(rfc)) return { found: false };
  const completo = fase2_BuscarClienteRFC(rfc);
  if (!completo.found) return { found: false };
  return {
    found: true,
    razon_social: completo.razon_social,
    sucursales: completo.sucursales.map(s => ({
      sucursal:             s.sucursal,
      correo_informe_mask:  enmascararCorreo_(s.correo_informe),
      telefono_empresa_mask: enmascararTelefono_(s.telefono_empresa),
      en_expediente:        !!s.link_drive_cliente
    }))
  };
}

const CAMBIOS_HEADERS_ = ['ID', 'Fecha', 'RFC', 'Sucursal', 'Razón social', 'Campo', 'Etiqueta',
  'Valor anterior', 'Valor propuesto', 'Origen', 'Enviado por', 'Estatus', 'Resuelto por', 'Fecha resolución'];
const CC_ = { ID: 0, FECHA: 1, RFC: 2, SUCURSAL: 3, RAZON: 4, CAMPO: 5, ETIQUETA: 6, ANTERIOR: 7,
  PROPUESTO: 8, ORIGEN: 9, ENVIADO_POR: 10, ESTATUS: 11, RESUELTO_POR: 12, FECHA_RES: 13 };

function hojaCambiosPendientes_() {
  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  let sheet = ss.getSheetByName(CONFIG.SHEET_CAMBIOS);
  if (!sheet) {
    sheet = ss.insertSheet(CONFIG.SHEET_CAMBIOS);
    sheet.appendRow(CAMBIOS_HEADERS_);
    sheet.getRange(1, 1, 1, CAMBIOS_HEADERS_.length).setFontWeight('bold').setBackground('#1e5a3e').setFontColor('#ffffff');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function registrarCambiosPendientes_(dataEfectiva, pendientes, origen, dataEnviada) {
  const sheet = hojaCambiosPendientes_();
  const fecha = Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'dd/MM/yyyy HH:mm:ss');
  const enviadoPor = [dataEnviada.nombre_solicitante, dataEnviada.correo_acuse]
    .map(v => String(v || '').trim()).filter(Boolean).join(' · ');
  const filas = pendientes.map(p => [
    Utilities.getUuid(), fecha, dataEfectiva.rfc, dataEfectiva.sucursal, dataEfectiva.razon_social,
    p.campo, p.etiqueta, p.anterior, p.nuevo, origen, enviadoPor, 'PENDIENTE', '', ''
  ].map(textoSeguroSheet_));
  sheet.getRange(sheet.getLastRow() + 1, 1, filas.length, CAMBIOS_HEADERS_.length).setValues(filas);
}

// Aviso al equipo y al correo ya registrado. Al cliente no se le muestran los
// valores propuestos: si no pidió el cambio, sólo necesita saber que existe.
function notificarCambiosPendientes_(dataEfectiva, pendientes, origen) {
  const cliente = `${dataEfectiva.razon_social || '-'} / ${dataEfectiva.sucursal || '-'}`;
  const lista = pendientes.map(p => `- ${p.etiqueta}: "${p.anterior || '(vacío)'}" → "${p.nuevo}"`).join('\n');
  enviarNotificacion_(
    CONFIG.EMAIL_TO.join(','),
    `Cambios de cliente por aprobar · ${dataEfectiva.rfc || 'SIN RFC'}`,
    `Se recibió desde ${origen} una actualización de ${cliente} (RFC ${dataEfectiva.rfc || '-'}) con cambios en datos críticos.\n` +
    `No se aplicaron. Revíselos en SEAOT → "Cambios pendientes".\n\n${lista}`,
    {}
  );
  const correoRegistrado = String(dataEfectiva.correo_informe || '').trim();
  if (/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(correoRegistrado)) {
    enviarNotificacion_(
      correoRegistrado,
      `Solicitud de cambio de datos · ${CONFIG.COMPANY_NAME}`,
      `Recibimos una solicitud para modificar estos datos del registro de ${cliente}:\n\n` +
      pendientes.map(p => `- ${p.etiqueta}`).join('\n') +
      `\n\nLos cambios no se aplicarán hasta que nuestro equipo los confirme.\n` +
      `Si usted no hizo esta solicitud, avísenos en ${CONFIG.SUPPORT_EMAIL} o al ${CONFIG.SUPPORT_PHONE}.`,
      {}
    );
  }
}

function getCambiosPendientes_() {
  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  const sheet = ss.getSheetByName(CONFIG.SHEET_CAMBIOS);
  if (!sheet) return { success: true, cambios: [] };
  const values = sheet.getDataRange().getDisplayValues();
  const cambios = [];
  for (let i = 1; i < values.length; i++) {
    const r = values[i];
    if (r[CC_.ESTATUS] !== 'PENDIENTE') continue;
    cambios.push({
      id: r[CC_.ID], fecha: r[CC_.FECHA], rfc: r[CC_.RFC], sucursal: r[CC_.SUCURSAL],
      razon_social: r[CC_.RAZON], etiqueta: r[CC_.ETIQUETA], anterior: r[CC_.ANTERIOR],
      propuesto: r[CC_.PROPUESTO], origen: r[CC_.ORIGEN], enviado_por: r[CC_.ENVIADO_POR]
    });
  }
  return { success: true, cambios: cambios };
}

// Aprueba o rechaza un cambio y, si se aprobó, deja el Perfil de datos al día.
function resolverCambioPendiente_(data, usuario) {
  const r = resolverUnCambio_(data, usuario);
  if (!r.success) return r;
  return { success: true, perfil: r.aplicado ? actualizarPerfilVigente_([r.aplicado], usuario) : [] };
}

// Todos los cambios pendientes de un cliente de una vez: un solo perfil nuevo
// en lugar de uno por dato. Los que ya no aplican se informan y no detienen el resto.
function resolverCambiosCliente_(data, usuario) {
  const ids = (data && Array.isArray(data.ids) ? data.ids : []).map(v => String(v || '').trim()).filter(Boolean);
  const decision = String((data && data.decision) || '').toUpperCase();
  if (!ids.length || ids.length > 50 || ['APROBAR', 'RECHAZAR'].indexOf(decision) === -1) {
    return { success: false, error: 'Solicitud inválida: se requieren de 1 a 50 cambios y decisión APROBAR o RECHAZAR.' };
  }
  const aplicados = [];
  const errores = [];
  let resueltos = 0;
  ids.forEach(id => {
    const r = resolverUnCambio_({ id: id, decision: decision }, usuario);
    if (!r.success) { errores.push(r.error); return; }
    resueltos++;
    if (r.aplicado) aplicados.push(r.aplicado);
  });
  return {
    success: resueltos > 0, resueltos: resueltos, errores: errores,
    error: resueltos ? '' : errores.join(' '),
    perfil: aplicados.length ? actualizarPerfilVigente_(aplicados, usuario) : []
  };
}

function resolverUnCambio_(data, usuario) {
  const id = String((data && data.id) || '').trim();
  const decision = String((data && data.decision) || '').toUpperCase();
  if (!id || ['APROBAR', 'RECHAZAR'].indexOf(decision) === -1) {
    return { success: false, error: 'Solicitud inválida: se requiere id y decisión APROBAR o RECHAZAR.' };
  }
  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  const sheetCambios = ss.getSheetByName(CONFIG.SHEET_CAMBIOS);
  if (!sheetCambios) return { success: false, error: 'No hay cambios pendientes.' };
  const cambios = sheetCambios.getDataRange().getDisplayValues();
  let filaCambio = -1;
  for (let i = 1; i < cambios.length; i++) {
    if (cambios[i][CC_.ID] === id) { filaCambio = i; break; }
  }
  if (filaCambio === -1) return { success: false, error: 'Cambio no encontrado.' };
  const cambio = cambios[filaCambio];
  if (cambio[CC_.ESTATUS] !== 'PENDIENTE') return { success: false, error: 'Este cambio ya fue resuelto (' + cambio[CC_.ESTATUS] + ').' };

  const ref = cambio[CC_.RFC] + ' | ' + cambio[CC_.SUCURSAL];
  // Una modificación pedida desde SEADB la aprueba otra persona.
  if (decision === 'APROBAR' && esCambioDesdeSeadb_(cambio[CC_.ORIGEN]) &&
      String(cambio[CC_.ENVIADO_POR] || '').toLowerCase().trim() === String(usuario || '').toLowerCase().trim()) {
    return { success: false, error: 'No puedes aprobar una modificación que tú solicitaste. Pide a otra persona que la revise (o recházala para cancelarla).' };
  }
  let aplicado = null;
  if (decision === 'APROBAR') {
    const def = CAMPOS_CLIENTE_PORTAL_.filter(c => c.campo === cambio[CC_.CAMPO])[0];
    if (!def) return { success: false, error: 'Campo no reconocido: ' + cambio[CC_.CAMPO] };
    const sheetCl = ss.getSheetByName(CONFIG.SHEET_CLIENTES);
    const clientes = sheetCl.getDataRange().getValues();
    const rfc = String(cambio[CC_.RFC]).toUpperCase().trim();
    // Valor original, sin sanear: buscarFilaClienteExistente_ normaliza ambos lados igual.
    const fila = buscarFilaClienteExistente_(clientes, rfc, cambio[CC_.SUCURSAL], cambio[CC_.RAZON]);
    if (fila === -1) return { success: false, error: 'No se encontró la sucursal ' + ref + ' en el maestro.' };
    if (def.campo === 'razon_social' && rfc === 'SIN_RFC' && razonOcupadaSinRfc_(clientes, fila, cambio[CC_.SUCURSAL], cambio[CC_.PROPUESTO])) {
      return { success: false, error: ERROR_RAZON_OCUPADA_ };
    }
    const actual = clientes[fila - 1][def.col];
    // Si el valor registrado cambió desde que se envió la solicitud (p. ej. se
    // aprobó otra sobre el mismo campo), aprobarla pisaría el valor vigente.
    if (normalizarValorCliente_(actual) !== normalizarValorCliente_(cambio[CC_.ANTERIOR])) {
      marcarCambioResuelto_(sheetCambios, filaCambio, 'OBSOLETO', usuario);
      return { success: false, error: 'El valor registrado cambió desde que se envió esta solicitud; se marcó como obsoleta. Si aún aplica, el cliente debe enviarla de nuevo.' };
    }
    sheetCl.getRange(fila, def.col + 1).setValue(textoSeguroSheet_(cambio[CC_.PROPUESTO]));
    registrarAuditoria_(usuario, 'APROBAR_CAMBIO_CLIENTE', ref, def.etiqueta, actual, cambio[CC_.PROPUESTO]);
    aplicado = {
      campo: def.campo, etiqueta: def.etiqueta, anterior: String(actual == null ? '' : actual), nuevo: cambio[CC_.PROPUESTO],
      rfc: rfc, sucursal: String(cambio[CC_.SUCURSAL] || '').trim() || 'Matriz',
      razon_vigente: def.campo === 'razon_social' ? cambio[CC_.PROPUESTO] : String(clientes[fila - 1][CL.RAZON_SOCIAL] || ''),
      link_drive: String(clientes[fila - 1][CL.LINK_DRIVE] || '')
    };
    // Las demás solicitudes pendientes del mismo campo partían del valor anterior.
    // Si cambió la razón social, las demás pendientes de este cliente pasan a
    // identificarlo con la nueva (para SIN_RFC es parte de su identidad).
    for (let i = 1; i < cambios.length; i++) {
      if (i === filaCambio || cambios[i][CC_.ESTATUS] !== 'PENDIENTE' ||
          !mismoClienteCambio_(cambios[i], rfc, cambio[CC_.SUCURSAL], cambio[CC_.RAZON])) continue;
      if (cambios[i][CC_.CAMPO] === cambio[CC_.CAMPO]) {
        marcarCambioResuelto_(sheetCambios, i, 'OBSOLETO', usuario);
      } else if (def.campo === 'razon_social') {
        sheetCambios.getRange(i + 1, CC_.RAZON + 1).setValue(textoSeguroSheet_(cambio[CC_.PROPUESTO]));
      }
    }
  } else {
    registrarAuditoria_(usuario, 'RECHAZAR_CAMBIO_CLIENTE', ref, cambio[CC_.ETIQUETA], cambio[CC_.ANTERIOR], cambio[CC_.PROPUESTO]);
  }
  marcarCambioResuelto_(sheetCambios, filaCambio, decision === 'APROBAR' ? 'APROBADO' : 'RECHAZADO', usuario);
  return { success: true, aplicado: aplicado };
}

// ¿La fila de CAMBIOS_PENDIENTES es del mismo cliente? SIN_RFC es un
// centinela compartido: además exige la misma razón social (como
// buscarFilaClienteExistente_).
function mismoClienteCambio_(filaCambio, rfc, sucursal, razon) {
  if (String(filaCambio[CC_.RFC]).toUpperCase().trim() !== rfc) return false;
  if (!mismaSucursal_(filaCambio[CC_.SUCURSAL], sucursal)) return false;
  return rfc !== 'SIN_RFC' || normalizarValorCliente_(filaCambio[CC_.RAZON]) === normalizarValorCliente_(razon);
}

// SIN_RFC se identifica por sucursal + razón social: renombrar a la razón de
// otro cliente SIN_RFC de la misma sucursal los volvería indistinguibles.
// filaPropia es 1-based (como buscarFilaClienteExistente_).
function razonOcupadaSinRfc_(clientes, filaPropia, sucursal, razonNueva) {
  const razon = normalizarValorCliente_(razonNueva);
  for (let i = 1; i < clientes.length; i++) {
    if (i + 1 === filaPropia || String(clientes[i][CL.RFC]).toUpperCase().trim() !== 'SIN_RFC') continue;
    if (mismaSucursal_(clientes[i][CL.SUCURSAL], sucursal) && normalizarValorCliente_(clientes[i][CL.RAZON_SOCIAL]) === razon) return true;
  }
  return false;
}
const ERROR_RAZON_OCUPADA_ = 'Ya existe otro cliente SIN RFC con esa razón social en la misma sucursal; con el cambio no se podrían distinguir. Recházalo o corrige primero el otro registro.';

// filaIdx es 0-based sobre getDataRange() (la fila 0 son los encabezados).
function marcarCambioResuelto_(sheetCambios, filaIdx, estatus, usuario) {
  sheetCambios.getRange(filaIdx + 1, CC_.ESTATUS + 1, 1, 3).setValues([[
    estatus,
    textoSeguroSheet_(usuario || 'desconocido'),
    Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'dd/MM/yyyy HH:mm:ss')
  ]]);
}

// =========================================================================
// PERFIL DE DATOS AL DÍA DESPUÉS DE APROBAR CAMBIOS
// =========================================================================
// El perfil tiene datos que no están en el maestro (actividad, proceso,
// fechas preferidas, NOM-020, testigos), así que no se regenera: se copia el
// perfil vigente, en la copia se cambian solo los datos aprobados (con una
// nota del valor anterior) y el anterior se renombra "[OBSOLETO] ...".
// Nunca bloquea la aprobación: si no hay carpeta o perfil, sólo se informa.
const CELDAS_PERFIL_ = {
  nombre_solicitante: 'D3', razon_social: 'D5', telefono_empresa: 'I7', representante_legal: 'D9',
  direccion_evaluacion: 'D11', responsable: 'D13', telefono_responsable: 'I13', giro: 'D15',
  registro_patronal: 'D19', capacidad_operacion: 'D21', capacidad_instalada: 'I21',
  dias_turnos_horarios: 'D23', nombre_dirigido: 'D26', puesto_dirigido: 'D28', correo_informe: 'D30'
};
const PREFIJO_PERFIL_OBSOLETO_ = '[OBSOLETO] ';
// La copia lleva este prefijo mientras se edita; si algo falla se manda a la papelera.
const PREFIJO_PERFIL_EN_PROCESO_ = '[EN PROCESO] ';

// Perfil más reciente que no esté marcado como obsoleto: primero en
// /Sucursal/01_Cliente y, para clientes históricos, en la carpeta de la sucursal.
function buscarPerfilVigente_(carpetaSucursal) {
  const candidatos = [];
  const revisar = carpeta => {
    const it = carpeta.getFiles();
    while (it.hasNext()) {
      const f = it.next();
      const n = f.getName();
      if (n.indexOf('_Perfil_') !== -1 && n.indexOf(PREFIJO_PERFIL_OBSOLETO_.trim()) !== 0 &&
          n.indexOf(PREFIJO_PERFIL_EN_PROCESO_.trim()) !== 0 &&
          f.getMimeType() === MimeType.GOOGLE_SHEETS) candidatos.push({ archivo: f, carpeta: carpeta });
    }
  };
  const sub = carpetaSucursal.getFoldersByName('01_Cliente');
  if (sub.hasNext()) revisar(sub.next());
  revisar(carpetaSucursal);
  candidatos.sort((a, b) => b.archivo.getDateCreated().getTime() - a.archivo.getDateCreated().getTime());
  return candidatos[0] || null;
}

// aplicados: [{campo, etiqueta, anterior, nuevo, rfc, sucursal, razon_vigente, link_drive}]
// @returns [{cliente, estado: ACTUALIZADO|SIN_DATOS_DE_PERFIL|SIN_CARPETA|SIN_PERFIL|ERROR, url?, error?}]
function actualizarPerfilVigente_(aplicados, usuario) {
  const grupos = {};
  const orden = [];
  aplicados.forEach(a => {
    // La carpeta identifica al cliente aunque dos SIN_RFC compartan sucursal.
    const k = a.rfc + ' | ' + a.sucursal + ' | ' + (extractDriveFolderId_(a.link_drive) || normalizarValorCliente_(a.razon_vigente));
    if (!grupos[k]) { grupos[k] = []; orden.push(k); }
    grupos[k].push(a);
  });
  return orden.map(clave => {
    const todos = grupos[clave];
    const ultimo = todos[todos.length - 1];
    const k = (ultimo.rfc === 'SIN_RFC' ? ultimo.razon_vigente + ' · ' : '') + ultimo.rfc + ' | ' + ultimo.sucursal;
    // Si un mismo dato se aprobó dos veces en el lote, vale el último.
    const porCampo = {};
    todos.forEach(a => { if (CELDAS_PERFIL_[a.campo]) porCampo[a.campo] = porCampo[a.campo] ? Object.assign({}, a, { anterior: porCampo[a.campo].anterior }) : a; });
    const lista = Object.keys(porCampo).map(c => porCampo[c]);
    if (!lista.length) return { cliente: k, estado: 'SIN_DATOS_DE_PERFIL' };
    let copia = null, completa = false;
    try {
      const carpeta = getFolderByDriveLinkSafe_(ultimo.link_drive);
      if (!carpeta) return { cliente: k, estado: 'SIN_CARPETA' };
      const vigente = buscarPerfilVigente_(carpeta);
      if (!vigente) return { cliente: k, estado: 'SIN_PERFIL' };
      const nombre = Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'yyMMdd') + '_Perfil_' +
        cleanCompanyName(ultimo.razon_vigente || 'Cliente') + '_' + sanitizeFileName(ultimo.sucursal || 'Matriz');
      const anteriorNombre = vigente.archivo.getName();
      copia = vigente.archivo.makeCopy(PREFIJO_PERFIL_EN_PROCESO_ + nombre, vigente.carpeta);
      const libro = SpreadsheetApp.openById(copia.getId());
      const hoja = libro.getSheetByName('PERFIL DE DATOS') || libro.getSheets()[0];
      const cuando = Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'dd/MM/yyyy HH:mm');
      lista.forEach(a => {
        const celda = hoja.getRange(CELDAS_PERFIL_[a.campo]);
        celda.setValue(textoSeguroSheet_(a.nuevo));
        celda.setNote('Actualizado el ' + cuando + ' por ' + (usuario || 'desconocido') + ' · antes: ' + (a.anterior || '(vacío)'));
      });
      copia.setName(nombre);
      completa = true;
      vigente.archivo.setName(PREFIJO_PERFIL_OBSOLETO_ + anteriorNombre);
      registrarAuditoria_(usuario, 'ACTUALIZAR_PERFIL_CLIENTE', k, lista.map(a => a.etiqueta).join(', '), anteriorNombre, nombre);
      return { cliente: k, estado: 'ACTUALIZADO', url: copia.getUrl() };
    } catch (e) {
      Logger.log('actualizarPerfilVigente_ ' + k + ': ' + e.message);
      // Una copia a medio editar no debe quedar como perfil vigente.
      if (copia && !completa) { try { copia.setTrashed(true); } catch (e2) { Logger.log('actualizarPerfilVigente_ papelera: ' + e2.message); } }
      return { cliente: k, estado: 'ERROR', error: e.message };
    }
  });
}

// =========================================================================
// MODIFICACIÓN DE CLIENTES DESDE SEADB (pestaña Clientes)
// =========================================================================
// Atención a clientes pide el cambio desde SEADB; queda en CAMBIOS_PENDIENTES
// con origen "SEADB" y se aprueba en SEAOT → "Cambios pendientes" como los que
// llegan de los portales (una aprobación, de alguien distinto a quien pidió).
// RFC y sucursal son la llave del registro y no se modifican por esta vía.
// No se avisa al cliente. Al aprobar, también se actualiza el "Perfil de datos"
// (ver actualizarPerfilVigente_).
const MODIF_CLIENTE_ = {
  ORIGEN: 'SEADB',
  MIN_MOTIVO: 10,
  MAX_VALOR: 500,
  OBLIGATORIOS: ['razon_social', 'correo_informe']
};

function esCambioDesdeSeadb_(origen) {
  return String(origen || '').indexOf(MODIF_CLIENTE_.ORIGEN) === 0;
}

// Campos que ya tienen un cambio pendiente para esa sucursal.
function camposConCambioPendiente_(rfc, sucursal) {
  const sheet = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID).getSheetByName(CONFIG.SHEET_CAMBIOS);
  if (!sheet) return [];
  const r = String(rfc || '').toUpperCase().trim();
  return sheet.getDataRange().getDisplayValues().slice(1)
    .filter(c => c[CC_.ESTATUS] === 'PENDIENTE' && String(c[CC_.RFC]).toUpperCase().trim() === r && mismaSucursal_(c[CC_.SUCURSAL], sucursal))
    .map(c => c[CC_.CAMPO]);
}

function obtenerFichaCliente_(data) {
  const huella = String((data && data.huella) || '').trim();
  const display = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID).getSheetByName(CONFIG.SHEET_CLIENTES).getDataRange().getDisplayValues();
  const idx = huella ? buscarFilaPorHuella_(display, huella) : -1;
  if (idx === -1) return { success: false, error: 'El registro cambió o ya no existe. Actualiza la lista e inténtalo de nuevo.' };
  const f = display[idx];
  return {
    success: true, huella: huella, rfc: f[CL.RFC], sucursal: String(f[CL.SUCURSAL] || '').trim() || 'Matriz',
    campos: CAMPOS_CLIENTE_PORTAL_.map(c => ({
      campo: c.campo, etiqueta: c.etiqueta, valor: f[c.col],
      obligatorio: MODIF_CLIENTE_.OBLIGATORIOS.indexOf(c.campo) !== -1
    })),
    pendientes: camposConCambioPendiente_(f[CL.RFC], f[CL.SUCURSAL])
  };
}

function validarValorModificacion_(campo, valor) {
  if (valor.length > MODIF_CLIENTE_.MAX_VALOR) return 'es demasiado largo (máximo ' + MODIF_CLIENTE_.MAX_VALOR + ' caracteres)';
  if (!valor && MODIF_CLIENTE_.OBLIGATORIOS.indexOf(campo) !== -1) return 'no puede quedar vacío';
  if (campo === 'correo_informe') {
    const partes = valor.split(/[,;]/).map(v => v.trim()).filter(v => v);
    if (!partes.length) return 'debe tener al menos un correo';
    const malos = partes.filter(v => !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(v));
    if (malos.length) return 'no es un correo válido (' + malos.join(', ') + ')';
  }
  return '';
}

function solicitarModificacionCliente_(data, usuario) {
  data = data || {};
  const motivo = String(data.motivo || '').trim();
  if (motivo.length < MODIF_CLIENTE_.MIN_MOTIVO) {
    return { success: false, error: 'Describe el motivo con al menos ' + MODIF_CLIENTE_.MIN_MOTIVO + ' caracteres.' };
  }
  const huella = String(data.huella || '').trim();
  const sheetCl = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID).getSheetByName(CONFIG.SHEET_CLIENTES);
  const display = sheetCl.getDataRange().getDisplayValues();
  const idx = huella ? buscarFilaPorHuella_(display, huella) : -1;
  if (idx === -1) return { success: false, error: 'El registro cambió o ya no existe. Actualiza la lista e inténtalo de nuevo.' };
  const f = display[idx];
  const rfc = String(f[CL.RFC] || '').toUpperCase().trim();
  // La aprobación escribe en la fila más reciente de esa sucursal; si hay otra
  // fila igual, el cambio caería en otra. Primero se resuelve el duplicado.
  if (buscarFilaClienteExistente_(display, rfc, f[CL.SUCURSAL], f[CL.RAZON_SOCIAL]) !== idx + 1) {
    return { success: false, error: 'Esta sucursal tiene otro registro más reciente (duplicado). Resuelve primero el duplicado con "Dar de baja".' };
  }
  const valores = sheetCl.getRange(idx + 1, 1, 1, COLUMNAS_CLIENTES_).getValues()[0];
  const cambios = data.cambios || {};
  const pendientes = [];
  const errores = [];
  CAMPOS_CLIENTE_PORTAL_.forEach(c => {
    if (!Object.prototype.hasOwnProperty.call(cambios, c.campo)) return;
    const nuevo = String(cambios[c.campo] == null ? '' : cambios[c.campo]).trim().replace(/\s+/g, ' ');
    const anterior = valores[c.col];
    if (normalizarValorCliente_(anterior) === normalizarValorCliente_(nuevo)) return;
    const error = validarValorModificacion_(c.campo, nuevo);
    if (error) { errores.push(c.etiqueta + ' ' + error); return; }
    pendientes.push({ campo: c.campo, col: c.col, etiqueta: c.etiqueta, anterior: String(anterior == null ? '' : anterior), nuevo: nuevo });
  });
  if (errores.length) return { success: false, error: errores.join('. ') + '.' };
  if (!pendientes.length) return { success: false, error: 'No cambiaste ningún dato.' };
  const nuevaRazon = pendientes.filter(p => p.campo === 'razon_social')[0];
  if (nuevaRazon && rfc === 'SIN_RFC' && razonOcupadaSinRfc_(display, idx + 1, f[CL.SUCURSAL], nuevaRazon.nuevo)) {
    return { success: false, error: ERROR_RAZON_OCUPADA_ };
  }

  const dataEfectiva = { rfc: f[CL.RFC], sucursal: String(f[CL.SUCURSAL] || '').trim() || 'Matriz', razon_social: f[CL.RAZON_SOCIAL] };
  const origen = (MODIF_CLIENTE_.ORIGEN + ' · ' + motivo).slice(0, 300);
  registrarCambiosPendientes_(dataEfectiva, pendientes, origen, { nombre_solicitante: String(usuario || '').toLowerCase().trim() });
  registrarAuditoria_(usuario, 'SOLICITAR_MODIFICACION_CLIENTE', rfc + ' | ' + dataEfectiva.sucursal,
    pendientes.map(p => p.etiqueta).join(', '), '', motivo);
  try {
    enviarNotificacion_(
      CONFIG.EMAIL_TO.join(','),
      `Modificación de cliente por aprobar · ${dataEfectiva.rfc || 'SIN RFC'}`,
      `${usuario} solicitó desde SEADB modificar ${dataEfectiva.razon_social} / ${dataEfectiva.sucursal} (RFC ${dataEfectiva.rfc || '-'}).\n` +
      `Motivo: ${motivo}\n\n` +
      pendientes.map(p => `- ${p.etiqueta}: "${p.anterior || '(vacío)'}" → "${p.nuevo || '(vacío)'}"`).join('\n') +
      `\n\nRevísela en SEAOT → "Cambios pendientes". La aprueba alguien distinto a quien la pidió.`,
      {}
    );
  } catch (e) { Logger.log('solicitarModificacionCliente_ aviso: ' + e.message); }
  return { success: true, total: pendientes.length };
}

// =========================================================================
// BAJAS DE CLIENTES — desactivar / eliminar con doble aprobación (SEADB → Clientes)
// =========================================================================
// Motivos:
//   CERRO     → DESACTIVAR (el cliente cerró; se puede reactivar)
//   ERROR     → ELIMINAR   (registro capturado con error que no se puede corregir)
//   DUPLICADO → ELIMINAR   (se indica cuál registro se conserva)
// Toda baja (y toda reactivación) necesita la aprobación de DIRECCIÓN y la de
// OPERACIONES, dos cuentas distintas. Si quien solicita es una de ellas, su
// solicitud cuenta como su aprobación. Cualquiera de las dos puede rechazar.
//
// CLIENTES_MAESTRO conserva sus 22 columnas: al aplicarse la baja, la fila sale
// del maestro y queda completa en CLIENTES_ELIMINADOS (registro + quién/cuándo),
// de donde la reactivación la devuelve. La carpeta de Drive no se toca.
// Las filas se identifican por una huella de su contenido (no por número de
// fila), así una edición o un movimiento en la hoja no hace borrar otra fila.
//
// Cuentas aprobadoras: Script Properties SEA_APROBADOR_DIRECCION y
// SEA_APROBADOR_OPERACIONES; si no existen, se usan las de abajo.
const BAJAS_CLIENTE_ = {
  SHEET: 'CLIENTES_ELIMINADOS',
  APROBADOR_DIRECCION:   'eduwin.ejecutiva@gmail.com',
  APROBADOR_OPERACIONES: 'operaciones.ejecutivamx@gmail.com',
  MOTIVOS: {
    CERRO:     { tipo: 'DESACTIVAR', etiqueta: 'Cerró operaciones' },
    ERROR:     { tipo: 'ELIMINAR',   etiqueta: 'Registro erróneo' },
    DUPLICADO: { tipo: 'ELIMINAR',   etiqueta: 'Duplicado' }
  },
  MIN_DETALLE: 10
};
const BAJAS_HEADERS_ = ['ID', 'Fecha solicitud', 'Tipo', 'Motivo', 'Detalle', 'RFC', 'Sucursal', 'Razón social',
  'Se conserva (duplicado)', 'Solicitó', 'Aprobó dirección', 'Fecha dirección', 'Aprobó operaciones',
  'Fecha operaciones', 'Estatus', 'Fecha aplicación', 'Rechazó', 'Baja reactivada (ID)', 'Huella', 'Registro original (JSON)',
  'Huella conservada'];
const CB_ = { ID: 0, FECHA: 1, TIPO: 2, MOTIVO: 3, DETALLE: 4, RFC: 5, SUCURSAL: 6, RAZON: 7, CONSERVA: 8,
  SOLICITO: 9, APR_DIR: 10, FECHA_DIR: 11, APR_OPS: 12, FECHA_OPS: 13, ESTATUS: 14, FECHA_APLICA: 15,
  RECHAZO: 16, REF_BAJA: 17, HUELLA: 18, REGISTRO: 19, HUELLA_CONSERVA: 20 };

function aprobadoresBajaCliente_() {
  const props = PropertiesService.getScriptProperties();
  const leer = (k, def) => String(props.getProperty(k) || def).toLowerCase().trim();
  return {
    direccion:   leer('SEA_APROBADOR_DIRECCION',   BAJAS_CLIENTE_.APROBADOR_DIRECCION),
    operaciones: leer('SEA_APROBADOR_OPERACIONES', BAJAS_CLIENTE_.APROBADOR_OPERACIONES)
  };
}

// 'DIRECCION' | 'OPERACIONES' | '' según la cuenta.
function papelBajaCliente_(usuario) {
  const u = String(usuario || '').toLowerCase().trim();
  const ap = aprobadoresBajaCliente_();
  if (u && u === ap.direccion) return 'DIRECCION';
  if (u && u === ap.operaciones) return 'OPERACIONES';
  return '';
}

function hojaBajasCliente_() {
  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  let sheet = ss.getSheetByName(BAJAS_CLIENTE_.SHEET);
  if (!sheet) {
    sheet = ss.insertSheet(BAJAS_CLIENTE_.SHEET);
    sheet.appendRow(BAJAS_HEADERS_);
    sheet.getRange(1, 1, 1, BAJAS_HEADERS_.length).setFontWeight('bold').setBackground('#7f1d1d').setFontColor('#ffffff');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function fechaBaja_() {
  return Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'dd/MM/yyyy HH:mm:ss');
}

// Huella del contenido visible de una fila del maestro (22 columnas).
function huellaFilaCliente_(filaDisplay) {
  const fila = [];
  for (let c = 0; c < COLUMNAS_CLIENTES_; c++) fila.push(String(filaDisplay[c] == null ? '' : filaDisplay[c]).trim());
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, JSON.stringify(fila));
  return bytes.map(b => ('0' + (b & 255).toString(16)).slice(-2)).join('');
}

// Fila 0-based del maestro con esa huella, o -1.
function buscarFilaPorHuella_(display, huella) {
  for (let i = 1; i < display.length; i++) {
    if (huellaFilaCliente_(display[i]) === huella) return i;
  }
  return -1;
}

// Cuántas filas del maestro tienen esa huella (dos filas idénticas comparten huella).
function contarFilasPorHuella_(display, huella) {
  let n = 0;
  for (let i = 1; i < display.length; i++) if (huellaFilaCliente_(display[i]) === huella) n++;
  return n;
}

// ¿El registro que se conserva en un duplicado sigue en el maestro? Si es una
// fila idéntica a la que se elimina, deben existir al menos dos.
function conservaSigueEnMaestro_(display, huella, huellaConserva) {
  const n = contarFilasPorHuella_(display, huellaConserva);
  return huellaConserva === huella ? n >= 2 : n >= 1;
}

// Pendientes (desactivar/eliminar) que dan de baja esa huella o la conservan.
function bajaPendienteInvolucra_(bajas, huella) {
  for (let i = 1; i < bajas.length; i++) {
    const b = bajas[i];
    if (b[CB_.ESTATUS] !== 'PENDIENTE' || b[CB_.TIPO] === 'REACTIVAR') continue;
    if (b[CB_.HUELLA] === huella) return 'BAJA';
    if (b[CB_.HUELLA_CONSERVA] === huella) return 'CONSERVA';
  }
  return '';
}

// ¿Ya hay un registro activo de esa sucursal (p. ej. se volvió a registrar desde un portal)?
function sucursalActivaEnMaestro_(rfc, sucursal, razonSocial) {
  const datos = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID).getSheetByName(CONFIG.SHEET_CLIENTES).getDataRange().getValues();
  return buscarFilaClienteExistente_(datos, String(rfc || '').toUpperCase().trim() || 'SIN_RFC', sucursal, razonSocial) !== -1;
}

// ¿Esta sucursal fue dada de baja (desactivada o eliminada) y no tiene ningún
// registro activo? Lo usa fase2_RegistrarOT: un formulario de SEAOT abierto
// antes de aprobarse la baja no debe poder registrarle una OT nueva.
// Los clientes históricos que nunca estuvieron en el maestro no se afectan:
// solo cuenta una baja aplicada en CLIENTES_ELIMINADOS.
// @returns {string} estatus de la baja ('DESACTIVADO' | 'ELIMINADO') o ''.
function sucursalDadaDeBaja_(rfc, sucursal, razonSocial) {
  const hoja = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID).getSheetByName(BAJAS_CLIENTE_.SHEET);
  if (!hoja) return '';
  const r = String(rfc || '').toUpperCase().trim();
  const sinRfc = !r || r === 'SIN_RFC';
  const razon = normalizarValorCliente_(razonSocial);
  const bajas = hoja.getDataRange().getDisplayValues();
  let estatus = '';
  for (let i = 1; i < bajas.length; i++) {
    const b = bajas[i];
    if (['DESACTIVADO', 'ELIMINADO'].indexOf(b[CB_.ESTATUS]) === -1) continue;
    if (String(b[CB_.RFC]).toUpperCase().trim() !== (sinRfc ? 'SIN_RFC' : r) && !(sinRfc && !String(b[CB_.RFC]).trim())) continue;
    if (sinRfc && normalizarValorCliente_(b[CB_.RAZON]) !== razon) continue;
    if (!mismaSucursal_(b[CB_.SUCURSAL], sucursal)) continue;
    estatus = b[CB_.ESTATUS];
    break;
  }
  if (!estatus) return '';
  return sucursalActivaEnMaestro_(rfc, sucursal, razonSocial) ? '' : estatus;
}

// Registro original con fechas marcadas, para restaurarlo tal cual.
function serializarFilaCliente_(fila) {
  return JSON.stringify(fila.slice(0, COLUMNAS_CLIENTES_).map(v =>
    (v instanceof Date) ? { $fecha: v.toISOString() } : v));
}
function deserializarFilaCliente_(json) {
  const fila = JSON.parse(json).map(v => (v && typeof v === 'object' && v.$fecha) ? new Date(v.$fecha) : v);
  while (fila.length < COLUMNAS_CLIENTES_) fila.push('');
  return fila;
}

// OTs no cerradas de un cliente/sucursal (folios).
function otsAbiertasCliente_(ordenes, rfc, sucursal, razonSocial) {
  const r = String(rfc || '').toUpperCase().trim();
  const sinRfc = !r || r === 'SIN_RFC';
  const razon = normalizarValorCliente_(razonSocial);
  const abiertas = [];
  for (let i = 1; i < ordenes.length; i++) {
    const o = ordenes[i];
    if (sinRfc) {
      if (normalizarValorCliente_(o[CO.CLIENTE]) !== razon) continue;
    } else if (String(o[CO.RFC]).toUpperCase().trim() !== r) continue;
    if (!mismaSucursal_(o[CO.SUCURSAL], sucursal)) continue;
    const est = String(o[CO.ESTATUS_EXTERNO] || '').toUpperCase().trim();
    if (ESTATUS_CERRADOS_GESTION_.indexOf(est) !== -1) continue;
    abiertas.push(String(o[CO.OT]));
  }
  return abiertas;
}

function leerOrdenesParaBajas_() {
  const sheet = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID).getSheetByName(CONFIG.SHEET_OT);
  return sheet ? sheet.getDataRange().getDisplayValues() : [[]];
}

function solicitudBajaDesdeFila_(r) {
  return {
    id: r[CB_.ID], fecha: r[CB_.FECHA], tipo: r[CB_.TIPO], motivo: r[CB_.MOTIVO], detalle: r[CB_.DETALLE],
    rfc: r[CB_.RFC], sucursal: r[CB_.SUCURSAL], razon_social: r[CB_.RAZON], conserva: r[CB_.CONSERVA],
    solicito: r[CB_.SOLICITO], aprobo_direccion: r[CB_.APR_DIR], fecha_direccion: r[CB_.FECHA_DIR],
    aprobo_operaciones: r[CB_.APR_OPS], fecha_operaciones: r[CB_.FECHA_OPS], estatus: r[CB_.ESTATUS],
    fecha_aplicacion: r[CB_.FECHA_APLICA], rechazo: r[CB_.RECHAZO], ref_baja: r[CB_.REF_BAJA], huella: r[CB_.HUELLA]
  };
}

// Lista para la pestaña Clientes: maestro activo + solicitudes + desactivados.
function listarClientesBajas_(usuario) {
  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  const display = ss.getSheetByName(CONFIG.SHEET_CLIENTES).getDataRange().getDisplayValues();
  const ordenes = leerOrdenesParaBajas_();
  const hojaBajas = ss.getSheetByName(BAJAS_CLIENTE_.SHEET);
  const bajas = hojaBajas ? hojaBajas.getDataRange().getDisplayValues().slice(1).map(solicitudBajaDesdeFila_) : [];
  const pendientesPorHuella = {};
  bajas.forEach(b => { if (b.estatus === 'PENDIENTE' && b.tipo !== 'REACTIVAR') pendientesPorHuella[b.huella] = b.id; });

  const clientes = [];
  for (let i = 1; i < display.length; i++) {
    const f = display[i];
    if (!String(f[CL.RAZON_SOCIAL] || '').trim() && !String(f[CL.RFC] || '').trim()) continue;
    const huella = huellaFilaCliente_(f);
    let totalOts = 0;
    const r = String(f[CL.RFC] || '').toUpperCase().trim();
    for (let k = 1; k < ordenes.length; k++) {
      if (String(ordenes[k][CO.RFC]).toUpperCase().trim() === r && mismaSucursal_(ordenes[k][CO.SUCURSAL], f[CL.SUCURSAL])) totalOts++;
    }
    clientes.push({
      huella: huella, fecha_registro: f[CL.FECHA_REGISTRO], razon_social: f[CL.RAZON_SOCIAL],
      sucursal: String(f[CL.SUCURSAL] || '').trim() || 'Matriz', rfc: f[CL.RFC], correo: f[CL.CORREO],
      telefono: f[CL.TELEFONO], link_drive: f[CL.LINK_DRIVE],
      ots_abiertas: otsAbiertasCliente_(ordenes, f[CL.RFC], f[CL.SUCURSAL], f[CL.RAZON_SOCIAL]),
      total_ots: totalOts, solicitud_pendiente: pendientesPorHuella[huella] || ''
    });
  }
  const pendientes = bajas.filter(b => b.estatus === 'PENDIENTE');
  const reactivacionPendiente = {};
  pendientes.forEach(b => { if (b.tipo === 'REACTIVAR') reactivacionPendiente[b.ref_baja] = b.id; });
  const desactivados = bajas.filter(b => b.estatus === 'DESACTIVADO')
    .map(b => Object.assign(b, { reactivacion_pendiente: reactivacionPendiente[b.id] || '' }));
  return {
    success: true,
    yo: { email: usuario, papel: papelBajaCliente_(usuario) },
    clientes: clientes, pendientes: pendientes, desactivados: desactivados,
    historial: bajas.filter(b => b.estatus !== 'PENDIENTE' && b.estatus !== 'DESACTIVADO').slice(-50).reverse()
  };
}

// Aviso por correo a quien falte por aprobar (no bloquea si falla).
function notificarBajaCliente_(solicitud, faltan) {
  if (!faltan.length) return;
  const ap = aprobadoresBajaCliente_();
  const para = faltan.map(p => p === 'DIRECCION' ? ap.direccion : ap.operaciones).join(',');
  const accion = solicitud.tipo === 'REACTIVAR' ? 'reactivar' : (solicitud.tipo === 'DESACTIVAR' ? 'desactivar' : 'eliminar');
  try {
    enviarNotificacion_(para,
      `Aprobación pendiente: ${accion} cliente · ${solicitud.rfc || 'SIN RFC'}`,
      `${solicitud.solicito} solicitó ${accion} el cliente ${solicitud.razon_social} / ${solicitud.sucursal} (RFC ${solicitud.rfc || '-'}).\n` +
      `Motivo: ${solicitud.motivo}${solicitud.conserva ? ' (se conserva: ' + solicitud.conserva + ')' : ''}\n` +
      `Detalle: ${solicitud.detalle}\n\n` +
      `Revísela en el Panel de Control (SEADB) → pestaña "Clientes". Se aplica cuando aprueban dirección y operaciones.`,
      {});
  } catch (e) { Logger.log('notificarBajaCliente_: ' + e.message); }
}

function faltanAprobaciones_(fila) {
  const faltan = [];
  if (!String(fila[CB_.APR_DIR] || '').trim()) faltan.push('DIRECCION');
  if (!String(fila[CB_.APR_OPS] || '').trim()) faltan.push('OPERACIONES');
  return faltan;
}

// Solicita desactivar o eliminar un cliente/sucursal.
// data: { huella, motivo: CERRO|ERROR|DUPLICADO, detalle, conserva_huella? }
function solicitarBajaCliente_(data, usuario) {
  data = data || {};
  const motivo = String(data.motivo || '').toUpperCase().trim();
  const defMotivo = BAJAS_CLIENTE_.MOTIVOS[motivo];
  if (!defMotivo) return { success: false, error: 'Motivo inválido: elige cerró operaciones, registro erróneo o duplicado.' };
  const detalle = String(data.detalle || '').trim();
  if (detalle.length < BAJAS_CLIENTE_.MIN_DETALLE) {
    return { success: false, error: 'Describe el motivo con al menos ' + BAJAS_CLIENTE_.MIN_DETALLE + ' caracteres.' };
  }
  const huella = String(data.huella || '').trim();
  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  const display = ss.getSheetByName(CONFIG.SHEET_CLIENTES).getDataRange().getDisplayValues();
  const idx = huella ? buscarFilaPorHuella_(display, huella) : -1;
  if (idx === -1) return { success: false, error: 'El registro cambió o ya no existe. Actualiza la lista e inténtalo de nuevo.' };
  const f = display[idx];

  let conserva = '';
  let hc = '';
  if (motivo === 'DUPLICADO') {
    hc = String(data.conserva_huella || '').trim();
    if (!hc) return { success: false, error: 'Indica cuál registro se conserva (distinto al que se elimina).' };
    // Misma huella = filas idénticas: solo vale si de verdad hay dos.
    if (!conservaSigueEnMaestro_(display, huella, hc)) {
      return { success: false, error: hc === huella
        ? 'Indica cuál registro se conserva (distinto al que se elimina).'
        : 'El registro que se conserva cambió o ya no existe. Actualiza la lista.' };
    }
    const ic = buscarFilaPorHuella_(display, hc);
    const c = display[ic];
    conserva = `${c[CL.RAZON_SOCIAL]} / ${String(c[CL.SUCURSAL] || '').trim() || 'Matriz'} (RFC ${c[CL.RFC] || '-'}, registrado ${c[CL.FECHA_REGISTRO] || '-'})`;
  }

  const abiertas = otsAbiertasCliente_(leerOrdenesParaBajas_(), f[CL.RFC], f[CL.SUCURSAL], f[CL.RAZON_SOCIAL]);
  if (abiertas.length) {
    return { success: false, error: 'No se puede dar de baja: tiene OT abiertas (' + abiertas.join(', ') + '). Ciérralas o cancélalas primero.' };
  }

  const hoja = hojaBajasCliente_();
  const bajas = hoja.getDataRange().getDisplayValues();
  const involucra = bajaPendienteInvolucra_(bajas, huella);
  if (involucra === 'BAJA') return { success: false, error: 'Ya hay una solicitud pendiente para este registro.' };
  if (involucra === 'CONSERVA' && hc !== huella) {
    return { success: false, error: 'Este registro es el que se conserva en otra solicitud de duplicado pendiente. Resuélvela primero.' };
  }
  if (hc && hc !== huella && bajaPendienteInvolucra_(bajas, hc) === 'BAJA') {
    return { success: false, error: 'El registro que quieres conservar tiene una baja pendiente. Resuélvela primero.' };
  }

  const papel = papelBajaCliente_(usuario);
  const ahora = fechaBaja_();
  const fila = new Array(BAJAS_HEADERS_.length).fill('');
  fila[CB_.ID] = Utilities.getUuid();
  fila[CB_.FECHA] = ahora;
  fila[CB_.TIPO] = defMotivo.tipo;
  fila[CB_.MOTIVO] = defMotivo.etiqueta;
  fila[CB_.DETALLE] = detalle;
  fila[CB_.RFC] = f[CL.RFC];
  fila[CB_.SUCURSAL] = String(f[CL.SUCURSAL] || '').trim() || 'Matriz';
  fila[CB_.RAZON] = f[CL.RAZON_SOCIAL];
  fila[CB_.CONSERVA] = conserva;
  fila[CB_.SOLICITO] = usuario || 'desconocido';
  if (papel === 'DIRECCION') { fila[CB_.APR_DIR] = usuario; fila[CB_.FECHA_DIR] = ahora; }
  if (papel === 'OPERACIONES') { fila[CB_.APR_OPS] = usuario; fila[CB_.FECHA_OPS] = ahora; }
  fila[CB_.ESTATUS] = 'PENDIENTE';
  fila[CB_.HUELLA] = huella;
  fila[CB_.HUELLA_CONSERVA] = hc;
  const filaFinal = fila.map(textoSeguroSheet_);
  hoja.appendRow(filaFinal);
  registrarAuditoria_(usuario, 'SOLICITAR_BAJA_CLIENTE', fila[CB_.RFC] + ' | ' + fila[CB_.SUCURSAL], defMotivo.tipo, '', defMotivo.etiqueta + ': ' + detalle);
  if (!data._skipEmail) notificarBajaCliente_(solicitudBajaDesdeFila_(filaFinal), faltanAprobaciones_(filaFinal));
  return { success: true, id: fila[CB_.ID], faltan: faltanAprobaciones_(filaFinal) };
}

// Solicita reactivar un cliente desactivado. data: { id_baja, detalle }
function solicitarReactivacionCliente_(data, usuario) {
  data = data || {};
  const idBaja = String(data.id_baja || '').trim();
  const detalle = String(data.detalle || '').trim();
  if (detalle.length < BAJAS_CLIENTE_.MIN_DETALLE) {
    return { success: false, error: 'Describe el motivo con al menos ' + BAJAS_CLIENTE_.MIN_DETALLE + ' caracteres.' };
  }
  const hoja = hojaBajasCliente_();
  const bajas = hoja.getDataRange().getDisplayValues();
  let orig = null;
  for (let i = 1; i < bajas.length; i++) {
    if (bajas[i][CB_.ID] === idBaja) orig = bajas[i];
    if (bajas[i][CB_.ESTATUS] === 'PENDIENTE' && bajas[i][CB_.TIPO] === 'REACTIVAR' && bajas[i][CB_.REF_BAJA] === idBaja) {
      return { success: false, error: 'Ya hay una reactivación pendiente para este cliente.' };
    }
  }
  if (!orig) return { success: false, error: 'Baja no encontrada.' };
  if (orig[CB_.ESTATUS] !== 'DESACTIVADO') return { success: false, error: 'Solo se puede reactivar un cliente desactivado.' };
  if (sucursalActivaEnMaestro_(orig[CB_.RFC], orig[CB_.SUCURSAL], orig[CB_.RAZON])) {
    return { success: false, error: 'Esta sucursal ya tiene un registro activo (se volvió a registrar). Usa ese registro; no hace falta reactivar.' };
  }

  const papel = papelBajaCliente_(usuario);
  const ahora = fechaBaja_();
  const fila = new Array(BAJAS_HEADERS_.length).fill('');
  fila[CB_.ID] = Utilities.getUuid();
  fila[CB_.FECHA] = ahora;
  fila[CB_.TIPO] = 'REACTIVAR';
  fila[CB_.MOTIVO] = 'Reactivación';
  fila[CB_.DETALLE] = detalle;
  fila[CB_.RFC] = orig[CB_.RFC];
  fila[CB_.SUCURSAL] = orig[CB_.SUCURSAL];
  fila[CB_.RAZON] = orig[CB_.RAZON];
  fila[CB_.SOLICITO] = usuario || 'desconocido';
  if (papel === 'DIRECCION') { fila[CB_.APR_DIR] = usuario; fila[CB_.FECHA_DIR] = ahora; }
  if (papel === 'OPERACIONES') { fila[CB_.APR_OPS] = usuario; fila[CB_.FECHA_OPS] = ahora; }
  fila[CB_.ESTATUS] = 'PENDIENTE';
  fila[CB_.REF_BAJA] = idBaja;
  const filaFinal = fila.map(textoSeguroSheet_);
  hoja.appendRow(filaFinal);
  registrarAuditoria_(usuario, 'SOLICITAR_REACTIVAR_CLIENTE', fila[CB_.RFC] + ' | ' + fila[CB_.SUCURSAL], 'REACTIVAR', '', detalle);
  if (!data._skipEmail) notificarBajaCliente_(solicitudBajaDesdeFila_(filaFinal), faltanAprobaciones_(filaFinal));
  return { success: true, id: fila[CB_.ID], faltan: faltanAprobaciones_(filaFinal) };
}

// Aprueba o rechaza una solicitud. Solo dirección u operaciones.
// data: { id, decision: APROBAR|RECHAZAR }
function resolverBajaCliente_(data, usuario) {
  data = data || {};
  const id = String(data.id || '').trim();
  const decision = String(data.decision || '').toUpperCase().trim();
  if (!id || ['APROBAR', 'RECHAZAR'].indexOf(decision) === -1) {
    return { success: false, error: 'Solicitud inválida: se requiere id y decisión APROBAR o RECHAZAR.' };
  }
  const papel = papelBajaCliente_(usuario);
  if (!papel) return { success: false, error: 'Solo dirección u operaciones pueden aprobar o rechazar bajas de clientes.' };

  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  const hoja = hojaBajasCliente_();
  const bajas = hoja.getDataRange().getDisplayValues();
  let idx = -1;
  for (let i = 1; i < bajas.length; i++) { if (bajas[i][CB_.ID] === id) { idx = i; break; } }
  if (idx === -1) return { success: false, error: 'Solicitud no encontrada.' };
  const s = bajas[idx].slice();
  if (s[CB_.ESTATUS] !== 'PENDIENTE') return { success: false, error: 'Esta solicitud ya fue resuelta (' + s[CB_.ESTATUS] + ').' };
  const ref = s[CB_.RFC] + ' | ' + s[CB_.SUCURSAL];
  const ahora = fechaBaja_();
  const escribir = () => hoja.getRange(idx + 1, 1, 1, BAJAS_HEADERS_.length).setValues([s.map(textoSeguroSheet_)]);

  if (decision === 'RECHAZAR') {
    s[CB_.ESTATUS] = 'RECHAZADA';
    s[CB_.RECHAZO] = usuario;
    s[CB_.FECHA_APLICA] = ahora;
    escribir();
    registrarAuditoria_(usuario, 'RECHAZAR_BAJA_CLIENTE', ref, s[CB_.TIPO], '', s[CB_.MOTIVO]);
    return { success: true, estatus: 'RECHAZADA' };
  }

  const col = papel === 'DIRECCION' ? CB_.APR_DIR : CB_.APR_OPS;
  if (String(s[col] || '').trim()) {
    // Con las dos firmas ya puestas, volver a aprobar reintenta aplicarla
    // (p. ej. no se aplicó porque el cliente tenía una OT abierta).
    if (faltanAprobaciones_(s).length) {
      return { success: false, error: 'Ya registraste la aprobación de ' + (papel === 'DIRECCION' ? 'dirección' : 'operaciones') + ' en esta solicitud.' };
    }
  } else {
    s[col] = usuario;
    s[papel === 'DIRECCION' ? CB_.FECHA_DIR : CB_.FECHA_OPS] = ahora;
    registrarAuditoria_(usuario, 'APROBAR_BAJA_CLIENTE', ref, s[CB_.TIPO], '', papel);
  }

  const faltan = faltanAprobaciones_(s);
  if (faltan.length) { escribir(); return { success: true, estatus: 'PENDIENTE', faltan: faltan }; }

  // ── Las dos aprobaciones están: aplicar ─────────────────────────────────
  const sheetCl = ss.getSheetByName(CONFIG.SHEET_CLIENTES);
  if (s[CB_.TIPO] === 'REACTIVAR') {
    let io = -1;
    for (let i = 1; i < bajas.length; i++) { if (bajas[i][CB_.ID] === s[CB_.REF_BAJA]) { io = i; break; } }
    if (io === -1 || bajas[io][CB_.ESTATUS] !== 'DESACTIVADO') {
      s[CB_.ESTATUS] = 'OBSOLETA'; s[CB_.FECHA_APLICA] = ahora; escribir();
      return { success: false, error: 'La baja original ya no está desactivada; la solicitud se marcó como obsoleta.' };
    }
    if (sucursalActivaEnMaestro_(s[CB_.RFC], s[CB_.SUCURSAL], s[CB_.RAZON])) {
      s[CB_.ESTATUS] = 'OBSOLETA'; s[CB_.FECHA_APLICA] = ahora; escribir();
      return { success: false, error: 'Esta sucursal ya tiene un registro activo (se volvió a registrar); no se restauró el registro anterior para no tapar los datos vigentes. La solicitud se marcó como obsoleta.' };
    }
    const filaOrig = deserializarFilaCliente_(bajas[io][CB_.REGISTRO]);
    sheetCl.getRange(sheetCl.getLastRow() + 1, 1, 1, COLUMNAS_CLIENTES_).setValues([filaOrig.map(textoSeguroSheet_)]);
    hoja.getRange(io + 1, CB_.ESTATUS + 1).setValue('REACTIVADO');
    s[CB_.ESTATUS] = 'APLICADA';
    s[CB_.FECHA_APLICA] = ahora;
    escribir();
    registrarAuditoria_(usuario, 'REACTIVAR_CLIENTE', ref, 'CLIENTES_MAESTRO', 'DESACTIVADO', 'ACTIVO');
    return { success: true, estatus: 'APLICADA' };
  }

  const display = sheetCl.getDataRange().getDisplayValues();
  const fi = buscarFilaPorHuella_(display, s[CB_.HUELLA]);
  if (fi === -1) {
    s[CB_.ESTATUS] = 'OBSOLETA'; s[CB_.FECHA_APLICA] = ahora; escribir();
    return { success: false, error: 'El registro cambió o ya no existe desde que se solicitó; la solicitud se marcó como obsoleta.' };
  }
  const hc = String(s[CB_.HUELLA_CONSERVA] || '').trim();
  if (hc && !conservaSigueEnMaestro_(display, s[CB_.HUELLA], hc)) {
    s[CB_.ESTATUS] = 'OBSOLETA'; s[CB_.FECHA_APLICA] = ahora; escribir();
    return { success: false, error: 'El registro que se iba a conservar ya no está en el maestro; para no quedarse sin ninguno, no se eliminó. La solicitud se marcó como obsoleta.' };
  }
  const abiertas = otsAbiertasCliente_(leerOrdenesParaBajas_(), display[fi][CL.RFC], display[fi][CL.SUCURSAL], display[fi][CL.RAZON_SOCIAL]);
  if (abiertas.length) {
    escribir(); // las firmas quedan; al cerrarse las OT, «Aprobar» de nuevo la aplica
    return { success: false, error: 'Aprobación registrada, pero no se aplicó: el cliente tiene OT abiertas (' + abiertas.join(', ') + '). Cuando se cierren, pulsa «Aprobar» de nuevo para aplicarla.' };
  }
  const valores = sheetCl.getRange(fi + 1, 1, 1, COLUMNAS_CLIENTES_).getValues()[0];
  s[CB_.REGISTRO] = serializarFilaCliente_(valores);
  s[CB_.ESTATUS] = s[CB_.TIPO] === 'DESACTIVAR' ? 'DESACTIVADO' : 'ELIMINADO';
  s[CB_.FECHA_APLICA] = ahora;
  escribir();               // primero el respaldo en CLIENTES_ELIMINADOS…
  sheetCl.deleteRow(fi + 1); // …después sale del maestro
  registrarAuditoria_(usuario, s[CB_.TIPO] === 'DESACTIVAR' ? 'DESACTIVAR_CLIENTE' : 'ELIMINAR_CLIENTE', ref, 'CLIENTES_MAESTRO', 'ACTIVO', s[CB_.ESTATUS]);
  return { success: true, estatus: s[CB_.ESTATUS] };
}

// =========================================================================
// FASE 2: BÚSQUEDA Y REGISTRO DE OT
// =========================================================================
function fase2_BuscarClienteRFC(rfcBuscado) {
  if(!rfcBuscado) return { found: false, error: 'RFC vacío' };
  const sheet = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID).getSheetByName(CONFIG.SHEET_CLIENTES);
  const data = sheet.getDataRange().getValues();
  let sucursalesEncontradas = [];
  let razonSocialFija = "";
  let setSucursalesUnicas = new Set();
  for (let i = data.length - 1; i >= 1; i--) {
    const rfcFila = String(data[i][CL.RFC]).toUpperCase().trim();
    if (rfcFila === rfcBuscado.toUpperCase().trim()) {
      const nombreSucursal = String(data[i][CL.SUCURSAL]).trim() || 'Matriz';
      if (!setSucursalesUnicas.has(nombreSucursal)) {
        setSucursalesUnicas.add(nombreSucursal);
        if (!razonSocialFija) razonSocialFija = data[i][CL.RAZON_SOCIAL];
        sucursalesEncontradas.push({
          razon_social:         data[i][CL.RAZON_SOCIAL],
          sucursal:             nombreSucursal,
          rfc:                  data[i][CL.RFC],
          nombre_solicitante:   data[i][CL.SOLICITANTE],
          correo_informe:       data[i][CL.CORREO],
          telefono_empresa:     data[i][CL.TELEFONO],
          representante_legal:  data[i][CL.REPRESENTANTE],
          direccion_evaluacion: data[i][CL.DIRECCION],
          giro:                 data[i][CL.GIRO],
          registro_patronal:    data[i][CL.REGISTRO_PATRONAL],
          capacidad_instalada:  data[i][CL.CAP_INSTALADA],
          capacidad_operacion:  data[i][CL.CAP_OPERACION],
          dias_turnos_horarios: data[i][CL.DIAS_TURNOS],
          responsable:          data[i][CL.RESPONSABLE],
          telefono_responsable: data[i][CL.TEL_RESPONSABLE],
          nombre_dirigido:      data[i][CL.NOMBRE_DIRIGIDO],
          puesto_dirigido:      data[i][CL.PUESTO_DIRIGIDO],
          link_drive_cliente:   data[i][CL.LINK_DRIVE],
          asesor_consultor:     data[i][CL.ASESOR_CONSULTOR]
        });
      }
    }
  }
  if (sucursalesEncontradas.length > 0) {
    return { found: true, razon_social: razonSocialFija, sucursales: sucursalesEncontradas };
  }
  return { found: false };
}
function fase2_BuscarClienteNombre(nombreBuscado) {
  if(!nombreBuscado || nombreBuscado.length < 3) return { found: false, error: 'Nombre demasiado corto (mínimo 3 caracteres)' };
  const sheet = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID).getSheetByName(CONFIG.SHEET_CLIENTES);
  const data = sheet.getDataRange().getValues();
  var resultados = [];
  var setUnicos = new Set();
  var termino = nombreBuscado.toUpperCase().trim();
  for (var i = data.length - 1; i >= 1; i--) {
    var razonSocial = String(data[i][CL.RAZON_SOCIAL]).toUpperCase().trim();
    if (razonSocial.indexOf(termino) !== -1) {
      var nombreSucursal = String(data[i][CL.SUCURSAL]).trim() || 'Matriz';
      var clave = razonSocial + '||' + nombreSucursal;
      if (!setUnicos.has(clave)) {
        setUnicos.add(clave);
        resultados.push({
          razon_social:         data[i][CL.RAZON_SOCIAL],
          sucursal:             nombreSucursal,
          rfc:                  data[i][CL.RFC],
          nombre_solicitante:   data[i][CL.SOLICITANTE],
          correo_informe:       data[i][CL.CORREO],
          telefono_empresa:     data[i][CL.TELEFONO],
          representante_legal:  data[i][CL.REPRESENTANTE],
          direccion_evaluacion: data[i][CL.DIRECCION],
          giro:                 data[i][CL.GIRO],
          registro_patronal:    data[i][CL.REGISTRO_PATRONAL],
          capacidad_instalada:  data[i][CL.CAP_INSTALADA],
          capacidad_operacion:  data[i][CL.CAP_OPERACION],
          dias_turnos_horarios: data[i][CL.DIAS_TURNOS],
          responsable:          data[i][CL.RESPONSABLE],
          telefono_responsable: data[i][CL.TEL_RESPONSABLE],
          nombre_dirigido:      data[i][CL.NOMBRE_DIRIGIDO],
          puesto_dirigido:      data[i][CL.PUESTO_DIRIGIDO],
          link_drive_cliente:   data[i][CL.LINK_DRIVE],
          asesor_consultor:     data[i][CL.ASESOR_CONSULTOR]
        });
      }
    }
  }
  if (resultados.length > 0) {
    return { found: true, resultados: resultados };
  }
  return { found: false };
}
function fase2_RegistrarOT(data) {
  if (!data || !data.ot_folio || !data.cliente_razon_social || !data.sucursal || !data.rfc) {
    return { success: false, error: 'Faltan datos obligatorios de la OT: folio, cliente, sucursal o RFC.' };
  }
  data.ot_folio = normalizarFolioOT_(data.ot_folio);
  if (!folioCoincideConSerieOTC_(data.ot_folio, data.tipo_orden)) {
    return {
      success: false,
      code: 'SERIE_FOLIO_INCONSISTENTE',
      error: 'El folio y la serie no coinciden: un folio OTC solo se registra con la serie OTC, y la serie OTC solo con folio OTC.'
    };
  }
  if (esSerieOTC_(data.tipo_orden)) {
    const nomsEnOtc = serviciosNomEnLista_(data.nom_servicio);
    if (nomsEnOtc.length) {
      return {
        success: false,
        code: 'NOM_EN_OTC',
        error: 'La serie OTC es para servicios sin informe (capacitación, protección civil…). Registra ' +
          nomsEnOtc.join(', ') + ' en una OT u OTB.'
      };
    }
  }
  // Un folio ya registrado no se vuelve a escribir; OT2610-11 y OT2610-0011 son el mismo.
  const sheetOt = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID).getSheetByName(CONFIG.SHEET_OT);
  const foliosExistentes = sheetOt ? sheetOt.getRange(1, CO.OT + 1, Math.max(1, sheetOt.getLastRow()), 1).getDisplayValues() : [];
  if (foliosExistentes.some(r => normalizarFolioOT_(r[0]) === data.ot_folio)) {
    return {
      success: false,
      code: 'FOLIO_DUPLICADO',
      error: 'El folio ' + data.ot_folio + ' ya está registrado. Usa el siguiente sugerido.'
    };
  }
  // Cliente dado de baja (SEADB → Clientes) sin registro activo: no admite OT
  // nuevas aunque el formulario se haya cargado antes de aprobarse la baja.
  const bajaCliente = sucursalDadaDeBaja_(data.rfc, data.sucursal, data.cliente_razon_social);
  if (bajaCliente) {
    return {
      success: false,
      code: 'CLIENTE_DADO_DE_BAJA',
      error: 'Este cliente/sucursal está ' + (bajaCliente === 'DESACTIVADO' ? 'desactivado' : 'eliminado') +
        ' (SEADB → Clientes). No se pueden registrarle OT nuevas' +
        (bajaCliente === 'DESACTIVADO' ? '; si volvió a operar, solicita su reactivación.' : '.')
    };
  }
  // No confiar a ciegas en el enlace recibido: sólo se acepta si resuelve a
  // una carpeta real de Drive que corresponda al RFC+sucursal de la OT (un ID
  // con formato válido puede estar mal tecleado, ser un archivo o pertenecer
  // a otro cliente).
  let folderId = '';
  const suppliedFolder = getFolderByDriveLinkSafe_(String(data.link_drive_cliente || '').trim());
  if (suppliedFolder && folderMatchesClientBranch_(suppliedFolder, data.rfc, data.sucursal, data.cliente_razon_social)) {
    folderId = suppliedFolder.getId();
  }
  if (!folderId) {
    // Fallback server-side: frontends antiguos, filas históricas con Link
    // Drive vacío o enlaces que no pasaron la validación anterior. La
    // resolución es la misma que usa SEAOT (RFC+sucursal), así que el
    // servidor nunca es más estricto que el frontend actualizado.
    const resolved = fase2_ResolverCarpetaCliente_(data.rfc, data.sucursal, data.cliente_razon_social);
    if (resolved && resolved.found && resolved.linkDrive) {
      folderId = extractDriveFolderId_(resolved.linkDrive);
    }
  }
  if (!folderId) {
    return {
      success: false,
      code: 'CARPETA_NO_ENCONTRADA',
      error: 'No existe una carpeta exacta en Drive para este RFC y sucursal. Registra o corrige el cliente en SEAPD.'
    };
  }
  // Se guarda siempre la forma canónica, aunque la fila tuviera un link legado.
  const linkDrive = canonicalDriveFolderLink_(folderId);

  const sheet = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID).getSheetByName(CONFIG.SHEET_OT);
  if (!sheet || sheet.getMaxColumns() < 17) {
    return { success: false, error: 'La hoja ORDENES_TRABAJO no cumple el contrato vigente A-Q. No se escribió ningún dato.' };
  }

  // Contrato inmutable A-Q: no se agregan, eliminan ni reordenan columnas.
  sheet.appendRow([
    new Date(),
    data.ot_folio || '',
    data.tipo_orden || 'OTA',
    data.nom_servicio || '',
    data.cliente_razon_social || '',
    data.sucursal || '',
    data.rfc || '',
    data.personal_asignado || '',
    data.fecha_visita || '',
    data.fecha_entrega_limite || '',
    '',               // K: FECHA_REAL
    'NO INICIADO',    // L: ESTATUS_EXTERNO
    linkDrive,        // M: LINK_DRIVE
    data.observaciones || '', // N: OBSERVACIONES
    '',               // O: FECHA_PAUSA
    '',               // P: MOTIVO_PAUSA
    ''                // Q: FECHA_INFO_COMPLETA
  ]);
  return { success: true, message: 'OT Registrada correctamente', folio: data.ot_folio };
}
// =========================================================================
// FASE 3: SISTEMA DE EXPEDIENTES
// =========================================================================
// Resolución segura de la carpeta del cliente:
//   1) Coincidencia exacta RFC+sucursal en CLIENTES_MAESTRO.
//   2) Link de OT/payload sólo si carpeta y padre coinciden con sucursal/RFC.
//   3) Ruta exacta en Drive. Si no existe, se detiene sin crear en raíz.

function normalizeOtForSeainf_(ot) {
  return String(ot == null ? '' : ot).trim().toUpperCase();
}

// Acepta el formato canónico /folders/<id> y los formatos legados que aún
// viven en filas históricas de CLIENTES_MAESTRO: open?id=, uc?id=,
// folderview?id= y el ID suelto pegado sin URL.
function extractDriveFolderId_(link) {
  const value = String(link || '').trim();
  if (!value) return '';
  const canonical = value.match(/folders\/([a-zA-Z0-9_-]+)/);
  if (canonical) return canonical[1];
  const byParam = value.match(/[?&#]id=([a-zA-Z0-9_-]{10,})/);
  if (byParam) return byParam[1];
  const bare = value.match(/^[a-zA-Z0-9_-]{25,}$/);
  return bare ? bare[0] : '';
}

function canonicalDriveFolderLink_(id) {
  return id ? 'https://drive.google.com/drive/folders/' + id : '';
}

function getFolderByDriveLinkSafe_(link) {
  const id = extractDriveFolderId_(link);
  if (!id) return null;
  try { return DriveApp.getFolderById(id); } catch (e) { return null; }
}

// ¿Alguna fila del maestro tiene registrada esta carpeta?
function carpetaAsignadaEnMaestro_(allData, folderId) {
  for (let i = 1; i < allData.length; i++) {
    if (extractDriveFolderId_(allData[i][CL.LINK_DRIVE]) === folderId) return true;
  }
  return false;
}

function canReuseParentByRfc_(rfc) {
  const normalized = String(rfc || '').toUpperCase().trim();
  return !!normalized && normalized !== 'SIN_RFC';
}

function isParentFolderForRfc_(folderName, rfc) {
  const name = String(folderName || '').toUpperCase().trim();
  const expectedRfc = String(rfc || '').toUpperCase().trim();
  if (!expectedRfc || name.indexOf(expectedRfc) !== 0) return false;
  if (name.length === expectedRfc.length) return true;
  return /[^A-Z0-9Ñ&]/.test(name.charAt(expectedRfc.length));
}

// El RFC es el identificador del cliente y es obligatorio en todo registro,
// así que es lo único que se acepta para atar una carpeta a un cliente. Se
// admite en cualquier posición del nombre mientras aparezca delimitado (los
// caracteres vecinos no son alfanuméricos): así la convención de SEAPD
// "RFC - Razón Social" y una carpeta manual "RAZON SOCIAL (RFC)" cuentan,
// pero un RFC incrustado dentro de otra palabra no.
// Deliberadamente NO se identifica por razón social: dos clientes pueden
// tener nombres donde uno es prefijo del otro (p. ej. "BODEGA CRUZ AZUL" y
// "BODEGA CRUZ AZUL DEL CENTRO") y una carpeta sin RFC no puede probar por
// sí sola a cuál pertenece.
function rfcAppearsDelimited_(folderName, rfc) {
  const name = String(folderName || '').toUpperCase().trim();
  const expectedRfc = String(rfc || '').toUpperCase().trim();
  if (!expectedRfc) return false;
  let idx = name.indexOf(expectedRfc);
  while (idx !== -1) {
    const before = idx === 0 ? '' : name.charAt(idx - 1);
    const afterIdx = idx + expectedRfc.length;
    const after = afterIdx >= name.length ? '' : name.charAt(afterIdx);
    if ((!before || /[^A-Z0-9Ñ&]/.test(before)) && (!after || /[^A-Z0-9Ñ&]/.test(after))) return true;
    idx = name.indexOf(expectedRfc, idx + 1);
  }
  return false;
}

// Identifica la carpeta de sucursal de un cliente. El nombre de la carpeta
// debe coincidir con la sucursal y su padre debe llevar el RFC delimitado —
// el RFC es el único identificador que prueba a qué cliente pertenece una
// carpeta, y es un dato obligatorio en todo registro.
function folderMatchesClientBranch_(folder, rfc, sucursal, razonSocial) {
  if (!folder) return false;
  if (!mismaSucursal_(folder.getName(), sucursal)) return false;

  const expectedRfc = String(rfc || '').toUpperCase().trim();
  if (!expectedRfc) return false;
  const expectedSinRfcParent = 'SIN_RFC - ' + cleanCompanyName(razonSocial || 'Cliente');
  const parents = folder.getParents();
  while (parents.hasNext()) {
    const parentName = parents.next().getName();
    if (expectedRfc === 'SIN_RFC') {
      if (razonSocial && parentName === expectedSinRfcParent) return true;
    } else if (rfcAppearsDelimited_(parentName, expectedRfc)) {
      return true;
    }
  }
  return false;
}

function findExactClientBranchFolder_(rfc, sucursal, razonSocial) {
  if (!rfc || !sucursal) return null;
  const sheetCli = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID).getSheetByName(CONFIG.SHEET_CLIENTES);
  if (!sheetCli) return null;
  const rows = sheetCli.getDataRange().getValues();
  const expectedRfc = String(rfc).toUpperCase().trim();
  const expectedCompany = cleanCompanyName(razonSocial || '');

  for (let i = rows.length - 1; i >= 1; i--) {
    if (String(rows[i][CL.RFC]).toUpperCase().trim() !== expectedRfc) continue;
    if (!mismaSucursal_(rows[i][CL.SUCURSAL], sucursal)) continue;
    if (expectedRfc === 'SIN_RFC' &&
        (!expectedCompany || cleanCompanyName(rows[i][CL.RAZON_SOCIAL] || '') !== expectedCompany)) continue;
    const folder = getFolderByDriveLinkSafe_(rows[i][CL.LINK_DRIVE]);
    if (folder && folderMatchesClientBranch_(folder, expectedRfc, sucursal, razonSocial)) return folder;
  }
  return null;
}

function escapeDriveQueryValue_(value) {
  return String(value || '')
    .replace(/\\/g, '\\\\')
    .replace(/'/g, "\\'");
}

function buildClientParentFolderQuery_(rfc, razonSocial) {
  const expectedRfc = String(rfc || '').toUpperCase().trim();
  const expectedSinRfcParent = 'SIN_RFC - ' + cleanCompanyName(razonSocial || 'Cliente');
  const expectedName = expectedRfc === 'SIN_RFC' ? expectedSinRfcParent : expectedRfc;
  const operator = expectedRfc === 'SIN_RFC' ? ' = ' : ' contains ';
  return "title" + operator + "'" + escapeDriveQueryValue_(expectedName) + "' and trashed = false";
}

function findClientBranchByExactPath_(rfc, razonSocial, sucursal) {
  if (!rfc || !sucursal) return null;
  const root = DriveApp.getFolderById(CONFIG.FOLDER_ID);
  const expectedRfc = String(rfc).toUpperCase().trim();
  const expectedSinRfcParent = 'SIN_RFC - ' + cleanCompanyName(razonSocial || 'Cliente');

  // Folder.searchFolders limita la consulta a los hijos directos de la raíz.
  // Drive filtra por nombre antes de devolver el iterador: no enumeramos los N
  // clientes cada vez que una fila histórica carece de Link Drive. La búsqueda
  // sigue limitada a hijos directos de CONFIG.FOLDER_ID: carpetas anidadas más
  // profundo sólo se alcanzan vía el Link Drive de la fila del cliente.
  return scanParentsForBranch_(
    root.searchFolders(buildClientParentFolderQuery_(expectedRfc, razonSocial)),
    expectedRfc, razonSocial, sucursal, expectedSinRfcParent
  );
}

function scanParentsForBranch_(parents, expectedRfc, razonSocial, sucursal, expectedSinRfcParent) {
  while (parents.hasNext()) {
    const parent = parents.next();
    if (expectedRfc === 'SIN_RFC') {
      if (parent.getName() !== expectedSinRfcParent) continue;
    } else if (!rfcAppearsDelimited_(parent.getName(), expectedRfc)) {
      continue;
    }

    // Las sucursales de un cliente son pocas. Aquí se conserva la comparación
    // normalizada para tolerar nombres históricos creados manualmente.
    const branches = parent.getFolders();
    while (branches.hasNext()) {
      const branch = branches.next();
      if (mismaSucursal_(branch.getName(), sucursal)) return branch;
    }
  }
  return null;
}

function fase2_ResolverCarpetaCliente_(rfc, sucursal, razonSocial) {
  const expectedRfc = String(rfc || '').toUpperCase().trim();
  const expectedBranch = String(sucursal || '').trim();
  const expectedCompany = String(razonSocial || '').trim();
  if (!expectedRfc || !expectedBranch || (expectedRfc === 'SIN_RFC' && !expectedCompany)) {
    return { success: false, found: false, code: 'PARAMETROS_INVALIDOS' };
  }

  let folder = findExactClientBranchFolder_(expectedRfc, expectedBranch, expectedCompany);
  if (!folder) folder = findClientBranchByExactPath_(expectedRfc, expectedCompany, expectedBranch);
  if (!folder) return { success: true, found: false, code: 'CARPETA_NO_ENCONTRADA' };
  return { success: true, found: true, linkDrive: folder.getUrl() };
}

function resolveClientBranchFolder_(info, otRow) {
  const company = info.cliente || info.razon_social || '';

  // Fuente canónica: coincidencia exacta RFC+sucursal en CLIENTES_MAESTRO.
  const exact = findExactClientBranchFolder_(info.rfc, info.sucursal, company);
  if (exact) return exact;

  // Compatibilidad con OTs existentes: aceptamos enlaces guardados únicamente
  // si la carpeta, su padre y —para SIN_RFC— la empresa coinciden.
  const candidates = [
    otRow ? otRow[CO.LINK_DRIVE] : '',
    info.linkDrive || ''
  ];
  for (let i = 0; i < candidates.length; i++) {
    const folder = getFolderByDriveLinkSafe_(candidates[i]);
    if (folderMatchesClientBranch_(folder, info.rfc, info.sucursal, company)) return folder;
  }

  // Último intento seguro: ruta exacta por RFC+sucursal. Nunca se elige otra
  // sucursal y nunca se utiliza la carpeta raíz.
  return findClientBranchByExactPath_(info.rfc, company, info.sucursal);
}

/**
 * Busca la fila vigente de ORDENES_TRABAJO para una OT, recorriendo de abajo hacia arriba.
 */
function findOtRowForSeainf_(sheetValues, ot, options) {
  const values = Array.isArray(sheetValues) ? sheetValues : [];
  const normalizedOt = normalizeOtForSeainf_(ot);
  if (!normalizedOt || values.length < 2) return null;

  const opts = options || {};
  const minSheetRow = Math.max(2, Number(opts.minSheetRow) || 2);
  const startIndex = Math.max(1, minSheetRow - 1);

  for (let i = values.length - 1; i >= startIndex; i--) {
    if (normalizeOtForSeainf_(values[i][CO.OT]) === normalizedOt) {
      return { arrayIndex: i, sheetRow: i + 1 };
    }
  }
  return null;
}

function findExistingExpediente_(sheetInf, ot) {
  if (!sheetInf) return { found: false };
  const rows = sheetInf.getDataRange().getValues();
  const normalizedOt = normalizeOtForSeainf_(ot);
  for (let i = rows.length - 1; i >= 1; i--) {
    if (normalizeOtForSeainf_(rows[i][CI.OT]) !== normalizedOt) continue;
    const link = String(rows[i][CI.LINK_DRIVE] || '');
    return {
      found: true,
      link: link,
      folder: getFolderByDriveLinkSafe_(link),
      sheetRow: i + 1
    };
  }
  return { found: false };
}

function ensureExpedienteSubfolders_(expedienteFolder) {
  const names = CONFIG.FOLDER_STRUCTURE;
  const folders = {};
  const existing = expedienteFolder.getFolders();
  while (existing.hasNext()) {
    const folder = existing.next();
    Object.keys(names).forEach(function(key) {
      if (!folders[key] && folder.getName() === names[key]) folders[key] = folder;
    });
  }
  Object.keys(names).forEach(function(key) {
    if (!folders[key]) folders[key] = expedienteFolder.createFolder(names[key]);
  });
  return folders;
}

function sanitizeFolderName_(name) {
  return String(name || 'Sin_nombre')
    .replace(/[^a-z0-9áéíóúñü ._-]/gi, '_')
    .substring(0, 180);
}

function sanitizeDriveFileName_(fileName) {
  const raw = String(fileName || 'archivo').trim();
  const lastDot = raw.lastIndexOf('.');
  const extCandidate = lastDot > 0 ? raw.substring(lastDot).replace(/[^a-z0-9.]/gi, '') : '';
  const ext = /^\.[a-z0-9]+$/i.test(extCandidate) ? extCandidate : '';
  const sourceBase = ext && lastDot > 0 ? raw.substring(0, lastDot) : raw;
  const base = sourceBase
    .replace(/[^a-z0-9áéíóúñü ._-]/gi, '_')
    .replace(/[. ]+$/g, '')
    .trim() || 'archivo';
  const maxBase = Math.max(1, 180 - ext.length);
  return base.substring(0, maxBase).replace(/[. ]+$/g, '') + ext.substring(0, 20);
}

function validateDriveFiles_(files) {
  const valid = [];
  const rejected = [];
  (files || []).forEach(function(file) {
    if (!file || !file.content) {
      rejected.push({ name: file && file.name ? file.name : 'archivo', error: 'Contenido vacío.' });
      return;
    }
    const check = validarArchivo_(file.content, file.type || '', file.name || 'archivo');
    if (!check.valid) {
      rejected.push({ name: file.name || 'archivo', error: check.error });
      return;
    }
    valid.push(file);
  });
  return { valid: valid, rejected: rejected };
}

function versionedFileName_(folder, fileName) {
  const lastDot = fileName.lastIndexOf('.');
  const base = lastDot > 0 ? fileName.substring(0, lastDot) : fileName;
  const ext = lastDot > 0 ? fileName.substring(lastDot) : '';
  let version = 2;
  let candidate = base + ' (v' + version + ')' + ext;
  while (folder.getFilesByName(candidate).hasNext()) {
    version++;
    candidate = base + ' (v' + version + ')' + ext;
  }
  return candidate;
}

function driveFileMatchesBlob_(file, blob) {
  if (Number(file.getSize()) !== Number(blob.getBytes().length)) return false;
  try {
    const currentDigest = Utilities.computeDigest(
      Utilities.DigestAlgorithm.MD5,
      file.getBlob().getBytes()
    );
    const incomingDigest = Utilities.computeDigest(
      Utilities.DigestAlgorithm.MD5,
      blob.getBytes()
    );
    return currentDigest.join(',') === incomingDigest.join(',');
  } catch (err) {
    // Ante una comparación inconclusa se conserva el archivo entrante como
    // versión; nunca se descarta por asumir que es un reintento.
    Logger.log('No se pudo comparar contenido de "' + file.getName() + '": ' + err.message);
    return false;
  }
}

function storeBlobSafely_(folder, blob) {
  const safeName = sanitizeDriveFileName_(blob.getName());
  blob.setName(safeName);
  const existing = folder.getFilesByName(safeName);
  if (existing.hasNext()) {
    const current = existing.next();
    if (driveFileMatchesBlob_(current, blob)) {
      return { created: false, skipped: true, versioned: false, name: safeName };
    }
    const versionedName = versionedFileName_(folder, safeName);
    blob.setName(versionedName);
    folder.createFile(blob);
    return { created: true, skipped: false, versioned: true, name: versionedName };
  }
  folder.createFile(blob);
  return { created: true, skipped: false, versioned: false, name: safeName };
}

function uploadValidatedFiles_(expedienteFolder, folders, validFiles) {
  const summary = { accepted: 0, skipped: 0, versioned: 0 };
  (validFiles || []).forEach(function(file) {
    const decoded = Utilities.base64Decode(file.content);
    const mime = normalizedMimeType_(file.type || '', file.name || '');
    const blob = Utilities.newBlob(decoded, mime, sanitizeDriveFileName_(file.name || 'archivo'));
    const target = folders[file.category] || expedienteFolder;
    const stored = storeBlobSafely_(target, blob);
    if (stored.skipped) summary.skipped++;
    if (stored.created) summary.accepted++;
    if (stored.versioned) summary.versioned++;
  });
  return summary;
}

// Fecha de entrega capturada en SEAINF (propuesta: visita + 20 días, editable
// porque algunos servicios tienen otro plazo). Acepta yyyy-MM-dd (input date)
// o dd/MM/yyyy y la guarda como dd/MM/yyyy; si no es válida devuelve ''.
function fechaEntregaInforme_(valor) {
  const s = String(valor == null ? '' : valor).trim();
  let m = s.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  let y, mo, d;
  if (m) { y = +m[1]; mo = +m[2]; d = +m[3]; }
  else {
    m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
    if (!m) return '';
    d = +m[1]; mo = +m[2]; y = +m[3];
  }
  const fecha = new Date(y, mo - 1, d);
  if (fecha.getFullYear() !== y || fecha.getMonth() !== mo - 1 || fecha.getDate() !== d) return '';
  return Utilities.formatDate(fecha, CONFIG.TIMEZONE, 'dd/MM/yyyy');
}

function fase3_CrearExpediente(payload) {
  const info = payload && payload.data ? payload.data : {};
  const files = payload && payload.files ? payload.files : [];

  if (!info.ot) {
    return { success: false, error: 'Faltan OT o número de informe.' };
  }
  const numInforme = String(info.numInforme == null ? '' : info.numInforme).trim();
  if (numInforme && !/^EA-.*-\d{4}$/.test(numInforme)) {
    return { success: false, error: 'Número de informe inválido.' };
  }

  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  const sheet = ss.getSheetByName(CONFIG.SHEET_OT);
  const sheetInf = ss.getSheetByName(CONFIG.SHEET_INFORMES);
  if (!sheet || sheet.getMaxColumns() < 17 || !sheetInf || sheetInf.getMaxColumns() < 17) {
    return { success: false, error: 'El contrato actual A-Q de ORDENES_TRABAJO o A-Q de INFORMES no coincide. No se modificó ninguna hoja.' };
  }

  const values = sheet.getDataRange().getValues();
  const otMatch = findOtRowForSeainf_(values, info.ot, { minSheetRow: 2 });
  if (!otMatch) return { success: false, error: 'OT no encontrada.' };

  const otRow = values[otMatch.arrayIndex];
  // La serie la decide la OT registrada (col C), no el payload: OTC nunca lleva
  // número de informe y las demás series siempre lo llevan.
  const esOTC = esSerieOTC_(otRow[CO.TIPO]);
  if (esOTC && numInforme) {
    return { success: false, error: 'Las OTs de la serie OTC no llevan número de informe. No se creó el expediente.' };
  }
  if (!esOTC && !numInforme) {
    return { success: false, error: 'Faltan OT o número de informe.' };
  }
  info.numInforme = numInforme;
  // Normalizar primero desde la fuente canónica; después validar.
  info.rfc = String(otRow[CO.RFC] || info.rfc || '').trim();
  info.sucursal = String(otRow[CO.SUCURSAL] || info.sucursal || '').trim();
  info.cliente = String(otRow[CO.CLIENTE] || info.cliente || '').trim();
  if (!info.rfc || !info.sucursal) {
    return { success: false, error: 'La OT no contiene RFC o sucursal. No se creó el expediente.' };
  }

  const validation = validateDriveFiles_(files);
  if (files.length > 0 && validation.valid.length === 0) {
    return {
      success: false,
      error: 'Ningún archivo del lote es compatible.',
      rejectedFiles: validation.rejected
    };
  }

  // Idempotencia recuperable: un reintento carga los archivos faltantes en el
  // expediente registrado, en vez de descartarlos.
  const existingExpediente = findExistingExpediente_(sheetInf, info.ot);
  if (existingExpediente.found) {
    if (!existingExpediente.folder) {
      return { success: false, error: 'La OT ya tiene un expediente registrado, pero su enlace de Drive no es accesible.' };
    }
    const existingFolders = ensureExpedienteSubfolders_(existingExpediente.folder);
    try {
      const summary = uploadValidatedFiles_(existingExpediente.folder, existingFolders, validation.valid);
      return {
        success: true,
        partial: validation.rejected.length > 0,
        alreadyExists: true,
        url: existingExpediente.folder.getUrl(),
        acceptedFiles: summary.accepted,
        skippedFiles: summary.skipped,
        versionedFiles: summary.versioned,
        rejectedFiles: validation.rejected
      };
    } catch (err) {
      return { success: false, partial: true, error: 'No se pudo completar el expediente existente: ' + err.message, url: existingExpediente.folder.getUrl() };
    }
  }

  const branchFolder = resolveClientBranchFolder_(info, otRow);
  if (!branchFolder) {
    return {
      success: false,
      code: 'CARPETA_NO_ENCONTRADA',
      error: 'No se encontró una carpeta exacta para el RFC y la sucursal. No se creó el expediente en otra sucursal ni en la raíz.'
    };
  }

  const consecutivoMatch = numInforme.match(/-(\d{4})$/);
  const consecutivoPrefix = consecutivoMatch ? consecutivoMatch[1] : '0000';
  // OTC no tiene consecutivo de informe: su expediente se nombra por el folio.
  const folderName = sanitizeFolderName_(
    '02_Expediente_' + (esOTC ? '' : consecutivoPrefix + '_') + info.ot + '_' + info.nom
  );

  const sameName = branchFolder.getFoldersByName(folderName);
  const expedienteFolder = sameName.hasNext() ? sameName.next() : branchFolder.createFolder(folderName);
  const folders = ensureExpedienteSubfolders_(expedienteFolder);

  let summary;
  try {
    summary = uploadValidatedFiles_(expedienteFolder, folders, validation.valid);
  } catch (err) {
    return {
      success: false,
      partial: true,
      error: 'La carpeta fue creada, pero falló la carga de archivos: ' + err.message,
      url: expedienteFolder.getUrl()
    };
  }

  sheetInf.appendRow([
    new Date(),
    info.numInforme || '',
    otRow[CO.TIPO] || '',
    info.ot || '',
    otRow[CO.NOM] || '',
    otRow[CO.CLIENTE] || '',
    info.solicitante || '',
    otRow[CO.RFC] || '',
    info.telefono || '',
    info.direccion || '',
    info.fechaServicio || otRow[CO.FECHA_VISITA] || '',
    fechaEntregaInforme_(info.entrega) || otRow[CO.FECHA_ENTREGA] || '',
    info.esCapacitacion || 'NO',
    'NO INICIADO',
    expedienteFolder.getUrl(),
    otRow[CO.PERSONAL] || '',
    otRow[CO.SUCURSAL] || ''
  ]);

  return {
    success: true,
    partial: validation.rejected.length > 0,
    url: expedienteFolder.getUrl(),
    acceptedFiles: summary.accepted,
    skippedFiles: summary.skipped,
    versionedFiles: summary.versioned,
    rejectedFiles: validation.rejected
  };
}

function fase3_AddFilesToExpediente(payload) {
  const ot = payload && payload.ot;
  const files = payload && payload.files ? payload.files : [];
  if (!ot) return { success: false, error: 'Falta OT' };

  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  const sheetInf = ss.getSheetByName(CONFIG.SHEET_INFORMES);
  const existing = findExistingExpediente_(sheetInf, ot);
  if (!existing.found || !existing.folder) {
    return { success: false, error: 'No se encontró el expediente registrado para OT: ' + ot };
  }

  // La URL del lote es sólo una confirmación: debe ser exactamente la misma
  // carpeta registrada en INFORMES para la OT solicitada.
  const suppliedUrl = String(payload.expedienteUrl || '').trim();
  const suppliedId = extractDriveFolderId_(suppliedUrl);
  if (suppliedUrl && !suppliedId) {
    return { success: false, error: 'La URL del lote no es una carpeta válida de Drive.' };
  }
  if (suppliedId && suppliedId !== existing.folder.getId()) {
    return { success: false, error: 'La URL del lote no corresponde al expediente registrado para la OT.' };
  }
  const expedienteFolder = existing.folder;

  const validation = validateDriveFiles_(files);
  if (files.length > 0 && validation.valid.length === 0) {
    return {
      success: false,
      error: 'Ningún archivo del lote es compatible.',
      rejectedFiles: validation.rejected
    };
  }

  const folders = ensureExpedienteSubfolders_(expedienteFolder);
  try {
    const summary = uploadValidatedFiles_(expedienteFolder, folders, validation.valid);
    return {
      success: true,
      partial: validation.rejected.length > 0,
      url: expedienteFolder.getUrl(),
      acceptedFiles: summary.accepted,
      skippedFiles: summary.skipped,
      versionedFiles: summary.versioned,
      rejectedFiles: validation.rejected
    };
  } catch (err) {
    return {
      success: false,
      partial: true,
      error: 'El lote quedó incompleto: ' + err.message,
      url: expedienteFolder.getUrl()
    };
  }
}
// =========================================================================
// getOrdenesSafe_ — devuelve el contrato vigente para SEAINF, incluido el
// enlace de sucursal que será validado nuevamente antes de crear el expediente
// =========================================================================
function getOrdenesSafe_() {
  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  const sheet = ss.getSheetByName(CONFIG.SHEET_OT);
  const values = sheet.getDataRange().getDisplayValues();

  // OTs que YA tienen expediente (fila en INFORMES con número de informe; en la
  // serie OTC, que no lleva número, basta la fila del expediente).
  // Regla del negocio: una OT = un expediente → una vez generado, desaparece
  // del selector de "Nuevo Expediente".
  const otsConInforme = {};
  try {
    const sheetInf = ss.getSheetByName(CONFIG.SHEET_INFORMES);
    const infValues = sheetInf.getDataRange().getDisplayValues().slice(1);
    infValues.forEach(row => {
      const num = String(row[CI.NUM_INFORME] || '').trim();
      const otInf = normalizeOtForSeainf_(row[CI.OT]);
      if (otInf && (num || esSerieOTC_(row[CI.TIPO_ORDEN]))) otsConInforme[otInf] = true;
    });
  } catch (e) {
    Logger.log('getOrdenesSafe_: no se pudo leer INFORMES para filtrar OTs con expediente: ' + e.message);
  }

  // OTs cerradas (entregadas, finalizadas o canceladas). Las órdenes migradas
  // del sistema anterior quedaron con una fila por informe/NOM bajo el mismo
  // folio, y cambiar el estatus solo actualizaba una de ellas: basta con que
  // cualquier fila de la OT esté cerrada para sacarla del selector.
  const otsCerradas = {};
  values.slice(1).forEach(row => {
    const estatus = String(row[CO.ESTATUS_EXTERNO] || '').trim().toUpperCase();
    if (ESTATUS_EXTERNO_CERRADOS_SEAINF_.indexOf(estatus) !== -1) {
      otsCerradas[normalizeOtForSeainf_(row[CO.OT])] = true;
    }
  });

  const vistas = {};
  const ordenes = values.slice(1).map(row => ({
    ot:             row[CO.OT],
    tipo_orden:     row[CO.TIPO],
    nom_servicio:   row[CO.NOM],
    clienteInicial: row[CO.CLIENTE],
    clienteFinal:   row[CO.SUCURSAL],
    cliente:        row[CO.CLIENTE],
    sucursal:       row[CO.SUCURSAL],
    rfc:            row[CO.RFC],
    personal:       row[CO.PERSONAL],
    fecha_visita:   row[CO.FECHA_VISITA],
    fecha_entrega:  row[CO.FECHA_ENTREGA],
    link_drive:     row[CO.LINK_DRIVE],
    estatus_externo: row[CO.ESTATUS_EXTERNO]
  })).filter(orden => {
    const otKey = normalizeOtForSeainf_(orden.ot);
    if (!otKey || otsCerradas[otKey] || otsConInforme[otKey] || vistas[otKey]) return false;
    vistas[otKey] = true; // una opción por OT aunque la hoja tenga filas repetidas
    return true;
  });
  return { success: true, data: ordenes };
}
/**
 * Calcula el siguiente folio consecutivo de OT leyendo directamente ORDENES_TRABAJO (col B).
 * Sustituye el consecutivo que antes vivía en localStorage del navegador (no compartido entre
 * equipos ni usuarios).
 *
 * Formato ACTUAL: SERIE + AAMM + '-' + consecutivo  (p.ej. OT2608-6, OTB2608-255). El regex,
 * anclado a la serie exacta, excluye el formato viejo con guion interno (SERIE+AA-MMDD-N, p.ej.
 * OT25-1217-121, OTB26-0109-122, OT26-0227-001) y evita que 'OT' capture folios 'OTB'.
 *
 * Regla "más reciente + anti-colisión": el contador se bifurcó a lo largo del tiempo (OT se
 * reinició a su propia línea; OTB siguió la línea grande), por lo que NO se usa el máximo global
 * (tomaría folios obsoletos como OT2607-239). En su lugar se ancla en el consecutivo del registro
 * MÁS RECIENTE de la serie y se toma el máximo dentro de una banda alrededor de ese ancla, para no
 * repetir folios ante filas desordenadas o duplicadas al final de la hoja.
 *
 * El mismo anclaje separa la serie OTC: 'OT' exige dígitos tras el prefijo, así que nunca
 * cuenta folios 'OTB' ni 'OTC'. Una serie desconocida se rechaza (antes se convertía en 'OT'
 * sin avisar y podía repetir folios).
 *
 * @param {{serie?:string}} params  serie = 'OT' | 'OTB' | 'OTC' (default 'OT')
 * @returns {{success:boolean, serie:string, folio:string, ultimo:string, consecutivo:number}}
 */
function getSiguienteFolioOT_(params) {
  var serie = String((params && params.serie) || 'OT').toUpperCase().trim();
  if (SERIES_OT_VALIDAS_.indexOf(serie) === -1) {
    return { success: false, error: 'Serie de OT no válida: ' + serie + '. Usa OT, OTB u OTC.' };
  }

  var sheet = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID).getSheetByName(CONFIG.SHEET_OT);
  var values = sheet.getDataRange().getDisplayValues().slice(1);

  var regex = new RegExp('^' + serie + '\\d{4}-(\\d+)$', 'i');
  var seq = [];                 // consecutivos del formato actual, en orden de hoja (cronológico)
  var ultimoFolio = serie + '-000';
  values.forEach(function (row) {
    var folio = String(row[CO.OT] || '').trim();
    var m = folio.match(regex);
    if (m) { seq.push(parseInt(m[1], 10) || 0); ultimoFolio = folio; }
  });

  var BANDA = 50;               // tolerancia de desorden/duplicados; << salto de un reinicio real (~236)
  var siguiente = 1;
  if (seq.length) {
    var anchor = seq[seq.length - 1];       // registro MÁS RECIENTE de la serie
    var maxCercano = anchor;
    seq.forEach(function (n) {               // anti-colisión: máximo dentro de la banda del ancla
      if (n >= anchor - BANDA && n <= anchor + BANDA && n > maxCercano) maxCercano = n;
    });
    siguiente = maxCercano + 1;
  }

  var today = new Date();
  var yy = String(today.getFullYear()).slice(-2);
  var mm = String(today.getMonth() + 1).padStart(2, '0');
  var folio = serie + yy + mm + '-' + String(siguiente).padStart(4, '0');

  return { success: true, serie: serie, folio: folio, ultimo: ultimoFolio, consecutivo: siguiente };
}
// ── Catálogo de claves de servicio ───────────────────────────────────────────
// Fuente única de las abreviaturas que se incrustan en el número de informe
// (EA-AAMM-{clave}-NNNN) y de qué servicios llevan SERIE INDEPENDIENTE.
//
// Regla de folio:
//   • serieIndependiente:true  → el consecutivo se cuenta SOLO entre informes con
//     esa misma clave (aislado del contador general). Hoy solo la NOM-081.
//   • serieIndependiente:false → el consecutivo sigue el contador general por
//     tipo de orden (OTB/OT); la clave es únicamente la etiqueta visible.
//
// Editar este arreglo para agregar/ajustar claves. El orden importa: se evalúa
// de arriba hacia abajo y gana la primera coincidencia por subcadena.
const CATALOGO_CLAVES_ = [
  { match: ['NOM-081', '081'],             clave: '081',  serieIndependiente: true  },
  { match: ['MONTACARGAS'],                clave: 'CM',   serieIndependiente: false },
  { match: ['PIPC', 'PROTECC', 'PROGRAMA INTERNO'], clave: 'PIPC', serieIndependiente: false },
  { match: ['DICTAMEN'],                   clave: 'DE',   serieIndependiente: false }
];

/**
 * Deriva la clave del folio y si el servicio lleva serie independiente.
 * Acepta el nombre de servicio completo (p.ej. 'NOM-081-SEMARNAT-1994',
 * 'CURSO DE MONTACARGAS') o una clave ya corta (p.ej. '081', 'CM', '035').
 * @param {string} nom  Nombre del servicio o clave.
 * @returns {{clave:string, serieIndependiente:boolean}}
 */
function claveServicio_(nom) {
  const raw  = String(nom == null ? '' : nom).trim();
  const norm = raw.toUpperCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '');
  // 1) Catálogo de servicios especiales / no-norma (subcadena).
  for (let i = 0; i < CATALOGO_CLAVES_.length; i++) {
    const regla = CATALOGO_CLAVES_[i];
    for (let j = 0; j < regla.match.length; j++) {
      if (norm.indexOf(regla.match[j]) !== -1) {
        return { clave: regla.clave, serieIndependiente: !!regla.serieIndependiente };
      }
    }
  }
  // 2) Norma STPS → código de 3 dígitos (mismo criterio que el frontend).
  const mStps = norm.match(/^NOM-(\d{3}(?:-\d+)?)-STPS/);
  if (mStps) return { clave: mStps[1], serieIndependiente: false };
  // 3) Fallback: se conserva el texto recibido (el operador puede editarlo).
  return { clave: raw, serieIndependiente: false };
}

function getConsecutivoSafe_(params) {
  if (esSerieOTC_(params && params.tipo)) {
    return { success: false, error: 'La serie OTC no lleva número de informe.' };
  }
  // Lee de INFORMES para encontrar el siguiente consecutivo.
  const sheet = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID).getSheetByName(CONFIG.SHEET_INFORMES);
  const dataRange = sheet.getDataRange().getDisplayValues().slice(1);

  const info = claveServicio_(params.nom);
  const clave = info.clave;
  let maxConsecutivo = 0;

  if (info.serieIndependiente) {
    // Serie propia: contar SOLO los informes con esta misma clave (aislado del
    // contador general). Robusto ante filas mal cargadas en la otra serie.
    const claveEsc = clave.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const regexClave = new RegExp('^EA-\\d{4}-' + claveEsc + '-(\\d{4})$');
    dataRange.forEach(row => {
      const match = String(row[CI.NUM_INFORME] || '').trim().match(regexClave);
      if (match) {
        const c = parseInt(match[1], 10);
        if (c > maxConsecutivo) maxConsecutivo = c;
      }
    });
  } else {
    // Contador general por tipo de orden (OTB/OT): comportamiento histórico.
    const regex = /^EA-\d{4}-.+-(\d{4})$/;
    dataRange.forEach(row => {
      const valTipo = String(row[CI.TIPO_ORDEN] || '').trim().toUpperCase();
      if (valTipo === (params.tipo || 'OTA').toUpperCase()) {
        const match = String(row[CI.NUM_INFORME] || '').trim().match(regex);
        if (match) {
          const c = parseInt(match[1], 10);
          if (c > maxConsecutivo) maxConsecutivo = c;
        }
      }
    });
  }

  const siguiente = String(maxConsecutivo + 1).padStart(4, '0');
  return { success: true, numeroInforme: `EA-${params.anio}${params.mes}-${clave}-${siguiente}`, clave: clave, serieIndependiente: info.serieIndependiente };
}
function updateEstatusSafe_(data, usuario) {
  if (!data || !data.ot || !data.estatus) return { success: false, error: 'Faltan campos requeridos: ot, estatus.' };
  const sheet = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID).getSheetByName(CONFIG.SHEET_OT);
  const values = sheet.getDataRange().getValues();
  const nuevoEstatus = data.estatus.toUpperCase();
  let valorAnterior = null;
  // Las OT migradas pueden tener varias filas con el mismo folio: se actualizan todas.
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][CO.OT]).trim() === String(data.ot).trim()) {
      if (valorAnterior === null) valorAnterior = String(values[i][CO.ESTATUS_EXTERNO]);
      sheet.getRange(i + 1, CO.ESTATUS_EXTERNO + 1).setValue(nuevoEstatus);
      if(nuevoEstatus === 'ENTREGADO' || nuevoEstatus === 'FINALIZADO') {
         sheet.getRange(i + 1, CO.FECHA_REAL + 1).setValue(Utilities.formatDate(new Date(), CONFIG.TIMEZONE, "dd/MM/yyyy"));
      }
    }
  }
  if (valorAnterior === null) return { success: false, error: 'OT no encontrada' };
  registrarAuditoria_(usuario || 'desconocido', 'UPDATE_ESTATUS_EXTERNO', data.ot, 'estatus_externo', valorAnterior, nuevoEstatus);
  return { success: true, message: 'Actualizado' };
}
// ── pausarOT_ ────────────────────────────────────────────────────────────────
/**
 * Pone una OT en estado EN PAUSA por información incompleta/errónea del cliente.
 * Solo aplica a OTs en estado NO INICIADO o EN PROCESO.
 *
 * @param {Object} data  { ot, motivo }
 * @param {string} usuario  Email del operador autenticado
 */
function pausarOT_(data, usuario) {
  if (!data || !data.ot || !data.motivo) return { success: false, error: 'Faltan campos requeridos: ot, motivo.' };
  if (String(data.motivo).trim().length < 10) return { success: false, error: 'El motivo debe tener al menos 10 caracteres.' };

  const sheet = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID).getSheetByName(CONFIG.SHEET_OT);
  const values = sheet.getDataRange().getValues();

  for (let i = 1; i < values.length; i++) {
    if (String(values[i][CO.OT]).trim() !== String(data.ot).trim()) continue;

    const estatusActual = String(values[i][CO.ESTATUS_EXTERNO]).trim().toUpperCase();
    if (!ESTATUS_PAUSABLES_.includes(estatusActual)) {
      return { success: false, error: `No se puede pausar una OT en estado "${estatusActual}". Solo se puede pausar desde: ${ESTATUS_PAUSABLES_.join(', ')}.` };
    }

    const fechaHoy = Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'dd/MM/yyyy');
    const motivo   = String(data.motivo).trim();

    sheet.getRange(i + 1, CO.ESTATUS_EXTERNO + 1).setValue('EN PAUSA');
    sheet.getRange(i + 1, CO.FECHA_PAUSA + 1).setValue(fechaHoy);
    sheet.getRange(i + 1, CO.MOTIVO_PAUSA + 1).setValue(motivo);

    registrarAuditoria_(usuario, 'PAUSAR_OT', data.ot, 'estatus_externo', estatusActual, 'EN PAUSA');
    registrarAuditoria_(usuario, 'PAUSAR_OT', data.ot, 'fecha_pausa', '', fechaHoy);
    registrarAuditoria_(usuario, 'PAUSAR_OT', data.ot, 'motivo_pausa', '', motivo);
    return { success: true, message: 'OT pausada correctamente.' };
  }
  return { success: false, error: 'OT no encontrada.' };
}

// ── reanudarOT_ ──────────────────────────────────────────────────────────────
/**
 * Reanuda una OT que está EN PAUSA, recalculando FECHA_ENTREGA desde la fecha
 * en que el cliente entregó información completa. FECHA_VISITA no se modifica.
 *
 * @param {Object} data  { ot, fechaInfoCompleta (dd/MM/yyyy), motivoReanudacion }
 * @param {string} usuario  Email del operador autenticado
 */
function reanudarOT_(data, usuario) {
  if (!data || !data.ot || !data.fechaInfoCompleta || !data.motivoReanudacion)
    return { success: false, error: 'Faltan campos requeridos: ot, fechaInfoCompleta, motivoReanudacion.' };
  if (String(data.motivoReanudacion).trim().length < 10)
    return { success: false, error: 'El motivo debe tener al menos 10 caracteres.' };

  const sheet = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID).getSheetByName(CONFIG.SHEET_OT);
  const values = sheet.getDataRange().getValues();

  for (let i = 1; i < values.length; i++) {
    if (String(values[i][CO.OT]).trim() !== String(data.ot).trim()) continue;

    const estatusActual = String(values[i][CO.ESTATUS_EXTERNO]).trim().toUpperCase();
    if (estatusActual !== 'EN PAUSA') {
      return { success: false, error: `Solo se puede reanudar una OT que esté EN PAUSA. Estatus actual: "${estatusActual}".` };
    }

    // Parsear fecha info completa (acepta dd/MM/yyyy)
    const partes = String(data.fechaInfoCompleta).trim().split('/');
    if (partes.length !== 3) return { success: false, error: 'Formato de fecha inválido. Use dd/MM/yyyy.' };
    const dBase = new Date(Number(partes[2]), Number(partes[1]) - 1, Number(partes[0]));
    if (isNaN(dBase.getTime())) return { success: false, error: 'Fecha inválida.' };

    // Días SLA según tipo de orden (OTA = 20d digital, OTB = 25d físico)
    const tipoOrden = String(values[i][CO.TIPO]).trim().toUpperCase();
    const diasSLA   = tipoOrden === 'OTB' ? 25 : 20;
    const dEntregaNueva = new Date(dBase);
    dEntregaNueva.setDate(dEntregaNueva.getDate() + diasSLA);
    const fechaEntregaNueva    = Utilities.formatDate(dEntregaNueva, CONFIG.TIMEZONE, 'dd/MM/yyyy');
    const fechaInfoCompletaFmt = Utilities.formatDate(dBase, CONFIG.TIMEZONE, 'dd/MM/yyyy');

    const fechaEntregaAnterior  = String(values[i][CO.FECHA_ENTREGA] || '');
    const observacionesAnterior = String(values[i][CO.OBSERVACIONES] || '');
    const motivoReanudacion     = String(data.motivoReanudacion).trim();
    const notaTimestamp         = Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'dd/MM/yyyy HH:mm');
    const notaAppend            = `[${notaTimestamp}] REANUDACIÓN: ${motivoReanudacion}`;
    const observacionesNuevas   = observacionesAnterior ? observacionesAnterior + '\n' + notaAppend : notaAppend;

    sheet.getRange(i + 1, CO.FECHA_ENTREGA + 1).setValue(fechaEntregaNueva);
    sheet.getRange(i + 1, CO.ESTATUS_EXTERNO + 1).setValue('EN PROCESO');
    sheet.getRange(i + 1, CO.FECHA_INFO_COMPLETA + 1).setValue(fechaInfoCompletaFmt);
    sheet.getRange(i + 1, CO.FECHA_PAUSA + 1).setValue('');
    sheet.getRange(i + 1, CO.MOTIVO_PAUSA + 1).setValue('');
    sheet.getRange(i + 1, CO.OBSERVACIONES + 1).setValue(observacionesNuevas);

    registrarAuditoria_(usuario, 'REANUDAR_OT', data.ot, 'estatus_externo', 'EN PAUSA', 'EN PROCESO');
    registrarAuditoria_(usuario, 'REANUDAR_OT', data.ot, 'fecha_info_completa', '', fechaInfoCompletaFmt);
    registrarAuditoria_(usuario, 'REANUDAR_OT', data.ot, 'fecha_entrega', fechaEntregaAnterior, fechaEntregaNueva);
    registrarAuditoria_(usuario, 'REANUDAR_OT', data.ot, 'fecha_pausa', values[i][CO.FECHA_PAUSA] || '', '');
    return { success: true, message: `OT reanudada. Nueva fecha de entrega: ${fechaEntregaNueva}.`, nuevaFechaEntrega: fechaEntregaNueva };
  }
  return { success: false, error: 'OT no encontrada.' };
}

// =========================================================================
// GESTIÓN DE OT DESDE SEAOT — listado, cancelación y reprogramación
// =========================================================================
// La cancelación y la reprogramación oficiales se hacen sólo desde SEAOT
// (ACTION_MODULE = 'SEAOT'). No se agregan hojas ni columnas: se usan las
// columnas I, J, L y N de ORDENES_TRABAJO, la N de INFORMES y AUDITORIA.
//
// Reglas:
//   Cancelar     → NO INICIADO, EN PROCESO o EN PAUSA. Motivo obligatorio.
//   Reprogramar  → NO INICIADO o EN PROCESO y sin expediente en INFORMES
//                  (si ya hay expediente, la visita ya se hizo).
//                  La fecha límite se recalcula desde la nueva visita.
//   ENTREGADO, FINALIZADO y CANCELADO no admiten ninguna de las dos.
const ESTATUS_CANCELABLES_     = ['NO INICIADO', 'EN PROCESO', 'EN PAUSA'];
const ESTATUS_REPROGRAMABLES_  = ['NO INICIADO', 'EN PROCESO'];
const ESTATUS_CERRADOS_GESTION_ = ['ENTREGADO', 'FINALIZADO', 'CANCELADO'];
const MOTIVO_GESTION_MIN_      = 10;

// Estatus externo normalizado; una celda vacía es una OT sin iniciar.
function estatusGestionOT_(valor) {
  const e = String(valor == null ? '' : valor).trim().toUpperCase();
  return e || 'NO INICIADO';
}

// Estatus que representa a una OT con varias filas (OT migradas): basta con
// que una fila esté cerrada para tratar la OT como cerrada, igual que SEAINF.
// Prioridad: FINALIZADO > ENTREGADO > CANCELADO > la fila más reciente.
function estatusAgregadoOT_(estatuses) {
  const lista = estatuses.map(estatusGestionOT_);
  const cerrado = ['FINALIZADO', 'ENTREGADO', 'CANCELADO'].filter(e => lista.indexOf(e) !== -1)[0];
  if (cerrado) return cerrado;
  return lista.length ? lista[lista.length - 1] : 'NO INICIADO';
}

/**
 * Qué se puede hacer con una OT. Lógica pura (sin Sheets) para probarla.
 * @param {string} estatus           Estatus externo (agregado si hay varias filas)
 * @param {boolean} tieneExpediente  Si la OT ya tiene fila en INFORMES
 */
function evaluarGestionOT_(estatus, tieneExpediente) {
  const e = estatusGestionOT_(estatus);
  const r = { estatus: e, puedeCancelar: false, motivoNoCancelar: '', puedeReprogramar: false, motivoNoReprogramar: '' };
  if (ESTATUS_CERRADOS_GESTION_.indexOf(e) !== -1) {
    r.motivoNoCancelar = r.motivoNoReprogramar = `La OT ya está ${e}.`;
    return r;
  }
  if (ESTATUS_CANCELABLES_.indexOf(e) !== -1) r.puedeCancelar = true;
  else r.motivoNoCancelar = `Estatus no reconocido: "${e}".`;

  if (ESTATUS_REPROGRAMABLES_.indexOf(e) === -1) {
    r.motivoNoReprogramar = e === 'EN PAUSA'
      ? 'La OT está EN PAUSA: primero hay que reanudarla en SEADB.'
      : `Estatus no reconocido: "${e}".`;
  } else if (tieneExpediente) {
    r.motivoNoReprogramar = 'La OT ya tiene expediente en SEAINF: la visita ya se realizó.';
  } else {
    r.puedeReprogramar = true;
  }
  return r;
}

// Fecha de calendario {y, m, d} sin hora ni zona horaria. Acepta un Date,
// 'yyyy-MM-dd', 'dd/MM/yyyy' y 'dd-MM-yyyy' (con o sin hora al final).
function parseFechaGestionOT_(valor) {
  if (valor instanceof Date) {
    if (isNaN(valor.getTime())) return null;
    const p = Utilities.formatDate(valor, CONFIG.TIMEZONE, 'yyyy-MM-dd').split('-');
    return { y: Number(p[0]), m: Number(p[1]), d: Number(p[2]) };
  }
  const s = String(valor == null ? '' : valor).trim().split(/[ T]/)[0];
  let y, m, d, mt;
  if ((mt = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/))) { y = +mt[1]; m = +mt[2]; d = +mt[3]; }
  else if ((mt = s.match(/^(\d{1,2})[\/-](\d{1,2})[\/-](\d{4})$/))) { d = +mt[1]; m = +mt[2]; y = +mt[3]; }
  else return null;
  const t = new Date(Date.UTC(y, m - 1, d));
  if (t.getUTCFullYear() !== y || t.getUTCMonth() !== m - 1 || t.getUTCDate() !== d) return null; // 31/02, etc.
  return { y: y, m: m, d: d };
}

function sumarDiasFechaGestionOT_(f, dias) {
  const t = new Date(Date.UTC(f.y, f.m - 1, f.d + dias));
  return { y: t.getUTCFullYear(), m: t.getUTCMonth() + 1, d: t.getUTCDate() };
}

function compararFechasGestionOT_(a, b) {
  return (a.y - b.y) || (a.m - b.m) || (a.d - b.d);
}

const pad2GestionOT_ = n => String(n).padStart(2, '0');
function fechaISOGestionOT_(f) { return f ? `${f.y}-${pad2GestionOT_(f.m)}-${pad2GestionOT_(f.d)}` : ''; }
function fechaDMYGestionOT_(f) { return f ? `${pad2GestionOT_(f.d)}/${pad2GestionOT_(f.m)}/${f.y}` : ''; }

// Días desde la visita hasta la entrega límite: el mismo criterio que reanudarOT_.
function diasSlaGestionOT_(tipo) {
  return String(tipo || '').trim().toUpperCase() === 'OTB' ? 25 : 20;
}

function hoyGestionOT_() {
  return parseFechaGestionOT_(Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'yyyy-MM-dd'));
}

// Texto de una celda de fecha para mostrar (dd/MM/yyyy), sin importar si
// Sheets la guardó como fecha o como texto.
function textoFechaGestionOT_(valor) {
  const f = parseFechaGestionOT_(valor);
  return f ? fechaDMYGestionOT_(f) : String(valor == null ? '' : valor).trim();
}

function agregarNotaObservaciones_(anterior, nota) {
  const previo = String(anterior == null ? '' : anterior);
  const stamp = Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'dd/MM/yyyy HH:mm');
  const linea = `[${stamp}] ${nota}`;
  return previo ? previo + '\n' + linea : linea;
}

// Filas (índice 0-based sobre getValues) de ORDENES_TRABAJO con ese folio.
function filasOTGestion_(values, ot) {
  const clave = normalizeOtForSeainf_(ot);
  const filas = [];
  for (let i = 1; i < values.length; i++) {
    if (clave && normalizeOtForSeainf_(values[i][CO.OT]) === clave) filas.push(i);
  }
  return filas;
}

function otTieneExpediente_(ot) {
  const sheetInf = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID).getSheetByName(CONFIG.SHEET_INFORMES);
  if (!sheetInf) return false;
  const clave = normalizeOtForSeainf_(ot);
  const valores = sheetInf.getRange(1, CI.OT + 1, Math.max(1, sheetInf.getLastRow()), 1).getValues();
  for (let i = 1; i < valores.length; i++) {
    if (normalizeOtForSeainf_(valores[i][0]) === clave) return true;
  }
  return false;
}

function validarMotivoGestionOT_(motivo) {
  const m = String(motivo == null ? '' : motivo).trim();
  if (m.length < MOTIVO_GESTION_MIN_) return { ok: false, error: `El motivo debe tener al menos ${MOTIVO_GESTION_MIN_} caracteres.` };
  if (m.length > 500) return { ok: false, error: 'El motivo no debe pasar de 500 caracteres.' };
  return { ok: true, motivo: m };
}

// ── listarOTsGestion_ ─────────────────────────────────────────────────────
/**
 * Listado de OTs para SEAOT, una entrada por folio (la fila más reciente),
 * con las acciones permitidas. Sólo lectura.
 */
function listarOTsGestion_() {
  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  const sheet = ss.getSheetByName(CONFIG.SHEET_OT);
  if (!sheet) return { success: false, error: 'No existe la hoja ' + CONFIG.SHEET_OT + '.' };
  const values = sheet.getDataRange().getValues();

  const informesPorOt = {};
  const sheetInf = ss.getSheetByName(CONFIG.SHEET_INFORMES);
  if (sheetInf) {
    sheetInf.getDataRange().getDisplayValues().slice(1).forEach(r => {
      const k = normalizeOtForSeainf_(r[CI.OT]);
      if (k) informesPorOt[k] = String(r[CI.NUM_INFORME] || '').trim() || informesPorOt[k] || '(sin número)';
    });
  }

  const grupos = {};
  const orden = [];
  for (let i = 1; i < values.length; i++) {
    const k = normalizeOtForSeainf_(values[i][CO.OT]);
    if (!k) continue;
    if (!grupos[k]) { grupos[k] = []; orden.push(k); }
    grupos[k].push(values[i]);
  }

  const texto = v => (v instanceof Date) ? textoFechaGestionOT_(v) : String(v == null ? '' : v).trim();
  const ordenes = orden.map(k => {
    const filas = grupos[k];
    const row = filas[filas.length - 1];
    const estatus = estatusAgregadoOT_(filas.map(f => f[CO.ESTATUS_EXTERNO]));
    const tieneExpediente = Object.prototype.hasOwnProperty.call(informesPorOt, k);
    const reglas = evaluarGestionOT_(estatus, tieneExpediente);
    const fVisita = parseFechaGestionOT_(row[CO.FECHA_VISITA]);
    const fRegistro = row[CO.FECHA] instanceof Date
      ? Utilities.formatDate(row[CO.FECHA], CONFIG.TIMEZONE, 'dd/MM/yyyy HH:mm')
      : texto(row[CO.FECHA]);
    return {
      ot:                 texto(row[CO.OT]),
      tipo:               texto(row[CO.TIPO]),
      nom:                texto(row[CO.NOM]),
      cliente:            texto(row[CO.CLIENTE]),
      sucursal:           texto(row[CO.SUCURSAL]),
      rfc:                texto(row[CO.RFC]),
      personal:           texto(row[CO.PERSONAL]),
      fecha_registro:     fRegistro,
      fecha_visita:       textoFechaGestionOT_(row[CO.FECHA_VISITA]),
      fecha_visita_iso:   fechaISOGestionOT_(fVisita),
      fecha_entrega:      textoFechaGestionOT_(row[CO.FECHA_ENTREGA]),
      fecha_real:         textoFechaGestionOT_(row[CO.FECHA_REAL]),
      estatus:            reglas.estatus,
      observaciones:      texto(row[CO.OBSERVACIONES]),
      fecha_pausa:        textoFechaGestionOT_(row[CO.FECHA_PAUSA]),
      motivo_pausa:       texto(row[CO.MOTIVO_PAUSA]),
      link_drive:         texto(row[CO.LINK_DRIVE]),
      filas:              filas.length,
      tiene_expediente:   tieneExpediente,
      num_informe:        tieneExpediente ? informesPorOt[k] : '',
      dias_sla:           diasSlaGestionOT_(row[CO.TIPO]),
      puede_cancelar:     reglas.puedeCancelar,
      motivo_no_cancelar: reglas.motivoNoCancelar,
      puede_reprogramar:  reglas.puedeReprogramar,
      motivo_no_reprogramar: reglas.motivoNoReprogramar
    };
  }).reverse(); // las más recientes primero

  return { success: true, data: ordenes, hoy: fechaISOGestionOT_(hoyGestionOT_()) };
}

// ── cancelarOT_ ───────────────────────────────────────────────────────────
/**
 * Cancela oficialmente una OT (sólo SEAOT).
 * @param {Object} data  { ot, motivo }
 * @param {string} usuario  Email del operador autenticado
 */
function cancelarOT_(data, usuario) {
  if (!data || !data.ot) return { success: false, error: 'Falta el folio de la OT.' };
  const vm = validarMotivoGestionOT_(data.motivo);
  if (!vm.ok) return { success: false, error: vm.error };

  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  const sheet = ss.getSheetByName(CONFIG.SHEET_OT);
  const values = sheet.getDataRange().getValues();
  const filas = filasOTGestion_(values, data.ot);
  if (!filas.length) return { success: false, error: 'OT no encontrada.' };

  const estatusAnterior = estatusAgregadoOT_(filas.map(i => values[i][CO.ESTATUS_EXTERNO]));
  const reglas = evaluarGestionOT_(estatusAnterior, false);
  if (!reglas.puedeCancelar) return { success: false, error: 'No se puede cancelar. ' + reglas.motivoNoCancelar };

  const folio = String(values[filas[0]][CO.OT]).trim();
  const nota = `CANCELACIÓN (${usuario || 'desconocido'}): ${vm.motivo}`;
  filas.forEach(i => {
    sheet.getRange(i + 1, CO.ESTATUS_EXTERNO + 1).setValue('CANCELADO');
    sheet.getRange(i + 1, CO.OBSERVACIONES + 1).setValue(agregarNotaObservaciones_(values[i][CO.OBSERVACIONES], nota));
  });
  registrarAuditoria_(usuario, 'CANCELAR_OT', folio, 'estatus_externo', estatusAnterior, 'CANCELADO');
  registrarAuditoria_(usuario, 'CANCELAR_OT', folio, 'motivo', '', vm.motivo);

  // El expediente, si existe, también se cancela (salvo un informe ya finalizado).
  let informesCancelados = 0;
  const sheetInf = ss.getSheetByName(CONFIG.SHEET_INFORMES);
  if (sheetInf) {
    const inf = sheetInf.getDataRange().getValues();
    const clave = normalizeOtForSeainf_(folio);
    for (let i = 1; i < inf.length; i++) {
      if (normalizeOtForSeainf_(inf[i][CI.OT]) !== clave) continue;
      const estInf = String(inf[i][CI.ESTATUS] || '').trim().toUpperCase();
      if (ESTATUS_INFORME_TERMINALES_.indexOf(estInf) !== -1) continue;
      sheetInf.getRange(i + 1, CI.ESTATUS + 1).setValue('CANCELADO');
      registrarAuditoria_(usuario, 'CANCELAR_OT', folio, 'estatus_informe', estInf, 'CANCELADO');
      informesCancelados++;
    }
  }
  SpreadsheetApp.flush();

  const row = values[filas[filas.length - 1]];
  if (!data._skipEmail) {
    notificarGestionOT_('CANCELACIÓN', row, usuario, [
      `Estatus anterior: ${estatusAnterior}`,
      `Motivo: ${vm.motivo}`,
      informesCancelados ? `Expediente en SEAINF marcado como CANCELADO.` : ''
    ]);
  }
  return { success: true, message: `OT ${folio} cancelada.`, informesCancelados: informesCancelados };
}

// ── reprogramarOT_ ────────────────────────────────────────────────────────
/**
 * Cambia la fecha de visita y recalcula la fecha límite (sólo SEAOT).
 * @param {Object} data  { ot, fechaVisita ('yyyy-MM-dd'), motivo }
 * @param {string} usuario  Email del operador autenticado
 */
function reprogramarOT_(data, usuario) {
  if (!data || !data.ot) return { success: false, error: 'Falta el folio de la OT.' };
  const vm = validarMotivoGestionOT_(data.motivo);
  if (!vm.ok) return { success: false, error: vm.error };
  const nueva = parseFechaGestionOT_(data.fechaVisita);
  if (!nueva) return { success: false, error: 'La nueva fecha de visita no es válida.' };
  if (compararFechasGestionOT_(nueva, hoyGestionOT_()) < 0) {
    return { success: false, error: 'La nueva fecha de visita no puede ser anterior a hoy.' };
  }

  const sheet = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID).getSheetByName(CONFIG.SHEET_OT);
  const values = sheet.getDataRange().getValues();
  const filas = filasOTGestion_(values, data.ot);
  if (!filas.length) return { success: false, error: 'OT no encontrada.' };

  const folio = String(values[filas[0]][CO.OT]).trim();
  const estatus = estatusAgregadoOT_(filas.map(i => values[i][CO.ESTATUS_EXTERNO]));
  const reglas = evaluarGestionOT_(estatus, otTieneExpediente_(folio));
  if (!reglas.puedeReprogramar) return { success: false, error: 'No se puede reprogramar. ' + reglas.motivoNoReprogramar };
  // Todas las filas deben admitirlo (una fila migrada podría ir en otro estatus, p. ej. EN PAUSA).
  if (!filas.every(i => ESTATUS_REPROGRAMABLES_.indexOf(estatusGestionOT_(values[i][CO.ESTATUS_EXTERNO])) !== -1)) {
    return { success: false, error: 'No se puede reprogramar: alguna fila de la OT no está NO INICIADO o EN PROCESO.' };
  }

  const row = values[filas[filas.length - 1]];
  const anterior = parseFechaGestionOT_(row[CO.FECHA_VISITA]);
  if (anterior && compararFechasGestionOT_(anterior, nueva) === 0) {
    return { success: false, error: 'La nueva fecha de visita es igual a la actual.' };
  }
  const visitaAnteriorTxt  = textoFechaGestionOT_(row[CO.FECHA_VISITA]) || '(sin fecha)';
  const entregaAnteriorTxt = textoFechaGestionOT_(row[CO.FECHA_ENTREGA]) || '(sin fecha)';
  const entregaNueva = sumarDiasFechaGestionOT_(nueva, diasSlaGestionOT_(row[CO.TIPO]));
  const nota = `REPROGRAMACIÓN (${usuario || 'desconocido'}): visita ${visitaAnteriorTxt} → ${fechaDMYGestionOT_(nueva)}; ` +
    `entrega límite ${entregaAnteriorTxt} → ${fechaDMYGestionOT_(entregaNueva)}. Motivo: ${vm.motivo}`;

  // Se escribe 'yyyy-MM-dd', igual que SEAOT al registrar la OT: Sheets lo
  // interpreta como fecha sin ambigüedad de día/mes.
  filas.forEach(i => {
    sheet.getRange(i + 1, CO.FECHA_VISITA + 1).setValue(fechaISOGestionOT_(nueva));
    sheet.getRange(i + 1, CO.FECHA_ENTREGA + 1).setValue(fechaISOGestionOT_(entregaNueva));
    sheet.getRange(i + 1, CO.OBSERVACIONES + 1).setValue(agregarNotaObservaciones_(values[i][CO.OBSERVACIONES], nota));
  });
  SpreadsheetApp.flush();
  registrarAuditoria_(usuario, 'REPROGRAMAR_OT', folio, 'fecha_visita', visitaAnteriorTxt, fechaDMYGestionOT_(nueva));
  registrarAuditoria_(usuario, 'REPROGRAMAR_OT', folio, 'fecha_entrega', entregaAnteriorTxt, fechaDMYGestionOT_(entregaNueva));
  registrarAuditoria_(usuario, 'REPROGRAMAR_OT', folio, 'motivo', '', vm.motivo);

  if (!data._skipEmail) {
    notificarGestionOT_('REPROGRAMACIÓN', row, usuario, [
      `Visita: ${visitaAnteriorTxt} → ${fechaDMYGestionOT_(nueva)}`,
      `Entrega límite: ${entregaAnteriorTxt} → ${fechaDMYGestionOT_(entregaNueva)}`,
      `Motivo: ${vm.motivo}`
    ]);
  }
  return {
    success: true,
    message: `OT ${folio} reprogramada al ${fechaDMYGestionOT_(nueva)}. Nueva fecha límite: ${fechaDMYGestionOT_(entregaNueva)}.`,
    fechaVisita: fechaDMYGestionOT_(nueva),
    fechaEntrega: fechaDMYGestionOT_(entregaNueva)
  };
}

// ── verificarFolioOT_ ─────────────────────────────────────────────────────
// SEAOT sólo deja imprimir o enviar una OT cuyo folio ya está registrado y
// pertenece al mismo cliente, sucursal y servicio que el formulario
// (reimpresión). Así no circulan OTs impresas sin registro ni OTs nuevas con
// un folio que ya es de otro cliente.

// Texto comparable: sin acentos, mayúsculas, sólo letras y números.
function textoComparableOT_(v) {
  return String(v == null ? '' : v).normalize('NFD').replace(/[̀-ͯ]/g, '')
    .toUpperCase().replace(/[^A-Z0-9Ñ]+/g, ' ').trim();
}

// Iguales, o uno contiene al otro ("NOM-004" ↔ "NOM-004-STPS-1999").
function coincideTextoOT_(a, b) {
  const x = textoComparableOT_(a), y = textoComparableOT_(b);
  if (!x || !y) return false;
  return x === y || (' ' + x + ' ').indexOf(' ' + y + ' ') !== -1 || (' ' + y + ' ').indexOf(' ' + x + ' ') !== -1;
}

const RFC_REGEX_OT_ = /^[A-Z&Ñ]{3,4}\d{6}[A-Z0-9]{3}$/;

/**
 * ¿La fila registrada es la misma OT que la del formulario? Lógica pura.
 * Compara RFC (o razón social si la fila histórica no tiene un RFC válido),
 * sucursal y servicio. Devuelve la lista de campos que no coinciden.
 */
function diferenciasFolioOT_(fila, form) {
  const difs = [];
  const rfcFila = textoComparableOT_(fila.rfc).replace(/ /g, '');
  const rfcForm = textoComparableOT_(form.rfc).replace(/ /g, '');
  if (RFC_REGEX_OT_.test(rfcFila) && RFC_REGEX_OT_.test(rfcForm)) {
    if (rfcFila !== rfcForm) difs.push('cliente (RFC)');
  } else if (!coincideTextoOT_(fila.cliente, form.cliente)) {
    difs.push('cliente');
  }
  // Filas sin sucursal ("", "-", "---"): no hay contra qué comparar.
  if (textoComparableOT_(fila.sucursal) && !coincideTextoOT_(fila.sucursal, form.sucursal)) difs.push('sucursal');
  const servicios = String(fila.nom || '').split(/[,;|]/).filter(s => s.trim());
  if (!servicios.some(s => coincideTextoOT_(s, form.servicio))) difs.push('servicio');
  return difs;
}

function evaluarEmisionOT_(filas, form) {
  if (!filas.length) {
    return { permitido: false, motivo: 'NO_REGISTRADA',
      mensaje: `La OT ${form.folio} no está registrada. Regístrala con "🚀 Registrar OT en API" antes de imprimirla o enviarla.` };
  }
  const estatus = estatusAgregadoOT_(filas.map(f => f.estatus));
  if (estatus === 'CANCELADO') {
    return { permitido: false, motivo: 'CANCELADA', mensaje: `La OT ${form.folio} está CANCELADA: no se puede imprimir ni enviar.` };
  }
  let menor = null;
  for (let i = 0; i < filas.length; i++) {
    const d = diferenciasFolioOT_(filas[i], form);
    if (!d.length) return { permitido: true, motivo: 'REGISTRADA', mensaje: '' };
    if (!menor || d.length < menor.difs.length) menor = { fila: filas[i], difs: d };
  }
  const f = menor.fila;
  return { permitido: false, motivo: 'FOLIO_DE_OTRA_OT',
    mensaje: `El folio ${form.folio} ya está registrado para otra OT (${f.cliente || '—'} / ${f.sucursal || '—'} / ${f.nom || '—'}). ` +
      `No coincide: ${menor.difs.join(', ')}. Usa el folio sugerido para una OT nueva, o carga el cliente y servicio correctos para reimprimirla.` };
}

/**
 * @param {Object} data  { folio, rfc, cliente, sucursal, servicio }
 */
function verificarFolioOT_(data) {
  const folio = normalizarFolioOT_(data && data.folio);
  if (!folio) return { success: false, error: 'Falta el folio de la OT.' };
  const sheet = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID).getSheetByName(CONFIG.SHEET_OT);
  const values = sheet.getDataRange().getDisplayValues();
  const filas = [];
  for (let i = 1; i < values.length; i++) {
    if (normalizarFolioOT_(values[i][CO.OT]) !== folio) continue;
    filas.push({ cliente: values[i][CO.CLIENTE], sucursal: values[i][CO.SUCURSAL], rfc: values[i][CO.RFC],
      nom: values[i][CO.NOM], estatus: values[i][CO.ESTATUS_EXTERNO] });
  }
  const r = evaluarEmisionOT_(filas, {
    folio: folio, rfc: data.rfc, cliente: data.cliente, sucursal: data.sucursal, servicio: data.servicio
  });
  return { success: true, folio: folio, permitido: r.permitido, motivo: r.motivo, mensaje: r.mensaje };
}

// =========================================================================
// ENVÍO DE LA OT POR CORREO DESDE EL SERVIDOR (SEAOT → prepararEnvioOT / enviarOT)
// =========================================================================
// El correo sale siempre de CONFIG.ENVIO_OT.REMITENTE (alias "Enviar como" de
// la cuenta dueña del script), con el PDF generado en SEAOT adjunto, copia en
// la carpeta del cliente en Drive y una fila por intento en la hoja ENVIOS_OT.
// ORDENES_TRABAJO no se toca: su contrato A-Q es inmutable.

const ENVIOS_OT_HEADERS_ = ['ID', 'Fecha envío', 'Folio', 'Tipo', 'Cliente', 'Sucursal', 'RFC', 'Servicio',
  'Remitente', 'Para', 'CC', 'Usuario', 'Link PDF Drive', 'Estatus', 'Motivo reenvío', 'Detalle', 'Intento'];
const CE_ = { ID: 0, FECHA: 1, FOLIO: 2, TIPO: 3, CLIENTE: 4, SUCURSAL: 5, RFC: 6, SERVICIO: 7, REMITENTE: 8,
  PARA: 9, CC: 10, USUARIO: 11, LINK_PDF: 12, ESTATUS: 13, MOTIVO: 14, DETALLE: 15, INTENTO: 16 };

// Identificador que SEAOT genera al abrir la ventana de envío y repite en
// cada reintento de esa misma ventana. Si la respuesta de un envío se pierde,
// el reintento con el mismo intento no vuelve a mandar el correo.
function normalizarIntentoOT_(id) {
  const s = String(id == null ? '' : id).trim();
  return /^[A-Za-z0-9-]{8,64}$/.test(s) ? s : '';
}

// Estado más reciente de un intento: 'Enviada', 'Enviando', 'Error de envío' o ''.
function estadoIntentoOT_(envios, intento) {
  if (!intento) return { estatus: '' };
  const filas = (envios || []).filter(e => e.intento === intento);
  const ok = filas.filter(e => e.estatus === ESTATUS_ENVIO_OK_);
  if (ok.length) return Object.assign({}, ok[ok.length - 1]);
  const pend = filas.filter(e => e.estatus === ESTATUS_ENVIO_PENDIENTE_);
  if (pend.length) return Object.assign({}, pend[pend.length - 1]);
  return filas.length ? Object.assign({}, filas[filas.length - 1]) : { estatus: '' };
}
const ESTATUS_ENVIO_OK_ = 'Enviada';
const ESTATUS_ENVIO_ERROR_ = 'Error de envío';
// Se escribe ANTES de llamar a Gmail. Si después no se puede marcar como
// Enviada o Error, queda así y bloquea reintentos automáticos: el correo pudo
// haber salido y sólo se vuelve a mandar con "Reenviar" y motivo.
const ESTATUS_ENVIO_PENDIENTE_ = 'Enviando';

// ── Lógica pura (cubierta por runUnitTests) ──────────────────────────────

// Folio de una OT a enviar: serie OT/OTB/OTC con consecutivo de 4 dígitos, o
// folio de prueba PRUEBA-0001 (no existe en ORDENES_TRABAJO).
function normalizarFolioEnvioOT_(folio) {
  const f = String(folio == null ? '' : folio).trim().toUpperCase();
  const prefijo = CONFIG.ENVIO_OT.PREFIJO_PRUEBA;
  const mp = f.match(new RegExp('^' + prefijo + '(\\d{1,4})$'));
  if (mp) return { folio: prefijo + String(parseInt(mp[1], 10)).padStart(4, '0'), prueba: true, valido: true };
  const n = normalizarFolioOT_(f);
  return { folio: n, prueba: false, valido: /^OT[BC]?\d{4}-\d{4}$/.test(n) };
}

const REGEX_CORREO_OT_ = /^[^\s@,;<>()"']+@[^\s@,;<>()"']+\.[a-z]{2,}$/i;

// Acepta texto separado por coma, punto y coma, espacios o saltos de línea, o
// un arreglo. Devuelve correos en minúsculas sin duplicados y los inválidos.
function parsearCorreosOT_(entrada) {
  const partes = Array.isArray(entrada) ? entrada : String(entrada == null ? '' : entrada).split(/[,;\s]+/);
  const validos = [], invalidos = [];
  partes.forEach(function(p) {
    const c = String(p == null ? '' : p).trim().replace(/^<|>$/g, '').toLowerCase();
    if (!c) return;
    if (!REGEX_CORREO_OT_.test(c)) { if (invalidos.indexOf(c) === -1) invalidos.push(c); return; }
    if (validos.indexOf(c) === -1) validos.push(c);
  });
  return { validos: validos, invalidos: invalidos };
}

function esCorreoInternoOT_(correo) {
  const dominio = '@' + CONFIG.ENVIO_OT.DOMINIO_INTERNO.toLowerCase();
  const c = String(correo || '').toLowerCase();
  return c.length > dominio.length && c.slice(-dominio.length) === dominio;
}

// Para = correos del cliente; CC = copias fijas + adicionales. Un correo que
// ya va en Para no se repite en CC.
function armarDestinatariosOT_(paraEntrada, ccEntrada, prueba) {
  const para = parsearCorreosOT_(paraEntrada);
  const ccExtra = parsearCorreosOT_(ccEntrada);
  const invalidos = para.invalidos.concat(ccExtra.invalidos);
  if (invalidos.length) {
    return { success: false, code: 'CORREO_INVALIDO', error: 'Correo(s) con formato inválido: ' + invalidos.join(', ') + '.' };
  }
  if (!para.validos.length) {
    return { success: false, code: 'SIN_DESTINATARIO', error: 'Agrega al menos un destinatario en "Para".' };
  }
  const cc = [];
  CONFIG.ENVIO_OT.CC_FIJOS.concat(ccExtra.validos).forEach(function(c) {
    const n = String(c).toLowerCase().trim();
    if (n && para.validos.indexOf(n) === -1 && cc.indexOf(n) === -1) cc.push(n);
  });
  if (prueba) {
    const externos = para.validos.concat(cc).filter(function(c) { return !esCorreoInternoOT_(c); });
    if (externos.length) {
      return { success: false, code: 'PRUEBA_EXTERNA',
        error: 'Un envío de prueba sólo puede ir a correos @' + CONFIG.ENVIO_OT.DOMINIO_INTERNO + '. Quita: ' + externos.join(', ') + '.' };
    }
  }
  return { success: true, para: para.validos, cc: cc };
}

function incluyeNom081_(texto) {
  return /NOM[\s-]?081/i.test(String(texto || ''));
}

function nombrePdfOT_(folio, razonSocial) {
  const limpio = s => String(s || '').replace(/[\\/:*?"<>|]+/g, ' ').replace(/\s+/g, ' ').trim();
  return 'OT_' + limpio(folio) + '_' + (limpio(razonSocial) || 'Cliente') + '.pdf';
}

function asuntoCorreoOT_(folio, razonSocial, prueba) {
  return (prueba ? '[PRUEBA] ' : '') + 'Orden de Trabajo ' + folio + ' - ' + (razonSocial || '') + ' - Ejecutiva Ambiental';
}

function escHtmlOT_(s) {
  return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;').replace(/'/g, '&#39;');
}

function fechaDMYEnvioOT_(iso) {
  const m = String(iso || '').match(/^(\d{4})-(\d{2})-(\d{2})$/);
  return m ? m[3] + '/' + m[2] + '/' + m[1] : String(iso || '');
}

// Mismo contenido que el correo que armaba SEAOT con mailto:, en texto plano
// y en HTML sencillo. El aviso de la NOM-081 sólo aparece si la OT la incluye.
// @param {Object} d { folio, cliente, sucursal, giro, registro_patronal, capacidad_instalada,
//                    capacidad_operacion, direccion, servicio, servicios:[{servicio, fecha, cantidad}] }
function construirCorreoOT_(d) {
  d = d || {};
  const v = (x, def) => { const s = String(x == null ? '' : x).trim(); return s || def; };
  const tel = CONFIG.ENVIO_OT.TELEFONO;
  const direccion = v(d.direccion, '');
  const maps = direccion ? 'https://maps.google.com/maps?q=' + encodeURIComponent(direccion) : '';
  const servicios = (Array.isArray(d.servicios) ? d.servicios : []).filter(s => s && String(s.servicio || '').trim())
    .map(s => [String(s.servicio).trim(), s.fecha ? 'Fecha: ' + fechaDMYEnvioOT_(s.fecha) : '', String(s.cantidad || '').trim()]
      .filter(Boolean).join(' | '));
  const conNom081 = incluyeNom081_(d.servicio) || servicios.some(incluyeNom081_);
  const datos = [['🏢 Razón Social', v(d.cliente, '')], ['Sucursal', v(d.sucursal, 'No especificada')],
    ['Giro/Actividad', v(d.giro, 'No especificado')]];
  const tecnica = [['⚙️ Capacidad Instalada', v(d.capacidad_instalada, 'No especificada')],
    ['⚙️ Capacidad de Operación', v(d.capacidad_operacion, 'No especificada')],
    ['⚙️ Registro Patronal', v(d.registro_patronal, 'No especificado')]];
  const aviso081 = 'Para los servicios relacionados con la NOM-081-SEMARNAT-1994, y como parte de nuestras ' +
    'obligaciones de registro en el Padrón de Laboratorios Autorizados, notificamos este servicio a la autoridad ' +
    'ambiental correspondiente. Esta notificación es un proceso estándar y no requiere ninguna acción adicional de su parte.';
  const sigue = ['Revise la orden adjunta.', 'Comparta este correo con su contacto en planta o en sitio.',
    'Si hay restricciones de acceso, horarios o requisitos adicionales, respóndanos por este medio.'];
  const epp = 'Nuestro personal acudirá con el EPP correspondiente: botas, casco, lentes, y guantes de seguridad, protección auditiva, y chaleco.';
  const ajuste = 'Si requiere algún ajuste o desea compartir indicaciones de acceso, puede responder a este correo o comunicarse al ' + tel + '.';

  const texto = [
    'Estimado,', '',
    'Su Orden de Trabajo ' + d.folio + ' ha sido generada correctamente.', '',
    'Datos principales'].concat(datos.map(p => '  • ' + p[0] + ': ' + p[1])).concat([
    '', 'Ubicación del servicio',
    '📍 Dirección: ' + direccion,
    '🔗 Google Maps: ' + (maps || 'Dirección no disponible'), '',
    '📋 Servicios incluidos'
  ]).concat(servicios.length ? servicios.map(s => '  - ' + s) : ['• Ver detalle en la orden de trabajo adjunta.'])
    .concat(['', 'Información técnica']).concat(tecnica.map(p => p[0] + ': ' + p[1]))
    .concat(conNom081 ? ['', '✅ Notificación requerida por normativa ambiental', aviso081] : [])
    .concat(['', 'Qué sigue']).concat(sigue.map(s => '• ' + s))
    .concat(['', '📌 Requisitos de seguridad', epp, '', ajuste, '', 'Gracias,', 'Ejecutiva Ambiental', 'Tel: ' + tel])
    .join('\n');

  const h = escHtmlOT_;
  const lista = items => '<ul style="margin:4px 0 12px 18px;padding:0;">' + items.map(i => '<li>' + i + '</li>').join('') + '</ul>';
  const titulo = t => '<p style="margin:14px 0 4px;font-weight:bold;color:#1e5a3e;">' + h(t) + '</p>';
  const html = '<div style="font-family:Arial,sans-serif;font-size:14px;color:#222;line-height:1.45;max-width:640px;">' +
    '<p>Estimado,</p>' +
    '<p>Su Orden de Trabajo <b>' + h(d.folio) + '</b> ha sido generada correctamente.</p>' +
    titulo('Datos principales') + lista(datos.map(p => h(p[0]) + ': <b>' + h(p[1]) + '</b>')) +
    titulo('Ubicación del servicio') +
    '<p style="margin:4px 0;">📍 Dirección: ' + h(direccion) + '<br>🔗 Google Maps: ' +
      (maps ? '<a href="' + h(maps) + '">Ver ubicación</a>' : 'Dirección no disponible') + '</p>' +
    titulo('📋 Servicios incluidos') +
      (servicios.length ? lista(servicios.map(h)) : '<p style="margin:4px 0;">Ver detalle en la orden de trabajo adjunta.</p>') +
    titulo('Información técnica') + lista(tecnica.map(p => h(p[0]) + ': ' + h(p[1]))) +
    (conNom081 ? titulo('✅ Notificación requerida por normativa ambiental') + '<p style="margin:4px 0;">' + h(aviso081) + '</p>' : '') +
    titulo('Qué sigue') + lista(sigue.map(h)) +
    titulo('📌 Requisitos de seguridad') + '<p style="margin:4px 0;">' + h(epp) + '</p>' +
    '<p>' + h(ajuste) + '</p>' +
    '<p>Gracias,<br><b>Ejecutiva Ambiental</b><br>Tel: ' + h(tel) + '</p></div>';
  // GmailApp daña los caracteres fuera del plano básico (emojis como 🏢 📍 📋):
  // llegan como "������". En HTML se mandan como entidad numérica (texto ASCII
  // que el cliente de correo vuelve a dibujar como emoji); en el texto plano se quitan.
  return { texto: textoSinEmojisAstralesOT_(texto), html: htmlConEntidadesOT_(html), conNom081: conNom081 };
}

function htmlConEntidadesOT_(html) {
  return String(html).replace(/[\uD800-\uDBFF][\uDC00-\uDFFF]/g, par =>
    '&#x' + par.codePointAt(0).toString(16).toUpperCase() + ';');
}

function textoSinEmojisAstralesOT_(texto) {
  return String(texto).replace(/[\uD800-\uDBFF][\uDC00-\uDFFF]\uFE0F?\s?/g, '');
}

// ¿Se puede enviar? Una OT con un envío "Enviada" sólo se vuelve a mandar con
// "Reenviar" explícito y motivo.
function evaluarEnvioPrevioOT_(envios, reenviar, motivo) {
  const previos = (envios || []).filter(e => e.estatus === ESTATUS_ENVIO_OK_ || e.estatus === ESTATUS_ENVIO_PENDIENTE_);
  if (!previos.length) return { permitido: true, reenvio: false };
  const ultimo = previos[previos.length - 1];
  if (!reenviar) {
    const error = ultimo.estatus === ESTATUS_ENVIO_PENDIENTE_
      ? 'Hay un envío de esta OT del ' + ultimo.fecha + ' a ' + ultimo.para + ' que no se pudo confirmar: el correo pudo haber salido. ' +
        'Revisa "Enviados" de ' + CONFIG.ENVIO_OT.REMITENTE + ' y, si no salió, usa "Reenviar".'
      : 'Esta OT ya se envió el ' + ultimo.fecha + ' a ' + ultimo.para + '. Para mandarla otra vez usa "Reenviar".';
    return { permitido: false, code: 'YA_ENVIADA', ultimo: ultimo, error: error };
  }
  if (String(motivo || '').trim().length < CONFIG.ENVIO_OT.MIN_MOTIVO_REENVIO) {
    return { permitido: false, code: 'MOTIVO_REENVIO',
      error: 'Escribe el motivo del reenvío (mínimo ' + CONFIG.ENVIO_OT.MIN_MOTIVO_REENVIO + ' caracteres).' };
  }
  return { permitido: true, reenvio: true };
}

// Decodifica el PDF que manda SEAOT (base64, con o sin prefijo data:).
function decodificarPdfOT_(base64) {
  const limpio = String(base64 || '').replace(/^data:[^,]*,/, '').replace(/\s+/g, '');
  if (!limpio) return { success: false, error: 'No llegó el PDF de la OT.' };
  let bytes;
  try { bytes = Utilities.base64Decode(limpio); } catch (e) { return { success: false, error: 'El PDF de la OT llegó dañado.' }; }
  if (bytes.length > CONFIG.ENVIO_OT.MAX_PDF_BYTES) return { success: false, error: 'El PDF de la OT es demasiado grande.' };
  const cabecera = String.fromCharCode.apply(null, bytes.slice(0, 5).map(b => b & 0xff));
  if (cabecera !== '%PDF-') return { success: false, error: 'El archivo adjunto no es un PDF válido.' };
  return { success: true, bytes: bytes };
}

// ── Hoja ENVIOS_OT ────────────────────────────────────────────────────────
function hojaEnviosOT_() {
  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  let sheet = ss.getSheetByName(CONFIG.SHEET_ENVIOS_OT);
  if (!sheet) {
    sheet = ss.insertSheet(CONFIG.SHEET_ENVIOS_OT);
    sheet.appendRow(ENVIOS_OT_HEADERS_);
    sheet.getRange(1, 1, 1, ENVIOS_OT_HEADERS_.length).setFontWeight('bold').setBackground('#1e5a3e').setFontColor('#ffffff');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function leerEnviosOT_(folio) {
  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  const sheet = ss.getSheetByName(CONFIG.SHEET_ENVIOS_OT);
  if (!sheet || sheet.getLastRow() < 2) return [];
  const values = sheet.getRange(2, 1, sheet.getLastRow() - 1, ENVIOS_OT_HEADERS_.length).getDisplayValues();
  return values.filter(r => String(r[CE_.FOLIO]).trim().toUpperCase() === folio).map(r => ({
    fecha: r[CE_.FECHA], tipo: r[CE_.TIPO], para: r[CE_.PARA], cc: r[CE_.CC], usuario: r[CE_.USUARIO],
    link_pdf: r[CE_.LINK_PDF], estatus: r[CE_.ESTATUS], detalle: r[CE_.DETALLE], intento: r[CE_.INTENTO] || ''
  }));
}

function registrarEnvioOT_(r) {
  const fila = [];
  fila[CE_.ID] = Utilities.getUuid();
  fila[CE_.FECHA] = Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'dd/MM/yyyy HH:mm:ss');
  fila[CE_.FOLIO] = r.folio; fila[CE_.TIPO] = r.tipo; fila[CE_.CLIENTE] = r.cliente || '';
  fila[CE_.SUCURSAL] = r.sucursal || ''; fila[CE_.RFC] = r.rfc || ''; fila[CE_.SERVICIO] = r.servicio || '';
  fila[CE_.REMITENTE] = CONFIG.ENVIO_OT.REMITENTE;
  fila[CE_.PARA] = (r.para || []).join(', '); fila[CE_.CC] = (r.cc || []).join(', ');
  fila[CE_.USUARIO] = r.usuario || 'desconocido'; fila[CE_.LINK_PDF] = r.link_pdf || '';
  fila[CE_.ESTATUS] = r.estatus; fila[CE_.MOTIVO] = r.motivo || ''; fila[CE_.DETALLE] = r.detalle || '';
  fila[CE_.INTENTO] = r.intento || '';
  const sheet = hojaEnviosOT_();
  const numFila = sheet.getLastRow() + 1;
  sheet.getRange(numFila, 1, 1, ENVIOS_OT_HEADERS_.length).setValues([fila.map(textoSeguroSheet_)]);
  SpreadsheetApp.flush();
  return numFila;
}

// Cierra el intento "Enviando" con su resultado final.
function cerrarEnvioOT_(numFila, estatus, detalle) {
  const sheet = hojaEnviosOT_();
  sheet.getRange(numFila, CE_.ESTATUS + 1).setValue(estatus);
  if (detalle) sheet.getRange(numFila, CE_.DETALLE + 1).setValue(textoSeguroSheet_(detalle));
  SpreadsheetApp.flush();
}

// ── Contexto común de preparar y enviar ──────────────────────────────────
// Aplica las reglas de emisión: OT registrada, no cancelada, mismos datos que
// el formulario y serie OT/OTB/OTC de 4 dígitos. Los folios PRUEBA- no se
// buscan en ORDENES_TRABAJO.
function contextoEnvioOT_(data) {
  data = data || {};
  const nf = normalizarFolioEnvioOT_(data.folio);
  if (!nf.folio) return { success: false, error: 'Falta el folio de la OT.' };
  if (!nf.valido) {
    return { success: false, code: 'FOLIO_INVALIDO',
      error: 'El folio ' + nf.folio + ' no tiene el formato de las series OT, OTB u OTC con consecutivo de 4 dígitos (ej. OTB2611-0012).' };
  }
  const ctx = { success: true, folio: nf.folio, prueba: nf.prueba, cliente: String(data.cliente || '').trim(),
    sucursal: String(data.sucursal || '').trim(), rfc: String(data.rfc || '').toUpperCase().trim(),
    servicio: String(data.servicio || '').trim(), linkDrive: '', correosPerfil: [] };
  if (!ctx.prueba) {
    const v = verificarFolioOT_({ folio: nf.folio, rfc: ctx.rfc, cliente: ctx.cliente, sucursal: ctx.sucursal, servicio: ctx.servicio });
    if (!v.success) return { success: false, error: v.error };
    if (!v.permitido) return { success: false, code: v.motivo, error: v.mensaje };
    const values = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID).getSheetByName(CONFIG.SHEET_OT).getDataRange().getDisplayValues();
    for (let i = values.length - 1; i >= 1; i--) {
      if (normalizarFolioOT_(values[i][CO.OT]) !== nf.folio) continue;
      if (diferenciasFolioOT_({ cliente: values[i][CO.CLIENTE], sucursal: values[i][CO.SUCURSAL], rfc: values[i][CO.RFC],
          nom: values[i][CO.NOM] }, { folio: nf.folio, rfc: ctx.rfc, cliente: ctx.cliente, sucursal: ctx.sucursal, servicio: ctx.servicio }).length) continue;
      ctx.cliente = values[i][CO.CLIENTE] || ctx.cliente;
      ctx.sucursal = values[i][CO.SUCURSAL] || ctx.sucursal;
      ctx.linkDrive = values[i][CO.LINK_DRIVE] || '';
      break;
    }
  }
  if (!ctx.cliente) return { success: false, error: 'Falta la razón social del cliente.' };
  ctx.correosPerfil = correosPerfilClienteOT_(ctx.rfc, ctx.sucursal, ctx.cliente);
  return ctx;
}

// Correo(s) registrados en CLIENTES_MAESTRO para RFC + sucursal.
function correosPerfilClienteOT_(rfc, sucursal, razonSocial) {
  if (!rfc || !sucursal) return { texto: '', lista: [] };
  try {
    const all = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID).getSheetByName(CONFIG.SHEET_CLIENTES).getDataRange().getValues();
    const fila = buscarFilaClienteExistente_(all, rfc, sucursal, razonSocial);
    if (fila === -1) return { texto: '', lista: [] };
    const texto = String(all[fila - 1][CL.CORREO] || '').trim();
    return { texto: texto, lista: parsearCorreosOT_(texto).validos };
  } catch (e) {
    Logger.log('correosPerfilClienteOT_ error: ' + e.message);
    return { texto: '', lista: [] };
  }
}

// El alias debe estar dado de alta como "Enviar como" en la cuenta dueña del script.
function remitenteDisponibleOT_() {
  const remitente = CONFIG.ENVIO_OT.REMITENTE.toLowerCase();
  try {
    if (String(Session.getEffectiveUser().getEmail() || '').toLowerCase() === remitente) return { ok: true };
    const alias = GmailApp.getAliases().map(a => String(a).toLowerCase());
    if (alias.indexOf(remitente) !== -1) return { ok: true };
    return { ok: false, error: 'La cuenta que ejecuta el script no tiene dado de alta ' + CONFIG.ENVIO_OT.REMITENTE +
      ' como "Enviar como" en Gmail. No se envió nada; avisa al administrador.' };
  } catch (e) {
    return { ok: false, error: 'No se pudo comprobar el remitente ' + CONFIG.ENVIO_OT.REMITENTE + ': ' + e.message };
  }
}

function obtenerSubcarpetaOT_(padre, nombre) {
  const it = padre.getFoldersByName(nombre);
  return it.hasNext() ? it.next() : padre.createFolder(nombre);
}

// Guarda el PDF en la carpeta de la sucursal → ORDENES DE TRABAJO. Un reenvío
// con el mismo PDF reutiliza el archivo; si cambió, se guarda como versión.
function guardarPdfOTEnDrive_(ctx, blob) {
  let base;
  if (ctx.prueba) {
    base = obtenerSubcarpetaOT_(DriveApp.getFolderById(CONFIG.FOLDER_ID), CONFIG.ENVIO_OT.CARPETA_PRUEBAS);
  } else {
    // Mismo resolvedor que SEAINF: el maestro RFC+sucursal manda, y la liga
    // guardada en la OT sólo se acepta si la carpeta pertenece a ese cliente y
    // sucursal (nunca la raíz ni la carpeta de otro cliente).
    base = resolveClientBranchFolder_({ rfc: ctx.rfc, sucursal: ctx.sucursal, cliente: ctx.cliente, linkDrive: ctx.linkDrive });
    if (!base) throw new Error('No se encontró la carpeta de Drive de este cliente y sucursal para guardar el PDF.');
  }
  const destino = obtenerSubcarpetaOT_(base, CONFIG.ENVIO_OT.SUBCARPETA_DRIVE);
  const nombre = sanitizeDriveFileName_(blob.getName());
  blob.setName(nombre);
  const existentes = destino.getFilesByName(nombre);
  if (existentes.hasNext()) {
    const actual = existentes.next();
    if (driveFileMatchesBlob_(actual, blob)) return actual.getUrl();
    blob.setName(versionedFileName_(destino, nombre));
  }
  return destino.createFile(blob).getUrl();
}

// ── Acciones ──────────────────────────────────────────────────────────────

/**
 * Datos del modal de preverificación. No escribe nada.
 * @param {Object} data { folio, rfc, cliente, sucursal, servicio, cuerpo:{...} }
 */
function prepararEnvioOT_(data) {
  const ctx = contextoEnvioOT_(data);
  if (!ctx.success) return ctx;
  const envios = leerEnviosOT_(ctx.folio);
  const previo = evaluarEnvioPrevioOT_(envios, false, '');
  const estadoIntento = estadoIntentoOT_(envios, normalizarIntentoOT_(data && data.intento_id));
  const cuerpo = construirCorreoOT_(Object.assign({}, (data && data.cuerpo) || {},
    { folio: ctx.folio, cliente: ctx.cliente, sucursal: ctx.sucursal, servicio: ctx.servicio }));
  return {
    success: true, folio: ctx.folio, prueba: ctx.prueba,
    remitente: CONFIG.ENVIO_OT.REMITENTE, nombre_remitente: CONFIG.ENVIO_OT.NOMBRE_REMITENTE,
    cc_fijos: CONFIG.ENVIO_OT.CC_FIJOS.slice(), dominio_interno: CONFIG.ENVIO_OT.DOMINIO_INTERNO,
    asunto: asuntoCorreoOT_(ctx.folio, ctx.cliente, ctx.prueba),
    nombre_pdf: nombrePdfOT_(ctx.folio, ctx.cliente),
    correos_perfil: ctx.correosPerfil.lista, correo_perfil_texto: ctx.correosPerfil.texto,
    cuerpo_html: cuerpo.html,
    ya_enviada: !previo.permitido, ultimo_envio: previo.ultimo || null,
    envios: envios.slice(-5),
    estado_intento: estadoIntento.estatus,
    min_motivo_reenvio: CONFIG.ENVIO_OT.MIN_MOTIVO_REENVIO
  };
}

/**
 * Envía la OT con el PDF adjunto y la registra en ENVIOS_OT.
 * @param {Object} data { folio, rfc, cliente, sucursal, servicio, para, cc_extra, pdf_base64,
 *                        reenviar, motivo_reenvio, actualizar_perfil, cuerpo:{...} }
 */
function enviarOT_(data, usuario) {
  const ctx = contextoEnvioOT_(data);
  if (!ctx.success) return ctx;
  const dest = armarDestinatariosOT_(data.para, data.cc_extra, ctx.prueba);
  if (!dest.success) return dest;
  const envios = leerEnviosOT_(ctx.folio);
  // Reintento de un intento que ya llegó a Gmail (respuesta perdida): no se
  // vuelve a enviar, ni siquiera con "Reenviar" marcado.
  const intento = normalizarIntentoOT_(data.intento_id);
  const previoIntento = estadoIntentoOT_(envios, intento);
  if (previoIntento.estatus === ESTATUS_ENVIO_OK_) {
    return { success: true, duplicado: true, estatus: ESTATUS_ENVIO_OK_, folio: ctx.folio, tipo: previoIntento.tipo,
      para: String(previoIntento.para || '').split(/,\s*/).filter(Boolean), cc: String(previoIntento.cc || '').split(/,\s*/).filter(Boolean),
      remitente: CONFIG.ENVIO_OT.REMITENTE, link_pdf: previoIntento.link_pdf, cambio_perfil: '' };
  }
  if (previoIntento.estatus === ESTATUS_ENVIO_PENDIENTE_) {
    return { success: false, code: 'SIN_CONFIRMAR', error: 'Este envío (' + previoIntento.fecha + ') no se pudo confirmar: el correo pudo haber salido. ' +
      'Revisa "Enviados" de ' + CONFIG.ENVIO_OT.REMITENTE + ' antes de volver a intentarlo.' };
  }
  const previo = evaluarEnvioPrevioOT_(envios, !!data.reenviar, data.motivo_reenvio);
  if (!previo.permitido) return { success: false, code: previo.code, error: previo.error };
  const pdf = decodificarPdfOT_(data.pdf_base64);
  if (!pdf.success) return { success: false, code: 'PDF_INVALIDO', error: pdf.error };

  const tipo = ctx.prueba ? 'PRUEBA' : (previo.reenvio ? 'REENVÍO' : 'ENVÍO');
  const registro = { folio: ctx.folio, tipo: tipo, cliente: ctx.cliente, sucursal: ctx.sucursal, rfc: ctx.rfc,
    servicio: ctx.servicio, para: dest.para, cc: dest.cc, usuario: usuario, intento: intento,
    motivo: previo.reenvio ? String(data.motivo_reenvio || '').trim() : '' };
  const fallo = (detalle, linkPdf) => {
    registrarEnvioOT_(Object.assign({}, registro, { estatus: ESTATUS_ENVIO_ERROR_, detalle: detalle, link_pdf: linkPdf || '' }));
    registrarAuditoria_(usuario, 'ENVIO_OT_ERROR', ctx.folio, 'envio', '', detalle);
    return { success: false, code: 'ERROR_ENVIO', estatus: ESTATUS_ENVIO_ERROR_, error: detalle };
  };

  const remitente = remitenteDisponibleOT_();
  if (!remitente.ok) return fallo(remitente.error);
  try {
    if (MailApp.getRemainingDailyQuota() < dest.para.length + dest.cc.length) {
      return fallo('Se agotó la cuota diaria de correos de la cuenta del script. Intenta mañana.');
    }
  } catch (_) { /* si no se puede consultar la cuota, se intenta el envío */ }

  const blob = Utilities.newBlob(pdf.bytes, 'application/pdf', nombrePdfOT_(ctx.folio, ctx.cliente));
  let linkPdf = '';
  try {
    linkPdf = guardarPdfOTEnDrive_(ctx, blob.copyBlob());
  } catch (e) {
    return fallo('No se pudo guardar el PDF en Drive: ' + e.message);
  }

  const correo = construirCorreoOT_(Object.assign({}, data.cuerpo || {},
    { folio: ctx.folio, cliente: ctx.cliente, sucursal: ctx.sucursal, servicio: ctx.servicio }));
  // El intento queda escrito antes del envío: si algo falla después de que
  // Gmail lo mandó, la fila "Enviando" impide un segundo envío automático.
  const filaEnvio = registrarEnvioOT_(Object.assign({}, registro, { estatus: ESTATUS_ENVIO_PENDIENTE_, link_pdf: linkPdf }));
  try {
    GmailApp.sendEmail(dest.para.join(','), asuntoCorreoOT_(ctx.folio, ctx.cliente, ctx.prueba), correo.texto, {
      from: CONFIG.ENVIO_OT.REMITENTE,
      name: CONFIG.ENVIO_OT.NOMBRE_REMITENTE,
      replyTo: CONFIG.ENVIO_OT.REPLY_TO,
      cc: dest.cc.join(','),
      htmlBody: correo.html,
      attachments: [blob]
    });
  } catch (e) {
    const detalle = 'Gmail no envió el correo: ' + e.message;
    cerrarEnvioOT_(filaEnvio, ESTATUS_ENVIO_ERROR_, detalle);
    registrarAuditoria_(usuario, 'ENVIO_OT_ERROR', ctx.folio, 'envio', '', detalle);
    return { success: false, code: 'ERROR_ENVIO', estatus: ESTATUS_ENVIO_ERROR_, error: detalle };
  }

  try {
    cerrarEnvioOT_(filaEnvio, ESTATUS_ENVIO_OK_);
  } catch (e) {
    // El correo sí salió; la fila se queda en "Enviando" y sigue bloqueando reenvíos.
    Logger.log('enviarOT_: correo enviado pero no se pudo marcar como Enviada: ' + e.message);
  }
  registrarAuditoria_(usuario, tipo === 'REENVÍO' ? 'REENVIO_OT' : 'ENVIO_OT', ctx.folio, 'envio', '',
    'Para: ' + dest.para.join(', ') + ' | CC: ' + dest.cc.join(', '));

  // El cambio de correo en el perfil nunca se aplica directo: es dato crítico
  // y entra al flujo de aprobación de CAMBIOS_PENDIENTES.
  let cambioPerfil = '';
  if (data.actualizar_perfil && !ctx.prueba) {
    try {
      const nuevo = dest.para.join(', ');
      if (normalizarValorCliente_(nuevo) !== normalizarValorCliente_(ctx.correosPerfil.lista.join(', '))) {
        registrarCambiosPendientes_({ rfc: ctx.rfc, sucursal: ctx.sucursal, razon_social: ctx.cliente },
          [{ campo: 'correo_informe', etiqueta: 'Correo para informes', anterior: ctx.correosPerfil.texto, nuevo: nuevo }],
          'SEAOT', { nombre_solicitante: usuario });
        cambioPerfil = 'PENDIENTE';
      } else {
        cambioPerfil = 'SIN_CAMBIO';
      }
    } catch (e) {
      Logger.log('enviarOT_ cambio de perfil: ' + e.message);
      cambioPerfil = 'ERROR';
    }
  }
  return { success: true, estatus: ESTATUS_ENVIO_OK_, folio: ctx.folio, tipo: tipo, para: dest.para, cc: dest.cc,
    remitente: CONFIG.ENVIO_OT.REMITENTE, link_pdf: linkPdf, cambio_perfil: cambioPerfil };
}

// Aviso al equipo interno. Una falla de correo no revierte el cambio, que ya
// quedó en la hoja y en AUDITORIA.
function notificarGestionOT_(tipo, row, usuario, lineas) {
  try {
    const folio = String(row[CO.OT] || '').trim();
    const cliente = `${row[CO.CLIENTE] || '-'} / ${row[CO.SUCURSAL] || '-'}`;
    const cuerpo = [
      `${tipo} DE ORDEN DE TRABAJO`,
      '',
      `OT: ${folio} (${row[CO.TIPO] || '-'})`,
      `Cliente: ${cliente}`,
      `Servicio: ${row[CO.NOM] || '-'}`,
      `Personal: ${row[CO.PERSONAL] || '-'}`,
      ''
    ].concat(lineas.filter(Boolean)).concat(['', `Realizado por: ${usuario || 'desconocido'} desde SEAOT.`]).join('\n');
    enviarNotificacion_(destinatariosConCalidad_(), `${tipo === 'CANCELACIÓN' ? 'OT cancelada' : 'OT reprogramada'} · ${folio} · ${row[CO.CLIENTE] || ''}`,
      cuerpo, {});
  } catch (e) {
    Logger.log('notificarGestionOT_ error: ' + e.message);
  }
}

// Actualiza el estatus interno del informe en la hoja INFORMES (col N).
// NO toca ORDENES_TRABAJO ni ESTATUS_EXTERNO.
function updateEstatusInformeSafe_(data, usuario) {
  if (!data || !data.ot || !data.estatus) return { success: false, error: 'Faltan campos requeridos: ot, estatus.' };
  const sheet = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID).getSheetByName(CONFIG.SHEET_INFORMES);
  const values = sheet.getDataRange().getValues();
  const normalizedOt = normalizeOtForSeainf_(data.ot);

  // Buscar la última fila de INFORMES que coincida con el OT
  for (let i = values.length - 1; i >= 1; i--) {
    if (normalizeOtForSeainf_(values[i][CI.OT]) === normalizedOt) {
      const valorAnterior = String(values[i][CI.ESTATUS]);
      const nuevoEstatus = String(data.estatus).toUpperCase();
      const targetRow = i + 1;
      const targetCol = CI.ESTATUS + 1;
      sheet.getRange(targetRow, targetCol).setValue(nuevoEstatus);
      SpreadsheetApp.flush();
      registrarAuditoria_(usuario || 'desconocido', 'UPDATE_ESTATUS_INFORME', data.ot, 'estatus_informe', valorAnterior, nuevoEstatus);
      return { success: true, message: 'Estatus informe actualizado' };
    }
  }
  return { success: false, error: 'Informe no encontrado en INFORMES para OT: ' + data.ot };
}
function updateResponsableSafe_(data, usuario) {
  if (!data || !data.ot || data.responsable === undefined) return { success: false, error: 'Faltan campos requeridos: ot, responsable.' };
  const sheet = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID).getSheetByName(CONFIG.SHEET_OT);
  const values = sheet.getDataRange().getValues();
  const otMatch = findOtRowForSeainf_(values, data.ot, { minSheetRow: 2 });
  if (!otMatch) return { success: false, error: 'OT no encontrada' };

  const valorAnterior = String(values[otMatch.arrayIndex][CO.PERSONAL]);
  sheet.getRange(otMatch.sheetRow, CO.PERSONAL + 1).setValue(data.responsable);
  registrarAuditoria_(usuario || 'desconocido', 'UPDATE_RESPONSABLE', data.ot, 'personal_asignado', valorAnterior, data.responsable);
  return { success: true, _debug: { fila: otMatch.sheetRow } };
}
// Actualiza Responsable en la hoja INFORMES (col P = CI.RESPONSABLE).
// Usada por SEAINF via acción updateRespInf. No toca ORDENES_TRABAJO.
function updateResponsableInformeSafe_(data, usuario) {
  if (!data || !data.ot || data.responsable === undefined)
    return { success: false, error: 'Faltan campos requeridos: ot, responsable.' };
  const sheet = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID).getSheetByName(CONFIG.SHEET_INFORMES);
  const values = sheet.getDataRange().getValues();
  const normalizedOt = normalizeOtForSeainf_(data.ot);
  for (let i = values.length - 1; i >= 1; i--) {
    if (normalizeOtForSeainf_(values[i][CI.OT]) === normalizedOt) {
      const valorAnterior = String(values[i][CI.RESPONSABLE]);
      sheet.getRange(i + 1, CI.RESPONSABLE + 1).setValue(data.responsable);
      SpreadsheetApp.flush();
      registrarAuditoria_(usuario || 'desconocido', 'UPDATE_RESPONSABLE_INFORME',
        data.ot, 'responsable', valorAnterior, data.responsable);
      return { success: true };
    }
  }
  return { success: false, error: 'Informe no encontrado en INFORMES para OT: ' + data.ot };
}
// =========================================================================
// FASE 4: TABLERO / DASHBOARD
// =========================================================================
function fase4_GetTablero() {
  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  const sheet = ss.getSheetByName(CONFIG.SHEET_OT);
  const data = sheet.getDataRange().getDisplayValues();
  // Construir mapa RFC+Sucursal → asesor_consultor desde CLIENTES_MAESTRO
  const clientesSheet = ss.getSheetByName(CONFIG.SHEET_CLIENTES);
  const clientesData = clientesSheet.getDataRange().getDisplayValues();
  const asesorMap = {};
  clientesData.slice(1).forEach(row => {
    const rfc = String(row[CL.RFC] || '').toUpperCase().trim();
    const suc = String(row[CL.SUCURSAL] || '').trim();
    const asesor = String(row[CL.ASESOR_CONSULTOR] || '').trim();
    if (rfc && suc) asesorMap[rfc + '|' + suc] = asesor;
  });
  const latestRowsByOt = {};
  for (let i = data.length - 1; i >= 1; i--) {
    const normalizedOt = normalizeOtForSeainf_(data[i][CO.OT]);
    if (!normalizedOt || latestRowsByOt[normalizedOt]) continue;
    latestRowsByOt[normalizedOt] = data[i];
  }

  const registros = Object.keys(latestRowsByOt).map(normalizedOt => {
    const row = latestRowsByOt[normalizedOt];
    const rfc = String(row[CO.RFC] || '').toUpperCase().trim();
    const suc = String(row[CO.SUCURSAL] || '').trim();
    return {
      ot:                  row[CO.OT],
      nom:                 row[CO.NOM],
      cliente:             row[CO.CLIENTE],
      sucursal:            row[CO.SUCURSAL],
      rfc:                 rfc,
      tipo_orden:          row[CO.TIPO],
      responsable:         row[CO.PERSONAL],
      fecha_visita:        row[CO.FECHA_VISITA],
      fechaEntrega:        row[CO.FECHA_ENTREGA],
      fechaRealEntrega:    row[CO.FECHA_REAL],
      estatus:             row[CO.ESTATUS_EXTERNO],
      link_drive:          row[CO.LINK_DRIVE],
      asesor_consultor:    asesorMap[rfc + '|' + suc] || '',
      fechaPausa:          row[CO.FECHA_PAUSA]          || '',
      motivoPausa:         row[CO.MOTIVO_PAUSA]         || '',
      fechaInfoCompleta:   row[CO.FECHA_INFO_COMPLETA]  || ''
    };
  });
  return { success: true, data: registros };
}
// =========================================================================
// INFORMES — Lectura y dashboard interno (SEAINF)
// =========================================================================
function getInformesSafe_() {
  const sheet = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID).getSheetByName(CONFIG.SHEET_INFORMES);
  const values = sheet.getDataRange().getDisplayValues();
  const informes = values.slice(1).map(row => ({
    numInforme:     row[CI.NUM_INFORME],
    tipoOrden:      row[CI.TIPO_ORDEN],
    ot:             row[CI.OT],
    nom:            row[CI.NOM],
    cliente:        row[CI.CLIENTE],
    sucursal:       row[CI.SUCURSAL],
    rfc:            row[CI.RFC],
    solicitante:    row[CI.SOLICITANTE],
    telefono:       row[CI.TELEFONO],
    direccion:      row[CI.DIRECCION],
    fechaServicio:  row[CI.FECHA_SERVICIO],
    fechaEntrega:   row[CI.FECHA_ENTREGA],
    esCapacitacion: row[CI.ES_CAPACITACION],
    estatus:        row[CI.ESTATUS],
    link_drive:     row[CI.LINK_DRIVE],
    responsable:    row[CI.RESPONSABLE]
  })).filter(inf => inf.ot && inf.ot.trim() !== '');
  return { success: true, data: informes };
}
// Informes enviados por el script local de envíos (pestaña INFORMES del archivo
// PANEL DE EJECUTIVA). Columnas: A fecha · B empresa · C NOM · D persona ·
// E correo · F link · G remitente · H RFC · L sucursal. Se usan los valores
// mostrados, igual que el CSV publicado al que reemplaza.
function getInformesEnviados_() {
  const sheet = SpreadsheetApp.openById(CONFIG.INFORMES_ENVIADOS_SPREADSHEET_ID)
    .getSheetByName(CONFIG.SHEET_INFORMES_ENVIADOS);
  if (!sheet) return { success: false, error: 'No se encontró la pestaña ' + CONFIG.SHEET_INFORMES_ENVIADOS + ' de informes enviados.' };
  const values = sheet.getDataRange().getDisplayValues();
  const informes = values.slice(1).map(row => ({
    fecha:     row[0] || '',
    empresa:   row[1] || '',
    nom:       row[2] || '',
    persona:   row[3] || '',
    correo:    row[4] || '',
    link:      row[5] || '',
    remitente: row[6] || '',
    rfc:       row[7] || '',
    sucursal:  row[11] || ''
  })).filter(inf => inf.empresa && inf.link);
  return { success: true, data: informes };
}
function fase4_GetTableroInf() {
  return getInformesSafe_();
}
// =========================================================================
// TEST DIAGNÓSTICO — ejecutar manualmente desde el editor GAS
// =========================================================================
function testDiagnosticoEstatusInforme() {
  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  const sheet = ss.getSheetByName(CONFIG.SHEET_OT);
  if (!sheet) { Logger.log('ERROR: hoja ORDENES_TRABAJO no encontrada'); return; }

  const values = sheet.getDataRange().getValues();
  Logger.log('Total filas (con encabezado): ' + values.length);
  Logger.log('Encabezados: ' + JSON.stringify(values[0]));
  Logger.log('col[15] del encabezado: "' + values[0][15] + '"');

  // Buscar primera fila con OT
  const primeraFila = values[1];
  if (!primeraFila) { Logger.log('No hay filas de datos'); return; }
  Logger.log('Primera OT encontrada: "' + primeraFila[1] + '"');
  Logger.log('Valor actual col P (idx15): "' + primeraFila[15] + '"');

  // Intentar escribir TEST en col P de la fila 2
  sheet.getRange(2, 16).setValue('DIAGNOSTICO_TEST');
  SpreadsheetApp.flush();
  const leido = sheet.getRange(2, 16).getValue();
  Logger.log('Escrito "DIAGNOSTICO_TEST", leído de vuelta: "' + leido + '"');
  if (leido === 'DIAGNOSTICO_TEST') {
    Logger.log('✅ WRITE FUNCIONA correctamente en col P');
    // Limpiar el test
    sheet.getRange(2, 16).setValue(primeraFila[15]);
    Logger.log('Valor restaurado a: "' + primeraFila[15] + '"');
  } else {
    Logger.log('❌ WRITE FALLÓ — posible protección de celda o rango');
  }
}
// =========================================================================
// UTILIDADES
// =========================================================================
function guardarArchivos(data, carpetaCliente, addLog) {
  const files = [];
  const fileFields = [
    { key: 'planos', label: '1) Planos generales' }, { key: 'mantenimiento', label: '2) Prog. Mantenimiento' },
    { key: 'proceso_produccion', label: '3) Proceso Producción' }, { key: 'requisitos_ingreso', label: '4) Requisitos Ingreso' },
    { key: 'ine_atencion', label: 'A) INE Atiende' }, { key: 'ine_testigo1', label: 'B) INE Testigo 1' },
    { key: 'ine_testigo2', label: 'C) INE Testigo 2' }, { key: 'poder_notarial', label: 'D) Poder Notarial (NOM-020)' },
    { key: 'ine_representante', label: 'E) INE Representante (NOM-020)' }, { key: 'situacion_fiscal', label: 'F) Sit. Fiscal (NOM-020)' },
    { key: 'licencia', label: 'G) Licencia/Cédula' }, { key: 'dc3', label: 'H) DC-3 Operador' },
    { key: 'calibracion_valvula', label: 'I) Calibración Válvula' },
    { key: 'hojas_campo_laboratorio', label: 'J) Hojas de campo del servicio' },
    { key: 'fotografia_laboratorio', label: 'K) Fotografía del servicio' },
    { key: 'croquis_laboratorio', label: 'L) Croquis de puntos de medición' },
    { key: 'pipc_licencia_funcionamiento', label: 'PIPC - 1) Lic. Funcionamiento' },
    { key: 'pipc_uso_suelo', label: 'PIPC - 2) Uso de Suelo' }, { key: 'pipc_predial', label: 'PIPC - 3) Predial' },
    { key: 'pipc_poliza_seguro', label: 'PIPC - 4) Póliza Seguro' }, { key: 'pipc_mant_extintores', label: 'PIPC - 5) Mant. Extintores' },
    { key: 'pipc_situacion_fiscal', label: 'PIPC - 6) Sit. Fiscal' }, { key: 'pipc_ine_representante', label: 'PIPC - 7) INE Rep. Legal' },
    { key: 'pipc_acta_constitutiva', label: 'PIPC - 8) Acta Constitutiva' }, { key: 'pipc_poder_notarial', label: 'PIPC - 9) Poder Notarial' },
    { key: 'pipc_evidencia_simulacros', label: 'PIPC - 10) Simulacros' }, { key: 'pipc_organigrama_brigadas', label: 'PIPC - 11) Brigadas' },
    { key: 'pipc_detectores_humo', label: 'PIPC - 12) Detectores Humo' }, { key: 'pipc_medidas_preventivas', label: 'PIPC - 13) Medidas Preventivas' },
    { key: 'pipc_gas_natural', label: 'PIPC - 14) Gas Natural' }, { key: 'pipc_sustancias_quimicas', label: 'PIPC - 15) Sust. Químicas' },
    { key: 'pipc_dc3_operadores', label: 'PIPC - 16) DC3 Montacargas' }
  ];
  fileFields.forEach(field => {
    const fileData = data[field.key]; const fileName = data[field.key + '_filename'];
    if (fileData && fileName && typeof fileData === 'string' && fileData.startsWith('data:')) {
      try {
        const parts = fileData.split(',');
        const mimeMatch = parts[0].match(/:(.*?);/);
        if (!mimeMatch) { if (addLog) addLog('⚠️ MIME inválido en: ' + fileName); return; }
        const mimeType = mimeMatch[1];
        // Validar tamaño y tipo antes de decodificar
        const validacion = validarArchivo_(parts[1] || '', mimeType, fileName);
        if (!validacion.valid) { if (addLog) addLog('⚠️ Archivo rechazado: ' + validacion.error); return; }
        // Renombrar el archivo con base en el texto de la celda correspondiente
        const ext = fileName.includes('.') ? fileName.split('.').pop() : '';
        let baseName;
        if (field.key === 'ine_testigo1') {
          baseName = data.testigo1 ? `B) INE Testigo 1 - ${data.testigo1}` : 'B) INE Testigo 1';
        } else if (field.key === 'ine_testigo2') {
          baseName = data.testigo2 ? `C) INE Testigo 2 - ${data.testigo2}` : 'C) INE Testigo 2';
        } else {
          baseName = field.label;
        }
        const finalName = ext ? `${sanitizeFileName(baseName)}.${ext}` : sanitizeFileName(baseName);
        const blob = Utilities.newBlob(Utilities.base64Decode(parts[1]), mimeType, finalName);
        const file = carpetaCliente.createFile(blob);
        files.push({ name: finalName, label: field.label, url: file.getUrl(), size: data[field.key + '_size'] || 0 });
        if (addLog) addLog(`  - Archivo guardado: ${finalName}`);
      } catch (error) { if (addLog) addLog('⚠️ Error: ' + error.toString()); }
    }
  });
  return files;
}
function generarPerfilSheet(data, carpetaCliente, cleanedCompany, cleanedBranch, timestamp, addLog) {
  const ss = SpreadsheetApp.create(`${timestamp}_Perfil_${cleanedCompany}_${cleanedBranch}`);
  const sheet = ss.getSheets()[0]; sheet.setName('PERFIL DE DATOS');
  const verde = '#1e5a3e'; const valueBg = '#F0F0F0';
  const setHeader = (range, text) => { sheet.getRange(range).merge().setValue(text).setBackground(verde).setFontColor('#FFFFFF').setFontWeight('bold').setHorizontalAlignment('center'); };
  const fillFieldCell = (labelRange, label, valueCellA1, value, opt = {}) => {
    sheet.getRange(labelRange).merge().setValue(label).setFontWeight('bold');
    const r = sheet.getRange(valueCellA1); r.setValue(textoSeguroSheet_(value || '')).setBackground(valueBg).setBorder(true, true, true, true, false, false);
    if (opt.boldValue) r.setFontWeight('bold'); if (opt.wrap) r.setWrap(true).setVerticalAlignment('top');
  };
  sheet.getRange('A1:L1').merge().setValue('PERFIL DE DATOS TÉCNICOS - EJECUTIVA AMBIENTAL').setBackground(verde).setFontColor('#FFFFFF').setFontWeight('bold').setHorizontalAlignment('center');
  fillFieldCell('B3:C3', 'Nombre solicitante:', 'D3', data.nombre_solicitante, { wrap: true });
  fillFieldCell('B5:C5', 'Razón Social:', 'D5', data.razon_social, { wrap: true });
  sheet.getRange('B6:C6').merge().setValue('SUCURSAL:').setFontWeight('bold').setFontColor('red');
  sheet.getRange('D6').setValue(textoSeguroSheet_(data.sucursal || '')).setBackground(valueBg).setBorder(true, true, true, true, false, false).setFontWeight('bold').setWrap(true);
  fillFieldCell('B7:C7', 'RFC:', 'D7', data.rfc);
  fillFieldCell('H7:H7', 'Teléfono Empresa:', 'I7', data.telefono_empresa);
  fillFieldCell('B9:C9', 'Representante Legal:', 'D9', data.representante_legal, { wrap: true });
  fillFieldCell('B11:C11', 'Dirección evaluación:', 'D11', data.direccion_evaluacion, { wrap: true });
  fillFieldCell('B13:C13', 'Responsable atiende:', 'D13', data.responsable, { wrap: true });
  fillFieldCell('H13:H13', 'Contacto Atiende:', 'I13', data.telefono_responsable);
  fillFieldCell('B15:C15', 'Giro:', 'D15', data.giro);
  fillFieldCell('B17:C17', 'Actividad:', 'D17', data.actividad_principal, { wrap: true });
  fillFieldCell('B19:C19', 'Registro Patronal:', 'D19', data.registro_patronal);
  fillFieldCell('B21:C21', 'Capacidad operación:', 'D21', data.capacidad_operacion, { wrap: true });
  fillFieldCell('H21:H21', 'Capacidad instalada:', 'I21', data.capacidad_instalada, { wrap: true });
  fillFieldCell('B23:C23', 'Horarios y Turnos:', 'D23', data.dias_turnos_horarios, { wrap: true });
  fillFieldCell('B26:C26', 'A quien se dirige:', 'D26', data.nombre_dirigido, { wrap: true });
  fillFieldCell('B28:C28', 'Puesto de quien dirige:', 'D28', data.puesto_dirigido, { wrap: true });
  fillFieldCell('B30:C30', 'Correo envío informe:', 'D30', data.correo_informe, { wrap: true });
  sheet.getRange('A32:L32').merge().setValue('DESCRIPCIÓN DEL PROCESO').setBackground(verde).setFontColor('#FFFFFF').setFontWeight('bold').setHorizontalAlignment('center');
  sheet.getRange('A33:L36').merge().setValue(textoSeguroSheet_(data.descripcion_proceso || '')).setVerticalAlignment('top').setWrap(true).setBackground(valueBg).setBorder(true, true, true, true, false, false);
  sheet.getRange('A1:L36').setFontFamily('Arial');
  sheet.setColumnWidth(2, 170); sheet.setColumnWidth(4, 280); sheet.setColumnWidth(8, 160); sheet.setColumnWidth(9, 220);
  let currentRow = 38; setHeader(`A${currentRow}:L${currentRow}`, 'FECHAS PREFERIDAS');
  sheet.getRange(`B${currentRow+1}:L${currentRow+3}`).merge().setValue(textoSeguroSheet_(data.fechas_preferidas || 'No especificadas')).setBackground(valueBg).setWrap(true).setBorder(true, true, true, true, false, false);
  if (data.aplica_nom020) {
    setHeader(`A${currentRow+5}:L${currentRow+5}`, 'NOM-020-STPS');
    sheet.getRange(`B${currentRow+6}:L${currentRow+6}`).merge().setValue(data.aplica_nom020 === 'si' ? 'SÍ APLICA' : 'NO APLICA').setHorizontalAlignment('center').setFontWeight('bold');
    if (data.aplica_nom020 === 'si') {
      fillFieldCell(`B${currentRow+7}:C${currentRow+7}`, 'Jefe de Mantenimiento / Responsable:', `D${currentRow+7}`, data.jefe_mantenimiento || '', { wrap: true });
      setHeader(`A${currentRow+9}:L${currentRow+9}`, 'TESTIGOS NOM-020-STPS');
      fillFieldCell(`B${currentRow+10}:C${currentRow+10}`, 'Testigo 1 (Nombre y Puesto):', `D${currentRow+10}`, data.testigo1 || '', { wrap: true });
      fillFieldCell(`B${currentRow+12}:C${currentRow+12}`, 'Testigo 2 (Nombre y Puesto):', `D${currentRow+12}`, data.testigo2 || '', { wrap: true });
    }
  }
  const archivoSheet = DriveApp.getFileById(ss.getId()); archivoSheet.moveTo(carpetaCliente);
  return archivoSheet.getUrl();
}
function enviarNotificacionRobusta(data, files, carpetaCliente, sheetUrl, addLog) {
  let lastError = null;
  const esPaic = String((data && data.portal_origen) || '').toUpperCase() === 'PAIC';
  for (let attempt = 1; attempt <= CONFIG.EMAIL_RETRY_ATTEMPTS; attempt++) {
    try {
      if (esPaic) enviarNotificacionEquipoPaic(data, files, carpetaCliente, sheetUrl);
      else enviarNotificacionEquipo(data, files, carpetaCliente, sheetUrl);
      Utilities.sleep(1000);
      if (esPaic) enviarConfirmacionPaic(data, carpetaCliente, files);
      else enviarConfirmacionCliente(data, carpetaCliente, files);
      return { success: true };
    } catch (error) {
      lastError = error;
      if (attempt < CONFIG.EMAIL_RETRY_ATTEMPTS) Utilities.sleep(CONFIG.EMAIL_RETRY_DELAY_MS);
    }
  }
  try {
    if (esPaic) enviarEmailSimpleFallbackPaic(data, carpetaCliente, sheetUrl);
    else enviarEmailSimpleFallback(data, carpetaCliente, sheetUrl);
    return { success: true, usedFallback: true };
  } catch (fallbackError) { return { success: false, error: fallbackError.toString() }; }
}

// ─────────────────────────────────────────────────────────────────────────────
// CORREOS DE REGISTRO SEADB
// Presentación de los correos que dispara el registro de un servicio.
// No alteran el flujo de registro: sólo reacomodan datos que el proceso ya
// produce. No se agregan campos al formulario ni columnas a CLIENTES_MAESTRO.
// ─────────────────────────────────────────────────────────────────────────────

// Firma de quien da seguimiento desde Atención a Clientes.
const ATENCION_NOMBRE_ = 'Jimmy';

// Paleta corporativa usada en ambos correos.
const EMAIL_COLORS_ = {
  verdeOscuro: '#123A28',
  verde:       '#1E5A3E',
  verdeClaro:  '#A9CBB8',
  verdeTenue:  '#7FB89A',
  whatsapp:    '#1FA855',
  fondo:       '#F4F6F4',
  panel:       '#F5F8F5',
  borde:       '#E6EBE4',
  bordeSuave:  '#EFF2ED',
  texto:       '#2B322B',
  textoFuerte: '#1E2620',
  textoSuave:  '#6E796E',
  etiqueta:    '#7A857A',
  ambar:       '#C79A2E',
  ambarFondo:  '#FBF7EC',
  ambarTexto:  '#8A5F0C'
};

/**
 * Escapa texto capturado por el usuario antes de inyectarlo en el HTML del
 * correo, para que un dato con < o & no rompa el maquetado.
 */
function escHtml_(value) {
  return String(value == null ? '' : value)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

/** Valor listo para mostrar; si viene vacío devuelve un guion. */
function valorOGuion_(value) {
  const v = String(value == null ? '' : value).trim();
  return v === '' ? '—' : escHtml_(v);
}

/**
 * Normaliza un teléfono al formato que exige wa.me: sólo dígitos y con lada
 * de país. Devuelve null si el número no es utilizable.
 *
 * El campo es texto libre, así que antes de quedarnos con los dígitos hay que
 * descartar la extensión: pegada al número convertiría "2221458890 ext. 12" en
 * un número internacional distinto, y el equipo escribiría a un desconocido.
 * Por la misma razón sólo se aceptan estructuras mexicanas reconocibles; ante
 * cualquier otra cosa se devuelve null y el correo se envía sin el botón.
 */
function normalizarTelefonoWhatsApp_(telefono) {
  let texto = String(telefono || '');
  texto = texto.split(/\s*(?:ext\.?|extn\.?|extensi[oó]n|conmutador|opci[oó]n|#|,|;|\/|\|)/i)[0];
  texto = texto.replace(/\s*x\s*\d+\s*$/i, '');   // "2221458890 x102"

  const digitos = texto.replace(/\D/g, '').replace(/^0+/, '');
  if (!digitos) return null;

  if (digitos.length === 10) return '52' + digitos;                          // nacional a 10 dígitos
  if (digitos.length === 12 && digitos.indexOf('52') === 0) return digitos;  // 52 + 10 dígitos
  // Forma heredada "+52 1 ..." de los móviles: el 1 dejó de usarse en 2019 y
  // se descarta para dejar el número en su forma actual, 52 + 10 dígitos.
  if (digitos.length === 13 && digitos.indexOf('521') === 0) return '52' + digitos.slice(3);
  return null;
}

/**
 * Primer nombre del contacto, sin tratamientos (Ing., Lic., C., etc.).
 * Devuelve cadena vacía si no hay un nombre utilizable.
 */
function nombreSinTratamiento_(nombreCompleto) {
  return String(nombreCompleto || '')
    .replace(/\b(ing|lic|arq|dr|dra|mtro|mtra|c|sr|sra|srita|q\.f\.b|tsu)\b\.?/gi, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

function primerNombre_(nombreCompleto) {
  const limpio = nombreSinTratamiento_(nombreCompleto);
  return limpio ? limpio.split(' ')[0] : '';
}

/**
 * Mensaje que el cliente envía a Atención a Clientes desde su correo de
 * confirmación. Va en su voz, no en la de la empresa, y se presenta con
 * su nombre y empresa para que quien reciba el mensaje sepa de inmediato
 * de qué registro se trata.
 */
function mensajeClienteWhatsApp_(data) {
  const nombre = nombreSinTratamiento_(data.nombre_solicitante) || nombreSinTratamiento_(data.responsable);
  const empresa = String(data.razon_social || '').trim();
  // La razón social suele terminar en punto ("S.A. DE C.V."); evitamos el doble punto.
  const cerrar = (frase) => /[.!?]$/.test(frase) ? frase : frase + '.';
  const presentacion = nombre
    ? cerrar(empresa ? `Hola, soy ${nombre} de ${empresa}` : `Hola, soy ${nombre}`)
    : (empresa ? cerrar(`Hola, escribo de parte de ${empresa}`) : 'Hola.');
  return [
    presentacion,
    `Acabo de registrarme en la plataforma de ${CONFIG.COMPANY_NAME} y quiero dar seguimiento a mi solicitud de servicio.`,
    'Quedo atento.'
  ].join('\n');
}

/** Mensaje base de seguimiento de Atención a Clientes, personalizado. */
function mensajeSeguimientoWhatsApp_(data) {
  const nombre = primerNombre_(data.responsable) || primerNombre_(data.nombre_solicitante);
  const saludo = nombre ? `Buen día, ${nombre}.` : 'Buen día.';
  return [
    saludo,
    `Soy ${ATENCION_NOMBRE_} de Atención a Clientes de Ejecutiva Ambiental.`,
    'Estaré dando seguimiento a su servicio.',
    'En caso de requerir información adicional para la programación, me estaré comunicando con usted.',
    'Por este medio también puede contactarme para cualquier duda o seguimiento relacionado con su servicio.',
    'Quedo pendiente.'
  ].join('\n');
}

/**
 * Datos de contacto por WhatsApp del cliente registrado.
 * Prioriza el teléfono del responsable que atiende; si no sirve, usa el de la
 * empresa. Devuelve null cuando no hay ningún teléfono utilizable, en cuyo
 * caso el correo se envía completo pero sin el botón.
 */
function contactoWhatsAppCliente_(data) {
  const candidatos = [data.telefono_responsable, data.telefono_empresa];
  for (let i = 0; i < candidatos.length; i++) {
    const numero = normalizarTelefonoWhatsApp_(candidatos[i]);
    if (numero) {
      const mensaje = mensajeSeguimientoWhatsApp_(data);
      return {
        numero: numero,
        mensaje: mensaje,
        url: `https://wa.me/${numero}?text=${encodeURIComponent(mensaje)}`,
        telefonoMostrado: String(candidatos[i]).trim(),
        origen: i === 0 ? 'responsable' : 'empresa'
      };
    }
  }
  return null;
}

/** Botón de correo compatible con Gmail, Outlook y Apple Mail. */
function botonEmail_(texto, url, estilo) {
  const fondo  = estilo === 'whatsapp' ? EMAIL_COLORS_.whatsapp : (estilo === 'primario' ? EMAIL_COLORS_.verde : '#FFFFFF');
  const color  = estilo === 'secundario' ? EMAIL_COLORS_.verde : '#FFFFFF';
  const borde  = estilo === 'secundario' ? '1px solid #C6D5CB' : `1px solid ${fondo}`;
  return `<td style="padding:0 8px 8px 0;"><a href="${url}" style="display:inline-block; background-color:${fondo}; color:${color}; border:${borde}; padding:12px 20px; border-radius:8px; font-size:14px; font-weight:600; text-decoration:none; white-space:nowrap; font-family:'Segoe UI',Roboto,Helvetica,Arial,sans-serif;">${texto}</a></td>`;
}

/** Teléfono como enlace marcable, o guion si no se capturó. */
function telefonoHTML_(telefono) {
  const valor = String(telefono || '').trim();
  if (!valor) return '—';
  return `<a href="tel:${escHtml_(valor.replace(/\s+/g, ''))}" style="color:${EMAIL_COLORS_.verde}; font-weight:600; text-decoration:none;">${escHtml_(valor)}</a>`;
}

/** Etiqueta de sección en versalitas. */
function etiquetaEmail_(texto) {
  return `<p style="margin:0 0 12px 0; font-size:11px; letter-spacing:1.3px; text-transform:uppercase; color:${EMAIL_COLORS_.etiqueta}; font-weight:600;">${texto}</p>`;
}

/** Separador horizontal entre bloques. */
function separadorEmail_() {
  return `<div style="height:1px; line-height:1px; font-size:0; background-color:${EMAIL_COLORS_.borde}; margin:26px 0;">&nbsp;</div>`;
}

/** Fila etiqueta / valor. */
function filaEmail_(etiqueta, valorHtml) {
  return `<tr><td style="padding:9px 14px 9px 0; border-bottom:1px solid ${EMAIL_COLORS_.bordeSuave}; font-size:14px; color:${EMAIL_COLORS_.textoSuave}; width:38%; vertical-align:top;">${etiqueta}</td><td style="padding:9px 0; border-bottom:1px solid ${EMAIL_COLORS_.bordeSuave}; font-size:14px; color:${EMAIL_COLORS_.textoFuerte}; font-weight:500; vertical-align:top;">${valorHtml}</td></tr>`;
}

/** Chip de estado. */
function chipEmail_(texto, tono) {
  const paleta = tono === 'aplica'
    ? { bg: '#FBF0D8', fg: '#8A5F0C' }
    : (tono === 'noAplica' ? { bg: '#E9F2EC', fg: '#2C6B47' } : { bg: '#EEF2EC', fg: '#5A665A' });
  return `<span style="display:inline-block; background-color:${paleta.bg}; color:${paleta.fg}; font-size:11px; font-weight:700; letter-spacing:0.4px; padding:6px 11px; border-radius:6px; margin:0 8px 8px 0;">${texto}</span>`;
}

/** Encabezado verde compartido por ambos correos. */
function encabezadoEmail_(opciones) {
  const metas = (opciones.metas || []).map(m =>
    `<td style="padding:0 26px 0 0; font-size:11px; letter-spacing:0.7px; text-transform:uppercase; color:${EMAIL_COLORS_.verdeTenue}; vertical-align:top;">${m.etiqueta}<br><span style="font-size:14px; color:#FFFFFF; letter-spacing:0; text-transform:none; font-weight:600;">${m.valor}</span></td>`
  ).join('');
  const bloqueMetas = metas
    ? `<table border="0" cellpadding="0" cellspacing="0" style="margin-top:18px; border-top:1px solid rgba(255,255,255,0.16); padding-top:16px; width:100%;"><tr><td style="padding-top:16px;"><table border="0" cellpadding="0" cellspacing="0"><tr>${metas}</tr></table></td></tr></table>`
    : '';
  return `<tr><td style="background-color:${EMAIL_COLORS_.verdeOscuro}; padding:26px 30px;">
    <table border="0" cellpadding="0" cellspacing="0" style="margin-bottom:18px;"><tr>
      <td style="width:26px; height:26px; background-color:#EAF3ED; color:${EMAIL_COLORS_.verdeOscuro}; border-radius:6px; text-align:center; font-size:12px; font-weight:700; font-family:'Segoe UI',Roboto,Helvetica,Arial,sans-serif;">EA</td>
      <td style="padding-left:10px; font-size:12px; letter-spacing:1.6px; text-transform:uppercase; color:${EMAIL_COLORS_.verdeClaro}; font-weight:600;">Ejecutiva Ambiental</td>
    </tr></table>
    <p style="margin:0 0 6px 0; font-size:11px; letter-spacing:1.6px; text-transform:uppercase; color:${EMAIL_COLORS_.verdeTenue}; font-weight:600;">${opciones.kicker}</p>
    <h1 style="margin:0 0 4px 0; font-size:22px; line-height:1.25; color:#FFFFFF; font-weight:600;">${opciones.titulo}</h1>
    <p style="margin:0; font-size:13px; color:${EMAIL_COLORS_.verdeClaro};">${opciones.subtitulo}</p>
    ${bloqueMetas}
  </td></tr>`;
}

/** Pie compartido. */
function pieEmail_(lineas) {
  const cuerpo = lineas.map(l => `<p style="margin:0 0 4px 0; font-size:11px; color:#8A948A; line-height:1.6;">${l}</p>`).join('');
  return `<tr><td style="background-color:${EMAIL_COLORS_.panel}; border-top:1px solid ${EMAIL_COLORS_.borde}; padding:20px 30px; text-align:center;">${cuerpo}</td></tr>`;
}

/** Envoltura completa del correo (fondo, ancho fijo, tipografía). */
function envolturaEmail_(preheader, contenidoFilas) {
  return `<!DOCTYPE html><html><body style="margin:0; padding:0; background-color:${EMAIL_COLORS_.fondo}; font-family:'Segoe UI',Roboto,Helvetica,Arial,sans-serif; color:${EMAIL_COLORS_.texto};">
<div style="display:none; max-height:0; overflow:hidden; opacity:0; color:transparent; font-size:1px; line-height:1px;">${preheader}</div>
<table width="100%" border="0" cellpadding="0" cellspacing="0" style="background-color:${EMAIL_COLORS_.fondo}; padding:20px;"><tr><td align="center">
<table width="600" border="0" cellpadding="0" cellspacing="0" style="max-width:600px; background-color:#FFFFFF; border:1px solid #E2E7E0; border-radius:10px; overflow:hidden;">
${contenidoFilas}
</table></td></tr></table></body></html>`;
}

function valorSiNoPaic_(value) {
  return String(value || '').toLowerCase() === 'si' ? 'SÍ' : 'NO';
}

function enviarNotificacionEquipoPaic(data, files, carpetaCliente, sheetUrl) {
  const timestamp = Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'dd/MM/yyyy HH:mm');
  const docs = (files || []).map(f => `• ${f.label || f.name || 'Documento'}`).join('\n') || '• Sin archivos adjuntos';
  const subject = `Registro PAIC · ${data.razon_social || 'Cliente'} — ${data.sucursal || 'Sucursal'}`;
  const plain = [
    'REGISTRO DE CLIENTE / SUCURSAL VÍA PAIC','',
    `Asesor / intermediario: ${data.nombre_solicitante || '-'}`,
    `Consultoría / despacho: ${data.asesor_consultor || '-'}`,
    `Correo de acuse del asesor: ${data.correo_acuse || '-'}`,'',
    `Cliente final: ${data.razon_social || '-'}`,
    `Sucursal: ${data.sucursal || '-'}`,
    `RFC: ${data.rfc || '-'}`,
    `Responsable en sitio: ${data.responsable || '-'}`,
    `Correo del cliente para informes: ${data.correo_informe || '-'}`,'',
    `Indicación NOM-020 en este registro: ${valorSiNoPaic_(data.aplica_nom020)}`,
    `Servicio de medición registrado: ${data.estudio_laboratorio || 'No aplica'}`,'',
    'Documentación recibida:',docs,'',
    `Carpeta Drive: ${carpetaCliente.getUrl()}`,
    `Perfil de datos: ${sheetUrl}`,'',
    'Este mensaje confirma el registro o la actualización de un cliente/sucursal vía asesor. No significa que exista una OT; las órdenes de trabajo se generan por separado en SEAOT.'
  ].join('\n');
  const html = envolturaEmail_(
    `Registro PAIC · ${escHtml_(data.razon_social || '')} · ${escHtml_(data.sucursal || '')}`,
    encabezadoEmail_({ kicker:'Registro vía PAIC', titulo:escHtml_(data.razon_social || 'Cliente final'), subtitulo:`Sucursal: ${valorOGuion_(data.sucursal)}`, metas:[{etiqueta:'Recibido',valor:timestamp},{etiqueta:'RFC',valor:valorOGuion_(data.rfc)}] }) +
    `<tr><td style="padding:26px 30px;">
      ${etiquetaEmail_('Asesor / intermediario')}
      <table width="100%" border="0" cellpadding="0" cellspacing="0">${filaEmail_('Nombre',valorOGuion_(data.nombre_solicitante))}${filaEmail_('Consultoría / despacho',valorOGuion_(data.asesor_consultor))}${filaEmail_('Correo de acuse',valorOGuion_(data.correo_acuse))}</table>
      ${separadorEmail_()}${etiquetaEmail_('Cliente final')}
      <table width="100%" border="0" cellpadding="0" cellspacing="0">${filaEmail_('Sucursal',valorOGuion_(data.sucursal))}${filaEmail_('RFC',valorOGuion_(data.rfc))}${filaEmail_('Responsable en sitio',valorOGuion_(data.responsable))}${filaEmail_('Correo para informes',valorOGuion_(data.correo_informe))}</table>
      ${separadorEmail_()}${etiquetaEmail_('Indicaciones del registro')}
      <p style="font-size:14px;line-height:1.7;margin:0;">NOM-020: <strong>${valorSiNoPaic_(data.aplica_nom020)}</strong><br>Servicio de medición: <strong>${escHtml_(data.estudio_laboratorio || 'No aplica')}</strong></p>
      ${separadorEmail_()}<table border="0" cellpadding="0" cellspacing="0"><tr>${botonEmail_('Ver carpeta en Drive',carpetaCliente.getUrl(),'secundario')}${botonEmail_('Ver perfil de datos',sheetUrl,'secundario')}</tr></table>
      <p style="margin:18px 0 0;font-size:12px;color:${EMAIL_COLORS_.textoSuave};">Registro vía PAIC. No implica la creación de una orden de trabajo; SEAOT gestiona las OT por separado.</p>
    </td></tr>` + pieEmail_([`<strong style="color:#5A665A;">${CONFIG.COMPANY_NAME}</strong> · Registro PAIC`,'Mensaje automático para seguimiento interno.'])
  );
  enviarNotificacion_(destinatariosConCalidad_(), subject, plain, { htmlBody:html });
}

function enviarConfirmacionPaic(data, carpetaCliente, files) {
  const emailAsesor = String(data.correo_acuse || '').trim();
  if (!emailAsesor) return;
  const timestamp = Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'dd/MM/yyyy HH:mm');
  const docsCount = (files || []).length;
  const plain = [
    'Recibimos los datos del cliente.','',
    `Cliente final: ${data.razon_social || '-'}`,`Sucursal: ${data.sucursal || '-'}`,`RFC: ${data.rfc || '-'}`,
    `Fecha de recepción: ${timestamp}`,`Documentos recibidos: ${docsCount}`,
    `Indicación NOM-020: ${valorSiNoPaic_(data.aplica_nom020)}`,'',
    'Este acuse confirma la recepción de los datos y la documentación enviados a través de PAIC. No confirma ni genera una orden de trabajo; las OT se gestionan por separado con Ejecutiva Ambiental.','',
    `Atención a Clientes: ${CONFIG.SUPPORT_EMAIL} · ${CONFIG.SUPPORT_PHONE}`
  ].join('\n');
  const html = envolturaEmail_(
    `Recibimos su registro PAIC · ${escHtml_(data.razon_social || '')}`,
    encabezadoEmail_({ kicker:'Acuse PAIC', titulo:'Registro recibido', subtitulo:'Recibimos los datos del cliente final y de la sucursal.', metas:[{etiqueta:'Fecha de recepción',valor:timestamp}] }) +
    `<tr><td style="padding:26px 30px;"><p style="margin:0 0 18px;font-size:15px;line-height:1.7;color:${EMAIL_COLORS_.texto};">Este mensaje confirma la recepción del registro realizado por usted como asesor/intermediario.</p><table width="100%" border="0" cellpadding="0" cellspacing="0">${filaEmail_('Cliente final',valorOGuion_(data.razon_social))}${filaEmail_('Sucursal',valorOGuion_(data.sucursal))}${filaEmail_('RFC',valorOGuion_(data.rfc))}${filaEmail_('Documentos recibidos',String(docsCount))}${filaEmail_('Indicación NOM-020',valorSiNoPaic_(data.aplica_nom020))}</table>${separadorEmail_()}<div style="background-color:${EMAIL_COLORS_.panel};border:1px solid ${EMAIL_COLORS_.borde};border-radius:8px;padding:16px;font-size:13px;line-height:1.6;color:${EMAIL_COLORS_.textoSuave};">El registro PAIC no genera una orden de trabajo. Las OT se gestionan posteriormente y por separado con Ejecutiva Ambiental.</div></td></tr>` +
    pieEmail_([`<strong style="color:#5A665A;">${CONFIG.COMPANY_NAME}</strong> · Portal de Asesores, Intermediarios y Consultorías`,`Para aclaraciones: ${escHtml_(CONFIG.SUPPORT_EMAIL)}`])
  );
  enviarNotificacion_(emailAsesor, `Registro PAIC recibido · ${data.razon_social || 'Cliente'} — ${data.sucursal || 'Sucursal'}`, plain, { htmlBody:html });
}

function enviarEmailSimpleFallbackPaic(data, carpetaCliente, sheetUrl) {
  const subject=`Registro PAIC · ${data.razon_social || 'Cliente'} — ${data.sucursal || 'Sucursal'}`;
  const body=`Registro de cliente/sucursal vía PAIC.\nCliente: ${data.razon_social || '-'}\nSucursal: ${data.sucursal || '-'}\nRFC: ${data.rfc || '-'}\nAsesor: ${data.nombre_solicitante || '-'}\nCorreo asesor: ${data.correo_acuse || '-'}\nCarpeta: ${carpetaCliente.getUrl()}\nPerfil: ${sheetUrl}\n\nNo implica creación de OT.`;
  enviarNotificacion_(destinatariosConCalidad_(),subject,body,{});
  const asesor=String(data.correo_acuse || '').trim();
  if (asesor) enviarNotificacion_(asesor,`Registro PAIC recibido · ${data.razon_social || 'Cliente'}`,`Recibimos el registro del cliente ${data.razon_social || '-'} / ${data.sucursal || '-'}. Este acuse no genera una OT; la OT se gestiona por separado.`,{});
}

function enviarNotificacionEquipo(data, files, carpetaCliente, sheetUrl) {
  const timestamp = Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'dd/MM/yyyy HH:mm');
  const contacto = contactoWhatsAppCliente_(data);

  // ── Acciones ──────────────────────────────────────────────────────────────
  // El botón de WhatsApp sólo se imprime si hay un teléfono utilizable.
  let botonesHTML = '';
  if (contacto) botonesHTML += botonEmail_('Contactar por WhatsApp', contacto.url, 'whatsapp');
  botonesHTML += botonEmail_('Ver carpeta en Drive', carpetaCliente.getUrl(), 'secundario');
  botonesHTML += botonEmail_('Ver perfil de datos', sheetUrl, 'secundario');

  const mensajeHTML = contacto
    ? `<div style="margin-top:16px; background-color:${EMAIL_COLORS_.panel}; border:1px solid ${EMAIL_COLORS_.borde}; border-left:3px solid ${EMAIL_COLORS_.whatsapp}; border-radius:0 8px 8px 0; padding:16px;">
        ${etiquetaEmail_('Mensaje de seguimiento · seleccione y copie')}
        <p style="margin:0 0 10px 0; font-size:12px; color:${EMAIL_COLORS_.textoSuave};">El botón abre WhatsApp con el teléfono ${contacto.origen === 'empresa' ? 'de la empresa' : 'del responsable'}: ${escHtml_(contacto.telefonoMostrado)}</p>
        <div style="font-size:13px; line-height:1.65; color:#3A453B; white-space:pre-line;">${escHtml_(contacto.mensaje)}</div>
      </div>`
    : `<p style="margin:12px 0 0 0; font-size:13px; color:${EMAIL_COLORS_.textoSuave};">No se capturó un teléfono utilizable para WhatsApp. El contacto deberá realizarse por correo.</p>`;

  // ── Servicios ─────────────────────────────────────────────────────────────
  const chipNom  = data.aplica_nom020 === 'si'
    ? chipEmail_('NOM-020-STPS · SÍ APLICA', 'aplica')
    : chipEmail_('NOM-020-STPS · NO APLICA', 'noAplica');
  const chipPipc = data.requiere_pipc === 'si'
    ? chipEmail_('PIPC · SÍ REQUIERE', 'aplica')
    : chipEmail_('PIPC · NO REQUIERE', 'noAplica');

  // ── Documentación ─────────────────────────────────────────────────────────
  let filasArchivos = '';
  if (files.length > 0) {
    files.forEach(f => {
      filasArchivos += `<tr><td style="padding:10px 0; border-bottom:1px solid ${EMAIL_COLORS_.bordeSuave}; font-size:13px;"><a href="${f.url}" style="color:${EMAIL_COLORS_.verde}; font-weight:600; text-decoration:none;">${escHtml_(f.label)}</a></td><td style="padding:10px 0; border-bottom:1px solid ${EMAIL_COLORS_.bordeSuave}; text-align:right; color:#8A948A; font-size:12px; white-space:nowrap;">${formatFileSize(f.size)}</td></tr>`;
    });
  } else {
    filasArchivos = `<tr><td colspan="2" style="padding:10px 0; color:#8A948A; font-style:italic; font-size:13px;">No se adjuntaron archivos</td></tr>`;
  }

  // ── NOM-020: sólo si aplica ───────────────────────────────────────────────
  const bloqueNom020 = data.aplica_nom020 === 'si'
    ? separadorEmail_() + etiquetaEmail_('NOM-020-STPS') +
      `<table width="100%" border="0" cellpadding="0" cellspacing="0">
        ${filaEmail_('Jefe de mantenimiento', valorOGuion_(data.jefe_mantenimiento))}
        ${filaEmail_('Testigo 1', valorOGuion_(data.testigo1))}
        ${filaEmail_('Testigo 2', valorOGuion_(data.testigo2))}
      </table>`
    : '';

  const cuerpo = `<tr><td style="padding:26px 30px;">
    ${etiquetaEmail_('Acciones')}
    <table border="0" cellpadding="0" cellspacing="0"><tr>${botonesHTML}</tr></table>
    ${mensajeHTML}

    ${separadorEmail_()}
    ${etiquetaEmail_('Servicios solicitados')}
    <div>${chipNom}${chipPipc}</div>

    ${separadorEmail_()}
    ${etiquetaEmail_('Contacto')}
    <table width="100%" border="0" cellpadding="0" cellspacing="0">
      ${filaEmail_('Solicitante', valorOGuion_(data.nombre_solicitante))}
      ${filaEmail_('Responsable en sitio', valorOGuion_(data.responsable))}
      ${filaEmail_('Teléfono de contacto', telefonoHTML_(data.telefono_responsable))}
      ${filaEmail_('Teléfono de empresa', telefonoHTML_(data.telefono_empresa))}
      ${filaEmail_('Correo para informe', data.correo_informe ? `<a href="mailto:${escHtml_(data.correo_informe)}" style="color:${EMAIL_COLORS_.verde}; font-weight:600; text-decoration:none;">${escHtml_(data.correo_informe)}</a>` : '—')}
    </table>

    ${separadorEmail_()}
    ${etiquetaEmail_('Empresa')}
    <table width="100%" border="0" cellpadding="0" cellspacing="0">
      ${filaEmail_('RFC', valorOGuion_(data.rfc))}
      ${filaEmail_('Giro', valorOGuion_(data.giro))}
      ${filaEmail_('Dirección de evaluación', valorOGuion_(data.direccion_evaluacion))}
      ${filaEmail_('Registro patronal', valorOGuion_(data.registro_patronal))}
    </table>
    ${bloqueNom020}

    ${separadorEmail_()}
    <div style="background-color:${EMAIL_COLORS_.ambarFondo}; border-left:3px solid ${EMAIL_COLORS_.ambar}; padding:14px 16px; border-radius:0 6px 6px 0;">
      <p style="margin:0 0 6px 0; font-size:11px; letter-spacing:1.3px; text-transform:uppercase; color:${EMAIL_COLORS_.ambarTexto}; font-weight:600;">Fechas preferidas para evaluación</p>
      <p style="margin:0; font-size:14px; color:#463A20; line-height:1.55;">${valorOGuion_(data.fechas_preferidas) === '—' ? 'No especificadas' : escHtml_(data.fechas_preferidas)}</p>
    </div>

    ${separadorEmail_()}
    ${etiquetaEmail_(`Documentación adjunta · ${files.length}`)}
    <table width="100%" border="0" cellpadding="0" cellspacing="0">${filasArchivos}</table>
  </td></tr>`;

  const htmlBody = envolturaEmail_(
    `${escHtml_(data.razon_social || 'Cliente nuevo')} · ${escHtml_(data.sucursal || 'Matriz')} · recibido ${timestamp}`,
    encabezadoEmail_({
      kicker: 'Registro SEADB',
      titulo: escHtml_(data.razon_social || 'Cliente nuevo'),
      subtitulo: `Sucursal: ${valorOGuion_(data.sucursal)}`,
      metas: [
        { etiqueta: 'Recibido',   valor: timestamp },
        { etiqueta: 'RFC',        valor: valorOGuion_(data.rfc) },
        { etiqueta: 'Documentos', valor: `${files.length} ${files.length === 1 ? 'archivo' : 'archivos'}` }
      ]
    }) + cuerpo + pieEmail_([
      `<strong style="color:#5A665A;">${CONFIG.COMPANY_NAME}</strong> · Registro automático SEADB`,
      'Mensaje generado por el sistema. No responder a este correo.'
    ])
  );

  enviarNotificacion_(
    destinatariosConCalidad_(),
    `Nuevo registro · ${data.razon_social} — ${data.sucursal}`,
    textoPlanoEquipo_(data, files, carpetaCliente, sheetUrl, contacto),
    { htmlBody: htmlBody }
  );
}

/** Versión en texto plano del correo interno, para clientes sin HTML. */
function textoPlanoEquipo_(data, files, carpetaCliente, sheetUrl, contacto) {
  const lineas = [
    `NUEVO REGISTRO SEADB`,
    `Cliente: ${data.razon_social || '-'}`,
    `Sucursal: ${data.sucursal || '-'}`,
    `RFC: ${data.rfc || '-'}`,
    `Solicitante: ${data.nombre_solicitante || '-'}`,
    `Responsable en sitio: ${data.responsable || '-'}`,
    `Correo: ${data.correo_informe || '-'}`,
    `Documentos adjuntos: ${files.length}`,
    ``,
    `Carpeta Drive: ${carpetaCliente.getUrl()}`,
    `Perfil de datos: ${sheetUrl}`
  ];
  if (contacto) {
    lineas.push(``, `Contactar por WhatsApp: ${contacto.url}`, ``, contacto.mensaje);
  }
  return lineas.join('\n');
}

function enviarConfirmacionCliente(data, carpetaCliente, files) {
  const emailCliente = data.correo_informe;
  if (!emailCliente || emailCliente.trim() === '') return;

  const timestamp = Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'dd/MM/yyyy HH:mm');
  const nombre = primerNombre_(data.nombre_solicitante) || primerNombre_(data.responsable);
  const saludo = nombre ? `Estimado(a) <strong>${escHtml_(data.nombre_solicitante || data.responsable)}</strong>,` : 'Estimado(a) cliente,';
  const soporteWhatsApp = normalizarTelefonoWhatsApp_(CONFIG.SUPPORT_WHATSAPP);
  const mensajeCliente = mensajeClienteWhatsApp_(data);

  const pasos = [
    { titulo: 'Revisión de su información', detalle: 'Nuestro equipo técnico valida los datos y la documentación que envió.' },
    { titulo: 'Contacto en las próximas 24 horas', detalle: 'Atención a Clientes se comunicará con usted para confirmar los detalles del servicio.' },
    { titulo: 'Programación de la evaluación', detalle: 'Acordamos la fecha de visita considerando su disponibilidad.' }
  ];
  const pasosHTML = pasos.map((p, i) =>
    `<tr>
      <td style="padding:14px 14px 14px 0; border-bottom:1px solid ${EMAIL_COLORS_.bordeSuave}; vertical-align:top; width:24px;">
        <div style="width:24px; height:24px; line-height:24px; border-radius:12px; background-color:#E9F2EC; color:${EMAIL_COLORS_.verde}; font-size:12px; font-weight:700; text-align:center;">${i + 1}</div>
      </td>
      <td style="padding:14px 0; border-bottom:1px solid ${EMAIL_COLORS_.bordeSuave}; vertical-align:top;">
        <strong style="display:block; color:${EMAIL_COLORS_.textoFuerte}; font-size:14px; margin-bottom:2px;">${p.titulo}</strong>
        <span style="color:${EMAIL_COLORS_.textoSuave}; font-size:13px; line-height:1.5;">${p.detalle}</span>
      </td>
    </tr>`
  ).join('');

  const chipsServicios =
    (data.aplica_nom020 === 'si' ? chipEmail_('NOM-020-STPS', 'aplica') : '') +
    (data.requiere_pipc === 'si' ? chipEmail_('Programa Interno de Protección Civil', 'aplica') : '');

  // Las fechas son texto libre: van en una fila completa, nunca recortadas.
  const filaFechas = data.fechas_preferidas
    ? filaEmail_('Fechas solicitadas', escHtml_(data.fechas_preferidas))
    : '';
  const filaDocumentos = files && files.length > 0
    ? filaEmail_('Documentos recibidos', `${files.length} ${files.length === 1 ? 'archivo' : 'archivos'}`)
    : '';

  const botonSoporte = soporteWhatsApp
    ? `<table border="0" cellpadding="0" cellspacing="0" style="margin-top:14px;"><tr>${botonEmail_('Escribirnos por WhatsApp', `https://wa.me/${soporteWhatsApp}?text=${encodeURIComponent(mensajeCliente)}`, 'whatsapp')}</tr></table>`
    : '';

  const cuerpo = `<tr><td style="padding:26px 30px;">
    <p style="margin:0 0 16px 0; font-size:15px; line-height:1.7; color:${EMAIL_COLORS_.texto};">${saludo}</p>
    <p style="margin:0 0 16px 0; font-size:15px; line-height:1.7; color:${EMAIL_COLORS_.texto};">Gracias por enviar su perfil de datos. A continuación encontrará el resumen de lo que registramos y los siguientes pasos del proceso.</p>

    ${separadorEmail_()}
    ${etiquetaEmail_('Datos registrados')}
    <table width="100%" border="0" cellpadding="0" cellspacing="0">
      ${filaEmail_('Empresa', valorOGuion_(data.razon_social))}
      ${filaEmail_('Sucursal', valorOGuion_(data.sucursal))}
      ${filaEmail_('RFC', valorOGuion_(data.rfc))}
      ${filaDocumentos}
      ${filaFechas}
    </table>

    ${chipsServicios ? separadorEmail_() + etiquetaEmail_('Servicios solicitados') + `<div>${chipsServicios}</div>` : ''}

    ${separadorEmail_()}
    ${etiquetaEmail_('Qué sigue')}
    <table width="100%" border="0" cellpadding="0" cellspacing="0">${pasosHTML}</table>

    ${separadorEmail_()}
    <div style="background-color:${EMAIL_COLORS_.panel}; border:1px solid ${EMAIL_COLORS_.borde}; border-radius:8px; padding:18px;">
      ${etiquetaEmail_('¿Necesita corregir algo o tiene dudas?')}
      <table width="100%" border="0" cellpadding="0" cellspacing="0">
        ${filaEmail_('Teléfono', telefonoHTML_(CONFIG.SUPPORT_PHONE))}
        ${soporteWhatsApp ? filaEmail_('WhatsApp', telefonoHTML_(CONFIG.SUPPORT_WHATSAPP)) : ''}
        ${filaEmail_('Correo', `<a href="mailto:${escHtml_(CONFIG.SUPPORT_EMAIL)}" style="color:${EMAIL_COLORS_.verde}; font-weight:600; text-decoration:none;">${escHtml_(CONFIG.SUPPORT_EMAIL)}</a>`)}
      </table>
      ${botonSoporte}
    </div>

    <p style="margin:24px 0 16px 0; font-size:15px; line-height:1.7; color:${EMAIL_COLORS_.texto};">Agradecemos su confianza.</p>
    <p style="margin:0; font-size:14px; line-height:1.6; color:${EMAIL_COLORS_.textoSuave};">Atentamente,<br><strong style="color:${EMAIL_COLORS_.verde};">Equipo de ${CONFIG.COMPANY_NAME}</strong></p>
  </td></tr>`;

  const htmlCliente = envolturaEmail_(
    `Recibimos su perfil de datos · ${escHtml_(data.razon_social || '')} ${escHtml_(data.sucursal || '')}`,
    encabezadoEmail_({
      kicker: 'Acuse de recepción',
      titulo: 'Recibimos su información',
      subtitulo: 'Su perfil de datos quedó registrado correctamente.',
      metas: [{ etiqueta: 'Fecha de recepción', valor: timestamp }]
    }) + cuerpo + pieEmail_([
      `<strong style="color:#5A665A;">${CONFIG.COMPANY_NAME}</strong> · Seguridad, higiene y medio ambiente`,
      `Mensaje automático generado por SEADB. Para cualquier aclaración, escriba a ${escHtml_(CONFIG.SUPPORT_EMAIL)}`
    ])
  );

  const textoPlano = [
    'Recibimos su información.',
    '',
    `Empresa: ${data.razon_social || '-'}`,
    `Sucursal: ${data.sucursal || '-'}`,
    `RFC: ${data.rfc || '-'}`,
    `Fecha de recepción: ${timestamp}`,
    '',
    'Qué sigue:',
    '1. Revisión de su información.',
    '2. Contacto en las próximas 24 horas.',
    '3. Programación de la evaluación.',
    '',
    `Atención a Clientes — teléfono: ${CONFIG.SUPPORT_PHONE} · WhatsApp: ${CONFIG.SUPPORT_WHATSAPP} · ${CONFIG.SUPPORT_EMAIL}`
  ].join('\n');

  enviarNotificacion_(emailCliente, `Recibimos su información · ${CONFIG.COMPANY_NAME}`, textoPlano, { htmlBody: htmlCliente });
}

function enviarEmailSimpleFallback(data, carpetaCliente, sheetUrl) {
  const subject = `NUEVO REGISTRO: ${data.razon_social} - ${data.sucursal}`;
  const contacto = contactoWhatsAppCliente_(data);
  let body = `NUEVO PERFIL DE DATOS RECIBIDO\nCliente: ${data.razon_social}\nSucursal: ${data.sucursal}\nRFC: ${data.rfc}\nCarpeta Drive: ${carpetaCliente.getUrl()}`;
  if (contacto) body += `\n\nContactar por WhatsApp: ${contacto.url}\n\n${contacto.mensaje}`;
  enviarNotificacion_(destinatariosConCalidad_(), subject, body, {});
}
/**
 * Envía ambos correos con datos ficticios a un solo destinatario, para
 * revisarlos en la bandeja real antes de liberarlos al equipo.
 * Uso desde el editor de Apps Script:
 *   probarCorreosRegistro('correo@ejecutivambiental.com')
 * No escribe en Drive ni en las hojas de cálculo.
 */
function probarCorreosRegistro(destinatario) {
  const correo = destinatario || Session.getActiveUser().getEmail();
  const dataPrueba = {
    razon_social: 'EMPRESA DE PRUEBA, S.A. DE C.V.',
    sucursal: 'Planta Puebla',
    rfc: 'EPR980412K42',
    nombre_solicitante: 'Ing. Ricardo Palma Estrada',
    responsable: 'Ing. Ricardo Palma Estrada',
    telefono_responsable: '222 145 8890',
    telefono_empresa: '222 231 4400',
    correo_informe: correo,
    giro: 'Manufactura metalmecánica',
    direccion_evaluacion: 'Av. Industrial 220, Parque Industrial Puebla 2000, Puebla, Pue.',
    registro_patronal: 'C1234567890',
    aplica_nom020: 'si',
    requiere_pipc: 'no',
    jefe_mantenimiento: 'Ing. Óscar Villanueva',
    testigo1: 'Marisol Cruz — Coordinadora SST',
    testigo2: 'Jorge Medina — Supervisor de planta',
    fechas_preferidas: 'Segunda quincena de septiembre, preferentemente martes o jueves por la mañana.'
  };
  const filesPrueba = [
    { label: 'Constancia de situación fiscal.pdf', url: 'https://drive.google.com/', size: 421888 },
    { label: 'Layout de planta.pdf', url: 'https://drive.google.com/', size: 1887436 }
  ];
  const carpetaFalsa = { getUrl: function () { return 'https://drive.google.com/'; } };
  const sheetUrlFalso = 'https://docs.google.com/spreadsheets/';

  // Ambos correos se redirigen al destinatario de prueba.
  const destinosReales = CONFIG.EMAIL_TO.slice();
  const calidadReal = CONFIG.EMAIL_CALIDAD.slice();
  CONFIG.EMAIL_TO = [correo];
  CONFIG.EMAIL_CALIDAD = [];
  try {
    enviarNotificacionEquipo(dataPrueba, filesPrueba, carpetaFalsa, sheetUrlFalso);
    Utilities.sleep(1000);
    enviarConfirmacionCliente(dataPrueba, carpetaFalsa, filesPrueba);
    // Variante sin teléfono: verifica que el correo se envía sin botón de WhatsApp.
    Utilities.sleep(1000);
    const sinTelefono = Object.assign({}, dataPrueba, {
      razon_social: 'EMPRESA DE PRUEBA (SIN TELÉFONO)',
      telefono_responsable: '',
      telefono_empresa: ''
    });
    enviarNotificacionEquipo(sinTelefono, [], carpetaFalsa, sheetUrlFalso);
  } finally {
    CONFIG.EMAIL_TO = destinosReales;
    CONFIG.EMAIL_CALIDAD = calidadReal;
  }
  Logger.log('Correos de prueba enviados a ' + correo);
}

function enviarEmailEmergencia(error, logEntries) {
  enviarNotificacion_(CONFIG.EMAIL_TO[0], 'ERROR CRÍTICO - Sistema v2', `Error: ${error.toString()}\n\nLOGS:\n${logEntries.join('\n')}`, {});
}

// ── Correos automáticos desde notificaciones@ ────────────────────────────
// Equipo interno + calidad@, sin repetidos (registros nuevos y OT canceladas
// o reprogramadas).
function destinatariosConCalidad_() {
  const vistos = {};
  return CONFIG.EMAIL_TO.concat(CONFIG.EMAIL_CALIDAD || [])
    .filter(c => { const k = String(c).toLowerCase(); if (!c || vistos[k]) return false; vistos[k] = true; return true; })
    .join(',');
}

// '' si el alias no está dado de alta en "Enviar como"; se consulta una vez
// por ejecución.
let remitenteNotificacionesCache_ = null;
function remitenteNotificaciones_() {
  if (remitenteNotificacionesCache_ !== null) return remitenteNotificacionesCache_;
  const remitente = CONFIG.NOTIFICACIONES.REMITENTE;
  let ok = false;
  try {
    const r = remitente.toLowerCase();
    ok = String(Session.getEffectiveUser().getEmail() || '').toLowerCase() === r ||
      GmailApp.getAliases().map(a => String(a).toLowerCase()).indexOf(r) !== -1;
  } catch (e) {
    Logger.log('remitenteNotificaciones_: no se pudo revisar "Enviar como": ' + e.message);
  }
  if (!ok) Logger.log('Aviso: ' + remitente + ' no está en "Enviar como"; los correos salen de la cuenta dueña del script.');
  remitenteNotificacionesCache_ = ok ? remitente : '';
  return remitenteNotificacionesCache_;
}

/**
 * Envía un correo automático desde notificaciones@ con respuesta al equipo.
 * Si Gmail lo rechaza con ese remitente o con la respuesta múltiple, se envía
 * como antes (cuenta dueña del script, sin replyTo) para no perder el aviso.
 */
function enviarNotificacion_(para, asunto, cuerpo, opciones) {
  const base = Object.assign({}, opciones || {}, { name: CONFIG.NOTIFICACIONES.NOMBRE });
  const completo = Object.assign({}, base, { replyTo: CONFIG.NOTIFICACIONES.REPLY_TO.join(',') });
  const from = remitenteNotificaciones_();
  if (from) completo.from = from;
  try {
    GmailApp.sendEmail(para, asunto, cuerpo, completo);
  } catch (e) {
    Logger.log('enviarNotificacion_: falló con ' + (from || 'la cuenta dueña') + ' (' + e.message + '); se reenvía como antes.');
    GmailApp.sendEmail(para, asunto, cuerpo, base);
  }
}
function formatFileSize(bytes) {
  if (!bytes || bytes === 0) return '0 B';
  const k = 1024; const sizes = ['B', 'KB', 'MB', 'GB']; const i = Math.floor(Math.log(bytes) / Math.log(k));
  return parseFloat((bytes / Math.pow(k, i)).toFixed(2)) + ' ' + sizes[i];
}
var LEGAL_SUFFIX_REGEX_ = / S\.A\. DE C\.V\.| SA DE CV| S\.A\.| S\.C\./gi;
function cleanCompanyName(name) { return sanitizeFileName((name || 'Cliente').replace(LEGAL_SUFFIX_REGEX_, '').trim()); }
// Nombre de sucursal para comparar carpetas y filas: sin espacios al inicio ni
// al final (filas y carpetas históricas los tienen), saneado y en minúsculas.
// Se recorta también después de sanear: el truncado a 50 caracteres puede
// dejar un espacio final, y la comparación debe ser idempotente.
function sucursalComparable_(s) { return sanitizeFileName(String(s == null ? '' : s).trim() || 'Matriz').trim().toLowerCase(); }

// Subcarpeta de sucursal dentro del padre del cliente. Primero por nombre
// exacto; si no, con la misma comparación tolerante que el resolver, para
// reutilizar carpetas históricas (p. ej. con espacio final) en lugar de crear
// otra y mover el Link Drive del maestro a una carpeta vacía.
// ¿Dos nombres de sucursal (fila del maestro, carpeta o dato recibido) son la
// misma sucursal? Acepta la comparación anterior (sanear y minúsculas) O la
// nueva (además ignora espacios al inicio y al final). Así ningún caso que
// antes coincidía deja de hacerlo, también con nombres de más de 50
// caracteres que sanitizeFileName() trunca.
function mismaSucursal_(a, b) {
  const anterior = v => sanitizeFileName(v || 'Matriz').toLowerCase();
  return sucursalComparable_(a) === sucursalComparable_(b) || anterior(a) === anterior(b);
}

function buscarSubcarpetaSucursal_(parentFolder, sucursal) {
  const exacta = parentFolder.getFoldersByName(sanitizeFileName(sucursal || 'Matriz'));
  if (exacta.hasNext()) return exacta.next();
  const subcarpetas = parentFolder.getFolders();
  while (subcarpetas.hasNext()) {
    const f = subcarpetas.next();
    if (mismaSucursal_(f.getName(), sucursal)) return f;
  }
  return null;
}
function sanitizeFileName(name) { return String(name || 'Sin_nombre').replace(/[^a-z0-9áéíóúñü ]/gi, '_').substring(0, 50); }
function guardarLogEnDrive(carpetaCliente, logEntries, data) {
  try { const blob = Utilities.newBlob(logEntries.join('\n'), 'text/plain', `LOG_${Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'yyyyMMdd_HHmmss')}.txt`); carpetaCliente.createFile(blob); } catch (e) {}
}
function output_(obj) { return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON); }

// ── registrarAuditoria_ ──────────────────────────────────────────────────
/**
 * Registra cada mutación de datos en la hoja AUDITORIA del Spreadsheet.
 * Si la hoja no existe, la crea con encabezados automáticamente.
 *
 * @param {string} usuario       Email del operador que realizó el cambio
 * @param {string} accion        Identificador de la operación (ej: 'UPDATE_ESTATUS_EXTERNO')
 * @param {string} ot            Folio de la OT afectada
 * @param {string} campo         Nombre del campo modificado
 * @param {string} valorAnterior Valor antes del cambio
 * @param {string} valorNuevo    Valor después del cambio
 */
function registrarAuditoria_(usuario, accion, ot, campo, valorAnterior, valorNuevo) {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
    let sheet = ss.getSheetByName(CONFIG.SHEET_AUDITORIA);
    if (!sheet) {
      sheet = ss.insertSheet(CONFIG.SHEET_AUDITORIA);
      const headers = ['Timestamp', 'Usuario', 'Accion', 'OT', 'Campo', 'Valor_Anterior', 'Valor_Nuevo'];
      sheet.appendRow(headers);
      sheet.getRange(1, 1, 1, headers.length)
           .setFontWeight('bold').setBackground('#1a73e8').setFontColor('#ffffff');
      sheet.setFrozenRows(1);
      sheet.setColumnWidth(1, 180); sheet.setColumnWidth(2, 220);
      Logger.log('Hoja AUDITORIA creada automáticamente.');
    }
    // Los valores pueden venir de portales públicos (p. ej. un cambio propuesto
    // rechazado): se escriben como texto literal para no evaluarlos como fórmula.
    sheet.appendRow([
      new Date(), usuario || 'desconocido', accion, ot, campo,
      valorAnterior !== undefined ? String(valorAnterior) : '',
      valorNuevo    !== undefined ? String(valorNuevo)    : ''
    ].map(textoSeguroSheet_));
  } catch (e) {
    Logger.log('registrarAuditoria_ error: ' + e.message);
  }
}

// ── validarRFC_ ───────────────────────────────────────────────────────────
/**
 * Valida el formato de un RFC mexicano (personas morales 12 chars, físicas 13).
 * Acepta la cadena especial 'SIN_RFC' para casos donde no aplica.
 */
function validarRFC_(rfc) {
  if (rfc === 'SIN_RFC') return true;
  return /^[A-ZÑ&]{3,4}\d{6}[A-Z0-9]{3}$/.test(rfc);
}

// ── validarArchivo_ ───────────────────────────────────────────────────────
/**
 * Valida tamaño (desde longitud base64) y tipo MIME de un archivo.
 * Tamaño máximo: 50 MB. Solo tipos de negocio permitidos.
 */
function normalizedMimeType_(mimeType, fileName) {
  const mime = String(mimeType || '').toLowerCase().trim();
  const ext = String(fileName || '').toLowerCase().split('.').pop();
  if (mime && mime !== 'application/octet-stream') return mime;
  const byExtension = {
    pdf: 'application/pdf',
    jpg: 'image/jpeg',
    jpeg: 'image/jpeg',
    png: 'image/png',
    gif: 'image/gif',
    webp: 'image/webp',
    xls: 'application/vnd.ms-excel',
    xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    doc: 'application/msword',
    docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    zip: 'application/zip',
    rar: 'application/vnd.rar',
    dwg: 'application/vnd.dwg',
    dxf: 'application/dxf',
    heic: 'image/heic',
    heif: 'image/heif',
    mp4: 'video/mp4',
    mov: 'video/quicktime'
  };
  return byExtension[ext] || mime;
}

function validarArchivo_(content, mimeType, fileName) {
  const MAX_BYTES = 50 * 1024 * 1024;
  const ALLOWED_EXTENSIONS = [
    'pdf', 'jpg', 'jpeg', 'png', 'gif', 'webp',
    'xls', 'xlsx', 'doc', 'docx', 'zip', 'rar', 'dwg', 'dxf',
    'heic', 'heif', 'mp4', 'mov'
  ];
  const ALLOWED_MIMES = [
    'application/pdf',
    'image/jpeg', 'image/png', 'image/gif', 'image/webp',
    'application/vnd.ms-excel',
    'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    'application/msword',
    'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    'application/zip', 'application/x-zip-compressed',
    'application/vnd.rar', 'application/x-rar-compressed',
    'application/vnd.dwg', 'image/vnd.dwg', 'application/dwg',
    'application/acad', 'application/x-acad',
    'application/dxf', 'image/vnd.dxf', 'application/x-dxf',
    'image/heic', 'image/heif',
    'video/mp4', 'video/quicktime'
  ];

  const estimatedBytes = Math.ceil((content || '').length * 0.75);
  if (!content) return { valid: false, error: 'Archivo "' + fileName + '" sin contenido.' };
  if (estimatedBytes > MAX_BYTES) {
    return { valid: false, error: 'Archivo "' + fileName + '" supera el límite de 50 MB.' };
  }

  const ext = String(fileName || '').toLowerCase().split('.').pop();
  const normalizedMime = normalizedMimeType_(mimeType, fileName);
  if (ALLOWED_EXTENSIONS.indexOf(ext) === -1 || ALLOWED_MIMES.indexOf(normalizedMime) === -1) {
    return {
      valid: false,
      error: 'Tipo de archivo no permitido: "' + fileName + '" (' + (mimeType || 'sin MIME') + ').'
    };
  }
  return { valid: true, mimeType: normalizedMime };
}
function autorizarPermisos() {
  var tempFolder = DriveApp.createFolder("Test_Permisos_EA");
  tempFolder.setTrashed(true);
  SpreadsheetApp.getActiveSpreadsheet();
  Logger.log("Permisos Drive + Sheets concedidos");
}
// Ejecutar UNA VEZ desde el editor GAS para autorizar el scope de Gmail.
// Aparecerá la pantalla de permisos; aceptar y redesplegar la webapp.
function autorizarGmail() {
  GmailApp.sendEmail(
    Session.getActiveUser().getEmail(),
    'Test autorización Gmail — Ejecutiva Ambiental',
    'Si recibes este correo, el scope de Gmail está autorizado correctamente.'
  );
  Logger.log('Gmail autorizado. Redesplega la webapp.');
}

// =========================================================================
// RENOVACIONES — Alertas de servicios periódicos
// =========================================================================
function getRenovaciones() {
  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  const sheetOt = ss.getSheetByName(CONFIG.SHEET_OT);
  const sheetCl = ss.getSheetByName(CONFIG.SHEET_CLIENTES);

  // Servicios rastreados: clave normalizada (sin tildes, mayúsculas) → ciclo en años
  const SERVICIOS_RENOVACION = {
    'NOM-022-STPS':    1,
    'NOM-081-SEMARNAT':1,
    'NOM-025-STPS':    2,
    'NOM-024-STPS':    2,
    'NOM-015-STPS':    2,
    'PROGRAMA INTERNO':1,  // PIPC
    'PIPC':            1,
    'PROTECCION CIVIL':1
  };

  function normalizar_(str) {
    return String(str || '').toUpperCase().trim()
      .normalize('NFD').replace(/[\u0300-\u036f]/g, '');
  }

  function matchServicio_(nom) {
    const n = normalizar_(nom);
    for (const key in SERVICIOS_RENOVACION) {
      if (n.indexOf(key) !== -1) return { key: key, ciclo: SERVICIOS_RENOVACION[key] };
    }
    return null;
  }

  // Construir mapa RFC|Sucursal → email contacto desde CLIENTES_MAESTRO
  const clData = sheetCl.getDataRange().getDisplayValues().slice(1);
  const emailMap = {};
  clData.forEach(function(row) {
    const rfc = String(row[CL.RFC] || '').toUpperCase().trim();
    const suc = String(row[CL.SUCURSAL] || '').trim();
    if (rfc) emailMap[rfc + '|' + suc] = String(row[CL.CORREO] || '').trim();
  });

  // Leer OTs finalizadas con Fecha Real Entrega
  const otData = sheetOt.getDataRange().getDisplayValues().slice(1);
  const mapaUltimos = {};  // clave: RFC|Sucursal|ServicioKey → mejor entrada

  otData.forEach(function(row) {
    const estatus = String(row[CO.ESTATUS_EXTERNO] || '').toUpperCase().trim();
    if (estatus !== 'FINALIZADO') return;
    const fechaReal = String(row[CO.FECHA_REAL] || '').trim();
    if (!fechaReal) return;

    const nom = String(row[CO.NOM] || '').trim();
    const match = matchServicio_(nom);
    if (!match) return;

    const rfc = String(row[CO.RFC] || '').toUpperCase().trim();
    const suc = String(row[CO.SUCURSAL] || '').trim();
    const clave = rfc + '|' + suc + '|' + match.key;

    // Parsear fecha dd/mm/yyyy (formato es-MX de GAS getDisplayValues)
    const partes = fechaReal.split('/');
    let fechaObj;
    if (partes.length === 3) {
      fechaObj = new Date(+partes[2], +partes[1] - 1, +partes[0]);
    } else {
      fechaObj = new Date(fechaReal);
    }
    if (isNaN(fechaObj.getTime())) return;

    if (!mapaUltimos[clave] || fechaObj > mapaUltimos[clave].fecha) {
      mapaUltimos[clave] = {
        fecha:      fechaObj,
        fechaStr:   fechaReal,
        nom:        nom,
        cliente:    String(row[CO.CLIENTE]  || '').trim(),
        sucursal:   suc,
        rfc:        rfc,
        cicloAnios: match.ciclo,
        ot:         String(row[CO.OT]       || '').trim()
      };
    }
  });

  const hoy = new Date();
  const MS_DIA = 1000 * 60 * 60 * 24;

  function fmt_(d) {
    return String(d.getDate()).padStart(2,'0') + '/' +
           String(d.getMonth() + 1).padStart(2,'0') + '/' +
           d.getFullYear();
  }

  const renovaciones = Object.values(mapaUltimos).map(function(item) {
    const proxima = new Date(item.fecha);
    proxima.setFullYear(proxima.getFullYear() + item.cicloAnios);
    const diasRestantes = Math.ceil((proxima - hoy) / MS_DIA);
    return {
      cliente:           item.cliente,
      sucursal:          item.sucursal,
      rfc:               item.rfc,
      servicio:          item.nom,
      cicloAnios:        item.cicloAnios,
      ultimoServicio:    item.fechaStr,
      proximaRenovacion: fmt_(proxima),
      diasRestantes:     diasRestantes,
      emailContacto:     emailMap[item.rfc + '|' + item.sucursal] || '',
      ultimaOT:          item.ot
    };
  });

  // Ordenar: más urgentes primero (vencidos incluidos)
  renovaciones.sort(function(a, b) { return a.diasRestantes - b.diasRestantes; });

  return { success: true, data: renovaciones };
}

