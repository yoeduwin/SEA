# MANUAL DEL SISTEMA SEA
## Sistema Ejecutivo Ambiental — Ejecutiva Ambiental
### Versión 3.0 — Multi-Sucursal

---

## ÍNDICE

1. [Descripción General](#1-descripción-general)
2. [Arquitectura del Sistema](#2-arquitectura-del-sistema)
3. [Módulos del Sistema](#3-módulos-del-sistema)
   - 3.1 [SEAPD — Registro de Clientes](#31-seapd--registro-de-clientes)
   - 3.2 [SEAOT — Órdenes de Trabajo](#32-seaot--órdenes-de-trabajo)
   - 3.3 [SEAINF — Gestión de Expedientes](#33-seainf--gestión-de-expedientes)
   - 3.4 [SEADB — Dashboard y Control](#34-seadb--dashboard-y-control)
   - 3.5 [PAIC — Portal de Asesores y Consultores](#35-paic--portal-de-asesores-y-consultores)
4. [Base de Datos (Google Sheets)](#4-base-de-datos-google-sheets)
5. [Estructura de Carpetas en Drive](#5-estructura-de-carpetas-en-drive)
6. [API Backend — Referencia de Funciones](#6-api-backend--referencia-de-funciones)
7. [Autenticación y Seguridad](#7-autenticación-y-seguridad)
8. [Configuración e Instalación](#8-configuración-e-instalación)
9. [Sistema de Respaldos](#9-sistema-de-respaldos)
10. [Gestión de Usuarios](#10-gestión-de-usuarios)
11. [Pruebas Automatizadas](#11-pruebas-automatizadas)
12. [Solución de Problemas](#12-solución-de-problemas)
13. [Glosario](#13-glosario)

---

## 1. Descripción General

El **Sistema SEA** (Sistema Ejecutivo Ambiental) es una plataforma web integral para la gestión de clientes, órdenes de trabajo y expedientes ambientales de **Ejecutiva Ambiental**. Permite administrar el ciclo completo de un servicio ambiental: desde el registro del cliente hasta la entrega del informe final.

### Características principales

- Registro centralizado de clientes con carpetas en Google Drive creadas automáticamente
- Generación y seguimiento de Órdenes de Trabajo (OT, OTB y OTC)
- Creación de expedientes con estructura de carpetas estandarizada
- Dashboard en tiempo real con semáforos de estatus y alertas de vencimiento
- Portal público para asesores, intermediarios y consultores (PAIC)
- Soporte multi-sucursal: un mismo cliente puede tener varias sucursales o plantas
- Autenticación Google OAuth para usuarios internos y reCAPTCHA para portales públicos
- Respaldos automáticos semanales con retención de 12 semanas

### Tecnologías utilizadas

| Componente | Tecnología |
|---|---|
| Backend | Google Apps Script (GAS) |
| Frontend | HTML5 + JavaScript puro |
| Base de datos | Google Sheets |
| Almacenamiento | Google Drive |
| Autenticación interna | Google OAuth 2.0 |
| Autenticación pública | reCAPTCHA v3 |
| Zona horaria | GMT-6 (México) |

---

## 2. Arquitectura del Sistema

```
┌─────────────────────────────────────────────────────────┐
│                     USUARIOS                            │
│  Internos (Google Auth)    │   Externos (reCAPTCHA)     │
│  SEAPD · SEAOT · SEAINF   │   PAIC                     │
│         SEADB              │                             │
└────────────┬───────────────┴────────────┬────────────────┘
             │                            │
             ▼                            ▼
┌────────────────────────────────────────────────────────┐
│              BACKEND (Google Apps Script)              │
│                    BACKEND_FIXES.gs                    │
│                                                        │
│  ┌──────────────────┐   ┌────────────────────────┐    │
│  │ Módulo de        │   │ Módulo de Seguridad     │    │
│  │ Negocio          │   │ OAuth + reCAPTCHA       │    │
│  │                  │   │                         │    │
│  │ fase1_Registrar  │   │ verificarIdToken_       │    │
│  │ fase2_Buscar     │   │ verificarRecaptcha_     │    │
│  │ fase2_RegistrarOT│   │ verificarUsuario_       │    │
│  │ fase3_Expediente │   └────────────────────────┘    │
│  │ getOrdenes       │                                  │
│  │ updateEstatus    │                                  │
│  └──────────────────┘                                  │
└──────────────┬─────────────────────────────────────────┘
               │
       ┌───────┴────────┐
       ▼                ▼
┌─────────────┐  ┌─────────────────┐
│ Google      │  │ Google Drive    │
│ Sheets      │  │                 │
│             │  │ /SEA_ROOT/      │
│ CLIENTES_   │  │  /RFC_EMPRESA/  │
│ MAESTRO     │  │   /Sucursal/    │
│             │  │    /Expediente/ │
│ ORDENES_    │  │     /OT/        │
│ TRABAJO     │  │     /HDC/       │
│             │  │     /CROQUIS/   │
│ USUARIOS_   │  │     /FOTOS/     │
│ AUTORIZADOS │  └─────────────────┘
│             │
│ AUDITORIA   │
└─────────────┘
```

### Flujo de datos principal

```
Cliente →[SEAPD]→ Registro BD + Carpeta Drive
                        ↓
Operador →[SEAOT]→ OT en ORDENES_TRABAJO
                        ↓
Informe →[SEAINF]→ Expediente en Drive + Actualización OT
                        ↓
Gestión →[SEADB]→ Dashboard + Semáforos + Alertas
```

---

## 3. Módulos del Sistema

### 3.1 SEAPD — Registro de Clientes

**Archivo:** `SEAPD.html`
**Acceso:** Portal público con reCAPTCHA v3
**Función:** Registro de nuevos clientes o actualización de datos existentes

#### Campos del formulario

| Campo | Requerido | Descripción |
|---|---|---|
| Razón Social | Sí | Nombre legal de la empresa |
| RFC | Sí | Registro Federal de Contribuyentes (13 caracteres) |
| Sucursal / Planta | Sí | Nombre de la sucursal o "Matriz" |
| Representante Legal | Sí | Nombre del representante legal |
| Dirección de evaluación | Sí | Domicilio donde se realizará el servicio |
| Teléfono | Sí | Teléfono de contacto de la empresa |
| Correo | Sí | Correo para envío de informes |
| Nombre del solicitante | Sí | Persona que llena el formulario |
| Giro | Sí | Giro o actividad económica |
| Registro patronal | No | Número de registro ante el IMSS |
| Capacidad instalada | No | Capacidad de producción instalada |
| Capacidad de operación | No | Capacidad de producción real |
| Días/turnos/horarios | No | Jornada laboral |
| Aplica NOM-020 | Sí | Sí / No |
| Requiere PIPC | Sí | Sí / No |
| Responsable del área | No | Encargado del área de seguridad |
| Teléfono del responsable | No | Teléfono del responsable |
| Nombre para informe | No | Nombre al que va dirigido el informe |
| Puesto para informe | No | Cargo de quien recibe el informe |
| Asesor/Consultor | No | Intermediario que refiere al cliente |

#### Flujo de SEAPD

```
1. Usuario llena el formulario
2. Frontend valida campos requeridos
3. Se genera token reCAPTCHA v3
4. Se envía payload a fase1_RegistrarCliente()
5. Backend crea carpeta en Drive: /ROOT/RFC_EMPRESA/Sucursal/
6. Backend agrega fila en CLIENTES_MAESTRO
7. Backend envía correo de notificación al equipo interno
8. Frontend muestra confirmación con link a Drive
```

#### Búsqueda de cliente existente

El formulario incluye un modal de búsqueda por RFC para actualizar una sucursal existente sin crear duplicados. Como el portal es público, la búsqueda **no pre-llena datos del cliente**: sólo muestra la razón social, las sucursales y el correo y teléfono enmascarados (`a•••@e•••.com`, `••• 4567`).

Al actualizar una sucursal existente:
- RFC y sucursal quedan fijos y los demás campos son opcionales: **un campo vacío conserva lo registrado**.
- Los campos no críticos (dirección, giro, capacidades, turnos, responsable, etc.) se actualizan directo.
- Los campos críticos (**razón social, representante legal, teléfono de la empresa, contacto/solicitante y correo para informes**) no se aplican: quedan en la hoja `CAMBIOS_PENDIENTES` y se avisa al equipo y al correo ya registrado del cliente. Un usuario interno los aprueba o rechaza en SEAOT → **🔔 Cambios pendientes**; cada decisión queda en `AUDITORIA`. Al aprobar, también se actualiza el Perfil de datos (ver «Perfil de datos al aprobar cambios» en 3.4).

El mismo comportamiento aplica en PAIC.

---

### 3.2 SEAOT — Órdenes de Trabajo

**Archivo:** `SEAOT.html`
**Acceso:** Usuarios internos con Google Auth
**Función:** Creación y gestión de Órdenes de Trabajo (OT)

#### Tipos de Orden de Trabajo

| Tipo | Descripción |
|---|---|
| OTA | Orden de Trabajo Ambiental (estándar) |
| OTB | Orden de Trabajo de Brigada (campo) |
| OTC | Orden de servicios complementarios (capacitación, protección civil…): lleva OT y expediente, pero **no** número de informe |

#### Campos de la Orden de Trabajo

| Campo | Requerido | Descripción |
|---|---|---|
| Folio OT | Sí | Identificador único (ej. EA-2026-001) |
| Tipo de orden | Sí | OTA / OTB / OTC |
| Servicio NOM | Sí | Norma a aplicar (NOM-035, NOM-036, etc.) |
| Cliente (razón social) | Sí | Nombre del cliente |
| Sucursal | Sí | Planta o sucursal |
| RFC | Sí | RFC del cliente |
| Personal asignado | Sí | Técnico o consultor responsable |
| Fecha de visita | Sí | Fecha de la visita de campo |
| Fecha límite de entrega | Sí | Fecha máxima de entrega del informe |
| Link Drive cliente | Auto | Se obtiene de la búsqueda por RFC |
| Observaciones | No | Notas adicionales para el equipo |

#### Flujo de SEAOT

```
1. Operador busca al cliente por RFC o nombre
2. Sistema pre-llena datos del cliente desde CLIENTES_MAESTRO
3. Operador completa los campos de la OT
4. Se envía a fase2_RegistrarOT()
5. Backend crea fila en ORDENES_TRABAJO con estatus inicial "NO INICIADO"
6. El link_drive_cliente se guarda en la OT para referencia posterior
```

#### Serie OTC (servicios complementarios)

La serie OTC separa los servicios que no generan informe técnico del laboratorio (capacitación, protección civil y similares), los ejecute personal propio o un externo. Tiene su propio consecutivo (`OTC2610-1`, `OTC2610-2`…) y las siguientes reglas, validadas en SEAOT y de nuevo en el backend:

| Regla | Comportamiento |
|---|---|
| Folio ↔ serie | Un folio que empieza con `OTC` solo se registra con la serie OTC, y viceversa (SEAINF reconoce la serie por el prefijo del folio). |
| Servicios NOM | No se admiten en OTC: llevan informe y van en OT u OTB. Cuenta solo el servicio que **empieza** con NOM; `CURSO NOM-020-STPS` es capacitación y sí va en OTC. |
| NOM-081 | Solo va en la serie OT; se elige como servicio y la serie se fija sola. |
| Servicios de PC o capacitación en OT/OTB | SEAOT pide confirmación antes de registrarlos fuera de OTC. |
| Backend anterior | Si el backend desplegado aún no reconoce la serie, SEAOT avisa y no propone folio. |

#### Servicio, serie y folio

- **Un servicio por OT.** El servicio se elige de la lista "Servicio de esta OT", que sale del catálogo compartido `catalogo-servicios.js` (el mismo que usa SEAINF, con nombres completos). Las filas de la tabla repiten ese servicio y solo cambian personal, fecha, cantidad y observaciones; se registra un solo servicio.
- **La serie la fija el servicio:** OTB para normas con informe, OT para la NOM-081-SEMARNAT-1994 y OTC para servicios sin informe (Protección Civil, dictámenes, estudio de riesgo, plan de atención a emergencias, curso de montacargas, capacitación). Si se cambia la serie a mano y no corresponde, el servicio se quita.
- **Folio a 4 dígitos** en las tres series (`OT2610-0011`, `OTB2610-0294`, `OTC2610-0002`). El consecutivo no se reinicia cada mes; el backend completa los ceros al registrar y rechaza un folio ya registrado. Los folios históricos no cambian.
- **Revisión de contrato:** empieza sin marcar y es obligatoria para registrar, imprimir o enviar. "Equipos calibrados" solo se pide en los servicios que usan equipo (NOM-011, 015, 020, 022, 024, 025 y 081); en los demás se imprime "No aplica". "Servicio aceptado" y "Requiere aclaración previa" son excluyentes. El documento contractual de referencia es opcional.

#### Carga desde Excel

SEAOT permite cargar datos del cliente desde un archivo Excel (.xlsx). El sistema mapea las columnas del archivo a los campos del formulario.

#### Documentación y Formatos Asociados

Desde la barra **Gestión de Orden** (botón **📄 Formatos asociados**), SEAOT abre un modal que vincula los formatos del proceso a la OT activa y los abre ya contextualizados —con el folio y los datos del cliente precargados— para eliminar la recaptura manual al volver de campo.

**Formatos integrados** (viven en el mismo repo/origen que SEAOT: `registro-equipos.html` y `supervision-gabinete.html`)

| Formato | Estado | Comportamiento al abrir desde la OT |
|---|---|---|
| Solicitud de Equipos (`registro-equipos.html`) | Activo | Precarga N° de OT, **Solicitante** (= personal asignado de la OT), **Fecha de Salida** (= fecha del servicio de la OT), **Área/Departamento** (según la norma: `-STPS` → Ambiente Laboral; `SEMARNAT`/NOM-081 → Fuentes Fijas), fija el motivo en «Trabajo de Campo» y **preselecciona los equipos según las NOM del servicio** (acompañantes por la lógica de grupos; ver tabla abajo). Cada fila nace con Estado «Bueno» y con el **perfil del equipo**: se marcan solo los componentes que ese equipo tiene; los que no tiene salen atenuados, tachados, deshabilitados y con «N/A» (también en «Estado al regresar»), para que una casilla vacía no se lea como falla. Accesorios/Documentación y las baterías (en Observaciones de «Estado al salir») se precargan. El perfil se aplica igual al elegir el equipo a mano; una fila sin equipo conserva las 6 casillas marcadas. Exporta a PDF con el botón existente. |
| Supervisión de Gabinete (`supervision-gabinete.html`) | Activo | Hereda el N° de OT y la razón social; Fecha y Folio los completa el revisor. Descarga en PDF con «Imprimir». |
| Encuesta de Satisfacción | Pendiente | Diferida a una segunda iteración cuando exista el formato. |

**Equipos que precarga cada NOM** (`NOM_EQUIPOS` + `GRUPOS_EQUIPOS` en `registro-equipos.html`)

| NOM | Equipos |
|---|---|
| NOM-011 | Sonómetro EA-SO11-01, calibrador acústico EA-CA11-02, dosímetro EA-DO11-03 |
| NOM-081 | Sonómetro EA-SO11-01, calibrador acústico EA-CA11-02 (sin dosímetro) |
| NOM-015 | Monitor de estrés térmico EA-MT15-05, anemómetro EA-AN15-04, termómetro de vidrio EA-TL15-06, termómetro digital EA-TD15-14 (el EA-TL15-07 se agrega a mano) |
| NOM-022 | Medidor de resistencia a tierras EA-TK22-08, décadas EA-DR22-13, multímetro EA-MO22-15 (el higrómetro se agrega a mano) |
| NOM-024 | Calibrador de vibraciones EA-CV24-09, medidor de vibraciones humanas EA-TV24-10 |
| NOM-025 | Luxómetro EA-LX25-12 (el calibrado) |

**Perfil por equipo** (`PERFILES_EQUIPO`; fuente: relación «Actividad 021226»)

| Equipo | Componentes que aplican | Accesorios | Baterías |
|---|---|---|---|
| Luxómetro EA-LX25-12 | Botones, Pantalla, Cables, Terminales | Estuche, partes para extensión y cable | 2 × 1.5 V |
| Sonómetro EA-SO11-01 | Botones, Pantalla, Terminales | Estuche, tripié y pantalla contra viento | 4 × 1.5 V AAA Energizer |
| Calibrador acústico EA-CA11-02 | Botones | Estuche (compartido con sonómetro) | 2 × 1.5 V AAA |
| Anemómetro EA-AN15-04 | Botones, Tapas, Pantalla | Estuche de piel | 2 × 1.5 V AAA |
| Monitor de estrés térmico EA-MT15-05 | Botones, Pantalla, Cables, Terminales | Estuche, cubre bulbos, cople de conexión y agua destilada | 1 pila de 9 V |
| Termómetro de vidrio EA-TL15-06 / 07 | Ninguno | Estuche | No aplica |
| Resistencia a tierras EA-TK22-08 | Las 6 | 3 rollos de cable (rojo, verde, amarillo), 4 picas y martillo | 8 × 1.5 V AA |
| Calibrador de vibraciones EA-CV24-09 | Botones, Terminales | Estuche y funda | 2 × 1.5 V |
| Vibraciones humanas EA-TV24-10 | Botones, Cables, Terminales | Estuche, accesorio cuerpo completo (plato), accesorio mano-brazo y tablet | Integrada recargable |
| Higrómetro EA-HG22-11 | Pantalla | Caja de cartón | 1 × 1.5 V AAA |
| Décadas EA-DR22-13 | Perillas | Sin accesorios | No aplica |
| Termómetro digital EA-TD15-14 | Botones, Pantalla | Estuche | 1 pieza |
| Multímetro EA-MO22-15 | Botones, Pantalla, Perillas, Terminales | Estuche y dos cables | 2 × 1.5 V AA |
| Dosímetro EA-DO11-03 | Botones, Pantalla, Cables, Terminales | Estuche (compartido con sonómetro), cable con micrófono y pantalla contra viento | 1 pila de 9 V |

Pruebas: `node --test tests/registro-equipos.test.cjs` (requiere Playwright con Chromium).

**Nombre del PDF al guardar**

Al imprimir/exportar, cada documento sugiere un nombre de archivo listo para guardar, sin renombrado manual:

| Documento | Nombre sugerido |
|---|---|
| Orden de Trabajo (SEAOT) | `<N° de OT> - <EMPRESA>` |
| Registro de Salida de Equipos | `<N° de OT> - SALIDA DE EQUIPO` |
| Supervisión de Gabinete | `<N° de OT> - SUPERVISIÓN DE GABINETE` |

En la OT y en Supervisión (que usan «Imprimir → Guardar como PDF») el nombre proviene de `document.title`, fijado justo al imprimir y restaurado después; en el Registro de Equipos se pasa como `filename` a html2pdf. Si aún no hay N° de OT, se usa solo el nombre del documento (sin el « - » colgando).

**Transferencia de datos (handoff mismo-origen, sin PII en la URL)**

Los datos del cliente (RFC, dirección, teléfono, correo) son PII y **no viajan en la URL** (evitando historial, encabezado `Referer` y logs). En su lugar SEAOT y los formatos —al estar bajo el mismo origen (GitHub Pages `/SEA/`)— usan un *handoff* vía `sessionStorage`, cuyo contenido **nunca se escribe en disco ni sobrevive a la pestaña**:

1. SEAOT guarda el contexto de la OT en `sessionStorage` bajo la clave `sea_ot_handoff_<token>`, con un token opaco de un solo uso.
2. Abre el formato **sin `noopener`**: el navegador **clona** el `sessionStorage` a la pestaña nueva. En la URL viaja **solo** el token: `registro-equipos.html?h=<token>`.
3. La pestaña del formato lee su clon, **lo borra** (uso único) y prellena; **SEAOT elimina su propia copia de inmediato**.

Así el borrado **no depende de temporizadores ni de que SEAOT siga abierto**: la copia de SEAOT se elimina al instante y el clon del formato desaparece al cerrarse esa pestaña (nunca persiste). Si `sessionStorage` no está disponible, el formato se abre sin precarga: nunca se degrada a exponer PII en la URL.

Payload disponible en el handoff: `ot`, `serie`, `cliente`, `sucursal`, `rfc`, `direccion`, `contacto`, `telefono`, `correo`, `emision`, `servicios`, `personal`, `fecha`.

El destino de los formatos se controla con la constante `FORMATOS_BASE` en `SEAOT.html` (por defecto vacía = mismo directorio y origen que SEAOT).

#### Imprimir y enviar sólo OTs registradas

**Imprimir/PDF** y **Enviar por Email** consultan primero la Base Maestra (acción `verificarFolioOT`) y sólo continúan si el folio ya está registrado en `ORDENES_TRABAJO` y es la misma OT del formulario. Así no circulan OTs impresas que no existen en el sistema, ni OTs nuevas con un folio que ya es de otro cliente.

| Caso | Resultado |
|---|---|
| Folio no registrado | Bloqueado: hay que presionar **🚀 Registrar OT en API** primero |
| Folio registrado con el mismo cliente, sucursal y servicio | Permitido (reimpresión de una OT perdida) |
| Folio registrado para otro cliente, sucursal o servicio | Bloqueado: el mensaje indica a qué OT pertenece y qué no coincide |
| OT `CANCELADO` | Bloqueado |
| Sin conexión o backend sin actualizar | Bloqueado: no se pudo verificar |

Para **reimprimir** una OT registrada se carga el perfil del cliente, se elige el mismo servicio y se escribe el folio en **N° de Orden**. La comparación ignora mayúsculas, acentos, puntuación y espacios, y acepta que uno contenga al otro («NOM-004» ↔ «NOM-004-STPS-1999», «Puebla FINSA» ↔ «Planta Puebla FINSA»). El cliente se compara por RFC; en filas históricas sin RFC válido, por razón social. Si la OT registrada no tiene sucursal («---»), no se compara la sucursal.

#### Listado de órdenes, cancelación y reprogramación

La pestaña **🗂️ Órdenes** de SEAOT lista todas las OTs de `ORDENES_TRABAJO`, una por folio y las más recientes primero. Se filtra por folio/cliente/sucursal/RFC, serie, estatus («Activas» = sin cerrar) y rango de fecha de visita. Muestra hasta 300 filas; para ver más, se afinan los filtros.

Cada OT tiene tres botones:

| Botón | Qué hace |
|---|---|
| **👁 Ver** | Muestra en pantalla los datos de la OT, si tiene expediente en SEAINF y sus Observaciones, donde queda el historial de cancelaciones y reprogramaciones. No imprime ni genera PDF. |
| **📅 Reprogramar** | Pide la nueva fecha de visita (hoy o después) y un motivo. Muestra la nueva fecha límite antes de confirmar. |
| **✖ Cancelar** | Pide un motivo y una confirmación. Es definitiva. |

**La cancelación y la reprogramación oficiales se hacen sólo desde SEAOT.** El backend exige permiso `SEAOT` en `USUARIOS_AUTORIZADOS` para las acciones `cancelarOT` y `reprogramarOT`. SEADB sólo muestra las OTs canceladas.

**Reglas** (el backend las valida aunque el botón esté habilitado):

| Estatus de la OT | Cancelar | Reprogramar |
|---|---|---|
| NO INICIADO (o vacío) / EN PROCESO | Sí | Sí, sólo si **no tiene expediente** en INFORMES (si lo tiene, la visita ya se hizo) |
| EN PAUSA | Sí | No: primero se reanuda en SEADB |
| ENTREGADO / FINALIZADO / CANCELADO | No | No |

- El motivo es obligatorio: de 10 a 500 caracteres.
- En una OT migrada con varias filas, basta con que una fila esté cerrada para que la OT cuente como cerrada. Para reprogramar, todas sus filas deben estar en NO INICIADO o EN PROCESO. Ambas acciones actualizan todas las filas del folio.

**Qué se escribe** (sin hojas ni columnas nuevas):

| Acción | ORDENES_TRABAJO | INFORMES | AUDITORIA |
|---|---|---|---|
| Cancelar | L → `CANCELADO`; N + `[fecha] CANCELACIÓN (usuario): motivo` | N → `CANCELADO` si hay expediente y el informe no está FINALIZADO | `CANCELAR_OT` |
| Reprogramar | I → nueva visita; J → visita + 20 días (OT/OTC) o + 25 días (OTB); N + `[fecha] REPROGRAMACIÓN (usuario): visita anterior → nueva; entrega límite anterior → nueva. Motivo: …` | No se toca | `REPROGRAMAR_OT` |

Las dos acciones mandan un correo a `CONFIG.EMAIL_TO`. Si el correo falla, el cambio ya quedó guardado y en AUDITORIA.

Una OT cancelada desaparece del selector de SEAINF y el programa de envíos (EjecutivaEnvios) no la cierra.

---

### 3.3 SEAINF — Gestión de Expedientes

**Archivo:** `SEAINF.html`
**Acceso:** Usuarios internos con Google Auth
**Función:** Creación de expedientes y carga de documentos

#### Flujo de SEAINF (pasos secuenciales bloqueados)

```
Paso 1: Seleccionar OT
        ↓ (desbloquea Paso 2)
Paso 2: Asignar número de informe (consecutivo automático EA-AAMM-NOM-0000; no aplica a la serie OTC)
        ↓ (desbloquea Paso 3)
Paso 3: Crear estructura de carpetas en Drive
        ↓ (desbloquea Paso 4)
Paso 4: Subir documentos a las carpetas correspondientes
        ↓
Paso 5: Confirmar expediente completo
```

#### Fecha de entrega al cliente

Al capturar la fecha de visita, SEAINF propone como fecha de entrega la visita + 20 días. Es editable porque algunos servicios tienen otro plazo, y es obligatoria para crear el expediente. El backend la guarda en la columna FECHA_ENTREGA de INFORMES (si llega vacía o inválida, usa la de la OT).

En el tablero, la columna **Entrega** muestra «Faltan N días», «Se entrega hoy» o «Atrasado N días». Los informes registrados sin fecha muestran una fecha estimada (visita + 20 días) marcada con `*`; esa estimación solo se usa en el tablero, no se escribe en la hoja ni en la constancia.

#### Expedientes de la serie OTC

Una OT de la serie OTC crea su expediente sin número de informe: el campo aparece deshabilitado («No aplica») y SEAINF no solicita consecutivo. El backend decide la serie con la columna Tipo de la OT registrada (no con el payload), rechaza cualquier número enviado para una OTC y sigue exigiéndolo para OT/OTB. La carpeta se nombra por el folio (`02_Expediente_{FOLIO_OT}_{SERVICIO}`) y la fila de INFORMES queda con el número vacío y la serie `OTC`. La OT sale del selector de pendientes en cuanto tiene esa fila, y el tablero de SEAINF la muestra como «Sin informe (OTC)».

El selector de OT de SEAINF tampoco muestra órdenes cerradas: si cualquier fila de la OT en `ORDENES_TRABAJO` tiene Estatus Externo (col L) `ENTREGADO`, `FINALIZADO` o `CANCELADO`, la OT desaparece, y cada folio aparece una sola vez. Esto cubre las OT migradas del sistema anterior, que tienen una fila por informe bajo el mismo folio; al cambiar el estatus desde SEADB se actualizan todas las filas de esa OT.

#### Formato del número de informe

```
EA-AAMM-NOMXXX-0000
│   │    │      └── Consecutivo 4 dígitos (por tipo de OT)
│   │    └───────── Código del servicio NOM
│   └────────────── Año (2 dígitos) + Mes (2 dígitos)
└────────────────── Prefijo Ejecutiva Ambiental
```

**Ejemplo:** `EA-2603-NOM035-0042`

#### Estructura de carpetas del expediente

```
/Carpeta_Cliente_(RFC)/
  /Sucursal/
    /02_Expediente_0042_OT-001_NOM035/
      /1. ORDEN_TRABAJO/       ← OT, contratos
      /2. HDC/                  ← Hojas de Campo
      /3. CROQUIS/              ← Planos y croquis
      /4. FOTOS/                ← Fotografías de campo
      /5. INFORMES Y MEMORIAS/  ← Informes y memorias técnicas
      /6. INFORME PRELIMINAR/   ← Versiones preliminares
```

#### Cadena de búsqueda de carpeta del cliente

El backend exige una coincidencia exacta de **RFC + sucursal**:

1. **CLIENTES_MAESTRO** — enlace exacto del RFC y la sucursal.
2. **ORDENES_TRABAJO, columna M** — se acepta únicamente si el nombre de la carpeta y su padre coinciden con la sucursal y el RFC.
3. **Ruta exacta en Drive** — búsqueda por padre con prefijo RFC y nombre exacto de sucursal.

Si ninguna ruta coincide, la operación se detiene sin crear carpetas. El sistema nunca elige otra sucursal ni utiliza la carpeta raíz como fallback. La comparación de nombres aplica la misma normalización segura usada al crear las carpetas, para tolerar caracteres que Drive haya sanitizado.

Para clientes con el centinela `SIN_RFC`, la carpeta padre solo se reutiliza cuando también coincide exactamente la razón social; `SIN_RFC` nunca se considera una identidad compartida entre empresas. Cuando una fila histórica no tiene enlace, SEAOT puede resolver la ruta exacta RFC + sucursal en modo de solo lectura, sin escribir ni completar celdas en el Spreadsheet.

---

### 3.4 SEADB — Dashboard y Control

**Archivo:** `SEADB.html`
**Acceso:** Usuarios internos con Google Auth
**Función:** Visualización del estado de todas las órdenes, reportes y estadísticas

#### Pestañas del dashboard

| Pestaña | Contenido |
|---|---|
| Resumen | KPIs principales: total OTs, en proceso, entregadas, vencidas |
| Órdenes | Tabla filtrable con todas las OTs, semáforos de estatus |
| Reportes | Gráficas y estadísticas de cumplimiento |
| Calendario | Vista mensual de fechas de visita y entrega |
| Informes | Informes enviados a clientes (consulta, compartir, exportar) |
| Renovaciones | Próximos vencimientos calculados a partir de los informes enviados |

#### Origen de Informes y Renovaciones

Ambas pestañas leen la pestaña `INFORMES` del archivo **PANEL DE EJECUTIVA** (`CONFIG.INFORMES_ENVIADOS_SPREADSHEET_ID`), que llena el script local de envío de informes (`send_informes.py`). La lectura es por el backend (`getInformesEnviados`, Google Auth, módulo SEADB); la cuenta que ejecuta el Apps Script debe tener acceso a ese archivo. La hoja **no** debe estar publicada en la web: antes se leía como CSV público y cualquiera con la liga podía descargarla.

#### Sistema de semáforos

| Color | Significado |
|---|---|
| Verde | OT entregada a tiempo o con margen suficiente |
| Amarillo | OT próxima a vencer (< 3 días) |
| Rojo | OT vencida (fecha límite superada sin entrega) |

#### Cálculo de fechas de entrega

- **Fecha Entrega Digital**: fecha límite registrada en ORDENES_TRABAJO
- **Fecha Entrega Físico**: Fecha Digital + 5 días hábiles
- El semáforo se calcula respecto a la fecha actual vs. la fecha límite

#### Estatus externos (visibles al cliente)

| Estatus | Descripción |
|---|---|
| NO INICIADO | La OT está creada pero no se ha comenzado |
| EN PROCESO | Se está trabajando en el informe |
| EN PAUSA | Detenida por información pendiente del cliente (se reanuda desde SEADB) |
| ENTREGADO | Entrega marcada manualmente en SEADB (botón **✅ Entregado**) |
| FINALIZADO | Cerrada automáticamente al enviar el informe digital desde EjecutivaEnvios. Es definitiva |
| CANCELADO | OT cancelada. Se cancela sólo desde SEAOT → **🗂️ Órdenes** |

SEADB cuenta `ENTREGADO` y `FINALIZADO` como entregadas en KPIs, semáforos y gráficas. Las OTs `CANCELADO` aparecen al final de la tabla como «⛔ Cancelada», sin botones de acción ni **📤 Compartir**, y no cuentan en tarjetas, gráficas, aviso de atrasadas ni calendario. El filtro de estatus tiene la opción «⛔ Cancelada».

#### Cierre automático por envío digital

**Regla de negocio:** una OT se considera entregada cuando su informe se envía digitalmente al cliente, también en la serie OTB. La entrega física posterior no cambia el estatus, porque el cliente puede tardar en recibirla. Cada OT tiene un solo informe.

El cierre lo hace el programa local de envío de informes (**EjecutivaEnvios**: `send_informes.py` + `sea_integration.py`), no el Apps Script. Su código **no** está en este repositorio: vive solo en la carpeta `EjecutivaEnvios\` de la PC de envíos (instalación en `Cómo_instalar.txt`, uso en `LEEME_SEA.txt`, dentro de esa carpeta). Conviene respaldar esa carpeta, sin `credentials.json`, `token.json` ni `.venv`. Las hojas se escriben con la conexión OAuth de Google Sheets del propio programa:

1. Se selecciona el Excel del cliente. El programa consulta SEA y muestra **solo** las OTs de ese RFC que todavía no tienen un envío registrado.
2. El usuario elige la OT. Folio, número de informe, NOM, cliente y sucursal se toman del registro de SEA y no se escriben a mano.
3. Al confirmarse que Gmail (SMTP) aceptó el correo del destinatario principal:
   - **PANEL DE EJECUTIVA → INFORMES**: se agrega la fila del envío con `L = Sucursal`, `M = OT` y `N = Número de informe`.
   - **INFORMES (SEA)**: columna N (Estatus) pasa a `FINALIZADO`.
   - **ORDENES_TRABAJO**: columna L (Estatus externo) pasa a `FINALIZADO`. La columna K (Fecha real de entrega) se llena con la **fecha del envío** si estaba vacía. Si ya tenía una fecha por un cierre manual, se conserva.
   - **AUDITORIA**: una fila por campo modificado, con acción `CIERRE_POR_ENVIO_PYTHON` y la cuenta que envió.

**Validaciones (bloquean el envío, no lo adivinan):**

- La OT debe existir una sola vez en `ORDENES_TRABAJO` y en `INFORMES`, con la misma serie (OT/OTB/OTC). Las OTC no llevan número de informe; las OT/OTB sí.
- RFC, cliente, sucursal y NOM deben coincidir entre `ORDENES_TRABAJO` e `INFORMES`. Si no coinciden, el programa muestra la OT excluida y el motivo. Se corrige el registro en SEA y se vuelve a intentar.
- Las OTs o informes `CANCELADO` no se cierran.
- La cuenta Google debe poder editar ambos archivos y estar activa en `USUARIOS_AUTORIZADOS` con `SEADB` y `SEAINF` en `TRUE`.
- Los encabezados de las hojas se verifican antes de escribir. Si alguien mueve o renombra columnas de `ORDENES_TRABAJO`, `INFORMES` o `AUDITORIA`, el programa se detiene sin modificar nada. **Cualquier cambio de columnas en SEA debe reflejarse también en `sea_integration.py`.**

**Fallas y recuperación:**

- Si SMTP no confirma el envío (por ejemplo, un timeout), la OT **no** se cierra ni se reenvía. Se revisa manualmente.
- Si el correo fue aceptado pero falló la escritura en Sheets, la evidencia queda en la carpeta local `pendientes_sea`. `Sincronizar_pendientes.bat` (o volver a abrir el programa) completa el registro y el cierre **sin volver a enviar el correo**. No se debe borrar esa carpeta.
- Una OT con envío registrado ya no aparece para un nuevo envío.

**Cómo distinguir los cierres en la auditoría:** `CIERRE_POR_ENVIO_PYTHON` es un cierre automático por envío; `UPDATE_ESTATUS_EXTERNO` es una marca manual desde SEADB.

**Información sensible del programa (revisión del 24/10/2026):**

- El código **no** contiene contraseñas ni llaves. La contraseña de aplicación de Gmail se lee de la variable de entorno de Windows `EJECUTIVA_GMAIL_APP_PASSWORD`.
- Son confidenciales y **nunca** deben compartirse ni subirse a un repositorio: `credentials.json` (cliente OAuth de Google), `token.json` (sesión de Google) y la carpeta `pendientes_sea/` (evidencia de envíos con datos de clientes). Si alguno se expone: se revoca la sesión en la cuenta de Google y, en el caso de `credentials.json`, se genera un cliente OAuth nuevo en Google Cloud.
- El código contiene IDs de archivos de Sheets y Drive (SEA, PANEL DE EJECUTIVA, carpeta de informes) y correos corporativos de remitente y copia. No son credenciales: el acceso lo controlan los permisos de Google.
- Las pruebas (`python -m unittest -v test_sea_integration`, desde la carpeta del programa) usan APIs simuladas y correos `@example.com`: no envían correos ni tocan hojas reales.

---


#### Pestaña «👥 Clientes»: dar de baja clientes

Sirve para quitar del maestro (`CLIENTES_MAESTRO`) un cliente o sucursal que **cerró operaciones**, que se **registró con error** y no se puede corregir, o que está **duplicado**.

| Motivo | Acción | Se puede revertir |
|---|---|---|
| Cerró operaciones | **Desactivar** | Sí: «Solicitar reactivación» (también con doble aprobación) |
| Registro erróneo | **Eliminar** | Solo restaurando a mano desde `CLIENTES_ELIMINADOS` |
| Duplicado | **Eliminar**, indicando cuál registro se conserva | Igual que el anterior |

**Doble aprobación obligatoria.** Cualquier usuario con acceso a SEADB puede **solicitar** la baja (motivo + detalle de al menos 10 caracteres). Solo se aplica cuando aprueban **dirección** y **operaciones**, dos cuentas distintas. Si quien solicita es una de ellas, su solicitud cuenta como su aprobación. Cualquiera de las dos puede **rechazar**. El servidor exige estas reglas; la pantalla solo muestra los botones que corresponden a cada quien.

| Papel | Cuenta (por defecto) | Script Property para cambiarla |
|---|---|---|
| Dirección | `eduwin.ejecutiva@gmail.com` | `SEA_APROBADOR_DIRECCION` |
| Operaciones | `operaciones.ejecutivamx@gmail.com` | `SEA_APROBADOR_OPERACIONES` |

Al crearse una solicitud, se avisa por correo a quien falte por aprobar. La pestaña muestra un contador rojo con las solicitudes pendientes.

**Reglas:**

- No se puede dar de baja un cliente con **OT abiertas** (estatus distinto de ENTREGADO, FINALIZADO o CANCELADO). Si una OT se reabre entre las dos aprobaciones, la baja no se aplica; cuando se cierre, «↻ Aplicar de nuevo» la aplica.
- Al aplicarse, la fila **sale del maestro** y queda completa en la hoja **`CLIENTES_ELIMINADOS`** (se crea sola) con tipo, motivo, detalle, quién solicitó, quién aprobó, fechas y el registro original. El maestro conserva sus 22 columnas.
- Un cliente dado de baja ya no aparece en búsquedas de SEAOT ni en los portales. Si vuelve a registrarse desde un portal, entra como registro nuevo.
- Tampoco admite **OT nuevas**, aunque el formulario de SEAOT se hubiera cargado antes de aprobarse la baja: el servidor rechaza el registro (`CLIENTE_DADO_DE_BAJA`) si la sucursal tiene una baja aplicada y ningún registro activo. Los clientes históricos que nunca estuvieron en el maestro no se afectan.
- La **carpeta de Drive no se toca**.
- Cada fila se identifica por una huella de su contenido, no por su número de fila. Si el registro se edita después de solicitar la baja, la solicitud queda **OBSOLETA** y no borra nada.
- **Duplicados:** el registro que se conserva no puede tener una baja pendiente, ni puede darse de baja mientras otra solicitud lo conserva (así nunca se borran los dos). Si al aplicar ya no está en el maestro, la solicitud queda **OBSOLETA** y no se elimina nada. Dos filas idénticas se pueden depurar: se elimina una y se conserva la otra.
- **Reactivar** no procede si la sucursal ya tiene un registro activo (por ejemplo, el cliente se volvió a registrar desde un portal): se rechaza al solicitar y, si ocurre después, al aplicar, para no tapar los datos vigentes con los anteriores.
- Todo queda en `AUDITORIA` (`SOLICITAR_BAJA_CLIENTE`, `APROBAR_BAJA_CLIENTE`, `RECHAZAR_BAJA_CLIENTE`, `DESACTIVAR_CLIENTE`, `ELIMINAR_CLIENTE`, `REACTIVAR_CLIENTE`).

La búsqueda de la pestaña ignora acentos, puntuación y la forma societaria («S.A. de C.V.», «SC»…), y busca por razón social, sucursal o RFC con varias palabras.

#### Pestaña «👥 Clientes»: modificar datos de un cliente

El botón **✏️ Modificar** de cada sucursal abre sus datos actuales para corregirlos (razón social, representante legal, dirección, teléfonos, contacto, correo para informes, giro, capacidades, turnos, responsable, a quién se dirige el informe y asesor).

- **RFC y sucursal no se modifican:** son la llave del registro. Si un RFC está mal, se usa «Dar de baja → Registro erróneo» y se vuelve a registrar.
- Se manda **solo lo que cambió**, con un motivo de al menos 10 caracteres. Razón social y correo para informes no pueden quedar vacíos; el correo se valida (admite varios separados por coma).
- **No se aplica directo:** queda en `CAMBIOS_PENDIENTES` con origen `SEADB · <motivo>` y se aprueba en SEAOT → **🔔 Cambios pendientes**, igual que los cambios que llegan de los portales. Lo aprueba **una persona distinta** a quien lo pidió; quien lo pidió sí puede rechazarlo para cancelarlo.
- Se avisa al equipo (`EMAIL_TO`) desde notificaciones@. **No se avisa al cliente.**
- Se escribe en `CLIENTES_MAESTRO` y se actualiza el **Perfil de datos** (ver abajo).
- Si un dato ya tiene un cambio pendiente, la ventana lo indica. Al aprobar uno, los demás pendientes del mismo dato quedan **OBSOLETOS**.
- Si la sucursal tiene un registro duplicado más reciente, no se puede pedir la modificación hasta resolver el duplicado.
- Queda en `AUDITORIA` (`SOLICITAR_MODIFICACION_CLIENTE` y, al resolver, `APROBAR_CAMBIO_CLIENTE` / `RECHAZAR_CAMBIO_CLIENTE`).

#### Perfil de datos al aprobar cambios

Cada vez que se aprueba en SEAOT un cambio de cliente (venga de SEADB, PAIC o SEAPD):

1. Se busca el **Perfil de datos vigente** de la sucursal: el más reciente sin el prefijo `[OBSOLETO]`, primero en `/Sucursal/01_Cliente` y, para clientes históricos, en la carpeta de la sucursal.
2. Se hace una **copia** en la misma carpeta (`aaMMdd_Perfil_<empresa>_<sucursal>`) y en ella se cambian **solo los datos aprobados**. Cada celda cambiada lleva una nota: «Actualizado el … por … · antes: …». Todo lo demás del perfil se conserva, también lo que no está en el maestro (actividad, proceso, fechas preferidas, NOM-020, testigos).
3. El perfil anterior se renombra **`[OBSOLETO] …`**. No se borra.

Mientras se edita, la copia se llama `[EN PROCESO] …`; si algo falla a medias, se manda a la papelera y el perfil anterior sigue vigente.

En clientes **SIN RFC** (se distinguen por sucursal + razón social) no se acepta cambiar la razón social a la de otro cliente SIN RFC de la misma sucursal: ni al pedirlo en SEADB ni al aprobar en SEAOT.

**«Aprobar todos» / «Rechazar todos»:** cuando un cliente tiene varios cambios pendientes, SEAOT muestra estos botones arriba de la lista. Aprobar todos genera **un solo** perfil nuevo; aprobar uno por uno genera una copia por cada dato. Si alguno ya no aplica (por ejemplo, ya fue resuelto), se informa y los demás se aplican.

Si no hay carpeta, no hay perfil, el dato no aparece en el perfil (p. ej. asesor/consultor) o Drive falla, **la aprobación en el maestro se hace igual** y SEAOT lo indica arriba de la lista. Queda en `AUDITORIA` como `ACTUALIZAR_PERFIL_CLIENTE`.

### 3.5 PAIC — Portal de Asesores y Consultores

**Archivo:** `PAIC.html`
**Acceso:** Portal público con reCAPTCHA v3
**Función:** Portal externo para intermediarios y consultores que refieren clientes

#### Características

- Formulario de registro de estudios (1 estudio = 1 registro)
- Búsqueda de cliente existente por RFC para elegir la sucursal a actualizar (sin pre-llenado; ver 3.1)
- Subida de documentos con validación de tipo y tamaño
- Detección de cliente con expediente previo
- Integración con `recaptcha.js` para protección contra bots

---

## 4. Base de Datos (Google Sheets)

**ID del Spreadsheet:** `1MoScea4CYg0NCjvPjHqZwV0cKhrd2nxfW8LYhz_4pDo`

### 4.1 Hoja CLIENTES_MAESTRO

| # Col | Índice | Campo | Descripción |
|---|---|---|---|
| 1 | 0 | Fecha Registro | Fecha de alta del cliente |
| 2 | 1 | Razón Social | Nombre legal de la empresa |
| 3 | 2 | Sucursal | Nombre de la sucursal o planta |
| 4 | 3 | RFC | RFC de 13 caracteres |
| 5 | 4 | Representante Legal | Nombre del representante |
| 6 | 5 | Dirección Evaluación | Domicilio del servicio |
| 7 | 6 | Teléfono Empresa | Teléfono de contacto |
| 8 | 7 | Nombre Solicitante | Persona que registró |
| 9 | 8 | Correo Informe | Correo para envío de informes |
| 10 | 9 | Giro | Actividad económica |
| 11 | 10 | Registro Patronal | Número IMSS |
| 12 | 11 | Cap. Instalada | Capacidad instalada |
| 13 | 12 | Cap. Operación | Capacidad de operación |
| 14 | 13 | Días/Turnos/Horarios | Jornada laboral |
| 15 | 14 | Aplica NOM-020 | **En desuso:** ya no se escribe (ver nota) |
| 16 | 15 | Requiere PIPC | **En desuso:** ya no se escribe (ver nota) |
| 17 | 16 | Responsable | Responsable del área |
| 18 | 17 | Teléfono Responsable | Teléfono del responsable |
| 19 | 18 | Nombre Dirigido | Destinatario del informe |
| 20 | 19 | Puesto Dirigido | Cargo del destinatario |
| 21 | **20** | **Link Drive** | **URL de la carpeta en Drive** |
| 22 | 21 | Asesor/Consultor | Intermediario que refirió |

> **Importante:** El link de Drive está en el índice **20** (columna 21). Este índice es crítico para el funcionamiento de toda la cadena de búsqueda de carpetas.

> **Nota sobre NOM-020 y PIPC:** las preguntas de NOM-020 y Protección Civil del formulario existen sólo para que el cliente envíe desde su registro la documentación de ese servicio. No son datos del cliente: se reflejan en el perfil del registro, en los correos y en los documentos de su carpeta de Drive, pero ya no se guardan en `CLIENTES_MAESTRO`. Las columnas 15 y 16 se conservan vacías para no desplazar los índices siguientes (Link Drive y Asesor); los valores históricos que ya tengan no se modifican.

### 4.2 Hoja ORDENES_TRABAJO

> **Contrato inmutable:** el sistema usa exactamente las columnas A–Q existentes. El código no agrega, elimina, renombra ni reordena columnas y no migra información histórica. Las validaciones de código solamente comprueban que esa estructura ya exista.

| # Col | Índice | Campo | Descripción |
|---|---|---|---|
| 1 | 0 | Fecha | Fecha de creación de la OT |
| 2 | 1 | OT (Folio) | Identificador único |
| 3 | 2 | Tipo | OTA / OTB / OTC |
| 4 | 3 | Servicio NOM | Norma aplicada |
| 5 | 4 | Cliente | Razón social |
| 6 | 5 | Sucursal | Planta o sucursal |
| 7 | 6 | RFC | RFC del cliente |
| 8 | 7 | Personal Asignado | Técnico responsable |
| 9 | 8 | Fecha Visita | Fecha de visita de campo |
| 10 | 9 | Fecha Entrega Límite | Fecha máxima de entrega |
| 11 | 10 | Fecha Real Entrega | Fecha real de entrega |
| 12 | 11 | Estatus Externo | Estado visible en SEADB |
| 13 | **12** | **Link Drive** | **URL de la carpeta de la sucursal** |
| 14 | 13 | Observaciones | Notas adicionales |
| 15 | 14 | Fecha Pausa | Fecha en que se pausó la OT |
| 16 | 15 | Motivo Pausa | Motivo registrado para la pausa |
| 17 | 16 | Fecha Info Completa | Fecha de recepción de la información completa |

Los datos propios del expediente —número de informe, estatus interno y enlace del expediente— se almacenan en la hoja **INFORMES**, sin modificar la estructura A–Q de ORDENES_TRABAJO.

### 4.3 Hoja USUARIOS_AUTORIZADOS

| Campo | Tipo | Descripción |
|---|---|---|
| Email | Texto | Correo de Google del usuario |
| Nombre | Texto | Nombre completo |
| Rol | Texto | admin / operador / auxiliar_operador |
| Activo | Boolean | TRUE = activo, FALSE = bloqueado |
| Fecha Alta | Fecha | Fecha de registro |
| SEADB | Boolean | TRUE = acceso al dashboard |
| SEAOT | Boolean | TRUE = acceso a órdenes de trabajo |
| SEAINF | Boolean | TRUE = acceso a expedientes |
| Notas | Texto | Observaciones internas |

### 4.4 Hoja AUDITORIA

Registro automático de todos los cambios de estatus. Se crea automáticamente al primer cambio. Campos: Timestamp, Usuario, Acción, OT, Campo, Valor Anterior, Valor Nuevo.

Además del backend, el programa local EjecutivaEnvios escribe en esta hoja con la acción `CIERRE_POR_ENVIO_PYTHON` (campos `estatus_informe`, `estatus_externo` y `fecha_real_entrega`). Ver [Cierre automático por envío digital](#cierre-automático-por-envío-digital). Los encabezados deben conservar exactamente este orden: si cambian, el programa no escribe el cierre.

### 4.5 Hoja CLIENTES_ELIMINADOS

Se crea sola con la primera solicitud de baja (SEADB → Clientes). Guarda solicitudes y bajas aplicadas: ID, Fecha solicitud, Tipo (`DESACTIVAR`/`ELIMINAR`/`REACTIVAR`), Motivo, Detalle, RFC, Sucursal, Razón social, Se conserva (duplicado), Solicitó, Aprobó dirección, Fecha dirección, Aprobó operaciones, Fecha operaciones, Estatus (`PENDIENTE`, `DESACTIVADO`, `ELIMINADO`, `REACTIVADO`, `APLICADA`, `RECHAZADA`, `OBSOLETA`), Fecha aplicación, Rechazó, Baja reactivada (ID), Huella, Registro original (JSON con las 22 columnas) y Huella conservada (en duplicados). No se edita a mano salvo para restaurar un eliminado.

---

## 5. Estructura de Carpetas en Drive

**ID de Carpeta Raíz:** `1nHd-70uUeciClDm_3_pgbmqGF7II1lfQ`

```
/SEA_ROOT/
  /XTES000000TST — EMPRESA EJEMPLO SA DE CV/   ← una por RFC único
    /Matriz/                                      ← una por sucursal
      /01_Cliente/                                ← datos del cliente
      /02_Expediente_0001_EA-001_NOM035/          ← por OT+informe
        /1. ORDEN_TRABAJO/
        /2. HDC/
        /3. CROQUIS/
        /4. FOTOS/
        /5. INFORMES Y MEMORIAS/
        /6. INFORME PRELIMINAR/
    /Planta Norte/
      /02_Expediente_0002_.../
```

### Convenciones de nombres

| Elemento | Formato |
|---|---|
| Carpeta raíz del cliente | `{RFC} — {RAZON_SOCIAL_LIMPIA}` |
| Carpeta de sucursal | `{NOMBRE_SUCURSAL}` |
| Carpeta de expediente | `02_Expediente_{CONSECUTIVO}_{FOLIO_OT}_{NOM}` |
| Carpeta de expediente (serie OTC) | `02_Expediente_{FOLIO_OT}_{SERVICIO}` |

La función `cleanCompanyName()` elimina sufijos legales (SA DE CV, S.A., S.C., etc.) del nombre para mantener los nombres de carpeta cortos y legibles. La función `sanitizeFileName()` elimina caracteres especiales y trunca a 50 caracteres.

### Formatos de enlace Drive aceptados

`extractDriveFolderId_()` (y su espejo en SEAOT) extrae el ID de carpeta de cualquiera de estos formatos, y el sistema guarda siempre la forma canónica `https://drive.google.com/drive/folders/<id>`:

| Formato | Ejemplo |
|---|---|
| Canónico | `https://drive.google.com/drive/folders/<id>` |
| Legado `open?id=` | `https://drive.google.com/open?id=<id>` |
| Otros con parámetro `id=` | `uc?export=download&id=<id>`, `folderview#id=<id>` |
| ID suelto | `<id>` (mínimo 25 caracteres) |

Las filas históricas de CLIENTES con enlaces legados funcionan sin migración.

### Regla de identificación de la carpeta del cliente

Una carpeta de sucursal se acepta para un RFC+sucursal si el nombre de la carpeta coincide con la sucursal (normalizado con `sucursalComparable_()`: sin espacios al inicio ni al final, saneado con `sanitizeFileName()` y en minúsculas) **y** el nombre de su carpeta padre contiene el **RFC delimitado**: al inicio, como en la convención de SEAPD `{RFC} — {RAZON_SOCIAL}`, o en cualquier otra posición, como en una carpeta creada a mano tipo `RAZON SOCIAL (RFC)`. Un RFC incrustado dentro de otra palabra no cuenta.

El RFC es el único identificador aceptado, y es un dato obligatorio en todo registro. **Deliberadamente no se identifica por razón social**: dos clientes pueden tener nombres donde uno es prefijo del otro (caso real: `BODEGA CRUZ AZUL` y `BODEGA CRUZ AZUL DEL CENTRO`) y una carpeta sin RFC no puede probar por sí sola a cuál pertenece. Una carpeta cuyo nombre no lleve el RFC no será encontrada por el sistema — hay que renombrarla o registrar la sucursal desde SEAPD.

Límites de seguridad: nunca se crea nada en la carpeta raíz, nunca se cruza de sucursal, y la búsqueda directa en Drive sólo inspecciona los hijos directos de la raíz (carpetas anidadas más profundo sólo se alcanzan vía el Link Drive de la fila del cliente).

Los espacios al inicio o al final no cuentan: «BODEGA AURRERA EXPRESS MORELIA » y «BODEGA AURRERA EXPRESS MORELIA» son la misma sucursal, tanto en el nombre de la carpeta como en la columna Sucursal del maestro. Las carpetas nuevas se crean ya sin esos espacios.

Las carpetas del formato anterior (`AAMMDD_Empresa_Sucursal` suelta en la raíz) **no** se aceptan: hay que mover la carpeta dentro de `RFC - EMPRESA` y renombrarla con el nombre exacto de la sucursal. Así conserva su ID, su contenido y el Link Drive del maestro.

> ⚠️ Si un mismo RFC tiene **varias carpetas padre** en la raíz, el sistema toma la primera que contenga una subcarpeta con el nombre de la sucursal. Conviene mantener una sola carpeta por RFC para evitar ambigüedad.

---

## 6. API Backend — Referencia de Funciones

Todas las funciones del backend se invocan vía `google.script.run` desde el frontend, o directamente desde el editor de GAS para pruebas.

### 6.1 Fase 1 — Registro de Clientes

#### `fase1_RegistrarCliente(payload)`

Registra un nuevo cliente o actualiza datos existentes.

**Payload:**
```javascript
{
  action: 'registrarCliente',
  razon_social: 'EMPRESA SA DE CV',
  sucursal: 'Matriz',
  rfc: 'EMP010101AAA',
  representante_legal: 'Juan Pérez',
  direccion_evaluacion: 'Av. Principal 123, Puebla',
  telefono_empresa: '2221234567',
  nombre_solicitante: 'María García',
  correo_informe: 'informes@empresa.com',
  giro: 'Manufactura',
  aplica_nom020: 'si',    // 'si' | 'no'
  requiere_pipc: 'no',   // 'si' | 'no'
  // Opcionales:
  registro_patronal: 'IMSS-01234',
  capacidad_instalada: '500 ton',
  capacidad_operacion: '450 ton',
  dias_turnos_horarios: 'L-V 08:00-18:00',
  responsable: 'Ing. Seguridad',
  telefono_responsable: '2229876543',
  nombre_dirigido: 'Lic. Director',
  puesto_dirigido: 'Director General',
  _skipEmail: false   // true para pruebas (omite envío de correo)
}
```

**Respuesta exitosa:**
```javascript
{ success: true, linkDrive: 'https://drive.google.com/drive/folders/...' }
```

**Respuesta de error:**
```javascript
{ success: false, error: 'Descripción del error' }
```

---

### 6.2 Fase 2 — Órdenes de Trabajo

#### `fase2_BuscarClienteRFC(rfc)`

Busca un cliente por RFC y devuelve todas sus sucursales registradas.

**Respuesta exitosa:**
```javascript
{
  found: true,
  sucursales: [{
    razon_social: 'EMPRESA SA DE CV',
    sucursal: 'Matriz',
    rfc: 'EMP010101AAA',
    nombre_solicitante: 'María García',
    correo_informe: 'informes@empresa.com',
    telefono_empresa: '2221234567',
    representante_legal: 'Juan Pérez',
    link_drive_cliente: 'https://drive.google.com/drive/folders/...'
  }]
}
```

**No encontrado:**
```javascript
{ found: false }
```

---

#### `fase2_BuscarClienteNombre(nombreBuscado)`

Busca clientes por coincidencia parcial en razón social (mínimo 3 caracteres).

**Respuesta exitosa:**
```javascript
{
  found: true,
  resultados: [{
    razon_social: '...',
    sucursal: '...',
    rfc: '...',
    link_drive_cliente: '...'
    // ... mismos campos que buscarClienteRFC
  }]
}
```

---

#### `fase2_RegistrarOT(data)`

Crea una nueva Orden de Trabajo en ORDENES_TRABAJO.

**Payload:**
```javascript
{
  action: 'registrarOT',
  ot_folio: 'EA-2026-001',
  tipo_orden: 'OTA',           // 'OTA' | 'OTB' | 'OTC'
  nom_servicio: 'NOM-035-STPS',
  cliente_razon_social: 'EMPRESA SA DE CV',
  sucursal: 'Matriz',
  rfc: 'EMP010101AAA',
  personal_asignado: 'Ing. Técnico',
  fecha_visita: '2026-03-20',
  fecha_entrega_limite: '2026-03-27',
  link_drive_cliente: 'https://drive.google.com/drive/folders/...',
  observaciones: 'Sin observaciones'
}
```

**Respuesta:**
```javascript
{ success: true, message: 'OT Registrada correctamente' }
```

---

### 6.3 Fase 3 — Expedientes

#### `fase3_CrearExpediente(payload)`

Crea de forma idempotente la carpeta del expediente en Drive y registra el expediente en **INFORMES**. No altera la estructura de ORDENES_TRABAJO.

**Payload:**
```javascript
{
  action: 'createExpediente',
  data: {
    ot: 'EA-2026-001',
    nom: 'NOM035',
    numInforme: 'EA-2603-NOM035-0001',
    cliente: 'EMPRESA SA DE CV',
    sucursal: 'Matriz',
    rfc: 'EMP010101AAA',
    linkDrive: 'https://drive.google.com/drive/folders/...',
    fecha: '20/03/2026',
    entrega: '27/03/2026',
    tipoOrden: 'OTA',
    solicitante: 'María García',
    telefono: '2221234567',
    direccion: 'Av. Principal 123',
    responsable: 'Ing. Técnico',
    estatus: 'NO INICIADO'
  },
  files: [
    {
      content: '<base64>',   // contenido en Base64
      type: 'application/pdf',
      name: 'orden_trabajo.pdf',
      category: 'ORDEN_TRABAJO'  // ORDEN_TRABAJO|HOJAS_CAMPO|CROQUIS|FOTOS|INFORMES_MEMORIA|INF_PRELIMINAR|PERFIL_DATOS
    }
  ]
}
```

**Respuesta:**
```javascript
{
  success: true,
  url: 'https://drive.google.com/drive/folders/...',
  alreadyExists: false,
  uploadedFiles: 3,
  rejectedFiles: [] // puede contener archivos rechazados si los demás sí se guardaron
}
```

En la serie OTC, `numInforme` se omite: el backend lo rechaza si llega uno y usa la columna Tipo de la OT para decidir la serie.

La operación es idempotente por OT. Si el expediente ya existe, el backend reutiliza la carpeta registrada y carga únicamente los archivos recibidos que aún falten. Los archivos válidos no se pierden porque otro archivo sea rechazado; la interfaz muestra la advertencia y conserva el formulario para reemplazar los rechazados y reintentar sobre el mismo expediente.

---

#### `fase3_AddFilesToExpediente(payload)`

Agrega archivos a un expediente existente. La carpeta autorizada siempre se obtiene del registro de la OT en **INFORMES**. Si el cliente envía `expedienteUrl`, su ID debe coincidir con ese registro; una URL de otro expediente se rechaza antes de escribir en Drive.

**Payload:**
```javascript
{
  ot: 'EA-2026-001',
  expedienteUrl: 'https://drive.google.com/drive/folders/...',
  files: [ /* igual que en createExpediente */ ]
}
```

---

### 6.4 Funciones Internas (Safe)

Estas funciones son invocadas desde `doPost()` después de validar autenticación:

| Función | Descripción |
|---|---|
| `getOrdenesSafe_()` | Devuelve todas las OTs activas (excluye FINALIZADO/CANCELADO) |
| `getConsecutivoSafe_(params)` | Genera el siguiente número de informe consecutivo |
| `updateEstatusSafe_(data, usuario)` | Actualiza el estatus externo de una OT |
| `updateEstatusInformeSafe_(data, usuario)` | Actualiza el estatus interno del informe |
| `listarOTsGestion_()` | Listado de OTs para SEAOT, con las acciones permitidas para cada una (sólo lectura) |
| `cancelarOT_(data, usuario)` | Cancela una OT: `{ ot, motivo }` |
| `verificarFolioOT_(data)` | Indica si una OT se puede imprimir o enviar: `{ folio, rfc, cliente, sucursal, servicio }` → `{ permitido, motivo, mensaje }` |
| `reprogramarOT_(data, usuario)` | Reprograma la visita y recalcula la fecha límite: `{ ot, fechaVisita: 'yyyy-MM-dd', motivo }` |

---

## 7. Autenticación y Seguridad

### 7.1 Modos de autenticación

| Modo | Descripción | Usado por |
|---|---|---|
| `GOOGLE` | Requiere `id_token` válido + usuario en whitelist | Módulos internos |
| `RECAPTCHA` | Requiere `recaptcha_token` válido (score ≥ 0.5, acción `sea_portal_submit` y, si se define la Script Property `RECAPTCHA_HOSTNAMES`, un dominio permitido) | Portales públicos |
| `EITHER` | Acepta Google Auth o reCAPTCHA | `buscarClienteRFC` (con reCAPTCHA sólo devuelve la vista pública enmascarada) |

### 7.2 Tabla de modos por acción

| Acción | Modo | Módulo |
|---|---|---|
| `registrarCliente` | RECAPTCHA | SEAPD / PAIC |
| `buscarClienteRFC` | EITHER | SEAOT (ficha completa) / PAIC, SEAPD (vista pública) |
| `buscarClienteNombre` | GOOGLE | SEAOT |
| `getCambiosPendientes` | GOOGLE | SEAOT |
| `resolverCambioPendiente` | GOOGLE | SEAOT |
| `registrarOT` | GOOGLE | SEAOT |
| `resolverCarpetaCliente` | GOOGLE | SEAOT |
| `listarOTsGestion` | GOOGLE | SEAOT |
| `cancelarOT` | GOOGLE | SEAOT |
| `reprogramarOT` | GOOGLE | SEAOT |
| `verificarFolioOT` | GOOGLE | SEAOT |
| `getOrdenes` | GOOGLE | SEAINF |
| `getConsecutivo` | GOOGLE | SEAINF |
| `createExpediente` | GOOGLE | SEAINF |
| `addFilesToExpediente` | GOOGLE | SEAINF |
| `updateEstatusInforme` | GOOGLE | SEAINF |
| `getTablero` | GOOGLE | SEADB |
| `getInformesEnviados` | GOOGLE | SEADB |
| `updateEstatus` | GOOGLE | SEADB |
| `updateResponsable` | GOOGLE | SEADB |
| `listarClientesBajas` | GOOGLE | SEADB |
| `solicitarBajaCliente` | GOOGLE | SEADB |
| `solicitarReactivacionCliente` | GOOGLE | SEADB |
| `resolverBajaCliente` | GOOGLE | SEADB (solo cuentas de dirección u operaciones) |
| `verificarAcceso` | GOOGLE | Todos los internos |

### 7.3 Archivos de autenticación frontend

**`auth.js`** — Para módulos internos (SEAPD, SEAOT, SEAINF, SEADB, index.html)
- Gestiona el flujo OAuth 2.0 de Google
- Almacena el `id_token` en `sessionStorage`
- Refresca el token automáticamente 60 segundos antes de expirar
- Muestra overlay de login animado si el usuario no está autenticado
- Verifica que el usuario esté en la whitelist llamando a `verificarAcceso`

**`recaptcha.js`** — Para portales públicos (PAIC, SEAPD)
- Genera token invisible reCAPTCHA v3 por cada solicitud
- Inyecta el token en los headers de cada petición fetch
- `siteKey` en el frontend; `secretKey` en GAS Script Properties (nunca en el código)

### 7.4 Validación de archivos

El backend valida todos los archivos subidos antes de guardarlos en Drive:

- Tipos permitidos: PDF, JPG/JPEG, PNG, HEIC/HEIF, XLS/XLSX, DOC/DOCX, ZIP/RAR, DWG/DXF y MP4/MOV.
- Tamaño máximo: 50 MB por archivo.
- Los nombres se sanitizan conservando la extensión y los guiones, con un máximo de 180 caracteres.
- Si un nombre ya existe con contenido distinto, se crea una versión `(v2)`, `(v3)`, etc.; los reintentos idénticos no duplican el archivo.
- Cuando un envío mezcla archivos válidos y rechazados, se guardan los válidos y la respuesta enumera los rechazados. SEAINF muestra la advertencia y conserva el formulario para completar el mismo expediente.

---

## 8. Configuración e Instalación

### 8.1 Prerrequisitos

- Cuenta de Google Workspace (dominio `ejecutivambiental.com`)
- Acceso al Spreadsheet principal
- Acceso a la carpeta raíz en Drive
- Editor de Google Apps Script (script.google.com)

### 8.2 Configuración inicial (una sola vez)

**Paso 1: Configurar Script Properties en GAS**

En el editor de GAS → Proyecto → Propiedades del proyecto → Propiedades de script:

```
GOOGLE_CLIENT_ID     = 407541868250-5pbtl3me85quu1nl38b1c57ebi3nn9a6.apps.googleusercontent.com
RECAPTCHA_SECRET_KEY = <clave secreta de reCAPTCHA v3>
```

**Paso 2: Crear hojas del Spreadsheet**

```javascript
// En el editor GAS, ejecutar una sola vez:
setupSheets()
```

Esto crea las hojas `CLIENTES_MAESTRO`, `ORDENES_TRABAJO`, `USUARIOS_AUTORIZADOS` y `AUDITORIA` si no existen.

**Paso 3: Crear usuarios autorizados**

```javascript
// En el editor GAS, ejecutar una sola vez:
crearHojaUsuarios()
```

Esto crea la hoja `USUARIOS_AUTORIZADOS` con los 4 usuarios iniciales. Después puedes agregar/editar usuarios directamente en la hoja.

**Paso 4: Configurar respaldo automático**

```javascript
// En el editor GAS, ejecutar una sola vez:
configurarTriggerRespaldo()
```

Configura el trigger para ejecutar `crearRespaldoSemanal()` cada lunes a las 3:00 AM GMT-6.

### 8.3 Actualizar IDs en CONFIG

Si se cambia el Spreadsheet o la carpeta raíz en Drive, actualizar en `BACKEND_FIXES.gs`:

```javascript
const CONFIG = {
  SPREADSHEET_ID: 'nuevo_id_del_spreadsheet',
  FOLDER_ID:      'nuevo_id_de_la_carpeta_raiz',
  // ...
};
```

### 8.4 Desplegar como Web App

En el editor GAS → Implementar → Nueva implementación → Aplicación web:
- Ejecutar como: `Yo (ejecutiva@gmail.com)`
- Quién tiene acceso: `Cualquier usuario`

Copiar la URL de la implementación y usarla como endpoint en el frontend.

### 8.5 Actualizar un despliegue existente (IMPORTANTE)

Los archivos `.gs` de este repositorio **NO se despliegan solos**: GitHub Pages publica automáticamente los HTML al hacer merge, pero el backend de Apps Script debe actualizarse a mano. Si el frontend estrena una acción nueva (p. ej. `resolverCarpetaCliente`) y el backend desplegado es viejo, el servidor responde `AUTH_REQUIRED / "Acción no autorizada."`.

**Siempre publicar desde `main`, después de integrar el PR.** Nunca copies el `.gs` de una rama o de un PR abierto: cada publicación reemplaza el archivo completo, y lo que no esté en `main` se borra de producción. Si hay varios PR con cambios al backend, intégralos todos antes de publicar.

> Caso real (7 dic 2026): se publicó el backend de "Bajas de clientes" desde `main` mientras el PR de notificaciones@ seguía abierto. La publicación borró los correos desde notificaciones@ y la copia a calidad@, y un registro PAIC salió sin ellos.

| En el repositorio | En Apps Script (proyecto API_CENTRAL) |
|---|---|
| `BACKEND_FIXES.gs` | `API_Central.gs` |
| `TESTS_BACKEND.gs` | `TEST_BACKE.gs` |

Pasos para actualizar sin romper los frontends:

1. Copiar el contenido de `BACKEND_FIXES.gs` y `TESTS_BACKEND.gs` **de `main`** al editor de Apps Script y guardar. Antes de pegar, confirmar que lo publicado no tiene funciones que falten en `main` (buscar con Ctrl+F alguna función reciente). Si falta algo, detenerse: hay un PR sin integrar.
2. Ejecutar `runUnitTests` y confirmar `0 FAIL`.
3. Ir a **Implementar → Administrar implementaciones → ✏️ (editar) → Versión: Nueva versión → Implementar**.

⚠️ Usar **"Nueva versión" sobre la implementación existente**, NUNCA "Nueva implementación": una implementación nueva genera otra URL `/exec` y todos los frontends (SEAPD, SEAOT, SEAINF, SEADB) dejarían de apuntar al backend.

> **Serie OTC:** desplegar el backend antes de publicar los HTML. Un backend anterior no conoce la serie OTC; SEAOT lo detecta, avisa y no propone folio, y ese backend tampoco crea expedientes sin número.


### 8.6 Envío de la OT desde operaciones@ (SEAOT → "✉️ Enviar OT")

SEAOT ya no abre el cliente de correo de la computadora (`mailto:`). El botón **✉️ Enviar OT**:

1. Revisa la revisión de contrato, la cronología y que la OT esté registrada (no cancelada, mismo cliente y servicio, serie OT/OTB/OTC con 4 dígitos).
2. Genera el PDF por código (html2canvas + jsPDF) con el mismo diseño de impresión, en **una hoja A4**. Si no cabe, lo reduce y lo avisa ("reducido al 97 %").
3. Abre la ventana de preverificación: **De** (fijo), **Para** (correos del cliente separados por coma, editables solo para este envío), **CC** (copias internas fijas y campo para adicionales), **Asunto**, PDF adjunto y vista previa del mensaje.
4. Al confirmar, el Apps Script guarda el PDF en Drive (carpeta de la sucursal → `ORDENES DE TRABAJO`), envía el correo con `GmailApp.sendEmail` desde `operaciones@ejecutivambiental.com` y registra el envío en la hoja **ENVIOS_OT**. Ese mismo PDF se descarga en la computadora como `OT_{folio}_{razón social}.pdf`.

Configuración en `BACKEND_FIXES.gs` → `CONFIG.ENVIO_OT` (remitente, nombre visible, replyTo, copias fijas, subcarpeta de Drive).

**Hoja ENVIOS_OT** (se crea sola): una fila por intento con fecha, folio, tipo (ENVÍO / REENVÍO / PRUEBA), cliente, sucursal, RFC, servicio, remitente, Para, CC, usuario, liga del PDF, estatus (`Enviando` / `Enviada` / `Error de envío`), motivo del reenvío, detalle del error e identificador del intento. `Enviando` se escribe antes de llamar a Gmail: si una fila se queda así, el correo pudo haber salido y la OT solo se vuelve a mandar con **Reenviar** (revisa antes "Enviados" de operaciones@). Los reintentos desde la misma ventana usan el mismo intento, y el servidor no vuelve a mandar uno que ya salió. `ORDENES_TRABAJO` no se modifica.

**Reglas:** una OT con estatus `Enviada` solo se vuelve a mandar marcando **Reenviar** y escribiendo el motivo. Un `Error de envío` se puede reintentar. Si se marca "Actualizar también en el perfil del cliente", el correo nuevo va a **Cambios pendientes**; nunca se escribe directo en `CLIENTES_MAESTRO`. El aviso de la NOM-081 solo aparece en el correo cuando la OT incluye esa norma.

**Folios de prueba:** `PRUEBA-0001`, `PRUEBA-0002`… no se registran ni consumen folios, no aparecen en el tablero, llevan `[PRUEBA]` en el asunto, su PDF va a `_PRUEBAS_ENVIO_OT` en la carpeta raíz y el servidor solo permite destinatarios `@ejecutivambiental.com`.

#### Pasos manuales (una sola vez)

1. **"Enviar como" en la cuenta dueña del script** (la de "Ejecutar como: Yo"): Gmail → ⚙️ → *Ver toda la configuración* → *Cuentas e importación* → *Enviar como* → *Añadir otra dirección de correo*. Nombre `Ejecutiva Ambiental - Operaciones`, dirección `operaciones@ejecutivambiental.com`; **desmarcar** "Tratar como alias"; servidor SMTP del correo del dominio (hoy Titan: `smtp.titan.email`, puerto 587 TLS; usuario = la dirección completa y su contraseña). Confirmar con el código que llega a operaciones@. Si falta este paso, SEAOT muestra "no tiene dado de alta … como Enviar como" y no envía nada.
2. Copiar `BACKEND_FIXES.gs` y `TESTS_BACKEND.gs` al editor, ejecutar `runUnitTests` (0 FAIL) y publicar **Nueva versión** sobre la implementación existente (ver 8.5). Debe seguir en *Ejecutar como: Yo* y *Cualquier usuario*.
3. Al ejecutar por primera vez, aceptar los permisos que pida Google (Gmail, Drive y Hojas de cálculo; el script ya los usaba).

#### Prueba de punta a punta

1. En SEAOT cargar un cliente real, elegir servicio, completar la revisión de contrato y escribir el folio `PRUEBA-0001` (sin registrar).
2. **✉️ Enviar OT** → revisar la ventana: De = operaciones@, CC fijas visibles, asunto con `[PRUEBA]`, abrir el PDF (una hoja A4) y escanear el QR (debe abrir WhatsApp de Atención a Clientes, 56 5282 1561, con el folio de la OT ya escrito).
3. Escribir en Para un correo del cliente → el botón se bloquea ("solo correos @ejecutivambiental.com"). Cambiarlo por un correo interno → **Confirmar y enviar**.
4. Verificar: correo recibido **de operaciones@** con el PDF adjunto de una hoja; copia en `_PRUEBAS_ENVIO_OT/ORDENES DE TRABAJO`; PDF descargado; fila en **ENVIOS_OT** con estatus `Enviada`.
5. Volver a dar **✉️ Enviar OT** con el mismo folio → aparece "ya se envió" y el botón queda bloqueado hasta marcar **Reenviar** y escribir el motivo. Cancelar.
6. Comparar el PDF descargado con el de **🖨️ Imprimir** del mismo formulario.

---

### 8.7 Correos automáticos desde notificaciones@

Los acuses, avisos internos y alertas salen de `notificaciones@ejecutivambiental.com` (nombre visible "Ejecutiva Ambiental"). Al contestar, la respuesta va a `direccion.general@`, `operaciones@` y `aclientes@`. Configuración en `BACKEND_FIXES.gs` → `CONFIG.NOTIFICACIONES` y `CONFIG.EMAIL_CALIDAD`.

| Correo | Destinatarios |
|---|---|
| Acuse de registro PAIC | El asesor |
| Confirmación de registro SEAPD | El cliente |
| Aviso de solicitud de cambio de datos | El correo registrado del cliente |
| Nuevo registro PAIC / SEAPD | Equipo (`EMAIL_TO`) + `calidad@` |
| Cambios de cliente por aprobar | Equipo (`EMAIL_TO`) |
| OT cancelada o reprogramada | Equipo (`EMAIL_TO`) + `calidad@` |
| Aprobación pendiente de baja de cliente (SEADB) | Aprobadores que faltan (dirección / operaciones) |
| Modificación de cliente por aprobar (SEADB) | Equipo (`EMAIL_TO`) |
| Alerta de usuario desactivado / Error crítico | `direccion.general@` |

**No cambian:** la OT al cliente (sigue saliendo de `operaciones@`, ver 8.6), el código del Portal de Clientes (`PORTAL/`) y los avisos de respaldo (`RESPALDO.gs`), que son proyectos aparte.

**Si el alias no está configurado** o Gmail rechaza el envío con él, el correo sale como antes (desde la cuenta dueña del script, sin "Responder a") y queda una nota en el registro de ejecuciones. Nunca se pierde un aviso por esta causa.

#### Configuración (hecha en diciembre de 2026)

El correo del dominio está en **Titan Email** (administrado desde HostGator), no en cPanel.

1. **Buzón** `notificaciones@ejecutivambiental.com` en Titan → Cuentas de correo (activo).
2. **Reenvío** (Webmail de Titan → Configuración → Reenviando): todo lo que entra a `notificaciones@` se reenvía a `direccion.general@` y se guarda copia en el buzón. El plan gratuito de Titan permite un solo destino, así que los rebotes (correos mal escritos que no se entregan) llegan a Dirección.
3. **"Enviar como"** en la cuenta dueña del script: `Ejecutiva Ambiental <notificaciones@ejecutivambiental.com>`, SMTP `smtp.titan.email`, puerto 587 con TLS, usuario = la dirección completa; **no** es la dirección predeterminada.
4. **Entregabilidad** (Titan → configuración del dominio / Reputación del correo): MX, SPF y DKIM verificados.
5. Copiar `BACKEND_FIXES.gs` al editor, ejecutar `runUnitTests` (0 FAIL) y publicar **Nueva versión** (ver 8.5).

Si se cambia la contraseña del buzón en Titan, hay que actualizarla también en Gmail → "Enviar como" → editar información; mientras tanto los correos salen desde la cuenta dueña del script.

#### Prueba

Ejecutar `probarCorreosRegistro('tu-correo@ejecutivambiental.com')` desde el editor: debe llegar **de** `notificaciones@` y, al dar "Responder", aparecer las tres direcciones del equipo. Estos correos de prueba no van a `calidad@` ni al equipo.

## 9. Sistema de Respaldos

**Archivo:** `RESPALDO.gs`

### 9.1 Configuración

| Parámetro | Valor |
|---|---|
| Frecuencia | Semanal (lunes 3:00 AM GMT-6) |
| Retención | 12 copias (≈ 3 meses) |
| Notificaciones | Email en éxito y falla |

### 9.2 Funciones disponibles

| Función | Descripción |
|---|---|
| `configurarTriggerRespaldo()` | Crea el trigger automático (ejecutar una vez) |
| `crearRespaldoSemanal()` | Ejecuta el respaldo manualmente |
| `crearCarpetaRespaldos()` | Crea la estructura de carpetas para respaldos |
| `verificarEstadoRespaldos()` | Muestra el estado actual de los respaldos |

### 9.3 Ejecutar respaldo manual

```javascript
// En el editor GAS:
crearRespaldoSemanal()
```

El respaldo crea una copia del Spreadsheet en la carpeta de respaldos con formato:
`SEA_Respaldo_YYYY-MM-DD_HH-mm`

Cuando se supera el máximo de 12 copias, el respaldo más antiguo se mueve automáticamente a la papelera.

---

## 10. Gestión de Usuarios

### 10.1 Agregar un usuario nuevo

1. Abrir el Spreadsheet principal
2. Ir a la hoja `USUARIOS_AUTORIZADOS`
3. Agregar una fila con:
   - Email: correo de Google del usuario
   - Nombre: nombre completo
   - Rol: `admin`, `operador` o `auxiliar_operador`
   - Activo: `TRUE`
   - Fecha Alta: fecha de hoy
   - SEADB, SEAOT, SEAINF: `TRUE` para dar acceso, `FALSE` para restringir

> El sistema actualiza los permisos en un máximo de 10 minutos (cache de GAS).

### 10.2 Desactivar un usuario

Cambiar la celda `Activo` de `TRUE` a `FALSE`. El sistema bloqueará el acceso en la próxima solicitud y enviará una alerta al correo de dirección general si el usuario intenta acceder.

### 10.3 Roles disponibles

| Rol | Descripción |
|---|---|
| `admin` | Acceso completo, puede gestionar usuarios |
| `operador` | Acceso a módulos asignados (SEADB, SEAOT, SEAINF) |
| `auxiliar_operador` | Acceso limitado a módulos específicos |

### 10.4 Usuarios iniciales del sistema

| Email | Nombre | Rol |
|---|---|---|
| `eduwin.ejecutiva@gmail.com` | Administrador | admin |
| `aclientes.ejecutiva@gmail.com` | Operador A Clientes | operador |
| `operaciones.ejecutivamx@gmail.com` | Operador Operaciones | operador |
| `calidad.ejecutivamx@gmail.com` | Aux. Operador Calidad | auxiliar_operador |

> Las bajas de clientes no dependen del rol: las aprueban las cuentas de dirección y operaciones definidas en `SEA_APROBADOR_DIRECCION` / `SEA_APROBADOR_OPERACIONES` (ver SEADB → «Clientes»).

---

## 11. Pruebas Automatizadas

**Archivo:** `TESTS_BACKEND.gs`

### 11.1 Tipos de prueba

| Tipo | Descripción |
|---|---|
| Unitarias | 101 comprobaciones de lógica pura, sin Drive ni Sheets |
| E2E | Pruebas completas contra recursos exclusivos de staging |
| Correo | Prueba manual de envío; no forma parte del runner E2E |

### 11.2 Seguridad obligatoria para E2E

Las E2E se niegan a comenzar si no existen estas Script Properties:

| Propiedad | Valor |
|---|---|
| `SEA_E2E_ENABLED` | `TRUE` |
| `SEA_TEST_SPREADSHEET_ID` | ID de una copia de staging del Spreadsheet |
| `SEA_TEST_FOLDER_ID` | ID de una carpeta raíz exclusiva de staging |

El Spreadsheet de staging debe conservar los contratos `CLIENTES_MAESTRO` A–V, `ORDENES_TRABAJO` A–Q e `INFORMES` A–Q. El runner aborta si falta una hoja, si el ancho es menor o si alguno de los IDs de staging coincide con producción.

> Las E2E nunca deben apuntar al Spreadsheet ni a la carpeta Drive productivos. `runUnitTests()` no requiere ninguna propiedad de staging y no produce efectos secundarios.

### 11.3 Pruebas E2E disponibles

| ID | Módulo | Descripción |
|---|---|---|
| E01 | SEAPD | Registro de cliente, `01_Cliente`, carpeta Drive y fila CLIENTES |
| E02 | SEAOT | Búsqueda por RFC y creación de OT |
| E03 | SEAINF | Creación completa del expediente y sus seis subcarpetas |
| E04 | SEAOT | Búsqueda positiva por nombre |
| E05 | SEAOT | RFC inexistente |
| E06 | SEAOT | Validación de nombre demasiado corto |
| E07 | SEAOT | Registro de OT tipo OTB |
| E08 | SEADB | Cambio de estatus externo y fecha real |
| E09 | SEAINF | Cambio de estatus interno |
| E10 | SEAINF | Reintento idempotente: misma URL, mismo archivo omitido y una sola fila INFORMES |
| E11 | Drive | Mismo nombre con contenido distinto crea `(v2)` conservando el original |
| E12 | Seguridad | Una URL perteneciente a otra OT no recibe archivos |
| E13 | SEAINF | Lote parcial guarda válidos y reporta el rechazado |
| E14 | SEAOT | Cliente histórico sin enlace se resuelve sin escribir la celda |
| E15 | Seguridad | RFC+sucursal inexistentes no crean carpeta ni fila INFORMES |
| E16 | SEAOT | Cliente sin carpeta bloquea la OT; enlace legado y resolución server-side la aceptan con link canónico |
| E17 | Drive | Expediente legado de cuatro subcarpetas se completa a seis sin duplicados |
| E18 | Drive | Carpeta manual con el RFC fuera del prefijo se resuelve por fila con link legado y por búsqueda en raíz; otro RFC no puede adoptarla |
| E19 | SEAOT/SEAINF | Serie OTC: rechaza NOM y número de informe; crea el expediente sin número, nombrado por el folio, y la OT sale de pendientes |

### 11.4 Cómo ejecutar

**Solo unitarias, sin efectos secundarios:**

1. Seleccionar `runUnitTests`.
2. Ejecutar y revisar el registro: el resultado esperado es `101 PASS | 0 FAIL`.

**E2E completas, únicamente después de configurar staging:**

1. Confirmar las tres Script Properties de staging.
2. Seleccionar `runE2ETests`.
3. Ejecutar y revisar los resultados E01–E19.
4. El runner realiza limpieza previa y final. Elimina filas de prueba en CLIENTES, ORDENES, INFORMES y AUDITORIA, y envía sus carpetas de staging —incluida `01_Cliente`— a la papelera.

Cada `runTest_E01` … `runTest_E19` vuelve a comprobar el guard de staging cuando se ejecuta individualmente.

**Pruebas locales con Node (carpeta `tests/`):** `node --test tests/*.test.cjs`. Usan un simulador de Apps Script (`tests/gas-simulador.cjs`) y, las de pantallas, Playwright con Chromium; no tocan hojas ni correos reales. Incluyen `bajas-cliente.test.cjs` (reglas de doble aprobación en el servidor), `modificacion-cliente.test.cjs` (modificaciones desde SEADB), `perfil-actualizado.test.cjs` (copia del Perfil de datos al aprobar), `seaot-cambios.test.cjs` (Cambios pendientes en SEAOT) y `seadb-clientes.test.cjs` (pestaña Clientes contra el servidor simulado).

### 11.5 Datos reservados para pruebas

| Dato | Valor principal |
|---|---|
| RFC | `XTES000000TST` (auxiliares: `HIST000000TST`, `MISS000000TST`, `MANU000000TST`) |
| Folios | `TEST-E2E-001`, `TEST-E2E-002`, auxiliares `TEST-E2E-*` y `OTC-TEST-E2E-001` (serie OTC) |
| Sucursal | `Sucursal Test E2E` (auxiliares: `Sucursal Histórica E2E`, `Sucursal Manual E2E`) |
| Empresa | `EMPRESA TEST E2E SA DE CV` (E18 usa `CLIENTE MANUAL E2E SA DE CV`) |

### 11.6 Verificaciones manuales previas al despliegue

Estas comprobaciones son de solo lectura salvo la prueba de humo, que debe realizarse exclusivamente en staging:

- Inventariar filas de CLIENTES cuyo Link Drive no contenga `/folders/`.
- Comparar nombres de sucursal en Drive con la normalización de `sanitizeFileName()`.
- Confirmar que ORDENES_TRABAJO e INFORMES llegan como mínimo hasta la columna Q y que INFORMES existe.
- Probar en staging un MP4 real de teléfono cercano al límite permitido.
- Cronometrar en staging el alta de una OT histórica sin enlace para establecer una línea base de rendimiento.

Poblar enlaces históricos o renombrar carpetas sería una migración separada y no forma parte de este PR.

---

## 12. Solución de Problemas

### Error: "No existe una carpeta exacta para este RFC y sucursal" / "No se encontró una carpeta exacta para el RFC y la sucursal"

**Causa:** Este mensaje ahora sólo aparece cuando la carpeta genuinamente no se encontró: el cliente/sucursal no está registrado en SEAPD y tampoco existe en Drive una carpeta identificable por RFC o razón social (ver la regla en §5). Los enlaces legados (`open?id=`), las carpetas manuales con la razón social en el nombre y los errores temporales o de despliegue ya no producen este mensaje.

**Solución:**
1. Verificar en SEAPD que exista el RFC con la sucursal correcta (nombre de sucursal igual al de la carpeta en Drive, salvo caracteres especiales).
2. Si la carpeta existe pero fue creada a mano, confirmar que el nombre de la carpeta padre contenga el RFC y que la sucursal sea una subcarpeta con ese nombre exacto (el sistema espera `{RFC} — {RAZON}/{SUCURSAL}/`, no una carpeta plana que junte ambos).
3. No editar, insertar ni reordenar columnas manualmente en el Excel productivo.
4. El backend detiene la operación; no crea expedientes en otra sucursal ni en la raíz.

---

### Error: "El servidor de la Base Maestra está desactualizado…" (SEAOT)

**Causa:** El frontend publicado en GitHub Pages usa una acción (p. ej. `resolverCarpetaCliente`) que el despliegue de Apps Script aún no incluye. El servidor responde `AUTH_REQUIRED / "Acción no autorizada."`.

**Solución:** Seguir el runbook de §8.5: pegar el `BACKEND_FIXES.gs` actual en el editor de Apps Script, correr `runUnitTests`, y publicar **Nueva versión** sobre la implementación existente (misma URL `/exec`).

---

### Error: "Error temporal al validar la carpeta del cliente…" (SEAOT)

**Causa:** Fallo transitorio: red, respuesta malformada, o el candado de escritura del servidor (15 s) estaba ocupado.

**Solución:** Reintentar después de unos segundos. Si persiste, revisar la pestaña Network del navegador y las ejecuciones recientes en el editor de Apps Script.

---

### Error: "OT no encontrada" al crear expediente

**Causa:** El folio de la OT enviado por SEAINF no coincide con ninguna fila en ORDENES_TRABAJO.

**Solución:**
1. Verificar que el folio esté escrito exactamente igual (mayúsculas, sin espacios extra)
2. Refrescar la lista de OTs en SEAINF (salir y volver a entrar)

---

### Error: "Token rechazado: aud=..."

**Causa:** El `id_token` de Google fue emitido para una aplicación diferente.

**Solución:**
1. Verificar que `GOOGLE_CLIENT_ID` en Script Properties coincida con el Client ID en `auth.js`
2. Limpiar el `sessionStorage` del navegador y volver a autenticar

---

### El usuario no puede acceder aunque está en la lista

**Causa:** El cache de GAS (10 minutos) aún tiene los permisos anteriores.

**Solución:** Esperar hasta 10 minutos o limpiar la cache del script:
```javascript
// En el editor GAS:
CacheService.getScriptCache().removeAll([]);
```

---

### Error al enviar correo: "Límite de cuota excedido"

**Causa:** Google Apps Script tiene un límite de 100 correos/día para cuentas gratuitas.

**Solución:**
- Con Google Workspace Business: 1,500 correos/día
- Verificar cuota en: GAS → Ver → Cuotas

---

### El test falla con "Error cleanup carpeta raíz"

**Causa:** La carpeta de prueba en Drive ya fue eliminada en una ejecución anterior.

**Solución:** Es un error no crítico. El test de limpieza intenta borrar lo que puede. Si persiste, buscar y eliminar manualmente carpetas con `XTES000000TST` en el nombre dentro de la carpeta raíz de Drive.

---

## 13. Glosario

| Término | Definición |
|---|---|
| **OT** | Orden de Trabajo |
| **OTA** | Orden de Trabajo Ambiental (estudio en campo) |
| **OTB** | Orden de Trabajo de Brigada |
| **OTC** | Orden de servicios complementarios, sin número de informe |
| **RFC** | Registro Federal de Contribuyentes |
| **HDC** | Hoja de Campo |
| **PIPC** | Programa Interno de Protección Civil |
| **NOM** | Norma Oficial Mexicana |
| **GAS** | Google Apps Script |
| **CLIENTES_MAESTRO** | Hoja de Google Sheets con el registro maestro de clientes |
| **ORDENES_TRABAJO** | Hoja de Google Sheets con todas las OTs |
| **Expediente** | Carpeta en Drive con todos los documentos de una OT |
| **Sucursal** | Planta o ubicación de un cliente (un RFC puede tener varias) |
| **Folio** | Identificador único de una OT o informe |
| **Consecutivo** | Número secuencial del informe (ej. 0042) |
| **Semáforo** | Indicador visual de color en SEADB según urgencia |
| **Whitelist** | Lista de usuarios autorizados en `USUARIOS_AUTORIZADOS` |
| **reCAPTCHA** | Sistema de verificación anti-bots de Google |
| **JWT** | JSON Web Token (formato del `id_token` de Google) |
| **PAIC** | Portal para Asesores, Intermediarios y Consultores |
| **SEADB** | Módulo Dashboard de SEA |
| **SEAOT** | Módulo de Órdenes de Trabajo de SEA |
| **SEAINF** | Módulo de Informes/Expedientes de SEA |
| **SEAPD** | Módulo de Perfil/Datos del cliente de SEA |

---

*Sistema SEA v3.0 — Ejecutiva Ambiental — Última actualización: Marzo 2026*
