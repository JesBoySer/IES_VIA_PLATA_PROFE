/**
 * ============================================================================
 *  DESIDERATA Y HORARIOS · IES Vía de la Plata
 *  Backend Google Apps Script
 * ----------------------------------------------------------------------------
 *  Cambios respecto a la versión anterior:
 *   - Cada actividad de ACTIVIDADES pasa a tener su PROPIA COLUMNA en la hoja,
 *     con valor exclusivo "Sí" / "No" (permite filtrar/autofiltro nativo de
 *     Sheets por actividad, algo imposible con una columna de texto libre).
 *   - Las cabeceras se generan dinámicamente a partir de ACTIVIDADES y se
 *     reconcilian automáticamente si la lista de actividades cambia
 *     (ensureHeaders añade columnas nuevas al final sin romper filas ya
 *     guardadas).
 *   - Cada doPost/doGet hace UNA sola lectura y UNA sola escritura de rango
 *     (getRange/getValues/setValues) en vez de múltiples llamadas sueltas,
 *     para minimizar cuota y tiempo de respuesta de SpreadsheetApp.
 * ============================================================================
 */

const SHEET_NAME = 'Desiderata';

/**
 * Fuente de verdad de actividades. DEBE mantenerse sincronizada con
 * actividades.json del frontend (mismo id, mismo nombre). Como Apps Script
 * no puede leer directamente un fichero del repositorio de GitHub Pages sin
 * una llamada de red adicional (UrlFetchApp) en cada ejecución -algo que
 * penaliza el tiempo de respuesta-, se mantiene aquí como constante local.
 * Si añades/quitas actividades en el JSON, replica el cambio aquí.
 */
const ACTIVIDADES = [
  { id: 'guard_recreo',         nombre: 'Guardias de recreo' },
  { id: 'proyectos',            nombre: 'Proyectos centro (1 hora)' },
  { id: 'erasmus_actividades',  nombre: 'Proyecto Erasmus+ (participación Actividades)' },
  { id: 'erasmus_viajar',       nombre: 'Proyecto Erasmus+ (participación en Viajes)' },
  { id: 'biblioteca',           nombre: 'Biblioteca' },
  { id: 'deportivas',           nombre: 'Actividades deportivas del centro' }
];

// Mapas auxiliares id <-> nombre de columna (evita recalcular en cada llamada)
const ACT_ID_TO_NOMBRE = {};
const ACT_NOMBRE_TO_ID = {};
ACTIVIDADES.forEach(a => { ACT_ID_TO_NOMBRE[a.id] = a.nombre; ACT_NOMBRE_TO_ID[a.nombre] = a.id; });

// Cabeceras fijas (antes y después del bloque dinámico de actividades)
const HEAD_FIJAS_INICIO = ['Timestamp', 'Nombre', 'Departamento', 'Teléfono'];
const HEAD_FIJAS_FIN    = ['Observaciones', 'PreferenciasJSON', 'PreferenciasResumen'];

function headersEsperadas() {
  return HEAD_FIJAS_INICIO.concat(ACTIVIDADES.map(a => a.nombre), HEAD_FIJAS_FIN);
}

function getSpreadsheet() {
  return SpreadsheetApp.getActiveSpreadsheet();
}

function getSheet() {
  const ss = getSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    const headers = headersEsperadas();
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.setFrozenRows(1);
  }
  ensureHeaders(sheet);
  return sheet;
}

/**
 * Comprueba que todas las cabeceras esperadas (incluidas las actividades
 * actuales de ACTIVIDADES) existen en la hoja. Si falta alguna (p.ej. se
 * añadió una actividad nueva), la añade al final sin tocar columnas ni
 * filas existentes. Una sola lectura + una sola escritura como máximo.
 */
function ensureHeaders(sheet) {
  const lastCol = Math.max(sheet.getLastColumn(), 1);
  const cabecerasActuales = sheet.getRange(1, 1, 1, lastCol).getValues()[0].filter(String);
  const esperadas = headersEsperadas();
  const faltantes = esperadas.filter(h => cabecerasActuales.indexOf(h) === -1);
  if (faltantes.length > 0) {
    sheet.getRange(1, cabecerasActuales.length + 1, 1, faltantes.length).setValues([faltantes]);
  }
}

function normalizar(s) {
  return String(s || '').trim().toLowerCase();
}

function getHeaders(sheet) {
  const lastCol = sheet.getLastColumn();
  return sheet.getRange(1, 1, 1, lastCol).getValues()[0];
}

/** Índice de columna (base 1) de una cabecera, o -1 si no existe. */
function colIndex(headers, nombreCabecera) {
  const i = headers.indexOf(nombreCabecera);
  return i === -1 ? -1 : i + 1;
}

/** Fila (base 1, incluye cabecera) de un profesor por nombre, o -1. */
function buscarFila(sheet, headers, nombre) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return -1;
  const colNombre = colIndex(headers, 'Nombre');
  const nombres = sheet.getRange(2, colNombre, lastRow - 1, 1).getValues();
  const objetivo = normalizar(nombre);
  for (let i = 0; i < nombres.length; i++) {
    if (normalizar(nombres[i][0]) === objetivo) return i + 2;
  }
  return -1;
}

function doPost(e) {
  try {
    const payload = JSON.parse(e.postData.contents);
    const nombre = payload.nombre;
    if (!nombre || !nombre.trim()) throw new Error('Falta el nombre del profesor');

    const sheet = getSheet();
    const headers = getHeaders(sheet);

    // Set de ids de actividades marcadas por el profesor
    const seleccionadas = new Set(payload.actividades || []);

    // Construimos la fila como mapa cabecera -> valor, y luego la
    // proyectamos en el orden real de columnas de la hoja (por si
    // ensureHeaders añadió columnas nuevas al final).
    const valoresPorCabecera = {};
    valoresPorCabecera['Timestamp'] = new Date().toLocaleString('es-ES');
    valoresPorCabecera['Nombre'] = nombre;
    valoresPorCabecera['Departamento'] = payload.departamento || '';
    valoresPorCabecera['Teléfono'] = payload.telefono || '';
    ACTIVIDADES.forEach(a => {
      valoresPorCabecera[a.nombre] = seleccionadas.has(a.id) ? 'Sí' : 'No';
    });
    valoresPorCabecera['Observaciones'] = payload.observaciones || '';
    valoresPorCabecera['PreferenciasJSON'] = JSON.stringify(payload.preferencias || {});
    valoresPorCabecera['PreferenciasResumen'] = payload.preferenciasTexto || '';

    const fila = headers.map(h => (h in valoresPorCabecera ? valoresPorCabecera[h] : ''));

    const filaExistente = buscarFila(sheet, headers, nombre);
    if (filaExistente > 0) {
      sheet.getRange(filaExistente, 1, 1, headers.length).setValues([fila]);
    } else {
      sheet.getRange(sheet.getLastRow() + 1, 1, 1, headers.length).setValues([fila]);
    }
    return jsonResponse({ status: 'ok' });
  } catch (err) {
    return jsonResponse({ status: 'error', message: err.message });
  }
}

function doGet(e) {
  try {
    const nombre = e.parameter.nombre;
    if (!nombre || !nombre.trim()) throw new Error('Falta el parámetro nombre');

    const sheet = getSheet();
    const headers = getHeaders(sheet);
    const filaExistente = buscarFila(sheet, headers, nombre);
    if (filaExistente < 0) {
      return jsonResponse({ status: 'ok', registro: null });
    }

    const valores = sheet.getRange(filaExistente, 1, 1, headers.length).getValues()[0];
    const porCabecera = {};
    headers.forEach((h, i) => { porCabecera[h] = valores[i]; });

    let preferencias = {};
    try { preferencias = JSON.parse(porCabecera['PreferenciasJSON'] || '{}'); } catch (e2) { preferencias = {}; }

    // Reconstruye la lista de ids de actividades marcadas con "Sí"
    const actividadesMarcadas = ACTIVIDADES
      .filter(a => normalizar(porCabecera[a.nombre]) === 'sí' || normalizar(porCabecera[a.nombre]) === 'si')
      .map(a => a.id);

    const registro = {
      nombre: porCabecera['Nombre'],
      departamento: porCabecera['Departamento'],
      telefono: porCabecera['Teléfono'],
      preferencias: preferencias,
      preferenciasTexto: porCabecera['PreferenciasResumen'],
      actividades: actividadesMarcadas,
      observaciones: porCabecera['Observaciones'],
      actualizado: porCabecera['Timestamp']
    };
    return jsonResponse({ status: 'ok', registro: registro });
  } catch (err) {
    return jsonResponse({ status: 'error', message: err.message });
  }
}

function jsonResponse(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
