/**
 * ============================================================================
 *  SEGUIMIENTO DE PLAN DE TRABAJO  —  STB-FOR-056
 *  Calcula el % de cumplimiento por Subproceso ▸ Componente ▸ Mes
 *  y genera alertas de actividades pendientes / vencidas.
 *
 *  Google Apps Script (V8).  Solo requiere permiso de Google Sheets.
 *  Ejecución: semanal (activador temporal) + menú manual.
 * ============================================================================
 */

/* ==========================================================================
 * 1. CONFIGURACIÓN  (lo único que debes revisar / completar)
 * ========================================================================== */
const CONFIG = {

  // -------- OBLIGATORIO --------
  // ID del libro. Déjalo vacío ('') para usar el libro que tiene el script
  // enlazado (contenedor). Si el script es independiente, pega el ID:
  //   https://docs.google.com/spreadsheets/d/  <ESTE_ES_EL_ID>  /edit
  SPREADSHEET_ID: '',

  // Nombres EXACTOS de las pestañas de cada subproceso (revísalos en tu libro).
  HOJAS_SUBPROCESOS: [
    'PQRS',
    'Ambiental',
    'Comunicaciones',
    'SGI',
    'Socialización'
  ],

  // Año del plan (columnas Enero..Diciembre corresponden a este año).
  ANIO_PLAN: 2026,

  // -------- OPCIONAL --------
  // Hojas de salida (se crean/limpian automáticamente).
  HOJA_RESUMEN: 'Resumen Cumplimiento',
  HOJA_ALERTAS: 'Alertas',

  // Encabezados que se buscan para autodetectar la fila de la tabla.
  COL_NO: 'no',
  COL_NIVEL: 'nivel',
  COL_COMPONENTE: 'componente',
  COL_ACTIVIDAD: 'actividad',
  COL_CRITICIDAD: 'criticidad',
  COL_RESPONSABLE: 'responsable',

  // Umbrales de color del % de cumplimiento (fracción 0..1).
  UMBRAL_VERDE: 0.90,   // >= verde
  UMBRAL_AMARILLO: 0.70,// >= amarillo, resto naranja; 0 = rojo

  // Si true, una actividad "Programada" cuyo mes ya pasó se reporta como
  // alerta (pendiente vencida).
  ALERTA_PROGRAMADA_VENCIDA: true,

  // El mes en curso suele estar casi todo "Programado" (aún sin ejecutar), lo
  // que hunde el acumulado. Por defecto el "% A la fecha" corta en el último
  // mes cerrado. Pon true para incluir el mes actual en el acumulado.
  INCLUIR_MES_ACTUAL_EN_ACUMULADO: false
};

/* Definición de estados. AQUÍ se ajusta el modelo de cumplimiento.
 *  emojis      : símbolos que identifican el estado (match por inclusión)
 *  texto       : texto normalizado alternativo (sin acentos/emoji)
 *  cumple      : peso en el numerador (Ejecutada=1, Parcial=0.5, resto=0)
 *  programado  : si cuenta en el denominador (No programada = false)
 *  alerta      : nivel de alerta ('' = ninguna)
 */
const ESTADOS = {
  EJECUTADA:     { emojis: ['🟢'], texto: 'ejecutada',      cumple: 1,   programado: true,  alerta: '' },
  PARCIAL:       { emojis: ['🟡'], texto: 'parcial',        cumple: 0.5, programado: true,  alerta: 'Media' },
  NO_EJECUTADA:  { emojis: ['🔴'], texto: 'no ejecutada',   cumple: 0,   programado: true,  alerta: 'Crítica' },
  REPROGRAMADA:  { emojis: ['🔵'], texto: 'reprogramada',   cumple: 0,   programado: true,  alerta: 'Media' },
  PROGRAMADA:    { emojis: ['⚪'], texto: 'programada',      cumple: 0,   programado: true,  alerta: '' },
  NO_PROGRAMADA: { emojis: ['⬜'], texto: 'no programada',  cumple: 0,   programado: false, alerta: '' }
};

const MESES = ['Enero', 'Febrero', 'Marzo', 'Abril', 'Mayo', 'Junio',
               'Julio', 'Agosto', 'Septiembre', 'Octubre', 'Noviembre', 'Diciembre'];

/* ==========================================================================
 * 2. MENÚ Y ACTIVADORES
 * ========================================================================== */

/** Menú personalizado al abrir el libro (activador simple). */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('📊 Seguimiento')
    .addItem('Generar resumen y alertas ahora', 'generarResumenCumplimiento')
    .addSeparator()
    .addItem('Programar ejecución semanal', 'crearActivadores')
    .addToUi();
}

/**
 * Crea (sin duplicar) el activador temporal semanal.
 * Ejecutar UNA sola vez de forma manual desde el editor o el menú.
 * Requiere autorización porque es un activador instalable.
 */
function crearActivadores() {
  const HANDLER = 'generarResumenCumplimiento';
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === HANDLER)
    .forEach(t => ScriptApp.deleteTrigger(t)); // evita duplicados

  ScriptApp.newTrigger(HANDLER)
    .timeBased()
    .onWeekDay(ScriptApp.WeekDay.MONDAY)
    .atHour(7)
    .create();

  _notificar_('Activador semanal creado: lunes ~7:00 a. m.');
}

/* ==========================================================================
 * 3. FUNCIÓN PRINCIPAL
 * ========================================================================== */

/**
 * Punto de entrada. Lee las hojas de subproceso, calcula el cumplimiento
 * y escribe las hojas de Resumen y Alertas. Idempotente.
 */
function generarResumenCumplimiento() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) {
    Logger.log('Otra ejecución en curso. Se omite.');
    return;
  }
  try {
    const ss = _getSpreadsheet_();
    const mesActual = _mesActualIndex_();          // 1..12 (0 = plan futuro)

    const agg = {};        // agg[subproceso][componente][mes] = {cumple, prog}
    const alertas = [];    // filas de la hoja Alertas
    const problemas = [];  // hojas no encontradas / vacías

    CONFIG.HOJAS_SUBPROCESOS.forEach(nombreHoja => {
      const hoja = ss.getSheetByName(nombreHoja);
      if (!hoja) { problemas.push('No existe la hoja: "' + nombreHoja + '"'); return; }
      _procesarHoja_(hoja, nombreHoja, mesActual, agg, alertas);
    });

    if (Object.keys(agg).length === 0) {
      throw new Error('No se leyó ninguna actividad. Revisa CONFIG.HOJAS_SUBPROCESOS.\n'
        + problemas.join('\n'));
    }

    _escribirResumen_(ss, agg, mesActual);
    _escribirAlertas_(ss, alertas);

    const msg = 'Resumen actualizado (' + Utilities.formatDate(new Date(),
      Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm') + '). '
      + alertas.length + ' alerta(s).'
      + (problemas.length ? '\n⚠ ' + problemas.join('\n⚠ ') : '');
    Logger.log(msg);
    _notificar_(msg);

  } catch (err) {
    Logger.log('ERROR: ' + err.stack);
    _notificar_('❌ Error al generar el resumen: ' + err.message);
    throw err;
  } finally {
    lock.releaseLock();
  }
}

/* ==========================================================================
 * 4. LECTURA Y AGREGACIÓN
 * ========================================================================== */

/** Lee una hoja de subproceso y acumula resultados en `agg` y `alertas`. */
function _procesarHoja_(hoja, subproceso, mesActual, agg, alertas) {
  const values = hoja.getDataRange().getValues();      // 1 sola lectura por hoja
  const headerRow = _buscarFilaEncabezado_(values);
  if (headerRow < 0) {
    Logger.log('Hoja "' + subproceso + '": no se encontró la fila de encabezado.');
    return;
  }

  const map = getColumnMap_(values[headerRow]);
  const idxMeses = _indicesMeses_(values[headerRow]); // {1: col, ..., 12: col}

  for (let r = headerRow + 1; r < values.length; r++) {
    const fila = values[r];
    const actividad = _txt_(fila[map[CONFIG.COL_ACTIVIDAD]]);
    if (!actividad) continue;                          // fila vacía → fin de datos

    const componente = _txt_(fila[map[CONFIG.COL_COMPONENTE]]) || '(Sin componente)';
    const nivel       = _txt_(fila[map[CONFIG.COL_NIVEL]]);
    const criticidad  = _txt_(fila[map[CONFIG.COL_CRITICIDAD]]);
    const responsable = _txt_(fila[map[CONFIG.COL_RESPONSABLE]]);
    const no          = _txt_(fila[map[CONFIG.COL_NO]]);

    for (let m = 1; m <= 12; m++) {
      const col = idxMeses[m];
      if (col === undefined) continue;
      const estadoKey = _clasificarEstado_(fila[col]);
      if (!estadoKey) continue;
      const est = ESTADOS[estadoKey];

      // ---- acumulación para el resumen ----
      if (est.programado) {
        _acum_(agg, subproceso, componente, m, est.cumple);
      }

      // ---- alertas ----
      const alerta = _evaluarAlerta_(estadoKey, m, mesActual, criticidad);
      if (alerta) {
        alertas.push([subproceso, no, nivel, componente, actividad,
                      criticidad, responsable, MESES[m - 1],
                      _estadoLegible_(estadoKey), alerta.tipo, alerta.prioridad]);
      }
    }
  }
}

/** Suma en la estructura de agregación. */
function _acum_(agg, sub, comp, mes, cumple) {
  agg[sub] = agg[sub] || {};
  agg[sub][comp] = agg[sub][comp] || {};
  const bucket = agg[sub][comp][mes] = agg[sub][comp][mes] || { cumple: 0, prog: 0 };
  bucket.cumple += cumple;
  bucket.prog += 1;
}

/**
 * Determina si una celda genera alerta y de qué tipo/prioridad.
 * Estados que son incumplimiento o ejecución sin finalizar (No ejecutada,
 * Parcial, Reprogramada) alertan en CUALQUIER mes. Una "Programada" solo
 * alerta cuando su mes ya venció. Todos estos estados ya bajan el promedio
 * (Parcial cuenta 0.5; No ejecutada / Reprogramada / Programada cuentan 0).
 */
function _evaluarAlerta_(estadoKey, mes, mesActual, criticidad) {
  const critAlta = /alta/i.test(criticidad);
  const prioMedia = critAlta ? 'Alta' : 'Media';

  switch (estadoKey) {
    case 'NO_EJECUTADA':
      return { tipo: 'No ejecutada (incumplida)', prioridad: 'Crítica' };

    case 'PARCIAL':
      return { tipo: 'Parcial (no finalizó su ejecución)', prioridad: critAlta ? 'Alta' : 'Media' };

    case 'REPROGRAMADA':
      return { tipo: 'Reprogramada (verificar cumplimiento)', prioridad: prioMedia };

    case 'PROGRAMADA':
      if (CONFIG.ALERTA_PROGRAMADA_VENCIDA && mesActual > 0 && mes < mesActual) {
        return { tipo: 'Programada vencida (pendiente)', prioridad: prioMedia };
      }
      return null;

    default:
      return null;
  }
}

/* ==========================================================================
 * 5. ESCRITURA DE RESULTADOS
 * ========================================================================== */

/** Construye y escribe la hoja de Resumen (en bloque). */
function _escribirResumen_(ss, agg, mesActual) {
  const hoja = _limpiarHoja_(ss, CONFIG.HOJA_RESUMEN);

  // Mes de corte para el acumulado "a la fecha".
  let corte = mesActual > 0 ? mesActual : 12;
  if (!CONFIG.INCLUIR_MES_ACTUAL_EN_ACUMULADO && mesActual > 0) corte = Math.max(1, mesActual - 1);
  const etiquetaFecha = '% A la fecha (' + MESES[Math.max(0, corte - 1)] + ')';

  const encabezado = ['Subproceso', 'Componente'].concat(MESES)
    .concat(['% Año', etiquetaFecha, '# Pendientes']);
  const filas = [encabezado];
  const bgPct = [];  // colores para las columnas de meses + resúmenes

  const subprocesos = CONFIG.HOJAS_SUBPROCESOS.filter(s => agg[s]);
  subprocesos.forEach(sub => {
    const componentes = Object.keys(agg[sub]).sort();
    const totalSub = _bucketVacio_();

    componentes.forEach(comp => {
      const porMes = agg[sub][comp];
      const fila = [sub, comp];
      const colores = [];
      let pendientes = 0;

      for (let m = 1; m <= 12; m++) {
        const b = porMes[m];
        _sumarEnTotal_(totalSub, m, b);
        const pct = b && b.prog ? b.cumple / b.prog : '';
        fila.push(pct);
        colores.push(_colorPct_(pct));
        if (b && b.prog > b.cumple) pendientes += (b.prog - b.cumple);
      }
      const anio = _pctRango_(porMes, 1, 12);
      const fecha = _pctRango_(porMes, 1, corte);
      fila.push(anio, fecha, Math.round(pendientes));
      colores.push(_colorPct_(anio), _colorPct_(fecha), null);

      filas.push(fila);
      bgPct.push(colores);
    });

    // Fila TOTAL del subproceso
    const filaTotal = [sub, '▸ TOTAL ' + sub.toUpperCase()];
    const coloresT = [];
    for (let m = 1; m <= 12; m++) {
      const b = totalSub[m];
      const pct = b && b.prog ? b.cumple / b.prog : '';
      filaTotal.push(pct);
      coloresT.push(_colorPct_(pct));
    }
    const anioT = _pctRango_(totalSub, 1, 12);
    const fechaT = _pctRango_(totalSub, 1, corte);
    filaTotal.push(anioT, fechaT, '');
    coloresT.push(_colorPct_(anioT), _colorPct_(fechaT), null);
    filas.push(filaTotal);
    bgPct.push(coloresT);
  });

  // Escritura en bloque
  hoja.getRange(1, 1, filas.length, encabezado.length).setValues(filas);

  // Formato de porcentaje (columnas 3..17) y colores
  const pctCols = 12 + 2; // 12 meses + %Año + %A la fecha
  hoja.getRange(2, 3, filas.length - 1, pctCols).setNumberFormat('0%');
  if (bgPct.length) {
    hoja.getRange(2, 3, bgPct.length, pctCols)
      .setBackgrounds(bgPct.map(row => row.slice(0, pctCols)));
  }

  _formatoEncabezado_(hoja, encabezado.length);
  _resaltarTotales_(hoja, filas);
  hoja.setFrozenRows(1);
  hoja.setFrozenColumns(2);
  hoja.autoResizeColumns(1, 2);
}

/** Construye y escribe la hoja de Alertas. */
function _escribirAlertas_(ss, alertas) {
  const hoja = _limpiarHoja_(ss, CONFIG.HOJA_ALERTAS);
  const enc = ['Subproceso', 'No', 'Nivel', 'Componente', 'Actividad',
               'Criticidad', 'Responsable', 'Mes', 'Estado', 'Tipo de alerta', 'Prioridad'];

  const orden = { 'Crítica': 0, 'Alta': 1, 'Media': 2, 'Baja': 3 };
  alertas.sort((a, b) => (orden[a[10]] ?? 9) - (orden[b[10]] ?? 9));

  const filas = [enc].concat(alertas.length ? alertas
    : [['—', '', '', '', 'Sin alertas: todas las actividades vencidas están al día 🎉',
        '', '', '', '', '', '']]);

  hoja.getRange(1, 1, filas.length, enc.length).setValues(filas);
  _formatoEncabezado_(hoja, enc.length);

  // color por prioridad
  if (alertas.length) {
    const colores = alertas.map(a => {
      const c = _colorPrioridad_(a[10]);
      return enc.map(() => c);
    });
    hoja.getRange(2, 1, colores.length, enc.length).setBackgrounds(colores);
  }
  hoja.setFrozenRows(1);
  hoja.autoResizeColumns(1, enc.length);
}

/* ==========================================================================
 * 6. UTILIDADES
 * ========================================================================== */

function _getSpreadsheet_() {
  if (CONFIG.SPREADSHEET_ID) return SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('No hay libro activo. Define CONFIG.SPREADSHEET_ID.');
  return ss;
}

/** Índice del mes actual respecto al año del plan: 1..12; 0 si el plan es futuro. */
function _mesActualIndex_() {
  const hoy = new Date();
  if (hoy.getFullYear() > CONFIG.ANIO_PLAN) return 12;
  if (hoy.getFullYear() < CONFIG.ANIO_PLAN) return 0;
  return hoy.getMonth() + 1;
}

/** Mapa {nombreNormalizado: indiceColumna} a partir de la fila de encabezado. */
function getColumnMap_(headers) {
  const map = {};
  headers.forEach((h, i) => {
    const key = _norm_(h);
    if (key && !(key in map)) map[key] = i;
  });
  return map;
}

/** Devuelve {1: colEnero, ..., 12: colDiciembre} según el encabezado. */
function _indicesMeses_(headers) {
  const idx = {};
  headers.forEach((h, i) => {
    const pos = MESES.map(_norm_).indexOf(_norm_(h));
    if (pos >= 0) idx[pos + 1] = i;
  });
  return idx;
}

/** Busca la fila que contiene 'actividad' y 'enero' (encabezado de la tabla). */
function _buscarFilaEncabezado_(values) {
  for (let r = 0; r < values.length; r++) {
    const norm = values[r].map(_norm_);
    if (norm.indexOf(CONFIG.COL_ACTIVIDAD) >= 0 && norm.indexOf('enero') >= 0) return r;
  }
  return -1;
}

/** Clasifica el contenido de una celda de mes → clave de ESTADOS o null. */
function _clasificarEstado_(valor) {
  const s = String(valor == null ? '' : valor);
  const t = _norm_(s);
  if (!t && !s.trim()) return 'NO_PROGRAMADA'; // celda vacía = no programada
  // 1) por emoji
  for (const key in ESTADOS) {
    if (ESTADOS[key].emojis.some(e => s.indexOf(e) >= 0)) return key;
  }
  // 2) por texto (exacto tras normalizar) — evita que "no programada" case "programada"
  for (const key in ESTADOS) {
    if (t === ESTADOS[key].texto) return key;
  }
  Logger.log('Estado no reconocido: "' + s + '"');
  return null;
}

function _estadoLegible_(key) {
  return ({
    EJECUTADA: 'Ejecutada', PARCIAL: 'Parcial', NO_EJECUTADA: 'No ejecutada',
    REPROGRAMADA: 'Reprogramada', PROGRAMADA: 'Programada', NO_PROGRAMADA: 'No programada'
  })[key] || key;
}

/** % de cumplimiento acumulado entre los meses [ini..fin]. '' si nada programado. */
function _pctRango_(porMes, ini, fin) {
  let cumple = 0, prog = 0;
  for (let m = ini; m <= fin; m++) {
    const b = porMes[m];
    if (b) { cumple += b.cumple; prog += b.prog; }
  }
  return prog ? cumple / prog : '';
}

function _bucketVacio_() {
  const t = {};
  for (let m = 1; m <= 12; m++) t[m] = { cumple: 0, prog: 0 };
  return t;
}
function _sumarEnTotal_(total, m, b) {
  if (b) { total[m].cumple += b.cumple; total[m].prog += b.prog; }
}

function _colorPct_(pct) {
  if (pct === '' || pct === null || isNaN(pct)) return '#ffffff';
  if (pct >= CONFIG.UMBRAL_VERDE) return '#b7e1cd';
  if (pct >= CONFIG.UMBRAL_AMARILLO) return '#fce8b2';
  if (pct > 0) return '#f9cb9c';
  return '#f4c7c3';
}
function _colorPrioridad_(p) {
  return ({ 'Crítica': '#f4c7c3', 'Alta': '#f9cb9c', 'Media': '#fce8b2', 'Baja': '#ffffff' })[p] || '#ffffff';
}

function _limpiarHoja_(ss, nombre) {
  let hoja = ss.getSheetByName(nombre);
  if (!hoja) hoja = ss.insertSheet(nombre);
  else hoja.clear();
  return hoja;
}
function _formatoEncabezado_(hoja, ncols) {
  hoja.getRange(1, 1, 1, ncols)
    .setFontWeight('bold').setBackground('#434343').setFontColor('#ffffff')
    .setVerticalAlignment('middle').setWrap(true);
}
function _resaltarTotales_(hoja, filas) {
  for (let i = 1; i < filas.length; i++) {
    if (String(filas[i][1]).indexOf('▸ TOTAL') === 0) {
      hoja.getRange(i + 1, 1, 1, filas[i].length).setFontWeight('bold').setBackground('#efefef');
    }
  }
}

function _notificar_(msg) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    if (ss) SpreadsheetApp.getActiveSpreadsheet().toast(msg, 'Seguimiento', 8);
  } catch (e) { /* sin UI en ejecución por activador: solo Logger */ }
}

/** Texto normalizado: sin acentos, sin emojis, minúsculas, espacios colapsados. */
function _norm_(v) {
  return String(v == null ? '' : v)
    .normalize('NFD').replace(/[\u0300-\u036f]/g, '') // quita acentos
    .replace(/[^\p{L}\p{N}\s]/gu, ' ')                // quita emojis/símbolos
    .replace(/\s+/g, ' ').trim().toLowerCase();
}
function _txt_(v) { return String(v == null ? '' : v).trim(); }
