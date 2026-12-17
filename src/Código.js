/***************
 * CENTRAL - Sistema de Reportes RH (Colombia)
 ***************/

const CONFIG = {
  SHEET: { PARAMS: 'PARAMETROS', CONFIG: 'CONFIG', DASH: 'DASHBOARD' },
  COLORS: {
    PRIMARY: '#1a73e8', SECONDARY: '#e8f0fe', HEADER: '#4a86e8',
    WHITE: '#ffffff', SUCCESS: '#d4edda', SUCCESS_TEXT: '#155724',
    WARNING: '#fff3cd', WARNING_TEXT: '#856404'
  },
  TIMEZONE: 'America/Bogota',
  IMPORTRANGE_WAIT_MS: 1000,
  IMPORTRANGE_MAX_RETRIES: 15,
  DASHBOARD_START_ROW: 14
};

const MODULE_REGISTRY = [
  {
    id: 'PERMISOS', src: 'STG_PERMISOS', res: 'RES_PERMISOS',
    icon: '📋', name: 'Permisos',
    dateLabel: 'FECHA DEL PERMISO',
    cols: ['FECHA DEL PERMISO', 'NOMINA', 'NOMBRE DEL EMPLEADO', 'MOTIVO', 'ESTADO', 'DURACION_PERMISO']
  },
  {
    id: 'NOVEDADES', src: 'NOVEDADES', res: 'RES_NOVEDADES_NOMINA',
    icon: '📰', name: 'Novedades Nomina',
    dateLabel: 'Inicio',
    cols: ['Sede', 'TIPO DE NOVEDAD', 'Inicio', 'Fin', 'Total dias', 'Nombre', 'Subtipo', 'Observaciones']
  },
  {
    id: 'BITACORA', src: 'BITACORA', res: 'RES_BITACORA',
    icon: '📖', name: 'Bitacora Monitoreo',
    dateLabel: 'Fecha',
    cols: ['Fecha', 'Sede', 'Novedad', 'Observacion']
  },
  {
    id: 'INGRESOS', src: 'STG_INGRESOS', res: 'RES_INGRESOS',
    icon: '👤', name: 'Ingresos',
    dateLabel: 'FECHA DE INGRESO',
    cols: ['FECHA DE INGRESO', 'NOMBRE', 'CEDULA', 'EMPRESA', 'CARGO']
  },
  {
    id: 'RETIROS', src: 'STG_RETIROS', res: 'RES_RETIROS',
    icon: '🚪', name: 'Retiros',
    dateLabel: 'FECHA RETIRO',
    cols: ['FECHA RETIRO', 'NOMBRE', 'CEDULA', 'EMPRESA', 'CARGO']
  },
  {
    id: 'INCAPACIDADES', src: 'STG_INCAPACIDADES', res: 'RES_INCAPACIDADES',
    icon: '🏥', name: 'Incapacidades',
    dateLabel: 'INICIAL',
    cols: ['INICIAL', 'FINAL', 'EMPLEADO', 'EMPRESA', 'DIAS DE INCAPACIDAD']
  },
  {
    id: 'EVALUACIONES', src: 'STG_EVALUACIONES', res: 'RES_EVALUACIONES',
    icon: '⭐', name: 'Evaluaciones',
    dateLabel: 'FECHA DE REALIZACION EVALUACION',
    cols: ['FECHA DE REALIZACION EVALUACION', 'NOMBRE', 'EMPRESA', 'CARGO', 'PUNTAJE EVALUACION']
  },
  {
    id: 'DOTACION', src: 'STG_ENTREGA_DOTACION', res: 'RES_ENTREGADOTACION',
    icon: '👕', name: 'Entrega Dotacion',
    dateLabel: 'Marca temporal',
    cols: ['Marca temporal', 'NOMBRE_COLABORADOR', 'SEDE_COLABORADOR', 'ELEMENTO_ENTREGADO'],
    filterBy: { col: 'ESTADO_APROBACION', val: 'Firmado Digitalmente' }
  },
  {
    id: 'BOTIQUIN', src: 'STG_INSPECCIONBOTIQUIN', res: 'RES_INSPECCION_BOTIQUIN',
    icon: '💊', name: 'Inspeccion Botiquin',
    dateLabel: 'Marca temporal',
    cols: ['Marca temporal', 'MES DE INSPECCION', 'CONCESIONARIO', 'TIPO DE BOTIQUIN:']
  },
  {
    id: 'DISCIPLINARIOS', src: 'STG_PROCESOS_DISCIPLINARIOS', res: 'RES_PROCESOS_DISCIPLINARIOS',
    icon: '⚖️', name: 'Procesos Disciplinarios',
    dateLabel: 'FECHA',
    cols: ['FECHA', 'EMPRESA', 'COLABORADOR', 'DILIGENCIA', 'SANCION']
  }
];

// Tarjetas del resumen general — apuntan a hojas RES_ específicas
// Separadas del MODULE_REGISTRY porque son un subconjunto destacado visualmente
const SUMMARY_CARDS = [
  { row: 7, col: 'B', label: 'Total Novedades',  res: 'RES_NOVEDADES_NOMINA', color: '#1e88e5' },
  { row: 7, col: 'D', label: 'Nuevos Ingresos',  res: 'RES_INGRESOS',         color: '#43a047' },
  { row: 7, col: 'F', label: 'Retiros',           res: 'RES_RETIROS',          color: '#e53935' },
  { row: 9, col: 'B', label: 'Incapacidades',     res: 'RES_INCAPACIDADES',    color: '#fb8c00' },
  { row: 9, col: 'D', label: 'Permisos',          res: 'RES_PERMISOS',         color: '#8e24aa' },
  { row: 9, col: 'F', label: 'Evaluaciones',      res: 'RES_EVALUACIONES',     color: '#00897b' }
];

// ==========================================
// MENU
// ==========================================

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('CENTRAL')
    .addItem('Generar Reporte Completo', 'generarReporteCompleto')
    .addSeparator()
    .addItem('Configuracion Inicial', 'setupCentralSafe')
    .addItem('Actualizar Datos de Fuentes', 'actualizarDatosConDialogo')
    .addItem('Actualizar Estructura del Dashboard', 'actualizarEstructuraDashboard')
    .addItem('Actualizar Dashboard', 'updateDashboardFormulas')
    .addSeparator()
    .addItem('Modo Coordinador', 'modoCoordinador')
    .addItem('Modo Administrador', 'modoAdministrador')
    .addSeparator()
    .addItem('Diagnosticar Conexiones', 'diagnosticarConexiones')
    .addToUi();
}

// ==========================================
// FLUJO PRINCIPAL
// ==========================================

function generarReporteCompleto() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActive();

  const fechas = solicitarRangoFechas_();
  if (!fechas) return;

  const { startDate, endDate } = fechas;
  const tz = ss.getSpreadsheetTimeZone() || CONFIG.TIMEZONE;

  const confirm = ui.alert(
    'Confirmar Reporte',
    'Desde: ' + Utilities.formatDate(startDate, tz, 'dd/MM/yyyy') +
    '\nHasta: ' + Utilities.formatDate(endDate, tz, 'dd/MM/yyyy') +
    '\n\n¿Desea continuar?',
    ui.ButtonSet.YES_NO
  );
  if (confirm !== ui.Button.YES) return;

  ui.alert('Generando Reporte', 'Por favor espere. Tiempo estimado: 45-90s\nNO cierre esta ventana.', ui.ButtonSet.OK);

  try {
    const shParams = ss.getSheetByName(CONFIG.SHEET.PARAMS);
    if (!shParams) throw new Error('Falta hoja PARAMETROS. Ejecuta Configuracion Inicial primero.');

    shParams.getRange('B2').setValue(startDate);
    shParams.getRange('B3').setValue(endDate);
    SpreadsheetApp.flush();

    ui.alert('Paso 1/4', 'Conectando con fuentes de datos externas...', ui.ButtonSet.OK);
    applyImportFormulasFromConfig();
    SpreadsheetApp.flush();

    ui.alert('Paso 2/4', 'Esperando carga de datos...', ui.ButtonSet.OK);
    const loaded = waitForImportRange_(ss);

    if (!loaded) {
      ui.alert(
        'Advertencia',
        'No se detectaron datos en las hojas STG.\n\nPosibles causas:\n1. IDs incorrectos en CONFIG\n2. Faltan permisos de acceso\n3. No hay datos en el rango de fechas\n\nRevisa CONFIG en Modo Administrador.',
        ui.ButtonSet.OK
      );
      return;
    }

    ui.alert('Paso 3/4', 'Generando vistas de analisis...', ui.ButtonSet.OK);
    buildAllViews_(ss, startDate, endDate);
    SpreadsheetApp.flush();

    ui.alert('Paso 4/4', 'Actualizando dashboard...', ui.ButtonSet.OK);
    // Actualiza fechas + hora + colores. Las tarjetas se recalculan solas via formula.
    updateDashboardDynamic_(ss, startDate, endDate);

    setCoordinatorView_();
    ss.getSheetByName(CONFIG.SHEET.DASH).activate();

    ui.alert(
      'Reporte Generado',
      'Permisos: '       + contarRegistros_(ss, 'RES_PERMISOS') +
      '\nIncapacidades: ' + contarRegistros_(ss, 'RES_INCAPACIDADES') +
      '\nIngresos: '      + contarRegistros_(ss, 'RES_INGRESOS') +
      '\n\nPeriodo: ' + Utilities.formatDate(startDate, tz, 'dd/MM/yyyy') +
      ' - '          + Utilities.formatDate(endDate, tz, 'dd/MM/yyyy'),
      ui.ButtonSet.OK
    );

  } catch (error) {
    ui.alert('Error', error.toString(), ui.ButtonSet.OK);
    Logger.log(error.stack);
  }
}

// ==========================================
// POLLING IMPORTRANGE
// ==========================================

function waitForImportRange_(ss) {
  for (let attempt = 0; attempt < CONFIG.IMPORTRANGE_MAX_RETRIES; attempt++) {
    const found = MODULE_REGISTRY.some(mod => {
      const sh = ss.getSheetByName(mod.src);
      if (!sh || sh.getLastRow() <= 1) return false;
      const val     = String(sh.getRange('A1').getValue());
      const formula = String(sh.getRange('A1').getFormula());
      return !val.startsWith('#') && !formula.includes('#');
    });
    if (found) return true;
    Utilities.sleep(CONFIG.IMPORTRANGE_WAIT_MS);
  }
  return false;
}

// ==========================================
// MOTOR DE VISTAS RES_
// ==========================================

function buildAllViews_(ss, startDate, endDate) {
  MODULE_REGISTRY.forEach(cfg => buildGenericView_(ss, cfg, startDate, endDate));
}

function buildGenericView_(ss, config, startDate, endDate) {
  const shSrc = ss.getSheetByName(config.src);
  if (!shSrc) return;

  const shRes = getOrCreateSheet_(ss, config.res);
  shRes.clearContents();

  const data = shSrc.getDataRange().getValues();
  if (data.length < 2) return;

  const headers    = data[0];
  const idxDate    = findColIndexFlexible_(headers, config.dateLabel);
  if (idxDate === -1) { Logger.log('Columna fecha no encontrada: ' + config.dateLabel + ' en ' + config.src); return; }

  const colIndices = config.cols.map(label => findColIndexFlexible_(headers, label));
  const idxFilter  = config.filterBy ? findColIndexFlexible_(headers, config.filterBy.col) : -1;
  const output     = [config.cols];

  for (let i = 1; i < data.length; i++) {
    const row   = data[i];
    const fecha = row[idxDate];
    if (!(fecha instanceof Date))          continue;
    if (fecha < startDate || fecha > endDate) continue;
    if (idxFilter !== -1 && !String(row[idxFilter] || '').includes(config.filterBy.val)) continue;
    output.push(colIndices.map(idx => (idx >= 0 ? row[idx] : '')));
  }

  if (output.length > 1) {
    shRes.getRange(1, 1, output.length, output[0].length).setValues(output);
    formatResSheet_(shRes, output[0].length);
  }
}

// ==========================================
// SETUP INICIAL (solo primera vez)
// ==========================================

function setupCentralSafe() {
  const ss = SpreadsheetApp.getActive();
  const ui = SpreadsheetApp.getUi();

  const resp = ui.alert('Configuracion Inicial', 'Crea/actualiza la configuracion base.\nSolo ejecutar la primera vez.\n\n¿Continuar?', ui.ButtonSet.YES_NO);
  if (resp !== ui.Button.YES) return;

  // Hoja CONFIG
  const shCfg = getOrCreateSheet_(ss, CONFIG.SHEET.CONFIG, 1);
  shCfg.clearContents();
  const cfgHeaders = ['modulo', 'sourceSpreadsheetId', 'sourceRangeA1', 'targetSheetName', 'dateColIndex', 'headerRows', 'keyColIndex', 'enabled', 'nota'];
  shCfg.getRange(1, 1, 1, cfgHeaders.length)
    .setValues([cfgHeaders]).setFontWeight('bold')
    .setBackground(CONFIG.COLORS.HEADER).setFontColor(CONFIG.COLORS.WHITE);

  const examples = [
    ['PERMISOS',            '', 'APROBACIONES!A:Y',                'STG_PERMISOS',               11, 1, 1, true, 'Fecha en col K (11)'],
    ['INCAPACIDADES',       '', 'INCAPACIDADES!A:Y',               'STG_INCAPACIDADES',            7, 1, 1, true, 'Fecha en col G (7)'],
    ['INGRESOS',            '', '2026!A:H',                        'STG_INGRESOS',                 1, 1, 2, true, 'Fecha en col A (1)'],
    ['EVALUACIONES',        '', 'hoja 1!A:M',                      'STG_EVALUACIONES',             9, 1, 1, true, 'Fecha en col I (9)'],
    ['ENTREGADOTACION',     '', 'FORM!A:S',                        'STG_ENTREGA_DOTACION',          1, 1, 1, true, 'Fecha en col A (1)'],
    ['INSPECCION_BOTIQUIN', '', 'RESPUESTAS DE FORMULARIO 1!A:AM', 'STG_INSPECCIONBOTIQUIN',       1, 1, 1, true, 'Marca temporal col A'],
    ['RETIROS',             '', '2026!A:F',                        'STG_RETIROS',                  1, 1, 1, true, 'Fecha en col A (1)'],
    ['PROCESOS_DISC',       '', 'Hoja1!A:Z',                       'STG_PROCESOS_DISCIPLINARIOS',  1, 1, 1, true, 'Fecha en col A (1)']
  ];
  shCfg.getRange(2, 1, examples.length, examples[0].length).setValues(examples);
  shCfg.autoResizeColumns(1, 9);
  shCfg.hideSheet();

  // Hoja PARAMETROS
  const shParams = getOrCreateSheet_(ss, CONFIG.SHEET.PARAMS);
  if (shParams.getLastRow() === 0) {
    shParams.getRange('A1:B3').setValues([
      ['Configuracion', 'Valor'],
      ['Fecha Inicio',  new Date()],
      ['Fecha Fin',     new Date()]
    ]);
  }

  // Dashboard completo (estructura estática + tarjetas + tabla de módulos)
  setupDashboardEstatico_(ss);
  buildDashboardModuleTable_(ss);
  refreshSummaryCardFormulas_(ss);

  ui.alert('Configuracion Completa', 'Sistema listo.\n\n1. Ir a CONFIG (Modo Administrador)\n2. Completar IDs en columna B\n3. Usar "Generar Reporte Completo"', ui.ButtonSet.OK);
}

// ==========================================
// DASHBOARD — ESTRUCTURA ESTÁTICA
// Solo corre en setupCentralSafe. Crea el esqueleto visual fijo.
// ==========================================

function setupDashboardEstatico_(ss) {
  const sh = getOrCreateSheet_(ss, CONFIG.SHEET.DASH, 0);
  sh.clearContents();
  sh.clearFormats();

  // Título
  sh.getRange('A1:H1').merge()
    .setValue('DASHBOARD DE RECURSOS HUMANOS - CENTRAL')
    .setFontSize(20).setFontWeight('bold')
    .setBackground(CONFIG.COLORS.PRIMARY).setFontColor(CONFIG.COLORS.WHITE)
    .setHorizontalAlignment('center').setVerticalAlignment('middle');
  sh.setRowHeight(1, 60);

  // Sección periodo
  sh.getRange('A3:H3').merge()
    .setValue('PERIODO DEL REPORTE')
    .setFontWeight('bold').setFontSize(14)
    .setBackground(CONFIG.COLORS.SECONDARY).setHorizontalAlignment('center');

  sh.getRange('B4').setValue('Desde:').setFontWeight('bold');
  sh.getRange('C4').setNumberFormat('dd/mm/yyyy');
  sh.getRange('E4').setValue('Hasta:').setFontWeight('bold');
  sh.getRange('F4').setNumberFormat('dd/mm/yyyy');

  // Sección resumen general
  sh.getRange('A6:H6').merge()
    .setValue('RESUMEN GENERAL')
    .setFontWeight('bold').setFontSize(14)
    .setBackground(CONFIG.COLORS.SECONDARY).setHorizontalAlignment('center');

  // Labels de las tarjetas (fijos, nunca cambian)
  SUMMARY_CARDS.forEach(card => {
    const startCol = card.col.charCodeAt(0) - 64;
    sh.getRange(card.row, startCol, 1, 2).merge()
      .setValue(card.label).setFontSize(11).setFontWeight('bold')
      .setBackground('#f5f5f5').setHorizontalAlignment('center');
    sh.setRowHeight(card.row + 1, 45);
  });

  // Anchos de columnas
  sh.setColumnWidths(1, 1, 20);
  sh.setColumnWidth(2, 180);
  sh.setColumnWidth(3, 100);
  sh.setColumnWidth(4, 120);
  sh.setColumnWidth(5, 100);
  sh.setColumnWidth(6, 150);
  sh.setColumnWidth(7, 150);
  sh.setColumnWidths(8, 1, 20);

  sh.protect()
    .setDescription('Dashboard protegido. Use el menu CENTRAL para actualizar.')
    .setWarningOnly(true);
}

// ==========================================
// DASHBOARD — FÓRMULAS DE TARJETAS
// Separado de la estructura. Se puede llamar para restaurar fórmulas
// si alguien las sobrescribe accidentalmente.
// ==========================================

function refreshSummaryCardFormulas_(ss) {
  const sh = (ss || SpreadsheetApp.getActive()).getSheetByName(CONFIG.SHEET.DASH);
  if (!sh) return;

  SUMMARY_CARDS.forEach(card => {
    const startCol = card.col.charCodeAt(0) - 64;
    // Usar COUNTA sobre col B (texto) en vez de col A (fecha) para evitar falsos positivos
    sh.getRange(card.row + 1, startCol, 1, 2).merge()
      .setFormula('=MAX(0;COUNTA(' + card.res + '!B:B)-1)')
      .setFontSize(24).setFontWeight('bold')
      .setFontColor(card.color)
      .setHorizontalAlignment('center').setVerticalAlignment('middle');
  });
}

// Opción de menú para restaurar tarjetas sin tocar el resto
function restaurarFormulasResumen() {
  refreshSummaryCardFormulas_();
  SpreadsheetApp.getUi().alert('Listo', 'Formulas del resumen general restauradas.', SpreadsheetApp.getUi().ButtonSet.OK);
}

// ==========================================
// DASHBOARD — TABLA DE MÓDULOS
// Uso común: reconstruye solo la tabla inferior de módulos.
// No toca títulos, fechas ni tarjetas del resumen.
// ==========================================

function actualizarEstructuraDashboard() {
  const ss = SpreadsheetApp.getActive();
  buildDashboardModuleTable_(ss);
  SpreadsheetApp.getUi().alert('Listo', 'Tabla de modulos actualizada.', SpreadsheetApp.getUi().ButtonSet.OK);
}

function buildDashboardModuleTable_(ss) {
  const sh = (ss || SpreadsheetApp.getActive()).getSheetByName(CONFIG.SHEET.DASH);
  if (!sh) return;

  const startRow     = CONFIG.DASHBOARD_START_ROW;
  const totalModules = MODULE_REGISTRY.length;

  // Encabezado de sección
  sh.getRange('A12:H12').merge()
    .setValue('REGISTROS POR MODULO')
    .setFontWeight('bold').setFontSize(14)
    .setBackground(CONFIG.COLORS.SECONDARY).setHorizontalAlignment('center');

  // Header de tabla
  sh.getRange(13, 2, 1, 4)
    .setValues([['Modulo', 'Registros', 'Estado', 'Ultima Act.']])
    .setFontWeight('bold')
    .setBackground(CONFIG.COLORS.PRIMARY).setFontColor(CONFIG.COLORS.WHITE)
    .setHorizontalAlignment('center').setVerticalAlignment('middle');
  sh.setRowHeight(13, 35);

  // Limpiar zona de datos de módulos (sin tocar fila 12 ni 13)
  sh.getRange(startRow, 2, totalModules + 8, 4).clearContent().clearFormat();

  // Construir filas de módulos en batch
  const names    = MODULE_REGISTRY.map(m => [m.icon + ' ' + m.name]);
  const formulas = MODULE_REGISTRY.map(m => ['=MAX(0;COUNTA(' + m.res + '!B:B)-1)']);
  const statFmls = MODULE_REGISTRY.map((m, i) => ['=IF(C' + (startRow + i) + '>0;"OK";"Sin datos")']);
  const now      = Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'HH:mm');
  const hours    = MODULE_REGISTRY.map(() => [now]);

  sh.getRange(startRow, 2, totalModules, 1).setValues(names);
  sh.getRange(startRow, 3, totalModules, 1).setFormulas(formulas)
    .setHorizontalAlignment('center').setFontWeight('bold').setFontSize(12);
  sh.getRange(startRow, 4, totalModules, 1).setFormulas(statFmls).setHorizontalAlignment('center');
  sh.getRange(startRow, 5, totalModules, 1).setValues(hours)
    .setHorizontalAlignment('center').setFontColor('#666666');

  // Colores alternados de filas
  MODULE_REGISTRY.forEach((_, i) => {
    sh.getRange(startRow + i, 2, 1, 4)
      .setBackground((startRow + i) % 2 === 0 ? '#f9f9f9' : CONFIG.COLORS.WHITE);
  });

  // Borde de tabla
  sh.getRange(13, 2, totalModules + 1, 4)
    .setBorder(true, true, true, true, true, true, '#cccccc', SpreadsheetApp.BorderStyle.SOLID);

  // Instrucciones
  const instrRow = startRow + totalModules + 2;
  sh.getRange('A' + instrRow + ':H' + instrRow).merge()
    .setValue('COMO USAR ESTE DASHBOARD')
    .setFontWeight('bold').setFontSize(14)
    .setBackground('#fff9c4').setHorizontalAlignment('center');

  sh.getRange('B' + (instrRow + 1) + ':G' + (instrRow + 4)).merge()
    .setValue(
      '1. Generar reporte: Menu CENTRAL > "Generar Reporte Completo"\n' +
      '2. Ingresar fechas en formato DD/MM/YYYY\n' +
      '3. Los datos se actualizan automaticamente\n' +
      '4. Usar hojas RES_* para tablas dinamicas y graficos'
    )
    .setWrap(true).setVerticalAlignment('top')
    .setBackground('#fffde7').setFontSize(11);
}

// ==========================================
// DASHBOARD — ACTUALIZACIÓN DINÁMICA
// Uso común: solo actualiza fechas, hora y colores de estado.
// NUNCA sobreescribe formulas de tarjetas ni de tabla de módulos.
// ==========================================

function updateDashboardDynamic_(ss, startDate, endDate) {
  const sh = ss.getSheetByName(CONFIG.SHEET.DASH);
  if (!sh) return;

  const tz       = ss.getSpreadsheetTimeZone() || CONFIG.TIMEZONE;
  const startRow = CONFIG.DASHBOARD_START_ROW;
  const total    = MODULE_REGISTRY.length;

  // Fechas del periodo
  sh.getRange('C4').setValue(Utilities.formatDate(startDate, tz, 'dd/MM/yyyy'));
  sh.getRange('F4').setValue(Utilities.formatDate(endDate, tz, 'dd/MM/yyyy'));

  // Forzar recalculo de COUNTA antes de leer los conteos
  SpreadsheetApp.flush();

  // Leer conteos de la tabla (ya calculados por formula)
  const counts = sh.getRange(startRow, 3, total, 1).getValues();
  const now    = Utilities.formatDate(new Date(), tz, 'HH:mm');

  // Batch: hora, colores de fondo y texto en una sola operación por columna
  const hours = Array(total).fill([now]);
  const bgs   = counts.map(([c]) => [Number(c) > 0 ? CONFIG.COLORS.SUCCESS  : CONFIG.COLORS.WARNING]);
  const fgs   = counts.map(([c]) => [Number(c) > 0 ? CONFIG.COLORS.SUCCESS_TEXT : CONFIG.COLORS.WARNING_TEXT]);

  sh.getRange(startRow, 5, total, 1).setValues(hours);
  sh.getRange(startRow, 4, total, 1).setBackgrounds(bgs);
  sh.getRange(startRow, 4, total, 1).setFontColors(fgs);

  SpreadsheetApp.flush();
}

// Llamado desde menú "Actualizar Dashboard" — usa semana actual como periodo
function updateDashboardFormulas() {
  const ss  = SpreadsheetApp.getActive();
  const def = defaultWeekRange_();
  sh_dates_update_(ss, def.start, def.end);
}

// Solo actualiza las fechas mostradas sin tocar conteos ni colores
function sh_dates_update_(ss, startDate, endDate) {
  const sh = ss.getSheetByName(CONFIG.SHEET.DASH);
  if (!sh) return;
  const tz = ss.getSpreadsheetTimeZone() || CONFIG.TIMEZONE;
  sh.getRange('C4').setValue(Utilities.formatDate(startDate, tz, 'dd/MM/yyyy'));
  sh.getRange('F4').setValue(Utilities.formatDate(endDate, tz, 'dd/MM/yyyy'));
}

// ==========================================
// IMPORTRANGE
// ==========================================

function actualizarDatosConDialogo() {
  const ui   = SpreadsheetApp.getUi();
  const resp = ui.alert('Actualizar Datos', 'Actualiza datos desde fuentes externas.\nPuede tomar 30-60 segundos.\n\n¿Continuar?', ui.ButtonSet.YES_NO);
  if (resp !== ui.Button.YES) return;
  try {
    applyImportFormulasFromConfig();
    SpreadsheetApp.flush();
    ui.alert('Listo', 'Fuentes de datos actualizadas.', ui.ButtonSet.OK);
  } catch (error) {
    ui.alert('Error', error.toString(), ui.ButtonSet.OK);
  }
}

function applyImportFormulasFromConfig() {
  const ss      = SpreadsheetApp.getActive();
  const shCfg   = ss.getSheetByName(CONFIG.SHEET.CONFIG);
  const shParams = ss.getSheetByName(CONFIG.SHEET.PARAMS);

  if (!shCfg)    throw new Error('Falta CONFIG');
  if (!shParams) throw new Error('Falta PARAMETROS');

  const lastRow = shCfg.getLastRow();
  if (lastRow < 2) throw new Error('CONFIG sin filas de datos');

  shCfg.getRange(2, 1, lastRow - 1, 9).getValues().forEach(r => {
    const [, sourceId, sourceRange, targetSheet, dateCol, headerRows, , enabled] = r;
    if (!enabled || !sourceId || !sourceRange || !targetSheet || !dateCol) return;

    // Los valores de CONFIG se insertan en una fórmula: se validan para evitar fórmulas inyectadas.
    const id = String(sourceId).trim();
    const rango = String(sourceRange).trim();
    const col = Number(dateCol);
    const filas = Number(headerRows || 1);
    if (!/^[A-Za-z0-9_-]{25,}$/.test(id)) throw new Error('ID de origen inválido en CONFIG: ' + targetSheet);
    if (!/^(?:'[^'"]{1,100}'|[A-Za-z0-9_ ]{1,100})![A-Z]{1,3}\d*:[A-Z]{1,3}\d*$/.test(rango)) throw new Error('Rango inválido en CONFIG: ' + targetSheet);
    if (!Number.isInteger(col) || col < 1 || col > 200) throw new Error('Columna de fecha inválida en CONFIG: ' + targetSheet);
    if (!Number.isInteger(filas) || filas < 0 || filas > 10) throw new Error('Filas de encabezado inválidas en CONFIG: ' + targetSheet);

    const target = getOrCreateSheet_(ss, targetSheet);
    target.clearContents();

    const formula =
      '=QUERY(' +
      'IMPORTRANGE("' + id + '"; "' + rango + '"); ' +
      '"select * where Col' + col + ' >= date \'"&TEXT(PARAMETROS!$B$2;"yyyy-mm-dd")&"\'' +
      ' and Col' + col + ' <= date \'"&TEXT(PARAMETROS!$B$3;"yyyy-mm-dd")&"\'"; ' +
      filas +
      ')';

    target.getRange('A1').setFormula(formula);
  });

  SpreadsheetApp.flush();
}

function refreshImportFormulas() {
  const ss = SpreadsheetApp.getActive();
  ss.getSheets().forEach(sh => {
    if (!sh.getName().startsWith('STG_')) return;
    const rg       = sh.getDataRange();
    const formulas = rg.getFormulas();
    if (!formulas.some(row => row.some(f => f))) return;
    rg.clearContent();
    rg.setFormulas(formulas);
  });
  SpreadsheetApp.flush();
}

// ==========================================
// MODOS DE VISTA
// ==========================================

function modoCoordinador() {
  setCoordinatorView_();
  SpreadsheetApp.getUi().alert('Modo Coordinador', 'Hojas tecnicas ocultas.', SpreadsheetApp.getUi().ButtonSet.OK);
}

function modoAdministrador() {
  SpreadsheetApp.getActive().getSheets().forEach(sh => sh.showSheet());
  SpreadsheetApp.getUi().alert('Modo Administrador', 'Todas las hojas visibles.', SpreadsheetApp.getUi().ButtonSet.OK);
}

function setCoordinatorView_() {
  const ss           = SpreadsheetApp.getActive();
  const keepVisible  = new Set([CONFIG.SHEET.DASH, ...MODULE_REGISTRY.map(m => m.res)]);
  ss.getSheets().forEach(sh => {
    keepVisible.has(sh.getName()) ? sh.showSheet() : sh.hideSheet();
  });
}

// ==========================================
// DIAGNÓSTICO
// ==========================================

function diagnosticarConexiones() {
  const ss  = SpreadsheetApp.getActive();
  const ui  = SpreadsheetApp.getUi();
  let rep   = 'DIAGNOSTICO DE CONEXIONES\n\n';

  const shParams = ss.getSheetByName(CONFIG.SHEET.PARAMS);
  rep += shParams
    ? 'PARAMETROS: OK\n  Inicio: ' + shParams.getRange('B2').getValue() + '\n  Fin: ' + shParams.getRange('B3').getValue() + '\n'
    : 'PARAMETROS: No existe\n';

  rep += '\nHOJAS STG:\n';
  MODULE_REGISTRY.forEach(mod => {
    const sh = ss.getSheetByName(mod.src);
    if (!sh) { rep += 'NO EXISTE: ' + mod.src + '\n'; return; }
    const rows    = sh.getLastRow();
    const formula = sh.getRange('A1').getFormula();
    const hasErr  = formula.includes('#REF!') || formula.includes('#ERROR!');
    rep += (rows > 1 ? 'OK (' + (rows - 1) + ' reg)' : 'SIN DATOS' + (hasErr ? ' [error formula]' : '')) + ': ' + mod.src + '\n';
  });

  rep += '\nHOJAS RES:\n';
  MODULE_REGISTRY.forEach(mod => {
    const sh = ss.getSheetByName(mod.res);
    if (!sh) { rep += 'NO EXISTE: ' + mod.res + '\n'; return; }
    rep += (sh.getLastRow() > 1 ? 'OK (' + (sh.getLastRow() - 1) + ' reg)' : 'VACIA') + ': ' + mod.res + '\n';
  });

  ui.alert('Diagnostico', rep, ui.ButtonSet.OK);
}

// ==========================================
// UTILIDADES
// ==========================================

function solicitarRangoFechas_() {
  const ui = SpreadsheetApp.getUi();
  const { start, end } = defaultWeekRange_();
  const tz = SpreadsheetApp.getActive().getSpreadsheetTimeZone() || CONFIG.TIMEZONE;

  const r1 = ui.prompt('Fecha de Inicio', 'Formato DD/MM/YYYY\nSugerencia: ' + Utilities.formatDate(start, tz, 'dd/MM/yyyy'), ui.ButtonSet.OK_CANCEL);
  if (r1.getSelectedButton() !== ui.Button.OK) return null;
  const startDate = parseDateFromUser_(r1.getResponseText());
  if (!startDate) { ui.alert('Error', 'Formato invalido. Use DD/MM/YYYY', ui.ButtonSet.OK); return null; }

  const r2 = ui.prompt('Fecha de Fin', 'Formato DD/MM/YYYY\nSugerencia: ' + Utilities.formatDate(end, tz, 'dd/MM/yyyy'), ui.ButtonSet.OK_CANCEL);
  if (r2.getSelectedButton() !== ui.Button.OK) return null;
  const endDate = parseDateFromUser_(r2.getResponseText());
  if (!endDate)          { ui.alert('Error', 'Formato invalido. Use DD/MM/YYYY', ui.ButtonSet.OK); return null; }
  if (endDate < startDate) { ui.alert('Error', 'La fecha fin debe ser posterior al inicio', ui.ButtonSet.OK); return null; }

  return { startDate, endDate };
}

function parseDateFromUser_(texto) {
  try {
    const p = texto.trim().split('/');
    if (p.length !== 3) return null;
    const d = parseInt(p[0], 10), m = parseInt(p[1], 10) - 1, y = parseInt(p[2], 10);
    const fecha = new Date(y, m, d);
    if (fecha.getDate() !== d || fecha.getMonth() !== m || fecha.getFullYear() !== y) return null;
    return fecha;
  } catch (e) { return null; }
}

function defaultWeekRange_() {
  const today = new Date();
  const day   = (today.getDay() + 6) % 7;
  const start = new Date(today);
  start.setDate(today.getDate() - day);
  start.setHours(0, 0, 0, 0);
  const end = new Date(start);
  end.setDate(start.getDate() + 6);
  end.setHours(23, 59, 59, 999);
  return { start, end };
}

function getOrCreateSheet_(ss, name, position) {
  let sh = ss.getSheetByName(name);
  if (!sh) sh = position !== undefined ? ss.insertSheet(name, position) : ss.insertSheet(name);
  return sh;
}

function findColIndexFlexible_(headerRow, label) {
  const target = String(label).toLowerCase().trim();
  for (let i = 0; i < headerRow.length; i++) {
    const current = String(headerRow[i]).toLowerCase().trim();
    if (target === 'sede' && (current.includes('sede') || current.includes('punto de venta') || current.includes('dependencia'))) return i;
    if (current === target) return i;
  }
  return -1;
}

function contarRegistros_(ss, sheetName) {
  const sh = ss.getSheetByName(sheetName);
  return sh ? Math.max(0, sh.getLastRow() - 1) : 0;
}

function formatResSheet_(sheet, numCols) {
  sheet.getRange(1, 1, 1, numCols)
    .setFontWeight('bold')
    .setBackground(CONFIG.COLORS.HEADER)
    .setFontColor(CONFIG.COLORS.WHITE)
    .setHorizontalAlignment('center');
  sheet.autoResizeColumns(1, numCols);
  sheet.setFrozenRows(1);
}
