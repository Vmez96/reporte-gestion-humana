const NOVEDADES_CONFIG = {
  HOJA: 'NOVEDADES',
  COL_INICIO: 29, // AC
  COL_FIN: 30,    // AD
  COLS_INICIO: [5, 11, 17, 23], // E, K, Q, W
  COLS_FIN: [6, 12, 18, 24]     // F, L, R, X
};

function onFormSubmitNovedades(e) {
  try {
    const sh = SpreadsheetApp.getActive().getSheetByName(NOVEDADES_CONFIG.HOJA);
    if (!sh) return;

    const row = e.range.getRow();
    const data = sh.getRange(row, 1, 1, NOVEDADES_CONFIG.COL_FIN).getValues()[0];

    const inicio = resolverFechaNovedades_(data, NOVEDADES_CONFIG.COLS_INICIO);
    const fin = resolverFechaNovedades_(data, NOVEDADES_CONFIG.COLS_FIN);

    sh.getRange(row, NOVEDADES_CONFIG.COL_INICIO).setValue(inicio || '');
    sh.getRange(row, NOVEDADES_CONFIG.COL_FIN).setValue(fin || '');
  } catch (err) {
    Logger.log('onFormSubmitNovedades: ' + err.toString());
  }
}

function migrarFechasHistoricasNovedades() {
  const ui = SpreadsheetApp.getUi();
  const sh = SpreadsheetApp.getActive().getSheetByName(NOVEDADES_CONFIG.HOJA);

  if (!sh) {
    ui.alert('Error', 'No se encontró la hoja NOVEDADES.', ui.ButtonSet.OK);
    return;
  }

  const lastRow = sh.getLastRow();
  if (lastRow < 2) {
    ui.alert('Sin datos', 'La hoja no tiene registros.', ui.ButtonSet.OK);
    return;
  }

  const confirm = ui.alert(
    'Migrar fechas históricas',
    'Se reescribirán AC y AD con fechas reales.\nFilas a procesar: ' + (lastRow - 1) + '\n\n¿Continuar?',
    ui.ButtonSet.YES_NO
  );
  if (confirm !== ui.Button.YES) return;

  const totalFilas = lastRow - 1;
  const allData = sh.getRange(2, 1, totalFilas, NOVEDADES_CONFIG.COL_FIN).getValues();

  const outInicio = [];
  const outFin = [];

  for (let i = 0; i < totalFilas; i++) {
    const row = allData[i];
    outInicio.push([resolverFechaNovedades_(row, NOVEDADES_CONFIG.COLS_INICIO) || '']);
    outFin.push([resolverFechaNovedades_(row, NOVEDADES_CONFIG.COLS_FIN) || '']);
  }

  sh.getRange(2, NOVEDADES_CONFIG.COL_INICIO, totalFilas, 1).clearContent();
  sh.getRange(2, NOVEDADES_CONFIG.COL_FIN, totalFilas, 1).clearContent();

  sh.getRange(2, NOVEDADES_CONFIG.COL_INICIO, totalFilas, 1).setValues(outInicio);
  sh.getRange(2, NOVEDADES_CONFIG.COL_FIN, totalFilas, 1).setValues(outFin);

  SpreadsheetApp.flush();

  const contInicio = outInicio.filter(r => r[0] instanceof Date).length;
  const contFin = outFin.filter(r => r[0] instanceof Date).length;

  ui.alert(
    'Migración completada',
    'Filas procesadas: ' + totalFilas +
    '\nFechas Inicio escritas: ' + contInicio +
    '\nFechas Fin escritas: ' + contFin,
    ui.ButtonSet.OK
  );
}

function resolverFechaNovedades_(rowData, colIndices) {
  for (const col of colIndices) {
    const val = rowData[col - 1];
    if (val === '' || val === null || val === undefined) continue;
    if (val instanceof Date && !isNaN(val.getTime())) return val;
    if (typeof val === 'number' && val > 0) {
      return new Date(Math.round((val - 25569) * 86400 * 1000));
    }
    const parsed = new Date(val);
    if (!isNaN(parsed.getTime())) return parsed;
  }
  return null;
}


function registrarTriggerNovedades() {
  const ss = SpreadsheetApp.getActive();
  const ui = SpreadsheetApp.getUi();

  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === 'onFormSubmitNovedades') {
      ScriptApp.deleteTrigger(t);
    }
  });

  ScriptApp.newTrigger('onFormSubmitNovedades')
    .forSpreadsheet(ss)
    .onFormSubmit()
    .create();

  ui.alert(
    'Trigger registrado',
    'Cada nuevo envío escribirá las fechas en AC y AD.',
    ui.ButtonSet.OK
  );
}

function verificarTriggers() {
  const ui = SpreadsheetApp.getUi();
  const triggers = ScriptApp.getProjectTriggers();

  if (!triggers.length) {
    ui.alert('Sin triggers', 'No hay triggers registrados.', ui.ButtonSet.OK);
    return;
  }

  const lista = triggers
    .map(t => t.getHandlerFunction() + ' | ' + t.getEventType())
    .join('\n');

  ui.alert('Triggers activos (' + triggers.length + ')', lista, ui.ButtonSet.OK);
}