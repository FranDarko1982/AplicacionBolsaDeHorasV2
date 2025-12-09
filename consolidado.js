/**
 * consolidado.gs
 * Traslada reservas con más de 6 meses de antigüedad desde las hojas bbdd
 * (trabajar, librar, complementarias) hacia una hoja histórica acumulativa,
 * eliminándolas de las hojas originales.
 */

/**
 * Ejecuta el archivado de reservas antiguas.
 * - Busca filas con Fecha anterior al límite (hoy - 6 meses).
 * - Las mueve a la hoja histórica (se acumulan, no se borran).
 * - Limpia las hojas origen para que solo conserven 6 meses recientes.
 */
function archivarReservasAntiguas() {
  const ssInst = (typeof ss !== 'undefined' && ss) ? ss : SpreadsheetApp.openById(SPREADSHEET_ID);
  const historico = _obtenerHojaHistorico(ssInst);
  const tz = (typeof getAppTimeZone === 'function')
    ? getAppTimeZone()
    : (ssInst.getSpreadsheetTimeZone ? ssInst.getSpreadsheetTimeZone() : Session.getScriptTimeZone());
  const limite = _calcularFechaLimiteMeses(6, tz);

  const hojasOrigen = _resolverHojasOrigen(ssInst);
  let cabeceraHistorico = _leerCabecera(historico);
  let anchoHistorico = cabeceraHistorico ? cabeceraHistorico.length : 0;

  hojasOrigen.forEach((nombreHoja) => {
    if (!nombreHoja) return;
    const hoja = ssInst.getSheetByName(nombreHoja);
    if (!hoja) return;

    const analisis = _analizarHojaReservas(hoja, limite);
    if (!analisis.header.length) return;

    const { header, filasAntiguas, anchoMaximo, filasParaBorrar } = analisis;
    if (!filasAntiguas.length) return;

    const anchoDestino = Math.max(anchoHistorico, anchoMaximo, header.length);
    if (!cabeceraHistorico) {
      cabeceraHistorico = header.slice();
    } else if (cabeceraHistorico.length < anchoDestino) {
      cabeceraHistorico = _rellenarFila(cabeceraHistorico, anchoDestino);
    }
    anchoHistorico = anchoDestino;
    _asegurarCabeceraHistorico(historico, cabeceraHistorico, anchoHistorico);
    _anexarAlHistorico(historico, filasAntiguas, anchoHistorico);
    _eliminarFilasPorIndices(hoja, filasParaBorrar);
  });
}

/** Obtiene el listado de hojas bbdd a revisar, respetando alias configurados. */
function _resolverHojasOrigen(ssInst) {
  const cobrarCandidates = Array.from(new Set([
    'bbdd reservas horas complementarias',
    (typeof SHEET_RES_COBRAR_NAME === 'string' && SHEET_RES_COBRAR_NAME) ? SHEET_RES_COBRAR_NAME : '',
    (typeof SHEET_RES_COBRAR === 'string' && SHEET_RES_COBRAR) ? SHEET_RES_COBRAR : '',
    (typeof SHEET_RES_COBRAR_ALT === 'string' && SHEET_RES_COBRAR_ALT) ? SHEET_RES_COBRAR_ALT : ''
  ].filter(Boolean)));

  return [
    (typeof SHEET_RES === 'string' && SHEET_RES) ? SHEET_RES : 'bbdd reservas horas trabajar',
    ...cobrarCandidates,
    (typeof SHEET_RES_LIBRAR === 'string' && SHEET_RES_LIBRAR) ? SHEET_RES_LIBRAR : 'bbdd reservas horas librar'
  ].filter((name, idx, arr) => name && arr.indexOf(name) === idx)
   .filter(name => ssInst.getSheetByName(name));
}

/** Devuelve/crea la hoja histórica. */
function _obtenerHojaHistorico(ssInst) {
  const nombre = 'Historico reservas';
  let hoja = ssInst.getSheetByName(nombre);
  if (!hoja) {
    hoja = ssInst.insertSheet(nombre);
  }
  return hoja;
}

/** Calcula la fecha límite (inicio del día) restando `meses` al día actual. */
function _calcularFechaLimiteMeses(meses, tz) {
  const base = (typeof _normalizeDate === 'function')
    ? _normalizeDate(new Date())
    : new Date(new Date().getFullYear(), new Date().getMonth(), new Date().getDate());
  base.setMonth(base.getMonth() - Math.abs(meses || 0));
  return base;
}

/**
 * Analiza una hoja de reservas para detectar filas anteriores al límite.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} hoja
 * @param {Date} limite
 */
function _analizarHojaReservas(hoja, limite) {
  const datos = hoja.getDataRange().getValues();
  if (!datos.length) return { header: [], filasAntiguas: [], filasParaBorrar: [], anchoMaximo: 0 };

  const header = datos[0] || [];
  const idxFecha = _encontrarColumnaFecha(header);
  if (idxFecha < 0) {
    return {
      header,
      filasAntiguas: [],
      filasParaBorrar: [],
      anchoMaximo: header.length
    };
  }

  const filasAntiguas = [];
  const filasParaBorrar = [];
  let ancho = header.length;

  for (let i = 1; i < datos.length; i++) {
    const fila = datos[i];
    if (typeof _isRowCompletelyEmpty === 'function' && _isRowCompletelyEmpty(fila)) continue;
    ancho = Math.max(ancho, fila.length);

    const fechaBruta = fila[idxFecha];
    const fecha = (typeof _parseToDate === 'function') ? _parseToDate(fechaBruta) : new Date(fechaBruta);
    if (fecha instanceof Date && !isNaN(fecha) && fecha < limite) {
      filasAntiguas.push(fila);
      filasParaBorrar.push(i + 1); // +1 porque i inicia en 0 y fila de datos arranca en 2
    }
  }

  return {
    header,
    filasAntiguas,
    filasParaBorrar,
    anchoMaximo: ancho
  };
}

/** Busca la columna "Fecha" sin depender de mayúsculas/acentos. */
function _encontrarColumnaFecha(header) {
  const normalizar = (typeof _normalizeHeaderName === 'function')
    ? _normalizeHeaderName
    : (val) => String(val || '').toLowerCase().replace(/[^a-z0-9]+/g, '');
  for (let i = 0; i < header.length; i++) {
    const col = normalizar(header[i]);
    if (col === 'fecha') return i;
  }
  return -1;
}

/** Lee la cabecera existente en una hoja (fila 1). */
function _leerCabecera(hoja) {
  if (!hoja) return null;
  const lastCol = hoja.getLastColumn();
  const lastRow = hoja.getLastRow();
  if (lastCol === 0 || lastRow === 0) return null;
  return hoja.getRange(1, 1, 1, lastCol).getValues()[0];
}

/** Rellena una fila hasta el ancho indicado. */
function _rellenarFila(fila, ancho) {
  if (!Array.isArray(fila)) return Array(ancho).fill('');
  if (fila.length >= ancho) return fila.slice();
  return fila.concat(Array(ancho - fila.length).fill(''));
}

/** Asegura que la hoja histórica tenga cabecera y ancho suficiente. */
function _asegurarCabeceraHistorico(hoja, cabecera, ancho) {
  const header = _rellenarFila(cabecera, ancho || cabecera.length || 1);
  if (hoja.getMaxColumns() < header.length) {
    hoja.insertColumnsAfter(hoja.getMaxColumns(), header.length - hoja.getMaxColumns());
  }
  const tieneCabecera = hoja.getLastRow() >= 1;
  if (!tieneCabecera) {
    hoja.getRange(1, 1, 1, header.length).setValues([header]);
  } else {
    hoja.getRange(1, 1, 1, header.length).setValues([header]);
  }
}

/** Añade filas al final de la hoja histórica. */
function _anexarAlHistorico(hoja, filas, ancho) {
  if (!filas.length) return;
  const data = filas.map(f => _rellenarFila(f, ancho));
  const startRow = hoja.getLastRow() >= 1 ? hoja.getLastRow() + 1 : 2;
  const totalRows = startRow - 1 + data.length;
  if (hoja.getMaxRows() < totalRows) {
    hoja.insertRowsAfter(hoja.getMaxRows(), totalRows - hoja.getMaxRows());
  }
  hoja.getRange(startRow, 1, data.length, ancho).setValues(data);
}

/** Elimina filas específicas (indices 1-based) de abajo hacia arriba para no desplazar referencias. */
function _eliminarFilasPorIndices(hoja, indices) {
  if (!indices || !indices.length) return;
  const ordenados = indices.slice().sort((a, b) => b - a);
  ordenados.forEach((rowIdx) => {
    if (rowIdx > 1 && rowIdx <= hoja.getLastRow()) {
      hoja.deleteRow(rowIdx);
    }
  });
}
