/**
 * cambios_empleados.gs
 * Añade a la hoja Empleados los registros nuevos detectados en la hoja Creatio.
 */

const CAMBIOS_EMPLEADOS_CREATIO_SHEET_NAME =
  typeof CREATIO_SHEET_NAME !== 'undefined' ? CREATIO_SHEET_NAME : 'Creatio';


/**
 * Recorre la hoja Creatio y crea filas en Empleados para los números que aún no existen.
 * @return {{ addedRows: number, processedRows: number, alreadyExisting: number, totalCreatioRows: number }}
 */
function sincronizarCambiosEmpleadosDesdeCreatio() {
  const context = getUserContext();
  if (!context || !context.isAdmin) {
    throw new Error('Solo los administradores pueden sincronizar empleados desde Creatio.');
  }

  if (!sheetEmpleados) {
    throw new Error("No se ha encontrado la hoja 'Empleados'.");
  }

  const creatioSheet = getSheet(CAMBIOS_EMPLEADOS_CREATIO_SHEET_NAME);
  if (!creatioSheet) {
    throw new Error("No se ha encontrado la hoja 'Creatio' con los datos origen.");
  }

  const creatioData = creatioSheet.getDataRange().getValues();
  if (!creatioData || creatioData.length < 2) {
    return { addedRows: 0, processedRows: 0, alreadyExisting: 0, totalCreatioRows: 0 };
  }

  const creatioHeaderInfo = _cambiosBuildCreatioHeaderInfo(creatioData[0]);
  if (!creatioHeaderInfo.isValid) {
    throw new Error('La hoja Creatio debe incluir las columnas Nº Empleado, Correo electrónico y CECO.');
  }

  const empleadosHeaderInfo = getEmpleadosHeaderInfo();
  if (!empleadosHeaderInfo || empleadosHeaderInfo.colEmpleado == null) {
    throw new Error('No se pudo leer la estructura de la hoja Empleados.');
  }

  const existingEmployeeIds = _cambiosCollectExistingEmpleadoIds(empleadosHeaderInfo);

  const rowsToInsert = [];
  let processedRows = 0;
  let alreadyExisting = 0;

  for (let i = 1; i < creatioData.length; i++) {
    const row = creatioData[i];
    if (!row || !row.length) continue;

    const empleadoRaw = _cambiosToCellValue(row[creatioHeaderInfo.colEmpleado]);
    const empleadoId = empleadoRaw.trim();
    const normalizedEmpleado = normalizeString(empleadoId);
    if (!normalizedEmpleado) {
      continue;
    }

    processedRows++;

    if (existingEmployeeIds.has(normalizedEmpleado)) {
      alreadyExisting++;
      continue;
    }

    const targetRow = new Array(empleadosHeaderInfo.totalColumns).fill('');

    if (empleadosHeaderInfo.colEmpleado != null) {
      targetRow[empleadosHeaderInfo.colEmpleado] = empleadoId;
    }

    if (empleadosHeaderInfo.colRol != null) {
      targetRow[empleadosHeaderInfo.colRol] = 'usuario';
    }

    rowsToInsert.push(targetRow);
    existingEmployeeIds.add(normalizedEmpleado);
  }

  if (!rowsToInsert.length) {
    return {
      addedRows: 0,
      processedRows,
      alreadyExisting,
      totalCreatioRows: creatioData.length - 1
    };
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const startRow = getFirstFreeRow(sheetEmpleados);
    const requiredLastRow = startRow + rowsToInsert.length - 1;
    if (requiredLastRow > sheetEmpleados.getMaxRows()) {
      const rowsToAdd = requiredLastRow - sheetEmpleados.getMaxRows();
      sheetEmpleados.insertRowsAfter(sheetEmpleados.getMaxRows(), rowsToAdd);
    }

    sheetEmpleados
      .getRange(startRow, 1, rowsToInsert.length, empleadosHeaderInfo.totalColumns)
      .setValues(rowsToInsert);
  } finally {
    lock.releaseLock();
  }

  return {
    addedRows: rowsToInsert.length,
    processedRows,
    alreadyExisting,
    totalCreatioRows: creatioData.length - 1
  };
}

function _cambiosBuildCreatioHeaderInfo(headerRow) {
  const map = {};
  (headerRow || []).forEach((value, index) => {
    const key = _normalizeHeaderName(value);
    if (key && !(key in map)) {
      map[key] = index;
    }
  });

  const colEmpleado = _getFirstMatchingIndex(map, [
    'nempleado',
    'numeroempleado',
    'numempleado',
    'empleado',
    'idempleado'
  ]);
  const colCorreo = _getFirstMatchingIndex(map, [
    'correoelectronico',
    'correo',
    'email',
    'mail'
  ]);
  const colCeco = _getFirstMatchingIndex(map, ['ceco', 'centrodecosto', 'centrocosto']);

  return {
    colEmpleado,
    colCorreo,
    colCeco,
    isValid: colEmpleado != null && colCorreo != null && colCeco != null
  };
}

function _cambiosCollectExistingEmpleadoIds(empleadosHeaderInfo) {
  const existingIds = new Set();
  const lastRow = sheetEmpleados.getLastRow();
  if (lastRow < 2) {
    return existingIds;
  }

  const values = sheetEmpleados
    .getRange(2, 1, lastRow - 1, empleadosHeaderInfo.totalColumns)
    .getValues();

  values.forEach(row => {
    const rawValue =
      empleadosHeaderInfo.colEmpleado != null ? row[empleadosHeaderInfo.colEmpleado] : '';
    const normalized = normalizeString(rawValue);
    if (normalized) {
      existingIds.add(normalized);
    }
  });

  return existingIds;
}

function _cambiosToCellValue(value) {
  if (value == null) return '';
  if (value instanceof Date) {
    return Utilities.formatDate(value, getAppTimeZone(), 'yyyy-MM-dd');
  }
  return String(value).trim();
}
