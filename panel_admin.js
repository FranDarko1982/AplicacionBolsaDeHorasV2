/**
 * panel_admin.gs
 * Funciones para alimentar el panel de administración (campañas, usuarios, admin y logs).
 */

let campaniasHeaderInfoCache = null;

function getAdminPanelSnapshot() {
  const context = getUserContext();
  ensureAuthorizedContext(context);

  if (!context.isAdmin && !context.isGestor) {
    throw new Error('Solo los administradores o gestores pueden acceder a este panel.');
  }

  const emptyDataset = () => ({ headers: [], rows: [], rowNumbers: [] });
  const isGestorWithCeco = context.isGestor && context.ceco;
  const gestorFilterOptions = () => ({
    ceco: context.ceco
  });
  const cecoOptions = getAdminPanelCecoOptions(context);
  const cecoDestinoOptions = getAdminPanelCecoOptions(context, { includeAll: true });

  const campaniasDataset = context.isAdmin
    ? readSheetForAdminPanel(sheetCampanias)
    : isGestorWithCeco
      ? readSheetForAdminPanel(sheetCampanias, gestorFilterOptions())
      : emptyDataset();
  campaniasDataset.meta = {
    cecoOptions
  };

  const usuariosDataset = context.isAdmin
    ? readSheetForAdminPanel(sheetEmpleados)
    : isGestorWithCeco
      ? readSheetForAdminPanel(sheetEmpleados, {
          ...gestorFilterOptions(),
          includePullerCeco: context.ceco
        })
      : emptyDataset();
  usuariosDataset.meta = {
    roleOptions: getAdminPanelRoleOptions(),
    campaniaOptions: getAdminPanelCampaniaOptions(context),
    cecoOptions,
    cecoDestinoOptions
  };

  return {
    campanias: campaniasDataset,
    usuarios: usuariosDataset,
    admin: context.isAdmin ? readSheetForAdminPanel(sheetAdmin) : emptyDataset(),
    logs: context.isAdmin
      ? readSheetForAdminPanel(sheetLogs, {
          limit: 20,
          fromBottom: true,
          reverse: true
        })
      : emptyDataset()
  };
}

function getAdminPanelRoleOptions() {
  if (!sheetRoles) return [];
  const lastRow = sheetRoles.getLastRow();
  if (lastRow < 2) return [];

  const values = sheetRoles.getRange(2, 1, lastRow - 1, 1).getValues();
  const seen = new Set();
  const roles = [];

  values.forEach(row => {
    const raw = row && row.length ? row[0] : '';
    const formatted = formatAdminPanelValue(raw);
    const normalized = normalizeString(raw);
    if (!formatted || !normalized) return;
    if (seen.has(normalized)) return;
    seen.add(normalized);
    roles.push(formatted);
  });

  return roles;
}

function getAdminPanelCampaniaOptions(context) {
  if (context && !context.isAdmin) {
    const campaniasInfo = getContextCampaniasAccessInfo(context);
    return sanitizeCampaniaList(campaniasInfo.allowed).sort();
  }
  if (!sheetCampanias) return [];
  const lastRow = sheetCampanias.getLastRow();
  if (lastRow < 2) return [];

  const values = sheetCampanias.getRange(2, 1, lastRow - 1, 1).getValues();
  const seen = new Set();
  const campanias = [];

  values.forEach(row => {
    const raw = row && row.length ? row[0] : '';
    const formatted = formatAdminPanelValue(raw);
    const normalized = normalizeCampaniaValue(raw);
    if (!formatted || !normalized) return;
    if (seen.has(normalized)) return;
    seen.add(normalized);
    campanias.push(formatted);
  });

  return campanias;
}

function getAdminPanelCecoOptions(context, options) {
  const opts = options || {};
  const includeAll = Boolean(opts.includeAll);

  if (!includeAll && context && !context.isAdmin) {
    const ceco = context && typeof context.ceco === 'string' ? context.ceco.trim() : '';
    const formatted = formatAdminPanelValue(ceco);
    return formatted ? [formatted] : [];
  }

  if (!sheetEmpleados) return [];
  const info = getEmpleadosHeaderInfo();
  if (!info || info.colCeco == null || info.colCeco < 0) return [];

  const lastRow = sheetEmpleados.getLastRow();
  if (lastRow < 2) return [];

  const range = sheetEmpleados.getRange(2, info.colCeco + 1, lastRow - 1, 1);
  const values = range.getValues();
  const seen = new Set();
  const cecos = [];

  values.forEach(row => {
    const raw = row && row.length ? row[0] : '';
    const formatted = formatAdminPanelValue(raw);
    const normalized = normalizeString(raw);
    if (!formatted || !normalized) return;
    if (seen.has(normalized)) return;
    seen.add(normalized);
    cecos.push(formatted);
  });

  return cecos.sort((a, b) => a.localeCompare(b, 'es', { sensitivity: 'base' }));
}

function readSheetForAdminPanel(sheet, options) {
  if (!sheet) {
    return { headers: [], rows: [], rowNumbers: [] };
  }

  const opts = options || {};
  const limit = Number(opts.limit) || 0;
  const fromBottom = Boolean(opts.fromBottom);
  const reverse = Boolean(opts.reverse);
  const cecoFilter = opts.ceco ? String(opts.ceco).trim() : '';
  const restrictByCeco = Boolean(cecoFilter);
  const cecoFilterNormalized = restrictByCeco ? normalizeString(cecoFilter) : '';
  const pullerCecoFilter = opts.includePullerCeco ? normalizeString(opts.includePullerCeco) : '';
  const allowPullerCeco = Boolean(pullerCecoFilter && sheet === sheetEmpleados);

  
  const lastRow = sheet.getLastRow();
  const lastColumn = sheet.getLastColumn();

  if (lastRow < 1 || lastColumn < 1) {
    return { headers: [], rows: [], rowNumbers: [] };
  }

  const headersRange = sheet.getRange(1, 1, 1, lastColumn);
  const headers = (headersRange.getValues()[0] || []).map(formatAdminPanelValue);
  const horaColumnIndex = headers.findIndex(header => header.toLowerCase() === 'hora');
  const headerMap = headers.reduce((acc, header, index) => {
    const key = _normalizeHeaderName(header);
    if (key) acc[key] = index;
    return acc;
  }, {});
  const cecoColumnIndex = restrictByCeco
    ? _getFirstMatchingIndex(headerMap, ['ceco'])
    : null;
  const pullerColumnIndex = allowPullerCeco
    ? _getFirstMatchingIndex(headerMap, ['puller'])
    : null;
  const cecoDestinoColumnIndex = allowPullerCeco
    ? _getFirstMatchingIndex(headerMap, ['cecobckp', 'cecobackup', 'cecodestino', 'cecosdestino'])
    : null;

  if (restrictByCeco && (cecoColumnIndex == null || cecoColumnIndex < 0)) {
    return { headers, rows: [], rowNumbers: [] }; // Si se filtra por CECO pero no hay columna, no devolver nada.
  }

  let dataRowCount = Math.max(0, lastRow - 1);
  let startRow = 2;

  if (limit > 0 && dataRowCount > limit) {
    if (fromBottom) {
      startRow = Math.max(2, lastRow - limit + 1);
      dataRowCount = Math.min(limit, lastRow - startRow + 1);
    } else {
      dataRowCount = limit;
    }
  }

  if (dataRowCount <= 0) {
    return { headers, rows: [], rowNumbers: [] };
  }

  const values = sheet.getRange(startRow, 1, dataRowCount, lastColumn).getValues();
  const rows = [];
  const rowNumbers = [];
  values.forEach((row, index) => {
    if (_isRowCompletelyEmpty(row)) return;
    if (restrictByCeco) {
      const rawCeco = row[cecoColumnIndex];
      const normalizedRowCeco = normalizeString(rawCeco);
      const matchesOrigin = normalizedRowCeco === cecoFilterNormalized;
      let matchesPullerDestino = false;

      if (!matchesOrigin && allowPullerCeco && pullerColumnIndex != null && cecoDestinoColumnIndex != null) {
        const pullerValue = row[pullerColumnIndex];
        if (normalizeBooleanValue(pullerValue)) {
          const destinos = parseCecoList(row[cecoDestinoColumnIndex]);
          const destinoSet = new Set(
            destinos
              .map(value => normalizeString(value))
              .filter(Boolean)
          );
          matchesPullerDestino = destinoSet.has(cecoFilterNormalized);
        }
      }

      if (!matchesOrigin && !matchesPullerDestino) {
        return;
      }
    }
    rows.push(row.map((value, colIndex) => {
      if (colIndex === horaColumnIndex) {
        return formatAdminPanelTimeValue(value);
      }
      return formatAdminPanelValue(value);
    }));
    rowNumbers.push(startRow + index);
  });

  if (reverse) {
    rows.reverse();
    rowNumbers.reverse();
  }

  return { headers, rows, rowNumbers };
}

function formatAdminPanelTimeValue(value) {
    if (value instanceof Date) {
        if (isNaN(value.getTime())) {
            return '';
        }
        return Utilities.formatDate(value, getAppTimeZone(), 'HH:mm:ss');
    }
    return formatAdminPanelValue(value);
}

function formatAdminPanelValue(value) {
  if (value == null) return '';
  if (value instanceof Date) {
    if (isNaN(value.getTime())) {
      return '';
    }
    return Utilities.formatDate(value, getAppTimeZone(), 'dd/MM/yyyy');
  }
  if (typeof value === 'number') {
    return Number.isFinite(value) ? value : '';
  }
  if (typeof value === 'boolean') {
    return value ? 'Sí' : 'No';
  }
  return String(value).trim();
}

/**
 * Actualiza un registro existente dentro de las hojas que alimentan el panel
 * de administración (campañas, usuarios y admin).
 *
 * @param {Object} payload
 * @return {{ success: boolean, dataset: string, rowNumber: number }}
 */
function updateAdminPanelRecord(payload) {
  const context = getUserContext();
  ensureAuthorizedContext(context);

  const isGestorOnly = context.isGestor && !context.isAdmin;
  if (!context.isAdmin && !isGestorOnly) {
    throw new Error('Solo los administradores o gestores autorizados pueden editar estos datos.');
  }

  const data = normalizeAdminPanelUpdatePayload(payload);
  if (isGestorOnly && !['usuarios', 'campanias'].includes(data.dataset)) {
    throw new Error('Solo puedes editar campañas o usuarios de tus campañas.');
  }
  const sheet = getAdminPanelSheetForDataset(data.dataset);

  if (!sheet) {
    throw new Error('La sección solicitada no está disponible.');
  }

  const lastRow = sheet.getLastRow();
  const lastColumn = sheet.getLastColumn();

  if (lastColumn < 1) {
    throw new Error('La hoja no tiene columnas configuradas.');
  }

  if (data.rowNumber < 2 || data.rowNumber > lastRow) {
    throw new Error('La fila seleccionada no se puede editar.');
  }

  const targetRange = sheet.getRange(data.rowNumber, 1, 1, lastColumn);
  const currentRowValues = (targetRange.getValues()[0] || []).slice();

  const empleadosInfo = data.dataset === 'usuarios' ? getEmpleadosHeaderInfo() : null;
  let gestorUsuarioScope = null;

  if (isGestorOnly) {
    if (data.dataset === 'usuarios') {
      gestorUsuarioScope = getGestorUsuarioScope(context, currentRowValues, data.values);
      enforceGestorUsuariosAccess(context, currentRowValues, data.values, {
        skipCurrentCampaniasCheck: Boolean(gestorUsuarioScope && gestorUsuarioScope.isDestinoGestor)
      });
    } else if (data.dataset === 'campanias') {
      enforceGestorAccessByCeco(context, sheet, currentRowValues, data.values);
    }
  }

  const lockedColumns = getLockedAdminPanelColumns(data.dataset);
  const lockedColumnsSet = lockedColumns.length ? new Set(lockedColumns) : null;
  const pendingUpdates = [];
  const valuesLength = Array.isArray(data.values) ? data.values.length : 0;
  const skipColumnsSet = new Set();
  if (data.dataset === 'usuarios') {
    if (empleadosInfo && empleadosInfo.colContrato != null && empleadosInfo.colContrato >= 0) {
      skipColumnsSet.add(empleadosInfo.colContrato);
    }
    if (empleadosInfo && empleadosInfo.colHorasDiaria != null && empleadosInfo.colHorasDiaria >= 0) {
      skipColumnsSet.add(empleadosInfo.colHorasDiaria);
    }
    if (gestorUsuarioScope && !gestorUsuarioScope.canEditPullerFields && empleadosInfo) {
      if (empleadosInfo.colPuller != null && empleadosInfo.colPuller >= 0) {
        skipColumnsSet.add(empleadosInfo.colPuller);
      }
      if (empleadosInfo.colCecoBackup != null && empleadosInfo.colCecoBackup >= 0) {
        skipColumnsSet.add(empleadosInfo.colCecoBackup);
      }
    }
  }

  for (let col = 0; col < lastColumn; col++) {
    if (col >= valuesLength) continue;
    if (lockedColumnsSet && lockedColumnsSet.has(col)) continue;
    if (skipColumnsSet.has(col)) continue; // No sobreescribir columnas con fórmula (horas contrato)
    let sanitizedValue = sanitizeAdminPanelValue(data.values[col]);

    if (data.dataset === 'usuarios' && empleadosInfo) {
      if (col === empleadosInfo.colPuller) {
        sanitizedValue = normalizeBooleanValue(sanitizedValue);
      } else if (col === empleadosInfo.colCecoBackup) {
        sanitizedValue = mergeCecoBackupValues(currentRowValues[col], sanitizedValue);
      }
    }

    const currentValue = currentRowValues[col];
    if (!adminPanelValuesAreEqual(currentValue, sanitizedValue)) {
      pendingUpdates.push({ colIndex: col, value: sanitizedValue });
    }
  }

  pendingUpdates.forEach(update => {
    sheet.getRange(data.rowNumber, update.colIndex + 1).setValue(update.value);
  });

  return {
    success: true,
    dataset: data.dataset,
    rowNumber: data.rowNumber
  };
}

function createAdminPanelRecord(payload) {
  const context = getUserContext();
  ensureAuthorizedContext(context);

  const isGestorOnly = context.isGestor && !context.isAdmin;
  const data = normalizeAdminPanelCreatePayload(payload);

  if (isGestorOnly && data.dataset !== 'campanias') {
    throw new Error('Solo puedes crear campañas desde tu perfil.');
  }

  const sheet = getAdminPanelSheetForDataset(data.dataset);
  if (!sheet) {
    throw new Error('La sección solicitada no está disponible.');
  }

  const lastColumn = sheet.getLastColumn();
  if (lastColumn < 1) {
    throw new Error('La hoja no tiene columnas configuradas.');
  }

  const values = new Array(lastColumn).fill('');
  const lockedColumns = getLockedAdminPanelColumns(data.dataset);
  const lockedColumnsSet = lockedColumns.length ? new Set(lockedColumns) : null;

  let campaniaValue = '';
  let colCampania = -1;
  let colCeco = -1;

  let contextCeco = context.ceco != null ? String(context.ceco).trim() : '';

  if (data.dataset === 'campanias') {
    const info = getCampaniasHeaderInfo();
    if (info) {
      colCampania = info.colCampania != null ? info.colCampania : -1;
      colCeco = info.colCeco != null ? info.colCeco : -1;
    }
    contextCeco = contextCeco || '';
  }

  for (let col = 0; col < lastColumn; col++) {
    let value = col < data.values.length ? data.values[col] : '';
    if (lockedColumnsSet && lockedColumnsSet.has(col)) {
      if (data.dataset === 'campanias' && col === colCeco) {
        value = contextCeco;
      }
    }
    const sanitized = sanitizeAdminPanelValue(value);
    values[col] = sanitized;
    if (col === colCampania) {
      campaniaValue = sanitized;
    }
  }

  if (data.dataset === 'campanias') {
    if (colCampania >= 0 && !campaniaValue) {
      throw new Error('Debes indicar un nombre de campaña.');
    }
    if (colCeco >= 0 && !contextCeco) {
      throw new Error('Tu usuario no tiene un CECO asignado. Contacta con tu responsable.');
    }
  }

  const targetRow = sheet.getLastRow() + 1;
  sheet.getRange(targetRow, 1, 1, lastColumn).setValues([values]);

  return {
    success: true,
    dataset: data.dataset,
    rowNumber: targetRow
  };
}

function sanitizeAdminPanelValue(value) {
  if (value == null) return '';
  if (value instanceof Date) return value;
  if (typeof value === 'number') return Number.isFinite(value) ? value : '';
  if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE';
  return sanitizeUserText(value, { maxLength: 300 });
}

function adminPanelValuesAreEqual(currentValue, nextValue) {
  if (currentValue === nextValue) return true;
  const normalize = (value) => {
    if (value == null || value === '') return '';
    if (value instanceof Date) {
      return value.getTime();
    }
    if (typeof value === 'number') {
      return Number.isFinite(value) ? value : '';
    }
    if (typeof value === 'boolean') {
      return value ? 'TRUE' : 'FALSE';
    }
    return String(value).trim();
  };
  return normalize(currentValue) === normalize(nextValue);
}

function normalizeAdminPanelDatasetKey(dataset) {
  const key = String(dataset == null ? '' : dataset).trim().toLowerCase();
  return ['campanias', 'usuarios', 'admin'].includes(key) ? key : '';
}

function normalizeAdminPanelUpdatePayload(payload) {
  if (!payload || typeof payload !== 'object') {
    throw new Error('Datos inválidos para actualizar el registro.');
  }

  const dataset = normalizeAdminPanelDatasetKey(payload.dataset);
  if (!dataset) {
    throw new Error('No se puede determinar la sección a editar.');
  }

  const rowNumber = Number(payload.rowNumber);
  if (!Number.isFinite(rowNumber)) {
    throw new Error('Fila a editar no válida.');
  }

  const values = Array.isArray(payload.values)
    ? payload.values.map(value => value == null ? '' : value)
    : [];

  return { dataset, rowNumber, values };
}

function normalizeAdminPanelCreatePayload(payload) {
  if (!payload || typeof payload !== 'object') {
    throw new Error('Datos inválidos para crear el registro.');
  }

  const dataset = normalizeAdminPanelDatasetKey(payload.dataset);
  if (!dataset) {
    throw new Error('No se puede determinar la sección a crear.');
  }

  const values = Array.isArray(payload.values)
    ? payload.values.map(value => value == null ? '' : value)
    : [];

  return { dataset, values };
}

function getAdminPanelSheetForDataset(dataset) {
  switch (dataset) {
    case 'campanias':
      return sheetCampanias;
    case 'usuarios':
      return sheetEmpleados;
    case 'admin':
      return sheetAdmin;
    default:
      return null;
  }
}

function enforceGestorAccessByCeco(context, sheet, currentRowValues, pendingValues) {
  const gestorCeco = context.ceco ? normalizeString(context.ceco) : '';
  if (!gestorCeco) {
    throw new Error('No tienes un CECO asignado para editar estos datos.');
  }

  const headerInfo = sheet === sheetEmpleados ? getEmpleadosHeaderInfo() : getCampaniasHeaderInfo();
  if (!headerInfo || headerInfo.colCeco == null || headerInfo.colCeco < 0) {
    throw new Error('No se pudo validar el CECO del registro.');
  }

  const cecoColIndex = headerInfo.colCeco;

  // Validar el registro actual
  const currentCecoValue = Array.isArray(currentRowValues)
    ? normalizeString(currentRowValues[cecoColIndex])
    : '';

  if (currentCecoValue !== gestorCeco) {
    throw new Error('Solo puedes editar registros que pertenecen a tu CECO.');
  }

  // Validar los valores pendientes de escritura
  if (Array.isArray(pendingValues) && pendingValues.length > cecoColIndex) {
    const pendingCecoValue = normalizeString(pendingValues[cecoColIndex]);

    // Si el valor de CECO pendiente existe y es diferente al del gestor, denegar.
    if (pendingCecoValue && pendingCecoValue !== gestorCeco) {
      throw new Error('No puedes asignar un registro a un CECO diferente al tuyo.');
    }
    // Si el valor de CECO pendiente está vacío, se asume que no se quiere cambiar,
    // o si se permitiera, se heredaría el del gestor. Por seguridad, lo forzamos.
    if (pendingCecoValue !== gestorCeco) {
        pendingValues[cecoColIndex] = context.ceco;
    }
  }
}
function enforceGestorUsuariosAccess(context, currentRowValues, pendingValues, options) {
  const opts = options || {};
  const skipCurrentCampaniasCheck = Boolean(opts.skipCurrentCampaniasCheck);
  const allowedNormalized = getContextAllowedCampaniasNormalized(context);
  if (!allowedNormalized.length) {
    throw new Error('No tienes campañas asignadas para editar usuarios.');
  }

  const headerInfo = getEmpleadosHeaderInfo();
  if (!headerInfo || headerInfo.colCampania == null || headerInfo.colCampania < 0) {
    throw new Error('No se pudo validar la campaña del usuario.');
  }

  const allowedSet = new Set(allowedNormalized);
  const currentCampaniaValue = Array.isArray(currentRowValues)
    ? currentRowValues[headerInfo.colCampania]
    : '';
  const currentCampaniasNormalized = new Set(
    parseCampaniaList(currentCampaniaValue)
      .map(value => normalizeCampaniaValue(value))
      .filter(Boolean)
  );

  if (!skipCurrentCampaniasCheck && !rowMatchesAllowedCampanias(currentCampaniaValue, allowedSet)) {
    throw new Error('Solo puedes editar usuarios de tus campañas.');
  }

  if (Array.isArray(pendingValues) && pendingValues.length > headerInfo.colCampania) {
    const pendingCampaniaValue = pendingValues[headerInfo.colCampania];

    if (skipCurrentCampaniasCheck) {
      const pendingParts = parseCampaniaList(pendingCampaniaValue);
      const isInvalid = pendingParts.some(part => {
        const normalized = normalizeCampaniaValue(part);
        if (!normalized) return false;
        if (currentCampaniasNormalized.has(normalized)) return false;
        return !allowedSet.has(normalized);
      });

      if (isInvalid) {
        throw new Error('Solo puedes asignar campañas de tu CECO a este Puller.');
      }
    } else if (!valueIncludesOnlyAllowedCampanias(pendingCampaniaValue, allowedSet)) {
      throw new Error('Solo puedes asignar tus campañas a los usuarios.');
    }
  }
}

function rowMatchesAllowedCampanias(rawValue, allowedSet) {
  if (!allowedSet || !allowedSet.size) return true;
  const parts = parseCampaniaList(rawValue);
  if (parts.length) {
    return parts.some(part => allowedSet.has(normalizeCampaniaValue(part)));
  }
  const normalized = normalizeCampaniaValue(rawValue);
  return normalized ? allowedSet.has(normalized) : false;
}

function valueIncludesOnlyAllowedCampanias(rawValue, allowedSet) {
  if (!allowedSet || !allowedSet.size) return true;
  if (rawValue == null || rawValue === '') {
    return true;
  }
  const parts = parseCampaniaList(rawValue);
  if (parts.length) {
    return parts.every(part => {
      const normalized = normalizeCampaniaValue(part);
      return !normalized || allowedSet.has(normalized);
    });
  }
  const normalized = normalizeCampaniaValue(rawValue);
  return normalized ? allowedSet.has(normalized) : true;
}

function enforceGestorCampaniasAccess(context, currentRowValues, pendingValues) {
  const allowedNormalized = getContextAllowedCampaniasNormalized(context);
  if (!allowedNormalized.length) {
    throw new Error('No tienes campañas asignadas para editar estos registros.');
  }

  const headerInfo = getCampaniasHeaderInfo();
  if (!headerInfo || headerInfo.colCampania == null || headerInfo.colCampania < 0) {
    throw new Error('No se pudo validar la campaña del registro.');
  }

  const allowedSet = new Set(allowedNormalized);
  const currentCampaniaValue = Array.isArray(currentRowValues)
    ? currentRowValues[headerInfo.colCampania]
    : '';

  if (!rowMatchesAllowedCampanias(currentCampaniaValue, allowedSet)) {
    throw new Error('Solo puedes editar tus campañas asignadas.');
  }

  if (Array.isArray(pendingValues) && pendingValues.length > headerInfo.colCampania) {
    const pendingCampaniaValue = pendingValues[headerInfo.colCampania];
    if (!valueIncludesOnlyAllowedCampanias(pendingCampaniaValue, allowedSet)) {
      throw new Error('Solo puedes modificar estas campañas con valores autorizados.');
    }
  }
}

function buildNormalizedCecoList(value) {
  const normalized = [];
  const set = new Set();
  parseCecoList(value).forEach(item => {
    const norm = normalizeString(item);
    if (!norm || set.has(norm)) return;
    set.add(norm);
    normalized.push(norm);
  });
  return normalized;
}

function getGestorUsuarioScope(context, currentRowValues, pendingValues) {
  const gestorCeco = context.ceco ? normalizeString(context.ceco) : '';
  if (!gestorCeco) {
    throw new Error('No tienes un CECO asignado para editar estos datos.');
  }

  const info = getEmpleadosHeaderInfo();
  if (!info || info.colCeco == null || info.colCeco < 0) {
    throw new Error('No se pudo validar el CECO del registro.');
  }

  const cecoColIndex = info.colCeco;
  const rowCeco = Array.isArray(currentRowValues) ? normalizeString(currentRowValues[cecoColIndex]) : '';
  const isOriginGestor = rowCeco && rowCeco === gestorCeco;

  const pullerValue = info.colPuller != null && info.colPuller >= 0
    ? currentRowValues[info.colPuller]
    : false;
  const isPuller = normalizeBooleanValue(pullerValue);
  const destinosNormalized = (info.colCecoBackup != null && info.colCecoBackup >= 0)
    ? buildNormalizedCecoList(currentRowValues[info.colCecoBackup])
    : [];
  const isDestinoGestor = isPuller && destinosNormalized.includes(gestorCeco);

  if (!isOriginGestor && !isDestinoGestor) {
    throw new Error('Solo puedes editar registros que pertenezcan a tu CECO o te incluyan como gestor destino.');
  }

  if (Array.isArray(pendingValues) && pendingValues.length > cecoColIndex) {
    const pendingCecoValue = normalizeString(pendingValues[cecoColIndex]);
    if (pendingCecoValue && pendingCecoValue !== gestorCeco && pendingCecoValue !== rowCeco) {
      throw new Error('No puedes asignar un registro a un CECO diferente al tuyo.');
    }
    pendingValues[cecoColIndex] = currentRowValues[cecoColIndex] || context.ceco;
  }

  return {
    isOriginGestor,
    isDestinoGestor,
    canEditPullerFields: isOriginGestor
  };
}

function mergeCecoBackupValues(currentValue, nextValue) {
  const result = [];
  const seen = new Set();
  const current = typeof currentValue === 'boolean' ? '' : currentValue;
  const next = typeof nextValue === 'boolean' ? '' : nextValue;
  const add = (value) => {
    const label = String(value == null ? '' : value).trim();
    const normalized = normalizeString(label);
    if (!label || !normalized || seen.has(normalized)) return;
    seen.add(normalized);
    result.push(label);
  };

  parseCecoList(current).forEach(add);
  parseCecoList(next).forEach(add);

  return result.join(', ');
}

function getCampaniasHeaderInfo() {
  if (!sheetCampanias) return null;
  if (campaniasHeaderInfoCache) return campaniasHeaderInfoCache;

  const lastColumn = sheetCampanias.getLastColumn();
  if (!lastColumn) return null;

  const headers = sheetCampanias.getRange(1, 1, 1, lastColumn).getValues()[0] || [];
  const headerMap = headers.reduce((acc, header, index) => {
    const key = _normalizeHeaderName(header);
    if (key) acc[key] = index;
    return acc;
  }, {});

  const info = {
    headers,
    totalColumns: lastColumn,
    colCampania: _getFirstMatchingIndex(headerMap, ['campana', 'campaña']),
    colCeco: _getFirstMatchingIndex(headerMap, ['ceco'])
  };

  campaniasHeaderInfoCache = info;
  return info;
}

function getLockedAdminPanelColumns(dataset) {
  if (dataset === 'usuarios') {
    const info = getEmpleadosHeaderInfo();
    return info && info.colCeco != null && info.colCeco >= 0 ? [info.colCeco] : [];
  }
  if (dataset === 'campanias') {
    const info = getCampaniasHeaderInfo();
    return info && info.colCeco != null && info.colCeco >= 0 ? [info.colCeco] : [];
  }
  return [];
}

/**
 * Elimina uno o varios registros del panel de control.
 *
 * @param {Object} payload
 * @return {{ success: boolean, dataset: string, deleted: number }}
 */
function deleteAdminPanelRecords(payload) {
  const context = getUserContext();
  ensureAuthorizedContext(context);

  if (!context.isAdmin) {
    throw new Error('Solo los administradores pueden eliminar registros.');
  }

  const data = normalizeAdminPanelDeletePayload(payload);
  if (!data.rowNumbers.length) {
    throw new Error('No se proporcionaron filas para eliminar.');
  }

  const sheet = getAdminPanelSheetForDataset(data.dataset);
  if (!sheet) {
    throw new Error('La sección solicitada no está disponible.');
  }

  const lastRow = sheet.getLastRow();
  const validRowNumbers = data.rowNumbers
    .filter(rowNumber => rowNumber >= 2 && rowNumber <= lastRow);

  if (!validRowNumbers.length) {
    throw new Error('No se encontraron filas válidas para eliminar.');
  }

  const uniqueRowNumbers = Array.from(new Set(validRowNumbers)).sort((a, b) => b - a);
  uniqueRowNumbers.forEach(rowNumber => {
    if (rowNumber >= 2 && rowNumber <= sheet.getLastRow()) {
      sheet.deleteRow(rowNumber);
    }
  });

  return {
    success: true,
    dataset: data.dataset,
    deleted: uniqueRowNumbers.length
  };
}

function normalizeAdminPanelDeletePayload(payload) {
  if (!payload || typeof payload !== 'object') {
    throw new Error('Solicitud de eliminación inválida.');
  }

  const dataset = normalizeAdminPanelDatasetKey(payload.dataset);
  if (!dataset) {
    throw new Error('No se puede determinar la sección a eliminar.');
  }

  const rowNumbers = Array.isArray(payload.rowNumbers)
    ? payload.rowNumbers
        .map(value => Number(value))
        .filter(Number.isFinite)
    : [];

  return { dataset, rowNumbers };
}

function getHorasTrabajarDatasetForDownload() {
  return _getHorasSheetDatasetForDownload({
    sheet: sheetHoras,
    sheetName: SHEET_HORAS
  });
}

function getHorasLibrarDatasetForDownload() {
  return _getHorasSheetDatasetForDownload({
    sheet: sheetHorasLibrar,
    sheetName: SHEET_HORAS_LIBRAR
  });
}

function _getHorasSheetDatasetForDownload(options) {
  const sheet = options && options.sheet;
  const sheetName = options && options.sheetName ? String(options.sheetName) : 'hoja de horas';

  if (!sheet) {
    throw new Error(`No se ha encontrado la hoja '${sheetName}'.`);
  }

  const context = getUserContext();
  ensureAuthorizedContext(context);

  const isAdmin = Boolean(context && context.isAdmin);
  const cecoValue = context && context.ceco ? String(context.ceco).trim() : '';

  if (!isAdmin && !cecoValue) {
    throw new Error('Tu usuario no tiene un CECO asignado. Contacta con un administrador.');
  }

  const restrictByCeco = !isAdmin && Boolean(cecoValue);
  const normalizedCeco = restrictByCeco ? normalizeString(cecoValue) : '';

  const lastRow = sheet.getLastRow();
  const lastColumn = sheet.getLastColumn();
  if (lastRow < 1 || lastColumn < 1) {
    return { headers: [], rows: [] };
  }

  const headers = sheet.getRange(1, 1, 1, lastColumn).getValues()[0] || [];
  const formattedHeaders = headers.map(header => (header != null ? String(header).trim() : ''));
  const headerMap = formattedHeaders.reduce((acc, header, index) => {
    const key = _normalizeHeaderName(header);
    if (key && !(key in acc)) {
      acc[key] = index;
    }
    return acc;
  }, {});

  const cecoColumnIndex = _getFirstMatchingIndex(headerMap, ['ceco', 'centrodecosto', 'centrocosto']);
  if (restrictByCeco && (cecoColumnIndex == null || cecoColumnIndex < 0)) {
    throw new Error(`La hoja '${sheetName}' no tiene una columna CECO para filtrar.`);
  }

  if (lastRow < 2) {
    return { headers: formattedHeaders, rows: [] };
  }

  const values = sheet.getRange(2, 1, lastRow - 1, lastColumn).getValues();
  const rows = [];

  values.forEach(row => {
    if (_isRowCompletelyEmpty(row)) return;
    if (restrictByCeco) {
      const rawCeco = row[cecoColumnIndex];
      const normalizedRowCeco = normalizeString(rawCeco);
      if (!normalizedRowCeco || normalizedRowCeco !== normalizedCeco) {
        return;
      }
    }
    rows.push(row.map(value => formatAdminPanelValue(value)));
  });

  return {
    headers: formattedHeaders,
    rows
  };
}
