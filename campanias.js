/**
 * campanias.gs
 * Funciones relacionadas con campañas y permisos de acceso.
 */

let campaniasPorCecoCache = null;

function puedeCobrarCampania(campania) {
  const context = getUserContext();
  ensureAuthorizedContext(context);

  let targetCampania;
  try {
    targetCampania = resolveCampaniaForContext(campania, context);
  } catch (err) {
    if (context.isAdmin) {
      throw err;
    }
    return false;
  }

  if (!targetCampania) return false;

  const sh = sheetCampanias || ss.getSheetByName(SHEET_CAMPANIAS);
  if (!sh) return false;

  const lastRow = sh.getLastRow();
  if (lastRow < 2) return false;

  const normalizedTarget = normalizeCampaniaValue(targetCampania);
  if (!normalizedTarget) return false;

  const registros = sh.getRange(2, 1, lastRow - 1, 2).getValues();
  return registros.some(([campaniaNombre, banderaCobrar]) => {
    const campaniaNormalizada = normalizeCampaniaValue(campaniaNombre);
    if (!campaniaNormalizada || campaniaNormalizada !== normalizedTarget) return false;

    const bandera = normalizeString(banderaCobrar);
    return bandera === 'si' || bandera === 'sí';
  });
}

function getCampanias() {
  const context = getUserContext();
  ensureAuthorizedContext(context);

  const sh = sheetHoras;
  if (!sh) throw new Error("No se ha encontrado la hoja 'Horas trabajar'");
  const lastRow = sh.getLastRow();
  let vals = [];
  if (lastRow >= 2) {
    vals = sh
      .getRange(2, COL.CAMPAÑA + 1, lastRow - 1, 1)
      .getValues()
      .flat()
      .map(value => String(value || '').trim())
      .filter(Boolean);
  }

  const uniqueSheetValues = Array.from(new Set(vals));
  if (context.isAdmin) {
    return sanitizeCampaniaList(uniqueSheetValues.sort());
  }

  const accessInfo = getContextCampaniasAccessInfo(context);
  const allowed = accessInfo.allowed;
  const allowedNormalized = accessInfo.normalized;
  if (!allowedNormalized.length) {
    return [];
  }

  const result = [];
  allowed.forEach(campaniaPermitida => {
    const normalizedPermitida = normalizeCampaniaValue(campaniaPermitida);
    if (!normalizedPermitida) return;
    const match = uniqueSheetValues.find(
      item => normalizeCampaniaValue(item) === normalizedPermitida
    );
    const valueToUse = match || campaniaPermitida;
    const alreadyIncluded = result.some(
      existing => normalizeCampaniaValue(existing) === normalizedPermitida
    );
    if (!alreadyIncluded) {
      result.push(valueToUse);
    }
  });

  return sanitizeCampaniaList(result);
}

function getCampaniasLibrar() {
  const context = getUserContext();
  ensureAuthorizedContext(context);

  const sh = sheetHorasLibrar;
  if (!sh) throw new Error("No se ha encontrado la hoja 'Horas librar'");
  const lastRow = sh.getLastRow();
  let vals = [];
  if (lastRow >= 2) {
    vals = sh
      .getRange(2, COL.CAMPAÑA + 1, lastRow - 1, 1)
      .getValues()
      .flat()
      .map(value => String(value || '').trim())
      .filter(Boolean);
  }

  const uniqueSheetValues = Array.from(new Set(vals));
  if (context.isAdmin) {
    return sanitizeCampaniaList(uniqueSheetValues.sort());
  }

  const accessInfo = getContextCampaniasAccessInfo(context);
  const allowed = accessInfo.allowed;
  const allowedNormalized = accessInfo.normalized;
  if (!allowedNormalized.length) {
    return [];
  }

  const result = [];
  allowed.forEach(campaniaPermitida => {
    const normalizedPermitida = normalizeCampaniaValue(campaniaPermitida);
    if (!normalizedPermitida) return;
    const match = uniqueSheetValues.find(
      item => normalizeCampaniaValue(item) === normalizedPermitida
    );
    const valueToUse = match || campaniaPermitida;
    const alreadyIncluded = result.some(
      existing => normalizeCampaniaValue(existing) === normalizedPermitida
    );
    if (!alreadyIncluded) {
      result.push(valueToUse);
    }
  });

  return sanitizeCampaniaList(result);
}

function sanitizeCampaniaList(values) {
  return (Array.isArray(values) ? values : [])
    .map(value => sanitizeUserText(value, { maxLength: 120 }))
    .filter(Boolean);
}

function extendCampaniasForGestor(context, allowedList, allowedNormalizedList) {
  if (!context || !context.isGestor) return;
  if (!Array.isArray(allowedList)) return;
  if (!Array.isArray(allowedNormalizedList)) return;

  const cecos = [];
  const seenCecos = new Set();
  const addCeco = value => {
    const normalized = normalizeString(value);
    if (!normalized || seenCecos.has(normalized)) return;
    seenCecos.add(normalized);
    cecos.push(value);
  };

  addCeco(context.ceco);
  if (Array.isArray(context.cecosDestino)) {
    context.cecosDestino.forEach(addCeco);
  }

  if (!cecos.length) return;

  const normalizedSet = new Set(
    allowedNormalizedList
      .map(value => normalizeCampaniaValue(value))
      .filter(Boolean)
  );

  cecos.forEach(ceco => {
    const cecoCampanias = getCampaniasByCeco(ceco);
    if (!cecoCampanias.length) return;

    cecoCampanias.forEach(campania => {
      const normalized = normalizeCampaniaValue(campania);
      if (!normalized || normalizedSet.has(normalized)) return;
      allowedList.push(campania);
      allowedNormalizedList.push(normalized);
      normalizedSet.add(normalized);
    });
  });
}

function getCampaniasByCeco(ceco) {
  const normalizedCeco = normalizeString(ceco);
  if (!normalizedCeco) return [];
  const map = getCampaniasPorCecoMap();
  const values = map[normalizedCeco];
  return Array.isArray(values) ? values.slice() : [];
}

function getCampaniasPorCecoMap() {
  if (campaniasPorCecoCache) {
    return campaniasPorCecoCache;
  }

  const map = Object.create(null);
  const sh = sheetCampanias || ss.getSheetByName(SHEET_CAMPANIAS);
  if (!sh) {
    campaniasPorCecoCache = map;
    return map;
  }

  const lastRow = sh.getLastRow();
  const lastColumn = sh.getLastColumn();
  if (lastRow < 2 || lastColumn < 1) {
    campaniasPorCecoCache = map;
    return map;
  }

  const headers = sh.getRange(1, 1, 1, lastColumn).getValues()[0] || [];
  const headerMap = headers.reduce((acc, header, index) => {
    const key = _normalizeHeaderName(header);
    if (key) acc[key] = index;
    return acc;
  }, {});

  const colCampania = _getFirstMatchingIndex(headerMap, ['campana', 'campaña']);
  const colCeco = _getFirstMatchingIndex(headerMap, ['ceco']);

  if (colCampania == null || colCampania < 0 || colCeco == null || colCeco < 0) {
    campaniasPorCecoCache = map;
    return map;
  }

  const values = sh.getRange(2, 1, lastRow - 1, lastColumn).getValues();
  values.forEach(row => {
    const rawCampania = row[colCampania];
    const rawCeco = row[colCeco];
    const normalizedCeco = normalizeString(rawCeco);
    const normalizedCampania = normalizeCampaniaValue(rawCampania);
    if (!normalizedCeco || !normalizedCampania) return;

    if (!map[normalizedCeco]) {
      map[normalizedCeco] = [];
    }

    const currentList = map[normalizedCeco];
    const alreadyIncluded = currentList.some(
      existing => normalizeCampaniaValue(existing) === normalizedCampania
    );
    if (!alreadyIncluded) {
      const displayValue = String(rawCampania || '').trim();
      currentList.push(displayValue || normalizedCampania);
    }
  });

  campaniasPorCecoCache = map;
  return map;
}

function getCampaniaToCecoMap() {
  const result = Object.create(null);
  const porCeco = getCampaniasPorCecoMap();
  const cecoKeys = Object.keys(porCeco);

  cecoKeys.forEach(cecoKey => {
    const campanias = porCeco[cecoKey];
    if (!Array.isArray(campanias)) return;

    campanias.forEach(campania => {
      const normalizedCampania = normalizeCampaniaValue(campania);
      if (!normalizedCampania || result[normalizedCampania]) return;
      result[normalizedCampania] = cecoKey;
    });
  });

  return result;
}
