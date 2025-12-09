/**
 * usuarios.gs
 * Gestión de usuarios, roles y contexto de acceso para la aplicación.
 * Depende de config.gs (constantes y hojas) y utilidades.gs (helpers de texto).
 */

let empleadosHeaderInfoCache = null;

function getEmpleadosHeaderInfo() {
  if (!sheetEmpleados) return null;
  if (empleadosHeaderInfoCache) return empleadosHeaderInfoCache;

  const lastColumn = sheetEmpleados.getLastColumn();
  if (!lastColumn) return null;

  const headers = sheetEmpleados.getRange(1, 1, 1, lastColumn).getValues()[0] || [];
  const headerMap = headers.reduce((acc, header, index) => {
    const key = _normalizeHeaderName(header);
    if (key) acc[key] = index;
    return acc;
  }, {});

  const info = {
    headers,
    totalColumns: lastColumn,
    colEmpleado: _getFirstMatchingIndex(headerMap, [
      'empleado',
      'numempleado',
      'numeroempleado',
      'nºempleado',
      'nempleado',
      'idempleado'
    ]),
    colCorreo: _getFirstMatchingIndex(headerMap, ['correo', 'email', 'mail']),
    colCampania: _getFirstMatchingIndex(headerMap, ['campana', 'campaña']),
    colRol: _getFirstMatchingIndex(headerMap, ['rol', 'role']),
    colCeco: _getFirstMatchingIndex(headerMap, ['ceco']),
    colPuller: _getFirstMatchingIndex(headerMap, ['puller']),
    colCecoBackup: _getFirstMatchingIndex(headerMap, ['cecobckp', 'cecobackup', 'cecodestino', 'cecosdestino']),
    colContrato: _getFirstMatchingIndex(headerMap, [
      'contrato',
      'horas',
      'horascontrato',
      'hcontrato',
      'horasdecontrato',
      'horascontratadas',
      'horascontratosemanal',
      'horassemanales'
    ]),
    colHorasDiaria: _getFirstMatchingIndex(headerMap, [
      'horasdiaria',
      'horasdiarias',
      'horasdeldia',
      'jornadadiaria',
      'jornadadia'
    ]),
    colAceptacionLegal: _resolveAceptacionLegalColumn(headerMap, lastColumn)
  };

  empleadosHeaderInfoCache = info;
  return info;
}

function _resolveAceptacionLegalColumn(headerMap, totalColumns) {
  const candidate = _getFirstMatchingIndex(headerMap, [
    'terminos',
    'terminosaceptados',
    'aceptoterminos',
    'aceptacionlegal',
    'aceptacion',
    'consentimiento',
    'legal'
  ]);

  if (candidate != null && candidate >= 0) {
    return candidate;
  }

  if (Number.isInteger(totalColumns) && totalColumns >= 11) {
    return 10; // Columna K (1-based 11)
  }

  return null;
}

function findEmpleadoRecordByEmail(email) {
  if (!sheetEmpleados) return null;
  const normalizedEmail = normalizeString(email);
  if (!normalizedEmail) return null;

  const info = getEmpleadosHeaderInfo();
  if (!info || info.colCorreo == null || info.colCorreo < 0) return null;

  const lastRow = sheetEmpleados.getLastRow();
  if (lastRow < 2) return null;

  const values = sheetEmpleados
    .getRange(2, 1, lastRow - 1, info.totalColumns)
    .getValues();

  for (let i = 0; i < values.length; i++) {
    const row = values[i];
    const rawCorreo = row[info.colCorreo];
    const correo = normalizeString(rawCorreo);
    if (!correo) continue;
    if (correo === normalizedEmail) {
      const terminosAceptados = info.colAceptacionLegal != null && info.colAceptacionLegal >= 0
        ? normalizeBooleanValue(row[info.colAceptacionLegal])
        : false;
      return {
        empleado: info.colEmpleado >= 0 ? row[info.colEmpleado] : '',
        correo: rawCorreo,
        campania: info.colCampania >= 0 ? row[info.colCampania] : '',
        rol: info.colRol >= 0 ? row[info.colRol] : '',
        ceco: info.colCeco >= 0 ? row[info.colCeco] : '',
        puller: info.colPuller >= 0 ? normalizeBooleanValue(row[info.colPuller]) : false,
        cecoBackup: info.colCecoBackup >= 0 ? row[info.colCecoBackup] : '',
        contrato: info.colContrato >= 0 ? row[info.colContrato] : '',
        terminosAceptados
      };
    }
  }

  return null;
}

function getEmpleadoLegalStatus(email) {
  const normalizedEmail = normalizeString(email);
  if (!sheetEmpleados || !normalizedEmail) {
    return { accepted: true, rowIndex: -1, hasColumn: false, found: false };
  }

  const info = getEmpleadosHeaderInfo();
  if (!info || info.colCorreo == null || info.colCorreo < 0) {
    return { accepted: true, rowIndex: -1, hasColumn: false, found: false };
  }

  const colTerminos = info.colAceptacionLegal;
  if (colTerminos == null || colTerminos < 0) {
    return { accepted: true, rowIndex: -1, hasColumn: false, found: false };
  }

  const lastRow = sheetEmpleados.getLastRow();
  if (lastRow < 2) {
    return { accepted: true, rowIndex: -1, hasColumn: true, found: false };
  }

  const values = sheetEmpleados
    .getRange(2, 1, lastRow - 1, info.totalColumns)
    .getValues();

  for (let i = 0; i < values.length; i++) {
    const row = values[i];
    const correo = normalizeString(row[info.colCorreo]);
    if (!correo) continue;
    if (correo === normalizedEmail) {
      return {
        accepted: normalizeBooleanValue(row[colTerminos]),
        rowIndex: i + 2,
        hasColumn: true,
        found: true
      };
    }
  }

  return { accepted: true, rowIndex: -1, hasColumn: true, found: false };
}

function registrarAceptacionLegalParaUsuario(email) {
  const normalizedEmail = normalizeString(email);
  if (!normalizedEmail) {
    throw new Error('No se pudo identificar al usuario actual.');
  }
  if (!sheetEmpleados) {
    throw new Error('La hoja de empleados no está disponible.');
  }

  const info = getEmpleadosHeaderInfo();
  if (!info || info.colCorreo == null || info.colCorreo < 0) {
    throw new Error('No se encontró la columna de correo en la hoja de empleados.');
  }
  if (info.colAceptacionLegal == null || info.colAceptacionLegal < 0) {
    throw new Error('No se encontró la columna de aceptación legal (columna K) en la hoja de empleados.');
  }

  const status = getEmpleadoLegalStatus(normalizedEmail);
  if (!status.found) {
    throw new Error('Tu usuario no está dado de alta en la hoja de empleados.');
  }
  if (status.accepted) {
    return { updated: false, accepted: true };
  }

  const targetRange = sheetEmpleados.getRange(status.rowIndex, info.colAceptacionLegal + 1);
  targetRange.setValue(true);
  return { updated: true, accepted: true };
}

function normalizeRoleValue(value) {
  const normalized = normalizeString(value);
  if (!normalized) return '';
  if (
    normalized === 'admin' ||
    normalized === 'administrador' ||
    normalized === 'administrator'
  ) {
    return ROLE.ADMIN;
  }
  if (
    normalized === 'gestor' ||
    normalized === 'manager' ||
    normalized === 'coordinador'
  ) {
    return ROLE.GESTOR;
  }
  return ROLE.USER;
}

function getCurrentUserEmail() {
  try {
    return (Session.getActiveUser().getEmail() || '').trim().toLowerCase();
  } catch (err) {
    return '';
  }
}

function getAdminEmails() {
  if (!sheetAdmin) return [];
  const lastRow = sheetAdmin.getLastRow();
  if (lastRow < 2) return [];
  const values = sheetAdmin.getRange(2, 1, lastRow - 1, 1).getValues();
  return values
    .map(row => normalizeString(row[0]))
    .filter(Boolean);
}

function userHasAdminRole(email) {
  if (!email) return false;
  const admins = getAdminEmails();
  return admins.includes(normalizeString(email));
}

function getUserContext() {
  const email = getCurrentUserEmail();
  const normalizedEmail = normalizeString(email);
  const adminByList = userHasAdminRole(email);

  const empleadoRecord = normalizedEmail ? findEmpleadoRecordByEmail(normalizedEmail) : null;
  const roleFromEmpleado = empleadoRecord ? normalizeRoleValue(empleadoRecord.rol) : '';
  const assignedCampaniasRaw = empleadoRecord ? parseCampaniaList(empleadoRecord.campania) : [];
  const cecosDestino = [];
  const cecosDestinoSet = new Set();
  if (empleadoRecord) {
    parseCecoList(empleadoRecord.cecoBackup).forEach(item => {
      const normalized = normalizeString(item);
      if (!normalized || cecosDestinoSet.has(normalized)) return;
      cecosDestinoSet.add(normalized);
      cecosDestino.push(String(item || '').trim());
    });
  }
  const normalizedCecosDestino = [];
  const normalizedDestinoSet = new Set();
  cecosDestino.forEach(item => {
    const normalized = normalizeString(item);
    if (!normalized || normalizedDestinoSet.has(normalized)) return;
    normalizedDestinoSet.add(normalized);
    normalizedCecosDestino.push(normalized);
  });

  const uniqueCampaniasMap = new Map();
  assignedCampaniasRaw.forEach(campania => {
    const normalized = normalizeCampaniaValue(campania);
    if (!normalized) return;
    if (!uniqueCampaniasMap.has(normalized)) {
      uniqueCampaniasMap.set(normalized, campania);
    }
  });

  const assignedCampanias = Array.from(uniqueCampaniasMap.values());
  const normalizedCampanias = Array.from(uniqueCampaniasMap.keys());

  let role = ROLE.USER;
  if (adminByList || roleFromEmpleado === ROLE.ADMIN) {
    role = ROLE.ADMIN;
  } else if (roleFromEmpleado === ROLE.GESTOR) {
    role = ROLE.GESTOR;
  }

  const isAdmin = role === ROLE.ADMIN;
  const isGestor = role === ROLE.GESTOR;
  const ceco = empleadoRecord ? String(empleadoRecord.ceco || '').trim() : '';
  const isPuller = Boolean(empleadoRecord && empleadoRecord.puller);
  const hasEmpleadoRecord = Boolean(empleadoRecord);

  const context = {
    email: normalizedEmail,
    isAdmin,
    role,
    isGestor,
    campania: assignedCampanias[0] || '',
    campanias: assignedCampanias,
    campaniasNormalizadas: normalizedCampanias,
    empleadoId: empleadoRecord ? String(empleadoRecord.empleado || '').trim() : '',
    ceco,
    isPuller,
    cecosDestino,
    cecosDestinoNormalizados: normalizedCecosDestino,
    // Autoriza si tiene email y es admin, gestor con CECO, tiene campañas o al menos figura en la hoja de empleados.
    authorized: Boolean(
      normalizedEmail &&
      (isAdmin || (isGestor && ceco) || assignedCampanias.length > 0 || hasEmpleadoRecord)
    )
  };

  return context;
}

function ensureAuthorizedContext(context) {
  if (!context || (!context.authorized && !context.isAdmin)) {
    throw new Error('No tienes permisos para acceder a esta aplicación. Contacta con tu responsable.');
  }
}

function getContextAllowedCampanias(context) {
  const info = getContextCampaniasAccessInfo(context);
  return info.allowed.slice();
}

function getContextAllowedCampaniasNormalized(context) {
  const info = getContextCampaniasAccessInfo(context);
  return info.normalized.slice();
}

function getContextCampaniasAccessInfo(context) {
  const allowed = [];
  const allowedNormalized = [];

  if (!context || context.isAdmin) {
    return { allowed, normalized: allowedNormalized };
  }

  const normalizedSet = new Set();
  const pushCampania = value => {
    const normalized = normalizeCampaniaValue(value);
    if (!normalized || normalizedSet.has(normalized)) return;
    normalizedSet.add(normalized);
    allowed.push(value);
    allowedNormalized.push(normalized);
  };

  if (Array.isArray(context.campanias) && context.campanias.length) {
    context.campanias.forEach(pushCampania);
  } else if (context.campania) {
    pushCampania(context.campania);
  }

  extendCampaniasForGestor(context, allowed, allowedNormalized);

  const filtered = _filterCampaniasByCeco(context, allowed, allowedNormalized);

  return {
    allowed: filtered.allowed,
    normalized: filtered.normalized
  };
}

function resolveCampaniaForContext(campania, context, options) {
  const opts = options || {};
  const requestedNormalized = normalizeCampaniaValue(campania);
  if (!context || context.isAdmin) {
    return campania;
  }

  const allowed = getContextAllowedCampanias(context);
  const allowedNormalized = getContextAllowedCampaniasNormalized(context);

  if (!allowedNormalized.length) {
    if (opts.allowEmpty && !requestedNormalized) {
      return '';
    }
    throw new Error('No tienes ninguna campaña asignada. Contacta con tu responsable.');
  }

  if (!requestedNormalized) {
    return allowed[0];
  }

  const idx = allowedNormalized.indexOf(requestedNormalized);
  if (idx === -1) {
    throw new Error('No tienes permisos para operar sobre la campaña seleccionada.');
  }
  return allowed[idx] || allowed[0];
}

function isCampaniaAllowedForContext(context, campania) {
  if (!context) return false;
  if (context.isAdmin) return true;
  const normalized = normalizeCampaniaValue(campania);
  if (!normalized) return false;
  const allowedNormalized = getContextAllowedCampaniasNormalized(context);
  return allowedNormalized.includes(normalized);
}

function canAccessReserva(context, reserva) {
  if (!context || !reserva) return false;
  if (context.isAdmin) return true;
  const correoNormalizado = normalizeString(reserva.correo);
  const campaniaNormalizada = normalizeCampaniaValue(reserva.campania);
  const tieneCampania = Boolean(campaniaNormalizada);
  const campaniaPermitida = tieneCampania
    ? isCampaniaAllowedForContext(context, reserva.campania)
    : !context.isGestor;

  if (!campaniaPermitida) return false;

  if (context.isGestor) {
    return true;
  }

  return !!correoNormalizado && correoNormalizado === context.email;
}

function assertReservaAccess(context, campania, correo) {
  if (!canAccessReserva(context, { campania, correo })) {
    throw new Error('No tienes permisos para operar sobre esta solicitud.');
  }
}

function getAccessContext(options) {
  const opts = options || {};
  const context = getUserContext();
  let sections = ['inicio', 'calendario', 'mis-reservas', 'ayuda'];
  if (context.isAdmin) {
    sections = ['inicio', 'calendario', 'mis-reservas', 'reportes', 'ayuda', 'panel-control', 'panel-admin'];
  } else if (context.isGestor) {
    sections = ['inicio', 'calendario', 'mis-reservas', 'reportes', 'ayuda', 'panel-control', 'panel-admin'];
  } else {
    sections = ['inicio', 'calendario', 'mis-reservas', 'ayuda'];
  }

  if (!opts.skipAccessLog) {
    registrarLogAcceso(context.email);
  }

  return {
    role: context.role,
    email: context.email,
    isAdmin: context.isAdmin,
    isGestor: context.isGestor,
    campania: context.campania,
    campanias: context.campanias,
    ceco: context.ceco,
    authorized: context.authorized,
    sections
  };
}

function _getContextAllowedCecosNormalized(context) {
  if (!context || context.isAdmin) return [];

  const allowed = [];
  const seen = new Set();
  const add = value => {
    const normalized = normalizeString(value);
    if (!normalized || seen.has(normalized)) return;
    seen.add(normalized);
    allowed.push(normalized);
  };

  add(context.ceco);
  if (Array.isArray(context.cecosDestinoNormalizados) && context.cecosDestinoNormalizados.length) {
    context.cecosDestinoNormalizados.forEach(add);
  } else if (Array.isArray(context.cecosDestino) && context.cecosDestino.length) {
    context.cecosDestino.forEach(add);
  }

  return allowed;
}

function _filterCampaniasByCeco(context, allowed, allowedNormalized) {
  if (!context || context.isAdmin) {
    return {
      allowed: Array.isArray(allowed) ? allowed.slice() : [],
      normalized: Array.isArray(allowedNormalized) ? allowedNormalized.slice() : []
    };
  }

  const allowedCecos = _getContextAllowedCecosNormalized(context);
  if (!allowedCecos.length) {
    return { allowed: [], normalized: [] };
  }

  const campaniaToCeco = getCampaniaToCecoMap();
  const filteredAllowed = [];
  const filteredNormalized = [];
  const seen = new Set();

  const sourceAllowed = Array.isArray(allowed) ? allowed : [];
  const sourceNormalized = Array.isArray(allowedNormalized) ? allowedNormalized : [];
  const maxLength = Math.max(sourceAllowed.length, sourceNormalized.length);

  for (let i = 0; i < maxLength; i++) {
    const normalizedCampania = normalizeCampaniaValue(
      sourceNormalized[i] != null ? sourceNormalized[i] : sourceAllowed[i]
    );
    if (!normalizedCampania || seen.has(normalizedCampania)) continue;

    const cecoNormalized = campaniaToCeco[normalizedCampania];
    if (!cecoNormalized || !allowedCecos.includes(cecoNormalized)) continue;

    const displayValue = sourceAllowed[i] != null ? sourceAllowed[i] : sourceNormalized[i];
    filteredAllowed.push(displayValue);
    filteredNormalized.push(normalizedCampania);
    seen.add(normalizedCampania);
  }

  return {
    allowed: filteredAllowed,
    normalized: filteredNormalized
  };
}
