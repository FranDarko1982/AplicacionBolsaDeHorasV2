/**
 * solicitudes.gs
 * Operaciones sobre solicitudes existentes: cancelación, actualización y lecturas.
 */

function cancelarReserva(key) {
  const context = getUserContext();
  ensureAuthorizedContext(context);

  let ok = _cancelarReservaEnHoja(sheetResTrabajar, key);
  if (!ok) ok = _cancelarReservaEnHoja(sheetResCobrar, key);
  if (!ok) ok = _cancelarReservaEnHoja(sheetResLibrar, key);
  return ok;
}

function _cancelarReservaEnHoja(sheetResObj, key) {
  const sh = sheetResObj;
  if (!sh) return false;

  const context = getUserContext();
  ensureAuthorizedContext(context);

  const finder = sh.createTextFinder(key).matchEntireCell(true).findNext();
  if (!finder) return false;

  const row = finder.getRow();
  const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0] || [];
  const headerMap = headers.reduce((map, header, index) => {
    const keyHeader = String(header || '').trim();
    if (keyHeader) map[keyHeader] = index;
    return map;
  }, {});

  const colCampania = _findFirstIndex(headerMap, ['Campaña', 'Campana']);
  const colCorreo = _findFirstIndex(headerMap, ['Correo', 'Email', 'Mail']);

  const colFecha = _findFirstIndex(headerMap, ['Fecha', 'Fecha reserva', 'Fecha inicio', 'Fecha Inicio']);
  const colFranja = _findFirstIndex(headerMap, ['FRANJA', 'Franja', 'Franja horaria', 'Horario', 'Horario reserva']);
  const colReservaId = _findFirstIndex(headerMap, ['ID reserva', 'ID Reserva', 'Id reserva', 'Reserva ID', 'ID']);
  const colKey = _findFirstIndex(headerMap, ['key', 'Key', 'KEY', 'Clave', 'CLAVE']);

  const rowValues = sh.getRange(row, 1, 1, sh.getLastColumn()).getValues()[0] || [];

  const campania = colCampania >= 0
    ? String(rowValues[colCampania] || '').trim()
    : '';
  const emailUsuario = colCorreo >= 0
    ? rowValues[colCorreo]
    : rowValues[5];

  assertReservaAccess(context, campania, emailUsuario);

  const tz = getAppTimeZone();
  const fechaRaw = colFecha >= 0 ? rowValues[colFecha] : '';
  const fechaDate = _parseToDate(fechaRaw);
  const fechaDisplay = fechaDate
    ? Utilities.formatDate(fechaDate, tz, 'dd/MM/yyyy')
    : String(fechaRaw || '').trim();
  const franjaValue = colFranja >= 0 ? String(rowValues[colFranja] || '').trim() : '';
  const reservaIdValue = colReservaId >= 0 ? String(rowValues[colReservaId] || '').trim() : '';
  const keyValue = colKey >= 0 ? String(rowValues[colKey] || '').trim() : '';
  const idSolicitud = sanitizeUserText(reservaIdValue || keyValue || key, { maxLength: 120 });
  const fechaTexto = sanitizeUserText(fechaDisplay || 'No disponible', { maxLength: 32 });
  const franjaTexto = sanitizeUserText(franjaValue || 'No disponible', { maxLength: 80 });
  const campaniaTexto = sanitizeUserText(campania, { maxLength: 120 });

  sh.deleteRow(row);

  registrarLogEvento(
    `Reserva cancelada [${sh.getName()}] - ${campaniaTexto || key} - ${idSolicitud}`,
    context.email
  );

  if (emailUsuario && String(emailUsuario).indexOf('@') > -1) {
    const hoy        = new Date();
    const fechaLarga = `Madrid, a ${Utilities.formatDate(hoy, tz, 'd')} de ${getNombreMes(hoy.getMonth())} de ${hoy.getFullYear()}`;
    const asunto     = 'Solicitud cancelada – Bolsa de horas';

    const body = `
      <div style="font-family: Calibri, Arial, sans-serif; max-width:650px; margin:0 auto; background:#fff;">
        <div style="width:100%; text-align:center; margin:24px 0 32px;">
          <img src="${URL_LOGO_INTELCIA}" alt="Intelcia" style="width:100%; max-width:500px; border-radius:8px;">
        </div>
        <div style="color:#222; font-size:16px; margin-bottom:24px;">
          En ${fechaLarga}
        </div>
        <div style="margin-bottom:16px;">
          Desde <span style="color:#C9006C; font-weight:bold;">Intelcia Spanish Region</span> te informamos que tu solicitud ha sido cancelada.
        </div>
        <div style="margin-bottom:16px;">
          Detalles de la solicitud cancelada:
        </div>
        <ul style="color:#C9006C; font-size:16px; margin-left:32px;">
          ${idSolicitud ? `<li><b>ID solicitud:</b> ${idSolicitud}</li>` : ''}
          ${campaniaTexto ? `<li><b>Campaña:</b> ${campaniaTexto}</li>` : ''}
          <li><b>Fecha:</b> ${fechaTexto}</li>
          <li><b>Horario:</b> ${franjaTexto}</li>
        </ul>
        <div style="margin-top:16px; margin-bottom:16px;">
          Te recordamos que puedes realizar una nueva petición desde la aplicación 
          <span style="color:#C9006C; font-weight:bold;">Bolsa de horas</span>
          <a href="${URL_APP}" style="color:#C9006C; text-decoration:underline;">(enlace a la aplicación)</a>.
        </div>
        <div style="margin-top:24px; font-size:15px;">Gracias</div>
      </div>
    `;

    MailApp.sendEmail({ to: emailUsuario, subject: asunto, htmlBody: appendEmailFooter(body) });
  }

  return true;
}

function cancelarMultiplesReservas(keys) {
  if (!Array.isArray(keys) || keys.length === 0) {
    throw new Error('No se proporcionaron identificadores de reserva para cancelar.');
  }

  const context = getUserContext();
  ensureAuthorizedContext(context);

  keys.forEach(key => {
    _cancelarReservaEnHoja(sheetResTrabajar, key);
    _cancelarReservaEnHoja(sheetResCobrar, key);
    _cancelarReservaEnHoja(sheetResLibrar, key);
  });

  return true;
}

function actualizarSolicitud(payload) {
  const context = getUserContext();
  ensureAuthorizedContext(context);

  const data = _normalizeEditarPayload(payload);

  const updatedTrabajar = _actualizarSolicitudEnHoja(sheetResTrabajar, data);
  if (updatedTrabajar) {
    registrarLogEvento(
      `Reserva modificada [${updatedTrabajar.sheet}] - ${updatedTrabajar.key}`,
      context.email
    );
    return {
      message: 'Solicitud actualizada correctamente.',
      key: updatedTrabajar.key,
      sheet: updatedTrabajar.sheet
    };
  }

  const updatedCobrar = _actualizarSolicitudEnHoja(sheetResCobrar, data);
  if (updatedCobrar) {
    registrarLogEvento(
      `Reserva modificada [${updatedCobrar.sheet}] - ${updatedCobrar.key}`,
      context.email
    );
    return {
      message: 'Solicitud actualizada correctamente.',
      key: updatedCobrar.key,
      sheet: updatedCobrar.sheet
    };
  }

  const updatedLibrar = _actualizarSolicitudEnHoja(sheetResLibrar, data);
  if (updatedLibrar) {
    registrarLogEvento(
      `Reserva modificada [${updatedLibrar.sheet}] - ${updatedLibrar.key}`,
      context.email
    );
    return {
      message: 'Solicitud actualizada correctamente.',
      key: updatedLibrar.key,
      sheet: updatedLibrar.sheet
    };
  }

  throw new Error('No se encontró la solicitud que intentas editar.');
}

function _normalizeEditarPayload(payload) {
  if (!payload || typeof payload !== 'object') {
    throw new Error('Datos de edición no válidos.');
  }

  const key = String(payload.key || '').trim();
  if (!key) {
    throw new Error('Falta el identificador de la solicitud.');
  }

  const campania = String(payload.campania || '').trim();
  if (!campania) {
    throw new Error('La campaña es obligatoria.');
  }

  const tipo = String(payload.tipo || '').trim() || 'Trabajar';
  const correo = String(payload.correo || '').trim();
  const horas = Number(payload.horas);
  if (!Number.isFinite(horas) || horas <= 0) {
    throw new Error('Las horas proporcionadas no son válidas.');
  }

  let start = null;
  if (payload.fechaISO) {
    const parsedISO = new Date(payload.fechaISO);
    if (!Number.isNaN(parsedISO.getTime())) {
      start = parsedISO;
    }
  }

  if ((!start || Number.isNaN(start.getTime())) && payload.fechaDisplay && payload.horaInicio) {
    const [dd, mm, yyyy] = String(payload.fechaDisplay).split('/');
    const [hh, minute] = String(payload.horaInicio).split(':');
    if (dd && mm && yyyy && hh && minute) {
      start = new Date(
        Number(yyyy),
        Number(mm) - 1,
        Number(dd),
        Number(hh),
        Number(minute),
        0,
        0
      );
    }
  }

  if (!start || Number.isNaN(start.getTime())) {
    throw new Error('No se pudo interpretar la fecha de la solicitud.');
  }

  const tz = getAppTimeZone();
  const totalMinutes = Math.round(horas * 60);
  const end = new Date(start.getTime() + totalMinutes * 60000);

  let franja = String(payload.franja || '').trim();
  const franjaNormalizada = _normalizarFranja(franja);
  if (franjaNormalizada) {
    franja = franjaNormalizada;
  } else {
    const inicioStr = Utilities.formatDate(start, tz, 'HH:mm');
    const finStr = Utilities.formatDate(end, tz, 'HH:mm');
    franja = `${inicioStr}-${finStr}`;
  }

  const fechaDisplay = payload.fechaDisplay
    ? String(payload.fechaDisplay).trim()
    : Utilities.formatDate(start, tz, 'dd/MM/yyyy');

  const estadoSolicitud = payload && payload.estadoSolicitud != null
    ? String(payload.estadoSolicitud).trim()
    : '';

  return {
    key,
    campania,
    tipo,
    correo,
    horas,
    start,
    end,
    franja,
    fechaDisplay,
    estadoSolicitud
  };
}

function _actualizarSolicitudEnHoja(sheet, data) {
  if (!sheet) return null;

  const finder = sheet.createTextFinder(data.key).matchEntireCell(true).findNext();
  if (!finder) return null;

  const row = finder.getRow();
  const headerValues = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues();
  if (!headerValues.length) return null;

  const headerMap = headerValues[0].reduce((map, header, index) => {
    const key = String(header || '').trim();
    if (key) map[key] = index;
    return map;
  }, {});

  const colCampania = _findFirstIndex(headerMap, ['Campaña', 'Campana']);
  const colFecha = _findFirstIndex(headerMap, ['Fecha', 'Fecha reserva', 'Fecha inicio', 'Fecha Inicio']);
  const colHoras = _findFirstIndex(headerMap, ['HORAS', 'Horas', 'Horas solicitadas', 'Horas reservadas']);
  const colFranja = _findFirstIndex(headerMap, ['FRANJA', 'Franja', 'Franja horaria', 'Horario', 'Horario reserva']);
  const colCorreo = _findFirstIndex(headerMap, ['Correo', 'Email', 'Mail']);
  const colTipo = _findFirstIndex(headerMap, ['Tipo', 'Tipo petición', 'Tipo Peticion', 'Tipo solicitud']);
  const colEstado = _findFirstIndex(headerMap, ['Estado solicitud', 'Estado', 'Estado Solicitud']);
  const colKey = _findFirstIndex(headerMap, ['key', 'Key', 'KEY']);

  let correo = data.correo;
  if (!correo && colCorreo >= 0) {
    correo = String(sheet.getRange(row, colCorreo + 1).getValue() || '').trim();
  }

  let tipoValue = data.tipo;
  if (!tipoValue && colTipo >= 0) {
    tipoValue = String(sheet.getRange(row, colTipo + 1).getValue() || '').trim();
  }

  const franjaParaGuardar = _normalizarFranja(data.franja) || data.franja;
  const fechaSerial = toSerialDate(data.start);
  const newKey = `${data.campania}${fechaSerial}${franjaParaGuardar}${correo}${tipoValue}`;

  if (colCampania >= 0) sheet.getRange(row, colCampania + 1).setValue(data.campania);
  if (colFecha >= 0) sheet.getRange(row, colFecha + 1).setValue(data.fechaDisplay);
  if (colHoras >= 0) sheet.getRange(row, colHoras + 1).setValue(data.horas);
  if (colFranja >= 0) sheet.getRange(row, colFranja + 1).setValue(franjaParaGuardar);
  if (colCorreo >= 0 && correo) sheet.getRange(row, colCorreo + 1).setValue(correo);
  if (colTipo >= 0 && tipoValue) sheet.getRange(row, colTipo + 1).setValue(tipoValue);
  if (colEstado >= 0 && data.estadoSolicitud) sheet.getRange(row, colEstado + 1).setValue(data.estadoSolicitud);
  if (colKey >= 0) sheet.getRange(row, colKey + 1).setValue(newKey);

  return {
    updated: true,
    key: newKey,
    row,
    sheet: sheet.getName()
  };
}

function tramitarSolicitudCobrar(options) {
  const context = getUserContext();
  ensureAuthorizedContext(context);

  if (!context.isAdmin && !context.isGestor) {
    throw new Error('No tienes permisos para tramitar solicitudes.');
  }

  if (!sheetResCobrar) {
    throw new Error('No se encontró la hoja de reservas de horas complementarias.');
  }

  const accionRaw = options && typeof options.accion === 'string'
    ? options.accion.trim().toLowerCase()
    : '';
  if (accionRaw !== 'aceptar' && accionRaw !== 'denegar') {
    throw new Error('Acción de tramitación no válida.');
  }

  const key = options && typeof options.key === 'string'
    ? options.key.trim()
    : '';
  const reservaId = options && typeof options.reservaId === 'string'
    ? options.reservaId.trim()
    : '';

  if (!key && !reservaId) {
    throw new Error('Falta el identificador de la solicitud.');
  }

  const dataRange = sheetResCobrar.getDataRange();
  const values = dataRange.getValues();
  if (!values.length) {
    throw new Error('No hay datos disponibles en la hoja de reservas complementarias.');
  }

  const headerRow = values[0];
  const headerMap = headerRow.reduce((map, header, index) => {
    const name = String(header || '').trim();
    if (name) map[name] = index;
    return map;
  }, {});

  const colKey = _findFirstIndex(headerMap, ['key', 'Key', 'KEY']);
  const colReservaId = _findFirstIndex(headerMap, [
    'ID reserva',
    'ID Reserva',
    'Id reserva',
    'Reserva ID',
    'ID'
  ]);
  const colEstado = _findFirstIndex(headerMap, [
    'Estado solic',
    'Estado solicitud',
    'Estado Solicitud',
    'Estado'
  ]);
  const colTipo = _findFirstIndex(headerMap, [
    'Tipo',
    'Tipo petición',
    'Tipo Peticion',
    'Tipo solicitud'
  ]);
  const colValidacion = _findFirstIndex(headerMap, [
    'Validación',
    'Validacion',
    'Validación solicitud',
    'Validacion solicitud'
  ]);

  const bodyRange = sheetResCobrar.getRange(2, 1, sheetResCobrar.getLastRow() - 1, sheetResCobrar.getLastColumn());
  const bodyValues = bodyRange.getValues();
  let targetRowIndex = -1;
  for (let i = 0; i < bodyValues.length; i++) {
    const row = bodyValues[i];
    const keyValue = colKey >= 0 ? String(row[colKey] || '').trim() : '';
    const reservaIdValue = colReservaId >= 0 ? String(row[colReservaId] || '').trim() : '';

    if ((key && keyValue === key) || (reservaId && reservaIdValue === reservaId)) {
      targetRowIndex = i;
      break;
    }
  }

  if (targetRowIndex === -1) {
    throw new Error('No se encontró la solicitud indicada.');
  }

  const rowValues = bodyValues[targetRowIndex];
  const estadoFinal = accionRaw === 'aceptar' ? 'ACEPTADA' : 'DENEGADA';
  const esAceptacion = accionRaw === 'aceptar';

  const tipoOriginal = colTipo >= 0 ? String(rowValues[colTipo] || '').trim() : '';
  const tipoOriginalNormalized = tipoOriginal.toLowerCase();
  const esExtra = tipoOriginalNormalized.indexOf('extra') > -1;
  const esComplementaria = tipoOriginalNormalized.indexOf('complementaria') > -1 || tipoOriginalNormalized === 'cobrar';
  const tipoBase = esExtra ? 'Extra' : (esComplementaria ? 'Complementaria' : 'Remunerada');
  const nuevoTipo = esAceptacion ? `${tipoBase} aceptada` : `${tipoBase} denegada`;

  if (colValidacion >= 0) {
    const validacion = esAceptacion ? 'OK' : 'KO';
    sheetResCobrar
      .getRange(targetRowIndex + 2, colValidacion + 1)
      .setValue(validacion);
    rowValues[colValidacion] = validacion;
  }

  if (colTipo >= 0) {
    sheetResCobrar
      .getRange(targetRowIndex + 2, colTipo + 1)
      .setValue(nuevoTipo);
    rowValues[colTipo] = nuevoTipo;
  }

  const correoIndex = _findFirstIndex(headerMap, ['Correo', 'Email', 'Mail']);
  const campaniaIndex = _findFirstIndex(headerMap, ['Campaña', 'Campana']);
  const fechaIndex = _findFirstIndex(headerMap, ['Fecha', 'Fecha reserva', 'Fecha inicio', 'Fecha Inicio']);
  const franjaIndex = _findFirstIndex(headerMap, ['FRANJA', 'Franja', 'Franja horaria', 'Horario', 'Horario reserva']);
  const horasIndex = _findFirstIndex(headerMap, ['HORAS', 'Horas', 'Horas solicitadas', 'Horas reservadas']);
  const tipoIndex = _findFirstIndex(headerMap, ['Tipo', 'Tipo petición', 'Tipo Peticion', 'Tipo solicitud']);

  const correoDestino = correoIndex >= 0 ? String(rowValues[correoIndex] || '').trim() : '';
  if (correoDestino && correoDestino.indexOf('@') > -1) {
    const tz = getAppTimeZone();
    const campania = campaniaIndex >= 0 ? String(rowValues[campaniaIndex] || '').trim() : '';
    const fechaRaw = fechaIndex >= 0 ? rowValues[fechaIndex] : '';
    const fechaDisplay = fechaRaw instanceof Date
      ? Utilities.formatDate(fechaRaw, tz, 'dd/MM/yyyy')
      : String(fechaRaw || '').trim();
    const franja = franjaIndex >= 0 ? String(rowValues[franjaIndex] || '').trim() : '';
    const horas = horasIndex >= 0 ? rowValues[horasIndex] : '';
    const tipo = tipoIndex >= 0 ? String(rowValues[tipoIndex] || '').trim() : '';
    const tipoAsunto = (typeof normalizeTipoReserva === 'function')
      ? normalizeTipoReserva(tipo || 'Complementaria')
      : (tipo || 'Complementaria');
    const reservaIdValue = colReservaId >= 0 ? String(rowValues[colReservaId] || '').trim() : '';
    const idReservaDisplay = reservaIdValue || reservaId || key || '';

    const asunto = `Solicitud ${estadoFinal.toLowerCase()} – Bolsa de horas (${tipoAsunto})`;
    const body = `
      <div style="font-family: Calibri, Arial, sans-serif; max-width:650px; margin:0 auto; background:#fff;">
        <div style="width:100%; text-align:center; margin:24px 0 32px;">
          <img src="${URL_LOGO_INTELCIA}" alt="Intelcia" style="width:100%; max-width:500px; border-radius:8px;">
        </div>
        <div style="color:#222; font-size:16px; margin-bottom:24px;">
          Tu solicitud ha sido <strong>${estadoFinal.toLowerCase()}</strong>.
        </div>
        <ul style="color:#C9006C; font-size:16px; margin-left:32px;">
          <li><b>ID reserva:</b> ${idReservaDisplay}</li>
          <li><b>Campaña:</b> ${campania}</li>
          <li><b>Fecha:</b> ${fechaDisplay}</li>
          <li><b>Horario:</b> ${franja}</li>
          <li><b>Horas:</b> ${horas}</li>
        </ul>
        <div style="margin-top:24px; font-size:15px;">Gracias</div>
      </div>
    `;

    MailApp.sendEmail({ to: correoDestino, subject: asunto, htmlBody: appendEmailFooter(body) });
  }

  const response = {
    message: `Solicitud ${estadoFinal.toLowerCase()} correctamente.`,
    estadoSolicitud: colEstado >= 0 ? String(rowValues[colEstado] || '').trim() : '',
    tipo: nuevoTipo
  };

  if (colKey >= 0) {
    response.key = String(rowValues[colKey] || '').trim();
  } else if (key) {
    response.key = key;
  }

  if (colReservaId >= 0) {
    response.reservaId = String(rowValues[colReservaId] || '').trim();
  } else if (reservaId) {
    response.reservaId = reservaId;
  }

  if (colEstado >= 0) {
    response.estadoSolicitud = String(rowValues[colEstado] || '').trim();
  }
  if (colValidacion >= 0) {
    response.validacion = String(rowValues[colValidacion] || '').trim();
  }

  registrarLogEvento(
    `Solicitud tramitada (${estadoFinal}) - ${response.reservaId || response.key || reservaId || key}`,
    context.email
  );

  return response;
}

function getMisReservas() {
  const context = getUserContext();
  ensureAuthorizedContext(context);

  const reservasTrabajar = _getMisReservasDeHoja(sheetResTrabajar, context, 'Trabajar');
  const reservasCobrar   = _getMisReservasDeHoja(sheetResCobrar,   context, 'Complementaria');
  const reservasLibrar   = _getMisReservasDeHoja(sheetResLibrar,   context, 'Librar');
  return [...reservasTrabajar, ...reservasCobrar, ...reservasLibrar].sort((a, b) => {
    const fA = parseDateDDMMYYYY(a.fecha);
    const fB = parseDateDDMMYYYY(b.fecha);
    if (fA < fB) return -1;
    if (fA > fB) return 1;
    if (a.tipo < b.tipo) return -1;
    if (a.tipo > b.tipo) return 1;
    return 0;
  });
}

function _buildContratoMapFromEmpleados() {
  const map = { byEmpleado: new Map(), byCorreo: new Map() };
  if (!sheetEmpleados) return map;

  const info = getEmpleadosHeaderInfo();
  if (!info || info.colContrato == null || info.colContrato < 0) return map;

  const lastRow = sheetEmpleados.getLastRow();
  if (lastRow < 2) return map;

  const values = sheetEmpleados.getRange(2, 1, lastRow - 1, info.totalColumns).getValues();

  values.forEach(row => {
    const contratoRaw = info.colContrato >= 0 ? row[info.colContrato] : '';
    const contrato = sanitizeUserText(contratoRaw, { maxLength: 120 });
    if (!contrato) return;

    const empleadoRaw = info.colEmpleado >= 0 ? row[info.colEmpleado] : '';
    const empleadoNormalized = normalizeString(empleadoRaw);
    if (empleadoNormalized) {
      map.byEmpleado.set(empleadoNormalized.toUpperCase(), contrato);
    }

    const correoRaw = info.colCorreo >= 0 ? row[info.colCorreo] : '';
    const correoNormalized = normalizeString(correoRaw);
    if (correoNormalized) {
      map.byCorreo.set(correoNormalized, contrato);
    }
  });

  return map;
}

function _findContratoForSolicitud(item, contratoMap) {
  if (!item || !contratoMap) return '';

  const empleadoNormalized = normalizeString(item.numeroEmpleado);
  if (empleadoNormalized) {
    const key = empleadoNormalized.toUpperCase();
    if (contratoMap.byEmpleado.has(key)) {
      return contratoMap.byEmpleado.get(key);
    }
  }

  const correoNormalized = normalizeString(item.correo);
  if (correoNormalized && contratoMap.byCorreo.has(correoNormalized)) {
    return contratoMap.byCorreo.get(correoNormalized);
  }

  return '';
}

function _buildSolicitudesFilterForContext(context) {
  if (!context) return null;
  if (context.isAdmin) return null;

  if (context.isGestor) {
    const info = getContextCampaniasAccessInfo(context);
    const normalizedAllowed = (info && Array.isArray(info.normalized)) ? info.normalized : [];
    const allowedSet = new Set(normalizedAllowed);
    if (!allowedSet.size) {
      return () => false;
    }
    return (payload) => {
      const campaniaNormalized = normalizeCampaniaValue(payload && payload.campania);
      return campaniaNormalized && allowedSet.has(campaniaNormalized);
    };
  }

  const correoNormalized = normalizeString(context.email);
  if (!correoNormalized) {
    return () => false;
  }

  return (payload) => {
    const correo = normalizeString(payload && payload.correo);
    return correo && correo === correoNormalized;
  };
}

function _findContratoForUserContext(context) {
  if (!context || !context.email) return '';
  const record = findEmpleadoRecordByEmail(context.email);
  if (!record) return '';
  return sanitizeUserText(record.contrato || '', { maxLength: 120 });
}

function _resolveContratoForContext(item, context, contratoMap, contratoUsuario) {
  if (context && (context.isAdmin || context.isGestor)) {
    return _findContratoForSolicitud(item, contratoMap);
  }
  if (contratoUsuario) {
    return contratoUsuario;
  }
  return _findContratoForSolicitud(item, contratoMap);
}

function getSolicitudesAcumuladas() {
  const tz = getAppTimeZone();
  const context = getUserContext();
  ensureAuthorizedContext(context);

  const filterFn = _buildSolicitudesFilterForContext(context);
  const contratoMap = (context.isAdmin || context.isGestor)
    ? _buildContratoMapFromEmpleados()
    : null;
  const contratoUsuario = (!context.isAdmin && !context.isGestor)
    ? _findContratoForUserContext(context)
    : '';

  const solicitudesTrabajar = _getSolicitudesDeHoja(sheetResTrabajar, 'Trabajar', tz, { filterFn });
  const solicitudesCobrar = _getSolicitudesDeHoja(sheetResCobrar, 'Complementaria', tz, { filterFn });
  const solicitudesLibrar = _getSolicitudesDeHoja(sheetResLibrar, 'Librar', tz, { filterFn });
  const visibles = [
    ...solicitudesTrabajar,
    ...solicitudesCobrar,
    ...solicitudesLibrar
  ];

  return visibles
    .sort((a, b) => b._timestamp - a._timestamp || a.tipo.localeCompare(b.tipo))
    .map(({ _timestamp, ...rest }) => ({
      ...rest,
      contrato: _resolveContratoForContext(rest, context, contratoMap, contratoUsuario)
    }));
}

function _getMisReservasDeHoja(hoja, context, tipoReserva) {
  if (!hoja) return [];

  const ctx = context || getUserContext();
  ensureAuthorizedContext(ctx);

  const tz = getAppTimeZone();
  const data = hoja.getDataRange().getValues();
  if (data.length < 2) return [];

  const headers = data[0];
  const C_CAMP = headers.indexOf('Campaña');
  const C_FEC = headers.indexOf('Fecha');
  const C_HORAS = headers.indexOf('HORAS');
  const C_FRANJA = headers.indexOf('FRANJA');
  const C_CORREO = headers.indexOf('Correo');
  const C_TIPO = headers.indexOf('Tipo');
  const C_VALID = headers.indexOf('Validación');
  const C_CLAVE = headers.indexOf('Clave');
  const C_ESTADO = headers.indexOf('Estado solic');
  const C_EMPLEADO = headers.indexOf('NºEmpleado');
  const C_IDRES = headers.indexOf('ID reserva');
  const C_KEY = headers.indexOf('key');

  const reservas = [];

  for (let i = 1; i < data.length; i++) {
    const r = data[i];
    const correo = (r[C_CORREO] || '').toString().trim();
    const campania = (r[C_CAMP] || '').toString().trim();

    if (!canAccessReserva(ctx, { campania, correo })) continue;

    const fechaRaw = C_FEC >= 0 ? r[C_FEC] : '';
    const fechaFormateada =
      fechaRaw instanceof Date
        ? Utilities.formatDate(_normalizeDate(fechaRaw), tz, 'dd/MM/yyyy')
        : String(fechaRaw || '');

    const tipoSheet = C_TIPO >= 0 ? String(r[C_TIPO] || '').trim() : '';
    const tipoRaw = tipoSheet || tipoReserva || '';
    const tipoFinal = (typeof normalizeTipoReserva === 'function')
      ? normalizeTipoReserva(tipoRaw)
      : tipoRaw;

    reservas.push({
      id: sanitizeUserText(r[C_IDRES] || '', { maxLength: 80 }),
      campania: sanitizeUserText(campania, { maxLength: 120 }),
      correo,
      empleado: sanitizeUserText(r[C_EMPLEADO] || '', { maxLength: 80 }),
      fecha: sanitizeUserText(fechaFormateada, { maxLength: 32 }),
      franja: sanitizeUserText(r[C_FRANJA] || '', { maxLength: 80 }),
      horas: r[C_HORAS] || 0,
      tipo: sanitizeUserText(tipoFinal, { maxLength: 80 }),
      estado: sanitizeUserText(r[C_ESTADO] || '', { maxLength: 80 }),
      validacion: sanitizeUserText(r[C_VALID] || '', { maxLength: 80 }),
      clave: sanitizeUserText(r[C_CLAVE] || '', { maxLength: 200 }),
      key: sanitizeUserText(C_KEY >= 0 ? String(r[C_KEY] || '').trim() : (r[C_CLAVE] || ''), { maxLength: 200 })
    });
  }

  return reservas;
}

function _getSolicitudesDeHoja(sheet, defaultTipo, tz, options) {
  if (!sheet) return [];
  const opts = options || {};
  const filterFn = typeof opts.filterFn === 'function' ? opts.filterFn : null;
  const values = sheet.getDataRange().getValues();
  if (!values.length) return [];

  const headerMap = values[0].reduce((map, header, index) => {
    const key = String(header || '').trim();
    if (key) map[key] = index;
    return map;
  }, {});

  const colCampania = _findFirstIndex(headerMap, ['Campaña', 'Campana']);
  const colCorreo = _findFirstIndex(headerMap, ['Correo', 'Email', 'Mail']);
  const colFecha = _findFirstIndex(headerMap, ['Fecha', 'Fecha reserva', 'Fecha inicio', 'Fecha Inicio']);
  const colFranja = _findFirstIndex(headerMap, ['FRANJA', 'Franja', 'Franja horaria', 'Horario', 'Horario reserva']);
  const colHoras = _findFirstIndex(headerMap, ['HORAS', 'Horas', 'Horas solicitadas', 'Horas reservadas']);
  const colTipo = _findFirstIndex(headerMap, ['Tipo', 'Tipo petición', 'Tipo Peticion', 'Tipo solicitud']);
  const colEstado = _findFirstIndex(headerMap, ['Estado solicitud', 'Estado', 'Estado Solicitud']);
  let colNumeroEmpleado = _findFirstIndex(headerMap, ['NºEmpleado', 'Nº Empleado', 'Num empleado', 'Numero empleado', 'NumeroEmpleado', 'NEmpleado']);
  if (colNumeroEmpleado === -1) {
    colNumeroEmpleado = 11; // Column L is index 11 (0-indexed)
  }
  const colKey = _findFirstIndex(headerMap, ['key', 'Key', 'KEY']);
  const colReservaId = _findFirstIndex(headerMap, ['ID reserva', 'ID Reserva', 'Id reserva', 'Reserva ID', 'ID']);

  const registros = [];

  values.slice(1).forEach(row => {
    if (!row.some(cell => cell !== '' && cell != null)) {
      return;
    }

    const campaniaValue = colCampania >= 0 ? String(row[colCampania] || '').trim() : '';
    const correoValue = colCorreo >= 0 ? String(row[colCorreo] || '').trim() : '';

    if (filterFn && !filterFn({ campania: campaniaValue, correo: correoValue })) {
      return;
    }

    const fechaRaw = colFecha >= 0 ? row[colFecha] : '';
    const fechaDate = _parseToDate(fechaRaw);
    const fechaDisplay = fechaDate
      ? Utilities.formatDate(fechaDate, tz, 'dd/MM/yyyy')
      : String(fechaRaw || '').trim();

    const horasRaw = colHoras >= 0 ? row[colHoras] : '';
    let horasDisplay;
    if (typeof horasRaw === 'number') {
      horasDisplay = Number.isFinite(horasRaw) ? horasRaw : '';
    } else {
      horasDisplay = String(horasRaw || '').trim();
    }

    const tipoRaw = colTipo >= 0 ? row[colTipo] : defaultTipo;
    const tipoFormatted = (() => {
      const valor = String(tipoRaw || defaultTipo || '').trim();
      if (typeof normalizeTipoReserva === 'function') {
        return valor ? normalizeTipoReserva(valor) : normalizeTipoReserva(defaultTipo || '');
      }
      if (!valor) return defaultTipo || '';
      return valor.charAt(0).toUpperCase() + valor.slice(1).toLowerCase();
    })();

    const estadoFormatted = colEstado >= 0
      ? String(row[colEstado] != null ? row[colEstado] : '').trim()
      : '';
    const keyValue = colKey >= 0 ? String(row[colKey] != null ? row[colKey] : '').trim() : '';

    const franjaValue = colFranja >= 0 ? String(row[colFranja] || '').trim() : '';
    const numeroEmpleadoValue = colNumeroEmpleado >= 0 ? String(row[colNumeroEmpleado] || '').trim() : '';
    const reservaIdValue = colReservaId >= 0 ? String(row[colReservaId] || '').trim() : '';

    registros.push({
      campania: sanitizeUserText(campaniaValue, { maxLength: 120 }),
      correo: sanitizeUserText(correoValue, { maxLength: 160 }),
      fecha: sanitizeUserText(fechaDisplay, { maxLength: 32 }),
      franja: sanitizeUserText(franjaValue, { maxLength: 80 }),
      horas: horasDisplay,
      tipo: sanitizeUserText(tipoFormatted, { maxLength: 80 }),
      estadoSolicitud: sanitizeUserText(estadoFormatted, { maxLength: 80 }),
      key: sanitizeUserText(keyValue, { maxLength: 200 }),
      numeroEmpleado: sanitizeUserText(numeroEmpleadoValue, { maxLength: 80 }),
      reservaId: sanitizeUserText(reservaIdValue, { maxLength: 80 }),
      _timestamp: fechaDate ? fechaDate.getTime() : 0
    });
  });

  return registros;
}
