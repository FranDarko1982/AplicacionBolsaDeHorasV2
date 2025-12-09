/**
 * reservas.gs
 * Lógica de disponibilidad y creación de reservas (trabajar, librar, cobrar).
 */

const HORAS_EXTRA_ANUAL_MAX = 80;
const HORAS_TRABAJO_DIARIO_MAX = 12;
const COMPLEMENTARIA_SEMANAL_LIMITS = {
  15: 4.5,
  20: 6,
  25: 7.5,
  30: 9,
  35: 10.5,
  38: 1
};

function getFirstFreeRow(sh) {
  const values = sh.getRange(2, 1, sh.getMaxRows() - 1, 1).getValues().flat();
  const idx = values.findIndex(v => v === '' || v == null);
  return (idx >= 0) ? idx + 2 : sh.getLastRow() + 1;
}

function _parseHorasContratoValue(value) {
  if (value == null) return null;
  if (typeof value === 'number' && Number.isFinite(value)) return value;
  const parsed = parseFloat(String(value).replace(',', '.'));
  return Number.isFinite(parsed) ? parsed : null;
}

function _getHorasContratoUsuario(email) {
  const normalizedEmail = normalizeString(email);
  if (!normalizedEmail || !sheetEmpleados) return null;

  const info = getEmpleadosHeaderInfo();
  if (!info || info.colCorreo == null || info.colCorreo < 0 || info.colContrato == null || info.colContrato < 0) {
    return null;
  }

  const lastRow = sheetEmpleados.getLastRow();
  if (lastRow < 2) return null;

  const values = sheetEmpleados
    .getRange(2, 1, lastRow - 1, info.totalColumns)
    .getValues();

  for (let i = 0; i < values.length; i++) {
    const row = values[i];
    const correoNormalized = normalizeString(row[info.colCorreo]);
    if (!correoNormalized || correoNormalized !== normalizedEmail) continue;

    return _parseHorasContratoValue(row[info.colContrato]);
  }

  return null;
}

function _getHorasDiariasUsuario(email) {
  const normalizedEmail = normalizeString(email);
  if (!normalizedEmail || !sheetEmpleados) return 0;

  const info = getEmpleadosHeaderInfo();
  if (!info || info.colCorreo == null || info.colCorreo < 0 || info.colHorasDiaria == null || info.colHorasDiaria < 0) {
    return 0;
  }

  const lastRow = sheetEmpleados.getLastRow();
  if (lastRow < 2) return 0;

  const values = sheetEmpleados
    .getRange(2, 1, lastRow - 1, info.totalColumns)
    .getValues();

  for (let i = 0; i < values.length; i++) {
    const row = values[i];
    const correoNormalized = normalizeString(row[info.colCorreo]);
    if (!correoNormalized || correoNormalized !== normalizedEmail) continue;

    return _parseHorasValue(row[info.colHorasDiaria], 0);
  }

  return 0;
}

function _getIsoWeekInfo(date) {
  const d = _normalizeDate(date);
  d.setHours(0, 0, 0, 0);
  const day = d.getDay() || 7;
  d.setDate(d.getDate() + 4 - day);
  const yearStart = new Date(d.getFullYear(), 0, 1);
  const weekNo = Math.ceil((((d - yearStart) / 86400000) + 1) / 7);
  return { year: d.getFullYear(), week: weekNo };
}

function _isSameDay(dateA, dateB) {
  if (!(dateA instanceof Date) || !(dateB instanceof Date)) return false;
  const a = _normalizeDate(dateA);
  const b = _normalizeDate(dateB);
  return a.getFullYear() === b.getFullYear() &&
    a.getMonth() === b.getMonth() &&
    a.getDate() === b.getDate();
}

function _parseHorasValue(value, fallback) {
  if (typeof value === 'number' && Number.isFinite(value)) return value;
  const parsed = parseFloat(String(value || '').replace(',', '.'));
  if (Number.isFinite(parsed)) return parsed;
  return typeof fallback === 'number' && Number.isFinite(fallback) ? fallback : 0;
}

function _getReservasRemuneradasUsuario(email) {
  if (!sheetResCobrar) return [];

  const normalizedEmail = normalizeString(email);
  if (!normalizedEmail) return [];

  const lastRow = sheetResCobrar.getLastRow();
  if (lastRow < 2) return [];

  const lastCol = sheetResCobrar.getLastColumn();
  const headers = sheetResCobrar.getRange(1, 1, 1, lastCol).getValues()[0] || [];
  const headerMap = headers.reduce((map, header, index) => {
    const key = String(header || '').trim();
    if (key) map[key] = index;
    return map;
  }, {});

  const colCorreo = _findFirstIndex(headerMap, ['Correo', 'Email', 'Mail']);
  const colFecha = _findFirstIndex(headerMap, ['Fecha', 'Fecha reserva', 'Fecha inicio', 'Fecha Inicio']);
  const colHoras = _findFirstIndex(headerMap, ['HORAS', 'Horas', 'Horas solicitadas', 'Horas reservadas']);
  const colTipo = _findFirstIndex(headerMap, ['Tipo', 'Tipo petición', 'Tipo Peticion', 'Tipo solicitud']);
  const colEstado = _findFirstIndex(headerMap, ['Estado solic', 'Estado solicitud', 'Estado Solicitud', 'Estado']);

  const values = sheetResCobrar.getRange(2, 1, lastRow - 1, lastCol).getValues();
  const reservas = [];

  values.forEach(row => {
    const correoValor = colCorreo >= 0 ? row[colCorreo] : row[5];
    const correoNormalized = normalizeString(correoValor);
    if (!correoNormalized || correoNormalized !== normalizedEmail) return;

    const fechaRaw = colFecha >= 0 ? row[colFecha] : '';
    const fecha = _parseToDate(fechaRaw);
    if (!fecha) return;

    const horas = _parseHorasValue(colHoras >= 0 ? row[colHoras] : 1, 1);
    const tipoRaw = colTipo >= 0 ? row[colTipo] : '';
    const estadoRaw = colEstado >= 0 ? row[colEstado] : '';

    const tipoNormalized = String(tipoRaw || '').trim().toLowerCase();
    const estadoNormalized = String(estadoRaw || '').trim().toLowerCase();

    const tipoBase = (() => {
      if (tipoNormalized.indexOf('extra') > -1) return 'extra';
      if (tipoNormalized.indexOf('complementaria') > -1 || tipoNormalized === 'cobrar') return 'complementaria';
      return '';
    })();

    const estado = (() => {
      if (estadoNormalized.indexOf('deneg') > -1 || tipoNormalized.indexOf('deneg') > -1) return 'denegada';
      if (
        estadoNormalized.indexOf('acept') > -1 ||
        estadoNormalized.indexOf('aprob') > -1 ||
        tipoNormalized.indexOf('acept') > -1
      ) {
        return 'aceptada';
      }
      return 'pendiente';
    })();

    reservas.push({
      fecha,
      horas,
      tipo: tipoBase || tipoNormalized || '',
      estado
    });
  });

  return reservas;
}

function _getHorasReservadasDiaTrabajoRemuneradas(email, fecha) {
  const normalizedEmail = normalizeString(email);
  if (!normalizedEmail) return 0;

  const targetDate = _normalizeDate(fecha);
  if (!(targetDate instanceof Date) || Number.isNaN(targetDate.getTime())) return 0;

  const sheets = [sheetResTrabajar, sheetResCobrar];
  let total = 0;

  sheets.forEach(sh => {
    if (!sh) return;
    const lastRow = sh.getLastRow();
    if (lastRow < 2) return;
    const lastCol = sh.getLastColumn();
    const headers = sh.getRange(1, 1, 1, lastCol).getValues()[0] || [];
    const headerMap = headers.reduce((map, header, index) => {
      const key = String(header || '').trim();
      if (key) map[key] = index;
      return map;
    }, {});

    const colCorreo = _findFirstIndex(headerMap, ['Correo', 'Email', 'Mail']);
    const colFecha = _findFirstIndex(headerMap, ['Fecha', 'Fecha reserva', 'Fecha inicio', 'Fecha Inicio']);
    const colHoras = _findFirstIndex(headerMap, ['HORAS', 'Horas', 'Horas solicitadas', 'Horas reservadas']);
    const colEstado = _findFirstIndex(headerMap, ['Estado solic', 'Estado solicitud', 'Estado Solicitud', 'Estado']);

    const values = sh.getRange(2, 1, lastRow - 1, lastCol).getValues();
    values.forEach(row => {
      const correoNormalized = normalizeString(colCorreo >= 0 ? row[colCorreo] : row[5]);
      if (!correoNormalized || correoNormalized !== normalizedEmail) return;

      const fechaRaw = colFecha >= 0 ? row[colFecha] : row[1];
      const fechaReserva = _parseToDate(fechaRaw);
      if (!fechaReserva || !_isSameDay(fechaReserva, targetDate)) return;

      const estadoNormalized = String(colEstado >= 0 ? row[colEstado] : '').trim().toLowerCase();
      if (estadoNormalized.indexOf('deneg') > -1 || estadoNormalized.indexOf('cancel') > -1) return;

      const horas = _parseHorasValue(colHoras >= 0 ? row[colHoras] : 1, 1);
      total += horas;
    });
  });

  return total;
}

function _obtenerLimiteComplementaria(horasContrato) {
  const horas = Number(horasContrato);
  if (!Number.isFinite(horas)) return null;
  const key = Number.isInteger(horas) ? horas : Number(horas.toFixed(1));
  const limit = COMPLEMENTARIA_SEMANAL_LIMITS[key] != null
    ? COMPLEMENTARIA_SEMANAL_LIMITS[key]
    : COMPLEMENTARIA_SEMANAL_LIMITS[String(key)];
  return typeof limit === 'number' && Number.isFinite(limit) ? limit : null;
}

function _determinarTipoRemunerada(horasContrato) {
  const horas = Number(horasContrato);
  if (!Number.isFinite(horas)) {
    throw new Error('No se encontraron horas de contrato válidas en la hoja de Empleados (columna F).');
  }
  return horas >= 39 ? 'Extra' : 'Complementaria';
}

function _assertLimiteHorasExtra(email, horasSolicitadas, fecha) {
  const year = fecha.getFullYear();
  const reservas = _getReservasRemuneradasUsuario(email);
  const horasAcumuladas = reservas
    .filter(r => r && r.tipo === 'extra' && r.fecha && r.fecha.getFullYear() === year)
    .filter(r => r.estado !== 'denegada')
    .reduce((sum, r) => sum + (Number(r.horas) || 0), 0);

  const total = horasAcumuladas + horasSolicitadas;
  if (total > HORAS_EXTRA_ANUAL_MAX) {
    throw new Error(
      `Has alcanzado el límite anual de horas extra (${HORAS_EXTRA_ANUAL_MAX}h). ` +
      `Acumuladas este año: ${horasAcumuladas}h. Solicitud actual: ${horasSolicitadas}h.`
    );
  }
}

function _assertLimiteHorasComplementarias(email, horasSolicitadas, fecha, horasContrato) {
  const limiteSemanal = _obtenerLimiteComplementaria(horasContrato);
  if (!Number.isFinite(limiteSemanal)) {
    throw new Error('No hay un límite semanal configurado para tus horas complementarias. Contacta con tu responsable.');
  }

  const objetivoSemana = _getIsoWeekInfo(fecha);
  const reservas = _getReservasRemuneradasUsuario(email);
  const horasSemana = reservas
    .filter(r => r && r.tipo === 'complementaria' && r.estado !== 'denegada')
    .filter(r => {
      const infoSemana = _getIsoWeekInfo(r.fecha);
      return infoSemana.year === objetivoSemana.year && infoSemana.week === objetivoSemana.week;
    })
    .reduce((sum, r) => sum + (Number(r.horas) || 0), 0);

  const total = horasSemana + horasSolicitadas;
  if (total > limiteSemanal) {
    throw new Error(
      `Superas el límite semanal de horas complementarias (${limiteSemanal}h). ` +
      `Ya tienes ${horasSemana}h registradas para esta semana.`
    );
  }
}

function _assertLimiteHorasDiarias(email, horasSolicitadas, fecha, horasDiariaBase) {
  const base = Number.isFinite(horasDiariaBase) ? horasDiariaBase : 0;
  const horasReservadasDia = _getHorasReservadasDiaTrabajoRemuneradas(email, fecha);
  const total = base + horasReservadasDia + horasSolicitadas;
  if (total > HORAS_TRABAJO_DIARIO_MAX) {
    const restante = Math.max(0, HORAS_TRABAJO_DIARIO_MAX - base - horasReservadasDia);
    const restanteTexto = restante > 0
      ? `solo puedes pedir ${restante}h más para ese día.`
      : 'no puedes pedir más horas para ese día.';
    throw new Error(
      `Superas el límite diario de ${HORAS_TRABAJO_DIARIO_MAX}h. ` +
      `Tu jornada es de ${base}h y ya tienes ${horasReservadasDia}h solicitadas para ese día; ` +
      `${restanteTexto}`
    );
  }
}

function _validarYDeterminarTipoRemunerada(context, horasSolicitadas, fechaInicio) {
  const horasContrato = _getHorasContratoUsuario(context.email);
  if (horasContrato == null) {
    throw new Error('No se localizaron tus horas de contrato en la hoja de Empleados. Revisa la columna F.');
  }

  const tipo = _determinarTipoRemunerada(horasContrato);
  if (tipo === 'Extra') {
    _assertLimiteHorasExtra(context.email, horasSolicitadas, fechaInicio);
  } else {
    _assertLimiteHorasComplementarias(context.email, horasSolicitadas, fechaInicio, horasContrato);
  }

  return tipo;
}

function _buildReservaSlotKey(fecha, franja) {
  const fechaNormalizada = fecha instanceof Date ? _normalizeDate(fecha) : _parseToDate(fecha);
  const franjaNormalizada = _normalizarFranja(franja);
  if (!fechaNormalizada || !franjaNormalizada) return null;
  const serial = toSerialDate(fechaNormalizada);
  return `${serial}__${franjaNormalizada}`;
}

function _getExistingReservaSlotKeys(campaniaNormalized, emailNormalized) {
  const keys = new Set();
  if (!campaniaNormalized || !emailNormalized) return keys;

  const sheets = [sheetResTrabajar, sheetResCobrar, sheetResLibrar];
  sheets.forEach(sh => {
    if (!sh) return;
    const lastRow = sh.getLastRow();
    if (lastRow < 2) return;
    const values = sh.getRange(2, 1, lastRow - 1, 7).getValues();
    values.forEach(row => {
      const campaniaRow = normalizeCampaniaValue(row[0]);
      const correoRow = normalizeString(row[5]);
      if (campaniaRow !== campaniaNormalized || correoRow !== emailNormalized) return;
      const key = _buildReservaSlotKey(row[1], row[3]);
      if (key) keys.add(key);
    });
  });

  return keys;
}

function _assertNoReservaDuplicada(campania, email, slots) {
  if (!Array.isArray(slots) || !slots.length) return;
  const campaniaNormalized = normalizeCampaniaValue(campania);
  const emailNormalized = normalizeString(email);
  if (!campaniaNormalized || !emailNormalized) return;

  const existingKeys = _getExistingReservaSlotKeys(campaniaNormalized, emailNormalized);
  const tz = getAppTimeZone();

  for (let i = 0; i < slots.length; i++) {
    const slot = slots[i] || {};
    const key = _buildReservaSlotKey(slot.fecha, slot.franja);
    if (!key) continue;
    if (existingKeys.has(key)) {
      const fechaTexto = slot.fecha instanceof Date
        ? Utilities.formatDate(slot.fecha, tz, 'dd/MM/yyyy')
        : String(slot.fecha || '');
      const franjaTexto = _normalizarFranja(slot.franja) || slot.franja;
      throw new Error(
        `Ya tienes una solicitud registrada para ${fechaTexto} en la franja ${franjaTexto}. ` +
        'No puedes reservar el mismo tramo dos veces.'
      );
    }
  }
}

function getHorasDisponibles(campania, startISO, endISO) {
  const context = getUserContext();
  ensureAuthorizedContext(context);
  const resolvedCampania = resolveCampaniaForContext(campania, context, { allowEmpty: true });
  return _getHorasDisponibles(sheetHoras, sheetResTrabajar, resolvedCampania, startISO, endISO, context);
}

function getHorasDisponiblesLibrar(campania, startISO, endISO) {
  const context = getUserContext();
  ensureAuthorizedContext(context);
  const resolvedCampania = resolveCampaniaForContext(campania, context, { allowEmpty: true });
  return _getHorasDisponibles(sheetHorasLibrar, sheetResLibrar, resolvedCampania, startISO, endISO, context);
}

function _getHorasDisponibles(sheetHorasObj, sheetResObj, campania, startISO, endISO, context) {
  const ctx = context || getUserContext();
  ensureAuthorizedContext(ctx);
  const normalizedCampania = normalizeCampaniaValue(campania);

  const start = new Date(startISO);
  const end   = new Date(endISO);

  const shBase = sheetHorasObj;
  const rows   = shBase.getDataRange().getValues().slice(1);
  const eventos = [];

  rows.forEach(r => {
    const rawCampania = String(r[COL.CAMPAÑA] || '').trim();
    const rowCampaniaNormalized = normalizeCampaniaValue(rawCampania);

    if (normalizedCampania) {
      if (rowCampaniaNormalized !== normalizedCampania) return;
    } else if (!ctx.isAdmin) {
      if (!isCampaniaAllowedForContext(ctx, rawCampania)) {
        return;
      }
    }

    const fechaStr    = r[COL.FECHA];
    const franja      = r[COL.FRANJA];
    const disponible  = +r[COL.DISPON] || 0;
    if (!fechaStr || !franja || disponible <= 0) return;

    const baseDate = _parseToDate(fechaStr);
    if (!baseDate) return;

    const [hIniStr] = String(franja).split('-');
    if (!hIniStr) return;
    const [h0Raw, m0Raw] = hIniStr.split(':');
    const h0 = Number(h0Raw);
    const m0 = Number(m0Raw);

    const inicio = new Date(baseDate);
    inicio.setHours(
      Number.isFinite(h0) ? h0 : 0,
      Number.isFinite(m0) ? m0 : 0,
      0,
      0
    );
    if (inicio < start || inicio >= end) return;

    const fin = new Date(inicio.getTime() + 3600000);

    eventos.push({
      start    : toLocalIso(inicio),
      end      : toLocalIso(fin),
      title    : disponible + ' h',
      className: [
        sheetHorasObj === sheetHorasLibrar
          ? 'fc-event-horas-librar'
          : 'fc-event-horas'
      ]
    });
  });

  return eventos;
}

function comprobarDisponibilidadContinua(sheetHorasObj, campania, startISO, horas) {
  const context = getUserContext();
  ensureAuthorizedContext(context);
  const resolvedCampania = resolveCampaniaForContext(campania, context, {
    allowEmpty: context.isAdmin
  });
  const normalizedCampania = normalizeCampaniaValue(resolvedCampania);

  const tz  = getAppTimeZone();
  const ini = new Date(startISO);
  const fechaStr = Utilities.formatDate(ini, tz, 'dd/MM/yyyy');

  const datos = sheetHorasObj.getDataRange().getValues();
  const disponibles = new Set();

  for (let i = 1; i < datos.length; i++) {
    const r = datos[i];

    if (normalizedCampania) {
      const rowCampaniaNormalized = normalizeCampaniaValue(r[COL.CAMPAÑA]);
      if (rowCampaniaNormalized !== normalizedCampania) continue;
    } else if (!context.isAdmin) {
      const rawCampania = String(r[COL.CAMPAÑA] || '').trim();
      if (!isCampaniaAllowedForContext(context, rawCampania)) continue;
    }

    const celdaFecha = r[COL.FECHA];
    const fechaCelda = (celdaFecha instanceof Date)
      ? Utilities.formatDate(celdaFecha, tz, 'dd/MM/yyyy')
      : String(celdaFecha).trim();

    if (fechaCelda !== fechaStr) continue;

    const disp = +r[COL.DISPON] || 0;
    if (disp <= 0) continue;

    const franjaNorm = _normalizarFranja(r[COL.FRANJA]);
    if (franjaNorm) disponibles.add(franjaNorm);
  }

  for (let k = 0; k < horas; k++) {
    const dIni = new Date(ini.getTime() + k * 3600000);
    const dFin = new Date(dIni.getTime() + 3600000);
    const esperada = _normalizarFranja(
      Utilities.formatDate(dIni, tz, 'HH:mm') + '-' +
      Utilities.formatDate(dFin, tz, 'HH:mm')
    );

    if (!disponibles.has(esperada)) {
      Logger.log('Falta franja: ' + esperada);
      Logger.log('Disponibles: ' + Array.from(disponibles).join(', '));
      return false;
    }
  }

  return true;
}

function reservarVariasHoras(campania, startISO, horas) {
  const context = getUserContext();
  ensureAuthorizedContext(context);
  let startDate;
  if (typeof startISO === 'number') {
    startDate = new Date(startISO);
  } else if (typeof startISO === 'string') {
    startDate = new Date(startISO);
  } else {
    throw new Error('Parámetro startISO inválido');
  }
  if (Number.isNaN(startDate.getTime())) {
    throw new Error('Parámetro startISO inválido');
  }
  const resolvedCampania = resolveCampaniaForContext(campania, context);
  return _reservarVariasHoras('Trabajar', sheetResTrabajar, resolvedCampania, startDate, horas, context);
}

function reservarVariasHorasCobrar(campania, startISO, horas) {
  const context = getUserContext();
  ensureAuthorizedContext(context);
  let startDate;
  if (typeof startISO === 'number') {
    startDate = new Date(startISO);
  } else if (typeof startISO === 'string') {
    startDate = new Date(startISO);
  } else {
    throw new Error('Parámetro startISO inválido');
  }
  if (Number.isNaN(startDate.getTime())) {
    throw new Error('Parámetro startISO inválido');
  }
  const resolvedCampania = resolveCampaniaForContext(campania, context);
  return _reservarVariasHoras('Remunerada', sheetResCobrar, resolvedCampania, startDate, horas, context);
}

function reservarHoraLibrar(campania, startISO) {
  const context = getUserContext();
  ensureAuthorizedContext(context);
  const resolvedCampania = resolveCampaniaForContext(campania, context);
  return _reservarHora('Librar', sheetResLibrar, resolvedCampania, startISO, context);
}

function reservarVariasHorasLibrar(campania, startISO, horas) {
  const context = getUserContext();
  ensureAuthorizedContext(context);
  let startDate;
  if (typeof startISO === 'number') {
    startDate = new Date(startISO);
  } else if (typeof startISO === 'string') {
    startDate = new Date(startISO);
  } else {
    throw new Error('Parámetro startISO inválido');
  }
  if (Number.isNaN(startDate.getTime())) {
    throw new Error('Parámetro startISO inválido');
  }
  const resolvedCampania = resolveCampaniaForContext(campania, context);
  return _reservarVariasHoras('Librar', sheetResLibrar, resolvedCampania, startDate, horas, context);
}

function _reservarHora(tipo, sheetResObj, campania, startISO, context) {
  const ctx = context || getUserContext();
  ensureAuthorizedContext(ctx);
  const resolvedCampania = resolveCampaniaForContext(campania, ctx);
  const campaniaForStorage = sanitizeUserText(resolvedCampania, { maxLength: 120 }) || String(resolvedCampania || '');

  const tz   = getAppTimeZone();
  const ini  = new Date(startISO);
  const fin  = new Date(ini.getTime() + 3600000);
  const franja = Utilities.formatDate(ini, tz, 'HH:00') + '-' +
                 Utilities.formatDate(fin, tz, 'HH:00');
  const fechaSerial = Math.floor(
    (Date.UTC(ini.getFullYear(), ini.getMonth(), ini.getDate()) -
     Date.UTC(1899, 11, 30)) / 86400000
  );
  const email = ctx.email || Session.getActiveUser().getEmail() || '';
  const fechaSoloTexto = Utilities.formatDate(ini, tz, 'dd/MM/yyyy');
  const tipoUpper = String(tipo || '').toUpperCase();
  const esComplementaria = tipoUpper === 'COMPLEMENTARIA' || tipoUpper === 'COBRAR';
  const tipoFinal = esComplementaria ? 'Complementaria' : tipo;
  const tipoKey = esComplementaria ? 'Trabajar' : tipo;
  const keyReserva = campaniaForStorage + fechaSerial + franja + email + tipoKey;
  const reservaId = generateReservaId();

  let sh = sheetResObj;
  ensureReservaIdColumn(sh);

  _assertNoReservaDuplicada(campaniaForStorage, email, [{ fecha: ini, franja }]);

  const targetRow = getFirstFreeRow(sh);
  sh.getRange(targetRow, 1, 1, 7).setValues([[
    campaniaForStorage,
    fechaSoloTexto,
    1,
    franja,
    keyReserva,
    email,
    tipoFinal
  ]]);
  sh.getRange(targetRow, 11).setValue(reservaId);

  sendConfirmationEmail(tipoFinal, campaniaForStorage, ini, franja.split('-')[0], franja.split('-')[1], 1, email, reservaId);

  registrarLogEvento(
    `Reserva creada [${tipoFinal}] - ${campaniaForStorage} - ${reservaId}`,
    ctx.email || email
  );

  if (esComplementaria) {
    return [
      'Tu solicitud se ha enviado correctamente.',
      `ID de la solicitud: ${reservaId}`,
      'Debe esperar la confirmación por parte de su campaña antes de que la solicitud sea efectiva.'
    ].join('\n');
  }

  return `Solicitud registrada para ${campaniaForStorage} ${franja} (${fechaSoloTexto}) [${tipoFinal}]. ID de reserva: ${reservaId}`;
}

function _reservarVariasHoras(tipo, sheetResObj, campania, startDate, horas, context) {
  const ctx = context || getUserContext();
  ensureAuthorizedContext(ctx);
  const resolvedCampania = resolveCampaniaForContext(campania, ctx);
  const campaniaForStorage = sanitizeUserText(resolvedCampania, { maxLength: 120 }) || String(resolvedCampania || '');
  const horasSolicitadas = Number(horas);
  if (!Number.isFinite(horasSolicitadas) || horasSolicitadas <= 0) {
    throw new Error('Las horas solicitadas no son válidas.');
  }
  const tipoUpper = String(tipo || '').toUpperCase();
  const esRemuneradaInput = (
    tipoUpper === 'REMUNERADA' ||
    tipoUpper === 'COMPLEMENTARIA' ||
    tipoUpper === 'COBRAR' ||
    tipoUpper === 'EXTRA'
  );

  const tz    = getAppTimeZone();
  const ini   = new Date(startDate);
  if (Number.isNaN(ini.getTime())) {
    throw new Error('Fecha de inicio inválida');
  }
  const email = ctx.email || Session.getActiveUser().getEmail() || '';
  const sh    = sheetResObj;
  ensureReservaIdColumn(sh);
  const reservaId = generateReservaId();
  const horasDiariasContrato = _getHorasDiariasUsuario(email);

  if (tipoUpper !== 'LIBRAR') {
    _assertLimiteHorasDiarias(email, horasSolicitadas, ini, horasDiariasContrato);
  }

  let tipoFinal = tipo;
  let esRemunerada = esRemuneradaInput;
  let sheetHorasObj = (tipo === 'Librar') ? sheetHorasLibrar : sheetHoras;

  if (esRemunerada) {
    tipoFinal = _validarYDeterminarTipoRemunerada(ctx, horasSolicitadas, ini);
  }

  const tipoUpperFinal = String(tipoFinal || '').toUpperCase();
  const esComplementaria = tipoUpperFinal.indexOf('COMPLEMENTARIA') > -1;
  const esExtra = tipoUpperFinal.indexOf('EXTRA') > -1;
  esRemunerada = esRemunerada || esComplementaria || esExtra;

  if (esRemunerada && !puedeCobrarCampania(resolvedCampania)) {
    throw new Error(`La campaña "${resolvedCampania}" no tiene habilitada la opción de horas remuneradas.`);
  }

  if (!comprobarDisponibilidadContinua(sheetHorasObj, resolvedCampania, ini, horasSolicitadas)) {
    throw new Error(
      "El tramo seleccionado no está completamente disponible; hay horas intermedias ya reservadas. " +
      "Prueba con otro horario o solicita menos horas seguidas."
    );
  }

  const firstRow = getFirstFreeRow(sh);
  const rows     = [];
  let primerFranja, ultimaFranja, fechaTexto;
  const slots    = [];

  for (let h = 0; h < horasSolicitadas; h++) {
    const inicio      = new Date(ini.getTime() + h * 3600000);
    const strFranja   = formatFranja(inicio, tz);
    const fechaSolo   = Utilities.formatDate(inicio, tz, 'dd/MM/yyyy');
    const fechaSerial = toSerialDate(inicio);
    const tipoKey     = esRemunerada ? 'Trabajar' : tipo;
    const keyReserva  = `${campaniaForStorage}${fechaSerial}${strFranja}${email}${tipoKey}`;

    rows.push([
      campaniaForStorage,
      fechaSolo,
      1,
      strFranja,
      keyReserva,
      email,
      tipoFinal
    ]);
    slots.push({ fecha: inicio, franja: strFranja });

    if (h === 0)         primerFranja = strFranja.split('-')[0];
    if (h === horasSolicitadas - 1) ultimaFranja = strFranja.split('-')[1];
    fechaTexto = fechaSolo;
  }

  _assertNoReservaDuplicada(campaniaForStorage, email, slots);

  sh.getRange(firstRow, 1, rows.length, 7).setValues(rows);
  const reservaIdValues = rows.map(() => [reservaId]);
  sh.getRange(firstRow, 11, reservaIdValues.length, 1).setValues(reservaIdValues);

  sendConfirmationEmail(tipoFinal, campaniaForStorage, ini, primerFranja, ultimaFranja, horasSolicitadas, email, reservaId);

  registrarLogEvento(
    `Reserva creada [${tipoFinal}] - ${campaniaForStorage} - ${reservaId}`,
    ctx.email || email
  );

  if (esRemunerada) {
    return [
      'Tu solicitud se ha enviado correctamente.',
      `ID de la solicitud: ${reservaId}`,
      `Tipo: ${tipoFinal}.`,
      'Debe esperar la confirmación por parte de su campaña antes de que la solicitud sea efectiva.'
    ].join('\n');
  }

  return `Solicitud registrada para ${campaniaForStorage} ${fechaTexto} de ${primerFranja} a ${ultimaFranja} (${horasSolicitadas}h) [${tipoFinal}]. ID de reserva: ${reservaId}. Se ha enviado un email de confirmación.`;
}

function ensureReservaIdColumn(sheet) {
  if (!sheet) return;
  const headerCell = sheet.getRange(1, 11);
  if (!String(headerCell.getValue() || '').trim()) {
    headerCell.setValue('ID reserva');
  }
}

function generateReservaId() {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const props = PropertiesService.getScriptProperties();
    let current = parseInt(props.getProperty(RESERVA_ID_PROP_KEY), 10);
    if (isNaN(current) || current < 0) {
      current = computeHighestReservaId();
    }
    const next = (current || 0) + 1;
    props.setProperty(RESERVA_ID_PROP_KEY, String(next));
    return formatReservaIdNumber(next);
  } finally {
    lock.releaseLock();
  }
}

function computeHighestReservaId() {
  const highest = Math.max(
    getHighestReservaIdFromSheet(sheetResTrabajar),
    getHighestReservaIdFromSheet(sheetResCobrar),
    getHighestReservaIdFromSheet(sheetResLibrar)
  );
  const props = PropertiesService.getScriptProperties();
  props.setProperty(RESERVA_ID_PROP_KEY, String(highest || 0));
  return highest || 0;
}

function getHighestReservaIdFromSheet(sheet) {
  if (!sheet) return 0;
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return 0;
  const values = sheet.getRange(2, 11, lastRow - 1, 1).getValues().flat();
  let max = 0;
  values.forEach(id => {
    const parsed = parseReservaIdNumber(id);
    if (parsed != null && parsed > max) max = parsed;
  });
  return max;
}

function parseReservaIdNumber(value) {
  if (value == null) return null;
  const match = String(value).trim().match(/^BH(\d{8})$/i);
  if (!match) return null;
  return parseInt(match[1], 10);
}

function formatReservaIdNumber(number) {
  return `BH${String(number).padStart(8, '0')}`;
}

function formatFranja(date, tz) {
  const inicio = Utilities.formatDate(date, tz, 'HH:00');
  const fin    = Utilities.formatDate(new Date(date.getTime() + 3600000), tz, 'HH:00');
  return `${inicio}-${fin}`;
}

function toSerialDate(date) {
  return Math.floor(
    (Date.UTC(date.getFullYear(), date.getMonth(), date.getDate()) -
     Date.UTC(1899, 11, 30)) / 86400000
  );
}

function sendConfirmationEmail(tipo, campania, ini, primer, ultima, horas, email, reservaId) {
  if (!email || email.indexOf('@') < 0) return;

  const tz         = getAppTimeZone();
  const tipoUpper  = String(tipo || '').toUpperCase();
  const esRemunerada =
    tipoUpper === 'COMPLEMENTARIA' ||
    tipoUpper === 'COBRAR' ||
    tipoUpper === 'EXTRA' ||
    tipoUpper === 'REMUNERADA';
  const tipoDisplay = tipo || '';
  const asunto     = `Solicitud registrada – Bolsa de horas (${tipoDisplay})`;
  const fechaLarga = `Madrid, a ${Utilities.formatDate(ini, tz, 'd')} de ${getNombreMes(ini.getMonth())} de ${ini.getFullYear()}`;
  const horario    = `${primer} - ${ultima}`;
  const idHtml     = reservaId ? `<li><b>ID de reserva:</b> ${reservaId}</li>` : '';

  const introduccionHtml = esRemunerada
    ? `
      <div style="margin-bottom:16px;">
        Desde <span style="color:#C9006C; font-weight:bold;">Intelcia Spanish Region</span> te informamos que tu solicitud se ha registrado correctamente.
      </div>
      <div style="margin-bottom:16px;">
        <b>ID de la solicitud:</b> ${reservaId}.
      </div>
      <div style="margin-bottom:16px;">
        Debe esperar la confirmación por parte de su campaña antes de que la solicitud sea efectiva.
      </div>
      <div style="margin-bottom:16px;">
        Te recordamos la petición que has realizado:
      </div>`
    : `
      <div style="margin-bottom:16px;">
        Desde <span style="color:#C9006C; font-weight:bold;">Intelcia Spanish Region</span> te informamos que tu solicitud ha sido aceptada. Te recordamos la petición que has realizado:
      </div>`;

  const notaFinalHtml = esRemunerada
    ? `
      <div style="font-size:15px; margin:14px 0 16px; color:#222;">
        Puedes cancelar esta solicitud hasta un día antes de la fecha que solicitaste trabajar o librar. Te recordamos que debes esperar la confirmación por parte de tu campaña antes de que la solicitud sea efectiva.
        Además, puedes realizar una nueva petición desde la aplicación 
        <span style="color:#C9006C; font-weight:bold;">Bolsa de horas</span> 
        <a href="${URL_APP}" style="color:#C9006C; text-decoration:underline;">(enlace a la aplicación)</a>.
      </div>`
    : `
      <div style="font-size:15px; margin:14px 0 16px; color:#222;">
        Puedes cancelar esta solicitud hasta un día antes de la fecha que solicitaste trabajar o librar. Te recordamos que puedes realizar una nueva petición desde la aplicación 
        <span style="color:#C9006C; font-weight:bold;">Bolsa de horas</span> 
        <a href="${URL_APP}" style="color:#C9006C; text-decoration:underline;">(enlace a la aplicación)</a>.
      </div>`;

  const body = `
    <div style="font-family: Calibri, Arial, sans-serif; max-width:650px; margin:0 auto; background:#fff;">
      <div style="width:100%; text-align:center; margin:24px 0 32px;">
        <img src="${URL_LOGO_INTELCIA}" alt="Intelcia" style="width:100%; max-width:500px; border-radius:8px;">
      </div>
      <div style="color:#222; font-size:16px; margin-bottom:24px;">
        En ${fechaLarga}
      </div>
      ${introduccionHtml}
      <ul style="color:#C9006C; font-size:16px; margin-left:32px;">
        ${idHtml}
        <li><b>Campaña:</b> ${campania}</li>
        <li><b>Fecha:</b> ${Utilities.formatDate(ini, tz, 'dd/MM/yyyy')}</li>
        <li><b>Horario:</b> ${horario}</li>
        <li><b>Horas:</b> ${horas}</li>
      </ul>
      ${notaFinalHtml}
      <div style="margin-top:24px; font-size:15px;">Gracias</div>
    </div>
  `;

  MailApp.sendEmail({ to: email, subject: asunto, htmlBody: appendEmailFooter(body) });
}
