/**
 * dashboard.gs
 * Construcción del panel de inicio y métricas asociadas a las reservas.
 */

function getInicioDashboardData() {
  const tz = getAppTimeZone();
  const hoy = _normalizeDate(new Date());
  const context = getUserContext();
  ensureAuthorizedContext(context);
  const { email, isAdmin, role } = context;
  const sanitizedCampania = sanitizeUserText(context.campania || '', { maxLength: 120 });
  const sanitizedCampanias = Array.isArray(context.campanias)
    ? context.campanias
        .map(value => sanitizeUserText(value, { maxLength: 120 }))
        .filter(Boolean)
    : (sanitizedCampania ? [sanitizedCampania] : []);

  const chartMonths = [];
  const chartHours = {};
  for (let offset = 5; offset >= 0; offset--) {
    const ref = new Date(hoy.getFullYear(), hoy.getMonth() - offset, 1);
    const key = `${ref.getFullYear()}-${ref.getMonth()}`;
    chartMonths.push({ key, label: _formatMonthLabel(ref) });
    chartHours[key] = 0;
  }

  const resultadoBase = {
    role,
    usuarioNombre: _obtenerNombreUsuario(),
    lastUpdated: Utilities.formatDate(new Date(), tz, 'dd/MM/yyyy HH:mm'),
    metrics: {
      totalSolicitudes: 0,
      proximasSolicitudes: 0,
      totalHorasTrabajar: 0,
      totalHorasLibrar: 0,
      saldo: 0,
      horasComplementariasPendientes: 0,
      horasComplementariasAceptadas: 0,
      horasComplementariasTotal: 0
    },
    proximasSolicitudes: [],
    chart: {
      labels: chartMonths.map(item => item.label),
      values: chartMonths.map(item => chartHours[item.key])
    }
  };

  if (!email && !isAdmin) {
    return resultadoBase;
  }

  const reservasVisibles = [];
  let horasTrabajar = 0;
  let horasLibrar = 0;
  let horasComplementariasPendientes = 0;
  let horasComplementariasAceptadas = 0;
  let horasComplementariasTotal = 0;

  [
    { sheet: sheetResTrabajar, tipo: 'Trabajar' },
    { sheet: sheetResCobrar, tipo: 'Complementaria' },
    { sheet: sheetResLibrar, tipo: 'Librar' }
  ].forEach(({ sheet, tipo }) => {
    if (!sheet) return;
    const values = sheet.getDataRange().getValues();
    if (!values.length) return;

    const headerMap = values[0].reduce((map, header, idx) => {
      const key = String(header || '').trim();
      if (key) map[key] = idx;
      return map;
    }, {});

    values.slice(1).forEach(row => {
      if (!row.some(cell => cell !== '' && cell != null)) return;
      const reserva = _mapReservaDashboard(row, headerMap, tipo);
      if (!reserva) return;
      const campaniaReserva = reserva.campania || reserva.sala || '';
      if (!canAccessReserva(context, { campania: campaniaReserva, correo: reserva.correo })) return;

      reservasVisibles.push(reserva);
      const tipoReserva = String(reserva.tipo || '').toLowerCase();
      const esRemunerada =
        tipoReserva.indexOf('complementaria') > -1 ||
        tipoReserva === 'cobrar' ||
        tipoReserva.indexOf('extra') > -1;

      if (esRemunerada) {
        horasComplementariasTotal += reserva.horasNumero;
        if (
          tipoReserva === 'complementaria' ||
          tipoReserva === 'cobrar' ||
          tipoReserva === 'extra'
        ) {
          horasComplementariasPendientes += reserva.horasNumero;
        }
        if (tipoReserva.indexOf('aceptada') > -1) {
          horasComplementariasAceptadas += reserva.horasNumero;
        }
      }

      if (tipoReserva === 'librar') {
        horasLibrar += reserva.horasNumero;
      } else if (tipoReserva === 'trabajar') {
        horasTrabajar += reserva.horasNumero;
      }

      if (reserva.fechaInicio) {
        const diffMonths = (hoy.getFullYear() - reserva.fechaInicio.getFullYear()) * 12 + (hoy.getMonth() - reserva.fechaInicio.getMonth());
        if (diffMonths >= 0 && diffMonths <= 5) {
          const key = `${reserva.fechaInicio.getFullYear()}-${reserva.fechaInicio.getMonth()}`;
          chartHours[key] = (chartHours[key] || 0) + reserva.horasNumero;
        }
      }
    });
  });

  const proximas = reservasVisibles
    .filter(reserva => reserva.fechaInicio && reserva.fechaInicio >= hoy)
    .sort((a, b) => a.fechaInicio - b.fechaInicio);

  const proximasFormateadas = proximas.slice(0, 5).map(reserva => {
    const fechaInicioStr = reserva.fechaInicio
      ? Utilities.formatDate(reserva.fechaInicio, tz, 'dd/MM/yyyy')
      : '';
    const fechaFinBase = reserva.fechaFin || reserva.fechaInicio;
    const fechaFinStr = fechaFinBase
      ? Utilities.formatDate(fechaFinBase, tz, 'dd/MM/yyyy')
      : '';
    const fechaDisplay = (fechaInicioStr && fechaFinStr && fechaInicioStr !== fechaFinStr)
      ? `${fechaInicioStr} - ${fechaFinStr}`
      : fechaInicioStr || fechaFinStr;

    return {
      campania: reserva.campania || reserva.sala,
      numeroEmpleado: reserva.numeroEmpleado,
      tipo: reserva.tipo,
      fecha: fechaDisplay,
      horario: reserva.franja || reserva.horario || reserva.horas
    };
  });

  return {
    role,
    email,
    campania: sanitizedCampania,
    campanias: sanitizedCampanias,
    authorized: context.authorized,
    usuarioNombre: resultadoBase.usuarioNombre,
    lastUpdated: resultadoBase.lastUpdated,
    metrics: {
      totalSolicitudes: reservasVisibles.length,
      proximasSolicitudes: proximas.length,
      totalHorasTrabajar: horasTrabajar,
      totalHorasLibrar: horasLibrar,
      saldo: horasLibrar - horasTrabajar,
      horasComplementariasPendientes,
      horasComplementariasAceptadas,
      horasComplementariasTotal
    },
    proximasSolicitudes: proximasFormateadas,
    chart: {
      labels: chartMonths.map(item => item.label),
      values: chartMonths.map(item => Number(chartHours[item.key] || 0))
    }
  };
}

function _mapReservaDashboard(row, headerMap, defaultTipo) {
  const getValue = (names) => {
    for (let i = 0; i < names.length; i++) {
      const name = names[i];
      if (name in headerMap) {
        return row[headerMap[name]];
      }
    }
    return '';
  };

  const fechaInicio = _parseToDate(getValue(['Fecha inicio', 'Fecha Inicio', 'Fecha', 'Fecha reserva']));
  const fechaFin = _parseToDate(getValue(['Fecha fin', 'Fecha Fin', 'Fecha final', 'Fecha fin reserva']));

  const campania = sanitizeUserText(String(getValue(['Campaña', 'Campana']) || '').trim(), { maxLength: 120 });
  const sala = sanitizeUserText(String(getValue(['Sala', 'Salas', 'Campaña', 'Campana']) || '').trim(), { maxLength: 120 });
  const centro = sanitizeUserText(String(getValue(['Centro', 'Site', 'Oficina', 'Sede']) || '').trim(), { maxLength: 120 });
  const ciudad = sanitizeUserText(String(getValue(['Ciudad', 'Localidad', 'Ubicación', 'Ubicacion']) || '').trim(), { maxLength: 120 });
  const franja = sanitizeUserText(String(getValue(['FRANJA', 'Franja', 'Franja horaria', 'Horario', 'Horario reserva']) || '').trim(), { maxLength: 80 });
  const horario = franja || sanitizeUserText(String(getValue(['Horario', 'Horario reserva']) || '').trim(), { maxLength: 80 });
  const horasRaw = getValue(['HORAS', 'Horas', 'Horas solicitadas', 'Horas reservadas']);
  const horas = sanitizeUserText(String(horasRaw != null ? horasRaw : '').trim(), { maxLength: 40 });
  let horasNumero = (() => {
    if (typeof horasRaw === 'number') {
      return Number.isFinite(horasRaw) ? horasRaw : 0;
    }
    const parsed = parseFloat(String(horasRaw || '').replace(',', '.'));
    return Number.isFinite(parsed) ? parsed : 0;
  })();
  if (horasNumero <= 0) {
    horasNumero = 1;
  }
  const correo = String(getValue(['Correo', 'Email', 'Mail']) || '').trim().toLowerCase();
  const numeroEmpleado = String(getValue(['Nº empleado', 'Numero empleado', 'ID empleado']) || row[headerMap['Nº empleado']] || row[11] || '').trim();
  const tipo = (() => {
    const raw = String(getValue(['Tipo', 'Tipo petición', 'Tipo Peticion', 'Tipo solicitud']) || defaultTipo || '').trim();
    if (typeof normalizeTipoReserva === 'function') {
      return raw ? normalizeTipoReserva(raw) : normalizeTipoReserva(defaultTipo || '');
    }
    if (!raw) return defaultTipo || '';
    return raw.charAt(0).toUpperCase() + raw.slice(1).toLowerCase();
  })();

  if (!fechaInicio) return null;

  return {
    campania: campania || sala,
    sala,
    centro,
    ciudad,
    franja,
    horario,
    horas,
    horasNumero,
    tipo,
    correo,
    numeroEmpleado,
    fechaInicio,
    fechaFin: fechaFin || null
  };
}
