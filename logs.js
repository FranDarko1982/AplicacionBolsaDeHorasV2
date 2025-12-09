/**
 * logs.gs
 * Utilidades para registrar eventos de la aplicación en la hoja `logs`.
 */

/**
 * Registra un evento en la hoja de logs.
 * @param {string} tipoEvento Descripción del evento realizado.
 * @param {string} [correoActor] Correo del usuario que ejecuta la acción.
 */
function registrarLogEvento(tipoEvento, correoActor) {
  try {
    const sheet = sheetLogs || (ss && ss.getSheetByName && ss.getSheetByName(SHEET_LOGS));
    if (!sheet) return;

    const tz = getAppTimeZone();
    const now = new Date();
    const fecha = Utilities.formatDate(now, tz, 'dd/MM/yyyy');
    const hora = Utilities.formatDate(now, tz, 'HH:mm:ss');

    let correo = correoActor;
    if (!correo) {
      correo = getCurrentUserEmail ? getCurrentUserEmail() : '';
    }
    if (correo) {
      correo = String(correo).trim().toLowerCase();
    } else {
      correo = '';
    }

    const evento = String(tipoEvento || '').trim() || 'Evento';
    sheet.appendRow([fecha, hora, correo, evento]);
  } catch (err) {
    console.error('No se pudo registrar el log de evento:', err);
  }
}

/**
 * Registra un acceso a la aplicación en la hoja dedicada de accesos.
 * @param {string} [correoActor] Correo del usuario que accede.
 */
function registrarLogAcceso(correoActor) {
  try {
    const sheet = sheetAccessLogs || (ss && ss.getSheetByName && ss.getSheetByName(SHEET_ACCESS_LOGS));
    if (!sheet) return;

    const tz = getAppTimeZone();
    const now = new Date();
    const fecha = Utilities.formatDate(now, tz, 'dd/MM/yyyy');
    const hora = Utilities.formatDate(now, tz, 'HH:mm:ss');

    let correo = correoActor;
    if (!correo) {
      correo = getCurrentUserEmail ? getCurrentUserEmail() : '';
    }
    correo = correo ? String(correo).trim().toLowerCase() : '';

    sheet.appendRow([fecha, hora, correo]);
  } catch (err) {
    console.error('No se pudo registrar el log de acceso:', err);
  }
}

/**
 * Registra un error de la aplicación en la hoja de errores con el formato:
 * Fecha | Usuario | Tipo | Funcion | Mensaje | Stack | Payload
 * @param {Object} errorInfo
 * @param {string} [errorInfo.tipo] Tipo o categoría del error.
 * @param {string} [errorInfo.funcion] Nombre de la función invocada.
 * @param {string} [errorInfo.mensaje] Mensaje de error.
 * @param {string|string[]} [errorInfo.stack] Trazas o stack del error.
 * @param {any} [errorInfo.payload] Datos adicionales enviados en la llamada.
 * @param {string} [errorInfo.usuario] Correo explícito del usuario.
 */
function registrarLogError(errorInfo) {
  try {
    const sheet = sheetErrorLogs || (ss && ss.getSheetByName && ss.getSheetByName(SHEET_ERROR_LOGS));
    if (!sheet) return;

    const tz = getAppTimeZone();
    const now = new Date();
    const fecha = Utilities.formatDate(now, tz, 'dd/MM/yyyy HH:mm:ss');

    const tipo = String(errorInfo && errorInfo.tipo ? errorInfo.tipo : 'Error').trim() || 'Error';
    const funcion = String(errorInfo && (errorInfo.funcion || errorInfo.functionName) || '').trim();
    const mensaje = String(
      errorInfo && (errorInfo.mensaje || errorInfo.message) ? (errorInfo.mensaje || errorInfo.message) : 'Sin mensaje'
    ).trim();

    let stackValue = errorInfo && (errorInfo.stack || errorInfo.stackTrace);
    if (Array.isArray(stackValue)) {
      stackValue = stackValue
        .map(item => {
          if (!item) return '';
          const fn = item.functionName || item.name || '';
          const line = item.lineNumber != null ? `:${item.lineNumber}` : '';
          return fn ? `${fn}${line}` : line ? `line${line}` : '';
        })
        .filter(Boolean)
        .join(' | ');
    } else {
      stackValue = stackValue ? String(stackValue) : '';
    }

    const payload = serializeErrorPayload(
      errorInfo && Object.prototype.hasOwnProperty.call(errorInfo || {}, 'payload')
        ? errorInfo.payload
        : null
    );

    let usuario = errorInfo && errorInfo.usuario ? errorInfo.usuario : '';
    if (!usuario && typeof getCurrentUserEmail === 'function') {
      usuario = getCurrentUserEmail();
    }
    usuario = usuario ? String(usuario).trim().toLowerCase() : '';

    sheet.appendRow([fecha, usuario, tipo, funcion, mensaje, stackValue, payload]);
  } catch (err) {
    console.error('No se pudo registrar el log de error:', err);
  }
}

/**
 * Serializa el payload del error en texto plano y limita el tamaño para evitar celdas enormes.
 * @param {any} payload
 * @param {number} [maxLength=5000]
 * @return {string}
 */
function serializeErrorPayload(payload, maxLength) {
  const limit = Number(maxLength) > 0 ? Number(maxLength) : 5000;
  if (payload == null) return '';
  try {
    const serialized = typeof payload === 'string' ? payload : JSON.stringify(payload);
    if (serialized.length > limit) {
      return serialized.slice(0, limit) + '...';
    }
    return serialized;
  } catch (err) {
    try {
      const fallback = String(payload);
      return fallback.length > limit ? fallback.slice(0, limit) + '...' : fallback;
    } catch (innerErr) {
      console.error('No se pudo serializar el payload de error:', innerErr);
      return '';
    }
  }
}

/**
 * Obtiene todos los registros de la hoja de logs.
 * @returns {Array<Array<string>>} Un array con todos los datos de los logs.
 */
function getAllLogs() {
  try {
    const dataset = _readLogsDataset();
    if (!dataset.headers.length && !dataset.rows.length) {
      return [];
    }
    return [dataset.headers, ...dataset.rows];
  } catch (err) {
    console.error('No se pudieron obtener los logs:', err);
    // En caso de error, devuelve un array vacío o lanza el error
    // para que el cliente pueda manejarlo.
    throw new Error('No se ha podido acceder a los registros de logs.');
  }
}

/**
 * Devuelve los registros de la hoja de logs con los encabezados y valores mostrados en la hoja.
 * Restringido a administradores.
 * @returns {{ headers: string[], rows: string[][] }}
 */
function getLogsDatasetForDownload() {
  const context = typeof getUserContext === 'function' ? getUserContext() : null;
  if (typeof ensureAuthorizedContext === 'function') {
    ensureAuthorizedContext(context);
  }
  if (!context || !context.isAdmin) {
    throw new Error('Solo los administradores pueden descargar los logs.');
  }

  return _readLogsDataset();
}

/**
 * Lee la hoja de logs y devuelve encabezados y filas como strings.
 * @returns {{ headers: string[], rows: string[][] }}
 */
function _readLogsDataset() {
  const sheet = sheetLogs || (ss && ss.getSheetByName && ss.getSheetByName(SHEET_LOGS));
  if (!sheet) return { headers: [], rows: [] };

  const lastRow = sheet.getLastRow();
  const lastColumn = sheet.getLastColumn();
  if (lastRow < 1 || lastColumn < 1) {
    return { headers: [], rows: [] };
  }

  const headers = (sheet.getRange(1, 1, 1, lastColumn).getDisplayValues()[0] || []).map(value =>
    value == null ? '' : String(value)
  );
  const rows = lastRow > 1
    ? sheet.getRange(2, 1, lastRow - 1, lastColumn).getDisplayValues()
    : [];

  return {
    headers,
    rows: rows.map(row => row.map(cell => (cell == null ? '' : cell)))
  };
}

/**
 * Envía por correo los registros de errores del día actual (hoja logs_errores).
 * Adjunta un CSV con los registros encontrados y muestra un resumen en el cuerpo.
 * @return {{ sent: boolean, rows?: number, message?: string }}
 */
function enviarLogsErroresDelDia() {
  const destinatario = 'ld_planificacion_logistica@intelcia.com';
  const asunto = 'Log de errores aplicación bolsa de horas';

  const sheet = sheetErrorLogs || (ss && ss.getSheetByName && ss.getSheetByName(SHEET_ERROR_LOGS));
  if (!sheet) {
    throw new Error('No se encontró la hoja logs_errores.');
  }

  const tz = (typeof getAppTimeZone === 'function') ? getAppTimeZone() : Session.getScriptTimeZone();
  const hoy = new Date();
  const hoyStr = Utilities.formatDate(hoy, tz, 'dd/MM/yyyy');
  const data = sheet.getDataRange().getValues();

  if (!data || data.length < 2) {
    return { sent: false, message: 'No hay registros en logs_errores.' };
  }

  const header = data[0];
  const registrosHoy = [];
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const fechaCell = row[0];
    const fechaStr = fechaCell instanceof Date
      ? Utilities.formatDate(fechaCell, tz, 'dd/MM/yyyy')
      : String(fechaCell || '').slice(0, 10);
    if (fechaStr === hoyStr) {
      registrosHoy.push(row);
    }
  }

  if (!registrosHoy.length) {
    return { sent: false, message: 'No hay registros de errores para hoy.' };
  }

  const csvContent = _buildCsvContent(header, registrosHoy);
  const fileName = `logs_errores_${Utilities.formatDate(hoy, tz, 'yyyyMMdd')}.csv`;
  const attachment = Utilities.newBlob(csvContent, 'text/csv', fileName);

  const htmlBody = `
    <div style="font-family:Segoe UI,Arial,sans-serif; font-size:13px; color:#333;">
      <p>Se adjuntan ${registrosHoy.length} registros de errores correspondientes al ${hoyStr}.</p>
      ${_buildHtmlTable(header, registrosHoy)}
    </div>
  `;

  MailApp.sendEmail({
    to: destinatario,
    subject: asunto,
    htmlBody: (typeof appendEmailFooter === 'function') ? appendEmailFooter(htmlBody) : htmlBody,
    attachments: [attachment]
  });

  return { sent: true, rows: registrosHoy.length };
}

function _buildCsvContent(header, rows) {
  const escapeValue = value => {
    const str = value == null ? '' : String(value);
    const needsQuotes = /[;\n"]/.test(str);
    const escaped = str.replace(/"/g, '""');
    return needsQuotes ? `"${escaped}"` : escaped;
  };

  const lines = [];
  lines.push(header.map(escapeValue).join(';'));
  rows.forEach(row => {
    lines.push(row.map(escapeValue).join(';'));
  });
  return lines.join('\n');
}

function _buildHtmlTable(header, rows) {
  const ths = header
    .map(col => `<th style="background:#f2f4f8; border:1px solid #d7dbe2; padding:6px 10px; text-align:left;">${_escapeHtml(col)}</th>`)
    .join('');
  const trs = rows
    .map(row => `<tr>${row.map(cell => `<td style="border:1px solid #d7dbe2; padding:6px 10px;">${_escapeHtml(cell)}</td>`).join('')}</tr>`)
    .join('');

  return `
    <table style="border-collapse:collapse; margin-top:10px; font-size:12px;">
      <thead><tr>${ths}</tr></thead>
      <tbody>${trs}</tbody>
    </table>
  `;
}

function _escapeHtml(value) {
  return String(value == null ? '' : value)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}
