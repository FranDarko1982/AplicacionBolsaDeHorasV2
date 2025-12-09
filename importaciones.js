/**
 * importaciones.gs
 * Procesa archivos Excel/CSV para cargar disponibilidades en las hojas maestras.
 */

function cargarHorasTrabajarDesdeExcel(payload) {
  return _cargarHorasDesdeExcel(payload, {
    sheet: sheetHoras,
    sheetName: SHEET_HORAS,
    requireAdmin: true,
    tipoCarga: 'trabajar',
    allowGestor: true
  });
}

function cargarHorasLibrarDesdeExcel(payload) {
  return _cargarHorasDesdeExcel(payload, {
    sheet: sheetHorasLibrar,
    sheetName: SHEET_HORAS_LIBRAR,
    requireAdmin: true,
    tipoCarga: 'librar',
    allowGestor: true
  });
}

function cargarEmpleadosDesdeExcel(payload) {
  const context = getUserContext();
  const canManageEmpleados = context && (context.isAdmin || context.isGestor);
  if (!canManageEmpleados) {
    throw new Error('Solo los administradores o gestores pueden cargar empleados.');
  }

  if (!sheetEmpleados) {
    throw new Error("No se ha encontrado la hoja 'Empleados'.");
  }

  if (!payload || !payload.base64) {
    throw new Error('No se ha recibido ningún archivo para procesar.');
  }

  const fileName = payload.fileName || 'empleados.xlsx';
  const mimeType = _resolveImportMimeType(fileName, payload.mimeType);
  const blob = Utilities.newBlob(Utilities.base64Decode(payload.base64), mimeType, fileName);

  let tempFile = null;
  let convertedFileId = null;

  try {
    tempFile = DriveApp.createFile(blob);
    if (!tempFile) {
      throw new Error('No se pudo crear el archivo temporal en Drive.');
    }

    const copy = Drive.Files.copy(
      { title: `tmp-empleados-${Date.now()}`, mimeType: MimeType.GOOGLE_SHEETS },
      tempFile.getId(),
      { convert: true }
    );

    if (!copy || !copy.id) {
      throw new Error('No se pudo convertir el archivo a hoja de cálculo.');
    }

    convertedFileId = copy.id;
    const tempSpreadsheet = SpreadsheetApp.openById(convertedFileId);
    const sourceSheet = tempSpreadsheet.getSheets()[0];
    if (!sourceSheet) {
      throw new Error('El archivo no contiene hojas para procesar.');
    }

    const data = sourceSheet.getDataRange().getValues();
    if (!data || data.length < 2) {
      return { importedRows: 0, message: 'El archivo no contiene registros para importar.' };
    }

    const sourceHeader = data[0];
    const sourceHeaderMap = {};
    (sourceHeader || []).forEach((value, index) => {
      const key = _normalizeHeaderName(value);
      if (key && !(key in sourceHeaderMap)) {
        sourceHeaderMap[key] = index;
      }
    });

    const sourceColumns = {
      empleado: _getFirstMatchingIndex(sourceHeaderMap, [
        'empleado',
        'numempleado',
        'numeroempleado',
        'nempleado',
        'idempleado'
      ]),
      rol: _getFirstMatchingIndex(sourceHeaderMap, ['rol', 'role']),
      campania: _getFirstMatchingIndex(sourceHeaderMap, ['campana', 'campaña'])
    };

    if (sourceColumns.empleado == null || sourceColumns.rol == null || sourceColumns.campania == null) {
      throw new Error('El archivo debe incluir las columnas de "empleado", "rol" y "campaña".');
    }

    const targetInfo = getEmpleadosHeaderInfo();
    if (
      !targetInfo ||
      !targetInfo.totalColumns ||
      targetInfo.colRol == null ||
      targetInfo.colCampania == null ||
      targetInfo.colCeco == null
    ) {
      throw new Error(
        'No se pudo leer la estructura de la hoja Empleados o faltan las columnas Rol, Campaña o Ceco.'
      );
    }

    const lastRow = sheetEmpleados.getLastRow();
    if (lastRow < 2) {
      return { message: 'La hoja de empleados está vacía, no se puede actualizar nada.' };
    }
    const targetRange = sheetEmpleados.getRange(2, 1, lastRow - 1, targetInfo.totalColumns);
    const targetValues = targetRange.getValues();

    const employeeMap = new Map();
    targetValues.forEach((row, index) => {
      const employeeId = normalizeString(row[targetInfo.colEmpleado]);
      if (employeeId) {
        employeeMap.set(employeeId, index);
      }
    });

    let updatedCount = 0;
    let notFoundCount = 0;
    let skippedCount = 0;
    const skippedEmpleados = [];

    for (let i = 1; i < data.length; i++) {
      const sourceRow = data[i];
      if (_isRowCompletelyEmpty(sourceRow)) continue;

      const empleadoRaw = sourceRow[sourceColumns.empleado];
      const rolRaw = sourceRow[sourceColumns.rol];
      const campaniaRaw = sourceRow[sourceColumns.campania];

      const empleado = empleadoRaw != null ? String(empleadoRaw).trim() : '';
      const normalizedEmpleado = normalizeString(empleado);

      if (!normalizedEmpleado) {
        continue;
      }

      const targetRowIndex = employeeMap.get(normalizedEmpleado);
      if (targetRowIndex !== undefined) {
        const gestorCeco = context.ceco;
        const empleadoCeco = targetValues[targetRowIndex][targetInfo.colCeco];

        if (context.isAdmin || !gestorCeco || empleadoCeco === gestorCeco) {
          const rolValue = normalizeRoleValue(rolRaw) || (rolRaw != null ? String(rolRaw).trim() : '');
          const campaniaValue = campaniaRaw != null ? String(campaniaRaw).trim() : '';

          targetValues[targetRowIndex][targetInfo.colRol] = rolValue;
          targetValues[targetRowIndex][targetInfo.colCampania] = campaniaValue;
          updatedCount++;
        } else {
          skippedCount++;
          skippedEmpleados.push(empleado);
        }
      } else {
        notFoundCount++;
      }
    }

    if (updatedCount > 0) {
      const lock = LockService.getScriptLock();
      lock.waitLock(20000);
      try {
        targetRange.setValues(targetValues);
      } finally {
        lock.releaseLock();
      }
    }

    let message = `Proceso completado. Empleados actualizados: ${updatedCount}.`;
    if (notFoundCount > 0) {
      message += ` No encontrados: ${notFoundCount}.`;
    }
    if (skippedCount > 0) {
      message += ` Omitidos por no pertenecer a su CECO: ${skippedCount} (${skippedEmpleados.join(', ')}).`;
    }

    return { updatedRows: updatedCount, message };
  } catch (error) {
    const message = error && error.message ? error.message : 'Error desconocido al importar empleados.';
    throw new Error(message);
  } finally {
    if (tempFile) {
      try {
        tempFile.setTrashed(true);
      } catch (err) {}
    }
    if (convertedFileId) {
      try {
        DriveApp.getFileById(convertedFileId).setTrashed(true);
      } catch (err) {}
    }
  }
}

function _cargarHorasDesdeExcel(payload, { sheet, sheetName, requireAdmin = true, tipoCarga = 'trabajar', allowGestor = false }) {
  const context = getUserContext();
  const needsRoleValidation = requireAdmin || allowGestor;
  if (needsRoleValidation) {
    const isAdmin = context && context.isAdmin;
    const isGestor = context && context.isGestor;
    if (!context || (!isAdmin && !(allowGestor && isGestor))) {
      const roleLabel = allowGestor ? 'administradores o gestores' : 'administradores';
      throw new Error(`Solo los ${roleLabel} pueden cargar horas.`);
    }
  }

  if (!payload || !payload.base64) {
    throw new Error('No se ha recibido ningún archivo para procesar.');
  }

  const fileName = payload.fileName || 'import.xlsx';
  const mimeType = _resolveImportMimeType(fileName, payload.mimeType);
  const blob = Utilities.newBlob(Utilities.base64Decode(payload.base64), mimeType, fileName);

  let tempFile = null;
  let convertedFileId = null;

  try {
    tempFile = DriveApp.createFile(blob);
    if (!tempFile) {
      throw new Error('No se pudo crear el archivo temporal en Drive.');
    }

    const copy = Drive.Files.copy(
      { title: `tmp-horas-${Date.now()}`, mimeType: MimeType.GOOGLE_SHEETS },
      tempFile.getId(),
      { convert: true }
    );

    if (!copy || !copy.id) {
      throw new Error('No se pudo convertir el archivo a hoja de cálculo.');
    }

    convertedFileId = copy.id;
    const tempSpreadsheet = SpreadsheetApp.openById(convertedFileId);
    const sourceSheet = tempSpreadsheet.getSheets()[0];
    if (!sourceSheet) {
      throw new Error('El archivo no contiene hojas para procesar.');
    }

    const data = sourceSheet.getDataRange().getValues();
    if (!data || data.length < 2) {
      return { importedRows: 0, message: 'El archivo no contiene registros para importar.' };
    }

    const targetSheet = sheet;
    if (!targetSheet) {
      throw new Error(`No se ha encontrado la hoja '${sheetName || 'destino'}'.`);
    }

    const targetHeader = targetSheet.getRange(1, 1, 1, targetSheet.getLastColumn()).getValues()[0];
    const sourceHeader = data[0];
    const mapping = _buildHorasSheetHeaderMapping(sourceHeader, targetHeader);
    if (!mapping.targetLength) {
      throw new Error('No se pudo determinar la estructura de la hoja destino.');
    }

    const rowsToInsert = [];
    const rowsToDelete = [];
    const accionSourceIndex = mapping.accionSourceIndex;

    for (let i = 1; i < data.length; i++) {
      const sourceRow = data[i];
      if (_isRowCompletelyEmpty(sourceRow)) continue;

      const accion =
        accionSourceIndex != null && sourceRow[accionSourceIndex]
          ? String(sourceRow[accionSourceIndex]).trim().toLowerCase()
          : '';

      const transformed = _transformHorasSheetRow(sourceRow, mapping);
      if (transformed) {
        if (accion === 'eliminar') {
          rowsToDelete.push(transformed);
        } else {
          rowsToInsert.push(transformed);
        }
      }
    }

    if (!rowsToInsert.length && !rowsToDelete.length) {
      return { importedRows: 0, deletedRows: 0, message: 'No se encontraron registros válidos para procesar en el archivo.' };
    }

    let importedCount = 0;
    let deletedCount = 0;

    const lock = LockService.getScriptLock();
    lock.waitLock(30000);
    try {
      // Section for deletions
      if (rowsToDelete.length > 0) {
        const targetData = targetSheet.getDataRange().getValues();
        const colCampania = _getTargetColumnIndex(mapping, 'campana');
        const colFecha = _getTargetColumnIndex(mapping, 'fecha');
        const colFranja = _getTargetColumnIndex(mapping, 'franja');
        const colHoras =
          _getTargetColumnIndex(mapping, 'horas') > -1
            ? _getTargetColumnIndex(mapping, 'horas')
            : _getTargetColumnIndex(mapping, 'disponible');

        const keyCols = [colCampania, colFecha, colFranja, colHoras].every(c => c > -1);

        if (keyCols) {
          const rowsToDeleteIndices = [];
          const matchedTargetRows = new Set(); // Keep track of target rows that have been matched

          for (const rowToDelete of rowsToDelete) {
            for (let i = targetData.length - 1; i >= 1; i--) { // Iterate backwards to find the last match first
              if (matchedTargetRows.has(i)) {
                continue; // Skip row if it's already matched by a previous rowToDelete
              }

              const targetRow = targetData[i];
              // Normalize and compare values for a safe match
              const campaniaMatch = normalizeString(targetRow[colCampania]) === normalizeString(rowToDelete[colCampania]);
              const fechaMatch = new Date(targetRow[colFecha]).getTime() === new Date(rowToDelete[colFecha]).getTime();
              const franjaMatch = normalizeString(targetRow[colFranja]) === normalizeString(rowToDelete[colFranja]);
              const horasMatch = Number(targetRow[colHoras]) === Number(rowToDelete[colHoras]);

              if (campaniaMatch && fechaMatch && franjaMatch && horasMatch) {
                rowsToDeleteIndices.push(i + 1); // sheet rows are 1-based
                matchedTargetRows.add(i); // Mark this target row as matched so it's not picked again
                break; // Move to the next rowToDelete
              }
            }
          }

          if (rowsToDeleteIndices.length > 0) {
            // Sort indices in descending order to delete from the bottom up
            rowsToDeleteIndices.sort((a, b) => b - a);
            
            for (const rowIndex of rowsToDeleteIndices) {
              targetSheet.deleteRow(rowIndex);
            }
            
            deletedCount = rowsToDeleteIndices.length;
          }
        }
      }

      // Section for insertions
      if (rowsToInsert.length > 0) {
        const startRow = getFirstFreeRow(targetSheet);
        const requiredRows = startRow + rowsToInsert.length - 1;
        if (requiredRows > targetSheet.getMaxRows()) {
          const rowsToAdd = requiredRows - targetSheet.getMaxRows();
          targetSheet.insertRowsAfter(targetSheet.getMaxRows(), rowsToAdd);
        }
        targetSheet
          .getRange(startRow, 1, rowsToInsert.length, mapping.targetLength)
          .setValues(rowsToInsert);
        
        importedCount = rowsToInsert.length;

        try {
          _notificarCampaniasNuevasHoras(rowsToInsert, mapping, {
            tipoCarga,
            sheetName
          });
        } catch (notifyError) {
          console.error('No se pudo enviar la notificación de nuevas horas:', notifyError);
        }
      }
    } finally {
      lock.releaseLock();
    }

    let messageParts = [];
    if (importedCount > 0) {
      messageParts.push(`Se importaron ${importedCount} registros.`);
    }
    if (deletedCount > 0) {
      messageParts.push(`Se eliminaron ${deletedCount} registros.`);
    }
    
    const message = messageParts.length > 0 
      ? `Archivo procesado. ${messageParts.join(' ')}`
      : 'El archivo fue procesado, pero no se realizaron cambios.';

    return {
      importedRows: importedCount,
      deletedRows: deletedCount,
      message: message
    };
  } catch (error) {
    const message = error && error.message ? error.message : 'Error desconocido al importar las horas.';
    throw new Error(message);
  } finally {
    if (tempFile) {
      try {
        tempFile.setTrashed(true);
      } catch (err) {}
    }
    if (convertedFileId) {
      try {
        DriveApp.getFileById(convertedFileId).setTrashed(true);
      } catch (err) {}
    }
  }
}

function _buildHorasSheetHeaderMapping(sourceHeader, targetHeader) {
  const sourceMap = {};
  const mapping = [];

  (sourceHeader || []).forEach((value, index) => {
    const key = _normalizeHeaderName(value);
    if (key && !(key in sourceMap)) {
      sourceMap[key] = index;
    }
  });

  (targetHeader || []).forEach((value, index) => {
    const key = _normalizeHeaderName(value);
    mapping.push({
      targetIndex: index,
      targetName: key,
      sourceIndex: Object.prototype.hasOwnProperty.call(sourceMap, key)
        ? sourceMap[key]
        : null
    });
  });

  const horasSourceIndex = _getFirstMatchingIndex(sourceMap, [
    'horas',
    'totalhoras',
    'horastrabajar',
    'cantidadhoras'
  ]);

  const accionSourceIndex = _getFirstMatchingIndex(sourceMap, ['accion', 'acción']);

  return {
    mapping,
    sourceMap,
    horasSourceIndex,
    accionSourceIndex,
    targetLength: (targetHeader && targetHeader.length) || 0
  };
}

function _transformHorasSheetRow(sourceRow, mappingInfo) {
  if (!mappingInfo || !mappingInfo.mapping) return null;
  const { mapping, horasSourceIndex, targetLength } = mappingInfo;
  const result = new Array(targetLength).fill('');
  let hasValue = false;

  mapping.forEach(entry => {
    const { targetIndex, targetName, sourceIndex } = entry;
    if (targetIndex == null || targetIndex < 0 || targetIndex >= targetLength) return;

    let value = sourceIndex != null ? sourceRow[sourceIndex] : '';

    if (
      (targetName === 'disponible' ||
        targetName === 'disponibles' ||
        targetName === 'disponibilidad' ||
        targetName === 'dispon') &&
      sourceIndex == null &&
      horasSourceIndex != null
    ) {
      value = sourceRow[horasSourceIndex];
    }

    switch (targetName) {
      case 'campana':
        value = value != null ? String(value).trim() : '';
        break;
      case 'fecha':
        value = _parseImportDate(value);
        break;
      case 'franja':
        value = _parseFranjaValue(value);
        break;
      case 'horas':
      case 'totalhoras':
      case 'horastrabajar':
      case 'cantidadhoras':
        value = _parseNumericValue(value);
        break;
      case 'disponible':
      case 'disponibles':
      case 'disponibilidad':
      case 'dispon':
        value = _parseNumericValue(value);
        break;
      default:
        if (value instanceof Date) {
          value = _normalizeDate(value);
        } else if (typeof value === 'string') {
          value = value.trim();
        } else if (value == null) {
          value = '';
        }
        break;
    }

    if (value !== '' && value != null) {
      hasValue = true;
    }

    result[targetIndex] = value == null ? '' : value;
  });

  return hasValue ? result : null;
}

function _notificarCampaniasNuevasHoras(rows, mappingInfo, options) {
  if (!Array.isArray(rows) || !rows.length || !mappingInfo) return;

  const colCampania = _getTargetColumnIndex(mappingInfo, 'campana');
  if (colCampania < 0) return;
  const colFecha = _getTargetColumnIndex(mappingInfo, 'fecha');

  const campaniasMap = new Map();
  rows.forEach(row => {
    if (!Array.isArray(row)) return;
    const rawCampania = row[colCampania];
    const normalizedCampania = normalizeCampaniaValue(rawCampania);
    if (!normalizedCampania) return;

    let info = campaniasMap.get(normalizedCampania);
    if (!info) {
      info = {
        normalizedName: normalizedCampania,
        displayName: rawCampania != null ? String(rawCampania).trim() : '',
        monthLabels: [],
        monthSet: new Set()
      };
      campaniasMap.set(normalizedCampania, info);
    } else if (!info.displayName && rawCampania) {
      info.displayName = String(rawCampania).trim();
    }

    if (colFecha >= 0) {
      const monthLabel = _extractMonthLabel(row[colFecha]);
      if (monthLabel && !info.monthSet.has(monthLabel)) {
        info.monthSet.add(monthLabel);
        info.monthLabels.push(monthLabel);
      }
    }
  });

  if (!campaniasMap.size) return;

  const empleadosIndex = _buildCampaniaEmpleadoIndex();
  if (!empleadosIndex || !empleadosIndex.size) return;

  const tipoCarga = (options && options.tipoCarga ? String(options.tipoCarga) : '').toLowerCase();
  const tipoDisplay = tipoCarga === 'librar' ? 'Librar' : tipoCarga === 'trabajar' ? 'Trabajar' : '';
  const hoy = new Date();
  const tz = getAppTimeZone();
  const fechaLarga = `Madrid, a ${Utilities.formatDate(hoy, tz, 'd')} de ${getNombreMes(hoy.getMonth())} de ${hoy.getFullYear()}`;

  campaniasMap.forEach((campInfo, normalizedName) => {
    const empleadosInfo = empleadosIndex.get(normalizedName);
    if (!empleadosInfo || !empleadosInfo.emails.size) return;

    const campaniaDisplay = campInfo.displayName || empleadosInfo.displayName || normalizedName || 'tu campaña';
    const mesesTexto = _formatMesesTexto(campInfo.monthLabels);
    const mensajePrincipal = mesesTexto
      ? `Se han cargado nuevas horas para tu campaña <b>${campaniaDisplay}</b> correspondientes al ${mesesTexto}.`
      : `Se han cargado nuevas horas para tu campaña <b>${campaniaDisplay}</b>.`;
    const tipoAsunto = tipoDisplay ? ` (${tipoDisplay})` : '';
    const subject = `Nuevas horas disponibles – Bolsa de horas${tipoAsunto}`;
    const body = `
      <div style="font-family: Calibri, Arial, sans-serif; max-width:650px; margin:0 auto; background:#fff;">
        <div style="width:100%; text-align:center; margin:24px 0 32px;">
          <img src="${URL_LOGO_INTELCIA}" alt="Intelcia" style="width:100%; max-width:500px; border-radius:8px;">
        </div>
        <div style="color:#222; font-size:16px; margin-bottom:24px;">
          En ${fechaLarga}
        </div>
        <div style="margin-bottom:16px;">
          Desde <span style="color:#C9006C; font-weight:bold;">Intelcia Spanish Region</span> te informamos que ${mensajePrincipal}
        </div>
        <div style="margin-bottom:16px;">
          Puedes revisar y solicitar las nuevas horas desde la aplicación 
          <span style="color:#C9006C; font-weight:bold;">Bolsa de horas</span>
          <a href="${URL_APP}" style="color:#C9006C; text-decoration:underline;">(enlace a la aplicación)</a>.
        </div>
        <div style="margin-top:24px; font-size:15px;">Gracias</div>
      </div>
    `;

    empleadosInfo.emails.forEach(email => {
      try {
        MailApp.sendEmail({
          to: email,
          subject,
          htmlBody: appendEmailFooter(body)
        });
      } catch (err) {
        console.error('No se pudo enviar el correo de nuevas horas a', email, err);
      }
    });

    registrarLogEvento(
      `Notificación nuevas horas${tipoDisplay ? ' ' + tipoDisplay : ''} - ${campaniaDisplay} (${empleadosInfo.emails.size} destinatarios)`
    );
  });
}

function _buildCampaniaEmpleadoIndex() {
  if (!sheetEmpleados) return null;
  const info = getEmpleadosHeaderInfo();
  if (!info || info.colCampania == null || info.colCampania < 0 || info.colCorreo == null || info.colCorreo < 0) {
    return null;
  }

  const lastRow = sheetEmpleados.getLastRow();
  if (lastRow < 2) return null;

  const values = sheetEmpleados.getRange(2, 1, lastRow - 1, info.totalColumns).getValues();
  const map = new Map();

  values.forEach(row => {
    if (!row) return;
    const rawCorreo = row[info.colCorreo];
    const correo = rawCorreo != null ? String(rawCorreo).trim().toLowerCase() : '';
    if (!correo || correo.indexOf('@') < 0) return;

    const campanias = parseCampaniaList(row[info.colCampania]);
    if (!campanias.length) return;

    campanias.forEach(campania => {
      const normalized = normalizeCampaniaValue(campania);
      if (!normalized) return;
      let entry = map.get(normalized);
      if (!entry) {
        entry = {
          displayName: campania,
          emails: new Set()
        };
        map.set(normalized, entry);
      } else if (!entry.displayName && campania) {
        entry.displayName = campania;
      }
      entry.emails.add(correo);
    });
  });

  return map;
}

function _getTargetColumnIndex(mappingInfo, keyName) {
  if (!mappingInfo || !Array.isArray(mappingInfo.mapping)) return -1;
  const normalizedKey = String(keyName || '').trim().toLowerCase();
  for (let i = 0; i < mappingInfo.mapping.length; i++) {
    const entry = mappingInfo.mapping[i];
    if (entry && entry.targetName === normalizedKey) {
      return entry.targetIndex;
    }
  }
  return -1;
}

function _extractMonthLabel(value) {
  if (value == null || value === '') return '';
  let dateValue = value;
  if (!(dateValue instanceof Date)) {
    dateValue = _parseImportDate(value);
  }
  if (!(dateValue instanceof Date) || isNaN(dateValue.getTime())) {
    return '';
  }
  const nombreMes = getNombreMes(dateValue.getMonth());
  if (!nombreMes) return '';
  return nombreMes.charAt(0).toUpperCase() + nombreMes.slice(1);
}

function _formatMesesTexto(monthLabels) {
  if (!Array.isArray(monthLabels) || !monthLabels.length) return '';
  if (monthLabels.length === 1) {
    return `mes de ${monthLabels[0]}`;
  }
  if (monthLabels.length === 2) {
    return `meses de ${monthLabels[0]} y ${monthLabels[1]}`;
  }
  const partes = monthLabels.slice(0, -1).join(', ');
  const ultima = monthLabels[monthLabels.length - 1];
  return `meses de ${partes} y ${ultima}`;
}
