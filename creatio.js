/**
 * creatio.gs
 * Sincroniza la información necesaria para Creatio desde el informe global de teletrabajo.
 */

const CREATIO_FOLDER_ID = '1yJ4idGalGCB446Hb44c-TP3XpEVPQV9n';
const CREATIO_FILE_PREFIX = 'informe_global_de_teletrabajo_total_info_';
const CREATIO_TARGET_HEADERS = ['Nº Empleado', 'Correo electrónico', 'CECO'];
const CREATIO_SHEET_NAME = 'Creatio';

/**
 * Importa los datos del último informe de teletrabajo y los vuelca en la hoja Creatio.
 * @return {{ importedRows: number, processedFile: string, totalRows: number }}
 */
function importarDatosCreatio() {
  const context = getUserContext();
  if (!context || !context.isAdmin) {
    throw new Error('Solo los administradores pueden actualizar los datos de Creatio.');
  }

  const sourceFile = _creatioFindLatestExcel();
  if (!sourceFile) {
    throw new Error(`No se encontraron archivos en la carpeta con el prefijo ${CREATIO_FILE_PREFIX}.`);
  }

  let convertedFileId = null;
  try {
    convertedFileId = _creatioConvertExcelToSheet(sourceFile.getId());
    if (!convertedFileId) {
      throw new Error('No se pudo convertir el archivo a Google Sheets.');
    }

    const tempSpreadsheet = SpreadsheetApp.openById(convertedFileId);
    const sourceSheet = tempSpreadsheet.getSheets()[0];
    if (!sourceSheet) {
      throw new Error('El archivo convertido no contiene hojas para procesar.');
    }

    const sourceData = sourceSheet.getDataRange().getValues();
    if (!sourceData || sourceData.length < 2) {
      return {
        importedRows: 0,
        processedFile: sourceFile.getName(),
        totalRows: 0
      };
    }

    const mapping = _creatioResolveColumnMapping(sourceData[0]);
    if (!mapping.isValid) {
      throw new Error(
        'El archivo no contiene todas las columnas requeridas (Nº Empleado, Correo electrónico, CECO).'
      );
    }

    const filteredRows = _creatioExtractRows(sourceData, mapping);
    _creatioWriteToTargetSheet(filteredRows);

    return {
      importedRows: filteredRows.length,
      processedFile: sourceFile.getName(),
      totalRows: sourceData.length - 1
    };
  } finally {
    if (convertedFileId) {
      try {
        DriveApp.getFileById(convertedFileId).setTrashed(true);
      } catch (error) {
        // Ignorado intencionadamente.
      }
    }
  }
}

function _creatioFindLatestExcel() {
  let latestFile = null;
  let latestDate = 0;

  let folder;
  try {
    folder = DriveApp.getFolderById(CREATIO_FOLDER_ID);
  } catch (error) {
    throw new Error('No se pudo acceder a la carpeta de informes para Creatio.');
  }

  const files = folder.getFiles();
  const prefixLower = CREATIO_FILE_PREFIX.toLowerCase();
  const allowedMimes = {
    'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': true,
    'application/vnd.ms-excel': true,
    'application/vnd.google-apps.spreadsheet': true
  };

  while (files.hasNext()) {
    const file = files.next();
    const mime = file.getMimeType();
    if (mime === 'application/vnd.google-apps.shortcut') continue;

    const name = (file.getName() || '').toLowerCase();
    if (!name.startsWith(prefixLower)) continue;
    if (!allowedMimes[mime]) continue;

    const updated = file.getLastUpdated().getTime();
    if (!latestFile || updated > latestDate) {
      latestFile = file;
      latestDate = updated;
    }
  }

  return latestFile;
}

function _creatioConvertExcelToSheet(fileId) {
  try {
    // Get metadata first (supports shared drives)
    const src = Drive.Files.get(fileId, { supportsAllDrives: true });
    if (!src || !src.id) {
      throw new Error('No se pudo acceder al archivo origen (metadatos nulos).');
    }

    // Si ya es una hoja de cálculo de Google, no hace falta convertir
    if (src.mimeType === 'application/vnd.google-apps.spreadsheet') {
      return src.id;
    }

    // Para Excel u otros formatos convertibles -> copiar convirtiendo
    const resource = { title: `tmp-creatio-${Date.now()}`, mimeType: MimeType.GOOGLE_SHEETS };
    const copy = Drive.Files.copy(resource, src.id, { convert: true, supportsAllDrives: true });
    if (!copy || !copy.id) {
      throw new Error('La copia convertida no devolvió un ID.');
    }
    return copy.id;
  } catch (e) {
    // Mensaje más explícito para diagnósticos típicos
    if (String(e).indexOf('File not found') !== -1) {
      throw new Error('No se encuentra el archivo en Drive. Posibles causas: (1) está en una Unidad compartida y falta supportsAllDrives, (2) el script no tiene permisos para verlo, (3) el ID es de un acceso directo (shortcut) y no del archivo real.');
    }
    throw e;
  }
}

function _creatioResolveColumnMapping(headerRow) {
  const headerMap = {};
  (headerRow || []).forEach((value, index) => {
    const key = _normalizeHeaderName(value);
    if (key && !(key in headerMap)) {
      headerMap[key] = index;
    }
  });

  const columnIndexes = {
    empleado: _getFirstMatchingIndex(headerMap, ['nempleado', 'numeroempleado', 'numempleado', 'empleado']),
    correo: _getFirstMatchingIndex(
      headerMap,
      ['correoelectronico', 'correo', 'email', 'mail']
    ),
    ceco: _getFirstMatchingIndex(headerMap, ['ceco', 'centrodecosto', 'centrocosto']),
    pais: _getFirstMatchingIndex(headerMap, ['pais'])
  };

  return {
    ...columnIndexes,
    isValid:
      columnIndexes.empleado != null &&
      columnIndexes.correo != null &&
      columnIndexes.ceco != null &&
      columnIndexes.pais != null
  };
}

function _creatioExtractRows(sourceData, mapping) {
  const rows = [];
  for (let i = 1; i < sourceData.length; i++) {
    const row = sourceData[i];
    if (!row || !row.length) continue;

    const rawPais = row[mapping.pais];
    if (!_creatioRowMatchesPais(rawPais)) {
      continue;
    }

    const empleado = _creatioToCellValue(row[mapping.empleado]);
    const correo = _creatioToCellValue(row[mapping.correo]);
    const ceco = _creatioToCellValue(row[mapping.ceco]);

    if (!empleado && !correo && !ceco) continue;
    rows.push([empleado, correo, ceco]);
  }
  return rows;
}

function _creatioRowMatchesPais(value) {
  if (value == null) return false;
  const normalized = String(value)
    .toLowerCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '');
  return normalized.indexOf('espana') !== -1;
}

function _creatioToCellValue(value) {
  if (value == null) return '';
  if (value instanceof Date) {
    return Utilities.formatDate(value, getAppTimeZone(), 'yyyy-MM-dd');
  }
  const str = String(value).trim();
  return str;
}

function _creatioWriteToTargetSheet(rows) {
  const sheet = getSheet(CREATIO_SHEET_NAME, () => {
    const created = ss.insertSheet(CREATIO_SHEET_NAME);
    created.appendRow(CREATIO_TARGET_HEADERS);
    created.setFrozenRows(1);
    return created;
  });

  if (!sheet) {
    throw new Error('No se pudo obtener o crear la hoja Creatio en el libro principal.');
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    sheet.clearContents();
    sheet.getRange(1, 1, 1, CREATIO_TARGET_HEADERS.length).setValues([CREATIO_TARGET_HEADERS]);
    if (rows.length) {
      const neededRows = rows.length + 1;
      if (sheet.getMaxRows() < neededRows) {
        sheet.insertRowsAfter(sheet.getMaxRows(), neededRows - sheet.getMaxRows());
      }
      sheet
        .getRange(2, 1, rows.length, CREATIO_TARGET_HEADERS.length)
        .setValues(rows);
    }
  } finally {
    lock.releaseLock();
  }
}
