/**
 * Horarios.gs
 * Copia el contenido del archivo Horarios_bh.xlsx (Drive) a la pestaña "Horarios".
 */

// Carpeta de Drive donde se encuentra el Excel de horarios.
const HORARIOS_FOLDER_ID = '1sNHcwrN-gNlfricxgULyytUJrMZi6NaK';

// Nombre exacto del archivo Excel origen.
const HORARIOS_FILE_NAME = 'Horarios_bh.xlsx';

// Nombre de la hoja destino dentro del libro principal.
const HORARIOS_SHEET_NAME = 'Horarios';

/**
 * Busca el archivo Horarios_bh.xlsx en la carpeta indicada, lo convierte a Sheet
 * temporal y copia su contenido en la pestaña "Horarios" del libro principal.
 * - Limpia la hoja destino antes de pegar.
 * - Elimina el archivo temporal convertido.
 */
function actualizarHorariosDesdeDrive() {
  const sourceFile = findLatestFileByName(HORARIOS_FOLDER_ID, HORARIOS_FILE_NAME);
  if (!sourceFile) {
    throw new Error('No se encontró el archivo "' + HORARIOS_FILE_NAME + '" en la carpeta indicada.');
  }

  let tempSpreadsheetId = null;
  try {
    const copy = Drive.Files.copy(
      { title: 'tmp-horarios-' + Date.now(), mimeType: MimeType.GOOGLE_SHEETS },
      sourceFile.getId(),
      { convert: true, supportsAllDrives: true }
    );

    if (!copy || !copy.id) {
      throw new Error('No se pudo convertir el archivo Excel a hoja de cálculo.');
    }

    tempSpreadsheetId = copy.id;
    const tempSpreadsheet = SpreadsheetApp.openById(tempSpreadsheetId);
    const sourceSheet = tempSpreadsheet.getSheets()[0];
    if (!sourceSheet) {
      throw new Error('El archivo convertido no contiene hojas para procesar.');
    }

    const dataRange = sourceSheet.getDataRange();
    const values = dataRange.getValues() || [];
    const displayValues = dataRange.getDisplayValues() || [];

    const normalizedValues = values.map((row, rowIndex) => {
      const clone = row.slice();
      const displayTime = (displayValues[rowIndex] && displayValues[rowIndex][2]) || '';
      const parsedTime = parseDisplayTime(displayTime);
      if (parsedTime != null) {
        clone[2] = parsedTime;
      }
      return clone;
    });

    const targetSheet = ss.getSheetByName(HORARIOS_SHEET_NAME) || ss.insertSheet(HORARIOS_SHEET_NAME);

    targetSheet.clearContents();
    targetSheet.clearFormats();

    if (values.length && values[0].length) {
      targetSheet.getRange(1, 1, normalizedValues.length, normalizedValues[0].length).setValues(normalizedValues);
      // Columna C como hora (24h). Se aplica a toda la columna por consistencia.
      targetSheet.getRange(1, 3, targetSheet.getMaxRows(), 1).setNumberFormat('hh:mm');
    }

    return {
      rowsCopied: values.length,
      message: 'Hoja "' + HORARIOS_SHEET_NAME + '" actualizada desde ' + HORARIOS_FILE_NAME + '.'
    };
  } finally {
    if (tempSpreadsheetId) {
      try {
        DriveApp.getFileById(tempSpreadsheetId).setTrashed(true);
      } catch (err) {}
    }
  }
}

/**
 * Devuelve el archivo más reciente por fecha de actualización con el nombre dado.
 * @param {string} folderId ID de la carpeta de Drive.
 * @param {string} fileName Nombre exacto del archivo a buscar.
 * @returns {GoogleAppsScript.Drive.File|null}
 */
function findLatestFileByName(folderId, fileName) {
  const folder = DriveApp.getFolderById(folderId);
  const files = folder.getFilesByName(fileName);

  let latestFile = null;
  let latestTime = 0;

  while (files.hasNext()) {
    const file = files.next();
    const updatedTime = file.getLastUpdated().getTime();
    if (!latestFile || updatedTime > latestTime) {
      latestFile = file;
      latestTime = updatedTime;
    }
  }

  return latestFile;
}

/**
 * Convierte un texto de hora (ej. "16:45" o "9:00 a. m.") en valor decimal de hoja.
 * @param {string} raw Texto de la hora.
 * @returns {number|null} Valor entre 0 y 1 representando la fracción del día.
 */
function parseDisplayTime(raw) {
  if (!raw) return null;
  const cleaned = String(raw)
    .trim()
    .toLowerCase()
    .replace(/[\s\u00a0]+/g, '')
    .replace(/\./g, '');

  const match = cleaned.match(/^(\d{1,2}):(\d{2})(am|pm)?$/);
  if (!match) return null;

  let hour = parseInt(match[1], 10);
  const minute = parseInt(match[2], 10);
  const suffix = match[3] || '';

  if (minute < 0 || minute >= 60 || hour < 0 || hour > 23) return null;

  if (suffix === 'pm' && hour < 12) hour += 12;
  if (suffix === 'am' && hour === 12) hour = 0;

  const totalMinutes = hour * 60 + minute;
  return totalMinutes / (24 * 60);
}
