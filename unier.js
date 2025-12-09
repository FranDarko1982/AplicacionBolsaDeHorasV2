/***** CONFIGURACION *****/

// Carpeta raíz donde buscar (incluye subcarpetas)
const ROOT_FOLDER_ID = '1EFZCr3D5iNsH2ooYEWmK2mbuxU5ZugGU';

// Nombre EXACTO del archivo .xlsx a buscar
const TARGET_XLSX_NAME = 'TOTAL PLANTILLA ENTRE FECHAS ESPAÑA CON CAMBIOS HORAS.xlsx';

// ID del Google Sheet donde se pegarán los datos limpios (destino)
const DEST_SPREADSHEET_ID = '1g3K7lGBzD-KfAg8xpyW0RtbkfSYd-sAwcGo-zXSIDC0';

// Nombre de la pestaña destino
const DEST_SHEET_NAME = 'Unier';

// Índice (1-based) de la columna por la que quitar duplicados (C = 3)
const UNIQUE_COLUMN_INDEX = 3;


/***** FUNCIÓN PRINCIPAL *****/

function procesarTotalPlantillaEntreFechas() {
  // 1) Buscar el último .xlsx por fecha de actualización (lastUpdated)
  const rootFolder = DriveApp.getFolderById(ROOT_FOLDER_ID);
  const latestFile = findLatestXlsxByNameRecursive(rootFolder, TARGET_XLSX_NAME);

  if (!latestFile) {
    throw new Error('No se ha encontrado ningún archivo con nombre exactamente: ' + TARGET_XLSX_NAME);
  }

  Logger.log(
    'Archivo encontrado: ' + latestFile.getName() +
    ' | ID: ' + latestFile.getId() +
    ' | Última actualización: ' + latestFile.getLastUpdated()
  );

  // 2) Convertir el .xlsx a Google Sheet temporal usando Drive API avanzada v2
  const tempSpreadsheet = convertXlsxToSpreadsheet(latestFile);

  try {
    // 3) Leer datos de la primera hoja
    const tempSheet = tempSpreadsheet.getSheets()[0];
    const values = tempSheet.getDataRange().getValues();

    if (!values || values.length === 0) {
      throw new Error('El archivo convertido está vacío.');
    }

    // 4) Eliminar duplicados por columna C (índice 3, 1-based)
    const cleanedValues = removeDuplicatesByColumn(values, UNIQUE_COLUMN_INDEX);

    if (cleanedValues.length === 0) {
      throw new Error('Después de eliminar duplicados, no quedan filas.');
    }

    // 5) Escribir el resultado en el Google Sheet destino, pestaña "Unier"
    const destSs = SpreadsheetApp.openById(DEST_SPREADSHEET_ID);
    const destSheet = destSs.getSheetByName(DEST_SHEET_NAME);

    if (!destSheet) {
      throw new Error('No existe la pestaña "' + DEST_SHEET_NAME + '" en el archivo destino.');
    }

    destSheet.clearContents();
    destSheet.clearFormats();

    destSheet
      .getRange(1, 1, cleanedValues.length, cleanedValues[0].length)
      .setValues(cleanedValues);

    Logger.log(
      'Datos copiados correctamente a: ' + destSs.getName() +
      ' | Hoja: ' + DEST_SHEET_NAME
    );
  } finally {
    // 6) Borrar el spreadsheet temporal para no dejar basura en Drive
    try {
      const tempFile = DriveApp.getFileById(tempSpreadsheet.getId());
      tempFile.setTrashed(true);
      Logger.log('Spreadsheet temporal enviado a la papelera: ' + tempSpreadsheet.getId());
    } catch (e) {
      Logger.log('No se pudo borrar el spreadsheet temporal: ' + e.message);
    }
  }
}


/***** HELPERS *****/

/**
 * Recorre recursivamente la carpeta y subcarpetas buscando archivos .xlsx
 * con nombre EXACTO = targetName y devuelve el más reciente por lastUpdated.
 */
function findLatestXlsxByNameRecursive(folder, targetName) {
  let latestFile = null;
  let latestTime = 0;

  // 1) Archivos en esta carpeta
  const files = folder.getFiles();
  while (files.hasNext()) {
    const file = files.next();
    const name = file.getName();

    // MIME de .xlsx
    const mime = file.getMimeType();
    const isXlsx =
      mime === MimeType.MICROSOFT_EXCEL ||
      mime === 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

    if (isXlsx && name === targetName) {
      const updatedTime = file.getLastUpdated().getTime();
      if (updatedTime > latestTime) {
        latestTime = updatedTime;
        latestFile = file;
      }
    }
  }

  // 2) Recorrer subcarpetas
  const subfolders = folder.getFolders();
  while (subfolders.hasNext()) {
    const sub = subfolders.next();
    const subLatest = findLatestXlsxByNameRecursive(sub, targetName);
    if (subLatest) {
      const updatedTime = subLatest.getLastUpdated().getTime();
      if (updatedTime > latestTime) {
        latestTime = updatedTime;
        latestFile = subLatest;
      }
    }
  }

  return latestFile;
}


/**
 * Convierte un archivo .xlsx a Google Spreadsheet usando Drive API avanzada v2.
 * Devuelve un objeto Spreadsheet (SpreadsheetApp).
 */
function convertXlsxToSpreadsheet(xlsxFile) {
  // En v2 se usa "title" en vez de "name"
  const resource = {
    title: xlsxFile.getName().replace(/\.xlsx$/i, ''),
    mimeType: MimeType.GOOGLE_SHEETS   // 'application/vnd.google-apps.spreadsheet'
  };

  // supportsTeamDrives: true para unidades compartidas
  const copiedFile = Drive.Files.copy(resource, xlsxFile.getId(), {
    supportsTeamDrives: true
  });

  return SpreadsheetApp.openById(copiedFile.id);
}


/**
 * Elimina duplicados por una columna (1-based).
 * - Mantiene la primera fila como cabecera.
 * - Conserva la primera aparición de cada valor.
 * - Las filas con valor vacío en esa columna se conservan todas.
 */
function removeDuplicatesByColumn(values, colIndex1Based) {
  if (!values || values.length === 0) return [];

  const colIndex = colIndex1Based - 1;
  const header = values[0];
  const result = [header];

  const seen = {};

  for (let i = 1; i < values.length; i++) {
    const row = values[i];
    const key = String(row[colIndex]);

    if (key === '' || key === 'undefined' || key === 'null') {
      result.push(row);
      continue;
    }

    if (!seen[key]) {
      seen[key] = true;
      result.push(row);
    }
  }

  return result;
}
