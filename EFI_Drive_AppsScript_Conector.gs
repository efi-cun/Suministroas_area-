/**
 * ============================================================================
 * EFI NEXUS — CONECTOR GOOGLE APPS SCRIPT PARA GOOGLE DRIVE EN VIVO
 * ============================================================================
 * Carpeta raíz configurada:
 *   https://drive.google.com/drive/folders/1BcJzV5kgv5Pt9w12_s78-BJOtRvQm-t5
 *
 * Funcionalidades:
 *   1. ?action=list   -> Lista recursivamente carpetas y archivos (.xlsx, .xlsm,
 *                        Google Sheets, .json) con fecha de modificación y URL.
 *   2. ?action=data   -> Obtiene el dataset completo en formato compacto
 *                        { meta, cargos, software, rutas, brechas, kanban }
 *                        desde:
 *                          a) efi_compact.json / efi_data.json en la carpeta
 *                          b) EFI_Planificador_Rutas_Formacion (.xlsm/.xlsx/Sheet)
 *                             convirtiendo temporalmente Excel -> Google Sheet
 *                             mediante Drive API (v2/v3 o REST fallback).
 *   3. ?action=health -> Verificación rápida de conectividad y estado de carpeta.
 *   4. Soporte CORS (simple GET sin preflight) + JSONP (?callback=miFuncion).
 *
 * Despliegue recomendado en script.google.com:
 *   - Implementar > Nueva implementación > Aplicación web
 *   - Ejecutar como: Yo (propietario con acceso a la carpeta)
 *   - Quién tiene acceso: Cualquier usuario (Anyone)
 *   - Opcional: Habilitar servicio avanzado "Drive API" en Servicios (+)
 *     (si no se habilita, el script usa UrlFetchApp + OAuthToken contra Drive v3).
 * ============================================================================
 */

var EFI_CONFIG = {
  FOLDER_ID: '1BcJzV5kgv5Pt9w12_s78-BJOtRvQm-t5',
  JSON_CANDIDATES: ['efi_compact.json', 'efi_data.json'],
  MASTER_XL_CANDIDATES: [
    'EFI_Planificador_Rutas_Formacion.xlsm',
    'EFI_Planificador_Rutas_Formacion.xlsx',
    'EFI_Planificador_Rutas_Formacion',
    'EFI_Centro_Comando_Analitico.xlsm',
    'EFI_Centro_Comando_Analitico.xlsx',
    'EFI_Centro_Comando_Analitico'
  ],
  SHEET_MAP: [
    { key: 'cargos',   sheetNames: ['01_BD_CARGOS', '05_DATA_CARGOS'],               anchorCol: 'ID_Cargo' },
    { key: 'software', sheetNames: ['02_SOFTWARE_POR_CARGO', '06_DATA_SOFTWARE'],      anchorCol: 'ID_SW' },
    { key: 'rutas',    sheetNames: ['03_RUTAS_APRENDIZAJE_CARGO', '07_DATA_RUTAS'],    anchorCol: 'ID_Ruta_Item' },
    { key: 'brechas',  sheetNames: ['04_AUDITORIA_BRECHAS', '08_DATA_BRECHAS'],       anchorCol: 'ID_Brecha' },
    { key: 'kanban',   sheetNames: ['06_KANBAN_SEGUIMIENTO', '09_DATA_KANBAN'],      anchorCol: 'ID_Colaborador' }
  ],
  CACHE_SECONDS_LIST: 120,
  SUPPORTED_EXT_REGEX: /\.(xlsx|xlsm|json)$/i
};

/**
 * Punto de entrada HTTP GET para Web App de Apps Script.
 * Soporta ?action=list | data | health y parámetro opcional ?callback=... (JSONP).
 */
function doGet(e) {
  var params = (e && e.parameter) ? e.parameter : {};
  var action = String(params.action || 'data').toLowerCase().trim();
  var folderId = String(params.folderId || EFI_CONFIG.FOLDER_ID).trim();
  var callback = params.callback ? String(params.callback).trim() : '';
  var forceRefresh = params.refresh === '1' || params.refresh === 'true';

  var payload;
  try {
    if (action === 'health' || action === 'ping') {
      payload = handleHealth_(folderId);
    } else if (action === 'list') {
      payload = handleList_(folderId, forceRefresh);
    } else if (action === 'data' || action === 'sync') {
      payload = handleData_(folderId, params);
    } else {
      payload = {
        ok: false,
        error: 'UNKNOWN_ACTION',
        message: 'Acción no soportada: ' + action + '. Usa action=list, action=data o action=health.'
      };
    }
  } catch (err) {
    payload = {
      ok: false,
      error: 'APPS_SCRIPT_ERROR',
      message: err && err.message ? err.message : String(err),
      stack: err && err.stack ? String(err.stack) : ''
    };
  }

  return buildResponse_(payload, callback);
}

/**
 * Construye salida JSON o JSONP (si callback es válido).
 * Nota: Las Web Apps de Apps Script desplegadas para "Cualquier usuario"
 * devuelven Access-Control-Allow-Origin automáticamente en GET simples.
 */
function buildResponse_(obj, callback) {
  var json = JSON.stringify(obj);
  if (callback && /^[a-zA-Z_$][0-9a-zA-Z_$.]*$/.test(callback)) {
    return ContentService
      .createTextOutput(callback + '(' + json + ');')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService
    .createTextOutput(json)
    .setMimeType(ContentService.MimeType.JSON);
}

/* ============================================================================
 * HANDLERS PRINCIPALES
 * ========================================================================== */

function handleHealth_(folderId) {
  var folder = DriveApp.getFolderById(folderId);
  return {
    ok: true,
    service: 'EFI_Drive_AppsScript_Conector',
    version: '1.0.0',
    folderId: folder.getId(),
    folderName: folder.getName(),
    folderUrl: folder.getUrl(),
    timestamp: formatIsoNow_()
  };
}

function handleList_(folderId, forceRefresh) {
  var cache = CacheService.getScriptCache();
  var cacheKey = 'efi_list_' + folderId;
  if (!forceRefresh) {
    var cached = cache.get(cacheKey);
    if (cached) {
      var parsed = JSON.parse(cached);
      parsed.fromScriptCache = true;
      return parsed;
    }
  }

  var scan = scanFolderRecursive_(folderId);
  var result = {
    ok: true,
    action: 'list',
    folderId: scan.root.id,
    folderName: scan.root.name,
    folderUrl: scan.root.url,
    generatedAt: formatIsoNow_(),
    fromScriptCache: false,
    stats: scan.stats,
    folders: scan.folders,
    files: scan.files
  };

  try {
    var serialized = JSON.stringify(result);
    if (serialized.length < 95000) {
      cache.put(cacheKey, serialized, EFI_CONFIG.CACHE_SECONDS_LIST);
    }
  } catch (ignore) {}

  return result;
}

function handleData_(folderId, params) {
  var scan = scanFolderRecursive_(folderId);
  var preferredFileId = params && params.fileId ? String(params.fileId).trim() : '';

  // 1. Si se solicitó un fileId específico
  if (preferredFileId) {
    var explicitFile = DriveApp.getFileById(preferredFileId);
    return loadDatasetFromFile_(explicitFile, scan);
  }

  // 2. Prioridad 1: Buscar efi_compact.json o efi_data.json en raíz o subcarpetas
  var jsonFile = findBestMatch_(scan.files, EFI_CONFIG.JSON_CANDIDATES, ['json']);
  if (jsonFile) {
    var fJson = DriveApp.getFileById(jsonFile.id);
    return loadDatasetFromJsonFile_(fJson, scan);
  }

  // 3. Prioridad 2: Buscar EFI_Planificador_Rutas_Formacion (.xlsm / .xlsx / Google Sheet)
  var masterFile = findBestMatch_(scan.files, EFI_CONFIG.MASTER_XL_CANDIDATES, ['xlsm', 'xlsx', 'gsheet']);
  if (masterFile) {
    var fMaster = DriveApp.getFileById(masterFile.id);
    return loadDatasetFromWorkbook_(fMaster, scan);
  }

  // 4. Ningún maestro encontrado todavía en la carpeta Drive (ej. solo archivos de áreas)
  return {
    ok: false,
    error: 'MASTER_DATA_NOT_FOUND_IN_DRIVE',
    message: 'La carpeta "' + scan.root.name + '" es accesible y contiene ' +
             scan.stats.totalFiles + ' archivos en ' + scan.stats.totalFolders +
             ' subcarpetas, pero aún no contiene efi_compact.json / efi_data.json ni ' +
             'EFI_Planificador_Rutas_Formacion.xlsm/.xlsx.',
    folderId: scan.root.id,
    folderName: scan.root.name,
    folderUrl: scan.root.url,
    generatedAt: formatIsoNow_(),
    stats: scan.stats,
    files: scan.files
  };
}

/* ============================================================================
 * ESCANEO RECURSIVO DE GOOGLE DRIVE
 * ========================================================================== */

function scanFolderRecursive_(folderId) {
  var rootFolder = DriveApp.getFolderById(folderId);
  var folders = [];
  var files = [];
  var stats = {
    totalFolders: 0,
    totalFiles: 0,
    xlsxCount: 0,
    xlsmCount: 0,
    gsheetCount: 0,
    jsonCount: 0,
    otherCount: 0
  };

  function walk(folder, relPath) {
    // Archivos en esta carpeta
    var fileIt = folder.getFiles();
    while (fileIt.hasNext()) {
      var f = fileIt.next();
      if (f.isTrashed()) continue;
      var name = f.getName();
      var mime = f.getMimeType();
      var ext = extractExtension_(name);
      var kind = classifyFileKind_(ext, mime);

      if (kind === 'xlsx') stats.xlsxCount++;
      else if (kind === 'xlsm') stats.xlsmCount++;
      else if (kind === 'gsheet') stats.gsheetCount++;
      else if (kind === 'json') stats.jsonCount++;
      else stats.otherCount++;

      stats.totalFiles++;

      files.push({
        id: f.getId(),
        name: name,
        path: relPath ? (relPath + '/' + name) : name,
        folderId: folder.getId(),
        folderName: folder.getName(),
        extension: ext,
        kind: kind,
        mimeType: mime,
        sizeBytes: f.getSize(),
        lastUpdated: Utilities.formatDate(f.getLastUpdated(), Session.getScriptTimeZone(), "yyyy-MM-dd'T'HH:mm:ssXXX"),
        createdDate: Utilities.formatDate(f.getDateCreated(), Session.getScriptTimeZone(), "yyyy-MM-dd'T'HH:mm:ssXXX"),
        webViewLink: f.getUrl(),
        downloadUrl: kind === 'gsheet'
          ? 'https://docs.google.com/spreadsheets/d/' + f.getId() + '/export?format=xlsx'
          : 'https://drive.google.com/uc?export=download&id=' + f.getId()
      });
    }

    // Subcarpetas
    var subIt = folder.getFolders();
    while (subIt.hasNext()) {
      var sub = subIt.next();
      if (sub.isTrashed()) continue;
      stats.totalFolders++;
      var subPath = relPath ? (relPath + '/' + sub.getName()) : sub.getName();
      var subInfo = {
        id: sub.getId(),
        name: sub.getName(),
        path: subPath,
        url: sub.getUrl()
      };
      folders.push(subInfo);
      walk(sub, subPath);
    }
  }

  walk(rootFolder, '');

  files.sort(function(a, b) {
    return a.path.localeCompare(b.path);
  });
  folders.sort(function(a, b) {
    return a.path.localeCompare(b.path);
  });

  return {
    root: {
      id: rootFolder.getId(),
      name: rootFolder.getName(),
      url: rootFolder.getUrl()
    },
    stats: stats,
    folders: folders,
    files: files
  };
}

/* ============================================================================
 * LECTURA DE JSON Y CONVERSIÓN DE EXCEL (.xlsm / .xlsx) -> FORMATO PORTAL
 * ========================================================================== */

function loadDatasetFromFile_(file, scan) {
  var name = file.getName();
  var mime = file.getMimeType();
  var ext = extractExtension_(name);
  var kind = classifyFileKind_(ext, mime);
  if (kind === 'json') {
    return loadDatasetFromJsonFile_(file, scan);
  }
  return loadDatasetFromWorkbook_(file, scan);
}

function loadDatasetFromJsonFile_(file, scan) {
  var rawText = file.getBlob().getDataAsString('UTF-8');
  var parsed = JSON.parse(rawText);

  var normalized = {
    ok: true,
    sourceMode: 'drive_json',
    meta: parsed.meta || {},
    cargos: normalizeTable_(parsed.cargos),
    software: normalizeTable_(parsed.software),
    rutas: normalizeTable_(parsed.rutas),
    brechas: normalizeTable_(parsed.brechas),
    kanban: normalizeTable_(parsed.kanban)
  };

  // Conservar tablas auxiliares si existen en efi_compact.json
  var extraKeys = ['sprints', 'modelo702010', 'addieSam', 'capsulas', 'reglasSW', 'catSW'];
  for (var i = 0; i < extraKeys.length; i++) {
    var k = extraKeys[i];
    if (parsed[k]) normalized[k] = normalizeTable_(parsed[k]);
  }

  normalized.meta.sourceFile = normalized.meta.sourceFile || file.getName();
  normalized.meta.generatedAt = normalized.meta.generatedAt || formatIsoNow_();
  normalized.meta.driveSync = {
    folderId: scan.root.id,
    folderName: scan.root.name,
    fileId: file.getId(),
    fileName: file.getName(),
    fileLastUpdated: Utilities.formatDate(file.getLastUpdated(), Session.getScriptTimeZone(), "yyyy-MM-dd'T'HH:mm:ssXXX"),
    syncedAt: formatIsoNow_(),
    totalDriveFiles: scan.stats.totalFiles
  };

  return normalized;
}

function loadDatasetFromWorkbook_(file, scan) {
  var mime = file.getMimeType();
  var tempSheetId = null;
  var spreadsheet;

  try {
    if (mime === MimeType.GOOGLE_SHEETS) {
      spreadsheet = SpreadsheetApp.openById(file.getId());
    } else {
      tempSheetId = convertExcelToGoogleSheet_(file);
      spreadsheet = SpreadsheetApp.openById(tempSheetId);
    }

    var out = {
      ok: true,
      sourceMode: mime === MimeType.GOOGLE_SHEETS ? 'drive_gsheet' : 'drive_excel_converted',
      meta: {
        generatedAt: formatIsoNow_(),
        sourceFile: file.getName(),
        driveSync: {
          folderId: scan.root.id,
          folderName: scan.root.name,
          fileId: file.getId(),
          fileName: file.getName(),
          fileLastUpdated: Utilities.formatDate(file.getLastUpdated(), Session.getScriptTimeZone(), "yyyy-MM-dd'T'HH:mm:ssXXX"),
          syncedAt: formatIsoNow_(),
          totalDriveFiles: scan.stats.totalFiles
        }
      }
    };

    for (var i = 0; i < EFI_CONFIG.SHEET_MAP.length; i++) {
      var spec = EFI_CONFIG.SHEET_MAP[i];
      var sheet = null;
      for (var sIdx = 0; sIdx < spec.sheetNames.length; sIdx++) {
        sheet = spreadsheet.getSheetByName(spec.sheetNames[sIdx]);
        if (sheet) break;
      }
      out[spec.key] = sheet
        ? extractCompactTableFromSheet_(sheet, spec.anchorCol)
        : { cols: [], rows: [] };
    }

    return out;
  } finally {
    if (tempSheetId) {
      try {
        trashTempFile_(tempSheetId);
      } catch (ignore) {}
    }
  }
}

/**
 * Convierte un archivo .xlsx/.xlsm de Drive a Google Sheet temporal.
 * Intenta primero el servicio avanzado `Drive` (v2 o v3) y hace fallback
 * automático a Drive REST API v3 usando ScriptApp.getOAuthToken().
 */
function convertExcelToGoogleSheet_(file) {
  var tempTitle = '__EFI_TMP_' + file.getName() + '_' + Date.now();
  var fileId = file.getId();

  // 1. Si el servicio avanzado Drive está habilitado en el proyecto Apps Script
  if (typeof Drive !== 'undefined' && Drive.Files) {
    if (typeof Drive.Files.copy === 'function') {
      // Drive v2 usa resource.title; Drive v3 usa resource.name
      try {
        var copiedV3 = Drive.Files.copy({
          name: tempTitle,
          mimeType: MimeType.GOOGLE_SHEETS
        }, fileId, { supportsAllDrives: true });
        if (copiedV3 && copiedV3.id) return copiedV3.id;
      } catch (eV3) {
        var copiedV2 = Drive.Files.copy({
          title: tempTitle,
          mimeType: MimeType.GOOGLE_SHEETS
        }, fileId, { convert: true, supportsAllDrives: true });
        if (copiedV2 && copiedV2.id) return copiedV2.id;
      }
    }
  }

  // 2. Fallback sin servicio avanzado: Drive API v3 via UrlFetchApp + OAuthToken
  var token = ScriptApp.getOAuthToken();
  var copyUrl = 'https://www.googleapis.com/drive/v3/files/' +
                encodeURIComponent(fileId) +
                '/copy?supportsAllDrives=true';

  var resp = UrlFetchApp.fetch(copyUrl, {
    method: 'post',
    contentType: 'application/json',
    headers: { Authorization: 'Bearer ' + token },
    payload: JSON.stringify({
      name: tempTitle,
      mimeType: 'application/vnd.google-apps.spreadsheet'
    }),
    muteHttpExceptions: true
  });

  if (resp.getResponseCode() >= 200 && resp.getResponseCode() < 300) {
    var created = JSON.parse(resp.getContentText());
    if (created && created.id) return created.id;
  }

  throw new Error(
    'No fue posible convertir "' + file.getName() + '" a Google Sheet (HTTP ' +
    resp.getResponseCode() + '): ' + resp.getContentText()
  );
}

function trashTempFile_(fileId) {
  try {
    DriveApp.getFileById(fileId).setTrashed(true);
    return;
  } catch (e) {}

  var token = ScriptApp.getOAuthToken();
  UrlFetchApp.fetch('https://www.googleapis.com/drive/v3/files/' + encodeURIComponent(fileId), {
    method: 'delete',
    headers: { Authorization: 'Bearer ' + token },
    muteHttpExceptions: true
  });
}

/**
 * Detecta la fila de encabezado buscando `anchorCol` dentro de las primeras 20 filas
 * (por ejemplo fila 9 en 01_BD_CARGOS, fila 4 en 04_AUDITORIA_BRECHAS, fila 7 en 06_KANBAN)
 * y extrae { cols, rows } preservando tipos numéricos y fechas ISO.
 */
function extractCompactTableFromSheet_(sheet, anchorCol) {
  var lastRow = sheet.getLastRow();
  var lastCol = sheet.getLastColumn();
  if (lastRow < 1 || lastCol < 1) return { cols: [], rows: [] };

  var values = sheet.getRange(1, 1, lastRow, lastCol).getValues();
  var headerIdx = -1;
  var anchorColIdx = -1;
  var maxScan = Math.min(values.length, 25);

  for (var r = 0; r < maxScan; r++) {
    for (var c = 0; c < values[r].length; c++) {
      if (String(values[r][c] || '').trim() === anchorCol) {
        headerIdx = r;
        anchorColIdx = c;
        break;
      }
    }
    if (headerIdx !== -1) break;
  }

  if (headerIdx === -1 || anchorColIdx === -1) {
    return { cols: [], rows: [] };
  }

  var rawHeaders = values[headerIdx];
  var activeColIndices = [];
  var cols = [];
  for (var c2 = 0; c2 < rawHeaders.length; c2++) {
    var h = String(rawHeaders[c2] || '').trim();
    if (h) {
      activeColIndices.push(c2);
      cols.push(h);
    }
  }

  if (activeColIndices.length === 0) {
    return { cols: [], rows: [] };
  }

  var tz = Session.getScriptTimeZone();
  var rows = [];
  for (var r2 = headerIdx + 1; r2 < values.length; r2++) {
    var rowArr = values[r2];
    var anchorVal = rowArr[anchorColIdx];
    if (anchorVal === '' || anchorVal === null || typeof anchorVal === 'undefined') {
      continue;
    }

    var outRow = [];
    for (var k = 0; k < activeColIndices.length; k++) {
      var cell = rowArr[activeColIndices[k]];
      if (cell instanceof Date) {
        outRow.push(Utilities.formatDate(cell, tz, 'yyyy-MM-dd'));
      } else if (typeof cell === 'number' || typeof cell === 'boolean') {
        outRow.push(cell);
      } else if (cell === null || typeof cell === 'undefined') {
        outRow.push('');
      } else {
        outRow.push(String(cell));
      }
    }
    rows.push(outRow);
  }

  return { cols: cols, rows: rows };
}

/**
 * Normaliza tanto { cols, rows } como Array<Object> hacia { cols, rows }.
 */
function normalizeTable_(tbl) {
  if (!tbl) return { cols: [], rows: [] };
  if (Array.isArray(tbl.cols) && Array.isArray(tbl.rows)) return tbl;
  if (Array.isArray(tbl)) {
    if (tbl.length === 0) return { cols: [], rows: [] };
    var cols = Object.keys(tbl[0]);
    var rows = tbl.map(function(obj) {
      return cols.map(function(col) {
        return obj[col] !== undefined && obj[col] !== null ? obj[col] : '';
      });
    });
    return { cols: cols, rows: rows };
  }
  return { cols: [], rows: [] };
}

/* ============================================================================
 * UTILIDADES
 * ========================================================================== */

function findBestMatch_(files, candidateNames, allowedKinds) {
  for (var i = 0; i < candidateNames.length; i++) {
    var target = candidateNames[i].toLowerCase();
    for (var j = 0; j < files.length; j++) {
      var f = files[j];
      if (allowedKinds.indexOf(f.kind) === -1) continue;
      if (f.name.toLowerCase() === target) return f;
    }
  }
  // Búsqueda parcial por prefijo si no hubo match exacto
  for (var a = 0; a < candidateNames.length; a++) {
    var base = candidateNames[a].replace(/\.(xlsx|xlsm|json)$/i, '').toLowerCase();
    for (var b = 0; b < files.length; b++) {
      var fb = files[b];
      if (allowedKinds.indexOf(fb.kind) === -1) continue;
      if (fb.name.toLowerCase().indexOf(base) !== -1) return fb;
    }
  }
  return null;
}

function extractExtension_(name) {
  var idx = name.lastIndexOf('.');
  return idx !== -1 ? name.slice(idx + 1).toLowerCase() : '';
}

function classifyFileKind_(ext, mime) {
  if (mime === MimeType.GOOGLE_SHEETS) return 'gsheet';
  if (ext === 'xlsx') return 'xlsx';
  if (ext === 'xlsm') return 'xlsm';
  if (ext === 'json') return 'json';
  return ext || 'other';
}

function formatIsoNow_() {
  return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd'T'HH:mm:ssXXX");
}
