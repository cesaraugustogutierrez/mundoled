/**
 * Servicio de gestión de Planos (Drive 2000x2000), Estanterías (Rectángulos) y Catálogo de Ubicaciones.
 */

function getOrCreatePlanosFolder() {
  const iter = DriveApp.getFoldersByName(APP_CONFIG.DRIVE_FOLDER_NAME);
  if (iter.hasNext()) {
    return iter.next();
  }
  const folder = DriveApp.createFolder(APP_CONFIG.DRIVE_FOLDER_NAME);
  return folder;
}

/**
 * Sube una imagen de plano (2000x2000 px) a Google Drive y la vincula al piso.
 */
function subirPlanoPiso(piso, base64Data, fileName, mimeType) {
  ensureSheetsSetup();
  const folder = getOrCreatePlanosFolder();
  const cleanB64 = String(base64Data).replace(/^data:image\/[a-zA-Z+]+;base64,/, '');
  const bytes = Utilities.base64Decode(cleanB64);
  const blob = Utilities.newBlob(bytes, mimeType || 'image/png', piso + '_' + (fileName || 'plano.png'));
  const file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  const fileId = file.getId();

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(APP_CONFIG.SHEETS.PLANOS);
  const data = sheet.getDataRange().getValues();
  const idx = indexMap(data[0]);
  const nowIso = new Date().toISOString();

  let updated = false;
  for (let r = 1; r < data.length; r++) {
    if (data[r][idx.piso] === piso) {
      sheet.getRange(r + 1, idx.drive_file_id + 1).setValue(fileId);
      sheet.getRange(r + 1, idx.actualizado_en + 1).setValue(nowIso);
      updated = true;
      break;
    }
  }
  if (!updated) {
    sheet.appendRow([piso, piso, fileId, 1000, 1900, nowIso]);
  }

  return { ok: true, fileId: fileId, piso: piso };
}

/**
 * Retorna la imagen del plano en DataURL base64 (cacheada) para evitar bloqueos CORS en móviles.
 */
function getPlanoDataUrl(fileId) {
  if (!fileId) return { ok: false, dataUrl: '' };
  const file = DriveApp.getFileById(fileId);
  const blob = file.getBlob();
  const mime = blob.getContentType() || 'image/png';
  const b64 = Utilities.base64Encode(blob.getBytes());
  return { ok: true, dataUrl: 'data:' + mime + ';base64,' + b64 };
}

/**
 * Guarda las coordenadas (x, y) de la Puerta / Zona de entrega de un piso (referencia de ruta).
 */
function guardarPuertaPiso(piso, puertaX, puertaY) {
  ensureSheetsSetup();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(APP_CONFIG.SHEETS.PLANOS);
  const data = sheet.getDataRange().getValues();
  const idx = indexMap(data[0]);
  const nowIso = new Date().toISOString();

  for (let r = 1; r < data.length; r++) {
    if (data[r][idx.piso] === piso) {
      sheet.getRange(r + 1, idx.puerta_x + 1).setValue(Math.round(Number(puertaX)));
      sheet.getRange(r + 1, idx.puerta_y + 1).setValue(Math.round(Number(puertaY)));
      sheet.getRange(r + 1, idx.actualizado_en + 1).setValue(nowIso);
      return { ok: true };
    }
  }
  throw new Error('Piso no encontrado: ' + piso);
}

/**
 * Crea o actualiza un rectángulo de estantería en el plano 2000x2000.
 */
function guardarEstanteria(est) {
  ensureSheetsSetup();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(APP_CONFIG.SHEETS.ESTANTERIAS);
  const data = sheet.getDataRange().getValues();
  const idx = indexMap(data[0]);

  const estId = est.estanteria_id || Utilities.getUuid();
  let existingRow = null;
  let existingRowNum = -1;
  for (let r = 1; r < data.length; r++) {
    if (data[r][idx.estanteria_id] === estId) {
      existingRow = data[r];
      existingRowNum = r + 1;
      break;
    }
  }

  const w = Math.round(Number(est.width || 80));
  const h = Math.round(Number(est.height || 40));
  const defaultOrient = w >= h ? 'H' : 'V';

  const rowValues = [
    estId,
    est.piso,
    String(est.numero_lado || '').trim(),
    String(est.etiqueta || ('Est. ' + (est.numero_lado || ''))).trim(),
    Math.round(Number(est.x || 0)),
    Math.round(Number(est.y || 0)),
    w,
    h,
    Number(est.filas !== undefined ? est.filas : (existingRow ? existingRow[idx.filas] : 1)) || 1,
    Number(est.columnas !== undefined ? est.columnas : (existingRow ? existingRow[idx.columnas] : 1)) || 1,
    String(est.orientacion !== undefined ? est.orientacion : (existingRow ? existingRow[idx.orientacion] : defaultOrient)) || defaultOrient,
    String(est.subdivisiones_json !== undefined ? est.subdivisiones_json : (existingRow ? existingRow[idx.subdivisiones_json] : '{}')) || '{}'
  ];

  if (existingRowNum > 0) {
    sheet.getRange(existingRowNum, 1, 1, rowValues.length).setValues([rowValues]);
    return { ok: true, estanteria_id: estId };
  }

  sheet.appendRow(rowValues);
  return { ok: true, estanteria_id: estId };
}

/**
 * Actualiza filas (A..Z), columnas (1..100), orientación en mapa y subdivisiones JSON de una estantería.
 */
function guardarEstructuraEstanteria(estanteriaId, filas, columnas, orientacion, subdivisionesJson) {
  ensureSheetsSetup();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(APP_CONFIG.SHEETS.ESTANTERIAS);
  const data = sheet.getDataRange().getValues();
  const idx = indexMap(data[0]);

  for (let r = 1; r < data.length; r++) {
    if (data[r][idx.estanteria_id] === estanteriaId) {
      sheet.getRange(r + 1, idx.filas + 1).setValue(Math.max(1, Math.min(26, Number(filas || 1))));
      sheet.getRange(r + 1, idx.columnas + 1).setValue(Math.max(1, Math.min(100, Number(columnas || 1))));
      sheet.getRange(r + 1, idx.orientacion + 1).setValue(orientacion || 'H');
      sheet.getRange(r + 1, idx.subdivisiones_json + 1).setValue(
        typeof subdivisionesJson === 'string' ? subdivisionesJson : JSON.stringify(subdivisionesJson || {})
      );
      return { ok: true };
    }
  }
  throw new Error('Estantería no encontrada.');
}

/**
 * Asigna uno o varios códigos a una casilla o sub-casilla (ej: 3-A2 o 3-A2-B3).
 */
function asignarCodigosACasilla(piso, estanteriaId, nomenclatura, itemsList) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    ensureSheetsSetup();
    const nomClean = String(nomenclatura || '').trim().toUpperCase();
    // Extraer nivel y columna principal si viene en formato EST-A2 o EST-A2-B3
    const parts = nomClean.split('-');
    let nivel = '';
    let ubic = '';
    if (parts.length >= 2) {
      const m = parts[1].match(/^([A-Z]+)(\d+)$/);
      if (m) {
        nivel = m[1];
        ubic = m[2];
      }
    }

    const results = [];
    (itemsList || []).forEach((it) => {
      const cod = typeof it === 'string' ? it : it.codigo;
      const desc = typeof it === 'string' ? '' : (it.descripcion || '');
      if (!cod || !String(cod).trim()) return;
      const r = guardarProductoCatalogo({
        codigo: cod,
        descripcion: desc,
        piso: piso,
        estanteria_id: estanteriaId,
        nivel: nivel,
        ubicacion: ubic,
        nomenclatura: nomClean
      });
      results.push(r);
    });
    return { ok: true, assigned: results.length };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Elimina un código del catálogo de ubicaciones.
 */
function eliminarCodigoCatalogo(codigo) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(APP_CONFIG.SHEETS.CATALOGO);
  const data = sheet.getDataRange().getValues();
  const idx = indexMap(data[0]);
  const codNorm = normalizeCodigo(codigo);

  for (let r = data.length - 1; r >= 1; r--) {
    if (normalizeCodigo(data[r][idx.codigo]) === codNorm) {
      sheet.deleteRow(r + 1);
      return { ok: true };
    }
  }
  return { ok: false };
}

/**
 * Elimina un rectángulo de estantería del plano.
 */
function eliminarEstanteria(estanteriaId) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(APP_CONFIG.SHEETS.ESTANTERIAS);
  const data = sheet.getDataRange().getValues();
  const idx = indexMap(data[0]);

  for (let r = data.length - 1; r >= 1; r--) {
    if (data[r][idx.estanteria_id] === estanteriaId) {
      sheet.deleteRow(r + 1);
      return { ok: true };
    }
  }
  return { ok: false };
}

/**
 * Crea o actualiza un producto en Catalogo_Ubicaciones y actualiza ítems SIN_UBICACION en curso.
 */
function guardarProductoCatalogo(item) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    ensureSheetsSetup();
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(APP_CONFIG.SHEETS.CATALOGO);
    const data = sheet.getDataRange().getValues();
    const idx = indexMap(data[0]);

    const codNorm = normalizeCodigo(item.codigo);
    if (!codNorm) throw new Error('Código obligatorio.');

    const estanterias = sheetToObjects(APP_CONFIG.SHEETS.ESTANTERIAS);
    const est = estanterias.find((e) => e.estanteria_id === item.estanteria_id);
    const numLado = est ? String(est.numero_lado).trim() : String(item.numero_lado || '').trim();
    const nivel = String(item.nivel || '').trim().toUpperCase();
    const ubicacion = String(item.ubicacion || '').trim();
    const nomenclatura = item.nomenclatura
      ? String(item.nomenclatura).trim().toUpperCase()
      : [numLado, nivel, ubicacion].filter(Boolean).join('-');

    const nowIso = new Date().toISOString();
    const rowValues = [
      codNorm,
      String(item.descripcion || '').trim(),
      String(item.piso || (est ? est.piso : '')).trim(),
      String(item.estanteria_id || '').trim(),
      nivel,
      ubicacion,
      nomenclatura,
      nowIso
    ];

    let found = false;
    for (let r = 1; r < data.length; r++) {
      if (normalizeCodigo(data[r][idx.codigo]) === codNorm) {
        sheet.getRange(r + 1, 1, 1, rowValues.length).setValues([rowValues]);
        found = true;
        break;
      }
    }
    if (!found) {
      sheet.appendRow(rowValues);
    }

    // Actualizar ítems activos que estaban SIN_UBICACION con este código
    actualizarItemsSinUbicacion(codNorm, rowValues[2], rowValues[3], nomenclatura);

    return { ok: true, codigo: codNorm, nomenclatura: nomenclatura };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Importación masiva de catálogo desde texto/CSV (codigo, descripcion, piso, estanteria_numero_lado, nivel, ubicacion).
 */
function importarCatalogoLote(rows) {
  if (!Array.isArray(rows) || rows.length === 0) return { ok: true, imported: 0 };
  const estanterias = sheetToObjects(APP_CONFIG.SHEETS.ESTANTERIAS);
  let count = 0;
  rows.forEach((r) => {
    if (!r.codigo) return;
    const est = estanterias.find((e) =>
      e.piso === r.piso && String(e.numero_lado).trim().toUpperCase() === String(r.numero_lado || '').trim().toUpperCase()
    );
    guardarProductoCatalogo({
      codigo: r.codigo,
      descripcion: r.descripcion || '',
      piso: r.piso || '',
      estanteria_id: est ? est.estanteria_id : '',
      numero_lado: r.numero_lado || '',
      nivel: r.nivel || '',
      ubicacion: r.ubicacion || ''
    });
    count++;
  });
  return { ok: true, imported: count };
}

function actualizarItemsSinUbicacion(codNorm, piso, estanteriaId, nomenclatura) {
  if (!piso) return;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const detSheet = ss.getSheetByName(APP_CONFIG.SHEETS.DETALLE);
  const data = detSheet.getDataRange().getValues();
  const idx = indexMap(data[0]);

  for (let r = 1; r < data.length; r++) {
    const row = data[r];
    if (normalizeCodigo(row[idx.codigo]) === codNorm && row[idx.estado] === APP_CONFIG.ESTADOS_ITEM.SIN_UBICACION) {
      detSheet.getRange(r + 1, idx.piso + 1).setValue(piso);
      detSheet.getRange(r + 1, idx.estanteria_id + 1).setValue(estanteriaId);
      detSheet.getRange(r + 1, idx.nomenclatura + 1).setValue(nomenclatura);
      detSheet.getRange(r + 1, idx.estado + 1).setValue(APP_CONFIG.ESTADOS_ITEM.PENDIENTE);
    }
  }
}

/**
 * Agrega o quita un código de la lista de Códigos Ignorados (ej. bolsas, impuestos).
 */
function toggleCodigoIgnorado(codigo, descripcion, ignorar) {
  ensureSheetsSetup();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(APP_CONFIG.SHEETS.IGNORADOS);
  const data = sheet.getDataRange().getValues();
  const codNorm = normalizeCodigo(codigo);

  for (let r = data.length - 1; r >= 1; r--) {
    if (normalizeCodigo(data[r][0]) === codNorm) {
      if (!ignorar) {
        sheet.deleteRow(r + 1);
      }
      return { ok: true, ignorado: ignorar };
    }
  }

  if (ignorar) {
    sheet.appendRow([codNorm, String(descripcion || '').trim(), 'Omitido manualmente']);
  }
  return { ok: true, ignorado: ignorar };
}
