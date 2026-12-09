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
  const cleanB64 = String(base64Data).replace(/^data:[^;]+;base64,/, '');
  const bytes = Utilities.base64Decode(cleanB64);
  const blob = Utilities.newBlob(bytes, mimeType || 'image/jpeg', piso + '_' + (fileName || 'plano.jpg'));
  const file = folder.createFile(blob);
  try {
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  } catch (e) {
    // Ignorar si la política del dominio restringe enlaces públicos; getPlanoDataUrl lee con permisos del propietario
  }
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
  try {
    let cleanId = String(fileId).trim();
    const urlMatch = cleanId.match(/[-\w]{25,}/);
    if (urlMatch) cleanId = urlMatch[0];
    const file = DriveApp.getFileById(cleanId);
    const blob = file.getBlob();
    const mime = blob.getContentType() || 'image/jpeg';
    const b64 = Utilities.base64Encode(blob.getBytes());
    return { ok: true, dataUrl: 'data:' + mime + ';base64,' + b64 };
  } catch (err) {
    return { ok: false, dataUrl: '', error: err.message };
  }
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
  let maxNumEnPiso = 0;

  for (let r = 1; r < data.length; r++) {
    if (data[r][idx.piso] === est.piso) {
      const n = parseInt(data[r][idx.numero_lado], 10);
      if (!isNaN(n) && n > maxNumEnPiso) maxNumEnPiso = n;
    }
    if (data[r][idx.estanteria_id] === estId) {
      existingRow = data[r];
      existingRowNum = r + 1;
    }
  }

  let numLado = String(est.numero_lado !== undefined ? est.numero_lado : (existingRow ? existingRow[idx.numero_lado] : '')).trim();
  if (!numLado) {
    numLado = String(maxNumEnPiso + 1);
  }

  const w = Math.round(Number(est.width || (existingRow ? existingRow[idx.width] : 80)));
  const h = Math.round(Number(est.height || (existingRow ? existingRow[idx.height] : 40)));
  const defaultFrente = w >= h ? 0 : 90;
  const frenteDeg = est.frente_deg !== undefined
    ? Number(est.frente_deg)
    : (existingRow && existingRow[idx.frente_deg] !== '' && existingRow[idx.frente_deg] !== undefined
      ? Number(existingRow[idx.frente_deg])
      : defaultFrente);
  const defaultOrient = (frenteDeg === 90 || frenteDeg === 270) ? 'V' : 'H';

  const rowValues = [
    estId,
    est.piso,
    numLado,
    String(est.etiqueta || ('Est. ' + numLado)).trim(),
    Math.round(Number(est.x !== undefined ? est.x : (existingRow ? existingRow[idx.x] : 0))),
    Math.round(Number(est.y !== undefined ? est.y : (existingRow ? existingRow[idx.y] : 0))),
    w,
    h,
    Number(est.filas !== undefined ? est.filas : (existingRow ? existingRow[idx.filas] : 1)) || 1,
    Number(est.columnas !== undefined ? est.columnas : (existingRow ? existingRow[idx.columnas] : 1)) || 1,
    String(est.orientacion !== undefined ? est.orientacion : (existingRow ? existingRow[idx.orientacion] : defaultOrient)) || defaultOrient,
    String(est.subdivisiones_json !== undefined ? est.subdivisiones_json : (existingRow ? existingRow[idx.subdivisiones_json] : '{}')) || '{}',
    frenteDeg
  ];

  if (existingRowNum > 0) {
    sheet.getRange(existingRowNum, 1, 1, rowValues.length).setValues([rowValues]);
    return { ok: true, estanteria_id: estId, numero_lado: numLado };
  }

  sheet.appendRow(rowValues);
  return { ok: true, estanteria_id: estId, numero_lado: numLado };
}

/**
 * Inserta una estantería nueva después de `despuesDeNum` (con 1 o 2 caras),
 * corriendo la numeración posterior (+1 o +2) en Estanterias_Mapa, subdivisiones, Catálogo y Facturas activas.
 */
function insertarEstanteriaIntermedia(piso, despuesDeNum, caras) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    ensureSheetsSetup();
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const refNum = Math.max(0, parseInt(despuesDeNum, 10) || 0);
    const numCaras = Number(caras) === 2 ? 2 : 1;

    const estSheet = ss.getSheetByName(APP_CONFIG.SHEETS.ESTANTERIAS);
    const estData = estSheet.getDataRange().getValues();
    const eIdx = indexMap(estData[0]);

    let refRack = null;
    const estIdToNumChange = {}; // estId -> { oldNum, newNum }

    for (let r = 1; r < estData.length; r++) {
      const row = estData[r];
      if (row[eIdx.piso] !== piso) continue;
      const n = parseInt(row[eIdx.numero_lado], 10);
      if (n === refNum) {
        refRack = {
          x: Number(row[eIdx.x]),
          y: Number(row[eIdx.y]),
          width: Number(row[eIdx.width]),
          height: Number(row[eIdx.height]),
          frente_deg: Number(row[eIdx.frente_deg] || 0)
        };
      }
      if (!isNaN(n) && n > refNum) {
        const newN = n + numCaras;
        estIdToNumChange[row[eIdx.estanteria_id]] = { oldNum: String(n), newNum: String(newN) };
        row[eIdx.numero_lado] = String(newN);
        row[eIdx.etiqueta] = 'Est. ' + newN;

        // Actualizar llaves de subdivisiones_json (ej: 7-A2 -> 9-A2)
        try {
          const subs = JSON.parse(row[eIdx.subdivisiones_json] || '{}');
          const newSubs = {};
          const oldPrefix = n + '-';
          const newPrefix = newN + '-';
          Object.keys(subs).forEach((k) => {
            const nk = k.startsWith(oldPrefix) ? newPrefix + k.slice(oldPrefix.length) : k;
            newSubs[nk] = subs[k];
          });
          row[eIdx.subdivisiones_json] = JSON.stringify(newSubs);
        } catch (e) {}

        estSheet.getRange(r + 1, 1, 1, row.length).setValues([row]);
      }
    }

    // Actualizar nomenclaturas en Catalogo_Ubicaciones
    const catSheet = ss.getSheetByName(APP_CONFIG.SHEETS.CATALOGO);
    const catData = catSheet.getDataRange().getValues();
    const cIdx = indexMap(catData[0]);
    for (let r = 1; r < catData.length; r++) {
      const row = catData[r];
      const chg = estIdToNumChange[row[cIdx.estanteria_id]];
      if (chg && row[cIdx.nomenclatura]) {
        const nom = String(row[cIdx.nomenclatura]);
        if (nom.startsWith(chg.oldNum + '-')) {
          catSheet.getRange(r + 1, cIdx.nomenclatura + 1).setValue(chg.newNum + '-' + nom.slice(chg.oldNum.length + 1));
        }
      }
    }

    // Actualizar nomenclaturas en Detalle_Facturas
    const detSheet = ss.getSheetByName(APP_CONFIG.SHEETS.DETALLE);
    const detData = detSheet.getDataRange().getValues();
    const dIdx = indexMap(detData[0]);
    for (let r = 1; r < detData.length; r++) {
      const row = detData[r];
      const chg = estIdToNumChange[row[dIdx.estanteria_id]];
      if (chg && row[dIdx.nomenclatura]) {
        const nom = String(row[dIdx.nomenclatura]);
        if (nom.startsWith(chg.oldNum + '-')) {
          detSheet.getRange(r + 1, dIdx.nomenclatura + 1).setValue(chg.newNum + '-' + nom.slice(chg.oldNum.length + 1));
        }
      }
    }

    // Crear 1 o 2 nuevas estanterías cerca de refRack (o en el centro)
    const baseX = refRack ? Math.min(1800, refRack.x + 60) : 900;
    const baseY = refRack ? Math.min(1800, refRack.y + 60) : 900;
    const baseW = refRack ? refRack.width : 180;
    const baseH = refRack ? refRack.height : 60;
    const baseFrente = refRack ? refRack.frente_deg : 0;

    const createdIds = [];
    const r1 = guardarEstanteria({
      piso: piso,
      numero_lado: String(refNum + 1),
      etiqueta: 'Est. ' + (refNum + 1),
      x: baseX,
      y: baseY,
      width: baseW,
      height: baseH,
      frente_deg: baseFrente
    });
    createdIds.push(r1.estanteria_id);

    if (numCaras === 2) {
      const oppFrente = (baseFrente + 180) % 360;
      const offsetX = (baseFrente === 90 || baseFrente === 270) ? baseW + 8 : 0;
      const offsetY = (baseFrente === 0 || baseFrente === 180) ? baseH + 8 : 0;
      const r2 = guardarEstanteria({
        piso: piso,
        numero_lado: String(refNum + 2),
        etiqueta: 'Est. ' + (refNum + 2),
        x: Math.min(1900, baseX + offsetX),
        y: Math.min(1900, baseY + offsetY),
        width: baseW,
        height: baseH,
        frente_deg: oppFrente
      });
      createdIds.push(r2.estanteria_id);
    }

    return { ok: true, createdIds: createdIds, shifted: Object.keys(estIdToNumChange).length };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Actualiza frente_deg (y opcionalmente filas/columnas) de varias estanterías en un solo lote.
 */
function actualizarEstanteriasLote(estanteriaIds, changes) {
  if (!Array.isArray(estanteriaIds) || estanteriaIds.length === 0) return { ok: true, updated: 0 };
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    ensureSheetsSetup();
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(APP_CONFIG.SHEETS.ESTANTERIAS);
    const data = sheet.getDataRange().getValues();
    const idx = indexMap(data[0]);
    const idSet = new Set(estanteriaIds);
    let count = 0;

    for (let r = 1; r < data.length; r++) {
      const row = data[r];
      if (!idSet.has(row[idx.estanteria_id])) continue;

      if (changes.frente_deg !== undefined) {
        const fDeg = Number(changes.frente_deg);
        row[idx.frente_deg] = fDeg;
        row[idx.orientacion] = (fDeg === 90 || fDeg === 270) ? 'V' : 'H';
      }
      if (changes.filas !== undefined) {
        row[idx.filas] = Math.max(1, Math.min(26, Number(changes.filas)));
      }
      if (changes.columnas !== undefined) {
        row[idx.columnas] = Math.max(1, Math.min(100, Number(changes.columnas)));
      }
      sheet.getRange(r + 1, 1, 1, row.length).setValues([row]);
      count++;
    }
    return { ok: true, updated: count };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Actualiza filas (A..Z), columnas (1..100), orientación/frente y subdivisiones JSON de una estantería.
 */
function guardarEstructuraEstanteria(estanteriaId, filas, columnas, orientacion, subdivisionesJson, frenteDeg) {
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
      if (frenteDeg !== undefined && idx.frente_deg !== undefined) {
        sheet.getRange(r + 1, idx.frente_deg + 1).setValue(Number(frenteDeg));
      }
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
    let existingRowNum = -1;
    let existingDesc = '';
    for (let r = 1; r < data.length; r++) {
      if (normalizeCodigo(data[r][idx.codigo]) === codNorm) {
        existingRowNum = r + 1;
        existingDesc = String(data[r][idx.descripcion] || '').trim();
        break;
      }
    }

    const rowValues = [
      codNorm,
      String(item.descripcion || '').trim() || existingDesc,
      String(item.piso || (est ? est.piso : '')).trim(),
      String(item.estanteria_id || '').trim(),
      nivel,
      ubicacion,
      nomenclatura,
      nowIso
    ];

    if (existingRowNum > 0) {
      sheet.getRange(existingRowNum, 1, 1, rowValues.length).setValues([rowValues]);
    } else {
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
 * Importación masiva rápida de catálogo desde CSV/Excel (2 o 6 columnas).
 * Soporta importar solo (codigo, descripcion) para asignar ubicación luego en el editor.
 */
function importarCatalogoLote(rows) {
  if (!Array.isArray(rows) || rows.length === 0) return { ok: true, imported: 0 };
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    ensureSheetsSetup();
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(APP_CONFIG.SHEETS.CATALOGO);
    const data = sheet.getDataRange().getValues();
    const idx = indexMap(data[0]);
    const estanterias = sheetToObjects(APP_CONFIG.SHEETS.ESTANTERIAS);

    const existingRowByCode = {};
    for (let r = 1; r < data.length; r++) {
      const c = normalizeCodigo(data[r][idx.codigo]);
      if (c) existingRowByCode[c] = r;
    }

    const nowIso = new Date().toISOString();
    const toAppend = [];
    let count = 0;

    rows.forEach((r) => {
      const rawCod = String(r.codigo || '').trim();
      if (!rawCod || /^(codigo|código|sku|id)$/i.test(rawCod)) return;
      const codNorm = normalizeCodigo(rawCod);
      const est = r.piso && r.numero_lado
        ? estanterias.find((e) => e.piso === r.piso && String(e.numero_lado).trim().toUpperCase() === String(r.numero_lado).trim().toUpperCase())
        : null;
      const nivel = String(r.nivel || '').trim().toUpperCase();
      const ubic = String(r.ubicacion || '').trim();
      const nom = (r.numero_lado && nivel && ubic)
        ? `${String(r.numero_lado).trim()}-${nivel}${ubic}`.toUpperCase()
        : (r.nomenclatura ? String(r.nomenclatura).trim().toUpperCase() : '');

      const exIdx = existingRowByCode[codNorm];
      if (exIdx !== undefined) {
        const cur = data[exIdx];
        if (r.descripcion) cur[idx.descripcion] = String(r.descripcion).trim();
        if (r.piso) cur[idx.piso] = String(r.piso).trim();
        if (est) cur[idx.estanteria_id] = est.estanteria_id;
        if (nivel) cur[idx.nivel] = nivel;
        if (ubic) cur[idx.ubicacion] = ubic;
        if (nom) cur[idx.nomenclatura] = nom;
        cur[idx.actualizado_en] = nowIso;
        data[exIdx] = cur;
      } else {
        const newRow = [
          codNorm,
          String(r.descripcion || '').trim(),
          String(r.piso || (est ? est.piso : '')).trim(),
          est ? est.estanteria_id : '',
          nivel,
          ubic,
          nom,
          nowIso
        ];
        toAppend.push(newRow);
        existingRowByCode[codNorm] = -1; // evitar duplicado en mismo lote
      }
      count++;
    });

    if (data.length > 1) {
      sheet.getRange(2, 1, data.length - 1, data[0].length).setValues(data.slice(1));
    }
    if (toAppend.length > 0) {
      sheet.getRange(sheet.getLastRow() + 1, 1, toAppend.length, toAppend[0].length).setValues(toAppend);
    }

    return { ok: true, imported: count };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Aplica una división estándar (ej: 2 niveles A-B × 5 columnas) a todas las estanterías
 * (o solo a un piso si se especifica).
 */
function dividirTodasEstanterias(filas, columnas, soloPiso) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    ensureSheetsSetup();
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(APP_CONFIG.SHEETS.ESTANTERIAS);
    const data = sheet.getDataRange().getValues();
    if (data.length < 2) return { ok: true, updated: 0 };
    const idx = indexMap(data[0]);
    const fVal = Math.max(1, Math.min(26, Number(filas || 2)));
    const cVal = Math.max(1, Math.min(100, Number(columnas || 5)));
    let count = 0;

    for (let r = 1; r < data.length; r++) {
      if (soloPiso && data[r][idx.piso] !== soloPiso) continue;
      data[r][idx.filas] = fVal;
      data[r][idx.columnas] = cVal;
      count++;
    }
    sheet.getRange(2, 1, data.length - 1, data[0].length).setValues(data.slice(1));
    return { ok: true, updated: count };
  } finally {
    lock.releaseLock();
  }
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

/**
 * Carga los 10 ítems extraídos de las facturas piloto y los asigna aleatoriamente
 * entre los pisos Sótano (SOTANO), Piso 3 (PISO_3), Piso 4 (PISO_4) y Piso 5 (PISO_5).
 */
function cargarPilotoFacturasDemo() {
  ensureSheetsSetup();

  // Asegurar que las estanterías existentes que aún estén en 1x1 pasen a 2 niveles (A-B) x 5 columnas
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const estSheet = ss.getSheetByName(APP_CONFIG.SHEETS.ESTANTERIAS);
  if (estSheet && estSheet.getLastRow() > 1) {
    const eData = estSheet.getDataRange().getValues();
    const eIdx = indexMap(eData[0]);
    let changedEst = false;
    for (let r = 1; r < eData.length; r++) {
      if (Number(eData[r][eIdx.filas] || 1) === 1 && Number(eData[r][eIdx.columnas] || 1) === 1) {
        eData[r][eIdx.filas] = 2;
        eData[r][eIdx.columnas] = 5;
        changedEst = true;
      }
    }
    if (changedEst) {
      estSheet.getRange(2, 1, eData.length - 1, eData[0].length).setValues(eData.slice(1));
    }
  }

  const estanterias = sheetToObjects(APP_CONFIG.SHEETS.ESTANTERIAS);
  const pisosObjetivo = ['SOTANO', 'PISO_3', 'PISO_4', 'PISO_5'];

  // Mezclar aleatoriamente el orden base de los 4 pisos de bodega
  const pisosShuffled = pisosObjetivo.slice().sort(() => Math.random() - 0.5);

  const porPiso = {};
  pisosObjetivo.forEach((p) => { porPiso[p] = []; });
  estanterias.forEach((e) => {
    if (porPiso[e.piso]) porPiso[e.piso].push(e);
  });

  // Ordenados por factura para que una misma factura reparta ítems en distintos pisos
  const itemsPiloto = [
    // FECL168656 (4 ítems de bodega -> caerán en los 4 pisos distintos)
    { codigo: '02220394', descripcion: 'BOMBILLO LED 7W GU10 4000K (6W) TECNO LITE' },
    { codigo: '02760094', descripcion: 'RIEL 1 METRO BLANCO FINO DRITE CIGLA' },
    { codigo: '02790004', descripcion: 'SOCKET GU10 DE ALTA ESPECIFICACION' },
    { codigo: '02850027', descripcion: 'SPOT RIEL GU10 BLANCO SORAL CON BOMBILLO REF LSL30300WH CIGLA-DRITE' },
    // FECL164695 y FECL164664 (3 ítems -> caerán en 3 pisos distintos)
    { codigo: '02760218', descripcion: 'RIEL 1 METRO NEGRO FINO 3 VIAS REF YS-100/N TECNO LITE' },
    { codigo: '02760119', descripcion: 'RIEL 2 METROS NEGRO FINO 3 VIAS REF YS-200/N TECNO LITE' },
    { codigo: '02850028', descripcion: 'SPOT RIEL GU10 NEGRO SORAL CON BOMBILLO REF LSL30300NE CIGLA-DRITE' },
    // FECL167586 y FECL167588 (2 ítems)
    { codigo: '02060628', descripcion: 'BALA LED 12W PANEL REDONDO 6500K TECNO LITE' },
    { codigo: '02910118', descripcion: 'TUBO LED 18W T8 120 CTMS 6500K VIDRIO OPALIZADO TECNO LITE' },
    // FECL168459 (1 ítem)
    { codigo: '02910106', descripcion: 'TUBO LED 18W T8 120 CTMS 6500K VIDRIO OPALIZADO MERCURY' }
  ];

  // Si solo algunos de los 4 pisos tienen estanterías dibujadas, priorizar los pisos que ya tienen estanterías
  // salvo que ninguno tenga, en cuyo caso reparte entre los 4 pisos objetivo.
  const pisosConEst = pisosShuffled.filter((p) => porPiso[p].length > 0);
  const pisosParaAsignar = pisosConEst.length >= 2 ? pisosConEst : pisosShuffled;

  const asignados = [];
  itemsPiloto.forEach((it, idx) => {
    const piso = pisosParaAsignar[idx % pisosParaAsignar.length];
    const pool = porPiso[piso] || [];
    const est = pool.length > 0 ? pool[Math.floor(Math.random() * pool.length)] : null;

    const maxFilas = est ? Math.max(1, Number(est.filas || 2)) : 2;
    const maxCols = est ? Math.max(1, Number(est.columnas || 5)) : 5;
    const letra = String.fromCharCode(65 + Math.floor(Math.random() * maxFilas));
    const col = String(1 + Math.floor(Math.random() * maxCols));
    const numLado = est ? String(est.numero_lado || '1').trim() : String(1 + Math.floor(Math.random() * 4));
    const nom = `${numLado}-${letra}${col}`.toUpperCase();

    guardarProductoCatalogo({
      codigo: it.codigo,
      descripcion: it.descripcion,
      piso: piso,
      estanteria_id: est ? est.estanteria_id : '',
      nivel: letra,
      ubicacion: col,
      nomenclatura: nom
    });

    asignados.push({
      codigo: it.codigo,
      descripcion: it.descripcion,
      piso: piso,
      estanteria_id: est ? est.estanteria_id : '',
      nomenclatura: nom
    });
  });

  PropertiesService.getScriptProperties().setProperty('SEED_PILOTO_S1_345_V1', 'DONE');
  return { ok: true, assigned: asignados.length, detalle: asignados };
}

/**
 * Ejecuta el sembrado piloto una única vez automáticamente si aún no se ha ejecutado.
 */
function ensurePilotoSeedOnce() {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('SEED_PILOTO_S1_345_V1') === 'DONE') {
    return false;
  }
  cargarPilotoFacturasDemo();
  return true;
}
