/**
 * Servicio de gestión de Facturas y flujo de Picking por pisos y Zona de Picking (Piso 1).
 */

/**
 * Crea una factura nueva a partir de los datos extraídos del PDF Orión PLUS.
 * Omite códigos marcados en Codigos_Ignorados y cruza cada ítem con Catalogo_Ubicaciones.
 */
function crearFacturaDesdePDF(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    ensureSheetsSetup();
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const numFactura = String(payload.numeroFactura || '').trim().toUpperCase();
    if (!numFactura) {
      throw new Error('El número de factura es obligatorio.');
    }

    // Verificar duplicado activo
    const existentes = sheetToObjects(APP_CONFIG.SHEETS.FACTURAS);
    const yaExiste = existentes.find((f) => String(f.numero_factura).trim().toUpperCase() === numFactura);
    if (yaExiste) {
      throw new Error('La factura ' + numFactura + ' ya fue cargada previamente.');
    }

    const ignorados = sheetToObjects(APP_CONFIG.SHEETS.IGNORADOS);
    const setIgnorados = new Set(ignorados.map((i) => normalizeCodigo(i.codigo)));

    const catalogo = sheetToObjects(APP_CONFIG.SHEETS.CATALOGO);
    const mapCatalogo = {};
    catalogo.forEach((c) => {
      mapCatalogo[normalizeCodigo(c.codigo)] = c;
    });

    const itemsEntrada = Array.isArray(payload.items) ? payload.items : [];
    const itemsFiltrados = [];
    const itemsOmitidos = [];

    itemsEntrada.forEach((it) => {
      const codNorm = normalizeCodigo(it.codigo);
      if (setIgnorados.has(codNorm)) {
        itemsOmitidos.push(it);
      } else {
        itemsFiltrados.push(it);
      }
    });

    if (itemsFiltrados.length === 0) {
      throw new Error('La factura no tiene ítems de bodega (todos fueron omitidos o no se detectaron líneas).');
    }

    const facturaId = Utilities.getUuid();
    const nowIso = new Date().toISOString();

    const detallesRows = [];
    itemsFiltrados.forEach((it, idx) => {
      const codNorm = normalizeCodigo(it.codigo);
      const cat = mapCatalogo[codNorm];
      const tieneUbicacion = Boolean(cat && cat.piso);
      const detalleId = Utilities.getUuid();

      detallesRows.push([
        detalleId,
        facturaId,
        numFactura,
        it.linea || (idx + 1),
        codNorm,
        String(it.descripcion || (cat ? cat.descripcion : '')).trim(),
        String(it.unidad || 'UND').trim(),
        Number(it.cantidad || 1),
        tieneUbicacion ? cat.piso : '',
        tieneUbicacion ? (cat.estanteria_id || '') : '',
        tieneUbicacion ? (cat.nomenclatura || '') : '',
        tieneUbicacion ? APP_CONFIG.ESTADOS_ITEM.PENDIENTE : APP_CONFIG.ESTADOS_ITEM.SIN_UBICACION,
        nowIso,
        '',
        '',
        '',
        '',
        '',
        0
      ]);
    });

    const factSheet = ss.getSheetByName(APP_CONFIG.SHEETS.FACTURAS);
    const detSheet = ss.getSheetByName(APP_CONFIG.SHEETS.DETALLE);

    factSheet.appendRow([
      facturaId,
      numFactura,
      String(payload.fechaFactura || nowIso.slice(0, 10)),
      String(payload.cliente || 'CLIENTE GENERAL').trim(),
      String(payload.vendedor || '').trim(),
      APP_CONFIG.ESTADOS_FACTURA.ENVIADO,
      detallesRows.length,
      0,
      0,
      false,
      0,
      nowIso,
      '',
      '',
      '',
      String(payload.observaciones || '').trim()
    ]);

    detSheet.getRange(detSheet.getLastRow() + 1, 1, detallesRows.length, detallesRows[0].length).setValues(detallesRows);

    logEvento(facturaId, numFactura, '', '', '', 'FACTURA_ENVIADA',
      'Cargada con ' + detallesRows.length + ' ítems (' + itemsOmitidos.length + ' omitidos)');

    return {
      ok: true,
      facturaId: facturaId,
      numeroFactura: numFactura,
      totalItems: detallesRows.length,
      omitidos: itemsOmitidos.length,
      sinUbicacion: detallesRows.filter((r) => r[11] === APP_CONFIG.ESTADOS_ITEM.SIN_UBICACION).length
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Actualiza el estado de uno o varios ítems (ideal para rutas individuales o agrupadas).
 * updates: [{ detalleId, nuevoEstado, notaError? }]
 */
function actualizarEstadoItems(updates) {
  if (!Array.isArray(updates) || updates.length === 0) {
    return { ok: true, updated: 0 };
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const detSheet = ss.getSheetByName(APP_CONFIG.SHEETS.DETALLE);
    const detData = detSheet.getDataRange().getValues();
    const headers = detData[0];
    const colIdx = indexMap(headers);

    const updateById = {};
    updates.forEach((u) => {
      updateById[u.detalleId] = u;
    });

    const nowIso = new Date().toISOString();
    const touchedFacturas = new Set();
    let count = 0;

    for (let r = 1; r < detData.length; r++) {
      const row = detData[r];
      const detId = row[colIdx.detalle_id];
      const upd = updateById[detId];
      if (!upd) continue;

      const nuevoEstado = upd.nuevoEstado;
      const prevEstado = row[colIdx.estado];
      row[colIdx.estado] = nuevoEstado;

      if (nuevoEstado === APP_CONFIG.ESTADOS_ITEM.EN_PROCESO && !row[colIdx.ts_en_proceso]) {
        row[colIdx.ts_en_proceso] = nowIso;
      } else if (nuevoEstado === APP_CONFIG.ESTADOS_ITEM.RECOLECTADO) {
        if (!row[colIdx.ts_en_proceso]) row[colIdx.ts_en_proceso] = nowIso;
        if (prevEstado === APP_CONFIG.ESTADOS_ITEM.REABIERTO || prevEstado === APP_CONFIG.ESTADOS_ITEM.NOVEDAD_PISO) {
          row[colIdx.nota_error] = '';
        }
      } else if (nuevoEstado === APP_CONFIG.ESTADOS_ITEM.NOVEDAD_PISO) {
        if (!row[colIdx.ts_en_proceso]) row[colIdx.ts_en_proceso] = nowIso;
        row[colIdx.ts_listo_despacho] = nowIso;
        row[colIdx.nota_error] = String(upd.notaError || 'Novedad reportada en piso').trim();
        row[colIdx.errores_count] = Number(row[colIdx.errores_count] || 0) + 1;
      } else if (nuevoEstado === APP_CONFIG.ESTADOS_ITEM.RECIBIDO_PICKING || nuevoEstado === 'LISTO_DESPACHO') {
        row[colIdx.estado] = APP_CONFIG.ESTADOS_ITEM.RECIBIDO_PICKING;
        if (!row[colIdx.ts_en_proceso]) row[colIdx.ts_en_proceso] = nowIso;
        row[colIdx.ts_listo_despacho] = nowIso;
        if (prevEstado === APP_CONFIG.ESTADOS_ITEM.REABIERTO) {
          row[colIdx.nota_error] = '';
        }
      } else if (nuevoEstado === APP_CONFIG.ESTADOS_ITEM.ENTREGADO_CLIENTE) {
        if (!row[colIdx.ts_listo_despacho]) row[colIdx.ts_listo_despacho] = nowIso;
        row[colIdx.ts_recibido_picking] = nowIso;
      } else if (nuevoEstado === APP_CONFIG.ESTADOS_ITEM.REABIERTO) {
        row[colIdx.ts_reabierto] = nowIso;
        row[colIdx.nota_error] = String(upd.notaError || 'Devuelto desde Picking').trim();
        row[colIdx.errores_count] = Number(row[colIdx.errores_count] || 0) + 1;
      }

      detSheet.getRange(r + 1, 1, 1, row.length).setValues([row]);
      touchedFacturas.add(row[colIdx.factura_id]);
      count++;

      logEvento(
        row[colIdx.factura_id],
        row[colIdx.numero_factura],
        detId,
        row[colIdx.codigo],
        row[colIdx.piso],
        'ITEM_' + nuevoEstado,
        upd.notaError || ''
      );
    }

    // Recalcular estado de las facturas afectadas
    touchedFacturas.forEach((fId) => recalcularEstadoFactura(fId, nowIso));

    return { ok: true, updated: count };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Reabre un ítem específico desde Picking (Piso 1) con una nota explicativa (ej: 3000K vs 6500K).
 */
function reabrirItemPicking(detalleId, motivo) {
  return actualizarEstadoItems([{
    detalleId: detalleId,
    nuevoEstado: APP_CONFIG.ESTADOS_ITEM.REABIERTO,
    notaError: motivo || 'Novedad reportada en Picking'
  }]);
}

/**
 * Marca todos los ítems de una factura como ENTREGADO_CLIENTE (Pedido revisado y entregado en Picking).
 */
function marcarPedidoCompletoPicking(facturaId) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const detalles = sheetToObjects(APP_CONFIG.SHEETS.DETALLE)
      .filter((d) => d.factura_id === facturaId && d.estado !== APP_CONFIG.ESTADOS_ITEM.ENTREGADO_CLIENTE);
    const updates = detalles.map((d) => ({
      detalleId: d.detalle_id,
      nuevoEstado: APP_CONFIG.ESTADOS_ITEM.ENTREGADO_CLIENTE
    }));
    if (updates.length > 0) {
      actualizarEstadoItems(updates);
    }
    return { ok: true, recibidos: updates.length };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Recalcula el estado global de una factura en base a sus ítems.
 */
function recalcularEstadoFactura(facturaId, nowIso) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const factSheet = ss.getSheetByName(APP_CONFIG.SHEETS.FACTURAS);
  const factData = factSheet.getDataRange().getValues();
  const fIdx = indexMap(factData[0]);

  const detalles = sheetToObjects(APP_CONFIG.SHEETS.DETALLE)
    .filter((d) => d.factura_id === facturaId);

  if (detalles.length === 0) return;

  const total = detalles.length;
  const enPickingOAvanzados = detalles.filter((d) =>
    d.estado === APP_CONFIG.ESTADOS_ITEM.RECIBIDO_PICKING ||
    d.estado === 'LISTO_DESPACHO' ||
    d.estado === APP_CONFIG.ESTADOS_ITEM.NOVEDAD_PISO ||
    d.estado === APP_CONFIG.ESTADOS_ITEM.ENTREGADO_CLIENTE
  ).length;
  const entregados = detalles.filter((d) => d.estado === APP_CONFIG.ESTADOS_ITEM.ENTREGADO_CLIENTE).length;
  const hayReabiertos = detalles.some((d) => d.estado === APP_CONFIG.ESTADOS_ITEM.REABIERTO);
  const hayEnProceso = detalles.some((d) =>
    d.estado === APP_CONFIG.ESTADOS_ITEM.EN_PROCESO ||
    d.estado === APP_CONFIG.ESTADOS_ITEM.RECOLECTADO
  );
  const hayNovedadActiva = detalles.some((d) => d.estado === APP_CONFIG.ESTADOS_ITEM.NOVEDAD_PISO);
  const totalErrores = detalles.reduce((acc, d) => acc + Number(d.errores_count || 0), 0);

  let nuevoEstado = APP_CONFIG.ESTADOS_FACTURA.ENVIADO;
  if (hayReabiertos) {
    nuevoEstado = APP_CONFIG.ESTADOS_FACTURA.REABIERTO;
  } else if (entregados === total) {
    nuevoEstado = APP_CONFIG.ESTADOS_FACTURA.ENTREGADO_CLIENTE;
  } else if (enPickingOAvanzados === total) {
    nuevoEstado = APP_CONFIG.ESTADOS_FACTURA.RECIBIDO_PICKING;
  } else if (hayEnProceso || enPickingOAvanzados > 0 || entregados > 0 || hayNovedadActiva) {
    nuevoEstado = APP_CONFIG.ESTADOS_FACTURA.EN_PROCESO;
  }

  for (let r = 1; r < factData.length; r++) {
    const row = factData[r];
    if (row[fIdx.factura_id] !== facturaId) continue;

    row[fIdx.estado] = nuevoEstado;
    row[fIdx.total_items] = total;
    row[fIdx.items_listos] = enPickingOAvanzados;
    row[fIdx.items_recibidos] = entregados;
    row[fIdx.tiene_error] = totalErrores > 0;
    row[fIdx.errores_count] = totalErrores;

    if (nuevoEstado === APP_CONFIG.ESTADOS_FACTURA.EN_PROCESO && !row[fIdx.ts_en_proceso]) {
      row[fIdx.ts_en_proceso] = nowIso;
    }
    if (nuevoEstado === APP_CONFIG.ESTADOS_FACTURA.RECIBIDO_PICKING && !row[fIdx.ts_listo_despacho]) {
      if (!row[fIdx.ts_en_proceso]) row[fIdx.ts_en_proceso] = nowIso;
      row[fIdx.ts_listo_despacho] = nowIso;
    }
    if (nuevoEstado === APP_CONFIG.ESTADOS_FACTURA.ENTREGADO_CLIENTE && !row[fIdx.ts_recibido_picking]) {
      if (!row[fIdx.ts_listo_despacho]) row[fIdx.ts_listo_despacho] = nowIso;
      row[fIdx.ts_recibido_picking] = nowIso;
      logEvento(facturaId, row[fIdx.numero_factura], '', '', '', 'FACTURA_ENTREGADA', 'Revisada en Picking y entregada al cliente');
    }

    factSheet.getRange(r + 1, 1, 1, row.length).setValues([row]);
    break;
  }
}

function normalizeCodigo(codigo) {
  const clean = String(codigo || '').trim().replace(/\s+/g, '');
  if (/^\d+$/.test(clean) && clean.length < 8) {
    return clean.padStart(8, '0');
  }
  return clean.toUpperCase();
}

function indexMap(headers) {
  const m = {};
  headers.forEach((h, i) => {
    m[h] = i;
  });
  return m;
}
