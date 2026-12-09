/**
 * Configuración global y esquema de hojas para Mundo LED - Control de Inventario y Picking.
 */

const APP_CONFIG = {
  APP_NAME: 'Mundo LED - Picking & Inventario',
  CREDITS: 'hecho con ♥ por cesar Gutierrez',
  DRIVE_FOLDER_NAME: 'MundoLED_Planos',
  MAP_SIZE: 2000,
  SHEETS: {
    FACTURAS: 'Facturas',
    DETALLE: 'Detalle_Facturas',
    CATALOGO: 'Catalogo_Ubicaciones',
    PLANOS: 'Planos_Pisos',
    ESTANTERIAS: 'Estanterias_Mapa',
    IGNORADOS: 'Codigos_Ignorados',
    EVENTOS: 'Eventos_Log'
  },
  PISOS: [
    { id: 'SOTANO', nombre: 'Sótano (Almacén)', color: '#89609E', orden: 0 },
    { id: 'PISO_1', nombre: 'Piso 1 (Sala de Ventas)', color: '#00B8D9', orden: 1 },
    { id: 'PISO_2', nombre: 'Piso 2 (Exhibición)', color: '#CD5A91', orden: 2 },
    { id: 'PISO_3', nombre: 'Piso 3 (Bodega)', color: '#0079BF', orden: 3 },
    { id: 'PISO_4', nombre: 'Piso 4 (Bodega)', color: '#519839', orden: 4 },
    { id: 'PISO_5', nombre: 'Piso 5 (Bodega)', color: '#D29034', orden: 5 }
  ],
  ESTADOS_FACTURA: {
    ENVIADO: 'ENVIADO',
    EN_PROCESO: 'EN_PROCESO',
    RECIBIDO_PICKING: 'RECIBIDO_PICKING',
    ENTREGADO_CLIENTE: 'ENTREGADO_CLIENTE',
    REABIERTO: 'REABIERTO'
  },
  ESTADOS_ITEM: {
    PENDIENTE: 'PENDIENTE',
    EN_PROCESO: 'EN_PROCESO',
    RECOLECTADO: 'RECOLECTADO',
    NOVEDAD_PISO: 'NOVEDAD_PISO',
    RECIBIDO_PICKING: 'RECIBIDO_PICKING',
    ENTREGADO_CLIENTE: 'ENTREGADO_CLIENTE',
    REABIERTO: 'REABIERTO',
    SIN_UBICACION: 'SIN_UBICACION'
  },
  DEFAULT_IGNORADOS: [
    { codigo: '00000001', descripcion: 'IMPTO BOLSA', motivo: 'Impuesto / No bodega' },
    { codigo: '00000005', descripcion: 'BOLSA PLASTICA', motivo: 'Empaque / No bodega' }
  ]
};

/**
 * Garantiza que todas las hojas y encabezados existan en el Google Sheet activo.
 * Es idempotente: no borra datos existentes.
 */
function ensureSheetsSetup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const schema = {
    [APP_CONFIG.SHEETS.FACTURAS]: [
      'factura_id', 'numero_factura', 'fecha_factura', 'cliente', 'vendedor',
      'estado', 'total_items', 'items_listos', 'items_recibidos', 'tiene_error',
      'errores_count', 'ts_enviado', 'ts_en_proceso', 'ts_listo_despacho',
      'ts_recibido_picking', 'observaciones'
    ],
    [APP_CONFIG.SHEETS.DETALLE]: [
      'detalle_id', 'factura_id', 'numero_factura', 'linea', 'codigo',
      'descripcion', 'unidad', 'cantidad', 'piso', 'estanteria_id',
      'nomenclatura', 'estado', 'ts_asignado', 'ts_en_proceso',
      'ts_listo_despacho', 'ts_recibido_picking', 'ts_reabierto',
      'nota_error', 'errores_count'
    ],
    [APP_CONFIG.SHEETS.CATALOGO]: [
      'codigo', 'descripcion', 'piso', 'estanteria_id', 'nivel',
      'ubicacion', 'nomenclatura', 'actualizado_en'
    ],
    [APP_CONFIG.SHEETS.PLANOS]: [
      'piso', 'nombre_piso', 'drive_file_id', 'puerta_x', 'puerta_y', 'actualizado_en'
    ],
    [APP_CONFIG.SHEETS.ESTANTERIAS]: [
      'estanteria_id', 'piso', 'numero_lado', 'etiqueta', 'x', 'y', 'width', 'height',
      'filas', 'columnas', 'orientacion', 'subdivisiones_json', 'frente_deg'
    ],
    [APP_CONFIG.SHEETS.IGNORADOS]: [
      'codigo', 'descripcion', 'motivo'
    ],
    [APP_CONFIG.SHEETS.EVENTOS]: [
      'evento_id', 'ts', 'factura_id', 'numero_factura', 'detalle_id',
      'codigo', 'piso', 'tipo_evento', 'detalle'
    ]
  };

  Object.keys(schema).forEach((sheetName) => {
    let sheet = ss.getSheetByName(sheetName);
    if (!sheet) {
      sheet = ss.insertSheet(sheetName);
    }
    if (sheet.getLastRow() === 0) {
      const headers = schema[sheetName];
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold').setBackground('#0079BF').setFontColor('#FFFFFF');
      sheet.setFrozenRows(1);
    } else {
      // Asegurar columnas nuevas si la hoja ya existía
      const expected = schema[sheetName];
      const existing = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
      expected.forEach((colName) => {
        if (!existing.includes(colName)) {
          const nextCol = sheet.getLastColumn() + 1;
          sheet.getRange(1, nextCol).setValue(colName).setFontWeight('bold').setBackground('#0079BF').setFontColor('#FFFFFF');
          existing.push(colName);
        }
      });
    }
  });

  // Inicializar pisos faltantes en Planos_Pisos
  const planosSheet = ss.getSheetByName(APP_CONFIG.SHEETS.PLANOS);
  const now = new Date().toISOString();
  const existingPlanos = planosSheet.getLastRow() > 1
    ? planosSheet.getRange(2, 1, planosSheet.getLastRow() - 1, 1).getValues().map((r) => r[0])
    : [];
  const missingPlanos = APP_CONFIG.PISOS
    .filter((p) => !existingPlanos.includes(p.id))
    .map((p) => [p.id, p.nombre, '', 1000, 1900, now]);
  if (missingPlanos.length > 0) {
    planosSheet.getRange(planosSheet.getLastRow() + 1, 1, missingPlanos.length, 6).setValues(missingPlanos);
  }

  // Inicializar códigos ignorados por defecto si está vacía
  const ignSheet = ss.getSheetByName(APP_CONFIG.SHEETS.IGNORADOS);
  if (ignSheet.getLastRow() === 1 && APP_CONFIG.DEFAULT_IGNORADOS.length > 0) {
    const rows = APP_CONFIG.DEFAULT_IGNORADOS.map((i) => [i.codigo, i.descripcion, i.motivo]);
    ignSheet.getRange(2, 1, rows.length, 3).setValues(rows);
  }

  return true;
}

/**
 * Convierte una hoja en arreglo de objetos usando la fila 1 como claves.
 */
function sheetToObjects(sheetName) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet || sheet.getLastRow() < 2) return [];
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const result = [];
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    if (row.every((cell) => cell === '' || cell === null)) continue;
    const obj = { _row: i + 1 };
    for (let c = 0; c < headers.length; c++) {
      let val = row[c];
      if (val instanceof Date) {
        val = val.toISOString();
      } else if (headers[c] === 'codigo' && val !== '' && val !== null) {
        const s = String(val).trim();
        val = /^\d+$/.test(s) && s.length < 8 ? s.padStart(8, '0') : s;
      }
      obj[headers[c]] = val;
    }
    result.push(obj);
  }
  return result;
}

/**
 * Registra un evento en la hoja Eventos_Log para trazabilidad y KPIs.
 */
function logEvento(facturaId, numeroFactura, detalleId, codigo, piso, tipoEvento, detalle) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(APP_CONFIG.SHEETS.EVENTOS);
  if (!sheet) return;
  const eventoId = Utilities.getUuid();
  const ts = new Date().toISOString();
  sheet.appendRow([
    eventoId, ts, facturaId || '', numeroFactura || '',
    detalleId || '', codigo || '', piso || '', tipoEvento || '', detalle || ''
  ]);
}
