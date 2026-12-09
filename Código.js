/**
 * Punto de entrada principal para la Web App de Mundo LED y menú en Google Sheets.
 */

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('⚡ Mundo LED')
    .addItem('Inicializar / Verificar Hojas', 'ensureSheetsSetup')
    .addItem('Dividir TODAS las estanterías (2 Niveles A-B × 5 Cols)', 'dividirTodas2x5Menu')
    .addItem('Cargar y ubicar 10 Ítems Piloto aleatoriamente', 'cargarPilotoMenu')
    .addToUi();
}

function cargarPilotoMenu() {
  const res = cargarPilotoFacturasDemo();
  SpreadsheetApp.getUi().alert('Listo: se ubicaron ' + res.assigned + ' ítems piloto aleatoriamente en tus estanterías.');
}

function dividirTodas2x5Menu() {
  const res = dividirTodasEstanterias(2, 5, null);
  SpreadsheetApp.getUi().alert('Listo: se actualizaron ' + res.updated + ' estanterías a 2 niveles (A, B) × 5 columnas.');
}

function doGet(e) {
  ensureSheetsSetup();
  ensurePilotoSeedOnce();
  if (e && e.parameter && e.parameter.action === 'catalog_json') {
    const cat = sheetToObjects(APP_CONFIG.SHEETS.CATALOGO);
    const ests = sheetToObjects(APP_CONFIG.SHEETS.ESTANTERIAS);
    return ContentService
      .createTextOutput(JSON.stringify({ ok: true, totalEstanterias: ests.length, catalogo: cat }))
      .setMimeType(ContentService.MimeType.JSON);
  }
  const template = HtmlService.createTemplateFromFile('Index');
  template.initialPiso = (e && e.parameter && e.parameter.piso) ? String(e.parameter.piso) : '';
  template.initialRol = (e && e.parameter && e.parameter.rol) ? String(e.parameter.rol) : '';
  return template
    .evaluate()
    .setTitle(APP_CONFIG.APP_NAME)
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no');
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/**
 * Carga todo el estado inicial necesario para renderizar el tablero, mapas y catálogo.
 */
function getInitialState() {
  ensureSheetsSetup();
  ensurePilotoSeedOnce();
  const facturas = sheetToObjects(APP_CONFIG.SHEETS.FACTURAS);
  const detalles = sheetToObjects(APP_CONFIG.SHEETS.DETALLE);
  const catalogo = sheetToObjects(APP_CONFIG.SHEETS.CATALOGO);
  const planos = sheetToObjects(APP_CONFIG.SHEETS.PLANOS);
  const estanterias = sheetToObjects(APP_CONFIG.SHEETS.ESTANTERIAS);
  const ignorados = sheetToObjects(APP_CONFIG.SHEETS.IGNORADOS);

  // Ordenar facturas más recientes primero
  facturas.sort((a, b) => String(b.ts_enviado || '').localeCompare(String(a.ts_enviado || '')));

  return {
    ok: true,
    serverTime: new Date().toISOString(),
    config: {
      appName: APP_CONFIG.APP_NAME,
      credits: APP_CONFIG.CREDITS,
      mapSize: APP_CONFIG.MAP_SIZE,
      pisos: APP_CONFIG.PISOS,
      estadosFactura: APP_CONFIG.ESTADOS_FACTURA,
      estadosItem: APP_CONFIG.ESTADOS_ITEM
    },
    facturas: facturas,
    detalles: detalles,
    catalogo: catalogo,
    planos: planos,
    estanterias: estanterias,
    ignorados: ignorados
  };
}

/**
 * Endpoint ligero para polling en tiempo real desde celulares y PC.
 */
function pollSyncState() {
  return {
    ok: true,
    serverTime: new Date().toISOString(),
    facturas: sheetToObjects(APP_CONFIG.SHEETS.FACTURAS)
      .sort((a, b) => String(b.ts_enviado || '').localeCompare(String(a.ts_enviado || ''))),
    detalles: sheetToObjects(APP_CONFIG.SHEETS.DETALLE),
    catalogo: sheetToObjects(APP_CONFIG.SHEETS.CATALOGO),
    planos: sheetToObjects(APP_CONFIG.SHEETS.PLANOS),
    estanterias: sheetToObjects(APP_CONFIG.SHEETS.ESTANTERIAS),
    ignorados: sheetToObjects(APP_CONFIG.SHEETS.IGNORADOS)
  };
}
