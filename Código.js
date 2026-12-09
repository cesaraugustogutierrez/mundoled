/**
 * Punto de entrada principal para la Web App de Mundo LED y menú en Google Sheets.
 */

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('⚡ Mundo LED')
    .addItem('Inicializar / Verificar Hojas', 'ensureSheetsSetup')
    .addToUi();
}

function doGet(e) {
  ensureSheetsSetup();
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
