/**
 * Servicio de cálculo de KPIs para el Dashboard de Jefe de Almacén y Gerencia.
 */

function obtenerKPIs(fechaInicioStr, fechaFinStr) {
  ensureSheetsSetup();
  const facturas = sheetToObjects(APP_CONFIG.SHEETS.FACTURAS);
  const detalles = sheetToObjects(APP_CONFIG.SHEETS.DETALLE);

  const hoy = Utilities.formatDate(new Date(), 'America/Bogota', 'yyyy-MM-dd');
  const fInicio = fechaInicioStr || hoy;
  const fFin = fechaFinStr || hoy;

  const facturasRango = facturas.filter((f) => {
    const fechaTs = String(f.ts_enviado || '').slice(0, 10);
    return fechaTs >= fInicio && fechaTs <= fFin;
  });

  const idsRango = new Set(facturasRango.map((f) => f.factura_id));
  const detallesRango = detalles.filter((d) => idsRango.has(d.factura_id));

  const totalIngresadas = facturasRango.length;
  const completadas = facturasRango.filter((f) =>
    f.estado === APP_CONFIG.ESTADOS_FACTURA.ENTREGADO_CLIENTE
  );
  const completadasSinError = completadas.filter((f) => !f.tiene_error && Number(f.errores_count || 0) === 0).length;
  const conErrores = facturasRango.filter((f) => f.tiene_error || Number(f.errores_count || 0) > 0).length;
  const totalErrores = facturasRango.reduce((acc, f) => acc + Number(f.errores_count || 0), 0);

  // Tiempo promedio de recogida por factura (ts_enviado -> ts_recibido_picking) en minutos
  const tiemposFacturaMin = [];
  completadas.forEach((f) => {
    if (f.ts_enviado && f.ts_recibido_picking) {
      const diff = (new Date(f.ts_recibido_picking) - new Date(f.ts_enviado)) / 60000;
      if (diff >= 0 && diff < 1440) tiemposFacturaMin.push(diff);
    }
  });

  // Tiempo promedio por ítem (ts_asignado -> ts_listo_despacho) y tiempo de patinador (ts_listo_despacho -> ts_recibido_picking)
  const tiemposItemMin = [];
  const tiemposPatinadorMin = [];
  const porPiso = {};
  APP_CONFIG.PISOS.forEach((p) => {
    porPiso[p.id] = { piso: p.id, nombre: p.nombre, color: p.color, total: 0, listos: 0, errores: 0, tiemposMin: [] };
  });

  const erroresPorMotivo = {};
  const erroresPorProducto = {};

  detallesRango.forEach((d) => {
    if (d.ts_asignado && d.ts_listo_despacho) {
      const diffItem = (new Date(d.ts_listo_despacho) - new Date(d.ts_asignado)) / 60000;
      if (diffItem >= 0 && diffItem < 1440) {
        tiemposItemMin.push(diffItem);
        if (porPiso[d.piso]) porPiso[d.piso].tiemposMin.push(diffItem);
      }
    }
    if (d.ts_listo_despacho && d.ts_recibido_picking) {
      const diffPat = (new Date(d.ts_recibido_picking) - new Date(d.ts_listo_despacho)) / 60000;
      if (diffPat >= 0 && diffPat < 1440) tiemposPatinadorMin.push(diffPat);
    }

    if (porPiso[d.piso]) {
      porPiso[d.piso].total++;
      if (d.estado === APP_CONFIG.ESTADOS_ITEM.RECIBIDO_PICKING ||
          d.estado === APP_CONFIG.ESTADOS_ITEM.ENTREGADO_CLIENTE ||
          d.estado === 'LISTO_DESPACHO') {
        porPiso[d.piso].listos++;
      }
      porPiso[d.piso].errores += Number(d.errores_count || 0);
    }

    if (Number(d.errores_count || 0) > 0) {
      const mot = String(d.nota_error || 'Sin motivo especificado').trim();
      erroresPorMotivo[mot] = (erroresPorMotivo[mot] || 0) + Number(d.errores_count || 0);
      const prodKey = d.codigo + ' - ' + d.descripcion;
      erroresPorProducto[prodKey] = (erroresPorProducto[prodKey] || 0) + Number(d.errores_count || 0);
    }
  });

  // Carga por hora del día (6am a 8pm)
  const porHora = {};
  for (let h = 6; h <= 20; h++) {
    porHora[h] = 0;
  }
  facturasRango.forEach((f) => {
    if (!f.ts_enviado) return;
    const dt = new Date(f.ts_enviado);
    const hora = Number(Utilities.formatDate(dt, 'America/Bogota', 'H'));
    if (porHora[hora] !== undefined) porHora[hora]++;
  });

  const avg = (arr) => arr.length ? Math.round((arr.reduce((a, b) => a + b, 0) / arr.length) * 10) / 10 : 0;

  return {
    ok: true,
    rango: { inicio: fInicio, fin: fFin },
    resumen: {
      ingresadas: totalIngresadas,
      completadas: completadas.length,
      completadasSinError: completadasSinError,
      porcentajeSinError: completadas.length ? Math.round((completadasSinError / completadas.length) * 100) : 100,
      facturasConErrores: conErrores,
      totalErrores: totalErrores,
      totalItems: detallesRango.length,
      tiempoPromedioFacturaMin: avg(tiemposFacturaMin),
      tiempoPromedioItemMin: avg(tiemposItemMin),
      tiempoPromedioPatinadorMin: avg(tiemposPatinadorMin)
    },
    pisos: Object.keys(porPiso).map((k) => ({
      piso: porPiso[k].piso,
      nombre: porPiso[k].nombre,
      color: porPiso[k].color,
      total: porPiso[k].total,
      listos: porPiso[k].listos,
      errores: porPiso[k].errores,
      tiempoPromedioMin: avg(porPiso[k].tiemposMin)
    })),
    topMotivosError: Object.keys(erroresPorMotivo)
      .map((m) => ({ motivo: m, cantidad: erroresPorMotivo[m] }))
      .sort((a, b) => b.cantidad - a.cantidad)
      .slice(0, 5),
    topProductosError: Object.keys(erroresPorProducto)
      .map((p) => ({ producto: p, cantidad: erroresPorProducto[p] }))
      .sort((a, b) => b.cantidad - a.cantidad)
      .slice(0, 5),
    cargaPorHora: Object.keys(porHora).map((h) => ({ hora: h + ':00', cantidad: porHora[h] }))
  };
}
