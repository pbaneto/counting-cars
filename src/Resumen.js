/**
 * Pestaña Resumen (equivale a la pestaña TOTAL del Excel antiguo).
 *  - Año en curso: meses anteriores a MES_EN_VIVO = valores importados del Excel antiguo; el resto se calcula desde Trabajos
 *    (un trabajo se imputa al mes de su columna Mes).
 *  - Años anteriores (2025, 2024): valores históricos.
 *  - 3 gráficos de barras con el beneficio mensual.
 * Los importes históricos vienen de src/private.js (no está en el repositorio).
 */

const RES = {
  anioFila: 3, cabFila: 4, ini: 5, total: 17,
  cab: ['Mes', 'Recambios', 'Morosos', 'Ingreso', 'Hipoteca', 'Beneficio', 'Beneficio contando gastos fijos', 'Banco fin de mes'],
  y25: { anio: 20, cab: 21, ini: 22, total: 34 }, y24: { anio: 37, cab: 38, ini: 39, total: 51 },
  fijos: { fila: 4, colBanco: 10 },  // J4
};

// Color de cada columna: cabecera (texto blanco) y fondo, o una escala de color (grad) que destaca los mejores meses.
// Beneficio: rojo si es negativo, blanco en 0, verde cuanto más alto.
const PALETA_RES = {
  'Mes': { cab: '#16675a', fondo: '#eef7f5' },
  'Recambios': { cab: '#c2600f', fondo: '#fdf0e2' },
  'Morosos': { cab: '#b8323d', fondo: '#fbe6e8' },
  'Ingreso': { cab: '#1e5fa8', fondo: '#dcebfa', grad: ['#ffffff', '#8ab8e8'] },
  'Hipoteca': { cab: '#5f6670', fondo: '#f1f3f4' },
  'Beneficio': { cab: '#1d7a4f', fondo: '#dcf3e6', grad: ['#f4a3a8', '#ffffff', '#6cc59a'] },
  'Beneficio contando gastos fijos': { cab: '#145a3a', grad: ['#f4a3a8', '#ffffff', '#6cc59a'] },
  'Banco fin de mes': { cab: '#2a6f86', fondo: '#e3f1f6' },
};
const RES_TOTAL = '#d9efe9', RES_EURO = '#,##0 "€";[Red]-#,##0 "€"';

/** Colores de una tabla anual (cabecera en fCab, 12 meses desde ini, fila de totales en total). Devuelve sus escalas de color. */
function pintarAnio_(sh, fCab, ini, total, cab) {
  const reglas = [];
  cab.forEach((h, i) => {
    const p = PALETA_RES[h];
    if (!p) return;
    sh.getRange(fCab, i + 1).setBackground(p.cab).setHorizontalAlignment('center');
    const cuerpo = sh.getRange(ini, i + 1, 12, 1);
    if (h !== 'Mes') cuerpo.setNumberFormat(RES_EURO);
    if (!p.grad) { cuerpo.setBackground(p.fondo); return; }
    cuerpo.setBackground('#ffffff');
    const b = SpreadsheetApp.newConditionalFormatRule().setRanges([cuerpo]);
    if (p.grad.length === 2) b.setGradientMinpointWithValue(p.grad[0], SpreadsheetApp.InterpolationType.NUMBER, '0').setGradientMaxpoint(p.grad[1]);
    else b.setGradientMinpointWithValue(p.grad[0], SpreadsheetApp.InterpolationType.NUMBER, '-500')
      .setGradientMidpointWithValue(p.grad[1], SpreadsheetApp.InterpolationType.NUMBER, '0').setGradientMaxpoint(p.grad[2]);
    reglas.push({ formula: '', regla: b.build() });
  });
  sh.getRange(ini, 1, 12, 1).setFontWeight('bold');
  sh.getRange(total, 1, 1, cab.length).setBackground(RES_TOTAL).setFontWeight('bold').setNumberFormat(RES_EURO)
    .setBorder(true, null, null, null, null, null, PALETA_RES['Mes'].cab, SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
  sh.getRange(total, 1).setValue('Total');
  cab.forEach((h, i) => { if (i && h && h !== 'Banco fin de mes') { const c = colLetra_(i + 1); sh.getRange(total, i + 1).setValue(`=SUM(${c}${ini}:${c}${ini + 11})`); } });
  return reglas;
}

function datosResumen_() {
  const d = (typeof PRIVATE !== 'undefined' && PRIVATE.RESUMEN) || {};
  const vacio = () => Array.from({ length: 12 }, () => [null, null, null, null, null, null]);
  return {
    anio: d.anio || 2026, mesEnVivo: d.mesEnVivo || 9,
    y26: d.y2026 || vacio(), y25: d.y2025 || vacio(), y24: d.y2024 || vacio(),
    banco: d.fijos ? d.fijos.banco : [['Autónomo', 0]], gastos: d.fijos ? d.fijos.gastos : [['Gastos', 0]],
  };
}

function montarResumen_() {
  const sh = hoja_(HOJA.RESUMEN), d = datosResumen_(), t = letras_(HOJA.TRAB);
  sh.getCharts().forEach(c => sh.removeChart(c));
  const verde = PALETA_RES['Mes'].cab;
  sh.getRange('A1').setValue('Resumen').setFontSize(18).setFontWeight('bold').setFontColor(verde);

  const estiloCab = (fila, n) => sh.getRange(fila, 1, 1, n).setBackground(colorCab_(sh.getName())).setFontColor('#ffffff').setFontWeight('bold').setWrap(true).setVerticalAlignment('middle');
  const titAnio = (fila, anio) => sh.getRange(fila, 1).setValue(anio).setFontSize(14).setFontWeight('bold').setFontColor(verde).setHorizontalAlignment('left').setNumberFormat('0');

  // ---- Gastos fijos (tabla pequeña) ----
  const F = RES.fijos, fc = F.colBanco;
  sh.getRange(F.fila, fc, 1, 4).setValues([['Banco', 'Importe', 'Gastos', 'Importe']]);
  sh.getRange(F.fila, fc, 1, 4).setBackground(colorCab_(sh.getName())).setFontColor('#ffffff').setFontWeight('bold');
  const n = Math.max(d.banco.length, d.gastos.length, 4);
  for (let i = 0; i < n; i++) {
    const b = d.banco[i] || ['', ''], g = d.gastos[i] || ['', ''];
    sh.getRange(F.fila + 1 + i, fc, 1, 4).setValues([[b[0], b[1], g[0], g[1]]]);
  }
  const filaTot = F.fila + 1 + n;
  sh.getRange(filaTot, fc, 1, 4).setValues([['Total', `=SUM(K${F.fila + 1}:K${filaTot - 1})`, 'Total', `=SUM(M${F.fila + 1}:M${filaTot - 1})`]]).setFontWeight('bold');
  sh.getRange(F.fila + 1, fc + 1, n + 1, 1).setNumberFormat(RES_EURO);
  sh.getRange(F.fila + 1, fc + 3, n + 1, 1).setNumberFormat(RES_EURO);
  sh.getRange(F.fila, fc, 1, 2).setBackground(PALETA_RES['Banco fin de mes'].cab);
  sh.getRange(F.fila, fc + 2, 1, 2).setBackground(PALETA_RES['Morosos'].cab);
  sh.getRange(F.fila + 1, fc, n, 2).setBackground(PALETA_RES['Banco fin de mes'].fondo);
  sh.getRange(F.fila + 1, fc + 2, n, 2).setBackground(PALETA_RES['Morosos'].fondo);
  sh.getRange(filaTot, fc, 1, 4).setBackground(RES_TOTAL).setBorder(true, null, null, null, null, null, verde, SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
  const TOT_FIJOS = `($K$${filaTot}+$M$${filaTot})`, BANCO = `$K$${filaTot}`;

  // ---- Año en curso ----
  titAnio(RES.anioFila, d.anio);
  sh.getRange(RES.cabFila, 1, 1, 8).setValues([RES.cab]); estiloCab(RES.cabFila, 8);
  const colMes = `Trabajos!$${t['Mes']}:$${t['Mes']}`;
  for (let m = 1; m <= 12; m++) {
    const r = RES.ini + m - 1, s = d.y26[m - 1];
    const enVivo = m >= d.mesEnVivo;
    // Sólo los trabajos aceptados: un presupuesto pendiente o rechazado no es ni gasto ni ingreso del mes.
    const rango = `${colMes},"${MESES[m - 1]}",Trabajos!$${t['Estado']}:$${t['Estado']},"${ESTADO.ACEPTADO}"`;
    const suma = h => `SUMIFS(Trabajos!$${t[h]}:$${t[h]},${rango})`;
    const rec = enVivo ? `=${suma('Precio - abono')}` : (s[0] || 0);
    const ing = enVivo ? `=${suma('Factura')}` : (s[2] || 0);
    // Suma directa de lo pendiente (Pagado=FALSO), no "Ingreso menos lo cobrado": así un fallo en el cruce con
    // Pagado se nota como un Moroso mal calculado en vez de cancelarse contra el Ingreso y pasar desapercibido.
    const mor = enVivo ? `=SUMIFS(Trabajos!$${t['Factura']}:$${t['Factura']},${rango},Trabajos!$${t['Pagado']}:$${t['Pagado']},FALSE)` : (s[1] || 0);
    // Un mes aún sin trabajos no resta los gastos fijos: saldría en rojo antes de empezar.
    const conGastos = enVivo ? `=IF(AND(D${r}=0,B${r}=0),"",F${r}-E${r}-${TOT_FIJOS})` : `=F${r}-E${r}-${TOT_FIJOS}`;
    sh.getRange(r, 1, 1, 8).setValues([locFila_([MESES[m - 1], rec, mor, ing, s[3] || 0, `=D${r}-B${r}`, conGastos, `=${BANCO}+E${r}`])]);
  }
  const reglas = pintarAnio_(sh, RES.cabFila, RES.ini, RES.total, RES.cab);

  // ---- 2025 ----
  const y25 = RES.y25;
  titAnio(y25.anio, 2025);
  sh.getRange(y25.cab, 1, 1, 7).setValues([RES.cab.slice(0, 7)]); estiloCab(y25.cab, 7);
  d.y25.forEach((s, i) => sh.getRange(y25.ini + i, 1, 1, 7).setValues([[MESES[i], s[0], s[1], s[2], s[3], s[4], s[5]]]));
  reglas.push(...pintarAnio_(sh, y25.cab, y25.ini, y25.total, RES.cab.slice(0, 7)));

  // ---- 2024 ---- (Excel antiguo: Recambios 1 + Recambios 2, sólo Beneficio sin gastos fijos)
  const y24 = RES.y24;
  titAnio(y24.anio, 2024);
  const cab24 = ['Mes', 'Recambios', 'Morosos', 'Ingreso', '', 'Beneficio'];
  sh.getRange(y24.cab, 1, 1, 7).setValues([cab24.concat([''])]); estiloCab(y24.cab, 6);
  sh.getRange(y24.cab, 7).setBackground(null);
  d.y24.forEach((s, i) => sh.getRange(y24.ini + i, 1, 1, 7).setValues([[MESES[i], s[0], s[1], s[2], null, s[3], null]]));
  sh.getRange(y24.total, 5, 1, 3).clearContent();
  reglas.push(...pintarAnio_(sh, y24.cab, y24.ini, y24.total, cab24));
  ponerReglas_(sh, reglas);

  // ---- Gráficos ----
  const chart = (titulo, fCab, fIni, colBen, fila) => {
    const c = sh.newChart().asColumnChart()
      .addRange(sh.getRange(fCab, 1, 13, 1)).addRange(sh.getRange(fCab, 4, 13, 1)).addRange(sh.getRange(fCab, colBen, 13, 1)).setNumHeaders(1)
      .setTitle(titulo).setPosition(fila, 10, 0, 0).setOption('legend', { position: 'bottom' })
      .setOption('width', 760).setOption('height', 320).setOption('colors', ['#5b9bd5', '#2e9e6a'])
      .setOption('series', { 1: { dataLabel: 'value', dataLabelPlacement: 'outsideEnd' } })
      .setOption('backgroundColor', '#fbfdfc')
      .setOption('titleTextStyle', { color: verde, fontSize: 14, bold: true })
      .setOption('vAxis', { gridlines: { color: '#e6e6e6' }, format: '#,##0 €' })
      .build();
    sh.insertChart(c);
  };
  chart(`Ingreso y beneficio ${d.anio} (contando gastos fijos)`, RES.cabFila, RES.ini, 7, 13);
  chart('Ingreso y beneficio 2025 (contando gastos fijos)', y25.cab, y25.ini, 7, 29);
  chart('Ingreso y beneficio 2024 (sin gastos fijos)', y24.cab, y24.ini, 6, 45);

  [70, 120, 110, 120, 110, 120, 170, 140, 30, 140, 110, 140, 110].forEach((w, i) => ancho_(sh, i + 1, w));
  if (_hojaNueva) sh.setFrozenRows(0);
}
