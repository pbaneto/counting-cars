/**
 * Plantilla HTML de presupuestos y facturas. Apps Script la convierte a PDF (blob.getAs('application/pdf')), y ese
 * conversor sólo entiende CSS sencillo: tablas, bordes, colores y tamaños; nada de flex ni grid.
 * Función pura: se prueba en Node (tests/documentos.test.js) y se puede ver en el navegador.
 */

function escHtml_(s) {
  return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

/** 1234.5 -> "1.234,50 €" */
function euros_(n) {
  const x = Math.round((Number(n) || 0) * 100) / 100, neg = x < 0;
  const [ent, dec] = Math.abs(x).toFixed(2).split('.');
  return `${neg ? '-' : ''}${ent.replace(/\B(?=(\d{3})+(?!\d))/g, '.')},${dec} €`;
}

function numEs_(n) { const x = Number(n); return Number.isFinite(x) ? String(Math.round(x * 100) / 100).replace('.', ',') : ''; }

/** "2026-11-04" -> "04/11/2026" */
function fechaEs_(iso) { return iso ? `${iso.slice(8, 10)}/${iso.slice(5, 7)}/${iso.slice(0, 4)}` : ''; }

/**
 * d: {tipo, num, fecha (ISO), presupuesto (nº del presupuesto de origen, en facturas), taller:{nombre,nif,direccion,telefono,email,iban,pie},
 *     cliente:{fiscal,nif,direccion}, matricula, coche, lineas:[{concepto, referencia, cantidad, precio, dto}], totales:{base,iva,total},
 *     ivaPct, diasValidez}
 * Diseño sencillo: blanco y negro, letra grande en lo que importa (líneas, total y dónde pagar).
 */
function htmlDocumento(d) {
  const t = d.taller || {}, c = d.cliente || {}, esFact = d.tipo === 'Factura';
  const hayDto = d.lineas.some(l => fraccionDto(l.dto));
  const filas = d.lineas.map(l => `<tr>
      <td>${escHtml_(l.concepto)}${l.referencia ? ` <span class="ref">${escHtml_(l.referencia)}</span>` : ''}</td>
      <td class="n">${numEs_(l.cantidad)}</td><td class="n">${euros_(l.precio)}</td>${hayDto ? `<td class="n">${fraccionDto(l.dto) ? numEs_(fraccionDto(l.dto) * 100) + ' %' : ''}</td>` : ''}
      <td class="n b">${euros_(importeLinea(l))}</td></tr>`).join('');
  const linea = xs => xs.filter(Boolean).map(escHtml_).join(' · ');
  const refs = [`Nº <b>${escHtml_(d.num)}</b>`, `Fecha <b>${fechaEs_(d.fecha)}</b>`];
  if (esFact && d.presupuesto) refs.push(`Presupuesto <b>${escHtml_(d.presupuesto)}</b>`);
  const vehiculo = linea([d.coche, d.matricula]);
  const pago = t.iban
    ? `<div class="pago"><div class="et">${esFact ? 'Pago por transferencia' : 'Pago por transferencia (al aceptar el presupuesto)'}</div>
       <div class="iban">${escHtml_(t.iban)}</div><div class="et">Concepto: ${escHtml_(d.num)}${t.nombre ? ' · Titular: ' + escHtml_(t.nombre) : ''}</div></div>`
    : '';
  const notas = [];
  if (!esFact && d.diasValidez) notas.push(`Presupuesto válido ${escHtml_(d.diasValidez)} días. Precios sujetos a la disponibilidad de las piezas.`);
  if (t.pie) notas.push(escHtml_(t.pie));
  return `<!DOCTYPE html><html><head><meta charset="utf-8"><style>
  body { font-family: Arial, Helvetica, sans-serif; font-size: 11pt; color: #111; margin: 0; }
  table { border-collapse: collapse; width: 100%; }
  td { vertical-align: top; }
  .titulo { font-size: 22pt; font-weight: bold; letter-spacing: 2px; }
  .peq { font-size: 9pt; color: #555; }
  .b { font-weight: bold; }
  .lineas th { text-align: left; font-size: 9pt; color: #555; font-weight: normal; border-bottom: 2px solid #111; padding: 6px 4px; }
  .lineas td { border-bottom: 1px solid #ddd; padding: 8px 4px; }
  .n, .lineas th.n { text-align: right; white-space: nowrap; }
  .ref { color: #888; font-size: 8.5pt; }
  .tot td { padding: 3px 4px; }
  .total td { font-size: 16pt; font-weight: bold; border-top: 2px solid #111; padding-top: 8px; }
  .pago { border: 2px solid #111; padding: 10px 12px; margin-top: 22px; }
  .pago .iban { font-size: 15pt; font-weight: bold; letter-spacing: 1px; margin: 4px 0; }
  .pago .et { font-size: 9pt; color: #444; }
</style></head><body>
<table><tr>
  <td style="width:60%"><div class="titulo">${esFact ? 'FACTURA' : 'PRESUPUESTO'}</div>${refs.join(' &nbsp;·&nbsp; ')}</td>
  <td class="n"><b>${escHtml_(t.nombre || 'Nombre del taller (Config ▸ TALLER_NOMBRE)')}</b><br>
    <span class="peq">${t.nif ? 'NIF ' + escHtml_(t.nif) + '<br>' : ''}${t.direccion ? escHtml_(t.direccion) + '<br>' : ''}${linea([t.telefono, t.email])}</span></td>
</tr></table>
<br>
<table><tr>
  <td style="width:60%"><span class="peq">Cliente</span><br><b>${escHtml_(c.fiscal || c.nombre)}</b><br>
    <span class="peq">${c.nif ? 'NIF ' + escHtml_(c.nif) + '<br>' : ''}${c.direccion ? escHtml_(c.direccion) : ''}</span></td>
  <td><span class="peq">Vehículo</span><br><b>${vehiculo || '—'}</b></td>
</tr></table>
<br>
<table class="lineas">
  <tr><th>Concepto</th><th class="n">Cant.</th><th class="n">Precio</th>${hayDto ? '<th class="n">Dto.</th>' : ''}<th class="n">Importe</th></tr>
  ${filas}
</table>
<table class="tot" style="margin-top:12px"><tr><td style="width:55%"></td><td>
  <table>
    <tr><td>Base imponible</td><td class="n">${euros_(d.totales.base)}</td></tr>
    <tr><td>IVA ${numEs_(d.ivaPct * 100)} %</td><td class="n">${euros_(d.totales.iva)}</td></tr>
    <tr class="total"><td>${esFact ? 'TOTAL A PAGAR' : 'TOTAL'}</td><td class="n">${euros_(d.totales.total)}</td></tr>
  </table>
</td></tr></table>
${pago}
${notas.length ? `<p class="peq" style="margin-top:18px">${notas.join('<br>')}</p>` : ''}
</body></html>`;
}

if (typeof module !== 'undefined') module.exports = { htmlDocumento, euros_, fechaEs_ };
