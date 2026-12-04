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
 * d: {tipo, num, fecha (ISO), taller:{nombre,nif,direccion,telefono,email,iban,pie}, cliente:{fiscal,nif,direccion},
 *     matricula, coche, lineas:[{concepto, referencia, cantidad, precio, dto}], totales:{base,iva,total}, ivaPct, diasValidez}
 */
function htmlDocumento(d) {
  const t = d.taller || {}, c = d.cliente || {}, esFact = d.tipo === 'Factura';
  const dtoTxt = l => { const f = fraccionDto(l.dto); return f ? `${numEs_(f * 100)} %` : ''; };
  const hayDto = d.lineas.some(l => fraccionDto(l.dto));
  const filas = d.lineas.map(l => `<tr>
      <td>${escHtml_(l.concepto)}${l.referencia ? `<br><span class="ref">${escHtml_(l.referencia)}</span>` : ''}</td>
      <td class="n">${numEs_(l.cantidad)}</td><td class="n">${euros_(l.precio)}</td>${hayDto ? `<td class="n">${dtoTxt(l)}</td>` : ''}
      <td class="n">${euros_(importeLinea(l))}</td></tr>`).join('');
  const contacto = [t.telefono, t.email].filter(Boolean).map(escHtml_).join(' · ');
  const vehiculo = [d.coche, d.matricula].filter(Boolean).map(escHtml_).join(' · ');
  const pie = [];
  if (esFact && t.iban) pie.push(`Forma de pago: transferencia a ${escHtml_(t.iban)}`);
  if (!esFact && d.diasValidez) pie.push(`Presupuesto válido durante ${escHtml_(d.diasValidez)} días desde su fecha. Precios sujetos a la disponibilidad de las piezas.`);
  if (t.pie) pie.push(escHtml_(t.pie));
  return `<!DOCTYPE html><html><head><meta charset="utf-8"><style>
  body { font-family: Arial, Helvetica, sans-serif; font-size: 10pt; color: #222; margin: 0; }
  h1 { font-size: 20pt; margin: 0; color: #523a85; letter-spacing: 1px; }
  .taller { font-size: 12pt; font-weight: bold; }
  .gris { color: #666; }
  table { border-collapse: collapse; width: 100%; }
  .cab td { vertical-align: top; }
  .caja { border: 1px solid #ccc; padding: 8px; }
  .lineas th { background: #523a85; color: #fff; text-align: left; padding: 5px 6px; font-size: 9pt; }
  .lineas td { border-bottom: 1px solid #ddd; padding: 5px 6px; vertical-align: top; }
  .n, .lineas th.n { text-align: right; white-space: nowrap; }
  .ref { color: #777; font-size: 8pt; }
  .tot td { padding: 4px 6px; }
  .total td { font-size: 12pt; font-weight: bold; border-top: 2px solid #523a85; }
  .pie { margin-top: 24px; font-size: 8.5pt; color: #555; }
</style></head><body>
<table class="cab"><tr>
  <td style="width:60%"><div class="taller">${escHtml_(t.nombre || 'Nombre del taller (Config ▸ TALLER_NOMBRE)')}</div>
    ${t.nif ? `NIF ${escHtml_(t.nif)}<br>` : ''}${t.direccion ? `${escHtml_(t.direccion)}<br>` : ''}${contacto ? `<span class="gris">${contacto}</span>` : ''}</td>
  <td style="text-align:right"><h1>${esFact ? 'FACTURA' : 'PRESUPUESTO'}</h1>
    <b>Nº ${escHtml_(d.num)}</b><br>Fecha: ${fechaEs_(d.fecha)}</td>
</tr></table>
<br>
<table class="cab"><tr>
  <td style="width:55%" class="caja"><span class="gris">Cliente</span><br><b>${escHtml_(c.fiscal || c.nombre)}</b><br>
    ${c.nif ? `NIF ${escHtml_(c.nif)}<br>` : ''}${c.direccion ? escHtml_(c.direccion) : ''}</td>
  <td style="width:5%"></td>
  <td class="caja"><span class="gris">Vehículo</span><br><b>${vehiculo || '—'}</b></td>
</tr></table>
<br>
<table class="lineas">
  <tr><th>Concepto</th><th class="n">Cant.</th><th class="n">Precio</th>${hayDto ? '<th class="n">Dto.</th>' : ''}<th class="n">Importe</th></tr>
  ${filas}
</table>
<br>
<table class="tot"><tr><td style="width:60%"></td><td>
  <table>
    <tr><td>Base imponible</td><td class="n">${euros_(d.totales.base)}</td></tr>
    <tr><td>IVA ${numEs_(d.ivaPct * 100)} %</td><td class="n">${euros_(d.totales.iva)}</td></tr>
    <tr class="total"><td>TOTAL</td><td class="n">${euros_(d.totales.total)}</td></tr>
  </table>
</td></tr></table>
${pie.length ? `<div class="pie">${pie.join('<br>')}</div>` : ''}
</body></html>`;
}

if (typeof module !== 'undefined') module.exports = { htmlDocumento, euros_, fechaEs_ };
