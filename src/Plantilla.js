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
 * d: {tipo, num, fecha (ISO), presupuesto (nº del presupuesto de origen, en facturas), taller:{nombre,nif,direccion,telefono,email,iban},
 *     cliente:{nombre,fiscal,nif,direccion,telefono,email}, matricula, coche, lineas:[{concepto, cantidad, precioCliente (por unidad, sin IVA)}]; en el PDF: precio sin IVA, IVA y total con IVA de cada línea,
 *     totales:{base,iva,total}, ivaPct, notas (texto libre del presupuesto; sin notas no sale nada)}
 * Blanco y negro: cliente a la izquierda y taller a la derecha, las líneas con su IVA y, al pie, sólo dónde pagar.
 * El presupuesto no lleva título; la factura sí («FACTURA», encima de la raya), porque tiene que decirlo.
 */
function htmlDocumento(d) {
  const t = d.taller || {}, c = d.cliente || {}, esFact = d.tipo === 'Factura';
  const filas = d.lineas.map(l => {
    return `<tr>
      <td>${escHtml_(l.concepto)}</td>
      <td class="n">${numEs_(l.cantidad)}</td><td class="n">${euros_(l.precioCliente)}</td>
      <td class="n">${euros_(ivaLinea(l, d.ivaPct))}</td><td class="n b">${euros_(totalLinea(l, d.ivaPct))}</td></tr>`;
  }).join('');
  const linea = xs => xs.filter(Boolean).map(escHtml_).join(' · ');
  const datos = xs => xs.filter(Boolean).join('<br>');
  const refs = [`Nº ${esFact ? 'factura' : 'presupuesto'}: <b>${escHtml_(d.num)}</b>`, `Fecha: <b>${fechaEs_(d.fecha)}</b>`];
  if (esFact && d.presupuesto) refs.push(`Nº presupuesto: <b>${escHtml_(d.presupuesto)}</b>`);
  const vehiculo = linea([d.coche, d.matricula]);
  if (vehiculo) refs.push(`Vehículo: <b>${vehiculo}</b>`);
  const iva = `IVA ${numEs_(d.ivaPct * 100)} %`;
  const notas = String(d.notas == null ? '' : d.notas).trim();
  return `<!DOCTYPE html><html><head><meta charset="utf-8"><style>
  body { font-family: Arial, Helvetica, sans-serif; font-size: 9.5pt; color: #111; margin: 0; }
  .hoja { padding: 30px 36px 20px 36px; }
  table { border-collapse: collapse; width: 100%; }
  td { vertical-align: top; }
  .titulo { font-size: 16pt; letter-spacing: 2px; margin: 16px 0 6px 0; }
  .nombre { font-size: 11pt; font-weight: bold; }
  .peq { font-size: 8.5pt; color: #444; }
  .b { font-weight: bold; }
  .refs { border-top: 1px solid #ccc; border-bottom: 1px solid #ccc; padding: 6px 0; margin: 16px 0 12px 0; }
  .lineas th { text-align: left; font-size: 8pt; color: #555; font-weight: normal; border-bottom: 1.5px solid #111; padding: 4px 3px; }
  .lineas td { border-bottom: 1px solid #ddd; padding: 5px 3px; font-size: 8.5pt; }
  .n, .lineas th.n { text-align: right; white-space: nowrap; }
  .tot td { padding: 2px 3px; }
  .total td { font-size: 13pt; font-weight: bold; border-top: 1.5px solid #111; padding-top: 6px; }
  .notas { margin-top: 20px; }
  .pago { border-top: 1px solid #ccc; padding-top: 6px; margin-top: 20px; }
</style></head><body><div class="hoja">
<table><tr>
  <td style="width:55%"><div class="nombre">${escHtml_(c.fiscal || c.nombre)}</div>
    <span class="peq">${datos([c.nif ? 'NIF ' + escHtml_(c.nif) : '', escHtml_(c.direccion || ''), linea([c.telefono, c.email])])}</span></td>
  <td class="n"><div class="nombre">${escHtml_(t.nombre || 'Nombre del taller (Config ▸ TALLER_NOMBRE)')}</div>
    <span class="peq">${datos([t.nif ? 'NIF ' + escHtml_(t.nif) : '', escHtml_(t.direccion || ''), linea([t.telefono, t.email])])}</span></td>
</tr></table>
${esFact ? '<div class="titulo">FACTURA</div>' : ''}<div class="refs"${esFact ? ' style="margin-top:0"' : ''}>${refs.join(' &nbsp;·&nbsp; ')}</div>
<table class="lineas">
  <tr><th>Concepto</th><th class="n">Cant.</th><th class="n">Precio</th><th class="n">${iva}</th><th class="n">Total</th></tr>
  ${filas}
</table>
<table class="tot" style="margin-top:28px"><tr><td style="width:60%"></td><td>
  <table>
    <tr><td>Base imponible</td><td class="n">${euros_(d.totales.base)}</td></tr>
    <tr><td>${iva}</td><td class="n">${euros_(d.totales.iva)}</td></tr>
    <tr class="total"><td>${esFact ? 'TOTAL A PAGAR' : 'TOTAL'}</td><td class="n">${euros_(d.totales.total)}</td></tr>
  </table>
</td></tr></table>
${notas ? `<div class="notas"><div class="peq b">Notas</div>${escHtml_(notas).replace(/\r?\n/g, '<br>')}</div>` : ''}
${t.iban ? `<div class="pago">Pago por transferencia a <b class="iban">${escHtml_(t.iban)}</b></div>` : ''}
</div></body></html>`;
}

if (typeof module !== 'undefined') module.exports = { htmlDocumento, euros_, fechaEs_ };
