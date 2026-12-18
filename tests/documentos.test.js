/**
 * Clientes, presupuestos y facturas. Datos inventados que reproducen un trabajo real de noviembre: varios albaranes,
 * dos piezas devueltas (Reembolso) y un albarán que sólo tiene la pieza devuelta.
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const path = require('path');
const fs = require('fs');
const vm = require('vm');
const { crearEntorno } = require('./gas-mock');

const plano = x => JSON.parse(JSON.stringify(x));  // objetos de otro contexto de vm -> objetos normales

test('cálculos: numeración sin huecos, importes, líneas del presupuesto y plantilla', () => {
  const L = {}; vm.createContext(L);
  ['Logic', 'Plantilla'].forEach(n => vm.runInContext(fs.readFileSync(path.join(__dirname, '..', 'src', n + '.js'), 'utf8'), L));
  // Numeración: máximo + 1 por serie y año
  assert.equal(L.siguienteNumeroDoc('F', 2026, ['F-2026-0001', 'F-2026-0007', 'P-2026-0020', 'F-2025-0099']), 'F-2026-0008');
  assert.equal(L.siguienteNumeroDoc('F', 2027, ['F-2026-0008']), 'F-2027-0001');
  // Importes: el precio cliente unitario va sin IVA; base = cantidad × unitario; total = cantidad × unitario × (1 + IVA); IVA = total − base
  assert.equal(L.baseLinea({ cantidad: '2', precioCliente: 45 }), 90);
  assert.equal(L.totalLinea({ cantidad: '2', precioCliente: 45 }, 0.21), 108.9);
  assert.equal(L.ivaLinea({ cantidad: 2, precioCliente: 45 }, 0.21), 18.9);
  assert.equal(L.totalLinea({ cantidad: 1, precioCliente: 100 / 1.21 }, 0.21), 100, 'un precio pasado a sin IVA sin redondear vuelve a dar lo mismo');
  assert.deepEqual(plano(L.totalesDocumento([{ cantidad: 1, precioCliente: 36.01 }, { cantidad: 2, precioCliente: 21.85 }, { cantidad: 2, precioCliente: 45 }], 0.21)),
    { base: 169.71, iva: 35.64, total: 205.35 });
  // Líneas: sin piezas devueltas; precio cliente = PVP por unidad (sin IVA); mi precio = lo que me costó la línea; albarán sin desglose; mano de obra
  const piezas = [{ id: 'P1', descripcion: 'FILTRO', cantidad: 2, precioBase: 21.85, descuento: 0.45, costeSinIva: 24.04 },
    { id: 'P2', descripcion: 'VARILLA', cantidad: 1, precioBase: 30.58, costeSinIva: 16.82, reembolso: true },
    { id: 'P3', descripcion: 'SIN TARIFA', cantidad: 2, precioBase: '', costeSinIva: 20 },
    { id: 'P4', descripcion: 'SIN COSTE', cantidad: 1, precioBase: 50, descuento: 0.4, costeSinIva: '' },
    { id: 7, descripcion: 'ID NUMÉRICO', cantidad: 1, precioBase: 10, costeSinIva: 4 }];
  const lin = L.lineasPresupuesto({ piezas, albaranesSinPiezas: [{ albaran: '900', proveedor: 'Otros', precioConIva: 121 }], precioHora: 40, iva: 0.21 });
  assert.deepEqual(plano(lin.map(l => [l.id, l.concepto, l.cantidad, l.miPrecio, l.precioCliente])),
    [['P1', 'FILTRO', 2, 24.04, 21.85], ['P3', 'SIN TARIFA', 2, 20, 10], ['P4', 'SIN COSTE', 1, 30, 50], ['7', 'ID NUMÉRICO', 1, 4, 10],
      ['ALB 900', 'Recambios (albarán 900, Otros)', 1, 100, 100], ['MO', 'Mano de obra', 1, '', 40]]);
  // Al reabrir: nuevas sólo las que nunca se han puesto (ni en sus líneas ni en IDs incluidos: una borrada a mano no
  // vuelve); sobran las de piezas que ya no están; las escritas a mano y la mano de obra no se tocan
  const guardadas = [{ id: 'P1', concepto: 'FILTRO cambiado' }, { id: 7, concepto: 'el 7 guardado como número' }, { id: 'P9', concepto: 'DEVUELTA' },
    { id: '', concepto: 'Líquido a mano' }, { id: 'MO', concepto: 'Mano de obra' }];
  const sync = L.lineasPorSincronizar(guardadas, lin, ['P3']);
  assert.deepEqual(plano(sync.nuevas.map(l => l.id)), ['P4', 'ALB 900']);
  assert.deepEqual(plano(sync.sobran.map(l => l.concepto)), ['DEVUELTA']);
  assert.deepEqual(plano(L.lineasPorSincronizar([], lin).nuevas.map(l => l.id)), ['P1', 'P3', 'P4', '7', 'ALB 900'], 'la mano de obra no se vuelve a añadir');
  assert.deepEqual(plano(L.lineasPorSincronizar([], [{ id: '', concepto: 'sin id' }]).nuevas), [], 'sin id no se puede saber si ya está: no se añade');
  assert.deepEqual(plano(L.idsDeTexto(' 12, ALB M-0001,,MO ')), ['12', 'ALB M-0001', 'MO']);
  assert.equal(L.textoDeIds([12, '12', 'ALB 1', '']), '12, ALB 1');
  // Plantilla: escapa el HTML y formatea en español
  const datos = { num: 'F-2026-0001', fecha: '2026-11-04', presupuesto: 'P-2026-0003', taller: { nombre: 'Taller <X>', nif: 'B1', iban: 'ES00' },
    cliente: { fiscal: 'Ana & Co', nif: '123' }, lineas: [{ concepto: 'Pieza', cantidad: 1, precioCliente: 1234.5 }], totales: { base: 1234.5, iva: 259.25, total: 1493.75 }, ivaPct: 0.21 };
  const html = L.htmlDocumento(Object.assign({ tipo: 'Factura' }, datos));
  for (const re of [/Taller &lt;X&gt;/, /Ana &amp; Co/, /04\/11\/2026/, /1\.493,75 €/, />FACTURA</, /TOTAL A PAGAR/, /Nº factura: <b>F-2026-0001<\/b>/, /Nº presupuesto: <b>P-2026-0003<\/b>/, /<div class="titulo">FACTURA<\/div><div class="refs"/,
    /Pago por transferencia a <b class="iban">ES00<\/b>/, /<th class="n">IVA 21 %<\/th>/, /<td class="n">259,25 €<\/td><td class="n b">1\.493,75 €<\/td>/]) assert.match(html, re);
  assert.match(html, /<th>Concepto<\/th><th class="n">Cant\.<\/th><th class="n">Precio<\/th><th class="n">IVA 21 %<\/th><th class="n">Total<\/th><\/tr>/, 'sin Importe');
  assert.match(html, /<td class="n">1<\/td><td class="n">1\.234,50 €<\/td>\s*<td class="n">259,25 €<\/td><td class="n b">1\.493,75 €<\/td>/,
    'precio sin IVA, IVA y total con IVA');
  // Presupuesto: sin título ni validez; cliente a la izquierda y taller a la derecha; al pie sólo el pago
  const pres = L.htmlDocumento(Object.assign({ tipo: 'Presupuesto' }, datos, { num: 'P-2026-0003', presupuesto: '' }));
  assert.doesNotMatch(pres, /PRESUPUESTO|FACTURA|válido|disponibilidad/);
  assert.match(pres, /Nº presupuesto: <b>P-2026-0003<\/b>/);
  assert.doesNotMatch(L.htmlDocumento(Object.assign({ tipo: 'Presupuesto' }, datos, { lineas: [{ concepto: 'Pieza', miPrecio: 777.77, cantidad: 1, precioCliente: 1 }] })), /777,77/, 'sin mis precios');
  assert.ok(pres.indexOf('Ana &amp; Co') < pres.indexOf('Taller &lt;X&gt;'), 'el cliente va antes (a la izquierda)');
  assert.match(pres, /<\/table>\s*<div class="pago">Pago por transferencia a <b class="iban">ES00<\/b><\/div>\s*<\/div><\/body>/);
  assert.doesNotMatch(pres, /class="notas"/, 'sin notas no hay apartado');
  const conNotas = L.htmlDocumento(Object.assign({ tipo: 'Presupuesto' }, datos, { notas: '  Válido 15 días\nPiezas <originales>  ' }));
  assert.match(conNotas, /<div class="notas"><div class="peq b">Notas<\/div>Válido 15 días<br>Piezas &lt;originales&gt;<\/div>\s*<div class="pago">/);
});

// ---- Flujos con el simulador de Apps Script ----
const PRIV = path.join(__dirname, 'fixtures-private-docs.js');
fs.writeFileSync(PRIV, `const PRIVATE = { SPREADSHEET_ID: 'SS', CARPETAS: { CARPETA_ENTRADA: 'ENT', CARPETA_PROCESADOS: 'PROC' },
  COCHES: [['2500FGJ','Cliente Uno','BMW e90'],['1234ABC','Cliente Uno','Mini'],['5678DEF','Cliente Dos','Peugeot'],['9999ZZZ','','Sin dueño']],
  PILOTO: { fecha: '2026-09-15', albaranes: [], trabajos: [] } };`);
test.after(() => { try { fs.unlinkSync(PRIV); } catch (e) { /* ya borrado */ } });

function entorno(locale) {
  const e = crearEntorno({ privado: true, privadoRuta: PRIV, locale, gemini: () => ({ code: 500, body: '' }) });
  e.run('setup()');
  e.run('cargarDatosIniciales()');
  e.run(`guardarCfg_('TALLER_NOMBRE','Taller'); guardarCfg_('TALLER_NIF','B00000000'); guardarCfg_('TALLER_DIRECCION','C/ Uno 1')`);
  e.run(`(() => {
    const d = s => aFecha_(s);
    agregarFilas_(leerTabla_('Trabajos'), [{ 'Nº trabajo': '0FGJ-1', 'Mes': 'nov', 'Quincena': 1, 'Matrícula': '2500FGJ', 'Pagado': false },
                                          { 'Nº trabajo': '6DEF-1', 'Mes': 'nov', 'Quincena': 2, 'Matrícula': '5678DEF', 'Factura': 300, 'Pagado': false }]);
    agregarFilas_(leerTabla_('Albaranes'), [
      { 'Proveedor': 'RM', 'Matrícula': '2500FGJ', 'Nº trabajo': '0FGJ-1', 'Precio con IVA': 163.02, 'Fecha albarán': d('2026-11-04'), 'Nº albarán': '553445' },
      { 'Proveedor': 'RM', 'Matrícula': '2500FGJ', 'Nº trabajo': '0FGJ-1', 'Precio con IVA': 20.35, 'Fecha albarán': d('2026-11-06'), 'Nº albarán': '58122' },
      { 'Proveedor': 'RM', 'Matrícula': '2500FGJ', 'Nº trabajo': '0FGJ-1', 'Precio con IVA': 117.76, 'Fecha albarán': d('2026-11-04'), 'Nº albarán': '553468' },
      { 'Proveedor': 'Otros', 'Matrícula': '5678DEF', 'Nº trabajo': '6DEF-1', 'Precio con IVA': 60.5, 'Fecha albarán': d('2026-11-20'), 'Nº albarán': '' },
    ]);
    const p = (r, alb, ref, desc, cant, pvp, coste, id) => ({ 'Reembolso': r, 'Nº albarán': alb, 'Referencia pieza': ref, 'Descripción': desc, 'Cantidad': cant, 'Precio base': pvp, 'Precio sin IVA': coste, 'ID': id });
    agregarFilas_(leerTabla_('Piezas'), [
      p(false, '553445', 'MOTUL105777', 'GEAR 300 1L', 1, 36.01, 18.01, 221), p(false, '553445', 'MOTUL111133', 'GEAR POWER 75W80 1L', 2, 21.85, 24.04, 222),
      p(true, '553445', 'OPSSL105010', 'VARILLA', 1, 30.58, 33.64, 224), p(true, '58122', 'OPSSL105010', 'VARILLA', 1, 30.58, 16.82, 307),
      p(false, '553468', 'MEYLEMPJ0198HD', 'ARTICULACION', 1, 170.74, 97.32, 225),
    ]);
  })()`);
  return e;
}
const filas = (e, hoja) => plano(e.run(`leerTabla_(${JSON.stringify(hoja)}).filas.map(f => f.v)`));
const doc = (e, num) => filas(e, 'Presupuestos').concat(filas(e, 'Facturas')).find(d => d['Nº'] === num);
const LD = 'Líneas documento';
const sinErrores = e => assert.deepEqual(e.log.alerts.filter(a => /Error/.test(a[1] || '')), [], JSON.stringify(e.log.alerts));

test('presupuesto: piezas no devueltas + mano de obra; PDF en Taller/Presupuestos/<año> y regenerable', () => {
  const e = entorno(), anio = e.run('hoyISO_()').slice(0, 4);
  const num = e.run(`crearPresupuesto_('0fgj-1')`);
  assert.equal(num, `P-${anio}-0001`);
  assert.deepEqual(filas(e, LD).map(l => [l['Concepto'], l['Cantidad'], l['Precio cliente unitario'], l['Mi precio'], l['ID pieza'] !== '']),
    [['GEAR 300 1L', 1, 36.01, 18.01, true], ['GEAR POWER 75W80 1L', 2, 21.85, 24.04, true], ['ARTICULACION', 1, 170.74, 97.32, true], ['Mano de obra', 1, 0, '', true]],
    'las dos varillas devueltas no se cobran; precio cliente por unidad sin IVA; mi precio de la línea');
  assert.deepEqual(plano(e.run(`ESQUEMA['${LD}'].cabeceras`)), ['Nº documento', 'Concepto', 'Cantidad', 'Precio cliente unitario', 'Precio cliente',
    'Precio cliente + IVA', 'Mi precio', 'Mi precio + IVA', 'ID pieza']);
  assert.equal(doc(e, num)['IDs incluidos'], '221, 222, 225, MO', 'lo puesto en el presupuesto queda apuntado');
  const base = "=ROUND(SUMIFS('Líneas documento'!$E$4:$E,'Líneas documento'!$A$4:$A,A2),2)";
  assert.equal(e.ss.getSheetByName('Presupuestos').cell(2, 7).f, base, 'base = Σ cantidad × precio cliente');
  assert.equal(e.ss.getSheetByName('Presupuestos').cell(2, 8).f, '=I2-G2', 'IVA = total − base');
  assert.equal(e.ss.getSheetByName('Presupuestos').cell(2, 9).f, base.replace(/\$E\$4:\$E/, '$F$4:$F'), 'total = Σ cantidad × (precio cliente + IVA)');
  assert.equal(e.ss.getSheetByName('Presupuestos').cell(2, 6).f, '=IF(E2="","",IFERROR(INDEX(Trabajos!$A:$A,MATCH(E2,Trabajos!$K:$K,0)),""))', 'Mes trabajo: el Mes de su trabajo');
  assert.equal(e.ss.getSheetByName(LD).cell(4, 5).f, '=IF(OR(C4="",D4=""),"",IFERROR(ROUND(C4*D4,2),""))');
  assert.equal(e.ss.getSheetByName(LD).cell(4, 6).f, '=IF(OR(C4="",D4=""),"",IFERROR(ROUND(C4*D4*(1+IVA),2),""))');
  assert.equal(e.ss.getSheetByName(LD).cell(4, 7).f, '', 'mi precio es un valor');
  assert.match(e.ss.getSheetByName(LD).cell(4, 8).f, /ROUND\(G4\*\(1\+IVA\),2\)/);
  assert.equal(e.ss.getSheetByName(LD).cell(4, 9).f, '', 'ID pieza: sin fórmula');
  // Albarán "Otros" sin desglose: una línea; coche sin cliente: error claro
  e.run(`crearPresupuesto_('6DEF-1')`);
  assert.ok(filas(e, LD).some(l => l['Concepto'] === 'Recambios (albarán s/n, Otros)' && l['Precio cliente unitario'] === 50));
  e.run(`agregarFilas_(leerTabla_('Trabajos'), [{ 'Nº trabajo': '9ZZZ-1', 'Mes': 'nov', 'Quincena': 2, 'Matrícula': '9999ZZZ', 'Pagado': false }])`);
  assert.throws(() => e.run(`crearPresupuesto_('9ZZZ-1')`), /no tiene cliente/);
  // PDF: usa la carpeta Taller que ya existe; regenerar sobrescribe el mismo archivo (mismo enlace, nada a la papelera)
  const taller = e.carpetas.PADRE.createFolder('Taller');
  const r = e.run(`generarPdfDocumento_('${num}')`);
  assert.equal(r.ruta, `Taller/Presupuestos/${anio}`);
  assert.equal(Object.values(e.carpetas).filter(c => c.nombre === 'Taller').length, 1);
  assert.deepEqual(plano(r.totales), { base: 250.45, iva: 52.6, total: 303.05 });
  assert.equal(doc(e, num)['Estado'], 'Abierto');
  const enlace = doc(e, num)['Enlace PDF'];
  e.ss.getSheetByName(LD).put(4, 4, 40);
  e.run(`generarPdfDocumento_('${num}')`);
  const pdfs = Object.values(e.archivos).filter(a => a.nombre && a.nombre.startsWith(num));
  assert.deepEqual(pdfs.map(a => [!!a.papelera, a.versiones]), [[false, 2]], 'un solo archivo, sobrescrito');
  assert.equal(doc(e, num)['Enlace PDF'], enlace, 'mismo enlace');
  assert.match(pdfs[0].contenido, /40,00 €/, 'con lo nuevo');
  // Si el PDF anterior se ha borrado de Drive, se crea otro
  pdfs[0].setTrashed(true);
  e.run(`generarPdfDocumento_('${num}')`);
  assert.notEqual(doc(e, num)['Enlace PDF'], enlace);
  assert.ok(taller.subcarpetas.find(c => c.nombre === 'Presupuestos').subcarpetas.find(c => c.nombre === anio).ficheros.length === 1);
});

test('factura: nº correlativo, valores fijos y datos del cliente, total en Trabajos sin pisar, y sin repetir', () => {
  const e = entorno(), anio = e.run('hoyISO_()').slice(0, 4);
  e.run('repararFormulas()');
  const cli = e.ss.getSheetByName('Clientes');
  cli.put(2, 2, 'Cliente Uno S.L.'); cli.put(2, 3, 'B12345678'); cli.put(2, 6, 'C/ Mayor 1'); cli.put(2, 7, '28001'); cli.put(2, 8, 'Madrid');
  // A 0 € no se factura ni gasta número
  e.run(`agregarFilas_(leerTabla_('Trabajos'), [{ 'Nº trabajo': '4ABC-1', 'Mes': 'nov', 'Quincena': 2, 'Matrícula': '1234ABC', 'Pagado': false }])`);
  const cero = e.run(`crearPresupuesto_('4ABC-1')`);
  assert.throws(() => e.run(`emitirFactura_('${cero}')`), /suma 0 €/);
  const p1 = e.run(`crearPresupuesto_('0FGJ-1')`);
  const r = e.run(`emitirFactura_('${p1}')`);
  assert.equal(r.num, `F-${anio}-0001`);
  const f = doc(e, r.num);
  assert.deepEqual([f['Base imponible'], f['IVA'], f['Total'], f['Estado'], f['Presupuesto'], f['NIF'], f['Dirección'], f['Avisos']],
    [250.45, 52.6, 303.05, '', p1, 'B12345678', 'C/ Mayor 1, 28001 Madrid', '']);
  assert.deepEqual([doc(e, p1)['Estado'], doc(e, p1)['Factura']], ['Facturado', r.num]);
  const pdf = Object.values(e.archivos).find(a => a.nombre && a.nombre.startsWith(r.num));
  assert.ok(e.carpetas[pdf.carpeta].nombre === anio && /Cliente Uno S\.L\./.test(pdf.contenido), `PDF en Taller/Facturas/${anio}`);
  assert.equal(filas(e, 'Trabajos').find(t => t['Nº trabajo'] === '0FGJ-1')['Factura'], 303.05);
  assert.throws(() => e.run(`emitirFactura_('${p1}')`), /ya se facturó/);
  assert.throws(() => e.run(`generarPdfDocumento_('${r.num}')`), /no se regenera/);
  // Factura del trabajo = lo último emitido (presupuesto o factura), aunque tuviera otro importe (300)
  const fact = t => filas(e, 'Trabajos').find(x => x['Nº trabajo'] === t)['Factura'];
  const p6 = e.run(`crearPresupuesto_('6DEF-1')`);
  assert.equal(fact('6DEF-1'), 300, 'crear el presupuesto no la toca');
  e.run(`generarPdfDocumento_('${p6}')`);
  assert.equal(fact('6DEF-1'), 60.5, 'al emitir el presupuesto (su PDF)');
  e.ss.getSheetByName(LD).put(4 + filas(e, LD).findIndex(l => l['Nº documento'] === p6 && l['Concepto'] === 'Mano de obra'), 4, 10);
  e.run(`generarPdfDocumento_('${p6}')`);
  assert.equal(fact('6DEF-1'), 72.6, 'cada vez que se vuelve a emitir');
  const r2 = e.run(`emitirFactura_('${p6}')`);
  assert.equal(r2.num, `F-${anio}-0002`);
  assert.equal(r2.aviso, '');
  assert.equal(fact('6DEF-1'), 72.6, 'y al emitir la factura');
  assert.match(doc(e, r2.num)['Avisos'], /sin NIF/);
  assert.deepEqual(filas(e, 'Facturas').map(x => x['Nº']), [r.num, r2.num]);
  assert.ok(filas(e, 'Presupuestos').every(x => /^P-/.test(x['Nº'])));
});

test('anular factura: se queda con su nº y Estado Anulada, PDF a la papelera; su presupuesto vuelve a Abierto con las líneas de la factura', () => {
  const e = entorno(), anio = e.run('hoyISO_()').slice(0, 4), ld = e.ss.getSheetByName(LD);
  e.run('repararFormulas()');
  const de = n => filas(e, LD).filter(l => l['Nº documento'] === n).map(l => [l['Concepto'], l['Precio cliente unitario']]);
  const p1 = e.run(`crearPresupuesto_('0FGJ-1')`);
  const r = e.run(`emitirFactura_('${p1}')`);
  assert.throws(() => e.run(`anularFactura_('${p1}')`), /no es una factura/);
  // Lo último de la factura (aquí, una línea retocada después de emitirla) es lo que vuelve al presupuesto
  ld.put(4 + filas(e, LD).findIndex(l => l['Nº documento'] === r.num && l['Concepto'] === 'Mano de obra'), 4, 25);
  const ultimo = de(r.num);
  const a = e.run(`anularFactura_('${r.num}')`);
  assert.deepEqual([a.presupuesto, a.nuevo, a.aviso], [p1, false, '']);
  assert.deepEqual([doc(e, r.num)['Estado'], doc(e, r.num)['Total']], ['Anulada', 303.05]);
  assert.deepEqual(de(r.num), ultimo, 'la factura anulada conserva sus líneas');
  assert.ok(Object.values(e.archivos).find(x => x.nombre && x.nombre.startsWith(r.num)).papelera, 'PDF en la papelera');
  assert.deepEqual([doc(e, p1)['Estado'], doc(e, p1)['Factura']], ['Abierto', '']);
  assert.deepEqual(de(p1), ultimo, 'el presupuesto queda con las líneas de la factura, sin duplicar');
  assert.equal(filas(e, 'Trabajos').find(t => t['Nº trabajo'] === '0FGJ-1')['Factura'], 333.3, 'total de esas líneas');
  assert.throws(() => e.run(`anularFactura_('${r.num}')`), /ya está anulada/);
  // Se vuelve a facturar con el nº siguiente: el de la anulada no se reutiliza
  const r2 = e.run(`emitirFactura_('${p1}')`);
  assert.equal(r2.num, `F-${anio}-0002`);
  assert.deepEqual(de(r2.num), ultimo);
  // Si el presupuesto ya no existe, se crea otro con las líneas de la factura
  e.ss.getSheetByName('Presupuestos').deleteRow(2);
  const a2 = e.run(`anularFactura_('${r2.num}')`);
  assert.deepEqual([a2.presupuesto, a2.nuevo], [`P-${anio}-0002`, true], 'sin reutilizar el nº que aún tiene líneas');
  assert.deepEqual([doc(e, a2.presupuesto)['Estado'], doc(e, a2.presupuesto)['Matrícula'], doc(e, a2.presupuesto)['Nº trabajo']], ['Abierto', '2500FGJ', '0FGJ-1']);
  assert.deepEqual(de(a2.presupuesto), ultimo);
  sinErrores(e);
});

test('anular desde el menú cierra las pestañas de sólo lectura de la factura y de su presupuesto', () => {
  const e = entorno(), nombres = () => e.ss.getSheets().map(s => s.name);
  e.run('repararFormulas()');
  const p1 = e.run(`crearPresupuesto_('0FGJ-1')`), f = e.run(`emitirFactura_('${p1}')`).num;
  e.run(`abrirPestana_('${p1}')`); e.run(`abrirPestana_('${f}')`);
  assert.ok(nombres().includes('Presupuesto 2500FGJ') && nombres().includes('Factura 2500FGJ'));
  e.run(`irADocumento_('${f}')`);
  e.run('anularFactura()');
  assert.ok(!nombres().includes('Presupuesto 2500FGJ') && !nombres().includes('Factura 2500FGJ'));
  assert.equal(doc(e, p1)['Estado'], 'Abierto');
  assert.match(e.log.toasts.pop(), new RegExp(`${f} anulada\\. Vuelve a estar abierto el presupuesto ${p1}`));
  sinErrores(e);
});

test('la factura lleva las Notas de su presupuesto', () => {
  const e = entorno();
  e.run('repararFormulas()');
  const p1 = e.run(`crearPresupuesto_('0FGJ-1')`);
  e.run(`actualizarFila_(leerTabla_('Presupuestos'), 2, { 'Notas': 'Garantía 1 año' })`);
  const f = e.run(`emitirFactura_('${p1}')`).num;
  assert.match(Object.values(e.archivos).find(a => a.nombre && a.nombre.startsWith(f)).contenido, /Notas<\/div>Garantía 1 año/);
});

test('al reabrir un presupuesto sus líneas se ponen al día con el trabajo (albaranes que llegan después, piezas devueltas)', () => {
  const e = entorno(), sh = e.ss.getSheetByName(LD);
  e.run('repararFormulas()');
  const num = e.run(`crearPresupuesto_('0FGJ-1')`);
  const de = () => filas(e, LD).filter(l => l['Nº documento'] === num);
  const abrir = () => { e.run(`cerrarPestana_('${num}')`); e.ss.getSheetByName('Presupuestos').getRange(2, 1).activate(); e.run('verLineasDocumento()'); };
  // Se cambia un precio a mano; luego se devuelve una pieza y llega un albarán nuevo del trabajo
  sh.put(4 + de().findIndex(l => l['Concepto'] === 'ARTICULACION'), 4, 150);
  const gear = filas(e, 'Piezas').findIndex(p => p['Descripción'] === 'GEAR 300 1L');
  e.ss.getSheetByName('Piezas').put(gear + 2, e.run(`leerTabla_('Piezas').map['Reembolso']`), true);
  e.run(`agregarFilas_(leerTabla_('Albaranes'), [{ 'Nº albarán': '777001', 'Proveedor': 'Otros', 'Nº trabajo': '0FGJ-1', 'Matrícula': '2500FGJ', 'Precio con IVA': 24.2 }])`);
  abrir();
  assert.deepEqual(de().map(l => [l['Concepto'], l['Precio cliente unitario']]),
    [['GEAR POWER 75W80 1L', 21.85], ['ARTICULACION', 150], ['Mano de obra', 0], ['Recambios (albarán 777001, Otros)', 20]],
    'sin la devuelta, con la nueva al final y el precio cambiado a mano intacto');
  assert.match(e.log.toasts.join('\n'), /1 línea\(s\) nueva\(s\).*1 quitada/);
  abrir();
  assert.equal(de().length, 4, 'la segunda vez no cambia nada');
  // Una línea borrada a mano no vuelve al reabrirlo (ni se duplica nada), aunque su pieza siga en el trabajo
  sh.deleteRow(4 + de().findIndex(l => l['Concepto'] === 'GEAR POWER 75W80 1L'));
  abrir();
  assert.deepEqual(de().map(l => l['Concepto']), ['ARTICULACION', 'Mano de obra', 'Recambios (albarán 777001, Otros)']);
  // Una pieza nueva escrita a mano en Piezas (aún sin ID) entra una sola vez
  e.run(`agregarFilas_(leerTabla_('Piezas'), [{ 'Nº albarán': '553468', 'Descripción': 'TORNILLO', 'Cantidad': 1, 'Precio sin IVA': 2, 'Origen': 'Manual' }])`);
  [1, 2].forEach(abrir);
  assert.equal(de().filter(l => l['Concepto'] === 'TORNILLO').length, 1);
  // Un presupuesto ya facturado no se toca
  e.run(`actualizarFila_(leerTabla_('Presupuestos'), 2, { 'Estado': 'Facturado' })`);
  e.run(`agregarFilas_(leerTabla_('Albaranes'), [{ 'Nº albarán': '777002', 'Proveedor': 'Otros', 'Nº trabajo': '0FGJ-1', 'Matrícula': '2500FGJ', 'Precio con IVA': 12.1 }])`);
  abrir();
  assert.equal(de().length, 4);
  sinErrores(e);
});

test('hoja en español: fórmulas con ";"', () => {
  const e = entorno('es_ES');
  e.run(`abrirPestana_(crearPresupuesto_('0FGJ-1'))`);
  assert.equal(e.ss.getSheetByName('Presupuesto 2500FGJ').cell(3, 5).f, '=ARRAYFORMULA(IF(ROW(B3:B)=3;"Precio cliente + IVA";IF((B3:B="")+(C3:C="");"";IFERROR(ROUND(B3:B*C3:C*(1+IVA);2);""))))');
  assert.equal(e.ss.getSheetByName('Presupuestos').cell(2, 9).f, "=ROUND(SUMIFS('Líneas documento'!$F$4:$F;'Líneas documento'!$A$4:$A;A2);2)");
  assert.equal(e.ss.getSheetByName(LD).cell(4, 6).f, '=IF(OR(C4="";D4="");"";IFERROR(ROUND(C4*D4*(1+IVA);2);""))');
  assert.equal(e.ss.getSheetByName(LD).cell(4, 5).f, '=IF(OR(C4="";D4="");"";IFERROR(ROUND(C4*D4;2);""))');
});

test('pestañas de edición: una por presupuesto, al lado de Presupuestos, sin botón: «Guardar y cerrar presupuesto» está en el menú; también se guardan al emitir la factura', () => {
  const e = entorno(), ld = e.ss.getSheetByName(LD), nombres = () => e.ss.getSheets().map(s => s.name);
  const seleccionar = (hoja, col, valor) => e.ss.getSheetByName(hoja).getRange(e.run(`leerTabla_('${hoja}').filas.find(f => f.v['${col}'] === '${valor}').fila`), 1).activate();
  const porMenu = trabajo => { seleccionar('Trabajos', 'Nº trabajo', trabajo); e.run('nuevoPresupuesto()'); return filas(e, 'Presupuestos').pop()['Nº']; };
  const lineas = num => filas(e, LD).filter(l => l['Nº documento'] === num);
  e.run('alAbrir()');
  const p1 = porMenu('0FGJ-1'), p2 = porMenu('6DEF-1');
  const i = nombres().indexOf('Presupuestos');
  assert.deepEqual(nombres().slice(i, i + 3), ['Presupuestos', 'Presupuesto 5678DEF', 'Presupuesto 2500FGJ'], 'cada una se abre al lado de Presupuestos');
  assert.ok(ld.isSheetHidden(), '«Líneas documento» sigue oculta');
  const t1 = e.ss.getSheetByName('Presupuesto 2500FGJ'), t2 = e.ss.getSheetByName('Presupuesto 5678DEF');
  assert.equal(e.ss.getActiveSheet(), t2);
  assert.equal(t1.valor(2, 4), p1);
  assert.deepEqual([4, 5, 6, 7].map(r => [t1.valor(r, 1), t1.valor(r, 3)]), [['GEAR 300 1L', 36.01], ['GEAR POWER 75W80 1L', 21.85], ['ARTICULACION', 170.74], ['Mano de obra', 0]]);
  assert.equal(t1.cell(3, 4).f, '=ARRAYFORMULA(IF(ROW(B3:B)=3,"Precio cliente",IF((B3:B="")+(C3:C=""),"",IFERROR(ROUND(B3:B*C3:C,2),""))))');
  assert.equal(t1.cell(2, 1).f, '=ROUND(SUM(D4:D),2)');
  t1.getRange(5, 3).activate();
  e.run('irAFilaLibre()');
  assert.deepEqual(plano(t1.activa), [8, 1], 'atajo: primera línea libre, en Concepto');
  // Se editan los dos a la vez; reabrir uno no lo duplica ni pierde lo cambiado
  t1.put(4, 3, 40); t1.put(8, 1, 'Líquido de frenos'); t1.put(8, 2, 1); t1.put(8, 3, 12);
  t2.put(5, 3, 30);
  seleccionar('Presupuestos', 'Nº', p1);
  e.run('verLineasDocumento()');
  assert.equal(e.ss.getActiveSheet(), t1);
  assert.equal(t1.valor(4, 3), 40);
  assert.equal(lineas(p1)[0]['Precio cliente unitario'], 36.01, 'hasta guardar, «Líneas documento» no cambia');
  // Guardar y cerrar (generarPdf) desde la pestaña: guarda, rehace el PDF, cierra la pestaña y vuelve a Presupuestos
  e.carpetas.PADRE.createFolder('Taller');
  t1.getRange(9, 2).activate();
  e.run('generarPdf()');
  assert.ok(!nombres().includes('Presupuesto 2500FGJ'));
  assert.equal(e.ss.getActiveSheet().getName(), 'Presupuestos');
  assert.deepEqual(lineas(p1).map(l => [l['Concepto'], l['Precio cliente unitario'], l['ID pieza'] !== '']),
    [['GEAR 300 1L', 40, true], ['GEAR POWER 75W80 1L', 21.85, true], ['ARTICULACION', 170.74, true], ['Mano de obra', 0, true], ['Líquido de frenos', 12, false]]);
  assert.ok(e.run(`leerTabla_('${LD}').filas.filter(f => f.v['Nº documento'] === '${p1}').map(f => f.fila)`).every(r => /IVA/.test(ld.cell(r, 6).f)), 'con sus fórmulas');
  assert.match(Object.values(e.archivos).find(a => a.nombre && a.nombre.startsWith(p1)).contenido, /40,00 €/);
  assert.equal(e.log.dialogos.pop()[0], `PDF de ${p1}`);
  // Sin botón en la pestaña; al abrir la hoja se avisa de las que siguen abiertas
  assert.deepEqual(t2.imagenes, []);
  e.run('alAbrir()');
  assert.match(e.log.toasts.pop(), /Sin guardar: Presupuesto 5678DEF\. .*Guardar y cerrar presupuesto/);
  // Desde otra pestaña, «Guardar y cerrar» va a la única abierta sin preguntar
  e.ss.getSheetByName('Trabajos').getRange(2, 1).activate();
  e.run('generarPdf()');
  assert.ok(!nombres().includes('Presupuesto 5678DEF'));
  assert.equal(lineas(p2)[1]['Precio cliente unitario'], 30);
  // Dos presupuestos del mismo coche abiertos a la vez; emitir la factura guarda antes lo de su pestaña
  seleccionar('Presupuestos', 'Nº', p1);
  e.run('verLineasDocumento()');
  // Si el trabajo ya tiene un presupuesto sin facturar, se pregunta: Sí lo abre, No crea otro
  const cuantos = () => filas(e, 'Presupuestos').length, antes = cuantos();
  e.log.respuestaAlert = 'YES';
  porMenu('0FGJ-1');
  assert.equal(cuantos(), antes, 'Sí: abre el que hay');
  assert.equal(e.ss.getActiveSheet().getName(), 'Presupuesto 2500FGJ');
  assert.match(e.log.alerts.pop()[1], new RegExp(`ya tiene el presupuesto ${p1}`));
  e.log.respuestaAlert = 'NO';
  const p3 = porMenu('0FGJ-1');
  delete e.log.respuestaAlert;
  assert.equal(cuantos(), antes + 1, 'No: crea otro');
  assert.ok(nombres().includes('Presupuesto 2500FGJ') && nombres().includes(`Presupuesto 2500FGJ (${p3})`));
  e.ss.getSheetByName('Presupuesto 2500FGJ').put(7, 3, 50);
  e.ss.getSheetByName('Presupuesto 2500FGJ').getRange(4, 1).activate();
  e.run('emitirFactura()');
  const f = filas(e, 'Facturas')[0];
  assert.equal(f['Presupuesto'], p1);
  assert.equal(lineas(f['Nº']).find(l => l['Concepto'] === 'Mano de obra')['Precio cliente unitario'], 50);
  assert.ok(!nombres().includes('Presupuesto 2500FGJ') && nombres().includes(`Presupuesto 2500FGJ (${p3})`));
  sinErrores(e);
});

test('los precios cambiados en la pestaña se guardan y mandan: al reabrir, con piezas nuevas, en el PDF y en la factura; una factura no se cambia', () => {
  const e = entorno(), nombres = () => e.ss.getSheets().map(s => s.name);
  e.carpetas.PADRE.createFolder('Taller');
  const num = e.run(`crearPresupuesto_('0FGJ-1')`);
  const de = n => filas(e, LD).filter(l => l['Nº documento'] === n);
  const precio = (n, c) => de(n).find(l => l['Concepto'] === c)['Precio cliente unitario'];
  const abrir = n => { e.run(`irADocumento_('${n}')`); e.run('verLineasDocumento()'); return e.ss.getActiveSheet(); };
  const fila = (t, c) => [4, 5, 6, 7, 8, 9].find(r => t.valor(r, 1) === c);
  // Se cambian los precios de dos piezas y se guarda
  let t = abrir(num);
  t.put(fila(t, 'ARTICULACION'), 3, 150); t.put(fila(t, 'GEAR 300 1L'), 3, 33.5);
  e.run('generarPdf()');
  assert.deepEqual([precio(num, 'ARTICULACION'), precio(num, 'GEAR 300 1L')], [150, 33.5]);
  // Llega otro albarán del trabajo y cambia el precio de la pieza en Piezas: al reabrir se añade lo nuevo y los precios cambiados se quedan
  e.run(`agregarFilas_(leerTabla_('Albaranes'), [{ 'Nº albarán': '777001', 'Proveedor': 'Otros', 'Nº trabajo': '0FGJ-1', 'Matrícula': '2500FGJ', 'Precio con IVA': 24.2 }])`);
  const pz = filas(e, 'Piezas').findIndex(p => p['Descripción'] === 'ARTICULACION');
  e.ss.getSheetByName('Piezas').put(pz + 2, e.run(`leerTabla_('Piezas').map['Precio base']`), 999);
  t = abrir(num);
  assert.equal(t.valor(fila(t, 'ARTICULACION'), 3), 150, 'la pestaña enseña el precio cambiado');
  assert.ok(fila(t, 'Recambios (albarán 777001, Otros)'));
  t.put(fila(t, 'Mano de obra'), 3, 45);
  e.run('generarPdf()');
  assert.deepEqual([precio(num, 'ARTICULACION'), precio(num, 'GEAR 300 1L'), precio(num, 'Mano de obra')], [150, 33.5, 45]);
  const pdf = () => Object.values(e.archivos).find(a => a.nombre && a.nombre.startsWith(num)).contenido;
  assert.match(pdf(), /150,00 €/);
  assert.doesNotMatch(pdf(), /170,74 €/);
  // La factura copia los precios cambiados
  e.run(`irADocumento_('${num}')`);
  e.run('emitirFactura()');
  const f = filas(e, 'Facturas')[0]['Nº'];
  assert.deepEqual([precio(f, 'ARTICULACION'), precio(f, 'GEAR 300 1L'), precio(f, 'Mano de obra')], [150, 33.5, 45]);
  // Factura emitida: se puede abrir para consultar, pero un cambio no se guarda (se avisa) y el botón la cierra sin error
  t = abrir(f);
  assert.equal(t.getName(), 'Factura 2500FGJ');
  assert.match(e.log.toasts.pop(), /sólo para consultar/);
  t.put(fila(t, 'ARTICULACION'), 3, 1);
  e.run('generarPdf()');
  assert.equal(precio(f, 'ARTICULACION'), 150);
  assert.ok(!nombres().includes('Factura 2500FGJ'));
  assert.match(e.log.alerts.pop()[1], /no se han guardado/);
  // Sin cambios: se cierra sin avisar
  t = abrir(f);
  const avisos = e.log.alerts.length;
  e.run('generarPdf()');
  assert.equal(e.log.alerts.length, avisos);
  // El presupuesto facturado tampoco cambia
  t = abrir(num);
  t.put(fila(t, 'ARTICULACION'), 3, 1);
  e.run('generarPdf()');
  assert.equal(precio(num, 'ARTICULACION'), 150);
  sinErrores(e);
});

test('rapidez: guardar y cerrar, abrir, emitir, anular y crear leen todo antes de escribir (leer tras escribir espera al recálculo)', () => {
  const e = entorno();
  e.run('repararFormulas()');
  e.carpetas.PADRE.createFolder('Taller');
  // La primera vez se buscan las carpetas de Drive y se apuntan en Config: eso sí lee después de escribir
  e.run(`(() => { const w = crearPresupuesto_('6DEF-1'); generarPdfDocumento_(w); emitirFactura_(w); })()`);
  const num = e.run(`crearPresupuesto_('0FGJ-1')`);
  e.run(`abrirPestana_('${num}')`);
  const t = e.ss.getSheetByName('Presupuesto 2500FGJ');
  const medir = (f, antes) => {
    if (antes) antes();
    e.ss.io.escrito = false; e.ss.io.lecturasTrasEscribir.length = 0;
    e.run(f);
    assert.deepEqual(Array.from(e.ss.io.lecturasTrasEscribir), [], f);
  };
  medir('generarPdf()', () => { t.put(4, 3, 40); t.put(8, 1, 'Extra'); t.put(8, 2, 1); t.put(8, 3, 5); t.getRange(4, 1).activate(); });
  assert.equal(e.ss.getActiveSheet().getName(), 'Presupuestos', 'al cerrar vuelve a Presupuestos');
  assert.deepEqual(filas(e, LD).filter(l => l['Nº documento'] === num).map(l => [l['Concepto'], l['Precio cliente unitario']]),
    [['GEAR 300 1L', 40], ['GEAR POWER 75W80 1L', 21.85], ['ARTICULACION', 170.74], ['Mano de obra', 0], ['Extra', 5]]);
  assert.ok(e.run(`leerTabla_('${LD}').filas.filter(f => f.v['Nº documento'] === '${num}').map(f => f.fila)`).every(r => /IVA/.test(e.ss.getSheetByName(LD).cell(r, 6).f)), 'con sus fórmulas');
  medir('verLineasDocumento()', () => e.ss.getSheetByName('Presupuestos').getRange(3, 1).activate());
  const t2 = e.ss.getActiveSheet();
  medir('emitirFactura()', () => { t2.put(8, 3, 6); t2.getRange(4, 1).activate(); });
  const f = filas(e, 'Facturas')[1]['Nº'];
  assert.equal(filas(e, LD).filter(l => l['Nº documento'] === f).pop()['Precio cliente unitario'], 6);
  medir('anularFactura()', () => e.run(`irADocumento_('${f}')`));
  assert.equal(doc(e, num)['Estado'], 'Abierto');
  medir('nuevoPresupuesto()', () => e.ss.getSheetByName('Trabajos').getRange(e.run(`leerTabla_('Trabajos').filas.find(f => f.v['Nº trabajo'] === '6DEF-1').fila`), 1).activate());
  assert.match(filas(e, 'Registro').map(r => r['Mensaje']).join('\n'), /Factura anulada/, 'el registro se sigue escribiendo');
  sinErrores(e);
});

test('borrar presupuesto: por el menú se va todo lo suyo y su nº no se repite; a mano, su pestaña se cierra sola y se puede volver a crear', () => {
  const e = entorno(), nombres = () => e.ss.getSheets().map(s => s.name);
  e.carpetas.PADRE.createFolder('Taller');
  const seleccionar = (hoja, col, valor) => e.ss.getSheetByName(hoja).getRange(e.run(`leerTabla_('${hoja}').filas.find(f => f.v['${col}'] === '${valor}').fila`), 1).activate();
  const porMenu = trabajo => { seleccionar('Trabajos', 'Nº trabajo', trabajo); e.run('nuevoPresupuesto()'); return filas(e, 'Presupuestos').pop()['Nº']; };
  const lineas = num => filas(e, LD).filter(l => l['Nº documento'] === num);
  const factura = () => e.run(`leerTabla_('Trabajos').filas.find(f => f.v['Nº trabajo'] === '0FGJ-1').v['Factura']`);

  // Por el menú, con PDF: fila, líneas, pestaña y PDF fuera; la Factura del trabajo, vacía (no queda nada emitido)
  const p1 = porMenu('0FGJ-1');
  e.run('generarPdf()');
  const pdf = Object.values(e.archivos).find(a => a.nombre && a.nombre.startsWith(p1));
  assert.ok(factura() > 0);
  e.run(`verLineasDocumento()`);
  seleccionar('Presupuestos', 'Nº', p1);
  e.run('borrarPresupuesto()');
  assert.equal(filas(e, 'Presupuestos').length, 0);
  assert.equal(lineas(p1).length, 0);
  assert.ok(!nombres().includes('Presupuesto 2500FGJ'));
  assert.ok(pdf.papelera);
  assert.equal(factura(), '');
  assert.equal(e.ss.getActiveSheet().getName(), 'Presupuestos');

  // Se vuelve a crear desde el trabajo: sin preguntar (ya no hay ninguno abierto), a la primera y con otro nº
  const p2 = porMenu('0FGJ-1');
  assert.notEqual(p2, p1);
  assert.equal(e.ss.getActiveSheet().getName(), 'Presupuesto 2500FGJ');
  assert.ok(lineas(p2).length > 0);

  // Borrando la fila a mano con su pestaña abierta: alCambiar cierra la pestaña; sus líneas se quedan (por si se deshace)
  const pres = e.ss.getSheetByName('Presupuestos');
  pres.deleteRow(e.run(`leerTabla_('Presupuestos').filas.find(f => f.v['Nº'] === '${p2}').fila`));
  pres.activate();
  e.run(`alCambiar({ changeType: 'REMOVE_ROW', source: SpreadsheetApp.getActiveSpreadsheet() })`);
  assert.ok(!nombres().includes('Presupuesto 2500FGJ'));
  assert.ok(lineas(p2).length > 0);
  const p3 = porMenu('0FGJ-1');
  assert.ok(![p1, p2].includes(p3));
  assert.equal(e.ss.getActiveSheet().getName(), 'Presupuesto 2500FGJ');

  // Sin alCambiar (trigger que no llegó): «Guardar y cerrar» en la pestaña de uno borrado la cierra y avisa, sin error
  pres.deleteRow(e.run(`leerTabla_('Presupuestos').filas.find(f => f.v['Nº'] === '${p3}').fila`));
  e.ss.getSheetByName('Presupuesto 2500FGJ').getRange(4, 1).activate();
  e.run('generarPdf()');
  assert.ok(!nombres().includes('Presupuesto 2500FGJ'));
  assert.match(e.log.alerts.pop()[1], /ya no existe/);

  // Uno facturado no se borra
  const p4 = porMenu('0FGJ-1');
  e.run(`emitirFactura_('${p4}')`);
  assert.throws(() => e.run(`borrarPresupuesto_('${p4}')`), /anula antes la factura/);
  sinErrores(e);
});

test('presupuesto: el cliente es el de su coche y la matrícula la de su trabajo (no se cambian a mano)', () => {
  const e = entorno(), sh = e.ss.getSheetByName('Presupuestos');
  const num = e.run(`crearPresupuesto_('0FGJ-1')`);
  const C = h => e.run(`leerTabla_('Presupuestos').map[${JSON.stringify(h)}]`);
  assert.equal(sh.cell(2, C('Cliente')).f, '=IF(D2="","",IFERROR(VLOOKUP(D2,Coches!$A:$C,2,FALSE),""))', 'Cliente: fórmula sobre Coches');
  sh.put(2, C('Cliente'), 'Otro');
  e.ctx.__r = sh.getRange(2, C('Cliente')); e.run('alEditar({ range: __r })');
  assert.ok(sh.cell(2, C('Cliente')).f.startsWith('=IF(D2'), 'escribir encima vuelve a poner la fórmula');
  sh.put(2, C('Matrícula'), '5678DEF');
  e.ctx.__r = sh.getRange(2, C('Matrícula')); e.run('alEditar({ range: __r })');
  assert.equal(doc(e, num)['Matrícula'], '2500FGJ', 'vuelve la de su trabajo');
  const cliente = e.run(`leerTabla_('Coches').filas.find(f => f.v['Matrícula'] === '2500FGJ').v['Cliente']`);
  assert.equal(e.run(`leerDocumento_('${num}').v['Cliente']`), cliente, 'el código lee el cliente del coche');
  sinErrores(e);
});

test('factura de prueba borrada a mano: el presupuesto vuelve a Abierto y se emite otra vez con el mismo nº, sin líneas repetidas', () => {
  const e = entorno(), anio = e.run('hoyISO_()').slice(0, 4);
  const p1 = e.run(`crearPresupuesto_('0FGJ-1')`);
  const r1 = e.run(`emitirFactura_('${p1}')`);
  const lineas = () => filas(e, LD).filter(l => l['Nº documento'] === r1.num).length;
  const n = lineas();
  const fila = e.run(`leerTabla_('Facturas').filas.find(f => f.v['Nº'] === '${r1.num}').fila`);
  e.ss.getSheetByName('Facturas').deleteRow(fila);
  assert.throws(() => e.run(`emitirFactura_('NO-EXISTE')`));
  const r2 = e.run(`emitirFactura_('${p1}')`);
  assert.equal(r2.num, `F-${anio}-0001`, 'el nº de la factura borrada se vuelve a usar');
  assert.equal(lineas(), n, 'las líneas de la borrada no se suman');
  assert.deepEqual([doc(e, p1)['Estado'], doc(e, p1)['Factura']], ['Facturado', r2.num]);
  e.ss.getSheetByName('Facturas').deleteRow(fila);
  assert.deepEqual(plano(e.run('reabrirPresupuestosSinFactura_()')), [p1]);
  assert.deepEqual([doc(e, p1)['Estado'], doc(e, p1)['Factura']], ['Abierto', '']);
  assert.throws(() => { e.run(`emitirFactura_('${p1}')`); e.run(`emitirFactura_('${p1}')`); }, /ya se facturó en .*Anular factura/);
  sinErrores(e);
});
