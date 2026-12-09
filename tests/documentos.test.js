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

test('clientes: se crean desde Coches (también al escribir uno nuevo) sin duplicarse, y la ficha tiene sus fórmulas', () => {
  const e = entorno();
  e.run('repararFormulas()');
  assert.deepEqual(filas(e, 'Clientes').map(c => c.Nombre), ['Cliente Uno', 'Cliente Dos'], 'un cliente con dos coches sale una vez');
  const co = e.ss.getSheetByName('Coches'), r = filas(e, 'Coches').length + 2;
  co.put(r, 1, '4444bbb'); co.put(r, 2, 'Cliente Tres');
  e.ctx.__r = co.getRange(r, 1, 1, 2); e.run('alEditar({ range: __r })');
  const ficha = e.ss.getSheetByName('Ficha cliente');
  ficha.put(1, 2, 'Cliente Dos');
  e.run('repararFormulas()');
  assert.deepEqual(filas(e, 'Clientes').map(c => c.Nombre), ['Cliente Uno', 'Cliente Dos', 'Cliente Tres']);
  assert.equal(ficha.valor(1, 2), 'Cliente Dos', 'reparar conserva el cliente elegido');
  assert.match(ficha.cell(5, 7).f, /FILTER\(Trabajos!/);
  assert.match(ficha.cell(5, 15).f, /FILTER\(Presupuestos!/);
  assert.match(ficha.cell(5, 22).f, /FILTER\(Facturas!/);
});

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
  assert.equal(e.ss.getSheetByName('Presupuestos').cell(2, 6).f, base, 'base = Σ cantidad × precio cliente');
  assert.equal(e.ss.getSheetByName('Presupuestos').cell(2, 7).f, '=H2-F2', 'IVA = total − base');
  assert.equal(e.ss.getSheetByName('Presupuestos').cell(2, 8).f, base.replace(/\$E\$4:\$E/, '$F$4:$F'), 'total = Σ cantidad × (precio cliente + IVA)');
  assert.equal(e.ss.getSheetByName(LD).cell(4, 5).f, '=IF(OR(C4="",D4=""),"",IFERROR(ROUND(C4*D4,2),""))');
  assert.equal(e.ss.getSheetByName(LD).cell(4, 6).f, '=IF(OR(C4="",D4=""),"",IFERROR(ROUND(C4*D4*(1+IVA),2),""))');
  assert.equal(e.ss.getSheetByName(LD).cell(4, 7).f, '', 'mi precio es un valor');
  assert.match(e.ss.getSheetByName(LD).cell(4, 8).f, /ROUND\(G4\*\(1\+IVA\),2\)/);
  assert.equal(e.ss.getSheetByName(LD).cell(4, 9).f, '', 'ID pieza: sin fórmula');
  const panel = e.ss.getSheetByName(LD);
  assert.deepEqual([2, 3, 4, 5].map(c => panel.valor(1, c)), ['Total sin IVA', 'IVA', 'Total con IVA', 'Documento'], 'totales encima de la cabecera, desde la B');
  assert.deepEqual([2, 3, 4].map(c => panel.cell(2, c).f), ['=ROUND(SUMIFS($E$4:$E,$A$4:$A,$E$2),2)', '=D2-B2',
    '=ROUND(SUMIFS($F$4:$F,$A$4:$A,$E$2),2)'], 'SUMIFS de las líneas del documento de E2');
  e.run('repararFormulas()');
  assert.deepEqual(panel.ocultas.slice().sort(), [1, 9], 'Nº documento e ID pieza, ocultas');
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
  assert.equal(doc(e, num)['Estado'], 'Emitido');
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

test('Líneas documento: oculta, sin filtro, enseña sólo las líneas del documento abierto y nunca pierde fórmulas en filas ocultas', () => {
  const e = entorno(), sh = e.ss.getSheetByName(LD);
  const visibles = () => filas(e, LD).filter((_, i) => !sh.oculta(i + 4)).map(l => l['Nº documento']);
  const conFormula = num => e.run(`leerTabla_('${LD}').filas.filter(f => f.v['Nº documento'] === '${num}').map(f => f.fila)`)
    .every(r => /^=IF\(OR\(C\d+="",D\d+=""\),"",IFERROR\(ROUND\(C\d+\*D\d+\*\(1\+IVA\),2\),""\)\)$/.test(sh.cell(r, 6).f) && /ROUND\(G\d+\*\(1\+IVA\),2\)/.test(sh.cell(r, 8).f));
  const seleccionar = (hoja, col, valor) => e.ss.getSheetByName(hoja).getRange(e.run(`leerTabla_('${hoja}').filas.find(f => f.v['${col}'] === '${valor}').fila`), 1).activate();
  const porMenu = trabajo => { seleccionar('Trabajos', 'Nº trabajo', trabajo); e.run('nuevoPresupuesto()'); return filas(e, 'Presupuestos').pop()['Nº']; };
  e.run('alAbrir()');
  assert.ok(sh.isSheetHidden(), 'oculta al abrir la hoja');
  // Un filtro que hubiera (de versiones anteriores o puesto a mano) se quita
  sh.getRange(3, 1, 30, 11).createFilter().setColumnFilterCriteria(2, { visibles: ['x'] });
  const p1 = porMenu('6DEF-1'), p2 = porMenu('0FGJ-1');
  assert.equal(sh.getFilter(), null, 'sin botones de filtro');
  assert.ok(!sh.isSheetHidden() && e.ss.getActiveSheet() === sh, 'al crear un presupuesto se abre con sus líneas');
  assert.deepEqual(plano(sh.autoajustes.pop()), [2, 7], 'anchos a la medida de los datos al abrirla (sin las columnas ocultas Nº documento e ID pieza)');
  assert.deepEqual([4, 5, 6, 7, 8].map(c => sh.getColumnWidth(c)), [208, 136, 184, 96, 144], 'ningún título cortado');
  assert.equal(sh.getColumnWidth(3), 88);
  assert.deepEqual(visibles(), [p2, p2, p2, p2]);
  assert.equal(sh.valor(2, 5), p2, 'el Nº del documento abierto, para los totales de arriba');
  assert.ok(!sh.oculta(filas(e, LD).length + 4), 'las filas vacías de debajo se ven');
  assert.equal(filas(e, LD)[sh.activa[0] - 4]['Nº documento'], p2, 'salta a su primera línea');
  assert.ok(conFormula(p1) && conFormula(p2));
  // Desde Presupuestos se abre la de otro presupuesto
  e.run('alAbrir()');
  seleccionar('Presupuestos', 'Nº', p1);
  e.run('verLineasDocumento()');
  assert.ok(!sh.isSheetHidden());
  assert.deepEqual(visibles(), [p1, p1]);
  // Línea a mano en la primera fila vacía (visible), sin poner el Nº: se le pone el del presupuesto y recibe sus fórmulas
  const r = filas(e, LD).length + 4;
  assert.ok(!sh.oculta(r));
  sh.put(r, 2, 'Líquido de frenos'); sh.put(r, 3, 1); sh.put(r, 4, 12);
  e.ctx.__r = sh.getRange(r, 2, 1, 3); e.run('alEditar({ range: __r })');
  assert.deepEqual([sh.valor(r, 1), sh.valor(r, 4)], [p1, 12], 'Nº documento puesto');
  assert.match(sh.cell(r, 6).f, /IVA/);
  sh.put(r, 4, 20);
  e.ctx.__r = sh.getRange(r, 4); e.run('alEditar({ range: __r })');
  assert.equal(sh.valor(r, 4), 20, 'el precio cliente cambiado a mano se respeta');
  assert.ok(!sh.cell(r, 4).f);
  assert.deepEqual(visibles(), [p1, p1, p1], 'editar una línea que se ve no enseña las de otros documentos');
  // Generar PDF desde «Líneas documento»: vuelve a Presupuestos con su fila seleccionada y enseña la vista previa
  e.carpetas.PADRE.createFolder('Taller');
  sh.getRange(r, 3).activate();
  e.run('generarPdf()');
  assert.ok(sh.isSheetHidden() && e.ss.getActiveSheet().getName() === 'Presupuestos');
  assert.equal(doc(e, p1)['Nº'], filas(e, 'Presupuestos')[e.ss.getActiveSheet().activa[0] - 2]['Nº']);
  const [titulo, html] = e.log.dialogos.pop();
  assert.equal(titulo, `PDF de ${p1}`);
  assert.match(html, /drive\.google\.com\/file\/d\/[\w-]+\/preview/);
  // Sin el permiso de las ventanas: el PDF se genera igual, sin error
  e.log.sinPermisoDialogos = true;
  e.run('verLineasDocumento()');
  e.run('generarPdf()');
  e.log.sinPermisoDialogos = false;
  assert.ok(e.ss.getActiveSheet().getName() === 'Presupuestos' && /Ver PDF/.test(e.log.toasts.pop()));
  sinErrores(e);
  e.run('verLineasDocumento()');
  // Generar PDF desde «Líneas documento», con una fila vacía (o los totales) seleccionada: el documento es el abierto
  sh.getRange(r + 1, 3).activate();
  assert.equal(e.run('documentoSeleccionado_()'), p1);
  sh.getRange(2, 1).activate();
  assert.equal(e.run('documentoSeleccionado_()'), p1);
  // Emitir factura con otro abierto: sus líneas (que no se ven) conservan las fórmulas; al terminar vuelve a verse sólo el abierto
  seleccionar('Presupuestos', 'Nº', p2);
  e.run('emitirFactura()');
  const fnum = filas(e, 'Facturas')[0]['Nº'];
  assert.equal(filas(e, LD).filter(l => l['Nº documento'] === fnum).length, 4);
  assert.ok(conFormula(fnum));
  assert.deepEqual(visibles(), [p1, p1, p1], 'vuelven a ocultarse las de los demás');
  assert.ok(sh.isSheetHidden() && e.ss.getActiveSheet().getName() === 'Facturas');
  assert.equal(e.log.dialogos.pop()[0], `PDF de ${fnum}`);
  // Lo escrito después de mostrar, en la misma ejecución, tampoco se pierde (se ocultan al final)
  e.run(`ejecutar_('t', () => { mostrarLineas_('${p1}'); escribirLineas_('OTRO-1', [{ concepto: 'x', cantidad: 1, precioOriginal: '', dtoMio: '', precioCliente: 5 }]); })`);
  assert.ok(conFormula('OTRO-1'));
  assert.deepEqual(visibles(), [p1, p1, p1]);
  sinErrores(e);
});

test('salir sin guardar: las líneas vuelven a como estaban al abrir el presupuesto; tras generar el PDF no hay nada que deshacer', () => {
  const e = entorno(), sh = e.ss.getSheetByName(LD);
  e.run('repararFormulas()');
  e.ss.getSheetByName('Trabajos').getRange(e.run(`leerTabla_('Trabajos').filas.find(f => f.v['Nº trabajo'] === '0FGJ-1').fila`), 1).activate();
  e.run('nuevoPresupuesto()');
  const num = filas(e, 'Presupuestos').pop()['Nº'], de = () => filas(e, LD).filter(l => l['Nº documento'] === num);
  const antes = de();
  // Cambios: un precio, una línea borrada y otra nueva a mano
  sh.put(4, 4, 999);
  sh.deleteRow(5);
  const r = filas(e, LD).length + 4;
  sh.put(r, 2, 'Extra'); sh.put(r, 3, 1); sh.put(r, 4, 5);
  e.ctx.__r = sh.getRange(r, 2, 1, 3); e.run('alEditar({ range: __r })');
  assert.equal(de().length, antes.length);
  e.run('salirSinGuardar()');
  assert.deepEqual(de(), antes, 'como al abrirlo');
  assert.ok(sh.isSheetHidden() && e.ss.getActiveSheet().getName() === 'Presupuestos');
  assert.ok(filas(e, LD).every((l, i) => /IVA/.test(sh.cell(4 + i, 6).f)), 'con sus fórmulas');
  // Tras generar el PDF, lo cambiado se queda
  e.ss.getSheetByName('Presupuestos').getRange(2, 1).activate();
  e.run('verLineasDocumento()');
  sh.put(4, 4, 40);
  e.carpetas.PADRE.createFolder('Taller');
  e.run('generarPdf()');
  e.run('salirSinGuardar()');
  assert.equal(de()[0]['Precio cliente unitario'], 40);
  sinErrores(e);
});

test('anular factura: se queda con su nº y Estado Anulada, PDF a la papelera, presupuesto y trabajo sin facturar', () => {
  const e = entorno(), anio = e.run('hoyISO_()').slice(0, 4);
  e.run('repararFormulas()');
  const p1 = e.run(`crearPresupuesto_('0FGJ-1')`);
  const r = e.run(`emitirFactura_('${p1}')`);
  assert.throws(() => e.run(`anularFactura_('${p1}')`), /no es una factura/);
  const a = e.run(`anularFactura_('${r.num}')`);
  assert.deepEqual([a.presupuesto, a.aviso], [p1, '']);
  assert.deepEqual([doc(e, r.num)['Estado'], doc(e, r.num)['Total']], ['Anulada', 303.05]);
  assert.ok(Object.values(e.archivos).find(x => x.nombre && x.nombre.startsWith(r.num)).papelera, 'PDF en la papelera');
  assert.deepEqual([doc(e, p1)['Estado'], doc(e, p1)['Factura']], ['Emitido', '']);
  assert.equal(filas(e, 'Trabajos').find(t => t['Nº trabajo'] === '0FGJ-1')['Factura'], 303.05, 'vuelve al total de su presupuesto');
  assert.throws(() => e.run(`anularFactura_('${r.num}')`), /ya está anulada/);
  // Se vuelve a facturar con el nº siguiente: el de la anulada no se reutiliza
  assert.equal(e.run(`emitirFactura_('${p1}')`).num, `F-${anio}-0002`);
  assert.equal(filas(e, 'Trabajos').find(t => t['Nº trabajo'] === '0FGJ-1')['Factura'], 303.05);
  sinErrores(e);
});

test('al reabrir un presupuesto sus líneas se ponen al día con el trabajo (albaranes que llegan después, piezas devueltas)', () => {
  const e = entorno(), sh = e.ss.getSheetByName(LD);
  e.run('repararFormulas()');
  const num = e.run(`crearPresupuesto_('0FGJ-1')`);
  const de = () => filas(e, LD).filter(l => l['Nº documento'] === num);
  // Se cambia un precio a mano; luego se devuelve una pieza y llega un albarán nuevo del trabajo
  sh.put(4 + de().findIndex(l => l['Concepto'] === 'ARTICULACION'), 4, 150);
  const gear = filas(e, 'Piezas').findIndex(p => p['Descripción'] === 'GEAR 300 1L');
  e.ss.getSheetByName('Piezas').put(gear + 2, e.run(`leerTabla_('Piezas').map['Reembolso']`), true);
  e.run(`agregarFilas_(leerTabla_('Albaranes'), [{ 'Nº albarán': '777001', 'Proveedor': 'Otros', 'Nº trabajo': '0FGJ-1', 'Matrícula': '2500FGJ', 'Precio con IVA': 24.2 }])`);
  e.ss.getSheetByName('Presupuestos').getRange(2, 1).activate();
  e.run('verLineasDocumento()');
  assert.deepEqual(de().map(l => [l['Concepto'], l['Precio cliente unitario']]),
    [['GEAR POWER 75W80 1L', 21.85], ['ARTICULACION', 150], ['Mano de obra', 0], ['Recambios (albarán 777001, Otros)', 20]],
    'sin la devuelta, con la nueva al final y el precio cambiado a mano intacto');
  assert.match(e.log.toasts.join('\n'), /1 línea\(s\) nueva\(s\).*1 quitada/);
  e.run('alAbrir()');
  e.ss.getSheetByName('Presupuestos').getRange(2, 1).activate();
  e.run('verLineasDocumento()');
  assert.equal(de().length, 4, 'la segunda vez no cambia nada');
  // Una línea borrada a mano no vuelve al reabrirlo (ni se duplica nada), aunque su pieza siga en el trabajo
  sh.deleteRow(4 + de().findIndex(l => l['Concepto'] === 'GEAR POWER 75W80 1L'));
  e.ss.getSheetByName('Presupuestos').getRange(2, 1).activate();
  e.run('verLineasDocumento()');
  assert.deepEqual(de().map(l => l['Concepto']), ['ARTICULACION', 'Mano de obra', 'Recambios (albarán 777001, Otros)']);
  // Una pieza nueva escrita a mano en Piezas (aún sin ID) entra una sola vez
  e.run(`agregarFilas_(leerTabla_('Piezas'), [{ 'Nº albarán': '553468', 'Descripción': 'TORNILLO', 'Cantidad': 1, 'Precio sin IVA': 2, 'Origen': 'Manual' }])`);
  [1, 2].forEach(() => { e.ss.getSheetByName('Presupuestos').getRange(2, 1).activate(); e.run('verLineasDocumento()'); });
  assert.equal(de().filter(l => l['Concepto'] === 'TORNILLO').length, 1);
  // Un presupuesto ya facturado no se toca
  e.run(`actualizarFila_(leerTabla_('Presupuestos'), 2, { 'Estado': 'Facturado' })`);
  e.run(`agregarFilas_(leerTabla_('Albaranes'), [{ 'Nº albarán': '777002', 'Proveedor': 'Otros', 'Nº trabajo': '0FGJ-1', 'Matrícula': '2500FGJ', 'Precio con IVA': 12.1 }])`);
  e.ss.getSheetByName('Presupuestos').getRange(2, 1).activate();
  e.run('verLineasDocumento()');
  assert.equal(de().length, 4);
  sinErrores(e);
});

test('pieza comprada fuera de RM escrita en Piezas: crea su albarán (Otros, M-0001) y sale con su nombre en el presupuesto', () => {
  const e = entorno(), sh = e.ss.getSheetByName('Piezas');
  e.run('repararFormulas()');
  const m = plano(e.run(`leerTabla_('Piezas').map`)), ancho = Object.keys(m).length;
  const escribir = (r, datos) => {
    Object.keys(datos).forEach(h => sh.put(r, m[h], datos[h]));
    const cols = Object.keys(datos).map(h => m[h]), c0 = Math.min(...cols);
    e.ctx.__r = sh.getRange(r, c0, 1, Math.max(...cols) - c0 + 1); e.run('alEditar({ range: __r })');
  };
  // Las 4 ruedas: matrícula y precio con IVA escritos encima de sus columnas automáticas, sin nº de albarán
  const r1 = filas(e, 'Piezas').length + 2;
  escribir(r1, { 'Matrícula': '2500fgj', 'Descripción': 'Neumático Michelin 205/55 R16', 'Cantidad': 4, 'Precio con IVA': 400 });
  assert.equal(sh.valor(r1, m['Nº albarán']), 'M-0001');
  assert.ok(Math.abs(sh.valor(r1, m['Precio sin IVA']) - 400 / 1.21) < 1e-9, 'sin IVA sin redondear');
  assert.ok(Math.abs(sh.valor(r1, m['Precio base']) - 400 / 1.21 / 4) < 1e-9, 'precio base: por unidad, sin IVA');
  assert.deepEqual([sh.valor(r1, m['Precio con IVA']), sh.valor(r1, m['Matrícula'])], [400, '2500FGJ'], 'columnas normales: se queda lo escrito');
  assert.ok(!sh.cell(r1, m['Matrícula']).f && !sh.cell(r1, m['Precio con IVA']).f);
  assert.ok(!e.log.toasts.some(t => /se rellena sola/.test(t)), 'sin el aviso de columna automática');
  assert.equal(sh.valor(r1, m['Proveedor']), 'Otros', 'pieza a mano: Otros por defecto');
  const alb = filas(e, 'Albaranes').find(a => a['Nº albarán'] === 'M-0001');
  assert.ok(alb, 'albarán creado');
  assert.deepEqual([alb['Proveedor'], alb['Matrícula'], alb['Nº trabajo']], ['Otros', '2500FGJ', '0FGJ-1'], 'trabajo del coche, como un albarán a mano');
  const fa = e.run(`leerTabla_('Albaranes').filas.find(f => f.v['Nº albarán'] === 'M-0001').fila`);
  assert.equal(e.ss.getSheetByName('Albaranes').cell(fa, e.run(`leerTabla_('Albaranes').map['Precio con IVA']`)).f,
    `=ROUND(SUMIFS(Piezas!$${e.run(`letras_('Piezas')['Precio con IVA']`)}:$${e.run(`letras_('Piezas')['Precio con IVA']`)},Piezas!$E:$E,"M-0001"),2)`);
  // El montaje, en el mismo albarán (con su nº, sin matrícula): no crea otro
  const r2 = r1 + 1, antes = filas(e, 'Albaranes').length;
  escribir(r2, { 'Nº albarán': 'M-0001', 'Descripción': 'Montaje y equilibrado', 'Cantidad': 1, 'Precio con IVA': 60.5 });
  assert.equal(filas(e, 'Albaranes').length, antes);
  assert.equal(sh.valor(r2, m['Matrícula']), '2500FGJ', 'la matrícula sale de su albarán');
  assert.ok(Math.abs(sh.valor(r2, m['Precio sin IVA']) - 50) < 1e-9);
  // Otra compra sin nº: M-0002. Un nº que no existe sin matrícula: aviso
  escribir(r2 + 1, { 'Matrícula': '2500FGJ', 'Descripción': 'Escobillas', 'Cantidad': 2, 'Precio con IVA': 24.2 });
  assert.equal(sh.valor(r2 + 1, m['Nº albarán']), 'M-0002');
  escribir(r2 + 2, { 'Nº albarán': 'X-99', 'Descripción': 'Algo', 'Cantidad': 1 });
  assert.match(e.log.toasts.pop(), /X-99 no está en Albaranes/);
  assert.ok(!filas(e, 'Albaranes').some(a => a['Nº albarán'] === 'X-99'));
  // Un albarán que ya existe (escaneado) no se toca aunque se escriba la matrícula en la pieza
  const rm = filas(e, 'Albaranes').find(a => a['Proveedor'] === 'RM' && a['Nº albarán']);
  const n = filas(e, 'Albaranes').length;
  escribir(r2 + 3, { 'Nº albarán': rm['Nº albarán'], 'Matrícula': '1234ABC', 'Descripción': 'Tornillo', 'Cantidad': 1, 'Precio con IVA': 1.21 });
  assert.equal(filas(e, 'Albaranes').length, n);
  assert.equal(filas(e, 'Albaranes').find(a => a['Nº albarán'] === rm['Nº albarán'])['Matrícula'], rm['Matrícula']);
  // Proveedor elegido en la pieza: lo toma el albarán nuevo; cambiarlo en una pieza lo cambia en su albarán y sus otras piezas
  escribir(r2 + 5, { 'Matrícula': '2500FGJ', 'Proveedor': 'RM', 'Descripción': 'Aceite', 'Cantidad': 1, 'Precio con IVA': 12.1 });
  const n3 = sh.valor(r2 + 5, m['Nº albarán']);
  assert.equal(filas(e, 'Albaranes').find(a => a['Nº albarán'] === n3)['Proveedor'], 'RM');
  escribir(r2, { 'Proveedor': 'RM' });
  assert.equal(filas(e, 'Albaranes').find(a => a['Nº albarán'] === 'M-0001')['Proveedor'], 'RM');
  assert.equal(sh.valor(r1, m['Proveedor']), 'RM', 'las otras piezas del albarán también');
  escribir(r2, { 'Proveedor': 'Otros' });
  assert.equal(sh.valor(r1, m['Proveedor']), 'Otros');
  // Con precio base (y cantidad y descuento): los precios descontados se rellenan solos, y se rehacen al cambiar el descuento
  const r3 = r2 + 4;
  escribir(r3, { 'Nº albarán': 'M-0001', 'Descripción': 'Válvulas', 'Cantidad': 4, 'Precio base': 5 });
  assert.deepEqual([sh.valor(r3, m['Precio sin IVA']), sh.valor(r3, m['Precio con IVA'])], [20, 24.2]);
  escribir(r3, { 'Dto': 0.25 });
  assert.deepEqual([sh.valor(r3, m['Precio sin IVA']), sh.valor(r3, m['Precio con IVA'])], [15, 18.15]);
  escribir(r3, { 'Precio con IVA': '12,10 €' });
  assert.equal(sh.valor(r3, m['Precio sin IVA']), 10, 'lo escrito (o pegado, con €) a mano manda');
  assert.ok(Math.abs(sh.valor(r3, m['Precio base']) - 10 / 4 / 0.75) < 1e-9, 'precio base sin IVA por unidad, antes del Dto');
  assert.equal(sh.valor(r3, m['Precio con IVA']), 12.1, 'queda como número');
  // Precio unitario con IVA: rellena el con IVA de la línea, el sin IVA y el precio base; la cantidad lo multiplica
  const r4 = r2 + 6;
  escribir(r4, { 'Nº albarán': 'M-0001', 'Descripción': 'Tapacubos', 'Cantidad': 4, 'Precio unitario con IVA': 12.1 });
  assert.equal(sh.valor(r4, m['Precio con IVA']), 48.4);
  assert.ok(Math.abs(sh.valor(r4, m['Precio sin IVA']) - 40) < 1e-9 && Math.abs(sh.valor(r4, m['Precio base']) - 10) < 1e-9);
  escribir(r4, { 'Cantidad': 2 });
  assert.deepEqual([sh.valor(r4, m['Precio con IVA']), sh.valor(r4, m['Precio unitario con IVA'])], [24.2, 12.1], 'otra cantidad: mismo precio por unidad');
  assert.equal(sh.valor(r1, m['Precio unitario con IVA']), 100, 'ruedas: 400 € entre 4');
  // Presupuesto del trabajo: las piezas con su nombre y su precio por unidad sin IVA
  const num = e.run(`crearPresupuesto_('0FGJ-1')`);
  const ls = filas(e, LD).filter(l => l['Nº documento'] === num);
  const rueda = ls.find(l => l['Concepto'] === 'Neumático Michelin 205/55 R16');
  assert.ok(rueda && rueda['Cantidad'] === 4 && Math.abs(rueda['Precio cliente unitario'] - 82.64) < 0.001);
  assert.ok(ls.some(l => l['Concepto'] === 'Montaje y equilibrado' && l['Precio cliente unitario'] === 50));
  assert.ok(!ls.some(l => /M-0001/.test(l['Concepto'])), 'sin la línea «Recambios (albarán M-0001)»');
  sinErrores(e);
});

test('migración 26.0.0: Piezas gana Fecha; una pieza escrita con la hoja sin actualizar se procesa (albarán, precios, ID)', () => {
  const e = entorno(), pz = e.ss.getSheetByName('Piezas');
  e.run('repararFormulas(); sincronizarPiezas_()');
  const antes = filas(e, 'Piezas');
  // Piezas como en la 25.0.0
  const viejas = ['Mes', 'Reembolso', 'Matrícula', 'Nº albarán', 'Referencia pieza', 'Descripción', 'Marca', 'Cantidad', 'Precio unitario con IVA', 'Precio sin IVA',
    'Precio con IVA', 'Proveedor', 'Avisos', 'Origen', 'Abonada a mano', 'Precio base', 'Dto', 'Fecha reembolso', 'ID'];
  const actual = plano(e.run(`ESQUEMA['Piezas'].cabeceras`)), g = new Map();
  pz.grid.forEach((v, k) => { const [r, c] = k.split(',').map(Number), i = viejas.indexOf(actual[c - 1]); if (i >= 0) g.set(r + ',' + (i + 1), v); });
  pz.grid = g;
  viejas.forEach((h, i) => pz.put(1, i + 1, h));
  // Pieza escrita a mano antes de que la hoja se pusiera al día: el código nuevo editaba con la columna Mes que no estaba
  const r = antes.length + 2, col = h => viejas.indexOf(h) + 1;
  [['Matrícula', '2500FGJ'], ['Descripción', 'Whatercooler'], ['Cantidad', 1], ['Precio unitario con IVA', 242], ['Proveedor', 'Otros']].forEach(([h, v]) => pz.put(r, col(h), v));
  e.run(`PropertiesService.getScriptProperties().setProperty('VERSION_HOJA', '25.0.0'); reiniciarCaches_()`);
  e.ctx.__r = pz.getRange(r, col('Precio unitario con IVA')); e.run('alEditar({ range: __r })');
  sinErrores(e);
  assert.equal(e.run(`PropertiesService.getScriptProperties().getProperty('VERSION_HOJA')`), e.run('VERSION'), 'al editar, la hoja se pone al día antes');
  assert.deepEqual(plano(e.run(`leerTabla_('Piezas').valores[0]`)), actual);
  const despues = filas(e, 'Piezas');
  const sinFecha = x => Object.assign({}, x, { 'Fecha': '', 'Fecha reembolso': '' });  // Abonos pone la de solicitud a las pedidas sin ella
  assert.deepEqual(despues.slice(0, antes.length).map(sinFecha), antes.map(sinFecha), 'cada dato bajo su cabecera');
  const fechas = plano(e.run(`(() => { const a = datosAlbaranes_(); return leerTabla_('Piezas').filas.slice(0, ${antes.length}).map(f => [aISO_(f.v['Fecha']), a[normAlbaran(f.v['Nº albarán'])].fecha, f.v['Mes']]); })()`));
  assert.ok(fechas.every(([f, alb, mes]) => f && f === alb && mes === 'nov'), 'Fecha: la de su albarán; Mes: el de la fecha');
  const nueva = despues[antes.length];
  assert.equal(nueva['Nº albarán'], 'M-0001', 'su albarán');
  assert.ok(filas(e, 'Albaranes').some(x => x['Nº albarán'] === 'M-0001' && x['Proveedor'] === 'Otros'));
  assert.ok(Math.abs(nueva['Precio sin IVA'] - 200) < 1e-9 && nueva['Precio con IVA'] === 242, 'precios desde el unitario con IVA');
  assert.ok(nueva['ID'] !== '' && e.run(`aISO_(leerTabla_('Piezas').filas[${antes.length}].v['Fecha'])`) === e.run('hoyISO_()'), 'ID y fecha de hoy');
  // Una casilla FALSE colada en Mes y Fecha (al insertar las columnas junto a Reembolso) se vacía: Fecha exige una fecha
  const m = plano(e.run(`leerTabla_('Piezas').map`)), rr = antes.length + 3;
  [['Mes', false], ['Fecha', false], ['Nº albarán', 'NOESTA'], ['Descripción', 'Suelta']].forEach(([h, v]) => pz.put(rr, m[h], v));
  e.run('sincronizarPiezas_()');
  assert.deepEqual([pz.valor(rr, m['Mes']), pz.valor(rr, m['Fecha'])], ['', '']);
});

test('hoja en español: fórmulas con ";"', () => {
  const e = entorno('es_ES');
  e.run(`crearPresupuesto_('0FGJ-1')`);
  assert.equal(e.ss.getSheetByName('Presupuestos').cell(2, 8).f, "=ROUND(SUMIFS('Líneas documento'!$F$4:$F;'Líneas documento'!$A$4:$A;A2);2)");
  assert.equal(e.ss.getSheetByName(LD).cell(2, 2).f, '=ROUND(SUMIFS($E$4:$E;$A$4:$A;$E$2);2)');
  assert.equal(e.ss.getSheetByName(LD).cell(4, 6).f, '=IF(OR(C4="";D4="");"";IFERROR(ROUND(C4*D4*(1+IVA);2);""))');
  assert.equal(e.ss.getSheetByName(LD).cell(4, 5).f, '=IF(OR(C4="";D4="");"";IFERROR(ROUND(C4*D4;2);""))');
});

test('Líneas documento de antes de la 14.2.0 (cabecera en la fila 1): baja a la fila 3 y gana los totales encima', () => {
  const e = entorno(), sh = e.ss.getSheetByName(LD);
  const num = e.run(`crearPresupuesto_('0FGJ-1')`);
  sh.deleteRows(1, 2);
  assert.equal(sh.valor(1, 1), 'Nº documento');
  e.run('reiniciarCaches_(); repararFormulas()');
  assert.equal(sh.valor(3, 1), 'Nº documento');
  assert.equal(sh.valor(1, 4), 'Total con IVA');
  assert.equal(filas(e, LD).filter(l => l['Nº documento'] === num).length, 4);
  assert.match(sh.cell(4, 6).f, /ROUND\(C4\*D4\*\(1\+IVA\),2\)/);
  assert.equal(doc(e, num)['Nº'], num);
  sinErrores(e);
});
