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
  // Importes e IVA redondeado una vez sobre la base
  assert.equal(L.importeLinea({ cantidad: '2,5', precio: 45, dto: '10%' }), 101.25);
  assert.deepEqual(plano(L.totalesDocumento([{ cantidad: 1, precio: 36.01 }, { cantidad: 2, precio: 21.85 }, { cantidad: 2.5, precio: 45 }], 0.21)),
    { base: 192.21, iva: 40.36, total: 232.57 });
  // Líneas: sin piezas devueltas; PVP o coste + margen; albarán sin desglose; mano de obra
  const piezas = [{ id: 1, descripcion: 'FILTRO', cantidad: 2, precioBase: 21.85, costeSinIva: 24.04 },
    { id: 2, descripcion: 'VARILLA', cantidad: 1, precioBase: 30.58, costeSinIva: 16.82, reembolso: true }];
  const lin = L.lineasPresupuesto({ piezas, albaranesSinPiezas: [{ albaran: '900', proveedor: 'Otros', precioConIva: 121 }], margen: '', precioHora: 40, iva: 0.21 });
  assert.deepEqual(plano(lin.map(l => [l.concepto, l.cantidad, l.precio])), [['FILTRO', 2, 21.85], ['Recambios (albarán 900, Otros)', 1, 100], ['Mano de obra', 1, 40]]);
  assert.equal(L.lineasPresupuesto({ piezas, margen: 0.3, iva: 0.21 })[0].precio, 15.63, 'coste 24,04 / 2 × 1,30');
  // Plantilla: escapa el HTML y formatea en español
  const html = L.htmlDocumento({ tipo: 'Factura', num: 'F-2026-0001', fecha: '2026-11-04', presupuesto: 'P-2026-0003', taller: { nombre: 'Taller <X>', iban: 'ES00' },
    cliente: { fiscal: 'Ana & Co' }, lineas: [{ concepto: 'Pieza', cantidad: 1, precio: 1234.5 }], totales: { base: 1234.5, iva: 259.25, total: 1493.75 }, ivaPct: 0.21 });
  for (const re of [/Taller &lt;X&gt;/, /Ana &amp; Co/, /04\/11\/2026/, /1\.493,75 €/, /TOTAL A PAGAR/, /Presupuesto <b>P-2026-0003<\/b>/, /<b class="iban">ES00<\/b>/]) assert.match(html, re);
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
    const p = (r, alb, ref, desc, cant, pvp, coste, id) => ({ 'Reembolso': r, 'Nº albarán': alb, 'Referencia pieza': ref, 'Descripción': desc, 'Cantidad': cant, 'Precio base': pvp, 'Precio descontado sin IVA': coste, 'ID': id });
    agregarFilas_(leerTabla_('Piezas'), [
      p(false, '553445', 'MOTUL105777', 'GEAR 300 1L', 1, 36.01, 18.01, 221), p(false, '553445', 'MOTUL111133', 'GEAR POWER 75W80 1L', 2, 21.85, 24.04, 222),
      p(true, '553445', 'OPSSL105010', 'VARILLA', 1, 30.58, 33.64, 224), p(true, '58122', 'OPSSL105010', 'VARILLA', 1, 30.58, 16.82, 307),
      p(false, '553468', 'MEYLEMPJ0198HD', 'ARTICULACION', 1, 170.74, 97.32, 225),
    ]);
  })()`);
  return e;
}
const filas = (e, hoja) => plano(e.run(`leerTabla_(${JSON.stringify(hoja)}).filas.map(f => f.v)`));
const doc = (e, num) => filas(e, 'Presupuestos y facturas').find(d => d['Nº'] === num);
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
  assert.match(ficha.cell(5, 15).f, /FILTER\('Presupuestos y facturas'!/);
});

test('presupuesto: piezas no devueltas + mano de obra; PDF en Taller/Presupuestos/<año> y regenerable', () => {
  const e = entorno(), anio = e.run('hoyISO_()').slice(0, 4);
  const num = e.run(`crearPresupuesto_({ trabajo: '0fgj-1' })`);
  assert.equal(num, `P-${anio}-0001`);
  assert.deepEqual(filas(e, LD).map(l => [l['Concepto'], l['Cantidad'], l['Precio']]),
    [['GEAR 300 1L', 1, 36.01], ['GEAR POWER 75W80 1L', 2, 21.85], ['ARTICULACION', 1, 170.74], ['Mano de obra', 1, 0]],
    'las dos varillas devueltas no se cobran');
  assert.match(e.ss.getSheetByName('Presupuestos y facturas').cell(2, 7).f, /SUMIFS\('Líneas documento'!/, 'total de borrador por fórmula');
  // Albarán "Otros" sin desglose: una línea; coche sin cliente: error claro
  e.run(`crearPresupuesto_({ trabajo: '6DEF-1' })`);
  assert.ok(filas(e, LD).some(l => l['Concepto'] === 'Recambios (albarán s/n, Otros)' && l['Precio'] === 50));
  assert.throws(() => e.run(`crearPresupuesto_({ matricula: '9999ZZZ' })`), /no tiene cliente/);
  // PDF: usa la carpeta Taller que ya existe; regenerar manda el anterior a la papelera
  const taller = e.carpetas.PADRE.createFolder('Taller');
  const r = e.run(`generarPdfDocumento_('${num}')`);
  assert.equal(r.ruta, `Taller/Presupuestos/${anio}`);
  assert.equal(Object.values(e.carpetas).filter(c => c.nombre === 'Taller').length, 1);
  assert.deepEqual(plano(r.totales), { base: 250.45, iva: 52.59, total: 303.04 });
  assert.equal(doc(e, num)['Estado'], 'Enviado');
  e.run(`generarPdfDocumento_('${num}')`);
  const pdfs = Object.values(e.archivos).filter(a => a.nombre && a.nombre.startsWith(num));
  assert.deepEqual(pdfs.map(a => !!a.papelera), [true, false]);
  assert.ok(taller.subcarpetas.find(c => c.nombre === 'Presupuestos').subcarpetas.find(c => c.nombre === anio).ficheros.length === 1);
});

test('factura: nº correlativo, valores fijos y datos del cliente, total en Trabajos sin pisar, y sin repetir', () => {
  const e = entorno(), anio = e.run('hoyISO_()').slice(0, 4);
  e.run('repararFormulas()');
  const cli = e.ss.getSheetByName('Clientes');
  cli.put(2, 2, 'Cliente Uno S.L.'); cli.put(2, 3, 'B12345678'); cli.put(2, 6, 'C/ Mayor 1'); cli.put(2, 7, '28001'); cli.put(2, 8, 'Madrid');
  // A 0 € no se factura ni gasta número
  const cero = e.run(`crearPresupuesto_({ matricula: '1234ABC' })`);
  assert.throws(() => e.run(`emitirFactura_('${cero}')`), /suma 0 €/);
  const p1 = e.run(`crearPresupuesto_({ trabajo: '0FGJ-1' })`);
  const r = e.run(`emitirFactura_('${p1}')`);
  assert.equal(r.num, `F-${anio}-0001`);
  const f = doc(e, r.num);
  assert.deepEqual([f['Base imponible'], f['IVA'], f['Total'], f['Estado'], f['Presupuesto'], f['NIF'], f['Dirección'], f['Avisos']],
    [250.45, 52.59, 303.04, 'Emitida', p1, 'B12345678', 'C/ Mayor 1, 28001 Madrid', '']);
  assert.deepEqual([doc(e, p1)['Estado'], doc(e, p1)['Factura']], ['Facturado', r.num]);
  const pdf = Object.values(e.archivos).find(a => a.nombre && a.nombre.startsWith(r.num));
  assert.ok(e.carpetas[pdf.carpeta].nombre === anio && /Cliente Uno S\.L\./.test(pdf.contenido), `PDF en Taller/Facturas/${anio}`);
  assert.equal(filas(e, 'Trabajos').find(t => t['Nº trabajo'] === '0FGJ-1')['Factura'], 303.04);
  assert.throws(() => e.run(`emitirFactura_('${p1}')`), /ya se facturó/);
  assert.throws(() => e.run(`generarPdfDocumento_('${r.num}')`), /no se regenera/);
  // Siguiente: siguiente número; el trabajo ya tenía Factura = 300 y no se pisa
  const r2 = e.run(`emitirFactura_('${e.run(`crearPresupuesto_({ trabajo: '6DEF-1' })`)}')`);
  assert.equal(r2.num, `F-${anio}-0002`);
  assert.match(r2.aviso, /ya tenía otro importe/);
  assert.equal(filas(e, 'Trabajos').find(t => t['Nº trabajo'] === '6DEF-1')['Factura'], 300);
  assert.match(doc(e, r2.num)['Avisos'], /sin NIF/);
});

test('menú y filtro de Líneas documento: nunca se pierden fórmulas en filas ocultas', () => {
  const e = entorno(), sh = e.ss.getSheetByName(LD);
  const criterio = () => plano(sh.getFilter().criterios);
  const visibles = () => filas(e, LD).filter((_, i) => !sh.oculta(i + 2)).map(l => l['Nº documento']);
  const conFormula = num => e.run(`leerTabla_('${LD}').filas.filter(f => f.v['Nº documento'] === '${num}').map(f => f.fila)`).every(r => /^=IF\(OR\(/.test(sh.cell(r, 8).f));
  const porMenu = trabajo => {
    e.ss.getSheetByName('Trabajos').getRange(e.run(`leerTabla_('Trabajos').filas.find(f => f.v['Nº trabajo'] === '${trabajo}').fila`), 3).activate();
    e.run('nuevoPresupuesto()');
    return filas(e, 'Presupuestos y facturas').pop()['Nº'];
  };
  // Un filtro puesto a mano (pequeño y por otra columna) se sustituye por uno sobre toda la tabla
  sh.getRange(1, 1, 3, 3).createFilter().setColumnFilterCriteria(2, { visibles: ['x'] });
  const p1 = porMenu('6DEF-1'), p2 = porMenu('0FGJ-1');  // el 2º se escribe con el filtro del 1º puesto
  assert.deepEqual(criterio(), { 1: { formula: `=OR(TRIM($A2)="${p2}",$A2="")` } });
  assert.deepEqual([sh.getFilter().r, sh.getFilter().nc], [1, 9]);
  assert.deepEqual(visibles(), [p2, p2, p2, p2]);
  assert.equal(filas(e, LD)[sh.activa[0] - 2]['Nº documento'], p2, 'salta a su primera línea');
  assert.ok(conFormula(p1) && conFormula(p2));
  // Línea a mano en la primera fila vacía (visible): recibe su fórmula y el filtro sigue igual
  const r = filas(e, LD).length + 2;
  assert.ok(!sh.oculta(r));
  sh.put(r, 1, p2); sh.put(r, 3, 'Líquido de frenos'); sh.put(r, 5, 1); sh.put(r, 6, 12);
  e.ctx.__r = sh.getRange(r, 1, 1, 6); e.run('alEditar({ range: __r })');
  assert.match(sh.cell(r, 8).f, /ROUND/);
  // Emitir factura con el filtro puesto: sus líneas (ocultas por el filtro) conservan la fórmula
  e.ss.getSheetByName('Presupuestos y facturas').getRange(e.run(`leerTabla_('Presupuestos y facturas').filas.find(f => f.v['Nº'] === '${p2}').fila`), 1).activate();
  e.run('emitirFactura()');
  const fnum = filas(e, 'Presupuestos y facturas').find(d => d['Tipo'] === 'Factura')['Nº'];
  assert.equal(filas(e, LD).filter(l => l['Nº documento'] === fnum).length, 5);
  assert.ok(conFormula(fnum));
  assert.equal(criterio()[1].formula, `=OR(TRIM($A2)="${p2}",$A2="")`, 'el filtro vuelve a estar como estaba');
  // Lo escrito después de mostrar, en la misma ejecución, tampoco se pierde (el criterio se pone al final)
  e.run(`ejecutar_('t', () => { mostrarLineas_('${p1}'); escribirLineas_('OTRO-1', [{ tipo: 'Otro', concepto: 'x', cantidad: 1, precio: 5, dto: '' }]); })`);
  assert.ok(conFormula('OTRO-1'));
  e.run('verTodasLasLineas()');
  assert.deepEqual(criterio(), {});
  sinErrores(e);
});

test('hoja en español: fórmulas y filtro con ";"', () => {
  const e = entorno('es_ES');
  const p = e.run(`crearPresupuesto_({ trabajo: '0FGJ-1' })`);
  e.run(`ejecutar_('t', () => mostrarLineas_('${p}'))`);
  assert.match(e.ss.getSheetByName('Presupuestos y facturas').cell(2, 7).f, /^=ROUND\(SUMIFS\('Líneas documento'!\$H:\$H;'Líneas documento'!\$A:\$A;B2\);2\)$/);
  assert.match(e.ss.getSheetByName(LD).cell(2, 8).f, /ROUND\(E2\*F2\*\(1-N\(G2\)\);2\)/);
  assert.equal(plano(e.ss.getSheetByName(LD).getFilter().criterios)[1].formula, `=OR(TRIM($A2)="${p}";$A2="")`);
});
