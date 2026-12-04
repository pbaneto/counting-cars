/**
 * Presupuestos, facturas y clientes. Datos inventados que reproducen un caso real de noviembre: un trabajo con varios
 * albaranes, dos piezas devueltas (Reembolso) y un albarán que sólo tiene la pieza devuelta.
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const path = require('path');
const fs = require('fs');
const vm = require('vm');
const { crearEntorno } = require('./gas-mock');

// ---- Lógica pura (Logic.js + Plantilla.js en un contexto, como en Apps Script) ----
const L = (() => {
  const c = {}; vm.createContext(c);
  ['Logic', 'Plantilla'].forEach(n => vm.runInContext(fs.readFileSync(path.join(__dirname, '..', 'src', n + '.js'), 'utf8'), c));
  return c;
})();

test('numeración: correlativa por serie y año, sin huecos', () => {
  assert.equal(L.siguienteNumeroDoc('F', 2026, []), 'F-2026-0001');
  assert.equal(L.siguienteNumeroDoc('F', 2026, ['F-2026-0001', 'F-2026-0007', 'P-2026-0020', 'F-2025-0099', '']), 'F-2026-0008');
  assert.equal(L.siguienteNumeroDoc('F', 2027, ['F-2026-0008']), 'F-2027-0001', 'año nuevo: vuelve a empezar');
  assert.equal(L.siguienteNumeroDoc('P', '2026', ['F-2026-0003']), 'P-2026-0001', 'otra serie no cuenta');
});

test('importes: cantidad × precio × (1 − dto) e IVA redondeado una vez sobre la base', () => {
  assert.equal(L.importeLinea({ cantidad: 2, precio: 21.85, dto: '' }), 43.7);
  assert.equal(L.importeLinea({ cantidad: 1, precio: 100, dto: 0.25 }), 75);
  assert.equal(L.importeLinea({ cantidad: 1, precio: 100, dto: '25%' }), 75);
  assert.equal(L.importeLinea({ cantidad: '2,5', precio: '45', dto: '' }), 112.5);
  assert.equal(L.importeLinea({ cantidad: '', precio: 10 }), 0);
  const t = L.totalesDocumento([{ cantidad: 1, precio: 36.01 }, { cantidad: 2, precio: 21.85 }, { cantidad: 2.5, precio: 45 }], 0.21);
  assert.deepEqual({ ...t }, { base: 192.21, iva: 40.36, total: 232.57 });
});

test('líneas del presupuesto: sin piezas devueltas, PVP o coste + margen, albaranes sin desglose y mano de obra', () => {
  const piezas = [
    { id: 1, referencia: 'R1', descripcion: 'FILTRO', cantidad: 2, precioBase: 21.85, costeSinIva: 24.04, reembolso: false },
    { id: 2, referencia: 'R2', descripcion: 'VARILLA', cantidad: 1, precioBase: 30.58, costeSinIva: 16.82, reembolso: true },
  ];
  const pvp = L.lineasPresupuesto({ piezas, albaranesSinPiezas: [{ albaran: '900', proveedor: 'Otros', precioConIva: 121 }], margen: '', precioHora: 40, iva: 0.21 });
  assert.deepEqual(JSON.parse(JSON.stringify(pvp.map(l => [l.tipo, l.concepto, l.cantidad, l.precio, l.idPieza]))), [
    ['Pieza', 'FILTRO', 2, 21.85, 1],
    ['Pieza', 'Recambios (albarán 900, Otros)', 1, 100, ''],
    ['Mano de obra', 'Mano de obra', 1, 40, ''],
  ]);
  const margen = L.lineasPresupuesto({ piezas, margen: 0.3, precioHora: 0, iva: 0.21 });
  assert.equal(margen[0].precio, 15.63, 'coste 24,04 / 2 unidades × 1,30');
});

test('clientes nuevos desde Coches: sin repetir ni vacíos, y sin tocar los que ya están', () => {
  assert.deepEqual([...L.clientesNuevos(['Ana', 'Luis ', '', null, 'Ana', 'Marta'], ['Luis'])], ['Ana', 'Marta']);
});

test('plantilla: escapa el HTML y formatea en español', () => {
  const html = L.htmlDocumento({ tipo: 'Factura', num: 'F-2026-0001', fecha: '2026-11-04', presupuesto: 'P-2026-0003', taller: { nombre: 'Taller <X>', nif: 'B1', iban: 'ES00' },
    cliente: { fiscal: 'Ana & Co', nif: '1Z' }, matricula: '1234ABC', coche: 'Mini', lineas: [{ concepto: 'Pieza', cantidad: 1, precio: 1234.5 }],
    totales: { base: 1234.5, iva: 259.25, total: 1493.75 }, ivaPct: 0.21 });
  assert.match(html, /FACTURA/);
  assert.match(html, /Taller &lt;X&gt;/);
  assert.match(html, /Ana &amp; Co/);
  assert.match(html, /04\/11\/2026/);
  assert.match(html, /1\.493,75 €/);
  assert.match(html, /Pago por transferencia/);
  assert.match(html, /class="iban">ES00</, 'IBAN destacado');
  assert.match(html, /Presupuesto <b>P-2026-0003<\/b>/, 'la factura dice de qué presupuesto sale');
  assert.match(html, /TOTAL A PAGAR/);
  assert.doesNotMatch(html, /display:\s*(flex|grid)/, 'el conversor a PDF de Apps Script no entiende flex ni grid');
});

// ---- Flujos con el simulador de Apps Script ----
const PRIV = path.join(__dirname, 'fixtures-private-docs.js');
fs.writeFileSync(PRIV, `const PRIVATE = { SPREADSHEET_ID: 'SS', CARPETAS: { CARPETA_ENTRADA: 'ENT', CARPETA_PROCESADOS: 'PROC' },
  COCHES: [['2500FGJ','Cliente Uno','BMW e90'],['1234ABC','Cliente Uno','Mini'],['5678DEF','Cliente Dos','Peugeot'],['9999ZZZ','','Sin dueño']],
  PILOTO: { fecha: '2026-09-15', albaranes: [], trabajos: [] },
  RESUMEN: { anio: 2026, mesEnVivo: 9, y2026: Array.from({length:12},()=>[1,2,3,4]), y2025: Array.from({length:12},()=>[1,2,3,4,5,6]), y2024: Array.from({length:12},()=>[1,2,3,4]),
    fijos: { banco: [['A',1]], gastos: [['B',2]] } } };`);
test.after(() => { try { fs.unlinkSync(PRIV); } catch (e) { /* ya borrado */ } });

function entorno(locale) {
  const e = crearEntorno({ privado: true, privadoRuta: PRIV, locale, gemini: () => ({ code: 500, body: '' }) });
  e.run('setup()');
  e.run('cargarDatosIniciales()');
  e.run(`guardarCfg_('TALLER_NOMBRE','Taller'); guardarCfg_('TALLER_NIF','B00000000'); guardarCfg_('TALLER_DIRECCION','C/ Uno 1')`);
  // Trabajo de noviembre con 3 albaranes: el 2º sólo tiene una pieza devuelta; en el 1º también hay una devuelta.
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
    agregarFilas_(leerTabla_('Piezas'), [
      { 'Reembolso': false, 'Nº albarán': '553445', 'Referencia pieza': 'MOTUL105777', 'Descripción': 'GEAR 300 1L', 'Cantidad': 1, 'Precio base': 36.01, 'Precio descontado sin IVA': 18.01, 'ID': 221 },
      { 'Reembolso': false, 'Nº albarán': '553445', 'Referencia pieza': 'MOTUL111133', 'Descripción': 'GEAR POWER 75W80 1L', 'Cantidad': 2, 'Precio base': 21.85, 'Precio descontado sin IVA': 24.04, 'ID': 222 },
      { 'Reembolso': true, 'Nº albarán': '553445', 'Referencia pieza': 'OPSSL105010', 'Descripción': 'VARILLA ESTABILIZADORA', 'Cantidad': 1, 'Precio base': 30.58, 'Precio descontado sin IVA': 33.64, 'ID': 224 },
      { 'Reembolso': true, 'Nº albarán': '58122', 'Referencia pieza': 'OPSSL105010', 'Descripción': 'VARILLA ESTABILIZADORA', 'Cantidad': 1, 'Precio base': 30.58, 'Precio descontado sin IVA': 16.82, 'ID': 307 },
      { 'Reembolso': false, 'Nº albarán': '553468', 'Referencia pieza': 'MEYLEMPJ0198HD', 'Descripción': 'ARTICULACION', 'Cantidad': 1, 'Precio base': 170.74, 'Precio descontado sin IVA': 97.32, 'ID': 225 },
    ]);
  })()`);
  return e;
}
const filas = (e, hoja) => JSON.parse(JSON.stringify(e.run(`leerTabla_(${JSON.stringify(hoja)}).filas.map(f => f.v)`)));

test('setup: pestañas nuevas, clientes desde Coches, desplegable de cliente y ficha', () => {
  const e = entorno();
  const nombres = e.ss.getSheets().map(s => s.name);
  for (const n of ['Clientes', 'Ficha cliente', 'Presupuestos y facturas', 'Líneas documento']) assert.ok(nombres.includes(n), n);
  // cargarDatosIniciales escribe Coches después del setup: el diseño (o una edición en Coches) los sincroniza
  e.run('repararFormulas()');
  assert.deepEqual(filas(e, 'Clientes').map(c => c.Nombre), ['Cliente Uno', 'Cliente Dos']);
  const cli = e.ss.getSheetByName('Clientes');
  assert.match(cli.cell(2, 10).f, /COUNTIF\(Coches!\$B:\$B,A2\)/, 'nº de coches de cada cliente');
  const ficha = e.ss.getSheetByName('Ficha cliente');
  assert.match(ficha.cell(5, 7).f, /FILTER\(Trabajos!/);
  assert.match(ficha.cell(5, 15).f, /FILTER\('Presupuestos y facturas'!/);
  assert.match(ficha.cell(1, 5).f, /SUMIFS\(Trabajos!.*FALSE\)/, 'pendiente de cobro');
  // Volver a aplicar el diseño no duplica clientes y conserva el cliente elegido en la ficha
  ficha.put(1, 2, 'Cliente Dos');
  e.run('repararFormulas()');
  assert.equal(filas(e, 'Clientes').length, 2);
  assert.equal(ficha.valor(1, 2), 'Cliente Dos');
});

test('cliente nuevo escrito en Coches se añade a Clientes', () => {
  const e = entorno();
  const co = e.ss.getSheetByName('Coches');
  const r = filas(e, 'Coches').length + 2;
  co.put(r, 1, '4444bbb'); co.put(r, 2, 'Cliente Tres'); co.put(r, 3, 'Seat');
  e.ctx.__r = co.getRange(r, 1, 1, 3); e.run('alEditar({ range: __r })');
  assert.ok(filas(e, 'Clientes').some(c => c.Nombre === 'Cliente Tres'));
  assert.ok(e.log.toasts.some(t => /cliente\(s\) nuevo/.test(t)));
});

test('presupuesto de un trabajo de noviembre: piezas no devueltas + mano de obra, totales por fórmula', () => {
  const e = entorno();
  const num = e.run(`crearPresupuesto_({ trabajo: '0fgj-1' })`);
  assert.equal(num, 'P-2026-0001'.replace('2026', e.run('hoyISO_()').slice(0, 4)));
  const lin = filas(e, 'Líneas documento');
  assert.deepEqual(lin.map(l => [l['Concepto'], l['Cantidad'], l['Precio'], l['ID pieza']]), [
    ['GEAR 300 1L', 1, 36.01, 221], ['GEAR POWER 75W80 1L', 2, 21.85, 222], ['ARTICULACION', 1, 170.74, 225], ['Mano de obra', 1, 0, ''],
  ], 'las dos varillas devueltas (224, 307) no se cobran y el albarán 58122 no aporta nada');
  const ld = e.ss.getSheetByName('Líneas documento');
  assert.match(ld.cell(2, 8).f, /^=IF\(OR\(E2="",F2=""\),"",ROUND\(E2\*F2\*\(1-N\(G2\)\),2\)\)$/);
  const doc = filas(e, 'Presupuestos y facturas')[0];
  assert.deepEqual([doc['Tipo'], doc['Cliente'], doc['Matrícula'], doc['Nº trabajo'], doc['Estado']], ['Presupuesto', 'Cliente Uno', '2500FGJ', '0FGJ-1', 'Borrador']);
  const ds = e.ss.getSheetByName('Presupuestos y facturas');
  assert.match(ds.cell(2, 7).f, /SUMIFS\('Líneas documento'!\$H:\$H,'Líneas documento'!\$A:\$A,B2\)/);
  // Albarán "Otros" sin desglose de piezas: una línea con su importe sin IVA
  e.run(`crearPresupuesto_({ trabajo: '6DEF-1' })`);
  assert.ok(filas(e, 'Líneas documento').some(l => l['Concepto'] === 'Recambios (albarán s/n, Otros)' && l['Precio'] === 50));
  // Coche sin cliente: error claro
  assert.throws(() => e.run(`crearPresupuesto_({ matricula: '9999ZZZ' })`), /no tiene cliente/);
});

test('PDF del presupuesto en Taller/Presupuestos/<año>; regenerarlo manda el anterior a la papelera', () => {
  const e = entorno();
  const num = e.run(`crearPresupuesto_({ trabajo: '0FGJ-1' })`);
  const r1 = e.run(`generarPdfDocumento_('${num}')`);
  const anio = e.run('hoyISO_()').slice(0, 4);
  assert.equal(r1.ruta, `Taller/Presupuestos/${anio}`);
  assert.deepEqual({ ...r1.totales }, { base: 250.45, iva: 52.59, total: 303.04 });
  const doc = filas(e, 'Presupuestos y facturas')[0];
  assert.equal(doc['Estado'], 'Enviado');
  assert.match(doc['Enlace PDF'], /drive\.google\.com\/file\/d\//);
  const taller = Object.values(e.carpetas).find(c => c.nombre === 'Taller');
  assert.ok(taller, 'crea la carpeta Taller si no existe');
  e.run(`generarPdfDocumento_('${num}')`);
  const pdfs = Object.values(e.archivos).filter(a => a.nombre && a.nombre.startsWith(num));
  assert.equal(pdfs.length, 2);
  assert.equal(pdfs.filter(a => a.papelera).length, 1, 'el PDF anterior va a la papelera');
  // La carpeta Facturas/Presupuestos se busca una vez y su ID se guarda en Config
  assert.ok(filas(e, 'Config').find(c => c.Clave === 'CARPETA_PRESUPUESTOS').Valor);
});

test('usa la carpeta Taller que ya existe en Drive', () => {
  const e = entorno();
  const taller = e.carpetas.PADRE.createFolder('Taller'), facturas = taller.createFolder('Facturas');
  const num = e.run(`crearPresupuesto_({ trabajo: '0FGJ-1' })`);
  const r = e.run(`emitirFactura_('${num}')`);
  const anio = e.run('hoyISO_()').slice(0, 4);
  assert.equal(r.ruta, `Taller/Facturas/${anio}`);
  assert.equal(Object.values(e.carpetas).filter(c => c.nombre === 'Taller').length, 1, 'no crea otra carpeta Taller');
  const delAnio = facturas.subcarpetas.find(c => c.nombre === anio);
  assert.ok(delAnio && delAnio.ficheros.some(f => f.nombre.startsWith(r.num)), 'PDF en Taller/Facturas/<año>');
});

test('emitir factura: nº correlativo, valores fijos, datos del cliente copiados, total en Trabajos y sin repetir', () => {
  const e = entorno();
  e.run('repararFormulas()');
  const cli = e.ss.getSheetByName('Clientes');
  cli.put(2, 2, 'Cliente Uno S.L.'); cli.put(2, 3, 'B12345678'); cli.put(2, 6, 'C/ Mayor 1'); cli.put(2, 7, '28001'); cli.put(2, 8, 'Madrid');
  const num = e.run(`crearPresupuesto_({ trabajo: '0FGJ-1' })`);
  const r = e.run(`emitirFactura_('${num}')`);
  const anio = e.run('hoyISO_()').slice(0, 4);
  assert.equal(r.num, `F-${anio}-0001`);
  assert.equal(r.total, 303.04);
  const docs = filas(e, 'Presupuestos y facturas');
  const f = docs.find(d => d['Tipo'] === 'Factura'), p = docs.find(d => d['Tipo'] === 'Presupuesto');
  assert.deepEqual([f['Base imponible'], f['IVA'], f['Total'], f['Estado'], f['Presupuesto']], [250.45, 52.59, 303.04, 'Emitida', num], 'valores, no fórmulas');
  assert.deepEqual([f['Nombre fiscal'], f['NIF'], f['Dirección']], ['Cliente Uno S.L.', 'B12345678', 'C/ Mayor 1, 28001 Madrid']);
  assert.equal(f['Avisos'], '');
  assert.deepEqual([p['Estado'], p['Factura']], ['Facturado', r.num]);
  assert.equal(filas(e, 'Líneas documento').filter(l => l['Nº documento'] === r.num).length, 4, 'las líneas se copian a la factura');
  const html = Object.values(e.archivos).find(a => a.nombre && a.nombre.startsWith(r.num)).contenido;
  assert.match(html, /B12345678/); assert.match(html, /Cliente Uno S\.L\./); assert.match(html, /303,04 €/);
  assert.match(html, new RegExp(`Presupuesto <b>${num}</b>`));
  // Total en la columna Factura del trabajo (estaba vacía)
  assert.equal(filas(e, 'Trabajos').find(t => t['Nº trabajo'] === '0FGJ-1')['Factura'], 303.04);
  // Ni otra factura del mismo presupuesto, ni regenerar el PDF de la factura
  assert.throws(() => e.run(`emitirFactura_('${num}')`), /ya se facturó/);
  assert.throws(() => e.run(`emitirFactura_('${r.num}')`), /ya es una factura emitida/);
  assert.throws(() => e.run(`generarPdfDocumento_('${r.num}')`), /no se regenera/);
  // Siguiente factura: siguiente número. El trabajo ya tenía Factura = 300: no se pisa y se avisa
  const num2 = e.run(`crearPresupuesto_({ trabajo: '6DEF-1' })`);
  const r2 = e.run(`emitirFactura_('${num2}')`);
  assert.equal(r2.num, `F-${anio}-0002`);
  assert.match(r2.aviso, /ya tenía otro importe/);
  assert.equal(filas(e, 'Trabajos').find(t => t['Nº trabajo'] === '6DEF-1')['Factura'], 300);
  assert.match(filas(e, 'Presupuestos y facturas').find(d => d['Nº'] === r2.num)['Avisos'], /sin NIF/);
});

test('un presupuesto a 0 € no se factura (y no gasta número)', () => {
  const e = entorno();
  const num = e.run(`crearPresupuesto_({ matricula: '1234ABC' })`);  // sólo mano de obra a 0
  assert.throws(() => e.run(`emitirFactura_('${num}')`), /suma 0 €/);
  assert.equal(filas(e, 'Presupuestos y facturas').filter(d => d['Tipo'] === 'Factura').length, 0);
});

test('menú: presupuesto de la fila seleccionada en Trabajos y emitir desde Líneas documento', () => {
  const e = entorno();
  const trab = e.ss.getSheetByName('Trabajos');
  const fila = e.run(`leerTabla_('Trabajos').filas.find(f => f.v['Nº trabajo'] === '0FGJ-1').fila`);
  trab.getRange(fila, 3).activate();
  e.run('nuevoPresupuesto()');
  const docs = filas(e, 'Presupuestos y facturas');
  assert.equal(docs.length, 1);
  assert.equal(e.ss.getActiveSheet().name, 'Presupuestos y facturas', 'salta al presupuesto creado');
  e.ss.getSheetByName('Líneas documento').getRange(3, 3).activate();
  e.run('emitirFactura()');
  assert.equal(filas(e, 'Presupuestos y facturas').filter(d => d['Tipo'] === 'Factura').length, 1);
  assert.deepEqual(e.log.alerts.filter(a => /Error/.test(a[1] || '')), []);
});

test('fórmulas en formato español (punto y coma)', () => {
  const e = entorno('es_ES');
  e.run(`crearPresupuesto_({ trabajo: '0FGJ-1' })`);
  const ds = e.ss.getSheetByName('Presupuestos y facturas');
  assert.match(ds.cell(2, 7).f, /^=ROUND\(SUMIFS\('Líneas documento'!\$H:\$H;'Líneas documento'!\$A:\$A;B2\);2\)$/);
  assert.match(e.ss.getSheetByName('Líneas documento').cell(2, 8).f, /ROUND\(E2\*F2\*\(1-N\(G2\)\);2\)/);
});
