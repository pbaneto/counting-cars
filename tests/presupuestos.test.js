/**
 * Presupuestos y facturas (un trabajo = un presupuesto; sus líneas, en Piezas). Datos inventados que reproducen un
 * trabajo real de noviembre: varios albaranes, dos piezas devueltas (Reembolso) y un albarán que sólo tiene la pieza
 * devuelta.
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
  // Precio al cliente de una pieza nueva: su PVP; sin PVP, lo que me cuesta por unidad
  assert.equal(L.precioClienteDefecto({ precioBase: 21.85, costeSinIva: 24.04, cantidad: 2 }), 21.85);
  assert.equal(L.precioClienteDefecto({ precioBase: '', costeSinIva: 20, cantidad: 2 }), 10);
  assert.equal(L.precioClienteDefecto({ precioBase: '', costeSinIva: '' }), '');
  // Solicitud de precio (nº de 15 dígitos) o compra
  assert.equal(L.tipoAlbaran('202600000616843'), 'Solicitud');
  assert.equal(L.tipoAlbaran('553445'), 'Compra');
  assert.equal(L.tipoAlbaran(''), 'Compra');
  // En el presupuesto: con trabajo, sin reembolso, sin «No cobrar» y sin sustituir
  assert.equal(L.enPresupuesto({ trabajo: '0FGJ-1' }), true);
  assert.equal(L.enPresupuesto({ trabajo: '' }), false);
  assert.equal(L.enPresupuesto({ trabajo: '0FGJ-1', reembolso: true }), false);
  assert.equal(L.enPresupuesto({ trabajo: '0FGJ-1', noCobrar: true }), false);
  assert.equal(L.enPresupuesto({ trabajo: '0FGJ-1', sustituida: 12 }), false);
  // Solicitud → compra: por referencia, una a una
  assert.deepEqual(plano(L.emparejarSolicitud([{ id: 1, ref: 'BOSCH F026' }, { id: 2, ref: 'X1' }, { id: 3, ref: 'X1' }], [{ id: 9, ref: 'boschf026' }, { id: 10, ref: 'X1' }, { id: 11, ref: 'NUEVA' }])),
    [[1, 9], [2, 10]]);
  // Lo escrito en la pestaña frente a Piezas
  const piezas = [{ id: 1, concepto: 'FILTRO', cantidad: 2, precio: 21.85, origen: 'Escaneo', en: true },
    { id: 2, concepto: 'VARILLA', cantidad: 1, precio: 30, origen: 'Escaneo', en: true },
    { id: 3, concepto: 'Mano de obra', cantidad: 1, precio: 40, origen: 'Presupuesto', en: true },
    { id: 4, concepto: 'QUITADA', cantidad: 1, precio: 5, origen: 'Escaneo', en: false, noCobrar: true }];
  const plan = L.cambiosPresupuesto([{ id: 1, concepto: 'FILTRO', cantidad: 2, precio: '25' }, { id: '', concepto: 'Líquido', cantidad: 1, precio: 8 },
    { id: 1, concepto: 'FILTRO copiado', cantidad: 1, precio: 1 }, { id: 4, concepto: 'QUITADA', cantidad: 1, precio: 5 }], piezas);
  assert.deepEqual(plano(plan), { cambios: [{ id: 1, precio: '25' }, { id: 4, noCobrar: false }], nuevas: [1, 2], borrar: [3], noCobrar: [2] },
    'precio cambiado; nueva sin id y fila copiada (id repetido); vuelve la quitada; la escrita en el presupuesto se borra y la comprada pasa a «No cobrar»');
  assert.deepEqual(plano(L.cambiosPresupuesto([{ id: 1, concepto: 'FILTRO', cantidad: '2', precio: 21.85 }], piezas.slice(0, 1))), { cambios: [], nuevas: [], borrar: [], noCobrar: [] }, 'sin cambios');
  assert.deepEqual(plano(L.idsDeTexto(' 12, ALB M-0001,,MO ')), ['12', 'ALB M-0001', 'MO']);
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
  e.run(`guardarCfg_('TALLER_NOMBRE','Taller'); guardarCfg_('TALLER_NIF','B00000000'); guardarCfg_('TALLER_DIRECCION','C/ Uno 1'); guardarCfg_('PRECIO_HORA', 40)`);
  e.run(`(() => {
    const d = s => aFecha_(s);
    agregarFilas_(leerTabla_('Trabajos'), [{ 'Nº trabajo': '0FGJ-1', 'Mes': 'nov', 'Quincena': 1, 'Matrícula': '2500FGJ', 'Pagado': false, 'Estado': 'Aceptado' },
                                          { 'Nº trabajo': '6DEF-1', 'Mes': 'nov', 'Quincena': 2, 'Matrícula': '5678DEF', 'Pagado': false, 'Estado': 'Aceptado' }]);
    agregarFilas_(leerTabla_('Albaranes'), [
      { 'Proveedor': 'RM', 'Tipo': 'Compra', 'Matrícula': '2500FGJ', 'Nº trabajo': '0FGJ-1', 'Precio con IVA': 163.02, 'Fecha albarán': d('2026-11-04'), 'Nº albarán': '553445' },
      { 'Proveedor': 'RM', 'Tipo': 'Compra', 'Matrícula': '2500FGJ', 'Nº trabajo': '0FGJ-1', 'Precio con IVA': 20.35, 'Fecha albarán': d('2026-11-06'), 'Nº albarán': '58122' },
      { 'Proveedor': 'RM', 'Tipo': 'Compra', 'Matrícula': '2500FGJ', 'Nº trabajo': '0FGJ-1', 'Precio con IVA': 117.76, 'Fecha albarán': d('2026-11-04'), 'Nº albarán': '553468' },
      { 'Proveedor': 'Otros', 'Tipo': 'Compra', 'Matrícula': '5678DEF', 'Nº trabajo': '6DEF-1', 'Precio con IVA': 60.5, 'Fecha albarán': d('2026-11-20'), 'Nº albarán': '' },
    ]);
    const p = (r, alb, ref, desc, cant, pvp, coste, id) => ({ 'Reembolso': r, 'Nº albarán': alb, 'Referencia pieza': ref, 'Descripción': desc, 'Cantidad': cant, 'Precio base': pvp, 'Precio sin IVA': coste, 'Origen': 'Escaneo', 'ID': id });
    agregarFilas_(leerTabla_('Piezas'), [
      p(false, '553445', 'MOTUL105777', 'GEAR 300 1L', 1, 36.01, 18.01, 221), p(false, '553445', 'MOTUL111133', 'GEAR POWER 75W80 1L', 2, 21.85, 24.04, 222),
      p(true, '553445', 'OPSSL105010', 'VARILLA', 1, 30.58, 33.64, 224), p(true, '58122', 'OPSSL105010', 'VARILLA', 1, 30.58, 16.82, 307),
      p(false, '553468', 'MEYLEMPJ0198HD', 'ARTICULACION', 1, 170.74, 97.32, 225),
    ]);
    sincronizarPiezas_();
  })()`);
  return e;
}
const filas = (e, hoja) => plano(e.run(`leerTabla_(${JSON.stringify(hoja)}).filas.map(f => f.v)`));
const pieza = (e, id) => filas(e, 'Piezas').find(p => String(p['ID']) === String(id));
const trabajo = (e, num) => filas(e, 'Trabajos').find(t => t['Nº trabajo'] === num);
const sinErrores = e => assert.deepEqual(e.log.alerts.filter(a => /Error/.test(a[1] || '')), [], JSON.stringify(e.log.alerts));
const COLS = ['Concepto', 'Cantidad', 'Precio cliente unitario', 'Precio cliente', 'Precio cliente + IVA', 'Mi coste', 'Albarán', 'ID'];
const C = h => COLS.indexOf(h) + 1;
/** Líneas de la pestaña: [concepto, cantidad, precio cliente unitario, id]. */
const lineas = sh => { const out = []; for (let r = 4; r <= sh.getLastRow(); r++) if (sh.valor(r, 1) !== '' || sh.valor(r, 3) !== '') out.push([sh.valor(r, 1), sh.valor(r, 2), sh.valor(r, 3), sh.valor(r, C('ID'))]); return out; };
const editar = (e, sh, r, c, v) => { sh.put(r, c, v); e.ctx.__r = sh.getRange(r, c); e.run('alEditar({ range: __r })'); };

test('Piezas: el nº de trabajo sale de su albarán y el precio al cliente, del PVP', () => {
  const e = entorno();
  assert.deepEqual(filas(e, 'Piezas').map(p => [p['ID'], p['Nº trabajo'], p['Precio cliente unitario']]),
    [[221, '0FGJ-1', 36.01], [222, '0FGJ-1', 21.85], [224, '0FGJ-1', 30.58], [307, '0FGJ-1', 30.58], [225, '0FGJ-1', 170.74]]);
  const f = e.ss.getSheetByName('Piezas').cell(2, e.run(`leerTabla_('Piezas').map['Total cliente']`)).f;
  assert.match(f, /No cobrar|=TRUE/);
  assert.match(e.ss.getSheetByName('Trabajos').cell(5, e.run(`leerTabla_('Trabajos').map['Factura']`)).f, /SUMIFS\('Líneas factura'!.*IF\(.*<>"",.*SUMIFS\(Piezas!/, 'Factura: la factura emitida, lo escrito a mano o el presupuesto');
  assert.match(e.ss.getSheetByName('Trabajos').cell(5, e.run(`leerTabla_('Trabajos').map['Recambios']`)).f, /"<>Solicitud"/, 'las solicitudes no son gasto');
});

test('abrir presupuesto: pestaña con sus piezas no devueltas y la mano de obra; lo escrito se guarda al momento en Piezas', () => {
  const e = entorno();
  e.run(`abrirPestana_('0fgj-1')`);
  const sh = e.ss.getSheetByName('Presupuesto 0FGJ-1');
  assert.ok(sh, 'pestaña «Presupuesto <nº trabajo>»');
  assert.equal(sh.valor(2, 4), '0FGJ-1');
  assert.equal(sh.valor(2, 5), 'Cliente Uno');
  const mo = filas(e, 'Piezas').find(p => p['Origen'] === 'Presupuesto');
  assert.deepEqual([mo['Descripción'], mo['Cantidad'], mo['Precio cliente unitario'], mo['Nº trabajo'], mo['Matrícula']], ['Mano de obra', 1, 40, '0FGJ-1', '2500FGJ']);
  assert.deepEqual(lineas(sh), [['GEAR 300 1L', 1, 36.01, 221], ['GEAR POWER 75W80 1L', 2, 21.85, 222], ['ARTICULACION', 1, 170.74, 225], ['Mano de obra', 1, 40, mo['ID']]],
    'sin las dos varillas devueltas');
  assert.match(sh.cell(3, C('Precio cliente + IVA')).f, /ARRAYFORMULA/);
  // Cambiar precio, concepto y cantidad de una pieza comprada: lo comprado (descripción y cantidad) no se toca
  editar(e, sh, 5, C('Precio cliente unitario'), 25);
  editar(e, sh, 5, C('Concepto'), 'Aceite caja');
  editar(e, sh, 5, C('Cantidad'), 3);
  const p222 = pieza(e, 222);
  assert.deepEqual([p222['Precio cliente unitario'], p222['Concepto cliente'], p222['Cantidad cliente'], p222['Descripción'], p222['Cantidad'], p222['Precio sin IVA']],
    [25, 'Aceite caja', 3, 'GEAR POWER 75W80 1L', 2, 24.04]);
  // Línea nueva: a Piezas (Origen Presupuesto) y su ID de vuelta en la pestaña
  sh.put(8, C('Concepto'), 'Líquido de frenos'); sh.put(8, C('Cantidad'), 1);
  editar(e, sh, 8, C('Precio cliente unitario'), 12);
  const nueva = filas(e, 'Piezas').find(p => p['Descripción'] === 'Líquido de frenos');
  assert.deepEqual([nueva['Origen'], nueva['Nº trabajo'], nueva['Precio cliente unitario']], ['Presupuesto', '0FGJ-1', 12]);
  assert.equal(sh.valor(8, C('ID')), nueva['ID']);
  // Quitar líneas: la pieza comprada se queda en Piezas con «No cobrar»; la escrita en el presupuesto se borra
  [1, 2, 3, C('ID')].forEach(c => sh.put(6, c, ''));
  [1, 2, 3, C('ID')].forEach(c => sh.put(7, c, ''));
  e.ctx.__r = sh.getRange(6, 1, 2, COLS.length); e.run('alEditar({ range: __r })');
  assert.equal(pieza(e, 225)['No cobrar'], true);
  assert.equal(pieza(e, mo['ID']), undefined, 'la mano de obra quitada se borra de Piezas');
  // Ctrl+Z: vuelve con su ID y deja de estar quitada
  sh.put(6, 1, 'ARTICULACION'); sh.put(6, 2, 1); sh.put(6, 3, 170.74); sh.put(6, C('ID'), 225);
  e.ctx.__r = sh.getRange(6, 1, 1, COLS.length); e.run('alEditar({ range: __r })');
  assert.equal(pieza(e, 225)['No cobrar'], false);
  // Notas del panel → Trabajos
  editar(e, sh, 2, 6, 'Válido 15 días');
  assert.equal(trabajo(e, '0FGJ-1')['Notas presupuesto'], 'Válido 15 días');
  // Borrar filas enteras (onChange) también quita la línea
  sh.deleteRow(8);
  e.ss.getActiveSheet = () => sh;
  e.ctx.__e = { changeType: 'REMOVE_ROW', source: e.ss }; e.run('alCambiar(__e)');
  assert.equal(filas(e, 'Piezas').find(p => p['Descripción'] === 'Líquido de frenos')['No cobrar'], true,
    'la última línea escrita en el presupuesto no se borra: se queda con «No cobrar» (marca que el trabajo tiene presupuesto)');
  // Volver a abrir: la misma pestaña, al día, y sin otra mano de obra
  e.run(`abrirPestana_('0FGJ-1')`);
  assert.equal(e.ss.getSheets().filter(x => /^Presupuesto /.test(x.name)).length, 1);
  assert.deepEqual(lineas(sh).map(l => l[0]), ['GEAR 300 1L', 'Aceite caja', 'ARTICULACION']);
  sinErrores(e);
});

test('un albarán que llega con la pestaña abierta aparece en ella; uno sin piezas sale como una línea con su importe', () => {
  const e = entorno();
  e.run(`abrirPestana_('6DEF-1')`);
  const sh = e.ss.getSheetByName('Presupuesto 6DEF-1');
  const alb = filas(e, 'Albaranes').find(a => a['Matrícula'] === '5678DEF');
  assert.equal(alb['Nº albarán'], 'M-0001', 'el albarán sin nº recibe uno para unirle su línea');
  assert.deepEqual(lineas(sh).map(l => l.slice(0, 3)), [['Recambios (albarán M-0001, Otros)', 1, 50], ['Mano de obra', 1, 40]]);
  // Llegan las piezas de ese albarán: su línea sin desglose se quita y salen las piezas
  e.run(`(() => { const t = leerTabla_('Piezas'); agregarFilas_(t, [{ 'Nº albarán': 'M-0001', 'Descripción': 'BOMBILLA', 'Cantidad': 2, 'Precio sin IVA': 50, 'Precio base': 25, 'Origen': 'Manual', 'ID': 900 }]); })()`);
  const p = e.ss.getSheetByName('Piezas');
  e.ctx.__r = p.getRange(p.getLastRow(), 1); e.run('alEditar({ range: __r })');
  assert.deepEqual(lineas(sh).map(l => l.slice(0, 3)), [['BOMBILLA', 2, 25], ['Mano de obra', 1, 40]]);
  assert.ok(!filas(e, 'Piezas').some(x => x['Origen'] === 'Sin desglose'));
  // Un albarán a mano de un trabajo sin presupuesto no crea nada
  const a = e.ss.getSheetByName('Albaranes'), A = h => e.run(`leerTabla_('Albaranes').map['${h}']`);
  a.put(10, A('Matrícula'), '1234ABC'); a.put(10, A('Precio con IVA'), 30);
  e.ctx.__r = a.getRange(10, A('Matrícula'), 1, A('Precio con IVA') - A('Matrícula') + 1); e.run('alEditar({ range: __r })');
  assert.equal(filas(e, 'Piezas').filter(x => x['Origen'] === 'Sin desglose').length, 0);
  sinErrores(e);
});

test('solicitud de precio: trabajo en Presupuesto; al llegar la compra pasa a Aceptado y la pieza comprada sustituye a la pedida, con su precio', () => {
  const e = entorno();
  const a = e.ss.getSheetByName('Albaranes'), A = h => e.run(`leerTabla_('Albaranes').map['${h}']`);
  a.put(10, A('Matrícula'), '1234ABC'); a.put(10, A('Nº albarán'), '202600000616843'); a.put(10, A('Precio con IVA'), 121);
  e.ctx.__r = a.getRange(10, A('Matrícula'), 1, A('Nº albarán') - A('Matrícula') + 1); e.run('alEditar({ range: __r })');
  const sol = filas(e, 'Albaranes').find(x => x['Nº albarán'] === '202600000616843');
  assert.equal(sol['Tipo'], 'Solicitud');
  assert.equal(trabajo(e, sol['Nº trabajo'])['Estado'], 'Presupuesto');
  const num = sol['Nº trabajo'];
  e.run(`agregarFilas_(leerTabla_('Piezas'), [{ 'Nº albarán': '202600000616843', 'Referencia pieza': 'BOSCHF026', 'Descripción': 'FILTRO', 'Cantidad': 1, 'Precio base': 30, 'Precio sin IVA': 20, 'Origen': 'Escaneo', 'ID': 501 }])`);
  e.run(`sincronizarPiezas_()`);
  e.run(`abrirPestana_('${num}')`);
  const sh = e.ss.getSheetByName(`Presupuesto ${num}`);
  editar(e, sh, 4, C('Precio cliente unitario'), 35);
  assert.equal(pieza(e, 501)['Precio cliente unitario'], 35);
  // Llega la compra (mismo trabajo, misma referencia)
  a.put(11, A('Matrícula'), '1234ABC'); a.put(11, A('Nº albarán'), '635310'); a.put(11, A('Precio con IVA'), 24.2);
  e.ctx.__r = a.getRange(11, A('Matrícula'), 1, A('Nº albarán') - A('Matrícula') + 1); e.run('alEditar({ range: __r })');
  assert.equal(filas(e, 'Albaranes').find(x => x['Nº albarán'] === '635310')['Nº trabajo'], num, 'va al trabajo abierto del coche');
  assert.equal(trabajo(e, num)['Estado'], 'Aceptado');
  e.run(`agregarFilas_(leerTabla_('Piezas'), [{ 'Nº albarán': '635310', 'Referencia pieza': 'BOSCH F026', 'Descripción': 'FILTRO BOSCH', 'Cantidad': 1, 'Precio base': 30, 'Precio sin IVA': 20, 'Origen': 'Escaneo', 'ID': 900 }])`);
  const p = e.ss.getSheetByName('Piezas');
  e.ctx.__r = p.getRange(p.getLastRow(), 1); e.run('alEditar({ range: __r })');
  assert.equal(pieza(e, 501)['Sustituida por'], 900);
  assert.equal(pieza(e, 900)['Precio cliente unitario'], 35, 'se cobra lo que se puso en la solicitud');
  assert.deepEqual(lineas(sh).map(l => [l[0], l[2]]), [['FILTRO BOSCH', 35], ['Mano de obra', 40]]);
  assert.equal(e.run(`informeAbonos ? piezasParaAbonos_(leerTabla_('Piezas'), leerTabla_('Albaranes'), {}).map(x => x.id).join() : ''`), '221,222,224,307,225,900', 'en Abonos sólo lo comprado');
  sinErrores(e);
});

test('PDF del presupuesto: nº la primera vez, en Taller/Presupuestos/<año>; después se rehace el mismo archivo', () => {
  const e = entorno(), anio = e.run('hoyISO_()').slice(0, 4);
  const taller = e.carpetas.PADRE.createFolder('Taller');
  e.run(`abrirPestana_('0FGJ-1')`);
  const r = e.run(`pdfPresupuesto_('0FGJ-1')`);
  assert.equal(r.num, `P-${anio}-0001`);
  assert.equal(r.ruta, `Taller/Presupuestos/${anio}`);
  assert.equal(r.total, round2(303.05 + 48.4));
  const t = trabajo(e, '0FGJ-1');
  assert.equal(t['Presupuesto'], r.num);
  assert.equal(t['Enlace presupuesto'], r.url);
  const sh = e.ss.getSheetByName('Presupuesto 0FGJ-1');
  editar(e, sh, 4, C('Precio cliente unitario'), 40);
  const r2 = e.run(`pdfPresupuesto_('0FGJ-1')`);
  assert.equal(r2.num, r.num, 'mismo nº');
  const pdfs = Object.values(e.archivos).filter(a => a.nombre && a.nombre.startsWith(r.num));
  assert.deepEqual(pdfs.map(a => [!!a.papelera, a.versiones]), [[false, 2]], 'un solo archivo, sobrescrito');
  assert.match(pdfs[0].contenido, /40,00 €/);
  assert.equal(Object.values(e.carpetas).filter(c => c.nombre === 'Taller').length, 1);
  assert.ok(taller.subcarpetas.find(c => c.nombre === 'Presupuestos'));
  // Otro trabajo: el nº siguiente, aunque el primero se borre de Trabajos (nunca se reutiliza)
  e.run(`abrirPestana_('6DEF-1')`);
  assert.equal(e.run(`pdfPresupuesto_('6DEF-1')`).num, `P-${anio}-0002`);
  sinErrores(e);
});
function round2(x) { return Math.round(x * 100) / 100; }

test('factura: nº correlativo, líneas copiadas en «Líneas factura», Trabajos con su nº y su PDF; anular la deja Anulada y el trabajo vuelve a su presupuesto', () => {
  const e = entorno(), anio = e.run('hoyISO_()').slice(0, 4);
  e.run('sincronizarClientes_()');
  const cli = e.ss.getSheetByName('Clientes');
  cli.put(2, 2, 'Cliente Uno S.L.'); cli.put(2, 3, 'B12345678'); cli.put(2, 6, 'C/ Mayor 1'); cli.put(2, 7, '28001'); cli.put(2, 8, 'Madrid');
  // A 0 € no se factura ni gasta número
  e.run(`agregarFilas_(leerTabla_('Trabajos'), [{ 'Nº trabajo': '4ABC-1', 'Mes': 'nov', 'Quincena': 2, 'Matrícula': '1234ABC', 'Pagado': false, 'Estado': 'Aceptado' }])`);
  e.run(`guardarCfg_('PRECIO_HORA', 0)`);
  e.run(`abrirPestana_('4ABC-1')`);
  assert.throws(() => e.run(`emitirFactura_('4ABC-1')`), /suma 0 €/);
  const r = e.run(`emitirFactura_('0FGJ-1')`);
  assert.equal(r.num, `F-${anio}-0001`);
  assert.equal(r.total, 303.05);
  const lf = filas(e, 'Líneas factura');
  assert.deepEqual(lf.map(l => [l['Nº factura'], l['Nº trabajo'], l['Matrícula'], l['Cliente'], l['Concepto'], l['Cantidad'], l['Precio unitario'], l['Base'], l['IVA'], l['Total'], l['Estado'], l['ID pieza']]),
    [[r.num, '0FGJ-1', '2500FGJ', 'Cliente Uno', 'GEAR 300 1L', 1, 36.01, 36.01, 7.56, 43.57, '', 221],
     [r.num, '0FGJ-1', '2500FGJ', 'Cliente Uno', 'GEAR POWER 75W80 1L', 2, 21.85, 43.7, 9.18, 52.88, '', 222],
     [r.num, '0FGJ-1', '2500FGJ', 'Cliente Uno', 'ARTICULACION', 1, 170.74, 170.74, 35.86, 206.6, '', 225]]);
  const t = trabajo(e, '0FGJ-1');
  assert.deepEqual([t['Nº factura'], t['Enlace factura'] === r.url, t['Estado']], [r.num, true, 'Aceptado']);
  const pdf = Object.values(e.archivos).find(a => a.nombre && a.nombre.startsWith(r.num));
  assert.ok(e.carpetas[pdf.carpeta].nombre === anio && /Cliente Uno S\.L\./.test(pdf.contenido), `PDF en Taller/Facturas/${anio}`);
  assert.throws(() => e.run(`emitirFactura_('0FGJ-1')`), /ya está facturado/);
  assert.throws(() => e.run(`abrirPestana_('0FGJ-1')`), /ya está facturado/);
  // Anular: líneas Anulada (no se borran: la numeración no tiene huecos), PDF a la papelera, el trabajo sin factura
  e.run(`anularFactura_('${r.num}', true)`);
  assert.ok(filas(e, 'Líneas factura').every(l => l['Estado'] === 'Anulada'));
  assert.equal(pdf.papelera, true);
  assert.equal(trabajo(e, '0FGJ-1')['Nº factura'], '');
  assert.throws(() => e.run(`anularFactura_('${r.num}', true)`), /ya está anulada/);
  // Se vuelve a emitir: el nº siguiente
  assert.equal(e.run(`emitirFactura_('0FGJ-1')`).num, `F-${anio}-0002`);
  sinErrores(e);
});

test('Factura escrita a mano en Trabajos: pasa a «Factura a mano» y vuelve la fórmula; borrarla vuelve al presupuesto', () => {
  const e = entorno();
  const sh = e.ss.getSheetByName('Trabajos'), T = h => e.run(`leerTabla_('Trabajos').map['${h}']`);
  const fila = e.run(`leerTabla_('Trabajos').filas.find(f => f.v['Nº trabajo'] === '0FGJ-1').fila`);
  const formula = sh.cell(fila, T('Factura')).f;
  editar(e, sh, fila, T('Factura'), 450);
  assert.equal(sh.valor(fila, T('Factura a mano')), 450);
  assert.equal(sh.cell(fila, T('Factura')).f, formula);
  editar(e, sh, fila, T('Factura'), '');
  assert.equal(sh.valor(fila, T('Factura a mano')), '');
});

test('migración 32.0.0: archiva las pestañas viejas sin borrar nada; presupuestos a Piezas y facturas a «Líneas factura» (las cortadas, Anuladas)', () => {
  const e = entorno();
  e.run(`agregarFilas_(leerTabla_('Trabajos'), [{ 'Nº trabajo': '4ABC-1', 'Mes': 'dic', 'Quincena': 1, 'Matrícula': '1234ABC', 'Pagado': false }])`);
  const T = h => e.run(`leerTabla_('Trabajos').map['${h}']`), trab = e.ss.getSheetByName('Trabajos');
  const filaT = n => e.run(`leerTabla_('Trabajos').filas.find(f => f.v['Nº trabajo'] === '${n}').fila`);
  trab.put(filaT('0FGJ-1'), T('Factura'), 303.05);   // lo que escribía la versión anterior
  trab.put(filaT('6DEF-1'), T('Factura'), 90);       // escrito a mano, sin presupuesto
  trab.put(filaT('4ABC-1'), T('Factura'), 100);      // = su presupuesto abierto
  const hoja = (n, cab, filas) => { const s = e.ss.insertSheet(n); s.getRange(1, 1, 1, cab.length).setValues([cab]); filas.forEach((f, i) => f.forEach((v, c) => s.put(i + 2, c + 1, v))); return s; };
  hoja('Presupuestos', ['Nº', 'Fecha', 'Cliente', 'Matrícula', 'Nº trabajo', 'Mes trabajo', 'Base imponible', 'IVA', 'Total', 'Estado', 'Ver PDF', 'Factura', 'Avisos', 'Notas', 'Enlace PDF', 'IDs incluidos'], [
    ['P-2026-0001', '', '', '2500FGJ', '0FGJ-1', '', 250.45, 52.6, 303.05, 'Facturado', '', 'F-2026-0001', '', '', 'https://drive.google.com/file/d/PP1/view', '221, 222, 225, MO'],
    ['P-2026-0002', '', '', '1234ABC', '4ABC-1', '', 0, 0, 100, 'Abierto', '', '', '', 'Notas viejas', 'https://drive.google.com/file/d/PP2/view', '9, MO'],
  ]);
  hoja('Facturas', ['Nº', 'Fecha', 'Cliente', 'Matrícula', 'Nº trabajo', 'Base imponible', 'IVA', 'Total', 'Ver PDF', 'Presupuesto', 'Estado', 'Avisos', 'Nombre fiscal', 'NIF', 'Dirección', 'Enlace PDF'], [
    ['F-2026-0001', e.run(`aFecha_('2026-12-04')`), 'Cliente Uno', '2500FGJ', '0FGJ-1', 250.45, 52.6, 303.05, '', 'P-2026-0001', '', '', '', '', '', 'https://drive.google.com/file/d/FF1/view'],
    ['F-2026-0003', e.run(`aFecha_('2026-12-05')`), 'Cliente Uno', '1234ABC', '4ABC-1', 10, 2.1, 12.1, '', 'P-2026-0002', 'Anulada', '', '', '', '', 'https://drive.google.com/file/d/FF3/view'],
  ]);
  const ld = hoja('Líneas documento', ['Nº documento', 'Concepto', 'Cantidad', 'Precio cliente unitario', 'Precio cliente', 'Precio cliente + IVA', 'Mi precio', 'Mi precio + IVA', 'ID pieza'], [
    ['F-2026-0001', 'GEAR 300 1L', 1, 36.01, '', '', '', '', 221], ['F-2026-0001', 'GEAR POWER', 2, 21.85, '', '', '', '', 222], ['F-2026-0001', 'ARTICULACION', 1, 170.74, '', '', '', '', 225],
    ['F-2026-0001', 'Mano de obra', 1, 0, '', '', '', '', 'MO'],
    ['F-2026-0002', 'GEAR 300 1L', 1, 50, '', '', '', '', 221],
    ['F-2026-0003', 'Pieza', 1, 10, '', '', '', '', ''],
    ['P-2026-0002', 'Mano de obra', 2, 41.32, '', '', '', '', 'MO'], ['P-2026-0002', 'Pieza que ya no está', 1, 0, '', '', '', '', 9],
  ]);
  const pdfCortada = e.mkFile('PDFF2', 'F-2026-0002 Cliente Uno 2500FGJ.pdf', 'application/pdf', 'PADRE');
  pdfCortada.creado = new Date(2026, 11, 10);
  e.props.VERSION_HOJA = '31.0.1';
  e.run('actualizarHoja()');
  sinErrores(e);
  // Archivadas: otro nombre y ocultas, con todo lo que tenían
  for (const n of ['Presupuestos (archivo)', 'Facturas (archivo)', 'Líneas documento (archivo)']) assert.ok(e.ss.getSheetByName(n).oculto, n);
  assert.equal(ld.getLastRow(), 9, 'Líneas documento no pierde ninguna línea');
  assert.equal(e.ss.getSheetByName('Presupuestos'), null);
  // Trabajos
  const t0 = trabajo(e, '0FGJ-1'), t4 = trabajo(e, '4ABC-1'), t6 = trabajo(e, '6DEF-1');
  assert.deepEqual([t0['Nº factura'], t0['Enlace factura'], t0['Presupuesto'], t0['Factura a mano']], ['F-2026-0001', 'https://drive.google.com/file/d/FF1/view', 'P-2026-0001', '']);
  assert.deepEqual([t4['Nº factura'], t4['Presupuesto'], t4['Notas presupuesto'], t4['Factura a mano']], ['', 'P-2026-0002', 'Notas viejas', ''], 'factura anulada: vuelve a su presupuesto');
  assert.deepEqual([t6['Presupuesto'], t6['Factura a mano']], ['', 90], 'lo escrito a mano se conserva');
  assert.ok([t0, t4, t6].every(t => t['Estado'] === 'Aceptado'));
  // Piezas: el presupuesto abierto (mano de obra 2 h) como líneas escritas en él
  const escritas = filas(e, 'Piezas').filter(p => p['Origen'] === 'Presupuesto').map(p => [p['Nº trabajo'], p['Descripción'], p['Cantidad'], p['Precio cliente unitario']]).sort();
  assert.deepEqual(escritas, [['0FGJ-1', 'Mano de obra', 1, 0], ['4ABC-1', 'Mano de obra', 2, 41.32], ['4ABC-1', 'Pieza que ya no está', 1, 0]]);
  assert.equal(pieza(e, 222)['Concepto cliente'], 'GEAR POWER', 'el concepto facturado, aparte de la descripción comprada');
  // Líneas factura: todas las facturas, las anuladas y la cortada (sin fila en Facturas) como Anuladas
  const lf = filas(e, 'Líneas factura');
  assert.deepEqual([...new Set(lf.map(l => `${l['Nº factura']} ${l['Estado'] || '-'}`))], ['F-2026-0001 -', 'F-2026-0002 Anulada', 'F-2026-0003 Anulada']);
  assert.equal(round2(lf.filter(l => l['Nº factura'] === 'F-2026-0001').reduce((s, l) => s + l['Total'], 0)), 303.05);
  const cortada = lf.find(l => l['Nº factura'] === 'F-2026-0002');
  assert.deepEqual([cortada['Nº trabajo'], cortada['Matrícula'], cortada['Cliente']], ['0FGJ-1', '2500FGJ', 'Cliente Uno']);
  assert.match(e.ss.getSheetByName('Líneas factura').cell(2 + lf.indexOf(cortada), e.run(`leerTabla_('Líneas factura').map['Ver PDF']`)).f, /PDFF2/);
  assert.ok(!pdfCortada.papelera, 'su PDF se queda donde está');
  // Informe
  const reg = filas(e, 'Registro').map(r => r['Mensaje']).join('\n');
  assert.match(reg, /F-2026-0002: no tenía fila en Facturas/);
  assert.match(reg, /P-2026-0002: la línea «Pieza que ya no está» \(9\)/);
  // La numeración sigue después de todas (también de la cortada)
  assert.equal(e.run(`siguienteNumeroDoc('F', 2026, numerosFactura_(leerTabla_('Líneas factura')))`), 'F-2026-0004');
  // Repetirla no duplica nada
  e.run(`migrar32_()`);
  assert.equal(filas(e, 'Líneas factura').length, lf.length);
  assert.equal(filas(e, 'Piezas').filter(p => p['Origen'] === 'Presupuesto').length, 3);
});
