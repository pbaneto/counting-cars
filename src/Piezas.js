/** Piezas: filas desde un albarán escaneado, marcado de reembolso e ID fijo de cada pieza. */

function filaPieza_(l, num, hoy, origen) {
  return {
    'Reembolso': l.reembolso === true, 'Nº albarán': num, 'Referencia pieza': l.referencia, 'Descripción': l.descripcion, 'Marca': l.marca || '',
    'Cantidad': l.cantidad == null ? '' : l.cantidad, 'Precio base': l.precio_unitario == null ? '' : l.precio_unitario,
    'Dto': l.descuento_pct == null ? '' : l.descuento_pct / 100,
    'Precio sin IVA': l.importe,
    'Precio con IVA': Number.isFinite(parseNumber(l.importe)) ? round2(parseNumber(l.importe) * (1 + cfgNum_('IVA'))) : '',
    'Fecha reembolso': l.reembolso === true ? aFecha_(hoy) : '', 'Origen': origen,
    'Precio cliente unitario': precioClienteDefecto({ precioBase: l.precio_unitario, costeSinIva: l.importe, cantidad: l.cantidad }),
  };
}

/** Filas nuevas de Piezas para las líneas de un albarán, cada una con su ID. */
function filasPiezas_(tabP, lineas, num, hoy, origen) {
  const ids = reservarIdsPieza_(tabP, lineas.length);
  return lineas.map((l, k) => Object.assign(filaPieza_(l, num, hoy, origen), { 'ID': ids[k] }));
}

/** Las piezas de verdad de un albarán (no su línea «sin desglose»). */
function piezasDeAlbaran_(tabPiezas, num) { return tabPiezas.filas.filter(p => normAlbaran(p.v['Nº albarán']) === num && p.v['Origen'] !== ORIGEN.SIN_DESGLOSE); }

/** Enlaza el "Nº albarán" de esas filas (seguidas) con la hoja del albarán en la que están. */
function enlazarFilasPiezas_(tabP, filas, num, url) {
  if (!filas.length) return;
  sinFiltro_(tabP.sh);
  tabP.sh.getRange(filas[0], tabP.map['Nº albarán'], filas.length, 1).setRichTextValues(filas.map(() => [textoConEnlace_(num, url)]));
}

const PROP_ULTIMO_ID_ = 'ULTIMO_ID_PIEZA';

/**
 * n IDs nuevos. Nunca se reutiliza uno, aunque se borre la pieza que lo tenía: una línea de abono que apuntaba a ella
 * no debe pasar a otra pieza. tabP: Piezas ya leída (cuenta también los IDs escritos a mano).
 */
function reservarIdsPieza_(tabP, n) {
  if (!n) return [];
  const props = PropertiesService.getScriptProperties();
  let ult = Number(props.getProperty(PROP_ULTIMO_ID_)) || 0;
  tabP.filas.forEach(f => { const id = Number(f.v['ID']); if (Number.isFinite(id) && id > ult) ult = id; });
  const ids = [];
  for (let k = 0; k < n; k++) ids.push(++ult);
  props.setProperty(PROP_ULTIMO_ID_, String(ult));
  return ids;
}

/**
 * Pone ID a las piezas que no lo tienen (escritas a mano) o lo tienen repetido (fila copiada y pegada: la primera se
 * queda el suyo). Una sola escritura. Devuelve cuántas ha cambiado.
 */
function asegurarIdsPiezas_(tabP) {
  const vistos = new Set(), faltan = [];
  tabP.filas.forEach(f => {
    const id = String(f.v['ID'] == null ? '' : f.v['ID']).trim();
    if (!id || vistos.has(id)) faltan.push(f); else vistos.add(id);
  });
  if (!faltan.length) return 0;
  sinFiltro_(tabP.sh);
  const ids = reservarIdsPieza_(tabP, faltan.length), c = tabP.map['ID'];
  faltan.forEach((f, k) => { f.v['ID'] = ids[k]; });
  const desde = faltan[0].fila, hasta = faltan[faltan.length - 1].fila, porFila = {};
  tabP.filas.forEach(f => { porFila[f.fila] = f.v['ID']; });
  const col = [];
  for (let r = desde; r <= hasta; r++) col.push([r in porFila ? porFila[r] : ((tabP.valores[r - 1] || [])[c - 1] == null ? '' : tabP.valores[r - 1][c - 1])]);
  tabP.sh.getRange(desde, c, col.length, 1).setValues(col);
  return faltan.length;
}

// ---------------------------------------------------------------- Piezas compradas fuera de RM

const PREFIJO_ALBARAN_MANUAL_ = 'M-';

/** Siguiente nº para un albarán creado desde Piezas sin nº: M-0001, M-0002… (sin reutilizar los de Albaranes ni Piezas). */
function siguienteAlbaranManual_() {
  const re = new RegExp('^' + PREFIJO_ALBARAN_MANUAL_ + '(\\d+)$');
  let ult = 0;
  [[HOJA.ALB, 'Nº albarán'], [HOJA.PIEZAS, 'Nº albarán']].forEach(([h, c]) => leerTabla_(h).filas.forEach(f => {
    const m = re.exec(normAlbaran(f.v[c]));
    if (m) ult = Math.max(ult, Number(m[1]));
  }));
  return PREFIJO_ALBARAN_MANUAL_ + String(ult + 1).padStart(4, '0');
}

/**
 * Albarán de una pieza escrita a mano en Piezas (con su matrícula). Si el albarán ya existe (escaneado o escrito antes),
 * no se toca: la pieza sólo se une a él. Si no, se crea con el proveedor de la pieza («Otros» si no tiene) y fecha de hoy, y su trabajo, coche y matrícula
 * completa salen igual que al escribir un albarán a mano (editarAlbaranes_). Su «Precio con IVA» es una fórmula: la
 * suma de sus piezas con IVA, así que se rehace sola al añadir, cambiar o borrar piezas. El nº va escrito en la
 * fórmula (no la celda de al lado) para que ordenar Albaranes no la rompa.
 */
function albaranDePiezas_(num, matricula, proveedor) {
  let alb = leerTabla_(HOJA.ALB);
  if (alb.filas.some(f => normAlbaran(f.v['Nº albarán']) === num)) return null;
  const tabP = leerTabla_(HOJA.PIEZAS);
  const suma = round2(piezasDeAlbaran_(tabP, num).reduce((s, x) => s + (parseNumber(x.v['Precio sin IVA']) || 0), 0) * (1 + cfgNum_('IVA')));
  // Precio provisional (al menos 0,01): editarAlbaranes_ sólo asigna trabajo a un albarán con precio.
  const [fila] = agregarFilas_(alb, [{ 'Fecha albarán': aFecha_(hoyISO_()), 'Proveedor': proveedor || 'Otros', 'Nº albarán': num, 'Matrícula': matricula, 'Precio con IVA': suma || 0.01 }]);
  alb.sh.getRange(fila, alb.map['Nº albarán']).setNumberFormat('@').setValue(num);
  editarAlbaranes_(fila, 1, 1, anchoTabla_(alb));
  alb = leerTabla_(HOJA.ALB);
  alb.sh.getRange(fila, alb.map['Precio con IVA']).setFormula(formulaAlbaranManual_(num));
  const v = alb.filas.find(f => f.fila === fila).v;
  log_('INFO', 'alEditar', `${HOJA.ALB}!${fila}`, `Albarán ${num} (${v['Proveedor']}) creado desde Piezas para ${v['Matrícula']}, trabajo ${v['Nº trabajo'] || '—'}`);
  toast_(`Albarán ${num} creado en Albaranes (${v['Proveedor']}, trabajo ${v['Nº trabajo'] || '—'}). Las piezas con el nº ${num} van a ese albarán.`, '🧾 Albarán nuevo', 8);
  return { fila, matricula: normPlate(v['Matrícula']), proveedor: String(v['Proveedor'] || '').trim(), trabajo: String(v['Nº trabajo'] || '').trim(), tipo: TIPO.COMPRA };
}

/** Precio con IVA de un albarán creado desde Piezas: la suma de sus piezas. El nº va escrito: ordenar Albaranes no la rompe. */
function formulaAlbaranManual_(num) {
  const p = letras_(HOJA.PIEZAS), col = h => `Piezas!$${p[h]}:$${p[h]}`;
  return loc_(`=ROUND(SUMIFS(${col('Precio con IVA')},${col('Nº albarán')},"${String(num).replace(/"/g, '""')}"),2)`);
}

/** {nº albarán: {fila, matricula, proveedor, fecha (ISO)}} de los albaranes de Albaranes. */
function datosAlbaranes_(tabAlb) {
  const out = {};
  (tabAlb || leerTabla_(HOJA.ALB)).filas.forEach(f => {
    const n = normAlbaran(f.v['Nº albarán']);
    const fecha = aISO_(f.v['Fecha albarán']);
    if (n) out[n] = { fila: f.fila, matricula: normPlate(f.v['Matrícula']), proveedor: String(f.v['Proveedor'] || '').trim(), fecha,
      trabajo: String(f.v['Nº trabajo'] || '').trim(), tipo: String(f.v['Tipo'] || '').trim() || TIPO.COMPRA, precio: parseNumber(f.v['Precio con IVA']) };
  });
  return out;
}

/**
 * Pone al día columnas de Piezas que son valores (no fórmulas, para poder escribirlas a mano): Fecha (si está vacía,
 * la del albarán), Mes y Quincena (las de Fecha), Matrícula, Nº trabajo y Proveedor = los de su albarán (si está en
 * Albaranes y los tiene), Precio con IVA = sin IVA × (1 + IVA), Precio unitario con IVA = con IVA ÷ cantidad y, si está
 * vacío, Precio cliente unitario = su PVP. Se llama
 * tras escanear y tras editar Piezas, Albaranes o Trabajos. Una sola escritura por columna, y sólo si algo cambia.
 * Con tabP y alb ya leídos no lee nada (editarPiezas_: en Sheets, leer después de escribir espera al recálculo).
 */
function sincronizarPiezas_(tabP, alb) {
  tabP = tabP || leerTabla_(HOJA.PIEZAS);
  if (!tabP.filas.length) return 0;
  alb = alb || datosAlbaranes_();
  const iva = cfgNum_('IVA'), desde = tabP.fc + 1, hasta = Math.max(...tabP.filas.map(f => f.fila));
  const hs = ['Mes', 'Quincena', 'Fecha', 'Matrícula', 'Nº trabajo', 'Proveedor', 'Precio con IVA', 'Precio unitario con IVA', 'Precio cliente unitario'], cols = {}, cambios = {};
  hs.forEach(h => {
    cambios[h] = 0;
    cols[h] = [];
    for (let r = desde; r <= hasta; r++) { const x = (tabP.valores[r - 1] || [])[tabP.map[h] - 1]; cols[h].push([x == null ? '' : x]); }
  });
  tabP.filas.forEach(f => {
    const i = f.fila - desde, a = alb[normAlbaran(f.v['Nº albarán'])] || {}, sin = parseNumber(f.v['Precio sin IVA']);
    const con = Number.isFinite(sin) ? round2(sin * (1 + iva)) : f.v['Precio con IVA'], cant = cantidadPieza_(f.v);
    // Lo que no es una fecha (p. ej. FALSE de una casilla que se coló al insertar la columna junto a Reembolso) se vacía.
    const propia = aISO_(f.v['Fecha']), fecha = propia || a.fecha || '';
    const nuevo = { 'Mes': fecha ? mesDe(fecha) : typeof f.v['Mes'] === 'string' ? f.v['Mes'] : '', 'Quincena': fecha ? quincenaDe(fecha) : typeof f.v['Quincena'] === 'number' ? f.v['Quincena'] : '', 'Fecha': propia ? f.v['Fecha'] : aFecha_(fecha), 'Matrícula': a.matricula || normPlate(f.v['Matrícula']), 'Proveedor': a.proveedor || f.v['Proveedor'], 'Precio con IVA': con,
      'Precio unitario con IVA': Number.isFinite(sin) ? round2(con / cant) : f.v['Precio unitario con IVA'],
      // Las del presupuesto no tienen albarán: su trabajo es el que tienen.
      'Nº trabajo': normAlbaran(f.v['Nº albarán']) ? (a.trabajo || '') : f.v['Nº trabajo'],
      // Lo que cobra al cliente: el PVP al llegar la pieza; después, lo que se escriba en el presupuesto.
      'Precio cliente unitario': f.v['Precio cliente unitario'] !== '' || f.v['Origen'] === ORIGEN.PRESUPUESTO ? f.v['Precio cliente unitario']
        : precioClienteDefecto({ precioBase: f.v['Precio base'], costeSinIva: f.v['Precio sin IVA'], cantidad: f.v['Cantidad'] }) };
    hs.forEach(h => { if (nuevo[h] !== cols[h][i][0]) { cols[h][i][0] = nuevo[h]; f.v[h] = nuevo[h]; cambios[h]++; } });
  });
  const total = hs.reduce((s, h) => s + cambios[h], 0);
  if (!total) return 0;
  sinFiltro_(tabP.sh);
  hs.forEach(h => { if (cambios[h]) tabP.sh.getRange(desde, tabP.map[h], hasta - desde + 1, 1).setValues(cols[h]); });
  return total;
}

/** Piezas con datos y sin ID: escritas a mano y nunca procesadas (p. ej. una edición que falló). Se procesan enteras. */
function procesarPiezasPendientes_() {
  const tab = leerTabla_(HOJA.PIEZAS), ancho = anchoTabla_(tab);
  tab.filas.filter(f => String(f.v['ID'] == null ? '' : f.v['ID']).trim() === '').forEach(f => editarPiezas_(f.fila, 1, 1, ancho));
}

function cantidadPieza_(v) { const c = parseNumber(v['Cantidad']); return c > 0 ? c : 1; }

/**
 * Precios de una pieza editada a mano: según el que se haya escrito, el precio sin IVA de la línea (del que salen, en
 * sincronizarPiezas_, el con IVA y el unitario con IVA) y el precio base (oculto: por unidad, sin IVA, antes del Dto).
 * Si se escriben varios a la vez manda el primero de: con IVA, unitario con IVA, sin IVA. Si sólo cambia la cantidad, se
 * mantiene el precio por unidad (el base o, si no hay, el unitario con IVA). Sin redondear lo que se deduce, para que lo escrito salga tal cual.
 * Devuelve {sin, base} con lo que hay que escribir (base undefined: no se toca), o null si no hay nada que calcular.
 */
function preciosPieza(v, tocadas, iva) {
  const num = h => parseNumber(v[h]), escrito = h => tocadas.indexOf(h) >= 0 && Number.isFinite(num(h));
  const cant = parseNumber(v['Cantidad']) > 0 ? parseNumber(v['Cantidad']) : 1;
  const d = v['Dto'] === '' || v['Dto'] == null ? 0 : fraccionDto(v['Dto']), dto = Number.isFinite(d) && d < 1 ? d : 0;
  const conBase = sin => ({ sin, base: sin / cant / (1 - dto) });
  if (escrito('Precio con IVA')) return conBase(num('Precio con IVA') / (1 + iva));
  if (escrito('Precio unitario con IVA')) return conBase(num('Precio unitario con IVA') * cant / (1 + iva));
  if (escrito('Precio sin IVA')) return conBase(num('Precio sin IVA'));
  if (['Precio base', 'Cantidad', 'Dto'].some(h => tocadas.indexOf(h) >= 0) && Number.isFinite(num('Precio base')))
    return { sin: round2(num('Precio base') * cant * (1 - dto)), base: undefined };
  if (tocadas.indexOf('Cantidad') >= 0 && Number.isFinite(num('Precio unitario con IVA'))) return conBase(num('Precio unitario con IVA') * cant / (1 + iva));
  return null;
}

// ---------------------------------------------------------------- Piezas como líneas del presupuesto

/**
 * Lo que necesita Piezas para que el presupuesto de cada trabajo esté completo. Con tabP y tabA (Albaranes) ya leídos
 * (y al día: llamar después de sincronizarPiezas_); borra filas, así que tabP queda vieja: va lo último.
 *  - Albarán de compra sin piezas (p. ej. «Otros» escrito a mano) de un trabajo con presupuesto: una línea «sin
 *    desglose» con su importe, para que salga en el presupuesto (si no tiene nº, se le da uno M-0001…: la línea va unida
 *    a su albarán por el nº). Si después llegan sus piezas (2ª hoja, otro escaneo) o el albarán deja el trabajo, se
 *    quita. Si cambia el importe del albarán, cambia su coste (y lo que se cobra, si no se ha tocado).
 *  - Pieza comprada de un trabajo que tenía una solicitud con la misma referencia: la de la solicitud queda «Sustituida
 *    por» la comprada (sale del presupuesto) y la comprada se cobra a lo que se puso en la solicitud.
 * Devuelve los nº de trabajo que han cambiado.
 */
function completarPresupuestos_(tabP, tabA, masTrabajos) {
  const iva = cfgNum_('IVA'), tocados = new Set(), hoy = hoyISO_(), up = x => String(x || '').trim().toUpperCase();
  const conPresupuesto = new Set(tabP.filas.filter(f => f.v['Origen'] === ORIGEN.PRESUPUESTO).map(f => up(f.v['Nº trabajo'])).filter(Boolean));
  (masTrabajos || []).forEach(t => conPresupuesto.add(up(t)));
  numerarAlbaranesSinNumero_(tabA, conPresupuesto);
  const alb = datosAlbaranes_(tabA);
  const conPiezas = new Set(), sinDesglose = {};
  tabP.filas.forEach(f => {
    const n = normAlbaran(f.v['Nº albarán']);
    if (!n) return;
    if (f.v['Origen'] === ORIGEN.SIN_DESGLOSE) sinDesglose[n] = f; else conPiezas.add(n);
  });
  const nuevas = [], borrar = [];
  Object.keys(sinDesglose).forEach(n => {
    const a = alb[n], f = sinDesglose[n];
    if (!a || a.tipo === TIPO.SOLICITUD || !a.trabajo || !(a.precio > 0) || conPiezas.has(n)) { borrar.push(f.fila); tocados.add(String(f.v['Nº trabajo'])); }
  });
  Object.keys(alb).forEach(n => {
    const a = alb[n], f = sinDesglose[n];
    if (a.tipo === TIPO.SOLICITUD || !a.trabajo || !(a.precio > 0) || conPiezas.has(n)) return;
    const coste = round2(a.precio / (1 + iva));
    if (!f) {
      if (!conPresupuesto.has(up(a.trabajo))) return;
      nuevas.push({ 'Fecha': aFecha_(a.fecha || hoy), 'Matrícula': a.matricula, 'Nº trabajo': a.trabajo, 'Nº albarán': n, 'Proveedor': a.proveedor,
        'Descripción': `Recambios (albarán ${n}${a.proveedor ? ', ' + a.proveedor : ''})`, 'Cantidad': 1, 'Precio sin IVA': coste,
        'Precio con IVA': round2(a.precio), 'Precio unitario con IVA': round2(a.precio), 'Precio cliente unitario': coste, 'Origen': ORIGEN.SIN_DESGLOSE,
        'Mes': a.fecha ? mesDe(a.fecha) : '', 'Quincena': a.fecha ? quincenaDe(a.fecha) : '' });
      tocados.add(a.trabajo);
    } else if (round2(parseNumber(f.v['Precio sin IVA'])) !== coste) {
      const o = { 'Precio sin IVA': coste, 'Precio con IVA': round2(a.precio), 'Precio unitario con IVA': round2(a.precio) };
      if (round2(parseNumber(f.v['Precio cliente unitario'])) === round2(parseNumber(f.v['Precio sin IVA']))) o['Precio cliente unitario'] = coste;
      actualizarFila_(tabP, f.fila, o);
      tocados.add(a.trabajo);
    }
  });

  // Solicitud → compra, trabajo a trabajo.
  const porTrabajo = {};
  tabP.filas.forEach(f => {
    const n = normAlbaran(f.v['Nº albarán']), a = alb[n], t = String(f.v['Nº trabajo'] || '').trim().toUpperCase();
    if (!a || !t || f.v['Origen'] === ORIGEN.SIN_DESGLOSE) return;
    (porTrabajo[t] = porTrabajo[t] || []).push({ f, tipo: a.tipo });
  });
  Object.keys(porTrabajo).forEach(t => {
    const ps = porTrabajo[t], txt = v => String(v == null ? '' : v).trim();
    const yaSustituyen = new Set(ps.map(x => txt(x.f.v['Sustituida por'])).filter(Boolean));
    const solicitadas = ps.filter(x => x.tipo === TIPO.SOLICITUD && !txt(x.f.v['Sustituida por'])).map(x => ({ id: x.f.v['ID'], ref: x.f.v['Referencia pieza'], x }));
    const compradas = ps.filter(x => x.tipo !== TIPO.SOLICITUD && !yaSustituyen.has(txt(x.f.v['ID']))).map(x => ({ id: x.f.v['ID'], ref: x.f.v['Referencia pieza'], x }));
    if (!solicitadas.length || !compradas.length) return;
    const porId = {};
    solicitadas.concat(compradas).forEach(p => { porId[txt(p.id)] = p.x.f; });
    emparejarSolicitud(solicitadas, compradas).forEach(([idS, idC]) => {
      const s = porId[txt(idS)], c = porId[txt(idC)];
      actualizarFila_(tabP, s.fila, { 'Sustituida por': idC });
      if (s.v['No cobrar'] === true) actualizarFila_(tabP, c.fila, { 'No cobrar': true });
      else if (s.v['Precio cliente unitario'] !== '') actualizarFila_(tabP, c.fila, { 'Precio cliente unitario': s.v['Precio cliente unitario'] });
      log_('INFO', 'presupuesto', t, `Pieza ${idS} de la solicitud sustituida por la comprada ${idC} (${c.v['Referencia pieza']})`);
      tocados.add(t);
    });
  });

  if (nuevas.length) {
    const ids = reservarIdsPieza_(tabP, nuevas.length);
    agregarFilas_(tabP, nuevas.map((x, k) => Object.assign(x, { 'ID': ids[k] })));
    log_('INFO', 'presupuesto', '', `${nuevas.length} albarán(es) sin piezas: una línea «${ORIGEN.SIN_DESGLOSE}» con su importe en Piezas`);
  }
  if (borrar.length) borrarFilas_(tabP.sh, borrar);
  return [...tocados].filter(Boolean);
}

/** Albaranes de compra sin nº de los trabajos dados (con presupuesto): nº M-0001… para poder unirles su línea. */
function numerarAlbaranesSinNumero_(tabA, trabajos) {
  const sin = tabA.filas.filter(f => !normAlbaran(f.v['Nº albarán']) && trabajos.has(String(f.v['Nº trabajo'] || '').trim().toUpperCase()) &&
    f.v['Tipo'] !== TIPO.SOLICITUD && parseNumber(f.v['Precio con IVA']) > 0);
  if (!sin.length) return 0;
  const re = new RegExp('^' + PREFIJO_ALBARAN_MANUAL_ + '(\\d+)$');
  let ult = 0;
  [tabA, leerTabla_(HOJA.PIEZAS)].forEach(t => t.filas.forEach(f => { const m = re.exec(normAlbaran(f.v['Nº albarán'])); if (m) ult = Math.max(ult, Number(m[1])); }));
  sin.forEach(f => {
    const num = PREFIJO_ALBARAN_MANUAL_ + String(++ult).padStart(4, '0');
    tabA.sh.getRange(f.fila, tabA.map['Nº albarán']).setNumberFormat('@');
    actualizarFila_(tabA, f.fila, { 'Nº albarán': num });
    log_('INFO', 'presupuesto', `${HOJA.ALB}!${f.fila}`, `Albarán sin nº del trabajo ${f.v['Nº trabajo']} (${f.v['Proveedor']}, ${f.v['Precio con IVA']} €): ahora es el ${num}, para unirle su línea del presupuesto`);
  });
  return sin.length;
}
