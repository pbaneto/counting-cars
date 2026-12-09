/** Piezas: filas desde un albarán escaneado, marcado de reembolso e ID fijo de cada pieza. */

function filaPieza_(l, num, hoy, origen) {
  return {
    'Reembolso': l.reembolso === true, 'Nº albarán': num, 'Referencia pieza': l.referencia, 'Descripción': l.descripcion, 'Marca': l.marca || '',
    'Cantidad': l.cantidad == null ? '' : l.cantidad, 'Precio base': l.precio_unitario == null ? '' : l.precio_unitario,
    'Dto': l.descuento_pct == null ? '' : l.descuento_pct / 100,
    'Precio sin IVA': l.importe,
    'Precio con IVA': Number.isFinite(parseNumber(l.importe)) ? round2(parseNumber(l.importe) * (1 + cfgNum_('IVA'))) : '',
    'Fecha reembolso': l.reembolso === true ? aFecha_(hoy) : '', 'Origen': origen,
  };
}

/** Filas nuevas de Piezas para las líneas de un albarán, cada una con su ID. */
function filasPiezas_(tabP, lineas, num, hoy, origen) {
  const ids = reservarIdsPieza_(tabP, lineas.length);
  return lineas.map((l, k) => Object.assign(filaPieza_(l, num, hoy, origen), { 'ID': ids[k] }));
}

function piezasDeAlbaran_(tabPiezas, num) { return tabPiezas.filas.filter(p => normAlbaran(p.v['Nº albarán']) === num); }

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
  return { fila, matricula: normPlate(v['Matrícula']), proveedor: String(v['Proveedor'] || '').trim() };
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
    if (n) out[n] = { fila: f.fila, matricula: normPlate(f.v['Matrícula']), proveedor: String(f.v['Proveedor'] || '').trim(), fecha };
  });
  return out;
}

/**
 * Pone al día columnas de Piezas que son valores (no fórmulas, para poder escribirlas a mano): Fecha (si está vacía,
 * la del albarán), Mes y Quincena (las de Fecha), Matrícula y Proveedor = los de su albarán (si está en Albaranes y los tiene), Precio con IVA = sin IVA × (1 + IVA) y Precio
 * unitario con IVA = con IVA ÷ cantidad. Se llama
 * tras escanear y tras editar Piezas, Albaranes o Trabajos. Una sola escritura por columna, y sólo si algo cambia.
 * Con tabP y alb ya leídos no lee nada (editarPiezas_: en Sheets, leer después de escribir espera al recálculo).
 */
function sincronizarPiezas_(tabP, alb) {
  tabP = tabP || leerTabla_(HOJA.PIEZAS);
  if (!tabP.filas.length) return 0;
  alb = alb || datosAlbaranes_();
  const iva = cfgNum_('IVA'), desde = tabP.fc + 1, hasta = Math.max(...tabP.filas.map(f => f.fila));
  const hs = ['Mes', 'Quincena', 'Fecha', 'Matrícula', 'Proveedor', 'Precio con IVA', 'Precio unitario con IVA'], cols = {}, cambios = {};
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
      'Precio unitario con IVA': Number.isFinite(sin) ? round2(con / cant) : f.v['Precio unitario con IVA'] };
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
