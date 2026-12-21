/**
 * Migración a la 32.0.0 (un trabajo = un presupuesto; sus líneas, en Piezas). Se borra de aquí cuando ya se haya
 * ejecutado en la hoja real. No borra nada: las pestañas Presupuestos, Facturas y Líneas documento se quedan ocultas con
 * otro nombre (ARCHIVO), y ningún PDF se toca. Idempotente: si se corta, se puede repetir entera.
 *  1. Archiva las tres pestañas y añade las columnas nuevas (Albaranes: Tipo; Trabajos: Estado, Presupuesto, Nº factura…;
 *     Piezas: Nº trabajo, Precio cliente unitario…).
 *  2. Albaranes: Tipo (Solicitud si el nº es de 15 dígitos).
 *  3. Trabajos: su factura (la no anulada), su presupuesto (el de su factura o, si no tiene, el último abierto) y lo
 *     escrito a mano en Factura que no salga de ellos (Factura a mano).
 *  4. Piezas: lo que cobra cada línea según su presupuesto (precio, concepto y cantidad cambiados a mano, piezas
 *     quitadas) y sus líneas escritas a mano (mano de obra…).
 *  5. «Líneas factura»: las líneas de todas las facturas emitidas, también las anuladas y las que se quedaron sin fila
 *     en Facturas (Anuladas, con su PDF donde está).
 *  6. Estado de los trabajos e informe en Registro: lo que cambia de valor, para revisarlo.
 */
function migrar32_() {
  const ss = ss_();
  const viejas = ss.getSheets().map(sh => sh.getName()).filter(n => /^(Presupuesto|Factura) /.test(n));
  if (viejas.length) throw new Error(`Antes de actualizar hay que cerrar las pestañas de documentos de la versión anterior: ${viejas.join(', ')}. Ábrelas con la versión anterior y pulsa «Guardar y cerrar», o bórralas si no tienen cambios.`);
  const pres = archivar_('Presupuestos', ARCHIVO.PRES, 'Nº'), facts = archivar_('Facturas', ARCHIVO.FACTS, 'Nº'), ldoc = archivar_('Líneas documento', ARCHIVO.LDOC, 'Nº documento');
  [HOJA.ALB, HOJA.TRAB, HOJA.PIEZAS].forEach(anadirColumnas_);
  SpreadsheetApp.flush();
  reiniciarCaches_();
  const iva = cfgNum_('IVA'), informe = [];

  // 2. Tipo de los albaranes.
  const tabA = leerTabla_(HOJA.ALB);
  let solicitudes = 0;
  tabA.filas.forEach(f => {
    if (String(f.v['Tipo'] || '').trim()) return;
    const tipo = tipoAlbaran(f.v['Nº albarán']);
    if (tipo === TIPO.SOLICITUD) solicitudes++;
    actualizarFila_(tabA, f.fila, { 'Tipo': tipo });
  });
  informe.push(`${solicitudes} solicitud(es) de precio marcadas en Albaranes (ya no cuentan como gasto)`);

  // 3. Trabajos.
  const tabT = leerTabla_(HOJA.TRAB);
  const antes = {};
  tabT.filas.forEach(f => { antes[clave_(f.v['Nº trabajo'])] = { recambios: f.v['Recambios'], factura: f.v['Factura'] }; });
  const facturaDe = {}, presDe = {};
  facts.filas.filter(f => f.v['Estado'] !== ANULADA).forEach(f => {
    const t = clave_(f.v['Nº trabajo']);
    if (facturaDe[t]) informe.push(`⚠ ${f.v['Nº trabajo']} tiene más de una factura sin anular (${facturaDe[t].v['Nº']} y ${f.v['Nº']}): se queda la última`);
    if (!facturaDe[t] || String(f.v['Nº']) > String(facturaDe[t].v['Nº'])) facturaDe[t] = f;
  });
  const presPorNum = {};
  pres.filas.forEach(p => { presPorNum[String(p.v['Nº']).trim()] = p; });
  pres.filas.forEach(p => {
    const t = clave_(p.v['Nº trabajo']);
    if (facturaDe[t] || p.v['Estado'] === 'Facturado') return;
    if (!presDe[t] || String(p.v['Nº']) > String(presDe[t].v['Nº'])) presDe[t] = p;
  });
  Object.keys(facturaDe).forEach(t => { const p = presPorNum[String(facturaDe[t].v['Presupuesto'] || '').trim()]; if (p) presDe[t] = p; });
  pres.filas.filter(p => presDe[clave_(p.v['Nº trabajo'])] !== p).forEach(p => informe.push(`${p.v['Nº']} (${p.v['Nº trabajo']}, ${p.v['Estado']}, ${p.v['Total']} €) no es el presupuesto de su trabajo: se queda sólo en «${ARCHIVO.PRES}»`));

  tabT.filas.forEach(f => {
    const t = clave_(f.v['Nº trabajo']), fa = facturaDe[t], p = presDe[t], o = {};
    if (fa && !String(f.v['Nº factura'] || '').trim()) {
      const url = fa.v['Enlace PDF'] || urlPdf_(idDeEnlace_(fa.formulas['Ver PDF']));
      Object.assign(o, { 'Nº factura': loc_(`=HYPERLINK("${url}","${fa.v['Nº']}")`), 'Enlace factura': url });
    }
    if (p && !String(f.v['Presupuesto'] || '').trim()) {
      const url = p.v['Enlace PDF'] || (idDeEnlace_(p.formulas['Ver PDF']) ? urlPdf_(idDeEnlace_(p.formulas['Ver PDF'])) : '');
      Object.assign(o, { 'Presupuesto': url ? loc_(`=HYPERLINK("${url}","${p.v['Nº']}")`) : p.v['Nº'], 'Enlace presupuesto': url, 'Notas presupuesto': p.v['Notas'] || '' });
    }
    // Lo escrito en Factura, si no sale de la factura ni del presupuesto (que ahora se calculan solos), se conserva.
    const escrito = antes[t].factura, esDe = x => x && Math.abs(parseNumber(x.v['Total']) - parseNumber(escrito)) < 0.005;
    if (escrito !== '' && !esDe(fa) && !esDe(p) && String(f.v['Factura a mano']) === '') o['Factura a mano'] = escrito;
    if (Object.keys(o).length) actualizarFila_(tabT, f.fila, o);
  });

  // 4. Piezas: lo que cobra cada pieza según el presupuesto de su trabajo.
  sincronizarPiezas_(undefined, datosAlbaranes_(leerTabla_(HOJA.ALB)));
  let tabP = leerTabla_(HOJA.PIEZAS);
  const lineasDe = {};
  ldoc.filas.forEach(l => { const n = String(l.v['Nº documento']).trim(); (lineasDe[n] = lineasDe[n] || []).push(l.v); });
  // Facturados: lo que se cobró (las líneas de su factura), por si se anula y vuelve a su presupuesto.
  const conPres = Object.keys(presDe).map(t => presDe[t]);
  completarPresupuestos_(tabP, leerTabla_(HOJA.ALB), conPres.map(p => clave_(p.v['Nº trabajo'])));
  SpreadsheetApp.flush();
  tabP = leerTabla_(HOJA.PIEZAS);
  const nuevas = [];
  conPres.forEach(p => {
    const t = clave_(p.v['Nº trabajo']), fa = facturaDe[t], num = fa ? String(fa.v['Nº']).trim() : String(p.v['Nº']).trim();
    const piezas = tabP.filas.filter(f => clave_(f.v['Nº trabajo']) === t);
    const porId = {}, usadas = new Set();
    piezas.forEach(f => { porId[String(f.v['ID']).trim()] = f; });
    const sinDesglose = piezas.filter(f => f.v['Origen'] === ORIGEN.SIN_DESGLOSE);
    (lineasDe[num] || []).forEach(l => {
      const id = String(l['ID pieza'] == null ? '' : l['ID pieza']).trim();
      let f = /^\d+$/.test(id) && porId[id] && !usadas.has(porId[id]) ? porId[id] : null;
      if (!f && /^ALB/.test(id)) {
        const n = normAlbaran(id.slice(3));
        f = sinDesglose.find(x => !usadas.has(x) && (n ? normAlbaran(x.v['Nº albarán']) === n
          : Math.abs(parseNumber(x.v['Precio sin IVA']) - parseNumber(l['Mi precio'])) < 0.005));
      }
      // Pieza escaneada otra vez (con otro ID): la de la misma descripción.
      if (!f && /^\d+$/.test(id)) f = parecida_(l['Concepto'], piezas.filter(x => !usadas.has(x) && [ORIGEN.PRESUPUESTO, ORIGEN.SIN_DESGLOSE].indexOf(x.v['Origen']) < 0));
      // Repetida la migración: la línea escrita ya está en Piezas.
      if (!f) f = piezas.find(x => !usadas.has(x) && x.v['Origen'] === ORIGEN.PRESUPUESTO && String(x.v['Descripción']).trim() === String(l['Concepto']).trim());
      if (f && f.v['Origen'] === ORIGEN.PRESUPUESTO) { usadas.add(f); return; }
      if (!f) {
        nuevas.push({ t: p.v['Nº trabajo'], l });
        if (id && id !== 'MO') informe.push(`${num}: la línea «${l['Concepto']}» (${id}) ya no es de ninguna pieza del trabajo: se guarda como línea escrita en el presupuesto`);
        return;
      }
      usadas.add(f);
      const o = { 'Precio cliente unitario': l['Precio cliente unitario'] };
      const concepto = String(l['Concepto'] == null ? '' : l['Concepto']).trim(), cant = l['Cantidad'];
      if (concepto !== String(f.v['Descripción'] || '').trim()) o['Concepto cliente'] = concepto;
      if (String(cant) !== String(f.v['Cantidad'] === '' ? 1 : f.v['Cantidad'])) o['Cantidad cliente'] = cant;
      actualizarFila_(tabP, f.fila, o);
    });
    // Piezas que estuvieron en el presupuesto y se quitaron a mano (o que no se facturaron): «No cobrar». Las que
    // llegaron después a un presupuesto abierto y aún no se habían añadido, entran ahora (como al volver a abrirlo).
    const incluidas = new Set(idsDeTexto(p.v['IDs incluidos']));
    piezas.filter(f => !usadas.has(f) && f.v['Reembolso'] !== true).forEach(f => {
      const id = String(f.v['ID']).trim(), n = normAlbaran(f.v['Nº albarán']);
      const estuvo = f.v['Origen'] === ORIGEN.SIN_DESGLOSE ? incluidas.has(`ALB ${n}`) || (/^M-/.test(n) && incluidas.has('ALB')) : incluidas.has(id);
      if (estuvo || fa) actualizarFila_(tabP, f.fila, { 'No cobrar': true });
      else informe.push(`${num} (${p.v['Nº trabajo']}): «${f.v['Descripción']}» no estaba en el presupuesto y llegó después: ahora entra en él`);
    });
  });
  if (nuevas.length) {
    const ids = reservarIdsPieza_(tabP, nuevas.length), tabT2 = leerTabla_(HOJA.TRAB);
    agregarFilas_(tabP, nuevas.map(({ t, l }, k) => {
      const ft = tabT2.filas.find(f => mismoTrabajo_(f.v['Nº trabajo'], t));
      return filaLineaPresupuesto_({ num: String(t).trim(), f: ft || { v: {} } }, { concepto: l['Concepto'], cantidad: l['Cantidad'], precio: l['Precio cliente unitario'] }, ids[k]);
    }));
  }

  // 5. Líneas factura.
  const tabLF = crearLineasFactura_();
  const filasLF = [], conFila = new Set(facts.filas.map(f => String(f.v['Nº']).trim()));
  const serie = `${cfg_('SERIE_FACTURAS') || 'F'}-`;
  const sinFila = Object.keys(lineasDe).filter(n => n.indexOf(serie) === 0 && !conFila.has(n)).sort();
  const cabeceras = facts.filas.map(f => ({ num: String(f.v['Nº']).trim(), fecha: f.v['Fecha'], trabajo: f.v['Nº trabajo'], matricula: f.v['Matrícula'],
    cliente: f.v['Cliente'], total: parseNumber(f.v['Total']), anulada: f.v['Estado'] === ANULADA,
    url: f.v['Enlace PDF'] || (idDeEnlace_(f.formulas['Ver PDF']) ? urlPdf_(idDeEnlace_(f.formulas['Ver PDF'])) : '') }))
    .concat(sinFila.map(n => facturaSinFila_(n, lineasDe[n], tabP)));
  cabeceras.sort((a, b) => (a.num < b.num ? -1 : 1)).forEach(c => {
    const ls = lineasDe[c.num] || [], tot = totalesDocumento(ls.map(l => ({ cantidad: l['Cantidad'], precioCliente: l['Precio cliente unitario'] })), iva);
    if (c.total != null && Number.isFinite(c.total) && Math.abs(tot.total - c.total) > 0.005) informe.push(`⚠ ${c.num}: sus líneas suman ${tot.total} € y la factura dice ${c.total} €`);
    if (!ls.length) informe.push(`⚠ ${c.num}: no tiene líneas en «${ARCHIVO.LDOC}»`);
    ls.forEach(l => {
      const x = { cantidad: l['Cantidad'], precioCliente: l['Precio cliente unitario'] };
      filasLF.push({ 'Nº factura': c.num, 'Fecha': c.fecha, 'Nº trabajo': c.trabajo, 'Matrícula': c.matricula, 'Cliente': c.cliente, 'Concepto': l['Concepto'],
        'Cantidad': l['Cantidad'], 'Precio unitario': l['Precio cliente unitario'], 'Base': baseLinea(x), 'IVA': ivaLinea(x, iva), 'Total': totalLinea(x, iva),
        'Estado': c.anulada ? ANULADA : '', 'Ver PDF': c.url ? loc_(`=HYPERLINK("${c.url}","Ver PDF")`) : '', 'ID pieza': l['ID pieza'] });
    });
  });
  if (filasLF.length && !tabLF.filas.length) {
    const filas = agregarFilas_(tabLF, filasLF);
    cabeceras.forEach(c => protegerFilas_(tabLF, filas.filter((_, i) => filasLF[i]['Nº factura'] === c.num), `Factura emitida ${c.num}`));
  }
  sinFila.forEach(n => informe.push(`${n}: no tenía fila en Facturas (su emisión se cortó a medias): queda Anulada, con su PDF donde estaba`));

  // 6. Estados e informe de lo que cambia.
  SpreadsheetApp.flush();
  const tabT3 = leerTabla_(HOJA.TRAB), tabA3 = leerTabla_(HOJA.ALB);
  ponerEstadosTrabajos_(tabT3, tabA3);
  informe.push(...comprobarMigracion32_(antes, tabT3, tabA3, leerTabla_(HOJA.PIEZAS), tabLF, iva));
  informe.forEach(x => log_(/^⚠/.test(x) ? 'AVISO' : 'INFO', 'migración 32.0.0', '', x));
  return informe;
}

/**
 * La pieza cuya descripción se parece más al concepto (palabras de 4 letras o más, por sus 5 primeras: «FILTROS PARA
 * EL HABITA» ~ «FILTRO HABITACULO»). Ninguna si no comparten ninguna o si hay empate.
 */
function parecida_(concepto, piezas) {
  const raices = t => new Set(String(t || '').toUpperCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').split(/[^A-Z0-9]+/).filter(w => w.length >= 4 && /[A-Z]/.test(w)).map(w => w.slice(0, 5)));
  const c = raices(concepto);
  const puntos = piezas.map(f => { const r = raices(f.v['Descripción']); let n = 0; c.forEach(w => { if (r.has(w)) n++; }); return n; });
  const max = Math.max(0, ...puntos);
  return max && puntos.filter(n => n === max).length === 1 ? piezas[puntos.indexOf(max)] : null;
}

function clave_(n) { return String(n == null ? '' : n).trim().toUpperCase(); }

/** Renombra y oculta una pestaña de antes de la 32.0.0 (si aún no se ha hecho) y devuelve sus filas {v, formulas}. */
function archivar_(nombre, archivo, primera) {
  const ss = ss_();
  let sh = ss.getSheetByName(archivo);
  if (!sh) {
    sh = ss.getSheetByName(nombre);
    if (!sh) return { filas: [] };
    sh.setName(archivo);
    sh.hideSheet();
    log_('INFO', 'migración 32.0.0', archivo, `«${nombre}» pasa a llamarse «${archivo}» y se oculta (no se borra nada)`);
  }
  const rango = sh.getDataRange(), vals = rango.getValues(), forms = rango.getFormulas();
  const fc = vals.findIndex(r => String(r[0]).trim() === primera);
  if (fc < 0) return { filas: [] };
  const cab = vals[fc].map(x => String(x).trim()), filas = [];
  for (let i = fc + 1; i < vals.length; i++) {
    if (!String(vals[i][0]).trim()) continue;
    const v = {}, formulas = {};
    cab.forEach((h, c) => { if (h) { v[h] = vals[i][c]; formulas[h] = forms[i][c]; } });
    filas.push({ fila: i + 1, v, formulas });
  }
  return { filas };
}

/** Añade al final las cabeceras de ESQUEMA que falten y pone las columnas en su orden (moviéndolas enteras). */
function anadirColumnas_(nombre) {
  const sh = hoja_(nombre), todo = sh.getDataRange().getValues(), fc = filaCabecera_(nombre, todo).fila;
  const cab = (sh.getRange(fc, 1, 1, sh.getLastColumn()).getValues()[0] || []).map(x => String(x).trim());
  const faltan = ESQUEMA[nombre].cabeceras.filter(h => cab.indexOf(h) < 0);
  if (!faltan.length) return;
  let ult = cab.length;
  while (ult > 0 && !cab[ult - 1]) ult--;
  if (sh.getMaxColumns() < ult + faltan.length) sh.insertColumnsAfter(sh.getMaxColumns(), ult + faltan.length - sh.getMaxColumns());
  sinFiltro_(sh);
  sh.getRange(fc, ult + 1, 1, faltan.length).setValues([faltan]);
  SpreadsheetApp.flush();
  reordenarColumnas_(nombre);
  SpreadsheetApp.flush();
  _letras = {};
  log_('INFO', 'migración 32.0.0', nombre, `Columnas nuevas: ${faltan.join(', ')}`);
}

function crearLineasFactura_() {
  const ss = ss_();
  let sh = ss.getSheetByName(HOJA.LFACT);
  if (!sh) {
    sh = ss.insertSheet(HOJA.LFACT);
    _creadas[HOJA.LFACT] = true;
    sh.getRange(1, 1, 1, ESQUEMA[HOJA.LFACT].cabeceras.length).setValues([ESQUEMA[HOJA.LFACT].cabeceras]);
  }
  return leerTabla_(HOJA.LFACT);
}

/**
 * Factura con líneas en Líneas documento pero sin fila en Facturas (la emisión se cortó después de numerarla). Su trabajo:
 * el de sus piezas; su fecha y su PDF: los del PDF de Taller/Facturas que lleva su nº en el nombre (no se mueve).
 */
function facturaSinFila_(num, lineas, tabP) {
  const trabajoDe = {};
  tabP.filas.forEach(f => { trabajoDe[String(f.v['ID']).trim()] = f.v['Nº trabajo']; });
  const votos = {};
  lineas.forEach(l => { const t = trabajoDe[String(l['ID pieza']).trim()]; if (t) votos[t] = (votos[t] || 0) + 1; });
  const trabajo = Object.keys(votos).sort((a, b) => votos[b] - votos[a])[0] || '';
  const ft = trabajo ? leerTabla_(HOJA.TRAB).filas.find(f => mismoTrabajo_(f.v['Nº trabajo'], trabajo)) : null;
  const matricula = ft ? normPlate(ft.v['Matrícula']) : '';
  let url = '', fecha = '';
  const it = DriveApp.searchFiles(`title contains '${num}' and mimeType = 'application/pdf'`);
  if (it.hasNext()) { const a = it.next(); url = urlPdf_(a.getId()); fecha = a.getDateCreated(); }
  return { num, fecha: fecha ? aFecha_(Utilities.formatDate(fecha, TZ, 'yyyy-MM-dd')) : '', trabajo, matricula, cliente: cocheDe_(matricula).cliente, total: NaN, anulada: true, url };
}

/** Lo que cambia de valor con la migración (las fórmulas aún no se han recalculado: se calcula aquí como lo harán). */
function comprobarMigracion32_(antes, tabT, tabA, tabP, tabLF, iva) {
  const out = [], r2 = x => round2(parseNumber(x) || 0);
  const recambios = {}, totalFactura = {}, totalPres = {}, conPres = new Set();
  tabA.filas.forEach(f => { const t = clave_(f.v['Nº trabajo']); if (t && f.v['Tipo'] !== TIPO.SOLICITUD) recambios[t] = (recambios[t] || 0) + (parseNumber(f.v['Precio con IVA']) || 0); });
  tabLF.filas.forEach(f => { const n = String(f.v['Nº factura']).trim(); totalFactura[n] = (totalFactura[n] || 0) + (parseNumber(f.v['Total']) || 0); });
  tabP.filas.forEach(f => {
    const v = f.v, t = clave_(v['Nº trabajo']);
    if (v['Origen'] === ORIGEN.PRESUPUESTO) conPres.add(t);
    if (!enPresupuesto({ trabajo: t, reembolso: v['Reembolso'], noCobrar: v['No cobrar'], sustituida: v['Sustituida por'] }) || v['Precio cliente unitario'] === '') return;
    const cant = v['Cantidad cliente'] !== '' ? v['Cantidad cliente'] : v['Cantidad'] === '' ? 1 : v['Cantidad'];
    totalPres[t] = (totalPres[t] || 0) + totalLinea({ cantidad: cant, precioCliente: v['Precio cliente unitario'] }, iva);
  });
  let iguales = 0;
  tabT.filas.forEach(f => {
    const t = clave_(f.v['Nº trabajo']), a = antes[t] || {}, nf = String(f.v['Nº factura'] || '').replace(/^.*"([^"]+)"\)$/, '$1').trim();
    const factura = nf ? r2(totalFactura[nf]) : f.v['Factura a mano'] !== '' ? r2(f.v['Factura a mano'])
      : String(f.v['Presupuesto'] || '').trim() || conPres.has(t) ? r2(totalPres[t]) : '';
    const viejaF = a.factura === '' ? '' : r2(a.factura), viejaR = r2(a.recambios), nuevaR = r2(recambios[t]);
    const cambios = [];
    if (viejaF !== factura) cambios.push(`Factura ${viejaF === '' ? '—' : viejaF + ' €'} → ${factura === '' ? '—' : factura + ' €'}`);
    if (viejaR !== nuevaR) cambios.push(`Recambios ${viejaR} € → ${nuevaR} € (sin las solicitudes de precio)`);
    if (cambios.length) out.push(`⚠ ${f.v['Nº trabajo']} (${f.v['Mes']}): ${cambios.join('; ')}`);
    else iguales++;
  });
  out.push(`${iguales} trabajo(s) sin ningún cambio de Factura ni Recambios`);
  return out;
}
