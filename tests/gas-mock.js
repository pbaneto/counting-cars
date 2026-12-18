/**
 * Mini simulador de Apps Script para pruebas de humo en Node: carga TODOS los archivos de src/ en un único
 * ámbito global (como hace Apps Script) y simula Sheets/Drive/UrlFetch en memoria.
 * No evalúa fórmulas (las celdas de fórmula valen '' salvo HYPERLINK): sirve para ejecutar los flujos y detectar errores.
 * Filtros como en Sheets: una fila que el filtro oculta (también las vacías de debajo) no guarda fechas ni fórmulas.
 */
const fs = require('fs');
const path = require('path');
const vm = require('vm');

const SRC = path.join(__dirname, '..', 'src');
const ORDEN = ['Config', 'Version', 'Logic', 'Prompts', 'Sheets', 'Log', 'Formulas', 'Drive', 'Gemini', 'Trabajos', 'Piezas', 'Albaranes', 'Facturas', 'Abonos',
  'Triggers', 'Setup', 'Resumen', 'Diagnostico', 'Seed', 'Plantilla', 'Presupuestos', 'Migracion'];

function chain() {
  const f = function () { return p; };
  const p = new Proxy(f, { get: (t, k) => (k === 'then' ? undefined : (k === Symbol.toPrimitive ? () => '' : p)), apply: () => p });
  return p;
}

function colNum(s) { let n = 0; for (const ch of s) n = n * 26 + ch.charCodeAt(0) - 64; return n; }
function parseA1(a1) {
  const m = /^([A-Z]+)(\d+)?(?::([A-Z]+)(\d+)?)?$/.exec(a1);
  const c1 = colNum(m[1]), r1 = Number(m[2] || 1), c2 = m[3] ? colNum(m[3]) : c1, r2 = m[3] ? Number(m[4] || 5000) : r1;
  return [r1, c1, r2 - r1 + 1, c2 - c1 + 1];
}

class Rango {
  constructor(sh, r, c, nr, nc) { Object.assign(this, { sh, r, c, nr, nc }); return new Proxy(this, { get: (t, k) => (k in t ? t[k] : chain()) }); }
  _each(fn) { for (let i = 0; i < this.nr; i++) for (let j = 0; j < this.nc; j++) fn(this.r + i, this.c + j, i, j); }
  // Registro de E/S: en Sheets una lectura hecha tras escribir (sin flush) espera al recálculo de fórmulas.
  _w() { this.sh.ss.io.escrito = true; return this; }
  _r(que) { this.sh.ss.io.leer(`${this.sh.name}.${que}`); }
  getValues() { this._r('getValues'); const o = []; for (let i = 0; i < this.nr; i++) { o.push([]); for (let j = 0; j < this.nc; j++) { const x = this.sh.cell(this.r + i, this.c + j); o[i].push(x ? x.v : ''); } } return o; }
  getFormulas() { this._r('getFormulas'); const o = []; for (let i = 0; i < this.nr; i++) { o.push([]); for (let j = 0; j < this.nc; j++) { const x = this.sh.cell(this.r + i, this.c + j); o[i].push(x ? x.f : ''); } } return o; }
  getValue() { this._r('getValue'); const x = this.sh.cell(this.r, this.c); return x ? x.v : ''; }
  getFormula() { this._r('getFormula'); const x = this.sh.cell(this.r, this.c); return x ? x.f : ''; }
  getRichTextValues() {
    this._r('getRichTextValues');
    const o = [];
    for (let i = 0; i < this.nr; i++) {
      o.push([]);
      for (let j = 0; j < this.nc; j++) {
        const x = this.sh.cell(this.r + i, this.c + j);
        const url = (x && x.url) || null;
        o[i].push({ getText: () => (x ? String(x.v) : ''), getLinkUrl: () => url,
          getRuns: () => (x && x.enlaces ? x.enlaces.map(e => ({ getLinkUrl: () => e.url })) : [{ getLinkUrl: () => url }]) });
      }
    }
    return o;
  }
  setRichTextValues(a) {
    this._each((r, c, i, j) => { this.sh.put(r, c, a[i][j].texto); const x = this.sh.cell(r, c); if (x && a[i][j].url) x.url = a[i][j].url; });
    return this._w();
  }
  setRichTextValue(v) { this.sh.put(this.r, this.c, v.texto); const x = this.sh.cell(this.r, this.c); if (x) x.enlaces = v.enlaces; return this._w(); }
  createFilter() {
    if (this.sh.filtro) throw new Error('Ya hay un filtro en esta hoja.');  // como Sheets: uno por pestaña
    this.sh.filtro = new Filtro(this.sh, this.r, this.c, this.nr, this.nc); return this.sh.filtro;
  }
  getLastRow() { return this.r + this.nr - 1; } getLastColumn() { return this.c + this.nc - 1; }
  getRow() { return this.r; } getColumn() { return this.c; } getNumRows() { return this.nr; } getNumColumns() { return this.nc; }
  getSheet() { return this.sh; } getA1Notation() { return `R${this.r}C${this.c}`; }
  setValues(a) { this._each((r, c, i, j) => this.sh.put(r, c, a[i][j])); return this._w(); }
  setValue(v) { this._each((r, c) => this.sh.put(r, c, v)); return this._w(); }
  setFormulas(a) { this._each((r, c, i, j) => this.sh.put(r, c, a[i][j])); return this._w(); }
  setFormula(f) { this.sh.put(this.r, this.c, f); return this._w(); }
  clearContent() { this._each((r, c) => this.sh.grid.delete(r + ',' + c)); return this._w(); }
  clearFormat() { return this._w(); }
  getDataValidations() { this._r('getDataValidations'); const o = []; for (let i = 0; i < this.nr; i++) { o.push([]); for (let j = 0; j < this.nc; j++) { const x = this.sh.validaciones.get((this.r + i) + ',' + (this.c + j)); o[i].push(x || null); } } return o; }
  clearDataValidations() { this.sh.validacionesLimpiadas.push(this.c); this._each((r, c) => this.sh.validaciones.delete(r + ',' + c)); return this._w(); }
  /** Como Sheets: una casilla de verificación nunca está vacía, vale FALSE aunque nadie la haya tocado. */
  setDataValidation(regla) {
    this._each((r, c) => { this.sh.validaciones.set(r + ',' + c, regla); if (regla && regla.casilla && !this.sh.cell(r, c)) this.sh.put(r, c, false); });
    return this._w();
  }
  setNumberFormat() { return this._w(); }
  // Celdas combinadas como en Sheets: combinar o separar un rango que corta una combinada a medias da error.
  _cortadas() {
    const dentro = m => m.r >= this.r && m.c >= this.c && m.r + m.nr <= this.r + this.nr && m.c + m.nc <= this.c + this.nc;
    const toca = m => m.r < this.r + this.nr && this.r < m.r + m.nr && m.c < this.c + this.nc && this.c < m.c + m.nc;
    if (this.sh.combinadas.some(m => toca(m) && !dentro(m))) throw new Error('Debes seleccionar todas las celdas de un intervalo combinado para combinarlas o separarlas.');
    this.sh.combinadas = this.sh.combinadas.filter(m => !dentro(m));
  }
  merge() { this._cortadas(); this.sh.combinadas.push({ r: this.r, c: this.c, nr: this.nr, nc: this.nc }); return this; }
  insertCells(dim) { if (dim !== 'ROWS') throw new Error('sólo ROWS'); this.sh.desplazarCeldas(this.r, this.c, this.nc, this.nr); return this; }
  deleteCells(dim) { if (dim !== 'ROWS') throw new Error('sólo ROWS'); this.sh.desplazarCeldas(this.r, this.c, this.nc, -this.nr); return this; }
  breakApart() { this._cortadas(); return this; }
  activate() { this.sh.activa = [this.r, this.c]; this.sh.ss.activa = this.sh; return this; }
  /**
   * Como Sheets: ascendente, estable, vacías al final; cada fila se mueve con sus validaciones y enlaces, y en sus
   * fórmulas las referencias relativas a su propia fila pasan a la fila nueva.
   */
  sort(specs) {
    const sh = this.sh, filas = [];
    for (let i = 0; i < this.nr; i++) filas.push(this.r + i);
    const val = (r, c) => { const x = sh.cell(r, c); return x ? x.v : ''; };
    const k = v => (v === '' || v == null ? [3, 0] : Object.prototype.toString.call(v) === '[object Date]' ? [0, v.getTime()] : typeof v === 'number' ? [0, v] : [1, String(v)]);
    const cmp = (a, b) => { for (const s of specs) { const x = k(val(a, s.column)), y = k(val(b, s.column)); const d = x[0] - y[0] || (x[1] < y[1] ? -1 : x[1] > y[1] ? 1 : 0); if (d) return s.ascending === false && x[0] !== 3 && y[0] !== 3 ? -d : d; } return 0; };
    const orden = filas.slice().sort(cmp);
    const celdas = new Map(), vals = new Map();
    orden.forEach((viejo, i) => {
      const nuevo = this.r + i;
      for (let c = this.c; c < this.c + this.nc; c++) {
        const x = sh.cell(viejo, c);
        if (x) celdas.set(nuevo + ',' + c, x.f ? Object.assign({}, x, { f: x.f.replace(new RegExp(`(^|[^$A-Z!])(\\$?[A-Z]{1,3})${viejo}(?!\\d)`, 'g'), `$1$2${nuevo}`) }) : x);
        const v = sh.validaciones.get(viejo + ',' + c);
        if (v) vals.set(nuevo + ',' + c, v);
      }
    });
    this._each((r, c) => { sh.grid.delete(r + ',' + c); sh.validaciones.delete(r + ',' + c); });
    celdas.forEach((x, key) => sh.grid.set(key, x));
    vals.forEach((v, key) => sh.validaciones.set(key, v));
    sh.ordenada = (sh.ordenada || 0) + 1;
    return this._w();
  }
}

class Filtro {
  constructor(sh, r, c, nr, nc) { Object.assign(this, { sh, r, c, nr, nc, criterios: {} }); }
  getRange() { return new Rango(this.sh, this.r, this.c, this.nr, this.nc); }
  getColumnFilterCriteria(col) { return this.criterios[col] || null; }
  removeColumnFilterCriteria(col) { this.quitados = (this.quitados || 0) + 1; delete this.criterios[col]; return this; }
  setColumnFilterCriteria(col, k) { this.criterios[col] = k; return this; }
  remove() { this.sh.filtro = null; }
  /** Criterio de prueba: sólo se ven las filas cuyo valor en esa columna está en la lista. */
  static visibles(lista) { return { visibles: lista }; }
  /** Criterio por fórmula (whenFormulaSatisfied): se ven los valores que la fórmula compara con ="…". */
  static visiblesDe(k) { return k.formula ? [...k.formula.matchAll(/="((?:[^"]|"")*)"/g)].map(m => m[1].replace(/""/g, '"')) : k.visibles.map(String); }
}

class Hoja {
  constructor(ss, name, id) {
    this.ss = ss; this.name = name; this.id = id; this.grid = new Map(); this.maxRows = 1000; this.validacionesLimpiadas = []; this.validaciones = new Map(); this.combinadas = []; this.reglas = []; this.autoajustes = []; this.filasOcultas = new Set(); this.anchos = {}; this.ocultas = []; this.imagenes = [];
    this.filtro = null;
    return new Proxy(this, { get: (t, k, rcv) => (k in t || typeof k === 'symbol' ? Reflect.get(t, k, t) : chain()) });
  }
  cell(r, c) { return this.grid.get(r + ',' + c); }
  getFilter() { this.ss.io.leer(`${this.name}.getFilter`); return this.filtro; }
  hideRows(r, n) { for (let x = r; x < r + (n || 1); x++) this.filasOcultas.add(x); return this; }
  showRows(r, n) { for (let x = r; x < r + (n || 1); x++) this.filasOcultas.delete(x); return this; }
  isRowHiddenByUser(r) { this.ss.io.leer(`${this.name}.isRowHiddenByUser`); return this.filasOcultas.has(r); }
  /** Oculta por filtro o a mano. Como en Sheets (por si acaso también en las ocultas a mano), ahí no se guardan fechas ni fórmulas. */
  oculta(r) { return this.filasOcultas.has(r) || this.ocultaPorFiltro(r); }
  ocultaPorFiltro(r) {
    const f = this.filtro;
    if (!f || r <= f.r || r >= f.r + f.nr) return false;
    return Object.keys(f.criterios).some(c => { const x = this.cell(r, Number(c)); return Filtro.visiblesDe(f.criterios[c]).indexOf(x ? String(x.v).trim() : '') < 0; });
  }
  isRowHiddenByFilter(r) { this.ss.io.leer(`${this.name}.isRowHiddenByFilter`); return this.ocultaPorFiltro(r); }
  put(r, c, v) {
    if (r > this.maxRows) this.maxRows = r;
    const esFecha = Object.prototype.toString.call(v) === '[object Date]';
    if (this.oculta(r) && (esFecha || (typeof v === 'string' && v.startsWith('=')))) return;
    if (typeof v === 'string' && v.startsWith('=')) {
      const h = /^=HYPERLINK\("([^"]*)"[,;]"([^"]*)"\)$/.exec(v);
      this.grid.set(r + ',' + c, { v: h ? h[2] : '', f: v });
    } else if (v === '' || v == null) this.grid.delete(r + ',' + c);
    else this.grid.set(r + ',' + c, { v, f: '' });
  }
  getImages() { return this.imagenes.map(img => Object.assign(img, { remove: () => { this.imagenes = this.imagenes.filter(x => x !== img); } })); }
  insertImage(blob, c, r) { const img = { blob, c, r, script: '', setWidth() { return img; }, setHeight() { return img; }, assignScript(f) { img.script = f; return img; } }; this.imagenes.push(img); return img; }
  getName() { return this.name; } setName(n) { this.name = n; return this; } getSheetId() { return this.id; } getIndex() { return this.ss.sheets.indexOf(this) + 1; }
  activate() { this.ss.activa = this; this.oculto = false; return this; }
  hideSheet() { this.oculto = true; if (this.ss.activa === this) this.ss.activa = this.ss.sheets.find(x => !x.oculto); return this; }
  showSheet() { this.oculto = false; return this; }
  isSheetHidden() { return !!this.oculto; }
  getActiveRange() { return this.activa ? new Rango(this, this.activa[0], this.activa[1], 1, 1) : null; }
  getMaxRows() { this.ss.io.leer(`${this.name}.getMaxRows`); return this.maxRows; }
  insertRowsAfter(n, k) { this.maxRows += k; this.ss.io.escrito = true; }
  /** Desplaza hacia abajo, como Sheets, todo lo que esté en la fila r o a partir de ella. */
  insertRowsBefore(r, k) {
    this.combinadas.forEach(m => { if (m.r >= r) m.r += k; else if (m.r + m.nr > r) m.nr += k; });
    const nuevo = new Map();
    this.grid.forEach((v, key) => {
      const [row, col] = key.split(',').map(Number);
      nuevo.set((row >= r ? row + k : row) + ',' + col, v);
    });
    this.grid = nuevo;
    this.maxRows += k;
    this.ss.io.escrito = true;
  }
  deleteRows(r, k) { for (let i = 0; i < k; i++) this.deleteRow(r); }
  /** Desplaza sólo las columnas c..c+nc-1 desde la fila r: k > 0 inserta k celdas (baja), k < 0 borra -k celdas (sube). */
  desplazarCeldas(r, c, nc, k) {
    const nuevo = new Map();
    this.grid.forEach((v, key) => {
      const [row, col] = key.split(',').map(Number);
      const enCols = col >= c && col < c + nc;
      if (!enCols || row < r) { nuevo.set(key, v); return; }
      if (k < 0 && row < r - k) return;  // celdas borradas
      nuevo.set((row + k) + ',' + col, v);
    });
    this.grid = nuevo;
    this.ss.io.escrito = true;
  }
  /** Borra la fila r y sube todo lo de debajo, como Sheets. */
  deleteRow(r) {
    this.combinadas = this.combinadas.filter(m => !(m.r === r && m.nr === 1));
    this.combinadas.forEach(m => { if (m.r > r) m.r--; else if (m.r + m.nr > r) m.nr--; });
    const nuevo = new Map();
    this.grid.forEach((v, key) => {
      const [row, col] = key.split(',').map(Number);
      if (row !== r) nuevo.set((row > r ? row - 1 : row) + ',' + col, v);
    });
    this.grid = nuevo;
    this.maxRows -= 1;
    this.ss.io.escrito = true;
  }
  /** Desplaza a la derecha, como Sheets, todo lo que esté en la columna c o a partir de ella. */
  insertColumnBefore(c) {
    this.combinadas.forEach(m => { if (m.c >= c) m.c++; else if (m.c + m.nc > c) m.nc++; });  // una combinada que la contiene crece
    const nuevo = new Map();
    this.grid.forEach((v, k) => {
      const [r, col] = k.split(',').map(Number);
      nuevo.set(r + ',' + (col >= c ? col + 1 : col), v);
    });
    this.grid = nuevo;
    this.ss.io.escrito = true;
  }
  /** Mueve las columnas del rango delante de la columna destino (numerada antes de mover), con datos y validaciones. */
  moveColumns(rango, destino) {
    const c = rango.getColumn(), nc = rango.getNumColumns();
    if (this.combinadas.some(m => m.nc > 1)) throw new Error('No se pueden mover columnas que cortan celdas combinadas.');
    const total = Math.max(this.getMaxColumns(), destino);
    const orden = [];
    for (let x = 1; x <= total; x++) orden.push(x);
    const movidas = orden.splice(c - 1, nc);
    orden.splice(orden.indexOf(destino) < 0 ? orden.length : orden.indexOf(destino), 0, ...movidas);
    const nueva = {};
    orden.forEach((viejo, i) => { nueva[viejo] = i + 1; });
    const mover = mapa => { const m = new Map(); mapa.forEach((v, k) => { const [r, col] = k.split(',').map(Number); m.set(r + ',' + nueva[col], v); }); return m; };
    this.grid = mover(this.grid);
    this.validaciones = mover(this.validaciones);
    this.ocultas = (this.ocultas || []).map(x => nueva[x]);
    this.ss.io.escrito = true;
  }
  // El autoajuste del simulador deja 60 px: como en Sheets, puede quedarse corto para un título largo.
  autoResizeColumns(c, n) { this.autoajustes.push([c, n]); for (let x = c; x < c + n; x++) this.anchos[x] = 60; return this; }
  getColumnWidth(c) { return this.anchos[c] || 100; }
  setColumnWidth(c, w) { this.anchos[c] = w; return this; }
  showColumns(c, n) { this.ocultas = (this.ocultas || []).filter(x => x < c || x >= c + (n || 1)); }
  hideColumns(c, n) { this.ocultas = this.ocultas || []; for (let x = c; x < c + (n || 1); x++) if (!this.ocultas.includes(x)) this.ocultas.push(x); }
  /** Borra la columna c y mueve a la izquierda todo lo que está a su derecha, como Sheets. */
  deleteColumn(c) {
    this.combinadas = this.combinadas.filter(m => !(m.c === c && m.nc === 1));
    this.combinadas.forEach(m => { if (m.c > c) m.c--; else if (m.c + m.nc > c) m.nc--; });
    const nuevo = new Map();
    this.grid.forEach((v, k) => {
      const [r, col] = k.split(',').map(Number);
      if (col !== c) nuevo.set(r + ',' + (col > c ? col - 1 : col), v);
    });
    this.grid = nuevo;
    this.ss.io.escrito = true;
  }
  appendRow(fila) { let m = 0; this.grid.forEach((x, k) => { const r = Number(k.split(',')[0]); if (r > m) m = r; }); fila.forEach((v, i) => this.put(m + 1, i + 1, v)); return this; }
  getLastRow() { this.ss.io.leer(`${this.name}.getLastRow`); let m = 0; this.grid.forEach((x, k) => { const r = Number(k.split(',')[0]); if (r > m) m = r; }); return m; }
  getMaxColumns() { return Math.max(26, this.getLastColumn()); }
  getLastColumn() { let m = 0; this.grid.forEach((x, k) => { const c = Number(k.split(',')[1]); if (c > m) m = c; }); return m; }
  getDataRange() { return new Rango(this, 1, 1, Math.max(this.getLastRow(), 1), Math.max(this.getLastColumn(), 1)); }
  getRange(a, b, c, d) { if (typeof a === 'string') { const [r, cc, nr, nc] = parseA1(a); return new Rango(this, r, cc, nr, nc); } return new Rango(this, a, b, c || 1, d || 1); }
  getRangeList(a1s) { const rs = a1s.map(a => this.getRange(a)); return { getRanges: () => rs, activate: () => { this.seleccion = rs.map(r => r.r); rs[0].activate(); } }; }
  getProtections() { return []; } getCharts() { return []; } newChart() { return chain(); } insertChart() {} removeChart() {} setTabColor() {}
  /** Como Sheets: una regla de formato condicional no puede leer otra pestaña, ni directamente ni con un rango con nombre. */
  getConditionalFormatRules() { return this.reglas; }
  setConditionalFormatRules(reglas) {
    this.reglas = reglas;
    reglas.forEach(({ formula }) => {
      const f = String(formula).replace(/"[^"]*"/g, '""');
      const ajeno = Object.keys(this.ss.namedRanges).filter(n => this.ss.namedRanges[n] !== this.name && new RegExp(`\\b${n}\\b`).test(f));
      if (f.includes('!') || ajeno.length) throw new Error(`La regla de formato condicional no puede hacer referencia a una hoja diferente. (${this.name}: ${formula})`);
    });
  }
  clear() { this.grid.clear(); }
  valor(r, c) { const x = this.cell(r, c); return x ? x.v : ''; }
}

function crearEntorno(opts = {}) {
  const log = { toasts: [], alerts: [], logger: [], fetch: [], console: [], dialogos: [] };
  let idSeq = 1;
  const io = { escrito: false, lecturasTrasEscribir: [], leer(que) { if (io.escrito) io.lecturasTrasEscribir.push(que); } };
  const ss = { sheets: [], namedRanges: {}, io, getSpreadsheetLocale: () => { io.leer('getSpreadsheetLocale'); return opts.locale || 'en_US'; }, toast: (m, t) => log.toasts.push(m), getId: () => 'SS', setSpreadsheetTimeZone() {},
    getActiveSheet: () => ss.activa || ss.sheets[0],
    setNamedRange(nombre, rango) { ss.namedRanges[nombre] = rango.getSheet().getName(); }, getRangeByName(n) { return ss.namedRanges[n] ? {} : null; }, removeNamedRange(n) { delete ss.namedRanges[n]; }, setActiveSheet() {}, moveActiveSheet() {} };
  const validacion = () => {
    const b = { casilla: false, lista: null, requireCheckbox() { b.casilla = true; return b; }, requireValueInList(l) { b.lista = l; return p; }, build() { return { casilla: b.casilla, lista: b.lista }; } };
    const p = new Proxy(b, { get: (t, k) => (k in t ? t[k] : () => p) });
    return p;
  };
  const reglaCF = () => {
    const b = { formula: '', whenFormulaSatisfied(f) { b.formula = f; return p; }, build() { const f = b.formula; return { formula: f, getBooleanCondition: () => (f ? { getCriteriaValues: () => [f] } : null) }; } };
    const p = new Proxy(b, { get: (t, k) => (k in t ? t[k] : () => p) });
    return p;
  };
  ss.getSheets = () => ss.sheets;
  ss.getSheetByName = n => ss.sheets.find(s => s.name === n) || null;
  ss.insertSheet = (n, i) => {
    if (ss.sheets.some(x => x.name === n)) throw new Error(`Ya existe una hoja con el nombre "${n}".`);
    const s = new Hoja(ss, n, idSeq++); ss.sheets.splice(i == null ? ss.sheets.length : i, 0, s); ss.activa = s; return s;
  };
  ss.deleteSheet = s => { ss.sheets = ss.sheets.filter(x => x !== s); if (ss.activa === s) ss.activa = ss.sheets.find(x => !x.oculto); };
  ss.insertSheet('Hoja 1');

  // Drive simulado
  const carpetas = {}, archivos = {};
  const mkFolder = (id, nombre) => {
    const f = { id, nombre, ficheros: [], getId: () => id, getName: () => nombre,
      getFiles() { let i = 0; const l = f.ficheros; return { hasNext: () => i < l.length, next: () => l[i++] }; },
      subcarpetas: [],
      getParents() { return { hasNext: () => true, next: () => carpetas.PADRE }; },
      getFoldersByName(n) { const l = f.subcarpetas.filter(x => x.nombre === n); let i = 0; return { hasNext: () => i < l.length, next: () => l[i++] }; },
      createFolder(n) { const nf = mkFolder('F' + idSeq++, n); f.subcarpetas.push(nf); return nf; },
      createFile(blob) { const a = mkFile('PDF' + idSeq++, blob.nombre, blob.mime, id); a.contenido = blob.contenido; return a; } };
    carpetas[id] = f; return f;
  };
  mkFolder('PADRE', 'padre');
  const mkFile = (id, nombre, mime, carpetaId) => {
    const file = { id, nombre, carpeta: carpetaId, getId: () => id, getName: () => nombre, getMimeType: () => mime,
      getBlob: () => ({ getContentType: () => mime, getBytes: () => Object.assign([1, 2, 3], { nombre }) }),
      isTrashed: () => !!file.papelera, getDateCreated: () => file.creado || new Date(),
      setTrashed(v) { file.papelera = v; if (v) carpetas[file.carpeta].ficheros = carpetas[file.carpeta].ficheros.filter(x => x !== file); },
      moveTo(dest) { carpetas[file.carpeta].ficheros = carpetas[file.carpeta].ficheros.filter(x => x !== file); dest.ficheros.push(file); file.carpeta = dest.id; } };
    archivos[id] = file; carpetas[carpetaId].ficheros.push(file); return file;
  };

  const props = {};
  const ctx = {
    console: { log: m => log.console.push(String(m)), warn: m => log.console.push(String(m)), error: m => log.console.push(String(m)) },
    Logger: { log: m => log.logger.push(m) },
    SpreadsheetApp: { newFilterCriteria: () => { const b = { formula: '', whenFormulaSatisfied(f) { b.formula = f; return b; }, build() { const f = b.formula; return { formula: f, getCriteriaValues: () => [f] }; } }; return b; },
      getActiveSpreadsheet: () => ss, openById: () => ss, flush() { io.escrito = false; }, newDataValidation: validacion, newConditionalFormatRule: reglaCF,
      newRichTextValue: () => { const v = { texto: '', url: null, enlaces: [], setText(t) { v.texto = t; return v; },
        setLinkUrl(a, b, c) { if (c === undefined) v.url = a; else v.enlaces.push({ texto: v.texto.slice(a, b), url: c }); return v; }, build() { return v; } }; return v; },
      ProtectionType: { RANGE: 'RANGE' }, InterpolationType: { NUMBER: 'NUMBER' }, BorderStyle: { SOLID_MEDIUM: 'SOLID_MEDIUM' }, CopyPasteType: { PASTE_FORMAT: 'F', PASTE_DATA_VALIDATION: 'V' }, Dimension: { ROWS: 'ROWS', COLUMNS: 'COLUMNS' }, getUi: () => ({ alert: (a, b) => { log.alerts.push([a, b]); return log.respuestaAlert || 'OK'; }, showModalDialog: (h, t) => { if (log.sinPermisoDialogos) throw new Error('No tienes permiso para llamar a Ui.showModalDialog. Permisos necesarios: https://www.googleapis.com/auth/script.container.ui'); log.dialogos.push([t, h.contenido]); }, createMenu: chain,
        prompt: () => ({ getSelectedButton: () => (log.respuestaPrompt ? 'OK' : 'CANCEL'), getResponseText: () => log.respuestaPrompt || '' }), ButtonSet: { OK: 1, OK_CANCEL: 2, YES_NO_CANCEL: 3 }, Button: { OK: 'OK', YES: 'YES', NO: 'NO', CANCEL: 'CANCEL', CLOSE: 'CLOSE' } }) },
    Drive: { Files: { update: (meta, id, blob) => { const f = archivos[id]; f.contenido = blob.contenido; f.nombre = meta.name; f.versiones = (f.versiones || 1) + 1; return f; } } },
    DriveApp: { getFolderById: id => { if (!carpetas[id]) throw new Error('carpeta inexistente ' + id); return carpetas[id]; },
      getFileById: id => archivos[id], getRootFolder: () => carpetas.PADRE,
      getFoldersByName: n => { const l = Object.values(carpetas).filter(x => x.nombre === n); let i = 0; return { hasNext: () => i < l.length, next: () => l[i++] }; },
      searchFiles: q => { const t = (/title contains '([^']*)'/.exec(q) || [])[1] || ''; const l = Object.values(archivos).filter(a => !a.papelera && String(a.nombre).includes(t)); let i = 0; return { hasNext: () => i < l.length, next: () => l[i++] }; } },
    HtmlService: { createHtmlOutput: contenido => { const o = { contenido, setWidth: () => o, setHeight: () => o }; return o; } },
    UrlFetchApp: { fetchAll: reqs => reqs.map(r => { log.fetch.push(r); const x = opts.gemini(r); return { getResponseCode: () => x.code || 200, getContentText: () => x.body }; }) },
    Utilities: { formatDate: (d, tz, f) => { const s = new Intl.DateTimeFormat('sv-SE', { timeZone: tz, year: 'numeric', month: '2-digit', day: '2-digit' }).format(d); return f === 'yyyy-MM-dd' ? s : s; },
      base64Encode: b => (b && b.nombre) || 'AAAA', sleep() {},
      // HTML -> PDF simulado: el "PDF" guarda el HTML para poder comprobar lo que lleva.
      base64Decode: s => Buffer.from(s, 'base64'),
      newBlob: (contenido, mime, nombre) => { const b = { contenido, mime, nombre, getAs(m) { return Object.assign({}, b, { mime: m, getAs: b.getAs, setName: b.setName }); }, setName(n) { this.nombre = n; return this; } }; return b; } },  // el "contenido" de un PDF simulado es su nombre
    PropertiesService: { getScriptProperties: () => ({ getProperty: k => props[k] || null, setProperty: (k, v) => { props[k] = String(v); }, deleteProperty: k => { delete props[k]; } }) },
    LockService: { getScriptLock: () => ({ tryLock: () => true, releaseLock() {} }) },
    Session: { getEffectiveUser: () => ({ getEmail: () => 'test@example.com' }) },
    ScriptApp: { newTrigger: chain, getProjectTriggers: () => [], deleteTrigger() {} },
  };
  vm.createContext(ctx);
  ORDEN.concat(opts.privado ? ['private'] : []).forEach(n => {
    const f = n === 'private' ? path.join(opts.privadoRuta) : path.join(SRC, n + '.js');
    vm.runInContext(fs.readFileSync(f, 'utf8'), ctx, { filename: f });
  });
  const run = code => vm.runInContext(code, ctx);
  props.SPREADSHEET_ID = 'SS';
  return { ctx, ss, log, run, props, mkFolder, mkFile, carpetas, archivos };
}

module.exports = { crearEntorno, Filtro };
