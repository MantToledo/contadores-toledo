// Lectura y escritura del Excel mensual (.xlsm) sin perder gráficos, tablas ni macros.
// Se edita directamente el XML del archivo con JSZip.
const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const NSR = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

export const MESES = ['Ene', 'Feb', 'Mar', 'Abr', 'May', 'Jun', 'Jul', 'Ago', 'Sep', 'Oct', 'Nov', 'Dic'];
export const colNum = s => { let n = 0; for (const ch of s) n = n * 26 + ch.charCodeAt(0) - 64; return n; };
export const colLet = n => { let s = ''; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = (n - m - 1) / 26; } return s; };
const partir = ref => { const m = /^([A-Z]+)(\d+)$/.exec(ref); return [m[1], +m[2]]; };
export const serialFecha = (y, m, d = 1) => (Date.UTC(y, m - 1, d) - Date.UTC(1899, 11, 30)) / 86400000;
export function fechaDeSerial(n) { const d = new Date(Date.UTC(1899, 11, 30) + Math.round(n) * 86400000); return d.toISOString().slice(0, 10); }

// Columnas de datos de la hoja "contadores" que gestiona la app (AI, AN, AO están vacías en todos los meses)
import { COLS } from './calculo.js';
export { COLS };

// Desplaza referencias A1 de una fórmula (para "des-compartir" fórmulas compartidas)
export function desplazar(f, dr, dc) {
  let out = '', i = 0;
  while (i < f.length) {
    if (f[i] === '"') { const j = f.indexOf('"', i + 1); out += f.slice(i, j + 1); i = j + 1; continue; }
    const m = /^(\$?)([A-Z]{1,3})(\$?)(\d+)/.exec(f.slice(i));
    const ant = i > 0 ? f[i - 1] : '';
    if (m && !/[A-Za-z0-9_.]/.test(ant) && f[i + m[0].length] !== '(') {
      const c = m[1] ? m[2] : colLet(colNum(m[2]) + dc);
      const r = m[3] ? m[4] : String(+m[4] + dr);
      out += m[1] + c + m[3] + r; i += m[0].length; continue;
    }
    out += f[i]; i++;
  }
  return out;
}

class Hoja {
  constructor(libro, ruta, xml) {
    this.libro = libro; this.ruta = ruta;
    this.doc = new DOMParser().parseFromString(xml, 'application/xml');
    this.sd = this.doc.getElementsByTagNameNS(NS, 'sheetData')[0];
    this.filas = new Map(); this.celdas = new Map();
    for (const row of Array.from(this.sd.children)) {
      this.filas.set(+row.getAttribute('r'), row);
      for (const c of Array.from(row.children)) this.celdas.set(c.getAttribute('r'), c);
    }
  }
  el(ref, crear = true) {
    let c = this.celdas.get(ref);
    if (c || !crear) return c || null;
    const [col, r] = partir(ref);
    let row = this.filas.get(r);
    if (!row) {
      row = this.doc.createElementNS(NS, 'row'); row.setAttribute('r', r);
      const sig = [...this.filas.keys()].filter(k => k > r).sort((a, b) => a - b)[0];
      this.sd.insertBefore(row, sig ? this.filas.get(sig) : null); this.filas.set(r, row);
    }
    c = this.doc.createElementNS(NS, 'c'); c.setAttribute('r', ref);
    const n = colNum(col);
    const sig = Array.from(row.children).find(x => colNum(partir(x.getAttribute('r'))[0]) > n);
    row.insertBefore(c, sig || null); this.celdas.set(ref, c);
    return c;
  }
  leer(ref) {
    const c = this.el(ref, false); if (!c) return { v: null, f: null };
    const f = c.getElementsByTagNameNS(NS, 'f')[0], v = c.getElementsByTagNameNS(NS, 'v')[0];
    const t = c.getAttribute('t'); let val = v ? v.textContent : null;
    if (t === 's' && val !== null) val = this.libro.sst[+val];
    else if (t === 'inlineStr') val = c.textContent;
    else if (t !== 'str' && t !== 'e' && t !== 'b' && val !== null && val !== '') val = +val;
    if (t === 'str' && val === null) val = '';
    return { v: val, f: f ? (f.textContent || '(compartida)') : null, t, compartida: f && f.getAttribute('t') === 'shared' };
  }
  // Convierte un grupo de fórmula compartida en fórmulas normales (si la celda es la principal)
  descompartir(c) {
    const f = c.getElementsByTagNameNS(NS, 'f')[0];
    if (!f || f.getAttribute('t') !== 'shared' || !f.getAttribute('ref')) return;
    const si = f.getAttribute('si'), base = f.textContent;
    const [c0, r0] = partir(c.getAttribute('r'));
    for (const [ref, cel] of this.celdas) {
      const g = cel.getElementsByTagNameNS(NS, 'f')[0];
      if (!g || g.getAttribute('t') !== 'shared' || g.getAttribute('si') !== si) continue;
      const [cc, rr] = partir(ref);
      const nf = this.doc.createElementNS(NS, 'f'); nf.textContent = desplazar(base, rr - r0, colNum(cc) - colNum(c0));
      cel.replaceChild(nf, g);
    }
  }
  limpiar(c) {
    this.descompartir(c);
    while (c.firstChild) c.removeChild(c.firstChild);
    c.removeAttribute('t');
  }
  num(ref, x) {
    const c = this.el(ref); this.limpiar(c);
    if (x === null || x === undefined || x === '' || !isFinite(x)) return;
    const v = this.doc.createElementNS(NS, 'v'); v.textContent = String(x); c.appendChild(v);
  }
  texto(ref, s) {
    const c = this.el(ref); this.limpiar(c);
    if (s === null || s === '') return;
    c.setAttribute('t', 'inlineStr');
    const is = this.doc.createElementNS(NS, 'is'), t = this.doc.createElementNS(NS, 't');
    t.textContent = s; is.appendChild(t); c.appendChild(is);
  }
  formula(ref, f) {
    const c = this.el(ref); this.limpiar(c);
    const e = this.doc.createElementNS(NS, 'f'); e.textContent = f.replace(/^=/, ''); c.appendChild(e);
  }
  // Sustituye la fórmula por su último valor calculado (equivale a "Pegar valores")
  congelar(ref) {
    const r = this.leer(ref);
    if (!r.f) return 'sin';
    if (r.v === null || r.v === '') { this.num(ref, null); return 'vacio'; }
    if (typeof r.v === 'number') this.num(ref, r.v);
    else if (r.t === 'e') { const c = this.el(ref); this.limpiar(c); c.setAttribute('t', 'e'); const v = this.doc.createElementNS(NS, 'v'); v.textContent = r.v; c.appendChild(v); }
    else this.texto(ref, String(r.v));
    return 'ok';
  }
  amarillo(ref) { const c = this.el(ref); c.setAttribute('s', this.libro.estiloAmarillo(+(c.getAttribute('s') || 0))); }
  xml() { return new XMLSerializer().serializeToString(this.doc); }
}

export class Libro {
  static async abrir(buf) {
    const L = new Libro(); L.zip = await JSZip.loadAsync(buf);
    const wb = await L.zip.file('xl/workbook.xml').async('string');
    const rels = await L.zip.file('xl/_rels/workbook.xml.rels').async('string');
    L.wbDoc = new DOMParser().parseFromString(wb, 'application/xml');
    const rd = new DOMParser().parseFromString(rels, 'application/xml');
    const destino = {};
    for (const r of Array.from(rd.getElementsByTagName('Relationship'))) destino[r.getAttribute('Id')] = r.getAttribute('Target');
    L.rutas = {};
    for (const s of Array.from(L.wbDoc.getElementsByTagNameNS(NS, 'sheet'))) {
      let t = destino[s.getAttributeNS(NSR, 'id')]; t = t.startsWith('/') ? t.slice(1) : 'xl/' + t;
      L.rutas[s.getAttribute('name')] = t;
    }
    L.sst = [];
    const sf = L.zip.file('xl/sharedStrings.xml');
    if (sf) {
      const sd = new DOMParser().parseFromString(await sf.async('string'), 'application/xml');
      for (const si of Array.from(sd.getElementsByTagNameNS(NS, 'si')))
        L.sst.push(Array.from(si.getElementsByTagNameNS(NS, 't')).map(t => t.textContent).join(''));
    }
    L.hojas = {};
    return L;
  }
  async hoja(nombre) {
    if (!this.hojas[nombre]) {
      const ruta = this.rutas[nombre]; if (!ruta) throw new Error('No existe la hoja "' + nombre + '" en el Excel');
      this.hojas[nombre] = new Hoja(this, ruta, await this.zip.file(ruta).async('string'));
    }
    return this.hojas[nombre];
  }
  async cargarEstilos() {
    this.stDoc = new DOMParser().parseFromString(await this.zip.file('xl/styles.xml').async('string'), 'application/xml');
    this.mapaAm = new Map();
    const fills = this.stDoc.getElementsByTagNameNS(NS, 'fills')[0];
    const f = this.stDoc.createElementNS(NS, 'fill'), p = this.stDoc.createElementNS(NS, 'patternFill');
    p.setAttribute('patternType', 'solid');
    const fg = this.stDoc.createElementNS(NS, 'fgColor'); fg.setAttribute('rgb', 'FFFFFF00');
    const bg = this.stDoc.createElementNS(NS, 'bgColor'); bg.setAttribute('indexed', '64');
    p.appendChild(fg); p.appendChild(bg); f.appendChild(p); fills.appendChild(f);
    this.fillAm = fills.getElementsByTagNameNS(NS, 'fill').length - 1;
    fills.setAttribute('count', this.fillAm + 1);
    this.xfs = this.stDoc.getElementsByTagNameNS(NS, 'cellXfs')[0];
  }
  estiloAmarillo(s) {
    if (this.mapaAm.has(s)) return this.mapaAm.get(s);
    const lista = this.xfs.getElementsByTagNameNS(NS, 'xf');
    const n = lista[s].cloneNode(true);
    n.setAttribute('fillId', this.fillAm); n.setAttribute('applyFill', '1');
    this.xfs.appendChild(n);
    const id = String(this.xfs.getElementsByTagNameNS(NS, 'xf').length - 1);
    this.xfs.setAttribute('count', id * 1 + 1);
    this.mapaAm.set(s, id); return id;
  }
  async guardar() {
    for (const h of Object.values(this.hojas)) this.zip.file(h.ruta, h.xml());
    if (this.stDoc) this.zip.file('xl/styles.xml', new XMLSerializer().serializeToString(this.stDoc));
    // Recalcular todo al abrir y eliminar la cadena de cálculo (se regenera sola)
    let cp = this.wbDoc.getElementsByTagNameNS(NS, 'calcPr')[0];
    if (!cp) { cp = this.wbDoc.createElementNS(NS, 'calcPr'); this.wbDoc.documentElement.appendChild(cp); }
    cp.setAttribute('fullCalcOnLoad', '1');
    this.zip.file('xl/workbook.xml', new XMLSerializer().serializeToString(this.wbDoc));
    if (this.zip.file('xl/calcChain.xml')) {
      this.zip.remove('xl/calcChain.xml');
      let r = await this.zip.file('xl/_rels/workbook.xml.rels').async('string');
      r = r.replace(/<Relationship [^>]*calcChain[^>]*\/>/, '');
      this.zip.file('xl/_rels/workbook.xml.rels', r);
      let ct = await this.zip.file('[Content_Types].xml').async('string');
      ct = ct.replace(/<Override [^>]*calcChain[^>]*\/>/, '');
      this.zip.file('[Content_Types].xml', ct);
    }
    return this.zip.generateAsync({ type: 'blob', compression: 'DEFLATE', mimeType: 'application/vnd.ms-excel.sheet.macroEnabled.12' });
  }
}

// ---------- Importar un Excel mensual existente ----------
const numDe = x => typeof x === 'number' ? x : (typeof x === 'string' && x.trim() !== '' && isFinite(+x.replace(',', '.')) ? +x.replace(',', '.') : null);
const DESC_RE = /^\+?\s*([\d.]+)\s*-\s*([\d.]+)\s*\+\s*([\d.]+)\s*-\s*([\d.]+)\s*$/;
export async function importar(buf) {
  const L = await Libro.abrir(buf);
  const h = await L.hoja('contadores');
  const k1 = h.leer('K1').v;
  if (typeof k1 !== 'number') throw new Error('La celda K1 de "contadores" no contiene el mes');
  const mes = fechaDeSerial(k1).slice(0, 7);
  const [y, m] = mes.split('-').map(Number);
  const nd = new Date(Date.UTC(y, m, 0)).getUTCDate();
  const dias = {};
  for (let d = 0; d <= nd; d++) {
    const fecha = d === 0 ? new Date(Date.UTC(y, m - 1, 0)).toISOString().slice(0, 10) : `${mes}-${String(d).padStart(2, '0')}`;
    const v = {};
    for (const c of COLS) { if (c === 'U' || c === 'X') continue; const x = numDe(h.leer(c + (7 + d)).v); if (x !== null) v[c] = x; }
    const fila = { v };
    if (d > 0) { const f = h.leer('AW' + (7 + d)).f; const mm = f && DESC_RE.exec(f); if (mm) fila.desc = { antes: +mm[2], despues: +mm[3] }; }
    dias[fecha] = fila;
  }
  return { mes, dias };
}

// Datos básicos de una plantilla
export async function infoPlantilla(buf, nombre = '') {
  const L = await Libro.abrir(buf);
  const h = await L.hoja('contadores');
  const k1 = h.leer('K1').v, l4 = h.leer('L4').v;
  const anio = typeof l4 === 'number' ? +fechaDeSerial(l4).slice(0, 4) : typeof k1 === 'number' ? +fechaDeSerial(k1).slice(0, 4) : null;
  if (!anio) throw new Error('No se reconoce el año de la plantilla (contadores!L4 / K1)');
  for (const n of ['agua', 'agua anual', 'Electricidad LT', 'Electricidad anual LT', 'Utilidades anual LT', 'Utilidades anual LG', 'Utilid. anual LT Comp', 'Utilid. anual LG Comp', 'CONSUMO GAS'])
    if (!L.rutas[n]) throw new Error('A la plantilla le falta la hoja "' + n + '"');
  const rev = (/REV\s*\d+/i.exec(nombre) || ['REV6'])[0].toUpperCase().replace(/\s/g, '');
  return { anio, mesK1: typeof k1 === 'number' ? fechaDeSerial(k1).slice(0, 7) : null, rev };
}

// ---------- Exportar ----------
// plantilla: ArrayBuffer del Excel del año (el último guardado con los datos manuales)
// resumenes[0..11]: resumen de cada mes calculado con la base de datos (o null si no hay datos)
export async function exportar(plantilla, { mes, filas, amar, aw, resumenes, nombrePlantilla = '', recalcular = false, corregir = true }) {
  const L = await Libro.abrir(plantilla); await L.cargarEstilos();
  const info = await infoPlantilla(plantilla, nombrePlantilla);
  const [y, m] = mes.split('-').map(Number);
  if (info.anio !== y) throw new Error(`La plantilla es del año ${info.anio}. Suba en «Plantilla Excel» la plantilla del año ${y}.`);
  const informe = { plantilla: info, meses: [], pendientes: [], correcciones: [], avisos: [] };
  const h = await L.hoja('contadores');

  // 1) Meses anteriores al exportado: valores (base de datos o plantilla)
  for (let mi = 0; mi < m - 1; mi++) informe.meses.push(await escribirMesAnterior(L, mi, resumenes[mi], recalcular, informe));
  // 2) Mes exportado y siguientes: fórmulas que leen la hoja «contadores»
  for (let mi = m - 1; mi < 12; mi++) await escribirFormulasMes(L, mi);

  // 3) Hoja «contadores»
  h.num('K1', serialFecha(y, m, 1));
  for (let i = 0; i <= 31; i++) {
    const r = 7 + i;
    for (const c of COLS) { const x = filas[i][c]; h.num(c + r, x === undefined ? null : x); if (amar[i].has(c)) h.amarillo(c + r); }
    [['BI', 'S'], ['BJ', 'T'], ['BK', 'U'], ['BL', 'V'], ['BM', 'W'], ['BN', 'X']].forEach(([d, o]) => h.formula(d + r, `IF(${o}${r}="","",${o}${r}/1000)`));
  }
  // Fórmulas de consumo diario regeneradas (en la plantilla había celdas fijas a 0: AS10, AU13, AZ25)
  const DIF = { AR: 'B', AS: 'C', AT: 'D', AU: 'E', AV: 'F', AX: 'H', AY: 'I', AZ: 'J', BA: 'K', BB: 'L', BC: 'M', BD: 'N', BE: 'O', BF: 'P', BG: 'Q',
    BU: 'AE', BV: 'AF', BW: 'AG', BX: 'AH', BY: 'AI', BZ: 'AJ', CA: 'AK', CB: 'AL', CC: 'AM', CD: 'AN', CE: 'AO' };
  for (let r = 8; r <= 38; r++) {
    for (const [d, o] of Object.entries(DIF)) h.formula(d + r, `${o}${r}-${o}${r - 1}`);
    h.formula('BH' + r, `R${r}`); h.formula('BP' + r, `Z${r - 1}-Z${r}`);
    [['BQ', 'AA'], ['BR', 'AB'], ['BS', 'AC'], ['BT', 'AD']].forEach(([d, o]) => h.formula(d + r, `${o}${r}`));
  }
  for (let r = 8; r <= 40; r++) h.formula('AW' + r, aw[r] || `G${r - 1}-G${r}`);
  informe.correcciones.push('Hoja «contadores»: fórmulas de consumo diario regeneradas (había valores fijos a 0 en AS10, AU13 y AZ25 en todos los meses de 2026).');

  // 4) Iberdrola (manual): se vacía si la plantilla es de otro mes
  if (info.mesK1 !== mes) { const e = await L.hoja('Electricidad LT'); for (let d = 1; d <= 31; d++) e.num('B' + (2 + d), null); }

  if (corregir) await corregirPlantilla(L, informe);
  const yy = String(y).slice(2), mm = String(m).padStart(2, '0');
  return { blob: await L.guardar(), informe, nombre: `${yy}${mm}_CONT_${MESES[m - 1]}-${yy} - ${info.rev}.xlsm` };
}

const IFK = (cab, expr) => `IF(contadores!$K$1=${cab},${expr},"")`;
async function escribirFormulasMes(L, mi) {
  const a = colLet(13 + mi), u = colLet(12 + mi), g = colLet(3 + mi), cp = colLet(6 + mi), e = 10 + mi;
  const ag = await L.hoja('agua anual');
  for (let r = 5; r <= 18; r++) ag.formula(a + r, IFK(`${a}$4`, `agua!$D${r - 2}`));
  const lt = await L.hoja('Utilidades anual LT'), k = `${u}$4`;
  lt.formula(u + 9, IFK(k, `'agua anual'!${a}6`)); lt.formula(u + 10, IFK(k, `'agua anual'!${a}15`));
  lt.formula(u + 11, IFK(k, `SUM(${u}9:${u}10)`)); lt.formula(u + 12, IFK(k, `('CONSUMO GAS'!${g}123)/100`));
  lt.formula(u + 13, IFK(k, `('Electricidad anual LT'!$E${e})/100`));
  lt.formula(u + 17, IFK(k, `${u}9/${u}5`)); lt.formula(u + 18, IFK(k, `${u}10/${u}5`)); lt.formula(u + 19, IFK(k, `${u}11/${u}5`));
  lt.formula(u + 20, IFK(k, `(${u}12*100)/(${u}5*1000)`)); lt.formula(u + 21, IFK(k, `(${u}13*100)/(${u}5*1000)`));
  const lg = await L.hoja('Utilidades anual LG'), k5 = `${u}$5`;
  lg.formula(u + 11, IFK(k5, `'agua anual'!${a}14`)); lg.formula(u + 12, IFK(k5, `'agua anual'!${a}13`));
  lg.formula(u + 13, IFK(k5, `SUM(${u}11:${u}12)`)); lg.formula(u + 14, IFK(k5, `('CONSUMO GAS'!${g}127)*10`));
  lg.formula(u + 19, IFK(k5, `${u}11/${u}6`)); lg.formula(u + 20, IFK(k5, `${u}12/${u}6`)); lg.formula(u + 21, IFK(k5, `${u}13/${u}6`));
  lg.formula(u + 22, IFK(k5, `(${u}14*100)/(${u}6*1000)`)); lg.formula(u + 23, IFK(k5, `(${u}8*100)/(${u}6*1000)`));
  const c1 = await L.hoja('Utilid. anual LT Comp'), c2 = await L.hoja('Utilid. anual LG Comp'), kc = `${cp}$4`;
  [[40, 5], [41, 17], [42, 18], [43, 19], [44, 20], [45, 21]].forEach(([r, s]) => c1.formula(cp + r, IFK(kc, `'Utilidades anual LT'!${u}${s}`)));
  [[40, 6], [41, 19], [42, 20], [43, 21], [44, 22], [45, 23]].forEach(([r, s]) => c2.formula(cp + r, IFK(kc, `'Utilidades anual LG'!${u}${s}`)));
  const el = await L.hoja('Electricidad anual LT'), kd = `$D${e}`;
  [['E', 'B'], ['F', 'C'], ['G', 'D'], ['H', 'E'], ['I', 'F'], ['K', 'H'], ['L', 'I'], ['M', 'J'], ['N', 'K'], ['O', 'L']]
    .forEach(([c, s]) => el.formula(c + e, IFK(kd, `'Electricidad LT'!$${s}$37`)));
  const gs = await L.hoja('CONSUMO GAS');
  gs.formula(g + 118, IFK(`${g}$4`, 'contadores!$AW$47')); gs.formula(g + 125, IFK(`${g}$4`, 'contadores!$AX$47'));
}

// Mes anterior al exportado. Si la plantilla ya tiene el mes en valores fijos se conserva (salvo «recalcular»);
// si no, se escribe con la base de datos. Lo que la base de datos no tiene (Iberdrola, queso…) se toma de la plantilla.
async function escribirMesAnterior(L, mi, R, recalcular, informe) {
  const a = colLet(13 + mi), u = colLet(12 + mi), g = colLet(3 + mi), cp = colLet(6 + mi), e = 10 + mi;
  const ag = await L.hoja('agua anual');
  const c0 = ag.leer(a + 5);
  const fijo = !c0.f && typeof c0.v === 'number';
  const nombre = MESES[mi];
  const usarBD = R && R.nLect > 0 && (recalcular || !fijo);
  const pend = n => informe.pendientes.push(`${nombre}: ${n}`);
  const congelarOPend = (h, ref, n) => { const x = h.congelar(ref); if (x === 'vacio') pend(n); };
  const el = await L.hoja('Electricidad anual LT'), gs = await L.hoja('CONSUMO GAS');
  const lt = await L.hoja('Utilidades anual LT'), lg = await L.hoja('Utilidades anual LG');
  const c1 = await L.hoja('Utilid. anual LT Comp'), c2 = await L.hoja('Utilid. anual LG Comp');
  if (!usarBD) {
    // Conservar la plantilla (valores fijos, o el último valor calculado si aún era fórmula)
    for (let r = 5; r <= 18; r++) congelarOPend(ag, a + r, `agua anual ${a}${r}`);
    for (const c of 'EFGHIKLMNO') el.congelar(c + e);
    gs.congelar(g + 118); gs.congelar(g + 125);
    for (let r = 9; r <= 21; r++) lt.congelar(u + r);
    for (let r = 11; r <= 23; r++) lg.congelar(u + r);
    for (let r = 40; r <= 45; r++) { c1.congelar(cp + r); c2.congelar(cp + r); }
    return `${nombre}: ${fijo ? 'valores de la plantilla' : R ? 'sin lecturas en la base de datos' : 'sin datos'}`;
  }
  const dif = [];
  const pon = (h, ref, x, n) => {
    if (x === null || x === undefined) { congelarOPend(h, ref, n); return; }
    const ant = h.leer(ref);
    if (typeof ant.v === 'number' && Math.abs(ant.v - x) > 0.5 && !ant.f) dif.push(`${n}: ${fmtN(ant.v)} → ${fmtN(x)}`);
    h.num(ref, Math.round(x * 1e6) / 1e6);
  };
  const NA = ['Fontanería', 'Contador LT', 'EDAR CAF', 'EDARI vertido', 'Torre', 'Aljibe LT', 'Grupo presión', 'CIP', 'Contador LG', 'Aljibe LG', 'Pozo', 'Calderas LT', 'Polisher CON', 'Polisher CAL'];
  R.agua.forEach((x, i) => pon(ag, a + (5 + i), x, NA[i]));
  pon(gs, g + 118, R.g118, 'Gas LT %'); pon(gs, g + 125, R.g125, 'Gas LG m³');
  for (const c of 'FGHIKLMN') pon(el, c + e, R.elec[c], 'Electricidad ' + c);
  el.congelar('E' + e); el.congelar('O' + e); // Iberdrola y CT2: manuales
  const S = (h, ref, f) => h.formula(ref, f);
  const div = (n, d) => `IF(N(${d})=0,"",${n}/${d})`;
  S(lt, u + 9, `'agua anual'!${a}6`); S(lt, u + 10, `'agua anual'!${a}15`); S(lt, u + 11, `SUM(${u}9:${u}10)`);
  S(lt, u + 12, `'CONSUMO GAS'!${g}123/100`); S(lt, u + 13, `'Electricidad anual LT'!$E${e}/100`);
  S(lt, u + 17, div(`${u}9`, `${u}5`)); S(lt, u + 18, div(`${u}10`, `${u}5`)); S(lt, u + 19, div(`${u}11`, `${u}5`));
  S(lt, u + 20, div(`(${u}12*100)`, `(${u}5*1000)`)); S(lt, u + 21, div(`(${u}13*100)`, `(${u}5*1000)`));
  S(lg, u + 11, `'agua anual'!${a}14`); S(lg, u + 12, `'agua anual'!${a}13`); S(lg, u + 13, `SUM(${u}11:${u}12)`);
  S(lg, u + 14, `'CONSUMO GAS'!${g}127*10`);
  S(lg, u + 19, div(`${u}11`, `${u}6`)); S(lg, u + 20, div(`${u}12`, `${u}6`)); S(lg, u + 21, div(`${u}13`, `${u}6`));
  S(lg, u + 22, div(`(${u}14*100)`, `(${u}6*1000)`)); S(lg, u + 23, div(`(${u}8*100)`, `(${u}6*1000)`));
  const ref = (s, c) => `IF('${s}'!${c}="","",'${s}'!${c})`;
  [[40, 5], [41, 17], [42, 18], [43, 19], [44, 20], [45, 21]].forEach(([r, s]) => S(c1, cp + r, ref('Utilidades anual LT', u + s)));
  [[40, 6], [41, 19], [42, 20], [43, 21], [44, 22], [45, 23]].forEach(([r, s]) => S(c2, cp + r, ref('Utilidades anual LG', u + s)));
  for (const [hn, f] of [['Utilidades anual LT', 5], ['Utilidades anual LT', 6], ['Utilidades anual LG', 6], ['Utilidades anual LG', 7], ['Utilidades anual LG', 8]]) {
    const v = (await L.hoja(hn)).leer(u + f).v; if (typeof v !== 'number') pend(`${hn} fila ${f} (dato manual)`);
  }
  if (dif.length) informe.avisos.push(`${nombre} — diferencias entre la plantilla y la base de datos: ${dif.join('; ')}`);
  return `${nombre}: calculado con la base de datos (${R.nLect} lecturas)`;
}
const fmtN = x => (Math.round(x * 100) / 100).toLocaleString('es-ES');

// Corrige errores detectados en la plantilla
async function corregirPlantilla(L, informe) {
  const a = await L.hoja('agua'); let n = 0;
  for (let i = 0; i < 31; i++) {
    const ref = colLet(5 + i) + '7', r = a.leer(ref);
    if (!r.f && typeof r.v === 'number') { a.formula(ref, `contadores!AS${8 + i}`); n++; }
  }
  if (n) informe.correcciones.push(`Hoja «agua», fila Torre: ${n} celdas con valor fijo (17) sustituidas por =contadores!AS…`);
}
