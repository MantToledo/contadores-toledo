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
export const COLS = ['B','C','D','E','F','G','H','I','J','K','L','M','N','O','P','Q','R','S','T','U','V','W','X','Y','Z','AA','AB','AC','AD','AE','AF','AG','AH','AJ','AK','AL','AM'];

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
export async function importar(buf) {
  const L = await Libro.abrir(buf);
  const h = await L.hoja('contadores');
  const k1 = h.leer('K1').v;
  if (typeof k1 !== 'number') throw new Error('La celda K1 de "contadores" no contiene el mes');
  const mes = fechaDeSerial(k1).slice(0, 7);
  const [y, m] = mes.split('-').map(Number);
  const nd = new Date(Date.UTC(y, m, 0)).getUTCDate();
  const num = x => typeof x === 'number' ? x : (typeof x === 'string' && x.trim() !== '' && isFinite(+x.replace(',', '.')) ? +x.replace(',', '.') : null);
  let elec = null; try { elec = await L.hoja('Electricidad LT'); } catch {}
  const dias = {};
  for (let d = 0; d <= nd; d++) {
    const fecha = d === 0 ? new Date(Date.UTC(y, m - 1, 0)).toISOString().slice(0, 10) : `${mes}-${String(d).padStart(2, '0')}`;
    const fila = {};
    for (const c of COLS) { const x = num(h.leer(c + (7 + d)).v); if (x !== null) fila[c] = x; }
    if (d > 0 && elec) { const x = num(elec.leer('B' + (2 + d)).v); if (x !== null) fila.ib = x; }
    dias[fecha] = fila;
  }
  return { mes, dias };
}

// ---------- Exportar ----------
// base: ArrayBuffer del Excel del mes anterior (o del mismo mes / plantilla del año)
// mes: 'AAAA-MM'; filas[0..31]: {col: valor}; amar[0..31]: Set de columnas en amarillo
// aw: {fila: 'fórmula'} para descargas de gas; mensual: {quesoLT,...}; ib[1..31]
export async function exportar(base, { mes, filas, amar, aw, mensual, ib, corregir = true }) {
  const L = await Libro.abrir(base); await L.cargarEstilos();
  const h = await L.hoja('contadores');
  const [y, m] = mes.split('-').map(Number);
  const k1 = h.leer('K1').v;
  if (typeof k1 !== 'number') throw new Error('El Excel base no tiene el mes en contadores!K1');
  const baseMes = fechaDeSerial(k1).slice(0, 7);
  const [by, bm] = baseMes.split('-').map(Number);
  const informe = { base: baseMes, congelado: null, avisos: [], correcciones: [] };
  const anterior = m === 1 ? `${y - 1}-12` : `${y}-${String(m - 1).padStart(2, '0')}`;
  if (baseMes === anterior && by === y) {
    const r = await congelarMes(L, bm - 1);
    if (r.ok === 0) throw new Error(`El Excel base (${MESES[bm - 1]}-${by}) no tiene los resultados calculados. Ábralo en Excel, pulse Guardar y vuelva a seleccionarlo.`);
    informe.congelado = `${MESES[bm - 1]}-${by} (${r.ok} celdas pasadas a valor)`;
  } else if (baseMes === mes) {
    informe.avisos.push('El Excel base es del mismo mes: se reescriben los datos sin congelar meses.');
  } else if (baseMes === anterior && by !== y) {
    throw new Error('Para exportar enero hace falta la plantilla del año nuevo (con contadores!K1 = enero ' + y + '). Seleccione esa plantilla como base.');
  } else {
    throw new Error(`El Excel base es de ${MESES[bm - 1]}-${by}. Seleccione el Excel de ${MESES[(m + 10) % 12]}-${m === 1 ? y - 1 : y} (mes anterior) o la plantilla del año.`);
  }

  h.num('K1', serialFecha(y, m, 1));
  for (let i = 0; i <= 31; i++) {
    const r = 7 + i;
    for (const c of COLS) {
      const x = filas[i][c];
      h.num(c + r, x === undefined ? null : x);
      if (amar[i].has(c)) h.amarillo(c + r);
    }
    // m³ de los consumos de condensador/caldera (antes se pegaban a mano con unidades mezcladas)
    [['BI', 'S'], ['BJ', 'T'], ['BK', 'U'], ['BL', 'V'], ['BM', 'W'], ['BN', 'X']].forEach(([d, o]) => h.formula(d + r, `IF(${o}${r}="","",${o}${r}/1000)`));
  }
  // Consumo diario de gas LT (AW): estándar G(día-1)-G(día); con descarga: (G ant - %antes) + (%después - G)
  for (let r = 8; r <= 40; r++) h.formula('AW' + r, aw[r] || `G${r - 1}-G${r}`);

  // Iberdrola (Electricidad LT, columna B, filas 3..33)
  try {
    const e = await L.hoja('Electricidad LT');
    for (let d = 1; d <= 31; d++) e.num('B' + (2 + d), ib[d] ?? null);
  } catch { informe.avisos.push('No se encontró la hoja "Electricidad LT"'); }

  // Datos mensuales manuales
  const col = colLet(colNum('L') + m - 1);
  const pon = async (hoja, fila, val) => { if (typeof val === 'number') (await L.hoja(hoja)).num(col + fila, val); };
  await pon('Utilidades anual LT', 5, mensual.quesoLT); await pon('Utilidades anual LT', 6, mensual.lecheLT);
  await pon('Utilidades anual LG', 6, mensual.quesoLG); await pon('Utilidades anual LG', 7, mensual.lecheLG);
  await pon('Utilidades anual LG', 8, mensual.elecLG);

  if (corregir) await corregirPlantilla(L, informe);
  return { blob: await L.guardar(), informe, nombre: `${String(y).slice(2)}${String(m).padStart(2, '0')}_CONT_${MESES[m - 1]}-${String(y).slice(2)}_-_APP.xlsm` };
}

// Equivale a la macro "Actualizar" (Módulo4): pega como valores el mes indicado (0 = enero)
export async function congelarMes(L, mi) {
  const rangos = [
    ['agua anual', colLet(13 + mi), 5, 18],
    ['Utilidades anual LT', colLet(12 + mi), 9, 21],
    ['Utilidades anual LG', colLet(12 + mi), 11, 23],
    ['Utilid. anual LT Comp', colLet(6 + mi), 40, 45],
    ['Utilid. anual LG Comp', colLet(6 + mi), 40, 45],
    ['CONSUMO GAS', colLet(3 + mi), 118, 118],
    ['CONSUMO GAS', colLet(3 + mi), 125, 125],
  ];
  const res = { ok: 0, vacio: 0 };
  for (const [n, c, a, b] of rangos) {
    const h = await L.hoja(n);
    for (let r = a; r <= b; r++) { const x = h.congelar(c + r); if (x !== 'sin') res[x]++; }
  }
  const e = await L.hoja('Electricidad anual LT');
  for (let c = colNum('E'); c <= colNum('O'); c++) { const x = e.congelar(colLet(c) + (10 + mi)); if (x !== 'sin') res[x]++; }
  return res;
}

// Corrige errores detectados en la plantilla
async function corregirPlantilla(L, informe) {
  // 1) Torre en "agua": días 1-14 tenían el valor fijo 17 en lugar de la fórmula
  const a = await L.hoja('agua'); let n = 0;
  for (let i = 0; i < 31; i++) {
    const ref = colLet(5 + i) + '7', r = a.leer(ref);
    if (!r.f && typeof r.v === 'number') { a.formula(ref, `contadores!AS${8 + i}`); n++; }
  }
  if (n) informe.correcciones.push(`Hoja "agua", fila Torre: ${n} celdas con valor fijo (17) sustituidas por la fórmula =contadores!AS…`);
  // 2) Gas en Utilidades anual: referencia al bloque del año anterior (filas 107/111) en lugar del año en curso (123/127)
  for (const [hn, de, a2] of [['Utilidades anual LT', 107, 123], ['Utilidades anual LG', 111, 127]]) {
    const h = await L.hoja(hn); let k = 0;
    for (const pasada of [1, 2]) for (const [ref] of h.celdas) {
      const r = h.leer(ref);
      if (r.f && r.f.includes("'CONSUMO GAS'!") && new RegExp(`'CONSUMO GAS'!([A-Z]+)${de}\\b`).test(r.f)) {
        h.formula(ref, r.f.replace(new RegExp(`'CONSUMO GAS'!([A-Z]+)${de}\\b`, 'g'), `'CONSUMO GAS'!$1${a2}`)); k++;
      }
    }
    if (k) informe.correcciones.push(`"${hn}": ${k} fórmulas de gas apuntaban a la fila ${de} (año anterior); corregidas a la fila ${a2}.`);
  }
}
