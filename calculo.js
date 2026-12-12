// Cálculos sin interfaz: filas de la hoja «contadores», resúmenes mensuales para las hojas anuales
// y consumos para el panel «Visualizar». Se usan en la app y en las pruebas.
import { porId, esDomingo, sumarDias, TODOS } from './campos.js';

export const COLS = ['B','C','D','E','F','G','H','I','J','K','L','M','N','O','P','Q','R','S','T','U','V','W','X','Y','Z','AA','AB','AC','AD','AE','AF','AG','AH','AJ','AK','AL','AM'];
export const diasMes = mes => { const [y, m] = mes.split('-').map(Number); return new Date(Date.UTC(y, m, 0)).getUTCDate(); };
export const mesSig = mes => { const [y, m] = mes.split('-').map(Number); return m === 12 ? `${y + 1}-01` : `${y}-${String(m + 1).padStart(2, '0')}`; };
export const mesAnt = mes => { const [y, m] = mes.split('-').map(Number); return m === 1 ? `${y - 1}-12` : `${y}-${String(m - 1).padStart(2, '0')}`; };
const fdia = (mes, d) => `${mes}-${String(d).padStart(2, '0')}`;
const esNum = x => typeof x === 'number' && isFinite(x);
const tieneDesc = x => esNum(x?.desc?.antes) && esNum(x?.desc?.despues);

// Fórmula manual de descarga en AW, p. ej. "=16.25-8.2+78.82-78.36" -> {antes: 8.2, despues: 78.82}
export function descDeFormula(f) {
  const m = /^=?\s*\+?\s*([\d.]+)\s*-\s*([\d.]+)\s*\+\s*([\d.]+)\s*-\s*([\d.]+)\s*$/.exec(f || '');
  return m ? { antes: +m[2], despues: +m[3] } : null;
}

// 32 filas (día 0 = último dato del mes anterior, días 1..31) tal como van en la hoja «contadores»
export function prepararMes(mes, docs, hoyStr) {
  const nd = diasMes(mes), ini = mes + '-01';
  const filas = [], amar = [];
  for (let i = 0; i <= 31; i++) { filas.push({}); amar.push(new Set()); }
  const ant = Object.keys(docs).filter(f => f < ini).sort().reverse();
  const sinDatos = [], aw = {}, avisos = [];
  for (const c of COLS) {
    if (c === 'U' || c === 'X') continue;
    const def = porId[c]; const acum = def && def.tipo !== 'diario' && def.tipo !== 'litros';
    let last; for (const f of ant) { const x = docs[f]?.v?.[c]; if (esNum(x)) { last = x; break; } }
    filas[0][c] = last;
    let alguno = false;
    for (let d = 1; d <= 31; d++) {
      const f = fdia(mes, d); const x = d <= nd ? docs[f]?.v?.[c] : undefined;
      if (esNum(x)) {
        filas[d][c] = x; last = x; alguno = true;
        if (docs[f]?.avisos?.[c]) { amar[d].add(c); avisos.push(`${d}/${mes.slice(5)} ${def?.et || c}: ${docs[f].avisos[c]}`); }
      } else if (acum) {
        filas[d][c] = last;
        if (d <= nd && last !== undefined && f <= hoyStr && (!esDomingo(f) || def?.dom)) amar[d].add(c);
      } else filas[d][c] = 0;
    }
    if (!alguno) { for (let d = 1; d <= 31; d++) { filas[d][c] = undefined; amar[d].delete(c); } sinDatos.push(c); }
  }
  for (let d = 0; d <= 31; d++) {
    const r = filas[d];
    r.U = (esNum(r.S) || esNum(r.T)) ? (r.S || 0) + (r.T || 0) : undefined;
    r.X = (esNum(r.V) || esNum(r.W)) ? (r.V || 0) + (r.W || 0) : undefined;
    if (d >= 1 && d <= nd) {
      const x = docs[fdia(mes, d)];
      if (tieneDesc(x)) aw[7 + d] = `G${6 + d}-${x.desc.antes}+${x.desc.despues}-G${7 + d}`;
    }
  }
  const faltan = [];
  for (let d = 1; d <= nd; d++) { const f = fdia(mes, d); if (!esDomingo(f) && f <= hoyStr && !docs[f]?.por && !docs[f]?.origen) faltan.push(d); }
  const nLect = Object.keys(docs).filter(f => f.startsWith(mes) && (docs[f]?.por || docs[f]?.origen)).length;
  return { filas, amar, aw, sinDatos, faltan, avisos, nLect };
}

// Resumen del mes = lo que las hojas anuales toman de la hoja «contadores» (igual que las fórmulas del Excel)
export function resumenMes(mes, p, docs) {
  const nd = diasMes(mes), F = p.filas, sin = new Set(p.sinDatos);
  const dif = c => (sin.has(c) || !esNum(F[0][c])) ? null : (F[nd][c] ?? 0) - F[0][c];
  const suma = (c, k = 1) => { if (sin.has(c)) return null; let s = 0; for (let d = 1; d <= nd; d++) s += F[d][c] || 0; return s / k; };
  const sumaX = () => (sin.has('V') && sin.has('W')) ? null : (() => { let s = 0; for (let d = 1; d <= nd; d++) s += (F[d].X || 0); return s / 1000; })();
  // agua anual, filas 5..18 (= hoja agua, D3..D16)
  const agua = [dif('B'), dif('K'), dif('M'), dif('N'), dif('C'), dif('I'), dif('E'), dif('F'), dif('L'), dif('J'), dif('D'), sumaX(), suma('T', 1000), suma('W', 1000)];
  // CONSUMO GAS fila 118 (= contadores AW47) y 125 (= AX47)
  let g118 = null;
  if (!sin.has('G') && esNum(F[0].G)) {
    g118 = F[0].G - (F[nd].G ?? 0);
    for (let d = 1; d <= nd; d++) { const x = docs[fdia(mes, d)]; if (tieneDesc(x)) g118 += x.desc.despues - x.desc.antes; }
  }
  const g125 = dif('H');
  // Electricidad anual LT (kWh): F..N salvo J  <- AE, AF, AG, AH, AJ, AK, AL, AM
  const kwh = c => { const x = dif(c); return x === null ? null : x / 1000; };
  const elec = { F: kwh('AE'), G: kwh('AF'), H: kwh('AG'), I: kwh('AH'), K: kwh('AJ'), L: kwh('AK'), M: kwh('AL'), N: kwh('AM') };
  return { agua, g118, g125, elec, nLect: p.nLect };
}

// ---------- Panel Visualizar ----------
// Consumo de cada lectura respecto a la lectura anterior disponible (para acumulativos y niveles)
export function consumosDiarios(id, docs, desde, hasta) {
  const def = porId[id]; const fs = Object.keys(docs).sort();
  const out = []; let prev = null;
  for (const f of fs) {
    const x = docs[f]?.v?.[id];
    if (!esNum(x)) continue;
    let c = null;
    if (def.tipo === 'diario' || def.tipo === 'litros' || def.tipo === 'info') c = x;
    else if (prev) {
      if (def.tipo === 'acum' || def.tipo === 'horas') c = x - prev.v;
      else if (def.tipo === 'nivelG') c = prev.v - x + (tieneDesc(docs[f]) ? docs[f].desc.despues - docs[f].desc.antes : 0);
      else if (def.tipo === 'nivelZ') c = prev.v - x >= 0 ? prev.v - x : null; // subida = recarga (cantidad desconocida)
    }
    if (f >= desde && f < hasta) out.push({ f, v: x, c, aviso: docs[f]?.avisos?.[id] || null });
    prev = { f, v: x };
  }
  return out;
}

export function totalMes(id, docs, mes) {
  const s = consumosDiarios(id, docs, mes + '-01', mesSig(mes) + '-01');
  const vals = s.map(x => x.c).filter(esNum);
  if (!vals.length) return null;
  const def = porId[id];
  if (def.tipo === 'info') return vals.reduce((a, b) => a + b, 0) / vals.length; // media
  return vals.reduce((a, b) => a + b, 0);
}

export const INDICADORES = TODOS.filter(c => c.tipo !== 'info');
