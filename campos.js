// Definición de campos y reglas de validación - Contadores TGT Toledo
// Umbrales calculados con los Excel 2026-01-01 .. 2026-11-30 (334 días, domingos excluidos).
// "lim" = incremento máximo por día laborable (≈ P99 × 1,5). Si se supera, el campo se destaca en amarillo.
// tipo: acum  = contador acumulativo (sólo sube)
//       nivelG = nivel % depósito gas LT (baja; sube sólo con descarga registrada)
//       nivelZ = nivel depósito coagulante (baja; sube sólo con recarga marcada)
//       diario = consumo del día (se escribe tal cual)
//       litros = consumo diario en litros (sistema)
//       info   = dato informativo, no va a la hoja "contadores"

export const CAMPOS = [
  { id: 'B',  xl: 'SALA FONT_M³', et: 'Sala Font', ud: 'm³', tipo: 'acum', lim: 475, p50: 219 },
  { id: 'C',  xl: 'TORRE_M³', et: 'Torre', ud: 'm³', tipo: 'acum', lim: 130, p50: 23 },
  { id: 'D',  xl: 'POZO', et: 'Pozo', ud: 'm³', tipo: 'acum', lim: 120, p50: 14 },
  { id: 'E',  xl: 'GRUPO PRESION', et: 'Grupo presión', ud: 'm³', tipo: 'acum', lim: 80, p50: 34 },
  { id: 'G',  xl: 'GAS LT%', et: 'Gas LT', ud: '%', tipo: 'nivelG', lim: 12, p50: 4.7, dec: 2 },
  { id: 'H',  xl: 'GAS LG', et: 'Gas LG', ud: 'm³', tipo: 'acum', lim: 106, p50: 15.6, dec: 2 },
  { id: 'F',  xl: 'CIP', et: 'CIP', ud: 'm³', tipo: 'acum', lim: 165, p50: 52 },
  { id: 'I',  xl: 'ENTRADA ALGIBE_M³', et: 'Entrada aljibe', ud: 'm³', tipo: 'acum', lim: 505, p50: 218 },
  { id: 'J',  xl: 'ALGIBE- L.G_M³', et: 'Aljibe L.G.', ud: 'm³', tipo: 'acum', lim: 90, p50: 28 },
  { id: 'K',  xl: 'CONTADOR L.T._M³', et: 'Contador L.T.', ud: 'm³', tipo: 'acum', lim: 565, p50: 241 },
  { id: 'L',  xl: 'CONTADOR L.G._M³', et: 'Contador L.G. (EDAR)', ud: 'm³', tipo: 'acum', lim: 96, p50: 3 },
  { id: 'M',  xl: 'EDAR CAF M³', et: 'EDAR CAF', ud: 'm³', tipo: 'acum', lim: 507, p50: 236, dec: 1 },
  { id: 'N',  xl: 'EDARI VERTIDO FINAL M³', et: 'EDARI vertido final', ud: 'm³', tipo: 'acum', lim: 480, p50: 197, dec: 1 },
  { id: 'O',  xl: 'COMP. 1', et: 'Comp. 1', ud: 'h', tipo: 'acum', lim: 86, p50: 24 },
  { id: 'P',  xl: 'COMP. 2', et: 'Comp. 2', ud: 'h', tipo: 'acum', lim: 25, p50: 8 },
  { id: 'Z',  xl: 'Consumo Coagulante a CAF STENCOFLOC 1010', et: 'Coagulante CAF (nivel)', ud: '', tipo: 'nivelZ', lim: 1370, p50: 189, dec: 2 },
  { id: 'AA', xl: 'Consumo Floculante a CAF STENCOFLOC 6713', et: 'Floculante CAF', ud: '', tipo: 'diario', lim: 84, p50: 22.4, dec: 2 },
  { id: 'AB', xl: 'Consumo SOSA HOMO-CAF 25%', et: 'Sosa Homo-CAF 25%', ud: '', tipo: 'diario', lim: 810, p50: 145.6, dec: 2 },
  { id: 'AC', xl: 'Consumo SOSA HOMO-CAF 50%', et: 'Sosa Homo-CAF 50%', ud: '', tipo: 'diario', lim: 270, p50: 0, dec: 2 },
  { id: 'AD', xl: 'Consumo floculante a Centrifuga STENCOFLOC 4860', et: 'Floculante centrífuga', ud: '', tipo: 'diario', lim: 108, p50: 30.6, dec: 2 },
  { id: 'Y',  xl: 'LTR. AGUA CALDERA', et: 'Agua calderas LT (Spirax)', ud: '', tipo: 'acum', lim: 45, p50: 13.8, dec: 2 },
  { id: 'Q',  xl: 'HORAS CENTRIFUGA DEPURADORA', et: 'Centrífuga HAUS', ud: 'h', tipo: 'acum', lim: 62, p50: 18 },
  // Informativos de la hoja de papel (no se escriben en "contadores")
  // Contador horario (se escribe hhhhh:mm)
  { id: 'hcam', xl: 'CONSUMO HORAS CAMARA DE MADURACION LG', et: 'Horas cámara maduración LG', ud: 'h:mm', tipo: 'horas', lim: 24, dom: true },
  { id: 'R',  xl: 'CONSUMO AGUA DEPURADORA (m3)', et: 'Consumo agua depuradora', ud: 'm³', tipo: 'acum', lim: 80, dec: 2 },
  { id: 'tTr', xl: 'TEMPERATURA AGUA TRATADA', et: 'Temperatura agua tratada', ud: '°C', tipo: 'info', min: 0, max: 60, dec: 1 },
  { id: 'tNo', xl: 'TEMPERATURA AGUA NO TRATADA', et: 'Temperatura agua no tratada', ud: '°C', tipo: 'info', min: 0, max: 60, dec: 1 },
];

// Campos del sistema (los rellena el supervisor; no están en la hoja de papel)
export const SISTEMA = [
  { id: 'S',  et: 'Agua pozo condensador', ud: 'L', tipo: 'litros', lim: 60000, dom: true },
  { id: 'T',  et: 'Agua polisher condensador', ud: 'L', tipo: 'litros', lim: 65000, dom: true },
  { id: 'V',  et: 'Agua red caldera', ud: 'L', tipo: 'litros', lim: 9000, dom: true },
  { id: 'W',  et: 'Agua polisher caldera', ud: 'L', tipo: 'litros', lim: 13500, dom: true },
  { id: 'AE', et: 'E. activa Interruptor general', ud: 'Wh', tipo: 'acum', lim: 21300000, dom: true },
  { id: 'AF', et: 'E. activa Central frío', ud: 'Wh', tipo: 'acum', lim: 13700000, dom: true },
  { id: 'AG', et: 'E. activa Depuradora', ud: 'Wh', tipo: 'acum', lim: 1490000, dom: true },
  { id: 'AH', et: 'E. activa Cuartos técnicos - red', ud: 'Wh', tipo: 'acum', lim: 510000, dom: true },
  { id: 'AJ', et: 'E. activa CEP', ud: 'Wh', tipo: 'acum', lim: 4440000, dom: true },
  { id: 'AK', et: 'E. activa Grupo incendios', ud: 'Wh', tipo: 'acum', lim: 110000, dom: true },
  { id: 'AL', et: 'E. activa Ctos. técnicos - grupo', ud: 'Wh', tipo: 'acum', lim: 29000, dom: true },
  { id: 'AM', et: 'E. activa CS fluidos', ud: 'Wh', tipo: 'acum', lim: 1700000, dom: true },
];


// Orden de filas de la hoja de papel «CONTADORES_Formato.xlsx» (pestaña DATOS (2)); 'desc' = DESCARGAS GAS LT
export const ORDEN_HOJA = ['B','C','D','E','G','desc','H','F','I','J','K','L','M','N','O','P','Z','AA','AB','AC','AD','hcam','R','Y','Q','tTr','tNo'];
export const DUENO = 'digoandrada@icloud.com'; // supervisor permanente: no se puede quitar

export const TODOS = [...CAMPOS, ...SISTEMA];
export const porId = Object.fromEntries(TODOS.map(c => [c.id, c]));

// ---------- utilidades de fecha ----------
export const iso = d => d.toISOString().slice(0, 10);
export const aFecha = s => new Date(s + 'T12:00:00Z');
export function sumarDias(s, n) { const d = aFecha(s); d.setUTCDate(d.getUTCDate() + n); return iso(d); }
export const esDomingo = s => aFecha(s).getUTCDay() === 0;
// días laborables (L-S) en el intervalo (desde, hasta]
export function diasLab(desde, hasta, conDomingo = false) {
  let n = 0, s = desde;
  while (s < hasta) { s = sumarDias(s, 1); if (conDomingo || !esDomingo(s)) n++; }
  return Math.max(1, n);
}

const fmt = (x, dec = 2) => (Math.round(x * 10 ** dec) / 10 ** dec).toLocaleString('es-ES');

// ---------- validación ----------
// lect: { fecha, v:{...}, desc:{antes,despues}, recargaZ }
// prev(id) -> { fecha, valor } última lectura anterior con valor (o null)
// Devuelve { id: 'mensaje' } con los avisos (campo destacado en amarillo)
export function validar(lect, prev, lista = TODOS) {
  const av = {};
  const v = lect.v || {};
  for (const c of lista) {
    const x = v[c.id];
    if (x === undefined || x === null || x === '') continue;
    if (typeof x !== 'number' || !isFinite(x)) { av[c.id] = 'Valor no numérico'; continue; }
    if (x < 0) { av[c.id] = 'Valor negativo'; continue; }
    if (c.tipo === 'info') {
      if (c.min !== undefined && (x < c.min || x > c.max)) av[c.id] = `Fuera de rango (${c.min}–${c.max} ${c.ud})`;
      continue;
    }
    if (c.tipo === 'diario' || c.tipo === 'litros') {
      if (x > c.lim) av[c.id] = `Superior al máximo esperado por día (${fmt(c.lim, 0)})`;
      else if (c.tipo === 'litros' && x > 0 && x < 100) av[c.id] = '¿Valor en m³? Este campo va en litros';
      continue;
    }
    const p = prev(c.id);
    if (!p) continue;
    const dias = diasLab(p.fecha, lect.fecha, !!c.dom);
    if (c.tipo === 'acum' || c.tipo === 'horas') {
      const d = x - p.valor;
      if (d < 0) av[c.id] = `Menor que la lectura anterior (${fmt(p.valor)} el ${p.fecha.split('-').reverse().join('/')})`;
      else if (d > c.lim * dias) av[c.id] = `Incremento ${fmt(d)} superior al máximo esperado (${fmt(c.lim * dias, 0)} en ${dias} día${dias > 1 ? 's' : ''})`;
      if (!av[c.id] && c.tipo === 'acum' && p.valor > 50 && (x > p.valor * 3)) av[c.id] = 'Posible error de dígitos o de coma decimal';
    } else if (c.tipo === 'nivelG') {
      if (x > 100) { av[c.id] = 'El porcentaje no puede superar 100'; continue; }
      const a = lect.desc?.antes, b = lect.desc?.despues;
      const hayDesc = typeof a === 'number' && typeof b === 'number';
      if (hayDesc) {
        if (b <= a) { av.desc = 'En la descarga, "después" debe ser mayor que "antes"'; continue; }
        if (a > p.valor + 0.5) { av.desc = `"% antes" (${fmt(a)}) mayor que la lectura anterior (${fmt(p.valor)})`; continue; }
        const cons = (p.valor - a) + (b - x);
        if (cons < -0.5) av[c.id] = `Consumo negativo con la descarga (${fmt(cons)} %)`;
        else if (cons > c.lim * dias) av[c.id] = `Consumo ${fmt(cons)} % superior al esperado`;
      } else {
        const cons = p.valor - x;
        if (cons < -0.5) av[c.id] = `Sube ${fmt(-cons)} % sin descarga registrada`;
        else if (cons > c.lim * dias) av[c.id] = `Consumo ${fmt(cons)} % superior al esperado (${fmt(c.lim * dias, 1)} %)`;
      }
    } else if (c.tipo === 'nivelZ') {
      const cons = p.valor - x;
      if (cons < -1 && !lect.recargaZ) av[c.id] = `Sube ${fmt(-cons)} sin recarga marcada`;
      else if (cons > c.lim * dias) av[c.id] = `Consumo ${fmt(cons)} superior al esperado (${fmt(c.lim * dias, 0)})`;
    }
  }
  if (lect.desc && (typeof lect.desc.antes === 'number') !== (typeof lect.desc.despues === 'number'))
    av.desc = 'Descarga incompleta: rellene "% antes" y "% después"';
  return av;
}

// Consumo de gas LT del día (lo que el Excel pone en la columna AW)
export function consumoGas(gPrev, g, desc) {
  if (typeof desc?.antes === 'number' && typeof desc?.despues === 'number') return (gPrev - desc.antes) + (desc.despues - g);
  return gPrev - g;
}

// ---------- contador horario hhhhh:mm ----------
// Acepta "10708:32", "10708,32", "10708.32" o "10708". Devuelve { txt, valor (horas decimales), aviso } o null si vacío.
export function leerHoras(s) {
  s = String(s ?? '').trim().replace(/\s/g, '');
  if (!s) return null;
  const m = /^(\d+)(?:[:.,](\d{1,2}))?$/.exec(s);
  if (!m) return { txt: s, valor: NaN, aviso: 'Formato horas:minutos no válido (ej. 10708:32)' };
  const h = +m[1], mi = m[2] === undefined ? 0 : +m[2];
  return { txt: `${h}:${String(mi).padStart(2, '0')}`, valor: h + mi / 60, aviso: mi > 59 ? `Minutos = ${mi} (más de 59): revise la lectura` : null };
}
export function fmtHoras(v) {
  if (typeof v !== 'number' || !isFinite(v)) return '';
  const h = Math.floor(v + 1e-9), mi = Math.round((v - h) * 60);
  return mi === 60 ? `${h + 1}:00` : `${h}:${String(mi).padStart(2, '0')}`;
}
