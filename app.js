// App Contadores TGT Toledo - v1.1.0
import { CAMPOS, SISTEMA, TODOS, ORDEN_HOJA, DUENO, porId, validar, esDomingo, sumarDias, leerHoras, fmtHoras } from './campos.js';
import { datos, demo } from './datos.js';
import { exportar, importar, infoPlantilla, MESES } from './excel.js';
import { prepararMes, resumenMes, consumosDiarios, totalMes, INDICADORES, diasMes, mesSig, mesAnt } from './calculo.js';
import { MARCA } from './config.js';

export const VERSION = '1.2.1';
const $ = id => document.getElementById(id);
const DIAS = ['DOMINGO', 'LUNES', 'MARTES', 'MIÉRCOLES', 'JUEVES', 'VIERNES', 'SÁBADO'];
const hoy = () => { const d = new Date(); return new Date(d.getTime() - d.getTimezoneOffset() * 60000).toISOString().slice(0, 10); };
const dow = f => new Date(f + 'T12:00:00Z').getUTCDay();
const diaSem = f => DIAS[dow(f)];
const fFmt = f => f.split('-').reverse().join('/');
const nfmt = (x, d = 3) => typeof x === 'number' && isFinite(x) ? x.toLocaleString('es-ES', { maximumFractionDigits: d }) : '';
const esc = s => String(s ?? '').replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
const esNum = x => typeof x === 'number' && isFinite(x);
const num = s => { if (s === null || s === undefined) return null; s = String(s).trim().replace(/\s/g, ''); if (s === '') return null;
  if (s.includes(',')) s = s.replace(/\./g, '').replace(',', '.'); const x = Number(s); return isFinite(x) ? x : NaN; };
const aB64 = buf => { const b = new Uint8Array(buf); let s = ''; for (let i = 0; i < b.length; i += 0x8000) s += String.fromCharCode.apply(null, b.subarray(i, i + 0x8000)); return btoa(s); };
const deB64 = s => { const b = atob(s); const u = new Uint8Array(b.length); for (let i = 0; i < b.length; i++) u[i] = b.charCodeAt(i); return u.buffer; };

let D, usuario, rol, acceso, respDef = '';
let cache = {}; const cargado = new Set();

function toast(t) { const e = document.createElement('div'); e.className = 'toast'; e.textContent = t; document.body.appendChild(e); setTimeout(() => e.remove(), 2800); }
function modal(html) { $('modalC').innerHTML = html; $('modal').classList.remove('hidden'); }
function cerrarModal() { $('modal').classList.add('hidden'); }
function confirmar(html, si = 'Guardar igualmente', no = 'Revisar') {
  return new Promise(res => {
    modal(html + `<button class="btn btn-primary" id="mSi">${si}</button><button class="btn btn-secondary" id="mNo">${no}</button>`);
    $('mSi').onclick = () => { cerrarModal(); res(true); }; $('mNo').onclick = () => { cerrarModal(); res(false); };
  });
}
function mezclar(a, b) { const o = { ...(a || {}) }; for (const k in b) o[k] = (b[k] && typeof b[k] === 'object' && !Array.isArray(b[k])) ? mezclar(o[k], b[k]) : b[k]; return o; }

async function cargarMes(mes, forzar = false) {
  if (cargado.has(mes) && !forzar) return;
  const r = await D.rango(mes + '-01', mesSig(mes) + '-01');
  for (const k of Object.keys(cache)) if (k.startsWith(mes)) delete cache[k];
  Object.assign(cache, r); cargado.add(mes);
}
async function cargarRango(desde, hasta) { // meses completos [desde, hasta)
  const r = await D.rango(desde + '-01', hasta + '-01'); Object.assign(cache, r);
  for (let m = desde; m < hasta; m = mesSig(m)) cargado.add(m);
}
async function cargarAlrededor(fecha) { const m = fecha.slice(0, 7); await Promise.all([cargarMes(mesAnt(m)), cargarMes(m)]); }
function previo(fecha, id) {
  const fs = Object.keys(cache).filter(f => f < fecha).sort().reverse();
  for (const f of fs) { const x = cache[f]?.v?.[id]; if (esNum(x)) return { fecha: f, valor: x }; }
  return null;
}

// ================= SESIÓN =================
async function iniciar() {
  D = await datos();
  if (demo) $('demoAviso').classList.remove('hidden');
  D.alCambiarUsuario(async u => {
    usuario = u;
    if (!u) { mostrar('login'); return; }
    const em = u.email; let errAcc = null;
    try { acceso = await D.acceso(); } catch (e) { acceso = null; errAcc = e; }
    // El propietario es siempre supervisor; si no existe la lista de acceso, la crea
    if (em === DUENO && !acceso && !errAcc) {
      acceso = { supervisores: [DUENO], tecnicos: [] };
      try { await D.guardarAcceso(acceso); } catch (e) { errAcc = e; }
    }
    const lo = a => (a || []).map(x => x.toLowerCase().trim());
    rol = em === DUENO || (acceso && lo(acceso.supervisores).includes(em)) ? 'supervisor' : acceso && lo(acceso.tecnicos).includes(em) ? 'tecnico' : null;
    if (errAcc && String(errAcc.code || '').includes('permission')) {
      mostrar('login');
      $('lMsg').innerHTML = `<div class="aviso err">Firestore no deja leer la configuración: las <b>reglas de seguridad</b> no están publicadas o son antiguas. Publique el archivo firestore.rules (guía, paso B4).</div>`;
      await D.salir().catch(() => {}); return;
    }
    if (!rol) {
      mostrar('login');
      $('lMsg').innerHTML = `<div class="aviso err">El usuario ${esc(em)} no tiene permiso. Pida al supervisor que lo añada en «Usuarios».</div>`;
      await D.salir().catch(() => {}); return;
    }
    $('hUsuario').textContent = `${MARCA} · ${em.split('@')[0]} (${rol === 'supervisor' ? 'supervisor' : 'técnico'})`;
    document.querySelectorAll('.sup').forEach(e => e.classList.toggle('hidden', rol !== 'supervisor'));
    mostrar('app');
    respDef = em.split('@')[0];
    await cambiarFecha(hoy());
  });
}
function mostrar(v) {
  $('vLogin').classList.toggle('hidden', v !== 'login'); $('vApp').classList.toggle('hidden', v !== 'app');
  $('bSalir').classList.toggle('hidden', v !== 'app');
}
$('bEntrar').onclick = async () => {
  $('lMsg').innerHTML = '';
  try { await D.entrar($('lEmail').value.trim(), $('lPass').value); }
  catch (e) { $('lMsg').innerHTML = `<div class="aviso err">No se pudo entrar: ${esc(traducir(e))}</div>`; }
};
$('lPass').addEventListener('keydown', e => { if (e.key === 'Enter') $('bEntrar').click(); });
$('bOlvido').onclick = async () => {
  const e = $('lEmail').value.trim(); if (!e) { $('lMsg').innerHTML = '<div class="aviso warn">Escriba su correo primero.</div>'; return; }
  try { await D.recordar(e); $('lMsg').innerHTML = '<div class="aviso ok">Se ha enviado un correo para cambiar la contraseña (revise también «no deseado»).</div>'; }
  catch (x) { $('lMsg').innerHTML = `<div class="aviso err">${esc(traducir(x))}</div>`; }
};
$('bSalir').onclick = () => { cache = {}; cargado.clear(); D.salir(); };
function traducir(e) {
  const c = e?.code || '';
  if (c.includes('invalid-credential') || c.includes('wrong-password') || c.includes('user-not-found')) return 'correo o contraseña incorrectos';
  if (c.includes('too-many-requests')) return 'demasiados intentos, espere unos minutos';
  if (c.includes('network')) return 'sin conexión a internet';
  if (c.includes('permission-denied')) return 'sin permiso (revise «Usuarios» y las reglas de Firestore)';
  if (c.includes('unauthorized-domain')) return 'dominio no autorizado en Firebase (Authentication → Configuración → Dominios autorizados)';
  return e?.message || String(e);
}

// ================= NAVEGACIÓN =================
document.querySelectorAll('nav button').forEach(b => b.onclick = () => {
  document.querySelectorAll('nav button').forEach(x => x.classList.toggle('on', x === b));
  ['vForm', 'vHist', 'vSup'].forEach(v => $(v).classList.toggle('hidden', v !== b.dataset.v));
  document.body.classList.toggle('ancho', b.dataset.v !== 'vForm' || window.innerWidth > 760);
  if (b.dataset.v === 'vHist') verHistorial();
  if (b.dataset.v === 'vSup') abrirSub(document.querySelector('.sub button.on').dataset.s);
});
document.querySelectorAll('.sub button').forEach(b => b.onclick = () => abrirSub(b.dataset.s));
const SUBS = ['sVis', 'sSis', 'sExp', 'sPla', 'sImp', 'sUsu'];
function abrirSub(s) {
  document.querySelectorAll('.sub button').forEach(x => x.classList.toggle('on', x.dataset.s === s));
  SUBS.forEach(x => $(x).classList.toggle('hidden', x !== s));
  if (s === 'sVis') { if (!$('vMes').value) $('vMes').value = hoy().slice(0, 7); visualizar(); }
  if (s === 'sSis' && !$('sFecha').value) cambiarFechaSis(hoy());
  if (s === 'sExp') { if (!$('eMes').value) { const h = hoy(); $('eMes').value = +h.slice(8) <= 10 ? mesAnt(h.slice(0, 7)) : h.slice(0, 7); } infoExport(); }
  if (s === 'sPla') verPlantillas();
  if (s === 'sUsu') { $('uSup').value = (acceso?.supervisores || []).filter(x => x !== DUENO).join('\n'); $('uTec').value = (acceso?.tecnicos || []).join('\n'); $('uDueno').textContent = DUENO; }
}

// ================= FORMULARIO (formato de la hoja «Lectura contadores») =================
function semana(f) {
  const lunes = sumarDias(f, -((dow(f) + 6) % 7));
  const dias = [0, 1, 2, 3, 4, 5].map(i => sumarDias(lunes, i));
  if (dow(f) === 0) dias.push(f);
  return dias;
}
function etiqueta(id) {
  if (id === 'desc') return 'DESCARGAS GAS LT<small>% ANTES D. / % DESPUÉS D.</small>';
  const c = porId[id] || CAMPOS.find(x => x.id === id);
  return esc(c.xl) + (c.xl.length > 26 ? '' : '');
}
function renderForm(fsel) {
  const dias = semana(fsel), d = cache[fsel];
  const val = (f, id) => { const x = cache[f]?.v?.[id]; if (porId[id]?.tipo === 'horas') return esc(cache[f]?.vtxt?.[id] || fmtHoras(x)); return esNum(x) ? nfmt(x) : ''; };
  const inp = (id, x, extra = '') => `<input id="${id}" inputmode="decimal" autocomplete="off" value="${esNum(x) ? String(x).replace('.', ',') : ''}" ${extra}>`;
  let h = `<tr class="r-cab"><th>FECHA</th>${dias.map(f => `<td class="dcol ${f === fsel ? 'sel' : 'otro'}" data-f="${f}">${fFmt(f)}</td>`).join('')}</tr>`;
  h += `<tr class="r-cab"><th>DÍA</th>${dias.map(f => `<td class="dcol ${f === fsel ? 'sel' : 'otro'}" data-f="${f}">${diaSem(f)}</td>`).join('')}</tr>`;
  for (const id of ORDEN_HOJA) {
    const c = porId[id] || CAMPOS.find(x => x.id === id);
    const pq = id !== 'desc' && c.xl.length > 22 ? 'pq' : '';
    h += `<tr><th class="${pq}">${etiqueta(id)}</th>`;
    for (const f of dias) {
      const x = cache[f];
      if (f !== fsel) {
        let t = id === 'desc' ? (esNum(x?.desc?.antes) ? `${nfmt(x.desc.antes)} / ${nfmt(x.desc.despues)}` : '') : val(f, id);
        h += `<td class="otro ${x?.avisos?.[id] ? 'am' : ''}">${t}</td>`; continue;
      }
      if (id === 'desc') {
        h += `<td class="sel campo" id="fc_desc"><div class="dos">${inp('fDA', d?.desc?.antes, 'placeholder="% antes"')}<span>/</span>${inp('fDD', d?.desc?.despues, 'placeholder="% después"')}</div><div class="ayuda" id="fa_desc"></div></td>`;
      } else {
        const ent = c.tipo === 'horas' ? `<input id="f_${id}" inputmode="decimal" autocomplete="off" placeholder="hhhhh:mm" value="${esc(d?.vtxt?.[id] || fmtHoras(d?.v?.[id]))}">` : inp('f_' + id, d?.v?.[id]);
        h += `<td class="sel campo" id="fc_${id}">${ent}${id === 'Z' ? `<label class="chk"><input type="checkbox" id="fRecZ" ${d?.recargaZ ? 'checked' : ''}>Recarga hoy</label>` : ''}<div class="ayuda" id="fa_${id}"></div></td>`;
      }
    }
    h += '</tr>';
  }
  h += `<tr><th>HORA</th>${dias.map(f => f === fsel ? `<td class="sel"><input id="fHora" type="time" value="${esc(d?.extra?.hora || new Date().toTimeString().slice(0, 5))}"></td>` : `<td class="otro">${esc(cache[f]?.extra?.hora || '')}</td>`).join('')}</tr>`;
  h += `<tr><th>RESPONSABLE</th>${dias.map(f => f === fsel ? `<td class="sel"><input id="fResp" value="${esc(d?.extra?.resp || respDef)}"></td>` : `<td class="otro">${esc(cache[f]?.extra?.resp || (cache[f]?.origen === 'importado' ? 'importado' : ''))}</td>`).join('')}</tr>`;
  $('hojaT').innerHTML = h;
  $('hojaT').querySelectorAll('td.dcol.otro').forEach(td => td.onclick = () => cambiarFecha(td.dataset.f));
}
function leerForm() {
  const v = {}, mal = [];
  const vtxt = {}, avH = {};
  for (const c of CAMPOS) {
    if (c.tipo === 'horas') { const r = leerHoras($('f_' + c.id).value); v[c.id] = r ? (Number.isNaN(r.valor) ? null : r.valor) : null; vtxt[c.id] = r ? r.txt : null; if (r && Number.isNaN(r.valor)) mal.push(c.id); if (r?.aviso) avH[c.id] = r.aviso; continue; }
    const x = num($('f_' + c.id).value); if (Number.isNaN(x)) mal.push(c.id); v[c.id] = x;
  }
  const a = num($('fDA').value), b = num($('fDD').value);
  if (Number.isNaN(a) || Number.isNaN(b)) mal.push('desc');
  return { fecha: $('fFecha').value, v, vtxt, avH, desc: { antes: Number.isNaN(a) ? null : a, despues: Number.isNaN(b) ? null : b }, recargaZ: $('fRecZ').checked, mal };
}
function revisarForm() {
  const l = leerForm();
  const lv = { ...l, v: Object.fromEntries(Object.entries(l.v).filter(([, x]) => esNum(x))) };
  if (l.desc.antes === null && l.desc.despues === null) delete lv.desc;
  const av = validar(lv, id => previo(l.fecha, id), CAMPOS);
  for (const id of l.mal) av[id] = 'Número no válido';
  for (const [id, t] of Object.entries(l.avH)) av[id] = t;
  for (const id of ORDEN_HOJA) {
    const box = $('fc_' + id), a = $('fa_' + id); if (!box) continue;
    const c = porId[id] || CAMPOS.find(x => x.id === id);
    const p = id !== 'desc' && c.tipo !== 'info' ? previo(l.fecha, id) : null;
    box.classList.toggle('am', !!av[id]);
    if (av[id]) a.textContent = '⚠ ' + av[id];
    else if (p) {
      const x = l.v[id], hrs = c.tipo === 'horas';
      let t = `Ant.: ${hrs ? fmtHoras(p.valor) : nfmt(p.valor)} (${fFmt(p.fecha).slice(0, 5)})`;
      if (esNum(x) && c.tipo === 'acum') t += ` · +${nfmt(Math.round((x - p.valor) * 1000) / 1000)}`;
      if (esNum(x) && hrs) t += ` · +${fmtHoras(x - p.valor)}`;
      a.textContent = t;
    } else a.textContent = '';
  }
  return av;
}
async function cambiarFecha(f) {
  $('fFecha').value = f;
  await cargarAlrededor(f); await cargarMes(sumarDias(f, -6).slice(0, 7));
  renderForm(f);
  const d = cache[f];
  $('fEstado').innerHTML = d && d.por ? `<div class="aviso warn">Ya existe una lectura del ${fFmt(f)} (${esc(d.por.split('@')[0])}${d.ts ? ', ' + new Date(d.ts).toLocaleString('es-ES') : ''}). Al guardar se actualizará.</div>`
    : d?.origen === 'importado' ? `<div class="aviso info">Lectura importada del Excel (${esc(d.archivo || '')}).</div>`
    : esDomingo(f) ? '<div class="aviso info">Domingo: normalmente no se toma lectura.</div>' : '';
  revisarForm();
}
$('fFecha').onchange = () => cambiarFecha($('fFecha').value);
$('hojaT').addEventListener('input', revisarForm);
$('hojaT').addEventListener('focusout', e => { const id = e.target.id?.slice(2); if (porId[id]?.tipo === 'horas') { const r = leerHoras(e.target.value); if (r && !Number.isNaN(r.valor)) e.target.value = r.txt; } });
$('hojaT').addEventListener('change', e => { if (e.target.id === 'fRecZ') revisarForm(); });
$('bLimpiar').onclick = () => { const f = $('fFecha').value; const keep = cache[f]; delete cache[f]; renderForm(f); cache[f] = keep; revisarForm(); };
$('bGuardar').onclick = async () => {
  const l = leerForm();
  if (!l.fecha) return toast('Seleccione la fecha');
  if (l.fecha > hoy()) return toast('No se puede guardar una fecha futura');
  if (l.mal.length) return toast('Hay números no válidos: ' + l.mal.map(i => porId[i]?.xl || (i === 'desc' ? 'Descargas gas' : i)).join(', '));
  if (!CAMPOS.some(c => esNum(l.v[c.id]))) return toast('No hay ningún valor');
  const av = revisarForm(); const n = Object.keys(av).length;
  if (n && !(await confirmar(`<h3 style="margin-top:0;color:var(--blue)">Hay ${n} valor${n > 1 ? 'es' : ''} destacado${n > 1 ? 's' : ''}</h3><div class="aviso warn"><ul>${Object.entries(av).map(([k, t]) => `<li><b>${esc(porId[k]?.xl || (k === 'desc' ? 'DESCARGAS GAS LT' : k))}</b>: ${esc(t)}</li>`).join('')}</ul></div><p>Compruebe la lectura. Si es correcta, guárdela: quedará marcada en amarillo para el supervisor.</p>`))) return;
  const avisos = {}; for (const c of CAMPOS) avisos[c.id] = av[c.id] || null; avisos.desc = av.desc || null;
  const doc = { f: l.fecha, v: l.v, vtxt: l.vtxt, desc: l.desc, recargaZ: l.recargaZ, avisos,
    extra: { hora: $('fHora').value, resp: $('fResp').value.trim() }, por: usuario.email, ts: new Date().toISOString(), app: VERSION };
  $('bGuardar').disabled = true;
  try {
    const r = await Promise.race([D.guardar(l.fecha, doc).then(() => 'ok'), new Promise(r => setTimeout(() => r('pend'), 4000))]);
    cache[l.fecha] = mezclar(cache[l.fecha], doc);
    toast(r === 'ok' ? 'Lectura guardada' : 'Guardada en el móvil. Se enviará al recuperar la conexión');
    $('fResumen').innerHTML = `<div class="aviso ok">Lectura del ${fFmt(l.fecha)} guardada${n ? ` con ${n} valor(es) destacado(s)` : ''}.</div>`;
    cambiarFecha(l.fecha);
  } catch (e) { modal(`<div class="aviso err">No se pudo guardar: ${esc(traducir(e))}</div><button class="btn btn-secondary" id="mNo">Cerrar</button>`); $('mNo').onclick = cerrarModal; }
  finally { $('bGuardar').disabled = false; }
};

// ================= HISTORIAL =================
$('hMes').onchange = verHistorial;
async function verHistorial() {
  if (!$('hMes').value) $('hMes').value = hoy().slice(0, 7);
  const mes = $('hMes').value; await cargarMes(mes, true);
  const cols = rol === 'supervisor' ? TODOS : CAMPOS;
  let h = '<table><tr><th>Día</th>' + cols.map(c => `<th title="${esc(c.xl || c.et)}">${esc(c.et.length > 16 ? c.et.slice(0, 15) + '…' : c.et)}</th>`).join('') + '<th>Resp.</th></tr>';
  let nl = 0, na = 0; const faltan = [];
  for (let d = 1; d <= diasMes(mes); d++) {
    const f = `${mes}-${String(d).padStart(2, '0')}`, x = cache[f];
    if (x?.por || x?.origen) nl++; else if (!esDomingo(f) && f <= hoy()) faltan.push(d);
    h += `<tr class="${esDomingo(f) ? 'dom' : ''} ${x ? 'clic' : ''}" data-f="${f}"><td>${d} ${diaSem(f).slice(0, 2)}</td>`;
    for (const c of cols) { const a = x?.avisos?.[c.id]; if (a) na++; h += `<td class="${a ? 'am' : ''}" ${a ? `title="${esc(a)}"` : ''}>${c.tipo === 'horas' ? esc(x?.vtxt?.[c.id] || fmtHoras(x?.v?.[c.id])) : nfmt(x?.v?.[c.id])}</td>`; }
    h += `<td>${esc(x?.extra?.resp || (x?.origen === 'importado' ? 'importado' : ''))}</td></tr>`;
  }
  $('hTabla').innerHTML = h + '</table>';
  $('hResumen').innerHTML = `<div class="aviso info">${nl} lecturas · ${na} valores destacados${faltan.length ? ` · días laborables sin lectura: ${faltan.join(', ')}` : ''}</div>`;
  $('hTabla').querySelectorAll('tr.clic').forEach(tr => tr.onclick = () => { document.querySelector('nav button[data-v=vForm]').click(); cambiarFecha(tr.dataset.f); });
}

// ================= SUPERVISOR: VISUALIZAR =================
$('vMes').onchange = visualizar; $('vInd').onchange = () => visualizar(false);
$('vInd').innerHTML = [['Hoja de papel', CAMPOS.filter(c => c.tipo !== 'info')], ['Sistema', SISTEMA]].map(([g, l]) =>
  `<optgroup label="${g}">${l.map(c => `<option value="${c.id}">${esc(c.et)}${c.ud ? ' (' + c.ud + ')' : ''}</option>`).join('')}</optgroup>`).join('');
$('vInd').value = 'K';
let visAnio = null;
async function visualizar(recargar = true) {
  const mes = $('vMes').value; if (!mes) return;
  const y = +mes.slice(0, 4);
  if (recargar || visAnio !== y) { $('vTiles').innerHTML = '<div class="aviso info">Cargando…</div>'; await cargarRango(`${y - 1}-12`, `${y + 1}-01`); visAnio = y; }
  const docs = cache, id = $('vInd').value, def = porId[id];
  const nd = diasMes(mes), hasta = mesSig(mes) + '-01';
  // Tarjetas
  let lab = 0, nl = 0, na = 0;
  for (let d = 1; d <= nd; d++) { const f = `${mes}-${String(d).padStart(2, '0')}`; if (f > hoy()) break; const x = docs[f]; if (!esDomingo(f)) { lab++; if (x?.por || x?.origen) nl++; } if (x?.avisos) na += Object.values(x.avisos).filter(Boolean).length; }
  const t = k => totalMes(k, docs, mes);
  const kpi = (n, v, ud, sub = '') => `<div class="kpi"><span>${n}</span><b>${v === null || v === undefined ? '–' : esc(typeof v === 'number' ? nfmt(v, 1) : v)}</b><em>${ud}</em>${sub ? `<small>${sub}</small>` : ''}</div>`;
  const ae = t('AE');
  $('vTiles').innerHTML = kpi('Lecturas', `${nl}`, `de ${lab} días lab.`) + kpi('Valores destacados', na, 'avisos') +
    kpi('Contador L.T.', t('K'), 'm³') + kpi('Sala Font', t('B'), 'm³') + kpi('Gas LT', t('G'), '% consumido') +
    kpi('Gas LG', t('H'), 'm³') + kpi('Energía general', ae === null ? null : ae / 1000, 'kWh') + kpi('EDAR CAF', t('M'), 'm³');
  // Gráfico diario
  const serie = consumosDiarios(id, docs, mes + '-01', hasta);
  const porDia = Object.fromEntries(serie.map(s => [s.f, s]));
  const items = [];
  for (let d = 1; d <= nd; d++) {
    const f = `${mes}-${String(d).padStart(2, '0')}`, s = porDia[f];
    items.push({ lab: String(d), val: s?.c ?? null, aviso: s?.aviso, tip: `${diaSem(f).slice(0, 3)} ${fFmt(f)}<br>${s ? `Lectura: <b>${nfmt(s.v)}</b><br>${def.tipo === 'diario' || def.tipo === 'litros' ? 'Consumo' : 'Consumo desde la lectura anterior'}: <b>${nfmt(s.c)}</b> ${esc(def.ud)}` : 'Sin lectura'}${s?.aviso ? `<br>⚠ ${esc(s.aviso)}` : ''}` });
  }
  $('vTit1').textContent = `${def.et} · consumo por día · ${MESES[+mes.slice(5) - 1]}-${mes.slice(0, 4)}${def.ud ? ' (' + def.ud + ')' : ''}`;
  $('vG1').innerHTML = barras(items);
  $('vTab1').innerHTML = `<table><tr><th>Día</th><th>Lectura</th><th>Consumo</th><th>Aviso</th></tr>${serie.map(s => `<tr><td>${fFmt(s.f)}</td><td>${nfmt(s.v)}</td><td>${nfmt(s.c)}</td><td class="${s.aviso ? 'am' : ''}">${esc(s.aviso || '')}</td></tr>`).join('')}</table>`;
  // Gráfico anual
  const meses12 = Array.from({ length: 12 }, (_, i) => `${y}-${String(i + 1).padStart(2, '0')}`);
  const tot = meses12.map(m => m <= hoy().slice(0, 7) ? totalMes(id, docs, m) : null);
  $('vTit2').textContent = `${def.et} · total por mes · ${y}${def.ud ? ' (' + def.ud + ')' : ''}`;
  $('vG2').innerHTML = barras(meses12.map((m, i) => ({ lab: MESES[i], val: tot[i], sel: m === mes, tip: `${MESES[i]}-${y}: <b>${nfmt(tot[i], 1)}</b> ${esc(def.ud)}` })));
  // Tabla resumen
  const ma = mesAnt(mes);
  let h = '<table><tr><th>Indicador</th><th>Consumo mes</th><th>Media por lectura</th><th>Máximo (día)</th><th>Mes anterior</th><th>Variación</th><th>Avisos</th></tr>';
  for (const c of INDICADORES) {
    const s = consumosDiarios(c.id, docs, mes + '-01', hasta), vals = s.filter(x => esNum(x.c));
    if (!s.length) continue;
    const tm = totalMes(c.id, docs, mes), tp = totalMes(c.id, docs, ma);
    const mx = vals.reduce((a, b) => (!a || b.c > a.c) ? b : a, null);
    const varr = esNum(tm) && esNum(tp) && tp !== 0 ? (tm - tp) / Math.abs(tp) * 100 : null;
    const nav = s.filter(x => x.aviso).length;
    h += `<tr class="clic" data-id="${c.id}"><td>${esc(c.et)} <span class="ud">${esc(c.ud)}</span></td><td>${nfmt(tm, 1)}</td><td>${vals.length ? nfmt(tm / vals.length, 1) : ''}</td><td>${mx ? `${nfmt(mx.c, 1)} (${mx.f.slice(8)})` : ''}</td><td>${nfmt(tp, 1)}</td><td>${varr === null ? '' : (varr > 0 ? '+' : '') + nfmt(varr, 1) + ' %'}</td><td class="${nav ? 'am' : ''}">${nav || ''}</td></tr>`;
  }
  $('vTab').innerHTML = h + '</table>';
  $('vTab').querySelectorAll('tr.clic').forEach(tr => tr.onclick = () => { $('vInd').value = tr.dataset.id; visualizar(false); window.scrollTo({ top: $('vG1').offsetTop - 120, behavior: 'smooth' }); });
  // Avisos
  const lista = [];
  for (let d = 1; d <= nd; d++) { const f = `${mes}-${String(d).padStart(2, '0')}`; for (const [k, a] of Object.entries(docs[f]?.avisos || {})) if (a) lista.push(`<li><b>${fFmt(f)}</b> · ${esc(porId[k]?.et || (k === 'desc' ? 'Descarga gas' : k))}: ${esc(a)}</li>`); }
  $('vAv').innerHTML = lista.length ? `<div class="aviso warn"><b>Valores destacados del mes (${lista.length})</b><ul>${lista.join('')}</ul></div>` : '<div class="aviso ok">Sin valores destacados este mes.</div>';
}
// Gráfico de barras en SVG (una serie). Pasar el ratón / tocar una barra muestra el detalle.
function barras(items) {
  const W = 640, H = 230, ml = 52, mr = 8, mt = 18, mb = 26, pw = W - ml - mr, ph = H - mt - mb;
  const vals = items.map(i => i.val).filter(esNum);
  if (!vals.length) return '<div class="vacio">Sin datos para este periodo</div>';
  let lo = Math.min(0, ...vals), hi = Math.max(0, ...vals); if (hi === lo) hi = lo + 1;
  const paso = (() => { const r = (hi - lo) / 4, p = 10 ** Math.floor(Math.log10(r)), n = r / p; return (n <= 1 ? 1 : n <= 2 ? 2 : n <= 5 ? 5 : 10) * p; })();
  lo = Math.floor(lo / paso) * paso; hi = Math.ceil(hi / paso) * paso;
  const Y = v => mt + ph - (v - lo) / (hi - lo) * ph, bw = pw / items.length, w = Math.max(2, Math.min(22, bw * 0.7));
  let s = `<svg viewBox="0 0 ${W} ${H}" class="graf" role="img">`;
  for (let v = lo; v <= hi + paso / 2; v += paso) s += `<line x1="${ml}" x2="${W - mr}" y1="${Y(v)}" y2="${Y(v)}" stroke="#E0E1DD"/><text x="${ml - 6}" y="${Y(v) + 4}" text-anchor="end" class="ax">${nfmt(v, 2)}</text>`;
  s += `<line x1="${ml}" x2="${W - mr}" y1="${Y(0)}" y2="${Y(0)}" stroke="#ADAFAF"/>`;
  const cada = Math.ceil(items.length / 16);
  items.forEach((it, i) => {
    const x = ml + i * bw + (bw - w) / 2;
    if (esNum(it.val) && it.val !== 0) {
      const y0 = Y(0), y1 = Y(it.val), hgt = Math.abs(y1 - y0), r = Math.min(4, hgt, w / 2);
      const col = it.val < 0 ? '#ADAFAF' : it.sel ? '#00C46B' : '#002C5F';
      if (it.val > 0) s += `<path d="M${x},${y0} V${y1 + r} Q${x},${y1} ${x + r},${y1} H${x + w - r} Q${x + w},${y1} ${x + w},${y1 + r} V${y0} Z" fill="${col}"/>`;
      else s += `<path d="M${x},${y0} V${y1 - r} Q${x},${y1} ${x + r},${y1} H${x + w - r} Q${x + w},${y1} ${x + w},${y1 - r} V${y0} Z" fill="${col}"/>`;
    }
    if (it.aviso) s += `<circle cx="${x + w / 2}" cy="${Math.min(Y(Math.max(0, it.val || 0)) - 8, H)}" r="5" fill="#FFDC41" stroke="#262729" stroke-width="1"/><text x="${x + w / 2}" y="${Math.min(Y(Math.max(0, it.val || 0)) - 5, H)}" text-anchor="middle" class="excl">!</text>`;
    if (i % cada === 0) s += `<text x="${x + w / 2}" y="${H - 8}" text-anchor="middle" class="ax">${esc(it.lab)}</text>`;
    s += `<rect x="${ml + i * bw}" y="${mt}" width="${bw}" height="${ph}" fill="transparent" data-tip="${esc(it.tip || '')}"/>`;
  });
  return s + '</svg>';
}
// Tooltip común para todos los gráficos
(() => {
  const tip = document.createElement('div'); tip.className = 'tip hidden'; document.body.appendChild(tip);
  const mover = (e, t) => {
    const p = e.touches ? e.touches[0] : e;
    tip.innerHTML = t; tip.classList.remove('hidden');
    const r = tip.getBoundingClientRect();
    tip.style.left = Math.min(window.innerWidth - r.width - 8, Math.max(8, p.clientX - r.width / 2)) + 'px';
    tip.style.top = Math.max(8, p.clientY - r.height - 14) + 'px';
  };
  document.addEventListener('mousemove', e => { const t = e.target.closest?.('[data-tip]'); if (t && t.dataset.tip) mover(e, t.dataset.tip); else tip.classList.add('hidden'); });
  document.addEventListener('touchstart', e => { const t = e.target.closest?.('[data-tip]'); if (t && t.dataset.tip) mover(e, t.dataset.tip); else tip.classList.add('hidden'); }, { passive: true });
})();

// ================= SUPERVISOR: DATOS DE SISTEMA =================
function htmlCampo(c, pref) {
  return `<div class="campo" id="${pref}c_${c.id}"><label><b>${esc(c.et)}</b>${c.ud ? ' (' + c.ud + ')' : ''}</label>
    <input id="${pref}_${c.id}" inputmode="decimal" autocomplete="off"><div class="ayuda" id="${pref}a_${c.id}"></div></div>`;
}
$('sCampos').innerHTML = '<fieldset><legend>Agua (SCADA)</legend>' + SISTEMA.filter(c => !c.id.startsWith('A')).map(c => htmlCampo(c, 's')).join('') +
  '</fieldset><fieldset><legend>Energía activa (contadores, Wh)</legend>' + SISTEMA.filter(c => c.id.startsWith('A')).map(c => htmlCampo(c, 's')).join('') + '</fieldset>';
$('sCampos').addEventListener('input', revisarSis);
$('sFecha').onchange = () => cambiarFechaSis($('sFecha').value);
function leerSis() { const v = {}, mal = []; for (const c of SISTEMA) { const x = num($('s_' + c.id).value); if (Number.isNaN(x)) mal.push(c.id); v[c.id] = x; } return { fecha: $('sFecha').value, v, mal }; }
function revisarSis() {
  const l = leerSis();
  const av = validar({ fecha: l.fecha, v: Object.fromEntries(Object.entries(l.v).filter(([, x]) => esNum(x))) }, id => previo(l.fecha, id), SISTEMA);
  for (const id of l.mal) av[id] = 'Número no válido';
  for (const c of SISTEMA) {
    const p = c.tipo === 'acum' ? previo(l.fecha, c.id) : null;
    $('sc_' + c.id).classList.toggle('am', !!av[c.id]);
    $('sa_' + c.id).textContent = av[c.id] ? '⚠ ' + av[c.id] : p ? `Anterior: ${nfmt(p.valor)} (${fFmt(p.fecha).slice(0, 5)})` : '';
  }
  return av;
}
async function cambiarFechaSis(f) {
  $('sFecha').value = f; $('sDia').value = diaSem(f); await cargarAlrededor(f);
  for (const c of SISTEMA) { const x = cache[f]?.v?.[c.id]; $('s_' + c.id).value = esNum(x) ? String(x).replace('.', ',') : ''; }
  revisarSis();
}
$('bGuardarSis').onclick = async () => {
  const l = leerSis(); if (l.mal.length) return toast('Hay números no válidos');
  const av = revisarSis(); const n = Object.keys(av).length;
  if (n && !(await confirmar(`<div class="aviso warn">Hay ${n} valor(es) destacado(s). ¿Guardar igualmente?</div>`))) return;
  const avisos = {}; for (const c of SISTEMA) avisos[c.id] = av[c.id] || null;
  const doc = { f: l.fecha, v: l.v, avisos, porSis: usuario.email, tsSis: new Date().toISOString() };
  try { await D.guardar(l.fecha, doc); cache[l.fecha] = mezclar(cache[l.fecha], doc); toast('Datos de sistema guardados'); }
  catch (e) { toast('Error: ' + traducir(e)); }
};

// ================= SUPERVISOR: EXPORTAR =================
$('eMes').onchange = infoExport;
async function infoExport() {
  const y = +($('eMes').value || hoy()).slice(0, 4);
  try {
    const l = await D.listarPlantillas(); const p = l.find(x => +x.anio === y);
    $('eInfo').innerHTML = p ? `<div class="aviso ok">Plantilla ${y}: <b>${esc(p.nombre)}</b> (subida el ${new Date(p.ts).toLocaleDateString('es-ES')} por ${esc((p.por || '').split('@')[0])}).</div>`
      : `<div class="aviso warn">No hay plantilla del año ${y}. Súbala en «Plantilla Excel» o seleccione un archivo abajo.</div>`;
  } catch (e) { $('eInfo').innerHTML = `<div class="aviso err">${esc(traducir(e))}</div>`; }
}
$('bExportar').onclick = async () => {
  const mes = $('eMes').value; if (!mes) return toast('Seleccione el mes');
  const y = +mes.slice(0, 4), m = +mes.slice(5);
  $('bExportar').disabled = true; $('eInforme').innerHTML = '<div class="aviso info">Generando…</div>';
  try {
    let buf, nombre;
    const file = $('eBase').files[0];
    if (file) { buf = await file.arrayBuffer(); nombre = file.name; }
    else { const p = await D.leerPlantilla(y); if (!p) throw new Error(`No hay plantilla del año ${y}. Súbala en «Plantilla Excel».`); buf = deB64(p.b64); nombre = p.meta.nombre; }
    await cargarRango(`${y - 1}-12`, mesSig(mes));
    const docs = cache;
    const p = prepararMes(mes, docs, hoy());
    const resumenes = [];
    for (let i = 0; i < m - 1; i++) { const mx = `${y}-${String(i + 1).padStart(2, '0')}`; const px = prepararMes(mx, docs, hoy()); resumenes.push(px.nLect ? resumenMes(mx, px, docs) : null); }
    const { blob, informe, nombre: nom } = await exportar(buf, { mes, ...p, resumenes, nombrePlantilla: nombre, recalcular: $('eRecalc').checked, corregir: $('eCorr').checked });
    const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = nom; document.body.appendChild(a); a.click(); a.remove();
    const nombres = c => c.map(x => `${x} (${porId[x]?.et || ''})`).join(', ');
    let h = `<div class="aviso ok"><b>${esc(nom)}</b> descargado.<br>Plantilla: ${esc(nombre)}</div>`;
    if (informe.meses.length) h += `<div class="aviso info"><b>Meses anteriores en las hojas anuales:</b><ul>${informe.meses.map(x => `<li>${esc(x)}</li>`).join('')}</ul></div>`;
    if (informe.correcciones.length) h += `<div class="aviso info"><b>Correcciones:</b><ul>${informe.correcciones.map(x => `<li>${esc(x)}</li>`).join('')}</ul></div>`;
    if (p.faltan.length) h += `<div class="aviso warn"><b>Días laborables sin lectura</b> (se copió la lectura anterior, en amarillo): ${p.faltan.join(', ')}</div>`;
    if (p.sinDatos.length) h += `<div class="aviso warn"><b>Columnas sin datos este mes</b> (rellenar en el Excel): ${esc(nombres(p.sinDatos))}</div>`;
    if (informe.pendientes.length) h += `<div class="aviso warn"><b>Datos manuales pendientes en el Excel:</b><ul>${informe.pendientes.slice(0, 40).map(x => `<li>${esc(x)}</li>`).join('')}</ul></div>`;
    informe.avisos.forEach(x => h += `<div class="aviso warn">${esc(x)}</div>`);
    if (p.avisos.length) h += `<div class="aviso warn"><b>Valores destacados (${p.avisos.length})</b><ul>${p.avisos.slice(0, 60).map(x => `<li>${esc(x)}</li>`).join('')}</ul></div>`;
    h += '<div class="aviso info">Abra el Excel, rellene los datos manuales (Iberdrola, queso, leche…), guárdelo y súbalo en «Plantilla Excel»: así el mes siguiente conserva esos datos.</div>';
    $('eInforme').innerHTML = h;
  } catch (e) { console.error(e); $('eInforme').innerHTML = `<div class="aviso err">${esc(e.message || e)}</div>`; }
  finally { $('bExportar').disabled = false; }
};

// ================= SUPERVISOR: PLANTILLA =================
async function verPlantillas() {
  try {
    const l = (await D.listarPlantillas()).sort((a, b) => b.anio - a.anio);
    $('pLista').innerHTML = l.length ? `<table><tr><th>Año</th><th>Archivo</th><th>Mes en K1</th><th>Subida</th></tr>${l.map(p => `<tr><td>${p.anio}</td><td>${esc(p.nombre)}</td><td>${esc(p.mesK1 || '')}</td><td>${new Date(p.ts).toLocaleString('es-ES')} · ${esc((p.por || '').split('@')[0])}</td></tr>`).join('')}</table>`
      : '<div class="aviso warn">Todavía no hay ninguna plantilla.</div>';
  } catch (e) { $('pLista').innerHTML = `<div class="aviso err">${esc(traducir(e))}</div>`; }
}
$('bSubirPla').onclick = async () => {
  const f = $('pArch').files[0]; if (!f) return toast('Seleccione el Excel');
  $('bSubirPla').disabled = true;
  try {
    const buf = await f.arrayBuffer(); const info = await infoPlantilla(buf, f.name);
    const prev = (await D.listarPlantillas()).find(x => +x.anio === info.anio);
    if (prev && !(await confirmar(`<div class="aviso warn">Ya existe la plantilla ${info.anio} (${esc(prev.nombre)}). ¿Sustituirla por ${esc(f.name)}?</div>`, 'Sustituir', 'Cancelar'))) return;
    await D.guardarPlantilla(info.anio, { nombre: f.name, ts: new Date().toISOString(), por: usuario.email, mesK1: info.mesK1, tam: f.size }, aB64(buf));
    toast(`Plantilla ${info.anio} guardada`); verPlantillas();
  } catch (e) { toast('Error: ' + (e.message || traducir(e))); }
  finally { $('bSubirPla').disabled = false; }
};

// ================= SUPERVISOR: IMPORTAR =================
const sisIds = new Set(SISTEMA.map(c => c.id));
function calcularAvisos(nuevos) {
  const todo = { ...cache }; for (const k in nuevos) todo[k] = mezclar(todo[k], nuevos[k]);
  const fs = Object.keys(todo).sort();
  for (const f of Object.keys(nuevos).sort()) {
    const i = fs.indexOf(f);
    const prev = id => { for (let j = i - 1; j >= 0; j--) { const x = todo[fs[j]]?.v?.[id]; if (esNum(x)) return { fecha: fs[j], valor: x }; } return null; };
    const d = nuevos[f]; const av = validar({ fecha: f, v: d.v, desc: d.desc }, prev);
    d.avisos = {}; for (const k in av) d.avisos[k] = av[k];
  }
}
$('bImportar').onclick = async () => {
  const fs = [...$('iArch').files]; if (!fs.length) return toast('Seleccione uno o varios archivos');
  const sobre = $('iSobre').checked; $('bImportar').disabled = true; let log = '';
  const out = m => $('iInforme').innerHTML = `<div class="aviso info">${m}<ul>${log}</ul></div>`;
  try {
    const nuevos = {}; let fut = 0, omit = 0;
    const anioMin = Math.min(...fs.map(f => +((/^(\d\d)\d\d_/.exec(f.name) || [0, 26])[1]) + 2000)) - 1;
    await cargarRango(`${anioMin}-12`, mesSig(hoy().slice(0, 7)));
    for (const file of fs) {
      out('Leyendo ' + esc(file.name) + '…');
      if (/\.json$/i.test(file.name)) {
        const j = JSON.parse(await file.text()); let n = 0;
        for (const [f, d] of Object.entries(j.lecturas || {})) {
          if (f > hoy()) { fut++; continue; }
          if (cache[f] && !sobre) { omit++; continue; }
          nuevos[f] = { ...d, f }; n++;
        }
        log += `<li>${esc(file.name)}: ${n} días</li>`; continue;
      }
      const { mes, dias } = await importar(await file.arrayBuffer());
      let n = 0;
      for (const [f, fila] of Object.entries(dias)) {
        if (f > hoy()) { fut++; continue; }
        const dom = esDomingo(f), dia0 = !f.startsWith(mes);
        const v = {}; for (const [k, x] of Object.entries(fila.v)) { if (dom && !sisIds.has(k)) continue; v[k] = x; }
        if (!Object.keys(v).length) continue;
        if ((cache[f] || nuevos[f]) && (dia0 || !sobre)) { omit++; continue; }
        nuevos[f] = { f, v, origen: 'importado', archivo: file.name }; if (fila.desc) nuevos[f].desc = fila.desc; n++;
      }
      log += `<li>${esc(file.name)} → ${MESES[+mes.slice(5) - 1]}-${mes.slice(0, 4)}: ${n} días</li>`;
    }
    calcularAvisos(nuevos);
    await D.guardarVarios(nuevos, (a, b) => out(`Guardando ${a} de ${b}…`));
    Object.assign(cache, Object.fromEntries(Object.entries(nuevos).map(([k, d]) => [k, mezclar(cache[k], d)])));
    $('iInforme').innerHTML = `<div class="aviso ok">Importación terminada: ${Object.keys(nuevos).length} días guardados · ${omit} omitidos (ya existían) · ${fut} con fecha futura descartados${fut ? ' (p. ej. la plantilla REV7 de enero 2027 contiene datos copiados de noviembre 2026)' : ''}.<ul>${log}</ul></div>`;
  } catch (e) { console.error(e); $('iInforme').innerHTML = `<div class="aviso err">${esc(e.message || traducir(e))}</div><div class="aviso info"><ul>${log}</ul></div>`; }
  finally { $('bImportar').disabled = false; }
};

// ================= SUPERVISOR: USUARIOS =================
$('bGuardarUsu').onclick = async () => {
  const l = id => [...new Set($(id).value.split(/[\s,;]+/).map(x => x.trim().toLowerCase()).filter(x => x.includes('@')))];
  const sup = [DUENO, ...l('uSup').filter(x => x !== DUENO)];
  const d = { supervisores: sup, tecnicos: l('uTec') };
  try { await D.guardarAcceso(d); acceso = d; toast('Usuarios guardados'); } catch (e) { toast('Error: ' + traducir(e)); }
};

// ================= ARRANQUE =================
$('modal').onclick = e => { if (e.target.id === 'modal') cerrarModal(); };
if ('serviceWorker' in navigator && location.hostname !== 'localhost') navigator.serviceWorker.register('sw.js').catch(() => {});
window.__app = { VERSION };
iniciar();
