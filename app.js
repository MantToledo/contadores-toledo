// App Contadores TGT Toledo - v1.0.0
import { CAMPOS, SISTEMA, MENSUAL, TODOS, porId, validar, iso, sumarDias, esDomingo } from './campos.js';
import { datos, demo } from './datos.js';
import { exportar, importar, COLS, MESES } from './excel.js';
import { MARCA } from './config.js';

export const VERSION = '1.0.1';
const $ = id => document.getElementById(id);
const DIAS = ['Domingo', 'Lunes', 'Martes', 'Miércoles', 'Jueves', 'Viernes', 'Sábado'];
const hoy = () => { const d = new Date(); return new Date(d.getTime() - d.getTimezoneOffset() * 60000).toISOString().slice(0, 10); };
const diaSem = f => DIAS[new Date(f + 'T12:00:00Z').getUTCDay()];
const fFmt = f => f.split('-').reverse().join('/');
const nfmt = x => typeof x === 'number' ? x.toLocaleString('es-ES', { maximumFractionDigits: 3 }) : '';
const esc = s => String(s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
const num = s => { if (s === null || s === undefined) return null; s = String(s).trim().replace(/\s/g, ''); if (s === '') return null;
  if (s.includes(',')) s = s.replace(/\./g, '').replace(',', '.'); const x = Number(s); return isFinite(x) ? x : NaN; };
const mesSig = mes => { const [y, m] = mes.split('-').map(Number); return m === 12 ? `${y + 1}-01` : `${y}-${String(m + 1).padStart(2, '0')}`; };
const mesAnt = mes => { const [y, m] = mes.split('-').map(Number); return m === 1 ? `${y - 1}-12` : `${y}-${String(m - 1).padStart(2, '0')}`; };
const diasMes = mes => { const [y, m] = mes.split('-').map(Number); return new Date(Date.UTC(y, m, 0)).getUTCDate(); };

let D, usuario, rol, acceso;
let cache = {};          // lecturas cargadas (fecha -> doc)
let cargado = new Set(); // meses ya cargados

function toast(t) { const e = document.createElement('div'); e.className = 'toast'; e.textContent = t; document.body.appendChild(e); setTimeout(() => e.remove(), 2600); }
function modal(html) { $('modalC').innerHTML = html; $('modal').classList.remove('hidden'); }
function cerrarModal() { $('modal').classList.add('hidden'); }
function confirmar(html, si = 'Guardar igualmente', no = 'Revisar') {
  return new Promise(res => {
    modal(html + `<button class="btn btn-primary" id="mSi">${si}</button><button class="btn btn-secondary" id="mNo">${no}</button>`);
    $('mSi').onclick = () => { cerrarModal(); res(true); }; $('mNo').onclick = () => { cerrarModal(); res(false); };
  });
}

async function cargarMes(mes, forzar = false) {
  if (cargado.has(mes) && !forzar) return;
  const r = await D.rango(mes + '-01', mesSig(mes) + '-01');
  for (const k of Object.keys(cache)) if (k.startsWith(mes)) delete cache[k];
  Object.assign(cache, r); cargado.add(mes);
}
async function cargarAlrededor(fecha) { const m = fecha.slice(0, 7); await Promise.all([cargarMes(mesAnt(m)), cargarMes(m)]); }

// Última lectura anterior a "fecha" con valor en el campo id
function previo(fecha, id) {
  const fs = Object.keys(cache).filter(f => f < fecha).sort().reverse();
  for (const f of fs) { const x = cache[f]?.v?.[id]; if (typeof x === 'number') return { fecha: f, valor: x }; }
  return null;
}

// ================= SESIÓN =================
async function iniciar() {
  D = await datos();
  if (demo) $('demoAviso').classList.remove('hidden');
  D.alCambiarUsuario(async u => {
    usuario = u;
    if (!u) { mostrar('login'); return; }
    try { acceso = await D.acceso(); } catch (e) { acceso = null; }
    const em = u.email;
    const lo = a => (a || []).map(x => x.toLowerCase().trim());
    rol = acceso && lo(acceso.supervisores).includes(em) ? 'supervisor' : acceso && lo(acceso.tecnicos).includes(em) ? 'tecnico' : null;
    if (!rol) {
      mostrar('login');
      $('lMsg').innerHTML = `<div class="aviso err">El usuario ${esc(em)} no tiene permiso. Pida al supervisor que lo añada en «Usuarios».${acceso ? '' : '<br>(No existe el documento config/acceso en Firestore: vea la guía, paso de configuración inicial.)'}</div>`;
      await D.salir().catch(() => {}); return;
    }
    $('hUsuario').textContent = `${MARCA} · ${em.split('@')[0]} (${rol === 'supervisor' ? 'supervisor' : 'técnico'})`;
    document.querySelectorAll('.sup').forEach(e => e.classList.toggle('hidden', rol !== 'supervisor'));
    mostrar('app');
    if (!$('fResp').value) $('fResp').value = em.split('@')[0];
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
  try { await D.recordar(e); $('lMsg').innerHTML = '<div class="aviso ok">Se ha enviado un correo para cambiar la contraseña.</div>'; }
  catch (x) { $('lMsg').innerHTML = `<div class="aviso err">${esc(traducir(x))}</div>`; }
};
$('bSalir').onclick = () => { cache = {}; cargado.clear(); D.salir(); };
function traducir(e) {
  const c = e?.code || '';
  if (c.includes('invalid-credential') || c.includes('wrong-password') || c.includes('user-not-found')) return 'correo o contraseña incorrectos';
  if (c.includes('too-many-requests')) return 'demasiados intentos, espere unos minutos';
  if (c.includes('network')) return 'sin conexión a internet';
  if (c.includes('permission-denied')) return 'sin permiso (revise «Usuarios» y las reglas de Firestore)';
  return e?.message || String(e);
}

// ================= NAVEGACIÓN =================
document.querySelectorAll('nav button').forEach(b => b.onclick = () => {
  document.querySelectorAll('nav button').forEach(x => x.classList.toggle('on', x === b));
  ['vForm', 'vHist', 'vSup'].forEach(v => $(v).classList.toggle('hidden', v !== b.dataset.v));
  if (b.dataset.v === 'vHist') verHistorial();
  if (b.dataset.v === 'vSup') abrirSub(document.querySelector('.sub button.on').dataset.s);
});
document.querySelectorAll('.sub button').forEach(b => b.onclick = () => abrirSub(b.dataset.s));
function abrirSub(s) {
  document.querySelectorAll('.sub button').forEach(x => x.classList.toggle('on', x.dataset.s === s));
  ['sSis', 'sMes', 'sExp', 'sImp', 'sUsu'].forEach(x => $(x).classList.toggle('hidden', x !== s));
  if (s === 'sSis' && !$('sFecha').value) cambiarFechaSis(hoy());
  if (s === 'sMes') { if (!$('mMes').value) $('mMes').value = hoy().slice(0, 7); verMensual(); }
  if (s === 'sExp' && !$('eMes').value) { const h = hoy(); $('eMes').value = +h.slice(8) <= 10 ? mesAnt(h.slice(0, 7)) : h.slice(0, 7); }
  if (s === 'sUsu') { $('uSup').value = (acceso?.supervisores || []).join('\n'); $('uTec').value = (acceso?.tecnicos || []).join('\n'); }
}

// ================= FORMULARIO =================
const GRUPOS = [
  ['Agua', ['B', 'C', 'D', 'E', 'F', 'I', 'J', 'K', 'L', 'M', 'N']],
  ['Gas', ['G', 'H']],
  ['Compresores y centrífuga', ['O', 'P', 'Q']],
  ['Productos químicos (consumo)', ['Z', 'AA', 'AB', 'AC', 'AD']],
  ['Caldera y cámara', ['Y', 'hcam']],
  ['Temperaturas', ['tTr', 'tNo']],
];
function htmlCampo(c, pref) {
  return `<div class="campo" id="${pref}c_${c.id}"><label><b>${esc(c.et)}</b>${c.ud ? ' (' + c.ud + ')' : ''}</label>
    <input id="${pref}_${c.id}" inputmode="decimal" autocomplete="off" data-id="${c.id}"><div class="ayuda" id="${pref}a_${c.id}"></div></div>`;
}
function construirForm() {
  let h = '';
  for (const [t, ids] of GRUPOS) {
    h += `<fieldset><legend>${t}</legend>`;
    for (const id of ids) {
      h += htmlCampo(porId[id] || CAMPOS.find(c => c.id === id), 'f');
      if (id === 'G') h += `<label class="chk"><input type="checkbox" id="fDesc">Hubo descarga de gas LT hoy</label>
        <div id="fDescBox" class="hidden campo" ><div class="row"><div><label>% antes de la descarga</label><input id="fDA" inputmode="decimal"></div>
        <div><label>% después de la descarga</label><input id="fDD" inputmode="decimal"></div></div><div class="ayuda" id="fa_desc"></div></div>`;
      if (id === 'Z') h += `<label class="chk"><input type="checkbox" id="fRecZ">Hoy se ha recargado el depósito de coagulante</label>`;
    }
    h += '</fieldset>';
  }
  $('fCampos').innerHTML = h;
  $('fCampos').addEventListener('input', revisarForm);
  $('fDesc').onchange = () => { $('fDescBox').classList.toggle('hidden', !$('fDesc').checked); revisarForm(); };
  $('fRecZ').onchange = revisarForm;
  $('fFecha').onchange = () => cambiarFecha($('fFecha').value);
}
function leerForm() {
  const v = {}, mal = [];
  for (const c of CAMPOS) { const x = num($('f_' + c.id).value); if (Number.isNaN(x)) mal.push(c.id); v[c.id] = x; }
  const desc = $('fDesc').checked ? { antes: num($('fDA').value), despues: num($('fDD').value) } : { antes: null, despues: null };
  return { fecha: $('fFecha').value, v, desc, recargaZ: $('fRecZ').checked, mal };
}
function revisarForm() {
  const l = leerForm();
  const lv = { ...l, v: Object.fromEntries(Object.entries(l.v).filter(([, x]) => typeof x === 'number')) };
  if (lv.desc.antes === null && lv.desc.despues === null) delete lv.desc;
  const av = validar(lv, id => previo(l.fecha, id), CAMPOS);
  for (const id of l.mal) av[id] = 'Número no válido';
  for (const c of [...CAMPOS, { id: 'desc' }]) {
    const box = $('fc_' + c.id) || (c.id === 'desc' ? $('fDescBox') : null); if (!box) continue;
    const a = $('fa_' + c.id); const p = c.id !== 'desc' && c.tipo !== 'info' ? previo(l.fecha, c.id) : null;
    box.classList.toggle('am', !!av[c.id]);
    if (av[c.id]) a.textContent = '⚠ ' + av[c.id];
    else if (p && c.id !== 'desc') {
      const x = l.v[c.id]; let t = `Anterior: ${nfmt(p.valor)} (${fFmt(p.fecha).slice(0, 5)})`;
      if (typeof x === 'number' && c.tipo === 'acum') t += ` · consumo ${nfmt(Math.round((x - p.valor) * 1000) / 1000)}`;
      a.textContent = t;
    } else a.textContent = '';
  }
  return av;
}
async function cambiarFecha(f) {
  $('fFecha').value = f; $('fDia').value = diaSem(f);
  await cargarAlrededor(f);
  rellenarForm(cache[f]);
  const d = cache[f];
  $('fEstado').innerHTML = d && d.por ? `<div class="aviso warn">Ya existe una lectura de este día (${esc(d.por.split('@')[0])}${d.ts ? ', ' + new Date(d.ts).toLocaleString('es-ES') : ''}). Al guardar se actualizará.</div>`
    : esDomingo(f) ? '<div class="aviso info">Domingo: normalmente no se toma lectura.</div>' : '';
  revisarForm();
}
function rellenarForm(d) {
  for (const c of CAMPOS) { const x = d?.v?.[c.id]; $('f_' + c.id).value = typeof x === 'number' ? String(x).replace('.', ',') : ''; }
  const hay = typeof d?.desc?.antes === 'number';
  $('fDesc').checked = hay; $('fDescBox').classList.toggle('hidden', !hay);
  $('fDA').value = hay ? String(d.desc.antes).replace('.', ',') : ''; $('fDD').value = hay ? String(d.desc.despues ?? '').replace('.', ',') : '';
  $('fRecZ').checked = !!d?.recargaZ;
  $('fHora').value = d?.extra?.hora || new Date().toTimeString().slice(0, 5);
  if (d?.extra?.resp) $('fResp').value = d.extra.resp;
}
$('bLimpiar').onclick = () => { rellenarForm(null); revisarForm(); };
$('bGuardar').onclick = async () => {
  const l = leerForm();
  if (!l.fecha) return toast('Seleccione la fecha');
  if (l.fecha > hoy()) return toast('No se puede guardar una fecha futura');
  if (l.mal.length) return toast('Hay números no válidos: ' + l.mal.map(i => porId[i]?.et || i).join(', '));
  const llenos = CAMPOS.filter(c => typeof l.v[c.id] === 'number').length;
  if (!llenos) return toast('No hay ningún valor');
  const av = revisarForm();
  const n = Object.keys(av).length;
  if (n && !(await confirmar(`<h3 style="margin-top:0;color:var(--blue)">Hay ${n} valor${n > 1 ? 'es' : ''} destacado${n > 1 ? 's' : ''}</h3><div class="aviso warn"><ul>${Object.entries(av).map(([k, t]) => `<li><b>${esc(porId[k]?.et || (k === 'desc' ? 'Descarga gas' : k))}</b>: ${esc(t)}</li>`).join('')}</ul></div><p>Compruebe la lectura. Si es correcta, guárdela: quedará marcada en amarillo para el supervisor.</p>`))) return;
  const avisos = {}; for (const c of CAMPOS) avisos[c.id] = av[c.id] || null; avisos.desc = av.desc || null;
  const doc = { f: l.fecha, v: l.v, desc: l.desc, recargaZ: l.recargaZ, avisos,
    extra: { hora: $('fHora').value, resp: $('fResp').value.trim() }, por: usuario.email, ts: new Date().toISOString(), app: VERSION };
  $('bGuardar').disabled = true;
  try {
    const p = D.guardar(l.fecha, doc);
    // Con Firestore sin conexión la promesa no termina hasta sincronizar: no se espera más de 4 s
    const r = await Promise.race([p.then(() => 'ok'), new Promise(r => setTimeout(() => r('pend'), 4000))]);
    cache[l.fecha] = mezclar(cache[l.fecha], doc);
    toast(r === 'ok' ? 'Lectura guardada' : 'Guardada en el móvil. Se enviará al recuperar la conexión');
    $('fResumen').innerHTML = `<div class="aviso ok">Lectura del ${fFmt(l.fecha)} guardada${n ? ` con ${n} valor(es) destacado(s)` : ''}.</div>`;
    cambiarFecha(l.fecha);
  } catch (e) { modal(`<div class="aviso err">No se pudo guardar: ${esc(traducir(e))}</div><button class="btn btn-secondary" onclick="document.getElementById('modal').classList.add('hidden')">Cerrar</button>`); }
  finally { $('bGuardar').disabled = false; }
};
function mezclar(a, b) { const o = { ...(a || {}) }; for (const k in b) o[k] = (b[k] && typeof b[k] === 'object' && !Array.isArray(b[k])) ? mezclar(o[k], b[k]) : b[k]; return o; }

// ================= HISTORIAL =================
$('hMes').onchange = verHistorial;
async function verHistorial() {
  if (!$('hMes').value) $('hMes').value = hoy().slice(0, 7);
  const mes = $('hMes').value; await cargarMes(mes, true);
  const cols = rol === 'supervisor' ? TODOS : CAMPOS;
  let h = '<table><tr><th>Día</th>' + cols.map(c => `<th title="${esc(c.et)}">${esc(c.et.length > 16 ? c.et.slice(0, 15) + '…' : c.et)}</th>`).join('') + '<th>Resp.</th></tr>';
  let nl = 0, na = 0; const faltan = [];
  for (let d = 1; d <= diasMes(mes); d++) {
    const f = `${mes}-${String(d).padStart(2, '0')}`, x = cache[f];
    if (x?.por || x?.origen) nl++; else if (!esDomingo(f) && f <= hoy()) faltan.push(d);
    h += `<tr class="${esDomingo(f) ? 'dom' : ''} ${x ? 'clic' : ''}" data-f="${f}"><td>${d} ${diaSem(f).slice(0, 2)}</td>`;
    for (const c of cols) { const a = x?.avisos?.[c.id]; if (a) na++; h += `<td class="${a ? 'am' : ''}" ${a ? `title="${esc(a)}"` : ''}>${nfmt(x?.v?.[c.id])}</td>`; }
    h += `<td>${esc(x?.extra?.resp || (x?.origen === 'importado' ? 'importado' : ''))}</td></tr>`;
  }
  $('hTabla').innerHTML = h + '</table>';
  $('hResumen').innerHTML = `<div class="aviso info">${nl} lecturas · ${na} valores destacados${faltan.length ? ` · días laborables sin lectura: ${faltan.join(', ')}` : ''}</div>`;
  $('hTabla').querySelectorAll('tr.clic').forEach(tr => tr.onclick = () => { document.querySelector('nav button[data-v=vForm]').click(); cambiarFecha(tr.dataset.f); });
}

// ================= SUPERVISOR: DATOS DE SISTEMA =================
function construirSis() {
  $('sCampos').innerHTML = '<fieldset><legend>Agua (SCADA)</legend>' + SISTEMA.filter(c => !c.id.startsWith('A') && c.id !== 'ib').map(c => htmlCampo(c, 's')).join('') +
    '</fieldset><fieldset><legend>Energía activa (contadores)</legend>' + SISTEMA.filter(c => c.id.startsWith('A')).map(c => htmlCampo(c, 's')).join('') +
    '</fieldset><fieldset><legend>Iberdrola</legend>' + htmlCampo(porId.ib, 's') + '</fieldset>';
  $('sCampos').addEventListener('input', revisarSis);
  $('sFecha').onchange = () => cambiarFechaSis($('sFecha').value);
}
function leerSis() { const v = {}, mal = []; for (const c of SISTEMA) { const x = num($('s_' + c.id).value); if (Number.isNaN(x)) mal.push(c.id); v[c.id] = x; } return { fecha: $('sFecha').value, v, mal }; }
function revisarSis() {
  const l = leerSis();
  const av = validar({ fecha: l.fecha, v: Object.fromEntries(Object.entries(l.v).filter(([, x]) => typeof x === 'number')) }, id => previo(l.fecha, id), SISTEMA);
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
  for (const c of SISTEMA) { const x = cache[f]?.v?.[c.id]; $('s_' + c.id).value = typeof x === 'number' ? String(x).replace('.', ',') : ''; }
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

// ================= SUPERVISOR: MENSUAL =================
$('mMes').onchange = verMensual;
async function verMensual() {
  const d = await D.mensual($('mMes').value);
  $('mCampos').innerHTML = MENSUAL.map(c => `<label><b>${c.et}</b> (${c.ud})</label><input id="m_${c.id}" inputmode="decimal" value="${typeof d[c.id] === 'number' ? String(d[c.id]).replace('.', ',') : ''}">`).join('');
}
$('bGuardarMes').onclick = async () => {
  const o = {}; for (const c of MENSUAL) { const x = num($('m_' + c.id).value); if (Number.isNaN(x)) return toast('Número no válido en ' + c.et); o[c.id] = x; }
  try { await D.guardarMensual($('mMes').value, o); toast('Datos del mes guardados'); } catch (e) { toast('Error: ' + traducir(e)); }
};

// ================= SUPERVISOR: EXPORTAR =================
// Construye las 32 filas (día 0 + días 1..31) de la hoja contadores
export function prepararMes(mes, docs, hoyStr = hoy()) {
  const nd = diasMes(mes), ini = mes + '-01';
  const filas = [], amar = [];
  for (let i = 0; i <= 31; i++) { filas.push({}); amar.push(new Set()); }
  const ant = Object.keys(docs).filter(f => f < ini).sort().reverse();
  const sinDatos = [], aw = {}, ib = {}, avisos = [];
  for (const c of COLS) {
    if (c === 'U' || c === 'X') continue;
    const def = porId[c]; const acum = def && def.tipo !== 'diario' && def.tipo !== 'litros';
    let last; for (const f of ant) { const x = docs[f]?.v?.[c]; if (typeof x === 'number') { last = x; break; } }
    filas[0][c] = last;
    let alguno = false;
    for (let d = 1; d <= 31; d++) {
      const f = `${mes}-${String(d).padStart(2, '0')}`; const x = d <= nd ? docs[f]?.v?.[c] : undefined;
      if (typeof x === 'number') {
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
    r.U = (typeof r.S === 'number' || typeof r.T === 'number') ? (r.S || 0) + (r.T || 0) : undefined;
    r.X = (typeof r.V === 'number' || typeof r.W === 'number') ? (r.V || 0) + (r.W || 0) : undefined;
    if (d >= 1 && d <= nd) {
      const f = `${mes}-${String(d).padStart(2, '0')}`, x = docs[f];
      if (typeof x?.desc?.antes === 'number' && typeof x?.desc?.despues === 'number') aw[7 + d] = `G${6 + d}-${x.desc.antes}+${x.desc.despues}-G${7 + d}`;
      if (typeof x?.v?.ib === 'number') ib[d] = x.v.ib;
    }
  }
  const faltan = [];
  for (let d = 1; d <= nd; d++) { const f = `${mes}-${String(d).padStart(2, '0')}`; if (!esDomingo(f) && f <= hoyStr && !docs[f]?.por && !docs[f]?.origen) faltan.push(d); }
  return { filas, amar, aw, ib, sinDatos, faltan, avisos };
}

$('bExportar').onclick = async () => {
  const mes = $('eMes').value, file = $('eBase').files[0];
  if (!mes) return toast('Seleccione el mes'); if (!file) return toast('Seleccione el Excel base');
  $('bExportar').disabled = true; $('eInforme').innerHTML = '<div class="aviso info">Generando…</div>';
  try {
    const docs = { ...(await D.rango(mesAnt(mes) + '-01', mesSig(mes) + '-01')) };
    const p = prepararMes(mes, docs);
    const mensual = await D.mensual(mes);
    const { blob, informe, nombre } = await exportar(await file.arrayBuffer(), { mes, ...p, mensual, corregir: $('eCorr').checked });
    const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = nombre; document.body.appendChild(a); a.click(); a.remove();
    const nombres = c => c.map(x => `${x} (${porId[x]?.et || ''})`).join(', ');
    let h = `<div class="aviso ok"><b>${esc(nombre)}</b> descargado.<br>Base: ${informe.base}${informe.congelado ? ' · Congelado: ' + informe.congelado : ''}</div>`;
    if (informe.correcciones.length) h += `<div class="aviso info"><b>Correcciones en la plantilla:</b><ul>${informe.correcciones.map(x => `<li>${esc(x)}</li>`).join('')}</ul></div>`;
    if (p.faltan.length) h += `<div class="aviso warn"><b>Días laborables sin lectura</b> (se copió la lectura anterior, en amarillo): ${p.faltan.join(', ')}</div>`;
    if (p.sinDatos.length) h += `<div class="aviso warn"><b>Columnas sin datos este mes</b> (rellenar a mano en el Excel): ${esc(nombres(p.sinDatos))}</div>`;
    const mf = MENSUAL.filter(c => typeof mensual[c.id] !== 'number');
    if (mf.length) h += `<div class="aviso warn"><b>Datos mensuales pendientes:</b> ${mf.map(c => c.et).join(', ')}</div>`;
    if (p.avisos.length) h += `<div class="aviso warn"><b>Valores destacados (${p.avisos.length})</b><ul>${p.avisos.slice(0, 60).map(x => `<li>${esc(x)}</li>`).join('')}</ul></div>`;
    informe.avisos.forEach(x => h += `<div class="aviso info">${esc(x)}</div>`);
    h += '<div class="aviso info">Abra el Excel, revise las celdas amarillas, complete lo pendiente y <b>pulse Guardar</b>. Ese archivo será la base del mes siguiente.</div>';
    $('eInforme').innerHTML = h;
  } catch (e) { console.error(e); $('eInforme').innerHTML = `<div class="aviso err">${esc(e.message || e)}</div>`; }
  finally { $('bExportar').disabled = false; }
};

// ================= SUPERVISOR: IMPORTAR =================
$('bImportar').onclick = async () => {
  const fs = [...$('iArch').files]; if (!fs.length) return toast('Seleccione uno o varios Excel');
  const sobre = $('iSobre').checked; $('bImportar').disabled = true;
  const sisIds = new Set(SISTEMA.map(c => c.id)); let log = '';
  try {
    for (const file of fs) {
      const { mes, dias } = await importar(await file.arrayBuffer());
      await cargarMes(mes, true); await cargarMes(mesAnt(mes), true);
      let n = 0, s = 0;
      for (const [f, fila] of Object.entries(dias)) {
        const dom = esDomingo(f), dia0 = !f.startsWith(mes);
        const v = {};
        for (const [k, x] of Object.entries(fila)) {
          if (k === 'U' || k === 'X') continue;
          if (dom && !sisIds.has(k)) continue;          // domingo: copia del sábado, sólo datos de sistema
          v[k] = x;
        }
        if (!Object.keys(v).length) continue;
        const existe = cache[f];
        if (existe && (dia0 || !sobre)) { s++; continue; }
        await D.guardar(f, { f, v, origen: 'importado', archivo: file.name }); cache[f] = mezclar(existe, { f, v, origen: 'importado' }); n++;
      }
      log += `<li>${esc(file.name)} → ${MESES[+mes.slice(5) - 1]}-${mes.slice(0, 4)}: ${n} días importados, ${s} omitidos (ya existían)</li>`;
      $('iInforme').innerHTML = `<div class="aviso info"><ul>${log}</ul></div>`;
    }
    $('iInforme').innerHTML = `<div class="aviso ok">Importación terminada<ul>${log}</ul></div>`;
  } catch (e) { $('iInforme').innerHTML = `<div class="aviso err">${esc(e.message || e)}</div><div class="aviso info"><ul>${log}</ul></div>`; }
  finally { $('bImportar').disabled = false; }
};

// ================= SUPERVISOR: USUARIOS =================
$('bGuardarUsu').onclick = async () => {
  const l = id => [...new Set($(id).value.split(/[\s,;]+/).map(x => x.trim().toLowerCase()).filter(x => x.includes('@')))];
  const d = { supervisores: l('uSup'), tecnicos: l('uTec') };
  if (!d.supervisores.includes(usuario.email)) return toast('No puede quitarse a sí mismo de supervisores');
  try { await D.guardarAcceso(d); acceso = d; toast('Usuarios guardados'); } catch (e) { toast('Error: ' + traducir(e)); }
};

// ================= ARRANQUE =================
$('modal').onclick = e => { if (e.target.id === 'modal') cerrarModal(); };
construirForm(); construirSis();
if ('serviceWorker' in navigator && !demo) navigator.serviceWorker.register('sw.js').catch(() => {});
if ('serviceWorker' in navigator && demo && location.hostname !== 'localhost') navigator.serviceWorker.register('sw.js').catch(() => {});
window.__app = { prepararMes, VERSION };
iniciar();
