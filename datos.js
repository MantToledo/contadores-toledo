// Capa de datos: Firebase (Auth + Firestore) o modo DEMO (localStorage, sin servidor)
import { FIREBASE, MODO_DEMO } from './config.js';

const FB = 'https://www.gstatic.com/firebasejs/10.12.5/';
export const demo = MODO_DEMO || !FIREBASE.apiKey || FIREBASE.apiKey.startsWith('PEGUE') || location.search.includes('demo=1');

let api = null;

// ---------------- Firebase ----------------
async function crearFirebase() {
  const [{ initializeApp }, A, F] = await Promise.all([
    import(FB + 'firebase-app.js'), import(FB + 'firebase-auth.js'), import(FB + 'firebase-firestore.js')]);
  const app = initializeApp(FIREBASE);
  const auth = A.getAuth(app);
  let db;
  try { db = F.initializeFirestore(app, { localCache: F.persistentLocalCache({ tabManager: F.persistentMultipleTabManager() }) }); }
  catch { db = F.getFirestore(app); }
  return {
    alCambiarUsuario: cb => A.onAuthStateChanged(auth, u => cb(u ? { email: u.email.toLowerCase(), uid: u.uid } : null)),
    entrar: (e, p) => A.signInWithEmailAndPassword(auth, e, p),
    salir: () => A.signOut(auth),
    recordar: e => A.sendPasswordResetEmail(auth, e),
    async acceso() { const s = await F.getDoc(F.doc(db, 'config', 'acceso')); return s.exists() ? s.data() : null; },
    guardarAcceso: d => F.setDoc(F.doc(db, 'config', 'acceso'), d),
    async leer(fecha) { const s = await F.getDoc(F.doc(db, 'lecturas', fecha)); return s.exists() ? s.data() : null; },
    // merge: sólo sobrescribe los campos enviados (v.B, sis.R ...)
    guardar: (fecha, datos) => F.setDoc(F.doc(db, 'lecturas', fecha), datos, { merge: true }),
    borrar: fecha => F.deleteDoc(F.doc(db, 'lecturas', fecha)),
    async rango(desde, hasta) { // [desde, hasta)
      const q = F.query(F.collection(db, 'lecturas'), F.where('f', '>=', desde), F.where('f', '<', hasta));
      const r = await F.getDocs(q); const out = {}; r.forEach(d => out[d.id] = d.data()); return out;
    },
    // Escritura en lotes (importaciones): hasta 400 documentos por lote
    async guardarVarios(mapa, alAvanzar) {
      const ks = Object.keys(mapa); let n = 0;
      for (let i = 0; i < ks.length; i += 400) {
        const b = F.writeBatch(db);
        for (const k of ks.slice(i, i + 400)) b.set(F.doc(db, 'lecturas', k), mapa[k], { merge: true });
        await b.commit(); n += Math.min(400, ks.length - i); alAvanzar && alAvanzar(n, ks.length);
      }
    },
    // Plantilla Excel del año, partida en trozos (límite de 1 MB por documento)
    async guardarPlantilla(anio, meta, b64) {
      const T = 600000, partes = Math.ceil(b64.length / T);
      for (let i = 0; i < partes; i++) await F.setDoc(F.doc(db, 'plantillas', String(anio), 'partes', String(i)), { d: b64.slice(i * T, (i + 1) * T) });
      await F.setDoc(F.doc(db, 'plantillas', String(anio)), { ...meta, partes });
    },
    async leerPlantilla(anio) {
      const m = await F.getDoc(F.doc(db, 'plantillas', String(anio))); if (!m.exists()) return null;
      const meta = m.data(); let b64 = '';
      for (let i = 0; i < meta.partes; i++) b64 += (await F.getDoc(F.doc(db, 'plantillas', String(anio), 'partes', String(i)))).data().d;
      return { meta, b64 };
    },
    async listarPlantillas() { const r = await F.getDocs(F.collection(db, 'plantillas')); const o = []; r.forEach(d => o.push({ anio: d.id, ...d.data() })); return o; },
  };
}

// ---------------- DEMO (localStorage) ----------------
function crearDemo() {
  const K = 'toledo_demo_';
  const get = k => { try { return JSON.parse(localStorage.getItem(K + k)); } catch { return null; } };
  const set = (k, v) => localStorage.setItem(K + k, JSON.stringify(v));
  const merge = (a, b) => { const o = { ...(a || {}) }; for (const k in b) o[k] = (b[k] && typeof b[k] === 'object' && !Array.isArray(b[k])) ? merge(o[k], b[k]) : b[k]; return o; };
  if (!get('acceso')) set('acceso', { supervisores: ['supervisor@demo', 'digoandrada@icloud.com'], tecnicos: ['tecnico@demo'] });
  let cb = null;
  return {
    alCambiarUsuario(f) { cb = f; const u = get('usuario'); setTimeout(() => f(u), 0); },
    async entrar(e) { const u = { email: e.toLowerCase(), uid: e }; set('usuario', u); cb && cb(u); },
    async salir() { localStorage.removeItem(K + 'usuario'); cb && cb(null); },
    async recordar() {},
    async acceso() { return get('acceso'); },
    async guardarAcceso(d) { set('acceso', d); },
    async leer(f) { return (get('lect') || {})[f] || null; },
    async guardar(f, d) { const L = get('lect') || {}; L[f] = merge(L[f], d); set('lect', L); },
    async borrar(f) { const L = get('lect') || {}; delete L[f]; set('lect', L); },
    async rango(a, b) { const L = get('lect') || {}; const o = {}; for (const k in L) if (k >= a && k < b) o[k] = L[k]; return o; },
    async guardarVarios(mapa, alAvanzar) { const L = get('lect') || {}; for (const k in mapa) L[k] = merge(L[k], mapa[k]); set('lect', L); alAvanzar && alAvanzar(Object.keys(mapa).length, Object.keys(mapa).length); },
    async guardarPlantilla(anio, meta, b64) { const P = get('plant') || {}; P[anio] = { meta: { ...meta, partes: 1 }, b64 }; set('plant', P); },
    async leerPlantilla(anio) { return (get('plant') || {})[anio] || null; },
    async listarPlantillas() { const P = get('plant') || {}; return Object.keys(P).map(a => ({ anio: a, ...P[a].meta })); },
  };
}

export async function datos() {
  if (!api) api = demo ? crearDemo() : await crearFirebase();
  return api;
}
