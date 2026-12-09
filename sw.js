// Service worker: red primero, caché si no hay conexión
const CACHE = 'toledo-v1.1.0';
const ARCHIVOS = ['./', 'index.html', 'app.js', 'campos.js', 'datos.js', 'excel.js', 'calculo.js', 'config.js', 'jszip.min.js',
  'manifest.webmanifest', 'logo-quant.svg', 'logo-cliente.png', 'logo-quant-blanco.png', 'icon-192.png', 'icon-512.png', 'apple-touch-icon.png'];
self.addEventListener('install', e => { e.waitUntil(caches.open(CACHE).then(c => c.addAll(ARCHIVOS)).then(() => self.skipWaiting())); });
self.addEventListener('activate', e => { e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== CACHE && k !== 'toledo-fb').map(k => caches.delete(k)))).then(() => self.clients.claim())); });
self.addEventListener('fetch', e => {
  const u = new URL(e.request.url);
  if (e.request.method !== 'GET') return;
  if (u.hostname === 'www.gstatic.com') { // SDK de Firebase: caché primero
    e.respondWith(caches.open('toledo-fb').then(c => c.match(e.request).then(r => r || fetch(e.request).then(n => { c.put(e.request, n.clone()); return n; }))));
    return;
  }
  if (u.origin !== location.origin) return; // Firestore/Auth: los gestiona el SDK
  e.respondWith(fetch(e.request).then(r => { const c = r.clone(); caches.open(CACHE).then(k => k.put(e.request, c)); return r; })
    .catch(() => caches.match(e.request).then(r => r || caches.match('index.html'))));
});
