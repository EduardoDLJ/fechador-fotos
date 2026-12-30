// Guarda la app en el celular para que abra aunque no haya señal (las fotos van en la cola).
const C = 'fotos-av-v4', FILES = ['./', 'index.html', 'config.js', 'logic.js', 'graph.js', 'calle.js', 'observaciones.js', 'msal-browser.min.js', 'manifest.json', 'icono-192.png', 'logo-blanco.png', 'apple-touch-icon.png'];
self.addEventListener('install', e => { e.waitUntil(caches.open(C).then(c => c.addAll(FILES)).then(() => self.skipWaiting())); });
self.addEventListener('activate', e => { e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== C).map(k => caches.delete(k)))).then(() => self.clients.claim())); });
self.addEventListener('fetch', e => {
  const u = new URL(e.request.url);
  if (e.request.method !== 'GET' || u.origin !== location.origin) return; // Microsoft y SharePoint: siempre en línea
  e.respondWith(fetch(e.request).then(r => { const k = r.clone(); caches.open(C).then(c => c.put(e.request, k)); return r; })
    .catch(() => caches.match(e.request, { ignoreSearch: true })));
});
