/* Service Worker â€” Registro de Visitas NOC N2 */
const CACHE = 'noc-n2-v97';
const SHELL = [
  './',
  './index.html',
  './manifest.json',
  './jszip.min.js',
  './datos-restaurados.js',
  './icons/icon-192.png',
  './icons/icon-512.png',
  'https://cdn.jsdelivr.net/npm/xlsx-js-style@1.2.0/dist/xlsx.bundle.js',
  'https://cdn.jsdelivr.net/npm/jszip@3.10.1/dist/jszip.min.js',
  'https://cdn.jsdelivr.net/npm/localforage@1.10.0/dist/localforage.min.js'
];

self.addEventListener('install', e => {
  e.waitUntil(
    caches.open(CACHE)
      .then(c => Promise.allSettled(SHELL.map(u => c.add(u))))
      .then(() => self.skipWaiting())
  );
});

self.addEventListener('activate', e => {
  e.waitUntil(
    caches.keys()
      .then(keys => Promise.all(keys.filter(k => k !== CACHE).map(k => caches.delete(k))))
      .then(() => self.clients.claim())
  );
});

self.addEventListener('fetch', e => {
  const url = new URL(e.request.url);
  // Nunca interceptar llamadas al backend ni a Google Drive
  if (url.hostname.includes('script.google') || url.hostname.includes('googleapis') || url.hostname.includes('ggpht') || url.hostname.includes('googleusercontent') || url.hostname.includes('drive.google') || url.hostname.includes('images.weserv.nl')) return;
  if (e.request.method !== 'GET') return;

  // CDN: stale-while-revalidate (offline despues de la 1ra visita)
  if (url.hostname.includes('cdn.jsdelivr')) {
    e.respondWith(
      caches.open(CACHE).then(async c => {
        const hit = await c.match(e.request);
        const net = fetch(e.request).then(res => {
          if (res.ok) c.put(e.request, res.clone());
          return res;
        }).catch(() => hit);
        return hit || net;
      })
    );
    return;
  }

  // HTML: siempre desde la red para no mostrar versiones antiguas
  if (url.origin === location.origin && (url.pathname === '/' || url.pathname.endsWith('/index.html'))) {
    e.respondWith(
      fetch(e.request).then(res => {
        if (res.ok) { const clone = res.clone(); caches.open(CACHE).then(c => c.put(e.request, clone)); }
        return res;
      }).catch(() => caches.match(e.request) || caches.match('./index.html'))
    );
    return;
  }

  // App shell: cache-first con red de respaldo
  e.respondWith(
    caches.match(e.request, { ignoreSearch: true }).then(hit =>
      hit || fetch(e.request).then(res => {
        if (res.ok && url.origin === location.origin) {
          const clone = res.clone();
          caches.open(CACHE).then(c => c.put(e.request, clone));
        }
        return res;
      }).catch(() => caches.match('./index.html'))
    )
  );
});
