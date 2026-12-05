// Offline cache for the application shell. Network-first for HTML/model so a
// new deployment is picked up when online; cached copies are used offline.
const CACHE = 'jadwa-shell-v1';
const SHELL = ['./', 'index.html', 'css/app.css', 'model.json', 'assets/image1.png',
  'js/app.js', 'js/auth.js', 'js/cf.js', 'js/charts.js', 'js/engine.js', 'js/format.js',
  'js/grid.js', 'js/layout.js', 'js/print.js', 'js/storage.js', 'js/xlsx-import.js'];

self.addEventListener('install', (e) => {
  e.waitUntil(caches.open(CACHE).then(c => c.addAll(SHELL)).then(() => self.skipWaiting()));
});
self.addEventListener('activate', (e) => {
  e.waitUntil(caches.keys().then(keys => Promise.all(keys.filter(k => k !== CACHE).map(k => caches.delete(k))))
    .then(() => self.clients.claim()));
});
self.addEventListener('fetch', (e) => {
  const req = e.request;
  if (req.method !== 'GET' || new URL(req.url).origin !== location.origin) return;
  e.respondWith(
    fetch(req).then(res => {
      if (res.ok) { const copy = res.clone(); caches.open(CACHE).then(c => c.put(req, copy)); }
      return res;
    }).catch(() => caches.match(req, { ignoreSearch: true }).then(r => r || caches.match('index.html')))
  );
});
