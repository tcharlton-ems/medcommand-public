/* MedCommand service worker — offline support for field use.
 *
 * Strategy:
 *   - /vendor/*            cache-first (immutable bundled libraries)
 *   - navigations & /      network-first, fall back to cached shell (offline)
 *   - GET /api/state       network-first, fall back to last cached protocols
 *   - everything else GET  network, fall back to cache
 * Non-GET requests (auth, saves, deletes) are never intercepted.
 */
/* Bump CACHE whenever the app shell or vendored libraries change so clients
 * discard the old cache and re-precache the new files. */
const CACHE = 'medcmd-v1';
const SHELL = ['/', '/vendor/marked.min.js', '/vendor/purify.min.js'];

self.addEventListener('install', e => {
  // Precache with cache: 'reload' so we bypass the browser HTTP cache and pull
  // fresh copies from the network — otherwise a previously "immutable"-cached
  // library would keep an old version even after an update.
  e.waitUntil(
    caches.open(CACHE).then(c => Promise.all(
      SHELL.map(u => fetch(new Request(u, { cache: 'reload' })).then(res => c.put(u, res.clone())))
    )).then(() => self.skipWaiting())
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
  const req = e.request;
  if (req.method !== 'GET') return; // never touch auth / saves / deletes
  const url = new URL(req.url);
  if (url.origin !== self.location.origin) return; // only same-origin

  // Vendored libraries — stale-while-revalidate: serve the cached copy fast,
  // but refresh it in the background so an updated library is picked up on the
  // next load (avoids clients pinning an old cached version forever).
  if (url.pathname.startsWith('/vendor/')) {
    e.respondWith(
      caches.open(CACHE).then(c => c.match(req).then(cached => {
        const network = fetch(req).then(res => { c.put(req, res.clone()); return res; }).catch(() => cached);
        return cached || network;
      }))
    );
    return;
  }

  // App shell (HTML navigations, "/") and live protocol data — network-first so
  // online users always get fresh content, with a cached fallback when offline.
  if (req.mode === 'navigate' || url.pathname === '/' || url.pathname === '/api/state') {
    e.respondWith(
      fetch(req).then(res => {
        const clone = res.clone();
        caches.open(CACHE).then(c => c.put(req, clone));
        return res;
      }).catch(() => caches.match(req).then(c => c || caches.match('/')))
    );
    return;
  }

  // Default: network, fall back to cache
  e.respondWith(fetch(req).catch(() => caches.match(req)));
});
