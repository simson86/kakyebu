// Offline app shell, network-first: when online, every launch gets the latest files (so a
// deploy shows up on the next open); the cache is only the fallback for offline or a network
// that hasn't answered within NETWORK_TIMEOUT.
//
// HTTP caching is bypassed on purpose: GitHub Pages sends max-age=600, and filling the cache
// from that HTTP cache once stored a stale app.js under a new cache name, so updates appeared
// not to land. `cache: 'reload'` / `'no-cache'` always revalidate with the server.
//
// CACHE is also the version the app shows under 설정. Bump it on every deploy.
const CACHE = 'gagyebu-v10';
const SHELL = ['./', 'index.html', 'app.js', 'xlsx.js', 'manifest.webmanifest', 'icon-192.png', 'icon-512.png'];
const NETWORK_TIMEOUT = 3000;

self.addEventListener('install', e => {
  e.waitUntil(caches.open(CACHE)
    .then(c => c.addAll(SHELL.map(u => new Request(u, { cache: 'reload' }))))
    .then(() => self.skipWaiting()));
});

self.addEventListener('activate', e => {
  e.waitUntil(caches.keys()
    .then(keys => Promise.all(keys.filter(k => k !== CACHE).map(k => caches.delete(k))))
    .then(() => self.clients.claim()));
});

self.addEventListener('fetch', e => {
  if (e.request.method !== 'GET' || new URL(e.request.url).origin !== location.origin) return;
  e.respondWith((async () => {
    const cache = await caches.open(CACHE);
    // By URL, not by Request: a navigation Request can't be re-fetched with an init object.
    const network = fetch(e.request.url, { cache: 'no-cache', credentials: 'same-origin' }).then(res => {
      if (res.ok) cache.put(e.request, res.clone());
      return res;
    });
    network.catch(() => {});   // a late failure after the timeout must not surface as unhandled
    try {
      return await Promise.race([
        network,
        new Promise((_, reject) => setTimeout(() => reject(new Error('timeout')), NETWORK_TIMEOUT)),
      ]);
    } catch (_) {
      const cached = await cache.match(e.request, { ignoreSearch: true });
      return cached || network;   // nothing cached yet: keep waiting for the network
    }
  })());
});
