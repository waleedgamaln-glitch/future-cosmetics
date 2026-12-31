const CACHE_NAME = 'future-cosmetics-v2';
const ASSETS = [
  './index.html',
  './manifest.json',
  './icon-192.png',
  './icon-512.png'
];

self.addEventListener('install', (event) => {
  event.waitUntil(
    caches.open(CACHE_NAME).then((cache) => cache.addAll(ASSETS)).catch(() => {})
  );
  self.skipWaiting();
});

self.addEventListener('activate', (event) => {
  event.waitUntil(
    caches.keys().then((keys) =>
      Promise.all(keys.filter((k) => k !== CACHE_NAME).map((k) => caches.delete(k)))
    )
  );
  self.clients.claim();
});

// Network-first: always try to fetch the latest version first.
// Only fall back to the cached copy if there's no internet connection.
//
// { cache: 'no-store' } is the key fix here: without it, the BROWSER's own
// HTTP cache (separate from this service worker's cache) can silently hand
// back a stale response to fetch() -- even though this code is already
// "network-first" -- because the fetch() call itself never actually reaches
// the server. no-store forces every fetch to genuinely hit the network.
self.addEventListener('fetch', (event) => {
  if(event.request.url.includes('tile.openstreetmap.org')) return;  // map tiles use the browser's own cache
  event.respondWith(
    fetch(event.request, { cache: 'no-store' })
      .then((response) => {
        const clone = response.clone();
        caches.open(CACHE_NAME).then((cache) => cache.put(event.request, clone));
        return response;
      })
      .catch(() =>
        caches.match(event.request).then((cached) => cached || caches.match('./index.html'))
      )
  );
});
