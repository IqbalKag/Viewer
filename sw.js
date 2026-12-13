// Service worker for the Inventory VIEWER: keeps a copy of the app on the phone so it opens offline.
// The inventory data itself is not here; it is in IndexedDB ('inventory-viewer').
// To force every phone to take a new version, bump the number in CACHE_NAME.
//
// Both apps live on the same site (yourname.github.io), so they share one cache storage.
// This worker only ever touches caches whose name starts with CACHE_PREFIX,
// so it can never delete the collector app's 'inventory-v1' cache.
const CACHE_PREFIX = 'inventory-viewer-';
const CACHE_NAME = CACHE_PREFIX + 'v1';

const PRECACHE = [
  './',
  './index.html',
  './core.js',
  './xlsx.mini.min.js',
  './manifest.json',
  './android-chrome-192x192.png',
  './android-chrome-512x512.png',
  './apple-touch-icon.png'
];

// Install: store each file separately; one failure must not block the rest.
self.addEventListener('install', event => {
  event.waitUntil(
    caches.open(CACHE_NAME)
      .then(cache => Promise.all(PRECACHE.map(url => cache.add(url).catch(() => {}))))
      .then(() => self.skipWaiting())
  );
});

// Activate: remove only OUR older caches (e.g. inventory-viewer-v0), then take control.
self.addEventListener('activate', event => {
  event.waitUntil(
    caches.keys()
      .then(keys => Promise.all(
        keys.filter(k => k.startsWith(CACHE_PREFIX) && k !== CACHE_NAME).map(k => caches.delete(k))
      ))
      .then(() => self.clients.claim())
  );
});

// Fetch (stale-while-revalidate): answer from the cache at once, refresh it in the background.
// Only this app's own files: the OneDrive download (another site) always goes straight to the network.
self.addEventListener('fetch', event => {
  const request = event.request;
  if (request.method !== 'GET') return;
  const url = new URL(request.url);
  if (url.origin !== self.location.origin) return;
  // Stay inside this app's folder, so a sibling app on the same site is never served from here.
  if (!url.pathname.startsWith(new URL('./', self.location).pathname)) return;

  event.respondWith(
    caches.open(CACHE_NAME).then(cache =>
      cache.match(request, { ignoreSearch: true }).then(cached => {
        const fresh = fetch(request).then(response => {
          if (response && response.ok) cache.put(request, response.clone());
          return response;
        });
        if (cached) {
          event.waitUntil(fresh.catch(() => {}));
          return cached;
        }
        return fresh.catch(err => {
          if (request.mode === 'navigate') {
            return cache.match('./index.html').then(page => page || Promise.reject(err));
          }
          throw err;
        });
      })
    )
  );
});
