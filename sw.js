/**
 * VENTO MSL - Offline-First Service Worker
 * Caches all application shell files, Excel parser library, icons, and fonts
 * so the app runs 100% offline on mobile phones after first visit.
 */

const CACHE_NAME = 'vento-msl-offline-v27';

const CORE_ASSETS = [
  './',
  './index.html',
  './index.css',
  './app.js',
  './manifest.json',
  './libs/xlsx.full.min.js',
  './icons/icon-192.png',
  './icons/icon-512.png',
  './icons/apple-touch-icon.png',
  './icons/icon.svg'
];

self.addEventListener('install', (event) => {
  event.waitUntil(
    caches.open(CACHE_NAME).then((cache) => {
      return Promise.all(
        CORE_ASSETS.map((asset) =>
          fetch(new Request(asset, { cache: 'reload' })).then((res) => {
            if (res && res.status === 200) {
              return cache.put(asset, res);
            }
          })
        )
      );
    }).then(() => self.skipWaiting())
  );
});

self.addEventListener('activate', (event) => {
  event.waitUntil(
    caches.keys().then((keys) => {
      return Promise.all(
        keys
          .filter((key) => key !== CACHE_NAME)
          .map((key) => caches.delete(key))
      );
    }).then(() => self.clients.claim())
  );
});

self.addEventListener('fetch', (event) => {
  if (event.request.method !== 'GET') return;

  const url = new URL(event.request.url);

  // Never serve stale cached assets during local development
  if (url.hostname === 'localhost' || url.hostname === '127.0.0.1') {
    return;
  }

  const isSameOrigin = url.origin === self.location.origin;
  const isGoogleFonts = url.hostname.includes('googleapis.com') || url.hostname.includes('gstatic.com');

  if (isSameOrigin) {
    // Network-first for app shell so updates show immediately when online,
    // falling back to cache when offline.
    event.respondWith(
      caches.open(CACHE_NAME).then((cache) => {
        return fetch(event.request, { cache: 'no-cache' })
          .then((networkResponse) => {
            if (networkResponse && networkResponse.status === 200) {
              cache.put(event.request, networkResponse.clone());
            }
            return networkResponse;
          })
          .catch(() =>
            cache.match(event.request, { ignoreSearch: true }).then((cached) => {
              if (cached) return cached;
              if (event.request.mode === 'navigate') {
                return cache.match('./index.html');
              }
              return undefined;
            })
          );
      })
    );
    return;
  }

  if (isGoogleFonts) {
    event.respondWith(
      caches.open(CACHE_NAME).then((cache) => {
        return cache.match(event.request).then((cachedResponse) => {
          const networkFetch = fetch(event.request)
            .then((networkResponse) => {
              if (networkResponse && (networkResponse.status === 200 || networkResponse.type === 'opaque')) {
                cache.put(event.request, networkResponse.clone());
              }
              return networkResponse;
            })
            .catch(() => cachedResponse);

          return cachedResponse || networkFetch;
        });
      })
    );
  }
});

