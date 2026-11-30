// Vocab Nexus Service Worker
importScripts('https://storage.googleapis.com/workbox-cdn/releases/6.4.1/workbox-sw.js');

const ACTIVE_CACHES = ['vocab-nexus-static-v3', 'vocab-nexus-media-v2'];

if (workbox) {
  workbox.core.skipWaiting();
  workbox.core.clientsClaim();

  // Primary application shell assets (HTML, CSS, JS) - Network First with 3s offline fallback
  workbox.routing.registerRoute(
    ({ request }) =>
      request.destination === 'document' ||
      request.destination === 'script' ||
      request.destination === 'style',
    new workbox.strategies.NetworkFirst({
      cacheName: 'vocab-nexus-static-v3',
      networkTimeoutSeconds: 3,
    })
  );

  // Cache images and web fonts (Cache First)
  workbox.routing.registerRoute(
    ({ request }) =>
      request.destination === 'image' || request.destination === 'font',
    new workbox.strategies.CacheFirst({
      cacheName: 'vocab-nexus-media-v2',
      plugins: [
        new workbox.expiration.ExpirationPlugin({
          maxEntries: 60,
          maxAgeSeconds: 30 * 24 * 60 * 60, // 30 days
        }),
      ],
    })
  );
} else {
  console.warn('Vocab Nexus SW: Workbox failed to load.');
}

// Clean up legacy caches on activate
self.addEventListener('activate', (event) => {
  event.waitUntil(
    caches.keys().then((cacheNames) =>
      Promise.all(
        cacheNames
          .filter((name) => name.startsWith('vocab-nexus-') && !ACTIVE_CACHES.includes(name))
          .map((name) => caches.delete(name))
      )
    )
  );
});
