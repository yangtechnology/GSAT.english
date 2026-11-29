// Vocab Nexus Service Worker
importScripts('https://storage.googleapis.com/workbox-cdn/releases/6.4.1/workbox-sw.js');

if (workbox) {
  // Cache primary application shell assets (HTML, CSS, JS)
  workbox.routing.registerRoute(
    ({ request }) =>
      request.destination === 'document' ||
      request.destination === 'script' ||
      request.destination === 'style',
    new workbox.strategies.StaleWhileRevalidate({
      cacheName: 'vocab-nexus-static-v2',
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
