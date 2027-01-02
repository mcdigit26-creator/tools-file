const CACHE_NAME = 'convertools7-v71';
const LOCAL_ASSETS = [
  './',
  './index.html',
  './style.css',
  './manifest.json',
  './favicon.ico',
  './icons/icon-192.png',
  './icons/icon-512.png',
  './js/svg-canvas-fix.js',
  './js/app.js',
  './js/image-tool.js',
  './js/pasfoto-tool.js',
  './js/pdf-tool.js',
  './js/pdf-preview-addon.js',
  './js/pdf-split-addon.js',
  './js/office-tool.js',
  './js/office-preview-addon.js'
];

const CDN_ORIGINS = [
  'https://cdn.jsdelivr.net',
  'https://cdnjs.cloudflare.com',
  'https://fonts.googleapis.com',
  'https://fonts.gstatic.com',
  'https://esm.sh',
  'https://staticimgly.com'
];

const MAX_SW_CACHE_BYTES = 10 * 1024 * 1024; // 10 MB: hindari klon model AI 44-88 MB di RAM/kuota iOS 15

self.addEventListener('install', event => {
  self.skipWaiting();
  event.waitUntil(
    caches.open(CACHE_NAME).then(cache => {
      return Promise.allSettled(
        LOCAL_ASSETS.map(url => cache.add(url))
      ).then(results => {
        results.forEach((res, idx) => {
          if (res.status === 'rejected') {
            console.warn('[SW] Gagal precache:', LOCAL_ASSETS[idx], res.reason);
          }
        });
      });
    })
  );
});

self.addEventListener('activate', event => {
  event.waitUntil(
    caches.keys().then(keys =>
      Promise.all(
        keys.filter(k => k !== CACHE_NAME).map(k => caches.delete(k))
      )
    ).then(() => self.clients.claim())
  );
});

self.addEventListener('fetch', event => {
  const req = event.request;
  if (req.method !== 'GET') return;

  const url = new URL(req.url);
  const isSameOrigin = url.origin === self.location.origin;
  const isAllowedCdn = CDN_ORIGINS.some(origin => url.origin === origin);

  if (!isSameOrigin && !isAllowedCdn) return;

  // Jangan gandakan file model AI besar (44–88 MB) di cache SW karena memicu OOM/QuotaExceededError di iOS 15
  if (url.origin === 'https://staticimgly.com' && url.pathname.includes('/models/')) {
    return;
  }

  event.respondWith(
    caches.match(req).then(cached => {
      const fetchPromise = fetch(req).then(networkRes => {
        if (networkRes && (networkRes.status === 200 || networkRes.type === 'opaque')) {
          const contentLen = parseInt(networkRes.headers.get('content-length') || '0', 10);
          if (!contentLen || contentLen <= MAX_SW_CACHE_BYTES) {
            const clone = networkRes.clone();
            caches.open(CACHE_NAME)
              .then(cache => cache.put(req, clone))
              .catch(() => {});
          }
        }
        return networkRes;
      }).catch(() => cached);

      return cached || fetchPromise;
    })
  );
});
