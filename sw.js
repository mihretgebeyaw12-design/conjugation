const CACHE_NAME = 'welkait-transport-pwa-v7';
const ASSETS = ['./', './index.html', './manifest.json'];

self.addEventListener('install', (e) => {
  e.waitUntil(caches.open(CACHE_NAME).then((c) => c.addAll(ASSETS)));
  self.skipWaiting();
});

self.addEventListener('activate', (e) => {
  e.waitUntil(caches.keys().then((keys) => Promise.all(keys.filter((k) => k !== CACHE_NAME).map((k) => caches.delete(k)))));
  self.clients.claim();
});

self.addEventListener('fetch', (e) => {
  if (e.request.url.includes('script.google.com')) return;
  if (e.request.mode === 'navigate') {
    // open instantly from cache, refresh in the background
    const fresh = fetch(e.request).then(async (res) => { if (res.ok) await (await caches.open(CACHE_NAME)).put('./index.html', res.clone()); return res; });
    e.waitUntil(fresh.catch(() => {}));
    e.respondWith(caches.match('./index.html').then((c) => c || fresh));
    return;
  }
  e.respondWith(caches.match(e.request).then((cached) => cached || fetch(e.request).then((res) => { if (res && res.status === 200 && e.request.method === 'GET') { const clone = res.clone(); caches.open(CACHE_NAME).then((c) => c.put(e.request, clone)); } return res; })));
});