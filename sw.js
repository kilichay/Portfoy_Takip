const CACHE_NAME = 'portfoy-pwa-v1.0.0';
const ASSETS = [
    './',
    './index.html',
    './engine.js',
    './app.js',
    './seed-data.js',
    './manifest.json',
    './icon-192.png',
    './icon-512.png'
];

self.addEventListener('install', (e) => {
    e.waitUntil(
        caches.open(CACHE_NAME)
            .then((cache) => cache.addAll(ASSETS))
            .catch(() => null)
    );
    self.skipWaiting();
});

self.addEventListener('activate', (e) => {
    e.waitUntil(
        caches.keys().then((keys) =>
            Promise.all(keys.map((key) => {
                if (key !== CACHE_NAME) return caches.delete(key);
            }))
        ).then(() => self.clients.claim())
    );
});

self.addEventListener('fetch', (e) => {
    const req = e.request;
    if (req.method !== 'GET') return;

    let url;
    try { url = new URL(req.url); } catch (err) { return; }

    // Farklı kökenli istekler (canlı fiyat, proxy): tarayıcıya bırak
    if (url.origin !== self.location.origin) return;

    // Sayfa geçişleri: önce ağ (güncel HTML), hata olursa önbellek
    if (req.mode === 'navigate') {
        e.respondWith(
            fetch(req).then((resp) => {
                if (resp && resp.status === 200) {
                    const clone = resp.clone();
                    caches.open(CACHE_NAME).then((cache) => cache.put(req, clone)).catch(() => null);
                }
                return resp;
            }).catch(() => caches.match('./index.html'))
        );
        return;
    }

    // Uygulama kabuğu: önce önbellek, yoksa ağdan al ve önbelleğe ekle
    e.respondWith(
        caches.match(req).then((cached) => {
            if (cached) return cached;
            return fetch(req).then((resp) => {
                if (resp && resp.status === 200 && resp.type === 'basic') {
                    const clone = resp.clone();
                    caches.open(CACHE_NAME).then((cache) => cache.put(req, clone)).catch(() => null);
                }
                return resp;
            });
        })
    );
});
