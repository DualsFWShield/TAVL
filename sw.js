const CACHE_NAME = 'tavl-cache-v3';
const ASSETS_TO_CACHE = [
    './',
    './index.html',
    './style.css',
    './dfws-adapter.css',
    './dfws-bridge.js',
    './script.js',
    './exceljs.min.js',
    './manifest.json',
    './dfws-core/css/dfws-core.css',
    './dfws-core/css/dfws-tokens.css',
    './dfws-core/css/dfws-components.css',
    './dfws-core/css/themes/presets.css',
    './dfws-core/css/themes/style-standard.css',
    './dfws-core/css/themes/style-liquid-glass.css',
    './dfws-core/css/themes/style-nothing.css',
    './dfws-core/css/themes/style-flat.css',
    './dfws-core/css/themes/style-neon.css',
    './dfws-core/js/dfws-bootstrap.js',
    './dfws-core/js/dfws-engine.js',
    './dfws-core/js/dfws-shell.js'
];

// Install Event - Cache assets
self.addEventListener('install', (event) => {
    event.waitUntil(
        caches.open(CACHE_NAME)
            .then((cache) => {
                console.log('[Service Worker] Caching all: app shell and content');
                return cache.addAll(ASSETS_TO_CACHE);
            })
    );
});

// Fetch Event - Serve from cache, fall back to network
self.addEventListener('fetch', (event) => {
    event.respondWith(
        caches.match(event.request)
            .then((response) => {
                // Return cache hit or fetch from network
                if (response) {
                    return response;
                }
                return fetch(event.request).then(
                    (response) => {
                        // Check if we received a valid response
                        if (!response || response.status !== 200 || response.type !== 'basic') {
                            return response;
                        }

                        // Clone the response
                        const responseToCache = response.clone();

                        caches.open(CACHE_NAME)
                            .then((cache) => {
                                cache.put(event.request, responseToCache);
                            });

                        return response;
                    }
                );
            })
    );
});

// Activate Event - Clean up old caches
self.addEventListener('activate', (event) => {
    const cacheWhitelist = [CACHE_NAME];
    event.waitUntil(
        caches.keys().then((cacheNames) => {
            return Promise.all(
                cacheNames.map((cacheName) => {
                    if (cacheWhitelist.indexOf(cacheName) === -1) {
                        return caches.delete(cacheName);
                    }
                })
            );
        }).then(() => self.clients.claim())
    );
});

// Listen for messages from clients to trigger update
self.addEventListener('message', (event) => {
    if (event.data && event.data.action === 'skipWaiting') {
        self.skipWaiting();
    }
});
