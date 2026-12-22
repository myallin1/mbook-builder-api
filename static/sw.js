// Bump this whenever the HTML/JS shell changes.  Otherwise a phone can keep
// running an older Chitti build indefinitely from the service-worker cache.
const CACHE_NAME = "mbook-pwa-v13";
const STATIC_ASSETS = [
    "/",
    "/static/index.html",
    "/static/app.js",
    "/static/scanner.js",
    "/static/manifest.json"
];

self.addEventListener("install", event => {
    event.waitUntil(
        caches.open(CACHE_NAME).then(cache => {
            return cache.addAll(STATIC_ASSETS);
        })
    );
    self.skipWaiting();
});

self.addEventListener("activate", event => {
    event.waitUntil(
        caches.keys().then(keys => {
            return Promise.all(
                keys.filter(k => k !== CACHE_NAME).map(k => caches.delete(k))
            );
        })
    );
    self.clients.claim();
});

self.addEventListener("fetch", event => {
    const url = new URL(event.request.url);
    // For API calls, go to network first
    if (url.pathname.startsWith("/api/")) {
        event.respondWith(
            fetch(event.request).catch(() => {
                return new Response(JSON.stringify({ error: "Offline mode active" }), {
                    headers: { "Content-Type": "application/json" },
                    status: 503
                });
            })
        );
        return;
    }
    // The app shell is cache-first for offline use, but always revalidate the
    // document and JS so an updated build reaches the user after a refresh.
    if (url.pathname === "/" || url.pathname === "/static/index.html" || url.pathname === "/static/app.js" || url.pathname === "/static/scanner.js") {
        event.respondWith(
            fetch(event.request).then(res => {
                if (res.ok) {
                    const resClone = res.clone();
                    caches.open(CACHE_NAME).then(cache => cache.put(event.request, resClone));
                }
                return res;
            }).catch(() => caches.match(event.request))
        );
        return;
    }

    // Other static assets can remain cache-first for offline use.
    event.respondWith(
        caches.match(event.request).then(cached => {
            return cached || fetch(event.request).then(res => {
                if (res.status === 200) {
                    const resClone = res.clone();
                    caches.open(CACHE_NAME).then(cache => cache.put(event.request, resClone));
                }
                return res;
            });
        })
    );
});
