const CACHE_NAME = "ministry-card-v3";
const ASSETS = [
  "./",
  "index.html",
  "styles.css",
  "config.js",
  "app.utils.js",
  "app.data.js",
  "app.cards.js",
  "app.js",
  "app.admin.js",
  "app.service.js",
  "app.auth.js",
  "app.ui.js",
  "app.events.js",
  "manifest.json",
  "icons/visit-house-192.svg",
  "icons/visit-house-512.svg"
];

self.addEventListener("install", (event) => {
  event.waitUntil(
    caches.open(CACHE_NAME).then((cache) => cache.addAll(ASSETS))
  );
  self.skipWaiting();
});

self.addEventListener("activate", (event) => {
  event.waitUntil(
    caches.keys().then((keys) =>
      Promise.all(
        keys
          .filter((key) => key !== CACHE_NAME)
          .map((key) => caches.delete(key))
      )
    ).then(() => self.clients.claim())
  );
});

self.addEventListener("fetch", (event) => {
  const request = event.request;
  if (request.method !== "GET") {
    return;
  }
  event.respondWith(
    fetch(request)
      .then((response) => {
        const copy = response.clone();
        caches.open(CACHE_NAME).then((cache) => {
          cache.put(request, copy);
        });
        return response;
      })
      .catch(() => caches.match(request))
  );
});
