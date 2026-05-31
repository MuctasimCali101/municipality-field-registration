const CACHE_NAME = "municipality-field-v1";
const STATIC_ASSETS = [
  "./",
  "./index.html",
  "./dashboard.html",
  "./form.html",
  "./digitizer.html",
  "./submissions.html",
  "./admin.html",
  "./print.html",
  "./manifest.json",
  "./assets/css/style.css",
  "./assets/js/app.js",
  "./assets/js/api.js",
  "./assets/js/auth.js",
  "./assets/js/map.js",
  "./assets/img/logo.png"
];

self.addEventListener("install", (event) => {
  event.waitUntil(caches.open(CACHE_NAME).then((cache) => cache.addAll(STATIC_ASSETS)));
  self.skipWaiting();
});

self.addEventListener("activate", (event) => {
  event.waitUntil(
    caches.keys().then((keys) => Promise.all(keys.filter((key) => key !== CACHE_NAME).map((key) => caches.delete(key))))
  );
  self.clients.claim();
});

self.addEventListener("fetch", (event) => {
  const request = event.request;
  if (request.method !== "GET") return;
  event.respondWith(
    caches.match(request).then((cached) => cached || fetch(request).then((response) => {
      const copy = response.clone();
      caches.open(CACHE_NAME).then((cache) => cache.put(request, copy));
      return response;
    }).catch(() => caches.match("./index.html")))
  );
});

self.addEventListener("sync", (event) => {
  if (event.tag === "municipality-sync") {
    event.waitUntil(self.clients.matchAll().then((clients) => clients.forEach((client) => client.postMessage({ type: "SYNC_REQUEST" }))));
  }
});
