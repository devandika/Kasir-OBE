const CACHE_NAME = "kasir-obe-v50";
const CORE_ASSETS = [
  "./",
  "./index.html",
  "./dashboard.html",
  "./manifest.json",
  "./icon-192.png",
  "./icon-512.png"
];

self.addEventListener("install", (event) => {
  self.skipWaiting();
  event.waitUntil(
    caches.open(CACHE_NAME).then((cache) => {
      return cache.addAll(CORE_ASSETS).catch(() => { });
    })
  );
});

self.addEventListener("activate", (event) => {
  event.waitUntil(
    caches.keys().then((keys) =>
      Promise.all(keys.map((k) => (k !== CACHE_NAME ? caches.delete(k) : null)))
    ).then(() => self.clients.claim())
  );
});

self.addEventListener("fetch", (event) => {
  if (event.request.method !== "GET") return;
  // Jangan intersep request ke luar domain (Google Apps Script, ntfy.sh, dll)
  if (!event.request.url.startsWith(self.location.origin)) return;
  // Jangan cache file sw.js atau endpoint serverless /api/ agar selalu fresh
  if (event.request.url.includes("sw.js") || event.request.url.includes("/api/")) return;

  event.respondWith(
    fetch(event.request)
      .then((res) => {
        if (res && res.status === 200) {
          const clone = res.clone();
          caches.open(CACHE_NAME).then((cache) => cache.put(event.request, clone)).catch(() => { });
        }
        return res;
      })
      .catch(() => caches.match(event.request))
  );
});