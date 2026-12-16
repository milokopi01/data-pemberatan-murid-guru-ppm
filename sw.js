/* Sistem Pengurusan Data PPKI — Service Worker v1.26
   Cache kulit app sahaja. Data Google Sheet TIDAK dicache —
   semua panggilan ke script.google.com sentiasa pergi ke rangkaian. */
const CACHE = "pengurusan-data-ppki-v1-26";
const FAIL_KULIT = ["./", "./index.html", "./manifest.json", "./icon-192.png", "./icon-512.png"];

self.addEventListener("install", event => {
  event.waitUntil(
    caches.open(CACHE)
      .then(cache => cache.addAll(FAIL_KULIT))
      .then(() => self.skipWaiting())
  );
});

self.addEventListener("activate", event => {
  event.waitUntil(
    caches.keys()
      .then(keys => Promise.all(keys.filter(k => k !== CACHE).map(k => caches.delete(k))))
      .then(() => self.clients.claim())
  );
});

self.addEventListener("fetch", event => {
  const url = new URL(event.request.url);
  // Data / API: rangkaian sahaja, jangan cache
  if (event.request.method !== "GET" || url.hostname.endsWith("script.google.com") || url.hostname.endsWith("googleusercontent.com")) {
    return;
  }
  if (url.origin !== self.location.origin) return;
  // Kulit app: rangkaian dahulu (dapat versi terkini), cache sebagai sandaran luar talian
  event.respondWith(
    fetch(event.request)
      .then(res => {
        if (res && res.ok) {
          const salinan = res.clone();
          caches.open(CACHE).then(cache => cache.put(event.request, salinan));
        }
        return res;
      })
      .catch(() => caches.match(event.request).then(hit => hit || caches.match("./index.html")))
  );
});
