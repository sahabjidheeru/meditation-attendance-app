const CACHE_NAME = "meditation-app-v42";
const STATIC_ASSETS = [
  "./",
  "./index.html",
  "./admin.html",
  "./config.js",
  "./manifest.json",
  "./assets/logo.png",
  "./assets/icon-192.png",
  "./assets/icon-512.png",
  "./assets/lotus_icon.svg",
  "./assets/banner_1.svg",
  "./assets/banner_2.svg",
  "./assets/banner_3.svg",
  "./assets/banner_4.svg",
  "./assets/banner_due.svg",
  "./assets/banner_sitting.svg",
  "./assets/preceptor_1.svg",
  "./assets/preceptor_2.svg",
  "./assets/preceptor_3.svg",
  "./assets/preceptor_4.svg",
  "./assets/abhyasi_1.svg",
  "./assets/abhyasi_2.svg",
  "./assets/abhyasi_3.svg",
  "./assets/abhyasi_4.svg",
  "./assets/place_1.svg",
  "./assets/place_2.svg",
  "./assets/place_3.svg",
  "./assets/place_4.svg"
];

self.addEventListener("install", (e) => {
  e.waitUntil(
    caches.open(CACHE_NAME).then((cache) => cache.addAll(STATIC_ASSETS)).then(() => self.skipWaiting())
  );
});

self.addEventListener("activate", (e) => {
  e.waitUntil(
    caches.keys().then((keys) =>
      Promise.all(keys.filter((k) => k !== CACHE_NAME).map((k) => caches.delete(k)))
    ).then(() => self.clients.claim())
  );
});

self.addEventListener("fetch", (e) => {
  const url = new URL(e.request.url);
  // Point 1 Rule: Audio files kabhi cache / IndexedDB mein save nahi hongi (hamesha online stream)
  if (url.pathname.includes("/audio/") || url.pathname.endsWith(".mp3")) return;
  if (e.request.method !== "GET") return;
  if (url.origin !== location.origin) return;

  e.respondWith(
    caches.match(e.request).then((cached) => {
      const networkFetch = fetch(e.request).then((res) => {
        if (res && res.status === 200) {
          const clone = res.clone();
          caches.open(CACHE_NAME).then((c) => c.put(e.request, clone));
        }
        return res;
      }).catch(() => cached);
      return cached || networkFetch;
    })
  );
});
