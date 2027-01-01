const CACHE_NAME = "meditation-pwa-v43";
const ASSETS = [
  "./",
  "./index.html",
  "./admin.html",
  "./config.js",
  "./manifest.json",
  "./assets/lotus_icon.svg",
  "./assets/banner_1.svg",
  "./assets/banner_2.svg",
  "./assets/banner_3.svg",
  "./assets/banner_4.svg",
  "./assets/due_sitting_art.svg",
  "./assets/center_meditation_art.svg"
];

self.addEventListener("install", (e) => {
  e.waitUntil(caches.open(CACHE_NAME).then((c) => c.addAll(ASSETS)));
  self.skipWaiting();
});

self.addEventListener("activate", (e) => {
  e.waitUntil(
    caches.keys().then((keys) =>
      Promise.all(keys.filter((k) => k !== CACHE_NAME).map((k) => caches.delete(k)))
    )
  );
  self.clients.claim();
});

self.addEventListener("fetch", (e) => {
  if (e.request.method !== "GET") return;
  const url = e.request.url;
  // Never cache Apps Script calls or MP3 audio streams
  if (url.includes("script.google.com") || url.includes("googleusercontent.com") || /\.mp3(\?|$)/i.test(url)) {
    return;
  }
  e.respondWith(
    caches.match(e.request).then((cached) => {
      const net = fetch(e.request).then((resp) => {
        if (resp && resp.status === 200 && resp.type === "basic") {
          const clone = resp.clone();
          caches.open(CACHE_NAME).then((c) => c.put(e.request, clone));
        }
        return resp;
      }).catch(() => cached);
      return cached || net;
    })
  );
});
