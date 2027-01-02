const CACHE_NAME = "meditation-dheeruji-logo-v2";
const ASSETS = ["./","./index.html","./admin.html","./config.js","./manifest.json","./assets/app_logo.png","./assets/sym_oneday.svg","./assets/sym_home.svg","./assets/sym_threeday.svg","./assets/sym_followup.svg","./assets/sym_twoday.svg","./assets/sym_school.svg"];
self.addEventListener("install", (e) => { e.waitUntil(caches.open(CACHE_NAME).then((c) => c.addAll(ASSETS))); self.skipWaiting(); });
self.addEventListener("activate", (e) => { e.waitUntil(caches.keys().then((ks) => Promise.all(ks.filter((k) => k !== CACHE_NAME).map((k) => caches.delete(k))))); self.clients.claim(); });
self.addEventListener("fetch", (e) => { if (e.request.method !== "GET" || e.request.url.includes("script.google.com") || e.request.url.includes("onesignal.com")) return; e.respondWith(caches.match(e.request).then((c) => c || fetch(e.request).catch(() => caches.match("./index.html")))); });
