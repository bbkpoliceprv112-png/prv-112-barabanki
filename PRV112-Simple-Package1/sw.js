/* PRV 112 रात्रि चेकिंग (सरल) — service worker (offline shell) */
const CACHE = "prv112-simple-barabanki-v2";
const SHELL = [
  "./",
  "./index.html",
  "./manifest.webmanifest",
  "./up_police_logo.png",
  "./icon-192.png",
  "./icon-512.png",
  "./favicon.png",
  "https://cdnjs.cloudflare.com/ajax/libs/leaflet/1.9.4/leaflet.min.css",
  "https://cdnjs.cloudflare.com/ajax/libs/leaflet/1.9.4/leaflet.min.js",
  "https://cdnjs.cloudflare.com/ajax/libs/tabler-icons/3.55.0/tabler-icons.min.css",
  "https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js"
];
/* backend API व नक्शा टाइलें cache नहीं होंगी */
const NO_CACHE = ["script.google.com", "script.googleusercontent.com", "tile.openstreetmap.org", "basemaps.cartocdn.com", "arcgisonline.com"];

self.addEventListener("install", e => {
  self.skipWaiting();
  e.waitUntil(caches.open(CACHE).then(c => Promise.all(SHELL.map(u => c.add(u).catch(() => null)))));
});

self.addEventListener("activate", e => {
  e.waitUntil(caches.keys().then(keys =>
    Promise.all(keys.filter(k => k !== CACHE).map(k => caches.delete(k)))
  ).then(() => self.clients.claim()));
});

self.addEventListener("fetch", e => {
  const req = e.request;
  if (req.method !== "GET") return;
  if (NO_CACHE.some(h => req.url.indexOf(h) !== -1)) return;   // सीधे नेटवर्क
  const isDoc = req.mode === "navigate" || req.destination === "document";
  if (isDoc) {   // HTML → network-first (नया deploy तुरंत दिखे)
    e.respondWith(
      fetch(req).then(res => {
        const copy = res.clone();
        caches.open(CACHE).then(c => c.put(req, copy)).catch(() => {});
        return res;
      }).catch(() => caches.match(req).then(r => r || caches.match("./index.html")))
    );
    return;
  }
  e.respondWith(   // बाकी assets → cache-first
    caches.match(req).then(cached => cached || fetch(req).then(res => {
      if (res && (res.ok || res.type === "opaque")) {
        const copy = res.clone();
        caches.open(CACHE).then(c => c.put(req, copy)).catch(() => {});
      }
      return res;
    }))
  );
});
