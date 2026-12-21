const CACHE = "lfg-erp-v6";
const CDN = [
  "https://cdnjs.cloudflare.com/ajax/libs/jspdf/2.5.1/jspdf.umd.min.js",
  "https://cdnjs.cloudflare.com/ajax/libs/jspdf-autotable/3.8.2/jspdf.plugin.autotable.min.js",
  "https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js"
];
self.addEventListener("install", e => {
  e.waitUntil(caches.open(CACHE).then(c =>
    Promise.all(["./","index.html","manifest.webmanifest","icon-192.png","icon-512.png",...CDN]
      .map(u => c.add(u).catch(() => {})))).then(() => self.skipWaiting()));
});
self.addEventListener("activate", e => {
  e.waitUntil(caches.keys().then(k => Promise.all(k.filter(x => x !== CACHE).map(x => caches.delete(x))))
    .then(() => self.clients.claim()));
});
self.addEventListener("fetch", e => {
  const r = e.request, url = new URL(r.url);
  if (r.method !== "GET") return;                       // Google Sheets POSTs pass through
  const ours = url.origin === location.origin || url.hostname === "cdnjs.cloudflare.com";
  if (!ours) return;                                    // Apps Script / Sheets never cached
  if (r.mode === "navigate") {                          // newest app when online, cached when offline
    e.respondWith(fetch(r).then(res => { caches.open(CACHE).then(c => c.put("index.html", res.clone())); return res; })
      .catch(() => caches.match("index.html")));
    return;
  }
  e.respondWith(caches.match(r).then(hit => hit || fetch(r).then(res => {
    caches.open(CACHE).then(c => c.put(r, res.clone())); return res; })));
});
