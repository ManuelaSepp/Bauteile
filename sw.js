// Offline-Betrieb: App-Dateien und Bibliotheken zwischenspeichern
const VERSION = "inventur-v10";
const APP = ["./", "index.html", "config.js", "xlsx-mini.js", "manifest.json", "icon-192.png", "icon-512.png"];
const FREMD = ["cdn.jsdelivr.net", "unpkg.com", "www.gstatic.com"];

self.addEventListener("install", e => {
  e.waitUntil(caches.open(VERSION).then(c => c.addAll(APP)).then(() => self.skipWaiting()));
});
self.addEventListener("activate", e => {
  e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== VERSION).map(k => caches.delete(k))))
    .then(() => self.clients.claim()));
});
self.addEventListener("fetch", e => {
  const r = e.request; if (r.method !== "GET") return;
  const u = new URL(r.url);
  const eigen = u.origin === location.origin;
  const lib = FREMD.includes(u.hostname) && /\.js$/.test(u.pathname);
  if (!eigen && !lib) return; // z. B. Datenbank-Anfragen nie zwischenspeichern
  // Erst Netz (damit Updates ankommen), bei Offline aus dem Zwischenspeicher
  e.respondWith(
    fetch(eigen ? new Request(r, { cache: "no-cache" }) : r).then(res => {
      if (res && (res.ok || res.type === "opaque")) { const k = res.clone(); caches.open(VERSION).then(c => c.put(r, k)); }
      return res;
    }).catch(() => caches.match(r, { ignoreSearch: eigen }).then(m => m || (eigen ? caches.match("index.html") : undefined)))
  );
});
