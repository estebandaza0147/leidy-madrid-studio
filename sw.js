/* Leidy Madrid Studio — Service Worker
   Estrategia: "red primero" para la app (siempre trae la última versión
   cuando hay internet) y "caché de respaldo" para funcionar sin internet.
   Así las actualizaciones llegan solas al recargar/instalar. */
const CACHE = "lms-cache";
const CORE = ["./", "index.html", "manifest.json", "icon-192.png", "icon-512.png"];

self.addEventListener("install", e => {
  self.skipWaiting();
  e.waitUntil(caches.open(CACHE).then(c => c.addAll(CORE).catch(() => {})));
});

self.addEventListener("activate", e => {
  e.waitUntil(
    caches.keys().then(keys => Promise.all(keys.filter(k => k !== CACHE).map(k => caches.delete(k))))
      .then(() => self.clients.claim())
  );
});

self.addEventListener("fetch", e => {
  const req = e.request;
  if (req.method !== "GET") return;
  const url = new URL(req.url);
  // Solo gestionamos nuestro propio sitio
  if (url.origin !== self.location.origin) return;

  // Red primero (para recibir actualizaciones), caché de respaldo si no hay internet
  e.respondWith(
    fetch(req)
      .then(res => {
        const copy = res.clone();
        caches.open(CACHE).then(c => c.put(req, copy)).catch(() => {});
        return res;
      })
      .catch(() => caches.match(req).then(r => r || caches.match("index.html")))
  );
});
