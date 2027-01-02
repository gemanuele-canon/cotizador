// Cotizador Canon: archivos de la app guardados en el teléfono (funciona sin internet).
const VERSION = "cotizador-20270101202822";
const FILES = ["./", "./index.html", "./data.js", "./manifest.webmanifest", "./exceljs.min.js", "./logo.js", "./templates.js", "./proforma-excel.js", "./html2canvas.min.js", "./jspdf.umd.min.js", "./pdf-lib.min.js", "./icon-180.png", "./icon-192.png", "./icon-512.png", "./icon-maskable-512.png"];
self.addEventListener("install", (e) => {
  e.waitUntil(caches.open(VERSION).then((c) => c.addAll(FILES.map((f) => new Request(f, { cache: "reload" })))).then(() => self.skipWaiting()));
});
self.addEventListener("activate", (e) => {
  e.waitUntil(caches.keys().then((keys) => Promise.all(keys.filter((k) => k !== VERSION).map((k) => caches.delete(k))))
    .then(() => self.clients.claim()));
});
self.addEventListener("fetch", (e) => {
  const req = e.request;
  if (req.method !== "GET" || new URL(req.url).origin !== self.location.origin) return; // Google Drive: siempre por internet
  e.respondWith(
    caches.open(VERSION).then((c) =>
      c.match(req, { ignoreSearch: true }).then((hit) => hit || fetch(req).then((res) => {
        if (res && res.ok) c.put(req, res.clone());
        return res;
      }))
    ).catch(() => caches.match("./index.html"))
  );
});
