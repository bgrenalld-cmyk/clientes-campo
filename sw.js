// Service Worker mínimo: guarda 3 archivos en el celular para que la app abra sin internet.

// CAMBIA este número cada vez que actualices index.html, manifest.json o icono.png.
// Así el celular descarga los archivos nuevos en lugar de usar los viejos.
const VERSION = "v8";
const NOMBRE_CACHE = "clientes-" + VERSION;
const ARCHIVOS = ["./index.html", "./manifest.json", "./icono.png", "./logo.png"];

// 1) Al instalarse: descargar y guardar los archivos.
self.addEventListener("install", function (evento) {
  evento.waitUntil(
    caches.open(NOMBRE_CACHE).then(function (cache) { return cache.addAll(ARCHIVOS); })
  );
  self.skipWaiting(); // activar la versión nueva de inmediato
});

// 2) Al activarse: borrar copias de versiones anteriores.
self.addEventListener("activate", function (evento) {
  evento.waitUntil(
    caches.keys().then(function (nombres) {
      return Promise.all(
        nombres.filter(function (n) { return n !== NOMBRE_CACHE; })
               .map(function (n) { return caches.delete(n); })
      );
    })
  );
  self.clients.claim();
});

// 3) Cada vez que la app pide un archivo: primero buscar en el celular,
//    y si no está, pedirlo a internet.
//    Los envíos a Apps Script (POST) NO se tocan: pasan directo a internet.
self.addEventListener("fetch", function (evento) {
  if (evento.request.method !== "GET") return;

  evento.respondWith(
    caches.match(evento.request, { ignoreSearch: true }).then(function (guardado) {
      if (guardado) return guardado;
      return fetch(evento.request).catch(function () {
        // Sin internet y sin copia: mostrar la pantalla principal.
        return caches.match("./index.html");
      });
    })
  );
});
