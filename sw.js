const CACHE_NAME = "notebooks-v4"; // Incremente esse número a cada novo deploy (ex: v6, v7...)
const ASSETS = ["./", "./index.html", "./manifest.json", "./logo.png"];

self.addEventListener("install", (e) => {
  // Força o novo Service Worker a ativar imediatamente sem esperar a aba fechar
  self.skipWaiting();
  e.waitUntil(caches.open(CACHE_NAME).then((c) => c.addAll(ASSETS)));
});

self.addEventListener("activate", (e) => {
  e.waitUntil(
    caches
      .keys()
      .then((keys) => {
        // Apaga todas as versões antigas do cache
        return Promise.all(
          keys.filter((k) => k !== CACHE_NAME).map((k) => caches.delete(k))
        );
      })
      .then(() => {
        // Garante que o novo Service Worker assuma o controle da página imediatamente
        return self.clients.claim();
      })
  );
});

self.addEventListener("fetch", (e) => {
  // Ignora requisições POST ou chamadas para a API do Google Apps Script
  if (e.request.method === "POST" || e.request.url.includes("script.google.com")) return;

  e.respondWith(
    // Estratégia Network First para o index.html: tenta a rede primeiro, se falhar pega do cache
    fetch(e.request)
      .then((response) => {
        if (response && response.status === 200) {
          const responseClone = response.clone();
          caches.open(CACHE_NAME).then((cache) => cache.put(e.request, responseClone));
        }
        return response;
      })
      .catch(() => caches.match(e.request))
  );
});
