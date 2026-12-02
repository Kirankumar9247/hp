"use strict";
// Cache application code only. Workbook data never enters browser storage.
const CACHE_PREFIX = `milk-billing-${self.registration.scope}-`;
const CACHE = `${CACHE_PREFIX}v12`;
const LIBRARY = "https://cdn.jsdelivr.net/npm/xlsx-js-style@1.2.0/dist/xlsx.bundle.js";
const ASSETS = ["./", "./index.html", "./style.css?v=12", "./script.js?v=12", "./manifest.json", "./icon-192.png", "./icon-512.png", LIBRARY];
self.addEventListener("install", event => {
  event.waitUntil(caches.open(CACHE).then(cache => cache.addAll(ASSETS.map(url => new Request(new URL(url, self.location.href), { mode: "cors", cache: "reload" })))).then(() => self.skipWaiting()));
});
self.addEventListener("activate", event => {
  event.waitUntil((async () => {
    const keys = await caches.keys();
    await Promise.all(keys.filter(key => key.startsWith(CACHE_PREFIX) && key !== CACHE).map(key => caches.delete(key)));
    await self.clients.claim();
  })());
});
self.addEventListener("fetch", event => {
  if (event.request.method !== "GET") return;
  const url = new URL(event.request.url);
  if (!url.href.startsWith(self.registration.scope) && url.href !== LIBRARY) return;
  event.respondWith((async () => {
    const cache = await caches.open(CACHE);
    const cached = await cache.match(event.request);
    // Refresh app files online so newly added controls appear after a normal reload.
    if (url.href.startsWith(self.registration.scope) && (event.request.mode === "navigate" || /\.(?:html|css|js|json|png)$/.test(url.pathname))) {
      try {
        const response = await fetch(event.request);
        if (response.ok) await cache.put(event.request, response.clone());
        return response;
      } catch (error) {
        if (cached) return cached;
        if (event.request.mode === "navigate") return cache.match("./index.html");
        throw error;
      }
    }
    if (cached) return cached;
    try { return await fetch(event.request); }
    catch (error) {
      if (event.request.mode === "navigate") return cache.match("./index.html");
      throw error;
    }
  })());
});
