const CACHE_NAME = "gestaoepi-20261209-materiais-2";
const APP_FILES = [
  "./",
  "./index.html",
  "./app.ico",
  "./manifest.json",
  "./icons/icon32.png",
  "./icons/icon192.png",
  "./icons/icon512.png",
  "./icons/apple180.png",
  "./icons/maskable512.png",
  "./vendor/xlsx.full.min.js",
  "./vendor/jspdf.umd.min.js",
  "./vendor/jspdf.plugin.autotable.min.js"
];

self.addEventListener("install", event => {
  event.waitUntil((async () => {
    const cache = await caches.open(CACHE_NAME);
    await cache.addAll(APP_FILES.map(path => new Request(path, { cache: "reload" })));
    await self.skipWaiting();
  })());
});

self.addEventListener("activate", event => {
  event.waitUntil((async () => {
    const keys = await caches.keys();
    await Promise.all(keys.filter(key => key.startsWith("gestaoepi") && key !== CACHE_NAME)
      .map(key => caches.delete(key)));
    await self.clients.claim();
  })());
});

self.addEventListener("fetch", event => {
  if (event.request.method !== "GET") return;
  const url = new URL(event.request.url);
  const scope = self.registration.scope;
  if (!url.href.startsWith(scope)) return;

  if (event.request.mode === "navigate" && ["app-base.html", "index(19).html"].some(path =>
    url.pathname === new URL(path, scope).pathname)) {
    event.respondWith(Response.redirect(new URL("index.html", scope).href, 302));
    return;
  }

  if (event.request.mode === "navigate" && (url.pathname === new URL(scope).pathname ||
      url.pathname === new URL("index.html", scope).pathname)) {
    event.respondWith((async () => {
      const cache = await caches.open(CACHE_NAME);
      try {
        const response = await fetch(event.request);
        if (response.ok) await cache.put("./index.html", response.clone());
        return response;
      } catch (error) {
        const saved = await cache.match("./index.html");
        if (saved) return saved;
        throw error;
      }
    })());
    return;
  }

  if (APP_FILES.some(path => new URL(path, scope).href === url.href)) {
    event.respondWith(caches.open(CACHE_NAME).then(async cache =>
      (await cache.match(event.request)) || fetch(event.request)));
  }
});
