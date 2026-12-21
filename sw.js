// Réseau d'abord (les mises à jour arrivent tout de suite), cache si hors connexion
self.addEventListener("fetch", e => {
  if (e.request.method !== "GET") return;
  e.respondWith(caches.open("rangement").then(async cache => {
    try {
      const res = await fetch(e.request, { cache: "no-cache" });
      if (res.ok) cache.put(e.request, res.clone());
      return res;
    } catch { return await cache.match(e.request) || Response.error(); }
  }));
});
