/* L'app a déménagé dans la Plateforme technique : ce service worker efface l'ancien cache, se retire
   et recharge les pages ouvertes (qui tombent alors sur la page de déménagement). */
self.addEventListener('install', () => self.skipWaiting());
self.addEventListener('activate', e => {
  e.waitUntil((async () => {
    for (const k of await caches.keys()) await caches.delete(k);
    await self.registration.unregister();
    for (const c of await self.clients.matchAll({ type: 'window' })) { try { c.navigate(c.url); } catch (x) {} }
  })());
});
