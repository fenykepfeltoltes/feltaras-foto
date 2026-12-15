// Offline gyorsítótár. Ha van net, az app fájljai mindig a hálózatról jönnek (így egy új verzió az első
// megnyitáskor él); ha nincs net vagy 3 s alatt nem jön válasz, a telefonon tárolt példány indul.
const CACHE = 'feltaras-foto-v16';
const ASSETS = ['./', './index.html', './theme.js', './app.js', './style.css', './manifest.webmanifest', './icon-192.png', './icon-512.png','./icon.svg','./apple-touch-icon.png'];

self.addEventListener('install', e => {
  // cache: 'reload' – a böngésző saját (HTTP) gyorsítótárát megkerülve tölti le a friss fájlokat
  e.waitUntil(caches.open(CACHE).then(c => c.addAll(ASSETS.map(u => new Request(u, { cache: 'reload' })))));
  self.skipWaiting();
});
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys()
    .then(ks => Promise.all(ks.filter(k => k !== CACHE).map(k => caches.delete(k))))
    .then(() => self.clients.claim()));
});
self.addEventListener('fetch', e => {
  if (e.request.method !== 'GET' || new URL(e.request.url).origin !== location.origin) return;
  e.respondWith((async () => {
    const c = await caches.open(CACHE);
    const net = fetch(e.request, { cache: 'no-cache' }).then(r => { if (r.ok) c.put(e.request, r.clone()); return r; });
    const slow = new Promise(res => setTimeout(res, 3000));
    try {
      const r = await Promise.race([net, slow]);
      if (r) return r;
    } catch (err) { /* nincs net */ }
    const hit = await c.match(e.request, { ignoreSearch: true });
    return hit || net; // lassú hálózat, de nincs tárolt példány: megvárjuk
  })());
});
