// Vialtum Pince – service worker: az oldal telefonra telepíthető (app), és
// térerő nélkül is megnyílik a legutóbb látott programmal.
// Az oldalt mindig a hálózatról próbálja először (így minden frissítés azonnal
// látszik), és csak ha nincs net, akkor adja a tárolt példányt.
const CACHE = 'vialtum-v1';
const CORE = ['/', '/manifest.webmanifest', '/favicon.svg', '/icon-192.png', '/icon-512.png', '/apple-touch-icon.png'];

self.addEventListener('install', (e) => {
  e.waitUntil(caches.open(CACHE).then(c => c.addAll(CORE)).then(() => self.skipWaiting()));
});
self.addEventListener('activate', (e) => {
  e.waitUntil(caches.keys().then(keys => Promise.all(keys.filter(k => k !== CACHE).map(k => caches.delete(k)))).then(() => self.clients.claim()));
});
self.addEventListener('fetch', (e) => {
  const req = e.request;
  if(req.method !== 'GET') return;
  const url = new URL(req.url);
  if(url.origin !== self.location.origin) return; // Google API, betűtípusok, képek: nem nyúlunk hozzájuk
  if(url.pathname === '/naptar.ics') return;
  if(req.mode === 'navigate'){
    e.respondWith(fetch(req).then(res => {
      if(res.ok && url.pathname === '/'){ const copy = res.clone(); caches.open(CACHE).then(c => c.put('/', copy)); }
      return res;
    }).catch(() => caches.match('/')));
    return;
  }
  e.respondWith(caches.match(req).then(hit => hit || fetch(req).then(res => {
    if(res.ok && CORE.includes(url.pathname)){ const copy = res.clone(); caches.open(CACHE).then(c => c.put(req, copy)); }
    return res;
  })));
});
