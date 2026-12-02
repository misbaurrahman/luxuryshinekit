/* Luxury Shine Kit: service worker (fast repeat visits + offline shell) */
const V = 'lsk-v4';
const SHELL = ['./', 'index.html', 'logo.png', 'icon-192.png', 'icon-512.png',
  'banners/b1-800.jpg', 'banners/b2-800.jpg', 'banners/b3-800.jpg', 'banners/b4-800.jpg'];

self.addEventListener('install', e => {
  e.waitUntil(caches.open(V).then(c => Promise.allSettled(SHELL.map(u => c.add(u)))).then(() => self.skipWaiting()));
});

self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== V).map(k => caches.delete(k)))).then(() => self.clients.claim()));
});

self.addEventListener('fetch', e => {
  const req = e.request, url = new URL(req.url);
  if (req.method !== 'GET' || url.origin !== location.origin) return;                 // Apps Script, Google Fonts: browser handles
  if (/admin\.html$/.test(url.pathname)) return;                                      // never cache the admin page
  if (req.mode === 'navigate' && !/(\/|index\.html)$/.test(url.pathname)) return;      // invoice.html etc: always network
  if (req.mode === 'navigate') {                                                      // home page: network first, but never wait more than 3.5 s
    const net = fetch(req).then(r => { if (r.ok) caches.open(V).then(c => c.put('index.html', r.clone())); return r; });
    e.respondWith(Promise.race([net, new Promise((_, rej) => setTimeout(rej, 3500))])
      .catch(() => caches.match('index.html').then(h => h || net)));
    return;
  }
  if (req.destination === 'image') {                                                  // images: cache first (no repeat downloads)
    e.respondWith(caches.match(req).then(hit => hit || fetch(req).then(r => { if (r.ok) caches.open(V).then(c => c.put(req, r.clone())); return r; })));
    return;
  }
  e.respondWith(caches.match(req).then(hit => {                                       // other files: show cached copy, refresh in background
    const net = fetch(req).then(r => { if (r.ok) caches.open(V).then(c => c.put(req, r.clone())); return r; }).catch(() => hit);
    return hit || net;
  }));
});
