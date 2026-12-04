// Service worker: offline app shell + background upload of queued recordings.
importScripts('store.js');
const CACHE = 'sb-v17';
const SHELL = ['./', 'index.html', 'world.html', 'projects.html', 'tasks.html', 'store.js', 'manifest.webmanifest', 'icon-192.png', 'icon-512.png'];

self.addEventListener('install', e => {
  e.waitUntil(caches.open(CACHE).then(c => c.addAll(SHELL)).then(() => self.skipWaiting()));
});
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys()
    .then(keys => Promise.all(keys.filter(k => k !== CACHE).map(k => caches.delete(k))))
    .then(() => self.clients.claim()));
});

// Network first (so updates arrive), cache as offline fallback. Only same-origin GETs.
self.addEventListener('fetch', e => {
  const req = e.request;
  if (req.method !== 'GET' || new URL(req.url).origin !== location.origin) return;
  e.respondWith(
    fetch(req, { cache: 'no-cache' }).then(res => {   // revalidate, so a new version shows up at once
      const copy = res.clone();
      caches.open(CACHE).then(c => c.put(req, copy));
      return res;
    }).catch(() => caches.match(req, { ignoreSearch: true }))
  );
});

// Chrome on Android fires this when the network is back, even if the app is closed.
self.addEventListener('sync', e => {
  if (e.tag === 'upload') e.waitUntil(flushQueue().then(r => { if (r.left) throw new Error('retry'); }));
});
