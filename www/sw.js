// Offline cache. Everything the app needs is local, so after the first visit it opens with no network.
const CACHE = 'study-buddy-v9';
const SHELL = ['./', 'index.html', 'en-words.txt', 'manifest.webmanifest', 'icon.png', 'assets/app.css', 'assets/libs/xlsx.full.min.js'];

self.addEventListener('install', e => {
  e.waitUntil(
    caches.open(CACHE)
      .then(c => Promise.all(SHELL.map(u => c.add(u).catch(() => {}))))
      .then(() => self.skipWaiting())
  );
});

self.addEventListener('activate', e => {
  e.waitUntil(
    caches.keys()
      .then(keys => Promise.all(keys.filter(k => k !== CACHE).map(k => caches.delete(k))))
      .then(() => self.clients.claim())
  );
});

self.addEventListener('fetch', e => {
  const req = e.request;
  if (req.method !== 'GET') return;
  if (new URL(req.url).origin !== location.origin) return; // never touch the Google webhook
  const store = res => { if (res && res.ok) { const copy = res.clone(); caches.open(CACHE).then(c => c.put(req, copy)); } return res; };
  // own files: ask the server first so a new upload shows up right away; the cache is the offline fallback
  e.respondWith(
    fetch(req, { cache: 'reload' }).then(store)
      .catch(() => caches.match(req, { ignoreSearch: true }).then(hit => hit || caches.match('index.html')))
  );
});
