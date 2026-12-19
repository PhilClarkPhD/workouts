// Offline support. The app's files are served from the phone's cache, so it opens instantly with
// no signal. This file never refreshes the cache by itself: the page checks for a new version each
// time it comes to the foreground (checkUpdate in index.html), stores it here, and reloads.
// Calls to the Google Sheet are not touched: the app queues those itself.
const CACHE = 'workouts-v2';
const SHELL = ['./', 'manifest.webmanifest', 'icon-192.png', 'icon-512.png', 'apple-touch-icon.png'];

self.addEventListener('install', event => {
  // cache: 'reload' skips the browser's own HTTP cache, which GitHub Pages lets go stale for 10 minutes.
  event.waitUntil(
    caches.open(CACHE)
      .then(cache => cache.addAll(SHELL.map(url => new Request(url, { cache: 'reload' }))))
      .then(() => self.skipWaiting()));
});

self.addEventListener('activate', event => {
  event.waitUntil(
    caches.keys()
      .then(keys => Promise.all(keys.filter(k => k !== CACHE).map(k => caches.delete(k))))
      .then(() => self.clients.claim()));
});

self.addEventListener('fetch', event => {
  const req = event.request;
  // 'no-store' requests are the page's update check: let them go straight to the network.
  if (req.method !== 'GET' || req.cache === 'no-store' || new URL(req.url).origin !== self.location.origin) return;
  event.respondWith(caches.open(CACHE).then(async cache => {
    const cached = await cache.match(req, { ignoreSearch: true });
    if (cached) return cached;
    const res = await fetch(req);
    if (res.ok) cache.put(req, res.clone());
    return res;
  }));
});
