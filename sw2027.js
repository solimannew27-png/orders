/* First Plast 2027 - service worker
   Registered from 2027.html with scope ./2027.html
   Offline fallback is 2027.html only. Never index.html (the 2026 app). */
const CACHE = 'fp-2027-v1';
const SHELL = ['./2027.html'];

self.addEventListener('install', e => {
  e.waitUntil(
    caches.open(CACHE)
      .then(c => c.addAll(SHELL).catch(() => {}))
      .then(() => self.skipWaiting())
  );
});

self.addEventListener('activate', e => {
  e.waitUntil(
    caches.keys()
      .then(ks => Promise.all(ks.filter(k => k !== CACHE).map(k => caches.delete(k))))
      .then(() => self.clients.claim())
  );
});

self.addEventListener('fetch', e => {
  const r = e.request;
  if (r.method !== 'GET') return;
  let u;
  try { u = new URL(r.url); } catch (_) { return; }
  if (u.origin !== self.location.origin) return;

  e.respondWith(
    fetch(r)
      .then(res => {
        if (res && res.ok && res.type === 'basic') {
          const copy = res.clone();
          caches.open(CACHE).then(c => c.put(r, copy)).catch(() => {});
        }
        return res;
      })
      .catch(() =>
        caches.match(r, { ignoreSearch: true }).then(hit =>
          hit || (r.mode === 'navigate' ? caches.match('./2027.html', { ignoreSearch: true }) : null)
        ).then(x => x || Response.error())
      )
  );
});
