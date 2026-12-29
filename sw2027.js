/* First Plast 2027 - service worker
   Registered from 2027.html with scope ./2027.html
   Offline fallback is 2027.html only. Never index.html (the 2026 app).
   Also shows Web Push notifications sent through FCM (data-only messages).
   No Firebase code lives here on purpose: a broken CDN must never stop a notification. */
const CACHE = 'fp-2027-v2';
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

/* ---------- push ---------- */
self.addEventListener('push', e => {
  let d = {};
  try { if (e.data) d = e.data.json(); } catch (err) {
    try { d = { data: { body: e.data ? e.data.text() : '' } }; } catch (e2) { d = {}; }
  }
  if (!d || typeof d !== 'object') d = {};
  const data = (d.data && typeof d.data === 'object') ? d.data : {};
  const notif = (d.notification && typeof d.notification === 'object') ? d.notification : {};
  const title = data.title || notif.title || 'فرست بلاست 2027';
  const body = data.body || notif.body || 'عندك تحديث في البرنامج';
  const url = data.url || (d.fcmOptions && d.fcmOptions.link) || './2027.html';
  e.waitUntil(
    self.registration.showNotification(title, {
      body: String(body),
      icon: './icon-192.png',
      badge: './icon-192.png',
      dir: 'rtl',
      lang: 'ar',
      tag: data.tag || 'fp2027',
      renotify: true,
      data: { url: url }
    }).catch(() => {})
  );
});

self.addEventListener('notificationclick', e => {
  e.notification.close();
  const url = (e.notification.data && e.notification.data.url) || './2027.html';
  e.waitUntil((async () => {
    try {
      const cs = await self.clients.matchAll({ type: 'window', includeUncontrolled: true });
      for (const c of cs) {
        if (c.url.indexOf('2027.html') >= 0) { try { await c.focus(); return; } catch (x) {} }
      }
      return self.clients.openWindow(url);
    } catch (x) { return self.clients.openWindow(url); }
  })());
});
