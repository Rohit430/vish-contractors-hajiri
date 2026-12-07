const CACHE_NAME = 'vc-hajiri-v7';
const META_CACHE = 'vc-hajiri-meta-v1';
const APP_SHELL = [
  './',
  './index.html',
  './manifest.webmanifest',
  './icons/logo.png',
  './icons/icon-192.png',
  './icons/icon-512.png',
  './icons/icon-maskable-512.png',
  './icons/apple-touch-icon.png'
];

self.addEventListener('install', (event) => {
  event.waitUntil(
    caches.open(CACHE_NAME)
      .then((cache) => cache.addAll(APP_SHELL))
      .then(() => self.skipWaiting())
  );
});

self.addEventListener('activate', (event) => {
  event.waitUntil(
    caches.keys()
      .then((keys) => Promise.all(keys.filter((k) => k !== CACHE_NAME && k !== META_CACHE).map((k) => caches.delete(k))))
      .then(() => self.clients.claim())
  );
});

self.addEventListener('fetch', (event) => {
  const req = event.request;
  if (req.method !== 'GET') return;

  const url = new URL(req.url);
  if (url.origin !== self.location.origin) return;
  if (url.searchParams.has('_v') || url.searchParams.has('_t')) return;

  // Network-first for HTML navigations so GitHub Pages updates appear immediately online
  if (req.mode === 'navigate' || url.pathname.endsWith('.html') || url.pathname.endsWith('/')) {
    const netReq = req.mode === 'navigate' ? new Request(req.url, { cache: 'no-store' }) : req;
    event.respondWith(
      fetch(netReq)
        .then((res) => {
          if (res && res.ok) {
            const copy1 = res.clone();
            const copy2 = res.clone();
            caches.open(CACHE_NAME).then((cache) => {
              cache.put('./index.html', copy1);
              cache.put('./', copy2);
            });
          }
          return res;
        })
        .catch(() => caches.match(req).then((r) => r || caches.match('./index.html') || caches.match('./')))
    );
    return;
  }

  // Cache-first for static icons & manifest
  event.respondWith(
    caches.match(req).then((cached) => {
      if (cached) return cached;
      return fetch(req).then((res) => {
        if (res && res.ok) {
          const copy = res.clone();
          caches.open(CACHE_NAME).then((cache) => cache.put(req, copy));
        }
        return res;
      });
    })
  );
});

self.addEventListener('push', (event) => {
  let data = {};
  try { data = event.data ? event.data.json() : {}; } catch (e) {
    data = { body: event.data ? event.data.text() : '' };
  }
  const title = data.title || 'Vish Contractors — हाज़िरी कार्ड';
  const options = {
    body: data.body || 'नया अपडेट आया है।',
    icon: './icons/icon-192.png',
    badge: './icons/icon-192.png',
    tag: data.tag || 'vc-hajiri-push',
    renotify: true,
    data: { url: data.url || './' }
  };
  event.waitUntil(self.registration.showNotification(title, options));
});

self.addEventListener('notificationclick', (event) => {
  event.notification.close();
  const targetUrl = (event.notification.data && event.notification.data.url) || './';
  event.waitUntil(
    clients.matchAll({ type: 'window', includeUncontrolled: true }).then((list) => {
      for (const client of list) {
        if (client.url.indexOf('/vish-contractors-hajiri') !== -1 || client.url.indexOf(self.registration.scope) === 0) {
          if ('focus' in client) return client.focus();
        }
      }
      if (clients.openWindow) return clients.openWindow(targetUrl);
    })
  );
});

self.addEventListener('periodicsync', (event) => {
  if (event.tag !== 'vc-daily-hajiri') return;
  event.waitUntil((async () => {
    try {
      const mCache = await caches.open(META_CACHE);
      const mRes = await mCache.match('./_notif_meta.json');
      if (!mRes) return;
      const meta = await mRes.json();
      if (!meta || !meta.syncUrl) return;
      const res = await fetch(meta.syncUrl + (meta.syncUrl.includes('?') ? '&' : '?') + '_t=' + Date.now(), { cache: 'no-store' });
      if (!res.ok) return;
      const data = await res.json();
      const workers = Array.isArray(data && data.workers) ? data.workers : [];
      const ist = new Date(Date.now() + 330 * 60000);
      const todayYmd = ist.toISOString().slice(0, 10);
      const istHour = ist.getUTCHours();

      if (meta.role === 'worker' && meta.workerId) {
        const w = workers.find((x) => x.id === meta.workerId);
        const att = (w && w.attendance) || {};
        const pend = (w && w.pendingAttendance) || {};
        if (w && !att[todayYmd] && !pend[todayYmd] && istHour >= 19 && meta.lastRemYmd !== todayYmd) {
          meta.lastRemYmd = todayYmd;
          await mCache.put('./_notif_meta.json', new Response(JSON.stringify(meta)));
          await self.registration.showNotification(
            meta.lang === 'en' ? "Today's Hajiri Reminder" : 'आज की हाज़िरी बाकी है',
            {
              body: meta.lang === 'en' ? 'Please open your Hajiri Card and mark today.' : 'अपना हाज़िरी कार्ड खोलकर आज की हाज़िरी लगाएं।',
              icon: './icons/icon-192.png',
              badge: './icons/icon-192.png',
              tag: 'vc-daily-rem-' + todayYmd,
              data: { url: './' }
            }
          );
        }
      } else if (meta.role === 'owner') {
        let pendCount = 0;
        workers.forEach((w) => {
          const p = (w && w.pendingAttendance) || {};
          pendCount += Object.keys(p).length;
        });
        if (pendCount > (meta.lastPendingCount || 0)) {
          meta.lastPendingCount = pendCount;
          await mCache.put('./_notif_meta.json', new Response(JSON.stringify(meta)));
          await self.registration.showNotification(
            meta.lang === 'en' ? 'New Hajiri Approval Request' : 'नया हाज़िरी अनुरोध',
            {
              body: meta.lang === 'en' ? `${pendCount} attendance request(s) waiting.` : `${pendCount} हाज़िरी मंज़ूरी के लिए बाकी हैं।`,
              icon: './icons/icon-192.png',
              badge: './icons/icon-192.png',
              tag: 'vc-owner-pending',
              renotify: true,
              data: { url: './' }
            }
          );
        }
      }
    } catch (_) {}
  })());
});
