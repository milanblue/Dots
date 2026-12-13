// Opens instantly from the copy on this phone, then checks for a newer version in the background.
// When the page changed, the app is told so it can switch over. Data calls to Google are never cached.
const CACHE = 'dots-v19';
const SHELL = ['./', 'index.html', 'manifest.webmanifest', 'icon-192.png', 'icon-512.png', 'icon-180.png'];
self.addEventListener('install', e => { e.waitUntil(caches.open(CACHE).then(c => c.addAll(SHELL))); self.skipWaiting(); });
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== CACHE).map(k => caches.delete(k)))));
  self.clients.claim();
});
const tell = () => self.clients.matchAll({ includeUncontrolled: true }).then(cs => cs.forEach(c => c.postMessage('dots-updated')));
self.addEventListener('fetch', e => {
  const u = new URL(e.request.url);
  if (e.request.method !== 'GET' || u.origin !== location.origin) return;
  const isPage = e.request.mode === 'navigate' || u.pathname.endsWith('/') || u.pathname.endsWith('index.html');
  e.respondWith(caches.open(CACHE).then(async c => {
    const hit = await c.match(e.request, { ignoreSearch: true });
    const old = hit ? hit.clone() : null;
    const net = fetch(e.request, { cache: 'no-cache' }).then(async r => {
      if (r && r.ok) {
        if (old && isPage) {
          const [a, b] = await Promise.all([old.text(), r.clone().text()]);
          if (a !== b) { await c.put(e.request, r.clone()); tell(); return r; }
        }
        await c.put(e.request, r.clone());
      }
      return r;
    });
    if (hit) { e.waitUntil(net.catch(() => {})); return hit; }
    return net.catch(() => c.match('index.html'));
  }));
});
