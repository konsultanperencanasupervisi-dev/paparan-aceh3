// Service worker: aplikasi tetap terbuka tanpa sinyal; tile peta yang pernah dilihat ikut tersimpan.
const V = 'aceh3-v1';
const SHELL = ['./', 'index.html', 'lapangan.html', 'style.css', 'config.js', 'common.js', 'manifest.webmanifest', 'icon-192.png', 'icon-512.png', 'data/GL.json'];
const CDN = ['https://unpkg.com/leaflet@1.9.4/dist/leaflet.js', 'https://unpkg.com/leaflet@1.9.4/dist/leaflet.css'];
self.addEventListener('install', e => e.waitUntil(caches.open(V).then(async c => {
  await c.addAll(SHELL);
  await Promise.all(CDN.map(u => fetch(u, { mode: 'no-cors' }).then(r => c.put(u, r)).catch(() => {})));
}).then(() => self.skipWaiting())));
self.addEventListener('activate', e => e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== V && k !== 'tiles').map(k => caches.delete(k)))).then(() => self.clients.claim())));
self.addEventListener('fetch', e => {
  const u = new URL(e.request.url);
  if (e.request.method !== 'GET' || u.hostname.endsWith('script.google.com') || u.hostname.endsWith('googleusercontent.com')) return; // API selalu jaringan
  if (u.hostname === 'tile.openstreetmap.org') { // tile: cache-first, simpan maks ~600
    e.respondWith(caches.open('tiles').then(async c => { const hit = await c.match(e.request); if (hit) return hit;
      try { const r = await fetch(e.request); if (r.ok) { c.put(e.request, r.clone()); c.keys().then(k => k.length > 600 && c.delete(k[0])); } return r; } catch (x) { return new Response('', { status: 504 }); } }));
    return;
  }
  // aplikasi & data: jaringan dulu (agar selalu terbaru), cadangan cache saat offline
  e.respondWith(fetch(e.request).then(r => { if (r.ok || r.type === 'opaque') { const cl = r.clone(); caches.open(V).then(c => c.put(e.request, cl)); } return r; })
    .catch(() => caches.match(e.request, { ignoreSearch: true })));
});
