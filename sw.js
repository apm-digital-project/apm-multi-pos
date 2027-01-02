/* sw.js — Aset aplikasi dibuka dari perangkat supaya cepat. Data toko tidak pernah disimpan di sini. */
const VERSI = 'apm-pos-a09a58e5', ASET = ["app.html","manifest.json","css/gaya.css","font/jakarta.woff2","img/logo-192.png","img/logo-512.png","js/config.js","js/tema.js","js/ikon.js","js/qrcode.js","js/inti.js","js/grafik.js","js/struk.js","js/hal-akun.js","js/hal-jual.js","js/hal-stok.js","js/hal-bengkel.js","js/hal-lain.js","js/hal-panel.js","js/hal-profil.js","js/mulai.js"];
self.addEventListener('install', e => { e.waitUntil(caches.open(VERSI).then(c => Promise.all(ASET.map(async a => { const r = await fetch(a, { cache: 'reload' }); if (!r.ok) throw new Error(a); await c.put(a, r.redirected ? new Response(await r.blob(), { headers: r.headers }) : r); }))).then(() => self.skipWaiting())); });
self.addEventListener('activate', e => { e.waitUntil(caches.keys().then(k => Promise.all(k.filter(x => x.startsWith('apm-pos-') && x !== VERSI).map(x => caches.delete(x)))).then(() => self.clients.claim())); });
self.addEventListener('notificationclick', e => {
  e.notification.close(); const url = (e.notification.data || {}).url || 'app.html';
  e.waitUntil(self.clients.matchAll({ type: 'window', includeUncontrolled: true }).then(w => { const a = w.find(x => /\/app(\.html)?/.test(new URL(x.url).pathname)); if (!a) return self.clients.openWindow(url); a.postMessage({ buka: new URL(url, self.location.origin).hash }); return a.focus(); }));
});
self.addEventListener('fetch', e => {
  const u = new URL(e.request.url); if (e.request.method !== 'GET' || u.origin !== location.origin) return;               // permintaan ke Apps Script tidak disentuh
  if (e.request.mode === 'navigate') { if (!/\/app(\.html)?$/.test(u.pathname)) return; e.respondWith(Promise.race([fetch(e.request), new Promise((_, n) => setTimeout(n, 3500))]).catch(() => caches.match('app.html').then(r => r || fetch(e.request)))); return; }
  if (/js\/config\.js$/.test(u.pathname)) { e.respondWith(fetch(e.request).then(r => { const s = r.clone(); caches.open(VERSI).then(c => c.put(e.request, s)); return r; }).catch(() => caches.match(e.request))); return; }
  e.respondWith(caches.match(e.request, { ignoreSearch: true }).then(r => r || fetch(e.request)));
});
