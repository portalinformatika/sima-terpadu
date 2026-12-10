/* SIMA Terpadu — Service Worker
   - Aset aplikasi: cache-first (buka instan, tetap jalan saat sinyal hilang)
   - Pustaka CDN (font, ikon, chart, pdf): stale-while-revalidate
   - Permintaan ke Google Apps Script: SELALU ke jaringan (data tidak pernah basi dari SW;
     cache data ditangani aplikasi via localStorage + SWR) */
const VERSI = 'sima-1.1.0';
const ASET = ['./', './index.html', './css/style.css', './js/app.js', './js/config.js', './manifest.json', './icons/icon-192.png', './icons/icon-512.png'];

self.addEventListener('install', (e) => {
  e.waitUntil(caches.open(VERSI).then((c) => c.addAll(ASET)));
  self.skipWaiting();
});
self.addEventListener('activate', (e) => {
  e.waitUntil(caches.keys().then((ks) => Promise.all(ks.filter((k) => k !== VERSI).map((k) => caches.delete(k)))));
  self.clients.claim();
});
self.addEventListener('fetch', (e) => {
  const url = new URL(e.request.url);
  if (e.request.method !== 'GET' || /script\.google(usercontent)?\.com$/.test(url.hostname)) return; // API: langsung jaringan
  if (url.origin === location.origin) {
    // index, app.js, style.css, config: network-first agar update (git push) cepat sampai; fallback cache saat offline
    if (/\/(index\.html|js\/config\.js|js\/app\.js|css\/style\.css)?$/.test(url.pathname)) {
      e.respondWith(fetch(e.request).then((r) => { const cp = r.clone(); caches.open(VERSI).then((c) => c.put(e.request, cp)); return r; }).catch(() => caches.match(e.request).then((r) => r || caches.match('./index.html'))));
      return;
    }
    e.respondWith(caches.match(e.request).then((r) => r || fetch(e.request)));
    return;
  }
  if (/fonts\.(googleapis|gstatic)\.com|cdn\.jsdelivr\.net/.test(url.hostname)) {
    e.respondWith(caches.open(VERSI + '-cdn').then((c) => c.match(e.request).then((hit) => {
      const net = fetch(e.request).then((r) => { if (r.ok || r.type === 'opaque') c.put(e.request, r.clone()); return r; }).catch(() => hit);
      return hit || net;
    })));
  }
});
