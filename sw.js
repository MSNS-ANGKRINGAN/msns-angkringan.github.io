// Service worker: tampilan & gambar disimpan di HP agar aplikasi terbuka instan.
// Data (menu, stok, transaksi) tetap selalu diambil dari Google Sheets.
const CACHE = 'msns-v5';
const SHELL = ['./', './index.html', './pesan.html', './download.html', './config.js', './manifest.json',
  './logo.png', './icon-192.png', './favicon.png', './qr-pesan.png', './qris.jpg',
  './fonts/poppins-latin-400-normal.woff2', './fonts/poppins-latin-500-normal.woff2', './fonts/poppins-latin-600-normal.woff2',
  './fonts/poppins-latin-700-normal.woff2', './fonts/poppins-latin-800-normal.woff2'];

self.addEventListener('install', e => {
  e.waitUntil(caches.open(CACHE).then(c => c.addAll(SHELL)).then(() => self.skipWaiting()));
});
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== CACHE).map(k => caches.delete(k)))).then(() => self.clients.claim()));
});
self.addEventListener('fetch', e => {
  const url = new URL(e.request.url);
  if (e.request.method !== 'GET' || url.origin !== location.origin) return; // Google API tidak disentuh
  if (url.pathname.includes('/img/') || url.pathname.includes('/fonts/')) {
    // gambar menu: pakai simpanan dulu (cepat), ambil dari internet bila belum ada
    e.respondWith(caches.match(e.request).then(r => r || fetch(e.request).then(res => {
      const cp = res.clone(); caches.open(CACHE).then(c => c.put(e.request, cp)); return res;
    })));
    return;
  }
  // halaman & script: ambil versi terbaru, kalau offline pakai simpanan
  e.respondWith(fetch(e.request).then(res => {
    const cp = res.clone(); caches.open(CACHE).then(c => c.put(e.request, cp)); return res;
  }).catch(() => caches.match(e.request, { ignoreSearch: true }).then(r => r || caches.match('./'))));
});
