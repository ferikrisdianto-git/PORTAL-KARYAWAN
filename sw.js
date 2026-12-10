// Naikkan angka pada variabel V (misal 'portal-v2') setiap kali index.html berubah
// agar HP karyawan otomatis memuat versi terbaru.
const V = 'portal-v1';

const ASSETS = [
  './',
  './index.html',
  './manifest.json',
  './icon-192.png',
  './icon-512.png'
];

self.addEventListener('install', function (event) {
  event.waitUntil(
    caches.open(V).then(function (cache) {
      // 'reload' melewati cache HTTP GitHub Pages agar file baru yang diambil.
      // Satu file gagal (misalnya ikon belum diunggah) tidak membatalkan seluruh cache.
      return Promise.all(ASSETS.map(function (a) {
        return cache.add(new Request(a, { cache: 'reload' })).catch(function () {});
      }));
    })
  );
  self.skipWaiting();
});

self.addEventListener('activate', function (event) {
  event.waitUntil(
    caches.keys().then(function (keys) {
      return Promise.all(
        keys.filter(function (k) { return k !== V; })
          .map(function (k) { return caches.delete(k); })
      );
    })
  );
  self.clients.claim();
});

self.addEventListener('fetch', function (event) {
  const req = event.request;
  const url = req.url || '';

  // Jangan pernah cache panggilan ke Google Apps Script, request non-GET, atau skema non-http(s)
  if (
    req.method !== 'GET' ||
    url.indexOf('http') !== 0 ||
    url.indexOf('script.google.com') !== -1 ||
    url.indexOf('script.googleusercontent.com') !== -1
  ) {
    return;
  }

  // Strategi cache-first untuk file aplikasi sendiri
  event.respondWith(
    caches.match(req, { ignoreSearch: true }).then(function (cached) {
      if (cached) return cached;
      return fetch(req).then(function (res) {
        if (res && res.status === 200 && url.indexOf(self.location.origin) === 0) {
          const clone = res.clone();
          caches.open(V).then(function (cache) {
            cache.put(req, clone);
          });
        }
        return res;
      }).catch(function () {
        // Offline dan tidak ada di cache: untuk navigasi, tampilkan halaman utama
        if (req.mode === 'navigate') {
          return caches.match('./index.html', { ignoreSearch: true }).then(function (r) {
            return r || caches.match('./');
          });
        }
        return Response.error();
      });
    })
  );
});
