/* sw.js — Service Worker khusus aset statis (API GAS tidak pernah di-cache SW) */
var CACHE_NAME = 'pantau-bpn-sulsel-v2.1.1';
var ASSETS = [
  './',
  './index.html',
  './css/style.css',
  './css/modern-mode.css',
  './js/config.js',
  './js/api.js',
  './js/data-base.js',
  './js/adk-base.js',
  './js/app.js',
  './js/adk-ui.js',
  './js/paparan.js',
  './js/paparan-v2.js',
  './js/modern-mode.js'
];

self.addEventListener('install', function (e) {
  self.skipWaiting();
  e.waitUntil(
    caches.open(CACHE_NAME).then(function (c) {
      return c.addAll(ASSETS).catch(function () {});
    })
  );
});

self.addEventListener('activate', function (e) {
  e.waitUntil(
    caches.keys().then(function (keys) {
      return Promise.all(
        keys.filter(function (k) { return k !== CACHE_NAME; }).map(function (k) { return caches.delete(k); })
      );
    }).then(function () { return self.clients.claim(); })
  );
});

self.addEventListener('fetch', function (e) {
  var req = e.request;
  if (req.method !== 'GET') return;
  var url = req.url || '';
  // Jangan pernah cache panggilan ke Google Apps Script
  if (url.indexOf('script.google.com') !== -1 || url.indexOf('script.googleusercontent.com') !== -1) return;

  if (req.mode === 'navigate') {
    e.respondWith(
      fetch(req).catch(function () { return caches.match('./index.html'); })
    );
    return;
  }

  e.respondWith(
    caches.match(req).then(function (cached) {
      var net = fetch(req).then(function (res) {
        if (res && res.status === 200 && res.type === 'basic') {
          var clone = res.clone();
          caches.open(CACHE_NAME).then(function (c) { c.put(req, clone); });
        }
        return res;
      }).catch(function () { return cached; });
      return cached || net;
    })
  );
});
