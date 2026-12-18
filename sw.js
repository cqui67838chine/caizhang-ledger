/* 财帐明细录 · Service Worker（离线缓存 v2）
   网络优先：app.js / style.css / version.json 等会变的小文件，在线时总是取最新（离线才用缓存）。
   缓存优先：xlsx 库与图标等不会变的大文件。
   跨域请求（远程更新等）直接放行。 */
var CACHE = 'caizhang-ledger-v2';
var ASSETS = [
  './',
  './index.html',
  './style.css',
  './app.js',
  './xlsx.full.min.js',
  './manifest.webmanifest',
  './icon-192.png',
  './icon-512.png',
  './apple-touch-icon.png'
];

self.addEventListener('install', function (e) {
  e.waitUntil(
    caches.open(CACHE).then(function (c) { return c.addAll(ASSETS); })
      .then(function () { return self.skipWaiting(); })
  );
});

self.addEventListener('activate', function (e) {
  e.waitUntil(
    caches.keys().then(function (keys) {
      return Promise.all(keys.filter(function (k) { return k !== CACHE; })
        .map(function (k) { return caches.delete(k); }));
    }).then(function () { return self.clients.claim(); })
  );
});

function cacheFirst(req) {
  return caches.match(req).then(function (hit) {
    return hit || fetch(req).then(function (res) {
      var clone = res.clone();
      caches.open(CACHE).then(function (c) { c.put(req, clone); });
      return res;
    });
  });
}

function networkFirst(req) {
  return fetch(req).then(function (res) {
    var clone = res.clone();
    caches.open(CACHE).then(function (c) { c.put(req, clone); });
    return res;
  }).catch(function () {
    return caches.match(req);
  });
}

self.addEventListener('fetch', function (e) {
  if (e.request.method !== 'GET') return;
  var url = new URL(e.request.url);
  if (url.origin !== self.location.origin) return; // 跨域（远程更新等）不拦截
  var path = url.pathname;
  var big = /\.(png|jpg|jpeg|webp|ico)$/.test(path) || path.indexOf('xlsx.full.min.js') !== -1;
  e.respondWith(big ? cacheFirst(e.request) : networkFirst(e.request));
});
