/* 家計簿：オフラインでも開けるようにするための仕組み（Service Worker）
   ・画面のファイルは「まずネット、だめなら保存してある版」で出す。更新はすぐ反映される
   ・スプレッドシートとの通信（script.google.com）には手を出さない */
var CACHE = 'kakeibo-v24';
var FILES = ['./', './index.html', './jsqr.js', './manifest.json', './icons/icon-192.png', './icons/icon-512.png', './icons/apple-touch-icon.png', './icons/favicon-32.png'];
self.addEventListener('install', function (e) {
  e.waitUntil(caches.open(CACHE).then(function (c) { return c.addAll(FILES.map(function (f) { return new Request(f, { cache: 'reload' }); })); }).then(function () { return self.skipWaiting(); }));
});
self.addEventListener('activate', function (e) {
  e.waitUntil(caches.keys().then(function (ks) {
    return Promise.all(ks.filter(function (k) { return k !== CACHE; }).map(function (k) { return caches.delete(k); }));
  }).then(function () { return self.clients.claim(); }));
});
self.addEventListener('fetch', function (e) {
  var req = e.request, url = new URL(req.url);
  if (req.method !== 'GET' || url.origin !== self.location.origin) return;
  /* 画面は、ブラウザに残った古い版を使わずに毎回確かめる */
  e.respondWith(fetch(req.mode === 'navigate' ? new Request(req.url, { cache: 'no-cache' }) : req).then(function (res) {
    if (res && res.ok) { var copy = res.clone(); caches.open(CACHE).then(function (c) { c.put(req, copy); }); }
    return res;
  }).catch(function () {
    return caches.match(req, { ignoreSearch: true }).then(function (hit) { return hit || (req.mode === 'navigate' ? caches.match('./index.html') : undefined); });
  }));
});
