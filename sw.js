/* أداة الجرد — Service Worker: بيحفظ ملفات الأداة على الموبايل علشان تشتغل من غير نت.
 * لما تعدّل أي ملف في الأداة، غيّر رقم VERSION علشان الموبايلات تاخد النسخة الجديدة. */
var VERSION = 'wt-2.1.0';
var FILES = [
  './', 'index.html', 'manifest.webmanifest', 'css/app.css',
  'js/config.js', 'js/core.js', 'js/xlsx.js', 'js/db.js', 'js/sync.js', 'js/camera.js', 'js/app.js',
  'icons/icon-192.png', 'icons/icon-512.png', 'icons/icon-maskable-512.png', 'icons/apple-touch-icon.png'
];
self.addEventListener('install', function (e) {
  e.waitUntil(caches.open(VERSION).then(function (c) { return c.addAll(FILES.map(function (f) { return new Request(f, { cache: 'reload' }); })); }));
});
self.addEventListener('activate', function (e) {
  e.waitUntil(caches.keys().then(function (keys) {
    return Promise.all(keys.filter(function (k) { return k !== VERSION; }).map(function (k) { return caches.delete(k); }));
  }).then(function () { return self.clients.claim(); }));
});
self.addEventListener('message', function (e) { if (e.data === 'skipWaiting') self.skipWaiting(); });
self.addEventListener('fetch', function (e) {
  var req = e.request;
  if (req.method !== 'GET' || new URL(req.url).origin !== self.location.origin) return;
  // ملف الإعداد (رابط السيستم): من النت الأول علشان أي تعديل يوصل على طول، ومن الكاش لو مفيش نت.
  if (/\/js\/config\.js$/.test(new URL(req.url).pathname)) {
    e.respondWith(fetch(req, { cache: 'no-store' }).then(function (r) {
      if (r.ok) { var c = r.clone(); caches.open(VERSION).then(function (ca) { ca.put(req, c); }); }
      return r;
    }).catch(function () { return caches.match(req, { ignoreSearch: true }); }));
    return;
  }
  e.respondWith(caches.match(req, { ignoreSearch: true }).then(function (hit) {
    if (hit) return hit;
    return fetch(req).catch(function () {
      if (req.mode === 'navigate') return caches.match('index.html');
      return Response.error();
    });
  }));
});
