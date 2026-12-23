/* 숨결샘 놀이·부모상담 PWA — app-shell service worker
   전략: network-first, 실패(오프라인)할 때만 캐시로 받쳐 줌.
   새 버전을 올리면 install에서 바로 skipWaiting, activate에서 clients.claim. */
const CACHE = 'play-counseling-v1';
const SHELL = [
  './',
  './index.html',
  './manifest.webmanifest',
  './apple-touch-icon.png',
  './icon-192.png',
  './icon-512.png'
];

self.addEventListener('install', function (event) {
  event.waitUntil(
    caches.open(CACHE)
      .then(function (cache) { return cache.addAll(SHELL); })
      .then(function () { return self.skipWaiting(); })
  );
});

self.addEventListener('activate', function (event) {
  event.waitUntil(
    caches.keys()
      .then(function (keys) {
        return Promise.all(
          keys
            .filter(function (k) { return k.indexOf('play-counseling-') === 0 && k !== CACHE; })
            .map(function (k) { return caches.delete(k); })
        );
      })
      .then(function () { return self.clients.claim(); })
  );
});

self.addEventListener('message', function (event) {
  if (event.data && event.data.type === 'SKIP_WAITING') self.skipWaiting();
});

self.addEventListener('fetch', function (event) {
  const req = event.request;
  if (req.method !== 'GET') return;

  const url = new URL(req.url);
  // 외부 웹폰트 CDN 등 다른 출처는 브라우저 캐시에 맡김
  if (url.origin !== self.location.origin) return;
  const SCOPE = self.registration ? self.registration.scope : self.location.href;
  if (url.href.indexOf(SCOPE) !== 0) return;

  event.respondWith(
    fetch(req)
      .then(function (res) {
        if (res && res.ok) {
          const copy = res.clone();
          caches.open(CACHE)
            .then(function (cache) { return cache.put(req, copy); })
            .catch(function () {});
        }
        return res;
      })
      .catch(function () {
        return caches.match(req, { ignoreSearch: true }).then(function (hit) {
          if (hit) return hit;
          if (req.mode === 'navigate') return caches.match('./index.html');
          return Response.error();
        });
      })
  );
});
