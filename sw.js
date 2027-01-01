// 앱 화면 파일을 아이폰에 저장해 두어 인터넷이 없어도 열리게 함.
// 항상 새 버전을 먼저 시도하고, 실패하면 저장본을 사용.
var CACHE = 'ph-app-v6';
var FILES = ['./', 'index.html', 'config.js', 'onedrive.js', 'jszip.min.js', 'write-xlsx.js', 'write-core.js', 'write.js', 'manifest.json', 'icon-180.png', 'icon-192.png'];
self.addEventListener('install', function (e) {
  e.waitUntil(caches.open(CACHE).then(function (c) { return c.addAll(FILES); }));
  self.skipWaiting();
});
self.addEventListener('activate', function (e) { e.waitUntil(self.clients.claim()); });
self.addEventListener('fetch', function (e) {
  var u = new URL(e.request.url);
  if (u.origin !== location.origin || e.request.method !== 'GET') return;   // 원드라이브·로그인 요청은 건드리지 않음
  e.respondWith(
    fetch(e.request.url, { cache: 'no-cache' }).then(function (r) {   // 항상 GitHub에 새 버전이 있는지 확인
      var copy = r.clone();
      caches.open(CACHE).then(function (c) { c.put(u.origin + u.pathname, copy); });   // ?t= 같은 꼬리표는 빼고 저장
      return r;
    }).catch(function () { return caches.match(e.request, { ignoreSearch: true }); })
  );
});
