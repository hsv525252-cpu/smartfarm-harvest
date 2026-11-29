/* 스마트팜 수확량 앱 - 설치형 앱 요건용 서비스 워커 (캐시 없이 네트워크만 사용) */
self.addEventListener('install', function (e) { self.skipWaiting(); });
self.addEventListener('activate', function (e) { e.waitUntil(self.clients.claim()); });
self.addEventListener('fetch', function () {});
