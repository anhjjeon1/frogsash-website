// 머큐리 현장관리앱 설치용 서비스워커. 아무것도 저장(캐시)하지 않습니다.
// 화면은 늘 구글 서버에서 최신으로 받아 옵니다 (옛 화면이 남는 사고 방지).
self.addEventListener('install', function () { self.skipWaiting(); });
self.addEventListener('activate', function (e) { e.waitUntil(self.clients.claim()); });
self.addEventListener('fetch', function () { /* 그대로 인터넷에서 받음 */ });
