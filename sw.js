/* 똑딜 서비스 워커
   홈 화면에 추가(설치) 조건만 채우고, 내용은 항상 네트워크에서 새로 받아옵니다. */
self.addEventListener("install", function () {
  self.skipWaiting();
});

self.addEventListener("activate", function (event) {
  event.waitUntil(self.clients.claim());
});

self.addEventListener("fetch", function (event) {
  if (event.request.method !== "GET") return;
  event.respondWith(fetch(event.request));
});
