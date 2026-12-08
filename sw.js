// 앱 화면을 폰에 저장해 두고, 새 버전이 있으면 받아 옵니다. 데이터(구글 시트)는 저장하지 않습니다.
const C = "school-app-v7";
const FILES = ["./", "index.html", "config.js", "manifest.webmanifest", "app-icon-192.png", "app-icon-512.png", "app-icon-180.png", "app-icon-maskable.png"];
self.addEventListener("install", e => { e.waitUntil(caches.open(C).then(c => c.addAll(FILES))); self.skipWaiting(); });
self.addEventListener("activate", e => { e.waitUntil(caches.keys().then(k => Promise.all(k.filter(x => x !== C).map(x => caches.delete(x))))); self.clients.claim(); });
self.addEventListener("fetch", e => {
  const u = new URL(e.request.url);
  if (e.request.method !== "GET" || u.origin !== location.origin) return;
  e.respondWith(fetch(u.href, { cache: "no-cache" }).then(r => { const copy = r.clone(); caches.open(C).then(c => c.put(e.request, copy)); return r; })
    .catch(() => caches.match(e.request, { ignoreSearch: true }).then(r => r || caches.match("index.html"))));
});
