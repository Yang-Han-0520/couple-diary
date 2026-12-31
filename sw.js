// 오프라인에서도 열리도록 파일을 저장해 둔다. 내용을 바꾸면 VERSION 숫자를 올린다.
const VERSION = "v17";
const CACHE = "uri-girok-" + VERSION;
const FILES = ["./", "./index.html", "./manifest.webmanifest", "./icon-192.png", "./icon-512.png", "./icon-maskable-512.png", "./apple-touch-icon.png", "./noti-icon.png", "./noti-badge.png", "./geo/capital.json", "./geo/korea.json"];

self.addEventListener("install", (e) => {
  e.waitUntil(caches.open(CACHE).then((c) => c.addAll(FILES)).then(() => self.skipWaiting()));
});
self.addEventListener("activate", (e) => {
  e.waitUntil(
    caches.keys()
      .then((keys) => Promise.all(keys.filter((k) => k !== CACHE).map((k) => caches.delete(k))))
      .then(() => self.clients.claim())
  );
});
// 인터넷이 되면 최신 파일을 받고, 안 되면 저장해 둔 파일을 쓴다.
self.addEventListener("fetch", (e) => {
  if (e.request.method !== "GET") return;
  if (new URL(e.request.url).origin !== self.location.origin) return; // 저장 서버(구글) 요청은 건드리지 않음
  e.respondWith(
    fetch(e.request)
      .then((res) => {
        const copy = res.clone();
        caches.open(CACHE).then((c) => c.put(e.request, copy));
        return res;
      })
      .catch(() => caches.match(e.request).then((r) => r || caches.match("./index.html")))
  );
});

// 알림: 새로 올리면 구글 서버를 거쳐 여기로 온다. 받으면 반드시 알림을 띄운다 (아이폰 규칙)
self.addEventListener("push", (e) => {
  let d = {};
  try { d = e.data ? e.data.json() : {}; } catch (err) {}
  const jobs = [self.registration.showNotification(d.title || "우리의 여정 💗", {
    body: d.body || "새로운 소식이 업데이트되었어요 💌",
    icon: "noti-icon.png",   // 핑크 편지 (안드로이드. 아이폰은 앱 아이콘이 나옴)
    badge: "noti-badge.png", // 안드로이드 맨 위 줄의 작은 하트
    tag: d.tag || "ug",
    renotify: true,
    data: { url: "./" },
  })];
  // 앱을 보고 있는 중이면(내가 방금 올린 경우 등) 아이콘 표시는 붙이지 않는다
  if (self.navigator && self.navigator.setAppBadge) jobs.push(self.clients.matchAll({ type: "window" }).then((l) => l.some((c) => c.visibilityState === "visible") ? 0 : self.navigator.setAppBadge()).catch(() => {}));
  e.waitUntil(Promise.all(jobs));
});
// 알림 누르면 앱 열기 (이미 열려 있으면 그 창으로)
self.addEventListener("notificationclick", (e) => {
  e.notification.close();
  e.waitUntil(
    self.clients.matchAll({ type: "window", includeUncontrolled: true }).then((list) => {
      for (const c of list) if ("focus" in c) return c.focus();
      return self.clients.openWindow("./");
    })
  );
});
