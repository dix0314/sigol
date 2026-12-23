// 딕스Dix — 서비스 워커 (예약 앱 sw.js 와 같은 방식)
//  · 앱 파일(index.html · 아이콘 · manifest · 세방고딕 2.0): 저장본을 바로 보여 주고, 뒤에서 새 버전을 받아 둠 (다음 실행부터 반영)
//  · 글꼴(구글 글꼴 · jsdelivr): 한 번 받으면 저장해 두고 씀
//  · 서버(script.google.com) 요청 · 소식 사진(news 폴더)은 저장하지 않음 (사진은 앱이 직접 관리)
//  · ★ 앱을 고칠 때마다 아래 CACHE 숫자를 하나 올려 주세요 (v1 → v2 …)
//      → 쓰는 사람 폰이 새 버전을 통째로 다시 받고, 업데이트 창이 뜸 (공지를 적는 중이면 다 끝난 뒤에)
//  · v66: 잘 안 바뀌는 그림 · 글꼴 · 아이콘은 따로 보관(STATIC) → 앱을 고칠 때마다 23개를 전부 다시 받지 않음
//          (이미 있는 건 그대로 두고, 화면에서 쓸 때 뒤에서 새 파일인지 확인해 바꿔 둠 · 하나가 실패해도 업데이트는 됨)
//  · 첫 화면 주소("./")는 따로 받지 않음: 페이지를 열 때는 늘 index.html 저장본을 씀 (같은 파일을 두 번 받지 않게)
//  · v144: 그림 · 글꼴(STATIC)은 쓸 때마다 확인하지 않고 하루에 한 번만 뒤에서 확인 (같은 이름으로 바꾼 그림은 늦어도 하루 뒤 반영)
var CACHE = "notice-app-v228", STATIC = "notice-static-v1", FONTS = "notice-fonts-v2";
var STATIC_RECHECK = 24 * 60 * 60 * 1000;                                // 그림 · 글꼴: 이만큼 지났을 때만 새 파일인지 물어봄
var APP_FILES = ["./index.html", "./manifest.json"];                    // 앱 코드: 버전마다 꼭 새로 받음
var STATIC_FILES = ["./icon-192.png", "./icon-512.png",                 // 그림 · 글꼴: 없을 때만 받음 (같은 이름으로 바꾼 그림은 쓸 때 뒤에서 새로 받아 둠)
  "./icon-maskable-512.png", "./apple-touch-icon.png", "./favicon.png",
  "./SebangGothic2-Regular.woff2", "./SebangGothic2-Bold.woff2",
  "./img/logo.svg", "./img/symbol.svg", "./img/symbol0.svg", "./img/symbol1.svg", "./img/symbol2.svg", "./img/symbol3.svg", "./img/symbol4.svg", "./img/symbol5.svg", "./img/symbol6.svg", "./img/symbol7.svg", "./img/symbol8.svg", "./img/symbol9.svg", "./img/fall.svg", "./img/meh.webp", "./img/face.webp"];
var FONT_HOSTS = ["fonts.googleapis.com", "fonts.gstatic.com", "cdn.jsdelivr.net"];

function fresh(f) {                                                     // ?sw=버전 · cache: "reload" → 브라우저 · GitHub 중간 저장소의 옛 파일 말고 새 파일
  return fetch(new Request(f + "?sw=" + CACHE, { cache: "reload" })).then(function (res) {
    if (!res.ok) throw new Error(f + " " + res.status);
    return res;
  });
}
function stamp(res) {                                                   // 그림 · 글꼴 저장본에 '받은 때'를 적어 둠 (하루에 한 번만 다시 확인하려고)
  var h = new Headers(res.headers); h.set("x-sw-at", String(Date.now()));
  return res.blob().then(function (b) { return new Response(b, { status: res.status, statusText: res.statusText, headers: h }); });
}
self.addEventListener("install", function (e) {
  e.waitUntil(Promise.all([
    caches.open(CACHE).then(function (c) {                              // 앱 코드: 하나라도 실패하면 이번 업데이트는 다음에 다시
      return Promise.all(APP_FILES.map(function (f) { return fresh(f).then(function (res) { return c.put(f, res); }); }));
    }),
    caches.open(STATIC).then(function (c) {                             // 그림 · 글꼴: 이미 있으면 그대로 · 예전 보관함에 있으면 옮겨 옴 · 실패해도 괜찮음
      return Promise.all(STATIC_FILES.map(function (f) {
        return c.match(f).then(function (hit) {
          if (hit) return;
          return caches.match(f, { ignoreSearch: true }).then(function (old) {
            return old ? c.put(f, old) : fresh(f).then(stamp).then(function (res) { return c.put(f, res); });
          });
        }).catch(function () {});
      }));
    })
  ]).then(function () { return self.skipWaiting(); }));
});
self.addEventListener("activate", function (e) {
  e.waitUntil(caches.keys().then(function (keys) {
    return Promise.all(keys.filter(function (k) { return k !== CACHE && k !== STATIC && k !== FONTS; }).map(function (k) { return caches.delete(k); }));
  }).then(function () { return self.clients.claim(); }));
});

self.addEventListener("fetch", function (e) {
  var req = e.request, url = new URL(req.url);
  if (req.method !== "GET") return;                                     // 서버 부르기(POST)는 그대로
  if (FONT_HOSTS.indexOf(url.hostname) >= 0) {                          // 글꼴: 저장본 먼저
    e.respondWith(caches.open(FONTS).then(function (c) {
      return c.match(req).then(function (hit) {
        // 정상 응답(res.ok)만 저장: 속이 안 보이는 응답(opaque)은 브라우저가 한 개에 수 MB씩 자리를 잡아서 저장 안 함
        return hit || fetch(req).then(function (res) { if (res.ok) c.put(req, res.clone()); return res; })
          .catch(function () { return Response.error(); });               // 오프라인 + 저장본 없음: 조용히 실패 (에러가 쌓이지 않게)
      });
    }));
    return;
  }
  if (url.origin !== self.location.origin) return;                      // 구글 서버 등은 건드리지 않음
  if (url.searchParams.has("vc")) return;                               // 앱의 새 버전 확인: 저장본 말고 서버로 바로
  if (url.pathname.indexOf("/news/") >= 0) return;                      // 소식 사진(news 폴더): 앱이 직접 확인 · 저장 (여기 쌓이지 않게)
  var nav = req.mode === "navigate";
  var isStatic = STATIC_FILES.some(function (f) { return url.pathname.slice(-f.length + 1) === f.slice(1); }) || /\.ttf$/.test(url.pathname);   // 글꼴(.ttf): 설치할 때 미리 받지는 않고, 한 번 쓰면 그림처럼 보관
  var key = nav ? "./index.html" : req, stat = isStatic && !nav;
  e.respondWith(caches.open(stat ? STATIC : CACHE).then(function (c) {
    return c.match(key, { ignoreSearch: true }).then(function (hit) {
      // cache: "no-cache" → 브라우저에 남은 예전 파일(최대 10분)이 아니라 GitHub 에 새로 물어봄
      //  · 페이지 열기(navigate)는 원래 요청을 고쳐 만들면 일부 브라우저에서 오류 → 주소 글자로 새로 요청
      function net() {
        return (nav ? fetch("./index.html", { cache: "no-cache" }) : fetch(new Request(req, { cache: "no-cache" })))
          .then(function (res) {
            if (!res.ok) return res;
            if (!stat) { c.put(key, res.clone()); return res; }
            return stamp(res).then(function (r) { c.put(key, r.clone()); return r; });
          });
      }
      if (hit) {                                                          // 저장본 바로 + (앱 코드는 늘 · 그림 · 글꼴은 하루 지났을 때만) 뒤에서 새로 받기
        if (!stat || !(Date.now() - (+hit.headers.get("x-sw-at") || 0) < STATIC_RECHECK)) e.waitUntil(net().catch(function () {}));
        return hit;
      }
      return net().catch(function () { return Response.error(); });      // 오프라인 + 저장본 없음
    });
  }));
});
