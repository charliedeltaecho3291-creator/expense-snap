// 自分のファイル：まずネット（4秒まで）→ だめなら端末の保存分。
// 読み取り用の部品（cdn.jsdelivr.net・esm.sh）：端末の保存分を優先（一度取れば、ネットなしでも読める）。
const VERSION = "v15";
const CACHE = "expense-" + VERSION;
const SHELL = ["./", "index.html", "style.css", "app.js", "xlsx-fill.js", "reader-local.js", "reader-claude.js", "places.js", "stations.json",
  "vendor/jszip.min.js", "vendor/jspdf.umd.min.js", "manifest.json", "icon-192.png", "apple-touch-icon.png"];

self.addEventListener("install", (e) => {
  e.waitUntil(caches.open(CACHE).then((c) => c.addAll(SHELL)).then(() => self.skipWaiting()));
});
self.addEventListener("activate", (e) => {
  e.waitUntil(caches.keys().then((keys) => Promise.all(keys.filter((k) => k !== CACHE && k !== "expense-libs").map((k) => caches.delete(k))))
    .then(() => self.clients.claim()));
});
self.addEventListener("fetch", (e) => {
  const req = e.request;
  if (req.method !== "GET") return;
  const url = new URL(req.url);
  if (url.origin === location.origin) {
    e.respondWith((async () => {
      const cache = await caches.open(CACHE);
      try {
        // GitHub Pages は10分ほどブラウザに覚えさせるので、毎回「新しいか」を確かめてから使う
        const fresh = fetch(new Request(req.url, { cache: "no-cache", credentials: "same-origin" }));
        const res = await Promise.race([fresh, new Promise((_, rej) => setTimeout(() => rej(new Error("timeout")), 4000))]);
        if (res.ok) cache.put(req, res.clone());
        return res;
      } catch {
        return (await cache.match(req, { ignoreSearch: true })) || (await cache.match("index.html"));
      }
    })());
  } else if (/(^|\.)cdn\.jsdelivr\.net$|(^|\.)esm\.sh$/.test(url.hostname)) {
    e.respondWith((async () => {
      const cache = await caches.open("expense-libs");
      const hit = await cache.match(req);
      if (hit) return hit;
      const res = await fetch(req);
      if (res.ok) cache.put(req, res.clone());
      return res;
    })());
  }
});
