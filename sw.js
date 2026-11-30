// Ak's ERP service worker. Build b8ad5852a6.
// Always goes to the network first and skips the browser's HTTP cache, so a new upload reaches phones straight away.
// The cached copy is only used when the phone is offline.
var CACHE = "akerp-b8ad5852a6";
var SHELL = ["./", "index.html", "sp.js", "msal-browser.min.js", "manifest.webmanifest", "icon-192.png"];
self.addEventListener("install", function (e) {
  e.waitUntil(caches.open(CACHE).then(function (c) {
    return Promise.all(SHELL.map(function (u) { return fetch(u, { cache: "no-store" }).then(function (r) { if (r.ok) return c.put(u, r); }).catch(function () {}); }));
  }).then(function () { return self.skipWaiting(); }));
});
self.addEventListener("activate", function (e) {
  e.waitUntil(caches.keys().then(function (ks) { return Promise.all(ks.filter(function (k) { return k !== CACHE; }).map(function (k) { return caches.delete(k); })); }).then(function () { return self.clients.claim(); }));
});
self.addEventListener("message", function (e) { if (e.data === "skipWaiting") self.skipWaiting(); });
self.addEventListener("fetch", function (e) {
  var req = e.request, u = new URL(req.url);
  if (req.method !== "GET" || u.origin !== location.origin) return;
  if (/(config\.js|version\.json|sw\.js)$/.test(u.pathname)) return; // always straight from the network
  var fresh = req.mode === "navigate" ? new Request(u.origin + u.pathname, { cache: "no-store", credentials: "same-origin" }) : new Request(req, { cache: "no-store" });
  e.respondWith(fetch(fresh).then(function (r) {
    if (r.ok) { var c = r.clone(); caches.open(CACHE).then(function (k) { k.put(req.mode === "navigate" ? "index.html" : req, c); }); }
    return r;
  }).catch(function () { return caches.match(req.mode === "navigate" ? "index.html" : req).then(function (m) { return m || caches.match("index.html"); }); }));
});
