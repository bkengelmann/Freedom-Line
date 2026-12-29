const CACHE = "freedom-line-2026-12-29a";
const FILES = ["./", "index.html", "manifest.webmanifest", "apple-touch-icon.png", "icon-192.png", "icon-512.png", "workbook.js", "jsqr.js"];
self.addEventListener("install", e => {
  e.waitUntil(caches.open(CACHE).then(c => c.addAll(FILES)));
  self.skipWaiting();
});
self.addEventListener("activate", e => e.waitUntil(
  caches.keys().then(keys => Promise.all(keys.filter(k => k !== CACHE).map(k => caches.delete(k)))).then(() => self.clients.claim())
));
// Network first so updates arrive; the saved copy keeps the app working with no signal.
self.addEventListener("fetch", e => {
  if (e.request.method !== "GET") return;
  e.respondWith(
    quick(fetch(e.request), e.request, CACHE).then(r => { const copy = r.clone(); caches.open(CACHE).then(c => c.put(e.request, copy)); return r; })
      .catch(() => caches.match(e.request, { ignoreSearch: true }))
  );
});

// Weak signal: if the network has not answered in 2.5 s, open the saved copy now
// and let the network finish in the background so the next launch has the update.
const QUICK_MS = 2500;
let slowAt = 0; // when the network last fell behind; files right after it come from the saved copy too
function quick(p, req, name) {
  if (new URL(req.url).origin !== self.location.origin) return p;
  const saved = () => caches.match(req, { ignoreSearch: true })
    .then(m => m || (req.mode === 'navigate' ? caches.match('index.html') : null));
  return new Promise((ok, no) => {
    let done = false;
    const use = m => { if (m && !done) { done = true; slowAt = Date.now(); ok(m); } };
    const t = setTimeout(() => saved().then(use), Date.now() - slowAt < 15000 ? 0 : QUICK_MS);
    p.then(r => { clearTimeout(t); if (!done) { done = true; ok(r); } else if (r && r.ok) caches.open(name).then(c => c.put(req, r)); },
      err => { clearTimeout(t); if (!done) { done = true; no(err); } });
  });
}
