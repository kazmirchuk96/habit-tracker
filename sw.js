// Service worker трекера звичок. Правило: спочатку мережа (щоб нова версія доходила одразу),
// збережена копія сторінки — лише коли мережі немає. Дані з Таблиці (інший домен) не чіпаємо.
const CACHE = 'ht-shell-v1';
const SHELL = ['./', './manifest.webmanifest', './icon-180.png', './icon-192.png'];

self.addEventListener('install', (e) => {
  e.waitUntil(caches.open(CACHE).then((c) => c.addAll(SHELL)).then(() => self.skipWaiting()));
});
self.addEventListener('activate', (e) => {
  e.waitUntil(caches.keys()
    .then((keys) => Promise.all(keys.filter((k) => k !== CACHE).map((k) => caches.delete(k))))
    .then(() => self.clients.claim()));
});
self.addEventListener('fetch', (e) => {
  const req = e.request;
  const url = new URL(req.url);
  if (req.method !== 'GET' || url.origin !== self.location.origin) return;
  const page = req.mode === 'navigate';
  if (!page && url.search) return;   // перевірка версії з ?v=… завжди йде повз кеш
  e.respondWith(
    fetch(req.url, { cache: 'no-cache', credentials: 'same-origin' })
      .then((res) => {
        if (res.ok) { const copy = res.clone(); caches.open(CACHE).then((c) => c.put(page ? './' : req, copy)); }
        return res;
      })
      .catch(() => caches.match(page ? './' : req))
  );
});
