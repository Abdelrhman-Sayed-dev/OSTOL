// لا نخزّن أي بيانات: فقط صفحة "غير متصل" والأيقونة. كل الـ API والمرفقات من الشبكة مباشرة.
const CACHE = 'fleetsync-v1';
const ASSETS = ['/offline.html', '/pwa/192.png'];
self.addEventListener('install', e => e.waitUntil(caches.open(CACHE).then(c => c.addAll(ASSETS)).then(() => self.skipWaiting())));
self.addEventListener('activate', e => e.waitUntil(caches.keys().then(k => Promise.all(k.filter(x => x !== CACHE).map(x => caches.delete(x)))).then(() => clients.claim())));
self.addEventListener('fetch', e => {
  const r = e.request, p = new URL(r.url).pathname;
  if (r.mode === 'navigate') e.respondWith(fetch(r).catch(() => caches.match('/offline.html')));
  else if (ASSETS.includes(p)) e.respondWith(fetch(r).catch(() => caches.match(p)));
});
