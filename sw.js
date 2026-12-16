/* 掌上排班表 · Service Worker
 * 策略：页面导航「先联网、失败才用缓存」，静态资源「缓存优先 + 后台更新」。
 * 这样既不会看到旧版本，断网时也能打开。
 */
const CACHE = 'pss-v2';
const PRECACHE = [
  './',
  './index.html',
  './manifest.webmanifest',
  './js/chineseCalendar.js',
  './js/weather.js',
  './js/replaceRules.js',
  './js/excelProcessor.js',
  './icons/apple-touch-icon-180.png',
  './icons/icon-192.png',
  './icons/icon-512.png'
];

self.addEventListener('install', (event) => {
  event.waitUntil((async () => {
    const cache = await caches.open(CACHE);
    // 单个文件失败不影响整体安装
    await Promise.all(PRECACHE.map((url) =>
      cache.add(new Request(url, { cache: 'reload' })).catch(() => {})
    ));
    await self.skipWaiting();
  })());
});

self.addEventListener('activate', (event) => {
  event.waitUntil((async () => {
    const keys = await caches.keys();
    await Promise.all(keys.filter((k) => k !== CACHE).map((k) => caches.delete(k)));
    await self.clients.claim();
  })());
});

self.addEventListener('fetch', (event) => {
  const req = event.request;
  if (req.method !== 'GET') return;

  const url = new URL(req.url);
  // CDN（Vue / xlsx / dayjs / Supabase 等）交给浏览器自己的 HTTP 缓存
  if (url.origin !== self.location.origin) return;

  // 页面导航：先联网，拿到新的就顺手更新缓存
  if (req.mode === 'navigate') {
    event.respondWith((async () => {
      try {
        const fresh = await fetch(req);
        const cache = await caches.open(CACHE);
        if (fresh && fresh.ok) cache.put('./index.html', fresh.clone());
        return fresh;
      } catch (err) {
        const cache = await caches.open(CACHE);
        return (await cache.match('./index.html')) || (await cache.match('./')) || Response.error();
      }
    })());
    return;
  }

  // 静态资源：缓存优先，同时后台悄悄更新
  event.respondWith((async () => {
    const cache = await caches.open(CACHE);
    const hit = await cache.match(req);
    const network = fetch(req)
      .then((res) => {
        if (res && res.ok) cache.put(req, res.clone());
        return res;
      })
      .catch(() => null);
    if (hit) return hit;
    return (await network) || Response.error();
  })());
});
