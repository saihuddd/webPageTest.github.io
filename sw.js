/* 掌上排班表 · Service Worker
 * 策略：页面导航「缓存优先、后台更新」，静态资源「缓存优先 + 后台更新」。
 * 冷启动直接吐缓存 => 首帧不用等网络；新版在后台悄悄换掉，下次打开生效。
 */
const CACHE = 'pss-v37';
// CDN 上的第三方库单独存一份：内容几乎不变，命中后就不再受网络波动影响
const CDN_CACHE = 'pss-cdn-v1';
const CDN_HOSTS = ['unpkg.com', 'cdnjs.cloudflare.com', 'cdn.jsdelivr.net'];
const PRECACHE = [
  './',
  './index.html',
  './manifest.webmanifest',
  './js/chineseCalendar.js',
  './js/weather.js',
  './js/wx-qw.js',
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
    // 站点缓存随版本更新，CDN 缓存跨版本保留
    await Promise.all(keys.filter((k) => k !== CACHE && k !== CDN_CACHE).map((k) => caches.delete(k)));
    await self.clients.claim();
  })());
});

self.addEventListener('fetch', (event) => {
  const req = event.request;
  if (req.method !== 'GET') return;

  const url = new URL(req.url);

  // 第三方库（Vue / xlsx / dayjs / solarlunar 等）：缓存优先 + 后台更新。
  // 这些文件版本号固定、内容不变，缓存后二次打开不必再等 CDN，弱网也不会白屏。
  if (url.origin !== self.location.origin) {
    const isCdnAsset = CDN_HOSTS.indexOf(url.hostname) >= 0
      && (req.destination === 'script' || req.destination === 'style' || req.destination === 'font');
    if (!isCdnAsset) return;
    event.respondWith((async () => {
      const cache = await caches.open(CDN_CACHE);
      const hit = await cache.match(req);
      const network = fetch(req)
        .then((res) => {
          // no-cors 的响应是 opaque，status 为 0，只能用 type 判断
          if (res && (res.ok || res.type === 'opaque')) cache.put(req, res.clone());
          return res;
        })
        .catch(() => null);
      if (hit) return hit;
      return (await network) || Response.error();
    })());
    return;
  }

  // 页面导航：缓存优先、后台更新。
  // 冷启动直接命中缓存，首帧不必等网络（旧策略是先等网络最多 3.5 秒，正是白屏的主因）；
  // 联网结果回来后在后台写回缓存，下次打开就是新版。
  // 想立刻拿新版：地址后面加 ?v=123（带 v / live 参数时改为先联网）。
  if (req.mode === 'navigate') {
    const forceFresh = url.searchParams.has('v') || url.searchParams.has('live');
    event.respondWith((async () => {
      const cache = await caches.open(CACHE);
      const cached = (await cache.match('./index.html')) || (await cache.match('./'));
      const network = fetch(req)
        .then((res) => {
          if (res && res.ok) cache.put('./index.html', res.clone());
          return res;
        })
        .catch(() => null);
      if (cached && !forceFresh) {
        // 后台那次请求继续跑，回来后把缓存更新掉
        event.waitUntil(network.catch(() => null));
        return cached;
      }
      if (forceFresh && cached) {
        const timeout = new Promise((resolve) => setTimeout(() => resolve(null), 3500));
        const fresh = await Promise.race([network, timeout]);
        if (fresh) return fresh;
        event.waitUntil(network.catch(() => null));
        return cached;
      }
      return (await network) || Response.error();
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


