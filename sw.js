// 记工：离线可用。按构建号命名缓存，安装时预缓存本轮所有资源，激活时只清理本应用旧缓存。
const BUILD = '20261217-161421';
const CACHE_PREFIX = 'gongri-shell-';
const CACHE = `${CACHE_PREFIX}${BUILD}`;
const SCOPE = self.registration.scope;
const INDEX_URL = new URL('./index.html', SCOPE).href;
const CORE_ASSETS = [
  './',
  './index.html',
  `./style.css?v=${BUILD}`,
  `./entry.js?v=${BUILD}`,
  `./App.js?v=${BUILD}`,
  `./docx.js?v=${BUILD}`,
  `./wage-image.js?v=${BUILD}`,
  `./miniapp-react.js?v=${BUILD}`,
  `./miniapp-react-dom.js?v=${BUILD}`,
  `./miniapp-react-dom-client.js?v=${BUILD}`,
  `./miniapp-jsx-runtime.js?v=${BUILD}`,
  './miniapp-shared-Z2RCZV57.js',
  './miniapp-shared-77G4CY5W.js',
  './apple-touch-icon.png',
];

self.addEventListener('install', (event) => {
  event.waitUntil(
    (async () => {
      const cache = await caches.open(CACHE);
      await cache.addAll(CORE_ASSETS.map((asset) => new URL(asset, SCOPE).href));
      await self.skipWaiting();
    })()
  );
});

self.addEventListener('activate', (event) => {
  event.waitUntil(
    (async () => {
      const keys = await caches.keys();
      // 同一个 GitHub Pages 源下可能还有别的项目；只删本应用自己的旧缓存。
      await Promise.all(
        keys
          .filter((key) => key.startsWith(CACHE_PREFIX) && key !== CACHE)
          .map((key) => caches.delete(key))
      );
      await self.clients.claim();
    })()
  );
});

self.addEventListener('fetch', (event) => {
  const request = event.request;
  if (request.method !== 'GET') return;
  const url = new URL(request.url);
  if (url.origin !== new URL(SCOPE).origin) return;
  if (!url.pathname.startsWith(new URL(SCOPE).pathname)) return;
  if (url.pathname.endsWith('/version.json')) return; // 版本检查始终走网络

  if (request.mode === 'navigate') {
    event.respondWith(
      (async () => {
        try {
          const response = await fetch(request);
          // 502/404 或错误页不能覆盖掉离线首页。
          if (response && response.ok) {
            const cache = await caches.open(CACHE);
            await cache.put(INDEX_URL, response.clone());
          }
          return response;
        } catch (error) {
          const cache = await caches.open(CACHE);
          return (await cache.match(INDEX_URL)) || (await cache.match(new URL('./', SCOPE).href)) || Response.error();
        }
      })()
    );
    return;
  }

  event.respondWith(
    (async () => {
      const cache = await caches.open(CACHE);
      const cached = await cache.match(request);
      if (cached) return cached;
      try {
        const response = await fetch(request);
        if (response && response.ok) await cache.put(request, response.clone());
        return response;
      } catch (error) {
        return Response.error();
      }
    })()
  );
});
