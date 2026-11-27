// WD 看板 service worker：只快取 App 外殼，讓離線或網路不穩時仍能開啟
// 資料請求（Google Sheets / GAS，跨網域）與寫入一律直接走網路，不經過快取
const CACHE = 'wd-kanban-shell-v2';
const SHELL = ['/kanban.html', '/kanban-manifest.json', '/kanban-icon-192.png', '/kanban-icon-512.png',
  '/kanban-icon-maskable-512.png', '/kanban-apple-touch-icon.png'];

self.addEventListener('install', e => {
  e.waitUntil(caches.open(CACHE).then(c => c.addAll(SHELL)).then(() => self.skipWaiting()));
});
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys()
    .then(keys => Promise.all(keys.filter(k => k.startsWith('wd-kanban-') && k !== CACHE).map(k => caches.delete(k))))
    .then(() => self.clients.claim()));
});
// 網路優先（確保拿到最新版本）；4 秒沒回應或失敗時改用快取
self.addEventListener('fetch', e => {
  const url = new URL(e.request.url);
  if (e.request.method !== 'GET' || url.origin !== self.location.origin || !SHELL.includes(url.pathname)) return;
  const cached = caches.match(url.pathname);
  const network = fetch(url.href, {cache: 'no-cache'}).then(async res => {
    if (res.ok && !res.redirected) await (await caches.open(CACHE)).put(url.pathname, res.clone());
    else if (!res.ok) throw new Error(res.status);
    return res;
  });
  e.waitUntil(network.catch(() => {}));
  const slow = new Promise(resolve => setTimeout(resolve, 4000)).then(() => cached).then(hit => hit || network);
  e.respondWith(Promise.race([network, slow]).catch(async () => (await cached) || Response.error()));
});
