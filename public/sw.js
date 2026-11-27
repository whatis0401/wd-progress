// 工作進度 App 的 service worker：只快取程式外殼，讓 App 開啟更快、網路不穩時仍能顯示畫面。
// 資料請求（Apps Script，跨網域）與寫入一律直接走網路，不經過快取。
const CACHE = 'wd-app-shell-v1';
const assetsIn = html => [...new Set(html.match(/\/assets\/[A-Za-z0-9._-]+/g) || [])];

async function store(res) {
  const html = await res.clone().text();
  const assets = assetsIn(html);
  if (!assets.length) return;
  const cache = await caches.open(CACHE);
  await Promise.all(assets.map(async path => { if (!await cache.match(path)) await cache.add(path); }));
  await cache.put('/', res);
  // 移除舊版本的程式檔
  await Promise.all((await cache.keys()).filter(r => {
    const path = new URL(r.url).pathname;
    return path.startsWith('/assets/') && !assets.includes(path);
  }).map(r => cache.delete(r)));
}

self.addEventListener('install', e => {
  e.waitUntil(fetch('/', { cache: 'no-cache' })
    .then(res => (res.ok ? store(res) : null))
    .catch(() => {})
    .then(() => self.skipWaiting()));
});
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys()
    .then(keys => Promise.all(keys.filter(k => k.startsWith('wd-app-') && k !== CACHE).map(k => caches.delete(k))))
    .then(() => self.clients.claim()));
});
self.addEventListener('fetch', e => {
  const req = e.request, url = new URL(req.url);
  if (req.method !== 'GET' || url.origin !== self.location.origin) return;
  if (req.mode === 'navigate') {
    if (url.pathname !== '/' && url.pathname !== '/index.html') return; // 看板等其他頁面不處理
    // 網路優先（確保拿到最新版本）；4 秒沒回應或失敗時改用快取
    const cached = caches.match('/');
    const network = fetch(req).then(res => {
      if (!res.ok) throw new Error(res.status);
      if (!res.redirected) e.waitUntil(store(res.clone()).catch(() => {}));
      return res;
    });
    const slow = new Promise(resolve => setTimeout(resolve, 4000)).then(() => cached).then(hit => hit || network);
    e.respondWith(Promise.race([network, slow]).catch(async () => (await cached) || network));
    return;
  }
  if (url.pathname.startsWith('/assets/')) { // 檔名含版本雜湊，可直接使用快取
    e.respondWith(caches.match(url.pathname).then(hit => hit || fetch(req).then(async res => {
      if (res.ok) await (await caches.open(CACHE)).put(url.pathname, res.clone());
      return res;
    })));
  }
});
