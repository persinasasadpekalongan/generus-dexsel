const CACHE_NAME = 'generus-dexsel-v2';
const LOCAL_ASSETS = ['./','./index.html','./manifest.json','./icon.svg','./icon-192.png','./icon-512.png',
  './logo-dexsel.png',
  './logo-wordmark.jpg','./logo-dexsel.png','./logo-wordmark.jpg'];
const REMOTE_ASSETS = ['https://cdn.jsdelivr.net/npm/qrcode-generator@1.4.4/qrcode.min.js','https://unpkg.com/html5-qrcode@2.3.8/html5-qrcode.min.js'];
self.addEventListener('install', event => {
  event.waitUntil((async () => {
    const cache = await caches.open(CACHE_NAME);
    await cache.addAll(LOCAL_ASSETS);
    await Promise.all(REMOTE_ASSETS.map(url => cache.add(url).catch(() => null)));
  })());
  self.skipWaiting();
});
self.addEventListener('activate', event => {
  event.waitUntil(caches.keys().then(keys=>Promise.all(keys.filter(k=>k!==CACHE_NAME).map(k=>caches.delete(k)))));
  self.clients.claim();
});
self.addEventListener('fetch', event => {
  const req=event.request;
  if(req.method!=='GET' || req.url.includes('script.google.com') || req.url.includes('googleusercontent.com')) return;
  event.respondWith(caches.match(req).then(cached=>cached||fetch(req).then(res=>{
    if(res&&res.status===200){const copy=res.clone();caches.open(CACHE_NAME).then(cache=>cache.put(req,copy));}
    return res;
  }).catch(()=>caches.match('./index.html'))));
});
