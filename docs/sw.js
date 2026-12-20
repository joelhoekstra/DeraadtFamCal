const CACHE='family-calendar-shell-v14';
const FILES=['./','./index.html','./demo.html','./config.js','./manifest.webmanifest','./icon-192.png','./icon-512.png'];
self.addEventListener('install',event=>{
  event.waitUntil(caches.open(CACHE).then(cache=>cache.addAll(FILES)).then(()=>self.skipWaiting()));
});
self.addEventListener('activate',event=>{
  event.waitUntil(caches.keys().then(keys=>Promise.all(keys.filter(k=>k.startsWith('family-calendar-shell-')&&k!==CACHE).map(k=>caches.delete(k)))).then(()=>self.clients.claim()));
});
self.addEventListener('fetch',event=>{
  if(event.request.method!=='GET'||new URL(event.request.url).origin!==self.location.origin)return;
  // Only cache our known, non-sensitive static shell assets.
  const allowed=FILES.some(f=>new URL(f,self.registration.scope).href===event.request.url);
  if(!allowed)return;
  event.respondWith(fetch(event.request).then(r=>{
    if(r.ok){const copy=r.clone();return caches.open(CACHE).then(c=>c.put(event.request,copy)).catch(()=>{}).then(()=>r);}
    return r;
  }).catch(()=>caches.match(event.request).then(r=>r||Response.error())));
});
