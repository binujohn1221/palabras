// Palabras offline support: keep a copy of the app and every reading you've opened.
// Same-site files: try the network first (so updates show up), fall back to the saved copy when offline.
const CACHE='palabras-v1';
const CORE=['./','index.html','manifest.webmanifest','icon-192.png','icon-512.png','icon-180.png','readings/index.json','readings/public-key.json'];
self.addEventListener('install',e=>{e.waitUntil(caches.open(CACHE).then(c=>c.addAll(CORE)).then(()=>self.skipWaiting()))});
self.addEventListener('activate',e=>{e.waitUntil(caches.keys().then(ks=>Promise.all(ks.filter(k=>k!==CACHE).map(k=>caches.delete(k)))).then(()=>self.clients.claim()))});
self.addEventListener('fetch',e=>{
  const req=e.request,url=new URL(req.url);
  if(req.method!=='GET'||url.origin!==location.origin)return; // login/sync and translation go straight to the network
  e.respondWith((async()=>{
    const cache=await caches.open(CACHE);
    const key=url.origin+url.pathname; // ignore ?v=… cache-busting
    try{
      const ctl=new AbortController(),t=setTimeout(()=>ctl.abort(),6000);
      const res=await fetch(req,{signal:ctl.signal});clearTimeout(t);
      if(res.ok)cache.put(key,res.clone());
      return res;
    }catch(err){
      const hit=await cache.match(key)||(url.pathname.endsWith('/')?await cache.match(url.origin+url.pathname+'index.html'):null);
      if(hit)return hit;
      throw err;
    }
  })());
});
