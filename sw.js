/* app dibuka terus dari simpanan telefon; versi baharu diambil di belakang dan digunakan pada bukaan seterusnya */
const C='ringlet-v1',F=['./','ikon-180.png','ikon-512.png','manifest.json'];
self.addEventListener('install',e=>{e.waitUntil(caches.open(C).then(c=>c.addAll(F)).then(()=>self.skipWaiting()))});
self.addEventListener('activate',e=>e.waitUntil(self.clients.claim()));
self.addEventListener('fetch',e=>{const u=new URL(e.request.url);if(e.request.method!=='GET'||u.origin!==location.origin)return;
  const k=e.request.mode==='navigate'?'./':e.request;
  const baru=fetch(e.request.mode==='navigate'?new Request('./',{cache:'no-cache'}):e.request).then(async r=>{if(r.ok)await (await caches.open(C)).put(k,r.clone());return r});
  e.waitUntil(baru.catch(()=>{}));e.respondWith(caches.match(k).then(r=>r||baru))});
