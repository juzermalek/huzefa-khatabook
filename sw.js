const C='hk-v13';const F=['./','index.html','manifest.json','icon.svg','icon-512.png','lib/jspdf.umd.min.js','lib/jspdf.plugin.autotable.min.js'];
self.addEventListener('install',e=>{e.waitUntil(caches.open(C).then(c=>c.addAll(F)));self.skipWaiting()});
self.addEventListener('activate',e=>{e.waitUntil(caches.keys().then(k=>Promise.all(k.filter(x=>x!==C).map(x=>caches.delete(x)))));self.clients.claim()});
self.addEventListener('fetch',e=>{const u=new URL(e.request.url);
 if(e.request.method!=='GET'||u.origin!==location.origin||u.pathname.endsWith('version.json'))return; // Google Sheet sync + version check: never cached
 e.respondWith(fetch(e.request).then(r=>{if(r.ok){const c=r.clone();caches.open(C).then(x=>x.put(u.pathname===location.pathname.replace(/sw\.js$/,'')?'./':e.request,c))}return r}).catch(()=>caches.match(e.request,{ignoreSearch:true})))});
