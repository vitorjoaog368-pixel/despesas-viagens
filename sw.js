// Guarda o app no aparelho para abrir sem internet. Dados (Microsoft Graph) sempre pela rede.
const V='despesas-1';const BASE=['./','index.html','ms.js?v=1','manifest.webmanifest','icone.png'];
self.addEventListener('install',e=>{e.waitUntil(caches.open(V).then(c=>c.addAll(BASE)).then(()=>self.skipWaiting()))});
self.addEventListener('activate',e=>{e.waitUntil(caches.keys().then(ks=>Promise.all(ks.filter(k=>k!==V).map(k=>caches.delete(k)))).then(()=>self.clients.claim()))});
self.addEventListener('fetch',e=>{const u=new URL(e.request.url);if(e.request.method!=='GET')return;
 if(/graph\.microsoft\.com|login\.microsoftonline|sharepoint\.com|1drv|onedrive/.test(u.host))return;
 const cdn=/cdn\.jsdelivr\.net|cdnjs\.cloudflare\.com/.test(u.host);
 if(u.origin===location.origin&&e.request.mode==='navigate'){e.respondWith(fetch(e.request).then(r=>{caches.open(V).then(c=>c.put('index.html',r.clone()));return r}).catch(()=>caches.match('index.html')));return}
 if(u.origin===location.origin||cdn)e.respondWith(caches.match(e.request).then(m=>m||fetch(e.request).then(r=>{if(r.ok&&(cdn||u.origin===location.origin)){const cl=r.clone();caches.open(V).then(c=>c.put(e.request,cl))}return r})));
});
