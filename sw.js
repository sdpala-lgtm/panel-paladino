const V='panel-v4';
const F=['./','./index.html','./manifest.webmanifest','./dp/','./dp/index.html','./pp-icon-192.png','./pp-icon-512.png','./pp-icon-maskable-512.png','./pp-apple-touch-icon.png','./pp-favicon-32.png','./dp-icon-192.png','./dp-favicon-32.png','./dp-apple-touch-icon.png'];
self.addEventListener('install',e=>{e.waitUntil(caches.open(V).then(c=>c.addAll(F)).then(()=>self.skipWaiting()))});
self.addEventListener('activate',e=>{e.waitUntil(caches.keys().then(k=>Promise.all(k.filter(x=>x!==V).map(x=>caches.delete(x)))).then(()=>self.clients.claim()))});
// Red primero (siempre la última versión); sin conexión, lo guardado.
self.addEventListener('fetch',e=>{if(e.request.method!=='GET'||!e.request.url.startsWith(self.location.origin))return;e.respondWith(fetch(e.request,{cache:'no-cache'}).then(r=>{const c=r.clone();caches.open(V).then(x=>x.put(e.request,c));return r}).catch(()=>caches.match(e.request,{ignoreSearch:true}).then(r=>r||caches.match(e.request.url.includes('/dp/')?'./dp/index.html':'./index.html'))))});
