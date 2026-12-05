const cacheName='emia66-'+self.registration.scope+'-v1';
const assets=['./','./index.html','./app.js','./xlsx.js','./manifest.json','./icon192.png','./icon512.png'];
self.addEventListener('install',event=>event.waitUntil(caches.open(cacheName).then(cache=>cache.addAll(assets)).then(()=>self.skipWaiting())));
self.addEventListener('activate',event=>event.waitUntil(self.clients.claim()));
self.addEventListener('fetch',event=>{
 if(event.request.method!=='GET'||!event.request.url.startsWith(self.registration.scope))return;
 event.respondWith(caches.open(cacheName).then(async cache=>(await cache.match(event.request))||(event.request.mode==='navigate'&&await cache.match('./index.html'))||fetch(event.request)));
});
