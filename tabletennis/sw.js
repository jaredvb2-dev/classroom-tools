/* Keeps a copy on the phone so the app opens with no internet. Only touches this app's own copy. */
const PRE='tt-tournament-',NAME=PRE+'76dc31b1',FILES=['./','index.html','manifest.webmanifest','icon-180.png','icon-512.png'];
self.addEventListener('install',e=>e.waitUntil(caches.open(NAME).then(c=>c.addAll(FILES.map(f=>new Request(f,{cache:'reload'})))).then(()=>self.skipWaiting())));
self.addEventListener('activate',e=>e.waitUntil(caches.keys().then(k=>Promise.all(k.filter(x=>x.startsWith(PRE)&&x!==NAME).map(x=>caches.delete(x)))).then(()=>self.clients.claim())));
self.addEventListener('fetch',e=>{if(e.request.method!=='GET'||!e.request.url.startsWith(self.registration.scope))return;
 e.respondWith(caches.open(NAME).then(c=>c.match(e.request,{ignoreSearch:true})).then(r=>r||fetch(e.request).then(n=>{if(n.ok){const k=n.clone();e.waitUntil(caches.open(NAME).then(c=>c.put(e.request,k)))}return n})));});
