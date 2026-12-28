/* Copyright (C) Giuseppe Vizziello - supporto@leeno.org. Licenza LGPL 2.1 (vedi LICENSE nella radice del repository). */
<<<<<<< Updated upstream
var CACHE='rapportino-0.1.7',F=['./','index.html','app.js','zip.js','storage.js','manifest.webmanifest','icon-192.png','icon-512.png'];
=======
var CACHE='rapportino-0.2.0',F=['./','index.html','app.js','zip.js','storage.js','manifest.webmanifest','icon-192.png','icon-512.png'];
>>>>>>> Stashed changes
self.addEventListener('install',e=>e.waitUntil(caches.open(CACHE).then(c=>c.addAll(F.map(f=>new Request(f,{cache:'reload'})))).then(()=>self.skipWaiting())));
self.addEventListener('activate',e=>e.waitUntil(caches.keys().then(k=>Promise.all(k.filter(n=>n!==CACHE&&n.startsWith('rapportino-')).map(n=>caches.delete(n)))).then(()=>self.clients.claim())));
self.addEventListener('fetch',e=>{if(e.request.method==='GET')e.respondWith(caches.open(CACHE).then(c=>c.match(e.request).then(h=>h||fetch(e.request))));});
