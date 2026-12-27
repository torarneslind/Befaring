// Gjør at appen starter uten dekning. Henter ny versjon når nettet virker.
const C='befaring-v2';
self.addEventListener('install',e=>{e.waitUntil(caches.open(C).then(c=>c.addAll(['./','docx.js','rapport.js'])));self.skipWaiting()});
self.addEventListener('activate',e=>e.waitUntil(clients.claim()));
self.addEventListener('fetch',e=>{const r=e.request,u=new URL(r.url);
 if(r.method!=='GET'||u.origin!==location.origin)return;
 const key=r.mode==='navigate'?'./':r;
 e.respondWith(fetch(r).then(res=>{if(res.ok){const k=res.clone();e.waitUntil(caches.open(C).then(c=>c.put(key,k)))}return res}).catch(()=>caches.match(key).then(m=>m||Response.error())))});
