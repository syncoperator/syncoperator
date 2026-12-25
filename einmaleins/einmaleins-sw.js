/* Einmaleins-Farm: läuft auch ohne Internet, holt aber immer zuerst die neueste Fassung */
const LAGER="einmaleins-1",SEITEN=["einmaleins-farm.html","einmaleins-parcours.html"],KLEIN=["einmaleins-app.webmanifest","einmaleins-icon-192.png","einmaleins-icon-512.png"];
const name=u=>new URL(u).pathname.split("/").pop(),schl=n=>new URL(n,self.registration.scope.replace(/[^/]*$/,"")).href;
const legAb=async(n,r)=>{try{const c=await caches.open(LAGER),a=await c.match(schl(n)),e=r.headers.get("etag");if(a&&e&&a.headers.get("etag")===e)return;await c.put(schl(n),r)}catch(e){}};
self.addEventListener("install",e=>{self.skipWaiting();e.waitUntil(Promise.all([...KLEIN,...SEITEN].map(n=>fetch(schl(n)).then(r=>r.ok?legAb(n,r):0).catch(()=>0))))});
self.addEventListener("activate",e=>e.waitUntil(caches.keys().then(k=>Promise.all(k.filter(n=>n.startsWith("einmaleins-")&&n!==LAGER).map(n=>caches.delete(n)))).then(()=>self.clients.claim())));
self.addEventListener("fetch",e=>{const q=e.request,u=new URL(q.url),n=name(q.url);if(u.origin!==location.origin||!(q.method==="GET"||q.method==="HEAD")||![...SEITEN,...KLEIN].includes(n))return;
 e.respondWith((async()=>{const alt=()=>caches.open(LAGER).then(c=>c.match(schl(n)));let zeit;const netz=fetch(q.url,{method:q.method,cache:"no-cache",credentials:"same-origin"}).then(r=>{if(q.method==="GET"&&r.ok)e.waitUntil(legAb(n,r.clone()));return r});netz.catch(()=>0);
  try{const r=await Promise.race([netz,new Promise((_,f)=>{zeit=setTimeout(()=>f(1),4000)})]);clearTimeout(zeit);if(r.ok||r.status===404)return r;const a=await alt();return a||r}
  catch(x){const a=await alt();if(a)return q.method==="HEAD"?new Response(null,{status:200}):a;return netz}})())});
