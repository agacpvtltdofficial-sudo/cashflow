// Workrow Biz ERP service worker: app turant khule aur bina internet bhi chale; hamesha naya version pehle try karta hai.
const C='bizerp-v3.3.0';
const SHELL=['./','index.html','manifest.json','icon-192.png','icon-512.png'];
self.addEventListener('install',e=>{e.waitUntil(caches.open(C).then(c=>c.addAll(SHELL)).then(()=>self.skipWaiting()))});
self.addEventListener('activate',e=>{e.waitUntil(caches.keys().then(k=>Promise.all(k.filter(x=>x.startsWith('bizerp-')&&x!==C).map(x=>caches.delete(x)))).then(()=>self.clients.claim()))});
self.addEventListener('fetch',e=>{
  const r=e.request;if(r.method!=='GET')return;
  const u=new URL(r.url);if(u.pathname.endsWith('/lic.json'))return;
  if(u.origin===location.origin&&u.pathname.startsWith(new URL(self.registration.scope).pathname)){
    const net=fetch(r).then(res=>{if(res.ok){const cp=res.clone();caches.open(C).then(c=>c.put(r,cp))}return res});
    const slow=new Promise((_,rej)=>setTimeout(rej,4000));
    e.respondWith(Promise.race([net,slow]).catch(()=>caches.match(r).then(m=>m||(r.mode==='navigate'?caches.match('index.html'):null)).then(x=>x||net)));
  } else if(/cdn\.jsdelivr\.net/.test(u.host)){
    e.respondWith(caches.match(r).then(m=>m||fetch(r).then(res=>{const cp=res.clone();caches.open(C).then(c=>c.put(r,cp));return res})));
  }
});
