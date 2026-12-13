const C='jdb-v15';
const F=['./','index.html','manifest.webmanifest','icon-192.png','icon-512.png','import.js','xlsx.full.min.js','sc-depart.png','sc-event.png','sc-fin.png'];
// installation : contourne les caches (navigateur et serveur) grâce à un paramètre de version
self.addEventListener('install',e=>{e.waitUntil(caches.open(C).then(c=>Promise.all(F.map(u=>fetch(new Request(u+(u.includes('?')?'&':'?')+'v='+C+'-'+Date.now(),{cache:'reload'})).then(r=>{if(r.ok)return c.put(u==='./'?'./':u,r)}).catch(()=>{})))).then(()=>self.skipWaiting()))});
self.addEventListener('activate',e=>{e.waitUntil(caches.keys().then(k=>Promise.all(k.filter(x=>x!==C&&x!=='jdb-share').map(x=>caches.delete(x)))).then(()=>self.clients.claim()))});
const enCache=()=>caches.match('index.html',{ignoreSearch:true}).then(r=>r||caches.match('./'));
const reseauDabord=req=>new Promise(ok=>{let fini=false;const fin=r=>{if(r&&!fini){fini=true;ok(r)}};
  const t=setTimeout(()=>enCache().then(fin),3000);
  fetch(req.url.split('?')[0].split('#')[0]+'?t='+Date.now(),{cache:'no-store'}).then(res=>{if(res.ok){const cp=res.clone();caches.open(C).then(c=>c.put('index.html',cp))}clearTimeout(t);fin(res)})
  .catch(()=>{clearTimeout(t);enCache().then(r=>fin(r||new Response('Hors ligne',{status:503})))});
});
self.addEventListener('fetch',e=>{
  const u=new URL(e.request.url);
  if(e.request.method==='POST'&&u.pathname.endsWith('/share')){
    e.respondWith((async()=>{
      try{const fd=await e.request.formData();const f=fd.getAll('planning').find(x=>x&&x.size);
        if(f){const c=await caches.open('jdb-share');await c.put('partage',new Response(f,{headers:{'x-name':encodeURIComponent(f.name||'planning.xlsm')}}))}}catch(err){}
      return Response.redirect(new URL('index.html#import',self.registration.scope).href,303);
    })());
    return;
  }
  if(e.request.method!=='GET')return;
  // la page elle-même : toujours la dernière version si réseau, sinon la copie hors ligne
  if(e.request.mode==='navigate'||u.pathname.endsWith('/index.html')){e.respondWith(reseauDabord(e.request));return}
  e.respondWith(caches.match(e.request,{ignoreSearch:true}).then(r=>r||fetch(e.request).then(res=>{
    if(res.ok&&u.origin===location.origin){const cp=res.clone();caches.open(C).then(c=>c.put(e.request,cp))}return res;
  }).catch(()=>caches.match('index.html'))));
});
