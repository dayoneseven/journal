const C='jdb-v48';
const CORE=['index.html','import.js','manifest.webmanifest'];
const PAGES=['index.html','editeur.html'];
const F=[...CORE,'editeur.html','icon-192.png','icon-512.png','xlsx.full.min.js','sc-depart.png','sc-event.png','sc-fin.png','qrgen.min.js','jsqr.min.js','apple-touch-icon.png','favicon-32.png','crea-avatar.webp','crea-tete.webp'];
const BASE=self.registration.scope;
// met en mémoire les fichiers de l'appli ; si les fichiers essentiels ne sont pas joignables, la mise à jour est refusée (l'ancienne version reste)
async function precache(strict,manquantsSeulement){
  const c=await caches.open(C);let ok=true;
  await Promise.all(F.map(async u=>{
    if(manquantsSeulement&&await c.match(u))return;
    try{const r=await fetch(BASE+u+'?v='+C+'-'+Date.now(),{cache:'reload'});
      if(r.ok&&(!PAGES.includes(u)||(await r.clone().text()).includes('id="view"')))await c.put(BASE+u,r);else if(CORE.includes(u))ok=false}
    catch(e){if(CORE.includes(u))ok=false}
  }));
  if(strict&&!ok){await caches.delete(C);throw new Error('mise à jour incomplète')}
}
self.addEventListener('install',e=>{e.waitUntil(precache(true,false).then(()=>self.skipWaiting()))});
self.addEventListener('activate',e=>{e.waitUntil((async()=>{
  const c=await caches.open(C);
  if(await c.match(BASE+'index.html')){for(const k of await caches.keys())if(k!==C&&k!=='jdb-share')await caches.delete(k)}
  await self.clients.claim();
})())});
self.addEventListener('message',e=>{if(e.data==='recache')e.waitUntil(precache(false,true).catch(()=>{}))});
async function pageEnCache(page){
  for(const k of [C,...(await caches.keys())]){const c=await caches.open(k);const r=await c.match(BASE+page)||(page==='index.html'?await c.match(BASE):null);if(r)return r}
  return null;
}
const HORS_LIGNE=`<!DOCTYPE html><html lang="fr"><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>RICKY</title>
<body style="margin:0;font:17px system-ui,sans-serif;background:#16191c;color:#fff;display:flex;min-height:100vh;align-items:center;justify-content:center;text-align:center;padding:24px">
<div><h1 style="font-size:22px">Pas de réseau</h1><p>L'appli n'a pas encore pu se mettre en mémoire sur ce téléphone.<br>Reconnecte-toi une fois à internet.</p>
<button onclick="location.reload()" style="font:inherit;font-weight:700;background:#ff5a00;color:#fff;border:0;border-radius:12px;padding:14px 22px">Réessayer</button></div>`;
async function navigation(u){
  const page=u.pathname.endsWith('/editeur.html')?'editeur.html':'index.html';
  const enCache=await pageEnCache(page);
  const ctl=new AbortController();const t=setTimeout(()=>ctl.abort(),enCache?3500:15000);
  try{
    const res=await fetch(BASE+page+'?t='+Date.now(),{cache:'no-store',signal:ctl.signal});clearTimeout(t);
    if(res.ok){const cp=res.clone();caches.open(C).then(c=>c.put(BASE+page,cp)).catch(()=>{});return res}
    return enCache||res;
  }catch(err){clearTimeout(t);return enCache||new Response(HORS_LIGNE,{headers:{'Content-Type':'text/html; charset=utf-8'}})}
}
self.addEventListener('fetch',e=>{
  const u=new URL(e.request.url);
  if(e.request.method==='POST'&&u.pathname.endsWith('/share')){
    e.respondWith((async()=>{
      try{const fd=await e.request.formData();const f=fd.getAll('planning').find(x=>x&&x.size);
        if(f){const c=await caches.open('jdb-share');await c.put('partage',new Response(f,{headers:{'x-name':encodeURIComponent(f.name||'planning.xlsm')}}))}}catch(err){}
      return Response.redirect(BASE+'index.html#import',303);
    })());
    return;
  }
  if(e.request.method!=='GET')return;
  if(e.request.mode==='navigate'||u.pathname.endsWith('/index.html')||u.pathname.endsWith('/editeur.html')){e.respondWith(navigation(u));return}
  if(u.origin!==location.origin)return;
  e.respondWith((async()=>{
    const r=await caches.match(e.request,{ignoreSearch:true});if(r)return r;
    try{const res=await fetch(e.request);if(res.ok){const cp=res.clone();caches.open(C).then(c=>c.put(e.request,cp)).catch(()=>{})}return res}
    catch(err){return new Response('',{status:504})}
  })());
});
