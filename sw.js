// オフライン用キャッシュ。index.html を更新したら VER を変更する。
const VER='pinmap-v8';
const CORE=['./','./index.html','./config.js','./manifest.webmanifest','./icon-192.png','./icon-512.png'];
const LIBS=[
 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.min.js',
 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js',
 'https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js'
];
self.addEventListener('install',e=>{e.waitUntil((async()=>{
 const c=await caches.open(VER);await c.addAll(CORE);
 await Promise.all(LIBS.map(u=>c.add(new Request(u,{mode:'cors'})).catch(()=>{})));
 self.skipWaiting();
})())});
self.addEventListener('activate',e=>{e.waitUntil((async()=>{
 for(const k of await caches.keys())if(k!==VER)await caches.delete(k);
 await self.clients.claim();
})())});
self.addEventListener('fetch',e=>{
 const r=e.request;if(r.method!=='GET')return;
 const u=new URL(r.url);
 if(u.origin===location.origin){ // 自サイト：ネットワーク優先、圏外ならキャッシュ
  e.respondWith(fetch(r).then(res=>{const cp=res.clone();caches.open(VER).then(c=>c.put(r,cp));return res})
   .catch(()=>caches.match(r,{ignoreSearch:true}).then(m=>m||caches.match('./index.html'))));
 }else if(/(^|\.)(cdnjs\.cloudflare\.com|fonts\.googleapis\.com|fonts\.gstatic\.com)$/.test(u.hostname)){ // ライブラリ・フォント：キャッシュ優先
  e.respondWith(caches.match(r).then(m=>m||fetch(r).then(res=>{const cp=res.clone();caches.open(VER).then(c=>c.put(r,cp));return res})));
 }
});
