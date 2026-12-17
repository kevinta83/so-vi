/* Sổ ví: service worker, build 1797501854. Tạo bởi build-repo.py, đừng sửa tay. */
const B='1797501854',SHELL='sovi-shell-'+B,ASSET='sovi-asset-v1',FONT='sovi-font-v1';
const SCOPE=new URL(self.registration.scope),HOME=SCOPE.href;
self.addEventListener('install',e=>{self.skipWaiting();e.waitUntil(caches.open(SHELL).then(c=>c.addAll([new Request(HOME,{cache:'reload'}),new Request(HOME+'apple-touch-icon.png',{cache:'reload'})])).catch(()=>{}));});
self.addEventListener('activate',e=>{e.waitUntil(caches.keys().then(ks=>Promise.all(ks.filter(k=>k.indexOf('sovi-shell-')===0&&k!==SHELL).map(k=>caches.delete(k)))).then(()=>self.clients.claim()));});
self.addEventListener('fetch',e=>{const r=e.request;if(r.method!=='GET')return;let u;try{u=new URL(r.url);}catch(x){return;}
  if(u.origin!==SCOPE.origin){if(/^fonts\.(googleapis|gstatic)\.com$/.test(u.hostname))e.respondWith(swr(e,r));return;}
  if(u.pathname.indexOf(SCOPE.pathname)!==0)return;const rel=u.pathname.slice(SCOPE.pathname.length);
  if(rel==='version.json'||rel==='sw.js')return;
  if(rel===''||rel==='index.html'){e.respondWith(u.searchParams.has('nc')?fresh():shell(e));return;}
  if(rel.indexOf('img/')===0){e.respondWith(cacheFirst(r,ASSET));return;}
  if(rel.indexOf('ocr/')===0||rel==='apple-touch-icon.png'){e.respondWith(cacheFirst(r,SHELL));return;}
});
/* trang app: trả bản đã lưu ngay, tải bản mới ở nền cho lần mở sau */
async function shell(e){const c=await caches.open(SHELL),hit=await c.match(HOME);
  const net=fetch(HOME,{cache:'no-cache'}).then(res=>res.ok&&res.status===200?c.put(HOME,res.clone()).then(()=>res):res);
  if(hit){e.waitUntil(net.catch(()=>{}));return hit;}
  try{return await net;}catch(x){return new Response('<meta name="viewport" content="width=device-width"><p style="font:16px system-ui;padding:24px">Không có mạng. Mở lại app khi có mạng.</p>',{status:503,headers:{'Content-Type':'text/html; charset=utf-8'}});}}
/* app báo có bản mới: tải mới, lưu lại, rồi app tự mở lại */
async function fresh(){const res=await fetch(HOME,{cache:'reload'});if(res.ok&&res.status===200){const c=await caches.open(SHELL);await c.put(HOME,res.clone());}return res;}
async function cacheFirst(r,name){const c=await caches.open(name),hit=await c.match(r);if(hit)return hit;const res=await fetch(r);if(res.ok)c.put(r,res.clone());return res;}
async function swr(e,r){const c=await caches.open(FONT),hit=await c.match(r);
  const net=fetch(r).then(res=>{if(res.ok||res.type==='opaque')c.put(r,res.clone());return res;});
  if(hit){e.waitUntil(net.catch(()=>{}));return hit;}return net.catch(()=>Response.error());}
