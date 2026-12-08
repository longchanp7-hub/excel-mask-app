// All cached paths are fixed app assets. Never cache user data or arbitrary requests.
const PREFIX="excel-mask-app-static-";
const VERSION=PREFIX+"0.1.5";
const SCOPE=self.registration.scope;
const FILES=["./","./index.html","./manifest.webmanifest","./releases/0.1.5/app.js","./releases/0.1.5/core.js","./releases/0.1.5/excel.js","./releases/0.1.5/reader-worker.js","./releases/0.1.5/csv-encoding.js","./releases/0.1.5/generic.js","./releases/0.1.5/style.css","./releases/0.1.5/icon-192.png","./releases/0.1.5/icon-512.png"];
const urls=FILES.map(p=>new URL(p,SCOPE).href);
self.addEventListener("install",event=>{
 event.waitUntil((async()=>{const cache=await caches.open(VERSION);try{await cache.addAll(urls.map(url=>new Request(url,{cache:"reload",credentials:"same-origin"})))}catch(e){await caches.delete(VERSION);throw e}})());
 // Deliberately no skipWaiting: work in any old client stays on its original release.
});
self.addEventListener("activate",event=>{event.waitUntil((async()=>{for(const key of await caches.keys())if(key.startsWith(PREFIX)&&key!==VERSION)await caches.delete(key)})())});
self.addEventListener("fetch",event=>{
 if(event.request.method!=="GET")return;
 const requestURL=new URL(event.request.url);
 if(requestURL.origin!==new URL(SCOPE).origin)return;
 let target=urls.includes(requestURL.href)?requestURL.href:null;
 if(event.request.mode==="navigate"&&[new URL("./",SCOPE).pathname,new URL("./index.html",SCOPE).pathname].includes(requestURL.pathname))target=new URL("./index.html",SCOPE).href;
 if(target)event.respondWith((async()=>{const cache=await caches.open(VERSION);return await cache.match(target)||new Response("アプリ資材を読み込めません。すべての画面を閉じて開き直してください。",{status:503,headers:{"Content-Type":"text/plain;charset=utf-8"}})})());
});
