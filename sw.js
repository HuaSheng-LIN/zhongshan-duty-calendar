// 讓加到主畫面後沒網路也能打開。個人標記存在 localStorage，不經過這裡。
const C='zs-duty-cal-v20';
const FILES=['./','index.html','manifest.webmanifest','icon-180.png','icon-192.png','icon-512.png'];
self.addEventListener('install',e=>e.waitUntil(caches.open(C).then(c=>c.addAll(FILES)).then(()=>self.skipWaiting())));
self.addEventListener('activate',e=>e.waitUntil(caches.keys().then(ks=>Promise.all(ks.filter(k=>k!==C).map(k=>caches.delete(k)))).then(()=>self.clients.claim())));
self.addEventListener('fetch',e=>{
  const u=new URL(e.request.url);
  if(e.request.method!=='GET'||u.origin!==location.origin)return; // 勤務表資料走網路
  e.respondWith(fetch(e.request).then(r=>{const cp=r.clone();caches.open(C).then(c=>c.put(e.request,cp));return r}).catch(()=>caches.match(e.request)));
});

// 勤務表更動通知（Apps Script 經 Firebase 送來）
self.addEventListener('push',e=>{
  let j={};try{j=e.data?e.data.json():{}}catch(x){}
  const d=j.data||j.notification||j;
  e.waitUntil(Promise.all([
    self.registration.showNotification(d.title||'勤務表有更動',{body:d.body||'',icon:'icon-192.png',badge:'icon-192.png',tag:'duty',renotify:true,data:{url:d.url||'./'}}),
    clients.matchAll({type:'window',includeUncontrolled:true}).then(ws=>ws.forEach(w=>w.postMessage({push:1}))).catch(()=>{}) // App 開著時讓鈴鐺更新
  ]));
});
self.addEventListener('notificationclick',e=>{
  e.notification.close();
  const url=new URL((e.notification.data&&e.notification.data.url)||'./',self.registration.scope);
  const day=url.hash.slice(1);
  e.waitUntil(clients.matchAll({type:'window',includeUncontrolled:true}).then(ws=>{
    for(const w of ws){if('focus' in w){if(day)w.postMessage({day});return w.focus()}}
    return clients.openWindow(url.href);
  }));
});
