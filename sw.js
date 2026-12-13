const VERSION=2;
const CACHE_PREFIX='navolta-planer-gl-shell-v';
const CACHE=CACHE_PREFIX+VERSION;
const SCOPE=self.registration.scope;
const SHELL=['./','./style.css?v=2','./config.js?v=1','./app.js?v=2','./connection.js?v=1','./buckets.js','./remarks.js','./attachments.js',
  './schedule.js','./report.js','./logo.png','./report-logo.jpg','./icon-192.png','./icon-512.png',
  './manifest.webmanifest?v=1','./vendor/msal-browser.min.js','./hilfe/anmeldung.webp','./hilfe/aufgaben.webp',
  './hilfe/dateien.webp','./hilfe/bemerkung.webp','./hilfe/buckets.webp','./hilfe/gantt.webp'];
const CACHE_URLS=new Set(SHELL.map(file=>new URL(file,SCOPE).href));
const DB_NAME='navolta-planer-gl-meldungen';
const KEEP_DAYS=30;
let database;

function openDatabase() {
  database ||= new Promise((resolve,reject)=>{
    const request=indexedDB.open(DB_NAME,1);
    request.onupgradeneeded=()=>request.result.createObjectStore('events',{keyPath:'id'});
    request.onsuccess=()=>resolve(request.result);
    request.onerror=()=>reject(request.error);
  }).catch(error=>{database=null;throw error;});
  return database;
}
async function notificationState({incoming, markRead=false}={}) {
  const db=await openDatabase();
  return new Promise((resolve,reject)=>{
    const transaction=db.transaction('events',incoming||markRead?'readwrite':'readonly');
    const events=transaction.objectStore('events');
    const request=events.getAll();
    let state={items:[],count:0};
    request.onsuccess=()=>{
      let items=request.result;
      if(incoming) {
        const boundary=Date.now()-KEEP_DAYS*86400000;
        for(const expired of items.filter(item=>item.at<boundary)) events.delete(expired.id);
        items=items.filter(item=>item.at>=boundary);
        if(!items.some(item=>item.id===incoming.id)) {
          events.add(incoming);
          items.push(incoming);
        }
      }
      const cleared=[];
      if(markRead) {
        for(const item of items.filter(entry=>entry.unread)) {
          item.unread=false;
          events.put(item);
          cleared.push(item.id);
        }
      }
      const unread=items.filter(item=>item.unread).sort((a,b)=>b.at-a.at);
      state={count:unread.length,items:unread.slice(0,100),cleared};
    };
    transaction.oncomplete=()=>resolve(state);
    transaction.onerror=()=>reject(transaction.error);
    transaction.onabort=()=>reject(transaction.error);
  });
}
async function updateBadge(state) {
  try {
    if(state.count) await navigator.setAppBadge?.(state.count);
    else await navigator.clearAppBadge?.();
  } catch { /* The app still shows its own counter. */ }
  const windows=await clients.matchAll({type:'window'});
  for(const window of windows) window.postMessage({type:'notifications:update',state});
}

self.addEventListener('install',event=>event.waitUntil((async()=>{
  const cache=await caches.open(CACHE);
  await cache.addAll([...CACHE_URLS].map(url=>new Request(url,{cache:'reload'})));
  const index=await cache.match(SCOPE);
  if(!index||!(await index.text()).includes('name="navolta-release" content="'+VERSION+'"')) {
    await caches.delete(CACHE);
    throw new Error('The matching release has not reached GitHub Pages yet');
  }
  await self.skipWaiting();
})()));
self.addEventListener('activate',event=>{
  event.waitUntil(caches.keys().then(keys=>Promise.all(keys.filter(key=>key.startsWith(CACHE_PREFIX)&&key!==CACHE).map(key=>caches.delete(key)))).then(()=>clients.claim()));
});
self.addEventListener('fetch',event=>{
  if(event.request.method!=='GET') return;
  const url=new URL(event.request.url);
  const root=new URL(SCOPE);
  const navigation=event.request.mode==='navigate'&&url.origin===root.origin&&
    (url.pathname===root.pathname||url.pathname===root.pathname+'index.html');
  if(!navigation&&!CACHE_URLS.has(url.href)) return;
  // The same shell serves all entry links. Never cache the request URL or sign-in parameters.
  event.respondWith(caches.open(CACHE).then(async cache=>
    (await cache.match(navigation?SCOPE:url.href))||fetch(event.request)));
});
self.addEventListener('message',event=>{
  if(event.data?.type==='app:version') {
    event.ports[0]?.postMessage({version:VERSION});
    return;
  }
  const markRead=event.data?.type==='notifications:clear';
  if(!markRead&&event.data?.type!=='notifications:read') return;
  if(!event.ports[0]) return;
  event.waitUntil(notificationState({markRead}).then(async ({cleared,...state})=>{
    if(markRead) {
      const tags=new Set(cleared);
      await Promise.allSettled([
        updateBadge(state),
        self.registration.getNotifications().then(notifications=>{
          for(const notification of notifications) {
            if(tags.has(notification.tag)) notification.close();
          }
        })
      ]);
    }
    event.ports[0].postMessage(state);
  }).catch(()=>event.ports[0].postMessage({items:[],count:0})));
});
self.addEventListener('push',event=>{
  let data={};
  try { data=event.data?.json()||{}; } catch { /* Use the generic notification text. */ }
  const id=typeof data.event==='string'&&data.event.length<=100?data.event:crypto.randomUUID();
  const test=data.test===true;
  const options={
    body:test?'Push ist auf diesem Gerät aktiv.':'Eine Aufgabe im gemeinsamen Planner wurde abgeschlossen.',
    icon:new URL('./icon-192.png',SCOPE).href,
    data:{event:id},
    tag:id,
    renotify:false
  };
  event.waitUntil(Promise.all([
    self.registration.showNotification('Navolta Planer GL',options),
    notificationState({incoming:{id,test,at:Date.now(),unread:true}}).then(updateBadge).catch(()=>{})
  ]));
});
self.addEventListener('notificationclick',event=>{
  event.notification.close();
  event.waitUntil((async()=>{
    const target=new URL('./?app=navolta-planer-gl&meldungen=1',SCOPE).href;
    const windows=await clients.matchAll({type:'window',includeUncontrolled:true});
    const existing=windows.find(window=>window.url.startsWith(SCOPE));
    if(existing) {
      await existing.focus();
      existing.postMessage({type:'notifications:open'});
      return;
    }
    await clients.openWindow(target);
  })());
});
