/* Sprachtrainer service worker — the shell is always available offline; the app bundle lives in IndexedDB.
   Everything that talks to Microsoft (login, Graph) bypasses the worker. */
var VERSION="shell-7.0.1";
var PRECACHE=["./","./index.html","./boot.js","./msal-browser.min.js","./manifest.webmanifest",
              "./icon-192.png","./icon-512.png","./maskable-512.png","./favicon.svg"];
self.addEventListener("install", function(e){
  e.waitUntil(caches.open(VERSION).then(function(c){ return c.addAll(PRECACHE.map(function(u){ return new Request(u,{cache:"reload"}); })); }).then(function(){ return self.skipWaiting(); }));
});
self.addEventListener("activate", function(e){
  e.waitUntil(caches.keys().then(function(keys){ return Promise.all(keys.filter(function(k){ return k!==VERSION; }).map(function(k){ return caches.delete(k); })); }).then(function(){ return self.clients.claim(); }));
});
function takeShare(req){
  return req.formData().then(function(f){
    var t=String(f.get("text")||f.get("title")||"").slice(0,600); if(!t) return;
    return new Promise(function(res){
      var r=indexedDB.open("sprachtrainer",1);
      r.onupgradeneeded=function(){ r.result.createObjectStore("kv"); };
      r.onerror=function(){ res(); };
      r.onsuccess=function(){ var db=r.result, tx=db.transaction("kv","readwrite"); tx.objectStore("kv").put(t,"shared"); tx.oncomplete=tx.onerror=function(){ db.close(); res(); }; };
    });
  }).catch(function(){}).then(function(){ return Response.redirect("./?go=shared",303); });
}
self.addEventListener("fetch", function(e){
  var req=e.request, url=new URL(req.url);
  /* text shared from another app: kept on this device, picked up by the app, sent nowhere */
  if(req.method==="POST" && url.origin===self.location.origin && /\/share$/.test(url.pathname)){ e.respondWith(takeShare(req)); return; }
  if(req.method!=="GET") return;
  if(url.origin!==self.location.origin) return;            /* Graph, login: straight to the network */
  /* the encrypted bundle, the audio packs and their manifest are always fetched fresh: the app keeps its own copies in IndexedDB */
  if(/\/(bundle\.enc|audio-[a-z0-9-]+\.enc|manifest\.json)$/.test(url.pathname)){ e.respondWith(fetch(req)); return; }
  var isShell=/\/(index\.html)?$/.test(url.pathname) || /boot\.js$/.test(url.pathname);
  if(isShell){
    /* network first, so shell fixes arrive; cache when offline */
    /* past the browser's own ten-minute cache */
    e.respondWith(fetch(new Request(req.url,{cache:"no-cache",credentials:"same-origin"})).then(function(r){ var copy=r.clone(); if(r.ok && !url.search) caches.open(VERSION).then(function(c){ c.put(req, copy); }); return r; })
      .catch(function(){ return caches.match(req,{ignoreSearch:true}).then(function(r){ return r || caches.match("./index.html"); }); }));
    return;
  }
  e.respondWith(caches.match(req).then(function(r){
    return r || fetch(req).then(function(res){ if(res && res.ok){ var copy=res.clone(); caches.open(VERSION).then(function(c){ c.put(req, copy); }); } return res; });
  }));
});
