/* Sprachtrainer service worker — the shell is always available offline; the app bundle lives in IndexedDB.
   Everything that talks to Microsoft (login, Graph) bypasses the worker. */
var VERSION="shell-6.2.0";
var PRECACHE=["./","./index.html","./boot.js","./msal-browser.min.js","./manifest.webmanifest",
              "./icon-192.png","./icon-512.png","./maskable-512.png","./favicon.svg"];
self.addEventListener("install", function(e){
  e.waitUntil(caches.open(VERSION).then(function(c){ return c.addAll(PRECACHE); }).then(function(){ return self.skipWaiting(); }));
});
self.addEventListener("activate", function(e){
  e.waitUntil(caches.keys().then(function(keys){ return Promise.all(keys.filter(function(k){ return k!==VERSION; }).map(function(k){ return caches.delete(k); })); }).then(function(){ return self.clients.claim(); }));
});
self.addEventListener("fetch", function(e){
  var req=e.request;
  if(req.method!=="GET") return;
  var url=new URL(req.url);
  if(url.origin!==self.location.origin) return;            /* Graph, login: straight to the network */
  /* the encrypted bundle and its manifest are always fetched fresh — never from the cache */
  if(/\/(bundle\.enc|manifest\.json)$/.test(url.pathname)){ e.respondWith(fetch(req)); return; }
  var isShell=/\/(index\.html)?$/.test(url.pathname) || /boot\.js$/.test(url.pathname);
  if(isShell){
    /* network first, so shell fixes arrive; cache when offline */
    e.respondWith(fetch(req).then(function(r){ var copy=r.clone(); caches.open(VERSION).then(function(c){ c.put(req, copy); }); return r; })
      .catch(function(){ return caches.match(req).then(function(r){ return r || caches.match("./index.html"); }); }));
    return;
  }
  e.respondWith(caches.match(req).then(function(r){
    return r || fetch(req).then(function(res){ if(res && res.ok){ var copy=res.clone(); caches.open(VERSION).then(function(c){ c.put(req, copy); }); } return res; });
  }));
});
