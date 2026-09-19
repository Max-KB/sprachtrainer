/* ============================================================
   Sprachtrainer — PWA shell (boot.js)
   This public shell carries no course content and no personal data.
   1. registers the service worker (the shell itself works offline)
   2. asks for a Microsoft sign-in (Max's tenant only — the Entra app is single-tenant)
   3. loads the app bundle: the ENCRYPTED copy published next to this shell
      (bundle.enc + manifest.json, AES-256-GCM) is decrypted with the key that
      lives only in OneDrive · Apps/Sprachtrainer/key.json; OneDrive's own
      bundle.gz / bundle.json remain the fallback. Cached in IndexedDB, so later
      starts work offline; newer versions are offered with a reload banner.
   4. keeps progress in the same OneDrive folder
   The app itself never talks to Graph: it only sees window.NW_HOST.
   ============================================================ */
(function(){
  "use strict";
  var CFG={
    clientId:"f169fd17-3011-49db-812e-982c2cb68623",
    tenantId:"ab68f6c8-27b1-4b12-a200-f450b3cd041e",
    scopes:["Files.ReadWrite","User.Read"],
    folder:"Apps/Sprachtrainer",
    shell:"6.2.0",
    siteManifest:"manifest.json",
    siteBundle:"bundle.enc"
  };
  var GRAPH="https://graph.microsoft.com/v1.0/me/drive/root:/"+CFG.folder;
  function say(t){ try{ var el=document.getElementById("splashMsg"); if(el) el.textContent=t; }catch(e){} }
  function splash(html){ var s=document.getElementById("splash"); if(s){ s.style.display=""; var box=s.querySelector(".box"); if(box) box.innerHTML=html; } }

  /* ---------- tiny IndexedDB kv ---------- */
  var DBP=null;
  function idb(){
    if(DBP) return DBP;
    DBP=new Promise(function(res,rej){
      try{
        var r=indexedDB.open("sprachtrainer",1);
        r.onupgradeneeded=function(){ r.result.createObjectStore("kv"); };
        r.onsuccess=function(){ res(r.result); }; r.onerror=function(){ rej(r.error); };
      }catch(e){ rej(e); }
    });
    return DBP;
  }
  function kvGet(k){ return idb().then(function(db){ return new Promise(function(res,rej){ var t=db.transaction("kv","readonly").objectStore("kv").get(k); t.onsuccess=function(){res(t.result);}; t.onerror=function(){rej(t.error);}; }); }).catch(function(){ return undefined; }); }
  function kvSet(k,v){ return idb().then(function(db){ return new Promise(function(res,rej){ var t=db.transaction("kv","readwrite"); t.objectStore("kv").put(v,k); t.oncomplete=function(){res(true);}; t.onerror=function(){rej(t.error);}; }); }).catch(function(){ return false; }); }
  function kvDel(k){ return idb().then(function(db){ return new Promise(function(res){ var t=db.transaction("kv","readwrite"); t.objectStore("kv").delete(k); t.oncomplete=function(){res(true);}; t.onerror=function(){res(false);}; }); }).catch(function(){ return false; }); }

  /* ---------- service worker ---------- */
  if("serviceWorker" in navigator){
    window.addEventListener("load", function(){ navigator.serviceWorker.register("./sw.js").catch(function(){}); });
  }

  /* ---------- Microsoft sign-in + Graph ---------- */
  var pca=null, account=null, status="unavailable", listeners=[];
  function setStatus(s){ if(s!==status){ status=s; listeners.slice().forEach(function(cb){ try{ cb(s); }catch(e){} }); } }
  async function initAuth(){
    if(window.NW_TESTHOOK && localStorage.getItem("nwtest_fake")){ window.NW_TESTHOOK.fakeSignIn(); return; }
    if(!window.msal){ setStatus("unavailable"); return; }
    try{
      pca=new msal.PublicClientApplication({
        auth:{clientId:CFG.clientId, authority:"https://login.microsoftonline.com/"+CFG.tenantId,
              redirectUri:location.origin+location.pathname.replace(/index\.html$/,""), navigateToLoginRequestUrl:false},
        cache:{cacheLocation:"localStorage"},
        system:{allowNativeBroker:false}
      });
      await pca.initialize();
      var res=null; try{ res=await pca.handleRedirectPromise(); }catch(e){ console.warn("redirect", e); }
      account=(res&&res.account)||pca.getActiveAccount()||(pca.getAllAccounts()[0])||null;
      if(account) pca.setActiveAccount(account);
      setStatus(account?"ok":"signin");
    }catch(e){ console.warn("msal init", e); setStatus("error"); }
  }
  async function token(){
    if(!pca) { var e0=new Error("no auth"); e0.code="unavailable"; throw e0; }
    if(!account){ var e1=new Error("sign in"); e1.code="signin"; throw e1; }
    try{
      var r=await pca.acquireTokenSilent({scopes:CFG.scopes, account:account});
      return r.accessToken;
    }catch(e){
      var code=(e&&e.errorCode)||"";
      if((window.msal && e instanceof msal.InteractionRequiredAuthError) || /interaction_required|login_required|consent_required|no_tokens_found|monitor_window_timeout/.test(code)){
        setStatus("signin"); var e2=new Error("sign in"); e2.code="signin"; throw e2;
      }
      throw e;
    }
  }
  function httpErr(r){ var e=new Error("HTTP "+r.status); e.code=r.status===412?"conflict":r.status===404?"notfound":"http"; e.status=r.status; return e; }
  async function gmeta(name){
    var t=await token();
    var r=await fetch(GRAPH+"/"+encodeURIComponent(name)+"?select=id,eTag,size,lastModifiedDateTime,@microsoft.graph.downloadUrl",{headers:{Authorization:"Bearer "+t}, cache:"no-store"});
    if(r.status===404) return null;
    if(!r.ok) throw httpErr(r);
    return r.json();
  }
  async function gdownload(m, name){
    var url=m && m["@microsoft.graph.downloadUrl"];
    if(url){ try{ var r=await fetch(url,{cache:"no-store"}); if(r.ok) return r.text(); }catch(e){} }
    var t=await token();
    var r2=await fetch(GRAPH+"/"+encodeURIComponent(name)+":/content",{headers:{Authorization:"Bearer "+t}, cache:"no-store"});
    if(!r2.ok) throw httpErr(r2);
    return r2.text();
  }
  async function gput(name, text, etag, keepalive){
    var t=await token();
    var h={Authorization:"Bearer "+t, "Content-Type":"application/json"};
    if(etag) h["If-Match"]=etag;
    var r=await fetch(GRAPH+"/"+encodeURIComponent(name)+":/content",{method:"PUT", headers:h, body:text, keepalive:!!keepalive});
    if(!r.ok) throw httpErr(r);
    return r.json();
  }

  var HOST={
    kind:"pwa", debounceMs:6000, pollMs:120000,
    status:function(){ return status; },
    accountName:function(){ return account?(account.username||account.name||""):""; },
    onStatus:function(cb){ listeners.push(cb); },
    signIn:function(){ signIn(); },
    signOut:function(){ if(!pca) return; pca.logoutRedirect({account:account}).catch(function(){}); },
    load:async function(o){
      var m=await gmeta("progress.json");
      if(!m) return {data:null, etag:null};
      if(o && o.etag && m.eTag===o.etag) return null;
      var txt=await gdownload(m,"progress.json");
      var d=null; try{ d=JSON.parse(txt); }catch(e){ d=null; }
      return {data:d, etag:m.eTag};
    },
    save:async function(body,o){
      var j=await gput("progress.json", JSON.stringify(body), o&&o.etag, false);
      setStatus("ok");
      return {etag:j&&j.eTag};
    },
    flush:function(body,o){
      var text=JSON.stringify(body);
      if(text.length>60000) return;   /* keepalive bodies are capped at 64 KB */
      gput("progress.json", text, o&&o.etag, true).catch(function(){});
    },
    checkUpdate:checkUpdate
  };
  window.NW_HOST=HOST;
  function signIn(){ if(!pca) return; pca.loginRedirect({scopes:CFG.scopes, prompt:"select_account"}).catch(function(e){ console.warn(e); say("Anmeldung fehlgeschlagen: "+(e&&e.errorCode||e)); }); }
  /* test hook — only on a local test origin, never on the published site */
  if(/^(localhost|127\.0\.0\.1)$/.test(location.hostname) && /nwtest=1/.test(location.search)){
    window.NW_TESTHOOK={fakeSignIn:function(){ try{ localStorage.setItem("nwtest_fake","1"); }catch(e){} account={username:"test@local", name:"Test"}; pca={acquireTokenSilent:async function(){ return {accessToken:"fake"}; }, loginRedirect:async function(){ window.__loginRedirect=true; }, logoutRedirect:async function(){}}; setStatus("ok"); },
      fakeSignOut:function(){ try{ localStorage.removeItem("nwtest_fake"); }catch(e){} account=null; setStatus("signin"); },
      boot:function(){ return boot(); }};
  }

  /* ---------- the app bundle ---------- */
  function runScript(code, label){
    var s=document.createElement("script"); s.setAttribute("data-bundle",label||""); s.textContent=code; document.body.appendChild(s);
  }
  function validBundle(b){ return b && typeof b==="object" && typeof b.css==="string" && typeof b.body==="string" && typeof b.data==="string" && typeof b.app==="string" && b.version; }
  var CURRENT=null;
  function mount(b){
    CURRENT=b;
    document.title=b.title||"Sprachtrainer";
    var st=document.createElement("style"); st.id="bundleStyle"; st.textContent=b.css; document.head.appendChild(st);
    document.body.innerHTML=b.body;
    if(b.seed) runScript("window.NW_SEED="+b.seed+";", "seed");
    window.NW_BUNDLE={version:b.version, build:b.build||"", shell:CFG.shell};
    runScript(b.data,"data");
    runScript(b.app,"app");
  }
  function showUpdate(v){
    var el=document.getElementById("upd"); if(!el) return;
    el.innerHTML='<span>Neue Version <b>'+String(v).replace(/[<>&]/g,"")+'</b> ist bereit.</span><button class="btn sm" id="updGo">Neu laden</button><button class="btn ghost sm" id="updX">Später</button>';
    el.classList.add("on");
    document.getElementById("updGo").onclick=function(){ location.reload(); };
    document.getElementById("updX").onclick=function(){ el.classList.remove("on"); };
  }
  function newer(a,b){ /* semver-ish compare: a > b ? */
    var pa=String(a).split(".").map(Number), pb=String(b).split(".").map(Number);
    for(var i=0;i<3;i++){ var x=pa[i]||0, y=pb[i]||0; if(x!==y) return x>y; }
    return false;
  }
  async function gdownloadBytes(m, name){
    var url=m && m["@microsoft.graph.downloadUrl"];
    if(url){ try{ var r=await fetch(url,{cache:"no-store"}); if(r.ok) return r.arrayBuffer(); }catch(e){} }
    var t=await token();
    var r2=await fetch(GRAPH+"/"+encodeURIComponent(name)+":/content",{headers:{Authorization:"Bearer "+t}, cache:"no-store"});
    if(!r2.ok) throw httpErr(r2);
    return r2.arrayBuffer();
  }
  async function gunzipText(buf){
    var ds=new DecompressionStream("gzip");
    var stream=new Blob([buf]).stream().pipeThrough(ds);
    return new Response(stream).text();
  }
  /* ---------- the encrypted bundle on this site, the key in OneDrive ---------- */
  var KEY=null;   /* {kid, cryptoKey} */
  function b64bytes(b64){ var bin=atob(b64), u=new Uint8Array(bin.length); for(var i=0;i<bin.length;i++) u[i]=bin.charCodeAt(i); return u; }
  async function kidOf(raw){ var h=await crypto.subtle.digest("SHA-256", raw); return Array.prototype.map.call(new Uint8Array(h).slice(0,4), function(b){ return ("0"+b.toString(16)).slice(-2); }).join(""); }
  async function importKey(rawB64){
    var raw=b64bytes(rawB64); if(raw.length!==32) throw new Error("key length");
    var ck=await crypto.subtle.importKey("raw", raw, {name:"AES-GCM"}, false, ["decrypt"]);
    return {kid:await kidOf(raw), cryptoKey:ck};
  }
  /* memory → IndexedDB → OneDrive; `wantKid` forces a fresh read when the cached key is not the one the manifest names */
  async function getKey(wantKid){
    if(KEY && (!wantKid || KEY.kid===wantKid)) return KEY;
    var cached=await kvGet("key");
    if(cached && cached.k){ try{ var k1=await importKey(cached.k); if(!wantKid || k1.kid===wantKid){ KEY=k1; return KEY; } }catch(e){} }
    var m=await gmeta("key.json"); if(!m) return null;
    var doc=JSON.parse(await gdownload(m,"key.json")); if(!doc || !doc.k) return null;
    var k2=await importKey(doc.k);
    await kvSet("key", {k:doc.k, kid:k2.kid, at:Date.now()});
    KEY=k2; return KEY;
  }
  async function siteManifest(){
    try{
      var r=await fetch("./"+CFG.siteManifest+"?t="+Date.now(), {cache:"no-store"});
      if(!r.ok) return null;
      var man=await r.json(); return (man && man.version && man.file)?man:null;
    }catch(e){ return null; }
  }
  async function decryptBundle(buf, wantKid){
    var u=new Uint8Array(buf);
    if(u.length<4+12+16 || String.fromCharCode(u[0],u[1],u[2],u[3])!=="NWE1") throw new Error("bundle.enc: unexpected format");
    var key=await getKey(wantKid); if(!key){ var e=new Error("no key"); e.code="nokey"; throw e; }
    var iv=u.slice(4,16), body=u.slice(16);
    var plain;
    try{ plain=await crypto.subtle.decrypt({name:"AES-GCM", iv:iv}, key.cryptoKey, body); }
    catch(e1){
      /* a rotated key: read it again from OneDrive once */
      if(!wantKid || key.kid===wantKid){ var e2=new Error("bundle.enc: decrypt failed"); e2.code="decrypt"; throw e2; }
      KEY=null; await kvDel("key"); key=await getKey(wantKid); if(!key) throw e1;
      plain=await crypto.subtle.decrypt({name:"AES-GCM", iv:iv}, key.cryptoKey, body);
    }
    var txt=await gunzipText(plain);
    var b=JSON.parse(txt);
    return validBundle(b)?b:null;
  }
  async function fetchSiteBundle(man){
    if(typeof DecompressionStream!=="function" || !(window.crypto && crypto.subtle)) return null;
    man=man||await siteManifest(); if(!man) return null;
    var r=await fetch("./"+man.file+"?v="+encodeURIComponent(man.version), {cache:"no-store"});
    if(!r.ok) throw new Error("bundle.enc HTTP "+r.status);
    var b=await decryptBundle(await r.arrayBuffer(), man.kid||null);
    if(!b || (man.version && b.version!==man.version)) return null;
    return b;
  }
  async function fetchBundle(){
    /* 1) the encrypted copy next to this shell, unlocked with the OneDrive key */
    try{ var sb=await fetchSiteBundle(null); if(sb) return sb; }
    catch(e){ console.warn("site bundle", e); if(e && e.code==="signin") throw e; }
    /* 2) OneDrive itself — the compressed bundle first (a fifth of the size), the plain one as fallback */
    if(typeof DecompressionStream==="function"){
      try{
        var gm=await gmeta("bundle.gz");
        if(gm){ var txt=await gunzipText(await gdownloadBytes(gm,"bundle.gz")); var bz=JSON.parse(txt); if(validBundle(bz)) return bz; }
      }catch(e){ console.warn("bundle.gz", e); }
    }
    var bm=await gmeta("bundle.json"); if(!bm) return null;
    var b=JSON.parse(await gdownload(bm,"bundle.json"));
    return validBundle(b)?b:null;
  }
  var CHECKING=false;
  async function checkUpdate(){
    if(CHECKING) return null; CHECKING=true;
    try{
      if(status!=="ok" || !navigator.onLine) return null;
      var have=(CURRENT&&CURRENT.version)||"0", b=null;
      /* the site's encrypted copy first */
      var sm=await siteManifest();
      if(sm && newer(sm.version, have)){
        try{ b=await fetchSiteBundle(sm); }catch(e){ console.warn("site update", e); }
      }
      /* then OneDrive (manual drops, the artifact's courier) */
      if(!b){
        var m=await gmeta("manifest.json"); if(!m) return null;
        var man=JSON.parse(await gdownload(m,"manifest.json"));
        if(!man || !man.version || !newer(man.version, have)) return null;
        if(typeof DecompressionStream==="function"){
          try{ var gm=await gmeta("bundle.gz"); if(gm){ var bz=JSON.parse(await gunzipText(await gdownloadBytes(gm,"bundle.gz"))); if(validBundle(bz)) b=bz; } }catch(e){ console.warn("bundle.gz", e); }
        }
        if(!b){ var bm=await gmeta("bundle.json"); if(bm){ var bj=JSON.parse(await gdownload(bm,"bundle.json")); if(validBundle(bj)) b=bj; } }
        if(!b || b.version!==man.version) return null;
      }
      if(!newer(b.version, have)) return null;
      await kvSet("bundle", b);
      showUpdate(b.version);
      return {version:b.version};
    }catch(e){ console.warn("update check", e); return null; }
    finally{ CHECKING=false; }
  }
  function gate(msg){
    splash('<div class="logo">A2</div><h1>Sprachtrainer</h1><p id="splashMsg">'+msg+'</p>'+
      '<button class="sbtn" id="signInBtn">Mit Microsoft anmelden</button>'+
      '<p class="fine">Nur für das Konto von Max Kaplan. Fortschritt und Inhalte liegen in deinem OneDrive.</p>');
    var b=document.getElementById("signInBtn"); if(b) b.onclick=signIn;
  }

  async function boot(){
    say("Lade…");
    await Promise.race([initAuth(), new Promise(function(r){ setTimeout(r, 3500); })]);
    var b=await kvGet("bundle");
    if(!validBundle(b)) b=null;
    if(!account){
      if(b && !navigator.onLine){ /* offline, previously signed in on this device but MSAL could not restore: still let the learner in */ }
      else { gate(b?"Bitte erneut anmelden.":"Einmal anmelden — danach läuft die App auch offline."); return; }
    }
    if(!b){
      say("Lade die App…");
      try{ b=await fetchBundle(); }
      catch(e){ console.warn(e); gate(e&&e.code==="signin"?"Bitte anmelden.":"OneDrive nicht erreichbar. Bitte einmal online öffnen."); return; }
      if(!b){ splash('<div class="logo">A2</div><h1>Sprachtrainer</h1><p>Keine App-Version gefunden — weder hier (verschlüsselt, Schlüssel in OneDrive · Apps/Sprachtrainer/key.json) noch in OneDrive selbst. Bitte einmal online öffnen oder Claude fragen.</p><button class="sbtn" onclick="location.reload()">Neu laden</button>'); return; }
      await kvSet("bundle", b);
    }
    try{ mount(b); }
    catch(e){
      console.error("mount failed", e);
      await kvDel("bundle");
      splash('<div class="logo">A2</div><h1>Sprachtrainer</h1><p>Start fehlgeschlagen: '+String(e&&e.message).replace(/[<>&]/g,"")+'</p><button class="sbtn" onclick="location.reload()">Neu laden</button>');
      return;
    }
    setTimeout(checkUpdate, 4000);
    setInterval(checkUpdate, 30*60*1000);
    document.addEventListener("visibilitychange", function(){ if(!document.hidden) checkUpdate(); });
  }
  boot();
})();
