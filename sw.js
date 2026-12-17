/* Service worker: Proyectos Baja Care Supplies (multiproyectos v2).
   Sube CACHE_NAME cuando cambien los archivos de la app. */
var CACHE_NAME = "bcs-proyectos-v5";
var SHELL = ["/","/index.html","/manifest.json","/logo.jpg","/icon-192.jpg","/icon-512.jpg","/apple-touch-icon.jpg","/favicon-64.jpg"];
self.addEventListener("install",function(e){e.waitUntil(caches.open(CACHE_NAME).then(function(c){return c.addAll(SHELL);}).then(function(){return self.skipWaiting();}));});
self.addEventListener("activate",function(e){e.waitUntil(caches.keys().then(function(keys){return Promise.all(keys.filter(function(k){return k!==CACHE_NAME;}).map(function(k){return caches.delete(k);}));}).then(function(){return self.clients.claim();}));});
self.addEventListener("fetch",function(e){
  if(e.request.method!=="GET")return;
  var url=new URL(e.request.url);
  if(url.origin!==self.location.origin)return;
  /* Network-first para el HTML: siempre la versión más nueva si hay red. */
  e.respondWith(fetch(e.request).then(function(res){
    var copy=res.clone();
    caches.open(CACHE_NAME).then(function(c){c.put(e.request,copy);});
    return res;
  }).catch(function(){return caches.match(e.request);}));
});
