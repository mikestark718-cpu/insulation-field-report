const CACHE = 'insul-field-report-v4-2';
const ASSETS = [
  './',
  './index.html',
  './xlsx-export.js',
  './manifest.json',
  './icon-192.png',
  './icon-512.png'
];

self.addEventListener('install', function(e){
  e.waitUntil(
    caches.open(CACHE).then(function(cache){
      return cache.addAll(ASSETS);
    }).then(function(){
      return self.skipWaiting();
    })
  );
});

self.addEventListener('activate', function(e){
  e.waitUntil(
    caches.keys().then(function(keys){
      return Promise.all(keys.filter(function(k){ return k !== CACHE; }).map(function(k){ return caches.delete(k); }));
    }).then(function(){
      return self.clients.claim();
    })
  );
});

function isHtmlRequest(req){
  if(req.mode === 'navigate' || req.destination === 'document') return true;
  var path = '';
  try { path = new URL(req.url).pathname; } catch(e){ return false; }
  return path.endsWith('/index.html') || path.endsWith('/');
}

function networkFirst(req){
  return fetch(req).then(function(resp){
    if(resp && resp.ok){
      var copy = resp.clone();
      var copyIndex = resp.clone();
      caches.open(CACHE).then(function(cache){
        cache.put(req, copy);
        cache.put('./index.html', copyIndex);
      });
    }
    return resp;
  }).catch(function(){
    return caches.match(req).then(function(hit){
      return hit || caches.match('./index.html') || caches.match('./');
    });
  });
}

self.addEventListener('fetch', function(e){
  var req = e.request;
  if(req.method !== 'GET') return;
  if(isHtmlRequest(req)){
    e.respondWith(networkFirst(req));
    return;
  }
  e.respondWith(
    caches.match(req).then(function(resp){
      return resp || fetch(req);
    })
  );
});
