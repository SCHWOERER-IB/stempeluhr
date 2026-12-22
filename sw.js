// App-Hülle offline vorhalten; Anfragen an Microsoft gehen immer ins Netz
const V = 'stempeluhr-v10';
const DATEIEN = ['./', 'index.html', 'app.js?v=9', 'msal-browser.min.js?v=4.30.0', 'manifest.webmanifest', 'icon-192.png', 'icon-512.png', 'icon-180.png'];
self.addEventListener('install', e => e.waitUntil(caches.open(V).then(c => c.addAll(DATEIEN)).then(() => self.skipWaiting())));
self.addEventListener('activate', e => e.waitUntil(caches.keys().then(k => Promise.all(k.filter(x => x !== V).map(x => caches.delete(x)))).then(() => self.clients.claim())));
self.addEventListener('fetch', e => {
  const u = new URL(e.request.url);
  if (e.request.method !== 'GET' || u.origin !== location.origin) return;
  // Netz zuerst (Updates kommen sofort an), sonst Cache
  e.respondWith(fetch(e.request, {cache: 'no-cache'}).then(r => {const k = r.clone(); caches.open(V).then(c => c.put(e.request, k)); return r}).catch(() => caches.match(e.request, {ignoreSearch: true}).then(r => r || caches.match('index.html'))));
});
