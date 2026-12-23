// Service worker : l'appli s'ouvre vite et fonctionne même avec un réseau faible.
// Stratégie « réseau d'abord » : on prend toujours la dernière version en ligne, la copie locale ne sert qu'en secours.
const APP_ID = 'pediatrie'; // le même que dans index.html
const CACHE = 'planning-' + APP_ID + '-v1';
self.addEventListener('install', e => self.skipWaiting());
self.addEventListener('activate', e => e.waitUntil(
  caches.keys().then(ks => Promise.all(ks.filter(k => k.startsWith('planning-' + APP_ID + '-') && k !== CACHE).map(k => caches.delete(k)))).then(() => self.clients.claim())
));
self.addEventListener('fetch', e => {
  const req = e.request, url = new URL(req.url);
  if (req.method !== 'GET' || url.origin !== location.origin) return; // les appels au serveur Google ne passent pas par ici
  e.respondWith(fetch(req).then(r => {
    if (r.ok) { const copie = r.clone(); caches.open(CACHE).then(c => c.put(req, copie)); }
    return r;
  }).catch(() => caches.open(CACHE).then(c => c.match(req)).then(r => r || caches.open(CACHE).then(c => c.match('./')))));
});
