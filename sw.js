// Réseau d'abord, copie locale si la connexion manque.
importScripts('config.js'); // donne APP_VERSION : le numéro n'est écrit qu'à cet endroit
const PREFIX = 'umuti-hafi-';
const CACHE = PREFIX + 'v' + APP_VERSION;
const FILES = ['./', 'index.html', 'config.js', 'langues.js', 'jszip.min.js', 'qrcode.min.js', 'tnr-400.woff2', 'tnr-700.woff2', 'formulaire-produits.xlsx', 'manifest.webmanifest', 'icon-192.png', 'icon-512.png', 'icon-maskable-512.png', 'apple-touch-icon.png'];

self.addEventListener('install', e => {
  e.waitUntil(caches.open(CACHE).then(c => c.addAll(FILES.map(f => new Request(f, { cache: 'reload' })))).then(() => self.skipWaiting()));
});
// Ne supprime que ses propres caches : les autres applications du compte partagent le même domaine.
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys()
    .then(k => Promise.all(k.filter(n => n.startsWith(PREFIX) && n !== CACHE).map(n => caches.delete(n))))
    .then(() => self.clients.claim()));
});
self.addEventListener('fetch', e => {
  if (e.request.method !== 'GET' || new URL(e.request.url).origin !== location.origin) return;
  e.respondWith(fetch(e.request, { cache: 'no-cache' }).then(r => {
    if (r.ok) { const copy = r.clone(); e.waitUntil(caches.open(CACHE).then(c => c.put(e.request, copy))); }
    return r;
  }).catch(() => caches.open(CACHE).then(c => c.match(e.request, { ignoreSearch: true }))));
});
