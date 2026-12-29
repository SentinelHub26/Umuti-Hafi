// L'application a déménagé sur https://umuti-hafi.pages.dev/ : ce fichier efface l'ancienne copie gardée sur l'appareil, puis se retire.
const PREFIX = 'pharma-demo-';
self.addEventListener('install', () => self.skipWaiting());
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys()
    .then(k => Promise.all(k.filter(n => n.startsWith(PREFIX)).map(n => caches.delete(n))))
    .then(() => self.registration.unregister()));
});
