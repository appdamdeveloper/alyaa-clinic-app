/* Service worker: makes the app installable + receives FCM push in the background.
   Firebase config comes from the registration URL (?c=...), set by index.html CONFIG.FIREBASE. */
self.addEventListener('install', () => self.skipWaiting());
self.addEventListener('activate', e => e.waitUntil(self.clients.claim()));
self.addEventListener('fetch', () => {});            // network pass-through (no offline cache, so updates are never stale)
try {
  const c = new URL(self.location.href).searchParams.get('c');
  if (c) {
    importScripts('https://www.gstatic.com/firebasejs/10.12.2/firebase-app-compat.js', 'https://www.gstatic.com/firebasejs/10.12.2/firebase-messaging-compat.js');
    firebase.initializeApp(JSON.parse(c));
    firebase.messaging();                            // shows notification-type messages itself and opens fcm_options.link on click
  }
} catch (e) {}
