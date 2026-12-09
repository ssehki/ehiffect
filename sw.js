// No caching on purpose: this service worker only exists so phones offer
// "Add to Home Screen". Every request still goes straight to the network,
// so bookings and the admin's Google Apps Script calls are never stale.
self.addEventListener('install', () => self.skipWaiting());
self.addEventListener('activate', (e) => e.waitUntil(self.clients.claim()));
self.addEventListener('fetch', () => {});
