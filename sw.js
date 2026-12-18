/**
 * =====================================================================
 * פרויקט: מערכת איסוף חבילות - נריה
 * קובץ: sw.js
 * גרסה: 1.08
 * תאריך עדכון: 18/12/2026
 * תיאור: Service Worker בסיסי ל-PWA ב-GitHub Pages (קאש קבצים סטטיים
 *        ונפילה חכמה לקאש רק כשאין רשת, ללא חסימת בקשות API).
 * =====================================================================
 */
const CACHE_NAME = 'neria-packages-v1.08';
const STATIC_ASSETS = ['./', './index.html', './manifest.json'];

self.addEventListener('install', event => {
  event.waitUntil(
    caches.open(CACHE_NAME).then(cache => cache.addAll(STATIC_ASSETS))
  );
  self.skipWaiting();
});

self.addEventListener('activate', event => {
  event.waitUntil(
    caches.keys().then(keys =>
      Promise.all(keys.filter(k => k !== CACHE_NAME).map(k => caches.delete(k)))
    )
  );
  self.clients.claim();
});

self.addEventListener('fetch', event => {
  if (event.request.method !== 'GET') return;
  event.respondWith(
    fetch(event.request).catch(() => caches.match(event.request))
  );
});
