// Offline-Kopie der App. Online gewinnt immer die neueste Version.
const FILES = ['./', 'index.html', 'style.css?v=26.12.25.8', 'xlsx.js?v=26.12.25.8', 'daten.js?v=26.12.25.8', 'pdf.js?v=26.12.25.8', 'app.js?v=26.12.25.8', 'manifest.webmanifest', 'icon-180.png', 'icon-512.png'];
self.addEventListener('install', (e) => e.waitUntil(caches.open('rg-26.12.25.8').then((c) => c.addAll(FILES))));
self.addEventListener('fetch', (e) => {
  if (e.request.method !== 'GET') return;
  e.respondWith(fetch(e.request.url, { cache: 'no-cache' }).then((r) => { const copy = r.clone(); caches.open('rg-26.12.25.8').then((c) => c.put(e.request, copy)); return r; }).catch(() => caches.match(e.request)));
});
