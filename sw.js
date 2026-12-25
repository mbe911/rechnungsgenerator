// Offline-Kopie der App. Online gewinnt immer die neueste Version.
const FILES = ['./', 'index.html', 'style.css', 'xlsx.js', 'daten.js', 'pdf.js', 'app.js', 'manifest.webmanifest', 'icon-180.png', 'icon-512.png'];
self.addEventListener('install', (e) => e.waitUntil(caches.open('rg-1').then((c) => c.addAll(FILES))));
self.addEventListener('fetch', (e) => {
  if (e.request.method !== 'GET') return;
  e.respondWith(fetch(e.request).then((r) => { const copy = r.clone(); caches.open('rg-1').then((c) => c.put(e.request, copy)); return r; }).catch(() => caches.match(e.request)));
});
