/* DMS+ service worker: app shell works offline. Bump VERSION on every release so devices refresh. */
const VERSION = 'dmsplus-v1';
const SHELL = ['./', 'index.html', 'config.js', 'api.js', 'exports.js', 'library.json', 'logo.txt', 'manifest.webmanifest', 'fonts/fonts.css',
  'fonts/outfit-latin-500-normal.woff2', 'fonts/outfit-latin-600-normal.woff2', 'fonts/outfit-latin-700-normal.woff2', 'fonts/inter-latin-400-normal.woff2', 'fonts/inter-latin-500-normal.woff2', 'fonts/inter-latin-600-normal.woff2',
  'icons/icon-192.png', 'icons/icon-512.png', 'lib/exceljs.min.js', 'lib/jszip.min.js', 'lib/jspdf.umd.min.js', 'lib/jspdf.plugin.autotable.min.js', 'lib/pdf.min.js', 'lib/pdf.worker.min.js'];
self.addEventListener('install', e => { e.waitUntil(caches.open(VERSION).then(c => c.addAll(SHELL)).then(() => self.skipWaiting())); });
self.addEventListener('activate', e => { e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== VERSION).map(k => caches.delete(k)))).then(() => self.clients.claim())); });
self.addEventListener('fetch', e => {
  const r = e.request; if (r.method !== 'GET' || new URL(r.url).origin !== location.origin) return;   // API calls (script.google.com) are never cached
  e.respondWith(caches.open(VERSION).then(async c => {
    const hit = await c.match(r, { ignoreSearch: true });
    const net = fetch(r).then(res => { if (res && res.ok) c.put(r, res.clone()); return res; }).catch(() => null);
    return hit || (await net) || (r.mode === 'navigate' ? c.match('index.html') : Response.error());
  }));
});
