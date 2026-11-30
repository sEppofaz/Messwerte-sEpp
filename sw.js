// Messdaten Service Worker: Netz zuerst (neue Version sofort), ohne Netz aus dem Speicher.
// VERSION bei jedem Deploy wie APP_VERSION in app.js und ?v= in index.html.
const VERSION = '20.1';
const CACHE   = 'messdaten-v' + VERSION;
const SHELL   = ['./', './app.js?v=' + VERSION, './manifest.json', './icon.svg', './icon.png', './apple-touch-icon.png'];

self.addEventListener('install', e => {
  e.waitUntil(caches.open(CACHE).then(c => c.addAll(SHELL.map(u => new Request(u, { cache: 'reload' })))));
  self.skipWaiting();
});

self.addEventListener('activate', e => {
  // Nur eigene Speicher löschen: unter seppofaz.github.io liegen auch andere Apps
  e.waitUntil(caches.keys().then(keys =>
    Promise.all(keys.filter(k => k.startsWith('messdaten-') && k !== CACHE).map(k => caches.delete(k)))));
  self.clients.claim();
});

async function netzZuerst(url, schluessel) {
  const ab = new AbortController();
  const t  = setTimeout(() => ab.abort(), 5000);
  try {
    const r = await fetch(url, { cache: 'no-cache', signal: ab.signal });
    if (r.ok) return r;
    throw new Error('HTTP ' + r.status);
  } catch (err) {
    const hit = await caches.match(schluessel, { cacheName: CACHE });
    if (hit) return hit;
    throw err;
  } finally { clearTimeout(t); }
}

self.addEventListener('fetch', e => {
  const url = new URL(e.request.url);
  if (e.request.method !== 'GET' || url.origin !== location.origin) return;   // Dropbox nie anfassen
  if (e.request.mode === 'navigate') {
    e.respondWith(netzZuerst('./', './'));                                    // ohne ?code=… der Anmeldung
    return;
  }
  e.respondWith(netzZuerst(e.request.url, e.request));
});
