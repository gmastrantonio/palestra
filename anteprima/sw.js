// Service worker: l'app funziona offline.
// A ogni pubblicazione aumentare CACHE qui e VERSION in js/app.js (stesso numero).
// Strategia "stale-while-revalidate": risponde subito dalla cache e, se c'è rete,
// aggiorna la cache in background (al successivo avvio vedi la versione nuova).
const CACHE = 'palestra-anteprima-v23';
const ASSETS = [
  './',
  './index.html',
  './styles.css',
  './fonts/archivo.woff2',
  './manifest.webmanifest',
  './js/db.js',
  './js/demo.js',
  './js/excel.js',
  './js/coach.js',
  './js/chart.js',
  './js/plates.js',
  './js/combo.js',
  './js/app.js',
  './vendor/xlsx.full.min.js',
  './vendor/fflate.min.js',
  './icons/icon-192.png',
  './icons/icon-512.png',
  './icons/icon-maskable-512.png',
  './icons/apple-touch-icon.png',
];

self.addEventListener('install', (e) => {
  e.waitUntil(caches.open(CACHE).then((c) =>
    // 'reload': GitHub Pages lascia i file 10 minuti nella cache del browser; senza, la versione nuova
    // si installerebbe con i file vecchi
    c.addAll(ASSETS.map((u) => new Request(u, { cache: 'reload' })))).then(() => self.skipWaiting()));
});

self.addEventListener('activate', (e) => {
  e.waitUntil(
    caches.keys()
      .then((keys) => Promise.all(keys.filter((k) => k.startsWith('palestra-anteprima') && k !== CACHE).map((k) => caches.delete(k))))
      .then(() => self.clients.claim())
  );
});

self.addEventListener('fetch', (e) => {
  const req = e.request;
  const url = new URL(req.url);
  if (req.method !== 'GET' || url.origin !== location.origin) return;
  // le pagine dell'anteprima hanno il loro service worker
  if (url.pathname.startsWith(new URL('./anteprima/', self.registration.scope).pathname)) return;
  e.respondWith(
    caches.open(CACHE).then(async (cache) => {
      const key = req.mode === 'navigate' ? './index.html' : req;
      const cached = await cache.match(key, { ignoreSearch: true });
      const network = fetch(req.mode === 'navigate' ? req.url : req, { cache: 'no-cache' })
        .then((res) => { if (res.ok) cache.put(key, res.clone()); return res; })
        .catch(() => cached);
      return cached || network;
    })
  );
});
