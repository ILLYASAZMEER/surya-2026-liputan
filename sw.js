/* Service worker — Jadual Liputan SURYA 2026 (app web).
   Halaman: rangkaian dahulu (sentiasa versi terkini bila ada internet), salinan simpanan bila luar talian.
   Gambar & ikon: simpanan dahulu. API Apps Script tidak disimpan oleh service worker. */
const VER = '6ada487d00';
const SHELL = 'surya26-shell-' + VER, ASSETS = 'surya26-assets-v1';
const CORE = ['./', 'index.html', 'manifest.webmanifest', 'surya-logo.webp', 'icon-192.png', 'icon-512.png', 'apple-touch-icon.png', 'favicon-32.png'];
const MASKOT = ["maskot/badminton-belang.webp", "maskot/badminton-mimi.webp", "maskot/bola-jaring-belang.webp", "maskot/bola-jaring-mimi.webp", "maskot/bola-sepak-belang.webp", "maskot/bola-sepak-mimi.webp", "maskot/bola-tampar-belang.webp", "maskot/bola-tampar-mimi.webp", "maskot/dart-belang.webp", "maskot/dart-mimi.webp", "maskot/esport-belang.webp", "maskot/esport-mimi.webp", "maskot/golf-belang.webp", "maskot/golf-mimi.webp", "maskot/majlis-belang.webp", "maskot/majlis-mimi.webp", "maskot/pickleball-belang.webp", "maskot/pickleball-mimi.webp", "maskot/ping-pong-belang.webp", "maskot/ping-pong-mimi.webp", "maskot/tenpin-belang.webp", "maskot/tenpin-mimi.webp"];
self.addEventListener('install', e => {
  e.waitUntil(Promise.all([
    caches.open(SHELL).then(c => c.addAll(CORE)),
    caches.open(ASSETS).then(c => Promise.all(MASKOT.map(u => c.match(u).then(hit => hit || c.add(u).catch(() => {})))))
  ]).then(() => self.skipWaiting()));
});
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k.startsWith('surya26-shell-') && k !== SHELL).map(k => caches.delete(k)))).then(() => self.clients.claim()));
});
const timeout = (p, ms) => Promise.race([p, new Promise((_, rej) => setTimeout(() => rej(new Error('timeout')), ms))]);
self.addEventListener('fetch', e => {
  const req = e.request;
  if (req.method !== 'GET') return;
  const url = new URL(req.url);
  if (url.hostname.endsWith('script.google.com') || url.hostname.endsWith('googleusercontent.com')) return; /* API: terus ke rangkaian */
  if (req.mode === 'navigate' || (url.origin === location.origin && /\/(index\.html)?$/.test(url.pathname))) {
    /* no-cache: sentiasa semak versi terkini dengan pelayan (bukan salinan lama cache pelayar) */
    e.respondWith(timeout(fetch(req.url, {cache: 'no-cache', credentials: 'same-origin'}), 6000).then(res => {
      if (res.ok) { const cp = res.clone(); caches.open(SHELL).then(c => c.put('index.html', cp)); }
      return res;
    }).catch(() => caches.match('index.html', {ignoreSearch: true}).then(r => r || caches.match('./'))));
    return;
  }
  if (url.origin === location.origin || url.hostname === 'fonts.gstatic.com' || url.hostname === 'fonts.googleapis.com') {
    e.respondWith(caches.match(req).then(hit => {
      const immut = /\.(webp|png|woff2?)$/.test(url.pathname) || url.hostname === 'fonts.gstatic.com';
      if (hit && immut) return hit;
      const net = fetch(req).then(res => {
        if (res.ok || res.type === 'opaque') { const cp = res.clone(); caches.open(ASSETS).then(c => c.put(req, cp)); }
        return res;
      });
      if (hit) { net.catch(() => {}); return hit; } /* guna salinan, kemas kini di belakang */
      return net;
    }));
  }
});
