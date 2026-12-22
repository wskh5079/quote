// 여행 견적 — 앱 화면 파일만 보관합니다(견적 자료는 보관하지 않음). 인터넷이 되면 항상 최신 화면을 받아요.
const CACHE = 'quote-v23';
const FILES = ['./', './index.html', './config.js', './terms.js', './qr.js', './app.js', './view-sea.webp', './view-palm.webp', './manifest.webmanifest', './supabase.js', './html2pdf.bundle.min.js', './icon-192.png'];
self.addEventListener('install', e => e.waitUntil(caches.open(CACHE).then(c => c.addAll(FILES)).then(() => self.skipWaiting())));
self.addEventListener('activate', e => e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== CACHE).map(k => caches.delete(k)))).then(() => self.clients.claim())));
self.addEventListener('fetch', e => {
  const u = new URL(e.request.url);
  if (e.request.method !== 'GET' || u.origin !== location.origin || /\.(pdf|apk)$/.test(u.pathname)) return;
  /* 회사 이름으로 설치: manifest.webmanifest?n=회사이름 */
  const n = u.pathname.endsWith('/manifest.webmanifest') && u.searchParams.get('n');
  if (n) { e.respondWith(fetch('./manifest.webmanifest').catch(() => caches.match('./manifest.webmanifest')).then(r => r.json()).then(m => { m.name = m.short_name = String(n).slice(0, 40); return new Response(JSON.stringify(m), { headers: { 'Content-Type': 'application/manifest+json' } }); })); return; }
  e.respondWith(fetch(e.request).then(res => { if (res.ok) { const c = res.clone(); caches.open(CACHE).then(x => x.put(e.request, c)); } return res; })
    .catch(() => caches.match(e.request, { ignoreSearch: true }).then(r => r || caches.match('./index.html'))));
});
