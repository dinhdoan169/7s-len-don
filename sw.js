const CACHE = '7senses-v45';
const ASSETS = ['./', './index.html', './manifest.json', './auth.js', './glass.css', './xmas.css', './xmas.js', './xu-ly.html', './manifest-xuly.json', './icons/icon-192.png', './icons/icon-512.png', './icons/apple-touch-icon.png', './icons/logo-white.png', './icons/xuly-192.png', './icons/xuly-512.png', './icons/xuly-apple-touch.png'];
// Cài đặt không bị hỏng nếu 1 file lỗi (cache từng file riêng).
self.addEventListener('install', e => { e.waitUntil(caches.open(CACHE).then(c => Promise.all(ASSETS.map(a => c.add(a).catch(() => {}))))); self.skipWaiting(); });
self.addEventListener('activate', e => { e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== CACHE).map(k => caches.delete(k))))); self.clients.claim(); });
self.addEventListener('fetch', e => {
  const u = new URL(e.request.url);
  if (e.request.method !== 'GET' || u.origin !== location.origin) return;
  // Ưu tiên mạng; mất mạng thì lấy bản đã lưu; không có bản lưu thì thử tải lại 1 lần nữa (không để trang báo lỗi ERR_FAILED).
  e.respondWith(fetch(e.request).then(r => { if (r.ok) { const c = r.clone(); caches.open(CACHE).then(ca => ca.put(e.request, c)); } return r; })
    .catch(() => caches.match(e.request, { ignoreSearch: e.request.mode === 'navigate' }).then(r => r || fetch(u.href, { cache: 'reload' }))));
});
