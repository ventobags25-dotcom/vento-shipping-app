// Service worker: يخلي التطبيق يفتح بسرعة وحتى من غير نت (البيانات نفسها بتتحفظ في التطبيق)
const CACHE = 'vento-ship-v18';
const SHELL = ['./', './index.html', './manifest.json', './icons/icon-192.png', './icons/icon-512.png', './icons/apple-touch-icon.png'];

self.addEventListener('install', e => {
  e.waitUntil(caches.open(CACHE).then(c => c.addAll(SHELL.map(u => new Request(u, { cache: 'reload' })))).then(() => self.skipWaiting()));
});

self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(keys => Promise.all(keys.filter(k => k !== CACHE).map(k => caches.delete(k)))).then(() => self.clients.claim()));
});

self.addEventListener('fetch', e => {
  const url = new URL(e.request.url);
  if (e.request.method !== 'GET') return;
  // بيانات الشيت: دايماً من النت (مش من الكاش)
  if (url.hostname.endsWith('google.com') || url.hostname.endsWith('googleusercontent.com')) return;

  // الخطوط: من الكاش وتتحدث في الخلفية
  if (url.hostname.includes('fonts.g')) {
    e.respondWith(caches.open(CACHE).then(async c => {
      const hit = await c.match(e.request);
      const net = fetch(e.request).then(r => { if (r.ok || r.type === 'opaque') c.put(e.request, r.clone()); return r; }).catch(() => hit);
      return hit || net;
    }));
    return;
  }

  // ملفات التطبيق: تفتح على طول من الموبايل، والنسخة الجديدة بتتجاب في الخلفية للمرة الجاية
  // (ولما ننشر تحديث، الـ service worker الجديد بيخلي الصفحة تعمل ريفريش لوحدها)
  if (url.origin === location.origin && !url.pathname.includes('/stock/')) {
    e.respondWith(caches.open(CACHE).then(async c => {
      const key = e.request;
      const hit = await c.match(key, { ignoreSearch: e.request.mode === 'navigate' });
      const net = fetch(e.request, { cache: 'no-store' }).then(r => { if (r.ok) c.put(key, r.clone()); return r; });
      if (hit) { e.waitUntil(net.catch(() => {})); return hit; }
      return net.catch(() => Response.error());
    }));
  }
});
