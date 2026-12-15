// Service worker: يخلي التطبيق يفتح بسرعة وحتى من غير نت (البيانات نفسها بتتحفظ في التطبيق)
const CACHE = 'vento-ship-v18';
const SHELL = ['./', './index.html', './manifest.json', './icons/icon-192.png', './icons/icon-512.png', './icons/apple-touch-icon.png'];

self.addEventListener('install', e => {
  e.waitUntil(caches.open(CACHE).then(c => c.addAll(SHELL)).then(() => self.skipWaiting()));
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

  // ملفات التطبيق: من النت الأول (عشان التحديثات توصل)، بس لو النت بطيء أكتر من ثانيتين ونص نفتح من الكاش على طول
  if (url.origin === location.origin) {
    // no-store: نتخطى كاش المتصفح (جيت هاب بيخزن الملفات ١٠ دقايق) عشان التحديث يوصل على طول
    const net = fetch(e.request, { cache: 'no-store' }).then(r => {
      if (r.ok) { const copy = r.clone(); caches.open(CACHE).then(c => c.put(e.request, copy)); }
      return r;
    });
    const cached = () => caches.match(e.request).then(r => r || caches.match('./index.html'));
    e.respondWith(new Promise(resolve => {
      let done = false;
      const t = setTimeout(() => cached().then(r => { if (!done && r) { done = true; resolve(r); } }), 2500);
      net.then(r => { if (!done) { done = true; clearTimeout(t); resolve(r); } })
        .catch(() => cached().then(r => { if (!done) { done = true; clearTimeout(t); resolve(r || Response.error()); } }));
    }));
  }
});
