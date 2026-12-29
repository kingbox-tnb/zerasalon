// ZeraSalon Service Worker — Siêu nhẹ, tối ưu cho máy tính & điện thoại cấu hình yếu
const CACHE_NAME = 'zerasalon-pwa-v5';
const CORE_ASSETS = [
  '/',
  '/index.html',
  '/quanly.html',
  '/nhanvien.html',
  '/styles.css',
  '/logo.svg',
  '/logo-staff.svg',
  '/icon-192.png',
  '/icon-512.png',
  '/apple-touch-icon.png',
  '/icon-staff-192.png',
  '/icon-staff-512.png',
  '/apple-touch-icon-staff.png',
  '/manifest.json',
  '/manifest-staff.json',
  '/data.js',
  '/supabase-config.js',
  '/security.js',
  '/pwa-install.js',
  '/app.js',
  '/staff-app.js',
];

self.addEventListener('install', (event) => {
  event.waitUntil(
    caches.open(CACHE_NAME).then((cache) => cache.addAll(CORE_ASSETS).catch(() => {}))
  );
  self.skipWaiting();
});

self.addEventListener('activate', (event) => {
  event.waitUntil(
    caches.keys().then((keys) =>
      Promise.all(keys.filter((k) => k !== CACHE_NAME).map((k) => caches.delete(k)))
    )
  );
  self.clients.claim();
});

self.addEventListener('fetch', (event) => {
  const req = event.request;
  if (req.method !== 'GET') return;
  const url = new URL(req.url);

  // Không bao giờ cache API động (Supabase, Webhook, QR ngân hàng)
  if (
    url.hostname.includes('supabase.co') ||
    url.hostname.includes('sepay.vn') ||
    url.pathname.startsWith('/api/')
  ) {
    return;
  }

  // Chỉ cache tài nguyên cùng tên miền
  if (url.origin !== self.location.origin) return;

  // Network-first: ưu tiên bản mới nhất, tự lấy từ cache nếu mạng yếu/offline
  event.respondWith(
    fetch(req)
      .then((res) => {
        if (res && res.status === 200 && res.type === 'basic') {
          const clone = res.clone();
          caches.open(CACHE_NAME).then((cache) => cache.put(req, clone)).catch(() => {});
        }
        return res;
      })
      .catch(() => caches.match(req))
  );
});
