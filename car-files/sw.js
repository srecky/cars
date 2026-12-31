/* Service worker: offline app shell + cached OCR/barcode engines. Graph/login requests are never touched. */
const VERSION = 'v5';
const SHELL_CACHE = 'cf-shell-' + VERSION;
const VENDOR_CACHE = 'cf-vendor-' + VERSION;
const SHELL = ['./', 'index.html', 'app.js', 'i18n.js', 'styles.css', 'manifest.webmanifest', 'redirect.html', 'config.jsonc',
  'icons/icon-192.png', 'icons/icon-512.png', 'icons/apple-touch-icon.png',
  'vendor/msal-browser.min.js', 'vendor/msal-redirect-bridge.min.js'];
// heavy engines, cached once after first online start (needed for offline OCR / scanning)
const VENDOR = ['vendor/zxing/zxing-reader.js', 'vendor/zxing/zxing_reader.wasm',
  'vendor/tesseract/tesseract.min.js', 'vendor/tesseract/worker.min.js', 'vendor/tesseract/eng.traineddata.gz',
  'vendor/tesseract/tesseract-core-lstm.wasm.js', 'vendor/tesseract/tesseract-core-simd-lstm.wasm.js', 'vendor/tesseract/tesseract-core-relaxedsimd-lstm.wasm.js'];

self.addEventListener('install', e => {
  e.waitUntil(caches.open(SHELL_CACHE).then(c => c.addAll(SHELL)).then(() => self.skipWaiting()));
});
self.addEventListener('activate', e => {
  e.waitUntil((async () => {
    for (const k of await caches.keys()) if (![SHELL_CACHE, VENDOR_CACHE].includes(k)) await caches.delete(k);
    await self.clients.claim();
  })());
});
self.addEventListener('message', e => {
  if (e.data === 'warm-offline') e.waitUntil(caches.open(VENDOR_CACHE).then(async c => {
    for (const u of VENDOR) if (!(await c.match(u))) { try { await c.add(u); } catch (_) { /* retry next start */ } }
  }));
});

const withTimeout = (p, ms) => Promise.race([p, new Promise((_, r) => setTimeout(() => r(new Error('timeout')), ms))]);

async function networkFirst(req) {
  const cache = await caches.open(SHELL_CACHE);
  try {
    const res = await withTimeout(fetch(req), 4000);
    if (res.ok) cache.put(req, res.clone());
    return res;
  } catch (_) {
    return (await cache.match(req, { ignoreSearch: true })) || (req.mode === 'navigate' ? cache.match('index.html') : Response.error());
  }
}
async function cacheFirst(req) {
  const hit = await caches.match(req);
  if (hit) return hit;
  const res = await fetch(req);
  if (res.ok) (await caches.open(VENDOR_CACHE)).put(req, res.clone());
  return res;
}
self.addEventListener('fetch', e => {
  const req = e.request, url = new URL(req.url);
  if (req.method !== 'GET' || url.origin !== location.origin) return;
  if (/\/vendor\/(zxing|tesseract)\//.test(url.pathname)) e.respondWith(cacheFirst(req));
  else e.respondWith(networkFirst(req));
});
