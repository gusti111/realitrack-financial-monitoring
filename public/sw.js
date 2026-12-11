const CACHE_NAME = 'realitrack-shell-v2';
const APP_SHELL = ['./', './index.html', './manifest.webmanifest', './realitrack-mark.svg'];

async function precacheAppShell() {
  const cache = await caches.open(CACHE_NAME);
  await cache.addAll(APP_SHELL);

  // Pre-cache the fingerprinted Vite entry points so a first offline reopen
  // does not depend on a prior service-worker-controlled navigation.
  const page = await fetch(new URL('./index.html', self.registration.scope), { cache: 'reload' });
  if (!page.ok) throw new Error('Unable to fetch the RealiTrack application shell.');
  const html = await page.text();
  const assetPaths = [...html.matchAll(/(?:src|href)=["']([^"']+\.(?:js|css))(?:\?[^"']*)?["']/g)]
    .map((match) => new URL(match[1], self.registration.scope).href)
    .filter((url) => new URL(url).origin === self.location.origin);

  if (assetPaths.length > 0) await cache.addAll(assetPaths);
}

self.addEventListener('install', (event) => {
  event.waitUntil(precacheAppShell().then(() => self.skipWaiting()));
});

self.addEventListener('activate', (event) => {
  event.waitUntil(
    caches.keys()
      .then((keys) => Promise.all(keys
        .filter((key) => key.startsWith('realitrack-shell-') && key !== CACHE_NAME)
        .map((key) => caches.delete(key))))
      .then(() => self.clients.claim()),
  );
});

self.addEventListener('fetch', (event) => {
  const request = event.request;
  if (request.method !== 'GET' || new URL(request.url).origin !== self.location.origin) return;

  event.respondWith(
    fetch(request).then((response) => {
      if (response.ok && request.destination !== 'document') {
        const copy = response.clone();
        void caches.open(CACHE_NAME).then((cache) => cache.put(request, copy));
      }
      return response;
    }).catch(async () => {
      const cached = await caches.match(request);
      if (cached) return cached;
      if (request.mode === 'navigate') {
        return caches.match(new URL('./index.html', self.registration.scope).href);
      }
      return new Response('Konten belum tersedia saat offline.', {
        status: 503,
        headers: { 'Content-Type': 'text/plain; charset=utf-8' },
      });
    }),
  );
});
