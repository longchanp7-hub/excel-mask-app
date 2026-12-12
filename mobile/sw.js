// Cache only the public app shell. Never cache uploaded files or restored data.
const CACHE = 'excel-mask-mobile-pages-shell-v1';
const root = new URL('./', self.registration.scope);
const asset = path => new URL(path, root).href;
const shell = asset('index.html');
const files = [shell, asset('manifest.webmanifest'), asset('icon-192.png'), asset('icon-512.png')];
self.addEventListener('install', event => {
  event.waitUntil(caches.open(CACHE).then(cache => cache.addAll(files.map(url => new Request(url, {cache:'reload', credentials:'omit'})))));
});
self.addEventListener('activate', event => {
  event.waitUntil(self.clients.claim());
});
self.addEventListener('fetch', event => {
  const req = event.request, url = new URL(req.url);
  if (req.method !== 'GET' || url.origin !== root.origin) return;
  const navigation = req.mode === 'navigate' && [root.pathname, new URL(shell).pathname].includes(url.pathname);
  if (!navigation && !files.includes(url.href)) return;
  const key = navigation ? shell : url.href;
  event.respondWith((async () => {
    const cache = await caches.open(CACHE);
    try {
      const fresh = await fetch(key, {cache: 'no-cache', credentials: 'omit', signal: AbortSignal.timeout(3500)});
      if (fresh.ok) {
        await cache.put(key, fresh.clone());
        return fresh;
      }
    } catch {}
    return (await cache.match(key)) || new Response('Excel Mask is not available offline yet.', {status:503, headers:{'Content-Type':'text/plain; charset=utf-8'}});
  })());
});