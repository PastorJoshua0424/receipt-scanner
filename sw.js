// Caches the app shell so it opens instantly and works as an installed app.
// Only same-origin GET requests are cached; sign-in and OneDrive calls always go to the network.
const CACHE = 'receipt-scanner-v10';
const ASSETS = ['./', 'index.html', 'style.css', 'app.js', 'imaging.js', 'cropper.js', 'manifest.json', 'icon.svg',
  'vendor/msal-browser.min.js', 'vendor/jspdf.umd.min.js'];

self.addEventListener('install', (e) => {
  e.waitUntil(caches.open(CACHE).then((c) => c.addAll(ASSETS)).then(() => self.skipWaiting()));
});

self.addEventListener('activate', (e) => {
  e.waitUntil(caches.keys()
    .then((keys) => Promise.all(keys.filter((k) => k !== CACHE).map((k) => caches.delete(k))))
    .then(() => self.clients.claim()));
});

self.addEventListener('fetch', (e) => {
  const url = new URL(e.request.url);
  if (e.request.method !== 'GET' || url.origin !== location.origin) return;
  // Network first (so updates show up), cache as offline fallback. Ignore query strings
  // such as the sign-in redirect's ?code=… when matching.
  e.respondWith(
    fetch(e.request)
      .then((res) => {
        if (res.ok && !url.search) caches.open(CACHE).then((c) => c.put(e.request, res.clone()));
        return res;
      })
      .catch(() => caches.match(e.request, { ignoreSearch: true }))
  );
});
