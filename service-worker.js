// AKASH DRIVELOG service worker.
// Scope is the folder this file is served from (registered with scope "./").
// Every cache name starts with CACHE_PREFIX, and only caches with that prefix are ever deleted,
// so other apps hosted on the same origin (for example FINEX) keep their own caches untouched.
const CACHE_PREFIX = "akash-drivelog-";
const CACHE_NAME = CACHE_PREFIX + "shell-v87";
const APP_SHELL = [
  "./",
  "./index.html",
  "./manifest.webmanifest",
  "./icons/drivelog-icon.svg",
  "./icons/drivelog-192.png",
  "./icons/drivelog-512.png",
  "./icons/drivelog-maskable-512.png",
  "./icons/drivelog-apple-touch-180.png",
  "./assets/drivelog-landscape.png",
  "./assets/drivelog-portrait-tall.jpg"
];

const SCOPE_PATH = new URL(self.registration.scope).pathname;

self.addEventListener("install", event => {
  event.waitUntil(
    caches.open(CACHE_NAME)
      .then(cache => cache.addAll(APP_SHELL))
      .then(() => self.skipWaiting())
  );
});

self.addEventListener("activate", event => {
  event.waitUntil(
    caches.keys()
      .then(keys => Promise.all(
        keys
          .filter(key => key.indexOf(CACHE_PREFIX) === 0 && key !== CACHE_NAME)
          .map(key => caches.delete(key))
      ))
      .then(() => self.clients.claim())
  );
});

self.addEventListener("fetch", event => {
  const request = event.request;
  const url = new URL(request.url);

  // Only GET requests for this origin AND inside DriveLog's own folder.
  // POSTs, Google Apps Script calls, CDNs and any other app's URLs are never intercepted.
  if (request.method !== "GET" || url.origin !== self.location.origin) return;
  if (url.pathname.indexOf(SCOPE_PATH) !== 0) return;

  // Keep the app entry point fresh; fall back to the cached copy when offline.
  if (request.mode === "navigate") {
    event.respondWith(
      fetch(request)
        .then(response => {
          if (response && response.ok) {
            const copy = response.clone();
            caches.open(CACHE_NAME).then(cache => cache.put("./index.html", copy));
          }
          return response;
        })
        .catch(() => caches.match("./index.html").then(cached => cached || caches.match("./")))
    );
    return;
  }

  // Cache only the small static PWA files; leave app data and API traffic untouched.
  if (APP_SHELL.some(path => new URL(path, self.registration.scope).pathname === url.pathname)) {
    event.respondWith(
      caches.match(request).then(cached => cached || fetch(request).then(response => {
        if (response && response.ok) {
          const copy = response.clone();
          caches.open(CACHE_NAME).then(cache => cache.put(request, copy));
        }
        return response;
      }))
    );
  }
});
