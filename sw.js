// AHQS Healthcare Service Worker — offline cache for core pages and resources
const CACHE_NAME = "ahqs-healthcare-v5";
const OFFLINE_URL = "/offline.html";

const CORE_ASSETS = [
  "/",
  "/index.html",
  "/about.html",
  "/services.html",
  "/products.html",
  "/resources.html",
  "/contact.html",
  "/laboratory-inspection-readiness-toolkit.html",
  "/privacy.html",
  "/terms.html",
  "/assets/ahqs-prelaunch-forms.js",
  "/faq.html",
  "/manifest.json",
  "/favicon.svg",
  "/ahqs-official-logo-hd.png",
  "/downloads/free-resources/ahqs-audit-tool-template.xlsx",
  "/downloads/free-resources/ahqs-risk-register-template.xlsx",
  "/downloads/free-resources/ahqs-capa-tracking-template.xlsx",
  "/downloads/free-resources/ahqs-quality-indicator-dashboard.xlsx",
  "/downloads/free-resources/ahqs-document-control-register.xlsx",
  "/downloads/free-resources/ahqs-competency-assessment-form.xlsx",
  "/assets/ahqs-conversion.css",
  "/assets/ahqs-conversion.js",
  "/assets/ahqs-mobile.css",
  "/assets/ahqs-mobile.js",
  "/offline.html"
];

// Install — cache core assets
self.addEventListener("install", (event) => {
  event.waitUntil(
    caches.open(CACHE_NAME).then((cache) => {
      return cache.addAll(CORE_ASSETS).catch(() => {});
    })
  );
  self.skipWaiting();
});

// Activate — clean old caches
self.addEventListener("activate", (event) => {
  event.waitUntil(
    caches.keys().then((keys) => {
      return Promise.all(
        keys.filter((k) => k.startsWith("ahqs-healthcare-") && k !== CACHE_NAME).map((k) => caches.delete(k))
      );
    })
  );
  self.clients.claim();
});

// Fetch fresh pages when online. Keep the cached version for offline use.
self.addEventListener("fetch", (event) => {
  const request = event.request;
  if (request.method !== "GET") return;
  const url = new URL(request.url);
  if (url.origin !== self.location.origin) return;

  async function fetchAndCache() {
    const response = await fetch(request);
    if (response.ok) {
      try {
        const cache = await caches.open(CACHE_NAME);
        await cache.put(request, response.clone());
      } catch (_) {}
    }
    return response;
  }
  if (request.mode === "navigate") {
    event.respondWith(fetchAndCache().catch(async () =>
      (await caches.match(request)) || (await caches.match(OFFLINE_URL)) || Response.error()
    ));
    return;
  }
  event.respondWith(caches.match(request).then((cached) =>
    cached || fetchAndCache().catch(() => Response.error())
  ));
});
