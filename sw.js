const SW_BASE = new URL(self.location.href).pathname.replace(/\/sw\.js$/, "") || "";

function withBase(path) {
  if (!SW_BASE) return path;
  if (path === SW_BASE || path.startsWith(`${SW_BASE}/`)) return path;
  return `${SW_BASE}${path.startsWith("/") ? path : `/${path}`}`;
}

function stripBase(pathname) {
  if (SW_BASE && pathname.startsWith(`${SW_BASE}/`)) return pathname.slice(SW_BASE.length);
  if (SW_BASE && pathname === SW_BASE) return "/";
  return pathname;
}

const CACHE = "superoffice-v7";

const PRECACHE = [
  withBase("/"),
  withBase("/manifest.json"),
  withBase("/editor/"),
  withBase("/settings/"),
  withBase("/templates/new.docx"),
  withBase("/templates/new.xlsx"),
  withBase("/templates/new.pptx"),
  withBase("/superoffice/asset-rewrite.js"),
  withBase("/superoffice/document-server-shim.js"),
  withBase("/superoffice/asc-desktop-fonts.js"),
  withBase("/superoffice/custom-fonts-merge.js"),
  withBase("/web-apps/apps/api/documents/api.js"),
  withBase("/web-apps/apps/api/documents/preload.html"),
  withBase("/sdkjs/common/AllFonts.js"),
  withBase("/allfontsgen/allfontsgen.js"),
  withBase("/allfontsgen/allfontsgen.wasm"),
  withBase("/x2t/x2t.js"),
  withBase("/x2t/x2t.wasm"),
];

async function cacheFirst(request, cache) {
  const cached = await cache.match(request);
  if (cached) return cached;
  const response = await fetch(request);
  if (response.ok) await cache.put(request, response.clone());
  return response;
}

async function networkFirst(request, cache) {
  try {
    const response = await fetch(request);
    if (response.ok) await cache.put(request, response.clone());
    return response;
  } catch {
    const cached = await cache.match(request);
    if (cached) return cached;
    if (request.mode === "navigate") {
      const fallback = await cache.match(withBase("/"));
      if (fallback) return fallback;
    }
    throw new Error("offline and not cached: " + request.url);
  }
}

self.addEventListener("install", (event) => {
  event.waitUntil(
    caches
      .open(CACHE)
      .then((cache) => Promise.allSettled(PRECACHE.map((url) => cache.add(url))))
      .then(() => self.skipWaiting()),
  );
});

self.addEventListener("activate", (event) => {
  event.waitUntil(
    caches
      .keys()
      .then((keys) => Promise.all(keys.filter((k) => k !== CACHE).map((k) => caches.delete(k))))
      .then(() => self.clients.claim()),
  );
});

self.addEventListener("fetch", (event) => {
  const { request } = event;
  if (request.method !== "GET") return;

  const url = new URL(request.url);
  if (url.origin !== self.location.origin) return;

  const path = stripBase(url.pathname);
  const isMutableFontBinary = path.startsWith("/api/fonts/binary/");

  const isOfficeAsset =
    path.startsWith("/sdkjs/") ||
    path.startsWith("/web-apps/") ||
    path.startsWith("/fonts/") ||
    path.startsWith("/x2t/") ||
    path.startsWith("/allfontsgen/") ||
    path.startsWith("/superoffice/") ||
    path.startsWith("/templates/");

  const isStaticChunk = path.startsWith("/_next/static/");

  if (isMutableFontBinary) {
    event.respondWith(
      caches.open(CACHE).then((cache) => networkFirst(request, cache)),
    );
    return;
  }

  if (isOfficeAsset || isStaticChunk) {
    event.respondWith(caches.open(CACHE).then((cache) => cacheFirst(request, cache)));
    return;
  }

  if (request.mode === "navigate" || path.endsWith(".html") || path.endsWith("/")) {
    event.respondWith(caches.open(CACHE).then((cache) => networkFirst(request, cache)));
    return;
  }

  event.respondWith(caches.open(CACHE).then((cache) => networkFirst(request, cache)));
});
