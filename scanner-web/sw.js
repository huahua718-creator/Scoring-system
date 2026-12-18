// 專屬命名空間與版本號：清理舊快取時僅限本工具前綴，絕不誤刪同網域其他工具快取
const CACHE_PREFIX = "omr-scoring-pwa-";
const CACHE_NAME = `${CACHE_PREFIX}v2`;

// 僅限縮快取 PWA 安裝與殼層所需的必要靜態資源
const CORE_ASSETS = [
  "/",
  "/index.html",
  "/hub.html",
  "/manifest.json",
  "/exam.css",
  "/icons/hub-192.png",
  "/icons/hub-512.png",
  "/icons/omr-192.png",
  "/icons/omr-512.png"
];
const ALLOWED_CACHE_PATHS = new Set(CORE_ASSETS);

self.addEventListener("install", (event) => {
  event.waitUntil(
    caches.open(CACHE_NAME)
      .then((cache) => cache.addAll(CORE_ASSETS).catch(() => {}))
      .then(() => self.skipWaiting())
  );
});

self.addEventListener("activate", (event) => {
  event.waitUntil(
    caches.keys()
      .then((keys) => Promise.all(
        keys
          .filter((k) => k.startsWith(CACHE_PREFIX) && k !== CACHE_NAME)
          .map((k) => caches.delete(k))
      ))
      .then(() => self.clients.claim())
  );
});

self.addEventListener("fetch", (event) => {
  const req = event.request;
  if (req.method !== "GET") return;
  const url = new URL(req.url);
  if (url.origin !== self.location.origin) return;
  // 只針對白名單內的必要靜態資源啟用 Network-First 快取；API、檢討頁與其他檔案一律直連網路
  if (!ALLOWED_CACHE_PATHS.has(url.pathname)) return;

  event.respondWith(
    fetch(req)
      .then((res) => {
        if (res && res.ok && res.type === "basic") {
          const clone = res.clone();
          caches.open(CACHE_NAME).then((cache) => cache.put(req, clone)).catch(() => {});
        }
        return res;
      })
      .catch(() => caches.match(req))
  );
});
