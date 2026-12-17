// 動態產生 TeacherHub 專屬 PWA Manifest，將教師的 GAS Web App 網址寫入 start_url
const GAS_URL_RE = /^https:\/\/script\.google\.com\/(?:a\/(?:[^/?#]+\/)?macros|macros)\/(?:u\/\d+\/)?s\/[^/?#]+\/exec(?:\?[^#]*)?$/i;

export async function GET(request) {
  const reqUrl = new URL(request.url);
  const rawTarget = String(reqUrl.searchParams.get("url") || "").trim();
  const safeTarget = GAS_URL_RE.test(rawTarget) ? rawTarget : "";
  const startUrl = safeTarget
    ? `/hub.html?url=${encodeURIComponent(safeTarget)}`
    : "/hub.html";

  const manifest = {
    id: "/hub.html",
    name: "智慧學校成績管理系統 · TeacherHub",
    short_name: "TeacherHub",
    description: "教師全功能成績管理主控台（AI 辨識、修改成績、導師／科任分析與 OMR 極速讀卡）",
    start_url: startUrl,
    scope: "/",
    display: "standalone",
    orientation: "any",
    background_color: "#0f172a",
    theme_color: "#1e293b",
    lang: "zh-Hant",
    icons: [
      {
        src: "/icons/hub-192.png",
        sizes: "192x192",
        type: "image/png",
        purpose: "any maskable"
      },
      {
        src: "/icons/hub-512.png",
        sizes: "512x512",
        type: "image/png",
        purpose: "any maskable"
      }
    ]
  };

  return new Response(JSON.stringify(manifest, null, 2), {
    status: 200,
    headers: {
      "Content-Type": "application/manifest+json; charset=utf-8",
      "Cache-Control": "no-store"
    }
  });
}
