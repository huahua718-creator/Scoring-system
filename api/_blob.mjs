import { put, get } from "@vercel/blob";

function preferredAccessOrder() {
  return process.env.BLOB_ACCESS === "private"
    ? ["private", "public"]
    : ["public", "private"];
}

function isAccessMismatchError(err) {
  const msg = String(err && err.message ? err.message : err || "").toLowerCase();
  return msg.includes("access") && (msg.includes("private") || msg.includes("public"));
}

export function jsonResponse(body, status = 200) {
  return new Response(JSON.stringify(body), {
    status,
    headers: {
      "Content-Type": "application/json; charset=utf-8",
      "Cache-Control": "no-store"
    }
  });
}

export function checkBlobConfigured() {
  if (!process.env.BLOB_READ_WRITE_TOKEN && !process.env.BLOB_STORE_ID) {
    return "尚未於 Vercel 專案連結 Vercel Blob 儲存空間（請至 Vercel Dashboard → Storage → Create Blob Store 並重新部署）。";
  }
  return "";
}

export async function putJsonBlob(pathname, dataObj) {
  const payload = JSON.stringify(dataObj);
  const modes = preferredAccessOrder();
  let lastErr = null;
  for (let i = 0; i < modes.length; i++) {
    try {
      return await put(pathname, payload, {
        access: modes[i],
        addRandomSuffix: false,
        allowOverwrite: true,
        contentType: "application/json; charset=utf-8"
      });
    } catch (err) {
      lastErr = err;
      if (i === 0 && isAccessMismatchError(err)) continue;
      throw err;
    }
  }
  throw lastErr;
}

export async function getJsonBlob(pathname) {
  const modes = preferredAccessOrder();
  let lastErr = null;
  for (let i = 0; i < modes.length; i++) {
    try {
      const res = await get(pathname, { access: modes[i], useCache: false });
      if (!res || res.statusCode === 404) return null;
      if (res.statusCode !== 200 || !res.stream) return null;
      const text = await new Response(res.stream).text();
      return JSON.parse(text);
    } catch (err) {
      lastErr = err;
      const msg = String(err && err.message ? err.message : "").toLowerCase();
      if (msg.includes("not found") || msg.includes("404")) return null;
      if (i === 0 && isAccessMismatchError(err)) continue;
      throw err;
    }
  }
  if (lastErr) throw lastErr;
  return null;
}
