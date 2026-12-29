import crypto from "node:crypto";
import { checkBlobConfigured, getJsonBlob, jsonResponse, putJsonBlob } from "./_blob.mjs";
import { normalizeTableSource } from "../scanner-web/table-safe.mjs";

const MAX_BODY_BYTES = 4 * 1024 * 1024;
const TTL_MS = 30 * 24 * 60 * 60 * 1000; // 30 天有效
const SAFE_IMG_RE = /^data:image\/(?:jpeg|png|webp);base64,[A-Za-z0-9+/]+={0,2}$/;

function sanitizeReviewQuestion(q) {
  const sanitizeImg = (val) => (typeof val === "string" && SAFE_IMG_RE.test(val.trim()) ? val.trim() : "");
  const rawRange = Array.isArray(q.groupRange) && q.groupRange.length === 2
    ? [parseInt(q.groupRange[0], 10), parseInt(q.groupRange[1], 10)]
    : null;
  const groupRange = rawRange && Number.isInteger(rawRange[0]) && Number.isInteger(rawRange[1]) &&
    rawRange[0] >= 1 && rawRange[1] >= rawRange[0] && rawRange[1] <= 40 ? rawRange : null;
  return {
    number: parseInt(q.number, 10) || 0,
    stem: String(q.stem || "").slice(0, 12000),
    options: Array.isArray(q.options) ? q.options.slice(0, 5).map(o => String(o || "").slice(0, 6000)) : ["", "", "", "", ""],
    optionFigures: Array.isArray(q.optionFigures) ? q.optionFigures.slice(0, 5).map(sanitizeImg) : [],
    correct: /^([A-E]|\*)$/.test(String(q.correct || "")) ? String(q.correct) : "",
    explanation: String(q.explanation || "").trim().slice(0, 6000),
    locked: q.locked === true,
    figure: sanitizeImg(q.figure),
    // 一律轉成嚴格白名單結構化表格，同時相容舊版 tableHtml 並移除原始未清理 HTML
    tableData: normalizeTableSource(q.tableData || q.tableHtml),
    groupLabel: String(q.groupLabel || "").slice(0, 200),
    groupStem: String(q.groupStem || "").slice(0, 12000),
    groupFigure: sanitizeImg(q.groupFigure),
    groupTableData: normalizeTableSource(q.groupTableData || q.groupTableHtml),
    groupRange,
    counts: Array.isArray(q.counts) ? q.counts.slice(0, 5).map(n => Math.max(0, parseInt(n, 10) || 0)) : [0, 0, 0, 0, 0],
    blank: Math.max(0, parseInt(q.blank, 10) || 0),
    wrong: q.wrong === null || q.wrong === undefined ? null : Math.max(0, parseInt(q.wrong, 10) || 0)
  };
}

function sanitizeFiveStandards(raw, clampNum) {
  if (!raw || typeof raw !== "object") return null;
  const keys = ["top", "front", "average", "back", "bottom"];
  const out = {};
  for (const k of keys) {
    if (raw[k] === undefined || raw[k] === null || !Number.isFinite(Number(raw[k]))) return null;
    out[k] = clampNum(raw[k], 0, 200, 1);
  }
  return out;
}

function sanitizeClassStats(raw) {
  if (!raw || typeof raw !== "object") return null;
  const count = Math.max(0, Math.min(2000, parseInt(raw.count, 10) || 0));
  if (!count) return null;
  const clampNum = (v, lo, hi, digits = 1) => {
    const n = Number(v);
    if (!Number.isFinite(n)) return 0;
    const clamped = Math.max(lo, Math.min(hi, n));
    const factor = 10 ** digits;
    return Math.round(clamped * factor) / factor;
  };
  const buckets = Array.isArray(raw.buckets)
    ? raw.buckets.slice(0, 12).map(b => ({
        label: String(b?.label || "").trim().slice(0, 20),
        count: Math.max(0, Math.min(2000, parseInt(b?.count, 10) || 0))
      })).filter(b => b.label)
    : [];
  return {
    count,
    average: clampNum(raw.average, 0, 200, 1),
    median: clampNum(raw.median, 0, 200, 1),
    max: clampNum(raw.max, 0, 200, 1),
    min: clampNum(raw.min, 0, 200, 1),
    passScore: clampNum(raw.passScore ?? 60, 0, 200, 1),
    passCount: Math.max(0, Math.min(count, parseInt(raw.passCount, 10) || 0)),
    passRate: clampNum(raw.passRate, 0, 100, 1),
    fiveStandards: sanitizeFiveStandards(raw.fiveStandards, clampNum),
    buckets
  };
}

function sanitizeReviewPayload(review) {
  return {
    title: String(review.title || "逐題答題檢討").trim().slice(0, 120),
    date: String(review.date || "").trim().slice(0, 20),
    count: Math.max(0, parseInt(review.count, 10) || 0),
    classStats: sanitizeClassStats(review.classStats),
    questions: (Array.isArray(review.questions) ? review.questions : []).slice(0, 40).map(sanitizeReviewQuestion)
  };
}

export async function GET(request) {
  const configErr = checkBlobConfigured();
  if (configErr) return jsonResponse({ success: false, message: configErr }, 503);

  try {
    const url = new URL(request.url);
    const token = String(url.searchParams.get("token") || "").trim().toLowerCase();
    if (!/^[a-f0-9]{32}$/.test(token)) {
      return jsonResponse({ success: false, message: "檢討網址代碼格式無效。" }, 400);
    }

    const doc = await getJsonBlob(`omr/reviews/${token}.json`);
    if (!doc || !doc.review) {
      return jsonResponse({ success: false, message: "找不到這份檢討資料，可能已過期或連結不完整。" }, 404);
    }
    if (doc.expiresAt && Date.now() > doc.expiresAt) {
      return jsonResponse({ success: false, message: "這份檢討資料已超過 30 天保存期限。" }, 410);
    }
    // 涵蓋既有已分享資料：回傳前同樣通過白名單結構化清理
    return jsonResponse({ success: true, review: sanitizeReviewPayload(doc.review) });
  } catch (err) {
    return jsonResponse({ success: false, message: "讀取雲端檢討資料失敗：" + (err.message || String(err)) }, 500);
  }
}

export async function POST(request) {
  const configErr = checkBlobConfigured();
  if (configErr) return jsonResponse({ success: false, message: configErr }, 503);

  try {
    const raw = await request.text();
    if (!raw || raw.length > MAX_BODY_BYTES) {
      return jsonResponse({ success: false, message: "檢討資料過大（超過 4MB 上限）。" }, 413);
    }
    const body = JSON.parse(raw);
    const review = body && typeof body === "object" ? (body.review || body) : null;
    if (!review || !Array.isArray(review.questions)) {
      return jsonResponse({ success: false, message: "檢討資料缺少題目統計內容。" }, 400);
    }

    // 僅儲存去識別化的班級題目統計、題幹與結構化白名單表格，絕不包含學生姓名、座號、密碼或未清理 HTML
    const sanitized = sanitizeReviewPayload(review);

    const token = crypto.randomBytes(16).toString("hex");
    const now = Date.now();
    await putJsonBlob(`omr/reviews/${token}.json`, {
      token,
      createdAt: now,
      expiresAt: now + TTL_MS,
      review: sanitized
    });

    return jsonResponse({ success: true, token });
  } catch (err) {
    return jsonResponse({ success: false, message: "建立雲端檢討頁失敗：" + (err.message || String(err)) }, 500);
  }
}
