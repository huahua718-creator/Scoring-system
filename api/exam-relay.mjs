import crypto from "node:crypto";
import { checkBlobConfigured, getJsonBlob, jsonResponse, putJsonBlob } from "./_blob.mjs";

const CODE_ALPHABET = "ABCDEFGHJKLMNPQRSTUVWXYZ23456789"; // 排除易混淆字元 0/O/1/I
const MAX_BODY_BYTES = 4 * 1024 * 1024;
const TTL_MS = 14 * 24 * 60 * 60 * 1000; // 14 天有效

function generateCode() {
  const bytes = crypto.randomBytes(6);
  let out = "";
  for (let i = 0; i < 6; i++) {
    out += CODE_ALPHABET[bytes[i] % CODE_ALPHABET.length];
  }
  return out;
}

export async function GET(request) {
  const configErr = checkBlobConfigured();
  if (configErr) return jsonResponse({ success: false, message: configErr }, 503);

  try {
    const url = new URL(request.url);
    const code = String(url.searchParams.get("code") || "").trim().toUpperCase();
    if (!/^[A-HJ-NP-Z2-9]{6}$/.test(code)) {
      return jsonResponse({ success: false, message: "請輸入正確的 6 碼試卷接力碼（英數字）。" }, 400);
    }

    const doc = await getJsonBlob(`omr/exams/${code}.json`);
    if (!doc) {
      return jsonResponse({ success: false, message: `找不到接力碼「${code}」，請確認是否輸入正確或已過期。` }, 404);
    }
    if (doc.expiresAt && Date.now() > doc.expiresAt) {
      return jsonResponse({ success: false, message: `接力碼「${code}」已超過 14 天保存期限。` }, 410);
    }
    return jsonResponse({ success: true, code, exam: doc.exam, createdAt: doc.createdAt, expiresAt: doc.expiresAt });
  } catch (err) {
    return jsonResponse({ success: false, message: "讀取雲端試卷失敗：" + (err.message || String(err)) }, 500);
  }
}

export async function POST(request) {
  const configErr = checkBlobConfigured();
  if (configErr) return jsonResponse({ success: false, message: configErr }, 503);

  try {
    const raw = await request.text();
    if (!raw || raw.length > MAX_BODY_BYTES) {
      return jsonResponse({ success: false, message: "試卷資料為空或超過 4MB 上限，請縮小題圖後再試。" }, 413);
    }
    const body = JSON.parse(raw);
    const exam = body && typeof body === "object" ? (body.exam || body) : null;
    if (!exam || typeof exam !== "object") {
      return jsonResponse({ success: false, message: "試卷格式無效。" }, 400);
    }

    const sanitized = {
      title: String(exam.title || exam.examName || "").trim().slice(0, 120),
      evalType: String(exam.evalType || "小考").trim().slice(0, 40),
      examDate: String(exam.examDate || "").trim().slice(0, 20),
      passScore: Number.isFinite(Number(exam.passScore)) ? Number(exam.passScore) : 60,
      gradingMode: String(exam.gradingMode || "raw").slice(0, 20),
      rawMaxScore: Number.isFinite(Number(exam.rawMaxScore)) ? Number(exam.rawMaxScore) : 100,
      fillThreshold: Number.isFinite(Number(exam.fillThreshold)) ? Number(exam.fillThreshold) : 0.35,
      scoringRules: Array.isArray(exam.scoringRules) ? exam.scoringRules.slice(0, 40) : [],
      answerKey: exam.answerKey && typeof exam.answerKey === "object" ? exam.answerKey : {},
      version: exam.version && typeof exam.version === "object" ? {
        title: String(exam.version.title || "").trim().slice(0, 120),
        questions: Array.isArray(exam.version.questions) ? exam.version.questions.slice(0, 40) : []
      } : null
    };

    const code = generateCode();
    const now = Date.now();
    const expiresAt = now + TTL_MS;
    await putJsonBlob(`omr/exams/${code}.json`, {
      code,
      createdAt: now,
      expiresAt,
      exam: sanitized
    });

    return jsonResponse({ success: true, code, expiresAt });
  } catch (err) {
    return jsonResponse({ success: false, message: "儲存雲端試卷失敗：" + (err.message || String(err)) }, 500);
  }
}
