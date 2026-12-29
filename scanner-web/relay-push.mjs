import { computeFiveStandards, LETTERS } from "./exam-core.mjs";
import { normalizeTableSource } from "./table-safe.mjs";

const id = name => document.getElementById(name);

const SCREEN_TARGETS = {
  remote: {
    key: "remote",
    label: "screen-remote (公開版)",
    rtdb: "https://screen-remote-2f89d-default-rtdb.asia-southeast1.firebasedatabase.app",
    screenUrl: "https://screen-remote.vercel.app/screen.html",
    mobileUrl: "https://screen-remote.vercel.app/mobile.html"
  },
  pusher: {
    key: "pusher",
    label: "screen-pusher (個人版)",
    rtdb: "https://screen-pusher-default-rtdb.asia-southeast1.firebasedatabase.app",
    screenUrl: "https://screen-pusher.vercel.app/screen.html",
    mobileUrl: "https://screen-pusher.vercel.app/mobile.html"
  }
};

const LS_ROOM_KEY = "omr_screen_push_room_v1";
const LS_CLIENT_ID_KEY = "omr_screen_push_client_id_v1";
const LS_REVIEW_HISTORY_KEY = "omr_cloud_review_history_v1";

function toStudentReviewUrl(reviewUrl) {
  try {
    const u = new URL(reviewUrl, location.href);
    u.pathname = u.pathname.replace(/\/review\.html$/i, "/student-review.html");
    return u.href;
  } catch {
    return String(reviewUrl || "").replace(/review\.html/i, "student-review.html");
  }
}

function saveReviewHistoryEntry(title, date, reviewUrl, meta = {}) {
  try {
    const list = JSON.parse(localStorage.getItem(LS_REVIEW_HISTORY_KEY) || "[]");
    const entry = {
      title: String(title || "逐題檢討"),
      date: String(date || ""),
      url: reviewUrl,
      studentUrl: meta.studentUrl || toStudentReviewUrl(reviewUrl),
      token: meta.token || "",
      isGas: Boolean(meta.isGas),
      studentOpen: meta.studentOpen !== false,
      savedAt: new Date().toISOString()
    };
    const next = [
      entry,
      ...(Array.isArray(list) ? list.filter(item => item && item.url !== reviewUrl) : [])
    ].slice(0, 20);
    localStorage.setItem(LS_REVIEW_HISTORY_KEY, JSON.stringify(next));
    renderReviewHistoryPanel();
  } catch {}
}

function renderReviewHistoryPanel() {
  const box = id("reviewHistoryPanel");
  const listEl = id("reviewHistoryList");
  const gasBtn = id("btnLoadGasReviews");
  if (!box || !listEl) return;
  let items = [];
  try { items = JSON.parse(localStorage.getItem(LS_REVIEW_HISTORY_KEY) || "[]"); } catch {}
  const hasGasBtn = Boolean(gasBtn && !gasBtn.classList.contains("hidden"));
  if (!Array.isArray(items) || !items.length) {
    if (!hasGasBtn) {
      box.hidden = true;
      return;
    }
    box.hidden = false;
    const hint = document.createElement("div");
    hint.className = "text-xs text-slate-500";
    hint.textContent = "尚無本機紀錄，點擊右上角「🔄 載入個人雲端檢討紀錄」即可找回 Google 雲端硬碟裡的歷史檢討頁。";
    listEl.replaceChildren(hint);
    return;
  }
  box.hidden = false;
  listEl.replaceChildren(...items.slice(0, 8).map(item => {
    const row = document.createElement("div");
    row.className = "flex flex-wrap items-center justify-between gap-2 bg-white border border-slate-200 rounded-lg px-2.5 py-1.5 text-xs";
    const info = document.createElement("div");
    info.className = "min-w-0 flex-1 truncate font-semibold text-slate-700";
    info.textContent = `${item.date ? item.date + "｜" : ""}${item.title}`;
    const actions = document.createElement("div");
    actions.className = "flex flex-wrap items-center gap-1 shrink-0";

    const openLink = document.createElement("a");
    openLink.href = item.url;
    openLink.target = "_blank";
    openLink.rel = "noopener noreferrer";
    openLink.className = "px-2 py-1 rounded bg-slate-100 hover:bg-slate-200 text-slate-800 font-bold";
    openLink.textContent = "📺 大屏";

    const studentUrl = item.studentUrl || toStudentReviewUrl(item.url);
    const stuLink = document.createElement("a");
    stuLink.href = studentUrl;
    stuLink.target = "_blank";
    stuLink.rel = "noopener noreferrer";
    stuLink.className = "px-2 py-1 rounded bg-emerald-50 hover:bg-emerald-100 text-emerald-800 font-bold";
    stuLink.textContent = "🎓 學生";

    const copyBtn = document.createElement("button");
    copyBtn.type = "button";
    copyBtn.className = "px-2 py-1 rounded bg-indigo-50 hover:bg-indigo-100 text-indigo-700 font-bold";
    copyBtn.textContent = "複製學生";
    copyBtn.onclick = () => navigator.clipboard?.writeText(studentUrl).then(() => {
      copyBtn.textContent = "已複製";
      setTimeout(() => { copyBtn.textContent = "複製學生"; }, 1500);
    });

    actions.append(openLink, stuLink, copyBtn);

    if (item.isGas && /^[a-f0-9]{32}$/.test(item.token || "") && window.scannerExamBridge?.post) {
      const toggleBtn = document.createElement("button");
      toggleBtn.type = "button";
      const isOpen = item.studentOpen !== false;
      toggleBtn.className = isOpen
        ? "px-2 py-1 rounded bg-emerald-600 text-white font-bold"
        : "px-2 py-1 rounded bg-slate-400 text-white font-bold";
      toggleBtn.textContent = isOpen ? "🔓 開放中" : "🔒 已關閉";
      toggleBtn.onclick = async () => {
        const nextOpen = !(item.studentOpen !== false);
        toggleBtn.disabled = true;
        try {
          await window.scannerExamBridge.post("scannerToggleReviewAccess", { token: item.token, studentOpen: nextOpen });
          item.studentOpen = nextOpen;
          saveReviewHistoryEntry(item.title, item.date, item.url, { ...item, studentOpen: nextOpen });
        } catch (err) {
          alert("❌ 切換學生端開放狀態失敗：" + (err.message || err));
        } finally {
          toggleBtn.disabled = false;
        }
      };
      actions.append(toggleBtn);
    }

    row.append(info, actions);
    return row;
  }));
}

function getClientId() {
  let cid = "";
  try { cid = localStorage.getItem(LS_CLIENT_ID_KEY) || ""; } catch {}
  if (!cid) {
    cid = "omr_" + Math.random().toString(36).slice(2, 10) + Date.now().toString(36);
    try { localStorage.setItem(LS_CLIENT_ID_KEY, cid); } catch {}
  }
  return cid;
}

function setRelayStatus(msg, isError = false) {
  const el = id("relayStatusText");
  if (!el) return;
  el.textContent = msg;
  el.className = isError ? "text-xs font-bold text-rose-700" : "text-xs font-semibold text-emerald-700";
}

function setScreenPushStatus(msg, tone = "info") {
  const el = id("screenPushStatus");
  if (!el) return;
  el.textContent = msg;
  const clsMap = {
    ok: "text-xs font-bold text-emerald-700",
    warn: "text-xs font-bold text-amber-700",
    err: "text-xs font-bold text-rose-700",
    info: "text-xs font-semibold text-slate-600"
  };
  el.className = clsMap[tone] || clsMap.info;
}

export function buildCloudReviewUrl(cloudToken) {
  const url = new URL("./review.html", location.href);
  url.hash = new URLSearchParams({ cloud: cloudToken }).toString();
  return url.href;
}

export function buildCloudStudentReviewUrl(cloudToken) {
  const url = new URL("./student-review.html", location.href);
  url.hash = new URLSearchParams({ cloud: cloudToken }).toString();
  return url.href;
}

export async function publishCloudReview(report) {
  const resp = await fetch("/api/review", {
    method: "POST",
    headers: { "Content-Type": "application/json; charset=utf-8" },
    body: JSON.stringify({ review: report })
  });
  const data = await resp.json().catch(() => ({}));
  if (!resp.ok || !data.success || !data.token) {
    throw new Error(data.message || `建立雲端檢討頁失敗（HTTP ${resp.status}）`);
  }
  const reviewUrl = buildCloudReviewUrl(data.token);
  const studentUrl = buildCloudStudentReviewUrl(data.token);
  saveReviewHistoryEntry(report.title, report.date, reviewUrl, { studentUrl, token: data.token, isGas: false, studentOpen: true });
  return { cloudToken: data.token, reviewUrl, studentUrl };
}

const SCORE_BUCKET_DEFS = [
  { label: "0–39", test: s => s < 40 },
  { label: "40–49", test: s => s >= 40 && s < 50 },
  { label: "50–59", test: s => s >= 50 && s < 60 },
  { label: "60–69", test: s => s >= 60 && s < 70 },
  { label: "70–79", test: s => s >= 70 && s < 80 },
  { label: "80–89", test: s => s >= 80 && s < 90 },
  { label: "90–99", test: s => s >= 90 && s < 100 },
  { label: "100", test: s => s >= 100 }
];

export function computeClassScoreStats(records, passScore = 60) {
  const bySeat = new Map();
  (Array.isArray(records) ? records : []).forEach((rec, idx) => {
    if (!rec || rec.totalScore === null || rec.totalScore === undefined || rec.totalScore === "") return;
    const score = Number(rec.totalScore);
    if (!Number.isFinite(score)) return;
    const key = rec.studentKey ? String(rec.studentKey) : (rec.seatNo ? String(rec.seatNo) : `row_${idx}`);
    bySeat.set(key, score);
  });
  const scores = [...bySeat.values()].sort((a, b) => a - b);
  const count = scores.length;
  if (!count) return null;

  const safePass = Number.isFinite(Number(passScore)) ? Math.max(0, Math.min(200, Number(passScore))) : 60;
  const sum = scores.reduce((acc, s) => acc + s, 0);
  const average = Math.round((sum / count) * 10) / 10;
  const mid = Math.floor(count / 2);
  const medianRaw = count % 2 === 1 ? scores[mid] : (scores[mid - 1] + scores[mid]) / 2;
  const median = Math.round(medianRaw * 10) / 10;
  const max = Math.round(scores[count - 1] * 10) / 10;
  const min = Math.round(scores[0] * 10) / 10;
  const passCount = scores.filter(s => s >= safePass).length;
  const passRate = Math.round((passCount / count) * 1000) / 10;
  const buckets = SCORE_BUCKET_DEFS.map(def => ({
    label: def.label,
    count: scores.filter(def.test).length
  }));

  const fiveStandards = computeFiveStandards(scores);
  return { count, average, median, max, min, passScore: safePass, passCount, passRate, fiveStandards, buckets };
}

export function buildLocalReviewReport(setupData, records, examQuestions) {
  const choices = LETTERS;
  const allowed = new Map();
  const groupShared = new Map();
  (Array.isArray(examQuestions) ? examQuestions : []).forEach(q => {
    if (Array.isArray(q.groupRange) && q.groupRange.length === 2 &&
        (q.groupLabel || q.groupStem || q.groupFigure || q.groupTableHtml)) {
      const payload = {
        groupLabel: String(q.groupLabel || ""),
        groupStem: String(q.groupStem || ""),
        groupFigure: String(q.groupFigure || ""),
        groupTableData: normalizeTableSource(q.groupTableData || q.groupTableHtml),
        groupRange: q.groupRange
      };
      for (let n = q.groupRange[0]; n <= q.groupRange[1]; n++) groupShared.set(n, payload);
    }
  });

  (Array.isArray(examQuestions) ? examQuestions : []).forEach(q => {
    const num = Number(q.number);
    if (!Number.isInteger(num) || num < 1 || num > 40) return;
    const shared = groupShared.get(num) || {};
    allowed.set(num, {
      number: num,
      stem: String(q.stem || ""),
      options: Array.isArray(q.options) ? q.options.slice(0, 5) : ["", "", "", "", ""],
      optionFigures: Array.isArray(q.optionFigures) ? q.optionFigures.slice(0, 5).map(f => String(f || "")) : [],
      correct: String((setupData.answerKey || {})[num] || q.correct || ""),
      explanation: String(q.explanation || "").trim().slice(0, 6000),
      locked: q.locked === true,
      figure: String(q.figure || ""),
      tableData: normalizeTableSource(q.tableData || q.tableHtml),
      groupLabel: String(q.groupLabel || shared.groupLabel || ""),
      groupStem: String(q.groupStem || shared.groupStem || ""),
      groupFigure: String(q.groupFigure || shared.groupFigure || ""),
      groupTableData: normalizeTableSource(q.groupTableData || q.groupTableHtml || shared.groupTableData),
      groupRange: Array.isArray(q.groupRange) && q.groupRange.length === 2 ? q.groupRange : (shared.groupRange || null)
    });
  });

  if (!allowed.size) {
    const nums = new Set(Object.keys(setupData.answerKey || {}).map(Number));
    (Array.isArray(setupData.scoringRules) ? setupData.scoringRules : []).forEach(rule => {
      const s = Math.max(1, Number(rule.start)), e = Math.min(40, Number(rule.end));
      if (Number.isInteger(s) && Number.isInteger(e)) {
        for (let n = s; n <= e; n++) nums.add(n);
      }
    });
    [...nums].filter(n => Number.isInteger(n) && n >= 1 && n <= 40).sort((a, b) => a - b).forEach(n => {
      const c = String((setupData.answerKey || {})[n] || "");
      allowed.set(n, { number: n, stem: "", options: ["", "", "", "", ""], correct: /^([A-E]|\*)$/.test(c) ? c : "", figure: "" });
    });
  }

  const bySeat = new Map();
  (Array.isArray(records) ? records : []).forEach((rec, idx) => {
    const key = rec.studentKey ? String(rec.studentKey) : `row_${idx}`;
    bySeat.set(key, rec.answers || {});
  });
  const count = bySeat.size;

  const questions = [...allowed.values()].sort((a, b) => a.number - b.number).map(q => {
    const counts = [0, 0, 0, 0, 0];
    let blank = 0;
    for (const ansMap of bySeat.values()) {
      const ans = String(ansMap[q.number] || "");
      const idx = /^[A-E]$/.test(ans) ? choices.indexOf(ans) : -1;
      if (idx === -1) blank++;
      else counts[idx]++;
    }
    const wrong = q.correct === "*"
      ? 0
      : (q.correct && choices.indexOf(q.correct) !== -1 ? count - counts[choices.indexOf(q.correct)] : null);
    return { ...q, counts, blank, wrong };
  });

  const cls = setupData.className ? `${setupData.className}｜` : "";
  const classStats = computeClassScoreStats(records, setupData.passScore ?? 60);
  return {
    title: `${cls}${setupData.examName || "逐題答題檢討"}`,
    date: setupData.examDate || "",
    count,
    classStats,
    questions
  };
}

async function createExamRelayCode() {
  const btn = id("btnRelayPushExam");
  if (!window.scannerRelayBridge) return;
  if (btn) btn.disabled = true;
  setRelayStatus("☁️ 正在上傳試卷設定至 Vercel 雲端...");
  try {
    const exportObj = window.scannerRelayBridge.exportSetup();
    const resp = await fetch("/api/exam-relay", {
      method: "POST",
      headers: { "Content-Type": "application/json; charset=utf-8" },
      body: JSON.stringify({ exam: exportObj })
    });
    const data = await resp.json().catch(() => ({}));
    if (!resp.ok || !data.success || !data.code) {
      throw new Error(data.message || `上傳失敗（HTTP ${resp.status}）`);
    }

    const shareUrl = new URL(location.origin + location.pathname);
    shareUrl.searchParams.set("relay", data.code);
    if (exportObj.gasApiUrl) {
      shareUrl.searchParams.set("api", exportObj.gasApiUrl);
    }

    const qrImg = id("relayQrImage");
    if (qrImg) {
      qrImg.src = "https://api.qrserver.com/v1/create-qr-code/?size=220x220&margin=8&data=" + encodeURIComponent(shareUrl.href);
    }
    id("relayGeneratedCode").textContent = data.code;
    id("relayShareUrlInput").value = shareUrl.href;
    id("relayShareResultBox").hidden = false;
    setRelayStatus(`✅ 已產生手機接力碼 ${data.code}（14 天內有效，不同老師完全獨立不互相影響）`);
  } catch (err) {
    setRelayStatus("❌ " + (err.message || "產生接力碼失敗"), true);
  } finally {
    if (btn) btn.disabled = false;
  }
}

async function pullExamRelayCode(explicitCode) {
  const input = id("relayCodeInput");
  const code = String(explicitCode || (input ? input.value : "") || "").trim().toUpperCase();
  if (!/^[A-HJ-NP-Z2-9]{6}$/.test(code)) {
    setRelayStatus("⚠️ 請輸入正確的 6 碼英數字接力碼。", true);
    return;
  }

  const btn = id("btnRelayPullExam");
  if (btn) btn.disabled = true;
  setRelayStatus(`📥 正在從雲端載入試卷 ${code}...`);
  try {
    const resp = await fetch(`/api/exam-relay?code=${encodeURIComponent(code)}`, { cache: "no-store" });
    const data = await resp.json().catch(() => ({}));
    if (!resp.ok || !data.success || !data.exam) {
      throw new Error(data.message || `載入失敗（HTTP ${resp.status}）`);
    }
    if (window.scannerRelayBridge) {
      window.scannerRelayBridge.applyImportedRelay(data.exam);
    }
    if (input) input.value = code;
    const title = (data.exam.version && data.exam.version.title) || data.exam.title || "雲端試卷";
    const qCount = data.exam.version && Array.isArray(data.exam.version.questions)
      ? data.exam.version.questions.length
      : Object.keys(data.exam.answerKey || {}).length;
    setRelayStatus(`✅ 已成功載入「${title}」（${qCount} 題正解與配分），可直接切換至「📷 2. 極速讀卡」！`);

    // 清除網址列上的 ?relay= 避免重整頁面時覆蓋後續微調（保留 ?api=）
    const curUrl = new URL(location.href);
    if (curUrl.searchParams.has("relay")) {
      curUrl.searchParams.delete("relay");
      history.replaceState(null, "", curUrl.toString());
    }
  } catch (err) {
    setRelayStatus("❌ " + (err.message || "載入接力試卷失敗"), true);
  } finally {
    if (btn) btn.disabled = false;
  }
}

async function generateStandaloneCloudReview() {
  if (!window.scannerRelayBridge) return;
  const setupData = window.scannerRelayBridge.exportSetup();
  const records = window.scannerRelayBridge.getRecords();
  if (!records || records.length === 0) {
    alert("⚠️ 目前尚無已掃描的讀卡紀錄，請先完成讀卡再產生大屏檢討頁！");
    return;
  }

  let examQuestions = [];
  try {
    examQuestions = window.scannerExam?.currentQuestions(setupData.examName, setupData.answerKey) || [];
  } catch (err) {
    // 若使用者未套用或修改了題目，允許以純正解統計產生檢討頁並提示
    examQuestions = [];
  }

  const btn = id("btnPublishCloudReview");
  if (btn) btn.disabled = true;
  const report = buildLocalReviewReport(setupData, records, examQuestions);
  try {
    if (setupData.gasApiUrl && window.scannerExamBridge?.post) {
      const payload = {
        targetTab: setupData.className || "",
        examName: setupData.examName || "逐題答題檢討",
        examDate: setupData.examDate || "",
        passScore: setupData.passScore ?? 60,
        scoringRules: setupData.scoringRules || [],
        answerKey: setupData.answerKey || {},
        records: records.map(({ photoId, ...rec }) => rec),
        examQuestions
      };
      const res = await window.scannerExamBridge.post("scannerPublishReview", payload, setupData.gasApiUrl);
      const publishedReport = res.review || report;
      if (window.scannerExam) {
        window.scannerExam.showReport(publishedReport, res.reviewToken, setupData.gasApiUrl,
          () => window.scannerExamBridge.post("scannerPublishReview", { ...payload, existingReviewToken: res.reviewToken }, setupData.gasApiUrl),
          { studentOpen: res.studentOpen !== false });
      }
      const reviewLink = id("examOpenReview")?.href || "";
      const studentLink = id("examOpenStudentReview")?.href || "";
      if (reviewLink) saveReviewHistoryEntry(publishedReport.title, publishedReport.date, reviewLink, { studentUrl: studentLink, token: res.reviewToken, isGas: true, studentOpen: res.studentOpen !== false });
    } else {
      const { cloudToken } = await publishCloudReview(report);
      if (window.scannerExam) {
        window.scannerExam.showCloudReport(report, cloudToken);
      }
    }
    id("examReport")?.scrollIntoView({ block: "start", behavior: "smooth" });
  } catch (err) {
    alert("❌ " + (err.message || "無法建立大屏檢討頁"));
  } finally {
    if (btn) btn.disabled = false;
  }
}

async function pushReviewUrlToTarget(targetCfg, roomId, reviewUrl, clientId) {
  const lockResp = await fetch(`${targetCfg.rtdb}/screenLocks/${encodeURIComponent(roomId)}.json`, { cache: "no-store" });
  if (lockResp.ok) {
    const lockData = await lockResp.json().catch(() => null);
    if (lockData && lockData.locked === true && lockData.ownerId && lockData.ownerId !== clientId) {
      return { ok: false, locked: true, label: targetCfg.label };
    }
  }

  const putResp = await fetch(`${targetCfg.rtdb}/screens/${encodeURIComponent(roomId)}.json`, {
    method: "PUT",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({
      mode: "url",
      url: reviewUrl,
      senderId: clientId,
      updatedAt: Date.now()
    })
  });
  if (!putResp.ok) {
    return { ok: false, locked: false, label: targetCfg.label, error: `HTTP ${putResp.status}` };
  }
  return { ok: true, locked: false, label: targetCfg.label };
}

async function handlePushToBigScreen() {
  const roomInput = id("screenPushRoomPin");
  const targetSel = id("screenPushTarget");
  const reviewAnchor = id("examOpenReview");
  const roomId = String(roomInput ? roomInput.value : "").trim();
  const reviewUrl = reviewAnchor ? reviewAnchor.href : "";

  if (!roomId || !/^[A-Za-z0-9_-]{3,16}$/.test(roomId)) {
    setScreenPushStatus("⚠️ 請輸入大屏上顯示的房間碼（例如 6 位數 PIN 碼）。", "warn");
    if (roomInput) roomInput.focus();
    return;
  }
  if (!reviewUrl || !reviewUrl.includes("review.html")) {
    setScreenPushStatus("⚠️ 尚未產生檢討網址，請先送出成績或點擊「📺 產生免登入大屏檢討頁」。", "warn");
    return;
  }

  try { localStorage.setItem(LS_ROOM_KEY, roomId); } catch {}
  updateMobileRemoteShortcut(roomId);

  const mode = targetSel ? targetSel.value : "auto";
  const targets = mode === "remote"
    ? [SCREEN_TARGETS.remote]
    : mode === "pusher"
      ? [SCREEN_TARGETS.pusher]
      : [SCREEN_TARGETS.remote, SCREEN_TARGETS.pusher];

  const btn = id("btnPushToBigScreen");
  if (btn) btn.disabled = true;
  setScreenPushStatus(`🚀 正在推送檢討頁至大屏房間 ${roomId}...`, "info");

  try {
    const clientId = getClientId();
    const results = await Promise.all(targets.map(t => pushReviewUrlToTarget(t, roomId, reviewUrl, clientId)));
    const okList = results.filter(r => r.ok);
    const lockedList = results.filter(r => r.locked);

    if (okList.length > 0) {
      const names = okList.map(r => r.label).join(" 與 ");
      const lockNote = lockedList.length > 0 ? `（註：${lockedList.map(r => r.label).join("、")} 目前由其他裝置鎖定）` : "";
      setScreenPushStatus(`✅ 已成功推送檢討頁至房間 ${roomId}（${names}）！${lockNote}`, "ok");
    } else if (lockedList.length > 0) {
      setScreenPushStatus(`🔒 房間 ${roomId} 已被其他手機鎖定，請先於大屏或原主控手機解除鎖定後再推。`, "warn");
    } else {
      setScreenPushStatus("❌ 推送失敗，請確認網路連線或改用「複製檢討網址」貼上。", "err");
    }
  } catch (err) {
    setScreenPushStatus("❌ 推送發生錯誤：" + (err.message || String(err)), "err");
  } finally {
    if (btn) btn.disabled = false;
  }
}

function updateMobileRemoteShortcut(roomId) {
  const link = id("openScreenRemoteMobile");
  if (!link) return;
  const cleanRoom = String(roomId || "").trim();
  link.href = cleanRoom
    ? `${SCREEN_TARGETS.remote.mobileUrl}?id=${encodeURIComponent(cleanRoom)}`
    : SCREEN_TARGETS.remote.mobileUrl;
}

function setupRelayAndScreenPush() {
  const btnPushExam = id("btnRelayPushExam");
  const btnPullExam = id("btnRelayPullExam");
  const btnCopyRelay = id("btnCopyRelayUrl");
  const btnCloudReview = id("btnPublishCloudReview");
  const btnBigScreen = id("btnPushToBigScreen");
  const roomInput = id("screenPushRoomPin");

  if (btnPushExam) btnPushExam.onclick = createExamRelayCode;
  if (btnPullExam) btnPullExam.onclick = () => pullExamRelayCode();
  if (btnCopyRelay) {
    btnCopyRelay.onclick = () => {
      const val = id("relayShareUrlInput")?.value || "";
      if (val && window.scannerExamBridge) window.scannerExamBridge.copy(val, "btnCopyRelayUrl");
    };
  }
  if (btnCloudReview) btnCloudReview.onclick = generateStandaloneCloudReview;
  if (btnBigScreen) btnBigScreen.onclick = handlePushToBigScreen;

  if (roomInput) {
    try {
      const savedRoom = localStorage.getItem(LS_ROOM_KEY) || "";
      if (savedRoom) roomInput.value = savedRoom;
    } catch {}
    updateMobileRemoteShortcut(roomInput.value);
    roomInput.addEventListener("input", () => updateMobileRemoteShortcut(roomInput.value));
  }

  renderReviewHistoryPanel();

  // 暴露雲端檢討頁發布方法給 exam.mjs 與 index.html 共用
  window.scannerCloudRelay = {
    publishCloudReview,
    buildCloudReviewUrl,
    buildCloudStudentReviewUrl,
    buildLocalReviewReport,
    saveReviewHistoryEntry,
    renderReviewHistoryPanel
  };

  // 若網址帶有 ?relay=XXXXXX（例如手機掃描筆電 QR Code 開啟），自動載入試卷！
  const params = new URLSearchParams(location.search);
  const relayCode = (params.get("relay") || "").trim().toUpperCase();
  if (relayCode && /^[A-HJ-NP-Z2-9]{6}$/.test(relayCode)) {
    pullExamRelayCode(relayCode);
  }
}

setupRelayAndScreenPush();
