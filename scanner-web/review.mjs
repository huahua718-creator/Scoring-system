import { LETTERS, scannerReviewApi } from "./exam-core.mjs";
import { renderSafeTableElement } from "./table-safe.mjs";

const id = name => document.getElementById(name);
const cap = side => side === "left" ? "Left" : "Right";
const otherSide = side => side === "left" ? "right" : "left";

let report;
let displayQuestions = [];
const panes = {
  left: { index: -1, reveal: false },
  right: { index: -1, reveal: false }
};
let activeSide = "left";
let fontScale = 1;
let penActive = false;
let penColor = "#ef4444";
let penWidth = 3.5;
let penAlpha = 1;
let canvasObserver = null;

const select = id("questionSelect");
const sortSelect = id("sortSelect");

function node(tag, name, text) {
  const item = document.createElement(tag);
  if (name) item.className = name;
  if (text !== undefined) item.textContent = text;
  return item;
}

function percent(count) {
  return report.count ? Math.round(count * 1000 / report.count) / 10 : 0;
}

function openLightbox(src) {
  if (!src) return;
  id("imgLightboxTarget").src = src;
  id("imgLightbox").hidden = false;
}

function setFontScale(next) {
  fontScale = Math.max(0.72, Math.min(1.45, Math.round(next * 100) / 100));
  document.documentElement.style.setProperty("--font-scale", String(fontScale));
  requestAnimationFrame(() => {
    syncPaneCanvasSize("left");
    syncPaneCanvasSize("right");
  });
}

/* =========================================================================
   1. 雙欄獨立觸控／滑鼠標註畫布（尺寸變更保留筆跡、逐段繪製支援螢光筆）
   ========================================================================= */
function syncPaneCanvasSize(side) {
  const suffix = cap(side);
  const stage = id(`paneStage${suffix}`);
  const canvas = id(`drawCanvas${suffix}`);
  if (!stage || !canvas) return;
  const rect = stage.getBoundingClientRect();
  if (!rect.width || !rect.height) return;

  const dpr = Math.min(window.devicePixelRatio || 1, 2);
  const targetW = Math.max(1, Math.round(rect.width * dpr));
  const targetH = Math.max(1, Math.round(rect.height * dpr));
  if (canvas.width === targetW && canvas.height === targetH) return;

  // 若畫布原本有筆跡且尺寸改變（例如字體縮放、圖片載入或展開正解），先備份再貼回
  let backup = null;
  if (canvas.width > 0 && canvas.height > 0 && canvas.dataset.hasInk === "1") {
    backup = document.createElement("canvas");
    backup.width = canvas.width;
    backup.height = canvas.height;
    backup.getContext("2d").drawImage(canvas, 0, 0);
  }

  canvas.width = targetW;
  canvas.height = targetH;
  const ctx = canvas.getContext("2d");
  ctx.setTransform(dpr, 0, 0, dpr, 0, 0);

  if (backup) {
    ctx.save();
    ctx.setTransform(1, 0, 0, 1, 0, 0);
    ctx.drawImage(backup, 0, 0, targetW, targetH);
    ctx.restore();
  }
}

function clearPaneCanvas(side) {
  const canvas = id(`drawCanvas${cap(side)}`);
  if (!canvas) return;
  const ctx = canvas.getContext("2d");
  ctx.save();
  ctx.setTransform(1, 0, 0, 1, 0, 0);
  ctx.clearRect(0, 0, canvas.width, canvas.height);
  ctx.restore();
  canvas.dataset.hasInk = "0";
}

function clearAllCanvases() {
  clearPaneCanvas("left");
  clearPaneCanvas("right");
}

function setPenMode(active) {
  penActive = Boolean(active);
  ["left", "right"].forEach(side => {
    const suffix = cap(side);
    const canvas = id(`drawCanvas${suffix}`);
    const stage = id(`paneStage${suffix}`);
    if (canvas) canvas.classList.toggle("drawing-active", penActive);
    if (stage) stage.classList.toggle("drawing-active", penActive);
    if (penActive) syncPaneCanvasSize(side);
  });
  const btn = id("togglePen");
  const bar = id("penBar");
  if (btn) btn.classList.toggle("active", penActive);
  if (bar) bar.hidden = !penActive;
}

function bindCanvasDrawing(side) {
  const canvas = id(`drawCanvas${cap(side)}`);
  if (!canvas) return;
  let drawing = false;
  let activePointerId = null;
  let lastPos = null;

  const getPos = (e) => {
    const rect = canvas.getBoundingClientRect();
    return { x: e.clientX - rect.left, y: e.clientY - rect.top };
  };

  canvas.addEventListener("pointerdown", e => {
    if (!penActive) return;
    if (e.pointerType === "mouse" && e.button !== 0) return;
    e.preventDefault();
    syncPaneCanvasSize(side);
    try { canvas.setPointerCapture(e.pointerId); } catch {}
    drawing = true;
    activePointerId = e.pointerId;
    const pos = getPos(e);
    lastPos = pos;

    // 單點也能留下圓點標記
    const ctx = canvas.getContext("2d");
    ctx.save();
    ctx.globalAlpha = penAlpha;
    ctx.fillStyle = penColor;
    ctx.beginPath();
    ctx.arc(pos.x, pos.y, Math.max(1.5, penWidth / 2), 0, Math.PI * 2);
    ctx.fill();
    ctx.restore();
    canvas.dataset.hasInk = "1";
  });

  canvas.addEventListener("pointermove", e => {
    if (!drawing || !penActive) return;
    if (activePointerId !== null && e.pointerId !== activePointerId) return;
    e.preventDefault();
    const pos = getPos(e);
    if (!lastPos) { lastPos = pos; return; }
    const ctx = canvas.getContext("2d");
    ctx.save();
    ctx.globalAlpha = penAlpha;
    ctx.strokeStyle = penColor;
    ctx.lineWidth = penWidth;
    ctx.lineCap = "round";
    ctx.lineJoin = "round";
    ctx.beginPath();
    ctx.moveTo(lastPos.x, lastPos.y);
    ctx.lineTo(pos.x, pos.y);
    ctx.stroke();
    ctx.restore();
    lastPos = pos;
    canvas.dataset.hasInk = "1";
  });

  const endStroke = (e) => {
    if (!drawing) return;
    if (activePointerId !== null && e.pointerId !== activePointerId) return;
    try { canvas.releasePointerCapture(e.pointerId); } catch {}
    drawing = false;
    activePointerId = null;
    lastPos = null;
  };
  canvas.addEventListener("pointerup", endStroke);
  canvas.addEventListener("pointercancel", endStroke);
  canvas.addEventListener("lostpointercapture", () => {
    drawing = false;
    activePointerId = null;
    lastPos = null;
  });
}

function setupDrawCanvases() {
  bindCanvasDrawing("left");
  bindCanvasDrawing("right");

  document.querySelectorAll(".pen-swatch").forEach(btn => {
    btn.onclick = () => {
      document.querySelectorAll(".pen-swatch").forEach(b => b.classList.remove("selected"));
      btn.classList.add("selected");
      penColor = btn.dataset.color || "#ef4444";
      penWidth = Number(btn.dataset.width || 3.5);
      penAlpha = Number(btn.dataset.alpha || 1);
    };
  });
  id("penClear").onclick = clearAllCanvases;
  id("penDone").onclick = () => setPenMode(false);
  id("paneClearLeft").onclick = (e) => { e.stopPropagation(); clearPaneCanvas("left"); };
  id("paneClearRight").onclick = (e) => { e.stopPropagation(); clearPaneCanvas("right"); };

  if (typeof ResizeObserver === "function") {
    canvasObserver = new ResizeObserver(entries => {
      entries.forEach(entry => {
        if (entry.target.id === "paneStageLeft") syncPaneCanvasSize("left");
        else if (entry.target.id === "paneStageRight") syncPaneCanvasSize("right");
      });
    });
    const sl = id("paneStageLeft"), sr = id("paneStageRight");
    if (sl) canvasObserver.observe(sl);
    if (sr) canvasObserver.observe(sr);
  }
  window.addEventListener("resize", () => {
    syncPaneCanvasSize("left");
    syncPaneCanvasSize("right");
  });
}

/* =========================================================================
   2. 雙欄狀態、排序、快速題號膠囊與左右輪流渲染
   ========================================================================= */
function renderPills() {
  const pillsBox = id("questionPills");
  if (!pillsBox) return;
  const activeIdx = panes[activeSide].index;
  const otherIdx = panes[otherSide(activeSide)].index;
  pillsBox.replaceChildren(...displayQuestions.map((q, idx) => {
    const errRate = q.wrong !== null && report.count ? percent(q.wrong) : 0;
    const cls = ["q-pill"];
    if (errRate >= 50) cls.push("err-high");
    else if (errRate >= 25) cls.push("err-mid");
    if (idx === activeIdx) cls.push("active");
    else if (idx === otherIdx) cls.push("on-screen");
    const btn = node("button", cls.join(" "), `${q.number}`);
    btn.type = "button";
    const where = idx === activeIdx ? "（目前焦點）" : (idx === otherIdx ? "（顯示於另一欄）" : "");
    btn.title = `第 ${q.number} 題` + (q.wrong !== null && report.count ? `（錯 ${errRate}%）` : "") + where;
    btn.onclick = () => move(idx);
    return btn;
  }));
}

function updateNavControls() {
  const state = panes[activeSide];
  const activeQ = state.index >= 0 ? displayQuestions[state.index] : null;
  if (activeQ) select.value = state.index;
  id("previous").disabled = state.index <= 0;
  id("next").disabled = state.index < 0 || state.index >= displayQuestions.length - 1;

  const revealButton = id("showCorrect");
  revealButton.disabled = !activeQ || !activeQ.correct;
  revealButton.textContent = state.reveal ? "隱藏正解" : "顯示正解";
  revealButton.setAttribute("aria-pressed", String(state.reveal));

  id("paneLeft")?.classList.toggle("is-active", activeSide === "left");
  id("paneRight")?.classList.toggle("is-active", activeSide === "right");
  renderPills();
}

function renderPane(side) {
  const suffix = cap(side);
  const state = panes[side];
  const question = state.index >= 0 ? displayQuestions[state.index] : null;

  const emptyEl = id(`paneEmpty${suffix}`);
  const articleEl = id(`paneArticle${suffix}`);
  const badgeEl = id(`paneBadge${suffix}`);
  const revealBtn = id(`paneReveal${suffix}`);

  if (!question) {
    if (emptyEl) emptyEl.hidden = false;
    if (articleEl) articleEl.hidden = true;
    if (badgeEl) badgeEl.textContent = side === "left" ? "等待題目" : "等待下一題";
    if (revealBtn) {
      revealBtn.disabled = true;
      revealBtn.textContent = "顯示正解";
      revealBtn.setAttribute("aria-pressed", "false");
    }
    requestAnimationFrame(() => syncPaneCanvasSize(side));
    return;
  }

  if (emptyEl) emptyEl.hidden = true;
  if (articleEl) articleEl.hidden = false;
  if (badgeEl) badgeEl.textContent = `第 ${question.number} 題`;
  if (revealBtn) {
    revealBtn.disabled = !question.correct;
    revealBtn.textContent = state.reveal ? "隱藏正解" : "顯示正解";
    revealBtn.setAttribute("aria-pressed", String(state.reveal));
  }

  const gTblEl = renderSafeTableElement(question.groupTableData || question.groupTableHtml);
  const hasGroup = Boolean(question.groupLabel || question.groupStem || question.groupFigure || gTblEl);
  const groupBox = id(`groupBox${suffix}`);
  if (groupBox) {
    groupBox.hidden = !hasGroup;
    id(`groupLabel${suffix}`).textContent = question.groupLabel || "";
    id(`groupStem${suffix}`).textContent = question.groupStem || "";
    const gFig = id(`groupFigure${suffix}`);
    gFig.hidden = !question.groupFigure;
    if (question.groupFigure) {
      gFig.src = question.groupFigure;
      gFig.onclick = (e) => { e.stopPropagation(); openLightbox(question.groupFigure); };
    } else gFig.removeAttribute("src");
    const gTbl = id(`groupTable${suffix}`);
    gTbl.hidden = !gTblEl;
    gTbl.replaceChildren(...(gTblEl ? [gTblEl] : []));
  }

  const errBadge = question.wrong !== null && report.count ? `（錯 ${percent(question.wrong)}%）` : "";
  id(`stem${suffix}`).textContent = `第 ${question.number} 題${errBadge}${question.stem ? "｜" + question.stem : "｜未匯入題幹"}`;
  const figure = id(`figure${suffix}`);
  figure.hidden = !question.figure;
  if (question.figure) {
    figure.src = question.figure;
    figure.onclick = (e) => { e.stopPropagation(); openLightbox(question.figure); };
  } else figure.removeAttribute("src");

  const tableBox = id(`tableBox${suffix}`);
  const tblEl = renderSafeTableElement(question.tableData || question.tableHtml);
  if (tableBox) {
    tableBox.hidden = !tblEl;
    tableBox.replaceChildren(...(tblEl ? [tblEl] : []));
  }

  const options = id(`options${suffix}`);
  options.replaceChildren();
  question.counts.forEach((count, i) => {
    if (i >= question.options.length && !count) return;
    const letter = LETTERS[i];
    const isCorrect = state.reveal && question.correct === letter;
    const row = node("div", "choice" + (isCorrect ? " is-correct" : ""));
    const choice = question.options[i] || (question.stem ? "原卷無此選項" : "");
    const optFig = Array.isArray(question.optionFigures) ? question.optionFigures[i] : "";
    const choiceBody = node("span", "choice-text");
    const textPart = choice + (isCorrect ? " ✓ 正解" : "");
    if (textPart) choiceBody.append(document.createTextNode(textPart));
    if (optFig) {
      const img = node("img", "");
      img.src = optFig;
      img.alt = `選項 ${letter} 圖`;
      img.onclick = (e) => { e.stopPropagation(); openLightbox(optFig); };
      choiceBody.append(img);
    }
    const bar = node("progress", "bar");
    bar.max = report.count || 1;
    bar.value = count;
    bar.setAttribute("aria-label", `選擇 ${letter} 的人數`);
    row.append(
      node("span", "letter", letter),
      choiceBody,
      node("span", "choice-stat", `${count} 人（${percent(count)}%）`),
      bar
    );
    options.append(row);
  });

  id(`answerMeta${suffix}`).textContent = `未作答 ${question.blank} 人（${percent(question.blank)}%）` +
    (state.reveal && question.correct === "*"
      ? "　·　🎁 本題送分（全體給分）"
      : (state.reveal && question.wrong !== null ? `　·　答錯（含未作答）${question.wrong} 人（${percent(question.wrong)}%）` : ""));

  requestAnimationFrame(() => syncPaneCanvasSize(side));
}

function applySort(mode) {
  const list = [...(report?.questions || [])];
  if (mode === "wrong") {
    list.sort((a, b) => (b.wrong ?? -1) - (a.wrong ?? -1) || a.number - b.number);
  } else {
    list.sort((a, b) => a.number - b.number);
  }
  displayQuestions = list;
  select.replaceChildren(...displayQuestions.map((question, idx) => {
    const errText = question.wrong !== null && report.count ? `（錯 ${percent(question.wrong)}%）` : "";
    return new Option(`第 ${question.number} 題${errText}`, idx);
  }));
  panes.left = { index: displayQuestions.length ? 0 : -1, reveal: false };
  panes.right = { index: -1, reveal: false };
  activeSide = "left";
  clearAllCanvases();
  renderPane("left");
  renderPane("right");
  updateNavControls();
}

function focusPane(side) {
  if (panes[side].index < 0 || activeSide === side) return;
  activeSide = side;
  updateNavControls();
}

function toggleReveal(side) {
  if (panes[side].index < 0) return;
  activeSide = side;
  panes[side].reveal = !panes[side].reveal;
  renderPane(side);
  updateNavControls();
}

function move(next) {
  if (next < 0 || next >= displayQuestions.length) return;
  if (next === panes[activeSide].index) return;

  // 若目標題目已顯示在另一欄，直接切換焦點至該欄（保留批註不誤清）
  const alt = otherSide(activeSide);
  if (panes[alt].index === next) {
    activeSide = alt;
    updateNavControls();
    return;
  }

  // 左右輪流顯示，並僅清除即將被替換那一欄的批註
  const targetSide = alt;
  panes[targetSide] = { index: next, reveal: false };
  activeSide = targetSide;
  clearPaneCanvas(targetSide);
  renderPane(targetSide);
  updateNavControls();
  if (window.innerWidth < 900) {
    id(`stem${cap(targetSide)}`)?.focus({ preventScroll: true });
    window.scrollTo(0, 0);
  }
}

/* =========================================================================
   3. 全卷作答統計總表
   ========================================================================= */
function renderStatsOverview() {
  const qs = [...report.questions].sort((a, b) => a.number - b.number);
  const scoredQs = qs.filter(q => q.wrong !== null && report.count > 0);
  const avgCorrectRate = scoredQs.length
    ? Math.round((scoredQs.reduce((s, q) => s + (report.count - q.wrong) / report.count, 0) / scoredQs.length) * 1000) / 10
    : 0;
  const hardest = [...scoredQs].sort((a, b) => b.wrong - a.wrong || a.number - b.number).slice(0, 3);
  const hardestText = hardest.length
    ? hardest.map(q => `Q${q.number} (${percent(q.wrong)}%)`).join("、")
    : "—";

  const cards = [
    { k: "作答人數", v: `${report.count} 人` },
    { k: "測驗題數", v: `${qs.length} 題` },
    { k: "全卷平均答對率", v: scoredQs.length ? `${avgCorrectRate}%` : "—" },
    { k: "錯誤率前三名", v: hardestText }
  ];
  id("summaryCards").replaceChildren(...cards.map(c => {
    const box = node("div", "summary-card");
    box.append(node("div", "k", c.k), node("div", "v", c.v));
    return box;
  }));

  const tbody = id("statsTableBody");
  tbody.replaceChildren(...qs.map(q => {
    const tr = document.createElement("tr");
    const isBonus = q.correct === "*";
    const errRate = isBonus ? 0 : (q.wrong !== null && report.count ? percent(q.wrong) : null);
    const okRate = isBonus ? 100 : (errRate !== null ? Math.round((100 - errRate) * 10) / 10 : null);
    const correctIdx = isBonus ? -1 : (q.correct ? LETTERS.indexOf(q.correct) : -1);

    let topDistractorIdx = -1, topDistractorCnt = 0;
    q.counts.forEach((cnt, i) => {
      if (i !== correctIdx && cnt > topDistractorCnt) {
        topDistractorCnt = cnt;
        topDistractorIdx = i;
      }
    });

    const errClass = errRate === null ? "" : (errRate >= 50 ? "high" : (errRate >= 25 ? "mid" : "low"));
    tr.append(
      node("td", "", `第 ${q.number} 題`),
      node("td", "cell-correct", isBonus ? "送分" : (q.correct || "—")),
      node("td", "", okRate !== null ? `${okRate}%` : "—")
    );
    const errTd = document.createElement("td");
    errTd.append(node("span", `err-badge ${errClass}`, errRate !== null ? `${errRate}%` : "—"));
    tr.append(errTd);

    for (let i = 0; i < 5; i++) {
      const cnt = q.counts[i] || 0;
      const cls = i === correctIdx ? "cell-correct" : (i === topDistractorIdx && cnt > 0 ? "cell-distractor" : "");
      tr.append(node("td", cls, `${cnt} (${percent(cnt)}%)`));
    }
    tr.append(node("td", "", `${q.blank}`));

    tr.onclick = () => {
      switchView("question");
      const targetIdx = displayQuestions.findIndex(item => item.number === q.number);
      if (targetIdx >= 0) move(targetIdx);
    };
    return tr;
  }));
}

function switchView(mode) {
  const isStats = mode === "stats";
  id("questionView").hidden = isStats;
  id("statsView").hidden = !isStats;
  id("tabQuestion").classList.toggle("active", !isStats);
  id("tabStats").classList.toggle("active", isStats);
  if (isStats) setPenMode(false);
}

/* =========================================================================
   4. 一鍵匯出／列印「全卷統計總表＋逐題檢討 PDF」
   ========================================================================= */
async function exportFullPdf() {
  if (!report) return;
  const sheet = id("printAllSheet");
  const qs = [...displayQuestions];
  const title = node("h1", "", `${report.title}｜作答統計與逐題檢討`);
  const meta = node("div", "p-meta", [report.date, `${report.count} 份答卷`, `共 ${qs.length} 題`].filter(Boolean).join("　·　"));

  const tbl = node("table", "p-stats");
  tbl.innerHTML = `<thead><tr><th>題號</th><th>正解</th><th>錯誤率</th><th>A</th><th>B</th><th>C</th><th>D</th><th>E</th><th>未作答</th></tr></thead>`;
  const tb = document.createElement("tbody");
  [...report.questions].sort((a, b) => a.number - b.number).forEach(q => {
    const tr = document.createElement("tr");
    const isBonus = q.correct === "*";
    const errText = isBonus ? "0%" : (q.wrong !== null && report.count ? `${percent(q.wrong)}%` : "—");
    tr.innerHTML = `<td>${q.number}</td><td><b>${isBonus ? "送分" : (q.correct || "—")}</b></td><td>${errText}</td>` +
      q.counts.map(c => `<td>${c} (${percent(c)}%)</td>`).join("") + `<td>${q.blank}</td>`;
    tb.append(tr);
  });
  tbl.append(tb);

  const statsPage = node("div", "p-page-break");
  statsPage.append(title, meta, tbl);

  const paperTitle = node("h1", "", `${report.title}｜原卷（含答案與作答統計）`);
  const qBlocks = qs.map(q => {
    const card = node("div", "p-q");
    const isBonus = q.correct === "*";
    const errText = isBonus ? "｜送分（全體給分）" : (q.wrong !== null && report.count ? `｜錯 ${q.wrong} 人（${percent(q.wrong)}%）` : "");
    if (q.groupLabel || q.groupStem) {
      card.append(node("div", "", `${q.groupLabel ? q.groupLabel + "：" : ""}${q.groupStem || ""}`));
    }
    if (q.groupFigure) {
      const img = document.createElement("img");
      img.src = q.groupFigure;
      card.append(img);
    }
    const gTblPrint = renderSafeTableElement(q.groupTableData || q.groupTableHtml);
    if (gTblPrint) {
      const gtw = node("div", "table-wrap");
      gtw.append(gTblPrint);
      card.append(gtw);
    }
    const h3 = document.createElement("h3");
    h3.append(
      document.createTextNode(`${q.number}. `),
      node("span", "p-ans", `(${isBonus ? "送分" : (q.correct || " ")})`),
      document.createTextNode(` ${q.stem || ""}${errText}`)
    );
    card.append(h3);
    if (q.figure) {
      const img = document.createElement("img");
      img.src = q.figure;
      card.append(img);
    }
    const qTblPrint = renderSafeTableElement(q.tableData || q.tableHtml);
    if (qTblPrint) {
      const tw = node("div", "table-wrap");
      tw.append(qTblPrint);
      card.append(tw);
    }
    q.counts.forEach((cnt, i) => {
      if (i >= q.options.length && !cnt) return;
      const letter = LETTERS[i];
      const isOk = !isBonus && q.correct === letter;
      const line = node("div", "p-opt" + (isOk ? " ok" : ""),
        `(${letter}) ${q.options[i] || ""} ── ${cnt} 人（${percent(cnt)}%）${isOk ? " ✓ 正解" : ""}`);
      if (q.optionFigures && q.optionFigures[i]) {
        const img = document.createElement("img");
        img.src = q.optionFigures[i];
        line.append(img);
      }
      card.append(line);
    });
    return card;
  });

  sheet.replaceChildren(statsPage, paperTitle, ...qBlocks);
  await Promise.all([...sheet.querySelectorAll("img")].map(img => img.decode().catch(() => {})));
  window.print();
}

async function start() {
  try {
    const params = new URLSearchParams(location.hash.slice(1));
    const cloudToken = params.get("cloud");
    const gasToken = params.get("token");
    let response;

    if (cloudToken) {
      if (!/^[a-f0-9]{32}$/.test(cloudToken)) throw new Error("請開啟完整的雲端檢討網址。");
      const apiUrl = new URL("/api/review", location.origin);
      apiUrl.search = new URLSearchParams({ token: cloudToken }).toString();
      response = await fetch(apiUrl, { credentials: "omit", referrerPolicy: "no-referrer" });
    } else {
      if (!/^[a-f0-9]{32}$/.test(gasToken || "")) throw new Error("請開啟從讀卡頁複製的完整檢討網址。");
      const api = scannerReviewApi(params.get("api"));
      api.search = new URLSearchParams({ action: "scannerReview", token: gasToken }).toString();
      response = await fetch(api, { credentials: "omit", referrerPolicy: "no-referrer" });
    }

    const data = await response.json();
    if (!response.ok || !data.success) throw new Error(data.message || "無法取得這份檢討。");
    report = data.review;
    id("title").textContent = report.title;
    id("reportMeta").textContent = [report.date, `${report.count} 份答卷`, `共 ${report.questions.length} 題`].filter(Boolean).join("　·　");
    if (!report.questions.length) {
      id("loading").textContent = "這次測驗沒有可顯示的題目。";
      return;
    }

    id("previous").onclick = () => move(panes[activeSide].index - 1);
    id("next").onclick = () => move(panes[activeSide].index + 1);
    select.onchange = () => move(Number(select.value));
    if (sortSelect) sortSelect.onchange = () => applySort(sortSelect.value);
    id("showCorrect").onclick = () => toggleReveal(activeSide);
    id("paneRevealLeft").onclick = (e) => { e.stopPropagation(); toggleReveal("left"); };
    id("paneRevealRight").onclick = (e) => { e.stopPropagation(); toggleReveal("right"); };
    id("paneHeaderLeft").onclick = () => focusPane("left");
    id("paneHeaderRight").onclick = () => focusPane("right");
    id("paneArticleLeft").onclick = () => { if (!penActive) focusPane("left"); };
    id("paneArticleRight").onclick = () => { if (!penActive) focusPane("right"); };

    id("tabQuestion").onclick = () => switchView("question");
    id("tabStats").onclick = () => switchView("stats");
    id("fontDown").onclick = () => setFontScale(fontScale - 0.1);
    id("fontUp").onclick = () => setFontScale(fontScale + 0.1);
    id("togglePen").onclick = () => setPenMode(!penActive);
    id("exportPdf").onclick = () => exportFullPdf();
    id("imgLightbox").onclick = () => { id("imgLightbox").hidden = true; };

    setupDrawCanvases();
    renderStatsOverview();

    addEventListener("keydown", event => {
      if (event.target.matches?.("select, input, textarea")) return;
      if (event.key === "ArrowLeft") move(panes[activeSide].index - 1);
      if (event.key === "ArrowRight") move(panes[activeSide].index + 1);
      if (event.key === "Escape") id("imgLightbox").hidden = true;
    });

    const inIframe = window.self !== window.top;
    if (inIframe) document.body.classList.add("in-iframe");
    if (!inIframe && document.fullscreenEnabled && document.documentElement.requestFullscreen) {
      id("fullscreen").hidden = false;
      id("fullscreen").onclick = async () => {
        try {
          if (document.fullscreenElement) await document.exitFullscreen();
          else await document.documentElement.requestFullscreen();
        } catch {}
      };
      document.addEventListener("fullscreenchange", () => {
        id("fullscreen").textContent = document.fullscreenElement ? "離開全螢幕" : "⛶ 全螢幕";
      });
    }

    applySort(sortSelect ? sortSelect.value : "number");
    id("loading").hidden = true;
    id("reviewContent").hidden = false;
  } catch (error) {
    id("loading").textContent = error.message || "無法載入檢討資料。";
  }
}

start();
