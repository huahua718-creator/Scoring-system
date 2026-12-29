import { LETTERS, scannerReviewApi } from "./exam-core.mjs";
import { renderSafeTableElement } from "./table-safe.mjs";

const id = name => document.getElementById(name);
const cap = side => side === "left" ? "Left" : "Right";
const otherSide = side => side === "left" ? "right" : "left";
const DUAL_MODE_LS_KEY = "omr_review_dual_mode";
const DOCK_CORNER_LS_KEY = "omr_review_dock_corner";

let report;
let displayQuestions = [];
let dualMode = false;
let dockCorner = "left";
const panes = {
  left: { index: -1, reveal: false },
  right: { index: -1, reveal: false }
};
let activeSide = "left";
let currentView = "question";
let dockMinimized = false;
let fontScale = 1;
let penActive = false;
let penColor = "#ef4444";
let penWidth = 3.5;
let penAlpha = 1;
let layoutObserver = null;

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

function syncDockOffset() {
  const dock = id("floatingDock");
  if (!dock) return;
  const inIframe = document.body.classList.contains("in-iframe");
  const topPx = inIframe ? 46 : 10;
  const rect = dock.getBoundingClientRect();
  const offset = Math.max(48, Math.ceil(topPx + rect.height));
  document.documentElement.style.setProperty("--dock-offset", `${offset}px`);
}

function setDockMinimized(min) {
  dockMinimized = Boolean(min);
  id("dockExpanded").hidden = dockMinimized;
  id("dockMinimized").hidden = !dockMinimized;
  if (dockMinimized) closeDockMoreMenu();
  requestAnimationFrame(() => {
    syncDockOffset();
    syncAllCanvasSizes();
  });
}

function closeDockMoreMenu() {
  const menu = id("dockMoreMenu");
  const btn = id("btnDockMore");
  if (menu) menu.hidden = true;
  if (btn) btn.setAttribute("aria-expanded", "false");
}

function toggleDockMoreMenu(e) {
  if (e) e.stopPropagation();
  const menu = id("dockMoreMenu");
  const btn = id("btnDockMore");
  if (!menu || !btn) return;
  const open = menu.hidden;
  menu.hidden = !open;
  btn.setAttribute("aria-expanded", String(open));
}

function setDockCorner(corner, save = true) {
  dockCorner = corner === "right" ? "right" : "left";
  id("floatingDock")?.classList.toggle("dock-right", dockCorner === "right");
  const btn = id("miniCornerToggle");
  if (btn) btn.title = dockCorner === "right" ? "移至左上角" : "移至右上角";
  if (save) {
    try { localStorage.setItem(DOCK_CORNER_LS_KEY, dockCorner); } catch {}
  }
}

function setFontScale(next) {
  fontScale = Math.max(0.72, Math.min(1.45, Math.round(next * 100) / 100));
  document.documentElement.style.setProperty("--font-scale", String(fontScale));
  requestAnimationFrame(syncAllCanvasSizes);
}

/* =========================================================================
   1. 單／雙欄獨立觸控／滑鼠手寫畫布（涵蓋題目與下方大面積空白板書區）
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

function syncAllCanvasSizes() {
  syncPaneCanvasSize("left");
  if (dualMode) syncPaneCanvasSize("right");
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
  if (dualMode) clearPaneCanvas("right");
}

function setPenMode(active) {
  penActive = Boolean(active);
  ["left", "right"].forEach(side => {
    const suffix = cap(side);
    const canvas = id(`drawCanvas${suffix}`);
    const stage = id(`paneStage${suffix}`);
    if (canvas) canvas.classList.toggle("drawing-active", penActive);
    if (stage) stage.classList.toggle("drawing-active", penActive);
  });
  if (penActive) syncAllCanvasSizes();

  id("togglePen")?.classList.toggle("active", penActive);
  id("miniPen")?.classList.toggle("active", penActive);
  id("penBar").hidden = !penActive;
  id("miniPenTools").hidden = !penActive;
  requestAnimationFrame(syncDockOffset);
}

function selectSwatch(btn) {
  const color = btn.dataset.color || "#ef4444";
  penColor = color;
  penWidth = Number(btn.dataset.width || 3.5);
  penAlpha = Number(btn.dataset.alpha || 1);
  document.querySelectorAll(".pen-swatch").forEach(b => {
    b.classList.toggle("selected", b.dataset.color === color);
  });
}

function bindCanvasDrawing(side) {
  const canvas = id(`drawCanvas${cap(side)}`);
  if (!canvas) return;
  let drawing = false;
  let activePointerId = null;
  let lastPos = null;

  const getPos = e => {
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

  const endStroke = e => {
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
    btn.onclick = () => selectSwatch(btn);
  });
  id("penClear").onclick = clearAllCanvases;
  id("miniClear").onclick = clearAllCanvases;
  id("penDone").onclick = () => setPenMode(false);
  id("paneClearLeft").onclick = e => { e.stopPropagation(); clearPaneCanvas("left"); };
  id("paneClearRight").onclick = e => { e.stopPropagation(); clearPaneCanvas("right"); };

  if (typeof ResizeObserver === "function") {
    layoutObserver = new ResizeObserver(entries => {
      entries.forEach(entry => {
        if (entry.target.id === "floatingDock") syncDockOffset();
        else if (entry.target.id === "paneStageLeft") syncPaneCanvasSize("left");
        else if (entry.target.id === "paneStageRight") syncPaneCanvasSize("right");
      });
    });
    const dock = id("floatingDock");
    const sl = id("paneStageLeft");
    const sr = id("paneStageRight");
    if (dock) layoutObserver.observe(dock);
    if (sl) layoutObserver.observe(sl);
    if (sr) layoutObserver.observe(sr);
  }
  window.addEventListener("resize", () => {
    syncDockOffset();
    syncAllCanvasSizes();
  });
}

/* =========================================================================
   2. 單欄全畫面 ⇄ 雙欄輪流狀態、快速題號膠囊與精簡選項百分比條
   ========================================================================= */
function renderPills() {
  const pillsBox = id("questionPills");
  if (!pillsBox) return;
  const activeIdx = panes[activeSide].index;
  const otherIdx = dualMode ? panes[otherSide(activeSide)].index : -1;
  pillsBox.replaceChildren(...displayQuestions.map((q, idx) => {
    const errRate = q.wrong !== null && report.count ? percent(q.wrong) : 0;
    const cls = ["q-pill"];
    if (errRate >= 50) cls.push("err-high");
    else if (errRate >= 25) cls.push("err-mid");
    if (idx === activeIdx) cls.push("active");
    else if (dualMode && idx === otherIdx) cls.push("on-screen");
    const btn = node("button", cls.join(" "), `${q.number}`);
    btn.type = "button";
    const where = dualMode
      ? (idx === activeIdx ? "（目前焦點）" : (idx === otherIdx ? "（顯示於另一欄）" : ""))
      : "";
    btn.title = `第 ${q.number} 題` + (q.wrong !== null && report.count ? `（錯 ${errRate}%）` : "") + where;
    btn.onclick = () => move(idx);
    return btn;
  }));
}

function updateNavControls() {
  const state = panes[activeSide];
  const activeQ = state.index >= 0 ? displayQuestions[state.index] : null;
  if (activeQ) select.value = state.index;

  const prevDisabled = state.index <= 0;
  const nextDisabled = state.index < 0 || state.index >= displayQuestions.length - 1;
  id("previous").disabled = prevDisabled;
  id("next").disabled = nextDisabled;
  id("miniPrev").disabled = prevDisabled;
  id("miniNext").disabled = nextDisabled;

  const revealDisabled = !activeQ || !activeQ.correct;
  const revealBtn = id("showCorrect");
  revealBtn.disabled = revealDisabled;
  revealBtn.textContent = state.reveal ? "隱藏正解" : "顯示正解";
  revealBtn.setAttribute("aria-pressed", String(state.reveal));

  const miniRevealBtn = id("miniReveal");
  miniRevealBtn.disabled = revealDisabled;
  miniRevealBtn.textContent = state.reveal ? "隱藏" : "✓ 正解";
  miniRevealBtn.setAttribute("aria-pressed", String(state.reveal));

  id("miniBadge").textContent = currentView === "stats"
    ? "統計報表"
    : (activeQ ? `第 ${activeQ.number} 題` : "第 — 題");
  id("miniTabToggle").textContent = currentView === "stats" ? "📖" : "📊";

  id("paneLeft")?.classList.toggle("is-active", !dualMode || activeSide === "left");
  id("paneRight")?.classList.toggle("is-active", dualMode && activeSide === "right");
  renderPills();
}

function pickOptionGridClass(question, isDual) {
  const visibleCount = question.options.length || 0;
  const hasOptFigs = Array.isArray(question.optionFigures) && question.optionFigures.some(Boolean);
  if (hasOptFigs || visibleCount === 0) return "options-cols-1";
  const maxLen = Math.max(...question.options.map(o => String(o || "").length), 0);
  if (isDual) {
    return maxLen <= 14 ? "options-cols-2" : "options-cols-1";
  }
  if (visibleCount <= 4 && maxLen <= 12) return "options-cols-4";
  if (maxLen <= 34) return "options-cols-2";
  return "options-cols-1";
}

function renderPane(side) {
  const suffix = cap(side);
  const state = panes[side];
  const question = state.index >= 0 ? displayQuestions[state.index] : null;

  const emptyEl = id(`paneEmpty${suffix}`);
  const articleEl = id(`paneArticle${suffix}`);
  const boardEl = id(`writingBoard${suffix}`);
  const badgeEl = id(`paneBadge${suffix}`);
  const revealBtn = id(`paneReveal${suffix}`);

  if (!question) {
    if (emptyEl) emptyEl.hidden = false;
    if (articleEl) articleEl.hidden = true;
    if (boardEl) boardEl.hidden = true;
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
  if (boardEl) boardEl.hidden = false;
  if (badgeEl) badgeEl.textContent = `第 ${question.number} 題`;
  if (revealBtn) {
    revealBtn.disabled = !question.correct;
    revealBtn.textContent = state.reveal ? "隱藏正解" : "顯示正解";
    revealBtn.setAttribute("aria-pressed", String(state.reveal));
  }

  const gTblEl = renderSafeTableElement(question.groupTableData || question.groupTableHtml);
  const hasGroup = Boolean(question.groupLabel || question.groupStem || question.groupFigure || gTblEl);
  const groupBox = id(`groupBox${suffix}`);
  groupBox.hidden = !hasGroup;
  id(`groupLabel${suffix}`).textContent = question.groupLabel || "";
  id(`groupStem${suffix}`).textContent = question.groupStem || "";
  const gFig = id(`groupFigure${suffix}`);
  gFig.hidden = !question.groupFigure;
  if (question.groupFigure) {
    gFig.src = question.groupFigure;
    gFig.onclick = e => { e.stopPropagation(); openLightbox(question.groupFigure); };
  } else gFig.removeAttribute("src");
  const gTbl = id(`groupTable${suffix}`);
  gTbl.hidden = !gTblEl;
  gTbl.replaceChildren(...(gTblEl ? [gTblEl] : []));

  const heading = id(`stemHeading${suffix}`);
  heading.replaceChildren();
  heading.append(node("span", "stem-num-pill", `第 ${question.number} 題`));
  const isBonus = question.correct === "*";
  if (isBonus) {
    heading.append(node("span", "stem-err-pill low", "送分"));
  } else if (question.wrong !== null && report.count) {
    const errRate = percent(question.wrong);
    const errCls = errRate >= 50 ? "high" : (errRate >= 25 ? "mid" : "low");
    heading.append(node("span", `stem-err-pill ${errCls}`, `錯 ${errRate}%`));
  }
  heading.append(document.createTextNode(question.stem || "未匯入題幹"));

  const figure = id(`figure${suffix}`);
  figure.hidden = !question.figure;
  if (question.figure) {
    figure.src = question.figure;
    figure.onclick = e => { e.stopPropagation(); openLightbox(question.figure); };
  } else figure.removeAttribute("src");

  const tblEl = renderSafeTableElement(question.tableData || question.tableHtml);
  const tableBox = id(`tableBox${suffix}`);
  tableBox.hidden = !tblEl;
  tableBox.replaceChildren(...(tblEl ? [tblEl] : []));

  const options = id(`options${suffix}`);
  options.className = `options ${pickOptionGridClass(question, dualMode)}`;
  options.replaceChildren();
  question.counts.forEach((count, i) => {
    if (i >= question.options.length && !count) return;
    const letter = LETTERS[i];
    const pct = percent(count);
    const isCorrect = state.reveal && question.correct === letter;
    const row = node("div", "choice" + (isCorrect ? " is-correct" : ""));
    row.style.setProperty("--pct", `${Math.max(0, Math.min(100, pct))}%`);

    const mainWrap = node("div", "choice-main");
    mainWrap.append(node("span", "letter", `(${letter})`));
    const choiceText = node("span", "choice-text");
    const labelStr = (question.options[i] || (question.stem ? "原卷無此選項" : "")) + (isCorrect ? " ✓" : "");
    if (labelStr) choiceText.append(document.createTextNode(labelStr));
    const optFig = Array.isArray(question.optionFigures) ? question.optionFigures[i] : "";
    if (optFig) {
      const img = node("img", "");
      img.src = optFig;
      img.alt = `選項 ${letter} 圖`;
      img.onclick = e => { e.stopPropagation(); openLightbox(optFig); };
      choiceText.append(img);
    }
    mainWrap.append(choiceText);

    const statPill = node("span", "choice-stat", `${count}人 ${pct}%`);
    statPill.setAttribute("aria-label", `選擇 ${letter} 共 ${count} 人，佔 ${pct}%`);
    row.append(mainWrap, statPill);
    options.append(row);
  });

  id(`answerMeta${suffix}`).textContent =
    `未作答 ${question.blank} 人（${percent(question.blank)}%）` +
    (state.reveal && isBonus
      ? "　·　🎁 本題送分（全體給分）"
      : (state.reveal && question.wrong !== null ? `　·　答錯（含未作答）${question.wrong} 人（${percent(question.wrong)}%）` : ""));

  const expBox = id(`expBox${suffix}`);
  const expBody = id(`expBody${suffix}`);
  if (expBox && expBody) {
    const expText = String(question.explanation || "").trim();
    expBox.hidden = !expText;
    expBox.open = false;
    expBody.textContent = expText;
  }

  requestAnimationFrame(() => syncPaneCanvasSize(side));
}

function setDualMode(enabled, save = true) {
  const next = Boolean(enabled);
  const changed = next !== dualMode;
  dualMode = next;
  if (save) {
    try { localStorage.setItem(DUAL_MODE_LS_KEY, dualMode ? "1" : "0"); } catch {}
  }

  const chk = id("toggleDualMode");
  if (chk) chk.checked = dualMode;
  const miniBtn = id("miniDualToggle");
  if (miniBtn) {
    miniBtn.classList.toggle("active", dualMode);
    miniBtn.textContent = dualMode ? "◫ 雙欄" : "◫ 單欄";
  }
  id("stageGrid")?.classList.toggle("is-dual", dualMode);

  if (changed && report) {
    if (!dualMode) {
      // 雙欄切回單欄：保留目前焦點題目至左欄，清除右欄
      if (activeSide === "right" && panes.right.index >= 0) {
        panes.left = { ...panes.right };
        clearPaneCanvas("left");
      }
      panes.right = { index: -1, reveal: false };
      clearPaneCanvas("right");
      activeSide = "left";
    }
    renderPane("left");
    renderPane("right");
    updateNavControls();
  }
  requestAnimationFrame(() => {
    syncDockOffset();
    syncAllCanvasSizes();
  });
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
  clearPaneCanvas("left");
  clearPaneCanvas("right");
  renderPane("left");
  renderPane("right");
  updateNavControls();
  requestAnimationFrame(syncDockOffset);
}

function focusPane(side) {
  if (!dualMode) return;
  if (panes[side].index < 0 || activeSide === side) return;
  activeSide = side;
  updateNavControls();
}

function toggleReveal(side) {
  const target = side || activeSide;
  if (panes[target].index < 0) return;
  activeSide = target;
  panes[target].reveal = !panes[target].reveal;
  renderPane(target);
  updateNavControls();
}

function move(next) {
  if (next < 0 || next >= displayQuestions.length) return;
  if (currentView !== "question") switchView("question");
  if (next === panes[activeSide].index) return;

  if (!dualMode) {
    panes.left = { index: next, reveal: false };
    activeSide = "left";
    clearPaneCanvas("left");
    renderPane("left");
    updateNavControls();
    window.scrollTo({ top: 0, behavior: "instant" });
    return;
  }

  // 雙欄模式：若目標題已在另一欄，直接切換焦點不誤清筆跡；否則左右輪流更新
  const alt = otherSide(activeSide);
  if (panes[alt].index === next) {
    activeSide = alt;
    updateNavControls();
    return;
  }
  panes[alt] = { index: next, reveal: false };
  activeSide = alt;
  clearPaneCanvas(alt);
  renderPane(alt);
  updateNavControls();
  if (window.innerWidth < 900) {
    id(`stemHeading${cap(alt)}`)?.focus({ preventScroll: true });
    window.scrollTo({ top: 0, behavior: "instant" });
  }
}

/* =========================================================================
   3. 班級成績統計卡片、分數區間長條圖分布與逐題統計總表
   ========================================================================= */
function renderScoreDistribution(cs) {
  const noteEl = id("scoreDistNote");
  const wrapEl = id("scoreDistChartWrap");
  if (!wrapEl) return;

  if (!cs || !Array.isArray(cs.buckets) || !cs.buckets.length) {
    if (noteEl) noteEl.textContent = "舊版資料無班級分數明細";
    wrapEl.replaceChildren(
      node("div", "score-dist-empty", "這份檢討頁建立於舊版（未含班級分數分布統計）。重新在讀卡系統產生檢討頁即可顯示班級平均與分數區間長條圖。")
    );
    return;
  }

  if (noteEl) {
    noteEl.textContent = `平均 ${cs.average} 分　·　中位數 ${cs.median} 分　·　及格標準 ${cs.passScore} 分`;
  }

  const maxCount = Math.max(1, ...cs.buckets.map(b => b.count || 0));
  const chart = node("div", "score-dist-chart");
  const labels = node("div", "score-dist-labels");

  cs.buckets.forEach((b, idx) => {
    const cnt = Number(b.count) || 0;
    const pct = cs.count ? Math.round((cnt * 1000) / cs.count) / 10 : 0;
    const heightPct = cnt > 0 ? Math.max(6, Math.round((cnt / maxCount) * 100)) : 0;

    const startScore = parseInt(String(b.label).split(/[–\-]/)[0], 10);
    let barCls = "dist-bar";
    if (cnt === 0) barCls += " empty";
    else if (Number.isFinite(startScore) && startScore < cs.passScore) {
      barCls += startScore >= cs.passScore - 10 ? " fail-near" : " fail";
    } else if (Number.isFinite(startScore) && startScore >= 90) {
      barCls += " high";
    } else {
      barCls += " pass";
    }

    const col = node("div", "dist-col");
    if (idx > 0 && cs.passScore === 60 && String(b.label).startsWith("60")) {
      col.classList.add("pass-boundary");
    }
    const val = node("div", "dist-val");
    val.append(document.createTextNode(`${cnt} 人`));
    val.append(node("small", "", `${pct}%`));
    const track = node("div", "dist-bar-track");
    const bar = node("div", barCls);
    bar.style.height = cnt > 0 ? `${heightPct}%` : "3px";
    bar.title = `${b.label} 分：${cnt} 人（${pct}%）`;
    track.append(bar);
    col.append(val, track);
    chart.append(col);

    labels.append(node("div", "", `${b.label} 分`));
  });

  wrapEl.replaceChildren(chart, labels);

  const fsBar = id("fiveStdBar");
  if (fsBar) {
    const fs = cs.fiveStandards;
    if (fs) {
      fsBar.hidden = false;
      const defs = [
        ["頂標", fs.top, "前 12%"],
        ["前標", fs.front, "前 25%"],
        ["均標", fs.average, "前 50%"],
        ["後標", fs.back, "前 75%"],
        ["底標", fs.bottom, "前 88%"]
      ];
      fsBar.replaceChildren(...defs.map(([lbl, val, pct]) => {
        const box = node("div", "");
        box.style.cssText = "background:#f8fafc;border:1px solid #cbd5e1;border-radius:.55rem;padding:.35rem .25rem;";
        box.append(
          node("div", "", lbl),
          node("div", "", `${val}`),
          node("div", "", pct)
        );
        box.children[0].style.cssText = "font-size:.74rem;font-weight:800;color:#475569;";
        box.children[1].style.cssText = "font-size:1.05rem;font-weight:900;color:#0f172a;";
        box.children[2].style.cssText = "font-size:.66rem;color:#64748b;";
        return box;
      }));
    } else {
      fsBar.hidden = true;
    }
  }
}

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

  const cs = report.classStats || null;
  const cards = [];
  if (cs) {
    cards.push(
      { k: "班級平均分數", v: `${cs.average} 分`, sub: `共 ${cs.count} 份有效成績`, hi: true },
      { k: "最高 / 最低分", v: `${cs.max} / ${cs.min}`, sub: `中位數 ${cs.median} 分` },
      { k: `及格人數（≥${cs.passScore}）`, v: `${cs.passCount} 人`, sub: `及格率 ${cs.passRate}%` }
    );
  } else {
    cards.push({ k: "作答人數", v: `${report.count} 人`, sub: `測驗共 ${qs.length} 題` });
  }
  cards.push(
    { k: "全卷平均答對率", v: scoredQs.length ? `${avgCorrectRate}%` : "—", sub: `作答 ${report.count} 人 · ${qs.length} 題` },
    { k: "錯誤率前三名", v: hardestText, sub: "點擊下方列可跳轉檢討" }
  );

  id("summaryCards").replaceChildren(...cards.map(c => {
    const box = node("div", "summary-card" + (c.hi ? " highlight" : ""));
    box.append(node("div", "k", c.k), node("div", "v", c.v));
    if (c.sub) box.append(node("div", "sub", c.sub));
    return box;
  }));

  renderScoreDistribution(cs);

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
  currentView = mode === "stats" ? "stats" : "question";
  const isStats = currentView === "stats";
  id("questionView").hidden = isStats;
  id("statsView").hidden = !isStats;
  id("questionPills").hidden = isStats;
  id("tabQuestion").classList.toggle("active", !isStats);
  id("tabStats").classList.toggle("active", isStats);
  if (isStats) setPenMode(false);
  updateNavControls();
  requestAnimationFrame(() => {
    syncDockOffset();
    if (!isStats) syncAllCanvasSizes();
  });
}

/* =========================================================================
   4. 一鍵匯出／列印「班級統計摘要＋分數分布＋逐題檢討 PDF」
   ========================================================================= */
async function exportFullPdf() {
  if (!report) return;
  const sheet = id("printAllSheet");
  const qs = [...displayQuestions];
  const title = node("h1", "", `${report.title}｜班級成績統計與逐題檢討`);
  const meta = node("div", "p-meta", [report.date, `${report.count} 份答卷`, `共 ${qs.length} 題`].filter(Boolean).join("　·　"));

  const statsNodes = [title, meta];
  if (report.classStats) {
    const cs = report.classStats;
    const summaryBox = node("div", "p-class-box",
      `班級平均：${cs.average} 分　｜　中位數：${cs.median} 分　｜　最高 / 最低：${cs.max} / ${cs.min} 分　｜　及格（≥${cs.passScore}）：${cs.passCount} 人（${cs.passRate}%）`
    );
    const distTbl = node("table", "p-stats");
    const headRow = document.createElement("tr");
    const valRow = document.createElement("tr");
    cs.buckets.forEach(b => {
      headRow.append(node("th", "", `${b.label} 分`));
      const pct = cs.count ? Math.round((b.count * 1000) / cs.count) / 10 : 0;
      valRow.append(node("td", "", `${b.count} 人 (${pct}%)`));
    });
    const thead = document.createElement("thead");
    thead.append(headRow);
    const tbody = document.createElement("tbody");
    tbody.append(valRow);
    distTbl.append(thead, tbody);
    statsNodes.push(summaryBox, distTbl);
  }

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
  statsNodes.push(tbl);

  const statsPage = node("div", "p-page-break");
  statsPage.append(...statsNodes);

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
  const inIframe = window.self !== window.top;
  if (inIframe) document.body.classList.add("in-iframe");
  try {
    dualMode = localStorage.getItem(DUAL_MODE_LS_KEY) === "1";
    dockCorner = localStorage.getItem(DOCK_CORNER_LS_KEY) === "right" ? "right" : "left";
  } catch { dualMode = false; dockCorner = "left"; }
  setDualMode(dualMode, false);
  setDockCorner(dockCorner, false);
  syncDockOffset();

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
    const avgMeta = report.classStats ? `平均 ${report.classStats.average} 分` : "";
    id("reportMeta").textContent = [report.date, `${report.count} 份答卷`, `共 ${report.questions.length} 題`, avgMeta].filter(Boolean).join("　·　");
    if (!report.questions.length) {
      id("loading").textContent = "這次測驗沒有可顯示的題目。";
      return;
    }

    id("btnDockMinimize").onclick = () => setDockMinimized(true);
    id("btnDockExpand").onclick = () => setDockMinimized(false);
    id("btnDockMore").onclick = toggleDockMoreMenu;
    id("miniCornerToggle").onclick = () => setDockCorner(dockCorner === "right" ? "left" : "right");
    document.addEventListener("click", e => {
      if (!e.target.closest?.(".dock-more-wrap")) closeDockMoreMenu();
    });
    id("toggleDualMode").onchange = e => setDualMode(e.target.checked);
    id("miniDualToggle").onclick = () => setDualMode(!dualMode);

    id("previous").onclick = () => move(panes[activeSide].index - 1);
    id("next").onclick = () => move(panes[activeSide].index + 1);
    id("miniPrev").onclick = () => move(panes[activeSide].index - 1);
    id("miniNext").onclick = () => move(panes[activeSide].index + 1);
    select.onchange = () => move(Number(select.value));
    if (sortSelect) sortSelect.onchange = () => applySort(sortSelect.value);
    id("showCorrect").onclick = () => toggleReveal(activeSide);
    id("miniReveal").onclick = () => toggleReveal(activeSide);
    id("paneRevealLeft").onclick = e => { e.stopPropagation(); toggleReveal("left"); };
    id("paneRevealRight").onclick = e => { e.stopPropagation(); toggleReveal("right"); };
    id("paneHeaderLeft").onclick = () => focusPane("left");
    id("paneHeaderRight").onclick = () => focusPane("right");
    id("paneArticleLeft").onclick = () => { if (!penActive) focusPane("left"); };
    id("paneArticleRight").onclick = () => { if (!penActive) focusPane("right"); };

    id("tabQuestion").onclick = () => switchView("question");
    id("tabStats").onclick = () => switchView("stats");
    id("miniTabToggle").onclick = () => switchView(currentView === "stats" ? "question" : "stats");
    id("fontDown").onclick = () => setFontScale(fontScale - 0.1);
    id("fontUp").onclick = () => setFontScale(fontScale + 0.1);
    id("togglePen").onclick = () => setPenMode(!penActive);
    id("miniPen").onclick = () => {
      if (currentView !== "question") switchView("question");
      setPenMode(!penActive);
    };
    id("exportPdf").onclick = () => exportFullPdf();
    id("imgLightbox").onclick = () => { id("imgLightbox").hidden = true; };

    setupDrawCanvases();
    renderStatsOverview();

    addEventListener("keydown", event => {
      if (event.target.matches?.("select, input, textarea")) return;
      if (event.key === "ArrowLeft") move(panes[activeSide].index - 1);
      else if (event.key === "ArrowRight") move(panes[activeSide].index + 1);
      else if (event.key === "Escape") id("imgLightbox").hidden = true;
      else if (event.key === "m" || event.key === "M") setDockMinimized(!dockMinimized);
    });

    if (!inIframe && document.fullscreenEnabled && document.documentElement.requestFullscreen) {
      id("fullscreen").hidden = false;
      id("fullscreen").onclick = async () => {
        try {
          if (document.fullscreenElement) await document.exitFullscreen();
          else await document.documentElement.requestFullscreen();
        } catch {}
      };
      document.addEventListener("fullscreenchange", () => {
        id("fullscreen").textContent = document.fullscreenElement ? "離開" : "⛶ 全螢幕";
      });
    }

    id("questionPills").hidden = false;
    applySort(sortSelect ? sortSelect.value : "number");
    id("loading").hidden = true;
    id("reviewContent").hidden = false;
    requestAnimationFrame(() => {
      syncDockOffset();
      syncAllCanvasSizes();
    });
  } catch (error) {
    id("loading").textContent = error.message || "無法載入檢討資料。";
  }
}

start();
