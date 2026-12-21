import { LETTERS, scannerReviewApi } from "./exam-core.mjs";
import { renderSafeTableElement } from "./table-safe.mjs";

const id = name => document.getElementById(name);
let report;
let displayQuestions = [];
let index = 0;
let reveal = false;
let fontScale = 1;
let penActive = false;
let penColor = "#ef4444";
let penWidth = 3.5;
let penAlpha = 1;
let isDrawing = false;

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
  resizeDrawCanvas();
}

/* =========================================================================
   1. 觸控／滑鼠螢幕標註畫筆（直接在題幹、圖表、選項上畫記）
   ========================================================================= */
function resizeDrawCanvas() {
  const wrap = id("stageWrap");
  const canvas = id("drawCanvas");
  if (!wrap || !canvas) return;
  const rect = wrap.getBoundingClientRect();
  if (!rect.width || !rect.height) return;
  const dpr = Math.min(window.devicePixelRatio || 1, 2);
  canvas.width = Math.round(rect.width * dpr);
  canvas.height = Math.round(rect.height * dpr);
  const ctx = canvas.getContext("2d");
  ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
}

function clearDrawCanvas() {
  const canvas = id("drawCanvas");
  if (!canvas) return;
  const ctx = canvas.getContext("2d");
  ctx.clearRect(0, 0, canvas.width, canvas.height);
}

function setPenMode(active) {
  penActive = Boolean(active);
  const canvas = id("drawCanvas");
  const btn = id("togglePen");
  const bar = id("penBar");
  if (canvas) canvas.classList.toggle("drawing-active", penActive);
  if (btn) btn.classList.toggle("active", penActive);
  if (bar) bar.hidden = !penActive;
  if (penActive) resizeDrawCanvas();
}

function setupDrawCanvas() {
  const canvas = id("drawCanvas");
  if (!canvas) return;
  const getPos = (e) => {
    const rect = canvas.getBoundingClientRect();
    return { x: e.clientX - rect.left, y: e.clientY - rect.top };
  };
  canvas.addEventListener("pointerdown", e => {
    if (!penActive) return;
    canvas.setPointerCapture(e.pointerId);
    isDrawing = true;
    const ctx = canvas.getContext("2d");
    const pos = getPos(e);
    ctx.save();
    ctx.globalAlpha = penAlpha;
    ctx.strokeStyle = penColor;
    ctx.lineWidth = penWidth;
    ctx.lineCap = "round";
    ctx.lineJoin = "round";
    ctx.beginPath();
    ctx.moveTo(pos.x, pos.y);
  });
  canvas.addEventListener("pointermove", e => {
    if (!isDrawing || !penActive) return;
    const ctx = canvas.getContext("2d");
    const pos = getPos(e);
    ctx.lineTo(pos.x, pos.y);
    ctx.stroke();
  });
  const endStroke = () => {
    if (!isDrawing) return;
    isDrawing = false;
    canvas.getContext("2d").restore();
  };
  canvas.addEventListener("pointerup", endStroke);
  canvas.addEventListener("pointercancel", endStroke);

  document.querySelectorAll(".pen-swatch").forEach(btn => {
    btn.onclick = () => {
      document.querySelectorAll(".pen-swatch").forEach(b => b.classList.remove("selected"));
      btn.classList.add("selected");
      penColor = btn.dataset.color || "#ef4444";
      penWidth = Number(btn.dataset.width || 3.5);
      penAlpha = Number(btn.dataset.alpha || 1);
    };
  });
  id("penClear").onclick = clearDrawCanvas;
  id("penDone").onclick = () => setPenMode(false);
  window.addEventListener("resize", () => { if (penActive) resizeDrawCanvas(); });
}

/* =========================================================================
   2. 排序、快速題號膠囊與逐題渲染
   ========================================================================= */
function renderPills() {
  const pillsBox = id("questionPills");
  if (!pillsBox) return;
  pillsBox.replaceChildren(...displayQuestions.map((q, idx) => {
    const errRate = q.wrong !== null && report.count ? percent(q.wrong) : 0;
    const cls = ["q-pill"];
    if (errRate >= 50) cls.push("err-high");
    else if (errRate >= 25) cls.push("err-mid");
    if (idx === index) cls.push("active");
    const btn = node("button", cls.join(" "), `${q.number}`);
    btn.type = "button";
    btn.title = `第 ${q.number} 題` + (q.wrong !== null && report.count ? `（錯 ${errRate}%）` : "");
    btn.onclick = () => move(idx);
    return btn;
  }));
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
  index = 0;
  reveal = false;
  clearDrawCanvas();
  render();
}

function render() {
  const question = displayQuestions[index];
  if (!question) return;
  select.value = index;
  id("previous").disabled = index === 0;
  id("next").disabled = index === displayQuestions.length - 1;
  const revealButton = id("showCorrect");
  revealButton.disabled = !question.correct;
  revealButton.textContent = reveal ? "隱藏正解" : "顯示正解";
  revealButton.setAttribute("aria-pressed", String(reveal));
  renderPills();

  const gTblEl = renderSafeTableElement(question.groupTableData || question.groupTableHtml);
  const hasGroup = Boolean(question.groupLabel || question.groupStem || question.groupFigure || gTblEl);
  const groupBox = id("groupBox");
  if (groupBox) {
    groupBox.hidden = !hasGroup;
    id("groupLabel").textContent = question.groupLabel || "";
    id("groupStem").textContent = question.groupStem || "";
    const gFig = id("groupFigure");
    gFig.hidden = !question.groupFigure;
    if (question.groupFigure) {
      gFig.src = question.groupFigure;
      gFig.onclick = () => openLightbox(question.groupFigure);
    } else gFig.removeAttribute("src");
    const gTbl = id("groupTable");
    gTbl.hidden = !gTblEl;
    gTbl.replaceChildren(...(gTblEl ? [gTblEl] : []));
  }

  const errBadge = question.wrong !== null && report.count ? `（錯 ${percent(question.wrong)}%）` : "";
  id("stem").textContent = `第 ${question.number} 題${errBadge}${question.stem ? "｜" + question.stem : "｜未匯入題幹"}`;
  const figure = id("figure");
  figure.hidden = !question.figure;
  if (question.figure) {
    figure.src = question.figure;
    figure.onclick = () => openLightbox(question.figure);
  } else figure.removeAttribute("src");

  const tableBox = id("tableBox");
  const tblEl = renderSafeTableElement(question.tableData || question.tableHtml);
  if (tableBox) {
    tableBox.hidden = !tblEl;
    tableBox.replaceChildren(...(tblEl ? [tblEl] : []));
  }

  const options = id("options");
  options.replaceChildren();
  question.counts.forEach((count, i) => {
    if (i >= question.options.length && !count) return;
    const letter = LETTERS[i];
    const isCorrect = reveal && question.correct === letter;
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
      img.onclick = () => openLightbox(optFig);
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

  id("answerMeta").textContent = `未作答 ${question.blank} 人（${percent(question.blank)}%）` +
    (reveal && question.correct === "*"
      ? "　·　🎁 本題送分（全體給分）"
      : (reveal && question.wrong !== null ? `　·　答錯（含未作答）${question.wrong} 人（${percent(question.wrong)}%）` : ""));
  requestAnimationFrame(resizeDrawCanvas);
}

function move(next) {
  if (next < 0 || next >= displayQuestions.length || next === index) return;
  index = next;
  reveal = false;
  clearDrawCanvas();
  render();
  id("stem").focus({ preventScroll: true });
  window.scrollTo(0, 0);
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

    // 找出最多人誤選的誘答選項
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
   4. 一鍵匯出／列印「全卷統計總表＋逐題檢討 PDF」（可直接丟 Screen Pusher 翻頁）
   ========================================================================= */
async function exportFullPdf() {
  if (!report) return;
  const sheet = id("printAllSheet");
  const qs = [...displayQuestions];
  const title = node("h1", "", `${report.title}｜作答統計與逐題檢討`);
  const meta = node("div", "p-meta", [report.date, `${report.count} 份答卷`, `共 ${qs.length} 題`].filter(Boolean).join("　·　"));

  // 統計表
  const tbl = node("table", "p-stats");
  tbl.innerHTML = `<thead><tr><th>題號</th><th>正解</th><th>錯誤率</th><th>A</th><th>B</th><th>C</th><th>D</th><th>E</th><th>未作答</th></tr></thead>`;
  const tb = document.createElement("tbody");
  [...report.questions].sort((a, b) => a.number - b.number).forEach(q => {
    const tr = document.createElement("tr");
    const errText = q.wrong !== null && report.count ? `${percent(q.wrong)}%` : "—";
    tr.innerHTML = `<td>${q.number}</td><td><b>${q.correct || "—"}</b></td><td>${errText}</td>` +
      q.counts.map(c => `<td>${c} (${percent(c)}%)</td>`).join("") + `<td>${q.blank}</td>`;
    tb.append(tr);
  });
  tbl.append(tb);

  const statsPage = node("div", "p-page-break");
  statsPage.append(title, meta, tbl);

  // 第 2 頁起：完整原卷（含答案）＋每題作答人數統計
  const paperTitle = node("h1", "", `${report.title}｜原卷（含答案與作答統計）`);
  const qBlocks = qs.map(q => {
    const card = node("div", "p-q");
    const errText = q.wrong !== null && report.count ? `｜錯 ${q.wrong} 人（${percent(q.wrong)}%）` : "";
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
      node("span", "p-ans", `(${q.correct || " "})`),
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
      const isOk = q.correct === letter;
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

    id("previous").onclick = () => move(index - 1);
    id("next").onclick = () => move(index + 1);
    select.onchange = () => move(Number(select.value));
    if (sortSelect) sortSelect.onchange = () => applySort(sortSelect.value);
    id("showCorrect").onclick = () => { reveal = !reveal; render(); };
    id("tabQuestion").onclick = () => switchView("question");
    id("tabStats").onclick = () => switchView("stats");
    id("fontDown").onclick = () => setFontScale(fontScale - 0.1);
    id("fontUp").onclick = () => setFontScale(fontScale + 0.1);
    id("togglePen").onclick = () => setPenMode(!penActive);
    id("exportPdf").onclick = () => exportFullPdf();
    id("imgLightbox").onclick = () => { id("imgLightbox").hidden = true; };

    setupDrawCanvas();
    renderStatsOverview();

    addEventListener("keydown", event => {
      if (event.target.matches?.("select, input, textarea")) return;
      if (event.key === "ArrowLeft") move(index - 1);
      if (event.key === "ArrowRight") move(index + 1);
      if (event.key === "Escape") id("imgLightbox").hidden = true;
    });
    // 偵測是否嵌在 Screen Pusher / Screen Remote iframe 中，自動留出頂部安全區並隱藏重複的全螢幕鈕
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
