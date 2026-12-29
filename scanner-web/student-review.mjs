import { LETTERS, scannerReviewApi, shuffleQuestionsForPractice } from "./exam-core.mjs";
import { renderSafeTableElement } from "./table-safe.mjs";

const id = name => document.getElementById(name);
const node = (tag, cls, text) => {
  const el = document.createElement(tag);
  if (cls) el.className = cls;
  if (text !== undefined) el.textContent = text;
  return el;
};

let report = null;
let mode = "cloud"; // "gas" | "cloud"
let gasApiHref = "";
let reviewToken = "";
let hasPrivateRecords = false;
let hasStudentAuth = false;
let myData = null; // 登入成功後的單一學生資料
let currentFilter = "all";
let allExpsExpanded = false;

let practiceScope = "all";
let printScope = "all";
let practiceItems = [];
let practiceAnswers = new Map(); // idx -> letter
let practiceGraded = false;
let practiceTimerId = null;
let practiceStartMs = 0;

function percent(count) {
  return report && report.count ? Math.round((count * 1000) / report.count) / 10 : 0;
}

function openLightbox(src) {
  if (!src) return;
  id("imgLightboxTarget").src = src;
  id("imgLightbox").hidden = false;
}

function practiceHistoryKey() {
  return `omr_stu_practice_hist_${reviewToken || "local"}`;
}

function loadPracticeHistory() {
  try {
    const raw = JSON.parse(localStorage.getItem(practiceHistoryKey()) || "[]");
    return Array.isArray(raw) ? raw : [];
  } catch { return []; }
}

function savePracticeHistory(entry) {
  const list = [entry, ...loadPracticeHistory()].slice(0, 10);
  try { localStorage.setItem(practiceHistoryKey(), JSON.stringify(list)); } catch {}
  renderPracticeHistory();
}

function renderPracticeHistory() {
  const box = id("practiceHistoryBox");
  const listEl = id("practiceHistoryList");
  if (!box || !listEl) return;
  const items = loadPracticeHistory();
  box.hidden = !items.length;
  if (!items.length) return;
  listEl.replaceChildren(...items.map(it => {
    const row = node("div", "history-item");
    const left = node("span", "", `${it.dateStr}｜${it.scopeLabel}（${it.total} 題）`);
    const right = node("strong", "", `答對 ${it.correct}/${it.total}（${it.pct}%）`);
    row.append(left, right);
    return row;
  }));
}

function switchTab(tabName) {
  document.querySelectorAll(".tab-btn").forEach(btn => {
    btn.classList.toggle("active", btn.dataset.tab === tabName);
  });
  ["overview", "review", "practice", "print"].forEach(name => {
    const p = id(`panel-${name}`);
    if (p) p.hidden = name !== tabName;
  });
  window.scrollTo({ top: 0, behavior: "instant" });
}

function getFilteredQuestions(scope) {
  const qs = [...(report?.questions || [])];
  if (scope === "myWrong" && myData && Array.isArray(myData.wrongQuestions)) {
    const set = new Set(myData.wrongQuestions.map(Number));
    return qs.filter(q => set.has(Number(q.number)));
  }
  if (scope === "highErr") {
    return qs.filter(q => q.correct !== "*" && q.wrong !== null && report.count > 0 && percent(q.wrong) >= 30);
  }
  return qs;
}

function syncMyAuthDependentControls() {
  const loggedIn = Boolean(myData && myData.found);
  const wrongCount = loggedIn ? (myData.wrongQuestions || []).length : 0;

  const badge = id("studentTopBadge");
  if (badge) {
    badge.hidden = !loggedIn;
    if (loggedIn) badge.textContent = `${myData.seat} 號 ${myData.studentName}`;
  }

  const fBtn = id("filterMyWrongBtn");
  if (fBtn) {
    fBtn.disabled = !loggedIn;
    fBtn.textContent = loggedIn ? `我的錯題 (${wrongCount})` : "我的錯題";
  }
  const pBtn = id("pracScopeMyWrong");
  if (pBtn) {
    pBtn.disabled = !loggedIn || wrongCount === 0;
    pBtn.textContent = loggedIn ? `只練我的錯題 (${wrongCount})` : "只練我的錯題";
  }
  const prBtn = id("printScopeMyWrong");
  if (prBtn) {
    prBtn.disabled = !loggedIn || wrongCount === 0;
    prBtn.textContent = loggedIn ? `只印我的錯題 (${wrongCount})` : "只印我的錯題";
  }

  if (!loggedIn) {
    if (currentFilter === "myWrong") currentFilter = "all";
    if (practiceScope === "myWrong") setScope("practice", "all");
    if (printScope === "myWrong") setScope("print", "all");
  }
}

function renderOverview() {
  const cs = report?.classStats || null;
  const qs = report?.questions || [];
  const scoredQs = qs.filter(q => q.correct !== "*" && q.wrong !== null && report.count > 0);
  const avgCorrectRate = scoredQs.length
    ? Math.round((scoredQs.reduce((s, q) => s + (report.count - q.wrong) / report.count, 0) / scoredQs.length) * 1000) / 10
    : 0;

  // 班級 KPI
  const kpis = [];
  if (cs) {
    kpis.push(
      { k: "班級平均", v: `${cs.average}`, s: `中位數 ${cs.median}` },
      { k: "最高 / 最低", v: `${cs.max} / ${cs.min}`, s: `${cs.count} 份有效成績` },
      { k: `及格率 (≥${cs.passScore})`, v: `${cs.passRate}%`, s: `${cs.passCount} / ${cs.count} 人` }
    );
  } else {
    kpis.push({ k: "作答人數", v: `${report.count}`, s: `共 ${qs.length} 題` });
  }
  kpis.push({ k: "全卷平均答對率", v: scoredQs.length ? `${avgCorrectRate}%` : "—", s: `共 ${qs.length} 題` });

  id("classKpiGrid").replaceChildren(...kpis.map(item => {
    const box = node("div", "kpi");
    box.append(node("div", "k", item.k), node("div", "v", item.v), node("div", "s", item.s));
    return box;
  }));

  // 五標對照條
  const fsCard = id("fiveStdCard");
  const fsGrid = id("fiveStdGrid");
  const fs = cs && cs.fiveStandards ? cs.fiveStandards : null;
  if (fs) {
    fsCard.hidden = false;
    const defs = [
      { key: "top", label: "頂標", pct: "前 12%" },
      { key: "front", label: "前標", pct: "前 25%" },
      { key: "average", label: "均標", pct: "前 50%" },
      { key: "back", label: "後標", pct: "前 75%" },
      { key: "bottom", label: "底標", pct: "前 88%" }
    ];
    fsGrid.replaceChildren(...defs.map(d => {
      const val = fs[d.key];
      const reached = Boolean(myData && myData.found && Number(myData.myScore) >= Number(val));
      const pill = node("div", "std-pill" + (reached ? " reached" : ""));
      pill.append(
        node("div", "label", reached ? `${d.label} ✓` : d.label),
        node("div", "score", `${val}`),
        node("div", "pct", d.pct)
      );
      return pill;
    }));
    id("fiveStdHint").textContent = myData && myData.found
      ? `你的得分 ${myData.myScore} 分，綠底代表已達到的標線（不顯示確切名次）。`
      : "對照自己在班上的相對區間位置（不列出確切名次）。";
  } else {
    fsCard.hidden = true;
  }

  // 分數區間直方圖
  const distWrap = id("distWrap");
  const distHint = id("distHint");
  if (!cs || !Array.isArray(cs.buckets) || !cs.buckets.length) {
    distHint.textContent = "這份檢討尚未包含班級分數區間統計。";
    distWrap.replaceChildren();
  } else {
    const myBucket = myData && myData.found ? Number(myData.bucketIndex) : -1;
    distHint.textContent = myBucket >= 0
      ? `橘色標記「⭐ 我在這」為你目前的分數區間（${cs.buckets[myBucket]?.label || ""} 分）。`
      : `共 ${cs.count} 份成績（及格標準 ${cs.passScore} 分）。`;

    const maxCnt = Math.max(1, ...cs.buckets.map(b => Number(b.count) || 0));
    const chart = node("div", "dist-chart");
    const labels = node("div", "dist-labels");

    cs.buckets.forEach((b, idx) => {
      const cnt = Number(b.count) || 0;
      const pct = cs.count ? Math.round((cnt * 1000) / cs.count) / 10 : 0;
      const hPct = cnt > 0 ? Math.max(7, Math.round((cnt / maxCnt) * 100)) : 0;
      const startScore = parseInt(String(b.label).split(/[–\-]/)[0], 10);
      const isMe = idx === myBucket;

      const col = node("div", "dist-col");
      if (isMe) col.append(node("span", "me-pin", "⭐ 我在這"));
      const val = node("div", "dist-val");
      val.append(document.createTextNode(`${cnt}人`), node("small", "", `${pct}%`));
      const track = node("div", "dist-track");
      let barCls = "dist-bar";
      if (isMe) barCls += " is-me";
      else if (cnt === 0) barCls += " empty";
      else if (Number.isFinite(startScore) && startScore < cs.passScore) barCls += " fail";
      else if (Number.isFinite(startScore) && startScore >= 90) barCls += " high";
      const bar = node("div", barCls);
      bar.style.height = cnt > 0 ? `${hPct}%` : "3px";
      track.append(bar);
      col.append(val, track);
      chart.append(col);

      const lbl = node("div", isMe ? "is-me" : "", b.label);
      labels.append(lbl);
    });
    distWrap.replaceChildren(chart, labels);
  }

  // 個人程度卡
  const meCard = id("myScoreCard");
  if (myData && myData.found) {
    meCard.hidden = false;
    id("myNameLabel").textContent = `👋 ${myData.seat} 號 ${myData.studentName}`;
    id("myTierBadge").textContent = myData.tierLabel || "";
    const diffStr = myData.diffFromAvg > 0 ? `+${myData.diffFromAvg}` : `${myData.diffFromAvg}`;
    id("myKpiGrid").replaceChildren(
      (() => { const b = node("div", "kpi hi"); b.append(node("div", "k", "我的得分"), node("div", "v", `${myData.myScore}`), node("div", "s", `較班平均 ${diffStr} 分`)); return b; })(),
      (() => { const b = node("div", "kpi"); b.append(node("div", "k", "班內相對位置"), node("div", "v", `PR ${myData.pr}`), node("div", "s", `勝過約 ${myData.pr}% 同學`)); return b; })(),
      (() => { const b = node("div", "kpi"); b.append(node("div", "k", "答對 / 答錯"), node("div", "v", `${myData.correctCount} / ${myData.wrongCount}`), node("div", "s", `未作答 ${myData.blankCount} 題`)); return b; })()
    );
    const carelessBox = id("myCarelessBox");
    if (Array.isArray(myData.carelessQuestions) && myData.carelessQuestions.length > 0) {
      carelessBox.hidden = false;
      carelessBox.textContent = `💡 基礎題提醒：第 ${myData.carelessQuestions.map(c => `${c.number}（班答對率 ${c.classCorrectRate}%）`).join("、")} 題全班多數人都答對，建議優先複習這幾題！`;
    } else {
      carelessBox.hidden = true;
    }
    const wrongBtn = id("btnJumpMyWrongPractice");
    const wrongLen = (myData.wrongQuestions || []).length;
    wrongBtn.disabled = wrongLen === 0;
    wrongBtn.textContent = wrongLen ? `🎯 只練我錯的 ${wrongLen} 題` : "🎉 全對！挑戰全卷重練";
    if (!wrongLen) wrongBtn.disabled = false;
  } else {
    meCard.hidden = true;
  }
}

function renderReviewList() {
  const listEl = id("reviewList");
  const sortMode = id("reviewSortSelect")?.value || "number";
  let qs = getFilteredQuestions(currentFilter);
  if (sortMode === "wrong") {
    qs.sort((a, b) => (b.wrong ?? -1) - (a.wrong ?? -1) || a.number - b.number);
  } else {
    qs.sort((a, b) => a.number - b.number);
  }

  if (!qs.length) {
    listEl.replaceChildren(node("div", "status-box", currentFilter === "myWrong"
      ? "🎉 太棒了！這個篩選下沒有錯題。"
      : "目前沒有符合篩選條件的題目。"));
    return;
  }

  listEl.replaceChildren(...qs.map(q => {
    const isBonus = q.correct === "*";
    const errRate = isBonus ? 0 : (q.wrong !== null && report.count ? percent(q.wrong) : null);
    const myAns = myData && myData.found ? String((myData.myAnswers || {})[String(q.number)] || "").trim().toUpperCase() : "";
    const hasMe = Boolean(myData && myData.found);
    const isMyOk = hasMe && (isBonus || (myAns && myAns === q.correct));

    const card = node("article", "q-card" + (hasMe ? (isMyOk ? " me-ok" : " me-wrong") : ""));
    const metaRow = node("div", "q-meta-row");
    metaRow.append(node("span", "badge badge-num", `第 ${q.number} 題`));
    if (isBonus) {
      metaRow.append(node("span", "badge badge-ok", "送分題"));
    } else if (errRate !== null) {
      metaRow.append(node("span", `badge ${errRate >= 50 ? "badge-err" : (errRate >= 25 ? "badge-mid" : "badge-ok")}`, `全班錯誤率 ${errRate}%`));
    }
    if (hasMe) {
      metaRow.append(node("span", `badge ${isMyOk ? "badge-ok" : "badge-err"}`,
        isMyOk ? `✓ 我答對了 (${myAns || "送分"})` : `✗ 我選 ${myAns || "空白"}｜正解 ${q.correct}`));
    } else if (q.correct) {
      metaRow.append(node("span", "badge badge-ok", `正解 ${isBonus ? "送分" : q.correct}`));
    }
    card.append(metaRow);

    // 題組區塊
    const gTbl = renderSafeTableElement(q.groupTableData || q.groupTableHtml);
    if (q.groupLabel || q.groupStem || q.groupFigure || gTbl) {
      const gBox = node("div", "group-box");
      if (q.groupLabel) gBox.append(node("div", "group-label", q.groupLabel));
      if (q.groupStem) gBox.append(node("div", "", q.groupStem));
      if (q.groupFigure) {
        const img = node("img", "q-fig");
        img.src = q.groupFigure;
        img.alt = "題組共用圖";
        img.onclick = () => openLightbox(q.groupFigure);
        gBox.append(img);
      }
      if (gTbl) {
        const tw = node("div", "table-wrap");
        tw.append(gTbl);
        gBox.append(tw);
      }
      card.append(gBox);
    }

    card.append(node("p", "stem", q.stem || "（未附題幹文字）"));
    if (q.figure) {
      const fig = node("img", "q-fig");
      fig.src = q.figure;
      fig.alt = `第 ${q.number} 題圖`;
      fig.onclick = () => openLightbox(q.figure);
      card.append(fig);
    }
    const tbl = renderSafeTableElement(q.tableData || q.tableHtml);
    if (tbl) {
      const tw = node("div", "table-wrap");
      tw.append(tbl);
      card.append(tw);
    }

    const optList = node("div", "opt-list");
    (q.counts || [0, 0, 0, 0, 0]).forEach((cnt, i) => {
      if (i >= (q.options || []).length && !cnt) return;
      const letter = LETTERS[i];
      const pct = percent(cnt);
      const isCorr = !isBonus && q.correct === letter;
      const isMyWrong = hasMe && !isBonus && myAns === letter && myAns !== q.correct;
      const row = node("div", "opt-row" + (isCorr ? " is-correct" : "") + (isMyWrong ? " is-my-wrong" : ""));
      row.style.setProperty("--pct", `${Math.max(0, Math.min(100, pct))}%`);
      const main = node("div", "opt-main");
      main.append(node("strong", "", `(${letter})`));
      const textWrap = node("span", "");
      const txt = (q.options && q.options[i]) || "";
      if (txt) textWrap.append(document.createTextNode(txt + (isCorr ? " ✓" : "") + (isMyWrong ? " ← 你的作答" : "")));
      else if (isCorr || isMyWrong) textWrap.append(document.createTextNode(isCorr ? "✓ 正解" : "← 你的作答"));
      const optFig = Array.isArray(q.optionFigures) ? q.optionFigures[i] : "";
      if (optFig) {
        const img = document.createElement("img");
        img.src = optFig;
        img.alt = `選項 ${letter} 圖`;
        img.onclick = e => { e.stopPropagation(); openLightbox(optFig); };
        textWrap.append(img);
      }
      main.append(textWrap);
      row.append(main, node("span", "opt-stat", `${pct}%`));
      optList.append(row);
    });
    card.append(optList);

    if (q.explanation) {
      const det = node("details", "exp-box");
      if (allExpsExpanded || (hasMe && !isMyOk)) det.open = true;
      det.append(node("summary", "", "💡 查看詳解（點擊展開／收合）"), node("div", "exp-body", q.explanation));
      card.append(det);
    } else {
      card.append(node("div", "exp-empty", "本題老師尚未附上文字詳解。"));
    }
    return card;
  }));
}

function setScope(kind, scope) {
  if (kind === "practice") {
    practiceScope = scope;
    document.querySelectorAll("#practiceScopeGroup .pill-btn").forEach(b => b.classList.toggle("active", b.dataset.scope === scope));
  } else {
    printScope = scope;
    document.querySelectorAll("#printScopeGroup .pill-btn").forEach(b => b.classList.toggle("active", b.dataset.scope === scope));
  }
}

function stopPracticeTimer() {
  if (practiceTimerId) {
    clearInterval(practiceTimerId);
    practiceTimerId = null;
  }
}

function formatDuration(ms) {
  const sec = Math.max(0, Math.floor(ms / 1000));
  const m = String(Math.floor(sec / 60)).padStart(2, "0");
  const s = String(sec % 60).padStart(2, "0");
  return `${m}:${s}`;
}

function updatePracticeProgress() {
  const total = practiceItems.length;
  const done = practiceAnswers.size;
  id("pracProgressText").textContent = practiceGraded
    ? `已批改完成（共 ${total} 題）`
    : `已作答 ${done} / ${total} 題`;
  id("pracProgressBar").style.width = total ? `${Math.round((done * 100) / total)}%` : "0%";
  id("pracUnansweredHint").textContent = done < total ? `還有 ${total - done} 題尚未作答` : "已全部作答，可以交卷囉！";
}

function startPractice(explicitScope) {
  if (explicitScope) setScope("practice", explicitScope);
  const pool = getFilteredQuestions(practiceScope).filter(q => q.correct && q.correct !== "*");
  if (!pool.length) {
    alert("此範圍目前沒有可練習的題目（可能沒有錯題或題目未設正解），請改選「全卷練習」。");
    return;
  }
  const shuffleQ = Boolean(id("pracShuffleQ")?.checked);
  const shuffleOpt = Boolean(id("pracShuffleOpt")?.checked);
  practiceItems = shuffleQuestionsForPractice(pool, { shuffleQuestions: shuffleQ, shuffleOptions: shuffleOpt });
  practiceAnswers = new Map();
  practiceGraded = false;

  id("practiceSetupCard").hidden = true;
  id("practiceRunBox").hidden = false;
  id("pracResultCard").hidden = true;
  id("pracSubmitBar").hidden = false;

  stopPracticeTimer();
  practiceStartMs = Date.now();
  id("pracTimerText").textContent = "00:00";
  practiceTimerId = setInterval(() => {
    id("pracTimerText").textContent = formatDuration(Date.now() - practiceStartMs);
  }, 1000);

  renderPracticeItems();
  updatePracticeProgress();
  window.scrollTo({ top: 0, behavior: "instant" });
}

function renderPracticeItems() {
  const listEl = id("pracQuestionsList");
  listEl.replaceChildren(...practiceItems.map((q, idx) => {
    const picked = practiceAnswers.get(idx) || "";
    const isOk = practiceGraded && picked === q.correct;
    const card = node("article", "q-card" + (practiceGraded ? (isOk ? " me-ok" : " me-wrong") : ""));
    const meta = node("div", "q-meta-row");
    meta.append(node("span", "badge badge-num", `練習第 ${q.practiceNumber} 題`), node("span", "badge", `原第 ${q.originalNumber} 題`));
    if (q.locked) meta.append(node("span", "badge badge-mid", "選項保留原序"));
    if (practiceGraded) {
      meta.append(node("span", `badge ${isOk ? "badge-ok" : "badge-err"}`,
        isOk ? "✓ 答對" : `✗ 正解 ${q.correct}（你選 ${picked || "未作答"}）`));
    }
    card.append(meta);

    const gTbl = renderSafeTableElement(q.groupTableData || q.groupTableHtml);
    if (q.groupLabel || q.groupStem || q.groupFigure || gTbl) {
      const gBox = node("div", "group-box");
      if (q.groupLabel) gBox.append(node("div", "group-label", q.groupLabel));
      if (q.groupStem) gBox.append(node("div", "", q.groupStem));
      if (q.groupFigure) {
        const img = node("img", "q-fig");
        img.src = q.groupFigure;
        img.onclick = () => openLightbox(q.groupFigure);
        gBox.append(img);
      }
      if (gTbl) { const tw = node("div", "table-wrap"); tw.append(gTbl); gBox.append(tw); }
      card.append(gBox);
    }

    card.append(node("p", "stem", q.stem || ""));
    if (q.figure) {
      const fig = node("img", "q-fig");
      fig.src = q.figure;
      fig.onclick = () => openLightbox(q.figure);
      card.append(fig);
    }
    const tbl = renderSafeTableElement(q.tableData || q.tableHtml);
    if (tbl) { const tw = node("div", "table-wrap"); tw.append(tbl); card.append(tw); }

    const optsBox = node("div", "opt-list");
    (q.options || []).forEach((optText, oi) => {
      const letter = LETTERS[oi];
      const btn = node("button", "quiz-option");
      btn.type = "button";
      btn.disabled = practiceGraded;
      if (picked === letter && !practiceGraded) btn.classList.add("selected");
      if (practiceGraded) {
        if (letter === q.correct) btn.classList.add("graded-ok");
        else if (picked === letter) btn.classList.add("graded-wrong");
      }
      btn.append(node("strong", "", `(${letter})`));
      const body = node("span", "");
      if (optText) body.append(document.createTextNode(optText));
      const optFig = Array.isArray(q.optionFigures) ? q.optionFigures[oi] : "";
      if (optFig) {
        const img = document.createElement("img");
        img.src = optFig;
        img.onclick = e => { e.stopPropagation(); openLightbox(optFig); };
        body.append(img);
      }
      btn.append(body);
      btn.onclick = () => {
        if (practiceGraded) return;
        practiceAnswers.set(idx, letter);
        renderPracticeItems();
        updatePracticeProgress();
      };
      optsBox.append(btn);
    });
    card.append(optsBox);

    if (practiceGraded) {
      if (q.explanation) {
        const det = node("details", "exp-box");
        det.open = !isOk;
        det.append(node("summary", "", "💡 詳解（選項代號已同步更新）"), node("div", "exp-body", q.explanation));
        card.append(det);
      }
    }
    return card;
  }));
}

function submitPractice() {
  if (!practiceItems.length || practiceGraded) return;
  const unanswered = practiceItems.length - practiceAnswers.size;
  if (unanswered > 0 && !confirm(`還有 ${unanswered} 題未作答，確定現在交卷嗎？`)) return;

  practiceGraded = true;
  stopPracticeTimer();
  const elapsed = formatDuration(Date.now() - practiceStartMs);
  let correct = 0;
  const stillWrongOrig = [];
  practiceItems.forEach((q, idx) => {
    if (practiceAnswers.get(idx) === q.correct) correct++;
    else stillWrongOrig.push(q.originalNumber);
  });
  const pct = Math.round((correct * 1000) / practiceItems.length) / 10;
  const scopeLabelMap = { all: "全卷練習", myWrong: "我的錯題", highErr: "高錯誤率題" };
  const scopeLabel = scopeLabelMap[practiceScope] || "自訂練習";
  const nowStr = new Date().toLocaleString("zh-TW", { month: "numeric", day: "numeric", hour: "2-digit", minute: "2-digit" });

  savePracticeHistory({ dateStr: nowStr, scopeLabel, total: practiceItems.length, correct, pct });

  const resCard = id("pracResultCard");
  resCard.hidden = false;
  let compareNote = "";
  if (practiceScope === "all" && myData && myData.found) {
    const delta = Math.round((pct - myData.myScore) * 10) / 10;
    compareNote = delta > 0
      ? `（較原測驗 ${myData.myScore} 分進步 +${delta} 分 🎉）`
      : (delta === 0 ? `（與原測驗 ${myData.myScore} 分持平）` : `（原測驗 ${myData.myScore} 分，再複習錯題看看！）`);
  }

  const head = node("h2", "", `🎉 練習完成！答對 ${correct} / ${practiceItems.length} 題（正確率 ${pct}%）`);
  const sub = node("p", "card-sub", `作答時間 ${elapsed} ${compareNote}`);
  const acts = node("div", "me-actions");
  const retryAllBtn = node("button", "btn btn-primary btn-sm", "🔁 重新洗牌再練一次");
  retryAllBtn.type = "button";
  retryAllBtn.onclick = () => startPractice(practiceScope);
  acts.append(retryAllBtn);

  if (stillWrongOrig.length > 0) {
    const retryWrongBtn = node("button", "btn btn-accent btn-sm", `🎯 只重練剛錯的 ${stillWrongOrig.length} 題`);
    retryWrongBtn.type = "button";
    retryWrongBtn.onclick = () => {
      const wrongSet = new Set(stillWrongOrig);
      const subPool = (report.questions || []).filter(q => wrongSet.has(Number(q.number)) && q.correct && q.correct !== "*");
      practiceItems = shuffleQuestionsForPractice(subPool, {
        shuffleQuestions: Boolean(id("pracShuffleQ")?.checked),
        shuffleOptions: Boolean(id("pracShuffleOpt")?.checked)
      });
      practiceAnswers = new Map();
      practiceGraded = false;
      resCard.hidden = true;
      id("pracSubmitBar").hidden = false;
      stopPracticeTimer();
      practiceStartMs = Date.now();
      practiceTimerId = setInterval(() => {
        id("pracTimerText").textContent = formatDuration(Date.now() - practiceStartMs);
      }, 1000);
      renderPracticeItems();
      updatePracticeProgress();
      window.scrollTo({ top: 0, behavior: "instant" });
    };
    acts.append(retryWrongBtn);
  }
  const backBtn = node("button", "btn btn-sm", "返回設定");
  backBtn.type = "button";
  backBtn.onclick = resetPractice;
  acts.append(backBtn);

  resCard.replaceChildren(head, sub, acts);
  id("pracSubmitBar").hidden = true;
  renderPracticeItems();
  updatePracticeProgress();
  window.scrollTo({ top: 0, behavior: "instant" });
}

function resetPractice() {
  stopPracticeTimer();
  practiceItems = [];
  practiceAnswers = new Map();
  practiceGraded = false;
  id("practiceSetupCard").hidden = false;
  id("practiceRunBox").hidden = true;
}

async function printPracticeSheet() {
  const pool = getFilteredQuestions(printScope);
  if (!pool.length) {
    alert("此範圍目前沒有題目可列印，請改選「全卷練習」。");
    return;
  }
  const shuffleQ = Boolean(id("printShuffleQ")?.checked);
  const shuffleOpt = Boolean(id("printShuffleOpt")?.checked);
  const twoCol = Boolean(id("printTwoCol")?.checked);
  const includeKey = Boolean(id("printIncludeKey")?.checked);

  const arranged = shuffleQuestionsForPractice(pool, { shuffleQuestions: shuffleQ, shuffleOptions: shuffleOpt });
  const sheet = id("studentPrintSheet");
  const titleEl = node("h1", "", `${report.title}｜自主練習卷`);
  const metaEl = node("div", "p-meta", `共 ${arranged.length} 題　｜　練習日期：____/____/____　｜　得分：______`);
  const bodyWrap = node("div", twoCol ? "p-cols-2" : "");

  arranged.forEach(q => {
    const qDiv = node("div", "p-q");
    const gTbl = renderSafeTableElement(q.groupTableData || q.groupTableHtml);
    if (q.groupLabel || q.groupStem || q.groupFigure || gTbl) {
      const gDiv = node("div", "p-group");
      if (q.groupLabel) gDiv.append(node("strong", "", q.groupLabel + " "));
      if (q.groupStem) gDiv.append(node("div", "", q.groupStem));
      if (q.groupFigure) {
        const img = document.createElement("img");
        img.src = q.groupFigure;
        gDiv.append(img);
      }
      if (gTbl) gDiv.append(gTbl);
      qDiv.append(gDiv);
    }
    qDiv.append(node("div", "p-q-title", `${q.practiceNumber}. (　　) ${q.stem || ""}`));
    if (q.figure) {
      const img = document.createElement("img");
      img.src = q.figure;
      qDiv.append(img);
    }
    const tbl = renderSafeTableElement(q.tableData || q.tableHtml);
    if (tbl) qDiv.append(tbl);

    (q.options || []).forEach((optText, i) => {
      const oDiv = node("div", "p-opt", `(${LETTERS[i]}) ${optText || ""}`);
      const optFig = Array.isArray(q.optionFigures) ? q.optionFigures[i] : "";
      if (optFig) {
        const img = document.createElement("img");
        img.src = optFig;
        oDiv.append(img);
      }
      qDiv.append(oDiv);
    });
    bodyWrap.append(qDiv);
  });

  const parts = [titleEl, metaEl, bodyWrap];
  if (includeKey) {
    const keyPage = node("div", "p-page-break");
    keyPage.append(node("h1", "", `${report.title}｜練習卷解答與詳解`));
    const keyGrid = node("div", "p-key-grid");
    arranged.forEach(q => {
      keyGrid.append(node("span", "", `${q.practiceNumber}. ${q.correct === "*" ? "送分" : (q.correct || "—")}`));
    });
    keyPage.append(keyGrid);
    arranged.forEach(q => {
      const row = node("div", "p-exp");
      row.append(node("strong", "", `第 ${q.practiceNumber} 題（原第 ${q.originalNumber} 題｜正解 ${q.correct === "*" ? "送分" : (q.correct || "—")}）：`));
      row.append(document.createTextNode(q.explanation || "（本題無文字詳解）"));
      keyPage.append(row);
    });
    parts.push(keyPage);
  }

  sheet.replaceChildren(...parts);
  await Promise.all([...sheet.querySelectorAll("img")].map(img => img.decode().catch(() => {})));
  window.print();
}

async function handleStudentLogin(e) {
  e.preventDefault();
  const seat = String(id("stuSeatInput").value || "").trim();
  const password = String(id("stuPwdInput").value || "").trim();
  const msgEl = id("stuLoginMsg");
  const btn = id("stuLoginBtn");

  if (!seat || !password) {
    msgEl.className = "msg-line err";
    msgEl.textContent = "請輸入座號與查詢密碼。";
    return;
  }

  btn.disabled = true;
  msgEl.className = "msg-line info";
  msgEl.textContent = "正在驗證密碼並查詢你的作答紀錄…";
  try {
    const resp = await fetch(gasApiHref, {
      method: "POST",
      headers: { "Content-Type": "text/plain;charset=utf-8" },
      body: JSON.stringify({
        action: "scannerStudentQuery",
        payload: { token: reviewToken, seat: Number(seat), password }
      }),
      credentials: "omit",
      referrerPolicy: "no-referrer"
    });
    const res = await resp.json();
    if (!res.success) {
      msgEl.className = "msg-line err";
      msgEl.textContent = res.message || "查詢失敗，請確認座號與密碼是否正確。";
      return;
    }
    if (!res.found) {
      msgEl.className = "msg-line err";
      msgEl.textContent = res.message || "查無此座號在本次測驗中的作答紀錄。";
      return;
    }
    myData = res;
    id("stuPwdInput").value = "";
    id("loginCard").hidden = true;
    msgEl.textContent = "";
    syncMyAuthDependentControls();
    renderOverview();
    renderReviewList();
  } catch (err) {
    msgEl.className = "msg-line err";
    msgEl.textContent = "連線失敗，請稍後再試或檢查網路。";
  } finally {
    btn.disabled = false;
  }
}

function logoutStudent() {
  myData = null;
  id("loginCard").hidden = !(mode === "gas" && hasPrivateRecords && hasStudentAuth);
  syncMyAuthDependentControls();
  renderOverview();
  renderReviewList();
}

function bindEvents() {
  document.querySelectorAll(".tab-btn").forEach(btn => {
    btn.onclick = () => switchTab(btn.dataset.tab);
  });
  id("studentLoginForm").onsubmit = handleStudentLogin;
  id("stuLogoutBtn").onclick = logoutStudent;
  id("btnJumpMyWrongReview").onclick = () => {
    currentFilter = myData && (myData.wrongQuestions || []).length ? "myWrong" : "all";
    document.querySelectorAll("#panel-review [data-filter]").forEach(b => b.classList.toggle("active", b.dataset.filter === currentFilter));
    renderReviewList();
    switchTab("review");
  };
  id("btnJumpMyWrongPractice").onclick = () => {
    const scope = myData && (myData.wrongQuestions || []).length ? "myWrong" : "all";
    switchTab("practice");
    startPractice(scope);
  };

  document.querySelectorAll("#panel-review [data-filter]").forEach(btn => {
    btn.onclick = () => {
      if (btn.disabled) return;
      currentFilter = btn.dataset.filter;
      document.querySelectorAll("#panel-review [data-filter]").forEach(b => b.classList.toggle("active", b.dataset.filter === currentFilter));
      renderReviewList();
    };
  });
  id("reviewSortSelect").onchange = renderReviewList;
  id("btnToggleAllExp").onclick = () => {
    allExpsExpanded = !allExpsExpanded;
    id("btnToggleAllExp").textContent = allExpsExpanded ? "收合全部詳解" : "展開全部詳解";
    renderReviewList();
  };

  document.querySelectorAll("#practiceScopeGroup .pill-btn").forEach(btn => {
    btn.onclick = () => { if (!btn.disabled) setScope("practice", btn.dataset.scope); };
  });
  document.querySelectorAll("#printScopeGroup .pill-btn").forEach(btn => {
    btn.onclick = () => { if (!btn.disabled) setScope("print", btn.dataset.scope); };
  });
  id("btnStartPractice").onclick = () => startPractice();
  id("btnAbortPractice").onclick = resetPractice;
  id("btnSubmitPractice").onclick = submitPractice;
  id("btnPrintPractice").onclick = () => printPracticeSheet().catch(err => alert("列印失敗：" + (err.message || err)));
  id("imgLightbox").onclick = () => { id("imgLightbox").hidden = true; };
  addEventListener("keydown", e => {
    if (e.key === "Escape") id("imgLightbox").hidden = true;
  });
}

async function start() {
  bindEvents();
  const loadingBox = id("loadingBox");
  try {
    const params = new URLSearchParams(location.hash.slice(1));
    const cloudToken = params.get("cloud");
    const gasToken = params.get("token");
    let resp;

    if (cloudToken) {
      if (!/^[a-f0-9]{32}$/.test(cloudToken)) throw new Error("請開啟完整的雲端檢討網址。");
      mode = "cloud";
      reviewToken = cloudToken;
      const apiUrl = new URL("/api/review", location.origin);
      apiUrl.search = new URLSearchParams({ token: cloudToken }).toString();
      resp = await fetch(apiUrl, { credentials: "omit", referrerPolicy: "no-referrer" });
    } else {
      if (!/^[a-f0-9]{32}$/.test(gasToken || "")) throw new Error("請開啟老師提供的完整檢討網址。");
      mode = "gas";
      reviewToken = gasToken;
      const api = scannerReviewApi(params.get("api"));
      gasApiHref = api.href;
      api.search = new URLSearchParams({ action: "scannerReview", token: gasToken, audience: "student" }).toString();
      resp = await fetch(api, { credentials: "omit", referrerPolicy: "no-referrer" });
    }

    const data = await resp.json();
    if (!resp.ok || !data.success) {
      loadingBox.className = "status-box " + (data.closed ? "closed" : "error");
      loadingBox.textContent = (data.closed ? "🔒 " : "❌ ") + (data.message || "無法載入檢討資料。");
      return;
    }

    report = data.review;
    hasPrivateRecords = Boolean(data.hasPrivateRecords);
    hasStudentAuth = Boolean(data.hasStudentAuth);

    id("examTitle").textContent = report.title || "學生自主檢討與練習";
    document.title = `${report.title || "自主檢討"}｜學生練習`;
    const avgStr = report.classStats ? `班平均 ${report.classStats.average} 分` : "";
    id("examMeta").textContent = [report.date, `${report.count} 份作答`, `共 ${(report.questions || []).length} 題`, avgStr].filter(Boolean).join(" · ");

    // 決定是否顯示查分登入卡
    if (mode === "gas" && hasPrivateRecords && hasStudentAuth) {
      id("loginCard").hidden = false;
      id("noAuthNote").hidden = true;
    } else {
      id("loginCard").hidden = true;
      id("noAuthNote").hidden = false;
      if (mode === "cloud") {
        id("noAuthNoteText").textContent = "💡 本測驗為免登入公開檢討版（不含學生個資），你可直接查看班級概況、詳解，並重新洗牌練習。";
      } else if (!hasPrivateRecords) {
        id("noAuthNoteText").textContent = "💡 此份檢討未包含個人作答紀錄，你仍可查看班級概況、詳解並進行線上／列印練習。";
      } else {
        id("noAuthNoteText").textContent = "💡 老師尚未為本班設定查詢密碼，暫不開放個人查分；你仍可直接查看班級概況、詳解與重新洗牌練習！";
      }
    }

    loadingBox.hidden = true;
    id("mainTabs").hidden = false;
    syncMyAuthDependentControls();
    renderOverview();
    renderReviewList();
    renderPracticeHistory();
    switchTab("overview");
  } catch (err) {
    loadingBox.className = "status-box error";
    loadingBox.textContent = "❌ " + (err.message || "無法載入檢討資料，請確認網址是否完整。");
  }
}

start();
