import { LETTERS, scannerReviewApi } from "./exam-core.mjs";

const id = name => document.getElementById(name);
let report;
let index = 0;
let reveal = false;
const select = id("questionSelect");

function node(tag, name, text) {
  const item = document.createElement(tag);
  item.className = name;
  if (text !== undefined) item.textContent = text;
  return item;
}

function percent(count) {
  return report.count ? Math.round(count * 1000 / report.count) / 10 : 0;
}

function render() {
  const question = report.questions[index];
  select.value = index;
  id("previous").disabled = index === 0;
  id("next").disabled = index === report.questions.length - 1;
  const revealButton = id("showCorrect");
  revealButton.disabled = !question.correct;
  revealButton.textContent = reveal ? "隱藏正解" : "顯示正解";
  revealButton.setAttribute("aria-pressed", String(reveal));
  id("stem").textContent = `第 ${question.number} 題${question.stem ? "｜" + question.stem : "｜未匯入題幹"}`;
  const figure = id("figure");
  figure.hidden = !question.figure;
  if (question.figure) figure.src = question.figure;
  else figure.removeAttribute("src");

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
      img.style.cssText = "display:block;max-width:100%;max-height:24vh;object-fit:contain;margin-top:.4rem;border-radius:.4rem;";
      choiceBody.append(img);
    }
    const bar = node("progress", "bar");
    bar.max = report.count || 1;
    bar.value = count;
    bar.setAttribute("aria-label", `選擇 ${letter} 的人數`);
    row.append(node("span", "letter", letter), choiceBody,
      node("span", "choice-stat", `${count} 人（${percent(count)}%）`), bar);
    options.append(row);
  });
  id("answerMeta").textContent = `未作答 ${question.blank} 人（${percent(question.blank)}%）` +
    (reveal && question.wrong !== null ? `　答錯（含未作答）${question.wrong} 人（${percent(question.wrong)}%）` : "");
}

function move(next) {
  if (next < 0 || next >= report.questions.length || next === index) return;
  index = next;
  reveal = false;
  render();
  id("stem").focus({ preventScroll: true });
  window.scrollTo(0, 0);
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
    id("reportMeta").textContent = [report.date, `${report.count} 份答卷`].filter(Boolean).join("　·　");
    if (!report.questions.length) {
      id("loading").textContent = "這次測驗沒有可顯示的題目。";
      return;
    }
    select.replaceChildren(...report.questions.map((question, idx) => new Option(`第 ${question.number} 題`, idx)));
    id("previous").onclick = () => move(index - 1);
    id("next").onclick = () => move(index + 1);
    select.onchange = () => move(Number(select.value));
    id("showCorrect").onclick = () => { reveal = !reveal; render(); };
    addEventListener("keydown", event => {
      if (event.target.matches?.("select, input, textarea")) return;
      if (event.key === "ArrowLeft") move(index - 1);
      if (event.key === "ArrowRight") move(index + 1);
    });
    if (document.fullscreenEnabled && document.documentElement.requestFullscreen) {
      id("fullscreen").hidden = false;
      id("fullscreen").onclick = async () => {
        try {
          if (document.fullscreenElement) await document.exitFullscreen();
          else await document.documentElement.requestFullscreen();
        } catch {}
      };
      document.addEventListener("fullscreenchange", () => {
        id("fullscreen").textContent = document.fullscreenElement ? "離開全螢幕" : "全螢幕";
      });
    }
    render();
    id("loading").hidden = true;
    id("reviewContent").hidden = false;
  } catch (error) {
    id("loading").textContent = error.message || "無法載入檢討資料。";
  }
}

start();
