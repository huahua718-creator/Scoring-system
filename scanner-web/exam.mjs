import { arrangeExam, LETTERS, ORDER_DEPENDENT, parseTextExam, scannerReviewApi } from "./exam-core.mjs";

const id = name => document.getElementById(name);
const versionKey = "omr_vercel_exam_version";
const maxFileSize = 9 * 1024 * 1024;
const pdfLibrary = "https://cdn.jsdelivr.net/npm/pdfjs-dist@4.10.38/legacy/build/";
let draft = [];
let preview = null;
let sources = [];
let version = null;
let latestReport = null;
let importing = false;

function status(message, error = false) {
  id("examStatus").textContent = message;
  id("examStatus").classList.toggle("text-rose-700", error);
}

function element(tag, css, text) {
  const node = document.createElement(tag);
  node.className = css;
  if (text !== undefined) node.textContent = text;
  return node;
}

function fileData(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(String(reader.result).split(",")[1]);
    reader.onerror = () => reject(new Error("無法讀取檔案。"));
    reader.readAsDataURL(file);
  });
}

function examFileType(file) {
  const extension = file.name.split(".").pop().toLowerCase();
  return { pdf: "application/pdf", jpg: "image/jpeg", jpeg: "image/jpeg",
    png: "image/png", webp: "image/webp" }[extension];
}

async function extractPdf(file) {
  const pdfjs = await import(pdfLibrary + "pdf.min.mjs");
  pdfjs.GlobalWorkerOptions.workerSrc = pdfLibrary + "pdf.worker.min.mjs";
  const task = pdfjs.getDocument({ data: await file.arrayBuffer(), isEvalSupported: false });
  try {
    const pdf = await task.promise;
    const pages = [];
    for (let index = 1; index <= pdf.numPages; index++) {
      const page = await pdf.getPage(index);
      const { items } = await page.getTextContent();
      let text = "", y = null, right = null;
      for (const item of items) {
        if (typeof item.str !== "string") continue;
        const nextY = item.transform[5];
        const x = item.transform[4];
        if (y !== null && Math.abs(nextY - y) > 3 && !text.endsWith("\n")) text += "\n";
        else if (right !== null && !/\s$/.test(text) && x > right + 2) text += " ";
        text += item.str + (item.hasEOL ? "\n" : "");
        y = nextY;
        right = item.hasEOL ? null : x + item.width;
      }
      if (!text.trim()) return [];
      pages.push(text);
    }
    return parseTextExam(pages.join("\n"));
  } finally {
    await task.destroy();
  }
}

function setSources(files) {
  sources.forEach(source => URL.revokeObjectURL(source.url));
  sources = files.map(file => {
    const type = examFileType(file);
    return { file, type, url: URL.createObjectURL(new Blob([file], { type })) };
  });
  id("examSourceLinks").replaceChildren(...sources.map(({ file, url }) => {
    const link = element("a", "text-sm font-semibold text-blue-800 underline", file.name);
    link.href = url;
    link.target = "_blank";
    link.rel = "noopener";
    return link;
  }));
  const select = id("examSourceSelect");
  select.replaceChildren(...sources.map(({ file }, i) => new Option(file.name, i)));
  const panel = id("examSourcePreview");
  panel.hidden = !sources.length;
  panel.open = Boolean(sources.length) && matchMedia("(min-width: 1024px)").matches;
  if (sources.length) showSource(0);
}

function showSource(index) {
  const source = sources[index];
  if (!source) return;
  const view = id("examSourceCanvas");
  const isPdf = source.type === "application/pdf";
  const item = element(isPdf ? "iframe" : "img", isPdf ? "h-[55vh] w-full rounded border" : "max-w-full");
  if (isPdf) item.title = source.file.name;
  else item.alt = source.file.name;
  item.src = source.url;
  view.replaceChildren(item);
}

function invalidatePreview() {
  preview = null;
  id("examPreview").hidden = true;
}

async function importExam() {
  const files = Array.from(id("examFiles").files);
  if (!files.length || importing) return;
  if (files.some(file => !examFileType(file) || !file.size || file.size > maxFileSize)) {
    status("請選擇每個 9 MB 以內的 PDF、JPEG、PNG 或 WebP 檔案。", true);
    return;
  }
  importing = true;
  id("examImportButton").disabled = true;
  try {
    const next = [];
    for (const [index, file] of files.entries()) {
      const fileType = examFileType(file);
      status(`正在擷取第 ${index + 1} / ${files.length} 個檔案…`);
      let questions = [];
      if (fileType === "application/pdf" && !id("examForceVision").checked) {
        try { questions = await extractPdf(file); } catch (error) { console.warn("PDF 文字擷取失敗", error); }
      }
      if (!questions.length) {
        status(`Gemini 正在辨識第 ${index + 1} / ${files.length} 個檔案…`);
        const result = await window.scannerExamBridge.post("scannerRecognizeExam", {
          mimeType: fileType, base64: await fileData(file)
        });
        questions = result.questions;
      }
      next.push(...questions);
    }
    if (!next.length || next.length > 40) throw new Error("請匯入含 1–40 道選擇題的試卷。");
    draft = next.map(question => ({
      ...question, locked: question.locked || ORDER_DEPENDENT.test(question.options.join(" "))
    }));
    if (!id("examPaperTitle").value.trim()) id("examPaperTitle").value =
      id("examNameInput").value.trim() || files[0].name.replace(/\.[^.]+$/, "").slice(0, 200);
    setSources(files);
    invalidatePreview();
    renderEditor();
    status(`已匯入 ${draft.length} 題，請對照原卷校對題幹、選項與原始正解。`);
  } catch (error) {
    status(error.message, true);
  } finally {
    importing = false;
    id("examImportButton").disabled = false;
  }
}

function editField(label, value, update, rows = 0) {
  const wrapper = element("label", "block text-sm font-semibold text-slate-700", label);
  const input = element(rows ? "textarea" : "input", "mt-1 block w-full rounded-lg border border-slate-300 px-2 py-1.5 font-normal");
  if (rows) input.rows = rows;
  input.value = value;
  input.oninput = () => { update(input.value); invalidatePreview(); };
  wrapper.append(input);
  return wrapper;
}

function checkField(label, checked, update) {
  const wrapper = element("label", "flex items-center gap-2 text-sm text-slate-700");
  const input = document.createElement("input");
  input.type = "checkbox";
  input.checked = Boolean(checked);
  input.onchange = () => { update(input.checked); invalidatePreview(); };
  wrapper.append(input, label);
  return wrapper;
}

async function compressFigure(file) {
  if (!file || !["image/jpeg", "image/png", "image/webp"].includes(examFileType(file))) {
    throw new Error("題圖請使用 JPEG、PNG 或 WebP。");
  }
  const url = URL.createObjectURL(file);
  try {
    const image = new Image();
    image.src = url;
    await image.decode();
    const scale = Math.min(1, 1400 / Math.max(image.width, image.height));
    const canvas = document.createElement("canvas");
    canvas.width = Math.max(1, Math.round(image.width * scale));
    canvas.height = Math.max(1, Math.round(image.height * scale));
    const context = canvas.getContext("2d");
    context.fillStyle = "white";
    context.fillRect(0, 0, canvas.width, canvas.height);
    context.drawImage(image, 0, 0, canvas.width, canvas.height);
    return canvas.toDataURL("image/jpeg", 0.83);
  } finally {
    URL.revokeObjectURL(url);
  }
}

function renderEditor() {
  id("examEditor").hidden = !draft.length;
  const list = id("examQuestionEditor");
  list.replaceChildren();
  draft.forEach((question, index) => {
    const card = element("fieldset", "space-y-2 rounded-xl border border-slate-200 p-3");
    card.append(element("legend", "px-1 text-sm font-bold text-slate-800", `第 ${index + 1} 筆題目`));
    card.append(editField("原卷題號", question.number || "", value => { question.number = Number(value); }));
    card.append(editField("完整題幹與題組文字", question.stem, value => { question.stem = value; }, 3));
    for (let i = 0; i < 5; i++) {
      card.append(editField(`${LETTERS[i]} 選項`, question.options[i] || "", value => { question.options[i] = value; }, 2));
    }
    const key = element("label", "block text-sm font-semibold text-slate-700", "原始正解");
    const select = element("select", "ml-2 rounded-lg border border-slate-300 p-1");
    select.append(new Option("待選", ""), ...[...LETTERS].map(letter => new Option(letter, letter)));
    select.value = question.correct;
    select.onchange = () => { question.correct = select.value; invalidatePreview(); };
    key.append(select);
    card.append(key, checkField("鎖定原選項順序", question.locked, value => { question.locked = value; }),
      checkField("本題有圖表", question.figureRequired, value => { question.figureRequired = value; }));
    const imageLabel = element("label", "block text-sm text-slate-700", "附上原卷題圖");
    const figure = document.createElement("input");
    figure.type = "file";
    figure.accept = "image/jpeg,image/png,image/webp";
    figure.className = "ml-2 max-w-full";
    figure.onchange = async () => {
      if (!figure.files[0]) return;
      try {
        question.figure = await compressFigure(figure.files[0]);
        question.figureRequired = true;
        invalidatePreview();
        renderEditor();
      } catch (error) { status(error.message, true); }
    };
    imageLabel.append(figure);
    card.append(imageLabel);
    if (question.figure) {
      const image = element("img", "max-h-40 max-w-full rounded border");
      image.src = question.figure;
      image.alt = "題圖";
      const removeFigure = element("button", "text-xs text-rose-700 underline", "移除題圖");
      removeFigure.type = "button";
      removeFigure.onclick = () => { delete question.figure; invalidatePreview(); renderEditor(); };
      card.append(image, removeFigure);
    }
    const remove = element("button", "text-xs text-rose-700 underline", "移除本題");
    remove.type = "button";
    remove.onclick = () => { draft.splice(index, 1); invalidatePreview(); renderEditor(); };
    card.append(remove);
    list.append(card);
  });
}

function createPreview(target) {
  try {
    const title = id("examPaperTitle").value.trim();
    if (!title || title.length > 200) throw new Error("請填寫 200 字以內的試卷名稱。");
    const questions = draft.map(question => {
      const options = Array.from({ length: 5 }, (_, i) => (question.options[i] || "").trim());
      while (options.at(-1) === "") options.pop();
      return { ...question, stem: question.stem.trim(), options };
    });
    if (questions.reduce((sum, question) => sum + (question.figure?.length || 0), 0) > 2_000_000) {
      throw new Error("題圖合計過大，請裁切或縮小圖片後再試。");
    }
    preview = { title, questions: arrangeExam(questions, target) };
    id("examPreview").hidden = false;
    id("examNewKey").textContent = preview.questions.map(question => question.correct).join(" ");
    id("examPreviewQuestions").replaceChildren(...paperQuestions(preview.questions));
    status("已產生新版，請核對後列印，並將同一版本套用到讀卡設定。");
  } catch (error) {
    invalidatePreview();
    status(error.message, true);
  }
}

function paperQuestions(questions) {
  return questions.map(question => {
    const article = element("article", "exam-paper-question");
    article.append(element("h2", "", `${question.number}. ${question.stem}`));
    if (question.figure) {
      const image = element("img", "exam-paper-figure");
      image.src = question.figure;
      image.alt = `第 ${question.number} 題圖表`;
      article.append(image);
    }
    const options = element("ol", "exam-paper-options");
    options.type = "A";
    question.options.forEach(option => options.append(element("li", "", option)));
    article.append(options);
    return article;
  });
}

async function printExam() {
  if (!preview) return;
  const sheet = id("examPrintSheet");
  sheet.replaceChildren(element("h1", "", preview.title), ...paperQuestions(preview.questions));
  await Promise.all([...sheet.querySelectorAll("img")].map(image => image.decode()));
  window.print();
}

function renderVersion() {
  id("examActiveVersion").textContent = version ? `已套用：${version.title}（${version.questions.length} 題）` : "";
  id("examDetachVersion").hidden = !version;
}

function applyVersion() {
  if (!preview) return;
  try {
    window.scannerExamBridge.applyVersion(preview, () => localStorage.setItem(versionKey, JSON.stringify(preview)));
    version = preview;
    renderVersion();
    status("已套用新版名稱與正解，可開始讀卡。");
  } catch (error) { status(error.message, true); }
}

function reviewUrl(api, token) {
  const url = new URL("./review.html", location.href);
  url.hash = new URLSearchParams({ api: scannerReviewApi(api).href, token }).toString();
  return url.href;
}

function renderSubmittedReview(report, token, api, retry) {
  latestReport = { report, token, api, retry };
  id("examReport").hidden = false;
  id("examReportHeading").textContent = `${report.title}｜逐題統計（${report.count} 份）`;
  const rows = [...report.questions].sort((a, b) => id("examReportSort").value === "wrong"
    ? (b.wrong ?? -1) - (a.wrong ?? -1) || a.number - b.number : a.number - b.number);
  const percent = value => report.count ? `${Math.round(value * 1000 / report.count) / 10}%` : "0%";
  const body = id("examReportRows");
  body.replaceChildren();
  for (const question of rows) {
    const tr = element("tr", "border-b border-slate-200");
    const values = [`第 ${question.number} 題${question.stem ? "\n" + question.stem : ""}`, question.correct || "—",
      ...question.counts.map(value => `${value}（${percent(value)}）`), question.blank,
      question.wrong === null ? "—" : `${question.wrong}（${percent(question.wrong)}）`];
    values.forEach((value, index) => tr.append(element("td", index === 0 ? "min-w-[12rem] whitespace-pre-line p-2" : "whitespace-nowrap p-2", value)));
    body.append(tr);
  }
  id("examReviewActions").hidden = !token;
  const pushPanel = id("screenPushPanel");
  if (pushPanel) pushPanel.hidden = !token;
  id("examRetryReview").hidden = Boolean(token) || !retry;
  id("examReviewStatus").textContent = token ? "已產生檢討網址！可直接輸入大屏房間碼推送，或複製連結貼到 Screen Remote / Screen Pusher。"
    : "成績已寫入，檢討連結尚未建立。可單獨重試建立連結。";
  if (token) {
    id("examOpenReview").href = api === "__cloud__" && window.scannerCloudRelay
      ? window.scannerCloudRelay.buildCloudReviewUrl(token)
      : reviewUrl(api, token);
  }
}

function renderCloudReview(report, cloudToken) {
  renderSubmittedReview(report, cloudToken, "__cloud__", null);
  id("examReviewStatus").textContent = "✅ 已建立免登入雲端檢討頁（30 天有效）！直接輸入大屏房間碼即可推送至 screen-remote / screen-pusher。";
}

export function setupExamWorkflow() {
  try { version = JSON.parse(localStorage.getItem(versionKey) || "null"); } catch {}
  renderVersion();
  id("examImportButton").onclick = importExam;
  id("examSourceSelect").onchange = event => showSource(Number(event.target.value));
  id("examAddQuestion").onclick = () => {
    if (draft.length >= 40) return status("一份試卷最多 40 題。", true);
    draft.push({ number: draft.length + 1, stem: "", options: [], correct: "", locked: false });
    invalidatePreview();
    renderEditor();
  };
  id("examPaperTitle").oninput = invalidatePreview;
  id("examBalance").onclick = () => createPreview(null);
  id("examApplyCustom").onclick = () => createPreview(id("examTargetKey").value);
  id("examPrint").onclick = () => printExam().catch(error => status(error.message, true));
  id("examApplyVersion").onclick = applyVersion;
  id("examDetachVersion").onclick = () => {
    if (window.scannerExamBridge.hasRecords()) return status("請先完成目前這批讀卡，再解除試卷版本。", true);
    localStorage.removeItem(versionKey);
    version = null;
    renderVersion();
  };
  id("examReportSort").onchange = () => {
    if (latestReport) renderSubmittedReview(latestReport.report, latestReport.token, latestReport.api, latestReport.retry);
  };
  id("examCopyReview").onclick = () => window.scannerExamBridge.copy(id("examOpenReview").href, "examCopyReview");
  id("examRetryReview").onclick = async event => {
    const button = event.currentTarget;
    const current = latestReport;
    button.disabled = true;
    try {
      const response = await current.retry();
      renderSubmittedReview(current.report, response.reviewToken, current.api, current.retry);
    } catch (error) { id("examReviewStatus").textContent = error.message; }
    finally { button.disabled = false; }
  };
  window.scannerExam = {
    currentQuestions(name, answers) {
      if (!version) return [];
      if (version.title !== name || version.questions.some(question => answers[question.number] !== question.correct) ||
          Object.entries(answers).some(([number, answer]) => answer && !version.questions.some(question => question.number === Number(number)))) {
        throw new Error("目前的測驗名稱或正解和已套用的試卷不同。請先核對試卷版本。");
      }
      return version.questions;
    },
    getCurrentVersion() {
      return version ? JSON.parse(JSON.stringify(version)) : null;
    },
    loadVersion(importedVersion) {
      if (importedVersion && Array.isArray(importedVersion.questions) && importedVersion.questions.length > 0) {
        version = importedVersion;
        try { localStorage.setItem(versionKey, JSON.stringify(version)); } catch {}
      } else {
        version = null;
        try { localStorage.removeItem(versionKey); } catch {}
      }
      renderVersion();
    },
    showReport: renderSubmittedReview,
    showCloudReport: renderCloudReview
  };
}

setupExamWorkflow();
