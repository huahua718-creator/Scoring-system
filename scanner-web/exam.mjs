import { arrangeExam, LETTERS, ORDER_DEPENDENT, parseExplanationText, parseTextExam, scannerReviewApi } from "./exam-core.mjs";
import { renderDynamicAnswerCard } from "./card-generator.mjs";
import { normalizeTableSource, renderSafeTableElement, serializeTableDataForWord } from "./table-safe.mjs";
import { decodeOleEquation, decodeWmfEquation } from "./ole-equation.mjs";

const id = name => document.getElementById(name);
const versionKey = "omr_vercel_exam_version";
const maxFileSize = 12 * 1024 * 1024;
const pdfLibrary = "https://cdn.jsdelivr.net/npm/pdfjs-dist@4.10.38/legacy/build/";
const jszipUrl = "https://cdn.jsdelivr.net/npm/jszip@3.10.1/+esm";
let draft = [];
let preview = null;
let sources = [];
let version = null;
let latestReport = null;
let importing = false;
const dataUrlSizeCache = new Map();

const PRINT_IMAGE_LIMITS = {
  single: {
    figure: { maxWmm: 145, maxHmm: 85, minWmm: 60, minHmm: 35 },
    option: { maxWmm: 68, maxHmm: 45, minWmm: 32, minHmm: 22 }
  },
  twoCol: {
    figure: { maxWmm: 78, maxHmm: 62, minWmm: 48, minHmm: 30 },
    option: { maxWmm: 58, maxHmm: 38, minWmm: 28, minHmm: 20 }
  }
};

// 解析 Word 舊式 EQ 域指令（如 \f(1,3)、\f(\s\up2(1),\s\do2(3))、\f(1;3)、\r(2)）
export function parseWordEqField(instr) {
  const mEq = String(instr || "").match(/^\s*EQ\b([\s\S]*)/i);
  if (!mEq) return "";

  const splitTopArgs = argStr => {
    const args = [];
    let depth = 0, cur = "";
    for (let i = 0; i < argStr.length; i++) {
      const ch = argStr[i];
      if (ch === "(") depth++;
      else if (ch === ")") depth = Math.max(0, depth - 1);
      else if ((ch === "," || ch === ";") && depth === 0) {
        args.push(cur.trim());
        cur = "";
        continue;
      }
      cur += ch;
    }
    args.push(cur.trim());
    return args;
  };

  const readBalanced = (str, openIdx) => {
    let depth = 0;
    for (let i = openIdx; i < str.length; i++) {
      if (str[i] === "(") depth++;
      else if (str[i] === ")") {
        depth--;
        if (depth === 0) return i;
      }
    }
    return -1;
  };

  const renderExpr = raw => {
    let out = "";
    let i = 0;
    while (i < raw.length) {
      if (raw[i] === "\\") {
        const cmdMatch = raw.slice(i).match(/^\\([a-zA-Z]+)(?:[a-zA-Z0-9\s.+\-]*?)\(/);
        if (cmdMatch) {
          const cmd = cmdMatch[1].toLowerCase();
          const openIdx = i + cmdMatch[0].length - 1;
          const closeIdx = readBalanced(raw, openIdx);
          if (closeIdx > openIdx) {
            const inner = raw.slice(openIdx + 1, closeIdx);
            const args = splitTopArgs(inner).map(renderExpr);
            if (cmd === "f" && args.length >= 2) {
              out += `${args[0]}/${args[1]}`;
            } else if (cmd === "r") {
              out += args.length >= 2 && args[0] ? `${args[0]}√(${args[1]})` : `√(${args[0] || ""})`;
            } else {
              out += args.join("");
            }
            i = closeIdx + 1;
            continue;
          }
        }
        // 略過無括號的 EQ 格式修飾開關（如 \s\up2(1) 前方的 \s）
        const flagMatch = raw.slice(i).match(/^\\(?:s|up\s*\d*|do\s*\d*|fo\s*\d*|ba\s*\d*|li\s*\d*|al|ar|ac|ad)(?=[\\(\s,;)]|$)/i);
        if (flagMatch) {
          i += flagMatch[0].length;
          continue;
        }
      }
      out += raw[i++];
    }
    return out.replace(/\s+/g, " ").trim();
  };

  return renderExpr(mEq[1]);
}

export function parseCssLengthToMm(val) {
  const m = String(val || "").trim().match(/^([0-9]+(?:\.[0-9]+)?)\s*(pt|in|cm|mm|px)?$/i);
  if (!m) return 0;
  const num = Number(m[1]);
  const unit = (m[2] || "pt").toLowerCase();
  if (!Number.isFinite(num) || num <= 0) return 0;
  if (unit === "mm") return num;
  if (unit === "cm") return num * 10;
  if (unit === "in") return num * 25.4;
  if (unit === "px") return num * 25.4 / 96;
  return num * 25.4 / 72; // pt
}

export function computePrintImageBox(nat, preferredSizeMm, limits) {
  const natW = Math.max(1, Number(nat?.width) || 1);
  const natH = Math.max(1, Number(nat?.height) || 1);
  const aspect = natW / natH;
  const { maxWmm, maxHmm, minWmm = 0, minHmm = 0 } = limits;

  let wMm, hMm;
  if (preferredSizeMm && preferredSizeMm.widthMm > 5 && preferredSizeMm.heightMm > 5) {
    wMm = preferredSizeMm.widthMm;
    hMm = wMm / aspect;
  } else {
    wMm = natW * 25.4 / 96;
    hMm = wMm / aspect;
    if (wMm < minWmm && hMm < minHmm) {
      const upScale = Math.min(2.0, Math.min(minWmm / wMm, minHmm / hMm));
      wMm *= upScale;
      hMm *= upScale;
    }
  }

  const downScale = Math.min(1, maxWmm / wMm, maxHmm / hMm);
  wMm = Math.max(8, Math.round(wMm * downScale * 10) / 10);
  hMm = Math.max(8, Math.round(hMm * downScale * 10) / 10);
  return {
    widthMm: wMm,
    heightMm: hMm,
    widthPx: Math.max(1, Math.round(wMm * 96 / 25.4)),
    heightPx: Math.max(1, Math.round(hMm * 96 / 25.4))
  };
}

async function measureDataUrlSize(dataUrl) {
  if (!dataUrl) return null;
  if (dataUrlSizeCache.has(dataUrl)) return dataUrlSizeCache.get(dataUrl);
  const img = new Image();
  img.src = dataUrl;
  try {
    await img.decode();
    const size = { width: img.naturalWidth || 1, height: img.naturalHeight || 1 };
    dataUrlSizeCache.set(dataUrl, size);
    return size;
  } catch {
    return null;
  }
}

function status(message, error = false, success = false) {
  const el = id("examStatus");
  if (!el) return;
  el.textContent = message;
  el.classList.toggle("text-rose-700", Boolean(error));
  el.classList.toggle("text-emerald-700", Boolean(success && !error));
  el.classList.toggle("font-bold", Boolean(error || success));
  el.classList.toggle("text-slate-700", !error && !success);
}

function element(tag, css, text) {
  const node = document.createElement(tag);
  if (css) node.className = css;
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
  const extension = (file.name.split(".").pop() || "").toLowerCase();
  return {
    pdf: "application/pdf",
    docx: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    jpg: "image/jpeg",
    jpeg: "image/jpeg",
    png: "image/png",
    webp: "image/webp"
  }[extension];
}

async function compressBlobToDataUrl(blob, maxDim = 1200) {
  const url = URL.createObjectURL(blob);
  try {
    const image = new Image();
    image.src = url;
    await image.decode();
    const scale = Math.min(1, maxDim / Math.max(image.width, image.height));
    const canvas = document.createElement("canvas");
    canvas.width = Math.max(1, Math.round(image.width * scale));
    canvas.height = Math.max(1, Math.round(image.height * scale));
    const context = canvas.getContext("2d");
    context.fillStyle = "white";
    context.fillRect(0, 0, canvas.width, canvas.height);
    context.drawImage(image, 0, 0, canvas.width, canvas.height);
    return canvas.toDataURL("image/jpeg", 0.82);
  } finally {
    URL.revokeObjectURL(url);
  }
}

async function compressFigure(file) {
  if (!file || !["image/jpeg", "image/png", "image/webp"].includes(examFileType(file))) {
    throw new Error("題圖請使用 JPEG、PNG 或 WebP。");
  }
  return compressBlobToDataUrl(file, 1400);
}

/* =========================================================================
   1. Word (.docx) 前端原生解析（自動擷取文字、答案、題幹附圖與選項附圖）
   ========================================================================= */
async function extractDocx(file) {
  const mod = await import(jszipUrl);
  const JSZip = mod.default || mod;
  const zip = await JSZip.loadAsync(await file.arrayBuffer());
  const docFile = zip.file("word/document.xml");
  if (!docFile) throw new Error("無法讀取此 .docx 檔案內容，請確認為標準 Word (.docx) 格式。");

  const parser = new DOMParser();
  const relMap = new Map();
  const relsFile = zip.file("word/_rels/document.xml.rels");
  if (relsFile) {
    const relsXml = parser.parseFromString(await relsFile.async("text"), "application/xml");
    relsXml.querySelectorAll("Relationship").forEach(rel => {
      const rId = rel.getAttribute("Id");
      const target = rel.getAttribute("Target") || "";
      if (rId && target) {
        const clean = target.replace(/^\/+/, "");
        relMap.set(rId, clean.startsWith("word/") ? clean : "word/" + clean);
      }
    });
  }

  const imageCache = new Map();
  const imageSizeMap = new Map();
  const unsupportedVectorIds = new Set();
  async function loadDocxImage(rId, maxDim = 1100) {
    if (!rId || !relMap.has(rId)) return "";
    if (imageCache.has(rId)) return imageCache.get(rId);
    const mediaPath = relMap.get(rId);
    const mediaFile = zip.file(mediaPath);
    if (!mediaFile) return "";
    try {
      const ext = (mediaPath.split(".").pop() || "").toLowerCase();
      if (ext === "wmf" || ext === "emf") {
        unsupportedVectorIds.add(rId);
        return "";
      }
      const mime = { png: "image/png", jpg: "image/jpeg", jpeg: "image/jpeg", webp: "image/webp", gif: "image/gif", bmp: "image/bmp" }[ext];
      if (!mime) return "";
      const blob = new Blob([await mediaFile.async("arraybuffer")], { type: mime });
      const dataUrl = await compressBlobToDataUrl(blob, maxDim);
      imageCache.set(rId, dataUrl);
      return dataUrl;
    } catch (err) {
      console.warn("略過無法解碼的 Word 內嵌圖片:", mediaPath, err);
      return "";
    }
  }

  const docXml = parser.parseFromString(await docFile.async("text"), "application/xml");
  const bodyNode = docXml.getElementsByTagNameNS("*", "body")[0] || docXml.documentElement;
  const lines = [];
  const tables = [];

  // 讀取 word/numbering.xml，還原 Word 自動編號（<w:numPr>）的起始題號
  const numStartMap = new Map();
  const numCounterMap = new Map();
  const numFile = zip.file("word/numbering.xml");
  if (numFile) {
    try {
      const numXml = parser.parseFromString(await numFile.async("text"), "application/xml");
      const absStart = new Map();
      Array.from(numXml.getElementsByTagNameNS("*", "abstractNum")).forEach(an => {
        const aid = an.getAttribute("w:abstractNumId") || an.getAttribute("abstractNumId");
        const lvls = Array.from(an.getElementsByTagNameNS("*", "lvl"));
        const lvl0 = lvls.find(l => (l.getAttribute("w:ilvl") || l.getAttribute("ilvl")) === "0") || lvls[0];
        if (aid && lvl0) {
          const st = lvl0.getElementsByTagNameNS("*", "start")[0];
          const val = parseInt(st?.getAttribute("w:val") || st?.getAttribute("val") || "1", 10);
          absStart.set(aid, Number.isFinite(val) ? val : 1);
        }
      });
      Array.from(numXml.getElementsByTagNameNS("*", "num")).forEach(n => {
        const nid = n.getAttribute("w:numId") || n.getAttribute("numId");
        const absRef = n.getElementsByTagNameNS("*", "abstractNumId")[0];
        const aid = absRef?.getAttribute("w:val") || absRef?.getAttribute("val");
        let startVal = absStart.get(aid) ?? 1;
        const lvlOverride = n.getElementsByTagNameNS("*", "startOverride")[0];
        if (lvlOverride) {
          const ov = parseInt(lvlOverride.getAttribute("w:val") || lvlOverride.getAttribute("val") || "", 10);
          if (Number.isFinite(ov)) startVal = ov;
        }
        if (nid) numStartMap.set(nid, startVal);
      });
    } catch (e) { console.warn("numbering.xml 解析略過:", e); }
  }

  const getParagraphNumberPrefix = (pNode) => {
    const pPr = Array.from(pNode.childNodes).find(n => n.nodeType === 1 && n.localName === "pPr");
    if (!pPr) return "";
    const numPr = Array.from(pPr.childNodes).find(n => n.nodeType === 1 && n.localName === "numPr");
    if (!numPr) return "";
    const numIdNode = Array.from(numPr.childNodes).find(n => n.nodeType === 1 && n.localName === "numId");
    const ilvlNode = Array.from(numPr.childNodes).find(n => n.nodeType === 1 && n.localName === "ilvl");
    const numId = numIdNode?.getAttribute("w:val") || numIdNode?.getAttribute("val");
    const ilvl = ilvlNode?.getAttribute("w:val") || ilvlNode?.getAttribute("val") || "0";
    if (!numId || numId === "0" || ilvl !== "0") return "";
    const next = numCounterMap.has(numId) ? numCounterMap.get(numId) + 1 : (numStartMap.get(numId) ?? 1);
    numCounterMap.set(numId, next);
    return `${next}. `;
  };

  const extractParagraphText = (pNode, withAutoNum = false) => {
    let line = "";
    // 追蹤 Word 舊式欄位域代碼 { EQ \f(分子,分母) }（巢狀域用堆疊隔離）
    const fieldStack = [];
    const walk = node => {
      if (!node || node.nodeType !== 1) return;
      const local = node.localName;
      if (local === "fldSimple") {
        const instr = node.getAttribute("w:instr") || node.getAttribute("instr") || "";
        const parsedEq = parseWordEqField(instr);
        if (parsedEq) {
          line += parsedEq;
          return;
        }
        for (const child of node.childNodes) walk(child);
        return;
      }
      if (local === "fldChar") {
        const fType = node.getAttribute("w:fldCharType") || node.getAttribute("fldCharType") || "";
        if (fType === "begin") {
          fieldStack.push({ state: "instr", instr: "" });
        } else if (fieldStack.length) {
          const top = fieldStack[fieldStack.length - 1];
          if (fType === "separate") {
            top.state = "result";
          } else if (fType === "end") {
            const finished = fieldStack.pop();
            const parsedEq = parseWordEqField(finished.instr);
            if (parsedEq) line += parsedEq;
          }
        }
        return;
      }
      if (local === "instrText") {
        const top = fieldStack[fieldStack.length - 1];
        if (top && top.state === "instr") top.instr += node.textContent || "";
        return;
      }
      if (local === "drawing") {
        const extNode = node.getElementsByTagNameNS("*", "extent")[0] || node.getElementsByTagNameNS("*", "ext")[0];
        const cx = Number(extNode?.getAttribute("cx") || 0);
        const cy = Number(extNode?.getAttribute("cy") || 0);
        if (cx > 0 && cy > 0) {
          const widthMm = cx / 36000;
          const heightMm = cy / 36000;
          if (widthMm > 5 && heightMm > 5) {
            Array.from(node.getElementsByTagNameNS("*", "blip")).forEach(b => {
              const rId = b.getAttribute("r:embed") || b.getAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "embed");
              if (rId && !imageSizeMap.has(rId)) imageSizeMap.set(rId, { widthMm, heightMm });
            });
          }
        }
      }
      if (local === "shape") {
        const styleAttr = node.getAttribute("style") || "";
        const wM = styleAttr.match(/(?:^|;)\s*width\s*:\s*([^;]+)/i);
        const hM = styleAttr.match(/(?:^|;)\s*height\s*:\s*([^;]+)/i);
        const widthMm = wM ? parseCssLengthToMm(wM[1]) : 0;
        const heightMm = hM ? parseCssLengthToMm(hM[1]) : 0;
        if (widthMm > 5 && heightMm > 5) {
          Array.from(node.getElementsByTagNameNS("*", "imagedata")).forEach(im => {
            const rId = im.getAttribute("r:id") || im.getAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "id");
            if (rId && !imageSizeMap.has(rId)) imageSizeMap.set(rId, { widthMm, heightMm });
          });
        }
      }
      if (local === "t") { line += node.textContent || ""; return; }
      if (local === "tab") { line += " "; return; }
      if (local === "br") { line += "\n"; return; }
      // Word 數學公式分數 <m:f>（例如第 13 題 1/2、1/3）
      if (local === "f") {
        const numNode = Array.from(node.childNodes).find(c => c.nodeType === 1 && c.localName === "num");
        const denNode = Array.from(node.childNodes).find(c => c.nodeType === 1 && c.localName === "den");
        if (numNode && denNode) {
          walk(numNode);
          line += "/";
          walk(denNode);
          return;
        }
      }
      if (local === "object") {
        const oleNode = node.getElementsByTagNameNS("*", "OLEObject")[0];
        const progId = oleNode?.getAttribute("ProgID") || oleNode?.getAttribute("progId") || "";
        if (/^Equation\b/i.test(progId)) {
          const oleRid = oleNode.getAttribute("r:id") || oleNode.getAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "id") || "";
          const imgDataNode = node.getElementsByTagNameNS("*", "imagedata")[0];
          const blipNode = node.getElementsByTagNameNS("*", "blip")[0];
          const imgRid = (imgDataNode && (imgDataNode.getAttribute("r:id") || imgDataNode.getAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "id")))
            || (blipNode && (blipNode.getAttribute("r:embed") || blipNode.getAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "embed")))
            || "";
          if (oleRid || imgRid) {
            line += `[[OLE:${oleRid}|${imgRid}]]`;
            return;
          }
        }
      }
      if (local === "blip") {
        const rId = node.getAttribute("r:embed") || node.getAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "embed");
        if (rId) line += ` [[IMG:${rId}]] `;
        return;
      }
      if (local === "imagedata") {
        const rId = node.getAttribute("r:id") || node.getAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "id");
        if (rId) line += ` [[IMG:${rId}]] `;
        return;
      }
      for (const child of node.childNodes) walk(child);
    };
    walk(pNode);
    const trimmed = line.trim();
    if (!trimmed) return "";
    if (withAutoNum && !/^(?:[（(\[【]\s*[A-E]?\s*[）)\]】]\s*)?(?:第\s*)?\d{1,2}\s*[.、:：)）題]/.test(trimmed)) {
      const prefix = getParagraphNumberPrefix(pNode);
      if (prefix) return prefix + trimmed;
    }
    return trimmed;
  };

  // 判斷是否為「排版用表格」（例如台灣題庫常把題號與題幹／選項放進無框線表格）
  const isLayoutQuestionTable = (tblNode) => {
    const allText = Array.from(tblNode.getElementsByTagNameNS("*", "p"))
      .map(p => extractParagraphText(p, false))
      .join(" ");
    // 須同時含有 (A)(B)(C) 選項序列，或明確含「第 X 至 Y 題」題組標記，避免誤把資料表當排版表
    if (/[（(]\s*A\s*[）)]/.test(allText) && /[（(]\s*B\s*[）)]/.test(allText) && /[（(]\s*C\s*[）)]/.test(allText)) return true;
    if (/第\s*\d{1,2}\s*[至到~～\-－]\s*\d{1,2}\s*題/.test(allText)) return true;
    return false;
  };

  const flattenLayoutTable = (tblNode) => {
    const trNodes = Array.from(tblNode.childNodes).filter(n => n.nodeType === 1 && n.localName === "tr");
    const out = [];
    for (const tr of trNodes) {
      const tcNodes = Array.from(tr.childNodes).filter(n => n.nodeType === 1 && n.localName === "tc");
      const cellTexts = tcNodes.map(tc => {
        const parts = [];
        for (const child of Array.from(tc.childNodes)) {
          if (child.nodeType !== 1) continue;
          if (child.localName === "p") {
            const t = extractParagraphText(child, true);
            if (t) parts.push(t);
          } else if (child.localName === "tbl") {
            // 關鍵：外層是排版表格，但儲存格裡嵌著資料表格（如第 3 題比熱加熱表），必須保留為 [[TBL:idx]]！
            if (isLayoutQuestionTable(child)) {
              parts.push(...flattenLayoutTable(child));
            } else {
              const nestedTbl = serializeDocxTable(child);
              if (nestedTbl) {
                const tblIdx = tables.length;
                tables.push(nestedTbl);
                parts.push(`[[TBL:${tblIdx}]]`);
              }
            }
          }
        }
        return parts.join("\n");
      }).filter(Boolean);
      if (cellTexts.length) {
        // 若第一欄是純題號（如 "9."），與下一欄合併成同一行「9. ( D ) ...」
        if (cellTexts.length >= 2 && /^\d{1,2}\.?$/.test(cellTexts[0].trim())) {
          const num = cellTexts[0].trim().replace(/\.?$/, ".");
          out.push(`${num} ${cellTexts.slice(1).join(" ")}`);
        } else {
          out.push(cellTexts.join("\n"));
        }
      }
    }
    return out;
  };

  const serializeDocxTable = (tblNode) => {
    const trNodes = Array.from(tblNode.childNodes).filter(n => n.nodeType === 1 && n.localName === "tr");
    if (!trNodes.length) return null;
    const grid = [];
    trNodes.forEach((tr, rIdx) => {
      const tcNodes = Array.from(tr.childNodes).filter(n => n.nodeType === 1 && n.localName === "tc");
      const rowCells = [];
      let colCursor = 0;
      tcNodes.forEach(tc => {
        let colspan = 1;
        let vMerge = null;
        const tcPr = Array.from(tc.childNodes).find(n => n.nodeType === 1 && n.localName === "tcPr");
        if (tcPr) {
          const gridSpan = Array.from(tcPr.childNodes).find(n => n.nodeType === 1 && n.localName === "gridSpan");
          if (gridSpan) {
            const val = parseInt(gridSpan.getAttribute("w:val") || gridSpan.getAttribute("val") || "1", 10);
            if (val > 1) colspan = val;
          }
          const vmNode = Array.from(tcPr.childNodes).find(n => n.nodeType === 1 && n.localName === "vMerge");
          if (vmNode) {
            const vmVal = vmNode.getAttribute("w:val") || vmNode.getAttribute("val") || "";
            vMerge = vmVal === "restart" ? "restart" : "continue";
          }
        }
        const ps = Array.from(tc.getElementsByTagNameNS("*", "p"));
        const cellText = ps.map(p => extractParagraphText(p, false)).filter(Boolean).join("\n");
        if (vMerge === "continue") {
          for (let up = rIdx - 1; up >= 0; up--) {
            const target = grid[up]?.find(c => c.col === colCursor && !c.skip);
            if (target) { target.rowspan = (target.rowspan || 1) + 1; break; }
          }
          rowCells.push({ col: colCursor, skip: true });
        } else {
          rowCells.push({ col: colCursor, colspan, rowspan: 1, text: cellText, header: false, imgs: [], skip: false });
        }
        colCursor += colspan;
      });
      grid.push(rowCells);
    });
    const rows = grid
      .map(rowCells => rowCells.filter(c => !c.skip).map(({ text, colspan, rowspan, header, imgs }) => ({ text, colspan, rowspan, header, imgs })))
      .filter(r => r.length > 0);
    return rows.length ? { rows } : null;
  };

  const walkContainer = (container) => {
    for (const child of Array.from(container.childNodes)) {
      if (child.nodeType !== 1) continue;
      if (child.localName === "p") {
        const text = extractParagraphText(child, true);
        if (text) lines.push(text);
      } else if (child.localName === "tbl") {
        if (isLayoutQuestionTable(child)) {
          lines.push(...flattenLayoutTable(child));
        } else {
          const tblHtml = serializeDocxTable(child);
          if (tblHtml) {
            const tblIdx = tables.length;
            tables.push(tblHtml);
            lines.push(`[[TBL:${tblIdx}]]`);
          }
        }
      } else if (child.localName === "sdt") {
        const sdtContent = Array.from(child.childNodes).find(n => n.nodeType === 1 && n.localName === "sdtContent");
        if (sdtContent) walkContainer(sdtContent);
      }
    }
  };
  walkContainer(bodyNode);

  // 非同步將所有 [[OLE:oleRid|imgRid]] 舊式方程式物件解碼為純文字公式（失敗時保留待核對提示）
  const oleCache = new Map();
  async function resolveOleToken(oleRid, imgRid) {
    const key = `${oleRid}|${imgRid}`;
    if (oleCache.has(key)) return oleCache.get(key);
    let text = "";
    if (oleRid && relMap.has(oleRid)) {
      const oleFile = zip.file(relMap.get(oleRid));
      if (oleFile) {
        text = decodeOleEquation(await oleFile.async("uint8array"));
      }
    }
    if (!text && imgRid && relMap.has(imgRid)) {
      const imgFile = zip.file(relMap.get(imgRid));
      if (imgFile) {
        text = decodeWmfEquation(await imgFile.async("uint8array"));
      }
    }
    const result = text || "［待核對：公式］";
    oleCache.set(key, result);
    return result;
  }

  const oleTokenRe = /\[\[OLE:([^|\]\s]*)\|([^\]\s]*)\]\]/g;
  async function replaceOleTokensInText(str) {
    const matches = [...String(str || "").matchAll(oleTokenRe)];
    if (!matches.length) return str;
    let out = String(str);
    for (const m of matches) {
      const resolved = await resolveOleToken(m[1], m[2]);
      out = out.replace(m[0], resolved);
    }
    return out;
  }
  for (let i = 0; i < lines.length; i++) {
    if (lines[i].includes("[[OLE:")) lines[i] = await replaceOleTokensInText(lines[i]);
  }
  for (const tbl of tables) {
    if (!tbl || !Array.isArray(tbl.rows)) continue;
    for (const row of tbl.rows) {
      for (const cell of row) {
        if (cell.text && cell.text.includes("[[OLE:")) cell.text = await replaceOleTokensInText(cell.text);
      }
    }
  }

  const rawText = lines.join("\n");
  const parsed = parseTextExam(rawText);
  if (!parsed.length) return [];

  const imgTokenRe = /\[\[IMG:([^\]]+)\]\]/g;
  const tblTokenRe = /\[\[TBL:(\d+)\]\]/g;
  const extractTokens = str => {
    const imgIds = [];
    const tblIndices = [];
    const cleaned = String(str || "")
      .replace(imgTokenRe, (_, rId) => { imgIds.push(rId.trim()); return ""; })
      .replace(tblTokenRe, (_, idx) => { tblIndices.push(Number(idx)); return ""; })
      .replace(/[ \t]{2,}/g, " ")
      .replace(/\n{3,}/g, "\n\n")
      .trim();
    return { cleaned, imgIds, tblIndices };
  };

  async function hydrateTableData(tblObj) {
    if (!tblObj || !Array.isArray(tblObj.rows)) return null;
    const rows = [];
    for (const row of tblObj.rows) {
      const cells = [];
      for (const cell of row) {
        const res = extractTokens(cell.text);
        const imgs = [];
        for (const rId of res.imgIds) {
          const dataUrl = await loadDocxImage(rId, 600);
          if (dataUrl) imgs.push(dataUrl);
        }
        cells.push({
          text: res.cleaned,
          colspan: cell.colspan || 1,
          rowspan: cell.rowspan || 1,
          header: Boolean(cell.header),
          imgs
        });
      }
      rows.push(cells);
    }
    return normalizeTableSource({ rows });
  }

  for (const q of parsed) {
    if (q.groupStem) {
      const grpRes = extractTokens(q.groupStem);
      q.groupStem = grpRes.cleaned;
      if (grpRes.imgIds.length) {
        const rId = grpRes.imgIds[0];
        const fig = await loadDocxImage(rId, 1300);
        if (fig) {
          q.groupFigure = fig;
          if (imageSizeMap.has(rId)) q.groupFigureSize = imageSizeMap.get(rId);
        }
      }
      if (grpRes.tblIndices.length) {
        q.groupTableData = await hydrateTableData(tables[grpRes.tblIndices[0]]);
      }
    }

    const stemRes = extractTokens(q.stem);
    q.stem = stemRes.cleaned;
    if (stemRes.imgIds.length) {
      for (const rId of stemRes.imgIds) {
        const fig = await loadDocxImage(rId, 1300);
        if (fig && !q.figure) {
          q.figure = fig;
          q.figureRequired = true;
          if (imageSizeMap.has(rId)) q.figureSize = imageSizeMap.get(rId);
        }
        if (unsupportedVectorIds.has(rId)) {
          q.hasUnsupportedVector = true;
          q.figureRequired = true;
        }
      }
    }
    if (stemRes.tblIndices.length) {
      q.tableData = await hydrateTableData(tables[stemRes.tblIndices[0]]);
      q.figureRequired = false;
    }

    q.optionFigures = [];
    q.optionFigureSizes = [];
    for (let i = 0; i < q.options.length; i++) {
      const optRes = extractTokens(q.options[i]);
      q.options[i] = optRes.cleaned;
      let optFig = "";
      let optSize = null;
      if (optRes.imgIds.length) {
        const rId = optRes.imgIds[0];
        optFig = await loadDocxImage(rId, 700);
        if (optFig && imageSizeMap.has(rId)) optSize = imageSizeMap.get(rId);
      }
      q.optionFigures.push(optFig);
      q.optionFigureSizes.push(optSize);
    }
    if (q.correct) q.answerSource = "paper";
  }
  return parsed;
}

/* =========================================================================
   2. PDF 文字擷取 + PDF / 圖檔 AI 座標自動裁切附圖（題幹圖 & 選項圖）
   ========================================================================= */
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
      const strItems = items.filter(it => typeof it.str === "string");
      let text = "", y = null, right = null;
      const fracTokRe = /^[0-9a-zA-Z.+\-]{1,4}$/;
      for (let i = 0; i < strItems.length; i++) {
        const item = strItems[i];
        const nextY = item.transform[5];
        const x = item.transform[4];
        const trimmed = item.str.trim();
        // 偵測 PDF 直式上下分數（如 1 / 3）並直接合併為行內 1/3
        if (trimmed && fracTokRe.test(trimmed)) {
          let j = i + 1;
          while (j < strItems.length && !strItems[j].str.trim()) j++;
          if (j < strItems.length) {
            const nxt = strItems[j];
            const nxtStr = nxt.str.trim();
            const dy = nextY - nxt.transform[5];
            const cx1 = x + (item.width || 0) / 2;
            const cx2 = nxt.transform[4] + (nxt.width || 0) / 2;
            const dxLeft = Math.abs(x - nxt.transform[4]);
            const dxCenter = Math.abs(cx1 - cx2);
            if (fracTokRe.test(nxtStr) && dy > 3 && dy <= 28 && (dxCenter <= 22 || dxLeft <= 22)) {
              const fracMidY = (nextY + nxt.transform[5]) / 2;
              if (y !== null && Math.abs(fracMidY - y) > 10 && !text.endsWith("\n")) text += "\n";
              else if (right !== null && !/\s$/.test(text) && x > right + 2) text += " ";
              text += `${trimmed}/${nxtStr}`;
              right = Math.max(x + (item.width || 0), nxt.transform[4] + (nxt.width || 0));
              if (y === null || Math.abs(fracMidY - y) > 10) y = fracMidY;
              i = j;
              continue;
            }
          }
        }
        if (y !== null && Math.abs(nextY - y) > 3 && !text.endsWith("\n")) text += "\n";
        else if (right !== null && !/\s$/.test(text) && x > right + 2) text += " ";
        text += item.str + (item.hasEOL ? "\n" : "");
        y = nextY;
        right = item.hasEOL ? null : x + item.width;
      }
      if (!text.trim()) return { questions: [], numPages: pdf.numPages, pageTexts: [] };
      // 僅清除每頁首行／末行孤立頁碼，避免誤刪頁面中央的分數數字
      const pLines = text.split("\n");
      const pageNumLineRe = /^\s*[-—–]?\s*\d{1,2}\s*[-—–]?\s*$/;
      while (pLines.length && (!pLines[0].trim() || pageNumLineRe.test(pLines[0]))) pLines.shift();
      while (pLines.length && (!pLines[pLines.length - 1].trim() || pageNumLineRe.test(pLines[pLines.length - 1]))) pLines.pop();
      pages.push(pLines.join("\n"));
    }
    const questions = parseTextExam(pages.join("\n"));
    questions.forEach(q => { if (q.correct) q.answerSource = "paper"; });
    return { questions, numPages: pdf.numPages, pageTexts: pages };
  } finally {
    await task.destroy();
  }
}

async function renderPdfPagesAsJpegs(file, pageNumbers = null) {
  const pdfjs = await import(pdfLibrary + "pdf.min.mjs");
  pdfjs.GlobalWorkerOptions.workerSrc = pdfLibrary + "pdf.worker.min.mjs";
  const task = pdfjs.getDocument({ data: await file.arrayBuffer(), isEvalSupported: false });
  try {
    const pdf = await task.promise;
    const targets = pageNumbers && pageNumbers.length
      ? pageNumbers.filter(p => p >= 1 && p <= pdf.numPages)
      : Array.from({ length: pdf.numPages }, (_, i) => i + 1);
    const rendered = [];
    for (const pNum of targets) {
      const page = await pdf.getPage(pNum);
      const viewport = page.getViewport({ scale: 1.8 });
      const canvas = document.createElement("canvas");
      canvas.width = Math.round(viewport.width);
      canvas.height = Math.round(viewport.height);
      const ctx = canvas.getContext("2d");
      ctx.fillStyle = "white";
      ctx.fillRect(0, 0, canvas.width, canvas.height);
      await page.render({ canvasContext: ctx, viewport }).promise;
      const dataUrl = canvas.toDataURL("image/jpeg", 0.84);
      rendered.push({ pageNum: pNum, canvas, base64: dataUrl.split(",")[1] });
    }
    return rendered;
  } finally {
    await task.destroy();
  }
}

function cropCanvasByNormBox(sourceCanvas, box, maxDim = 1100) {
  if (!sourceCanvas || !Array.isArray(box) || box.length !== 4) return "";
  const [ymin, xmin, ymax, xmax] = box;
  if (ymax <= ymin + 5 || xmax <= xmin + 5) return "";
  const pad = 12; // 1.2% 安全留白
  const sx = Math.max(0, Math.floor(((xmin - pad) / 1000) * sourceCanvas.width));
  const sy = Math.max(0, Math.floor(((ymin - pad) / 1000) * sourceCanvas.height));
  const ex = Math.min(sourceCanvas.width, Math.ceil(((xmax + pad) / 1000) * sourceCanvas.width));
  const ey = Math.min(sourceCanvas.height, Math.ceil(((ymax + pad) / 1000) * sourceCanvas.height));
  const sw = ex - sx;
  const sh = ey - sy;
  if (sw < 16 || sh < 16) return "";

  const scale = Math.min(1, maxDim / Math.max(sw, sh));
  const out = document.createElement("canvas");
  out.width = Math.max(1, Math.round(sw * scale));
  out.height = Math.max(1, Math.round(sh * scale));
  const ctx = out.getContext("2d");
  ctx.fillStyle = "white";
  ctx.fillRect(0, 0, out.width, out.height);
  ctx.drawImage(sourceCanvas, sx, sy, sw, sh, 0, 0, out.width, out.height);
  return out.toDataURL("image/jpeg", 0.84);
}

async function autoCropFiguresFromSource(file, fileType, questions) {
  const needsCrop = questions.some(q =>
    (Array.isArray(q.figureBox) && q.figureBox.length === 4) ||
    (Array.isArray(q.optionFigureBoxes) && q.optionFigureBoxes.some(b => Array.isArray(b) && b.length === 4))
  );
  if (!needsCrop) return;

  const pageCanvases = new Map();
  let pdfTask = null;
  let pdfDoc = null;

  async function getPageCanvas(pageNum) {
    const key = Math.max(1, Number(pageNum) || 1);
    if (pageCanvases.has(key)) return pageCanvases.get(key);
    if (fileType === "application/pdf") {
      if (!pdfDoc) {
        const pdfjs = await import(pdfLibrary + "pdf.min.mjs");
        pdfjs.GlobalWorkerOptions.workerSrc = pdfLibrary + "pdf.worker.min.mjs";
        pdfTask = pdfjs.getDocument({ data: await file.arrayBuffer(), isEvalSupported: false });
        pdfDoc = await pdfTask.promise;
      }
      const safePage = Math.min(pdfDoc.numPages, key);
      const page = await pdfDoc.getPage(safePage);
      const viewport = page.getViewport({ scale: 2.0 });
      const canvas = document.createElement("canvas");
      canvas.width = Math.round(viewport.width);
      canvas.height = Math.round(viewport.height);
      const ctx = canvas.getContext("2d");
      ctx.fillStyle = "white";
      ctx.fillRect(0, 0, canvas.width, canvas.height);
      await page.render({ canvasContext: ctx, viewport }).promise;
      pageCanvases.set(key, canvas);
      return canvas;
    } else if (fileType.startsWith("image/")) {
      const url = URL.createObjectURL(file);
      try {
        const img = new Image();
        img.src = url;
        await img.decode();
        const canvas = document.createElement("canvas");
        canvas.width = img.naturalWidth || img.width;
        canvas.height = img.naturalHeight || img.height;
        canvas.getContext("2d").drawImage(img, 0, 0);
        pageCanvases.set(1, canvas);
        return canvas;
      } finally {
        URL.revokeObjectURL(url);
      }
    }
    return null;
  }

  try {
    for (const q of questions) {
      const pageNum = q.figurePage || 1;
      if (q.figureBox && !q.figure) {
        const canvas = await getPageCanvas(pageNum);
        const cropped = cropCanvasByNormBox(canvas, q.figureBox, 1200);
        if (cropped) {
          q.figure = cropped;
          q.figureRequired = true;
        }
      }
      if (Array.isArray(q.optionFigureBoxes) && q.optionFigureBoxes.some(Boolean)) {
        const canvas = await getPageCanvas(pageNum);
        q.optionFigures = q.options.map((_, i) => {
          const existing = (q.optionFigures && q.optionFigures[i]) || "";
          if (existing) return existing;
          const box = q.optionFigureBoxes[i];
          return box ? cropCanvasByNormBox(canvas, box, 700) : "";
        });
      }
    }
  } catch (err) {
    console.warn("自動裁切附圖過程發生例外:", err);
  } finally {
    if (pdfTask) await pdfTask.destroy().catch(() => {});
  }
}

/* =========================================================================
   3. 原卷預覽與匯入流程
   ========================================================================= */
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
  const previewable = sources.filter(s => s.type === "application/pdf" || s.type.startsWith("image/"));
  const select = id("examSourceSelect");
  select.replaceChildren(...previewable.map(({ file }, i) => new Option(file.name, i)));
  const panel = id("examSourcePreview");
  panel.hidden = !previewable.length;
  panel.open = Boolean(previewable.length) && matchMedia("(min-width: 1024px)").matches;
  if (previewable.length) showSource(0, previewable);
}

function showSource(index, list) {
  const previewable = list || sources.filter(s => s.type === "application/pdf" || s.type.startsWith("image/"));
  const source = previewable[index];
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

function syncDraftToScannerSetup(title, questions, autoApplyVersion = false) {
  if (!questions.length || !window.scannerExamBridge) return false;
  if (window.scannerExamBridge.hasRecords && window.scannerExamBridge.hasRecords()) return false;
  const paper = { title, questions };
  if (autoApplyVersion) {
    window.scannerExamBridge.applyVersion(paper, () => localStorage.setItem(versionKey, JSON.stringify(paper)));
    version = paper;
    renderVersion();
    return true;
  }
  // 即使尚未全部填完正解，也先同步題數、配分與已辨識出的答案
  if (window.scannerExamBridge.syncDraftSetup) {
    window.scannerExamBridge.syncDraftSetup(paper);
    return true;
  }
  return false;
}

async function importExam() {
  const files = Array.from(id("examFiles").files);
  if (!files.length || importing) return;
  if (files.some(file => !examFileType(file) || !file.size || file.size > maxFileSize)) {
    status("請選擇每個 12 MB 以內的 Word (.docx)、PDF、JPEG、PNG 或 WebP 檔案。", true);
    return;
  }
  importing = true;
  id("examImportButton").disabled = true;
  try {
    const next = [];
    for (const [index, file] of files.entries()) {
      const fileType = examFileType(file);
      status(`正在解析第 ${index + 1} / ${files.length} 個檔案（${file.name}）…`);
      let questions = [];

      if (fileType === "application/vnd.openxmlformats-officedocument.wordprocessingml.document") {
        questions = await extractDocx(file);
        if (!questions.length) {
          throw new Error(`無法從「${file.name}」自動切分出選擇題，請確認題號格式為「1. … (A)…(B)…」，或另存為 PDF 後勾選「使用 Gemini 影像辨識」。`);
        }
      } else {
        const forceVision = Boolean(id("examForceVision")?.checked);
        let textQuestions = [];
        let pdfNumPages = 1;
        let pdfPageTexts = [];
        if (fileType === "application/pdf") {
          try {
            const pdfRes = await extractPdf(file);
            textQuestions = pdfRes.questions || [];
            pdfNumPages = pdfRes.numPages || 1;
            pdfPageTexts = pdfRes.pageTexts || [];
          } catch (error) {
            console.warn("PDF 文字擷取失敗", error);
          }
        }

        const needsVisionHelp = textQuestions.some(q => !q.correct || q.figureRequired);
        if (fileType === "application/pdf" && !forceVision && textQuestions.length && !needsVisionHelp) {
          // 純文字型 PDF 且無須補圖／補答案，直接秒出
          questions = textQuestions;
        } else if (fileType === "application/pdf" && !forceVision && textQuestions.length && needsVisionHelp) {
          // 混合模式：完整保留全部文字題目（永不漏題！），只針對需要附圖或補答案的頁面逐頁呼叫 Gemini 補齊
          questions = textQuestions;
          const pagesNeedingVision = new Set();
          for (const q of questions) {
            if (!q.correct || q.figureRequired) {
              // 找出該題落在哪一頁（含跨頁時把下一頁也納入）
              const qRe = new RegExp(`(?:^|\\n)\\s*(?:[（(\\[【]\\s*[A-E]?\\s*[）)\\]】]\\s*)?${q.number}\\s*(?:[.、)）]|[:：](?!\\s*\\d))`);
              const pIdx = pdfPageTexts.findIndex(pt => qRe.test(pt));
              if (pIdx >= 0) {
                pagesNeedingVision.add(pIdx + 1);
                if (pIdx + 2 <= pdfNumPages) pagesNeedingVision.add(pIdx + 2);
              }
            }
          }
          const pageList = pagesNeedingVision.size
            ? Array.from(pagesNeedingVision).sort((a, b) => a - b)
            : Array.from({ length: pdfNumPages }, (_, i) => i + 1);
          const renderedPages = await renderPdfPagesAsJpegs(file, pageList);
          const hasDupOrig = Boolean(questions[0]?.duplicateOriginalNumbers?.length);
          const normStemKey = s => String(s || "").replace(/\s+/g, "").slice(0, 14);
          const findTargetQuestion = (aiQ) => {
            const origNum = Number(aiQ.number);
            const candidates = questions.filter(q => (q.originalNumber || q.number) === origNum);
            if (!candidates.length) return null;
            if (candidates.length === 1 && !hasDupOrig) return candidates[0];
            const aiPrefix = normStemKey(aiQ.stem);
            if (!aiPrefix) return null;
            return candidates.find(q => normStemKey(q.stem).includes(aiPrefix.slice(0, 8)) || aiPrefix.includes(normStemKey(q.stem).slice(0, 8))) || null;
          };
          for (let pi = 0; pi < renderedPages.length; pi++) {
            const { pageNum, canvas, base64 } = renderedPages[pi];
            status(`🤖 正在以 AI 補強第 ${pageNum} / ${pdfNumPages} 頁的附圖與答案（已鎖定共 ${questions.length} 題）…`);
            try {
              const result = await window.scannerExamBridge.post("scannerRecognizeExam", {
                mimeType: "image/jpeg", base64
              });
              for (const aiQ of (result.questions || [])) {
                const target = findTargetQuestion(aiQ);
                if (!target) continue;
                if (!target.correct && aiQ.correct) {
                  target.correct = aiQ.correct;
                  target.answerSource = aiQ.answerSource || "ai";
                }
                if (aiQ.figureBox && !target.figure) {
                  const cropped = cropCanvasByNormBox(canvas, aiQ.figureBox, 1200);
                  if (cropped) {
                    target.figure = cropped;
                    target.figureRequired = true;
                  }
                }
                if (Array.isArray(aiQ.optionFigureBoxes) && aiQ.optionFigureBoxes.some(Boolean)) {
                  target.optionFigures = target.options.map((_, oi) => {
                    const existing = (target.optionFigures && target.optionFigures[oi]) || "";
                    if (existing) return existing;
                    const box = aiQ.optionFigureBoxes[oi];
                    return box ? cropCanvasByNormBox(canvas, box, 700) : "";
                  });
                }
              }
            } catch (pageErr) {
              console.warn(`第 ${pageNum} 頁 AI 補圖略過:`, pageErr);
            }
          }
        } else if (fileType === "application/pdf") {
          const renderedPages = await renderPdfPagesAsJpegs(file);
          const collected = [];
          const dupOrigSet = new Set();
          const normStemKey = s => String(s || "").replace(/\s+/g, "").slice(0, 14);
          for (let pi = 0; pi < renderedPages.length; pi++) {
            const { pageNum, canvas, base64 } = renderedPages[pi];
            status(`🤖 Gemini 正在逐頁辨識第 ${pageNum} / ${renderedPages.length} 頁的題目、答案與附圖…`);
            const result = await window.scannerExamBridge.post("scannerRecognizeExam", {
              mimeType: "image/jpeg", base64
            });
            for (const aiQ of (result.questions || [])) {
              if (aiQ.figureBox && !aiQ.figure) {
                const cropped = cropCanvasByNormBox(canvas, aiQ.figureBox, 1200);
                if (cropped) { aiQ.figure = cropped; aiQ.figureRequired = true; }
              }
              if (Array.isArray(aiQ.optionFigureBoxes) && aiQ.optionFigureBoxes.some(Boolean)) {
                aiQ.optionFigures = (aiQ.options || []).map((_, oi) => {
                  const box = aiQ.optionFigureBoxes[oi];
                  return box ? cropCanvasByNormBox(canvas, box, 700) : "";
                });
              }
              const origNum = Number(aiQ.number) || 0;
              aiQ.originalNumber = origNum;
              aiQ._pageNum = pageNum;
              const prevSame = collected.find(p => p.originalNumber === origNum && origNum > 0);
              if (prevSame) {
                const sameStem = normStemKey(prevSame.stem) && normStemKey(prevSame.stem) === normStemKey(aiQ.stem);
                const adjacentIncomplete = Math.abs((prevSame._pageNum || 0) - pageNum) <= 1 &&
                  ((prevSame.options?.length || 0) < 2 || (aiQ.options?.length || 0) < 2);
                if (sameStem || adjacentIncomplete) {
                  if ((aiQ.options?.length || 0) > (prevSame.options?.length || 0)) {
                    Object.assign(prevSame, aiQ, { figure: prevSame.figure || aiQ.figure });
                  }
                } else {
                  dupOrigSet.add(origNum);
                  collected.push(aiQ);
                }
              } else {
                collected.push(aiQ);
              }
            }
          }
          collected.forEach((q, idx) => { q.number = idx + 1; });
          if (collected.length && dupOrigSet.size > 0) {
            collected[0].duplicateOriginalNumbers = [...dupOrigSet].sort((a, b) => a - b);
            collected[0].parseIntegrity = { ok: false, missingOriginalNumbers: [], duplicateOriginalNumbers: collected[0].duplicateOriginalNumbers };
          }
          questions = collected;
        } else {
          // 單張圖片（JPG/PNG/WebP）
          status(`🤖 Gemini 正在一併辨識第 ${index + 1} / ${files.length} 個檔案的題目、答案與附圖…`);
          const result = await window.scannerExamBridge.post("scannerRecognizeExam", {
            mimeType: fileType, base64: await fileData(file)
          });
          questions = result.questions || [];
          if (questions.length) {
            status(`✂️ 正在自動裁切第 ${index + 1} / ${files.length} 個檔案的題幹與選項附圖…`);
            await autoCropFiguresFromSource(file, fileType, questions);
          }
        }
      }
      next.push(...questions);
    }

    if (!next.length || next.length > 40) throw new Error("請匯入含 1–40 道選擇題的試卷。");
    draft = next.map((question, idx) => ({
      ...question,
      number: question.number || idx + 1,
      optionFigures: Array.isArray(question.optionFigures)
        ? question.options.map((_, i) => question.optionFigures[i] || "")
        : question.options.map(() => ""),
      optionFigureSizes: Array.isArray(question.optionFigureSizes)
        ? question.options.map((_, i) => question.optionFigureSizes[i] || null)
        : question.options.map(() => null),
      locked: Boolean(question.locked) || ORDER_DEPENDENT.test((question.options || []).join(" "))
    }));

    if (!id("examPaperTitle").value.trim()) {
      id("examPaperTitle").value =
        id("examNameInput").value.trim() || files[0].name.replace(/\.[^.]+$/, "").slice(0, 200);
    }
    const title = id("examPaperTitle").value.trim();

    setSources(files);
    invalidatePreview();
    renderEditor();

    const answeredCount = draft.filter(q => Boolean(q.correct)).length;
    const aiCount = draft.filter(q => q.answerSource === "ai").length;
    const figCount = draft.filter(q => Boolean(q.figure) || Boolean(q.tableData || q.tableHtml) || Boolean(q.groupFigure) || (q.optionFigures || []).some(Boolean)).length;
    const vectorWarnQs = draft.filter(q => q.hasUnsupportedVector && !q.figure).map(q => q.number);
    const missingNums = (draft[0] && Array.isArray(draft[0].missingOriginalNumbers)) ? draft[0].missingOriginalNumbers : [];
    const dupNums = (draft[0] && Array.isArray(draft[0].duplicateOriginalNumbers)) ? draft[0].duplicateOriginalNumbers : [];
    const hasIntegrityIssue = missingNums.length > 0 || dupNums.length > 0;
    const allAnswered = answeredCount === draft.length;

    // 嚴格完整性護欄：只有在無漏題、無重複題號歧義、且每題答案都齊全時，才自動同步覆蓋讀卡設定！
    let synced = false;
    if (!hasIntegrityIssue && allAnswered) {
      synced = syncDraftToScannerSetup(title, draft, true);
      buildDirectPreview(false);
    }
    updateDraftAnswerSummary();

    const parts = [`${hasIntegrityIssue ? "⚠️" : "✅"} 已解析 ${draft.length} 題`];
    if (missingNums.length) parts.push(`⚠️ 原卷第 ${missingNums.join("、")} 題未切出，已保留原讀卡設定未覆蓋`);
    if (dupNums.length) parts.push(`⚠️ 偵測到重複原題號（第 ${dupNums.join("、")} 題），請核對各題答案後再手動套用`);
    parts.push(`已載入 ${answeredCount}/${draft.length} 題答案` + (aiCount ? `（含 ${aiCount} 題 AI 建議答案，請核對）` : ""));
    if (figCount) parts.push(`已自動擷取 ${figCount} 題附圖／表格`);
    if (vectorWarnQs.length) parts.push(`⚠️ 第 ${vectorWarnQs.join("、")} 題含 Word 舊式向量圖(.wmf/.emf)`);
    if (synced) parts.push("已自動載入題數、配分與每題答案至讀卡設定");
    else if (!allAnswered && !hasIntegrityIssue) parts.push("尚有題目未設定正解，原讀卡設定保持不動");
    status(parts.join("｜"), hasIntegrityIssue, !hasIntegrityIssue && synced);
  } catch (error) {
    status(error.message || "試卷匯入失敗。", true);
  } finally {
    importing = false;
    id("examImportButton").disabled = false;
  }
}

/* =========================================================================
   4. 試卷題目編輯器（支援題幹附圖＋各選項附圖）
   ========================================================================= */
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

function renderEditor() {
  id("examEditor").hidden = !draft.length;
  const list = id("examQuestionEditor");
  list.replaceChildren();
  draft.forEach((question, index) => {
    if (!Array.isArray(question.optionFigures)) question.optionFigures = [];
    const card = element("fieldset", "space-y-2 rounded-xl border border-slate-200 p-3 bg-white");
    const badgeText = question.answerSource === "ai"
      ? "（🤖 AI 建議答案，請核對）"
      : (question.answerSource === "paper" ? "（📄 已從原卷辨識答案）" : "");
    card.append(element("legend", "px-1 text-sm font-bold text-slate-800", `第 ${index + 1} 筆題目 ${badgeText}`));
    card.append(editField("原卷題號", question.number || "", value => { question.number = Number(value); }));
    card.append(editField("完整題幹與題組文字", question.stem, value => { question.stem = value; }, 3));

    const optsGrid = element("div", "grid grid-cols-1 sm:grid-cols-2 gap-1.5");
    for (let i = 0; i < 5; i++) {
      // 第 5 個選項 (E) 僅在已有文字或圖片時才顯示，省去大量空白
      if (i === 4 && !question.options[4] && !question.optionFigures[4]) continue;
      const optBox = element("div", "rounded-lg border border-slate-100 bg-slate-50/70 p-1.5 space-y-1");
      optBox.append(editField(`${LETTERS[i]} 選項`, question.options[i] || "", value => { question.options[i] = value; }, 1));
      const optFigRow = element("div", "flex flex-wrap items-center gap-1.5 text-[11px] text-slate-600");
      const optFigLabel = element("label", "inline-flex items-center gap-1 cursor-pointer text-indigo-700 font-semibold", `🖼️ ${LETTERS[i]}圖`);
      const optFigInput = document.createElement("input");
      optFigInput.type = "file";
      optFigInput.accept = "image/jpeg,image/png,image/webp";
      optFigInput.className = "text-[11px] max-w-[130px]";
      optFigInput.onchange = async () => {
        if (!optFigInput.files[0]) return;
        try {
          question.optionFigures[i] = await compressBlobToDataUrl(optFigInput.files[0], 700);
          invalidatePreview();
          renderEditor();
        } catch (error) { status(error.message, true); }
      };
      optFigLabel.append(optFigInput);
      optFigRow.append(optFigLabel);

      if (question.optionFigures[i]) {
        const img = element("img", "max-h-20 rounded border bg-white");
        img.src = question.optionFigures[i];
        img.alt = `${LETTERS[i]} 選項圖`;
        const delBtn = element("button", "text-[11px] text-rose-700 underline", "移除");
        delBtn.type = "button";
        delBtn.onclick = () => { question.optionFigures[i] = ""; invalidatePreview(); renderEditor(); };
        optFigRow.append(img, delBtn);
      }
      optBox.append(optFigRow);
      optsGrid.append(optBox);
    }
    card.append(optsGrid);

    const key = element("label", "block text-sm font-semibold text-slate-700", "原始正解");
    const select = element("select", "ml-2 rounded-lg border border-slate-300 p-1");
    select.append(new Option("待選", ""), ...[...LETTERS].map(letter => new Option(letter, letter)));
    select.value = question.correct || "";
    select.onchange = () => {
      question.correct = select.value;
      invalidatePreview();
      updateDraftAnswerSummary();
      const title = id("examPaperTitle").value.trim() || id("examNameInput")?.value.trim() || "未命名試卷";
      syncDraftToScannerSetup(title, draft, draft.every(q => Boolean(q.correct)));
    };
    key.append(select);
    card.append(
      key,
      checkField("鎖定原選項順序", question.locked, value => { question.locked = value; }),
      checkField("本題有題幹圖表", question.figureRequired, value => { question.figureRequired = value; })
    );

    const imageLabel = element("label", "block text-sm text-slate-700", "🖼️ 題幹附圖（已自動擷取或可手動更換）");
    const figure = document.createElement("input");
    figure.type = "file";
    figure.accept = "image/jpeg,image/png,image/webp";
    figure.className = "ml-2 max-w-full text-xs";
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
    if (question.hasUnsupportedVector && !question.figure) {
      card.append(element("div", "rounded-lg bg-amber-50 border border-amber-300 px-2.5 py-1.5 text-xs font-bold text-amber-800",
        "⚠️ 本題原檔含 Word 舊式向量圖（.wmf/.emf），瀏覽器無法直接解碼，請於下方補傳截圖，或另存為 PDF 上傳以 AI 自動裁切。"));
    }
    const safeTblEl = renderSafeTableElement(question.tableData || question.tableHtml);
    if (safeTblEl) {
      const tblWrap = element("div", "exam-paper-table-wrap rounded border border-slate-200 bg-slate-50 p-2");
      tblWrap.append(safeTblEl);
      const removeTbl = element("button", "text-xs text-rose-700 underline mt-1", "移除此表格");
      removeTbl.type = "button";
      removeTbl.onclick = () => { delete question.tableData; delete question.tableHtml; invalidatePreview(); renderEditor(); };
      card.append(tblWrap, removeTbl);
    }
    if (question.figure) {
      const image = element("img", "max-h-40 max-w-full rounded border bg-white");
      image.src = question.figure;
      image.alt = "題幹附圖";
      const removeFigure = element("button", "text-xs text-rose-700 underline", "移除題幹附圖");
      removeFigure.type = "button";
      removeFigure.onclick = () => { delete question.figure; invalidatePreview(); renderEditor(); };
      card.append(image, removeFigure);
    }
    const remove = element("button", "text-xs text-rose-700 underline", "移除本題");
    remove.type = "button";
    remove.onclick = () => { draft.splice(index, 1); invalidatePreview(); renderEditor(); updateExplanationCountBadge(); };
    card.append(editField("💡 詳解（選填，將顯示於學生自主檢討頁；選項洗牌時會自動更新代號）", question.explanation || "", value => {
      question.explanation = value;
      updateExplanationCountBadge();
    }, 2));
    card.append(remove);
    list.append(card);
  });
  updateExplanationCountBadge();
}

function expStatus(message, tone = "info") {
  const el = id("examExplanationStatus");
  if (!el) return;
  el.textContent = message;
  const cls = {
    ok: "text-xs font-bold text-emerald-700",
    warn: "text-xs font-bold text-amber-700",
    err: "text-xs font-bold text-rose-700",
    info: "text-xs font-semibold text-slate-700"
  };
  el.className = cls[tone] || cls.info;
}

function updateExplanationCountBadge() {
  const badge = id("examExplanationCountBadge");
  if (!badge) return;
  const total = draft.length;
  const filled = draft.filter(q => String(q.explanation || "").trim().length > 0).length;
  badge.textContent = `${filled} / ${total} 題已有詳解`;
}

function applyExplanationsMapToDraft(expMap, sourceLabel, modelUsed = "") {
  let matched = 0;
  for (const q of draft) {
    const keyNum = Number(q.originalNumber || q.number);
    const val = expMap.get(keyNum) ?? expMap.get(Number(q.number));
    if (val && String(val).trim()) {
      q.explanation = String(val).trim().slice(0, 6000);
      matched++;
    }
  }
  renderEditor();
  invalidatePreview();
  const title = id("examPaperTitle")?.value.trim() || id("examNameInput")?.value.trim() || "";
  if (matched > 0 && title && draft.every(q => Boolean(q.correct))) {
    syncDraftToScannerSetup(title, draft, true);
  }
  const modelNote = modelUsed ? `（使用模型：${modelUsed}）` : "";
  expStatus(
    matched > 0
      ? `✅ 已從「${sourceLabel}」套用 ${matched} 題詳解${modelNote}！已自動更新至編輯區與讀卡版本。`
      : `⚠️ 未能對應到任何題號的詳解，請確認詳解檔題號格式為「1. … / 第1題 …」。`,
    matched > 0 ? "ok" : "warn"
  );
}

async function importExplanationFile(event) {
  const file = event?.target?.files?.[0];
  if (!file) return;
  event.target.value = "";
  if (!draft.length) {
    expStatus("⚠️ 請先匯入原卷題目，再上傳詳解頁。", "warn");
    return;
  }
  const fileType = examFileType(file);
  if (!fileType || file.size > maxFileSize) {
    expStatus("請選擇 12 MB 以內的 Word (.docx)、PDF、JPEG、PNG 或 WebP 詳解檔。", "err");
    return;
  }

  try {
    expStatus(`正在解析詳解檔「${file.name}」…`, "info");
    if (fileType === "application/vnd.openxmlformats-officedocument.wordprocessingml.document") {
      const mod = await import(jszipUrl);
      const JSZip = mod.default || mod;
      const zip = await JSZip.loadAsync(await file.arrayBuffer());
      const docFile = zip.file("word/document.xml");
      if (!docFile) throw new Error("無法讀取 .docx 內容。");
      const parser = new DOMParser();
      const xml = parser.parseFromString(await docFile.async("text"), "application/xml");
      const paras = Array.from(xml.getElementsByTagNameNS("*", "p")).map(p => {
        let t = "";
        const walk = n => {
          if (!n || n.nodeType !== 1) return;
          if (n.localName === "t") { t += n.textContent || ""; return; }
          if (n.localName === "tab") { t += " "; return; }
          if (n.localName === "br") { t += "\n"; return; }
          for (const c of n.childNodes) walk(c);
        };
        walk(p);
        return t.trim();
      }).filter(Boolean).join("\n");
      const map = parseExplanationText(paras);
      applyExplanationsMapToDraft(map, file.name);
      return;
    }

    if (fileType === "application/pdf") {
      let pdfMap = new Map();
      try {
        const pdfRes = await extractPdf(file);
        const joined = (pdfRes.pageTexts || []).join("\n");
        pdfMap = parseExplanationText(joined);
      } catch (e) { console.warn("PDF 詳解文字擷取略過:", e); }
      if (pdfMap.size >= Math.max(1, Math.floor(draft.length * 0.4))) {
        applyExplanationsMapToDraft(pdfMap, file.name);
        return;
      }
    }

    // 掃描型 PDF 或圖片詳解：呼叫 GAS Gemini 辨識
    if (!window.scannerExamBridge?.post) {
      throw new Error("圖片／掃描 PDF 詳解辨識需先連線至您的 Google 成績系統（GAS）。");
    }
    expStatus(`🤖 正在呼叫 Gemini 辨識詳解檔「${file.name}」…`, "info");
    const res = await window.scannerExamBridge.post("scannerRecognizeExplanations", {
      mimeType: fileType,
      base64: await fileData(file)
    });
    const map = new Map();
    (res.explanations || []).forEach(it => {
      if (it && it.number >= 1 && it.explanation) map.set(Number(it.number), String(it.explanation));
    });
    applyExplanationsMapToDraft(map, file.name, res.modelUsed || "");
  } catch (err) {
    expStatus("❌ 匯入詳解失敗：" + (err.message || err), "err");
  }
}

async function generateExplanationsWithAi(overwriteAll = false) {
  if (!draft.length) {
    expStatus("⚠️ 請先匯入原卷題目。", "warn");
    return;
  }
  if (!window.scannerExamBridge?.post) {
    expStatus("⚠️ AI 批次產生詳解需先連線至您的 Google 成績系統（使用您的 Gemini API Key，學生查看 0 費用）。", "warn");
    return;
  }
  const targets = draft.filter(q => q.correct && (overwriteAll || !String(q.explanation || "").trim()));
  if (!targets.length) {
    expStatus("✅ 目前所有已設正解的題目都已有詳解（如需重生請按「全部重生成」）。", "ok");
    return;
  }
  if (overwriteAll && !confirm(`確定要重新以 AI 產生全部 ${targets.length} 題的詳解並覆蓋現有內容嗎？`)) return;

  const btn1 = id("examGenerateExplanationsBtn");
  const btn2 = id("examRegenAllExplanationsBtn");
  if (btn1) btn1.disabled = true;
  if (btn2) btn2.disabled = true;

  const examTitle = id("examPaperTitle")?.value.trim() || id("examNameInput")?.value.trim() || "測驗";
  const batchSize = 6;
  let updatedTotal = 0;
  const modelsUsed = new Set();

  try {
    for (let i = 0; i < targets.length; i += batchSize) {
      const batch = targets.slice(i, i + batchSize);
      expStatus(`🤖 AI 正在產生詳解第 ${i + 1}–${Math.min(i + batchSize, targets.length)} / ${targets.length} 題…`, "info");
      const payload = {
        examTitle,
        questions: batch.map(q => ({
          number: q.number,
          stem: q.stem,
          options: q.options,
          correct: q.correct,
          groupStem: q.groupStem || "",
          figure: q.figure || "",
          tableText: q.tableData ? JSON.stringify(q.tableData).slice(0, 600) : ""
        }))
      };
      const res = await window.scannerExamBridge.post("scannerGenerateExplanations", payload);
      if (res.modelUsed) modelsUsed.add(res.modelUsed);
      const map = new Map();
      (res.explanations || []).forEach(it => map.set(Number(it.number), String(it.explanation || "")));
      for (const q of batch) {
        const txt = map.get(Number(q.number));
        if (txt) {
          q.explanation = txt.slice(0, 6000);
          updatedTotal++;
        }
      }
    }
    renderEditor();
    invalidatePreview();
    if (draft.every(q => Boolean(q.correct))) {
      syncDraftToScannerSetup(examTitle, draft, true);
    }
    const modelStr = modelsUsed.size ? `（使用模型：${[...modelsUsed].join(" / ")}）` : "";
    expStatus(`✅ 已完成 AI 批次詳解生成，共更新 ${updatedTotal} / ${targets.length} 題${modelStr}！請檢視後安心發布。`, "ok");
  } catch (err) {
    expStatus("❌ AI 產生詳解中斷：" + (err.message || err), "err");
  } finally {
    if (btn1) btn1.disabled = false;
    if (btn2) btn2.disabled = false;
  }
}

/* =========================================================================
   5. 產生新版考卷 + 自動套用到讀卡設定 + 列印 PDF / 下載 Word (.doc)
   ========================================================================= */
function showActionFeedback(message, isError = false) {
  const el = id("examActionFeedback");
  if (!el) return;
  if (!message) { el.hidden = true; return; }
  el.hidden = false;
  el.textContent = message;
  el.className = isError
    ? "rounded-xl border border-rose-300 bg-rose-50 px-3.5 py-2.5 text-sm font-bold text-rose-800"
    : "rounded-xl border border-emerald-300 bg-emerald-50 px-3.5 py-2.5 text-sm font-bold text-emerald-800";
}

function buildAnswerStatsSummary(questions) {
  const counts = { A: 0, B: 0, C: 0, D: 0, E: 0 };
  let total = 0;
  let maxOpts = 4;
  for (const q of questions) {
    if (Array.isArray(q.options) && q.options.length > maxOpts) maxOpts = Math.min(5, q.options.length);
    if (q.correct && counts[q.correct] !== undefined) {
      counts[q.correct]++;
      total++;
    }
  }
  const letters = ["A", "B", "C", "D", ...(counts.E > 0 || maxOpts >= 5 ? ["E"] : [])];
  if (!total) return { text: "尚未設定任何答案", balancedHint: "" };
  const parts = letters.map(l => {
    const pct = Math.round((counts[l] * 1000) / total) / 10;
    return `${l}: ${counts[l]} 題 (${pct}%)`;
  });
  const vals = letters.slice(0, 4).map(l => counts[l]);
  const spread = Math.max(...vals) - Math.min(...vals);
  const balancedHint = spread >= 3
    ? `💡 各選項差距 ${spread} 題（略偏集中），建議可按「🎲 隨機平均調換」`
    : `✅ 各選項分佈相當均勻（最大差距僅 ${spread} 題），可直接不調換使用`;
  return { text: parts.join("　｜　"), balancedHint };
}

function updateDraftAnswerSummary() {
  const box = id("examDraftAnswerSummary");
  if (!box) return;
  if (!draft.length) {
    box.hidden = true;
    return;
  }
  const answered = draft.filter(q => Boolean(q.correct)).length;
  const listText = draft.map((q, i) => `${q.number || i + 1}.${q.correct || "？"}`).join("　");
  const stats = buildAnswerStatsSummary(draft);
  box.hidden = false;
  box.innerHTML =
    `<div class="text-xs font-extrabold text-slate-700 mb-1">📋 目前試卷答案一覽（共 ${draft.length} 題，已載入 ${answered}/${draft.length} 題答案至讀卡設定）：</div>` +
    `<div class="font-mono text-sm font-bold text-indigo-700 leading-relaxed mb-2">${escapeXmlHtml(listText)}</div>` +
    `<div class="rounded-lg bg-white/90 border border-indigo-200 px-2.5 py-1.5 text-xs">` +
      `<div class="font-extrabold text-slate-800">📊 目前正解選項統計：${escapeXmlHtml(stats.text)}</div>` +
      (stats.balancedHint ? `<div class="mt-0.5 font-semibold text-indigo-700">${escapeXmlHtml(stats.balancedHint)}</div>` : "") +
    `</div>`;
}

function normalizeDraftQuestions() {
  return draft.map(question => {
    const rawOpts = Array.from({ length: 5 }, (_, i) => (question.options[i] || "").trim());
    const rawFigs = Array.from({ length: 5 }, (_, i) => (question.optionFigures && question.optionFigures[i]) || "");
    const rawFigSizes = Array.from({ length: 5 }, (_, i) => (question.optionFigureSizes && question.optionFigureSizes[i]) || null);
    let lastIdx = 4;
    while (lastIdx >= 0 && !rawOpts[lastIdx] && !rawFigs[lastIdx]) lastIdx--;
    const len = lastIdx + 1;
    return {
      ...question,
      stem: question.stem.trim(),
      options: rawOpts.slice(0, len),
      optionFigures: rawFigs.slice(0, len),
      optionFigureSizes: rawFigSizes.slice(0, len)
    };
  });
}

function buildDirectPreview(announce = true) {
  try {
    const title = id("examPaperTitle").value.trim() || id("examNameInput")?.value.trim() || "未命名試卷";
    if (!id("examPaperTitle").value.trim()) id("examPaperTitle").value = title;
    const questions = normalizeDraftQuestions();
    if (!questions.length) throw new Error("尚未匯入題目。");
    if (questions.some(q => !q.correct)) {
      throw new Error("尚有題目未設定正解，請先補選每題答案後再確認。");
    }
    preview = { title, questions };
    id("examPreview").hidden = false;
    id("examNewKey").textContent = preview.questions.map((q, i) => `${i + 1}.${q.correct}`).join("　");
    const statsEl = id("examNewKeyStats");
    if (statsEl) {
      const st = buildAnswerStatsSummary(preview.questions);
      statsEl.hidden = false;
      statsEl.textContent = `📊 試卷正解分佈：${st.text}`;
    }
    id("examPreviewQuestions").replaceChildren(...paperQuestions(preview.questions, true));
    const synced = syncDraftToScannerSetup(title, preview.questions, true);
    const msg = synced
      ? `✅ 已套用原順序試卷（共 ${preview.questions.length} 題）！題數、配分與每題答案均已自動載入讀卡設定，下方可直接下載學生卷／教師卷。`
      : `✅ 已產生原順序試卷預覽（共 ${preview.questions.length} 題）。`;
    const banner = id("examSuccessBanner");
    if (banner) {
      banner.hidden = false;
      banner.textContent = msg;
    }
    if (announce) {
      showActionFeedback(msg, false);
      status(msg, false, true);
      id("examPreview").scrollIntoView({ behavior: "smooth", block: "start" });
    }
  } catch (error) {
    if (announce) {
      showActionFeedback("❌ " + error.message, true);
      status(error.message, true);
    }
  }
}

function createPreview(target) {
  try {
    const title = id("examPaperTitle").value.trim() || id("examNameInput")?.value.trim() || "未命名試卷";
    if (!id("examPaperTitle").value.trim()) id("examPaperTitle").value = title;
    if (title.length > 200) throw new Error("請填寫 200 字以內的試卷名稱。");
    const questions = normalizeDraftQuestions();
    const totalImgBytes = questions.reduce(
      (sum, q) => sum + (q.figure?.length || 0) + (q.groupFigure?.length || 0) + (q.optionFigures || []).reduce((s, f) => s + (f?.length || 0), 0),
      0
    );
    if (totalImgBytes > 10_000_000) {
      throw new Error("試卷附圖合計超過 10 MB，請縮小或移除部分圖片後再試。");
    }

    preview = { title, questions: arrangeExam(questions, target) };
    id("examPreview").hidden = false;
    id("examNewKey").textContent = preview.questions.map((q, i) => `${i + 1}.${q.correct}`).join("　");
    const statsEl = id("examNewKeyStats");
    if (statsEl) {
      const st = buildAnswerStatsSummary(preview.questions);
      statsEl.hidden = false;
      statsEl.textContent = `📊 調換後新版正解分佈：${st.text}`;
    }
    id("examPreviewQuestions").replaceChildren(...paperQuestions(preview.questions, true));

    // 自動套用新版題數、配分與每題正解到讀卡設定！
    let autoMsg = "";
    try {
      const synced = syncDraftToScannerSetup(title, preview.questions, true);
      autoMsg = synced
        ? `✅ 試卷調換成功！已自動載入 ${preview.questions.length} 題與每題新版正解至讀卡設定，下方可分別下載／列印「學生卷（不含答案＋橫式精簡答案卡）」與「教師卷（含答案）」！`
        : "✅ 新版試卷已產生！（目前已有已掃描的讀卡紀錄，請先完成該批讀卡後再按「重新同步至讀卡設定」）";
    } catch (syncErr) {
      autoMsg = `✅ 新版試卷已產生！（自動套用提醒：${syncErr.message}）`;
    }
    const banner = id("examSuccessBanner");
    if (banner) {
      banner.hidden = false;
      banner.textContent = autoMsg;
    }
    showActionFeedback(autoMsg, false);
    status(autoMsg, false, true);
    id("examPreview").scrollIntoView({ behavior: "smooth", block: "start" });
  } catch (error) {
    invalidatePreview();
    showActionFeedback("❌ 無法調換：" + error.message, true);
    status(error.message, true);
  }
}

function paperQuestions(questions, includeAnswers = false) {
  return questions.map(question => {
    const article = element("article", "exam-paper-question");
    const gTblEl = renderSafeTableElement(question.groupTableData || question.groupTableHtml);
    if (question.groupLabel || question.groupStem || question.groupFigure || gTblEl) {
      const grp = element("div", "exam-paper-group");
      if (question.groupLabel) grp.append(element("div", "exam-paper-group-label", question.groupLabel));
      if (question.groupStem) grp.append(element("div", "exam-paper-group-stem", question.groupStem));
      if (question.groupFigure) {
        const gImg = element("img", "exam-paper-figure");
        gImg.src = question.groupFigure;
        gImg.alt = "題組共用圖";
        if (question.groupFigureSize?.widthMm && question.groupFigureSize?.heightMm) {
          gImg.dataset.prefW = String(question.groupFigureSize.widthMm);
          gImg.dataset.prefH = String(question.groupFigureSize.heightMm);
        }
        grp.append(gImg);
      }
      if (gTblEl) {
        const gTbl = element("div", "exam-paper-table-wrap");
        gTbl.append(gTblEl);
        grp.append(gTbl);
      }
      article.append(grp);
    }

    const heading = element("h2", "");
    heading.append(document.createTextNode(`${question.number}. `));
    if (includeAnswers) {
      heading.append(element("span", "exam-ans-mark", `(${question.correct || " "})`));
    } else {
      heading.append(element("span", "exam-ans-blank", "(　　)"));
    }
    heading.append(document.createTextNode(` ${question.stem}`));
    article.append(heading);

    if (question.figure) {
      const image = element("img", "exam-paper-figure");
      image.src = question.figure;
      image.alt = `第 ${question.number} 題圖表`;
      if (question.figureSize?.widthMm && question.figureSize?.heightMm) {
        image.dataset.prefW = String(question.figureSize.widthMm);
        image.dataset.prefH = String(question.figureSize.heightMm);
      }
      article.append(image);
    }
    const qTblEl = renderSafeTableElement(question.tableData || question.tableHtml);
    if (qTblEl) {
      const tblWrap = element("div", "exam-paper-table-wrap");
      tblWrap.append(qTblEl);
      article.append(tblWrap);
    }

    const options = element("ol", "exam-paper-options");
    options.type = "A";
    question.options.forEach((option, idx) => {
      const li = element("li", "");
      if (option) li.append(element("span", "", option));
      const optFig = question.optionFigures && question.optionFigures[idx];
      if (optFig) {
        const img = element("img", "exam-paper-option-figure");
        img.src = optFig;
        img.alt = `第 ${question.number} 題選項 ${LETTERS[idx]} 圖`;
        const optSz = question.optionFigureSizes && question.optionFigureSizes[idx];
        if (optSz?.widthMm && optSz?.heightMm) {
          img.dataset.prefW = String(optSz.widthMm);
          img.dataset.prefH = String(optSz.heightMm);
        }
        li.append(img);
      }
      options.append(li);
    });
    article.append(options);
    return article;
  });
}

async function printExam(includeAnswers = false) {
  const activePaper = preview || version;
  if (!activePaper) return;
  const twoCol = Boolean(id("examTwoColumnPrint")?.checked);
  const attachCard = !includeAnswers && Boolean(id("examAttachCard")?.checked);
  const sheet = id("examPrintSheet");
  const titleSuffix = includeAnswers ? "（教師解答卷）" : "";
  const bodyWrap = element("div", twoCol ? "exam-columns-2" : "");
  bodyWrap.append(...paperQuestions(activePaper.questions, includeAnswers));

  const nodes = [
    element("h1", "", `${activePaper.title}${titleSuffix}`),
    element("p", "exam-print-meta", "班級：________　座號：______　姓名：____________　分數：________"),
    bodyWrap
  ];
  if (includeAnswers) {
    const keyBox = element("div", "exam-print-key-box");
    keyBox.append(element("strong", "", "【標準答案一覽】 "));
    keyBox.append(document.createTextNode(activePaper.questions.map(q => `${q.number}.${q.correct}`).join("　")));
    nodes.push(keyBox);
  }
  if (attachCard) {
    const card = renderDynamicAnswerCard(activePaper.questions.length, activePaper.title, twoCol ? "vertical" : "horizontal");
    const cardSection = element("div", "exam-attached-card-section");
    cardSection.append(element("div", "exam-cut-line", "✂️ - - - - - 沿此虛線撕下（或直接對準黑框掃描） - - - - -"));
    const cardImg = element("img", "exam-attached-card-img");
    cardImg.src = card.dataUrl;
    cardImg.alt = card.label;
    cardImg.style.width = `${card.widthMm}mm`;
    cardImg.style.height = `${card.heightMm}mm`;
    cardSection.append(cardImg);
    if (twoCol) {
      // 雙欄時放在雙欄容器內，直式 78mm 卡直接完美填入欄位底部（放不下自動換欄／換頁）
      bodyWrap.append(cardSection);
    } else {
      nodes.push(cardSection);
    }
  }
  sheet.replaceChildren(...nodes);
  const imgs = [...sheet.querySelectorAll("img")];
  await Promise.all(imgs.map(image => image.decode().catch(() => {})));
  const limSet = twoCol ? PRINT_IMAGE_LIMITS.twoCol : PRINT_IMAGE_LIMITS.single;
  for (const img of imgs) {
    const isFig = img.classList.contains("exam-paper-figure");
    const isOpt = img.classList.contains("exam-paper-option-figure");
    if (!isFig && !isOpt) continue;
    const prefW = Number(img.dataset.prefW || 0);
    const prefH = Number(img.dataset.prefH || 0);
    const preferred = prefW > 5 && prefH > 5 ? { widthMm: prefW, heightMm: prefH } : null;
    const box = computePrintImageBox(
      { width: img.naturalWidth || 1, height: img.naturalHeight || 1 },
      preferred,
      isFig ? limSet.figure : limSet.option
    );
    img.style.width = `${box.widthMm}mm`;
    img.style.height = `${box.heightMm}mm`;
  }
  window.print();
}

function escapeXmlHtml(str) {
  return String(str || "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/\n/g, "<br>");
}

async function downloadWordExam(includeAnswers = false) {
  const activePaper = preview || version;
  if (!activePaper) {
    status("請先匯入並產生新版試卷再下載。", true);
    return;
  }
  const twoCol = Boolean(id("examTwoColumnPrint")?.checked);
  const limSet = twoCol ? PRINT_IMAGE_LIMITS.twoCol : PRINT_IMAGE_LIMITS.single;
  const wordImgTag = async (src, prefSize, limits) => {
    const nat = await measureDataUrlSize(src);
    const box = computePrintImageBox(nat, prefSize, limits);
    return `<img src="${src}" width="${box.widthPx}" height="${box.heightPx}" style="width:${box.widthMm}mm;height:${box.heightMm}mm;" />`;
  };

  const questionHtmlParts = [];
  for (const q of activePaper.questions) {
    let grpHtml = "";
    const safeGroupWordTbl = serializeTableDataForWord(q.groupTableData || q.groupTableHtml);
    if (q.groupLabel || q.groupStem || q.groupFigure || safeGroupWordTbl) {
      const grpImgHtml = q.groupFigure
        ? `<div style="text-align:center;margin:4pt 0;">${await wordImgTag(q.groupFigure, q.groupFigureSize, limSet.figure)}</div>`
        : "";
      grpHtml = `<div style="margin:10pt 0 6pt 0;padding:6pt 8pt;border-left:3px solid #334155;background:#f8fafc;">
        ${q.groupLabel ? `<div style="font-weight:bold;margin-bottom:3pt;">${escapeXmlHtml(q.groupLabel)}</div>` : ""}
        ${q.groupStem ? `<div style="margin-bottom:4pt;">${escapeXmlHtml(q.groupStem)}</div>` : ""}
        ${grpImgHtml}
        ${safeGroupWordTbl}
      </div>`;
    }
    const ansBracket = includeAnswers
      ? `<span style="color:#1d4ed8;font-weight:bold;">( ${escapeXmlHtml(q.correct || " ")} )</span>`
      : `(　　)`;
    const figHtml = q.figure
      ? `<div style="text-align:center;margin:5pt 0;">${await wordImgTag(q.figure, q.figureSize, limSet.figure)}</div>`
      : "";
    const safeWordTbl = serializeTableDataForWord(q.tableData || q.tableHtml);
    const tblHtml = safeWordTbl ? `<div style="margin:6pt 0;">${safeWordTbl}</div>` : "";
    const hasOptFigs = Array.isArray(q.optionFigures) && q.optionFigures.some(Boolean);
    const allShort = !hasOptFigs && q.options.every(o => String(o || "").length <= 16);
    let optsHtml = "";
    if (allShort) {
      optsHtml = `<div style="margin:3pt 0 2pt 22pt;">${q.options.map((opt, idx) => `(${LETTERS[idx]})${escapeXmlHtml(opt)}`).join("　　")}</div>`;
    } else {
      const optParts = [];
      for (let idx = 0; idx < q.options.length; idx++) {
        const opt = q.options[idx];
        const optSrc = q.optionFigures && q.optionFigures[idx];
        const optSz = q.optionFigureSizes && q.optionFigureSizes[idx];
        const optFig = optSrc
          ? `<div style="margin-top:3pt;">${await wordImgTag(optSrc, optSz, limSet.option)}</div>`
          : "";
        optParts.push(`<div style="margin:2pt 0 3pt 22pt;">(${LETTERS[idx]}) ${escapeXmlHtml(opt)}${optFig}</div>`);
      }
      optsHtml = optParts.join("");
    }
    questionHtmlParts.push(`${grpHtml}<div style="margin-bottom:9pt;page-break-inside:avoid;">
      <div style="margin-bottom:3pt;"><b>${q.number}.</b> ${ansBracket} ${escapeXmlHtml(q.stem)}</div>
      ${figHtml}
      ${tblHtml}
      ${optsHtml}
    </div>`);
  }
  const questionsHtml = questionHtmlParts.join("");

  let answerSectionHtml = "";
  if (includeAnswers) {
    const answerRows = activePaper.questions
      .map(q => `<td style="border:1px solid #999;padding:4pt 6pt;text-align:center;"><b>${q.number}</b><br><span style="color:#1d4ed8;font-weight:bold;">${q.correct}</span></td>`)
      .reduce((acc, cell, i) => {
        const rowIdx = Math.floor(i / 10);
        if (!acc[rowIdx]) acc[rowIdx] = [];
        acc[rowIdx].push(cell);
        return acc;
      }, [])
      .map(cells => `<tr>${cells.join("")}</tr>`)
      .join("");
    answerSectionHtml = `
      <div style="margin-top:16pt;padding-top:10pt;border-top:1px dashed #94a3b8;page-break-inside:avoid;">
        <h2 style="font-size:12pt;margin:0 0 6pt 0;">教師用標準答案總表（共 ${activePaper.questions.length} 題）</h2>
        <table style="border-collapse:collapse;">${answerRows}</table>
      </div>`;
  }

  const attachCard = !includeAnswers && Boolean(id("examAttachCard")?.checked);
  let attachedCardSectionHtml = "";
  if (attachCard) {
    const card = renderDynamicAnswerCard(activePaper.questions.length, activePaper.title, twoCol ? "vertical" : "horizontal");
    const fixedWpx = Math.round(card.widthMm * 3.7795);
    const fixedHpx = Math.round(card.heightMm * 3.7795);
    attachedCardSectionHtml = `
      <div style="page-break-inside:avoid;break-inside:avoid;margin-top:10pt;">
        <div style="border-top:1.5pt dashed #334155;margin:8pt 0 6pt 0;padding-top:4pt;text-align:center;font-size:9pt;color:#1e293b;">
          ✂️ 沿此虛線撕下交回（或直接對準黑框掃描｜${card.widthMm}×${card.heightMm}mm）
        </div>
        <div style="text-align:center;">
          <img src="${card.dataUrl}" width="${fixedWpx}" height="${fixedHpx}" style="width:${card.widthMm}mm;height:${card.heightMm}mm;" />
        </div>
      </div>`;
  }

  const suffixLabel = includeAnswers ? "教師卷_含答案" : "學生卷_不含答案";
  const bodyContentHtml = twoCol
    ? `${questionsHtml}${answerSectionHtml}${attachedCardSectionHtml}`
    : `${questionsHtml}${answerSectionHtml}`;
  const tailContentHtml = twoCol ? "" : attachedCardSectionHtml;

  const docHtml = `<!DOCTYPE html>
<html xmlns:o="urn:schemas-microsoft-com:office:office"
      xmlns:w="urn:schemas-microsoft-com:office:word"
      xmlns="http://www.w3.org/TR/REC-html40">
<head>
  <meta charset="utf-8">
  <title>${escapeXmlHtml(activePaper.title)}_${suffixLabel}</title>
  <style>
    @page SectionHeader { size: 21cm 29.7cm; margin: 1.5cm 1.5cm 1.5cm 1.5cm; }
    @page SectionBody { size: 21cm 29.7cm; margin: 1.5cm 1.5cm 1.5cm 1.5cm; ${twoCol ? "mso-columns: 2 even 0.7cm;" : ""} }
    @page SectionCard { size: 21cm 29.7cm; margin: 1.5cm 1.5cm 1.5cm 1.5cm; }
    body { font-family: "Microsoft JhengHei", "PMingLiU", sans-serif; font-size: 10.5pt; line-height: 1.48; color: #000; }
    div.SectionHeader { page: SectionHeader; }
    div.SectionBody { page: SectionBody; ${twoCol ? "column-count: 2; column-gap: 0.7cm;" : ""} }
    div.SectionCard { page: SectionCard; }
    h1 { text-align: center; font-size: 15pt; margin: 0 0 4pt 0; }
    .meta { text-align: center; font-size: 10pt; margin-bottom: 10pt; color: #111; }
  </style>
</head>
<body>
  <div class="SectionHeader">
    <h1>${escapeXmlHtml(activePaper.title)}${includeAnswers ? "（教師解答卷）" : ""}</h1>
    <div class="meta">班級：________　座號：______　姓名：____________　分數：________</div>
  </div>
  <br clear="all" style="page-break-before:auto;mso-break-type:section-break" />
  <div class="SectionBody">
    ${bodyContentHtml}
  </div>
  ${tailContentHtml}
</body>
</html>`;

  const blob = new Blob(["\ufeff", docHtml], { type: "application/msword;charset=utf-8" });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  const safeName = activePaper.title.replace(/[\\/:*?"<>|]/g, "_").slice(0, 60) || "新版試卷";
  a.href = url;
  a.download = `${safeName}_${suffixLabel}.doc`;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 3000);
  status(`✅ 已下載「${safeName}_${suffixLabel}.doc」，可直接用 Word 開啟編輯列印！`, false, true);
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
    status(`✅ 已同步新版試卷「${version.title}」（共 ${version.questions.length} 題與每題正解）至讀卡設定！`, false, true);
  } catch (error) { status(error.message, true); }
}

function reviewUrl(api, token) {
  const url = new URL("./review.html", location.href);
  url.hash = new URLSearchParams({ api: scannerReviewApi(api).href, token }).toString();
  return url.href;
}

function studentReviewUrl(api, token) {
  const url = new URL("./student-review.html", location.href);
  url.hash = new URLSearchParams({ api: scannerReviewApi(api).href, token }).toString();
  return url.href;
}

function syncStudentToggleBtn(isOpen) {
  const btn = id("btnToggleStudentAccess");
  if (!btn) return;
  btn.textContent = isOpen ? "🔓 學生端開放中" : "🔒 學生端已關閉";
  btn.className = isOpen
    ? "rounded-lg bg-emerald-600 hover:bg-emerald-700 px-2.5 py-1 text-xs font-bold text-white"
    : "rounded-lg bg-slate-500 hover:bg-slate-600 px-2.5 py-1 text-xs font-bold text-white";
}

function renderSubmittedReview(report, token, api, retry, opts = {}) {
  const studentOpen = opts.studentOpen !== undefined ? Boolean(opts.studentOpen) : true;
  latestReport = { report, token, api, retry, studentOpen };
  id("examReport").hidden = false;
  id("examReportHeading").textContent = `${report.title}｜逐題統計（${report.count} 份）`;
  const rows = [...report.questions].sort((a, b) => id("examReportSort").value === "wrong"
    ? (b.wrong ?? -1) - (a.wrong ?? -1) || a.number - b.number : a.number - b.number);
  const percent = value => report.count ? `${Math.round(value * 1000 / report.count) / 10}%` : "0%";
  const body = id("examReportRows");
  body.replaceChildren();
  for (const question of rows) {
    const tr = element("tr", "border-b border-slate-200");
    const values = [`第 ${question.number} 題${question.stem ? "\n" + question.stem : ""}`, question.correct === "*" ? "送分" : (question.correct || "—"),
      ...question.counts.map(value => `${value}（${percent(value)}）`), question.blank,
      question.wrong === null ? "—" : `${question.wrong}（${percent(question.wrong)}）`];
    values.forEach((value, index) => tr.append(element("td", index === 0 ? "min-w-[12rem] whitespace-pre-line p-2" : "whitespace-nowrap p-2", value)));
    body.append(tr);
  }
  id("examReviewActions").hidden = !token;
  const stuPanel = id("studentReviewActionsPanel");
  if (stuPanel) stuPanel.hidden = !token;
  const pushPanel = id("screenPushPanel");
  if (pushPanel) pushPanel.hidden = !token;
  id("examRetryReview").hidden = Boolean(token) || !retry;
  id("examReviewStatus").textContent = token ? "已同時產生「教室大屏頁」與「學生自主檢討頁」兩組獨立網址！"
    : "成績已寫入，檢討連結尚未建立。可單獨重試建立連結。";
  if (token) {
    const isCloud = api === "__cloud__";
    id("examOpenReview").href = isCloud && window.scannerCloudRelay
      ? window.scannerCloudRelay.buildCloudReviewUrl(token)
      : reviewUrl(api, token);
    const stuOpenEl = id("examOpenStudentReview");
    if (stuOpenEl) {
      stuOpenEl.href = isCloud && window.scannerCloudRelay?.buildCloudStudentReviewUrl
        ? window.scannerCloudRelay.buildCloudStudentReviewUrl(token)
        : studentReviewUrl(api, token);
    }
    const toggleBtn = id("btnToggleStudentAccess");
    if (toggleBtn) {
      toggleBtn.hidden = isCloud;
      if (!isCloud) syncStudentToggleBtn(studentOpen);
    }
  }
}

function renderCloudReview(report, cloudToken) {
  renderSubmittedReview(report, cloudToken, "__cloud__", null, { studentOpen: true });
  id("examReviewStatus").textContent = "✅ 已建立免登入雲端檢討頁與學生自主練習頁（30 天有效，不含個資）！";
}

export function setupExamWorkflow() {
  try { version = JSON.parse(localStorage.getItem(versionKey) || "null"); } catch {}
  renderVersion();
  id("examImportButton").onclick = importExam;
  id("examSourceSelect").onchange = event => showSource(Number(event.target.value));
  id("examAddQuestion").onclick = () => {
    if (draft.length >= 40) return status("一份試卷最多 40 題。", true);
    draft.push({ number: draft.length + 1, stem: "", options: [], optionFigures: [], correct: "", locked: false });
    invalidatePreview();
    renderEditor();
  };
  id("examPaperTitle").oninput = invalidatePreview;
  id("examBalance").onclick = () => createPreview(null);
  id("examApplyCustom").onclick = () => createPreview(id("examTargetKey").value);
  const keepOrderBtn = id("examKeepOrder");
  if (keepOrderBtn) keepOrderBtn.onclick = () => buildDirectPreview(true);
  id("examPrint").onclick = () => printExam(false).catch(error => status(error.message, true));
  const printWithAnsBtn = id("examPrintWithAnswers");
  if (printWithAnsBtn) printWithAnsBtn.onclick = () => printExam(true).catch(error => status(error.message, true));
  const dlWordBtn = id("examDownloadWord");
  if (dlWordBtn) dlWordBtn.onclick = () => downloadWordExam(false).catch(error => status(error.message, true));
  const dlWordAnsBtn = id("examDownloadWordWithAnswers");
  if (dlWordAnsBtn) dlWordAnsBtn.onclick = () => downloadWordExam(true).catch(error => status(error.message, true));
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
  const copyStuBtn = id("examCopyStudentReview");
  if (copyStuBtn) copyStuBtn.onclick = () => window.scannerExamBridge.copy(id("examOpenStudentReview").href, "examCopyStudentReview");
  const copyStuLineBtn = id("examCopyStudentLineMsg");
  if (copyStuLineBtn) {
    copyStuLineBtn.onclick = () => {
      const stuUrl = id("examOpenStudentReview")?.href || "";
      const title = latestReport?.report?.title || "本次測驗";
      const lineText = `📘【課後自主檢討與練習】${title}\n點開即可查看班級成績概況、五標、逐題詳解，並重新洗牌練習：\n${stuUrl}`;
      window.scannerExamBridge.copy(lineText, "examCopyStudentLineMsg");
    };
  }
  const toggleStuBtn = id("btnToggleStudentAccess");
  if (toggleStuBtn) {
    toggleStuBtn.onclick = async () => {
      if (!latestReport || !latestReport.token || latestReport.api === "__cloud__") return;
      const nextOpen = !latestReport.studentOpen;
      toggleStuBtn.disabled = true;
      try {
        await window.scannerExamBridge.post("scannerToggleReviewAccess", { token: latestReport.token, studentOpen: nextOpen }, latestReport.api);
        latestReport.studentOpen = nextOpen;
        syncStudentToggleBtn(nextOpen);
        window.scannerCloudRelay?.saveReviewHistoryEntry?.(
          latestReport.report?.title || "逐題檢討",
          latestReport.report?.date || "",
          id("examOpenReview")?.href || "",
          { studentUrl: id("examOpenStudentReview")?.href || "", token: latestReport.token, isGas: true, studentOpen: nextOpen }
        );
      } catch (err) {
        alert("❌ 無法切換學生端開放狀態：" + (err.message || err));
      } finally {
        toggleStuBtn.disabled = false;
      }
    };
  }
  const expFileInput = id("examExplanationFile");
  if (expFileInput) expFileInput.onchange = importExplanationFile;
  const genExpBtn = id("examGenerateExplanationsBtn");
  if (genExpBtn) genExpBtn.onclick = () => generateExplanationsWithAi(false);
  const regenExpBtn = id("examRegenAllExplanationsBtn");
  if (regenExpBtn) regenExpBtn.onclick = () => generateExplanationsWithAi(true);
  id("examRetryReview").onclick = async event => {
    const button = event.currentTarget;
    const current = latestReport;
    button.disabled = true;
    try {
      const response = await current.retry();
      renderSubmittedReview(current.report, response.reviewToken, current.api, current.retry, { studentOpen: response.studentOpen !== false });
    } catch (error) { id("examReviewStatus").textContent = error.message; }
    finally { button.disabled = false; }
  };
  window.scannerExam = {
    syncAnswerKey(answers) {
      if (!version || !Array.isArray(version.questions) || !answers || typeof answers !== "object") return;
      let changed = false;
      version.questions.forEach(question => {
        const nextAns = answers[question.number] !== undefined ? String(answers[question.number] || "") : undefined;
        if (nextAns !== undefined && /^([A-E]|\*|)$/.test(nextAns) && question.correct !== nextAns) {
          question.correct = nextAns;
          changed = true;
        }
      });
      if (changed) {
        try { localStorage.setItem(versionKey, JSON.stringify(version)); } catch {}
      }
    },
    currentQuestions(name, answers) {
      if (!version) return [];
      if (version.title !== name ||
          Object.entries(answers).some(([number, answer]) => answer && !version.questions.some(question => question.number === Number(number)))) {
        throw new Error("目前的測驗名稱或題號範圍和已套用的試卷不同。請先核對試卷版本。");
      }
      // 支援檢討後於手機端修正正解或設定送分 ("*")，同步覆蓋回試卷版本並儲存
      let changed = false;
      version.questions.forEach(question => {
        const nextAns = String((answers && answers[question.number]) || "");
        if (/^([A-E]|\*)$/.test(nextAns) && question.correct !== nextAns) {
          question.correct = nextAns;
          changed = true;
        }
      });
      if (changed) {
        try { localStorage.setItem(versionKey, JSON.stringify(version)); } catch {}
      }
      return version.questions;
    },
    getCurrentVersion() {
      return version;
    },
    loadVersion(newVersion) {
      if (!newVersion || !Array.isArray(newVersion.questions) || !newVersion.questions.length) return;
      version = newVersion;
      try { localStorage.setItem(versionKey, JSON.stringify(version)); } catch {}
      renderVersion();
    },
    getLatestReviewToken() {
      return (latestReport && latestReport.api !== "__cloud__" && latestReport.token) ? latestReport.token : "";
    },
    showReport: renderSubmittedReview,
    showCloudReport: renderCloudReview,
    renderSubmittedReview,
    renderCloudReview
  };
}

setupExamWorkflow();
