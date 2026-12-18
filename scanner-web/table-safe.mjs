// 嚴格白名單結構化表格清理與安全 DOM 渲染模組（零 innerHTML、前後端共用、涵蓋既有舊版 tableHtml 相容）
const SAFE_IMG_DATA_RE = /^data:image\/(?:jpeg|png|webp);base64,[A-Za-z0-9+/]+={0,2}$/;
const MAX_ROWS = 30;
const MAX_COLS = 15;
const MAX_CELL_TEXT = 2000;

function clampSpan(val, max = 15) {
  const n = parseInt(String(val ?? "1"), 10);
  if (!Number.isInteger(n) || n < 1) return 1;
  return Math.min(max, n);
}

function decodeHtmlEntities(str) {
  return String(str || "")
    .replace(/&nbsp;/gi, " ")
    .replace(/&lt;/gi, "<")
    .replace(/&gt;/gi, ">")
    .replace(/&quot;/gi, "\"")
    .replace(/&#39;|&apos;/gi, "'")
    .replace(/&#(\d+);/g, (_, dec) => {
      const code = Number(dec);
      return Number.isFinite(code) && code > 0 && code <= 0x10ffff ? String.fromCodePoint(code) : "";
    })
    .replace(/&#x([0-9a-f]+);/gi, (_, hex) => {
      const code = parseInt(hex, 16);
      return Number.isFinite(code) && code > 0 && code <= 0x10ffff ? String.fromCodePoint(code) : "";
    })
    .replace(/&amp;/gi, "&");
}

export function sanitizeTableData(raw) {
  if (!raw || typeof raw !== "object" || !Array.isArray(raw.rows)) return null;
  const rows = [];
  for (const rawRow of raw.rows.slice(0, MAX_ROWS)) {
    if (!Array.isArray(rawRow)) continue;
    const cells = [];
    for (const rawCell of rawRow.slice(0, MAX_COLS)) {
      if (!rawCell || typeof rawCell !== "object") continue;
      const text = String(rawCell.text || "").slice(0, MAX_CELL_TEXT);
      const rawImgs = Array.isArray(rawCell.imgs)
        ? rawCell.imgs
        : (rawCell.img ? [rawCell.img] : []);
      const imgs = rawImgs
        .filter(src => typeof src === "string" && SAFE_IMG_DATA_RE.test(src.trim()))
        .slice(0, 3)
        .map(src => src.trim());
      cells.push({
        text,
        colspan: clampSpan(rawCell.colspan, MAX_COLS),
        rowspan: clampSpan(rawCell.rowspan, MAX_ROWS),
        header: rawCell.header === true,
        imgs
      });
    }
    if (cells.length) rows.push(cells);
  }
  return rows.length ? { rows } : null;
}

/**
 * 嚴格白名單解析既有或外部傳入的 tableHtml -> 乾淨結構化 tableData
 * 只允許 tr / td / th / br / 合法 data:image/(jpeg|png|webp);base64 的 img，
 * 並且只擷取正整數 colspan / rowspan，其餘所有標籤與屬性（script/svg/iframe/on* /style 等）一律剝除。
 */
export function parseTableHtmlToStructured(html) {
  if (typeof html !== "string" || !html.trim()) return null;
  // 先剝除所有 dangerous 區塊的整個內容（script / style / svg / math / template / iframe / object）
  const stripped = html
    .slice(0, 60000)
    .replace(/<(script|style|svg|iframe|object|embed|template|noscript)\b[^>]*>[\s\S]*?<\/\1>/gi, "")
    .replace(/<!--[\s\S]*?-->/g, "");

  const rows = [];
  const trRe = /<tr\b[^>]*>([\s\S]*?)(?=<\/tr>|<tr\b|$)/gi;
  let trMatch;
  while ((trMatch = trRe.exec(stripped)) !== null && rows.length < MAX_ROWS) {
    const trBody = trMatch[1];
    const cells = [];
    const cellRe = /<(t[dh])\b([^>]*)>([\s\S]*?)(?=<\/t[dh]>|<t[dh]\b|$)/gi;
    let cellMatch;
    while ((cellMatch = cellRe.exec(trBody)) !== null && cells.length < MAX_COLS) {
      const tag = cellMatch[1].toLowerCase();
      const attrStr = cellMatch[2] || "";
      const inner = cellMatch[3] || "";

      const colM = attrStr.match(/\bcolspan\s*=\s*(?:"(\d+)"|'(\d+)'|(\d+))/i);
      const rowM = attrStr.match(/\browspan\s*=\s*(?:"(\d+)"|'(\d+)'|(\d+))/i);
      const colspan = clampSpan(colM ? (colM[1] || colM[2] || colM[3]) : 1, MAX_COLS);
      const rowspan = clampSpan(rowM ? (rowM[1] || rowM[2] || rowM[3]) : 1, MAX_ROWS);

      // 僅擷取白名單內合法 data:image/(jpeg|png|webp);base64 的 <img>
      const imgs = [];
      const imgRe = /<img\b[^>]*\bsrc\s*=\s*(?:"([^"]+)"|'([^']+)')[^>]*>/gi;
      let imgM;
      while ((imgM = imgRe.exec(inner)) !== null && imgs.length < 3) {
        const src = decodeHtmlEntities((imgM[1] || imgM[2] || "").trim());
        if (SAFE_IMG_DATA_RE.test(src)) imgs.push(src);
      }

      // 將 <br> 轉為換行，其餘所有非白名單 HTML 標籤全部剝除後解碼實體
      const plainText = decodeHtmlEntities(
        inner
          .replace(/<br\s*\/?>/gi, "\n")
          .replace(/<\/?(?:p|div|li)\b[^>]*>/gi, "\n")
          .replace(/<[^>]*>/g, "")
      )
        .replace(/\r/g, "")
        .replace(/\n{3,}/g, "\n\n")
        .trim()
        .slice(0, MAX_CELL_TEXT);

      cells.push({ text: plainText, colspan, rowspan, header: tag === "th", imgs });
    }
    if (cells.length) rows.push(cells);
  }
  return rows.length ? { rows } : null;
}

export function normalizeTableSource(source) {
  if (!source) return null;
  if (typeof source === "string") return parseTableHtmlToStructured(source);
  return sanitizeTableData(source);
}

/**
 * 純 DOM API 安全渲染表格（絕不使用 innerHTML，任何惡意內容只會以純文字或被剝除處理）
 */
export function renderSafeTableElement(source, doc = document) {
  const data = normalizeTableSource(source);
  if (!data) return null;
  const table = doc.createElement("table");
  table.className = "exam-paper-table";
  const tbody = doc.createElement("tbody");

  for (const row of data.rows) {
    const tr = doc.createElement("tr");
    for (const cell of row) {
      const td = doc.createElement(cell.header ? "th" : "td");
      if (cell.colspan > 1) td.colSpan = cell.colspan;
      if (cell.rowspan > 1) td.rowSpan = cell.rowspan;

      const lines = String(cell.text || "").split("\n");
      lines.forEach((line, idx) => {
        if (idx > 0) td.append(doc.createElement("br"));
        if (line) td.append(doc.createTextNode(line));
      });

      for (const src of (cell.imgs || [])) {
        if (!SAFE_IMG_DATA_RE.test(src)) continue;
        const img = doc.createElement("img");
        img.src = src;
        img.alt = "表格附圖";
        img.style.maxHeight = "80px";
        img.style.display = "inline-block";
        td.append(img);
      }
      tr.append(td);
    }
    tbody.append(tr);
  }
  table.append(tbody);
  return table;
}

function escapeXml(str) {
  return String(str || "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/\n/g, "<br>");
}

/**
 * 供下載離線 Word (.doc) 使用：僅由結構化白名單 tableData 重新生成安全表格 HTML
 */
export function serializeTableDataForWord(source) {
  const data = normalizeTableSource(source);
  if (!data) return "";
  const rowsHtml = data.rows.map(row => {
    const cellsHtml = row.map(cell => {
      const tag = cell.header ? "th" : "td";
      const attrs = (cell.colspan > 1 ? ` colspan="${cell.colspan}"` : "") +
        (cell.rowspan > 1 ? ` rowspan="${cell.rowspan}"` : "");
      const imgsHtml = (cell.imgs || [])
        .filter(src => SAFE_IMG_DATA_RE.test(src))
        .map(src => `<img src="${src}" style="max-height:80px;display:inline-block;" />`)
        .join("");
      return `<${tag}${attrs} style="border:1px solid #334155;padding:4px 8px;text-align:center;">${escapeXml(cell.text)}${imgsHtml}</${tag}>`;
    }).join("");
    return `<tr>${cellsHtml}</tr>`;
  }).join("");
  return `<table class="exam-paper-table" style="border-collapse:collapse;margin:6pt auto;">${rowsHtml}</table>`;
}
