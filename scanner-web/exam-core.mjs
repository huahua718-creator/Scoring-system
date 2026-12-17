export const LETTERS = "ABCDE";
export const ORDER_DEPENDENT = /以上\s*(皆|均|全)|下列\s*(皆|均)|[A-E]\s*[、與和及]\s*[A-E]|(?:選項|選擇)\s*[A-E]\s*(?:、|與|和|及)/i;

function normalizeText(text) {
  return String(text || "").replace(/[０-９Ａ-Ｅａ-ｅ．]/g, char => String.fromCharCode(char.charCodeAt(0) - 0xfee0));
}

// 清除孤立頁碼行（例如分頁底部的單獨數字 1、2）與最上方滿分／姓名欄
function stripNoiseLines(text) {
  return text
    .split("\n")
    .filter(line => {
      const t = line.trim();
      if (/^\d{1,2}$/.test(t)) return false;
      return true;
    })
    .join("\n");
}

// 從區塊尾端切出大題標題（如「二、題組 (每題 10.0 分，共 20.0 分)」）或題組前言（「第 9 至 10 題為題組...」）
function splitTrailingGroupSection(text) {
  const re = /(?:^|\n)[ \t]*(?:[一二三四五六七八九十]+[、.．]\s*(?:單一選擇題|選擇題|題組|閱讀測驗|綜合題)[^\n]*|第\s*\d{1,2}\s*[至到~～\-－]\s*\d{1,2}\s*題為?題組[^\n]*)/;
  const match = text.match(re);
  if (!match) return { clean: text.trim(), trailing: "" };
  return {
    clean: text.slice(0, match.index).trim(),
    trailing: text.slice(match.index).trim()
  };
}

function parseGroupMetadata(rawGroupText) {
  if (!rawGroupText) return null;
  let rest = rawGroupText.trim();
  // 移除大題標題行（如「二、題組 (每題 10.0 分，共 20.0 分)」）
  rest = rest.replace(/^[一二三四五六七八九十]+[、.．]\s*[^\n]*(?:\n|$)/, "").trim();
  let rangeLabel = "";
  let rangeStart = 0;
  let rangeEnd = 0;
  const rangeMatch = rest.match(/^(第\s*(\d{1,2})\s*[至到~～\-－]\s*(\d{1,2})\s*題為?題組[^\n]*)(?:\n|$)/);
  if (rangeMatch) {
    rangeLabel = rangeMatch[1].trim();
    rangeStart = Number(rangeMatch[2]);
    rangeEnd = Number(rangeMatch[3]);
    rest = rest.slice(rangeMatch[0].length).trim();
  }
  if (!rangeLabel && !rest) return null;
  return { rangeLabel, rangeStart, rangeEnd, text: rest };
}

export function parseTextExam(text) {
  const normalized = stripNoiseLines(normalizeText(text));
  const keyIndex = normalized.search(/(?:^|\n)[ \t]*(?:參考答案|標準答案|答案表|解答)[ \t]*(?=[:：\n]|$)/);
  const source = keyIndex < 0 ? normalized : normalized.slice(0, keyIndex);
  const key = keyIndex < 0 ? "" : normalized.slice(keyIndex);

  // 支援：「1. ( B ) ...」、「1. (   ) ...」、「(B) 1. ...」、「[B] 1. ...」、「第1題 ...」
  const markers = [...source.matchAll(/(?:^|\n)[ \t]*(?:[（(\[【][ \t]*([A-E]?)[ \t]*[）)\]】][ \t]*)?(?:第[ \t]*)?(\d{1,2})[ \t]*(?:[.、:：)）]|題)[ \t]*/g)];
  if (!markers.length) return [];

  // 記錄下一題可能繼承的題組共用敘述
  let pendingGroup = null;
  // 檢查第 1 題前面是否就有題組敘述
  if (markers[0].index > 0) {
    const leading = splitTrailingGroupSection(source.slice(0, markers[0].index));
    if (leading.trailing) pendingGroup = parseGroupMetadata(leading.trailing);
  }

  const questions = markers.map((marker, idx) => {
    const preAns = (marker[1] || "").toUpperCase();
    const num = Number(marker[2]);
    const rawBlock = source.slice(marker.index + marker[0].length, markers[idx + 1]?.index);

    // 把本題尾端屬於下一大題／下一個題組的前言切出來留給下一題
    const { clean: blockWithoutNextGroup, trailing } = splitTrailingGroupSection(rawBlock);
    let block = blockWithoutNextGroup;
    const currentGroup = pendingGroup;
    pendingGroup = trailing ? parseGroupMetadata(trailing) : null;

    // 檢查題號後方緊接的作答括號：「1. ( B ) ...」或「1. (   ) ...」或「9.   ( D ) ...」
    let inlineAns = preAns;
    const afterNum = block.match(/^[（(\[【][ \t]*([A-E]?)[ \t]*[）)\]】][ \t]*/);
    if (afterNum) {
      if (!inlineAns && afterNum[1]) inlineAns = afterNum[1].toUpperCase();
      block = block.slice(afterNum[0].length);
    }

    // 檢查題尾獨立答案標記，例如「答案：B」、「【解答】C」
    const trailingAnsMatch = block.match(/(?:\n|\s)+(?:參考答案|標準答案|正解|答案|解答|Ans)\s*[:：]?\s*[（(\[【]?\s*([A-E])\s*[）)\]】]?\s*$/i);
    if (trailingAnsMatch) {
      if (!inlineAns) inlineAns = trailingAnsMatch[1].toUpperCase();
      block = block.slice(0, trailingAnsMatch.index).trimEnd();
    }

    const starts = [...block.matchAll(/(?:^|\s)(?:[（(]\s*([A-E])\s*[）)]|([A-E])\s*[.、:：)）])\s*/g)];
    if (starts.length < 2 || starts.length > 5 || starts.some((start, i) => (start[1] || start[2]) !== LETTERS[i])) return null;
    const stem = block.slice(0, starts[0].index).trim();
    const options = starts.map((start, i) => block.slice(start.index + start[0].length, starts[i + 1]?.index).trim());
    if (!stem || options.some(value => !value)) return null;

    const validInline = inlineAns && LETTERS.slice(0, options.length).includes(inlineAns) ? inlineAns : "";
    const q = {
      number: num,
      stem,
      options,
      optionFigures: options.map(() => ""),
      correct: validInline,
      locked: ORDER_DEPENDENT.test(options.join(" ")),
      figureRequired: /如[下右左上]?圖|參考[下列右左]?圖|如下表|如附表|如表所示|依據下表|依圖/.test(stem)
    };
    if (currentGroup && (currentGroup.rangeLabel || currentGroup.text)) {
      q.groupLabel = currentGroup.rangeLabel || "";
      q.groupStem = currentGroup.text || "";
      if (currentGroup.rangeStart && currentGroup.rangeEnd) {
        q.groupRange = [currentGroup.rangeStart, currentGroup.rangeEnd];
      }
    }
    return q;
  });

  if (!questions.length || questions.some((question, idx) => question?.number !== idx + 1) || questions.length > 40) return [];

  const answers = new Map([...key.matchAll(/(?:^|[\s:：,，、])(\d{1,2})\s*[.、:：)）]?\s*([A-E])(?=[\s,，、]|$)/g)]
    .map(match => [Number(match[1]), match[2]]));
  for (const question of questions) {
    const correct = answers.get(question.number);
    if (correct && LETTERS.slice(0, question.options.length).includes(correct)) question.correct = correct;
  }
  return questions;
}

function shuffled(items, random) {
  const result = [...items];
  for (let i = result.length - 1; i > 0; i--) {
    const j = Math.floor(random() * (i + 1));
    [result[i], result[j]] = [result[j], result[i]];
  }
  return result;
}

export function arrangeExam(input, target, random = Math.random) {
  const questions = [...input].sort((a, b) => a.number - b.number);
  if (!questions.length || questions.length > 40 || questions.some((question, i) => question.number !== i + 1)) {
    throw new Error("題號必須從 1 開始、連續且不重複，最多 40 題。");
  }
  const coveredByGroupFigure = new Set();
  for (const q of questions) {
    if ((q.groupFigure || q.groupTableHtml) && Array.isArray(q.groupRange) && q.groupRange.length === 2) {
      for (let n = q.groupRange[0]; n <= q.groupRange[1]; n++) coveredByGroupFigure.add(n);
    }
  }
  for (const { number, stem, options, optionFigures = [], correct, figureRequired, figure, tableHtml, groupFigure } of questions) {
    const hasValidOptions = options.length >= 2 && options.length <= 5 &&
      options.every((opt, i) => (Boolean(opt) || Boolean(optionFigures[i])) && String(opt || "").length <= 6000);
    if (!stem || stem.length > 12000 || !hasValidOptions ||
        [stem, ...options].some(value => String(value || "").includes("［待核對］"))) {
      throw new Error(`請核對第 ${number} 題的完整題幹及 2–5 個選項（每個選項須有文字或圖片）。`);
    }
    if (!correct || !LETTERS.slice(0, options.length).includes(correct)) throw new Error(`請設定第 ${number} 題的原始正解。`);
    if (figureRequired && !figure && !tableHtml && !groupFigure && !coveredByGroupFigure.has(number)) {
      throw new Error(`請補上第 ${number} 題的原圖或表格，或確認原卷確實無圖後取消圖表標記。`);
    }
  }
  const desired = target == null ? null : target.toUpperCase().replace(/[\s,，、]/g, "");
  if (desired !== null && (desired.length !== questions.length || !/^[A-E]+$/.test(desired))) {
    throw new Error(`請輸入 ${questions.length} 個 A–E 字母作為新正解順序。`);
  }
  const positions = new Map();
  const counts = [0, 0, 0, 0, 0];
  for (const question of questions) {
    const { number, correct, locked, options } = question;
    const letter = desired === null ? correct : desired[number - 1];
    if (!LETTERS.slice(0, options.length).includes(letter)) throw new Error(`第 ${number} 題沒有 ${letter} 選項。`);
    if (locked && letter !== correct) throw new Error(`第 ${number} 題已鎖定，正解須為 ${correct}。`);
    if (locked || desired !== null) {
      positions.set(number, letter);
      counts[LETTERS.indexOf(letter)]++;
    }
  }
  if (desired === null) {
    const flexible = shuffled(questions.filter(question => !question.locked), random)
      .sort((a, b) => a.options.length - b.options.length);
    for (const question of flexible) {
      const allowed = counts.slice(0, question.options.length);
      const min = Math.min(...allowed);
      const ties = allowed.map((value, index) => value === min ? index : -1).filter(index => index !== -1);
      const position = ties[Math.floor(random() * ties.length)];
      positions.set(question.number, LETTERS[position]);
      counts[position]++;
    }
  }
  return questions.map(question => {
    const optFigs = Array.isArray(question.optionFigures)
      ? question.options.map((_, i) => question.optionFigures[i] || "")
      : question.options.map(() => "");
    if (question.locked) {
      return { ...question, options: [...question.options], optionFigures: optFigs };
    }
    const correct = positions.get(question.number);
    const from = LETTERS.indexOf(question.correct);
    const pairs = question.options.map((text, idx) => ({ text, figure: optFigs[idx] || "" }));
    const distractors = shuffled(pairs.filter((_, index) => index !== from), random);
    distractors.splice(LETTERS.indexOf(correct), 0, pairs[from]);
    return {
      ...question,
      options: distractors.map(item => item.text),
      optionFigures: distractors.map(item => item.figure),
      correct
    };
  });
}

export function scannerReviewApi(rawUrl) {
  const url = new URL(rawUrl);
  if (url.origin !== "https://script.google.com" ||
      !/^(?:\/macros|\/a\/macros\/[\w.-]+|\/a\/[\w.-]+\/macros)\/s\/[\w-]+\/exec$/.test(url.pathname) ||
      url.username || url.password) throw new Error("請使用已部署的 Google Apps Script 網頁應用程式網址。");
  url.search = "";
  url.hash = "";
  return url;
}
