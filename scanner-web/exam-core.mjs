export const LETTERS = "ABCDE";
export const ORDER_DEPENDENT = /以上\s*(皆|均|全)|下列\s*(皆|均)|[A-E]\s*[、與和及]\s*[A-E]|(?:選項|選擇)\s*[A-E]\s*(?:、|與|和|及)/i;

function normalizeText(text) {
  return String(text || "")
    .replace(/\u3000/g, " ")
    .replace(/\u00a0/g, " ")
    .replace(/[０-９Ａ-Ｅａ-ｅ．]/g, char => String.fromCharCode(char.charCodeAt(0) - 0xfee0));
}

// 還原因直式分數換行被拆開的「分子／分母」行，並只清除位於句界／首尾的孤立頁碼行
function stripNoiseLines(text) {
  const lines = text.split("\n");
  const merged = [];
  for (let i = 0; i < lines.length; i++) {
    const cur = lines[i].trim();
    const prev = merged.length ? merged[merged.length - 1].trim() : "";
    const next = i + 1 < lines.length ? lines[i + 1].trim() : "";
    // 句中直式分數還原：如「密度的\n1\n3\n，今供給」或「密度的\n1\n3，今供給」→「密度的1/3，今供給」
    const nextFrac = next.match(/^(\d{1,3})($|[，、。；：？?！!）)\s倍公克毫秒分小度的].*)$/);
    if (/^\d{1,3}$/.test(cur) && prev && !/[。？?！!]$/.test(prev) && nextFrac) {
      let tail = nextFrac[2];
      i++;
      if (!tail && i + 1 < lines.length) {
        const afterNext = lines[i + 1].trim();
        if (/^[，、。；：？?！!）)]/.test(afterNext)) {
          tail = afterNext;
          i++;
        }
      }
      merged[merged.length - 1] = `${merged[merged.length - 1].trimEnd()}${cur}/${nextFrac[1]}${tail}`;
      continue;
    }
    merged.push(lines[i]);
  }
  return merged
    .filter((line, idx) => {
      const t = line.trim();
      if (!/^\d{1,2}$/.test(t)) return true;
      const isEdge = idx === 0 || idx === merged.length - 1;
      const prev = idx > 0 ? merged[idx - 1].trim() : "";
      const next = idx + 1 < merged.length ? merged[idx + 1].trim() : "";
      const prevEnded = !prev || /[。？?！!）)\]]$/.test(prev);
      const nextNotMidFrac = !next || !/^[，、。；：？?！!）)\d倍公克毫秒分小度的]/.test(next);
      if (isEdge || (prevEnded && nextNotMidFrac)) return false;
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

  // 合併「獨立一行的純題號」與下一行（例如 Word 排版表展開成 "26.\n( A ) (1)..."）
  const mergedSource = source.replace(/(^|\n)[ \t]*(\d{1,2})[ \t]*\.[ \t]*\n+[ \t]*(?=[（(\[【])/g, "$1$2. ");

  // 支援：「1. ( B ) ...」、「1. (   ) ...」、「(B) 1. ...」、「第1題 ...」
  // 注意：排除 0 與小數點後緊接數字（如 2.0、0.217、50.0）、冒號後緊接數字（如比例 1：2、時間 10:30），並排除題組小題 (1)/(2)
  let markers = [...mergedSource.matchAll(/(?:^|\n)[ \t]*(?:[（(\[【][ \t]*([A-E]?)[ \t]*[）)\]】][ \t]*)?(?:第[ \t]*)?([1-3]?\d|40)(?![\d])(?:[ \t]*\.(?!\d)|[ \t]*(?:[、)）]|[:：](?![ \t]*\d))|[ \t]*題)[ \t]*/g)]
    .filter(m => {
      const n = Number(m[2]);
      if (n < 1 || n > 40) return false;
      // 選項列防呆：行首 (A) 若同行後續出現 (B) 且中間沒有另一個 (A)，代表是選項 A（如 "(A)1、2 (B)2、3"）而非題前答案
      if ((m[1] || "").toUpperCase() === "A") {
        const start = m.index + m[0].length;
        const nlIdx = mergedSource.indexOf("\n", start);
        const restOfLine = nlIdx < 0 ? mergedSource.slice(start) : mergedSource.slice(start, nlIdx);
        const bMatch = restOfLine.match(/[（(][ \t]*B[ \t]*[）)]/);
        if (bMatch) {
          const beforeB = restOfLine.slice(0, bMatch.index);
          if (!/[（(][ \t]*A[ \t]*[）)]/.test(beforeB)) return false;
        }
      }
      return true;
    });

  // 備援：若 Word 自動編號完全沒輸出數字，改以每題開頭的「( B ) ...」或「(   ) ...」切題
  if (!markers.length) {
    const bracketMarkers = [...mergedSource.matchAll(/(?:^|\n)[ \t]*[（(\[【][ \t]*([A-E]?)[ \t]*[）)\]】][ \t]+(?![（(]?[A-E][）)])/g)];
    if (bracketMarkers.length >= 1) {
      markers = bracketMarkers.map((m, i) => {
        const fake = [m[0], m[1] || "", String(i + 1)];
        fake.index = m.index;
        return fake;
      });
    }
  }
  if (!markers.length) return [];

  // 記錄下一題可能繼承的題組共用敘述
  let pendingGroup = null;
  // 檢查第 1 題前面是否就有題組敘述
  if (markers[0].index > 0) {
    const leading = splitTrailingGroupSection(mergedSource.slice(0, markers[0].index));
    if (leading.trailing) pendingGroup = parseGroupMetadata(leading.trailing);
  }

  const questions = markers.map((marker, idx) => {
    const preAns = (marker[1] || "").toUpperCase();
    const num = Number(marker[2]);
    const rawBlock = mergedSource.slice(marker.index + marker[0].length, markers[idx + 1]?.index);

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

    // 支援 (A)/(B) 括號選項（即使緊接中英文、數字或℃如「(A)200cal(B)300cal」皆可切出）以及 A. / A、 形式
    const starts = [...block.matchAll(/(?:[（(]\s*([A-E])\s*[）)]|(?:^|[\s。？?！!：:，,；;\)）\]】])([A-E])\s*[.、:：)）])\s*/g)];
    // 若同一題內出現干擾（例如題幹含 (A)），挑出從 A 開始連續遞增 A,B,C... 的最後一組有效選項序列
    let chosenStarts = starts;
    if (starts.length >= 2) {
      const aIndices = starts.map((s, i) => ((s[1] || s[2]) === "A" ? i : -1)).filter(i => i >= 0);
      for (let k = aIndices.length - 1; k >= 0; k--) {
        const seq = starts.slice(aIndices[k]);
        let len = 0;
        while (len < seq.length && len < 5 && (seq[len][1] || seq[len][2]) === LETTERS[len]) len++;
        if (len >= 2) {
          chosenStarts = seq.slice(0, len);
          break;
        }
      }
    }
    if (chosenStarts.length < 2 || chosenStarts.length > 5 || chosenStarts.some((start, i) => (start[1] || start[2]) !== LETTERS[i])) return null;

    // 計算選項標記真正開始的位置（僅在 A. / A、 形式有前導分隔字元時跳過 1 字元）
    const optPos = chosenStarts.map(s => {
      const mStr = s[0];
      const leadLen = s[1] ? 0 : (/^[A-E]/.test(mStr) ? 0 : 1);
      return { startIdx: s.index + leadLen, endIdx: s.index + mStr.length };
    });

    // 檢查選項尾端是否附有題內詳解（例如「解析：...」、「【詳解】...」）
    let explanation = "";
    const lastOptIdx = optPos.length - 1;
    const lastOptRaw = block.slice(optPos[lastOptIdx].endIdx);
    const expMatch = lastOptRaw.match(/(?:\n|\s)+(?:【?(?:詳解|解析|解題說明|說明)】?)\s*[:：]?\s*([\s\S]+)$/);
    let trimmedLastOpt = lastOptRaw.trim();
    if (expMatch && expMatch[1] && expMatch[1].trim()) {
      explanation = expMatch[1].trim().slice(0, 6000);
      trimmedLastOpt = lastOptRaw.slice(0, expMatch.index).trim();
    }

    const stem = block.slice(0, optPos[0].startIdx).trim();
    const options = optPos.map((pos, i) => i === lastOptIdx ? trimmedLastOpt : block.slice(pos.endIdx, optPos[i + 1]?.startIdx).trim());
    if (!stem || options.some(value => !value)) return null;

    const validInline = inlineAns && LETTERS.slice(0, options.length).includes(inlineAns) ? inlineAns : "";
    const q = {
      number: num,
      stem,
      options,
      optionFigures: options.map(() => ""),
      correct: validInline,
      explanation,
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

  const validQuestions = questions.filter(Boolean);
  if (!validQuestions.length || validQuestions.length > 40) return [];

  // 解析卷尾解答表（若存在）：必須用「原始題號」對應，絕不可在重編號後對應！
  const answers = new Map();
  let duplicateKeyNumbers = false;
  for (const match of key.matchAll(/(?:^|[\s:：,，、])(\d{1,2})\s*[.、:：)）]?\s*([A-E])(?=[\s,，、]|$)/g)) {
    const kNum = Number(match[1]);
    if (kNum >= 1 && kNum <= 40) {
      if (answers.has(kNum)) duplicateKeyNumbers = true;
      answers.set(kNum, match[2]);
    }
  }

  // 檢查原始題號完整性：涵蓋「切出的原題號」「markers 偵測到的原題號」「解答表的題號」
  const seenOrig = new Set();
  const duplicateOrigNums = new Set();
  for (const q of validQuestions) {
    if (seenOrig.has(q.number)) duplicateOrigNums.add(q.number);
    seenOrig.add(q.number);
  }
  const hasDuplicates = duplicateOrigNums.size > 0 || duplicateKeyNumbers;

  const markerNums = markers.map(m => Number(m[2])).filter(n => n >= 1 && n <= 40);
  const answerNums = [...answers.keys()];
  const expectedMax = Math.min(40, Math.max(
    ...seenOrig,
    ...(markerNums.length ? markerNums : [0]),
    ...(answerNums.length ? answerNums : [0])
  ));

  const missingOrigNums = [];
  if (!hasDuplicates) {
    for (let n = 1; n <= expectedMax; n++) {
      if (!seenOrig.has(n)) missingOrigNums.push(n);
    }
  }

  // 先用原始題號套用解答表（有重複題號歧義時，不以單純數字覆蓋答案，避免跨大題錯配！）
  if (!hasDuplicates && answers.size > 0) {
    for (const question of validQuestions) {
      const correct = answers.get(question.number);
      if (correct && LETTERS.slice(0, question.options.length).includes(correct)) {
        question.correct = correct;
      }
    }
  }

  // 若卷尾解答區同時附有逐題詳解，於無重複題號歧義時依原始題號補入
  if (!hasDuplicates && key) {
    const keyExps = parseExplanationText(key);
    if (keyExps.size > 0) {
      for (const question of validQuestions) {
        if (!question.explanation && keyExps.has(question.number)) {
          question.explanation = keyExps.get(question.number);
        }
      }
    }
  }

  const integrity = {
    ok: missingOrigNums.length === 0 && !hasDuplicates,
    missingOriginalNumbers: missingOrigNums,
    duplicateOriginalNumbers: [...duplicateOrigNums].sort((a, b) => a - b),
    expectedCount: expectedMax,
    parsedCount: validQuestions.length
  };

  // 保留 originalNumber 供比對，並附帶完整完整性狀態；只有在無缺號時 number 與原題號一致
  validQuestions.forEach((q, idx) => {
    q.originalNumber = q.number;
    q.number = idx + 1;
  });
  validQuestions[0].missingOriginalNumbers = missingOrigNums;
  validQuestions[0].duplicateOriginalNumbers = integrity.duplicateOriginalNumbers;
  validQuestions[0].parseIntegrity = integrity;
  return validQuestions;
}

function shuffled(items, random) {
  const result = [...items];
  for (let i = result.length - 1; i > 0; i--) {
    const j = Math.floor(random() * (i + 1));
    [result[i], result[j]] = [result[j], result[i]];
  }
  return result;
}

export function parseExplanationText(rawText) {
  const normalized = stripNoiseLines(normalizeText(rawText));
  const result = new Map();
  if (!normalized.trim()) return result;

  // 若包含「詳解／解析」總標題，從標題後開始掃描，避免誤把前面純答案表當成詳解
  const sectionIdx = normalized.search(/(?:^|\n)[ \t]*(?:【?(?:詳細解答|試題解析|各題解析|逐題詳解|詳解|解析)】?)[ \t]*(?:[:：\n]|$)/);
  const scanText = sectionIdx >= 0 ? normalized.slice(sectionIdx) : normalized;

  const markerRe = /(?:^|\n)[ \t]*(?:【[ \t]*(\d{1,2})[ \t]*】|(?:第[ \t]*)?(\d{1,2})(?!\d)[ \t]*(?:[.、)）]|[:：](?![ \t]*\d)|題))[ \t]*/g;
  const markers = [...scanText.matchAll(markerRe)].filter(m => {
    const n = Number(m[1] || m[2]);
    return n >= 1 && n <= 40;
  });

  if (!markers.length) return result;

  for (let i = 0; i < markers.length; i++) {
    const num = Number(markers[i][1] || markers[i][2]);
    const rawBody = scanText.slice(markers[i].index + markers[i][0].length, markers[i + 1]?.index);
    let cleaned = rawBody.trim();
    // 剝除開頭的「(B)」、「答案：B」、「【詳解】」、「解析：」等前綴
    cleaned = cleaned.replace(/^(?:[（(\[【][ \t]*[A-E][ \t]*[）)\]】][ \t]*|(?:參考答案|標準答案|正解|答案|解答|Ans)\s*[:：]?\s*[（(\[【]?\s*[A-E]\s*[）)\]】]?[ \t]*)+/i, "").trim();
    cleaned = cleaned.replace(/^(?:【?(?:詳解|解析|解題說明|說明)】?\s*[:：]?\s*)/, "").trim();
    // 忽略純單一答案字母或空白（例如純答案表的「1. A 2. B」）
    if (!cleaned || /^[A-E](?:\s+\d{1,2}\s*[.、:：)）]?\s*[A-E])*$/i.test(cleaned) || cleaned.length < 2) {
      continue;
    }
    // 忽略單純只有「10.0分」等標題雜訊
    if (/^(?:每題|共)?\s*\d+(?:\.\d+)?\s*分/.test(cleaned)) continue;
    if (result.has(num)) continue;
    result.set(num, cleaned.slice(0, 6000));
  }
  return result;
}

export function remapExplanationLetters(text, oldToNewMap) {
  const src = String(text || "");
  if (!src || !oldToNewMap || typeof oldToNewMap !== "object") return src;
  const entries = Object.entries(oldToNewMap).filter(([k, v]) => /^[A-E]$/.test(k) && /^[A-E]$/.test(v));
  if (!entries.length || entries.every(([k, v]) => k === v)) return src;

  const placeholderPrefix = "\uE000OMR_OPT_";
  const tokenOf = letter => `${placeholderPrefix}${letter}\uE001`;
  const replaceLetter = letter => {
    const mapped = oldToNewMap[letter];
    return mapped ? tokenOf(mapped) : letter;
  };

  // 只替換明確指涉選項代號的樣式，避免誤傷英文單字、化學元素或物理符號（如加速度 a、電流 A、面積 B）
  let out = src
    // (A) / （B） / [C] / 【D】
    .replace(/([（(\[【][ \t]*)([A-E])([ \t]*[）)\]】])/g, (_, pre, ch, post) => `${pre}${replaceLetter(ch)}${post}`)
    // 「選項 A」「選項(A)」「選 B」「答案為 C」「故選 D」「應選 E」「正解為 A」「改選 B」
    .replace(/((?:選項|選擇|故選|應選|改選|誤選|只有|答案[為是]?|正解[為是]?|正確[為是]?)\s*[（(\[【]?)([A-E])(?=[）)\]】、，。；：！!\s]|$)/g, (_, pre, ch) => `${pre}${replaceLetter(ch)}`)
    // 連續選項枚舉如「A、B」或「A與B」或「A和C」或「(A)與(B)」
    .replace(/(^|[\s，。；：、（(\[【])([A-E])([ \t]*(?:、|與|和|及)[ \t]*)([A-E])(?=[ \t]*(?:選項|皆|均|都|為|是|正確|錯誤|不符合|符合|[，。；：、）)\]】]|$))/g,
      (_, pre, ch1, sep, ch2) => `${pre}${replaceLetter(ch1)}${sep}${replaceLetter(ch2)}`);

  // 第二階段還原佔位符
  out = out.replace(/\uE000OMR_OPT_([A-E])\uE001/g, "$1");
  return out;
}

export function computeFiveStandards(scores) {
  const valid = (Array.isArray(scores) ? scores : [])
    .map(Number)
    .filter(n => Number.isFinite(n))
    .sort((a, b) => a - b);
  if (!valid.length) return null;

  const percentile = (p) => {
    if (valid.length === 1) return Math.round(valid[0] * 10) / 10;
    const pos = (valid.length - 1) * p;
    const lo = Math.floor(pos);
    const hi = Math.ceil(pos);
    const weight = pos - lo;
    const val = valid[lo] * (1 - weight) + valid[hi] * weight;
    return Math.round(val * 10) / 10;
  };

  return {
    top: percentile(0.88),     // 頂標（第 88 百分位）
    front: percentile(0.75),   // 前標（第 75 百分位）
    average: percentile(0.50), // 均標（第 50 百分位）
    back: percentile(0.25),    // 後標（第 25 百分位）
    bottom: percentile(0.12)   // 底標（第 12 百分位）
  };
}

export function shuffleQuestionsForPractice(questions, options = {}, random = Math.random) {
  const list = Array.isArray(questions) ? questions.filter(Boolean) : [];
  if (!list.length) return [];
  const doShuffleQ = options.shuffleQuestions !== false;
  const doShuffleOpt = options.shuffleOptions !== false;

  // 題組原子化：同 groupRange 或同非空 (groupLabel + groupStem) 的連續題目綁定在一起不拆散
  const groupKeyOf = q => {
    if (Array.isArray(q.groupRange) && q.groupRange.length === 2 && q.groupRange[0] && q.groupRange[1]) {
      return `range:${q.groupRange[0]}-${q.groupRange[1]}`;
    }
    const label = String(q.groupLabel || "").trim();
    const stem = String(q.groupStem || "").trim();
    if (label || stem) return `text:${label}\n${stem.slice(0, 80)}`;
    return "";
  };

  const blocks = [];
  for (const q of list) {
    const key = groupKeyOf(q);
    if (key && blocks.length && blocks[blocks.length - 1].key === key) {
      blocks[blocks.length - 1].items.push(q);
    } else {
      blocks.push({ key, items: [q] });
    }
  }

  const orderedBlocks = doShuffleQ ? shuffled(blocks, random) : blocks;
  const flattened = orderedBlocks.flatMap(b => b.items);

  return flattened.map((question, idx) => {
    const origNum = Number(question.originalNumber || question.number || idx + 1);
    const rawOpts = Array.isArray(question.options) ? [...question.options] : [];
    const rawFigs = Array.isArray(question.optionFigures)
      ? rawOpts.map((_, i) => question.optionFigures[i] || "")
      : rawOpts.map(() => "");
    // 剔除尾端完全空白且無圖的佔位選項（例如 4 選題留下的第 5 個空槽）
    let activeLen = rawOpts.length;
    while (activeLen > 0 && !String(rawOpts[activeLen - 1] || "").trim() && !rawFigs[activeLen - 1]) {
      activeLen--;
    }
    const opts = rawOpts.slice(0, activeLen);
    const figs = rawFigs.slice(0, activeLen);
    const correct = String(question.correct || "").trim();
    const locked = Boolean(question.locked) || ORDER_DEPENDENT.test(opts.join(" "));

    if (!doShuffleOpt || locked || opts.length < 2 || !/^[A-E]$/.test(correct) || !LETTERS.slice(0, opts.length).includes(correct)) {
      return {
        ...question,
        originalNumber: origNum,
        practiceNumber: idx + 1,
        options: opts,
        optionFigures: figs,
        correct,
        locked
      };
    }

    const indices = shuffled(opts.map((_, i) => i), random);
    const oldToNew = {};
    indices.forEach((oldIdx, newIdx) => {
      oldToNew[LETTERS[oldIdx]] = LETTERS[newIdx];
    });
    const newCorrect = oldToNew[correct] || correct;
    const remappedExp = question.explanation
      ? remapExplanationLetters(question.explanation, oldToNew)
      : "";

    return {
      ...question,
      originalNumber: origNum,
      practiceNumber: idx + 1,
      options: indices.map(oldIdx => opts[oldIdx]),
      optionFigures: indices.map(oldIdx => figs[oldIdx]),
      correct: newCorrect,
      explanation: remappedExp,
      optionOrderMap: oldToNew,
      locked: false
    };
  });
}

export function arrangeExam(input, target, random = Math.random) {
  const questions = [...input].sort((a, b) => a.number - b.number);
  if (!questions.length || questions.length > 40 || questions.some((question, i) => question.number !== i + 1)) {
    throw new Error("題號必須從 1 開始、連續且不重複，最多 40 題。");
  }
  for (const { number, stem, options, optionFigures = [], correct } of questions) {
    const hasValidOptions = options.length >= 2 && options.length <= 5 &&
      options.every((opt, i) => (Boolean(opt) || Boolean(optionFigures[i])) && String(opt || "").length <= 6000);
    if (!stem || stem.length > 12000 || !hasValidOptions ||
        [stem, ...options].some(value => String(value || "").includes("［待核對］"))) {
      throw new Error(`請核對第 ${number} 題的完整題幹及 2–5 個選項（每個選項須有文字或圖片）。`);
    }
    if (!correct || !LETTERS.slice(0, options.length).includes(correct)) throw new Error(`請設定第 ${number} 題的原始正解。`);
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
    const optFigSizes = Array.isArray(question.optionFigureSizes)
      ? question.options.map((_, i) => question.optionFigureSizes[i] || null)
      : null;
    if (question.locked) {
      const out = { ...question, options: [...question.options], optionFigures: optFigs };
      if (optFigSizes) out.optionFigureSizes = optFigSizes;
      return out;
    }
    const correct = positions.get(question.number);
    const from = LETTERS.indexOf(question.correct);
    const pairs = question.options.map((text, idx) => ({
      oldIndex: idx,
      text,
      figure: optFigs[idx] || "",
      size: optFigSizes ? optFigSizes[idx] : null
    }));
    const distractors = shuffled(pairs.filter((_, index) => index !== from), random);
    distractors.splice(LETTERS.indexOf(correct), 0, pairs[from]);
    const oldToNew = {};
    distractors.forEach((item, newIdx) => {
      oldToNew[LETTERS[item.oldIndex]] = LETTERS[newIdx];
    });
    const out = {
      ...question,
      options: distractors.map(item => item.text),
      optionFigures: distractors.map(item => item.figure),
      correct,
      explanation: question.explanation ? remapExplanationLetters(question.explanation, oldToNew) : (question.explanation || "")
    };
    if (optFigSizes) out.optionFigureSizes = distractors.map(item => item.size);
    return out;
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
