// 純前端零依賴 Word 舊式方程式（Equation 3.0 / MathType OLE MTEF + WMF 備援）解析模組

const OLE_MAGIC = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];
const END_OF_CHAIN = 0xfffffffe;

function toUint8(input) {
  if (!input) return null;
  if (input instanceof Uint8Array) return input;
  if (input instanceof ArrayBuffer) return new Uint8Array(input);
  if (ArrayBuffer.isView(input)) return new Uint8Array(input.buffer, input.byteOffset, input.byteLength);
  return null;
}

function readU16(bytes, off) {
  return bytes[off] | (bytes[off + 1] << 8);
}

function readI16(bytes, off) {
  const v = readU16(bytes, off);
  return v & 0x8000 ? v - 0x10000 : v;
}

function readU32(bytes, off) {
  return (bytes[off] | (bytes[off + 1] << 8) | (bytes[off + 2] << 16) | (bytes[off + 3] << 24)) >>> 0;
}

/**
 * 從 Microsoft OLE Compound Binary File（.bin）取出指定名稱的串流（預設 "Equation Native"）
 */
export function extractOleStream(input, targetName = "Equation Native") {
  const bytes = toUint8(input);
  if (!bytes || bytes.length < 512) return null;
  for (let i = 0; i < OLE_MAGIC.length; i++) {
    if (bytes[i] !== OLE_MAGIC[i]) return null;
  }

  const sectorShift = readU16(bytes, 30);
  const miniShift = readU16(bytes, 32);
  if (sectorShift < 9 || sectorShift > 12 || miniShift < 4 || miniShift > 8) return null;
  const sectorSize = 1 << sectorShift;
  const miniSize = 1 << miniShift;

  const numFatSectors = readU32(bytes, 44);
  const dirStart = readU32(bytes, 48);
  const miniCutoff = readU32(bytes, 56);
  const minifatStart = readU32(bytes, 60);
  const difatStart = readU32(bytes, 68);
  const numDifatSectors = readU32(bytes, 72);

  // 收集所有 FAT sector indices（前 109 個在 header，其餘在 DIFAT 鏈）
  const fatSectorIds = [];
  for (let i = 0; i < 109 && fatSectorIds.length < numFatSectors; i++) {
    const sid = readU32(bytes, 76 + i * 4);
    if (sid >= END_OF_CHAIN) break;
    fatSectorIds.push(sid);
  }
  let curDifat = difatStart;
  const seenDifat = new Set();
  for (let d = 0; d < numDifatSectors && curDifat < END_OF_CHAIN && !seenDifat.has(curDifat); d++) {
    seenDifat.add(curDifat);
    const off = (curDifat + 1) * sectorSize;
    if (off + sectorSize > bytes.length) break;
    const perSec = sectorSize / 4;
    for (let i = 0; i < perSec - 1 && fatSectorIds.length < numFatSectors; i++) {
      const sid = readU32(bytes, off + i * 4);
      if (sid >= END_OF_CHAIN) break;
      fatSectorIds.push(sid);
    }
    curDifat = readU32(bytes, off + (perSec - 1) * 4);
  }

  // 建立完整 FAT 表
  const fat = [];
  for (const sid of fatSectorIds) {
    const off = (sid + 1) * sectorSize;
    if (off + sectorSize > bytes.length) break;
    for (let i = 0; i < sectorSize; i += 4) fat.push(readU32(bytes, off + i));
  }

  const readChain = (startSid) => {
    const chunks = [];
    let total = 0;
    let cur = startSid;
    const seen = new Set();
    while (cur < END_OF_CHAIN && !seen.has(cur)) {
      seen.add(cur);
      const off = (cur + 1) * sectorSize;
      if (off + sectorSize > bytes.length) break;
      chunks.push(bytes.subarray(off, off + sectorSize));
      total += sectorSize;
      cur = cur < fat.length ? fat[cur] : 0xffffffff;
    }
    const out = new Uint8Array(total);
    let pos = 0;
    for (const c of chunks) {
      out.set(c, pos);
      pos += c.length;
    }
    return out;
  };

  const dirBytes = readChain(dirStart);
  let rootStart = 0xffffffff;
  let rootSize = 0;
  let targetStart = 0xffffffff;
  let targetSize = 0;

  for (let off = 0; off + 128 <= dirBytes.length; off += 128) {
    const nameLen = readU16(dirBytes, off + 64);
    if (nameLen < 2 || nameLen > 64) continue;
    let name = "";
    for (let i = 0; i < nameLen - 2; i += 2) {
      name += String.fromCharCode(readU16(dirBytes, off + i));
    }
    const entryType = dirBytes[off + 66];
    const startSec = readU32(dirBytes, off + 116);
    const streamLen = readU32(dirBytes, off + 120);
    if (entryType === 5) {
      rootStart = startSec;
      rootSize = streamLen;
    } else if (entryType === 2 && name === targetName) {
      targetStart = startSec;
      targetSize = streamLen;
    }
  }

  if (targetStart >= END_OF_CHAIN || targetSize === 0) return null;

  if (targetSize < miniCutoff && rootStart < END_OF_CHAIN) {
    const miniStream = readChain(rootStart).subarray(0, rootSize);
    const miniFatBytes = minifatStart < END_OF_CHAIN ? readChain(minifatStart) : new Uint8Array(0);
    const miniFat = [];
    for (let i = 0; i + 4 <= miniFatBytes.length; i += 4) miniFat.push(readU32(miniFatBytes, i));
    const out = new Uint8Array(targetSize);
    let pos = 0;
    let cur = targetStart;
    const seen = new Set();
    while (cur < END_OF_CHAIN && !seen.has(cur) && pos < targetSize) {
      seen.add(cur);
      const off = cur * miniSize;
      if (off >= miniStream.length) break;
      const take = Math.min(miniSize, targetSize - pos, miniStream.length - off);
      out.set(miniStream.subarray(off, off + take), pos);
      pos += take;
      cur = cur < miniFat.length ? miniFat[cur] : 0xffffffff;
    }
    return out.subarray(0, pos);
  }

  return readChain(targetStart).subarray(0, targetSize);
}

// 簡單括號包覆判斷：運算式含 +-×÷=/ 且未被外層括號完整包住時加括號
function isWrappedInParens(str) {
  if (!str.startsWith("(") || !str.endsWith(")")) return false;
  let depth = 0;
  for (let i = 0; i < str.length; i++) {
    if (str[i] === "(") depth++;
    else if (str[i] === ")") {
      depth--;
      if (depth === 0 && i < str.length - 1) return false;
    }
  }
  return depth === 0;
}

function wrapIfComplex(expr) {
  const s = String(expr || "").trim();
  if (!s) return "";
  if (/[+\-−×÷=/]/.test(s) && !isWrappedInParens(s)) return `(${s})`;
  return s;
}

// MTEF v3 圍欄對應（selector 0x00 ~ 0x0c）
const V3_FENCES = {
  0x00: ["⟨", "⟩"],
  0x01: ["(", ")"],
  0x02: ["{", "}"],
  0x03: ["[", "]"],
  0x04: ["|", "|"],
  0x05: ["‖", "‖"],
  0x06: ["⌊", "⌋"],
  0x07: ["⌈", "⌉"],
  0x08: ["⟦", "⟧"]
};

// MTEF v5 圍欄對應（selector 0x00 ~ 0x08）
const V5_FENCES = V3_FENCES;

function formatFraction(num, den) {
  const n = String(num || "").trim();
  const d = String(den || "").trim();
  if (!n && !d) return "";
  return `${wrapIfComplex(n)}/${wrapIfComplex(d)}`;
}

function formatSubSup(sub, sup) {
  const s = String(sub || "").trim();
  const p = String(sup || "").trim();
  let out = "";
  if (s) out += s;
  if (p) out += /[+\-−×÷=/\s]/.test(p) && !isWrappedInParens(p) ? `^(${p})` : `^${p}`;
  return out;
}

function parseMtefStream(bytes) {
  if (!bytes || bytes.length < 6) return "";
  const version = bytes[0];
  if (version !== 3 && version !== 5) return "";

  let p = 5; // skip mtefVer, platform, product, prodVer, prodSubVer
  const isV5 = version === 5;
  if (isV5) {
    // appKey (NUL-terminated ASCII string) + eqnOptions (1 byte)
    while (p < bytes.length && bytes[p] !== 0) p++;
    p += 2; // skip NUL + eqnOptions
  }

  const readByte = () => (p < bytes.length ? bytes[p++] : 0);
  const skipNudge = (opts) => {
    if (!(opts & 0x08 && !isV5) && !(opts & 0x08 && isV5)) return;
  };
  // 注意：MTEF 旗標定義
  // v3 & v5 通用：tag 低 4 bits 為 type，高 4 bits 為 flags：
  // 0x80 = xfNUDGE (先讀 2 bytes；若兩者皆為 0x80 則再讀 4 bytes int16 dx, int16 dy)
  // LINE: 0x10 = xfNULL（無子記錄與 END）, 0x20 = xfLSPACE (skip 2), 0x40 = xfRULER (skip ruler)
  // CHAR: 0x20 = xfEMBELL (skip embell list until 0) ; v5 0x01/0x02/0x04 encoding flags
  // 實測確認 MTEF v3 CHAR 0x12 (0x02 | 0x10) 的 0x10 為 xfAUTO，無額外 byte

  const readNudge = () => {
    if (p + 1 >= bytes.length) return;
    const dx = bytes[p++];
    const dy = bytes[p++];
    if (dx === 0x80 && dy === 0x80) p = Math.min(bytes.length, p + 4);
  };

  const skipRuler = () => {
    const nStops = readByte();
    // 每個 tab stop：1 byte type + 2 bytes offset
    p = Math.min(bytes.length, p + nStops * 3);
  };

  const skipEmbellList = () => {
    let guard = 0;
    while (p < bytes.length && guard++ < 64) {
      const rec = readByte();
      if (rec === 0) break;
      const eType = rec & 0x0f;
      if (eType === 6) {
        if (rec & 0x80) readNudge();
        readByte(); // embell type
      }
    }
  };

  const skipControlRecord = (rec) => {
    const tag = rec & 0x0f;
    const hasNudge = Boolean(rec & 0x80);
    if (tag === 6) { // EMBELL
      if (hasNudge) readNudge();
      readByte();
    } else if (tag === 7) { // RULER
      skipRuler();
    } else if (tag === 8) { // FONT_STYLE_DEF (v5) / FONT_DEF
      if (isV5) {
        readByte(); // enc_def_index
        while (p < bytes.length && bytes[p++] !== 0) { /* skip font name */ }
      } else {
        readByte();
        readByte();
      }
    } else if (tag === 9) { // SIZE
      const lsize = readByte();
      if (lsize === 101) {
        p += 2; // 16-bit explicit point size
      } else if (lsize === 100) {
        p += 2; // dsize
      }
    } else if (tag === 15) { // COLOR
      readByte();
    } else if (tag === 16) { // COLOR_DEF (v5)
      const opts = readByte();
      if (opts & 0x01) p += 8; // CMYK
      else p += 6; // RGB
      if (opts & 0x04) {
        while (p < bytes.length && bytes[p++] !== 0) { /* color name */ }
      }
    } else if (tag === 17) { // FONT_DEF (v5)
      readByte(); // enc_def_index
      while (p < bytes.length && bytes[p++] !== 0) { /* font name */ }
    } else if (tag === 18) { // EQN_PREFS (v5)
      readByte(); // options
      for (let k = 0; k < 2; k++) {
        const cnt = readByte();
        let nibbles = 0;
        while (nibbles < cnt && p < bytes.length) {
          const b = readByte();
          const hi = (b >> 4) & 0x0f;
          const lo = b & 0x0f;
          if (hi === 0x0f || lo === 0x0f) { nibbles++; continue; }
          nibbles++;
        }
      }
    } else if (tag === 19) { // ENCODING_DEF (v5)
      while (p < bytes.length && bytes[p++] !== 0) { /* name */ }
    }
    // tag 10..14 (FULL, SUB, SUB2, SYM, SUBSYM) 僅 1 byte，無額外資料
    void skipNudge;
  };

  const readChar = (rec) => {
    const opts = isV5 ? readByte() : (rec >> 4) & 0x0f;
    if (isV5) {
      if (opts & 0x08) readNudge(); // xfLMOVE
    } else if (rec & 0x80) {
      readNudge();
    }
    const typeface = readByte();
    let ch = "";
    if (!isV5) {
      const code = p + 1 < bytes.length ? readU16(bytes, p) : 0;
      p = Math.min(bytes.length, p + 2);
      if (code > 0 && code !== 0xef00) {
        // 忽略 private use 空白對位字元
        if (code < 0xe000 || code > 0xf8ff) ch = String.fromCharCode(code);
      }
      if (rec & 0x20) skipEmbellList();
    } else {
      const noMtCode = Boolean(opts & 0x04);
      const hasChar8 = Boolean(opts & 0x10);
      const hasChar16 = Boolean(opts & 0x20);
      let mtcode = 0;
      if (!noMtCode && p + 1 < bytes.length) {
        mtcode = readU16(bytes, p);
        p += 2;
      }
      if (hasChar8) p = Math.min(bytes.length, p + 1);
      if (hasChar16) p = Math.min(bytes.length, p + 2);
      if (mtcode > 0 && (mtcode < 0xe000 || mtcode > 0xf8ff)) ch = String.fromCharCode(mtcode);
      if (opts & 0x02) skipEmbellList(); // xfEMBELL in v5
    }
    void typeface;
    return ch;
  };

  const readLineBody = (rec) => {
    const opts = isV5 ? readByte() : 0;
    const isNull = isV5 ? Boolean(opts & 0x01) : Boolean(rec & 0x10);
    if (isV5) {
      if (opts & 0x08) readNudge();
      if (opts & 0x04) p = Math.min(bytes.length, p + 2); // LSPACE
      if (opts & 0x02) skipRuler();
    } else {
      if (rec & 0x80) readNudge();
      if (rec & 0x20) p = Math.min(bytes.length, p + 2);
      if (rec & 0x40) skipRuler();
    }
    if (isNull) return "";
    return readObjectList();
  };

  const readTmpl = (rec) => {
    const opts = isV5 ? readByte() : 0;
    if (isV5) {
      if (opts & 0x08) readNudge();
    } else if (rec & 0x80) {
      readNudge();
    }
    const selector = readByte();
    let variation = readByte();
    if (isV5 && (variation & 0x80)) {
      variation = (variation & 0x7f) | (readByte() << 8);
    }
    readByte(); // tmplOptions

    const slots = [];
    let guard = 0;
    while (p < bytes.length && guard++ < 64) {
      const subRec = readByte();
      if (subRec === 0) break;
      const subTag = subRec & 0x0f;
      if (subTag === 1) {
        slots.push(readLineBody(subRec));
      } else if (subTag === 2) {
        slots.push(readChar(subRec));
      } else if (subTag === 3) {
        slots.push(readTmpl(subRec));
      } else if (subTag === 4 || subTag === 5) {
        // 內嵌 PILE / MATRIX：簡化串接
        slots.push(readPileOrMatrix(subRec));
      } else {
        skipControlRecord(subRec);
      }
    }

    if (!isV5) {
      // MTEF v3 selectors
      if (selector === 0x0e) return formatFraction(slots[0], slots[1]); // tmFRACT
      if (selector === 0x0f) return formatSubSup(slots[0], slots[1]); // tmSUBSUP / tmSUB / tmSUP
      if (selector === 0x0d) { // tmROOT
        const rad = (slots[0] || "").trim();
        const idx = (slots[1] || "").trim();
        return idx ? `${idx}√(${rad})` : `√(${rad})`;
      }
      if (V3_FENCES[selector]) {
        const [l, r] = V3_FENCES[selector];
        return `${l}${slots.filter(Boolean).join("")}${r}`;
      }
    } else {
      // MTEF v5 selectors
      if (selector === 0x0b) return formatFraction(slots[0], slots[1]); // tmFRACT
      if (selector === 0x0a) { // tmROOT
        const rad = (slots[0] || "").trim();
        const idx = (slots[1] || "").trim();
        return idx ? `${idx}√(${rad})` : `√(${rad})`;
      }
      if (selector === 0x1b) return formatSubSup(slots[0], ""); // tmSUB
      if (selector === 0x1c) return formatSubSup("", slots[0]); // tmSUP
      if (selector === 0x1d) return formatSubSup(slots[0], slots[1]); // tmSUBSUP
      if (V5_FENCES[selector]) {
        const [l, r] = V5_FENCES[selector];
        return `${l}${slots.filter(Boolean).join("")}${r}`;
      }
    }
    return slots.filter(Boolean).join("");
  };

  const readPileOrMatrix = (rec) => {
    const tag = rec & 0x0f;
    const opts = isV5 ? readByte() : 0;
    if (isV5) {
      if (opts & 0x08) readNudge();
    } else if (rec & 0x80) {
      readNudge();
    }
    if (tag === 4) { // PILE
      readByte(); // halign
      readByte(); // valign
    } else { // MATRIX
      readByte(); // valign
      readByte(); // h_just
      readByte(); // v_just
      const rows = readByte();
      const cols = readByte();
      p = Math.min(bytes.length, p + Math.ceil((rows + 1) / 4) + Math.ceil((cols + 1) / 4));
    }
    const items = [];
    let guard = 0;
    while (p < bytes.length && guard++ < 128) {
      const subRec = readByte();
      if (subRec === 0) break;
      const subTag = subRec & 0x0f;
      if (subTag === 1) items.push(readLineBody(subRec));
      else if (subTag === 2) items.push(readChar(subRec));
      else if (subTag === 3) items.push(readTmpl(subRec));
      else skipControlRecord(subRec);
    }
    return items.filter(Boolean).join(" ");
  };

  const readObjectList = () => {
    let out = "";
    let guard = 0;
    while (p < bytes.length && guard++ < 512) {
      const rec = readByte();
      if (rec === 0) break;
      const tag = rec & 0x0f;
      if (tag === 1) {
        out += readLineBody(rec);
      } else if (tag === 2) {
        out += readChar(rec);
      } else if (tag === 3) {
        out += readTmpl(rec);
      } else if (tag === 4 || tag === 5) {
        out += readPileOrMatrix(rec);
      } else {
        skipControlRecord(rec);
      }
    }
    return out;
  };

  return readObjectList().replace(/\0/g, "").replace(/[ \t]+/g, " ").trim();
}

/**
 * 解析 Word 舊式方程式 OLE 物件（.bin），回傳純文字公式（如 "1/3"、"M甲/M乙"），無法解析回傳 ""
 */
export function decodeOleEquation(oleInput) {
  try {
    const eqNative = extractOleStream(oleInput, "Equation Native");
    if (!eqNative || eqNative.length < 8) return "";
    const cbHdr = readU32(eqNative, 0);
    if (cbHdr < 4 || cbHdr >= eqNative.length) return "";
    return parseMtefStream(eqNative.subarray(cbHdr));
  } catch {
    return "";
  }
}

/**
 * WMF 備援解析器：從 Equation 3.0 的 .wmf 預覽圖讀取文字與水平分數線，還原如 "1/3"
 */
export function decodeWmfEquation(wmfInput) {
  try {
    const bytes = toUint8(wmfInput);
    if (!bytes || bytes.length < 22) return "";
    let off = 0;
    // Aldus Placeable WMF header (22 bytes)
    if (bytes[0] === 0xd7 && bytes[1] === 0xcd && bytes[2] === 0xc6 && bytes[3] === 0x9a) {
      off = 22;
    }
    if (off + 18 > bytes.length) return "";
    const hdrWords = readU16(bytes, off + 2);
    off += hdrWords * 2;

    const texts = [];
    const hLines = [];
    let curX = 0;
    let curY = 0;
    let guard = 0;

    while (off + 6 <= bytes.length && guard++ < 2000) {
      const recWords = readU32(bytes, off);
      const fn = readU16(bytes, off + 4);
      if (recWords < 3 || fn === 0) break;
      const recBytes = recWords * 2;
      if (off + recBytes > bytes.length) break;

      if (fn === 0x0214 && recBytes >= 10) { // META_MOVETO (y, x)
        curY = readI16(bytes, off + 6);
        curX = readI16(bytes, off + 8);
      } else if (fn === 0x0213 && recBytes >= 10) { // META_LINETO (y, x)
        const ny = readI16(bytes, off + 6);
        const nx = readI16(bytes, off + 8);
        if (Math.abs(ny - curY) <= 4 && Math.abs(nx - curX) > 20) {
          hLines.push({ y: (ny + curY) / 2, minX: Math.min(curX, nx), maxX: Math.max(curX, nx) });
        }
        curX = nx;
        curY = ny;
      } else if (fn === 0x0a32 && recBytes >= 14) { // META_EXTTEXTOUT
        const y = readI16(bytes, off + 6);
        const x = readI16(bytes, off + 8);
        const count = readU16(bytes, off + 10);
        const opts = readU16(bytes, off + 12);
        let strOff = off + 14;
        if (opts & 0x0006) strOff += 8; // optional clip/opaque rect
        if (count > 0 && strOff + count <= off + recBytes) {
          let s = "";
          for (let i = 0; i < count; i++) {
            const b = bytes[strOff + i];
            if (b >= 0x20 && b <= 0x7e) s += String.fromCharCode(b);
          }
          if (s.trim()) texts.push({ x, y, text: s.trim() });
        }
      } else if (fn === 0x0521 && recBytes >= 12) { // META_TEXTOUT
        const count = readU16(bytes, off + 6);
        const strOff = off + 8;
        const padded = count + (count % 2);
        if (count > 0 && strOff + padded + 4 <= off + recBytes) {
          let s = "";
          for (let i = 0; i < count; i++) {
            const b = bytes[strOff + i];
            if (b >= 0x20 && b <= 0x7e) s += String.fromCharCode(b);
          }
          const y = readI16(bytes, strOff + padded);
          const x = readI16(bytes, strOff + padded + 2);
          if (s.trim()) texts.push({ x, y, text: s.trim() });
        }
      }
      off += recBytes;
    }

    if (!texts.length) return "";
    if (hLines.length === 1) {
      const bar = hLines[0];
      const above = texts.filter(t => t.y < bar.y).sort((a, b) => a.x - b.x).map(t => t.text).join("");
      const below = texts.filter(t => t.y >= bar.y).sort((a, b) => a.x - b.x).map(t => t.text).join("");
      if (above && below) return formatFraction(above, below);
    }
    return texts
      .sort((a, b) => (Math.abs(a.y - b.y) > 20 ? a.y - b.y : a.x - b.x))
      .map(t => t.text)
      .join("")
      .trim();
  } catch {
    return "";
  }
}
