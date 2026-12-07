// =========================================================================
// GAS 內嵌式 OMR 極速讀卡模組 (v4.0) - 後端服務 (ScannerService.gs)
// 負責提供班級分頁與名冊清單、批次矩陣寫入整班讀卡成績與統計備份紀錄
// =========================================================================

/**
 * 取得讀卡模組初始化資料：
 * 回傳所有班級成績分頁名稱、是否為導師總表、預設評量類型與學生座號名冊（供缺號提醒與顯示姓名）
 * @returns {Object} { sheets: Array, defaultDate: string, webAppUrl: string }
 */
function getScannerInitData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheets = ss.getSheets();
  const excludedNames = new Set([
    "成績統計",
    "System_Settings",
    "批次個人成績報表區間設定",
    "科目個人成績報表區間設定",
    "科任跨班分析總表",
    "導師班成績統計表",
    "系統操作說明與格式範本",
    "系統操作說明與範本",
    "Teacher_List",
    "教師名冊",
    "教師名單",
    "[統計摘要]",
    "[解答庫]",
    "[讀卡統計紀錄]",
    "讀卡統計紀錄"
  ]);

  const sheetList = [];

  sheets.forEach(sh => {
    const sName = sh.getName().trim();
    if (
      excludedNames.has(sName) ||
      sName.endsWith("_總成績") ||
      sName.endsWith("_總成績報表") ||
      sName.endsWith("_區間成績單") ||
      (sName.startsWith("[") && sName.endsWith("]"))
    ) {
      return;
    }

    const isMainSheet = isHomeroomSheetName(sName);
    const seatColIdx = isMainSheet ? 2 : 1;
    const nameColIdx = isMainSheet ? 3 : 2;
    const studentEndRow = getStudentEndRow(sh, seatColIdx, nameColIdx);
    const totalCount = Math.max(0, studentEndRow - 3);

    if (totalCount <= 0 && !isMainSheet) {
      return;
    }

    const students = [];
    if (totalCount > 0) {
      const rows = sh.getRange(4, seatColIdx, totalCount, 2).getDisplayValues();
      rows.forEach(r => {
        const seat = parseInt(String(r[0] || "").trim(), 10);
        const name = String(r[1] || "").trim();
        if (!isNaN(seat) && seat > 0) {
          students.push({ seat: seat, name: name || `座號${seat}` });
        }
      });
      students.sort((a, b) => a.seat - b.seat);
    }

    let className = "";
    let subject = "";
    if (isMainSheet) {
      className = normalizeClassName(String(sh.getRange("A1").getValue() || "").trim()) || "本班";
    } else {
      const info = parseSubjectSheetInfo(sName);
      if (info) {
        className = (info.className === info.grade) ? info.grade : `${info.grade}${info.className}`;
        subject = info.subject || "";
      } else {
        className = sName.substring(0, 3);
        subject = sName.substring(3);
      }
    }

    const evalTypes = [];
    const lastCol = sh.getLastColumn();
    if (!isMainSheet && lastCol >= 3) {
      const seen = new Set();
      sh.getRange(1, 3, 1, lastCol - 2).getDisplayValues()[0].forEach(cell => {
        const t = String(cell || "").trim();
        if (t && !seen.has(t)) {
          seen.add(t);
          evalTypes.push(t);
        }
      });
    }

    sheetList.push({
      sheetName: sName,
      displayName: isMainSheet ? `導師成績總表 (${className})` : sName,
      isMainSheet: isMainSheet,
      className: className,
      subject: subject,
      evalTypes: evalTypes,
      students: students
    });
  });

  let webAppUrl = "";
  try {
    webAppUrl = ScriptApp.getService().getUrl() || "";
  } catch (e) {}

  return {
    success: true,
    sheets: sheetList,
    defaultDate: Utilities.formatDate(new Date(), "GMT+8", "yyyy-MM-dd"),
    webAppUrl: webAppUrl
  };
}

/**
 * 單次批次矩陣寫入整班 OMR 讀卡成績，並寫入統計摘要備份至 [讀卡統計紀錄]
 * 完全相容本系統 3 列純文字表頭架構（第1列：類型/科目、第2列：測驗名稱/範圍、第3列：日期、第4列起：學生資料）
 * @param {Object} payload
 *   {
 *     targetTab: string,
 *     examName: string,
 *     evalType?: string,
 *     subject?: string,
 *     examDate?: string,
 *     scoringRules?: Array<{start, end, points}>,
 *     answerKey?: Object,
 *     records: Array<{grade, classNo, seatNo, studentKey, totalScore, answers, wrongQuestions, warnings, timestamp}>,
 *     summary?: {count, average, max, min, passRate, topWrong?: Array<{q, rate, topChoice}>}
 *   }
 * @returns {Object} { success: true, writtenCount, appendedSeats, colLetter, targetCol, isOverwrite, stats }
 */
function batchSaveClassScores(payload) {
  if (!payload || !payload.targetTab) {
    throw new Error("未指定寫入目標班級分頁 (targetTab)！");
  }
  const examName = String(payload.examName || "").trim();
  if (!examName) {
    throw new Error("請輸入測驗名稱 (examName)！");
  }
  const records = Array.isArray(payload.records) ? payload.records : [];
  if (records.length === 0) {
    throw new Error("目前沒有可上傳的讀卡成績紀錄！");
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const targetSheet = ss.getSheetByName(String(payload.targetTab).trim());
  if (!targetSheet) {
    throw new Error(`找不到班級分頁 [${payload.targetTab}]！`);
  }

  const sheetName = targetSheet.getName();
  const isMainSheet = isHomeroomSheetName(sheetName);
  const seatColIdx = isMainSheet ? 2 : 1;
  const nameColIdx = isMainSheet ? 3 : 2;
  const firstScoreCol = isMainSheet ? 4 : 3;

  const evalType = String(payload.evalType || "小考").trim() || "小考";
  const subjectVal = String(payload.subject || "").trim();
  const row1Val = isMainSheet
    ? (subjectVal || evalType || "測驗")
    : evalType;
  const examDate = String(payload.examDate || Utilities.formatDate(new Date(), "GMT+8", "yyyy-MM-dd")).trim();

  // 1. 尋找是否已存在相同測驗名稱的欄位（第2列比對 examName，或第1列直接等於 examName）；無則於最右欄新增
  const lastCol = targetSheet.getLastColumn();
  let targetCol = -1;
  let isOverwrite = false;

  if (lastCol >= firstScoreCol) {
    const numCols = lastCol - firstScoreCol + 1;
    const headerRows = targetSheet.getRange(1, firstScoreCol, 2, numCols).getDisplayValues();
    for (let c = 0; c < numCols; c++) {
      const h1 = String(headerRows[0][c] || "").trim();
      const h2 = String(headerRows[1][c] || "").trim();
      if (h2 === examName && (!isMainSheet || !subjectVal || h1 === row1Val)) {
        targetCol = firstScoreCol + c;
        isOverwrite = true;
        break;
      }
      if (!h2 && h1 === examName) {
        targetCol = firstScoreCol + c;
        isOverwrite = true;
        break;
      }
    }
  }

  if (targetCol === -1) {
    targetCol = lastCol < firstScoreCol ? firstScoreCol : lastCol + 1;
  }

  // 寫入 3 列純文字表頭（強制 @ 格式避免如 3-1 轉成日期）
  targetSheet.getRange(1, targetCol).setNumberFormat("@").setValue(row1Val).setFontWeight("bold").setHorizontalAlignment("center");
  targetSheet.getRange(2, targetCol).setNumberFormat("@").setValue(examName).setHorizontalAlignment("center");
  targetSheet.getRange(3, targetCol).setNumberFormat("@").setValue(examDate).setHorizontalAlignment("center");

  // 2. 建立座號 -> 分數映射表
  const scoreMap = new Map();
  const validScores = [];
  records.forEach(rec => {
    const rawSeat = rec.seatNo !== undefined && rec.seatNo !== null && String(rec.seatNo).trim() !== ""
      ? rec.seatNo
      : rec.studentKey;
    const seatNum = parseInt(String(rawSeat || "").trim(), 10);
    const sc = Number(rec.totalScore);
    if (!isNaN(seatNum) && seatNum > 0 && !isNaN(sc)) {
      const rounded = Math.round(sc * 10) / 10;
      scoreMap.set(seatNum, rounded);
      validScores.push(rounded);
    }
  });

  if (scoreMap.size === 0) {
    throw new Error("沒有有效的座號與分數可寫入，請檢查掃描資料！");
  }

  // 3. 讀取現有學生名冊並組裝單次 setValues() 矩陣
  const studentEndRow = getStudentEndRow(targetSheet, seatColIdx, nameColIdx);
  const existingStudentCount = Math.max(0, studentEndRow - 3);
  const matchedSeats = new Set();
  let writtenCount = 0;

  if (existingStudentCount > 0) {
    const seatVals = targetSheet.getRange(4, seatColIdx, existingStudentCount, 1).getValues();
    const existingColVals = isOverwrite
      ? targetSheet.getRange(4, targetCol, existingStudentCount, 1).getValues()
      : null;

    const colMatrix = seatVals.map((row, idx) => {
      const seatNum = parseInt(row[0], 10);
      if (!isNaN(seatNum) && scoreMap.has(seatNum)) {
        matchedSeats.add(seatNum);
        writtenCount++;
        return [scoreMap.get(seatNum)];
      }
      return [existingColVals ? existingColVals[idx][0] : ""];
    });

    targetSheet.getRange(4, targetCol, colMatrix.length, 1)
      .setValues(colMatrix)
      .setHorizontalAlignment("center");
  }

  // 若有座號不在現有名冊中，補上於學生區末列（若下方已有統計列則先插入空列避免覆蓋統計）
  const unmatchedSeats = Array.from(scoreMap.keys())
    .filter(s => !matchedSeats.has(s))
    .sort((a, b) => a - b);

  const appendedSeats = [];
  if (unmatchedSeats.length > 0) {
    const insertStartRow = Math.max(4, studentEndRow + 1);
    const currentLastRow = targetSheet.getLastRow();
    if (currentLastRow >= insertStartRow) {
      targetSheet.insertRowsBefore(insertStartRow, unmatchedSeats.length);
    }

    const metaMatrix = unmatchedSeats.map(s => isMainSheet ? ["", s, `座號${s}`] : [s, `座號${s}`]);
    const scoreMatrix = unmatchedSeats.map(s => [scoreMap.get(s)]);

    targetSheet.getRange(insertStartRow, 1, unmatchedSeats.length, isMainSheet ? 3 : 2)
      .setValues(metaMatrix)
      .setHorizontalAlignment("center");
    targetSheet.getRange(insertStartRow, targetCol, unmatchedSeats.length, 1)
      .setValues(scoreMatrix)
      .setHorizontalAlignment("center");

    writtenCount += unmatchedSeats.length;
    unmatchedSeats.forEach(s => appendedSeats.push(s));
  }

  // 4. 靜默重算該分頁底部統計公式
  try {
    generateCurrentSubjectStats(true);
  } catch (statErr) {
    Logger.log("OMR 寫入後更新底部統計異常: " + statErr.message);
  }

  // 5. 統計摘要備份寫入 [讀卡統計紀錄] 分頁
  const computedStats = computeBriefScoreStats(validScores);
  const summaryObj = payload.summary || {};
  const topWrongArr = Array.isArray(summaryObj.topWrong) ? summaryObj.topWrong : [];
  const topWrongText = topWrongArr.length > 0
    ? topWrongArr.slice(0, 5).map(item => `第${item.q}題(${item.rate}%${item.topChoice ? ",誤選" + item.topChoice : ""})`).join("、")
    : "無";

  try {
    const logSheetName = "[讀卡統計紀錄]";
    let logSheet = ss.getSheetByName(logSheetName);
    if (!logSheet) {
      logSheet = ss.insertSheet(logSheetName);
      logSheet.getRange(1, 1, 1, 10)
        .setValues([["寫入時間", "測驗日期", "班級分頁", "評量類型/科目", "測驗名稱", "掃描人數", "班級平均", "最高分", "最低分", "及格率(%) / 前5大錯題"]])
        .setBackground("#1e293b")
        .setFontColor("#ffffff")
        .setFontWeight("bold")
        .setHorizontalAlignment("center");
      logSheet.setFrozenRows(1);
    }

    const nowStr = Utilities.formatDate(new Date(), "GMT+8", "yyyy-MM-dd HH:mm:ss");
    const avgVal = summaryObj.average !== undefined ? summaryObj.average : computedStats.avg;
    const maxVal = summaryObj.max !== undefined ? summaryObj.max : computedStats.max;
    const minVal = summaryObj.min !== undefined ? summaryObj.min : computedStats.min;
    const passVal = summaryObj.passRate !== undefined ? summaryObj.passRate : computedStats.passRate;
    const cntVal = summaryObj.count !== undefined ? summaryObj.count : validScores.length;

    logSheet.appendRow([
      nowStr,
      examDate,
      sheetName,
      row1Val,
      examName,
      cntVal,
      avgVal,
      maxVal,
      minVal,
      `${passVal}% ｜ ${topWrongText}`
    ]);
  } catch (logErr) {
    Logger.log("寫入 [讀卡統計紀錄] 失敗: " + logErr.message);
  }

  return {
    success: true,
    sheetName: sheetName,
    targetCol: targetCol,
    colLetter: getColLetter(targetCol),
    isOverwrite: isOverwrite,
    writtenCount: writtenCount,
    appendedSeats: appendedSeats,
    stats: computedStats
  };
}
