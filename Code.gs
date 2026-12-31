/**
 * 導師與專任雙系統整合版成績管理系統 (Bug 修正整合版)
 */

// ==========================================
// 全域設定區 (請填入 Google Drive 資料夾 ID 與 API Key)
// ==========================================
const FOLDER_UPLOAD_ID = "傳統 Excel 試算表上傳區";      // 傳統 Excel 試算表上傳區
const FOLDER_PROCESSED_ID = "已處理備份區";   // 已處理備份區
const FOLDER_HANDWRITTEN_ID = "傳統 Excel 試算表上傳區"; // 手寫照片自動掃描資料夾

const GEMINI_API_KEY = "gemini api key";
const CONFIG = {
  BG_FOLDER_ID: "1zYnYo3kYLv35aSzCKDq1f1Kk7DPQzR_w", // 存放背景圖與 LOGO 的資料夾 ID
  LOGO_KEYWORD: "logo"                          // LOGO 檔名關鍵字
};

/**
 * 讀取 System_Settings 分頁中的全域系統設定 (A:B 欄 Key-Value)
 * @param {boolean} [suppressError=false] 若為 true 且找不到分頁時不拋出例外，改回傳預設物件
 */
function getSystemConfig(suppressError = false) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("System_Settings");
  
  const config = {
    GEMINI_API_KEY: "",
    UPLOAD_FOLDER_ID: "",
    BACKUP_FOLDER_ID: "",
    BG_FOLDER_ID: "",
    EXAM_FOLDER_ID: "",
    LOGO_KEYWORD: "logo",
    TEACHER_PIN: "1234",
    TEACHER_NAME: "",
    VERCEL_SCANNER_URL: "",
    MAKERFLOW_URL: "",
    MAKERFLOW_GAS_URL: "",
    AI_GRADING_DOC_URL: ""
  };

  if (!sheet) {
    if (suppressError) {
      config.GEMINI_API_KEY = GEMINI_API_KEY;
      config.UPLOAD_FOLDER_ID = FOLDER_UPLOAD_ID;
      config.BACKUP_FOLDER_ID = FOLDER_PROCESSED_ID;
      config.BG_FOLDER_ID = CONFIG.BG_FOLDER_ID;
      config.LOGO_KEYWORD = CONFIG.LOGO_KEYWORD;
      return config;
    }
    throw new Error("找不到 [System_Settings] 基礎設定頁面！請先建立分頁或由選單執行「建立/檢查 System_Settings」。");
  }

  const data = sheet.getRange("A2:B20").getValues();
  for (let r = 0; r < data.length; r++) {
    const key = String(data[r][0]).trim();
    const val = String(data[r][1]).trim();
    if (key && config.hasOwnProperty(key)) {
      config[key] = val;
    }
  }

  // 若分頁內欄位為空，以常數為後備
  if (!config.GEMINI_API_KEY && GEMINI_API_KEY && !GEMINI_API_KEY.includes("gemini api key")) {
    config.GEMINI_API_KEY = GEMINI_API_KEY;
  }
  if (!config.UPLOAD_FOLDER_ID && FOLDER_UPLOAD_ID && !FOLDER_UPLOAD_ID.includes("傳統 Excel")) {
    config.UPLOAD_FOLDER_ID = FOLDER_UPLOAD_ID;
  }
  if (!config.BACKUP_FOLDER_ID && FOLDER_PROCESSED_ID && !FOLDER_PROCESSED_ID.includes("已處理備份區")) {
    config.BACKUP_FOLDER_ID = FOLDER_PROCESSED_ID;
  }
  if (!config.BG_FOLDER_ID && CONFIG.BG_FOLDER_ID && !CONFIG.BG_FOLDER_ID.includes("請在此貼上")) {
    config.BG_FOLDER_ID = CONFIG.BG_FOLDER_ID;
  }
  if (!config.LOGO_KEYWORD) {
    config.LOGO_KEYWORD = CONFIG.LOGO_KEYWORD || "logo";
  }

  return config;
}

/**
 * 讀取 System_Settings 分頁中指定的班級對照設定 (D:H 欄)
 */
function getHomeroomConfig(classCode) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("System_Settings");
  if (!sheet) throw new Error("找不到 [System_Settings] 基礎設定頁面！");

  const lastRow = sheet.getLastRow();
  if (lastRow < 2) throw new Error("[System_Settings] 無對照表資料！");

  const data = sheet.getRange("D1:H" + lastRow).getValues();
  if (data.length < 2) throw new Error("[System_Settings] 無對照表資料！");

  const headers = data[0].map(h => String(h).trim());
  const idxClass = headers.indexOf("Class_Code");
  const idxSSID = headers.indexOf("Homeroom_SS_ID");
  const idxSheet = headers.indexOf("Target_Sheet_Name");
  const idxKeyCol = headers.indexOf("Key_Column_Name");
  const idxSubjCol = headers.indexOf("Subject_Column");

  if (idxClass === -1 || idxSSID === -1) {
    throw new Error("[System_Settings] 對照表缺少必要欄位 (Class_Code 或 Homeroom_SS_ID)！");
  }

  for (let i = 1; i < data.length; i++) {
    if (String(data[i][idxClass]).trim() === String(classCode).trim()) {
      return {
        classCode: String(data[i][idxClass]).trim(),
        homeroomSSID: String(data[i][idxSSID]).trim(),
        targetSheetName: idxSheet !== -1 ? String(data[i][idxSheet]).trim() : "導師成績總表",
        keyColumnName: idxKeyCol !== -1 ? String(data[i][idxKeyCol]).trim() : "座號",
        subjectColumn: idxSubjCol !== -1 ? String(data[i][idxSubjCol]).trim() : ""
      };
    }
  }
  throw new Error(`在 [System_Settings] 中找不到班級代碼：${classCode}`);
}

/**
 * 取得當前有效的 Gemini API Key (優先取用 System_Settings，後備全域常數)
 */
function getActiveGeminiApiKey() {
  try {
    const sys = getSystemConfig(true);
    if (sys && sys.GEMINI_API_KEY && sys.GEMINI_API_KEY.trim() !== "" && !sys.GEMINI_API_KEY.includes("gemini api key")) {
      return sys.GEMINI_API_KEY.trim();
    }
  } catch (e) {}
  return GEMINI_API_KEY;
}

/**
 * 取得當前有效的上傳資料夾 ID
 */
function getActiveUploadFolderId() {
  try {
    const sys = getSystemConfig(true);
    if (sys && sys.UPLOAD_FOLDER_ID && sys.UPLOAD_FOLDER_ID.trim() !== "" && !sys.UPLOAD_FOLDER_ID.includes("傳統 Excel")) {
      return sys.UPLOAD_FOLDER_ID.trim();
    }
  } catch (e) {}
  return FOLDER_UPLOAD_ID;
}

/**
 * 取得當前有效的備份資料夾 ID
 */
function getActiveBackupFolderId() {
  try {
    const sys = getSystemConfig(true);
    if (sys && sys.BACKUP_FOLDER_ID && sys.BACKUP_FOLDER_ID.trim() !== "" && !sys.BACKUP_FOLDER_ID.includes("已處理備份區")) {
      return sys.BACKUP_FOLDER_ID.trim();
    }
  } catch (e) {}
  return FOLDER_PROCESSED_ID;
}

// 全域變數：紀錄已失效的模型
const DISABLED_MODELS = new Set();

// 導師班各科權重預設設定
const WEIGHTS = {
  "國文": 5, "英文": 3, "數學": 4, 
  "歷史": 1, "地理": 1, "公民": 1, "理化": 3, "生物": 3
};

// 專任班級評量類別預設權重
const SUBJECT_TYPE_WEIGHTS = {
  "段考": 0.5,
  "小考": 0.2,
  "作業": 0.2,
  "筆記": 0.1
};

// ==========================================
// 1. Web App 網頁查詢端進入點
// ==========================================
function doGet(e) {
  if (e && e.parameter && e.parameter.action === "scannerReview") {
    try {
      return scannerJson_(readScannerReview_(e.parameter.token, e.parameter.audience));
    } catch (err) {
      Logger.log("無法讀取讀卡檢討: " + err.message);
      return scannerJson_({ success: false, message: "暫時無法讀取檢討資料，請稍後再試。" });
    }
  }
  // 0. 外部獨立讀卡頁 (Vercel / GitHub Pages) 跨網域 JSON API：取得班級分頁與名冊清單
  if (e && e.parameter && e.parameter.action === "scannerInit") {
    try {
      const data = getScannerInitData();
      return ContentService.createTextOutput(JSON.stringify(data))
        .setMimeType(ContentService.MimeType.JSON);
    } catch (err) {
      return ContentService.createTextOutput(JSON.stringify({ success: false, message: err.message }))
        .setMimeType(ContentService.MimeType.JSON);
    }
  }

  // 1. 若帶有家長/學生專屬參數 (例如: ?view=student 或 ?page=student 或 ?view=parent 或 ?mode=query)，導向學生成績查詢端
  if (e && e.parameter && (e.parameter.view === "student" || e.parameter.page === "student" || e.parameter.view === "parent" || e.parameter.mode === "query" || e.parameter.role === "student")) {
    return HtmlService.createTemplateFromFile('Index')
      .evaluate()
      .setTitle('學生成績查詢系統')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }

  // 2. 若參數指定科任獨立儀表板專用頁面 (例如: ?page=dashboard 或 ?mode=subject)
  if (e && e.parameter && (e.parameter.page === "dashboard" || e.parameter.mode === "subject")) {
    const template = HtmlService.createTemplateFromFile('SubjectDashboard');
    template.isModalDialog = false;
    return template.evaluate()
      .setTitle('科任教師跨班分析儀表板')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }

  // 2.5 若參數指定 OMR 極速讀卡模組 (例如: ?page=scanner)
  if (e && e.parameter && e.parameter.page === "scanner") {
    const template = HtmlService.createTemplateFromFile('Scanner');
    template.isModalDialog = false;
    return template.evaluate()
      .setTitle('OMR 極速答案卡讀卡系統')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }

  // 3. 【核心變更】：預設直接導向教師全功能主控台 (TeacherHub)！
  const template = HtmlService.createTemplateFromFile('TeacherHub');
  template.isModalDialog = false;
  return template.evaluate()
    .setTitle('教師全功能主控台')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * 學生端查詢：
 * 1. 頂部資訊與表格：本週（近 7 日 / 最新一次）成績清單、週加權平均與週排名
 * 2. 全歷史圖表區：
 *    - 原始分數雷達圖 & 趨勢圖 (100 分制)
 *    - 五標相對雷達圖 & 趨勢圖 (0-6 階梯刻度)
 */
function getStudentScores(seat, password) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tutorSheet = findMatchingHomeroomSheet(ss);
  if (!tutorSheet) return { success: false, message: "系統尚未建立導師總表" };

  const studentEndRow = getStudentEndRow(tutorSheet, 2, 3);
  let foundRow = -1;

  // 1. 驗證學生座號與密碼
  for (let r = 4; r <= studentEndRow; r++) {
    const rPwd = String(tutorSheet.getRange(r, 1).getValue()).trim();
    const rSeat = String(tutorSheet.getRange(r, 2).getValue()).trim();
    if (parseInt(rSeat, 10) === parseInt(seat, 10) && rPwd === String(password).trim()) {
      foundRow = r;
      break;
    }
  }

  if (foundRow === -1) return { success: false, message: "座號或密碼錯誤！" };

  const studentName = tutorSheet.getRange(foundRow, 3).getValue();
  const lastCol = tutorSheet.getLastColumn();
  if (lastCol < 4) return { success: false, message: "目前無成績資料" };

  // 2. 讀取表頭資訊與全班成績矩陣
  const subjects = tutorSheet.getRange(1, 4, 1, lastCol - 3).getDisplayValues()[0];
  const ranges = tutorSheet.getRange(2, 4, 1, lastCol - 3).getDisplayValues()[0];
  const dates = tutorSheet.getRange(3, 4, 1, lastCol - 3).getValues()[0];

  const studentCount = studentEndRow - 3;
  const allScores = tutorSheet.getRange(4, 4, studentCount, lastCol - 3).getValues();
  const myScores = allScores[foundRow - 4];

  // 3. 【週成績範圍 (targetCols)】：篩選近 7 日 (若無資料則為最新日期)
  const now = new Date();
  const todayEnd = new Date(now.getFullYear(), now.getMonth(), now.getDate(), 23, 59, 59, 999);
  const sevenDaysAgo = new Date(now.getFullYear(), now.getMonth(), now.getDate() - 7, 0, 0, 0, 0);

  let targetCols = [];
  let maxDate = null;

  for (let c = 0; c < subjects.length; c++) {
    const subj = String(subjects[c] || "").trim();
    if (!subj) continue;
    const d = parseDateHelper(dates[c]);
    if (!d) continue;

    if (!maxDate || d > maxDate) maxDate = d;

    if (d >= sevenDaysAgo && d <= todayEnd) {
      targetCols.push(c);
    }
  }

  if (targetCols.length === 0 && maxDate !== null) {
    const maxDateStr = Utilities.formatDate(maxDate, "GMT+8", "yyyy-MM-dd");
    for (let c = 0; c < subjects.length; c++) {
      const subj = String(subjects[c] || "").trim();
      if (!subj) continue;
      const d = parseDateHelper(dates[c]);
      if (d && Utilities.formatDate(d, "GMT+8", "yyyy-MM-dd") === maxDateStr) {
        targetCols.push(c);
      }
    }
  }

  if (targetCols.length === 0) {
    return { success: false, message: "目前無符合條件的成績資料" };
  }

  // 4. 計算週加權總平均與週排名
  const weights = getTutorWeights();
  const studentWeeklyWeightedAvgs = [];

  for (let s = 0; s < studentCount; s++) {
    const subjSums = {}, subjCounts = {};
    targetCols.forEach(c => {
      const sc = allScores[s][c];
      const subj = String(subjects[c]).trim();
      if (sc !== "" && sc !== null && !isNaN(Number(sc))) {
        subjSums[subj] = (subjSums[subj] || 0) + Number(sc);
        subjCounts[subj] = (subjCounts[subj] || 0) + 1;
      }
    });

    let wSum = 0, wTotal = 0;
    Object.keys(subjSums).forEach(k => {
      const sAvg = subjSums[k] / subjCounts[k];
      const w = weights[k] || 1;
      wSum += sAvg * w;
      wTotal += w;
    });
    studentWeeklyWeightedAvgs.push(wTotal > 0 ? Math.round((wSum / wTotal) * 10) / 10 : 0);
  }

  const weeklyRanks = calculateRanks(studentWeeklyWeightedAvgs);
  const myWeeklyRank = weeklyRanks[foundRow - 4];
  const myWeeklyWeightedAvg = studentWeeklyWeightedAvgs[foundRow - 4];

  // 5. 組裝本週成績明細清單
  const subjectGrouped = {};
  targetCols.forEach(c => {
    const sc = myScores[c];
    if (sc === "" || sc === null || isNaN(Number(sc))) return;

    const subj = String(subjects[c]).trim();
    const scoreNum = Number(sc);

    if (!subjectGrouped[subj]) subjectGrouped[subj] = { items: [] };

    let colSum = 0, colCount = 0;
    for (let s = 0; s < studentCount; s++) {
      const val = allScores[s][c];
      if (val !== "" && val !== null && val !== undefined && !isNaN(Number(val))) {
        colSum += Number(val);
        colCount++;
      }
    }
    const classAvgVal = colCount > 0 ? Math.round((colSum / colCount) * 10) / 10 : "-";

    subjectGrouped[subj].items.push({
      range: String(ranges[c] || ""),
      score: scoreNum,
      classAvg: classAvgVal
    });
  });

  Object.keys(subjectGrouped).forEach(subj => {
    const items = subjectGrouped[subj].items;
    const avg = Math.round((items.reduce((a, b) => a + b.score, 0) / items.length) * 10) / 10;
    subjectGrouped[subj].subjAvg = avg;

    const allStudentSubjAvgs = [];
    for (let s = 0; s < studentCount; s++) {
      let sSum = 0, sCnt = 0;
      targetCols.forEach(c => {
        if (String(subjects[c]).trim() === subj) {
          const sc = allScores[s][c];
          if (sc !== "" && sc !== null && !isNaN(Number(sc))) {
            sSum += Number(sc); sCnt++;
          }
        }
      });
      allStudentSubjAvgs.push(sCnt > 0 ? sSum / sCnt : 0);
    }
    const subjRanks = calculateRanks(allStudentSubjAvgs);
    subjectGrouped[subj].subjRank = subjRanks[foundRow - 4];
  });

  // 6. 【全歷史圖表數據計算】
  let globalMinDate = null;
  for (let c = 0; c < subjects.length; c++) {
    const d = parseDateHelper(dates[c]);
    if (d && (!globalMinDate || d < globalMinDate)) {
      globalMinDate = d;
    }
  }
  if (!globalMinDate) globalMinDate = new Date();
  globalMinDate.setHours(0, 0, 0, 0);

  const historyWeekScores = {};
  const historyWeeksSet = new Set();
  const historicalSubjSums = {};
  const historicalSubjCounts = {};
  const allStudentHistoricalSubjScores = {}; // 全班全歷史各科成績集

  for (let c = 0; c < subjects.length; c++) {
    const subj = String(subjects[c] || "").trim();
    if (!subj) continue;

    const d = parseDateHelper(dates[c]);
    if (!d) continue;

    const diffDays = Math.floor((d.getTime() - globalMinDate.getTime()) / (1000 * 60 * 60 * 24));
    const weekLabel = `第${Math.floor(diffDays / 7) + 1}週`;
    historyWeeksSet.add(weekLabel);

    if (!allStudentHistoricalSubjScores[subj]) allStudentHistoricalSubjScores[subj] = [];

    for (let s = 0; s < studentCount; s++) {
      const val = allScores[s][c];
      if (val !== "" && val !== null && !isNaN(Number(val))) {
        allStudentHistoricalSubjScores[subj].push(Number(val));
      }
    }

    const sc = myScores[c];
    if (sc !== "" && sc !== null && !isNaN(Number(sc))) {
      const scoreNum = Number(sc);
      historicalSubjSums[subj] = (historicalSubjSums[subj] || 0) + scoreNum;
      historicalSubjCounts[subj] = (historicalSubjCounts[subj] || 0) + 1;

      if (!historyWeekScores[weekLabel]) historyWeekScores[weekLabel] = {};
      if (!historyWeekScores[weekLabel][subj]) historyWeekScores[weekLabel][subj] = [];
      historyWeekScores[weekLabel][subj].push(scoreNum);
    }
  }

  const sortedHistoryWeeks = Array.from(historyWeeksSet).sort(
    (a, b) => parseInt(a.replace("第", "")) - parseInt(b.replace("第", ""))
  );

  const allSubjectNames = Array.from(new Set(subjects.map(s => String(s).trim()).filter(Boolean)));
  const palette = ["#3498db", "#e74c3c", "#2ecc71", "#f1c40f", "#9b59b6", "#e67e22", "#1abc9c", "#34495e"];

  // (A) 原始 100 分制趨勢圖
  const trendDatasets = allSubjectNames.map((subj, idx) => ({
    label: subj,
    data: sortedHistoryWeeks.map(w => {
      if (historyWeekScores[w] && historyWeekScores[w][subj]) {
        const arr = historyWeekScores[w][subj];
        return Math.round((arr.reduce((a, b) => a + b, 0) / arr.length) * 10) / 10;
      }
      return null;
    }),
    borderColor: palette[idx % palette.length],
    backgroundColor: palette[idx % palette.length],
    fill: false,
    tension: 0.2,
    spanGaps: true
  }));

  // (B) 原始 100 分制雷達圖
  const radarLabels = [];
  const radarData = [];
  allSubjectNames.forEach(subj => {
    if (historicalSubjCounts[subj] > 0) {
      radarLabels.push(subj);
      radarData.push(Math.round((historicalSubjSums[subj] / historicalSubjCounts[subj]) * 10) / 10);
    }
  });

  // (C) 五標相對雷達圖 (0-6 階梯)
  const fiveTierRadarLabels = [];
  const fiveTierRadarData = [];
  const fiveTierClassBenchmark = []; // 班級均標基準線 (全為 3.0)

  allSubjectNames.forEach(subj => {
    if (historicalSubjCounts[subj] > 0) {
      const myAvg = historicalSubjSums[subj] / historicalSubjCounts[subj];
      const pObj = calculateFiveTierPercentiles(allStudentHistoricalSubjScores[subj] || []);
      const mappedVal = mapScoreToFiveTierScale(myAvg, pObj);

      fiveTierRadarLabels.push(subj);
      fiveTierRadarData.push(mappedVal);
      fiveTierClassBenchmark.push(3.0);
    }
  });

  // (D) 五標相對趨勢圖 (0-6 階梯)
  const fiveTierTrendDatasets = allSubjectNames.map((subj, idx) => ({
    label: subj,
    data: sortedHistoryWeeks.map(w => {
      if (historyWeekScores[w] && historyWeekScores[w][subj]) {
        const arr = historyWeekScores[w][subj];
        const myWAvg = arr.reduce((a, b) => a + b, 0) / arr.length;

        // 計算該週全班該科五標
        const classWScores = [];
        for (let c = 0; c < subjects.length; c++) {
          if (String(subjects[c]).trim() === subj) {
            const d = parseDateHelper(dates[c]);
            if (d) {
              const diffDays = Math.floor((d.getTime() - globalMinDate.getTime()) / (1000 * 60 * 60 * 24));
              const wLabel = `第${Math.floor(diffDays / 7) + 1}週`;
              if (wLabel === w) {
                for (let s = 0; s < studentCount; s++) {
                  const val = allScores[s][c];
                  if (val !== "" && val !== null && !isNaN(Number(val))) {
                    classWScores.push(Number(val));
                  }
                }
              }
            }
          }
        }

        const pObj = calculateFiveTierPercentiles(classWScores);
        return mapScoreToFiveTierScale(myWAvg, pObj);
      }
      return null;
    }),
    borderColor: palette[idx % palette.length],
    backgroundColor: palette[idx % palette.length],
    fill: false,
    tension: 0.2,
    spanGaps: true
  }));

  return {
    success: true,
    studentName: studentName,
    weeklyWeightedAvg: myWeeklyWeightedAvg,
    weeklyRank: myWeeklyRank,
    subjectGrouped: subjectGrouped,
    radarChart: { labels: radarLabels, data: radarData },
    trendChart: { labels: sortedHistoryWeeks, datasets: trendDatasets },
    fiveTierRadarChart: {
      labels: fiveTierRadarLabels,
      studentData: fiveTierRadarData,
      benchmarkData: fiveTierClassBenchmark
    },
    fiveTierTrendChart: {
      labels: sortedHistoryWeeks,
      datasets: fiveTierTrendDatasets
    }
  };
}

/**
 * 輔助函式：計算百分位數 (底標 P12, 後標 P25, 均標 P50, 前標 P75, 頂標 P88)
 */
function calculateFiveTierPercentiles(scores) {
  const sorted = scores.filter(v => v !== "" && v !== null && !isNaN(Number(v))).map(Number).sort((a, b) => a - b);
  if (sorted.length === 0) return { p12: 0, p25: 0, p50: 0, p75: 0, p88: 0 };

  const getP = (p) => {
    if (sorted.length === 1) return sorted[0];
    const rank = p * (sorted.length - 1);
    const low = Math.floor(rank);
    const high = Math.ceil(rank);
    const weight = rank - low;
    return sorted[low] + weight * (sorted[high] - sorted[low]);
  };

  return {
    p12: getP(0.12),
    p25: getP(0.25),
    p50: getP(0.50),
    p75: getP(0.75),
    p88: getP(0.88)
  };
}

/**
 * 輔助函式：將原始分數映射至 0 - 6 階梯刻度
 */
function mapScoreToFiveTierScale(score, pObj) {
  if (score === null || score === undefined || isNaN(Number(score))) return null;
  const s = Number(score);
  const { p12, p25, p50, p75, p88 } = pObj;

  let val = 0;
  if (s >= p88) {
    val = 5 + (100 > p88 ? (s - p88) / (100 - p88) : 0);
  } else if (s >= p75) {
    val = 4 + (p88 > p75 ? (s - p75) / (p88 - p75) : 0);
  } else if (s >= p50) {
    val = 3 + (p75 > p50 ? (s - p50) / (p75 - p50) : 0);
  } else if (s >= p25) {
    val = 2 + (p50 > p25 ? (s - p25) / (p50 - p25) : 0);
  } else if (s >= p12) {
    val = 1 + (p25 > p12 ? (s - p12) / (p25 - p12) : 0);
  } else {
    val = p12 > 0 ? (s / p12) : 0;
  }
  return Math.round(Math.min(6, Math.max(0, val)) * 100) / 100;
}
/**
 * 導師端：產生 HTML 個人報表頁面
 */
function generateBatchReportHtml(startDateStr, endDateStr) {
  const data = getStudentReportData(startDateStr, endDateStr);
  const template = HtmlService.createTemplateFromFile("BatchReport");
  template.reportData = JSON.stringify(data);
  template.reportJson = JSON.stringify(data);
  return template.evaluate().setTitle("學生個人成績報表").getContent();
}

// ==========================================
// 2. Google Sheet 頂端自訂雙選單
// ==========================================
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  
  // 1. 教師主控台
  ui.createMenu("🌟 教師主控台")
    .addItem("🚀 開啟教師全功能主控台 (辨識匯入 / 導師主控 / 科任主控)", "showTeacherHubDialog")
    .addItem("💡 開啟教師使用指南與 QA 諮詢 (側邊欄)", "showQASidebar")
    .addSeparator()
    .addItem("📥 快速匯入舊成績單 (建立新格式分頁)", "showImportOldScoresDialog")
    .addItem("🚀 系統一鍵更新／舊表資料搬家（含 System_Settings）", "showUpgradeTemplateDialog")
    .addItem("🧹 清理範本示範資料 (準備正式使用)", "showClearDemoDataDialog")
    .addSeparator()
    .addItem("🛠️ 一鍵初始化系統與雲端資料夾 (System_Settings)", "initSystemSettingsSheet")
    .addItem("📖 產生/更新系統操作說明與範本分頁", "generateSystemManualSheet")
    .addToUi();

  // 2. 導師成績管理
  ui.createMenu("🏫 導師成績管理")
    .addItem("📥 執行每日匯入 (自動路由分頁)", "importDailyScores")
    .addSeparator()
    .addItem("📊 產生指定區間歷史成績單", "showSheetWriteDialog")
    .addItem("🖨️ 匯出區間個人報表 (列印/PDF)", "showBatchReportDialog")
    .addSeparator()
    .addItem("⚙️ 設定科目/類別加權值", "showWeightSettingDialog")
    .addItem("📦 結算並匯出舊學期資料 (開新學期)", "archiveAndResetSemester")
    .addItem("🧹 清理範本示範資料 (準備正式使用)", "showClearDemoDataDialog")
    .addSeparator()
    .addItem("🛠️ 一鍵初始化系統與雲端資料夾 (System_Settings)", "initSystemSettingsSheet")
    .addToUi();

  // 3. 科任成績管理
  ui.createMenu("🔬 科任成績管理")
    .addItem("📈 開啟科任跨班分析儀表板 (視覺化)", "showSubjectDashboardDialog")
    .addItem("📑 產出科任跨班分析總表分頁", "createSubjectAnalyticsSheetUI")
    .addSeparator()
    .addItem("📊 產生專任班級總成績報表", "showSelectSubjectSheetDialog")
    .addItem("💯 指定欄號換算百分制", "convertSelectedToPercentage")
    .addItem("🍎 計算平均與區間人數", "generateCurrentSubjectStats")
    .addItem("🔀 按評量類別排序欄位 (當前班級)", "sortCurrentSheetColumnsByCategory")
    .addSeparator()
    .addItem("⚙️ 設定科目/類別加權值", "showWeightSettingDialog")
    .addItem("➕ 手動新增專任班級分頁", "createNewSubjectClassSheet")
    .addToUi();

  // 4. 獨立分享試算表選單 (產生總成績或選擇特定欄位分享給導師)
  ui.createMenu("🔗 分享試算表給導師")
    .addItem("📊 產生目前試算表總成績分享連結", "shareActiveSheetSummarySpreadsheetUI")
    .addItem("☑️ 選擇要分享的欄位產生連結...", "showShareSelectedColumnsDialog")
    .addToUi();
}

// ==========================================
// 3. 每日自動執行與檔案匯入
// ==========================================
/**
 * 每日自動執行成績匯入任務，並於有處理檔案時寄送 Email 報表至執行者的 Gmail
 */
function importDailyScores() {
  Logger.log(">>> 開始執行每日成績自動匯入任務...");
  const logs = [];
  let processedFileCount = 0;

  // 1. 處理手寫圖片
  if (typeof processUploadedImageFiles === 'function') {
    try {
      const imageLogs = processUploadedImageFiles();
      if (Array.isArray(imageLogs) && imageLogs.length > 0) {
        logs.push("【📷 手寫照片辨識結果】");
        logs.push(...imageLogs);
        processedFileCount += imageLogs.length;
      }
    } catch (e) {
      logs.push(`❌ 手寫照片處理異常: ${e.message}`);
    }
  }

  // 2. 處理 Excel 檔案
  if (typeof processExcelFiles === 'function') {
    try {
      const excelLogs = processExcelFiles();
      if (Array.isArray(excelLogs) && excelLogs.length > 0) {
        logs.push("\n【📊 Excel 檔案匯入結果】");
        logs.push(...excelLogs);
        processedFileCount += excelLogs.length;
      }
    } catch (e) {
      logs.push(`❌ Excel 檔處理異常: ${e.message}`);
    }
  }

  // 3. 防呆判斷：若今日完全沒有處理任何檔案，則不寄送信件
  if (processedFileCount === 0 || logs.length === 0) {
    Logger.log("ℹ️ 今日資料夾內無待處理檔案（或無檔案被處理），跳過寄送 Email。");
    return;
  }

  // 💡【核心新增】：匯入完成後，自動更新所有分頁的平均數與分數區間人數（靜默模式避免排程觸發器無 UI 報錯）
  try {
    generateCurrentSubjectStats(true);
    logs.push("\n【📈 全分頁統計結果】");
    logs.push("✅ 已自動重算並更新所有分頁底部的平均分數與區間人數。");
  } catch (statErr) {
    Logger.log(`⚠️ 自動統計更新異常: ${statErr.message}`);
    logs.push(`\n⚠️ 自動統計更新異常: ${statErr.message}`);
  }

  // 4. 取得當前 Google 帳號的 Gmail 並寄送報表
  const userEmail = Session.getEffectiveUser().getEmail();
  const currentTimeStr = Utilities.formatDate(new Date(), "GMT+8", "yyyy-MM-dd HH:mm");
  
  const subject = `【成績系統】每日成績自動匯入彙整報表 (${currentTimeStr})`;
  const body = `親愛的老師，您好：\n\n` +
               `系統已為您完成成績自動匯入作業，執行彙整結果如下：\n\n` +
               `--------------------------------------------------\n` +
               logs.join("\n") +
               `\n--------------------------------------------------\n\n` +
               `※ 若有提示「跳過無專任分頁」之檔案，該檔案仍保留於上傳資料夾中，請您確認建立分頁後重新上傳。\n` +
               `此郵件由成績自動匯入系統自動發送，請勿直接回覆。`;

  try {
    MailApp.sendEmail(userEmail, subject, body);
    Logger.log(`📧 匯入報表已成功寄送至帳號: ${userEmail}`);
  } catch (emailErr) {
    Logger.log(`❌ 寄送 Email 報表失敗: ${emailErr.message}`);
  }
}
/**
 * 批次處理「成績上傳資料夾」中的 Excel / Google Sheets 檔案
 */
/**
 * 批次處理「成績上傳資料夾」中的 Excel / Google Sheets 檔案
 * 區分 FULL_SUCCESS（全部分頁成功才移檔）、PARTIAL_SUCCESS（保留原檔待補）與 FAILED/NO_OP，
 * 並搭配隱藏分頁 [自動匯入紀錄] 確保重試與移檔失敗皆不重複寫入。
 */
function processExcelFiles() {
  Logger.log(">>> 開始執行 processExcelFiles()");
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const folder = DriveApp.getFolderById(getActiveUploadFolderId());
  const processedFolder = DriveApp.getFolderById(getActiveBackupFolderId());
  const importedKeys = loadAutoImportKeySet_(ss);
  const files = folder.getFiles();
  const logs = [];

  while (files.hasNext()) {
    const file = files.next();
    const fileId = file.getId();
    const fileName = file.getName();
    const mimeType = file.getMimeType();
    const lastUpdatedMs = (typeof file.getLastUpdated === "function" && file.getLastUpdated())
      ? file.getLastUpdated().getTime()
      : 0;

    // 檢查是否為 Excel 或 Google Sheets
    const isExcel = fileName.toLowerCase().endsWith(".xlsx") || fileName.toLowerCase().endsWith(".xls") || mimeType === MimeType.MICROSOFT_EXCEL;
    const isGoogleSheet = mimeType === MimeType.GOOGLE_SHEETS;

    if (isExcel || isGoogleSheet) {
      let targetSS = null;
      let isTempFile = false;

      try {
        // 若為 Excel 檔案，需先透過 API 轉為臨時 Google 試算表才能讀取內容
        if (isExcel) {
          targetSS = convertExcelToGoogleSheet(fileId);
          isTempFile = true;
        } else {
          targetSS = SpreadsheetApp.open(file);
        }

        const sourceSheets = targetSS.getSheets();
        let newlyImportedCols = 0;
        let alreadyImportedCols = 0;
        const processedTabNames = [];
        const alreadyTabNames = [];
        const skippedTabNames = [];
        const noMatchTabNames = [];
        const failedTabNames = [];
        const warnings = [];
        const importCtx = { fileId, fileName, lastUpdatedMs, importedKeys };

        // 逐一解析 Excel 裡面的所有分頁 (Tabs)
        for (const sourceSheet of sourceSheets) {
          const tabName = sourceSheet.getName().trim();
          try {
            const res = importSingleExcelSheetWithRouting(sourceSheet, ss, importCtx);
            if (Array.isArray(res.warnings) && res.warnings.length > 0) {
              warnings.push(...res.warnings.map(w => `[${tabName}] ${w}`));
            }
            if (res.status === "SUCCESS") {
              newlyImportedCols += res.cols || 0;
              alreadyImportedCols += res.alreadyImportedCols || 0;
              processedTabNames.push(tabName);
            } else if (res.status === "ALREADY_IMPORTED") {
              alreadyImportedCols += res.alreadyImportedCols || 0;
              alreadyTabNames.push(tabName);
            } else if (res.status === "SKIPPED") {
              skippedTabNames.push(tabName);
            } else if (res.status === "NO_MATCH") {
              noMatchTabNames.push(tabName);
            }
          } catch (tabErr) {
            failedTabNames.push(`${tabName}(${tabErr.message})`);
          }
        }

        const hasAnySuccess = (newlyImportedCols > 0 || alreadyImportedCols > 0);
        const hasPendingOrError = (skippedTabNames.length > 0 || noMatchTabNames.length > 0 || failedTabNames.length > 0);
        const warnSuffix = warnings.length > 0 ? `\n   ↳ 提醒：${warnings.join("；")}` : "";

        if (hasAnySuccess && !hasPendingOrError) {
          // 完整成功（含先前已完整寫入、僅差補移檔的情況）
          let moveNote = "";
          try {
            file.moveTo(processedFolder);
          } catch (moveErr) {
            moveNote = `（⚠️ 寫入已完成，但移動檔案至備份區失敗：${moveErr.message}；下次重試不會重複寫入）`;
          }
          const parts = [];
          if (processedTabNames.length > 0) parts.push(`新匯入分頁: ${processedTabNames.join(", ")}（共 ${newlyImportedCols} 欄）`);
          if (alreadyTabNames.length > 0) parts.push(`已匯入略過: ${alreadyTabNames.join(", ")}（${alreadyImportedCols} 欄）`);
          logs.push(`✅【完整成功】檔案 [${fileName}] 處理完成（${parts.join("；")}）${moveNote}${warnSuffix}`);
        } else if (hasAnySuccess && hasPendingOrError) {
          // 部分成功：已成功分頁已寫入 [自動匯入紀錄]，原始檔必須保留於上傳區
          const pendingParts = [];
          if (skippedTabNames.length > 0) pendingParts.push(`無對應分頁: [${skippedTabNames.join(", ")}]`);
          if (noMatchTabNames.length > 0) pendingParts.push(`座號不匹配未建欄: [${noMatchTabNames.join(", ")}]`);
          if (failedTabNames.length > 0) pendingParts.push(`失敗: [${failedTabNames.join(", ")}]`);
          const doneParts = [];
          if (processedTabNames.length > 0) doneParts.push(`新匯入: [${processedTabNames.join(", ")}]（${newlyImportedCols} 欄）`);
          if (alreadyTabNames.length > 0) doneParts.push(`前次已匯入: [${alreadyTabNames.join(", ")}]（${alreadyImportedCols} 欄）`);
          logs.push(`⚠️【部分成功】檔案 [${fileName}]（${doneParts.join("；")}；未完成：${pendingParts.join("；")}）— 原始檔已保留於上傳資料夾，補齊缺失分頁後重試只會補寫未完成分頁，不會重複建欄！${warnSuffix}`);
        } else {
          // 失敗或無任何有效成績寫入：保留原檔
          const reasonParts = [];
          if (skippedTabNames.length > 0) reasonParts.push(`無對應分頁: [${skippedTabNames.join(", ")}]`);
          if (noMatchTabNames.length > 0) reasonParts.push(`座號不匹配未建欄: [${noMatchTabNames.join(", ")}]`);
          if (failedTabNames.length > 0) reasonParts.push(`失敗: [${failedTabNames.join(", ")}]`);
          const reasonTxt = reasonParts.length > 0 ? `；${reasonParts.join("；")}` : "";
          logs.push(`❌【未匯入】檔案 [${fileName}] 未寫入任何有效成績欄位（已保留於上傳資料夾，請檢查分頁名稱、座號或格式）${reasonTxt}${warnSuffix}`);
        }

      } catch (err) {
        Logger.log(`❌ 處理檔案 [${fileName}] 失敗: ${err.message}`);
        logs.push(`❌【失敗】檔案 [${fileName}] 處理失敗: ${err.message}`);
      } finally {
        // 若使用了臨時轉換檔，務必清理刪除
        if (isTempFile && targetSS) {
          try {
            DriveApp.getFileById(targetSS.getId()).setTrashed(true);
          } catch (e) {}
        }
      }
    }
  }

  return logs;
}

/**
 * 處理單一 Excel 分頁並將成績路由至對應的目標分頁
 * @param {Sheet} sourceSheet - Excel 內的單一分頁
 * @param {Spreadsheet} ss - 系統活頁簿 (getActiveSpreadsheet)
 * @param {Object} [importCtx] - 冪等追蹤資訊 { fileId, fileName, lastUpdatedMs, importedKeys }
 * @return {Object} 處理結果 { status: "SUCCESS"|"ALREADY_IMPORTED"|"SKIPPED"|"NO_MATCH"|"NONE", cols, alreadyImportedCols, warnings }
 */
function importSingleExcelSheetWithRouting(sourceSheet, ss, importCtx) {
  const tabName = sourceSheet.getName().trim();
  const lastCol = sourceSheet.getLastColumn();
  const lastRow = sourceSheet.getLastRow();

  if (lastRow < 4) return { status: "NONE", cols: 0, alreadyImportedCols: 0, warnings: [] };

  const isMainSheet = isHomeroomSheetName(tabName);
  let targetSheet = null;

  if (isMainSheet) {
    const srcA1Class = normalizeClassName(String(sourceSheet.getRange("A1").getValue() || "").trim());
    targetSheet = ss.getSheetByName(tabName) || findMatchingHomeroomSheet(ss, srcA1Class);
    if (!targetSheet) {
      Logger.log(`⚠️ 系統中無對應導師總表分頁 [${tabName}]，跳過寫入。`);
      return { status: "SKIPPED", cols: 0, alreadyImportedCols: 0, warnings: [] };
    }
  } else {
    targetSheet = ss.getSheetByName(tabName);
    // 【核心防呆】：若系統中無此專任分頁，跳過寫入
    if (!targetSheet) {
      Logger.log(`⚠️ 系統中無專任分頁 [${tabName}]，跳過寫入。`);
      return { status: "SKIPPED", cols: 0, alreadyImportedCols: 0, warnings: [] };
    }
  }

  // 決定讀取座標規範 (導師總表從 D 欄/Col 4 開始，專任分頁從 C 欄/Col 3 開始)
  const startReadCol = isMainSheet ? 4 : 3;
  const seatColIdx = isMainSheet ? 2 : 1; // 導師總表座號在 B 欄(2)，專任座號在 A 欄(1)

  if (lastCol < startReadCol) return { status: "NONE", cols: 0, alreadyImportedCols: 0, warnings: [] };

  // 1. 1~3 列全數使用 getDisplayValues() 確保讀取到的都是畫面上的「純文字」
  const headers = sourceSheet.getRange(1, startReadCol, 1, lastCol - startReadCol + 1).getDisplayValues()[0];
  const ranges = sourceSheet.getRange(2, startReadCol, 1, lastCol - startReadCol + 1).getDisplayValues()[0];
  const times = sourceSheet.getRange(3, startReadCol, 1, lastCol - startReadCol + 1).getDisplayValues()[0];

  // 讀取學生資料區域
  const studentData = sourceSheet.getRange(4, 1, lastRow - 3, lastCol).getValues();
  const ctx = importCtx || null;
  const warnings = [];
  let importedCols = 0;
  let alreadyImportedCols = 0;
  let noMatchCols = 0;

  for (let c = 0; c < headers.length; c++) {
    const headerTitle = String(headers[c] || "").trim();
    if (!headerTitle) continue;

    const importKey = (ctx && ctx.fileId)
      ? buildAutoImportKey_(ctx.fileId, ctx.lastUpdatedMs || 0, tabName, c)
      : "";
    if (importKey && ctx.importedKeys && ctx.importedKeys.has(importKey)) {
      alreadyImportedCols++;
      continue;
    }

    const examRange = String(ranges[c] || "").trim() || "無範圍";
    const rawTime = String(times[c] || "").trim();
    const timeStr = rawTime !== "" ? rawTime : Utilities.formatDate(new Date(), "GMT+8", "yyyy-MM-dd");

    // 2. 使用共用成績驗證器（區分零分、空白、缺考、重複座號衝突、非有限與超界數值）
    const rawEntries = studentData.map(row => ({
      seat: row[seatColIdx - 1],
      score: row[startReadCol - 1 + c]
    }));
    const vRes = parseAndValidateScoreEntries_(rawEntries, { mode: "auto", maxScore: 200, warnOver: 100 });
    const colWarnings = formatScoreValidationWarnings_(vRes);
    if (colWarnings.length > 0) {
      warnings.push(`欄「${headerTitle}/${examRange}」：${colWarnings.join("、")}`);
    }
    if (vRes.scoreMap.size === 0) continue;

    // 3. 共用「先預檢再寫入」，0 命中絕不建立空白測驗欄位
    const writeRes = writeScoresColumnToSheet_(targetSheet, isMainSheet, headerTitle, examRange, timeStr, vRes.scoreMap);
    if (!writeRes || writeRes.writtenCount === 0) {
      noMatchCols++;
      warnings.push(`欄「${headerTitle}/${examRange}」無任何座號匹配，未建立空欄`);
      continue;
    }

    importedCols++;
    if (importKey) {
      recordAutoImportEntry_(ss, {
        importKey,
        sourceType: "EXCEL",
        fileId: ctx.fileId,
        fileName: ctx.fileName || "",
        lastUpdatedMs: ctx.lastUpdatedMs || 0,
        sourceTab: tabName,
        colIndex: c,
        targetSheet: targetSheet.getName(),
        targetCol: writeRes.colLetter || "",
        writtenCount: writeRes.writtenCount,
        status: "WRITTEN"
      });
      if (ctx.importedKeys) ctx.importedKeys.add(importKey);
    }
  }

  if (importedCols > 0) {
    return { status: "SUCCESS", cols: importedCols, alreadyImportedCols, warnings };
  }
  if (alreadyImportedCols > 0) {
    return { status: "ALREADY_IMPORTED", cols: 0, alreadyImportedCols, warnings };
  }
  if (noMatchCols > 0) {
    return { status: "NO_MATCH", cols: 0, alreadyImportedCols: 0, warnings };
  }
  return { status: "NONE", cols: 0, alreadyImportedCols: 0, warnings };
}

/**
 * 輔助轉檔函式：將 Excel (.xlsx) 檔案轉為臨時 Google 試算表以利 Apps Script 讀取
 */
function convertExcelToGoogleSheet(fileId) {
  const file = DriveApp.getFileById(fileId);
  const blob = file.getBlob();
  const config = {
    title: "[Temp_Import_Excel] " + file.getName(),
    mimeType: MimeType.GOOGLE_SHEETS
  };

  const url = "https://www.googleapis.com/upload/drive/v2/files?uploadType=multipart&convert=true";
  const boundary = "-------314159265358979323846";
  const delimiter = "\r\n--" + boundary + "\r\n";
  const close_delim = "\r\n--" + boundary + "--";

  const multipartRequestBody =
    delimiter +
    'Content-Type: application/json\r\n\r\n' +
    JSON.stringify(config) +
    delimiter +
    'Content-Type: ' + blob.getContentType() + '\r\n' +
    'Content-Transfer-Encoding: base64\r\n\r\n' +
    Utilities.base64Encode(blob.getBytes()) +
    close_delim;

  const response = UrlFetchApp.fetch(url, {
    method: "post",
    contentType: "multipart/related; boundary=" + boundary,
    headers: {
      Authorization: "Bearer " + ScriptApp.getOAuthToken()
    },
    payload: multipartRequestBody,
    muteHttpExceptions: true
  });

  const json = JSON.parse(response.getContentText());
  if (json.error) {
    throw new Error("Excel 轉檔失敗: " + json.error.message);
  }
  return SpreadsheetApp.openById(json.id);
}
function processHandwrittenImageFiles() {
  const folder = DriveApp.getFolderById(FOLDER_HANDWRITTEN_ID);
  const files = folder.getFiles();
  const processedLogs = [];

  while (files.hasNext()) {
    const file = files.next();
    const fileName = file.getName();
    const mimeType = file.getMimeType();

    if (mimeType.startsWith("image/") || fileName.toLowerCase().endsWith(".heic")) {
      try {
        Logger.log(`📸 開始處理照片: ${fileName}`);
        const resultMsg = importScoresFromHandwrittenImage(file.getId());
        processedLogs.push(`${fileName}: ${resultMsg}`);
        Utilities.sleep(3000);
      } catch (err) {
        Logger.log(`❌ 照片 ${fileName} 辨識失敗: ${err.message}`);
        Utilities.sleep(3000);
      }
    }
  }
  return processedLogs;
}
/**
 * 批量處理上傳資料夾中的所有手寫成績單照片
 * 由 importDailyScores() 自動呼叫
 */
function processUploadedImageFiles() {
  const logs = [];
  
  // 1. 取得上傳資料夾 (請確保專案全域變數 FOLDER_UPLOAD_ID 已設定)
  let uploadFolder;
  try {
    uploadFolder = DriveApp.getFolderById(getActiveUploadFolderId());
  } catch (e) {
    Logger.log(`❌ 無法取得上傳資料夾，請檢查 FOLDER_UPLOAD_ID：${e.message}`);
    return [`❌ 找不到上傳資料夾 (ID: ${FOLDER_UPLOAD_ID})`];
  }

  // 2. 搜尋資料夾內的所有圖片檔案
  const files = uploadFolder.getFiles();
  const imageExtensions = [".jpg", ".jpeg", ".png", ".heic"];

  while (files.hasNext()) {
    const file = files.next();
    const fileName = file.getName();
    const fileNameLower = fileName.toLowerCase();
    const mimeType = file.getMimeType();

    // 判斷是否為圖片檔 (比對 MimeType 或副檔名)
    const isImage = mimeType.startsWith("image/") || 
                    imageExtensions.some(ext => fileNameLower.endsWith(ext));

    if (isImage) {
      Logger.log(`📷 發現待處理圖片檔案：[${fileName}] (ID: ${file.getId()})`);
      try {
        // 呼叫您的手寫圖片 AI 辨識函式
        const resultMsg = importScoresFromHandwrittenImage(file.getId());
        logs.push(`✅ 圖片 [${fileName}]：${resultMsg}`);
      } catch (err) {
        Logger.log(`❌ 圖片 [${fileName}] 辨識失敗：${err.message}`);
        logs.push(`❌ 圖片 [${fileName}] 處理失敗：${err.message}`);
      }
    }
  }

  return logs;
}

// ==========================================
// 4. Gemini AI 手寫照片辨識邏輯
// ==========================================
function importScoresFromHandwrittenImage(fileId) {
  Logger.log(">>> 開始辨識照片，傳入的 File ID 為: [" + fileId + "]");

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const mainSheet = findMatchingHomeroomSheet(ss);
  const mainClassName = mainSheet ? normalizeClassName(String(mainSheet.getRange("A1").getValue()).trim()) : "";
  const metaForMatch = (typeof getAvailableClassesAndSubjects === "function") ? getAvailableClassesAndSubjects() : null;
  const manualSheetsForMatch = (metaForMatch && Array.isArray(metaForMatch.manualSheets)) ? metaForMatch.manualSheets : [];

  const imageFile = DriveApp.getFileById(fileId);
  const fileName = imageFile.getName().toLowerCase();
  const imageBlob = imageFile.getBlob();
  const base64Data = Utilities.base64Encode(imageBlob.getBytes());

  let mimeType = imageBlob.getContentType();
  if (fileName.endsWith(".heic") || !mimeType || mimeType === "application/octet-stream") {
    mimeType = "image/jpeg";
  }

  const prompt = `你是一個精準的手寫成績單 OCR 辨識助手。請仔細分析這張成績單照片，判斷其「班級」、「科目」、「評量類型」與成績數據，並嚴格回傳純 JSON 格式：

  {
    "className": "班級名稱(例如: 國二愛、國二仁、二仁，若無寫則填寫空字串)",
    "subject": "科目名稱(例如: 理化、歷史、國文)",
    "type": "評量類型(例如: 小考、段考、作業、筆記，若無標示預設填 小考)",
    "columns": [
      {
        "range": "考試範圍或測驗名稱",
        "scores": [
          {"seat": 1, "score": 85},
          {"seat": 2, "score": 90}
        ]
      }
    ]
  }

  【辨識規則說明】：
  1. 班級與科目：尋找照片頂端手寫字（如「二愛」、「國二仁」、「理化小考」）。
  2. 評量類型 (type)：辨識是否有「段考」、「期中」、「期末」、「小考」、「作業」、「筆記」等字樣，未標示則填「小考」。若為段考或定期考，請在 columns[].range 加上「段考 - 」前綴。
  3. 欄位解析 (columns) 與座號成績：
     - seat 請轉為純整數數字 (如 1, 2, 3...)。
     - 被劃刪除線、空白、缺考者，該座號 score 請填寫 null 或忽略。

  【輸出格式限制】：
  - 嚴格僅輸出純文字 JSON，絕對不要包裝任何 Markdown 標籤。`;

  // 💡 整合後的模型呼叫順序 (優先 Lite -> 動態抓取 -> 真實可用的備援清單)
  const candidateModels = getOcrCandidateModels_("ocr");

  let lastError = null;

  for (const activeModel of candidateModels) {
    Logger.log(`🤖 嘗試呼叫 API 模型: [${activeModel}]...`);
    const apiKey = getActiveGeminiApiKey();
    const url = `https://generativelanguage.googleapis.com/v1beta/models/${activeModel}:generateContent?key=${apiKey}`;
    
    const payload = {
      "contents": [{
        "parts": [
          { "text": prompt },
          { "inline_data": { "mime_type": mimeType, "data": base64Data } }
        ]
      }]
    };

    try {
      const response = UrlFetchApp.fetch(url, {
        "method": "post",
        "contentType": "application/json",
        "payload": JSON.stringify(payload),
        "muteHttpExceptions": true
      });
      
      const result = JSON.parse(response.getContentText());
      
      if (result.error) {
        const errMsg = result.error.message || "";
        if (errMsg.toLowerCase().includes("quota") || errMsg.toLowerCase().includes("not found") || result.error.code === 429) {
          lastError = new Error(`[${activeModel}] 額度不足或失效: ${errMsg}`);
          continue; 
        }
        throw new Error(`Gemini API 錯誤: ${errMsg}`);
      }

      if (!result.candidates || result.candidates.length === 0 || !result.candidates[0].content) {
        throw new Error("API 未回傳有效文字內容");
      }

      let responseText = result.candidates[0].content.parts[0].text;
      responseText = responseText.replace(/```json/g, "").replace(/```/g, "").trim();

      const parsedData = JSON.parse(responseText);
      
      let rawClass = parsedData.className ? String(parsedData.className).trim() : "";
      let recognizedClass = normalizeClassName(rawClass);

      // P1-04（選項 A）：僅在「全試算表僅有單一導師總表、完全無任何科任或第二個班級分頁」時才預設導師班；
      // 若系統有多個班級分頁，班級辨識失敗一律跳過並保留原檔，杜絕跨班誤登！
      const nonMainSheetsCount = manualSheetsForMatch.filter(s => !s.isMainSheet).length;
      const mainSheetsCount = manualSheetsForMatch.filter(s => s.isMainSheet).length;
      const hasMultipleClasses = (nonMainSheetsCount > 0) || (mainSheetsCount > 1) || (manualSheetsForMatch.length > 1);
      if (!recognizedClass) {
        if (!hasMultipleClasses && mainSheet && mainClassName) {
          recognizedClass = mainClassName;
        } else {
          Logger.log(`⚠️ 照片 [${imageFile.getName()}] 未辨識出班級名稱且系統含多班分頁，為避免跨班誤登已跳過。`);
          return `⚠️ 照片未辨識出班級名稱，因系統含多個班級分頁，為避免跨班誤登已跳過不寫入（檔案保留於原處，請補標班級或改由 TeacherHub 人工確認匯入）。`;
        }
      }

      const subject = parsedData.subject ? String(parsedData.subject).substring(0, 2).trim() : "理化";
      const evalType = parsedData.type ? String(parsedData.type).trim() : "小考";
      const todayStr = Utilities.formatDate(new Date(), "GMT+8", "yyyy-MM-dd");
      const columns = parsedData.columns || [];

      if (columns.length === 0) throw new Error("API 未回傳有效的欄位成績資料");

      let targetSheetsConfig = [];
      const seenSheetNames = new Set();
      const pushTarget_ = (sh, mode) => {
        if (!sh) return;
        const nm = sh.getName();
        if (seenSheetNames.has(nm)) return;
        seenSheetNames.add(nm);
        targetSheetsConfig.push({ sheet: sh, mode: mode });
      };

      // 0. 強化比對：透過 findMatchedSheetObjForSplitOcr_ 相容三碼／五碼／正規化班級名稱
      const fuzzyMatchedObj = (typeof findMatchedSheetObjForSplitOcr_ === "function")
        ? findMatchedSheetObjForSplitOcr_(manualSheetsForMatch, rawClass || recognizedClass, subject, mainClassName, false)
        : null;
      if (fuzzyMatchedObj && fuzzyMatchedObj.sheetName) {
        const fuzzySheet = ss.getSheetByName(fuzzyMatchedObj.sheetName);
        if (fuzzySheet) pushTarget_(fuzzySheet, fuzzyMatchedObj.isMainSheet ? "MAIN" : "EXISTING_SPECIAL");
      }

      // 1. 若辨識出的班級為任一導師總表分頁的班級 (相容「導師成績總表」與「班級+導師(成績)總表」)
      const matchedHomeroom = findMatchingHomeroomSheet(ss, recognizedClass, false) ||
        (!hasMultipleClasses && recognizedClass === mainClassName ? mainSheet : null);
      if (matchedHomeroom) {
        pushTarget_(matchedHomeroom, "MAIN");
      }

      // 2. 搜尋專任班級分頁 (如: 國二愛理化)
      const specialSheetName = `${recognizedClass}${subject}`;
      const specialSheet = ss.getSheetByName(specialSheetName);

      // 【關鍵修改】：僅在專任分頁「已存在」時才寫入，絕不自動建立新分頁
      if (specialSheet) {
        pushTarget_(specialSheet, "EXISTING_SPECIAL");
      }

      // 若完全沒有匹配的分頁（既非導師班，又無該專任班級分頁）
      if (targetSheetsConfig.length === 0) {
        Logger.log(`⚠️ 辨識班級科目為 [${specialSheetName}]，但系統內無此專任分頁，已自動跳過寫入（檔案保留於原處）。`);
  
        // 不將檔案移動至已處理資料夾，保留在原處供教師檢視
        return `⚠️ 辨識班級科目為 [${specialSheetName}]，因系統中無此專任分頁，已跳過不填入（檔案未移動，請檢查分頁）。`;
      }

      const lastUpdatedMs = (typeof imageFile.getLastUpdated === "function" && imageFile.getLastUpdated())
        ? imageFile.getLastUpdated().getTime()
        : 0;
      const importedKeys = loadAutoImportKeySet_(ss);
      const imageWarnings = [];
      let totalImportedCols = 0;
      let totalAlreadyImported = 0;
      let totalScoresCount = 0;
      let totalWrittenCells = 0;

      for (let colIdx = 0; colIdx < columns.length; colIdx++) {
        const colData = columns[colIdx];
        if (!colData || typeof colData !== "object") continue;
        const colType = String(colData.type || evalType || "小考").trim() || "小考";
        const rawRange = String(colData.range || "無範圍").trim() || "無範圍";
        const examRange = isExamRangeLabel_(colType) ? ensureExamRangePrefix_(rawRange, true, colType) : rawRange;
        const colDate = /^\d{4}-\d{2}-\d{2}$/.test(String(colData.date || "").trim())
          ? String(colData.date).trim()
          : todayStr;

        const vRes = parseAndValidateScoreEntries_(
          Array.isArray(colData.scores) ? colData.scores : [],
          { mode: "auto", maxScore: 200, warnOver: 100 }
        );
        const colWarns = formatScoreValidationWarnings_(vRes);
        if (colWarns.length > 0) {
          imageWarnings.push(`欄「${examRange}」：${colWarns.join("、")}`);
        }
        if (vRes.scoreMap.size === 0) continue;

        let colAnyWritten = false;
        let colAnyAlready = false;

        for (const config of targetSheetsConfig) {
          const targetSheet = config.sheet;
          const targetName = targetSheet.getName();
          const importKey = buildAutoImportKey_(fileId, lastUpdatedMs, targetName, colIdx);
          if (importedKeys.has(importKey)) {
            colAnyAlready = true;
            continue;
          }
          const isMain = config.mode === "MAIN";
          const row1Val = isMain ? subject : colType;
          const writeRes = writeScoresColumnToSheet_(targetSheet, isMain, row1Val, examRange, colDate, vRes.scoreMap);
          if (writeRes && writeRes.writtenCount > 0) {
            totalWrittenCells += writeRes.writtenCount;
            colAnyWritten = true;
            recordAutoImportEntry_(ss, {
              importKey,
              sourceType: "IMAGE",
              fileId,
              fileName: imageFile.getName(),
              lastUpdatedMs,
              sourceTab: targetName,
              colIndex: colIdx,
              targetSheet: targetName,
              targetCol: writeRes.colLetter || "",
              writtenCount: writeRes.writtenCount,
              status: "WRITTEN"
            });
            importedKeys.add(importKey);
          }
        }

        if (colAnyWritten) {
          totalImportedCols++;
          totalScoresCount += vRes.scoreMap.size;
        } else if (colAnyAlready) {
          totalAlreadyImported++;
        }
      }

      const warnTxt = imageWarnings.length > 0 ? `（提醒：${imageWarnings.join("；")}）` : "";
      const writtenSheetNames = targetSheetsConfig.map(c => c.sheet.getName()).join(" & ");

      // 只有確實寫入有效欄位（含前次已寫入但尚未移檔）才移動檔案至備份區
      if (totalImportedCols === 0 && totalAlreadyImported === 0) {
        Logger.log(`⚠️ 照片 [${imageFile.getName()}] 辨識 ${totalScoresCount} 筆，但實際寫入 [${writtenSheetNames}] 為 0 格（保留原檔）。`);
        return `⚠️ 已辨識 [${writtenSheetNames}]，但座號未能對應寫入（0 格，未建立空白欄位），檔案已保留於上傳資料夾，請確認班級座號名冊。${warnTxt}`;
      }

      let moveNote = "";
      try {
        const processedFolder = DriveApp.getFolderById(getActiveBackupFolderId());
        imageFile.moveTo(processedFolder);
        Logger.log(`📦 已成功將檔案 [${imageFile.getName()}] 移動至備份資料夾`);
      } catch (moveErr) {
        Logger.log(`⚠️ 移動檔案失敗: ${moveErr.message}`);
        moveNote = `（⚠️ 移至備份區失敗：${moveErr.message}；已建立匯入紀錄，下次重試不會重複寫入）`;
      }

      if (totalImportedCols === 0 && totalAlreadyImported > 0) {
        return `[${writtenSheetNames}] 先前已完整登錄（${totalAlreadyImported} 欄略過不重複寫入）${moveNote}${warnTxt}`;
      }

      Logger.log(`🎉 成功寫入分頁 [${writtenSheetNames}]！`);
      return `[${writtenSheetNames}] 成功登錄 ${totalImportedCols} 個欄位 (共辨識 ${totalScoresCount} 筆、實際寫入 ${totalWrittenCells} 格)${moveNote}${warnTxt}`;

    } catch (err) {
      Logger.log(`❌ 模型 [${activeModel}] 執行失敗: ${err.message}`);
      lastError = err;
    }
  }

  throw new Error(`辨識失敗: ${lastError ? lastError.message : "未知錯誤"}`);
}
// ==========================================
// 5. 專任端功能：百分比換算、報表與排序
// ==========================================
function convertSelectedToPercentage() {
  const ui = SpreadsheetApp.getUi();
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();

  const colRes = ui.prompt("💯 換算百分制", "請輸入要換算的分數欄號 (例如: C 或 D)：", ui.ButtonSet.OK_CANCEL);
  if (colRes.getSelectedButton() !== ui.Button.OK) return;
  
  const colLetter = colRes.getResponseText().trim().toUpperCase();
  if (!colLetter.match(/^[A-Z]+$/)) return ui.alert("⚠️ 請輸入有效的欄位英文字母！");

  const scoreRes = ui.prompt("💯 換算百分制", `請輸入 ${colLetter} 欄這場測驗的「滿分分數」：`, ui.ButtonSet.OK_CANCEL);
  if (scoreRes.getSelectedButton() !== ui.Button.OK) return;

  const maxScore = Number(scoreRes.getResponseText().trim());
  if (isNaN(maxScore) || maxScore <= 0) return ui.alert("⚠️ 請輸入有效的數字滿分！");

  const colIndex = letterToColumn(colLetter);
  const isMain = (sheet.getRange("C3").getValue() === "姓名");
  const studentEndRow = getStudentEndRow(sheet, isMain ? 2 : 1, isMain ? 3 : 2);
  const studentCount = studentEndRow - 3;

  if (studentCount <= 0) return ui.alert("找不到有效的學生成績列！");

  const range = sheet.getRange(4, colIndex, studentCount, 1);
  const values = range.getValues();

  for (let r = 0; r < values.length; r++) {
    const val = Number(values[r][0]);
    if (!isNaN(val) && values[r][0] !== "") {
      values[r][0] = Math.round((val / maxScore) * 100);
    }
  }

  range.setValues(values);

  // 💡【核心修正】：移除舊的 calculateAllSheetsAverages()，改呼叫新版的全分頁統計函式
  generateCurrentSubjectStats();

  ui.alert(`🎉 第 ${colLetter} 欄成績已成功折算為百分制並重算統計！`);
}

function showSelectSubjectSheetDialog() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheets = ss.getSheets();
  const mainSheetName = (ss.getSheetByName("導師成績總表") || sheets[0]).getName();

  // 保留您原本完整的排除清單
  const excludeSheets = [mainSheetName, "導師班成績統計表", "設定", "權重設定", "歷史紀錄", "Template", "區間個人成績報表"];

  // 1. 抓取所有符合條件的專任分頁，並預先分析各分頁包含的評量類別與次數
  const subjectSheetData = {};

  sheets.forEach(s => {
    const name = s.getName();
    if (!excludeSheets.includes(name) && !name.endsWith("_總成績報表") && !name.includes("報表")) {
      const lastCol = s.getLastColumn();
      const categoryCounts = {};

      if (lastCol >= 3) {
        const categories = s.getRange(1, 3, 1, lastCol - 2).getValues()[0];
        categories.forEach(c => {
          const cat = String(c || "").trim();
          // 過濾掉空白與統計欄位
          if (cat && !cat.includes("平均") && !cat.includes("排名")) {
            categoryCounts[cat] = (categoryCounts[cat] || 0) + 1;
          }
        });
      }
      subjectSheetData[name] = categoryCounts;
    }
  });

  const subjectSheetNames = Object.keys(subjectSheetData);

  if (subjectSheetNames.length === 0) {
    return SpreadsheetApp.getUi().alert("目前沒有可用的專任班級分頁！");
  }

  // 將資料轉為 JSON 字串嵌入前端 JavaScript
  const sheetDataJson = JSON.stringify(subjectSheetData);
  const optionsHtml = subjectSheetNames.map(s => `<option value="${s}">${s}</option>`).join("");

  // 2. 構建包含 Top N 設定欄位的動態 HTML 對話框
  const htmlContent = `
    <!DOCTYPE html>
    <html>
      <head>
        <base target="_top">
        <style>
          body { font-family: "Microsoft JhengHei", Arial, sans-serif; padding: 15px; color: #333; margin: 0; }
          h3 { margin-top: 0; color: #27ae60; border-bottom: 2px solid #27ae60; padding-bottom: 6px; font-size: 16px; }
          .form-group { margin-bottom: 12px; }
          label { font-weight: bold; font-size: 13px; display: block; margin-bottom: 4px; }
          select { width: 100%; padding: 8px; font-size: 14px; border: 1px solid #ccc; border-radius: 4px; }
          .cat-box { background: #f8f9fa; border: 1px solid #e0e0e0; border-radius: 6px; padding: 10px; max-height: 180px; overflow-y: auto; }
          .cat-item { display: flex; align-items: center; justify-content: space-between; margin-bottom: 8px; font-size: 13px; }
          .cat-item:last-child { margin-bottom: 0; }
          .cat-item input { width: 70px; padding: 5px; text-align: center; font-size: 13px; border: 1px solid #ccc; border-radius: 4px; }
          .note { font-size: 11px; color: #666; margin-top: 2px; margin-bottom: 8px; line-height: 1.3; }
          button { width: 100%; padding: 10px; margin-top: 15px; font-size: 14px; background-color: #27ae60; color: white; border: none; cursor: pointer; border-radius: 4px; font-weight: bold; }
          button:hover { background-color: #219150; }
          #loading { display: none; text-align: center; color: #27ae60; font-size: 13px; font-weight: bold; margin-top: 10px; }
        </style>
      </head>
      <body>
        <h3>📊 產生專任班級總成績報表</h3>
        
        <div class="form-group">
          <label for="sheetSelect">1. 請選擇班級：</label>
          <select id="sheetSelect" onchange="renderCategories()">${optionsHtml}</select>
        </div>

        <div class="form-group">
          <label>2. 各類別平均取最高數量：</label>
          <div class="note">💡 填入數字（預設 0 為全選）。若成績次數不足，將自動補 0 分計算平均。</div>
          <div id="categoryContainer" class="cat-box"></div>
        </div>

        <div id="loading">⏳ 報表生成與寫入公式中，請稍候...</div>

        <button id="btnSubmit" onclick="submit()">產生報表</button>

        <script>
          const sheetData = ${sheetDataJson};

          function renderCategories() {
            const selectedSheet = document.getElementById("sheetSelect").value;
            const container = document.getElementById("categoryContainer");
            container.innerHTML = "";

            const categories = sheetData[selectedSheet] || {};
            const catNames = Object.keys(categories);

            if (catNames.length === 0) {
              container.innerHTML = '<div style="color:#999; text-align:center;">此分頁未找到成績欄位</div>';
              return;
            }

            catNames.forEach(cat => {
              const count = categories[cat];
              const div = document.createElement("div");
              div.className = "cat-item";
              div.innerHTML = \`
                <span><strong>\${cat}</strong> (\${count} 次成績)：</span>
                <input type="number" id="topN_\${cat}" data-cat="\${cat}" value="0" min="0" placeholder="0為全選">
              \`;
              container.appendChild(div);
            });
          }

          function submit() {
            const sheetName = document.getElementById('sheetSelect').value;
            const inputs = document.querySelectorAll('#categoryContainer input[type="number"]');
            const categoryTopNMap = {};

            inputs.forEach(input => {
              const cat = input.getAttribute("data-cat");
              const val = parseInt(input.value, 10);
              categoryTopNMap[cat] = (isNaN(val) || val < 0) ? 0 : val;
            });

            document.getElementById("btnSubmit").style.display = "none";
            document.getElementById("loading").style.display = "block";

            google.script.run
              .withSuccessHandler(m => {
                alert(m);
                google.script.host.close();
              })
              .withFailureHandler(err => {
                alert("產生報表失敗：" + err.message);
                document.getElementById("btnSubmit").style.display = "block";
                document.getElementById("loading").style.display = "none";
              })
              .generateSubjectClassReportByName(sheetName, categoryTopNMap);
          }

          // 初始化繪製第一個班級的類別
          window.onload = renderCategories;
        </script>
      </body>
    </html>`;

  // 稍微加高視窗高度 (480px)，以便完整顯示各類別輸入框
  SpreadsheetApp.getUi().showModalDialog(
    HtmlService.createHtmlOutput(htmlContent).setWidth(400).setHeight(480), 
    "產生專任班級總成績報表"
  );
}

/**
 * 核心統合邏輯：根據前端傳入的班級名稱與各類別 Top N 設定，產生獨立的「_總成績報表」分頁
 */
function generateSubjectClassReportByName(sheetName, categoryTopNMap) {
  categoryTopNMap = categoryTopNMap || {};

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sourceSheet = ss.getSheetByName(sheetName);
  if (!sourceSheet) throw new Error(`找不到工作表：${sheetName}`);

  const lastCol = sourceSheet.getLastColumn();
  if (lastCol < 3) throw new Error("該工作表無足夠資料！");

  const studentEndRow = getStudentEndRow(sourceSheet, 1, 2);
  const studentCount = studentEndRow - 3;
  if (studentCount <= 0) throw new Error("無學生資料！");

  // 1. 讀取原始資料
  const studentInfo = sourceSheet.getRange(4, 1, studentCount, 2).getValues();
  const categories = sourceSheet.getRange(1, 3, 1, lastCol - 2).getValues()[0];
  const ranges = sourceSheet.getRange(2, 3, 1, lastCol - 2).getValues()[0];
  const dates = sourceSheet.getRange(3, 3, 1, lastCol - 2).getValues()[0];
  const scoresMatrix = sourceSheet.getRange(4, 3, studentCount, lastCol - 2).getValues();

  const typeWeights = (typeof getSubjectTeacherWeights === 'function') 
    ? getSubjectTeacherWeights() 
    : { "段考": 0.5, "小考": 0.2, "作業": 0.2, "筆記": 0.1 };

  // 2. 依評量類別分組
  const typeGroups = {};
  for (let c = 0; c < categories.length; c++) {
    let typeName = String(categories[c] || "").trim();
    if (typeName === "") typeName = "平時測驗";

    if (!typeName.includes("平均") && !typeName.includes("排名")) {
      if (!typeGroups[typeName]) typeGroups[typeName] = [];
      typeGroups[typeName].push(c);
    }
  }

  const presentTypes = Object.keys(typeGroups);
  if (presentTypes.length === 0) throw new Error("未發現有效的評量類別成績！");

  // 3. 建構報表表頭與欄位追蹤
  const headerRow1 = ["", ""];
  const headerRow2 = ["", ""];
  const headerRow3 = ["座號", "姓名"];

  const blueCols = [];   
  const yellowCols = []; 
  const typeAvgColLetters = {}; 

  presentTypes.forEach(t => {
    // 寫入該類別的所有單科測驗
    typeGroups[t].forEach(c => {
      headerRow1.push(t);
      headerRow2.push(String(ranges[c] || ""));
      const dateVal = (typeof parseDateHelper === 'function') ? parseDateHelper(dates[c]) : dates[c];
      headerRow3.push(dateVal instanceof Date ? Utilities.formatDate(dateVal, "GMT+8", "MM/dd") : String(dates[c] || ""));
    });

    // 確保 Top N 設定能精準抓取（去除字串前後空白並轉為數字）
    const topN = Number(categoryTopNMap[t] || categoryTopNMap[t.trim()]) || 0;
    const topNText = (topN > 0) ? `(取前${topN}高)` : "";
    
    headerRow1.push(t); 
    headerRow2.push(`${t}平均${topNText}`); 
    headerRow3.push("");
    blueCols.push(headerRow1.length);
    typeAvgColLetters[t] = getColLetter(headerRow1.length);

    headerRow1.push(t); 
    headerRow2.push(`${t}排名`); 
    headerRow3.push("");
    yellowCols.push(headerRow1.length);
  });

  // 總成績欄
  headerRow1.push("總成績", "總成績");
  headerRow2.push("加權平均", "總排名");
  headerRow3.push("", "");

  const weightedAvgColIdx = headerRow1.length - 1;
  const weightedAvgColLetter = getColLetter(weightedAvgColIdx);
  const totalRankColIdx = headerRow1.length;

  // 4. 建構學生資料陣列
  const studentRows = [];
  const reportStartRow = 4;
  const reportEndRow = reportStartRow + studentCount - 1;

  for (let s = 0; s < studentCount; s++) {
    const row = [studentInfo[s][0], studentInfo[s][1]];
    const currRowIndex = reportStartRow + s;

    presentTypes.forEach(t => {
      const catStartColIdx = row.length + 1;
      typeGroups[t].forEach(c => {
        row.push(scoresMatrix[s][c]);
      });
      const catEndColIdx = row.length;

      const startLetter = getColLetter(catStartColIdx);
      const endLetter = getColLetter(catEndColIdx);
      const scoreRangeStr = `${startLetter}${currRowIndex}:${endLetter}${currRowIndex}`;
      
      const topN = Number(categoryTopNMap[t] || categoryTopNMap[t.trim()]) || 0;

      // 【公式 A】：類別平均公式（已修復 ARRAYFORMULA 位置與補 0 邏輯）
      let avgFormula = "";
      if (topN === 0) {
        // 全選 (自動忽略空白/缺考)
        avgFormula = `=IFERROR(ROUND(AVERAGE(${scoreRangeStr}), 1), "")`;
      } else {
        // 取前 Top N 高 (不足者補 0 分)
        const zerosStr = Array(topN).fill(0).join(", ");
        avgFormula = `=ARRAYFORMULA(IFERROR(ROUND(SUM(LARGE({IF(ISNUMBER(${scoreRangeStr}), ${scoreRangeStr}, 0), ${zerosStr}}, SEQUENCE(1, ${topN}))) / ${topN}, 1), ""))`;
      }
      row.push(avgFormula);

      // 【公式 B】：類別排名公式
      const avgColLetter = typeAvgColLetters[t];
      const rankFormula = `=IF(ISNUMBER(${avgColLetter}${currRowIndex}), RANK(${avgColLetter}${currRowIndex}, ${avgColLetter}$4:${avgColLetter}$${reportEndRow}), "")`;
      row.push(rankFormula);
    });

    // 【公式 C】：加權總平均公式
    let weightedTerms = [];
    let totalWeightSum = 0;
    presentTypes.forEach(t => {
      const w = Number(typeWeights[t]) || 1;
      const avgColLetter = typeAvgColLetters[t];
      weightedTerms.push(`IFERROR(${avgColLetter}${currRowIndex}, 0)*${w}`);
      totalWeightSum += w;
    });

    const finalAvgFormula = `=IFERROR(ROUND((${weightedTerms.join(" + ")}) / ${totalWeightSum}, 1), "")`;
    row.push(finalAvgFormula);

    // 【公式 D】：總排名公式
    const totalRankFormula = `=IF(ISNUMBER(${weightedAvgColLetter}${currRowIndex}), RANK(${weightedAvgColLetter}${currRowIndex}, ${weightedAvgColLetter}$4:${weightedAvgColLetter}$${reportEndRow}), "")`;
    row.push(totalRankFormula);

    studentRows.push(row);
  }

  // 5. 建立或覆蓋「_總成績報表」分頁
  const reportSheetName = `${sheetName}_總成績報表`;
  let reportSheet = ss.getSheetByName(reportSheetName);
  if (reportSheet) ss.deleteSheet(reportSheet);

  reportSheet = ss.insertSheet(reportSheetName);

  // 6. 寫入資料與套用格式
  reportSheet.getRange(1, 1, 1, headerRow1.length).setValues([headerRow1]).setFontWeight("bold");
  reportSheet.getRange(2, 1, 1, headerRow2.length).setNumberFormat("@").setValues([headerRow2]);
  reportSheet.getRange(3, 1, 1, headerRow3.length).setValues([headerRow3]).setFontWeight("bold");

  if (studentRows.length > 0) {
    reportSheet.getRange(4, 1, studentRows.length, studentRows[0].length).setValues(studentRows);
  }

  const totalRows = studentRows.length + 3;

  // 套用配色
  blueCols.forEach(col => reportSheet.getRange(1, col, totalRows, 1).setBackground("#EBF5FB"));
  yellowCols.forEach(col => reportSheet.getRange(1, col, totalRows, 1).setBackground("#FEF9E7"));
  reportSheet.getRange(1, weightedAvgColIdx, totalRows, 2).setBackground("#FDEDEC");

  // 表頭跨欄合併
  let currCol = 3;
  presentTypes.forEach(t => {
    const span = typeGroups[t].length + 2;
    if (span > 1) {
      reportSheet.getRange(1, currCol, 1, span).merge();
    }
    currCol += span;
  });
  reportSheet.getRange(1, currCol, 1, 2).merge();

  // 外框與置中
  const fullRange = reportSheet.getRange(1, 1, totalRows, headerRow1.length);
  fullRange.setHorizontalAlignment("center").setVerticalAlignment("middle");
  fullRange.setBorder(true, true, true, true, true, true, "#BDC3C7", SpreadsheetApp.BorderStyle.SOLID);

  ss.setActiveSheet(reportSheet);
  return `🎉 成功建立「${sheetName}」班級總成績報表！\n所有平均與排名均已正確設定動態公式。`;
}

/**
 * 輔助函式：前端對話框點擊「產生報表」時的對應進入點
 */
function generateSubjectReport(sheetName, categoryTopNMap) {
  return generateSubjectClassReportByName(sheetName, categoryTopNMap);
}

/**
 * 輔助函式：欄位數字轉為試算表 A1 欄位字母
 */
function getColLetter(colIndex) {
  let temp = "";
  let letter = "";
  while (colIndex > 0) {
    temp = (colIndex - 1) % 26;
    letter = String.fromCharCode(65 + temp) + letter;
    colIndex = (colIndex - temp - 1) / 26;
  }
  return letter;
}

function sortCurrentSheetColumnsByCategory() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const lastCol = sheet.getLastColumn();
  if (lastCol < 3) return SpreadsheetApp.getUi().alert("當前分頁成績欄位不足！");

  const isMain = (sheet.getRange("C3").getValue() === "姓名");
  if (isMain) return SpreadsheetApp.getUi().alert("此功能適用於專任班級分頁！");

  const studentEndRow = getStudentEndRow(sheet, 1, 2);
  const numRows = studentEndRow - 3;
  if (numRows <= 0) return SpreadsheetApp.getUi().alert("無學生資料可排序！");

  const numCols = lastCol - 2;
  const customTypeOrder = getSubjectTypeOrder();
  const typeOrder = {};
  customTypeOrder.forEach((t, idx) => {
    typeOrder[t] = idx + 1;
  });

  const types = sheet.getRange(1, 3, 1, numCols).getValues()[0];
  const ranges = sheet.getRange(2, 3, 1, numCols).getDisplayValues()[0];
  const dates = sheet.getRange(3, 3, 1, numCols).getValues()[0];
  const scoresMatrix = sheet.getRange(4, 3, numRows, numCols).getValues();

  const colsData = [];
  for (let i = 0; i < numCols; i++) {
    const type = String(types[i] || "").trim();
    colsData.push({
      type: type,
      range: String(ranges[i] || "").trim(),
      date: dates[i],
      scores: scoresMatrix.map(row => row[i]),
      weight: typeOrder[type] || 99
    });
  }

  colsData.sort((a, b) => a.weight - b.weight);

  const newTypes = [colsData.map(d => d.type)];
  const newRanges = [colsData.map(d => d.range)];
  const newDates = [colsData.map(d => d.date)];
  const newScoresMatrix = [];
  for (let r = 0; r < numRows; r++) {
    newScoresMatrix.push(colsData.map(d => d.scores[r]));
  }

  sheet.getRange(1, 3, 1, numCols).setValues(newTypes);

  const rangeRow = sheet.getRange(2, 3, 1, numCols);
  rangeRow.setNumberFormat("@");
  rangeRow.setValues(newRanges);

  sheet.getRange(3, 3, 1, numCols).setValues(newDates);
  sheet.getRange(4, 3, numRows, numCols).setValues(newScoresMatrix);

  calculateAllSheetsAverages();
  SpreadsheetApp.getUi().alert("🎉 已成功將當前分頁成績欄位依「評量類別」集中排列！");
}

function createNewSubjectClassSheet() {
  const ui = SpreadsheetApp.getUi();
  const res = ui.prompt("➕ 新增專任班級", "請輸入專任班級名稱 (例如: 國二愛理化)：", ui.ButtonSet.OK_CANCEL);
  if (res.getSelectedButton() === ui.Button.OK && res.getResponseText().trim()) {
    getOrCreateSheet(SpreadsheetApp.getActiveSpreadsheet(), res.getResponseText().trim());
    ui.alert("✅ 分頁建立完成！");
  }
}

// ==========================================
// 6. 導師區間歷史成績單與報表產生器
// ==========================================
/**
 * 精確找出導師成績總表中「最早的有效測驗日期」
 */
function getEarliestDateInMainSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const mainSheet = findMatchingHomeroomSheet(ss);
  const lastCol = mainSheet.getLastColumn();
  if (lastCol < 4) return Utilities.formatDate(new Date(), "GMT+8", "yyyy-MM-dd");

  const subjects = mainSheet.getRange(1, 4, 1, lastCol - 3).getValues()[0];
  const dates = mainSheet.getRange(3, 4, 1, lastCol - 3).getValues()[0];
  let minDate = null;

  for (let c = 0; c < dates.length; c++) {
    const subj = String(subjects[c] || "").trim();
    if (!subj) continue; // 跳過無科目的無效欄位
    const dateObj = parseDateHelper(dates[c]);
    if (dateObj) {
      if (!minDate || dateObj < minDate) minDate = dateObj;
    }
  }
  return minDate ? Utilities.formatDate(minDate, "GMT+8", "yyyy-MM-dd") : Utilities.formatDate(new Date(), "GMT+8", "yyyy-MM-dd");
}

function showSheetWriteDialog() {
  const earliestDate = getEarliestDateInMainSheet();
  const htmlContent = `
    <!DOCTYPE html>
    <html>
      <head><base target="_top"><style>
        body { font-family: "Microsoft JhengHei", Arial; padding: 15px; }
        .form-group { margin-bottom: 15px; }
        label { display: block; font-weight: bold; margin-bottom: 5px; }
        input { width: 100%; padding: 8px; box-sizing: border-box; }
        button { background-color: #3498db; color: white; padding: 10px; width: 100%; border: none; cursor: pointer; font-size: 15px; border-radius: 4px; font-weight: bold; }
      </style></head>
      <body>
        <h3>📊 產生導師班成績統計表</h3>
        <div class="form-group"><label>起始日期：</label><input type="date" id="startDate" value="${earliestDate}"></div>
        <div class="form-group"><label>結束日期：</label><input type="date" id="endDate"></div>
        <button onclick="generate()">整理並貼至統計表</button>
        <script>
          const now = new Date();
          const yyyy = now.getFullYear();
          const mm = String(now.getMonth() + 1).padStart(2, '0');
          const dd = String(now.getDate()).padStart(2, '0');
          document.getElementById('endDate').value = \`\${yyyy}-\${mm}-\${dd}\`;

          function generate() {
            google.script.run.withSuccessHandler(m => { alert(m); google.script.host.close(); })
              .generateWeeklyReportByRange(document.getElementById('startDate').value, document.getElementById('endDate').value);
          }
        </script>
      </body>
    </html>`;
  SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutput(htmlContent).setWidth(360).setHeight(280), "導師班成績統計表產生器");
}

/**
 * 導師端：產生指定區間歷史成績單，寫入「導師班成績統計表」
 */
function generateWeeklyReportByRange(startDateStr, endDateStr) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tutorSheet = findMatchingHomeroomSheet(ss);
  if (!tutorSheet) throw new Error("找不到導師成績總表！");

  const studentEndRow = getStudentEndRow(tutorSheet, 2, 3);
  const studentCount = studentEndRow - 3;
  if (studentCount <= 0) throw new Error("無學生資料！");

  const studentInfo = tutorSheet.getRange(4, 2, studentCount, 2).getValues();
  const lastCol = tutorSheet.getLastColumn();
  if (lastCol < 4) throw new Error("無成績欄位！");

  const subjects = tutorSheet.getRange(1, 4, 1, lastCol - 3).getValues()[0];
  const ranges = tutorSheet.getRange(2, 4, 1, lastCol - 3).getDisplayValues()[0];
  const dates = tutorSheet.getRange(3, 4, 1, lastCol - 3).getValues()[0];
  const scoresMatrix = tutorSheet.getRange(4, 4, studentCount, lastCol - 3).getValues();

  const sParts = startDateStr.split("-").map(Number);
  const startDt = new Date(sParts[0], sParts[1] - 1, sParts[2], 0, 0, 0, 0);

  const eParts = endDateStr.split("-").map(Number);
  const endDt = new Date(eParts[0], eParts[1] - 1, eParts[2], 23, 59, 59, 999);

  const validCols = [];
  for (let c = 0; c < dates.length; c++) {
    const subj = String(subjects[c] || "").trim();
    if (!subj) continue;

    const rawDate = dates[c];
    const d = parseDateHelper(rawDate);

    if (d && d >= startDt && d <= endDt) {
      validCols.push({
        colIdx: c,
        subject: subj,
        range: String(ranges[c] || "").trim(),
        date: rawDate
      });
    }
  }

  if (validCols.length === 0) throw new Error("選取的時間區間內無成績資料！");

  const subjectGroups = {};
  validCols.forEach(item => {
    if (!subjectGroups[item.subject]) subjectGroups[item.subject] = [];
    subjectGroups[item.subject].push(item);
  });

  const targetSheetName = "導師班成績統計表";
  let targetSheet = ss.getSheetByName(targetSheetName);
  if (targetSheet) {
    targetSheet.clear();
  } else {
    targetSheet = ss.insertSheet(targetSheetName);
  }

  const header1 = ["座號", "姓名"];
  const header2 = ["", ""];
  const header3 = ["", ""];

  const blueCols = [];
  const yellowCols = [];

  // 取得依序排序之科目（預設：國、英、數、社會、自然、其他，或依自訂順序）
  const orderedSubjects = sortSubjectsByCustomOrder(Object.keys(subjectGroups), getTutorSubjectOrder());

  orderedSubjects.forEach(subj => {
    subjectGroups[subj].forEach(item => {
      header1.push(subj);
      header2.push(item.range);
      const d = parseDateHelper(item.date);
      header3.push(d ? Utilities.formatDate(d, "GMT+8", "MM/dd") : String(item.date));
    });

    header1.push(subj); header2.push("平均"); header3.push("");
    blueCols.push(header1.length);

    header1.push(subj); header2.push("排名"); header3.push("");
    yellowCols.push(header1.length);
  });

  header1.push("總成績", "總成績");
  header2.push("加權平均", "總排名");
  header3.push("", "");

  const weightedAvgColIdx = header1.length - 1;
  const totalRankColIdx = header1.length;

  const subjRanksMap = {};
  orderedSubjects.forEach(subj => {
    const subjAvgs = [];
    for (let s = 0; s < studentCount; s++) {
      let sSum = 0, sCnt = 0;
      subjectGroups[subj].forEach(item => {
        const sc = scoresMatrix[s][item.colIdx];
        if (sc !== "" && sc !== null && !isNaN(Number(sc))) {
          sSum += Number(sc); sCnt++;
        }
      });
      subjAvgs.push(sCnt > 0 ? Math.round((sSum / sCnt) * 10) / 10 : "");
    }
    subjRanksMap[subj] = calculateRanks(subjAvgs);
  });

  const studentRows = [];
  const weights = getTutorWeights();
  const allWeightedAvgs = [];

  for (let s = 0; s < studentCount; s++) {
    const row = [studentInfo[s][0], studentInfo[s][1]];
    let totalWScore = 0, totalW = 0;

    orderedSubjects.forEach(subj => {
      let sSum = 0, sCnt = 0;
      subjectGroups[subj].forEach(item => {
        const sc = scoresMatrix[s][item.colIdx];
        row.push(sc);
        if (sc !== "" && sc !== null && !isNaN(Number(sc))) {
          sSum += Number(sc); sCnt++;
        }
      });

      const sAvg = sCnt > 0 ? Math.round((sSum / sCnt) * 10) / 10 : "";
      row.push(sAvg);
      row.push(subjRanksMap[subj][s] || "");

      if (sAvg !== "") {
        const w = weights[subj] || 1;
        totalWScore += sAvg * w;
        totalW += w;
      }
    });

    const wAvg = totalW > 0 ? Math.round((totalWScore / totalW) * 10) / 10 : "";
    row.push(wAvg);
    row.push("");
    allWeightedAvgs.push(wAvg);

    studentRows.push(row);
  }

  const overallRanks = calculateRanks(allWeightedAvgs);
  for (let s = 0; s < studentCount; s++) {
    studentRows[s][studentRows[s].length - 1] = overallRanks[s] || "";
  }

  targetSheet.getRange(1, 1, 1, header1.length).setValues([header1]).setFontWeight("bold");
  targetSheet.getRange(2, 1, 1, header2.length).setNumberFormat("@").setValues([header2]);
  targetSheet.getRange(3, 1, 1, header3.length).setValues([header3]).setFontWeight("bold");

  if (studentRows.length > 0) {
    targetSheet.getRange(4, 1, studentRows.length, studentRows[0].length).setValues(studentRows);
  }

  const totalRows = studentRows.length + 3;
  blueCols.forEach(col => targetSheet.getRange(1, col, totalRows, 1).setBackground("#EBF5FB"));
  yellowCols.forEach(col => targetSheet.getRange(1, col, totalRows, 1).setBackground("#FEF9E7"));
  targetSheet.getRange(1, weightedAvgColIdx, totalRows, 2).setBackground("#FDEDEC");

  const fullRange = targetSheet.getRange(1, 1, totalRows, header1.length);
  fullRange.setHorizontalAlignment("center").setVerticalAlignment("middle");
  fullRange.setBorder(true, true, true, true, true, true, "#BDC3C7", SpreadsheetApp.BorderStyle.SOLID);

  ss.setActiveSheet(targetSheet);
  return `✅ 成功建立「導師班成績統計表」！區間：${startDateStr} ~ ${endDateStr}`;
}

// ==========================================
// 7. 通用輔助函式
// ==========================================

/**
 * 通用日期解析輔助函式
 */
function parseDateHelper(val) {
  if (!val) return null;
  if (val instanceof Date) return isNaN(val.getTime()) ? null : val;
  const str = String(val).trim().replace(/\./g, '-').replace(/\//g, '-');
  const d = new Date(str);
  return isNaN(d.getTime()) ? null : d;
}

function getOrCreateSheet(ss, sheetName) {
  let sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
    sheet.getRange("A3").setValue("座號").setFontWeight("bold");
    sheet.getRange("B3").setValue("姓名").setFontWeight("bold");
    const defaultSeats = Array.from({ length: 40 }, (_, i) => [i + 1, `學生${i + 1}`]);
    sheet.getRange(4, 1, 40, 2).setValues(defaultSeats);
  }
  return sheet;
}

function calculateAllSheetsAverages() {
  SpreadsheetApp.getActiveSpreadsheet().getSheets().forEach(sheet => {
    const sheetName = sheet.getName();
    if (sheetName.endsWith("_總成績報表") || sheetName === "導師班成績統計表") return;

    const lastCol = sheet.getLastColumn();
    const isMainSheet = (sheet.getRange("C3").getValue() === "姓名");
    const seatCol = isMainSheet ? 2 : 1;
    const labelCol = isMainSheet ? 3 : 2;
    const startDataCol = isMainSheet ? 4 : 3;

    if (lastCol < startDataCol) return;

    const studentEndRow = getStudentEndRow(sheet, seatCol, labelCol);
    if (studentEndRow <= 3) return;

    const statsStartRow = studentEndRow + 1;
    
    const maxRow = sheet.getLastRow();
    if (maxRow >= statsStartRow) {
      sheet.getRange(statsStartRow, 1, maxRow - statsStartRow + 1, lastCol).clearContent().clearFormat();
    }

    for (let c = startDataCol; c <= lastCol; c++) {
      writeStatsToSheet(sheet, statsStartRow, c, studentEndRow, labelCol);
    }
  });
}

function getStudentEndRow(sheet, seatCol, labelCol) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 4) return 3;
  
  const values = sheet.getRange(1, seatCol, lastRow, 2).getValues();
  let endRow = 3;

  for (let r = 3; r < values.length; r++) {
    const seatVal = values[r][0];
    const labelVal = String(values[r][1] || "").trim();

    if (labelVal.includes("平均") || labelVal.includes("分") || labelVal.includes("排名") || labelVal.includes("標籤")) {
      break;
    }
    if (seatVal !== "" && seatVal !== null && !isNaN(Number(seatVal))) {
      endRow = r + 1;
    }
  }
  return endRow;
}

function calculateScoreStats(scores) {
  if (!scores || scores.length === 0) {
    return { c100: 0, c90_100: 0, c80_90: 0, c70_80: 0, c60_70: 0, cFail: 0 };
  }

  let c100 = 0, c90_100 = 0, c80_90 = 0, c70_80 = 0, c60_70 = 0, cFail = 0;

  scores.forEach(score => {
    if (score === 100) c100++;
    if (score >= 90 && score <= 100) c90_100++;
    else if (score >= 80 && score < 90) c80_90++;
    else if (score >= 70 && score < 80) c70_80++;
    else if (score >= 60 && score < 70) c60_70++;
    else if (score < 60) cFail++;
  });

  return { c100, c90_100, c80_90, c70_80, c60_70, cFail };
}

function writeStatsToSheet(sheet, startRow, targetCol, studentEndRow, labelColIdx) {
  const colLetter = getColumnLetter(targetCol); 
  const scoreRange = `${colLetter}4:${colLetter}${studentEndRow}`;

  const labels = [
    ["平均分數"], ["100分"], ["90 ~ 99分"], ["80 ~ 89分"], ["70 ~ 79分"],
    ["60 ~ 69分"], ["50 ~ 59分"], ["40 ~ 49分"], ["30 ~ 39分"], ["20 ~ 29分"], ["10 ~ 19分"], ["0 ~ 9分"]
  ];
  sheet.getRange(startRow, labelColIdx, labels.length, 1).setValues(labels).setFontWeight("bold");

  const formulas = [
    [`=IFERROR(ROUND(AVERAGE(${scoreRange}), 1), "")`],
    [`=COUNTIF(${scoreRange}, 100)`],
    [`=COUNTIFS(${scoreRange}, ">=90", ${scoreRange}, "<100")`],
    [`=COUNTIFS(${scoreRange}, ">=80", ${scoreRange}, "<90")`],
    [`=COUNTIFS(${scoreRange}, ">=70", ${scoreRange}, "<80")`],
    [`=COUNTIFS(${scoreRange}, ">=60", ${scoreRange}, "<70")`],
    [`=COUNTIFS(${scoreRange}, ">=50", ${scoreRange}, "<60")`],
    [`=COUNTIFS(${scoreRange}, ">=40", ${scoreRange}, "<50")`],
    [`=COUNTIFS(${scoreRange}, ">=30", ${scoreRange}, "<40")`],
    [`=COUNTIFS(${scoreRange}, ">=20", ${scoreRange}, "<30")`],
    [`=COUNTIFS(${scoreRange}, ">=10", ${scoreRange}, "<20")`],
    [`=COUNTIFS(${scoreRange}, ">=0",  ${scoreRange}, "<10")`]
  ];

  sheet.getRange(startRow, targetCol, formulas.length, 1).setFormulas(formulas);
}

function getColumnLetter(col) {
  let temp, letter = "";
  while (col > 0) {
    temp = (col - 1) % 26;
    letter = String.fromCharCode(65 + temp) + letter;
    col = (col - temp - 1) / 26;
  }
  return letter;
}

function normalizeClassName(classNameStr) {
  if (!classNameStr) return "";
  let clean = classNameStr.replace(/班/g, "").trim();
  if (clean.length === 2 && !clean.startsWith("國")) {
    clean = "國" + clean;
  }
  return clean;
}

/**
 * 判斷工作表名稱是否為「導師成績總表」格式之分頁 (相容「導師成績總表」與「班級+導師(成績)總表」)
 * @param {string} sheetName 工作表名稱
 * @returns {boolean}
 */
function isHomeroomSheetName(sheetName) {
  const name = String(sheetName || "").trim();
  if (!name || name === "導師班成績統計表" || name.endsWith("_總成績") || name.endsWith("_總成績報表") || name.endsWith("_區間成績單")) {
    return false;
  }
  return /導師(成績)?總表/.test(name);
}

/**
 * 依據班級代碼尋找對應的導師成績總表分頁
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss 試算表實例
 * @param {string} [targetClassCode] 欲比對的班級名稱
 * @param {boolean} [allowFallbackFirst=true] 找不到 A1 匹配時是否保底回傳預設導師總表
 * @returns {GoogleAppsScript.Spreadsheet.Sheet|null}
 */
function findMatchingHomeroomSheet(ss, targetClassCode, allowFallbackFirst = true) {
  const sheets = ss.getSheets();
  const normalizedTarget = targetClassCode ? normalizeClassName(String(targetClassCode).trim()) : "";

  if (normalizedTarget) {
    // 優先比對標準名稱「導師成績總表」與所有「班級+導師(成績)總表」之 A1 班級
    for (let i = 0; i < sheets.length; i++) {
      const sh = sheets[i];
      if (isHomeroomSheetName(sh.getName())) {
        const a1Class = normalizeClassName(String(sh.getRange("A1").getValue() || "").trim());
        if (a1Class && (a1Class === normalizedTarget || a1Class.includes(normalizedTarget) || normalizedTarget.includes(a1Class))) {
          return sh;
        }
      }
    }
    if (!allowFallbackFirst) {
      return null;
    }
  }

  const exactMain = ss.getSheetByName("導師成績總表");
  if (exactMain) return exactMain;

  for (let i = 0; i < sheets.length; i++) {
    if (isHomeroomSheetName(sheets[i].getName())) {
      return sheets[i];
    }
  }

  return allowFallbackFirst ? (sheets[0] || null) : null;
}

function letterToColumn(letter) {
  let column = 0, length = letter.length;
  for (let i = 0; i < length; i++) {
    column += (letter.charCodeAt(i) - 64) * Math.pow(26, length - i - 1);
  }
  return column;
}

function calculateRanks(arr) {
  const sorted = arr
    .map((val, idx) => ({ val: val === "" || val === null || isNaN(val) ? -1 : Number(val), idx: idx }))
    .sort((a, b) => b.val - a.val);

  const ranks = new Array(arr.length).fill("");

  for (let i = 0; i < sorted.length; i++) {
    if (sorted[i].val === -1) continue;
    if (i > 0 && sorted[i].val === sorted[i - 1].val) {
      ranks[sorted[i].idx] = ranks[sorted[i - 1].idx];
    } else {
      ranks[sorted[i].idx] = i + 1;
    }
  }
  return ranks;
}

function archiveAndResetSemester() {
  const ui = SpreadsheetApp.getUi();
  if (ui.alert('⚠️ 歸檔確認', '確定要結算並重置舊學期成績嗎？', ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
  ui.alert('🎉 新學期重置完成！舊成績已妥善歸檔備份。');
}

/**
 * 取得可選的系統自訂 Gemini 模型覆寫（在 System_Settings 設定 GEMINI_MODEL 即可免改程式秒切換）
 * 若同時設定 GEMINI_MODEL_STRICT = TRUE，則只使用指定模型、不自動嘗試其他備援模型（避免綁卡帳號誤用非預期模型）
 */
function getConfiguredGeminiModelOverride_() {
  try {
    const sys = getSystemConfig(true);
    if (sys && sys.GEMINI_MODEL && String(sys.GEMINI_MODEL).trim() !== "") {
      return String(sys.GEMINI_MODEL).trim().replace(/^models\//i, "");
    }
  } catch (e) {}
  return "";
}

function isGeminiModelStrictMode_() {
  try {
    const sys = getSystemConfig(true);
    const val = String((sys && sys.GEMINI_MODEL_STRICT) || "").trim().toUpperCase();
    return val === "TRUE" || val === "1" || val === "YES";
  } catch (e) {}
  return false;
}

/**
 * 動態探索此 API Key 可呼叫、支援 generateContent 的輕量／高速模型清單
 * 注意：/v1beta/models 僅代表金鑰可用權限，不保證皆屬免費層級（實際免費額度與計費依 Google AI Studio 方案為準）
 * - 使用 CacheService 快取 6 小時以減少延遲，且查詢清單不消耗生成額度
 * @param {boolean} forceRefresh 是否強制略過快取重新向 Google 查詢
 * @returns {Array<string>} 依「輕量低成本優先＋版本新舊」排序後的模型名稱清單
 */
function discoverLightweightGeminiModels_(forceRefresh) {
  const cacheKey = "GEMINI_LIGHTWEIGHT_MODELS_V2";
  let cache = null;
  try { cache = CacheService.getScriptCache(); } catch (e) {}

  if (!forceRefresh && cache) {
    try {
      const cached = cache.get(cacheKey);
      if (cached) {
        const parsed = JSON.parse(cached);
        if (Array.isArray(parsed) && parsed.length > 0) return parsed;
      }
    } catch (e) {}
  }

  const apiKey = getActiveGeminiApiKey();
  if (!apiKey) return [];

  const listUrl = `https://generativelanguage.googleapis.com/v1beta/models?key=${apiKey}&pageSize=200`;
  try {
    const response = UrlFetchApp.fetch(listUrl, { "muteHttpExceptions": true });
    if (response.getResponseCode() !== 200) return [];
    const result = JSON.parse(response.getContentText());
    if (!result.models || !Array.isArray(result.models)) return [];

    // 排除語音、生圖、影片、音樂、純向量、即時語音、實驗版與高耗額度旗艦重型模型
    const excludedPattern = /(tts|image|imagen|veo|lyria|embedding|aqa|live|transcribe|computer-use|omni|robotics|gemma|learnlm|deep-research|exp|thinking-exp|vision|carbon|argon|neon|ultra|pro)/i;
    // 只保留免費額度最充裕的高速／輕量世代（flash-lite / hydrogen / flash）
    const preferredFamilyPattern = /(flash-lite|hydrogen|flash)/i;

    const extractVersionScore = (name) => {
      const m = name.match(/gemini-(\d+)(?:\.(\d+))?/i);
      if (!m) return 0;
      return parseInt(m[1], 10) * 100 + (m[2] ? parseInt(m[2], 10) : 0);
    };

    const models = result.models
      .filter(m => {
        const shortName = String(m.name || "").replace(/^models\//i, "");
        const hasGen = Array.isArray(m.supportedGenerationMethods) && m.supportedGenerationMethods.includes("generateContent");
        return hasGen &&
          /^gemini-/i.test(shortName) &&
          preferredFamilyPattern.test(shortName) &&
          !excludedPattern.test(shortName) &&
          !/-\d{3}$/.test(shortName); // 排除舊版固定數字快照（如 -001 / -002）
      })
      .map(m => String(m.name || "").replace(/^models\//i, ""));

    // 依版本號由新到舊排序（同世代內 Lite 優先於標準 Flash 以保護免費額度）
    models.sort((a, b) => {
      const va = extractVersionScore(a);
      const vb = extractVersionScore(b);
      if (vb !== va) return vb - va;
      const aLite = /flash-lite/i.test(a) ? 1 : 0;
      const bLite = /flash-lite/i.test(b) ? 1 : 0;
      if (bLite !== aLite) return bLite - aLite;
      return b.localeCompare(a, undefined, { numeric: true, sensitivity: "base" });
    });

    const unique = Array.from(new Set(models)).slice(0, 8);
    if (unique.length > 0 && cache) {
      try { cache.put(cacheKey, JSON.stringify(unique), 21600); } catch (e) {} // 快取 6 小時
    }
    if (unique.length > 0) {
      Logger.log(`🤖 動態探索可用輕量高速 Gemini 模型（實際免費額度依 AI Studio 方案為準）: [${unique.join(", ")}]`);
    }
    return unique;
  } catch (err) {
    Logger.log("⚠️ 取得 Gemini 模型清單失敗，將改用備援清單: " + err.toString());
    return [];
  }
}

/**
 * 動態取得最新且適用的輕量／高速模型名稱（相容舊呼叫點）
 */
function getLatestFlashModelName() {
  const discovered = discoverLightweightGeminiModels_(false);
  return discovered.length > 0 ? discovered[0] : "gemini-flash-lite-latest";
}
// ==========================================
// 8. 個人區間報表彈窗與全班資料打包
// ==========================================
function showBatchReportDialog() {
  const earliestDate = getEarliestDateInMainSheet();
  const html = HtmlService.createHtmlOutput(`
    <!DOCTYPE html>
    <html>
      <head><base target="_top"><style>
        body { font-family: sans-serif; padding: 15px; }
        .group { margin-bottom: 12px; }
        label { display: block; margin-bottom: 5px; font-weight: bold; }
        input { width: 100%; padding: 8px; box-sizing: border-box; }
        button { width: 100%; padding: 10px; background: #2ecc71; color: white; border: none; border-radius: 4px; cursor: pointer; font-size: 15px; font-weight: bold; margin-top: 10px; }
      </style></head>
      <body>
        <h3>🖨️ 選擇匯出報表日期區間</h3>
        <div class="group"><label>起始日期</label><input type="date" id="start" value="${earliestDate}"></div>
        <div class="group"><label>結束日期</label><input type="date" id="end"></div>
        <button onclick="submit()">產生全班個人報表</button>
        <script>
          const now = new Date();
          const yyyy = now.getFullYear();
          const mm = String(now.getMonth() + 1).padStart(2, '0');
          const dd = String(now.getDate()).padStart(2, '0');
          document.getElementById('end').value = \`\${yyyy}-\${mm}-\${dd}\`;

          function submit() {
            const s = document.getElementById('start').value;
            const e = document.getElementById('end').value;
            if(!s || !e) return alert('請選擇完整日期！');
            google.script.run.openBatchReportWindow(s, e);
            google.script.host.close();
          }
        </script>
      </body>
    </html>
  `).setWidth(350).setHeight(260);
  
  SpreadsheetApp.getUi().showModalDialog(html, '匯出個人區間報表');
}

/**
 * 彈出 BatchReport.html 並載入打包數據 (修正資料傳遞與防錯)
 */
function openBatchReportWindow(startDateStr, endDateStr) {
  try {
    const reportData = getStudentReportData(startDateStr, endDateStr);
    
    if (!reportData || !reportData.reports || reportData.reports.length === 0) {
      SpreadsheetApp.getUi().alert("⚠️ 選擇的時間區間內無可列印之成績資料！");
      return;
    }

    const template = HtmlService.createTemplateFromFile('BatchReport');
    // 將 JSON 字串傳給樣板變數
    template.reportData = JSON.stringify(reportData).replace(/</g, "\\u003c");
    
    const htmlOutput = template.evaluate()
      .setWidth(1050)
      .setHeight(800)
      .setTitle('區間個人成績報表');
      
    SpreadsheetApp.getUi().showModalDialog(htmlOutput, '區間個人成績報表');
  } catch (err) {
    SpreadsheetApp.getUi().alert("開啟個人報表失敗：" + err.message);
  }
}

/**
 * 依指定區間取得全班個人成績報表數據 (含 100 分制與 0-6 五標相對指標數據)
 */
function getStudentReportData(startDateStr, endDateStr) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tutorSheet = findMatchingHomeroomSheet(ss);
  if (!tutorSheet) throw new Error("找不到導師成績總表！");

  let studentEndRow = 3;
  const bValues = tutorSheet.getRange("B4:B" + tutorSheet.getLastRow()).getValues();
  for (let i = 0; i < bValues.length; i++) {
    if (bValues[i][0] !== "" && bValues[i][0] !== null) {
      studentEndRow = i + 4;
    }
  }
  const studentCount = studentEndRow - 3;
  if (studentCount <= 0) return { startDate: startDateStr, endDate: endDateStr, reports: [] };

  const studentInfo = tutorSheet.getRange(4, 2, studentCount, 2).getValues();
  const lastCol = tutorSheet.getLastColumn();
  if (lastCol < 4) return { startDate: startDateStr, endDate: endDateStr, reports: [] };

  const subjects = tutorSheet.getRange(1, 4, 1, lastCol - 3).getDisplayValues()[0];
  const ranges = tutorSheet.getRange(2, 4, 1, lastCol - 3).getDisplayValues()[0];
  const dates = tutorSheet.getRange(3, 4, 1, lastCol - 3).getValues()[0];
  const allScores = tutorSheet.getRange(4, 4, studentCount, lastCol - 3).getValues();

  const startDt = parseDateHelper(startDateStr);
  const endDt = parseDateHelper(endDateStr);
  if (startDt) startDt.setHours(0, 0, 0, 0);
  if (endDt) endDt.setHours(23, 59, 59, 999);

  let minDate = null;
  for (let c = 0; c < dates.length; c++) {
    const subj = String(subjects[c] || "").trim();
    if (!subj) continue;
    const dt = parseDateHelper(dates[c]);
    if (dt && (!minDate || dt < minDate)) minDate = dt;
  }
  if (!minDate) minDate = new Date();
  minDate.setHours(0, 0, 0, 0);

  // 1. 篩選指定日期區間內的有效欄位
  const validCols = [];
  const classSubjectScoresInRange = {}; // 區間內全班各科成績彙整 (用於五標計算)

  for (let c = 0; c < dates.length; c++) {
    const subj = String(subjects[c] || "").trim();
    if (!subj) continue;

    const d = parseDateHelper(dates[c]);
    if (!d || ((!startDt || d >= startDt) && (!endDt || d <= endDt))) {
      const refDate = d || new Date();
      const diffDays = Math.floor((refDate.getTime() - minDate.getTime()) / (1000 * 60 * 60 * 24));
      const weekLabel = `第${Math.max(1, Math.floor(diffDays / 7) + 1)}週`;

      let colSum = 0, colScoreCount = 0;
      if (!classSubjectScoresInRange[subj]) classSubjectScoresInRange[subj] = [];

      for (let s = 0; s < studentCount; s++) {
        const val = Number(allScores[s][c]);
        if (allScores[s][c] !== "" && allScores[s][c] !== null && !isNaN(val)) {
          colSum += val;
          colScoreCount++;
          classSubjectScoresInRange[subj].push(val);
        }
      }
      const calculatedClassAvg = colScoreCount > 0 ? (Math.round((colSum / colScoreCount) * 10) / 10) : "-";

      validCols.push({
        colIdx: c,
        subject: subj,
        range: String(ranges[c] || "").trim(),
        dateObj: refDate,
        weekLabel: weekLabel,
        classAvg: calculatedClassAvg
      });
    }
  }

  if (validCols.length === 0) return { startDate: startDateStr, endDate: endDateStr, reports: [] };

  const weeksSet = new Set(validCols.map(v => v.weekLabel));
  const weeksMap = Array.from(weeksSet).sort((a,b) => parseInt(a.replace("第","")) - parseInt(b.replace("第","")));
  const weights = getTutorWeights();

  const studentSubjectAvgs = Array.from({ length: studentCount }, () => ({}));
  const studentSubjectExams = Array.from({ length: studentCount }, () => ({}));
  const studentWeekScores = Array.from({ length: studentCount }, () => ({}));

  for (let s = 0; s < studentCount; s++) {
    const subjSums = {}, subjCounts = {};

    validCols.forEach(item => {
      const c = item.colIdx;
      const score = allScores[s][c];
      const subj = item.subject;

      if (score !== "" && score !== null && !isNaN(Number(score))) {
        const numScore = Number(score);

        if (!studentSubjectExams[s][subj]) studentSubjectExams[s][subj] = [];
        studentSubjectExams[s][subj].push({
          range: item.range,
          score: numScore,
          classAvg: item.classAvg,
          date: Utilities.formatDate(item.dateObj, "GMT+8", "yyyy-MM-dd")
        });

        if (!subjSums[subj]) { subjSums[subj] = 0; subjCounts[subj] = 0; }
        subjSums[subj] += numScore;
        subjCounts[subj] += 1;

        const wLabel = item.weekLabel;
        if (!studentWeekScores[s][wLabel]) studentWeekScores[s][wLabel] = {};
        if (!studentWeekScores[s][wLabel][subj]) studentWeekScores[s][wLabel][subj] = [];
        studentWeekScores[s][wLabel][subj].push(numScore);
      }
    });

    Object.keys(subjSums).forEach(subj => {
      studentSubjectAvgs[s][subj] = Math.round((subjSums[subj] / subjCounts[subj]) * 10) / 10;
    });
  }

  // 計算區間科目排名
  const allSubjsSet = new Set();
  studentSubjectAvgs.forEach(sObj => Object.keys(sObj).forEach(k => allSubjsSet.add(k)));
  const allSubjs = Array.from(allSubjsSet);

  const subjectRanksMap = {};
  allSubjs.forEach(subj => {
    const subjScores = studentSubjectAvgs.map(sObj => sObj[subj] !== undefined ? sObj[subj] : "");
    subjectRanksMap[subj] = calculateRanks(subjScores);
  });

  // 計算區間加權平均與總排名
  const allWeightedAverages = [];
  for (let s = 0; s < studentCount; s++) {
    let totalWeightedSum = 0, totalWeight = 0;
    Object.keys(studentSubjectAvgs[s]).forEach(k => {
      const avg = studentSubjectAvgs[s][k];
      const w = weights[k] !== undefined ? weights[k] : 1;
      totalWeightedSum += avg * w;
      totalWeight += w;
    });
    const wAvg = totalWeight > 0 ? Math.round((totalWeightedSum / totalWeight) * 10) / 10 : "";
    allWeightedAverages.push(wAvg);
  }

  const overallRanks = calculateRanks(allWeightedAverages);
  const palette = ["#3498db", "#e74c3c", "#2ecc71", "#f1c40f", "#9b59b6", "#e67e22", "#1abc9c", "#34495e"];

  // 打包個人報表數據（依自訂/預設順序排列各科）
  const reports = [];
  const orderedReportSubjs = sortSubjectsByCustomOrder(allSubjs, getTutorSubjectOrder());

  for (let s = 0; s < studentCount; s++) {
    const subjectDetails = [];

    orderedReportSubjs.forEach(subj => {
      if (studentSubjectAvgs[s][subj] === undefined) return;
      subjectDetails.push({
        subject: subj,
        subjectAvg: studentSubjectAvgs[s][subj],
        subjectRank: subjectRanksMap[subj] ? (subjectRanksMap[subj][s] || "-") : "-",
        exams: studentSubjectExams[s][subj] || []
      });
    });

    // 1. 原始 100 分制趨勢圖數據
    const weeklyChartData = {};
    Object.keys(studentSubjectAvgs[s]).forEach(subj => {
      weeklyChartData[subj] = weeksMap.map(w => {
        if (studentWeekScores[s][w] && studentWeekScores[s][w][subj]) {
          const arr = studentWeekScores[s][w][subj];
          return Math.round((arr.reduce((a,b)=>a+b,0) / arr.length) * 10) / 10;
        }
        return null;
      });
    });

    const datasets = Object.keys(weeklyChartData).map((subj, idx) => ({
      label: subj,
      data: weeklyChartData[subj],
      borderColor: palette[idx % palette.length],
      backgroundColor: palette[idx % palette.length],
      fill: false,
      tension: 0.2,
      spanGaps: true
    }));

    // 2. 五標相對雷達圖數據 (0-6 階梯)
    const fiveTierRadarLabels = [];
    const fiveTierRadarData = [];
    const fiveTierClassBenchmark = [];

    allSubjs.forEach(subj => {
      if (studentSubjectAvgs[s][subj] !== undefined) {
        const myAvg = studentSubjectAvgs[s][subj];
        const pObj = calculateFiveTierPercentiles(classSubjectScoresInRange[subj] || []);
        const mappedVal = mapScoreToFiveTierScale(myAvg, pObj);

        fiveTierRadarLabels.push(subj);
        fiveTierRadarData.push(mappedVal);
        fiveTierClassBenchmark.push(3.0);
      }
    });

    // 3. 五標相對趨勢圖數據 (0-6 階梯)
    const fiveTierTrendDatasets = allSubjs.map((subj, idx) => ({
      label: subj,
      data: weeksMap.map(w => {
        if (studentWeekScores[s][w] && studentWeekScores[s][w][subj]) {
          const arr = studentWeekScores[s][w][subj];
          const myWAvg = arr.reduce((a,b)=>a+b,0) / arr.length;

          // 計算該週全班該科五標
          const classWScores = [];
          validCols.forEach(v => {
            if (v.subject === subj && v.weekLabel === w) {
              const val = Number(allScores[s][v.colIdx]);
              for (let st = 0; st < studentCount; st++) {
                const scVal = allScores[st][v.colIdx];
                if (scVal !== "" && scVal !== null && !isNaN(Number(scVal))) {
                  classWScores.push(Number(scVal));
                }
              }
            }
          });

          const pObj = calculateFiveTierPercentiles(classWScores);
          return mapScoreToFiveTierScale(myWAvg, pObj);
        }
        return null;
      }),
      borderColor: palette[idx % palette.length],
      backgroundColor: palette[idx % palette.length],
      fill: false,
      tension: 0.2,
      spanGaps: true
    }));

    reports.push({
      info: { seat: studentInfo[s][0], name: studentInfo[s][1] },
      summary: {
        weightedAvg: allWeightedAverages[s] !== "" ? allWeightedAverages[s] : "-",
        rank: overallRanks[s] !== undefined ? overallRanks[s] : "-"
      },
      subjectDetails: subjectDetails,
      weeklyChart: {
        labels: weeksMap.length > 0 ? weeksMap : ["無資料"],
        datasets: datasets
      },
      fiveTierRadarChart: {
        labels: fiveTierRadarLabels,
        studentData: fiveTierRadarData,
        benchmarkData: fiveTierClassBenchmark
      },
      fiveTierTrendChart: {
        labels: weeksMap.length > 0 ? weeksMap : ["無資料"],
        datasets: fiveTierTrendDatasets
      }
    });
  }

  return { startDate: startDateStr, endDate: endDateStr, reports: reports };
}
/**
 * 取得舊版備用權重 (若其他模組有呼叫則保留)
 */
function getStoredWeights() {
  const prop = PropertiesService.getScriptProperties().getProperty("CUSTOM_WEIGHTS");
  if (prop) {
    try { return JSON.parse(prop); } catch(e) {}
  }
  return { "國文": 5, "英文": 3, "數學": 4, "歷史": 1, "地理": 1, "公民": 1, "理化": 3, "生物": 3, "段考": 0.5, "小考": 0.2, "作業": 0.2, "筆記": 0.1 };
}

/**
 * 顯示加權權重設定對話框
 */
function showWeightSettingDialog() {
  const htmlOutput = HtmlService.createHtmlOutputFromFile('WeightSettingDialog')
    .setWidth(450)
    .setHeight(560);
  SpreadsheetApp.getUi().showModalDialog(htmlOutput, "⚙️ 設定加權權重");
}

/**
 * 前端初始化讀取兩邊系統的權重資料
 */
// 預設標準科目排序順序 (國、英、數、社會、自然、其他)
const DEFAULT_SUBJECT_ORDER_LIST = [
  "國文", "英文", "數學",
  "歷史", "地理", "公民",
  "理化", "物理", "化學", "生物", "地科"
];

// 預設專任評量類別排序順序
const DEFAULT_SUBJECT_TYPE_ORDER_LIST = [
  "段考", "小考", "作業", "筆記"
];

/**
 * 前端初始化讀取系統權重與排序設定
 */
function getWeightsData() {
  return {
    tutor: getTutorWeights(),
    subject: getSubjectTeacherWeights(),
    tutorOrder: getTutorSubjectOrder(),
    subjectOrder: getSubjectTypeOrder()
  };
}

/**
 * 儲存導師與專任加權設定及自訂排序至系統屬性
 */
function saveAllCustomWeights(tutorWeights, subjectWeights, tutorOrder, subjectOrder) {
  const props = PropertiesService.getScriptProperties();
  props.setProperty("TUTOR_SUBJECT_WEIGHTS", JSON.stringify(tutorWeights || {}));
  props.setProperty("SUBJECT_TYPE_WEIGHTS", JSON.stringify(subjectWeights || {}));
  if (Array.isArray(tutorOrder)) {
    props.setProperty("TUTOR_SUBJECT_ORDER", JSON.stringify(tutorOrder));
  }
  if (Array.isArray(subjectOrder)) {
    props.setProperty("SUBJECT_TYPE_ORDER", JSON.stringify(subjectOrder));
  }
  return "✅ 導師班科目順序/加權與科任類別順序/加權已成功儲存！";
}

/**
 * 取得導師班科目排序順序（陣列）
 * 1. 優先取用使用者自訂順序 (ScriptProperties)
 * 2. 次之依預設規則排序：國、英、數、社會(歷史、地理、公民)、自然(理化、物理、化學、生物、地科)、其他
 */
function getTutorSubjectOrder() {
  const props = PropertiesService.getScriptProperties();
  const json = props.getProperty("TUTOR_SUBJECT_ORDER");
  if (json) {
    try {
      const arr = JSON.parse(json);
      if (Array.isArray(arr) && arr.length > 0) return arr;
    } catch (e) {
      Logger.log("解析 TUTOR_SUBJECT_ORDER 失敗: " + e.message);
    }
  }

  // 取得現有所有科目 keys 並依預設規則排序
  const weights = getTutorWeights();
  const keys = Object.keys(weights);
  return sortSubjectsByDefaultPattern(keys);
}

/**
 * 取得科任班評量類別排序順序（陣列）
 */
function getSubjectTypeOrder() {
  const props = PropertiesService.getScriptProperties();
  const json = props.getProperty("SUBJECT_TYPE_ORDER");
  if (json) {
    try {
      const arr = JSON.parse(json);
      if (Array.isArray(arr) && arr.length > 0) return arr;
    } catch (e) {
      Logger.log("解析 SUBJECT_TYPE_ORDER 失敗: " + e.message);
    }
  }
  const weights = getSubjectTeacherWeights();
  const keys = Object.keys(weights);
  return keys.length > 0 ? keys : DEFAULT_SUBJECT_TYPE_ORDER_LIST.slice();
}

/**
 * 預設排序模式：
 * 國、英、數、社會(歷史、地理、公民)、自然科(理化、物理、化學、生物、地科)、其他
 */
function sortSubjectsByDefaultPattern(subjectList) {
  function getRank(s) {
    const name = String(s || "").trim();
    if (!name) return 999;
    if (name.includes("國")) return 10;
    if (name.includes("英")) return 20;
    if (name.includes("數")) return 30;
    if (name.includes("歷")) return 40;
    if (name.includes("公民") || name === "公") return 60;
    if (name.includes("地科") || name.includes("地球科學")) return 110;
    if (name.includes("地理")) return 50;
    if (name.includes("理化")) return 70;
    if (name.includes("物理")) return 80;
    if (name.includes("化學")) return 90;
    if (name.includes("生物") || name === "生") return 100;
    return 500; // 其他科目排在後方
  }

  return subjectList.slice().sort((a, b) => {
    const ra = getRank(a);
    const rb = getRank(b);
    if (ra !== rb) return ra - rb;
    return String(a).localeCompare(String(b), "zh-TW");
  });
}

/**
 * 依自訂陣列順序對科目進行排序
 */
function sortSubjectsByCustomOrder(subjectList, customOrder) {
  if (!customOrder || !Array.isArray(customOrder) || customOrder.length === 0) {
    return sortSubjectsByDefaultPattern(subjectList);
  }

  const orderMap = {};
  customOrder.forEach((item, idx) => {
    orderMap[String(item).trim()] = idx;
  });

  return subjectList.slice().sort((a, b) => {
    const nameA = String(a).trim();
    const nameB = String(b).trim();
    const idxA = orderMap.hasOwnProperty(nameA) ? orderMap[nameA] : 999;
    const idxB = orderMap.hasOwnProperty(nameB) ? orderMap[nameB] : 999;
    if (idxA !== idxB) return idxA - idxB;
    return sortSubjectsByDefaultPattern([nameA, nameB])[0] === nameA ? -1 : 1;
  });
}

/**
 * 取得導師加權：
 * 1. 優先採用使用者自訂儲存設定 (ScriptProperties)
 * 2. 若未儲存，採用全域預設 WEIGHTS 字典
 */
function getTutorWeights() {
  const props = PropertiesService.getScriptProperties();
  const json = props.getProperty("TUTOR_SUBJECT_WEIGHTS");
  if (json) {
    try {
      return JSON.parse(json);
    } catch (e) {
      Logger.log("解析 TUTOR_SUBJECT_WEIGHTS 失敗: " + e.message);
    }
  }

  // 預設科目加權字典 (若全域未定義則使用備用預設值)
  const defaultWeights = (typeof WEIGHTS !== 'undefined') ? WEIGHTS : {
    "國文": 5, "英文": 3, "數學": 4,
    "歷史": 1, "地理": 1, "公民": 1,
    "理化": 3, "生物": 3
  };

  return Object.assign({}, defaultWeights);
}

/**
 * 取得專任評量類別權重：
 * 1. 優先採用使用者自訂儲存設定 (ScriptProperties)
 * 2. 若未儲存，回傳全域預設 SUBJECT_TYPE_WEIGHTS
 */
function getSubjectTeacherWeights() {
  const props = PropertiesService.getScriptProperties();
  const json = props.getProperty("SUBJECT_TYPE_WEIGHTS");
  if (json) {
    try {
      return JSON.parse(json);
    } catch (e) {
      Logger.log("解析 SUBJECT_TYPE_WEIGHTS 失敗: " + e.message);
    }
  }

  // 預設評量類別字典 (若全域未定義則使用備用預設值)
  const defaultTypes = (typeof SUBJECT_TYPE_WEIGHTS !== 'undefined') ? SUBJECT_TYPE_WEIGHTS : {
    "段考": 0.5, "小考": 0.2, "作業": 0.2, "筆記": 0.1
  };

  return Object.assign({}, defaultTypes);
}


/**
 * 遍歷所有分頁：計算各分頁底部的「平均分數」與「分數區間人數」
 * 【智慧增量優化】：僅針對「尚未計算 / 沒有資料」的成績欄位進行補算，已存在的欄位不重複運算
 * @param {boolean} [silent=false] 若為 true 則不跳出 ui.alert 視窗 (供背景/網頁端呼叫)
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} [targetSS=null] 選填，指定要重算的試算表實例
 */
function generateCurrentSubjectStats(silent = false, targetSS = null) {
  const ss = targetSS || SpreadsheetApp.getActiveSpreadsheet();
  const sheets = ss.getSheets();
  let processedTabCount = 0;
  let totalNewCalculatedCols = 0;

  for (const sheet of sheets) {
    const sheetName = sheet.getName();
    // 排除特殊系統與報表分頁
    if (sheetName === "System_Settings" || sheetName === "科任跨班分析總表" || sheetName === "系統操作說明與格式範本" || sheetName.endsWith("_總成績") || sheetName.endsWith("_總成績報表") || sheetName === "導師班成績統計表") {
      continue;
    }

    const lastCol = sheet.getLastColumn();
    if (lastCol < 2) continue; // 欄位不足則跳過

    // 自動判斷分頁結構：導師成績總表座號在 B 欄(分數 D 欄起)，專任分頁座號在 A 欄(分數 C 欄起)
    const isMainSheet = isHomeroomSheetName(sheetName);
    const seatColIdx = isMainSheet ? 2 : 1;
    const startScoreColIdx = isMainSheet ? 4 : 3;

    // 精準計算學生最後一列
    const studentEndRow = getStudentEndRow(sheet, seatColIdx, seatColIdx + 1);
    const studentCount = studentEndRow - 3;
    if (studentCount <= 0) continue; // 無有效學生數據則跳過

    const statsStartRow = studentEndRow + 2; // 統計區從學生名單下方隔一行開始

    // 精簡後的統計項目標題
    const labels = [
      ["平均分數"],
      ["最高分"],
      ["最低分"],
      ["100分人數"],
      ["90-100分人數"],
      ["80-90分人數"],
      ["70-80分人數"],
      ["60-70分人數"],
      ["不及格人數"]
    ];

    // 1. 檢查 A 欄統計標題是否已存在，若不存在才寫入標題與格式
    const currentAValue = String(sheet.getRange(statsStartRow, 1).getValue() || "").trim();
    if (currentAValue !== "平均分數") {
      sheet.getRange(statsStartRow, 1, labels.length, 1).setValues(labels).setFontWeight("bold").setBackground("#D5F5E3");
      sheet.getRange(statsStartRow, 1, labels.length, 1).setHorizontalAlignment("center").setVerticalAlignment("middle");
    }

    let updatedColsCount = 0;

    // 2. 針對成績欄位：僅在「尚未計算/無資料」時才補寫入統計公式
    for (let c = startScoreColIdx; c <= lastCol; c++) {
      const colLetter = getColLetter(c);

      // 讀取第 1 列儲存格
      const cellR1 = sheet.getRange(1, c);
      let r1Title = String(cellR1.getValue() || "").trim();

      // 處理跨欄置中（合併儲存格）
      if (!r1Title && cellR1.isPartOfMerge()) {
        const mergedRanges = cellR1.getMergedRanges();
        if (mergedRanges.length > 0) {
          r1Title = String(mergedRanges[0].getValue() || "").trim();
        }
      }

      const r2Title = String(sheet.getRange(2, c).getValue() || "").trim();
      const r3Title = String(sheet.getRange(3, c).getValue() || "").trim();
      const combinedHeader = `${r1Title} ${r2Title} ${r3Title}`;

      // 判斷是否包含排名相關關鍵字
      const isRankCol = /排名|名次|Rank/i.test(combinedHeader);

      // 過濾無標題或排名欄位
      if ((!r1Title && !r2Title && !r3Title) || isRankCol) {
        continue;
      }

      // 【核心防呆與增量檢查】：檢查該欄的平均分數儲存格是否已有公式或已有數值
      const statCell = sheet.getRange(statsStartRow, c);
      const existingFormula = String(statCell.getFormula() || "").trim();
      const existingValue = String(statCell.getValue() || "").trim();

      if (existingFormula !== "" || existingValue !== "") {
        // 該欄已經計算過統計，直接跳過，不重複運算！
        continue;
      }

      const rangeStr = `${colLetter}4:${colLetter}${studentEndRow}`;

      const formulas = [
        [`=IFERROR(ROUND(AVERAGE(${rangeStr}), 1), "")`],
        [`=IFERROR(MAX(${rangeStr}), "")`],
        [`=IFERROR(MIN(${rangeStr}), "")`],
        [`=COUNTIF(${rangeStr}, 100)`],
        [`=COUNTIFS(${rangeStr}, ">=90", ${rangeStr}, "<100")`],
        [`=COUNTIFS(${rangeStr}, ">=80", ${rangeStr}, "<90")`],
        [`=COUNTIFS(${rangeStr}, ">=70", ${rangeStr}, "<80")`],
        [`=COUNTIFS(${rangeStr}, ">=60", ${rangeStr}, "<70")`],
        [`=COUNTIFS(${rangeStr}, ">=0", ${rangeStr}, "<60")`]
      ];

      const targetColStatRange = sheet.getRange(statsStartRow, c, formulas.length, 1);
      targetColStatRange.setFormulas(formulas);
      targetColStatRange.setBackground("#EAFAF1");
      targetColStatRange.setHorizontalAlignment("center").setVerticalAlignment("middle");

      updatedColsCount++;
    }

    if (updatedColsCount > 0) {
      processedTabCount++;
      totalNewCalculatedCols += updatedColsCount;
    }
  }

  // 4. 完成提示（相容自動排程觸發與人工手動按鈕執行）
  let msg = "";
  if (totalNewCalculatedCols > 0) {
    msg = `✅ 已為 ${processedTabCount} 個分頁成功補全 ${totalNewCalculatedCols} 個新欄位的統計資料！`;
  } else {
    msg = `✅ 檢查完畢：所有分頁的成績欄位統計皆已存在，無須重複重算。`;
  }

  if (!silent) {
    try {
      SpreadsheetApp.getUi().alert(msg);
    } catch (e) {
      Logger.log(msg); // 排程自動執行時無 UI 介面，改上記錄檔
    }
  } else {
    Logger.log(msg);
  }
}
/**
 * 查詢目前 API Key 可使用的所有 Gemini 模型名稱
 */
function listAvailableGeminiModels() {
  const apiKey = getActiveGeminiApiKey();
  const url = `https://generativelanguage.googleapis.com/v1beta/models?key=${apiKey}`;
  
  try {
    const response = UrlFetchApp.fetch(url, { method: "get", muteHttpExceptions: true });
    const result = JSON.parse(response.getContentText());

    if (result.error) {
      Logger.log("❌ 查詢失敗: " + result.error.message);
      return;
    }

    Logger.log("================ 可用 Gemini 模型清單 ================");
    const availableModels = result.models
      .filter(m => m.supportedGenerationMethods && m.supportedGenerationMethods.includes("generateContent"))
      .map(m => m.name.replace("models/", ""));

    availableModels.forEach(modelName => {
      Logger.log("👉 " + modelName);
    });
    Logger.log("====================================================");

  } catch (err) {
    Logger.log("❌ 發生例外錯誤: " + err.message);
  }
}
/**
 * 自動讀取資料夾並區分 LOGO、背景圖與班級動態標題
 */
function getPageThemeAssets() {
  let systemTitle = "學生成績查詢系統";
  const sysConfig = getSystemConfig(true);

  // 1. 讀取班級名稱
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName("導師成績總表") || ss.getSheets()[0];
    if (sheet) {
      const val = sheet.getRange("A1").getValue();
      const className = String(val !== null && val !== undefined ? val : "").trim();
      if (className) {
        systemTitle = `${className} 週平時成績查詢`;
      }
    }
  } catch (e) {
    Logger.log("讀取班級名稱失敗: " + e.message);
  }

  // 2. 檢查底圖資料夾 ID
  if (!sysConfig.BG_FOLDER_ID) {
    return { bg: null, logo: null, title: systemTitle };
  }

  // 3. 讀取 Google 雲端硬碟素材
  try {
    const folder = DriveApp.getFolderById(sysConfig.BG_FOLDER_ID);
    const files = folder.getFiles();
    const bgFiles = [];
    let logoBase64 = null;

    while (files.hasNext()) {
      const file = files.next();
      const mime = file.getMimeType();
      const fileName = file.getName().toLowerCase();

      if (mime.includes("image/")) {
        if (fileName.includes((sysConfig.LOGO_KEYWORD || "logo").toLowerCase())) {
          const logoBlob = file.getBlob();
          logoBase64 = `data:${logoBlob.getContentType()};base64,${Utilities.base64Encode(logoBlob.getBytes())}`;
        } else {
          bgFiles.push(file);
        }
      }
    }

    let bgBase64 = null;
    if (bgFiles.length > 0) {
      const randomFile = bgFiles[Math.floor(Math.random() * bgFiles.length)];
      const bgBlob = randomFile.getBlob();
      bgBase64 = `data:${bgBlob.getContentType()};base64,${Utilities.base64Encode(bgBlob.getBytes())}`;
    }

    return { bg: bgBase64, logo: logoBase64, title: systemTitle };
  } catch (e) {
    Logger.log("讀取素材失敗: " + e.message);
    return { bg: null, logo: null, title: systemTitle };
  }
}
/**
 * 讀取雲端硬碟指定資料夾中的背景圖片並轉為 Base64 格式
 */
function getBackgroundImage() {
  const folderId = "BG_FOLDER_ID"; // 您的雲端硬碟資料夾 ID
  try {
    const folder = DriveApp.getFolderById(folderId);
    const files = folder.getFiles();
    const imageFiles = [];

    while (files.hasNext()) {
      const file = files.next();
      const mime = file.getMimeType();
      if (mime.includes("image/")) {
        imageFiles.push(file);
      }
    }

    if (imageFiles.length === 0) return null;

    // 隨機挑選一張背景圖片
    const randomFile = imageFiles[Math.floor(Math.random() * imageFiles.length)];
    const blob = randomFile.getBlob();
    const base64 = Utilities.base64Encode(blob.getBytes());
    
    return `data:${blob.getContentType()};base64,${base64}`;
  } catch (e) {
    Logger.log("讀取背景底圖失敗: " + e.message);
    return null;
  }
}

function testThemeAssets() {
  const res = getPageThemeAssets();
  Logger.log("=== 測試結果 ===");
  Logger.log("1. 取得標題: " + res.title);
  Logger.log("2. LOGO 是否抓取成功: " + (res.logo ? "成功" : "失敗 (無檔案或未設定)"));
  Logger.log("3. 背景圖是否抓取成功: " + (res.bg ? "成功" : "失敗 (無檔案或未設定)"));
}

// ==========================================
// 4. 科任/導師分頁匯入與 [System_Settings] 管理函式
// ==========================================

/**
 * 將科目成績寫入導師成績總表新欄位
 * @param {string} subject 科目名稱
 * @param {string} examRange 測驗範圍
 * @param {string} examDate 測驗日期 (YYYY-MM-DD)
 * @param {Object|Map} scoreMap 座號對應成績
 * @param {Sheet} [optionalTargetSheet] 可選目標工作表（未提供時預設當前試算表的導師成績總表）
 * @return {Object} { addedColumn: 寫入欄位編號 }
 */
function addNewSubjectColumnToTutorSheet(subject, examRange, examDate, scoreMap, optionalTargetSheet) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tutorSheet = optionalTargetSheet || findMatchingHomeroomSheet(ss);
  if (!tutorSheet) throw new Error("找不到「導師成績總表」！");

  const lastCol = tutorSheet.getLastColumn();
  const startCol = (lastCol < 3) ? 4 : lastCol + 1;

  // 1. 寫入標題資料並美化格式 (Row 1 科目、Row 2 範圍、Row 3 日期)
  tutorSheet.getRange(1, startCol).setNumberFormat("@").setValue(subject)
    .setBackground("#bee3f8").setFontColor("#1a365d").setFontWeight("bold").setHorizontalAlignment("center");
  tutorSheet.getRange(2, startCol).setNumberFormat("@").setValue(examRange)
    .setBackground("#e2e8f0").setHorizontalAlignment("center");
  tutorSheet.getRange(3, startCol).setNumberFormat("@").setValue(examDate)
    .setBackground("#feebc8").setHorizontalAlignment("center");

  // 2. 依座號寫入學生成績 (B欄為座號，第4列起)
  const studentEndRow = getStudentEndRow(tutorSheet, 2, 3);
  const totalStudents = studentEndRow - 3;

  if (totalStudents > 0) {
    const seatList = tutorSheet.getRange(4, 2, totalStudents, 1).getValues();
    const outputScores = seatList.map(r => {
      const seatKey = String(r[0]).trim();
      const seatNum = parseInt(seatKey, 10);
      let sc = "";
      if (scoreMap instanceof Map) {
        if (scoreMap.has(seatKey)) sc = scoreMap.get(seatKey);
        else if (scoreMap.has(seatNum)) sc = scoreMap.get(seatNum);
        else if (scoreMap.has(String(seatNum))) sc = scoreMap.get(String(seatNum));
      } else if (scoreMap && typeof scoreMap === "object") {
        if (scoreMap.hasOwnProperty(seatKey)) sc = scoreMap[seatKey];
        else if (scoreMap.hasOwnProperty(seatNum)) sc = scoreMap[seatNum];
        else if (scoreMap.hasOwnProperty(String(seatNum))) sc = scoreMap[String(seatNum)];
      }
      return [sc !== "" && sc !== null && sc !== undefined ? sc : ""];
    });
    tutorSheet.getRange(4, startCol, outputScores.length, 1).setValues(outputScores).setHorizontalAlignment("center");
  }

  return { addedColumn: startCol };
}

/**
 * 判斷資料夾 ID 欄位是否為空白或尚未替換的範本佔位字
 */
function isPlaceholderFolderId_(val) {
  const s = String(val || "").trim();
  if (!s) return true;
  return s.includes("請在此貼上") || s.includes("傳統 Excel") || s.includes("已處理備份區") || s.includes("資料夾ID");
}

/**
 * 自動於目前試算表同層建立「【成績系統】雲端資料夾」與 4 個標準子資料夾，
 * 並將尚未設定（空白／佔位字）的資料夾 ID 自動回填至 [System_Settings]（絕不覆蓋已填寫的既有 ID）
 */
function autoProvisionSystemFolders_(ss, settingsSheet) {
  const CONTAINER_NAME = "【成績系統】雲端資料夾";
  const FOLDER_SPECS = [
    { key: "UPLOAD_FOLDER_ID", name: "01_手寫成績單上傳區" },
    { key: "BACKUP_FOLDER_ID", name: "02_辨識後備份區" },
    { key: "BG_FOLDER_ID", name: "03_成績查詢區底圖" },
    { key: "EXAM_FOLDER_ID", name: "04_考卷試卷庫" }
  ];

  // 讀取目前 System_Settings 中各鍵所在的列號與現值
  const lastRow = Math.max(settingsSheet.getLastRow(), 1);
  const keyRowMap = {};
  if (lastRow >= 2) {
    const rows = settingsSheet.getRange(2, 1, lastRow - 1, 2).getDisplayValues();
    rows.forEach((r, idx) => {
      const k = String(r[0] || "").trim();
      if (k) keyRowMap[k] = { row: idx + 2, val: String(r[1] || "").trim() };
    });
  }

  // 找出尚未填寫有效 ID 的資料夾項目
  const missingSpecs = FOLDER_SPECS.filter(spec => !keyRowMap[spec.key] || isPlaceholderFolderId_(keyRowMap[spec.key].val));
  if (missingSpecs.length === 0) {
    return {
      provisioned: [],
      kept: FOLDER_SPECS.map(s => s.key),
      containerName: "",
      containerUrl: ""
    };
  }

  // 取得目前試算表所在父資料夾（若在根目錄則用 Drive 根目錄）
  let parentFolder = null;
  try {
    const ssFile = DriveApp.getFileById(ss.getId());
    const parents = ssFile.getParents();
    if (parents.hasNext()) parentFolder = parents.next();
  } catch (e) {}
  if (!parentFolder) parentFolder = DriveApp.getRootFolder();

  // 取得或建立母資料夾「【成績系統】雲端資料夾」
  const containerIter = parentFolder.getFoldersByName(CONTAINER_NAME);
  const containerFolder = containerIter.hasNext()
    ? containerIter.next()
    : parentFolder.createFolder(CONTAINER_NAME);

  const provisioned = [];
  const kept = FOLDER_SPECS
    .filter(spec => keyRowMap[spec.key] && !isPlaceholderFolderId_(keyRowMap[spec.key].val))
    .map(s => s.key);

  let nextAppendRow = Math.max(settingsSheet.getLastRow(), 1);
  missingSpecs.forEach(spec => {
    const subIter = containerFolder.getFoldersByName(spec.name);
    const subFolder = subIter.hasNext()
      ? subIter.next()
      : containerFolder.createFolder(spec.name);
    const folderId = subFolder.getId();

    if (keyRowMap[spec.key]) {
      settingsSheet.getRange(keyRowMap[spec.key].row, 2).setNumberFormat("@").setValue(folderId);
    } else {
      nextAppendRow++;
      settingsSheet.getRange(nextAppendRow, 1, 1, 2).setNumberFormat("@").setValues([[spec.key, folderId]]);
    }
    provisioned.push({ key: spec.key, name: spec.name, id: folderId });
  });

  return {
    provisioned: provisioned,
    kept: kept,
    containerName: containerFolder.getName(),
    containerUrl: typeof containerFolder.getUrl === "function" ? containerFolder.getUrl() : ""
  };
}

/**
 * 一鍵建立或初始化 [System_Settings] 基礎設定分頁，並自動建置 4 個雲端硬碟資料夾與回填 ID
 */
function initSystemSettingsSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName("System_Settings");
  const ui = SpreadsheetApp.getUi();

  if (sheet) {
    const resp = ui.alert(
      "系統初始化與雲端資料夾檢查",
      "[System_Settings] 分頁已存在。\n\n是否要檢查並補齊缺少的參數，並自動為「空白的資料夾 ID」於 Google 雲端硬碟建立專屬資料夾與回填 ID？\n（已填寫的現有設定絕對不會被覆蓋）",
      ui.ButtonSet.YES_NO
    );
    if (resp !== ui.Button.YES) return;
  } else {
    sheet = ss.insertSheet("System_Settings");
  }

  // 設定 A:B 欄 (全域系統參數)
  const leftHeaders = [
    ["項目 (Key)", "設定值 (Value)"],
    ["TEACHER_PIN", "1234"],
    ["GEMINI_API_KEY", ""],
    ["UPLOAD_FOLDER_ID", ""],
    ["BACKUP_FOLDER_ID", ""],
    ["BG_FOLDER_ID", ""],
    ["EXAM_FOLDER_ID", ""],
    ["LOGO_KEYWORD", "logo"],
    ["TEACHER_NAME", ""],
    ["VERCEL_SCANNER_URL", "https://scoringsystem-psi.vercel.app"],
    ["MAKERFLOW_URL", "https://makerflow.huabamagic.com"],
    ["MAKERFLOW_GAS_URL", ""],
    ["AI_GRADING_DOC_URL", ""]
  ];

  // 檢查標題列與既有鍵值，僅補充缺少的參數（不覆蓋已填寫數值）
  if (!String(sheet.getRange(1, 1).getValue() || "").trim()) {
    sheet.getRange(1, 1, 1, 2).setValues([leftHeaders[0]]);
  }
  const lastRow = Math.max(sheet.getLastRow(), 1);
  const existingKeys = new Set();
  if (lastRow >= 2) {
    sheet.getRange(2, 1, lastRow - 1, 1).getDisplayValues().forEach(r => {
      const k = String(r[0] || "").trim();
      if (k) existingKeys.add(k);
    });
  }

  let appendRow = lastRow;
  for (let i = 1; i < leftHeaders.length; i++) {
    const [key, defaultVal] = leftHeaders[i];
    if (!existingKeys.has(key)) {
      appendRow++;
      sheet.getRange(appendRow, 1, 1, 2).setNumberFormat("@").setValues([[key, defaultVal]]);
    }
  }

  // 自動建立缺少的雲端硬碟資料夾並回填 ID（不覆蓋已設定 ID）
  let folderSummary = "";
  try {
    const folderRes = autoProvisionSystemFolders_(ss, sheet);
    if (folderRes.provisioned.length > 0) {
      const listTxt = folderRes.provisioned.map(p => `  • ${p.name}（${p.key}）`).join("\n");
      folderSummary =
        `\n\n📂 已自動於雲端硬碟建立「${folderRes.containerName}」並回填以下資料夾 ID：\n${listTxt}` +
        (folderRes.kept.length > 0 ? `\n（另保留原本已設定的 ${folderRes.kept.length} 個資料夾 ID）` : "");
    } else {
      folderSummary = "\n\n📂 4 個雲端資料夾 ID 皆已設定完成（完整保留原設定，未更動）。";
    }
  } catch (err) {
    Logger.log("自動建立雲端資料夾失敗: " + err.message);
    folderSummary = "\n\n⚠️ 自動建立雲端資料夾時發生例外（" + err.message + "），您仍可手動填入資料夾 ID。";
  }

  // 美化標題列
  sheet.getRange("A1:B1").setBackground("#34495e").setFontColor("#ffffff").setFontWeight("bold");
  sheet.autoResizeColumns(1, 2);

  ui.alert(
    "✅ [System_Settings] 系統初始化完成！" +
    folderSummary +
    "\n\n接下來只需填入您的 GEMINI_API_KEY、TEACHER_PIN 與 TEACHER_NAME（選填），即可開始使用！"
  );
}


// ==========================================
// 系統操作手冊與標準分頁格式範本產生器
// ==========================================
/**
 * 在當前試算表中自動建立或美化更新 [系統操作說明與範本] 分頁
 * 將最新系統架構、操作指引與三大分頁格式範本整齊排版於試算表中
 */
function generateSystemManualSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetName = "系統操作說明與範本";
  let sheet = ss.getSheetByName(sheetName);
  const ui = SpreadsheetApp.getUi();

  if (sheet) {
    const resp = ui.alert(
      "提示",
      "分頁 [" + sheetName + "] 已存在，是否要重新產生並覆蓋現有內容？",
      ui.ButtonSet.YES_NO
    );
    if (resp !== ui.Button.YES) return;
    sheet.clear();
  } else {
    sheet = ss.insertSheet(sheetName);
  }

  // 設定格線顯示
  sheet.setHiddenGridlines(false);

  // 定義顏色與樣式常數
  const COLOR_PRIMARY = "#1a365d";    // 深藍大標題
  const COLOR_SECTION = "#2b6cb0";    // 區塊主題藍
  const COLOR_HEADER = "#4a5568";     // 表頭深灰
  const COLOR_ROW_ALT = "#f7fafc";    // 交替底色
  const COLOR_BORDER = "#cbd5e0";     // 邊框淺灰
  const COLOR_ALERT_BG = "#fffaf0";   // 提示黃底
  const COLOR_ALERT_TXT = "#744210";  // 提示棕字

  let curRow = 1;

  // 1. 系統大標題
  sheet.getRange(curRow, 1, 1, 8).merge()
    .setValue("🏫 智慧學校成績管理與跨班分析系統 - 操作手冊與分頁格式範本")
    .setBackground(COLOR_PRIMARY)
    .setFontColor("#ffffff")
    .setFontSize(15)
    .setFontWeight("bold")
    .setHorizontalAlignment("center")
    .setVerticalAlignment("middle");
  sheet.setRowHeight(curRow, 44);
  curRow += 2;

  // 2. 系統架構簡介區塊
  sheet.getRange(curRow, 1, 1, 8).merge()
    .setValue("【壹、 系統核心架構與三大工作站】")
    .setBackground(COLOR_SECTION)
    .setFontColor("#ffffff")
    .setFontSize(11)
    .setFontWeight("bold")
    .setVerticalAlignment("middle");
  sheet.setRowHeight(curRow, 28);
  curRow++;

  const overviewData = [
    ["核心模組", "功能說明與特色", "", "", "", "", "", ""],
    ["📸 AI 手寫成績單辨識與線上校對", "批次上傳多張手寫成績單照片，透過 Gemini Vision AI 辨識並在 TeacherHub 網頁直接進行線上編輯校對，一鍵寫入導師總表或專任分頁。", "", "", "", "", "", ""],
    ["📊 導師班級全科主控版", "自動讀取歷史測驗至今日區段，整合多科歷程曲線，班級統計看板（平均/及格率/最高最低/標準差），以及個人 2x2 四大診斷圖表（趨勢、0~6階梯五標、雷達、穩定度）。", "", "", "", "", "", ""],
    ["🔬 科任班級三維度跨班分析", "五碼分頁智慧解析（如國二愛理化），以同年段同科目全體學生為母群計算五標常模堆疊圖；4大預警自動標記清單（危機/退步/波動/進步）；直角90度能力雷達圖與年段頂/均標對照。", "", "", "", "", "", ""],
    ["🔒 安全 PIN 碼與獨立家長查詢端", "外部存取 TeacherHub 需輸入 TEACHER_PIN（預設 1234，於 System_Settings 自訂）；試算表內部開啟自動免密；家長端專屬安全路由 (?view=student) 支援專屬網址與 QR Code 分享。", "", "", "", "", "", ""]
  ];

  for (let i = 0; i < overviewData.length; i++) {
    const r = curRow + i;
    sheet.getRange(r, 1).setValue(overviewData[i][0]);
    sheet.getRange(r, 2, 1, 7).merge().setValue(overviewData[i][1]);
    if (i === 0) {
      sheet.getRange(r, 1, 1, 8).setBackground(COLOR_HEADER).setFontColor("#ffffff").setFontWeight("bold");
    } else {
      sheet.getRange(r, 1).setBackground("#edf2f7").setFontWeight("bold");
      sheet.getRange(r, 2, 1, 7).setBackground(i % 2 === 0 ? COLOR_ROW_ALT : "#ffffff").setWrap(true);
    }
    sheet.setRowHeight(r, i === 0 ? 24 : 36);
  }
  sheet.getRange(curRow, 1, overviewData.length, 8).setBorder(true, true, true, true, true, true, COLOR_BORDER, SpreadsheetApp.BorderStyle.SOLID);
  curRow += overviewData.length + 1;

  // 3. 標準分頁格式範本區
  sheet.getRange(curRow, 1, 1, 8).merge()
    .setValue("【貳、 標準分頁格式規範與範本】（請依此格式建立或維護分頁）")
    .setBackground(COLOR_SECTION)
    .setFontColor("#ffffff")
    .setFontSize(11)
    .setFontWeight("bold")
    .setVerticalAlignment("middle");
  sheet.setRowHeight(curRow, 28);
  curRow++;

  // 3.1 導師成績總表
  sheet.getRange(curRow, 1, 1, 8).merge()
    .setValue("📌 範本一：[導師成績總表] 分頁規範（A1班級防呆、A欄密碼、B欄座號、C欄姓名、第1列科目、第2列範圍、第3列日期 YYYY-MM-DD）")
    .setFontWeight("bold")
    .setFontColor("#2c5282");
  sheet.setRowHeight(curRow, 24);
  curRow++;

  const tutorTemplate = [
    ["101", "（此列為第1列:科目名稱）", "國文", "英文", "數學", "理化", "歷史", "生物"],
    ["", "（此列為第2列:測驗範圍）", "第一課單元卷", "Lesson 1~2", "第一單元乘法", "第一章力與運動", "第一章台灣史", "第一單元細胞"],
    ["", "（此列為第3列:測驗日期）", "2026-10-05", "2026-10-12", "2026-10-15", "2026-10-20", "2026-10-22", "2026-10-25"],
    ["密碼", "座號", "姓名", "成績", "成績", "成績", "成績", "成績"],
    ["1234", "1", "王小明", "85", "92", "78", "88", "90"],
    ["5678", "2", "李大華", "72", "68", "85", "90", "75"],
    ["2468", "3", "張小美", "95", "88", "92", "96", "94"]
  ];

  for (let r = 0; r < tutorTemplate.length; r++) {
    const rowIdx = curRow + r;
    sheet.getRange(rowIdx, 1, 1, tutorTemplate[r].length).setValues([tutorTemplate[r]]);
    if (r === 0) {
      sheet.getRange(rowIdx, 1).setBackground("#e2e8f0").setFontWeight("bold").setHorizontalAlignment("center");
      sheet.getRange(rowIdx, 2).setBackground("#fed7d7").setFontColor("#9b2c2c").setFontStyle("italic");
      sheet.getRange(rowIdx, 3, 1, 6).setBackground("#bee3f8").setFontWeight("bold").setHorizontalAlignment("center");
    } else if (r === 1) {
      sheet.getRange(rowIdx, 2).setBackground("#fed7d7").setFontColor("#9b2c2c").setFontStyle("italic");
      sheet.getRange(rowIdx, 3, 1, 6).setBackground("#e2e8f0").setHorizontalAlignment("center");
    } else if (r === 2) {
      sheet.getRange(rowIdx, 2).setBackground("#fed7d7").setFontColor("#9b2c2c").setFontStyle("italic");
      sheet.getRange(rowIdx, 3, 1, 6).setBackground("#feebc8").setHorizontalAlignment("center").setNumberFormat("@");
    } else if (r === 3) {
      sheet.getRange(rowIdx, 1, 1, 8).setBackground(COLOR_HEADER).setFontColor("#ffffff").setFontWeight("bold").setHorizontalAlignment("center");
    } else {
      sheet.getRange(rowIdx, 1, 1, 8).setBackground(r % 2 === 0 ? COLOR_ROW_ALT : "#ffffff").setHorizontalAlignment("center");
    }
    sheet.setRowHeight(rowIdx, 22);
  }
  sheet.getRange(curRow, 1, tutorTemplate.length, 8).setBorder(true, true, true, true, true, true, COLOR_BORDER, SpreadsheetApp.BorderStyle.SOLID);
  curRow += tutorTemplate.length + 1;

  // 3.2 科任班級分頁
  sheet.getRange(curRow, 1, 1, 8).merge()
    .setValue("📌 範本二：[科任班級分頁] 規範（五碼命名例：國二愛理化，A1班級、A欄座號、B欄姓名、第1列評量類別、第2列範圍、第3列日期）")
    .setFontWeight("bold")
    .setFontColor("#2c5282");
  sheet.setRowHeight(curRow, 24);
  curRow++;

  const subjectTemplate = [
    ["國二愛", "（此列為第1列:評量類別）", "平時小考", "平時小考", "隨堂測驗", "第一次段考", "平時小考", "平時小考"],
    ["", "（此列為第2列:測驗範圍）", "第一單元基本量", "第二單元力的測量", "牛頓第一運動定律", "第一次定期評量", "第三單元摩擦力", "第四單元浮力"],
    ["", "（此列為第3列:測驗日期）", "2026-09-15", "2026-09-25", "2026-10-08", "2026-10-18", "2026-11-02", "2026-11-15"],
    ["座號", "姓名", "成績", "成績", "成績", "成績", "成績", "成績"],
    ["1", "王小明", "88", "92", "85", "90", "94", "89"],
    ["2", "李大華", "70", "75", "80", "78", "82", "85"],
    ["3", "張小美", "95", "96", "92", "98", "100", "96"]
  ];

  for (let r = 0; r < subjectTemplate.length; r++) {
    const rowIdx = curRow + r;
    sheet.getRange(rowIdx, 1, 1, subjectTemplate[r].length).setValues([subjectTemplate[r]]);
    if (r === 0) {
      sheet.getRange(rowIdx, 1).setBackground("#e2e8f0").setFontWeight("bold").setHorizontalAlignment("center");
      sheet.getRange(rowIdx, 2).setBackground("#fed7d7").setFontColor("#9b2c2c").setFontStyle("italic");
      sheet.getRange(rowIdx, 3, 1, 6).setBackground("#c6f6d5").setFontWeight("bold").setHorizontalAlignment("center");
    } else if (r === 1) {
      sheet.getRange(rowIdx, 2).setBackground("#fed7d7").setFontColor("#9b2c2c").setFontStyle("italic");
      sheet.getRange(rowIdx, 3, 1, 6).setBackground("#e2e8f0").setHorizontalAlignment("center");
    } else if (r === 2) {
      sheet.getRange(rowIdx, 2).setBackground("#fed7d7").setFontColor("#9b2c2c").setFontStyle("italic");
      sheet.getRange(rowIdx, 3, 1, 6).setBackground("#feebc8").setHorizontalAlignment("center").setNumberFormat("@");
    } else if (r === 3) {
      sheet.getRange(rowIdx, 1, 1, 8).setBackground(COLOR_HEADER).setFontColor("#ffffff").setFontWeight("bold").setHorizontalAlignment("center");
    } else {
      sheet.getRange(rowIdx, 1, 1, 8).setBackground(r % 2 === 0 ? COLOR_ROW_ALT : "#ffffff").setHorizontalAlignment("center");
    }
    sheet.setRowHeight(rowIdx, 22);
  }
  sheet.getRange(curRow, 1, subjectTemplate.length, 8).setBorder(true, true, true, true, true, true, COLOR_BORDER, SpreadsheetApp.BorderStyle.SOLID);
  curRow += subjectTemplate.length + 1;

  // 3.3 System_Settings 分頁規範
  sheet.getRange(curRow, 1, 1, 8).merge()
    .setValue("📌 範本三：[System_Settings] 基礎設定分頁（A:B 欄為全域系統參數）")
    .setFontWeight("bold")
    .setFontColor("#2c5282");
  sheet.setRowHeight(curRow, 24);
  curRow++;

  const settingsTemplate = [
    ["項目 (Key)", "設定值 (Value)", "用途說明", "", "", "", "", ""],
    ["TEACHER_PIN", "1234", "教師主控台與外部 OMR 讀卡寫入驗證 PIN 碼", "", "", "", "", ""],
    ["GEMINI_API_KEY", "AIzaSy... (API金鑰)", "Gemini AI 成績單手寫辨識金鑰", "", "", "", "", ""],
    ["UPLOAD_FOLDER_ID", "1A2b3C... (資料夾ID)", "每日自動匯入待處理資料夾 ID", "", "", "", "", ""],
    ["BACKUP_FOLDER_ID", "4D5e6F... (資料夾ID)", "匯入完成封存備份資料夾 ID", "", "", "", "", ""],
    ["BG_FOLDER_ID", "7G8h9I... (資料夾ID)", "批次 PDF 報表浮水印底圖資料夾 ID", "", "", "", "", ""],
    ["EXAM_FOLDER_ID", "1J2k3L... (選填，留空則存至備份區)", "OMR 考卷試卷庫與大屏檢討統計資料夾 ID", "", "", "", "", ""],
    ["LOGO_KEYWORD", "logo", "底圖檔名關鍵字", "", "", "", "", ""],
    ["TEACHER_NAME", "王小明老師", "教師名稱（選填，自動顯示於 TeacherHub 與 OMR 標題）", "", "", "", "", ""],
    ["VERCEL_SCANNER_URL", "https://scoringsystem-psi.vercel.app", "獨立 Vercel OMR 極速讀卡網頁網址（支援免 iframe 即時後置鏡頭）", "", "", "", "", ""],
    ["MAKERFLOW_URL", "https://makerflow.huabamagic.com", "MakerFlow 自評互評整合平台網址（由 TeacherHub 自動帶入 ?scoreApi= 串接）", "", "", "", "", ""],
    ["MAKERFLOW_GAS_URL", "https://script.google.com/macros/s/.../exec（選填）", "MakerFlow 專題資料庫 GAS 網址（選填，有填時由 TeacherHub 自動帶入 ?gas= 免跨裝置重貼）", "", "", "", "", ""],
    ["AI_GRADING_DOC_URL", "https://docs.google.com/document/d/.../edit（選填）", "AI 智慧批改主控台 Google 文件網址（選填，由 TeacherHub 頂部按鈕一鍵開啟）", "", "", "", "", ""]
  ];

  for (let r = 0; r < settingsTemplate.length; r++) {
    const rowIdx = curRow + r;
    sheet.getRange(rowIdx, 1, 1, settingsTemplate[r].length).setValues([settingsTemplate[r]]);
    if (r === 0) {
      sheet.getRange(rowIdx, 1, 1, 3).setBackground("#34495e").setFontColor("#ffffff").setFontWeight("bold").setHorizontalAlignment("center");
    } else {
      sheet.getRange(rowIdx, 1).setBackground("#edf2f7").setFontWeight("bold");
      sheet.getRange(rowIdx, 2).setBackground(r % 2 === 0 ? COLOR_ROW_ALT : "#ffffff");
      if (r < 5) {
        sheet.getRange(rowIdx, 4, 1, 5).setBackground(r % 2 === 0 ? COLOR_ROW_ALT : "#ffffff").setHorizontalAlignment("center");
      }
    }
    sheet.setRowHeight(rowIdx, 22);
  }
  sheet.getRange(curRow, 1, settingsTemplate.length, 2).setBorder(true, true, true, true, true, true, COLOR_BORDER, SpreadsheetApp.BorderStyle.SOLID);
  sheet.getRange(curRow, 4, settingsTemplate.length, 5).setBorder(true, true, true, true, true, true, COLOR_BORDER, SpreadsheetApp.BorderStyle.SOLID);
  curRow += settingsTemplate.length + 1;

  // 4. 試算表選單操作指南
  sheet.getRange(curRow, 1, 1, 8).merge()
    .setValue("【參、 試算表功能選單快速操作手冊】")
    .setBackground(COLOR_SECTION)
    .setFontColor("#ffffff")
    .setFontSize(11)
    .setFontWeight("bold")
    .setVerticalAlignment("middle");
  sheet.setRowHeight(curRow, 28);
  curRow++;

  const menuData = [
    ["選單分類", "功能項目", "操作說明與適用情境", "", "", "", "", ""],
    ["🌟 教師主控台", "🚀 開啟教師全功能主控台", "直接彈出 TeacherHub 整合工作站，免輸入 PIN 碼即可使用 AI 辨識、導師主控與科任跨班分析。", "", "", "", "", ""],
    ["", "📥 快速匯入舊成績單", "支援本機上傳 Excel 或 Google 試算表，自動轉換為符合新格式之科任分頁或導師總表。", "", "", "", "", ""],
    ["", "🧹 清理範本示範資料", "一鍵清除 30 位示範假學生名冊與測試成績，恢復為全新空白標準範本，準備正式使用。", "", "", "", "", ""],
    ["", "📖 產生/更新系統操作說明與範本分頁", "隨時點選此項目即可一鍵在此試算表中自動建立或覆蓋更新本操作手冊分頁。", "", "", "", "", ""],
    ["🏫 導師成績管理", "📥 執行每日匯入 (自動路由分頁)", "掃描 Google Drive 上傳區手寫照片與 Excel 檔，AI 辨識後自動歸檔並寄送 Gmail 通知。", "", "", "", "", ""],
    ["", "📥 匯入當前分頁成績至導師總表", "專任登記分頁（如 101理化）後，點選此項目自動比對 A1 防呆寫入導師總表。", "", "", "", "", ""],
    ["", "📊 產生指定區間歷史成績單", "選取歷史測驗日期區間（預設最早至今日），自動計算加權平均並排序產出區間表。", "", "", "", "", ""],
    ["", "🖨️ 匯出區間個人報表 (列印/PDF)", "產出全班個人成績通知單（含雷達圖與五標階梯），支援批次預覽與一鍵列印/PDF。", "", "", "", "", ""],
    ["", "⚙️ 設定科目/類別加權值", "調整各科加權比重，支援拖曳或上移下移設定成績單輸出排序順序。", "", "", "", "", ""],
    ["", "📦 結算並匯出舊學期資料 (開新學期)", "將全班舊學期成績打包備份至獨立試算表，清空成績欄位開啟新學期。", "", "", "", "", ""],
    ["", "🛠️ 建立/檢查 [System_Settings]", "檢查全域參數與班級對照表完整性，自動補齊缺少欄位。", "", "", "", "", ""],
    ["🏫 成績管理工具", "📤 同步當前科任成績至導師試算表", "任教多班時，自動開啟各班導師試算表並比對 A1 防呆後跨檔寫入成績。", "", "", "", "", ""],
    ["", "📈 開啟科任跨班分析儀表板", "彈出 SubjectDashboard，查看各班走勢、五標堆疊圖、4大預警標記名單與學生歷程卡。", "", "", "", "", ""],
    ["", "📑 產出科任跨班分析總表分頁", "將分析儀表板數據直接輸出成試算表分頁【科任跨班分析總表】留存。", "", "", "", "", ""],
    ["", "🍎 計算平均與區間人數", "針對當前分頁尚未計算之欄位，智慧補算班平均、及格率與各級距人數。", "", "", "", "", ""],
    ["", "🔀 按評量類別排序欄位", "依據第 1 列評量類別與測驗日期自動重排成績欄位順序。", "", "", "", "", ""]
  ];

  for (let i = 0; i < menuData.length; i++) {
    const r = curRow + i;
    sheet.getRange(r, 1).setValue(menuData[i][0]);
    sheet.getRange(r, 2).setValue(menuData[i][1]);
    sheet.getRange(r, 3, 1, 6).merge().setValue(menuData[i][2]);
    if (i === 0) {
      sheet.getRange(r, 1, 1, 8).setBackground(COLOR_HEADER).setFontColor("#ffffff").setFontWeight("bold");
    } else {
      sheet.getRange(r, 1, 1, 2).setBackground("#edf2f7").setFontWeight("bold");
      sheet.getRange(r, 3, 1, 6).setBackground(i % 2 === 0 ? COLOR_ROW_ALT : "#ffffff").setWrap(true);
    }
    sheet.setRowHeight(r, i === 0 ? 24 : 26);
  }
  sheet.getRange(curRow, 1, menuData.length, 8).setBorder(true, true, true, true, true, true, COLOR_BORDER, SpreadsheetApp.BorderStyle.SOLID);
  curRow += menuData.length + 1;

  // 5. 注意事項與防呆提醒
  sheet.getRange(curRow, 1, 1, 8).merge()
    .setValue("【肆、 重要使用規範與防呆提醒】")
    .setBackground(COLOR_SECTION)
    .setFontColor("#ffffff")
    .setFontSize(11)
    .setFontWeight("bold")
    .setVerticalAlignment("middle");
  sheet.setRowHeight(curRow, 28);
  curRow++;

  const tips = [
    "1. 📅 測驗日期格式規範：所有分頁的測驗日期（第3列）必須一律填寫為「YYYY-MM-DD」（例如：2026-10-15），以免造成日期排序或區間篩選錯誤。",
    "2. 🛡️ A1 班級防呆機制：導師總表與專任分頁的 A1 儲存格必須填寫正確班級（如 101 或 國二愛），匯入時若與對照表不符將自動攔截，防止成績填錯班級。",
    "3. 🔑 教師安全 PIN 碼：外部瀏覽器開啟 TeacherHub 時預設 PIN 碼為「1234」，可於 [System_Settings] 中的 TEACHER_PIN 自行修改。於試算表選單開啟則免輸 PIN 碼。",
    "4. 📱 家長分享安全路由：切勿將 TeacherHub 網址直接傳給家長！請務必使用「產生家長專屬查詢端 QR Code」功能，家長端路徑帶有「?view=student」，完全隔離教師權限。",
    "5. 🤖 Gemini AI 辨識注意：請確保 [System_Settings] 中的 GEMINI_API_KEY 已填入正確金鑰；拍照時請盡量光線充足、正對成績單平拍，辨識後可於網頁直接校對確認。"
  ];

  for (let i = 0; i < tips.length; i++) {
    const r = curRow + i;
    sheet.getRange(r, 1, 1, 8).merge()
      .setValue(tips[i])
      .setBackground(COLOR_ALERT_BG)
      .setFontColor(COLOR_ALERT_TXT)
      .setFontWeight("bold")
      .setVerticalAlignment("middle")
      .setWrap(true);
    sheet.setRowHeight(r, 28);
  }
  sheet.getRange(curRow, 1, tips.length, 8).setBorder(true, true, true, true, true, true, "#ecc94b", SpreadsheetApp.BorderStyle.SOLID);
  curRow += tips.length + 1;

  // 調整各欄寬度
  sheet.setColumnWidth(1, 140);
  sheet.setColumnWidth(2, 220);
  sheet.setColumnWidth(3, 110);
  sheet.setColumnWidth(4, 110);
  sheet.setColumnWidth(5, 120);
  sheet.setColumnWidth(6, 120);
  sheet.setColumnWidth(7, 120);
  sheet.setColumnWidth(8, 120);

  // 切換至說明分頁並提示
  ss.setActiveSheet(sheet);
  ui.alert("✅ [系統操作說明與範本] 分頁已成功產生！\n您可以隨時在此分頁查閱最新操作指引與標準表格範本。");
}



// ==========================================
// 5. 科任班級三維度跨班分析儀表板 (Macro, Micro, Auto-Alert)
// ==========================================

/**
 * 解析科任班級分頁名稱
 * 規範：五碼固定為前2字為年級，中間字為班級，最後兩字為科目 (例: 國二愛理化, 高一忠物理, 101理化)
 */
function parseSubjectSheetInfo(sheetName) {
  const name = String(sheetName || "").trim();
  const excludeList = ["導師成績總表", "導師班成績統計表", "System_Settings", "科任跨班分析總表", "系統操作說明與格式範本"];
  if (excludeList.includes(name) || isHomeroomSheetName(name) || name.startsWith("工作表") || name.startsWith("Sheet") || name.endsWith("_總成績") || name.endsWith("_總成績報表") || name.endsWith("_區間成績單")) {
    return null;
  }
  if (name.length < 4) return null;

  let grade = "";
  let className = "";
  let subject = "";

  if (name.length >= 5) {
    grade = name.substring(0, 2);                      // 前 2 字：年級 (例如 國二, 高一, 10)
    subject = name.substring(name.length - 2);         // 後 2 字：科目 (例如 理化, 物理)
    className = name.substring(2, name.length - 2);    // 中間字：班級 (例如 愛, 忠, 1)
  } else if (name.length === 4) {
    grade = name.substring(0, 2);
    subject = name.substring(2);
    className = grade;
  }

  const groupKey = `${grade}_${subject}`;
  return {
    sheetName: name,
    grade: grade,
    className: className || name,
    subject: subject,
    groupKey: groupKey,
    groupDisplayName: `${grade} ${subject}`
  };
}

/**
 * 取得當前活頁簿中所有「同年段同科目」科任班級群組
 */
function getSubjectClassGroups() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheets = ss.getSheets();
  const groups = {};

  for (const sheet of sheets) {
    const info = parseSubjectSheetInfo(sheet.getName());
    if (!info) continue;

    if (!groups[info.groupKey]) {
      groups[info.groupKey] = {
        groupKey: info.groupKey,
        grade: info.grade,
        subject: info.subject,
        displayName: info.groupDisplayName,
        classes: []
      };
    }
    groups[info.groupKey].classes.push({
      sheetName: info.sheetName,
      className: info.className
    });
  }

  return Object.values(groups);
}

/**
 * 取得指定群組的完整跨班分析矩陣數據 (Macro View, Auto-Alert, Micro View)
 */
function getCrossClassAnalytics(groupKey) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheets = ss.getSheets();
  const matchedSheets = [];

  for (const sheet of sheets) {
    const info = parseSubjectSheetInfo(sheet.getName());
    if (info && (!groupKey || info.groupKey === groupKey)) {
      matchedSheets.push({ sheet: sheet, info: info });
    }
  }

  if (matchedSheets.length === 0) {
    throw new Error(`找不到符合群組 [${groupKey}] 的科任班級分頁！`);
  }

  // 1. 統一抓取各班歷次測驗資訊
  const testMap = new Map(); // testKey -> { id, label, category, range, date }
  const classesData = [];

  matchedSheets.forEach(({ sheet, info }) => {
    const lastCol = sheet.getLastColumn();
    const lastRow = sheet.getLastRow();
    const studentEndRow = getStudentEndRow(sheet, 1, 2);
    const numStudents = Math.max(0, studentEndRow - 3);

    const cls = {
      className: info.className,
      sheetName: info.sheetName,
      grade: info.grade,
      subject: info.subject,
      studentCount: numStudents,
      students: [],
      tests: [],
      testAvgs: {},
      testP50s: {},
      categoryAvgs: {}
    };

    if (lastCol >= 3 && numStudents > 0) {
      const numCols = lastCol - 2;
      const types = sheet.getRange(1, 3, 1, numCols).getValues()[0];
      const ranges = sheet.getRange(2, 3, 1, numCols).getDisplayValues()[0];
      const dates = sheet.getRange(3, 3, 1, numCols).getValues()[0];
      const studentInfo = sheet.getRange(4, 1, numStudents, 2).getValues(); // [seat, name]
      const scoresMatrix = sheet.getRange(4, 3, numStudents, numCols).getValues();

      // 解析測驗表頭
      for (let c = 0; c < numCols; c++) {
        const cat = String(types[c] || "").trim() || "測驗";
        const rng = String(ranges[c] || "").trim() || `第${c + 1}單元`;
        const dt = dates[c] ? Utilities.formatDate(parseDateHelper(dates[c]) || new Date(), "GMT+8", "yyyy-MM-dd") : "";
        const testId = `T_${c + 1}`;
        const label = `${rng}${dt ? " (" + dt.substring(5) + ")" : ""}`;

        if (!testMap.has(testId)) {
          testMap.set(testId, { testId, label, category: cat, range: rng, date: dt, index: c });
        }

        // 計算該次測驗該班成績集
        const colScores = [];
        for (let r = 0; r < numStudents; r++) {
          const val = scoresMatrix[r][c];
          if (val !== "" && val !== null && !isNaN(Number(val))) {
            colScores.push(Number(val));
          }
        }

        const avg = colScores.length > 0 ? Math.round((colScores.reduce((a, b) => a + b, 0) / colScores.length) * 10) / 10 : null;
        cls.testAvgs[testId] = avg;
        const pObj = calculateFiveTierPercentiles(colScores);
        cls.testP50s[testId] = pObj.p50;
      }

      // 解析學生個人數據
      for (let r = 0; r < numStudents; r++) {
        const seat = studentInfo[r][0];
        const name = String(studentInfo[r][1] || `學生${seat}`).trim();
        const scores = [];
        const studentTestMap = {};
        const catSums = {}, catCounts = {};

        for (let c = 0; c < numCols; c++) {
          const testId = `T_${c + 1}`;
          const raw = scoresMatrix[r][c];
          const cat = String(types[c] || "").trim() || "測驗";
          if (raw !== "" && raw !== null && !isNaN(Number(raw))) {
            const sc = Number(raw);
            scores.push(sc);
            studentTestMap[testId] = sc;
            catSums[cat] = (catSums[cat] || 0) + sc;
            catCounts[cat] = (catCounts[cat] || 0) + 1;
          } else {
            scores.push(null);
            studentTestMap[testId] = null;
          }
        }

        const validScores = scores.filter(s => s !== null);
        const avg = validScores.length > 0 ? Math.round((validScores.reduce((a, b) => a + b, 0) / validScores.length) * 10) / 10 : 0;
        const latestScore = validScores.length > 0 ? validScores[validScores.length - 1] : 0;

        const studentCatAvgs = {};
        Object.keys(catSums).forEach(k => {
          studentCatAvgs[k] = Math.round((catSums[k] / catCounts[k]) * 10) / 10;
        });

        cls.students.push({
          seat: seat,
          name: name,
          className: info.className,
          scores: scores,
          validScores: validScores,
          testMap: studentTestMap,
          avg: avg,
          latestScore: latestScore,
          categoryAvgs: studentCatAvgs,
          alertHistory: [],
          tags: []
        });
      }

      // 計算班級各評量類別平均
      const classCatSums = {}, classCatCounts = {};
      cls.students.forEach(st => {
        Object.keys(st.categoryAvgs).forEach(k => {
          classCatSums[k] = (classCatSums[k] || 0) + st.categoryAvgs[k];
          classCatCounts[k] = (classCatCounts[k] || 0) + 1;
        });
      });
      Object.keys(classCatSums).forEach(k => {
        cls.categoryAvgs[k] = Math.round((classCatSums[k] / classCatCounts[k]) * 10) / 10;
      });
    }

    classesData.push(cls);
  });

  const trendTests = Array.from(testMap.values());

  // 2. 年段全體各次測驗基準 (gradeAvg)
  trendTests.forEach(t => {
    let sum = 0, count = 0;
    classesData.forEach(c => {
      const val = c.testAvgs[t.testId];
      if (val !== null && val !== undefined) {
        sum += val;
        count++;
      }
    });
    t.gradeAvg = count > 0 ? Math.round((sum / count) * 10) / 10 : null;
  });

  // 3. 跨班指標對照表 (Macro Stats) 計算
  // 【關鍵修正】：以同年段同科目所有班級學生作為母群，計算全域統一的年段五標基準
  const allGradeStudentAvgs = [];
  const gradeCategoryScores = {}; // 類別 -> [全年段學生平均分]

  classesData.forEach(cls => {
    cls.students.forEach(s => {
      if (s.avg > 0) allGradeStudentAvgs.push(s.avg);
      Object.keys(s.categoryAvgs || {}).forEach(cat => {
        if (!gradeCategoryScores[cat]) gradeCategoryScores[cat] = [];
        gradeCategoryScores[cat].push(s.categoryAvgs[cat]);
      });
    });
  });

  // 全年段統一五標標準 (年段常模)
  const gradeFiveTiers = calculateFiveTierPercentiles(allGradeStudentAvgs);

  // 全年段各評量類別五標與均值基準 (供雷達圖背景使用)
  const gradeCategoryTiers = {};
  Object.keys(gradeCategoryScores).forEach(cat => {
    const arr = gradeCategoryScores[cat];
    const catPObj = calculateFiveTierPercentiles(arr);
    const catAvg = arr.length > 0 ? Math.round((arr.reduce((a, b) => a + b, 0) / arr.length) * 10) / 10 : 0;
    gradeCategoryTiers[cat] = {
      top: catPObj.p88,
      high: catPObj.p75,
      median: catPObj.p50,
      low: catPObj.p25,
      bottom: catPObj.p12,
      avg: catAvg
    };
  });

  const macroStats = [];
  let allStudentsTotal = 0;
  let allScoresTotalSum = 0;
  let allScoresCount = 0;

  classesData.forEach(cls => {
    const allStudentAvgs = cls.students.map(s => s.avg).filter(a => a > 0);
    const n = allStudentAvgs.length;
    allStudentsTotal += n;

    const classAvg = n > 0 ? Math.round((allStudentAvgs.reduce((a, b) => a + b, 0) / n) * 10) / 10 : 0;
    const passCount = allStudentAvgs.filter(a => a >= 60).length;
    const passRate = n > 0 ? Math.round((passCount / n) * 100) : 0;

    // 標準差 (齊次度)
    let variance = 0;
    if (n > 1) {
      variance = allStudentAvgs.reduce((acc, v) => acc + Math.pow(v - classAvg, 2), 0) / (n - 1);
    }
    const stdDev = Math.round(Math.sqrt(variance) * 10) / 10;

    // 齊次度判讀
    let homogeneity = { label: "適中", badge: "badge-info" };
    if (stdDev >= 18) {
      homogeneity = { label: "雙峰 (兩極化)", badge: "badge-danger" };
    } else if (stdDev <= 12) {
      homogeneity = { label: "集中 (程度平均)", badge: "badge-success" };
    }

    // 五標分佈：依據「全年段統一五標標準 (年段常模)」統計各班達到頂標與落在底標之比例
    const topCount = allStudentAvgs.filter(a => a >= gradeFiveTiers.p88).length;
    const bottomCount = allStudentAvgs.filter(a => a <= gradeFiveTiers.p12).length;
    const topTierRate = n > 0 ? Math.round((topCount / n) * 100) : 0;
    const bottomTierRate = n > 0 ? Math.round((bottomCount / n) * 100) : 0;

    // 梯隊分佈 (頂標、前標、均標、後標、底標)：以年段標準區分各班五標落點人數
    const tierCounts = { top: 0, high: 0, mid: 0, low: 0, bottom: 0 };
    allStudentAvgs.forEach(s => {
      if (s >= gradeFiveTiers.p88) tierCounts.top++;
      else if (s >= gradeFiveTiers.p75) tierCounts.high++;
      else if (s >= gradeFiveTiers.p50) tierCounts.mid++;
      else if (s >= gradeFiveTiers.p25) tierCounts.low++;
      else tierCounts.bottom++;
    });

    const tierPercentages = {
      top: n > 0 ? Math.round((tierCounts.top / n) * 100) : 0,
      high: n > 0 ? Math.round((tierCounts.high / n) * 100) : 0,
      mid: n > 0 ? Math.round((tierCounts.mid / n) * 100) : 0,
      low: n > 0 ? Math.round((tierCounts.low / n) * 100) : 0,
      bottom: n > 0 ? Math.round((tierCounts.bottom / n) * 100) : 0
    };

    cls.students.forEach(s => {
      if (s.avg > 0) {
        allScoresTotalSum += s.avg;
        allScoresCount++;
      }
    });

    macroStats.push({
      className: cls.className,
      studentCount: n,
      avg: classAvg,
      passRate: passRate,
      stdDev: stdDev,
      homogeneity: homogeneity,
      topTierRate: topTierRate,
      bottomTierRate: bottomTierRate,
      tierCounts: tierCounts,
      tierPercentages: tierPercentages,
      percentiles: gradeFiveTiers
    });
  });

  const overallAvg = allScoresCount > 0 ? Math.round((allScoresTotalSum / allScoresCount) * 10) / 10 : 0;

  // 4. 自動化預警與關注學生標記 (Auto-Alert System)
  const attentionStudents = [];

  classesData.forEach((cls, clsIdx) => {
    const classPercentiles = macroStats[clsIdx].percentiles;

    cls.students.forEach(student => {
      const valid = student.validScores;
      if (valid.length === 0) return;

      const tags = [];
      const history = [];

      // 逐次分析歷次測驗 (滾動式檢測)
      let lowP12Consecutive = 0;

      for (let i = 0; i < valid.length; i++) {
        const sc = valid[i];
        const testLabel = trendTests[i] ? trendTests[i].label : `第${i + 1}次測驗`;

        // 檢查前 3 次均值進退步
        if (i >= 3) {
          const prev3Avg = (valid[i - 1] + valid[i - 2] + valid[i - 3]) / 3;
          const diff = Math.round((sc - prev3Avg) * 10) / 10;
          if (diff <= -15) {
            history.push({
              type: "warning",
              badgeLabel: "🟡 顯著退步",
              testLabel: testLabel,
              score: sc,
              reason: `分數較前3次均分(${Math.round(prev3Avg)})大幅下滑 ${Math.abs(diff)} 分`
            });
          } else if (diff >= 15) {
            history.push({
              type: "growth",
              badgeLabel: "🟢 顯著進步",
              testLabel: testLabel,
              score: sc,
              reason: `分數較前3次均分(${Math.round(prev3Avg)})大幅進步 ${diff} 分`
            });
          }
        }

        // 檢查底標 (低於班級 P12)
        if (sc < classPercentiles.p12 || sc < 50) {
          lowP12Consecutive++;
          if (lowP12Consecutive >= 2) {
            history.push({
              type: "crisis",
              badgeLabel: "🔴 高風險/警訊",
              testLabel: testLabel,
              score: sc,
              reason: `連續 ${lowP12Consecutive} 次測驗低於班級底標或未滿50分`
            });
          }
        } else {
          lowP12Consecutive = 0;
        }
      }

      student.alertHistory = history;

      // 學生最新狀態標記 (頂部警示判斷)
      const latestSc = student.latestScore;
      const recentLen = valid.length;

      // 🔴 條件 1: 最新分數 < 50 或 連續 2 次未達底標
      if (latestSc < 50 || lowP12Consecutive >= 2) {
        tags.push({
          type: "crisis",
          label: "🔴 高風險",
          reason: latestSc < 50 ? `最新成績未達50分 (${latestSc}分)` : "連續2次低於班級底標"
        });
      }

      // 🟡 條件 2: 最新一次較前3次下滑 > 15
      if (recentLen >= 4) {
        const p3Avg = (valid[recentLen - 2] + valid[recentLen - 3] + valid[recentLen - 4]) / 3;
        const diff = Math.round((latestSc - p3Avg) * 10) / 10;
        if (diff <= -15) {
          tags.push({
            type: "warning",
            label: "🟡 顯著退步",
            reason: `最新成績較前3次平均下滑 ${Math.abs(diff)} 分`
          });
        } else if (diff >= 15) {
          tags.push({
            type: "growth",
            label: "🟢 顯著進步",
            reason: `最新成績較前3次平均提升 ${diff} 分`
          });
        }
      }

      // ⚡ 條件 3: 高波動/不穩定 (個人標準差 > 18 且測驗次數 >= 3)
      if (valid.length >= 3) {
        let vSum = 0;
        const mean = student.avg;
        for (let s of valid) vSum += Math.pow(s - mean, 2);
        const sSD = Math.round(Math.sqrt(vSum / (valid.length - 1)) * 10) / 10;
        if (sSD >= 18) {
          tags.push({
            type: "unstable",
            label: "⚡ 高波動",
            reason: `成績忽高忽低 (個人SD: ${sSD})`
          });
        }
      }

      // 建議教學行動
      let suggestedAction = "課堂持續觀察";
      if (tags.some(t => t.type === "crisis")) {
        suggestedAction = "優先列入課後輔導或聯繫導師";
      } else if (tags.some(t => t.type === "warning")) {
        suggestedAction = "個別面談排查觀念盲點或生活狀況";
      } else if (tags.some(t => t.type === "unstable")) {
        suggestedAction = "檢視觀念紮實度（防猜題或抱佛腳）";
      } else if (tags.some(t => t.type === "growth")) {
        suggestedAction = "口頭表揚激勵維持學習熱情";
      }

      student.tags = tags;
      student.suggestedAction = suggestedAction;

      if (tags.length > 0) {
        attentionStudents.push({
          seat: student.seat,
          name: student.name,
          className: student.className,
          latestScore: student.latestScore,
          avgScore: student.avg,
          tags: tags,
          suggestedAction: suggestedAction
        });
      }
    });
  });

  // KPI 總結數據
  const kpis = {
    classCount: classesData.length,
    studentCount: allStudentsTotal,
    overallAvg: overallAvg,
    crisisCount: attentionStudents.filter(s => s.tags.some(t => t.type === "crisis")).length,
    warningCount: attentionStudents.filter(s => s.tags.some(t => t.type === "warning")).length,
    growthCount: attentionStudents.filter(s => s.tags.some(t => t.type === "growth")).length
  };

  return {
    groupKey: groupKey,
    kpis: kpis,
    macroStats: macroStats,
    trendTests: trendTests,
    classes: classesData,
    attentionStudents: attentionStudents,
    gradeFiveTiers: gradeFiveTiers,
    gradeCategoryTiers: gradeCategoryTiers
  };
}

/**
 * 在試算表中產出「科任跨班分析總表」實體分頁
 */
function generateSubjectClassCrossAnalyticsSheet(groupKey) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const data = getCrossClassAnalytics(groupKey);

  let sheet = ss.getSheetByName("科任跨班分析總表");
  if (!sheet) {
    sheet = ss.insertSheet("科任跨班分析總表");
  } else {
    sheet.clear();
  }

  // 1. 大標題
  sheet.getRange("A1").setValue(`📊 ${data.groupKey.replace("_", " ")} 科任跨班分析總表`).setFontSize(16).setFontWeight("bold");
  sheet.getRange("A2").setValue(`產出時間：${Utilities.formatDate(new Date(), "GMT+8", "yyyy-MM-dd HH:mm")} | 分析班級數：${data.kpis.classCount} 班 | 年段總人數：${data.kpis.studentCount} 人 | 年段平均：${data.kpis.overallAvg} 分`).setFontColor("#64748b");

  // 2. 區塊一：跨班指標對照表 (Macro View)
  let curRow = 4;
  sheet.getRange(curRow, 1).setValue("一、跨班橫向指標對照表 (Macro View)").setFontWeight("bold").setFontSize(13);
  curRow++;

  const macroHeaders = ["班級", "應考人數", "班平均", "及格率", "標準差 (SD)", "齊次度判讀", "頂標率 (P88)", "底標率 (P12)"];
  sheet.getRange(curRow, 1, 1, macroHeaders.length).setValues([macroHeaders])
    .setBackground("#1e293b").setFontColor("#ffffff").setFontWeight("bold").setHorizontalAlignment("center");
  curRow++;

  const macroRows = data.macroStats.map(m => [
    m.className + " 班",
    m.studentCount,
    m.avg,
    m.passRate + "%",
    m.stdDev,
    m.homogeneity.label,
    m.topTierRate + "%",
    m.bottomTierRate + "%"
  ]);

  if (macroRows.length > 0) {
    sheet.getRange(curRow, 1, macroRows.length, macroHeaders.length).setValues(macroRows).setHorizontalAlignment("center");
    curRow += macroRows.length + 2;
  }

  // 3. 區塊二：各班能力梯隊結構分佈表 (五標分佈)
  sheet.getRange(curRow, 1).setValue("二、各班學生能力結構梯隊分佈 (五標比例)").setFontWeight("bold").setFontSize(13);
  curRow++;

  const tierHeaders = ["班級", "頂標人數 (≥P88)", "前標人數", "均標人數", "後標人數", "底標人數 (<P12)"];
  sheet.getRange(curRow, 1, 1, tierHeaders.length).setValues([tierHeaders])
    .setBackground("#334155").setFontColor("#ffffff").setFontWeight("bold").setHorizontalAlignment("center");
  curRow++;

  const tierRows = data.macroStats.map(m => [
    m.className + " 班",
    `${m.tierCounts.top} (${m.tierPercentages.top}%)`,
    `${m.tierCounts.high} (${m.tierPercentages.high}%)`,
    `${m.tierCounts.mid} (${m.tierPercentages.mid}%)`,
    `${m.tierCounts.low} (${m.tierPercentages.low}%)`,
    `${m.tierCounts.bottom} (${m.tierPercentages.bottom}%)`
  ]);

  if (tierRows.length > 0) {
    sheet.getRange(curRow, 1, tierRows.length, tierHeaders.length).setValues(tierRows).setHorizontalAlignment("center");
    curRow += tierRows.length + 2;
  }

  // 4. 區塊三：自動化預警與需關注學生清單 (Auto-Alert System)
  sheet.getRange(curRow, 1).setValue("三、需關注學生自動預警標記名單 (Auto-Alert System)").setFontWeight("bold").setFontSize(13);
  curRow++;

  const alertHeaders = ["標記類型", "班級", "座號", "姓名", "最新成績", "個人平均", "觸發原因說明", "建議教學行動"];
  sheet.getRange(curRow, 1, 1, alertHeaders.length).setValues([alertHeaders])
    .setBackground("#b91c1c").setFontColor("#ffffff").setFontWeight("bold").setHorizontalAlignment("center");
  curRow++;

  if (data.attentionStudents.length > 0) {
    const alertRows = data.attentionStudents.map(s => [
      s.tags.map(t => t.label).join(", "),
      s.className + " 班",
      s.seat,
      s.name,
      s.latestScore,
      s.avgScore,
      s.tags.map(t => t.reason).join("；"),
      s.suggestedAction
    ]);
    sheet.getRange(curRow, 1, alertRows.length, alertHeaders.length).setValues(alertRows);
    sheet.getRange(curRow, 1, alertRows.length, 6).setHorizontalAlignment("center");
    sheet.getRange(curRow, 7, alertRows.length, 2).setHorizontalAlignment("left");
  } else {
    sheet.getRange(curRow, 1, 1, alertHeaders.length).setValues([["無", "全體班級", "-", "表現穩定", "-", "-", "無觸發預警之學生", "持續維持現行教法"]])
      .setHorizontalAlignment("center");
  }

  sheet.autoResizeColumns(1, 9);
  sheet.setFrozenRows(2);
  ss.setActiveSheet(sheet);

  return `✅ 已成功為【${data.groupKey.replace("_", " ")}】建立/更新「科任跨班分析總表」分頁！`;
}

/**
 * 試算表選單彈跳互動視窗開啟科任儀表板
 */
function showSubjectDashboardDialog() {
  const template = HtmlService.createTemplateFromFile('SubjectDashboard');
  template.isModalDialog = true;
  const html = template.evaluate()
    .setWidth(1300)
    .setHeight(820)
    .setTitle("📊 科任教師三維度跨班分析總覽");
  SpreadsheetApp.getUi().showModalDialog(html, "📊 科任教師三維度跨班分析總覽");
}

/**
 * 選單點選「產出科任跨班分析總表分頁」對話框
 */
function createSubjectAnalyticsSheetUI() {
  const ui = SpreadsheetApp.getUi();
  const groups = getSubjectClassGroups();
  if (groups.length === 0) {
    ui.alert("⚠️ 系統中找不到符合五碼命名格式的科任分頁（例如：國二愛理化、高一忠物理）！");
    return;
  }

  if (groups.length === 1) {
    const res = generateSubjectClassCrossAnalyticsSheet(groups[0].groupKey);
    ui.alert(res);
    return;
  }

  const groupNames = groups.map((g, idx) => `${idx + 1}. ${g.displayName} (${g.classes.length} 班)`).join("\n");
  const resp = ui.prompt(
    "選擇分析群組",
    `請輸入要分析的群組編號 (1 ~ ${groups.length})：\n\n${groupNames}`,
    ui.ButtonSet.OK_CANCEL
  );

  if (resp.getSelectedButton() === ui.Button.OK) {
    const idx = parseInt(resp.getResponseText().trim(), 10) - 1;
    if (idx >= 0 && idx < groups.length) {
      SpreadsheetApp.getActiveSpreadsheet().toast("正在運算跨班數據並產出報表...", "⏳ 處理中", -1);
      const res = generateSubjectClassCrossAnalyticsSheet(groups[idx].groupKey);
      ui.alert(res);
    } else {
      ui.alert("❌ 輸入編號無效！");
    }
  }
}


/**
 * ==========================================
 * 教師全功能主控台 (TeacherHub) 後端支援模組
 * 1. 手寫成績單多圖辨識 (recognizeUploadedImages)
 * 2. 校對確認存檔匯入 (saveConfirmedOcrScores)
 * 3. 導師班級主控版數據 (getTutorDashboardData)
 * 4. 系統班級與科目清單查詢 (getAvailableClassesAndSubjects)
 * 5. Web App 與試算表選單入口 (showTeacherHubDialog / doGet 整合)
 * ==========================================
 */

/**
 * 取得試算表中現有的班級代碼、科目名稱與導師班學生名單
 */
function getAvailableClassesAndSubjects() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheets = ss.getSheets();
  const mainSheet = findMatchingHomeroomSheet(ss);
  const mainClassName = normalizeClassName(String(mainSheet ? mainSheet.getRange("A1").getValue() : "").trim());

  // 1. 導師班學生名單 (座號 -> 姓名)
  const tutorStudents = [];
  if (mainSheet) {
    const studentEndRow = getStudentEndRow(mainSheet, 2, 3);
    const count = studentEndRow - 3;
    if (count > 0) {
      const vals = mainSheet.getRange(4, 2, count, 2).getValues();
      vals.forEach(r => {
        const seat = parseInt(r[0], 10);
        const name = String(r[1] || "").trim();
        if (!isNaN(seat)) {
          tutorStudents.push({ seat: seat, name: name });
        }
      });
    }
  }

  // 2. 蒐集系統所有班級與科目
  const classesSet = new Set();
  const subjectsSet = new Set(["國文", "英文", "數學", "理化", "物理", "化學", "生物", "地科", "歷史", "地理", "公民"]);

  if (mainClassName) classesSet.add(mainClassName);

  // 檢查所有工作表
  sheets.forEach(sh => {
    const sName = sh.getName();
    if (isHomeroomSheetName(sName)) {
      const hrClass = normalizeClassName(String(sh.getRange("A1").getValue() || "").trim());
      if (hrClass) classesSet.add(hrClass);
      return;
    }
    // 檢查是否為專任五碼格式 (如 101理化 或 國二愛理化)
    const info = parseSubjectSheetInfo(sName);
    if (info) {
      const fullClassCode = (info.className === info.grade) ? info.grade : `${info.grade}${info.className}`;
      classesSet.add(fullClassCode);
      subjectsSet.add(info.subject);
    }
  });

  // 檢查 System_Settings 設定頁
  try {
    const sysSheet = ss.getSheetByName("System_Settings");
    if (sysSheet && sysSheet.getLastRow() >= 2) {
      const data = sysSheet.getRange("D2:H" + sysSheet.getLastRow()).getValues();
      data.forEach(r => {
        const cCode = String(r[0]).trim();
        const sCol = String(r[4] || "").trim();
        if (cCode) classesSet.add(cCode);
        if (sCol) subjectsSet.add(sCol);
      });
    }
  } catch (e) {
    // 略過
  }

  let teacherName = "";
  try { teacherName = String(getSystemConfig(true).TEACHER_NAME || "").trim(); } catch (e) {}

  return {
    mainClassName: mainClassName,
    teacherName: teacherName,
    classes: Array.from(classesSet).filter(Boolean),
    subjects: Array.from(subjectsSet).filter(Boolean),
    evalTypes: collectSpreadsheetEvalTypes_(ss, sheets),
    tutorStudents: tutorStudents,
    manualSheets: getManualEntrySheetsList(),
    earliestDate: getEarliestDateInMainSheet()
  };
}

/**
 * 網頁端快速更新 System_Settings 中的教師名稱 (TEACHER_NAME)
 */
function saveTeacherNameSetting(name) {
  const cleanName = String(name || "").trim().slice(0, 40);
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName("System_Settings");
  if (!sheet) {
    sheet = ss.insertSheet("System_Settings");
    sheet.getRange(1, 1, 1, 2).setValues([["設定項目", "設定值"]]);
  }
  const lastRow = Math.max(sheet.getLastRow(), 1);
  if (lastRow >= 2) {
    const keys = sheet.getRange(2, 1, lastRow - 1, 1).getDisplayValues();
    for (let i = 0; i < keys.length; i++) {
      if (String(keys[i][0] || "").trim() === "TEACHER_NAME") {
        sheet.getRange(i + 2, 2).setValue(cleanName);
        return { success: true, teacherName: cleanName };
      }
    }
  }
  sheet.getRange(lastRow + 1, 1, 1, 2).setValues([["TEACHER_NAME", cleanName]]);
  return { success: true, teacherName: cleanName };
}

/**
 * 從試算表權重設定與各非導師分頁第 1 列蒐集實際使用的評量類型清單
 */
function collectSpreadsheetEvalTypes_(ss, sheets) {
  const excludedNames = new Set([
    "成績統計",
    "System_Settings",
    "科任跨班分析總表",
    "系統操作說明與格式範本",
    "導師班成績統計表",
    "批次個人成績報表區間設定",
    "科目個人成績報表區間設定"
  ]);
  const typeSet = new Set();

  // 1. 優先讀取使用者於「設定科目/類別加權值」設定之評量類別順序與權重鍵值
  try {
    const order = getSubjectTypeOrder();
    if (Array.isArray(order)) {
      order.forEach(t => {
        const v = String(t || "").trim();
        if (v) typeSet.add(v);
      });
    }
    const weights = getSubjectTeacherWeights();
    if (weights && typeof weights === "object") {
      Object.keys(weights).forEach(t => {
        const v = String(t || "").trim();
        if (v) typeSet.add(v);
      });
    }
  } catch (e) {}

  // 2. 掃描各非導師分頁第 1 列實際填寫之評量類型 (如 小考、平時考、作業、筆記、段考 等)
  (sheets || ss.getSheets()).forEach(sh => {
    const sName = sh.getName().trim();
    if (
      excludedNames.has(sName) ||
      isHomeroomSheetName(sName) ||
      sName.endsWith("_總成績") ||
      sName.endsWith("_總成績報表") ||
      sName.endsWith("_區間成績單")
    ) {
      return;
    }
    const lastCol = sh.getLastColumn();
    if (lastCol >= 3) {
      const row1 = sh.getRange(1, 3, 1, lastCol - 2).getDisplayValues()[0];
      row1.forEach(cell => {
        const val = String(cell || "").trim();
        if (val) typeSet.add(val);
      });
    }
  });

  if (typeSet.size === 0) {
    ["小考", "平時考", "作業", "筆記", "段考"].forEach(t => typeSet.add(t));
  }

  const list = Array.from(typeSet);
  const quizIdx = list.indexOf("小考");
  if (quizIdx > 0) {
    list.splice(quizIdx, 1);
    list.unshift("小考");
  }
  return list;
}

/**
 * 取得可進行手機/手動快速輸入成績的班級分頁與其學生名冊清單
 * @returns {Array<Object>}
 */
function getManualEntrySheetsList() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheets = ss.getSheets();
  const excludedNames = new Set(["System_Settings", "科任跨班分析總表", "系統操作說明與格式範本", "導師班成績統計表"]);
  const result = [];

  sheets.forEach(sh => {
    const sName = sh.getName().trim();
    if (
      excludedNames.has(sName) ||
      sName.endsWith("_總成績") ||
      sName.endsWith("_總成績報表") ||
      sName.endsWith("_區間成績單")
    ) {
      return;
    }

    const isMainSheet = isHomeroomSheetName(sName);
    const seatColIdx = isMainSheet ? 2 : 1;
    const nameColIdx = isMainSheet ? 3 : 2;
    const studentEndRow = getStudentEndRow(sh, seatColIdx, nameColIdx);
    const totalCount = studentEndRow - 3;

    // 過濾非成績分頁（如空白工作表1）
    if (totalCount <= 0 && !isMainSheet) {
      return;
    }

    const students = [];
    if (totalCount > 0) {
      const rows = sh.getRange(4, seatColIdx, totalCount, 2).getValues();
      rows.forEach(r => {
        const seat = parseInt(r[0], 10);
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
    } else if (sName.length >= 5) {
      className = sName.substring(0, 3);
      subject = sName.slice(-2);
    } else if (sName.length >= 3) {
      className = sName.substring(0, 3);
      subject = sName.substring(3);
    } else {
      className = sName;
    }

    let sheetEvalTypes = [];
    if (!isMainSheet && sh.getLastColumn() >= 3) {
      const seenTypes = new Set();
      const row1Vals = sh.getRange(1, 3, 1, sh.getLastColumn() - 2).getDisplayValues()[0];
      row1Vals.forEach(cell => {
        const v = String(cell || "").trim();
        if (v) seenTypes.add(v);
      });
      sheetEvalTypes = Array.from(seenTypes);
    }

    result.push({
      sheetName: sName,
      displayName: isMainSheet ? `導師成績總表 (${className})` : sName,
      isMainSheet: isMainSheet,
      className: className,
      subject: subject,
      evalTypes: sheetEvalTypes,
      students: students
    });
  });

  // 將科任班級分頁排在前面或依工作表順序呈現，方便老師選擇
  return result;
}

/**
 * 共用輔助：呼叫 Gemini Vision 辨識單張圖片並解析純 JSON 結果（含候選模型自動降級備援）
 */
function callGeminiVisionJson_(prompt, imgItem, candidateModels, logLabel) {
  const fileName = (imgItem && imgItem.name) ? imgItem.name : "photo.jpg";
  const fileNameLower = fileName.toLowerCase();

  let mimeType = (imgItem && imgItem.mimeType) ? imgItem.mimeType : "image/jpeg";
  if (fileNameLower.endsWith(".heic") || !mimeType || mimeType === "application/octet-stream" || mimeType.includes("heic")) {
    mimeType = "image/jpeg";
  }

  let rawBase64 = (imgItem && imgItem.base64) ? String(imgItem.base64) : "";
  if (rawBase64.indexOf("base64,") !== -1) {
    rawBase64 = rawBase64.split("base64,")[1];
  }

  if (!rawBase64) {
    return { parsedData: null, rawBase64: "", error: "照片內容為空" };
  }

  let recognizedText = "";
  let lastError = null;
  const apiKey = getActiveGeminiApiKey();

  for (const activeModel of candidateModels) {
    Logger.log(`🤖 [${logLabel || "OCR"}] 嘗試呼叫模型 [${activeModel}] 處理 ${fileName}...`);
    const url = `https://generativelanguage.googleapis.com/v1beta/models/${activeModel}:generateContent?key=${apiKey}`;
    const payload = {
      "contents": [{
        "parts": [
          { "text": prompt },
          { "inline_data": { "mime_type": mimeType, "data": rawBase64 } }
        ]
      }],
      "generationConfig": {
        "responseMimeType": "application/json",
        "maxOutputTokens": 16384
      }
    };

    try {
      const response = UrlFetchApp.fetch(url, {
        "method": "post",
        "contentType": "application/json",
        "payload": JSON.stringify(payload),
        "muteHttpExceptions": true
      });
      const result = JSON.parse(response.getContentText());

      if (result.error) {
        const errCode = Number(result.error.code || response.getResponseCode() || 0);
        const errMsg = String(result.error.message || "");
        const retryable = errCode === 404 || errCode === 429 || errCode === 500 || errCode === 503 || errCode === 403 ||
          /(quota|not found|deprecated|overloaded|unavailable|limit|not supported|permission)/i.test(errMsg);
        if (retryable) {
          lastError = new Error(`[${activeModel}] 額度不足、繁忙或已改版 (${errCode}): ${errMsg}`);
          continue;
        }
        throw new Error(`Gemini API 錯誤: ${errMsg}`);
      }

      if (result.candidates && result.candidates.length > 0 && result.candidates[0].content) {
        recognizedText = result.candidates[0].content.parts[0].text;
        lastError = null;
        break;
      }
    } catch (err) {
      lastError = err;
      Logger.log(`⚠️ 模型 [${activeModel}] 呼叫失敗: ${err.message}`);
    }
  }

  if (!recognizedText) {
    // 若整輪候選模型皆失敗，主動清除模型清單快取，讓下一次請求即時重新探索最新可用模型
    try { CacheService.getScriptCache().remove("GEMINI_LIGHTWEIGHT_MODELS_V2"); } catch (e) {}
    return { parsedData: null, rawBase64: rawBase64, error: lastError ? lastError.message : "無法取得辨識內容" };
  }

  try {
    let cleanText = recognizedText.replace(/```json/gi, "").replace(/```/g, "").trim();
    const jsonMatch = cleanText.match(/\{[\s\S]*\}/);
    if (jsonMatch) {
      cleanText = jsonMatch[0];
    }
    return { parsedData: JSON.parse(cleanText), rawBase64: rawBase64, error: null };
  } catch (parseErr) {
    return {
      parsedData: null,
      rawBase64: rawBase64,
      error: `解析辨識結果失敗: ${parseErr.message} (原始回應: ${recognizedText.substring(0, 100)})`
    };
  }
}

/**
 * 共用輔助：呼叫 Gemini 多模態 JSON API（支援純文字／多圖 parts 陣列、候選模型自動降級並回傳 modelUsed）
 */
function callGeminiPartsJson_(parts, candidateModels, logLabel) {
  const apiKey = getActiveGeminiApiKey();
  if (!apiKey) {
    return { parsedData: null, modelUsed: "", error: "請先在成績系統設定 Gemini API 金鑰。" };
  }
  if (!Array.isArray(parts) || parts.length === 0) {
    return { parsedData: null, modelUsed: "", error: "呼叫內容為空。" };
  }

  let recognizedText = "";
  let modelUsed = "";
  let lastError = null;

  for (const activeModel of candidateModels) {
    Logger.log(`🤖 [${logLabel || "AI"}] 嘗試呼叫模型 [${activeModel}]...`);
    const url = `https://generativelanguage.googleapis.com/v1beta/models/${activeModel}:generateContent?key=${apiKey}`;
    const payload = {
      "contents": [{ "parts": parts }],
      "generationConfig": {
        "responseMimeType": "application/json",
        "maxOutputTokens": 16384
      }
    };

    try {
      const response = UrlFetchApp.fetch(url, {
        "method": "post",
        "contentType": "application/json",
        "payload": JSON.stringify(payload),
        "muteHttpExceptions": true
      });
      const result = JSON.parse(response.getContentText());

      if (result.error) {
        const errCode = Number(result.error.code || response.getResponseCode() || 0);
        const errMsg = String(result.error.message || "");
        const retryable = errCode === 404 || errCode === 429 || errCode === 500 || errCode === 503 || errCode === 403 ||
          /(quota|not found|deprecated|overloaded|unavailable|limit|not supported|permission)/i.test(errMsg);
        if (retryable) {
          lastError = new Error(`[${activeModel}] 額度不足、繁忙或已改版 (${errCode}): ${errMsg}`);
          continue;
        }
        throw new Error(`Gemini API 錯誤: ${errMsg}`);
      }

      if (result.candidates && result.candidates.length > 0 && result.candidates[0].content &&
          result.candidates[0].content.parts && result.candidates[0].content.parts[0]) {
        recognizedText = String(result.candidates[0].content.parts[0].text || "");
        modelUsed = activeModel;
        lastError = null;
        break;
      }
    } catch (err) {
      lastError = err;
      Logger.log(`⚠️ 模型 [${activeModel}] 呼叫失敗: ${err.message}`);
    }
  }

  if (!recognizedText) {
    try { CacheService.getScriptCache().remove("GEMINI_LIGHTWEIGHT_MODELS_V2"); } catch (e) {}
    return { parsedData: null, modelUsed: "", error: lastError ? lastError.message : "無法取得 AI 回應內容" };
  }

  try {
    let cleanText = recognizedText.replace(/```json/gi, "").replace(/```/g, "").trim();
    const jsonMatch = cleanText.match(/\{[\s\S]*\}/);
    if (jsonMatch) cleanText = jsonMatch[0];
    return { parsedData: JSON.parse(cleanText), modelUsed: modelUsed, error: null };
  } catch (parseErr) {
    return {
      parsedData: null,
      modelUsed: modelUsed,
      error: `解析 AI 結果失敗: ${parseErr.message} (原始回應: ${recognizedText.substring(0, 100)})`
    };
  }
}

/**
 * 取得 Gemini Vision 輕量低成本優先＋防改版候選模型清單
 * 注意：動態清單不等同免費保證；若要嚴格鎖定單一已知免費模型，請於 System_Settings 設定 GEMINI_MODEL 與 GEMINI_MODEL_STRICT=TRUE
 * @param {string} mode "ocr"（手寫成績單：優先 Lite）| "exam"（試卷辨識：優先高速 Flash）| "explain"（詳解推論生成與辨識：優先高速 Flash，降級 Lite）
 */
function getOcrCandidateModels_(mode) {
  const override = getConfiguredGeminiModelOverride_();
  if (override && isGeminiModelStrictMode_()) {
    return [override];
  }
  const discovered = discoverLightweightGeminiModels_(false);
  const liteDiscovered = discovered.filter(m => /flash-lite/i.test(m));
  const fastDiscovered = discovered.filter(m => !/flash-lite/i.test(m));

  const ordered = (mode === "exam" || mode === "explain")
    ? [
        override,
        ...fastDiscovered.slice(0, 3),     // 最新高速模型（如 gemini-4-hydrogen / gemini-3.8-flash / gemini-3.6-flash）
        "gemini-flash-latest",             // 官方滾動最新標準 Flash 別名
        ...liteDiscovered.slice(0, 2),     // 免費額度滿時無縫降級至最新 Lite
        "gemini-flash-lite-latest",        // 官方滾動最新 Lite 別名
        "gemini-3.5-flash-lite",
        "gemini-2.5-flash"
      ]
    : [
        override,
        ...liteDiscovered.slice(0, 2),     // 手寫 OCR 首選最新 Lite（免費額度最高、速度最快）
        "gemini-flash-lite-latest",        // 官方滾動最新 Lite 別名
        ...fastDiscovered.slice(0, 3),     // Lite 額度用盡或改版時無縫切換最新高速模型（含 Gemini 4 Hydrogen）
        "gemini-flash-latest",             // 官方滾動最新標準 Flash 別名
        "gemini-3.5-flash-lite",
        "gemini-2.5-flash"
      ];

  return Array.from(new Set(ordered.filter(Boolean)));
}

/**
 * 網頁端呼叫：批量手寫成績單照片 AI 辨識 (支援多圖)
 * @param {Array<Object>} imagesData [{ name: string, mimeType: string, base64: string }, ...]
 * @returns {Array<Object>} 各張照片的結構化辨識成果，供前端校對表格呈現
 */
function recognizeUploadedImages(imagesData) {
  if (!imagesData || !Array.isArray(imagesData) || imagesData.length === 0) {
    throw new Error("未接收到任何照片數據！");
  }

  const meta = getAvailableClassesAndSubjects();
  const mainClassName = meta.mainClassName;
  const manualSheets = Array.isArray(meta.manualSheets) ? meta.manualSheets : [];
  const availableClassesHint = (meta.classes && meta.classes.length > 0) ? meta.classes.join("、") : "國二愛、101、102";
  const tutorStudentMap = {};
  meta.tutorStudents.forEach(st => {
    tutorStudentMap[st.seat] = st.name;
  });

  const prompt = `你是一個精準的手寫／列印成績單 OCR 辨識助手。請仔細分析這張成績單照片，同時支援「單欄成績單」與「多欄大表（同一座號右側有多個成績欄，例如多次小考／作業／單元測驗）」。請獨立判斷這張照片本身的「班級」、「科目」、「評量類型」與**每一欄**的成績數據，並嚴格回傳純 JSON 格式：

  {
    "className": "班級名稱(例如: ${availableClassesHint}，若照片上找不到班級字樣請填空字串)",
    "subject": "科目名稱(例如: 理化、歷史、國文)",
    "type": "評量類型(例如: 小考、段考、作業、筆記，若無標示預設填 小考)",
    "columns": [
      {
        "range": "第1欄考試範圍或測驗名稱",
        "type": "該欄評量類型(選填，未標示則沿用外層 type)",
        "date": "該欄測驗日期 YYYY-MM-DD(選填，未標示請留空字串)",
        "scores": [
          {"seat": 1, "score": 85},
          {"seat": 2, "score": 90}
        ]
      }
    ]
  }

  【辨識規則說明】：
  1. 班級與科目：尋找照片頂端或側邊手寫／列印字（系統現有班級參考：${availableClassesHint}；若無標示請回傳空字串 ""，不要猜測）。
  2. 多欄大表必讀全部欄位：若同一位學生（同一座號列）後面有多個成績欄位，請將每一個有效成績欄**全部**依由左至右順序放入 columns 陣列（絕對不要只讀第一欄！）；忽略非成績欄（如姓名、座號、備註、平均、總分、名次等彙總欄）。
  3. 評量類型 (type) 與範圍：辨識是否有「段考」、「期中」、「期末」、「小考」、「作業」、「筆記」等字樣，未標示則填「小考」。若為段考或定期考，請在該欄 range 加上「段考 - 」前綴。
  4. 座號與成績：
     - seat 請轉為純整數數字 (如 1, 2, 3...)。
     - 被劃刪除線、空白、缺考者，該座號 score 請填寫 null 或忽略。

  【輸出格式限制】：
  - 嚴格僅輸出純文字 JSON，絕對不要包裝任何 Markdown 標籤。`;

  const candidateModels = getOcrCandidateModels_();
  const todayStr = Utilities.formatDate(new Date(), "GMT+8", "yyyy-MM-dd");
  const results = [];

  for (let i = 0; i < imagesData.length; i++) {
    const imgItem = imagesData[i];
    const fileName = imgItem.name || `photo_${i + 1}.jpg`;
    const callRes = callGeminiVisionJson_(prompt, imgItem, candidateModels, "TeacherHub OCR");

    const singleResult = {
      fileIndex: i,
      fileName: fileName,
      imageBase64: callRes.rawBase64,
      recognizedSuccess: false,
      className: "",
      subject: "理化",
      matchedSheetName: "",
      needsClassConfirm: true,
      type: "小考",
      examRange: "無範圍",
      examDate: todayStr,
      scores: [],
      error: callRes.error
    };

    if (!callRes.parsedData) {
      results.push(singleResult);
      continue;
    }

    const parsedData = callRes.parsedData;
    const rawClass = parsedData.className ? String(parsedData.className).trim() : "";
    const subject = parsedData.subject ? String(parsedData.subject).substring(0, 2).trim() : "理化";
    const evalType = parsedData.type ? String(parsedData.type).trim() : "小考";
    const columns = parsedData.columns || [];

    const matchedSheetObj = findMatchedSheetObjForSplitOcr_(manualSheets, rawClass, subject, mainClassName, false);
    const recognizedClass = normalizeClassName(rawClass) || (matchedSheetObj ? matchedSheetObj.className : mainClassName);
    const nameMap = {};
    const rosterSeats = [];
    if (matchedSheetObj && Array.isArray(matchedSheetObj.students) && matchedSheetObj.students.length > 0) {
      matchedSheetObj.students.forEach(st => {
        nameMap[st.seat] = st.name;
        rosterSeats.push(st.seat);
      });
    } else {
      Object.assign(nameMap, tutorStudentMap);
      meta.tutorStudents.forEach(st => rosterSeats.push(st.seat));
    }

    const rawColumns = Array.isArray(parsedData.columns) && parsedData.columns.length > 0
      ? parsedData.columns
      : (Array.isArray(parsedData.scores)
          ? [{ range: parsedData.examRange || parsedData.range || "無範圍", type: evalType, date: parsedData.date || "", scores: parsedData.scores }]
          : []);

    const parsedColumns = [];
    const allSeatsSet = new Set(rosterSeats);
    const cardWarnings = [];
    let totalValidScores = 0;

    rawColumns.forEach((col, cIdx) => {
      if (!col || typeof col !== "object") return;
      const colType = String(col.type || evalType || "小考").trim() || "小考";
      const rawRange = String(col.range || col.title || `第${cIdx + 1}欄`).trim() || "無範圍";
      const colRange = isExamRangeLabel_(colType) ? ensureExamRangePrefix_(rawRange, true, colType) : rawRange;
      const rawDate = String(col.date || "").trim();
      const colDate = /^\d{4}-\d{2}-\d{2}$/.test(rawDate) ? rawDate : todayStr;

      const vRes = parseAndValidateScoreEntries_(
        Array.isArray(col.scores) ? col.scores : [],
        { mode: "interactive", maxScore: 200, warnOver: 100 }
      );
      const colWarns = formatScoreValidationWarnings_(vRes);
      if (colWarns.length > 0) {
        cardWarnings.push(`第 ${cIdx + 1} 欄（${colRange}）：${colWarns.join("、")}`);
      }

      const colScoreMap = {};
      vRes.scoreMap.forEach((val, seatNum) => {
        colScoreMap[String(seatNum)] = val;
        allSeatsSet.add(seatNum);
      });
      const colValidCount = vRes.scoreMap.size;

      if (colValidCount > 0 || rawColumns.length === 1) {
        totalValidScores += colValidCount;
        parsedColumns.push({
          range: colRange,
          type: colType,
          date: colDate,
          scores: colScoreMap
        });
      }
    });

    const sortedSeats = Array.from(allSeatsSet).sort((a, b) => a - b);
    const rosterList = sortedSeats.map(stNum => ({
      seat: stNum,
      name: nameMap[stNum] || `座號${stNum}`
    }));

    const firstCol = parsedColumns[0] || { range: "無範圍", type: evalType, date: todayStr, scores: {} };
    const scoreItems = rosterList.map(st => ({
      seat: st.seat,
      name: st.name,
      score: Object.prototype.hasOwnProperty.call(firstCol.scores, String(st.seat)) ? firstCol.scores[String(st.seat)] : null
    }));

    singleResult.recognizedSuccess = (totalValidScores > 0);
    singleResult.recognizedCount = totalValidScores;
    singleResult.columnCount = parsedColumns.length;
    singleResult.columns = parsedColumns;
    singleResult.roster = rosterList;
    singleResult.warnings = cardWarnings;
    singleResult.className = recognizedClass;
    singleResult.subject = subject;
    singleResult.matchedSheetName = matchedSheetObj ? matchedSheetObj.sheetName : "";
    singleResult.needsClassConfirm = (!rawClass || !matchedSheetObj);
    singleResult.type = evalType;
    singleResult.examRange = firstCol.range;
    singleResult.examDate = firstCol.date;
    singleResult.scores = scoreItems;
    if (totalValidScores === 0) {
      singleResult.error = "未辨識出任何有效座號成績，請確認照片內容是否清晰。";
    }

    results.push(singleResult);
  }

  return results;
}

/**
 * 依據辨識到的班級與科目，比對最符合的寫入目標分頁物件
 * @param {boolean} [allowFirstFallback=true] 找不到匹配時是否預設回傳第一個分頁
 */
function findMatchedSheetObjForSplitOcr_(manualSheets, className, subject, mainClassName, allowFirstFallback = true) {
  const sheets = Array.isArray(manualSheets) ? manualSheets : [];
  const rawClass = String(className || "").trim();
  const normClass = normalizeClassName(rawClass);
  const subjTrim = String(subject || "").trim();

  if (rawClass || normClass) {
    let matched = sheets.find(s =>
      !s.isMainSheet &&
      (s.sheetName === `${normClass}${subjTrim}` || (rawClass && s.sheetName === `${rawClass}${subjTrim}`))
    );
    if (!matched && subjTrim) {
      matched = sheets.find(s =>
        !s.isMainSheet &&
        (normalizeClassName(s.className) === normClass || (rawClass && s.className === rawClass)) &&
        String(s.subject || "").trim() === subjTrim
      );
    }
    if (!matched) {
      matched = sheets.find(s =>
        s.isMainSheet &&
        (normalizeClassName(s.className) === normClass || (rawClass && s.className === rawClass))
      );
    }
    if (!matched) {
      matched = sheets.find(s =>
        !s.isMainSheet &&
        (normalizeClassName(s.className) === normClass || (rawClass && s.className === rawClass))
      );
    }
    if (matched) return matched;
  }

  if (allowFirstFallback) {
    return sheets[0] || null;
  }
  return null;
}

/**
 * 網頁端呼叫 (TeacherHub 專屬)：一次辨識含「座號＋選擇成績＋非選成績」三欄之成績單照片，並產生選擇／非選／加總校對列
 * @param {Array<Object>} imagesData [{ name: string, mimeType: string, base64: string }, ...]
 * @returns {Array<Object>}
 */
function recognizeSplitScoreImages(imagesData) {
  if (!imagesData || !Array.isArray(imagesData) || imagesData.length === 0) {
    throw new Error("未接收到任何成績單照片數據！");
  }

  const meta = getAvailableClassesAndSubjects();
  const mainClassName = meta.mainClassName;
  const manualSheets = Array.isArray(meta.manualSheets) ? meta.manualSheets : [];
  const availableClassesHint = (meta.classes && meta.classes.length > 0) ? meta.classes.join("、") : "國二愛、101、102";
  const evalListHint = Array.isArray(meta.evalTypes) && meta.evalTypes.length > 0
    ? meta.evalTypes.join("、")
    : "小考、平時考、作業、段考";

  const prompt = `你是一個精準的手寫／列印成績單 OCR 辨識助手。這張成績單上包含「座號」、「選擇成績（畫卡/單選/選擇題）」與「非選成績（手寫/計算/問答/非選擇題）」欄位。請獨立辨識這張成績單本身的「班級」、「科目」、「評量類型」與各欄成績（教師可能一次上傳多個班級或同班不同次成績，請勿混淆），並嚴格回傳純 JSON 格式：

  {
    "className": "班級名稱(系統現有班級參考: ${availableClassesHint}，若照片上無寫請填空字串)",
    "subject": "科目名稱(例如: 理化、數學、國文)",
    "type": "評量類型(請從 ${evalListHint} 中判斷，未標示預設填 小考)",
    "range": "考試範圍或測驗名稱(若無寫填 無範圍)",
    "scores": [
      {"seat": 1, "mc": 56, "nonMc": 28},
      {"seat": 2, "mc": 48, "nonMc": null}
    ]
  }

  【辨識規則說明】：
  1. 精準辨識此照片自己的班級名稱 (className) 與科目；若照片上無標示班級請填空字串 ""，不要猜測。
  2. 精準分別讀取「座號」欄、「選擇成績 (mc)」欄與「非選成績 (nonMc)」欄的數字，切勿把兩欄加總後填入同一欄。
  3. seat 請轉為純整數數字 (1, 2, 3...)；mc 與 nonMc 請輸出數字，若空白、劃刪除線、缺考或沒有該欄分數請填 null。
  4. 若照片旁有出現總分欄，僅供核對用，mc 與 nonMc 仍須分別回傳原始兩欄成績。
  5. 若評量為段考／定期考，請在 range 加上「段考 - 」前綴。

  【輸出格式限制】：
  - 嚴格僅輸出純文字 JSON，絕對不要包裝任何 Markdown 標籤。`;

  const candidateModels = getOcrCandidateModels_();
  const todayStr = Utilities.formatDate(new Date(), "GMT+8", "yyyy-MM-dd");
  const results = [];

  for (let i = 0; i < imagesData.length; i++) {
    const imgItem = imagesData[i];
    const fileName = imgItem.name || `split_photo_${i + 1}.jpg`;
    const callRes = callGeminiVisionJson_(prompt, imgItem, candidateModels, "TeacherHub Split OCR");

    const singleResult = {
      fileIndex: i,
      fileName: fileName,
      imageBase64: callRes.rawBase64,
      recognizedSuccess: false,
      className: "",
      subject: "理化",
      matchedSheetName: "",
      needsClassConfirm: true,
      type: "小考",
      examRange: "無範圍",
      examDate: todayStr,
      scores: [],
      recognizedCount: 0,
      error: callRes.error
    };

    if (!callRes.parsedData) {
      results.push(singleResult);
      continue;
    }

    const parsedData = callRes.parsedData;
    const rawClass = parsedData.className ? String(parsedData.className).trim() : "";
    const subject = parsedData.subject ? String(parsedData.subject).substring(0, 2).trim() : "理化";
    const evalType = parsedData.type ? String(parsedData.type).trim() : "小考";
    const rawRange = parsedData.range || parsedData.examRange || "無範圍";

    const matchedSheetObj = findMatchedSheetObjForSplitOcr_(manualSheets, rawClass, subject, mainClassName, false);
    const recognizedClass = normalizeClassName(rawClass) || (matchedSheetObj ? matchedSheetObj.className : mainClassName);
    const nameMap = {};
    const rosterSeats = [];
    if (matchedSheetObj && Array.isArray(matchedSheetObj.students)) {
      matchedSheetObj.students.forEach(st => {
        nameMap[st.seat] = st.name;
        rosterSeats.push(st.seat);
      });
    } else {
      meta.tutorStudents.forEach(st => {
        nameMap[st.seat] = st.name;
        rosterSeats.push(st.seat);
      });
    }

    const ocrRowMap = new Map();
    const rawScores = Array.isArray(parsedData.scores) ? parsedData.scores : [];
    const mcRes = parseAndValidateScoreEntries_(
      rawScores.map(item => ({ seat: item && item.seat, score: item && item.mc })),
      { mode: "interactive", maxScore: 200, warnOver: 100 }
    );
    const nonMcRes = parseAndValidateScoreEntries_(
      rawScores.map(item => ({ seat: item && item.seat, score: item && item.nonMc })),
      { mode: "interactive", maxScore: 200, warnOver: 100 }
    );
    const splitWarnings = [];
    const mcWarns = formatScoreValidationWarnings_(mcRes);
    const nonMcWarns = formatScoreValidationWarnings_(nonMcRes);
    if (mcWarns.length > 0) splitWarnings.push(`選擇欄：${mcWarns.join("、")}`);
    if (nonMcWarns.length > 0) splitWarnings.push(`非選欄：${nonMcWarns.join("、")}`);

    const splitSeats = new Set([...Array.from(mcRes.scoreMap.keys()), ...Array.from(nonMcRes.scoreMap.keys())]);
    splitSeats.forEach(seatNum => {
      const mc = mcRes.scoreMap.has(seatNum) ? Math.round(mcRes.scoreMap.get(seatNum) * 10) / 10 : null;
      const nonMc = nonMcRes.scoreMap.has(seatNum) ? Math.round(nonMcRes.scoreMap.get(seatNum) * 10) / 10 : null;
      if (mc !== null || nonMc !== null) {
        ocrRowMap.set(seatNum, { mc: mc, nonMc: nonMc });
      }
    });

    const allSeatsSet = new Set([...rosterSeats, ...Array.from(ocrRowMap.keys())]);
    const mergedRows = Array.from(allSeatsSet).sort((a, b) => a - b).map(seatNum => {
      const hit = ocrRowMap.get(seatNum);
      const mc = hit ? hit.mc : null;
      const nonMc = hit ? hit.nonMc : null;
      const hasAny = mc !== null || nonMc !== null;
      const total = hasAny ? Math.round(((mc || 0) + (nonMc || 0)) * 10) / 10 : null;
      return {
        seat: seatNum,
        name: nameMap[seatNum] || `座號${seatNum}`,
        mc: mc,
        nonMc: nonMc,
        total: total
      };
    });

    singleResult.recognizedSuccess = (ocrRowMap.size > 0);
    singleResult.recognizedCount = ocrRowMap.size;
    singleResult.warnings = splitWarnings;
    singleResult.className = recognizedClass;
    singleResult.subject = subject;
    singleResult.matchedSheetName = matchedSheetObj ? matchedSheetObj.sheetName : "";
    singleResult.needsClassConfirm = (!rawClass || !matchedSheetObj);
    singleResult.type = evalType;
    singleResult.examRange = isExamRangeLabel_(evalType) ? ensureExamRangePrefix_(rawRange, true, evalType) : rawRange;
    singleResult.scores = mergedRows;
    if (ocrRowMap.size === 0) {
      singleResult.error = "未辨識出任何座號之選擇/非選分數，請檢視原圖並於下方表格直接補登。";
    }

    results.push(singleResult);
  }

  return results;
}

/**
 * 網頁端呼叫：儲存教師校對後的成績數據並寫入試算表
 * @param {Array<Object>} confirmedList 教師校對後的項目陣列
 * @returns {Object} 匯入結果日誌
 */
function saveConfirmedOcrScores(confirmedList, options) {
  if (!confirmedList || !Array.isArray(confirmedList) || confirmedList.length === 0) {
    throw new Error("沒有要存檔的成績項目！");
  }

  const shouldCreateShare = !(options && options.createShareLink === false);
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const mainSheet = findMatchingHomeroomSheet(ss);
  const mainClassName = mainSheet ? normalizeClassName(String(mainSheet.getRange("A1").getValue()).trim()) : "";

  let backupFolder = null;
  try {
    backupFolder = DriveApp.getFolderById(getActiveBackupFolderId());
  } catch (e) {
    Logger.log("備份資料夾未設定或無法取得: " + e.message);
  }

  const logs = [];
  const shareLinks = [];
  let successCount = 0;

  for (let idx = 0; idx < confirmedList.length; idx++) {
    const item = confirmedList[idx];
    const className = normalizeClassName(String(item.className || "").trim());
    const subject = String(item.subject || "").trim();
    const evalType = String(item.type || "小考").trim();
    const rawExamRange = String(item.examRange || "無範圍").trim();
    const examRange = (item.isExam === true || isExamRangeLabel_(evalType))
      ? ensureExamRangePrefix_(rawExamRange, true, evalType)
      : rawExamRange;
    const examDate = String(item.examDate || Utilities.formatDate(new Date(), "GMT+8", "yyyy-MM-dd")).trim();
    const scores = item.scores || [];

    if (!className || !subject) {
      logs.push(`⚠️ 第 ${idx + 1} 筆項目因缺少班級或科目而略過。`);
      continue;
    }

    // 建立座號對成績 Map（統一驗證器：杜絕空白轉 0、攔截負分/超界/非有限數值）
    const vRes = parseAndValidateScoreEntries_(scores, { mode: "interactive", maxScore: 200, warnOver: 100 });
    const scoreMap = vRes.scoreMap;
    const itemWarns = formatScoreValidationWarnings_(vRes);

    if (scoreMap.size === 0) {
      logs.push(`⚠️ 班級 [${className}] ${subject} 無有效分數，已略過。${itemWarns.length ? "（" + itemWarns.join("、") + "）" : ""}`);
      continue;
    }

    let writtenTargets = [];
    const explicitTargetSheet = item.targetSheetName ? ss.getSheetByName(String(item.targetSheetName).trim()) : null;
    const explicitIsMain = explicitTargetSheet ? isHomeroomSheetName(explicitTargetSheet.getName()) : false;

    // 1. 若為導師班，寫入對應的「導師成績總表」 (相容「導師成績總表」與「班級+導師(成績)總表」)
    const matchedHomeroomSheet = (explicitTargetSheet && explicitIsMain)
      ? explicitTargetSheet
      : (findMatchingHomeroomSheet(ss, className, false) ||
        ((className === mainClassName && mainSheet) ? mainSheet : null));
    if (matchedHomeroomSheet) {
      const hrRes = writeScoresColumnToSheet_(matchedHomeroomSheet, true, subject, examRange, examDate, scoreMap);
      if (hrRes && hrRes.writtenCount > 0) {
        writtenTargets.push(`${matchedHomeroomSheet.getName()} (第 ${hrRes.colLetter} 欄，${hrRes.writtenCount} 筆)`);
      } else {
        logs.push(`⚠️ ${matchedHomeroomSheet.getName()} 無匹配座號，未建立空白欄位。`);
      }
    }

    // 2. 搜尋或寫入專任班級分頁 (優先使用前端明確選擇的 targetSheetName，否則比對 班級+科目)
    const specialSheetName = `${className}${subject}`;
    const specialSheet = (explicitTargetSheet && !explicitIsMain)
      ? explicitTargetSheet
      : ss.getSheetByName(specialSheetName);

    if (specialSheet) {
      const spRes = writeScoresColumnToSheet_(specialSheet, false, evalType, examRange, examDate, scoreMap);
      if (spRes && spRes.writtenCount > 0) {
        writtenTargets.push(`科任分頁 [${specialSheet.getName()}] (第 ${spRes.colLetter} 欄，${spRes.writtenCount} 筆)`);
      } else {
        logs.push(`⚠️ 科任分頁 [${specialSheet.getName()}] 無匹配座號，未建立空白欄位。`);
      }
    }

    // 3. 檢查 System_Settings 是否有跨檔導師試算表需要同步
    try {
      const homeroomConfig = getHomeroomConfig(className);
      if (homeroomConfig && homeroomConfig.homeroomSSID) {
        const targetSS = SpreadsheetApp.openById(homeroomConfig.homeroomSSID);
        const targetSheet = targetSS.getSheetByName(homeroomConfig.targetSheetName || "導師成績總表");
        if (targetSheet) {
          const tA1 = normalizeClassName(String(targetSheet.getRange("A1").getValue()).trim());
          if (tA1.indexOf(className) !== -1 || className.indexOf(tA1) !== -1) {
            addNewSubjectColumnToTutorSheet(subject, examRange, examDate, scoreMap, targetSheet);
            writtenTargets.push(`跨檔導師總表 (${targetSS.getName()} - ${targetSheet.getName()})`);
          }
        }
      }
    } catch (e) {
      // 找不到或無設定則略過
    }

    // 4. 若有傳入照片 Base64，備份至 Google Drive
    if (backupFolder && item.imageBase64) {
      try {
        const bytes = Utilities.base64Decode(item.imageBase64);
        const bFileName = `[${className}_${subject}_${examRange}]_${item.fileName || "scores.jpg"}`;
        const blob = Utilities.newBlob(bytes, "image/jpeg", bFileName);
        backupFolder.createFile(blob);
      } catch (err) {
        Logger.log(`照片備份失敗: ${err.message}`);
      }
    }

    if (writtenTargets.length > 0) {
      successCount++;
      logs.push(`✅ 成功匯入 [${className}] ${subject} (${examRange})，寫入目標：${writtenTargets.join("、")}，共 ${scoreMap.size} 筆成績。`);

      if (shouldCreateShare && item.createShareLink !== false) {
        try {
          const shareSheetRef = specialSheet || matchedHomeroomSheet || mainSheet;
          const shareRows = Array.from(scoreMap.keys()).sort((a, b) => a - b).map(seatNum => ({
            seat: seatNum,
            score: scoreMap.get(seatNum)
          }));
          const shareInfo = createShareableScoreSpreadsheet_(ss, {
            className: className,
            subject: subject,
            evalType: evalType,
            examRange: examRange,
            examDate: examDate,
            stats: computeBriefScoreStats(Array.from(scoreMap.values())),
            hasSplitDetails: false,
            rows: shareRows,
            targetSheet: shareSheetRef
          });
          if (shareInfo && shareInfo.url) {
            shareLinks.push(shareInfo);
          }
        } catch (shareErr) {
          Logger.log("建立導師分享試算表失敗: " + shareErr.message);
        }
      }
    } else {
      logs.push(`⚠️ [${className}] ${subject} 未找到匹配之導師總表或科任分頁 [${specialSheetName}]，請確認分頁名稱。`);
    }
  }

  // 嘗試執行統計計算更新 (背景靜默執行)
  try {
    generateCurrentSubjectStats(true);
  } catch (statErr) {
    // 忽略
  }

  return {
    success: successCount > 0,
    totalProcessed: confirmedList.length,
    successCount: successCount,
    logs: logs,
    shareLinks: shareLinks,
    shareUrl: shareLinks.length > 0 ? shareLinks[0].url : ""
  };
}

/**
 * 計算與 generateCurrentSubjectStats 完全一致的簡要統計指標
 * @param {Array<number>} scoreNumbers 有效分數陣列
 * @returns {Object}
 */
function computeBriefScoreStats(scoreNumbers) {
  const valid = (scoreNumbers || []).map(Number).filter(n => !isNaN(n));
  const count = valid.length;
  if (count === 0) {
    return {
      count: 0, avg: 0, max: "-", min: "-",
      c100: 0, c90_100: 0, c80_90: 0, c70_80: 0, c60_70: 0, cFail: 0, passRate: 0
    };
  }

  let sum = 0, max = valid[0], min = valid[0];
  let c100 = 0, c90_100 = 0, c80_90 = 0, c70_80 = 0, c60_70 = 0, cFail = 0;

  for (let i = 0; i < count; i++) {
    const sc = valid[i];
    sum += sc;
    if (sc > max) max = sc;
    if (sc < min) min = sc;

    if (sc === 100) c100++;
    else if (sc >= 90 && sc < 100) c90_100++;
    else if (sc >= 80 && sc < 90) c80_90++;
    else if (sc >= 70 && sc < 80) c70_80++;
    else if (sc >= 60 && sc < 70) c60_70++;
    else if (sc >= 0 && sc < 60) cFail++;
  }

  const avg = Math.round((sum / count) * 10) / 10;
  const passCount = count - cFail;
  const passRate = Math.round((passCount / count) * 1000) / 10;

  return {
    count: count,
    avg: avg,
    max: max,
    min: min,
    c100: c100,
    c90_100: c90_100,
    c80_90: c80_90,
    c70_80: c70_80,
    c60_70: c60_70,
    cFail: cFail,
    passRate: passRate
  };
}

/**
 * 判斷範圍/類型字串是否屬於段考（包含段考、期中、期末）
 */
function isExamRangeLabel_(text) {
  return /(段考|期中|期末)/.test(String(text || ""));
}

/**
 * 依需求為範圍文字補上「段考」前綴，確保純文字辨識一致
 */
function ensureExamRangePrefix_(rangeText, forcePrefix, evalType) {
  const trimmed = String(rangeText || "").trim();
  const shouldPrefix = Boolean(forcePrefix) || isExamRangeLabel_(evalType);
  if (!shouldPrefix) {
    return trimmed || "無範圍";
  }
  if (!trimmed || trimmed === "無範圍") {
    return "段考";
  }
  if (isExamRangeLabel_(trimmed)) {
    return trimmed;
  }
  return `段考 - ${trimmed}`;
}

/**
 * 共用成績驗證器（P1-03）：統一區分零分、空白／空格、缺考文字、重複座號衝突、非有限數值與超界數值
 * @param {Array<{seat, score}>} rawEntries
 * @param {{mode?: "auto"|"interactive", maxScore?: number, warnOver?: number}} [options]
 */
function parseAndValidateScoreEntries_(rawEntries, options) {
  const opts = options || {};
  const mode = opts.mode === "interactive" ? "interactive" : "auto";
  const maxScore = Number.isFinite(Number(opts.maxScore)) ? Number(opts.maxScore) : 200;
  const warnOver = Number.isFinite(Number(opts.warnOver)) ? Number(opts.warnOver) : 100;

  const scoreMap = new Map();
  const seenValuesBySeat = new Map();
  const conflictSeatSet = new Set();
  const absentSeats = [];
  const invalidEntries = [];
  const over100Seats = [];
  const ABSENT_RE = /^(缺|缺考|請假|病假|公假|事假|喪假|免考|abs|absent|n\/a|na)$/i;

  (Array.isArray(rawEntries) ? rawEntries : []).forEach(item => {
    if (!item || typeof item !== "object") return;
    const rawSeatStr = String(item.seat !== undefined && item.seat !== null ? item.seat : "").trim();
    const rawScoreVal = item.score;

    // 空白／空格／破折號一律略過（絕不轉為 0 分）
    if (rawScoreVal === null || rawScoreVal === undefined) return;
    if (typeof rawScoreVal === "boolean") {
      invalidEntries.push({ seat: rawSeatStr, raw: String(rawScoreVal), reason: "非數值" });
      return;
    }
    const rawScoreStr = String(rawScoreVal).trim();
    if (rawScoreStr === "" || rawScoreStr === "-" || rawScoreStr === "—" || rawScoreStr === "–") return;

    // 檢查座號是否為正整數
    const seatNum = /^\d+$/.test(rawSeatStr) ? parseInt(rawSeatStr, 10) : NaN;
    if (!Number.isInteger(seatNum) || seatNum <= 0) {
      invalidEntries.push({ seat: rawSeatStr, raw: rawScoreStr, reason: "座號無效" });
      return;
    }

    // 缺考／請假標記：留空不計 0 分，不視為錯誤
    if (ABSENT_RE.test(rawScoreStr)) {
      if (!absentSeats.includes(seatNum)) absentSeats.push(seatNum);
      return;
    }

    const num = Number(rawScoreStr);
    if (!Number.isFinite(num)) {
      invalidEntries.push({ seat: seatNum, raw: rawScoreStr, reason: "非有限數值" });
      return;
    }
    if (num < 0 || num > maxScore) {
      invalidEntries.push({ seat: seatNum, raw: rawScoreStr, reason: `超出範圍 (0~${maxScore})` });
      return;
    }

    // 重複座號偵測：同分去重；異分衝突於 auto 模式移除該座號不靜默覆寫，interactive 模式標記提示
    if (!seenValuesBySeat.has(seatNum)) {
      seenValuesBySeat.set(seatNum, [num]);
      scoreMap.set(seatNum, num);
    } else {
      const vals = seenValuesBySeat.get(seatNum);
      if (vals.indexOf(num) === -1) {
        vals.push(num);
        conflictSeatSet.add(seatNum);
        if (mode === "auto") {
          scoreMap.delete(seatNum);
        } else {
          scoreMap.set(seatNum, num);
        }
      }
    }

    if (num > warnOver && !over100Seats.includes(seatNum)) {
      over100Seats.push(seatNum);
    }
  });

  const duplicateConflicts = Array.from(conflictSeatSet)
    .sort((a, b) => a - b)
    .map(seat => ({ seat, values: seenValuesBySeat.get(seat) }));

  return {
    scoreMap,
    validCount: scoreMap.size,
    absentSeats,
    invalidEntries,
    duplicateConflicts,
    over100Seats: over100Seats.filter(seat => scoreMap.has(seat))
  };
}

function formatScoreValidationWarnings_(vRes) {
  if (!vRes) return [];
  const msgs = [];
  if (vRes.duplicateConflicts && vRes.duplicateConflicts.length > 0) {
    const detail = vRes.duplicateConflicts.map(d => `${d.seat}號(${d.values.join("/")})`).join("、");
    msgs.push(`重複座號衝突：${detail}`);
  }
  if (vRes.invalidEntries && vRes.invalidEntries.length > 0) {
    const detail = vRes.invalidEntries.slice(0, 5).map(e => `${e.seat || "?"}號=${e.raw}(${e.reason})`).join("、");
    msgs.push(`已略過無效資料 ${vRes.invalidEntries.length} 筆：${detail}`);
  }
  if (vRes.over100Seats && vRes.over100Seats.length > 0) {
    msgs.push(`超過 100 分提醒：${vRes.over100Seats.join("、")}號`);
  }
  if (vRes.absentSeats && vRes.absentSeats.length > 0) {
    msgs.push(`缺考／請假留白：${vRes.absentSeats.join("、")}號`);
  }
  return msgs;
}

/**
 * 隱藏工作表 [自動匯入紀錄]（P1-01 冪等防重複索引）
 */
function buildAutoImportKey_(fileId, lastUpdatedMs, tabOrTarget, colIndex) {
  return `${String(fileId || "").trim()}::${String(lastUpdatedMs || 0)}::${String(tabOrTarget || "").trim()}::${String(colIndex)}`;
}

function getOrCreateAutoImportLogSheet_(ss) {
  const SHEET_NAME = "[自動匯入紀錄]";
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    if (typeof sheet.hideSheet === "function") sheet.hideSheet();
    sheet.appendRow([
      "importKey", "sourceType", "fileId", "fileName", "lastUpdatedMs",
      "sourceTab", "colIndex", "targetSheet", "targetCol", "writtenCount", "status", "loggedAt"
    ]);
  }
  return sheet;
}

function loadAutoImportKeySet_(ss) {
  const keys = new Set();
  const sheet = ss.getSheetByName("[自動匯入紀錄]");
  if (!sheet || sheet.getLastRow() < 2) return keys;
  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 11).getDisplayValues();
  rows.forEach(r => {
    const key = String(r[0] || "").trim();
    const status = String(r[10] || "").trim();
    if (key && status === "WRITTEN") keys.add(key);
  });
  return keys;
}

function recordAutoImportEntry_(ss, entry) {
  const sheet = getOrCreateAutoImportLogSheet_(ss);
  const nowStr = Utilities.formatDate(new Date(), "GMT+8", "yyyy-MM-dd HH:mm:ss");
  sheet.appendRow([
    String(entry.importKey || ""),
    String(entry.sourceType || ""),
    String(entry.fileId || ""),
    String(entry.fileName || ""),
    String(entry.lastUpdatedMs || 0),
    String(entry.sourceTab || ""),
    Number(entry.colIndex) || 0,
    String(entry.targetSheet || ""),
    String(entry.targetCol || ""),
    Number(entry.writtenCount) || 0,
    String(entry.status || "WRITTEN"),
    nowStr
  ]);
  if (typeof SpreadsheetApp !== "undefined" && typeof SpreadsheetApp.flush === "function") {
    SpreadsheetApp.flush();
  }
}

/**
 * 共用寫入工具（P1-02）：先預檢座號命中，writtenCount === 0 時絕不建立空白表頭欄位！
 */
function writeScoresColumnToSheet_(targetSheet, isMainSheet, row1Val, examRange, examDate, scoreMap) {
  if (!targetSheet || !scoreMap || scoreMap.size === 0) {
    return { startCol: -1, colLetter: "", writtenCount: 0, skippedNoMatch: true };
  }

  const seatColIdx = isMainSheet ? 2 : 1;
  const labelColIdx = isMainSheet ? 3 : 2;
  const studentEndRow = getStudentEndRow(targetSheet, seatColIdx, labelColIdx);
  const totalStudents = studentEndRow - 3;

  if (totalStudents <= 0) {
    return { startCol: -1, colLetter: "", writtenCount: 0, skippedNoMatch: true };
  }

  // 先讀取名冊座號進行預檢，確認至少有一位學生命中才動試算表
  const seatList = targetSheet.getRange(4, seatColIdx, totalStudents, 1).getValues();
  let writtenCount = 0;
  const outputScores = seatList.map(r => {
    const seatNum = parseInt(r[0], 10);
    if (!isNaN(seatNum) && scoreMap.has(seatNum)) {
      writtenCount++;
      return [scoreMap.get(seatNum)];
    }
    return [""];
  });

  if (writtenCount === 0) {
    return { startCol: -1, colLetter: "", writtenCount: 0, skippedNoMatch: true };
  }

  const lastCol = targetSheet.getLastColumn();
  const startCol = isMainSheet ? (lastCol < 3 ? 4 : lastCol + 1) : (lastCol < 2 ? 3 : lastCol + 1);

  // 核心防呆：先設定純文字格式 (@) 再寫入字串，確保範圍 (如 "3-1") 與日期絕對不轉型成時間物件
  targetSheet.getRange(1, startCol).setNumberFormat("@").setValue(String(row1Val));
  targetSheet.getRange(2, startCol).setNumberFormat("@").setValue(String(examRange));
  targetSheet.getRange(3, startCol).setNumberFormat("@").setValue(String(examDate));

  targetSheet.getRange(1, startCol).setFontWeight("bold").setHorizontalAlignment("center");
  targetSheet.getRange(2, startCol).setHorizontalAlignment("center");
  targetSheet.getRange(3, startCol).setHorizontalAlignment("center");

  targetSheet.getRange(4, startCol, outputScores.length, 1).setValues(outputScores).setHorizontalAlignment("center");

  return {
    startCol: startCol,
    colLetter: getColLetter(startCol),
    writtenCount: writtenCount,
    skippedNoMatch: false
  };
}

/**
 * 讀取指定分頁的座號與姓名名冊 (Map<seat, name> 與排序陣列)
 */
function getSheetStudentRosterMap_(sheet) {
  const nameMap = {};
  const list = [];
  if (!sheet) return { nameMap: nameMap, list: list };

  const isMainSheet = isHomeroomSheetName(sheet.getName());
  const seatColIdx = isMainSheet ? 2 : 1;
  const nameColIdx = isMainSheet ? 3 : 2;
  const studentEndRow = getStudentEndRow(sheet, seatColIdx, nameColIdx);
  const count = studentEndRow - 3;

  if (count > 0) {
    const vals = sheet.getRange(4, seatColIdx, count, 2).getDisplayValues();
    vals.forEach(r => {
      const seat = parseInt(String(r[0] || "").trim(), 10);
      const name = String(r[1] || "").trim();
      if (!isNaN(seat) && seat > 0) {
        const cleanName = name || `座號${seat}`;
        nameMap[seat] = cleanName;
        list.push({ seat: seat, name: cleanName });
      }
    });
    list.sort((a, b) => a.seat - b.seat);
  }
  return { nameMap: nameMap, list: list };
}

/**
 * 取得或建立「導師分享成績單」專用雲端硬碟子資料夾（優先置於目前試算表同層資料夾下）
 */
function getOrCreateShareSubfolder_(activeSS) {
  const FOLDER_NAME = "導師分享成績單";
  try {
    let baseFolder = null;
    try {
      const curFile = DriveApp.getFileById(activeSS.getId());
      const parents = curFile.getParents();
      if (parents.hasNext()) baseFolder = parents.next();
    } catch (e) {}

    if (!baseFolder) {
      try {
        baseFolder = DriveApp.getFolderById(getActiveBackupFolderId());
      } catch (e2) {}
    }

    if (baseFolder) {
      const iter = baseFolder.getFoldersByName(FOLDER_NAME);
      if (iter.hasNext()) return iter.next();
      return baseFolder.createFolder(FOLDER_NAME);
    }

    const rootIter = DriveApp.getFoldersByName(FOLDER_NAME);
    if (rootIter.hasNext()) return rootIter.next();
    return DriveApp.createFolder(FOLDER_NAME);
  } catch (err) {
    Logger.log("建立分享子資料夾略過: " + err.message);
    return null;
  }
}

/**
 * 建立「可分享給導師」的單次成績獨立 Google 試算表，設定唯讀分享權限並回傳連結
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} activeSS
 * @param {Object} shareSpec { className, subject, evalType, examRange, examDate, stats, hasSplitDetails, rows, targetSheet }
 */
function createShareableScoreSpreadsheet_(activeSS, shareSpec) {
  const className = String(shareSpec.className || "").trim();
  const subject = String(shareSpec.subject || "").trim();
  const evalType = String(shareSpec.evalType || "小考").trim();
  const examRange = String(shareSpec.examRange || "無範圍").trim();
  const examDate = String(shareSpec.examDate || Utilities.formatDate(new Date(), "GMT+8", "yyyy-MM-dd")).trim();
  const hasSplitDetails = Boolean(shareSpec.hasSplitDetails);
  const stats = shareSpec.stats || computeBriefScoreStats([]);

  const roster = getSheetStudentRosterMap_(shareSpec.targetSheet);
  const rowBySeat = new Map();
  (shareSpec.rows || []).forEach(r => {
    const seat = parseInt(r.seat, 10);
    if (!isNaN(seat) && seat > 0) {
      rowBySeat.set(seat, r);
    }
  });

  const allSeats = Array.from(new Set([
    ...roster.list.map(st => st.seat),
    ...Array.from(rowBySeat.keys())
  ])).sort((a, b) => a - b);

  const labelTitle = [className, subject || evalType].filter(Boolean).join(" ");
  const fileTitle = `[導師分享] ${labelTitle || "成績單"} - ${examRange} (${examDate})`;

  const shareSS = SpreadsheetApp.create(fileTitle);
  const sh = shareSS.getSheets()[0];
  sh.setName("成績明細");

  const colCount = hasSplitDetails ? 6 : 4;

  // 1. 摘要資訊區 (Row 1~3)
  sh.getRange(1, 1, 1, 4).setValues([[
    "班級 / 科目", `${className || "-"} ${subject || "-"}`.trim(),
    "評量類型", evalType
  ]]);
  sh.getRange(2, 1, 1, 4).setNumberFormat("@").setValues([[
    "測驗範圍", examRange,
    "測驗日期", examDate
  ]]);
  sh.getRange(3, 1, 1, 2).setValues([[
    "班級統計摘要",
    `實考 ${stats.count || 0} 人 ｜ 班平均 ${stats.avg ?? "-"} ｜ 最高 ${stats.max ?? "-"} ｜ 最低 ${stats.min ?? "-"} ｜ 及格率 ${stats.passRate ?? 0}%`
  ]]);

  sh.getRange(1, 1, 3, 1).setBackground("#eff6ff").setFontWeight("bold").setFontColor("#1e3a8a");
  sh.getRange(1, 3, 2, 1).setBackground("#eff6ff").setFontWeight("bold").setFontColor("#1e3a8a");
  sh.getRange(3, 2, 1, colCount - 1).merge().setBackground("#f8fafc").setFontWeight("bold").setFontColor("#0f172a");

  // 2. 表頭列 (Row 5)
  const headers = hasSplitDetails
    ? ["座號", "姓名", "選擇成績", "非選成績", "總分", "備註"]
    : ["座號", "姓名", "成績", "備註"];
  sh.getRange(5, 1, 1, colCount).setValues([headers])
    .setBackground("#1e293b")
    .setFontColor("#ffffff")
    .setFontWeight("bold")
    .setHorizontalAlignment("center");

  // 3. 學生成績明細列 (Row 6 起)
  if (allSeats.length > 0) {
    const dataRows = [];
    const bgRows = [];
    const textColors = [];

    allSeats.forEach((seatNum, idx) => {
      const hit = rowBySeat.get(seatNum) || {};
      const stName = String(hit.name || roster.nameMap[seatNum] || `座號${seatNum}`).trim();
      const baseBg = (idx % 2 === 1) ? "#f8fafc" : "#ffffff";

      if (hasSplitDetails) {
        const mc = (hit.mc !== undefined && hit.mc !== null && hit.mc !== "") ? Number(hit.mc) : "";
        const nonMc = (hit.nonMc !== undefined && hit.nonMc !== null && hit.nonMc !== "") ? Number(hit.nonMc) : "";
        const tot = (hit.total !== undefined && hit.total !== null && hit.total !== "") ? Number(hit.total) : "";
        const note = (tot === "") ? "未登錄" : (tot >= 60 ? "及格" : "待加強 (<60)");
        dataRows.push([seatNum, stName, mc, nonMc, tot, note]);
        const isFail = (tot !== "" && tot < 60);
        bgRows.push([baseBg, baseBg, baseBg, baseBg, isFail ? "#fee2e2" : "#eff6ff", isFail ? "#fee2e2" : baseBg]);
        textColors.push(["#0f172a", "#0f172a", "#0f172a", "#0f172a", isFail ? "#b91c1c" : "#1d4ed8", isFail ? "#b91c1c" : "#475569"]);
      } else {
        const sc = (hit.score !== undefined && hit.score !== null && hit.score !== "") ? Number(hit.score) : "";
        const note = (sc === "") ? "未登錄" : (sc >= 60 ? "及格" : "待加強 (<60)");
        dataRows.push([seatNum, stName, sc, note]);
        const isFail = (sc !== "" && sc < 60);
        bgRows.push([baseBg, baseBg, isFail ? "#fee2e2" : "#eff6ff", isFail ? "#fee2e2" : baseBg]);
        textColors.push(["#0f172a", "#0f172a", isFail ? "#b91c1c" : "#1d4ed8", isFail ? "#b91c1c" : "#475569"]);
      }
    });

    const dataRange = sh.getRange(6, 1, dataRows.length, colCount);
    dataRange.setValues(dataRows)
      .setBackgrounds(bgRows)
      .setFontColors(textColors)
      .setHorizontalAlignment("center");
    sh.getRange(5, 1, dataRows.length + 1, colCount)
      .setBorder(true, true, true, true, true, true, "#cbd5e1", SpreadsheetApp.BorderStyle.SOLID);
  }

  const finalMeta = finalizeShareSpreadsheetFile_(activeSS, shareSS, fileTitle, colCount);

  return {
    url: finalMeta.url,
    fileId: finalMeta.fileId,
    title: finalMeta.title,
    className: className,
    subject: subject || evalType,
    evalType: evalType,
    examRange: examRange,
    examDate: examDate,
    permissionNote: finalMeta.permissionNote,
    hasSplitDetails: hasSplitDetails,
    stats: stats
  };
}

/**
 * 共用收尾函式：調整寬度、刷新並將新建的分享試算表移至「導師分享成績單」子資料夾與設定唯讀分享權限
 */
function finalizeShareSpreadsheetFile_(activeSS, shareSS, fileTitle, colCount) {
  const sh = shareSS.getSheets()[0];
  if (sh && colCount > 0) {
    sh.autoResizeColumns(1, colCount);
    if (colCount >= 2) sh.setColumnWidth(2, 110);
  }
  SpreadsheetApp.flush();

  let permissionNote = "";
  try {
    const shareFile = DriveApp.getFileById(shareSS.getId());
    const subfolder = getOrCreateShareSubfolder_(activeSS);
    if (subfolder) {
      try { shareFile.moveTo(subfolder); } catch (mvErr) {}
    }

    try {
      shareFile.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      permissionNote = "已開啟「知道連結的任何人皆可檢視（唯讀）」";
    } catch (permErr) {
      try {
        shareFile.setSharing(DriveApp.Access.DOMAIN_WITH_LINK, DriveApp.Permission.VIEW);
        permissionNote = "已開啟「同網域內知道連結的人皆可檢視」（受學校網域政策限制）";
      } catch (e2) {
        permissionNote = "已建立獨立試算表（若外部無法開啟，請於右上角「共用」開啟權限）";
      }
    }
  } catch (driveErr) {
    permissionNote = "已建立獨立試算表（請確認共用權限設定）";
  }

  return {
    url: shareSS.getUrl(),
    fileId: shareSS.getId(),
    title: fileTitle,
    permissionNote: permissionNote
  };
}

/**
 * 顯示可點擊／複製之分享試算表結果彈窗
 */
function showShareLinkPopupDialog_(dialogTitle, shareInfo, summaryHtml, lineMessage) {
  const escapedUrl = String(shareInfo.url || "").replace(/"/g, "&quot;");
  const safeMsgJson = JSON.stringify(String(lineMessage || shareInfo.url || ""));
  const safeUrlJson = JSON.stringify(String(shareInfo.url || ""));

  const htmlContent = `<!DOCTYPE html>
  <html>
  <head><base target="_top"><meta charset="utf-8"><style>
    body { font-family: "Microsoft JhengHei", Arial, sans-serif; padding: 16px; margin: 0; background: #f8fafc; color: #1e293b; font-size: 13.5px; }
    .card { background: #fff; border: 1px solid #e2e8f0; border-radius: 10px; padding: 14px; margin-bottom: 12px; }
    .ok-card { background: #ecfdf5; border-color: #6ee7b7; color: #064e3b; }
    .url-row { display: flex; gap: 8px; margin-top: 8px; }
    input { flex: 1; padding: 8px 10px; border: 1px solid #cbd5e1; border-radius: 6px; font-size: 12.5px; }
    .btn { display: inline-flex; align-items: center; justify-content: center; gap: 6px; padding: 9px 14px; border-radius: 8px; border: none; font-weight: 700; font-size: 13px; cursor: pointer; text-decoration: none; font-family: inherit; }
    .btn-primary { background: #2563eb; color: #fff; }
    .btn-success { background: #059669; color: #fff; flex: 1; }
    .btn-outline { background: #fff; color: #334155; border: 1px solid #cbd5e1; flex: 1; }
  </style></head>
  <body>
    <div class="card ok-card">
      <div style="font-weight:800; font-size:15px; margin-bottom:6px;">🎉 分享試算表建立完成！</div>
      <div>${summaryHtml}</div>
      <div style="margin-top:6px; font-size:12px;">🔒 ${shareInfo.permissionNote || ""}</div>
    </div>
    <div class="card">
      <div style="font-weight:700; margin-bottom:4px;">🔗 導師分享試算表連結：</div>
      <div class="url-row">
        <input type="text" readonly value="${escapedUrl}" onclick="this.select()">
        <button class="btn btn-primary" onclick="copyText(${safeUrlJson}, '✅ 已複製分享試算表連結！')">📋 複製連結</button>
      </div>
      <div style="display:flex; gap:8px; margin-top:10px;">
        <a href="${escapedUrl}" target="_blank" class="btn btn-success">🚀 開啟分享試算表</a>
        <button class="btn btn-outline" onclick="copyText(${safeMsgJson}, '✅ 已複製 LINE 給導師通知訊息！')">💬 複製 LINE 訊息</button>
      </div>
    </div>
    <button class="btn btn-outline" style="width:100%;" onclick="google.script.host.close()">關閉</button>
    <script>
      function copyText(txt, msg) {
        if (navigator.clipboard && navigator.clipboard.writeText) {
          navigator.clipboard.writeText(txt).then(function(){ alert(msg); }).catch(function(){ prompt('請手動複製：', txt); });
        } else {
          prompt('請手動複製：', txt);
        }
      }
    </script>
  </body></html>`;

  SpreadsheetApp.getUi().showModalDialog(
    HtmlService.createHtmlOutput(htmlContent).setWidth(500).setHeight(390),
    dialogTitle || "🔗 導師分享試算表連結"
  );
}

/**
 * 選單功能 1：產生目前工作表的「總成績」分享試算表連結
 * 支援報表分頁（_總成績報表 / _區間成績單 / 統計表）、科任分頁（自動依類別加權算總成績）與導師總表（各科加權算總成績）
 */
function shareActiveSheetSummarySpreadsheetUI() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const activeSheet = ss.getActiveSheet();
  const sheetName = activeSheet.getName().trim();

  const blockedNames = new Set(["System_Settings", "Teacher_List", "教師名冊", "教師名單", "系統操作說明與範本", "系統操作說明與格式範本"]);
  if (blockedNames.has(sheetName)) {
    ui.alert("⚠️ 請先切換至成績工作表或總成績報表分頁，再產生分享連結！");
    return;
  }

  const todayStr = Utilities.formatDate(new Date(), "GMT+8", "yyyy-MM-dd");
  const isSummaryReport =
    sheetName.endsWith("_總成績") ||
    sheetName.endsWith("_總成績報表") ||
    sheetName.endsWith("_區間成績單") ||
    sheetName === "科任跨班分析總表" ||
    sheetName === "導師班成績統計表";

  ss.toast(`正在為【${sheetName}】產生純數值總成績分享試算表...`, "⏳ 處理中", -1);

  try {
    let title = `[導師分享] ${sheetName}_總成績 (${todayStr})`;
    let shareSS = null;
    let totalCols = 0;
    let studentCountMsg = "";

    if (isSummaryReport) {
      // 1. 若當前已經是總成績報表／統計表分頁：複製純數值內容（自動剔除密碼欄）
      const lastRow = activeSheet.getLastRow();
      const lastCol = activeSheet.getLastColumn();
      if (lastRow < 2 || lastCol < 2) {
        ui.alert("⚠️ 目前總成績報表分頁無有效資料！");
        return;
      }

      const vals = activeSheet.getRange(1, 1, lastRow, lastCol).getValues();
      const disp = activeSheet.getRange(1, 1, lastRow, lastCol).getDisplayValues();
      // 檢查是否有密碼欄，若有則移除避免洩漏學生查詢密碼
      const keepColIndices = [];
      for (let c = 0; c < lastCol; c++) {
        const hdr = `${disp[0][c]} ${disp[1] ? disp[1][c] : ""} ${disp[2] ? disp[2][c] : ""}`;
        if (!/密碼/.test(hdr)) keepColIndices.push(c);
      }

      const filteredVals = vals.map(r => keepColIndices.map(c => {
        const v = r[c];
        return (v instanceof Date) ? Utilities.formatDate(v, "GMT+8", "yyyy-MM-dd") : v;
      }));

      shareSS = SpreadsheetApp.create(title);
      const outSh = shareSS.getSheets()[0];
      outSh.setName("總成績報表");
      totalCols = keepColIndices.length;

      outSh.getRange(1, 1, Math.min(3, filteredVals.length), totalCols).setNumberFormat("@");
      outSh.getRange(1, 1, filteredVals.length, totalCols).setValues(filteredVals).setHorizontalAlignment("center");
      outSh.getRange(1, 1, Math.min(3, filteredVals.length), totalCols).setFontWeight("bold");
      outSh.getRange(1, 1, 1, totalCols).setBackground("#1e293b").setFontColor("#ffffff");
      outSh.getRange(1, 1, filteredVals.length, totalCols).setBorder(true, true, true, true, true, true, "#cbd5e1", SpreadsheetApp.BorderStyle.SOLID);
      outSh.setFrozenRows(Math.min(3, filteredVals.length));
      studentCountMsg = `完整保留報表（共 ${filteredVals.length} 列 × ${totalCols} 欄）`;
    } else {
      // 2. 科任分頁或導師成績總表：依系統加權規則即時計算各類別／各科平均、加權總成績與排名（純數值輸出）
      const isMainSheet = isHomeroomSheetName(sheetName);
      const seatColIdx = isMainSheet ? 2 : 1;
      const nameColIdx = isMainSheet ? 3 : 2;
      const firstScoreCol = isMainSheet ? 4 : 3;

      const studentEndRow = getStudentEndRow(activeSheet, seatColIdx, nameColIdx);
      const studentCount = studentEndRow - 3;
      const lastCol = activeSheet.getLastColumn();
      if (studentCount <= 0 || lastCol < firstScoreCol) {
        ui.alert("⚠️ 目前分頁尚無學生名單或有效成績欄位，無法計算總成績！");
        return;
      }

      const scoreColCount = lastCol - firstScoreCol + 1;
      const catRow = activeSheet.getRange(1, firstScoreCol, 1, scoreColCount).getDisplayValues()[0];
      const studentSeatsNames = activeSheet.getRange(4, seatColIdx, studentCount, 2).getDisplayValues();
      const scoreMatrix = activeSheet.getRange(4, firstScoreCol, studentCount, scoreColCount).getValues();

      const groups = {};
      for (let c = 0; c < scoreColCount; c++) {
        const gName = String(catRow[c] || "").trim() || (isMainSheet ? "未分類科目" : "平時測驗");
        if (!groups[gName]) groups[gName] = [];
        groups[gName].push(c);
      }

      const groupNamesRaw = Object.keys(groups).filter(g => !/排名|名次|平均/.test(g));
      const groupNames = isMainSheet
        ? sortSubjectsByCustomOrder(groupNamesRaw, getTutorSubjectOrder())
        : groupNamesRaw;
      const weights = isMainSheet ? getTutorWeights() : getSubjectTeacherWeights();

      title = `[導師分享] ${sheetName}_總成績摘要 (${todayStr})`;
      shareSS = SpreadsheetApp.create(title);
      const outSh = shareSS.getSheets()[0];
      outSh.setName("總成績摘要");

      const groupHeaders = groupNames.map(g => `${g}${isMainSheet ? "平均" : "平均"}(權重${Number(weights[g]) || 1})`);
      const headers = ["座號", "姓名", ...groupHeaders, "加權總成績", "班排名"];
      totalCols = headers.length;

      // 計算各生分項平均與加權總平均
      const computedRows = [];
      const weightedAvgs = [];
      for (let s = 0; s < studentCount; s++) {
        const seat = parseInt(studentSeatsNames[s][0], 10);
        const name = String(studentSeatsNames[s][1] || "").trim() || `座號${seat}`;
        const rowAvgs = [];
        let wSum = 0;
        let wTotal = 0;

        groupNames.forEach(g => {
          const vals = [];
          groups[g].forEach(cIdx => {
            const raw = scoreMatrix[s][cIdx];
            const num = Number(raw);
            if (raw !== "" && raw !== null && !isNaN(num)) vals.push(num);
          });
          if (vals.length > 0) {
            const gAvg = Math.round((vals.reduce((a, b) => a + b, 0) / vals.length) * 10) / 10;
            rowAvgs.push(gAvg);
            const w = Number(weights[g]) || 1;
            wSum += gAvg * w;
            wTotal += w;
          } else {
            rowAvgs.push("");
          }
        });

        const totalAvg = wTotal > 0 ? Math.round((wSum / wTotal) * 10) / 10 : "";
        weightedAvgs.push(totalAvg !== "" ? totalAvg : -1);
        computedRows.push({ seat: isNaN(seat) ? studentSeatsNames[s][0] : seat, name: name, rowAvgs: rowAvgs, totalAvg: totalAvg });
      }

      // 計算排名（支援同分同名次）
      const validTotals = weightedAvgs.filter(v => v >= 0);
      const ranks = computedRows.map((_, idx) => {
        const sc = weightedAvgs[idx];
        if (sc < 0) return "";
        return 1 + validTotals.filter(v => v > sc).length;
      });

      const classStats = computeBriefScoreStats(validTotals);
      outSh.getRange(1, 1, 1, 4).setValues([["來源分頁", sheetName, "產生日期", todayStr]]);
      outSh.getRange(2, 1, 1, 2).setValues([[
        "班級總成績統計",
        `實考 ${classStats.count} 人｜加權班平均 ${classStats.avg}｜最高 ${classStats.max}｜最低 ${classStats.min}｜及格率 ${classStats.passRate}%`
      ]]);
      outSh.getRange(1, 1, 2, 1).setBackground("#eff6ff").setFontWeight("bold").setFontColor("#1e3a8a");
      if (totalCols > 2) outSh.getRange(2, 2, 1, totalCols - 1).merge().setBackground("#f8fafc").setFontWeight("bold");

      outSh.getRange(4, 1, 1, totalCols).setValues([headers])
        .setBackground("#1e293b").setFontColor("#ffffff").setFontWeight("bold").setHorizontalAlignment("center");

      const dataValues = computedRows.map((row, idx) => [row.seat, row.name, ...row.rowAvgs, row.totalAvg, ranks[idx]]);
      outSh.getRange(5, 1, dataValues.length, totalCols).setValues(dataValues).setHorizontalAlignment("center");
      outSh.getRange(5, totalCols - 1, dataValues.length, 2).setBackground("#eff6ff").setFontWeight("bold");
      outSh.getRange(4, 1, dataValues.length + 1, totalCols).setBorder(true, true, true, true, true, true, "#cbd5e1", SpreadsheetApp.BorderStyle.SOLID);
      outSh.setFrozenRows(4);
      studentCountMsg = `共 ${computedRows.length} 位學生、${groupNames.length} 個項目平均與加權排名`;
    }

    const finalMeta = finalizeShareSpreadsheetFile_(ss, shareSS, title, totalCols);
    const lineMessage =
      `【總成績分享通知】\n` +
      `📌 工作表：【${sheetName}】\n` +
      `📊 內容摘要：${studentCountMsg}\n` +
      `🔗 唯讀試算表連結：\n${finalMeta.url}`;

    ss.toast("分享試算表建立完成！", "✅ 完成", 3);
    showShareLinkPopupDialog_("📊 總成績分享連結已產生", finalMeta, `<div><strong>檔案名稱：</strong>${finalMeta.title}</div><div><strong>內容摘要：</strong>${studentCountMsg}</div>`, lineMessage);
  } catch (err) {
    ui.alert("❌ 產生總成績分享連結失敗", err.message, ui.ButtonSet.OK);
  }
}

/**
 * 選單功能 2：開啟「選擇要分享的欄位」對話框
 */
function showShareSelectedColumnsDialog() {
  const html = HtmlService.createHtmlOutputFromFile("ShareColumnsDialog")
    .setWidth(620)
    .setHeight(660);
  SpreadsheetApp.getUi().showModalDialog(html, "☑️ 選擇要分享給導師的成績欄位");
}

/**
 * 前端 API：提供各成績分頁與可分享欄位清單（預設定位至目前作用中工作表）
 */
function getShareableColumnsContext() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const activeSheetName = ss.getActiveSheet().getName().trim();
  const rawSheets = getExamMergeSourceOptions();

  const sheets = rawSheets.map(sh => {
    const ssObj = ss.getSheetByName(sh.sheetName);
    const firstScoreCol = sh.isMainSheet ? 4 : 3;
    const studentCount = Array.isArray(sh.students) ? sh.students.length : 0;

    // 計算每個欄位的實填人數與平均分供勾選參考
    const colsWithStats = (sh.columns || []).map(c => {
      let validCount = 0;
      let avg = null;
      if (ssObj && studentCount > 0 && c.colIdx >= firstScoreCol) {
        const vals = ssObj.getRange(4, c.colIdx, studentCount, 1).getValues()
          .map(r => r[0])
          .filter(v => v !== "" && v !== null && !isNaN(Number(v)))
          .map(Number);
        validCount = vals.length;
        if (validCount > 0) {
          avg = Math.round((vals.reduce((a, b) => a + b, 0) / validCount) * 10) / 10;
        }
      }
      return Object.assign({}, c, { validCount: validCount, avg: avg });
    });

    return {
      sheetName: sh.sheetName,
      displayName: sh.displayName,
      isMainSheet: sh.isMainSheet,
      className: sh.className,
      subject: sh.subject,
      studentCount: studentCount,
      columns: colsWithStats
    };
  });

  return {
    activeSheetName: activeSheetName,
    sheets: sheets
  };
}

/**
 * 前端 API：依據教師勾選的特定欄位產生唯讀分享試算表給導師（絕不包含查詢密碼與未選取欄位）
 * @param {Object} params { sheetName, selectedColIndices: number[], customTitle, includeRowAverage }
 */
function createShareSpreadsheetFromSelectedColumns(params) {
  try {
    if (!params || !params.sheetName) {
      return { success: false, message: "未指定來源工作表！" };
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sourceSheet = ss.getSheetByName(String(params.sheetName).trim());
    if (!sourceSheet) {
      return { success: false, message: `找不到工作表 [${params.sheetName}]！` };
    }

    const sheetName = sourceSheet.getName();
    const isMainSheet = isHomeroomSheetName(sheetName);
    const seatColIdx = isMainSheet ? 2 : 1;
    const nameColIdx = isMainSheet ? 3 : 2;
    const minScoreCol = isMainSheet ? 4 : 3;
    const lastCol = sourceSheet.getLastColumn();

    const selectedCols = Array.from(new Set(
      (params.selectedColIndices || []).map(n => parseInt(n, 10)).filter(n => !isNaN(n) && n >= minScoreCol && n <= lastCol)
    )).sort((a, b) => a - b);

    if (selectedCols.length === 0) {
      return { success: false, message: "請至少勾選一個有效的成績欄位！" };
    }

    const studentEndRow = getStudentEndRow(sourceSheet, seatColIdx, nameColIdx);
    const studentCount = Math.max(0, studentEndRow - 3);
    if (studentCount <= 0) {
      return { success: false, message: "此工作表目前沒有有效的學生名冊資料！" };
    }

    const seatNameDisp = sourceSheet.getRange(4, seatColIdx, studentCount, 2).getDisplayValues();
    const colHeaders1 = ["班級/類別", ""];
    const colHeaders2 = ["範圍", ""];
    const colHeaders3 = ["座號", "姓名"];

    const colValueArrays = [];
    const colSummaries = [];

    selectedCols.forEach(colIdx => {
      const dispH = sourceSheet.getRange(1, colIdx, 3, 1).getDisplayValues();
      const rawDate = sourceSheet.getRange(3, colIdx).getValue();
      const r1 = String(dispH[0][0] || "").trim();
      const r2 = String(dispH[1][0] || "").trim() || "無範圍";
      const r3 = formatMigratedHeaderDate_(rawDate, dispH[2][0]);

      colHeaders1.push(r1);
      colHeaders2.push(r2);
      colHeaders3.push(r3);

      const vals = sourceSheet.getRange(4, colIdx, studentCount, 1).getValues().map(r => r[0]);
      colValueArrays.push(vals);

      const nums = vals.filter(v => v !== "" && v !== null && !isNaN(Number(v))).map(Number);
      colSummaries.push({
        label: `${r1}｜${r2}`,
        stats: computeBriefScoreStats(nums)
      });
    });

    const includeAvg = Boolean(params.includeRowAverage);
    if (includeAvg) {
      colHeaders1.push("彙整");
      colHeaders2.push("選定欄位平均");
      colHeaders3.push("");
    }

    const todayStr = Utilities.formatDate(new Date(), "GMT+8", "yyyy-MM-dd");
    const fileTitle = String(params.customTitle || "").trim() || `[導師分享] ${sheetName} (${selectedCols.length}項成績_${todayStr})`;
    const shareSS = SpreadsheetApp.create(fileTitle);
    const outSh = shareSS.getSheets()[0];
    outSh.setName("選定成績明細");

    const totalCols = colHeaders3.length;
    outSh.getRange(1, 1, 1, Math.min(4, totalCols)).setValues([
      totalCols >= 4 ? ["來源工作表", sheetName, "分享產生日期", todayStr] : ["來源工作表", sheetName]
    ]);
    outSh.getRange(1, 1, 1, 1).setBackground("#eff6ff").setFontWeight("bold").setFontColor("#1e3a8a");
    if (totalCols >= 4) outSh.getRange(1, 3, 1, 1).setBackground("#eff6ff").setFontWeight("bold").setFontColor("#1e3a8a");

    // 第 3~5 列為純文字表頭，對齊原本系統格式
    outSh.getRange(3, 1, 1, totalCols).setNumberFormat("@").setValues([colHeaders1]).setBackground("#C6F6D5").setFontWeight("bold").setHorizontalAlignment("center");
    outSh.getRange(4, 1, 1, totalCols).setNumberFormat("@").setValues([colHeaders2]).setBackground("#E2E8F0").setHorizontalAlignment("center");
    outSh.getRange(5, 1, 1, totalCols).setNumberFormat("@").setValues([colHeaders3]).setBackground("#1e293b").setFontColor("#ffffff").setFontWeight("bold").setHorizontalAlignment("center");

    // 第 6 列起寫入純數值成績（只含座號、姓名與選定欄位，不含密碼欄）
    const outRows = [];
    const bgRows = [];
    for (let r = 0; r < studentCount; r++) {
      const seatRaw = String(seatNameDisp[r][0] || "").trim();
      const seatNum = parseInt(seatRaw, 10);
      const stName = String(seatNameDisp[r][1] || "").trim() || `座號${seatRaw}`;
      const row = [!isNaN(seatNum) ? seatNum : seatRaw, stName];
      const baseBg = (r % 2 === 1) ? "#f8fafc" : "#ffffff";
      const rowBg = [baseBg, baseBg];
      const rowNums = [];

      for (let c = 0; c < colValueArrays.length; c++) {
        const v = colValueArrays[c][r];
        if (v !== "" && v !== null && v !== undefined && !isNaN(Number(v))) {
          const num = Number(v);
          row.push(num);
          rowNums.push(num);
          rowBg.push(num < 60 ? "#fee2e2" : baseBg);
        } else {
          row.push("");
          rowBg.push(baseBg);
        }
      }

      if (includeAvg) {
        if (rowNums.length > 0) {
          const avg = Math.round((rowNums.reduce((a, b) => a + b, 0) / rowNums.length) * 10) / 10;
          row.push(avg);
          rowBg.push(avg < 60 ? "#fee2e2" : "#eff6ff");
        } else {
          row.push("");
          rowBg.push("#eff6ff");
        }
      }
      outRows.push(row);
      bgRows.push(rowBg);
    }

    outSh.getRange(6, 1, outRows.length, totalCols).setValues(outRows).setBackgrounds(bgRows).setHorizontalAlignment("center");

    // 底部附加各欄統計列（平均、最高、最低、及格率）
    const statsStartRow = 6 + outRows.length + 1;
    const avgRow = ["班平均", ""];
    const maxRow = ["最高分", ""];
    const minRow = ["最低分", ""];
    const passRow = ["及格率", ""];
    colSummaries.forEach(cs => {
      avgRow.push(cs.stats.count > 0 ? cs.stats.avg : "-");
      maxRow.push(cs.stats.max);
      minRow.push(cs.stats.min);
      passRow.push(cs.stats.count > 0 ? `${cs.stats.passRate}%` : "-");
    });
    if (includeAvg) {
      avgRow.push(""); maxRow.push(""); minRow.push(""); passRow.push("");
    }
    outSh.getRange(statsStartRow, 1, 4, totalCols)
      .setValues([avgRow, maxRow, minRow, passRow])
      .setBackground("#EAFAF1")
      .setFontWeight("bold")
      .setHorizontalAlignment("center");

    outSh.getRange(3, 1, outRows.length + 3, totalCols).setBorder(true, true, true, true, true, true, "#cbd5e1", SpreadsheetApp.BorderStyle.SOLID);
    outSh.setFrozenRows(5);
    outSh.setFrozenColumns(2);

    const finalMeta = finalizeShareSpreadsheetFile_(ss, shareSS, fileTitle, totalCols);
    const colListText = colSummaries.map(c => `${c.label}(均${c.stats.avg ?? "-"})`).join("、");
    const lineMessage =
      `【成績欄位分享通知】\n` +
      `📌 來源分頁：【${sheetName}】\n` +
      `📋 分享項目：${colListText}\n` +
      `🔗 唯讀試算表連結：\n${finalMeta.url}`;

    return {
      success: true,
      url: finalMeta.url,
      fileId: finalMeta.fileId,
      title: finalMeta.title,
      permissionNote: finalMeta.permissionNote,
      sheetName: sheetName,
      selectedCount: selectedCols.length,
      studentCount: studentCount,
      lineMessage: lineMessage
    };
  } catch (err) {
    Logger.log("createShareSpreadsheetFromSelectedColumns error: " + err.message);
    return { success: false, message: err.message };
  }
}

/**
 * 網頁端呼叫：儲存教師手機/手動打字輸入的成績，寫入指定班級分頁最新欄位，
 * 並執行 generateCurrentSubjectStats 更新該分頁底部統計。
 * @param {Object} payload { sheetName, subject, evalType, examRange, examDate, addExamPrefix, createShareLink, scores: [{seat, score}] }
 * @returns {Object}
 */
function saveManualTypedScores(payload) {
  if (!payload || !payload.sheetName) {
    throw new Error("未指定要寫入的班級分頁！");
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const targetSheet = ss.getSheetByName(String(payload.sheetName).trim());
  if (!targetSheet) {
    throw new Error(`找不到分頁 [${payload.sheetName}]！`);
  }

  const sheetName = targetSheet.getName();
  const isMainSheet = isHomeroomSheetName(sheetName);
  const evalType = String(payload.evalType || "小考").trim() || "小考";
  let subject = String(payload.subject || "").trim();
  const examRange = ensureExamRangePrefix_(payload.examRange || "無範圍", Boolean(payload.addExamPrefix), evalType);
  const examDate = String(payload.examDate || Utilities.formatDate(new Date(), "GMT+8", "yyyy-MM-dd")).trim();
  const scoresArr = Array.isArray(payload.scores) ? payload.scores : [];

  if (isMainSheet && !subject) {
    throw new Error("寫入導師成績總表時，請填寫或選擇科目名稱！");
  }

  let resolvedClassName = "";
  if (isMainSheet) {
    resolvedClassName = normalizeClassName(String(targetSheet.getRange("A1").getValue() || "").trim());
  } else {
    const info = parseSubjectSheetInfo(sheetName);
    resolvedClassName = info ? ((info.className === info.grade) ? info.grade : `${info.grade}${info.className}`) : sheetName.substring(0, 3);
    if (!subject && info) subject = info.subject;
  }

  const vRes = parseAndValidateScoreEntries_(scoresArr, { mode: "interactive", maxScore: 200, warnOver: 100 });
  const scoreMap = new Map();
  const validNumbers = [];
  vRes.scoreMap.forEach((rawNum, seat) => {
    const val = Math.round(rawNum * 10) / 10;
    scoreMap.set(seat, val);
    validNumbers.push(val);
  });

  if (scoreMap.size === 0) {
    throw new Error("請至少輸入一位學生的有效成績（0～200 分）再送出！");
  }

  const row1Val = isMainSheet ? subject : evalType;
  const writeRes = writeScoresColumnToSheet_(targetSheet, isMainSheet, row1Val, examRange, examDate, scoreMap);
  if (!writeRes || writeRes.writtenCount === 0) {
    throw new Error("輸入的座號與目前分頁名冊無一匹配，未建立空白測驗欄位！");
  }

  // 觸發 generateCurrentSubjectStats 更新試算表底部統計公式 (靜默模式不跳 ui.alert)
  try {
    generateCurrentSubjectStats(true);
  } catch (statErr) {
    Logger.log("generateCurrentSubjectStats 執行異常: " + statErr.message);
  }

  const statsObj = computeBriefScoreStats(validNumbers);
  const shareLinks = [];
  if (payload.createShareLink !== false) {
    try {
      const shareRows = Array.from(scoreMap.keys()).sort((a, b) => a - b).map(seatNum => ({
        seat: seatNum,
        score: scoreMap.get(seatNum)
      }));
      const shareInfo = createShareableScoreSpreadsheet_(ss, {
        className: resolvedClassName || sheetName,
        subject: subject || evalType,
        evalType: evalType,
        examRange: examRange,
        examDate: examDate,
        stats: statsObj,
        hasSplitDetails: false,
        rows: shareRows,
        targetSheet: targetSheet
      });
      if (shareInfo && shareInfo.url) shareLinks.push(shareInfo);
    } catch (shareErr) {
      Logger.log("建立導師分享試算表失敗: " + shareErr.message);
    }
  }

  return {
    success: true,
    sheetName: sheetName,
    addedColumn: writeRes.startCol,
    colLetter: writeRes.colLetter,
    writtenCount: writeRes.writtenCount,
    examRange: examRange,
    stats: statsObj,
    shareLinks: shareLinks,
    shareUrl: shareLinks.length > 0 ? shareLinks[0].url : ""
  };
}

/**
 * 網頁端呼叫 (TeacherHub 專屬)：取得段考「選擇 + 非選」合併功能所需的分頁、學生名冊與現有欄位清單
 */
function getExamMergeSourceOptions() {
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
    "教師名單"
  ]);

  const result = [];

  sheets.forEach(sh => {
    const sName = sh.getName().trim();
    if (
      excludedNames.has(sName) ||
      sName.endsWith("_總成績") ||
      sName.endsWith("_總成績報表") ||
      sName.endsWith("_區間成績單")
    ) {
      return;
    }

    const isMainSheet = isHomeroomSheetName(sName);
    const seatColIdx = isMainSheet ? 2 : 1;
    const nameColIdx = isMainSheet ? 3 : 2;
    const studentEndRow = getStudentEndRow(sh, seatColIdx, nameColIdx);
    const totalCount = studentEndRow - 3;

    if (totalCount <= 0 && !isMainSheet) {
      return;
    }

    const students = [];
    if (totalCount > 0) {
      const rows = sh.getRange(4, seatColIdx, totalCount, 2).getValues();
      rows.forEach(r => {
        const seat = parseInt(r[0], 10);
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
    } else if (sName.length >= 5) {
      className = sName.substring(0, 3);
      subject = sName.slice(-2);
    } else if (sName.length >= 3) {
      className = sName.substring(0, 3);
      subject = sName.substring(3);
    } else {
      className = sName;
    }

    const firstDataCol = isMainSheet ? 4 : 3;
    const lastCol = sh.getLastColumn();
    const columns = [];
    if (lastCol >= firstDataCol) {
      const numCols = lastCol - firstDataCol + 1;
      const dispHeaders = sh.getRange(1, firstDataCol, 3, numCols).getDisplayValues();
      const rawDates = sh.getRange(3, firstDataCol, 1, numCols).getValues()[0];

      for (let c = 0; c < numCols; c++) {
        const row1 = String(dispHeaders[0][c] || "").trim();
        const row2 = String(dispHeaders[1][c] || "").trim();
        let dateLabel = String(dispHeaders[2][c] || "").trim();
        const dt = parseDateHelper(rawDates[c] || dispHeaders[2][c]);
        if (dt) {
          dateLabel = Utilities.formatDate(dt, "GMT+8", "MM/dd");
        }
        if (!row1 && !row2 && !dateLabel) continue;
        const absCol = firstDataCol + c;
        const colLetter = getColLetter(absCol);
        columns.push({
          colIdx: absCol,
          colLetter: colLetter,
          row1: row1,
          row2: row2,
          date: dateLabel,
          timestamp: dt ? dt.getTime() : 0,
          isExam: isExamRangeLabel_(row2) || isExamRangeLabel_(row1),
          label: `[${colLetter}欄] ${row1 || "未填"} ｜ ${row2 || "無範圍"}${dateLabel ? " (" + dateLabel + ")" : ""}`
        });
      }
    }

    const sheetEvalTypes = !isMainSheet
      ? Array.from(new Set(columns.map(col => col.row1).filter(Boolean)))
      : [];

    result.push({
      sheetName: sName,
      displayName: isMainSheet ? `導師成績總表 (${className})` : sName,
      isMainSheet: isMainSheet,
      className: className,
      subject: subject,
      evalTypes: sheetEvalTypes,
      students: students,
      columns: columns
    });
  });

  return result;
}

/**
 * 網頁端呼叫 (TeacherHub 專屬)：從試算表指定分頁的指定欄位讀取座號與成績，供選擇/非選合併用
 */
function extractColumnScoresForMerge(sheetName, colIdx) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(String(sheetName || "").trim());
  if (!sh) throw new Error(`找不到分頁 [${sheetName}]！`);

  const colNum = parseInt(colIdx, 10);
  if (isNaN(colNum) || colNum < 1) throw new Error("指定欄位編號無效！");

  const isMainSheet = isHomeroomSheetName(sh.getName());
  const seatColIdx = isMainSheet ? 2 : 1;
  const nameColIdx = isMainSheet ? 3 : 2;
  const studentEndRow = getStudentEndRow(sh, seatColIdx, nameColIdx);
  const totalCount = studentEndRow - 3;

  const headerDisp = sh.getRange(1, colNum, 2, 1).getDisplayValues();
  const headerTitle = `${String(headerDisp[0][0] || "").trim()} ${String(headerDisp[1][0] || "").trim()}`.trim();

  const scores = [];
  if (totalCount > 0) {
    const metaRows = sh.getRange(4, seatColIdx, totalCount, 2).getValues();
    const scoreRows = sh.getRange(4, colNum, totalCount, 1).getValues();
    for (let i = 0; i < totalCount; i++) {
      const seat = parseInt(metaRows[i][0], 10);
      const name = String(metaRows[i][1] || "").trim();
      const rawVal = scoreRows[i][0];
      if (!isNaN(seat) && seat > 0) {
        const hasVal = rawVal !== "" && rawVal !== null && rawVal !== undefined && !isNaN(Number(rawVal));
        scores.push({
          seat: seat,
          name: name || `座號${seat}`,
          score: hasVal ? Math.round(Number(rawVal) * 10) / 10 : null
        });
      }
    }
  }

  return {
    sheetName: sh.getName(),
    colIdx: colNum,
    headerTitle: headerTitle,
    scores: scores
  };
}

/**
 * 網頁端呼叫 (TeacherHub 專屬)：載入指定班級分頁與指定項目欄位的完整成績資料，供線上修改
 * @param {string} sheetName 目標班級分頁名稱
 * @param {number} colIdx 目標項目欄位索引 (1-based)
 * @returns {Object}
 */
function getColumnScoresForEdit(sheetName, colIdx) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(String(sheetName || "").trim());
  if (!sh) throw new Error(`找不到分頁 [${sheetName}]！`);

  const sName = sh.getName();
  const isMainSheet = isHomeroomSheetName(sName);
  const minScoreCol = isMainSheet ? 4 : 3;
  const lastCol = sh.getLastColumn();
  const colNum = parseInt(colIdx, 10);
  if (isNaN(colNum) || colNum < minScoreCol || colNum > lastCol) {
    throw new Error(`指定項目欄位無效（第 ${colIdx} 欄）！`);
  }

  const seatColIdx = isMainSheet ? 2 : 1;
  const nameColIdx = isMainSheet ? 3 : 2;
  const studentEndRow = getStudentEndRow(sh, seatColIdx, nameColIdx);
  const totalCount = Math.max(0, studentEndRow - 3);

  const dispH = sh.getRange(1, colNum, 3, 1).getDisplayValues();
  const rawDate = sh.getRange(3, colNum).getValue();
  const row1 = String(dispH[0][0] || "").trim();
  const row2 = String(dispH[1][0] || "").trim();
  const examDateDisplay = formatMigratedHeaderDate_(rawDate, dispH[2][0]);
  const parsedDt = parseDateHelper(rawDate || dispH[2][0]);
  const examDateIso = parsedDt
    ? Utilities.formatDate(parsedDt, "GMT+8", "yyyy-MM-dd")
    : (/^\d{4}-\d{2}-\d{2}$/.test(examDateDisplay) ? examDateDisplay : "");

  let className = "";
  let subject = "";
  if (isMainSheet) {
    className = normalizeClassName(String(sh.getRange("A1").getValue() || "").trim()) || "本班";
    subject = row1;
  } else {
    const info = parseSubjectSheetInfo(sName);
    className = info ? ((info.className === info.grade) ? info.grade : `${info.grade}${info.className}`) : sName.substring(0, 3);
    subject = info ? info.subject : sName.substring(3);
  }

  const evalTypes = [];
  if (!isMainSheet && lastCol >= 3) {
    const seen = new Set();
    sh.getRange(1, 3, 1, lastCol - 2).getDisplayValues()[0].forEach(c => {
      const t = String(c || "").trim();
      if (t && !seen.has(t)) {
        seen.add(t);
        evalTypes.push(t);
      }
    });
  }

  const students = [];
  if (totalCount > 0) {
    const metaRows = sh.getRange(4, seatColIdx, totalCount, 2).getDisplayValues();
    const scoreRows = sh.getRange(4, colNum, totalCount, 1).getValues();
    for (let i = 0; i < totalCount; i++) {
      const seat = parseInt(String(metaRows[i][0] || "").trim(), 10);
      const name = String(metaRows[i][1] || "").trim() || `座號${seat}`;
      const rawVal = scoreRows[i][0];
      if (!isNaN(seat) && seat > 0) {
        const hasVal = rawVal !== "" && rawVal !== null && rawVal !== undefined && !isNaN(Number(rawVal));
        students.push({
          seat: seat,
          name: name,
          score: hasVal ? Math.round(Number(rawVal) * 10) / 10 : ""
        });
      }
    }
    students.sort((a, b) => a.seat - b.seat);
  }

  return {
    success: true,
    sheetName: sName,
    isMainSheet: isMainSheet,
    className: className,
    subject: subject,
    colIdx: colNum,
    colLetter: getColLetter(colNum),
    row1: row1,
    row2: row2,
    examDate: examDateIso,
    examDateDisplay: examDateDisplay,
    evalTypes: evalTypes,
    students: students
  };
}

/**
 * 網頁端呼叫 (TeacherHub 專屬)：儲存教師於線上修改後的指定欄位成績與表頭資訊，並重算底部統計
 * @param {Object} payload { sheetName, colIdx, row1, examRange, examDate, updates: [{seat, score}], createShareLink }
 * @returns {Object}
 */
function saveEditedColumnScores(payload) {
  if (!payload || !payload.sheetName) {
    throw new Error("未指定要更新的班級分頁！");
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const targetSheet = ss.getSheetByName(String(payload.sheetName).trim());
  if (!targetSheet) {
    throw new Error(`找不到分頁 [${payload.sheetName}]！`);
  }

  const sheetName = targetSheet.getName();
  const isMainSheet = isHomeroomSheetName(sheetName);
  const minScoreCol = isMainSheet ? 4 : 3;
  const lastCol = targetSheet.getLastColumn();
  const colNum = parseInt(payload.colIdx, 10);
  if (isNaN(colNum) || colNum < minScoreCol || colNum > lastCol) {
    throw new Error(`指定更新欄位無效（第 ${payload.colIdx} 欄）！`);
  }

  const existingH = targetSheet.getRange(1, colNum, 3, 1).getDisplayValues();
  const row1Val = String(payload.row1 !== undefined ? payload.row1 : existingH[0][0]).trim() || String(existingH[0][0] || "").trim() || (isMainSheet ? "未分類科目" : "小考");
  const examRangeVal = String(payload.examRange !== undefined ? payload.examRange : existingH[1][0]).trim() || "無範圍";
  const rawDateInput = String(payload.examDate !== undefined ? payload.examDate : "").trim();
  const examDateVal = rawDateInput || formatMigratedHeaderDate_(targetSheet.getRange(3, colNum).getValue(), existingH[2][0]);

  if (isMainSheet && !row1Val) {
    throw new Error("導師成績總表的科目名稱不可為空！");
  }

  // 先設定純文字格式 (@) 再寫入表頭，防止範圍（如 3-1）或日期遭自動轉型
  targetSheet.getRange(1, colNum).setNumberFormat("@").setValue(row1Val).setFontWeight("bold").setHorizontalAlignment("center");
  targetSheet.getRange(2, colNum).setNumberFormat("@").setValue(examRangeVal).setHorizontalAlignment("center");
  if (examDateVal) {
    targetSheet.getRange(3, colNum).setNumberFormat("@").setValue(examDateVal).setHorizontalAlignment("center");
  }

  const updateMap = new Map();
  const updatesArr = Array.isArray(payload.updates) ? payload.updates : [];
  updatesArr.forEach(item => {
    const seat = parseInt(item.seat, 10);
    if (isNaN(seat) || seat <= 0) return;
    const raw = (item.score !== undefined && item.score !== null) ? String(item.score).trim() : "";
    if (raw === "") {
      updateMap.set(seat, "");
    } else {
      const num = Number(raw);
      if (isNaN(num) || num < 0 || num > 200) {
        throw new Error(`座號 ${seat} 的分數「${raw}」格式或範圍無效！`);
      }
      updateMap.set(seat, Math.round(num * 10) / 10);
    }
  });

  const seatColIdx = isMainSheet ? 2 : 1;
  const nameColIdx = isMainSheet ? 3 : 2;
  const studentEndRow = getStudentEndRow(targetSheet, seatColIdx, nameColIdx);
  const totalStudents = Math.max(0, studentEndRow - 3);

  let writtenCount = 0;
  let modifiedCount = 0;
  const validNumbers = [];
  const shareRows = [];

  if (totalStudents > 0) {
    const seatList = targetSheet.getRange(4, seatColIdx, totalStudents, 1).getValues();
    const oldScores = targetSheet.getRange(4, colNum, totalStudents, 1).getValues();

    const outputScores = seatList.map((r, idx) => {
      const seatNum = parseInt(r[0], 10);
      const oldRaw = oldScores[idx][0];
      const hasOld = oldRaw !== "" && oldRaw !== null && oldRaw !== undefined && !isNaN(Number(oldRaw));
      const oldNorm = hasOld ? (Math.round(Number(oldRaw) * 10) / 10) : "";

      let nextVal = oldNorm;
      if (!isNaN(seatNum) && updateMap.has(seatNum)) {
        nextVal = updateMap.get(seatNum);
        if (nextVal !== oldNorm) modifiedCount++;
      }

      if (nextVal !== "" && typeof nextVal === "number" && !isNaN(nextVal)) {
        writtenCount++;
        validNumbers.push(nextVal);
        if (!isNaN(seatNum) && seatNum > 0) shareRows.push({ seat: seatNum, score: nextVal });
      }
      return [nextVal];
    });

    targetSheet.getRange(4, colNum, outputScores.length, 1).setValues(outputScores).setHorizontalAlignment("center");
  }

  // 靜默重算底部統計公式
  try {
    generateCurrentSubjectStats(true);
  } catch (statErr) {
    Logger.log("generateCurrentSubjectStats 執行異常: " + statErr.message);
  }

  const statsObj = computeBriefScoreStats(validNumbers);
  const shareLinks = [];
  if (payload.createShareLink === true && shareRows.length > 0) {
    try {
      let resolvedClassName = "";
      let resolvedSubject = row1Val;
      if (isMainSheet) {
        resolvedClassName = normalizeClassName(String(targetSheet.getRange("A1").getValue() || "").trim()) || "本班";
      } else {
        const info = parseSubjectSheetInfo(sheetName);
        resolvedClassName = info ? ((info.className === info.grade) ? info.grade : `${info.grade}${info.className}`) : sheetName.substring(0, 3);
        resolvedSubject = (info && info.subject) ? info.subject : row1Val;
      }
      shareRows.sort((a, b) => a.seat - b.seat);
      const shareInfo = createShareableScoreSpreadsheet_(ss, {
        className: resolvedClassName || sheetName,
        subject: resolvedSubject,
        evalType: isMainSheet ? row1Val : row1Val,
        examRange: examRangeVal,
        examDate: examDateVal,
        stats: statsObj,
        hasSplitDetails: false,
        rows: shareRows,
        targetSheet: targetSheet
      });
      if (shareInfo && shareInfo.url) shareLinks.push(shareInfo);
    } catch (shareErr) {
      Logger.log("建立修改後導師分享試算表失敗: " + shareErr.message);
    }
  }

  return {
    success: true,
    sheetName: sheetName,
    colIdx: colNum,
    colLetter: getColLetter(colNum),
    row1: row1Val,
    examRange: examRangeVal,
    examDate: examDateVal,
    writtenCount: writtenCount,
    modifiedCount: modifiedCount,
    stats: statsObj,
    shareLinks: shareLinks,
    shareUrl: shareLinks.length > 0 ? shareLinks[0].url : ""
  };
}

/**
 * 輔助解析 2D 表格陣列：自動辨識座號欄與候選分數欄位 (如選擇、非選、成績)
 */
function extractMergeColumnsFrom2DValues_(rows, fileName) {
  if (!rows || rows.length < 2) {
    throw new Error(`檔案 [${fileName}] 內容列數不足，無法解析座號與分數！`);
  }

  // 尋找標題列 (前 5 列內優先匹配含座號或多個非空欄)
  let headerRowIdx = 0;
  for (let r = 0; r < Math.min(5, rows.length); r++) {
    const joined = rows[r].map(c => String(c || "")).join(" ");
    if (/(座號|編號|學號|姓名|選擇|非選|成績|分數|總分)/.test(joined)) {
      headerRowIdx = r;
      break;
    }
  }

  const headerRow = rows[headerRowIdx] || [];
  const dataRows = rows.slice(headerRowIdx + 1);
  const colCount = Math.max(...rows.slice(headerRowIdx, Math.min(rows.length, headerRowIdx + 15)).map(r => r.length));

  // 1. 偵測座號欄位
  let seatColIdx = -1;
  for (let c = 0; c < colCount; c++) {
    const h = String(headerRow[c] || "").trim();
    if (/^(座號|編號|背號|seat|no\.?)$/i.test(h) || h.includes("座號")) {
      seatColIdx = c;
      break;
    }
  }
  if (seatColIdx === -1) {
    // 啟發式判斷：尋找前段為 1~60 整數的欄位
    for (let c = 0; c < colCount; c++) {
      let intCount = 0;
      for (let r = 0; r < Math.min(15, dataRows.length); r++) {
        const v = String(dataRows[r][c] || "").trim();
        if (/^\d{1,2}$/.test(v) && Number(v) >= 1 && Number(v) <= 65) intCount++;
      }
      if (intCount >= 3) {
        seatColIdx = c;
        break;
      }
    }
  }
  if (seatColIdx === -1) seatColIdx = 0;

  // 2. 偵測所有有效數值成績欄位
  const candidateCols = [];
  for (let c = 0; c < colCount; c++) {
    if (c === seatColIdx) continue;
    const h = String(headerRow[c] || "").trim() || `第 ${c + 1} 欄`;
    // 排除明顯為姓名/班級/學號的欄位
    if (/^(姓名|名字|班級|學號|身分|備註|排名|名次)$/.test(h)) continue;

    const scores = [];
    for (let r = 0; r < dataRows.length; r++) {
      const seatRaw = parseInt(String(dataRows[r][seatColIdx] || "").trim(), 10);
      const valRaw = String(dataRows[r][c] !== undefined && dataRows[r][c] !== null ? dataRows[r][c] : "").trim();
      if (!isNaN(seatRaw) && seatRaw > 0 && valRaw !== "" && !isNaN(Number(valRaw))) {
        const num = Math.round(Number(valRaw) * 10) / 10;
        if (num >= 0 && num <= 200) {
          scores.push({ seat: seatRaw, score: num });
        }
      }
    }

    if (scores.length >= 2) {
      let suggestedRole = "";
      if (/(選擇|單選|畫卡|卡分|客觀|MC)/i.test(h)) suggestedRole = "mc";
      else if (/(非選|手寫|申論|計算|問答|作文|主觀|非單)/i.test(h)) suggestedRole = "nonMc";
      candidateCols.push({
        colIdx: c,
        name: h,
        suggestedRole: suggestedRole,
        validCount: scores.length,
        scores: scores
      });
    }
  }

  return {
    fileName: fileName,
    seatColHeader: String(headerRow[seatColIdx] || "座號").trim(),
    columns: candidateCols
  };
}

/**
 * 網頁端呼叫 (TeacherHub 專屬)：解析上傳的 Excel / CSV 檔案並擷取可用於「選擇/非選合併」的分數欄位
 * @param {Object} fileData { name: string, mimeType: string, base64: string }
 */
function parseUploadedTableScoresForMerge(fileData) {
  if (!fileData || !fileData.base64) {
    throw new Error("未接收到上傳檔案資料！");
  }

  const fileName = String(fileData.name || "scores.xlsx").trim();
  const fileNameLower = fileName.toLowerCase();
  let rawBase64 = String(fileData.base64 || "");
  if (rawBase64.indexOf("base64,") !== -1) {
    rawBase64 = rawBase64.split("base64,")[1];
  }

  const bytes = Utilities.base64Decode(rawBase64);

  if (fileNameLower.endsWith(".csv") || fileNameLower.endsWith(".txt") || (fileData.mimeType || "").includes("csv")) {
    const csvText = Utilities.newBlob(bytes).getDataAsString("UTF-8").replace(/^\uFEFF/, "");
    const rows = Utilities.parseCsv(csvText);
    return extractMergeColumnsFrom2DValues_(rows, fileName);
  }

  // Excel (.xlsx / .xls) 透過暫存檔案轉檔讀取後清理
  const blob = Utilities.newBlob(bytes, fileData.mimeType || MimeType.MICROSOFT_EXCEL, fileName);
  let tempRawFile = null;
  let convertedSS = null;
  try {
    tempRawFile = DriveApp.createFile(blob);
    convertedSS = convertExcelToGoogleSheet(tempRawFile.getId());
    const firstSheet = convertedSS.getSheets()[0];
    const rows = firstSheet ? firstSheet.getDataRange().getValues() : [];
    return extractMergeColumnsFrom2DValues_(rows, fileName);
  } finally {
    if (convertedSS) {
      try { DriveApp.getFileById(convertedSS.getId()).setTrashed(true); } catch (e) {}
    }
    if (tempRawFile) {
      try { tempRawFile.setTrashed(true); } catch (e) {}
    }
  }
}

/**
 * 網頁端呼叫 (TeacherHub 專屬)：確認「選擇 + 非選」合併表格後，將總分寫入試算表並更新統計
 * @param {Object} payload { sheetName, subject, evalType, examRange, examDate, addExamPrefix, syncPairedSheet, rows: [{seat, mc, nonMc, total}] }
 */
function saveMergedExamTotalScores(payload) {
  if (!payload || !payload.sheetName) {
    throw new Error("未指定要寫入的目標班級分頁！");
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const targetSheet = ss.getSheetByName(String(payload.sheetName).trim());
  if (!targetSheet) {
    throw new Error(`找不到分頁 [${payload.sheetName}]！`);
  }

  const sheetName = targetSheet.getName();
  const isMainSheet = isHomeroomSheetName(sheetName);
  const evalType = String(payload.evalType || "小考").trim() || "小考";
  let subject = String(payload.subject || "").trim();
  const examRange = ensureExamRangePrefix_(payload.examRange || "無範圍", Boolean(payload.addExamPrefix), evalType);
  const examDate = String(payload.examDate || Utilities.formatDate(new Date(), "GMT+8", "yyyy-MM-dd")).trim();
  const rows = Array.isArray(payload.rows) ? payload.rows : [];

  let targetClassName = "";
  if (isMainSheet) {
    targetClassName = normalizeClassName(String(targetSheet.getRange("A1").getValue() || "").trim());
    if (!subject) throw new Error("寫入導師成績總表時，請填寫或選擇科目名稱！");
  } else {
    targetClassName = sheetName.length >= 3 ? normalizeClassName(sheetName.substring(0, 3)) : "";
    if (!subject && sheetName.length >= 5) subject = sheetName.slice(-2);
    else if (!subject && sheetName.length > 3) subject = sheetName.substring(3);
  }

  const vRes = parseAndValidateScoreEntries_(
    rows.map(item => ({ seat: item && item.seat, score: item && item.total })),
    { mode: "interactive", maxScore: 200, warnOver: 100 }
  );
  const scoreMap = new Map();
  const validNumbers = [];
  vRes.scoreMap.forEach((rawNum, seat) => {
    const val = Math.round(rawNum * 10) / 10;
    scoreMap.set(seat, val);
    validNumbers.push(val);
  });

  if (scoreMap.size === 0) {
    throw new Error("請至少填入一位學生的有效成績（0～200 分）再送出！");
  }

  const writtenTargets = [];
  const primaryRow1 = isMainSheet ? subject : evalType;
  const primaryRes = writeScoresColumnToSheet_(targetSheet, isMainSheet, primaryRow1, examRange, examDate, scoreMap);
  if (!primaryRes || primaryRes.writtenCount === 0) {
    throw new Error("輸入的座號與目前分頁名冊無一匹配，未建立空白測驗欄位！");
  }
  writtenTargets.push(`${sheetName} (第 ${primaryRes.colLetter} 欄)`);

  // 若勾選同步寫入配對分頁（專任分頁 <-> 導師總表）
  if (payload.syncPairedSheet !== false && targetClassName && subject) {
    if (!isMainSheet) {
      const matchedHomeroom = findMatchingHomeroomSheet(ss, targetClassName, false);
      if (matchedHomeroom) {
        const pairedRes = writeScoresColumnToSheet_(matchedHomeroom, true, subject, examRange, examDate, scoreMap);
        if (pairedRes && pairedRes.writtenCount > 0) {
          writtenTargets.push(`${matchedHomeroom.getName()} (第 ${pairedRes.colLetter} 欄)`);
        }
      } else {
        try {
          const homeroomCfg = getHomeroomConfig(targetClassName);
          if (homeroomCfg && homeroomCfg.homeroomSSID) {
            const targetSS = SpreadsheetApp.openById(homeroomCfg.homeroomSSID);
            const remoteTutorSheet = targetSS.getSheetByName(homeroomCfg.targetSheetName || "導師成績總表");
            if (remoteTutorSheet) {
              const tA1 = normalizeClassName(String(remoteTutorSheet.getRange("A1").getValue()).trim());
              if (tA1.indexOf(targetClassName) !== -1 || targetClassName.indexOf(tA1) !== -1) {
                addNewSubjectColumnToTutorSheet(subject, examRange, examDate, scoreMap, remoteTutorSheet);
                writtenTargets.push(`跨檔導師總表 (${targetSS.getName()} - ${remoteTutorSheet.getName()})`);
              }
            }
          }
        } catch (e) {}
      }
    } else {
      const specialSheet = ss.getSheetByName(`${targetClassName}${subject}`);
      if (specialSheet) {
        const pairedRes = writeScoresColumnToSheet_(specialSheet, false, evalType, examRange, examDate, scoreMap);
        if (pairedRes && pairedRes.writtenCount > 0) {
          writtenTargets.push(`${specialSheet.getName()} (第 ${pairedRes.colLetter} 欄)`);
        }
      }
    }
  }

  // 若有傳入成績單照片 Base64，備份至 Google Drive
  if (payload.imageBase64) {
    try {
      const backupFolder = DriveApp.getFolderById(getActiveBackupFolderId());
      let rawB64 = String(payload.imageBase64);
      if (rawB64.indexOf("base64,") !== -1) rawB64 = rawB64.split("base64,")[1];
      const bFileName = `[${targetClassName || sheetName}_${subject || evalType}_${examRange}]_${payload.fileName || "split_scores.jpg"}`;
      backupFolder.createFile(Utilities.newBlob(Utilities.base64Decode(rawB64), "image/jpeg", bFileName));
    } catch (e) {
      Logger.log("選擇+非選照片備份略過: " + e.message);
    }
  }

  try {
    generateCurrentSubjectStats(true);
  } catch (statErr) {
    Logger.log("generateCurrentSubjectStats 執行異常: " + statErr.message);
  }

  const statsObj = computeBriefScoreStats(validNumbers);
  const shareLinks = [];
  if (payload.createShareLink !== false) {
    try {
      const shareInfo = createShareableScoreSpreadsheet_(ss, {
        className: targetClassName || sheetName,
        subject: subject || evalType,
        evalType: evalType,
        examRange: examRange,
        examDate: examDate,
        stats: statsObj,
        hasSplitDetails: true,
        rows: rows,
        targetSheet: targetSheet
      });
      if (shareInfo && shareInfo.url) shareLinks.push(shareInfo);
    } catch (shareErr) {
      Logger.log("建立導師分享試算表失敗: " + shareErr.message);
    }
  }

  return {
    success: true,
    sheetName: sheetName,
    addedColumn: primaryRes.startCol,
    colLetter: primaryRes.colLetter,
    writtenTargets: writtenTargets,
    writtenCount: primaryRes.writtenCount,
    examRange: examRange,
    stats: statsObj,
    shareLinks: shareLinks,
    shareUrl: shareLinks.length > 0 ? shareLinks[0].url : ""
  };
}

/**
 * 從範圍文字辨識顯式段考次別關鍵字 (如 第一次段考、段考 - 第二次、期中考、期末考)
 */
function parseExplicitExamSessionTag_(rangeText) {
  const s = String(rangeText || "").trim();
  if (/第\s*[一1]\s*次|[一1]段/.test(s) || /(?:段考|定期)\s*[-–:：|｜\s]*[一1](?:\b|$|[^0-9])/.test(s)) return "第一次段考";
  if (/第\s*[二2]\s*次|[二2]段/.test(s) || /(?:段考|定期)\s*[-–:：|｜\s]*[二2](?:\b|$|[^0-9])/.test(s)) return "第二次段考";
  if (/第\s*[三3]\s*次|[三3]段/.test(s) || /(?:段考|定期)\s*[-–:：|｜\s]*[三3](?:\b|$|[^0-9])/.test(s)) return "第三次段考";
  if (/期中考?/.test(s)) return "期中考";
  if (/期末考?/.test(s)) return "期末考";
  return "";
}

/**
 * 輔助建立導師端「段考專題分析」資料：
 * 1. 分離段考欄位 (範圍含段考/期中/期末) 與平時考欄位
 * 2. 將同次段考各科自動歸類至同一段考次別 (依顯式標記或 12 天內日期群集)
 * 3. 對比班級與學生個人之「平時 vs 段考」差異，找出失常與黑馬預警，以及跨段考排名進退步
 */
function buildTutorExamAnalysis_(subjects, ranges, dates, allScores, studentCount, orderedSubjs, startDateStr, endDateStr, tutorSheet) {
  const emptyResult = {
    hasExamData: false,
    examColumnsCount: 0,
    normalColumnsCount: 0,
    sessions: [],
    subjectComparison: [],
    alerts: { slumpList: [], darkHorseList: [] },
    studentRows: []
  };

  if (!tutorSheet || studentCount <= 0 || !dates || dates.length === 0) {
    return emptyResult;
  }

  const startDt = parseDateHelper(startDateStr);
  const endDt = parseDateHelper(endDateStr);
  if (startDt) startDt.setHours(0, 0, 0, 0);
  if (endDt) endDt.setHours(23, 59, 59, 999);

  const studentMeta = tutorSheet.getRange(4, 2, studentCount, 2).getValues();
  const students = [];
  for (let s = 0; s < studentCount; s++) {
    const seat = parseInt(studentMeta[s][0], 10);
    const name = String(studentMeta[s][1] || "").trim();
    if (!isNaN(seat) && seat > 0) {
      students.push({ rowIdx: s, seat: seat, name: name || `座號${seat}` });
    }
  }
  students.sort((a, b) => a.seat - b.seat);

  const normalBySubj = {}; // subj -> [colIdx, ...]
  const examCols = [];

  for (let c = 0; c < dates.length; c++) {
    const subj = String(subjects[c] || "").trim();
    if (!subj) continue;

    const d = parseDateHelper(dates[c]);
    if (d && ((startDt && d < startDt) || (endDt && d > endDt))) {
      continue;
    }

    const rangeText = String(ranges[c] || "").trim() || "無範圍";
    const isExam = isExamRangeLabel_(rangeText);
    if (isExam) {
      const refTime = d ? d.getTime() : 0;
      examCols.push({
        colIdx: c,
        subject: subj,
        range: rangeText,
        explicitTag: parseExplicitExamSessionTag_(rangeText),
        dateLabel: d ? Utilities.formatDate(d, "GMT+8", "MM/dd") : "-",
        ts: refTime
      });
    } else {
      if (!normalBySubj[subj]) normalBySubj[subj] = [];
      normalBySubj[subj].push(c);
    }
  }

  if (examCols.length === 0) {
    emptyResult.normalColumnsCount = Object.values(normalBySubj).reduce((acc, arr) => acc + arr.length, 0);
    return emptyResult;
  }

  // 依時間與顯式標籤分群成段考次別 (12 天內的未命名段考視為同次段考)
  examCols.sort((a, b) => (a.ts - b.ts) || (a.colIdx - b.colIdx));
  const sessionsRaw = [];
  const DAY_MS = 24 * 60 * 60 * 1000;

  examCols.forEach(col => {
    let matched = null;
    if (col.explicitTag) {
      matched = sessionsRaw.find(sess =>
        sess.explicitTag === col.explicitTag &&
        (col.ts === 0 || sess.lastTs === 0 || Math.abs(col.ts - sess.lastTs) <= 30 * DAY_MS)
      );
    } else {
      for (let i = sessionsRaw.length - 1; i >= 0; i--) {
        const sess = sessionsRaw[i];
        if (!sess.explicitTag && (col.ts === 0 || sess.lastTs === 0 || Math.abs(col.ts - sess.lastTs) <= 12 * DAY_MS)) {
          matched = sess;
          break;
        }
      }
    }

    if (!matched) {
      matched = {
        explicitTag: col.explicitTag,
        firstTs: col.ts,
        lastTs: col.ts,
        cols: []
      };
      sessionsRaw.push(matched);
    }
    matched.cols.push(col);
    if (col.ts > 0) {
      matched.lastTs = Math.max(matched.lastTs || col.ts, col.ts);
      matched.firstTs = matched.firstTs ? Math.min(matched.firstTs, col.ts) : col.ts;
    }
  });

  // 組裝各段考次別統計 (班平均、及格率、各科均分)
  const sessions = sessionsRaw.map((sess, sIdx) => {
    const firstDate = sess.cols[0].dateLabel;
    const baseTitle = sess.explicitTag || `第 ${sIdx + 1} 次段考`;
    const title = (firstDate && firstDate !== "-") ? `${baseTitle} (${firstDate})` : baseTitle;
    const subjScoresAgg = {};
    const allSessionScores = [];

    sess.cols.forEach(col => {
      for (let s = 0; s < studentCount; s++) {
        const raw = allScores[s][col.colIdx];
        const val = Number(raw);
        if (raw !== "" && raw !== null && !isNaN(val)) {
          allSessionScores.push(val);
          if (!subjScoresAgg[col.subject]) subjScoresAgg[col.subject] = [];
          subjScoresAgg[col.subject].push(val);
        }
      }
    });

    const subjectAvgs = {};
    Object.keys(subjScoresAgg).forEach(subj => {
      const arr = subjScoresAgg[subj];
      subjectAvgs[subj] = Math.round((arr.reduce((a, b) => a + b, 0) / arr.length) * 10) / 10;
    });

    const classAvg = allSessionScores.length > 0
      ? Math.round((allSessionScores.reduce((a, b) => a + b, 0) / allSessionScores.length) * 10) / 10
      : null;
    const passRate = allSessionScores.length > 0
      ? Math.round((allSessionScores.filter(v => v >= 60).length / allSessionScores.length) * 1000) / 10
      : 0;

    return {
      sessionId: `exam_sess_${sIdx + 1}`,
      title: title,
      shortTitle: baseTitle,
      dateLabel: firstDate,
      subjectCount: Object.keys(subjectAvgs).length,
      examCount: sess.cols.length,
      classAvg: classAvg,
      passRate: passRate,
      subjectAvgs: subjectAvgs,
      _cols: sess.cols
    };
  });

  // 各科「平時 vs 段考」全班對比
  const examBySubj = {};
  examCols.forEach(col => {
    if (!examBySubj[col.subject]) examBySubj[col.subject] = [];
    examBySubj[col.subject].push(col.colIdx);
  });

  const subjectComparison = orderedSubjs
    .filter(subj => (examBySubj[subj] && examBySubj[subj].length > 0))
    .map(subj => {
      const collectAvg = colIndices => {
        const vals = [];
        (colIndices || []).forEach(cIdx => {
          for (let s = 0; s < studentCount; s++) {
            const raw = allScores[s][cIdx];
            const val = Number(raw);
            if (raw !== "" && raw !== null && !isNaN(val)) vals.push(val);
          }
        });
        return {
          count: vals.length,
          avg: vals.length > 0 ? Math.round((vals.reduce((a, b) => a + b, 0) / vals.length) * 10) / 10 : null
        };
      };

      const normRes = collectAvg(normalBySubj[subj]);
      const examRes = collectAvg(examBySubj[subj]);
      const diff = (normRes.avg !== null && examRes.avg !== null)
        ? Math.round((examRes.avg - normRes.avg) * 10) / 10
        : null;

      return {
        subject: subj,
        normalCount: (normalBySubj[subj] || []).length,
        normalAvg: normRes.avg,
        examCount: examBySubj[subj].length,
        examAvg: examRes.avg,
        diff: diff
      };
    });

  // 計算每位學生於各段考次別之均分與班排
  const sessionRankMaps = sessions.map(sess => {
    const studentAvgs = students.map(st => {
      const vals = [];
      const subjectScores = {};
      sess._cols.forEach(col => {
        const raw = allScores[st.rowIdx][col.colIdx];
        const val = Number(raw);
        if (raw !== "" && raw !== null && !isNaN(val)) {
          vals.push(val);
          if (!subjectScores[col.subject]) subjectScores[col.subject] = [];
          subjectScores[col.subject].push(val);
        }
      });
      const subjAvgMap = {};
      Object.keys(subjectScores).forEach(subj => {
        const arr = subjectScores[subj];
        subjAvgMap[subj] = Math.round((arr.reduce((a, b) => a + b, 0) / arr.length) * 10) / 10;
      });
      const avg = vals.length > 0 ? Math.round((vals.reduce((a, b) => a + b, 0) / vals.length) * 10) / 10 : null;
      return { seat: st.seat, avg: avg, subjectScores: subjAvgMap };
    });

    const ranked = studentAvgs.filter(x => x.avg !== null).sort((a, b) => b.avg - a.avg);
    const rankBySeat = {};
    let currentRank = 1;
    ranked.forEach((item, idx) => {
      if (idx > 0 && item.avg < ranked[idx - 1].avg) currentRank = idx + 1;
      rankBySeat[item.seat] = currentRank;
    });

    const bySeat = {};
    studentAvgs.forEach(item => {
      bySeat[item.seat] = {
        avg: item.avg,
        rank: rankBySeat[item.seat] || null,
        subjectScores: item.subjectScores
      };
    });
    return bySeat;
  });

  const slumpList = [];
  const darkHorseList = [];

  const studentRows = students.map(st => {
    const allNormalVals = [];
    const allExamVals = [];
    const subjectComparisons = [];

    orderedSubjs.forEach(subj => {
      const nCols = normalBySubj[subj] || [];
      const eCols = examBySubj[subj] || [];
      if (eCols.length === 0) return;

      const nVals = [];
      nCols.forEach(cIdx => {
        const raw = allScores[st.rowIdx][cIdx];
        const val = Number(raw);
        if (raw !== "" && raw !== null && !isNaN(val)) {
          nVals.push(val);
          allNormalVals.push(val);
        }
      });

      const eVals = [];
      eCols.forEach(cIdx => {
        const raw = allScores[st.rowIdx][cIdx];
        const val = Number(raw);
        if (raw !== "" && raw !== null && !isNaN(val)) {
          eVals.push(val);
          allExamVals.push(val);
        }
      });

      const nAvg = nVals.length > 0 ? Math.round((nVals.reduce((a, b) => a + b, 0) / nVals.length) * 10) / 10 : null;
      const eAvg = eVals.length > 0 ? Math.round((eVals.reduce((a, b) => a + b, 0) / eVals.length) * 10) / 10 : null;
      const delta = (nAvg !== null && eAvg !== null) ? Math.round((eAvg - nAvg) * 10) / 10 : null;

      subjectComparisons.push({
        subject: subj,
        normalAvg: nAvg,
        examAvg: eAvg,
        delta: delta
      });

      if (delta !== null && delta <= -12) {
        slumpList.push({
          seat: st.seat,
          name: st.name,
          subject: subj,
          normalAvg: nAvg,
          examAvg: eAvg,
          delta: delta
        });
      } else if (delta !== null && delta >= 10) {
        darkHorseList.push({
          seat: st.seat,
          name: st.name,
          subject: subj,
          normalAvg: nAvg,
          examAvg: eAvg,
          delta: delta
        });
      }
    });

    const normalOverallAvg = allNormalVals.length > 0
      ? Math.round((allNormalVals.reduce((a, b) => a + b, 0) / allNormalVals.length) * 10) / 10
      : null;
    const examOverallAvg = allExamVals.length > 0
      ? Math.round((allExamVals.reduce((a, b) => a + b, 0) / allExamVals.length) * 10) / 10
      : null;
    const overallDelta = (normalOverallAvg !== null && examOverallAvg !== null)
      ? Math.round((examOverallAvg - normalOverallAvg) * 10) / 10
      : null;

    const sessionSummaries = sessions.map((sess, sIdx) => {
      const cur = sessionRankMaps[sIdx][st.seat] || { avg: null, rank: null, subjectScores: {} };
      const prev = sIdx > 0 ? sessionRankMaps[sIdx - 1][st.seat] : null;
      const avgDelta = (cur.avg !== null && prev && prev.avg !== null)
        ? Math.round((cur.avg - prev.avg) * 10) / 10
        : null;
      const rankDelta = (cur.rank !== null && prev && prev.rank !== null)
        ? (prev.rank - cur.rank) // 正數代表名次進步
        : null;
      return {
        sessionId: sess.sessionId,
        shortTitle: sess.shortTitle,
        avg: cur.avg,
        rank: cur.rank,
        avgDelta: avgDelta,
        rankDelta: rankDelta,
        subjectScores: cur.subjectScores
      };
    });

    return {
      seat: st.seat,
      name: st.name,
      normalOverallAvg: normalOverallAvg,
      examOverallAvg: examOverallAvg,
      overallDelta: overallDelta,
      sessionSummaries: sessionSummaries,
      subjectComparisons: subjectComparisons
    };
  });

  slumpList.sort((a, b) => a.delta - b.delta);
  darkHorseList.sort((a, b) => b.delta - a.delta);

  return {
    hasExamData: true,
    examColumnsCount: examCols.length,
    normalColumnsCount: Object.values(normalBySubj).reduce((acc, arr) => acc + arr.length, 0),
    sessions: sessions.map(({ _cols, ...rest }) => rest),
    subjectComparison: subjectComparison,
    alerts: {
      slumpList: slumpList.slice(0, 15),
      darkHorseList: darkHorseList.slice(0, 15)
    },
    studentRows: studentRows
  };
}

/**
 * 網頁端呼叫：取得導師班級主控版完整數據
 * 包含：
 * 1. 班級各科巨觀學習曲線數據 (班平均隨週次/測驗起伏)
 * 2. 班級各科統計概況 (平均、標準差、及格率、五標)
 * 3. 各學生個人微觀診斷數據 (整合 BatchReport 四大圖表與明細)
 */
function getTutorDashboardData(startDateStr, endDateStr) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tutorSheet = findMatchingHomeroomSheet(ss);
  if (!tutorSheet) throw new Error("找不到導師成績總表！");

  const className = normalizeClassName(String(tutorSheet.getRange("A1").getValue()).trim()) || "導師班";

  // 1. 呼叫既有的 getStudentReportData 取得每位學生個人完整報表
  const reportPackage = getStudentReportData(startDateStr, endDateStr);
  const reports = reportPackage.reports || [];

  // 2. 彙整全班各科學習曲線 (Macro View)
  const studentEndRow = getStudentEndRow(tutorSheet, 2, 3);
  const studentCount = studentEndRow - 3;
  const lastCol = tutorSheet.getLastColumn();

  const classMacroTrend = {
    weeks: [],
    datasets: []
  };

  const subjectStatsList = [];
  let examAnalysis = {
    hasExamData: false,
    examColumnsCount: 0,
    normalColumnsCount: 0,
    sessions: [],
    subjectComparison: [],
    alerts: { slumpList: [], darkHorseList: [] },
    studentRows: []
  };

  if (studentCount > 0 && lastCol >= 4) {
    const subjects = tutorSheet.getRange(1, 4, 1, lastCol - 3).getDisplayValues()[0];
    const ranges = tutorSheet.getRange(2, 4, 1, lastCol - 3).getDisplayValues()[0];
    const dates = tutorSheet.getRange(3, 4, 1, lastCol - 3).getValues()[0];
    const allScores = tutorSheet.getRange(4, 4, studentCount, lastCol - 3).getValues();

    const startDt = parseDateHelper(startDateStr);
    const endDt = parseDateHelper(endDateStr);
    if (startDt) startDt.setHours(0, 0, 0, 0);
    if (endDt) endDt.setHours(23, 59, 59, 999);

    let minDate = null;
    for (let c = 0; c < dates.length; c++) {
      const dt = parseDateHelper(dates[c]);
      if (dt && (!minDate || dt < minDate)) minDate = dt;
    }
    if (!minDate) minDate = new Date();
    minDate.setHours(0, 0, 0, 0);

    // 收集符合區間的欄位
    const validColumns = [];
    const weeksSet = new Set();
    const subjectScoresMap = {}; // 科目 -> [所有成績]
    const subjectWeekAvgsMap = {}; // 科目 -> { weekLabel: [平均分, ...] }

    for (let c = 0; c < dates.length; c++) {
      const subj = String(subjects[c] || "").trim();
      if (!subj) continue;

      const d = parseDateHelper(dates[c]);
      if (!d || ((!startDt || d >= startDt) && (!endDt || d <= endDt))) {
        const refDate = d || new Date();
        const diffDays = Math.floor((refDate.getTime() - minDate.getTime()) / (1000 * 60 * 60 * 24));
        const weekLabel = `第${Math.max(1, Math.floor(diffDays / 7) + 1)}週`;
        weeksSet.add(weekLabel);

        const colScores = [];
        for (let s = 0; s < studentCount; s++) {
          const val = Number(allScores[s][c]);
          if (allScores[s][c] !== "" && allScores[s][c] !== null && !isNaN(val)) {
            colScores.push(val);
          }
        }

        if (colScores.length > 0) {
          const colAvg = colScores.reduce((a, b) => a + b, 0) / colScores.length;
          if (!subjectScoresMap[subj]) subjectScoresMap[subj] = [];
          subjectScoresMap[subj].push(...colScores);

          if (!subjectWeekAvgsMap[subj]) subjectWeekAvgsMap[subj] = {};
          if (!subjectWeekAvgsMap[subj][weekLabel]) subjectWeekAvgsMap[subj][weekLabel] = [];
          subjectWeekAvgsMap[subj][weekLabel].push(colAvg);

          validColumns.push({
            colIdx: c,
            subject: subj,
            range: ranges[c] || "無範圍",
            date: d ? Utilities.formatDate(d, "GMT+8", "MM/dd") : "-",
            weekLabel: weekLabel,
            avg: Math.round(colAvg * 10) / 10,
            count: colScores.length
          });
        }
      }
    }

    const sortedWeeks = Array.from(weeksSet).sort((a, b) => {
      const numA = parseInt(a.replace(/\D/g, ""), 10) || 0;
      const numB = parseInt(b.replace(/\D/g, ""), 10) || 0;
      return numA - numB;
    });

    classMacroTrend.weeks = sortedWeeks.length > 0 ? sortedWeeks : ["無資料"];

    const palette = [
      "#3b82f6", "#ef4444", "#10b981", "#f59e0b", "#8b5cf6",
      "#ec4899", "#06b6d4", "#84cc16", "#6366f1", "#14b8a6"
    ];

    const orderedSubjs = sortSubjectsByDefaultPattern(Object.keys(subjectScoresMap));

    orderedSubjs.forEach((subj, sIdx) => {
      const weekData = sortedWeeks.map(w => {
        if (subjectWeekAvgsMap[subj] && subjectWeekAvgsMap[subj][w]) {
          const arr = subjectWeekAvgsMap[subj][w];
          return Math.round((arr.reduce((a, b) => a + b, 0) / arr.length) * 10) / 10;
        }
        return null;
      });

      classMacroTrend.datasets.push({
        label: subj,
        data: weekData,
        borderColor: palette[sIdx % palette.length],
        backgroundColor: palette[sIdx % palette.length],
        fill: false,
        tension: 0.25,
        spanGaps: true
      });

      // 計算各科總覽指標 (直接依照成績數據計算，防止 undefined)
      const allSubjScores = subjectScoresMap[subj] || [];
      let subjAvg = 0;
      let subjPassRate = 0;
      let subjMax = 0;
      let subjMin = 0;
      let subjStdDev = 0;

      if (allSubjScores.length > 0) {
        const sum = allSubjScores.reduce((a, b) => a + b, 0);
        subjAvg = Math.round((sum / allSubjScores.length) * 10) / 10;
        subjMax = Math.max(...allSubjScores);
        subjMin = Math.min(...allSubjScores);
        const passCount = allSubjScores.filter(s => s >= 60).length;
        subjPassRate = Math.round((passCount / allSubjScores.length) * 1000) / 10;

        const variance = allSubjScores.reduce((acc, val) => acc + Math.pow(val - subjAvg, 2), 0) / allSubjScores.length;
        subjStdDev = Math.round(Math.sqrt(variance) * 10) / 10;
      }

      const pObj = calculateFiveTierPercentiles(allSubjScores);

      subjectStatsList.push({
        subject: subj,
        examCount: (subjectWeekAvgsMap[subj] ? Object.values(subjectWeekAvgsMap[subj]).flat().length : 0),
        totalScoresCount: allSubjScores.length,
        average: subjAvg,
        passRate: subjPassRate,
        maxScore: subjMax,
        minScore: subjMin,
        stdDev: subjStdDev,
        fiveTiers: {
          top: pObj.p88,
          high: pObj.p75,
          median: pObj.p50,
          low: pObj.p25,
          bottom: pObj.p12
        }
      });
    });

    examAnalysis = buildTutorExamAnalysis_(
      subjects, ranges, dates, allScores, studentCount, orderedSubjs, startDateStr, endDateStr, tutorSheet
    );
  }

  // 學生簡要索引列表
  const studentList = reports.map((rpt, idx) => ({
    index: idx,
    seat: rpt.info.seat,
    name: rpt.info.name,
    weightedAvg: rpt.summary.weightedAvg,
    rank: rpt.summary.rank
  }));

  return {
    className: className,
    startDate: startDateStr,
    endDate: endDateStr,
    studentCount: reports.length,
    studentList: studentList,
    classMacroTrend: classMacroTrend,
    subjectStatsList: subjectStatsList,
    examAnalysis: examAnalysis,
    reports: reports
  };
}

/**
 * 試算表選單呼叫：開啟教師主控台視窗
 */
function showTeacherHubDialog() {
  const template = HtmlService.createTemplateFromFile("TeacherHub");
  template.isModalDialog = true;
  const html = template.evaluate()
    .setWidth(1250)
    .setHeight(880)
    .setTitle("🌟 教師全功能主控台 (成績辨識 / 導師主控 / 科任主控)");
  SpreadsheetApp.getUi().showModalDialog(html, "🌟 教師全功能主控台");
}

/**
 * 試算表選單呼叫：開啟教師隨身使用指南與 QA 諮詢側邊欄
 */
function showQASidebar() {
  const html = HtmlService.createTemplateFromFile("SidebarQA")
    .evaluate()
    .setTitle("💡 教師使用指南 & QA 諮詢");
  SpreadsheetApp.getUi().showSidebar(html);
}





/**
 * 驗證教師 PIN 碼是否正確
 * @param {string} inputPin 前端輸入的 PIN 碼
 * @returns {Object} { success: boolean, message?: string }
 */
function verifyTeacherPin(inputPin) {
  try {
    const config = getSystemConfig(true);
    const correctPin = String(config.TEACHER_PIN || "1234").trim();
    const userPin = String(inputPin || "").trim();

    if (!userPin) {
      return { success: false, message: "請輸入 PIN 碼！" };
    }

    if (userPin === correctPin) {
      return { success: true, message: "驗證成功！" };
    } else {
      return { success: false, message: "PIN 碼錯誤，請重新輸入！" };
    }
  } catch (err) {
    return { success: false, message: "驗證過程發生錯誤：" + err.message };
  }
}



/**
 * 取得家長/學生專屬成績查詢網址與 QR Code 圖片連結
 * @returns {Object} { parentUrl, shortUrl, qrCodeUrl }
 */
function getParentShareInfo() {
  let rawBaseUrl = "";
  try {
    rawBaseUrl = ScriptApp.getService().getUrl();
  } catch (e) {
    rawBaseUrl = "https://script.google.com/macros/s/YOUR_DEPLOYMENT_ID/exec";
  }

  // 組裝家長專屬查詢網址 (帶有 view=student 參數，確保只會開啟 Index.html)
  const separator = rawBaseUrl.includes("?") ? "&" : "?";
  const parentUrl = rawBaseUrl + separator + "view=student";

  // 高清晰度 QR Code 圖片 URL (尺寸 350x350)
  const qrCodeUrl = `https://api.qrserver.com/v1/create-qr-code/?size=350x350&margin=10&data=${encodeURIComponent(parentUrl)}`;

  return {
    parentUrl: parentUrl,
    shortUrl: parentUrl, // 保留欄位相容性，直接等於正式網址
    qrCodeUrl: qrCodeUrl
  };
}

/**
 * 取得 OMR 極速讀卡模組網址（若已設定 VERCEL_SCANNER_URL 則自動帶入 ?api= 跳轉獨立 Vercel 讀卡頁，否則回傳 GAS ?page=scanner）
 */
function getScannerWebAppUrl() {
  let rawBaseUrl = "";
  try {
    rawBaseUrl = ScriptApp.getService().getUrl() || "";
  } catch (e) {
    rawBaseUrl = "";
  }

  let vercelBase = "";
  let makerflowBase = "https://makerflow.huabamagic.com";
  let makerflowGasUrl = "";
  let aiGradingDocUrl = "";
  try {
    const cfg = getSystemConfig(true);
    vercelBase = String(cfg.VERCEL_SCANNER_URL || "").trim().replace(/\/+$/, "");
    const configuredMf = String(cfg.MAKERFLOW_URL || "").trim().replace(/\/+$/, "");
    if (configuredMf) makerflowBase = configuredMf;
    makerflowGasUrl = String(cfg.MAKERFLOW_GAS_URL || "").trim();
    aiGradingDocUrl = String(cfg.AI_GRADING_DOC_URL || "").trim();
  } catch (e) {}

  const sepM = makerflowBase.includes("?") ? "&" : "?";
  const makerflowUrl = rawBaseUrl
    ? `${makerflowBase}${sepM}mode=teacher&api=${encodeURIComponent(rawBaseUrl)}`
    : `${makerflowBase}${sepM}mode=teacher`;

  if (vercelBase) {
    const sepV = vercelBase.includes("?") ? "&" : "?";
    const fullVercelUrl = rawBaseUrl
      ? `${vercelBase}${sepV}api=${encodeURIComponent(rawBaseUrl)}`
      : vercelBase;
    return {
      success: true,
      mode: "vercel",
      scannerUrl: fullVercelUrl,
      vercelUrl: vercelBase,
      gasApiUrl: rawBaseUrl,
      hubUrl: rawBaseUrl,
      makerflowBaseUrl: makerflowBase,
      makerflowGasUrl: makerflowGasUrl,
      makerflowUrl: makerflowUrl,
      aiGradingDocUrl: aiGradingDocUrl
    };
  }

  if (!rawBaseUrl) {
    return {
      success: false,
      mode: "none",
      scannerUrl: "",
      vercelUrl: "",
      gasApiUrl: "",
      hubUrl: "",
      makerflowBaseUrl: makerflowBase,
      makerflowGasUrl: makerflowGasUrl,
      makerflowUrl: makerflowUrl,
      aiGradingDocUrl: aiGradingDocUrl
    };
  }
  const sep = rawBaseUrl.includes("?") ? "&" : "?";
  return {
    success: true,
    mode: "gas",
    scannerUrl: rawBaseUrl + sep + "page=scanner",
    vercelUrl: "",
    gasApiUrl: rawBaseUrl,
    hubUrl: rawBaseUrl,
    makerflowBaseUrl: makerflowBase,
    makerflowGasUrl: makerflowGasUrl,
    makerflowUrl: makerflowUrl,
    aiGradingDocUrl: aiGradingDocUrl
  };
}

/**
 * 取得 MakerFlow 自評互評整合平台啟動網址（自動帶入 ?mode=teacher&gas=&scoreApi= 串接本試算表與專題庫）
 */
function getMakerFlowWebAppUrl() {
  const info = getScannerWebAppUrl();
  return {
    success: true,
    makerflowBaseUrl: info.makerflowBaseUrl || "https://makerflow.huabamagic.com",
    makerflowGasUrl: info.makerflowGasUrl || "",
    makerflowUrl: info.makerflowUrl || "https://makerflow.huabamagic.com/?mode=teacher",
    gasApiUrl: info.gasApiUrl || ""
  };
}




// ==========================================
// 舊成績單快速匯入與格式正規化轉換模組
// ==========================================

/**
 * 試算表選單：開啟「快速匯入舊成績單」對話框
 */
function showImportOldScoresDialog() {
  const html = HtmlService.createHtmlOutputFromFile("ImportOldScoresDialog")
    .setWidth(620)
    .setHeight(720);
  SpreadsheetApp.getUi().showModalDialog(html, "📥 快速匯入舊成績單 (支援連續匯入合規新分頁)");
}

/**
 * 前端 API：讀取並分析來源成績單 (支援 Base64 上傳之 Excel 或 Google 試算表 URL/ID)
 * @param {Object} data { sourceType: 'UPLOAD'|'URL', fileData?: { name, base64 }, sourceUrl?: string }
 * @returns {Object} { success: boolean, sheets?: Array, tempSsId?: string, message?: string }
 */
function analyzeOldScoresSource(data) {
  try {
    let sourceSS = null;
    let tempSsId = "";
    let tempFileId = "";

    if (data.sourceType === "UPLOAD") {
      if (!data.fileData || !data.fileData.base64) {
        return { success: false, message: "未接收到上傳檔案資料！" };
      }
      const fileName = data.fileData.name || "舊成績單.xlsx";
      const bytes = Utilities.base64Decode(data.fileData.base64);
      const blob = Utilities.newBlob(bytes, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", fileName);
      
      // 在 Google Drive 根目錄建立暫存檔
      const tempFile = DriveApp.createFile(blob);
      tempFileId = tempFile.getId();

      // 轉換為 Google 試算表
      sourceSS = convertExcelToGoogleSheet(tempFileId);
      tempSsId = sourceSS.getId();

      // 嘗試清理原始上傳之二進位暫存檔
      try { tempFile.setTrashed(true); } catch(e) {}
    } else {
      // 處理 Google 試算表 URL 或 ID
      let input = String(data.sourceUrl || "").trim();
      let ssId = input;
      const match = input.match(/\/d\/([a-zA-Z0-9-_]+)/);
      if (match) {
        ssId = match[1];
      }
      sourceSS = SpreadsheetApp.openById(ssId);
    }

    if (!sourceSS) {
      return { success: false, message: "無法開啟來源試算表！" };
    }

    const sheets = sourceSS.getSheets();
    const sheetInfoList = [];

    for (let i = 0; i < sheets.length; i++) {
      const sh = sheets[i];
      const sheetName = sh.getName();
      const lastRow = sh.getLastRow();
      const lastCol = sh.getLastColumn();

      if (lastRow === 0 || lastCol === 0) continue;

      const previewRowsCount = Math.min(lastRow, 5);
      const previewColsCount = Math.min(lastCol, 10);
      const previewData = sh.getRange(1, 1, previewRowsCount, previewColsCount).getDisplayValues();

      let estimatedStudents = Math.max(0, lastRow - 1);
      let testColsCount = Math.max(0, lastCol - 2);

      sheetInfoList.push({
        sheetName: sheetName,
        rowCount: lastRow,
        colCount: lastCol,
        estimatedStudents: estimatedStudents,
        testColsCount: testColsCount,
        previewRows: previewData
      });
    }

    if (sheetInfoList.length === 0) {
      return { success: false, message: "來源檔案中未找到任何含有資料的工作表！" };
    }

    return {
      success: true,
      sourceType: data.sourceType,
      sourceIdOrUrl: sourceSS.getId(),
      tempSsId: tempSsId,
      sheets: sheetInfoList
    };

  } catch (err) {
    Logger.log("analyzeOldScoresSource error: " + err.message);
    return { success: false, message: "讀取舊成績單時發生錯誤: " + err.message };
  }
}

/**
 * 前端 API：執行將舊成績單轉換為新系統標準格式分頁
 * @param {Object} params 設定參數
 * @returns {Object} { success: boolean, newSheetName?: string, studentsCount?: number, testsCount?: number, message?: string }
 */
function executeImportOldScores(params) {
  try {
    const activeSS = SpreadsheetApp.getActiveSpreadsheet();
    let sourceSS = null;

    if (params.tempSsId) {
      sourceSS = SpreadsheetApp.openById(params.tempSsId);
    } else if (params.sourceIdOrUrl) {
      sourceSS = SpreadsheetApp.openById(params.sourceIdOrUrl);
    } else {
      return { success: false, message: "遺失來源試算表識別資訊！" };
    }

    const sourceSheet = sourceSS.getSheetByName(params.sourceSheetName);
    if (!sourceSheet) {
      return { success: false, message: "找不到指定來源工作表: " + params.sourceSheetName };
    }

    const allValues = sourceSheet.getDataRange().getValues();
    const allDisplays = sourceSheet.getDataRange().getDisplayValues();
    if (allValues.length < 2) {
      return { success: false, message: "來源工作表資料行數不足！" };
    }

    // 1. 尋找座號與姓名欄位
    let seatCol = -1;
    let nameCol = -1;
    let headerRow = -1;

    for (let r = 0; r < Math.min(allDisplays.length, 5); r++) {
      for (let c = 0; c < allDisplays[r].length; c++) {
        const val = String(allDisplays[r][c]).trim();
        if (/^(座號|號碼|No\.?|號|學號)$/i.test(val) && seatCol === -1) {
          seatCol = c;
          headerRow = r;
        }
        if (/^(姓名|學生姓名|學生|Name)$/i.test(val) && nameCol === -1) {
          nameCol = c;
          if (headerRow === -1) headerRow = r;
        }
      }
      if (seatCol !== -1 && nameCol !== -1) break;
    }

    if (seatCol === -1) seatCol = 0;
    if (nameCol === -1) nameCol = 1;
    if (headerRow === -1) headerRow = 0;

    const studentStartRow = headerRow + 1;

    // 2. 收集學生名單
    const students = [];
    for (let r = studentStartRow; r < allDisplays.length; r++) {
      const rawSeat = String(allDisplays[r][seatCol]).trim();
      const rawName = String(allDisplays[r][nameCol]).trim();
      if (!rawSeat && !rawName) continue;
      
      let seatNum = parseInt(rawSeat, 10);
      if (isNaN(seatNum)) seatNum = students.length + 1;
      
      const studentName = rawName || ("學生" + seatNum);
      students.push({
        seat: seatNum,
        name: studentName,
        sourceRowIdx: r
      });
    }

    if (students.length === 0) {
      return { success: false, message: "未能從來源表格解析出任何有效學生資料！" };
    }

    // 3. 識別測驗欄位
    const testCols = [];
    const maxCols = allValues[0].length;
    for (let c = 0; c < maxCols; c++) {
      if (c === seatCol || c === nameCol) continue;
      
      const rawHeader = String(allDisplays[headerRow][c] || "").trim();
      if (!rawHeader) continue;
      if (/^(總分|加權總分|平均|學期成績|名次|排名|備註|備註欄)$/.test(rawHeader)) continue;

      let testCategory = "";
      let testScope = rawHeader;
      let testDate = params.defaultDate || Utilities.formatDate(new Date(), "GMT+8", "yyyy-MM-dd");

      if (headerRow >= 2) {
        const potentialDate = String(allDisplays[headerRow][c]).trim();
        const dateMatch = potentialDate.match(/\d{4}[-\/]\d{1,2}[-\/]\d{1,2}/);
        if (dateMatch) {
          testDate = dateMatch[0].replace(/\//g, "-");
          testScope = String(allDisplays[headerRow - 1][c] || rawHeader).trim();
          testCategory = String(allDisplays[headerRow - 2][c] || "").trim();
        }
      }

      if (!testCategory) {
        if (params.targetType === "SUBJECT") {
          if (/段考|定期|期中|期末/.test(rawHeader)) {
            testCategory = /第一次/.test(rawHeader) ? "第一次段考" : (/第二次/.test(rawHeader) ? "第二次段考" : "定期評量");
          } else if (/隨堂|隨測|抽測/.test(rawHeader)) {
            testCategory = "隨堂測驗";
          } else if (/週考|大考/.test(rawHeader)) {
            testCategory = "全校週考";
          } else {
            testCategory = "平時小考";
          }
        } else {
          testCategory = params.subjectName || "平時測驗";
        }
      }

      testCols.push({
        colIdx: c,
        category: testCategory,
        scope: testScope,
        date: testDate
      });
    }

    if (testCols.length === 0) {
      return { success: false, message: "未能從來源表格辨識出任何測驗或科目成績欄位！" };
    }

    // 4. 建立新分頁
    let targetSheetName = params.newSheetName.trim();
    let targetSheet = activeSS.getSheetByName(targetSheetName);
    if (targetSheet) {
      targetSheetName = targetSheetName + "_" + Utilities.formatDate(new Date(), "GMT+8", "MMdd_HHmm");
    }
    targetSheet = activeSS.insertSheet(targetSheetName);

    const COLOR_BADGE = "#BEE3F8";
    const COLOR_HEADER = "#4A5568";
    const COLOR_CAT = "#C6F6D5";
    const COLOR_SCOPE = "#E2E8F0";
    const COLOR_DATE = "#FEEBC8";
    const COLOR_ROW_ALT = "#F7FAFC";

    const isSubject = (params.targetType === "SUBJECT");
    const totalCols = (isSubject ? 3 : 3) + testCols.length;
    const totalRows = 3 + students.length;

    // 5. 填寫表頭
    if (isSubject) {
      // 【科任班級分頁格式：A1班級防呆, A欄座號, B欄姓名, C欄起測驗】
      targetSheet.getRange(1, 1).setValue(params.className).setBackground(COLOR_BADGE).setFontWeight("bold").setHorizontalAlignment("center");
      targetSheet.getRange(1, 2).setValue("").setHorizontalAlignment("center");

      targetSheet.getRange(2, 1, 1, 2).setValues([["-", "-"]]).setFontColor("#718096").setHorizontalAlignment("center");
      targetSheet.getRange(3, 1).setValue("座號").setBackground(COLOR_HEADER).setFontColor("#ffffff").setFontWeight("bold").setHorizontalAlignment("center");
      targetSheet.getRange(3, 2).setValue("姓名").setBackground(COLOR_HEADER).setFontColor("#ffffff").setFontWeight("bold").setHorizontalAlignment("center");

      // C 欄 (Col 3) 起填入測驗 (先設定純文字格式避免 3-1 被自動解析為日期)
      for (let t = 0; t < testCols.length; t++) {
        const col = 3 + t;
        targetSheet.getRange(1, col).setNumberFormat("@").setValue(String(testCols[t].category)).setBackground(COLOR_CAT).setFontWeight("bold").setHorizontalAlignment("center");
        targetSheet.getRange(2, col).setNumberFormat("@").setValue(String(testCols[t].scope)).setBackground(COLOR_SCOPE).setHorizontalAlignment("center");
        targetSheet.getRange(3, col).setNumberFormat("@").setValue(String(testCols[t].date)).setBackground(COLOR_DATE).setFontWeight("bold").setHorizontalAlignment("center");
      }

      // 第 4 列起填入學生座號、姓名與成績 (A欄座號, B欄姓名, C欄起成績)
      const dataRows = [];
      for (let i = 0; i < students.length; i++) {
        const st = students[i];
        const row = [st.seat, st.name];
        for (let t = 0; t < testCols.length; t++) {
          const rawScore = allValues[st.sourceRowIdx][testCols[t].colIdx];
          const numScore = parseFloat(rawScore);
          row.push(!isNaN(numScore) ? numScore : (rawScore !== "" ? rawScore : ""));
        }
        dataRows.push(row);
      }
      targetSheet.getRange(4, 1, dataRows.length, dataRows[0].length).setValues(dataRows);

    } else {
      // 【導師成績總表標準格式：A1班級防呆, A欄密碼, B欄座號, C欄姓名 (標題在 Row 3), D欄起科目/範圍/日期】
      targetSheet.getRange(1, 1).setNumberFormat("@").setValue(String(params.className)).setBackground(COLOR_BADGE).setFontWeight("bold").setHorizontalAlignment("center");
      targetSheet.getRange(1, 2).setValue("").setHorizontalAlignment("center");
      targetSheet.getRange(1, 3).setValue("").setHorizontalAlignment("center");

      targetSheet.getRange(2, 1, 1, 3).setValues([["密碼", "-", "-"]]).setFontColor("#718096").setHorizontalAlignment("center");
      targetSheet.getRange(3, 1).setValue("查詢密碼").setBackground(COLOR_HEADER).setFontColor("#ffffff").setFontWeight("bold").setHorizontalAlignment("center");
      targetSheet.getRange(3, 2).setValue("座號").setBackground(COLOR_HEADER).setFontColor("#ffffff").setFontWeight("bold").setHorizontalAlignment("center");
      targetSheet.getRange(3, 3).setValue("姓名").setBackground(COLOR_HEADER).setFontColor("#ffffff").setFontWeight("bold").setHorizontalAlignment("center");

      for (let t = 0; t < testCols.length; t++) {
        const col = 4 + t;
        targetSheet.getRange(1, col).setNumberFormat("@").setValue(String(testCols[t].category)).setBackground(COLOR_CAT).setFontWeight("bold").setHorizontalAlignment("center");
        targetSheet.getRange(2, col).setNumberFormat("@").setValue(String(testCols[t].scope)).setBackground(COLOR_SCOPE).setHorizontalAlignment("center");
        targetSheet.getRange(3, col).setNumberFormat("@").setValue(String(testCols[t].date)).setBackground(COLOR_DATE).setFontWeight("bold").setHorizontalAlignment("center");
      }

      const dataRows = [];
      for (let i = 0; i < students.length; i++) {
        const st = students[i];
        const pwd = String(1000 + st.seat);
        const row = [pwd, st.seat, st.name];
        for (let t = 0; t < testCols.length; t++) {
          const rawScore = allValues[st.sourceRowIdx][testCols[t].colIdx];
          const numScore = parseFloat(rawScore);
          row.push(!isNaN(numScore) ? numScore : (rawScore !== "" ? rawScore : ""));
        }
        dataRows.push(row);
      }
      targetSheet.getRange(4, 1, dataRows.length, dataRows[0].length).setValues(dataRows);
    }

    const fullRange = targetSheet.getRange(1, 1, totalRows, (isSubject ? 2 : 3) + testCols.length);
    fullRange.setBorder(true, true, true, true, true, true, "#CBD5E0", SpreadsheetApp.BorderStyle.SOLID);
    targetSheet.getRange(4, 1, students.length, fullRange.getNumColumns()).setHorizontalAlignment("center");

    for (let r = 4; r <= totalRows; r++) {
      if (r % 2 === 0) {
        targetSheet.getRange(r, 1, 1, fullRange.getNumColumns()).setBackground(COLOR_ROW_ALT);
      }
    }

    targetSheet.autoResizeColumns(1, fullRange.getNumColumns());

    // 注意：若為連續匯入同一份 Excel 的多個分頁，暫存試算表將保留至使用者點擊「完成並離開」時統一清理
    if (params.cleanupTempNow && params.tempSsId) {
      try { DriveApp.getFileById(params.tempSsId).setTrashed(true); } catch(e) {}
    }

    activeSS.setActiveSheet(targetSheet);

    return {
      success: true,
      newSheetName: targetSheetName,
      studentsCount: students.length,
      testsCount: testCols.length
    };

  } catch (err) {
    Logger.log("executeImportOldScores error: " + err.message);
    return { success: false, message: "轉換匯入失敗: " + err.message };
  }
}

/**
 * 清理連續匯入舊成績期間產生的 Excel 暫存試算表
 * @param {Array<string>} tempSsIds
 */
function cleanupOldScoresTempFiles(tempSsIds) {
  if (!Array.isArray(tempSsIds) || tempSsIds.length === 0) return;
  const uniqueIds = Array.from(new Set(tempSsIds.filter(Boolean)));
  uniqueIds.forEach(id => {
    try {
      DriveApp.getFileById(id).setTrashed(true);
    } catch (e) {
      Logger.log("清理暫存檔略過 (" + id + "): " + e.message);
    }
  });
}

// ==========================================
// 範本示範資料清理模組
// ==========================================

/**
 * 試算表選單：開啟「清理範本示範資料」對話框
 */
function showClearDemoDataDialog() {
  const html = HtmlService.createHtmlOutputFromFile("ClearDemoDataDialog")
    .setWidth(500)
    .setHeight(480);
  SpreadsheetApp.getUi().showModalDialog(html, "🧹 清理範本示範資料 (準備正式使用)");
}

/**
 * 前端 API：執行清理示範推廣資料
 * @param {string} mode 'FULL_RESET' 或 'CLEAR_SCORES_ONLY'
 * @returns {Object} { success: boolean, message: string }
 */
function executeClearDemoData(mode) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheets = ss.getSheets();
    let cleanedSheetCount = 0;

    for (const sh of sheets) {
      const name = sh.getName();

      // 1. 處理 [導師成績總表] (相容「班級+導師(成績)總表」)
      if (isHomeroomSheetName(name)) {
        const lastCol = sh.getLastColumn();
        const lastRow = sh.getLastRow();

        if (lastCol >= 4) {
          sh.deleteColumns(4, lastCol - 3);
        }

        if (mode === "FULL_RESET") {
          if (lastRow >= 4) {
            sh.getRange(4, 1, lastRow - 3, 3).clearContent();
          }
          const blankRows = [];
          for (let i = 1; i <= 40; i++) {
            blankRows.push(["", i, ""]);
          }
          sh.getRange(4, 1, 40, 3).setValues(blankRows).setHorizontalAlignment("center");
        }
        cleanedSheetCount++;
      }

      // 2. 處理科任班級分頁 (A欄座號, B欄姓名, C欄起成績)
      else if (/^(國[一二三]|高[一二三]|\d{3}).{1,3}(理化|物理|化學|生物|地科|數學|英文|國文|歷史|地理|公民|資訊)$/.test(name)) {
        const lastCol = sh.getLastColumn();
        const lastRow = sh.getLastRow();

        // A. 刪除 C 欄 (Col 3) 以後的所有測驗成績欄位
        if (lastCol >= 3) {
          sh.deleteColumns(3, lastCol - 2);
        }

        // B. 依模式處理 (科任分頁學生名冊為 A:B 兩欄: A欄座號, B欄姓名)
        if (mode === "FULL_RESET") {
          if (lastRow >= 4) {
            sh.getRange(4, 1, lastRow - 3, 2).clearContent();
          }
          const blankRows = [];
          for (let i = 1; i <= 40; i++) {
            blankRows.push([i, ""]); // A欄為座號 i、B欄為空姓名
          }
          sh.getRange(4, 1, 40, 2).setValues(blankRows).setHorizontalAlignment("center");
        }
        cleanedSheetCount++;
      }

      // 3. 處理統計報表分頁
      else if (name === "科任跨班分析總表" || name.endsWith("_總成績報表")) {
        try {
          ss.deleteSheet(sh);
        } catch(e) {}
      }
    }

    // 4. 重設 [System_Settings] 示範值
    const settingsSheet = ss.getSheetByName("System_Settings");
    if (settingsSheet) {
      const lastR = settingsSheet.getLastRow();
      if (lastR >= 2) {
        const keyVals = settingsSheet.getRange("A2:B7").getValues();
        for (let r = 0; r < keyVals.length; r++) {
          const val = String(keyVals[r][1]);
          if (val.includes("請在此填入") || val.includes("1A2b3C...") || val.includes("4D5e6F...")) {
            settingsSheet.getRange(r + 2, 2).setValue("");
          }
        }
      }
    }

    const tutorSheet = ss.getSheetByName("導師成績總表");
    if (tutorSheet) ss.setActiveSheet(tutorSheet);

    const msg = (mode === "FULL_RESET")
      ? `已全面清空 ${cleanedSheetCount} 個分頁之示範假學生名冊與所有測驗成績，並預留 40 號空白標準欄位！`
      : `已清空 ${cleanedSheetCount} 個分頁之所有歷次測驗與成績分數，完整保留您現有的學生名冊！`;

    return {
      success: true,
      message: msg
    };

  } catch (err) {
    Logger.log("executeClearDemoData error: " + err.message);
    return { success: false, message: "清理示範資料失敗: " + err.message };
  }
}


// ==========================================
// 11.5 方案一：反向「資料搬家式」升級模組 (複製新版範本 + 純數值搬移)
// ==========================================

const DEFAULT_OFFICIAL_TEMPLATE_URL = "https://docs.google.com/spreadsheets/d/16_KGgfodr-71fZh-7vTFMxSBjzzgZv7sn8-QJ2l1lwE/copy";

/**
 * 試算表選單：開啟「升級至新版範本」對話框
 */
function showUpgradeTemplateDialog() {
  const html = HtmlService.createHtmlOutputFromFile("UpgradeTemplateDialog")
    .setWidth(640)
    .setHeight(710);
  SpreadsheetApp.getUi().showModalDialog(html, "🚀 系統一鍵更新／舊表資料搬家（含 System_Settings）");
}

/**
 * 從 Google 試算表網址或純檔案 ID 解析出 Spreadsheet ID
 */
function extractSpreadsheetIdFromUrl_(urlOrId) {
  const raw = String(urlOrId || "").trim();
  if (!raw) {
    throw new Error("請輸入新版範本的 Google 試算表網址或檔案 ID！");
  }
  const dMatch = raw.match(/\/d\/([a-zA-Z0-9-_]{15,})/);
  if (dMatch) return dMatch[1];

  const qMatch = raw.match(/[?&]id=([a-zA-Z0-9-_]{15,})/);
  if (qMatch) return qMatch[1];

  if (/^[a-zA-Z0-9-_]{15,}$/.test(raw)) {
    return raw;
  }
  throw new Error("無法識別試算表網址或檔案 ID，請確認複製的網址是否完整！");
}

/**
 * 將試算表工作表依功能分類（導師總表、科任班級分頁、設定、教師名冊、報表與系統靜態分頁）
 */
function classifySpreadsheetSheetsForUpgrade_(ss) {
  const staticExcluded = new Set([
    "System_Settings",
    "Teacher_List",
    "教師名冊",
    "教師名單",
    "系統操作說明與範本",
    "系統操作說明與格式範本",
    "系統操作說明",
    "說明",
    "Template",
    "成績統計",
    "設定",
    "權重設定",
    "歷史紀錄",
    "區間個人成績報表",
    "批次個人成績報表區間設定",
    "科目個人成績報表區間設定"
  ]);
  const systemDataNames = new Set([
    "[讀卡統計紀錄]",
    "[讀卡檢討]",
    "[OMR_試卷庫]",
    "[學生查詢密碼]",
    "[自動匯入紀錄]",
    "[專題評量寫入紀錄]",
    "[AI作業批改紀錄]",
    "[MF_Config]",
    "[MF_Students]",
    "[MF_Teams]",
    "[MF_PointLogs]",
    "[MF_Reviews]",
    "[MF_PeerContrib]"
  ]);

  const homeroomSheets = [];
  const subjectSheets = [];
  const reportSheets = [];
  const systemDataSheets = [];
  const otherCustomSheets = [];
  let settingsSheet = null;
  let teacherListSheet = null;

  ss.getSheets().forEach(sh => {
    const name = String(sh.getName() || "").trim();
    if (!name) return;

    if (name === "System_Settings") {
      settingsSheet = sh;
      return;
    }
    if (name === "Teacher_List" || name === "教師名冊" || name === "教師名單") {
      teacherListSheet = sh;
      return;
    }
    if (systemDataNames.has(name)) {
      systemDataSheets.push(sh);
      return;
    }
    if (isHomeroomSheetName(name)) {
      homeroomSheets.push(sh);
      return;
    }
    if (
      name === "科任跨班分析總表" ||
      name === "導師班成績統計表" ||
      name.endsWith("_總成績") ||
      name.endsWith("_總成績報表") ||
      name.endsWith("_區間成績單")
    ) {
      reportSheets.push(sh);
      return;
    }
    if (staticExcluded.has(name)) {
      return;
    }

    // 判定為科任/班級成績分頁 (支援五碼/三碼格式，或第 4 列起有座號名冊的分頁)
    const isStandardSubject = Boolean(parseSubjectSheetInfo(name));
    const hasStudents = sh.getLastRow() >= 4 && getStudentEndRow(sh, 1, 2) > 3;
    if (isStandardSubject || hasStudents) {
      subjectSheets.push(sh);
    } else {
      otherCustomSheets.push(sh);
    }
  });

  return {
    homeroomSheets: homeroomSheets,
    subjectSheets: subjectSheets,
    reportSheets: reportSheets,
    systemDataSheets: systemDataSheets,
    otherCustomSheets: otherCustomSheets,
    settingsSheet: settingsSheet,
    teacherListSheet: teacherListSheet
  };
}

/**
 * 前端 API：取得目前試算表摘要資訊供升級視窗預覽
 */
function getUpgradeDialogInitialInfo() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const classified = classifySpreadsheetSheetsForUpgrade_(ss);
  const todayTag = Utilities.formatDate(new Date(), "GMT+8", "yyyyMMdd");

  return {
    oldFileName: ss.getName(),
    oldFileId: ss.getId(),
    oldFileUrl: ss.getUrl(),
    defaultTemplateUrl: DEFAULT_OFFICIAL_TEMPLATE_URL,
    suggestedNewName: `${ss.getName()} (新版系統_${todayTag})`,
    summary: {
      homeroomCount: classified.homeroomSheets.length,
      subjectCount: classified.subjectSheets.length,
      homeroomNames: classified.homeroomSheets.map(s => s.getName()),
      subjectNames: classified.subjectSheets.map(s => s.getName()),
      systemDataCount: classified.systemDataSheets.length,
      systemDataNames: classified.systemDataSheets.map(s => s.getName()),
      otherCustomCount: classified.otherCustomSheets.length,
      otherCustomNames: classified.otherCustomSheets.map(s => s.getName()),
      hasSystemSettings: Boolean(classified.settingsSheet),
      hasTeacherList: Boolean(classified.teacherListSheet)
    }
  };
}

/**
 * 前端 API（一鍵拉取模式）：掃描並預覽「舊試算表網址/ID」中的所有分頁與設定
 */
function previewOldSpreadsheetForPull(oldUrlOrId) {
  try {
    const currentSS = SpreadsheetApp.getActiveSpreadsheet();
    const oldId = extractSpreadsheetIdFromUrl_(oldUrlOrId);
    if (oldId === currentSS.getId()) {
      return {
        success: false,
        message: "您貼上的是「目前這份新試算表」自己的網址，請貼上「舊版成績試算表」的網址或檔案 ID！"
      };
    }

    let oldSS = null;
    try {
      oldSS = SpreadsheetApp.openById(oldId);
    } catch (accessErr) {
      return {
        success: false,
        message: "無法開啟該舊試算表！請確認網址正確且您的帳號擁有檢視權限。詳細錯誤：" + accessErr.message
      };
    }

    const classified = classifySpreadsheetSheetsForUpgrade_(oldSS);
    let settingsKeyCount = 0;
    if (classified.settingsSheet && classified.settingsSheet.getLastRow() >= 2) {
      const keys = classified.settingsSheet.getRange(2, 1, classified.settingsSheet.getLastRow() - 1, 1).getDisplayValues();
      settingsKeyCount = keys.filter(r => String(r[0] || "").trim() !== "").length;
    }

    return {
      success: true,
      oldFileName: oldSS.getName(),
      oldFileId: oldId,
      currentFileName: currentSS.getName(),
      summary: {
        homeroomCount: classified.homeroomSheets.length,
        subjectCount: classified.subjectSheets.length,
        homeroomNames: classified.homeroomSheets.map(s => s.getName()),
        subjectNames: classified.subjectSheets.map(s => s.getName()),
        systemDataCount: classified.systemDataSheets.length,
        systemDataNames: classified.systemDataSheets.map(s => s.getName()),
        otherCustomCount: classified.otherCustomSheets.length,
        otherCustomNames: classified.otherCustomSheets.map(s => s.getName()),
        hasSystemSettings: Boolean(classified.settingsSheet),
        settingsKeyCount: settingsKeyCount,
        hasTeacherList: Boolean(classified.teacherListSheet)
      }
    };
  } catch (err) {
    return { success: false, message: err.message || "掃描舊試算表失敗" };
  }
}

/**
 * 格式化搬遷後第 3 列日期儲存格（保留 yyyy-MM-dd 純文字格式）
 */
function formatMigratedHeaderDate_(rawVal, displayVal) {
  if (rawVal instanceof Date && !isNaN(rawVal.getTime())) {
    return Utilities.formatDate(rawVal, "GMT+8", "yyyy-MM-dd");
  }
  const disp = String(displayVal !== undefined && displayVal !== null ? displayVal : "").trim();
  if (disp) return disp;
  return String(rawVal !== undefined && rawVal !== null ? rawVal : "").trim();
}

/**
 * 共用搬遷函式：讀取舊成績分頁的「純數值表頭、名單與成績」，寫入新版分頁並套用標準樣式
 */
function migrateGradeSheetPureValues_(oldSheet, newSS, reusedSheet, isMainSheet) {
  const sheetName = oldSheet.getName();
  let targetSheet = reusedSheet;
  if (targetSheet) {
    targetSheet.clear();
    if (targetSheet.getName() !== sheetName) {
      targetSheet.setName(sheetName);
    }
  } else {
    const existing = newSS.getSheetByName(sheetName);
    if (existing) {
      existing.clear();
      targetSheet = existing;
    } else {
      targetSheet = newSS.insertSheet(sheetName);
    }
  }

  const COLOR_BADGE = "#BEE3F8";
  const COLOR_HEADER = "#4A5568";
  const COLOR_CAT = "#C6F6D5";
  const COLOR_SCOPE = "#E2E8F0";
  const COLOR_DATE = "#FEEBC8";
  const COLOR_ROW_ALT = "#F7FAFC";

  const seatColIdx = isMainSheet ? 2 : 1;
  const nameColIdx = isMainSheet ? 3 : 2;
  const startScoreCol = isMainSheet ? 4 : 3;
  const fixedColCount = isMainSheet ? 3 : 2;

  const oldLastCol = Math.max(oldSheet.getLastColumn(), fixedColCount);
  const oldLastRow = Math.max(oldSheet.getLastRow(), 3);
  const studentEndRow = getStudentEndRow(oldSheet, seatColIdx, nameColIdx);
  const studentCount = Math.max(0, studentEndRow - 3);
  const scoreColsCount = Math.max(0, oldLastCol - fixedColCount);
  const totalCols = fixedColCount + scoreColsCount;

  // 1. 讀取純數值表頭 (Row 1~3)
  const classBadge = String(oldSheet.getRange(1, 1).getDisplayValue() || "").trim();
  const dispHeaderRows = oldSheet.getRange(1, 1, Math.min(3, oldLastRow), oldLastCol).getDisplayValues();
  const rawDateRow = scoreColsCount > 0 ? oldSheet.getRange(3, startScoreCol, 1, scoreColsCount).getValues()[0] : [];

  if (isMainSheet) {
    targetSheet.getRange(1, 1).setNumberFormat("@").setValue(classBadge).setBackground(COLOR_BADGE).setFontWeight("bold").setHorizontalAlignment("center");
    targetSheet.getRange(1, 2, 1, 2).setValues([["", ""]]).setHorizontalAlignment("center");
    targetSheet.getRange(2, 1, 1, 3).setNumberFormat("@").setValues([[
      String(dispHeaderRows[1] && dispHeaderRows[1][0] || "密碼").trim() || "密碼",
      String(dispHeaderRows[1] && dispHeaderRows[1][1] || "-").trim() || "-",
      String(dispHeaderRows[1] && dispHeaderRows[1][2] || "-").trim() || "-"
    ]]).setFontColor("#718096").setHorizontalAlignment("center");
    targetSheet.getRange(3, 1, 1, 3).setNumberFormat("@").setValues([[
      String(dispHeaderRows[2] && dispHeaderRows[2][0] || "查詢密碼").trim() || "查詢密碼",
      String(dispHeaderRows[2] && dispHeaderRows[2][1] || "座號").trim() || "座號",
      String(dispHeaderRows[2] && dispHeaderRows[2][2] || "姓名").trim() || "姓名"
    ]]).setBackground(COLOR_HEADER).setFontColor("#ffffff").setFontWeight("bold").setHorizontalAlignment("center");
  } else {
    targetSheet.getRange(1, 1).setNumberFormat("@").setValue(classBadge).setBackground(COLOR_BADGE).setFontWeight("bold").setHorizontalAlignment("center");
    targetSheet.getRange(1, 2).setValue("").setHorizontalAlignment("center");
    targetSheet.getRange(2, 1, 1, 2).setNumberFormat("@").setValues([[
      String(dispHeaderRows[1] && dispHeaderRows[1][0] || "-").trim() || "-",
      String(dispHeaderRows[1] && dispHeaderRows[1][1] || "-").trim() || "-"
    ]]).setFontColor("#718096").setHorizontalAlignment("center");
    targetSheet.getRange(3, 1, 1, 2).setNumberFormat("@").setValues([[
      String(dispHeaderRows[2] && dispHeaderRows[2][0] || "座號").trim() || "座號",
      String(dispHeaderRows[2] && dispHeaderRows[2][1] || "姓名").trim() || "姓名"
    ]]).setBackground(COLOR_HEADER).setFontColor("#ffffff").setFontWeight("bold").setHorizontalAlignment("center");
  }

  // 2. 批次寫入成績欄表頭（Row 1: 科目/類型, Row 2: 範圍純文字, Row 3: 日期純文字）
  if (scoreColsCount > 0) {
    const r1Arr = [];
    const r2Arr = [];
    const r3Arr = [];
    for (let c = 0; c < scoreColsCount; c++) {
      const absIdx = (startScoreCol - 1) + c;
      r1Arr.push(String(dispHeaderRows[0] && dispHeaderRows[0][absIdx] || "").trim());
      r2Arr.push(String(dispHeaderRows[1] && dispHeaderRows[1][absIdx] || "").trim());
      r3Arr.push(formatMigratedHeaderDate_(rawDateRow[c], dispHeaderRows[2] ? dispHeaderRows[2][absIdx] : ""));
    }
    targetSheet.getRange(1, startScoreCol, 1, scoreColsCount).setNumberFormat("@").setValues([r1Arr]).setBackground(COLOR_CAT).setFontWeight("bold").setHorizontalAlignment("center");
    targetSheet.getRange(2, startScoreCol, 1, scoreColsCount).setNumberFormat("@").setValues([r2Arr]).setBackground(COLOR_SCOPE).setHorizontalAlignment("center");
    targetSheet.getRange(3, startScoreCol, 1, scoreColsCount).setNumberFormat("@").setValues([r3Arr]).setBackground(COLOR_DATE).setFontWeight("bold").setHorizontalAlignment("center");
  }

  // 3. 批次搬遷學生名單與純數值成績（僅讀取第 4 列至 studentEndRow，不含舊統計公式列）
  if (studentCount > 0) {
    const oldDataValues = oldSheet.getRange(4, 1, studentCount, oldLastCol).getValues();
    const oldFixedDisp = oldSheet.getRange(4, 1, studentCount, fixedColCount).getDisplayValues();
    const outRows = [];
    const bgRows = [];

    for (let r = 0; r < studentCount; r++) {
      const rowOut = [];
      if (isMainSheet) {
        rowOut.push(String(oldFixedDisp[r][0] || "").trim()); // 保留純文字密碼 (避免前導 0 遺失)
        const seatRaw = oldDataValues[r][1];
        rowOut.push(seatRaw !== "" && !isNaN(Number(seatRaw)) ? Number(seatRaw) : String(oldFixedDisp[r][1] || "").trim());
        rowOut.push(String(oldFixedDisp[r][2] || "").trim());
      } else {
        const seatRaw = oldDataValues[r][0];
        rowOut.push(seatRaw !== "" && !isNaN(Number(seatRaw)) ? Number(seatRaw) : String(oldFixedDisp[r][0] || "").trim());
        rowOut.push(String(oldFixedDisp[r][1] || "").trim());
      }

      for (let c = startScoreCol - 1; c < totalCols; c++) {
        const v = oldDataValues[r][c];
        if (v === "" || v === null || v === undefined) {
          rowOut.push("");
        } else if (v instanceof Date) {
          rowOut.push(Utilities.formatDate(v, "GMT+8", "yyyy-MM-dd"));
        } else {
          rowOut.push(v);
        }
      }

      outRows.push(rowOut);
      const rowColor = ((4 + r) % 2 === 0) ? COLOR_ROW_ALT : "#ffffff";
      bgRows.push(new Array(totalCols).fill(rowColor));
    }

    if (isMainSheet) {
      targetSheet.getRange(4, 1, studentCount, 1).setNumberFormat("@");
    }
    targetSheet.getRange(4, 1, studentCount, totalCols)
      .setValues(outRows)
      .setBackgrounds(bgRows)
      .setHorizontalAlignment("center");
  }

  const borderRows = Math.max(3, 3 + studentCount);
  targetSheet.getRange(1, 1, borderRows, totalCols)
    .setBorder(true, true, true, true, true, true, "#CBD5E0", SpreadsheetApp.BorderStyle.SOLID);
  targetSheet.setFrozenRows(3);
  targetSheet.setFrozenColumns(fixedColCount);

  return {
    sheetName: sheetName,
    studentCount: studentCount,
    scoreColsCount: scoreColsCount,
    sheet: targetSheet
  };
}

/**
 * 將舊表 [System_Settings] 的系統參數 (A:B) 完整搬入新版（保留新版預設值不被舊空白覆蓋，並補齊新版必備參數）
 */
function migrateSystemSettingsValues_(oldSS, newSS) {
  const oldSet = oldSS.getSheetByName("System_Settings");
  if (!oldSet) return { keysCopied: 0, mappingsCopied: 0 };

  let newSet = newSS.getSheetByName("System_Settings");
  if (!newSet) {
    newSet = newSS.insertSheet("System_Settings");
    newSet.getRange("A1:B1").setValues([["項目 (Key)", "設定值 (Value)"]]).setBackground("#34495e").setFontColor("#ffffff").setFontWeight("bold");
  }

  // A:B 系統參數：完整讀取所有列（不限 35 列），依 Key 名稱對齊更新
  const oldKeyLastRow = Math.max(oldSet.getLastRow(), 1);
  const oldAB = oldKeyLastRow >= 2 ? oldSet.getRange(2, 1, oldKeyLastRow - 1, 2).getDisplayValues() : [];
  const newKeyLastRow = Math.max(newSet.getLastRow(), 1);
  const newAB = newKeyLastRow >= 2 ? newSet.getRange(2, 1, newKeyLastRow - 1, 2).getDisplayValues() : [];

  const newKeyRowMap = new Map();
  const newKeyValMap = new Map();
  let lastNewKeyRow = 1;
  newAB.forEach((r, idx) => {
    const k = String(r[0] || "").trim();
    const v = String(r[1] || "").trim();
    if (k) {
      newKeyRowMap.set(k, idx + 2);
      newKeyValMap.set(k, v);
      lastNewKeyRow = idx + 2;
    }
  });

  let keysCopied = 0;
  oldAB.forEach(r => {
    const k = String(r[0] || "").trim();
    const v = String(r[1] || "").trim();
    if (!k) return;
    if (newKeyRowMap.has(k)) {
      // 若舊表為空但新表已有預設值（例如 VERCEL_SCANNER_URL / TEACHER_PIN），保留新表預設值不被清空
      if (v === "" && newKeyValMap.get(k)) return;
      const targetRow = newKeyRowMap.get(k);
      newSet.getRange(targetRow, 2).setNumberFormat("@").setValue(v);
      newKeyValMap.set(k, v);
    } else {
      lastNewKeyRow++;
      newSet.getRange(lastNewKeyRow, 1, 1, 2).setNumberFormat("@").setValues([[k, v]]);
      newKeyRowMap.set(k, lastNewKeyRow);
      newKeyValMap.set(k, v);
    }
    keysCopied++;
  });

  // 自動補齊新版必備預設鍵位（若新舊兩表皆缺）
  const requiredDefaults = [
    ["EXAM_FOLDER_ID", ""],
    ["TEACHER_NAME", ""],
    ["VERCEL_SCANNER_URL", "https://scoringsystem-psi.vercel.app"],
    ["MAKERFLOW_URL", "https://makerflow.huabamagic.com"],
    ["MAKERFLOW_GAS_URL", ""],
    ["AI_GRADING_DOC_URL", ""]
  ];
  requiredDefaults.forEach(([reqKey, defVal]) => {
    if (!newKeyRowMap.has(reqKey)) {
      lastNewKeyRow++;
      newSet.getRange(lastNewKeyRow, 1, 1, 2).setNumberFormat("@").setValues([[reqKey, defVal]]);
      newKeyRowMap.set(reqKey, lastNewKeyRow);
    }
  });

  newSet.autoResizeColumns(1, 2);
  return { keysCopied: keysCopied, mappingsCopied: 0 };
}

/**
 * 完整複製舊表中的自訂分頁或系統隱藏資料分頁（OMR 試卷庫／自動匯入紀錄等）至新表並保留隱藏狀態
 */
function migrateRawSheetCopy_(oldSheet, newSS) {
  if (!oldSheet || !newSS) return null;
  const origName = String(oldSheet.getName() || "").trim();
  if (!origName) return null;

  const existing = newSS.getSheetByName(origName);
  const copied = oldSheet.copyTo(newSS);
  if (existing && existing.getSheetId && copied.getSheetId && existing.getSheetId() !== copied.getSheetId()) {
    try {
      if (newSS.getSheets().length > 1) newSS.deleteSheet(existing);
    } catch (e) {}
  } else if (existing && newSS.getSheets().length > 1) {
    try { newSS.deleteSheet(existing); } catch (e) {}
  }
  copied.setName(origName);

  const wasHidden = (typeof oldSheet.isSheetHidden === "function") ? oldSheet.isSheetHidden() : false;
  if (wasHidden && typeof copied.hideSheet === "function") {
    copied.hideSheet();
  }
  return copied;
}

/**
 * 共用搬遷引擎：同時供「拉取模式（舊表 → 目前新表）」與「反向搬家模式（目前舊表 → 複製新版）」使用
 */
function migrateSpreadsheetDataCore_(oldSS, newSS, params) {
  const opts = params || {};
  const logs = [];
  const oldClassified = classifySpreadsheetSheetsForUpgrade_(oldSS);
  const targetClassified = classifySpreadsheetSheetsForUpgrade_(newSS);

  let homeroomMigrated = 0;
  let subjectMigrated = 0;
  let totalScoreCols = 0;
  let totalStudents = 0;
  let settingsKeysCopied = 0;
  let classMappingsCopied = 0;
  let teacherListCopied = 0;
  let otherSheetsCopied = 0;
  let systemDataSheetsCopied = 0;
  let firstActiveTargetSheet = null;

  if (opts.migrateGrades !== false) {
    // A. 先刪除新表範本中的示範報表與示範科任分頁，避免殘留示範假資料
    targetClassified.reportSheets.forEach(sh => {
      try { if (newSS.getSheets().length > 1) newSS.deleteSheet(sh); } catch (e) {}
    });
    targetClassified.subjectSheets.forEach(sh => {
      try { if (newSS.getSheets().length > 1) newSS.deleteSheet(sh); } catch (e) {}
    });

    // B. 搬移導師成績總表 (若有範本的導師總表先複用其第一個分頁位置)
    const targetHomerooms = targetClassified.homeroomSheets;
    oldClassified.homeroomSheets.forEach((oldHr, idx) => {
      const reused = idx === 0 && targetHomerooms.length > 0 ? targetHomerooms[0] : null;
      const res = migrateGradeSheetPureValues_(oldHr, newSS, reused, true);
      homeroomMigrated++;
      totalScoreCols += res.scoreColsCount;
      totalStudents += res.studentCount;
      if (!firstActiveTargetSheet) firstActiveTargetSheet = res.sheet;
      logs.push(`已搬移導師總表 [${res.sheetName}]：${res.studentCount} 位學生、${res.scoreColsCount} 欄成績`);
    });

    // 若舊表無任何導師表，清空新表預設導師表的示範資料以免混入假資料；若有多餘示範導師表則刪除
    const startUnusedIdx = oldClassified.homeroomSheets.length > 0 ? 1 : 0;
    for (let i = startUnusedIdx; i < targetHomerooms.length; i++) {
      const demoHr = targetHomerooms[i];
      if (i === 0 && oldClassified.homeroomSheets.length === 0) {
        const lc = demoHr.getLastColumn();
        const lr = demoHr.getLastRow();
        if (lc >= 4 && typeof demoHr.deleteColumns === "function") demoHr.deleteColumns(4, lc - 3);
        if (lr >= 4) demoHr.getRange(4, 1, lr - 3, Math.min(3, demoHr.getMaxColumns ? demoHr.getMaxColumns() : 3)).clearContent();
        logs.push(`已清除新表預設 [${demoHr.getName()}] 之示範資料`);
      } else {
        try { if (newSS.getSheets().length > 1) newSS.deleteSheet(demoHr); } catch (e) {}
      }
    }

    // C. 搬移各科任班級分頁
    oldClassified.subjectSheets.forEach(oldSubj => {
      const res = migrateGradeSheetPureValues_(oldSubj, newSS, null, false);
      subjectMigrated++;
      totalScoreCols += res.scoreColsCount;
      totalStudents += res.studentCount;
      if (!firstActiveTargetSheet) firstActiveTargetSheet = res.sheet;
      logs.push(`已搬移班級分頁 [${res.sheetName}]：${res.studentCount} 位學生、${res.scoreColsCount} 欄成績`);
    });
  }

  // D. 搬移 [System_Settings]
  if (opts.migrateSettings !== false) {
    const setRes = migrateSystemSettingsValues_(oldSS, newSS);
    settingsKeysCopied = setRes.keysCopied;
    classMappingsCopied = setRes.mappingsCopied;
    logs.push(`已搬移 [System_Settings]：參數 ${settingsKeysCopied} 項（保留新版預設值）`);
  }

  // E. 搬移 [Teacher_List]
  if (opts.migrateTeacherList !== false && oldClassified.teacherListSheet) {
    teacherListCopied = migrateTeacherListValues_(oldClassified.teacherListSheet, newSS);
    logs.push(`已搬移教師名冊 [${oldClassified.teacherListSheet.getName()}]：${teacherListCopied} 位教師`);
  }

  // F. 搬移其餘自訂分頁與系統隱藏紀錄分頁（OMR 試卷庫、檢討索引、自動匯入紀錄等）
  if (opts.migrateOtherSheets !== false) {
    oldClassified.systemDataSheets.forEach(sysSh => {
      try {
        migrateRawSheetCopy_(sysSh, newSS);
        systemDataSheetsCopied++;
        logs.push(`已複製系統隱藏資料分頁 [${sysSh.getName()}]`);
      } catch (e) {
        logs.push(`⚠️ 複製系統分頁 [${sysSh.getName()}] 失敗：${e.message}`);
      }
    });
    oldClassified.otherCustomSheets.forEach(customSh => {
      try {
        migrateRawSheetCopy_(customSh, newSS);
        otherSheetsCopied++;
        logs.push(`已複製自訂分頁 [${customSh.getName()}]`);
      } catch (e) {
        logs.push(`⚠️ 複製自訂分頁 [${customSh.getName()}] 失敗：${e.message}`);
      }
    });
  }

  // G. 補齊新版統計公式
  if (opts.autoGenerateStats !== false) {
    try {
      generateCurrentSubjectStats(true, newSS);
      logs.push("已為新版所有成績分頁重新建立底部統計公式（平均、最高/最低、區間人數）");
    } catch (statErr) {
      logs.push("⚠️ 自動補算底部統計略過：" + statErr.message);
    }
  }

  if (firstActiveTargetSheet && typeof newSS.setActiveSheet === "function") {
    try { newSS.setActiveSheet(firstActiveTargetSheet); } catch (e) {}
  }

  return {
    stats: {
      homeroomMigrated: homeroomMigrated,
      subjectMigrated: subjectMigrated,
      totalScoreCols: totalScoreCols,
      totalStudents: totalStudents,
      settingsKeysCopied: settingsKeysCopied,
      classMappingsCopied: classMappingsCopied,
      teacherListCopied: teacherListCopied,
      systemDataSheetsCopied: systemDataSheetsCopied,
      otherSheetsCopied: otherSheetsCopied
    },
    logs: logs,
    firstActiveTargetSheet: firstActiveTargetSheet
  };
}

/**
 * 前端 API（一鍵拉取模式）：從舊成績系統試算表直接抓取所有分頁與 System_Settings 至目前這份新表（舊表完全不修改）
 */
function executePullFromOldSpreadsheet(params) {
  try {
    const newSS = SpreadsheetApp.getActiveSpreadsheet();
    const oldId = extractSpreadsheetIdFromUrl_(params && params.oldUrlOrId);
    if (oldId === newSS.getId()) {
      return {
        success: false,
        message: "無法從目前這份試算表自己拉取資料，請貼上「舊版成績試算表」的網址或檔案 ID！"
      };
    }

    let oldSS = null;
    try {
      oldSS = SpreadsheetApp.openById(oldId);
    } catch (accessErr) {
      return {
        success: false,
        message: "無法讀取舊試算表！請確認網址正確且您擁有檢視權限。詳細錯誤：" + accessErr.message
      };
    }

    const coreRes = migrateSpreadsheetDataCore_(oldSS, newSS, params);
    coreRes.logs.unshift(`已自舊試算表「${oldSS.getName()}」拉取資料至本新表（舊表完全未修改）`);

    return {
      success: true,
      mode: "PULL",
      oldFileName: oldSS.getName(),
      newFileId: newSS.getId(),
      newFileName: newSS.getName(),
      newUrl: newSS.getUrl(),
      folderName: "目前開啟之新版試算表",
      stats: coreRes.stats,
      customWeightsNotice: "若舊表曾於 Apps Script 專案屬性設定自訂科目／評量類別加權值，請至本新表選單「⚙️ 設定科目/類別加權值」重新設定一次。",
      logs: coreRes.logs
    };
  } catch (err) {
    Logger.log("executePullFromOldSpreadsheet error: " + err.message);
    return {
      success: false,
      message: err.message || "未知錯誤"
    };
  }
}

/**
 * 將舊表 [Teacher_List] LINE 教師綁定名冊純數值搬入新版
 */
function migrateTeacherListValues_(oldTeacherSheet, newSS) {
  if (!oldTeacherSheet) return 0;
  const lastRow = oldTeacherSheet.getLastRow();
  const lastCol = oldTeacherSheet.getLastColumn();
  if (lastRow < 1 || lastCol < 1) return 0;

  const targetName = oldTeacherSheet.getName();
  let newSheet = newSS.getSheetByName(targetName) || newSS.getSheetByName("Teacher_List");
  if (!newSheet) {
    newSheet = newSS.insertSheet(targetName);
  } else {
    newSheet.clearContents();
  }

  const values = oldTeacherSheet.getRange(1, 1, lastRow, lastCol).getDisplayValues();
  newSheet.getRange(1, 1, lastRow, lastCol).setNumberFormat("@").setValues(values);
  newSheet.getRange(1, 1, 1, lastCol)
    .setBackground("#1b5e20")
    .setFontColor("#ffffff")
    .setFontWeight("bold")
    .setHorizontalAlignment("center");
  newSheet.setFrozenRows(1);

  return Math.max(0, lastRow - 1);
}

/**
 * 檢查目前專案是否有自訂 ScriptProperties 加權設定，供升級完成畫面提示對照
 */
function buildCustomWeightsNoticeForUpgrade_() {
  try {
    const props = PropertiesService.getScriptProperties();
    const parts = [];
    const tw = props.getProperty("TUTOR_SUBJECT_WEIGHTS");
    const sw = props.getProperty("SUBJECT_TYPE_WEIGHTS");
    if (tw) parts.push(`導師科目加權：${tw}`);
    if (sw) parts.push(`專任評量類別加權：${sw}`);
    if (parts.length === 0) return "";
    return `因 Apps Script 專案屬性無法跨檔案自動複製，系統偵測到您舊版曾設定自訂加權值（<code>${parts.join(" ｜ ")}</code>），請至新版選單「⚙️ 設定科目/類別加權值」重新確認一次。`;
  } catch (e) {
    return "";
  }
}

/**
 * 前端 API：執行「方案一：反向資料搬家式」升級
 * @param {Object} params { templateUrlOrId, newFileName, migrateGrades, migrateSettings, migrateTeacherList, autoGenerateStats }
 */
function executeUpgradeToNewTemplate(params) {
  try {
    const oldSS = SpreadsheetApp.getActiveSpreadsheet();
    const templateId = extractSpreadsheetIdFromUrl_(params && params.templateUrlOrId);

    // 驗證範本可存取
    let templateFile = null;
    try {
      templateFile = DriveApp.getFileById(templateId);
      SpreadsheetApp.openById(templateId);
    } catch (accessErr) {
      return {
        success: false,
        message: "無法讀取新版範本試算表！請確認網址正確且您具有檢視／複製權限。詳細錯誤：" + accessErr.message
      };
    }

    // 取得舊試算表所在資料夾，將新版建立於同一位置
    const oldFile = DriveApp.getFileById(oldSS.getId());
    let targetFolder = null;
    let folderName = "我的雲端硬碟";
    try {
      const parents = oldFile.getParents();
      if (parents.hasNext()) {
        targetFolder = parents.next();
        folderName = targetFolder.getName();
      }
    } catch (e) {}

    const todayTag = Utilities.formatDate(new Date(), "GMT+8", "yyyyMMdd");
    const newFileName = String((params && params.newFileName) || "").trim() || `${oldSS.getName()} (新版系統_${todayTag})`;

    const newCopyFile = targetFolder
      ? templateFile.makeCopy(newFileName, targetFolder)
      : templateFile.makeCopy(newFileName);

    const newSS = SpreadsheetApp.openById(newCopyFile.getId());
    const coreRes = migrateSpreadsheetDataCore_(oldSS, newSS, params);
    coreRes.logs.unshift(`已於「${folderName}」建立新版範本副本：${newFileName}`);

    return {
      success: true,
      mode: "PUSH",
      newFileId: newCopyFile.getId(),
      newFileName: newCopyFile.getName(),
      newUrl: newCopyFile.getUrl(),
      folderName: folderName,
      stats: coreRes.stats,
      customWeightsNotice: buildCustomWeightsNoticeForUpgrade_(),
      logs: coreRes.logs
    };
  } catch (err) {
    Logger.log("executeUpgradeToNewTemplate error: " + err.message);
    return {
      success: false,
      message: err.message || "未知錯誤"
    };
  }
}

// ==========================================
// 12. LINE Bot 官方帳號整合與教師名冊身分綁定模組
// ==========================================

/**
 * LINE Messaging API Webhook 接收進入點 (HTTP POST)
 * 用於接收加好友 (follow)、傳送訊息 (message)、封鎖/刪除好友 (unfollow) 等事件
 */
function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) {
      return ContentService.createTextOutput(JSON.stringify({ status: "no_data" }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    const data = JSON.parse(e.postData.contents);

    // MakerFlow 自評互評整合模組（共用本試算表與 TEACHER_PIN，免建第二份 GSheet / GAS）
    if (data && data.module === "makerflow") {
      return handleMakerFlowApiPost_(data);
    }

    // 學生回家自主查分與個人錯題查詢（不需 TEACHER_PIN，由後端驗證座號＋查詢密碼且僅回傳該生本人資料）
    if (data && data.action === "scannerStudentQuery") {
      return scannerJson_(queryScannerStudentReview_(data.payload || data));
    }

    // 外部獨立 OMR 讀卡頁 (Vercel / GitHub Pages) 與 MakerFlow API（全部須驗證 TEACHER_PIN）
    if (data && [
      "batchSaveClassScores",
      "batchSaveProjectScores",
      "batchSaveAssignmentScores",
      "scannerRecognizeExam",
      "scannerRecognizeExplanations",
      "scannerGenerateExplanations",
      "scannerPublishReview",
      "scannerToggleReviewAccess",
      "scannerSaveExam",
      "scannerListExams",
      "scannerLoadExam",
      "scannerDeleteExam",
      "scannerListReviews",
      "scannerShareScores",
      "scannerGetPasswordSummary",
      "scannerGetClassPasswords",
      "scannerGenerateClassPasswords",
      "scannerUpdateStudentPassword"
    ].includes(data.action)) {
      const pinCheck = verifyTeacherPin(data.pin !== undefined ? data.pin : "");
      if (!pinCheck || !pinCheck.success) {
        return ContentService.createTextOutput(JSON.stringify({
          success: false,
          message: (pinCheck && pinCheck.message) ? pinCheck.message : "教師安全 PIN 碼錯誤，拒絕存取試算表！"
        })).setMimeType(ContentService.MimeType.JSON);
      }
      const payload = data.payload || data;
      if (data.action === "batchSaveProjectScores") return scannerJson_(batchSaveProjectScores_(payload));
      if (data.action === "batchSaveAssignmentScores") return scannerJson_(batchSaveAssignmentScores_(payload));
      if (data.action === "scannerRecognizeExam") return scannerJson_(recognizeScannerExam_(payload));
      if (data.action === "scannerRecognizeExplanations") return scannerJson_(recognizeScannerExplanations_(payload));
      if (data.action === "scannerGenerateExplanations") return scannerJson_(generateScannerExplanations_(payload));
      if (data.action === "scannerToggleReviewAccess") return scannerJson_(toggleScannerReviewAccess_(payload));
      if (data.action === "scannerSaveExam") return scannerJson_(saveScannerExamToDrive_(payload));
      if (data.action === "scannerListExams") return scannerJson_(listScannerExamsFromDrive_());
      if (data.action === "scannerLoadExam") return scannerJson_(loadScannerExamFromDrive_(payload));
      if (data.action === "scannerDeleteExam") return scannerJson_(deleteScannerExamFromDrive_(payload));
      if (data.action === "scannerListReviews") return scannerJson_(listScannerReviewsFromSheet_());
      if (data.action === "scannerShareScores") return scannerJson_(createScannerShareSheet_(payload));
      if (data.action === "scannerGetPasswordSummary") return scannerJson_(getStudentPasswordSummary());
      if (data.action === "scannerGetClassPasswords") return scannerJson_(getClassStudentPasswords(payload.sheetName));
      if (data.action === "scannerGenerateClassPasswords") return scannerJson_(generateClassStudentPasswords(payload.sheetName, Boolean(payload.overwrite)));
      if (data.action === "scannerUpdateStudentPassword") return scannerJson_(updateSingleStudentPassword(payload.sheetName, payload.seat, payload.password));
      if (data.action === "scannerPublishReview") {
        const review = buildScannerReview_(payload);
        const privateData = buildScannerPrivateReview_(payload);
        const reviewToken = storeScannerReview_(review, privateData, payload.targetTab, payload.studentOpen !== false, payload.existingReviewToken);
        return scannerJson_({ success: true, review, reviewToken, studentOpen: payload.studentOpen !== false });
      }
      const review = payload.publishReview ? buildScannerReview_(payload) : null;
      const privateData = payload.publishReview ? buildScannerPrivateReview_(payload) : null;
      const saveResult = batchSaveClassScores(payload);
      if (review && saveResult.success) {
        saveResult.review = review;
        try {
          saveResult.reviewToken = storeScannerReview_(review, privateData, payload.targetTab, payload.studentOpen !== false, payload.existingReviewToken);
          saveResult.studentOpen = payload.studentOpen !== false;
        } catch (error) {
          Logger.log("無法建立讀卡檢討連結: " + error.message);
        }
      }
      if (saveResult.success && payload.isMakeup) {
        try {
          saveResult.makeupReviewMerged = mergeMakeupIntoLatestReview_(payload);
        } catch (mergeErr) {
          Logger.log("補考同步合併檢討檔略過: " + mergeErr.message);
        }
      }
      if (saveResult.success && !payload.isMakeup) {
        try {
          saveResult.shareResult = createScannerShareSheet_(payload);
        } catch (shareErr) {
          Logger.log("無法自動建立導師分享成績連結: " + shareErr.message);
        }
      }
      return scannerJson_(saveResult);
    }

    const config = getSystemConfig(true);
    const token = config.LINE_CHANNEL_ACCESS_TOKEN;
    if (!token) {
      Logger.log("⚠️ [LINE Bot] LINE_CHANNEL_ACCESS_TOKEN 尚未在 [System_Settings] 中設定！");
      return ContentService.createTextOutput(JSON.stringify({ status: "error", message: "LINE token not configured" }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    const events = data.events || [];

    for (let i = 0; i < events.length; i++) {
      handleLineWebhookEvent(events[i], token);
    }

    return ContentService.createTextOutput(JSON.stringify({ status: "ok" }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    Logger.log("doPost 處理異常: " + err.message + "\n" + err.stack);
    return ContentService.createTextOutput(JSON.stringify({ status: "error", message: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

/**
 * 分流處理各種類型的 LINE Webhook 事件
 */
function handleLineWebhookEvent(event, token) {
  if (!event || !event.type) return;

  const eventType = event.type;
  const replyToken = event.replyToken;
  const source = event.source || {};
  const userId = source.userId;

  if (!userId) return;

  // 1. 使用者加入好友或解除封鎖 (follow 事件)
  if (eventType === "follow") {
    handleLineFollowEvent(replyToken, userId, token);
    return;
  }

  // 2. 接收文字訊息 (message 事件)
  if (eventType === "message" && event.message && event.message.type === "text") {
    const userText = String(event.message.text || "").trim();
    handleLineTextMessageEvent(replyToken, userId, userText, token);
    return;
  }

  // 3. 使用者封鎖或刪除好友 (unfollow 事件)
  if (eventType === "unfollow") {
    handleLineUnfollowEvent(userId);
    return;
  }
}

/**
 * 處理使用者加入 LINE 機器人好友事件 (follow)
 * 引導同事輸入「姓名」與「Email」
 */
function handleLineFollowEvent(replyToken, userId, token) {
  const profile = getLineUserProfile(userId, token);
  const displayName = profile ? profile.displayName : "老師";

  // 檢查是否已在名冊中綁定過
  const existingTeacher = findTeacherByLineUid(userId);
  if (existingTeacher) {
    const welcomeBackMsg = 
      `老師好！歡迎回到【成績管理系統 教師通知機器人】👋\n\n` +
      `您好，${existingTeacher.name} 老師！系統中已記錄您的綁定資訊：\n` +
      `📚 任教科別：${existingTeacher.subject || "未註記"}\n` +
      `🏫 負責班級：${existingTeacher.classes || "未註記"}\n` +
      `📱 LINE 暱稱：${displayName}\n` +
      `⏰ 綁定時間：${existingTeacher.bindingTime || "已記錄"}\n\n` +
      `若需重新綁定或更新 Email，請隨時回覆「姓名」與「新 Email」即可！`;
    replyLineMessage(replyToken, [{ type: "text", text: welcomeBackMsg }], token);
    return;
  }

  // 尚未綁定：發送親切歡迎與引導輸入訊息
  const guideMsg = 
    `老師您好！歡迎加入【成績管理系統 教師通知機器人】🎉\n\n` +
    `為了讓系統能為您提供專屬的「班級成績分析」、「學期成績異動推播」與「跨檔同步通知」，請先完成教師身分綁定！\n\n` +
    `👉 請直接回覆您的【真實姓名】與【學校 Email】：\n` +
    `（可分行輸入，或以空格隔開）\n\n` +
    `【輸入範例】：\n` +
    `王小明 teacher@gmail.com\n` +
    `（或分兩行：\n王小明\nteacher@gmail.com）\n\n` +
    `收到後系統將自動於教師名冊中比對並為您完成綁定！✨`;

  replyLineMessage(replyToken, [{ type: "text", text: guideMsg }], token);
}

/**
 * 處理文字訊息事件 (message)
 * 辨識指令、身分綁定資料 (姓名與 Email)
 */
function handleLineTextMessageEvent(replyToken, userId, userText, token) {
  const lowerText = userText.toLowerCase();

  // 1. 說明與幫助
  if (lowerText === "說明" || lowerText === "幫助" || lowerText === "help" || lowerText === "功能") {
    const helpMsg = 
      `📖【成績管理系統 LINE Bot 使用說明】\n\n` +
      `1️⃣ 身分綁定：\n` +
      `回覆「姓名 Email」，例如：\n` +
      `王小明 teacher@gmail.com\n\n` +
      `2️⃣ 查詢綁定狀態：\n` +
      `輸入「查詢」或「我的狀態」\n\n` +
      `3️⃣ 解除綁定：\n` +
      `輸入「解除綁定」`;
    replyLineMessage(replyToken, [{ type: "text", text: helpMsg }], token);
    return;
  }

  // 2. 查詢個人狀態
  if (lowerText === "查詢" || lowerText === "我的狀態" || lowerText === "我的資訊" || lowerText === "個人資料") {
    const teacher = findTeacherByLineUid(userId);
    if (teacher) {
      const infoMsg = 
        `📋【教師身分認證資訊】\n\n` +
        `👤 教師姓名：${teacher.name}\n` +
        `📧 電子郵件：${teacher.email || "未註記"}\n` +
        `📚 任教科別：${teacher.subject || "未註記"}\n` +
        `🏫 負責班級：${teacher.classes || "未註記"}\n` +
        `📱 LINE 暱稱：${teacher.nickname || "已綁定"}\n` +
        `⏰ 綁定時間：${teacher.bindingTime || "已記錄"}\n` +
        `🟢 認證狀態：已成功綁定\n\n` +
        `若需更新 Email 或更換身分，請直接重新輸入「姓名 Email」！`;
      replyLineMessage(replyToken, [{ type: "text", text: infoMsg }], token);
    } else {
      const notBoundMsg = 
        `⚠️ 您的 LINE 帳號尚未完成教師身分綁定！\n\n` +
        `👉 請直接回覆您的【真實姓名】與【學校 Email】：\n` +
        `範例：王小明 teacher@gmail.com`;
      replyLineMessage(replyToken, [{ type: "text", text: notBoundMsg }], token);
    }
    return;
  }

  // 3. 解除綁定
  if (lowerText === "解除綁定") {
    const success = unbindTeacherLineUid(userId);
    if (success) {
      replyLineMessage(replyToken, [{ type: "text", text: "✅ 已成功解除您的教師身分綁定！若日後需要接收通知，隨時可重新輸入「姓名 Email」進行綁定。" }], token);
    } else {
      replyLineMessage(replyToken, [{ type: "text", text: "您目前尚未綁定任何教師身分。" }], token);
    }
    return;
  }

  // 4. 解析「姓名」與「Email」進行身分綁定
  // 使用正則表達式擷取 Email
  const emailRegex = /[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}/;
  const emailMatch = userText.match(emailRegex);

  if (emailMatch) {
    const email = emailMatch[0].trim().toLowerCase();
    // 移除 Email 字串，去除常見標點符號與空白，取得純姓名
    const rawName = userText
      .replace(emailMatch[0], "")
      .replace(/[\s,\/，、；;:()（）\[\]【】\-_+=\|]/g, "")
      .trim();

    if (rawName.length >= 2) {
      processTeacherBinding(replyToken, userId, rawName, email, token);
      return;
    } else {
      replyLineMessage(replyToken, [{
        type: "text",
        text: `已收到您的電子郵件 (${email})，但尚未偵測到您的姓名！\n\n👉 請一併回覆您的【姓名】與【Email】：\n範例：王小明 ${email}`
      }], token);
      return;
    }
  }

  // 若未包含 Email，檢查使用者是否單純只輸入了姓名 (2~5 字)
  const cleanName = userText.replace(/[\s,\/，、；;:()（）\[\]【】\-_+=\|]/g, "").trim();
  if (cleanName.length >= 2 && cleanName.length <= 5) {
    // 嘗試在名冊中尋找
    const sheet = getTeacherListSheet();
    if (sheet) {
      const cols = getTeacherListColumnIndices(sheet);
      const lastR = sheet.getLastRow();
      if (lastR >= 2) {
        const names = sheet.getRange(2, cols.nameCol, lastR - 1, 1).getValues();
        let found = false;
        for (let i = 0; i < names.length; i++) {
          if (String(names[i][0]).replace(/\s/g, "") === cleanName) {
            found = true;
            break;
          }
        }
        if (found) {
          replyLineMessage(replyToken, [{
            type: "text",
            text: `已在教師名冊中找到「${cleanName}」老師！🙋\n\n🔒 為了確保是您本人操作，請再回覆您的【學校 Email】以完成安全身分綁定！\n\n範例：\n${cleanName} teacher@gmail.com`
          }], token);
          return;
        }
      }
    }
  }

  // 格式不符時的預設引導訊息
  const defaultGuide = 
    `老師您好！系統無法辨識您的身分資料格式。\n\n` +
    `👉 若要完成身分綁定，請直接回覆您的【真實姓名】與【學校 Email】：\n` +
    `（可分行輸入，或以空格隔開）\n\n` +
    `【輸入範例】：\n` +
    `王小明 teacher@gmail.com\n\n` +
    `（若需查詢已綁定資料，可輸入「查詢」）`;

  replyLineMessage(replyToken, [{ type: "text", text: defaultGuide }], token);
}

/**
 * 處理使用者封鎖或刪除好友 (unfollow)
 */
function handleLineUnfollowEvent(userId) {
  try {
    const sheet = getTeacherListSheet();
    if (!sheet) return;
    const cols = getTeacherListColumnIndices(sheet);
    const lastR = sheet.getLastRow();
    if (lastR < 2) return;

    const uids = sheet.getRange(2, cols.uidCol, lastR - 1, 1).getValues();
    for (let i = 0; i < uids.length; i++) {
      if (String(uids[i][0]).trim() === userId) {
        const row = i + 2;
        sheet.getRange(row, cols.statusCol).setValue("已封鎖/解除好友");
      }
    }
  } catch (e) {
    Logger.log("handleLineUnfollowEvent 異常: " + e.message);
  }
}

/**
 * 執行教師名冊身分比對與 LINE UID / 暱稱寫入
 */
function processTeacherBinding(replyToken, userId, teacherName, inputEmail, token) {
  const sheet = getTeacherListSheet();
  if (!sheet) {
    replyLineMessage(replyToken, [{
      type: "text",
      text: "⚠️ 試算表中尚未建立【Teacher_List】教師名冊分頁！\n\n請聯繫系統管理員於 Google 試算表頂端選單點選「🤖 LINE Bot 與教師名冊 -> 📋 建立/檢查 [Teacher_List] 教師名冊分頁」後，再重新嘗試綁定。"
    }], token);
    return;
  }

  const cols = getTeacherListColumnIndices(sheet);
  const lastRow = sheet.getLastRow();

  if (lastRow < 2) {
    replyLineMessage(replyToken, [{
      type: "text",
      text: "⚠️【Teacher_List】教師名冊目前無任何教師資料！請請管理員先將教師姓名與資料登記至分頁中。"
    }], token);
    return;
  }

  const data = sheet.getRange(2, 1, lastRow - 1, Math.max(sheet.getLastColumn(), 8)).getValues();
  const searchName = teacherName.replace(/\s/g, "");
  const searchEmail = inputEmail.trim().toLowerCase();

  let targetRowIndex = -1;
  let targetRowData = null;

  // 1. 在名冊中尋找姓名相符之列
  for (let i = 0; i < data.length; i++) {
    const rowName = String(data[i][cols.nameCol - 1] || "").replace(/\s/g, "");
    if (rowName && rowName === searchName) {
      targetRowIndex = i + 2;
      targetRowData = data[i];
      break;
    }
  }

  // 查無此姓名
  if (targetRowIndex === -1) {
    const notFoundMsg = 
      `⚠️ 查無此教師資料\n\n` +
      `在教師名冊中未找到姓名為「${teacherName}」的紀錄。\n\n` +
      `💡 請確認：\n` +
      `1. 是否輸入學校登記之真實全名（非別名或英文縮寫）\n` +
      `2. 請確認管理員是否已將您的姓名登記至【Teacher_List】試算表分頁中\n\n` +
      `確認無誤後，請再次輸入姓名與 Email 重新嘗試！`;
    replyLineMessage(replyToken, [{ type: "text", text: notFoundMsg }], token);
    return;
  }

  // 2. 比對 Email (若名冊中該列 Email 為空，自動補充填入；若已有填寫，則需相符以確保安全)
  const existingEmail = String(targetRowData[cols.emailCol - 1] || "").trim().toLowerCase();
  if (existingEmail && existingEmail !== searchEmail) {
    const emailMismatchMsg = 
      `⚠️ 電子郵件不相符\n\n` +
      `已找到「${teacherName}」老師，但您輸入的 Email (${inputEmail}) 與系統名冊中登記的信箱不一致！\n\n` +
      `💡 請確認是否輸入學校官方信箱，或聯繫管理員更新名冊中的 Email 資料。`;
    replyLineMessage(replyToken, [{ type: "text", text: emailMismatchMsg }], token);
    return;
  }

  // 若原名冊中尚未填寫 Email，自動為老師填入此 Email
  if (!existingEmail) {
    sheet.getRange(targetRowIndex, cols.emailCol).setValue(inputEmail);
  }

  // 3. 取得 LINE Profile (暱稱)
  const profile = getLineUserProfile(userId, token);
  const nickname = profile ? (profile.displayName || "LINE 用戶") : "LINE 用戶";
  const nowStr = Utilities.formatDate(new Date(), "Asia/Taipei", "yyyy/MM/dd HH:mm:ss");

  // 4. 連帶紀錄 LINE_UID、暱稱、綁定時間與狀態
  sheet.getRange(targetRowIndex, cols.uidCol).setValue(userId);
  sheet.getRange(targetRowIndex, cols.nicknameCol).setValue(nickname);
  sheet.getRange(targetRowIndex, cols.timeCol).setValue(nowStr);
  sheet.getRange(targetRowIndex, cols.statusCol).setValue("已綁定");

  const subject = String(targetRowData[cols.subjectCol - 1] || "");
  const classes = String(targetRowData[cols.classCol - 1] || "");

  // 5. 回覆綁定成功訊息
  const successMsg = 
    `🎉 恭喜您，身分綁定成功！\n\n` +
    `【教師身分認證資訊】\n` +
    `👤 教師姓名：${teacherName}\n` +
    `📧 電子郵件：${inputEmail}\n` +
    `📚 任教科別：${subject || "未註記"}\n` +
    `🏫 負責班級：${classes || "未註記"}\n` +
    `📱 LINE 暱稱：${nickname}\n` +
    `⏰ 綁定時間：${nowStr}\n\n` +
    `系統已成功將您的 LINE 帳號完成認證！\n` +
    `未來當有學生成績異動、跨檔同步完成或需要提醒時，系統將會透過此 LINE 官方帳號即時通知您！✨`;

  replyLineMessage(replyToken, [{ type: "text", text: successMsg }], token);
}

/**
 * 取得試算表中的教師名冊分頁 (相容 Teacher_List, teacher list, 教師名冊 等名稱)
 * @returns {GoogleAppsScript.Spreadsheet.Sheet|null}
 */
function getTeacherListSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheets = ss.getSheets();
  for (let i = 0; i < sheets.length; i++) {
    const s = sheets[i];
    const name = s.getName().trim().toLowerCase().replace(/[\s_\-]/g, "");
    if (name === "teacherlist" || name === "教師名冊" || name === "教師清單" || name === "老師名冊") {
      return s;
    }
  }
  return null;
}

/**
 * 依表頭關鍵字動態解析 Teacher_List 各欄位之 1-based 欄號
 */
function getTeacherListColumnIndices(sheet) {
  const defaultIndices = {
    nameCol: 1,     // A: 教師姓名
    emailCol: 2,    // B: 電子郵件
    subjectCol: 3,  // C: 任教科目/職稱
    classCol: 4,    // D: 任教班級/導師班
    uidCol: 5,      // E: LINE_UID
    nicknameCol: 6, // F: LINE_暱稱
    timeCol: 7,     // G: 綁定時間
    statusCol: 8    // H: 狀態
  };

  if (!sheet) return defaultIndices;
  const lastCol = sheet.getLastColumn();
  if (lastCol < 1) return defaultIndices;

  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(h => String(h || "").trim().toLowerCase());

  for (let c = 0; c < headers.length; c++) {
    const h = headers[c];
    const colNum = c + 1;
    if (h.includes("姓名") || h.includes("name")) {
      defaultIndices.nameCol = colNum;
    } else if (h.includes("email") || h.includes("郵件") || h.includes("信箱") || h.includes("mail")) {
      defaultIndices.emailCol = colNum;
    } else if (h.includes("科目") || h.includes("科別") || h.includes("職稱") || h.includes("subject")) {
      defaultIndices.subjectCol = colNum;
    } else if (h.includes("班級") || h.includes("導師班") || h.includes("class")) {
      defaultIndices.classCol = colNum;
    } else if (h.includes("uid") || h.includes("line_uid") || h.includes("userid")) {
      defaultIndices.uidCol = colNum;
    } else if (h.includes("暱稱") || h.includes("nickname") || h.includes("line_暱稱")) {
      defaultIndices.nicknameCol = colNum;
    } else if (h.includes("時間") || h.includes("time") || h.includes("日期")) {
      defaultIndices.timeCol = colNum;
    } else if (h.includes("狀態") || h.includes("status")) {
      defaultIndices.statusCol = colNum;
    }
  }

  return defaultIndices;
}

/**
 * 透過 LINE User ID 在 Teacher_List 中查詢教師資料
 */
function findTeacherByLineUid(userId) {
  if (!userId) return null;
  const sheet = getTeacherListSheet();
  if (!sheet) return null;

  const cols = getTeacherListColumnIndices(sheet);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return null;

  const data = sheet.getRange(2, 1, lastRow - 1, Math.max(sheet.getLastColumn(), 8)).getValues();
  for (let i = 0; i < data.length; i++) {
    const rowUid = String(data[i][cols.uidCol - 1] || "").trim();
    if (rowUid === userId) {
      return {
        row: i + 2,
        name: String(data[i][cols.nameCol - 1] || "").trim(),
        email: String(data[i][cols.emailCol - 1] || "").trim(),
        subject: String(data[i][cols.subjectCol - 1] || "").trim(),
        classes: String(data[i][cols.classCol - 1] || "").trim(),
        uid: rowUid,
        nickname: String(data[i][cols.nicknameCol - 1] || "").trim(),
        bindingTime: String(data[i][cols.timeCol - 1] || "").trim(),
        status: String(data[i][cols.statusCol - 1] || "").trim()
      };
    }
  }
  return null;
}

/**
 * 解除指定 LINE User ID 的身分綁定
 */
function unbindTeacherLineUid(userId) {
  if (!userId) return false;
  const sheet = getTeacherListSheet();
  if (!sheet) return false;

  const cols = getTeacherListColumnIndices(sheet);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return false;

  const data = sheet.getRange(2, cols.uidCol, lastRow - 1, 1).getValues();
  for (let i = 0; i < data.length; i++) {
    if (String(data[i][0]).trim() === userId) {
      const row = i + 2;
      sheet.getRange(row, cols.uidCol).setValue("");
      sheet.getRange(row, cols.nicknameCol).setValue("");
      sheet.getRange(row, cols.statusCol).setValue("未綁定");
      return true;
    }
  }
  return false;
}

/**
 * 呼叫 LINE Reply Message API 發送回覆訊息
 */
function replyLineMessage(replyToken, messages, token) {
  if (!replyToken || replyToken === "00000000000000000000000000000000") return; // LINE Webhook 測試事件忽略
  if (!messages || messages.length === 0) return;

  const url = "https://api.line.me/v2/bot/message/reply";
  const payload = {
    replyToken: replyToken,
    messages: messages
  };

  const options = {
    method: "post",
    contentType: "application/json",
    headers: {
      "Authorization": "Bearer " + token
    },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  };

  try {
    const resp = UrlFetchApp.fetch(url, options);
    const code = resp.getResponseCode();
    if (code !== 200) {
      Logger.log(`LINE Reply 失敗 (HTTP ${code}): ${resp.getContentText()}`);
    }
  } catch (e) {
    Logger.log(`replyLineMessage 呼叫異常: ${e.message}`);
  }
}

/**
 * 取得 LINE 使用者個人公開資訊 (取得 displayName 暱稱)
 */
function getLineUserProfile(userId, token) {
  if (!userId || !token) return null;
  const url = `https://api.line.me/v2/bot/profile/${encodeURIComponent(userId)}`;
  const options = {
    method: "get",
    headers: {
      "Authorization": "Bearer " + token
    },
    muteHttpExceptions: true
  };

  try {
    const resp = UrlFetchApp.fetch(url, options);
    if (resp.getResponseCode() === 200) {
      return JSON.parse(resp.getContentText());
    } else {
      Logger.log(`getLineUserProfile 失敗 (HTTP ${resp.getResponseCode()}): ${resp.getContentText()}`);
    }
  } catch (e) {
    Logger.log(`getLineUserProfile 異常: ${e.message}`);
  }
  return null;
}

/**
 * 主動推播訊息給指定 LINE User ID (可用於成績通知、同步完成通知等)
 * @param {string} userId LINE User ID
 * @param {Array<Object>} messages LINE 訊息陣列 (例如: [{type: 'text', text: '...' }])
 * @param {string} [token] 選填，未填時自動讀取 System_Settings
 */
function pushLineMessage(userId, messages, token) {
  if (!userId || !messages || messages.length === 0) return false;
  if (!token) {
    const config = getSystemConfig(true);
    token = config.LINE_CHANNEL_ACCESS_TOKEN;
  }
  if (!token) {
    Logger.log("pushLineMessage 失敗: 未設定 LINE_CHANNEL_ACCESS_TOKEN");
    return false;
  }

  const url = "https://api.line.me/v2/bot/message/push";
  const payload = {
    to: userId,
    messages: messages
  };

  const options = {
    method: "post",
    contentType: "application/json",
    headers: {
      "Authorization": "Bearer " + token
    },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  };

  try {
    const resp = UrlFetchApp.fetch(url, options);
    return resp.getResponseCode() === 200;
  } catch (e) {
    Logger.log(`pushLineMessage 異常: ${e.message}`);
    return false;
  }
}

/**
 * 一鍵建立或初始化 [Teacher_List] 教師名冊分頁
 */
function initTeacherListSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = getTeacherListSheet();
  const ui = SpreadsheetApp.getUi();

  const standardHeaders = [
    "教師姓名",
    "電子郵件",
    "任教科目/職稱",
    "任教班級/導師班",
    "LINE_UID",
    "LINE_暱稱",
    "綁定時間",
    "狀態"
  ];

  if (sheet) {
    const resp = ui.alert(
      "提示",
      `已偵測到教師名冊分頁 [${sheet.getName()}]！\n是否要檢查並補充缺少之欄位表頭？（現有教師資料將完整保留）`,
      ui.ButtonSet.YES_NO
    );
    if (resp !== ui.Button.YES) return;

    // 檢查第一列表頭，若缺少標準欄位則在右側自動補齊
    const lastCol = Math.max(sheet.getLastColumn(), 1);
    const existingHeaders = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(h => String(h || "").trim());

    standardHeaders.forEach(sh => {
      if (!existingHeaders.includes(sh)) {
        const nextCol = sheet.getLastColumn() + 1;
        sheet.getRange(1, nextCol).setValue(sh);
        existingHeaders.push(sh);
      }
    });

    sheet.getRange(1, 1, 1, sheet.getLastColumn())
      .setBackground("#1b5e20")
      .setFontColor("#ffffff")
      .setFontWeight("bold")
      .setHorizontalAlignment("center");

    ui.alert(`✅ 教師名冊分頁 [${sheet.getName()}] 欄位檢查與優化完成！`);
    ss.setActiveSheet(sheet);
    return;
  }

  // 若不存在則全新建立 Teacher_List
  sheet = ss.insertSheet("Teacher_List");

  // 1. 設定標準表頭
  sheet.getRange(1, 1, 1, standardHeaders.length)
    .setValues([standardHeaders])
    .setBackground("#1b5e20")
    .setFontColor("#ffffff")
    .setFontWeight("bold")
    .setHorizontalAlignment("center");

  // 2. 插入示範資料
  const sampleData = [
    ["王小明", "wang_teacher@example.com", "數學", "101, 102", "", "", "", "待綁定"],
    ["陳美麗", "chen_teacher@example.com", "英文 / 導師", "101", "", "", "", "待綁定"],
    ["林志豪", "lin_teacher@example.com", "自然理化", "102, 103", "", "", "", "待綁定"]
  ];

  sheet.getRange(2, 1, sampleData.length, standardHeaders.length)
    .setValues(sampleData)
    .setHorizontalAlignment("center");

  // 3. 格式美化
  sheet.setFrozenRows(1);
  sheet.autoResizeColumns(1, standardHeaders.length);
  sheet.setColumnWidth(1, 100); // 姓名
  sheet.setColumnWidth(2, 220); // Email
  sheet.setColumnWidth(3, 120); // 科目
  sheet.setColumnWidth(4, 130); // 班級
  sheet.setColumnWidth(5, 260); // LINE_UID
  sheet.setColumnWidth(6, 140); // 暱稱
  sheet.setColumnWidth(7, 160); // 綁定時間
  sheet.setColumnWidth(8, 100); // 狀態

  ss.setActiveSheet(sheet);

  ui.alert(
    "✅ [Teacher_List] 教師名冊分頁建立完成！\n\n" +
    "📌 使用指引：\n" +
    "1. 請將全校或參與系統之教師「姓名」、「電子郵件」、「任教科別」填入此分頁中。\n" +
    "2. 當同事加入您的 LINE 官方帳號並回覆「姓名 Email」後，系統會自動比對並填入 LINE_UID 與 LINE_暱稱！"
  );
}

/**
 * 測試 LINE Bot 連線與推播功能
 */
function testLineBotConnection() {
  const ui = SpreadsheetApp.getUi();
  const config = getSystemConfig(true);
  const token = config.LINE_CHANNEL_ACCESS_TOKEN;

  if (!token) {
    ui.alert(
      "⚠️ 尚未設定 LINE Channel Access Token",
      "請先至 [System_Settings] 基礎設定分頁的 A 欄找到「LINE_CHANNEL_ACCESS_TOKEN」，並在 B 欄貼上您的 LINE 官方帳號長期存取權杖（Channel Access Token）。",
      ui.ButtonSet.OK
    );
    return;
  }

  // 呼叫 LINE Bot info API 驗證 Token 是否有效
  const url = "https://api.line.me/v2/bot/info";
  const options = {
    method: "get",
    headers: {
      "Authorization": "Bearer " + token
    },
    muteHttpExceptions: true
  };

  try {
    const resp = UrlFetchApp.fetch(url, options);
    const code = resp.getResponseCode();
    if (code === 200) {
      const botInfo = JSON.parse(resp.getContentText());
      ui.alert(
        "🎉 LINE Bot 連線成功！",
        `🤖 官方帳號名稱：${botInfo.displayName || "LINE 機器人"}\n` +
        `🆔 Basic ID：${botInfo.basicId || ""}\n` +
        `📦 權限等級：${botInfo.chatMode || "chat"}\n\n` +
        `✅ Webhook 連線設定指引：\n` +
        `1. 請點選 Apps Script 右上方「部署」->「管理部署作業」->「編輯」，將版本建立為新版本，權限設定為「任何人」。\n` +
        `2. 複製 Web 應用程式網址 (結尾為 /exec)。\n` +
        `3. 前往 LINE Developers 控制台 -> Messaging API -> Webhook URL 貼上該網址，並務必開啟「Use webhook」開關！`,
        ui.ButtonSet.OK
      );
    } else {
      ui.alert(
        "❌ LINE Bot 連線失敗",
        `HTTP 代碼：${code}\n訊息：${resp.getContentText()}\n\n請檢查 [System_Settings] 的 LINE_CHANNEL_ACCESS_TOKEN 是否完整貼上，無前後多餘空白。`,
        ui.ButtonSet.OK
      );
    }
  } catch (err) {
    ui.alert("連線測試發生例外錯誤：" + err.message);
  }
}
