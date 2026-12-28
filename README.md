# 🏫 智慧學校成績管理與跨班分析系統 (GAS 雙軌整合旗艦版)

> **專為國高中導師與科任教師打造的 Google Apps Script (GAS) ＋ Vercel 雙軌全方位成績管理、OMR 讀卡與專題評分整合系統。**  
> 整合了 **OMR 極速答案卡讀卡與 Word/PDF 試卷重排（Vercel PWA 獨立網頁）**、**MakerFlow 自評互評與分組評分雙向串接（`makerflow.huabamagic.com`）**、**個人 Google Drive 雲端試卷庫 & 單機版 6 碼試卷接力**、**免登入逐題統計檢討頁（含雙欄輪流、圖表、手繪標註與 PDF 匯出）與教室大屏一鍵推播 (`screen-remote` / `screen-pusher`)**、**補考安全補登模式**、**Gemini AI 手寫照片多欄大表辨識與線上校對**、**手機快速打字輸入**、**線上修改已存成績**、**導師／科任多維度視覺化儀表板**，以及**家長獨立安全查詢端與導師唯讀成績分享連結**。

---

## 📋 線上入口與範本（立即使用）

* **⚡ OMR 極速讀卡、試卷處理與大屏檢討網頁（Vercel 獨立版・免登入即可單機使用）**：👉 **[https://omr.huabamagic.com/](https://omr.huabamagic.com/)**
  * 支援免安裝開箱即用：下載並列印 v4 答案卡 PDF、匯入試卷重排選項、手機原生後置鏡頭極速讀卡、匯出雙工作表 Excel (`.xlsx`)、以及一鍵推播逐題檢討頁至大屏；若從 `TeacherHub` 開啟則自動帶入 `?api=` 直連您的 Google 試算表。
* **🛠️ MakerFlow 自評互評與分組評分平台（BYOK 雙向串接）**：👉 **[https://makerflow.huabamagic.com/](https://makerflow.huabamagic.com/)**
  * 由 `TeacherHub` 點擊「🛠️ MakerFlow 自評互評」自動帶入 `?mode=teacher&scoreApi=<成績系統GAS網址>`（若設定 `MAKERFLOW_GAS_URL` 亦會一併帶入 `?gas=` 免跨裝置重貼），可直接讀取班級名冊並在專題結束後透過 `batchSaveProjectScores` 批次寫回單欄整合總分或分項多欄成績（`[專題評量寫入紀錄]`）。
* **📄 官方示範試算表範本**：👉 **[新成績系統範本（點擊建立副本）](https://docs.google.com/spreadsheets/d/16_KGgfodr-71fZh-7vTFMxSBjzzgZv7sn8-QJ2l1lwE/copy)**
  * 💡 點擊上方連結建立副本至您的雲端硬碟；點選選單 **「🌟 教師主控台」** $\rightarrow$ **「🛠️ 一鍵初始化系統與雲端資料夾 (System_Settings)」** 即可自動在您的 Google 雲端硬碟建立 4 個標準資料夾並自動填入所有資料夾 ID，再視需要執行 **「🧹 清理範本示範資料」** 即可開學正式使用！
* **📝 近期版本更新紀錄**：👉 **[CHANGELOG.md](CHANGELOG.md)**

---

## 🌟 系統亮點特色

### 1. ⚡ OMR 極速答案卡讀卡、試卷處理與大屏檢討網頁 (`scanner-web` / Vercel PWA)
* **雙模式架構（獨立單機版 ＋ 個人 Google 雲端連線版）＋ PWA 主畫面安裝**：
  * **🟢 獨立單機版（公開分享給任何老師）**：直接開啟 [https://omr.huabamagic.com/](https://omr.huabamagic.com/)，免登入、免建立 Google 試算表即可下載答案卡、讀卡統計、匯出雙工作表 **Excel (`.xlsx`) / CSV**，並免費使用 Vercel Blob 6 碼試卷接力（14 天）與免登入雲端檢討頁（30 天）。
  * **🔗 成績系統連線版（動態 `?api=` 綁定）**：由 `TeacherHub` 點擊「⚡ OMR 答案卡讀卡」自動帶入該教師專屬 GAS 網址（相容一般帳號與學校 Google Workspace 網域），自動載入班級名冊、教師名稱（`TEACHER_NAME`）與**個人 Google Drive 雲端試卷庫**；送出時經 `TEACHER_PIN` 驗證批次寫回 Google 試算表，並將檢討頁永久存於教師自己的 Google Drive（不佔用開發者雲端額度）。
  * **📱 PWA 支援**：OMR 讀卡頁與 `TeacherHub`（透過 `hub.html` 動態 manifest）皆可加入手機主畫面如原生 App 般全螢幕啟動。
* **📄 獨立「0. 試卷處理」分頁（Word `.docx` / PDF / 圖檔匯入、選項重排與雙版本輸出）**：
  * 預設首頁為 **「1. 測驗設定」**，需要編修試卷時可切換至 **「0. 試卷處理」**，並可隨時下載 `OMR答案卡_40題_A4雙併_v4.pdf`（淡化選項文字防複選誤判、移除外框防沾黏）。
  * 支援匯入 **Word (`.docx`)**（自動切題、區分版面排版表與資料表格、保留合併儲存格與數學分數）、**PDF**（文字擷取＋逐頁 Gemini Vision 辨識與自動裁圖）與圖檔；匯入即一併擷取題目與正解並呈現**選項分佈統計**，內建原題身分防呆避免漏題導致答案錯位。
  * 支援 **「不調換直接使用」**、**「隨機平均調換」** 或 **「自訂正解順序」**，自動將題數、配分與每題正解同步至讀卡設定。
  * 一鍵輸出 **雙版本試卷（`.doc` / A4 PDF）**：**學生卷（不含答案）** 與 **教師解答卷（含藍色正解與解答表）**；支援單欄（預設）／雙欄排版，學生卷底部可自動附上**依題數精簡（10 / 20 / 40 題）且固定標準尺寸的答案卡與虛線切割線**（單欄配橫式卡、雙欄配窄版直式卡，放不下自動換頁）。
* **📂 個人 Google Drive 雲端試卷庫（連線版）＆ ☁️ 6 碼試卷接力（單機版）**：
  * **連線版（永久保存・免輸 6 碼）**：筆電編完試卷點擊 **「💾 儲存目前試卷」** 即存入個人 Google Drive（`EXAM_FOLDER_ID`，未填則自動存至備份區 `BACKUP_FOLDER_ID`），手機開啟同一網址直接下拉選取載入；支援同名覆蓋與刪除舊卷。
  * **單機版（筆電 ➔ 手機接力）**：透過 Vercel Blob 產生獨立隨機 **6 碼提取碼 / QR Code**（14 天有效，不同使用者完全隔離），手機掃碼即載入整份試卷與正解。
* **📷 純前端 OpenCV.js 極速讀卡引擎、多班隔離與補考補登**：
  * iPhone Safari 與 Android Chrome 原生後置鏡頭即時連拍，顯示 **已讀人數／總人數**、遮角換卡、反誤判複選演算法、辨識更正後自動清理舊誤判圖、異常複核與補填座號。
  * **三維暫存隔離（成績系統 × 班級 × 測驗）**：支援一次掃描多個班級並於統計頁分班切換送出，不串資料。
  * **🔁 補考／補登模式**：送出前重驗既有測驗表頭身分，只逐格補寫本批確認的既有學生座號，完整保留原班已考分數、公式與原日期，且不新增陌生座號列。
* **📺 免登入大屏逐題檢討頁 & 一鍵直推教室大屏（`screen-remote` / `screen-pusher`）**：
  * 連線版直接存於個人 Google Drive（`review.html#api=<GAS網址>&token=<token>`，並可隨時從「🔄 載入個人雲端檢討紀錄」找回隔天檢討）；單機版使用 Vercel Blob（`review.html#cloud=<token>`，30 天有效）。兩種模式皆**去識別化且完全免登入**。
  * 檢討頁支援**全卷統計總表**、**完整題幹／附圖／資料表格（XSS 安全渲染）**、**依題號／依錯誤率排序**、字級調整、內建手繪標註、避讓 Screen Pusher 工具列，以及一鍵匯出 PDF 備援。
  * 內建 **「📺 一鍵推送至教室大屏」**，輸入大屏 6 位數房間碼即可自動相容推送至 [`screen-remote`](https://remote.huabamagic.com/screen.html) 與 [`screen-pusher`](https://screen-pusher.vercel.app/screen.html)（尊重防搶控鎖定）。

### 2. 🌟 教師全功能主控台 (`TeacherHub`)
* **多合一整合工作站**：單一現代化網頁介面（支援手機版響應式精簡按鈕），無縫切換核心教學工具：
  1. 📸 **手寫成績單 AI 辨識與選擇＋非選直接加總**：支援多張不同班級照片自動辨別班級、切換分頁即時重建唯讀學生名單；專屬「選擇＋非選」一次辨識三欄並即時加總，送出後可同步產生導師唯讀分享試算表連結。
  2. ⌨️ **手機打字快速輸入模式**：針對教師手機登分最佳化，支援**預設整數數字鍵盤**、**輸入 2 個數字自動跳下一位學生**、**一鍵 `[100]` 快捷鈕**，範圍強制以純文字儲存（如 `3-1` 不轉成日期），確認前先顯示簡要統計後再寫入班級分頁最新欄位。
  3. ✏️ **修改已存成績分頁**：選擇班級分頁與評量項目（項目選單由新到舊排序）即可載入原成績線上修正、留白清除或修改表頭，姓名唯讀保護並即時重算班級統計。
  4. 📊 **導師班級主控版**：
     * **全科學習歷程曲線**：自動載入最前至今日成績區段，繪製多科目平時測驗趨勢折線圖與段考專題分析。
     * **班級統計看板**：即時精算班平均、及格率、最高/最低分、標準差（齊次度）。
     * **個人微觀深度診斷 (2x2 四大圖表)**：個人趨勢線、0~6 階五標階梯圖、跨學科雷達圖、學習穩定度分佈。
  5. 🔬 **科任跨班分析主控版**：深度整合 `SubjectDashboard`，提供同年段跨班多維比較分析。
  6. ⚡ **一鍵啟動 OMR 讀卡**：頂部導覽列直接跳轉 Vercel 獨立讀卡與試卷網頁並自動綁定本試算表。
  7. 🛠️ **一鍵啟動 MakerFlow 自評互評**：頂部導覽列跳轉 [MakerFlow](https://makerflow.huabamagic.com/) 並自動帶入 `scoreApi`（與選填之 `MAKERFLOW_GAS_URL`），支援讀取班級名冊與期末單欄／分項多欄寫回試算表（`batchSaveProjectScores`，需驗證 `TEACHER_PIN`）。

### 3. 🔬 科任班級三維度深度跨班分析
* **五碼智慧解析**：支援 `國二愛理化`、`高一忠物理`、`101理化` 自動解析年級、班級與科目。
* **Macro View (跨班橫向比較)**：
  * **年段母群常模五標堆疊圖**：以**同年段同科目全體學生**為母群計算統一五標標準（頂標 P88、前標 P75、均標 P50、後標 P25、底標 P12），各班依此常模精準統計五標梯隊佔比。
  * **跨班走勢多折線圖**：即時對照各班測驗均分走勢與年段平均虛線。
* **Auto-Alert (滾動式預警標記清單)**：
  * 🔴 **高風險 (Crisis)**：最新成績 $<50$ 分，或連續 2 次低於班級底標。
  * 🟡 **顯著退步 (Warning)**：最新成績較前 3 次均分退步 $>15$ 分。
  * ⚡ **高波動 (Unstable)**：個人標準差 $SD > 18$，成績忽高忽低缺乏穩定性。
  * 🟢 **顯著進步 (Growth)**：最新成績較前 3 次均分大幅提升 $>15$ 分。
  * 點擊任意學生「🔍 檢視」按鈕，立即精確跳轉該生「學習歷程卡」。
* **Micro View (個人學習歷程卡)**：
  * 個人得分 vs 班級均標 vs 年段平均對比線。
  * **90 度直角能力雷達圖**：評量類別僅有 2 項時自動改為直角 90 度扇面，避免 180 度退化為一條線；背景疊加全年段五標基準線。

### 4. 🔒 企業級雙重安全防護、家長查詢端與導師分享連結
* **教師端 PIN 碼防護**：
  * 外部瀏覽器存取 `TeacherHub` 或透過 Vercel 讀卡頁寫回試算表時，均需驗證教師專屬安全 PIN 碼（預設 `1234`，可於 `System_Settings` 自由自訂）。
  * 於 Google 試算表內部開啟主控台對話框時，系統自動識別授權，**免輸 PIN 碼**直接開啟。
* **家長獨立查詢端 (`?view=student`)**：
  * 預設 Web App 網址為教師主控台，家長端採用獨立參數路由 `?view=student`，徹底隱藏教師後台與管理功能，並支援一鍵產生專屬網址與 350x350 QR Code。
* **導師唯讀試算表分享連結**：
  * 支援一鍵產生「目前工作表總成績分享連結」或透過對話框「自由勾選特定成績欄位分享」，自動剔除學生查詢密碼欄並輸出純數值唯讀試算表與 LINE 通知訊息。

### 5. ⚙️ 一鍵初始化雲端資料夾 (`System_Settings`) 與舊表搬家升級
* **一鍵自動建立 4 個雲端硬碟資料夾**：新老師複製試算表後，點擊選單 **「🌟 教師主控台」→「🛠️ 一鍵初始化系統與雲端資料夾 (System_Settings)」**，系統自動在試算表同層建立 `【成績系統】雲端資料夾` 與 4 個標準子資料夾（上傳區、備份區、底圖區、考卷試卷庫）並自動回填 ID（絕不覆蓋已填設定）。
* 統一在 `System_Settings` 管理全域參數（Gemini API Key、4 個資料夾 ID、底圖與校徽、教師名稱、教師 PIN 碼、Vercel 讀卡網址），維護無需改程式碼。
* 支援**「反向資料搬家式」範本升級**：在舊表貼上新版範本網址即可自動建立新版副本並搬移純數值名單、成績與參數，舊表完整保留作為備份。

---

## 📁 檔案結構說明

```
成績系統/
├── Code.gs                        # GAS 後端核心 (REST/JSON API、Gemini 視覺辨識、統計常模、導師分享、路由控制)
├── ScannerService.gs              # GAS OMR 讀卡與 MakerFlow 後端 (班級名冊、整班/補考/專題評分 batchSaveProjectScores 寫入、個人 Drive 試卷庫與檢討頁、Gemini 試卷辨識)
├── TeacherHub.html                # 教師全功能主控台 (AI辨識 / 手機打字 / 修改成績 / 導師主控 / 科任跨班儀表板)
├── Scanner.html                   # GAS 內嵌式 OMR 讀卡備援頁 (?page=scanner)
├── SubjectDashboard.html          # 科任教師三維度跨班分析獨立儀表板 (Macro/Micro/Alert)
├── SidebarQA.html                 # 教師隨身使用指南與 QA 諮詢側邊欄 (按鈕解說/即時搜尋/排錯)
├── Index.html                     # 學生/家長 Web App 成績查詢端 (Chart.js 趨勢圖/階梯五標圖/雷達圖)
├── BatchReport.html               # 學生個人成績通知單 (支援批次預覽、自訂樣式、列印與匯出 PDF)
├── DateRangeDialog.html           # 導師班指定日期區間歷史成績單結算對話框
├── WeightSettingDialog.html       # 科目權重與評量類別權重設定介面 (支援拖曳/上移下移排序)
├── ShareColumnsDialog.html        # 自由勾選成績欄位產生導師唯讀分享試算表對話框
├── ImportOldScoresDialog.html     # 舊成績單連續匯入轉換對話框 (Excel / Google 試算表)
├── UpgradeTemplateDialog.html     # 舊成績表一鍵資料搬家升級至新版範本對話框
├── ClearDemoDataDialog.html       # 示範資料一鍵清理與重置對話框
├── api/                           # Vercel Serverless Functions (搭配 Vercel Blob 與動態 PWA)
│   ├── _blob.mjs                  # Vercel Blob JSON 儲存共用模組 (自動相容 Public/Private Store)
│   ├── exam-relay.mjs             # 單機版筆電 ➔ 手機 6 碼試卷接力 API (14 天有效)
│   ├── review.mjs                 # 單機版免登入雲端大屏逐題檢討頁 API (30 天有效、去識別化、表格白名單清理)
│   └── hub-manifest.mjs           # TeacherHub PWA 動態 Web App Manifest 產生器
├── scanner-web/                   # Vercel 獨立讀卡、試卷處理、大屏檢討與 PWA 前端
│   ├── index.html                 # OMR 極速讀卡、試卷處理、個人雲端試卷庫、補考補登與 Excel 匯出主頁
│   ├── hub.html                   # TeacherHub PWA 安裝與全螢幕啟動入口頁
│   ├── exam.mjs / exam-core.mjs   # 試卷 Word(.docx)/PDF/圖檔匯入、選項重排、雙版本試卷與精簡答案卡輸出模組
│   ├── table-safe.mjs             # 檢討頁與試卷資料表格結構化安全渲染模組 (零 innerHTML 防 XSS)
│   ├── exam.css                   # 試卷校對、A4 單/雙欄列印與固定尺寸答案卡樣式
│   ├── relay-push.mjs             # 雙軌檢討頁發佈、歷史檢討紀錄、6 碼接力與 screen-remote / screen-pusher 直推
│   ├── review.html / review.mjs   # 教室大屏免登入逐題檢討頁 (統計總表、圖表顯示、錯誤率排序、手繪標註與 PDF)
│   ├── manifest.json / sw.js      # PWA 設定與版本化限縮快取 Service Worker
│   └── answer-card-v4.pdf         # 40 題 A4 雙併 v4.0 標準答案卡 PDF (直接供下載列印)
├── OMR答案卡_40題_A4雙併_v4.pdf   # 40 題 A4 雙併標準答案卡列印檔 (另有 .html 原始檔)
├── vercel.json / package.json     # Vercel 部署設定 (Permissions-Policy: camera=(self)) 與相依套件
├── CHANGELOG.md                   # 詳細版本更新紀錄
└── README.md                      # 系統完整操作說明與架構手冊
```

---

## 📐 試算表標準分頁格式規範

### 1. `[System_Settings]` 基礎設定分頁
> 💡 *可透過試算表上方選單「🌟 教師主控台」（或「🏫 導師成績管理」）$\rightarrow$「🛠️ 一鍵初始化系統與雲端資料夾 (System_Settings)」一鍵自動建立分頁、於雲端硬碟建立 4 個資料夾並自動填寫所有資料夾 ID。*

* **全域參數設定區 (A:B 欄)**：
  | A 欄：項目 (Key) | B 欄：設定值 (Value) | 說明 |
  | :--- | :--- | :--- |
  | `TEACHER_PIN` | `1234` | 教師主控台登入與外部 OMR 讀卡寫入驗證 PIN 碼 (請自行更改) |
  | `GEMINI_API_KEY` | `AIzaSy...` | Google Gemini API 金鑰 (用於手寫成績單與圖片／掃描 PDF 試卷辨識) |
  | `UPLOAD_FOLDER_ID` | *(自動建立填入)* | `01_手寫成績單上傳區` Google Drive 資料夾 ID |
  | `BACKUP_FOLDER_ID` | *(自動建立填入)* | `02_辨識後備份區` 已處理檔案自動歸檔備份區資料夾 ID |
  | `BG_FOLDER_ID` | *(自動建立填入)* | `03_成績查詢區底圖` 查詢端隨機背景底圖與學校 LOGO 資料夾 ID |
  | `EXAM_FOLDER_ID` | *(自動建立填入)* | `04_考卷試卷庫` OMR 個人雲端試卷與檢討頁資料夾 ID（若留空自動退回存至 `BACKUP_FOLDER_ID`） |
  | `LOGO_KEYWORD` | `logo` | 校徽圖片檔名關鍵字 (例如 `school_logo.png`) |
  | `TEACHER_NAME` | *(選填)* | 教師名稱（顯示於 TeacherHub 與 OMR 網頁標題，例如 `華爸`） |
  | `VERCEL_SCANNER_URL` | `https://omr.huabamagic.com` | Vercel 獨立 OMR 讀卡與試卷網頁網址 (TeacherHub 自動帶 `?api=` 跳轉) |
  | `MAKERFLOW_URL` | `https://makerflow.huabamagic.com` | MakerFlow 自評互評整合平台網址 (TeacherHub 自動帶 `?mode=teacher&scoreApi=` 跳轉) |
  | `MAKERFLOW_GAS_URL` | *(選填)* | MakerFlow 專題資料庫 GAS 網址；有填時由 TeacherHub 一併帶入 `?gas=`，跨裝置免重貼 |

---

### 2. `[導師成績總表]` 分頁範本
* **A1 儲存格**：班級名稱防呆驗證（例如 `101` 或 `101班`，必須與對照表或班級名稱相符）。
* **A 欄**：查詢密碼（學生身分證末四碼或自訂密碼，從第 4 列開始）。
* **B 欄**：座號（從第 4 列開始：1, 2, 3...）。
* **C 欄**：學生姓名。
* **D 欄起**：歷次測驗成績資料（每一欄代表一次測驗）：
  * **第 1 列**：科目名稱（如：國文、英文、數學、理化、生物...）。
  * **第 2 列**：測驗範圍（如：第一課單元卷、第一章力與運動...）。
  * **第 3 列**：測驗日期（格式規範：`YYYY-MM-DD`，如：`2026-10-15`）。
  * **第 4 列至學生末列**：學生成績數值（0~100，缺考請填空白或 0）。

---

### 3. 科任班級分頁格式範本 (五碼命名)
* **分頁命名規則**：固定五碼格式，前 2 字為年級，中間 1 字為班級，後 2 字為科目。
  * 範例：`國二愛理化`、`國二仁理化`、`高一忠物理`、`101理化`（三碼班級相容模式）。
* **欄位結構**：
  * **A1 儲存格**：班級名稱（例如 `國二愛`）。
  * **A 欄**：座號（從第 4 列開始：1, 2, 3...）。
  * **B 欄**：學生姓名。
  * **C 欄起**：歷次科任測驗成績：
    * **第 1 列**：評量類別（如：`平時小考`、`第一次段考`、`隨堂測驗`）。
    * **第 2 列**：測驗範圍（如：第一單元力學）。
    * **第 3 列**：測驗日期（格式：`YYYY-MM-DD`）。
    * **第 4 列起**：學生得分。

---

## 🚀 試算表選單與功能操作指引

在 Google 試算表上方會自動註冊四大功能選單：

### 一、 🌟 教師主控台選單
1. **🚀 開啟教師全功能主控台 (辨識匯入 / 導師主控 / 科任主控)**：
   * 彈出 `TeacherHub` 整合工作站，免輸入 PIN 碼直接使用（支援手寫成績單 AI 辨識、導師班級微觀學習曲線、科任三維度跨班分析，並可於主控台頂部一鍵產生家長專屬 QR Code 與分享專屬網址）。
2. **📥 快速匯入舊成績單 (建立新格式分頁)**：
   * 支援直接上傳本機 Excel (.xlsx/.xls) 或貼上 Google 試算表連結/ID，系統自動辨識座號、姓名與測驗欄位，智慧轉換並建立符合規範的【科任班級分頁】或【導師成績總表】。
3. **🧹 清理範本示範資料 (準備正式使用)**：
   * 一鍵安全清理推廣示範用假學生名冊（王承恩、李詩涵等 30 人）與各科測試成績，可選「全面清空產出 1~40 號空白標準範本」或「僅清空成績保留名冊」，無縫切換正式開學使用。
4. **🛠️ 一鍵初始化系統與雲端資料夾 (System_Settings)**：
   * 自動建立或補齊 `System_Settings` 分頁，並在目前試算表同層自動建立 `【成績系統】雲端資料夾` 與 4 個標準子資料夾並回填 ID（不覆蓋已填寫設定）。
5. **📖 產生/更新系統操作說明與範本分頁**：
   * 一鍵在當前試算表中自動建立或美化更新 **`系統操作說明與範本`** 分頁，包含完整使用手冊與標準格式表格。

### 二、 🏫 導師成績管理選單
1. **📥 執行每日匯入 (自動路由分頁)**：
   * 自動排程或手動觸發，掃描雲端硬碟手寫照片與 Excel 檔，自動路由匯入分頁並發送 Gmail 報告。
2. **📥 匯入當前分頁成績至導師總表 (5字解析比對)**：
   * 當手動登記某專任分頁（如 `101理化`）後，切換至該分頁點選此功能，自動比對 A1 防呆並寫入導師總表。
3. **📥 快速匯入舊成績單 (建立新格式分頁)**：
   * 直接將歷年或外部舊成績單一鍵轉換匯入為標準新分頁。
4. **📊 產生指定區間歷史成績單**：
   * 彈出日期挑選對話框，預設自動帶入最早測驗日期至今日，支援加權平均與排名結算。
5. **🖨️ 匯出區間個人報表 (列印/PDF)**：
   * 產生批次成績通知單（`BatchReport`），包含學習雷達圖、五標常模落點，支援一鍵列印或匯出 PDF。
6. **⚙️ 設定科目/類別加權值**：
   * 自訂各科加權比重，支援拖曳或上移/下移進行成績單輸出排序。
7. **📦 結算並匯出舊學期資料 (開新學期)**：
   * 學期結束時一鍵將舊成績備份至獨立試算表，保留學生名冊乾淨開啟新學期。
8. **🧹 清理範本示範資料 (準備正式使用)**：
   * 清除範本測試資料，重置乾淨表格。
9. **🛠️ 一鍵初始化系統與雲端資料夾 (System_Settings)**：
   * 檢查設定分頁完整性，自動補齊缺少欄位並為空白的資料夾 ID 自動建立雲端資料夾與回填 ID。

### 三、 🔬 科任成績管理選單
1. **📈 開啟科任跨班分析儀表板 (視覺化)**：
   * 獨立彈出 `SubjectDashboard` 進行跨班橫向比較、自動預警與個人歷程微觀分析。
2. **📑 產出科任跨班分析總表分頁**：
   * 將分析儀表板統計成果直接輸出成試算表分頁 **`科任跨班分析總表`** 留存。
3. **📊 產生專任班級總成績報表 / 💯 指定欄號換算百分制 / 🍎 計算平均與區間人數 / 🔀 按評量類別排序欄位**：
   * 完整支援科任班級單科加權結算、百分制換算與自動統計。

### 四、 🔗 分享試算表給導師選單
1. **📊 產生目前試算表總成績分享連結**：
   * 依目前所在分頁即時計算各類別／各科平均與班排名（若為報表分頁則自動剔除密碼欄），產出純數值唯讀分享 Google 試算表連結與 LINE 通知訊息。
2. **☑️ 選擇要分享的欄位產生連結...**：
   * 彈出對話框自由勾選任意測驗／作業欄位（支援搜尋、一鍵僅選段考欄與附帶選定欄位平均），建立僅含選定成績的唯讀分享試算表。

---

## 🌐 網頁端 (Web App & Vercel) 存取與路徑說明

| 使用者角色 / 功能 | 存取網址格式 | 說明 |
| :--- | :--- | :--- |
| **OMR 極速讀卡與試卷處理網頁 (Vercel)** | `https://omr.huabamagic.com/` | 獨立單機免費使用（含答案卡下載、試卷重排、跨裝置 6 碼接力、Excel 匯出與大屏推播） |
| **OMR 讀卡連線成績系統副本** | `https://omr.huabamagic.com/?api=<GAS網址>` | 由 `TeacherHub` 自動帶入，連線至各教師自己的 Google 試算表 |
| **免登入大屏逐題檢討頁（連線版 / 單機版）** | `review.html#api=<GAS網址>&token=<token>` 或 `review.html#cloud=<token>` | 連線版永久存於教師個人 Google Drive、單機版存於 Vercel Blob（30 天）；教室大屏皆免登入檢視並支援直推 `screen-remote` |
| **教師全功能主控台 (GAS)** | `https://script.google.com/macros/s/.../exec` | 系統預設首頁，外部存取受 PIN 碼保護 |
| **家長/學生查詢端 (GAS)** | `https://script.google.com/macros/s/.../exec?view=student` | 專屬安全路由，僅能透過座號與密碼查閱個人成績 |
| **科任儀表板全螢幕 (GAS)** | `https://script.google.com/macros/s/.../exec?page=dashboard` | 直接進入科任三維度分析儀表板全螢幕模式 |
| **OMR 讀卡 GAS 內嵌備援頁** | `https://script.google.com/macros/s/.../exec?page=scanner` | 未設定 Vercel 網址時的內建備援入口 |

---

## 🛠️ 安裝與部署指南

### 方式一：從官方範本建立副本（最快，推薦 🌟）
1. 點擊 **[新成績系統範本（直接建立副本）](https://docs.google.com/spreadsheets/d/16_KGgfodr-71fZh-7vTFMxSBjzzgZv7sn8-QJ2l1lwE/copy)**，並點選 **「建立副本」** 存至您的 Google 雲端硬碟。
2. 重新整理後，點選 **「🌟 教師主控台」** $\rightarrow$ **「🛠️ 一鍵初始化系統與雲端資料夾 (System_Settings)」**，系統將自動建立 4 個專屬雲端資料夾並回填所有 ID。
3. 視需要執行 **「🧹 清理範本示範資料」**，並在 `System_Settings` 填入您的 `GEMINI_API_KEY`、自訂 `TEACHER_PIN` 與選填 `TEACHER_NAME`，接著部署 Web App 即可開始使用。

### 方式二：自行部署 Vercel 獨立讀卡與雲端接力服務（可選）
若想自行架設獨立的 OMR 讀卡與試卷處理網站：
1. Fork 本 GitHub 專案，至 [Vercel](https://vercel.com) 匯入該專案並直接部署（已內建 `vercel.json` 與 `package.json`）。
2. 於 Vercel 專案後台進入 **Storage → Create Database → Blob**，建立並連結一個 Blob Store（Public 或 Private 皆自動相容），再執行一次 **Redeploy**，即可啟用「筆電 ➔ 手機 6 碼試卷接力」與「免登入雲端檢討頁」。
3. 將您的 Vercel 網址填入 Google 試算表 `System_Settings` 的 `VERCEL_SCANNER_URL` 即可。

### 方式三：手動建立 GAS 專案並貼入程式碼
1. **建立 Google 試算表**：
   * 開啟 Google 雲端硬碟，建立新的 Google 試算表。
2. **開啟 Apps Script 編輯器**：
   * 點選上方選單 **「擴充功能」** $\rightarrow$ **「Apps Script」**。
3. **貼上專案檔案**：
   * 依序建立並貼入：
     * `Code.gs`
     * `ScannerService.gs`
     * `TeacherHub.html`
     * `Scanner.html`
     * `SubjectDashboard.html`
     * `SidebarQA.html`
     * `Index.html`
     * `BatchReport.html`
     * `DateRangeDialog.html`
     * `WeightSettingDialog.html`
     * `ShareColumnsDialog.html`
     * `ImportOldScoresDialog.html`
     * `UpgradeTemplateDialog.html`
     * `ClearDemoDataDialog.html`
4. **初始化系統設定**：
   * 重新整理試算表，點選選單 **「🌟 教師主控台」** $\rightarrow$ **「🛠️ 一鍵初始化系統與雲端資料夾 (System_Settings)」**，自動建立分頁與 4 個雲端資料夾並回填 ID。
   * 可再點選 **「📖 產生/更新系統操作說明與範本分頁」** 產生內建手冊。
   * 於 `System_Settings` 填入您的 `GEMINI_API_KEY`、自訂 `TEACHER_PIN` 與選填 `TEACHER_NAME`。
5. **部署為 Web 應用程式**：
   * 點選 Apps Script 右上角 **「部署」** $\rightarrow$ **「新增部署作業」**。
   * 類型選擇 **「網路應用程式 (Web App)」**：
     * **說明**：成績管理系統正式版
     * **執行身分**：我 (您的 Google 帳號)
     * **誰可以存取**：所有人 (Anyone)
   * 點選 **「部署」** 並複製 Web App 網址。
6. **每日定時自動排程 (可選)**：
   * 於 Apps Script 左側點選 **「觸發條件 (鬧鐘圖示)」** $\rightarrow$ **「新增觸發條件」**：
     * 執行函式：`importDailyScores`
     * 活動來源：**「時間驅動」**
     * 類型：**「每日定時器」**（建議：凌晨 2:00 ~ 4:00）

---

## 📄 授權條款
本專案採用 [MIT License](LICENSE) 授權開放使用。歡迎依據學校及班級教學需求自行擴充與調整。
