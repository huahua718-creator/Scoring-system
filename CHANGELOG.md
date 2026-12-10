# 成績系統更新紀錄

## 2026-12-10｜OMR 答案卡連續掃描與異常複核

### 讀卡流程

- 連掃時，同一張答案卡留在鏡頭前只讀取一次。畫面會提示移開答案卡，待畫面持續約 0.5 秒未偵測到卡片定位點，就可以掃下一張。等待期間也會停用即時快門。
- 取景區直接顯示最新一筆的座號、姓名（有名冊時）、分數及異常提示，並保留到下一筆。可從取景區直接開啟該筆辨識照片。
- 掃完後點「結束掃描並檢查」。若有空格、複選或未辨識到座號的紀錄，系統會跳出通知，並在總結頁集中顯示待確認的答案卡與縮圖。
- 點縮圖或紀錄列的「照片」可查看透視校正後的答案卡與當時的辨識標記，並從照片視窗進入「微調」。辨識照片儲存在掃描用的瀏覽器，適用於本次版本起新增的讀卡紀錄。

### 部署

- 更新 `scanner-web/index.html`（Vercel 獨立版）與 `Scanner.html`（Apps Script 內建版）。更新已推送至 GitHub `main`，並確認 Vercel 正式站已載入新版。 [GitHub 提交 `cfd00fc`](https://github.com/huahua718-creator/Scoring-system/commit/cfd00fc92c88164140d6b6fa8ae7b2cb3e514028) · [Vercel 正式站](https://scoringsystem-psi.vercel.app/)
- 若教師主控台已連到 Vercel 讀卡頁，現有 `Code.gs` 和 Apps Script 部署可繼續使用。可在試算表的 `System_Settings` 設定 `VERCEL_SCANNER_URL` 指向 Vercel 正式站。
- 若繼續使用 `?page=scanner` 的 Apps Script 內建版，需將新版 `Scanner.html` 同步至 Apps Script 專案並更新部署。

### 驗證

- 兩個讀卡頁均已通過模擬驗證，涵蓋同一張卡停留防重掃、短暫遮擋、移卡後重新掃描、辨識照片儲存與回看，以及異常總結。
- 手機搭配實體答案卡的操作尚待驗證。
