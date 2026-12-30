# 專案脈絡與開發規範（輔住你輔導資源大平台 — 輔導工作填報工具）

本專案是由 **輔住你輔導資源大平台** 製作的 **輔導工作填報工具**，為 Google Sheets 內嵌之 Google Apps Script 系統，採用 **Thin Shell + GitHub 熱更新** 架構。
對外文案、AI／Gemini 技能提示詞、通知信與介面標題應一致使用正確平台與工具名稱（輔住你輔導資源大平台／輔導工作填報工具）。

---

## 1. 部署與熱更新架構

- **薄殼（Thin Shell）**：[shell/Shell.js](./shell/Shell.js) 留在試算表容器內，從 GitHub `boshhuang/counseling-helper` 拉取 `dist/version.json`、`dist/backend.js` 與 `dist/html/*.html`，並以 `CacheService` 快取（manifest TTL `180s`、asset TTL `21600s`、chunk `28000` 字元）。
  - 預設頻道為 `main`（正式版），測試頻道為 `dev`（測試版）；側邊欄底部版本號連點 5 下輸入密碼 `gogogo` 可切換頻道。
  - 薄殼提供全域轉接函式：`onOpen`、`doGet`、`onSpreadsheetOpenTrigger_`、`onFormSubmitTrigger_`、`onFormSubmit`、`__rpc`、`switchCoreChannelToDev`、`switchCoreChannelToMain`。
- **建置腳本**：[scripts/build-dist.js](./scripts/build-dist.js) 將 11 支後端 `.js` 與 15 支獨立 `.html` 打包，注入 `__rpc` Proxy 並以 `vm.Script` / `new Function` 檢查語法，輸出至 `dist/version.json`、`dist/backend.js` 與 `dist/html/*.html`。
- **環境設定**：[appsscript.json](./appsscript.json)（時區 `Asia/Taipei`，啟用 Calendar v3、Docs v1 進階服務）。

---

## 2. 後端模組地圖（11 支 `.js`）

1. **`code.js`**：系統啟動與授權（`onOpen`、`startAndAuthorizeSystem`、`welcomeStartAndUnlock`、`completeWelcomeOnboarding`、`triggerAuthorizationFlow`）、側邊欄心跳 `getSidebarHeartbeat`（自動補裝 `onFormSubmitTrigger_` 與列表格式排序）、`📋列表` CRUD（`addRecord`、`updateRecord`、`deleteRecord`、`deleteRecordWithSnapshot`、`bulkUpdateStudentName`）、`getDropdownOptions`（讀取 `不要碰我!`）、`formatListRowRange_` 與 `sortListSheetByDate_`。
2. **`SysConfig.js`**：以隱藏工作表 `⚙️系統設定` 儲存 JSON 設定（`getOrCreateSysConfigSheet_`、`readSysConfigJson_`、`writeSysConfigJson_`、`deleteSysConfigKey_`、`smartMoveSysConfig_`）。
3. **`AdminReset.js`**：發佈前重置與清除資料（`adminResetTemplateForRelease`、`adminResetAllDataForDistribution`），清除各工作表個人/個案資料、重置表單「學生代號」選項、清除 `DocumentProperties` 與個人化 `⚙️系統設定`（保留預設通知單插圖連結），並隱藏工作表只留 `🎉歡迎頁`。
4. **`CalendarSync.js`**：日曆同步至 `📋列表`（`openListCalendarSyncModal`、`getListCalendarSyncInitData`、`previewListCalendarEvents`、`importListCalendarEvents`），匯入時寫入服務類型與性別人次並執行格式化與排序。
5. **`FillReport.js`**：教育部通報／多月與多專輔填報（最多 7 位夥伴輔師合併）、4 種顯示模式（`👶🏻學生代號`、`🔄️名稱轉換`、`🔢自動編號`、`👥二專以上`）、缺漏檢核修正（`openFillFixModal`、`applyFillFixesAndExport`）與一鍵產出（`executeOneClickReport`）。
6. **`DataMonth.js`**：`✅資料` 學生與節次時間管理、月報表啟動與工作台（`MonthStudioModal`）、A4 列印（`MonthPrintModal`）、從工作台補填/修改 `📋列表`、補填名稱轉換、教師檢核與帶入他月資料。
7. **`StatsIndiv.js`**：`🧮統計`（總覽／服務類型／生理性別人次篩選）與 `📋個別`（個別學生歷程統計）及列印彈窗。
8. **`Notice.js`**：`📢通知` 通知單版型（個人報到型／班級通知型預設與自由文案模板）、學生與課表儲存、模糊/遮罩學生代號比對、日曆週課表同步（`syncNoticeFromCalendar`）、Line Seed 字型載入。
9. **`MoveData.js`**：`🚚搬資料` 智慧標題對齊搬移舊版試算表資料（`inspectOldSpreadsheetForMove`、`runMoveDataFromSidebar`）與標記舊表已搬遷。
10. **`SheetDoctor.js`**：波編試算表診斷（`diagnoseSheetIssue`，掃描 `#REF!` 等公式錯誤與溢出阻擋格）與白名單安全修復（`applySheetDoctorRepair`）。
11. **`巨集.js`**：保留相容之舊版試算表巨集與輔助函式。

---

## 3. 前端介面地圖（側邊欄與中央彈窗）

- **側邊欄主殼與 8 個子頁**：
  - `ListSidebar.html`：M3 / M3 Expressive 主題色波紋切換、72 頂點雙重旋轉彈簧載入動畫、統一顯示模式選擇器、**波編（Bobian）** 描邊頭像與可拖曳/收合聚光燈導覽（首次歡迎、全功能導覽、各頁「這要怎麼用」說明）、整合 `SheetDoctor` 檢修對話與問題回報複製。
  - `PageList.html`：列表 CRUD（含刪除復原）、批次改名（含列表唯一學生代號建議下拉）、搜尋篩選排序、啟動日曆同步。
  - `PageFill.html`：多個月區間彈窗選擇、顯示模式、主責＋夥伴專輔設定、預覽檢核與填報。
  - `PageStats.html`：統計篩選（類型／總人次／生理男／生理女／其他）、KPI 與前五名統計、開啟列印。
  - `PageIndiv.html`：學生搜尋下拉、日期與顯示模式篩選、歷程摘要與列印。
  - `PageData.html`：開啟學生資料編輯、收合式課堂節次時間（M3 時鐘選擇器）。
  - `PageMonth.html`：常駐「月報表啟動中心」與啟動「月報表工作台」。
  - `PageNotice.html`：本週已排定統計與啟動通知單排課工作台。
  - `PageMove.html`：舊試算表檢查與執行搬移。
- **15 支獨立彈窗 HTML**：
  - 核心工作台：`NoticeBoardModal.html`、`MonthStudioModal.html`、`CalendarSyncModal.html`、`FillFixModal.html`、`StudentDataModal.html`
  - 列印／結果／系統視窗：`StatsPrintModal.html`、`IndivPrintModal.html`、`MonthPrintModal.html`、`MonthStartModal.html`、`FillResultModal.html`、`MoveResultModal.html`、`AuthDialog.html`、`WelcomeSetupModal.html`、`M3Modal.html`

---

## 4. 核心設計與資料規範

1. **設計系統**：嚴格遵循 Material 3 / M3 Expressive 規範（CSS Custom Properties、表面階層、狀態層、膠囊／圓角規範）；不使用深色模式。
   - **統一載入動畫（強制規範）**：任何新頁面、新功能或新彈窗**一律禁止使用一般圓形旋轉 spinner**，必須統一使用全站 **72 頂點多形狀變化雙重旋轉彈簧載入動畫**（`.m3e-loader` + `<svg viewBox="0 0 48 48"><path class="m3e-morph-path"/></svg>` 搭配 `CalendarSyncModal.html` 同款極座標彈簧形變 JS）。
2. **所有刪除操作**：UI 涉及刪除時需盡量提供復原（Undo）機制。
3. **`📋列表` 格式與排序規則**：
   - 字體固定 `'Noto Sans TC'`、水平垂直置中、日期格式一律 `yyyy/MM/dd`。
   - 排序（`sortListSheetByDate_`）跳過時間戳記空白的列（保留於上方），僅對有時間戳記的連續區段依 `[時間戳記, 日期, 學生代號]` 遞增排序。
4. **下拉選項一致性**：涉及列表/日曆同步等下拉選單（例如服務對象）需直接讀取 `不要碰我!` 工作表，避免寫死過時選項；缺漏必填欄位以紅底視覺提示。
5. **保密與發佈清理**：禁止在程式碼或文件中寫入真實學生/教師/學校個資；發佈範本前需透過 `AdminReset.js` 清除個人與個案資料。
