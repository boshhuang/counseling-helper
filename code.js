// ==========================================
// 🌟 統一工作表名稱設定 (請確保與試算表一模一樣)
// ==========================================
const SHEET_NAME = '📋列表';

// ==========================================
// 🌟 選單與 UI 設定 (載入總控模板)
// 注意：不直接在簡易 onOpen 自動開側邊欄，而是透過 Installable Trigger (onSpreadsheetOpenTrigger_)
// ==========================================
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('⚙️ 學生紀錄系統')
    .addItem('🚀 啟動／開啟小助手（首次點此授權）', 'startAndAuthorizeSystem')
    .addSeparator()
    .addItem('🟢 啟用開檔自動開啟側邊欄', 'enableAutoOpenSidebarTrigger')
    .addItem('⏸️ 停用開檔自動開啟側邊欄', 'disableAutoOpenSidebarTrigger')
    .addToUi();
}

// 🌟 首次使用授權：若「🎉歡迎頁」尚未隱藏，先彈出專屬命名與啟用視窗；已啟用過則直接開啟側邊欄
function startAndAuthorizeSystem() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const welcomeSheet = ss.getSheetByName('🎉歡迎頁');
  if (welcomeSheet && !welcomeSheet.isSheetHidden()) {
    openWelcomeSetupModal_();
    return;
  }
  ensureFormSubmitTrigger_();
  ensureOpenSidebarTrigger_();
  openSidebar(true);
  ss.toast('✅ 已開啟右側小助手！', '🎉 系統已就緒', 4);
}

// 🌟 🎉歡迎頁啟用按鈕別名（方便按鈕直接指派）
function welcomeStartAndUnlock() {
  startAndAuthorizeSystem();
}

// 🌟 彈出首次使用 M3 專屬命名視窗（需完成此步驟才會隱藏歡迎頁並開啟所有工作表）
function openWelcomeSetupModal_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const stripExistingPrefix = (name) => String(name || '').replace(/^[^ㄉ\s]{1,20}ㄉ/, '').trim() || String(name || '').trim();
  const baseSheetName = stripExistingPrefix(ss.getName());
  let baseFormName = '';
  try {
    const formUrl = ss.getFormUrl();
    if (formUrl) {
      const form = FormApp.openByUrl(formUrl);
      if (form) baseFormName = stripExistingPrefix(form.getTitle());
    }
  } catch (_) {}

  const defaultEmail = (typeof getDefaultEmailAddress_ === 'function') ? getDefaultEmailAddress_() : '';
  let moveVersions = [{ version: '5.0 以上（智慧標題對齊・免維護）', isSmart: true, hasList: true, hasNameConv: true, hasTimeTable: true }];
  try {
    const moveSh = ss.getSheetByName('🚚搬資料');
    if (moveSh && typeof readSupportedMoveVersions_ === 'function') {
      const loadedVers = readSupportedMoveVersions_(moveSh);
      if (Array.isArray(loadedVers) && loadedVers.length) moveVersions = loadedVers;
    }
  } catch (_) {}
  const tpl = HtmlService.createTemplateFromFile('WelcomeSetupModal');
  tpl.initJson = JSON.stringify({
    baseSheetName: baseSheetName,
    baseFormName: baseFormName,
    defaultEmail: defaultEmail,
    moveVersions: moveVersions
  });
  const html = tpl.evaluate()
    .setWidth(520)
    .setHeight(600)
    .setTitle('🎉 開始使用前設定');
  SpreadsheetApp.getUi().showModalDialog(html, '🎉 開始使用前設定');
}

// 🌟 提供 WelcomeSetupModal Step 3 非同步載入 Google 日曆清單
function getWelcomeCalendarOptions() {
  try {
    const cals = (typeof listUserCalendarsForPicker_ === 'function')
      ? listUserCalendarsForPicker_()
      : [{ id: 'primary', label: '我的主日曆', primary: true, color: '#6750a4' }];
    return { ok: true, calendars: cals };
  } catch (e) {
    return { ok: false, calendars: [{ id: 'primary', label: '我的主日曆', primary: true, color: '#6750a4' }], error: e.message };
  }
}

// 🌟 由 WelcomeSetupModal.html 的「完成」按鈕呼叫：
//    1. 在試算表與連動表單名稱前方加上「〇〇ㄉ」
//    2. 若使用者於 Step 3 啟用定期 Email 提醒，同步儲存設定、勾選日曆並安裝每小時輕量排程
//    3. 背景靜默啟用「每次開啟自動開啟側邊欄」與表單提交觸發器
//    4. 隱藏「🎉歡迎頁」、展開核心工作表（若已完成搬移或首次使用則自動隱藏「🚚搬資料」）並開啟側邊欄
function completeWelcomeOnboarding(nicknameInput, reminderSetupOpt, onboardingOpts) {
  try {
    const cleanNick = String(nicknameInput || '').trim().replace(/ㄉ+$/, '');
    if (!cleanNick) return { ok: false, error: '請先輸入輔導老師的暱稱或名字！' };

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const prefix = cleanNick + 'ㄉ';
    const applyPrefix = (orig) => {
      const s = String(orig || '').trim();
      if (!s) return prefix + '輔導工作小助手';
      if (s.indexOf(prefix) === 0) return s;
      return prefix + s.replace(/^[^ㄉ\s]{1,20}ㄉ/, '').trim();
    };

    // 1. 更新試算表名稱
    try {
      const newSheetTitle = applyPrefix(ss.getName());
      if (newSheetTitle !== ss.getName()) ss.rename(newSheetTitle);
    } catch (_) {}

    // 2. 更新連動 Google 表單標題與雲端硬碟檔名
    try {
      const formUrl = ss.getFormUrl();
      if (formUrl) {
        const form = FormApp.openByUrl(formUrl);
        if (form) {
          const newFormTitle = applyPrefix(form.getTitle());
          if (newFormTitle !== form.getTitle()) form.setTitle(newFormTitle);
          try {
            const fFile = DriveApp.getFileById(form.getId());
            const newFileName = applyPrefix(fFile.getName());
            if (newFileName !== fFile.getName()) fFile.setName(newFileName);
          } catch (_) {}
        }
      }
    } catch (_) {}

    // 3. 背景靜默安裝觸發器（每次開檔自動開啟側邊欄 ＋ 表單提交即時同步）
    ensureFormSubmitTrigger_();
    ensureOpenSidebarTrigger_();

    // 3.5 若於歡迎精靈 Step 2 啟用定期 Email 提醒，同步儲存設定與勾選日曆
    let reminderToastNote = '';
    if (reminderSetupOpt && reminderSetupOpt.enabled && typeof saveEmailReminderConfig === 'function') {
      try {
        const remRes = saveEmailReminderConfig({
          config: {
            enabled: true,
            email: reminderSetupOpt.email,
            frequency: reminderSetupOpt.frequency || 'weekly',
            dailyWeekdays: reminderSetupOpt.dailyWeekdays,
            dailyHour: reminderSetupOpt.dailyHour,
            weeklyDay: reminderSetupOpt.weeklyDay,
            weeklyHour: reminderSetupOpt.weeklyHour,
            monthlyDay: reminderSetupOpt.monthlyDay,
            monthlyHour: reminderSetupOpt.monthlyHour,
            semesterDates: reminderSetupOpt.semesterDates
          },
          selectedCalendars: reminderSetupOpt.selectedCalendars
        });
        if (remRes && remRes.ok && remRes.summaryText) {
          reminderToastNote = ` 已同步啟用「${remRes.summaryText}」自動提醒！`;
        }
      } catch (_) {}
    }

    // 4. 展開 7 張核心工作表並隱藏「🎉歡迎頁」
    revealCoreSheetsFromWelcome_();

    // 4.5 若於 Step 2 已搬移完成或勾選「我是第一次使用」，自動隱藏「🚚搬資料」並切到「📋列表」
    if (onboardingOpts && onboardingOpts.hideMoveSheet) {
      try {
        const listSh = ss.getSheetByName(SHEET_NAME);
        const moveSh = ss.getSheetByName('🚚搬資料');
        if (listSh) ss.setActiveSheet(listSh);
        if (moveSh && !moveSh.isSheetHidden()) moveSh.hideSheet();
      } catch (_) {}
    }

    // 5. 開啟右側小助手側邊欄
    openSidebar(true);

    ss.toast(`🎉 歡迎 ${cleanNick}！已為您準備好專屬工作表與側邊欄。${reminderToastNote}`, '開始使用', 6);
    return { ok: true };
  } catch (e) {
    return { ok: false, error: '完成設定失敗：' + e.message };
  }
}

// 🌟 提供給 AuthDialog.html 呼叫的授權流程函式
function triggerAuthorizationFlow() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const welcomeSheet = ss.getSheetByName('🎉歡迎頁');
  if (welcomeSheet && !welcomeSheet.isSheetHidden()) {
    openWelcomeSetupModal_();
    return '請於彈出視窗輸入暱稱並點擊「開始使用」。';
  }
  ensureFormSubmitTrigger_();
  ensureOpenSidebarTrigger_();
  openSidebar(true);
  return '授權完成！已開啟側邊欄。';
}

// 🌟 由「可安裝觸發器」呼叫：
//    - 開檔觸發 (ON_OPEN) → 自動開啟側邊欄
//    - 舊版薄殼 v1.0 相容：定時觸發 (CLOCK) → 智慧分流執行定期 Email 提醒巡檢
function onSpreadsheetOpenTrigger_(e) {
  if (typeof isClockTimerEvent_ === 'function' && isClockTimerEvent_(e)) {
    return (typeof onEmailReminderTimerTrigger_ === 'function')
      ? onEmailReminderTimerTrigger_(e)
      : { ok: true, skipped: 'missing_handler' };
  }
  try {
    openSidebar(true);
  } catch (err) {
    console.error('自動開啟側邊欄失敗：', err);
  }
}

function enableAutoOpenSidebarTrigger() {
  ensureOpenSidebarTrigger_();
  SpreadsheetApp.getActiveSpreadsheet().toast('✅ 已啟用：每次打開試算表會自動開啟側邊欄', '系統通知', 4);
}

function disableAutoOpenSidebarTrigger() {
  const triggers = ScriptApp.getProjectTriggers();
  let removed = 0;
  triggers.forEach(t => {
    const et = (typeof t.getEventType === 'function') ? t.getEventType() : ScriptApp.EventType.ON_OPEN;
    if (t.getHandlerFunction() === 'onSpreadsheetOpenTrigger_' && et === ScriptApp.EventType.ON_OPEN) {
      ScriptApp.deleteTrigger(t);
      removed++;
    }
  });
  SpreadsheetApp.getActiveSpreadsheet().toast(
    removed > 0 ? '已停用開檔自動開啟側邊欄（仍可隨時從選單開啟）' : '目前尚未啟用自動開啟觸發器',
    '系統通知',
    4
  );
}

function ensureOpenSidebarTrigger_() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(3000)) return false;
  try {
    const triggers = ScriptApp.getProjectTriggers();
    const exists = triggers.some(t => {
      const et = (typeof t.getEventType === 'function') ? t.getEventType() : ScriptApp.EventType.ON_OPEN;
      return t.getHandlerFunction() === 'onSpreadsheetOpenTrigger_' && et === ScriptApp.EventType.ON_OPEN;
    });
    if (!exists) {
      const ss = SpreadsheetApp.getActiveSpreadsheet();
      ScriptApp.newTrigger('onSpreadsheetOpenTrigger_')
        .forSpreadsheet(ss)
        .onOpen()
        .create();
      return true;
    }
    return false;
  } catch (e) {
    console.error('自動建立開檔側邊欄觸發器失敗：', e);
    return false;
  } finally {
    lock.releaseLock();
  }
}

// 🌟 判斷某張工作表是否為「月報表」（透過固定指紋 F1==="✅月報表"，改名也能 100% 辨識）
function isMonthReportSheet_(sheet) {
  if (!sheet) return false;
  const name = sheet.getName();
  if (name === '✅temp' || name === '✅資料' || name === '📋列表' || name === '⌛填報' || name === '🧮統計' || name === '📋個別' || name === '🚚搬資料' || name === '📢通知' || name === '🎉歡迎頁' || name === '⚙️系統設定' || name === '不要碰我!') {
    return false;
  }
  try {
    return String(sheet.getRange('F1').getDisplayValue() || '').trim() === '✅月報表';
  } catch (_) {
    return false;
  }
}

// 🌟 列出目前所有「未隱藏」的月報表工作表名稱（快取 10 秒降低 API 讀取）
function getVisibleMonthReportSheets_(ss, forceFresh) {
  const spreadsheet = ss || SpreadsheetApp.getActiveSpreadsheet();
  const cache = CacheService.getDocumentCache();
  if (!forceFresh) {
    try {
      const cached = cache.get('month_sheets_v1');
      if (cached) return JSON.parse(cached);
    } catch (_) {}
  }
  const sheets = spreadsheet.getSheets();
  const names = [];
  for (let i = 0; i < sheets.length; i++) {
    const sh = sheets[i];
    if (!sh.isSheetHidden() && isMonthReportSheet_(sh)) {
      names.push(sh.getName());
    }
  }
  try {
    cache.put('month_sheets_v1', JSON.stringify(names), 10);
  } catch (_) {}
  return names;
}

function openSidebar(skipTriggerEnsure) {
  if (!skipTriggerEnsure) {
    ensureFormSubmitTrigger_();
    ensureOpenSidebarTrigger_();
  }
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const activeSheet = ss.getActiveSheet();
  const template = HtmlService.createTemplateFromFile('ListSidebar');
  template.initialSheetName = activeSheet.getName();
  template.initialIsMonthReport = isMonthReportSheet_(activeSheet);
  const moveSheet = ss.getSheetByName('🚚搬資料');
  const noticeSheet = ss.getSheetByName('📢通知');
  template.initialMoveVisible = !!(moveSheet && !moveSheet.isSheetHidden());
  template.initialNoticeVisible = !!(noticeSheet && !noticeSheet.isSheetHidden());
  template.initialMonthSheets = getVisibleMonthReportSheets_(ss, true);
  template.isWebApp = false;
  template.webAppUrl = '';
  template.coreVersionInfo = (typeof __getCoreVersionInfo_ === 'function')
    ? __getCoreVersionInfo_()
    : { version: '6.0.9', channel: 'local' };
  template.initialFirstTimeTour = isFirstTimeNewVersionUser_();
  const html = template.evaluate().setTitle(' ');
  SpreadsheetApp.getUi().showSidebar(html);
}

/**
 * 📱 獨立響應式網頁版（Web App）入口：支援手機、平板與電腦瀏覽器直接操作整個小助手
 * 支援路由：
 *   - 預設：完整響應式小助手主畫面（ListSidebar）
 *   - ?view=notice：獨立全螢幕「通知單排課與列印工作台」
 *   - ?view=calsync：獨立全螢幕「Google 日曆活動同步視窗」
 */
function doGet(e) {
  const view = (e && e.parameter && e.parameter.view) ? String(e.parameter.view).trim() : '';
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  if (view === 'notice') {
    const data = getNoticePageData();
    const tmpl = HtmlService.createTemplateFromFile('NoticeBoardModal');
    tmpl.initialDataJson = JSON.stringify(data);
    tmpl.initialTab = (e && e.parameter && e.parameter.tab) ? String(e.parameter.tab) : 'board';
    return tmpl.evaluate()
      .setTitle('📢 通知單排課與列印工作台')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }

  if (view === 'month') {
    const sheetParam = (e && e.parameter && e.parameter.sheet) ? String(e.parameter.sheet) : '';
    const data = getMonthPageData(sheetParam);
    const targetSheet = (data && data.config && data.config.sheetName) ? ss.getSheetByName(data.config.sheetName) : null;
    const printData = targetSheet ? buildMonthPrintData_(targetSheet) : {};
    const tabParam = (e && e.parameter && e.parameter.tab) ? String(e.parameter.tab) : '';
    const tmpl = HtmlService.createTemplateFromFile('MonthStudioModal');
    tmpl.initialDataJson = JSON.stringify(data || {});
    tmpl.initialPrintJson = JSON.stringify(printData || {});
    tmpl.initialSheetName = (data && data.config && data.config.sheetName) || sheetParam || '';
    tmpl.initialTab = ['fill', 'print'].indexOf(tabParam) !== -1 ? tabParam : 'fill';
    return tmpl.evaluate()
      .setTitle('📄 月報表工作台')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }

  if (view === 'calsync') {
    const cfg = loadListCalendarSyncConfig_();
    const dd = (typeof getDropdownOptions === 'function') ? getDropdownOptions() : { service: [], target: [], student: [] };
    const tz = ss.getSpreadsheetTimeZone() || 'Asia/Taipei';
    const now = new Date();
    const jsDay = now.getDay();
    const diffToMon = jsDay === 0 ? 6 : (jsDay - 1);
    const lastMon = new Date(now.getFullYear(), now.getMonth(), now.getDate() - diffToMon - 7);
    const lastSun = new Date(now.getFullYear(), now.getMonth(), now.getDate() - diffToMon - 1);
    const studentBundle = (typeof collectAllPastStudentBundle_ === 'function')
      ? collectAllPastStudentBundle_(ss, dd)
      : { options: collectAllPastStudentOptions_(ss, dd), records: [] };

    const tpl = HtmlService.createTemplateFromFile('CalendarSyncModal');
    tpl.initDataJson = JSON.stringify({
      config: cfg,
      serviceOptions: (dd && Array.isArray(dd.service)) ? dd.service : [],
      targetOptions: (dd && Array.isArray(dd.target)) ? dd.target : [],
      studentOptions: studentBundle.options,
      studentRecords: studentBundle.records,
      defaultStart: Utilities.formatDate(lastMon, tz, 'yyyy-MM-dd'),
      defaultEnd: Utilities.formatDate(lastSun, tz, 'yyyy-MM-dd')
    });
    return tpl.evaluate()
      .setTitle('📅 從 Google 日曆同步活動到列表')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }

  const activeSheet = ss.getActiveSheet();
  const template = HtmlService.createTemplateFromFile('ListSidebar');
  template.initialSheetName = activeSheet ? activeSheet.getName() : SHEET_NAME;
  template.initialIsMonthReport = activeSheet ? isMonthReportSheet_(activeSheet) : false;
  const moveSheet = ss.getSheetByName('🚚搬資料');
  const noticeSheet = ss.getSheetByName('📢通知');
  template.initialMoveVisible = !!(moveSheet && !moveSheet.isSheetHidden());
  template.initialNoticeVisible = !!(noticeSheet && !noticeSheet.isSheetHidden());
  template.initialMonthSheets = getVisibleMonthReportSheets_(ss, true);
  template.isWebApp = true;
  let webUrl = '';
  try { webUrl = ScriptApp.getService().getUrl() || ''; } catch (_) {}
  template.webAppUrl = webUrl;
  template.coreVersionInfo = (typeof __getCoreVersionInfo_ === 'function')
    ? __getCoreVersionInfo_()
    : { version: '6.0.9', channel: 'local' };
  template.initialFirstTimeTour = isFirstTimeNewVersionUser_();

  return template.evaluate()
    .setTitle('輔導工作小助手（行動／網頁版）')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// 🌟 提供模板組合 HTML 檔案使用
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

// 🌟 提供側邊欄輪詢目前所在工作表名稱（舊介面保留相容）
function getActiveSheetName() {
  return SpreadsheetApp.getActiveSpreadsheet().getActiveSheet().getName();
}

// 🌟 輕量級心跳偵測：一次回傳目前工作表、動態分頁顯示狀態、與各工作表快取版本號
function getSidebarHeartbeat() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const activeSheet = ss.getActiveSheet();
  const sheetName = activeSheet.getName();
  const activeIsMonthReport = isMonthReportSheet_(activeSheet);

  const moveSheet = ss.getSheetByName('🚚搬資料');
  const noticeSheet = ss.getSheetByName('📢通知');
  const moveSheetVisible = !!(moveSheet && !moveSheet.isSheetHidden());
  const noticeSheetVisible = !!(noticeSheet && !noticeSheet.isSheetHidden());
  const monthReportSheets = getVisibleMonthReportSheets_(ss, false);

  const cache = CacheService.getDocumentCache();
  try {
    if (!cache.get('form_trig_v611')) {
      cache.put('form_trig_v611', '1', 21600);
      ensureFormSubmitTrigger_(true);
    }
    const props = PropertiesService.getDocumentProperties();
    if (!props.getProperty('list_fmt_sort_v611')) {
      props.setProperty('list_fmt_sort_v611', '1');
      const listSh = ss.getSheetByName(SHEET_NAME);
      if (listSh) sortListSheetByDate_(listSh);
    }
    if (!props.getProperty('list_c1_title_v610')) {
      props.setProperty('list_c1_title_v610', '1');
      const listSh = ss.getSheetByName(SHEET_NAME);
      if (listSh) {
        const c1 = listSh.getRange('C1');
        if (String(c1.getValue() || '') !== '📋列表') {
          c1.setValue('📋列表');
        }
      }
    }
  } catch (_) {}
  const listLastRow = (sheetName === SHEET_NAME) ? activeSheet.getLastRow() : -1;
  return {
    sheetName: sheetName,
    activeIsMonthReport: activeIsMonthReport,
    moveSheetVisible: moveSheetVisible,
    noticeSheetVisible: noticeSheetVisible,
    monthReportSheets: monthReportSheets,
    listRev: cache.get('rev_list') || '',
    fillRev: cache.get('rev_fill') || '',
    statsRev: cache.get('rev_stats') || '',
    indivRev: cache.get('rev_indiv') || '',
    moveRev: cache.get('rev_move') || '',
    dataRev: cache.get('rev_data') || '',
    monthRev: cache.get('rev_month') || '',
    noticeRev: cache.get('rev_notice') || '',
    reminderRev: cache.get('rev_reminder') || '',
    listLastRow: listLastRow
  };
}

function bumpSheetRevision_(key) {
  try {
    CacheService.getDocumentCache().put(key, String(Date.now()), 21600);
  } catch (_) {}
}

// 🌟 內建簡易觸發器：手動編輯工作表時立刻更新快取版本號
function onEdit(e) {
  if (!e || !e.range) return;
  const sheet = e.range.getSheet();
  const name = sheet.getName();
  if (name === SHEET_NAME) {
    bumpSheetRevision_('rev_list');
  } else if (name === '⌛填報') {
    bumpSheetRevision_('rev_fill');
  } else if (name === '🧮統計') {
    bumpSheetRevision_('rev_stats');
  } else if (name === '📋個別') {
    bumpSheetRevision_('rev_indiv');
  } else if (name === '🚚搬資料') {
    bumpSheetRevision_('rev_move');
  } else if (name === '✅資料') {
    bumpSheetRevision_('rev_data');
  } else if (name === '📢通知') {
    bumpSheetRevision_('rev_notice');
  } else if (isMonthReportSheet_(sheet)) {
    bumpSheetRevision_('rev_month');
  }
}

// 🌟 提供側邊欄快速跳轉工作表
function activateSheetByName(sheetName) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) return { error: `找不到「${sheetName}」工作表` };
  ss.setActiveSheet(sheet);
  return { ok: true, name: sheetName };
}

// ==========================================
// 🌟 自動檢查並綁定「表單送出」觸發器（不重複建立）
// ==========================================
function ensureFormSubmitTrigger_(silent) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(3000)) return;
  try {
    const triggers = ScriptApp.getProjectTriggers();
    let hasNewTrigger = false;
    let migrated = false;
    triggers.forEach(t => {
      const fn = t.getHandlerFunction();
      if (fn === 'onFormSubmit') {
        try {
          ScriptApp.deleteTrigger(t);
          migrated = true;
        } catch (_) {}
      } else if (fn === 'onFormSubmitTrigger_') {
        const isValidType = (typeof t.getEventType === 'function')
          ? (t.getEventType() === ScriptApp.EventType.ON_FORM_SUBMIT)
          : true;
        if (hasNewTrigger || !isValidType) {
          try {
            ScriptApp.deleteTrigger(t);
            migrated = true;
          } catch (_) {}
        } else {
          hasNewTrigger = true;
        }
      }
    });
    if (!hasNewTrigger) {
      const ss = SpreadsheetApp.getActiveSpreadsheet();
      ScriptApp.newTrigger('onFormSubmitTrigger_')
        .forSpreadsheet(ss)
        .onFormSubmit()
        .create();
      if (!silent) {
        ss.toast(migrated ? '✅ 已自動升級表單自動排序與格式觸發器' : '✅ 已自動啟用表單排序與格式保護', '系統通知', 4);
      }
    }
  } catch (e) {
    console.error('自動建立 onFormSubmitTrigger_ 觸發器失敗：', e);
    if (!silent) {
      try {
        SpreadsheetApp.getActiveSpreadsheet().toast('觸發器建立失敗：' + e.message, '⚠️ 系統提示', 10);
      } catch (_) {}
    }
  } finally {
    lock.releaseLock();
  }
}

function onFormSubmitTrigger_(e) {
  // 舊版薄殼 v1.0 相容：獨立「確認 Google 表單」送出事件含有 e.response（無試算表 e.range）
  if (e && e.response && !e.range) {
    return (typeof onConfirmFormSubmitTrigger_ === 'function')
      ? onConfirmFormSubmitTrigger_(e)
      : { ok: true, skipped: 'missing_confirm_handler' };
  }
  return onFormSubmit(e);
}

// ==========================================
// 🌟 表單送出時：自動套用字體與置中格式，並依「日期 (B欄)」由舊到新排序
// ==========================================
function onFormSubmit(e) {
  if (!e || !e.range) return;
  const sheet = e.range.getSheet();
  if (sheet.getName() !== SHEET_NAME) return;

  const insertedRow = e.range.getRow();
  if (insertedRow < 3) return;

  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const lastCol = sheet.getLastColumn();
    if (lastCol > 0) {
      formatListRowRange_(sheet.getRange(insertedRow, 1, 1, lastCol));
    }
    sortListSheetByDate_(sheet);
    SpreadsheetApp.flush();
    bumpSheetRevision_('rev_list');
  } finally {
    lock.releaseLock();
  }
}

// ==========================================
// 🌟 動態獲取跑馬燈公告資訊 (從外部 Google Doc 讀取，支援超連結)
// ==========================================
function getSystemInfo() {
  try {
    const docId = '1DP80IFBK9ssMGjRhzOcKAKdiAy_Fd6jQd1qNmqWhsl8';
    const doc = DocumentApp.openById(docId);
    
    const textElement = doc.getBody().editAsText();
    const fullText = textElement.getText();
    
    if (fullText.trim() === "") {
      return { html: "歡迎使用列表小助手！系統已就緒。" };
    }
    
    let htmlContent = "";
    let i = 0;
    
    while (i < fullText.length) {
      let link = textElement.getLinkUrl(i);
      let start = i;
      
      while (i < fullText.length && textElement.getLinkUrl(i) === link) {
        i++;
      }
      
      let chunk = fullText.substring(start, i).replace(/\n/g, ' ｜ ');
      
      if (link) {
        htmlContent += `<a href="${link}" target="_blank" style="color: #674ea7; text-decoration: underline; font-weight: 900;">${chunk}</a>`;
      } else {
        htmlContent += chunk;
      }
    }
    
    return { html: htmlContent };
  } catch (e) {
    return { html: `公告載入失敗 (${e.message})` };
  }
}

// ==========================================
// 🌟 智慧標題設定區 (欄位名稱對應)
// ==========================================
const FIELD_MAPPING = {
  date: ["日期"],
  studentName: ["學生代號", "學生姓名", "姓名"],
  optionType: ["選項", "類別", "選項 (類別)", "選項(類別)"],
  indivNote: ["個別輔導備註"],
  serviceItem: ["相關服務", "服務項目"], 
  target: ["對象", "服務對象"],
  maleCount: ["男", "服務人次(生理男)"],
  femaleCount: ["女", "服務人次(生理女)"],
  otherCount: ["其他", "服務人次(其他)"],
  note: ["備註", "相關服務備註"],
  grade: ["學生年級", "年級"],
  gender: ["學生性別", "性別"],
  identity: ["學生身分", "身分"],
  source: ["個案來源"],
  referral: ["轉介概況"],
  mainCat: ["個案類別(主)", "個案類別( 主)"],
  subCat: ["個案類別(副)"]
};

function getHeaderIndexMap_(sheet) {
  const lastCol = sheet.getLastColumn();
  if (lastCol === 0) return {};
  const headers = sheet.getRange(2, 1, 1, lastCol).getDisplayValues()[0];
  const map = {};
  headers.forEach((header, index) => {
    if (header) map[header.toString().trim()] = index;
  });
  return map;
}

function findColumnIndex_(frontendKey, headerMap) {
  const possibleNames = FIELD_MAPPING[frontendKey] || [];
  for (let name of possibleNames) {
    if (headerMap.hasOwnProperty(name)) return headerMap[name];
  }
  return -1; 
}

function parseSheetDate_(val) {
  if (val instanceof Date) return val;
  if (typeof val === 'string') {
    const m = val.trim().match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})$/);
    if (m) {
      return new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
    }
  }
  return val;
}

function toTimestampMs_(val) {
  if (val instanceof Date) return isNaN(val.getTime()) ? NaN : val.getTime();
  if (val === '' || val === null || val === undefined) return NaN;
  const s = String(val).trim();
  if (!s) return NaN;
  const zhMatch = s.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})\s*(上午|下午)?\s*(\d{1,2}):(\d{2})(?::(\d{2}))?$/);
  if (zhMatch) {
    let hour = Number(zhMatch[5]);
    const meridiem = zhMatch[4];
    if (meridiem === '下午' && hour < 12) hour += 12;
    if (meridiem === '上午' && hour === 12) hour = 0;
    const d = new Date(
      Number(zhMatch[1]),
      Number(zhMatch[2]) - 1,
      Number(zhMatch[3]),
      hour,
      Number(zhMatch[6]),
      Number(zhMatch[7] || 0)
    );
    if (!isNaN(d.getTime())) return d.getTime();
  }
  const parsed = new Date(s);
  return isNaN(parsed.getTime()) ? NaN : parsed.getTime();
}

function getLastDataRow_(sheet) {
  const sheetLastRow = sheet.getLastRow();
  if (sheetLastRow < 3) return 2;
  const vals = sheet.getRange(3, 1, sheetLastRow - 2, 3).getValues();
  for (let i = vals.length - 1; i >= 0; i--) {
    if (vals[i][0] !== '' || vals[i][1] !== '' || vals[i][2] !== '') {
      return i + 3;
    }
  }
  return 2;
}

// ==========================================
// 🌟 核心功能：讀取與寫入列表
// ==========================================
function getListData() {
  try {
    ensureFormSubmitTrigger_();

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(SHEET_NAME);
    if (!sheet) return { error: `找不到『${SHEET_NAME}』工作表` };

    const lastRow = sheet.getLastRow();
    const lastCol = sheet.getLastColumn();
    if (lastRow < 3) return [];

    const headerMap = getHeaderIndexMap_(sheet);
    const dataValues = sheet.getRange(3, 1, lastRow - 2, lastCol).getDisplayValues();
    
    const records = [];
    for (let i = 0; i < dataValues.length; i++) {
      const row = dataValues[i];
      let record = { rowIndex: i + 3 }; 
      
      for (let key in FIELD_MAPPING) {
        let colIndex = findColumnIndex_(key, headerMap);
        record[key] = colIndex !== -1 ? row[colIndex] : "";
      }
      
      if (!record.studentName && !record.date) continue;
      records.push(record);
    }
    return records;
  } catch (e) {
    return { error: "讀取資料錯誤：" + e.message };
  }
}

// 🌟 列表寫入／修改統一套用字體 Noto Sans TC、水平垂直置中與日期 yyyy/MM/dd 格式
function formatListRowRange_(range) {
  try {
    range.setFontFamily('Noto Sans TC')
      .setHorizontalAlignment('center')
      .setVerticalAlignment('middle');
    const sheet = range.getSheet();
    if (sheet && range.getColumn() === 1 && range.getNumColumns() >= 2) {
      const headerMap = getHeaderIndexMap_(sheet);
      const dateColIdx = findColumnIndex_('date', headerMap);
      const dateCol1Based = (dateColIdx !== -1) ? (dateColIdx + 1) : 2;
      if (dateCol1Based <= range.getNumColumns()) {
        sheet.getRange(range.getRow(), dateCol1Based, range.getNumRows(), 1).setNumberFormat('yyyy/MM/dd');
      }
    }
  } catch (_) {}
}

// 🌟 自動排序與格式整理：
// 1. 分類為「時間戳記空白」與「時間戳記非空白」兩群：
//    - 空白時間戳記的資料列置於最上方（第 3 列起），維持原本相對順序
//    - 所有有時間戳記的列集中於下方，依時間戳記由最舊到最新（升序）排列；同時間戳記再依日期、學生代號升序
// 2. 只針對「時間戳記非空白」的列：統一 Noto Sans TC、水平／垂直置中、日期 yyyy/MM/dd
function sortListSheetByDate_(sheet) {
  try {
    if (!sheet) return;
    const lastDataRow = getLastDataRow_(sheet);
    if (lastDataRow < 3) return;
    const lastCol = sheet.getLastColumn();
    if (lastCol <= 0) return;

    const headerMap = getHeaderIndexMap_(sheet);
    const tsColIdx = headerMap.hasOwnProperty('時間戳記') ? headerMap['時間戳記'] : 0;
    const dateColIdx = findColumnIndex_('date', headerMap);
    const resolvedDateColIdx = (dateColIdx !== -1) ? dateColIdx : 1;
    const dateCol1Based = resolvedDateColIdx + 1;
    const stuColIdx = findColumnIndex_('studentName', headerMap);
    const resolvedStuColIdx = (stuColIdx !== -1) ? stuColIdx : 2;

    const totalRows = lastDataRow - 2;
    const dataRange = sheet.getRange(3, 1, totalRows, lastCol);
    const values = dataRange.getValues();
    const formulas = dataRange.getFormulas();

    const blankTsDataRows = [];
    const emptyRows = [];
    const tsRows = [];
    let anyChanged = false;

    for (let i = 0; i < values.length; i++) {
      const rowVals = values[i];
      const rowFormulas = formulas[i];
      const mergedRow = rowVals.map((val, c) => (rowFormulas[c] ? rowFormulas[c] : val));

      const tsVal = rowVals[tsColIdx];
      const hasTs = (tsVal instanceof Date && !isNaN(tsVal.getTime())) ||
        (tsVal !== '' && tsVal !== null && tsVal !== undefined && String(tsVal).trim() !== '');

      if (hasTs) {
        if (!rowFormulas[resolvedDateColIdx] && typeof rowVals[resolvedDateColIdx] === 'string' && rowVals[resolvedDateColIdx].trim()) {
          const parsedDate = parseSheetDate_(rowVals[resolvedDateColIdx]);
          if (parsedDate instanceof Date && !isNaN(parsedDate.getTime())) {
            mergedRow[resolvedDateColIdx] = parsedDate;
            anyChanged = true;
          }
        }
        tsRows.push({
          row: mergedRow,
          tsMs: toTimestampMs_(tsVal),
          tsText: String(tsVal).trim(),
          dateMs: toTimestampMs_(parseSheetDate_(mergedRow[resolvedDateColIdx])),
          stu: String(rowVals[resolvedStuColIdx] || '').trim(),
          origIdx: i
        });
      } else {
        const hasAnyContent = mergedRow.some(cell => cell !== '' && cell !== null && cell !== undefined && String(cell).trim() !== '');
        if (hasAnyContent) {
          blankTsDataRows.push({ row: mergedRow, origIdx: i });
        } else {
          emptyRows.push({ row: mergedRow, origIdx: i });
        }
      }
    }

    if (tsRows.length === 0) return;

    tsRows.sort((a, b) => {
      const aHasMs = !isNaN(a.tsMs);
      const bHasMs = !isNaN(b.tsMs);
      if (aHasMs && bHasMs && a.tsMs !== b.tsMs) return a.tsMs - b.tsMs;
      if (aHasMs !== bHasMs) return aHasMs ? -1 : 1;
      if (!aHasMs && !bHasMs && a.tsText !== b.tsText) return a.tsText.localeCompare(b.tsText, 'zh-Hant');

      const aDateOk = !isNaN(a.dateMs);
      const bDateOk = !isNaN(b.dateMs);
      if (aDateOk && bDateOk && a.dateMs !== b.dateMs) return a.dateMs - b.dateMs;
      if (aDateOk !== bDateOk) return aDateOk ? -1 : 1;

      if (a.stu !== b.stu) return a.stu.localeCompare(b.stu, 'zh-Hant');
      return a.origIdx - b.origIdx;
    });

    const combined = blankTsDataRows.concat(tsRows, emptyRows);
    for (let i = 0; i < combined.length; i++) {
      if (combined[i].origIdx !== i) {
        anyChanged = true;
        break;
      }
    }

    if (anyChanged) {
      dataRange.setValues(combined.map(item => item.row));
    }

    const tsStartRow = 3 + blankTsDataRows.length;
    const tsRange = sheet.getRange(tsStartRow, 1, tsRows.length, lastCol);
    formatListRowRange_(tsRange);
    sheet.getRange(tsStartRow, dateCol1Based, tsRows.length, 1).setNumberFormat('yyyy/MM/dd');
  } catch (e) {
    console.error('自動排序列表失敗：', e);
  }
}

function addRecord(data) {
  ensureFormSubmitTrigger_();
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
    if (!sheet) throw new Error(`找不到『${SHEET_NAME}』工作表`);
    
    const headerMap = getHeaderIndexMap_(sheet);
    const lastCol = sheet.getLastColumn();
    const lastDataRow = getLastDataRow_(sheet);
    const targetRow = lastDataRow + 1;
    
    let newRowData = new Array(lastCol).fill("");
    
    const tsColIdx = headerMap.hasOwnProperty('時間戳記') ? headerMap['時間戳記'] : 0;
    newRowData[tsColIdx] = new Date();
    
    for (let key in data) {
      let colIndex = findColumnIndex_(key, headerMap);
      if (colIndex !== -1) {
        newRowData[colIndex] = (key === 'date') ? parseSheetDate_(data[key]) : data[key];
      }
    }
    
    if (targetRow > sheet.getMaxRows()) {
      sheet.insertRowAfter(sheet.getMaxRows());
    }
    
    const targetRange = sheet.getRange(targetRow, 1, 1, lastCol);
    if (lastDataRow >= 3) {
      sheet.getRange(lastDataRow, 1, 1, lastCol).copyTo(
        targetRange,
        SpreadsheetApp.CopyPasteType.PASTE_FORMAT,
        false
      );
    }
    
    targetRange.setValues([newRowData]);
    formatListRowRange_(targetRange);
    sortListSheetByDate_(sheet);
    return "新增成功";
  } finally {
    lock.releaseLock();
  }
}

function updateRecord(rowIndex, data) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  if (!sheet) throw new Error(`找不到『${SHEET_NAME}』工作表`);

  const targetRow = Number(rowIndex);
  const lastCol = sheet.getLastColumn();
  const headerMap = getHeaderIndexMap_(sheet);
  const targetRange = sheet.getRange(targetRow, 1, 1, lastCol);
  
  const existingValues = targetRange.getValues()[0];
  const existingFormulas = targetRange.getFormulas()[0];
  
  for (let key in data) {
    let colIndex = findColumnIndex_(key, headerMap);
    if (colIndex !== -1) {
      if (!existingFormulas[colIndex]) {
        existingValues[colIndex] = (key === 'date') ? parseSheetDate_(data[key]) : data[key];
      }
    }
  }
  
  targetRange.setValues([existingValues]);
  formatListRowRange_(targetRange);
  sortListSheetByDate_(sheet);
  return "更新成功";
}

function deleteRecord(rowIndex) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  sheet.deleteRow(Number(rowIndex));
  return "刪除成功";
}

// 🌟 刪除一筆並回傳完整快照（供側邊欄「↶ 上一步」完整復原）
function deleteRecordWithSnapshot(rowIndex) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
    if (!sheet) throw new Error(`找不到『${SHEET_NAME}』工作表`);
    const targetRow = Number(rowIndex);
    const lastCol = sheet.getLastColumn();
    const rawVals = sheet.getRange(targetRow, 1, 1, lastCol).getValues()[0];
    const formulas = sheet.getRange(targetRow, 1, 1, lastCol).getFormulas()[0];

    const snapshot = rawVals.map((v, idx) => {
      if (formulas[idx]) return { t: 'formula', v: formulas[idx] };
      if (v instanceof Date) return { t: 'date', v: v.getTime() };
      return { t: 'raw', v: v };
    });

    sheet.deleteRow(targetRow);
    return { ok: true, deletedRowIndex: targetRow, snapshot: snapshot };
  } finally {
    lock.releaseLock();
  }
}

// 🌟 復原剛刪除的紀錄回原本列位置
function restoreDeletedRecord(rowIndex, snapshot) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
    if (!sheet) throw new Error(`找不到『${SHEET_NAME}』工作表`);
    const targetRow = Math.max(3, Number(rowIndex));
    const numCols = snapshot.length;

    if (targetRow <= sheet.getMaxRows()) {
      sheet.insertRowBefore(targetRow);
    } else {
      sheet.insertRowAfter(sheet.getMaxRows());
    }

    const fmtRefRow = (targetRow + 1 <= sheet.getMaxRows()) ? targetRow + 1 : Math.max(3, targetRow - 1);
    if (fmtRefRow >= 3 && fmtRefRow !== targetRow) {
      sheet.getRange(fmtRefRow, 1, 1, numCols).copyTo(
        sheet.getRange(targetRow, 1, 1, numCols),
        SpreadsheetApp.CopyPasteType.PASTE_FORMAT,
        false
      );
    }

    const restoredRow = snapshot.map(item => {
      if (!item) return '';
      if (item.t === 'formula') return item.v;
      if (item.t === 'date') return new Date(item.v);
      return item.v;
    });
    const restoredRange = sheet.getRange(targetRow, 1, 1, numCols);
    restoredRange.setValues([restoredRow]);
    formatListRowRange_(restoredRange);
    return { ok: true, restoredRowIndex: targetRow };
  } finally {
    lock.releaseLock();
  }
}

// 🌟 複製一筆：於對應列的「上方」插入一列並完整複製原本那一列
function duplicateRecord(rowIndex) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
    if (!sheet) throw new Error(`找不到『${SHEET_NAME}』工作表`);
    const targetRow = Number(rowIndex);
    if (targetRow < 3) throw new Error('無效的資料列位置');
    const lastCol = sheet.getLastColumn();

    // 在原本列的上方插入一列（原列順移至 targetRow + 1）
    sheet.insertRowBefore(targetRow);
    const sourceRange = sheet.getRange(targetRow + 1, 1, 1, lastCol);
    const destRange = sheet.getRange(targetRow, 1, 1, lastCol);
    sourceRange.copyTo(destRange, SpreadsheetApp.CopyPasteType.PASTE_NORMAL, false);
    formatListRowRange_(destRange);

    return { ok: true, insertedRowIndex: targetRow };
  } finally {
    lock.releaseLock();
  }
}

function bulkUpdateStudentName(oldName, newName) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  const headerMap = getHeaderIndexMap_(sheet);
  
  const colIndex = findColumnIndex_('studentName', headerMap);
  if (colIndex === -1) return { error: "找不到學生姓名或代號的標題，請檢查標題列。" };
  
  const lastRow = sheet.getLastRow();
  if (lastRow < 3) return { count: 0, message: "沒有資料可修改" };
  
  const nameRange = sheet.getRange(3, colIndex + 1, lastRow - 2, 1);
  const nameValues = nameRange.getValues();
  let count = 0;
  
  for (let i = 0; i < nameValues.length; i++) {
    if (nameValues[i][0].toString().trim() === oldName) {
      nameValues[i][0] = newName;
      count++;
    }
  }
  
  if (count > 0) {
    nameRange.setValues(nameValues);
    formatListRowRange_(nameRange);
    return { count: count, message: `成功將 ${count} 筆「${oldName}」修改為「${newName}」！` };
  } else {
    return { count: 0, message: `找不到任何代號為「${oldName}」的紀錄。` };
  }
}

// ==========================================
// 🌟 動態下拉選單來源 (自動從「不要碰我!」抓取)
// ==========================================
function getDropdownOptions() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('不要碰我!'); 
    
    if (!sheet) {
      return { error: "找不到『不要碰我!』工作表，無法載入選項" };
    }

    const lastCol = sheet.getLastColumn();
    const lastRow = sheet.getLastRow();
    
    const options = {
      service: [], target: [], grade: [], studentId: [], 
      source: [], referral: [], mainCategory: [], subCategory: []
    };
    
    if (lastCol === 0 || lastRow < 3) return options; 

    const headers = sheet.getRange(2, 1, 1, lastCol).getDisplayValues()[0];
    const dataValues = sheet.getRange(3, 1, lastRow - 2, lastCol).getDisplayValues();

    const keywordMapping = {
      service: ["相關服務", "服務項目", "項目"], 
      target: ["服務對象", "對象"],
      grade: ["學生年級", "年級"],
      studentId: ["學生身分", "身分", "學生身份"], 
      source: ["個案來源", "來源"],
      referral: ["轉介概況", "轉介"],
      mainCategory: ["個案類別(主)", "個案類別( 主)"],
      subCategory: ["個案類別(副)"]
    };

    const colIndexes = {};
    for (let key in keywordMapping) {
      colIndexes[key] = -1; 
      for (let name of keywordMapping[key]) {
        let idx = headers.findIndex(h => h.toString().trim() === name);
        if (idx !== -1) {
          colIndexes[key] = idx;
          break; 
        }
      }
    }

    dataValues.forEach(row => {
      for (let key in colIndexes) {
        let colIdx = colIndexes[key];
        if (colIdx !== -1) {
          let val = row[colIdx].toString().trim();
          if (val !== "" && !options[key].includes(val)) {
            options[key].push(val);
          }
        }
      }
    });

    return options;
  } catch (e) {
    return { error: "載入選項失敗：" + e.message };
  }
}

// 🌟 功能導覽小助手「波編」：偵測此帳號是否為第一次開啟新版（v6）工具
function isFirstTimeNewVersionUser_() {
  try {
    const done = PropertiesService.getUserProperties().getProperty('bobian_tour_v6_done');
    return done !== '1';
  } catch (_) {
    return false;
  }
}

function markBobianTourCompleted() {
  try {
    PropertiesService.getUserProperties().setProperty('bobian_tour_v6_done', '1');
    return { ok: true };
  } catch (e) {
    return { ok: false, error: e.message };
  }
}

function resetBobianTourStatus() {
  try {
    PropertiesService.getUserProperties().deleteProperty('bobian_tour_v6_done');
    return { ok: true };
  } catch (e) {
    return { ok: false, error: e.message };
  }
}

// 🌟 側邊欄隱藏彩蛋（連點版本號 5 下）：在「正式版頻道 (main)」與「測試版頻道 (dev)」之間自由切換並立即熱重載
// 進入測試版頻道需驗證通關密碼（gogogo）
function switchCoreChannelFromSidebar(targetChannel, password) {
  try {
    const ch = (String(targetChannel || '').trim() === 'dev') ? 'dev' : 'main';
    if (ch === 'dev' && String(password || '').trim() !== 'gogogo') {
      return { ok: false, error: '通關密碼錯誤，無法切換至測試版頻道' };
    }
    const docProps = PropertiesService.getDocumentProperties();
    if (ch === 'dev') {
      docProps.setProperty('core_channel', 'dev');
    } else {
      docProps.deleteProperty('core_channel');
    }
    try {
      const sc = CacheService.getScriptCache();
      sc.removeAll(['manifest_main', 'manifest_dev']);
    } catch (_) {}

    return { ok: true, channel: ch };
  } catch (e) {
    return { ok: false, error: '切換頻道失敗：' + e.message };
  }
}