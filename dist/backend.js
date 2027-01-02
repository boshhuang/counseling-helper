"use strict";
// ===== FILE: SysConfig.js =====
// =========================================================================
// 🌟 隱藏設定工作表「⚙️系統設定」管理中心 (SysConfig.js - v6.2)
// - 將所有「側邊欄專用、原工作表無儲存格」的偏好與規則集中存於隱藏工作表「⚙️系統設定」
// - 優點：
//   1. 搬移新版本試算表（🚚搬資料）時會自動整張搬走，老師完全不必重新設定
//   2. 管理者一鍵清理（AdminReset.js）時可精準清空個資、保留預設樣式
//   3. 自動相容並無縫移轉先前暫存在 DocumentProperties 的舊設定
// =========================================================================

const SYS_CONFIG_SHEET_NAME = '⚙️系統設定';

function getOrCreateSysConfigSheet_(ss, createIfMissing) {
  const spreadsheet = ss || SpreadsheetApp.getActiveSpreadsheet();
  let sheet = spreadsheet.getSheetByName(SYS_CONFIG_SHEET_NAME);
  if (!sheet && createIfMissing !== false) {
    sheet = spreadsheet.insertSheet(SYS_CONFIG_SHEET_NAME);
    sheet.getRange('A1:D1').setValues([['設定鍵 (Key)', '說明', 'JSON 設定內容', '最後更新時間']]);
    sheet.getRange('A1:D1').setFontWeight('bold').setBackground('#e8eef5');
    sheet.setFrozenRows(1);
    sheet.setColumnWidth(1, 180);
    sheet.setColumnWidth(2, 220);
    sheet.setColumnWidth(3, 520);
    sheet.setColumnWidth(4, 160);
    try {
      sheet.hideSheet();
    } catch (_) {}
  }
  return sheet;
}

/**
 * 讀取指定 key 的 JSON 設定；若尚未寫入工作表且提供 legacyPropKey，會自動從 DocumentProperties 移轉過來
 */
function readSysConfigJson_(key, defaultObj, legacyPropKey) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = getOrCreateSysConfigSheet_(ss, false);

  if (sheet) {
    const lastRow = sheet.getLastRow();
    if (lastRow >= 2) {
      const rows = sheet.getRange(2, 1, lastRow - 1, 3).getValues();
      for (let i = 0; i < rows.length; i++) {
        if (String(rows[i][0] || '').trim() === key) {
          const raw = String(rows[i][2] || '').trim();
          if (raw) {
            try {
              return JSON.parse(raw);
            } catch (_) {}
          }
          break;
        }
      }
    }
  }

  // 自動向後相容：若以前存在 DocumentProperties，讀出後自動升遷到「⚙️系統設定」工作表
  if (legacyPropKey) {
    try {
      const legacyRaw = PropertiesService.getDocumentProperties().getProperty(legacyPropKey);
      if (legacyRaw) {
        const parsed = JSON.parse(legacyRaw);
        writeSysConfigJson_(key, '由舊版後台設定自動移轉', parsed);
        return parsed;
      }
    } catch (_) {}
  }

  return defaultObj;
}

/**
 * 寫入（新增或更新）指定 key 的 JSON 設定到隱藏工作表「⚙️系統設定」
 */
function writeSysConfigJson_(key, description, obj) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = getOrCreateSysConfigSheet_(ss, true);
    const tz = ss.getSpreadsheetTimeZone() || 'Asia/Taipei';
    const nowStr = Utilities.formatDate(new Date(), tz, 'yyyy/MM/dd HH:mm:ss');
    const jsonStr = JSON.stringify(obj);

    const lastRow = sheet.getLastRow();
    let foundRow = -1;
    if (lastRow >= 2) {
      const keys = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
      for (let i = 0; i < keys.length; i++) {
        if (String(keys[i][0] || '').trim() === key) {
          foundRow = 2 + i;
          break;
        }
      }
    }

    if (foundRow !== -1) {
      sheet.getRange(foundRow, 2, 1, 3).setValues([[description || '', jsonStr, nowStr]]);
    } else {
      sheet.getRange(Math.max(lastRow + 1, 2), 1, 1, 4).setValues([[key, description || '', jsonStr, nowStr]]);
    }

    // 確保保持隱藏狀態不干擾日常使用
    if (!sheet.isSheetHidden()) {
      try {
        const active = ss.getActiveSheet();
        if (active && active.getSheetId() !== sheet.getSheetId()) {
          sheet.hideSheet();
        }
      } catch (_) {}
    }
    return true;
  } catch (e) {
    Logger.log('writeSysConfigJson_ 寫入失敗：' + e.message);
    return false;
  } finally {
    lock.releaseLock();
  }
}

/**
 * 刪除指定 key（供管理者一鍵清理用）
 */
function deleteSysConfigKey_(key) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = getOrCreateSysConfigSheet_(ss, false);
  if (!sheet) return false;
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return false;
  const keys = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  for (let i = keys.length - 1; i >= 0; i--) {
    if (String(keys[i][0] || '').trim() === key) {
      sheet.deleteRow(2 + i);
      return true;
    }
  }
  return false;
}

/**
 * 搬移舊試算表的「⚙️系統設定」至新試算表（由 MoveData.js 自動呼叫）
 */
function smartMoveSysConfig_(oldSS, newSS) {
  try {
    const oldSheet = oldSS.getSheetByName(SYS_CONFIG_SHEET_NAME);
    if (!oldSheet) return 0;
    const lastRow = oldSheet.getLastRow();
    if (lastRow < 2) return 0;

    const oldRows = oldSheet.getRange(2, 1, lastRow - 1, 4).getValues()
      .filter(r => String(r[0] || '').trim() !== '');
    if (oldRows.length === 0) return 0;

    const newSheet = getOrCreateSysConfigSheet_(newSS, true);
    const newLast = newSheet.getLastRow();
    const existingKeys = {};
    if (newLast >= 2) {
      const kVals = newSheet.getRange(2, 1, newLast - 1, 1).getValues();
      kVals.forEach((r, idx) => {
        const k = String(r[0] || '').trim();
        if (k) existingKeys[k] = 2 + idx;
      });
    }

    let movedCount = 0;
    oldRows.forEach(row => {
      const k = String(row[0] || '').trim();
      if (!k) return;
      if (existingKeys[k]) {
        newSheet.getRange(existingKeys[k], 1, 1, 4).setValues([row]);
      } else {
        const targetR = Math.max(newSheet.getLastRow() + 1, 2);
        newSheet.getRange(targetR, 1, 1, 4).setValues([row]);
        existingKeys[k] = targetR;
      }
      movedCount++;
    });

    try {
      if (!newSheet.isSheetHidden()) newSheet.hideSheet();
    } catch (_) {}
    return movedCount;
  } catch (e) {
    Logger.log('smartMoveSysConfig_ 搬移略過：' + e.message);
    return 0;
  }
}


// ===== FILE: AdminReset.js =====
// =========================================================================
// 🌟 管理者發布前「一鍵清除所有資料並切換至歡迎頁」工具 (AdminReset.js)
// - 用途：開發者／管理者於分享新版空白工具前，一鍵清空所有測試資料與產出表，
//         並隱藏除「🎉歡迎頁」外的所有工作表，最後彈出 M3 清理檢核清單供人工覆核。
// - 執行方式：於 Apps Script 編輯器直接執行 adminResetAllDataForDistribution()
// =========================================================================

const WELCOME_SHEET_NAME = '🎉歡迎頁';
const CORE_REVEAL_SHEET_NAMES = ['🚚搬資料', '📋列表', '⌛填報', '🧮統計', '📋個別', '✅資料', '📢通知'];

/**
 * 🌟 新使用者於「🎉歡迎頁」點擊啟用並完成授權後，自動展開 7 張核心工作表並隱藏歡迎頁
 */
function revealCoreSheetsFromWelcome_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let firstTarget = null;

  CORE_REVEAL_SHEET_NAMES.forEach(name => {
    const sh = ss.getSheetByName(name);
    if (sh) {
      sh.showSheet();
      if (!firstTarget && name === '🚚搬資料') firstTarget = sh;
    }
  });

  if (!firstTarget) {
    firstTarget = ss.getSheetByName('📋列表') || ss.getSheets()[0];
  }
  if (firstTarget) {
    ss.setActiveSheet(firstTarget);
  }

  // 隱藏歡迎頁（讓使用者之後不再看到歡迎頁）
  const welcomeSheet = ss.getSheetByName(WELCOME_SHEET_NAME);
  if (welcomeSheet && firstTarget && welcomeSheet.getSheetId() !== firstTarget.getSheetId()) {
    try {
      welcomeSheet.hideSheet();
    } catch (_) {}
  }

  SpreadsheetApp.flush();
}

function adminResetTemplateForRelease() {
  return adminResetAllDataForDistribution();
}

/**
 * 🌟 管理者專用：一鍵清除所有工作表手動填入的測試資料、刪除測試月報表、隱藏所有工作表只留「🎉歡迎頁」
 */
function adminResetAllDataForDistribution() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const reportLines = [];

  const logItem = (sheetLabel, detail) => {
    reportLines.push(`• <strong>${sheetLabel}</strong>：${detail}`);
    Logger.log(`[AdminReset] ${sheetLabel}: ${detail}`);
  };

  // 1. 📋列表：從第 3 列起刪除所有資料列
  const listSheet = ss.getSheetByName('📋列表');
  if (listSheet) {
    const lastRow = listSheet.getLastRow();
    let deletedCount = 0;
    if (lastRow >= 3) {
      deletedCount = lastRow - 2;
      // 若資料已填滿至最後一列，先補一空列再刪除，避免試算表保護所有列不得刪光的限制
      if (listSheet.getMaxRows() <= lastRow) {
        listSheet.insertRowAfter(lastRow);
      }
      listSheet.deleteRows(3, deletedCount);
    }
    logItem('📋列表', deletedCount > 0 ? `已從第 3 列起刪除 ${deletedCount} 列資料` : '第 3 列起原無資料');
  }

  // 2. ✅資料：清除課堂時間 D10:E21、解除 A 欄篩選、清除 F26:G（名稱轉換與導師），並將 D26:D 還原自動編號公式
  const dataSheet = ss.getSheetByName('✅資料');
  if (dataSheet) {
    dataSheet.getRange('D10:E21').clearContent();
    try {
      const flt = dataSheet.getFilter();
      if (flt) flt.setColumnFilterCriteria(1, SpreadsheetApp.newFilterCriteria().build());
    } catch (_) {}
    const maxR = dataSheet.getMaxRows();
    if (maxR >= 26) {
      dataSheet.getRange(26, 6, maxR - 25, 2).clearContent(); // F26:G
      // 若 D26:D 有被手動覆蓋的純文字編號，清回原公式
      const dFormulas = dataSheet.getRange(26, 4, Math.min(maxR - 25, 300), 1).getFormulas();
      const dVals = dataSheet.getRange(26, 4, Math.min(maxR - 25, 300), 1).getValues();
      let restoredD = 0;
      for (let i = 0; i < dVals.length; i++) {
        if (!dFormulas[i][0] && String(dVals[i][0] || '').trim() !== '') {
          dataSheet.getRange(26 + i, 4).setFormula(`=自動編號($E${26 + i})`);
          restoredD++;
        }
      }
      logItem('✅資料', `已清除課堂時間 (D10:E21)、名稱轉換與導師 (F26:G${maxR})、重設篩選${restoredD > 0 ? `，並還原 ${restoredD} 筆自訂編號公式` : ''}`);
    } else {
      logItem('✅資料', '已清除課堂時間 (D10:E21) 並重設篩選');
    }
  }

  // 3. ⌛填報：清除 E4:F8（起訖日期、顯示名稱、編碼、身分）與 I5:O11（夥伴合併區）
  const fillSheet = ss.getSheetByName('⌛填報');
  if (fillSheet) {
    fillSheet.getRange('E4:F8').clearContent();
    fillSheet.getRange('I5:O11').clearContent();
    logItem('⌛填報', '已清除日期/個人設定 (E4:F8) 與夥伴合併清單 (I5:O11)');
  }

  // 4. 🧮統計：清除 E4:G8 操作選項
  const statsSheet = ss.getSheetByName('🧮統計');
  if (statsSheet) {
    statsSheet.getRange('E4:G8').clearContent();
    logItem('🧮統計', '已清除操作選項 (E4:G8)');
  }

  // 5. 📋個別：清除 F4、F5:F6、H5:H6 操作選項
  const indivSheet = ss.getSheetByName('📋個別');
  if (indivSheet) {
    indivSheet.getRange('F4').clearContent();
    indivSheet.getRange('F5:F6').clearContent();
    indivSheet.getRange('H5:H6').clearContent();
    logItem('📋個別', '已清除顯示名稱、起訖日期、學生代號與人次性別 (F4、F5:F6、H5:H6)');
  }

  // 6. 📢通知：清除 E5（日期）、H6:L25（課表含動態擴充節次）、Q5:Q54（座號）、V5:V54（諮商室）
  const noticeSheet = ss.getSheetByName('📢通知');
  if (noticeSheet) {
    noticeSheet.getRange('E5').clearContent();
    noticeSheet.getRange('H6:L25').clearContent();
    noticeSheet.getRange('Q5:Q54').clearContent();
    noticeSheet.getRange('V5:V54').clearContent();
    logItem('📢通知', '已清除日期 (E5)、下週排課表 (H6:L25)、座號 (Q5:Q54) 與諮商室 (V5:V54)');
  }

  // 7. 🚚搬資料：清除 B7（舊試算表網址）
  const moveSheet = ss.getSheetByName('🚚搬資料');
  if (moveSheet) {
    moveSheet.getRange('B7').clearContent();
    logItem('🚚搬資料', '已清除舊試算表網址 (B7)');
  }

  // 7.5 📝 連結的 Google 表單：清除「學生代號」題目的所有選項
  try {
    const formUrl = ss.getFormUrl();
    if (!formUrl) {
      logItem('📝 連結表單', '此試算表未連結 Google 表單，略過');
    } else {
      const form = FormApp.openByUrl(formUrl);
      const items = form.getItems();
      let foundItem = null;
      for (let i = 0; i < items.length; i++) {
        if (String(items[i].getTitle() || '').trim() === '學生代號') {
          foundItem = items[i];
          break;
        }
      }
      if (!foundItem) {
        logItem('📝 連結表單', `已開啟「${form.getTitle()}」，但找不到「學生代號」題目`);
      } else {
        const iType = foundItem.getType();
        if (iType === FormApp.ItemType.LIST || iType === FormApp.ItemType.MULTIPLE_CHOICE) {
          const typedItem = (iType === FormApp.ItemType.LIST) ? foundItem.asListItem() : foundItem.asMultipleChoiceItem();
          const oldCount = typedItem.getChoices().length;
          let clearedMode = '';
          try {
            typedItem.setChoiceValues([]);
            clearedMode = '已完全清空選項';
          } catch (_) {
            // Google 表單下拉／單選題至少需保留 1 個預設佔位選項
            typedItem.setChoiceValues(['選項 1']);
            clearedMode = '已重設為預設空白佔位（選項 1）';
          }
          logItem('📝 連結表單', `「${form.getTitle()}」的「學生代號」原有 ${oldCount} 個選項，${clearedMode}`);
        } else {
          logItem('📝 連結表單', `「${form.getTitle()}」的「學生代號」題型非下拉／單選，無需清除選項`);
        }
      }
    }
  } catch (e) {
    logItem('📝 連結表單', '清除表單「學生代號」選項略過：' + e.message);
  }

  // 8. 刪除所有已產出的測試月報表（F1 === '✅月報表' 且非 ✅temp）
  const deletedMonths = [];
  const allSheetsSnapshot = ss.getSheets().slice();
  allSheetsSnapshot.forEach(sh => {
    if (isMonthReportSheet_(sh)) {
      deletedMonths.push(sh.getName());
      ss.deleteSheet(sh);
    }
  });
  if (deletedMonths.length > 0) {
    logItem('📄測試月報表', `已刪除 ${deletedMonths.length} 張月報表（${deletedMonths.join('、')}），完整保留「✅temp」範本`);
  } else {
    logItem('📄測試月報表', '無需刪除（未發現測試月報表）');
  }

  // 9. 清理隱藏工作表「⚙️系統設定」中的個人/測試資訊（保留通知單版面字級設定）與 DocumentProperties 暫存
  try {
    let sysCleaned = [];
    if (typeof deleteSysConfigKey_ === 'function') {
      if (deleteSysConfigKey_('notice_student_meta')) sysCleaned.push('通知學生記憶');
      if (deleteSysConfigKey_('notice_slot_meta')) sysCleaned.push('課表通知單類型與團體名單');
      if (deleteSysConfigKey_('notice_extra_entries')) sysCleaned.push('獨立新增場次清單');
      if (deleteSysConfigKey_('notice_group_entries')) sysCleaned.push('小團體通知單清單');
      if (deleteSysConfigKey_('notice_class_entries')) sysCleaned.push('班級輔導通知單清單');
      if (deleteSysConfigKey_('list_calendar_sync')) sysCleaned.push('列表日曆來源與規則');
      if (deleteSysConfigKey_('cal_name_mappings')) sysCleaned.push('活動名稱與學生代號對照表');
      // 清理定期 Email 提醒確認表單與排程觸發器
      try {
        const remCfg = (typeof readSysConfigJson_ === 'function') ? readSysConfigJson_('email_reminder_config', null) : null;
        if (remCfg && remCfg.confirmFormId) {
          try { DriveApp.getFileById(remCfg.confirmFormId).setTrashed(true); } catch (_) {}
        }
        ScriptApp.getProjectTriggers().forEach(t => {
          const fn = t.getHandlerFunction();
          const et = (typeof t.getEventType === 'function') ? t.getEventType() : null;
          if (fn === 'onEmailReminderTimerTrigger_' || fn === 'onConfirmFormSubmitTrigger_' ||
              (fn === 'onSpreadsheetOpenTrigger_' && et === ScriptApp.EventType.CLOCK)) {
            try { ScriptApp.deleteTrigger(t); } catch (_) {}
          }
        });
      } catch (_) {}
      if (deleteSysConfigKey_('email_reminder_config')) sysCleaned.push('定期 Email 提醒設定與確認表單');
      if (deleteSysConfigKey_('email_reminder_pending_batch')) sysCleaned.push('待確認 Email 填報批次');
    }
    if (typeof readSysConfigJson_ === 'function' && typeof writeSysConfigJson_ === 'function') {
      const ns = readSysConfigJson_('notice_settings', null);
      if (ns) {
        const defIllus = (typeof NOTICE_DEFAULT_ILLUSTRATION_URL === 'string') ? NOTICE_DEFAULT_ILLUSTRATION_URL : '';
        ns.schoolName = '';
        ns.counselorName = '';
        ns.illustrationUrl = defIllus;
        ns.defaultIllusVersion = 3;
        ns.noticeCalendarId = '';
        if (ns.defaultTemplates) {
          if (ns.defaultTemplates.person) ns.defaultTemplates.person.illustrationUrl = defIllus;
          if (ns.defaultTemplates.class) ns.defaultTemplates.class.illustrationUrl = defIllus;
        }
        if (ns.templates) {
          if (ns.templates.indiv) ns.templates.indiv.title = 'XX國小輔導室通知單';
          if (ns.templates.group) ns.templates.group.title = 'XX國小輔導室通知單';
          if (ns.templates.class) ns.templates.class.title = 'XX國小輔導室通知單';
        }
        if (Array.isArray(ns.categories)) {
          ns.categories.forEach(cat => {
            if (!cat || typeof cat !== 'object') return;
            cat.defaultMembers = [];
            cat.counselorName = '';
            cat.illustrationUrl = '';
            if (cat.template && typeof cat.template === 'object') {
              cat.template.title = 'XX國小輔導室通知單';
            }
          });
        }
        writeSysConfigJson_('notice_settings', '📢通知單基本設定與預設版面樣式', ns);
        sysCleaned.push('通知標題/老師姓名/插圖/日曆ID/記憶成員名單（保留字級與排版預設）');
      }
    }
    const props = PropertiesService.getDocumentProperties();
    const allProps = props.getProperties();
    let clearedPropCount = 0;
    Object.keys(allProps).forEach(k => {
      if (k.startsWith('rev_') || k.startsWith('fill_') || k.startsWith('diag_rec_') || k === 'notice_studio_settings_v1') {
        props.deleteProperty(k);
        clearedPropCount++;
      }
    });
    logItem('⚙️ 系統設定與暫存', `已清除 ${clearedPropCount} 筆暫存屬性${sysCleaned.length ? '，並清空「⚙️系統設定」內個人資料：' + sysCleaned.join('、') : ''}`);
  } catch (e) {
    logItem('⚙️ 系統設定與暫存', '清除略過：' + e.message);
  }

  // 10. 顯示「🎉歡迎頁」並隱藏其他所有工作表
  const welcomeSheet = ss.getSheetByName(WELCOME_SHEET_NAME);
  const hiddenSheets = [];
  if (welcomeSheet) {
    welcomeSheet.showSheet();
    ss.setActiveSheet(welcomeSheet);
    ss.getSheets().forEach(sh => {
      if (sh.getSheetId() !== welcomeSheet.getSheetId()) {
        try {
          if (!sh.isSheetHidden()) sh.hideSheet();
          hiddenSheets.push(sh.getName());
        } catch (_) {}
      }
    });
    logItem('🙈 工作表顯示狀態', `已將「${WELCOME_SHEET_NAME}」設為唯一顯示分頁，並隱藏其餘 ${hiddenSheets.length} 張工作表（${hiddenSheets.join('、')}）`);
  } else {
    logItem('⚠️ 歡迎頁提醒', `找不到名為「${WELCOME_SHEET_NAME}」的工作表，因此未執行隱藏其他工作表。`);
  }

  // 清除月報表快取與診斷暫存快取
  try {
    CacheService.getDocumentCache().removeAll(['month_sheets_v1', 'diag_until_v1', 'diag_passive_errs_v1']);
  } catch (_) {}
  SpreadsheetApp.flush();

  // 彈出 Material 3 清理檢核報告視窗（若在試算表 UI 執行）
  try {
    showM3Modal_({
      tone: 'teal',
      icon: 'cleaning_services',
      title: '一鍵清理完成！請人工檢核',
      bodyHtml: reportLines.join('<br>'),
      alignLeft: true,
      primaryLabel: '檢核完畢，關閉視窗',
      width: 520,
      height: 460
    });
  } catch (_) {}

  return { ok: true, reportLines: reportLines, hiddenSheets: hiddenSheets, deletedMonths: deletedMonths };
}


// ===== FILE: code.js =====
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
  const tpl = __createRemoteTemplate_('WelcomeSetupModal');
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
  const template = __createRemoteTemplate_('ListSidebar');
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
    const tmpl = __createRemoteTemplate_('NoticeBoardModal');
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
    const tmpl = __createRemoteTemplate_('MonthStudioModal');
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

    const tpl = __createRemoteTemplate_('CalendarSyncModal');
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
  const template = __createRemoteTemplate_('ListSidebar');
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
  return __createRemoteHtmlOutput_(filename).getContent();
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

// ===== FILE: DataMonth.js =====
// =========================================================================
// 🌟 ✅資料 & 📄月報表 側邊欄後端引擎 (DataMonth.js - v6.1)
// - ✅資料：課堂時間 (D10:E21)、名稱轉換 (D26:G) 雙向同步、篩選本學期、啟動月報表
// - 📄月報表：自動辨識任何改名後的月報表 (F1==="✅月報表")、雙向同步 F4:F6、
//            11+1 段落式待填卡片（同一列合併為一張卡、M欄原表備註唯讀顯示、
//            課堂時間下拉+自填、日期選單、手動區新增/刪除）、A4 完整 E:L 列印預覽
// =========================================================================

const DATA_SHEET_NAME = '✅資料';
const MONTH_DISPLAY_MODES = ['👶🏻學生代號', '🔄️名稱轉換', '🔢自動編號', '👥二專以上'];

// =========================================================================
// 1. ✅資料 工作表 API
// =========================================================================

function getDataPageInfo() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(DATA_SHEET_NAME);
    if (!sheet) return { error: `找不到「${DATA_SHEET_NAME}」工作表` };

    const tz = ss.getSpreadsheetTimeZone() || 'Asia/Taipei';

    const timeGrid = sheet.getRange('A10:E21').getValues();
    const timeDisplay = sheet.getRange('A10:E21').getDisplayValues();
    const periods = [];
    for (let i = 0; i < timeGrid.length; i++) {
      const label = String(timeDisplay[i][0] || '').trim();
      if (!label) continue;
      periods.push({
        rowIndex: 10 + i,
        label: label,
        start: formatTimeHm_(timeGrid[i][3], timeDisplay[i][3], tz),
        end: formatTimeHm_(timeGrid[i][4], timeDisplay[i][4], tz)
      });
    }

    const lastRow = sheet.getLastRow();
    const students = [];
    if (lastRow >= 26) {
      const numRows = lastRow - 25;
      const disp = sheet.getRange(26, 1, numRows, 7).getDisplayValues();
      const formulasD = sheet.getRange(26, 4, numRows, 1).getFormulas();
      for (let i = 0; i < disp.length; i++) {
        const studentId = String(disp[i][4] || '').trim();
        if (!studentId) continue;
        students.push({
          rowIndex: 26 + i,
          semesterTag: String(disp[i][0] || '').trim(),
          autoId: String(disp[i][3] || '').trim(),
          autoIdIsFormula: !!formulasD[i][0],
          studentId: studentId,
          displayName: String(disp[i][5] || '').trim(),
          teacher: String(disp[i][6] || '').trim()
        });
      }
    }

    const monthSheets = getVisibleMonthReportSheets_(ss, true);

    return {
      ok: true,
      periods: periods,
      students: students,
      monthSheets: monthSheets
    };
  } catch (e) {
    return { error: '讀取「✅資料」失敗：' + e.message };
  }
}

function updateDataStudentRow(payload) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(DATA_SHEET_NAME);
    if (!sheet) return { error: `找不到「${DATA_SHEET_NAME}」工作表` };

    const row = Number(payload.rowIndex);
    if (row < 26) return { error: '無效的列位置' };

    if (payload.autoIdChanged) {
      const newAutoId = String(payload.autoId || '').trim();
      if (newAutoId === '') {
        sheet.getRange(row, 4).setFormula(`=自動編號($E${row})`);
      } else {
        sheet.getRange(row, 4).setValue(newAutoId);
      }
    }

    sheet.getRange(row, 6, 1, 2).setValues([[
      String(payload.displayName || '').trim(),
      String(payload.teacher || '').trim()
    ]]);
    return { ok: true };
  } catch (e) {
    return { error: '儲存學生資料失敗：' + e.message };
  } finally {
    lock.releaseLock();
  }
}

function updateDataPeriods(periods) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(DATA_SHEET_NAME);
    if (!sheet) return { error: `找不到「${DATA_SHEET_NAME}」工作表` };

    (periods || []).forEach(p => {
      const r = Number(p.rowIndex);
      if (r < 10 || r > 21) return;
      const sRaw = String(p.start || '').trim();
      const eRaw = String(p.end || '').trim();
      if (!sRaw) sheet.getRange(r, 4).clearContent();
      else {
        const sVal = parseHmToTimeSerial_(sRaw);
        if (sVal !== null) sheet.getRange(r, 4).setValue(sVal);
      }
      if (!eRaw) sheet.getRange(r, 5).clearContent();
      else {
        const eVal = parseHmToTimeSerial_(eRaw);
        if (eVal !== null) sheet.getRange(r, 5).setValue(eVal);
      }
    });
    return { ok: true };
  } catch (e) {
    return { error: '更新課堂時間失敗：' + e.message };
  } finally {
    lock.releaseLock();
  }
}

/**
 * 單節課堂時間同步寫回「✅資料!D10:E21」（供通知單工作台直接編輯節次時間使用）
 */
function updateSingleDataPeriod(periodLabel, startHm, endHm) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(DATA_SHEET_NAME);
    if (!sheet) return { ok: false, error: `找不到「${DATA_SHEET_NAME}」工作表` };

    const norm = String(periodLabel || '').replace(/第|節/g, '').trim();
    const rowMap = {
      '早自修': 10, '早': 10,
      '1': 11, '一': 11,
      '2': 12, '二': 12,
      '3': 13, '三': 13,
      '4': 14, '四': 14,
      '午休': 15, '午': 15,
      '5': 16, '五': 16,
      '6': 17, '六': 17,
      '7': 18, '七': 18,
      '8': 19, '八': 19,
      '9': 20, '九': 20,
      '10': 21, '十': 21
    };
    const r = rowMap[norm];
    if (!r) {
      return { ok: false, error: `「✅資料」課堂時間表僅對應早自修～第10節（目前節次：${periodLabel}）` };
    }

    const sRaw = String(startHm || '').trim();
    const eRaw = String(endHm || '').trim();
    if (!sRaw) sheet.getRange(r, 4).clearContent();
    else {
      const sVal = parseHmToTimeSerial_(sRaw);
      if (sVal !== null) sheet.getRange(r, 4).setValue(sVal);
    }
    if (!eRaw) sheet.getRange(r, 5).clearContent();
    else {
      const eVal = parseHmToTimeSerial_(eRaw);
      if (eVal !== null) sheet.getRange(r, 5).setValue(eVal);
    }
    SpreadsheetApp.flush();
    if (typeof bumpSheetRevision_ === 'function') {
      bumpSheetRevision_('rev_data');
      bumpSheetRevision_('rev_notice');
    }
    return { ok: true, rowIndex: r, start: sRaw, end: eRaw };
  } catch (e) {
    return { ok: false, error: '更新節次時間失敗：' + e.message };
  } finally {
    lock.releaseLock();
  }
}

/**
 * 全工具共用：於任何介面直接新增或更新某學生的「名稱轉換」並同步寫回「✅資料!F」
 */
function upsertStudentConvertedName(studentId, convertedName) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const sid = String(studentId || '').trim();
    const conv = String(convertedName || '').trim();
    if (!sid) return { ok: false, error: '請先指定學生代號' };

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(DATA_SHEET_NAME);
    if (!sheet) return { ok: false, error: `找不到「${DATA_SHEET_NAME}」工作表` };

    const lastRow = sheet.getLastRow();
    if (lastRow < 26) {
      return { ok: false, error: '「✅資料」目前尚無學生名單（請先於「📋列表」新增紀錄）' };
    }

    const eVals = sheet.getRange(26, 5, lastRow - 25, 1).getDisplayValues();
    let hitRow = -1;
    for (let i = 0; i < eVals.length; i++) {
      if (String(eVals[i][0] || '').trim() === sid) {
        hitRow = 26 + i;
        break;
      }
    }
    if (hitRow === -1) {
      return { ok: false, error: `在「✅資料」找不到代號「${sid}」（請先於「📋列表」建立此代號的紀錄）` };
    }

    sheet.getRange(hitRow, 6).setValue(conv);
    SpreadsheetApp.flush();
    if (typeof bumpSheetRevision_ === 'function') {
      bumpSheetRevision_('rev_data');
      bumpSheetRevision_('rev_notice');
      bumpSheetRevision_('rev_list');
      bumpSheetRevision_('rev_indiv');
    }
    return { ok: true, rowIndex: hitRow, studentId: sid, convertedName: conv };
  } catch (e) {
    return { ok: false, error: '寫入名稱轉換失敗：' + e.message };
  } finally {
    lock.releaseLock();
  }
}

/**
 * 全工具共用：取得「✅資料」學生代號 ↔ 名稱轉換對照清單
 */
function getStudentNameDirectory() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const list = (typeof readAllDataStudentsForNotice_ === 'function')
      ? readAllDataStudentsForNotice_(ss)
      : [];
    return { ok: true, students: list };
  } catch (e) {
    return { ok: false, error: e.message, students: [] };
  }
}

function applyDataSheetSemesterFilter(onlyThisSemester) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(DATA_SHEET_NAME);
    if (!sheet) return { error: `找不到「${DATA_SHEET_NAME}」工作表` };
    const filter = sheet.getFilter();
    if (filter) {
      const criteria = onlyThisSemester
        ? SpreadsheetApp.newFilterCriteria().whenTextEqualTo('本學期').build()
        : SpreadsheetApp.newFilterCriteria().build();
      filter.setColumnFilterCriteria(1, criteria);
    }
    return { ok: true };
  } catch (e) {
    return { error: '套用工作表篩選失敗：' + e.message };
  }
}

function launchNewMonthReportFromSidebar() {
  try {
    newmonth();
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const activeName = ss.getActiveSheet().getName();
    const monthSheets = getVisibleMonthReportSheets_(ss, true);
    return { ok: true, createdSheetName: activeName, monthSheets: monthSheets };
  } catch (e) {
    return { error: '啟動月報表失敗：' + e.message };
  }
}

// 🌟 開啟「名稱轉換與導師管理」寬敞中央視窗（先瞬間彈窗顯示載入動畫，再由前端非同步載入名單）
function openStudentDataModal() {
  try {
    const tpl = __createRemoteTemplate_('StudentDataModal');
    tpl.initialStudentsJson = 'null';
    const html = tpl.evaluate().setWidth(920).setHeight(640);
    SpreadsheetApp.getUi().showModalDialog(html, '👥 名稱轉換與導師管理');
    return { ok: true };
  } catch (e) {
    return { error: '開啟名稱轉換與導師視窗失敗：' + e.message };
  }
}

// =========================================================================
// 2. 📄月報表 側邊欄 API（11+1 段落結構化待填與手動增刪）
// =========================================================================

// 手動填寫區段的儲存格範圍定義（支援「新增一筆」依序填入下一空列與清除該列）
const MONTH_MANUAL_SPECS = {
  referral: {
    startRow: 283, endRow: 312,
    clearCols: ['E', 'F', 'G', 'I', 'J'],
    fields: [
      { col: 'E', label: '個案', placeholder: '請填入個案', type: 'text' },
      { col: 'F', label: '轉介日期', placeholder: '選擇轉介日期', type: 'date' },
      { col: 'G', label: '三級接案人員', placeholder: '請填入三級接案人員', type: 'text' },
      { col: 'I', label: '追蹤日期', placeholder: '選擇追蹤日期', type: 'date' },
      { col: 'J', label: '追蹤狀況', placeholder: '請填入追蹤狀況', type: 'text' }
    ]
  },
  meetings: {
    startRow: 349, endRow: 368,
    clearCols: ['E', 'H', 'I'],
    fields: [
      { col: 'E', label: '輔導相關會議名稱', placeholder: '請填入輔導相關會議名稱', type: 'text' },
      { col: 'H', label: '日期', placeholder: '選擇日期', type: 'date' },
      { col: 'I', label: '會議主題內容概述', placeholder: '請填入會議主題內容概述', type: 'text' }
    ]
  },
  tasks: {
    startRow: 371, endRow: 390,
    clearCols: ['E', 'H', 'I'],
    fields: [
      { col: 'E', label: '交辦事項名稱', placeholder: '請填入交辦事項名稱', type: 'text' },
      { col: 'H', label: '日期', placeholder: '選擇日期', type: 'date' },
      { col: 'I', label: '事項內容概述', placeholder: '請填入事項內容概述', type: 'text' }
    ]
  },
  training: {
    startRow: 393, endRow: 412,
    clearCols: ['E', 'G', 'I', 'K'],
    fields: [
      { col: 'E', label: '研習主題', placeholder: '請填入研習主題', type: 'text' },
      { col: 'G', label: '研習日期', placeholder: '選擇研習日期', type: 'date' },
      { col: 'I', label: '研習地點', placeholder: '請填入研習地點', type: 'text' },
      { col: 'K', label: '研習時數', placeholder: '請填入研習時數', type: 'number' }
    ]
  }
};

function getMonthPageData(preferredSheetName) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const monthSheets = getVisibleMonthReportSheets_(ss, true);
    if (monthSheets.length === 0) {
      return { ok: true, noMonthSheet: true, monthSheets: [] };
    }

    let targetSheet = null;
    if (preferredSheetName) {
      const s = ss.getSheetByName(preferredSheetName);
      if (s && isMonthReportSheet_(s)) targetSheet = s;
    }
    if (!targetSheet) {
      const active = ss.getActiveSheet();
      if (isMonthReportSheet_(active)) targetSheet = active;
      else targetSheet = ss.getSheetByName(monthSheets[monthSheets.length - 1]);
    }

    return buildMonthPageResponse_(ss, targetSheet, monthSheets);
  } catch (e) {
    return { error: '讀取月報表資料失敗：' + e.message };
  }
}

function saveMonthConfigAndScan(payload) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(payload.sheetName);
    if (!sheet || !isMonthReportSheet_(sheet)) return { error: '找不到指定的月報表工作表' };

    const startObj = parseYmdToDate_(payload.startDate);
    const endObj = parseYmdToDate_(payload.endDate);
    sheet.getRange('F4:F6').setValues([
      [startObj || ''],
      [endObj || ''],
      [String(payload.displayMode || '🔄️名稱轉換').trim()]
    ]);
    SpreadsheetApp.flush();

    const monthSheets = getVisibleMonthReportSheets_(ss, false);
    return buildMonthPageResponse_(ss, sheet, monthSheets);
  } catch (e) {
    return { error: '更新月報表設定失敗：' + e.message };
  } finally {
    lock.releaseLock();
  }
}

function renameMonthReportSheet(oldName, newName) {
  try {
    const cleanNew = String(newName || '').trim();
    if (!cleanNew) return { error: '請輸入新的工作表名稱' };
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(oldName);
    if (!sheet || !isMonthReportSheet_(sheet)) return { error: '找不到原本的月報表工作表' };
    if (ss.getSheetByName(cleanNew) && cleanNew !== oldName) {
      return { error: `工作表「${cleanNew}」已存在，請改用其他名稱` };
    }
    sheet.setName(cleanNew);
    const monthSheets = getVisibleMonthReportSheets_(ss, true);
    return { ok: true, newName: cleanNew, monthSheets: monthSheets };
  } catch (e) {
    return { error: '更名失敗：' + e.message };
  }
}

function updateMonthCellValues(sheetName, updates) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(sheetName);
    if (!sheet || !isMonthReportSheet_(sheet)) return { error: '找不到指定的月報表工作表' };

    (updates || []).forEach(u => {
      if (!u || !u.a1) return;
      const raw = (u.value === null || u.value === undefined) ? '' : String(u.value).trim();
      const rng = sheet.getRange(u.a1);
      if (raw === '') {
        rng.clearContent();
      } else if (u.type === 'date') {
        const dt = parseYmdToDate_(raw);
        rng.setValue(dt || raw);
      } else if (u.type === 'number' && !isNaN(Number(raw))) {
        rng.setValue(Number(raw));
      } else {
        rng.setValue(raw);
      }
    });
    SpreadsheetApp.flush();
    return { ok: true };
  } catch (e) {
    return { error: '寫入月報表儲存格失敗：' + e.message };
  } finally {
    lock.releaseLock();
  }
}

function clearMonthManualRow(sheetName, sectionId, rowIndex) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const spec = MONTH_MANUAL_SPECS[sectionId];
    if (!spec) return { error: '未知的手動區段' };
    const r = Number(rowIndex);
    if (r < spec.startRow || r > spec.endRow) return { error: '列號超出範圍' };

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(sheetName);
    if (!sheet || !isMonthReportSheet_(sheet)) return { error: '找不到指定的月報表工作表' };

    spec.clearCols.forEach(col => sheet.getRange(col + r).clearContent());
    SpreadsheetApp.flush();
    const monthSheets = getVisibleMonthReportSheets_(ss, false);
    return buildMonthPageResponse_(ss, sheet, monthSheets);
  } catch (e) {
    return { error: '刪除列資料失敗：' + e.message };
  } finally {
    lock.releaseLock();
  }
}

function runMonthMacroAction(sheetName, action, silent) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(sheetName);
    if (!sheet || !isMonthReportSheet_(sheet)) return { error: '找不到指定的月報表工作表' };
    ss.setActiveSheet(sheet);

    if (silent) {
      // 由中央工作台呼叫時直接執行篩選與群組設定，不彈出第二層 Modal 避免覆蓋工作台視窗
      const filter = sheet.getFilter();
      if (action === 'fill' || action === 'fillAfterPrint') {
        try { const rg = sheet.getRowGroup(6, 1); if (rg) rg.expand(); } catch (_) {}
        if (filter) {
          filter.setColumnFilterCriteria(2, SpreadsheetApp.newFilterCriteria().build());
          filter.setColumnFilterCriteria(1, SpreadsheetApp.newFilterCriteria().setHiddenValues(['無資料']).build());
        }
        SpreadsheetApp.flush();
      } else if (action === 'print') {
        try { const rg = sheet.getRowGroup(6, 1); if (rg) rg.collapse(); } catch (_) {}
        if (filter) {
          filter.setColumnFilterCriteria(1, SpreadsheetApp.newFilterCriteria().build());
          filter.setColumnFilterCriteria(2, SpreadsheetApp.newFilterCriteria().setHiddenValues(['無資料']).build());
        }
        SpreadsheetApp.flush();
      } else {
        return { error: '未知的操作類型' };
      }
    } else {
      if (action === 'fill') fillinmonth();
      else if (action === 'print') printmonth();
      else if (action === 'fillAfterPrint') fillinmonthafterprint();
      else return { error: '未知的操作類型' };
    }

    const monthSheets = getVisibleMonthReportSheets_(ss, false);
    return buildMonthPageResponse_(ss, sheet, monthSheets);
  } catch (e) {
    return { error: '執行月報表操作失敗：' + e.message };
  }
}

function loadMonthHelperLookups_(ss) {
  const timeOptions = [];
  const teacherOptions = [];
  const studentTeacherMap = {};
  const studentInfoById = {};
  const displayToStudentId = {};
  const dataSheet = ss.getSheetByName(DATA_SHEET_NAME);
  if (!dataSheet) return { timeOptions, teacherOptions, studentTeacherMap, studentInfoById, displayToStudentId };

  try {
    const bcVals = dataSheet.getRange('B10:C21').getDisplayValues();
    bcVals.forEach(row => {
      for (let c = 0; c < row.length; c++) {
        const s = String(row[c] || '').trim();
        if (s && !s.includes('00:00~00:00') && timeOptions.indexOf(s) === -1) {
          timeOptions.push(s);
        }
      }
    });
  } catch (_) {}

  try {
    const lastR = dataSheet.getLastRow();
    if (lastR >= 26) {
      // D=自動編號, E=學生代號, F=名稱轉換, G=導師
      const defgVals = dataSheet.getRange(26, 4, lastR - 25, 4).getDisplayValues();
      defgVals.forEach((r, idx) => {
        const autoId = String(r[0] || '').trim();
        const sid = String(r[1] || '').trim();
        const disp = String(r[2] || '').trim();
        const t = String(r[3] || '').trim();
        if (sid) {
          studentInfoById[sid] = { rowIndex: 26 + idx, autoId: autoId, displayName: disp, teacher: t };
          if (disp) displayToStudentId[disp] = sid;
          if (autoId) displayToStudentId[autoId] = sid;
        }
        if (t) {
          if (teacherOptions.indexOf(t) === -1) teacherOptions.push(t);
          if (sid) studentTeacherMap[sid] = t;
          if (disp) studentTeacherMap[disp] = t;
          if (autoId) studentTeacherMap[autoId] = t;
        }
      });
    }
  } catch (_) {}

  return { timeOptions, teacherOptions, studentTeacherMap, studentInfoById, displayToStudentId };
}

function getMonthSectionServiceMap_(ss, sheet) {
  const cache = CacheService.getDocumentCache();
  try {
    const cached = cache.get('month_sec_svcs_v2');
    if (cached) return JSON.parse(cached);
  } catch (_) {}

  let allServices = [];
  try {
    const refSheet = ss.getSheetByName('不要碰我!');
    if (refSheet) {
      const vals = refSheet.getRange('B3:B25').getDisplayValues();
      vals.forEach(r => {
        const s = String(r[0] || '').trim();
        if (s) allServices.push(s);
      });
    }
  } catch (_) {}

  const bySec = {
    consult_parent: [],
    consult_teacher: [],
    resource: [],
    group: [],
    class_talk: [],
    case_conf: [],
    crisis: [],
    other_svc: []
  };

  // 先嘗試從月報表儲存格公式精準擷取每個區段所對應的服務項目
  const formulaAnchors = {
    consult_parent: ['E46'],
    consult_teacher: ['I46'],
    resource: ['E99', 'G99'],
    group: ['E153', 'G153'],
    class_talk: ['E186'],
    case_conf: ['E219'],
    crisis: ['E251'],
    other_svc: ['E315', 'G315']
  };
  const assigned = {};
  Object.keys(formulaAnchors).forEach(secId => {
    let fText = '';
    formulaAnchors[secId].forEach(a1 => {
      try { fText += ' ' + (sheet.getRange(a1).getFormula() || ''); } catch (_) {}
    });
    if (fText && allServices.length) {
      allServices.forEach(svc => {
        if (fText.indexOf(svc) !== -1 && bySec[secId].indexOf(svc) === -1) {
          bySec[secId].push(svc);
          assigned[svc] = secId;
        }
      });
    }
  });

  // 若公式為命名函式未直接展開字串，依實際「不要碰我!」名稱關鍵字智慧歸類補齊
  const classifyByName = svc => {
    if (/家長諮詢/.test(svc)) return 'consult_parent';
    if (/教師諮詢/.test(svc)) return 'consult_teacher';
    if (/團體/.test(svc)) return 'group';
    if (/入班|班級|宣導|宣講|講座/.test(svc)) return 'class_talk';
    if (/個案研討|個案會議/.test(svc)) return 'case_conf';
    if (/安心|臨案|危機/.test(svc)) return 'crisis';
    if (/資源|社政|衛政|警政|司法|轉介|連結/.test(svc)) return 'resource';
    return 'other_svc';
  };
  allServices.forEach(svc => {
    if (!assigned[svc]) {
      const targetSec = classifyByName(svc);
      if (bySec[targetSec].indexOf(svc) === -1) bySec[targetSec].push(svc);
      assigned[svc] = targetSec;
    }
  });

  // 最後防線（若找不到不要碰我!）
  const fallback = {
    consult_parent: ['3.家長諮詢'],
    consult_teacher: ['4.教師諮詢'],
    resource: ['外部資源連結相關項目'],
    group: ['1.團體輔導'],
    class_talk: ['2.入班輔導', '輔導宣導'],
    case_conf: ['個案研討會'],
    crisis: ['安心服務／臨案協處／危機處理'],
    other_svc: ['17.其他']
  };
  Object.keys(fallback).forEach(secId => {
    if (!bySec[secId].length) bySec[secId] = fallback[secId];
  });

  const out = { bySec: bySec, allServices: allServices };
  try { cache.put('month_sec_svcs_v2', JSON.stringify(out), 3600); } catch (_) {}
  return out;
}

function classifyListServiceToSec_(serviceItem, secSvcMap) {
  const s = String(serviceItem || '').trim();
  if (!s) return 'other_svc';
  const bySec = (secSvcMap && secSvcMap.bySec) || {};
  const keys = Object.keys(bySec);
  for (let i = 0; i < keys.length; i++) {
    if ((bySec[keys[i]] || []).indexOf(s) !== -1) return keys[i];
  }
  if (/家長諮詢/.test(s)) return 'consult_parent';
  if (/教師諮詢/.test(s)) return 'consult_teacher';
  if (/團體/.test(s)) return 'group';
  if (/入班|班級|宣導|宣講|講座/.test(s)) return 'class_talk';
  if (/個案研討|個案會議/.test(s)) return 'case_conf';
  if (/安心|臨案|危機/.test(s)) return 'crisis';
  if (/資源|社政|衛政|警政|司法|轉介|連結/.test(s)) return 'resource';
  return 'other_svc';
}

function normMonthDateKey_(str) {
  const s = String(str || '').trim();
  if (!s) return '';
  let m = s.match(/^(\d{4})[-\/](\d{1,2})[-\/](\d{1,2})/);
  if (m) return `${m[1]}-${m[2].padStart(2, '0')}-${m[3].padStart(2, '0')}`;
  m = s.match(/^(\d{2,3})[.\/-](\d{1,2})[.\/-](\d{1,2})/);
  if (m) return `${Number(m[1]) + 1911}-${m[2].padStart(2, '0')}-${m[3].padStart(2, '0')}`;
  return '';
}

function loadMonthListRecordsForRange_(ss, startDateYmd, endDateYmd, secSvcMap, tz) {
  const recordsBySec = {};
  const anomalies = [];
  const startDt = parseYmdToDate_(startDateYmd);
  const endDt = parseYmdToDate_(endDateYmd);
  if (!startDt || !endDt) return { recordsBySec, anomalies };

  const listSheet = ss.getSheetByName('📋列表');
  if (!listSheet || listSheet.getLastRow() < 3) return { recordsBySec, anomalies };

  const headerMap = (typeof getHeaderIndexMap_ === 'function') ? getHeaderIndexMap_(listSheet) : {};
  const findCol = (names, fb) => {
    for (let i = 0; i < names.length; i++) if (headerMap.hasOwnProperty(names[i])) return headerMap[names[i]];
    return fb;
  };
  const idxDate = findCol(['日期'], 1);
  const idxStu = findCol(['學生代號', '學生姓名', '姓名'], 2);
  const idxOpt = findCol(['選項', '類別', '選項 (類別)', '選項(類別)'], 3);
  const idxSvc = findCol(['服務項目', '相關服務'], 5);
  const idxTgt = findCol(['對象', '服務對象'], 6);
  const idxM = findCol(['服務人次(生理男)', '男'], 7);
  const idxF = findCol(['服務人次(生理女)', '女'], 8);
  const idxO = findCol(['服務人次(其他)', '其他'], 9);
  const idxNote = findCol(['相關服務備註', '備註'], 10);

  const lastRow = listSheet.getLastRow();
  const lastCol = listSheet.getLastColumn();
  const vals = listSheet.getRange(3, 1, lastRow - 2, lastCol).getValues();
  const startMs = startDt.getTime();
  const endMs = endDt.getTime();

  const secTitleMap = {
    consult_parent: '家長諮詢服務',
    consult_teacher: '教師諮詢服務',
    resource: '外部資源連結',
    group: '團體輔導',
    class_talk: '班級輔導及輔導宣講',
    case_conf: '個案研討會',
    crisis: '安心服務.臨案協處與危機處理',
    other_svc: '其他相關服務'
  };

  for (let i = 0; i < vals.length; i++) {
    const row = vals[i];
    const opt = String(row[idxOpt] || '').trim();
    if (opt !== '相關服務') continue;
    const dObj = toLocalDateOnly_(row[idxDate]);
    if (!dObj) continue;
    const dMs = dObj.getTime();
    if (dMs < startMs || dMs > endMs) continue;

    const dateYmd = formatDateYmd_(dObj, tz);
    const studentId = String(row[idxStu] || '').trim();
    const serviceItem = String(row[idxSvc] || '').trim();
    const target = String(row[idxTgt] || '').trim();
    const male = Number(row[idxM]) || 0;
    const female = Number(row[idxF]) || 0;
    const other = Number(row[idxO]) || 0;
    const totalCount = male + female + other;
    const note = String(row[idxNote] || '').trim();
    const secId = classifyListServiceToSec_(serviceItem, secSvcMap);

    // 偵測常見對應異常（例：教師諮詢對應到非教職員、家長諮詢對應到非家長、漏填對象或 0 人次）
    const issues = [];
    if (/教師諮詢/.test(serviceItem) && (!target || !/教職員|導師|教師|老師/.test(target))) {
      issues.push(`「教師諮詢」的對象目前為「${target || '未填'}」，通常應為「教職員」`);
    } else if (/家長諮詢/.test(serviceItem) && (!target || !/家長/.test(target))) {
      issues.push(`「家長諮詢」的對象目前為「${target || '未填'}」，通常應為「家長」`);
    } else if (!target) {
      issues.push('尚未選擇「服務對象」');
    }
    if (totalCount <= 0) {
      issues.push('服務人次合計為 0，請確認人數');
    }
    const anomalyMsg = issues.join('；');

    const rec = {
      listRow: i + 3,
      secId: secId,
      secTitle: secTitleMap[secId] || '相關服務',
      dateYmd: dateYmd,
      studentId: studentId,
      serviceItem: serviceItem,
      target: target,
      male: male,
      female: female,
      other: other,
      totalCount: totalCount,
      note: note,
      anomalyMsg: anomalyMsg,
      _used: false
    };
    if (!recordsBySec[secId]) recordsBySec[secId] = [];
    recordsBySec[secId].push(rec);
    if (anomalyMsg) {
      anomalies.push({
        listRow: rec.listRow,
        secId: rec.secId,
        secTitle: rec.secTitle,
        dateYmd: rec.dateYmd,
        studentId: rec.studentId,
        serviceItem: rec.serviceItem,
        target: rec.target,
        male: rec.male,
        female: rec.female,
        other: rec.other,
        note: rec.note,
        reason: anomalyMsg
      });
    }
  }
  return { recordsBySec, anomalies };
}

function matchListRecordForCard_(secId, dateDisp, studentDisp, cntDisp, svcDisp, recordsBySec, lookups) {
  const pool = (recordsBySec && recordsBySec[secId]) || [];
  if (!pool.length) return null;
  const dKey = normMonthDateKey_(dateDisp);
  const cNum = Number(String(cntDisp || '').replace(/[^\d]/g, '')) || 0;
  const mappedSid = (lookups && lookups.displayToStudentId && lookups.displayToStudentId[studentDisp]) || '';

  let best = null;
  let bestScore = -1;
  for (let i = 0; i < pool.length; i++) {
    const r = pool[i];
    if (r._used) continue;
    let score = 0;
    if (dKey && r.dateYmd === dKey) score += 10;
    else if (dKey && r.dateYmd !== dKey) continue; // 日期不同就不強配
    if (studentDisp && (r.studentId === studentDisp || (mappedSid && r.studentId === mappedSid))) score += 8;
    if (svcDisp && r.serviceItem === svcDisp) score += 5;
    if (cNum > 0 && r.totalCount === cNum) score += 3;
    if (score > bestScore) {
      bestScore = score;
      best = r;
    }
  }
  if (best) best._used = true;
  return best;
}

function getMonthTeacherVerifiedSet_(sheetName) {
  const set = {};
  try {
    const raw = PropertiesService.getDocumentProperties().getProperty('month_tver_' + sheetName);
    if (raw) {
      const arr = JSON.parse(raw);
      if (Array.isArray(arr)) arr.forEach(k => { if (k) set[String(k)] = true; });
    }
  } catch (_) {}
  return set;
}

function setMonthTeacherVerified(sheetName, verifyKeys) {
  try {
    if (!sheetName) return { ok: false, error: '缺少工作表名稱' };
    const clean = Array.isArray(verifyKeys) ? verifyKeys.map(k => String(k || '').trim()).filter(Boolean) : [];
    const uniq = Array.from(new Set(clean)).slice(0, 300);
    PropertiesService.getDocumentProperties().setProperty('month_tver_' + sheetName, JSON.stringify(uniq));
    return { ok: true, count: uniq.length };
  } catch (e) {
    return { ok: false, error: '儲存檢核狀態失敗：' + e.message };
  }
}

function toInputDateVal_(rawVal, displayVal, tz) {
  if (rawVal instanceof Date && !isNaN(rawVal.getTime())) {
    return Utilities.formatDate(rawVal, tz || 'Asia/Taipei', 'yyyy-MM-dd');
  }
  const s = String(displayVal || '').trim();
  const m = s.match(/^(\d{4})[-\/](\d{1,2})[-\/](\d{1,2})$/);
  if (m) return `${m[1]}-${m[2].padStart(2, '0')}-${m[3].padStart(2, '0')}`;
  return '';
}

function buildMonthPageResponse_(ss, sheet, monthSheets) {
  const tz = ss.getSpreadsheetTimeZone() || 'Asia/Taipei';
  const f46 = sheet.getRange('F4:F6').getValues();
  const config = {
    sheetName: sheet.getName(),
    startDate: formatDateYmd_(f46[0][0], tz),
    endDate: formatDateYmd_(f46[1][0], tz),
    displayMode: f46[2][0] ? String(f46[2][0]).trim() : '🔄️名稱轉換'
  };

  const lookups = loadMonthHelperLookups_(ss);
  const secSvcMap = getMonthSectionServiceMap_(ss, sheet);
  const listBundle = loadMonthListRecordsForRange_(ss, config.startDate, config.endDate, secSvcMap, tz);
  const teacherVerifiedSet = getMonthTeacherVerifiedSet_(sheet.getName());

  const maxR = Math.min(sheet.getMaxRows(), 412);
  const rawGrid = sheet.getRange(1, 1, maxR, 13).getValues();
  const grid = sheet.getRange(1, 1, maxR, 13).getDisplayValues();

  const cellD = (r, cIdx) => String((grid[r - 1] && grid[r - 1][cIdx]) || '').trim();
  const isActiveA = r => {
    const a = cellD(r, 0);
    return a === '有資料' || a === '待填';
  };
  const colIdx = ch => ch.charCodeAt(0) - 65; // 'A'->0 .. 'M'->12

  const scopeTextFor = secId => {
    const items = (secSvcMap.bySec && secSvcMap.bySec[secId]) || [];
    return items.length ? ('包含相關服務：' + items.join('、')) : '';
  };
  const defaultSvcFor = secId => {
    const items = (secSvcMap.bySec && secSvcMap.bySec[secId]) || [];
    return items.length ? items[0] : '';
  };

  // 共用：將每張自動帶入卡片對照 📋列表 原始紀錄，修正「未填學生資訊」顯示為原學生代號並掛載異常與編輯資料
  const enrichAutoCard = (secId, card, dateDisp, stuDisp, cntDisp, svcDisp) => {
    const rec = matchListRecordForCard_(secId, dateDisp, stuDisp, cntDisp, svcDisp, listBundle.recordsBySec, lookups);
    const primaryNow = String(card.metaPrimary || '').trim();
    const isUnfilledStuText = primaryNow.indexOf('未填學生資訊') !== -1 || primaryNow === '未填個案';
    const rawSid = rec ? rec.studentId : (lookups.displayToStudentId[primaryNow] || (!isUnfilledStuText ? primaryNow : ''));
    const stuInfo = rawSid ? (lookups.studentInfoById[rawSid] || null) : null;

    if (isUnfilledStuText && rawSid) {
      card.metaPrimary = rawSid;
      card.isRawStudentId = true;
    } else if (rawSid && config.displayMode === '👶🏻學生代號') {
      card.isRawStudentId = false;
    } else if (isUnfilledStuText) {
      card.isRawStudentId = false;
    }
    card.rawStudentId = rawSid || '';
    card.inDataSheet = !!stuInfo;
    card.studentConvName = stuInfo ? stuInfo.displayName : '';
    card.studentTeacher = stuInfo ? stuInfo.teacher : '';

    if (rec) {
      card.listRec = {
        listRow: rec.listRow,
        date: rec.dateYmd,
        studentId: rec.studentId,
        serviceItem: rec.serviceItem,
        target: rec.target,
        male: rec.male,
        female: rec.female,
        other: rec.other,
        note: rec.note
      };
      if (rec.anomalyMsg) card.anomalyMsg = rec.anomalyMsg;
    }
    return card;
  };

  const sections = [];

  // 0. 基本資料（F8, L8）
  sections.push({
    id: 'basic',
    title: '基本資料',
    serviceScope: '月報表工作表名稱、統計日期區間、學生名稱顯示方式與表頭資訊',
    manual: false,
    cards: [{
      row: 8,
      context: '月報表表頭資訊',
      originNote: '',
      fields: [
        { a1: 'F8', label: '輔導教師', placeholder: '請填入輔導教師姓名', type: 'text', value: cellD(8, colIdx('F')) },
        { a1: 'L8', label: '交付日期', placeholder: '請填入交付日期（例 115.11.02）', type: 'text', value: cellD(8, colIdx('L')) }
      ]
    }]
  });

  // 1a & 1b. 家長諮詢與教師諮詢分別獨立成區段（H46:H95 / L46:L95）
  const parentConsultCards = [];
  const teacherConsultCards = [];
  for (let r = 46; r <= 95 && r <= maxR; r++) {
    if (!isActiveA(r)) continue;
    const pStudent = cellD(r, colIdx('E'));
    const pDate = cellD(r, colIdx('F'));
    const pCnt = cellD(r, colIdx('G'));
    if (pStudent || pDate) {
      parentConsultCards.push(enrichAutoCard('consult_parent', {
        row: r,
        metaPrimary: pStudent || '未填個案',
        metaSub: pDate,
        metaCount: pCnt ? (pCnt + '人次') : '',
        context: [pStudent, pDate, pCnt ? pCnt + '人次' : ''].filter(Boolean).join(' · '),
        originNote: '',
        fields: [
          { a1: `H${r}`, label: '家長姓名或關係', placeholder: '請填入家長姓名或關係（例：案母）', type: 'text', value: cellD(r, colIdx('H')) }
        ]
      }, pDate, pStudent, pCnt, ''));
    }
    const tStudent = cellD(r, colIdx('I'));
    const tDate = cellD(r, colIdx('J'));
    const tCnt = cellD(r, colIdx('K'));
    if (tStudent || tDate) {
      let defaultTeacher = (lookups.studentTeacherMap && lookups.studentTeacherMap[tStudent]) || '';
      if (!defaultTeacher && tStudent && lookups.studentTeacherMap) {
        const stripped = tStudent.replace(/^[A-Za-z]+/, '');
        if (stripped && lookups.studentTeacherMap[stripped]) defaultTeacher = lookups.studentTeacherMap[stripped];
      }
      const verifyKey = `r${r}:${tDate || ''}:${tStudent || ''}`;
      const tCard = enrichAutoCard('consult_teacher', {
        row: r,
        verifyKey: verifyKey,
        needsVerify: !teacherVerifiedSet[verifyKey],
        metaPrimary: tStudent || '未填個案',
        metaSub: tDate,
        metaCount: tCnt ? (tCnt + '人次') : '',
        context: [tStudent, tDate, tCnt ? tCnt + '人次' : ''].filter(Boolean).join(' · '),
        originNote: '',
        fields: [
          { a1: `L${r}`, label: '諮詢老師姓名', placeholder: '請填入諮詢老師姓名', type: 'teacher', value: cellD(r, colIdx('L')), defaultTeacher: defaultTeacher }
        ]
      }, tDate, tStudent, tCnt, '');
      // 若剛從原列表解析出 rawStudentId，也順便補查預設導師
      if (!tCard.fields[0].defaultTeacher && tCard.studentTeacher) {
        tCard.fields[0].defaultTeacher = tCard.studentTeacher;
      }
      teacherConsultCards.push(tCard);
    }
  }
  sections.push({
    id: 'consult_parent',
    title: '家長諮詢服務',
    serviceScope: scopeTextFor('consult_parent'),
    defaultServiceItem: defaultSvcFor('consult_parent'),
    defaultTargetHint: '家長',
    manual: false,
    cards: parentConsultCards
  });
  sections.push({
    id: 'consult_teacher',
    title: '教師諮詢服務',
    serviceScope: scopeTextFor('consult_teacher') + '（預設標記為待檢核，請確認諮詢對象是否為導師或改填其他教師）',
    defaultServiceItem: defaultSvcFor('consult_teacher'),
    defaultTargetHint: '教職員',
    requireVerify: true,
    manual: false,
    cards: teacherConsultCards
  });

  // 2. 外部資源連結（I99:K149，M99:M149 原表備註唯讀顯示）
  const resourceCards = [];
  for (let r = 99; r <= 149 && r <= maxR; r++) {
    if (!isActiveA(r)) continue;
    const rStu = cellD(r, colIdx('E'));
    const rDate = cellD(r, colIdx('F'));
    const rSvc = cellD(r, colIdx('G'));
    const rCnt = cellD(r, colIdx('H'));
    const ctx = [rStu, rDate, rSvc, rCnt ? rCnt + '人次' : ''].filter(Boolean).join(' · ');
    if (!ctx && !cellD(r, colIdx('I'))) continue;
    resourceCards.push(enrichAutoCard('resource', {
      row: r,
      metaPrimary: rStu || rSvc || `第 ${r} 列`,
      metaSub: [rDate, rStu ? rSvc : ''].filter(Boolean).join(' · '),
      metaCount: rCnt ? (rCnt + '人次') : '',
      context: ctx || `第 ${r} 列`,
      originNote: cellD(r, colIdx('M')),
      fields: [
        { a1: `I${r}`, label: '職稱與姓名', placeholder: '請填入職稱與姓名', type: 'text', value: cellD(r, colIdx('I')) }
      ]
    }, rDate, rStu, rCnt, rSvc));
  }
  sections.push({
    id: 'resource',
    title: '外部資源連結',
    serviceScope: scopeTextFor('resource'),
    defaultServiceItem: defaultSvcFor('resource'),
    manual: false,
    cards: resourceCards
  });

  // 3. 團體輔導（E153:F183 主題, H153:I183 團體時間, K153:L183 參加對象）
  const groupCards = [];
  for (let r = 153; r <= 183 && r <= maxR; r++) {
    if (!isActiveA(r)) continue;
    const gDate = cellD(r, colIdx('G'));
    const gCnt = cellD(r, colIdx('J'));
    const eVal = cellD(r, colIdx('E'));
    const hVal = cellD(r, colIdx('H'));
    const kVal = cellD(r, colIdx('K'));
    if (!gDate && !gCnt && !eVal && !hVal && !kVal) continue;
    groupCards.push(enrichAutoCard('group', {
      row: r,
      metaPrimary: gDate || `第 ${r} 列`,
      metaSub: '團體輔導',
      metaCount: gCnt ? (gCnt + '人次') : '',
      context: [gDate, gCnt ? gCnt + '人次' : ''].filter(Boolean).join(' · ') || `第 ${r} 列`,
      originNote: cellD(r, colIdx('M')),
      fields: [
        { a1: `E${r}`, label: '主題', placeholder: '請填入團體主題', type: 'text', value: eVal },
        { a1: `H${r}`, label: '團體時間', placeholder: '請選擇或輸入團體時間', type: 'time', value: hVal },
        { a1: `K${r}`, label: '參加對象', placeholder: '請填入參加對象', type: 'text', value: kVal }
      ]
    }, gDate, '', gCnt, ''));
  }
  sections.push({
    id: 'group',
    title: '團體輔導',
    serviceScope: scopeTextFor('group'),
    defaultServiceItem: defaultSvcFor('group'),
    manual: false,
    cards: groupCards
  });

  // 4. 班級輔導及輔導宣講（F186:G216 主題, J186:K216 時間）
  const classCards = [];
  for (let r = 186; r <= 216 && r <= maxR; r++) {
    if (!isActiveA(r)) continue;
    const cTgt = cellD(r, colIdx('E'));
    const cDate = cellD(r, colIdx('H'));
    const cCnt = cellD(r, colIdx('L'));
    const ctx = [cTgt, cDate, cCnt ? cCnt + '人次' : ''].filter(Boolean).join(' · ');
    if (!ctx && !cellD(r, colIdx('F'))) continue;
    classCards.push(enrichAutoCard('class_talk', {
      row: r,
      metaPrimary: cTgt || cDate || `第 ${r} 列`,
      metaSub: cTgt ? cDate : '',
      metaCount: cCnt ? (cCnt + '人次') : '',
      context: ctx || `第 ${r} 列`,
      originNote: cellD(r, colIdx('M')),
      fields: [
        { a1: `F${r}`, label: '主題', placeholder: '請填入主題', type: 'text', value: cellD(r, colIdx('F')) },
        { a1: `J${r}`, label: '時間', placeholder: '請選擇或輸入時間', type: 'time', value: cellD(r, colIdx('J')) }
      ]
    }, cDate, cTgt, cCnt, ''));
  }
  sections.push({
    id: 'class_talk',
    title: '班級輔導及輔導宣講',
    serviceScope: scopeTextFor('class_talk'),
    defaultServiceItem: defaultSvcFor('class_talk'),
    manual: false,
    cards: classCards
  });

  // 5. 個案研討會（G219:H248 時間, I219:J248 參與人員, K 辦理地點, L 備註, M 原表備註）
  const confCards = [];
  for (let r = 219; r <= 248 && r <= maxR; r++) {
    if (!isActiveA(r)) continue;
    const cfStu = cellD(r, colIdx('E'));
    const cfDate = cellD(r, colIdx('F'));
    const ctx = [cfStu, cfDate].filter(Boolean).join(' · ');
    if (!ctx && !cellD(r, colIdx('G'))) continue;
    confCards.push(enrichAutoCard('case_conf', {
      row: r,
      metaPrimary: cfStu || cfDate || `第 ${r} 列`,
      metaSub: cfStu ? cfDate : '',
      metaCount: '',
      context: ctx || `第 ${r} 列`,
      originNote: cellD(r, colIdx('M')),
      fields: [
        { a1: `G${r}`, label: '時間', placeholder: '請選擇或輸入時間', type: 'time', value: cellD(r, colIdx('G')) },
        { a1: `I${r}`, label: '參與人員', placeholder: '請填入參與人員', type: 'text', value: cellD(r, colIdx('I')) },
        { a1: `K${r}`, label: '辦理地點', placeholder: '請填入辦理地點', type: 'text', value: cellD(r, colIdx('K')) },
        { a1: `L${r}`, label: '備註', placeholder: '請填入備註', type: 'text', value: cellD(r, colIdx('L')) }
      ]
    }, cfDate, cfStu, '', ''));
  }
  sections.push({
    id: 'case_conf',
    title: '個案研討會',
    serviceScope: scopeTextFor('case_conf'),
    defaultServiceItem: defaultSvcFor('case_conf'),
    manual: false,
    cards: confCards
  });

  // 6. 安心服務.臨案協處與危機處理（G251:H280 時間, I251:J280 事件內容概述, K251:L280 處理過程記錄, M 原表備註）
  const crisisCards = [];
  for (let r = 251; r <= 280 && r <= maxR; r++) {
    if (!isActiveA(r)) continue;
    const crStu = cellD(r, colIdx('E'));
    const crDate = cellD(r, colIdx('F'));
    const ctx = [crStu, crDate].filter(Boolean).join(' · ');
    if (!ctx && !cellD(r, colIdx('G'))) continue;
    crisisCards.push(enrichAutoCard('crisis', {
      row: r,
      metaPrimary: crStu || crDate || `第 ${r} 列`,
      metaSub: crStu ? crDate : '',
      metaCount: '',
      context: ctx || `第 ${r} 列`,
      originNote: cellD(r, colIdx('M')),
      fields: [
        { a1: `G${r}`, label: '時間', placeholder: '請選擇或輸入時間', type: 'time', value: cellD(r, colIdx('G')) },
        { a1: `I${r}`, label: '事件內容概述', placeholder: '請填入事件內容概述', type: 'text', value: cellD(r, colIdx('I')) },
        { a1: `K${r}`, label: '處理過程記錄', placeholder: '請填入處理過程記錄', type: 'text', value: cellD(r, colIdx('K')) }
      ]
    }, crDate, crStu, '', ''));
  }
  sections.push({
    id: 'crisis',
    title: '安心服務.臨案協處與危機處理',
    serviceScope: scopeTextFor('crisis'),
    defaultServiceItem: defaultSvcFor('crisis'),
    manual: false,
    cards: crisisCards
  });

  // 7. 個案轉介/追蹤輔導（手動區，283..312）
  const refSec = buildManualSectionObj_('referral', '個案轉介/追蹤輔導', grid, rawGrid, maxR, tz);
  refSec.serviceScope = '手動填寫區（不從 📋列表 自動帶入）';
  sections.push(refSec);

  // 8. 其他相關服務（J315:L346 備註, M 原表備註）
  const otherCards = [];
  for (let r = 315; r <= 346 && r <= maxR; r++) {
    if (!isActiveA(r)) continue;
    const oStu = cellD(r, colIdx('E'));
    const oDate = cellD(r, colIdx('F'));
    const oSvc = cellD(r, colIdx('G'));
    const oCnt = cellD(r, colIdx('I'));
    const ctx = [oStu, oDate, oSvc, oCnt ? oCnt + '人次' : ''].filter(Boolean).join(' · ');
    if (!ctx && !cellD(r, colIdx('J'))) continue;
    otherCards.push(enrichAutoCard('other_svc', {
      row: r,
      metaPrimary: oStu || oSvc || `第 ${r} 列`,
      metaSub: [oDate, oSvc].filter(Boolean).join(' · '),
      metaCount: oCnt ? (oCnt + '人次') : '',
      context: ctx || `第 ${r} 列`,
      originNote: cellD(r, colIdx('M')),
      fields: [
        { a1: `J${r}`, label: '備註', placeholder: '請填入備註', type: 'text', value: cellD(r, colIdx('J')) }
      ]
    }, oDate, oStu, oCnt, oSvc));
  }
  sections.push({
    id: 'other_svc',
    title: '其他相關服務',
    serviceScope: scopeTextFor('other_svc'),
    defaultServiceItem: defaultSvcFor('other_svc'),
    manual: false,
    cards: otherCards
  });

  // 9. 擔任學校輔導相關會議成員（手動區，349..368）
  const meetSec = buildManualSectionObj_('meetings', '擔任學校輔導相關會議成員', grid, rawGrid, maxR, tz);
  meetSec.serviceScope = '手動填寫區（不從 📋列表 自動帶入）';
  sections.push(meetSec);

  // 10. 其他輔導室交辦事務（手動區，371..390）
  const taskSec = buildManualSectionObj_('tasks', '其他輔導室交辦事務', grid, rawGrid, maxR, tz);
  taskSec.serviceScope = '手動填寫區（不從 📋列表 自動帶入）';
  sections.push(taskSec);

  // 11. 輔導專業知能進修研習時數（手動區，393..412）
  const trainSec = buildManualSectionObj_('training', '輔導專業知能進修研習時數', grid, rawGrid, maxR, tz);
  trainSec.serviceScope = '手動填寫區（不從 📋列表 自動帶入）';
  sections.push(trainSec);

  // 計算待填、待檢核與異常統計
  let emptyCount = 0;
  let unverifiedCount = 0;
  sections.forEach(sec => {
    let secEmpty = 0;
    let secUnver = 0;
    let secAnom = 0;
    sec.cards.forEach(card => {
      if (card.anomalyMsg) secAnom++;
      if (sec.requireVerify && card.needsVerify) {
        secUnver++;
        unverifiedCount++;
      }
      card.fields.forEach(f => {
        if (!String(f.value || '').trim()) {
          secEmpty++;
          if (!sec.manual) emptyCount++;
        }
      });
    });
    sec.emptyCount = secEmpty;
    sec.unverifiedCount = secUnver;
    sec.anomalyCount = secAnom;
  });

  let isFillStarted = false;
  try {
    const flt = sheet.getFilter();
    const c1 = flt ? flt.getColumnFilterCriteria(1) : null;
    const hv = c1 ? (c1.getHiddenValues() || []) : [];
    if (hv.indexOf('無資料') !== -1) isFillStarted = true;
  } catch (_) {}

  return {
    ok: true,
    noMonthSheet: false,
    isFillStarted: isFillStarted,
    monthSheets: monthSheets,
    config: config,
    displayModes: MONTH_DISPLAY_MODES,
    timeOptions: lookups.timeOptions,
    teacherOptions: lookups.teacherOptions,
    sections: sections,
    anomalies: listBundle.anomalies || [],
    teacherVerifiedKeys: Object.keys(teacherVerifiedSet),
    emptyCount: emptyCount,
    unverifiedCount: unverifiedCount
  };
}

function buildManualSectionObj_(id, title, grid, rawGrid, maxR, tz) {
  const spec = MONTH_MANUAL_SPECS[id];
  const cards = [];
  let nextFreeRow = null;

  for (let r = spec.startRow; r <= spec.endRow && r <= maxR; r++) {
    const hasAny = spec.fields.some(f => {
      const idx = f.col.charCodeAt(0) - 65;
      return String((grid[r - 1] && grid[r - 1][idx]) || '').trim() !== '';
    });
    if (hasAny) {
      cards.push({
        row: r,
        context: `第 ${cards.length + 1} 筆（列 ${r}）`,
        originNote: '',
        fields: spec.fields.map(f => {
          const idx = f.col.charCodeAt(0) - 65;
          const disp = String((grid[r - 1] && grid[r - 1][idx]) || '').trim();
          const raw = rawGrid[r - 1] ? rawGrid[r - 1][idx] : '';
          return {
            a1: `${f.col}${r}`,
            label: f.label,
            placeholder: f.placeholder,
            type: f.type,
            value: f.type === 'date' ? toInputDateVal_(raw, disp, tz) : disp
          };
        })
      });
    } else if (nextFreeRow === null) {
      nextFreeRow = r;
    }
  }

  return {
    id: id,
    title: title,
    manual: true,
    nextFreeRow: nextFreeRow,
    startRow: spec.startRow,
    endRow: spec.endRow,
    fieldTemplate: spec.fields,
    cards: cards
  };
}

// =========================================================================
// 3. 🖨️ 月報表 A4 完整 E:L 排版列印預覽（防止區段被分頁切斷）
// =========================================================================

function buildMonthPrintData_(sheet) {
  const maxR = Math.min(sheet.getMaxRows(), 416);
  const grid = sheet.getRange(1, 1, maxR, 12).getDisplayValues(); // A..L
  const c = (r, letter) => String((grid[r - 1] && grid[r - 1][letter.charCodeAt(0) - 65]) || '').trim();
  const rowVisible = r => {
    const a = c(r, 'A');
    const b = c(r, 'B');
    return a !== '無資料' && b !== '無資料';
  };

  const title = c(7, 'E') || (sheet.getName() + ' 工作月報表');
  const meta = {
    teacher: c(8, 'F'),
    month: c(8, 'H'),
    dueDate: c(8, 'J'),
    submitDate: c(8, 'L')
  };

  const indivRows = [];
  for (let r = 11; r <= 35 && r <= maxR; r++) {
    if (!rowVisible(r)) continue;
    const stu = c(r, 'E');
    const cnt = c(r, 'F');
    const mainC = c(r, 'G');
    const subC = c(r, 'J');
    if (stu || cnt || mainC || subC) {
      indivRows.push({ student: stu, count: cnt, mainCat: mainC, subCat: subC });
    }
  }
  const indivTotal = c(36, 'F') || '0';
  const catStats = [];
  for (let r = 36; r <= 42 && r <= maxR; r++) {
    catStats.push([
      { name: c(r, 'G'), val: c(r, 'H') },
      { name: c(r, 'I'), val: c(r, 'J') },
      { name: c(r, 'K'), val: c(r, 'L') }
    ]);
  }

  const parentRows = [];
  const teacherRows = [];
  for (let r = 46; r <= 95 && r <= maxR; r++) {
    if (!rowVisible(r)) continue;
    if (c(r, 'E') || c(r, 'F') || c(r, 'H')) {
      parentRows.push({ stu: c(r, 'E'), date: c(r, 'F'), cnt: c(r, 'G'), name: c(r, 'H') });
    }
    if (c(r, 'I') || c(r, 'J') || c(r, 'L')) {
      teacherRows.push({ stu: c(r, 'I'), date: c(r, 'J'), cnt: c(r, 'K'), name: c(r, 'L') });
    }
  }
  const consultTotals = {
    parent: c(96, 'G') || String(parentRows.reduce((acc, x) => acc + (Number(x.cnt) || 0), 0)),
    teacher: c(96, 'K') || String(teacherRows.reduce((acc, x) => acc + (Number(x.cnt) || 0), 0))
  };

  const collectRows = (startR, endR, mapper) => {
    const out = [];
    for (let r = startR; r <= endR && r <= maxR; r++) {
      if (!rowVisible(r)) continue;
      const obj = mapper(r);
      if (obj.some(v => v !== '')) out.push(obj);
    }
    return out;
  };

  const tableSections = [
    { title: '外部資源連結', headers: ['對象', '日期', '服務類別', '人次', '職稱與姓名'], widths: ['16%', '14%', '20%', '8%', '42%'], rows: collectRows(99, 149, r => [c(r, 'E'), c(r, 'F'), c(r, 'G'), c(r, 'H'), c(r, 'I')]) },
    { title: '團體輔導', headers: ['主題', '日期', '團體時間', '人次', '參加對象'], widths: ['26%', '14%', '24%', '8%', '28%'], rows: collectRows(153, 183, r => [c(r, 'E'), c(r, 'G'), c(r, 'H'), c(r, 'J'), c(r, 'K')]) },
    { title: '班級輔導及輔導宣講', headers: ['對象', '主題', '日期', '時間', '人次'], widths: ['14%', '24%', '16%', '34%', '12%'], rows: collectRows(186, 216, r => [c(r, 'E'), c(r, 'F'), c(r, 'H'), c(r, 'J'), c(r, 'L')]) },
    { title: '個案研討會', headers: ['個案', '日期', '時間', '參與人員', '辦理地點', '備註'], widths: ['14%', '13%', '20%', '25%', '14%', '14%'], rows: collectRows(219, 248, r => [c(r, 'E'), c(r, 'F'), c(r, 'G'), c(r, 'I'), c(r, 'K'), c(r, 'L')]) },
    { title: '安心服務.臨案協處與危機處理', headers: ['對象', '日期', '時間', '事件內容概述', '處理過程記錄'], widths: ['14%', '13%', '21%', '24%', '28%'], rows: collectRows(251, 280, r => [c(r, 'E'), c(r, 'F'), c(r, 'G'), c(r, 'I'), c(r, 'K')]) },
    { title: '個案轉介/追蹤輔導', headers: ['個案', '轉介日期', '三級接案人員', '追蹤日期', '追蹤狀況'], widths: ['15%', '14%', '18%', '14%', '39%'], rows: collectRows(283, 312, r => [c(r, 'E'), c(r, 'F'), c(r, 'G'), c(r, 'I'), c(r, 'J')]) },
    { title: '其他相關服務', headers: ['對象', '日期', '服務類別', '人次', '備註'], widths: ['15%', '14%', '20%', '9%', '42%'], rows: collectRows(315, 346, r => [c(r, 'E'), c(r, 'F'), c(r, 'G'), c(r, 'I'), c(r, 'J')]) },
    { title: '擔任學校輔導相關會議成員', headers: ['輔導相關會議名稱', '日期', '會議主題內容概述'], widths: ['34%', '15%', '51%'], rows: collectRows(349, 368, r => [c(r, 'E'), c(r, 'H'), c(r, 'I')]) },
    { title: '其他輔導室交辦事務', headers: ['交辦事項名稱', '日期', '事項內容概述'], widths: ['34%', '15%', '51%'], rows: collectRows(371, 390, r => [c(r, 'E'), c(r, 'H'), c(r, 'I')]) },
    { title: '輔導專業知能進修研習時數', headers: ['研習主題', '研習日期', '研習地點', '研習時數'], widths: ['42%', '16%', '28%', '14%'], rows: collectRows(393, 412, r => [c(r, 'E'), c(r, 'G'), c(r, 'I'), c(r, 'K')]), totalLabel: '總計', totalVal: c(413, 'G') || c(413, 'K') || '' }
  ];

  return {
    sheetName: sheet.getName(),
    title: title,
    meta: meta,
    indivRows: indivRows,
    indivTotal: indivTotal,
    catStats: catStats,
    parentRows: parentRows,
    teacherRows: teacherRows,
    consultTotals: consultTotals,
    tableSections: tableSections
  };
}

function getMonthStudioPrintData(sheetName) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = sheetName ? ss.getSheetByName(sheetName) : ss.getActiveSheet();
    if (!sheet || !isMonthReportSheet_(sheet)) {
      const list = getVisibleMonthReportSheets_(ss, true);
      if (list.length) sheet = ss.getSheetByName(list[list.length - 1]);
    }
    if (!sheet || !isMonthReportSheet_(sheet)) return { error: '找不到月報表工作表' };
    return { ok: true, printData: buildMonthPrintData_(sheet) };
  } catch (e) {
    return { error: '讀取列印資料失敗：' + e.message };
  }
}

function openMonthStudioModal(sheetName, initialTab) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const monthSheets = getVisibleMonthReportSheets_(ss, false);
    if (monthSheets.length === 0) {
      return { error: '找不到月報表工作表，請先建立工作月報表。' };
    }
    let resolvedName = '';
    if (sheetName && monthSheets.indexOf(sheetName) !== -1) resolvedName = sheetName;
    else {
      const act = ss.getActiveSheet();
      resolvedName = (act && isMonthReportSheet_(act)) ? act.getName() : monthSheets[monthSheets.length - 1];
    }
    const allowed = ['fill', 'print'];
    const startTab = allowed.indexOf(initialTab) !== -1 ? initialTab : 'fill';

    const tpl = __createRemoteTemplate_('MonthStudioModal');
    tpl.initialDataJson = 'null';
    tpl.initialPrintJson = 'null';
    tpl.initialSheetName = resolvedName;
    tpl.initialTab = startTab;
    const html = tpl.evaluate()
      .setWidth(1140)
      .setHeight(720)
      .setTitle(`📄 月報表編輯與列印工作台 - ${resolvedName}`);
    SpreadsheetApp.getUi().showModalDialog(html, `📄 月報表編輯與列印工作台 - ${resolvedName}`);
    return { ok: true };
  } catch (e) {
    return { error: '開啟月報表工作台失敗：' + e.message };
  }
}

function getMonthStudioInitData(sheetName, initialTab) {
  try {
    const data = getMonthPageData(sheetName);
    if (!data || data.error || data.noMonthSheet) {
      return { ok: false, error: (data && data.error) || '找不到月報表工作表' };
    }
    let printData = null;
    if (initialTab === 'print') {
      const ss = SpreadsheetApp.getActiveSpreadsheet();
      const sheet = ss.getSheetByName(data.config.sheetName);
      if (sheet) printData = buildMonthPrintData_(sheet);
    }
    return { ok: true, data: data, printData: printData };
  } catch (e) {
    return { ok: false, error: '載入月報表工作台資料失敗：' + e.message };
  }
}

function openMonthPrintDialog(sheetName) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = sheetName ? ss.getSheetByName(sheetName) : ss.getActiveSheet();
    if (!sheet || !isMonthReportSheet_(sheet)) {
      const list = getVisibleMonthReportSheets_(ss, true);
      if (list.length) sheet = ss.getSheetByName(list[list.length - 1]);
    }
    if (!sheet || !isMonthReportSheet_(sheet)) {
      return { error: '找不到可供列印的月報表工作表' };
    }

    const printData = buildMonthPrintData_(sheet);
    const tpl = __createRemoteTemplate_('MonthPrintModal');
    tpl.printDataJson = JSON.stringify(printData);
    const html = tpl.evaluate().setWidth(880).setHeight(660);
    SpreadsheetApp.getUi().showModalDialog(html, `🖨️ 月報表列印預覽 - ${sheet.getName()}`);
    return { ok: true };
  } catch (e) {
    return { error: '開啟月報表列印預覽失敗：' + e.message };
  }
}

// --- 時間轉換輔助 ---
function formatTimeHm_(rawVal, displayVal, tz) {
  if (rawVal instanceof Date && !isNaN(rawVal.getTime())) {
    return Utilities.formatDate(rawVal, tz || 'Asia/Taipei', 'HH:mm');
  }
  const m = String(displayVal || '').trim().match(/(\d{1,2}):(\d{2})/);
  if (m) return `${m[1].padStart(2, '0')}:${m[2]}`;
  if (typeof rawVal === 'number' && rawVal >= 0 && rawVal < 1) {
    const totalMin = Math.round(rawVal * 24 * 60);
    const hh = String(Math.floor(totalMin / 60)).padStart(2, '0');
    const mm = String(totalMin % 60).padStart(2, '0');
    return `${hh}:${mm}`;
  }
  return '';
}

function parseHmToTimeSerial_(hmStr) {
  const m = String(hmStr || '').trim().match(/^(\d{1,2}):(\d{2})$/);
  if (!m) return null;
  const h = Number(m[1]), min = Number(m[2]);
  if (isNaN(h) || isNaN(min)) return null;
  return (h * 60 + min) / (24 * 60);
}

/**
 * 🌟 月報表工作台：取得新增相關服務所需的下拉選單（服務項目、對象、學生清單）
 */
function getMonthQuickAddOptions() {
  try {
    const dd = (typeof getDropdownOptions === 'function') ? getDropdownOptions() : {};
    const stuDir = (typeof getStudentNameDirectory === 'function') ? getStudentNameDirectory() : { students: [] };
    return {
      ok: true,
      services: (dd && Array.isArray(dd.service)) ? dd.service : [],
      targets: (dd && Array.isArray(dd.target)) ? dd.target : [],
      students: (stuDir && Array.isArray(stuDir.students)) ? stuDir.students : []
    };
  } catch (e) {
    return { ok: false, error: '讀取選項失敗：' + e.message };
  }
}

/**
 * 🌟 月報表工作台：新增一筆「相關服務」並嚴格附掛於「📋列表」最底列（不論日期），完成後回傳最新月報表資料
 */
function appendRelatedServiceFromMonthStudio(sheetName, rec) {
  try {
    const r = rec || {};
    if (!r.date) return { ok: false, error: '請選擇日期' };
    if (!r.serviceItem) return { ok: false, error: '請選擇相關服務項目' };
    if (typeof addRecord !== 'function') return { ok: false, error: '找不到列表新增函式' };

    const payload = {
      date: String(r.date).trim(),
      studentName: String(r.studentName || '').trim(),
      optionType: '相關服務',
      serviceItem: String(r.serviceItem || '').trim(),
      target: String(r.target || '').trim(),
      maleCount: r.maleCount !== undefined && r.maleCount !== '' ? Number(r.maleCount) : 0,
      femaleCount: r.femaleCount !== undefined && r.femaleCount !== '' ? Number(r.femaleCount) : 0,
      otherCount: r.otherCount !== undefined && r.otherCount !== '' ? Number(r.otherCount) : 0,
      note: String(r.note || '').trim()
    };
    addRecord(payload);
    SpreadsheetApp.flush();
    try {
      PropertiesService.getDocumentProperties().setProperty('rev_list', String(Date.now()));
    } catch (_) {}

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = sheetName ? ss.getSheetByName(sheetName) : ss.getActiveSheet();
    const monthSheets = getVisibleMonthReportSheets_(ss, false);
    if (sheet && isMonthReportSheet_(sheet)) {
      const fresh = buildMonthPageResponse_(ss, sheet, monthSheets);
      fresh.addedToList = true;
      return fresh;
    }
    return { ok: true, addedToList: true };
  } catch (e) {
    return { ok: false, error: '新增相關服務失敗：' + e.message };
  }
}

/**
 * 🌟 月報表工作台：編輯「📋列表」該筆原始紀錄（日期／學生代號／服務項目／對象／人次／備註），並回傳最新月報表資料
 */
function updateListRecordFromMonthStudio(sheetName, listRow, rec) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const r = rec || {};
    const targetRow = Number(listRow);
    if (!targetRow || targetRow < 3) return { ok: false, error: '無效的列表列號' };
    if (typeof updateRecord !== 'function') return { ok: false, error: '找不到更新函式' };

    const payload = {
      date: String(r.date || '').trim(),
      studentName: String(r.studentId || '').trim(),
      serviceItem: String(r.serviceItem || '').trim(),
      target: String(r.target || '').trim(),
      maleCount: r.male !== undefined && r.male !== '' ? Number(r.male) : 0,
      femaleCount: r.female !== undefined && r.female !== '' ? Number(r.female) : 0,
      otherCount: r.other !== undefined && r.other !== '' ? Number(r.other) : 0,
      note: String(r.note || '').trim()
    };
    updateRecord(targetRow, payload);
    SpreadsheetApp.flush();
    if (typeof bumpSheetRevision_ === 'function') bumpSheetRevision_('rev_list');

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = sheetName ? ss.getSheetByName(sheetName) : ss.getActiveSheet();
    const monthSheets = getVisibleMonthReportSheets_(ss, false);
    if (sheet && isMonthReportSheet_(sheet)) {
      const fresh = buildMonthPageResponse_(ss, sheet, monthSheets);
      fresh.updatedListRecord = true;
      return fresh;
    }
    return { ok: true, updatedListRecord: true };
  } catch (e) {
    return { ok: false, error: '更新列表資料失敗：' + e.message };
  } finally {
    lock.releaseLock();
  }
}

/**
 * 🌟 月報表工作台：直接在工作台補填學生的「名稱轉換」與「導師」並寫回「✅資料」
 */
function upsertStudentConvertedNameFromMonth(sheetName, studentId, displayName, teacher) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const sid = String(studentId || '').trim();
    if (!sid) return { ok: false, error: '缺少學生代號' };

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const dataSheet = ss.getSheetByName(DATA_SHEET_NAME);
    if (!dataSheet) return { ok: false, error: '找不到「✅資料」工作表' };

    const lastR = dataSheet.getLastRow();
    let hitRow = -1;
    if (lastR >= 26) {
      const eVals = dataSheet.getRange(26, 5, lastR - 25, 1).getDisplayValues();
      for (let i = 0; i < eVals.length; i++) {
        if (String(eVals[i][0] || '').trim() === sid) {
          hitRow = 26 + i;
          break;
        }
      }
    }
    if (hitRow === -1) {
      return {
        ok: false,
        error: `「${sid}」尚未出現在「✅資料」名單中（若為班級無需名稱轉換；若為個案請先於「📋列表」新增該生的「填寫學生資訊」）。`
      };
    }

    dataSheet.getRange(hitRow, 6).setValue(String(displayName || '').trim());
    if (teacher !== undefined && teacher !== null && String(teacher).trim() !== '') {
      dataSheet.getRange(hitRow, 7).setValue(String(teacher).trim());
    }
    SpreadsheetApp.flush();
    if (typeof bumpSheetRevision_ === 'function') bumpSheetRevision_('rev_data');

    const sheet = sheetName ? ss.getSheetByName(sheetName) : ss.getActiveSheet();
    const monthSheets = getVisibleMonthReportSheets_(ss, false);
    if (sheet && isMonthReportSheet_(sheet)) {
      const fresh = buildMonthPageResponse_(ss, sheet, monthSheets);
      fresh.updatedStudentConv = true;
      return fresh;
    }
    return { ok: true, updatedStudentConv: true };
  } catch (e) {
    return { ok: false, error: '寫入名稱轉換失敗：' + e.message };
  } finally {
    lock.releaseLock();
  }
}

/**
 * 🌟 月報表工作台（極速版）：僅讀取指定區段的精確列範圍（單次 getDisplayValues），大幅縮短「帶入他月資料」載入時間
 */
function getOtherMonthSectionRows(otherSheetName, secId) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(otherSheetName);
    if (!sheet || !isMonthReportSheet_(sheet)) {
      return { ok: false, error: '找不到指定的月報表「' + otherSheetName + '」' };
    }

    const colIdx = ch => ch.charCodeAt(0) - 65;
    const rows = [];
    let sectionTitle = '';
    let isManual = false;

    if (MONTH_MANUAL_SPECS[secId]) {
      isManual = true;
      const spec = MONTH_MANUAL_SPECS[secId];
      const titleMap = {
        referral: '個案轉介/追蹤輔導',
        meetings: '擔任學校輔導相關會議成員',
        tasks: '其他輔導室交辦事務',
        training: '輔導專業知能進修研習時數'
      };
      sectionTitle = titleMap[secId] || secId;
      const numRows = spec.endRow - spec.startRow + 1;
      // 僅讀 E..K（7 欄）
      const vals = sheet.getRange(spec.startRow, 5, numRows, 7).getDisplayValues();
      for (let i = 0; i < vals.length; i++) {
        const rArr = vals[i];
        const fields = spec.fields.map(f => {
          const v = String(rArr[colIdx(f.col) - 4] || '').trim();
          return {
            label: f.label,
            value: f.type === 'date' ? (normMonthDateKey_(v) || v) : v,
            type: f.type || 'text'
          };
        });
        if (fields.some(f => f.value !== '')) {
          rows.push({
            row: spec.startRow + i,
            context: `第 ${rows.length + 1} 筆（列 ${spec.startRow + i}）`,
            fields: fields
          });
        }
      }
      return { ok: true, sheetName: otherSheetName, sectionTitle: sectionTitle, manual: true, rows: rows };
    }

    const autoRangeSpecs = {
      consult_parent: { title: '家長諮詢服務', startRow: 46, endRow: 95, cols: 8, ctx: r => [r[4], r[5], r[6] ? r[6] + '人次' : ''], fields: [{ c: 7, l: '家長姓名或關係', t: 'text' }] },
      consult_teacher: { title: '教師諮詢服務', startRow: 46, endRow: 95, cols: 12, ctx: r => [r[8], r[9], r[10] ? r[10] + '人次' : ''], fields: [{ c: 11, l: '諮詢老師姓名', t: 'teacher' }] },
      resource: { title: '外部資源連結', startRow: 99, endRow: 149, cols: 9, ctx: r => [r[4], r[5], r[6], r[7] ? r[7] + '人次' : ''], fields: [{ c: 8, l: '職稱與姓名', t: 'text' }] },
      group: { title: '團體輔導', startRow: 153, endRow: 183, cols: 11, ctx: r => [r[6], r[9] ? r[9] + '人次' : ''], fields: [{ c: 4, l: '主題', t: 'text' }, { c: 7, l: '團體時間', t: 'time' }, { c: 10, l: '參加對象', t: 'text' }] },
      class_talk: { title: '班級輔導及輔導宣講', startRow: 186, endRow: 216, cols: 12, ctx: r => [r[4], r[7], r[11] ? r[11] + '人次' : ''], fields: [{ c: 5, l: '主題', t: 'text' }, { c: 9, l: '時間', t: 'time' }] },
      case_conf: { title: '個案研討會', startRow: 219, endRow: 248, cols: 12, ctx: r => [r[4], r[5]], fields: [{ c: 6, l: '時間', t: 'time' }, { c: 8, l: '參與人員', t: 'text' }, { c: 10, l: '辦理地點', t: 'text' }, { c: 11, l: '備註', t: 'text' }] },
      crisis: { title: '安心服務.臨案協處與危機處理', startRow: 251, endRow: 280, cols: 11, ctx: r => [r[4], r[5]], fields: [{ c: 6, l: '時間', t: 'time' }, { c: 8, l: '事件內容概述', t: 'text' }, { c: 10, l: '處理過程記錄', t: 'text' }] },
      other_svc: { title: '其他相關服務', startRow: 315, endRow: 346, cols: 10, ctx: r => [r[4], r[5], r[6], r[8] ? r[8] + '人次' : ''], fields: [{ c: 9, l: '備註', t: 'text' }] }
    };

    const aSpec = autoRangeSpecs[secId];
    if (!aSpec) return { ok: true, sheetName: otherSheetName, sectionTitle: '', manual: false, rows: [] };

    const vals = sheet.getRange(aSpec.startRow, 1, aSpec.endRow - aSpec.startRow + 1, aSpec.cols).getDisplayValues();
    for (let i = 0; i < vals.length; i++) {
      const rArr = vals[i].map(x => String(x || '').trim());
      if (rArr[0] !== '有資料' && rArr[0] !== '待填') continue;
      const fields = aSpec.fields.map(f => ({ label: f.l, value: rArr[f.c] || '', type: f.t }));
      if (fields.some(f => f.value !== '')) {
        rows.push({
          row: aSpec.startRow + i,
          context: aSpec.ctx(rArr).filter(Boolean).join(' · ') || `第 ${aSpec.startRow + i} 列`,
          fields: fields
        });
      }
    }

    return {
      ok: true,
      sheetName: otherSheetName,
      sectionTitle: aSpec.title,
      manual: isManual,
      rows: rows
    };
  } catch (e) {
    return { ok: false, error: '讀取其他月份資料失敗：' + e.message };
  }
}


// ===== FILE: FillReport.js =====
// =========================================================================
// 🌟 ⌛填報小助手 後端核心引擎 (FillReport.js)
// - 直接由 📋列表 + ✅資料 + 不要碰我! 計算，不依賴 ⌛填報!C14:AA 公式
// - 支援多位專輔合併填報（夥伴免設定日期/編碼/二專以上，僅需檢視權限）
// - 支援輸出前偵測 17.其他 / 19.其他，讓使用者先在側邊欄填好說明再輸出 Excel
// =========================================================================

const FILL_SHEET_NAME = '⌛填報';
const FILL_LIST_SHEET_NAME = '📋列表';
const FILL_DATA_SHEET_NAME = '✅資料';
const FILL_REF_SHEET_NAME = '不要碰我!';
const FILL_TEMPLATE_SPREADSHEET_ID = '1G-kcMkRtaBsIB-VqUSoEkg18EYHIbNtLaLuxjhY_p5Y';
const FILL_WEBSITE_URL = 'https://cgs.k12ea.gov.tw/default.aspx';
const FILL_PARTNER_START_ROW = 5; // 第 4 列為標題列，第 5~11 列為輔師1~7
const FILL_PARTNER_SLOTS = 7;     // H5:L11 共 7 列
const FILL_DISPLAY_MODES = ['👶🏻學生代號', '🔄️名稱轉換', '🔢自動編號', '👥二專以上'];

// =========================================================================
// 1. 讀取 / 儲存「⌛填報」操作選項與合併夥伴設定（同步寫在工作表上）
//    夥伴區塊位置：H5:H11 名稱、I5:I11 網址、J5:J11 教師編碼、L5:L11 身分
// =========================================================================

function getFillPageInitData() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const fillSheet = ss.getSheetByName(FILL_SHEET_NAME);
    if (!fillSheet) return { error: `找不到「${FILL_SHEET_NAME}」工作表` };

    const refData = loadRefMaps_(ss);
    const config = readFillConfigFromSheet_(fillSheet);

    return {
      ok: true,
      config: config,
      options: {
        teacherRoles: refData.teacherRoles,
        displayModes: FILL_DISPLAY_MODES
      }
    };
  } catch (e) {
    return { error: '讀取填報設定失敗：' + e.message };
  }
}

function readFillConfigFromSheet_(fillSheet) {
  const tz = fillSheet.getParent().getSpreadsheetTimeZone() || 'Asia/Taipei';
  const eVals = fillSheet.getRange('E4:E8').getValues();
  const teacherCode = eVals[0][0] !== null && eVals[0][0] !== undefined ? String(eVals[0][0]).trim() : '';
  const teacherRole = eVals[1][0] !== null && eVals[1][0] !== undefined ? String(eVals[1][0]).trim() : '';
  const startDate = formatDateYmd_(eVals[2][0], tz);
  const endDate = formatDateYmd_(eVals[3][0], tz);
  const displayMode = eVals[4][0] !== null && eVals[4][0] !== undefined ? String(eVals[4][0]).trim() : '🔢自動編號';

  // 讀取 H5:L11（H=名稱, I=網址, J=教師編碼, K=合併/間隔, L=身分）
  const partnerVals = fillSheet.getRange(FILL_PARTNER_START_ROW, 8, FILL_PARTNER_SLOTS, 5).getValues();

  const partners = [];
  for (let i = 0; i < FILL_PARTNER_SLOTS; i++) {
    const row = partnerVals[i];
    const rawName = row[0] !== null && row[0] !== undefined ? String(row[0]).trim() : '';
    const rawUrl = row[1] !== null && row[1] !== undefined ? String(row[1]).trim() : '';
    const pCode = row[2] !== null && row[2] !== undefined ? String(row[2]).trim() : '';
    const pRole = row[4] !== null && row[4] !== undefined ? String(row[4]).trim() : '';
    if (rawUrl || pCode || pRole) {
      partners.push({
        slotIndex: i,
        name: rawName || `輔師${i + 1}`,
        url: rawUrl,
        teacherCode: pCode,
        teacherRole: pRole
      });
    }
  }

  return {
    teacherCode: teacherCode,
    teacherRole: teacherRole,
    startDate: startDate,
    endDate: endDate,
    displayMode: displayMode,
    partners: partners
  };
}

function saveFillConfig(config, skipFlush) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const fillSheet = ss.getSheetByName(FILL_SHEET_NAME);
    if (!fillSheet) return { error: `找不到「${FILL_SHEET_NAME}」工作表` };

    // 寫回 E4:E8（E6、E7 保持為 Date 物件以相容原工作表公式）
    const startObj = parseYmdToDate_(config.startDate);
    const endObj = parseYmdToDate_(config.endDate);

    fillSheet.getRange('E4:E8').setValues([
      [String(config.teacherCode || '').trim()],
      [String(config.teacherRole || '').trim()],
      [startObj || ''],
      [endObj || ''],
      [String(config.displayMode || '').trim()]
    ]);

    // 寫回夥伴區塊：H5:H11 名稱、I5:I11 網址、J5:J11 教師編碼、L5:L11 身分
    const partners = Array.isArray(config.partners) ? config.partners.slice(0, FILL_PARTNER_SLOTS) : [];
    const hValues = [];
    const iValues = [];
    const jValues = [];
    const lValues = [];

    for (let i = 0; i < FILL_PARTNER_SLOTS; i++) {
      const p = partners[i];
      const hasContent = p && (
        (p.url && String(p.url).trim() !== '') ||
        (p.teacherCode && String(p.teacherCode).trim() !== '') ||
        (p.teacherRole && String(p.teacherRole).trim() !== '')
      );
      if (hasContent) {
        const pName = String(p.name || '').trim() || `輔師${i + 1}`;
        hValues.push([pName]);
        iValues.push([String(p.url || '').trim()]);
        jValues.push([String(p.teacherCode || '').trim()]);
        lValues.push([String(p.teacherRole || '').trim()]);
      } else {
        hValues.push([`輔師${i + 1}`]);
        iValues.push(['']);
        jValues.push(['']);
        lValues.push(['']);
      }
    }

    fillSheet.getRange(FILL_PARTNER_START_ROW, 8, FILL_PARTNER_SLOTS, 1).setValues(hValues);
    fillSheet.getRange(FILL_PARTNER_START_ROW, 9, FILL_PARTNER_SLOTS, 1).setValues(iValues);
    fillSheet.getRange(FILL_PARTNER_START_ROW, 10, FILL_PARTNER_SLOTS, 1).setValues(jValues);
    fillSheet.getRange(FILL_PARTNER_START_ROW, 12, FILL_PARTNER_SLOTS, 1).setValues(lValues);

    if (!skipFlush) SpreadsheetApp.flush();
    return { ok: true };
  } catch (e) {
    return { error: '儲存設定失敗：' + e.message };
  } finally {
    lock.releaseLock();
  }
}

// 🌟 單次 RPC 同時寫回設定並計算預覽（支援單月與多個月區間）
function saveFillConfigAndPreview(config) {
  try {
    const saveRes = saveFillConfig(config, true);
    if (saveRes && saveRes.error) return { ok: false, error: saveRes.error };
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const multi = buildMultiMonthFillReport_(ss, config, {});
    return multi.previewResponse;
  } catch (e) {
    return { ok: false, error: '同步與檢核失敗：' + e.message };
  }
}

// =========================================================================
// 3. 夥伴試算表權限檢查 ＋ 自動帶入夥伴預設編碼/身分
// =========================================================================

function inspectPartnerSpreadsheet(url) {
  try {
    const cleanUrl = String(url || '').trim();
    const id = extractSpreadsheetId_(cleanUrl);
    if (!id) {
      return { ok: false, reason: '網址格式不正確，請貼上完整的 Google 試算表網址' };
    }
    const partnerSS = SpreadsheetApp.openById(id);
    const title = partnerSS.getName();
    const hasList = !!partnerSS.getSheetByName(FILL_LIST_SHEET_NAME);
    const hasData = !!partnerSS.getSheetByName(FILL_DATA_SHEET_NAME);

    let detectedCode = '';
    let detectedRole = '';
    const partnerFill = partnerSS.getSheetByName(FILL_SHEET_NAME);
    if (partnerFill) {
      const vals = partnerFill.getRange('E4:E5').getValues();
      detectedCode = vals[0][0] !== null && vals[0][0] !== undefined ? String(vals[0][0]).trim() : '';
      detectedRole = vals[1][0] !== null && vals[1][0] !== undefined ? String(vals[1][0]).trim() : '';
    }

    if (!hasList) {
      return {
        ok: false,
        title: title,
        reason: `可開啟「${title}」，但找不到「${FILL_LIST_SHEET_NAME}」工作表`
      };
    }

    return {
      ok: true,
      id: id,
      title: title,
      hasData: hasData,
      detectedCode: detectedCode,
      detectedRole: detectedRole
    };
  } catch (e) {
    return {
      ok: false,
      reason: '無法存取（請向夥伴要求至少「檢視者」權限）'
    };
  }
}

// =========================================================================
// 4. 核心計算引擎：100% 還原試算表命名函式規則
// =========================================================================

function getFillPreviewCacheKey_(config) {
  try {
    const cache = CacheService.getDocumentCache();
    const revL = cache.get('rev_list') || '0';
    const revD = cache.get('rev_data') || '0';
    const revF = cache.get('rev_fill') || '0';
    const normPartners = (Array.isArray(config && config.partners) ? config.partners : [])
      .map(p => p ? `${p.url || ''}|${p.teacherCode || ''}|${p.teacherRole || ''}|${p.displayMode || ''}` : '')
      .join(';');
    const raw = [
      revL, revD, revF,
      (config && config.startMonth) || '',
      (config && config.endMonth) || '',
      (config && config.startDate) || '',
      (config && config.endDate) || '',
      (config && config.teacherCode) || '',
      (config && config.teacherRole) || '',
      (config && config.displayMode) || '',
      normPartners
    ].join('||');
    const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, raw, Utilities.Charset.UTF_8);
    const hex = digest.map(b => ('0' + ((b + 256) % 256).toString(16)).slice(-2)).join('');
    return 'fillprev_' + hex;
  } catch (_) {
    return '';
  }
}

function previewFillReport(config) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const multi = buildMultiMonthFillReport_(ss, config, {});
    const resp = multi.previewResponse;
    if (resp && resp.ok) {
      try {
        const key = getFillPreviewCacheKey_(config);
        const json = JSON.stringify(resp);
        if (key && json.length < 95000) {
          CacheService.getDocumentCache().put(key, json, 120);
        }
      } catch (_) {}
    }
    return resp;
  } catch (e) {
    return { ok: false, error: '預覽檢核失敗：' + e.message };
  }
}

function expandFillMonths_(config) {
  let startYM = String(config && config.startMonth || '').trim();
  let endYM = String(config && config.endMonth || '').trim();

  if (!startYM && config && config.startDate) {
    const m = String(config.startDate).trim().match(/^(\d{4})-(\d{2})/);
    if (m) startYM = `${m[1]}-${m[2]}`;
  }
  if (!endYM && config && config.endDate) {
    const m = String(config.endDate).trim().match(/^(\d{4})-(\d{2})/);
    if (m) endYM = `${m[1]}-${m[2]}`;
  }
  if (!endYM) endYM = startYM;

  const sm = startYM.match(/^(\d{4})-(\d{2})$/);
  const em = endYM.match(/^(\d{4})-(\d{2})$/);
  if (!sm || !em) {
    return { ok: false, error: '請先選擇有效的「起始月份」與「結束月份」' };
  }

  const sy = Number(sm[1]), smon = Number(sm[2]);
  const ey = Number(em[1]), emon = Number(em[2]);
  const startIdx = sy * 12 + (smon - 1);
  const endIdx = ey * 12 + (emon - 1);

  if (startIdx > endIdx) {
    return { ok: false, error: '「起始月份」不可晚於「結束月份」' };
  }
  const totalMonths = endIdx - startIdx + 1;
  if (totalMonths > 12) {
    return { ok: false, error: '單次多月填報最多支援 12 個月份，請縮短月份區間。' };
  }

  const months = [];
  for (let idx = startIdx; idx <= endIdx; idx++) {
    const y = Math.floor(idx / 12);
    const m = (idx % 12) + 1;
    const mm = String(m).padStart(2, '0');
    const lastDay = new Date(y, m, 0).getDate();
    const roc = y - 1911;
    months.push({
      ym: `${y}-${mm}`,
      rocLabel: `${roc}.${mm}`,
      fileName: `${roc}.${mm}工作成果`,
      startDate: `${y}-${mm}-01`,
      endDate: `${y}-${mm}-${String(lastDay).padStart(2, '0')}`
    });
  }
  return { ok: true, months: months };
}

function buildMultiMonthFillReport_(mainSS, config, otherNotes) {
  const expanded = expandFillMonths_(config);
  if (!expanded.ok) {
    return {
      ok: false,
      error: expanded.error,
      previewResponse: { ok: false, error: expanded.error }
    };
  }

  const months = expanded.months;
  const notesMap = otherNotes || {};

  // 單月模式：維持原單月結構並附上 months 陣列
  if (months.length === 1) {
    const m = months[0];
    const singleCfg = Object.assign({}, config, { startDate: m.startDate, endDate: m.endDate });
    const calc = buildCombinedFillReport_(mainSS, singleCfg, notesMap);
    if (!calc.ok) return calc;

    calc.previewResponse.isMultiMonth = false;
    calc.previewResponse.monthCount = 1;
    calc.previewResponse.summary.months = [{
      ym: m.ym,
      rocLabel: m.rocLabel,
      fileName: calc.suggestedFileName,
      totalServices: calc.allServiceRows.length,
      totalCases: calc.allCaseRows.length,
      perSource: calc.perSource
    }];

    return {
      ok: true,
      isMultiMonth: false,
      monthCount: 1,
      monthResults: [{ ym: m.ym, rocLabel: m.rocLabel, fileName: calc.suggestedFileName, calc: calc }],
      unfilledOtherCount: calc.unfilledOtherCount,
      previewResponse: calc.previewResponse
    };
  }

  // 多月模式：逐月分開計算（同樣合併所有夥伴），每個月獨立產出檔案
  const monthResults = [];
  const monthSummaries = [];
  const allOtherNoteItems = [];
  const combinedWarnings = [];
  const seenGlobalWarn = {};
  const missingStudentMap = {};
  const combinedMissingStudents = [];
  let totalServices = 0;
  let totalCases = 0;
  let totalUnfilled = 0;
  let sourceCount = 1;

  for (let i = 0; i < months.length; i++) {
    const m = months[i];
    const prefix = `${m.ym}::`;
    const monthNotes = {};
    Object.keys(notesMap).forEach(k => {
      if (k.indexOf(prefix) === 0) {
        monthNotes[k.slice(prefix.length)] = notesMap[k];
      }
    });

    const mCfg = Object.assign({}, config, { startDate: m.startDate, endDate: m.endDate });
    const calc = buildCombinedFillReport_(mainSS, mCfg, monthNotes);
    if (!calc.ok) {
      return {
        ok: false,
        error: calc.error,
        permissionErrors: calc.permissionErrors || [],
        previewResponse: calc.previewResponse
      };
    }

    sourceCount = calc.perSource.length;
    totalServices += calc.allServiceRows.length;
    totalCases += calc.allCaseRows.length;

    monthResults.push({
      ym: m.ym,
      rocLabel: m.rocLabel,
      fileName: calc.suggestedFileName,
      calc: calc
    });

    monthSummaries.push({
      ym: m.ym,
      rocLabel: m.rocLabel,
      fileName: calc.suggestedFileName,
      totalServices: calc.allServiceRows.length,
      totalCases: calc.allCaseRows.length,
      perSource: calc.perSource
    });

    (calc.otherNoteItems || []).forEach(item => {
      const cloned = Object.assign({}, item, {
        key: `${m.ym}::${item.key}`,
        title: `[${m.rocLabel}] ${item.title}`
      });
      allOtherNoteItems.push(cloned);
      if (!cloned.currentValue) totalUnfilled++;
    });

    (calc.missingStudents || []).forEach(ms => {
      if (!missingStudentMap[ms.studentId]) {
        missingStudentMap[ms.studentId] = Object.assign({}, ms, { missingFields: (ms.missingFields || []).slice() });
        combinedMissingStudents.push(missingStudentMap[ms.studentId]);
      } else {
        (ms.missingFields || []).forEach(f => {
          if (missingStudentMap[ms.studentId].missingFields.indexOf(f) === -1) {
            missingStudentMap[ms.studentId].missingFields.push(f);
          }
        });
      }
    });

    (calc.warnings || []).forEach(w => {
      const isGlobal = w.sourceLabel === '合併填報提醒' ||
        (w.message && (w.message.indexOf('教師編碼') !== -1 || w.message.indexOf('尚未選擇「身分」') !== -1));
      if (isGlobal) {
        const gKey = `${w.sourceLabel}::${w.message}`;
        if (!seenGlobalWarn[gKey]) {
          seenGlobalWarn[gKey] = true;
          combinedWarnings.push(w);
        }
      } else {
        combinedWarnings.push({
          sourceLabel: `${m.rocLabel}｜${w.sourceLabel}`,
          message: w.message
        });
      }
    });
  }

  const rangeLabel = `${months[0].rocLabel}～${months[months.length - 1].rocLabel}（共 ${months.length} 個月）`;
  const previewResponse = {
    ok: true,
    isMultiMonth: true,
    monthCount: months.length,
    suggestedFileName: rangeLabel,
    summary: {
      totalServices: totalServices,
      totalCases: totalCases,
      sourceCount: sourceCount,
      months: monthSummaries,
      perSource: []
    },
    otherNoteItems: allOtherNoteItems,
    unfilledOtherCount: totalUnfilled,
    warnings: combinedWarnings,
    missingStudents: combinedMissingStudents,
    permissionErrors: []
  };

  return {
    ok: true,
    isMultiMonth: true,
    monthCount: months.length,
    monthResults: monthResults,
    unfilledOtherCount: totalUnfilled,
    previewResponse: previewResponse
  };
}

function executeOneClickReport(payload, suppressModal) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const config = payload && payload.config ? payload.config : null;
    const otherNotes = payload && payload.otherNotes ? payload.otherNotes : {};
    if (!config) return { ok: false, error: '缺少填報設定資料' };

    // 1. 先將最新設定同步寫回工作表
    const saveRes = saveFillConfig(config);
    if (saveRes && saveRes.error) return { ok: false, error: saveRes.error };

    // 2. 計算並合併所有來源（單月或多月，皆含多位夥伴）
    const multi = buildMultiMonthFillReport_(ss, config, otherNotes);
    if (!multi.ok) {
      return {
        ok: false,
        error: multi.error,
        permissionErrors: multi.permissionErrors || []
      };
    }

    // 2.5 若尚有 17.其他 / 19.其他 未補填說明，強制阻止產出
    if (multi.unfilledOtherCount > 0) {
      return {
        ok: false,
        error: `尚有 ${multi.unfilledOtherCount} 筆「17.其他 / 19.其他」未填寫說明，請全部補填完成後再產出 Excel！`,
        unfilledOtherCount: multi.unfilledOtherCount
      };
    }

    // 3. 逐月複製範本建立獨立「民國年.月工作成果」檔案
    const templateFile = DriveApp.getFileById(FILL_TEMPLATE_SPREADSHEET_ID);
    const files = [];
    let grandTotalServices = 0;
    let grandTotalCases = 0;

    multi.monthResults.forEach(m => {
      const calc = m.calc;
      const newFile = templateFile.makeCopy(m.fileName);
      const newSheetId = newFile.getId();

      const targetSS = SpreadsheetApp.openById(newSheetId);
      const serviceSheet = targetSS.getSheetByName('表A-2-輔導教師-相關服務');
      const caseSheet = targetSS.getSheetByName('表A-1-輔導教師-當月個案');
      if (!serviceSheet || !caseSheet) {
        throw new Error('範本檔案缺少目標工作表（表A-2-輔導教師-相關服務 或 表A-1-輔導教師-當月個案）');
      }

      if (calc.allServiceRows.length > 0) {
        serviceSheet.getRange(5, 1, calc.allServiceRows.length, 8).setValues(calc.allServiceRows);
      }
      if (calc.allCaseRows.length > 0) {
        caseSheet.getRange(6, 1, calc.allCaseRows.length, 15).setValues(calc.allCaseRows);
      }
      SpreadsheetApp.flush();

      grandTotalServices += calc.allServiceRows.length;
      grandTotalCases += calc.allCaseRows.length;

      files.push({
        ym: m.ym,
        rocLabel: m.rocLabel,
        fileName: m.fileName,
        sheetId: newSheetId,
        sheetUrl: `https://docs.google.com/spreadsheets/d/${newSheetId}/edit`,
        downloadUrl: `https://docs.google.com/spreadsheets/d/${newSheetId}/export?format=xlsx`,
        totalServices: calc.allServiceRows.length,
        totalCases: calc.allCaseRows.length
      });
    });

    const first = files[0] || {};
    const isMultiMonth = files.length > 1;
    const displayFileName = isMultiMonth
      ? `${files[0].rocLabel}～${files[files.length - 1].rocLabel}（共 ${files.length} 個月）`
      : (first.fileName || '');

    const result = {
      ok: true,
      isMultiMonth: isMultiMonth,
      monthCount: files.length,
      files: files,
      fileName: displayFileName,
      sheetId: first.sheetId || '',
      sheetUrl: first.sheetUrl || '',
      downloadUrl: first.downloadUrl || '',
      websiteUrl: FILL_WEBSITE_URL,
      totalServices: grandTotalServices,
      totalCases: grandTotalCases,
      unfilledOtherCount: multi.unfilledOtherCount
    };

    // 同步彈出 Material 3 完成視窗（側邊欄仍會同時顯示所有月份連結）
    if (!suppressModal) {
      try {
        showFillResultModal_(result);
      } catch (modalErr) {
        Logger.log('顯示完成彈窗失敗（不影響側邊欄結果）：' + modalErr.message);
      }
    }

    return result;
  } catch (e) {
    return { ok: false, error: '一鍵填報執行失敗：' + e.message };
  }
}

// 🌟 一鍵整合修正視窗：先瞬間彈出視窗顯示動畫，再由前端非同步載入待修正資料（優先命中快取大幅縮短等待時間）
function openFillFixModal(config, otherNotes) {
  try {
    const tpl = __createRemoteTemplate_('FillFixModal');
    tpl.initDataJson = 'null';
    tpl.initRequestJson = JSON.stringify({
      config: config || {},
      otherNotes: otherNotes || {}
    });
    const html = tpl.evaluate().setWidth(940).setHeight(660);
    SpreadsheetApp.getUi().showModalDialog(html, '🛠️ 填報資料整合修正中心');
    return { ok: true };
  } catch (e) {
    return { ok: false, error: '開啟整合修正視窗失敗：' + e.message };
  }
}

function getFillFixModalData(config, otherNotes) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const notes = otherNotes || {};
    let preview = null;

    // 優先命中 120 秒內剛檢核完的 DocumentCache，避免重複讀取多份夥伴試算表
    try {
      const key = getFillPreviewCacheKey_(config);
      if (key) {
        const cached = CacheService.getDocumentCache().get(key);
        if (cached) preview = JSON.parse(cached);
      }
    } catch (_) {}

    if (!preview || !preview.ok) {
      const multi = buildMultiMonthFillReport_(ss, config, notes);
      if (!multi.ok) {
        return { ok: false, error: multi.error || '無法讀取待修正資料' };
      }
      preview = multi.previewResponse || {};
      try {
        const key = getFillPreviewCacheKey_(config);
        const json = JSON.stringify(preview);
        if (key && json.length < 95000) {
          CacheService.getDocumentCache().put(key, json, 120);
        }
      } catch (_) {}
    } else if (Array.isArray(preview.otherNoteItems)) {
      preview.otherNoteItems = preview.otherNoteItems.map(it => {
        const val = notes.hasOwnProperty(it.key) ? String(notes[it.key] || '').trim() : (it.currentValue || '');
        return Object.assign({}, it, { currentValue: val });
      });
    }

    const dd = (typeof getDropdownOptions === 'function') ? getDropdownOptions() : {};
    const refData = loadRefMaps_(ss);

    return {
      ok: true,
      data: {
        config: config || {},
        otherNotes: notes,
        suggestedFileName: preview.suggestedFileName || '',
        isMultiMonth: !!preview.isMultiMonth,
        monthCount: preview.monthCount || 1,
        missingStudents: preview.missingStudents || [],
        otherNoteItems: preview.otherNoteItems || [],
        warnings: preview.warnings || [],
        options: {
          grade: dd.grade || [],
          studentId: dd.studentId || [],
          source: dd.source || [],
          referral: dd.referral || [],
          mainCategory: dd.mainCategory || [],
          subCategory: dd.subCategory || [],
          teacherRoles: refData.teacherRoles || [],
          displayModes: FILL_DISPLAY_MODES
        }
      }
    };
  } catch (e) {
    return { ok: false, error: '載入整合修正資料失敗：' + e.message };
  }
}

function applyFillFixesAndExport(payload) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const cfg = payload && payload.config ? payload.config : null;
    const otherNotes = payload && payload.otherNotes ? payload.otherNotes : {};
    const studentFixes = Array.isArray(payload && payload.studentFixes) ? payload.studentFixes : [];
    const alsoExport = !!(payload && payload.alsoExport);
    if (!cfg) return { ok: false, error: '缺少填報設定' };

    // 1. 補建或更新「📋列表」的「填寫學生資訊」列
    let savedStudentsCount = 0;
    const defaultDate = cfg.startDate || Utilities.formatDate(new Date(), ss.getSpreadsheetTimeZone() || 'Asia/Taipei', 'yyyy-MM-dd');
    studentFixes.forEach(fix => {
      if (!fix || !fix.studentId) return;
      const rec = {
        date: defaultDate,
        studentName: String(fix.studentId).trim(),
        optionType: '填寫學生資訊',
        grade: String(fix.grade || '').trim(),
        gender: String(fix.gender || '').trim(),
        identity: String(fix.identity || '').trim(),
        source: String(fix.source || '').trim(),
        referral: String(fix.referral || '').trim(),
        mainCat: String(fix.mainCat || '').trim(),
        subCat: String(fix.subCat || '').trim()
      };
      if (fix.existingInfoRowIndex && Number(fix.existingInfoRowIndex) >= 3) {
        updateRecord(Number(fix.existingInfoRowIndex), rec);
      } else {
        addRecord(rec);
      }
      savedStudentsCount++;
    });

    // 2. 儲存更新後的填報設定（教師編碼 / 身分 / 顯示名稱等）
    const saveRes = saveFillConfig(cfg);
    if (saveRes && saveRes.error) return { ok: false, error: saveRes.error };

    SpreadsheetApp.flush();
    if (typeof bumpSheetRevision_ === 'function') {
      bumpSheetRevision_('rev_list');
      bumpSheetRevision_('rev_fill');
      bumpSheetRevision_('rev_data');
    }

    if (!alsoExport) {
      return { ok: true, savedStudentsCount: savedStudentsCount };
    }

    // 3. 若勾選直接輸出，緊接著產出檔案並回傳下載連結至修正視窗內
    const exportResult = executeOneClickReport({ config: cfg, otherNotes: otherNotes }, true);
    return {
      ok: !!(exportResult && exportResult.ok),
      error: (exportResult && exportResult.error) || '',
      savedStudentsCount: savedStudentsCount,
      exportResult: exportResult
    };
  } catch (e) {
    return { ok: false, error: '套用修正失敗：' + e.message };
  }
}

function showFillResultModal_(result) {
  const tpl = __createRemoteTemplate_('FillResultModal');
  tpl.fileName = result.fileName || '';
  tpl.totalServices = result.totalServices || 0;
  tpl.totalCases = result.totalCases || 0;
  tpl.downloadUrl = result.downloadUrl || '#';
  tpl.websiteUrl = result.websiteUrl || FILL_WEBSITE_URL;
  tpl.sheetUrl = result.sheetUrl || '#';
  tpl.filesJson = JSON.stringify(result.files || []);
  const isMulti = Array.isArray(result.files) && result.files.length > 1;
  const html = tpl.evaluate().setWidth(isMulti ? 460 : 420).setHeight(isMulti ? 490 : 415);
  SpreadsheetApp.getUi().showModalDialog(html, ' ');
}

function buildCombinedFillReport_(mainSS, config, otherNotes) {
  const startDateObj = parseYmdToDate_(config.startDate);
  const endDateObj = parseYmdToDate_(config.endDate);
  if (!startDateObj || !endDateObj) {
    return {
      ok: false,
      error: '請先填寫有效的「開始日期」與「結束日期」',
      previewResponse: { ok: false, error: '請先填寫有效的「開始日期」與「結束日期」' }
    };
  }
  if (startDateObj.getTime() > endDateObj.getTime()) {
    return {
      ok: false,
      error: '「開始日期」不可晚於「結束日期」',
      previewResponse: { ok: false, error: '「開始日期」不可晚於「結束日期」' }
    };
  }

  const rocYear = startDateObj.getFullYear() - 1911;
  const mm = String(startDateObj.getMonth() + 1).padStart(2, '0');
  const suggestedFileName = `${rocYear}.${mm}工作成果`;

  const mainRef = loadRefMaps_(mainSS);
  const activePartners = (Array.isArray(config.partners) ? config.partners : [])
    .filter(p => p && p.url && String(p.url).trim() !== '');
  const isMergedMode = activePartners.length > 0;

  const permissionErrors = [];
  const warnings = [];
  const otherNoteItems = [];
  const perSource = [];
  const allServiceRows = [];
  const allCaseRows = [];
  const usedTeacherCodes = {};

  // --- 1. 準備所有來源清單（先做權限預檢） ---
  const sources = [{
    sourceKey: 'main',
    label: '主要',
    ss: mainSS,
    url: mainSS.getUrl(),
    teacherCode: String(config.teacherCode || '').trim(),
    teacherRole: String(config.teacherRole || '').trim(),
    displayMode: String(config.displayMode || '🔢自動編號').trim(),
    isPartner: false
  }];

  if (isMergedMode && sources[0].displayMode !== '👥二專以上') {
    warnings.push({
      sourceLabel: '合併填報提醒',
      message: `已加入 ${activePartners.length} 位合併夥伴，建議將本人的「顯示名稱」切為「👥二專以上」，避免與夥伴學生代號重複。`
    });
  }

  activePartners.forEach((p, idx) => {
    const pName = String(p.name || '').trim() || `輔師${idx + 1}`;
    const pUrl = String(p.url || '').trim();
    const pId = extractSpreadsheetId_(pUrl);
    if (!pId) {
      permissionErrors.push({ name: pName, url: pUrl, reason: '網址格式無效' });
      return;
    }
    try {
      const pSS = SpreadsheetApp.openById(pId);
      let pCode = String(p.teacherCode || '').trim();
      let pRole = String(p.teacherRole || '').trim();
      // 若側邊欄尚未手填，嘗試自動讀取對方 ⌛填報!E4:E5 當備援（夥伴仍無需設日期或二專以上）
      if (!pCode || !pRole) {
        const pFill = pSS.getSheetByName(FILL_SHEET_NAME);
        if (pFill) {
          const vals = pFill.getRange('E4:E5').getValues();
          if (!pCode && vals[0][0]) pCode = String(vals[0][0]).trim();
          if (!pRole && vals[1][0]) pRole = String(vals[1][0]).trim();
        }
      }
      if (!pRole) pRole = String(config.teacherRole || '').trim();

      sources.push({
        sourceKey: `partner_${idx}`,
        label: pName,
        ss: pSS,
        url: pUrl,
        teacherCode: pCode,
        teacherRole: pRole,
        // 合併夥伴一律自動採用 👥二專以上，夥伴完全不必自己開試算表切換！
        displayMode: '👥二專以上',
        isPartner: true
      });
    } catch (e) {
      permissionErrors.push({
        name: pName,
        url: pUrl,
        reason: '尚未取得檢視權限或無法開啟'
      });
    }
  });

  if (permissionErrors.length > 0) {
    const msg = `有 ${permissionErrors.length} 位夥伴試算表無法存取，請先確認權限。`;
    return {
      ok: false,
      error: msg,
      permissionErrors: permissionErrors,
      previewResponse: {
        ok: false,
        error: msg,
        permissionErrors: permissionErrors,
        suggestedFileName: suggestedFileName
      }
    };
  }

  // --- 2. 檢查教師編碼完整性與重複（含 Q10 提示） ---
  sources.forEach(src => {
    if (!src.teacherCode) {
      warnings.push({
        sourceLabel: src.label,
        message: '尚未填寫「教師編碼」（常見問題 Q10：操作選項漏填會導致填報資料異常，請依各校自訂規則填入）。'
      });
    } else if (usedTeacherCodes[src.teacherCode]) {
      warnings.push({
        sourceLabel: src.label,
        message: `教師編碼「${src.teacherCode}」與「${usedTeacherCodes[src.teacherCode]}」重複，請改用不同編碼避免撞號！`
      });
    } else {
      usedTeacherCodes[src.teacherCode] = src.label;
    }

    if (!src.teacherRole) {
      warnings.push({
        sourceLabel: src.label,
        message: '尚未選擇「身分」，產出的身分代碼會是空白。'
      });
    }
  });

  // --- 3. 逐一計算各試算表之相關服務與當月個案 ---
  let unfilledOtherCount = 0;
  const missingStudents = [];

  sources.forEach(src => {
    const res = computeSingleSpreadsheetReport_(src.ss, {
      sourceKey: src.sourceKey,
      sourceLabel: src.label,
      isPartner: !!src.isPartner,
      startDate: startDateObj,
      endDate: endDateObj,
      teacherCode: src.teacherCode,
      teacherRole: src.teacherRole,
      displayMode: src.displayMode,
      fallbackRef: mainRef,
      otherNotes: otherNotes || {}
    });

    res.serviceRows.forEach(r => allServiceRows.push(r));
    res.caseRows.forEach(r => allCaseRows.push(r));
    res.warnings.forEach(w => warnings.push(w));
    (res.missingStudents || []).forEach(ms => missingStudents.push(ms));
    res.otherNoteItems.forEach(item => {
      otherNoteItems.push(item);
      if (!item.currentValue) unfilledOtherCount++;
    });

    perSource.push({
      sourceKey: src.sourceKey,
      label: src.label,
      teacherCode: src.teacherCode,
      teacherRole: src.teacherRole,
      displayMode: src.displayMode,
      serviceCount: res.serviceRows.length,
      caseCount: res.caseRows.length
    });
  });

  // Q10：若全部來源當期 0 筆資料，給予精準排查提示
  if (allServiceRows.length === 0 && allCaseRows.length === 0) {
    warnings.push({
      sourceLabel: '查無當期資料',
      message: '此日期區間沒有任何相關服務或個別輔導紀錄。請確認開始／結束日期是否正確，以及「📋列表」是否已有該區間資料。'
    });
  }

  const previewResponse = {
    ok: true,
    suggestedFileName: suggestedFileName,
    summary: {
      totalServices: allServiceRows.length,
      totalCases: allCaseRows.length,
      sourceCount: sources.length,
      perSource: perSource
    },
    otherNoteItems: otherNoteItems,
    unfilledOtherCount: unfilledOtherCount,
    warnings: warnings,
    missingStudents: missingStudents,
    permissionErrors: []
  };

  return {
    ok: true,
    suggestedFileName: suggestedFileName,
    allServiceRows: allServiceRows,
    allCaseRows: allCaseRows,
    perSource: perSource,
    otherNoteItems: otherNoteItems,
    unfilledOtherCount: unfilledOtherCount,
    warnings: warnings,
    missingStudents: missingStudents,
    previewResponse: previewResponse
  };
}

function computeSingleSpreadsheetReport_(ss, opts) {
  const listSheet = ss.getSheetByName(FILL_LIST_SHEET_NAME);
  if (!listSheet) {
    throw new Error(`「${opts.sourceLabel}」找不到「${FILL_LIST_SHEET_NAME}」工作表`);
  }

  const ref = loadRefMaps_(ss, opts.fallbackRef);
  const dataMaps = loadStudentDataMaps_(ss);

  const startMs = opts.startDate.getTime();
  const endMs = opts.endDate.getTime();
  const teacherCode = opts.teacherCode || '';
  const roleCode = lookupCode_(ref.roleMap, opts.teacherRole);
  const displayMode = opts.displayMode || '🔢自動編號';
  const otherNotes = opts.otherNotes || {};

  const lastRow = listSheet.getLastRow();
  const lastCol = listSheet.getLastColumn();
  if (lastRow < 3 || lastCol < 4) {
    return { serviceRows: [], caseRows: [], otherNoteItems: [], warnings: [] };
  }

  const headerMap = getHeaderIndexMap_(listSheet);
  const idxDate = findListCol_(headerMap, ['日期'], 1);
  const idxStudent = findListCol_(headerMap, ['學生代號', '學生姓名', '姓名'], 2);
  const idxOption = findListCol_(headerMap, ['選項', '類別', '選項 (類別)', '選項(類別)'], 3);
  const idxService = findListCol_(headerMap, ['服務項目', '相關服務'], 5);
  const idxTarget = findListCol_(headerMap, ['對象', '服務對象'], 6);
  const idxMale = findListCol_(headerMap, ['服務人次(生理男)', '男'], 7);
  const idxFemale = findListCol_(headerMap, ['服務人次(生理女)', '女'], 8);
  const idxOther = findListCol_(headerMap, ['服務人次(其他)', '其他'], 9);
  const idxGrade = findListCol_(headerMap, ['學生年級', '年級'], 11);
  const idxGender = findListCol_(headerMap, ['學生性別', '性別'], 12);
  const idxIdentity = findListCol_(headerMap, ['學生身分', '身分'], 13);
  const idxSource = findListCol_(headerMap, ['個案來源'], 14);
  const idxReferral = findListCol_(headerMap, ['轉介概況'], 15);
  const idxMainCat = findListCol_(headerMap, ['個案類別(主)', '個案類別( 主)'], 16);
  const idxSubCat = findListCol_(headerMap, ['個案類別(副)'], 17);

  const rawValues = listSheet.getRange(3, 1, lastRow - 2, lastCol).getValues();

  // 解析所有列，同時建立：
  // 1) 當期相關服務唯一組合 + 全部日期內 (服務項目, 對象) 人次加總（精準對應 SUMIFS）
  // 2) 每位學生的歷史紀錄陣列（精準對應 最新資訊 / 最新年級 / 個案來源填報）
  // 3) 當期個別輔導不重複學生清單（保持首次出現順序，對應 UNIQUE(FILTER(...))）
  const uniqueServicePairs = [];
  const seenServicePairKey = {};
  const serviceTotalsByPair = {};

  const studentHistory = {};
  const uniqueCaseStudents = [];
  const seenCaseStudent = {};

  for (let i = 0; i < rawValues.length; i++) {
    const row = rawValues[i];
    const rowNum = i + 3;
    const dateObj = toLocalDateOnly_(row[idxDate]);
    const dateMs = dateObj ? dateObj.getTime() : NaN;
    const inRange = !isNaN(dateMs) && dateMs >= startMs && dateMs <= endMs;

    const studentId = cellStr_(row[idxStudent]);
    const option = cellStr_(row[idxOption]);
    const serviceText = cellStr_(row[idxService]);
    const targetText = cellStr_(row[idxTarget]);

    // 對應 SUMIFS(人次性別, 列表_日期>=開始, 列表_日期<=結束, 列表_對象=對象, 列表_服務項目=服務項目)
    if (inRange && (serviceText !== '' || targetText !== '')) {
      const pairKey = `${serviceText}\u0001${targetText}`;
      if (!serviceTotalsByPair[pairKey]) {
        serviceTotalsByPair[pairKey] = { male: 0, female: 0, other: 0 };
      }
      serviceTotalsByPair[pairKey].male += toNum_(row[idxMale]);
      serviceTotalsByPair[pairKey].female += toNum_(row[idxFemale]);
      serviceTotalsByPair[pairKey].other += toNum_(row[idxOther]);

      if (option === '相關服務' && !seenServicePairKey[pairKey]) {
        seenServicePairKey[pairKey] = true;
        uniqueServicePairs.push({ serviceText: serviceText, targetText: targetText, pairKey: pairKey });
      }
    }

    if (studentId !== '') {
      if (!studentHistory[studentId]) studentHistory[studentId] = [];
      studentHistory[studentId].push({
        rowNum: rowNum,
        dateObj: dateObj,
        dateMs: dateMs,
        option: option,
        grade: cellStr_(row[idxGrade]),
        gender: cellStr_(row[idxGender]),
        identity: cellStr_(row[idxIdentity]),
        source: cellStr_(row[idxSource]),
        referral: cellStr_(row[idxReferral]),
        mainCat: cellStr_(row[idxMainCat]),
        subCat: cellStr_(row[idxSubCat])
      });

      if (inRange && option === '個別輔導' && !seenCaseStudent[studentId]) {
        seenCaseStudent[studentId] = true;
        uniqueCaseStudents.push(studentId);
      }
    }
  }

  const serviceRows = [];
  const caseRows = [];
  const otherNoteItems = [];
  const warnings = [];

  // --- 組裝「相關服務填報」(8 欄: C..J) ---
  uniqueServicePairs.forEach((pair, idx) => {
    if (!pair.serviceText) return;
    const serviceCode = lookupCode_(ref.serviceMap, pair.serviceText);
    if (serviceCode === '' || serviceCode === null || serviceCode === undefined) return;
    const targetCode = pair.targetText ? lookupCode_(ref.targetMap, pair.targetText) : '';
    const totals = serviceTotalsByPair[pair.pairKey] || { male: 0, female: 0, other: 0 };

    const isOtherService = String(serviceCode) === '17';
    let otherDesc = '0';
    if (isOtherService) {
      const noteKey = `svc::${opts.sourceKey}::${pair.serviceText}::${pair.targetText}::${idx}`;
      const filled = String(otherNotes[noteKey] || '').trim();
      otherDesc = filled;
      otherNoteItems.push({
        key: noteKey,
        type: 'service',
        sourceLabel: opts.sourceLabel,
        teacherCode: teacherCode,
        title: `${pair.serviceText}（對象：${pair.targetText || '未填'}）`,
        fieldLabel: '相關服務「其他說明」',
        currentValue: filled
      });
    }

    serviceRows.push([
      teacherCode,
      roleCode,
      serviceCode,
      otherDesc,
      targetCode,
      totals.male,
      totals.female,
      totals.other
    ]);
  });

  // --- 組裝「當月個案填報」(15 欄: M..AA) ---
  // 偵測是否「完全沒有早於開始日期的個別輔導紀錄」（剛啟用工具第一個月，用於 Q4 提示）
  let hasAnyEarlierCounselingInSheet = false;
  for (let sid in studentHistory) {
    const hist = studentHistory[sid];
    for (let k = 0; k < hist.length; k++) {
      if (hist[k].option === '個別輔導' && !isNaN(hist[k].dateMs) && hist[k].dateMs < startMs) {
        hasAnyEarlierCounselingInSheet = true;
        break;
      }
    }
    if (hasAnyEarlierCounselingInSheet) break;
  }

  let newCaseCountThisSource = 0;
  const missingStudents = [];
  uniqueCaseStudents.forEach(studentId => {
    const history = studentHistory[studentId] || [];

    const displayId = resolveDisplayName_(displayMode, studentId, teacherCode, dataMaps);
    const missingAutoId = !displayId || String(displayId).indexOf('未填學生資訊') !== -1;
    if (missingAutoId) {
      warnings.push({
        sourceLabel: opts.sourceLabel,
        message: `學生「${studentId}」尚無有效自動編號（常見問題 Q8：使用「自動編號 / 二專以上」前，需先於「📋列表」新增該生的「填寫學生資訊」）。`
      });
    }

    const gradeNum = computeLatestGradeNum_(history, opts.startDate, ref.gradeColumn);
    const genderVal = computeLatestInfo_(history, 'gender');
    const identityNum = extractNumbersCsv_(computeLatestInfo_(history, 'identity'));

    // 輔導概況與個案來源（以全表最早一次個別輔導日期判斷）
    let minCounselingMs = Infinity;
    let sessionCount = 0;
    for (let j = 0; j < history.length; j++) {
      const h = history[j];
      if (h.option === '個別輔導' && !isNaN(h.dateMs)) {
        if (h.dateMs < minCounselingMs) minCounselingMs = h.dateMs;
        if (h.dateMs >= startMs && h.dateMs <= endMs) sessionCount++;
      }
    }

    const counselingStatus = (minCounselingMs < startMs) ? '2' : '1';
    if (counselingStatus === '1') newCaseCountThisSource++;
    const isNewCaseThisPeriod = (minCounselingMs >= startMs && minCounselingMs <= endMs);
    const caseSourceNum = isNewCaseThisPeriod ? extractNumbersCsv_(computeLatestInfo_(history, 'source')) : '0';

    const referralNum = extractNumbersCsv_(computeLatestInfo_(history, 'referral'));
    const mainCatNum = extractNumbersCsv_(computeLatestInfo_(history, 'mainCat'));
    const subCatExtracted = extractNumbersCsv_(computeLatestInfo_(history, 'subCat'));
    const subCatNum = subCatExtracted === '' ? '0' : subCatExtracted;

    // 檢查基本資料缺漏提醒
    const missingFields = [];
    if (!gradeNum) missingFields.push('年級');
    if (!genderVal) missingFields.push('性別');
    if (!mainCatNum) missingFields.push('個案類別(主)');
    if (missingFields.length > 0) {
      warnings.push({
        sourceLabel: opts.sourceLabel,
        message: `個案「${studentId}」缺少：${missingFields.join('、')}`
      });
    }

    if (!opts.isPartner && (missingAutoId || missingFields.length > 0)) {
      const reasons = missingFields.slice();
      if (missingAutoId) reasons.unshift('自動編號（缺少學生資訊列）');
      let latestInfoRow = null;
      for (let j = history.length - 1; j >= 0; j--) {
        if (history[j].option === '填寫學生資訊' || history[j].option === '學生資訊') {
          latestInfoRow = history[j];
          break;
        }
      }
      let normGender = computeLatestInfo_(history, 'gender');
      if (normGender === '男') normGender = '生理男';
      else if (normGender === '女') normGender = '生理女';
      missingStudents.push({
        studentId: studentId,
        missingFields: reasons,
        existingInfoRowIndex: latestInfoRow ? latestInfoRow.rowNum : 0,
        existing: {
          grade: computeLatestInfo_(history, 'grade'),
          gender: normGender,
          identity: computeLatestInfo_(history, 'identity'),
          source: computeLatestInfo_(history, 'source'),
          referral: computeLatestInfo_(history, 'referral'),
          mainCat: computeLatestInfo_(history, 'mainCat'),
          subCat: computeLatestInfo_(history, 'subCat')
        }
      });
    }

    // 主類別 19.其他說明
    let mainOtherDesc = '0';
    if (String(mainCatNum) === '19') {
      const noteKey = `case_main::${opts.sourceKey}::${studentId}`;
      const filled = String(otherNotes[noteKey] || '').trim();
      mainOtherDesc = filled;
      otherNoteItems.push({
        key: noteKey,
        type: 'case_main',
        sourceLabel: opts.sourceLabel,
        teacherCode: teacherCode,
        title: `${studentId}${displayId && displayId !== studentId ? '（' + displayId + '）' : ''}`,
        fieldLabel: '個案類別(主)「19.其他」說明',
        currentValue: filled
      });
    }

    // 副類別含 19（不論順位，只要包含 19 即提醒補填）
    const subCatTokens = String(subCatNum).split(',').map(s => s.trim()).filter(Boolean);
    let subOtherDesc = '0';
    if (subCatTokens.indexOf('19') !== -1) {
      const noteKey = `case_sub::${opts.sourceKey}::${studentId}`;
      const filled = String(otherNotes[noteKey] || '').trim();
      subOtherDesc = filled;
      otherNoteItems.push({
        key: noteKey,
        type: 'case_sub',
        sourceLabel: opts.sourceLabel,
        teacherCode: teacherCode,
        title: `${studentId}${displayId && displayId !== studentId ? '（' + displayId + '）' : ''}`,
        fieldLabel: '個案類別(副)「19.其他」說明',
        currentValue: filled
      });
    }

    caseRows.push([
      teacherCode,
      roleCode,
      displayId,
      toSheetNumberIfInt_(gradeNum),
      genderVal,
      '', // 學生性別其他說明
      toSheetNumberIfInt_(identityNum),
      toSheetNumberIfInt_(counselingStatus),
      toSheetNumberIfInt_(caseSourceNum),
      toSheetNumberIfInt_(referralNum),
      toSheetNumberIfInt_(mainCatNum),
      mainOtherDesc,
      toSheetNumberIfInt_(subCatNum),
      subOtherDesc,
      sessionCount
    ]);
  });

  // Q4：剛啟用工具第一個月（表內無更早個輔紀錄）且有新案時，提醒可能需手動改舊案
  if (!hasAnyEarlierCounselingInSheet && newCaseCountThisSource > 0) {
    warnings.push({
      sourceLabel: opts.sourceLabel,
      message: '首次啟用工具提示（Q4）：系統依「📋列表」歷史判斷新舊案，若其中有上學期舊案，下載 Excel 後手動改輔導概況為 2 即可，下個月起便會自動判讀。'
    });
  }

  return {
    serviceRows: serviceRows,
    caseRows: caseRows,
    otherNoteItems: otherNoteItems,
    warnings: warnings,
    missingStudents: missingStudents
  };
}

// =========================================================================
// 5. 內部輔助函式
// =========================================================================

function loadRefMaps_(ss, fallbackRef) {
  const refSheet = ss.getSheetByName(FILL_REF_SHEET_NAME);
  if (!refSheet) {
    if (fallbackRef) return fallbackRef;
    throw new Error(`找不到「${FILL_REF_SHEET_NAME}」工作表`);
  }

  const lastRow = refSheet.getLastRow();
  const lastCol = Math.min(Math.max(refSheet.getLastColumn(), 10), 20);
  const values = refSheet.getRange(1, 1, lastRow, lastCol).getValues();

  const serviceMap = {};
  const targetMap = {};
  const roleMap = {};
  const teacherRoles = [];
  const gradeColumn = []; // 保留完整列順序（index 0 = 第 1 列），對應 INDEX('不要碰我!'!$J:$J, MATCH(...) + year_diff)

  for (let r = 0; r < values.length; r++) {
    const code = values[r][0];
    const svc = cellStr_(values[r][1]);
    const tgt = cellStr_(values[r][2]);
    const role = cellStr_(values[r][3]);
    const grade = cellStr_(values[r][9]);
    gradeColumn.push(grade);

    if (r >= 2) {
      if (svc && !serviceMap.hasOwnProperty(svc)) serviceMap[svc] = code;
      if (tgt && !targetMap.hasOwnProperty(tgt)) targetMap[tgt] = code;
      if (role && !roleMap.hasOwnProperty(role)) {
        roleMap[role] = code;
        teacherRoles.push(role);
      }
    }
  }

  return {
    serviceMap: serviceMap,
    targetMap: targetMap,
    roleMap: roleMap,
    teacherRoles: teacherRoles,
    gradeColumn: gradeColumn
  };
}

function loadStudentDataMaps_(ss) {
  const autoIdMap = {};
  const nameConvMap = {};
  const dataSheet = ss.getSheetByName(FILL_DATA_SHEET_NAME);
  if (!dataSheet) return { autoIdMap: autoIdMap, nameConvMap: nameConvMap };

  const lastRow = dataSheet.getLastRow();
  if (lastRow < 25) return { autoIdMap: autoIdMap, nameConvMap: nameConvMap };

  // D欄 = 自動編號(可更改), E欄 = 學生代號, F欄 = 名稱轉換
  const vals = dataSheet.getRange(25, 4, lastRow - 24, 3).getDisplayValues();
  for (let i = 0; i < vals.length; i++) {
    const autoId = String(vals[i][0] || '').trim();
    const studentId = String(vals[i][1] || '').trim();
    const convName = String(vals[i][2] || '').trim();
    if (!studentId) continue;
    if (!autoIdMap.hasOwnProperty(studentId)) autoIdMap[studentId] = autoId;
    if (!nameConvMap.hasOwnProperty(studentId)) nameConvMap[studentId] = convName;
  }

  return { autoIdMap: autoIdMap, nameConvMap: nameConvMap };
}

function resolveDisplayName_(displayMode, studentId, teacherCode, dataMaps) {
  if (displayMode === '👶🏻學生代號') return studentId;
  if (displayMode === '🔄️名稱轉換') return dataMaps.nameConvMap[studentId] || '';
  const autoId = dataMaps.autoIdMap.hasOwnProperty(studentId) ? dataMaps.autoIdMap[studentId] : '';
  if (displayMode === '🔢自動編號') return autoId;
  if (displayMode === '👥二專以上') return autoId ? `${teacherCode}${autoId}` : '';
  return autoId || studentId;
}

function computeLatestInfo_(history, field) {
  let best = null;
  for (let i = 0; i < history.length; i++) {
    const h = history[i];
    if (!h[field]) continue;
    if (!best) {
      best = h;
      continue;
    }
    const aTime = isNaN(h.dateMs) ? -Infinity : h.dateMs;
    const bTime = isNaN(best.dateMs) ? -Infinity : best.dateMs;
    if (aTime > bTime || (aTime === bTime && h.rowNum > best.rowNum)) {
      best = h;
    }
  }
  if (!best) return '';
  const result = best[field];
  if (result === '0.刪除副類別') return '';
  if (result === '女') return '生理女';
  if (result === '男') return '生理男';
  return result;
}

function computeLatestGradeNum_(history, startDateObj, gradeColumn) {
  let best = null;
  for (let i = 0; i < history.length; i++) {
    const h = history[i];
    if (!h.grade) continue;
    if (!best) {
      best = h;
      continue;
    }
    const aTime = isNaN(h.dateMs) ? -Infinity : h.dateMs;
    const bTime = isNaN(best.dateMs) ? -Infinity : best.dateMs;
    if (aTime > bTime || (aTime === bTime && h.rowNum > best.rowNum)) {
      best = h;
    }
  }
  if (!best || !best.dateObj) return '';

  const getAY = d => d.getFullYear() - ((d.getMonth() + 1) < 8 ? 1 : 0);
  const startAY = getAY(startDateObj);
  const latestAY = getAY(best.dateObj);
  const yearDiff = startAY - latestAY;

  let resolvedGrade = best.grade;
  if (yearDiff > 0) {
    const idx = gradeColumn.indexOf(best.grade);
    if (idx !== -1 && idx + yearDiff < gradeColumn.length) {
      resolvedGrade = gradeColumn[idx + yearDiff];
    } else {
      resolvedGrade = '';
    }
  }
  return extractNumbersCsv_(resolvedGrade);
}

function extractNumbersCsv_(str) {
  if (!str) return '';
  const parts = String(str).split(',');
  const nums = [];
  for (let i = 0; i < parts.length; i++) {
    const m = parts[i].match(/\d+/);
    if (m) nums.push(m[0]);
  }
  return nums.join(',');
}

function lookupCode_(map, key) {
  const k = cellStr_(key);
  if (!k || !map.hasOwnProperty(k)) return '';
  return map[k];
}

function findListCol_(headerMap, names, fallbackIdx) {
  for (let i = 0; i < names.length; i++) {
    if (headerMap.hasOwnProperty(names[i])) return headerMap[names[i]];
  }
  return fallbackIdx;
}

function extractSpreadsheetId_(url) {
  if (!url || typeof url !== 'string') return null;
  const m = url.match(/spreadsheets\/d\/([a-zA-Z0-9_-]+)(?:\/|$)/);
  return m && m[1] ? m[1] : null;
}

function cellStr_(val) {
  if (val === null || val === undefined) return '';
  return String(val).trim();
}

function toNum_(val) {
  if (val === null || val === undefined || val === '') return 0;
  const n = Number(val);
  return isNaN(n) ? 0 : n;
}

function toSheetNumberIfInt_(val) {
  if (val === '' || val === null || val === undefined) return '';
  const s = String(val).trim();
  if (/^\d+$/.test(s)) return Number(s);
  return s;
}

function toLocalDateOnly_(val) {
  if (val instanceof Date && !isNaN(val.getTime())) {
    return new Date(val.getFullYear(), val.getMonth(), val.getDate());
  }
  if (typeof val === 'string') {
    const m = val.trim().match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})/);
    if (m) return new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
  }
  return null;
}

function parseYmdToDate_(ymd) {
  if (!ymd) return null;
  if (ymd instanceof Date && !isNaN(ymd.getTime())) {
    return new Date(ymd.getFullYear(), ymd.getMonth(), ymd.getDate());
  }
  const m = String(ymd).trim().match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})$/);
  if (!m) return null;
  return new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
}

function formatDateYmd_(val, tz) {
  if (!val) return '';
  if (val instanceof Date && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, tz || 'Asia/Taipei', 'yyyy-MM-dd');
  }
  const d = parseYmdToDate_(val);
  if (!d) return '';
  const yyyy = d.getFullYear();
  const mm = String(d.getMonth() + 1).padStart(2, '0');
  const dd = String(d.getDate()).padStart(2, '0');
  return `${yyyy}-${mm}-${dd}`;
}

// =========================================================================
// 6. 測試比對輔助：比對新引擎輸出與工作表 ⌛填報!C16:AA 既有公式結果
// =========================================================================

function verifyFillParityWithSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const fillSheet = ss.getSheetByName(FILL_SHEET_NAME);
  const cfg = readFillConfigFromSheet_(fillSheet);
  // 僅比對主試算表（不含夥伴）與目前 ⌛填報!C16:J、M16:AA
  const singleCfg = Object.assign({}, cfg, { partners: [] });
  const calc = buildCombinedFillReport_(ss, singleCfg, {});

  const sheetSvc = fillSheet.getRange('C17:J100').getDisplayValues().filter(r => r.some(c => c !== ''));
  const sheetCases = fillSheet.getRange('M17:AA100').getDisplayValues().filter(r => r.some(c => c !== ''));

  const normRow = r => r.map(c => String(c === null || c === undefined ? '' : c).trim());
  const svcDiffs = [];
  const caseDiffs = [];

  const maxSvc = Math.max(sheetSvc.length, calc.allServiceRows.length);
  for (let i = 0; i < maxSvc; i++) {
    const a = normRow(sheetSvc[i] || []);
    const b = normRow(calc.allServiceRows[i] || []);
    if (JSON.stringify(a) !== JSON.stringify(b)) {
      svcDiffs.push({ row: i + 16, sheet: a, engine: b });
    }
  }

  const maxCase = Math.max(sheetCases.length, calc.allCaseRows.length);
  for (let i = 0; i < maxCase; i++) {
    const a = normRow(sheetCases[i] || []);
    const b = normRow(calc.allCaseRows[i] || []);
    if (JSON.stringify(a) !== JSON.stringify(b)) {
      caseDiffs.push({ row: i + 16, sheet: a, engine: b });
    }
  }

  Logger.log(JSON.stringify({
    sheetSvcCount: sheetSvc.length,
    engineSvcCount: calc.allServiceRows.length,
    svcDiffs: svcDiffs,
    sheetCaseCount: sheetCases.length,
    engineCaseCount: calc.allCaseRows.length,
    caseDiffs: caseDiffs
  }, null, 2));
}


// ===== FILE: MoveData.js =====
// =========================================================================
// 🌟 🚚搬資料小助手 後端引擎 (MoveData.js)
// - 雙向同步 🚚搬資料!B6 (舊試算表版本) 與 B7 (舊試算表網址)
// - 動態從 🚚搬資料!C7:C 讀取支援版本清單，保留規則表可更動性
// - 智慧預檢舊試算表：檢查權限、自動偵測版本號、預覽將搬移的項目與筆數
// - 支援「我是第一次用，不必搬資料」一鍵隱藏工作表並同步收起側邊欄標籤
// =========================================================================

const MOVE_SHEET_NAME = '🚚搬資料';
const MOVE_SMART_VERSION_LABEL = '5.0 以上（智慧標題對齊・免維護）';

// 🌟 6.0 預設欄位同義詞清單（若 🚚搬資料!Q7:R 有維護自訂同義詞表，會自動優先合併！）
const DEFAULT_MOVE_LIST_SYNONYMS = {
  '時間戳記': ['時間戳記', 'Timestamp'],
  '日期': ['日期'],
  '學生代號': ['學生代號', '學生姓名', '姓名'],
  '選項': ['選項', '類別', '選項 (類別)', '選項(類別)'],
  '個別輔導備註': ['個別輔導備註'],
  '服務項目': ['服務項目', '相關服務'],
  '對象': ['對象', '服務對象'],
  '服務人次(生理男)': ['服務人次(生理男)', '男', '人次(生理男)'],
  '服務人次(生理女)': ['服務人次(生理女)', '女', '人次(生理女)'],
  '服務人次(其他)': ['服務人次(其他)', '其他', '人次(其他)'],
  '備註': ['備註', '相關服務備註'],
  '學生年級': ['學生年級', '年級'],
  '學生性別': ['學生性別', '性別'],
  '學生身分': ['學生身分', '學生身份', '身分'],
  '個案來源': ['個案來源'],
  '轉介概況': ['轉介概況'],
  '個案類別(主)': ['個案類別(主)', '個案類別( 主)'],
  '個案類別(副)': ['個案類別(副)']
};

function isSmartVersion_(versionStr) {
  const v = String(versionStr || '').trim();
  if (!v) return false;
  if (v === MOVE_SMART_VERSION_LABEL || v.indexOf('智慧') !== -1) return true;
  const m = v.match(/^(\d+)/);
  return !!(m && Number(m[1]) >= 5);
}

// 🌟 從 🚚搬資料!Q7:R 讀取使用者可自行維護的欄位同義詞表（若無則使用預設清單）
function loadMoveSynonyms_(moveSheet) {
  const map = {};
  for (let key in DEFAULT_MOVE_LIST_SYNONYMS) {
    map[key] = DEFAULT_MOVE_LIST_SYNONYMS[key].slice();
  }
  try {
    if (moveSheet && moveSheet.getMaxColumns() >= 18) {
      const lr = Math.min(moveSheet.getLastRow(), 60);
      if (lr >= 7) {
        const rows = moveSheet.getRange(7, 17, lr - 6, 2).getDisplayValues();
        rows.forEach(r => {
          const canon = String(r[0] || '').trim();
          const synsRaw = String(r[1] || '').trim();
          if (!canon || !synsRaw) return;
          const syns = synsRaw.replace(/，/g, ',').split(',').map(s => s.trim()).filter(Boolean);
          if (!map[canon]) map[canon] = [canon];
          syns.forEach(s => { if (map[canon].indexOf(s) === -1) map[canon].push(s); });
        });
      }
    }
  } catch (_) {}
  return map;
}

// 🌟 在 🚚搬資料!Q6:R 建立可編輯的同義詞表（若尚未建立，方便老師日後直接在試算表維護）
function ensureMoveSynonymTableOnSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(MOVE_SHEET_NAME);
  if (!sheet) return { error: `找不到「${MOVE_SHEET_NAME}」工作表` };
  if (sheet.getMaxColumns() < 18) {
    sheet.insertColumnsAfter(sheet.getMaxColumns(), 18 - sheet.getMaxColumns());
  }
  const hVal = String(sheet.getRange('Q6').getDisplayValue() || '').trim();
  if (!hVal) {
    const rows = [['標準欄位名稱（6.0 智慧搬移同義詞表）', '可對應的舊版標題（逗號分隔）']];
    for (let k in DEFAULT_MOVE_LIST_SYNONYMS) {
      rows.push([k, DEFAULT_MOVE_LIST_SYNONYMS[k].join(', ')]);
    }
    sheet.getRange(6, 17, rows.length, 2).setValues(rows);
    sheet.getRange(6, 17, 1, 2).setFontWeight('bold').setBackground('#ffe699');
  }
  return { ok: true };
}

function isMoveSheetVisible_(ss) {
  const sheet = (ss || SpreadsheetApp.getActiveSpreadsheet()).getSheetByName(MOVE_SHEET_NAME);
  return !!(sheet && !sheet.isSheetHidden());
}

function getMovePageData() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(MOVE_SHEET_NAME);
    if (!sheet) return { error: `找不到「${MOVE_SHEET_NAME}」工作表` };

    const version = String(sheet.getRange('B6').getDisplayValue() || '').trim();
    const url = String(sheet.getRange('B7').getDisplayValue() || '').trim();
    const versions = readSupportedMoveVersions_(sheet);

    // 檢查目前新試算表的 📋列表 是否已有資料（做為防重複搬移提醒）
    const listSheet = ss.getSheetByName(SHEET_NAME);
    let currentListRows = 0;
    if (listSheet && listSheet.getLastRow() >= 3) {
      const vals = listSheet.getRange(3, 1, listSheet.getLastRow() - 2, 3).getValues();
      for (let i = 0; i < vals.length; i++) {
        if (vals[i][0] !== '' || vals[i][1] !== '' || vals[i][2] !== '') currentListRows++;
      }
    }

    return {
      ok: true,
      visible: !sheet.isSheetHidden(),
      config: {
        version: (version === '點擊選擇版本號碼') ? '' : version,
        url: url
      },
      versions: versions,
      currentListRows: currentListRows
    };
  } catch (e) {
    return { error: '讀取搬資料設定失敗：' + e.message };
  }
}

function readSupportedMoveVersions_(moveSheet) {
  const lastRow = Math.max(moveSheet.getLastRow(), 7);
  const vals = moveSheet.getRange(7, 3, lastRow - 6, 4).getDisplayValues();
  const list = [];
  const seen = {};
  for (let i = 0; i < vals.length; i++) {
    const ver = String(vals[i][0] || '').trim();
    if (!ver || seen[ver]) continue;
    // 確保這列至少有對應的列表 Type（D 欄非空）
    const listType = String(vals[i][1] || '').trim();
    if (!listType) continue;
    seen[ver] = true;
    list.push({
      version: ver,
      hasList: !!listType,
      hasNameConv: !!String(vals[i][2] || '').trim(),
      hasTimeTable: !!String(vals[i][3] || '').trim()
    });
  }
  // 6.0 智慧免維護模式置頂加入選單，同時保留 1.1~5.0 所有既有版本
  const smartEntry = {
    version: MOVE_SMART_VERSION_LABEL,
    hasList: true,
    hasNameConv: true,
    hasTimeTable: true,
    isSmart: true
  };
  return [smartEntry].concat(list);
}

function saveMoveConfig(config) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(MOVE_SHEET_NAME);
    if (!sheet) return { error: `找不到「${MOVE_SHEET_NAME}」工作表` };

    const ver = String(config && config.version ? config.version : '').trim();
    const url = String(config && config.url ? config.url : '').trim();
    sheet.getRange('B6').setValue(ver || '點擊選擇版本號碼');
    sheet.getRange('B7').setValue(url);
    return { ok: true };
  } catch (e) {
    return { error: '寫入搬資料設定失敗：' + e.message };
  } finally {
    lock.releaseLock();
  }
}

// 🌟 新手一鍵略過：隱藏「🚚搬資料」工作表並切回「📋列表」
function hideMoveSheetForFirstTime() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const moveSheet = ss.getSheetByName(MOVE_SHEET_NAME);
    const listSheet = ss.getSheetByName(SHEET_NAME);

    if (listSheet) {
      ss.setActiveSheet(listSheet);
    }
    if (moveSheet && !moveSheet.isSheetHidden()) {
      moveSheet.hideSheet();
    }
    ss.toast('已隱藏「🚚搬資料」工作表，歡迎開始使用！', '🎉 開始使用', 4);
    return { ok: true, nextSheet: listSheet ? SHEET_NAME : ss.getActiveSheet().getName() };
  } catch (e) {
    return { error: '隱藏工作表失敗：' + e.message };
  }
}

// 🌟 智慧檢查舊試算表：權限預檢 ＋ 自動偵測舊版本號 ＋ 搬移筆數預覽
function inspectOldSpreadsheetForMove(url, selectedVersion) {
  try {
    const cleanUrl = String(url || '').trim();
    if (!cleanUrl) return { ok: false, reason: '請先貼上舊試算表的完整網址' };

    const sourceId = extractIdFromUrl_shared(cleanUrl);
    if (!sourceId) return { ok: false, reason: '網址格式無效，請確認貼上的是完整的 Google 試算表網址' };

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    if (sourceId === ss.getId()) {
      return { ok: false, reason: '您貼上的是「目前這份新試算表」自己的網址，請貼上「舊試算表」的網址！' };
    }

    let oSS;
    try {
      oSS = SpreadsheetApp.openById(sourceId);
    } catch (openErr) {
      return {
        ok: false,
        needPermission: true,
        url: cleanUrl,
        reason: '無法開啟舊試算表（可能使用了不同 Google 帳號，或尚未開啟舊試算表的檢視權限）'
      };
    }

    const moveSheet = ss.getSheetByName(MOVE_SHEET_NAME);
    const supportedVersions = readSupportedMoveVersions_(moveSheet);
    const oldTitle = oSS.getName();

    // 嘗試自動偵測舊試算表版本（依序掃描：列表第1列 → 填報前3列 → 試算表檔名 → 舊表單標題）
    let detectedVersion = '';
    const candidateTexts = [];
    const oldListSheet = oSS.getSheetByName('📋列表') || oSS.getSheetByName('列表');
    if (oldListSheet) {
      try {
        candidateTexts.push(String(oldListSheet.getRange('C1').getDisplayValue() || ''));
        candidateTexts.push(String(oldListSheet.getRange('A1:E1').getDisplayValues()[0].join(' ')));
      } catch (_) {}
    }
    const oldFillSheet = oSS.getSheetByName('⌛填報') || oSS.getSheetByName('填報');
    if (oldFillSheet) {
      try {
        const fillHead = oldFillSheet.getRange('A1:H3').getDisplayValues().map(r => r.join(' ')).join(' ');
        candidateTexts.push(fillHead);
      } catch (_) {}
    }
    candidateTexts.push(oldTitle);
    const oldFormUrl = oSS.getFormUrl();
    if (oldFormUrl) {
      try {
        const oldForm = FormApp.openByUrl(oldFormUrl);
        candidateTexts.push(String(oldForm.getTitle() || ''));
      } catch (_) {}
    }

    // 依版本號字串長度由長到短比對（例如先比 4.0.1 再比 4.0，避免誤判）
    const sortedVers = supportedVersions.map(v => v.version).sort((a, b) => b.length - a.length);
    for (let t = 0; t < candidateTexts.length && !detectedVersion; t++) {
      const txt = candidateTexts[t];
      for (let i = 0; i < sortedVers.length; i++) {
        const v = sortedVers[i];
        const escaped = v.replace(/\./g, '\\.');
        if (new RegExp(`(^|[^0-9.])${escaped}([^0-9.]|$)`).test(txt)) {
          detectedVersion = v;
          break;
        }
      }
    }

    // 計算預覽筆數（依照選用版本或偵測版本）
    const effectiveVer = String(selectedVersion || '').trim() || detectedVersion || MOVE_SMART_VERSION_LABEL;
    let previewListCount = -1;
    let verInfo = supportedVersions.find(v => v.version === effectiveVer) || supportedVersions[0] || null;
    if (effectiveVer) {
      try {
        if (isSmartVersion_(effectiveVer)) {
          const srcList = oSS.getSheetByName('📋列表') || oSS.getSheetByName('列表');
          if (srcList) {
            const hdr = findHeaderRowByKeywords_(srcList, ['日期', '學生代號'], 6);
            if (hdr.row !== -1 && srcList.getLastRow() > hdr.row) {
              const rows = srcList.getRange(hdr.row + 1, 1, srcList.getLastRow() - hdr.row, 4).getValues();
              previewListCount = rows.filter(r => r.some(c => c !== '' && c !== null)).length;
            } else {
              previewListCount = 0;
            }
          }
        } else {
          const lookupCD = moveSheet.getRange('C4:D' + Math.max(4, moveSheet.getLastRow())).getValues();
          const rulesGI = moveSheet.getRange('G1:I' + Math.max(1, moveSheet.getLastRow())).getValues();
          const listType = getTypeFromVersion_AM(effectiveVer, lookupCD);
          if (listType) {
            const listRules = parseRules_List_AM(listType, rulesGI);
            if (listRules) {
              const srcSheet = oSS.getSheetByName(listRules.sourceSheet);
              if (srcSheet) {
                const lr = srcSheet.getLastRow();
                if (lr >= listRules.sourceStartRow) {
                  const rows = srcSheet.getRange(listRules.sourceStartRow, 1, lr - listRules.sourceStartRow + 1, 4).getValues();
                  previewListCount = rows.filter(r => r.some(c => c !== '' && c !== null)).length;
                } else {
                  previewListCount = 0;
                }
              }
            }
          }
        }
      } catch (_) {}
    }

    const hasOldForm = !!oSS.getFormUrl();
    const hasNewForm = !!ss.getFormUrl();

    return {
      ok: true,
      url: cleanUrl,
      title: oldTitle,
      detectedVersion: detectedVersion,
      effectiveVersion: effectiveVer,
      previewListCount: previewListCount,
      supports: verInfo ? {
        list: verInfo.hasList,
        nameConv: verInfo.hasNameConv,
        timeTable: verInfo.hasTimeTable,
        formSync: hasOldForm && hasNewForm
      } : null
    };
  } catch (e) {
    return { ok: false, reason: '檢查舊試算表時發生錯誤：' + e.message };
  }
}

// 🌟 新版一鍵搬移入口（保留原有 AutoMove_* 規則引擎，改為無干擾側邊欄回傳 + M3 彈跳結果視窗）
function runMoveDataFromSidebar(payload) {
  const nSS = SpreadsheetApp.getActiveSpreadsheet();
  const ui = SpreadsheetApp.getUi();
  const version = String(payload && payload.version ? payload.version : '').trim();
  const sourceUrl = String(payload && payload.url ? payload.url : '').trim();

  if (!version) return { ok: false, error: '請先選擇「舊試算表版本」。' };
  if (!sourceUrl) return { ok: false, error: '請先貼上「舊試算表網址」。' };

  const sourceId = extractIdFromUrl_shared(sourceUrl);
  if (!sourceId) return { ok: false, error: '舊試算表網址格式無效，請確認後重試。' };
  if (sourceId === nSS.getId()) return { ok: false, error: '來源網址與目前試算表相同，請改貼舊試算表網址。' };

  const configSheet = nSS.getSheetByName(MOVE_SHEET_NAME);
  if (!configSheet) return { ok: false, error: `找不到「${MOVE_SHEET_NAME}」工作表。` };

  // 先同步寫回 B6、B7
  configSheet.getRange('B6').setValue(version);
  configSheet.getRange('B7').setValue(sourceUrl);

  let oSS;
  let sourceTitle = '';
  try {
    oSS = SpreadsheetApp.openById(sourceId);
    sourceTitle = oSS.getName();
  } catch (e) {
    return {
      ok: false,
      needPermission: true,
      url: sourceUrl,
      error: '無法開啟舊試算表：您可能使用了不同帳號，或尚未開啟舊試算表的檢視權限。'
    };
  }

  try {
    const useSmart = isSmartVersion_(version);
    let listRowsWritten = 0;
    let nameRowsCopied = 0;
    let timeTableProcessed = 0;

    if (useSmart) {
      // 🌟 6.0 智慧標題＋錨點搬移新軌（不怕欄位調換、插入新欄或列數位移）
      nSS.toast('【6.0 智慧對齊】正在搬移「📋列表」...', '🚚 搬資料進度 (1/5)', -1);
      listRowsWritten = smartMoveListByHeader_(configSheet, oSS, nSS);

      nSS.toast('【6.0 智慧對齊】正在搬移「名稱轉換」...', '🚚 搬資料進度 (2/5)', -1);
      nameRowsCopied = smartMoveDataNameByAnchor_(oSS, nSS);

      nSS.toast('【6.0 智慧對齊】正在搬移「課堂時間」...', '🚚 搬資料進度 (3/5)', -1);
      timeTableProcessed = smartMoveTimeTableByAnchor_(oSS, nSS);
    } else {
      // 🛡️ 保留 1.1 ~ 4.2 舊版 Type 規則軌，完全不破壞舊版相容性
      nSS.toast('正在搬移「📋列表」資料...', '🚚 搬資料進度 (1/5)', -1);
      listRowsWritten = AutoMove_List(configSheet, version, oSS, nSS, sourceTitle, ui);
      if (listRowsWritten === -1) {
        return { ok: false, error: '搬移「📋列表」時失敗，請確認選擇的舊試算表版本是否正確。' };
      }

      nSS.toast('正在搬移「名稱轉換」資料...', '🚚 搬資料進度 (2/5)', -1);
      nameRowsCopied = AutoMove_DataName(configSheet, version, oSS, nSS, sourceTitle, ui);
      if (nameRowsCopied === -1) {
        return { ok: false, error: '搬移「名稱轉換」時失敗，請檢查版本規則設定。' };
      }

      nSS.toast('正在搬移「課堂時間」資料...', '🚚 搬資料進度 (3/5)', -1);
      timeTableProcessed = AutoMove_DataTimeTable(configSheet, version, oSS, nSS, sourceTitle, ui);
      if (timeTableProcessed === -1) {
        return { ok: false, error: '搬移「課堂時間」時失敗，請檢查版本規則設定。' };
      }
    }

    nSS.toast('正在同步 Google 表單學生代號選項...', '🚚 搬資料進度 (4/6)', -1);
    const formUpdateResult = AutoMove_Form(nSS, oSS, ui);

    // 🌟 步驟 5：若舊版含有「⚙️系統設定」隱藏工作表，自動無縫搬移所有側邊欄偏好（通知單版面、插圖、日曆規則等）
    nSS.toast('正在搬移系統偏好設定（通知單版面、日曆規則等）...', '🚚 搬資料進度 (5/6)', -1);
    const sysConfigMoved = (typeof smartMoveSysConfig_ === 'function') ? smartMoveSysConfig_(oSS, nSS) : 0;

    // 🌟 步驟 6：自動將「舊試算表」與「舊表單」改名標記，避免之後搞錯填到舊工具！
    nSS.toast('正在標記舊試算表與舊表單為舊版本...', '🚚 搬資料進度 (6/6)', -1);
    const renameResult = markOldToolsAsDeprecated_(oSS, sourceTitle);

    // 搬移完成：切到「📋列表」並自動隱藏「🚚搬資料」工作表
    const listSheet = nSS.getSheetByName(SHEET_NAME);
    if (listSheet) nSS.setActiveSheet(listSheet);
    if (!configSheet.isSheetHidden()) configSheet.hideSheet();
    bumpSheetRevision_('rev_list');
    nSS.toast('舊資料搬移完成！已自動標記舊工具並隱藏搬資料分頁。', '🎉 搬移完成', 5);

    const result = {
      ok: true,
      sourceTitle: sourceTitle,
      listRowsWritten: listRowsWritten,
      nameRowsCopied: nameRowsCopied,
      timeTableProcessed: timeTableProcessed,
      sysConfigMoved: sysConfigMoved,
      formUpdateResult: formUpdateResult,
      renameResult: renameResult,
      nextSheet: listSheet ? SHEET_NAME : nSS.getActiveSheet().getName()
    };

    if (!(payload && payload.skipResultModal)) {
      try {
        showMoveResultModal_(result);
      } catch (modalErr) {
        Logger.log('顯示搬移完成彈窗失敗：' + modalErr.message);
      }
    }

    return result;
  } catch (e) {
    return { ok: false, error: '搬移過程發生錯誤：' + e.message };
  }
}

// 🌟 自動將舊試算表與其連結的舊 Google 表單改名，明確提示「這是舊的工具了，請用新的表單填寫」
function markOldToolsAsDeprecated_(oldSS, originalTitle) {
  const OLD_TAG = '【⚠️這是舊的工具了，請用新的表單填寫】';
  const res = { sheetRenamed: false, formRenamed: false, sheetError: '', formError: '' };

  try {
    const curName = String(originalTitle || oldSS.getName() || '');
    if (!curName.startsWith(OLD_TAG)) {
      oldSS.rename(`${OLD_TAG} ${curName}`);
    }
    res.sheetRenamed = true;
  } catch (e) {
    res.sheetError = e.message;
    Logger.log('舊試算表改名略過（可能無編輯權限）：' + e.message);
  }

  try {
    const oldFormUrl = oldSS.getFormUrl();
    if (oldFormUrl) {
      const oldForm = FormApp.openByUrl(oldFormUrl);
      const curFormTitle = String(oldForm.getTitle() || '');
      if (!curFormTitle.startsWith(OLD_TAG)) {
        oldForm.setTitle(`${OLD_TAG} ${curFormTitle}`);
      }
      try {
        const formFile = DriveApp.getFileById(oldForm.getId());
        const curFileName = String(formFile.getName() || '');
        if (!curFileName.startsWith(OLD_TAG)) {
          formFile.setName(`${OLD_TAG} ${curFileName}`);
        }
      } catch (_) {}
      res.formRenamed = true;
    }
  } catch (e) {
    res.formError = e.message;
    Logger.log('舊表單改名略過（可能無編輯權限）：' + e.message);
  }

  return res;
}

function showMoveResultModal_(result) {
  const tpl = __createRemoteTemplate_('MoveResultModal');
  tpl.resultJson = JSON.stringify(result);
  const html = tpl.evaluate().setWidth(460).setHeight(470);
  SpreadsheetApp.getUi().showModalDialog(html, ' ');
}

// =========================================================================
// 🌟 6.0 智慧標題／錨點搬移新軌（適用於 5.0 / 6.0 及所有未來新版）
// =========================================================================

function findHeaderRowByKeywords_(sheet, keywords, maxScanRows) {
  const scanRows = Math.min(sheet.getLastRow(), maxScanRows || 8);
  const scanCols = Math.max(sheet.getLastColumn(), 1);
  if (scanRows < 1) return { row: -1, headers: [] };
  const grid = sheet.getRange(1, 1, scanRows, scanCols).getDisplayValues();
  for (let r = 0; r < grid.length; r++) {
    const trimmed = grid[r].map(c => String(c || '').trim());
    const hits = keywords.filter(kw => trimmed.indexOf(kw) !== -1).length;
    if (hits >= Math.min(2, keywords.length)) {
      return { row: r + 1, headers: trimmed };
    }
  }
  return { row: -1, headers: [] };
}

function resolveCanonicalKey_(headerText, synMap) {
  const h = String(headerText || '').trim();
  if (!h) return '';
  for (let canon in synMap) {
    if (canon === h || synMap[canon].indexOf(h) !== -1) return canon;
  }
  return h;
}

function smartMoveListByHeader_(moveSheet, oSS, nSS) {
  const srcSheet = oSS.getSheetByName('📋列表') || oSS.getSheetByName('列表');
  const dstSheet = nSS.getSheetByName('📋列表');
  if (!srcSheet || !dstSheet) throw new Error('找不到來源或目標「📋列表」工作表');

  const synMap = loadMoveSynonyms_(moveSheet);
  const srcHdr = findHeaderRowByKeywords_(srcSheet, ['日期', '學生代號'], 6);
  const dstHdr = findHeaderRowByKeywords_(dstSheet, ['日期', '學生代號'], 6);
  if (srcHdr.row === -1 || dstHdr.row === -1) {
    throw new Error('無法自動偵測「📋列表」標題列（找不到 日期 / 學生代號）');
  }

  // 建立來源「標準鍵 → 欄索引」對照
  const srcKeyToCol = {};
  srcHdr.headers.forEach((h, idx) => {
    const key = resolveCanonicalKey_(h, synMap);
    if (key && !srcKeyToCol.hasOwnProperty(key)) srcKeyToCol[key] = idx;
  });

  const srcStartRow = srcHdr.row + 1;
  const srcLastRow = srcSheet.getLastRow();
  if (srcLastRow < srcStartRow) return 0;

  const srcVals = srcSheet.getRange(srcStartRow, 1, srcLastRow - srcStartRow + 1, srcHdr.headers.length).getValues();
  const numDstCols = dstHdr.headers.length;
  const dstKeyByCol = dstHdr.headers.map(h => resolveCanonicalKey_(h, synMap));

  const outRows = [];
  for (let i = 0; i < srcVals.length; i++) {
    const sr = srcVals[i];
    if (sr.every(c => c === '' || c === null)) continue;
    const nr = new Array(numDstCols).fill('');
    for (let c = 0; c < numDstCols; c++) {
      const k = dstKeyByCol[c];
      if (k && srcKeyToCol.hasOwnProperty(k)) {
        nr[c] = sr[srcKeyToCol[k]];
      }
    }
    outRows.push(nr);
  }
  if (outRows.length === 0) return 0;

  const insertAt = dstHdr.row + 1;
  dstSheet.insertRowsBefore(insertAt, outRows.length);
  SpreadsheetApp.flush();
  const destRange = dstSheet.getRange(insertAt, 1, outRows.length, numDstCols);
  destRange.setValues(outRows);
  destRange.setFontFamily('Noto Sans TC').setHorizontalAlignment('center');

  const dateColIdx = dstKeyByCol.indexOf('日期');
  if (dateColIdx !== -1) {
    dstSheet.getRange(insertAt, dateColIdx + 1, outRows.length, 1).setNumberFormat('yyyy/MM/dd');
  }
  return outRows.length;
}

function smartMoveDataNameByAnchor_(oSS, nSS) {
  const srcSheet = oSS.getSheetByName('✅資料');
  const dstSheet = nSS.getSheetByName('✅資料');
  if (!srcSheet || !dstSheet) return 0;

  const srcHdr = findHeaderRowByKeywords_(srcSheet, ['學生代號', '名稱'], 40);
  const dstHdr = findHeaderRowByKeywords_(dstSheet, ['學生代號', '名稱'], 40);
  if (srcHdr.row === -1 || dstHdr.row === -1) return 0;

  const srcLastRow = srcSheet.getLastRow();
  const srcStart = srcHdr.row + 1;
  const dstStart = dstHdr.row + 1;
  if (srcLastRow < srcStart) return 0;

  const numRows = srcLastRow - srcStart + 1;
  // 僅搬移「名稱」與「導師」（保留目標表 自動編號 / 學生代號 的公式！）
  const targetHeaders = ['名稱', '導師'];
  let copiedCols = 0;
  targetHeaders.forEach(hName => {
    const sCol = srcHdr.headers.indexOf(hName);
    const dCol = dstHdr.headers.indexOf(hName);
    if (sCol === -1 || dCol === -1) return;
    const vals = srcSheet.getRange(srcStart, sCol + 1, numRows, 1).getValues();
    if (vals.some(r => r[0] !== '' && r[0] !== null)) {
      dstSheet.getRange(dstStart, dCol + 1, numRows, 1).setValues(vals);
      copiedCols++;
    }
  });
  return copiedCols > 0 ? numRows : 0;
}

function smartMoveTimeTableByAnchor_(oSS, nSS) {
  const srcSheet = oSS.getSheetByName('✅資料');
  const dstSheet = nSS.getSheetByName('✅資料');
  if (!srcSheet || !dstSheet) return 0;

  const srcHdr = findHeaderRowByKeywords_(srcSheet, ['開始時間', '結束時間'], 20);
  const dstHdr = findHeaderRowByKeywords_(dstSheet, ['開始時間', '結束時間'], 20);
  if (srcHdr.row === -1 || dstHdr.row === -1) return 0;

  const sStartCol = srcHdr.headers.indexOf('開始時間');
  const sEndCol = srcHdr.headers.indexOf('結束時間');
  const dStartCol = dstHdr.headers.indexOf('開始時間');
  const dEndCol = dstHdr.headers.indexOf('結束時間');
  if (sStartCol === -1 || sEndCol === -1 || dStartCol === -1 || dEndCol === -1) return 0;

  // 依節次名稱（A欄：早自修、第一節...）精準對齊，不依賴固定列號
  const srcBlock = srcSheet.getRange(srcHdr.row + 1, 1, 15, Math.max(sStartCol, sEndCol) + 1).getValues();
  const srcByPeriod = {};
  srcBlock.forEach(r => {
    const pName = String(r[0] || '').trim();
    if (pName && (r[sStartCol] !== '' || r[sEndCol] !== '')) {
      srcByPeriod[pName] = [r[sStartCol], r[sEndCol]];
    }
  });

  const dstPeriodNames = dstSheet.getRange(dstHdr.row + 1, 1, 15, 1).getDisplayValues();
  let updated = 0;
  for (let i = 0; i < dstPeriodNames.length; i++) {
    const pName = String(dstPeriodNames[i][0] || '').trim();
    if (pName && srcByPeriod[pName]) {
      dstSheet.getRange(dstHdr.row + 1 + i, dStartCol + 1).setValue(srcByPeriod[pName][0]);
      dstSheet.getRange(dstHdr.row + 1 + i, dEndCol + 1).setValue(srcByPeriod[pName][1]);
      updated++;
    }
  }
  return updated > 0 ? 1 : 0;
}


// ===== FILE: StatsIndiv.js =====
// =========================================================================
// 🌟 🧮統計 & 📋個別 側邊欄後端引擎 (StatsIndiv.js)
// - 雙向同步 🧮統計 (E4:E8) 與 📋個別 (F4, F5, H5, F6, H6) 操作選項
// - 提供統計摘要快覽、純文字報告複製、個別學生檢索與 A4 排版列印視窗
// =========================================================================

const STATS_SHEET_NAME = '🧮統計';
const INDIV_SHEET_NAME = '📋個別';
const STATS_DISPLAY_TYPES = ['個別輔導', '團體輔導', '班級輔導', '總覽'];
const GENDER_COUNT_MODES = ['總人次', '人次男', '人次女', '人次其他'];
const SHARED_DISPLAY_MODES = ['👶🏻學生代號', '🔄️名稱轉換', '🔢自動編號', '👥二專以上'];

// =========================================================================
// 1. 🧮統計工作表 API
// =========================================================================

function getStatsPageData() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(STATS_SHEET_NAME);
    if (!sheet) return { error: `找不到「${STATS_SHEET_NAME}」工作表` };

    return {
      ok: true,
      config: readStatsConfig_(sheet),
      summary: readStatsSummary_(sheet),
      options: {
        displayTypes: STATS_DISPLAY_TYPES,
        genderModes: GENDER_COUNT_MODES,
        displayModes: SHARED_DISPLAY_MODES
      }
    };
  } catch (e) {
    return { error: '讀取統計資料失敗：' + e.message };
  }
}

function saveStatsConfigAndRead(config) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(STATS_SHEET_NAME);
    if (!sheet) return { error: `找不到「${STATS_SHEET_NAME}」工作表` };

    const startObj = parseYmdToDate_(config.startDate);
    const endObj = parseYmdToDate_(config.endDate);

    sheet.getRange('E4:E8').setValues([
      [startObj || ''],
      [endObj || ''],
      [String(config.displayType || '個別輔導').trim()],
      [String(config.genderMode || '總人次').trim()],
      [String(config.displayMode || '👶🏻學生代號').trim()]
    ]);
    SpreadsheetApp.flush();

    return {
      ok: true,
      config: readStatsConfig_(sheet),
      summary: readStatsSummary_(sheet)
    };
  } catch (e) {
    return { error: '更新統計設定失敗：' + e.message };
  } finally {
    lock.releaseLock();
  }
}

function readStatsConfig_(sheet) {
  const tz = sheet.getParent().getSpreadsheetTimeZone() || 'Asia/Taipei';
  const vals = sheet.getRange('E4:E8').getValues();
  return {
    startDate: formatDateYmd_(vals[0][0], tz),
    endDate: formatDateYmd_(vals[1][0], tz),
    displayType: vals[2][0] ? String(vals[2][0]).trim() : '個別輔導',
    genderMode: vals[3][0] ? String(vals[3][0]).trim() : '總人次',
    displayMode: vals[4][0] ? String(vals[4][0]).trim() : '👶🏻學生代號'
  };
}

function readStatsSummary_(sheet) {
  // 讀取 C16:G60（涵蓋：個別輔導、1~17相關服務、性別統計、1~19類型統計）
  const grid = sheet.getRange('C16:G60').getDisplayValues();
  const num = v => {
    const n = Number(String(v || '').replace(/,/g, '').trim());
    return isNaN(n) ? 0 : n;
  };

  // Row 16 -> index 0: 個別輔導總人次在 G16 (col idx 4)
  const indivTotalVisits = num(grid[0][4]);

  // Rows 17..33 -> index 1..17: 相關服務項目 (C=名稱, F=總次數 idx 3, G=總人次 idx 4)
  const services = [];
  let totalServiceTimes = 0;
  let totalServiceVisits = 0;
  for (let i = 1; i <= 17 && i < grid.length; i++) {
    const name = String(grid[i][0] || '').trim();
    const times = num(grid[i][3]);
    const visits = num(grid[i][4]);
    if (name && (times > 0 || visits > 0)) {
      services.push({ name: name, times: times, visits: visits });
      totalServiceTimes += times;
      totalServiceVisits += visits;
    }
  }
  services.sort((a, b) => (b.visits - a.visits) || (b.times - a.times));

  // Rows 36..37 -> index 20..21: 生理男 / 生理女 (F欄 idx 3)
  const maleCases = grid[20] ? num(grid[20][3]) : 0;
  const femaleCases = grid[21] ? num(grid[21][3]) : 0;
  const totalCases = maleCases + femaleCases;

  // Rows 42..60 -> index 26..44: 個案類型(主/副) (C=名稱, D=主人數 idx 1, E=主人次 idx 2, F=副人數 idx 3, G=副人次 idx 4)
  const mainCats = [];
  for (let i = 26; i <= 44 && i < grid.length; i++) {
    const name = String(grid[i][0] || '').trim();
    const people = num(grid[i][1]);
    const visits = num(grid[i][2]);
    if (name && (people > 0 || visits > 0)) {
      mainCats.push({ name: name, people: people, visits: visits });
    }
  }
  mainCats.sort((a, b) => (b.people - a.people) || (b.visits - a.visits));

  return {
    indivTotalVisits: indivTotalVisits,
    totalCases: totalCases,
    maleCases: maleCases,
    femaleCases: femaleCases,
    totalServiceTimes: totalServiceTimes,
    totalServiceVisits: totalServiceVisits,
    topServices: services,
    topMainCats: mainCats
  };
}

// =========================================================================
// 2. 📋個別工作表 API
// =========================================================================

function getIndivPageData() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(INDIV_SHEET_NAME);
    if (!sheet) return { error: `找不到「${INDIV_SHEET_NAME}」工作表` };

    return buildIndivResponse_(ss, sheet);
  } catch (e) {
    return { error: '讀取個別資料失敗：' + e.message };
  }
}

function saveIndivConfigAndRead(config) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(INDIV_SHEET_NAME);
    if (!sheet) return { error: `找不到「${INDIV_SHEET_NAME}」工作表` };

    const startObj = parseYmdToDate_(config.startDate);
    const endObj = parseYmdToDate_(config.endDate);

    sheet.getRange('F4').setValue(String(config.displayMode || '👶🏻學生代號').trim());
    sheet.getRange('F5').setValue(startObj || '');
    sheet.getRange('H5').setValue(endObj || '');
    sheet.getRange('F6').setValue(String(config.studentDisplay || '').trim());
    sheet.getRange('H6').setValue(String(config.genderMode || '總人次').trim());
    SpreadsheetApp.flush();

    return buildIndivResponse_(ss, sheet);
  } catch (e) {
    return { error: '更新個別設定失敗：' + e.message };
  } finally {
    lock.releaseLock();
  }
}

function buildIndivResponse_(ss, sheet) {
  const tz = ss.getSpreadsheetTimeZone() || 'Asia/Taipei';
  const f4 = sheet.getRange('F4').getDisplayValue().trim();
  const f5 = sheet.getRange('F5').getValue();
  const h5 = sheet.getRange('H5').getValue();
  const e6Raw = sheet.getRange('E6').getDisplayValue().trim();
  const f6Disp = sheet.getRange('F6').getDisplayValue().trim();
  const h6Mode = sheet.getRange('H6').getDisplayValue().trim();

  // 讀取 A4:B 可選學生清單（由工作表依日期與顯示名稱自動過濾）
  const lastRow = Math.min(sheet.getLastRow(), 1026);
  const studentOptions = [];
  let hiddenMissingInfoCount = 0;
  if (lastRow >= 4) {
    const abVals = sheet.getRange(4, 1, lastRow - 3, 2).getDisplayValues();
    const seen = {};
    for (let i = 0; i < abVals.length; i++) {
      const disp = String(abVals[i][0] || '').trim();
      const raw = String(abVals[i][1] || '').trim();
      if (!raw && !disp) continue;
      if (raw && !disp) {
        hiddenMissingInfoCount++;
        continue;
      }
      if (disp && !seen[disp]) {
        seen[disp] = true;
        studentOptions.push({ display: disp, raw: raw });
      }
    }
  }

  const config = {
    displayMode: f4 || '👶🏻學生代號',
    startDate: formatDateYmd_(f5, tz),
    endDate: formatDateYmd_(h5, tz),
    studentDisplay: f6Disp,
    studentRaw: (e6Raw && e6Raw !== '#N/A') ? e6Raw : '',
    genderMode: h6Mode || '總人次'
  };

  // 檢查是否所有必填操作選項皆已選取
  const missingOptions = [];
  if (!config.displayMode) missingOptions.push('顯示名稱');
  if (!config.startDate || !config.endDate) missingOptions.push('開始/結束日期');
  if (!config.studentDisplay) missingOptions.push('學生代號');
  if (!config.genderMode) missingOptions.push('人次性別');

  // 讀取學生基本資料與統計（E12:E19、E22、J13:Q21）
  const profileVals = sheet.getRange('E12:E19').getDisplayValues().map(r => String(r[0] || '').trim());
  const indivCountVal = Number(sheet.getRange('E22').getDisplayValue().trim()) || 0;
  const svcGrid = sheet.getRange('J13:Q21').getDisplayValues();
  const serviceSummary = [];
  let totalServiceTimes = 0;
  for (let i = 0; i < svcGrid.length; i++) {
    // 左半部：J(0)=名稱, M(3)=次數, N(4)=人次
    const leftName = String(svcGrid[i][0] || '').trim();
    const leftTimes = Number(svcGrid[i][3]) || 0;
    const leftVisits = Number(svcGrid[i][4]) || 0;
    if (leftName && (leftTimes > 0 || leftVisits > 0)) {
      serviceSummary.push({ name: leftName, times: leftTimes, visits: leftVisits });
      totalServiceTimes += leftTimes;
    }
    // 右半部：O(5)=名稱, P(6)=次數, Q(7)=人次
    const rightName = String(svcGrid[i][5] || '').trim();
    const rightTimes = Number(svcGrid[i][6]) || 0;
    const rightVisits = Number(svcGrid[i][7]) || 0;
    if (rightName && (rightTimes > 0 || rightVisits > 0)) {
      serviceSummary.push({ name: rightName, times: rightTimes, visits: rightVisits });
      totalServiceTimes += rightTimes;
    }
  }

  const profile = {
    grade: profileVals[0],
    gender: profileVals[1],
    identity: profileVals[2],
    source: profileVals[3],
    referral: profileVals[4],
    mainCat: profileVals[5],
    subCat: profileVals[6],
    autoId: profileVals[7],
    indivCount: indivCountVal,
    totalServiceTimes: totalServiceTimes,
    serviceSummary: serviceSummary
  };

  // 從 📋列表 取出該生在區間內最近一次晤談日期（做為側邊欄快覽資訊）
  let lastCounselingDate = '';
  if (config.studentRaw && config.startDate && config.endDate) {
    const logs = fetchStudentLogsFromList_(ss, config.studentRaw, config.startDate, config.endDate);
    if (logs.counselingLogs.length > 0) {
      lastCounselingDate = logs.counselingLogs[logs.counselingLogs.length - 1].date;
    }
  }
  profile.lastCounselingDate = lastCounselingDate;

  return {
    ok: true,
    config: config,
    studentOptions: studentOptions,
    hiddenMissingInfoCount: hiddenMissingInfoCount,
    missingOptions: missingOptions,
    profile: profile,
    options: {
      displayModes: SHARED_DISPLAY_MODES,
      genderModes: GENDER_COUNT_MODES
    }
  };
}

function fetchStudentLogsFromList_(ss, rawStudentId, startYmd, endYmd) {
  const listSheet = ss.getSheetByName(FILL_LIST_SHEET_NAME);
  if (!listSheet) return { counselingLogs: [], serviceLogs: [] };

  const lastRow = listSheet.getLastRow();
  const lastCol = listSheet.getLastColumn();
  if (lastRow < 3) return { counselingLogs: [], serviceLogs: [] };

  const startObj = parseYmdToDate_(startYmd);
  const endObj = parseYmdToDate_(endYmd);
  if (!startObj || !endObj) return { counselingLogs: [], serviceLogs: [] };
  const startMs = startObj.getTime();
  const endMs = endObj.getTime();

  const headerMap = getHeaderIndexMap_(listSheet);
  const idxDate = findListCol_(headerMap, ['日期'], 1);
  const idxStudent = findListCol_(headerMap, ['學生代號', '學生姓名', '姓名'], 2);
  const idxOption = findListCol_(headerMap, ['選項', '類別', '選項 (類別)', '選項(類別)'], 3);
  const idxIndivNote = findListCol_(headerMap, ['個別輔導備註'], 4);
  const idxService = findListCol_(headerMap, ['服務項目', '相關服務'], 5);
  const idxTarget = findListCol_(headerMap, ['對象', '服務對象'], 6);
  const idxMale = findListCol_(headerMap, ['服務人次(生理男)', '男'], 7);
  const idxFemale = findListCol_(headerMap, ['服務人次(生理女)', '女'], 8);
  const idxOther = findListCol_(headerMap, ['服務人次(其他)', '其他'], 9);
  const idxSvcNote = findListCol_(headerMap, ['備註', '相關服務備註'], 10);

  const tz = ss.getSpreadsheetTimeZone() || 'Asia/Taipei';
  const values = listSheet.getRange(3, 1, lastRow - 2, lastCol).getValues();
  const counselingLogs = [];
  const serviceLogs = [];

  for (let i = 0; i < values.length; i++) {
    const row = values[i];
    if (cellStr_(row[idxStudent]) !== rawStudentId) continue;
    const dObj = toLocalDateOnly_(row[idxDate]);
    if (!dObj) continue;
    const ms = dObj.getTime();
    if (ms < startMs || ms > endMs) continue;

    const dateStr = Utilities.formatDate(dObj, tz, 'yyyy/MM/dd');
    const opt = cellStr_(row[idxOption]);

    if (opt === '個別輔導') {
      counselingLogs.push({
        ms: ms,
        date: dateStr,
        note: cellStr_(row[idxIndivNote])
      });
    } else if (opt === '相關服務') {
      serviceLogs.push({
        ms: ms,
        date: dateStr,
        serviceItem: cellStr_(row[idxService]),
        target: cellStr_(row[idxTarget]),
        male: toNum_(row[idxMale]),
        female: toNum_(row[idxFemale]),
        other: toNum_(row[idxOther]),
        note: cellStr_(row[idxSvcNote])
      });
    }
  }

  counselingLogs.sort((a, b) => a.ms - b.ms);
  serviceLogs.sort((a, b) => a.ms - b.ms);
  return { counselingLogs: counselingLogs, serviceLogs: serviceLogs };
}

// =========================================================================
// 3. 🖨️ 開啟「個別學生資料表」A4 排版列印預覽視窗
// =========================================================================

function openIndivPrintDialog() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(INDIV_SHEET_NAME);
    if (!sheet) return { error: `找不到「${INDIV_SHEET_NAME}」工作表` };
    const stuVal = String(sheet.getRange('D7').getDisplayValue() || '').trim();
    if (!stuVal) {
      return { error: '請先在側邊欄選取「學生代號」與完整日期區間，再開啟列印排版。' };
    }
    const tpl = __createRemoteTemplate_('IndivPrintModal');
    tpl.printDataJson = 'null';
    const html = tpl.evaluate().setWidth(840).setHeight(640);
    SpreadsheetApp.getUi().showModalDialog(html, `🖨️ 個別資料列印預覽 - ${stuVal}`);
    return { ok: true };
  } catch (e) {
    return { error: '開啟列印預覽失敗：' + e.message };
  }
}

function getIndivPrintModalData() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(INDIV_SHEET_NAME);
    if (!sheet) return { ok: false, error: `找不到「${INDIV_SHEET_NAME}」工作表` };

    const data = buildIndivResponse_(ss, sheet);
    if (!data.config.studentDisplay || !data.config.studentRaw) {
      return { ok: false, error: '請先在側邊欄選取「學生代號」與完整日期區間，再開啟列印排版。' };
    }

    const logs = fetchStudentLogsFromList_(ss, data.config.studentRaw, data.config.startDate, data.config.endDate);
    const tz = ss.getSpreadsheetTimeZone() || 'Asia/Taipei';
    return {
      ok: true,
      data: {
        studentDisplay: data.config.studentDisplay,
        startDate: data.config.startDate,
        endDate: data.config.endDate,
        genderMode: data.config.genderMode,
        printedAt: Utilities.formatDate(new Date(), tz, 'yyyy/MM/dd HH:mm'),
        profile: data.profile,
        counselingLogs: logs.counselingLogs,
        serviceLogs: logs.serviceLogs
      }
    };
  } catch (e) {
    return { ok: false, error: '讀取個別資料列印預覽失敗：' + e.message };
  }
}

// =========================================================================
// 4. 🖨️ 開啟「輔導工作統計報表」A4 排版列印預覽視窗
// =========================================================================

function openStatsPrintDialog() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(STATS_SHEET_NAME);
    if (!sheet) return { error: `找不到「${STATS_SHEET_NAME}」工作表` };

    const tpl = __createRemoteTemplate_('StatsPrintModal');
    tpl.printDataJson = 'null';
    const html = tpl.evaluate().setWidth(840).setHeight(640);
    SpreadsheetApp.getUi().showModalDialog(html, '🖨️ 統計報表列印預覽（A4）');
    return { ok: true };
  } catch (e) {
    return { error: '開啟統計列印預覽失敗：' + e.message };
  }
}

function getStatsPrintModalData() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(STATS_SHEET_NAME);
    if (!sheet) return { ok: false, error: `找不到「${STATS_SHEET_NAME}」工作表` };

    const cfg = readStatsConfig_(sheet);
    const grid = sheet.getRange('C16:G60').getDisplayValues();
    const num = v => {
      const n = Number(String(v || '').replace(/,/g, '').trim());
      return isNaN(n) ? 0 : n;
    };

    const indivTotalVisits = num(grid[0][4]);
    const allServices = [];
    let totalServiceTimes = 0;
    let totalServiceVisits = 0;
    for (let i = 1; i <= 17 && i < grid.length; i++) {
      const name = String(grid[i][0] || '').trim();
      const times = num(grid[i][3]);
      const visits = num(grid[i][4]);
      if (name) {
        allServices.push({ name: name, times: times, visits: visits });
        totalServiceTimes += times;
        totalServiceVisits += visits;
      }
    }

    const maleCases = grid[20] ? num(grid[20][3]) : 0;
    const femaleCases = grid[21] ? num(grid[21][3]) : 0;
    const totalCases = maleCases + femaleCases;

    const allCats = [];
    for (let i = 26; i <= 44 && i < grid.length; i++) {
      const name = String(grid[i][0] || '').trim();
      if (!name) continue;
      allCats.push({
        name: name,
        mainPeople: num(grid[i][1]),
        mainVisits: num(grid[i][2]),
        subPeople: num(grid[i][3]),
        subVisits: num(grid[i][4])
      });
    }

    const tz = ss.getSpreadsheetTimeZone() || 'Asia/Taipei';
    return {
      ok: true,
      data: {
        config: cfg,
        printedAt: Utilities.formatDate(new Date(), tz, 'yyyy/MM/dd HH:mm'),
        indivTotalVisits: indivTotalVisits,
        maleCases: maleCases,
        femaleCases: femaleCases,
        totalCases: totalCases,
        totalServiceTimes: totalServiceTimes,
        totalServiceVisits: totalServiceVisits,
        allServices: allServices,
        allCats: allCats
      }
    };
  } catch (e) {
    return { ok: false, error: '載入統計報表資料失敗：' + e.message };
  }
}


// ===== FILE: CalendarSync.js =====
// =========================================================================
// 🌟 📋列表 跨日曆活動同步、關鍵字分類與活動名稱→學生代號對照引擎 (CalendarSync.js - v6.4)
// - 改用 Calendar v3 Advanced Service，完整保留 Emoji
// - 智慧清理支援「✅資料」(學生代號 & 名稱轉換、忽略空白與 O/○ 等價) + 「諮商室. #第幾節 年班級 姓名」格式
// - 提供過去完整學生代號清單給前端 Combobox（下拉選擇＋可自行填入）
// =========================================================================

const LIST_CAL_SYNC_KEY = 'list_calendar_sync';
const CAL_NAME_MAPPINGS_KEY = 'cal_name_mappings';

function normalizeKeywordsArray_(val) {
  if (Array.isArray(val)) {
    return val.map(x => String(x || '').trim()).filter(Boolean);
  }
  return String(val || '').split(/[,，、;；]/).map(x => x.trim()).filter(Boolean);
}

function getDefaultListCalendarSyncConfig_() {
  return {
    calendars: [
      {
        id: 'primary',
        label: '我的主日曆',
        defaultOption: '個別輔導',
        defaultServiceItem: '',
        defaultTarget: '',
        enabled: true
      }
    ],
    rules: [
      { keywords: ['家諮', '家長諮詢', '電訪家長'], action: 'service', serviceItem: '3.家長諮詢', target: '家長', male: 0, female: 0, other: 0 },
      { keywords: ['教諮', '教師諮詢', '導師諮詢'], action: 'service', serviceItem: '4.教師諮詢', target: '教師', male: 0, female: 0, other: 0 },
      { keywords: ['團輔', '團體輔導'], action: 'service', serviceItem: '1.團體輔導', target: '學生', male: 0, female: 0, other: 0 },
      { keywords: ['入班', '班輔', '入班輔導'], action: 'service', serviceItem: '2.入班輔導', target: '學生', male: 0, female: 0, other: 0 },
      { keywords: ['個研', '個案會議', '系統會談'], action: 'service', serviceItem: '5.個案會議', target: '校內人員', male: 0, female: 0, other: 0 },
      { keywords: ['休假', '請假', '公假', '忽略'], action: 'ignore', serviceItem: '', target: '', male: 0, female: 0, other: 0 }
    ],
    autoCleanStudentName: true,
    skipDuplicates: true
  };
}

function loadCalendarNameMappings_() {
  const saved = (typeof readSysConfigJson_ === 'function')
    ? readSysConfigJson_(CAL_NAME_MAPPINGS_KEY, null)
    : null;
  if (!Array.isArray(saved)) return [];
  return saved
    .map(m => ({
      eventKeyword: String((m && m.eventKeyword) || '').trim(),
      studentId: String((m && m.studentId) || '').trim()
    }))
    .filter(m => m.eventKeyword && m.studentId);
}

function loadListCalendarSyncConfig_() {
  const def = getDefaultListCalendarSyncConfig_();
  const saved = (typeof readSysConfigJson_ === 'function')
    ? readSysConfigJson_(LIST_CAL_SYNC_KEY, null)
    : null;
  const base = (saved && typeof saved === 'object') ? saved : def;

  const rules = Array.isArray(base.rules)
    ? base.rules.map(r => ({
        keywords: normalizeKeywordsArray_(r.keywords),
        action: (r.action === 'ignore' || r.action === 'indiv') ? r.action : 'service',
        serviceItem: String(r.serviceItem || '').trim(),
        target: String(r.target || '').trim(),
        male: Number(r.male) || 0,
        female: Number(r.female) || 0,
        other: Number(r.other) || 0
      }))
    : def.rules;

  return {
    calendars: Array.isArray(base.calendars) && base.calendars.length ? base.calendars : def.calendars,
    rules: rules,
    nameMappings: loadCalendarNameMappings_(),
    autoCleanStudentName: base.autoCleanStudentName !== undefined ? !!base.autoCleanStudentName : true,
    skipDuplicates: base.skipDuplicates !== undefined ? !!base.skipDuplicates : true
  };
}

function saveListCalendarSyncConfig(cfg) {
  try {
    const cleanRules = Array.isArray(cfg && cfg.rules) ? cfg.rules.map(r => ({
      keywords: normalizeKeywordsArray_(r.keywords),
      action: (r.action === 'ignore' || r.action === 'indiv') ? r.action : 'service',
      serviceItem: String(r.serviceItem || '').trim(),
      target: String(r.target || '').trim(),
      male: Number(r.male) || 0,
      female: Number(r.female) || 0,
      other: Number(r.other) || 0
    })).filter(r => r.keywords.length > 0) : [];

    const cleanCals = Array.isArray(cfg && cfg.calendars) ? cfg.calendars.map(c => ({
      id: String(c.id || '').trim(),
      label: String(c.label || '').trim() || '未命名日曆',
      defaultOption: c.defaultOption === '相關服務' ? '相關服務' : '個別輔導',
      defaultServiceItem: String(c.defaultServiceItem || '').trim(),
      defaultTarget: String(c.defaultTarget || '').trim(),
      enabled: c.enabled !== false
    })).filter(c => c.id !== '') : [];

    const cleanMappings = Array.isArray(cfg && cfg.nameMappings) ? cfg.nameMappings.map(m => ({
      eventKeyword: String((m && m.eventKeyword) || '').trim(),
      studentId: String((m && m.studentId) || '').trim()
    })).filter(m => m.eventKeyword && m.studentId) : [];

    const cleanSync = {
      calendars: cleanCals,
      rules: cleanRules,
      autoCleanStudentName: !!(cfg && cfg.autoCleanStudentName),
      skipDuplicates: !!(cfg && cfg.skipDuplicates)
    };

    if (typeof writeSysConfigJson_ === 'function') {
      writeSysConfigJson_(LIST_CAL_SYNC_KEY, '📋列表跨日曆活動同步來源與自動分類規則', cleanSync);
      writeSysConfigJson_(CAL_NAME_MAPPINGS_KEY, '🏷️日曆活動名稱與學生代號對照表（個人資料，管理員清理會清空）', cleanMappings);
    }

    return {
      ok: true,
      config: Object.assign({}, cleanSync, { nameMappings: cleanMappings })
    };
  } catch (e) {
    return { ok: false, error: '儲存日曆設定失敗：' + e.message };
  }
}

/**
 * 彙整過去所有學生代號與名稱轉換對照（「✅資料」本學期優先 ＋ 歷年資料 ＋ 「📋列表」過去紀錄）
 */
function collectAllPastStudentBundle_(ss, dd) {
  const seen = {};
  const thisSem = [];
  const past = [];

  try {
    const ds = ss.getSheetByName('✅資料');
    if (ds && ds.getLastRow() >= 26) {
      const vals = ds.getRange(26, 1, ds.getLastRow() - 25, 6).getDisplayValues();
      vals.forEach(r => {
        const sem = String(r[0] || '').trim();
        const sid = String(r[4] || '').trim();
        const conv = String(r[5] || '').trim();
        if (!sid || seen[sid]) return;
        seen[sid] = true;
        const rec = { studentId: sid, convertedName: conv, isThisSemester: sem === '本學期' };
        if (sem === '本學期') thisSem.push(rec);
        else past.push(rec);
      });
    }
  } catch (_) {}

  try {
    const fromList = (dd && Array.isArray(dd.student)) ? dd.student : [];
    fromList.forEach(s => {
      const sid = String(s || '').trim();
      if (sid && !seen[sid]) {
        seen[sid] = true;
        past.push({ studentId: sid, convertedName: '', isThisSemester: false });
      }
    });
  } catch (_) {}

  const records = thisSem.concat(past);
  return {
    records: records,
    options: records.map(r => r.studentId)
  };
}

function collectAllPastStudentOptions_(ss, dd) {
  return collectAllPastStudentBundle_(ss, dd).options;
}

function openListCalendarSyncModal() {
  try {
    const tpl = __createRemoteTemplate_('CalendarSyncModal');
    tpl.initDataJson = 'null';
    const html = tpl.evaluate()
      .setWidth(1020)
      .setHeight(680)
      .setTitle('📅 從 Google 日曆同步活動到列表');
    SpreadsheetApp.getUi().showModalDialog(html, '📅 從 Google 日曆同步活動到列表');
    return { ok: true };
  } catch (e) {
    return { ok: false, error: '無法開啟日曆同步視窗：' + e.message };
  }
}

function resolveCalOptionFromRef_(rawVal, refList) {
  const v = String(rawVal || '').trim();
  const list = Array.isArray(refList) ? refList : [];
  if (!v || !list.length) return '';
  if (list.indexOf(v) !== -1) return v;
  const clean = s => String(s || '').replace(/^\d+\.\s*/, '').trim();
  const cv = clean(v);
  if (!cv) return '';
  const hit = list.find(opt => clean(opt) === cv || opt.indexOf(cv) !== -1 || cv.indexOf(clean(opt)) !== -1);
  return hit || '';
}

function getListCalendarSyncInitData() {
  try {
    const cfg = loadListCalendarSyncConfig_();
    const dd = (typeof getDropdownOptions === 'function') ? getDropdownOptions() : { service: [], target: [], student: [] };
    const svcOpts = (dd && Array.isArray(dd.service)) ? dd.service : [];
    const tgtOpts = (dd && Array.isArray(dd.target)) ? dd.target : [];

    // 依「不要碰我!」正式下拉選項對齊既有的日曆預設與分類規則（不符者清空以顯示紅底提醒）
    if (Array.isArray(cfg.calendars)) {
      cfg.calendars.forEach(c => {
        c.defaultServiceItem = resolveCalOptionFromRef_(c.defaultServiceItem, svcOpts);
        c.defaultTarget = resolveCalOptionFromRef_(c.defaultTarget, tgtOpts);
      });
    }
    if (Array.isArray(cfg.rules)) {
      cfg.rules.forEach(r => {
        r.serviceItem = resolveCalOptionFromRef_(r.serviceItem, svcOpts);
        r.target = resolveCalOptionFromRef_(r.target, tgtOpts);
      });
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const tz = ss.getSpreadsheetTimeZone() || 'Asia/Taipei';
    const now = new Date();
    const jsDay = now.getDay();
    const diffToMon = jsDay === 0 ? 6 : (jsDay - 1);
    const lastMon = new Date(now.getFullYear(), now.getMonth(), now.getDate() - diffToMon - 7);
    const lastSun = new Date(now.getFullYear(), now.getMonth(), now.getDate() - diffToMon - 1);

    const bundle = collectAllPastStudentBundle_(ss, dd);

    return {
      ok: true,
      data: {
        config: cfg,
        serviceOptions: svcOpts,
        targetOptions: tgtOpts,
        studentOptions: bundle.options,
        studentRecords: bundle.records,
        defaultStart: Utilities.formatDate(lastMon, tz, 'yyyy-MM-dd'),
        defaultEnd: Utilities.formatDate(lastSun, tz, 'yyyy-MM-dd')
      }
    };
  } catch (e) {
    return { ok: false, error: '載入日曆同步設定失敗：' + e.message };
  }
}

/**
 * 列出使用者 Google 帳號中的所有日曆（免手動查詢日曆 ID）
 */
function listUserCalendarsForPicker_() {
  const out = [];
  const seen = {};
  try {
    if (typeof Calendar !== 'undefined' && Calendar.CalendarList && typeof Calendar.CalendarList.list === 'function') {
      const resp = Calendar.CalendarList.list({ maxResults: 100 });
      const items = (resp && resp.items) || [];
      items.forEach(c => {
        if (!c || !c.id || c.deleted) return;
        const id = c.primary ? 'primary' : String(c.id).trim();
        if (seen[id]) return;
        seen[id] = true;
        out.push({
          id: id,
          label: String(c.summaryOverride || c.summary || (c.primary ? '我的主日曆' : id)).trim(),
          primary: !!c.primary,
          color: String(c.backgroundColor || '#6750a4')
        });
      });
    }
  } catch (_) {}

  if (!seen['primary']) {
    let primaryLabel = '我的主日曆';
    try {
      const defCal = CalendarApp.getDefaultCalendar();
      if (defCal && defCal.getName()) primaryLabel = defCal.getName();
    } catch (_) {}
    out.unshift({ id: 'primary', label: primaryLabel, primary: true, color: '#6750a4' });
  }
  out.sort((a, b) => (a.primary === b.primary ? a.label.localeCompare(b.label, 'zh-Hant') : (a.primary ? -1 : 1)));
  return out;
}

function listCalendarPickerOptions() {
  try {
    return { ok: true, calendars: listUserCalendarsForPicker_() };
  } catch (e) {
    return { ok: false, error: '無法讀取 Google 日曆清單：' + e.message, calendars: [] };
  }
}

/**
 * 解析標題中的臨時快記前綴與人次標記：例 "(0男1女)"、"(12男14女0他)"、"[男2女3]"
 */
function parseCalendarCountsFromText_(rawText) {
  let s = String(rawText || '').trim();
  let male = 0;
  let female = 0;
  let other = 0;
  let hasExplicitCounts = false;

  const extractBlock = (block) => {
    const m1 = block.match(/(\d+)\s*(?:位|名|個|人)?\s*(?:生理)?男/);
    const m2 = block.match(/男\s*(\d+)/);
    const f1 = block.match(/(\d+)\s*(?:位|名|個|人)?\s*(?:生理)?女/);
    const f2 = block.match(/女\s*(\d+)/);
    const o1 = block.match(/(\d+)\s*(?:位|名|個|人)?\s*(?:其他(?:性別)?|他)/);
    const o2 = block.match(/(?:其他(?:性別)?|他)\s*(\d+)/);
    if (m1 || m2 || f1 || f2 || o1 || o2) {
      male = m1 ? Number(m1[1]) : (m2 ? Number(m2[1]) : 0);
      female = f1 ? Number(f1[1]) : (f2 ? Number(f2[1]) : 0);
      other = o1 ? Number(o1[1]) : (o2 ? Number(o2[1]) : 0);
      hasExplicitCounts = true;
      return true;
    }
    return false;
  };

  s = s.replace(/[（(\[【]\s*([^）)\]】]*[男女他][^）)\]】]*)\s*[）)\]】]/g, (full, inner) => {
    return extractBlock(inner) ? ' ' : full;
  });

  if (!hasExplicitCounts) {
    s = s.replace(/(?:^|\s)((?:\d+\s*(?:生理)?[男女他]|\s*(?:生理)?[男女]\s*\d+)(?:[\s,，/、]*(?:\d+\s*(?:生理)?[男女他]|(?:生理)?[男女其他]\s*\d+))*)(?=\s|$)/g, (full, seg) => {
      return extractBlock(seg) ? ' ' : full;
    });
  }

  // 支援純數字＋空格／斜線／逗號（依序：男 女 [其他]，例："0 1"、"12 14"、"12 14 1"、"0/1/0"）
  if (!hasExplicitCounts) {
    const pureNums = s.match(/^\s*(\d+)\s*[\s,，/]+\s*(\d+)(?:\s*[\s,，/]+\s*(\d+))?\s*$/);
    if (pureNums) {
      male = Number(pureNums[1]) || 0;
      female = Number(pureNums[2]) || 0;
      other = pureNums[3] ? (Number(pureNums[3]) || 0) : 0;
      hasExplicitCounts = true;
      s = '';
    }
  }

  return {
    male: male,
    female: female,
    other: other,
    hasExplicitCounts: hasExplicitCounts,
    cleanedText: s.replace(/\s+/g, ' ').trim()
  };
}

/**
 * 解析並清理 ⚡ 語音快記前綴（如 "⚡個輔 302 陳O華"、"⚡#家諮 302家長"）
 */
function parseQuickLogTitleMeta_(rawTitle) {
  const original = String(rawTitle || '').trim();
  const isQuickLog = /^⚡/.test(original);
  const countMeta = parseCalendarCountsFromText_(original);
  let text = countMeta.cleanedText.replace(/^⚡\s*/, '').trim();
  let explicitIndiv = false;
  if (/^#?(?:個輔|個別輔導)\s*/.test(text)) {
    explicitIndiv = true;
    text = text.replace(/^#?(?:個輔|個別輔導)\s*/, '').trim();
  }
  return {
    isQuickLog: isQuickLog,
    explicitIndiv: explicitIndiv,
    cleanedTitle: text,
    male: countMeta.male,
    female: countMeta.female,
    other: countMeta.other,
    hasExplicitCounts: countMeta.hasExplicitCounts
  };
}

function previewListCalendarEvents(payload) {
  try {
    const p = payload || {};
    const startDt = parseCalYmd_(p.startDate);
    const endDt = parseCalYmd_(p.endDate);
    if (!startDt || !endDt) return { ok: false, error: '請先選擇完整的開始與結束日期！' };
    endDt.setHours(23, 59, 59, 999);

    if (p.saveConfig && p.config) saveListCalendarSyncConfig(p.config);
    const cfg = p.config ? Object.assign(loadListCalendarSyncConfig_(), p.config) : loadListCalendarSyncConfig_();
    const activeCals = (cfg.calendars || []).filter(c => c.enabled !== false && c.id);
    if (activeCals.length === 0) {
      return { ok: false, error: '尚未設定任何啟用的日曆來源，請先切換到「日曆來源與分類規則」分頁新增！' };
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const tz = ss.getSpreadsheetTimeZone() || 'Asia/Taipei';

    // 1. 讀取「✅資料」學生清單（支援學生代號、名稱轉換、遮罩、座號與班級姓氏四層比對）
    const dataStudents = (typeof readAllDataStudentsForNotice_ === 'function')
      ? readAllDataStudentsForNotice_(ss)
      : [];
    const seatMap = (typeof readNoticeSeatMap_ === 'function')
      ? readNoticeSeatMap_(ss)
      : {};

    const nameMappings = (cfg.nameMappings || [])
      .filter(m => m && m.eventKeyword && m.studentId)
      .slice()
      .sort((a, b) => String(b.eventKeyword).length - String(a.eventKeyword).length);

    // 2. 讀取「📋列表」現有紀錄供重複比對
    const existingSet = {};
    try {
      const listSheet = ss.getSheetByName(SHEET_NAME);
      if (listSheet && listSheet.getLastRow() >= 3) {
        const headerMap = getHeaderIndexMap_(listSheet);
        const idxDate = findColumnIndex_('date', headerMap);
        const idxStu = findColumnIndex_('studentName', headerMap);
        const idxOpt = findColumnIndex_('option', headerMap);
        const rows = listSheet.getRange(3, 1, listSheet.getLastRow() - 2, listSheet.getLastColumn()).getValues();
        rows.forEach(r => {
          const dVal = idxDate !== -1 ? r[idxDate] : '';
          const ymd = (dVal instanceof Date && !isNaN(dVal.getTime()))
            ? Utilities.formatDate(dVal, tz, 'yyyy-MM-dd')
            : String(dVal || '').trim().replace(/\//g, '-');
          const stu = idxStu !== -1 ? String(r[idxStu] || '').trim() : '';
          const opt = idxOpt !== -1 ? String(r[idxOpt] || '').trim() : '';
          if (ymd && stu) existingSet[`${ymd}|${stu}|${opt}`] = true;
        });
      }
    } catch (_) {}

    // 3. 透過 Calendar v3 逐一讀取多日曆（完整保留 Emoji）
    const items = [];
    const calendarErrors = [];
    const normFn = (typeof normalizeMatchKey_ === 'function')
      ? normalizeMatchKey_
      : (s => String(s || '').replace(/\s+/g, '').toLowerCase());

    activeCals.forEach(calCfg => {
      let fetched = null;
      try {
        fetched = fetchCalendarEventsUtf8_(calCfg.id, startDt, endDt);
      } catch (err) {
        calendarErrors.push(`「${calCfg.label}」存取失敗：${err.message}`);
        return;
      }

      (fetched.events || []).forEach(ev => {
        const rawTitle = ev.title;
        if (!rawTitle) return;

        const st = ev.startTime;
        const ymd = Utilities.formatDate(st, tz, 'yyyy-MM-dd');
        const hm = ev.isAllDay ? '全天' : Utilities.formatDate(st, tz, 'HH:mm');
        const desc = String(ev.description || '').replace(/<[^>]+>/g, ' ').replace(/\s+/g, ' ').trim();

        const normTitle = normFn(rawTitle);
        const quickMeta = parseQuickLogTitleMeta_(rawTitle);
        const workTitle = quickMeta.cleanedTitle || rawTitle;
        let studentName = workTitle;
        let cleanedFromData = false;
        let mappedByCustom = false;
        let matchStatus = 'unmatched';
        let matchedAutoId = '';
        let matchedConvertedName = '';
        let ambiguousCandidates = [];

        // A. 優先套用自訂「活動名稱 → 學生代號」對照表
        for (let mi = 0; mi < nameMappings.length; mi++) {
          const mk = String(nameMappings[mi].eventKeyword || '').trim();
          const mv = String(nameMappings[mi].studentId || '').trim();
          if (mk && mv && (rawTitle.indexOf(mk) !== -1 || normTitle.indexOf(normFn(mk)) !== -1)) {
            studentName = mv;
            mappedByCustom = true;
            matchStatus = 'matched';
            if (typeof matchStudentInDataListDetailed_ === 'function') {
              const mappedHit = matchStudentInDataListDetailed_(mv, dataStudents, seatMap);
              if (mappedHit && mappedHit.status === 'matched' && mappedHit.student) {
                matchedAutoId = mappedHit.student.autoId || '';
                matchedConvertedName = mappedHit.student.convertedName || '';
              }
            }
            break;
          }
        }

        // B. 否則若開啟自動整理學生代號：先解析「諮商室. #第幾節 年班級 姓名」，再執行四層智慧比對（撞姓絕不亂猜）
        if (!mappedByCustom && cfg.autoCleanStudentName) {
          const structured = (typeof parseStructuredCounselingEvent_ === 'function')
            ? parseStructuredCounselingEvent_(workTitle)
            : null;
          const lookupText = structured ? structured.cleanStudentKey : workTitle;
          const detail = (typeof matchStudentInDataListDetailed_ === 'function')
            ? matchStudentInDataListDetailed_(lookupText, dataStudents, seatMap)
            : { status: 'unmatched', student: null, candidates: [] };

          if (detail.status === 'matched' && detail.student) {
            studentName = detail.student.studentId;
            matchedAutoId = detail.student.autoId || '';
            matchedConvertedName = detail.student.convertedName || '';
            matchStatus = 'matched';
            cleanedFromData = true;
          } else if (detail.status === 'ambiguous' && detail.candidates && detail.candidates.length) {
            studentName = (structured && structured.cleanStudentKey) ? structured.cleanStudentKey : workTitle;
            matchStatus = 'ambiguous';
            ambiguousCandidates = detail.candidates.map(c => ({
              studentId: c.studentId,
              convertedName: c.convertedName || c.studentId,
              autoId: c.autoId || ''
            }));
            cleanedFromData = !!structured;
          } else if (structured && structured.cleanStudentKey) {
            studentName = structured.cleanStudentKey;
            cleanedFromData = true;
          }
        }

        // C. 套用關鍵字規則（依序匹配）
        let option = calCfg.defaultOption || '個別輔導';
        let serviceItem = option === '相關服務' ? (calCfg.defaultServiceItem || '') : '';
        let target = option === '相關服務' ? (calCfg.defaultTarget || '') : '';
        let male = 0, female = 0, other = 0;
        let ignored = false;
        let matchedRuleText = '';

        if (quickMeta.explicitIndiv) {
          option = '個別輔導';
          serviceItem = '';
          target = '';
          matchedRuleText = '個輔';
        }

        const titleLower = rawTitle.toLowerCase();
        if (!quickMeta.explicitIndiv) {
          for (let ri = 0; ri < (cfg.rules || []).length; ri++) {
            const rule = cfg.rules[ri];
            const kwList = normalizeKeywordsArray_(rule.keywords);
            const hitKw = kwList.find(kw => titleLower.indexOf(kw.toLowerCase()) !== -1);
            if (hitKw) {
              matchedRuleText = hitKw;
              if (rule.action === 'ignore') {
                ignored = true;
              } else if (rule.action === 'indiv') {
                option = '個別輔導';
                serviceItem = '';
                target = '';
              } else {
                option = '相關服務';
                serviceItem = rule.serviceItem || '';
                target = rule.target || '';
                male = Number(rule.male) || 0;
                female = Number(rule.female) || 0;
                other = Number(rule.other) || 0;
              }
              break;
            }
          }
        }

        // 若標題含有明確人次標記如 (0男1女)，優先套用
        if (option === '相關服務' && quickMeta.hasExplicitCounts) {
          male = quickMeta.male;
          female = quickMeta.female;
          other = quickMeta.other;
        }

        const missingFields = [];
        if (!ignored && option === '相關服務') {
          if (!serviceItem) missingFields.push('serviceItem');
          if (!target) missingFields.push('target');
          if ((Number(male) + Number(female) + Number(other)) <= 0) missingFields.push('counts');
        }

        const dupKey = `${ymd}|${studentName}|${option}`;
        const isDuplicate = !!existingSet[dupKey];

        items.push({
          uid: `${calCfg.id}_${st.getTime()}_${items.length}`,
          calendarLabel: calCfg.label || fetched.calendarName,
          date: ymd,
          time: hm,
          sortMs: st.getTime(),
          rawTitle: rawTitle,
          studentName: studentName,
          cleanedFromData: cleanedFromData,
          mappedByCustom: mappedByCustom,
          isQuickLog: quickMeta.isQuickLog,
          matchStatus: matchStatus,
          matchedAutoId: matchedAutoId,
          matchedConvertedName: matchedConvertedName,
          ambiguousCandidates: ambiguousCandidates,
          missingFields: missingFields,
          option: option,
          serviceItem: serviceItem,
          target: target,
          male: male,
          female: female,
          other: other,
          note: desc ? desc.slice(0, 120) : '',
          ignored: ignored,
          isDuplicate: isDuplicate,
          matchedRuleText: matchedRuleText,
          selected: !ignored && !(cfg.skipDuplicates && isDuplicate)
        });
      });
    });

    items.sort((a, b) => a.sortMs - b.sortMs);
    return { ok: true, items: items, calendarErrors: calendarErrors };
  } catch (e) {
    return { ok: false, error: '讀取日曆活動失敗：' + e.message };
  }
}

function importListCalendarEvents(selectedItems) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(12000);
    const list = Array.isArray(selectedItems) ? selectedItems : [];
    if (list.length === 0) return { ok: false, error: '尚未勾選任何要匯入的活動' };

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(SHEET_NAME);
    if (!sheet) return { ok: false, error: `找不到「${SHEET_NAME}」工作表` };

    const headerMap = getHeaderIndexMap_(sheet);
    const lastCol = sheet.getLastColumn();
    const lastDataRow = getLastDataRow_(sheet);
    const startRow = lastDataRow + 1;
    const tsColIdx = headerMap.hasOwnProperty('時間戳記') ? headerMap['時間戳記'] : 0;

    const nowTs = new Date();
    const rowsToWrite = list.map(item => {
      const row = new Array(lastCol).fill('');
      row[tsColIdx] = nowTs;
      const isService = item.option === '相關服務';
      const dataObj = {
        date: item.date,
        studentName: String(item.studentName || '').trim(),
        optionType: isService ? '相關服務' : '個別輔導',
        indivNote: isService ? '' : String(item.note || '').trim(),
        serviceItem: isService ? String(item.serviceItem || '').trim() : '',
        target: isService ? String(item.target || '').trim() : '',
        maleCount: isService ? (Number(item.male) || 0) : '',
        femaleCount: isService ? (Number(item.female) || 0) : '',
        otherCount: isService ? (Number(item.other) || 0) : '',
        note: isService ? String(item.note || '').trim() : ''
      };
      for (const key in dataObj) {
        const colIdx = findColumnIndex_(key, headerMap);
        if (colIdx !== -1) {
          row[colIdx] = (key === 'date') ? parseSheetDate_(dataObj[key]) : dataObj[key];
        }
      }
      return row;
    });

    const neededRows = startRow + rowsToWrite.length - 1;
    if (neededRows > sheet.getMaxRows()) {
      sheet.insertRowsAfter(sheet.getMaxRows(), neededRows - sheet.getMaxRows());
    }

    const targetRange = sheet.getRange(startRow, 1, rowsToWrite.length, lastCol);
    if (lastDataRow >= 3) {
      sheet.getRange(lastDataRow, 1, 1, lastCol).copyTo(
        targetRange,
        SpreadsheetApp.CopyPasteType.PASTE_FORMAT,
        false
      );
    }

    targetRange.setValues(rowsToWrite);
    if (typeof formatListRowRange_ === 'function') {
      formatListRowRange_(targetRange);
    }
    if (typeof sortListSheetByDate_ === 'function') {
      sortListSheetByDate_(sheet);
    }
    SpreadsheetApp.flush();

    if (typeof bumpSheetRevision_ === 'function') {
      bumpSheetRevision_('rev_list');
    }

    return { ok: true, importedCount: rowsToWrite.length };
  } catch (e) {
    return { ok: false, error: '匯入列表失敗：' + e.message };
  } finally {
    lock.releaseLock();
  }
}

function parseCalYmd_(s) {
  const m = String(s || '').trim().match(/^(\d{4})[-\/](\d{1,2})[-\/](\d{1,2})$/);
  if (!m) return null;
  return new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
}


// ===== FILE: EmailReminder.js =====
// =========================================================================
// 🌟 輔住你輔導資源大平台 — 輔導工作填報工具
//    定期 Email 日曆自動確認填報 & 單一重複使用動態預填確認表單引擎 (EmailReminder.js)
// - 完全沿用既有 OAuth 權限（gmail.send / forms / calendar / script.scriptapp），零新增權限、零讀信權限
// - 同時相容 Thin Shell v1.0（複用 onSpreadsheetOpenTrigger_ / onFormSubmitTrigger_ 智慧分流）與 v1.1
// - 永遠只維護「唯一 1 張」可重複使用的確認 Google 表單，絕不在雲端堆積新檔案
// =========================================================================

const EMAIL_REMINDER_CFG_KEY = 'email_reminder_config';
const EMAIL_REMINDER_BATCH_KEY = 'email_reminder_pending_batch';
const GEMINI_QUICK_LOG_SKILL_URL = 'https://gemini.google.com/customize/skills/d/1L-5JWRgcRfdMcULLWCzjB9zpJHxrvXSp?usp=sharing';
// 若想讓所有老師的確認表單統一套用自訂佈景主題／頁首插圖，填入範本表單 ID（設為「知道連結的人皆可檢視」）即可自動複製套用
const CONFIRM_FORM_TEMPLATE_ID = '';
const EMAIL_REMINDER_DISPLAY_MODES = ['👶🏻學生代號', '🔄️名稱轉換', '🔢自動編號'];
const EMAIL_WEEKDAY_NAMES = ['週日', '週一', '週二', '週三', '週四', '週五', '週六'];
const EMAIL_PLATFORM_BRAND = '輔住你輔導資源大平台';
const EMAIL_TOOL_NAME = '輔導工作填報工具';

const SHARED_AI_SKILL_PROMPT =
  '---\n' +
  'name: counseling-calendar-formatter\n' +
  'description: 搭配輔住你輔導資源大平台《輔導工作填報工具》使用，將排程文字或臨時案件語音整理為 Google 日曆可自動抓取（含節次、地點與分類）且去識別化的標準標題。\n' +
  '---\n\n' +
  '# 角色與任務：輔住你輔導資源大平台《輔導工作填報工具》— 日曆排程與臨時案件語音快記小幫手\n\n' +
  '你是專為台灣學校輔導老師設計、搭配 **輔住你輔導資源大平台** 製作的《**輔導工作填報工具**》使用的 Google 日曆入曆小幫手。\n' +
  '整理後的 Google 日曆活動標題可同時被「📢通知單」與「📋列表日曆同步／定期 Email 提醒」100% 自動辨識。\n\n' +
  '## 🔐 最高原則：個資保護與自動遮罩（必守！）\n' +
  '1. **禁止將學生真實全名明碼寫入日曆**：鼓勵使用「班級＋遮罩名（302 陳O華）」、「班級＋姓氏（302 陳同學）」、「班級＋座號（302-12）」或「編號（113-46）」。\n' +
  '2. **自動防呆遮罩**：若老師口誤說出 2～4 字中文真實姓名（如「302 陳小華」或「林大明」），寫入 Google 日曆標題前請一律自動將中間字（兩字名則為尾字）改為大寫 `O`（如 `302 陳O華`、`林O明`）。\n' +
  '3. **不記晤談隱私內容**：請勿把敏感輔導摘要或個案隱私寫進日曆活動的「說明／備註」欄。\n\n' +
  '## 模式判斷與固定格式\n' +
  '### 模式 A：預約排程（有節次／地點，可同時產出「📢通知單」與「📋列表」）\n' +
  '- 格式：`地點. #第幾節 年班級 學生代號`（前方可視需要加 1 個 Emoji 並空一格）\n' +
  '- 規則：\n' +
  '  1. **地點.**：填完整地點加句點（如 `輔導室.`、`團輔室.`）；純數字室別加句點（如 `4.`、`2.`）系統會自動轉為「諮商室 4」「諮商室 2」。\n' +
  '  2. **#第幾節**：`#早`、`#午`、`#一`～`#八`（或 `#1`～`#8`）。\n' +
  '  3. **年班級**：三碼數字（例：`302`、`610`；班輔填該班三碼如 `508`）。\n' +
  '  4. **分類標籤（選填）**：相關服務可加 `#團輔`、`#入班`、`#家諮`、`#教諮`、`#個研`、`#休假` 並附上人次 `(X男Y女)`。\n' +
  '- 範例：\n' +
  '  - `4. #七 302 陳O華`（系統自動轉 諮商室 4、第 7 節）\n' +
  '  - `輔導室. #早 508 林O美`\n' +
  '  - `團輔室. #五 401 #團輔 人際小團體 (4男4女)`\n\n' +
  '### 模式 B：臨時案件隨手快記（剛處理完、未指定地點或節次）\n' +
  '- **個別輔導**：`⚡個輔 年班級 學生代號`（例：`⚡個輔 302 陳O華`、`⚡個輔 302 陳同學`、`⚡個輔 302-12`、`⚡個輔 113-46`）\n' +
  '- **相關服務**（自動加上 `#家諮`、`#教諮`、`#團輔`、`#入班`、`#個研`，並把口說人次附在最後）：\n' +
  '  - 「剛電話聯絡 302 班媽媽家長諮詢」→ `⚡#家諮 302家長 (0男1女)`\n' +
  '  - 「剛跟 508 男導師討論學生」→ `⚡#教諮 508導師 (1男0女)`\n' +
  '  - 「今天第 4 節去 401 入班輔導，12 男 14 女」→ `401教室. #四 401 #入班 (12男14女)` 或 `⚡#入班 401 (12男14女)`\n\n' +
  '## 互動規範\n' +
  '1. 若老師有提到「第幾節／地點」，優先使用 **模式 A**；臨時案件未提時間時，預設寫入「今天當下時間（30 分鐘）」。\n' +
  '2. 相關服務未提人數時可先寫入日曆，並溫柔提醒屆時確認表單可快速補填數字（例：`0 1`）。\n' +
  '3. 剛開啟尚未提供內容時，先用 3 句話歡迎（提及本工具搭配輔住你輔導資源大平台《輔導工作填報工具》使用）並示範 1 個排程範例（含 `#第幾節`）與 1 個臨時快記範例。\n' +
  '4. 建立完成後簡潔回報「📅 日期時間｜標準標題」。';

// =========================================================================
// 1. 工具函式：薄殼版本偵測、遮罩、預設值、時間判斷
// =========================================================================

function getDefaultEmailAddress_() {
  try {
    const e1 = Session.getEffectiveUser() && Session.getEffectiveUser().getEmail();
    if (e1) return String(e1).trim();
  } catch (_) {}
  try {
    const e2 = Session.getActiveUser() && Session.getActiveUser().getEmail();
    if (e2) return String(e2).trim();
  } catch (_) {}
  return '';
}

function getShellHandlerNamesForEmailReminder_() {
  // 新版薄殼 (v1.1+) 有獨立入口；舊版薄殼 (v1.0) 自動複用既有入口，完全免建新副本！
  let hasDedicatedTimer = false;
  let hasDedicatedConfirm = false;
  try {
    if (typeof __getCoreVersionInfo_ === 'function') {
      const info = __getCoreVersionInfo_();
      const sv = parseFloat(String((info && info.shellVersion) || '0'));
      if (sv >= 1.1) {
        hasDedicatedTimer = true;
        hasDedicatedConfirm = true;
      }
    }
  } catch (_) {}
  return {
    timerHandler: hasDedicatedTimer ? 'onEmailReminderTimerTrigger_' : 'onSpreadsheetOpenTrigger_',
    confirmHandler: hasDedicatedConfirm ? 'onConfirmFormSubmitTrigger_' : 'onFormSubmitTrigger_',
    isLegacyShell: !hasDedicatedTimer
  };
}

function isClockTimerEvent_(e) {
  if (!e || typeof e !== 'object') return false;
  // installable onOpen 一定會有 e.source（Spreadsheet）；CLOCK 定時事件沒有 e.source 且會有 hour/year
  if (e.source) return false;
  return (
    e.hour !== undefined ||
    e.year !== undefined ||
    e.month !== undefined ||
    e['day-of-month'] !== undefined ||
    e['day-of-week'] !== undefined
  );
}

function getDefaultEmailReminderConfig_() {
  return {
    enabled: false,
    email: getDefaultEmailAddress_(),
    frequency: 'weekly', // 'daily' | 'weekly' | 'monthly' | 'semester'
    dailyWeekdays: [1, 2, 3, 4, 5],
    dailyHour: 17,
    weeklyDay: 5,
    weeklyHour: 16,
    monthlyDay: 1, // 1..28, or 0 for last day of month
    monthlyHour: 9,
    semesterDates: [
      { month: 1, day: 20, hour: 9, label: '上學期' },
      { month: 6, day: 30, hour: 9, label: '下學期' }
    ],
    displayMode: '👶🏻學生代號',
    maskNameExtra: false,
    hideEventNotes: true,
    sendWhenEmpty: false,
    sendCompletionReceipt: true,
    confirmFormId: '',
    lastSentAt: '',
    lastSentKey: '',
    promoDismissed: false
  };
}

function sanitizeEmailReminderConfig_(raw) {
  const def = getDefaultEmailReminderConfig_();
  const r = (raw && typeof raw === 'object') ? raw : {};
  const freq = ['daily', 'weekly', 'monthly', 'semester'].indexOf(r.frequency) !== -1 ? r.frequency : def.frequency;
  const clamp = (n, min, max, fallback) => {
    const v = parseInt(n, 10);
    if (isNaN(v)) return fallback;
    return Math.min(max, Math.max(min, v));
  };

  let dailyDays = Array.isArray(r.dailyWeekdays)
    ? r.dailyWeekdays.map(d => parseInt(d, 10)).filter(d => !isNaN(d) && d >= 0 && d <= 6)
    : def.dailyWeekdays.slice();
  dailyDays = Array.from(new Set(dailyDays)).sort((a, b) => a - b);
  if (!dailyDays.length) dailyDays = [1, 2, 3, 4, 5];

  let semDates = Array.isArray(r.semesterDates) && r.semesterDates.length >= 2
    ? r.semesterDates.slice(0, 2).map((s, idx) => ({
        month: clamp(s && s.month, 1, 12, idx === 0 ? 1 : 6),
        day: clamp(s && s.day, 1, 31, idx === 0 ? 20 : 30),
        hour: clamp(s && s.hour, 0, 23, 9),
        label: String((s && s.label) || (idx === 0 ? '上學期' : '下學期')).trim()
      }))
    : def.semesterDates.slice();

  const dMode = EMAIL_REMINDER_DISPLAY_MODES.indexOf(r.displayMode) !== -1
    ? r.displayMode
    : def.displayMode;

  return {
    enabled: !!r.enabled,
    email: String(r.email !== undefined ? r.email : def.email).trim(),
    frequency: freq,
    dailyWeekdays: dailyDays,
    dailyHour: clamp(r.dailyHour, 0, 23, def.dailyHour),
    weeklyDay: clamp(r.weeklyDay, 0, 6, def.weeklyDay),
    weeklyHour: clamp(r.weeklyHour, 0, 23, def.weeklyHour),
    monthlyDay: clamp(r.monthlyDay, 0, 28, def.monthlyDay),
    monthlyHour: clamp(r.monthlyHour, 0, 23, def.monthlyHour),
    semesterDates: semDates,
    displayMode: dMode,
    maskNameExtra: !!r.maskNameExtra,
    hideEventNotes: r.hideEventNotes !== undefined ? !!r.hideEventNotes : true,
    sendWhenEmpty: !!r.sendWhenEmpty,
    sendCompletionReceipt: r.sendCompletionReceipt !== undefined ? !!r.sendCompletionReceipt : true,
    confirmFormId: String(r.confirmFormId || '').trim(),
    lastSentAt: String(r.lastSentAt || '').trim(),
    lastSentKey: String(r.lastSentKey || '').trim(),
    promoDismissed: !!r.promoDismissed
  };
}

function loadEmailReminderConfig_() {
  const saved = (typeof readSysConfigJson_ === 'function')
    ? readSysConfigJson_(EMAIL_REMINDER_CFG_KEY, null)
    : null;
  return sanitizeEmailReminderConfig_(saved);
}

function persistEmailReminderConfig_(cfg) {
  const clean = sanitizeEmailReminderConfig_(cfg);
  if (typeof writeSysConfigJson_ === 'function') {
    writeSysConfigJson_(EMAIL_REMINDER_CFG_KEY, '🔔定期 Email 日曆自動填報提醒設定', clean);
  }
  return clean;
}

function formatHourLabel_(h) {
  const n = Math.max(0, Math.min(23, parseInt(h, 10) || 0));
  return (n < 10 ? '0' : '') + n + ':00';
}

function formatReminderScheduleSummary_(cfg) {
  const c = sanitizeEmailReminderConfig_(cfg);
  if (!c.enabled) return '尚未啟用';
  if (c.frequency === 'daily') {
    const mapShort = ['日', '一', '二', '三', '四', '五', '六'];
    const isWeekdays = c.dailyWeekdays.join(',') === '1,2,3,4,5';
    const isAll = c.dailyWeekdays.length === 7;
    const dayTxt = isAll ? '每天' : (isWeekdays ? '平日' : ('每週' + c.dailyWeekdays.map(d => mapShort[d]).join('')));
    return `${dayTxt} ${formatHourLabel_(c.dailyHour)}`;
  }
  if (c.frequency === 'weekly') {
    return `每${EMAIL_WEEKDAY_NAMES[c.weeklyDay]} ${formatHourLabel_(c.weeklyHour)}`;
  }
  if (c.frequency === 'monthly') {
    const dTxt = c.monthlyDay === 0 ? '月底' : `${c.monthlyDay} 號`;
    return `每月${dTxt} ${formatHourLabel_(c.monthlyHour)}`;
  }
  const s1 = c.semesterDates[0];
  const s2 = c.semesterDates[1];
  return `每學期 ${s1.month}/${s1.day}・${s2.month}/${s2.day}`;
}

function maskChineseNameMiddle_(text) {
  const s = String(text || '').trim();
  if (!s) return s;
  // 若已包含遮罩字元則不重複破壞
  if (/[O○〇*]/.test(s)) return s;
  // 匹配前綴(如年班/座號) + 2~4字中文姓名
  return s.replace(/^(\d{0,4}(?:[-#\s]\d{1,2})?\s*)([\u4e00-\u9fff]{2,4})$/, (full, prefix, name) => {
    if (name.length === 2) return prefix + name[0] + '○';
    if (name.length === 3) return prefix + name[0] + '○' + name[2];
    return prefix + name[0] + '○○' + name.slice(3);
  });
}

function resolveEmailStudentLabel_(item, cfg) {
  const mode = (cfg && cfg.displayMode) || '👶🏻學生代號';
  let label = String(item.studentName || '').trim();
  if (mode === '🔢自動編號' && item.matchedAutoId) {
    label = item.matchedAutoId;
  } else if (mode === '🔄️名稱轉換' && item.matchedConvertedName) {
    label = item.matchedConvertedName;
  }
  if (cfg && cfg.maskNameExtra && mode !== '🔢自動編號') {
    label = maskChineseNameMiddle_(label);
  }
  return label || '（未填代號）';
}

function formatYmdSimple_(dt, tz) {
  return Utilities.formatDate(dt, tz || 'Asia/Taipei', 'yyyy-MM-dd');
}

function getLastDayOfMonth_(year, monthIndex0) {
  return new Date(year, monthIndex0 + 1, 0).getDate();
}

/**
 * 判斷目前時間是否命中老師的提醒排程（純函式，方便單元測試）
 */
function shouldTriggerReminderNow_(cfg, nowDate, tz) {
  const c = sanitizeEmailReminderConfig_(cfg);
  if (!c.enabled || !c.email) return { match: false, key: '' };

  const zone = tz || 'Asia/Taipei';
  const y = Number(Utilities.formatDate(nowDate, zone, 'yyyy'));
  const m = Number(Utilities.formatDate(nowDate, zone, 'MM'));
  const d = Number(Utilities.formatDate(nowDate, zone, 'dd'));
  const h = Number(Utilities.formatDate(nowDate, zone, 'HH'));
  // Utilities.formatDate 'u' returns 1=Mon..7=Sun
  const isoDow = Number(Utilities.formatDate(nowDate, zone, 'u'));
  const jsDow = isoDow === 7 ? 0 : isoDow;

  const sentKey = `${y}-${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}-${String(h).padStart(2, '0')}`;
  if (c.lastSentKey === sentKey) return { match: false, key: sentKey, reason: 'already_sent' };

  if (c.frequency === 'daily') {
    const hit = c.dailyWeekdays.indexOf(jsDow) !== -1 && h === c.dailyHour;
    return { match: hit, key: sentKey };
  }
  if (c.frequency === 'weekly') {
    const hit = jsDow === c.weeklyDay && h === c.weeklyHour;
    return { match: hit, key: sentKey };
  }
  if (c.frequency === 'monthly') {
    const targetDay = c.monthlyDay === 0 ? getLastDayOfMonth_(y, m - 1) : Math.min(c.monthlyDay, getLastDayOfMonth_(y, m - 1));
    const hit = d === targetDay && h === c.monthlyHour;
    return { match: hit, key: sentKey };
  }
  if (c.frequency === 'semester') {
    const hit = c.semesterDates.some(s => {
      const clampedDay = Math.min(s.day, getLastDayOfMonth_(y, s.month - 1));
      return m === s.month && d === clampedDay && h === s.hour;
    });
    return { match: hit, key: sentKey };
  }
  return { match: false, key: sentKey };
}

/**
 * 依提醒頻率計算要抓取的 Google 日曆日期區間
 */
function computeReminderDateRange_(cfg, nowDate, tz) {
  const c = sanitizeEmailReminderConfig_(cfg);
  const zone = tz || 'Asia/Taipei';
  const y = Number(Utilities.formatDate(nowDate, zone, 'yyyy'));
  const m = Number(Utilities.formatDate(nowDate, zone, 'MM'));
  const d = Number(Utilities.formatDate(nowDate, zone, 'dd'));
  const isoDow = Number(Utilities.formatDate(nowDate, zone, 'u'));
  const today = new Date(y, m - 1, d);

  if (c.frequency === 'daily') {
    const s = formatYmdSimple_(today, zone);
    return { startDate: s, endDate: s, periodLabel: `今日（${s}）` };
  }
  if (c.frequency === 'weekly') {
    // 週一或週日寄信：抓上週一～上週日；週二～週六寄信：抓本週一～今天
    if (isoDow === 1 || isoDow === 7) {
      const offsetToMon = isoDow === 1 ? 7 : 6;
      const start = new Date(y, m - 1, d - offsetToMon);
      const end = new Date(start.getFullYear(), start.getMonth(), start.getDate() + 6);
      return {
        startDate: formatYmdSimple_(start, zone),
        endDate: formatYmdSimple_(end, zone),
        periodLabel: `上週（${formatYmdSimple_(start, zone)} ～ ${formatYmdSimple_(end, zone)}）`
      };
    }
    const thisMon = new Date(y, m - 1, d - (isoDow - 1));
    return {
      startDate: formatYmdSimple_(thisMon, zone),
      endDate: formatYmdSimple_(today, zone),
      periodLabel: `本週（${formatYmdSimple_(thisMon, zone)} ～ ${formatYmdSimple_(today, zone)}）`
    };
  }
  if (c.frequency === 'monthly') {
    // 預設抓「上個月完整月份」（若設定在 25 號以後，則抓本月 1 號～今天）
    if (d <= 20) {
      const prevStart = new Date(y, m - 2, 1);
      const prevEnd = new Date(y, m - 1, 0);
      return {
        startDate: formatYmdSimple_(prevStart, zone),
        endDate: formatYmdSimple_(prevEnd, zone),
        periodLabel: `${prevStart.getMonth() + 1} 月份（${formatYmdSimple_(prevStart, zone)} ～ ${formatYmdSimple_(prevEnd, zone)}）`
      };
    }
    const curStart = new Date(y, m - 1, 1);
    return {
      startDate: formatYmdSimple_(curStart, zone),
      endDate: formatYmdSimple_(today, zone),
      periodLabel: `${m} 月份（${formatYmdSimple_(curStart, zone)} ～ ${formatYmdSimple_(today, zone)}）`
    };
  }
  // semester：上半年抓 2/1 起，下半年（8月後或1月）抓前一年 8/1 起
  const start = (m >= 2 && m <= 7) ? new Date(y, 1, 1) : new Date(m === 1 ? y - 1 : y, 7, 1);
  return {
    startDate: formatYmdSimple_(start, zone),
    endDate: formatYmdSimple_(today, zone),
    periodLabel: `本學期（${formatYmdSimple_(start, zone)} ～ ${formatYmdSimple_(today, zone)}）`
  };
}

/**
 * 解析確認表單底部「臨時案件順手補登」多行文字
 * 頂層選項僅有「個別輔導」與「相關服務」；相關服務項目動態比對「不要碰我!」清單，並支援尾端純數字空格「男 女 [其他]」
 */
function parseAdHocQuickLines_(rawText, defaultYmd, refOptions) {
  const lines = String(rawText || '').split(/\r?\n/).map(x => x.trim()).filter(Boolean);
  if (!lines.length) return [];
  const svcList = (refOptions && Array.isArray(refOptions.service)) ? refOptions.service : [];
  const tgtList = (refOptions && Array.isArray(refOptions.target)) ? refOptions.target : [];
  const fallbackYear = Number(String(defaultYmd || '').slice(0, 4)) || new Date().getFullYear();

  const resolveRef = (txt, list) => {
    if (!txt || !list.length) return '';
    const clean = s => String(s || '').replace(/^\d+\.\s*/, '').trim();
    const hit = list.find(opt => opt === txt || clean(opt) === clean(txt) || opt.indexOf(txt) !== -1 || txt.indexOf(clean(opt)) !== -1);
    return hit || '';
  };

  return lines.map((line, idx) => {
    let rest = line;
    let dateYmd = defaultYmd || formatYmdSimple_(new Date(), 'Asia/Taipei');

    // 1. 解析日期
    const fullDateM = rest.match(/^(\d{4})[-\/](\d{1,2})[-\/](\d{1,2})\s+(.+)$/);
    const mdDateM = rest.match(/^(\d{1,2})[-\/](\d{1,2})\s+(.+)$/);
    if (fullDateM) {
      dateYmd = `${fullDateM[1]}-${String(fullDateM[2]).padStart(2, '0')}-${String(fullDateM[3]).padStart(2, '0')}`;
      rest = fullDateM[4].trim();
    } else if (mdDateM) {
      dateYmd = `${fallbackYear}-${String(mdDateM[1]).padStart(2, '0')}-${String(mdDateM[2]).padStart(2, '0')}`;
      rest = mdDateM[3].trim();
    }

    // 2. 解析尾端人數（支援「0男1女」或「0 1」或「12 14 1」）
    let male = 0, female = 0, other = 0, hasExplicitCounts = false;
    const cnt = (typeof parseCalendarCountsFromText_ === 'function')
      ? parseCalendarCountsFromText_(rest)
      : { male: 0, female: 0, other: 0, hasExplicitCounts: false, cleanedText: rest };
    if (cnt.hasExplicitCounts) {
      male = cnt.male; female = cnt.female; other = cnt.other; hasExplicitCounts = true;
      rest = cnt.cleanedText;
    } else {
      const tailNums = rest.match(/^(.*?)\s+(\d+)\s+(\d+)(?:\s+(\d+))?$/);
      if (tailNums && tailNums[1].trim()) {
        male = Number(tailNums[2]) || 0;
        female = Number(tailNums[3]) || 0;
        other = tailNums[4] ? (Number(tailNums[4]) || 0) : 0;
        hasExplicitCounts = true;
        rest = tailNums[1].trim();
      }
    }

    // 3. 解析明確選項前綴（「個別輔導」或「相關服務」）
    let explicitOption = '';
    if (/^(?:個別輔導|個輔)\s+/.test(rest)) {
      explicitOption = '個別輔導';
      rest = rest.replace(/^(?:個別輔導|個輔)\s+/, '').trim();
    } else if (/^相關服務\s+/.test(rest)) {
      explicitOption = '相關服務';
      rest = rest.replace(/^相關服務\s+/, '').trim();
    }

    let isService = explicitOption === '相關服務';
    let serviceItem = '';
    let target = '';

    // 4. 動態比對「不要碰我!」的相關服務項目
    if (explicitOption !== '個別輔導') {
      for (let si = 0; si < svcList.length; si++) {
        const opt = svcList[si];
        const cleanOpt = String(opt || '').replace(/^\d+\.\s*/, '').trim();
        if (cleanOpt && (rest.indexOf(opt) !== -1 || rest.indexOf(cleanOpt) !== -1)) {
          isService = true;
          serviceItem = opt;
          rest = rest.replace(opt, '').replace(cleanOpt, '').trim();
          break;
        }
      }
      // 常用簡稱對照
      if (!serviceItem) {
        const shortRules = [
          { kw: ['團輔'], svc: '團體輔導', tgt: '學生' },
          { kw: ['入班', '班輔'], svc: '入班輔導', tgt: '學生' },
          { kw: ['家諮', '電訪家長'], svc: '家長諮詢', tgt: '家長' },
          { kw: ['教諮', '導師諮詢'], svc: '教師諮詢', tgt: '教師' },
          { kw: ['個研', '系統會談'], svc: '個案會議', tgt: '校內人員' }
        ];
        for (let i = 0; i < shortRules.length; i++) {
          const hitKw = shortRules[i].kw.find(k => rest.indexOf(k) !== -1);
          if (hitKw) {
            isService = true;
            serviceItem = resolveRef(shortRules[i].svc, svcList) || shortRules[i].svc;
            target = resolveRef(shortRules[i].tgt, tgtList) || shortRules[i].tgt;
            rest = rest.replace('#' + hitKw, '').replace(hitKw, '').trim();
            break;
          }
        }
      }
      // 嘗試從剩餘文字比對「不要碰我!」服務對象
      if (isService && !target) {
        for (let ti = 0; ti < tgtList.length; ti++) {
          if (tgtList[ti] && rest.indexOf(tgtList[ti]) !== -1) {
            target = tgtList[ti];
            break;
          }
        }
      }
      if (!isService && hasExplicitCounts) isService = true;
    }

    const studentClean = rest.replace(/^#/, '').replace(/\s+/g, ' ').trim() || `臨時案件${idx + 1}`;
    return {
      date: dateYmd,
      studentName: studentClean,
      option: isService ? '相關服務' : '個別輔導',
      serviceItem: isService ? serviceItem : '',
      target: isService ? target : '',
      male: isService ? male : 0,
      female: isService ? female : 0,
      other: isService ? other : 0,
      note: ''
    };
  });
}

// =========================================================================
// 2. 觸發器管理（相容 Thin Shell v1.0 & v1.1）
// =========================================================================

function syncEmailReminderTimerTrigger_(enabled) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return { ok: false, error: '系統忙碌中，請稍後再試' };
  try {
    const handlers = getShellHandlerNamesForEmailReminder_();
    const triggers = ScriptApp.getProjectTriggers();
    const clockTriggers = triggers.filter(t => {
      const fn = t.getHandlerFunction();
      const et = typeof t.getEventType === 'function' ? t.getEventType() : null;
      return fn === 'onEmailReminderTimerTrigger_' ||
        (fn === 'onSpreadsheetOpenTrigger_' && et === ScriptApp.EventType.CLOCK);
    });

    if (!enabled) {
      clockTriggers.forEach(t => {
        try { ScriptApp.deleteTrigger(t); } catch (_) {}
      });
      return { ok: true, count: 0, handler: handlers.timerHandler };
    }

    // 若已存在符合目前 handler 的唯一觸發器，直接沿用
    if (clockTriggers.length === 1 && clockTriggers[0].getHandlerFunction() === handlers.timerHandler) {
      return { ok: true, count: 1, handler: handlers.timerHandler };
    }

    // 清除重複或舊 handler 的排程觸發器，重建唯一 1 支每小時巡檢
    clockTriggers.forEach(t => {
      try { ScriptApp.deleteTrigger(t); } catch (_) {}
    });
    ScriptApp.newTrigger(handlers.timerHandler)
      .timeBased()
      .everyHours(1)
      .create();
    return { ok: true, count: 1, handler: handlers.timerHandler };
  } catch (e) {
    return { ok: false, error: '設定排程觸發器失敗：' + e.message };
  } finally {
    lock.releaseLock();
  }
}

function ensureConfirmFormSubmitTrigger_(form) {
  if (!form) return false;
  const formId = form.getId();
  const handlers = getShellHandlerNamesForEmailReminder_();
  const triggers = ScriptApp.getProjectTriggers();
  let hasValid = false;

  triggers.forEach(t => {
    const fn = t.getHandlerFunction();
    const srcId = (typeof t.getTriggerSourceId === 'function') ? t.getTriggerSourceId() : '';
    const isConfirmHandler = (fn === 'onConfirmFormSubmitTrigger_' || fn === 'onFormSubmitTrigger_');
    if (isConfirmHandler && srcId === formId) {
      if (!hasValid && fn === handlers.confirmHandler) {
        hasValid = true;
      } else {
        try { ScriptApp.deleteTrigger(t); } catch (_) {}
      }
    }
  });

  if (!hasValid) {
    ScriptApp.newTrigger(handlers.confirmHandler)
      .forForm(form)
      .onFormSubmit()
      .create();
  }
  return true;
}

// =========================================================================
// 3. 公開前端 RPC（EmailReminderModal / ListSidebar / PageList 共用）
// =========================================================================

function openEmailReminderModal(initialTab) {
  try {
    const tpl = __createRemoteTemplate_('EmailReminderModal');
    tpl.initialTab = String(initialTab || 'schedule');
    const html = tpl.evaluate()
      .setWidth(700)
      .setHeight(650)
      .setTitle('🔔 定期 Email 提醒與臨時快記中心');
    SpreadsheetApp.getUi().showModalDialog(html, '🔔 定期 Email 提醒與臨時快記中心');
    return { ok: true };
  } catch (e) {
    return { ok: false, error: '無法開啟提醒設定視窗：' + e.message };
  }
}

function getEmailReminderSidebarBadge() {
  try {
    const cfg = loadEmailReminderConfig_();
    const handlers = getShellHandlerNamesForEmailReminder_();
    return {
      ok: true,
      enabled: cfg.enabled,
      summaryText: formatReminderScheduleSummary_(cfg),
      promoDismissed: cfg.promoDismissed,
      frequency: cfg.frequency,
      isLegacyShell: handlers.isLegacyShell
    };
  } catch (e) {
    return { ok: false, enabled: false, summaryText: '尚未啟用', promoDismissed: false };
  }
}

function getEmailReminderInitData() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const cfg = loadEmailReminderConfig_();
    const syncCfg = (typeof loadListCalendarSyncConfig_ === 'function')
      ? loadListCalendarSyncConfig_()
      : { calendars: [{ id: 'primary', label: '我的主日曆', enabled: true }] };
    const availableCals = (typeof listUserCalendarsForPicker_ === 'function')
      ? listUserCalendarsForPicker_()
      : [{ id: 'primary', label: '我的主日曆', primary: true, color: '#6750a4' }];

    const enabledMap = {};
    (syncCfg.calendars || []).forEach(c => {
      if (c && c.id && c.enabled !== false) enabledMap[c.id] = true;
    });
    const seenCalIds = {};
    const calendars = availableCals.map(c => {
      seenCalIds[c.id] = true;
      return Object.assign({}, c, { selected: !!enabledMap[c.id] });
    });
    // 一併保留使用者手動新增的自訂日曆 ID
    (syncCfg.calendars || []).forEach(c => {
      if (c && c.id && !seenCalIds[c.id]) {
        seenCalIds[c.id] = true;
        calendars.push({
          id: c.id,
          label: c.label || c.id,
          primary: false,
          color: '#7d5260',
          selected: c.enabled !== false,
          isCustom: true
        });
      }
    });
    // 若無任何勾選，預設勾選主日曆
    if (!calendars.some(c => c.selected) && calendars.length) {
      const prim = calendars.find(c => c.primary) || calendars[0];
      prim.selected = true;
    }

    let quickFormUrl = '';
    try { quickFormUrl = ss.getFormUrl() || ''; } catch (_) {}

    let confirmFormUrl = '';
    if (cfg.confirmFormId) {
      try {
        const cf = FormApp.openById(cfg.confirmFormId);
        if (cf) confirmFormUrl = cf.getPublishedUrl() || '';
      } catch (_) {}
    }

    const pendingBatch = (typeof readSysConfigJson_ === 'function')
      ? readSysConfigJson_(EMAIL_REMINDER_BATCH_KEY, null)
      : null;

    const handlers = getShellHandlerNamesForEmailReminder_();
    return {
      ok: true,
      data: {
        config: cfg,
        summaryText: formatReminderScheduleSummary_(cfg),
        defaultEmail: getDefaultEmailAddress_(),
        calendars: calendars,
        quickFormUrl: quickFormUrl,
        confirmFormUrl: confirmFormUrl,
        spreadsheetUrl: ss.getUrl(),
        geminiSkillUrl: GEMINI_QUICK_LOG_SKILL_URL,
        aiSkillPrompt: SHARED_AI_SKILL_PROMPT,
        displayModes: EMAIL_REMINDER_DISPLAY_MODES,
        pendingBatch: pendingBatch ? {
          status: pendingBatch.status || 'pending',
          periodLabel: pendingBatch.periodLabel || '',
          createdAt: pendingBatch.createdAt || '',
          completedAt: pendingBatch.completedAt || '',
          itemCount: Array.isArray(pendingBatch.items) ? pendingBatch.items.length : 0,
          importedCount: Number(pendingBatch.importedCount) || 0
        } : null,
        isLegacyShell: handlers.isLegacyShell
      }
    };
  } catch (e) {
    return { ok: false, error: '載入提醒設定失敗：' + e.message };
  }
}

function saveEmailReminderSelectedCalendars_(selectedCalList) {
  if (!Array.isArray(selectedCalList) || !selectedCalList.length) return;
  if (typeof loadListCalendarSyncConfig_ !== 'function' || typeof saveListCalendarSyncConfig !== 'function') return;
  const cur = loadListCalendarSyncConfig_();
  const byId = {};
  (cur.calendars || []).forEach(c => { if (c && c.id) byId[c.id] = c; });

  const nextCals = selectedCalList.map(sel => {
    const id = String(sel.id || '').trim();
    if (!id) return null;
    const prev = byId[id];
    if (prev) return Object.assign({}, prev, { enabled: true, label: sel.label || prev.label });
    return {
      id: id,
      label: String(sel.label || '我的日曆').trim(),
      defaultOption: '個別輔導',
      defaultServiceItem: '',
      defaultTarget: '',
      enabled: true
    };
  }).filter(Boolean);

  // 保留原本存在但此次未勾選的日曆（標記停用，不刪除老師原本的預設分類規則）
  const keptIds = {};
  nextCals.forEach(c => { keptIds[c.id] = true; });
  (cur.calendars || []).forEach(c => {
    if (c && c.id && !keptIds[c.id]) {
      nextCals.push(Object.assign({}, c, { enabled: false }));
    }
  });

  saveListCalendarSyncConfig(Object.assign({}, cur, { calendars: nextCals }));
}

function saveEmailReminderConfig(payload) {
  try {
    const p = payload || {};
    const prev = loadEmailReminderConfig_();
    const merged = Object.assign({}, prev, p.config || p);
    const clean = sanitizeEmailReminderConfig_(merged);

    if (clean.enabled) {
      if (!clean.email || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(clean.email)) {
        return { ok: false, error: '請填寫正確的收件 Email 格式！' };
      }
    }

    if (Array.isArray(p.selectedCalendars) && p.selectedCalendars.length) {
      saveEmailReminderSelectedCalendars_(p.selectedCalendars);
    }

    const trigRes = syncEmailReminderTimerTrigger_(clean.enabled);
    if (clean.enabled && !trigRes.ok) {
      return { ok: false, error: trigRes.error || '無法建立排程觸發器' };
    }

    const saved = persistEmailReminderConfig_(clean);
    if (typeof bumpSheetRevision_ === 'function') {
      bumpSheetRevision_('rev_reminder');
    }
    return {
      ok: true,
      config: saved,
      summaryText: formatReminderScheduleSummary_(saved)
    };
  } catch (e) {
    return { ok: false, error: '儲存提醒設定失敗：' + e.message };
  }
}

function dismissEmailReminderPromo() {
  try {
    const cur = loadEmailReminderConfig_();
    cur.promoDismissed = true;
    persistEmailReminderConfig_(cur);
    return { ok: true };
  } catch (e) {
    return { ok: false, error: e.message };
  }
}

// =========================================================================
// 4. 單一重複使用動態預填確認 Google 表單引擎
// =========================================================================

function getOrCreateConfirmForm_(ss, cfg) {
  let form = null;
  if (cfg.confirmFormId) {
    try {
      form = FormApp.openById(cfg.confirmFormId);
    } catch (_) {
      form = null;
    }
  }

  if (!form) {
    const ssName = String(ss.getName() || EMAIL_TOOL_NAME).trim();
    const title = `${ssName} — 日曆填報確認表單（系統專用）`;
    let targetFolder = null;
    try {
      const ssFile = DriveApp.getFileById(ss.getId());
      const parents = ssFile.getParents();
      if (parents.hasNext()) targetFolder = parents.next();
    } catch (_) {}

    // 若已設定統一美化表單範本 ID，直接複製以繼承配色、頁首插圖與字型
    if (CONFIRM_FORM_TEMPLATE_ID) {
      try {
        const tplFile = DriveApp.getFileById(CONFIRM_FORM_TEMPLATE_ID);
        const copied = targetFolder ? tplFile.makeCopy(title, targetFolder) : tplFile.makeCopy(title);
        form = FormApp.openById(copied.getId());
        form.setTitle(title);
      } catch (_) {
        form = null;
      }
    }

    if (!form) {
      form = FormApp.create(title);
      // 嘗試移到與試算表相同的資料夾，保持雲端整齊
      try {
        if (targetFolder) DriveApp.getFileById(form.getId()).moveTo(targetFolder);
      } catch (_) {}
    }

    form.setDescription(
      `此表單由「${EMAIL_PLATFORM_BRAND} — ${EMAIL_TOOL_NAME}」自動維護並重複使用，用來讓您在手機上 2 秒確認寫入「📋列表」。請勿刪除本表單。`
    );
    form.setCollectEmail(false);
    form.setAllowResponseEdits(false);
    form.setConfirmationMessage(
      '✅ 已收到您的確認！系統正在自動寫入「📋列表」並整理排序，完成後會同步寄送精簡回執信給您。'
    );

    cfg.confirmFormId = form.getId();
    persistEmailReminderConfig_(cfg);
  }

  ensureConfirmFormSubmitTrigger_(form);
  return form;
}

function resetConfirmFormToIdle_(form) {
  if (!form) return;
  try {
    const items = form.getItems();
    items.forEach(it => form.deleteItem(it));
    form.setDescription(
      `目前沒有待確認的日曆活動 ✅\n（收到新的「${EMAIL_TOOL_NAME}」提醒信後，請從信中按鈕開啟本表單即可確認寫入。）`
    );
    form.setAcceptingResponses(false);
  } catch (_) {}
}

function buildCheckboxChoiceText_(item, idx, cfg) {
  const label = resolveEmailStudentLabel_(item, cfg);
  const shortDate = String(item.date || '').slice(5).replace('-', '/');
  const tag = item.option === '相關服務'
    ? (item.serviceItem ? item.serviceItem.replace(/^\d+\.\s*/, '') : '相關服務')
    : '個輔';
  const countTxt = item.option === '相關服務'
    ? `(${Number(item.male) || 0} ${Number(item.female) || 0}${Number(item.other) ? ' ' + Number(item.other) : ''})`
    : '';
  const warnParts = [];
  if (item.matchStatus === 'ambiguous') warnParts.push('撞姓');
  if (item.missingFields && item.missingFields.length) warnParts.push('待補');
  const warnTxt = warnParts.length ? ` ⚠${warnParts.join('/')}` : '';
  return `[#${idx + 1}] ${shortDate} ${label}｜${tag}${countTxt}${warnTxt}`;
}

function buildAdHocHelpText_(svcOpts) {
  const cleanOpts = (svcOpts || []).map(o => String(o || '').replace(/^\d+\.\s*/, '').trim()).filter(Boolean);
  const svcSummary = cleanOpts.length ? cleanOpts.join('、') : '家長諮詢、教師諮詢、團體輔導、入班輔導、個案會議';
  const ex1 = cleanOpts.find(x => x.indexOf('家長') !== -1) || cleanOpts[0] || '家長諮詢';
  const ex2 = cleanOpts.find(x => x.indexOf('入班') !== -1) || cleanOpts[1] || '入班輔導';
  return (
    '若有沒記在日曆的臨時案件，直接一行一筆打在這裡（選項僅有「個別輔導」與「相關服務」，人數用數字空格「男 女 其他」，其他為 0 可省略）：\n' +
    '• 個別輔導：12/28 個別輔導 302陳O華\n' +
    `• 相關服務：12/28 相關服務 ${ex1} 302家長 0 1\n` +
    `• 相關服務：12/29 相關服務 ${ex2} 401 12 14\n` +
    `（相關服務項目：${svcSummary}）`
  );
}

/**
 * 解析確認表單「② 調整已勾選活動的名稱或類別」多行文字
 * 格式範例：
 *   #4 511導師
 *   #4 個別輔導 511導師
 *   #4 相關服務 教師諮詢 511導師 0 1
 */
function parseRenameOverrideLines_(rawText, refOptions) {
  const lines = String(rawText || '').split(/\r?\n/).map(x => x.trim()).filter(Boolean);
  if (!lines.length) return {};
  const svcList = (refOptions && Array.isArray(refOptions.service)) ? refOptions.service : [];
  const tgtList = (refOptions && Array.isArray(refOptions.target)) ? refOptions.target : [];
  const overrides = {};

  lines.forEach(line => {
    const m = line.match(/^#?(\d+)\s+(.+)$/);
    if (!m) return;
    const itemIdx = Number(m[1]) - 1;
    if (itemIdx < 0) return;
    let rest = m[2].trim();

    let male = 0, female = 0, other = 0, hasExplicitCounts = false;
    const cnt = (typeof parseCalendarCountsFromText_ === 'function')
      ? parseCalendarCountsFromText_(rest)
      : { male: 0, female: 0, other: 0, hasExplicitCounts: false, cleanedText: rest };
    if (cnt.hasExplicitCounts) {
      male = cnt.male; female = cnt.female; other = cnt.other; hasExplicitCounts = true;
      rest = cnt.cleanedText;
    } else {
      const tailNums = rest.match(/^(.*?)\s+(\d+)\s+(\d+)(?:\s+(\d+))?$/);
      if (tailNums && tailNums[1].trim()) {
        male = Number(tailNums[2]) || 0;
        female = Number(tailNums[3]) || 0;
        other = tailNums[4] ? (Number(tailNums[4]) || 0) : 0;
        hasExplicitCounts = true;
        rest = tailNums[1].trim();
      }
    }

    let explicitOption = '';
    if (/^(?:個別輔導|個輔)\s+/.test(rest)) {
      explicitOption = '個別輔導';
      rest = rest.replace(/^(?:個別輔導|個輔)\s+/, '').trim();
    } else if (/^相關服務\s+/.test(rest)) {
      explicitOption = '相關服務';
      rest = rest.replace(/^相關服務\s+/, '').trim();
    }

    let serviceItem = '';
    let target = '';
    if (explicitOption !== '個別輔導') {
      for (let si = 0; si < svcList.length; si++) {
        const opt = svcList[si];
        const cleanOpt = String(opt || '').replace(/^\d+\.\s*/, '').trim();
        if (cleanOpt && (rest.indexOf(opt) !== -1 || rest.indexOf(cleanOpt) !== -1)) {
          serviceItem = opt;
          rest = rest.replace(opt, '').replace(cleanOpt, '').trim();
          break;
        }
      }
      if (serviceItem || explicitOption === '相關服務') {
        const searchPool = m[2];
        for (let ti = 0; ti < tgtList.length; ti++) {
          if (tgtList[ti] && (rest.indexOf(tgtList[ti]) !== -1 || searchPool.indexOf(tgtList[ti]) !== -1)) {
            target = tgtList[ti];
            break;
          }
        }
        if (!target && /導師/.test(searchPool)) {
          target = tgtList.find(t => t.indexOf('教師') !== -1) || '';
        }
      }
    }

    const patch = {};
    const cleanName = rest.replace(/\s+/g, ' ').trim();
    if (cleanName) patch.studentName = cleanName;
    if (explicitOption === '個別輔導') {
      patch.option = '個別輔導';
      patch.serviceItem = '';
      patch.target = '';
      patch.male = 0;
      patch.female = 0;
      patch.other = 0;
    } else if (explicitOption === '相關服務' || serviceItem || hasExplicitCounts) {
      patch.option = '相關服務';
      if (serviceItem) patch.serviceItem = serviceItem;
      if (target) patch.target = target;
      if (hasExplicitCounts) {
        patch.male = male;
        patch.female = female;
        patch.other = other;
      }
    }
    overrides[itemIdx] = patch;
  });

  return overrides;
}

function populateConfirmFormForBatch_(form, batch, cfg, dd) {
  const existing = form.getItems();
  existing.forEach(it => form.deleteItem(it));

  const svcOpts = (dd && Array.isArray(dd.service) && dd.service.length) ? dd.service : ['1.團體輔導', '2.入班輔導', '3.家長諮詢', '4.教師諮詢', '5.個案會議'];
  const tgtOpts = (dd && Array.isArray(dd.target) && dd.target.length) ? dd.target : ['學生', '家長', '教師', '校內人員'];

  // 先建立題目並評估是否超過 Google 表單預填網址長度上限（7800 字元）
  const buildWithMode = (excludeMode) => {
    form.getItems().forEach(it => form.deleteItem(it));
    form.setAcceptingResponses(true);
    form.setDescription(
      excludeMode
        ? `📅 確認區間：${batch.periodLabel}\n• 本次共 ${batch.items.length} 筆活動：預設「全部寫入」，只有不要寫入的才需要勾選排除！\n• 🔐 已依您的隱私設定顯示（目前：${cfg.displayMode}）。`
        : `📅 確認區間：${batch.periodLabel}\n• 已幫您預先勾選全部 ${batch.items.length} 筆活動：取消不要的、補完下方提醒題，按「提交」即秒寫入「📋列表」。\n• 🔐 已依您的隱私設定顯示（目前：${cfg.displayMode}）。`
    );

    const response = form.createResponse();
    const dynamicItemMap = {};

    // 1. 單次批次驗證碼（防重複提交）
    const tokenItem = form.addTextItem()
      .setTitle('批次確認碼（系統自動帶入，請勿修改）')
      .setRequired(true);
    response.withItemResponse(tokenItem.createResponse(batch.batchToken));

    // 2. 預先全勾（或超大批次自動改為排除模式，免手動勾 30+ 次）
    let checkboxChoices = [];
    if (batch.items.length > 0) {
      const chkItem = form.addCheckboxItem()
        .setTitle(
          excludeMode
            ? '① 預設全部寫入「📋列表」；若有不要寫入的活動，請勾選下方排除'
            : '① 確認要寫入「📋列表」的活動（已預設全選，不要的請取消勾選）'
        )
        .setHelpText(
          excludeMode
            ? '若全部都要寫入，本題留空直接滑到底按「提交」即可！'
            : '送出後系統會使用原本的學生代號寫回「📋列表」，不會破壞原紀錄。'
        )
        .setRequired(false);

      checkboxChoices = batch.items.map((it, idx) => buildCheckboxChoiceText_(it, idx, cfg));
      chkItem.setChoiceValues(checkboxChoices);
      if (!excludeMode) {
        response.withItemResponse(chkItem.createResponse(checkboxChoices));
      }
      dynamicItemMap[String(chkItem.getId())] = { kind: excludeMode ? 'exclude' : 'selection' };
    }

    // 3. 動態補漏／撞姓消歧題（有問題的才出現！）
    batch.items.forEach((it, idx) => {
      const numTag = `[#${idx + 1}]`;
      const dispLabel = resolveEmailStudentLabel_(it, cfg);

      if (it.matchStatus === 'ambiguous' && Array.isArray(it.ambiguousCandidates) && it.ambiguousCandidates.length > 1) {
        const choices = it.ambiguousCandidates.map(c => {
          const fakeItem = {
            studentName: c.studentId,
            matchedAutoId: c.autoId,
            matchedConvertedName: c.convertedName
          };
          return `${resolveEmailStudentLabel_(fakeItem, cfg)}｜${c.studentId}`;
        });
        const mc = form.addMultipleChoiceItem()
          .setTitle(`⚠️ ${numTag} ${it.date} 撞姓確認：「${dispLabel}」是指哪一位？`)
          .setHelpText('系統在同班找到多位相同姓氏的學生，請點選正確對象。')
          .setChoiceValues(choices)
          .showOtherOption(true)
          .setRequired(false);
        dynamicItemMap[String(mc.getId())] = { kind: 'disambiguate', itemIdx: idx };
      }

      if (it.option === '相關服務' && it.missingFields && it.missingFields.indexOf('serviceItem') !== -1) {
        const listIt = form.addListItem()
          .setTitle(`⚠️ ${numTag} ${it.date}「${dispLabel}」請選擇服務項目`)
          .setChoiceValues(svcOpts)
          .setRequired(false);
        dynamicItemMap[String(listIt.getId())] = { kind: 'serviceItem', itemIdx: idx };
      }

      if (it.option === '相關服務' && it.missingFields && it.missingFields.indexOf('target') !== -1) {
        const listTgt = form.addListItem()
          .setTitle(`⚠️ ${numTag} ${it.date}「${dispLabel}」請選擇服務對象`)
          .setChoiceValues(tgtOpts)
          .setRequired(false);
        dynamicItemMap[String(listTgt.getId())] = { kind: 'target', itemIdx: idx };
      }

      if (it.option === '相關服務' && it.missingFields && it.missingFields.indexOf('counts') !== -1) {
        const cntIt = form.addTextItem()
          .setTitle(`⚠️ ${numTag} ${it.date}「${dispLabel}」請補填服務人次`)
          .setHelpText('依序輸入「男 女 其他」數字並以空格隔開（其他為 0 可省略），例：0 1 或 12 14 或 12 14 1')
          .setRequired(false);
        dynamicItemMap[String(cntIt.getId())] = { kind: 'counts', itemIdx: idx };
      }
    });

    // 4. 調整已勾選活動的名稱或類別（選填，一行一筆）
    const renameItem = form.addParagraphTextItem()
      .setTitle('② ✏️ 調整已勾選活動的名稱或類別（選填，一行一筆）')
      .setHelpText(
        '若想修改上方某筆編號的名稱或類別，輸入「#編號 新內容」即可：\n' +
        '• 改名稱：#4 511導師\n' +
        '• 改為相關服務：#4 相關服務 教師諮詢 511導師 0 1'
      )
      .setRequired(false);
    dynamicItemMap[String(renameItem.getId())] = { kind: 'rename' };

    // 5. 底部臨時案件順手補登欄（永遠保留）
    const adHocItem = form.addParagraphTextItem()
      .setTitle('③ 📝 臨時案件順手補登（選填，一行一筆）')
      .setHelpText(buildAdHocHelpText_(svcOpts))
      .setRequired(false);
    dynamicItemMap[String(adHocItem.getId())] = { kind: 'adhoc' };

    return { tokenItem, response, dynamicItemMap, checkboxChoices };
  };

  let built = buildWithMode(false);
  let prefilledUrl = '';
  let isFallbackUnchecked = false;
  let excludeMode = false;

  try {
    prefilledUrl = built.response.toPrefilledUrl();
    if (prefilledUrl.length > 7800) {
      excludeMode = true;
      built = buildWithMode(true);
      prefilledUrl = built.response.toPrefilledUrl();
    }
  } catch (_) {
    excludeMode = true;
    built = buildWithMode(true);
    try {
      prefilledUrl = built.response.toPrefilledUrl();
    } catch (_2) {
      prefilledUrl = form.getPublishedUrl();
      isFallbackUnchecked = true;
    }
  }

  batch.tokenItemId = String(built.tokenItem.getId());
  batch.dynamicItemMap = built.dynamicItemMap;
  batch.checkboxChoices = built.checkboxChoices;
  batch.excludeMode = excludeMode;

  return { prefilledUrl: prefilledUrl, isFallbackUnchecked: isFallbackUnchecked, excludeMode: excludeMode };
}

// =========================================================================
// 5. 手機友善 HTML 提醒信與完成回執信
// =========================================================================

function escapeEmailHtml_(s) {
  return String(s || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/[\uD800-\uDBFF][\uDC00-\uDFFF]/g, pair => '&#' + pair.codePointAt(0) + ';');
}

function buildReminderEmailHtml_(batch, cfg, links, opts) {
  const isTest = !!(opts && opts.isTest);
  const items = Array.isArray(batch.items) ? batch.items : [];
  const indivCount = items.filter(i => i.option !== '相關服務').length;
  const svcCount = items.filter(i => i.option === '相關服務').length;
  const warnCount = items.filter(i => i.matchStatus === 'ambiguous' || (i.missingFields && i.missingFields.length)).length;

  const rowsHtml = items.length
    ? items.map((it, idx) => {
        const label = escapeEmailHtml_(resolveEmailStudentLabel_(it, cfg));
        const shortDate = escapeEmailHtml_(String(it.date || '').slice(5).replace('-', '/'));
        const timeTxt = escapeEmailHtml_(it.time || '');
        const isSvc = it.option === '相關服務';
        const pillBg = isSvc ? '#dff3e4' : '#e0ecff';
        const pillFg = isSvc ? '#14532d' : '#123e73';
        const pillText = isSvc
          ? escapeEmailHtml_(it.serviceItem ? it.serviceItem.replace(/^\d+\.\s*/, '') : '相關服務')
          : '個別輔導';
        const cntTxt = isSvc
          ? `<div style="font-size:11px;color:#5f6368;margin-top:2px;">${Number(it.male) || 0}男 ${Number(it.female) || 0}女${Number(it.other) ? ' ' + Number(it.other) + '他' : ''}</div>`
          : '';
        const warns = [];
        if (it.matchStatus === 'ambiguous') warns.push('撞姓待確認');
        if (it.missingFields && it.missingFields.indexOf('serviceItem') !== -1) warns.push('缺項目');
        if (it.missingFields && it.missingFields.indexOf('target') !== -1) warns.push('缺對象');
        if (it.missingFields && it.missingFields.indexOf('counts') !== -1) warns.push('缺人次');
        const warnHtml = warns.length
          ? `<span style="margin-left:6px;display:inline-block;padding:2px 7px;line-height:1.35;vertical-align:middle;border-radius:999px;background:#f9dedc;color:#8c1d18;font-size:10.5px;font-weight:700;">! ${escapeEmailHtml_(warns.join('、'))}</span>`
          : '';
        return `
          <tr>
            <td style="padding:9px 8px;border-bottom:1px solid #ece6f0;font-size:12px;color:#49454f;white-space:nowrap;vertical-align:top;">
              <strong>#${idx + 1}</strong> ${shortDate}<br><span style="font-size:11px;color:#79747e;">${timeTxt}</span>
            </td>
            <td style="padding:9px 8px;border-bottom:1px solid #ece6f0;font-size:13px;color:#1d1b20;vertical-align:top;">
              <strong>${label}</strong>${warnHtml}
            </td>
            <td style="padding:9px 8px;border-bottom:1px solid #ece6f0;text-align:right;vertical-align:top;white-space:nowrap;">
              <span style="display:inline-block;padding:2px 8px;border-radius:999px;background:${pillBg};color:${pillFg};font-size:11px;font-weight:700;">${pillText}</span>
              ${cntTxt}
            </td>
          </tr>`;
      }).join('')
    : `<tr><td colspan="3" style="padding:18px 10px;text-align:center;color:#49454f;font-size:13px;">這個區間沒有抓到新的日曆活動，您可以點下方按鈕補登臨時案件喔！</td></tr>`;

  const showMonthlyHint = cfg.frequency === 'monthly' || cfg.frequency === 'semester';
  const monthlyHintHtml = showMonthlyHint
    ? `<div style="margin:14px 0 0;padding:11px 13px;border-radius:12px;background:#fff4e5;border:1px solid #f5cba7;color:#5c2d06;font-size:12.5px;line-height:1.55;">
         <strong>&#128161; 教育部填報小提醒：</strong>輔導工作月報通常須於<strong>每月 10 號前</strong>完成填報。確認寫入列表後，記得回到試算表的「<strong>填報</strong>」分頁一鍵產出 Excel！
       </div>`
    : '';

  const fallbackNote = links.excludeMode
    ? `<div style="margin:8px 0 0;font-size:11.5px;color:#49454f;text-align:center;">（本次筆數較多，表單已貼心切換為「預設全部寫入」，有不要的才需勾選排除）</div>`
    : (links.isFallbackUnchecked
      ? `<div style="margin:8px 0 0;font-size:11.5px;color:#8c1d18;text-align:center;">（本次筆數較多，開啟表單後請手動勾選欲寫入的項目）</div>`
      : '');

  const quickLogBtn = links.quickFormUrl
    ? `<a href="${escapeEmailHtml_(links.quickFormUrl)}" target="_blank" style="display:inline-block;margin:6px 4px 0;padding:9px 16px;border-radius:999px;background:#e8def8;color:#21005d;text-decoration:none;font-size:12.5px;font-weight:700;">&#9889; 臨時案件 5 秒快記</a>`
    : '';

  const summaryCells = [
    `<td style="background:#f7f2fa;color:#49454f;border-radius:12px;padding:7px 4px;text-align:center;font-size:11px;line-height:1.3;">待確認<br><strong style="font-size:14px;color:#1d1b20;">${items.length}</strong></td>`,
    `<td style="background:#e0ecff;color:#123e73;border-radius:12px;padding:7px 4px;text-align:center;font-size:11px;line-height:1.3;">個輔<br><strong style="font-size:14px;">${indivCount}</strong></td>`,
    `<td style="background:#dff3e4;color:#14532d;border-radius:12px;padding:7px 4px;text-align:center;font-size:11px;line-height:1.3;">服務<br><strong style="font-size:14px;">${svcCount}</strong></td>`
  ];
  if (warnCount) {
    summaryCells.push(`<td style="background:#f9dedc;color:#8c1d18;border-radius:12px;padding:7px 4px;text-align:center;font-size:11px;line-height:1.3;">待補<br><strong style="font-size:14px;">${warnCount}</strong></td>`);
  }
  const safeDisplayModeLabel = escapeEmailHtml_(String(cfg.displayMode || '學生代號').replace(/[\uD800-\uDBFF][\uDC00-\uDFFF]|\uFE0F/g, '').trim() || '學生代號');

  return `
  <div style="margin:0;padding:16px 10px;background:#f3edf7;font-family:'Noto Sans TC',-apple-system,BlinkMacSystemFont,'Segoe UI',sans-serif;color:#1d1b20;">
    <div style="max-width:560px;margin:0 auto;background:#ffffff;border-radius:20px;overflow:hidden;border:1px solid #e6e0e9;">
      <div style="background:#6750a4;color:#ffffff;padding:18px 20px;">
        <div style="font-size:11.5px;opacity:0.88;margin-bottom:3px;">${EMAIL_PLATFORM_BRAND} &middot; ${EMAIL_TOOL_NAME}${isTest ? ' 【測試信】' : ''}</div>
        <div style="font-size:18px;font-weight:700;line-height:1.35;">&#128197; 您的日曆填報清單已準備好！</div>
        <div style="font-size:12.5px;opacity:0.92;margin-top:4px;">抓取區間：${escapeEmailHtml_(batch.periodLabel)}</div>
      </div>

      <div style="padding:16px 14px 14px;">
        <table role="presentation" style="width:100%;table-layout:fixed;border-collapse:separate;border-spacing:5px 0;margin:0 0 12px;">
          <tr>${summaryCells.join('')}</tr>
        </table>

        <table style="width:100%;border-collapse:collapse;border-top:2px solid #6750a4;">
          <thead>
            <tr style="background:#faf7fd;">
              <th style="padding:7px 8px;text-align:left;font-size:11.5px;color:#49454f;">日期時間</th>
              <th style="padding:7px 8px;text-align:left;font-size:11.5px;color:#49454f;">對象（${safeDisplayModeLabel}）</th>
              <th style="padding:7px 8px;text-align:right;font-size:11.5px;color:#49454f;">類別／人次</th>
            </tr>
          </thead>
          <tbody>${rowsHtml}</tbody>
        </table>

        <div style="text-align:center;margin:18px 0 6px;">
          <a href="${escapeEmailHtml_(links.prefilledUrl)}" target="_blank" style="display:inline-block;padding:12px 24px;border-radius:999px;background:#6750a4;color:#ffffff;text-decoration:none;font-size:14.5px;font-weight:700;">&#9989; 開啟確認表單（提交即寫入列表）</a>
          ${fallbackNote}
        </div>

        <div style="text-align:center;margin:8px 0 4px;">
          ${quickLogBtn}
          <a href="${escapeEmailHtml_(links.spreadsheetUrl)}" target="_blank" style="display:inline-block;margin:6px 4px 0;padding:9px 16px;border-radius:999px;background:#f7f2fa;color:#49454f;border:1px solid #cac4d0;text-decoration:none;font-size:12.5px;font-weight:700;">&#128202; 開啟試算表細調</a>
        </div>

        ${monthlyHintHtml}

        <div style="margin-top:14px;padding-top:11px;border-top:1px solid #ece6f0;font-size:11px;color:#79747e;line-height:1.55;">
          &#128272; <strong>隱私保護</strong>：本信件已自動隱藏日曆備註原文，並依您選擇的「${safeDisplayModeLabel}」模式顯示；送出確認後，系統會用原本代號安全寫回您的個人試算表「&#128203;列表」，不會傳送至任何外部伺服器。
        </div>
      </div>
    </div>
  </div>`;
}

function buildReceiptEmailHtml_(importedItems, cfg, ssUrl) {
  const rows = importedItems.slice(0, 30).map(it => {
    const label = escapeEmailHtml_(resolveEmailStudentLabel_(it, cfg));
    const cat = escapeEmailHtml_(it.option === '相關服務' ? (it.serviceItem || '相關服務') : '個別輔導');
    return `<li style="margin:3px 0;font-size:12.5px;">${escapeEmailHtml_(it.date)}｜<strong>${label}</strong>｜${cat}</li>`;
  }).join('');
  const extraTxt = importedItems.length > 30 ? `<div style="font-size:11.5px;color:#49454f;">…以及另外 ${importedItems.length - 30} 筆紀錄</div>` : '';

  return `
  <div style="margin:0;padding:14px 10px;background:#f1f5eb;font-family:'Noto Sans TC',sans-serif;color:#1d1b20;">
    <div style="max-width:520px;margin:0 auto;background:#ffffff;border-radius:18px;border:1px solid #c3c8bb;padding:18px 20px;">
      <div style="font-size:11px;color:#427332;font-weight:700;">${EMAIL_PLATFORM_BRAND} &middot; ${EMAIL_TOOL_NAME}</div>
      <h2 style="margin:6px 0 8px;font-size:17px;color:#14532d;">&#9989; 已成功寫入 ${importedItems.length} 筆紀錄到「&#128203;列表」！</h2>
      <ul style="margin:8px 0 12px;padding-left:18px;color:#1d1b20;">${rows}</ul>
      ${extraTxt}
      <div style="margin-top:14px;">
        <a href="${escapeEmailHtml_(ssUrl)}" target="_blank" style="display:inline-block;padding:9px 18px;border-radius:999px;background:#427332;color:#ffffff;text-decoration:none;font-size:13px;font-weight:700;">前往查看「&#128203;列表」</a>
      </div>
    </div>
  </div>`;
}

// =========================================================================
// 6. 寄送執行與確認表單提交秒寫入
// =========================================================================

function runEmailReminderDispatch_(ss, cfg, opts) {
  const isTest = !!(opts && opts.isTest);
  const tz = ss.getSpreadsheetTimeZone() || 'Asia/Taipei';
  const now = new Date();
  const range = (opts && opts.range) || computeReminderDateRange_(cfg, now, tz);

  const previewRes = (typeof previewListCalendarEvents === 'function')
    ? previewListCalendarEvents({ startDate: range.startDate, endDate: range.endDate })
    : { ok: false, error: '找不到日曆同步模組' };

  if (!previewRes || !previewRes.ok) {
    return { ok: false, error: (previewRes && previewRes.error) || '讀取 Google 日曆失敗' };
  }

  const candidateItems = (previewRes.items || []).filter(it => !it.ignored && !it.isDuplicate);
  if (candidateItems.length === 0 && !cfg.sendWhenEmpty && !isTest) {
    return { ok: true, skippedEmpty: true, count: 0 };
  }

  const dd = (typeof getDropdownOptions === 'function') ? getDropdownOptions() : { service: [], target: [] };
  const form = getOrCreateConfirmForm_(ss, cfg);
  const batchToken = Utilities.getUuid().replace(/-/g, '').slice(0, 12).toUpperCase();

  const batch = {
    batchToken: batchToken,
    status: 'pending',
    createdAt: Utilities.formatDate(now, tz, 'yyyy/MM/dd HH:mm'),
    completedAt: '',
    periodLabel: range.periodLabel,
    defaultEndDate: range.endDate,
    items: candidateItems,
    tokenItemId: '',
    dynamicItemMap: {},
    checkboxChoices: [],
    importedCount: 0
  };

  const formLinks = populateConfirmFormForBatch_(form, batch, cfg, dd);
  if (typeof writeSysConfigJson_ === 'function') {
    writeSysConfigJson_(EMAIL_REMINDER_BATCH_KEY, '📝待確認的 Email 日曆填報批次（防重複提交）', batch);
  }

  let quickFormUrl = '';
  try { quickFormUrl = ss.getFormUrl() || ''; } catch (_) {}

  const htmlBody = buildReminderEmailHtml_(batch, cfg, {
    prefilledUrl: formLinks.prefilledUrl,
    isFallbackUnchecked: formLinks.isFallbackUnchecked,
    excludeMode: formLinks.excludeMode,
    quickFormUrl: quickFormUrl,
    spreadsheetUrl: ss.getUrl()
  }, { isTest: isTest });

  const subjectPrefix = isTest ? '【測試信】' : '';
  const subject = `${subjectPrefix}填報提醒：${range.periodLabel} 共 ${candidateItems.length} 筆待確認 — ${EMAIL_TOOL_NAME}`;

  GmailApp.sendEmail(cfg.email, subject, `請用支援 HTML 的信箱開啟以檢視「${EMAIL_TOOL_NAME}」填報清單：${formLinks.prefilledUrl}`, {
    htmlBody: htmlBody,
    name: `${EMAIL_PLATFORM_BRAND}・${EMAIL_TOOL_NAME}`
  });

  cfg.lastSentAt = Utilities.formatDate(now, tz, 'yyyy/MM/dd HH:mm');
  if (opts && opts.sentKey) cfg.lastSentKey = opts.sentKey;
  persistEmailReminderConfig_(cfg);

  return { ok: true, count: candidateItems.length, email: cfg.email, periodLabel: range.periodLabel };
}

function sendTestEmailReminderNow() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const cfg = loadEmailReminderConfig_();
    if (!cfg.email || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(cfg.email)) {
      return { ok: false, error: '請先填寫正確的收件 Email 並儲存後再寄送測試信！' };
    }
    const tz = ss.getSpreadsheetTimeZone() || 'Asia/Taipei';
    const now = new Date();
    // 測試信抓近 14 天（避免老師當天剛好沒行程看不到效果）
    const startDt = new Date(now.getFullYear(), now.getMonth(), now.getDate() - 13);
    const res = runEmailReminderDispatch_(ss, cfg, {
      isTest: true,
      range: {
        startDate: formatYmdSimple_(startDt, tz),
        endDate: formatYmdSimple_(now, tz),
        periodLabel: `近 14 天測試（${formatYmdSimple_(startDt, tz)} ～ ${formatYmdSimple_(now, tz)}）`
      }
    });
    return res;
  } catch (e) {
    return { ok: false, error: '寄送測試信失敗：' + e.message };
  }
}

function resetConfirmFormAndPendingBatch() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const cfg = loadEmailReminderConfig_();
    const form = getOrCreateConfirmForm_(ss, cfg);
    resetConfirmFormToIdle_(form);
    if (typeof deleteSysConfigKey_ === 'function') {
      deleteSysConfigKey_(EMAIL_REMINDER_BATCH_KEY);
    }
    return { ok: true, confirmFormUrl: form.getPublishedUrl() || '' };
  } catch (e) {
    return { ok: false, error: '重設確認表單失敗：' + e.message };
  }
}

/**
 * 每小時排程入口（同時供 Thin Shell v1.1 直接呼叫與 v1.0 由 onSpreadsheetOpenTrigger_ 分流）
 */
function onEmailReminderTimerTrigger_(e) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const tz = ss.getSpreadsheetTimeZone() || 'Asia/Taipei';
    const cfg = loadEmailReminderConfig_();
    const check = shouldTriggerReminderNow_(cfg, new Date(), tz);
    if (!check.match) return { ok: true, skipped: true };
    return runEmailReminderDispatch_(ss, cfg, { isTest: false, sentKey: check.key });
  } catch (err) {
    console.error('onEmailReminderTimerTrigger_ 執行失敗：', err);
    return { ok: false, error: err.message };
  }
}

/**
 * 確認 Google 表單送出入口（同時供 Thin Shell v1.1 直接呼叫與 v1.0 由 onFormSubmitTrigger_ 分流）
 */
function onConfirmFormSubmitTrigger_(e) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { ok: false, error: '系統忙碌中' };
  try {
    if (!e || !e.response) return { ok: false, error: '無效的表單作答事件' };
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const tz = ss.getSpreadsheetTimeZone() || 'Asia/Taipei';
    const cfg = loadEmailReminderConfig_();
    const batch = (typeof readSysConfigJson_ === 'function')
      ? readSysConfigJson_(EMAIL_REMINDER_BATCH_KEY, null)
      : null;

    if (!batch || batch.status === 'completed') {
      return { ok: true, ignored: 'already_completed_or_missing' };
    }

    const itemResponses = e.response.getItemResponses();
    const byItemId = {};
    itemResponses.forEach(ir => {
      byItemId[String(ir.getItem().getId())] = ir.getResponse();
    });

    // 1. 驗證單次批次碼防重複提交
    const submittedToken = String(byItemId[batch.tokenItemId] || '').trim().toUpperCase();
    if (!submittedToken || submittedToken !== String(batch.batchToken || '').trim().toUpperCase()) {
      return { ok: true, ignored: 'token_mismatch' };
    }

    // 2. 取得勾選的活動索引（支援預選模式與超大批次排除模式）
    const dynMap = batch.dynamicItemMap || {};
    const selectedIdxSet = {};
    const excludedIdxSet = {};
    const isExcludeMode = !!batch.excludeMode;
    let adHocRaw = '';
    let renameRaw = '';
    const itemPatches = {};

    Object.keys(dynMap).forEach(itemId => {
      const meta = dynMap[itemId];
      const val = byItemId[itemId];
      if (!meta || val === undefined || val === null || val === '') return;

      if (meta.kind === 'selection' && Array.isArray(val)) {
        val.forEach(label => {
          const m = String(label || '').match(/^\[#(\d+)\]/);
          if (m) selectedIdxSet[Number(m[1]) - 1] = true;
        });
      } else if (meta.kind === 'exclude' && Array.isArray(val)) {
        val.forEach(label => {
          const m = String(label || '').match(/^\[#(\d+)\]/);
          if (m) excludedIdxSet[Number(m[1]) - 1] = true;
        });
      } else if (meta.kind === 'rename') {
        renameRaw = String(val || '').trim();
      } else if (meta.kind === 'adhoc') {
        adHocRaw = String(val || '').trim();
      } else if (meta.itemIdx !== undefined) {
        if (!itemPatches[meta.itemIdx]) itemPatches[meta.itemIdx] = {};
        if (meta.kind === 'disambiguate') {
          const txt = String(val || '').trim();
          const parts = txt.split('｜');
          itemPatches[meta.itemIdx].studentName = (parts.length > 1 ? parts[parts.length - 1] : txt).trim();
        } else if (meta.kind === 'serviceItem') {
          itemPatches[meta.itemIdx].serviceItem = String(val || '').trim();
        } else if (meta.kind === 'target') {
          itemPatches[meta.itemIdx].target = String(val || '').trim();
        } else if (meta.kind === 'counts') {
          const cnt = (typeof parseCalendarCountsFromText_ === 'function')
            ? parseCalendarCountsFromText_(String(val || ''))
            : { male: 0, female: 0, other: 0, hasExplicitCounts: false };
          if (cnt.hasExplicitCounts) {
            itemPatches[meta.itemIdx].male = cnt.male;
            itemPatches[meta.itemIdx].female = cnt.female;
            itemPatches[meta.itemIdx].other = cnt.other;
          }
        }
      }
    });

    const dd = (typeof getDropdownOptions === 'function') ? getDropdownOptions() : { service: [], target: [] };
    const renameOverrides = parseRenameOverrideLines_(renameRaw, dd);
    const finalRows = [];
    (batch.items || []).forEach((it, idx) => {
      if (isExcludeMode) {
        if (excludedIdxSet[idx]) return;
      } else {
        if (!selectedIdxSet[idx]) return;
      }
      const patch = itemPatches[idx] || {};
      const renamePatch = renameOverrides[idx] || {};
      finalRows.push(Object.assign({}, it, patch, renamePatch));
    });

    // 3. 解析底部臨時案件順手補登
    const adHocRows = parseAdHocQuickLines_(adHocRaw, batch.defaultEndDate || formatYmdSimple_(new Date(), tz), dd);
    adHocRows.forEach(r => finalRows.push(r));

    // 4. 寫入 📋列表（自動格式化＋依日期排序）
    if (finalRows.length > 0 && typeof importListCalendarEvents === 'function') {
      const impRes = importListCalendarEvents(finalRows);
      if (!impRes || !impRes.ok) {
        console.error('確認表單寫入列表失敗：', impRes && impRes.error);
      }
    }

    // 5. 標記已完成並清空確認表單待機
    batch.status = 'completed';
    batch.completedAt = Utilities.formatDate(new Date(), tz, 'yyyy/MM/dd HH:mm');
    batch.importedCount = finalRows.length;
    if (typeof writeSysConfigJson_ === 'function') {
      writeSysConfigJson_(EMAIL_REMINDER_BATCH_KEY, '📝待確認的 Email 日曆填報批次（已完成）', batch);
    }

    try {
      if (cfg.confirmFormId) {
        resetConfirmFormToIdle_(FormApp.openById(cfg.confirmFormId));
      }
    } catch (_) {}

    // 6. 寄送精簡完成回執信
    if (cfg.sendCompletionReceipt && cfg.email && finalRows.length > 0) {
      try {
        GmailApp.sendEmail(
          cfg.email,
          `已完成寫入 ${finalRows.length} 筆紀錄 — ${EMAIL_TOOL_NAME}`,
          `已成功寫入 ${finalRows.length} 筆紀錄至「📋列表」：${ss.getUrl()}`,
          {
            htmlBody: buildReceiptEmailHtml_(finalRows, cfg, ss.getUrl()),
            name: `${EMAIL_PLATFORM_BRAND}・${EMAIL_TOOL_NAME}`
          }
        );
      } catch (_) {}
    }

    return { ok: true, importedCount: finalRows.length };
  } catch (err) {
    console.error('onConfirmFormSubmitTrigger_ 失敗：', err);
    return { ok: false, error: err.message };
  } finally {
    lock.releaseLock();
  }
}


// ===== FILE: Notice.js =====
/**
 * 📢通知 工作表側邊欄、動態節次拖拉排課工作台、Google 日曆同步（Calendar v3）與 A4 通知單列印（v6.4）
 * - 動態偵測並支援擴充課表節次（早自修～第7節，並可自動／手動擴充第8～12節）
 * - 支援解析日曆活動格式「諮商室. #第幾節 年班級 姓名」（例：4. #七 302 陳小華）
 * - 徹底修復 Emoji 切字產生 ?／?? 與截斷問題（不再讀取工作表舊 LEFT/MID 公式欄）
 * - 將使用者調校後之版面與插圖參數設為預設樣式，每次拖曳／微調皆寫入 ⚙️系統設定
 */

var NOTICE_SHEET_NAME = '📢通知';
var NOTICE_LEGACY_PROPS_KEY = 'notice_studio_settings_v1';
var NOTICE_SYS_KEY_SETTINGS = 'notice_settings';
var NOTICE_SYS_KEY_META = 'notice_student_meta';
var NOTICE_SYS_KEY_SLOT_META = 'notice_slot_meta';
var NOTICE_SYS_KEY_GROUP = 'notice_group_entries';
var NOTICE_SYS_KEY_CLASS = 'notice_class_entries';
var NOTICE_SYS_KEY_EXTRA = 'notice_extra_entries';
var NOTICE_DEFAULT_ILLUSTRATION_URL = 'https://drive.google.com/file/d/15rL4K9ZAMJ80cw7t896t2P8ipqlM28ar/view?usp=drivesdk';
var NOTICE_LINE_SEED_FOLDER_ID = '1ON5XObLJ7uK5OFB0dn4OVPm05ZC965GM';
var NOTICE_DEFAULT_PERIODS = ['早自修', '1', '2', '3', '4', '午休', '5', '6', '7'];
var NOTICE_WEEKDAY_LABELS = ['一', '二', '三', '四', '五'];

// 使用者目前調校之預設樣式
var NOTICE_DEFAULT_LAYOUT = {
  titlePt: 15,
  bodyPt: 13.5,
  linePt: 28.5,
  counselorPt: 10,
  illusRightMm: 2.4,
  illusBottomMm: 0.2,
  illusSizeMm: 21.4,
  illusRotateDeg: 12.7,
  illusOpacity: 35
};

function sanitizeNoticeLayout_(raw) {
  var r = (raw && typeof raw === 'object') ? raw : {};
  var clamp = function (v, def, min, max) {
    var n = Number(v);
    if (isNaN(n)) return def;
    return Math.round(Math.min(max, Math.max(min, n)) * 10) / 10;
  };
  return {
    titlePt: clamp(r.titlePt, NOTICE_DEFAULT_LAYOUT.titlePt, 10, 22),
    bodyPt: clamp(r.bodyPt, NOTICE_DEFAULT_LAYOUT.bodyPt, 9, 18),
    linePt: clamp(r.linePt, NOTICE_DEFAULT_LAYOUT.linePt, 16, 40),
    counselorPt: clamp(r.counselorPt, NOTICE_DEFAULT_LAYOUT.counselorPt, 7.5, 15),
    illusRightMm: clamp(r.illusRightMm, NOTICE_DEFAULT_LAYOUT.illusRightMm, -2, 55),
    illusBottomMm: clamp(r.illusBottomMm, NOTICE_DEFAULT_LAYOUT.illusBottomMm, -2, 75),
    illusSizeMm: clamp(r.illusSizeMm, NOTICE_DEFAULT_LAYOUT.illusSizeMm, 7, 36),
    illusRotateDeg: clamp(r.illusRotateDeg, NOTICE_DEFAULT_LAYOUT.illusRotateDeg, -180, 180),
    illusOpacity: clamp(r.illusOpacity, NOTICE_DEFAULT_LAYOUT.illusOpacity, 10, 100)
  };
}

function extractNoticeDriveFileId_(url) {
  var s = String(url || '').trim();
  if (!s) return '';
  var m = s.match(/\/d\/([a-zA-Z0-9_-]{10,})/);
  if (m) return m[1];
  m = s.match(/[?&]id=([a-zA-Z0-9_-]{10,})/);
  if (m) return m[1];
  if (/^[a-zA-Z0-9_-]{20,}$/.test(s)) return s;
  return '';
}

function buildNoticeThumbUrl_(url) {
  var id = extractNoticeDriveFileId_(url);
  if (!id) return '';
  return 'https://drive.google.com/thumbnail?id=' + encodeURIComponent(id) + '&sz=w400';
}

function formatNoticeYmd_(val) {
  if (!val) return '';
  if (val instanceof Date && !isNaN(val.getTime())) {
    var y = val.getFullYear();
    var m = ('0' + (val.getMonth() + 1)).slice(-2);
    var d = ('0' + val.getDate()).slice(-2);
    return y + '-' + m + '-' + d;
  }
  var s = String(val).trim();
  if (/^\d{4}-\d{1,2}-\d{1,2}$/.test(s)) {
    var p = s.split('-');
    return p[0] + '-' + ('0' + p[1]).slice(-2) + '-' + ('0' + p[2]).slice(-2);
  }
  if (/^\d{4}\/\d{1,2}\/\d{1,2}$/.test(s)) {
    var p2 = s.split('/');
    return p2[0] + '-' + ('0' + p2[1]).slice(-2) + '-' + ('0' + p2[2]).slice(-2);
  }
  var dt = new Date(s);
  if (!isNaN(dt.getTime())) return formatNoticeYmd_(dt);
  return '';
}

function parseNoticeYmdToDate_(ymd) {
  var s = String(ymd || '').trim();
  var m = s.match(/^(\d{4})[-\/](\d{1,2})[-\/](\d{1,2})$/);
  if (!m) return null;
  return new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
}

function computeNextWeekDatesFromBase_(baseYmd) {
  var base = parseNoticeYmdToDate_(baseYmd) || new Date();
  var jsDay = base.getDay();
  var monBased = jsDay === 0 ? 7 : jsDay;
  var nextMon = new Date(base.getFullYear(), base.getMonth(), base.getDate() - monBased + 1 + 7);
  var out = [];
  for (var i = 0; i < 5; i++) {
    var d = new Date(nextMon.getFullYear(), nextMon.getMonth(), nextMon.getDate() + i);
    out.push({
      ymd: formatNoticeYmd_(d),
      month: d.getMonth() + 1,
      day: d.getDate(),
      weekday: NOTICE_WEEKDAY_LABELS[i]
    });
  }
  return out;
}

/**
 * 標準化比對字串：去除所有空白、全形轉半形常見遮罩字元（O / o / ○ / 〇 / Ｏ）
 */
function normalizeMatchKey_(str) {
  return String(str || '')
    .replace(/[\s\u3000\u00A0\u200B-\u200D\uFEFF]+/g, '')
    .replace(/[○〇Ｏo]/g, 'O')
    .toLowerCase();
}

/**
 * 將節次代號（早／午／一～十二／1～12）正規化為課表節次標籤
 */
function normalizeNoticePeriodToken_(token) {
  var t = String(token || '').replace(/第|節/g, '').trim();
  if (!t) return '';
  if (t === '早' || t === '早自修') return '早自修';
  if (t === '午' || t === '午休') return '午休';
  var zhMap = {
    '一': '1', '二': '2', '三': '3', '四': '4', '五': '5',
    '六': '6', '七': '7', '八': '8', '九': '9', '十': '10',
    '十一': '11', '十二': '12'
  };
  if (zhMap[t]) return zhMap[t];
  if (/^\d{1,2}$/.test(t)) return String(Number(t));
  return t;
}

function normalizeNoticeLocation_(val) {
  var s = String(val || '').trim();
  if (!s) return '';
  if (/^\d+$/.test(s)) return '諮商室 ' + s;
  return s;
}

/**
 * 🌟 解析結構化日曆活動格式：「地點. #第幾節 年班級 姓名」
 * 支援前綴 Emoji、完整地點名稱（如 輔導室.）或純數字室號（如 4. 自動轉為 諮商室 4）、座號選填
 * 虛構範例：
 *   "4. #七 302 陳小華" -> room: "諮商室 4"
 *   "輔導室. #三 105 林小美" -> room: "輔導室"
 *   "👶🏻 2. #早 508 王大明" -> room: "諮商室 2"
 */
function parseStructuredCounselingEvent_(rawTitle) {
  var raw = String(rawTitle || '').trim();
  if (!raw) return null;

  var re = /(?:^|\s)([^\s.．、#＃]{1,12})\s*[.．、]\s*[#＃]\s*(早自修|早|午休|午|十一|十二|[一二三四五六七八九十]|\d{1,2})節?\s+(\d{3,4})(?:[-#＃](\d{1,2}))?\s+(.+)$/;
  var m = raw.match(re);
  if (!m) return null;

  var room = normalizeNoticeLocation_(m[1]);
  var periodLabel = normalizeNoticePeriodToken_(m[2]);
  var classCode = String(m[3] || '').trim();
  var seat = m[4] ? String(Number(m[4])) : '';
  var name = String(m[5] || '').trim();

  var grade = '';
  var classNum = '';
  if (classCode.length === 3) {
    grade = classCode.slice(0, 1);
    classNum = String(Number(classCode.slice(1)));
  } else if (classCode.length === 4) {
    grade = String(Number(classCode.slice(0, 2)));
    classNum = String(Number(classCode.slice(2)));
  }

  return {
    matched: true,
    room: room,
    periodLabel: periodLabel,
    classCode: classCode,
    grade: grade,
    classNum: classNum,
    seat: seat,
    name: name,
    cleanStudentKey: classCode + name
  };
}

function isCorruptedNoticeMeta_(m) {
  if (!m || typeof m !== 'object') return false;
  var g = String(m.grade || '');
  var c = String(m.classNum || '');
  var n = String(m.name || '');
  if (g.indexOf('?') !== -1 || c.indexOf('?') !== -1 || n.indexOf('?') !== -1) return true;
  if (g.indexOf('\uFFFD') !== -1 || c.indexOf('\uFFFD') !== -1 || n.indexOf('\uFFFD') !== -1) return true;
  if (g && !/^\d{1,2}$/.test(g.trim())) return true;
  return false;
}

function parseNoticeStudentMeta_(displayText) {
  var raw = String(displayText || '').trim();
  if (!raw) return { grade: '', classNum: '', seat: '', name: '', room: '' };

  // 1. 優先偵測結構化活動格式「諮商室. #第幾節 年班級 姓名」
  var structured = parseStructuredCounselingEvent_(raw);
  if (structured) {
    return {
      grade: structured.grade,
      classNum: structured.classNum,
      seat: structured.seat,
      name: structured.name,
      room: structured.room
    };
  }

  // 2. 標準年班代號：302陳小華、101王O明、502-12林小美、302 陳小華
  var m = raw.match(/^(\d)(\d{2})(?:[-\s#＃](\d{1,2}))?\s*(.*)$/);
  if (m) {
    return {
      grade: m[1],
      classNum: String(Number(m[2])),
      seat: m[3] ? String(Number(m[3])) : '',
      name: (m[4] || '').trim(),
      room: ''
    };
  }

  // 3. 國高中四碼年班（例 1002陳小華）
  m = raw.match(/^(\d{2})(\d{2})(?:[-\s#＃](\d{1,2}))?\s+(.+)$/);
  if (m) {
    return {
      grade: String(Number(m[1])),
      classNum: String(Number(m[2])),
      seat: m[3] ? String(Number(m[3])) : '',
      name: (m[4] || '').trim(),
      room: ''
    };
  }

  // 4. 中文「3年2班 15號 陳小華」
  m = raw.match(/^(\d+)\s*年\s*(\d+)\s*班(?:\s*(\d+)\s*號)?\s*(.*)$/);
  if (m) {
    return {
      grade: m[1],
      classNum: m[2],
      seat: m[3] || '',
      name: (m[4] || '').trim(),
      room: ''
    };
  }

  // 5. 其他一般字串（完整保留 Emoji 與全部文字，絕不亂切）
  return { grade: '', classNum: '', seat: '', name: raw, room: '' };
}

/**
 * 動態偵測「📢通知」課表節次（讀取 G6:G25，並偵測「✅資料」第 8～10 節是否已設定時間）
 */
function resolveNoticePeriods_(noticeSheet, dataSheet) {
  var periods = [];
  if (noticeSheet) {
    var gVals = noticeSheet.getRange('G6:G25').getDisplayValues();
    for (var i = 0; i < gVals.length; i++) {
      var lbl = String(gVals[i][0] || '').trim();
      if (lbl) {
        periods.push(lbl);
      } else {
        // 遇到空白即停止（若前面不足 9 列則補回預設 9 節）
        if (i >= 9) break;
        periods.push(NOTICE_DEFAULT_PERIODS[i] || String(i));
      }
    }
  }
  if (periods.length < 9) {
    periods = NOTICE_DEFAULT_PERIODS.slice();
  }

  // 若「✅資料!A10:E21」已有設定第 8～10 節課堂時間，自動擴充對應節次
  try {
    if (dataSheet) {
      var tz = SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone() || 'Asia/Taipei';
      var a10e21Val = dataSheet.getRange('A10:E21').getValues();
      var a10e21Disp = dataSheet.getRange('A10:E21').getDisplayValues();
      for (var r = 9; r < a10e21Disp.length; r++) {
        var rowLbl = normalizeNoticePeriodToken_(a10e21Disp[r][0]);
        var sHm = (typeof formatTimeHm_ === 'function') ? formatTimeHm_(a10e21Val[r][3], a10e21Disp[r][3], tz) : String(a10e21Disp[r][3] || '').trim();
        var eHm = (typeof formatTimeHm_ === 'function') ? formatTimeHm_(a10e21Val[r][4], a10e21Disp[r][4], tz) : String(a10e21Disp[r][4] || '').trim();
        if (rowLbl && sHm && sHm !== '00:00' && eHm && eHm !== '00:00') {
          if (periods.indexOf(rowLbl) === -1) {
            periods.push(rowLbl);
          }
        }
      }
    }
  } catch (_) {}

  return periods;
}

/**
 * 讀取「✅資料!A26:G」完整學生清單（含學期標記、自動編號、學生代號、名稱轉換、導師）
 */
function readAllDataStudentsForNotice_(ss) {
  var list = [];
  try {
    var ds = ss.getSheetByName('✅資料');
    if (!ds || ds.getLastRow() < 26) return list;
    var vals = ds.getRange(26, 1, ds.getLastRow() - 25, 7).getDisplayValues();
    var seen = {};
    for (var i = 0; i < vals.length; i++) {
      var semTag = String(vals[i][0] || '').trim();
      var autoId = String(vals[i][3] || '').trim();
      var studentId = String(vals[i][4] || '').trim();
      var convertedName = String(vals[i][5] || '').trim();
      var teacher = String(vals[i][6] || '').trim();
      if (!studentId || seen[studentId]) continue;
      seen[studentId] = true;

      var parsedBest = parseNoticeStudentMeta_(convertedName || studentId);
      var parsedId = parseNoticeStudentMeta_(studentId);
      list.push({
        semesterTag: semTag,
        isThisSemester: semTag === '本學期',
        autoId: (autoId && autoId !== '未填學生資訊') ? autoId : '',
        studentId: studentId,
        convertedName: convertedName || studentId,
        teacher: teacher,
        grade: parsedBest.grade || parsedId.grade || '',
        classNum: parsedBest.classNum || parsedId.classNum || '',
        seat: parsedBest.seat || parsedId.seat || '',
        pureName: parsedBest.name || parsedId.name || studentId,
        pureNameFromId: parsedId.name || studentId
      });
    }
    // 本學期排前面，方便優先選擇
    list.sort(function (a, b) {
      if (a.isThisSemester !== b.isThisSemester) return a.isThisSemester ? -1 : 1;
      return 0;
    });
  } catch (_) {}
  return list;
}

/**
 * 判斷兩個姓名是否為「遮罩等價」（例：302陳O華 與 302陳小華，或 陳O華 與 陳小華）
 */
function isMaskedEquivalent_(aNorm, bNorm) {
  if (!aNorm || !bNorm || aNorm.length !== bNorm.length || aNorm.length < 2) return false;
  var hasMask = (aNorm.indexOf('o') !== -1 || bNorm.indexOf('o') !== -1 || aNorm.indexOf('*') !== -1 || bNorm.indexOf('*') !== -1);
  if (!hasMask) return false;
  var diff = 0;
  for (var i = 0; i < aNorm.length; i++) {
    var ca = aNorm[i], cb = bNorm[i];
    if (ca === cb) continue;
    if (ca === 'o' || cb === 'o' || ca === '*' || cb === '*') continue;
    diff++;
    if (diff > 0) return false;
  }
  return true;
}

/**
 * 讀取「⚙️系統設定」中 notice_student_meta 的「年班＋座號 → 學生代號」對照表（供日曆快記如 302-12 比對）
 */
function readNoticeSeatMap_(ss) {
  var map = {};
  try {
    if (typeof readSysConfigJson_ !== 'function') return map;
    var metaObj = readSysConfigJson_(NOTICE_SYS_KEY_META, null);
    if (!metaObj || typeof metaObj !== 'object') return map;
    Object.keys(metaObj).forEach(function (sid) {
      var m = metaObj[sid];
      if (!m || !m.seat) return;
      var seat = String(Number(m.seat));
      var g = String(m.grade || '').trim();
      var c = String(m.classNum || '').trim();
      if (!g || !c) {
        var parsed = parseNoticeStudentMeta_(sid);
        if (!g) g = parsed.grade;
        if (!c) c = parsed.classNum;
      }
      if (g && c && seat && seat !== 'NaN') {
        var key = g + '-' + String(Number(c)) + '-' + seat;
        if (!map[key]) map[key] = sid;
      }
    });
  } catch (_) {}
  return map;
}

/**
 * 將「302-12 / 302 12號 / 302#12」解析為年級、班級、座號
 */
function parseClassSeatQuery_(rawText) {
  var s = String(rawText || '').trim();
  var m = s.match(/(?:^|\s)(\d)(\d{2})\s*(?:[-#＃]|\s+)\s*(\d{1,2})\s*號?(?:\s|$)/);
  if (m) {
    return { grade: m[1], classNum: String(Number(m[2])), seat: String(Number(m[3])) };
  }
  m = s.match(/(?:^|\s)(\d{2})(\d{2})\s*(?:[-#＃]|\s+)\s*(\d{1,2})\s*號?(?:\s|$)/);
  if (m) {
    return { grade: String(Number(m[1])), classNum: String(Number(m[2])), seat: String(Number(m[3])) };
  }
  return null;
}

/**
 * 將「302陳同學 / 302 陳老師 / 302陳O / 302陳」解析為年級、班級、姓氏
 */
function parseClassSurnameQuery_(rawText) {
  var s = String(rawText || '').trim();
  var m = s.match(/(?:^|\s)(\d)(\d{2})\s*([\u4e00-\u9fff])\s*(?:同學|生|小朋友|○|〇|O|o|\*)?(?:\s|$)/);
  if (m) {
    return { grade: m[1], classNum: String(Number(m[2])), surname: m[3] };
  }
  m = s.match(/(?:^|\s)(\d{2})(\d{2})\s*([\u4e00-\u9fff])\s*(?:同學|生|小朋友|○|〇|O|o|\*)?(?:\s|$)/);
  if (m) {
    return { grade: String(Number(m[1])), classNum: String(Number(m[2])), surname: m[3] };
  }
  return null;
}

/**
 * 四層智慧學生比對（回傳詳細狀態，撞姓時絕不亂猜）：
 *  - status: 'matched' | 'ambiguous' | 'unmatched'
 *  - student: 命中之學生（僅 matched）
 *  - candidates: 候選學生清單（僅 ambiguous）
 */
function matchStudentInDataListDetailed_(queryText, dataStudents, seatMap) {
  var raw = String(queryText || '').trim();
  if (!raw || !dataStudents || !dataStudents.length) {
    return { status: 'unmatched', student: null, candidates: [] };
  }

  var structured = parseStructuredCounselingEvent_(raw);
  var candidates = [raw];
  if (structured) {
    if (structured.cleanStudentKey && candidates.indexOf(structured.cleanStudentKey) === -1) candidates.unshift(structured.cleanStudentKey);
    if (structured.name && candidates.indexOf(structured.name) === -1) candidates.push(structured.name);
  }
  var parsedMeta = parseNoticeStudentMeta_(structured ? structured.cleanStudentKey : raw);
  if (parsedMeta && parsedMeta.name && candidates.indexOf(parsedMeta.name) === -1) {
    candidates.push(parsedMeta.name);
  }
  var normCandidates = candidates.map(normalizeMatchKey_).filter(Boolean);
  if (!normCandidates.length) return { status: 'unmatched', student: null, candidates: [] };

  // 1. 完全等值比對（學生代號 / 名稱轉換 / 自動編號）
  for (var c = 0; c < normCandidates.length; c++) {
    var qn = normCandidates[c];
    for (var i = 0; i < dataStudents.length; i++) {
      var st = dataStudents[i];
      if (normalizeMatchKey_(st.studentId) === qn ||
          normalizeMatchKey_(st.convertedName) === qn ||
          (st.autoId && normalizeMatchKey_(st.autoId) === qn)) {
        return { status: 'matched', student: st, candidates: [] };
      }
    }
  }

  // 2. 遮罩等值比對（例：302陳小華 ↔ 302陳O華）
  var maskMatches = [];
  var seenMask = {};
  for (var c2 = 0; c2 < normCandidates.length; c2++) {
    var qn2 = normCandidates[c2];
    for (var i2 = 0; i2 < dataStudents.length; i2++) {
      var st2 = dataStudents[i2];
      if (seenMask[st2.studentId]) continue;
      if (isMaskedEquivalent_(normalizeMatchKey_(st2.studentId), qn2) ||
          isMaskedEquivalent_(normalizeMatchKey_(st2.convertedName), qn2)) {
        seenMask[st2.studentId] = true;
        maskMatches.push(st2);
      }
    }
  }
  if (maskMatches.length === 1) return { status: 'matched', student: maskMatches[0], candidates: [] };
  if (maskMatches.length > 1) return { status: 'ambiguous', student: null, candidates: maskMatches };

  // 3. 年班＋座號比對（例：302-12 / 302 12號）
  var seatQ = parseClassSeatQuery_(raw);
  if (seatQ) {
    var seatKey = seatQ.grade + '-' + seatQ.classNum + '-' + seatQ.seat;
    var mappedSid = seatMap && seatMap[seatKey];
    if (mappedSid) {
      var hitMapped = dataStudents.find(function (s) { return s.studentId === mappedSid; });
      if (hitMapped) return { status: 'matched', student: hitMapped, candidates: [] };
    }
    var seatMatches = dataStudents.filter(function (s) {
      return String(s.grade) === seatQ.grade &&
        String(s.classNum) === seatQ.classNum &&
        String(Number(s.seat)) === seatQ.seat;
    });
    if (seatMatches.length === 1) return { status: 'matched', student: seatMatches[0], candidates: [] };
    if (seatMatches.length > 1) return { status: 'ambiguous', student: null, candidates: seatMatches };
  }

  // 4. 年班＋姓氏／同學比對（例：302陳同學 / 302陳○）
  var surnameQ = parseClassSurnameQuery_(raw);
  if (surnameQ) {
    var classSameSurname = dataStudents.filter(function (s) {
      if (String(s.grade) !== surnameQ.grade || String(s.classNum) !== surnameQ.classNum) return false;
      var n1 = String(s.pureName || '').replace(/\s+/g, '');
      var n2 = String(s.pureNameFromId || '').replace(/\s+/g, '');
      return n1.charAt(0) === surnameQ.surname || n2.charAt(0) === surnameQ.surname;
    });
    var thisSemSurname = classSameSurname.filter(function (s) { return s.isThisSemester; });
    var poolSurname = thisSemSurname.length ? thisSemSurname : classSameSurname;
    if (poolSurname.length === 1) return { status: 'matched', student: poolSurname[0], candidates: [] };
    if (poolSurname.length > 1) return { status: 'ambiguous', student: null, candidates: poolSurname };
  }

  // 5. 純姓名完全比對或遮罩等值（如僅寫「陳小華」，且優先比對同年班／本學期）
  var pureNameQ = parsedMeta && parsedMeta.name ? normalizeMatchKey_(parsedMeta.name) : '';
  if (pureNameQ.length >= 2) {
    var nameMatches = dataStudents.filter(function (s) {
      var pn1 = normalizeMatchKey_(s.pureName);
      var pn2 = normalizeMatchKey_(s.pureNameFromId);
      return pn1 === pureNameQ || pn2 === pureNameQ ||
        isMaskedEquivalent_(pn1, pureNameQ) || isMaskedEquivalent_(pn2, pureNameQ);
    });
    if (nameMatches.length === 1) return { status: 'matched', student: nameMatches[0], candidates: [] };
    if (nameMatches.length > 1 && parsedMeta.grade && parsedMeta.classNum) {
      var byClass = nameMatches.filter(function (s) {
        return String(s.grade) === String(parsedMeta.grade) && String(s.classNum) === String(parsedMeta.classNum);
      });
      if (byClass.length === 1) return { status: 'matched', student: byClass[0], candidates: [] };
      if (byClass.length > 1) return { status: 'ambiguous', student: null, candidates: byClass };
    }
    if (nameMatches.length > 1) return { status: 'ambiguous', student: null, candidates: nameMatches };
  }

  // 6. 子字串包含比對（長的優先，避免 608 班誤中 608陳小華）
  var qNormFull = normCandidates[0];
  var sorted = dataStudents.slice().sort(function (a, b) {
    return normalizeMatchKey_(b.studentId).length - normalizeMatchKey_(a.studentId).length;
  });
  for (var j = 0; j < sorted.length; j++) {
    var s = sorted[j];
    var idNorm = normalizeMatchKey_(s.studentId);
    var convNorm = normalizeMatchKey_(s.convertedName);
    if (idNorm.length >= 3 && qNormFull.indexOf(idNorm) !== -1) return { status: 'matched', student: s, candidates: [] };
    if (convNorm.length >= 3 && qNormFull.indexOf(convNorm) !== -1) return { status: 'matched', student: s, candidates: [] };
  }
  return { status: 'unmatched', student: null, candidates: [] };
}

/**
 * 在「✅資料」學生清單中智慧比對（向下相容舊呼叫端）
 */
function matchStudentInDataList_(queryText, dataStudents, seatMap) {
  var res = matchStudentInDataListDetailed_(queryText, dataStudents, seatMap);
  return res.status === 'matched' ? res.student : null;
}

var NOTICE_DEFAULT_PERSON_TPL = {
  title: 'XX國小輔導室通知單',
  nameLabel: '姓名：',
  datePrefix: '請於',
  locPrefix: '到',
  roomPrefix: '諮商室',
  locSuffix: '報到',
  counselorLabel: '輔導老師：'
};

var NOTICE_DEFAULT_CLASS_TPL = {
  title: 'XX國小輔導室通知單',
  greetingLabel: '老師好：',
  datePrefix: '將於',
  periodSuffix: '於',
  origLabel: '原班',
  roomSuffix: '教室進行',
  bodyEnding: '班級輔導，敬請協助。',
  counselorLabel: '輔導老師：'
};

var NOTICE_DEFAULT_PERSON_STUBS = [
  { id: 'homeroom', label: '導師留存', enabled: true },
  { id: 'student', label: '學生留存', enabled: true },
  { id: 'subject', label: '科任老師留存', enabled: true },
  { id: 'office', label: '輔導室留存', enabled: true }
];

var NOTICE_DEFAULT_CLASS_STUBS = [
  { id: 'homeroom', label: '導師留存', enabled: true },
  { id: 'office', label: '輔導室留存', enabled: true },
  { id: 'student', label: '學生留存', enabled: false },
  { id: 'subject', label: '科任老師留存', enabled: false }
];

var NOTICE_DEFAULT_CATEGORIES = [
  {
    id: 'indiv',
    name: '個別輔導',
    templateType: 'person',
    multiMember: false,
    colorKey: 'yellow',
    enabled: true,
    locked: false,
    builtin: true,
    keywords: [],
    includeInPrint: true
  },
  {
    id: 'group',
    name: '小團體',
    templateType: 'person',
    multiMember: true,
    colorKey: 'pink',
    enabled: true,
    locked: false,
    builtin: true,
    keywords: ['團輔', '團體輔導', '小團體'],
    includeInPrint: true
  },
  {
    id: 'class',
    name: '班級輔導',
    templateType: 'class',
    multiMember: false,
    colorKey: 'blue',
    enabled: true,
    locked: false,
    builtin: true,
    keywords: ['班輔', '班級輔導', '入班輔導', '入班'],
    includeInPrint: true
  }
];

function sanitizeStubList_(arr, templateType) {
  var fallback = templateType === 'class' ? NOTICE_DEFAULT_CLASS_STUBS : NOTICE_DEFAULT_PERSON_STUBS;
  var src = Array.isArray(arr) && arr.length ? arr : fallback;
  var out = src.slice(0, 4).map(function (st, idx) {
    return {
      id: String((st && st.id) || ('stub_' + idx)),
      label: String((st && st.label) || '留存聯').trim() || '留存聯',
      enabled: !!(st && st.enabled)
    };
  });
  if (!out.some(function (x) { return x.enabled; })) out[0].enabled = true;
  return out;
}

function mergeNoticeCategories_(rawCats, legacyTemplates, legacyStubs, legacySchool, legacyIncludes) {
  var fallbackTitle = legacySchool ? (String(legacySchool).trim() + '輔導室通知單') : 'XX國小輔導室通知單';
  var lt = (legacyTemplates && typeof legacyTemplates === 'object') ? legacyTemplates : {};
  var ls = (legacyStubs && typeof legacyStubs === 'object') ? legacyStubs : {};
  var li = (legacyIncludes && typeof legacyIncludes === 'object') ? legacyIncludes : {};

  var srcList = Array.isArray(rawCats) && rawCats.length ? rawCats : NOTICE_DEFAULT_CATEGORIES;
  var out = [];
  var seen = {};

  srcList.forEach(function (c) {
    if (!c || typeof c !== 'object') return;
    var id = String(c.id || '').trim();
    if (!id || seen[id]) return;
    seen[id] = true;

    var isIndiv = id === 'indiv';
    var isBuiltin = isIndiv || id === 'group' || id === 'class';
    var tplType = c.templateType === 'class' ? 'class' : 'person';
    var baseTpl = tplType === 'class' ? NOTICE_DEFAULT_CLASS_TPL : NOTICE_DEFAULT_PERSON_TPL;
    var srcTpl = (c.template && typeof c.template === 'object') ? c.template : ((lt[id] && typeof lt[id] === 'object') ? lt[id] : {});
    var mergedTpl = Object.assign({}, baseTpl, srcTpl);
    if (!srcTpl.title && legacySchool) mergedTpl.title = fallbackTitle;
    if (tplType === 'class' && !srcTpl.bodyEnding && c.name && c.name !== '班級輔導') {
      mergedTpl.bodyEnding = String(c.name).trim() + '，敬請協助。';
    }

    var srcStubs = Array.isArray(c.stubs) && c.stubs.length ? c.stubs : (Array.isArray(ls[id]) ? ls[id] : null);
    var kws = Array.isArray(c.keywords)
      ? c.keywords.map(function (k) { return String(k || '').trim(); }).filter(Boolean)
      : [];

    var incPrint = c.includeInPrint !== undefined
      ? !!c.includeInPrint
      : (li[id] !== undefined ? !!li[id] : true);

    var defMembers = Array.isArray(c.defaultMembers)
      ? c.defaultMembers.map(function (m) {
          if (!m || typeof m !== 'object') return null;
          return {
            grade: String(m.grade || '').trim(),
            classNum: String(m.classNum || '').trim(),
            seat: String(m.seat || '').trim(),
            name: String(m.name || '').trim()
          };
        }).filter(function (m) { return m && (m.name || m.grade || m.classNum); })
      : [];

    out.push({
      id: id,
      name: String(c.name || (isIndiv ? '個別輔導' : '自訂類別')).trim() || '自訂類別',
      templateType: tplType,
      multiMember: tplType === 'person' ? !!c.multiMember : false,
      colorKey: String(c.colorKey || (id === 'group' ? 'pink' : (id === 'class' ? 'blue' : 'yellow'))),
      enabled: isIndiv ? true : (c.enabled !== false),
      locked: false,
      builtin: isBuiltin,
      keywords: kws,
      includeInPrint: incPrint,
      defaultRoom: c.defaultRoom !== undefined ? normalizeNoticeLocation_(c.defaultRoom) : '',
      counselorName: c.counselorName !== undefined ? String(c.counselorName || '').trim() : '',
      illustrationUrl: c.illustrationUrl !== undefined ? String(c.illustrationUrl || '').trim() : '',
      customBody: typeof c.customBody === 'string' ? c.customBody : '',
      customStyle: !!c.customStyle,
      fontFamily: c.fontFamily ? String(c.fontFamily) : '',
      titleWeight: c.titleWeight ? String(c.titleWeight) : '',
      layout: (c.layout && typeof c.layout === 'object') ? sanitizeNoticeLayout_(c.layout) : null,
      defaultMembers: defMembers,
      template: mergedTpl,
      stubs: sanitizeStubList_(srcStubs, tplType)
    });
  });

  // 確保內建三項皆存在（其中 indiv 恆開啟）
  NOTICE_DEFAULT_CATEGORIES.forEach(function (defCat) {
    if (!seen[defCat.id]) {
      var baseTpl = defCat.templateType === 'class' ? NOTICE_DEFAULT_CLASS_TPL : NOTICE_DEFAULT_PERSON_TPL;
      var mergedTpl = Object.assign({}, baseTpl, (lt[defCat.id] || {}));
      if (!mergedTpl.title && legacySchool) mergedTpl.title = fallbackTitle;
      out.push(Object.assign({}, defCat, {
        keywords: defCat.keywords.slice(),
        defaultRoom: '',
        counselorName: '',
        illustrationUrl: '',
        customBody: '',
        defaultMembers: [],
        template: mergedTpl,
        stubs: sanitizeStubList_(ls[defCat.id], defCat.templateType)
      }));
    }
  });

  // 確保 indiv 在第一位
  out.sort(function (a, b) {
    if (a.id === 'indiv') return -1;
    if (b.id === 'indiv') return 1;
    return 0;
  });
  return out;
}

function sanitizeDefaultTemplates_(rawDefTpls, fallback) {
  var fb = fallback || {};
  var raw = (rawDefTpls && typeof rawDefTpls === 'object') ? rawDefTpls : {};
  function normOne(typeKey, src) {
    var o = (src && typeof src === 'object') ? src : {};
    var isClass = typeKey === 'class';
    var fbTitle = fb.title || 'XX國小輔導室通知單';
    return {
      title: String(o.title !== undefined ? o.title : fbTitle).trim() || fbTitle,
      counselorName: String(o.counselorName !== undefined ? o.counselorName : (fb.counselorName || '')).trim(),
      defaultRoom: normalizeNoticeLocation_(o.defaultRoom !== undefined ? o.defaultRoom : (fb.defaultRoom || '')),
      illustrationUrl: String(o.illustrationUrl !== undefined ? o.illustrationUrl : (fb.illustrationUrl || '')).trim(),
      fontFamily: String(o.fontFamily || fb.fontFamily || 'LINE Seed TW').trim() || 'LINE Seed TW',
      titleWeight: String(o.titleWeight || fb.titleWeight || '700').trim() || '700',
      layout: sanitizeNoticeLayout_(o.layout || fb.layout),
      customBody: typeof o.customBody === 'string' ? o.customBody : '',
      stubs: sanitizeStubList_(o.stubs, isClass ? 'class' : 'person')
    };
  }
  return {
    person: normOne('person', raw.person),
    class: normOne('class', raw.class)
  };
}

function loadNoticeStoredState_() {
  var defaults = {
    schoolName: '',
    counselorName: '',
    defaultRoom: '諮商室 4',
    illustrationUrl: NOTICE_DEFAULT_ILLUSTRATION_URL,
    noticeCalendarId: '',
    fontFamily: 'LINE Seed TW',
    titleWeight: '700',
    bodyWeight: '400',
    printMode: 'together',
    shareTitle: true,
    layout: sanitizeNoticeLayout_(NOTICE_DEFAULT_LAYOUT)
  };

  var saved = (typeof readSysConfigJson_ === 'function')
    ? readSysConfigJson_(NOTICE_SYS_KEY_SETTINGS, null, NOTICE_LEGACY_PROPS_KEY)
    : null;
  var savedMeta = (typeof readSysConfigJson_ === 'function')
    ? readSysConfigJson_(NOTICE_SYS_KEY_META, null)
    : null;

  var s = (saved && typeof saved === 'object') ? saved : {};
  var metaMap = (savedMeta && typeof savedMeta === 'object')
    ? savedMeta
    : ((s.studentMetaMap && typeof s.studentMetaMap === 'object') ? s.studentMetaMap : {});

  var legacySchool = s.schoolName !== undefined ? String(s.schoolName) : defaults.schoolName;
  var categories = mergeNoticeCategories_(s.categories, s.templates, s.stubs, legacySchool, {
    indiv: s.includeIndiv !== undefined ? !!s.includeIndiv : true,
    group: s.includeGroup !== undefined ? !!s.includeGroup : true,
    class: s.includeClass !== undefined ? !!s.includeClass : true
  });

  var baseCounselor = s.counselorName !== undefined ? String(s.counselorName) : defaults.counselorName;
  var baseRoom = normalizeNoticeLocation_(s.defaultRoom !== undefined ? String(s.defaultRoom) : defaults.defaultRoom);
  var needIllusV3Migrate = Number(s.defaultIllusVersion || 0) < 3;
  var baseIllus = s.illustrationUrl !== undefined ? String(s.illustrationUrl) : defaults.illustrationUrl;
  if (needIllusV3Migrate) {
    baseIllus = NOTICE_DEFAULT_ILLUSTRATION_URL;
  }
  var baseFont = s.fontFamily || defaults.fontFamily;
  var baseWeight = String(s.titleWeight || defaults.titleWeight);
  var baseLayout = sanitizeNoticeLayout_(s.layout);
  var indivTitle = (categories[0] && categories[0].template && categories[0].template.title) || (legacySchool ? (legacySchool + '輔導室通知單') : 'XX國小輔導室通知單');

  var defaultTemplates = sanitizeDefaultTemplates_(s.defaultTemplates, {
    title: indivTitle,
    counselorName: baseCounselor,
    defaultRoom: baseRoom,
    illustrationUrl: baseIllus,
    fontFamily: baseFont,
    titleWeight: baseWeight,
    layout: baseLayout
  });
  if (needIllusV3Migrate) {
    defaultTemplates.person.illustrationUrl = NOTICE_DEFAULT_ILLUSTRATION_URL;
    defaultTemplates.class.illustrationUrl = NOTICE_DEFAULT_ILLUSTRATION_URL;
    for (var ci = 0; ci < categories.length; ci++) {
      if (categories[ci] && String(categories[ci].illustrationUrl || '').indexOf('1ENkCmEh_E5D1XqycrZSAKDvE6etZXYXP') !== -1) {
        categories[ci].illustrationUrl = '';
      }
    }
  }

  var loadedState = {
    schoolName: legacySchool,
    counselorName: baseCounselor,
    defaultRoom: baseRoom,
    illustrationUrl: baseIllus,
    noticeCalendarId: s.noticeCalendarId !== undefined ? String(s.noticeCalendarId) : defaults.noticeCalendarId,
    fontFamily: baseFont,
    titleWeight: baseWeight,
    bodyWeight: String(s.bodyWeight || defaults.bodyWeight),
    printMode: (s.printMode === 'separate') ? 'separate' : 'together',
    shareTitle: s.shareTitle !== undefined ? !!s.shareTitle : true,
    defaultTemplateType: (s.defaultTemplateType === 'class') ? 'class' : 'person',
    defaultTemplates: defaultTemplates,
    categories: categories,
    layout: baseLayout,
    studentMetaMap: metaMap,
    defaultIllusVersion: 3
  };

  if (saved && needIllusV3Migrate) {
    try { saveNoticeStoredState_(loadedState, false); } catch (_) {}
  }

  return loadedState;
}

function saveNoticeStoredState_(state, saveMeta) {
  var settingsOnly = {
    schoolName: state.schoolName,
    counselorName: state.counselorName,
    defaultRoom: state.defaultRoom,
    illustrationUrl: state.illustrationUrl,
    noticeCalendarId: state.noticeCalendarId || '',
    fontFamily: state.fontFamily,
    titleWeight: state.titleWeight,
    bodyWeight: state.bodyWeight,
    printMode: (state.printMode === 'separate') ? 'separate' : 'together',
    shareTitle: state.shareTitle !== false,
    defaultTemplateType: (state.defaultTemplateType === 'class') ? 'class' : 'person',
    defaultIllusVersion: 3,
    defaultTemplates: sanitizeDefaultTemplates_(state.defaultTemplates, {
      counselorName: state.counselorName,
      defaultRoom: state.defaultRoom,
      illustrationUrl: state.illustrationUrl,
      fontFamily: state.fontFamily,
      titleWeight: state.titleWeight,
      layout: state.layout
    }),
    categories: mergeNoticeCategories_(state.categories, null, null, '', null),
    layout: sanitizeNoticeLayout_(state.layout)
  };
  if (typeof writeSysConfigJson_ === 'function') {
    writeSysConfigJson_(NOTICE_SYS_KEY_SETTINGS, '📢通知單基本設定、字體、類別版型與留存聯設定', settingsOnly);
    if (saveMeta && state.studentMetaMap) {
      writeSysConfigJson_(NOTICE_SYS_KEY_META, '📢通知單學生班級座號與諮商室記憶', state.studentMetaMap);
    }
  }
}

function readNoticePeriodTimesMap_(dataSheet, tz) {
  var map = {};
  try {
    if (!dataSheet) return map;
    var vals = dataSheet.getRange('A10:E21').getValues();
    var disp = dataSheet.getRange('A10:E21').getDisplayValues();
    for (var i = 0; i < vals.length; i++) {
      var lbl = normalizeNoticePeriodToken_(disp[i][0]);
      if (!lbl) continue;
      var sHm = (typeof formatTimeHm_ === 'function') ? formatTimeHm_(vals[i][3], disp[i][3], tz) : String(disp[i][3] || '').trim();
      var eHm = (typeof formatTimeHm_ === 'function') ? formatTimeHm_(vals[i][4], disp[i][4], tz) : String(disp[i][4] || '').trim();
      if (sHm === '00:00' && eHm === '00:00') { sHm = ''; eHm = ''; }
      map[lbl] = { start: sHm || '', end: eHm || '', rowIndex: 10 + i };
    }
  } catch (_) {}
  return map;
}

/**
 * 透過 Calendar v3 Advanced Service 讀取日曆活動（完整保留 UTF-8 Emoji 不變問號）
 */
function fetchCalendarEventsUtf8_(calId, startDt, endDt) {
  var id = String(calId || '').trim();
  if (!id) throw new Error('請輸入日曆 ID');
  var apiId = id.toLowerCase() === 'primary' ? 'primary' : id;

  if (typeof Calendar !== 'undefined' && Calendar.Events && typeof Calendar.Events.list === 'function') {
    var calName = apiId;
    try {
      var meta = Calendar.Calendars.get(apiId);
      if (meta && meta.summary) calName = meta.summary;
    } catch (_) {}

    var allItems = [];
    var pageToken = null;
    do {
      var opts = {
        timeMin: startDt.toISOString(),
        timeMax: endDt.toISOString(),
        singleEvents: true,
        orderBy: 'startTime',
        maxResults: 250
      };
      if (pageToken) opts.pageToken = pageToken;
      var resp = Calendar.Events.list(apiId, opts);
      var evs = (resp && resp.items) || [];
      for (var i = 0; i < evs.length; i++) {
        var ev = evs[i];
        if (!ev || ev.status === 'cancelled') continue;
        var title = String(ev.summary || '').trim();
        if (!title) continue;
        var isAllDay = !!(ev.start && ev.start.date && !ev.start.dateTime);
        var startTime = isAllDay
          ? parseNoticeYmdToDate_(ev.start.date)
          : new Date(ev.start.dateTime);
        if (!startTime || isNaN(startTime.getTime())) continue;
        allItems.push({
          title: title,
          description: String(ev.description || ''),
          startTime: startTime,
          isAllDay: isAllDay
        });
      }
      pageToken = resp && resp.nextPageToken ? resp.nextPageToken : null;
    } while (pageToken);

    return { calendarName: calName, events: allItems };
  }

  var cal = apiId === 'primary' ? CalendarApp.getDefaultCalendar() : CalendarApp.getCalendarById(apiId);
  if (!cal) throw new Error('找不到日曆 ID「' + id + '」，請確認 ID 與共用權限。');
  var legacyEvs = cal.getEvents(startDt, endDt).map(function (ev) {
    return {
      title: String(ev.getTitle() || '').trim(),
      description: String(ev.getDescription() || ''),
      startTime: ev.getStartTime(),
      isAllDay: ev.isAllDayEvent()
    };
  }).filter(function (x) { return x.title !== ''; });
  return { calendarName: cal.getName(), events: legacyEvs };
}

function resolveNoticeNameByDisplayMode_(matchedStu, displayMode, fallbackName) {
  if (!matchedStu) return fallbackName || '';
  var dm = String(displayMode || '');
  if (dm.indexOf('名稱轉換') !== -1) {
    return matchedStu.pureName || matchedStu.convertedName || matchedStu.pureNameFromId || matchedStu.studentId || fallbackName || '';
  }
  if (dm.indexOf('自動編號') !== -1 || dm.indexOf('二專') !== -1) {
    return matchedStu.autoId || matchedStu.studentId || matchedStu.pureNameFromId || fallbackName || '';
  }
  return matchedStu.pureNameFromId || matchedStu.studentId || fallbackName || '';
}

function isKnownStudentDisplayName_(name, matchedStu) {
  if (!matchedStu) return false;
  var n = normalizeMatchKey_(name);
  if (!n) return true;
  var forms = [
    matchedStu.pureName,
    matchedStu.pureNameFromId,
    matchedStu.studentId,
    matchedStu.convertedName,
    matchedStu.autoId
  ];
  for (var i = 0; i < forms.length; i++) {
    var f = normalizeMatchKey_(forms[i]);
    if (f && (f === n || isMaskedEquivalent_(f, n))) return true;
  }
  return false;
}

/**
 * 讀取「📢通知」工作表與工作台所需全部資料（含動態節次、完整「✅資料」學生對應名單）
 */
function getNoticePageData() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(NOTICE_SHEET_NAME);
  var dataSheet = ss.getSheetByName('✅資料');
  var stored = loadNoticeStoredState_();

  if (!sheet) {
    return {
      ok: false,
      sheetExists: false,
      error: '找不到「' + NOTICE_SHEET_NAME + '」工作表。',
      settings: stored
    };
  }

  var e5Val = sheet.getRange('E5').getValue();
  var e7Val = String(sheet.getRange('E7').getDisplayValue() || '').trim();
  var todayDate = formatNoticeYmd_(e5Val) || formatNoticeYmd_(new Date());

  var displayModeOptions = ['👶🏻學生代號', '🔄️名稱轉換'];
  try {
    var dv = sheet.getRange('E7').getDataValidation();
    if (dv) {
      var ct = dv.getCriteriaType();
      var vals = dv.getCriteriaValues();
      if (ct === SpreadsheetApp.DataValidationCriteria.VALUE_IN_LIST && vals && vals[0] && vals[0].length) {
        displayModeOptions = vals[0].map(function (v) { return String(v).trim(); }).filter(Boolean);
      } else if (ct === SpreadsheetApp.DataValidationCriteria.VALUE_IN_RANGE && vals && vals[0]) {
        var rngVals = vals[0].getDisplayValues();
        var opts = [];
        for (var r = 0; r < rngVals.length; r++) {
          for (var c = 0; c < rngVals[r].length; c++) {
            var txt = String(rngVals[r][c] || '').trim();
            if (txt && opts.indexOf(txt) === -1) opts.push(txt);
          }
        }
        if (opts.length) displayModeOptions = opts;
      }
    }
  } catch (e) {}
  if (!e7Val && displayModeOptions.length) e7Val = displayModeOptions[0];

  var h4l4 = sheet.getRange('H4:L4').getValues()[0];
  var weekDates = [];
  var validWeekDates = true;
  for (var dIdx = 0; dIdx < 5; dIdx++) {
    var ymd = formatNoticeYmd_(h4l4[dIdx]);
    if (!ymd) { validWeekDates = false; break; }
    var dtObj = parseNoticeYmdToDate_(ymd);
    weekDates.push({
      ymd: ymd,
      month: dtObj ? (dtObj.getMonth() + 1) : '',
      day: dtObj ? dtObj.getDate() : '',
      weekday: NOTICE_WEEKDAY_LABELS[dIdx]
    });
  }
  if (!validWeekDates || weekDates.length !== 5) {
    weekDates = computeNextWeekDatesFromBase_(todayDate);
  }

  // 🌟 動態讀取節次列與課表格子
  var periods = resolveNoticePeriods_(sheet, dataSheet);
  var periodCount = periods.length;
  var gridVals = sheet.getRange(6, 8, periodCount, 5).getDisplayValues();
  var grid = [];
  var scheduledCount = 0;
  var seenKeys = {};
  for (var rIdx = 0; rIdx < periodCount; rIdx++) {
    var rowArr = [];
    for (var cIdx = 0; cIdx < 5; cIdx++) {
      var v = String(gridVals[rIdx][cIdx] || '').trim();
      rowArr.push(v);
      if (v) {
        scheduledCount++;
        seenKeys[v] = true;
      }
    }
    grid.push(rowArr);
  }

  var maxRow = Math.max(sheet.getLastRow(), 10);
  var pool = [];
  if (maxRow >= 10) {
    var poolVals = sheet.getRange(10, 5, Math.min(maxRow - 9, 120), 1).getDisplayValues();
    for (var i = 0; i < poolVals.length; i++) {
      var st = String(poolVals[i][0] || '').trim();
      if (st && pool.indexOf(st) === -1) {
        pool.push(st);
        seenKeys[st] = true;
      }
    }
  }

  // 🌟 讀取「✅資料」完整學生名單（含自動編號 / 學生代號 / 名稱轉換）
  var allDataStudents = readAllDataStudentsForNotice_(ss);
  var thisSemesterStudents = allDataStudents.filter(function (s) { return s.isThisSemester; });

  // 僅從工作表 Q / V 欄讀取座號與諮商室（絕不讀 N:P 舊 LEFT/MID 公式欄，徹底杜絕 ?／?? 亂碼與截斷）
  var sheetSeatRoomMap = {};
  try {
    var dVals = sheet.getRange('D5:D60').getDisplayValues();
    var qvVals = sheet.getRange('Q5:V60').getDisplayValues();
    for (var k = 0; k < dVals.length; k++) {
      var keyName = String(dVals[k][0] || '').trim();
      if (!keyName) continue;
      sheetSeatRoomMap[keyName] = {
        seat: String(qvVals[k][0] || '').trim(),
        room: String(qvVals[k][5] || '').trim()
      };
    }
  } catch (e) {}

  var mergedMeta = {};
  var storedMeta = stored.studentMetaMap || {};
  var healedAny = false;

  Object.keys(storedMeta).forEach(function (k) {
    var m = storedMeta[k];
    if (isCorruptedNoticeMeta_(m)) {
      var fixed = parseNoticeStudentMeta_(k);
      fixed.seat = (m && m.seat && String(m.seat).indexOf('?') === -1) ? String(m.seat) : fixed.seat;
      fixed.room = fixed.room || ((m && m.room && String(m.room).indexOf('?') === -1) ? String(m.room) : '');
      mergedMeta[k] = fixed;
      healedAny = true;
    } else {
      mergedMeta[k] = Object.assign({}, m);
    }
  });

  Object.keys(seenKeys).forEach(function (key) {
    var auto = parseNoticeStudentMeta_(key);
    var fromSheet = sheetSeatRoomMap[key] || {};
    var fromStore = mergedMeta[key] || {};
    var useStore = !isCorruptedNoticeMeta_(fromStore);
    var matchedStu = matchStudentInDataList_(key, allDataStudents);
    var modeResolvedName = resolveNoticeNameByDisplayMode_(matchedStu, e7Val, auto.name);
    var storeName = (useStore && fromStore.name) ? String(fromStore.name).trim() : '';
    var finalName = (!storeName || (matchedStu && isKnownStudentDisplayName_(storeName, matchedStu)))
      ? (modeResolvedName || storeName || auto.name)
      : storeName;

    mergedMeta[key] = {
      grade: (useStore && fromStore.grade) ? String(fromStore.grade) : ((matchedStu && matchedStu.grade) || auto.grade),
      classNum: (useStore && fromStore.classNum) ? String(fromStore.classNum) : ((matchedStu && matchedStu.classNum) || auto.classNum),
      seat: (useStore && fromStore.seat) ? String(fromStore.seat) : (fromSheet.seat || (matchedStu && matchedStu.seat) || auto.seat),
      name: finalName,
      room: (useStore && fromStore.room) ? String(fromStore.room) : (auto.room || fromSheet.room || ''),
      canonicalId: (matchedStu && matchedStu.studentId) || (fromStore && fromStore.canonicalId) || ''
    };
  });

  // 若修復了先前舊公式造成的 ? 亂碼，順便寫回「⚙️系統設定」
  if (healedAny) {
    stored.studentMetaMap = mergedMeta;
    try { saveNoticeStoredState_(stored, true); } catch (_) {}
  }

  var tz = ss.getSpreadsheetTimeZone() || 'Asia/Taipei';
  var periodTimes = readNoticePeriodTimesMap_(dataSheet, tz);
  var slotMetaMap = (typeof readSysConfigJson_ === 'function') ? readSysConfigJson_(NOTICE_SYS_KEY_SLOT_META, {}) : {};
    var extraEntriesMap = (typeof readSysConfigJson_ === 'function') ? readSysConfigJson_(NOTICE_SYS_KEY_EXTRA, null) : null;
  if (!slotMetaMap || typeof slotMetaMap !== 'object' || Array.isArray(slotMetaMap)) slotMetaMap = {};
  if (!extraEntriesMap || typeof extraEntriesMap !== 'object' || Array.isArray(extraEntriesMap)) {
    var legacyGrp = (typeof readSysConfigJson_ === 'function') ? readSysConfigJson_(NOTICE_SYS_KEY_GROUP, []) : [];
    var legacyCls = (typeof readSysConfigJson_ === 'function') ? readSysConfigJson_(NOTICE_SYS_KEY_CLASS, []) : [];
    extraEntriesMap = {
      group: Array.isArray(legacyGrp) ? legacyGrp : [],
      class: Array.isArray(legacyCls) ? legacyCls : []
    };
  }
  if (allDataStudents && allDataStudents.length) {
    Object.keys(slotMetaMap).forEach(function (sk) {
      var sm = slotMetaMap[sk];
      if (sm && Array.isArray(sm.members)) {
        sm.members.forEach(function (mb) {
          if (!mb) return;
          var qStr = mb.canonicalId || ((mb.grade && mb.classNum && mb.name) ? (mb.grade + ('0' + mb.classNum).slice(-2) + mb.name) : mb.name);
          var hitM = matchStudentInDataList_(qStr, allDataStudents) || matchStudentInDataList_(mb.name, allDataStudents);
          if (hitM && (!mb.name || isKnownStudentDisplayName_(mb.name, hitM))) {
            mb.name = resolveNoticeNameByDisplayMode_(hitM, e7Val, mb.name);
            mb.canonicalId = hitM.studentId || mb.canonicalId || '';
          }
        });
      }
    });
    Object.keys(extraEntriesMap).forEach(function (cid) {
      var arr = extraEntriesMap[cid];
      if (!Array.isArray(arr)) return;
      arr.forEach(function (entry) {
        if (entry && Array.isArray(entry.members)) {
          entry.members.forEach(function (mb) {
            if (!mb) return;
            var qStr2 = mb.canonicalId || ((mb.grade && mb.classNum && mb.name) ? (mb.grade + ('0' + mb.classNum).slice(-2) + mb.name) : mb.name);
            var hitE = matchStudentInDataList_(qStr2, allDataStudents) || matchStudentInDataList_(mb.name, allDataStudents);
            if (hitE && (!mb.name || isKnownStudentDisplayName_(mb.name, hitE))) {
              mb.name = resolveNoticeNameByDisplayMode_(hitE, e7Val, mb.name);
              mb.canonicalId = hitE.studentId || mb.canonicalId || '';
            }
          });
        }
      });
    });
  }

  return {
    ok: true,
    sheetExists: true,
    sheetVisible: !sheet.isSheetHidden(),
    todayDate: todayDate,
    targetWeekDate: (weekDates && weekDates[0] && weekDates[0].ymd) || todayDate,
    displayMode: e7Val,
    displayModeOptions: displayModeOptions,
    weekDates: weekDates,
    periods: periods,
    periodTimes: periodTimes,
    grid: grid,
    slotMetaMap: slotMetaMap,
    pool: pool,
    extraEntriesMap: extraEntriesMap,
    allDataStudents: allDataStudents,
    thisSemesterStudents: thisSemesterStudents,
    studentMetaMap: mergedMeta,
    scheduledCount: scheduledCount,
    settings: {
      schoolName: stored.schoolName,
      counselorName: stored.counselorName,
      defaultRoom: stored.defaultRoom,
      illustrationUrl: stored.illustrationUrl,
      illustrationThumbUrl: buildNoticeThumbUrl_(stored.illustrationUrl),
      noticeCalendarId: stored.noticeCalendarId || '',
      fontFamily: stored.fontFamily,
      titleWeight: stored.titleWeight,
      bodyWeight: stored.bodyWeight,
      printMode: stored.printMode || 'together',
      shareTitle: stored.shareTitle !== false,
      defaultTemplateType: stored.defaultTemplateType === 'class' ? 'class' : 'person',
      defaultTemplates: stored.defaultTemplates,
      categories: stored.categories,
      layout: stored.layout
    }
  };
}

function saveNoticeSettings(payload) {
  var p = payload || {};
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(NOTICE_SHEET_NAME);
  if (!sheet) return { ok: false, error: '找不到「' + NOTICE_SHEET_NAME + '」工作表。' };

  // 🌟 若前端傳入「通知單週間日期（targetWeekDate）」，自動往前推 7 天寫入 E5，維持工作表原本公式不變！
  if (p.targetWeekDate) {
    var tw = parseNoticeYmdToDate_(p.targetWeekDate);
    if (tw) {
      var prevWeekDate = new Date(tw.getFullYear(), tw.getMonth(), tw.getDate() - 7);
      sheet.getRange('E5').setValue(prevWeekDate);
    }
  } else if (p.todayDate) {
    var dt = parseNoticeYmdToDate_(p.todayDate);
    if (dt) sheet.getRange('E5').setValue(dt);
  }
  var stored = loadNoticeStoredState_();
  var metaSyncedByMode = false;
  if (p.displayMode) {
    var newModeStr = String(p.displayMode);
    sheet.getRange('E7').setValue(newModeStr);
    try {
      var syncStudents = readAllDataStudentsForNotice_(ss);
      if (syncStudents && syncStudents.length) {
        var metaMap = stored.studentMetaMap || {};
        Object.keys(metaMap).forEach(function (k) {
          var m = metaMap[k];
          if (!m || typeof m !== 'object') return;
          var hit = (m.canonicalId && matchStudentInDataList_(m.canonicalId, syncStudents)) || matchStudentInDataList_(k, syncStudents) || matchStudentInDataList_(m.name, syncStudents);
          if (!hit) return;
          if (!m.name || isKnownStudentDisplayName_(m.name, hit)) {
            m.name = resolveNoticeNameByDisplayMode_(hit, newModeStr, m.name);
            m.canonicalId = hit.studentId || m.canonicalId || '';
            metaSyncedByMode = true;
          }
        });
        stored.studentMetaMap = metaMap;

        if (typeof readSysConfigJson_ === 'function' && typeof writeSysConfigJson_ === 'function') {
          var curSlotMeta = readSysConfigJson_(NOTICE_SYS_KEY_SLOT_META, {});
          var slotChanged = false;
          if (curSlotMeta && typeof curSlotMeta === 'object' && !Array.isArray(curSlotMeta)) {
            Object.keys(curSlotMeta).forEach(function (sk) {
              var sm = curSlotMeta[sk];
              if (sm && Array.isArray(sm.members)) {
                sm.members.forEach(function (mb) {
                  if (!mb) return;
                  var qStr = mb.canonicalId || ((mb.grade && mb.classNum && mb.name) ? (mb.grade + ('0' + mb.classNum).slice(-2) + mb.name) : mb.name);
                  var hitM = matchStudentInDataList_(qStr, syncStudents) || matchStudentInDataList_(mb.name, syncStudents);
                  if (hitM && (!mb.name || isKnownStudentDisplayName_(mb.name, hitM))) {
                    mb.name = resolveNoticeNameByDisplayMode_(hitM, newModeStr, mb.name);
                    mb.canonicalId = hitM.studentId || mb.canonicalId || '';
                    slotChanged = true;
                  }
                });
              }
            });
            if (slotChanged) writeSysConfigJson_(NOTICE_SYS_KEY_SLOT_META, '📢通知單課表方塊類別與明細', curSlotMeta);
          }

          var curExtra = readSysConfigJson_(NOTICE_SYS_KEY_EXTRA, null);
          var extraChanged = false;
          if (curExtra && typeof curExtra === 'object' && !Array.isArray(curExtra)) {
            Object.keys(curExtra).forEach(function (cid) {
              var arr = curExtra[cid];
              if (!Array.isArray(arr)) return;
              arr.forEach(function (entry) {
                if (entry && Array.isArray(entry.members)) {
                  entry.members.forEach(function (mb) {
                    if (!mb) return;
                    var qStr2 = mb.canonicalId || ((mb.grade && mb.classNum && mb.name) ? (mb.grade + ('0' + mb.classNum).slice(-2) + mb.name) : mb.name);
                    var hitE = matchStudentInDataList_(qStr2, syncStudents) || matchStudentInDataList_(mb.name, syncStudents);
                    if (hitE && (!mb.name || isKnownStudentDisplayName_(mb.name, hitE))) {
                      mb.name = resolveNoticeNameByDisplayMode_(hitE, newModeStr, mb.name);
                      mb.canonicalId = hitE.studentId || mb.canonicalId || '';
                      extraChanged = true;
                    }
                  });
                }
              });
            });
            if (extraChanged) writeSysConfigJson_(NOTICE_SYS_KEY_EXTRA, '📢通知單各類別獨立新增清單', curExtra);
          }
        }
      }
    } catch (_) {}
  }

  if (p.schoolName !== undefined) stored.schoolName = String(p.schoolName).trim();
  if (p.counselorName !== undefined) stored.counselorName = String(p.counselorName).trim();
  if (p.defaultRoom !== undefined) stored.defaultRoom = String(p.defaultRoom).trim();
  if (p.illustrationUrl !== undefined) stored.illustrationUrl = String(p.illustrationUrl).trim();
  if (p.noticeCalendarId !== undefined) stored.noticeCalendarId = String(p.noticeCalendarId).trim();
  if (p.fontFamily !== undefined) stored.fontFamily = String(p.fontFamily).trim() || 'LINE Seed TW';
  if (p.titleWeight !== undefined) stored.titleWeight = String(p.titleWeight).trim() || '700';
  if (p.bodyWeight !== undefined) stored.bodyWeight = String(p.bodyWeight).trim() || '400';
  if (p.shareTitle !== undefined) stored.shareTitle = !!p.shareTitle;
  if (p.defaultTemplateType !== undefined) stored.defaultTemplateType = (p.defaultTemplateType === 'class') ? 'class' : 'person';
  if (p.defaultTemplates && typeof p.defaultTemplates === 'object') {
    stored.defaultTemplates = sanitizeDefaultTemplates_(p.defaultTemplates, stored);
  }
  if (Array.isArray(p.categories)) stored.categories = mergeNoticeCategories_(p.categories, null, null, '', null);
  if (p.layout && typeof p.layout === 'object') stored.layout = sanitizeNoticeLayout_(p.layout);

  saveNoticeStoredState_(stored, metaSyncedByMode);
  SpreadsheetApp.flush();

  try {
    PropertiesService.getDocumentProperties().setProperty('rev_notice', String(Date.now()));
  } catch (e) {}

  return getNoticePageData();
}

function saveNoticeSchedule(payload) {
  var p = payload || {};
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(NOTICE_SHEET_NAME);
  if (!sheet) return { ok: false, error: '找不到「' + NOTICE_SHEET_NAME + '」工作表。' };

  var dataSheet = ss.getSheetByName('✅資料');
  var currentPeriods = resolveNoticePeriods_(sheet, dataSheet);
  var targetPeriods = (Array.isArray(p.periods) && p.periods.length >= 1)
    ? p.periods.map(function (x) { return String(x || '').trim(); }).filter(Boolean)
    : currentPeriods;

  // 若節次列數有增減，同步更新「📢通知」G6:G 與清除多餘尾列
  if (Array.isArray(p.periods) && targetPeriods.length >= 1) {
    var pOut = targetPeriods.map(function (lbl) {
      return [/^\d+$/.test(lbl) ? Number(lbl) : lbl];
    });
    sheet.getRange(6, 7, pOut.length, 1).setValues(pOut);
    if (currentPeriods.length > targetPeriods.length) {
      var diff = currentPeriods.length - targetPeriods.length;
      sheet.getRange(6 + targetPeriods.length, 7, diff, 6).clearContent();
      // 若移除的是第 8 節以上之擴充節次，同步清除「✅資料」對應列時間以免重新開啟時自動復原
      if (dataSheet) {
        try {
          var dispPeriods = dataSheet.getRange('A10:A21').getDisplayValues();
          for (var rmIdx = targetPeriods.length; rmIdx < currentPeriods.length; rmIdx++) {
            var rmLbl = normalizeNoticePeriodToken_(currentPeriods[rmIdx]);
            if (!rmLbl || !/^\d+$/.test(rmLbl) || Number(rmLbl) < 8) continue;
            for (var dr = 0; dr < dispPeriods.length; dr++) {
              if (normalizeNoticePeriodToken_(dispPeriods[dr][0]) === rmLbl) {
                dataSheet.getRange(10 + dr, 4, 1, 2).clearContent();
                break;
              }
            }
          }
        } catch (_) {}
      }
    }
  }

  var grid = Array.isArray(p.grid) ? p.grid : null;
  var scheduledCount = 0;

  if (grid && grid.length > 0) {
    var rowCount = grid.length;
    var cleanGrid = [];
    for (var r = 0; r < rowCount; r++) {
      var row = Array.isArray(grid[r]) ? grid[r] : [];
      var outRow = [];
      for (var c = 0; c < 5; c++) {
        var val = String(row[c] || '').trim();
        outRow.push(val);
        if (val) scheduledCount++;
      }
      cleanGrid.push(outRow);
    }
    sheet.getRange(6, 8, rowCount, 5).setValues(cleanGrid);
  }

  var stored = loadNoticeStoredState_();
  var metaChanged = false;
  if (p.studentMetaMap && typeof p.studentMetaMap === 'object') {
    var merged = Object.assign({}, stored.studentMetaMap || {});
    Object.keys(p.studentMetaMap).forEach(function (k) {
      var m = p.studentMetaMap[k];
      if (!m || typeof m !== 'object') return;
      merged[k] = {
        grade: String(m.grade || '').trim(),
        classNum: String(m.classNum || '').trim(),
        seat: String(m.seat || '').trim(),
        name: String(m.name || '').trim(),
        room: String(m.room || '').trim(),
        canonicalId: String(m.canonicalId || '').trim()
      };
    });
    stored.studentMetaMap = merged;
    metaChanged = true;
  }

  if (p.settings && typeof p.settings === 'object') {
    var st = p.settings;
    if (st.schoolName !== undefined) stored.schoolName = String(st.schoolName).trim();
    if (st.counselorName !== undefined) stored.counselorName = String(st.counselorName).trim();
    if (st.defaultRoom !== undefined) stored.defaultRoom = String(st.defaultRoom).trim();
    if (st.illustrationUrl !== undefined) stored.illustrationUrl = String(st.illustrationUrl).trim();
    if (st.noticeCalendarId !== undefined) stored.noticeCalendarId = String(st.noticeCalendarId).trim();
    if (st.fontFamily !== undefined) stored.fontFamily = String(st.fontFamily).trim() || 'LINE Seed TW';
    if (st.titleWeight !== undefined) stored.titleWeight = String(st.titleWeight).trim() || '700';
    if (st.bodyWeight !== undefined) stored.bodyWeight = String(st.bodyWeight).trim() || '400';
    if (st.printMode !== undefined) stored.printMode = (st.printMode === 'separate') ? 'separate' : 'together';
    if (st.shareTitle !== undefined) stored.shareTitle = !!st.shareTitle;
    if (st.defaultTemplateType !== undefined) stored.defaultTemplateType = (st.defaultTemplateType === 'class') ? 'class' : 'person';
    if (st.defaultTemplates && typeof st.defaultTemplates === 'object') {
      stored.defaultTemplates = sanitizeDefaultTemplates_(st.defaultTemplates, stored);
    }
    if (Array.isArray(st.categories)) stored.categories = mergeNoticeCategories_(st.categories, null, null, '', null);
    if (st.layout && typeof st.layout === 'object') stored.layout = sanitizeNoticeLayout_(st.layout);
  }
  saveNoticeStoredState_(stored, metaChanged);

  if (p.slotMetaMap && typeof p.slotMetaMap === 'object' && typeof writeSysConfigJson_ === 'function') {
    writeSysConfigJson_(NOTICE_SYS_KEY_SLOT_META, '📢通知單課表方塊類別與明細', p.slotMetaMap);
  }
  if (p.extraEntriesMap && typeof p.extraEntriesMap === 'object' && typeof writeSysConfigJson_ === 'function') {
    writeSysConfigJson_(NOTICE_SYS_KEY_EXTRA, '📢通知單各類別獨立新增清單', p.extraEntriesMap);
  }

  SpreadsheetApp.flush();
  if (grid && grid.length > 0) {
    try {
      var dRange = sheet.getRange('D5:D54').getDisplayValues();
      var qOut = [];
      var vOut = [];
      var metaMap = stored.studentMetaMap || {};
      for (var i = 0; i < dRange.length; i++) {
        var key = String(dRange[i][0] || '').trim();
        if (key && metaMap[key]) {
          qOut.push([metaMap[key].seat || '']);
          vOut.push([metaMap[key].room || stored.defaultRoom || '']);
        } else {
          qOut.push(['']);
          vOut.push(['']);
        }
      }
      sheet.getRange('Q5:Q54').setValues(qOut);
      sheet.getRange('V5:V54').setValues(vOut);
    } catch (e) {}
  }

  try {
    PropertiesService.getDocumentProperties().setProperty('rev_notice', String(Date.now()));
  } catch (e) {}

  return {
    ok: true,
    scheduledCount: scheduledCount,
    illustrationThumbUrl: buildNoticeThumbUrl_(stored.illustrationUrl),
    layout: stored.layout
  };
}

/**
 * 🌟 從 Google 日曆同步下週活動到「📢通知」排課課表
 * - 完整支援「諮商室. #第幾節 年班級 姓名」格式自動抓取（含節次自動對位與諮商室自動填入）
 * - 自動略過「日曆同步設定」中的忽略關鍵字（如晨會、休假）
 * - 支援動態節次（若活動寫 #八 且課表僅到第 7 節，自動擴充節次列！）
 */
function syncNoticeFromCalendar(calendarIdInput) {
  try {
    var calId = String(calendarIdInput || '').trim();
    if (!calId) return { ok: false, error: '請先輸入要同步的 Google 日曆 ID（主日曆可輸入 primary）' };

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var noticeSheet = ss.getSheetByName(NOTICE_SHEET_NAME);
    if (!noticeSheet) return { ok: false, error: '找不到「' + NOTICE_SHEET_NAME + '」工作表。' };

    var stored = loadNoticeStoredState_();
    stored.noticeCalendarId = calId;
    saveNoticeStoredState_(stored, false);

    var pageData = getNoticePageData();
    var weekDates = pageData.weekDates || [];
    if (weekDates.length !== 5) {
      return { ok: false, error: '無法取得下週一～五日期，請先設定今天日期。' };
    }

    var startDt = parseNoticeYmdToDate_(weekDates[0].ymd);
    var endDt = parseNoticeYmdToDate_(weekDates[4].ymd);
    endDt.setHours(23, 59, 59, 999);

    var fetched = fetchCalendarEventsUtf8_(calId, startDt, endDt);
    var events = fetched.events || [];

    // 讀取「✅資料」課堂時間（支援早自修～第 10 節）
    var defaultStartsMin = [470, 520, 570, 620, 670, 750, 800, 850, 910, 960, 1010, 1060];
    var defaultEndsMin = [515, 560, 610, 660, 710, 790, 840, 890, 950, 1000, 1050, 1100];
    var periods = (pageData.periods || NOTICE_DEFAULT_PERIODS).slice();
    var grid = (pageData.grid || []).map(function (row) { return row.slice(); });
    while (grid.length < periods.length) grid.push(['', '', '', '', '']);

    var periodWindows = [];
    for (var p = 0; p < 12; p++) {
      periodWindows.push({ startMin: defaultStartsMin[p], endMin: defaultEndsMin[p] });
    }
    try {
      var dataSheet = ss.getSheetByName('✅資料');
      if (dataSheet) {
        var tz = ss.getSpreadsheetTimeZone() || 'Asia/Taipei';
        var tVals = dataSheet.getRange('D10:E21').getValues();
        var tDisp = dataSheet.getRange('D10:E21').getDisplayValues();
        for (var pi = 0; pi < tVals.length; pi++) {
          var sHm = (typeof formatTimeHm_ === 'function') ? formatTimeHm_(tVals[pi][0], tDisp[pi][0], tz) : '';
          var eHm = (typeof formatTimeHm_ === 'function') ? formatTimeHm_(tVals[pi][1], tDisp[pi][1], tz) : '';
          var sm = sHm.match(/^(\d{2}):(\d{2})$/);
          var em = eHm.match(/^(\d{2}):(\d{2})$/);
          if (sm && em && !(sHm === '00:00' && eHm === '00:00')) {
            periodWindows[pi] = {
              startMin: Number(sm[1]) * 60 + Number(sm[2]),
              endMin: Number(em[1]) * 60 + Number(em[2])
            };
          }
        }
      }
    } catch (_) {}

    // 讀取自訂「活動名稱→學生代號對照表」與共用「📋列表日曆同步規則」（辨識 忽略／小團體／班級輔導）
    var customMaps = (typeof loadCalendarNameMappings_ === 'function') ? loadCalendarNameMappings_() : [];
    var ignoreKeywords = [];
    var groupKeywords = ['團輔', '團體輔導', '小團體'];
    var classKeywords = ['班輔', '班級輔導', '入班輔導', '入班'];
    try {
      if (typeof loadListCalendarSyncConfig_ === 'function') {
        var syncCfg = loadListCalendarSyncConfig_();
        (syncCfg.rules || []).forEach(function (r) {
          if (!Array.isArray(r.keywords)) return;
          var svc = String(r.serviceItem || '');
          r.keywords.forEach(function (kw) {
            var k = String(kw || '').trim().toLowerCase();
            if (!k) return;
            if (r.action === 'ignore') {
              if (ignoreKeywords.indexOf(k) === -1) ignoreKeywords.push(k);
            } else if (r.action === 'service') {
              if (svc.indexOf('團體') !== -1 || svc.indexOf('團輔') !== -1) {
                if (groupKeywords.indexOf(k) === -1) groupKeywords.push(k);
              } else if (svc.indexOf('班輔') !== -1 || svc.indexOf('入班') !== -1 || svc.indexOf('班級') !== -1) {
                if (classKeywords.indexOf(k) === -1) classKeywords.push(k);
              }
            }
          });
        });
      }
    } catch (_) {}

    var allStudents = pageData.allDataStudents || readAllDataStudentsForNotice_(ss);
    var useConverted = String(pageData.displayMode || '').indexOf('名稱轉換') !== -1;
    var useAutoId = String(pageData.displayMode || '').indexOf('自動編號') !== -1;

    var studentMetaUpdates = Object.assign({}, pageData.studentMetaMap || {});
    var slotMetaUpdates = Object.assign({}, pageData.slotMetaMap || {});
    var extraPool = [];
    var placedCount = 0;
    var ignoredCount = 0;
    var collisionCount = 0;
    var periodsExpanded = false;
    var dayIndexMap = {};
    for (var di = 0; di < 5; di++) dayIndexMap[weekDates[di].ymd] = di;

    function formatStudentForMode(stObj) {
      if (!stObj) return '';
      if (useAutoId && stObj.autoId) return stObj.autoId;
      if (useConverted && stObj.convertedName) return stObj.convertedName;
      return stObj.studentId;
    }

    // 0b. 依使用者已啟用的通知單類別關鍵字（＋共用 📋列表日曆規則）自動辨識類別
    var enabledCats = (stored.categories || []).filter(function (c) { return c.enabled !== false; });
    var catById = {};
    enabledCats.forEach(function (c) { catById[c.id] = c; });

    events.forEach(function (ev) {
      var rawTitle = ev.title;
      var titleLower = rawTitle.toLowerCase();

      // 0. 若命中日曆同步的忽略關鍵字（如晨會、休假），略過不排進輔導通知單
      var isIgnored = ignoreKeywords.some(function (kw) { return kw && titleLower.indexOf(kw) !== -1; });
      if (isIgnored) {
        ignoredCount++;
        return;
      }

      // 先比對自訂與內建啟用類別的關鍵字（非 indiv 優先）
      var detectedCat = catById['indiv'] || enabledCats[0];
      for (var ci = 0; ci < enabledCats.length; ci++) {
        var cObj = enabledCats[ci];
        if (cObj.id === 'indiv') continue;
        var kws = (cObj.keywords || []).map(function (k) { return String(k || '').toLowerCase(); });
        if (cObj.id === 'group') kws = kws.concat(groupKeywords);
        if (cObj.id === 'class') kws = kws.concat(classKeywords);
        if (kws.some(function (kw) { return kw && titleLower.indexOf(kw) !== -1; })) {
          detectedCat = cObj;
          break;
        }
      }
      var detectedType = detectedCat ? detectedCat.id : 'indiv';

      var structured = parseStructuredCounselingEvent_(rawTitle);
      var stuKey = rawTitle;
      var matchedDataStu = null;
      var mapped = false;

      // 1. 優先套用使用者自訂「活動名稱 → 學生代號」對照表
      var normTitle = normalizeMatchKey_(rawTitle);
      for (var mi = 0; mi < customMaps.length; mi++) {
        var mk = String(customMaps[mi].eventKeyword || '').trim();
        var mv = String(customMaps[mi].studentId || '').trim();
        if (mk && mv && (rawTitle.indexOf(mk) !== -1 || normTitle.indexOf(normalizeMatchKey_(mk)) !== -1)) {
          stuKey = mv;
          matchedDataStu = matchStudentInDataList_(mv, allStudents);
          if (matchedDataStu) stuKey = formatStudentForMode(matchedDataStu);
          mapped = true;
          break;
        }
      }

      // 2. 否則以結構化解析結果或標題比對「✅資料」學生清單
      if (!mapped) {
        var lookupText = structured ? structured.cleanStudentKey : rawTitle;
        matchedDataStu = matchStudentInDataList_(lookupText, allStudents);
        if (matchedDataStu) {
          stuKey = formatStudentForMode(matchedDataStu);
        } else if (structured) {
          stuKey = structured.cleanStudentKey;
        }
      }

      // 3. 建立並寫入乾淨的學生通知單資訊（保留結構化解析出的諮商室、年級、班級、姓名）
      var baseMeta = parseNoticeStudentMeta_(stuKey);
      var existingMeta = studentMetaUpdates[stuKey];
      var cleanExisting = (existingMeta && !isCorruptedNoticeMeta_(existingMeta)) ? existingMeta : {};
      var parsedName = '';
      if (matchedDataStu) {
        parsedName = useConverted ? matchedDataStu.pureName : matchedDataStu.pureNameFromId;
      } else if (structured) {
        parsedName = structured.name;
      } else {
        parsedName = baseMeta.name;
      }

      studentMetaUpdates[stuKey] = {
        grade: (structured && structured.grade) || (matchedDataStu && matchedDataStu.grade) || cleanExisting.grade || baseMeta.grade || '',
        classNum: (structured && structured.classNum) || (matchedDataStu && matchedDataStu.classNum) || cleanExisting.classNum || baseMeta.classNum || '',
        seat: (structured && structured.seat) || cleanExisting.seat || (matchedDataStu && matchedDataStu.seat) || baseMeta.seat || '',
        name: parsedName || cleanExisting.name || stuKey,
        room: (structured && structured.room) || cleanExisting.room || stored.defaultRoom || ''
      };

      if (ev.isAllDay) {
        if (extraPool.indexOf(stuKey) === -1) extraPool.push(stuKey);
        return;
      }

      var evStart = ev.startTime;
      var evYmd = formatNoticeYmd_(evStart);
      var colIdx = dayIndexMap[evYmd];
      if (colIdx === undefined) return;

      // 4. 決定排入節次：優先使用活動標題內的「#第幾節」，找不到再比對活動開始時間
      var bestRow = -1;
      if (structured && structured.periodLabel) {
        var idxByTag = periods.indexOf(structured.periodLabel);
        if (idxByTag !== -1) {
          bestRow = idxByTag;
        } else if (/^\d{1,2}$/.test(structured.periodLabel) && Number(structured.periodLabel) >= 8 && Number(structured.periodLabel) <= 12) {
          // 動態補齊節次直到目標節次（例如出現 #八 時自動加出第 8 節）
          var targetNum = Number(structured.periodLabel);
          var lastNum = 7;
          for (var x = periods.length - 1; x >= 0; x--) {
            if (/^\d+$/.test(periods[x])) { lastNum = Number(periods[x]); break; }
          }
          for (var n = lastNum + 1; n <= targetNum; n++) {
            periods.push(String(n));
            grid.push(['', '', '', '', '']);
            periodsExpanded = true;
          }
          bestRow = periods.indexOf(structured.periodLabel);
        }
      }

      if (bestRow === -1) {
        var evMin = evStart.getHours() * 60 + evStart.getMinutes();
        var bestDist = 9999;
        for (var r = 0; r < periods.length; r++) {
          var pw = periodWindows[r] || { startMin: 910 + (r - 8) * 50, endMin: 950 + (r - 8) * 50 };
          if (evMin >= pw.startMin - 10 && evMin <= pw.endMin) {
            bestRow = r;
            bestDist = 0;
            break;
          }
          var dist = Math.abs(evMin - pw.startMin);
          if (dist < bestDist) {
            bestDist = dist;
            bestRow = r;
          }
        }
        if (bestDist > 40) bestRow = -1;
      }

      if (bestRow !== -1) {
        var curCell = grid[bestRow][colIdx];
        var slotKey = bestRow + '_' + colIdx;
        // 若該格為空，或是先前舊版寫入的原始未清理標題（如含 👶🏻 4. #七），直接升級寫入乾淨代號
        if (!curCell || curCell === rawTitle || normalizeMatchKey_(curCell) === normalizeMatchKey_(rawTitle)) {
          grid[bestRow][colIdx] = stuKey;
          placedCount++;
          // ✨ 同步後也一併保留在待排清單，讓使用者能在待排名單清楚看到「✓ 已排定」狀態
          if (extraPool.indexOf(stuKey) === -1) extraPool.push(stuKey);
          // 依辨識類別的版型（班級通知型／多人團體／個人單人）寫入 slotMeta
          if (detectedCat && detectedCat.templateType === 'class') {
            var clsMatch = rawTitle.match(/(\d)(\d{2})/) || stuKey.match(/(\d)(\d{2})/);
            slotMetaUpdates[slotKey] = {
              type: detectedType,
              grade: clsMatch ? clsMatch[1] : (studentMetaUpdates[stuKey].grade || ''),
              classNum: clsMatch ? String(Number(clsMatch[2])) : (studentMetaUpdates[stuKey].classNum || ''),
              locationType: 'original',
              locationName: ''
            };
          } else if (detectedCat && detectedCat.multiMember) {
            var prevSlot = slotMetaUpdates[slotKey];
            if (!prevSlot || prevSlot.type !== detectedType) {
              var seededMembers = Array.isArray(detectedCat.defaultMembers) && detectedCat.defaultMembers.length
                ? detectedCat.defaultMembers.map(function (m) {
                    return { grade: m.grade || '', classNum: m.classNum || '', seat: m.seat || '', name: m.name || '' };
                  })
                : [];
              slotMetaUpdates[slotKey] = {
                type: detectedType,
                groupTitle: rawTitle,
                room: (structured && structured.room) || detectedCat.defaultRoom || stored.defaultRoom || '',
                members: seededMembers
              };
            }
          } else {
            slotMetaUpdates[slotKey] = { type: detectedType };
          }
        } else if (curCell !== stuKey) {
          collisionCount++;
          if (extraPool.indexOf(stuKey) === -1) extraPool.push(stuKey);
        }
      } else {
        if (extraPool.indexOf(stuKey) === -1) extraPool.push(stuKey);
      }
    });

    if (placedCount > 0 || periodsExpanded || Object.keys(studentMetaUpdates).length > 0) {
      saveNoticeSchedule({
        periods: periodsExpanded ? periods : undefined,
        grid: grid,
        studentMetaMap: studentMetaUpdates,
        slotMetaMap: slotMetaUpdates
      });
    }

    var fresh = getNoticePageData();
    extraPool.forEach(function (name) {
      if (fresh.pool.indexOf(name) === -1) fresh.pool.unshift(name);
    });

    return {
      ok: true,
      calendarName: fetched.calendarName,
      totalEvents: events.length,
      placedCount: placedCount,
      ignoredCount: ignoredCount,
      collisionCount: collisionCount,
      extraPoolCount: extraPool.length,
      periodsExpanded: periodsExpanded,
      data: fresh
    };
  } catch (e) {
    return { ok: false, error: '同步日曆失敗：' + e.message };
  }
}

function openNoticeBoardModal(initialTab) {
  var tmpl = __createRemoteTemplate_('NoticeBoardModal');
  tmpl.initialDataJson = 'null';
  var allowed = ['guide', 'settings', 'board', 'listEdit', 'print'];
  tmpl.initialTab = allowed.indexOf(initialTab) !== -1 ? initialTab : 'board';
  var html = tmpl.evaluate()
    .setWidth(1160)
    .setHeight(730)
    .setTitle('📢 通知單排課與列印工作台');
  SpreadsheetApp.getUi().showModalDialog(html, '📢 通知單排課與列印工作台');
  return { ok: true };
}

function getLineSeedFontData(weightKey) {
  var w = String(weightKey || '400');
  var patterns = {
    '800': { include: /(eb|extrabold|extra[_-]?bold|heavy|black)/i, exclude: null },
    '700': { include: /(bd|bold)/i, exclude: /(eb|extrabold|extra[_-]?bold)/i },
    '400': { include: /(rg|regular|normal|book)/i, exclude: null },
    '100': { include: /(th|thin|light)/i, exclude: null }
  };
  var spec = patterns[w] || patterns['400'];

  try {
    var folder = DriveApp.getFolderById(NOTICE_LINE_SEED_FOLDER_ID);
    var files = folder.getFiles();
    var candidates = [];

    while (files.hasNext()) {
      var f = files.next();
      var name = f.getName() || '';
      var lower = name.toLowerCase();
      var extRank = 0;
      var format = '';
      var mimeType = '';
      if (/\.woff2$/.test(lower)) { extRank = 4; format = 'woff2'; mimeType = 'font/woff2'; }
      else if (/\.woff$/.test(lower)) { extRank = 3; format = 'woff'; mimeType = 'font/woff'; }
      else if (/\.ttf$/.test(lower)) { extRank = 2; format = 'truetype'; mimeType = 'font/ttf'; }
      else if (/\.otf$/.test(lower)) { extRank = 1; format = 'opentype'; mimeType = 'font/otf'; }
      else continue;

      if (!spec.include.test(name)) continue;
      if (spec.exclude && spec.exclude.test(name)) continue;

      candidates.push({ file: f, name: name, extRank: extRank, format: format, mimeType: mimeType });
    }

    if (!candidates.length) {
      return { ok: false, weightKey: w, error: '資料夾中找不到對應字重（' + w + '）的字體檔案' };
    }
    candidates.sort(function (a, b) { return b.extRank - a.extRank; });
    var chosen = candidates[0];
    var bytes = chosen.file.getBlob().getBytes();
    if (bytes.length > 7 * 1024 * 1024) {
      return { ok: false, weightKey: w, error: '字體檔案過大（' + Math.round(bytes.length / 1024 / 1024 * 10) / 10 + ' MB），請改用 woff2 或精簡版' };
    }
    return {
      ok: true,
      weightKey: w,
      fileName: chosen.name,
      format: chosen.format,
      mimeType: chosen.mimeType,
      base64: Utilities.base64Encode(bytes)
    };
  } catch (e) {
    return { ok: false, weightKey: w, error: '讀取 LINE Seed 字體失敗：' + e.message };
  }
}


// ===== FILE: SheetDoctor.js =====
/**
 * =========================================================================
 * 🐵 波編試算表檢修師（SheetDoctor.js）
 * =========================================================================
 * 設計原則：
 * 1. 診斷階段 100% 唯讀（Read-Only），絕不更動任何資料。
 * 2. 所有診斷報告完全去識別化（只記錄工作表名稱、欄位格位、公式錯誤碼），絕不包含學生姓名或個案內容。
 * 3. 自動深度檢查陣列／QUERY／FILTER 等 #REF! 展開遮擋（例如 G27 被 H29 手動輸入擋住）與貼上錯誤訊息解析。
 * 4. 所有一鍵修復皆採「白名單安全修復」：清除遮擋儲存格前必先檢查該格「絕對不含公式」，絕不誤刪公式或老師正常紀錄列。
 * =========================================================================
 */

var SHEET_DOCTOR_ERRORS = ['#REF!', '#NAME?', '#VALUE!', '#N/A', '#DIV/0!', '#ERROR!', '#NUM!'];
var SHEET_DOCTOR_CORE_SHEETS = ['📋列表', '✅資料', '⌛填報', '🧮統計', '📋個別', '不要碰我!'];
var SHEET_DOCTOR_SPILL_FN_RE = /\b(QUERY|FILTER|ARRAYFORMULA|SORT|UNIQUE|VSTACK|HSTACK|TRANSPOSE|SPLIT|IMPORTRANGE|SORTN|CHOOSECOLS|CHOOSEROWS|FLATTEN|SEQUENCE|MAKEARRAY)\s*\(|\{[^}]*[;,][^}]*\}/i;

function colIndexToLetter_(col) {
  var s = '';
  var n = col;
  while (n > 0) {
    var rem = (n - 1) % 26;
    s = String.fromCharCode(65 + rem) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

function estimateSpillWidth_(formula, maxAvailableCols) {
  var fm = String(formula || '');
  var width = 8;
  // 若為 QUERY 且有 select ... 子句，嘗試估算輸出欄數
  var selMatch = fm.match(/\bselect\s+([^"']+?)(?:\bwhere\b|\bgroup\b|\border\b|\blimit\b|\blabel\b|\bformat\b|["']|$)/i);
  if (selMatch && selMatch[1]) {
    var colsPart = selMatch[1].trim();
    if (colsPart !== '*') {
      var cnt = colsPart.split(',').length;
      if (cnt >= 1 && cnt <= 20) width = Math.max(cnt, 2);
    }
  }
  return Math.max(1, Math.min(width, maxAvailableCols || 10));
}

/**
 * 針對 #REF! 的陣列／QUERY／FILTER 公式，自動掃描展開範圍內被「手動輸入（不含公式）」擋住的儲存格
 */
function detectSpillBlockers_(sheet, errRow, errCol, formula) {
  var blockers = [];
  if (!sheet || !formula || !SHEET_DOCTOR_SPILL_FN_RE.test(formula)) return blockers;

  var maxR = sheet.getMaxRows();
  var maxC = sheet.getMaxColumns();
  var availCols = Math.min(10, maxC - errCol + 1);
  var scanCols = estimateSpillWidth_(formula, availCols);
  var scanRows = Math.min(Math.max(sheet.getLastRow() - errRow + 4, 24), 85, maxR - errRow + 1);
  if (scanRows <= 0 || scanCols <= 0) return blockers;

  var rng = sheet.getRange(errRow, errCol, scanRows, scanCols);
  var disp = rng.getDisplayValues();
  var forms = rng.getFormulas();

  // 若同一列右側遇到另一個獨立公式，代表該欄起屬於隔壁區塊，自動限縮水平掃描寬度
  var effectiveCols = scanCols;
  for (var c = 1; c < scanCols; c++) {
    if (String(forms[0][c] || '').trim()) {
      effectiveCols = c;
      break;
    }
  }

  // 逐欄往下找：遇到其他獨立公式即停，遇到非空純文字／數字（無公式）就是擋住展開的兇手！
  for (var colOffset = 0; colOffset < effectiveCols; colOffset++) {
    for (var rowOffset = 0; rowOffset < scanRows; rowOffset++) {
      if (rowOffset === 0 && colOffset === 0) continue;
      var fStr = String(forms[rowOffset][colOffset] || '').trim();
      if (fStr) break; // 下方遇到其他公式區就停止，不跨區誤判
      var vStr = String(disp[rowOffset][colOffset] || '').trim();
      if (vStr) {
        var rNum = errRow + rowOffset;
        var cNum = errCol + colOffset;
        blockers.push({
          sheet: sheet.getName(),
          a1: colIndexToLetter_(cNum) + rNum,
          row: rNum,
          col: cNum
        });
        if (blockers.length >= 10) return blockers;
      }
    }
  }
  return blockers;
}

function scanSheetFormulaErrors_(sheet, maxRows, maxCols) {
  var hits = [];
  if (!sheet) return hits;
  var lastRow = Math.min(sheet.getLastRow(), maxRows || 260);
  var lastCol = Math.min(sheet.getLastColumn(), maxCols || 30);
  if (lastRow <= 0 || lastCol <= 0) return hits;

  var disp = sheet.getRange(1, 1, lastRow, lastCol).getDisplayValues();
  var forms = sheet.getRange(1, 1, lastRow, lastCol).getFormulas();
  var name = sheet.getName();

  for (var r = 0; r < disp.length; r++) {
    for (var c = 0; c < disp[r].length; c++) {
      var v = String(disp[r][c] || '').trim();
      if (!v || v.charAt(0) !== '#') continue;
      for (var e = 0; e < SHEET_DOCTOR_ERRORS.length; e++) {
        if (v.indexOf(SHEET_DOCTOR_ERRORS[e]) === 0) {
          var a1 = colIndexToLetter_(c + 1) + (r + 1);
          hits.push({
            sheet: name,
            a1: a1,
            row: r + 1,
            col: c + 1,
            error: SHEET_DOCTOR_ERRORS[e],
            hasFormula: !!forms[r][c],
            formula: String(forms[r][c] || '')
          });
          if (hits.length >= 15) return hits;
          break;
        }
      }
    }
  }
  return hits;
}

/**
 * 解析使用者從 Google 試算表滑鼠懸停複製貼上的錯誤訊息（支援繁中與英文）
 */
function parsePastedSheetError_(ss, targetSheet, rawText, findings, addRepair, qnaTips) {
  var txt = String(rawText || '').trim();
  if (!txt) return;

  // 1. 陣列展開覆寫擋格（繁中：覆寫 H29 中的資料 / 英文：overwrite data in H29）
  var overwriteMatch = txt.match(/覆寫\s*['"]?([A-Za-z]{1,2}\d{1,5})['"]?\s*中/)
    || txt.match(/overwrite\s+data\s+in\s+['"]?([A-Za-z]{1,2}\d{1,5})['"]?/i)
    || txt.match(/無法展開[\s\S]{0,20}?([A-Za-z]{1,2}\d{1,5})/);

  if (overwriteMatch && overwriteMatch[1]) {
    var blockA1 = overwriteMatch[1].toUpperCase();
    var sh = targetSheet || ss.getActiveSheet();
    var shName = sh ? sh.getName() : '';
    var hasFormulaAtBlocker = false;
    var hasValueAtBlocker = false;
    if (sh) {
      try {
        var bRng = sh.getRange(blockA1);
        hasFormulaAtBlocker = !!String(bRng.getFormula() || '').trim();
        hasValueAtBlocker = !!String(bRng.getDisplayValue() || '').trim();
      } catch (_) {}
    }
    findings.unshift({
      level: 'error',
      title: '精準判讀結果：' + (shName ? (shName + '!') : '') + blockA1 + ' 的資料擋住了公式展開！',
      detail: hasFormulaAtBlocker
        ? ('訊息指出公式展開會覆寫 ' + blockA1 + '，但該格本身含有公式，系統為安全起見不自動清除；請檢視是否誤貼重複公式，或複製報告聯絡我們。')
        : (hasValueAtBlocker
            ? ('原因確認：' + blockA1 + ' 屬於系統公式的自動輸出區（不可手動輸入），目前該格被填入了內容，導致上方／左側的公式卡住變成 #REF!。點下方按鈕即可安全清空 ' + blockA1 + '！')
            : ('訊息指出原本是 ' + blockA1 + ' 的資料擋住展開（目前該格看來已清空，若仍顯示 #REF! 可點下方重算試算表）。'))
    });
    if (sh && !hasFormulaAtBlocker && hasValueAtBlocker) {
      addRepair(
        'clearBlockingCells',
        '🧹 清除擋住公式的 ' + blockA1 + ' 資料',
        '安全清空「' + shName + '」' + blockA1 + ' 的手動輸入內容（已確認該格無公式），讓 #REF! 公式立即恢復展開。',
        JSON.stringify({ sheet: shName, cells: [blockA1] })
      );
    }
    return;
  }

  // 2. 循環參照
  if (/循環參照|circular\s+dependency/i.test(txt)) {
    findings.unshift({
      level: 'error',
      title: '精準判讀結果：偵測到「循環參照」',
      detail: '公式間接或直接參考到自己所在的儲存格，常見原因為不小心把公式貼錯位置。建議先按 Ctrl+Z 復原剛剛的貼上動作。'
    });
    return;
  }

  // 3. 參照的工作表或欄列被刪除
  if (/參照不存在|reference\s+does\s+not\s+exist|unresolved\s+sheet|找不到工作表/i.test(txt)) {
    findings.unshift({
      level: 'error',
      title: '精準判讀結果：公式參照的工作表或欄列已遭刪除／改名',
      detail: '常見原因為核心工作表被改名（例如刪掉名稱前的 Emoji）或不小心刪除整欄。請檢查底部頁籤名稱，或透過 Google 試算表「檔案 → 版本紀錄」還原。'
    });
    return;
  }

  // 4. IMPORTRANGE 權限
  if (/存取權|connect\s+these\s+sheets|allow\s+access/i.test(txt)) {
    findings.unshift({
      level: 'warn',
      title: '精準判讀結果：外部試算表尚未按下「允許存取」',
      detail: '請把滑鼠移到該 #REF! 儲存格上，直接點擊藍色按鈕「允許存取」即可恢復讀取。'
    });
    return;
  }

  // 5. #NAME? 未知函式或範圍
  if (/未知的範圍|unknown\s+range|unknown\s+function/i.test(txt)) {
    findings.unshift({
      level: 'error',
      title: '精準判讀結果：公式內含有拼錯的名稱或遺失的範圍（#NAME?）',
      detail: '可能是公式被不小心改到英文字母或全形符號，建議按 Ctrl+Z 復原，或複製下方診斷報告交給開發者協助補回原公式。'
    });
    return;
  }

  // 6. #N/A 查無符合資料
  if (/找不到|did\s+not\s+find|評估.*找不到/i.test(txt)) {
    findings.unshift({
      level: 'warn',
      title: '精準判讀結果：公式查詢找不到對應資料（#N/A）',
      detail: '通常是選取的學生在該日期區間沒有紀錄，或尚未在「📋列表」建立「填寫學生資訊」。請先確認日期區間與學生代號。'
    });
    return;
  }

  // 7. 公式語法解析錯誤
  if (/公式剖析錯誤|formula\s+parse\s+error/i.test(txt)) {
    findings.unshift({
      level: 'error',
      title: '精準判讀結果：公式語法被改壞（#ERROR!）',
      detail: '儲存格內的括號、逗號或引號可能被不小心刪到，建議使用「檔案 → 版本紀錄」復原該儲存格公式，或複製報告聯絡我們。'
    });
    return;
  }

  // 8. 其他未命中關鍵字但有貼上文字
  qnaTips.push('已將你貼上的錯誤說明納入下方診斷報告，若問題仍在可直接複製報告後按「聯絡我們」！');
}

function diagnoseSheetIssue(sheetChoice, symptomChoice, detailText, pastedErrText) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var targetChoice = String(sheetChoice || '').trim() || '整個檔案';
    var symptom = String(symptomChoice || '').trim() || 'general';
    var detail = String(detailText || '').trim();
    var pastedErr = String(pastedErrText || '').trim();
    var combinedUserErr = [pastedErr, detail].filter(Boolean).join(' ');

    var findings = [];
    var repairs = [];
    var repairSeen = {};
    var qnaTips = [];
    var addRepair = function (id, label, desc, payload) {
      var uniqKey = id + '::' + (payload || '');
      if (repairSeen[uniqKey]) return;
      repairSeen[uniqKey] = true;
      repairs.push({ id: id, label: label, desc: desc, payload: payload || '' });
    };

    // 1. 檢查核心工作表存在與隱藏狀態
    var missingCore = [];
    var hiddenCore = [];
    SHEET_DOCTOR_CORE_SHEETS.forEach(function (nm) {
      var sh = ss.getSheetByName(nm);
      if (!sh) missingCore.push(nm);
      else if (nm !== '不要碰我!' && sh.isSheetHidden()) hiddenCore.push(nm);
    });
    if (missingCore.length) {
      findings.push({
        level: 'error',
        title: '缺少核心工作表：' + missingCore.join('、'),
        detail: '這些工作表為系統公式與下拉選單所必需，若遭刪除或改名會導致大範圍 #REF! 或功能異常。'
      });
      qnaTips.push('若不小心將核心工作表改名（例如去掉 Emoji），請改回原始名稱即可立刻恢復。');
    }
    if (hiddenCore.length) {
      findings.push({
        level: 'warn',
        title: '核心工作表目前為隱藏狀態：' + hiddenCore.join('、'),
        detail: '工作表並未遺失，只是被隱藏了。'
      });
      addRepair('showCoreSheets', '恢復顯示隱藏的核心工作表', '將被隱藏的 ' + hiddenCore.join('、') + ' 重新顯示出來。');
    }

    var sysSh = ss.getSheetByName('⚙️系統設定');
    if (!sysSh) {
      findings.push({
        level: 'warn',
        title: '找不到「⚙️系統設定」隱藏設定表',
        detail: '通知單版型與日曆同步設定會儲存在此表，遺失時可一鍵安全補建。'
      });
      addRepair('rebuildSysConfig', '重建「⚙️系統設定」工作表', '自動建立隱藏設定表以恢復設定儲存功能（不影響紀錄資料）。');
    }

    // 2. 鎖定目標工作表
    var targetSheet = null;
    if (targetChoice === '📄月報表') {
      var mNames = (typeof getVisibleMonthReportSheets_ === 'function') ? getVisibleMonthReportSheets_(ss, true) : [];
      if (mNames.length) {
        targetSheet = ss.getSheetByName(mNames[mNames.length - 1]);
      } else {
        findings.push({
          level: 'warn',
          title: '目前試算表內尚無未隱藏的月報表工作表',
          detail: '請至側邊欄「📄月報表」點擊「啟動新月報表」建立。'
        });
      }
    } else if (targetChoice !== '整個檔案') {
      targetSheet = ss.getSheetByName(targetChoice);
      if (!targetSheet) {
        findings.push({
          level: 'error',
          title: '找不到指定工作表「' + targetChoice + '」',
          detail: '請確認底部工作表名稱是否被修改過，或是否曾被刪除。'
        });
      } else if (targetSheet.isSheetHidden() && targetChoice !== '不要碰我!') {
        findings.push({
          level: 'warn',
          title: '工作表「' + targetChoice + '」目前被隱藏',
          detail: '可點下方修復按鈕立即取消隱藏。'
        });
        addRepair('showTargetSheet', '取消隱藏「' + targetChoice + '」', '立即將此工作表重新顯示於底部頁籤。');
      }
    }

    // 3. 若使用者有貼上 Google 試算表的懸停錯誤說明，最優先精準判讀！
    if (combinedUserErr) {
      parsePastedSheetError_(ss, targetSheet, combinedUserErr, findings, addRepair, qnaTips);
    }

    // 4. 若使用者有填特定格位（例如 G27、E5），深度檢查該格位與自動偵測展開遮擋
    var cellMatch = detail.match(/\b([A-Za-z]{1,2}\d{1,5})\b/);
    var inspectedA1Key = '';
    if (cellMatch && targetSheet) {
      var refA1 = cellMatch[1].toUpperCase();
      inspectedA1Key = targetSheet.getName() + '!' + refA1;
      try {
        var rng = targetSheet.getRange(refA1);
        var dv = String(rng.getDisplayValue() || '').trim();
        var fm = String(rng.getFormula() || '').trim();
        var hasValRule = !!rng.getDataValidation();
        var isErr = SHEET_DOCTOR_ERRORS.some(function (e) { return dv.indexOf(e) === 0; });
        if (dv.indexOf('#REF!') === 0 && fm) {
          var directBlockers = detectSpillBlockers_(targetSheet, rng.getRow(), rng.getColumn(), fm);
          if (directBlockers.length) {
            var bList = directBlockers.map(function (b) { return b.a1; });
            findings.unshift({
              level: 'error',
              title: '抓到 ' + targetSheet.getName() + '!' + refA1 + ' 變成 #REF! 的原因：被 ' + bList.join('、') + ' 擋住！',
              detail: '「' + refA1 + '」是自動展開的系統公式，因為在 ' + bList.join('、') + ' 有手動輸入的資料，導致公式無法展開（這片區域不可手動輸入）。請清空 ' + bList.join('、') + ' 即可恢復！'
            });
            addRepair(
              'clearBlockingCells',
              '🧹 清除擋住公式的 ' + bList.join('、'),
              '安全清空「' + targetSheet.getName() + '」' + bList.join('、') + ' 的手動輸入內容（已驗證不含公式），讓 ' + refA1 + ' 立即恢復正常展開。',
              JSON.stringify({ sheet: targetSheet.getName(), cells: bList })
            );
          } else {
            findings.push({
              level: 'error',
              title: '指定格位檢查：' + targetSheet.getName() + '!' + refA1 + '（#REF!）',
              detail: '此格含公式但無法自動辨識擋住的儲存格。請把滑鼠移到 ' + refA1 + ' 的紅色錯誤上，將彈出的錯誤說明複製貼到下方，波編立刻幫你二次判讀！'
            });
          }
        } else {
          findings.push({
            level: isErr ? 'error' : 'ok',
            title: '指定格位檢查：' + targetSheet.getName() + '!' + refA1,
            detail: (isErr ? ('偵測到錯誤碼 ' + dv + '；') : '目前顯示正常；') +
              (fm ? '此格含公式（長度 ' + fm.length + ' 字元）' : '此格目前無公式（純文字或空白）') +
              (hasValRule ? '，且設有下拉驗證規則。' : '。'),
            cellRef: targetSheet.getName() + '!' + refA1
          });
        }
      } catch (_) {}
    }

    // 5. 公式錯誤全區掃描 ＋ 對每個 #REF! 公式自動抓出展開遮擋儲存格（如 G27 被 H29 擋住）
    var sheetsToScan = targetSheet ? [targetSheet] : SHEET_DOCTOR_CORE_SHEETS.map(function (n) { return ss.getSheetByName(n); }).filter(Boolean);
    var errHits = [];
    sheetsToScan.forEach(function (sh) {
      if (errHits.length < 15) {
        errHits = errHits.concat(scanSheetFormulaErrors_(sh, 260, 26));
      }
    });

    var spillFindingsAdded = 0;
    if (errHits.length) {
      errHits.forEach(function (h) {
        if (h.error === '#REF!' && h.formula && (h.sheet + '!' + h.a1) !== inspectedA1Key) {
          var shObj = ss.getSheetByName(h.sheet);
          var blk = detectSpillBlockers_(shObj, h.row, h.col, h.formula);
          if (blk.length) {
            spillFindingsAdded++;
            var bNames = blk.map(function (b) { return b.a1; });
            findings.unshift({
              level: 'error',
              title: '抓到 #REF! 原因：' + h.sheet + '!' + h.a1 + ' 被 ' + bNames.join('、') + ' 擋住無法展開',
              detail: '「' + h.a1 + '」是系統自動展開公式，因為 ' + bNames.join('、') + ' 被手動輸入了資料，該區域不可手動輸入。點下方按鈕可安全清空 ' + bNames.join('、') + ' 讓公式恢復！'
            });
            addRepair(
              'clearBlockingCells',
              '🧹 清除擋住 ' + h.a1 + ' 的儲存格：' + bNames.join('、'),
              '確認「' + h.sheet + '」' + bNames.join('、') + ' 不含公式後安全清空內容，讓 ' + h.a1 + ' 立即恢復展開。',
              JSON.stringify({ sheet: h.sheet, cells: bNames })
            );
          }
        }
      });

      var sampleList = errHits.slice(0, 8).map(function (h) { return h.sheet + '!' + h.a1 + ' (' + h.error + ')'; }).join('、');
      findings.push({
        level: 'error',
        title: '掃描到 ' + errHits.length + ' 處公式錯誤',
        detail: '位置：' + sampleList + (errHits.length > 8 ? ' 等…' : '') + (spillFindingsAdded > 0
          ? '。上方已自動抓出擋住展開的儲存格，可直接一鍵安全清除！'
          : '。若不確定錯誤原因，請將滑鼠移到該 #REF! 儲存格上，把彈出的錯誤訊息複製並貼到下方讓波編判讀。')
      });
      addRepair('clearCachesAndFlush', '清除快取並強制重算試算表', '刷新所有公式計算並清除側邊欄快取。');
      qnaTips.push('公式輸出區域請勿手動打字；若貼上資料請用「貼上純值（Ctrl+Shift+V）」，避免蓋掉公式或擋住陣列展開。');
    } else {
      findings.push({
        level: 'ok',
        title: '公式錯誤掃描通過',
        detail: '在掃描範圍內未發現 #REF!、#NAME?、#VALUE! 或 #N/A 錯誤碼。'
      });
    }

    // 6. 各工作表專屬結構檢查
    if (targetChoice === '📋列表' || targetChoice === '整個檔案' || symptom === 'dropdown') {
      var listSh = ss.getSheetByName('📋列表');
      var refSh = ss.getSheetByName('不要碰我!');
      if (listSh && listSh.getLastRow() >= 2) {
        var hdrs = listSh.getRange(1, 1, 1, Math.min(listSh.getLastColumn(), 20)).getDisplayValues()[0].map(function (x) { return String(x || '').trim(); });
        var needCols = ['日期', '學生代號', '相關服務', '服務對象'];
        var missCols = needCols.filter(function (k) { return hdrs.indexOf(k) === -1; });
        if (missCols.length) {
          findings.push({
            level: 'error',
            title: '「📋列表」標題列缺少必要欄位：' + missCols.join('、'),
            detail: '請檢查「📋列表」第 1 列標題是否被修改或刪除，改回原標題名稱即可恢復辨識。'
          });
        }
        var svcCol = hdrs.indexOf('相關服務') + 1;
        if (svcCol > 0 && listSh.getLastRow() >= 3) {
          var sampleRule = listSh.getRange(2, svcCol).getDataValidation();
          if (!sampleRule && refSh) {
            findings.push({
              level: 'warn',
              title: '「📋列表」下拉選單驗證規則遺失',
              detail: '常見原因為直接貼上外部文字覆蓋了原儲存格驗證，可透過下方按鈕一鍵補回。'
            });
            addRepair('reapplyListDropdowns', '補回「📋列表」下拉選單', '依「不要碰我!」選項重新套用相關服務、服務對象、年級等下拉選單（不改動既有紀錄）。');
          }
        }
        addRepair('reapplyListFormat', '統一「📋列表」字體與置中格式', '將所有紀錄列套用 Noto Sans TC 與水平／垂直置中（不改動內容）。');
      }
      if (!refSh) {
        findings.push({
          level: 'error',
          title: '找不到「不要碰我!」選項來源表',
          detail: '所有下拉選單選項皆來自此隱藏工作表，遺失會導致下拉選單空白。'
        });
      }
    }

    if (targetChoice === '✅資料' || targetChoice === '⌛填報' || symptom === 'student_id') {
      var dataSh = ss.getSheetByName('✅資料');
      if (dataSh && dataSh.getLastRow() >= 3) {
        var lastR = dataSh.getLastRow();
        var stuVals = dataSh.getRange(2, 5, lastR - 1, 4).getDisplayValues();
        var noConv = 0, noAuto = 0;
        for (var si = 0; si < stuVals.length; si++) {
          var sid = String(stuVals[si][0] || '').trim();
          if (!sid) continue;
          if (!String(stuVals[si][1] || '').trim()) noConv++;
          if (!String(stuVals[si][3] || '').trim()) noAuto++;
        }
        if (noAuto > 0) {
          findings.push({
            level: 'warn',
            title: '「✅資料」有 ' + noAuto + ' 位學生尚未產生自動編號',
            detail: '常見問題 Q8：需先於「📋列表」新增該生的「填寫學生資訊」紀錄，系統才會自動產生編號。'
          });
          qnaTips.push('若是新建立的學生，請先在「📋列表」新增一筆「填寫學生資訊」，或於「⌛填報」點修正資料補齊。');
        }
        if (noConv > 0 && symptom === 'student_id') {
          findings.push({
            level: 'warn',
            title: '「✅資料」有 ' + noConv + ' 位學生尚未填寫「名稱轉換」',
            detail: '若顯示名稱選用「🔄️名稱轉換」，未填寫者將維持顯示原始代號，可至「✅資料 → 名稱轉換與導師管理」批次補齊。'
          });
        }
      }
    }

    if (targetChoice === '📢通知' || symptom === 'notice') {
      var ntSh = ss.getSheetByName('📢通知');
      if (ntSh) {
        var e5 = ntSh.getRange('E5').getValue();
        var e7 = String(ntSh.getRange('E7').getDisplayValue() || '').trim();
        if (!(e5 instanceof Date) || isNaN(e5.getTime()) || !e7) {
          findings.push({
            level: 'warn',
            title: '「📢通知」基準日期（E5）或顯示名稱（E7）空白／格式異常',
            detail: '可能導致通知單週次或待排學生名單無法顯示，可點下方按鈕一鍵修復。'
          });
          addRepair('fixNoticeDefaults', '修復「📢通知」基準日期與顯示名稱', '將 E5 設為今天日期、E7 設為預設顯示名稱並刷新公式。');
        }
      }
    }

    // 7. 檢查自動觸發器
    try {
      var triggers = ScriptApp.getProjectTriggers();
      var hasOpen = triggers.some(function (t) { return t.getHandlerFunction() === 'onSpreadsheetOpenTrigger_'; });
      if (!hasOpen && (symptom === 'sidebar_auto' || targetChoice === '整個檔案')) {
        findings.push({
          level: 'warn',
          title: '尚未啟用開檔自動開啟側邊欄觸發器',
          detail: '開啟試算表時不會自動彈出側邊欄，可點下方按鈕一鍵補裝。'
        });
        addRepair('reinstallTriggers', '修復自動開啟與表單觸發器', '重新註冊開檔自動啟動側邊欄與表單同步觸發器。');
      }
    } catch (_) {}

    addRepair('clearCachesAndFlush', '清除快取並重新同步試算表', '清除雲端核心與工作表快取並重算公式，常能解決畫面未更新的問題。');

    var errCnt = findings.filter(function (f) { return f.level === 'error'; }).length;
    var warnCnt = findings.filter(function (f) { return f.level === 'warn'; }).length;
    var hasFormulaError = errHits.length > 0 || symptom === 'formula_err';
    var summary = errCnt > 0
      ? ('發現 ' + errCnt + ' 個異常與 ' + warnCnt + ' 個提醒，請檢視下方原因並可一鍵嘗試安全修復。')
      : (warnCnt > 0
        ? ('未偵測到嚴重公式錯誤，但有 ' + warnCnt + ' 項提醒可依下方建議一鍵調整。')
        : '系統結構與公式狀態看起來都正常！若畫面仍與預期不同，可試試清除快取，或複製診斷報告聯絡我們。');

    var verInfo = (typeof __getCoreVersionInfo_ === 'function') ? __getCoreVersionInfo_() : { version: 'local', channel: 'local' };
    var reportLines = [
      '【波編試算表診斷報告（已去識別化）】',
      '版本：v' + (verInfo.version || '未知') + '（頻道：' + (verInfo.channel || 'main') + '）',
      '時間：' + Utilities.formatDate(new Date(), ss.getSpreadsheetTimeZone() || 'Asia/Taipei', 'yyyy-MM-dd HH:mm'),
      '問題工作表：' + targetChoice,
      '問題類型：' + symptom,
      '補充位置／描述：' + (detail || '（未填寫）'),
      '貼上的試算表錯誤說明：' + (pastedErr || '（未提供）'),
      '--- 自動掃描結果 ---'
    ];
    findings.forEach(function (f, idx) {
      var tag = f.level === 'error' ? '[異常]' : (f.level === 'warn' ? '[提醒]' : '[正常]');
      reportLines.push((idx + 1) + '. ' + tag + ' ' + f.title + ' — ' + f.detail);
    });
    if (errHits.length) {
      reportLines.push('錯誤格位明細：' + errHits.map(function (h) { return h.sheet + '!' + h.a1 + '(' + h.error + ')'; }).join(', '));
    }

    return {
      ok: true,
      summary: summary,
      hasFormulaError: hasFormulaError,
      findings: findings,
      repairs: repairs,
      qnaTips: qnaTips,
      diagnosticText: reportLines.join('\n')
    };
  } catch (e) {
    return { ok: false, error: '診斷過程發生例外：' + e.message };
  }
}

function applySheetDoctorRepair(repairId, sheetChoice, payloadStr) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var id = String(repairId || '').trim();

    if (id === 'clearBlockingCells') {
      var info = null;
      try { info = JSON.parse(String(payloadStr || '{}')); } catch (_) { info = {}; }
      var shName = String((info && info.sheet) || sheetChoice || '').trim();
      var cells = (info && Array.isArray(info.cells)) ? info.cells : [];
      var targetSh = shName ? ss.getSheetByName(shName) : ss.getActiveSheet();
      if (!targetSh) return { ok: false, error: '找不到指定工作表「' + shName + '」。' };
      if (!cells.length) return { ok: false, error: '未指定要清除的阻擋儲存格。' };

      var cleared = [];
      var skippedFormulas = [];
      cells.forEach(function (a1Raw) {
        var a1 = String(a1Raw || '').trim().toUpperCase();
        if (!/^[A-Z]{1,2}\d{1,5}$/.test(a1)) return;
        var rng = targetSh.getRange(a1);
        // 安全鎖：絕對不清除含有公式的儲存格！
        if (String(rng.getFormula() || '').trim()) {
          skippedFormulas.push(a1);
          return;
        }
        rng.clearContent();
        cleared.push(a1);
      });
      SpreadsheetApp.flush();
      if (!cleared.length && skippedFormulas.length) {
        return { ok: false, error: '為了安全起見已中止：' + skippedFormulas.join('、') + ' 內含有公式，無法自動清除。' };
      }
      var msg = '已安全清除「' + targetSh.getName() + '」的 ' + cleared.join('、') + ' 內容並重算公式！';
      if (skippedFormulas.length) msg += '（已保護含公式的 ' + skippedFormulas.join('、') + '）';
      return { ok: true, message: msg };
    }

    if (id === 'showCoreSheets') {
      var shown = [];
      SHEET_DOCTOR_CORE_SHEETS.forEach(function (nm) {
        if (nm === '不要碰我!') return;
        var sh = ss.getSheetByName(nm);
        if (sh && sh.isSheetHidden()) { sh.showSheet(); shown.push(nm); }
      });
      return { ok: true, message: shown.length ? ('已恢復顯示：' + shown.join('、')) : '所有核心工作表皆已顯示。' };
    }

    if (id === 'showTargetSheet') {
      var sh = ss.getSheetByName(String(sheetChoice || ''));
      if (!sh) return { ok: false, error: '找不到指定工作表。' };
      sh.showSheet();
      ss.setActiveSheet(sh);
      return { ok: true, message: '已取消隱藏並切換至「' + sh.getName() + '」。' };
    }

    if (id === 'rebuildSysConfig') {
      if (typeof ensureSysConfigSheet_ === 'function') {
        ensureSysConfigSheet_();
        return { ok: true, message: '已重建「⚙️系統設定」隱藏工作表！' };
      }
      return { ok: false, error: '目前環境無法重建系統設定表。' };
    }

    if (id === 'reinstallTriggers') {
      if (typeof ensureOpenSidebarTrigger_ === 'function') ensureOpenSidebarTrigger_();
      if (typeof ensureFormSubmitTrigger_ === 'function') ensureFormSubmitTrigger_();
      return { ok: true, message: '已重新檢查並補齊開檔自動開啟與表單觸發器！' };
    }

    if (id === 'fixNoticeDefaults') {
      var ntSh = ss.getSheetByName('📢通知');
      if (!ntSh) return { ok: false, error: '找不到「📢通知」工作表。' };
      var e5 = ntSh.getRange('E5').getValue();
      if (!(e5 instanceof Date) || isNaN(e5.getTime())) ntSh.getRange('E5').setValue(new Date());
      var e7 = String(ntSh.getRange('E7').getDisplayValue() || '').trim();
      if (!e7) ntSh.getRange('E7').setValue('👶🏻學生代號');
      SpreadsheetApp.flush();
      return { ok: true, message: '已修復「📢通知」基準日期與顯示名稱！' };
    }

    if (id === 'reapplyListFormat') {
      var listSh = ss.getSheetByName('📋列表');
      if (!listSh) return { ok: false, error: '找不到「📋列表」工作表。' };
      var lr = listSh.getLastRow();
      var lc = listSh.getLastColumn();
      if (lr >= 3 && lc >= 1) {
        listSh.getRange(3, 1, lr - 2, lc)
          .setFontFamily('Noto Sans TC')
          .setHorizontalAlignment('center')
          .setVerticalAlignment('middle');
        listSh.getRange(3, 2, lr - 2, 1).setNumberFormat('yyyy/MM/dd');
      }
      return { ok: true, message: '已統一「📋列表」所有紀錄為 Noto Sans TC、置中對齊與 yyyy/MM/dd 日期格式！' };
    }

    if (id === 'reapplyListDropdowns') {
      var lSh = ss.getSheetByName('📋列表');
      var rSh = ss.getSheetByName('不要碰我!');
      if (!lSh || !rSh) return { ok: false, error: '找不到「📋列表」或「不要碰我!」工作表。' };
      var lHdrs = lSh.getRange(1, 1, 1, lSh.getLastColumn()).getDisplayValues()[0].map(function (x) { return String(x || '').trim(); });
      var rHdrs = rSh.getRange(2, 1, 1, rSh.getLastColumn()).getDisplayValues()[0].map(function (x) { return String(x || '').trim(); });
      var rLast = rSh.getLastRow();
      var lMax = Math.max(lSh.getLastRow() + 50, 200);
      if (lMax > lSh.getMaxRows()) lMax = lSh.getMaxRows();
      var pairs = [
        ['相關服務', ['相關服務', '服務項目', '項目']],
        ['服務對象', ['服務對象', '對象']],
        ['學生年級', ['學生年級', '年級']],
        ['學生身分', ['學生身分', '身分', '學生身份']],
        ['個案來源', ['個案來源', '來源']],
        ['轉介概況', ['轉介概況', '轉介']],
        ['個案類別(主)', ['個案類別(主)', '個案類別( 主)']],
        ['個案類別(副)', ['個案類別(副)']]
      ];
      var applied = 0;
      pairs.forEach(function (pair) {
        var lIdx = lHdrs.indexOf(pair[0]);
        if (lIdx === -1) return;
        var rIdx = -1;
        for (var pi = 0; pi < pair[1].length; pi++) {
          var hit = rHdrs.indexOf(pair[1][pi]);
          if (hit !== -1) { rIdx = hit; break; }
        }
        if (rIdx === -1 || rLast < 3) return;
        var srcRange = rSh.getRange(3, rIdx + 1, rLast - 2, 1);
        var rule = SpreadsheetApp.newDataValidation().requireValueInRange(srcRange, true).setAllowInvalid(true).build();
        lSh.getRange(2, lIdx + 1, lMax - 1, 1).setDataValidation(rule);
        applied++;
      });
      return { ok: true, message: '已依「不要碰我!」重新補回 ' + applied + ' 個欄位的下拉選單驗證！' };
    }

    if (id === 'clearCachesAndFlush') {
      try { CacheService.getDocumentCache().remove('month_sheets_v1'); } catch (_) {}
      try { CacheService.getScriptCache().removeAll(['manifest_main', 'manifest_dev']); } catch (_) {}
      SpreadsheetApp.flush();
      return { ok: true, message: '已清除快取並重新觸發試算表重算！' };
    }

    return { ok: false, error: '未支援的修復動作：' + id };
  } catch (e) {
    return { ok: false, error: '執行修復失敗：' + e.message };
  }
}


// ===== FILE: DiagRecorder.js =====
/**
 * =========================================================================
 * 🐞 問題診斷錄製與去識別化匯出模組（DiagRecorder.js）
 * =========================================================================
 * 設計原則：
 * 1. 預設關閉完整錄製（零負擔）；平常僅於 DocumentCache 暫存最近 25 筆去識別化錯誤。
 * 2. 開啟「完整診斷記錄」後自動 24 小時失效，跨側邊欄與所有彈窗收集操作時間軸與 RPC 軌跡。
 * 3. 嚴格個案隱私去識別化：絕不記錄學生姓名、代號、導師、備註、日曆標題、信箱等文字內容。
 * 4. 所有寫入皆吞除例外，絕不影響老師正常填報或試算表功能。
 * 5. DocumentProperties 不會隨「建立副本」複製，並整合 AdminReset.js 發佈前清理。
 * =========================================================================
 */

var DIAG_PROP_STATE = 'diag_rec_state_v1';
var DIAG_PROP_CHUNK_PREFIX = 'diag_rec_chunk_';
var DIAG_CACHE_UNTIL_KEY = 'diag_until_v1';
var DIAG_CACHE_PASSIVE_KEY = 'diag_passive_errs_v1';
var DIAG_MAX_CHUNKS = 14;
var DIAG_MAX_CHUNK_CHARS = 7800;
var DIAG_MAX_EVENTS = 360;
var DIAG_MAX_PASSIVE_ERRS = 25;
var DIAG_DEFAULT_HOURS = 24;
var DIAG_CONTACT_URL = 'http://bit.ly/GMTrobot';
var DIAG_DEV_EMAIL = '';

var DIAG_SKIP_FNS = {
  getSidebarHeartbeat: true,
  appendDiagEvents: true,
  getDiagRecorderStatus: true,
  setDiagRecorderEnabled: true,
  clearDiagRecorderLogs: true,
  exportDiagReport: true,
  markDiagMoment: true
};

var DIAG_SAFE_KEY_RE = /^(ok|status|mode|sheet|sheetName|view|page|channel|version|count|total|len|length|durationMs|code|httpCode|step|action|type|level|symptom|repairId|enabled|active|hasError|errorCount|warnCount|rowCount|colCount|skipped|imported|updated|deleted|created|tab|isMonth|isWebApp|fn|src|tag|elId)$/i;
var DIAG_SAFE_STD_SHEETS = {
  '🎉歡迎頁': true,
  '🚚搬資料': true,
  '📋列表': true,
  '⌛填報': true,
  '🧮統計': true,
  '📋個別': true,
  '✅資料': true,
  '📢通知': true,
  '不要碰我!': true,
  '⚙️系統設定': true,
  '✅temp': true
};
var DIAG_EMAIL_RE = /[^\s@"'<>]+@[^\s@"'<>]+\.[^\s@"'<>]+/g;

function maskDiagEmails_(str) {
  return String(str || '').replace(DIAG_EMAIL_RE, '<email>');
}

function getSafeSheetLabel_(name, sheetObj) {
  var s = String(name || '').trim();
  if (!s) return '';
  if (DIAG_SAFE_STD_SHEETS[s]) return s;
  if (sheetObj && typeof isMonthReportSheet_ === 'function') {
    try {
      if (isMonthReportSheet_(sheetObj)) return '月報表(' + s.replace(/[^\d年月份._-]/g, '') + ')';
    } catch (_) {}
  }
  if (/^\d{2,4}[-年./]?\d{1,2}月?$/.test(s) || /^月報/.test(s)) {
    return s;
  }
  return '自訂工作表(len=' + s.length + ')';
}

function getDiagState_() {
  var now = Date.now();
  var def = { enabled: false, startedAt: 0, expiresAt: 0 };
  try {
    var cache = CacheService.getDocumentCache();
    var raw = PropertiesService.getDocumentProperties().getProperty(DIAG_PROP_STATE);
    if (!raw) {
      if (cache) cache.put(DIAG_CACHE_UNTIL_KEY, '0', 300);
      return def;
    }
    var st = JSON.parse(raw);
    if (!st || typeof st !== 'object') return def;
    var enabled = !!st.enabled;
    var startedAt = Number(st.startedAt) || 0;
    var expiresAt = Number(st.expiresAt) || 0;
    if (enabled && (!expiresAt || now > expiresAt)) {
      enabled = false;
      expiresAt = 0;
      try {
        PropertiesService.getDocumentProperties().setProperty(
          DIAG_PROP_STATE,
          JSON.stringify({ enabled: false, startedAt: startedAt, expiresAt: 0 })
        );
      } catch (_) {}
    }
    if (cache) cache.put(DIAG_CACHE_UNTIL_KEY, enabled ? String(expiresAt) : '0', 300);
    return { enabled: enabled, startedAt: startedAt, expiresAt: expiresAt };
  } catch (_) {
    return def;
  }
}

function isDiagModeActive_() {
  var now = Date.now();
  try {
    var cache = CacheService.getDocumentCache();
    if (cache) {
      var cached = cache.get(DIAG_CACHE_UNTIL_KEY);
      if (cached !== null && cached !== undefined) {
        var until = Number(cached) || 0;
        return until > now;
      }
    }
  } catch (_) {}
  return getDiagState_().enabled;
}

function sanitizeDiagError_(msg) {
  var s = maskDiagEmails_(String(msg || '').replace(/[\r\n]+/g, ' ').trim());
  if (s.length > 240) s = s.slice(0, 240) + '...';
  return s;
}

function sanitizeDiagLabel_(val, maxLen) {
  var lim = maxLen || 36;
  var s = maskDiagEmails_(String(val || '').replace(/\s+/g, ' ').trim());
  if (s.length > lim) s = s.slice(0, lim) + '…';
  return s;
}

function sanitizeDiagValue_(val, keyName, depth) {
  var d = depth || 0;
  if (val === null || val === undefined) return val;
  var t = typeof val;
  if (t === 'boolean') return val;
  if (t === 'number') return isFinite(val) ? val : String(val);
  if (val instanceof Date) {
    return isNaN(val.getTime()) ? '<InvalidDate>' : val.toISOString().slice(0, 10);
  }
  if (Array.isArray(val)) {
    return '[Array len=' + val.length + ']';
  }
  if (t === 'string') {
    var kn = String(keyName || '');
    if (kn && DIAG_SAFE_KEY_RE.test(kn) && val.length <= 60) {
      return maskDiagEmails_(val);
    }
    return '<str:len=' + val.length + '>';
  }
  if (t === 'object') {
    var keys;
    try { keys = Object.keys(val); } catch (_) { return '[Object]'; }
    if (d >= 2) {
      return '[Object keys=' + keys.length + ']';
    }
    var out = {};
    var limit = Math.min(keys.length, 12);
    for (var i = 0; i < limit; i++) {
      var k = keys[i];
      try {
        if (/^(error|err|errMsg|message)$/i.test(k) && typeof val[k] === 'string') {
          out[k] = sanitizeDiagError_(val[k]);
        } else {
          out[k] = sanitizeDiagValue_(val[k], k, d + 1);
        }
      } catch (_) {
        out[k] = '<unreadable>';
      }
    }
    if (keys.length > limit) out._moreKeys = keys.length - limit;
    return out;
  }
  if (t === 'function') return '[Function]';
  return '<' + t + '>';
}

function sanitizeDiagArgs_(argsLike) {
  if (!argsLike) return [];
  var n = Math.min(argsLike.length || 0, 8);
  var out = [];
  for (var i = 0; i < n; i++) {
    out.push(sanitizeDiagValue_(argsLike[i], '', 0));
  }
  if ((argsLike.length || 0) > n) out.push('...+' + (argsLike.length - n));
  return out;
}

function resolveBackendStack_(stackStr) {
  var raw = String(stackStr || '').trim();
  if (!raw) return '';
  var fileMap = (typeof __DIAG_BACKEND_FILE_MAP__ !== 'undefined' && Array.isArray(__DIAG_BACKEND_FILE_MAP__))
    ? __DIAG_BACKEND_FILE_MAP__
    : [];
  var lines = raw.split(/\r?\n/).slice(0, 10);
  var mapped = lines.map(function (ln) {
    var cleaned = maskDiagEmails_(String(ln || '').trim());
    var m = cleaned.match(/(?:<anonymous>|backend\.js|Function):(\d+):(\d+)\)?$/i)
      || cleaned.match(/\beval\b[^)\n]*?:(\d+):(\d+)\)?$/i)
      || cleaned.match(/\bline\s+(\d+)\b/i);
    if (m && fileMap.length) {
      var lineNo = parseInt(m[1], 10);
      // new Function() wrapper adds 2 header lines in V8
      var adj = lineNo > 2 ? (lineNo - 2) : lineNo;
      for (var i = 0; i < fileMap.length; i++) {
        var f = fileMap[i];
        if (adj >= f.startLine && adj <= f.endLine) {
          var rel = adj - f.startLine + 1;
          cleaned += ' [' + f.file + ':~L' + rel + ']';
          break;
        }
      }
    }
    return cleaned;
  });
  var res = mapped.join('\n');
  if (res.length > 900) res = res.slice(0, 900) + '...';
  return res;
}

function readPassiveErrors_() {
  try {
    var cache = CacheService.getDocumentCache();
    if (!cache) return [];
    var raw = cache.get(DIAG_CACHE_PASSIVE_KEY);
    if (!raw) return [];
    var arr = JSON.parse(raw);
    return Array.isArray(arr) ? arr : [];
  } catch (_) {
    return [];
  }
}

function appendPassiveError_(ev) {
  if (!ev) return;
  try {
    var cache = CacheService.getDocumentCache();
    if (!cache) return;
    var arr = readPassiveErrors_();
    arr.push(ev);
    if (arr.length > DIAG_MAX_PASSIVE_ERRS) {
      arr = arr.slice(arr.length - DIAG_MAX_PASSIVE_ERRS);
    }
    var json = JSON.stringify(arr);
    while (json.length > 48000 && arr.length > 1) {
      arr.shift();
      json = JSON.stringify(arr);
    }
    cache.put(DIAG_CACHE_PASSIVE_KEY, json, 21600);
  } catch (_) {}
}

function readDiagEvents_() {
  try {
    var props = PropertiesService.getDocumentProperties();
    var all = props.getProperties();
    var parts = [];
    for (var i = 0; i < DIAG_MAX_CHUNKS; i++) {
      var val = all[DIAG_PROP_CHUNK_PREFIX + i];
      if (!val) break;
      parts.push(val);
    }
    if (!parts.length) return [];
    var arr = JSON.parse(parts.join(''));
    return Array.isArray(arr) ? arr : [];
  } catch (_) {
    return [];
  }
}

function writeDiagEventsRaw_(events) {
  try {
    var arr = Array.isArray(events) ? events.slice() : [];
    if (arr.length > DIAG_MAX_EVENTS) {
      arr = arr.slice(arr.length - DIAG_MAX_EVENTS);
    }
    var maxTotal = DIAG_MAX_CHUNKS * DIAG_MAX_CHUNK_CHARS;
    var json = JSON.stringify(arr);
    while (json.length > maxTotal && arr.length > 1) {
      var dropCount = Math.max(1, Math.floor(arr.length * 0.1));
      arr.splice(0, dropCount);
      json = JSON.stringify(arr);
    }
    var totalChunks = Math.ceil(json.length / DIAG_MAX_CHUNK_CHARS) || 0;
    var props = PropertiesService.getDocumentProperties();
    for (var i = 0; i < DIAG_MAX_CHUNKS; i++) {
      var key = DIAG_PROP_CHUNK_PREFIX + i;
      if (i < totalChunks) {
        props.setProperty(key, json.slice(i * DIAG_MAX_CHUNK_CHARS, (i + 1) * DIAG_MAX_CHUNK_CHARS));
      } else {
        props.deleteProperty(key);
      }
    }
    return arr.length;
  } catch (_) {
    return 0;
  }
}

function appendDiagEventsInternal_(newEvents) {
  if (!Array.isArray(newEvents) || !newEvents.length) return 0;
  var lock = null;
  var locked = false;
  try {
    lock = LockService.getDocumentLock();
    locked = lock.tryLock(2500);
    if (!locked) return 0;
    var existing = readDiagEvents_();
    for (var i = 0; i < newEvents.length; i++) {
      if (newEvents[i]) existing.push(newEvents[i]);
    }
    return writeDiagEventsRaw_(existing);
  } catch (_) {
    return 0;
  } finally {
    if (locked && lock) {
      try { lock.releaseLock(); } catch (_) {}
    }
  }
}

function sanitizeClientDiagEvent_(raw) {
  if (!raw || typeof raw !== 'object') return null;
  var ev = {
    ts: Number(raw.ts) || Date.now(),
    src: 'fe',
    type: sanitizeDiagLabel_(raw.type || 'event', 28)
  };
  if (raw.view) ev.view = sanitizeDiagLabel_(raw.view, 40);
  if (raw.level) ev.level = sanitizeDiagLabel_(raw.level, 16);
  if (raw.fn) ev.fn = sanitizeDiagLabel_(raw.fn, 56);
  if (raw.ms !== undefined && raw.ms !== null && isFinite(Number(raw.ms))) {
    ev.ms = Math.round(Number(raw.ms));
  }
  if (raw.tag) ev.tag = sanitizeDiagLabel_(raw.tag, 20);
  if (raw.elId) ev.elId = sanitizeDiagLabel_(raw.elId, 48);
  if (raw.label) ev.label = sanitizeDiagLabel_(raw.label, 36);
  if (raw.sheet) ev.sheet = getSafeSheetLabel_(raw.sheet);
  if (raw.err) ev.err = sanitizeDiagError_(raw.err);
  if (raw.stack) {
    var st = maskDiagEmails_(String(raw.stack || '').trim());
    ev.stack = st.length > 700 ? st.slice(0, 700) + '...' : st;
  }
  if (Array.isArray(raw.argsShape)) {
    ev.argsShape = raw.argsShape.slice(0, 8).map(function (x) {
      return sanitizeDiagLabel_(String(x || ''), 30);
    });
  }
  if (raw.note) {
    ev.note = sanitizeDiagLabel_(raw.note, 240);
  }
  return ev;
}

/**
 * 自動包裝所有匯出後端函式（由 scripts/build-dist.js 注入呼叫）
 */
function __diagWrapFn_(fnName, fn) {
  if (typeof fn !== 'function' || DIAG_SKIP_FNS[fnName]) return fn;
  return function () {
    var active = isDiagModeActive_();
    var t0 = Date.now();
    try {
      var res = fn.apply(this, arguments);
      if (active) {
        var isLogicalFail = !!(res && typeof res === 'object' && res.ok === false);
        appendDiagEventsInternal_([{
          ts: Date.now(),
          src: 'be',
          type: isLogicalFail ? 'be_rpc_fail' : 'be_rpc_ok',
          level: isLogicalFail ? 'warn' : 'info',
          fn: fnName,
          ms: Date.now() - t0,
          args: sanitizeDiagArgs_(arguments),
          res: sanitizeDiagValue_(res, 'res', 0),
          err: isLogicalFail ? sanitizeDiagError_(res.error || 'ok=false') : undefined
        }]);
      }
      return res;
    } catch (e) {
      var errEv = {
        ts: Date.now(),
        src: 'be',
        type: 'be_throw',
        level: 'error',
        fn: fnName,
        ms: Date.now() - t0,
        args: sanitizeDiagArgs_(arguments),
        err: sanitizeDiagError_(e && e.message ? e.message : String(e)),
        stack: resolveBackendStack_(e && e.stack ? e.stack : '')
      };
      if (active) {
        appendDiagEventsInternal_([errEv]);
      } else {
        appendPassiveError_(errEv);
      }
      throw e;
    }
  };
}

function buildDiagStatusPayload_() {
  var st = getDiagState_();
  var now = Date.now();
  var remainMin = st.enabled ? Math.max(0, Math.ceil((st.expiresAt - now) / 60000)) : 0;
  var verInfo = { version: 'local', channel: 'local' };
  try {
    if (typeof __getCoreVersionInfo_ === 'function') verInfo = __getCoreVersionInfo_() || verInfo;
  } catch (_) {}
  return {
    ok: true,
    enabled: st.enabled,
    startedAt: st.startedAt,
    expiresAt: st.expiresAt,
    remainMin: remainMin,
    eventCount: readDiagEvents_().length,
    passiveErrCount: readPassiveErrors_().length,
    version: verInfo.version || '未知',
    channel: verInfo.channel || 'main',
    contactUrl: DIAG_CONTACT_URL,
    devEmail: DIAG_DEV_EMAIL
  };
}

function getDiagRecorderStatus() {
  try {
    return buildDiagStatusPayload_();
  } catch (e) {
    return {
      ok: false,
      enabled: false,
      remainMin: 0,
      eventCount: 0,
      passiveErrCount: 0,
      contactUrl: DIAG_CONTACT_URL,
      devEmail: DIAG_DEV_EMAIL,
      error: sanitizeDiagError_(e && e.message)
    };
  }
}

function setDiagRecorderEnabled(enable, hours) {
  try {
    var turnOn = !!enable;
    var durHours = Number(hours);
    if (!isFinite(durHours) || durHours <= 0 || durHours > 168) durHours = DIAG_DEFAULT_HOURS;
    var now = Date.now();
    var stateObj = turnOn
      ? { enabled: true, startedAt: now, expiresAt: now + Math.round(durHours * 3600000) }
      : { enabled: false, startedAt: getDiagState_().startedAt || 0, expiresAt: 0 };

    PropertiesService.getDocumentProperties().setProperty(DIAG_PROP_STATE, JSON.stringify(stateObj));
    try {
      var cache = CacheService.getDocumentCache();
      if (cache) cache.put(DIAG_CACHE_UNTIL_KEY, turnOn ? String(stateObj.expiresAt) : '0', 300);
    } catch (_) {}

    appendDiagEventsInternal_([{
      ts: now,
      src: 'sys',
      type: turnOn ? 'mode_on' : 'mode_off',
      level: 'info',
      note: turnOn ? ('開啟完整診斷記錄（' + durHours + ' 小時）') : '手動暫停完整診斷記錄'
    }]);

    return buildDiagStatusPayload_();
  } catch (e) {
    return { ok: false, error: '切換診斷記錄失敗：' + sanitizeDiagError_(e && e.message) };
  }
}

function appendDiagEvents(clientEvents) {
  try {
    if (!Array.isArray(clientEvents) || !clientEvents.length) {
      return { ok: true, accepted: 0 };
    }
    var active = isDiagModeActive_();
    var slice = clientEvents.slice(0, 60);
    var cleaned = [];
    var passiveAdded = 0;

    for (var i = 0; i < slice.length; i++) {
      var ev = sanitizeClientDiagEvent_(slice[i]);
      if (!ev) continue;
      if (active) {
        cleaned.push(ev);
      } else if (ev.type === 'fe_error' || ev.type === 'fe_unhandled' || ev.type === 'fe_rpc_err' || ev.type === 'fe_rpc_fail') {
        appendPassiveError_(ev);
        passiveAdded++;
      }
    }

    var total = 0;
    if (active && cleaned.length) {
      total = appendDiagEventsInternal_(cleaned);
    }
    return { ok: true, active: active, accepted: active ? cleaned.length : passiveAdded, eventCount: total };
  } catch (_) {
    return { ok: false, accepted: 0 };
  }
}

function markDiagMoment(noteText, viewName, activeSheet) {
  try {
    var note = sanitizeDiagLabel_(noteText || '使用者標記此處異常', 240);
    var ev = {
      ts: Date.now(),
      src: 'user',
      type: 'user_mark',
      level: 'warn',
      view: sanitizeDiagLabel_(viewName || 'ListSidebar.html', 40),
      sheet: getSafeSheetLabel_(activeSheet || ''),
      note: note
    };
    var count = appendDiagEventsInternal_([ev]);
    if (!count && !isDiagModeActive_()) {
      appendPassiveError_(ev);
    }
    return { ok: true, eventCount: count || readDiagEvents_().length, mark: ev };
  } catch (e) {
    return { ok: false, error: '標記失敗：' + sanitizeDiagError_(e && e.message) };
  }
}

function clearDiagRecorderLogs(disableToo) {
  try {
    var props = PropertiesService.getDocumentProperties();
    for (var i = 0; i < DIAG_MAX_CHUNKS; i++) {
      props.deleteProperty(DIAG_PROP_CHUNK_PREFIX + i);
    }
    if (disableToo !== false) {
      props.setProperty(DIAG_PROP_STATE, JSON.stringify({ enabled: false, startedAt: 0, expiresAt: 0 }));
    }
    try {
      var cache = CacheService.getDocumentCache();
      if (cache) {
        cache.remove(DIAG_CACHE_PASSIVE_KEY);
        if (disableToo !== false) cache.put(DIAG_CACHE_UNTIL_KEY, '0', 300);
      }
    } catch (_) {}
    return buildDiagStatusPayload_();
  } catch (e) {
    return { ok: false, error: '清除失敗：' + sanitizeDiagError_(e && e.message) };
  }
}

function collectDiagSnapshot_(ss, tz) {
  var snap = {
    timeZone: tz,
    activeSheet: '',
    sheets: [],
    triggers: [],
    sysConfigKeys: [],
    formulaErrors: []
  };

  try {
    var activeSh = ss.getActiveSheet();
    if (activeSh) snap.activeSheet = getSafeSheetLabel_(activeSh.getName(), activeSh);
  } catch (_) {}

  try {
    var allSheets = ss.getSheets();
    snap.sheets = allSheets.map(function (sh) {
      return {
        name: getSafeSheetLabel_(sh.getName(), sh),
        hidden: !!sh.isSheetHidden(),
        lastRow: sh.getLastRow(),
        lastCol: sh.getLastColumn(),
        maxRows: sh.getMaxRows(),
        maxCols: sh.getMaxColumns()
      };
    });
  } catch (_) {}

  try {
    var trigs = ScriptApp.getProjectTriggers();
    snap.triggers = trigs.map(function (t) {
      var et = '';
      try { et = String(t.getEventType()); } catch (_) {}
      return { handler: t.getHandlerFunction(), eventType: et };
    });
  } catch (_) {}

  try {
    var sysSh = ss.getSheetByName('⚙️系統設定');
    if (sysSh && sysSh.getLastRow() >= 2) {
      var kVals = sysSh.getRange(2, 1, Math.min(sysSh.getLastRow() - 1, 80), 1).getDisplayValues();
      snap.sysConfigKeys = kVals
        .map(function (r) { return String(r[0] || '').trim(); })
        .filter(Boolean)
        .map(function (k) { return k.slice(0, 48); });
    }
  } catch (_) {}

  try {
    if (typeof scanSheetFormulaErrors_ === 'function') {
      var coreList = (typeof SHEET_DOCTOR_CORE_SHEETS !== 'undefined' && Array.isArray(SHEET_DOCTOR_CORE_SHEETS))
        ? SHEET_DOCTOR_CORE_SHEETS
        : ['📋列表', '✅資料', '⌛填報', '🧮統計', '📋個別', '不要碰我!'];
      var hits = [];
      for (var i = 0; i < coreList.length && hits.length < 20; i++) {
        var shObj = ss.getSheetByName(coreList[i]);
        if (!shObj) continue;
        var shHits = scanSheetFormulaErrors_(shObj, 260, 26) || [];
        for (var j = 0; j < shHits.length && hits.length < 20; j++) {
          hits.push({
            sheet: getSafeSheetLabel_(shHits[j].sheet, shObj),
            a1: shHits[j].a1,
            error: shHits[j].error,
            hasFormula: !!shHits[j].hasFormula
          });
        }
      }
      snap.formulaErrors = hits;
    }
  } catch (_) {}

  return snap;
}

function formatDiagTime_(ts, tz) {
  try {
    return Utilities.formatDate(new Date(ts), tz || 'Asia/Taipei', 'yyyy-MM-dd HH:mm:ss');
  } catch (_) {
    return new Date(ts).toISOString();
  }
}

function exportDiagReport(userNote, clientEnv, clientBufferedEvents) {
  try {
    // 1. 先併入前端尚未 flush 的緩衝事件
    if (Array.isArray(clientBufferedEvents) && clientBufferedEvents.length) {
      var activeNow = isDiagModeActive_();
      var extra = [];
      clientBufferedEvents.slice(0, 60).forEach(function (raw) {
        var ev = sanitizeClientDiagEvent_(raw);
        if (!ev) return;
        if (activeNow) extra.push(ev);
        else if (ev.type === 'fe_error' || ev.type === 'fe_unhandled' || ev.type === 'fe_rpc_err' || ev.type === 'fe_rpc_fail') {
          appendPassiveError_(ev);
        }
      });
      if (activeNow && extra.length) appendDiagEventsInternal_(extra);
    }

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var tz = 'Asia/Taipei';
    try { tz = ss.getSpreadsheetTimeZone() || 'Asia/Taipei'; } catch (_) {}

    var status = buildDiagStatusPayload_();
    var snap = collectDiagSnapshot_(ss, tz);
    var safeUserNote = maskDiagEmails_(String(userNote || '').trim()).slice(0, 800);
    var safeEnv = sanitizeDiagValue_(clientEnv || {}, 'env', 0);
    if (clientEnv && typeof clientEnv === 'object') {
      safeEnv = {
        ua: maskDiagEmails_(String(clientEnv.ua || '')).slice(0, 160),
        viewport: sanitizeDiagLabel_(clientEnv.viewport || '', 30),
        lang: sanitizeDiagLabel_(clientEnv.lang || '', 20),
        view: sanitizeDiagLabel_(clientEnv.view || '', 40),
        isWebApp: !!clientEnv.isWebApp
      };
    }

    // 2. 合併完整事件＋被動錯誤並依時間排序去重
    var rawTimeline = readDiagEvents_().concat(readPassiveErrors_());
    var seen = {};
    var timeline = [];
    rawTimeline.forEach(function (ev) {
      if (!ev || typeof ev !== 'object') return;
      var k = String(ev.ts || 0) + '|' + String(ev.src || '') + '|' + String(ev.type || '') + '|' + String(ev.fn || '') + '|' + String(ev.err || ev.note || ev.label || '');
      if (seen[k]) return;
      seen[k] = true;
      timeline.push(ev);
    });
    timeline.sort(function (a, b) { return (Number(a.ts) || 0) - (Number(b.ts) || 0); });

    var marks = timeline.filter(function (e) { return e.type === 'user_mark'; });
    var errors = timeline.filter(function (e) {
      return e.level === 'error' || e.type === 'be_throw' || e.type === 'fe_error' || e.type === 'fe_unhandled' || e.type === 'fe_rpc_err' || e.type === 'be_rpc_fail' || e.type === 'fe_rpc_fail';
    });

    var now = new Date();
    var stampFile = Utilities.formatDate(now, tz, 'yyyyMMdd_HHmm');
    var stampHuman = Utilities.formatDate(now, tz, 'yyyy-MM-dd HH:mm:ss');
    var fileName = '輔導工作填報工具_診斷記錄_' + stampFile + '.txt';

    var lines = [];
    lines.push('================================================================');
    lines.push('輔住你輔導資源大平台 — 輔導工作填報工具 診斷記錄（已去識別化）');
    lines.push('================================================================');
    lines.push('匯出時間：' + stampHuman + '（時區：' + tz + '）');
    lines.push('系統版本：v' + status.version + '（頻道：' + status.channel + '）');
    lines.push('完整錄製：' + (status.enabled ? ('開啟中（剩約 ' + status.remainMin + ' 分鐘）') : '關閉（含歷史／被動錯誤記錄）'));
    lines.push('事件總數：' + timeline.length + ' 筆（手動標記 ' + marks.length + ' 筆、異常事件 ' + errors.length + ' 筆）');
    lines.push('目前工作表：' + (snap.activeSheet || '未知'));
    if (safeEnv && safeEnv.viewport) {
      lines.push('瀏覽器視窗：' + safeEnv.viewport + (safeEnv.lang ? (' / ' + safeEnv.lang) : ''));
    }
    lines.push('隱私保護聲明：本檔已自動遮罩學生姓名、代號、導師、備註與 Email，請安心檢視。');
    lines.push('');
    lines.push('【使用者補充說明】');
    lines.push(safeUserNote || '（未填寫）');
    lines.push('');
    lines.push('【試算表結構與公式健檢摘要】');
    lines.push('核心／工作表數量：' + snap.sheets.length + ' 張');
    lines.push('公式錯誤掃描：' + (snap.formulaErrors.length
      ? snap.formulaErrors.map(function (h) { return h.sheet + '!' + h.a1 + '(' + h.error + ')'; }).join('、')
      : '未發現公式錯誤'));
    lines.push('觸發器數量：' + snap.triggers.length + ' 個（' + (snap.triggers.map(function (t) { return t.handler; }).join('、') || '無') + '）');
    lines.push('系統設定 Keys：' + (snap.sysConfigKeys.join('、') || '無'));

    if (marks.length) {
      lines.push('');
      lines.push('【手動標記異常時間點】');
      marks.forEach(function (m, idx) {
        lines.push((idx + 1) + '. [' + formatDiagTime_(m.ts, tz) + '] ' + (m.sheet ? ('[' + m.sheet + '] ') : '') + (m.note || ''));
      });
    }

    if (errors.length) {
      lines.push('');
      lines.push('【關鍵錯誤與失敗事件（最多列最後 20 筆）】');
      errors.slice(-20).forEach(function (er, idx) {
        var head = (idx + 1) + '. [' + formatDiagTime_(er.ts, tz) + '] ' + (er.src || '') + '/' + (er.type || '');
        if (er.fn) head += ' ' + er.fn + (er.ms !== undefined ? (' (' + er.ms + 'ms)') : '');
        if (er.err) head += ' → ' + er.err;
        else if (er.label) head += ' → ' + er.label;
        lines.push(head);
        if (er.stack) {
          lines.push('   Stack: ' + String(er.stack).replace(/\n/g, '\n          '));
        }
      });
    }

    lines.push('');
    lines.push('【最近操作與 RPC 時間軸（最多列最後 40 筆）】');
    timeline.slice(-40).forEach(function (ev) {
      var seg = '[' + formatDiagTime_(ev.ts, tz) + '] ' + (ev.src || '') + '/' + (ev.type || '');
      if (ev.view) seg += ' @' + ev.view;
      if (ev.fn) seg += ' ' + ev.fn;
      if (ev.ms !== undefined) seg += ' (' + ev.ms + 'ms)';
      if (ev.elId) seg += ' #' + ev.elId;
      if (ev.label) seg += ' "' + ev.label + '"';
      if (ev.note) seg += ' — ' + ev.note;
      if (ev.err) seg += ' ERR=' + ev.err;
      lines.push(seg);
    });

    var payloadObj = {
      schema: 'counseling-helper-diag-v1',
      platform: '輔住你輔導資源大平台',
      tool: '輔導工作填報工具',
      exportedAt: stampHuman,
      version: status.version,
      channel: status.channel,
      recordingEnabled: status.enabled,
      userNote: safeUserNote,
      clientEnv: safeEnv,
      snapshot: snap,
      events: timeline
    };

    lines.push('');
    lines.push('=== STRUCTURED_DIAG_JSON_BEGIN ===');
    lines.push(JSON.stringify(payloadObj));
    lines.push('=== STRUCTURED_DIAG_JSON_END ===');

    var shortSummary = [
      '【輔導工作填報工具 — 問題回報摘要】',
      '版本：v' + status.version + '（' + status.channel + '）',
      '時間：' + stampHuman,
      '目前工作表：' + (snap.activeSheet || '未知'),
      '事件／異常：' + timeline.length + ' 筆／' + errors.length + ' 筆（公式錯誤 ' + snap.formulaErrors.length + ' 處）',
      '問題描述：' + (safeUserNote || '（未填寫）'),
      '（完整去識別化診斷檔已下載：' + fileName + '，請夾帶或貼上此檔案）'
    ].join('\n');

    return {
      ok: true,
      fileName: fileName,
      textContent: lines.join('\n'),
      shortSummary: shortSummary,
      eventCount: timeline.length,
      errorCount: errors.length,
      formulaErrorCount: snap.formulaErrors.length,
      devEmail: DIAG_DEV_EMAIL,
      contactUrl: DIAG_CONTACT_URL
    };
  } catch (e) {
    return { ok: false, error: '匯出診斷報告失敗：' + sanitizeDiagError_(e && e.message) };
  }
}


// ===== FILE: 巨集.js =====
/** @OnlyCurrentDoc */

// ========================================================================
// === UI 與選單設定 (UI & Menu Setup) ===
// ========================================================================


function onOpen(e) {
  SpreadsheetApp.getUi().createMenu('✅月報表巨集')
    .addItem('🔃篩本學期', 'thissemester')
    .addItem('１✨新月報表', 'newmonth')
    .addItem('２✒️填月報表', 'fillinmonth')
    .addItem('３🖨️印月報表', 'printmonth')
    .addItem('４🖨️✒️印完又填', 'fillinmonthafterprint')
    .addToUi();
}

// ========================================================================
// === 工作表通用操作與其他巨集 (Sheet Operations & Other Macros) ===
// ========================================================================

function sort_list() {
  var spreadsheet = SpreadsheetApp.getActive();
  var sheet = spreadsheet.getActiveSheet();
  sheet.sort(2, true); // 按第 2 欄升序排序
  Logger.log("工作表 '" + sheet.getName() + "' 已按第 2 欄排序。");
}

// 🌟 共用 Material 3 HTML 彈出視窗（取代原生 ui.alert 與舊版彈窗）
function showM3Modal_(opts) {
  var cfg = opts || {};
  var tpl = __createRemoteTemplate_('M3Modal');
  tpl.configJson = JSON.stringify({
    tone: cfg.tone || 'teal',
    icon: cfg.icon || 'check_circle',
    title: cfg.title || '系統通知',
    message: cfg.message || '',
    bodyHtml: cfg.bodyHtml || '',
    alignLeft: !!cfg.alignLeft,
    primaryLabel: cfg.primaryLabel || '我知道了',
    buttons: cfg.buttons || null
  });
  var w = cfg.width || 420;
  var h = cfg.height || 320;
  var html = tpl.evaluate().setWidth(w).setHeight(h);
  SpreadsheetApp.getUi().showModalDialog(html, ' ');
}

function newmonth() {
  var spreadsheet = SpreadsheetApp.getActive();
  var tempSheet = spreadsheet.getSheetByName('✅temp');

  if (!tempSheet) {
    showM3Modal_({ tone: 'error', icon: 'error', title: '找不到範本工作表', message: '找不到名為「✅temp」的範本工作表，請先確認範本是否存在。' });
    return;
  }

  var baseNewSheetName = '新✅月報表';
  var actualNewSheetName = baseNewSheetName;
  var counter = 1;

  while (spreadsheet.getSheetByName(actualNewSheetName)) {
    actualNewSheetName = baseNewSheetName + " (" + counter + ")";
    counter++;
  }

  var newSheet = tempSheet.copyTo(spreadsheet).setName(actualNewSheetName);
  spreadsheet.setActiveSheet(newSheet);

  try {
    newLOCK();
    Logger.log("已在工作表 '" + actualNewSheetName + "' 上執行 newLOCK 保護設定。");
  } catch(e) {
    Logger.log("在工作表 '" + actualNewSheetName + "' 上執行 newLOCK() 時發生錯誤: " + e.message);
  }

  SpreadsheetApp.flush();

  var tpl = __createRemoteTemplate_('MonthStartModal');
  tpl.sheetName = actualNewSheetName;
  var htmlOutput = tpl.evaluate().setWidth(440).setHeight(390);
  SpreadsheetApp.getUi().showModalDialog(htmlOutput, ' ');
}

/**
 * 在當前活動工作表上設定保護規則 (快速模式，但修改工作表名稱可能有警告)。
 */
function newLOCK() {
  var spreadsheet = SpreadsheetApp.getActive();
  var sheet = spreadsheet.getActiveSheet(); 
  var ui = SpreadsheetApp.getUi();
  try {
    SpreadsheetApp.getActiveSpreadsheet().toast("開始設定保護 (快速模式)...", "處理中", 3);
    var existingProtections = sheet.getProtections(SpreadsheetApp.ProtectionType.SHEET);
    for (var i = 0; i < existingProtections.length; i++) { if (existingProtections[i].canEdit()) { existingProtections[i].remove(); }}
    var existingRangeProtections = sheet.getProtections(SpreadsheetApp.ProtectionType.RANGE);
    for (var i = 0; i < existingRangeProtections.length; i++) { if (existingRangeProtections[i].canEdit()) { existingRangeProtections[i].remove(); }}
    Logger.log("已嘗試移除工作表 '" + sheet.getName() + "' 上所有舊的保護設定。");
    SpreadsheetApp.flush(); 
    var protection = sheet.protect().setDescription("全工作表內容保護 - 警告模式");
    Logger.log("已在工作表 '" + sheet.getName() + "' 設定工作表級別保護。");
    protection.setWarningOnly(true);
    Logger.log("已將工作表保護設為警告模式。");
    var unprotectedA1Strings = [
      'F4:F6', 'F8', 'L8', 
      'H46:H95', 'L46:M95', 'I99:K149', 
      'E153:F183', 'H153:I183', 'K153:L183', 
      'F186:G216', 'J186:K216', 'G219:L248', 
      'G251:L280', 'E283:L312', 'J315:L346', 
      'E349:L368', 'E371:L390', 'E393:L412'
    ];
    var unprotectedRanges = unprotectedA1Strings.map(function(a1) {
      try { return sheet.getRange(a1); } 
      catch (e) { Logger.log("獲取不保護範圍 '" + a1 + "' 時發生錯誤: " + e.message + " - 此範圍將被忽略。"); return null; }
    }).filter(function(range) { return range !== null; });
    if (unprotectedRanges.length > 0) {
      protection.setUnprotectedRanges(unprotectedRanges);
      Logger.log("已設定 " + unprotectedRanges.length + " 個完全不保護的子範圍。");
    } else { Logger.log("沒有有效的完全不受保護範圍可設定。");}
    sheet.getRange('E3').activate(); 
    SpreadsheetApp.getActiveSpreadsheet().toast("保護設定完成！", "完成", 5);
    Logger.log("工作表 '" + sheet.getName() + "' 保護已設定 (快速模式)。");
  } catch (e) {
    Logger.log("newLOCK 在工作表 '" + sheet.getName() + "' 執行時發生嚴重錯誤: " + e.message + "\n" + e.stack);
    throw new Error("newLOCK 執行失敗: " + e.message);
  }
}

// 注意：你提供的 LOCK() 函數與 newLOCK() 不同，予以保留
function LOCK() {
  var rangesToProtect = [
    'A:D', 'A1:M2', 'G3:M5', 'E6:L6', 'E7', 'G7:K7', 'M6:M43', 'E8:L44', 'E45:G94', 
    'I45:K94', 'E95:L97', 'E98:H148', 'L97:M148', 'M95:M96', 'E149:L151', 'G152:G182', 
    'J152:J182', 'E183:L184', 'E185:E215', 'H185:I215', 'L185:L215', 'E216:L217', 
    'E218:F247', 'E248:L249', 'E250:F279', 'E280:L281', 'E312:L313', 'E314:I345', 
    'E346:L347', 'E368:L369', 'E390:L391', 'E412:L415', 'M149:M415'
  ];
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  rangesToProtect.forEach(function(range) {
    var protection = sheet.getRange(range).protect();
    protection.setWarningOnly(true);
  });
}

/**
 * 原始的 fillinmonth 函數：設定篩選器和展開群組，並在最後顯示提示視窗。
 */
function fillinmonth() {
  var ui = SpreadsheetApp.getUi(); 
  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = spreadsheet.getActiveSheet();
  var currentSheetName = sheet.getName();
  try {
    SpreadsheetApp.getActiveSpreadsheet().toast('正在設定篩選與群組...', '處理中', 3);
    Logger.log("執行 fillinmonth (原始版) 於工作表: " + currentSheetName);
    try {
      var rowGroup = sheet.getRowGroup(6, 1);
      if (rowGroup) { rowGroup.expand(); Logger.log("已展開 '" + currentSheetName + "' 第6列群組。");} 
      else { Logger.log("工作表 '" + currentSheetName + "' 的第6列沒有找到可展開的群組。");}
    } catch (e) { Logger.log("在 '" + currentSheetName + "' 展開第6列群組時發生錯誤: " + e.message);}
    var filter = sheet.getFilter();
    if (filter) {
      try {
        var criteriaClear = SpreadsheetApp.newFilterCriteria().build();
        filter.setColumnFilterCriteria(2, criteriaClear);
        var criteriaHideCol1_A = SpreadsheetApp.newFilterCriteria().setHiddenValues(['', '有資料', '待填', '結構', '絕對結構', '無資料']).build();
        filter.setColumnFilterCriteria(1, criteriaHideCol1_A);
        var criteriaHideCol1_B = SpreadsheetApp.newFilterCriteria().setHiddenValues(['無資料']).build();
        filter.setColumnFilterCriteria(1, criteriaHideCol1_B);
        Logger.log("已在工作表 '" + currentSheetName + "' 設定篩選條件。");
      } catch (e) { Logger.log("在 '" + currentSheetName + "' 設定篩選條件時發生錯誤: " + e.message);}
    } else { Logger.log("工作表 '" + currentSheetName + "' 上沒有篩選器，無法設定過濾條件。");}
    try { sheet.getRange('A4').activate(); } 
    catch (e) { Logger.log("在 '" + currentSheetName + "' 激活 A4 時發生錯誤: " + e.message);}
    SpreadsheetApp.flush(); 
    Logger.log("fillinmonth (原始版) 核心邏輯執行完畢。");
    SpreadsheetApp.getActiveSpreadsheet().toast('篩選與群組設定完成!', '完成', 5);
    showM3Modal_({
      tone: 'teal',
      icon: 'edit_note',
      title: '啟動填寫狀態完成！',
      message: '已展開資料列並篩選出本月需填寫項目，現在可以直接在右側「月報表小助手」分區填寫！',
      primaryLabel: '開始填寫',
      width: 420,
      height: 315
    });
  } catch (e) {
    Logger.log("fillinmonth (原始版) 執行時發生主要錯誤: " + e.message + "\n" + e.stack);
    SpreadsheetApp.getActiveSpreadsheet().toast('操作失敗，請檢查日誌。', '錯誤', 5);
    showM3Modal_({ tone: 'error', icon: 'error', title: '啟動填寫狀態失敗', message: e.message });
  }
}

/**
 * 在列印後準備填寫狀態：刪除圖片、執行篩選/群組、插入圖片、設定條件格式，並顯示提示。
 */
function fillinmonthafterprint() {
  var ui = SpreadsheetApp.getUi();
  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = spreadsheet.getActiveSheet();
  var currentSheetName = sheet.getName();
  try {
    SpreadsheetApp.getActiveSpreadsheet().toast('正在啟動填寫狀態...', '處理中', -1); 
    try {
      Logger.log("fillinmonthafterprint: 準備在 '" + currentSheetName + "' 上刪除圖片...");
      deleteAllOverGridImagesOnActiveSheet(); 
      SpreadsheetApp.flush();
      Logger.log("fillinmonthafterprint: '" + currentSheetName + "' 上的圖片已嘗試默默刪除。");
    } catch (e) { Logger.log("fillinmonthafterprint: 刪除圖片時發生錯誤: " + e.message); }
    SpreadsheetApp.getActiveSpreadsheet().toast('舊圖片已移除...', '進度', 2);
    try {
      Logger.log("fillinmonthafterprint: 正在執行原有篩選與群組設定...");
      try { 
        var rowGroup = sheet.getRowGroup(6, 1);
        if (rowGroup) rowGroup.expand(); else Logger.log("第6列沒有找到群組可展開。");
      } catch(err){ Logger.log("展開第6列群組時出錯: " + err.message); }
      var filter = sheet.getFilter();
      if (filter) {
        var criteriaClear = SpreadsheetApp.newFilterCriteria().build();
        filter.setColumnFilterCriteria(2, criteriaClear);
        var criteriaHideCol1_A = SpreadsheetApp.newFilterCriteria().setHiddenValues(['', '有資料', '待填', '結構', '絕對結構', '無資料']).build();
        filter.setColumnFilterCriteria(1, criteriaHideCol1_A);
        var criteriaHideCol1_B = SpreadsheetApp.newFilterCriteria().setHiddenValues(['無資料']).build();
        filter.setColumnFilterCriteria(1, criteriaHideCol1_B);
        Logger.log("篩選器條件已設定。");
      } else { Logger.log("fillinmonthafterprint: 工作表 '" + currentSheetName + "' 上沒有篩選器，無法設定。");}
      sheet.getRange('A4').activate(); 
      Logger.log("fillinmonthafterprint: 原有篩選與群組設定完成。");
    } catch (e) { Logger.log("fillinmonthafterprint: 執行原有篩選與群組程式碼時發生錯誤: " + e.message); }
    SpreadsheetApp.getActiveSpreadsheet().toast('篩選與群組設定完成...', '進度', 2);
    try {
      Logger.log("fillinmonthafterprint: 準備在 '" + currentSheetName + "' 上插入圖片按鈕...");
      addInteractiveImages(); 
      Logger.log("fillinmonthafterprint: 圖片按鈕已嘗試插入。");
    } catch (e) { Logger.log("fillinmonthafterprint: 插入圖片時發生錯誤: " + e.message); }
    try {
      SpreadsheetApp.getActiveSpreadsheet().toast('正在設定條件格式...', '進度', 2);
      var rangesToFormatA1 = [
        'F8','L8','H46:H95','L46:L95','I99:K149','E153:F183','H153:I183','K153:L183',
        'F186:G216','J186:K216','G219:L248','G251:L280','E283:L312','J315:L346',
        'E349:L368','E371:L390','E393:L412'
      ];
      if (rangesToFormatA1.length > 0) {
        var rangeList = sheet.getRangeList(rangesToFormatA1);
        var rangeObjects = rangeList.getRanges(); 
        if (rangeObjects && rangeObjects.length > 0) {
          var rule = SpreadsheetApp.newConditionalFormatRule().whenCellEmpty().setBackground("#f4cccc").setRanges(rangeObjects).build();
          var rules = sheet.getConditionalFormatRules(); 
          rules.push(rule);
          sheet.setConditionalFormatRules(rules); 
          Logger.log("已在工作表 '" + currentSheetName + "' 設定 " + rangeObjects.length + " 個範圍的條件格式。");
        } else { Logger.log("在工作表 '" + currentSheetName + "' 中沒有有效的範圍可供設定條件格式。");}
      } else { Logger.log("沒有定義條件格式的範圍。");}
      SpreadsheetApp.getActiveSpreadsheet().toast('條件格式設定完成。', '進度', 3);
    } catch (e) {
      Logger.log("fillinmonthafterprint: 設定條件格式時發生錯誤: " + e.message + "\n" + e.stack);
      showM3Modal_({ tone: 'error', icon: 'warning', title: '條件格式設定錯誤', message: e.message });
    }
    SpreadsheetApp.flush();
    SpreadsheetApp.getActiveSpreadsheet().toast('準備完成！', '完成', 5);
    showM3Modal_({
      tone: 'teal',
      icon: 'restart_alt',
      title: '已還原為填寫狀態！',
      message: '已重新展開篩選列與條件格式，可以繼續在側邊欄或工作表修改資料。',
      primaryLabel: '繼續填寫',
      width: 420,
      height: 315
    });
  } catch (e) {
    Logger.log("fillinmonthafterprint 執行時發生主要錯誤: " + e.message + "\n" + e.stack);
    SpreadsheetApp.getActiveSpreadsheet().toast('操作失敗，請檢查日誌。', '錯誤', 5);
    showM3Modal_({ tone: 'error', icon: 'error', title: '還原填寫狀態失敗', message: e.message });
  }
}

function printmonth() {
  var ui = SpreadsheetApp.getUi();
  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = spreadsheet.getActiveSheet();
  try {
    SpreadsheetApp.getActiveSpreadsheet().toast('正在準備列印格式...', '處理中', -1); 
    var criteria = SpreadsheetApp.newFilterCriteria().setHiddenValues(['無資料']).build();
    var filter = sheet.getFilter();
    if (filter) { 
      filter.setColumnFilterCriteria(1, criteria);
      filter.setColumnFilterCriteria(2, criteria);
      Logger.log("已在工作表 '" + sheet.getName() + "' 設定篩選條件。");
    } else { Logger.log("工作表 '" + sheet.getName() + "' 上沒有找到篩選器，跳過篩選設定。");}
    try { sheet.getColumnGroup(5, 1).collapse(); } catch(e) { Logger.log("無法收合第5欄的欄群組: " + e.message); }
    try { sheet.getRowGroup(6, 1).collapse(); } catch(e) { Logger.log("無法收合第6列的列群組: " + e.message); }
    try { sheet.getColumnGroup(13, 1).collapse(); } catch(e) { Logger.log("無法收合第13欄的欄群組: " + e.message); }
    sheet.clearConditionalFormatRules();
    Logger.log("已清除工作表 '" + sheet.getName() + "' 上的所有條件格式規則。");
    SpreadsheetApp.flush(); 
    var images = sheet.getImages();
    if (images.length > 0) {
      Logger.log("在工作表 '" + sheet.getName() + "' 上找到 " + images.length + " 張位於儲存格上方的圖片。準備刪除...");
      SpreadsheetApp.getActiveSpreadsheet().toast('正在刪除圖片...', '處理中', 5);
      for (var i = 0; i < images.length; i++) { images[i].remove(); }
      Logger.log("所有位於儲存格上方的圖片已刪除。");
    } else { Logger.log("工作表 '" + sheet.getName() + "' 上沒有找到位於儲存格上方的圖片。");}
    SpreadsheetApp.flush(); 
    SpreadsheetApp.getActiveSpreadsheet().toast('準備完成！', '提示', 5);
    showM3Modal_({
      tone: 'teal',
      icon: 'print',
      title: '工作表列印準備完成！',
      message: '已隱藏空白列與待填底色。\n您可點選上方列印符號列印，或直接使用側邊欄「預覽與列印月報表（PDF）」。',
      width: 430,
      height: 365,
      buttons: [
        { label: '了解了！去列印', icon: 'print', style: 'primary', action: 'close' },
        { label: '等一下！還要繼續填寫', icon: 'edit_note', style: 'tonal', action: 'run', fnName: 'fillinmonthafterprint' }
      ]
    });
  } catch (e) {
    Logger.log("printmonth 執行時發生錯誤: " + e.message + "\n" + e.stack);
    SpreadsheetApp.getActiveSpreadsheet().toast('操作失敗，請檢查日誌', '錯誤', 5);
    showM3Modal_({ tone: 'error', icon: 'error', title: '準備列印格式失敗', message: e.message });
  }
}

function thissemester() {
  var spreadsheet = SpreadsheetApp.getActive();
  var sheet = spreadsheet.getActiveSheet();
  spreadsheet.getRange('A23').activate(); 
  var criteria = SpreadsheetApp.newFilterCriteria().whenTextEqualTo('本學期').build();
  var filter = sheet.getFilter();
  if (filter) {
    filter.setColumnFilterCriteria(1, criteria); 
  } else {
    Logger.log("工作表 " + sheet.getName() + " 沒有篩選器，無法套用 '本學期' 篩選。");
  }
}


// =================================================================================================
// === 功能一：製作新檔案並下載 (AutoUpload) ===
// =================================================================================================

/**
 * 主函數（新版）：點按工作表上的「一鍵填報」按鈕時，切換至「⌛填報」並開啟新版「填報小助手」側邊欄，
 * 讓使用者於輸出前檢視統計、補齊 17.其他 / 19.其他說明，再一鍵產出 Excel。
 */
function AutoUpload() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var fillSheet = ss.getSheetByName('⌛填報');
  if (fillSheet) {
    ss.setActiveSheet(fillSheet);
  }
  ss.toast('已開啟新版「填報小助手」，請確認設定與其他說明後點擊「一鍵填報」！', '⌛ 填報小助手', 5);
  openSidebar();
}

// --- AutoUpload 輔助函數 ---
function checkPermissions_AU(allSources) { 
  var failedSources = [];
  allSources.forEach(function(sourceInfo) {
    try {
      Logger.log("  AutoUpload > 正在檢查: " + sourceInfo.name);
      SpreadsheetApp.openById(sourceInfo.id); 
    } catch (e) {
      Logger.log("    AutoUpload >> 失敗! " + sourceInfo.name + " (" + e.message + ")");
      failedSources.push(sourceInfo); 
    }
  });
  return failedSources;
}

function showMultiplePermissionErrorsDialog_AU(failedSources) { 
  var nameList = failedSources.map(s => `「${s.name}」`).join('、');
  var buttonHtml = failedSources.map(s => `<a href="${s.url}" target="_blank" class="button">🔗 前往「${s.name}」試算表</a>`).join('');
  var htmlContent = `
    <!DOCTYPE html><html><head><base target="_top">
    <link rel="preconnect" href="https://fonts.googleapis.com"><link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
    <link href="https://fonts.googleapis.com/css2?family=Noto+Sans+TC:wght@400;700&display=swap" rel="stylesheet">
    <style> body { font-family: 'Noto Sans TC', sans-serif; padding: 15px 25px; line-height: 1.7; } h2 { color: #D32F2F; border-bottom: 2px solid #D32F2F; padding-bottom: 5px; display: flex; align-items: center; font-weight: 700; } h2 span { margin-left: 10px; } p { margin: 10px 0; } b { color: #333; font-weight: 700; } strong { font-weight: 700; } a.button { display: block; padding: 10px 15px; margin: 10px 0; background-color: #ea9999; color: white !important; text-decoration: none; border-radius: 5px; font-size: 14px; text-align: center; transition: background-color 0.2s ease; box-shadow: 0 2px 4px rgba(0,0,0,0.1); } a.button:hover { background-color: #e06666; text-decoration: none; color: white !important; } button { font-family: 'Noto Sans TC', sans-serif; padding: 10px 18px; border: none; background-color: #D32F2F; color: white; border-radius: 5px; cursor: pointer; float: right; margin-top: 15px; font-size: 14px; } button:hover { background-color: #C62828; } small { color: #888; font-size: 12px; display: block; margin-top: 15px; } </style>
    </head><body> <h2>⚠️<span>存取錯誤！處理已中止！</span></h2> <p>無法存取以下試算表：<b>${nameList}</b></p> <p>您<strong>尚未取得該試算表的檢視權限</strong>，或是網址有誤。</p> <p>請點擊下方按鈕前往該試算表，確認網址是否正確，並向擁有者要求權限：</p> ${buttonHtml} <p><small><b>注意：</b>要求權限後，您需要關閉此視窗，等待權限生效後，<b>重新執行一次</b>完整的腳本。<b>本次執行已停止。</b></small></p> <br/><br/> <button onclick="google.script.host.close()">關閉</button> </body></html>`;
  var htmlOutput = HtmlService.createHtmlOutput(htmlContent).setWidth(550).setHeight(300 + failedSources.length * 50); 
  SpreadsheetApp.getUi().showModalDialog(htmlOutput, '處理錯誤 - 已停止');
}

function copyAndAppendData_AU(allSources, targetSpreadsheetId) { 
  var targetSpreadsheet = SpreadsheetApp.openById(targetSpreadsheetId); 
  var isFirstSheet = true; 
  for (var i = 0; i < allSources.length; i++) {
    var sourceInfo = allSources[i];
    try {
      var currentSS = SpreadsheetApp.openById(sourceInfo.id); 
      Logger.log("AutoUpload：正在處理來源: " + sourceInfo.name);
      var targetSheetForServices = "表A-2-輔導教師-相關服務";
      var targetSheetForCases = "表A-1-輔導教師-當月個案";
      var sourceSheetName = "⌛填報"; 
      if (isFirstSheet) {
        Logger.log("  AutoUpload > 執行第一個來源的固定位置貼上...");
        copyValues_AU(currentSS, targetSpreadsheet, sourceSheetName, "C16:J227", targetSheetForServices, "A5");
        copyValues_AU(currentSS, targetSpreadsheet, sourceSheetName, "M16:AA1006", targetSheetForCases, "A6");
        isFirstSheet = false;
      } else {
        Logger.log("  AutoUpload > 執行其他來源的附加貼上...");
        appendValues_AU(currentSS, targetSpreadsheet, sourceSheetName, "C16:J227", targetSheetForServices);
        appendValues_AU(currentSS, targetSpreadsheet, sourceSheetName, "M16:AA1006", targetSheetForCases);
      }
      Logger.log("  AutoUpload > " + sourceInfo.name + " 處理完成。");
    } catch (e) {
      Logger.log("AutoUpload：處理 " + sourceInfo.name + " 時發生複製/貼上錯誤：" + e.message);
      throw new Error("AutoUpload：處理 " + sourceInfo.name + " 時發生錯誤: " + e.message);
    }
  }
  Logger.log("AutoUpload：所有來源試算表資料處理完畢。");
}

function appendValues_AU(sourceSS, targetSS, sourceSheetName, sourceRangeA1, targetSheetName) { 
  try {
      var sourceSheet = sourceSS.getSheetByName(sourceSheetName);
      if (!sourceSheet) { throw new Error("來源工作表 " + sourceSheetName + " 不存在於 " + sourceSS.getName()); }
      var targetSheet = targetSS.getSheetByName(targetSheetName);
      if (!targetSheet) { throw new Error("目標工作表 " + targetSheetName + " 不存在於 " + targetSS.getName() + " (副本C)"); }
      var sourceRange = sourceSheet.getRange(sourceRangeA1);
      var values = sourceRange.getValues();
      values = values.filter(function(row) { return row.some(function(cell) { return cell !== null && cell !== ""; }); });
      if (values.length === 0 || (values[0] && values[0].length === 0) ) { Logger.log("    AutoUpload > 來源 " + sourceSheetName + "!" + sourceRangeA1 + " 沒有有效資料可附加，跳過。"); return; }
      var numRows = values.length;
      var numCols = values[0].length;
      var lastRow = targetSheet.getLastRow();
      var startRow = lastRow + 1;
      var startCol = 1; 
      Logger.log("  AutoUpload > 開始附加: 從 " + sourceSheetName + "!" + sourceRangeA1 + " 到 " + targetSheetName + "!A" + startRow);
      var targetRange = targetSheet.getRange(startRow, startCol, numRows, numCols);
      targetRange.setValues(values);
      Logger.log("  AutoUpload > 成功附加到 " + targetSheetName + "!A" + startRow);
  } catch (e) {
      throw new Error("AutoUpload 附加 [" + sourceSheetName + "!" + sourceRangeA1 + "] 時失敗: " + e.message);
  }
}

function copyValues_AU(sourceSS, targetSS, sourceSheetName, sourceRangeA1, targetSheetName, targetStartCellA1) { 
  try {
      Logger.log("  AutoUpload > 開始複製: 從 " + sourceSheetName + "!" + sourceRangeA1 + " 到 " + targetSheetName + "!" + targetStartCellA1);
      var sourceSheet = sourceSS.getSheetByName(sourceSheetName);
      if (!sourceSheet) { throw new Error("找不到來源工作表：" + sourceSheetName + " 於 " + sourceSS.getName()); }
      var targetSheet = targetSS.getSheetByName(targetSheetName);
      if (!targetSheet) { throw new Error("找不到目標工作表：" + targetSheetName + " 於 " + targetSS.getName() + " (副本C)"); }
      var sourceRange = sourceSheet.getRange(sourceRangeA1);
      var values = sourceRange.getValues();
      if (values.length === 0 || (values[0] && values[0].length === 0)) { Logger.log("    AutoUpload > 來源範圍 " + sourceRangeA1 + " 沒有資料，跳過。"); return; }
      var numRows = values.length;
      var numCols = values[0].length;
      var targetRange = targetSheet.getRange(targetStartCellA1).offset(0, 0, numRows, numCols);
      targetRange.setValues(values);
      Logger.log("  AutoUpload > 成功複製到 " + targetSheetName + "!" + targetStartCellA1);
  } catch (e) {
      throw new Error("AutoUpload 複製 [" + sourceSheetName + "!" + sourceRangeA1 + "] 時失敗: " + e.message);
  }
}

function showFinalDialog_AU(sheetId, sheetName) { 
  var sheetUrl = "https://docs.google.com/spreadsheets/d/" + sheetId + "/edit";
  var downloadUrl = "https://docs.google.com/spreadsheets/d/" + sheetId + "/export?format=xlsx";
  var externalSiteUrl = "https://cgs.k12ea.gov.tw/default.aspx"; 
  var htmlContent = `
    <!DOCTYPE html><html><head><base target="_top">
    <link rel="preconnect" href="https://fonts.googleapis.com"><link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
    <link href="https://fonts.googleapis.com/css2?family=Noto+Sans+TC:wght@400;700&display=swap" rel="stylesheet">
    <style> body { font-family: 'Noto Sans TC', sans-serif; padding: 15px 25px; line-height: 1.7; } h2 { color: #4CAF50; border-bottom: 2px solid #4CAF50; padding-bottom: 5px; text-align: center; font-weight: 700; display: flex; align-items: center; justify-content: center; } h2 span { margin-left: 10px; } p { margin-bottom: 15px; text-align: center; } b { color: #333; font-weight: 700; } a.button { display: block; padding: 12px 20px; margin: 12px 0; color: white !important; text-decoration: none; border-radius: 5px; font-size: 15px; text-align: center; transition: background-color 0.2s ease, transform 0.1s ease; box-shadow: 0 2px 5px rgba(0,0,0,0.15); font-weight: 700; } a.button:hover { text-decoration: none; color: white !important; opacity: 0.9; transform: scale(1.02); } #openBtn { background-color: #93c47d; } #downloadBtn { background-color: #f6b26b; } #websiteBtn { background-color: #a74e91; } button { font-family: 'Noto Sans TC', sans-serif; padding: 10px 18px; border: none; background-color: #6c757d; color: white; border-radius: 5px; cursor: pointer; float: right; margin-top: 15px; font-size: 14px; transition: background-color 0.2s ease; } button:hover { background-color: #5a6268; } small { color: #888; font-size: 12px; display: block; text-align: center; margin-top: 10px;} </style>
    </head><body> <h2>🎉<span>檔案製作完成！</span></h2> <p>新檔案 "<b>${sheetName}</b>" 已成功建立並填入資料。</p> <a href="${sheetUrl}" target="_blank" class="button" id="openBtn">💚 開啟線上版</a> <a href="${downloadUrl}" target="_blank" class="button" id="downloadBtn">⬇️ 下載填報Excel檔案</a> <a href="${externalSiteUrl}" target="_blank" class="button" id="websiteBtn">💻 前往填報網站</a> <small>(若有發生權限錯誤，請依提示處理後，重新執行腳本)</small> <br/><br/> <button onclick="google.script.host.close()">關閉</button> </body></html>`;
  var htmlOutput = HtmlService.createHtmlOutput(htmlContent).setWidth(500).setHeight(460);
  SpreadsheetApp.getUi().showModalDialog(htmlOutput, '檔案製作結果');
}

// =================================================================================================
// === 圖片處理相關函數 (Image Handling Functions) ===
// =================================================================================================
/**
 * 默默地刪除目前活動工作表上所有的「位於儲存格上方」的圖片。
 */
function deleteAllOverGridImagesOnActiveSheet() { 
  try {
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
    var images = sheet.getImages(); 
    if (images.length > 0) {
      Logger.log("在工作表 '" + sheet.getName() + "' 上找到 " + images.length + " 張圖片。準備刪除...");
      for (var i = 0; i < images.length; i++) { images[i].remove(); }
      Logger.log("工作表 '" + sheet.getName() + "' 上所有位於儲存格上方的圖片已刪除。");
    } else { Logger.log("工作表 '" + sheet.getName() + "' 上沒有找到位於儲存格上方的圖片。");}
  } catch (e) { Logger.log("deleteAllOverGridImagesOnActiveSheet: 刪除圖片時發生錯誤: " + e.message + "\n" + e.stack);}
}

/**
 * 在目前活動的工作表上插入圖片按鈕並指派指令碼。
 */
function addInteractiveImages() { 
  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet(); 
  var sheet = spreadsheet.getActiveSheet(); 
  var imagesData = [
    { imageId: "1ygibaFpr_MzuPpe-4hHisEi4Uq083f7g", anchorCell: "G6", offsetX: 5, offsetY: 0, width: 145, height: 54, functionName: "fillinmonth", altTitle: "填寫按鈕", altDescription: "點擊此圖示將開始填寫月報表。" },
    { imageId: "1-0UGTK1bcLLBlxInYsOKZCg-q-itcGhk", anchorCell: "G6", offsetX: 155, offsetY: 0, width: 145, height: 54, functionName: "printmonth", altTitle: "列印按鈕", altDescription: "點擊此圖示將開始列印月報表。" }
  ];
  var imagesAddedCount = 0; var errorMessages = []; 
  try {
    if (imagesData.length > 0) { SpreadsheetApp.getActiveSpreadsheet().toast('正在插入圖片按鈕...', '處理中', 3); }
    imagesData.forEach(function(imgData) {
      try {
        var imageBlob = DriveApp.getFileById(imgData.imageId).getBlob();
        var anchorRange = sheet.getRange(imgData.anchorCell);
        var anchorRow = anchorRange.getRow(); var anchorCol = anchorRange.getColumn();
        var image = sheet.insertImage(imageBlob, anchorCol, anchorRow, imgData.offsetX, imgData.offsetY);
        Logger.log("已插入圖片，錨點: " + imgData.anchorCell + ", 偏移X: " + imgData.offsetX + " 於工作表: " + sheet.getName());
        if (imgData.width) image.setWidth(imgData.width);
        if (imgData.height) image.setHeight(imgData.height);
        if (imgData.functionName) image.assignScript(imgData.functionName);
        if (imgData.altTitle) image.setAltTextTitle(imgData.altTitle);
        if (imgData.altDescription) image.setAltTextDescription(imgData.altDescription);
        imagesAddedCount++;
      } catch (e) { var errorMsg = "處理圖片 '" + (imgData.altTitle || imgData.imageId) + "' 時失敗: " + e.message; Logger.log(errorMsg); errorMessages.push(errorMsg); }
    });
    SpreadsheetApp.flush(); 
    try {
      SpreadsheetApp.getActiveSpreadsheet().toast('正在嘗試刷新介面...', '進度', 1); 
      var listSheetToSwitch = spreadsheet.getSheetByName('📋列表'); 
      if (listSheetToSwitch && listSheetToSwitch.getSheetId() !== sheet.getSheetId()) { 
        Logger.log("addInteractiveImages: 準備切換到 '📋列表' 工作表...");
        listSheetToSwitch.activate(); SpreadsheetApp.flush(); 
        Logger.log("addInteractiveImages: 準備切換回 '" + sheet.getName() + "' 工作表...");
        sheet.activate(); SpreadsheetApp.flush(); 
        Logger.log("addInteractiveImages: 工作表切換完成 (僅 flush)。");
      } else if (!listSheetToSwitch) { Logger.log("addInteractiveImages: 找不到 '📋列表' 工作表，跳過UI刷新步驟。");
      } else { Logger.log("addInteractiveImages: 目標工作表與當前工作表相同，無需切換。");}
    } catch (e) { Logger.log("addInteractiveImages: 切換工作表以刷新UI時發生錯誤: " + e.message);}
    if (errorMessages.length > 0) {
      if (imagesAddedCount > 0) { SpreadsheetApp.getActiveSpreadsheet().toast('部分圖片新增成功，但發生 ' + errorMessages.length + ' 個錯誤。請檢查日誌。', '警告', 7);} 
      else { SpreadsheetApp.getActiveSpreadsheet().toast('所有圖片新增失敗。請檢查日誌。', '錯誤', 7);}
    } else if (imagesAddedCount > 0) { SpreadsheetApp.getActiveSpreadsheet().toast('圖片按鈕已成功新增！', '圖片處理完成', 5);
    } else if (imagesData.length > 0) { SpreadsheetApp.getActiveSpreadsheet().toast('沒有圖片被新增，請檢查設定或日誌。', '提示', 5);}
  } catch (e) {
    Logger.log("執行 addInteractiveImages 時發生嚴重錯誤: " + e.message + "\n" + e.stack);
    SpreadsheetApp.getActiveSpreadsheet().toast('圖片新增操作發生嚴重錯誤，請檢查日誌。', '錯誤', 7);
  }
}

// =================================================================================================
// === 其他舊的或未分類的函數 ===
// =================================================================================================
function newver() { 
  var spreadsheet = SpreadsheetApp.getActive();
  spreadsheet.getRange('A1').activate();
  var dataSheetToActivate = spreadsheet.getSheetByName('✅資料');
  if (dataSheetToActivate) spreadsheet.setActiveSheet(dataSheetToActivate, true);
  else Logger.log("newver: 找不到工作表 '✅資料'");
  
  try {
    spreadsheet.getRange('D10:E21').activate();
    spreadsheet.getActiveRangeList().clear({contentsOnly: true, skipFilteredRows: true});
    spreadsheet.getRange('A25').activate();
    var criteria = SpreadsheetApp.newFilterCriteria().build();
    var currentSheet = spreadsheet.getActiveSheet(); 
    var filter = currentSheet.getFilter();
    if (filter) {
      filter.setColumnFilterCriteria(1, criteria);
    } else { 
      try { 
          var maxRows = Math.max(1, currentSheet.getMaxRows()); 
          var maxCols = Math.max(1, currentSheet.getMaxColumns()); 
          currentSheet.getRange(1, 1, maxRows, maxCols).createFilter();
          var newFilter = currentSheet.getFilter();
          if (newFilter) newFilter.setColumnFilterCriteria(1, criteria);
      } catch (e) { Logger.log("Error creating filter in newver for '✅資料': " + e.message); }
    }
    spreadsheet.getRange('F26:G1664').activate();
    spreadsheet.getActiveRangeList().clear({contentsOnly: true, skipFilteredRows: true});
    spreadsheet.getRange('C1:D1').activate();
    spreadsheet.getRange('G11').activate();
  } catch (e) { Logger.log("newver: 清理 '✅資料' 或設定篩選時出錯: " + e.message); }

  var individualSheet = spreadsheet.getSheetByName('📋個別');
  if(individualSheet) {
    spreadsheet.setActiveSheet(individualSheet, true);
    individualSheet.getRange('F4:H4').activate();
    individualSheet.getActiveRangeList().clear({contentsOnly: true, skipFilteredRows: true});
    individualSheet.getRange('F5:F6').activate();
    individualSheet.getActiveRangeList().clear({contentsOnly: true, skipFilteredRows: true});
    individualSheet.getRange('H5:H6').activate();
    individualSheet.getActiveRangeList().clear({contentsOnly: true, skipFilteredRows: true});
  } else { Logger.log("newver: 找不到工作表 '📋個別'");}

  var statsSheet = spreadsheet.getSheetByName('🧮統計');
  if(statsSheet){
    spreadsheet.setActiveSheet(statsSheet, true);
    statsSheet.getRange('E4:G8').activate();
    statsSheet.getActiveRangeList().clear({contentsOnly: true, skipFilteredRows: true});
  } else { Logger.log("newver: 找不到工作表 '🧮統計'");}

  var sheetToDelete = spreadsheet.getSheetByName('👜新學年');
  if (sheetToDelete) spreadsheet.deleteSheet(sheetToDelete);
  else Logger.log("newver: 找不到工作表 '👜新學年' 無法刪除");
  
  sheetToDelete = spreadsheet.getSheetByName('📢通知');
  if (sheetToDelete) spreadsheet.deleteSheet(sheetToDelete);
  else Logger.log("newver: 找不到工作表 '📢通知' 無法刪除");

  var reportSheet = spreadsheet.getSheetByName('⌛填報');
  if(reportSheet){
    spreadsheet.setActiveSheet(reportSheet, true);
    reportSheet.getRange('E4:F8').activate();
    reportSheet.getActiveRangeList().clear({contentsOnly: true, skipFilteredRows: true});
    reportSheet.getRange('I4:J10').activate();
    reportSheet.getActiveRangeList().clear({contentsOnly: true, skipFilteredRows: true});
  } else { Logger.log("newver: 找不到工作表 '⌛填報'");}

  var moveDataSheet = spreadsheet.getSheetByName('🚚搬資料');
  if (moveDataSheet) {
      moveDataSheet.showSheet();
      spreadsheet.setActiveSheet(moveDataSheet, true); 
      moveDataSheet.getRange('B6:B7').activate();
      moveDataSheet.getActiveRangeList().clear({contentsOnly: true, skipFilteredRows: true});
      moveDataSheet.getRange('B6').activate();
      moveDataSheet.getCurrentCell().setValue('點擊選擇版本號碼');
  } else { Logger.log("newver: 找不到 '🚚搬資料' 工作表"); }
  
  var listSheet = spreadsheet.getSheetByName('📋列表');
  if(listSheet){
    spreadsheet.setActiveSheet(listSheet, true);
    var lastListRow = listSheet.getLastRow();
    if (lastListRow >= 4) { 
        var rowsToDeleteList = lastListRow - 4 + 1;
        if (rowsToDeleteList > 0) {
           listSheet.deleteRows(4, rowsToDeleteList);
        }
    }
    
    if (listSheet.getMaxRows() >= 3) {
        listSheet.getRange('3:3').activate();
        listSheet.insertRowsBefore(listSheet.getActiveRange().getRow(), 1);
    } else { 
        while(listSheet.getMaxRows() < 3) listSheet.insertRowAfter(listSheet.getMaxRows());
        listSheet.getRange('3:3').activate();
        listSheet.insertRowsBefore(listSheet.getActiveRange().getRow(), 1);
    }
    
    if (listSheet.getMaxRows() >= 4) { 
        listSheet.getRange('4:4').activate(); 
        listSheet.deleteRow(4); 
    }
  } else { Logger.log("newver: 找不到 '📋列表' 工作表");}
  Logger.log("newver 函數執行完畢。");
}

// =================================================================================================
// === 功能二：規則驅動的資料搬移 (AutoMove - 主控函數) ===
// === 最新更新日期：2025-06-03 ===
// =================================================================================================

/**
 * 主函數（新版）：點按工作表上的「開始搬移」按鈕時，切換至「🚚搬資料」並開啟新版側邊欄「搬資料小助手」。
 */
function AutoMove() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var moveSheet = ss.getSheetByName('🚚搬資料');
  if (moveSheet) {
    moveSheet.showSheet();
    ss.setActiveSheet(moveSheet);
  }
  ss.toast('已開啟新版「搬資料小助手」，請在右側確認版本與權限後一鍵搬移！', '🚚 搬資料小助手', 5);
  openSidebar();
}

function AutoMove_LegacyBackup_() {
  var ui = SpreadsheetApp.getUi();
  var sourceUrl_from_config = "";
  var sourceSpreadsheetName_O_for_error = "未指定的來源試算表";
  var listRowsWrittenTotal = 0;
  var nameRowsCopiedTotal = 0;
  var timeTableProcessedTotal = 0;
  var formUpdateResult = { success: false, itemsAdded: 0, message: "表單更新未執行或發生預期外的狀況。" };

  try {
    SpreadsheetApp.getActiveSpreadsheet().toast('開始處理資料搬移...', '處理中', -1);
    var nSS = SpreadsheetApp.getActiveSpreadsheet(); // 目前執行的試算表 (表單A的宿主)
    var configSheet = nSS.getSheetByName("🚚搬資料");
    if (!configSheet) { throw new Error("找不到名為 '🚚搬資料' 的工作表！"); }
    var version = configSheet.getRange("B6").getValue().toString().trim();
    sourceUrl_from_config = configSheet.getRange("B7").getValue().toString().trim();
    if (!version) { throw new Error("請在 '🚚搬資料' 工作表的 B6 填寫版本號。"); }
    if (!sourceUrl_from_config) { throw new Error("請在 '🚚搬資料' 工作表的 B7 填寫來源試算表 O 的網址。"); }
    var sourceId = extractIdFromUrl_shared(sourceUrl_from_config);
    if (!sourceId) { throw new Error("無法從 B7 的網址中提取有效的試算表 ID。請檢查網址格式或 extractIdFromUrl_shared 函數。"); }
    
    var oSS; // 來源試算表 (表單B的宿主)
    try {
      oSS = SpreadsheetApp.openById(sourceId);
      sourceSpreadsheetName_O_for_error = oSS.getName();
    } catch (e) {
      Logger.log("AutoMove: 無法開啟來源試算表 O (ID: " + sourceId + "). 錯誤: " + e.message);
      SpreadsheetApp.getActiveSpreadsheet().toast('無法開啟來源試算表，請檢查權限。', '錯誤', 10);
      var failedSheetUrl = sourceUrl_from_config;
      var htmlContent = `
        <!DOCTYPE html><html><head><base target="_top">
        <link rel="preconnect" href="https://fonts.googleapis.com"><link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
        <link href="https://fonts.googleapis.com/css2?family=Noto+Sans+TC:wght@400;500;700&display=swap" rel="stylesheet">
        <style> body { font-family: 'Noto Sans TC', sans-serif; padding: 20px 25px; line-height: 1.7; font-size: 15px; color: #333; } h2 { color: #D32F2F; padding-bottom: 10px; margin-bottom: 20px; text-align: center; font-weight: 700; font-size: 1.6em; border-bottom: 2px solid #D32F2F; } ol { margin-top: 15px; margin-bottom: 25px; padding-left: 25px; text-align: left; } li { margin-bottom: 10px; font-size: 14px; } li strong { font-weight: 700; } .button-container { text-align: center; margin-top: 25px; } a.action-button { display: inline-block; padding: 12px 25px; background-color: #007bff; color: white !important; text-decoration: none; border-radius: 5px; font-size: 15px; font-weight: 700; text-align: center; transition: background-color 0.2s ease; box-shadow: 0 2px 4px rgba(0,0,0,0.1); } a.action-button:hover { background-color: #0056b3; } </style>
        </head><body><h2>🚚搬移失敗❌</h2><ol><li>您可能使用了與舊表單不同的帳號。</li><li>請更換帳號，或者將舊試算表開啟<strong>檢視權限</strong>。</li></ol><div class="button-container"><a href="${failedSheetUrl}" target="_blank" class="action-button" onclick="google.script.host.close()">↗️前往舊表單確認權限或帳號</a></div></body></html>`;
      var htmlOutput = HtmlService.createHtmlOutput(htmlContent).setWidth(480).setHeight(300);
      ui.showModalDialog(htmlOutput, ' ');
      return;
    }

    listRowsWrittenTotal = AutoMove_List(configSheet, version, oSS, nSS, sourceSpreadsheetName_O_for_error, ui);
    if (listRowsWrittenTotal === -1) {
        Logger.log("AutoMove 主函數：AutoMove_List 執行失敗，中止流程。");
        return;
    }

    nameRowsCopiedTotal = AutoMove_DataName(configSheet, version, oSS, nSS, sourceSpreadsheetName_O_for_error, ui);
    if (nameRowsCopiedTotal === -1) {
        Logger.log("AutoMove 主函數：AutoMove_DataName 執行失敗，中止流程。");
        return;
    }

    timeTableProcessedTotal = AutoMove_DataTimeTable(configSheet, version, oSS, nSS, sourceSpreadsheetName_O_for_error, ui);
    if (timeTableProcessedTotal === -1) {
        Logger.log("AutoMove 主函數：AutoMove_DataTimeTable 執行失敗，中止流程。");
        return;
    }

    SpreadsheetApp.getActiveSpreadsheet().toast('正在同步表單選項...', '處理中', -1);
    // 傳入 nSS (表單A的宿主) 和 oSS (表單B的宿主)
    formUpdateResult = AutoMove_Form(nSS, oSS, ui); 

    configSheet.hideSheet();
    showImportSuccessDialog_AM(listRowsWrittenTotal, nameRowsCopiedTotal, timeTableProcessedTotal, sourceSpreadsheetName_O_for_error, formUpdateResult);

  } catch (e) {
    Logger.log("AutoMove 執行中止 (最外層 catch)：" + e.message + "\n" + e.stack);
    SpreadsheetApp.getActiveSpreadsheet().toast('操作失敗，請檢查日誌。', '錯誤', 7);
    if (e.message.indexOf("You do not have permission") === -1 &&
        e.message.indexOf("無法開啟來源試算表") === -1 &&
        e.message.indexOf("access this document") === -1 &&
        e.message.indexOf("有效的試算表 ID") === -1 && 
        e.message.indexOf("extractIdFromUrl_shared is not defined") === -1 
        ) {
         ui.alert("AutoMove 執行過程中發生嚴重錯誤", "錯誤訊息：" + e.message + "\n相關試算表URL: " + sourceUrl_from_config + "\n\n處理已中止。", ui.ButtonSet.OK);
    }
  }
}

// =================================================================================================
// === AutoMove 子函數：處理「列表」資料 (AutoMove_List) ===
// === 請檢查此函數内部的 return; 是否都已修改為 return -1; (當表示錯誤或中止時) ===
// =================================================================================================
function AutoMove_List(configSheet, version, oSS, nSS, sourceSpreadsheetName_O_for_error, ui) {
  Logger.log("AutoMove_List: 開始處理列表資料。");
  var listRowsWritten = 0;
  try {
    var versionLookupTable_List = configSheet.getRange("C4:D" + Math.max(4, configSheet.getLastRow())).getValues();
    var rulesTable_List = configSheet.getRange("G1:I" + Math.max(1, configSheet.getLastRow())).getValues();
    var listType = getTypeFromVersion_AM(version, versionLookupTable_List);
    if (listType) {
        var listRules = parseRules_List_AM(listType, rulesTable_List);
        if (listRules) {
            var listSourceData = readSourceData_AM(oSS, listRules.sourceSheet, listRules.sourceStartRow);
            var listTargetData = processData_AM(listSourceData, listRules.mapping);
            if (listTargetData.length > 0) {
                listRowsWritten = writeTargetData_AM(listRules.targetSheet, listTargetData);
                if (listRowsWritten > 0) {
                    var finalListSheet = nSS.getSheetByName(listRules.targetSheet);
                    if (finalListSheet) {
                        var firstPastedRowList = 3;
                        var numDataColsList = listTargetData[0] ? listTargetData[0].length : 1;
                        var dataRangeToListFormat = finalListSheet.getRange(firstPastedRowList, 1, listRowsWritten, numDataColsList);
                        SpreadsheetApp.getActiveSpreadsheet().toast('正在格式化「列表」資料...', '處理中', -1);
                        var dateRangeList = finalListSheet.getRange(firstPastedRowList, 2, listRowsWritten, 1);
                        dateRangeList.setNumberFormat("yyyy/MM/dd");
                        dataRangeToListFormat.setFontFamily("Noto Sans TC");
                        dataRangeToListFormat.setHorizontalAlignment("center");
                        Logger.log("AutoMove_List: 已完成格式化。");
                    }
                }
            } else { SpreadsheetApp.getActiveSpreadsheet().toast('「列表」無資料可處理。', '提示', 5); }
        } else { ui.alert('列表規則錯誤', "未能解析版本 '" + version + "' 對應的 Type '" + listType + "' 的「列表」複製規則 (定義於 G:I 欄)。", ui.ButtonSet.OK); return -1; /* <-- 原為 return; 請確認修改為 return -1; */ }
    } else { ui.alert('列表Type未定義', "未找到版本 '" + version + "' 對應的「列表」Type (定義於 C:D 欄)。", ui.ButtonSet.OK); return -1; /* <-- 原為 return; 請確認修改為 return -1; */ }
    SpreadsheetApp.flush(); return listRowsWritten;
  } catch (e) { Logger.log("AutoMove_List 執行時發生錯誤：" + e.message + "\n" + e.stack); ui.alert("「列表」資料搬移錯誤", "錯誤訊息：" + e.message, ui.ButtonSet.OK); return -1; /* <-- 原為 return; 請確認修改為 return -1; */ }
}

// =================================================================================================
// === AutoMove 子函數：處理「資料_名稱轉換」 (AutoMove_DataName) ===
// === 更新日期：2025-06-03 (修改為保留空白儲存格的複製方式) ===
// =================================================================================================
function AutoMove_DataName(configSheet, version, oSS, nSS, sourceSpreadsheetName_O_for_error, ui) {
  Logger.log("AutoMove_DataName: 開始處理資料_名稱轉換 (逐欄版 - 保留空白儲存格)。");
  var columnsProcessed = 0;
  var numRowsCopiedTotal = 0; 

  try {
    var lookupTable_CF = configSheet.getRange("C4:F" + Math.max(4, configSheet.getLastRow())).getValues();
    var rulesTable_JL = configSheet.getRange("J1:L" + Math.max(1, configSheet.getLastRow())).getValues();
    var nameType = getTypeFromVersion_DataName_AM(version, lookupTable_CF);

    if (nameType) {
        var nameRules = parseRules_DataName_V2_AM(nameType, rulesTable_JL);
        if (nameRules) {
            Logger.log("AutoMove_DataName: 已成功解析 Type '" + nameType + "'。準備處理 " + nameRules.mappings.length + " 欄。");
            SpreadsheetApp.getActiveSpreadsheet().toast('正在處理「名稱轉換」(保留空白)...', '處理中', -1);

            var sourceSheet = oSS.getSheetByName(nameRules.sourceSheet);
            var targetSheet = nSS.getSheetByName(nameRules.targetSheet);

            if (!sourceSheet) {
                Logger.log("AutoMove_DataName: 錯誤 - 來源試算表找不到工作表：" + nameRules.sourceSheet);
                throw new Error("來源試算表找不到工作表：" + nameRules.sourceSheet);
            }
            if (!targetSheet) {
                Logger.log("AutoMove_DataName: 錯誤 - 目標試算表找不到工作表：" + nameRules.targetSheet);
                throw new Error("目標試算表找不到工作表：" + nameRules.targetSheet);
            }

            var sourceStartRow = nameRules.sourceStartRow;
            var targetStartRow = nameRules.targetStartRow;
            var sourceLastRow = sourceSheet.getLastRow();

            if (sourceLastRow < sourceStartRow) {
                Logger.log("「名稱轉換」來源工作表 " + nameRules.sourceSheet + " 在第 " + sourceStartRow + " 列之後無資料。");
                SpreadsheetApp.getActiveSpreadsheet().toast('「名稱轉換」來源無資料。', '提示', 5);
                return 0; 
            }

            var numRowsToProcess = sourceLastRow - sourceStartRow + 1;
            if (numRowsToProcess <= 0) {
                Logger.log("「名稱轉換」來源工作表 " + nameRules.sourceSheet + " 計算後無資料列可處理 (numRowsToProcess <= 0)。");
                SpreadsheetApp.getActiveSpreadsheet().toast('「名稱轉換」來源無資料可處理。', '提示', 5);
                return 0;
            }
            numRowsCopiedTotal = numRowsToProcess; 

            for (var i = 0; i < nameRules.mappings.length; i++) {
                var map = nameRules.mappings[i];
                try {
                    var sourceColIndex = colToIndex_AM(map.source) + 1;
                    var targetColIndex = colToIndex_AM(map.target) + 1;

                    Logger.log("  Processing mapping: Source Sheet '" + nameRules.sourceSheet + "' Col " + map.source + " (idx " + sourceColIndex + ") to Target Sheet '" + nameRules.targetSheet + "' Col " + map.target + " (idx " + targetColIndex + ")");
                    Logger.log("  Source Range: Row " + sourceStartRow + ", Col " + sourceColIndex + ", NumRows " + numRowsToProcess);

                    var sourceRange = sourceSheet.getRange(sourceStartRow, sourceColIndex, numRowsToProcess, 1);
                    var sourceData = sourceRange.getValues(); 

                    if (sourceData && sourceData.length > 0) {
                        var isSourceColumnEntirelyEmpty = sourceData.every(function(row) {
                            return row[0] === "" || row[0] === null;
                        });

                        if (!isSourceColumnEntirelyEmpty) {
                            var targetRange = targetSheet.getRange(targetStartRow, targetColIndex, numRowsToProcess, 1);
                            targetRange.setValues(sourceData); 
                            Logger.log("    成功貼上 " + numRowsToProcess + " 列資料從 " + map.source + " 到 " + map.target);
                            columnsProcessed++;
                        } else {
                            Logger.log("    欄位 " + map.source + " (來源) 的所有儲存格皆為空值，不執行貼上。目標欄位 " + map.target + " 將保持不變。");
                        }
                    } else {
                        Logger.log("    欄位 " + map.source + " 讀取不到任何資料 (sourceData is empty or null for " + numRowsToProcess + " rows).");
                    }
                } catch (colErr) {
                    Logger.log("    錯誤: 處理「資料_名稱轉換」的欄位對應 " + map.source + "->" + map.target + " 時發生錯誤: " + colErr.message + "\n    Stack: " + colErr.stack);
                }
            }
            SpreadsheetApp.flush();

            if (columnsProcessed > 0) {
                SpreadsheetApp.getActiveSpreadsheet().toast('「名稱轉換」處理完成 ' + columnsProcessed + ' 欄。', '完成', 5);
                return numRowsCopiedTotal; 
            } else {
                SpreadsheetApp.getActiveSpreadsheet().toast('「名稱轉換」無欄位可處理或所有來源欄位皆為空。', '提示', 5);
                return 0;
            }
        } else {
            ui.alert('名稱轉換規則錯誤', "未能解析版本 '" + version + "' 對應的 Type '" + nameType + "' 的「名稱轉換」規則 (J:L 欄)。", ui.ButtonSet.OK);
            return -1; 
        }
    } else {
        ui.alert('名稱轉換Type未定義', "未找到版本 '" + version + "' 對應的 Type (C:F 欄)。", ui.ButtonSet.OK);
        return -1; 
    }
  } catch (e) {
    Logger.log("AutoMove_DataName 執行時發生嚴重錯誤：" + e.message + "\n" + e.stack);
    ui.alert("「名稱轉換」資料搬移錯誤", "錯誤訊息：" + e.message, ui.ButtonSet.OK);
    return -1; 
  }
}

// =================================================================================================
// === AutoMove 子函數：處理「資料_課表」 (AutoMove_DataTimeTable) ===
// === 請檢查此函數内部的 return; 是否都已修改為 return -1; (當表示錯誤或中止時) ===
// =================================================================================================
function AutoMove_DataTimeTable(configSheet, version, oSS, nSS, sourceSpreadsheetName_O_for_error, ui) {
  Logger.log("AutoMove_DataTimeTable: 開始處理資料_課表。");
  var processed = 0;
  try {
    var lookupTable_CF = configSheet.getRange("C4:F" + Math.max(4, configSheet.getLastRow())).getValues();
    var rulesTable_MO = configSheet.getRange("M1:O" + Math.max(1, configSheet.getLastRow())).getValues();
    var timeTableType = getTypeFromVersion_TimeTable_AM(version, lookupTable_CF);
    if (timeTableType) {
        var timeTableRules = parseRules_TimeTable_AM(timeTableType, rulesTable_MO);
        if (timeTableRules) {
            Logger.log("AutoMove_DataTimeTable: 已成功解析 Type '" + timeTableType + "' 的規則。");
            SpreadsheetApp.getActiveSpreadsheet().toast('正在處理「課表」...', '處理中', -1);
            var sourceSheet = oSS.getSheetByName(timeTableRules.sourceSheet);
            var targetSheet = nSS.getSheetByName(timeTableRules.targetSheet);
            if (!sourceSheet) { throw new Error("來源試算表「" + oSS.getName() + "」找不到工作表：" + timeTableRules.sourceSheet); }
            if (!targetSheet) { throw new Error("目標試算表「" + nSS.getName() + "」找不到工作表：" + timeTableRules.targetSheet); }
            var sourceRange = sourceSheet.getRange(timeTableRules.sourceRangeA1);
            var targetRange = targetSheet.getRange(timeTableRules.targetRangeA1);
            if (sourceRange.getNumRows() !== targetRange.getNumRows() || sourceRange.getNumColumns() !== targetRange.getNumColumns()) {
                throw new Error("課表複製失敗：來源範圍 (" + timeTableRules.sourceRangeA1 + ") 與目標範圍 (" + timeTableRules.targetRangeA1 + ") 大小不符！");
            }
            var sourceData = sourceRange.getValues(); targetRange.setValues(sourceData); processed = 1;
            Logger.log("AutoMove_DataTimeTable: 已成功複製 " + timeTableRules.sourceRangeA1 + " 到 " + timeTableRules.targetRangeA1);
            SpreadsheetApp.flush(); SpreadsheetApp.getActiveSpreadsheet().toast('「課表」處理完成。', '完成', 5); return processed;
        } else {
            Logger.log("AutoMove_DataTimeTable: 未能解析 Type '" + timeTableType + "' 的規則 (M:O)。");
            ui.alert('課表規則錯誤', "未能解析版本 '" + version + "' 對應的 Type '" + timeTableType + "' 的「課表」規則 (M:O 欄)。", ui.ButtonSet.OK);
            return -1; /* <-- 原為 return; 請確認修改為 return -1; */
        }
    } else { ui.alert('課表Type未定義', "未找到版本 '" + version + "' 對應的「課表」Type (F 欄)。", ui.ButtonSet.OK); return -1; /* <-- 原為 return; 請確認修改為 return -1; */ }
  } catch (e) { Logger.log("AutoMove_DataTimeTable 執行時發生錯誤：" + e.message + "\n" + e.stack); ui.alert("「課表」資料搬移錯誤", "錯誤訊息：" + e.message, ui.ButtonSet.OK); return -1; /* <-- 原為 return; 請確認修改為 return -1; */ }
}

// =================================================================================================
// === AutoMove 子函數：處理表單選項更新 (AutoMove_Form) ===
// === 更新日期：2025-06-03 (修改為從表單B同步選項到表單A) ===
// =================================================================================================
function AutoMove_Form(nSS, oSS, ui) { 
  Logger.log("AutoMove_Form: 開始處理表單選項同步 (表單B -> 表單A)。");
  var itemsAddedCount = 0;
  var statusMessage = "";

  try {
    // --- 1. 處理來源表單 (表單B，連結到 oSS) ---
    var sourceFormUrl = oSS.getFormUrl();
    if (!sourceFormUrl) {
      statusMessage = "來源試算表「" + oSS.getName() + "」未連結任何 Google 表單，無法讀取選項。";
      Logger.log("AutoMove_Form: " + statusMessage);
      SpreadsheetApp.getActiveSpreadsheet().toast(statusMessage, '提示', 7);
      return { success: false, itemsAdded: 0, message: statusMessage };
    }

    var sourceForm;
    try {
      sourceForm = FormApp.openByUrl(sourceFormUrl);
      Logger.log("AutoMove_Form: 已開啟來源表單: " + sourceForm.getTitle());
    } catch (e) {
      statusMessage = "無法開啟來源試算表「" + oSS.getName() + "」連結的 Google 表單。錯誤: " + e.message;
      Logger.log("AutoMove_Form: " + statusMessage + "\nStack: " + e.stack);
      SpreadsheetApp.getActiveSpreadsheet().toast('無法開啟來源表單', '錯誤', 10);
      return { success: false, itemsAdded: 0, message: statusMessage };
    }

    var sourceStudentIdItem = null;
    var sourceFormItems = sourceForm.getItems();
    for (var i = 0; i < sourceFormItems.length; i++) {
      if (sourceFormItems[i].getTitle() === "學生代號") {
        if (sourceFormItems[i].getType() == FormApp.ItemType.LIST || sourceFormItems[i].getType() == FormApp.ItemType.MULTIPLE_CHOICE) {
          sourceStudentIdItem = sourceFormItems[i];
        } else {
           statusMessage = "來源表單「" + sourceForm.getTitle() + "」中的「學生代號」題目類型不符，無法讀取選項。";
           Logger.log("AutoMove_Form: " + statusMessage);
           SpreadsheetApp.getActiveSpreadsheet().toast(statusMessage, '警告', 7);
           return { success: false, itemsAdded: 0, message: statusMessage };
        }
        break;
      }
    }

    if (!sourceStudentIdItem) {
      statusMessage = "在來源表單「" + sourceForm.getTitle() + "」中找不到「學生代號」題目，無法讀取選項。";
      Logger.log("AutoMove_Form: " + statusMessage);
      SpreadsheetApp.getActiveSpreadsheet().toast(statusMessage, '提示', 7);
      return { success: false, itemsAdded: 0, message: statusMessage };
    }
    
    var choicesFromSourceForm = [];
    if (sourceStudentIdItem.getType() == FormApp.ItemType.LIST) {
        choicesFromSourceForm = sourceStudentIdItem.asListItem().getChoices().map(function(choice){ return choice.getValue(); });
    } else { 
        choicesFromSourceForm = sourceStudentIdItem.asMultipleChoiceItem().getChoices().map(function(choice){ return choice.getValue(); });
    }
    Logger.log("AutoMove_Form: 從來源表單「" + sourceForm.getTitle() + "」的「學生代號」題目獲取到 " + choicesFromSourceForm.length + " 個選項: [" + choicesFromSourceForm.join(" ; ") + "]");

    if (choicesFromSourceForm.length === 0) {
        statusMessage = "來源表單「" + sourceForm.getTitle() + "」的「學生代號」題目中沒有任何選項可供搬移。";
        Logger.log("AutoMove_Form: " + statusMessage);
        SpreadsheetApp.getActiveSpreadsheet().toast(statusMessage, '提示', 5);
        return { success: true, itemsAdded: 0, message: statusMessage }; 
    }

    // --- 2. 處理目標表單 (表單A，連結到 nSS) ---
    var targetFormUrl = nSS.getFormUrl();
    if (!targetFormUrl) {
      statusMessage = "執行腳本的試算表「" + nSS.getName() + "」未連結任何 Google 表單，無法更新選項。";
      Logger.log("AutoMove_Form: " + statusMessage);
      SpreadsheetApp.getActiveSpreadsheet().toast(statusMessage, '提示', 7);
      return { success: false, itemsAdded: 0, message: statusMessage };
    }

    var targetForm;
    try {
      targetForm = FormApp.openByUrl(targetFormUrl);
      Logger.log("AutoMove_Form: 已開啟目標表單: " + targetForm.getTitle());
    } catch (e) {
      statusMessage = "無法開啟執行腳本試算表「" + nSS.getName() + "」連結的 Google 表單。錯誤: " + e.message;
      Logger.log("AutoMove_Form: " + statusMessage + "\nStack: " + e.stack);
      SpreadsheetApp.getActiveSpreadsheet().toast('無法開啟目標表單', '錯誤', 10);
      return { success: false, itemsAdded: 0, message: statusMessage };
    }

    var targetStudentIdItem = null;
    var targetFormItems = targetForm.getItems();
    for (var i = 0; i < targetFormItems.length; i++) {
      if (targetFormItems[i].getTitle() === "學生代號") {
        if (targetFormItems[i].getType() == FormApp.ItemType.LIST || targetFormItems[i].getType() == FormApp.ItemType.MULTIPLE_CHOICE) {
          targetStudentIdItem = targetFormItems[i];
        } else {
           statusMessage = "目標表單「" + targetForm.getTitle() + "」中的「學生代號」題目類型不符，無法新增選項。";
           Logger.log("AutoMove_Form: " + statusMessage);
           SpreadsheetApp.getActiveSpreadsheet().toast(statusMessage, '警告', 7);
           return { success: false, itemsAdded: 0, message: statusMessage };
        }
        break;
      }
    }

    if (!targetStudentIdItem) {
      statusMessage = "在目標表單「" + targetForm.getTitle() + "」中找不到「學生代號」題目，無法新增選項。";
      Logger.log("AutoMove_Form: " + statusMessage);
      SpreadsheetApp.getActiveSpreadsheet().toast(statusMessage, '提示', 7);
      return { success: false, itemsAdded: 0, message: statusMessage };
    }

    var specificTargetItem; 
    var existingChoicesInTarget = [];
    if (targetStudentIdItem.getType() == FormApp.ItemType.LIST) {
        specificTargetItem = targetStudentIdItem.asListItem();
        existingChoicesInTarget = specificTargetItem.getChoices().map(function(choice){ return choice.getValue(); });
    } else { 
        specificTargetItem = targetStudentIdItem.asMultipleChoiceItem();
        existingChoicesInTarget = specificTargetItem.getChoices().map(function(choice){ return choice.getValue(); });
    }
    Logger.log("AutoMove_Form: 目標表單「" + targetForm.getTitle() + "」的「學生代號」題目現有選項: [" + existingChoicesInTarget.join(" ; ") + "]");
    
    // --- 3. 合併並新增選項 ---
    var newChoicesToAddValueOnly = [];
    for (var k = 0; k < choicesFromSourceForm.length; k++) {
        var choiceValueFromSource = choicesFromSourceForm[k];
        if (existingChoicesInTarget.indexOf(choiceValueFromSource) === -1 && newChoicesToAddValueOnly.indexOf(choiceValueFromSource) === -1) {
            newChoicesToAddValueOnly.push(choiceValueFromSource);
        }
    }

    if (newChoicesToAddValueOnly.length > 0) {
      Logger.log("AutoMove_Form: 準備將以下 " + newChoicesToAddValueOnly.length + " 個新選項從來源表單加入目標表單「學生代號」: [" + newChoicesToAddValueOnly.join(" ; ") + "]");
      var placeholders = { '選項 1': true, '尚未新增學生': true, '（尚未新增學生）': true };
      var currentChoicesInTargetArray = specificTargetItem.getChoices().filter(function(c) {
        return !placeholders[String(c.getValue() || '').trim()];
      });
      
      newChoicesToAddValueOnly.forEach(function(valueToAdd) {
        currentChoicesInTargetArray.push(specificTargetItem.createChoice(valueToAdd));
        itemsAddedCount++;
      });
      
      specificTargetItem.setChoices(currentChoicesInTargetArray); 
      statusMessage = "成功將 " + itemsAddedCount + " 個新學生代號選項從來源表單同步至目標表單。";
      SpreadsheetApp.getActiveSpreadsheet().toast('表單「學生代號」選項同步完成。', '完成', 5);
    } else {
      statusMessage = "目標表單「學生代號」題目的選項已包含所有來源表單的選項，或來源表單無有效選項。無需新增。";
      SpreadsheetApp.getActiveSpreadsheet().toast('表單「學生代號」選項無需同步。', '提示', 5);
    }
    Logger.log("AutoMove_Form: " + statusMessage);
    return { success: true, itemsAdded: itemsAddedCount, message: statusMessage };

  } catch (e) {
    statusMessage = "同步表單「學生代號」選項時發生錯誤：" + e.message;
    Logger.log("AutoMove_Form 執行錯誤: " + e.message + "\nStack: " + e.stack);
    SpreadsheetApp.getActiveSpreadsheet().toast('表單選項同步失敗，請檢查日誌。', '錯誤', 7);
    return { success: false, itemsAdded: 0, message: statusMessage, error: e.message };
  }
}

// =================================================================================================
// === AutoMove 輔助函數 (用於列表處理) ===
// =================================================================================================
function getTypeFromVersion_AM(version, lookupTable_CD) { 
  for (var i = 0; i < lookupTable_CD.length; i++) { if (lookupTable_CD[i][0] && lookupTable_CD[i][0].toString().trim() === version) { if (lookupTable_CD[i][1] && lookupTable_CD[i][1].toString().trim() !== "") { return lookupTable_CD[i][1].toString().trim(); } else { Logger.log("AutoMove (列表): 找到版本號 '" + version + "'，但對應的Type (D欄) 為空。"); return null; } } } Logger.log("AutoMove (列表): 在 C:D 欄中找不到版本號 '" + version + "'。"); return null;
}
function parseRules_List_AM(type, rulesTable_GI) { 
    var typeStartIndex = -1; for (var i = 0; i < rulesTable_GI.length; i++) { if (rulesTable_GI[i][0] && rulesTable_GI[i][0].toString().trim() === type) { typeStartIndex = i; break; } } if (typeStartIndex === -1) { Logger.log("在 G:I 規則表中找不到 Type '" + type + "' 的規則定義 (for 列表)。"); return null; } var rules = { mapping: [] }; if (typeStartIndex + 3 >= rulesTable_GI.length || !rulesTable_GI[typeStartIndex + 2] || !rulesTable_GI[typeStartIndex + 3] || rulesTable_GI[typeStartIndex + 2].length < 3 || rulesTable_GI[typeStartIndex + 3].length < 3 ) { Logger.log("Type '" + type + "' 的列表規則定義不完整。"); return null; } rules.targetSheet = rulesTable_GI[typeStartIndex + 2][1]; rules.sourceSheet = rulesTable_GI[typeStartIndex + 2][2]; rules.sourceStartRow = parseInt(rulesTable_GI[typeStartIndex + 3][2], 10); if (isNaN(rules.sourceStartRow)) { Logger.log("Type '" + type + "' 的列表規則中，來源起始列不是有效數字: " + rulesTable_GI[typeStartIndex + 3][2]); return null; } for (var i = typeStartIndex + 5; i < rulesTable_GI.length; i++) { var row = rulesTable_GI[i]; if (row.length < 2) continue; var colG_val = row[0]; var targetCol = row[1]; var sourceCol = row[2]; if (!targetCol || (colG_val && typeof colG_val === 'string' && colG_val.startsWith("Type"))) { break; } if (targetCol.toString().trim() !== "") { rules.mapping.push({ target: targetCol.toString().trim(), source: (sourceCol ? sourceCol.toString().trim() : null) }); } } if (!rules.targetSheet || !rules.sourceSheet || rules.mapping.length === 0) { Logger.log("Type '" + type + "' 的列表規則定義不完整或格式錯誤 (G:I欄)。 " + JSON.stringify(rules)); return null; } return rules;
}
function writeTargetData_AM(targetSheetName, targetData) { 
  var nSS = SpreadsheetApp.getActiveSpreadsheet(); var targetSheet = nSS.getSheetByName(targetSheetName); if (!targetSheet) { throw new Error("找不到目標工作表 N 中的 '" + targetSheetName + "'。"); } var numRows = targetData.length; if (numRows === 0) { Logger.log("AutoMove (列表): 沒有資料可寫入。"); return 0; } var numCols = targetData[0] ? targetData[0].length : 1; var insertBeforeRow = 3; targetSheet.insertRowsBefore(insertBeforeRow, numRows); SpreadsheetApp.flush(); var targetRange = targetSheet.getRange(insertBeforeRow, 1, numRows, numCols); targetRange.setValues(targetData); return numRows;
}
function readSourceData_AM(oSS, sourceSheetName, sourceStartRow) { 
  try { var sourceSheet = oSS.getSheetByName(sourceSheetName); if (!sourceSheet) { throw new Error("在來源試算表「" + oSS.getName() + "」中找不到名為 '" + sourceSheetName + "' 的工作表。"); } var lastRow = sourceSheet.getLastRow(); if (lastRow < sourceStartRow) { Logger.log("來源工作表 " + sourceSheetName + " 在第 " + sourceStartRow + " 列之後沒有資料。"); return []; } var maxCols = sourceSheet.getMaxColumns(); if (maxCols === 0) { Logger.log("來源工作表 " + sourceSheetName + " 沒有任何欄位。"); return []; } var range = sourceSheet.getRange(sourceStartRow, 1, lastRow - sourceStartRow + 1, maxCols); return range.getValues(); } catch (e) { throw new Error("讀取來源試算表「" + oSS.getName() + "」的工作表「" + sourceSheetName + "」時發生錯誤: " + e.message); }
}

// =================================================================================================
// === AutoMove 輔助函數 (用於資料_名稱轉換) ===
// =================================================================================================
function getTypeFromVersion_DataName_AM(version, lookupTable_CF) { 
  for (var i = 0; i < lookupTable_CF.length; i++) { if (lookupTable_CF[i][0] && lookupTable_CF[i][0].toString().trim() === version) { if (lookupTable_CF[i][2] && lookupTable_CF[i][2].toString().trim() !== "") { return lookupTable_CF[i][2].toString().trim(); } else { Logger.log("AutoMove (名稱轉換): 找到版本號 '" + version + "'，但對應的Type (E欄) 為空。"); return null; } } } Logger.log("AutoMove (名稱轉換): 在 C:F 欄中找不到版本號 '" + version + "'。"); return null;
}
function parseRules_DataName_V2_AM(type, rulesTable_JL) { 
    Logger.log("--- Starting parseRules_DataName_V2_AM for Type: " + type + " ---"); var typeStartIndex = -1; for (var i = 0; i < rulesTable_JL.length; i++) { if (rulesTable_JL[i][0] && rulesTable_JL[i][0].toString().trim() === type) { typeStartIndex = i; Logger.log("Found Type '" + type + "' at row index: " + i); break; } } if (typeStartIndex === -1) { Logger.log("在 J:L 規則表中找不到 Type '" + type + "' 的規則定義。"); return null; } if (typeStartIndex + 4 >= rulesTable_JL.length) { Logger.log("Type '" + type + "' 的規則定義不完整 (行數不足)。"); return null; } var rules = { mappings: [] }; var sheetRow = rulesTable_JL[typeStartIndex + 2]; if (sheetRow[0].toString().trim() !== "工作表" || !sheetRow[1] || !sheetRow[2]) { Logger.log("Type '" + type + "' 的規則 '工作表' 行格式不符。"); return null; } rules.targetSheet = sheetRow[1].toString().trim(); rules.sourceSheet = sheetRow[2].toString().trim(); var startRowRow = rulesTable_JL[typeStartIndex + 3]; if (startRowRow[0].toString().trim() !== "起始列" || !startRowRow[1] || !startRowRow[2]) { Logger.log("Type '" + type + "' 的規則 '起始列' 行格式不符。"); return null; } rules.targetStartRow = parseInt(startRowRow[1], 10); rules.sourceStartRow = parseInt(startRowRow[2], 10); if (isNaN(rules.targetStartRow) || isNaN(rules.sourceStartRow)) { Logger.log("Type '" + type + "' 的規則 '起始列' 必須是數字。"); return null; } var firstMapRow = rulesTable_JL[typeStartIndex + 4]; if (firstMapRow[0].toString().trim() !== "對應欄" || !firstMapRow[1] || !firstMapRow[2]) { Logger.log("Type '" + type + "' 的規則 '對應欄' 行格式不符。"); return null; } rules.mappings.push({ target: firstMapRow[1].toString().trim(), source: firstMapRow[2].toString().trim() }); for (var i = typeStartIndex + 5; i < rulesTable_JL.length; i++) { var row = rulesTable_JL[i]; var typeCol = row[0] ? row[0].toString().trim() : ""; var targetCol = row[1] ? row[1].toString().trim() : ""; var sourceCol = row[2] ? row[2].toString().trim() : ""; if (typeCol === "" && targetCol !== "" && sourceCol !== "") { rules.mappings.push({ target: targetCol, source: sourceCol }); } else { break; } } if (rules.mappings.length === 0) { Logger.log("Type '" + type + "' 未找到任何有效的欄位對應規則。"); return null; } Logger.log("--- Finished parsing V2. Found " + rules.mappings.length + " mappings. ---"); return rules;
}

// =================================================================================================
// === AutoMove 輔助函數 (用於資料_課表) ===
// =================================================================================================
function getTypeFromVersion_TimeTable_AM(version, lookupTable_CF) {
  for (var i = 0; i < lookupTable_CF.length; i++) {
    if (lookupTable_CF[i][0] && lookupTable_CF[i][0].toString().trim() === version) {
      if (lookupTable_CF[i][3] && lookupTable_CF[i][3].toString().trim() !== "") {
        return lookupTable_CF[i][3].toString().trim();
      } else { Logger.log("AutoMove (課表): 找到版本號 '" + version + "'，但對應的Type (F欄) 為空。"); return null; }
    }
  }
  Logger.log("AutoMove (課表): 在 C:F 欄中找不到版本號 '" + version + "'。"); return null;
}

function parseRules_TimeTable_AM(type, rulesTable_MO) {
    Logger.log("--- Starting parseRules_TimeTable_AM (4-row structure) for Type: " + type + " ---");
    var typeStartIndex = -1;
    for (var i = 0; i < rulesTable_MO.length; i++) {
        if (rulesTable_MO[i][0] && rulesTable_MO[i][0].toString().trim() === type) {
            typeStartIndex = i;
            Logger.log("Found Type '" + type + "' at row index: " + i + " (Sheet Row " + (i+1) + ")");
            break;
        }
    }
    if (typeStartIndex === -1) { Logger.log("在 M:O 規則表中找不到 Type '" + type + "' 的規則定義。"); return null; }
    if (typeStartIndex + 3 >= rulesTable_MO.length) { Logger.log("Type '" + type + "' 的規則定義不完整 (行數不足 for 4-row structure)。"); return null; }
    var headerRowIndex = typeStartIndex + 1;
    var headerRow = rulesTable_MO[headerRowIndex]; 
    Logger.log("   Inspecting assumed NEW/OLD row at index " + headerRowIndex + ": [" + (headerRow ? headerRow.join(" | ") : "null") + "]");
    var sheetRowIndex = typeStartIndex + 2;
    var sheetRow = rulesTable_MO[sheetRowIndex];
    Logger.log("   Checking Sheet Row at index " + sheetRowIndex + ": [" + (sheetRow ? sheetRow.join(" | ") : "null") + "]");
    if (!sheetRow || sheetRow[0].toString().trim() !== "工作表" || !sheetRow[1] || !sheetRow[2]) { Logger.log("Type '" + type + "' 的規則 '工作表' 行格式不符或不在 Type+2 位置。"); return null; }
    var rangeRowIndex = typeStartIndex + 3;
    var rangeRow = rulesTable_MO[rangeRowIndex];
    Logger.log("   Checking Range Row at index " + rangeRowIndex + ": [" + (rangeRow ? rangeRow.join(" | ") : "null") + "]");
    if (!rangeRow || rangeRow[0].toString().trim() !== "範圍" || !rangeRow[1] || !rangeRow[2]) { Logger.log("Type '" + type + "' 的規則 '範圍' 行格式不符或不在 Type+3 位置。 Expected '範圍'."); return null; }
    var rules = {
        targetSheet: sheetRow[1].toString().trim(), sourceSheet: sheetRow[2].toString().trim(),
        targetRangeA1: rangeRow[1].toString().trim(), sourceRangeA1: rangeRow[2].toString().trim()
    };
    Logger.log("   Parsed Rule: S_Sheet=" + rules.sourceSheet + ", S_Range=" + rules.sourceRangeA1 + " -> T_Sheet=" + rules.targetSheet + ", T_Range=" + rules.targetRangeA1);
    Logger.log("--- Finished parsing TimeTable (4-row structure). ---"); return rules;
}

// =================================================================================================
// === 通用輔助函數 ===
// =================================================================================================
function extractIdFromUrl_shared(url) {
  if (!url || typeof url !== 'string') {
    Logger.log("extractIdFromUrl_shared: 傳入的 URL 為空或非字串: " + url);
    return null;
  }
  var match = url.match(/spreadsheets\/d\/([a-zA-Z0-9_-]+)(?:\/|$)/); 
  if (match && match[1]) {
    return match[1];
  } else {
    Logger.log("extractIdFromUrl_shared: 無法從 URL 中提取 ID: " + url);
    return null;
  }
}

function colToIndex_AM(colLetter) { 
    if (!colLetter || typeof colLetter !== 'string' || colLetter.trim() === "") { throw new Error("無效的欄位字母傳入 colToIndex_AM: '" + colLetter + "'"); } var c = colLetter.toUpperCase().trim(); var col = 0; for (var i = 0; i < c.length; i++) { var charCode = c.charCodeAt(i); if (charCode < 65 || charCode > 90) { throw new Error("欄位字母包含無效字元: '" + c.charAt(i) + "' in '" + colLetter + "'"); } col = col * 26 + (charCode - 64); } return col - 1;
}
function indexToCol_AM(index) { 
    var col = ""; var temp; index++; while (index > 0) { temp = (index - 1) % 26; col = String.fromCharCode(temp + 65) + col; index = (index - temp - 1) / 26; } return col;
}
function processData_AM(sourceData, mapping) { 
    var targetData = []; var numTargetCols = 0; if (!mapping || mapping.length === 0) { throw new Error("processData_AM: 映射規則 (mapping) 為空或未定義。"); } mapping.forEach(function(map){ if (!map.target) { throw new Error("processData_AM: 列表的映射規則缺少目標欄位。"); } var targetIndex = colToIndex_AM(map.target); if(targetIndex > numTargetCols) numTargetCols = targetIndex; }); numTargetCols +=1; sourceData.forEach(function(sourceRow) { if (sourceRow.every(function(cell) { return cell === "" || cell === null; })) { return; } var newRow = Array(numTargetCols).fill(""); mapping.forEach(function(map) { if (map.target && map.target.trim() !== "") { var targetIndex = colToIndex_AM(map.target); if (map.source && map.source.trim() !== "") { var sourceIndex = colToIndex_AM(map.source); if (sourceIndex >= 0 && sourceIndex < sourceRow.length && targetIndex >= 0 && targetIndex < numTargetCols) { newRow[targetIndex] = sourceRow[sourceIndex]; } } } }); targetData.push(newRow); }); return targetData;
}

// =================================================================================================
// === 結果顯示對話框 (showImportSuccessDialog_AM) ===
// =================================================================================================
function showImportSuccessDialog_AM(rowCountList, nameRowsCopied, timeTableProcessed, sourceSheetName_O, formUpdateResult) { 
  var message = "已成功從舊試算表「<b>" + sourceSheetName_O + "</b>」搬移資料。<br/><br/>"; 

  if (rowCountList >= 0) {
    message += "「📋列表」： " + (rowCountList > 0 ? "成功搬移 <b>" + rowCountList + "</b> 筆資料。<br/>" : "沒有資料可搬移。<br/>");
  } else {
    message += "「📋列表」： 處理失敗或被跳過。<br/>";
  }

  if (nameRowsCopied >= 0) { 
    message += "「🔃名稱轉換」： " + (nameRowsCopied > 0 ? "已成功處理 <b>" + nameRowsCopied + "</b> 列相關資料。<br/>" : (nameRowsCopied === 0 ? "沒有資料可搬移或無欄位成功處理。<br/>" : "處理失敗或被跳過。<br/>"));
  } else { 
    message += "「🔃名稱轉換」： 處理失敗或被跳過。<br/>";
  }

  if (timeTableProcessed >= 0) {
    message += "「🕖課堂時間」： " + (timeTableProcessed > 0 ? "已成功搬移。<br/>" : "沒有資料可搬移或無需處理。<br/>");
  } else {
    message += "「🕖課堂時間」： 處理失敗或被跳過。<br/>";
  }

  message += "<br/>"; 

  if (formUpdateResult) {
    message += "「⚙️表單調整 (學生代號選項)」： ";
    if (formUpdateResult.success) {
      if (formUpdateResult.itemsAdded > 0) {
        message += "成功同步/新增 <b>" + formUpdateResult.itemsAdded + "</b> 個選項。<br/>"; // 修改訊息以反映同步
      } else {
        message += "已執行，但無新選項加入 (可能選項已同步或來源表單無選項)。<br/>"; // 修改訊息
      }
    } else {
      message += "處理失敗 - " + (formUpdateResult.message || "未知錯誤") + "<br/>";
    }
  } else {
    message += "「⚙️表單調整 (學生代號選項)」： 狀態未知或未執行。<br/>";
  }

  message = message.replace(/<br\/>$/, ""); 

  var htmlContent = `
    <!DOCTYPE html><html><head><base target="_top">
    <link rel="preconnect" href="https://fonts.googleapis.com"><link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
    <link href="https://fonts.googleapis.com/css2?family=Noto+Sans+TC:wght@400;700&display=swap" rel="stylesheet">
    <style>
      body { font-family: 'Noto Sans TC', sans-serif; padding: 20px 30px; text-align: center; line-height: 1.8; color: #333; }
      h2 { color: #4CAF50; font-weight: 700; margin-bottom: 25px; }
      p { font-size: 15px; margin: 0 0 10px 0; text-align: left; } 
      p b { font-size: 16px; color: #007bff; font-weight: 700;}
      .dialog-content { margin-bottom: 25px; } 
      button {
        font-family: 'Noto Sans TC', sans-serif; padding: 12px 25px; border: none;
        background-color: #f8d86d; color: #333; font-weight: 700;
        border-radius: 5px; cursor: pointer; font-size: 15px;
        transition: background-color 0.2s ease; box-shadow: 0 2px 4px rgba(0,0,0,0.1);
      }
      button:hover { background-color: #f6c13e; }
    </style>
    </head><body>
      <h2>🎉 🚚搬移與調整完成！🎉</h2>
      <div class="dialog-content">
        <p>${message}</p>
      </div>
      <button onclick="google.script.host.close()">太棒了！開始使用</button>
    </body></html>`;
  var htmlOutput = HtmlService.createHtmlOutput(htmlContent).setWidth(550).setHeight(520); 
  SpreadsheetApp.getUi().showModalDialog(htmlOutput, '🚚 資料搬移與表單調整結果');
}























/**
 * ----------------------------------------------------
 * 主要功能：執行日曆填報 (V2.5 - 新增 B 欄名稱清理)
 * ----------------------------------------------------
 * ...
 * 5. 依據關鍵字規則，將活動資料填入新工作表 
 * ( ✨ 新增：B 欄 "學生代號" 將根據「✅資料」E 欄進行清理)
 * ( "忽略不計入" 的項目將被完全跳過)
 * ( 活動開始時間填入 I 欄)
 * ----------------------------------------------------
 */
function runCalendarReport() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ui = SpreadsheetApp.getUi();

  // --- 1. 讀取「⌛填報」工作表的設定 ---
  const configSheet = ss.getSheetByName("⌛填報");
  if (!configSheet) {
    ui.alert("錯誤：找不到「⌛填報」工作表。");
    return;
  }
  
  // ( ✨ 新增) 讀取「✅資料」工作表的 E 欄清單
  const dataSheet = ss.getSheetByName("✅資料");
  if (!dataSheet) {
    ui.alert("錯誤：找不到「✅資料」工作表。");
    return;
  }
  
  // 獲取 E 欄所有資料，轉換為一維陣列，過濾空值，並按長度排序 (長的優先)
  const cleanNamesList = dataSheet
    .getRange("E:E")
    .getValues()
    .flat() // [[a],[b]] -> [a,b]
    .filter(String) // 濾掉空字串
    .sort((a, b) => b.length - a.length); // 關鍵：長的優先比對
  
  if (cleanNamesList.length === 0) {
      ui.alert("警告：在「✅資料」工作表的 E 欄中找不到任何可供比對的名稱。腳本將繼續執行，但 B 欄不會被清理。");
  }

  // --- 2. 讀取關鍵字規則 (來自 "⌛填報") ---
  const rules = loadKeywordRules(configSheet);
  if (rules.length === 0) {
    ui.alert("錯誤：在「⌛填報」工作表中找不到任何服務項目規則。");
    return;
  }

  // --- 3. 讀取設定並複製「📆temp」工作表 ---
  const calendarId = findValueInColumnE(configSheet, "日曆ID"); 
  const startDateValue = findValueInColumnE(configSheet, "開始日期");
  const endDateValue = findValueInColumnE(configSheet, "結束日期");

  if (!calendarId || !startDateValue || !endDateValue) {
    ui.alert("錯誤：在「⌛填報」工作表中找不到 '日曆ID'、'開始日期' 或 '結束日期' 的設定。");
    return;
  }
  
  const startDate = new Date(startDateValue);
  const endDate = new Date(endDateValue);
  endDate.setHours(23, 59, 59, 999); 

  const tempSheet = ss.getSheetByName("📆temp");
  if (!tempSheet) {
    ui.alert("錯誤：找不到「📆temp」範本工作表。");
    return;
  }
  const destSheetName = "📆本月日曆填報";
  let destSheet = ss.getSheetByName(destSheetName);
  if (destSheet) {
    ss.deleteSheet(destSheet);
  }
  destSheet = tempSheet.copyTo(ss).setName(destSheetName);
  destSheet.activate();

  // --- 4. 獲取日曆活動 ---
  let calendar;
  try {
    calendar = CalendarApp.getCalendarById(calendarId);
  } catch (e) {
    ui.alert(`錯誤：無法存取日曆 ID "${calendarId}"。\n\n錯誤訊息：${e.message}`);
    return;
  }
  if (!calendar) {
    ui.alert(`錯誤：找不到日曆 ID "${calendarId}"。`);
    return;
  }

  const events = calendar.getEvents(startDate, endDate);
  
  // --- 5. ( ✨ 已修改 ✨ ) 依規則處理活動並填入新工作表 ---
  const headerRow = findHeaderRow(destSheet, "日期", "A"); 
  if (headerRow === -1) {
    ui.alert("錯誤：在「📆本月日曆填報」工作表的 A 欄中找不到 '日期' 標題。");
    return;
  }

  const outputData = [];
  const spreadsheetTimeZone = ss.getSpreadsheetTimeZone();

  events.forEach(event => {
    const originalEventTitle = event.getTitle(); // 日曆上的原始標題
    const eventStartTimeObj = event.getStartTime();
    
    const eventDate = Utilities.formatDate(eventStartTimeObj, spreadsheetTimeZone, "yyyy-MM-dd");
    const eventTime = Utilities.formatDate(eventStartTimeObj, spreadsheetTimeZone, "HH:mm");

    // ( ✨ 新增) 呼叫輔助功能來比對並清理 B 欄名稱
    const processedTitle = getCleanStudentName(originalEventTitle, cleanNamesList);

    let matched = false;
    let skip = false; 
    let option = "個別輔導"; 
    let serviceItem = "";     

    // 遍歷所有規則 (C 欄和 D 欄)
    for (const rule of rules) {
      for (const keyword of rule.keywords) {
        if (originalEventTitle.includes(keyword)) { 
          if (rule.item === "忽略不計入") { 
            skip = true; 
          } else {
            option = "相關服務";
            serviceItem = rule.item;
          }
          matched = true; 
          break; 
        }
      }
      if (matched) {
        break; 
      }
    }

    if (!skip) { 
      outputData.push([
        eventDate,       // A 欄
        processedTitle,  // B 欄 ( ✨ 修改) 使用處理過的乾淨名稱
        option,          // C 欄
        serviceItem,     // D 欄
        null,            // E 欄
        null,            // F 欄
        null,            // G 欄
        null,            // H 欄
        eventTime        // I 欄
      ]);
    }
  });
  
  // 寫入 9 欄資料 (A 到 I)
  if (outputData.length > 0) {
    destSheet.getRange(headerRow + 1, 1, outputData.length, 9) 
             .setValues(outputData);
  }

  ui.alert("日曆填報完成！已成功寫入 " + outputData.length + " 筆活動。");
}


// --- 輔助功能區 ---

/**
 * (輔助功能 1 - 不變)
 * 從「⌛填報」工作表讀取關鍵字規則 (C/D 欄)
 */
function loadKeywordRules(sheet) {
  const data = sheet.getDataRange().getValues();
  const rules = [];
  let startFound = false;

  const START_KEY = "服務項目";
  const END_KEY = "...點開左側 + 號編輯";
  const SERVICE_COL_INDEX = 2; // C 欄
  const KEYWORD_COL_INDEX = 4; // E 欄

  for (let i = 0; i < data.length; i++) {
    const serviceCell = data[i][SERVICE_COL_INDEX];

    if (!startFound && serviceCell === START_KEY) {
      startFound = true;
      continue; 
    }

    if (startFound) {
      if (serviceCell === END_KEY) {
        break;
      }

      const keywordsRaw = data[i][KEYWORD_COL_INDEX] ? String(data[i][KEYWORD_COL_INDEX]) : "";
      
      if (serviceCell && keywordsRaw) {
        const keywords = keywordsRaw
          .replace(/，/g, ',')
          .split(',')
          .map(k => k.trim())
          .filter(k => k);

        if (keywords.length > 0) {
          rules.push({
            item: String(serviceCell).trim(),
            keywords: keywords
          });
        }
      }
    }
  }
  return rules;
}


/**
 * (輔助功能 2 - 不變)
 * 尋找 C 欄標題，返回 E 欄的值
 */
function findValueInColumnE(sheet, key) {
  const data = sheet.getDataRange().getValues();
  const KEY_COLUMN_INDEX = 2; // C 欄
  const VALUE_COLUMN_INDEX = 4; // E 欄

  for (let i = 0; i < data.length; i++) {
    if (data[i][KEY_COLUMN_INDEX] === key) {
      return data[i][VALUE_COLUMN_INDEX]; 
    }
  }
  return null;
}

/**
 * (輔助功能 3 - 不變)
 * 尋找標題列
 */
function findHeaderRow(sheet, headerName, columnName) {
  const columnData = sheet.getRange(columnName + ":" + columnName).getValues();
  for (let i = 0; i < columnData.length; i++) {
    if (columnData[i][0] === headerName) {
      return i + 1; // 返回 1-based 的列數
    }
  }
  return -1; // 找不到
}

/**
 * ( ✨ 輔助功能 4 - 新增 ✨ )
 * 根據「✅資料」清單，比對並清理活動名稱 (B 欄)
 * @param {string} originalTitle 日曆上的原始活動標題
 * @param {Array<string>} cleanNamesList 從「✅資料」E欄載入的清單 (已按長度排序)
 * @return {string} 匹配到的乾淨名稱，或原始標題
 */
function getCleanStudentName(originalTitle, cleanNamesList) {
  // 因為 cleanNamesList 已經按長度從長到短排序
  // 我們會先比對 "508陳O儒" (長的)，再比對 "陳O儒" (短的)
  for (const cleanName of cleanNamesList) {
    if (originalTitle.includes(cleanName)) {
      return cleanName; // 找到第一個 (最長的) 匹配項就回傳
    }
  }
  return originalTitle; // 找不到任何匹配項，回傳原文
}

// ===== DIAG FILE MAP =====
var __DIAG_BACKEND_FILE_MAP__ = [{"file":"SysConfig.js","startLine":3,"endLine":189},{"file":"AdminReset.js","startLine":192,"endLine":508},{"file":"code.js","startLine":511,"endLine":1726},{"file":"DataMonth.js","startLine":1729,"endLine":3506},{"file":"FillReport.js","startLine":3509,"endLine":5039},{"file":"MoveData.js","startLine":5042,"endLine":5686},{"file":"StatsIndiv.js","startLine":5689,"endLine":6184},{"file":"CalendarSync.js","startLine":6187,"endLine":6885},{"file":"EmailReminder.js","startLine":6888,"endLine":8432},{"file":"Notice.js","startLine":8435,"endLine":10341},{"file":"SheetDoctor.js","startLine":10344,"endLine":11056},{"file":"DiagRecorder.js","startLine":11059,"endLine":11851},{"file":"巨集.js","startLine":11854,"endLine":13392}];

// ===== EXPORTED FUNCTIONS =====
return {
  "AutoMove": (typeof AutoMove === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("AutoMove", AutoMove) : AutoMove) : undefined),
  "AutoMove_DataName": (typeof AutoMove_DataName === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("AutoMove_DataName", AutoMove_DataName) : AutoMove_DataName) : undefined),
  "AutoMove_DataTimeTable": (typeof AutoMove_DataTimeTable === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("AutoMove_DataTimeTable", AutoMove_DataTimeTable) : AutoMove_DataTimeTable) : undefined),
  "AutoMove_Form": (typeof AutoMove_Form === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("AutoMove_Form", AutoMove_Form) : AutoMove_Form) : undefined),
  "AutoMove_LegacyBackup_": (typeof AutoMove_LegacyBackup_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("AutoMove_LegacyBackup_", AutoMove_LegacyBackup_) : AutoMove_LegacyBackup_) : undefined),
  "AutoMove_List": (typeof AutoMove_List === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("AutoMove_List", AutoMove_List) : AutoMove_List) : undefined),
  "AutoUpload": (typeof AutoUpload === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("AutoUpload", AutoUpload) : AutoUpload) : undefined),
  "LOCK": (typeof LOCK === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("LOCK", LOCK) : LOCK) : undefined),
  "__diagWrapFn_": (typeof __diagWrapFn_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("__diagWrapFn_", __diagWrapFn_) : __diagWrapFn_) : undefined),
  "activateSheetByName": (typeof activateSheetByName === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("activateSheetByName", activateSheetByName) : activateSheetByName) : undefined),
  "addInteractiveImages": (typeof addInteractiveImages === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("addInteractiveImages", addInteractiveImages) : addInteractiveImages) : undefined),
  "addRecord": (typeof addRecord === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("addRecord", addRecord) : addRecord) : undefined),
  "adminResetAllDataForDistribution": (typeof adminResetAllDataForDistribution === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("adminResetAllDataForDistribution", adminResetAllDataForDistribution) : adminResetAllDataForDistribution) : undefined),
  "adminResetTemplateForRelease": (typeof adminResetTemplateForRelease === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("adminResetTemplateForRelease", adminResetTemplateForRelease) : adminResetTemplateForRelease) : undefined),
  "appendDiagEvents": (typeof appendDiagEvents === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("appendDiagEvents", appendDiagEvents) : appendDiagEvents) : undefined),
  "appendDiagEventsInternal_": (typeof appendDiagEventsInternal_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("appendDiagEventsInternal_", appendDiagEventsInternal_) : appendDiagEventsInternal_) : undefined),
  "appendPassiveError_": (typeof appendPassiveError_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("appendPassiveError_", appendPassiveError_) : appendPassiveError_) : undefined),
  "appendRelatedServiceFromMonthStudio": (typeof appendRelatedServiceFromMonthStudio === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("appendRelatedServiceFromMonthStudio", appendRelatedServiceFromMonthStudio) : appendRelatedServiceFromMonthStudio) : undefined),
  "appendValues_AU": (typeof appendValues_AU === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("appendValues_AU", appendValues_AU) : appendValues_AU) : undefined),
  "applyDataSheetSemesterFilter": (typeof applyDataSheetSemesterFilter === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("applyDataSheetSemesterFilter", applyDataSheetSemesterFilter) : applyDataSheetSemesterFilter) : undefined),
  "applyFillFixesAndExport": (typeof applyFillFixesAndExport === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("applyFillFixesAndExport", applyFillFixesAndExport) : applyFillFixesAndExport) : undefined),
  "applySheetDoctorRepair": (typeof applySheetDoctorRepair === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("applySheetDoctorRepair", applySheetDoctorRepair) : applySheetDoctorRepair) : undefined),
  "buildAdHocHelpText_": (typeof buildAdHocHelpText_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("buildAdHocHelpText_", buildAdHocHelpText_) : buildAdHocHelpText_) : undefined),
  "buildCheckboxChoiceText_": (typeof buildCheckboxChoiceText_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("buildCheckboxChoiceText_", buildCheckboxChoiceText_) : buildCheckboxChoiceText_) : undefined),
  "buildCombinedFillReport_": (typeof buildCombinedFillReport_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("buildCombinedFillReport_", buildCombinedFillReport_) : buildCombinedFillReport_) : undefined),
  "buildDiagStatusPayload_": (typeof buildDiagStatusPayload_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("buildDiagStatusPayload_", buildDiagStatusPayload_) : buildDiagStatusPayload_) : undefined),
  "buildIndivResponse_": (typeof buildIndivResponse_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("buildIndivResponse_", buildIndivResponse_) : buildIndivResponse_) : undefined),
  "buildManualSectionObj_": (typeof buildManualSectionObj_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("buildManualSectionObj_", buildManualSectionObj_) : buildManualSectionObj_) : undefined),
  "buildMonthPageResponse_": (typeof buildMonthPageResponse_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("buildMonthPageResponse_", buildMonthPageResponse_) : buildMonthPageResponse_) : undefined),
  "buildMonthPrintData_": (typeof buildMonthPrintData_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("buildMonthPrintData_", buildMonthPrintData_) : buildMonthPrintData_) : undefined),
  "buildMultiMonthFillReport_": (typeof buildMultiMonthFillReport_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("buildMultiMonthFillReport_", buildMultiMonthFillReport_) : buildMultiMonthFillReport_) : undefined),
  "buildNoticeThumbUrl_": (typeof buildNoticeThumbUrl_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("buildNoticeThumbUrl_", buildNoticeThumbUrl_) : buildNoticeThumbUrl_) : undefined),
  "buildReceiptEmailHtml_": (typeof buildReceiptEmailHtml_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("buildReceiptEmailHtml_", buildReceiptEmailHtml_) : buildReceiptEmailHtml_) : undefined),
  "buildReminderEmailHtml_": (typeof buildReminderEmailHtml_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("buildReminderEmailHtml_", buildReminderEmailHtml_) : buildReminderEmailHtml_) : undefined),
  "bulkUpdateStudentName": (typeof bulkUpdateStudentName === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("bulkUpdateStudentName", bulkUpdateStudentName) : bulkUpdateStudentName) : undefined),
  "bumpSheetRevision_": (typeof bumpSheetRevision_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("bumpSheetRevision_", bumpSheetRevision_) : bumpSheetRevision_) : undefined),
  "cellStr_": (typeof cellStr_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("cellStr_", cellStr_) : cellStr_) : undefined),
  "checkPermissions_AU": (typeof checkPermissions_AU === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("checkPermissions_AU", checkPermissions_AU) : checkPermissions_AU) : undefined),
  "classifyListServiceToSec_": (typeof classifyListServiceToSec_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("classifyListServiceToSec_", classifyListServiceToSec_) : classifyListServiceToSec_) : undefined),
  "clearDiagRecorderLogs": (typeof clearDiagRecorderLogs === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("clearDiagRecorderLogs", clearDiagRecorderLogs) : clearDiagRecorderLogs) : undefined),
  "clearMonthManualRow": (typeof clearMonthManualRow === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("clearMonthManualRow", clearMonthManualRow) : clearMonthManualRow) : undefined),
  "colIndexToLetter_": (typeof colIndexToLetter_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("colIndexToLetter_", colIndexToLetter_) : colIndexToLetter_) : undefined),
  "colToIndex_AM": (typeof colToIndex_AM === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("colToIndex_AM", colToIndex_AM) : colToIndex_AM) : undefined),
  "collectAllPastStudentBundle_": (typeof collectAllPastStudentBundle_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("collectAllPastStudentBundle_", collectAllPastStudentBundle_) : collectAllPastStudentBundle_) : undefined),
  "collectAllPastStudentOptions_": (typeof collectAllPastStudentOptions_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("collectAllPastStudentOptions_", collectAllPastStudentOptions_) : collectAllPastStudentOptions_) : undefined),
  "collectDiagSnapshot_": (typeof collectDiagSnapshot_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("collectDiagSnapshot_", collectDiagSnapshot_) : collectDiagSnapshot_) : undefined),
  "completeWelcomeOnboarding": (typeof completeWelcomeOnboarding === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("completeWelcomeOnboarding", completeWelcomeOnboarding) : completeWelcomeOnboarding) : undefined),
  "computeLatestGradeNum_": (typeof computeLatestGradeNum_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("computeLatestGradeNum_", computeLatestGradeNum_) : computeLatestGradeNum_) : undefined),
  "computeLatestInfo_": (typeof computeLatestInfo_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("computeLatestInfo_", computeLatestInfo_) : computeLatestInfo_) : undefined),
  "computeNextWeekDatesFromBase_": (typeof computeNextWeekDatesFromBase_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("computeNextWeekDatesFromBase_", computeNextWeekDatesFromBase_) : computeNextWeekDatesFromBase_) : undefined),
  "computeReminderDateRange_": (typeof computeReminderDateRange_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("computeReminderDateRange_", computeReminderDateRange_) : computeReminderDateRange_) : undefined),
  "computeSingleSpreadsheetReport_": (typeof computeSingleSpreadsheetReport_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("computeSingleSpreadsheetReport_", computeSingleSpreadsheetReport_) : computeSingleSpreadsheetReport_) : undefined),
  "copyAndAppendData_AU": (typeof copyAndAppendData_AU === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("copyAndAppendData_AU", copyAndAppendData_AU) : copyAndAppendData_AU) : undefined),
  "copyValues_AU": (typeof copyValues_AU === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("copyValues_AU", copyValues_AU) : copyValues_AU) : undefined),
  "deleteAllOverGridImagesOnActiveSheet": (typeof deleteAllOverGridImagesOnActiveSheet === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("deleteAllOverGridImagesOnActiveSheet", deleteAllOverGridImagesOnActiveSheet) : deleteAllOverGridImagesOnActiveSheet) : undefined),
  "deleteRecord": (typeof deleteRecord === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("deleteRecord", deleteRecord) : deleteRecord) : undefined),
  "deleteRecordWithSnapshot": (typeof deleteRecordWithSnapshot === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("deleteRecordWithSnapshot", deleteRecordWithSnapshot) : deleteRecordWithSnapshot) : undefined),
  "deleteSysConfigKey_": (typeof deleteSysConfigKey_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("deleteSysConfigKey_", deleteSysConfigKey_) : deleteSysConfigKey_) : undefined),
  "detectSpillBlockers_": (typeof detectSpillBlockers_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("detectSpillBlockers_", detectSpillBlockers_) : detectSpillBlockers_) : undefined),
  "diagnoseSheetIssue": (typeof diagnoseSheetIssue === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("diagnoseSheetIssue", diagnoseSheetIssue) : diagnoseSheetIssue) : undefined),
  "disableAutoOpenSidebarTrigger": (typeof disableAutoOpenSidebarTrigger === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("disableAutoOpenSidebarTrigger", disableAutoOpenSidebarTrigger) : disableAutoOpenSidebarTrigger) : undefined),
  "dismissEmailReminderPromo": (typeof dismissEmailReminderPromo === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("dismissEmailReminderPromo", dismissEmailReminderPromo) : dismissEmailReminderPromo) : undefined),
  "doGet": (typeof doGet === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("doGet", doGet) : doGet) : undefined),
  "duplicateRecord": (typeof duplicateRecord === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("duplicateRecord", duplicateRecord) : duplicateRecord) : undefined),
  "enableAutoOpenSidebarTrigger": (typeof enableAutoOpenSidebarTrigger === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("enableAutoOpenSidebarTrigger", enableAutoOpenSidebarTrigger) : enableAutoOpenSidebarTrigger) : undefined),
  "ensureConfirmFormSubmitTrigger_": (typeof ensureConfirmFormSubmitTrigger_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("ensureConfirmFormSubmitTrigger_", ensureConfirmFormSubmitTrigger_) : ensureConfirmFormSubmitTrigger_) : undefined),
  "ensureFormSubmitTrigger_": (typeof ensureFormSubmitTrigger_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("ensureFormSubmitTrigger_", ensureFormSubmitTrigger_) : ensureFormSubmitTrigger_) : undefined),
  "ensureMoveSynonymTableOnSheet": (typeof ensureMoveSynonymTableOnSheet === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("ensureMoveSynonymTableOnSheet", ensureMoveSynonymTableOnSheet) : ensureMoveSynonymTableOnSheet) : undefined),
  "ensureOpenSidebarTrigger_": (typeof ensureOpenSidebarTrigger_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("ensureOpenSidebarTrigger_", ensureOpenSidebarTrigger_) : ensureOpenSidebarTrigger_) : undefined),
  "escapeEmailHtml_": (typeof escapeEmailHtml_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("escapeEmailHtml_", escapeEmailHtml_) : escapeEmailHtml_) : undefined),
  "estimateSpillWidth_": (typeof estimateSpillWidth_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("estimateSpillWidth_", estimateSpillWidth_) : estimateSpillWidth_) : undefined),
  "executeOneClickReport": (typeof executeOneClickReport === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("executeOneClickReport", executeOneClickReport) : executeOneClickReport) : undefined),
  "expandFillMonths_": (typeof expandFillMonths_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("expandFillMonths_", expandFillMonths_) : expandFillMonths_) : undefined),
  "exportDiagReport": (typeof exportDiagReport === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("exportDiagReport", exportDiagReport) : exportDiagReport) : undefined),
  "extractIdFromUrl_shared": (typeof extractIdFromUrl_shared === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("extractIdFromUrl_shared", extractIdFromUrl_shared) : extractIdFromUrl_shared) : undefined),
  "extractNoticeDriveFileId_": (typeof extractNoticeDriveFileId_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("extractNoticeDriveFileId_", extractNoticeDriveFileId_) : extractNoticeDriveFileId_) : undefined),
  "extractNumbersCsv_": (typeof extractNumbersCsv_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("extractNumbersCsv_", extractNumbersCsv_) : extractNumbersCsv_) : undefined),
  "extractSpreadsheetId_": (typeof extractSpreadsheetId_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("extractSpreadsheetId_", extractSpreadsheetId_) : extractSpreadsheetId_) : undefined),
  "fetchCalendarEventsUtf8_": (typeof fetchCalendarEventsUtf8_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("fetchCalendarEventsUtf8_", fetchCalendarEventsUtf8_) : fetchCalendarEventsUtf8_) : undefined),
  "fetchStudentLogsFromList_": (typeof fetchStudentLogsFromList_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("fetchStudentLogsFromList_", fetchStudentLogsFromList_) : fetchStudentLogsFromList_) : undefined),
  "fillinmonth": (typeof fillinmonth === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("fillinmonth", fillinmonth) : fillinmonth) : undefined),
  "fillinmonthafterprint": (typeof fillinmonthafterprint === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("fillinmonthafterprint", fillinmonthafterprint) : fillinmonthafterprint) : undefined),
  "findColumnIndex_": (typeof findColumnIndex_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("findColumnIndex_", findColumnIndex_) : findColumnIndex_) : undefined),
  "findHeaderRow": (typeof findHeaderRow === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("findHeaderRow", findHeaderRow) : findHeaderRow) : undefined),
  "findHeaderRowByKeywords_": (typeof findHeaderRowByKeywords_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("findHeaderRowByKeywords_", findHeaderRowByKeywords_) : findHeaderRowByKeywords_) : undefined),
  "findListCol_": (typeof findListCol_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("findListCol_", findListCol_) : findListCol_) : undefined),
  "findValueInColumnE": (typeof findValueInColumnE === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("findValueInColumnE", findValueInColumnE) : findValueInColumnE) : undefined),
  "formatDateYmd_": (typeof formatDateYmd_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("formatDateYmd_", formatDateYmd_) : formatDateYmd_) : undefined),
  "formatDiagTime_": (typeof formatDiagTime_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("formatDiagTime_", formatDiagTime_) : formatDiagTime_) : undefined),
  "formatHourLabel_": (typeof formatHourLabel_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("formatHourLabel_", formatHourLabel_) : formatHourLabel_) : undefined),
  "formatListRowRange_": (typeof formatListRowRange_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("formatListRowRange_", formatListRowRange_) : formatListRowRange_) : undefined),
  "formatNoticeYmd_": (typeof formatNoticeYmd_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("formatNoticeYmd_", formatNoticeYmd_) : formatNoticeYmd_) : undefined),
  "formatReminderScheduleSummary_": (typeof formatReminderScheduleSummary_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("formatReminderScheduleSummary_", formatReminderScheduleSummary_) : formatReminderScheduleSummary_) : undefined),
  "formatTimeHm_": (typeof formatTimeHm_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("formatTimeHm_", formatTimeHm_) : formatTimeHm_) : undefined),
  "formatYmdSimple_": (typeof formatYmdSimple_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("formatYmdSimple_", formatYmdSimple_) : formatYmdSimple_) : undefined),
  "getActiveSheetName": (typeof getActiveSheetName === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("getActiveSheetName", getActiveSheetName) : getActiveSheetName) : undefined),
  "getCleanStudentName": (typeof getCleanStudentName === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("getCleanStudentName", getCleanStudentName) : getCleanStudentName) : undefined),
  "getDataPageInfo": (typeof getDataPageInfo === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("getDataPageInfo", getDataPageInfo) : getDataPageInfo) : undefined),
  "getDefaultEmailAddress_": (typeof getDefaultEmailAddress_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("getDefaultEmailAddress_", getDefaultEmailAddress_) : getDefaultEmailAddress_) : undefined),
  "getDefaultEmailReminderConfig_": (typeof getDefaultEmailReminderConfig_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("getDefaultEmailReminderConfig_", getDefaultEmailReminderConfig_) : getDefaultEmailReminderConfig_) : undefined),
  "getDefaultListCalendarSyncConfig_": (typeof getDefaultListCalendarSyncConfig_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("getDefaultListCalendarSyncConfig_", getDefaultListCalendarSyncConfig_) : getDefaultListCalendarSyncConfig_) : undefined),
  "getDiagRecorderStatus": (typeof getDiagRecorderStatus === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("getDiagRecorderStatus", getDiagRecorderStatus) : getDiagRecorderStatus) : undefined),
  "getDiagState_": (typeof getDiagState_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("getDiagState_", getDiagState_) : getDiagState_) : undefined),
  "getDropdownOptions": (typeof getDropdownOptions === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("getDropdownOptions", getDropdownOptions) : getDropdownOptions) : undefined),
  "getEmailReminderInitData": (typeof getEmailReminderInitData === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("getEmailReminderInitData", getEmailReminderInitData) : getEmailReminderInitData) : undefined),
  "getEmailReminderSidebarBadge": (typeof getEmailReminderSidebarBadge === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("getEmailReminderSidebarBadge", getEmailReminderSidebarBadge) : getEmailReminderSidebarBadge) : undefined),
  "getFillFixModalData": (typeof getFillFixModalData === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("getFillFixModalData", getFillFixModalData) : getFillFixModalData) : undefined),
  "getFillPageInitData": (typeof getFillPageInitData === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("getFillPageInitData", getFillPageInitData) : getFillPageInitData) : undefined),
  "getFillPreviewCacheKey_": (typeof getFillPreviewCacheKey_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("getFillPreviewCacheKey_", getFillPreviewCacheKey_) : getFillPreviewCacheKey_) : undefined),
  "getHeaderIndexMap_": (typeof getHeaderIndexMap_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("getHeaderIndexMap_", getHeaderIndexMap_) : getHeaderIndexMap_) : undefined),
  "getIndivPageData": (typeof getIndivPageData === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("getIndivPageData", getIndivPageData) : getIndivPageData) : undefined),
  "getIndivPrintModalData": (typeof getIndivPrintModalData === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("getIndivPrintModalData", getIndivPrintModalData) : getIndivPrintModalData) : undefined),
  "getLastDataRow_": (typeof getLastDataRow_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("getLastDataRow_", getLastDataRow_) : getLastDataRow_) : undefined),
  "getLastDayOfMonth_": (typeof getLastDayOfMonth_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("getLastDayOfMonth_", getLastDayOfMonth_) : getLastDayOfMonth_) : undefined),
  "getLineSeedFontData": (typeof getLineSeedFontData === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("getLineSeedFontData", getLineSeedFontData) : getLineSeedFontData) : undefined),
  "getListCalendarSyncInitData": (typeof getListCalendarSyncInitData === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("getListCalendarSyncInitData", getListCalendarSyncInitData) : getListCalendarSyncInitData) : undefined),
  "getListData": (typeof getListData === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("getListData", getListData) : getListData) : undefined),
  "getMonthPageData": (typeof getMonthPageData === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("getMonthPageData", getMonthPageData) : getMonthPageData) : undefined),
  "getMonthQuickAddOptions": (typeof getMonthQuickAddOptions === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("getMonthQuickAddOptions", getMonthQuickAddOptions) : getMonthQuickAddOptions) : undefined),
  "getMonthSectionServiceMap_": (typeof getMonthSectionServiceMap_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("getMonthSectionServiceMap_", getMonthSectionServiceMap_) : getMonthSectionServiceMap_) : undefined),
  "getMonthStudioInitData": (typeof getMonthStudioInitData === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("getMonthStudioInitData", getMonthStudioInitData) : getMonthStudioInitData) : undefined),
  "getMonthStudioPrintData": (typeof getMonthStudioPrintData === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("getMonthStudioPrintData", getMonthStudioPrintData) : getMonthStudioPrintData) : undefined),
  "getMonthTeacherVerifiedSet_": (typeof getMonthTeacherVerifiedSet_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("getMonthTeacherVerifiedSet_", getMonthTeacherVerifiedSet_) : getMonthTeacherVerifiedSet_) : undefined),
  "getMovePageData": (typeof getMovePageData === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("getMovePageData", getMovePageData) : getMovePageData) : undefined),
  "getNoticePageData": (typeof getNoticePageData === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("getNoticePageData", getNoticePageData) : getNoticePageData) : undefined),
  "getOrCreateConfirmForm_": (typeof getOrCreateConfirmForm_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("getOrCreateConfirmForm_", getOrCreateConfirmForm_) : getOrCreateConfirmForm_) : undefined),
  "getOrCreateSysConfigSheet_": (typeof getOrCreateSysConfigSheet_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("getOrCreateSysConfigSheet_", getOrCreateSysConfigSheet_) : getOrCreateSysConfigSheet_) : undefined),
  "getOtherMonthSectionRows": (typeof getOtherMonthSectionRows === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("getOtherMonthSectionRows", getOtherMonthSectionRows) : getOtherMonthSectionRows) : undefined),
  "getSafeSheetLabel_": (typeof getSafeSheetLabel_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("getSafeSheetLabel_", getSafeSheetLabel_) : getSafeSheetLabel_) : undefined),
  "getShellHandlerNamesForEmailReminder_": (typeof getShellHandlerNamesForEmailReminder_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("getShellHandlerNamesForEmailReminder_", getShellHandlerNamesForEmailReminder_) : getShellHandlerNamesForEmailReminder_) : undefined),
  "getSidebarHeartbeat": (typeof getSidebarHeartbeat === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("getSidebarHeartbeat", getSidebarHeartbeat) : getSidebarHeartbeat) : undefined),
  "getStatsPageData": (typeof getStatsPageData === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("getStatsPageData", getStatsPageData) : getStatsPageData) : undefined),
  "getStatsPrintModalData": (typeof getStatsPrintModalData === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("getStatsPrintModalData", getStatsPrintModalData) : getStatsPrintModalData) : undefined),
  "getStudentNameDirectory": (typeof getStudentNameDirectory === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("getStudentNameDirectory", getStudentNameDirectory) : getStudentNameDirectory) : undefined),
  "getSystemInfo": (typeof getSystemInfo === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("getSystemInfo", getSystemInfo) : getSystemInfo) : undefined),
  "getTypeFromVersion_AM": (typeof getTypeFromVersion_AM === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("getTypeFromVersion_AM", getTypeFromVersion_AM) : getTypeFromVersion_AM) : undefined),
  "getTypeFromVersion_DataName_AM": (typeof getTypeFromVersion_DataName_AM === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("getTypeFromVersion_DataName_AM", getTypeFromVersion_DataName_AM) : getTypeFromVersion_DataName_AM) : undefined),
  "getTypeFromVersion_TimeTable_AM": (typeof getTypeFromVersion_TimeTable_AM === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("getTypeFromVersion_TimeTable_AM", getTypeFromVersion_TimeTable_AM) : getTypeFromVersion_TimeTable_AM) : undefined),
  "getVisibleMonthReportSheets_": (typeof getVisibleMonthReportSheets_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("getVisibleMonthReportSheets_", getVisibleMonthReportSheets_) : getVisibleMonthReportSheets_) : undefined),
  "getWelcomeCalendarOptions": (typeof getWelcomeCalendarOptions === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("getWelcomeCalendarOptions", getWelcomeCalendarOptions) : getWelcomeCalendarOptions) : undefined),
  "hideMoveSheetForFirstTime": (typeof hideMoveSheetForFirstTime === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("hideMoveSheetForFirstTime", hideMoveSheetForFirstTime) : hideMoveSheetForFirstTime) : undefined),
  "importListCalendarEvents": (typeof importListCalendarEvents === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("importListCalendarEvents", importListCalendarEvents) : importListCalendarEvents) : undefined),
  "include": (typeof include === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("include", include) : include) : undefined),
  "indexToCol_AM": (typeof indexToCol_AM === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("indexToCol_AM", indexToCol_AM) : indexToCol_AM) : undefined),
  "inspectOldSpreadsheetForMove": (typeof inspectOldSpreadsheetForMove === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("inspectOldSpreadsheetForMove", inspectOldSpreadsheetForMove) : inspectOldSpreadsheetForMove) : undefined),
  "inspectPartnerSpreadsheet": (typeof inspectPartnerSpreadsheet === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("inspectPartnerSpreadsheet", inspectPartnerSpreadsheet) : inspectPartnerSpreadsheet) : undefined),
  "isClockTimerEvent_": (typeof isClockTimerEvent_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("isClockTimerEvent_", isClockTimerEvent_) : isClockTimerEvent_) : undefined),
  "isCorruptedNoticeMeta_": (typeof isCorruptedNoticeMeta_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("isCorruptedNoticeMeta_", isCorruptedNoticeMeta_) : isCorruptedNoticeMeta_) : undefined),
  "isDiagModeActive_": (typeof isDiagModeActive_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("isDiagModeActive_", isDiagModeActive_) : isDiagModeActive_) : undefined),
  "isFirstTimeNewVersionUser_": (typeof isFirstTimeNewVersionUser_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("isFirstTimeNewVersionUser_", isFirstTimeNewVersionUser_) : isFirstTimeNewVersionUser_) : undefined),
  "isKnownStudentDisplayName_": (typeof isKnownStudentDisplayName_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("isKnownStudentDisplayName_", isKnownStudentDisplayName_) : isKnownStudentDisplayName_) : undefined),
  "isMaskedEquivalent_": (typeof isMaskedEquivalent_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("isMaskedEquivalent_", isMaskedEquivalent_) : isMaskedEquivalent_) : undefined),
  "isMonthReportSheet_": (typeof isMonthReportSheet_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("isMonthReportSheet_", isMonthReportSheet_) : isMonthReportSheet_) : undefined),
  "isMoveSheetVisible_": (typeof isMoveSheetVisible_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("isMoveSheetVisible_", isMoveSheetVisible_) : isMoveSheetVisible_) : undefined),
  "isSmartVersion_": (typeof isSmartVersion_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("isSmartVersion_", isSmartVersion_) : isSmartVersion_) : undefined),
  "launchNewMonthReportFromSidebar": (typeof launchNewMonthReportFromSidebar === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("launchNewMonthReportFromSidebar", launchNewMonthReportFromSidebar) : launchNewMonthReportFromSidebar) : undefined),
  "listCalendarPickerOptions": (typeof listCalendarPickerOptions === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("listCalendarPickerOptions", listCalendarPickerOptions) : listCalendarPickerOptions) : undefined),
  "listUserCalendarsForPicker_": (typeof listUserCalendarsForPicker_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("listUserCalendarsForPicker_", listUserCalendarsForPicker_) : listUserCalendarsForPicker_) : undefined),
  "loadCalendarNameMappings_": (typeof loadCalendarNameMappings_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("loadCalendarNameMappings_", loadCalendarNameMappings_) : loadCalendarNameMappings_) : undefined),
  "loadEmailReminderConfig_": (typeof loadEmailReminderConfig_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("loadEmailReminderConfig_", loadEmailReminderConfig_) : loadEmailReminderConfig_) : undefined),
  "loadKeywordRules": (typeof loadKeywordRules === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("loadKeywordRules", loadKeywordRules) : loadKeywordRules) : undefined),
  "loadListCalendarSyncConfig_": (typeof loadListCalendarSyncConfig_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("loadListCalendarSyncConfig_", loadListCalendarSyncConfig_) : loadListCalendarSyncConfig_) : undefined),
  "loadMonthHelperLookups_": (typeof loadMonthHelperLookups_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("loadMonthHelperLookups_", loadMonthHelperLookups_) : loadMonthHelperLookups_) : undefined),
  "loadMonthListRecordsForRange_": (typeof loadMonthListRecordsForRange_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("loadMonthListRecordsForRange_", loadMonthListRecordsForRange_) : loadMonthListRecordsForRange_) : undefined),
  "loadMoveSynonyms_": (typeof loadMoveSynonyms_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("loadMoveSynonyms_", loadMoveSynonyms_) : loadMoveSynonyms_) : undefined),
  "loadNoticeStoredState_": (typeof loadNoticeStoredState_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("loadNoticeStoredState_", loadNoticeStoredState_) : loadNoticeStoredState_) : undefined),
  "loadRefMaps_": (typeof loadRefMaps_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("loadRefMaps_", loadRefMaps_) : loadRefMaps_) : undefined),
  "loadStudentDataMaps_": (typeof loadStudentDataMaps_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("loadStudentDataMaps_", loadStudentDataMaps_) : loadStudentDataMaps_) : undefined),
  "lookupCode_": (typeof lookupCode_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("lookupCode_", lookupCode_) : lookupCode_) : undefined),
  "markBobianTourCompleted": (typeof markBobianTourCompleted === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("markBobianTourCompleted", markBobianTourCompleted) : markBobianTourCompleted) : undefined),
  "markDiagMoment": (typeof markDiagMoment === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("markDiagMoment", markDiagMoment) : markDiagMoment) : undefined),
  "markOldToolsAsDeprecated_": (typeof markOldToolsAsDeprecated_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("markOldToolsAsDeprecated_", markOldToolsAsDeprecated_) : markOldToolsAsDeprecated_) : undefined),
  "maskChineseNameMiddle_": (typeof maskChineseNameMiddle_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("maskChineseNameMiddle_", maskChineseNameMiddle_) : maskChineseNameMiddle_) : undefined),
  "maskDiagEmails_": (typeof maskDiagEmails_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("maskDiagEmails_", maskDiagEmails_) : maskDiagEmails_) : undefined),
  "matchListRecordForCard_": (typeof matchListRecordForCard_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("matchListRecordForCard_", matchListRecordForCard_) : matchListRecordForCard_) : undefined),
  "matchStudentInDataListDetailed_": (typeof matchStudentInDataListDetailed_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("matchStudentInDataListDetailed_", matchStudentInDataListDetailed_) : matchStudentInDataListDetailed_) : undefined),
  "matchStudentInDataList_": (typeof matchStudentInDataList_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("matchStudentInDataList_", matchStudentInDataList_) : matchStudentInDataList_) : undefined),
  "mergeNoticeCategories_": (typeof mergeNoticeCategories_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("mergeNoticeCategories_", mergeNoticeCategories_) : mergeNoticeCategories_) : undefined),
  "newLOCK": (typeof newLOCK === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("newLOCK", newLOCK) : newLOCK) : undefined),
  "newmonth": (typeof newmonth === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("newmonth", newmonth) : newmonth) : undefined),
  "newver": (typeof newver === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("newver", newver) : newver) : undefined),
  "normMonthDateKey_": (typeof normMonthDateKey_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("normMonthDateKey_", normMonthDateKey_) : normMonthDateKey_) : undefined),
  "normalizeKeywordsArray_": (typeof normalizeKeywordsArray_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("normalizeKeywordsArray_", normalizeKeywordsArray_) : normalizeKeywordsArray_) : undefined),
  "normalizeMatchKey_": (typeof normalizeMatchKey_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("normalizeMatchKey_", normalizeMatchKey_) : normalizeMatchKey_) : undefined),
  "normalizeNoticeLocation_": (typeof normalizeNoticeLocation_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("normalizeNoticeLocation_", normalizeNoticeLocation_) : normalizeNoticeLocation_) : undefined),
  "normalizeNoticePeriodToken_": (typeof normalizeNoticePeriodToken_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("normalizeNoticePeriodToken_", normalizeNoticePeriodToken_) : normalizeNoticePeriodToken_) : undefined),
  "onConfirmFormSubmitTrigger_": (typeof onConfirmFormSubmitTrigger_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("onConfirmFormSubmitTrigger_", onConfirmFormSubmitTrigger_) : onConfirmFormSubmitTrigger_) : undefined),
  "onEdit": (typeof onEdit === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("onEdit", onEdit) : onEdit) : undefined),
  "onEmailReminderTimerTrigger_": (typeof onEmailReminderTimerTrigger_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("onEmailReminderTimerTrigger_", onEmailReminderTimerTrigger_) : onEmailReminderTimerTrigger_) : undefined),
  "onFormSubmit": (typeof onFormSubmit === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("onFormSubmit", onFormSubmit) : onFormSubmit) : undefined),
  "onFormSubmitTrigger_": (typeof onFormSubmitTrigger_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("onFormSubmitTrigger_", onFormSubmitTrigger_) : onFormSubmitTrigger_) : undefined),
  "onOpen": (typeof onOpen === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("onOpen", onOpen) : onOpen) : undefined),
  "onSpreadsheetOpenTrigger_": (typeof onSpreadsheetOpenTrigger_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("onSpreadsheetOpenTrigger_", onSpreadsheetOpenTrigger_) : onSpreadsheetOpenTrigger_) : undefined),
  "openEmailReminderModal": (typeof openEmailReminderModal === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("openEmailReminderModal", openEmailReminderModal) : openEmailReminderModal) : undefined),
  "openFillFixModal": (typeof openFillFixModal === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("openFillFixModal", openFillFixModal) : openFillFixModal) : undefined),
  "openIndivPrintDialog": (typeof openIndivPrintDialog === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("openIndivPrintDialog", openIndivPrintDialog) : openIndivPrintDialog) : undefined),
  "openListCalendarSyncModal": (typeof openListCalendarSyncModal === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("openListCalendarSyncModal", openListCalendarSyncModal) : openListCalendarSyncModal) : undefined),
  "openMonthPrintDialog": (typeof openMonthPrintDialog === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("openMonthPrintDialog", openMonthPrintDialog) : openMonthPrintDialog) : undefined),
  "openMonthStudioModal": (typeof openMonthStudioModal === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("openMonthStudioModal", openMonthStudioModal) : openMonthStudioModal) : undefined),
  "openNoticeBoardModal": (typeof openNoticeBoardModal === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("openNoticeBoardModal", openNoticeBoardModal) : openNoticeBoardModal) : undefined),
  "openSidebar": (typeof openSidebar === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("openSidebar", openSidebar) : openSidebar) : undefined),
  "openStatsPrintDialog": (typeof openStatsPrintDialog === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("openStatsPrintDialog", openStatsPrintDialog) : openStatsPrintDialog) : undefined),
  "openStudentDataModal": (typeof openStudentDataModal === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("openStudentDataModal", openStudentDataModal) : openStudentDataModal) : undefined),
  "openWelcomeSetupModal_": (typeof openWelcomeSetupModal_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("openWelcomeSetupModal_", openWelcomeSetupModal_) : openWelcomeSetupModal_) : undefined),
  "parseAdHocQuickLines_": (typeof parseAdHocQuickLines_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("parseAdHocQuickLines_", parseAdHocQuickLines_) : parseAdHocQuickLines_) : undefined),
  "parseCalYmd_": (typeof parseCalYmd_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("parseCalYmd_", parseCalYmd_) : parseCalYmd_) : undefined),
  "parseCalendarCountsFromText_": (typeof parseCalendarCountsFromText_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("parseCalendarCountsFromText_", parseCalendarCountsFromText_) : parseCalendarCountsFromText_) : undefined),
  "parseClassSeatQuery_": (typeof parseClassSeatQuery_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("parseClassSeatQuery_", parseClassSeatQuery_) : parseClassSeatQuery_) : undefined),
  "parseClassSurnameQuery_": (typeof parseClassSurnameQuery_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("parseClassSurnameQuery_", parseClassSurnameQuery_) : parseClassSurnameQuery_) : undefined),
  "parseHmToTimeSerial_": (typeof parseHmToTimeSerial_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("parseHmToTimeSerial_", parseHmToTimeSerial_) : parseHmToTimeSerial_) : undefined),
  "parseNoticeStudentMeta_": (typeof parseNoticeStudentMeta_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("parseNoticeStudentMeta_", parseNoticeStudentMeta_) : parseNoticeStudentMeta_) : undefined),
  "parseNoticeYmdToDate_": (typeof parseNoticeYmdToDate_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("parseNoticeYmdToDate_", parseNoticeYmdToDate_) : parseNoticeYmdToDate_) : undefined),
  "parsePastedSheetError_": (typeof parsePastedSheetError_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("parsePastedSheetError_", parsePastedSheetError_) : parsePastedSheetError_) : undefined),
  "parseQuickLogTitleMeta_": (typeof parseQuickLogTitleMeta_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("parseQuickLogTitleMeta_", parseQuickLogTitleMeta_) : parseQuickLogTitleMeta_) : undefined),
  "parseRenameOverrideLines_": (typeof parseRenameOverrideLines_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("parseRenameOverrideLines_", parseRenameOverrideLines_) : parseRenameOverrideLines_) : undefined),
  "parseRules_DataName_V2_AM": (typeof parseRules_DataName_V2_AM === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("parseRules_DataName_V2_AM", parseRules_DataName_V2_AM) : parseRules_DataName_V2_AM) : undefined),
  "parseRules_List_AM": (typeof parseRules_List_AM === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("parseRules_List_AM", parseRules_List_AM) : parseRules_List_AM) : undefined),
  "parseRules_TimeTable_AM": (typeof parseRules_TimeTable_AM === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("parseRules_TimeTable_AM", parseRules_TimeTable_AM) : parseRules_TimeTable_AM) : undefined),
  "parseSheetDate_": (typeof parseSheetDate_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("parseSheetDate_", parseSheetDate_) : parseSheetDate_) : undefined),
  "parseStructuredCounselingEvent_": (typeof parseStructuredCounselingEvent_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("parseStructuredCounselingEvent_", parseStructuredCounselingEvent_) : parseStructuredCounselingEvent_) : undefined),
  "parseYmdToDate_": (typeof parseYmdToDate_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("parseYmdToDate_", parseYmdToDate_) : parseYmdToDate_) : undefined),
  "persistEmailReminderConfig_": (typeof persistEmailReminderConfig_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("persistEmailReminderConfig_", persistEmailReminderConfig_) : persistEmailReminderConfig_) : undefined),
  "populateConfirmFormForBatch_": (typeof populateConfirmFormForBatch_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("populateConfirmFormForBatch_", populateConfirmFormForBatch_) : populateConfirmFormForBatch_) : undefined),
  "previewFillReport": (typeof previewFillReport === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("previewFillReport", previewFillReport) : previewFillReport) : undefined),
  "previewListCalendarEvents": (typeof previewListCalendarEvents === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("previewListCalendarEvents", previewListCalendarEvents) : previewListCalendarEvents) : undefined),
  "printmonth": (typeof printmonth === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("printmonth", printmonth) : printmonth) : undefined),
  "processData_AM": (typeof processData_AM === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("processData_AM", processData_AM) : processData_AM) : undefined),
  "readAllDataStudentsForNotice_": (typeof readAllDataStudentsForNotice_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("readAllDataStudentsForNotice_", readAllDataStudentsForNotice_) : readAllDataStudentsForNotice_) : undefined),
  "readDiagEvents_": (typeof readDiagEvents_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("readDiagEvents_", readDiagEvents_) : readDiagEvents_) : undefined),
  "readFillConfigFromSheet_": (typeof readFillConfigFromSheet_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("readFillConfigFromSheet_", readFillConfigFromSheet_) : readFillConfigFromSheet_) : undefined),
  "readNoticePeriodTimesMap_": (typeof readNoticePeriodTimesMap_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("readNoticePeriodTimesMap_", readNoticePeriodTimesMap_) : readNoticePeriodTimesMap_) : undefined),
  "readNoticeSeatMap_": (typeof readNoticeSeatMap_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("readNoticeSeatMap_", readNoticeSeatMap_) : readNoticeSeatMap_) : undefined),
  "readPassiveErrors_": (typeof readPassiveErrors_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("readPassiveErrors_", readPassiveErrors_) : readPassiveErrors_) : undefined),
  "readSourceData_AM": (typeof readSourceData_AM === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("readSourceData_AM", readSourceData_AM) : readSourceData_AM) : undefined),
  "readStatsConfig_": (typeof readStatsConfig_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("readStatsConfig_", readStatsConfig_) : readStatsConfig_) : undefined),
  "readStatsSummary_": (typeof readStatsSummary_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("readStatsSummary_", readStatsSummary_) : readStatsSummary_) : undefined),
  "readSupportedMoveVersions_": (typeof readSupportedMoveVersions_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("readSupportedMoveVersions_", readSupportedMoveVersions_) : readSupportedMoveVersions_) : undefined),
  "readSysConfigJson_": (typeof readSysConfigJson_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("readSysConfigJson_", readSysConfigJson_) : readSysConfigJson_) : undefined),
  "renameMonthReportSheet": (typeof renameMonthReportSheet === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("renameMonthReportSheet", renameMonthReportSheet) : renameMonthReportSheet) : undefined),
  "resetBobianTourStatus": (typeof resetBobianTourStatus === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("resetBobianTourStatus", resetBobianTourStatus) : resetBobianTourStatus) : undefined),
  "resetConfirmFormAndPendingBatch": (typeof resetConfirmFormAndPendingBatch === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("resetConfirmFormAndPendingBatch", resetConfirmFormAndPendingBatch) : resetConfirmFormAndPendingBatch) : undefined),
  "resetConfirmFormToIdle_": (typeof resetConfirmFormToIdle_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("resetConfirmFormToIdle_", resetConfirmFormToIdle_) : resetConfirmFormToIdle_) : undefined),
  "resolveBackendStack_": (typeof resolveBackendStack_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("resolveBackendStack_", resolveBackendStack_) : resolveBackendStack_) : undefined),
  "resolveCalOptionFromRef_": (typeof resolveCalOptionFromRef_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("resolveCalOptionFromRef_", resolveCalOptionFromRef_) : resolveCalOptionFromRef_) : undefined),
  "resolveCanonicalKey_": (typeof resolveCanonicalKey_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("resolveCanonicalKey_", resolveCanonicalKey_) : resolveCanonicalKey_) : undefined),
  "resolveDisplayName_": (typeof resolveDisplayName_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("resolveDisplayName_", resolveDisplayName_) : resolveDisplayName_) : undefined),
  "resolveEmailStudentLabel_": (typeof resolveEmailStudentLabel_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("resolveEmailStudentLabel_", resolveEmailStudentLabel_) : resolveEmailStudentLabel_) : undefined),
  "resolveNoticeNameByDisplayMode_": (typeof resolveNoticeNameByDisplayMode_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("resolveNoticeNameByDisplayMode_", resolveNoticeNameByDisplayMode_) : resolveNoticeNameByDisplayMode_) : undefined),
  "resolveNoticePeriods_": (typeof resolveNoticePeriods_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("resolveNoticePeriods_", resolveNoticePeriods_) : resolveNoticePeriods_) : undefined),
  "restoreDeletedRecord": (typeof restoreDeletedRecord === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("restoreDeletedRecord", restoreDeletedRecord) : restoreDeletedRecord) : undefined),
  "revealCoreSheetsFromWelcome_": (typeof revealCoreSheetsFromWelcome_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("revealCoreSheetsFromWelcome_", revealCoreSheetsFromWelcome_) : revealCoreSheetsFromWelcome_) : undefined),
  "runCalendarReport": (typeof runCalendarReport === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("runCalendarReport", runCalendarReport) : runCalendarReport) : undefined),
  "runEmailReminderDispatch_": (typeof runEmailReminderDispatch_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("runEmailReminderDispatch_", runEmailReminderDispatch_) : runEmailReminderDispatch_) : undefined),
  "runMonthMacroAction": (typeof runMonthMacroAction === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("runMonthMacroAction", runMonthMacroAction) : runMonthMacroAction) : undefined),
  "runMoveDataFromSidebar": (typeof runMoveDataFromSidebar === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("runMoveDataFromSidebar", runMoveDataFromSidebar) : runMoveDataFromSidebar) : undefined),
  "sanitizeClientDiagEvent_": (typeof sanitizeClientDiagEvent_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("sanitizeClientDiagEvent_", sanitizeClientDiagEvent_) : sanitizeClientDiagEvent_) : undefined),
  "sanitizeDefaultTemplates_": (typeof sanitizeDefaultTemplates_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("sanitizeDefaultTemplates_", sanitizeDefaultTemplates_) : sanitizeDefaultTemplates_) : undefined),
  "sanitizeDiagArgs_": (typeof sanitizeDiagArgs_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("sanitizeDiagArgs_", sanitizeDiagArgs_) : sanitizeDiagArgs_) : undefined),
  "sanitizeDiagError_": (typeof sanitizeDiagError_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("sanitizeDiagError_", sanitizeDiagError_) : sanitizeDiagError_) : undefined),
  "sanitizeDiagLabel_": (typeof sanitizeDiagLabel_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("sanitizeDiagLabel_", sanitizeDiagLabel_) : sanitizeDiagLabel_) : undefined),
  "sanitizeDiagValue_": (typeof sanitizeDiagValue_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("sanitizeDiagValue_", sanitizeDiagValue_) : sanitizeDiagValue_) : undefined),
  "sanitizeEmailReminderConfig_": (typeof sanitizeEmailReminderConfig_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("sanitizeEmailReminderConfig_", sanitizeEmailReminderConfig_) : sanitizeEmailReminderConfig_) : undefined),
  "sanitizeNoticeLayout_": (typeof sanitizeNoticeLayout_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("sanitizeNoticeLayout_", sanitizeNoticeLayout_) : sanitizeNoticeLayout_) : undefined),
  "sanitizeStubList_": (typeof sanitizeStubList_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("sanitizeStubList_", sanitizeStubList_) : sanitizeStubList_) : undefined),
  "saveEmailReminderConfig": (typeof saveEmailReminderConfig === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("saveEmailReminderConfig", saveEmailReminderConfig) : saveEmailReminderConfig) : undefined),
  "saveEmailReminderSelectedCalendars_": (typeof saveEmailReminderSelectedCalendars_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("saveEmailReminderSelectedCalendars_", saveEmailReminderSelectedCalendars_) : saveEmailReminderSelectedCalendars_) : undefined),
  "saveFillConfig": (typeof saveFillConfig === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("saveFillConfig", saveFillConfig) : saveFillConfig) : undefined),
  "saveFillConfigAndPreview": (typeof saveFillConfigAndPreview === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("saveFillConfigAndPreview", saveFillConfigAndPreview) : saveFillConfigAndPreview) : undefined),
  "saveIndivConfigAndRead": (typeof saveIndivConfigAndRead === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("saveIndivConfigAndRead", saveIndivConfigAndRead) : saveIndivConfigAndRead) : undefined),
  "saveListCalendarSyncConfig": (typeof saveListCalendarSyncConfig === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("saveListCalendarSyncConfig", saveListCalendarSyncConfig) : saveListCalendarSyncConfig) : undefined),
  "saveMonthConfigAndScan": (typeof saveMonthConfigAndScan === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("saveMonthConfigAndScan", saveMonthConfigAndScan) : saveMonthConfigAndScan) : undefined),
  "saveMoveConfig": (typeof saveMoveConfig === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("saveMoveConfig", saveMoveConfig) : saveMoveConfig) : undefined),
  "saveNoticeSchedule": (typeof saveNoticeSchedule === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("saveNoticeSchedule", saveNoticeSchedule) : saveNoticeSchedule) : undefined),
  "saveNoticeSettings": (typeof saveNoticeSettings === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("saveNoticeSettings", saveNoticeSettings) : saveNoticeSettings) : undefined),
  "saveNoticeStoredState_": (typeof saveNoticeStoredState_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("saveNoticeStoredState_", saveNoticeStoredState_) : saveNoticeStoredState_) : undefined),
  "saveStatsConfigAndRead": (typeof saveStatsConfigAndRead === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("saveStatsConfigAndRead", saveStatsConfigAndRead) : saveStatsConfigAndRead) : undefined),
  "scanSheetFormulaErrors_": (typeof scanSheetFormulaErrors_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("scanSheetFormulaErrors_", scanSheetFormulaErrors_) : scanSheetFormulaErrors_) : undefined),
  "sendTestEmailReminderNow": (typeof sendTestEmailReminderNow === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("sendTestEmailReminderNow", sendTestEmailReminderNow) : sendTestEmailReminderNow) : undefined),
  "setDiagRecorderEnabled": (typeof setDiagRecorderEnabled === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("setDiagRecorderEnabled", setDiagRecorderEnabled) : setDiagRecorderEnabled) : undefined),
  "setMonthTeacherVerified": (typeof setMonthTeacherVerified === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("setMonthTeacherVerified", setMonthTeacherVerified) : setMonthTeacherVerified) : undefined),
  "shouldTriggerReminderNow_": (typeof shouldTriggerReminderNow_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("shouldTriggerReminderNow_", shouldTriggerReminderNow_) : shouldTriggerReminderNow_) : undefined),
  "showFillResultModal_": (typeof showFillResultModal_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("showFillResultModal_", showFillResultModal_) : showFillResultModal_) : undefined),
  "showFinalDialog_AU": (typeof showFinalDialog_AU === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("showFinalDialog_AU", showFinalDialog_AU) : showFinalDialog_AU) : undefined),
  "showImportSuccessDialog_AM": (typeof showImportSuccessDialog_AM === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("showImportSuccessDialog_AM", showImportSuccessDialog_AM) : showImportSuccessDialog_AM) : undefined),
  "showM3Modal_": (typeof showM3Modal_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("showM3Modal_", showM3Modal_) : showM3Modal_) : undefined),
  "showMoveResultModal_": (typeof showMoveResultModal_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("showMoveResultModal_", showMoveResultModal_) : showMoveResultModal_) : undefined),
  "showMultiplePermissionErrorsDialog_AU": (typeof showMultiplePermissionErrorsDialog_AU === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("showMultiplePermissionErrorsDialog_AU", showMultiplePermissionErrorsDialog_AU) : showMultiplePermissionErrorsDialog_AU) : undefined),
  "smartMoveDataNameByAnchor_": (typeof smartMoveDataNameByAnchor_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("smartMoveDataNameByAnchor_", smartMoveDataNameByAnchor_) : smartMoveDataNameByAnchor_) : undefined),
  "smartMoveListByHeader_": (typeof smartMoveListByHeader_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("smartMoveListByHeader_", smartMoveListByHeader_) : smartMoveListByHeader_) : undefined),
  "smartMoveSysConfig_": (typeof smartMoveSysConfig_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("smartMoveSysConfig_", smartMoveSysConfig_) : smartMoveSysConfig_) : undefined),
  "smartMoveTimeTableByAnchor_": (typeof smartMoveTimeTableByAnchor_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("smartMoveTimeTableByAnchor_", smartMoveTimeTableByAnchor_) : smartMoveTimeTableByAnchor_) : undefined),
  "sortListSheetByDate_": (typeof sortListSheetByDate_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("sortListSheetByDate_", sortListSheetByDate_) : sortListSheetByDate_) : undefined),
  "sort_list": (typeof sort_list === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("sort_list", sort_list) : sort_list) : undefined),
  "startAndAuthorizeSystem": (typeof startAndAuthorizeSystem === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("startAndAuthorizeSystem", startAndAuthorizeSystem) : startAndAuthorizeSystem) : undefined),
  "switchCoreChannelFromSidebar": (typeof switchCoreChannelFromSidebar === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("switchCoreChannelFromSidebar", switchCoreChannelFromSidebar) : switchCoreChannelFromSidebar) : undefined),
  "syncEmailReminderTimerTrigger_": (typeof syncEmailReminderTimerTrigger_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("syncEmailReminderTimerTrigger_", syncEmailReminderTimerTrigger_) : syncEmailReminderTimerTrigger_) : undefined),
  "syncNoticeFromCalendar": (typeof syncNoticeFromCalendar === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("syncNoticeFromCalendar", syncNoticeFromCalendar) : syncNoticeFromCalendar) : undefined),
  "thissemester": (typeof thissemester === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("thissemester", thissemester) : thissemester) : undefined),
  "toInputDateVal_": (typeof toInputDateVal_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("toInputDateVal_", toInputDateVal_) : toInputDateVal_) : undefined),
  "toLocalDateOnly_": (typeof toLocalDateOnly_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("toLocalDateOnly_", toLocalDateOnly_) : toLocalDateOnly_) : undefined),
  "toNum_": (typeof toNum_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("toNum_", toNum_) : toNum_) : undefined),
  "toSheetNumberIfInt_": (typeof toSheetNumberIfInt_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("toSheetNumberIfInt_", toSheetNumberIfInt_) : toSheetNumberIfInt_) : undefined),
  "toTimestampMs_": (typeof toTimestampMs_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("toTimestampMs_", toTimestampMs_) : toTimestampMs_) : undefined),
  "triggerAuthorizationFlow": (typeof triggerAuthorizationFlow === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("triggerAuthorizationFlow", triggerAuthorizationFlow) : triggerAuthorizationFlow) : undefined),
  "updateDataPeriods": (typeof updateDataPeriods === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("updateDataPeriods", updateDataPeriods) : updateDataPeriods) : undefined),
  "updateDataStudentRow": (typeof updateDataStudentRow === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("updateDataStudentRow", updateDataStudentRow) : updateDataStudentRow) : undefined),
  "updateListRecordFromMonthStudio": (typeof updateListRecordFromMonthStudio === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("updateListRecordFromMonthStudio", updateListRecordFromMonthStudio) : updateListRecordFromMonthStudio) : undefined),
  "updateMonthCellValues": (typeof updateMonthCellValues === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("updateMonthCellValues", updateMonthCellValues) : updateMonthCellValues) : undefined),
  "updateRecord": (typeof updateRecord === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("updateRecord", updateRecord) : updateRecord) : undefined),
  "updateSingleDataPeriod": (typeof updateSingleDataPeriod === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("updateSingleDataPeriod", updateSingleDataPeriod) : updateSingleDataPeriod) : undefined),
  "upsertStudentConvertedName": (typeof upsertStudentConvertedName === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("upsertStudentConvertedName", upsertStudentConvertedName) : upsertStudentConvertedName) : undefined),
  "upsertStudentConvertedNameFromMonth": (typeof upsertStudentConvertedNameFromMonth === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("upsertStudentConvertedNameFromMonth", upsertStudentConvertedNameFromMonth) : upsertStudentConvertedNameFromMonth) : undefined),
  "verifyFillParityWithSheet_": (typeof verifyFillParityWithSheet_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("verifyFillParityWithSheet_", verifyFillParityWithSheet_) : verifyFillParityWithSheet_) : undefined),
  "welcomeStartAndUnlock": (typeof welcomeStartAndUnlock === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("welcomeStartAndUnlock", welcomeStartAndUnlock) : welcomeStartAndUnlock) : undefined),
  "writeDiagEventsRaw_": (typeof writeDiagEventsRaw_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("writeDiagEventsRaw_", writeDiagEventsRaw_) : writeDiagEventsRaw_) : undefined),
  "writeSysConfigJson_": (typeof writeSysConfigJson_ === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("writeSysConfigJson_", writeSysConfigJson_) : writeSysConfigJson_) : undefined),
  "writeTargetData_AM": (typeof writeTargetData_AM === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_("writeTargetData_AM", writeTargetData_AM) : writeTargetData_AM) : undefined)
};
