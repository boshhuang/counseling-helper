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
