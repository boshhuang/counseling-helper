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
  var tpl = HtmlService.createTemplateFromFile('M3Modal');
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
    SpreadsheetApp.getActiveSpreadsheet().toast('保護設定完成', '進度', 2);
  } catch(e) {
    Logger.log("在工作表 '" + actualNewSheetName + "' 上執行 newLOCK() 時發生錯誤: " + e.message);
    showM3Modal_({ tone: 'error', icon: 'warning', title: '保護設定錯誤', message: '在新工作表上設定保護時發生問題：' + e.message });
  }

  try {
    addInteractiveImages();
    Logger.log("已在工作表 '" + actualNewSheetName + "' 上嘗試新增互動圖片。");
  } catch(e) {
    Logger.log("執行 addInteractiveImages() 時發生錯誤: " + e.message);
    showM3Modal_({ tone: 'error', icon: 'warning', title: '圖片新增錯誤', message: '新增圖片按鈕時發生問題：' + e.message });
  }

  try {
    SpreadsheetApp.getActiveSpreadsheet().toast('正在設定條件格式...', '進度', 2);
    var rangesToFormatA1 = [
      'F8','L8','H46:H95','L46:L95','I99:K149','E153:F183',
      'H153:I183','K153:L183','F186:G216','J186:K216','G219:L248',
      'G251:L280','E283:L312','J315:L346','E349:L368','E371:L390',
      'E393:L412'
    ];

    if (rangesToFormatA1.length > 0) {
      var rangeObjects = rangesToFormatA1.map(function(a1) {
        try { return newSheet.getRange(a1); }
        catch (err) { Logger.log("無法取得條件格式範圍 '" + a1 + "': " + err.message); return null; }
      }).filter(function(r) { return r !== null; });

      if (rangeObjects.length > 0) {
        var rule = SpreadsheetApp.newConditionalFormatRule().whenCellEmpty().setBackground("#f4cccc").setRanges(rangeObjects).build();
        var rules = newSheet.getConditionalFormatRules();
        rules.push(rule);
        newSheet.setConditionalFormatRules(rules);
      }
    }
    SpreadsheetApp.flush();
    SpreadsheetApp.getActiveSpreadsheet().toast('條件格式設定完成', '進度', 2);
  } catch(e) {
    Logger.log("設定條件格式時發生錯誤: " + e.message + "\n" + e.stack);
    showM3Modal_({ tone: 'error', icon: 'warning', title: '條件格式錯誤', message: '設定條件格式時發生問題：' + e.message });
  }

  var tpl = HtmlService.createTemplateFromFile('MonthStartModal');
  tpl.sheetName = actualNewSheetName;
  var htmlOutput = tpl.evaluate().setWidth(440).setHeight(425);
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
      var currentChoicesInTargetArray = specificTargetItem.getChoices(); 
      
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