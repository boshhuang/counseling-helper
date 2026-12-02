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
    const tpl = HtmlService.createTemplateFromFile('StudentDataModal');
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

    const tpl = HtmlService.createTemplateFromFile('MonthStudioModal');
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
    const tpl = HtmlService.createTemplateFromFile('MonthPrintModal');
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
