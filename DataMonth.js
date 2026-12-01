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

// 🌟 開啟「名稱轉換與導師管理」寬敞中央視窗
function openStudentDataModal() {
  try {
    const info = getDataPageInfo();
    if (!info || info.error) {
      return { error: (info && info.error) || '讀取「✅資料」失敗' };
    }
    const tpl = HtmlService.createTemplateFromFile('StudentDataModal');
    tpl.initialStudentsJson = JSON.stringify(info.students || []);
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
    lock.waitLock(10000);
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
    lock.waitLock(10000);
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
    lock.waitLock(10000);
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
  const dataSheet = ss.getSheetByName(DATA_SHEET_NAME);
  if (!dataSheet) return { timeOptions, teacherOptions, studentTeacherMap };

  try {
    // 讀取 ='✅資料'!$B$10:$C$21 課堂時間下拉清單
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
      defgVals.forEach(r => {
        const autoId = String(r[0] || '').trim();
        const sid = String(r[1] || '').trim();
        const disp = String(r[2] || '').trim();
        const t = String(r[3] || '').trim();
        if (t) {
          if (teacherOptions.indexOf(t) === -1) teacherOptions.push(t);
          if (sid) studentTeacherMap[sid] = t;
          if (disp) studentTeacherMap[disp] = t;
          if (autoId) studentTeacherMap[autoId] = t;
        }
      });
    }
  } catch (_) {}

  return { timeOptions, teacherOptions, studentTeacherMap };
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

  const maxR = Math.min(sheet.getMaxRows(), 412);
  const rawGrid = sheet.getRange(1, 1, maxR, 13).getValues();
  const grid = sheet.getRange(1, 1, maxR, 13).getDisplayValues();

  const cellD = (r, cIdx) => String((grid[r - 1] && grid[r - 1][cIdx]) || '').trim();
  const cellR = (r, cIdx) => (rawGrid[r - 1] ? rawGrid[r - 1][cIdx] : '');
  const isActiveA = r => {
    const a = cellD(r, 0);
    return a === '有資料' || a === '待填';
  };
  const colIdx = ch => ch.charCodeAt(0) - 65; // 'A'->0 .. 'M'->12

  const sections = [];

  // 0. 基本資料（F8, L8）
  sections.push({
    id: 'basic',
    title: '基本資料',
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
      parentConsultCards.push({
        row: r,
        metaPrimary: pStudent || '未填個案',
        metaSub: pDate,
        metaCount: pCnt ? (pCnt + '人次') : '',
        context: [pStudent, pDate, pCnt ? pCnt + '人次' : ''].filter(Boolean).join(' · '),
        originNote: '',
        fields: [
          { a1: `H${r}`, label: '家長姓名或關係', placeholder: '請填入家長姓名或關係（例：案母）', type: 'text', value: cellD(r, colIdx('H')) }
        ]
      });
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
      teacherConsultCards.push({
        row: r,
        metaPrimary: tStudent || '未填個案',
        metaSub: tDate,
        metaCount: tCnt ? (tCnt + '人次') : '',
        context: [tStudent, tDate, tCnt ? tCnt + '人次' : ''].filter(Boolean).join(' · '),
        originNote: '',
        fields: [
          { a1: `L${r}`, label: '諮詢老師姓名', placeholder: '請填入諮詢老師姓名', type: 'teacher', value: cellD(r, colIdx('L')), defaultTeacher: defaultTeacher }
        ]
      });
    }
  }
  sections.push({
    id: 'consult_parent',
    title: '家長諮詢服務',
    manual: false,
    cards: parentConsultCards
  });
  sections.push({
    id: 'consult_teacher',
    title: '教師諮詢服務',
    manual: false,
    cards: teacherConsultCards
  });

  // 2. 外部資源連結（I99:K149，M99:M149 原表備註唯讀顯示）
  const resourceCards = [];
  for (let r = 99; r <= 149 && r <= maxR; r++) {
    if (!isActiveA(r)) continue;
    const ctx = [cellD(r, colIdx('E')), cellD(r, colIdx('F')), cellD(r, colIdx('G')), cellD(r, colIdx('H'))].filter(Boolean).join(' · ');
    if (!ctx && !cellD(r, colIdx('I'))) continue;
    resourceCards.push({
      row: r,
      context: ctx || `第 ${r} 列`,
      originNote: cellD(r, colIdx('M')),
      fields: [
        { a1: `I${r}`, label: '職稱與姓名', placeholder: '請填入職稱與姓名', type: 'text', value: cellD(r, colIdx('I')) }
      ]
    });
  }
  sections.push({ id: 'resource', title: '外部資源連結', manual: false, cards: resourceCards });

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
    groupCards.push({
      row: r,
      context: [gDate, gCnt ? gCnt + '人次' : ''].filter(Boolean).join(' · ') || `第 ${r} 列`,
      originNote: cellD(r, colIdx('M')),
      fields: [
        { a1: `E${r}`, label: '主題', placeholder: '請填入團體主題', type: 'text', value: eVal },
        { a1: `H${r}`, label: '團體時間', placeholder: '請選擇或輸入團體時間', type: 'time', value: hVal },
        { a1: `K${r}`, label: '參加對象', placeholder: '請填入參加對象', type: 'text', value: kVal }
      ]
    });
  }
  sections.push({ id: 'group', title: '團體輔導', manual: false, cards: groupCards });

  // 4. 班級輔導及輔導宣講（F186:G216 主題, J186:K216 時間）
  const classCards = [];
  for (let r = 186; r <= 216 && r <= maxR; r++) {
    if (!isActiveA(r)) continue;
    const ctx = [cellD(r, colIdx('E')), cellD(r, colIdx('H')), cellD(r, colIdx('L')) ? cellD(r, colIdx('L')) + '人次' : ''].filter(Boolean).join(' · ');
    if (!ctx && !cellD(r, colIdx('F'))) continue;
    classCards.push({
      row: r,
      context: ctx || `第 ${r} 列`,
      originNote: cellD(r, colIdx('M')),
      fields: [
        { a1: `F${r}`, label: '主題', placeholder: '請填入主題', type: 'text', value: cellD(r, colIdx('F')) },
        { a1: `J${r}`, label: '時間', placeholder: '請選擇或輸入時間', type: 'time', value: cellD(r, colIdx('J')) }
      ]
    });
  }
  sections.push({ id: 'class_talk', title: '班級輔導及輔導宣講', manual: false, cards: classCards });

  // 5. 個案研討會（G219:H248 時間, I219:J248 參與人員, K 辦理地點, L 備註, M 原表備註）
  const confCards = [];
  for (let r = 219; r <= 248 && r <= maxR; r++) {
    if (!isActiveA(r)) continue;
    const ctx = [cellD(r, colIdx('E')), cellD(r, colIdx('F'))].filter(Boolean).join(' · ');
    if (!ctx && !cellD(r, colIdx('G'))) continue;
    confCards.push({
      row: r,
      context: ctx || `第 ${r} 列`,
      originNote: cellD(r, colIdx('M')),
      fields: [
        { a1: `G${r}`, label: '時間', placeholder: '請選擇或輸入時間', type: 'time', value: cellD(r, colIdx('G')) },
        { a1: `I${r}`, label: '參與人員', placeholder: '請填入參與人員', type: 'text', value: cellD(r, colIdx('I')) },
        { a1: `K${r}`, label: '辦理地點', placeholder: '請填入辦理地點', type: 'text', value: cellD(r, colIdx('K')) },
        { a1: `L${r}`, label: '備註', placeholder: '請填入備註', type: 'text', value: cellD(r, colIdx('L')) }
      ]
    });
  }
  sections.push({ id: 'case_conf', title: '個案研討會', manual: false, cards: confCards });

  // 6. 安心服務.臨案協處與危機處理（G251:H280 時間, I251:J280 事件內容概述, K251:L280 處理過程記錄, M 原表備註）
  const crisisCards = [];
  for (let r = 251; r <= 280 && r <= maxR; r++) {
    if (!isActiveA(r)) continue;
    const ctx = [cellD(r, colIdx('E')), cellD(r, colIdx('F'))].filter(Boolean).join(' · ');
    if (!ctx && !cellD(r, colIdx('G'))) continue;
    crisisCards.push({
      row: r,
      context: ctx || `第 ${r} 列`,
      originNote: cellD(r, colIdx('M')),
      fields: [
        { a1: `G${r}`, label: '時間', placeholder: '請選擇或輸入時間', type: 'time', value: cellD(r, colIdx('G')) },
        { a1: `I${r}`, label: '事件內容概述', placeholder: '請填入事件內容概述', type: 'text', value: cellD(r, colIdx('I')) },
        { a1: `K${r}`, label: '處理過程記錄', placeholder: '請填入處理過程記錄', type: 'text', value: cellD(r, colIdx('K')) }
      ]
    });
  }
  sections.push({ id: 'crisis', title: '安心服務.臨案協處與危機處理', manual: false, cards: crisisCards });

  // 7. 個案轉介/追蹤輔導（手動區，283..312）
  sections.push(buildManualSectionObj_('referral', '個案轉介/追蹤輔導', grid, rawGrid, maxR, tz));

  // 8. 其他相關服務（J315:L346 備註, M 原表備註）
  const otherCards = [];
  for (let r = 315; r <= 346 && r <= maxR; r++) {
    if (!isActiveA(r)) continue;
    const ctx = [cellD(r, colIdx('E')), cellD(r, colIdx('F')), cellD(r, colIdx('G')), cellD(r, colIdx('I')) ? cellD(r, colIdx('I')) + '人次' : ''].filter(Boolean).join(' · ');
    if (!ctx && !cellD(r, colIdx('J'))) continue;
    otherCards.push({
      row: r,
      context: ctx || `第 ${r} 列`,
      originNote: cellD(r, colIdx('M')),
      fields: [
        { a1: `J${r}`, label: '備註', placeholder: '請填入備註', type: 'text', value: cellD(r, colIdx('J')) }
      ]
    });
  }
  sections.push({ id: 'other_svc', title: '其他相關服務', manual: false, cards: otherCards });

  // 9. 擔任學校輔導相關會議成員（手動區，349..368）
  sections.push(buildManualSectionObj_('meetings', '擔任學校輔導相關會議成員', grid, rawGrid, maxR, tz));

  // 10. 其他輔導室交辦事務（手動區，371..390）
  sections.push(buildManualSectionObj_('tasks', '其他輔導室交辦事務', grid, rawGrid, maxR, tz));

  // 11. 輔導專業知能進修研習時數（手動區，393..412）
  sections.push(buildManualSectionObj_('training', '輔導專業知能進修研習時數', grid, rawGrid, maxR, tz));

  // 計算待填統計（僅計算自動帶出與基本資料中的空白欄位）
  let emptyCount = 0;
  sections.forEach(sec => {
    let secEmpty = 0;
    sec.cards.forEach(card => {
      card.fields.forEach(f => {
        if (!String(f.value || '').trim()) {
          secEmpty++;
          if (!sec.manual) emptyCount++;
        }
      });
    });
    sec.emptyCount = secEmpty;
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
    emptyCount: emptyCount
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
    const data = getMonthPageData(sheetName);
    if (!data || data.error || data.noMonthSheet) {
      return { error: (data && data.error) || '找不到月報表工作表，請先從「✅資料」建立工作月報表。' };
    }
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(data.config.sheetName);
    const printData = sheet ? buildMonthPrintData_(sheet) : null;
    const allowed = ['fill', 'print'];
    const startTab = allowed.indexOf(initialTab) !== -1 ? initialTab : 'fill';

    const tpl = HtmlService.createTemplateFromFile('MonthStudioModal');
    tpl.initialDataJson = JSON.stringify(data);
    tpl.initialPrintJson = JSON.stringify(printData || {});
    tpl.initialTab = startTab;
    const html = tpl.evaluate()
      .setWidth(1140)
      .setHeight(720)
      .setTitle(`📄 月報表編輯與列印工作台 - ${data.config.sheetName}`);
    SpreadsheetApp.getUi().showModalDialog(html, `📄 月報表編輯與列印工作台 - ${data.config.sheetName}`);
    return { ok: true };
  } catch (e) {
    return { error: '開啟月報表工作台失敗：' + e.message };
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
 * 🌟 月報表工作台：讀取其他月份月報表中指定區段的已填資料，供使用者快速挑選帶入
 */
function getOtherMonthSectionRows(otherSheetName, secId) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(otherSheetName);
    if (!sheet || !isMonthReportSheet_(sheet)) {
      return { ok: false, error: '找不到指定的月報表「' + otherSheetName + '」' };
    }
    const monthSheets = getVisibleMonthReportSheets_(ss, false);
    const data = buildMonthPageResponse_(ss, sheet, monthSheets);
    const sec = (data.sections || []).find(s => s.id === secId);
    if (!sec) return { ok: true, rows: [], sectionTitle: '' };

    const rows = (sec.cards || [])
      .filter(c => (c.fields || []).some(f => String(f.value || '').trim() !== ''))
      .map(c => ({
        row: c.row,
        context: c.context || '',
        fields: (c.fields || []).map(f => ({
          label: f.label,
          value: f.value || '',
          type: f.type || 'text'
        }))
      }));

    return {
      ok: true,
      sheetName: otherSheetName,
      sectionTitle: sec.title,
      manual: !!sec.manual,
      rows: rows
    };
  } catch (e) {
    return { ok: false, error: '讀取其他月份資料失敗：' + e.message };
  }
}
