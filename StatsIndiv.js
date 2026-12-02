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
    const tpl = HtmlService.createTemplateFromFile('IndivPrintModal');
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

    const tpl = HtmlService.createTemplateFromFile('StatsPrintModal');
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
