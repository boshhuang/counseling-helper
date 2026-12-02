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
    const tpl = HtmlService.createTemplateFromFile('FillFixModal');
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
  const tpl = HtmlService.createTemplateFromFile('FillResultModal');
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
