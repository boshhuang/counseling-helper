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
  const tpl = HtmlService.createTemplateFromFile('MoveResultModal');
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
