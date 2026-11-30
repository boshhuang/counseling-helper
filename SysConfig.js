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
