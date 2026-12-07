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
