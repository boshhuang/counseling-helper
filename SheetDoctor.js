/**
 * =========================================================================
 * 🐵 波編試算表檢修師（SheetDoctor.js）
 * =========================================================================
 * 設計原則：
 * 1. 診斷階段 100% 唯讀（Read-Only），絕不更動任何資料。
 * 2. 所有診斷報告完全去識別化（只記錄工作表名稱、欄位格位、公式錯誤碼），絕不包含學生姓名或個案內容。
 * 3. 所有一鍵修復動作皆採「白名單安全修復」，絕不刪除老師填寫的紀錄列。
 * =========================================================================
 */

var SHEET_DOCTOR_ERRORS = ['#REF!', '#NAME?', '#VALUE!', '#N/A', '#DIV/0!', '#ERROR!', '#NUM!'];
var SHEET_DOCTOR_CORE_SHEETS = ['📋列表', '✅資料', '⌛填報', '🧮統計', '📋個別', '不要碰我!'];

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
          var a1 = sheet.getRange(r + 1, c + 1).getA1Notation();
          hits.push({
            sheet: name,
            a1: a1,
            error: SHEET_DOCTOR_ERRORS[e],
            hasFormula: !!forms[r][c]
          });
          if (hits.length >= 15) return hits;
          break;
        }
      }
    }
  }
  return hits;
}

function diagnoseSheetIssue(sheetChoice, symptomChoice, detailText) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var targetChoice = String(sheetChoice || '').trim() || '整個檔案';
    var symptom = String(symptomChoice || '').trim() || 'general';
    var detail = String(detailText || '').trim();

    var findings = [];
    var repairs = [];
    var repairSeen = {};
    var qnaTips = [];
    var addRepair = function (id, label, desc) {
      if (repairSeen[id]) return;
      repairSeen[id] = true;
      repairs.push({ id: id, label: label, desc: desc });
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

    // 檢查系統設定表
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

    // 3. 若使用者有填特定格位（例如 E5、C12），精準檢查該格位
    var cellMatch = detail.match(/\b([A-Za-z]{1,2}\d{1,4})\b/);
    if (cellMatch && targetSheet) {
      var refA1 = cellMatch[1].toUpperCase();
      try {
        var rng = targetSheet.getRange(refA1);
        var dv = String(rng.getDisplayValue() || '').trim();
        var fm = String(rng.getFormula() || '').trim();
        var hasValRule = !!rng.getDataValidation();
        var isErr = SHEET_DOCTOR_ERRORS.some(function (e) { return dv.indexOf(e) === 0; });
        findings.push({
          level: isErr ? 'error' : 'ok',
          title: '指定格位檢查：' + targetSheet.getName() + '!' + refA1,
          detail: (isErr ? ('偵測到錯誤碼 ' + dv + '；') : '目前顯示正常；') +
            (fm ? '此格含公式（長度 ' + fm.length + ' 字元）' : '此格目前無公式（純文字或空白）') +
            (hasValRule ? '，且設有下拉驗證規則。' : '。'),
          cellRef: targetSheet.getName() + '!' + refA1
        });
      } catch (_) {}
    }

    // 4. 公式錯誤掃描（依使用者選擇的目標表或所有核心表）
    var sheetsToScan = targetSheet ? [targetSheet] : SHEET_DOCTOR_CORE_SHEETS.map(function (n) { return ss.getSheetByName(n); }).filter(Boolean);
    var errHits = [];
    sheetsToScan.forEach(function (sh) {
      if (errHits.length < 15) {
        errHits = errHits.concat(scanSheetFormulaErrors_(sh, 260, 26));
      }
    });
    if (errHits.length) {
      var sampleList = errHits.slice(0, 8).map(function (h) { return h.sheet + '!' + h.a1 + ' (' + h.error + ')'; }).join('、');
      findings.push({
        level: 'error',
        title: '偵測到 ' + errHits.length + ' 處公式錯誤',
        detail: '位置：' + sampleList + (errHits.length > 8 ? ' 等…' : '') + '。常見原因為誤刪公式儲存格、欄位被剪貼移動，或參考工作表遭改名。'
      });
      addRepair('clearCachesAndFlush', '清除快取並強制重算試算表', '刷新所有公式計算並清除側邊欄快取。');
      qnaTips.push('若錯誤為 #REF! 且發生在貼上資料後，請改用「貼上純值（Ctrl+Shift+V）」，避免直接覆蓋公式或剪下貼上。');
    } else {
      findings.push({
        level: 'ok',
        title: '公式錯誤掃描通過',
        detail: '在掃描範圍內未發現 #REF!、#NAME?、#VALUE! 或 #N/A 錯誤碼。'
      });
    }

    // 5. 各工作表專屬結構檢查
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
        var stuVals = dataSh.getRange(2, 5, lastR - 1, 4).getDisplayValues(); // E:H (代號,名稱轉換,導師,自動編號)
        var totalStu = 0, noConv = 0, noAuto = 0;
        for (var si = 0; si < stuVals.length; si++) {
          var sid = String(stuVals[si][0] || '').trim();
          if (!sid) continue;
          totalStu++;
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

    // 6. 檢查自動觸發器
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

    // 永遠提供安全清除快取選項
    addRepair('clearCachesAndFlush', '清除快取並重新同步試算表', '清除雲端核心與工作表快取並重算公式，常能解決畫面未更新的問題。');

    var errCnt = findings.filter(function (f) { return f.level === 'error'; }).length;
    var warnCnt = findings.filter(function (f) { return f.level === 'warn'; }).length;
    var summary = errCnt > 0
      ? ('發現 ' + errCnt + ' 個需處理的異常與 ' + warnCnt + ' 個提醒，建議優先檢視下方項目並嘗試安全修復。')
      : (warnCnt > 0
        ? ('未偵測到嚴重公式錯誤，但有 ' + warnCnt + ' 項提醒可依下方建議一鍵調整。')
        : '系統結構與公式狀態看起來都正常！若畫面仍與預期不同，可試試清除快取，或將下方診斷報告複製後聯絡我們。');

    // 組裝去識別化診斷報告文字（供使用者一鍵複製貼給開發者）
    var verInfo = (typeof __getCoreVersionInfo_ === 'function') ? __getCoreVersionInfo_() : { version: 'local', channel: 'local' };
    var reportLines = [
      '【波編試算表診斷報告（已去識別化）】',
      '版本：v' + (verInfo.version || '未知') + '（頻道：' + (verInfo.channel || 'main') + '）',
      '時間：' + Utilities.formatDate(new Date(), ss.getSpreadsheetTimeZone() || 'Asia/Taipei', 'yyyy-MM-dd HH:mm'),
      '問題工作表：' + targetChoice,
      '問題類型：' + symptom,
      '使用者補充位置／描述：' + (detail || '（未填寫）'),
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
      findings: findings,
      repairs: repairs,
      qnaTips: qnaTips,
      diagnosticText: reportLines.join('\n')
    };
  } catch (e) {
    return { ok: false, error: '診斷過程發生例外：' + e.message };
  }
}

function applySheetDoctorRepair(repairId, sheetChoice) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var id = String(repairId || '').trim();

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
      if (lr >= 2 && lc >= 1) {
        listSh.getRange(2, 1, lr - 1, lc)
          .setFontFamily('Noto Sans TC')
          .setHorizontalAlignment('center')
          .setVerticalAlignment('middle');
      }
      return { ok: true, message: '已統一「📋列表」所有紀錄為 Noto Sans TC 與置中對齊！' };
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
