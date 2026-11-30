/** @OnlyCurrentDoc */ 
 
// ========================================== 
// 1. 選單與全域設定 
// ========================================== 
 
function onOpen(e) { 
  SpreadsheetApp.getUi() 
      .createMenu('⚙️吳老師的工具箱') 
      .addItem('１🔄 批次查詢班級與學號', 'fetchStudentInfoFromExternalSheet')  
      .addItem('２📬 新信件分發至志工資料夾', 'distributeNewLetters') 
      .addItem('３🔍 掃描回信自動辨識歸檔', 'ocrAndAutoFileReplies') 
      .addItem('＊➕增加空白列', 'newRows') 
      .addItem('＊🚀 全自動處理 (ID > 資料夾 > 捷徑)', 'generateStableIDsToStats') 
      .addItem('＊🟢 開啟引導側邊欄', 'showSidebar') 
      .addSeparator() 
      .addItem('🔢 僅產生編號', 'generateStableIDsToStats_only') 
      .addItem('📁 單獨執行：建立資料夾', 'createFoldersFromSheet') 
      .addItem('🔗 單獨執行：建立夥伴捷徑', 'createShortcutsInPartnerFolders') 
      .addSeparator() 
      .addItem('📧 檢查並寄送提醒郵件', 'checkGColumnAndSendEmails') 
      .addSeparator() 
      .addItem('🏠 壓縮信件歸位', 'sortFilesByNumberInParentheses') 
      .addItem('🗜️ 六年級畢業存檔', 'main') 
      .addItem('📊 生成並列印月報表', 'openMonthlyReportDialog')
      .addToUi(); 
} 
 
function showSidebar() { 
  const html = HtmlService.createHtmlOutputFromFile('Sidebar') 
      .setTitle('🐨邦邦信箱引導系統'); 
  SpreadsheetApp.getUi().showSidebar(html); 
} 
 
const SOURCE_FOLDER_ID = '1ehxbkc5DZM25KRLza0nbdF7zrMssOTI9'; // 「💪🏻信箱夥伴」資料夾 ID 
const TARGET_ROOT_FOLDER_ID = '1qUH3PfWdz2dCDK2bZ3ZjTJs03Go4LUet'; // 「邦雲端信件」資料夾 ID 
const SHEET_NAME = '列表';      // 要監控的工作表名稱 
const WATCHED_COLUMN = 10;      // J 欄 (第 10 欄) 
const I_COLUMN = 9;             // I 欄 (第 9 欄) 
const A_COLUMN = 1;             // A 欄 (第 1 欄) 
const NOTE_COLUMN = 12;         // L 欄 (第 12 欄 - 備註)
 
// ========================================== 
// 2. 提醒郵件 (從「下拉」工作表比對 Email) 
// ========================================== 
 
function checkGColumnAndSendEmails() { 
  const ss = SpreadsheetApp.getActiveSpreadsheet(); 
  const statsSheet = ss.getSheetByName('統計'); 
  const dropdownSheet = ss.getSheetByName('下拉');  
 
  const dropdownData = dropdownSheet.getDataRange().getValues(); 
  const emailMap = new Map(); 
   
  for (let i = 1; i < dropdownData.length; i++) {  
    const personName = dropdownData[i][2];  
    const personEmail = dropdownData[i][4];  
     
    if (personName && personEmail) { 
      emailMap.set(personName.toString().trim(), personEmail.toString().trim()); 
    } 
  } 
 
  const startRow = 7; 
  const endRow = 20; 
  const today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy/MM/dd"); 
 
  for (let row = startRow; row <= endRow; row++) { 
    const gValue = statsSheet.getRange('G' + row).getValue(); 
    const rawName = statsSheet.getRange('E' + row).getValue(); 
     
    if (!rawName) continue;  
     
    const name = rawName.toString().trim(); 
    const email = emailMap.get(name);  
 
    if (gValue > 0 && email) { 
      const subject = `📈 ${today} 吳老師標的股提醒`; 
      const htmlBody = ` 
        <div style="font-size:14pt; line-height:1.6;"> 
          <p>親愛的夥伴 ${name} 您好：</p> 
          <p>在此提醒您，本週（${today}）的標的股<br><strong>仍有「${gValue}」件需要閱讀！</strong></p> 
          <p>請再到相關表格查詢資訊~</p> 
          <p>🐨 吳老師 敬上</p> 
          <p>💻從這裡開始：<a href="https://reurl.cc/RYDMlx" target="_blank">https://reurl.cc/RYDMlx</a><br> 
              💌查詢登錄表：<a href="https://reurl.cc/QYDQAM" target="_blank">https://reurl.cc/QYDQAM</a></p> 
        </div> 
      `; 
 
      MailApp.sendEmail({ to: email, subject: subject, htmlBody: htmlBody }); 
    } 
  } 
} 
 
// ========================================== 
// 3. ID 編號、資料夾與捷徑建立 (自動回收舊捷徑版) 
// ========================================== 
 
function generateStableIDsToStats() { 
  showUserFeedback("開始全自動處理：正在產生ID...", false); 
  generateStableIDsToStats_only(); 
   
  showUserFeedback("ID 產生完成，即將開始建立資料夾...", false); 
  createFoldersFromSheet(); 
   
  showUserFeedback("資料夾建立完成，即將分配捷徑並清理舊資料...", false); 
  createShortcutsInPartnerFolders(); 
   
  showUserFeedback("🚀 全自動流程已完成！ID、資料夾及捷徑分配皆已處理完畢。", false); 
} 
 
function generateStableIDsToStats_only() { 
  const ss = SpreadsheetApp.getActiveSpreadsheet(); 
  const listSheet = ss.getSheetByName("列表"); 
  let recordSheet = ss.getSheetByName("編號"); 
 
  if (!recordSheet) { 
    recordSheet = ss.insertSheet("編號"); 
    recordSheet.appendRow(["獨立編號清單", "", "", ""]); 
    recordSheet.appendRow(["寄件者清單", "學號", "寄件者", "編號"]); 
  } 
 
  const listStartRow = 3; 
  const numListRows = listSheet.getLastRow() - listStartRow + 1; 
  const listData = numListRows > 0 ? listSheet.getRange(listStartRow, 1, numListRows, listSheet.getLastColumn()).getValues() : []; 
 
  const recordStartRow = 3; 
  const numRecordRows = recordSheet.getLastRow() - recordStartRow + 1; 
  const recordData = numRecordRows > 0 ? recordSheet.getRange(recordStartRow, 1, numRecordRows, recordSheet.getLastColumn()).getValues() : []; 
 
  const headers = listSheet.getRange(2, 1, 1, listSheet.getLastColumn()).getValues()[0]; 
  const dIndex = headers.indexOf("學號") !== -1 ? headers.indexOf("學號") : 3; 
  const fIndex = headers.indexOf("寄件者") !== -1 ? headers.indexOf("寄件者") : 5; 
 
  const idMap = new Map(); 
  for (let i = 0; i < recordData.length; i++) { 
    const studentIdPart = recordData[i][1] ? recordData[i][1].toString().trim() : ""; 
    const senderPart = recordData[i][2] ? recordData[i][2].toString().trim() : ""; 
    const key = studentIdPart + senderPart; 
    if (key) { 
        idMap.set(key, recordData[i][3]);  
    } 
  } 
 
  let nextId = 1; 
  const existingNumericIds = Array.from(idMap.values()).filter(v => typeof v === 'number' && !isNaN(v)); 
  if (existingNumericIds.length > 0) { 
      nextId = Math.max(...existingNumericIds) + 1; 
  } else if (recordData.length > 0) { 
      const allRecordIds = recordData.map(row => row[3]).filter(id => typeof id === 'number' && !isNaN(id)); 
      if (allRecordIds.length > 0) { 
          nextId = Math.max(...allRecordIds) + 1; 
      } 
  } 
 
  const newRowsToAppend = []; 
  for (let i = 0; i < listData.length; i++) { 
    const row = listData[i]; 
    const studentId = row[dIndex] ? row[dIndex].toString().trim() : ""; 
    const sender = row[fIndex] ? row[fIndex].toString().trim() : ""; 
    const key = studentId + sender; 
 
    if (!key) continue;  
 
    if (!idMap.has(key)) { 
      idMap.set(key, nextId);  
      newRowsToAppend.push(["", studentId, sender, nextId]); 
      nextId++; 
    } 
  } 
 
  if (newRowsToAppend.length > 0) { 
    recordSheet.getRange(recordSheet.getLastRow() + 1, 1, newRowsToAppend.length, newRowsToAppend[0].length).setValues(newRowsToAppend); 
  } 
  SpreadsheetApp.flush();  
} 
 
function showUserFeedback(message, logOnly = false) { 
  Logger.log(message); 
  if (logOnly) return; 
  try { 
    const ss = SpreadsheetApp.getActiveSpreadsheet(); 
    ss.toast(message, "系統提示", 3); 
  } catch (e) {} 
} 
 
function createFoldersFromSheet() { 
  const sheetName = "編號";  
  const parentFolderId = "1qUH3PfWdz2dCDK2bZ3ZjTJs03Go4LUet";  
 
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet(); 
  const sheet = spreadsheet.getSheetByName(sheetName); 
 
  if (!sheet) return; 
  const lastRow = sheet.getLastRow(); 
  if (lastRow < 3) return; 
 
  const range = sheet.getRange(3, 4, lastRow - 2, 1);  
  const values = range.getValues(); 
 
  let parentFolder; 
  try { 
    parentFolder = DriveApp.getFolderById(parentFolderId); 
  } catch (e) { 
    return; 
  } 
 
  const existingFolderNames = new Set(); 
  try { 
    const subFolders = parentFolder.getFolders(); 
    while (subFolders.hasNext()) { 
      existingFolderNames.add(subFolders.next().getName()); 
    } 
  } catch (e) {} 
 
  for (let i = 0; i < values.length; i++) { 
    const cellValue = values[i][0];  
    if (cellValue && cellValue.toString().trim() !== "") { 
      const folderName = `(${cellValue.toString().trim()})`;  
      if (!existingFolderNames.has(folderName)) { 
        try { 
          parentFolder.createFolder(folderName); 
          existingFolderNames.add(folderName);  
        } catch (e) {} 
      } 
    } 
  } 
  SpreadsheetApp.flush(); 
} 
 
function createShortcutsInPartnerFolders() { 
  const sheetName = "編號"; 
  const sourceBaseFolderId = "1qUH3PfWdz2dCDK2bZ3ZjTJs03Go4LUet";  
  const partnerGrandparentFolderId = "1ehxbkc5DZM25KRLza0nbdF7zrMssOTI9";  
 
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet(); 
  const sheet = spreadsheet.getSheetByName(sheetName); 
 
  if (!sheet) return; 
  const lastRow = sheet.getLastRow(); 
  if (lastRow < 3) return; 
 
  const values = sheet.getRange(3, 4, lastRow - 2, 2).getValues();  
 
  let sourceBaseFolder, partnerGrandparentFolder; 
  try { 
    sourceBaseFolder = DriveApp.getFolderById(sourceBaseFolderId); 
    partnerGrandparentFolder = DriveApp.getFolderById(partnerGrandparentFolderId); 
  } catch (e) { 
    return; 
  } 
 
  const sourceFoldersCache = new Map();  
  const targetFoldersInfoCache = new Map();  
 
  try { 
    const allSourceFolders = sourceBaseFolder.getFolders(); 
    while (allSourceFolders.hasNext()) { 
      const folder = allSourceFolders.next(); 
      sourceFoldersCache.set(folder.getName(), folder); 
    } 
  } catch (e) {} 
 
  try { 
    const intermediateFolders = partnerGrandparentFolder.getFolders();  
    while (intermediateFolders.hasNext()) { 
      const intermediateFolder = intermediateFolders.next(); 
      const targetFolders = intermediateFolder.getFolders();  
      while (targetFolders.hasNext()) { 
        const partnerFolder = targetFolders.next(); 
        const partnerFolderName = partnerFolder.getName(); 
          
        if (partnerFolderName.includes("-已回信")) { 
          const shortcutsMap = new Map();  
          const files = partnerFolder.getFilesByType(MimeType.SHORTCUT); 
          while (files.hasNext()) { 
            try {  
              const file = files.next(); 
              const targetId = file.getTargetId(); 
              if (targetId) shortcutsMap.set(targetId, file); 
            } catch (e) {} 
          } 
          targetFoldersInfoCache.set(partnerFolderName, { folder: partnerFolder, shortcutsMap: shortcutsMap }); 
        } 
      } 
    } 
  } catch (e) {} 
 
  for (let i = 0; i < values.length; i++) { 
    const sourceIdentifier = values[i][0] ? values[i][0].toString().trim() : "";  
    const partnerName = values[i][1] ? values[i][1].toString().trim() : "";        
 
    if (!sourceIdentifier || !partnerName) continue; 
 
    const sourceFolderName = `(${sourceIdentifier})`; 
    const targetPartnerReplyFolderName = `${partnerName}-已回信`; 
 
    let sourceFolder = sourceFoldersCache.get(sourceFolderName); 
    if (!sourceFolder) continue; 
      
    const sourceFolderId = sourceFolder.getId(); 
 
    for (const [pName, pInfo] of targetFoldersInfoCache.entries()) { 
      if (pName === targetPartnerReplyFolderName) { 
        if (!pInfo.shortcutsMap.has(sourceFolderId)) { 
          try { 
            const newShortcut = pInfo.folder.createShortcut(sourceFolderId); 
            pInfo.shortcutsMap.set(sourceFolderId, newShortcut);  
          } catch (e) {} 
        } 
      } else { 
        if (pInfo.shortcutsMap.has(sourceFolderId)) { 
          try { 
            const shortcutToDelete = pInfo.shortcutsMap.get(sourceFolderId); 
            shortcutToDelete.setTrashed(true);  
            pInfo.shortcutsMap.delete(sourceFolderId);  
          } catch (e) {} 
        } 
      } 
    } 
  } 
  SpreadsheetApp.flush(); 
} 
 
// ========================================== 
// 4. 即時編輯歸檔 (autoFile - M3 質感彈跳信封動畫) 
// ========================================== 
 
function autoFile(e) { 
  if (!e || !e.source || !e.range) return; 
 
  const ui = SpreadsheetApp.getUi(); 
  const ssToaster = SpreadsheetApp.getActiveSpreadsheet(); 
 
  const sheet = e.source.getActiveSheet(); 
  const range = e.range; 
  const editedRow = range.getRow(); 
  const logPrefix = `第 ${editedRow} 列: `; 
  const toastTitle = `處理中 (第 ${editedRow} 列)`; 
 
  if (sheet.getName() !== SHEET_NAME || range.getColumn() !== WATCHED_COLUMN) return; 
 
  const jCell = sheet.getRange(editedRow, WATCHED_COLUMN); 
  const iCell = sheet.getRange(editedRow, I_COLUMN); 
  const aCell = sheet.getRange(editedRow, A_COLUMN); 
 
  const jValue = jCell.getValue(); 
  if (jValue === '' || jValue === null) return; 
 
  const iValue = iCell.getValue(); 
  if (iValue !== false) return; 
 
  ssToaster.toast('✓ 條件檢查通過，準備處理...', toastTitle, 7); 
 
  const aValue = aCell.getValue().toString().trim(); 
  const IMAGE_EXTENSION = ".jpg"; 
 
  if (aValue === '') return; 
 
  const baseFileName = aValue + IMAGE_EXTENSION; 
  const fileRName = aValue + 'r' + IMAGE_EXTENSION; 
 
  const match = aValue.match(/\((\d+)\)/);  
  if (!match || !match[1]) { 
    ui.alert(logPrefix + `錯誤：無法從A欄資料 "${aValue}" 提取編號。`); 
    return; 
  } 
  const targetSubFolderName = `(${match[1]})`; 
 
  try { 
    ssToaster.toast(`正在尋找目標資料夾 ${targetSubFolderName}...`, toastTitle, 10); 
    const sourceFolder = DriveApp.getFolderById(SOURCE_FOLDER_ID); 
    const targetRootFolder = DriveApp.getFolderById(TARGET_ROOT_FOLDER_ID); 
 
    let targetSubFolder; 
    const subFolders = targetRootFolder.getFoldersByName(targetSubFolderName); 
    if (subFolders.hasNext()) { 
      targetSubFolder = subFolders.next(); 
    } else { 
      ui.alert(logPrefix + `在目標根目錄找不到子資料夾 "${targetSubFolderName}"。`); 
      return; 
    } 
 
    let results = []; 
    ssToaster.toast(`處理檔案 1/2: ${baseFileName}...`, toastTitle, 15); 
    results.push(moveFileFromSourceToTarget(sourceFolder, baseFileName, targetSubFolder, logPrefix)); 
      
    ssToaster.toast(`處理檔案 2/2: ${fileRName}...`, toastTitle, 15); 
    results.push(moveFileFromSourceToTarget(sourceFolder, fileRName, targetSubFolder, logPrefix)); 
 
    let successfullyMovedFileNames = []; 
    let alreadyInTargetFileNames = []; 
    let notFoundFileNames = []; 
    let failedMoveFiles = [];  
 
    let targetFolderDetails = { id: targetSubFolder.getId(), name: targetSubFolder.getName() }; 
 
    results.forEach(res => { 
      switch (res.status) { 
        case 'MOVED': successfullyMovedFileNames.push(res.movedFileName); break; 
        case 'ALREADY_IN_TARGET': alreadyInTargetFileNames.push(res.movedFileName); break; 
        case 'NOT_FOUND': notFoundFileNames.push(res.searchFileName); break; 
        case 'MOVE_FAILED': failedMoveFiles.push({ name: res.movedFileName, error: res.error }); break; 
      } 
    }); 
 
    const allFilesHandledWithoutIssues = notFoundFileNames.length === 0 && failedMoveFiles.length === 0; 
    let iColumnUpdated = false; 
 
    if (allFilesHandledWithoutIssues) { 
      let countSuccessOrExisting = 0; 
      results.forEach(r => { 
        if (r.status === 'MOVED' || r.status === 'ALREADY_IN_TARGET') countSuccessOrExisting++; 
      }); 
      if (countSuccessOrExisting === results.length && results.length > 0) {  
         iCell.setValue(true); 
         iColumnUpdated = true; 
      } 
    } 
      
    ssToaster.toast(" ", toastTitle, 0.1); 
 
    let popupTitle = `第 ${editedRow} 列 處理結果`; 
    let showPopup = false; 
    let handledForPopup = successfullyMovedFileNames.concat(alreadyInTargetFileNames); 
 
    if (handledForPopup.length > 0 || notFoundFileNames.length > 0 || failedMoveFiles.length > 0) { 
      showPopup = true; 
    } 
      
    if (showPopup) { 
      const hasError = (notFoundFileNames.length > 0 || failedMoveFiles.length > 0);
      const iconEmoji = hasError ? "🙀" : "💌";
      const headerTitle = hasError ? "有部分檔案需要注意喔！" : "任務完成，檔案已歸位！";

      let htmlContent = ` 
        <!DOCTYPE html><html><head><base target="_top"> 
        <link href="https://fonts.googleapis.com/css2?family=Noto+Sans+TC:wght@400;500;700&display=swap" rel="stylesheet"> 
        <style> 
          :root { --md-sys-color-primary: #edc673; --md-sys-color-on-primary: #3d2f00; --md-sys-color-surface: #fffdf7; --md-sys-color-surface-container: #f6f0e4; --md-sys-color-on-surface: #1d1b16; --md-sys-color-outline: #7a7667; } 
          body { font-family: 'Noto Sans TC', sans-serif; background: var(--md-sys-color-surface); color: var(--md-sys-color-on-surface); padding: 16px; margin: 0; font-size: 14px; } 
          .success-header { text-align: center; padding: 10px 0 20px 0; }
          .envelope-icon { font-size: 50px; display: inline-block; animation: bounceIn 0.8s cubic-bezier(0.175, 0.885, 0.32, 1.275) forwards; transform-origin: bottom center; }
          .header-title { font-size: 18px; font-weight: 700; color: #a3751a; margin-top: 8px; opacity: 0; animation: fadeIn 0.5s 0.3s forwards; }
          .card { background: var(--md-sys-color-surface-container); border-radius: 12px; padding: 16px; margin-bottom: 16px; opacity: 0; animation: fadeIn 0.5s 0.4s forwards; } 
          .text-success { color: #2e6c2f; font-weight: 700; margin-top: 0; } 
          .text-warning { color: #b3261e; font-weight: 700; margin-top: 0; } 
          .text-error { color: #ba1a1a; font-weight: 700; margin-top: 0; } 
          ul { padding-left: 20px; margin-top: 8px; margin-bottom: 0; } 
          li { margin-bottom: 6px; } 
          .action-bar { display: flex; justify-content: space-between; margin-top: 24px; padding-top: 16px; border-top: 1px solid #e1d6c0; opacity: 0; animation: fadeIn 0.5s 0.5s forwards; } 
          button { font-family: inherit; border-radius: 20px; padding: 10px 20px; font-weight: 700; cursor: pointer; border: none; font-size: 14px; transition: 0.2s; } 
          .btn-tonal { background: #f2dfb6; color: #201a0a; } 
          .btn-tonal:hover { background: #e5cd9e; } 
          .btn-outline { background: transparent; color: var(--md-sys-color-on-surface); border: 1px solid var(--md-sys-color-outline); } 
          .btn-outline:hover { background: var(--md-sys-color-surface-container); } 
          @keyframes bounceIn { 0% { transform: scale(0); } 50% { transform: scale(1.2); } 100% { transform: scale(1); } }
          @keyframes fadeIn { to { opacity: 1; } }
        </style></head><body> 
        <div class="success-header">
          <div class="envelope-icon">${iconEmoji}</div>
          <div class="header-title">${headerTitle}</div>
        </div>
      `; 
 
      if (handledForPopup.length > 0) { 
        htmlContent += `<div class="card"><p class="text-success">✅ 以下檔案已處理完成，目標資料夾：<b>${targetFolderDetails.name}</b></p><ul>`; 
        successfullyMovedFileNames.forEach(name => { htmlContent += `<li><span style="color: #005660; font-weight: bold;">${name}</span> (已移動)</li>`; }); 
        alreadyInTargetFileNames.forEach(name => { htmlContent += `<li><span style="color: #005660; font-weight: bold;">${name}</span> (已在目標位置)</li>`; }); 
        htmlContent += `</ul>`; 
        if (iColumnUpdated) htmlContent += "<p class='text-success' style='margin-top:12px;'>✓ I 欄已更新為 TRUE。</p>"; 
        htmlContent += `</div>`; 
      } 
 
      if (notFoundFileNames.length > 0) { 
        htmlContent += `<div class="card"><p class="text-warning">⚠️ <b>注意：下列檔案找不到：</b></p><ul>`; 
        notFoundFileNames.forEach(name => { htmlContent += `<li>${name}</li>`; }); 
        htmlContent += `</ul>`; 
        if (!iColumnUpdated) htmlContent += "<p class='text-warning' style='margin-top:12px;'>I 欄未更新。</p>"; 
        htmlContent += `</div>`; 
      } 
 
      if (failedMoveFiles.length > 0) { 
        htmlContent += `<div class="card"><p class="text-error">❌ <b>注意：下列檔案移動失敗：</b></p><ul>`; 
        failedMoveFiles.forEach(f => { htmlContent += `<li>${f.name} (錯誤: ${f.error})</li>`; }); 
        htmlContent += `</ul>`; 
        if (!iColumnUpdated) htmlContent += "<p class='text-error' style='margin-top:12px;'>I 欄未更新。</p>"; 
        htmlContent += `</div>`; 
      } 
       
      let buttonsHtml = `<div class="action-bar">`; 
      if (targetFolderDetails && targetFolderDetails.id) {  
        const folderUrl = `https://drive.google.com/drive/u/0/folders/${targetFolderDetails.id}`; 
        buttonsHtml += `<button class="btn-tonal" onclick="window.open('${folderUrl}', '_blank');">📁 打開目標資料夾</button>`; 
      } else { 
        buttonsHtml += `<div></div>`; 
      } 
      buttonsHtml += `<button class="btn-outline" onclick="google.script.host.close();">關閉</button></div>`; 
      htmlContent += buttonsHtml + `</body></html>`; 
 
      let htmlOutput = HtmlService.createHtmlOutput(htmlContent).setWidth(500).setHeight(450); 
      ui.showModalDialog(htmlOutput, popupTitle); 
    } 
  } catch (error) { 
    ui.alert(`${logPrefix}處理過程中發生意外錯誤: ${error.message}`); 
  } 
} 
 
function moveFileFromSourceToTarget(rootSourceFolder, fileNameToFind, targetMoveFolder, logPrefixForRow) { 
  const filesFound = findFilesInFolderAndSubfolders(rootSourceFolder, fileNameToFind, logPrefixForRow); 
 
  if (filesFound.length === 0) { 
    return { status: 'NOT_FOUND', searchFileName: fileNameToFind }; 
  } 
 
  const fileToMove = filesFound[0];  
 
  try { 
    let alreadyInTarget = false; 
    const currentParents = fileToMove.getParents(); 
    while (currentParents.hasNext()) { 
      if (currentParents.next().getId() === targetMoveFolder.getId()) { 
        alreadyInTarget = true; 
        break; 
      } 
    } 
 
    if (alreadyInTarget) { 
      return { status: 'ALREADY_IN_TARGET', movedFileName: fileToMove.getName(), targetFolderId: targetMoveFolder.getId(), targetFolderName: targetMoveFolder.getName() }; 
    } else { 
      fileToMove.moveTo(targetMoveFolder);  
      return { status: 'MOVED', movedFileName: fileToMove.getName(), targetFolderId: targetMoveFolder.getId(), targetFolderName: targetMoveFolder.getName() }; 
    } 
  } catch (err) { 
    return { status: 'MOVE_FAILED', movedFileName: fileToMove.getName(), error: err.message, targetFolderId: targetMoveFolder.getId(), targetFolderName: targetMoveFolder.getName() }; 
  } 
} 
 
function findFilesInFolderAndSubfolders(folderToSearch, fileName, logPrefix) { 
  const matchingFiles = []; 
  try { 
    const filesInCurrentFolder = folderToSearch.getFilesByName(fileName); 
    while (filesInCurrentFolder.hasNext()) { 
      matchingFiles.push(filesInCurrentFolder.next()); 
    } 
  } catch (err) {} 
  try { 
    const subfolders = folderToSearch.getFolders(); 
    while (subfolders.hasNext()) { 
      const subfolder = subfolders.next(); 
      const filesInSubfolder = findFilesInFolderAndSubfolders(subfolder, fileName, logPrefix); 
      matchingFiles.push(...filesInSubfolder); 
    } 
  } catch (err) {} 
  return matchingFiles; 
} 
 
function createAutoFileOnEditTrigger() { 
  const ss = SpreadsheetApp.getActiveSpreadsheet(); 
  const triggers = ScriptApp.getProjectTriggers(); 
  let triggerExists = false; 
  for (const trigger of triggers) { 
    if (trigger.getTriggerSource() === ScriptApp.TriggerSource.SPREADSHEETS && 
        trigger.getTriggerSourceId() === ss.getId() && 
        trigger.getHandlerFunction() === 'autoFile' && 
        trigger.getEventType() === ScriptApp.EventType.ON_EDIT) { 
      triggerExists = true; 
      break; 
    } 
  } 
  if (!triggerExists) { 
    ScriptApp.newTrigger('autoFile').forSpreadsheet(ss).onEdit().create(); 
  } 
} 
 
// ========================================== 
// 5. 表格工具：新增列 
// ========================================== 
 
function newRows() { 
  const ss = SpreadsheetApp.getActiveSpreadsheet(); 
  const sheetName = "列表"; 
  const sheet = ss.getSheetByName(sheetName); 
 
  if (!sheet) { 
    SpreadsheetApp.getUi().alert(`工作表 "${sheetName}" 不存在。`); 
    return; 
  } 
 
  const lastRow = sheet.getLastRow(); 
  if (lastRow < 1) { 
    SpreadsheetApp.getUi().alert(`工作表 "${sheetName}" 是空的。`); 
    return; 
  } 
 
  const numRowsToAdd = 10; 
  sheet.insertRowsBefore(lastRow, numRowsToAdd); 
  const startRow = lastRow;  
 
  for (let i = 0; i < numRowsToAdd; i++) { 
    let currentRow = startRow + i;  
    let formulaA = `=編號($B${currentRow},$C${currentRow},$F${currentRow},$D${currentRow},$G${currentRow})`; 
    sheet.getRange(currentRow, 1).setFormula(formulaA); 
 
    let formulaD = `=查學號(F${currentRow})`; 
    sheet.getRange(currentRow, 4).setFormula(formulaD); 
 
    let formulaE = `=查班級(F${currentRow})`; 
    sheet.getRange(currentRow, 5).setFormula(formulaE); 
 
    let formulaH = `=LET(回過結果, 誰回過($D${currentRow},$F${currentRow}),IF(回過結果 <> "", 回過結果, 夥伴班級查詢($E${currentRow})))`; 
    sheet.getRange(currentRow, 8).setFormula(formulaH); 
  } 
 
  SpreadsheetApp.getUi().alert(`已在 "${sheetName}" 工作表的最後一列上方插入 ${numRowsToAdd} 列並填入公式。`); 
} 
 
// ========================================== 
// 6. 六年級畢業存檔 (含側邊欄階段一控制) 
// ========================================== 
 
function main() { 
  const ui = SpreadsheetApp.getUi(); 
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('查詢'); 
  if (!sheet) {  
    ui.alert('錯誤：找不到名為 "查詢" 的工作表。');  
    return;  
  } 
 
  const htmlOutput = HtmlService.createHtmlOutputFromFile('dialog') 
      .setWidth(540) 
      .setHeight(500); 
  ui.showModalDialog(htmlOutput, '🗜️ 六年級畢業存檔 - 處理進度'); 
} 

function getArchiveStage1Data() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const querySheet = ss.getSheetByName('查詢');
  const recordSheet = ss.getSheetByName('編號');
  if (!querySheet) throw new Error('找不到名為 "查詢" 的工作表。');

  const prefix = querySheet.getRange('R2').getDisplayValue().trim();
  const lastRow = querySheet.getLastRow();
  let isFormulaManaged = false;
  let rawIds = [];

  if (lastRow >= 8) {
    const qRange = querySheet.getRange(8, 17, lastRow - 7, 1); // Q8:Q
    const formulas = qRange.getFormulas();
    isFormulaManaged = formulas.some(r => r[0] && r[0].toString().startsWith('='));
    rawIds = qRange.getDisplayValues().flat().map(v => v.toString().trim()).filter(Boolean);
  }

  const studentInfoMap = new Map();
  if (recordSheet && recordSheet.getLastRow() >= 3) {
    const recData = recordSheet.getRange(3, 1, recordSheet.getLastRow() - 2, 4).getDisplayValues();
    for (let i = 0; i < recData.length; i++) {
      const stuNo = recData[i][1] ? recData[i][1].trim() : '';
      const stuName = recData[i][2] ? recData[i][2].trim() : '';
      const idStr = recData[i][3] ? recData[i][3].trim() : '';
      if (idStr) {
        studentInfoMap.set(idStr, { name: stuName, studentNo: stuNo });
      }
    }
  }

  const items = rawIds.map(id => {
    const info = studentInfoMap.get(id) || { name: '', studentNo: '' };
    return { id: id, name: info.name, studentNo: info.studentNo };
  });

  return {
    prefix: prefix,
    isFormulaManaged: isFormulaManaged,
    items: items
  };
}

function saveArchivePrefix(newPrefix) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const querySheet = ss.getSheetByName('查詢');
  if (!querySheet) throw new Error('找不到名為 "查詢" 的工作表。');
  querySheet.getRange('R2').setValue(newPrefix.toString().trim());
  SpreadsheetApp.flush();
  return getArchiveStage1Data();
}

function addArchiveId(newId) {
  const cleanId = newId.toString().replace(/[^\d]/g, '').trim();
  if (!cleanId) throw new Error('請輸入有效的數字編號。');

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const querySheet = ss.getSheetByName('查詢');
  if (!querySheet) throw new Error('找不到名為 "查詢" 的工作表。');

  const lastRow = querySheet.getLastRow();
  let existing = [];
  if (lastRow >= 8) {
    existing = querySheet.getRange(8, 17, lastRow - 7, 1).getDisplayValues().flat().map(v => v.trim());
  }
  if (existing.includes(cleanId)) {
    throw new Error(`編號 (${cleanId}) 已經在清單中囉！`);
  }

  let targetRow = 8;
  for (let i = 0; i < existing.length; i++) {
    if (existing[i] !== '') targetRow = 8 + i + 1;
  }
  querySheet.getRange(targetRow, 17).setValue(Number(cleanId));
  SpreadsheetApp.flush();
  return getArchiveStage1Data();
}

function removeArchiveId(targetId) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const querySheet = ss.getSheetByName('查詢');
  if (!querySheet) throw new Error('找不到名為 "查詢" 的工作表。');

  const lastRow = querySheet.getLastRow();
  if (lastRow >= 8) {
    const qRange = querySheet.getRange(8, 17, lastRow - 7, 1);
    const values = qRange.getValues();
    const filtered = values.map(r => r[0]).filter(v => v !== '' && v !== null && v.toString().trim() !== targetId.toString().trim());
    qRange.clearContent();
    if (filtered.length > 0) {
      querySheet.getRange(8, 17, filtered.length, 1).setValues(filtered.map(v => [v]));
    }
  }
  SpreadsheetApp.flush();
  return getArchiveStage1Data();
}
 
function getArchiveTasks() { 
  const FOLDER_ID = '1qUH3PfWdz2dCDK2bZ3ZjTJs03Go4LUet'; 
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('查詢'); 
  if (!sheet) throw new Error('找不到名為 "查詢" 的工作表。'); 
 
  const fileNamePrefix = sheet.getRange('R2').getValue().toString().trim(); 
  if (!fileNamePrefix) throw new Error('工作表 "查詢" 的 R2 儲存格（檔名前綴）為空。'); 
 
  const range = sheet.getRange('Q8:Q' + sheet.getLastRow()); 
  const ids = range.getValues().flat().filter(String); 
  if (ids.length === 0) throw new Error('在 "查詢" 工作表的 Q8 欄以下找不到任何編號。'); 
 
  const parentFolder = DriveApp.getFolderById(FOLDER_ID); 
  const validFolders = []; 
  const notFoundNames = []; 
 
  ids.forEach(id => { 
    const folderName = `(${id})`; 
    const folders = parentFolder.getFoldersByName(folderName); 
    if (folders.hasNext()) { 
      const folder = folders.next(); 
      validFolders.push({ id: folder.getId(), name: folderName }); 
    } else { 
      notFoundNames.push(folderName); 
    } 
  }); 
 
  if (validFolders.length === 0) { 
    throw new Error('在雲端硬碟中找不到任何對應的資料夾。'); 
  } 
 
  const BATCH_SIZE = 3; 
  const batches = []; 
  for (let i = 0; i < validFolders.length; i += BATCH_SIZE) { 
    batches.push(validFolders.slice(i, i + BATCH_SIZE)); 
  } 
 
  return { 
    fileNamePrefix: fileNamePrefix, 
    totalBatches: batches.length, 
    batches: batches, 
    notFoundFolderNames: notFoundNames.join('、'), 
    allSourceFolderIds: validFolders.map(f => f.id) 
  }; 
} 
 
function processSingleBatch(batchFolders, batchIndex, totalBatches, fileNamePrefix) { 
  const batchNumber = batchIndex + 1; 
  const blobsForThisBatch = []; 
 
  batchFolders.forEach(item => { 
    const folder = DriveApp.getFolderById(item.id); 
    addFolderToBlobs(folder, folder.getName() + '/', blobsForThisBatch); 
  }); 
 
  if (blobsForThisBatch.length === 0) { 
    return { skipped: true, batchNumber: batchNumber }; 
  } 
 
  const partFileName = (totalBatches > 1)  
    ? `${fileNamePrefix}_六年級存檔_batch${batchNumber}of${totalBatches}.zip` 
    : `${fileNamePrefix}_六年級存檔.zip`; 
 
  const zipBlob = Utilities.zip(blobsForThisBatch, partFileName); 
  const rootFolder = DriveApp.getRootFolder(); 
   
  const existingFiles = rootFolder.getFilesByName(partFileName); 
  while (existingFiles.hasNext()) {  
    existingFiles.next().setTrashed(true);  
  } 
 
  const zipFile = rootFolder.createFile(zipBlob); 
  zipFile.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); 
 
  return { 
    skipped: false, 
    batchNumber: batchNumber, 
    fileName: partFileName, 
    fileId: zipFile.getId(), 
    downloadUrl: `https://drive.google.com/uc?export=download&id=${zipFile.getId()}`, 
    folderNames: batchFolders.map(f => f.name).join('、') 
  }; 
} 
 
function addFolderToBlobs(folder, path, blobs) { 
  const files = folder.getFiles(); 
  const subFolders = folder.getFolders(); 
  if (!files.hasNext() && !subFolders.hasNext()) { 
    blobs.push(Utilities.newBlob([]).setName(path)); 
  } 
  while (files.hasNext()) { 
    const file = files.next(); 
    blobs.push(file.getBlob().setName(path + file.getName())); 
  } 
  while (subFolders.hasNext()) { 
    const subFolder = subFolders.next(); 
    addFolderToBlobs(subFolder, path + subFolder.getName() + '/', blobs); 
  } 
} 
 
function deleteFilesAndFolders(zipFileIds, sourceFolderIds) { 
  if (zipFileIds && typeof zipFileIds === 'string') { try { zipFileIds = JSON.parse(zipFileIds); } catch (e) {} } 
  if (sourceFolderIds && typeof sourceFolderIds === 'string') { try { sourceFolderIds = JSON.parse(sourceFolderIds); } catch (e) {} } 
   
  try { 
    let deletedFoldersCount = 0; 
    let failedFolders = []; 
 
    if (sourceFolderIds && Array.isArray(sourceFolderIds) && sourceFolderIds.length > 0) { 
      sourceFolderIds.forEach(folderId => { 
        if (!folderId || typeof folderId !== 'string') return; 
        try { 
          const folder = DriveApp.getFolderById(folderId); 
          const folderName = folder.getName(); 
          const access = folder.getAccess(Session.getActiveUser()); 
          if (access == DriveApp.Permission.EDIT || access == DriveApp.Permission.OWNER) { 
            folder.setTrashed(true); 
            Utilities.sleep(400);  
            if (DriveApp.getFolderById(folderId).isTrashed()) { 
               deletedFoldersCount++; 
            } else { 
               failedFolders.push({ name: folderName, reason: "操作未完成" }); 
            } 
          } else { 
            failedFolders.push({ name: folderName, reason: "權限不足" }); 
          } 
        } catch (innerErr) { 
          failedFolders.push({ name: `ID: ${folderId}`, reason: `錯誤 (${innerErr.message})`}); 
        } 
      }); 
    } 
      
    let message = `📦 ZIP 壓縮檔已安全保存在您的雲端硬碟根目錄，隨時可點擊下載。`; 
    if (failedFolders.length > 0) { 
      const failedDetails = failedFolders.map(f => `${f.name} (${f.reason})`).join("、 "); 
      message += `\n⚠️ 有 ${failedFolders.length} 個來源資料夾無法刪除：${failedDetails}`; 
    } else if (deletedFoldersCount > 0) { 
      message += `\n✅ 已將 ${deletedFoldersCount} 個來源資料夾移至垃圾桶。`; 
    } 
    return message; 
  } catch (e) { 
    return "刪除過程發生錯誤：" + e.message; 
  } 
} 
 
function deleteShortcuts(sourceFolderIds) { 
  const SEARCH_ROOT_ID = '1ehxbkc5DZM25KRLza0nbdF7zrMssOTI9'; 
  if (sourceFolderIds && typeof sourceFolderIds === 'string') { 
    try { sourceFolderIds = JSON.parse(sourceFolderIds); } catch (e) {} 
  } 
  if (!sourceFolderIds || !Array.isArray(sourceFolderIds) || sourceFolderIds.length === 0) { 
    return "未提供有效的來源資料夾 ID。"; 
  } 
  try { 
    const targetIdsSet = new Set(sourceFolderIds); 
    let deletedCount = 0; 
    const folderQueue = [SEARCH_ROOT_ID]; 
    const visitedFolderIds = new Set([SEARCH_ROOT_ID]); 
      
    while (folderQueue.length > 0) { 
      const currentFolderId = folderQueue.shift();  
      let pageToken = null; 
      do { 
        const shortcutResponse = Drive.Files.list({ 
          q: `'${currentFolderId}' in parents and mimeType = 'application/vnd.google-apps.shortcut' and trashed = false`, 
          fields: 'nextPageToken, files(id, name, shortcutDetails(targetId))', 
          supportsAllDrives: true, 
          includeItemsFromAllDrives: true, 
          pageToken: pageToken 
        }); 
        if (shortcutResponse.files) { 
          shortcutResponse.files.forEach(shortcut => { 
            if (shortcut.shortcutDetails && targetIdsSet.has(shortcut.shortcutDetails.targetId)) { 
              try { Drive.Files.remove(shortcut.id); deletedCount++; } catch (err) {} 
            } 
          }); 
        } 
        pageToken = shortcutResponse.nextPageToken; 
      } while (pageToken); 
        
      pageToken = null; 
      do { 
        const folderResponse = Drive.Files.list({ 
          q: `'${currentFolderId}' in parents and mimeType = 'application/vnd.google-apps.folder' and trashed = false`, 
          fields: 'nextPageToken, files(id, name)', 
          supportsAllDrives: true, 
          includeItemsFromAllDrives: true, 
          pageToken: pageToken 
        }); 
        if (folderResponse.files) { 
          folderResponse.files.forEach(subfolder => { 
            if (!visitedFolderIds.has(subfolder.id)) { 
              folderQueue.push(subfolder.id); 
              visitedFolderIds.add(subfolder.id); 
            } 
          }); 
        } 
        pageToken = folderResponse.nextPageToken; 
      } while (pageToken); 
    } 
      
    return deletedCount > 0 ? `✅ 已清理 ${deletedCount} 個關聯捷徑。` : "捷徑搜尋完成，無殘留捷徑。"; 
  } catch(e) { 
    return `搜尋捷徑時發生錯誤: ${e.message}`; 
  } 
} 
 
// ========================================== 
// 7. 壓縮信件歸位與側邊欄統計資料 
// ========================================== 
 
function sortFilesByNumberInParentheses() { 
  const SOURCE_FOLDER_ID = '1F5jGYq7XndM1o_um1hKEoCNqDc9hORzl'; 
  const DESTINATION_PARENT_FOLDER_ID = '1qUH3PfWdz2dCDK2bZ3ZjTJs03Go4LUet'; 
 
  try { 
    const sourceFolder = DriveApp.getFolderById(SOURCE_FOLDER_ID); 
    const destinationParentFolder = DriveApp.getFolderById(DESTINATION_PARENT_FOLDER_ID); 
 
    const files = sourceFolder.getFiles(); 
 
    while (files.hasNext()) { 
      const file = files.next(); 
      const fileName = file.getName(); 
      const match = fileName.match(/\(\d+\)/); 
 
      if (match && match[0]) { 
        const targetFolderName = match[0]; 
        let targetFolder; 
 
        const folderIterator = destinationParentFolder.getFoldersByName(targetFolderName); 
        if (folderIterator.hasNext()) { 
          targetFolder = folderIterator.next(); 
        } else { 
          targetFolder = destinationParentFolder.createFolder(targetFolderName); 
        } 
 
        file.moveTo(targetFolder); 
      } 
    } 
    showUserFeedback("信件歸位處理完成！", false); 
  } catch (e) { 
    showUserFeedback(`錯誤: ${e.message}`, false); 
  } 
} 

function getLiveSheetData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('統計');
  if (!sheet) return [["找不到指定的工作表"]];
  const data = sheet.getRange('E6:G14').getDisplayValues();
  return data;
}
 
// ========================================== 
// 8. 掃描回信 OCR 互動歸檔系統 (志工篩選＋合併回覆版) 
// ========================================== 
 
const SCAN_REPLY_FOLDER_ID = SOURCE_FOLDER_ID;  
 
const STRICT_LETTER_CODE_REGEX = /^\d+\[\d+\]-\(\d+\)-[A-Za-z]+(?:[.,][A-Za-z]+)*\d+$/;

function ocrAndAutoFileReplies() { 
  Logger.log("=== 🔍 系統追蹤開始 ===");
  const ss = SpreadsheetApp.getActiveSpreadsheet(); 
  const sheet = ss.getSheetByName(SHEET_NAME);  
  if (!sheet) { 
    showUserFeedback(`錯誤：找不到名為 "${SHEET_NAME}" 的工作表。`, false); 
    return; 
  } 
 
  const lastRow = sheet.getLastRow(); 
  if (lastRow < 3) { 
    showUserFeedback('提醒：列表中沒有資料可供比對。', false); 
    return; 
  } 
 
  const fullData = sheet.getRange(3, 1, lastRow - 2, 12).getValues(); 
  const registeredCodesMap = new Map(); 
  const pendingList = []; 
  const pendingByStudentIdMap = new Map();
  const partnerNameSet = new Set();
 
  for (let i = 0; i < fullData.length; i++) { 
    const rowNum = i + 3; 
    const letterCode  = fullData[i][0] ? fullData[i][0].toString().trim() : "";  
    const weekLabel   = fullData[i][2] ? fullData[i][2].toString().trim() : "";
    const studentId   = fullData[i][3] ? fullData[i][3].toString().trim() : "";  
    const senderName  = fullData[i][5] ? fullData[i][5].toString().trim() : "";  
    const topicLabel  = fullData[i][6] ? fullData[i][6].toString().trim() : "";
    const partnerName = fullData[i][7] ? fullData[i][7].toString().trim() : "";  
    const isArchived  = fullData[i][8];                                          
    const noteText    = fullData[i][11] ? fullData[i][11].toString().trim() : "";

    if (partnerName !== "") {
      partnerNameSet.add(partnerName);
    }
 
    if (letterCode !== "") { 
      const isStrictCode = STRICT_LETTER_CODE_REGEX.test(letterCode);
      const bracketMatch = letterCode.match(/\(\d+\)/);
      const bracketId = bracketMatch ? bracketMatch[0] : "";

      // 只收錄符合「學年學期[周次]-(學生編號)-議題次數」格式的正式信件編號
      if (isStrictCode && bracketId) {
        registeredCodesMap.set(letterCode, { 
          rowNum: rowNum, studentId: studentId, senderName: senderName, 
          partnerName: partnerName, isArchived: isArchived, noteText: noteText,
          bracketId: bracketId
        }); 
      }
 
      if (isStrictCode && bracketId && isArchived === false && senderName !== "") { 
        const targetKeywords = buildTargetKeywords_(letterCode, senderName, studentId); 
        const itemObj = { 
          rowNum: rowNum, letterCode: letterCode, bracketId: bracketId,
          weekLabel: weekLabel, topicLabel: topicLabel,
          studentId: studentId, senderName: senderName, 
          partnerName: partnerName, noteText: noteText,
          targetKeywords: targetKeywords 
        };
        pendingList.push(itemObj);

        if (bracketId) {
          if (!pendingByStudentIdMap.has(bracketId)) pendingByStudentIdMap.set(bracketId, []);
          pendingByStudentIdMap.get(bracketId).push(itemObj);
        }
      } 
    } 
  } 

  const allPartnerNames = Array.from(partnerNameSet).sort((a, b) => b.length - a.length);
  pendingList.sort((a, b) => b.senderName.length - a.senderName.length); 
 
  const scanBaseFolder = DriveApp.getFolderById(SCAN_REPLY_FOLDER_ID); 
  const targetRootFolder = DriveApp.getFolderById(TARGET_ROOT_FOLDER_ID); 
 
  const allImages = []; 
  collectImagesFromFolderAndSubfolders_(scanBaseFolder, allImages); 
 
  if (allImages.length === 0) { 
    showUserFeedback('在夥伴資料夾及其子目錄中，沒有發現任何圖片檔案。', false); 
    return; 
  } 
 
  const originalFilesMap = new Map();  
  const alreadyNamedReplies = [];      
  const unknownScanFiles = [];         
 
  for (const item of allImages) { 
    const file = item.file; 
    const folderPath = item.folderPath;  
    const fileName = file.getName(); 
    const baseName = fileName.replace(/\.[^/.]+$/, "").trim(); 
 
    if (baseName.endsWith('r')) {
      const withoutR = baseName.slice(0, -1);
      if (STRICT_LETTER_CODE_REGEX.test(withoutR) && registeredCodesMap.has(withoutR)) {
        alreadyNamedReplies.push({ file: file, baseName: baseName }); 
        continue; 
      }
    } 
 
    const matchedCode = findMatchingLetterCode_(baseName, registeredCodesMap); 
    if (matchedCode) { 
      if (!originalFilesMap.has(matchedCode)) originalFilesMap.set(matchedCode, []); 
      originalFilesMap.get(matchedCode).push(file); 
      continue;  
    } 
 
    unknownScanFiles.push({ file: file, folderPath: folderPath, fileUrl: file.getUrl() }); 
  } 
 
  let successLogs = []; 
  let diagnosticBlocks = [];  
  const todayStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "MM/dd"); 
 
  for (const item of alreadyNamedReplies) { 
    const originalCode = item.baseName.slice(0, -1); 
    if (registeredCodesMap.has(originalCode)) { 
      const idMatch = originalCode.match(/\((\d+)\)/); 
      if (idMatch && idMatch[1]) { 
        const targetSubFolder = getSubFolderByName_(targetRootFolder, `(${idMatch[1]})`); 
        if (targetSubFolder) { 
          item.file.moveTo(targetSubFolder); 
          if (originalFilesMap.has(originalCode)) { 
            originalFilesMap.get(originalCode).forEach(origFile => origFile.moveTo(targetSubFolder)); 
            originalFilesMap.delete(originalCode); 
          } 
          const info = registeredCodesMap.get(originalCode); 
          sheet.getRange(info.rowNum, I_COLUMN).setValue(true); 
          sheet.getRange(info.rowNum, WATCHED_COLUMN).setValue(todayStr); 
          successLogs.push(`📨 <b>${item.file.getName()}</b> ＋ 原信 ➔ 移至 (${idMatch[1]})`); 
        } 
      } 
    } 
  } 

  // 整理所有同個人編號的其他未歸檔來信清單，傳給前端做動態合併勾選
  const siblingsByCode = {};
  pendingList.forEach(p => {
    const siblings = (p.bracketId && pendingByStudentIdMap.has(p.bracketId))
      ? pendingByStudentIdMap.get(p.bracketId).filter(s => s.letterCode !== p.letterCode)
      : [];
    siblingsByCode[p.letterCode] = siblings.map(s => ({
      rowNum: s.rowNum,
      letterCode: s.letterCode,
      weekLabel: s.weekLabel,
      topicLabel: s.topicLabel,
      preChecked: (p.noteText && p.noteText.includes(s.letterCode)) || (s.noteText && s.noteText.includes(p.letterCode))
    }));
  });
 
  for (let f = 0; f < unknownScanFiles.length; f++) { 
    const file = unknownScanFiles[f].file; 
    const parentFolderPath = unknownScanFiles[f].folderPath; 
    const fileUrl = unknownScanFiles[f].fileUrl; 
    const fileId = file.getId(); 
    const fileName = file.getName(); 
 
    ss.toast(`正在辨識 (${f + 1}/${unknownScanFiles.length})：${fileName}...`, '🔍 OCR 辨識中', 15); 
 
    const ocrResult = extractTextFromImageByDriveOCR_(fileId); 
    const rawOcrText = ocrResult.success ? ocrResult.text.trim() : ""; 
    const superCleanOcrText = rawOcrText.replace(/[^\u4e00-\u9fa5a-zA-Z0-9]/g, ''); 

    const detectedPartner = detectPartnerFromPath_(parentFolderPath, allPartnerNames);
    const scopedPendingList = detectedPartner
      ? pendingList.filter(p => p.partnerName === detectedPartner)
      : pendingList;
 
    const allMatches = findAllMatchesWithPartnerFolder_(detectedPartner, superCleanOcrText, scopedPendingList); 
 
    const escapedOcr = rawOcrText 
      ? rawOcrText.substring(0, 100).replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/\n/g, '<br>') + '...' 
      : `<span style="color:red;">（辨識失敗原因：${ocrResult.error}）</span>`; 
 
    let reasonHtml = ""; 
    if (allMatches.length === 1 && ocrResult.success) { 
      reasonHtml = `<span style="color:#2e6c2f; font-weight:bold;">✅ 系統完美命中，請確認正確即可：</span>`; 
    } else if (allMatches.length === 1 && !ocrResult.success) {
      reasonHtml = `<span style="color:#2e6c2f; font-weight:bold;">✅ 該志工目前僅有 1 筆待回信，已自動帶出：</span>`;
    } else if (allMatches.length > 1) { 
      reasonHtml = `<span style="color:#b3261e; font-weight:bold;">⚠️ 找到 ${allMatches.length} 個相符學生，請確認正確人選：</span>`; 
    } else if (detectedPartner) {
      reasonHtml = `<span style="color:#ba1a1a; font-weight:bold;">❓ OCR 未辨識出關鍵字，請從「${detectedPartner}」的名單中選擇：</span>`;
    } else { 
      reasonHtml = `<span style="color:#ba1a1a; font-weight:bold;">❓ 找不到相符的學生，請手動下拉指派：</span>`; 
    } 
 
    let selectHtml = `<select id="sel_${fileId}" class="assignment-select" data-fileid="${fileId}" onchange="renderMergeOptions('${fileId}')">`; 
    selectHtml += `<option value="">-- 請下拉選擇歸檔對象 --</option>`; 
      
    if (allMatches.length > 0) { 
      selectHtml += `<optgroup label="💡 系統猜測 (${allMatches.length} 筆)">`; 
      allMatches.forEach((m, idx) => { 
        const isSelected = (allMatches.length === 1 && idx === 0) ? 'selected' : ''; 
        selectHtml += `<option value="${m.item.rowNum}|${m.item.letterCode}" ${isSelected}>⭐ ${m.item.senderName} (${m.matchedBy})</option>`; 
      }); 
      selectHtml += `</optgroup>`; 
    } 

    const remainingCandidates = scopedPendingList.filter(
      p => !allMatches.some(m => m.item.letterCode === p.letterCode)
    );

    if (remainingCandidates.length > 0) {
      const groupLabel = detectedPartner
        ? `📋 ${detectedPartner} 的待回信名單 (${remainingCandidates.length} 筆)`
        : `全校待辦名單 (${remainingCandidates.length} 筆)`;
      selectHtml += `<optgroup label="${groupLabel}">`; 
      remainingCandidates.forEach(p => { 
        selectHtml += `<option value="${p.rowNum}|${p.letterCode}">${p.senderName} (${p.letterCode})</option>`; 
      }); 
      selectHtml += `</optgroup>`; 
    } else if (detectedPartner && scopedPendingList.length === 0) {
      selectHtml += `<option value="" disabled>（目前列表中無「${detectedPartner}」的未歸檔信件）</option>`;
    }

    selectHtml += `</select>`; 

    const partnerBadgeHtml = detectedPartner
      ? `<div style="font-size: 13px; color: #3d2f00; background: #f2dfb6; display: inline-block; padding: 2px 10px; border-radius: 12px; margin-bottom: 8px; font-weight: 500;">🙋‍♂️ 鎖定志工：<b>${detectedPartner}</b>（僅顯示該志工負責的學生）</div>`
      : `<div style="font-size: 13px; color: #b3261e; margin-bottom: 8px;">⚠️ 檔案未在志工資料夾內，目前顯示全校待辦名單</div>`;
 
    diagnosticBlocks.push(` 
      <div id="box_${fileId}" class="card"> 
        <div class="card-title">🖼️ 檔案：<a href="${fileUrl}" target="_blank">${fileName} (點此查看)</a></div> 
        ${partnerBadgeHtml}
        <div class="reason-text">${reasonHtml}</div> 
        <div class="ocr-box"><b>OCR 預覽：</b><br>${escapedOcr}</div> 
        <div class="action-area"> 
          ${selectHtml} 
        </div> 
        <div id="merge_box_${fileId}" class="merge-panel" style="display:none;"></div>
      </div> 
    `); 
  } 
 
  let fullHtml = ` 
    <!DOCTYPE html><html><head><base target="_top"> 
    <link href="https://fonts.googleapis.com/css2?family=Noto+Sans+TC:wght@400;500;700&display=swap" rel="stylesheet"> 
    <style> 
      :root { --md-sys-color-primary: #edc673; --md-sys-color-on-primary: #3d2f00; --md-sys-color-surface: #fffdf7; --md-sys-color-surface-container: #f6f0e4; --md-sys-color-on-surface: #1d1b16; --md-sys-color-outline: #7a7667; } 
      body { font-family: 'Noto Sans TC', sans-serif; background: var(--md-sys-color-surface); color: var(--md-sys-color-on-surface); padding: 16px; margin: 0; overflow-x: hidden; } 
      h3 { margin-top: 0; margin-bottom: 16px; font-size: 18px; display: flex; align-items: center; gap: 8px; } 
      .success-title { color: #2e6c2f; } 
      .error-title { color: #ba1a1a; } 
      .card { background: var(--md-sys-color-surface-container); border-radius: 12px; padding: 16px; margin-bottom: 16px; transition: all 0.4s cubic-bezier(0.4, 0, 0.2, 1); } 
      .card-title { font-size: 15px; font-weight: 700; margin-bottom: 8px; } 
      .card-title a { color: #a3751a; text-decoration: none; border-bottom: 1px solid #a3751a; padding-bottom: 2px; } 
      .reason-text { font-size: 14px; margin-bottom: 8px; } 
      .ocr-box { background: var(--md-sys-color-surface); border: 1px solid #e1d6c0; border-radius: 8px; padding: 10px; margin-bottom: 12px; font-size: 13px; color: var(--md-sys-color-outline); line-height: 1.4; } 
      .action-area { display: flex; align-items: center; } 
      select { width: 100%; padding: 10px; border-radius: 8px; border: 1px solid var(--md-sys-color-outline); font-family: inherit; font-size: 14px; background: var(--md-sys-color-surface); outline: none;} 
      .merge-panel { margin-top: 10px; background: #fffbf0; border: 1px dashed #d6ae58; border-radius: 8px; padding: 10px 12px; font-size: 13px; }
      .merge-panel-title { font-weight: 700; color: #8c620a; margin-bottom: 6px; }
      .merge-item { display: flex; align-items: center; gap: 8px; padding: 4px 0; cursor: pointer; }
      .merge-item input { accent-color: #a3751a; width: 15px; height: 15px; cursor: pointer; }
      .btn { padding: 10px 20px; border-radius: 20px; font-weight: 700; background: var(--md-sys-color-primary); color: var(--md-sys-color-on-primary); border: none; cursor: pointer; font-size: 14px; transition: 0.2s; white-space: nowrap; } 
      .btn:hover { background: #dcb35f; } 
      .btn:disabled { opacity: 0.6; cursor: not-allowed; } 
      ul { padding-left: 20px; margin: 0; font-size: 14px; } 
      li { margin-bottom: 8px; } 

      .celebration-overlay, .loading-overlay { position: fixed; top: 0; left: 0; right: 0; bottom: 0; background: rgba(255, 253, 247, 0.95); backdrop-filter: blur(4px); z-index: 100; display: flex; flex-direction: column; align-items: center; justify-content: center; opacity: 0; pointer-events: none; transition: opacity 0.3s ease; }
      .celebration-overlay.show, .loading-overlay.show { opacity: 1; pointer-events: auto; }
      
      .mascot-icon { font-size: 70px; margin-bottom: 16px; transform: scale(0.5); opacity: 0; }
      .celebration-overlay.show .mascot-icon { animation: popBounce 0.6s cubic-bezier(0.175, 0.885, 0.32, 1.275) forwards; }
      
      .mascot-jump { font-size: 60px; margin-bottom: 16px; animation: jump 0.6s infinite alternate cubic-bezier(0.4, 0, 0.2, 1); }
      @keyframes jump { 0% { transform: translateY(0) scale(1.05, 0.95); } 100% { transform: translateY(-30px) scale(0.95, 1.05); } }

      .celeb-text { font-size: 24px; font-weight: 700; color: #a3751a; transform: translateY(20px); opacity: 0; }
      .celebration-overlay.show .celeb-text { animation: slideUp 0.5s 0.15s ease forwards; }
      .loading-overlay .celeb-text { opacity: 1; transform: none; font-size: 20px; }

      .celeb-subtext { font-size: 14px; color: var(--md-sys-color-outline); margin-top: 8px; transform: translateY(20px); opacity: 0; }
      .celebration-overlay.show .celeb-subtext { animation: slideUp 0.5s 0.25s ease forwards; }
      .loading-overlay .celeb-subtext { opacity: 1; transform: none; }

      @keyframes popBounce { 0% { opacity: 0; transform: scale(0.5) translateY(20px); } 50% { transform: scale(1.1) translateY(-10px); } 100% { opacity: 1; transform: scale(1) translateY(0); } }
      @keyframes slideUp { to { opacity: 1; transform: translateY(0); } }
    </style></head><body> 
  `; 
 
  const deletedFoldersCount = cleanUpEmptyDeadlineFolders_();
  if (deletedFoldersCount > 0) {
     successLogs.push(`🧹 已自動清理 ${deletedFoldersCount} 個空的「請於xxxx前回信」資料夾`);
  }
 
  if (successLogs.length > 0) { 
    fullHtml += `<h3 class="success-title"><span>🎉</span> 檔名自動處理結果 (${successLogs.length} 件)</h3><div class="card"><ul>`; 
    successLogs.forEach(log => { fullHtml += `<li>${log}</li>`; }); 
    fullHtml += `</ul></div>`; 
  } 

  if (diagnosticBlocks.length > 0) { 
    fullHtml += `<div id="manualTasksHeader"><h3 class="error-title"><span>🔍</span> 需確認或指派的檔案 (<span id="taskCount">${diagnosticBlocks.length}</span> 件)</h3></div>`; 
    fullHtml += diagnosticBlocks.join(''); 
    
    fullHtml += `
      <div style="margin-top: 20px; display: flex; flex-direction: column; gap: 12px; text-align: center;">
        <button id="bulkSubmitBtn" class="btn" style="width: 100%; font-size: 16px; padding: 14px;" onclick="submitAllAssignments()">🚀 一鍵確認所有歸檔</button>
        <button class="btn" style="background: transparent; color: var(--md-sys-color-on-surface); border: 1px solid var(--md-sys-color-outline); width: 100%; font-size: 15px;" onclick="google.script.host.close();">稍後再處理 (先關閉視窗)</button>
      </div>
    `;
  } else {
    fullHtml += `
      <div style="text-align: center; margin: 30px 0;">
        <div style="font-size: 50px; margin-bottom: 12px;">🐨✨</div>
        <h3 style="color: #2e6c2f; margin: 0;">太棒了！沒有需要確認的檔案</h3>
        <p style="color: var(--md-sys-color-outline); font-size: 14px; margin-top: 8px;">系統已經把信件通通處理完畢囉</p>
      </div>
      <div style="margin-top: 20px; padding-top: 16px; border-top: 1px solid #e1d6c0; text-align: center;">
        <button class="btn" style="background: transparent; color: var(--md-sys-color-on-surface); border: 1px solid var(--md-sys-color-outline); width: 100%; font-size: 15px;" onclick="google.script.host.close();">關閉視窗</button>
      </div>
    `;
  }
 
  if (diagnosticBlocks.length > 0) {
    fullHtml += ` 
      <div class="loading-overlay" id="loadingOverlay">
        <div class="mascot-jump" id="mascotIcon">🐨</div>
        <div class="celeb-text">一鍵歸檔中...</div>
        <div class="celeb-subtext">正在批量搬移檔案與更新表格</div>
      </div>
      
      <div class="celebration-overlay" id="celebrationOverlay">
        <div class="mascot-icon">🐨✨</div>
        <div class="celeb-text">太棒了！任務清空！</div>
        <div class="celeb-subtext">所有回信皆已歸檔，視窗即將關閉...</div>
      </div>
      
      <script> 
        const SIBLINGS_MAP = ${JSON.stringify(siblingsByCode)};

        function parseLetterCodeOrder(letterCode) {
          const code = letterCode ? String(letterCode).trim() : '';
          const lastNumMatch = code.match(/(\\d+)\\s*$/);
          const lastNum = lastNumMatch ? parseInt(lastNumMatch[1], 10) : -1;
          const semMatch = code.match(/^(\\d+)/);
          const semester = semMatch ? parseInt(semMatch[1], 10) : -1;
          const weekMatch = code.match(/\\[(\\d+)\\]/);
          const week = weekMatch ? parseInt(weekMatch[1], 10) : -1;
          return { lastNum: lastNum, semester: semester, week: week };
        }

        function compareLettersNewestFirst(a, b) {
          const pa = parseLetterCodeOrder(a.letterCode);
          const pb = parseLetterCodeOrder(b.letterCode);
          if (pb.lastNum !== pa.lastNum) return pb.lastNum - pa.lastNum;
          if (pb.semester !== pa.semester) return pb.semester - pa.semester;
          if (pb.week !== pa.week) return pb.week - pa.week;
          return Number(b.rowNum) - Number(a.rowNum);
        }

        function updateMergePrimaryPreview(fileId) {
          const sel = document.getElementById('sel_' + fileId);
          const preview = document.getElementById('merge_preview_' + fileId);
          if (!sel || !sel.value || !preview) return;

          const parts = sel.value.split('|');
          const checked = Array.from(document.querySelectorAll('.merge-chk-' + fileId + ':checked')).map(chk => {
            const mParts = chk.value.split('|');
            return { rowNum: Number(mParts[0]), letterCode: mParts[1] };
          });

          if (checked.length === 0) {
            preview.style.display = 'none';
            preview.innerHTML = '';
            return;
          }

          const allItems = [{ rowNum: Number(parts[0]), letterCode: parts[1] }].concat(checked);
          allItems.sort(compareLettersNewestFirst);
          const primary = allItems[0];

          preview.innerHTML = '📌 合併後將以最新來信 <b>' + primary.letterCode + '</b> 為主，回信檔名：<code>' + primary.letterCode + 'r.jpg</code>';
          preview.style.display = 'block';
        }

        function renderMergeOptions(fileId) {
          const sel = document.getElementById('sel_' + fileId);
          const box = document.getElementById('merge_box_' + fileId);
          if (!sel || !box) return;

          if (!sel.value) {
            box.style.display = 'none';
            box.innerHTML = '';
            return;
          }

          const parts = sel.value.split('|');
          const letterCode = parts[1];
          const siblings = SIBLINGS_MAP[letterCode] || [];

          if (siblings.length === 0) {
            box.style.display = 'none';
            box.innerHTML = '';
            return;
          }

          let html = '<div class="merge-panel-title">🔗 此孩子還有其他未歸檔來信，是否合併回覆一併歸檔？</div>';
          siblings.forEach(s => {
            const checkedAttr = s.preChecked ? 'checked' : '';
            const preTag = s.preChecked ? ' <span style="color:#2e6c2f;font-weight:700;">(依備註預勾選)</span>' : '';
            html += '<label class="merge-item">' +
              '<input type="checkbox" class="merge-chk-' + fileId + '" value="' + s.rowNum + '|' + s.letterCode + '" ' + checkedAttr + ' onchange="updateMergePrimaryPreview(\\'' + fileId + '\\')">' +
              '<span><b>' + s.letterCode + '</b>（' + (s.weekLabel || '') + '・' + (s.topicLabel || '') + '）' + preTag + '</span>' +
            '</label>';
          });
          html += '<div id="merge_preview_' + fileId + '" style="display:none; margin-top:6px; padding-top:6px; border-top:1px dashed #e1cfa6; font-size:12px; color:#2e6c2f;"></div>';
          box.innerHTML = html;
          box.style.display = 'block';
          updateMergePrimaryPreview(fileId);
        }

        document.addEventListener('DOMContentLoaded', function() {
          document.querySelectorAll('.assignment-select').forEach(sel => {
            if (sel.value) renderMergeOptions(sel.getAttribute('data-fileid'));
          });
        });

        function submitAllAssignments() {
          const selects = document.querySelectorAll('.assignment-select');
          const assignments = [];
          let hasUnselected = false;

          selects.forEach(sel => {
            if (!sel.value) {
              hasUnselected = true;
            } else {
              const fileId = sel.getAttribute('data-fileid');
              const parts = sel.value.split('|');
              const mergedList = [];
              document.querySelectorAll('.merge-chk-' + fileId + ':checked').forEach(chk => {
                const mParts = chk.value.split('|');
                mergedList.push({ rowNum: mParts[0], letterCode: mParts[1] });
              });

              assignments.push({
                fileId: fileId,
                rowNum: parts[0],
                letterCode: parts[1],
                mergedTargets: mergedList
              });
            }
          });

          if (hasUnselected) {
            alert("⚠️ 還有檔案尚未選擇歸檔對象！\\n請確認每一張卡片的下拉選單都已經選好對象。");
            return;
          }

          if (assignments.length === 0) return;

          document.getElementById('bulkSubmitBtn').disabled = true;
          document.getElementById('bulkSubmitBtn').innerText = "⏳ 處理中，請稍候...";
          document.getElementById('loadingOverlay').classList.add('show');

          google.script.run
            .withSuccessHandler(function(res) {
              if (res.success) {
                 document.getElementById('loadingOverlay').classList.remove('show');
                 document.getElementById('celebrationOverlay').querySelector('.celeb-text').innerText = "完美！全部手動歸檔成功！";
                 document.getElementById('celebrationOverlay').classList.add('show');
                 setTimeout(() => { google.script.host.close(); }, 2200);
              } else {
                 alert("歸檔發生錯誤：" + res.error);
                 document.getElementById('bulkSubmitBtn').disabled = false;
                 document.getElementById('bulkSubmitBtn').innerText = "🚀 一鍵確認所有歸檔";
                 document.getElementById('loadingOverlay').classList.remove('show');
              }
            })
            .withFailureHandler(function(err) {
               alert("系統執行失敗：" + err.message);
               document.getElementById('bulkSubmitBtn').disabled = false;
               document.getElementById('bulkSubmitBtn').innerText = "🚀 一鍵確認所有歸檔";
               document.getElementById('loadingOverlay').classList.remove('show');
            })
            .processBulkManualAssignments(assignments);
        }
      </script> 
    `; 
  }

  fullHtml += `</body></html>`;
 
  const htmlOutput = HtmlService.createHtmlOutput(fullHtml).setWidth(720).setHeight(650); 
  SpreadsheetApp.getUi().showModalDialog(htmlOutput, '🔍 掃描回信 OCR 互動歸檔系統'); 
}

function collectImagesFromFolderAndSubfolders_(parentFolder, resultList) { 
  function traverse(folder, path) { 
    const currentPath = path ? path + "/" + folder.getName() : folder.getName(); 
    const files = folder.getFiles(); 
    while (files.hasNext()) { 
      const file = files.next(); 
      const fileName = file.getName();
      const mime = file.getMimeType();
      
      if (mime.startsWith('image/') || /\.(jpg|jpeg|png)$/i.test(fileName)) { 
        resultList.push({ file: file, folderPath: currentPath, fileUrl: file.getUrl() }); 
      }
    } 
    const subFolders = folder.getFolders(); 
    while (subFolders.hasNext()) { 
      traverse(subFolders.next(), currentPath); 
    } 
  } 
  traverse(parentFolder, ""); 
} 
 
function getSubFolderByName_(parentFolder, targetFolderName) { 
  const folders = parentFolder.getFoldersByName(targetFolderName); 
  return folders.hasNext() ? folders.next() : null; 
} 
 
function extractTextFromImageByDriveOCR_(fileId) { 
  let tempDocId = null; 
  try { 
    const imageFile = DriveApp.getFileById(fileId); 
    const blob = imageFile.getBlob(); 
    const resource = { name: 'TEMP_OCR_DOC_' + fileId, mimeType: 'application/vnd.google-apps.document' }; 
    let tempDoc = Drive.Files.create(resource, blob, { supportsAllDrives: true }); 
    tempDocId = tempDoc.id; 
    Utilities.sleep(1200); 
 
    let text = ""; 
    try { text = Drive.Files.export(tempDocId, 'text/plain'); } catch (e) { 
      const resp = UrlFetchApp.fetch(`https://www.googleapis.com/drive/v3/files/${tempDocId}/export?mimeType=text/plain`, { 
        headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true 
      }); 
      if (resp.getResponseCode() === 200) text = resp.getContentText('UTF-8'); 
    } 
 
    try { Drive.Files.remove(tempDocId); } catch (e) { try { DriveApp.getFileById(tempDocId).setTrashed(true); } catch (ex) {} } 
 
    const cleanText = text.replace(/^\uFEFF/, ''); 
    const noZhuyinText = cleanText.replace(/[\u3105-\u3129\u02ca\u02c7\u02cb\u02d9]/g, ''); 
    return { success: true, text: noZhuyinText }; 
  } catch (err) { 
    if (tempDocId) { try { Drive.Files.remove(tempDocId); } catch (e) {} } 
    return { success: false, error: err.message }; 
  } 
} 

function parseLetterCodeOrder_(letterCode) {
  const code = letterCode ? letterCode.toString().trim() : '';
  const lastNumMatch = code.match(/(\d+)\s*$/);
  const lastNum = lastNumMatch ? parseInt(lastNumMatch[1], 10) : -1;
  const semMatch = code.match(/^(\d+)/);
  const semester = semMatch ? parseInt(semMatch[1], 10) : -1;
  const weekMatch = code.match(/\[(\d+)\]/);
  const week = weekMatch ? parseInt(weekMatch[1], 10) : -1;
  return { lastNum: lastNum, semester: semester, week: week };
}

function compareLettersNewestFirst_(a, b) {
  const pa = parseLetterCodeOrder_(a.letterCode);
  const pb = parseLetterCodeOrder_(b.letterCode);
  if (pb.lastNum !== pa.lastNum) return pb.lastNum - pa.lastNum;
  if (pb.semester !== pa.semester) return pb.semester - pa.semester;
  if (pb.week !== pa.week) return pb.week - pa.week;
  return Number(b.rowNum) - Number(a.rowNum);
}

function processBulkManualAssignments(assignments) { 
  try { 
    const ss = SpreadsheetApp.getActiveSpreadsheet(); 
    const sheet = ss.getSheetByName(SHEET_NAME); 
    const targetRootFolder = DriveApp.getFolderById(TARGET_ROOT_FOLDER_ID); 
    const scanBaseFolder = DriveApp.getFolderById(SCAN_REPLY_FOLDER_ID); 
    const todayStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "MM/dd"); 
    
    const allSourceFiles = []; 
    collectImagesFromFolderAndSubfolders_(scanBaseFolder, allSourceFiles); 
      
    for (let i = 0; i < assignments.length; i++) {
      const { fileId, rowNum, letterCode, mergedTargets } = assignments[i];
      const mergedList = Array.isArray(mergedTargets) ? mergedTargets : [];

      // 彙整此回信涵蓋的所有信件，若有合併則以最新寄出（尾碼數字最大）者為主信
      const groupMap = new Map();
      groupMap.set(letterCode, { rowNum: Number(rowNum), letterCode: letterCode });
      mergedList.forEach(m => {
        if (m && m.letterCode && !groupMap.has(m.letterCode)) {
          groupMap.set(m.letterCode, { rowNum: Number(m.rowNum), letterCode: m.letterCode });
        }
      });
      const allGroupLetters = Array.from(groupMap.values());
      if (allGroupLetters.length > 1) {
        allGroupLetters.sort(compareLettersNewestFirst_);
      }

      const primaryLetter = allGroupLetters[0];
      const otherLetters = allGroupLetters.slice(1);
      const primaryCode = primaryLetter.letterCode;
      const primaryRowNum = primaryLetter.rowNum;
      
      const idMatch = primaryCode.match(/\((\d+)\)/); 
      if (!idMatch) return { success: false, error: `無法從編號 ${primaryCode} 中擷取數字` }; 
        
      const targetSubFolderName = `(${idMatch[1]})`; 
      const subFolders = targetRootFolder.getFoldersByName(targetSubFolderName); 
      if (!subFolders.hasNext()) return { success: false, error: `找不到目標個人資料夾：${targetSubFolderName}` }; 
      const targetFolder = subFolders.next(); 
   
      // 1. 移動 OCR 回信本體（以最新一封編號 + r 命名）
      const file = DriveApp.getFileById(fileId); 
      file.setName(`${primaryCode}r.jpg`); 
      file.moveTo(targetFolder); 

      // 2. 收集要一併歸檔的原信編號（主信 + 被合併的信件）
      const codesToMove = allGroupLetters.map(item => item.letterCode);
   
      for (const item of allSourceFiles) { 
        const srcFile = item.file; 
        if (srcFile.getId() === fileId) continue;
        const baseName = srcFile.getName().replace(/\.[^/.]+$/, "").trim(); 
        if (baseName.endsWith('r')) continue;

        const shouldMove = codesToMove.some(code => baseName === code || baseName.includes(code));
        if (shouldMove) { 
          try { srcFile.moveTo(targetFolder); } catch(err) {} 
        } 
      } 
   
      // 3. 更新主信列 (I欄打勾、J欄日期、若有合併則更新L欄備註)
      sheet.getRange(primaryRowNum, I_COLUMN).setValue(true); 
      sheet.getRange(primaryRowNum, WATCHED_COLUMN).setValue(todayStr); 

      if (otherLetters.length > 0) {
        const mergedCodesStr = otherLetters.map(m => m.letterCode).join('、');
        sheet.getRange(primaryRowNum, NOTE_COLUMN).setValue(`合併${mergedCodesStr}`);

        // 4. 更新被合併列 (I欄打勾、J欄同一天日期、L欄寫入「併入{主信編號}回覆」)
        otherLetters.forEach(m => {
          sheet.getRange(Number(m.rowNum), I_COLUMN).setValue(true);
          sheet.getRange(Number(m.rowNum), WATCHED_COLUMN).setValue(todayStr);
          sheet.getRange(Number(m.rowNum), NOTE_COLUMN).setValue(`併入${primaryCode}回覆`);
        });
      }
    }
    
    try {
      cleanUpEmptyDeadlineFolders_();
    } catch(e) {}

    return { success: true }; 
  } catch (e) { 
    return { success: false, error: e.toString() }; 
  } 
}

// ==========================================
// 8-1. OCR 歸檔輔助函式 (關鍵字拆解、原信過濾、志工資料夾精準篩選)
// ==========================================

function buildTargetKeywords_(letterCode, senderName, studentId) {
  const keywords = [];
  const added = new Set();

  function addKw(text, type) {
    const clean = text ? text.toString().replace(/[^\u4e00-\u9fa5a-zA-Z0-9]/g, '') : '';
    if (clean && !added.has(clean)) {
      added.add(clean);
      keywords.push({ text: clean, type: type });
    }
  }

  const cleanName = senderName ? senderName.toString().replace(/[^\u4e00-\u9fa5a-zA-Z0-9]/g, '') : '';
  if (cleanName) {
    addKw(cleanName, '全名');
    if (cleanName.length >= 2) {
      addKw(cleanName.slice(1), '名字');
      const lastChar = cleanName.slice(-1);
      addKw(lastChar + lastChar, '疊字暱稱');
    }
  }

  if (studentId) {
    addKw(studentId, '學號');
  }

  return keywords;
}

function findMatchingLetterCode_(baseName, registeredCodesMap) {
  // 嚴格比對「學年學期[周次]-(學生編號)-議題次數」格式，其餘一律視為需處理的信件檔案
  if (STRICT_LETTER_CODE_REGEX.test(baseName) && registeredCodesMap.has(baseName)) {
    return baseName;
  }

  return null;
}

function detectPartnerFromPath_(parentFolderPath, allPartnerNames) {
  if (!parentFolderPath || !allPartnerNames || allPartnerNames.length === 0) return null;
  const segments = parentFolderPath.split('/').map(s => s.trim()).filter(Boolean);

  for (const partner of allPartnerNames) {
    if (segments.some(seg => seg === partner || seg === `${partner}-已回信`)) {
      return partner;
    }
  }

  for (const partner of allPartnerNames) {
    if (segments.some(seg => seg.includes(partner))) {
      return partner;
    }
  }

  return null;
}

function findAllMatchesWithPartnerFolder_(detectedPartner, superCleanOcrText, scopedPendingList) {
  const matches = [];
  const matchedCodes = new Set();

  if (detectedPartner) {
    if (superCleanOcrText) {
      for (const p of scopedPendingList) {
        for (const kw of p.targetKeywords) {
          if (superCleanOcrText.includes(kw.text)) {
            matches.push({
              item: p,
              matchedBy: `${detectedPartner}資料夾・${kw.type}「${kw.text}」`
            });
            matchedCodes.add(p.letterCode);
            break;
          }
        }
      }
    }

    if (matches.length === 0 && scopedPendingList.length === 1) {
      const onlyStudent = scopedPendingList[0];
      matches.push({
        item: onlyStudent,
        matchedBy: `${detectedPartner}資料夾・唯一待回信`
      });
      matchedCodes.add(onlyStudent.letterCode);
    }

    return matches;
  }

  if (superCleanOcrText) {
    for (const p of scopedPendingList) {
      if (matchedCodes.has(p.letterCode)) continue;
      for (const kw of p.targetKeywords) {
        if (kw.text.length >= 2 && superCleanOcrText.includes(kw.text)) {
          matches.push({
            item: p,
            matchedBy: `全校比對・${kw.type}「${kw.text}」`
          });
          matchedCodes.add(p.letterCode);
          break;
        }
      }
    }
  }

  return matches;
}
 
// ========================================== 
// 9. 外部名冊查詢 (支援班級篩選、同音/注音模糊搜尋與 M3 搬磚動畫視窗) 
// ========================================== 

function fetchStudentInfoFromExternalSheet() { 
  const ss = SpreadsheetApp.getActiveSpreadsheet(); 
  const listSheet = ss.getSheetByName(SHEET_NAME);  
  const ui = SpreadsheetApp.getUi(); 
   
  if (!listSheet) { 
    ui.alert(`錯誤：找不到名為 "${SHEET_NAME}" 的工作表。`); 
    return; 
  } 

  const targetFolderId = '1TA9Nnrbq7VEy_foz4wjJHaFGUUnTNDkl'; 
  let targetFileId = null; 
   
  try { 
    const folder = DriveApp.getFolderById(targetFolderId); 
    const sheetsFiles = folder.getFilesByType(MimeType.GOOGLE_SHEETS); 
     
    if (sheetsFiles.hasNext()) { 
      targetFileId = sheetsFiles.next().getId(); 
    } else { 
      const excelFiles = folder.getFilesByType('application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'); 
      if (excelFiles.hasNext()) { 
        ui.alert("⚠️ 錯誤：資料夾內只有 Excel (.xlsx) 檔案。請先將其存為 Google 試算表格式！"); 
      } else { 
        ui.alert("⚠️ 錯誤：在指定的資料夾中找不到任何學生名冊的試算表檔案！"); 
      } 
      return; 
    } 
  } catch(e) { 
    ui.alert("⚠️ 讀取資料夾失敗，請確認權限：" + e.message); 
    return; 
  } 

  ss.toast("正在讀取外部學生名冊與建立讀音索引，請稍候...", "系統提示", 5); 

  const extSheet = SpreadsheetApp.openById(targetFileId).getSheets()[0];  
  const extData = extSheet.getDataRange().getDisplayValues(); 
  if (extData.length === 0) { 
    ui.alert("外部名冊是空的！"); 
    return; 
  } 
   
  let headerRowIdx = -1; 
  let nameColIdx = -1, classColIdx = -1, idColIdx = -1; 
   
  for (let r = 0; r < Math.min(5, extData.length); r++) { 
    for (let c = 0; c < extData[r].length; c++) { 
      const val = extData[r][c].toString().trim(); 
      if (val === '姓名' || val === '名字' || val === '學生') nameColIdx = c; 
      if (val === '班級' || val === '班' || val.includes('年班')) classColIdx = c; 
      if (val === '學號') idColIdx = c; 
    } 
    if (nameColIdx !== -1 && (classColIdx !== -1 || idColIdx !== -1)) { 
      headerRowIdx = r; 
      break; 
    } 
  } 
   
  if (headerRowIdx === -1 || nameColIdx === -1) { 
    ui.alert("⚠️ 錯誤：在外部名冊中找不到標題欄位。"); 
    return; 
  } 

  const rosterList = [];
  for (let r = headerRowIdx + 1; r < extData.length; r++) { 
    const name = extData[r][nameColIdx] ? extData[r][nameColIdx].toString().trim() : ""; 
    if (name) { 
      const clsRaw = classColIdx !== -1 ? extData[r][classColIdx] : ""; 
      const idRaw = idColIdx !== -1 ? extData[r][idColIdx] : ""; 
      const formattedCls = formatClassString_(clsRaw);
      const phonetic = getPhoneticTokens_(name);

      rosterList.push({
        realName: name,
        cls: formattedCls,
        id: idRaw.toString().trim(),
        exactSyllables: phonetic.exact,
        fuzzySyllables: phonetic.fuzzy
      });
    } 
  } 

  const lastRow = listSheet.getLastRow(); 
  if (lastRow < 3) return; 

  const dataRange = listSheet.getRange(3, 1, lastRow - 2, 6); 
  const values = dataRange.getValues(); 
   
  let autoUpdatedCount = 0; 
  const conflicts = [];  
   
  for (let i = 0; i < values.length; i++) { 
    const rowNum = i + 3; 
    const aVal = values[i][0].toString().trim();  
    const dVal = values[i][3].toString().trim();  
    const eVal = values[i][4].toString().trim();  
    const sender = values[i][5].toString().trim();  

    if (aVal === "" && dVal === "" && (sender !== "" || eVal !== "")) { 
      const inputCls = formatClassString_(eVal);
      const classRoster = inputCls ? rosterList.filter(s => s.cls === inputCls) : [];
      const searchPool = classRoster.length > 0 ? classRoster : rosterList;

      let textMatches = [];
      if (sender !== "") {
        textMatches = matchByText_(sender, searchPool);
        if (textMatches.length === 0 && classRoster.length > 0) {
          textMatches = matchByText_(sender, rosterList);
        }
      }

      if (textMatches.length === 1) {
        values[i][3] = textMatches[0].id; 
        values[i][4] = textMatches[0].cls; 
        values[i][5] = textMatches[0].realName;  
        autoUpdatedCount++; 
        continue;
      } else if (textMatches.length > 1) {
        const uniqueNames = Array.from(new Set(textMatches.map(m => m.realName))).join(', ');
        conflicts.push({
          rowNum: rowNum,
          name: sender,
          inputCls: inputCls,
          reasonTitle: "字面符合多筆資料，請確認正確人選：",
          matchedNames: uniqueNames,
          options: textMatches.map(m => ({
            id: m.id,
            cls: m.cls,
            realName: m.realName,
            matchTag: "字面相符",
            isRecommended: false
          }))
        });
        continue;
      }

      let candidateOptions = [];
      let reasonTitle = "";

      if (sender !== "") {
        const senderPhonetic = getPhoneticTokens_(sender);

        if (classRoster.length > 0) {
          const classPhoneticMatches = matchByPhonetic_(senderPhonetic, classRoster, true);

          if (classPhoneticMatches.length > 0) {
            reasonTitle = `班級 ${inputCls} 內找到讀音相符人選：`;
            candidateOptions = classPhoneticMatches.map((m, idx) => ({
              id: m.student.id,
              cls: m.student.cls,
              realName: m.student.realName,
              matchTag: m.tag,
              isRecommended: (classPhoneticMatches.length === 1 && idx === 0)
            }));

            const matchedIds = new Set(classPhoneticMatches.map(m => m.student.id + m.student.realName));
            classRoster.forEach(s => {
              if (!matchedIds.has(s.id + s.realName)) {
                candidateOptions.push({
                  id: s.id,
                  cls: s.cls,
                  realName: s.realName,
                  matchTag: `同班級 (${inputCls})`,
                  isRecommended: false
                });
              }
            });
          } else {
            const schoolPhoneticMatches = senderPhonetic.exact.length >= 2 
              ? matchByPhonetic_(senderPhonetic, rosterList, false) 
              : [];

            reasonTitle = `班級 ${inputCls} 內無同音字，已列出同班名單與全校同音人選：`;
            const addedKeys = new Set();

            schoolPhoneticMatches.forEach(m => {
              const key = m.student.id + m.student.realName;
              if (!addedKeys.has(key)) {
                addedKeys.add(key);
                candidateOptions.push({
                  id: m.student.id,
                  cls: m.student.cls,
                  realName: m.student.realName,
                  matchTag: `全校${m.tag}`,
                  isRecommended: false
                });
              }
            });

            classRoster.forEach(s => {
              const key = s.id + s.realName;
              if (!addedKeys.has(key)) {
                addedKeys.add(key);
                candidateOptions.push({
                  id: s.id,
                  cls: s.cls,
                  realName: s.realName,
                  matchTag: `同班級 (${inputCls})`,
                  isRecommended: false
                });
              }
            });
          }
        } else {
          const schoolPhoneticMatches = matchByPhonetic_(senderPhonetic, rosterList, false);
          if (schoolPhoneticMatches.length > 0) {
            reasonTitle = "找不到完全相同的字，已篩選出全校讀音相符人選：";
            candidateOptions = schoolPhoneticMatches.map((m, idx) => ({
              id: m.student.id,
              cls: m.student.cls,
              realName: m.student.realName,
              matchTag: m.tag,
              isRecommended: (schoolPhoneticMatches.length === 1 && idx === 0)
            }));
          }
        }
      } else if (classRoster.length > 0) {
        reasonTitle = `已依班級 ${inputCls} 篩選出全班名單：`;
        candidateOptions = classRoster.map(s => ({
          id: s.id,
          cls: s.cls,
          realName: s.realName,
          matchTag: `同班級 (${inputCls})`,
          isRecommended: false
        }));
      }

      if (candidateOptions.length > 0) {
        const previewNames = candidateOptions.slice(0, 5).map(o => o.realName).join(', ') + (candidateOptions.length > 5 ? '...' : '');
        conflicts.push({
          rowNum: rowNum,
          name: sender || "(未填姓名)",
          inputCls: inputCls,
          reasonTitle: reasonTitle,
          matchedNames: previewNames,
          options: candidateOptions
        });
      }
    } 
  } 
   
  if (autoUpdatedCount > 0) { 
    const defValues = values.map(row => [row[3], row[4], row[5]]); 
    listSheet.getRange(3, 4, lastRow - 2, 3).setValues(defValues); 
  } 

  if (conflicts.length > 0) { 
    let html = ` 
      <!DOCTYPE html><html><head><base target="_top"> 
      <link href="https://fonts.googleapis.com/css2?family=Noto+Sans+TC:wght@400;500;700&display=swap" rel="stylesheet"> 
      <style> 
        :root { --md-sys-color-primary: #edc673; --md-sys-color-on-primary: #3d2f00; --md-sys-color-surface: #fffdf7; --md-sys-color-surface-container: #f6f0e4; --md-sys-color-on-surface: #1d1b16; --md-sys-color-outline: #7a7667; } 
        body { font-family: 'Noto Sans TC', sans-serif; background: var(--md-sys-color-surface); color: var(--md-sys-color-on-surface); padding: 16px; margin: 0; } 
        .title-text { color: #ba1a1a; font-weight: 700; margin-top: 0; font-size: 16px; display: flex; align-items: center; gap: 8px; margin-bottom: 12px; } 
        .card { background: var(--md-sys-color-surface-container); border-radius: 12px; padding: 16px; margin-bottom: 16px; border: 1px solid #eadecb; } 
        .card-title { font-size: 15px; font-weight: 700; color: #a3751a; margin-bottom: 4px; } 
        .card-subtitle { font-size: 12.5px; color: #5c584c; margin-bottom: 10px; line-height: 1.4; } 
        .badge { display: inline-block; background: #ffdf91; color: #251a00; font-size: 11.5px; padding: 2px 8px; border-radius: 10px; margin-left: 6px; font-weight: 700; }
        select { width: 100%; padding: 11px; border-radius: 8px; border: 1px solid var(--md-sys-color-outline); font-family: inherit; font-size: 13.5px; background: var(--md-sys-color-surface); outline: none; } 
        .btn { width: 100%; padding: 12px; border-radius: 20px; font-weight: 700; background: var(--md-sys-color-primary); color: var(--md-sys-color-on-primary); border: none; cursor: pointer; font-size: 15px; transition: 0.2s; margin-top: 8px; display: flex; justify-content: center; align-items: center; gap: 8px;} 
        .btn:hover { background: #dcb35f; } 
        .btn:disabled { opacity: 0.6; cursor: not-allowed; } 
        .loading-overlay { position: fixed; top: 0; left: 0; right: 0; bottom: 0; background: rgba(255, 253, 247, 0.95); backdrop-filter: blur(4px); z-index: 100; display: flex; flex-direction: column; align-items: center; justify-content: center; opacity: 0; pointer-events: none; transition: opacity 0.3s ease; } 
        .loading-overlay.show { opacity: 1; pointer-events: auto; } 
        .mascot-jump { font-size: 60px; margin-bottom: 16px; animation: jump 0.6s infinite alternate cubic-bezier(0.4, 0, 0.2, 1); } 
        .celeb-text { font-size: 20px; font-weight: 700; color: #a3751a; } 
        .celeb-subtext { font-size: 14px; color: var(--md-sys-color-outline); margin-top: 8px; } 
        @keyframes jump { 0% { transform: translateY(0) scale(1.05, 0.95); } 100% { transform: translateY(-30px) scale(0.95, 1.05); } } 
        @keyframes popIn { 0% { transform: scale(0.5); opacity: 0; } 100% { transform: scale(1); opacity: 1; } } 
      </style></head><body> 
      <div class="title-text"><span>🔍</span> 發現需要手動確認或同音篩選的資料：</div> 
      <form id="conflictForm"> 
    `; 
     
    conflicts.forEach(c => { 
      const clsBadge = c.inputCls ? `<span class="badge">班級：${c.inputCls}</span>` : '';
      html += ` 
        <div class="card"> 
          <div class="card-title">第 ${c.rowNum} 列：輸入「${c.name}」${clsBadge}</div> 
          <div class="card-subtitle">💡 ${c.reasonTitle}<br>（候選預覽：${c.matchedNames}）</div> 
          <select name="row_${c.rowNum}"> 
            <option value="">-- 請下拉選擇正確的學生 --</option> 
      `; 
      c.options.forEach(opt => { 
        const selectedAttr = opt.isRecommended ? 'selected' : '';
        const starPrefix = opt.isRecommended ? '⭐ ' : '';
        html += `<option value="${opt.id}|${opt.cls}|${opt.realName}" ${selectedAttr}>${starPrefix}【${opt.realName}】 班級：${opt.cls} ｜ 學號：${opt.id}（${opt.matchTag}）</option>`; 
      }); 
      html += `</select></div>`; 
    }); 

    html += ` 
        <button type="button" id="submitBtn" class="btn" onclick="submitForm()">確認送出並接續全自動處理</button> 
        </form> 
         
        <div class="loading-overlay" id="loadingOverlay">
          <div class="mascot-jump" id="mascotIcon">🐨</div>
          <div class="celeb-text" id="loadingTitle">邦邦搬磚中...</div>
          <div class="celeb-subtext" id="loadingSub">正在為您寫入資料與建立專屬目錄</div>
        </div>

        <script> 
          function submitForm() { 
            var formData = new FormData(document.getElementById('conflictForm')); 
            var results = []; 
            for (var pair of formData.entries()) { 
              if (pair[1]) { 
                var parts = pair[1].split('|'); 
                results.push({ rowNum: parseInt(pair[0].replace('row_', '')), id: parts[0], cls: parts[1], realName: parts[2] }); 
              } 
            } 
            if (results.length === 0) { 
               alert("您尚未選擇任何資料！"); return; 
            } 

            document.getElementById('loadingOverlay').classList.add('show');
             
            google.script.run 
              .withSuccessHandler(function() { 
                const icon = document.getElementById('mascotIcon');
                icon.style.animation = 'none';
                icon.innerText = '✨✅✨';
                icon.style.animation = 'popIn 0.5s cubic-bezier(0.175, 0.885, 0.32, 1.275) forwards';
                 
                document.getElementById('loadingTitle').innerText = '太棒了！處理完成';
                document.getElementById('loadingTitle').style.color = '#2e6c2f';
                document.getElementById('loadingSub').innerText = '視窗即將自動關閉...';
                 
                setTimeout(function() { google.script.host.close(); }, 1800); 
              }) 
              .withFailureHandler(function(err) { 
                alert("錯誤：" + err.message); 
                document.getElementById('loadingOverlay').classList.remove('show'); 
              }) 
              .applyResolvedDuplicates(results); 
          } 
        </script> 
      </body></html> 
    `; 

    const htmlOutput = HtmlService.createHtmlOutput(html).setWidth(460).setHeight(520); 
    ui.showModalDialog(htmlOutput, '🔍 學生配對與同音篩選確認系統'); 
     
    if (autoUpdatedCount > 0) ss.toast(`已先自動填入 ${autoUpdatedCount} 筆無重複的資料。`, "進度報告"); 

  } else { 
    if (autoUpdatedCount > 0) { 
      ss.toast(`✅ 成功配對 ${autoUpdatedCount} 筆資料，準備開始全自動處理...`, "第一階段完成", 5); 
      SpreadsheetApp.flush();  
      generateStableIDsToStats();  
    } else { 
      ui.alert(`ℹ️ 執行完畢：沒有找到需要更新的資料。\n(原因可能是：沒有待查詢的列，或是依姓名、讀音與班級篩選後仍找不到相符學生)`); 
    } 
  } 
} 

// ========================================== 
// 9-1. 姓名與同音／注音模糊比對輔助引擎 
// ========================================== 

function matchByText_(sender, pool) {
  const results = [];
  for (const s of pool) {
    let isMatch = false;
    if (sender.length >= 2) {
      isMatch = s.realName.includes(sender) || sender.includes(s.realName);
    } else {
      isMatch = (s.realName === sender);
    }
    if (isMatch) results.push(s);
  }
  return results;
}

function matchByPhonetic_(senderPhonetic, pool, hasClassFilter) {
  const qExact = senderPhonetic.exact;
  const qFuzzy = senderPhonetic.fuzzy;
  if (qExact.length === 0) return [];
  if (!hasClassFilter && qExact.length < 2) return [];

  const scoredMatches = [];

  for (const s of pool) {
    if (containsContiguous_(s.exactSyllables, qExact)) {
      scoredMatches.push({
        student: s,
        score: 100 + qExact.length,
        tag: hasClassFilter ? '同班＋同音' : '同音符合'
      });
      continue;
    }

    if (containsContiguous_(s.fuzzySyllables, qFuzzy)) {
      scoredMatches.push({
        student: s,
        score: 80 + qFuzzy.length,
        tag: hasClassFilter ? '同班＋近音' : '近音符合'
      });
      continue;
    }

    const matchedCount = countMatchedSyllables_(s.fuzzySyllables, qFuzzy);
    const minRequired = hasClassFilter ? 1 : 2;
    if (matchedCount >= minRequired && matchedCount >= Math.ceil(qFuzzy.length * 0.6)) {
      scoredMatches.push({
        student: s,
        score: 50 + matchedCount,
        tag: hasClassFilter ? '同班＋部分讀音' : '部分讀音符合'
      });
    }
  }

  scoredMatches.sort((a, b) => b.score - a.score);
  return scoredMatches;
}

function containsContiguous_(targetArr, queryArr) {
  if (queryArr.length === 0 || targetArr.length < queryArr.length) return false;
  for (let i = 0; i <= targetArr.length - queryArr.length; i++) {
    let allMatch = true;
    for (let j = 0; j < queryArr.length; j++) {
      if (targetArr[i + j] !== queryArr[j]) {
        allMatch = false;
        break;
      }
    }
    if (allMatch) return true;
  }
  return false;
}

function countMatchedSyllables_(targetArr, queryArr) {
  const targetCopy = [...targetArr];
  let count = 0;
  for (const q of queryArr) {
    const idx = targetCopy.indexOf(q);
    if (idx !== -1) {
      count++;
      targetCopy.splice(idx, 1);
    }
  }
  return count;
}

let PINYIN_COLLATOR_ = null;
let SORTED_PINYIN_BOUNDARIES_ = null;

function getPhoneticTokens_(inputStr) {
  const exact = [];
  const fuzzy = [];
  if (!inputStr) return { exact, fuzzy };

  const tokenRegex = /([\u4e00-\u9fa5])|([\u3105-\u3129]+[\u02ca\u02c7\u02cb\u02d9]?)/g;
  let match;

  while ((match = tokenRegex.exec(inputStr)) !== null) {
    let syllable = "";
    if (match[1]) {
      syllable = hanziToPinyin_(match[1]);
    } else if (match[2]) {
      syllable = zhuyinToPinyin_(match[2]);
    }

    if (syllable) {
      exact.push(syllable);
      fuzzy.push(toFuzzyPinyin_(syllable));
    }
  }

  return { exact, fuzzy };
}

function toFuzzyPinyin_(syl) {
  return syl
    .replace(/^zh/, 'z')
    .replace(/^ch/, 'c')
    .replace(/^sh/, 's')
    .replace(/eng$/, 'en')
    .replace(/ing$/, 'in');
}

function zhuyinToPinyin_(zhuyinStr) {
  const clean = zhuyinStr.replace(/[\u02ca\u02c7\u02cb\u02d9]/g, '');
  const map = {
    'ㄅ':'bo','ㄆ':'po','ㄇ':'mo','ㄈ':'fo','ㄉ':'de','ㄊ':'te','ㄋ':'ne','ㄌ':'le',
    'ㄍ':'ge','ㄎ':'ke','ㄏ':'he','ㄐ':'ji','ㄑ':'qi','ㄒ':'xi',
    'ㄓ':'zhi','ㄔ':'chi','ㄕ':'shi','ㄖ':'ri','ㄗ':'zi','ㄘ':'ci','ㄙ':'si',
    'ㄧ':'yi','ㄨ':'wu','ㄩ':'yu','ㄚ':'a','ㄛ':'o','ㄜ':'e','ㄝ':'e',
    'ㄞ':'ai','ㄟ':'ei','ㄠ':'ao','ㄡ':'ou','ㄢ':'an','ㄣ':'en','ㄤ':'ang','ㄥ':'eng','ㄦ':'er'
  };
  if (map[clean]) return map[clean];

  const initials = {
    'ㄅ':'b','ㄆ':'p','ㄇ':'m','ㄈ':'f','ㄉ':'d','ㄊ':'t','ㄋ':'n','ㄌ':'l',
    'ㄍ':'g','ㄎ':'k','ㄏ':'h','ㄐ':'j','ㄑ':'q','ㄒ':'x',
    'ㄓ':'zh','ㄔ':'ch','ㄕ':'sh','ㄖ':'r','ㄗ':'z','ㄘ':'c','ㄙ':'s'
  };
  const finals = {
    'ㄧ':'i','ㄧㄚ':'ia','ㄧㄛ':'io','ㄧㄝ':'ie','ㄧㄞ':'iai','ㄧㄠ':'iao','ㄧㄡ':'iu',
    'ㄧㄢ':'ian','ㄧㄣ':'in','ㄧㄤ':'iang','ㄧㄥ':'ing',
    'ㄨ':'u','ㄨㄚ':'ua','ㄨㄛ':'uo','ㄨㄞ':'uai','ㄨㄟ':'ui','ㄨㄢ':'uan','ㄨㄣ':'un','ㄨㄤ':'uang','ㄨㄥ':'ong',
    'ㄩ':'v','ㄩㄝ':'ue','ㄩㄢ':'uan','ㄩㄣ':'un','ㄩㄥ':'iong',
    'ㄚ':'a','ㄛ':'o','ㄜ':'e','ㄞ':'ai','ㄟ':'ei','ㄠ':'ao','ㄡ':'ou','ㄢ':'an','ㄣ':'en','ㄤ':'ang','ㄥ':'eng'
  };
  const zeroInitialFinals = {
    'ㄧㄚ':'ya','ㄧㄛ':'yo','ㄧㄝ':'ye','ㄧㄠ':'yao','ㄧㄡ':'you','ㄧㄢ':'yan','ㄧㄣ':'yin','ㄧㄤ':'yang','ㄧㄥ':'ying',
    'ㄨㄚ':'wa','ㄨㄛ':'wo','ㄨㄞ':'wai','ㄨㄟ':'wei','ㄨㄢ':'wan','ㄨㄣ':'wen','ㄨㄤ':'wang','ㄨㄥ':'weng',
    'ㄩㄝ':'yue','ㄩㄢ':'yuan','ㄩㄣ':'yun','ㄩㄥ':'yong'
  };

  if (zeroInitialFinals[clean]) return zeroInitialFinals[clean];
  const firstChar = clean.charAt(0);
  if (initials[firstChar]) {
    const rest = clean.slice(1);
    if (finals[rest]) return initials[firstChar] + finals[rest];
  }
  return '';
}

function hanziToPinyin_(char) {
  if (!PINYIN_COLLATOR_) {
    PINYIN_COLLATOR_ = new Intl.Collator('zh-u-co-pinyin', { sensitivity: 'base' });
    const rawBoundaries = [
      ['a','阿'],['ai','哎'],['an','安'],['ang','肮'],['ao','凹'],
      ['ba','八'],['bai','掰'],['ban','扳'],['bang','邦'],['bao','包'],['bei','陂'],['ben','奔'],['beng','崩'],['bi','逼'],['bian','边'],['biao','标'],['bie','憋'],['bin','宾'],['bing','冰'],['bo','玻'],['bu','逋'],
      ['ca','擦'],['cai','猜'],['can','参'],['cang','仓'],['cao','操'],['ce','册'],['cen','岑'],['ceng','噌'],['cha','叉'],['chai','拆'],['chan','搀'],['chang','昌'],['chao','抄'],['che','车'],['chen','抻'],['cheng','撑'],['chi','吃'],['chong','充'],['chou','抽'],['chu','出'],['chua','欻'],['chuai','揣'],['chuan','川'],['chuang','窗'],['chui','吹'],['chun','春'],['chuo','戳'],['ci','疵'],['cong','聪'],['cou','凑'],['cu','粗'],['cuan','蹿'],['cui','崔'],['cun','村'],['cuo','搓'],
      ['da','搭'],['dai','呆'],['dan','丹'],['dang','当'],['dao','刀'],['de','德'],['dei','得'],['deng','灯'],['di','低'],['dia','嗲'],['dian','掂'],['diao','刁'],['die','爹'],['ding','丁'],['diu','丢'],['dong','东'],['dou','兜'],['du','都'],['duan','端'],['dui','堆'],['dun','吨'],['duo','多'],
      ['e','婀'],['ei','诶'],['en','恩'],['eng','鞥'],['er','儿'],
      ['fa','发'],['fan','帆'],['fang','方'],['fei','飞'],['fen','分'],['feng','丰'],['fo','佛'],['fou','否'],['fu','夫'],
      ['ga','嘎'],['gai','该'],['gan','干'],['gang','冈'],['gao','高'],['ge','戈'],['gei','给'],['gen','根'],['geng','更'],['gong','工'],['gou','勾'],['gu','估'],['gua','瓜'],['guai','乖'],['guan','关'],['guang','光'],['gui','归'],['gun','衮'],['guo','锅'],
      ['ha','哈'],['hai','嗨'],['han','酣'],['hang','夯'],['hao','蒿'],['he','喝'],['hei','黑'],['hen','痕'],['heng','哼'],['hong','轰'],['hou','齁'],['hu','乎'],['hua','花'],['huai','怀'],['huan','欢'],['huang','荒'],['hui','灰'],['hun','昏'],['huo','豁'],
      ['ji','击'],['jia','加'],['jian','奸'],['jiang','江'],['jiao','交'],['jie','阶'],['jin','巾'],['jing','京'],['jiong','窘'],['jiu','究'],['ju','居'],['juan','捐'],['jue','撅'],['jun','军'],
      ['ka','咔'],['kai','开'],['kan','刊'],['kang','康'],['kao','尻'],['ke','苛'],['ken','肯'],['keng','坑'],['kong','空'],['kou','抠'],['ku','枯'],['kua','夸'],['kuai','块'],['kuan','宽'],['kuang','筐'],['kui','亏'],['kun','昆'],['kuo','扩'],
      ['la','拉'],['lai','来'],['lan','兰'],['lang','郎'],['lao','捞'],['le','勒'],['lei','雷'],['leng','棱'],['li','哩'],['lia','俩'],['lian','连'],['liang','良'],['liao','撩'],['lie','列'],['lin','林'],['ling','伶'],['liu','溜'],['long','龙'],['lou','搂'],['lu','撸'],['luan','孪'],['lue','掠'],['lun','抡'],['luo','罗'],['lv','驴'],
      ['ma','妈'],['mai','埋'],['man','蛮'],['mang','芒'],['mao','猫'],['me','么'],['mei','没'],['men','闷'],['meng','蒙'],['mi','咪'],['mian','眠'],['miao','苗'],['mie','咩'],['min','民'],['ming','名'],['miu','谬'],['mo','摸'],['mou','哞'],['mu','模'],
      ['na','拿'],['nai','乃'],['nan','男'],['nang','囊'],['nao','孬'],['ne','呢'],['nei','内'],['nen','嫩'],['neng','能'],['ni','妮'],['nian','拈'],['niang','娘'],['niao','鸟'],['nie','捏'],['nin','您'],['ning','宁'],['niu','妞'],['nong','农'],['nou','耨'],['nu','奴'],['nuan','暖'],['nue','虐'],['nuo','挪'],['nv','女'],
      ['o','哦'],['ou','欧'],
      ['pa','啪'],['pai','拍'],['pan','潘'],['pang','乓'],['pao','抛'],['pei','胚'],['pen','喷'],['peng','烹'],['pi','批'],['pian','偏'],['piao','飘'],['pie','撇'],['pin','拼'],['ping','乒'],['po','坡'],['pou','剖'],['pu','扑'],
      ['qi','七'],['qia','掐'],['qian','千'],['qiang','枪'],['qiao','敲'],['qie','切'],['qin','亲'],['qing','青'],['qiong','穷'],['qiu','丘'],['qu','区'],['quan','圈'],['que','缺'],['qun','群'],
      ['ran','然'],['rang','瓤'],['rao','饶'],['re','惹'],['ren','人'],['reng','扔'],['ri','日'],['rong','容'],['rou','揉'],['ru','如'],['ruan','软'],['rui','蕊'],['run','闰'],['ruo','若'],
      ['sa','撒'],['sai','腮'],['san','三'],['sang','桑'],['sao','骚'],['se','色'],['sen','森'],['seng','僧'],['sha','杀'],['shai','筛'],['shan','山'],['shang','伤'],['shao','烧'],['she','奢'],['shen','申'],['sheng','升'],['shi','尸'],['shou','收'],['shu','书'],['shua','刷'],['shuai','衰'],['shuan','拴'],['shuang','双'],['shui','谁'],['shun','吮'],['shuo','说'],['si','丝'],['song','松'],['sou','搜'],['su','苏'],['suan','酸'],['sui','虽'],['sun','孙'],['suo','唆'],
      ['ta','他'],['tai','胎'],['tan','坍'],['tang','汤'],['tao','涛'],['te','特'],['teng','疼'],['ti','梯'],['tian','天'],['tiao','挑'],['tie','贴'],['ting','厅'],['tong','通'],['tou','偷'],['tu','突'],['tuan','湍'],['tui','推'],['tun','吞'],['tuo','拖'],
      ['wa','挖'],['wai','歪'],['wan','弯'],['wang','汪'],['wei','威'],['wen','温'],['weng','翁'],['wo','窝'],['wu','乌'],
      ['xi','西'],['xia','瞎'],['xian','先'],['xiang','乡'],['xiao','消'],['xie','些'],['xin','心'],['xing','星'],['xiong','凶'],['xiu','休'],['xu','虚'],['xuan','宣'],['xue','薛'],['xun','勋'],
      ['ya','丫'],['yan','烟'],['yang','央'],['yao','腰'],['ye','噎'],['yi','一'],['yin','因'],['ying','应'],['yo','哟'],['yong','拥'],['you','优'],['yu','迂'],['yuan','冤'],['yue','约'],['yun','晕'],
      ['za','扎'],['zai','灾'],['zan','簪'],['zang','脏'],['zao','遭'],['ze','责'],['zei','贼'],['zen','怎'],['zeng','增'],['zha','渣'],['zhai','摘'],['zhan','沾'],['zhang','张'],['zhao','招'],['zhe','遮'],['zhen','真'],['zheng','争'],['zhi','之'],['zhong','中'],['zhou','周'],['zhu','朱'],['zhua','抓'],['zhuai','拽'],['zhuan','专'],['zhuang','庄'],['zhui','追'],['zhun','谆'],['zhuo','桌'],['zi','资'],['zong','宗'],['zou','邹'],['zu','租'],['zuan','钻'],['zui','嘴'],['zun','尊'],['zuo','作']
    ];
    rawBoundaries.sort((a, b) => PINYIN_COLLATOR_.compare(a[1], b[1]));
    SORTED_PINYIN_BOUNDARIES_ = rawBoundaries;
  }

  let low = 0;
  let high = SORTED_PINYIN_BOUNDARIES_.length - 1;
  let resultIdx = 0;

  while (low <= high) {
    const mid = (low + high) >> 1;
    const cmp = PINYIN_COLLATOR_.compare(char, SORTED_PINYIN_BOUNDARIES_[mid][1]);
    if (cmp >= 0) {
      resultIdx = mid;
      low = mid + 1;
    } else {
      high = mid - 1;
    }
  }
  return SORTED_PINYIN_BOUNDARIES_[resultIdx][0];
}
 
function applyResolvedDuplicates(results) { 
  const ss = SpreadsheetApp.getActiveSpreadsheet(); 
  const listSheet = ss.getSheetByName(SHEET_NAME); 
   
  results.forEach(res => { 
    listSheet.getRange(res.rowNum, 4).setValue(res.id);        
    listSheet.getRange(res.rowNum, 5).setValue(res.cls);       
    listSheet.getRange(res.rowNum, 6).setValue(res.realName);  
  }); 
   
  SpreadsheetApp.flush();  
  generateStableIDsToStats();  
  ss.toast(`✅ 成功更新 ${results.length} 筆資料，且 ID/資料夾/捷徑 皆已自動處理完畢！`, "自動化完成", 8); 
  return true;  
} 
 
function formatClassString_(classStr) { 
  if (!classStr) return ""; 
  classStr = classStr.toString().trim(); 
   
  if (/^\d{3,4}$/.test(classStr)) return classStr;  
 
  const numMap = { 
    '一': 1, '二': 2, '三': 3, '四': 4, '五': 5, '六': 6, 
    '七': 7, '八': 8, '九': 9, '十': 10, '十一': 11, '十二': 12, 
    '1': 1, '2': 2, '3': 3, '4': 4, '5': 5, '6': 6 
  }; 
   
  let grade = ""; 
  let cls = ""; 
   
  let gradeMatch = classStr.match(/([一二三四五六1-6])\s*年/); 
  if (gradeMatch) grade = numMap[gradeMatch[1]]; 
   
  let clsMatch = classStr.match(/([一二三四五六七八九十\d]+)\s*班/); 
  if (clsMatch) { 
    let c = clsMatch[1]; 
    if (numMap[c]) { 
      cls = numMap[c]; 
    } else if (c.startsWith('十') && c.length === 2) { 
      cls = 10 + (numMap[c.charAt(1)] || 0);  
    } else if (c === '十') { 
      cls = 10; 
    } else { 
      cls = parseInt(c, 10); 
    } 
  } 
 
  if (grade !== "" && cls !== "") { 
    return `${grade}${cls.toString().padStart(2, '0')}`; 
  } 
  return classStr;  
} 
 
// ========================================== 
// 10. 新信件自動分發至志工資料夾 (14天精準期限) 
// ========================================== 
 
function distributeNewLetters() { 
  const ss = SpreadsheetApp.getActiveSpreadsheet(); 
  const sheet = ss.getSheetByName(SHEET_NAME);  
  const ui = SpreadsheetApp.getUi(); 
   
  if (!sheet) { 
    ui.alert(`錯誤：找不到名為 "${SHEET_NAME}" 的工作表。`); 
    return; 
  } 
 
  const NEW_LETTERS_FOLDER_ID = '1Zb8LjVzwU0Q1AyacPi0y3X-JbdRQTcTq';  
  const PARTNER_ROOT_FOLDER_ID = '1ehxbkc5DZM25KRLza0nbdF7zrMssOTI9';  
  const STUDENT_ROOT_FOLDER_ID = '1qUH3PfWdz2dCDK2bZ3ZjTJs03Go4LUet';  
   
  let sourceFolder, partnerRootFolder, studentRootFolder; 
  try { 
    sourceFolder = DriveApp.getFolderById(NEW_LETTERS_FOLDER_ID); 
    partnerRootFolder = DriveApp.getFolderById(PARTNER_ROOT_FOLDER_ID); 
    studentRootFolder = DriveApp.getFolderById(STUDENT_ROOT_FOLDER_ID); 
  } catch (e) { 
    ui.alert("⚠️ 錯誤：無法存取雲端資料夾，請確認是否擁有權限。"); 
    return; 
  } 
 
  const today = new Date(); 
  const targetDate = new Date(today.getTime() + 14 * 24 * 60 * 60 * 1000);  
   
  const mm = Utilities.formatDate(targetDate, Session.getScriptTimeZone(), "MM"); 
  const dd = Utilities.formatDate(targetDate, Session.getScriptTimeZone(), "dd"); 
  const deadlineFolderName = `請於${mm}${dd}前回信`; 
 
  const lastRow = sheet.getLastRow(); 
  if (lastRow < 3) { 
    ui.alert("列表工作表中沒有資料！"); 
    return; 
  } 
   
  const data = sheet.getRange(3, 1, lastRow - 2, 8).getValues(); 
  const codeToPartnerMap = new Map(); 
   
  for (let i = 0; i < data.length; i++) { 
    const code = data[i][0] ? data[i][0].toString().trim() : "";  
    const partner = data[i][7] ? data[i][7].toString().trim() : "";  
    if (code && partner) { 
      codeToPartnerMap.set(code, partner); 
    } 
  } 
 
  ss.toast("正在掃描資料夾結構與檢查捷徑...", "系統提示", 5); 
   
  const studentFoldersCache = new Map(); 
  try { 
    const sFolders = studentRootFolder.getFolders(); 
    while (sFolders.hasNext()) { 
      const sf = sFolders.next(); 
      studentFoldersCache.set(sf.getName(), sf); 
    } 
  } catch(e) {} 
 
  const partnerInfoMap = new Map(); 
   
  function traversePartnerFolders(folder) { 
    const subFolders = folder.getFolders(); 
    while (subFolders.hasNext()) { 
      const child = subFolders.next(); 
      const childName = child.getName(); 
        
      if (childName.endsWith("-已回信")) { 
        const partnerName = childName.replace("-已回信", ""); 
        const shortcuts = new Set(); 
        const files = child.getFilesByType(MimeType.SHORTCUT); 
        while (files.hasNext()) { 
          try { shortcuts.add(files.next().getTargetId()); } catch(e){} 
        } 
          
        partnerInfoMap.set(partnerName, { 
          baseFolder: folder,  
          replyFolder: child,  
          shortcuts: shortcuts 
        }); 
      } else { 
        traversePartnerFolders(child);  
      } 
    } 
  } 
   
  try { 
    traversePartnerFolders(partnerRootFolder); 
  } catch (e) { 
    ui.alert("讀取志工資料夾時發生錯誤：" + e.message); 
    return; 
  } 
 
  ss.toast(`準備分發信件並建立「${deadlineFolderName}」...`, "處理中", 8); 
  const files = sourceFolder.getFiles(); 
   
  let movedCount = 0; 
  let shortcutCreatedCount = 0; 
  let notFoundCodeCount = 0; 
  let partnerFolderNotFoundCount = 0; 
 
  while (files.hasNext()) { 
    const file = files.next(); 
    const fileName = file.getName(); 
      
    let matchedCode = null; 
    let matchedPartner = null; 
    let matchedStudentIdString = null;  
      
    for (const [code, partner] of codeToPartnerMap.entries()) { 
      const idMatch = code.match(/\(\d+\)/);  
      if (fileName.includes(code) || (idMatch && fileName.includes(idMatch[0]))) { 
        matchedCode = code; 
        matchedPartner = partner; 
        matchedStudentIdString = idMatch ? idMatch[0] : null; 
        break; 
      } 
    } 
 
    if (!matchedCode || !matchedPartner) { 
      notFoundCodeCount++; 
      continue;  
    } 
 
    const pInfo = partnerInfoMap.get(matchedPartner); 
    if (!pInfo) { 
      partnerFolderNotFoundCount++; 
      continue;  
    } 
 
    if (matchedStudentIdString) { 
      const studentFolder = studentFoldersCache.get(matchedStudentIdString); 
      if (studentFolder) { 
        const sfId = studentFolder.getId(); 
        if (!pInfo.shortcuts.has(sfId)) { 
           try { 
             pInfo.replyFolder.createShortcut(sfId); 
             pInfo.shortcuts.add(sfId);  
             shortcutCreatedCount++; 
           } catch(e) {} 
        } 
      } 
    } 
 
    let deadlineFolder = null; 
    const subFolders = pInfo.baseFolder.getFoldersByName(deadlineFolderName); 
      
    if (subFolders.hasNext()) { 
      deadlineFolder = subFolders.next();  
    } else { 
      try { 
        deadlineFolder = pInfo.baseFolder.createFolder(deadlineFolderName);  
      } catch (e) { 
        continue; 
      } 
    } 
 
    try { 
      file.moveTo(deadlineFolder);  
      movedCount++; 
    } catch (e) {} 
  } 
 
  let resultMsg = `✅ 成功分發了 ${movedCount} 封信件至各志工的「${deadlineFolderName}」資料夾中！`; 
  if (shortcutCreatedCount > 0) resultMsg += `\n🔗 雙重保險觸發：自動補建了 ${shortcutCreatedCount} 個遺漏的志工捷徑。`; 
  if (notFoundCodeCount > 0) resultMsg += `\n⚠️ 有 ${notFoundCodeCount} 個檔案找不到對應的編號或志工。`; 
  if (partnerFolderNotFoundCount > 0) resultMsg += `\n⚠️ 有 ${partnerFolderNotFoundCount} 個檔案找不到對應志工的「已回信」資料夾結構。`; 
   
  ui.alert("📬 分發與檢查結果報告", resultMsg, ui.ButtonSet.OK); 
}

// ========================================== 
// 11. 清理空的期限資料夾 
// ========================================== 
function cleanUpEmptyDeadlineFolders_() {
  const PARTNER_ROOT_FOLDER_ID = '1ehxbkc5DZM25KRLza0nbdF7zrMssOTI9'; 
  let partnerRootFolder;
  try {
    partnerRootFolder = DriveApp.getFolderById(PARTNER_ROOT_FOLDER_ID);
  } catch (e) {
    return 0;
  }
  
  let deletedCount = 0;
  
  function checkAndDeleteEmpty(folder) {
    const subFolders = folder.getFolders();
    while (subFolders.hasNext()) {
      const child = subFolders.next();
      const childName = child.getName();
      
      if (childName.includes("請於") && childName.includes("前回信")) {
        const files = child.getFiles();
        const innerFolders = child.getFolders();
        
        if (!files.hasNext() && !innerFolders.hasNext()) {
          try {
            child.setTrashed(true);
            deletedCount++;
          } catch(e) {}
        }
      }
      checkAndDeleteEmpty(child);
    }
  }
  
  checkAndDeleteEmpty(partnerRootFolder);
  return deletedCount;
}

// ==========================================
// 12. 側邊欄底部浮動組合篩選器 (回信狀態 / 志工顏色 / 週次)
// ==========================================

function getListFilterOptions() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const dropdownSheet = ss.getSheetByName('下拉');
  const listSheet = ss.getSheetByName(SHEET_NAME);

  const partners = [];
  const seenPartners = new Set();

  if (dropdownSheet) {
    const dLastRow = dropdownSheet.getLastRow();
    if (dLastRow >= 2) {
      const range = dropdownSheet.getRange(2, 3, dLastRow - 1, 1);
      const values = range.getDisplayValues();
      const bgs = range.getBackgrounds();
      const fonts = range.getFontColors();

      for (let i = 0; i < values.length; i++) {
        const name = values[i][0] ? values[i][0].toString().trim() : '';
        if (name && name !== '-' && !seenPartners.has(name)) {
          seenPartners.add(name);
          partners.push({
            name: name,
            bgColor: bgs[i][0] || '#ffffff',
            fontColor: fonts[i][0] || '#1d1b16'
          });
        }
      }
    }
  }

  const weekSet = new Set();
  if (listSheet) {
    const lLastRow = listSheet.getLastRow();
    if (lLastRow >= 3) {
      const weekValues = listSheet.getRange(3, 3, lLastRow - 2, 1).getDisplayValues();
      for (let i = 0; i < weekValues.length; i++) {
        const w = weekValues[i][0] ? weekValues[i][0].toString().trim() : '';
        if (w) weekSet.add(w);
      }
    }
  }

  const weeks = Array.from(weekSet).sort((a, b) => {
    const numA = parseInt(a.replace(/\D/g, ''), 10);
    const numB = parseInt(b.replace(/\D/g, ''), 10);
    if (!isNaN(numA) && !isNaN(numB)) return numB - numA;
    return b.localeCompare(a, 'zh-Hant');
  });

  return { partners: partners, weeks: weeks };
}

function applyCombinedListFilter(statusFilter, partnerFilter, weekFilter) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) return;

  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow < 2 || lastCol < 1) return;

  let filter = sheet.getFilter();
  if (filter) {
    const fRange = filter.getRange();
    if (fRange.getRow() !== 1 || fRange.getLastRow() < lastRow || fRange.getLastColumn() < lastCol) {
      filter.remove();
      filter = null;
    }
  }
  if (!filter) {
    filter = sheet.getRange(1, 1, lastRow, lastCol).createFilter();
  }

  if (statusFilter === 'UNARCHIVED') {
    const criteria = SpreadsheetApp.newFilterCriteria().whenTextEqualTo('FALSE').build();
    filter.setColumnFilterCriteria(I_COLUMN, criteria);
  } else if (statusFilter === 'ARCHIVED') {
    const criteria = SpreadsheetApp.newFilterCriteria().whenTextEqualTo('TRUE').build();
    filter.setColumnFilterCriteria(I_COLUMN, criteria);
  } else {
    filter.removeColumnFilterCriteria(I_COLUMN);
  }

  if (partnerFilter && partnerFilter !== 'ALL') {
    const criteria = SpreadsheetApp.newFilterCriteria().whenTextEqualTo(partnerFilter).build();
    filter.setColumnFilterCriteria(8, criteria);
  } else {
    filter.removeColumnFilterCriteria(8);
  }

  if (weekFilter && weekFilter !== 'ALL') {
    const criteria = SpreadsheetApp.newFilterCriteria().whenTextEqualTo(weekFilter).build();
    filter.setColumnFilterCriteria(3, criteria);
  } else {
    filter.removeColumnFilterCriteria(3);
  }
}

function clearListSheetFilter() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) return;

  const filter = sheet.getFilter();
  if (filter) {
    if (filter.getRange().getRow() !== 1) {
      filter.remove();
      const lastRow = sheet.getLastRow();
      const lastCol = sheet.getLastColumn();
      if (lastRow >= 2 && lastCol >= 1) {
        sheet.getRange(1, 1, lastRow, lastCol).createFilter();
      }
    } else {
      filter.removeColumnFilterCriteria(I_COLUMN);
      filter.removeColumnFilterCriteria(8);
      filter.removeColumnFilterCriteria(3);
    }
  }
}

// ==========================================
// 13. 側邊欄雙模式查詢 (孩子編號與信件 / 夥伴回信孩子)
// ==========================================

function getQueryInitOptions() {
  const filterOpts = getListFilterOptions();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const listSheet = ss.getSheetByName(SHEET_NAME);

  const semesterSet = new Set();
  const weekSet = new Set();

  if (listSheet && listSheet.getLastRow() >= 2) {
    const data = listSheet.getRange(2, 2, listSheet.getLastRow() - 1, 2).getDisplayValues();
    for (let i = 0; i < data.length; i++) {
      const sem = data[i][0] ? data[i][0].trim() : '';
      const wk = data[i][1] ? data[i][1].trim() : '';
      if (sem && sem !== '學期') semesterSet.add(sem);
      if (wk && wk !== '周次' && wk !== '週次') weekSet.add(wk);
    }
  }

  const semesters = Array.from(semesterSet).sort((a, b) => b.localeCompare(a, 'zh-Hant'));
  const weeksAsc = Array.from(weekSet).sort((a, b) => {
    const numA = parseInt(a.replace(/\D/g, ''), 10);
    const numB = parseInt(b.replace(/\D/g, ''), 10);
    if (!isNaN(numA) && !isNaN(numB)) return numA - numB;
    return a.localeCompare(b, 'zh-Hant');
  });

  return {
    partners: filterOpts.partners,
    semesters: semesters,
    weeksAsc: weeksAsc
  };
}

function queryStudentLetters(keyword) {
  const q = keyword ? keyword.toString().trim() : '';
  if (!q) return { error: '請輸入學生編號、學號或姓名' };

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const recordSheet = ss.getSheetByName('編號');
  const listSheet = ss.getSheetByName(SHEET_NAME);
  if (!listSheet) return { error: '找不到「列表」工作表' };

  const cleanNumeric = q.replace(/[()（）]/g, '').trim();
  const isPureDigits = /^\d+$/.test(cleanNumeric);

  const matchedStudentsMap = new Map();

  // 1. 先從「編號」工作表搜尋（A:寄件者清單, B:學號, C:寄件者, D:編號, E:主責）
  if (recordSheet && recordSheet.getLastRow() >= 3) {
    const recCols = Math.min(5, recordSheet.getLastColumn());
    const recData = recordSheet.getRange(3, 1, recordSheet.getLastRow() - 2, recCols).getDisplayValues();
    for (let i = 0; i < recData.length; i++) {
      const fullLabel = recData[i][0] ? recData[i][0].trim() : '';
      const stuNo = recData[i][1] ? recData[i][1].trim() : '';
      const stuName = recData[i][2] ? recData[i][2].trim() : '';
      const idStr = recData[i][3] ? recData[i][3].trim() : '';
      const partner = recData[i][4] ? recData[i][4].trim() : '';
      if (!idStr) continue;

      let matched = false;
      if (isPureDigits) {
        if (idStr === cleanNumeric || stuNo === cleanNumeric) {
          matched = true;
        }
      } else {
        const lowerQ = q.toLowerCase();
        if (stuName.toLowerCase().includes(lowerQ) || fullLabel.toLowerCase().includes(lowerQ)) {
          matched = true;
        }
      }

      if (matched) {
        matchedStudentsMap.set(idStr, {
          id: idStr,
          studentNo: stuNo,
          name: stuName || fullLabel,
          partner: partner
        });
      }
    }
  }

  // 2. 讀取「列表」所有資料（A:編號, B:學期, C:周次, D:學號, E:年級, F:寄件者, G:議題, H:主責, I:歸檔, J:回信, K:暱稱, L:備註）
  const lastRow = listSheet.getLastRow();
  const listData = lastRow >= 2 ? listSheet.getRange(2, 1, lastRow - 1, 12).getDisplayValues() : [];

  if (matchedStudentsMap.size === 0) {
    for (let i = 0; i < listData.length; i++) {
      const code = listData[i][0] ? listData[i][0].trim() : '';
      if (!code || code === '編號') continue;
      const idMatch = code.match(/\((\d+)\)/);
      const idStr = idMatch ? idMatch[1] : '';
      const stuNo = listData[i][3] ? listData[i][3].trim() : '';
      const stuName = listData[i][5] ? listData[i][5].trim() : '';
      const partner = listData[i][7] ? listData[i][7].trim() : '';

      let matched = false;
      if (isPureDigits) {
        if (idStr === cleanNumeric || stuNo === cleanNumeric) matched = true;
      } else {
        if (stuName.toLowerCase().includes(q.toLowerCase())) matched = true;
      }

      if (matched && idStr && !matchedStudentsMap.has(idStr)) {
        matchedStudentsMap.set(idStr, {
          id: idStr,
          studentNo: stuNo,
          name: stuName,
          partner: partner
        });
      }
    }
  }

  const matchedStudents = Array.from(matchedStudentsMap.values());
  if (matchedStudents.length === 0) {
    return { notFound: true, keyword: q };
  }

  if (matchedStudents.length > 1) {
    return { multipleStudents: matchedStudents };
  }

  const targetStudent = matchedStudents[0];
  const targetBracket = `(${targetStudent.id})`;
  const letters = [];

  for (let i = 0; i < listData.length; i++) {
    const code = listData[i][0] ? listData[i][0].trim() : '';
    if (!code || code === '編號') continue;
    if (!code.includes(targetBracket)) continue;

    const semester = listData[i][1] ? listData[i][1].trim() : '';
    const week = listData[i][2] ? listData[i][2].trim() : '';
    const stuNo = listData[i][3] ? listData[i][3].trim() : '';
    const className = listData[i][4] ? listData[i][4].trim() : '';
    const sender = listData[i][5] ? listData[i][5].trim() : '';
    const topic = listData[i][6] ? listData[i][6].trim() : '';
    const partner = listData[i][7] ? listData[i][7].trim() : '';
    const isArchived = (listData[i][8] || '').toString().toUpperCase() === 'TRUE';
    const replyDate = listData[i][9] ? listData[i][9].trim() : '';
    const nickname = listData[i][10] ? listData[i][10].trim() : '';
    const note = listData[i][11] ? listData[i][11].trim() : '';

    if (!targetStudent.studentNo && stuNo) targetStudent.studentNo = stuNo;
    if (!targetStudent.name && sender) targetStudent.name = sender;
    if (!targetStudent.className && className) targetStudent.className = className;

    letters.push({
      code: code,
      semester: semester,
      week: week,
      studentNo: stuNo,
      className: className,
      sender: sender,
      topic: topic,
      partner: partner,
      isArchived: isArchived,
      replyDate: replyDate,
      nickname: nickname,
      note: note
    });
  }

  return {
    student: targetStudent,
    letters: letters
  };
}

function queryPartnerRepliedStudents(partner, semester, startWeek, endWeek) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const listSheet = ss.getSheetByName(SHEET_NAME);
  if (!listSheet) return { error: '找不到「列表」工作表' };

  const lastRow = listSheet.getLastRow();
  if (lastRow < 2) return { totalLetters: 0, totalStudents: 0, students: [] };

  const parseWeekNum = (wStr) => {
    if (!wStr) return null;
    const m = wStr.toString().match(/\d+/);
    return m ? parseInt(m[0], 10) : null;
  };

  const startNum = (startWeek && startWeek !== 'ALL') ? parseWeekNum(startWeek) : null;
  const endNum = (endWeek && endWeek !== 'ALL') ? parseWeekNum(endWeek) : null;

  const listData = listSheet.getRange(2, 1, lastRow - 1, 9).getDisplayValues();
  const groupMap = new Map();
  let totalLetters = 0;

  for (let i = 0; i < listData.length; i++) {
    const code = listData[i][0] ? listData[i][0].trim() : '';
    if (!code || code === '編號') continue;

    const sem = listData[i][1] ? listData[i][1].trim() : '';
    const wk = listData[i][2] ? listData[i][2].trim() : '';
    const stuNo = listData[i][3] ? listData[i][3].trim() : '';
    const sender = listData[i][5] ? listData[i][5].trim() : '';
    const rowPartner = listData[i][7] ? listData[i][7].trim() : '';
    const isArchived = (listData[i][8] || '').toString().toUpperCase() === 'TRUE';

    if (partner && partner !== 'ALL' && rowPartner !== partner) continue;
    if (semester && semester !== 'ALL' && sem !== semester) continue;

    const wkNum = parseWeekNum(wk);
    if (startNum !== null && (wkNum === null || wkNum < startNum)) continue;
    if (endNum !== null && (wkNum === null || wkNum > endNum)) continue;

    const idMatch = code.match(/\((\d+)\)/);
    const idStr = idMatch ? idMatch[1] : code;

    totalLetters++;
    if (!groupMap.has(idStr)) {
      groupMap.set(idStr, {
        id: idStr,
        name: sender || '(未填姓名)',
        studentNo: stuNo,
        count: 0,
        repliedCount: 0
      });
    }
    const entry = groupMap.get(idStr);
    entry.count++;
    if (isArchived) entry.repliedCount++;
    if (sender) entry.name = sender;
  }

  const students = Array.from(groupMap.values()).sort((a, b) => {
    const nA = parseInt(a.id, 10);
    const nB = parseInt(b.id, 10);
    if (!isNaN(nA) && !isNaN(nB)) return nA - nB;
    return a.id.localeCompare(b.id);
  });

  return {
    totalLetters: totalLetters,
    totalStudents: students.length,
    students: students
  };
}

// ==========================================
// 14. 月報表統計與 A4 列印預覽視窗 (Material 3 × Notion 介面)
// ==========================================

function openMonthlyReportDialog(params) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const listSheet = ss.getSheetByName(SHEET_NAME);
  if (!listSheet) {
    SpreadsheetApp.getUi().alert('找不到「列表」工作表。');
    return;
  }

  const opts = getQueryInitOptions();
  const now = new Date();
  const defaultMonth = (now.getMonth() + 1).toString();
  const defaultSem = (opts.semesters && opts.semesters.length > 0) ? opts.semesters[0] : '115-1';
  const defaultStartWk = (opts.weeksAsc && opts.weeksAsc.length > 0) ? opts.weeksAsc[0] : 'ALL';
  const defaultEndWk = (opts.weeksAsc && opts.weeksAsc.length > 0) ? opts.weeksAsc[opts.weeksAsc.length - 1] : 'ALL';

  const month = (params && params.month) ? params.month.toString().trim() : defaultMonth;
  const semester = (params && params.semester) ? params.semester.toString().trim() : defaultSem;
  const startWeek = (params && params.startWeek) ? params.startWeek.toString().trim() : defaultStartWk;
  const endWeek = (params && params.endWeek) ? params.endWeek.toString().trim() : defaultEndWk;

  const stats = calculateMonthlyReportStats_(semester, startWeek, endWeek);

  const semDisplay = (semester && semester !== 'ALL') ? semester : '全部學期';
  let weekDisplay = '全部週次';
  if (startWeek && startWeek !== 'ALL' && endWeek && endWeek !== 'ALL') {
    weekDisplay = (startWeek === endWeek) ? startWeek : `${startWeek}~${endWeek}`;
  } else if (startWeek && startWeek !== 'ALL') {
    weekDisplay = `${startWeek}起`;
  } else if (endWeek && endWeek !== 'ALL') {
    weekDisplay = `至${endWeek}`;
  }

  const maxRows = Math.max(stats.topics.length, stats.rightRows.length);
  let tableRowsHtml = '';

  for (let i = 0; i < maxRows; i++) {
    const left = stats.topics[i] || { label: '', count: '', isBlank: false };
    const right = stats.rightRows[i] || { type: 'empty', label: '', count: '' };

    const leftLabelStyle = left.isBlank ? 'text-align:left; padding-left:10px; font-size:11pt; font-weight:500;' : '';
    const leftCountStyle = left.isBlank ? 'text-align:right; padding-right:10px; font-size:11pt;' : '';

    let rightCellsHtml = '';
    if (right.type === 'section') {
      const secCls = right.isLightGray ? 'sub-header light-gray-header' : 'sub-header';
      rightCellsHtml = `<td colspan="2" class="${secCls}">${right.label}</td>`;
    } else if (right.type === 'data') {
      const rCls = right.isLightGray ? 'light-gray-header' : 'cell-label';
      const rValCls = right.isLightGray ? 'light-gray-header' : 'cell-val';
      rightCellsHtml = `<td class="${rCls}">${right.label}</td><td class="${rValCls}">${right.count}</td>`;
    } else {
      rightCellsHtml = `<td></td><td></td>`;
    }

    tableRowsHtml += `
      <tr>
        <td class="cell-label" style="${leftLabelStyle}">${left.label}</td>
        <td class="cell-val" style="${leftCountStyle}">${left.count}</td>
        ${rightCellsHtml}
      </tr>
    `;
  }

  const html = `
    <!DOCTYPE html>
    <html>
    <head>
      <base target="_top">
      <link href="https://fonts.googleapis.com/css2?family=Noto+Sans+TC:wght@400;500;700;900&display=swap" rel="stylesheet">
      <style>
        :root {
          --md-primary: #edc673;
          --md-primary-hover: #e0b55c;
          --md-on-primary: #3d2f00;
          --md-surface: #fffdf8;
          --md-surface-container: #f6f0e4;
          --md-outline: #d5c7ab;
          --md-text: #1d1b16;
          --md-subtext: #6e6858;
        }
        * { box-sizing: border-box; }
        body {
          font-family: 'Noto Sans TC', 'Microsoft JhengHei', sans-serif;
          margin: 0;
          padding: 16px;
          background: #f2ece1;
          color: #000;
        }

        /* Material 3 × Notion 頂部懸浮控制列 */
        .m3-toolbar {
          max-width: 700px;
          margin: 0 auto 14px auto;
          background: var(--md-surface);
          border: 1px solid #e3d7c1;
          border-radius: 16px;
          padding: 12px 16px;
          display: flex;
          align-items: center;
          justify-content: space-between;
          gap: 12px;
          box-shadow: 0 2px 10px rgba(61, 47, 0, 0.06);
        }
        .toolbar-left {
          display: flex;
          flex-direction: column;
          gap: 6px;
        }
        .toolbar-heading {
          font-size: 14px;
          font-weight: 700;
          color: var(--md-text);
          display: flex;
          align-items: center;
          gap: 6px;
        }
        .notion-chips {
          display: flex;
          flex-wrap: wrap;
          gap: 6px;
        }
        .notion-chip {
          display: inline-flex;
          align-items: center;
          gap: 4px;
          padding: 2px 9px;
          border-radius: 6px;
          font-size: 11.5px;
          font-weight: 700;
          background: var(--md-surface-container);
          color: var(--md-subtext);
          border: 1px solid #e6dcc8;
        }
        .notion-chip.accent {
          background: #ffdf91;
          color: #251a00;
          border-color: #e2be6b;
        }
        .toolbar-actions {
          display: flex;
          align-items: center;
          gap: 8px;
          flex-shrink: 0;
        }
        .m3-btn {
          font-family: inherit;
          border: none;
          border-radius: 999px;
          padding: 9px 18px;
          font-size: 13px;
          font-weight: 700;
          cursor: pointer;
          display: inline-flex;
          align-items: center;
          gap: 6px;
          transition: all 0.16s ease;
          white-space: nowrap;
        }
        .m3-btn-filled {
          background: var(--md-primary);
          color: var(--md-on-primary);
          box-shadow: 0 1px 3px rgba(61, 47, 0, 0.16);
        }
        .m3-btn-filled:hover {
          background: var(--md-primary-hover);
          transform: translateY(-1px);
        }
        .m3-btn-outlined {
          background: transparent;
          border: 1px solid #bfb39b;
          color: var(--md-text);
          padding: 8px 14px;
        }
        .m3-btn-outlined:hover {
          background: var(--md-surface-container);
        }

        /* A4 列印紙張模擬區 */
        .paper-sheet {
          max-width: 700px;
          margin: 0 auto;
          background: #ffffff;
          padding: 26px 30px;
          border-radius: 12px;
          border: 1px solid #e5dccb;
          box-shadow: 0 6px 22px rgba(29, 27, 22, 0.08);
        }
        .report-title {
          text-align: center;
          font-size: 20pt;
          font-weight: 900;
          letter-spacing: 0.5px;
          margin: 0 0 12px 0;
          display: flex;
          align-items: center;
          justify-content: center;
          gap: 8px;
        }
        table.report-table {
          width: 100%;
          border-collapse: collapse;
          table-layout: fixed;
          border: 2px solid #000000;
        }
        table.report-table th,
        table.report-table td {
          border: 1px solid #000000;
          padding: 5px 8px;
          text-align: center;
          vertical-align: middle;
          font-size: 12.5pt;
          line-height: 1.35;
        }
        .gray-header {
          background-color: #d9d9d9 !important;
          font-weight: 700;
          font-size: 13.5pt;
          -webkit-print-color-adjust: exact;
          print-color-adjust: exact;
        }
        .light-gray-header {
          background-color: #efefef !important;
          font-weight: 700;
          -webkit-print-color-adjust: exact;
          print-color-adjust: exact;
        }
        .sub-header {
          font-weight: 700;
          font-size: 13pt;
          border-top: 1.5px solid #000000 !important;
          border-bottom: 1.5px solid #000000 !important;
        }
        .meta-val {
          font-weight: 500;
          font-size: 13pt;
        }
        .cell-label {
          font-weight: 500;
        }
        .cell-val {
          font-weight: 500;
        }

        /* 核章欄 */
        .sign-top-border {
          border-top: 2px solid #000000 !important;
        }
        .sign-box {
          height: 82px;
        }

        @media print {
          @page {
            size: A4 portrait;
            margin: 12mm 14mm;
          }
          body {
            background: #ffffff !important;
            padding: 0 !important;
          }
          .m3-toolbar {
            display: none !important;
          }
          .paper-sheet {
            max-width: 100% !important;
            width: 100% !important;
            padding: 0 !important;
            border: none !important;
            border-radius: 0 !important;
            box-shadow: none !important;
          }
        }
      </style>
    </head>
    <body>
      <div class="m3-toolbar">
        <div class="toolbar-left">
          <div class="toolbar-heading">
            <span>📊</span>
            <span>月報表 A4 列印預覽</span>
          </div>
          <div class="notion-chips">
            <span class="notion-chip">學期 ${semDisplay}</span>
            <span class="notion-chip">${weekDisplay}</span>
            <span class="notion-chip">服務 ${stats.uniquePeopleCount} 人次</span>
            <span class="notion-chip accent">主責共計 ${stats.partnerTotal} 件</span>
          </div>
        </div>
        <div class="toolbar-actions">
          <button type="button" class="m3-btn m3-btn-outlined" onclick="google.script.host.close()">關閉</button>
          <button type="button" class="m3-btn m3-btn-filled" onclick="window.print()">
            <svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.3" stroke-linecap="round" stroke-linejoin="round"><polyline points="6 9 6 2 18 2 18 9"></polyline><path d="M6 18H4a2 2 0 0 1-2-2v-5a2 2 0 0 1 2-2h16a2 2 0 0 1 2 2v5a2 2 0 0 1-2 2h-2"></path><rect x="6" y="14" width="12" height="8"></rect></svg>
            <span>列印 / 存成 PDF</span>
          </button>
        </div>
      </div>

      <div class="paper-sheet">
        <h1 class="report-title"><span>🐨</span><span>臺中市瑞穗國小輔導室邦邦信箱 ${month}月報表</span></h1>

        <table class="report-table">
          <colgroup>
            <col style="width: 25%;">
            <col style="width: 25%;">
            <col style="width: 25%;">
            <col style="width: 25%;">
          </colgroup>
          <tbody>
            <tr>
              <td class="gray-header">學期</td>
              <td class="meta-val">${semDisplay}</td>
              <td class="gray-header">週次</td>
              <td class="meta-val">${weekDisplay}</td>
            </tr>
            <tr>
              <td colspan="4" class="gray-header">統計資料</td>
            </tr>
            <tr>
              <td colspan="2" class="sub-header light-gray-header">議題統計</td>
              <td colspan="2" class="sub-header light-gray-header">年級統計</td>
            </tr>
            ${tableRowsHtml}
            <tr class="sign-top-border">
              <td rowspan="2" class="gray-header" style="font-size: 13.5pt;">專任輔導教師</td>
              <td colspan="3" class="gray-header">核章</td>
            </tr>
            <tr>
              <td class="gray-header">輔導組長</td>
              <td class="gray-header">輔導主任</td>
              <td class="gray-header">校長</td>
            </tr>
            <tr>
              <td class="sign-box"></td>
              <td class="sign-box"></td>
              <td class="sign-box"></td>
              <td class="sign-box"></td>
            </tr>
          </tbody>
        </table>
      </div>
    </body>
    </html>
  `;

  const output = HtmlService.createHtmlOutput(html).setWidth(780).setHeight(740);
  SpreadsheetApp.getUi().showModalDialog(output, `📊 邦邦信箱 ${month}月報表列印預覽`);
}

function calculateMonthlyReportStats_(semester, startWeek, endWeek) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const listSheet = ss.getSheetByName(SHEET_NAME);
  const dropdownSheet = ss.getSheetByName('下拉');

  const parseWeekNum = (wStr) => {
    if (!wStr) return null;
    const m = wStr.toString().match(/\d+/);
    return m ? parseInt(m[0], 10) : null;
  };

  const startNum = (startWeek && startWeek !== 'ALL') ? parseWeekNum(startWeek) : null;
  const endNum = (endWeek && endWeek !== 'ALL') ? parseWeekNum(endWeek) : null;

  // 讀取「下拉」工作表取得標準議題順序與志工順序
  const standardTopics = [];
  const standardPartners = [];
  if (dropdownSheet && dropdownSheet.getLastRow() >= 2) {
    const dRows = dropdownSheet.getLastRow() - 1;
    const dCols = Math.min(5, dropdownSheet.getLastColumn());
    const dData = dropdownSheet.getRange(2, 1, dRows, dCols).getDisplayValues();
    for (let i = 0; i < dData.length; i++) {
      const t = dData[i][0] ? dData[i][0].trim() : '';
      const p = dData[i][2] ? dData[i][2].trim() : '';
      if (t && t !== '-' && !standardTopics.includes(t)) standardTopics.push(t);
      if (p && p !== '-' && !standardPartners.includes(p)) standardPartners.push(p);
    }
  }

  const topicCounts = new Map();
  let blankTopicCount = 0;
  const gradeCounts = { '1': 0, '2': 0, '3': 0, '4': 0, '5': 0, '6': 0 };
  const partnerCounts = new Map();
  const uniquePeople = new Set();

  const lastRow = listSheet.getLastRow();
  if (lastRow >= 3) {
    // A:編號, B:學期, C:周次, D:學號, E:年級(班級), F:寄件者, G:議題, H:主責
    const data = listSheet.getRange(3, 1, lastRow - 2, 8).getDisplayValues();
    for (let i = 0; i < data.length; i++) {
      const code = data[i][0] ? data[i][0].trim() : '';
      if (!code) continue;

      const sem = data[i][1] ? data[i][1].trim() : '';
      const wk = data[i][2] ? data[i][2].trim() : '';
      const stuNo = data[i][3] ? data[i][3].trim() : '';
      const clsStr = data[i][4] ? data[i][4].trim() : '';
      const sender = data[i][5] ? data[i][5].trim() : '';
      const topicRaw = data[i][6] ? data[i][6].trim() : '';
      const partner = data[i][7] ? data[i][7].trim() : '';

      if (semester && semester !== 'ALL' && sem !== semester) continue;
      const wkNum = parseWeekNum(wk);
      if (startNum !== null && (wkNum === null || wkNum < startNum)) continue;
      if (endNum !== null && (wkNum === null || wkNum > endNum)) continue;

      // 服務人次（不重複個人）
      const idMatch = code.match(/\((\d+)\)/);
      const personKey = idMatch ? idMatch[1] : (stuNo || sender || code);
      uniquePeople.add(personKey);

      // 議題統計（支援多議題如「告白 學習」或單一議題）
      if (!topicRaw) {
        blankTopicCount++;
      } else {
        const parts = topicRaw.split(/[\s,、/]+/).map(s => s.trim()).filter(Boolean);
        if (parts.length === 0) {
          blankTopicCount++;
        } else {
          parts.forEach(t => {
            topicCounts.set(t, (topicCounts.get(t) || 0) + 1);
          });
        }
      }

      // 年級統計（擷取班級第一位數 1~6）
      const gradeMatch = clsStr.match(/^([1-6])/);
      if (gradeMatch) {
        gradeCounts[gradeMatch[1]]++;
      }

      // 主責志工統計（排除空值與 '-'，確保與共計一致）
      if (partner && partner !== '-') {
        partnerCounts.set(partner, (partnerCounts.get(partner) || 0) + 1);
      }
    }
  }

  // 整理左側議題清單（僅保留件數大於 0 的議題，0 件不顯示）
  const topicsList = [];
  const allTopicKeys = new Set([...standardTopics, ...topicCounts.keys()]);
  allTopicKeys.forEach(t => {
    const cnt = topicCounts.get(t) || 0;
    if (cnt > 0) {
      topicsList.push({ label: t, count: cnt, isBlank: false });
    }
  });
  topicsList.sort((a, b) => b.count - a.count);

  if (blankTopicCount > 0) {
    const insertPos = Math.max(0, topicsList.length - 2);
    topicsList.splice(insertPos, 0, { label: '空白', count: blankTopicCount, isBlank: true });
  }

  // 計算有效主責志工加總（確保「共計」與下方列出志工數字 100% 吻合）
  const orderedPartners = [...standardPartners];
  partnerCounts.forEach((_, p) => {
    if (!orderedPartners.includes(p)) orderedPartners.push(p);
  });

  let partnerTotal = 0;
  const partnerRows = [];
  orderedPartners.forEach(p => {
    const cnt = partnerCounts.get(p) || 0;
    if (cnt > 0) {
      partnerTotal += cnt;
      partnerRows.push({ type: 'data', label: p, count: cnt });
    }
  });

  // 整理右側：服務人次(淡灰底) + 1~6年級 + 主責統計(淡灰底) + 共計(淡灰底) + 各志工
  const rightRows = [
    { type: 'data', label: '服務人次', count: uniquePeople.size, isLightGray: true },
    { type: 'data', label: '1年級', count: gradeCounts['1'] },
    { type: 'data', label: '2年級', count: gradeCounts['2'] },
    { type: 'data', label: '3年級', count: gradeCounts['3'] },
    { type: 'data', label: '4年級', count: gradeCounts['4'] },
    { type: 'data', label: '5年級', count: gradeCounts['5'] },
    { type: 'data', label: '6年級', count: gradeCounts['6'] },
    { type: 'section', label: '主責統計', count: '', isLightGray: true },
    { type: 'data', label: '共計', count: partnerTotal, isLightGray: true },
    ...partnerRows
  ];

  return {
    topics: topicsList,
    rightRows: rightRows,
    uniquePeopleCount: uniquePeople.size,
    partnerTotal: partnerTotal
  };
}