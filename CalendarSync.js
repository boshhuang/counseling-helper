// =========================================================================
// 🌟 📋列表 跨日曆活動同步、關鍵字分類與活動名稱→學生代號對照引擎 (CalendarSync.js - v6.4)
// - 改用 Calendar v3 Advanced Service，完整保留 Emoji
// - 智慧清理支援「✅資料」(學生代號 & 名稱轉換、忽略空白與 O/○ 等價) + 「諮商室. #第幾節 年班級 姓名」格式
// - 提供過去完整學生代號清單給前端 Combobox（下拉選擇＋可自行填入）
// =========================================================================

const LIST_CAL_SYNC_KEY = 'list_calendar_sync';
const CAL_NAME_MAPPINGS_KEY = 'cal_name_mappings';

function normalizeKeywordsArray_(val) {
  if (Array.isArray(val)) {
    return val.map(x => String(x || '').trim()).filter(Boolean);
  }
  return String(val || '').split(/[,，、;；]/).map(x => x.trim()).filter(Boolean);
}

function getDefaultListCalendarSyncConfig_() {
  return {
    calendars: [
      {
        id: 'primary',
        label: '我的主日曆',
        defaultOption: '個別輔導',
        defaultServiceItem: '',
        defaultTarget: '',
        enabled: true
      }
    ],
    rules: [
      { keywords: ['家諮', '家長諮詢', '電訪家長'], action: 'service', serviceItem: '3.家長諮詢', target: '家長', male: 0, female: 0, other: 0 },
      { keywords: ['教諮', '教師諮詢', '導師諮詢'], action: 'service', serviceItem: '4.教師諮詢', target: '教師', male: 0, female: 0, other: 0 },
      { keywords: ['團輔', '團體輔導'], action: 'service', serviceItem: '1.團體輔導', target: '學生', male: 0, female: 0, other: 0 },
      { keywords: ['入班', '班輔', '入班輔導'], action: 'service', serviceItem: '2.入班輔導', target: '學生', male: 0, female: 0, other: 0 },
      { keywords: ['個研', '個案會議', '系統會談'], action: 'service', serviceItem: '5.個案會議', target: '校內人員', male: 0, female: 0, other: 0 },
      { keywords: ['休假', '請假', '公假', '忽略'], action: 'ignore', serviceItem: '', target: '', male: 0, female: 0, other: 0 }
    ],
    autoCleanStudentName: true,
    skipDuplicates: true
  };
}

function loadCalendarNameMappings_() {
  const saved = (typeof readSysConfigJson_ === 'function')
    ? readSysConfigJson_(CAL_NAME_MAPPINGS_KEY, null)
    : null;
  if (!Array.isArray(saved)) return [];
  return saved
    .map(m => ({
      eventKeyword: String((m && m.eventKeyword) || '').trim(),
      studentId: String((m && m.studentId) || '').trim()
    }))
    .filter(m => m.eventKeyword && m.studentId);
}

function loadListCalendarSyncConfig_() {
  const def = getDefaultListCalendarSyncConfig_();
  const saved = (typeof readSysConfigJson_ === 'function')
    ? readSysConfigJson_(LIST_CAL_SYNC_KEY, null)
    : null;
  const base = (saved && typeof saved === 'object') ? saved : def;

  const rules = Array.isArray(base.rules)
    ? base.rules.map(r => ({
        keywords: normalizeKeywordsArray_(r.keywords),
        action: (r.action === 'ignore' || r.action === 'indiv') ? r.action : 'service',
        serviceItem: String(r.serviceItem || '').trim(),
        target: String(r.target || '').trim(),
        male: Number(r.male) || 0,
        female: Number(r.female) || 0,
        other: Number(r.other) || 0
      }))
    : def.rules;

  return {
    calendars: Array.isArray(base.calendars) && base.calendars.length ? base.calendars : def.calendars,
    rules: rules,
    nameMappings: loadCalendarNameMappings_(),
    autoCleanStudentName: base.autoCleanStudentName !== undefined ? !!base.autoCleanStudentName : true,
    skipDuplicates: base.skipDuplicates !== undefined ? !!base.skipDuplicates : true
  };
}

function saveListCalendarSyncConfig(cfg) {
  try {
    const cleanRules = Array.isArray(cfg && cfg.rules) ? cfg.rules.map(r => ({
      keywords: normalizeKeywordsArray_(r.keywords),
      action: (r.action === 'ignore' || r.action === 'indiv') ? r.action : 'service',
      serviceItem: String(r.serviceItem || '').trim(),
      target: String(r.target || '').trim(),
      male: Number(r.male) || 0,
      female: Number(r.female) || 0,
      other: Number(r.other) || 0
    })).filter(r => r.keywords.length > 0) : [];

    const cleanCals = Array.isArray(cfg && cfg.calendars) ? cfg.calendars.map(c => ({
      id: String(c.id || '').trim(),
      label: String(c.label || '').trim() || '未命名日曆',
      defaultOption: c.defaultOption === '相關服務' ? '相關服務' : '個別輔導',
      defaultServiceItem: String(c.defaultServiceItem || '').trim(),
      defaultTarget: String(c.defaultTarget || '').trim(),
      enabled: c.enabled !== false
    })).filter(c => c.id !== '') : [];

    const cleanMappings = Array.isArray(cfg && cfg.nameMappings) ? cfg.nameMappings.map(m => ({
      eventKeyword: String((m && m.eventKeyword) || '').trim(),
      studentId: String((m && m.studentId) || '').trim()
    })).filter(m => m.eventKeyword && m.studentId) : [];

    const cleanSync = {
      calendars: cleanCals,
      rules: cleanRules,
      autoCleanStudentName: !!(cfg && cfg.autoCleanStudentName),
      skipDuplicates: !!(cfg && cfg.skipDuplicates)
    };

    if (typeof writeSysConfigJson_ === 'function') {
      writeSysConfigJson_(LIST_CAL_SYNC_KEY, '📋列表跨日曆活動同步來源與自動分類規則', cleanSync);
      writeSysConfigJson_(CAL_NAME_MAPPINGS_KEY, '🏷️日曆活動名稱與學生代號對照表（個人資料，管理員清理會清空）', cleanMappings);
    }

    return {
      ok: true,
      config: Object.assign({}, cleanSync, { nameMappings: cleanMappings })
    };
  } catch (e) {
    return { ok: false, error: '儲存日曆設定失敗：' + e.message };
  }
}

/**
 * 彙整過去所有學生代號與名稱轉換對照（「✅資料」本學期優先 ＋ 歷年資料 ＋ 「📋列表」過去紀錄）
 */
function collectAllPastStudentBundle_(ss, dd) {
  const seen = {};
  const thisSem = [];
  const past = [];

  try {
    const ds = ss.getSheetByName('✅資料');
    if (ds && ds.getLastRow() >= 26) {
      const vals = ds.getRange(26, 1, ds.getLastRow() - 25, 6).getDisplayValues();
      vals.forEach(r => {
        const sem = String(r[0] || '').trim();
        const sid = String(r[4] || '').trim();
        const conv = String(r[5] || '').trim();
        if (!sid || seen[sid]) return;
        seen[sid] = true;
        const rec = { studentId: sid, convertedName: conv, isThisSemester: sem === '本學期' };
        if (sem === '本學期') thisSem.push(rec);
        else past.push(rec);
      });
    }
  } catch (_) {}

  try {
    const fromList = (dd && Array.isArray(dd.student)) ? dd.student : [];
    fromList.forEach(s => {
      const sid = String(s || '').trim();
      if (sid && !seen[sid]) {
        seen[sid] = true;
        past.push({ studentId: sid, convertedName: '', isThisSemester: false });
      }
    });
  } catch (_) {}

  const records = thisSem.concat(past);
  return {
    records: records,
    options: records.map(r => r.studentId)
  };
}

function collectAllPastStudentOptions_(ss, dd) {
  return collectAllPastStudentBundle_(ss, dd).options;
}

function openListCalendarSyncModal() {
  try {
    const tpl = HtmlService.createTemplateFromFile('CalendarSyncModal');
    tpl.initDataJson = 'null';
    const html = tpl.evaluate()
      .setWidth(1020)
      .setHeight(680)
      .setTitle('📅 從 Google 日曆同步活動到列表');
    SpreadsheetApp.getUi().showModalDialog(html, '📅 從 Google 日曆同步活動到列表');
    return { ok: true };
  } catch (e) {
    return { ok: false, error: '無法開啟日曆同步視窗：' + e.message };
  }
}

function resolveCalOptionFromRef_(rawVal, refList) {
  const v = String(rawVal || '').trim();
  const list = Array.isArray(refList) ? refList : [];
  if (!v || !list.length) return '';
  if (list.indexOf(v) !== -1) return v;
  const clean = s => String(s || '').replace(/^\d+\.\s*/, '').trim();
  const cv = clean(v);
  if (!cv) return '';
  const hit = list.find(opt => clean(opt) === cv || opt.indexOf(cv) !== -1 || cv.indexOf(clean(opt)) !== -1);
  return hit || '';
}

function getListCalendarSyncInitData() {
  try {
    const cfg = loadListCalendarSyncConfig_();
    const dd = (typeof getDropdownOptions === 'function') ? getDropdownOptions() : { service: [], target: [], student: [] };
    const svcOpts = (dd && Array.isArray(dd.service)) ? dd.service : [];
    const tgtOpts = (dd && Array.isArray(dd.target)) ? dd.target : [];

    // 依「不要碰我!」正式下拉選項對齊既有的日曆預設與分類規則（不符者清空以顯示紅底提醒）
    if (Array.isArray(cfg.calendars)) {
      cfg.calendars.forEach(c => {
        c.defaultServiceItem = resolveCalOptionFromRef_(c.defaultServiceItem, svcOpts);
        c.defaultTarget = resolveCalOptionFromRef_(c.defaultTarget, tgtOpts);
      });
    }
    if (Array.isArray(cfg.rules)) {
      cfg.rules.forEach(r => {
        r.serviceItem = resolveCalOptionFromRef_(r.serviceItem, svcOpts);
        r.target = resolveCalOptionFromRef_(r.target, tgtOpts);
      });
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const tz = ss.getSpreadsheetTimeZone() || 'Asia/Taipei';
    const now = new Date();
    const jsDay = now.getDay();
    const diffToMon = jsDay === 0 ? 6 : (jsDay - 1);
    const lastMon = new Date(now.getFullYear(), now.getMonth(), now.getDate() - diffToMon - 7);
    const lastSun = new Date(now.getFullYear(), now.getMonth(), now.getDate() - diffToMon - 1);

    const bundle = collectAllPastStudentBundle_(ss, dd);

    return {
      ok: true,
      data: {
        config: cfg,
        serviceOptions: svcOpts,
        targetOptions: tgtOpts,
        studentOptions: bundle.options,
        studentRecords: bundle.records,
        defaultStart: Utilities.formatDate(lastMon, tz, 'yyyy-MM-dd'),
        defaultEnd: Utilities.formatDate(lastSun, tz, 'yyyy-MM-dd')
      }
    };
  } catch (e) {
    return { ok: false, error: '載入日曆同步設定失敗：' + e.message };
  }
}

/**
 * 列出使用者 Google 帳號中的所有日曆（免手動查詢日曆 ID）
 */
function listUserCalendarsForPicker_() {
  const out = [];
  const seen = {};
  try {
    if (typeof Calendar !== 'undefined' && Calendar.CalendarList && typeof Calendar.CalendarList.list === 'function') {
      const resp = Calendar.CalendarList.list({ maxResults: 100 });
      const items = (resp && resp.items) || [];
      items.forEach(c => {
        if (!c || !c.id || c.deleted) return;
        const id = c.primary ? 'primary' : String(c.id).trim();
        if (seen[id]) return;
        seen[id] = true;
        out.push({
          id: id,
          label: String(c.summaryOverride || c.summary || (c.primary ? '我的主日曆' : id)).trim(),
          primary: !!c.primary,
          color: String(c.backgroundColor || '#6750a4')
        });
      });
    }
  } catch (_) {}

  if (!seen['primary']) {
    let primaryLabel = '我的主日曆';
    try {
      const defCal = CalendarApp.getDefaultCalendar();
      if (defCal && defCal.getName()) primaryLabel = defCal.getName();
    } catch (_) {}
    out.unshift({ id: 'primary', label: primaryLabel, primary: true, color: '#6750a4' });
  }
  out.sort((a, b) => (a.primary === b.primary ? a.label.localeCompare(b.label, 'zh-Hant') : (a.primary ? -1 : 1)));
  return out;
}

function listCalendarPickerOptions() {
  try {
    return { ok: true, calendars: listUserCalendarsForPicker_() };
  } catch (e) {
    return { ok: false, error: '無法讀取 Google 日曆清單：' + e.message, calendars: [] };
  }
}

/**
 * 解析標題中的臨時快記前綴與人次標記：例 "(0男1女)"、"(12男14女0他)"、"[男2女3]"
 */
function parseCalendarCountsFromText_(rawText) {
  let s = String(rawText || '').trim();
  let male = 0;
  let female = 0;
  let other = 0;
  let hasExplicitCounts = false;

  const extractBlock = (block) => {
    const m1 = block.match(/(\d+)\s*(?:位|名|個|人)?\s*(?:生理)?男/);
    const m2 = block.match(/男\s*(\d+)/);
    const f1 = block.match(/(\d+)\s*(?:位|名|個|人)?\s*(?:生理)?女/);
    const f2 = block.match(/女\s*(\d+)/);
    const o1 = block.match(/(\d+)\s*(?:位|名|個|人)?\s*(?:其他(?:性別)?|他)/);
    const o2 = block.match(/(?:其他(?:性別)?|他)\s*(\d+)/);
    if (m1 || m2 || f1 || f2 || o1 || o2) {
      male = m1 ? Number(m1[1]) : (m2 ? Number(m2[1]) : 0);
      female = f1 ? Number(f1[1]) : (f2 ? Number(f2[1]) : 0);
      other = o1 ? Number(o1[1]) : (o2 ? Number(o2[1]) : 0);
      hasExplicitCounts = true;
      return true;
    }
    return false;
  };

  s = s.replace(/[（(\[【]\s*([^）)\]】]*[男女他][^）)\]】]*)\s*[）)\]】]/g, (full, inner) => {
    return extractBlock(inner) ? ' ' : full;
  });

  if (!hasExplicitCounts) {
    s = s.replace(/(?:^|\s)((?:\d+\s*(?:生理)?[男女他]|\s*(?:生理)?[男女]\s*\d+)(?:[\s,，/、]*(?:\d+\s*(?:生理)?[男女他]|(?:生理)?[男女其他]\s*\d+))*)(?=\s|$)/g, (full, seg) => {
      return extractBlock(seg) ? ' ' : full;
    });
  }

  // 支援純數字＋空格／斜線／逗號（依序：男 女 [其他]，例："0 1"、"12 14"、"12 14 1"、"0/1/0"）
  if (!hasExplicitCounts) {
    const pureNums = s.match(/^\s*(\d+)\s*[\s,，/]+\s*(\d+)(?:\s*[\s,，/]+\s*(\d+))?\s*$/);
    if (pureNums) {
      male = Number(pureNums[1]) || 0;
      female = Number(pureNums[2]) || 0;
      other = pureNums[3] ? (Number(pureNums[3]) || 0) : 0;
      hasExplicitCounts = true;
      s = '';
    }
  }

  return {
    male: male,
    female: female,
    other: other,
    hasExplicitCounts: hasExplicitCounts,
    cleanedText: s.replace(/\s+/g, ' ').trim()
  };
}

/**
 * 解析並清理 ⚡ 語音快記前綴（如 "⚡個輔 302 陳O華"、"⚡#家諮 302家長"）
 */
function parseQuickLogTitleMeta_(rawTitle) {
  const original = String(rawTitle || '').trim();
  const isQuickLog = /^⚡/.test(original);
  const countMeta = parseCalendarCountsFromText_(original);
  let text = countMeta.cleanedText.replace(/^⚡\s*/, '').trim();
  let explicitIndiv = false;
  if (/^#?(?:個輔|個別輔導)\s*/.test(text)) {
    explicitIndiv = true;
    text = text.replace(/^#?(?:個輔|個別輔導)\s*/, '').trim();
  }
  return {
    isQuickLog: isQuickLog,
    explicitIndiv: explicitIndiv,
    cleanedTitle: text,
    male: countMeta.male,
    female: countMeta.female,
    other: countMeta.other,
    hasExplicitCounts: countMeta.hasExplicitCounts
  };
}

function previewListCalendarEvents(payload) {
  try {
    const p = payload || {};
    const startDt = parseCalYmd_(p.startDate);
    const endDt = parseCalYmd_(p.endDate);
    if (!startDt || !endDt) return { ok: false, error: '請先選擇完整的開始與結束日期！' };
    endDt.setHours(23, 59, 59, 999);

    if (p.saveConfig && p.config) saveListCalendarSyncConfig(p.config);
    const cfg = p.config ? Object.assign(loadListCalendarSyncConfig_(), p.config) : loadListCalendarSyncConfig_();
    const activeCals = (cfg.calendars || []).filter(c => c.enabled !== false && c.id);
    if (activeCals.length === 0) {
      return { ok: false, error: '尚未設定任何啟用的日曆來源，請先切換到「日曆來源與分類規則」分頁新增！' };
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const tz = ss.getSpreadsheetTimeZone() || 'Asia/Taipei';

    // 1. 讀取「✅資料」學生清單（支援學生代號、名稱轉換、遮罩、座號與班級姓氏四層比對）
    const dataStudents = (typeof readAllDataStudentsForNotice_ === 'function')
      ? readAllDataStudentsForNotice_(ss)
      : [];
    const seatMap = (typeof readNoticeSeatMap_ === 'function')
      ? readNoticeSeatMap_(ss)
      : {};

    const nameMappings = (cfg.nameMappings || [])
      .filter(m => m && m.eventKeyword && m.studentId)
      .slice()
      .sort((a, b) => String(b.eventKeyword).length - String(a.eventKeyword).length);

    // 2. 讀取「📋列表」現有紀錄供重複比對
    const existingSet = {};
    try {
      const listSheet = ss.getSheetByName(SHEET_NAME);
      if (listSheet && listSheet.getLastRow() >= 3) {
        const headerMap = getHeaderIndexMap_(listSheet);
        const idxDate = findColumnIndex_('date', headerMap);
        const idxStu = findColumnIndex_('studentName', headerMap);
        const idxOpt = findColumnIndex_('option', headerMap);
        const rows = listSheet.getRange(3, 1, listSheet.getLastRow() - 2, listSheet.getLastColumn()).getValues();
        rows.forEach(r => {
          const dVal = idxDate !== -1 ? r[idxDate] : '';
          const ymd = (dVal instanceof Date && !isNaN(dVal.getTime()))
            ? Utilities.formatDate(dVal, tz, 'yyyy-MM-dd')
            : String(dVal || '').trim().replace(/\//g, '-');
          const stu = idxStu !== -1 ? String(r[idxStu] || '').trim() : '';
          const opt = idxOpt !== -1 ? String(r[idxOpt] || '').trim() : '';
          if (ymd && stu) existingSet[`${ymd}|${stu}|${opt}`] = true;
        });
      }
    } catch (_) {}

    // 3. 透過 Calendar v3 逐一讀取多日曆（完整保留 Emoji）
    const items = [];
    const calendarErrors = [];
    const normFn = (typeof normalizeMatchKey_ === 'function')
      ? normalizeMatchKey_
      : (s => String(s || '').replace(/\s+/g, '').toLowerCase());

    activeCals.forEach(calCfg => {
      let fetched = null;
      try {
        fetched = fetchCalendarEventsUtf8_(calCfg.id, startDt, endDt);
      } catch (err) {
        calendarErrors.push(`「${calCfg.label}」存取失敗：${err.message}`);
        return;
      }

      (fetched.events || []).forEach(ev => {
        const rawTitle = ev.title;
        if (!rawTitle) return;

        const st = ev.startTime;
        const ymd = Utilities.formatDate(st, tz, 'yyyy-MM-dd');
        const hm = ev.isAllDay ? '全天' : Utilities.formatDate(st, tz, 'HH:mm');
        const desc = String(ev.description || '').replace(/<[^>]+>/g, ' ').replace(/\s+/g, ' ').trim();

        const normTitle = normFn(rawTitle);
        const quickMeta = parseQuickLogTitleMeta_(rawTitle);
        const workTitle = quickMeta.cleanedTitle || rawTitle;
        let studentName = workTitle;
        let cleanedFromData = false;
        let mappedByCustom = false;
        let matchStatus = 'unmatched';
        let matchedAutoId = '';
        let matchedConvertedName = '';
        let ambiguousCandidates = [];

        // A. 優先套用自訂「活動名稱 → 學生代號」對照表
        for (let mi = 0; mi < nameMappings.length; mi++) {
          const mk = String(nameMappings[mi].eventKeyword || '').trim();
          const mv = String(nameMappings[mi].studentId || '').trim();
          if (mk && mv && (rawTitle.indexOf(mk) !== -1 || normTitle.indexOf(normFn(mk)) !== -1)) {
            studentName = mv;
            mappedByCustom = true;
            matchStatus = 'matched';
            if (typeof matchStudentInDataListDetailed_ === 'function') {
              const mappedHit = matchStudentInDataListDetailed_(mv, dataStudents, seatMap);
              if (mappedHit && mappedHit.status === 'matched' && mappedHit.student) {
                matchedAutoId = mappedHit.student.autoId || '';
                matchedConvertedName = mappedHit.student.convertedName || '';
              }
            }
            break;
          }
        }

        // B. 否則若開啟自動整理學生代號：先解析「諮商室. #第幾節 年班級 姓名」，再執行四層智慧比對（撞姓絕不亂猜）
        if (!mappedByCustom && cfg.autoCleanStudentName) {
          const structured = (typeof parseStructuredCounselingEvent_ === 'function')
            ? parseStructuredCounselingEvent_(workTitle)
            : null;
          const lookupText = structured ? structured.cleanStudentKey : workTitle;
          const detail = (typeof matchStudentInDataListDetailed_ === 'function')
            ? matchStudentInDataListDetailed_(lookupText, dataStudents, seatMap)
            : { status: 'unmatched', student: null, candidates: [] };

          if (detail.status === 'matched' && detail.student) {
            studentName = detail.student.studentId;
            matchedAutoId = detail.student.autoId || '';
            matchedConvertedName = detail.student.convertedName || '';
            matchStatus = 'matched';
            cleanedFromData = true;
          } else if (detail.status === 'ambiguous' && detail.candidates && detail.candidates.length) {
            studentName = (structured && structured.cleanStudentKey) ? structured.cleanStudentKey : workTitle;
            matchStatus = 'ambiguous';
            ambiguousCandidates = detail.candidates.map(c => ({
              studentId: c.studentId,
              convertedName: c.convertedName || c.studentId,
              autoId: c.autoId || ''
            }));
            cleanedFromData = !!structured;
          } else if (structured && structured.cleanStudentKey) {
            studentName = structured.cleanStudentKey;
            cleanedFromData = true;
          }
        }

        // C. 套用關鍵字規則（依序匹配）
        let option = calCfg.defaultOption || '個別輔導';
        let serviceItem = option === '相關服務' ? (calCfg.defaultServiceItem || '') : '';
        let target = option === '相關服務' ? (calCfg.defaultTarget || '') : '';
        let male = 0, female = 0, other = 0;
        let ignored = false;
        let matchedRuleText = '';

        if (quickMeta.explicitIndiv) {
          option = '個別輔導';
          serviceItem = '';
          target = '';
          matchedRuleText = '個輔';
        }

        const titleLower = rawTitle.toLowerCase();
        if (!quickMeta.explicitIndiv) {
          for (let ri = 0; ri < (cfg.rules || []).length; ri++) {
            const rule = cfg.rules[ri];
            const kwList = normalizeKeywordsArray_(rule.keywords);
            const hitKw = kwList.find(kw => titleLower.indexOf(kw.toLowerCase()) !== -1);
            if (hitKw) {
              matchedRuleText = hitKw;
              if (rule.action === 'ignore') {
                ignored = true;
              } else if (rule.action === 'indiv') {
                option = '個別輔導';
                serviceItem = '';
                target = '';
              } else {
                option = '相關服務';
                serviceItem = rule.serviceItem || '';
                target = rule.target || '';
                male = Number(rule.male) || 0;
                female = Number(rule.female) || 0;
                other = Number(rule.other) || 0;
              }
              break;
            }
          }
        }

        // 若標題含有明確人次標記如 (0男1女)，優先套用
        if (option === '相關服務' && quickMeta.hasExplicitCounts) {
          male = quickMeta.male;
          female = quickMeta.female;
          other = quickMeta.other;
        }

        const missingFields = [];
        if (!ignored && option === '相關服務') {
          if (!serviceItem) missingFields.push('serviceItem');
          if (!target) missingFields.push('target');
          if ((Number(male) + Number(female) + Number(other)) <= 0) missingFields.push('counts');
        }

        const dupKey = `${ymd}|${studentName}|${option}`;
        const isDuplicate = !!existingSet[dupKey];

        items.push({
          uid: `${calCfg.id}_${st.getTime()}_${items.length}`,
          calendarLabel: calCfg.label || fetched.calendarName,
          date: ymd,
          time: hm,
          sortMs: st.getTime(),
          rawTitle: rawTitle,
          studentName: studentName,
          cleanedFromData: cleanedFromData,
          mappedByCustom: mappedByCustom,
          isQuickLog: quickMeta.isQuickLog,
          matchStatus: matchStatus,
          matchedAutoId: matchedAutoId,
          matchedConvertedName: matchedConvertedName,
          ambiguousCandidates: ambiguousCandidates,
          missingFields: missingFields,
          option: option,
          serviceItem: serviceItem,
          target: target,
          male: male,
          female: female,
          other: other,
          note: desc ? desc.slice(0, 120) : '',
          ignored: ignored,
          isDuplicate: isDuplicate,
          matchedRuleText: matchedRuleText,
          selected: !ignored && !(cfg.skipDuplicates && isDuplicate)
        });
      });
    });

    items.sort((a, b) => a.sortMs - b.sortMs);
    return { ok: true, items: items, calendarErrors: calendarErrors };
  } catch (e) {
    return { ok: false, error: '讀取日曆活動失敗：' + e.message };
  }
}

function importListCalendarEvents(selectedItems) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(12000);
    const list = Array.isArray(selectedItems) ? selectedItems : [];
    if (list.length === 0) return { ok: false, error: '尚未勾選任何要匯入的活動' };

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(SHEET_NAME);
    if (!sheet) return { ok: false, error: `找不到「${SHEET_NAME}」工作表` };

    const headerMap = getHeaderIndexMap_(sheet);
    const lastCol = sheet.getLastColumn();
    const lastDataRow = getLastDataRow_(sheet);
    const startRow = lastDataRow + 1;
    const tsColIdx = headerMap.hasOwnProperty('時間戳記') ? headerMap['時間戳記'] : 0;

    const nowTs = new Date();
    const rowsToWrite = list.map(item => {
      const row = new Array(lastCol).fill('');
      row[tsColIdx] = nowTs;
      const isService = item.option === '相關服務';
      const dataObj = {
        date: item.date,
        studentName: String(item.studentName || '').trim(),
        optionType: isService ? '相關服務' : '個別輔導',
        indivNote: isService ? '' : String(item.note || '').trim(),
        serviceItem: isService ? String(item.serviceItem || '').trim() : '',
        target: isService ? String(item.target || '').trim() : '',
        maleCount: isService ? (Number(item.male) || 0) : '',
        femaleCount: isService ? (Number(item.female) || 0) : '',
        otherCount: isService ? (Number(item.other) || 0) : '',
        note: isService ? String(item.note || '').trim() : ''
      };
      for (const key in dataObj) {
        const colIdx = findColumnIndex_(key, headerMap);
        if (colIdx !== -1) {
          row[colIdx] = (key === 'date') ? parseSheetDate_(dataObj[key]) : dataObj[key];
        }
      }
      return row;
    });

    const neededRows = startRow + rowsToWrite.length - 1;
    if (neededRows > sheet.getMaxRows()) {
      sheet.insertRowsAfter(sheet.getMaxRows(), neededRows - sheet.getMaxRows());
    }

    const targetRange = sheet.getRange(startRow, 1, rowsToWrite.length, lastCol);
    if (lastDataRow >= 3) {
      sheet.getRange(lastDataRow, 1, 1, lastCol).copyTo(
        targetRange,
        SpreadsheetApp.CopyPasteType.PASTE_FORMAT,
        false
      );
    }

    targetRange.setValues(rowsToWrite);
    if (typeof formatListRowRange_ === 'function') {
      formatListRowRange_(targetRange);
    }
    if (typeof sortListSheetByDate_ === 'function') {
      sortListSheetByDate_(sheet);
    }
    SpreadsheetApp.flush();

    if (typeof bumpSheetRevision_ === 'function') {
      bumpSheetRevision_('rev_list');
    }

    return { ok: true, importedCount: rowsToWrite.length };
  } catch (e) {
    return { ok: false, error: '匯入列表失敗：' + e.message };
  } finally {
    lock.releaseLock();
  }
}

function parseCalYmd_(s) {
  const m = String(s || '').trim().match(/^(\d{4})[-\/](\d{1,2})[-\/](\d{1,2})$/);
  if (!m) return null;
  return new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
}
