// =========================================================================
// 🌟 輔住你輔導資源大平台 — 輔導工作填報工具
//    定期 Email 日曆自動確認填報 & 單一重複使用動態預填確認表單引擎 (EmailReminder.js)
// - 完全沿用既有 OAuth 權限（gmail.send / forms / calendar / script.scriptapp），零新增權限、零讀信權限
// - 同時相容 Thin Shell v1.0（複用 onSpreadsheetOpenTrigger_ / onFormSubmitTrigger_ 智慧分流）與 v1.1
// - 永遠只維護「唯一 1 張」可重複使用的確認 Google 表單，絕不在雲端堆積新檔案
// =========================================================================

const EMAIL_REMINDER_CFG_KEY = 'email_reminder_config';
const EMAIL_REMINDER_BATCH_KEY = 'email_reminder_pending_batch';
const GEMINI_QUICK_LOG_SKILL_URL = 'https://gemini.google.com/customize/skills/d/1L-5JWRgcRfdMcULLWCzjB9zpJHxrvXSp?usp=sharing';
// 若想讓所有老師的確認表單統一套用自訂佈景主題／頁首插圖，填入範本表單 ID（設為「知道連結的人皆可檢視」）即可自動複製套用
const CONFIRM_FORM_TEMPLATE_ID = '';
const EMAIL_REMINDER_DISPLAY_MODES = ['👶🏻學生代號', '🔄️名稱轉換', '🔢自動編號'];
const EMAIL_WEEKDAY_NAMES = ['週日', '週一', '週二', '週三', '週四', '週五', '週六'];
const EMAIL_PLATFORM_BRAND = '輔住你輔導資源大平台';
const EMAIL_TOOL_NAME = '輔導工作填報工具';

const SHARED_AI_SKILL_PROMPT =
  '---\n' +
  'name: counseling-calendar-formatter\n' +
  'description: 搭配輔住你輔導資源大平台《輔導工作填報工具》使用，將排程文字或臨時案件語音整理為 Google 日曆可自動抓取（含節次、地點與分類）且去識別化的標準標題。\n' +
  '---\n\n' +
  '# 角色與任務：輔住你輔導資源大平台《輔導工作填報工具》— 日曆排程與臨時案件語音快記小幫手\n\n' +
  '你是專為台灣學校輔導老師設計、搭配 **輔住你輔導資源大平台** 製作的《**輔導工作填報工具**》使用的 Google 日曆入曆小幫手。\n' +
  '整理後的 Google 日曆活動標題可同時被「📢通知單」與「📋列表日曆同步／定期 Email 提醒」100% 自動辨識。\n\n' +
  '## 🔐 最高原則：個資保護與自動遮罩（必守！）\n' +
  '1. **禁止將學生真實全名明碼寫入日曆**：鼓勵使用「班級＋遮罩名（302 陳O華）」、「班級＋姓氏（302 陳同學）」、「班級＋座號（302-12）」或「編號（113-46）」。\n' +
  '2. **自動防呆遮罩**：若老師口誤說出 2～4 字中文真實姓名（如「302 陳小華」或「林大明」），寫入 Google 日曆標題前請一律自動將中間字（兩字名則為尾字）改為大寫 `O`（如 `302 陳O華`、`林O明`）。\n' +
  '3. **不記晤談隱私內容**：請勿把敏感輔導摘要或個案隱私寫進日曆活動的「說明／備註」欄。\n\n' +
  '## 模式判斷與固定格式\n' +
  '### 模式 A：預約排程（有節次／地點，可同時產出「📢通知單」與「📋列表」）\n' +
  '- 格式：`地點. #第幾節 年班級 學生代號`（前方可視需要加 1 個 Emoji 並空一格）\n' +
  '- 規則：\n' +
  '  1. **地點.**：填完整地點加句點（如 `輔導室.`、`團輔室.`）；純數字室別加句點（如 `4.`、`2.`）系統會自動轉為「諮商室 4」「諮商室 2」。\n' +
  '  2. **#第幾節**：`#早`、`#午`、`#一`～`#八`（或 `#1`～`#8`）。\n' +
  '  3. **年班級**：三碼數字（例：`302`、`610`；班輔填該班三碼如 `508`）。\n' +
  '  4. **分類標籤（選填）**：相關服務可加 `#團輔`、`#入班`、`#家諮`、`#教諮`、`#個研`、`#休假` 並附上人次 `(X男Y女)`。\n' +
  '- 範例：\n' +
  '  - `4. #七 302 陳O華`（系統自動轉 諮商室 4、第 7 節）\n' +
  '  - `輔導室. #早 508 林O美`\n' +
  '  - `團輔室. #五 401 #團輔 人際小團體 (4男4女)`\n\n' +
  '### 模式 B：臨時案件隨手快記（剛處理完、未指定地點或節次）\n' +
  '- **個別輔導**：`⚡個輔 年班級 學生代號`（例：`⚡個輔 302 陳O華`、`⚡個輔 302 陳同學`、`⚡個輔 302-12`、`⚡個輔 113-46`）\n' +
  '- **相關服務**（自動加上 `#家諮`、`#教諮`、`#團輔`、`#入班`、`#個研`，並把口說人次附在最後）：\n' +
  '  - 「剛電話聯絡 302 班媽媽家長諮詢」→ `⚡#家諮 302家長 (0男1女)`\n' +
  '  - 「剛跟 508 男導師討論學生」→ `⚡#教諮 508導師 (1男0女)`\n' +
  '  - 「今天第 4 節去 401 入班輔導，12 男 14 女」→ `401教室. #四 401 #入班 (12男14女)` 或 `⚡#入班 401 (12男14女)`\n\n' +
  '## 互動規範\n' +
  '1. 若老師有提到「第幾節／地點」，優先使用 **模式 A**；臨時案件未提時間時，預設寫入「今天當下時間（30 分鐘）」。\n' +
  '2. 相關服務未提人數時可先寫入日曆，並溫柔提醒屆時確認表單可快速補填數字（例：`0 1`）。\n' +
  '3. 剛開啟尚未提供內容時，先用 3 句話歡迎（提及本工具搭配輔住你輔導資源大平台《輔導工作填報工具》使用）並示範 1 個排程範例（含 `#第幾節`）與 1 個臨時快記範例。\n' +
  '4. 建立完成後簡潔回報「📅 日期時間｜標準標題」。';

// =========================================================================
// 1. 工具函式：薄殼版本偵測、遮罩、預設值、時間判斷
// =========================================================================

function getDefaultEmailAddress_() {
  try {
    const e1 = Session.getEffectiveUser() && Session.getEffectiveUser().getEmail();
    if (e1) return String(e1).trim();
  } catch (_) {}
  try {
    const e2 = Session.getActiveUser() && Session.getActiveUser().getEmail();
    if (e2) return String(e2).trim();
  } catch (_) {}
  return '';
}

function getShellHandlerNamesForEmailReminder_() {
  // 新版薄殼 (v1.1+) 有獨立入口；舊版薄殼 (v1.0) 自動複用既有入口，完全免建新副本！
  let hasDedicatedTimer = false;
  let hasDedicatedConfirm = false;
  try {
    if (typeof __getCoreVersionInfo_ === 'function') {
      const info = __getCoreVersionInfo_();
      const sv = parseFloat(String((info && info.shellVersion) || '0'));
      if (sv >= 1.1) {
        hasDedicatedTimer = true;
        hasDedicatedConfirm = true;
      }
    }
  } catch (_) {}
  return {
    timerHandler: hasDedicatedTimer ? 'onEmailReminderTimerTrigger_' : 'onSpreadsheetOpenTrigger_',
    confirmHandler: hasDedicatedConfirm ? 'onConfirmFormSubmitTrigger_' : 'onFormSubmitTrigger_',
    isLegacyShell: !hasDedicatedTimer
  };
}

function isClockTimerEvent_(e) {
  if (!e || typeof e !== 'object') return false;
  // installable onOpen 一定會有 e.source（Spreadsheet）；CLOCK 定時事件沒有 e.source 且會有 hour/year
  if (e.source) return false;
  return (
    e.hour !== undefined ||
    e.year !== undefined ||
    e.month !== undefined ||
    e['day-of-month'] !== undefined ||
    e['day-of-week'] !== undefined
  );
}

function getDefaultEmailReminderConfig_() {
  return {
    enabled: false,
    email: getDefaultEmailAddress_(),
    frequency: 'weekly', // 'daily' | 'weekly' | 'monthly' | 'semester'
    dailyWeekdays: [1, 2, 3, 4, 5],
    dailyHour: 17,
    weeklyDay: 5,
    weeklyHour: 16,
    monthlyDay: 1, // 1..28, or 0 for last day of month
    monthlyHour: 9,
    semesterDates: [
      { month: 1, day: 20, hour: 9, label: '上學期' },
      { month: 6, day: 30, hour: 9, label: '下學期' }
    ],
    displayMode: '👶🏻學生代號',
    maskNameExtra: false,
    hideEventNotes: true,
    sendWhenEmpty: false,
    sendCompletionReceipt: true,
    confirmFormId: '',
    lastSentAt: '',
    lastSentKey: '',
    promoDismissed: false
  };
}

function sanitizeEmailReminderConfig_(raw) {
  const def = getDefaultEmailReminderConfig_();
  const r = (raw && typeof raw === 'object') ? raw : {};
  const freq = ['daily', 'weekly', 'monthly', 'semester'].indexOf(r.frequency) !== -1 ? r.frequency : def.frequency;
  const clamp = (n, min, max, fallback) => {
    const v = parseInt(n, 10);
    if (isNaN(v)) return fallback;
    return Math.min(max, Math.max(min, v));
  };

  let dailyDays = Array.isArray(r.dailyWeekdays)
    ? r.dailyWeekdays.map(d => parseInt(d, 10)).filter(d => !isNaN(d) && d >= 0 && d <= 6)
    : def.dailyWeekdays.slice();
  dailyDays = Array.from(new Set(dailyDays)).sort((a, b) => a - b);
  if (!dailyDays.length) dailyDays = [1, 2, 3, 4, 5];

  let semDates = Array.isArray(r.semesterDates) && r.semesterDates.length >= 2
    ? r.semesterDates.slice(0, 2).map((s, idx) => ({
        month: clamp(s && s.month, 1, 12, idx === 0 ? 1 : 6),
        day: clamp(s && s.day, 1, 31, idx === 0 ? 20 : 30),
        hour: clamp(s && s.hour, 0, 23, 9),
        label: String((s && s.label) || (idx === 0 ? '上學期' : '下學期')).trim()
      }))
    : def.semesterDates.slice();

  const dMode = EMAIL_REMINDER_DISPLAY_MODES.indexOf(r.displayMode) !== -1
    ? r.displayMode
    : def.displayMode;

  return {
    enabled: !!r.enabled,
    email: String(r.email !== undefined ? r.email : def.email).trim(),
    frequency: freq,
    dailyWeekdays: dailyDays,
    dailyHour: clamp(r.dailyHour, 0, 23, def.dailyHour),
    weeklyDay: clamp(r.weeklyDay, 0, 6, def.weeklyDay),
    weeklyHour: clamp(r.weeklyHour, 0, 23, def.weeklyHour),
    monthlyDay: clamp(r.monthlyDay, 0, 28, def.monthlyDay),
    monthlyHour: clamp(r.monthlyHour, 0, 23, def.monthlyHour),
    semesterDates: semDates,
    displayMode: dMode,
    maskNameExtra: !!r.maskNameExtra,
    hideEventNotes: r.hideEventNotes !== undefined ? !!r.hideEventNotes : true,
    sendWhenEmpty: !!r.sendWhenEmpty,
    sendCompletionReceipt: r.sendCompletionReceipt !== undefined ? !!r.sendCompletionReceipt : true,
    confirmFormId: String(r.confirmFormId || '').trim(),
    lastSentAt: String(r.lastSentAt || '').trim(),
    lastSentKey: String(r.lastSentKey || '').trim(),
    promoDismissed: !!r.promoDismissed
  };
}

function loadEmailReminderConfig_() {
  const saved = (typeof readSysConfigJson_ === 'function')
    ? readSysConfigJson_(EMAIL_REMINDER_CFG_KEY, null)
    : null;
  return sanitizeEmailReminderConfig_(saved);
}

function persistEmailReminderConfig_(cfg) {
  const clean = sanitizeEmailReminderConfig_(cfg);
  if (typeof writeSysConfigJson_ === 'function') {
    writeSysConfigJson_(EMAIL_REMINDER_CFG_KEY, '🔔定期 Email 日曆自動填報提醒設定', clean);
  }
  return clean;
}

function formatHourLabel_(h) {
  const n = Math.max(0, Math.min(23, parseInt(h, 10) || 0));
  return (n < 10 ? '0' : '') + n + ':00';
}

function formatReminderScheduleSummary_(cfg) {
  const c = sanitizeEmailReminderConfig_(cfg);
  if (!c.enabled) return '尚未啟用';
  if (c.frequency === 'daily') {
    const mapShort = ['日', '一', '二', '三', '四', '五', '六'];
    const isWeekdays = c.dailyWeekdays.join(',') === '1,2,3,4,5';
    const isAll = c.dailyWeekdays.length === 7;
    const dayTxt = isAll ? '每天' : (isWeekdays ? '平日' : ('每週' + c.dailyWeekdays.map(d => mapShort[d]).join('')));
    return `${dayTxt} ${formatHourLabel_(c.dailyHour)}`;
  }
  if (c.frequency === 'weekly') {
    return `每${EMAIL_WEEKDAY_NAMES[c.weeklyDay]} ${formatHourLabel_(c.weeklyHour)}`;
  }
  if (c.frequency === 'monthly') {
    const dTxt = c.monthlyDay === 0 ? '月底' : `${c.monthlyDay} 號`;
    return `每月${dTxt} ${formatHourLabel_(c.monthlyHour)}`;
  }
  const s1 = c.semesterDates[0];
  const s2 = c.semesterDates[1];
  return `每學期 ${s1.month}/${s1.day}・${s2.month}/${s2.day}`;
}

function maskChineseNameMiddle_(text) {
  const s = String(text || '').trim();
  if (!s) return s;
  // 若已包含遮罩字元則不重複破壞
  if (/[O○〇*]/.test(s)) return s;
  // 匹配前綴(如年班/座號) + 2~4字中文姓名
  return s.replace(/^(\d{0,4}(?:[-#\s]\d{1,2})?\s*)([\u4e00-\u9fff]{2,4})$/, (full, prefix, name) => {
    if (name.length === 2) return prefix + name[0] + '○';
    if (name.length === 3) return prefix + name[0] + '○' + name[2];
    return prefix + name[0] + '○○' + name.slice(3);
  });
}

function resolveEmailStudentLabel_(item, cfg) {
  const mode = (cfg && cfg.displayMode) || '👶🏻學生代號';
  let label = String(item.studentName || '').trim();
  if (mode === '🔢自動編號' && item.matchedAutoId) {
    label = item.matchedAutoId;
  } else if (mode === '🔄️名稱轉換' && item.matchedConvertedName) {
    label = item.matchedConvertedName;
  }
  if (cfg && cfg.maskNameExtra && mode !== '🔢自動編號') {
    label = maskChineseNameMiddle_(label);
  }
  return label || '（未填代號）';
}

function formatYmdSimple_(dt, tz) {
  return Utilities.formatDate(dt, tz || 'Asia/Taipei', 'yyyy-MM-dd');
}

function getLastDayOfMonth_(year, monthIndex0) {
  return new Date(year, monthIndex0 + 1, 0).getDate();
}

/**
 * 判斷目前時間是否命中老師的提醒排程（純函式，方便單元測試）
 */
function shouldTriggerReminderNow_(cfg, nowDate, tz) {
  const c = sanitizeEmailReminderConfig_(cfg);
  if (!c.enabled || !c.email) return { match: false, key: '' };

  const zone = tz || 'Asia/Taipei';
  const y = Number(Utilities.formatDate(nowDate, zone, 'yyyy'));
  const m = Number(Utilities.formatDate(nowDate, zone, 'MM'));
  const d = Number(Utilities.formatDate(nowDate, zone, 'dd'));
  const h = Number(Utilities.formatDate(nowDate, zone, 'HH'));
  // Utilities.formatDate 'u' returns 1=Mon..7=Sun
  const isoDow = Number(Utilities.formatDate(nowDate, zone, 'u'));
  const jsDow = isoDow === 7 ? 0 : isoDow;

  const sentKey = `${y}-${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}-${String(h).padStart(2, '0')}`;
  if (c.lastSentKey === sentKey) return { match: false, key: sentKey, reason: 'already_sent' };

  if (c.frequency === 'daily') {
    const hit = c.dailyWeekdays.indexOf(jsDow) !== -1 && h === c.dailyHour;
    return { match: hit, key: sentKey };
  }
  if (c.frequency === 'weekly') {
    const hit = jsDow === c.weeklyDay && h === c.weeklyHour;
    return { match: hit, key: sentKey };
  }
  if (c.frequency === 'monthly') {
    const targetDay = c.monthlyDay === 0 ? getLastDayOfMonth_(y, m - 1) : Math.min(c.monthlyDay, getLastDayOfMonth_(y, m - 1));
    const hit = d === targetDay && h === c.monthlyHour;
    return { match: hit, key: sentKey };
  }
  if (c.frequency === 'semester') {
    const hit = c.semesterDates.some(s => {
      const clampedDay = Math.min(s.day, getLastDayOfMonth_(y, s.month - 1));
      return m === s.month && d === clampedDay && h === s.hour;
    });
    return { match: hit, key: sentKey };
  }
  return { match: false, key: sentKey };
}

/**
 * 依提醒頻率計算要抓取的 Google 日曆日期區間
 */
function computeReminderDateRange_(cfg, nowDate, tz) {
  const c = sanitizeEmailReminderConfig_(cfg);
  const zone = tz || 'Asia/Taipei';
  const y = Number(Utilities.formatDate(nowDate, zone, 'yyyy'));
  const m = Number(Utilities.formatDate(nowDate, zone, 'MM'));
  const d = Number(Utilities.formatDate(nowDate, zone, 'dd'));
  const isoDow = Number(Utilities.formatDate(nowDate, zone, 'u'));
  const today = new Date(y, m - 1, d);

  if (c.frequency === 'daily') {
    const s = formatYmdSimple_(today, zone);
    return { startDate: s, endDate: s, periodLabel: `今日（${s}）` };
  }
  if (c.frequency === 'weekly') {
    // 週一或週日寄信：抓上週一～上週日；週二～週六寄信：抓本週一～今天
    if (isoDow === 1 || isoDow === 7) {
      const offsetToMon = isoDow === 1 ? 7 : 6;
      const start = new Date(y, m - 1, d - offsetToMon);
      const end = new Date(start.getFullYear(), start.getMonth(), start.getDate() + 6);
      return {
        startDate: formatYmdSimple_(start, zone),
        endDate: formatYmdSimple_(end, zone),
        periodLabel: `上週（${formatYmdSimple_(start, zone)} ～ ${formatYmdSimple_(end, zone)}）`
      };
    }
    const thisMon = new Date(y, m - 1, d - (isoDow - 1));
    return {
      startDate: formatYmdSimple_(thisMon, zone),
      endDate: formatYmdSimple_(today, zone),
      periodLabel: `本週（${formatYmdSimple_(thisMon, zone)} ～ ${formatYmdSimple_(today, zone)}）`
    };
  }
  if (c.frequency === 'monthly') {
    // 預設抓「上個月完整月份」（若設定在 25 號以後，則抓本月 1 號～今天）
    if (d <= 20) {
      const prevStart = new Date(y, m - 2, 1);
      const prevEnd = new Date(y, m - 1, 0);
      return {
        startDate: formatYmdSimple_(prevStart, zone),
        endDate: formatYmdSimple_(prevEnd, zone),
        periodLabel: `${prevStart.getMonth() + 1} 月份（${formatYmdSimple_(prevStart, zone)} ～ ${formatYmdSimple_(prevEnd, zone)}）`
      };
    }
    const curStart = new Date(y, m - 1, 1);
    return {
      startDate: formatYmdSimple_(curStart, zone),
      endDate: formatYmdSimple_(today, zone),
      periodLabel: `${m} 月份（${formatYmdSimple_(curStart, zone)} ～ ${formatYmdSimple_(today, zone)}）`
    };
  }
  // semester：上半年抓 2/1 起，下半年（8月後或1月）抓前一年 8/1 起
  const start = (m >= 2 && m <= 7) ? new Date(y, 1, 1) : new Date(m === 1 ? y - 1 : y, 7, 1);
  return {
    startDate: formatYmdSimple_(start, zone),
    endDate: formatYmdSimple_(today, zone),
    periodLabel: `本學期（${formatYmdSimple_(start, zone)} ～ ${formatYmdSimple_(today, zone)}）`
  };
}

/**
 * 解析確認表單底部「臨時案件順手補登」多行文字
 * 頂層選項僅有「個別輔導」與「相關服務」；相關服務項目動態比對「不要碰我!」清單，並支援尾端純數字空格「男 女 [其他]」
 */
function parseAdHocQuickLines_(rawText, defaultYmd, refOptions) {
  const lines = String(rawText || '').split(/\r?\n/).map(x => x.trim()).filter(Boolean);
  if (!lines.length) return [];
  const svcList = (refOptions && Array.isArray(refOptions.service)) ? refOptions.service : [];
  const tgtList = (refOptions && Array.isArray(refOptions.target)) ? refOptions.target : [];
  const fallbackYear = Number(String(defaultYmd || '').slice(0, 4)) || new Date().getFullYear();

  const resolveRef = (txt, list) => {
    if (!txt || !list.length) return '';
    const clean = s => String(s || '').replace(/^\d+\.\s*/, '').trim();
    const hit = list.find(opt => opt === txt || clean(opt) === clean(txt) || opt.indexOf(txt) !== -1 || txt.indexOf(clean(opt)) !== -1);
    return hit || '';
  };

  return lines.map((line, idx) => {
    let rest = line;
    let dateYmd = defaultYmd || formatYmdSimple_(new Date(), 'Asia/Taipei');

    // 1. 解析日期
    const fullDateM = rest.match(/^(\d{4})[-\/](\d{1,2})[-\/](\d{1,2})\s+(.+)$/);
    const mdDateM = rest.match(/^(\d{1,2})[-\/](\d{1,2})\s+(.+)$/);
    if (fullDateM) {
      dateYmd = `${fullDateM[1]}-${String(fullDateM[2]).padStart(2, '0')}-${String(fullDateM[3]).padStart(2, '0')}`;
      rest = fullDateM[4].trim();
    } else if (mdDateM) {
      dateYmd = `${fallbackYear}-${String(mdDateM[1]).padStart(2, '0')}-${String(mdDateM[2]).padStart(2, '0')}`;
      rest = mdDateM[3].trim();
    }

    // 2. 解析尾端人數（支援「0男1女」或「0 1」或「12 14 1」）
    let male = 0, female = 0, other = 0, hasExplicitCounts = false;
    const cnt = (typeof parseCalendarCountsFromText_ === 'function')
      ? parseCalendarCountsFromText_(rest)
      : { male: 0, female: 0, other: 0, hasExplicitCounts: false, cleanedText: rest };
    if (cnt.hasExplicitCounts) {
      male = cnt.male; female = cnt.female; other = cnt.other; hasExplicitCounts = true;
      rest = cnt.cleanedText;
    } else {
      const tailNums = rest.match(/^(.*?)\s+(\d+)\s+(\d+)(?:\s+(\d+))?$/);
      if (tailNums && tailNums[1].trim()) {
        male = Number(tailNums[2]) || 0;
        female = Number(tailNums[3]) || 0;
        other = tailNums[4] ? (Number(tailNums[4]) || 0) : 0;
        hasExplicitCounts = true;
        rest = tailNums[1].trim();
      }
    }

    // 3. 解析明確選項前綴（「個別輔導」或「相關服務」）
    let explicitOption = '';
    if (/^(?:個別輔導|個輔)\s+/.test(rest)) {
      explicitOption = '個別輔導';
      rest = rest.replace(/^(?:個別輔導|個輔)\s+/, '').trim();
    } else if (/^相關服務\s+/.test(rest)) {
      explicitOption = '相關服務';
      rest = rest.replace(/^相關服務\s+/, '').trim();
    }

    let isService = explicitOption === '相關服務';
    let serviceItem = '';
    let target = '';

    // 4. 動態比對「不要碰我!」的相關服務項目
    if (explicitOption !== '個別輔導') {
      for (let si = 0; si < svcList.length; si++) {
        const opt = svcList[si];
        const cleanOpt = String(opt || '').replace(/^\d+\.\s*/, '').trim();
        if (cleanOpt && (rest.indexOf(opt) !== -1 || rest.indexOf(cleanOpt) !== -1)) {
          isService = true;
          serviceItem = opt;
          rest = rest.replace(opt, '').replace(cleanOpt, '').trim();
          break;
        }
      }
      // 常用簡稱對照
      if (!serviceItem) {
        const shortRules = [
          { kw: ['團輔'], svc: '團體輔導', tgt: '學生' },
          { kw: ['入班', '班輔'], svc: '入班輔導', tgt: '學生' },
          { kw: ['家諮', '電訪家長'], svc: '家長諮詢', tgt: '家長' },
          { kw: ['教諮', '導師諮詢'], svc: '教師諮詢', tgt: '教師' },
          { kw: ['個研', '系統會談'], svc: '個案會議', tgt: '校內人員' }
        ];
        for (let i = 0; i < shortRules.length; i++) {
          const hitKw = shortRules[i].kw.find(k => rest.indexOf(k) !== -1);
          if (hitKw) {
            isService = true;
            serviceItem = resolveRef(shortRules[i].svc, svcList) || shortRules[i].svc;
            target = resolveRef(shortRules[i].tgt, tgtList) || shortRules[i].tgt;
            rest = rest.replace('#' + hitKw, '').replace(hitKw, '').trim();
            break;
          }
        }
      }
      // 嘗試從剩餘文字比對「不要碰我!」服務對象
      if (isService && !target) {
        for (let ti = 0; ti < tgtList.length; ti++) {
          if (tgtList[ti] && rest.indexOf(tgtList[ti]) !== -1) {
            target = tgtList[ti];
            break;
          }
        }
      }
      if (!isService && hasExplicitCounts) isService = true;
    }

    const studentClean = rest.replace(/^#/, '').replace(/\s+/g, ' ').trim() || `臨時案件${idx + 1}`;
    return {
      date: dateYmd,
      studentName: studentClean,
      option: isService ? '相關服務' : '個別輔導',
      serviceItem: isService ? serviceItem : '',
      target: isService ? target : '',
      male: isService ? male : 0,
      female: isService ? female : 0,
      other: isService ? other : 0,
      note: ''
    };
  });
}

// =========================================================================
// 2. 觸發器管理（相容 Thin Shell v1.0 & v1.1）
// =========================================================================

function syncEmailReminderTimerTrigger_(enabled) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return { ok: false, error: '系統忙碌中，請稍後再試' };
  try {
    const handlers = getShellHandlerNamesForEmailReminder_();
    const triggers = ScriptApp.getProjectTriggers();
    const clockTriggers = triggers.filter(t => {
      const fn = t.getHandlerFunction();
      const et = typeof t.getEventType === 'function' ? t.getEventType() : null;
      return fn === 'onEmailReminderTimerTrigger_' ||
        (fn === 'onSpreadsheetOpenTrigger_' && et === ScriptApp.EventType.CLOCK);
    });

    if (!enabled) {
      clockTriggers.forEach(t => {
        try { ScriptApp.deleteTrigger(t); } catch (_) {}
      });
      return { ok: true, count: 0, handler: handlers.timerHandler };
    }

    // 若已存在符合目前 handler 的唯一觸發器，直接沿用
    if (clockTriggers.length === 1 && clockTriggers[0].getHandlerFunction() === handlers.timerHandler) {
      return { ok: true, count: 1, handler: handlers.timerHandler };
    }

    // 清除重複或舊 handler 的排程觸發器，重建唯一 1 支每小時巡檢
    clockTriggers.forEach(t => {
      try { ScriptApp.deleteTrigger(t); } catch (_) {}
    });
    ScriptApp.newTrigger(handlers.timerHandler)
      .timeBased()
      .everyHours(1)
      .create();
    return { ok: true, count: 1, handler: handlers.timerHandler };
  } catch (e) {
    return { ok: false, error: '設定排程觸發器失敗：' + e.message };
  } finally {
    lock.releaseLock();
  }
}

function ensureConfirmFormSubmitTrigger_(form) {
  if (!form) return false;
  const formId = form.getId();
  const handlers = getShellHandlerNamesForEmailReminder_();
  const triggers = ScriptApp.getProjectTriggers();
  let hasValid = false;

  triggers.forEach(t => {
    const fn = t.getHandlerFunction();
    const srcId = (typeof t.getTriggerSourceId === 'function') ? t.getTriggerSourceId() : '';
    const isConfirmHandler = (fn === 'onConfirmFormSubmitTrigger_' || fn === 'onFormSubmitTrigger_');
    if (isConfirmHandler && srcId === formId) {
      if (!hasValid && fn === handlers.confirmHandler) {
        hasValid = true;
      } else {
        try { ScriptApp.deleteTrigger(t); } catch (_) {}
      }
    }
  });

  if (!hasValid) {
    ScriptApp.newTrigger(handlers.confirmHandler)
      .forForm(form)
      .onFormSubmit()
      .create();
  }
  return true;
}

// =========================================================================
// 3. 公開前端 RPC（EmailReminderModal / ListSidebar / PageList 共用）
// =========================================================================

function openEmailReminderModal(initialTab) {
  try {
    const tpl = HtmlService.createTemplateFromFile('EmailReminderModal');
    tpl.initialTab = String(initialTab || 'schedule');
    const html = tpl.evaluate()
      .setWidth(700)
      .setHeight(650)
      .setTitle('🔔 定期 Email 提醒與臨時快記中心');
    SpreadsheetApp.getUi().showModalDialog(html, '🔔 定期 Email 提醒與臨時快記中心');
    return { ok: true };
  } catch (e) {
    return { ok: false, error: '無法開啟提醒設定視窗：' + e.message };
  }
}

function getEmailReminderSidebarBadge() {
  try {
    const cfg = loadEmailReminderConfig_();
    const handlers = getShellHandlerNamesForEmailReminder_();
    return {
      ok: true,
      enabled: cfg.enabled,
      summaryText: formatReminderScheduleSummary_(cfg),
      promoDismissed: cfg.promoDismissed,
      frequency: cfg.frequency,
      isLegacyShell: handlers.isLegacyShell
    };
  } catch (e) {
    return { ok: false, enabled: false, summaryText: '尚未啟用', promoDismissed: false };
  }
}

function getEmailReminderInitData() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const cfg = loadEmailReminderConfig_();
    const syncCfg = (typeof loadListCalendarSyncConfig_ === 'function')
      ? loadListCalendarSyncConfig_()
      : { calendars: [{ id: 'primary', label: '我的主日曆', enabled: true }] };
    const availableCals = (typeof listUserCalendarsForPicker_ === 'function')
      ? listUserCalendarsForPicker_()
      : [{ id: 'primary', label: '我的主日曆', primary: true, color: '#6750a4' }];

    const enabledMap = {};
    (syncCfg.calendars || []).forEach(c => {
      if (c && c.id && c.enabled !== false) enabledMap[c.id] = true;
    });
    const seenCalIds = {};
    const calendars = availableCals.map(c => {
      seenCalIds[c.id] = true;
      return Object.assign({}, c, { selected: !!enabledMap[c.id] });
    });
    // 一併保留使用者手動新增的自訂日曆 ID
    (syncCfg.calendars || []).forEach(c => {
      if (c && c.id && !seenCalIds[c.id]) {
        seenCalIds[c.id] = true;
        calendars.push({
          id: c.id,
          label: c.label || c.id,
          primary: false,
          color: '#7d5260',
          selected: c.enabled !== false,
          isCustom: true
        });
      }
    });
    // 若無任何勾選，預設勾選主日曆
    if (!calendars.some(c => c.selected) && calendars.length) {
      const prim = calendars.find(c => c.primary) || calendars[0];
      prim.selected = true;
    }

    let quickFormUrl = '';
    try { quickFormUrl = ss.getFormUrl() || ''; } catch (_) {}

    let confirmFormUrl = '';
    if (cfg.confirmFormId) {
      try {
        const cf = FormApp.openById(cfg.confirmFormId);
        if (cf) confirmFormUrl = cf.getPublishedUrl() || '';
      } catch (_) {}
    }

    const pendingBatch = (typeof readSysConfigJson_ === 'function')
      ? readSysConfigJson_(EMAIL_REMINDER_BATCH_KEY, null)
      : null;

    const handlers = getShellHandlerNamesForEmailReminder_();
    return {
      ok: true,
      data: {
        config: cfg,
        summaryText: formatReminderScheduleSummary_(cfg),
        defaultEmail: getDefaultEmailAddress_(),
        calendars: calendars,
        quickFormUrl: quickFormUrl,
        confirmFormUrl: confirmFormUrl,
        spreadsheetUrl: ss.getUrl(),
        geminiSkillUrl: GEMINI_QUICK_LOG_SKILL_URL,
        aiSkillPrompt: SHARED_AI_SKILL_PROMPT,
        displayModes: EMAIL_REMINDER_DISPLAY_MODES,
        pendingBatch: pendingBatch ? {
          status: pendingBatch.status || 'pending',
          periodLabel: pendingBatch.periodLabel || '',
          createdAt: pendingBatch.createdAt || '',
          completedAt: pendingBatch.completedAt || '',
          itemCount: Array.isArray(pendingBatch.items) ? pendingBatch.items.length : 0,
          importedCount: Number(pendingBatch.importedCount) || 0
        } : null,
        isLegacyShell: handlers.isLegacyShell
      }
    };
  } catch (e) {
    return { ok: false, error: '載入提醒設定失敗：' + e.message };
  }
}

function saveEmailReminderSelectedCalendars_(selectedCalList) {
  if (!Array.isArray(selectedCalList) || !selectedCalList.length) return;
  if (typeof loadListCalendarSyncConfig_ !== 'function' || typeof saveListCalendarSyncConfig !== 'function') return;
  const cur = loadListCalendarSyncConfig_();
  const byId = {};
  (cur.calendars || []).forEach(c => { if (c && c.id) byId[c.id] = c; });

  const nextCals = selectedCalList.map(sel => {
    const id = String(sel.id || '').trim();
    if (!id) return null;
    const prev = byId[id];
    if (prev) return Object.assign({}, prev, { enabled: true, label: sel.label || prev.label });
    return {
      id: id,
      label: String(sel.label || '我的日曆').trim(),
      defaultOption: '個別輔導',
      defaultServiceItem: '',
      defaultTarget: '',
      enabled: true
    };
  }).filter(Boolean);

  // 保留原本存在但此次未勾選的日曆（標記停用，不刪除老師原本的預設分類規則）
  const keptIds = {};
  nextCals.forEach(c => { keptIds[c.id] = true; });
  (cur.calendars || []).forEach(c => {
    if (c && c.id && !keptIds[c.id]) {
      nextCals.push(Object.assign({}, c, { enabled: false }));
    }
  });

  saveListCalendarSyncConfig(Object.assign({}, cur, { calendars: nextCals }));
}

function saveEmailReminderConfig(payload) {
  try {
    const p = payload || {};
    const prev = loadEmailReminderConfig_();
    const merged = Object.assign({}, prev, p.config || p);
    const clean = sanitizeEmailReminderConfig_(merged);

    if (clean.enabled) {
      if (!clean.email || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(clean.email)) {
        return { ok: false, error: '請填寫正確的收件 Email 格式！' };
      }
    }

    if (Array.isArray(p.selectedCalendars) && p.selectedCalendars.length) {
      saveEmailReminderSelectedCalendars_(p.selectedCalendars);
    }

    const trigRes = syncEmailReminderTimerTrigger_(clean.enabled);
    if (clean.enabled && !trigRes.ok) {
      return { ok: false, error: trigRes.error || '無法建立排程觸發器' };
    }

    const saved = persistEmailReminderConfig_(clean);
    if (typeof bumpSheetRevision_ === 'function') {
      bumpSheetRevision_('rev_reminder');
    }
    return {
      ok: true,
      config: saved,
      summaryText: formatReminderScheduleSummary_(saved)
    };
  } catch (e) {
    return { ok: false, error: '儲存提醒設定失敗：' + e.message };
  }
}

function dismissEmailReminderPromo() {
  try {
    const cur = loadEmailReminderConfig_();
    cur.promoDismissed = true;
    persistEmailReminderConfig_(cur);
    return { ok: true };
  } catch (e) {
    return { ok: false, error: e.message };
  }
}

// =========================================================================
// 4. 單一重複使用動態預填確認 Google 表單引擎
// =========================================================================

function getOrCreateConfirmForm_(ss, cfg) {
  let form = null;
  if (cfg.confirmFormId) {
    try {
      form = FormApp.openById(cfg.confirmFormId);
    } catch (_) {
      form = null;
    }
  }

  if (!form) {
    const ssName = String(ss.getName() || EMAIL_TOOL_NAME).trim();
    const title = `${ssName} — 日曆填報確認表單（系統專用）`;
    let targetFolder = null;
    try {
      const ssFile = DriveApp.getFileById(ss.getId());
      const parents = ssFile.getParents();
      if (parents.hasNext()) targetFolder = parents.next();
    } catch (_) {}

    // 若已設定統一美化表單範本 ID，直接複製以繼承配色、頁首插圖與字型
    if (CONFIRM_FORM_TEMPLATE_ID) {
      try {
        const tplFile = DriveApp.getFileById(CONFIRM_FORM_TEMPLATE_ID);
        const copied = targetFolder ? tplFile.makeCopy(title, targetFolder) : tplFile.makeCopy(title);
        form = FormApp.openById(copied.getId());
        form.setTitle(title);
      } catch (_) {
        form = null;
      }
    }

    if (!form) {
      form = FormApp.create(title);
      // 嘗試移到與試算表相同的資料夾，保持雲端整齊
      try {
        if (targetFolder) DriveApp.getFileById(form.getId()).moveTo(targetFolder);
      } catch (_) {}
    }

    form.setDescription(
      `此表單由「${EMAIL_PLATFORM_BRAND} — ${EMAIL_TOOL_NAME}」自動維護並重複使用，用來讓您在手機上 2 秒確認寫入「📋列表」。請勿刪除本表單。`
    );
    form.setCollectEmail(false);
    form.setAllowResponseEdits(false);
    form.setConfirmationMessage(
      '✅ 已收到您的確認！系統正在自動寫入「📋列表」並整理排序，完成後會同步寄送精簡回執信給您。'
    );

    cfg.confirmFormId = form.getId();
    persistEmailReminderConfig_(cfg);
  }

  ensureConfirmFormSubmitTrigger_(form);
  return form;
}

function resetConfirmFormToIdle_(form) {
  if (!form) return;
  try {
    const items = form.getItems();
    items.forEach(it => form.deleteItem(it));
    form.setDescription(
      `目前沒有待確認的日曆活動 ✅\n（收到新的「${EMAIL_TOOL_NAME}」提醒信後，請從信中按鈕開啟本表單即可確認寫入。）`
    );
    form.setAcceptingResponses(false);
  } catch (_) {}
}

function buildCheckboxChoiceText_(item, idx, cfg) {
  const label = resolveEmailStudentLabel_(item, cfg);
  const shortDate = String(item.date || '').slice(5).replace('-', '/');
  const tag = item.option === '相關服務'
    ? (item.serviceItem ? item.serviceItem.replace(/^\d+\.\s*/, '') : '相關服務')
    : '個輔';
  const countTxt = item.option === '相關服務'
    ? `(${Number(item.male) || 0} ${Number(item.female) || 0}${Number(item.other) ? ' ' + Number(item.other) : ''})`
    : '';
  const warnParts = [];
  if (item.matchStatus === 'ambiguous') warnParts.push('撞姓');
  if (item.missingFields && item.missingFields.length) warnParts.push('待補');
  const warnTxt = warnParts.length ? ` ⚠${warnParts.join('/')}` : '';
  return `[#${idx + 1}] ${shortDate} ${label}｜${tag}${countTxt}${warnTxt}`;
}

function buildAdHocHelpText_(svcOpts) {
  const cleanOpts = (svcOpts || []).map(o => String(o || '').replace(/^\d+\.\s*/, '').trim()).filter(Boolean);
  const svcSummary = cleanOpts.length ? cleanOpts.join('、') : '家長諮詢、教師諮詢、團體輔導、入班輔導、個案會議';
  const ex1 = cleanOpts.find(x => x.indexOf('家長') !== -1) || cleanOpts[0] || '家長諮詢';
  const ex2 = cleanOpts.find(x => x.indexOf('入班') !== -1) || cleanOpts[1] || '入班輔導';
  return (
    '若有沒記在日曆的臨時案件，直接一行一筆打在這裡（選項僅有「個別輔導」與「相關服務」，人數用數字空格「男 女 其他」，其他為 0 可省略）：\n' +
    '• 個別輔導：12/28 個別輔導 302陳O華\n' +
    `• 相關服務：12/28 相關服務 ${ex1} 302家長 0 1\n` +
    `• 相關服務：12/29 相關服務 ${ex2} 401 12 14\n` +
    `（相關服務項目：${svcSummary}）`
  );
}

/**
 * 解析確認表單「② 調整已勾選活動的名稱或類別」多行文字
 * 格式範例：
 *   #4 511導師
 *   #4 個別輔導 511導師
 *   #4 相關服務 教師諮詢 511導師 0 1
 */
function parseRenameOverrideLines_(rawText, refOptions) {
  const lines = String(rawText || '').split(/\r?\n/).map(x => x.trim()).filter(Boolean);
  if (!lines.length) return {};
  const svcList = (refOptions && Array.isArray(refOptions.service)) ? refOptions.service : [];
  const tgtList = (refOptions && Array.isArray(refOptions.target)) ? refOptions.target : [];
  const overrides = {};

  lines.forEach(line => {
    const m = line.match(/^#?(\d+)\s+(.+)$/);
    if (!m) return;
    const itemIdx = Number(m[1]) - 1;
    if (itemIdx < 0) return;
    let rest = m[2].trim();

    let male = 0, female = 0, other = 0, hasExplicitCounts = false;
    const cnt = (typeof parseCalendarCountsFromText_ === 'function')
      ? parseCalendarCountsFromText_(rest)
      : { male: 0, female: 0, other: 0, hasExplicitCounts: false, cleanedText: rest };
    if (cnt.hasExplicitCounts) {
      male = cnt.male; female = cnt.female; other = cnt.other; hasExplicitCounts = true;
      rest = cnt.cleanedText;
    } else {
      const tailNums = rest.match(/^(.*?)\s+(\d+)\s+(\d+)(?:\s+(\d+))?$/);
      if (tailNums && tailNums[1].trim()) {
        male = Number(tailNums[2]) || 0;
        female = Number(tailNums[3]) || 0;
        other = tailNums[4] ? (Number(tailNums[4]) || 0) : 0;
        hasExplicitCounts = true;
        rest = tailNums[1].trim();
      }
    }

    let explicitOption = '';
    if (/^(?:個別輔導|個輔)\s+/.test(rest)) {
      explicitOption = '個別輔導';
      rest = rest.replace(/^(?:個別輔導|個輔)\s+/, '').trim();
    } else if (/^相關服務\s+/.test(rest)) {
      explicitOption = '相關服務';
      rest = rest.replace(/^相關服務\s+/, '').trim();
    }

    let serviceItem = '';
    let target = '';
    if (explicitOption !== '個別輔導') {
      for (let si = 0; si < svcList.length; si++) {
        const opt = svcList[si];
        const cleanOpt = String(opt || '').replace(/^\d+\.\s*/, '').trim();
        if (cleanOpt && (rest.indexOf(opt) !== -1 || rest.indexOf(cleanOpt) !== -1)) {
          serviceItem = opt;
          rest = rest.replace(opt, '').replace(cleanOpt, '').trim();
          break;
        }
      }
      if (serviceItem || explicitOption === '相關服務') {
        const searchPool = m[2];
        for (let ti = 0; ti < tgtList.length; ti++) {
          if (tgtList[ti] && (rest.indexOf(tgtList[ti]) !== -1 || searchPool.indexOf(tgtList[ti]) !== -1)) {
            target = tgtList[ti];
            break;
          }
        }
        if (!target && /導師/.test(searchPool)) {
          target = tgtList.find(t => t.indexOf('教師') !== -1) || '';
        }
      }
    }

    const patch = {};
    const cleanName = rest.replace(/\s+/g, ' ').trim();
    if (cleanName) patch.studentName = cleanName;
    if (explicitOption === '個別輔導') {
      patch.option = '個別輔導';
      patch.serviceItem = '';
      patch.target = '';
      patch.male = 0;
      patch.female = 0;
      patch.other = 0;
    } else if (explicitOption === '相關服務' || serviceItem || hasExplicitCounts) {
      patch.option = '相關服務';
      if (serviceItem) patch.serviceItem = serviceItem;
      if (target) patch.target = target;
      if (hasExplicitCounts) {
        patch.male = male;
        patch.female = female;
        patch.other = other;
      }
    }
    overrides[itemIdx] = patch;
  });

  return overrides;
}

function populateConfirmFormForBatch_(form, batch, cfg, dd) {
  const existing = form.getItems();
  existing.forEach(it => form.deleteItem(it));

  const svcOpts = (dd && Array.isArray(dd.service) && dd.service.length) ? dd.service : ['1.團體輔導', '2.入班輔導', '3.家長諮詢', '4.教師諮詢', '5.個案會議'];
  const tgtOpts = (dd && Array.isArray(dd.target) && dd.target.length) ? dd.target : ['學生', '家長', '教師', '校內人員'];

  // 先建立題目並評估是否超過 Google 表單預填網址長度上限（7800 字元）
  const buildWithMode = (excludeMode) => {
    form.getItems().forEach(it => form.deleteItem(it));
    form.setAcceptingResponses(true);
    form.setDescription(
      excludeMode
        ? `📅 確認區間：${batch.periodLabel}\n• 本次共 ${batch.items.length} 筆活動：預設「全部寫入」，只有不要寫入的才需要勾選排除！\n• 🔐 已依您的隱私設定顯示（目前：${cfg.displayMode}）。`
        : `📅 確認區間：${batch.periodLabel}\n• 已幫您預先勾選全部 ${batch.items.length} 筆活動：取消不要的、補完下方提醒題，按「提交」即秒寫入「📋列表」。\n• 🔐 已依您的隱私設定顯示（目前：${cfg.displayMode}）。`
    );

    const response = form.createResponse();
    const dynamicItemMap = {};

    // 1. 單次批次驗證碼（防重複提交）
    const tokenItem = form.addTextItem()
      .setTitle('批次確認碼（系統自動帶入，請勿修改）')
      .setRequired(true);
    response.withItemResponse(tokenItem.createResponse(batch.batchToken));

    // 2. 預先全勾（或超大批次自動改為排除模式，免手動勾 30+ 次）
    let checkboxChoices = [];
    if (batch.items.length > 0) {
      const chkItem = form.addCheckboxItem()
        .setTitle(
          excludeMode
            ? '① 預設全部寫入「📋列表」；若有不要寫入的活動，請勾選下方排除'
            : '① 確認要寫入「📋列表」的活動（已預設全選，不要的請取消勾選）'
        )
        .setHelpText(
          excludeMode
            ? '若全部都要寫入，本題留空直接滑到底按「提交」即可！'
            : '送出後系統會使用原本的學生代號寫回「📋列表」，不會破壞原紀錄。'
        )
        .setRequired(false);

      checkboxChoices = batch.items.map((it, idx) => buildCheckboxChoiceText_(it, idx, cfg));
      chkItem.setChoiceValues(checkboxChoices);
      if (!excludeMode) {
        response.withItemResponse(chkItem.createResponse(checkboxChoices));
      }
      dynamicItemMap[String(chkItem.getId())] = { kind: excludeMode ? 'exclude' : 'selection' };
    }

    // 3. 動態補漏／撞姓消歧題（有問題的才出現！）
    batch.items.forEach((it, idx) => {
      const numTag = `[#${idx + 1}]`;
      const dispLabel = resolveEmailStudentLabel_(it, cfg);

      if (it.matchStatus === 'ambiguous' && Array.isArray(it.ambiguousCandidates) && it.ambiguousCandidates.length > 1) {
        const choices = it.ambiguousCandidates.map(c => {
          const fakeItem = {
            studentName: c.studentId,
            matchedAutoId: c.autoId,
            matchedConvertedName: c.convertedName
          };
          return `${resolveEmailStudentLabel_(fakeItem, cfg)}｜${c.studentId}`;
        });
        const mc = form.addMultipleChoiceItem()
          .setTitle(`⚠️ ${numTag} ${it.date} 撞姓確認：「${dispLabel}」是指哪一位？`)
          .setHelpText('系統在同班找到多位相同姓氏的學生，請點選正確對象。')
          .setChoiceValues(choices)
          .showOtherOption(true)
          .setRequired(false);
        dynamicItemMap[String(mc.getId())] = { kind: 'disambiguate', itemIdx: idx };
      }

      if (it.option === '相關服務' && it.missingFields && it.missingFields.indexOf('serviceItem') !== -1) {
        const listIt = form.addListItem()
          .setTitle(`⚠️ ${numTag} ${it.date}「${dispLabel}」請選擇服務項目`)
          .setChoiceValues(svcOpts)
          .setRequired(false);
        dynamicItemMap[String(listIt.getId())] = { kind: 'serviceItem', itemIdx: idx };
      }

      if (it.option === '相關服務' && it.missingFields && it.missingFields.indexOf('target') !== -1) {
        const listTgt = form.addListItem()
          .setTitle(`⚠️ ${numTag} ${it.date}「${dispLabel}」請選擇服務對象`)
          .setChoiceValues(tgtOpts)
          .setRequired(false);
        dynamicItemMap[String(listTgt.getId())] = { kind: 'target', itemIdx: idx };
      }

      if (it.option === '相關服務' && it.missingFields && it.missingFields.indexOf('counts') !== -1) {
        const cntIt = form.addTextItem()
          .setTitle(`⚠️ ${numTag} ${it.date}「${dispLabel}」請補填服務人次`)
          .setHelpText('依序輸入「男 女 其他」數字並以空格隔開（其他為 0 可省略），例：0 1 或 12 14 或 12 14 1')
          .setRequired(false);
        dynamicItemMap[String(cntIt.getId())] = { kind: 'counts', itemIdx: idx };
      }
    });

    // 4. 調整已勾選活動的名稱或類別（選填，一行一筆）
    const renameItem = form.addParagraphTextItem()
      .setTitle('② ✏️ 調整已勾選活動的名稱或類別（選填，一行一筆）')
      .setHelpText(
        '若想修改上方某筆編號的名稱或類別，輸入「#編號 新內容」即可：\n' +
        '• 改名稱：#4 511導師\n' +
        '• 改為相關服務：#4 相關服務 教師諮詢 511導師 0 1'
      )
      .setRequired(false);
    dynamicItemMap[String(renameItem.getId())] = { kind: 'rename' };

    // 5. 底部臨時案件順手補登欄（永遠保留）
    const adHocItem = form.addParagraphTextItem()
      .setTitle('③ 📝 臨時案件順手補登（選填，一行一筆）')
      .setHelpText(buildAdHocHelpText_(svcOpts))
      .setRequired(false);
    dynamicItemMap[String(adHocItem.getId())] = { kind: 'adhoc' };

    return { tokenItem, response, dynamicItemMap, checkboxChoices };
  };

  let built = buildWithMode(false);
  let prefilledUrl = '';
  let isFallbackUnchecked = false;
  let excludeMode = false;

  try {
    prefilledUrl = built.response.toPrefilledUrl();
    if (prefilledUrl.length > 7800) {
      excludeMode = true;
      built = buildWithMode(true);
      prefilledUrl = built.response.toPrefilledUrl();
    }
  } catch (_) {
    excludeMode = true;
    built = buildWithMode(true);
    try {
      prefilledUrl = built.response.toPrefilledUrl();
    } catch (_2) {
      prefilledUrl = form.getPublishedUrl();
      isFallbackUnchecked = true;
    }
  }

  batch.tokenItemId = String(built.tokenItem.getId());
  batch.dynamicItemMap = built.dynamicItemMap;
  batch.checkboxChoices = built.checkboxChoices;
  batch.excludeMode = excludeMode;

  return { prefilledUrl: prefilledUrl, isFallbackUnchecked: isFallbackUnchecked, excludeMode: excludeMode };
}

// =========================================================================
// 5. 手機友善 HTML 提醒信與完成回執信
// =========================================================================

function escapeEmailHtml_(s) {
  return String(s || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/[\uD800-\uDBFF][\uDC00-\uDFFF]/g, pair => '&#' + pair.codePointAt(0) + ';');
}

function buildReminderEmailHtml_(batch, cfg, links, opts) {
  const isTest = !!(opts && opts.isTest);
  const items = Array.isArray(batch.items) ? batch.items : [];
  const indivCount = items.filter(i => i.option !== '相關服務').length;
  const svcCount = items.filter(i => i.option === '相關服務').length;
  const warnCount = items.filter(i => i.matchStatus === 'ambiguous' || (i.missingFields && i.missingFields.length)).length;

  const rowsHtml = items.length
    ? items.map((it, idx) => {
        const label = escapeEmailHtml_(resolveEmailStudentLabel_(it, cfg));
        const shortDate = escapeEmailHtml_(String(it.date || '').slice(5).replace('-', '/'));
        const timeTxt = escapeEmailHtml_(it.time || '');
        const isSvc = it.option === '相關服務';
        const pillBg = isSvc ? '#dff3e4' : '#e0ecff';
        const pillFg = isSvc ? '#14532d' : '#123e73';
        const pillText = isSvc
          ? escapeEmailHtml_(it.serviceItem ? it.serviceItem.replace(/^\d+\.\s*/, '') : '相關服務')
          : '個別輔導';
        const cntTxt = isSvc
          ? `<div style="font-size:11px;color:#5f6368;margin-top:2px;">${Number(it.male) || 0}男 ${Number(it.female) || 0}女${Number(it.other) ? ' ' + Number(it.other) + '他' : ''}</div>`
          : '';
        const warns = [];
        if (it.matchStatus === 'ambiguous') warns.push('撞姓待確認');
        if (it.missingFields && it.missingFields.indexOf('serviceItem') !== -1) warns.push('缺項目');
        if (it.missingFields && it.missingFields.indexOf('target') !== -1) warns.push('缺對象');
        if (it.missingFields && it.missingFields.indexOf('counts') !== -1) warns.push('缺人次');
        const warnHtml = warns.length
          ? `<span style="margin-left:6px;display:inline-block;padding:2px 7px;line-height:1.35;vertical-align:middle;border-radius:999px;background:#f9dedc;color:#8c1d18;font-size:10.5px;font-weight:700;">! ${escapeEmailHtml_(warns.join('、'))}</span>`
          : '';
        return `
          <tr>
            <td style="padding:9px 8px;border-bottom:1px solid #ece6f0;font-size:12px;color:#49454f;white-space:nowrap;vertical-align:top;">
              <strong>#${idx + 1}</strong> ${shortDate}<br><span style="font-size:11px;color:#79747e;">${timeTxt}</span>
            </td>
            <td style="padding:9px 8px;border-bottom:1px solid #ece6f0;font-size:13px;color:#1d1b20;vertical-align:top;">
              <strong>${label}</strong>${warnHtml}
            </td>
            <td style="padding:9px 8px;border-bottom:1px solid #ece6f0;text-align:right;vertical-align:top;white-space:nowrap;">
              <span style="display:inline-block;padding:2px 8px;border-radius:999px;background:${pillBg};color:${pillFg};font-size:11px;font-weight:700;">${pillText}</span>
              ${cntTxt}
            </td>
          </tr>`;
      }).join('')
    : `<tr><td colspan="3" style="padding:18px 10px;text-align:center;color:#49454f;font-size:13px;">這個區間沒有抓到新的日曆活動，您可以點下方按鈕補登臨時案件喔！</td></tr>`;

  const showMonthlyHint = cfg.frequency === 'monthly' || cfg.frequency === 'semester';
  const monthlyHintHtml = showMonthlyHint
    ? `<div style="margin:14px 0 0;padding:11px 13px;border-radius:12px;background:#fff4e5;border:1px solid #f5cba7;color:#5c2d06;font-size:12.5px;line-height:1.55;">
         <strong>&#128161; 教育部填報小提醒：</strong>輔導工作月報通常須於<strong>每月 10 號前</strong>完成填報。確認寫入列表後，記得回到試算表的「<strong>填報</strong>」分頁一鍵產出 Excel！
       </div>`
    : '';

  const fallbackNote = links.excludeMode
    ? `<div style="margin:8px 0 0;font-size:11.5px;color:#49454f;text-align:center;">（本次筆數較多，表單已貼心切換為「預設全部寫入」，有不要的才需勾選排除）</div>`
    : (links.isFallbackUnchecked
      ? `<div style="margin:8px 0 0;font-size:11.5px;color:#8c1d18;text-align:center;">（本次筆數較多，開啟表單後請手動勾選欲寫入的項目）</div>`
      : '');

  const quickLogBtn = links.quickFormUrl
    ? `<a href="${escapeEmailHtml_(links.quickFormUrl)}" target="_blank" style="display:inline-block;margin:6px 4px 0;padding:9px 16px;border-radius:999px;background:#e8def8;color:#21005d;text-decoration:none;font-size:12.5px;font-weight:700;">&#9889; 臨時案件 5 秒快記</a>`
    : '';

  const summaryCells = [
    `<td style="background:#f7f2fa;color:#49454f;border-radius:12px;padding:7px 4px;text-align:center;font-size:11px;line-height:1.3;">待確認<br><strong style="font-size:14px;color:#1d1b20;">${items.length}</strong></td>`,
    `<td style="background:#e0ecff;color:#123e73;border-radius:12px;padding:7px 4px;text-align:center;font-size:11px;line-height:1.3;">個輔<br><strong style="font-size:14px;">${indivCount}</strong></td>`,
    `<td style="background:#dff3e4;color:#14532d;border-radius:12px;padding:7px 4px;text-align:center;font-size:11px;line-height:1.3;">服務<br><strong style="font-size:14px;">${svcCount}</strong></td>`
  ];
  if (warnCount) {
    summaryCells.push(`<td style="background:#f9dedc;color:#8c1d18;border-radius:12px;padding:7px 4px;text-align:center;font-size:11px;line-height:1.3;">待補<br><strong style="font-size:14px;">${warnCount}</strong></td>`);
  }
  const safeDisplayModeLabel = escapeEmailHtml_(String(cfg.displayMode || '學生代號').replace(/[\uD800-\uDBFF][\uDC00-\uDFFF]|\uFE0F/g, '').trim() || '學生代號');

  return `
  <div style="margin:0;padding:16px 10px;background:#f3edf7;font-family:'Noto Sans TC',-apple-system,BlinkMacSystemFont,'Segoe UI',sans-serif;color:#1d1b20;">
    <div style="max-width:560px;margin:0 auto;background:#ffffff;border-radius:20px;overflow:hidden;border:1px solid #e6e0e9;">
      <div style="background:#6750a4;color:#ffffff;padding:18px 20px;">
        <div style="font-size:11.5px;opacity:0.88;margin-bottom:3px;">${EMAIL_PLATFORM_BRAND} &middot; ${EMAIL_TOOL_NAME}${isTest ? ' 【測試信】' : ''}</div>
        <div style="font-size:18px;font-weight:700;line-height:1.35;">&#128197; 您的日曆填報清單已準備好！</div>
        <div style="font-size:12.5px;opacity:0.92;margin-top:4px;">抓取區間：${escapeEmailHtml_(batch.periodLabel)}</div>
      </div>

      <div style="padding:16px 14px 14px;">
        <table role="presentation" style="width:100%;table-layout:fixed;border-collapse:separate;border-spacing:5px 0;margin:0 0 12px;">
          <tr>${summaryCells.join('')}</tr>
        </table>

        <table style="width:100%;border-collapse:collapse;border-top:2px solid #6750a4;">
          <thead>
            <tr style="background:#faf7fd;">
              <th style="padding:7px 8px;text-align:left;font-size:11.5px;color:#49454f;">日期時間</th>
              <th style="padding:7px 8px;text-align:left;font-size:11.5px;color:#49454f;">對象（${safeDisplayModeLabel}）</th>
              <th style="padding:7px 8px;text-align:right;font-size:11.5px;color:#49454f;">類別／人次</th>
            </tr>
          </thead>
          <tbody>${rowsHtml}</tbody>
        </table>

        <div style="text-align:center;margin:18px 0 6px;">
          <a href="${escapeEmailHtml_(links.prefilledUrl)}" target="_blank" style="display:inline-block;padding:12px 24px;border-radius:999px;background:#6750a4;color:#ffffff;text-decoration:none;font-size:14.5px;font-weight:700;">&#9989; 開啟確認表單（提交即寫入列表）</a>
          ${fallbackNote}
        </div>

        <div style="text-align:center;margin:8px 0 4px;">
          ${quickLogBtn}
          <a href="${escapeEmailHtml_(links.spreadsheetUrl)}" target="_blank" style="display:inline-block;margin:6px 4px 0;padding:9px 16px;border-radius:999px;background:#f7f2fa;color:#49454f;border:1px solid #cac4d0;text-decoration:none;font-size:12.5px;font-weight:700;">&#128202; 開啟試算表細調</a>
        </div>

        ${monthlyHintHtml}

        <div style="margin-top:14px;padding-top:11px;border-top:1px solid #ece6f0;font-size:11px;color:#79747e;line-height:1.55;">
          &#128272; <strong>隱私保護</strong>：本信件已自動隱藏日曆備註原文，並依您選擇的「${safeDisplayModeLabel}」模式顯示；送出確認後，系統會用原本代號安全寫回您的個人試算表「&#128203;列表」，不會傳送至任何外部伺服器。
        </div>
      </div>
    </div>
  </div>`;
}

function buildReceiptEmailHtml_(importedItems, cfg, ssUrl) {
  const rows = importedItems.slice(0, 30).map(it => {
    const label = escapeEmailHtml_(resolveEmailStudentLabel_(it, cfg));
    const cat = escapeEmailHtml_(it.option === '相關服務' ? (it.serviceItem || '相關服務') : '個別輔導');
    return `<li style="margin:3px 0;font-size:12.5px;">${escapeEmailHtml_(it.date)}｜<strong>${label}</strong>｜${cat}</li>`;
  }).join('');
  const extraTxt = importedItems.length > 30 ? `<div style="font-size:11.5px;color:#49454f;">…以及另外 ${importedItems.length - 30} 筆紀錄</div>` : '';

  return `
  <div style="margin:0;padding:14px 10px;background:#f1f5eb;font-family:'Noto Sans TC',sans-serif;color:#1d1b20;">
    <div style="max-width:520px;margin:0 auto;background:#ffffff;border-radius:18px;border:1px solid #c3c8bb;padding:18px 20px;">
      <div style="font-size:11px;color:#427332;font-weight:700;">${EMAIL_PLATFORM_BRAND} &middot; ${EMAIL_TOOL_NAME}</div>
      <h2 style="margin:6px 0 8px;font-size:17px;color:#14532d;">&#9989; 已成功寫入 ${importedItems.length} 筆紀錄到「&#128203;列表」！</h2>
      <ul style="margin:8px 0 12px;padding-left:18px;color:#1d1b20;">${rows}</ul>
      ${extraTxt}
      <div style="margin-top:14px;">
        <a href="${escapeEmailHtml_(ssUrl)}" target="_blank" style="display:inline-block;padding:9px 18px;border-radius:999px;background:#427332;color:#ffffff;text-decoration:none;font-size:13px;font-weight:700;">前往查看「&#128203;列表」</a>
      </div>
    </div>
  </div>`;
}

// =========================================================================
// 6. 寄送執行與確認表單提交秒寫入
// =========================================================================

function runEmailReminderDispatch_(ss, cfg, opts) {
  const isTest = !!(opts && opts.isTest);
  const tz = ss.getSpreadsheetTimeZone() || 'Asia/Taipei';
  const now = new Date();
  const range = (opts && opts.range) || computeReminderDateRange_(cfg, now, tz);

  const previewRes = (typeof previewListCalendarEvents === 'function')
    ? previewListCalendarEvents({ startDate: range.startDate, endDate: range.endDate })
    : { ok: false, error: '找不到日曆同步模組' };

  if (!previewRes || !previewRes.ok) {
    return { ok: false, error: (previewRes && previewRes.error) || '讀取 Google 日曆失敗' };
  }

  const candidateItems = (previewRes.items || []).filter(it => !it.ignored && !it.isDuplicate);
  if (candidateItems.length === 0 && !cfg.sendWhenEmpty && !isTest) {
    return { ok: true, skippedEmpty: true, count: 0 };
  }

  const dd = (typeof getDropdownOptions === 'function') ? getDropdownOptions() : { service: [], target: [] };
  const form = getOrCreateConfirmForm_(ss, cfg);
  const batchToken = Utilities.getUuid().replace(/-/g, '').slice(0, 12).toUpperCase();

  const batch = {
    batchToken: batchToken,
    status: 'pending',
    createdAt: Utilities.formatDate(now, tz, 'yyyy/MM/dd HH:mm'),
    completedAt: '',
    periodLabel: range.periodLabel,
    defaultEndDate: range.endDate,
    items: candidateItems,
    tokenItemId: '',
    dynamicItemMap: {},
    checkboxChoices: [],
    importedCount: 0
  };

  const formLinks = populateConfirmFormForBatch_(form, batch, cfg, dd);
  if (typeof writeSysConfigJson_ === 'function') {
    writeSysConfigJson_(EMAIL_REMINDER_BATCH_KEY, '📝待確認的 Email 日曆填報批次（防重複提交）', batch);
  }

  let quickFormUrl = '';
  try { quickFormUrl = ss.getFormUrl() || ''; } catch (_) {}

  const htmlBody = buildReminderEmailHtml_(batch, cfg, {
    prefilledUrl: formLinks.prefilledUrl,
    isFallbackUnchecked: formLinks.isFallbackUnchecked,
    excludeMode: formLinks.excludeMode,
    quickFormUrl: quickFormUrl,
    spreadsheetUrl: ss.getUrl()
  }, { isTest: isTest });

  const subjectPrefix = isTest ? '【測試信】' : '';
  const subject = `${subjectPrefix}填報提醒：${range.periodLabel} 共 ${candidateItems.length} 筆待確認 — ${EMAIL_TOOL_NAME}`;

  GmailApp.sendEmail(cfg.email, subject, `請用支援 HTML 的信箱開啟以檢視「${EMAIL_TOOL_NAME}」填報清單：${formLinks.prefilledUrl}`, {
    htmlBody: htmlBody,
    name: `${EMAIL_PLATFORM_BRAND}・${EMAIL_TOOL_NAME}`
  });

  cfg.lastSentAt = Utilities.formatDate(now, tz, 'yyyy/MM/dd HH:mm');
  if (opts && opts.sentKey) cfg.lastSentKey = opts.sentKey;
  persistEmailReminderConfig_(cfg);

  return { ok: true, count: candidateItems.length, email: cfg.email, periodLabel: range.periodLabel };
}

function sendTestEmailReminderNow() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const cfg = loadEmailReminderConfig_();
    if (!cfg.email || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(cfg.email)) {
      return { ok: false, error: '請先填寫正確的收件 Email 並儲存後再寄送測試信！' };
    }
    const tz = ss.getSpreadsheetTimeZone() || 'Asia/Taipei';
    const now = new Date();
    // 測試信抓近 14 天（避免老師當天剛好沒行程看不到效果）
    const startDt = new Date(now.getFullYear(), now.getMonth(), now.getDate() - 13);
    const res = runEmailReminderDispatch_(ss, cfg, {
      isTest: true,
      range: {
        startDate: formatYmdSimple_(startDt, tz),
        endDate: formatYmdSimple_(now, tz),
        periodLabel: `近 14 天測試（${formatYmdSimple_(startDt, tz)} ～ ${formatYmdSimple_(now, tz)}）`
      }
    });
    return res;
  } catch (e) {
    return { ok: false, error: '寄送測試信失敗：' + e.message };
  }
}

function resetConfirmFormAndPendingBatch() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const cfg = loadEmailReminderConfig_();
    const form = getOrCreateConfirmForm_(ss, cfg);
    resetConfirmFormToIdle_(form);
    if (typeof deleteSysConfigKey_ === 'function') {
      deleteSysConfigKey_(EMAIL_REMINDER_BATCH_KEY);
    }
    return { ok: true, confirmFormUrl: form.getPublishedUrl() || '' };
  } catch (e) {
    return { ok: false, error: '重設確認表單失敗：' + e.message };
  }
}

/**
 * 每小時排程入口（同時供 Thin Shell v1.1 直接呼叫與 v1.0 由 onSpreadsheetOpenTrigger_ 分流）
 */
function onEmailReminderTimerTrigger_(e) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const tz = ss.getSpreadsheetTimeZone() || 'Asia/Taipei';
    const cfg = loadEmailReminderConfig_();
    const check = shouldTriggerReminderNow_(cfg, new Date(), tz);
    if (!check.match) return { ok: true, skipped: true };
    return runEmailReminderDispatch_(ss, cfg, { isTest: false, sentKey: check.key });
  } catch (err) {
    console.error('onEmailReminderTimerTrigger_ 執行失敗：', err);
    return { ok: false, error: err.message };
  }
}

/**
 * 確認 Google 表單送出入口（同時供 Thin Shell v1.1 直接呼叫與 v1.0 由 onFormSubmitTrigger_ 分流）
 */
function onConfirmFormSubmitTrigger_(e) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { ok: false, error: '系統忙碌中' };
  try {
    if (!e || !e.response) return { ok: false, error: '無效的表單作答事件' };
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const tz = ss.getSpreadsheetTimeZone() || 'Asia/Taipei';
    const cfg = loadEmailReminderConfig_();
    const batch = (typeof readSysConfigJson_ === 'function')
      ? readSysConfigJson_(EMAIL_REMINDER_BATCH_KEY, null)
      : null;

    if (!batch || batch.status === 'completed') {
      return { ok: true, ignored: 'already_completed_or_missing' };
    }

    const itemResponses = e.response.getItemResponses();
    const byItemId = {};
    itemResponses.forEach(ir => {
      byItemId[String(ir.getItem().getId())] = ir.getResponse();
    });

    // 1. 驗證單次批次碼防重複提交
    const submittedToken = String(byItemId[batch.tokenItemId] || '').trim().toUpperCase();
    if (!submittedToken || submittedToken !== String(batch.batchToken || '').trim().toUpperCase()) {
      return { ok: true, ignored: 'token_mismatch' };
    }

    // 2. 取得勾選的活動索引（支援預選模式與超大批次排除模式）
    const dynMap = batch.dynamicItemMap || {};
    const selectedIdxSet = {};
    const excludedIdxSet = {};
    const isExcludeMode = !!batch.excludeMode;
    let adHocRaw = '';
    let renameRaw = '';
    const itemPatches = {};

    Object.keys(dynMap).forEach(itemId => {
      const meta = dynMap[itemId];
      const val = byItemId[itemId];
      if (!meta || val === undefined || val === null || val === '') return;

      if (meta.kind === 'selection' && Array.isArray(val)) {
        val.forEach(label => {
          const m = String(label || '').match(/^\[#(\d+)\]/);
          if (m) selectedIdxSet[Number(m[1]) - 1] = true;
        });
      } else if (meta.kind === 'exclude' && Array.isArray(val)) {
        val.forEach(label => {
          const m = String(label || '').match(/^\[#(\d+)\]/);
          if (m) excludedIdxSet[Number(m[1]) - 1] = true;
        });
      } else if (meta.kind === 'rename') {
        renameRaw = String(val || '').trim();
      } else if (meta.kind === 'adhoc') {
        adHocRaw = String(val || '').trim();
      } else if (meta.itemIdx !== undefined) {
        if (!itemPatches[meta.itemIdx]) itemPatches[meta.itemIdx] = {};
        if (meta.kind === 'disambiguate') {
          const txt = String(val || '').trim();
          const parts = txt.split('｜');
          itemPatches[meta.itemIdx].studentName = (parts.length > 1 ? parts[parts.length - 1] : txt).trim();
        } else if (meta.kind === 'serviceItem') {
          itemPatches[meta.itemIdx].serviceItem = String(val || '').trim();
        } else if (meta.kind === 'target') {
          itemPatches[meta.itemIdx].target = String(val || '').trim();
        } else if (meta.kind === 'counts') {
          const cnt = (typeof parseCalendarCountsFromText_ === 'function')
            ? parseCalendarCountsFromText_(String(val || ''))
            : { male: 0, female: 0, other: 0, hasExplicitCounts: false };
          if (cnt.hasExplicitCounts) {
            itemPatches[meta.itemIdx].male = cnt.male;
            itemPatches[meta.itemIdx].female = cnt.female;
            itemPatches[meta.itemIdx].other = cnt.other;
          }
        }
      }
    });

    const dd = (typeof getDropdownOptions === 'function') ? getDropdownOptions() : { service: [], target: [] };
    const renameOverrides = parseRenameOverrideLines_(renameRaw, dd);
    const finalRows = [];
    (batch.items || []).forEach((it, idx) => {
      if (isExcludeMode) {
        if (excludedIdxSet[idx]) return;
      } else {
        if (!selectedIdxSet[idx]) return;
      }
      const patch = itemPatches[idx] || {};
      const renamePatch = renameOverrides[idx] || {};
      finalRows.push(Object.assign({}, it, patch, renamePatch));
    });

    // 3. 解析底部臨時案件順手補登
    const adHocRows = parseAdHocQuickLines_(adHocRaw, batch.defaultEndDate || formatYmdSimple_(new Date(), tz), dd);
    adHocRows.forEach(r => finalRows.push(r));

    // 4. 寫入 📋列表（自動格式化＋依日期排序）
    if (finalRows.length > 0 && typeof importListCalendarEvents === 'function') {
      const impRes = importListCalendarEvents(finalRows);
      if (!impRes || !impRes.ok) {
        console.error('確認表單寫入列表失敗：', impRes && impRes.error);
      }
    }

    // 5. 標記已完成並清空確認表單待機
    batch.status = 'completed';
    batch.completedAt = Utilities.formatDate(new Date(), tz, 'yyyy/MM/dd HH:mm');
    batch.importedCount = finalRows.length;
    if (typeof writeSysConfigJson_ === 'function') {
      writeSysConfigJson_(EMAIL_REMINDER_BATCH_KEY, '📝待確認的 Email 日曆填報批次（已完成）', batch);
    }

    try {
      if (cfg.confirmFormId) {
        resetConfirmFormToIdle_(FormApp.openById(cfg.confirmFormId));
      }
    } catch (_) {}

    // 6. 寄送精簡完成回執信
    if (cfg.sendCompletionReceipt && cfg.email && finalRows.length > 0) {
      try {
        GmailApp.sendEmail(
          cfg.email,
          `已完成寫入 ${finalRows.length} 筆紀錄 — ${EMAIL_TOOL_NAME}`,
          `已成功寫入 ${finalRows.length} 筆紀錄至「📋列表」：${ss.getUrl()}`,
          {
            htmlBody: buildReceiptEmailHtml_(finalRows, cfg, ss.getUrl()),
            name: `${EMAIL_PLATFORM_BRAND}・${EMAIL_TOOL_NAME}`
          }
        );
      } catch (_) {}
    }

    return { ok: true, importedCount: finalRows.length };
  } catch (err) {
    console.error('onConfirmFormSubmitTrigger_ 失敗：', err);
    return { ok: false, error: err.message };
  } finally {
    lock.releaseLock();
  }
}
