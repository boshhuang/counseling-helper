/**
 * 📢通知 工作表側邊欄、動態節次拖拉排課工作台、Google 日曆同步（Calendar v3）與 A4 通知單列印（v6.4）
 * - 動態偵測並支援擴充課表節次（早自修～第7節，並可自動／手動擴充第8～12節）
 * - 支援解析日曆活動格式「諮商室. #第幾節 年班級 姓名」（例：4. #七 302 陳小華）
 * - 徹底修復 Emoji 切字產生 ?／?? 與截斷問題（不再讀取工作表舊 LEFT/MID 公式欄）
 * - 將使用者調校後之版面與插圖參數設為預設樣式，每次拖曳／微調皆寫入 ⚙️系統設定
 */

var NOTICE_SHEET_NAME = '📢通知';
var NOTICE_LEGACY_PROPS_KEY = 'notice_studio_settings_v1';
var NOTICE_SYS_KEY_SETTINGS = 'notice_settings';
var NOTICE_SYS_KEY_META = 'notice_student_meta';
var NOTICE_SYS_KEY_SLOT_META = 'notice_slot_meta';
var NOTICE_SYS_KEY_GROUP = 'notice_group_entries';
var NOTICE_SYS_KEY_CLASS = 'notice_class_entries';
var NOTICE_SYS_KEY_EXTRA = 'notice_extra_entries';
var NOTICE_DEFAULT_ILLUSTRATION_URL = 'https://drive.google.com/file/d/15rL4K9ZAMJ80cw7t896t2P8ipqlM28ar/view?usp=drivesdk';
var NOTICE_LINE_SEED_FOLDER_ID = '1ON5XObLJ7uK5OFB0dn4OVPm05ZC965GM';
var NOTICE_DEFAULT_PERIODS = ['早自修', '1', '2', '3', '4', '午休', '5', '6', '7'];
var NOTICE_WEEKDAY_LABELS = ['一', '二', '三', '四', '五'];

// 使用者目前調校之預設樣式
var NOTICE_DEFAULT_LAYOUT = {
  titlePt: 15,
  bodyPt: 13.5,
  linePt: 28.5,
  counselorPt: 10,
  illusRightMm: 2.4,
  illusBottomMm: 0.2,
  illusSizeMm: 21.4,
  illusRotateDeg: 12.7,
  illusOpacity: 35
};

function sanitizeNoticeLayout_(raw) {
  var r = (raw && typeof raw === 'object') ? raw : {};
  var clamp = function (v, def, min, max) {
    var n = Number(v);
    if (isNaN(n)) return def;
    return Math.round(Math.min(max, Math.max(min, n)) * 10) / 10;
  };
  return {
    titlePt: clamp(r.titlePt, NOTICE_DEFAULT_LAYOUT.titlePt, 10, 22),
    bodyPt: clamp(r.bodyPt, NOTICE_DEFAULT_LAYOUT.bodyPt, 9, 18),
    linePt: clamp(r.linePt, NOTICE_DEFAULT_LAYOUT.linePt, 16, 40),
    counselorPt: clamp(r.counselorPt, NOTICE_DEFAULT_LAYOUT.counselorPt, 7.5, 15),
    illusRightMm: clamp(r.illusRightMm, NOTICE_DEFAULT_LAYOUT.illusRightMm, -2, 55),
    illusBottomMm: clamp(r.illusBottomMm, NOTICE_DEFAULT_LAYOUT.illusBottomMm, -2, 75),
    illusSizeMm: clamp(r.illusSizeMm, NOTICE_DEFAULT_LAYOUT.illusSizeMm, 7, 36),
    illusRotateDeg: clamp(r.illusRotateDeg, NOTICE_DEFAULT_LAYOUT.illusRotateDeg, -180, 180),
    illusOpacity: clamp(r.illusOpacity, NOTICE_DEFAULT_LAYOUT.illusOpacity, 10, 100)
  };
}

function extractNoticeDriveFileId_(url) {
  var s = String(url || '').trim();
  if (!s) return '';
  var m = s.match(/\/d\/([a-zA-Z0-9_-]{10,})/);
  if (m) return m[1];
  m = s.match(/[?&]id=([a-zA-Z0-9_-]{10,})/);
  if (m) return m[1];
  if (/^[a-zA-Z0-9_-]{20,}$/.test(s)) return s;
  return '';
}

function buildNoticeThumbUrl_(url) {
  var id = extractNoticeDriveFileId_(url);
  if (!id) return '';
  return 'https://drive.google.com/thumbnail?id=' + encodeURIComponent(id) + '&sz=w400';
}

function formatNoticeYmd_(val) {
  if (!val) return '';
  if (val instanceof Date && !isNaN(val.getTime())) {
    var y = val.getFullYear();
    var m = ('0' + (val.getMonth() + 1)).slice(-2);
    var d = ('0' + val.getDate()).slice(-2);
    return y + '-' + m + '-' + d;
  }
  var s = String(val).trim();
  if (/^\d{4}-\d{1,2}-\d{1,2}$/.test(s)) {
    var p = s.split('-');
    return p[0] + '-' + ('0' + p[1]).slice(-2) + '-' + ('0' + p[2]).slice(-2);
  }
  if (/^\d{4}\/\d{1,2}\/\d{1,2}$/.test(s)) {
    var p2 = s.split('/');
    return p2[0] + '-' + ('0' + p2[1]).slice(-2) + '-' + ('0' + p2[2]).slice(-2);
  }
  var dt = new Date(s);
  if (!isNaN(dt.getTime())) return formatNoticeYmd_(dt);
  return '';
}

function parseNoticeYmdToDate_(ymd) {
  var s = String(ymd || '').trim();
  var m = s.match(/^(\d{4})[-\/](\d{1,2})[-\/](\d{1,2})$/);
  if (!m) return null;
  return new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
}

function computeNextWeekDatesFromBase_(baseYmd) {
  var base = parseNoticeYmdToDate_(baseYmd) || new Date();
  var jsDay = base.getDay();
  var monBased = jsDay === 0 ? 7 : jsDay;
  var nextMon = new Date(base.getFullYear(), base.getMonth(), base.getDate() - monBased + 1 + 7);
  var out = [];
  for (var i = 0; i < 5; i++) {
    var d = new Date(nextMon.getFullYear(), nextMon.getMonth(), nextMon.getDate() + i);
    out.push({
      ymd: formatNoticeYmd_(d),
      month: d.getMonth() + 1,
      day: d.getDate(),
      weekday: NOTICE_WEEKDAY_LABELS[i]
    });
  }
  return out;
}

/**
 * 標準化比對字串：去除所有空白、全形轉半形常見遮罩字元（O / o / ○ / 〇 / Ｏ）
 */
function normalizeMatchKey_(str) {
  return String(str || '')
    .replace(/[\s\u3000\u00A0\u200B-\u200D\uFEFF]+/g, '')
    .replace(/[○〇Ｏo]/g, 'O')
    .toLowerCase();
}

/**
 * 將節次代號（早／午／一～十二／1～12）正規化為課表節次標籤
 */
function normalizeNoticePeriodToken_(token) {
  var t = String(token || '').replace(/第|節/g, '').trim();
  if (!t) return '';
  if (t === '早' || t === '早自修') return '早自修';
  if (t === '午' || t === '午休') return '午休';
  var zhMap = {
    '一': '1', '二': '2', '三': '3', '四': '4', '五': '5',
    '六': '6', '七': '7', '八': '8', '九': '9', '十': '10',
    '十一': '11', '十二': '12'
  };
  if (zhMap[t]) return zhMap[t];
  if (/^\d{1,2}$/.test(t)) return String(Number(t));
  return t;
}

function normalizeNoticeLocation_(val) {
  var s = String(val || '').trim();
  if (!s) return '';
  if (/^\d+$/.test(s)) return '諮商室 ' + s;
  return s;
}

/**
 * 🌟 解析結構化日曆活動格式：「地點. #第幾節 年班級 姓名」
 * 支援前綴 Emoji、完整地點名稱（如 輔導室.）或純數字室號（如 4. 自動轉為 諮商室 4）、座號選填
 * 虛構範例：
 *   "4. #七 302 陳小華" -> room: "諮商室 4"
 *   "輔導室. #三 105 林小美" -> room: "輔導室"
 *   "👶🏻 2. #早 508 王大明" -> room: "諮商室 2"
 */
function parseStructuredCounselingEvent_(rawTitle) {
  var raw = String(rawTitle || '').trim();
  if (!raw) return null;

  var re = /(?:^|\s)([^\s.．、#＃]{1,12})\s*[.．、]\s*[#＃]\s*(早自修|早|午休|午|十一|十二|[一二三四五六七八九十]|\d{1,2})節?\s+(\d{3,4})(?:[-#＃](\d{1,2}))?\s+(.+)$/;
  var m = raw.match(re);
  if (!m) return null;

  var room = normalizeNoticeLocation_(m[1]);
  var periodLabel = normalizeNoticePeriodToken_(m[2]);
  var classCode = String(m[3] || '').trim();
  var seat = m[4] ? String(Number(m[4])) : '';
  var name = String(m[5] || '').trim();

  var grade = '';
  var classNum = '';
  if (classCode.length === 3) {
    grade = classCode.slice(0, 1);
    classNum = String(Number(classCode.slice(1)));
  } else if (classCode.length === 4) {
    grade = String(Number(classCode.slice(0, 2)));
    classNum = String(Number(classCode.slice(2)));
  }

  return {
    matched: true,
    room: room,
    periodLabel: periodLabel,
    classCode: classCode,
    grade: grade,
    classNum: classNum,
    seat: seat,
    name: name,
    cleanStudentKey: classCode + name
  };
}

function isCorruptedNoticeMeta_(m) {
  if (!m || typeof m !== 'object') return false;
  var g = String(m.grade || '');
  var c = String(m.classNum || '');
  var n = String(m.name || '');
  if (g.indexOf('?') !== -1 || c.indexOf('?') !== -1 || n.indexOf('?') !== -1) return true;
  if (g.indexOf('\uFFFD') !== -1 || c.indexOf('\uFFFD') !== -1 || n.indexOf('\uFFFD') !== -1) return true;
  if (g && !/^\d{1,2}$/.test(g.trim())) return true;
  return false;
}

function parseNoticeStudentMeta_(displayText) {
  var raw = String(displayText || '').trim();
  if (!raw) return { grade: '', classNum: '', seat: '', name: '', room: '' };

  // 1. 優先偵測結構化活動格式「諮商室. #第幾節 年班級 姓名」
  var structured = parseStructuredCounselingEvent_(raw);
  if (structured) {
    return {
      grade: structured.grade,
      classNum: structured.classNum,
      seat: structured.seat,
      name: structured.name,
      room: structured.room
    };
  }

  // 2. 標準年班代號：302陳小華、101王O明、502-12林小美、302 陳小華
  var m = raw.match(/^(\d)(\d{2})(?:[-\s#＃](\d{1,2}))?\s*(.*)$/);
  if (m) {
    return {
      grade: m[1],
      classNum: String(Number(m[2])),
      seat: m[3] ? String(Number(m[3])) : '',
      name: (m[4] || '').trim(),
      room: ''
    };
  }

  // 3. 國高中四碼年班（例 1002陳小華）
  m = raw.match(/^(\d{2})(\d{2})(?:[-\s#＃](\d{1,2}))?\s+(.+)$/);
  if (m) {
    return {
      grade: String(Number(m[1])),
      classNum: String(Number(m[2])),
      seat: m[3] ? String(Number(m[3])) : '',
      name: (m[4] || '').trim(),
      room: ''
    };
  }

  // 4. 中文「3年2班 15號 陳小華」
  m = raw.match(/^(\d+)\s*年\s*(\d+)\s*班(?:\s*(\d+)\s*號)?\s*(.*)$/);
  if (m) {
    return {
      grade: m[1],
      classNum: m[2],
      seat: m[3] || '',
      name: (m[4] || '').trim(),
      room: ''
    };
  }

  // 5. 其他一般字串（完整保留 Emoji 與全部文字，絕不亂切）
  return { grade: '', classNum: '', seat: '', name: raw, room: '' };
}

/**
 * 動態偵測「📢通知」課表節次（讀取 G6:G25，並偵測「✅資料」第 8～10 節是否已設定時間）
 */
function resolveNoticePeriods_(noticeSheet, dataSheet) {
  var periods = [];
  if (noticeSheet) {
    var gVals = noticeSheet.getRange('G6:G25').getDisplayValues();
    for (var i = 0; i < gVals.length; i++) {
      var lbl = String(gVals[i][0] || '').trim();
      if (lbl) {
        periods.push(lbl);
      } else {
        // 遇到空白即停止（若前面不足 9 列則補回預設 9 節）
        if (i >= 9) break;
        periods.push(NOTICE_DEFAULT_PERIODS[i] || String(i));
      }
    }
  }
  if (periods.length < 9) {
    periods = NOTICE_DEFAULT_PERIODS.slice();
  }

  // 若「✅資料!A10:E21」已有設定第 8～10 節課堂時間，自動擴充對應節次
  try {
    if (dataSheet) {
      var tz = SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone() || 'Asia/Taipei';
      var a10e21Val = dataSheet.getRange('A10:E21').getValues();
      var a10e21Disp = dataSheet.getRange('A10:E21').getDisplayValues();
      for (var r = 9; r < a10e21Disp.length; r++) {
        var rowLbl = normalizeNoticePeriodToken_(a10e21Disp[r][0]);
        var sHm = (typeof formatTimeHm_ === 'function') ? formatTimeHm_(a10e21Val[r][3], a10e21Disp[r][3], tz) : String(a10e21Disp[r][3] || '').trim();
        var eHm = (typeof formatTimeHm_ === 'function') ? formatTimeHm_(a10e21Val[r][4], a10e21Disp[r][4], tz) : String(a10e21Disp[r][4] || '').trim();
        if (rowLbl && sHm && sHm !== '00:00' && eHm && eHm !== '00:00') {
          if (periods.indexOf(rowLbl) === -1) {
            periods.push(rowLbl);
          }
        }
      }
    }
  } catch (_) {}

  return periods;
}

/**
 * 讀取「✅資料!A26:G」完整學生清單（含學期標記、自動編號、學生代號、名稱轉換、導師）
 */
function readAllDataStudentsForNotice_(ss) {
  var list = [];
  try {
    var ds = ss.getSheetByName('✅資料');
    if (!ds || ds.getLastRow() < 26) return list;
    var vals = ds.getRange(26, 1, ds.getLastRow() - 25, 7).getDisplayValues();
    var seen = {};
    for (var i = 0; i < vals.length; i++) {
      var semTag = String(vals[i][0] || '').trim();
      var autoId = String(vals[i][3] || '').trim();
      var studentId = String(vals[i][4] || '').trim();
      var convertedName = String(vals[i][5] || '').trim();
      var teacher = String(vals[i][6] || '').trim();
      if (!studentId || seen[studentId]) continue;
      seen[studentId] = true;

      var parsedBest = parseNoticeStudentMeta_(convertedName || studentId);
      var parsedId = parseNoticeStudentMeta_(studentId);
      list.push({
        semesterTag: semTag,
        isThisSemester: semTag === '本學期',
        autoId: (autoId && autoId !== '未填學生資訊') ? autoId : '',
        studentId: studentId,
        convertedName: convertedName || studentId,
        teacher: teacher,
        grade: parsedBest.grade || parsedId.grade || '',
        classNum: parsedBest.classNum || parsedId.classNum || '',
        seat: parsedBest.seat || parsedId.seat || '',
        pureName: parsedBest.name || parsedId.name || studentId,
        pureNameFromId: parsedId.name || studentId
      });
    }
    // 本學期排前面，方便優先選擇
    list.sort(function (a, b) {
      if (a.isThisSemester !== b.isThisSemester) return a.isThisSemester ? -1 : 1;
      return 0;
    });
  } catch (_) {}
  return list;
}

/**
 * 判斷兩個姓名是否為「遮罩等價」（例：302陳O華 與 302陳小華，或 陳O華 與 陳小華）
 */
function isMaskedEquivalent_(aNorm, bNorm) {
  if (!aNorm || !bNorm || aNorm.length !== bNorm.length || aNorm.length < 2) return false;
  var hasMask = (aNorm.indexOf('o') !== -1 || bNorm.indexOf('o') !== -1 || aNorm.indexOf('*') !== -1 || bNorm.indexOf('*') !== -1);
  if (!hasMask) return false;
  var diff = 0;
  for (var i = 0; i < aNorm.length; i++) {
    var ca = aNorm[i], cb = bNorm[i];
    if (ca === cb) continue;
    if (ca === 'o' || cb === 'o' || ca === '*' || cb === '*') continue;
    diff++;
    if (diff > 0) return false;
  }
  return true;
}

/**
 * 讀取「⚙️系統設定」中 notice_student_meta 的「年班＋座號 → 學生代號」對照表（供日曆快記如 302-12 比對）
 */
function readNoticeSeatMap_(ss) {
  var map = {};
  try {
    if (typeof readSysConfigJson_ !== 'function') return map;
    var metaObj = readSysConfigJson_(NOTICE_SYS_KEY_META, null);
    if (!metaObj || typeof metaObj !== 'object') return map;
    Object.keys(metaObj).forEach(function (sid) {
      var m = metaObj[sid];
      if (!m || !m.seat) return;
      var seat = String(Number(m.seat));
      var g = String(m.grade || '').trim();
      var c = String(m.classNum || '').trim();
      if (!g || !c) {
        var parsed = parseNoticeStudentMeta_(sid);
        if (!g) g = parsed.grade;
        if (!c) c = parsed.classNum;
      }
      if (g && c && seat && seat !== 'NaN') {
        var key = g + '-' + String(Number(c)) + '-' + seat;
        if (!map[key]) map[key] = sid;
      }
    });
  } catch (_) {}
  return map;
}

/**
 * 將「302-12 / 302 12號 / 302#12」解析為年級、班級、座號
 */
function parseClassSeatQuery_(rawText) {
  var s = String(rawText || '').trim();
  var m = s.match(/(?:^|\s)(\d)(\d{2})\s*(?:[-#＃]|\s+)\s*(\d{1,2})\s*號?(?:\s|$)/);
  if (m) {
    return { grade: m[1], classNum: String(Number(m[2])), seat: String(Number(m[3])) };
  }
  m = s.match(/(?:^|\s)(\d{2})(\d{2})\s*(?:[-#＃]|\s+)\s*(\d{1,2})\s*號?(?:\s|$)/);
  if (m) {
    return { grade: String(Number(m[1])), classNum: String(Number(m[2])), seat: String(Number(m[3])) };
  }
  return null;
}

/**
 * 將「302陳同學 / 302 陳老師 / 302陳O / 302陳」解析為年級、班級、姓氏
 */
function parseClassSurnameQuery_(rawText) {
  var s = String(rawText || '').trim();
  var m = s.match(/(?:^|\s)(\d)(\d{2})\s*([\u4e00-\u9fff])\s*(?:同學|生|小朋友|○|〇|O|o|\*)?(?:\s|$)/);
  if (m) {
    return { grade: m[1], classNum: String(Number(m[2])), surname: m[3] };
  }
  m = s.match(/(?:^|\s)(\d{2})(\d{2})\s*([\u4e00-\u9fff])\s*(?:同學|生|小朋友|○|〇|O|o|\*)?(?:\s|$)/);
  if (m) {
    return { grade: String(Number(m[1])), classNum: String(Number(m[2])), surname: m[3] };
  }
  return null;
}

/**
 * 四層智慧學生比對（回傳詳細狀態，撞姓時絕不亂猜）：
 *  - status: 'matched' | 'ambiguous' | 'unmatched'
 *  - student: 命中之學生（僅 matched）
 *  - candidates: 候選學生清單（僅 ambiguous）
 */
function matchStudentInDataListDetailed_(queryText, dataStudents, seatMap) {
  var raw = String(queryText || '').trim();
  if (!raw || !dataStudents || !dataStudents.length) {
    return { status: 'unmatched', student: null, candidates: [] };
  }

  var structured = parseStructuredCounselingEvent_(raw);
  var candidates = [raw];
  if (structured) {
    if (structured.cleanStudentKey && candidates.indexOf(structured.cleanStudentKey) === -1) candidates.unshift(structured.cleanStudentKey);
    if (structured.name && candidates.indexOf(structured.name) === -1) candidates.push(structured.name);
  }
  var parsedMeta = parseNoticeStudentMeta_(structured ? structured.cleanStudentKey : raw);
  if (parsedMeta && parsedMeta.name && candidates.indexOf(parsedMeta.name) === -1) {
    candidates.push(parsedMeta.name);
  }
  var normCandidates = candidates.map(normalizeMatchKey_).filter(Boolean);
  if (!normCandidates.length) return { status: 'unmatched', student: null, candidates: [] };

  // 1. 完全等值比對（學生代號 / 名稱轉換 / 自動編號）
  for (var c = 0; c < normCandidates.length; c++) {
    var qn = normCandidates[c];
    for (var i = 0; i < dataStudents.length; i++) {
      var st = dataStudents[i];
      if (normalizeMatchKey_(st.studentId) === qn ||
          normalizeMatchKey_(st.convertedName) === qn ||
          (st.autoId && normalizeMatchKey_(st.autoId) === qn)) {
        return { status: 'matched', student: st, candidates: [] };
      }
    }
  }

  // 2. 遮罩等值比對（例：302陳小華 ↔ 302陳O華）
  var maskMatches = [];
  var seenMask = {};
  for (var c2 = 0; c2 < normCandidates.length; c2++) {
    var qn2 = normCandidates[c2];
    for (var i2 = 0; i2 < dataStudents.length; i2++) {
      var st2 = dataStudents[i2];
      if (seenMask[st2.studentId]) continue;
      if (isMaskedEquivalent_(normalizeMatchKey_(st2.studentId), qn2) ||
          isMaskedEquivalent_(normalizeMatchKey_(st2.convertedName), qn2)) {
        seenMask[st2.studentId] = true;
        maskMatches.push(st2);
      }
    }
  }
  if (maskMatches.length === 1) return { status: 'matched', student: maskMatches[0], candidates: [] };
  if (maskMatches.length > 1) return { status: 'ambiguous', student: null, candidates: maskMatches };

  // 3. 年班＋座號比對（例：302-12 / 302 12號）
  var seatQ = parseClassSeatQuery_(raw);
  if (seatQ) {
    var seatKey = seatQ.grade + '-' + seatQ.classNum + '-' + seatQ.seat;
    var mappedSid = seatMap && seatMap[seatKey];
    if (mappedSid) {
      var hitMapped = dataStudents.find(function (s) { return s.studentId === mappedSid; });
      if (hitMapped) return { status: 'matched', student: hitMapped, candidates: [] };
    }
    var seatMatches = dataStudents.filter(function (s) {
      return String(s.grade) === seatQ.grade &&
        String(s.classNum) === seatQ.classNum &&
        String(Number(s.seat)) === seatQ.seat;
    });
    if (seatMatches.length === 1) return { status: 'matched', student: seatMatches[0], candidates: [] };
    if (seatMatches.length > 1) return { status: 'ambiguous', student: null, candidates: seatMatches };
  }

  // 4. 年班＋姓氏／同學比對（例：302陳同學 / 302陳○）
  var surnameQ = parseClassSurnameQuery_(raw);
  if (surnameQ) {
    var classSameSurname = dataStudents.filter(function (s) {
      if (String(s.grade) !== surnameQ.grade || String(s.classNum) !== surnameQ.classNum) return false;
      var n1 = String(s.pureName || '').replace(/\s+/g, '');
      var n2 = String(s.pureNameFromId || '').replace(/\s+/g, '');
      return n1.charAt(0) === surnameQ.surname || n2.charAt(0) === surnameQ.surname;
    });
    var thisSemSurname = classSameSurname.filter(function (s) { return s.isThisSemester; });
    var poolSurname = thisSemSurname.length ? thisSemSurname : classSameSurname;
    if (poolSurname.length === 1) return { status: 'matched', student: poolSurname[0], candidates: [] };
    if (poolSurname.length > 1) return { status: 'ambiguous', student: null, candidates: poolSurname };
  }

  // 5. 純姓名完全比對或遮罩等值（如僅寫「陳小華」，且優先比對同年班／本學期）
  var pureNameQ = parsedMeta && parsedMeta.name ? normalizeMatchKey_(parsedMeta.name) : '';
  if (pureNameQ.length >= 2) {
    var nameMatches = dataStudents.filter(function (s) {
      var pn1 = normalizeMatchKey_(s.pureName);
      var pn2 = normalizeMatchKey_(s.pureNameFromId);
      return pn1 === pureNameQ || pn2 === pureNameQ ||
        isMaskedEquivalent_(pn1, pureNameQ) || isMaskedEquivalent_(pn2, pureNameQ);
    });
    if (nameMatches.length === 1) return { status: 'matched', student: nameMatches[0], candidates: [] };
    if (nameMatches.length > 1 && parsedMeta.grade && parsedMeta.classNum) {
      var byClass = nameMatches.filter(function (s) {
        return String(s.grade) === String(parsedMeta.grade) && String(s.classNum) === String(parsedMeta.classNum);
      });
      if (byClass.length === 1) return { status: 'matched', student: byClass[0], candidates: [] };
      if (byClass.length > 1) return { status: 'ambiguous', student: null, candidates: byClass };
    }
    if (nameMatches.length > 1) return { status: 'ambiguous', student: null, candidates: nameMatches };
  }

  // 6. 子字串包含比對（長的優先，避免 608 班誤中 608陳小華）
  var qNormFull = normCandidates[0];
  var sorted = dataStudents.slice().sort(function (a, b) {
    return normalizeMatchKey_(b.studentId).length - normalizeMatchKey_(a.studentId).length;
  });
  for (var j = 0; j < sorted.length; j++) {
    var s = sorted[j];
    var idNorm = normalizeMatchKey_(s.studentId);
    var convNorm = normalizeMatchKey_(s.convertedName);
    if (idNorm.length >= 3 && qNormFull.indexOf(idNorm) !== -1) return { status: 'matched', student: s, candidates: [] };
    if (convNorm.length >= 3 && qNormFull.indexOf(convNorm) !== -1) return { status: 'matched', student: s, candidates: [] };
  }
  return { status: 'unmatched', student: null, candidates: [] };
}

/**
 * 在「✅資料」學生清單中智慧比對（向下相容舊呼叫端）
 */
function matchStudentInDataList_(queryText, dataStudents, seatMap) {
  var res = matchStudentInDataListDetailed_(queryText, dataStudents, seatMap);
  return res.status === 'matched' ? res.student : null;
}

var NOTICE_DEFAULT_PERSON_TPL = {
  title: 'XX國小輔導室通知單',
  nameLabel: '姓名：',
  datePrefix: '請於',
  locPrefix: '到',
  roomPrefix: '諮商室',
  locSuffix: '報到',
  counselorLabel: '輔導老師：'
};

var NOTICE_DEFAULT_CLASS_TPL = {
  title: 'XX國小輔導室通知單',
  greetingLabel: '老師好：',
  datePrefix: '將於',
  periodSuffix: '於',
  origLabel: '原班',
  roomSuffix: '教室進行',
  bodyEnding: '班級輔導，敬請協助。',
  counselorLabel: '輔導老師：'
};

var NOTICE_DEFAULT_PERSON_STUBS = [
  { id: 'homeroom', label: '導師留存', enabled: true },
  { id: 'student', label: '學生留存', enabled: true },
  { id: 'subject', label: '科任老師留存', enabled: true },
  { id: 'office', label: '輔導室留存', enabled: true }
];

var NOTICE_DEFAULT_CLASS_STUBS = [
  { id: 'homeroom', label: '導師留存', enabled: true },
  { id: 'office', label: '輔導室留存', enabled: true },
  { id: 'student', label: '學生留存', enabled: false },
  { id: 'subject', label: '科任老師留存', enabled: false }
];

var NOTICE_DEFAULT_CATEGORIES = [
  {
    id: 'indiv',
    name: '個別輔導',
    templateType: 'person',
    multiMember: false,
    colorKey: 'yellow',
    enabled: true,
    locked: false,
    builtin: true,
    keywords: [],
    includeInPrint: true
  },
  {
    id: 'group',
    name: '小團體',
    templateType: 'person',
    multiMember: true,
    colorKey: 'pink',
    enabled: true,
    locked: false,
    builtin: true,
    keywords: ['團輔', '團體輔導', '小團體'],
    includeInPrint: true
  },
  {
    id: 'class',
    name: '班級輔導',
    templateType: 'class',
    multiMember: false,
    colorKey: 'blue',
    enabled: true,
    locked: false,
    builtin: true,
    keywords: ['班輔', '班級輔導', '入班輔導', '入班'],
    includeInPrint: true
  }
];

function sanitizeStubList_(arr, templateType) {
  var fallback = templateType === 'class' ? NOTICE_DEFAULT_CLASS_STUBS : NOTICE_DEFAULT_PERSON_STUBS;
  var src = Array.isArray(arr) && arr.length ? arr : fallback;
  var out = src.slice(0, 4).map(function (st, idx) {
    return {
      id: String((st && st.id) || ('stub_' + idx)),
      label: String((st && st.label) || '留存聯').trim() || '留存聯',
      enabled: !!(st && st.enabled)
    };
  });
  if (!out.some(function (x) { return x.enabled; })) out[0].enabled = true;
  return out;
}

function mergeNoticeCategories_(rawCats, legacyTemplates, legacyStubs, legacySchool, legacyIncludes) {
  var fallbackTitle = legacySchool ? (String(legacySchool).trim() + '輔導室通知單') : 'XX國小輔導室通知單';
  var lt = (legacyTemplates && typeof legacyTemplates === 'object') ? legacyTemplates : {};
  var ls = (legacyStubs && typeof legacyStubs === 'object') ? legacyStubs : {};
  var li = (legacyIncludes && typeof legacyIncludes === 'object') ? legacyIncludes : {};

  var srcList = Array.isArray(rawCats) && rawCats.length ? rawCats : NOTICE_DEFAULT_CATEGORIES;
  var out = [];
  var seen = {};

  srcList.forEach(function (c) {
    if (!c || typeof c !== 'object') return;
    var id = String(c.id || '').trim();
    if (!id || seen[id]) return;
    seen[id] = true;

    var isIndiv = id === 'indiv';
    var isBuiltin = isIndiv || id === 'group' || id === 'class';
    var tplType = c.templateType === 'class' ? 'class' : 'person';
    var baseTpl = tplType === 'class' ? NOTICE_DEFAULT_CLASS_TPL : NOTICE_DEFAULT_PERSON_TPL;
    var srcTpl = (c.template && typeof c.template === 'object') ? c.template : ((lt[id] && typeof lt[id] === 'object') ? lt[id] : {});
    var mergedTpl = Object.assign({}, baseTpl, srcTpl);
    if (!srcTpl.title && legacySchool) mergedTpl.title = fallbackTitle;
    if (tplType === 'class' && !srcTpl.bodyEnding && c.name && c.name !== '班級輔導') {
      mergedTpl.bodyEnding = String(c.name).trim() + '，敬請協助。';
    }

    var srcStubs = Array.isArray(c.stubs) && c.stubs.length ? c.stubs : (Array.isArray(ls[id]) ? ls[id] : null);
    var kws = Array.isArray(c.keywords)
      ? c.keywords.map(function (k) { return String(k || '').trim(); }).filter(Boolean)
      : [];

    var incPrint = c.includeInPrint !== undefined
      ? !!c.includeInPrint
      : (li[id] !== undefined ? !!li[id] : true);

    var defMembers = Array.isArray(c.defaultMembers)
      ? c.defaultMembers.map(function (m) {
          if (!m || typeof m !== 'object') return null;
          return {
            grade: String(m.grade || '').trim(),
            classNum: String(m.classNum || '').trim(),
            seat: String(m.seat || '').trim(),
            name: String(m.name || '').trim()
          };
        }).filter(function (m) { return m && (m.name || m.grade || m.classNum); })
      : [];

    out.push({
      id: id,
      name: String(c.name || (isIndiv ? '個別輔導' : '自訂類別')).trim() || '自訂類別',
      templateType: tplType,
      multiMember: tplType === 'person' ? !!c.multiMember : false,
      colorKey: String(c.colorKey || (id === 'group' ? 'pink' : (id === 'class' ? 'blue' : 'yellow'))),
      enabled: isIndiv ? true : (c.enabled !== false),
      locked: false,
      builtin: isBuiltin,
      keywords: kws,
      includeInPrint: incPrint,
      defaultRoom: c.defaultRoom !== undefined ? normalizeNoticeLocation_(c.defaultRoom) : '',
      counselorName: c.counselorName !== undefined ? String(c.counselorName || '').trim() : '',
      illustrationUrl: c.illustrationUrl !== undefined ? String(c.illustrationUrl || '').trim() : '',
      customBody: typeof c.customBody === 'string' ? c.customBody : '',
      customStyle: !!c.customStyle,
      fontFamily: c.fontFamily ? String(c.fontFamily) : '',
      titleWeight: c.titleWeight ? String(c.titleWeight) : '',
      layout: (c.layout && typeof c.layout === 'object') ? sanitizeNoticeLayout_(c.layout) : null,
      defaultMembers: defMembers,
      template: mergedTpl,
      stubs: sanitizeStubList_(srcStubs, tplType)
    });
  });

  // 確保內建三項皆存在（其中 indiv 恆開啟）
  NOTICE_DEFAULT_CATEGORIES.forEach(function (defCat) {
    if (!seen[defCat.id]) {
      var baseTpl = defCat.templateType === 'class' ? NOTICE_DEFAULT_CLASS_TPL : NOTICE_DEFAULT_PERSON_TPL;
      var mergedTpl = Object.assign({}, baseTpl, (lt[defCat.id] || {}));
      if (!mergedTpl.title && legacySchool) mergedTpl.title = fallbackTitle;
      out.push(Object.assign({}, defCat, {
        keywords: defCat.keywords.slice(),
        defaultRoom: '',
        counselorName: '',
        illustrationUrl: '',
        customBody: '',
        defaultMembers: [],
        template: mergedTpl,
        stubs: sanitizeStubList_(ls[defCat.id], defCat.templateType)
      }));
    }
  });

  // 確保 indiv 在第一位
  out.sort(function (a, b) {
    if (a.id === 'indiv') return -1;
    if (b.id === 'indiv') return 1;
    return 0;
  });
  return out;
}

function sanitizeDefaultTemplates_(rawDefTpls, fallback) {
  var fb = fallback || {};
  var raw = (rawDefTpls && typeof rawDefTpls === 'object') ? rawDefTpls : {};
  function normOne(typeKey, src) {
    var o = (src && typeof src === 'object') ? src : {};
    var isClass = typeKey === 'class';
    var fbTitle = fb.title || 'XX國小輔導室通知單';
    return {
      title: String(o.title !== undefined ? o.title : fbTitle).trim() || fbTitle,
      counselorName: String(o.counselorName !== undefined ? o.counselorName : (fb.counselorName || '')).trim(),
      defaultRoom: normalizeNoticeLocation_(o.defaultRoom !== undefined ? o.defaultRoom : (fb.defaultRoom || '')),
      illustrationUrl: String(o.illustrationUrl !== undefined ? o.illustrationUrl : (fb.illustrationUrl || '')).trim(),
      fontFamily: String(o.fontFamily || fb.fontFamily || 'LINE Seed TW').trim() || 'LINE Seed TW',
      titleWeight: String(o.titleWeight || fb.titleWeight || '700').trim() || '700',
      layout: sanitizeNoticeLayout_(o.layout || fb.layout),
      customBody: typeof o.customBody === 'string' ? o.customBody : '',
      stubs: sanitizeStubList_(o.stubs, isClass ? 'class' : 'person')
    };
  }
  return {
    person: normOne('person', raw.person),
    class: normOne('class', raw.class)
  };
}

function loadNoticeStoredState_() {
  var defaults = {
    schoolName: '',
    counselorName: '',
    defaultRoom: '諮商室 4',
    illustrationUrl: NOTICE_DEFAULT_ILLUSTRATION_URL,
    noticeCalendarId: '',
    fontFamily: 'LINE Seed TW',
    titleWeight: '700',
    bodyWeight: '400',
    printMode: 'together',
    shareTitle: true,
    layout: sanitizeNoticeLayout_(NOTICE_DEFAULT_LAYOUT)
  };

  var saved = (typeof readSysConfigJson_ === 'function')
    ? readSysConfigJson_(NOTICE_SYS_KEY_SETTINGS, null, NOTICE_LEGACY_PROPS_KEY)
    : null;
  var savedMeta = (typeof readSysConfigJson_ === 'function')
    ? readSysConfigJson_(NOTICE_SYS_KEY_META, null)
    : null;

  var s = (saved && typeof saved === 'object') ? saved : {};
  var metaMap = (savedMeta && typeof savedMeta === 'object')
    ? savedMeta
    : ((s.studentMetaMap && typeof s.studentMetaMap === 'object') ? s.studentMetaMap : {});

  var legacySchool = s.schoolName !== undefined ? String(s.schoolName) : defaults.schoolName;
  var categories = mergeNoticeCategories_(s.categories, s.templates, s.stubs, legacySchool, {
    indiv: s.includeIndiv !== undefined ? !!s.includeIndiv : true,
    group: s.includeGroup !== undefined ? !!s.includeGroup : true,
    class: s.includeClass !== undefined ? !!s.includeClass : true
  });

  var baseCounselor = s.counselorName !== undefined ? String(s.counselorName) : defaults.counselorName;
  var baseRoom = normalizeNoticeLocation_(s.defaultRoom !== undefined ? String(s.defaultRoom) : defaults.defaultRoom);
  var needIllusV3Migrate = Number(s.defaultIllusVersion || 0) < 3;
  var baseIllus = s.illustrationUrl !== undefined ? String(s.illustrationUrl) : defaults.illustrationUrl;
  if (needIllusV3Migrate) {
    baseIllus = NOTICE_DEFAULT_ILLUSTRATION_URL;
  }
  var baseFont = s.fontFamily || defaults.fontFamily;
  var baseWeight = String(s.titleWeight || defaults.titleWeight);
  var baseLayout = sanitizeNoticeLayout_(s.layout);
  var indivTitle = (categories[0] && categories[0].template && categories[0].template.title) || (legacySchool ? (legacySchool + '輔導室通知單') : 'XX國小輔導室通知單');

  var defaultTemplates = sanitizeDefaultTemplates_(s.defaultTemplates, {
    title: indivTitle,
    counselorName: baseCounselor,
    defaultRoom: baseRoom,
    illustrationUrl: baseIllus,
    fontFamily: baseFont,
    titleWeight: baseWeight,
    layout: baseLayout
  });
  if (needIllusV3Migrate) {
    defaultTemplates.person.illustrationUrl = NOTICE_DEFAULT_ILLUSTRATION_URL;
    defaultTemplates.class.illustrationUrl = NOTICE_DEFAULT_ILLUSTRATION_URL;
    for (var ci = 0; ci < categories.length; ci++) {
      if (categories[ci] && String(categories[ci].illustrationUrl || '').indexOf('1ENkCmEh_E5D1XqycrZSAKDvE6etZXYXP') !== -1) {
        categories[ci].illustrationUrl = '';
      }
    }
  }

  var loadedState = {
    schoolName: legacySchool,
    counselorName: baseCounselor,
    defaultRoom: baseRoom,
    illustrationUrl: baseIllus,
    noticeCalendarId: s.noticeCalendarId !== undefined ? String(s.noticeCalendarId) : defaults.noticeCalendarId,
    fontFamily: baseFont,
    titleWeight: baseWeight,
    bodyWeight: String(s.bodyWeight || defaults.bodyWeight),
    printMode: (s.printMode === 'separate') ? 'separate' : 'together',
    shareTitle: s.shareTitle !== undefined ? !!s.shareTitle : true,
    defaultTemplateType: (s.defaultTemplateType === 'class') ? 'class' : 'person',
    defaultTemplates: defaultTemplates,
    categories: categories,
    layout: baseLayout,
    studentMetaMap: metaMap,
    defaultIllusVersion: 3
  };

  if (saved && needIllusV3Migrate) {
    try { saveNoticeStoredState_(loadedState, false); } catch (_) {}
  }

  return loadedState;
}

function saveNoticeStoredState_(state, saveMeta) {
  var settingsOnly = {
    schoolName: state.schoolName,
    counselorName: state.counselorName,
    defaultRoom: state.defaultRoom,
    illustrationUrl: state.illustrationUrl,
    noticeCalendarId: state.noticeCalendarId || '',
    fontFamily: state.fontFamily,
    titleWeight: state.titleWeight,
    bodyWeight: state.bodyWeight,
    printMode: (state.printMode === 'separate') ? 'separate' : 'together',
    shareTitle: state.shareTitle !== false,
    defaultTemplateType: (state.defaultTemplateType === 'class') ? 'class' : 'person',
    defaultIllusVersion: 3,
    defaultTemplates: sanitizeDefaultTemplates_(state.defaultTemplates, {
      counselorName: state.counselorName,
      defaultRoom: state.defaultRoom,
      illustrationUrl: state.illustrationUrl,
      fontFamily: state.fontFamily,
      titleWeight: state.titleWeight,
      layout: state.layout
    }),
    categories: mergeNoticeCategories_(state.categories, null, null, '', null),
    layout: sanitizeNoticeLayout_(state.layout)
  };
  if (typeof writeSysConfigJson_ === 'function') {
    writeSysConfigJson_(NOTICE_SYS_KEY_SETTINGS, '📢通知單基本設定、字體、類別版型與留存聯設定', settingsOnly);
    if (saveMeta && state.studentMetaMap) {
      writeSysConfigJson_(NOTICE_SYS_KEY_META, '📢通知單學生班級座號與諮商室記憶', state.studentMetaMap);
    }
  }
}

function readNoticePeriodTimesMap_(dataSheet, tz) {
  var map = {};
  try {
    if (!dataSheet) return map;
    var vals = dataSheet.getRange('A10:E21').getValues();
    var disp = dataSheet.getRange('A10:E21').getDisplayValues();
    for (var i = 0; i < vals.length; i++) {
      var lbl = normalizeNoticePeriodToken_(disp[i][0]);
      if (!lbl) continue;
      var sHm = (typeof formatTimeHm_ === 'function') ? formatTimeHm_(vals[i][3], disp[i][3], tz) : String(disp[i][3] || '').trim();
      var eHm = (typeof formatTimeHm_ === 'function') ? formatTimeHm_(vals[i][4], disp[i][4], tz) : String(disp[i][4] || '').trim();
      if (sHm === '00:00' && eHm === '00:00') { sHm = ''; eHm = ''; }
      map[lbl] = { start: sHm || '', end: eHm || '', rowIndex: 10 + i };
    }
  } catch (_) {}
  return map;
}

/**
 * 透過 Calendar v3 Advanced Service 讀取日曆活動（完整保留 UTF-8 Emoji 不變問號）
 */
function fetchCalendarEventsUtf8_(calId, startDt, endDt) {
  var id = String(calId || '').trim();
  if (!id) throw new Error('請輸入日曆 ID');
  var apiId = id.toLowerCase() === 'primary' ? 'primary' : id;

  if (typeof Calendar !== 'undefined' && Calendar.Events && typeof Calendar.Events.list === 'function') {
    var calName = apiId;
    try {
      var meta = Calendar.Calendars.get(apiId);
      if (meta && meta.summary) calName = meta.summary;
    } catch (_) {}

    var allItems = [];
    var pageToken = null;
    do {
      var opts = {
        timeMin: startDt.toISOString(),
        timeMax: endDt.toISOString(),
        singleEvents: true,
        orderBy: 'startTime',
        maxResults: 250
      };
      if (pageToken) opts.pageToken = pageToken;
      var resp = Calendar.Events.list(apiId, opts);
      var evs = (resp && resp.items) || [];
      for (var i = 0; i < evs.length; i++) {
        var ev = evs[i];
        if (!ev || ev.status === 'cancelled') continue;
        var title = String(ev.summary || '').trim();
        if (!title) continue;
        var isAllDay = !!(ev.start && ev.start.date && !ev.start.dateTime);
        var startTime = isAllDay
          ? parseNoticeYmdToDate_(ev.start.date)
          : new Date(ev.start.dateTime);
        if (!startTime || isNaN(startTime.getTime())) continue;
        allItems.push({
          title: title,
          description: String(ev.description || ''),
          startTime: startTime,
          isAllDay: isAllDay
        });
      }
      pageToken = resp && resp.nextPageToken ? resp.nextPageToken : null;
    } while (pageToken);

    return { calendarName: calName, events: allItems };
  }

  var cal = apiId === 'primary' ? CalendarApp.getDefaultCalendar() : CalendarApp.getCalendarById(apiId);
  if (!cal) throw new Error('找不到日曆 ID「' + id + '」，請確認 ID 與共用權限。');
  var legacyEvs = cal.getEvents(startDt, endDt).map(function (ev) {
    return {
      title: String(ev.getTitle() || '').trim(),
      description: String(ev.getDescription() || ''),
      startTime: ev.getStartTime(),
      isAllDay: ev.isAllDayEvent()
    };
  }).filter(function (x) { return x.title !== ''; });
  return { calendarName: cal.getName(), events: legacyEvs };
}

function resolveNoticeNameByDisplayMode_(matchedStu, displayMode, fallbackName) {
  if (!matchedStu) return fallbackName || '';
  var dm = String(displayMode || '');
  if (dm.indexOf('名稱轉換') !== -1) {
    return matchedStu.pureName || matchedStu.convertedName || matchedStu.pureNameFromId || matchedStu.studentId || fallbackName || '';
  }
  if (dm.indexOf('自動編號') !== -1 || dm.indexOf('二專') !== -1) {
    return matchedStu.autoId || matchedStu.studentId || matchedStu.pureNameFromId || fallbackName || '';
  }
  return matchedStu.pureNameFromId || matchedStu.studentId || fallbackName || '';
}

function isKnownStudentDisplayName_(name, matchedStu) {
  if (!matchedStu) return false;
  var n = normalizeMatchKey_(name);
  if (!n) return true;
  var forms = [
    matchedStu.pureName,
    matchedStu.pureNameFromId,
    matchedStu.studentId,
    matchedStu.convertedName,
    matchedStu.autoId
  ];
  for (var i = 0; i < forms.length; i++) {
    var f = normalizeMatchKey_(forms[i]);
    if (f && (f === n || isMaskedEquivalent_(f, n))) return true;
  }
  return false;
}

/**
 * 讀取「📢通知」工作表與工作台所需全部資料（含動態節次、完整「✅資料」學生對應名單）
 */
function getNoticePageData() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(NOTICE_SHEET_NAME);
  var dataSheet = ss.getSheetByName('✅資料');
  var stored = loadNoticeStoredState_();

  if (!sheet) {
    return {
      ok: false,
      sheetExists: false,
      error: '找不到「' + NOTICE_SHEET_NAME + '」工作表。',
      settings: stored
    };
  }

  var e5Val = sheet.getRange('E5').getValue();
  var e7Val = String(sheet.getRange('E7').getDisplayValue() || '').trim();
  var todayDate = formatNoticeYmd_(e5Val) || formatNoticeYmd_(new Date());

  var displayModeOptions = ['👶🏻學生代號', '🔄️名稱轉換'];
  try {
    var dv = sheet.getRange('E7').getDataValidation();
    if (dv) {
      var ct = dv.getCriteriaType();
      var vals = dv.getCriteriaValues();
      if (ct === SpreadsheetApp.DataValidationCriteria.VALUE_IN_LIST && vals && vals[0] && vals[0].length) {
        displayModeOptions = vals[0].map(function (v) { return String(v).trim(); }).filter(Boolean);
      } else if (ct === SpreadsheetApp.DataValidationCriteria.VALUE_IN_RANGE && vals && vals[0]) {
        var rngVals = vals[0].getDisplayValues();
        var opts = [];
        for (var r = 0; r < rngVals.length; r++) {
          for (var c = 0; c < rngVals[r].length; c++) {
            var txt = String(rngVals[r][c] || '').trim();
            if (txt && opts.indexOf(txt) === -1) opts.push(txt);
          }
        }
        if (opts.length) displayModeOptions = opts;
      }
    }
  } catch (e) {}
  if (!e7Val && displayModeOptions.length) e7Val = displayModeOptions[0];

  var h4l4 = sheet.getRange('H4:L4').getValues()[0];
  var weekDates = [];
  var validWeekDates = true;
  for (var dIdx = 0; dIdx < 5; dIdx++) {
    var ymd = formatNoticeYmd_(h4l4[dIdx]);
    if (!ymd) { validWeekDates = false; break; }
    var dtObj = parseNoticeYmdToDate_(ymd);
    weekDates.push({
      ymd: ymd,
      month: dtObj ? (dtObj.getMonth() + 1) : '',
      day: dtObj ? dtObj.getDate() : '',
      weekday: NOTICE_WEEKDAY_LABELS[dIdx]
    });
  }
  if (!validWeekDates || weekDates.length !== 5) {
    weekDates = computeNextWeekDatesFromBase_(todayDate);
  }

  // 🌟 動態讀取節次列與課表格子
  var periods = resolveNoticePeriods_(sheet, dataSheet);
  var periodCount = periods.length;
  var gridVals = sheet.getRange(6, 8, periodCount, 5).getDisplayValues();
  var grid = [];
  var scheduledCount = 0;
  var seenKeys = {};
  for (var rIdx = 0; rIdx < periodCount; rIdx++) {
    var rowArr = [];
    for (var cIdx = 0; cIdx < 5; cIdx++) {
      var v = String(gridVals[rIdx][cIdx] || '').trim();
      rowArr.push(v);
      if (v) {
        scheduledCount++;
        seenKeys[v] = true;
      }
    }
    grid.push(rowArr);
  }

  var maxRow = Math.max(sheet.getLastRow(), 10);
  var pool = [];
  if (maxRow >= 10) {
    var poolVals = sheet.getRange(10, 5, Math.min(maxRow - 9, 120), 1).getDisplayValues();
    for (var i = 0; i < poolVals.length; i++) {
      var st = String(poolVals[i][0] || '').trim();
      if (st && pool.indexOf(st) === -1) {
        pool.push(st);
        seenKeys[st] = true;
      }
    }
  }

  // 🌟 讀取「✅資料」完整學生名單（含自動編號 / 學生代號 / 名稱轉換）
  var allDataStudents = readAllDataStudentsForNotice_(ss);
  var thisSemesterStudents = allDataStudents.filter(function (s) { return s.isThisSemester; });

  // 僅從工作表 Q / V 欄讀取座號與諮商室（絕不讀 N:P 舊 LEFT/MID 公式欄，徹底杜絕 ?／?? 亂碼與截斷）
  var sheetSeatRoomMap = {};
  try {
    var dVals = sheet.getRange('D5:D60').getDisplayValues();
    var qvVals = sheet.getRange('Q5:V60').getDisplayValues();
    for (var k = 0; k < dVals.length; k++) {
      var keyName = String(dVals[k][0] || '').trim();
      if (!keyName) continue;
      sheetSeatRoomMap[keyName] = {
        seat: String(qvVals[k][0] || '').trim(),
        room: String(qvVals[k][5] || '').trim()
      };
    }
  } catch (e) {}

  var mergedMeta = {};
  var storedMeta = stored.studentMetaMap || {};
  var healedAny = false;

  Object.keys(storedMeta).forEach(function (k) {
    var m = storedMeta[k];
    if (isCorruptedNoticeMeta_(m)) {
      var fixed = parseNoticeStudentMeta_(k);
      fixed.seat = (m && m.seat && String(m.seat).indexOf('?') === -1) ? String(m.seat) : fixed.seat;
      fixed.room = fixed.room || ((m && m.room && String(m.room).indexOf('?') === -1) ? String(m.room) : '');
      mergedMeta[k] = fixed;
      healedAny = true;
    } else {
      mergedMeta[k] = Object.assign({}, m);
    }
  });

  Object.keys(seenKeys).forEach(function (key) {
    var auto = parseNoticeStudentMeta_(key);
    var fromSheet = sheetSeatRoomMap[key] || {};
    var fromStore = mergedMeta[key] || {};
    var useStore = !isCorruptedNoticeMeta_(fromStore);
    var matchedStu = matchStudentInDataList_(key, allDataStudents);
    var modeResolvedName = resolveNoticeNameByDisplayMode_(matchedStu, e7Val, auto.name);
    var storeName = (useStore && fromStore.name) ? String(fromStore.name).trim() : '';
    var finalName = (!storeName || (matchedStu && isKnownStudentDisplayName_(storeName, matchedStu)))
      ? (modeResolvedName || storeName || auto.name)
      : storeName;

    mergedMeta[key] = {
      grade: (useStore && fromStore.grade) ? String(fromStore.grade) : ((matchedStu && matchedStu.grade) || auto.grade),
      classNum: (useStore && fromStore.classNum) ? String(fromStore.classNum) : ((matchedStu && matchedStu.classNum) || auto.classNum),
      seat: (useStore && fromStore.seat) ? String(fromStore.seat) : (fromSheet.seat || (matchedStu && matchedStu.seat) || auto.seat),
      name: finalName,
      room: (useStore && fromStore.room) ? String(fromStore.room) : (auto.room || fromSheet.room || ''),
      canonicalId: (matchedStu && matchedStu.studentId) || (fromStore && fromStore.canonicalId) || ''
    };
  });

  // 若修復了先前舊公式造成的 ? 亂碼，順便寫回「⚙️系統設定」
  if (healedAny) {
    stored.studentMetaMap = mergedMeta;
    try { saveNoticeStoredState_(stored, true); } catch (_) {}
  }

  var tz = ss.getSpreadsheetTimeZone() || 'Asia/Taipei';
  var periodTimes = readNoticePeriodTimesMap_(dataSheet, tz);
  var slotMetaMap = (typeof readSysConfigJson_ === 'function') ? readSysConfigJson_(NOTICE_SYS_KEY_SLOT_META, {}) : {};
    var extraEntriesMap = (typeof readSysConfigJson_ === 'function') ? readSysConfigJson_(NOTICE_SYS_KEY_EXTRA, null) : null;
  if (!slotMetaMap || typeof slotMetaMap !== 'object' || Array.isArray(slotMetaMap)) slotMetaMap = {};
  if (!extraEntriesMap || typeof extraEntriesMap !== 'object' || Array.isArray(extraEntriesMap)) {
    var legacyGrp = (typeof readSysConfigJson_ === 'function') ? readSysConfigJson_(NOTICE_SYS_KEY_GROUP, []) : [];
    var legacyCls = (typeof readSysConfigJson_ === 'function') ? readSysConfigJson_(NOTICE_SYS_KEY_CLASS, []) : [];
    extraEntriesMap = {
      group: Array.isArray(legacyGrp) ? legacyGrp : [],
      class: Array.isArray(legacyCls) ? legacyCls : []
    };
  }
  if (allDataStudents && allDataStudents.length) {
    Object.keys(slotMetaMap).forEach(function (sk) {
      var sm = slotMetaMap[sk];
      if (sm && Array.isArray(sm.members)) {
        sm.members.forEach(function (mb) {
          if (!mb) return;
          var qStr = mb.canonicalId || ((mb.grade && mb.classNum && mb.name) ? (mb.grade + ('0' + mb.classNum).slice(-2) + mb.name) : mb.name);
          var hitM = matchStudentInDataList_(qStr, allDataStudents) || matchStudentInDataList_(mb.name, allDataStudents);
          if (hitM && (!mb.name || isKnownStudentDisplayName_(mb.name, hitM))) {
            mb.name = resolveNoticeNameByDisplayMode_(hitM, e7Val, mb.name);
            mb.canonicalId = hitM.studentId || mb.canonicalId || '';
          }
        });
      }
    });
    Object.keys(extraEntriesMap).forEach(function (cid) {
      var arr = extraEntriesMap[cid];
      if (!Array.isArray(arr)) return;
      arr.forEach(function (entry) {
        if (entry && Array.isArray(entry.members)) {
          entry.members.forEach(function (mb) {
            if (!mb) return;
            var qStr2 = mb.canonicalId || ((mb.grade && mb.classNum && mb.name) ? (mb.grade + ('0' + mb.classNum).slice(-2) + mb.name) : mb.name);
            var hitE = matchStudentInDataList_(qStr2, allDataStudents) || matchStudentInDataList_(mb.name, allDataStudents);
            if (hitE && (!mb.name || isKnownStudentDisplayName_(mb.name, hitE))) {
              mb.name = resolveNoticeNameByDisplayMode_(hitE, e7Val, mb.name);
              mb.canonicalId = hitE.studentId || mb.canonicalId || '';
            }
          });
        }
      });
    });
  }

  return {
    ok: true,
    sheetExists: true,
    sheetVisible: !sheet.isSheetHidden(),
    todayDate: todayDate,
    targetWeekDate: (weekDates && weekDates[0] && weekDates[0].ymd) || todayDate,
    displayMode: e7Val,
    displayModeOptions: displayModeOptions,
    weekDates: weekDates,
    periods: periods,
    periodTimes: periodTimes,
    grid: grid,
    slotMetaMap: slotMetaMap,
    pool: pool,
    extraEntriesMap: extraEntriesMap,
    allDataStudents: allDataStudents,
    thisSemesterStudents: thisSemesterStudents,
    studentMetaMap: mergedMeta,
    scheduledCount: scheduledCount,
    settings: {
      schoolName: stored.schoolName,
      counselorName: stored.counselorName,
      defaultRoom: stored.defaultRoom,
      illustrationUrl: stored.illustrationUrl,
      illustrationThumbUrl: buildNoticeThumbUrl_(stored.illustrationUrl),
      noticeCalendarId: stored.noticeCalendarId || '',
      fontFamily: stored.fontFamily,
      titleWeight: stored.titleWeight,
      bodyWeight: stored.bodyWeight,
      printMode: stored.printMode || 'together',
      shareTitle: stored.shareTitle !== false,
      defaultTemplateType: stored.defaultTemplateType === 'class' ? 'class' : 'person',
      defaultTemplates: stored.defaultTemplates,
      categories: stored.categories,
      layout: stored.layout
    }
  };
}

function saveNoticeSettings(payload) {
  var p = payload || {};
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(NOTICE_SHEET_NAME);
  if (!sheet) return { ok: false, error: '找不到「' + NOTICE_SHEET_NAME + '」工作表。' };

  // 🌟 若前端傳入「通知單週間日期（targetWeekDate）」，自動往前推 7 天寫入 E5，維持工作表原本公式不變！
  if (p.targetWeekDate) {
    var tw = parseNoticeYmdToDate_(p.targetWeekDate);
    if (tw) {
      var prevWeekDate = new Date(tw.getFullYear(), tw.getMonth(), tw.getDate() - 7);
      sheet.getRange('E5').setValue(prevWeekDate);
    }
  } else if (p.todayDate) {
    var dt = parseNoticeYmdToDate_(p.todayDate);
    if (dt) sheet.getRange('E5').setValue(dt);
  }
  var stored = loadNoticeStoredState_();
  var metaSyncedByMode = false;
  if (p.displayMode) {
    var newModeStr = String(p.displayMode);
    sheet.getRange('E7').setValue(newModeStr);
    try {
      var syncStudents = readAllDataStudentsForNotice_(ss);
      if (syncStudents && syncStudents.length) {
        var metaMap = stored.studentMetaMap || {};
        Object.keys(metaMap).forEach(function (k) {
          var m = metaMap[k];
          if (!m || typeof m !== 'object') return;
          var hit = (m.canonicalId && matchStudentInDataList_(m.canonicalId, syncStudents)) || matchStudentInDataList_(k, syncStudents) || matchStudentInDataList_(m.name, syncStudents);
          if (!hit) return;
          if (!m.name || isKnownStudentDisplayName_(m.name, hit)) {
            m.name = resolveNoticeNameByDisplayMode_(hit, newModeStr, m.name);
            m.canonicalId = hit.studentId || m.canonicalId || '';
            metaSyncedByMode = true;
          }
        });
        stored.studentMetaMap = metaMap;

        if (typeof readSysConfigJson_ === 'function' && typeof writeSysConfigJson_ === 'function') {
          var curSlotMeta = readSysConfigJson_(NOTICE_SYS_KEY_SLOT_META, {});
          var slotChanged = false;
          if (curSlotMeta && typeof curSlotMeta === 'object' && !Array.isArray(curSlotMeta)) {
            Object.keys(curSlotMeta).forEach(function (sk) {
              var sm = curSlotMeta[sk];
              if (sm && Array.isArray(sm.members)) {
                sm.members.forEach(function (mb) {
                  if (!mb) return;
                  var qStr = mb.canonicalId || ((mb.grade && mb.classNum && mb.name) ? (mb.grade + ('0' + mb.classNum).slice(-2) + mb.name) : mb.name);
                  var hitM = matchStudentInDataList_(qStr, syncStudents) || matchStudentInDataList_(mb.name, syncStudents);
                  if (hitM && (!mb.name || isKnownStudentDisplayName_(mb.name, hitM))) {
                    mb.name = resolveNoticeNameByDisplayMode_(hitM, newModeStr, mb.name);
                    mb.canonicalId = hitM.studentId || mb.canonicalId || '';
                    slotChanged = true;
                  }
                });
              }
            });
            if (slotChanged) writeSysConfigJson_(NOTICE_SYS_KEY_SLOT_META, '📢通知單課表方塊類別與明細', curSlotMeta);
          }

          var curExtra = readSysConfigJson_(NOTICE_SYS_KEY_EXTRA, null);
          var extraChanged = false;
          if (curExtra && typeof curExtra === 'object' && !Array.isArray(curExtra)) {
            Object.keys(curExtra).forEach(function (cid) {
              var arr = curExtra[cid];
              if (!Array.isArray(arr)) return;
              arr.forEach(function (entry) {
                if (entry && Array.isArray(entry.members)) {
                  entry.members.forEach(function (mb) {
                    if (!mb) return;
                    var qStr2 = mb.canonicalId || ((mb.grade && mb.classNum && mb.name) ? (mb.grade + ('0' + mb.classNum).slice(-2) + mb.name) : mb.name);
                    var hitE = matchStudentInDataList_(qStr2, syncStudents) || matchStudentInDataList_(mb.name, syncStudents);
                    if (hitE && (!mb.name || isKnownStudentDisplayName_(mb.name, hitE))) {
                      mb.name = resolveNoticeNameByDisplayMode_(hitE, newModeStr, mb.name);
                      mb.canonicalId = hitE.studentId || mb.canonicalId || '';
                      extraChanged = true;
                    }
                  });
                }
              });
            });
            if (extraChanged) writeSysConfigJson_(NOTICE_SYS_KEY_EXTRA, '📢通知單各類別獨立新增清單', curExtra);
          }
        }
      }
    } catch (_) {}
  }

  if (p.schoolName !== undefined) stored.schoolName = String(p.schoolName).trim();
  if (p.counselorName !== undefined) stored.counselorName = String(p.counselorName).trim();
  if (p.defaultRoom !== undefined) stored.defaultRoom = String(p.defaultRoom).trim();
  if (p.illustrationUrl !== undefined) stored.illustrationUrl = String(p.illustrationUrl).trim();
  if (p.noticeCalendarId !== undefined) stored.noticeCalendarId = String(p.noticeCalendarId).trim();
  if (p.fontFamily !== undefined) stored.fontFamily = String(p.fontFamily).trim() || 'LINE Seed TW';
  if (p.titleWeight !== undefined) stored.titleWeight = String(p.titleWeight).trim() || '700';
  if (p.bodyWeight !== undefined) stored.bodyWeight = String(p.bodyWeight).trim() || '400';
  if (p.shareTitle !== undefined) stored.shareTitle = !!p.shareTitle;
  if (p.defaultTemplateType !== undefined) stored.defaultTemplateType = (p.defaultTemplateType === 'class') ? 'class' : 'person';
  if (p.defaultTemplates && typeof p.defaultTemplates === 'object') {
    stored.defaultTemplates = sanitizeDefaultTemplates_(p.defaultTemplates, stored);
  }
  if (Array.isArray(p.categories)) stored.categories = mergeNoticeCategories_(p.categories, null, null, '', null);
  if (p.layout && typeof p.layout === 'object') stored.layout = sanitizeNoticeLayout_(p.layout);

  saveNoticeStoredState_(stored, metaSyncedByMode);
  SpreadsheetApp.flush();

  try {
    PropertiesService.getDocumentProperties().setProperty('rev_notice', String(Date.now()));
  } catch (e) {}

  return getNoticePageData();
}

function saveNoticeSchedule(payload) {
  var p = payload || {};
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(NOTICE_SHEET_NAME);
  if (!sheet) return { ok: false, error: '找不到「' + NOTICE_SHEET_NAME + '」工作表。' };

  var dataSheet = ss.getSheetByName('✅資料');
  var currentPeriods = resolveNoticePeriods_(sheet, dataSheet);
  var targetPeriods = (Array.isArray(p.periods) && p.periods.length >= 1)
    ? p.periods.map(function (x) { return String(x || '').trim(); }).filter(Boolean)
    : currentPeriods;

  // 若節次列數有增減，同步更新「📢通知」G6:G 與清除多餘尾列
  if (Array.isArray(p.periods) && targetPeriods.length >= 1) {
    var pOut = targetPeriods.map(function (lbl) {
      return [/^\d+$/.test(lbl) ? Number(lbl) : lbl];
    });
    sheet.getRange(6, 7, pOut.length, 1).setValues(pOut);
    if (currentPeriods.length > targetPeriods.length) {
      var diff = currentPeriods.length - targetPeriods.length;
      sheet.getRange(6 + targetPeriods.length, 7, diff, 6).clearContent();
      // 若移除的是第 8 節以上之擴充節次，同步清除「✅資料」對應列時間以免重新開啟時自動復原
      if (dataSheet) {
        try {
          var dispPeriods = dataSheet.getRange('A10:A21').getDisplayValues();
          for (var rmIdx = targetPeriods.length; rmIdx < currentPeriods.length; rmIdx++) {
            var rmLbl = normalizeNoticePeriodToken_(currentPeriods[rmIdx]);
            if (!rmLbl || !/^\d+$/.test(rmLbl) || Number(rmLbl) < 8) continue;
            for (var dr = 0; dr < dispPeriods.length; dr++) {
              if (normalizeNoticePeriodToken_(dispPeriods[dr][0]) === rmLbl) {
                dataSheet.getRange(10 + dr, 4, 1, 2).clearContent();
                break;
              }
            }
          }
        } catch (_) {}
      }
    }
  }

  var grid = Array.isArray(p.grid) ? p.grid : null;
  var scheduledCount = 0;

  if (grid && grid.length > 0) {
    var rowCount = grid.length;
    var cleanGrid = [];
    for (var r = 0; r < rowCount; r++) {
      var row = Array.isArray(grid[r]) ? grid[r] : [];
      var outRow = [];
      for (var c = 0; c < 5; c++) {
        var val = String(row[c] || '').trim();
        outRow.push(val);
        if (val) scheduledCount++;
      }
      cleanGrid.push(outRow);
    }
    sheet.getRange(6, 8, rowCount, 5).setValues(cleanGrid);
  }

  var stored = loadNoticeStoredState_();
  var metaChanged = false;
  if (p.studentMetaMap && typeof p.studentMetaMap === 'object') {
    var merged = Object.assign({}, stored.studentMetaMap || {});
    Object.keys(p.studentMetaMap).forEach(function (k) {
      var m = p.studentMetaMap[k];
      if (!m || typeof m !== 'object') return;
      merged[k] = {
        grade: String(m.grade || '').trim(),
        classNum: String(m.classNum || '').trim(),
        seat: String(m.seat || '').trim(),
        name: String(m.name || '').trim(),
        room: String(m.room || '').trim(),
        canonicalId: String(m.canonicalId || '').trim()
      };
    });
    stored.studentMetaMap = merged;
    metaChanged = true;
  }

  if (p.settings && typeof p.settings === 'object') {
    var st = p.settings;
    if (st.schoolName !== undefined) stored.schoolName = String(st.schoolName).trim();
    if (st.counselorName !== undefined) stored.counselorName = String(st.counselorName).trim();
    if (st.defaultRoom !== undefined) stored.defaultRoom = String(st.defaultRoom).trim();
    if (st.illustrationUrl !== undefined) stored.illustrationUrl = String(st.illustrationUrl).trim();
    if (st.noticeCalendarId !== undefined) stored.noticeCalendarId = String(st.noticeCalendarId).trim();
    if (st.fontFamily !== undefined) stored.fontFamily = String(st.fontFamily).trim() || 'LINE Seed TW';
    if (st.titleWeight !== undefined) stored.titleWeight = String(st.titleWeight).trim() || '700';
    if (st.bodyWeight !== undefined) stored.bodyWeight = String(st.bodyWeight).trim() || '400';
    if (st.printMode !== undefined) stored.printMode = (st.printMode === 'separate') ? 'separate' : 'together';
    if (st.shareTitle !== undefined) stored.shareTitle = !!st.shareTitle;
    if (st.defaultTemplateType !== undefined) stored.defaultTemplateType = (st.defaultTemplateType === 'class') ? 'class' : 'person';
    if (st.defaultTemplates && typeof st.defaultTemplates === 'object') {
      stored.defaultTemplates = sanitizeDefaultTemplates_(st.defaultTemplates, stored);
    }
    if (Array.isArray(st.categories)) stored.categories = mergeNoticeCategories_(st.categories, null, null, '', null);
    if (st.layout && typeof st.layout === 'object') stored.layout = sanitizeNoticeLayout_(st.layout);
  }
  saveNoticeStoredState_(stored, metaChanged);

  if (p.slotMetaMap && typeof p.slotMetaMap === 'object' && typeof writeSysConfigJson_ === 'function') {
    writeSysConfigJson_(NOTICE_SYS_KEY_SLOT_META, '📢通知單課表方塊類別與明細', p.slotMetaMap);
  }
  if (p.extraEntriesMap && typeof p.extraEntriesMap === 'object' && typeof writeSysConfigJson_ === 'function') {
    writeSysConfigJson_(NOTICE_SYS_KEY_EXTRA, '📢通知單各類別獨立新增清單', p.extraEntriesMap);
  }

  SpreadsheetApp.flush();
  if (grid && grid.length > 0) {
    try {
      var dRange = sheet.getRange('D5:D54').getDisplayValues();
      var qOut = [];
      var vOut = [];
      var metaMap = stored.studentMetaMap || {};
      for (var i = 0; i < dRange.length; i++) {
        var key = String(dRange[i][0] || '').trim();
        if (key && metaMap[key]) {
          qOut.push([metaMap[key].seat || '']);
          vOut.push([metaMap[key].room || stored.defaultRoom || '']);
        } else {
          qOut.push(['']);
          vOut.push(['']);
        }
      }
      sheet.getRange('Q5:Q54').setValues(qOut);
      sheet.getRange('V5:V54').setValues(vOut);
    } catch (e) {}
  }

  try {
    PropertiesService.getDocumentProperties().setProperty('rev_notice', String(Date.now()));
  } catch (e) {}

  return {
    ok: true,
    scheduledCount: scheduledCount,
    illustrationThumbUrl: buildNoticeThumbUrl_(stored.illustrationUrl),
    layout: stored.layout
  };
}

/**
 * 🌟 從 Google 日曆同步下週活動到「📢通知」排課課表
 * - 完整支援「諮商室. #第幾節 年班級 姓名」格式自動抓取（含節次自動對位與諮商室自動填入）
 * - 自動略過「日曆同步設定」中的忽略關鍵字（如晨會、休假）
 * - 支援動態節次（若活動寫 #八 且課表僅到第 7 節，自動擴充節次列！）
 */
function syncNoticeFromCalendar(calendarIdInput) {
  try {
    var calId = String(calendarIdInput || '').trim();
    if (!calId) return { ok: false, error: '請先輸入要同步的 Google 日曆 ID（主日曆可輸入 primary）' };

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var noticeSheet = ss.getSheetByName(NOTICE_SHEET_NAME);
    if (!noticeSheet) return { ok: false, error: '找不到「' + NOTICE_SHEET_NAME + '」工作表。' };

    var stored = loadNoticeStoredState_();
    stored.noticeCalendarId = calId;
    saveNoticeStoredState_(stored, false);

    var pageData = getNoticePageData();
    var weekDates = pageData.weekDates || [];
    if (weekDates.length !== 5) {
      return { ok: false, error: '無法取得下週一～五日期，請先設定今天日期。' };
    }

    var startDt = parseNoticeYmdToDate_(weekDates[0].ymd);
    var endDt = parseNoticeYmdToDate_(weekDates[4].ymd);
    endDt.setHours(23, 59, 59, 999);

    var fetched = fetchCalendarEventsUtf8_(calId, startDt, endDt);
    var events = fetched.events || [];

    // 讀取「✅資料」課堂時間（支援早自修～第 10 節）
    var defaultStartsMin = [470, 520, 570, 620, 670, 750, 800, 850, 910, 960, 1010, 1060];
    var defaultEndsMin = [515, 560, 610, 660, 710, 790, 840, 890, 950, 1000, 1050, 1100];
    var periods = (pageData.periods || NOTICE_DEFAULT_PERIODS).slice();
    var grid = (pageData.grid || []).map(function (row) { return row.slice(); });
    while (grid.length < periods.length) grid.push(['', '', '', '', '']);

    var periodWindows = [];
    for (var p = 0; p < 12; p++) {
      periodWindows.push({ startMin: defaultStartsMin[p], endMin: defaultEndsMin[p] });
    }
    try {
      var dataSheet = ss.getSheetByName('✅資料');
      if (dataSheet) {
        var tz = ss.getSpreadsheetTimeZone() || 'Asia/Taipei';
        var tVals = dataSheet.getRange('D10:E21').getValues();
        var tDisp = dataSheet.getRange('D10:E21').getDisplayValues();
        for (var pi = 0; pi < tVals.length; pi++) {
          var sHm = (typeof formatTimeHm_ === 'function') ? formatTimeHm_(tVals[pi][0], tDisp[pi][0], tz) : '';
          var eHm = (typeof formatTimeHm_ === 'function') ? formatTimeHm_(tVals[pi][1], tDisp[pi][1], tz) : '';
          var sm = sHm.match(/^(\d{2}):(\d{2})$/);
          var em = eHm.match(/^(\d{2}):(\d{2})$/);
          if (sm && em && !(sHm === '00:00' && eHm === '00:00')) {
            periodWindows[pi] = {
              startMin: Number(sm[1]) * 60 + Number(sm[2]),
              endMin: Number(em[1]) * 60 + Number(em[2])
            };
          }
        }
      }
    } catch (_) {}

    // 讀取自訂「活動名稱→學生代號對照表」與共用「📋列表日曆同步規則」（辨識 忽略／小團體／班級輔導）
    var customMaps = (typeof loadCalendarNameMappings_ === 'function') ? loadCalendarNameMappings_() : [];
    var ignoreKeywords = [];
    var groupKeywords = ['團輔', '團體輔導', '小團體'];
    var classKeywords = ['班輔', '班級輔導', '入班輔導', '入班'];
    try {
      if (typeof loadListCalendarSyncConfig_ === 'function') {
        var syncCfg = loadListCalendarSyncConfig_();
        (syncCfg.rules || []).forEach(function (r) {
          if (!Array.isArray(r.keywords)) return;
          var svc = String(r.serviceItem || '');
          r.keywords.forEach(function (kw) {
            var k = String(kw || '').trim().toLowerCase();
            if (!k) return;
            if (r.action === 'ignore') {
              if (ignoreKeywords.indexOf(k) === -1) ignoreKeywords.push(k);
            } else if (r.action === 'service') {
              if (svc.indexOf('團體') !== -1 || svc.indexOf('團輔') !== -1) {
                if (groupKeywords.indexOf(k) === -1) groupKeywords.push(k);
              } else if (svc.indexOf('班輔') !== -1 || svc.indexOf('入班') !== -1 || svc.indexOf('班級') !== -1) {
                if (classKeywords.indexOf(k) === -1) classKeywords.push(k);
              }
            }
          });
        });
      }
    } catch (_) {}

    var allStudents = pageData.allDataStudents || readAllDataStudentsForNotice_(ss);
    var useConverted = String(pageData.displayMode || '').indexOf('名稱轉換') !== -1;
    var useAutoId = String(pageData.displayMode || '').indexOf('自動編號') !== -1;

    var studentMetaUpdates = Object.assign({}, pageData.studentMetaMap || {});
    var slotMetaUpdates = Object.assign({}, pageData.slotMetaMap || {});
    var extraPool = [];
    var placedCount = 0;
    var ignoredCount = 0;
    var collisionCount = 0;
    var periodsExpanded = false;
    var dayIndexMap = {};
    for (var di = 0; di < 5; di++) dayIndexMap[weekDates[di].ymd] = di;

    function formatStudentForMode(stObj) {
      if (!stObj) return '';
      if (useAutoId && stObj.autoId) return stObj.autoId;
      if (useConverted && stObj.convertedName) return stObj.convertedName;
      return stObj.studentId;
    }

    // 0b. 依使用者已啟用的通知單類別關鍵字（＋共用 📋列表日曆規則）自動辨識類別
    var enabledCats = (stored.categories || []).filter(function (c) { return c.enabled !== false; });
    var catById = {};
    enabledCats.forEach(function (c) { catById[c.id] = c; });

    events.forEach(function (ev) {
      var rawTitle = ev.title;
      var titleLower = rawTitle.toLowerCase();

      // 0. 若命中日曆同步的忽略關鍵字（如晨會、休假），略過不排進輔導通知單
      var isIgnored = ignoreKeywords.some(function (kw) { return kw && titleLower.indexOf(kw) !== -1; });
      if (isIgnored) {
        ignoredCount++;
        return;
      }

      // 先比對自訂與內建啟用類別的關鍵字（非 indiv 優先）
      var detectedCat = catById['indiv'] || enabledCats[0];
      for (var ci = 0; ci < enabledCats.length; ci++) {
        var cObj = enabledCats[ci];
        if (cObj.id === 'indiv') continue;
        var kws = (cObj.keywords || []).map(function (k) { return String(k || '').toLowerCase(); });
        if (cObj.id === 'group') kws = kws.concat(groupKeywords);
        if (cObj.id === 'class') kws = kws.concat(classKeywords);
        if (kws.some(function (kw) { return kw && titleLower.indexOf(kw) !== -1; })) {
          detectedCat = cObj;
          break;
        }
      }
      var detectedType = detectedCat ? detectedCat.id : 'indiv';

      var structured = parseStructuredCounselingEvent_(rawTitle);
      var stuKey = rawTitle;
      var matchedDataStu = null;
      var mapped = false;

      // 1. 優先套用使用者自訂「活動名稱 → 學生代號」對照表
      var normTitle = normalizeMatchKey_(rawTitle);
      for (var mi = 0; mi < customMaps.length; mi++) {
        var mk = String(customMaps[mi].eventKeyword || '').trim();
        var mv = String(customMaps[mi].studentId || '').trim();
        if (mk && mv && (rawTitle.indexOf(mk) !== -1 || normTitle.indexOf(normalizeMatchKey_(mk)) !== -1)) {
          stuKey = mv;
          matchedDataStu = matchStudentInDataList_(mv, allStudents);
          if (matchedDataStu) stuKey = formatStudentForMode(matchedDataStu);
          mapped = true;
          break;
        }
      }

      // 2. 否則以結構化解析結果或標題比對「✅資料」學生清單
      if (!mapped) {
        var lookupText = structured ? structured.cleanStudentKey : rawTitle;
        matchedDataStu = matchStudentInDataList_(lookupText, allStudents);
        if (matchedDataStu) {
          stuKey = formatStudentForMode(matchedDataStu);
        } else if (structured) {
          stuKey = structured.cleanStudentKey;
        }
      }

      // 3. 建立並寫入乾淨的學生通知單資訊（保留結構化解析出的諮商室、年級、班級、姓名）
      var baseMeta = parseNoticeStudentMeta_(stuKey);
      var existingMeta = studentMetaUpdates[stuKey];
      var cleanExisting = (existingMeta && !isCorruptedNoticeMeta_(existingMeta)) ? existingMeta : {};
      var parsedName = '';
      if (matchedDataStu) {
        parsedName = useConverted ? matchedDataStu.pureName : matchedDataStu.pureNameFromId;
      } else if (structured) {
        parsedName = structured.name;
      } else {
        parsedName = baseMeta.name;
      }

      studentMetaUpdates[stuKey] = {
        grade: (structured && structured.grade) || (matchedDataStu && matchedDataStu.grade) || cleanExisting.grade || baseMeta.grade || '',
        classNum: (structured && structured.classNum) || (matchedDataStu && matchedDataStu.classNum) || cleanExisting.classNum || baseMeta.classNum || '',
        seat: (structured && structured.seat) || cleanExisting.seat || (matchedDataStu && matchedDataStu.seat) || baseMeta.seat || '',
        name: parsedName || cleanExisting.name || stuKey,
        room: (structured && structured.room) || cleanExisting.room || stored.defaultRoom || ''
      };

      if (ev.isAllDay) {
        if (extraPool.indexOf(stuKey) === -1) extraPool.push(stuKey);
        return;
      }

      var evStart = ev.startTime;
      var evYmd = formatNoticeYmd_(evStart);
      var colIdx = dayIndexMap[evYmd];
      if (colIdx === undefined) return;

      // 4. 決定排入節次：優先使用活動標題內的「#第幾節」，找不到再比對活動開始時間
      var bestRow = -1;
      if (structured && structured.periodLabel) {
        var idxByTag = periods.indexOf(structured.periodLabel);
        if (idxByTag !== -1) {
          bestRow = idxByTag;
        } else if (/^\d{1,2}$/.test(structured.periodLabel) && Number(structured.periodLabel) >= 8 && Number(structured.periodLabel) <= 12) {
          // 動態補齊節次直到目標節次（例如出現 #八 時自動加出第 8 節）
          var targetNum = Number(structured.periodLabel);
          var lastNum = 7;
          for (var x = periods.length - 1; x >= 0; x--) {
            if (/^\d+$/.test(periods[x])) { lastNum = Number(periods[x]); break; }
          }
          for (var n = lastNum + 1; n <= targetNum; n++) {
            periods.push(String(n));
            grid.push(['', '', '', '', '']);
            periodsExpanded = true;
          }
          bestRow = periods.indexOf(structured.periodLabel);
        }
      }

      if (bestRow === -1) {
        var evMin = evStart.getHours() * 60 + evStart.getMinutes();
        var bestDist = 9999;
        for (var r = 0; r < periods.length; r++) {
          var pw = periodWindows[r] || { startMin: 910 + (r - 8) * 50, endMin: 950 + (r - 8) * 50 };
          if (evMin >= pw.startMin - 10 && evMin <= pw.endMin) {
            bestRow = r;
            bestDist = 0;
            break;
          }
          var dist = Math.abs(evMin - pw.startMin);
          if (dist < bestDist) {
            bestDist = dist;
            bestRow = r;
          }
        }
        if (bestDist > 40) bestRow = -1;
      }

      if (bestRow !== -1) {
        var curCell = grid[bestRow][colIdx];
        var slotKey = bestRow + '_' + colIdx;
        // 若該格為空，或是先前舊版寫入的原始未清理標題（如含 👶🏻 4. #七），直接升級寫入乾淨代號
        if (!curCell || curCell === rawTitle || normalizeMatchKey_(curCell) === normalizeMatchKey_(rawTitle)) {
          grid[bestRow][colIdx] = stuKey;
          placedCount++;
          // ✨ 同步後也一併保留在待排清單，讓使用者能在待排名單清楚看到「✓ 已排定」狀態
          if (extraPool.indexOf(stuKey) === -1) extraPool.push(stuKey);
          // 依辨識類別的版型（班級通知型／多人團體／個人單人）寫入 slotMeta
          if (detectedCat && detectedCat.templateType === 'class') {
            var clsMatch = rawTitle.match(/(\d)(\d{2})/) || stuKey.match(/(\d)(\d{2})/);
            slotMetaUpdates[slotKey] = {
              type: detectedType,
              grade: clsMatch ? clsMatch[1] : (studentMetaUpdates[stuKey].grade || ''),
              classNum: clsMatch ? String(Number(clsMatch[2])) : (studentMetaUpdates[stuKey].classNum || ''),
              locationType: 'original',
              locationName: ''
            };
          } else if (detectedCat && detectedCat.multiMember) {
            var prevSlot = slotMetaUpdates[slotKey];
            if (!prevSlot || prevSlot.type !== detectedType) {
              var seededMembers = Array.isArray(detectedCat.defaultMembers) && detectedCat.defaultMembers.length
                ? detectedCat.defaultMembers.map(function (m) {
                    return { grade: m.grade || '', classNum: m.classNum || '', seat: m.seat || '', name: m.name || '' };
                  })
                : [];
              slotMetaUpdates[slotKey] = {
                type: detectedType,
                groupTitle: rawTitle,
                room: (structured && structured.room) || detectedCat.defaultRoom || stored.defaultRoom || '',
                members: seededMembers
              };
            }
          } else {
            slotMetaUpdates[slotKey] = { type: detectedType };
          }
        } else if (curCell !== stuKey) {
          collisionCount++;
          if (extraPool.indexOf(stuKey) === -1) extraPool.push(stuKey);
        }
      } else {
        if (extraPool.indexOf(stuKey) === -1) extraPool.push(stuKey);
      }
    });

    if (placedCount > 0 || periodsExpanded || Object.keys(studentMetaUpdates).length > 0) {
      saveNoticeSchedule({
        periods: periodsExpanded ? periods : undefined,
        grid: grid,
        studentMetaMap: studentMetaUpdates,
        slotMetaMap: slotMetaUpdates
      });
    }

    var fresh = getNoticePageData();
    extraPool.forEach(function (name) {
      if (fresh.pool.indexOf(name) === -1) fresh.pool.unshift(name);
    });

    return {
      ok: true,
      calendarName: fetched.calendarName,
      totalEvents: events.length,
      placedCount: placedCount,
      ignoredCount: ignoredCount,
      collisionCount: collisionCount,
      extraPoolCount: extraPool.length,
      periodsExpanded: periodsExpanded,
      data: fresh
    };
  } catch (e) {
    return { ok: false, error: '同步日曆失敗：' + e.message };
  }
}

function openNoticeBoardModal(initialTab) {
  var tmpl = HtmlService.createTemplateFromFile('NoticeBoardModal');
  tmpl.initialDataJson = 'null';
  var allowed = ['guide', 'settings', 'board', 'listEdit', 'print'];
  tmpl.initialTab = allowed.indexOf(initialTab) !== -1 ? initialTab : 'board';
  var html = tmpl.evaluate()
    .setWidth(1160)
    .setHeight(730)
    .setTitle('📢 通知單排課與列印工作台');
  SpreadsheetApp.getUi().showModalDialog(html, '📢 通知單排課與列印工作台');
  return { ok: true };
}

function getLineSeedFontData(weightKey) {
  var w = String(weightKey || '400');
  var patterns = {
    '800': { include: /(eb|extrabold|extra[_-]?bold|heavy|black)/i, exclude: null },
    '700': { include: /(bd|bold)/i, exclude: /(eb|extrabold|extra[_-]?bold)/i },
    '400': { include: /(rg|regular|normal|book)/i, exclude: null },
    '100': { include: /(th|thin|light)/i, exclude: null }
  };
  var spec = patterns[w] || patterns['400'];

  try {
    var folder = DriveApp.getFolderById(NOTICE_LINE_SEED_FOLDER_ID);
    var files = folder.getFiles();
    var candidates = [];

    while (files.hasNext()) {
      var f = files.next();
      var name = f.getName() || '';
      var lower = name.toLowerCase();
      var extRank = 0;
      var format = '';
      var mimeType = '';
      if (/\.woff2$/.test(lower)) { extRank = 4; format = 'woff2'; mimeType = 'font/woff2'; }
      else if (/\.woff$/.test(lower)) { extRank = 3; format = 'woff'; mimeType = 'font/woff'; }
      else if (/\.ttf$/.test(lower)) { extRank = 2; format = 'truetype'; mimeType = 'font/ttf'; }
      else if (/\.otf$/.test(lower)) { extRank = 1; format = 'opentype'; mimeType = 'font/otf'; }
      else continue;

      if (!spec.include.test(name)) continue;
      if (spec.exclude && spec.exclude.test(name)) continue;

      candidates.push({ file: f, name: name, extRank: extRank, format: format, mimeType: mimeType });
    }

    if (!candidates.length) {
      return { ok: false, weightKey: w, error: '資料夾中找不到對應字重（' + w + '）的字體檔案' };
    }
    candidates.sort(function (a, b) { return b.extRank - a.extRank; });
    var chosen = candidates[0];
    var bytes = chosen.file.getBlob().getBytes();
    if (bytes.length > 7 * 1024 * 1024) {
      return { ok: false, weightKey: w, error: '字體檔案過大（' + Math.round(bytes.length / 1024 / 1024 * 10) / 10 + ' MB），請改用 woff2 或精簡版' };
    }
    return {
      ok: true,
      weightKey: w,
      fileName: chosen.name,
      format: chosen.format,
      mimeType: chosen.mimeType,
      base64: Utilities.base64Encode(bytes)
    };
  } catch (e) {
    return { ok: false, weightKey: w, error: '讀取 LINE Seed 字體失敗：' + e.message };
  }
}
