/**
 * =========================================================================
 * 🐞 問題診斷錄製與去識別化匯出模組（DiagRecorder.js）
 * =========================================================================
 * 設計原則：
 * 1. 預設關閉完整錄製（零負擔）；平常僅於 DocumentCache 暫存最近 25 筆去識別化錯誤。
 * 2. 開啟「完整診斷記錄」後自動 24 小時失效，跨側邊欄與所有彈窗收集操作時間軸與 RPC 軌跡。
 * 3. 嚴格個案隱私去識別化：絕不記錄學生姓名、代號、導師、備註、日曆標題、信箱等文字內容。
 * 4. 所有寫入皆吞除例外，絕不影響老師正常填報或試算表功能。
 * 5. DocumentProperties 不會隨「建立副本」複製，並整合 AdminReset.js 發佈前清理。
 * =========================================================================
 */

var DIAG_PROP_STATE = 'diag_rec_state_v1';
var DIAG_PROP_CHUNK_PREFIX = 'diag_rec_chunk_';
var DIAG_CACHE_UNTIL_KEY = 'diag_until_v1';
var DIAG_CACHE_PASSIVE_KEY = 'diag_passive_errs_v1';
var DIAG_MAX_CHUNKS = 14;
var DIAG_MAX_CHUNK_CHARS = 7800;
var DIAG_MAX_EVENTS = 360;
var DIAG_MAX_PASSIVE_ERRS = 25;
var DIAG_DEFAULT_HOURS = 24;
var DIAG_CONTACT_URL = 'http://bit.ly/GMTrobot';
var DIAG_DEV_EMAIL = '';

var DIAG_SKIP_FNS = {
  getSidebarHeartbeat: true,
  appendDiagEvents: true,
  getDiagRecorderStatus: true,
  setDiagRecorderEnabled: true,
  clearDiagRecorderLogs: true,
  exportDiagReport: true,
  markDiagMoment: true
};

var DIAG_SAFE_KEY_RE = /^(ok|status|mode|sheet|sheetName|view|page|channel|version|count|total|len|length|durationMs|code|httpCode|step|action|type|level|symptom|repairId|enabled|active|hasError|errorCount|warnCount|rowCount|colCount|skipped|imported|updated|deleted|created|tab|isMonth|isWebApp|fn|src|tag|elId)$/i;
var DIAG_SAFE_STD_SHEETS = {
  '🎉歡迎頁': true,
  '🚚搬資料': true,
  '📋列表': true,
  '⌛填報': true,
  '🧮統計': true,
  '📋個別': true,
  '✅資料': true,
  '📢通知': true,
  '不要碰我!': true,
  '⚙️系統設定': true,
  '✅temp': true
};
var DIAG_EMAIL_RE = /[^\s@"'<>]+@[^\s@"'<>]+\.[^\s@"'<>]+/g;

function maskDiagEmails_(str) {
  return String(str || '').replace(DIAG_EMAIL_RE, '<email>');
}

function getSafeSheetLabel_(name, sheetObj) {
  var s = String(name || '').trim();
  if (!s) return '';
  if (DIAG_SAFE_STD_SHEETS[s]) return s;
  if (sheetObj && typeof isMonthReportSheet_ === 'function') {
    try {
      if (isMonthReportSheet_(sheetObj)) return '月報表(' + s.replace(/[^\d年月份._-]/g, '') + ')';
    } catch (_) {}
  }
  if (/^\d{2,4}[-年./]?\d{1,2}月?$/.test(s) || /^月報/.test(s)) {
    return s;
  }
  return '自訂工作表(len=' + s.length + ')';
}

function getDiagState_() {
  var now = Date.now();
  var def = { enabled: false, startedAt: 0, expiresAt: 0 };
  try {
    var cache = CacheService.getDocumentCache();
    var raw = PropertiesService.getDocumentProperties().getProperty(DIAG_PROP_STATE);
    if (!raw) {
      if (cache) cache.put(DIAG_CACHE_UNTIL_KEY, '0', 300);
      return def;
    }
    var st = JSON.parse(raw);
    if (!st || typeof st !== 'object') return def;
    var enabled = !!st.enabled;
    var startedAt = Number(st.startedAt) || 0;
    var expiresAt = Number(st.expiresAt) || 0;
    if (enabled && (!expiresAt || now > expiresAt)) {
      enabled = false;
      expiresAt = 0;
      try {
        PropertiesService.getDocumentProperties().setProperty(
          DIAG_PROP_STATE,
          JSON.stringify({ enabled: false, startedAt: startedAt, expiresAt: 0 })
        );
      } catch (_) {}
    }
    if (cache) cache.put(DIAG_CACHE_UNTIL_KEY, enabled ? String(expiresAt) : '0', 300);
    return { enabled: enabled, startedAt: startedAt, expiresAt: expiresAt };
  } catch (_) {
    return def;
  }
}

function isDiagModeActive_() {
  var now = Date.now();
  try {
    var cache = CacheService.getDocumentCache();
    if (cache) {
      var cached = cache.get(DIAG_CACHE_UNTIL_KEY);
      if (cached !== null && cached !== undefined) {
        var until = Number(cached) || 0;
        return until > now;
      }
    }
  } catch (_) {}
  return getDiagState_().enabled;
}

function sanitizeDiagError_(msg) {
  var s = maskDiagEmails_(String(msg || '').replace(/[\r\n]+/g, ' ').trim());
  if (s.length > 240) s = s.slice(0, 240) + '...';
  return s;
}

function sanitizeDiagLabel_(val, maxLen) {
  var lim = maxLen || 36;
  var s = maskDiagEmails_(String(val || '').replace(/\s+/g, ' ').trim());
  if (s.length > lim) s = s.slice(0, lim) + '…';
  return s;
}

function sanitizeDiagValue_(val, keyName, depth) {
  var d = depth || 0;
  if (val === null || val === undefined) return val;
  var t = typeof val;
  if (t === 'boolean') return val;
  if (t === 'number') return isFinite(val) ? val : String(val);
  if (val instanceof Date) {
    return isNaN(val.getTime()) ? '<InvalidDate>' : val.toISOString().slice(0, 10);
  }
  if (Array.isArray(val)) {
    return '[Array len=' + val.length + ']';
  }
  if (t === 'string') {
    var kn = String(keyName || '');
    if (kn && DIAG_SAFE_KEY_RE.test(kn) && val.length <= 60) {
      return maskDiagEmails_(val);
    }
    return '<str:len=' + val.length + '>';
  }
  if (t === 'object') {
    var keys;
    try { keys = Object.keys(val); } catch (_) { return '[Object]'; }
    if (d >= 2) {
      return '[Object keys=' + keys.length + ']';
    }
    var out = {};
    var limit = Math.min(keys.length, 12);
    for (var i = 0; i < limit; i++) {
      var k = keys[i];
      try {
        if (/^(error|err|errMsg|message)$/i.test(k) && typeof val[k] === 'string') {
          out[k] = sanitizeDiagError_(val[k]);
        } else {
          out[k] = sanitizeDiagValue_(val[k], k, d + 1);
        }
      } catch (_) {
        out[k] = '<unreadable>';
      }
    }
    if (keys.length > limit) out._moreKeys = keys.length - limit;
    return out;
  }
  if (t === 'function') return '[Function]';
  return '<' + t + '>';
}

function sanitizeDiagArgs_(argsLike) {
  if (!argsLike) return [];
  var n = Math.min(argsLike.length || 0, 8);
  var out = [];
  for (var i = 0; i < n; i++) {
    out.push(sanitizeDiagValue_(argsLike[i], '', 0));
  }
  if ((argsLike.length || 0) > n) out.push('...+' + (argsLike.length - n));
  return out;
}

function resolveBackendStack_(stackStr) {
  var raw = String(stackStr || '').trim();
  if (!raw) return '';
  var fileMap = (typeof __DIAG_BACKEND_FILE_MAP__ !== 'undefined' && Array.isArray(__DIAG_BACKEND_FILE_MAP__))
    ? __DIAG_BACKEND_FILE_MAP__
    : [];
  var lines = raw.split(/\r?\n/).slice(0, 10);
  var mapped = lines.map(function (ln) {
    var cleaned = maskDiagEmails_(String(ln || '').trim());
    var m = cleaned.match(/(?:<anonymous>|backend\.js|Function):(\d+):(\d+)\)?$/i)
      || cleaned.match(/\beval\b[^)\n]*?:(\d+):(\d+)\)?$/i)
      || cleaned.match(/\bline\s+(\d+)\b/i);
    if (m && fileMap.length) {
      var lineNo = parseInt(m[1], 10);
      // new Function() wrapper adds 2 header lines in V8
      var adj = lineNo > 2 ? (lineNo - 2) : lineNo;
      for (var i = 0; i < fileMap.length; i++) {
        var f = fileMap[i];
        if (adj >= f.startLine && adj <= f.endLine) {
          var rel = adj - f.startLine + 1;
          cleaned += ' [' + f.file + ':~L' + rel + ']';
          break;
        }
      }
    }
    return cleaned;
  });
  var res = mapped.join('\n');
  if (res.length > 900) res = res.slice(0, 900) + '...';
  return res;
}

function readPassiveErrors_() {
  try {
    var cache = CacheService.getDocumentCache();
    if (!cache) return [];
    var raw = cache.get(DIAG_CACHE_PASSIVE_KEY);
    if (!raw) return [];
    var arr = JSON.parse(raw);
    return Array.isArray(arr) ? arr : [];
  } catch (_) {
    return [];
  }
}

function appendPassiveError_(ev) {
  if (!ev) return;
  try {
    var cache = CacheService.getDocumentCache();
    if (!cache) return;
    var arr = readPassiveErrors_();
    arr.push(ev);
    if (arr.length > DIAG_MAX_PASSIVE_ERRS) {
      arr = arr.slice(arr.length - DIAG_MAX_PASSIVE_ERRS);
    }
    var json = JSON.stringify(arr);
    while (json.length > 48000 && arr.length > 1) {
      arr.shift();
      json = JSON.stringify(arr);
    }
    cache.put(DIAG_CACHE_PASSIVE_KEY, json, 21600);
  } catch (_) {}
}

function readDiagEvents_() {
  try {
    var props = PropertiesService.getDocumentProperties();
    var all = props.getProperties();
    var parts = [];
    for (var i = 0; i < DIAG_MAX_CHUNKS; i++) {
      var val = all[DIAG_PROP_CHUNK_PREFIX + i];
      if (!val) break;
      parts.push(val);
    }
    if (!parts.length) return [];
    var arr = JSON.parse(parts.join(''));
    return Array.isArray(arr) ? arr : [];
  } catch (_) {
    return [];
  }
}

function writeDiagEventsRaw_(events) {
  try {
    var arr = Array.isArray(events) ? events.slice() : [];
    if (arr.length > DIAG_MAX_EVENTS) {
      arr = arr.slice(arr.length - DIAG_MAX_EVENTS);
    }
    var maxTotal = DIAG_MAX_CHUNKS * DIAG_MAX_CHUNK_CHARS;
    var json = JSON.stringify(arr);
    while (json.length > maxTotal && arr.length > 1) {
      var dropCount = Math.max(1, Math.floor(arr.length * 0.1));
      arr.splice(0, dropCount);
      json = JSON.stringify(arr);
    }
    var totalChunks = Math.ceil(json.length / DIAG_MAX_CHUNK_CHARS) || 0;
    var props = PropertiesService.getDocumentProperties();
    for (var i = 0; i < DIAG_MAX_CHUNKS; i++) {
      var key = DIAG_PROP_CHUNK_PREFIX + i;
      if (i < totalChunks) {
        props.setProperty(key, json.slice(i * DIAG_MAX_CHUNK_CHARS, (i + 1) * DIAG_MAX_CHUNK_CHARS));
      } else {
        props.deleteProperty(key);
      }
    }
    return arr.length;
  } catch (_) {
    return 0;
  }
}

function appendDiagEventsInternal_(newEvents) {
  if (!Array.isArray(newEvents) || !newEvents.length) return 0;
  var lock = null;
  var locked = false;
  try {
    lock = LockService.getDocumentLock();
    locked = lock.tryLock(2500);
    if (!locked) return 0;
    var existing = readDiagEvents_();
    for (var i = 0; i < newEvents.length; i++) {
      if (newEvents[i]) existing.push(newEvents[i]);
    }
    return writeDiagEventsRaw_(existing);
  } catch (_) {
    return 0;
  } finally {
    if (locked && lock) {
      try { lock.releaseLock(); } catch (_) {}
    }
  }
}

function sanitizeClientDiagEvent_(raw) {
  if (!raw || typeof raw !== 'object') return null;
  var ev = {
    ts: Number(raw.ts) || Date.now(),
    src: 'fe',
    type: sanitizeDiagLabel_(raw.type || 'event', 28)
  };
  if (raw.view) ev.view = sanitizeDiagLabel_(raw.view, 40);
  if (raw.level) ev.level = sanitizeDiagLabel_(raw.level, 16);
  if (raw.fn) ev.fn = sanitizeDiagLabel_(raw.fn, 56);
  if (raw.ms !== undefined && raw.ms !== null && isFinite(Number(raw.ms))) {
    ev.ms = Math.round(Number(raw.ms));
  }
  if (raw.tag) ev.tag = sanitizeDiagLabel_(raw.tag, 20);
  if (raw.elId) ev.elId = sanitizeDiagLabel_(raw.elId, 48);
  if (raw.label) ev.label = sanitizeDiagLabel_(raw.label, 36);
  if (raw.sheet) ev.sheet = getSafeSheetLabel_(raw.sheet);
  if (raw.err) ev.err = sanitizeDiagError_(raw.err);
  if (raw.stack) {
    var st = maskDiagEmails_(String(raw.stack || '').trim());
    ev.stack = st.length > 700 ? st.slice(0, 700) + '...' : st;
  }
  if (Array.isArray(raw.argsShape)) {
    ev.argsShape = raw.argsShape.slice(0, 8).map(function (x) {
      return sanitizeDiagLabel_(String(x || ''), 30);
    });
  }
  if (raw.note) {
    ev.note = sanitizeDiagLabel_(raw.note, 240);
  }
  return ev;
}

/**
 * 自動包裝所有匯出後端函式（由 scripts/build-dist.js 注入呼叫）
 */
function __diagWrapFn_(fnName, fn) {
  if (typeof fn !== 'function' || DIAG_SKIP_FNS[fnName]) return fn;
  return function () {
    var active = isDiagModeActive_();
    var t0 = Date.now();
    try {
      var res = fn.apply(this, arguments);
      if (active) {
        var isLogicalFail = !!(res && typeof res === 'object' && res.ok === false);
        appendDiagEventsInternal_([{
          ts: Date.now(),
          src: 'be',
          type: isLogicalFail ? 'be_rpc_fail' : 'be_rpc_ok',
          level: isLogicalFail ? 'warn' : 'info',
          fn: fnName,
          ms: Date.now() - t0,
          args: sanitizeDiagArgs_(arguments),
          res: sanitizeDiagValue_(res, 'res', 0),
          err: isLogicalFail ? sanitizeDiagError_(res.error || 'ok=false') : undefined
        }]);
      }
      return res;
    } catch (e) {
      var errEv = {
        ts: Date.now(),
        src: 'be',
        type: 'be_throw',
        level: 'error',
        fn: fnName,
        ms: Date.now() - t0,
        args: sanitizeDiagArgs_(arguments),
        err: sanitizeDiagError_(e && e.message ? e.message : String(e)),
        stack: resolveBackendStack_(e && e.stack ? e.stack : '')
      };
      if (active) {
        appendDiagEventsInternal_([errEv]);
      } else {
        appendPassiveError_(errEv);
      }
      throw e;
    }
  };
}

function buildDiagStatusPayload_() {
  var st = getDiagState_();
  var now = Date.now();
  var remainMin = st.enabled ? Math.max(0, Math.ceil((st.expiresAt - now) / 60000)) : 0;
  var verInfo = { version: 'local', channel: 'local' };
  try {
    if (typeof __getCoreVersionInfo_ === 'function') verInfo = __getCoreVersionInfo_() || verInfo;
  } catch (_) {}
  return {
    ok: true,
    enabled: st.enabled,
    startedAt: st.startedAt,
    expiresAt: st.expiresAt,
    remainMin: remainMin,
    eventCount: readDiagEvents_().length,
    passiveErrCount: readPassiveErrors_().length,
    version: verInfo.version || '未知',
    channel: verInfo.channel || 'main',
    contactUrl: DIAG_CONTACT_URL,
    devEmail: DIAG_DEV_EMAIL
  };
}

function getDiagRecorderStatus() {
  try {
    return buildDiagStatusPayload_();
  } catch (e) {
    return {
      ok: false,
      enabled: false,
      remainMin: 0,
      eventCount: 0,
      passiveErrCount: 0,
      contactUrl: DIAG_CONTACT_URL,
      devEmail: DIAG_DEV_EMAIL,
      error: sanitizeDiagError_(e && e.message)
    };
  }
}

function setDiagRecorderEnabled(enable, hours) {
  try {
    var turnOn = !!enable;
    var durHours = Number(hours);
    if (!isFinite(durHours) || durHours <= 0 || durHours > 168) durHours = DIAG_DEFAULT_HOURS;
    var now = Date.now();
    var stateObj = turnOn
      ? { enabled: true, startedAt: now, expiresAt: now + Math.round(durHours * 3600000) }
      : { enabled: false, startedAt: getDiagState_().startedAt || 0, expiresAt: 0 };

    PropertiesService.getDocumentProperties().setProperty(DIAG_PROP_STATE, JSON.stringify(stateObj));
    try {
      var cache = CacheService.getDocumentCache();
      if (cache) cache.put(DIAG_CACHE_UNTIL_KEY, turnOn ? String(stateObj.expiresAt) : '0', 300);
    } catch (_) {}

    appendDiagEventsInternal_([{
      ts: now,
      src: 'sys',
      type: turnOn ? 'mode_on' : 'mode_off',
      level: 'info',
      note: turnOn ? ('開啟完整診斷記錄（' + durHours + ' 小時）') : '手動暫停完整診斷記錄'
    }]);

    return buildDiagStatusPayload_();
  } catch (e) {
    return { ok: false, error: '切換診斷記錄失敗：' + sanitizeDiagError_(e && e.message) };
  }
}

function appendDiagEvents(clientEvents) {
  try {
    if (!Array.isArray(clientEvents) || !clientEvents.length) {
      return { ok: true, accepted: 0 };
    }
    var active = isDiagModeActive_();
    var slice = clientEvents.slice(0, 60);
    var cleaned = [];
    var passiveAdded = 0;

    for (var i = 0; i < slice.length; i++) {
      var ev = sanitizeClientDiagEvent_(slice[i]);
      if (!ev) continue;
      if (active) {
        cleaned.push(ev);
      } else if (ev.type === 'fe_error' || ev.type === 'fe_unhandled' || ev.type === 'fe_rpc_err' || ev.type === 'fe_rpc_fail') {
        appendPassiveError_(ev);
        passiveAdded++;
      }
    }

    var total = 0;
    if (active && cleaned.length) {
      total = appendDiagEventsInternal_(cleaned);
    }
    return { ok: true, active: active, accepted: active ? cleaned.length : passiveAdded, eventCount: total };
  } catch (_) {
    return { ok: false, accepted: 0 };
  }
}

function markDiagMoment(noteText, viewName, activeSheet) {
  try {
    var note = sanitizeDiagLabel_(noteText || '使用者標記此處異常', 240);
    var ev = {
      ts: Date.now(),
      src: 'user',
      type: 'user_mark',
      level: 'warn',
      view: sanitizeDiagLabel_(viewName || 'ListSidebar.html', 40),
      sheet: getSafeSheetLabel_(activeSheet || ''),
      note: note
    };
    var count = appendDiagEventsInternal_([ev]);
    if (!count && !isDiagModeActive_()) {
      appendPassiveError_(ev);
    }
    return { ok: true, eventCount: count || readDiagEvents_().length, mark: ev };
  } catch (e) {
    return { ok: false, error: '標記失敗：' + sanitizeDiagError_(e && e.message) };
  }
}

function clearDiagRecorderLogs(disableToo) {
  try {
    var props = PropertiesService.getDocumentProperties();
    for (var i = 0; i < DIAG_MAX_CHUNKS; i++) {
      props.deleteProperty(DIAG_PROP_CHUNK_PREFIX + i);
    }
    if (disableToo !== false) {
      props.setProperty(DIAG_PROP_STATE, JSON.stringify({ enabled: false, startedAt: 0, expiresAt: 0 }));
    }
    try {
      var cache = CacheService.getDocumentCache();
      if (cache) {
        cache.remove(DIAG_CACHE_PASSIVE_KEY);
        if (disableToo !== false) cache.put(DIAG_CACHE_UNTIL_KEY, '0', 300);
      }
    } catch (_) {}
    return buildDiagStatusPayload_();
  } catch (e) {
    return { ok: false, error: '清除失敗：' + sanitizeDiagError_(e && e.message) };
  }
}

function collectDiagSnapshot_(ss, tz) {
  var snap = {
    timeZone: tz,
    activeSheet: '',
    sheets: [],
    triggers: [],
    sysConfigKeys: [],
    formulaErrors: []
  };

  try {
    var activeSh = ss.getActiveSheet();
    if (activeSh) snap.activeSheet = getSafeSheetLabel_(activeSh.getName(), activeSh);
  } catch (_) {}

  try {
    var allSheets = ss.getSheets();
    snap.sheets = allSheets.map(function (sh) {
      return {
        name: getSafeSheetLabel_(sh.getName(), sh),
        hidden: !!sh.isSheetHidden(),
        lastRow: sh.getLastRow(),
        lastCol: sh.getLastColumn(),
        maxRows: sh.getMaxRows(),
        maxCols: sh.getMaxColumns()
      };
    });
  } catch (_) {}

  try {
    var trigs = ScriptApp.getProjectTriggers();
    snap.triggers = trigs.map(function (t) {
      var et = '';
      try { et = String(t.getEventType()); } catch (_) {}
      return { handler: t.getHandlerFunction(), eventType: et };
    });
  } catch (_) {}

  try {
    var sysSh = ss.getSheetByName('⚙️系統設定');
    if (sysSh && sysSh.getLastRow() >= 2) {
      var kVals = sysSh.getRange(2, 1, Math.min(sysSh.getLastRow() - 1, 80), 1).getDisplayValues();
      snap.sysConfigKeys = kVals
        .map(function (r) { return String(r[0] || '').trim(); })
        .filter(Boolean)
        .map(function (k) { return k.slice(0, 48); });
    }
  } catch (_) {}

  try {
    if (typeof scanSheetFormulaErrors_ === 'function') {
      var coreList = (typeof SHEET_DOCTOR_CORE_SHEETS !== 'undefined' && Array.isArray(SHEET_DOCTOR_CORE_SHEETS))
        ? SHEET_DOCTOR_CORE_SHEETS
        : ['📋列表', '✅資料', '⌛填報', '🧮統計', '📋個別', '不要碰我!'];
      var hits = [];
      for (var i = 0; i < coreList.length && hits.length < 20; i++) {
        var shObj = ss.getSheetByName(coreList[i]);
        if (!shObj) continue;
        var shHits = scanSheetFormulaErrors_(shObj, 260, 26) || [];
        for (var j = 0; j < shHits.length && hits.length < 20; j++) {
          hits.push({
            sheet: getSafeSheetLabel_(shHits[j].sheet, shObj),
            a1: shHits[j].a1,
            error: shHits[j].error,
            hasFormula: !!shHits[j].hasFormula
          });
        }
      }
      snap.formulaErrors = hits;
    }
  } catch (_) {}

  return snap;
}

function formatDiagTime_(ts, tz) {
  try {
    return Utilities.formatDate(new Date(ts), tz || 'Asia/Taipei', 'yyyy-MM-dd HH:mm:ss');
  } catch (_) {
    return new Date(ts).toISOString();
  }
}

function exportDiagReport(userNote, clientEnv, clientBufferedEvents) {
  try {
    // 1. 先併入前端尚未 flush 的緩衝事件
    if (Array.isArray(clientBufferedEvents) && clientBufferedEvents.length) {
      var activeNow = isDiagModeActive_();
      var extra = [];
      clientBufferedEvents.slice(0, 60).forEach(function (raw) {
        var ev = sanitizeClientDiagEvent_(raw);
        if (!ev) return;
        if (activeNow) extra.push(ev);
        else if (ev.type === 'fe_error' || ev.type === 'fe_unhandled' || ev.type === 'fe_rpc_err' || ev.type === 'fe_rpc_fail') {
          appendPassiveError_(ev);
        }
      });
      if (activeNow && extra.length) appendDiagEventsInternal_(extra);
    }

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var tz = 'Asia/Taipei';
    try { tz = ss.getSpreadsheetTimeZone() || 'Asia/Taipei'; } catch (_) {}

    var status = buildDiagStatusPayload_();
    var snap = collectDiagSnapshot_(ss, tz);
    var safeUserNote = maskDiagEmails_(String(userNote || '').trim()).slice(0, 800);
    var safeEnv = sanitizeDiagValue_(clientEnv || {}, 'env', 0);
    if (clientEnv && typeof clientEnv === 'object') {
      safeEnv = {
        ua: maskDiagEmails_(String(clientEnv.ua || '')).slice(0, 160),
        viewport: sanitizeDiagLabel_(clientEnv.viewport || '', 30),
        lang: sanitizeDiagLabel_(clientEnv.lang || '', 20),
        view: sanitizeDiagLabel_(clientEnv.view || '', 40),
        isWebApp: !!clientEnv.isWebApp
      };
    }

    // 2. 合併完整事件＋被動錯誤並依時間排序去重
    var rawTimeline = readDiagEvents_().concat(readPassiveErrors_());
    var seen = {};
    var timeline = [];
    rawTimeline.forEach(function (ev) {
      if (!ev || typeof ev !== 'object') return;
      var k = String(ev.ts || 0) + '|' + String(ev.src || '') + '|' + String(ev.type || '') + '|' + String(ev.fn || '') + '|' + String(ev.err || ev.note || ev.label || '');
      if (seen[k]) return;
      seen[k] = true;
      timeline.push(ev);
    });
    timeline.sort(function (a, b) { return (Number(a.ts) || 0) - (Number(b.ts) || 0); });

    var marks = timeline.filter(function (e) { return e.type === 'user_mark'; });
    var errors = timeline.filter(function (e) {
      return e.level === 'error' || e.type === 'be_throw' || e.type === 'fe_error' || e.type === 'fe_unhandled' || e.type === 'fe_rpc_err' || e.type === 'be_rpc_fail' || e.type === 'fe_rpc_fail';
    });

    var now = new Date();
    var stampFile = Utilities.formatDate(now, tz, 'yyyyMMdd_HHmm');
    var stampHuman = Utilities.formatDate(now, tz, 'yyyy-MM-dd HH:mm:ss');
    var fileName = '輔導工作填報工具_診斷記錄_' + stampFile + '.txt';

    var lines = [];
    lines.push('================================================================');
    lines.push('輔住你輔導資源大平台 — 輔導工作填報工具 診斷記錄（已去識別化）');
    lines.push('================================================================');
    lines.push('匯出時間：' + stampHuman + '（時區：' + tz + '）');
    lines.push('系統版本：v' + status.version + '（頻道：' + status.channel + '）');
    lines.push('完整錄製：' + (status.enabled ? ('開啟中（剩約 ' + status.remainMin + ' 分鐘）') : '關閉（含歷史／被動錯誤記錄）'));
    lines.push('事件總數：' + timeline.length + ' 筆（手動標記 ' + marks.length + ' 筆、異常事件 ' + errors.length + ' 筆）');
    lines.push('目前工作表：' + (snap.activeSheet || '未知'));
    if (safeEnv && safeEnv.viewport) {
      lines.push('瀏覽器視窗：' + safeEnv.viewport + (safeEnv.lang ? (' / ' + safeEnv.lang) : ''));
    }
    lines.push('隱私保護聲明：本檔已自動遮罩學生姓名、代號、導師、備註與 Email，請安心檢視。');
    lines.push('');
    lines.push('【使用者補充說明】');
    lines.push(safeUserNote || '（未填寫）');
    lines.push('');
    lines.push('【試算表結構與公式健檢摘要】');
    lines.push('核心／工作表數量：' + snap.sheets.length + ' 張');
    lines.push('公式錯誤掃描：' + (snap.formulaErrors.length
      ? snap.formulaErrors.map(function (h) { return h.sheet + '!' + h.a1 + '(' + h.error + ')'; }).join('、')
      : '未發現公式錯誤'));
    lines.push('觸發器數量：' + snap.triggers.length + ' 個（' + (snap.triggers.map(function (t) { return t.handler; }).join('、') || '無') + '）');
    lines.push('系統設定 Keys：' + (snap.sysConfigKeys.join('、') || '無'));

    if (marks.length) {
      lines.push('');
      lines.push('【手動標記異常時間點】');
      marks.forEach(function (m, idx) {
        lines.push((idx + 1) + '. [' + formatDiagTime_(m.ts, tz) + '] ' + (m.sheet ? ('[' + m.sheet + '] ') : '') + (m.note || ''));
      });
    }

    if (errors.length) {
      lines.push('');
      lines.push('【關鍵錯誤與失敗事件（最多列最後 20 筆）】');
      errors.slice(-20).forEach(function (er, idx) {
        var head = (idx + 1) + '. [' + formatDiagTime_(er.ts, tz) + '] ' + (er.src || '') + '/' + (er.type || '');
        if (er.fn) head += ' ' + er.fn + (er.ms !== undefined ? (' (' + er.ms + 'ms)') : '');
        if (er.err) head += ' → ' + er.err;
        else if (er.label) head += ' → ' + er.label;
        lines.push(head);
        if (er.stack) {
          lines.push('   Stack: ' + String(er.stack).replace(/\n/g, '\n          '));
        }
      });
    }

    lines.push('');
    lines.push('【最近操作與 RPC 時間軸（最多列最後 40 筆）】');
    timeline.slice(-40).forEach(function (ev) {
      var seg = '[' + formatDiagTime_(ev.ts, tz) + '] ' + (ev.src || '') + '/' + (ev.type || '');
      if (ev.view) seg += ' @' + ev.view;
      if (ev.fn) seg += ' ' + ev.fn;
      if (ev.ms !== undefined) seg += ' (' + ev.ms + 'ms)';
      if (ev.elId) seg += ' #' + ev.elId;
      if (ev.label) seg += ' "' + ev.label + '"';
      if (ev.note) seg += ' — ' + ev.note;
      if (ev.err) seg += ' ERR=' + ev.err;
      lines.push(seg);
    });

    var payloadObj = {
      schema: 'counseling-helper-diag-v1',
      platform: '輔住你輔導資源大平台',
      tool: '輔導工作填報工具',
      exportedAt: stampHuman,
      version: status.version,
      channel: status.channel,
      recordingEnabled: status.enabled,
      userNote: safeUserNote,
      clientEnv: safeEnv,
      snapshot: snap,
      events: timeline
    };

    lines.push('');
    lines.push('=== STRUCTURED_DIAG_JSON_BEGIN ===');
    lines.push(JSON.stringify(payloadObj));
    lines.push('=== STRUCTURED_DIAG_JSON_END ===');

    var shortSummary = [
      '【輔導工作填報工具 — 問題回報摘要】',
      '版本：v' + status.version + '（' + status.channel + '）',
      '時間：' + stampHuman,
      '目前工作表：' + (snap.activeSheet || '未知'),
      '事件／異常：' + timeline.length + ' 筆／' + errors.length + ' 筆（公式錯誤 ' + snap.formulaErrors.length + ' 處）',
      '問題描述：' + (safeUserNote || '（未填寫）'),
      '（完整去識別化診斷檔已下載：' + fileName + '，請夾帶或貼上此檔案）'
    ].join('\n');

    return {
      ok: true,
      fileName: fileName,
      textContent: lines.join('\n'),
      shortSummary: shortSummary,
      eventCount: timeline.length,
      errorCount: errors.length,
      formulaErrorCount: snap.formulaErrors.length,
      devEmail: DIAG_DEV_EMAIL,
      contactUrl: DIAG_CONTACT_URL
    };
  } catch (e) {
    return { ok: false, error: '匯出診斷報告失敗：' + sanitizeDiagError_(e && e.message) };
  }
}
