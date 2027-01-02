/**
 * 輔導工作小助手 — GitHub 雲端熱更新打包腳本
 * 產出：
 *   dist/version.json     — 版本資訊與檔案清單
 *   dist/backend.js       — 合併後的後端核心模組（含自動函式匯出與模板呼叫轉接）
 *   dist/html/*.html      — 預先展開 include() 並注入透明 RPC Proxy 的前端模板
 */
const fs = require('fs');
const path = require('path');
const vm = require('vm');
const crypto = require('crypto');

const ROOT = path.resolve(__dirname, '..');
const DIST_DIR = path.join(ROOT, 'dist');
const DIST_HTML_DIR = path.join(DIST_DIR, 'html');

const BACKEND_FILES = [
  'SysConfig.js',
  'AdminReset.js',
  'code.js',
  'DataMonth.js',
  'FillReport.js',
  'MoveData.js',
  'StatsIndiv.js',
  'CalendarSync.js',
  'EmailReminder.js',
  'Notice.js',
  'SheetDoctor.js',
  'DiagRecorder.js',
  '巨集.js'
];

const STANDALONE_HTML_FILES = [
  'ListSidebar.html',
  'NoticeBoardModal.html',
  'MonthStudioModal.html',
  'CalendarSyncModal.html',
  'EmailReminderModal.html',
  'MonthPrintModal.html',
  'MonthStartModal.html',
  'IndivPrintModal.html',
  'StatsPrintModal.html',
  'FillResultModal.html',
  'FillFixModal.html',
  'StudentDataModal.html',
  'MoveResultModal.html',
  'M3Modal.html',
  'AuthDialog.html',
  'WelcomeSetupModal.html'
];

// 透明 google.script.run Proxy + 全站前端診斷攔截層（不記錄任何輸入欄位值或學生個資）
function buildRpcProxyAndDiagSnippet(htmlFileName) {
  const safeView = JSON.stringify(String(htmlFileName || 'unknown.html'));
  return `<script>
(function(){
  if (window.__diagClient) return;
  var VIEW_NAME = ${safeView};
  var SKIP_FNS = {
    getSidebarHeartbeat: 1,
    appendDiagEvents: 1,
    getDiagRecorderStatus: 1,
    setDiagRecorderEnabled: 1,
    clearDiagRecorderLogs: 1,
    exportDiagReport: 1,
    markDiagMoment: 1
  };
  var EMAIL_RE = /[^\\s@"'<>]+@[^\\s@"'<>]+\\.[^\\s@"'<>]+/g;
  var isFull = false;
  var buf = [];
  var flushTimer = null;
  var flushing = false;
  var rawRun = (window.google && google.script && google.script.run) ? google.script.run : null;

  function maskEmail(s) {
    return String(s || '').replace(EMAIL_RE, '<email>');
  }
  function describeArg(v) {
    if (v === null) return 'null';
    if (v === undefined) return 'undef';
    var t = typeof v;
    if (t === 'boolean' || t === 'number') return String(v).slice(0, 18);
    if (t === 'string') return 'str(' + v.length + ')';
    if (Array.isArray(v)) return 'arr(' + v.length + ')';
    if (t === 'object') {
      try { return 'obj(' + Object.keys(v).length + ')'; } catch (_) { return 'obj'; }
    }
    return t;
  }
  function describeArgs(args) {
    var out = [];
    var n = Math.min((args && args.length) || 0, 8);
    for (var i = 0; i < n; i++) out.push(describeArg(args[i]));
    return out;
  }
  function pushEvent(ev) {
    if (!ev || typeof ev !== 'object') return;
    ev.ts = ev.ts || Date.now();
    ev.src = 'fe';
    ev.view = VIEW_NAME;
    buf.push(ev);
    if (buf.length > 80) buf.splice(0, buf.length - 80);
    if (isFull && !flushTimer) {
      flushTimer = setTimeout(function() { flushTimer = null; flush(false); }, 6000);
    }
  }
  function flush(force) {
    if (!rawRun || !buf.length || flushing) return;
    if (!isFull && !force) return;
    var batch = buf.splice(0, 60);
    flushing = true;
    try {
      rawRun
        .withSuccessHandler(function(res) {
          flushing = false;
          if (res && typeof res.active === 'boolean') isFull = res.active;
          if (buf.length && isFull && !flushTimer) {
            flushTimer = setTimeout(function() { flushTimer = null; flush(false); }, 4000);
          }
        })
        .withFailureHandler(function() { flushing = false; })
        .__rpc('appendDiagEvents', [batch]);
    } catch (_) {
      flushing = false;
    }
  }
  function getEnv() {
    return {
      ua: maskEmail(navigator.userAgent || '').slice(0, 160),
      viewport: (window.innerWidth || 0) + 'x' + (window.innerHeight || 0),
      lang: navigator.language || '',
      view: VIEW_NAME,
      isWebApp: !!window.IS_WEB_APP
    };
  }

  window.__diagClient = {
    view: VIEW_NAME,
    isFull: function() { return isFull; },
    setFull: function(v) {
      isFull = !!v;
      if (isFull && buf.length && !flushTimer) {
        flushTimer = setTimeout(function() { flushTimer = null; flush(false); }, 3000);
      }
    },
    pushEvent: pushEvent,
    flush: flush,
    getBufferedEvents: function() { return buf.slice(); },
    getEnv: getEnv
  };

  window.addEventListener('error', function(e) {
    try {
      pushEvent({
        type: 'fe_error',
        level: 'error',
        err: maskEmail(String((e && e.message) || 'Script error').slice(0, 220)),
        stack: maskEmail(String((e && e.error && e.error.stack) || '').slice(0, 650))
      });
      flush(true);
    } catch (_) {}
  });
  window.addEventListener('unhandledrejection', function(e) {
    try {
      var r = e && e.reason;
      pushEvent({
        type: 'fe_unhandled',
        level: 'error',
        err: maskEmail(String((r && r.message) || r || 'Unhandled rejection').slice(0, 220)),
        stack: maskEmail(String((r && r.stack) || '').slice(0, 650))
      });
      flush(true);
    } catch (_) {}
  });
  document.addEventListener('click', function(e) {
    if (!isFull) return;
    try {
      var t = e && e.target;
      var el = (t && t.closest) ? t.closest('button, a, [role="button"], .quick-tab, .doc-chip') : null;
      if (!el) return;
      var rawLbl = el.getAttribute('aria-label') || el.getAttribute('title') || el.innerText || '';
      rawLbl = maskEmail(String(rawLbl).replace(/\\s+/g, ' ').trim());
      if (rawLbl.length > 32) rawLbl = rawLbl.slice(0, 32) + '…';
      pushEvent({
        type: 'click',
        level: 'info',
        tag: String(el.tagName || '').toLowerCase(),
        elId: el.id ? String(el.id).slice(0, 48) : '',
        label: rawLbl
      });
    } catch (_) {}
  }, true);
  window.addEventListener('pagehide', function() {
    try { if (buf.length) flush(isFull); } catch (_) {}
  });

  if (rawRun && !rawRun.__isRpcProxy) {
    function wrapRunner(r, state) {
      var st = state || {};
      return new Proxy(r, {
        get: function(target, prop) {
          if (prop === '__isRpcProxy') return true;
          if (prop === 'withSuccessHandler') {
            return function(fn) { return wrapRunner(target.withSuccessHandler(fn), { ok: fn, fail: st.fail, uo: st.uo }); };
          }
          if (prop === 'withFailureHandler') {
            return function(fn) { return wrapRunner(target.withFailureHandler(fn), { ok: st.ok, fail: fn, uo: st.uo }); };
          }
          if (prop === 'withUserObject') {
            return function(uo) { return wrapRunner(target.withUserObject(uo), { ok: st.ok, fail: st.fail, uo: uo }); };
          }
          if (prop === '__rpc') return target.__rpc.bind(target);
          if (typeof prop === 'symbol') return target[prop];
          return function() {
            var fnStr = String(prop);
            var args = Array.prototype.slice.call(arguments);
            if (SKIP_FNS[fnStr]) {
              return target.__rpc(fnStr, args);
            }
            var t0 = Date.now();
            var argsShape = describeArgs(args);
            var origOk = st.ok;
            var origFail = st.fail;
            var runner = target
              .withSuccessHandler(function(res, uo) {
                var isLogicalFail = !!(res && typeof res === 'object' && res.ok === false);
                if (isFull || isLogicalFail) {
                  pushEvent({
                    type: isLogicalFail ? 'fe_rpc_fail' : 'fe_rpc_ok',
                    level: isLogicalFail ? 'warn' : 'info',
                    fn: fnStr,
                    ms: Date.now() - t0,
                    argsShape: argsShape,
                    err: isLogicalFail ? maskEmail(String(res.error || 'ok=false').slice(0, 180)) : undefined
                  });
                  if (isLogicalFail) flush(true);
                }
                if (typeof origOk === 'function') origOk(res, uo);
              })
              .withFailureHandler(function(err, uo) {
                pushEvent({
                  type: 'fe_rpc_err',
                  level: 'error',
                  fn: fnStr,
                  ms: Date.now() - t0,
                  argsShape: argsShape,
                  err: maskEmail(String((err && err.message) || err || 'RPC error').slice(0, 220))
                });
                flush(true);
                if (typeof origFail === 'function') origFail(err, uo);
              });
            return runner.__rpc(fnStr, args);
          };
        }
      });
    }
    google.script.run = wrapRunner(rawRun, {});
    setTimeout(function() {
      try {
        rawRun
          .withSuccessHandler(function(res) {
            if (res && res.enabled) {
              isFull = true;
              pushEvent({ type: 'view_open', level: 'info', label: VIEW_NAME });
              if (typeof window.__onDiagStatusSynced === 'function') window.__onDiagStatusSynced(res);
            }
          })
          .withFailureHandler(function() {})
          .__rpc('getDiagRecorderStatus', []);
      } catch (_) {}
    }, 300);
  }
})();
</script>`;
}

function ensureDir(dir) {
  if (!fs.existsSync(dir)) fs.mkdirSync(dir, { recursive: true });
}

function shaShort(str) {
  return crypto.createHash('sha256').update(str, 'utf8').digest('hex').slice(0, 10);
}

function buildBackend() {
  const exportedFns = new Set();
  const fileMap = [];
  const countNewlines = s => (s.match(/\n/g) || []).length;
  let body = `"use strict";\n`;

  for (const file of BACKEND_FILES) {
    const fullPath = path.join(ROOT, file);
    if (!fs.existsSync(fullPath)) throw new Error('Missing backend file: ' + file);
    let src = fs.readFileSync(fullPath, 'utf8');

    // 單檔語法檢查
    new vm.Script(src, { filename: file });

    // 收集所有頂層 function 名稱
    for (const m of src.matchAll(/^function\s+([A-Za-z0-9_$]+)\s*\(/gm)) {
      exportedFns.add(m[1]);
    }

    // 將本地檔案讀取轉為雲端模板讀取
    src = src.replace(/HtmlService\.createTemplateFromFile\s*\(/g, '__createRemoteTemplate_(');
    src = src.replace(/HtmlService\.createHtmlOutputFromFile\s*\(/g, '__createRemoteHtmlOutput_(');

    const marker = `// ===== FILE: ${file} =====\n`;
    body += marker;
    const startLine = countNewlines(body) + 1;
    body += src;
    const endLine = countNewlines(body) + 1;
    body += '\n\n';
    fileMap.push({ file, startLine, endLine });
  }

  // 在每個獨立模組外層已經共處同一個 function scope，驗證合併後無重複 const/let 或語法錯誤
  const exportEntries = Array.from(exportedFns)
    .sort()
    .map(fn => `  ${JSON.stringify(fn)}: (typeof ${fn} === 'function' ? (typeof __diagWrapFn_ === 'function' ? __diagWrapFn_(${JSON.stringify(fn)}, ${fn}) : ${fn}) : undefined)`)
    .join(',\n');

  const bundled =
    body +
    `// ===== DIAG FILE MAP =====\nvar __DIAG_BACKEND_FILE_MAP__ = ${JSON.stringify(fileMap)};\n` +
    `\n// ===== EXPORTED FUNCTIONS =====\nreturn {\n${exportEntries}\n};\n`;

  // 用 Function 建構子嚴格驗證整個 bundle 可在 V8 正常編譯
  try {
    new Function('__createRemoteTemplate_', '__createRemoteHtmlOutput_', '__getCoreVersionInfo_', bundled);
  } catch (e) {
    throw new Error('Bundled backend.js compile failed: ' + e.message);
  }

  return { code: bundled, fnCount: exportedFns.size };
}

function inlineIncludes(htmlText) {
  return htmlText.replace(/<\?!=\s*include\(['"]([^'"]+)['"]\)\s*;?\s*\?>/g, (_, name) => {
    const incPath = path.join(ROOT, name.endsWith('.html') ? name : name + '.html');
    if (!fs.existsSync(incPath)) throw new Error('Missing included HTML: ' + incPath);
    return fs.readFileSync(incPath, 'utf8');
  });
}

function injectRpcProxy(htmlText, htmlFileName) {
  const snippet = buildRpcProxyAndDiagSnippet(htmlFileName);
  if (/<head[^>]*>/i.test(htmlText)) {
    return htmlText.replace(/<head[^>]*>/i, m => m + '\n' + snippet);
  }
  return snippet + '\n' + htmlText;
}

function buildHtmlTemplates() {
  ensureDir(DIST_HTML_DIR);
  const hashes = {};

  for (const file of STANDALONE_HTML_FILES) {
    const fullPath = path.join(ROOT, file);
    if (!fs.existsSync(fullPath)) throw new Error('Missing HTML file: ' + file);
    const raw = fs.readFileSync(fullPath, 'utf8');

    // 檢查禁止原生對話框
    if (/\b(alert|confirm|prompt)\s*\(/.test(raw)) {
      throw new Error('Native dialog detected in ' + file);
    }

    const inlined = inlineIncludes(raw);
    const finalHtml = injectRpcProxy(inlined, file);

    // 檢查所有 <script> 區塊語法
    const re = /<script>([\s\S]*?)<\/script>/g;
    let m, idx = 0;
    while ((m = re.exec(finalHtml))) {
      idx++;
      const js = m[1].replace(/<\?[!=]?[\s\S]*?\?>/g, 'null');
      try {
        new vm.Script(js, { filename: `${file}#${idx}` });
      } catch (e) {
        throw new Error(`JS syntax error in ${file}#${idx}: ${e.message}`);
      }
    }

    fs.writeFileSync(path.join(DIST_HTML_DIR, file), finalHtml, 'utf8');
    hashes[file] = shaShort(finalHtml);
  }

  return hashes;
}

function main() {
  ensureDir(DIST_DIR);
  const backend = buildBackend();
  fs.writeFileSync(path.join(DIST_DIR, 'backend.js'), backend.code, 'utf8');

  const htmlHashes = buildHtmlTemplates();
  const backendHash = shaShort(backend.code);

  // 讀取既有版本號自動遞增 patch（或使用傳入參數）
  const verPath = path.join(DIST_DIR, 'version.json');
  let version = process.argv[2] || '';
  if (!version) {
    let prev = '6.5.0';
    if (fs.existsSync(verPath)) {
      try { prev = JSON.parse(fs.readFileSync(verPath, 'utf8')).version || prev; } catch (_) {}
    }
    const parts = prev.split('.').map(n => parseInt(n, 10) || 0);
    while (parts.length < 3) parts.push(0);
    if (fs.existsSync(verPath)) parts[2] += 1;
    version = parts.join('.');
  }

  const manifest = {
    version: version,
    builtAt: new Date().toISOString(),
    backendHash: backendHash,
    htmlHashes: htmlHashes
  };

  fs.writeFileSync(verPath, JSON.stringify(manifest, null, 2) + '\n', 'utf8');
  console.log(`BUILD_OK version=${version} backendFns=${backend.fnCount} backendKB=${Math.round(backend.code.length / 1024)} htmlFiles=${Object.keys(htmlHashes).length}`);
}

main();
