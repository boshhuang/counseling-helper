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

// 透明 google.script.run Proxy：讓所有現有與未來新增的後端函式都能自動透過薄殼 __rpc 派發！
const RPC_PROXY_SNIPPET = `<script>
(function(){
  if (!window.google || !google.script || !google.script.run || google.script.run.__isRpcProxy) return;
  var rawRun = google.script.run;
  function wrapRunner(r) {
    return new Proxy(r, {
      get: function(target, prop) {
        if (prop === '__isRpcProxy') return true;
        if (prop === 'withSuccessHandler' || prop === 'withFailureHandler' || prop === 'withUserObject') {
          return function() { return wrapRunner(target[prop].apply(target, arguments)); };
        }
        if (prop === '__rpc') return target.__rpc.bind(target);
        if (typeof prop === 'symbol') return target[prop];
        return function() {
          return target.__rpc(String(prop), Array.prototype.slice.call(arguments));
        };
      }
    });
  }
  google.script.run = wrapRunner(rawRun);
})();
</script>`;

function ensureDir(dir) {
  if (!fs.existsSync(dir)) fs.mkdirSync(dir, { recursive: true });
}

function shaShort(str) {
  return crypto.createHash('sha256').update(str, 'utf8').digest('hex').slice(0, 10);
}

function buildBackend() {
  const chunks = [];
  const exportedFns = new Set();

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

    chunks.push(`// ===== FILE: ${file} =====\n${src}\n`);
  }

  // 在每個獨立模組外層已經共處同一個 function scope，驗證合併後無重複 const/let 或語法錯誤
  const exportEntries = Array.from(exportedFns)
    .sort()
    .map(fn => `  ${JSON.stringify(fn)}: (typeof ${fn} === 'function' ? ${fn} : undefined)`)
    .join(',\n');

  const bundled =
    `"use strict";\n` +
    chunks.join('\n') +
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

function injectRpcProxy(htmlText) {
  if (/<head[^>]*>/i.test(htmlText)) {
    return htmlText.replace(/<head[^>]*>/i, m => m + '\n' + RPC_PROXY_SNIPPET);
  }
  return RPC_PROXY_SNIPPET + '\n' + htmlText;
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
    const finalHtml = injectRpcProxy(inlined);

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
