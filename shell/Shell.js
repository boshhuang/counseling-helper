/**
 * =========================================================================
 * 🌟 輔導工作小助手 — 雲端熱更新薄殼（Thin Shell v1.0）
 * =========================================================================
 * 說明：
 * - 此薄殼留在每份試算表副本內，負責固定入口、選單、觸發器與萬用 RPC 轉接。
 * - 所有介面與業務邏輯皆單向從 GitHub（boshhuang/counseling-helper）讀取最新版，
 *   並於老師自己的 Google 試算表內執行（個案資料 100% 不會傳回 GitHub）。
 * - 雙軌頻道機制：
 *     預設讀取 `main`（正式穩定版）→ 老師建立副本永遠自動走正式版！
 *     開發者於《測試》試算表可執行 `switchCoreChannelToDev()` 切換追蹤 `dev` 分支
 *     （DocumentProperties 不會隨「建立副本」複製，零風險！）。
 * =========================================================================
 */

var CORE_GITHUB_OWNER = 'boshhuang';
var CORE_GITHUB_REPO = 'counseling-helper';
var CORE_DEFAULT_CHANNEL = 'main';
var CORE_MANIFEST_TTL_SEC = 180;      // 每 3 分鐘自動檢查一次有無新版
var CORE_ASSET_TTL_SEC = 21600;       // 已下載的同雜湊版本檔快取 6 小時
var CORE_CHUNK_CHARS = 28000;         // 每段 <= 28000 字（UTF-8 最多 ~84KB，絕不超 CacheService 100KB 上限）

var _MEM_MANIFEST = null;
var _MEM_CORE_MOD = null;
var _MEM_CORE_HASH = '';

// =========================================================================
// 1. 選單與固定入口（注意：簡單觸發器 onOpen 絕不可呼叫 UrlFetchApp！）
// =========================================================================
function onOpen(e) {
  var ui = SpreadsheetApp.getUi();
  ui.createMenu('⚙️ 學生紀錄系統')
    .addItem('🚀 啟動／開啟小助手（首次點此授權）', 'startAndAuthorizeSystem')
    .addItem('🔄 立即檢查並更新至最新版', 'forceRefreshCoreFromGitHub')
    .addSeparator()
    .addItem('🟢 啟用開檔自動開啟側邊欄', 'enableAutoOpenSidebarTrigger')
    .addItem('⏸️ 停用開檔自動開啟側邊欄', 'disableAutoOpenSidebarTrigger')
    .addToUi();
}

function doGet(e) {
  return __invokeCore_('doGet', [e]);
}

function onSpreadsheetOpenTrigger_(e) {
  return __invokeCore_('onSpreadsheetOpenTrigger_', [e]);
}

function onFormSubmitTrigger_(e) {
  return __invokeCore_('onFormSubmitTrigger_', [e]);
}

function onFormSubmit(e) {
  return __invokeCore_('onFormSubmit', [e]);
}

function startAndAuthorizeSystem() {
  return __invokeCore_('startAndAuthorizeSystem', []);
}

function welcomeStartAndUnlock() {
  return __invokeCore_('welcomeStartAndUnlock', []);
}

function enableAutoOpenSidebarTrigger() {
  return __invokeCore_('enableAutoOpenSidebarTrigger', []);
}

function disableAutoOpenSidebarTrigger() {
  return __invokeCore_('disableAutoOpenSidebarTrigger', []);
}

function openSidebar(force) {
  return __invokeCore_('openSidebar', [force]);
}

function adminResetTemplateForRelease() {
  return __invokeCore_('adminResetTemplateForRelease', []);
}

// 既有試算表按鈕與巨集相容轉接
function newmonth() { return __invokeCore_('newmonth', []); }
function fillinmonth() { return __invokeCore_('fillinmonth', []); }
function printmonth() { return __invokeCore_('printmonth', []); }
function fillinmonthafterprint() { return __invokeCore_('fillinmonthafterprint', []); }
function thissemester() { return __invokeCore_('thissemester', []); }
function move() { return __invokeCore_('move', []); }
function sort_list() { return __invokeCore_('sort_list', []); }
function newver() { return __invokeCore_('newver', []); }
function myFunction6() { return __invokeCore_('myFunction6', []); }
function myFunction7() { return __invokeCore_('myFunction7', []); }
function myFunction10() { return __invokeCore_('myFunction10', []); }
function myFunction11() { return __invokeCore_('myFunction11', []); }
function myFunction12() { return __invokeCore_('myFunction12', []); }

// =========================================================================
// 2. 萬用前端 RPC 派發器（所有 HTML 的 google.script.run.xxx() 皆透過此入口）
// =========================================================================
function __rpc(fnName, args) {
  return __invokeCore_(String(fnName || ''), Array.isArray(args) ? args : []);
}

// =========================================================================
// 3. 版本更新與雙軌頻道切換（測試表用 dev，老師副本永遠自動走 main）
// =========================================================================
function getCoreChannel_() {
  try {
    var ch = PropertiesService.getDocumentProperties().getProperty('core_channel');
    if (ch === 'dev' || ch === 'main') return ch;
  } catch (_) {}
  return CORE_DEFAULT_CHANNEL;
}

function switchCoreChannelToDev() {
  PropertiesService.getDocumentProperties().setProperty('core_channel', 'dev');
  clearCoreCache_();
  SpreadsheetApp.getActiveSpreadsheet().toast('已切換為「測試頻道 (dev)」，重新開啟側邊欄即可測試最新開發版！', '🧪 開發測試模式', 5);
}

function switchCoreChannelToMain() {
  PropertiesService.getDocumentProperties().deleteProperty('core_channel');
  clearCoreCache_();
  SpreadsheetApp.getActiveSpreadsheet().toast('已切回「正式頻道 (main)」，將自動追蹤穩定正式版。', '🚀 正式版模式', 5);
}

function forceRefreshCoreFromGitHub() {
  clearCoreCache_();
  var manifest = fetchCoreManifest_(true);
  var ch = getCoreChannel_();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  ss.toast('已更新至雲端最新版本 v' + manifest.version + '（頻道：' + ch + '）！正在重新開啟側邊欄...', '✅ 更新完成', 5);
  try {
    __invokeCore_('openSidebar', [true]);
  } catch (e) {
    ss.toast('更新完成（v' + manifest.version + '），請手動重新開啟側邊欄。', '✅ 更新完成', 5);
  }
}

function clearCoreCache_() {
  _MEM_MANIFEST = null;
  _MEM_CORE_MOD = null;
  _MEM_CORE_HASH = '';
  try {
    var cache = CacheService.getScriptCache();
    var ch = getCoreChannel_();
    cache.remove('manifest_' + ch);
  } catch (_) {}
}

function __getCoreVersionInfo_() {
  var m = fetchCoreManifest_(false);
  return {
    version: m.version || '',
    builtAt: m.builtAt || '',
    channel: getCoreChannel_()
  };
}

// =========================================================================
// 4. 分段快取與 GitHub 單向讀取核心（絕不超 100KB 上限）
// =========================================================================
function buildRawUrl_(relPath, cacheBust) {
  var ch = getCoreChannel_();
  var base = 'https://raw.githubusercontent.com/' + CORE_GITHUB_OWNER + '/' + CORE_GITHUB_REPO + '/' + ch + '/dist/' + relPath;
  return cacheBust ? (base + '?v=' + encodeURIComponent(cacheBust)) : base;
}

function fetchUrlText_(url) {
  var resp = UrlFetchApp.fetch(url, {
    muteHttpExceptions: true,
    followRedirects: true,
    headers: { 'Cache-Control': 'no-cache' }
  });
  var code = resp.getResponseCode();
  if (code < 200 || code >= 300) {
    throw new Error('無法自 GitHub 讀取程式（HTTP ' + code + '）：' + url);
  }
  return resp.getContentText('UTF-8');
}

function putCacheChunked_(cache, keyPrefix, text, ttlSec) {
  try {
    var total = Math.ceil(text.length / CORE_CHUNK_CHARS) || 1;
    var batch = {};
    batch[keyPrefix + '__n'] = String(total);
    for (var i = 0; i < total; i++) {
      batch[keyPrefix + '__' + i] = text.slice(i * CORE_CHUNK_CHARS, (i + 1) * CORE_CHUNK_CHARS);
    }
    cache.putAll(batch, ttlSec);
  } catch (_) {}
}

function getCacheChunked_(cache, keyPrefix) {
  try {
    var nStr = cache.get(keyPrefix + '__n');
    if (!nStr) return null;
    var total = parseInt(nStr, 10);
    if (!total || total < 1 || total > 60) return null;
    var keys = [];
    for (var i = 0; i < total; i++) keys.push(keyPrefix + '__' + i);
    var map = cache.getAll(keys);
    var parts = [];
    for (var j = 0; j < total; j++) {
      var v = map[keyPrefix + '__' + j];
      if (v === undefined || v === null) return null;
      parts.push(v);
    }
    return parts.join('');
  } catch (_) {
    return null;
  }
}

function fetchCoreManifest_(forceRefresh) {
  if (!forceRefresh && _MEM_MANIFEST) return _MEM_MANIFEST;
  var cache = CacheService.getScriptCache();
  var ch = getCoreChannel_();
  var cacheKey = 'manifest_' + ch;

  if (!forceRefresh) {
    var cached = cache.get(cacheKey);
    if (cached) {
      try {
        _MEM_MANIFEST = JSON.parse(cached);
        return _MEM_MANIFEST;
      } catch (_) {}
    }
  }

  var raw = fetchUrlText_(buildRawUrl_('version.json', String(Date.now())));
  var parsed = JSON.parse(raw);
  _MEM_MANIFEST = parsed;
  try { cache.put(cacheKey, raw, CORE_MANIFEST_TTL_SEC); } catch (_) {}
  return parsed;
}

function fetchRemoteAsset_(relPath, hashTag, forceRefresh) {
  var cache = CacheService.getScriptCache();
  var ch = getCoreChannel_();
  var keyPrefix = 'asset_' + ch + '_' + relPath.replace(/[^A-Za-z0-9_]/g, '_') + '_' + (hashTag || 'latest');

  if (!forceRefresh) {
    var hit = getCacheChunked_(cache, keyPrefix);
    if (hit !== null) return hit;
  }

  var text = fetchUrlText_(buildRawUrl_(relPath, hashTag || String(Date.now())));
  putCacheChunked_(cache, keyPrefix, text, CORE_ASSET_TTL_SEC);
  return text;
}

// 供後端呼叫：將 HtmlService.createTemplateFromFile(name) 轉接為讀取雲端最新版 HTML
function __createRemoteTemplate_(name) {
  var fileName = String(name || '').trim();
  if (!/\.html$/i.test(fileName)) fileName += '.html';
  var manifest = fetchCoreManifest_(false);
  var hash = (manifest.htmlHashes && manifest.htmlHashes[fileName]) || manifest.version || '';
  var htmlStr = fetchRemoteAsset_('html/' + fileName, hash, false);
  return HtmlService.createTemplate(htmlStr);
}

function __createRemoteHtmlOutput_(name) {
  var fileName = String(name || '').trim();
  if (!/\.html$/i.test(fileName)) fileName += '.html';
  var manifest = fetchCoreManifest_(false);
  var hash = (manifest.htmlHashes && manifest.htmlHashes[fileName]) || manifest.version || '';
  var htmlStr = fetchRemoteAsset_('html/' + fileName, hash, false);
  return HtmlService.createHtmlOutput(htmlStr);
}

function __loadCoreModule_() {
  var manifest = fetchCoreManifest_(false);
  var hash = manifest.backendHash || manifest.version || 'v1';
  if (_MEM_CORE_MOD && _MEM_CORE_HASH === hash) return _MEM_CORE_MOD;

  var code = fetchRemoteAsset_('backend.js', hash, false);
  var factory = new Function(
    '__createRemoteTemplate_',
    '__createRemoteHtmlOutput_',
    '__getCoreVersionInfo_',
    code
  );
  _MEM_CORE_MOD = factory(__createRemoteTemplate_, __createRemoteHtmlOutput_, __getCoreVersionInfo_);
  _MEM_CORE_HASH = hash;
  return _MEM_CORE_MOD;
}

function __invokeCore_(fnName, args) {
  var mod = __loadCoreModule_();
  var fn = mod && mod[fnName];
  if (typeof fn !== 'function') {
    throw new Error('雲端核心找不到函式：' + fnName);
  }
  return fn.apply(null, args || []);
}
