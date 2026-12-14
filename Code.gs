/**
 * Wearwell — Code.gs
 * Google Apps Script backend for the Wearwell iPhone web app.
 *
 * Two ways to use it:
 *  A) GitHub Pages (recommended): host index.html on GitHub Pages, deploy this script as a Web app
 *     (Execute as: Me, Who has access: Anyone), then paste the /exec URL and the sync token into
 *     Wearwell > Settings > Google Sheet sync.
 *  B) Hosted by Apps Script itself: run enableHostedUi(), add index.html to this project, and open the /exec URL.
 *
 * One-time setup: run setup() (creates the Sheet tabs + a random sync token), run showToken() to read the token,
 * run installIcon() for the Home Screen icon, then Deploy > New deployment > Web app.
 */

var APP_NAME = 'Wearwell';
var THEME_COLOR = '#fbf6f2';
var MAX_OPS = 60;               // operations accepted per POST
var MAX_BODY = 4000000;         // characters per POST (photos are compressed client-side)

var HEAD = {
  Items:  ['id', 'type', 'name', 'imageUrl', 'color', 'brand', 'price', 'season', 'tags', 'favorite', 'created', 'archived'],
  Logs:   ['id', 'date', 'itemIds', 'comboId', 'mood', 'notes'],
  Combos: ['id', 'name', 'itemIds']
};

/* ------------------------------------------------------------------ *
 * Web app entry points
 * ------------------------------------------------------------------ */

/** GET ?action=load&token=...&callback=fn  -> JSONP with all data (used by the GitHub Pages app). */
function doGet(e) {
  var p = (e && e.parameter) || {};
  if (p.action === 'load') {
    var out;
    try {
      if (!auth_(p.token)) throw new Error('Invalid token.');
      out = { ok: true, data: getData_() };
    } catch (err) {
      out = { ok: false, error: String(err.message || err) };
    }
    return respond_(out, p.callback);
  }
  if (!uiEnabled_()) {
    return HtmlService.createHtmlOutput('<!DOCTYPE html><meta name="viewport" content="width=device-width,initial-scale=1">' +
      '<body style="font:16px system-ui;padding:32px;color:#3b3043"><h2>Wearwell sync is running</h2>' +
      '<p>Open your Wearwell app (GitHub Pages) and paste this page\'s URL into Settings &rarr; Google Sheet sync.</p></body>')
      .setTitle(APP_NAME);
  }
  var page = HtmlService.createHtmlOutputFromFile('index')
    .setTitle(APP_NAME)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
    .addMetaTag('apple-mobile-web-app-capable', 'yes')
    .addMetaTag('mobile-web-app-capable', 'yes')
    .addMetaTag('apple-mobile-web-app-title', APP_NAME)
    .addMetaTag('apple-mobile-web-app-status-bar-style', 'default')
    .addMetaTag('theme-color', THEME_COLOR)
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  var icon = props_().getProperty('ICON_URL');
  if (icon) page.setFaviconUrl(icon);
  return page;
}

/** POST {token, action:'ops', ops:[{m:'saveItem', a:[item]}, ...]}  (sent with mode:'no-cors', so no reply is read). */
function doPost(e) {
  var out;
  try {
    var raw = (e && e.postData && e.postData.contents) || '';
    if (raw.length > MAX_BODY) throw new Error('Request too large.');
    var b = JSON.parse(raw);
    if (!auth_(b.token)) throw new Error('Invalid token.');
    if (b.action !== 'ops' || !Array.isArray(b.ops)) throw new Error('Bad request.');
    if (b.ops.length > MAX_OPS) throw new Error('Too many operations.');
    b.ops.forEach(function (op) { runOp_(op && op.m, op && op.a); });
    out = { ok: true, applied: b.ops.length };
  } catch (err) {
    out = { ok: false, error: String(err.message || err) };
  }
  return respond_(out);
}

/* ------------------------------------------------------------------ *
 * One-time setup (run from the Apps Script editor)
 * ------------------------------------------------------------------ */

/** Creates the Sheet tabs and a random sync token (kept in Script Properties, never in code). */
function setup() {
  var ss = getSS_();
  Object.keys(HEAD).forEach(function (n) { sheet_(n); });
  var def = ss.getSheetByName('Sheet1');
  if (def && ss.getSheets().length > 1 && def.getLastRow() === 0) ss.deleteSheet(def);
  if (!props_().getProperty('SYNC_TOKEN')) rotateToken();
  Logger.log('Spreadsheet: ' + ss.getUrl());
  showToken();
}

function showToken() { Logger.log('Sync token: ' + props_().getProperty('SYNC_TOKEN')); }

/** New token; the old one stops working immediately. */
function rotateToken() {
  props_().setProperty('SYNC_TOKEN', Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, ''));
  showToken();
}

/** Only for option B (app served by Apps Script). Lets the built-in page call the server without a token. */
function enableHostedUi()  { props_().setProperty('HOST_UI', 'true'); }
function disableHostedUi() { props_().deleteProperty('HOST_UI'); }

/** Saves the Wearwell logo to Drive and registers it as the Home Screen icon (option B). */
function installIcon() {
  var blob = Utilities.newBlob(Utilities.base64Decode(ICON_B64), 'image/png', 'wearwell-icon.png');
  var file = folder_().createFile(blob);
  try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}
  var url = 'https://drive.google.com/uc?export=view&id=' + file.getId();
  props_().setProperty('ICON_URL', url);
  Logger.log('Icon URL saved: ' + url);
  return url;
}

/* ------------------------------------------------------------------ *
 * Functions called from the page via google.script.run (option B only)
 * ------------------------------------------------------------------ */
function getData()        { guard_(); return getData_(); }
function saveItem(o)      { guard_(); return runOp_('saveItem', [o]); }
function saveLog(o)       { guard_(); return runOp_('saveLog', [o]); }
function saveCombo(o)     { guard_(); return runOp_('saveCombo', [o]); }
function deleteItem(id)   { guard_(); return runOp_('deleteItem', [id]); }
function deleteLog(id)    { guard_(); return runOp_('deleteLog', [id]); }
function deleteCombo(id)  { guard_(); return runOp_('deleteCombo', [id]); }
function importAll(data)  { guard_(); return runOp_('importAll', [data]); }
function uploadImage(dataUrl, name) { guard_(); return uploadImage_(dataUrl, name); }

/* ------------------------------------------------------------------ *
 * Operations (shared by the token endpoint and google.script.run)
 * ------------------------------------------------------------------ */
var OPS_ = {
  saveItem:    function (o) { return upsert_('Items', withImage_(clean_(o))); },
  saveLog:     function (o) { return upsert_('Logs', clean_(o)); },
  saveCombo:   function (o) { return upsert_('Combos', clean_(o)); },
  deleteItem:  function (id) { return remove_('Items', id); },
  deleteLog:   function (id) { return remove_('Logs', id); },
  deleteCombo: function (id) { return remove_('Combos', id); },
  importAll:   function (d) { return importAll_(d); }
};

function runOp_(name, args) {
  if (!OPS_.hasOwnProperty(name)) throw new Error('Unknown operation.');
  return OPS_[name].apply(null, args || []);
}

function getData_() { return { items: read_('Items'), logs: read_('Logs'), combos: read_('Combos') }; }

function importAll_(data) {
  if (!data || typeof data !== 'object') throw new Error('Bad import.');
  var lists = { Items: data.items, Logs: data.logs, Combos: data.combos };
  Object.keys(lists).forEach(function (n) {
    if (lists[n] && lists[n].length > 5000) throw new Error('Too many rows.');
  });
  var prepared = {};
  Object.keys(lists).forEach(function (n) {
    prepared[n] = (lists[n] || []).map(function (o) {
      o = clean_(o);
      if (n === 'Items') o = withImage_(o);
      return toRow_(n, o);
    });
  });
  withLock_(function () {
    Object.keys(prepared).forEach(function (n) {
      var sh = sheet_(n), rows = prepared[n];
      if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, HEAD[n].length).clearContent();
      if (rows.length) sh.getRange(2, 1, rows.length, HEAD[n].length).setNumberFormat('@').setValues(rows);
    });
  });
  return true;
}

/* ------------------------------------------------------------------ *
 * Internals
 * ------------------------------------------------------------------ */
function props_() { return PropertiesService.getScriptProperties(); }
function uiEnabled_() { return props_().getProperty('HOST_UI') === 'true'; }
function guard_() {
  if (!uiEnabled_()) throw new Error('Built-in app is disabled. Use the GitHub Pages app with your sync token.');
}

function auth_(token) {                       // constant-time token comparison
  var saved = props_().getProperty('SYNC_TOKEN');
  if (!saved || typeof token !== 'string' || token.length !== saved.length) return false;
  var diff = 0;
  for (var i = 0; i < saved.length; i++) diff |= saved.charCodeAt(i) ^ token.charCodeAt(i);
  return diff === 0;
}

function respond_(obj, callback) {
  var json = JSON.stringify(obj);
  if (callback && /^[A-Za-z_$][\w$]*$/.test(callback)) {
    return ContentService.createTextOutput(callback + '(' + json + ')').setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(json).setMimeType(ContentService.MimeType.JSON);
}

/** Keeps only known columns, validates the id, trims long text. */
function clean_(o) {
  if (!o || typeof o !== 'object') throw new Error('Bad record.');
  if (!/^[\w-]{1,40}$/.test(String(o.id || ''))) throw new Error('Bad id.');
  var out = {};
  Object.keys(o).forEach(function (k) {
    var v = o[k];
    if (Array.isArray(v)) v = v.map(function (x) { return String(x).slice(0, 60); }).slice(0, 40);
    else if (typeof v === 'string') v = v.slice(0, k === 'imageUrl' ? 3000000 : 500);
    out[k] = v;
  });
  return out;
}

/** Photos arrive as compressed data URLs; store them in Drive and keep only the link in the Sheet. */
function withImage_(o) {
  if (o.imageUrl && /^data:image\//.test(o.imageUrl)) o.imageUrl = uploadImage_(o.imageUrl, o.name);
  return o;
}

function uploadImage_(dataUrl, name) {
  var m = /^data:(image\/[\w.+-]+);base64,(.+)$/.exec(dataUrl || '');
  if (!m) throw new Error('Not an image');
  var safe = String(name || 'piece').replace(/[^\w\- ]+/g, '').slice(0, 40) || 'piece';
  var file = folder_().createFile(Utilities.newBlob(Utilities.base64Decode(m[2]), m[1], safe + '-' + Date.now() + '.jpg'));
  try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}
  return 'https://drive.google.com/thumbnail?id=' + file.getId() + '&sz=w800';
}

function getSS_() {
  var active = SpreadsheetApp.getActiveSpreadsheet();   // when the script is bound to a Sheet
  if (active) return active;
  var id = props_().getProperty('SS_ID');
  if (id) { try { return SpreadsheetApp.openById(id); } catch (e) {} }
  var ss = SpreadsheetApp.create(APP_NAME + ' Data');
  props_().setProperty('SS_ID', ss.getId());
  return ss;
}

function sheet_(name) {
  var ss = getSS_(), sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    var n = HEAD[name].length;
    sh.getRange(1, 1, sh.getMaxRows(), n).setNumberFormat('@');          // keep dates/ids as text
    sh.getRange(1, 1, 1, n).setValues([HEAD[name]]).setFontWeight('bold').setBackground('#fde9ef');
    sh.setFrozenRows(1);
  } else if (name === 'Items') {
    // Keep the new field available on sheets created before archive support.
    var archiveHead = sh.getRange(1, HEAD.Items.length);
    if (String(archiveHead.getDisplayValue()).trim() !== 'archived') {
      archiveHead.setValue('archived').setFontWeight('bold').setBackground('#fde9ef');
      sh.getRange(1, HEAD.Items.length, sh.getMaxRows(), 1).setNumberFormat('@');
    }
  }
  return sh;
}

function folder_() {
  var id = props_().getProperty('FOLDER_ID');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  var f = DriveApp.createFolder(APP_NAME + ' Photos');
  props_().setProperty('FOLDER_ID', f.getId());
  return f;
}

function read_(name) {
  var sh = sheet_(name);
  if (sh.getLastRow() < 2) return [];
  var head = HEAD[name];
  return sh.getRange(2, 1, sh.getLastRow() - 1, head.length).getDisplayValues()
    .filter(function (r) { return r[0] !== ''; })
    .map(function (r) { var o = {}; head.forEach(function (h, i) { o[h] = r[i]; }); return o; });
}

function toRow_(name, o) {
  return HEAD[name].map(function (h) {
    var v = o[h];
    if (v === undefined || v === null) return '';
    if (Array.isArray(v)) return v.join(',');
    v = String(v);
    if (/^data:/.test(v)) return '';                  // never put raw image data in a cell
    return v;
  });
}

function upsert_(name, obj) {
  var row = toRow_(name, obj);
  withLock_(function () {
    var sh = sheet_(name), last = sh.getLastRow(), at = 0;
    if (last >= 2) {
      var ids = sh.getRange(2, 1, last - 1, 1).getValues();
      for (var i = 0; i < ids.length; i++) { if (String(ids[i][0]) === String(obj.id)) { at = i + 2; break; } }
    }
    if (!at) at = Math.max(last, 1) + 1;
    sh.getRange(at, 1, 1, row.length).setNumberFormat('@').setValues([row]);
  });
  return true;
}

function remove_(name, id) {
  withLock_(function () {
    var sh = sheet_(name), last = sh.getLastRow();
    if (last < 2) return;
    var ids = sh.getRange(2, 1, last - 1, 1).getValues();
    for (var i = ids.length - 1; i >= 0; i--) { if (String(ids[i][0]) === String(id)) sh.deleteRow(i + 2); }
  });
  return true;
}

function withLock_(fn) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { fn(); } finally { lock.releaseLock(); }
}

// Wearwell logo (180x180 PNG) used by installIcon().
var ICON_B64 = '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';
