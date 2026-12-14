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
  } else if (name === 'Items' && sh.getLastColumn() < HEAD.Items.length) {
    // Add the archive field to existing sheets without changing current item columns.
    sh.getRange(1, HEAD.Items.length).setValue('archived').setFontWeight('bold').setBackground('#fde9ef');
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
