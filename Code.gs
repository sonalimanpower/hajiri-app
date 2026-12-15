/**
 * हाज़िरी ऐप – Google Apps Script (Google Cloud की ज़रूरत नहीं)
 * ऐप का पूरा डिज़ाइन GitHub से अपने आप आता है:
 *   https://sonalimanpower.github.io/hajiri-app/index.html
 * हर यूज़र अपने Google खाते से खोलता है, उसका डेटा उसकी अपनी Drive की
 * "हाज़िरी ऐप डेटा" Sheet में सेव होता है।
 *
 * Deploy: Deploy > New deployment > Web app
 *   Execute as: User accessing the web app
 *   Who has access: Anyone with Google account
 */
const SRC = 'https://sonalimanpower.github.io/hajiri-app/index.html';
const TITLE = 'हाज़िरी ऐप डेटा';
const TABS = ['Clients', 'Employees', 'Attendance', '_DATA'];

function doGet() {
  const cache = CacheService.getScriptCache();
  let html = cache.get('html');
  if (!html) {
    html = UrlFetchApp.fetch(SRC + '?t=' + Date.now(), { muteHttpExceptions: true }).getContentText('UTF-8');
    try { cache.put('html', html, 300); } catch (e) {}
  }
  return HtmlService.createHtmlOutput(html)
    .setTitle('हाज़िरी ऐप')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function ss_(create) {
  const up = PropertiesService.getUserProperties();
  const id = up.getProperty('sheetId');
  if (id) { try { return SpreadsheetApp.openById(id); } catch (e) {} }
  if (!create) return null;
  const ss = SpreadsheetApp.create(TITLE);
  up.setProperty('sheetId', ss.getId());
  return ss;
}

function whoami(create) {
  const ss = ss_(!!create);
  let remote = null;
  if (ss) {
    const sh = ss.getSheetByName('_DATA');
    if (sh && sh.getLastRow() > 0) remote = sh.getRange(1, 1, sh.getLastRow(), 1).getValues().map(r => r[0]).join('') || null;
  }
  return { email: Session.getActiveUser().getEmail(), sheetId: ss ? ss.getId() : '', remote: remote };
}

function save(payload) {
  const p = JSON.parse(payload);
  const lock = LockService.getUserLock();
  lock.waitLock(20000);
  try {
    const ss = ss_(true);
    const t = p.tables || {};
    t._DATA = p.chunks || [];
    TABS.forEach(n => write_(ss, n, t[n] || []));
    const first = ss.getSheets()[0];
    if (first.getName() === 'Sheet1' && ss.getSheets().length > TABS.length) ss.deleteSheet(first);
    return { sheetId: ss.getId() };
  } finally {
    lock.releaseLock();
  }
}

function write_(ss, name, rows) {
  const sh = ss.getSheetByName(name) || ss.insertSheet(name);
  sh.clear();
  if (name === '_DATA') sh.hideSheet();
  if (!rows.length) return;
  const w = Math.max.apply(null, rows.map(r => r.length));
  const data = rows.map(r => { r = r.map(v => v === null || v === undefined ? '' : String(v)); while (r.length < w) r.push(''); return r; });
  if (sh.getMaxColumns() < w) sh.insertColumnsAfter(sh.getMaxColumns(), w - sh.getMaxColumns());
  if (sh.getMaxRows() < data.length) sh.insertRowsAfter(sh.getMaxRows(), data.length - sh.getMaxRows());
  sh.getRange(1, 1, data.length, w).setNumberFormat('@').setValues(data);
  if (name !== '_DATA') { sh.getRange(1, 1, 1, w).setFontWeight('bold').setBackground('#dfe6ee'); sh.setFrozenRows(1); }
}
