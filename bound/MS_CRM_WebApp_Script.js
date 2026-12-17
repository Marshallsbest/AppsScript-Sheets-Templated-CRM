/**
 * MS_CRM_WebApp.gs — THIN web app script (phone surface).
 * Lives in the spreadsheet's BOUND Apps Script project: the web app is
 * deployed FROM the spreadsheet, so each spreadsheet has its own link.
 * There is no separate container project — the Library is the only
 * standalone project, and it is never deployed as a web app.
 * Library version 2026-11-20-v2-agnostic (Luke Marshall, Nov 20, 2026).
 *
 * This file holds NO business logic. It serves the HTML client and passes
 * every data call straight through to the shared Library (identifier
 * MSCRM — add it under Libraries in this project). All logic lives
 * in MS_CRM_Library.gs; change it there once, centrally.
 *
 * Brand-agnostic: no brand is hard-coded anywhere in this file. The app
 * title and the theme seed are read at runtime from the bound
 * spreadsheet's Setup sheet (Your details, columns K:L) — see
 * _brandSettings_() below — and injected into the HTML template.
 * No company is named anywhere in this project; the fallback
 * when Setup names no company or brand is the generic 'MS CRM'.
 *
 * Files in THIS (bound) project — the spreadsheet's own Apps Script project:
 *   MS_CRM_WebApp.gs   (this file)
 *   MS_CRM_WebApp.html (the client UI — Material Design 3)
 *   Library: MSCRM (script ID added under Libraries)
 *
 * The desktop surface is a SIDEBAR, not this web app: it lives in the
 * BOUND Apps Script project (the one with the engine) as
 * MS_CRM_Sidebar.gs + MS_CRM_Sidebar.html, calling the same
 * Library. See MS_CRM_WebApp_SETUP.md.
 *
 * Deploy: Publish > Deploy as web app — Execute as: Me,
 * Who has access: Anyone (Luke only opens his own link; the wrappers
 * pass this spreadsheet's ID, so the Library works on this workbook).
 */

/**
 * Brand settings for THIS workbook, read live from its Setup sheet.
 * Your details lives in columns K:L, rows 2-17 (labels in K, values in L).
 * Title shape: "<Company or Brand> — Calling". The theme seed is the
 * brand colour when one is set in Setup (label USER_BRAND_COLOR or
 * USER_BRAND_COLOUR); otherwise the generic default #4A5568.
 * Anything missing or unreadable falls back to the defaults below —
 * the app never fails to open for want of a Setup value.
 * (Identical copy in MS_CRM_Sidebar.gs — the two files share one
 * project, so either copy serves both; kept identical on purpose.)
 */
function _brandSettings_() {
  var fallback = { appBrand: 'MS CRM', title: 'MS CRM — Calling', themeSeed: '#4A5568' };
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var setup = ss.getSheetByName('Setup');
    if (!setup) return fallback;
    var values = setup.getRange('K2:L17').getValues();
    var byLabel = {};
    values.forEach(function (row) {
      var label = String(row[0] || '').trim();
      if (label) byLabel[label] = String(row[1] == null ? '' : row[1]).trim();
    });
    // App name is fixed neutral (Luke, Nov 21, 2026): 'MS CRM — Calling'.
    // Setup no longer names the app; it still supplies the theme seed below.
    var colour = byLabel['USER_BRAND_COLOR'] || byLabel['USER_BRAND_COLOUR'] || '';
    var themeSeed = /^#[0-9A-Fa-f]{6}$/.test(colour) ? colour : '#4A5568';
    return { appBrand: 'MS CRM', title: 'MS CRM — Calling', themeSeed: themeSeed };
  } catch (err) {
    return fallback;
  }
}

/** This spreadsheet's ID — passed to the Library so each rep's app works on their own workbook. */
function _spreadsheetId_() {
  try { return SpreadsheetApp.getActiveSpreadsheet().getId(); } catch (err) { return ''; }
}

/** Serve the client. ?client=<staging row> opens straight to that client (callback deep link). */
function doGet(e) {
  var client = (e && e.parameter && e.parameter.client) ? String(e.parameter.client) : '';
  var brand = _brandSettings_();
  var t = HtmlService.createTemplateFromFile('MS_CRM_WebApp');
  t.clientRow = client;
  t.appTitle = brand.title;
  t.appBrand = brand.appBrand;
  t.themeSeed = brand.themeSeed;
  return t.evaluate()
    .setTitle(brand.title)
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** Thin pass-throughs — every one calls the Library, nothing else.
 *  Each passes this spreadsheet's ID as the trailing argument, so the
 *  Library works on THIS workbook instead of its hard-coded fallback. */
function listSources() { return MSCRM.listSources(_spreadsheetId_()); }
function getLeads(sourceSheet) { return MSCRM.getLeads(sourceSheet, _spreadsheetId_()); }
function stageLeads(items) { return MSCRM.stageLeads(items, _spreadsheetId_()); }
function getStaging() { return MSCRM.getStaging(_spreadsheetId_()); }
function removeStaged(stagingRow) { return MSCRM.removeStaged(stagingRow, _spreadsheetId_()); }
function clearStaging() { return MSCRM.clearStaging(_spreadsheetId_()); }
function getStagedClient(stagingRow) { return MSCRM.getStagedClient(stagingRow, _spreadsheetId_()); }
function getFormSpec() { return MSCRM.getFormSpec(_spreadsheetId_()); }
function getNextFollowUpSlot(label) { return MSCRM.getNextFollowUpSlot(label, _spreadsheetId_()); }
function buildCallbackLink(stagingRow) {
  return MSCRM.buildCallbackLink(_webAppUrl_(), stagingRow);
}

/**
 * Save one staged lead to the CRM. The web app URL is computed live here
 * (the Library must NOT rely on ScriptApp.getService().getUrl() itself)
 * and handed to the Library so the follow-up event carries the callback
 * deep link.
 */
function saveStagedToCRM(stagingRow, outcome) {
  return MSCRM.saveStagedToCRM(stagingRow, outcome, _webAppUrl_(), _spreadsheetId_());
}
function prepareInfoEmail(stagingRow, crmRow) {
  return MSCRM.prepareInfoEmail(stagingRow, crmRow, _spreadsheetId_());
}
function sendInfoEmail(stagingRow, crmRow, sendToken) {
  return MSCRM.sendInfoEmail(stagingRow, crmRow, sendToken, _spreadsheetId_());
}

function _webAppUrl_() {
  try { return ScriptApp.getService().getUrl(); } catch (err) { return ''; }
}

/** The deployed web app URL, read from the Setup sheet — the column
 * headed 'WebApp URL', row 2. (Identical copy in MS_CRM_Sidebar.gs
 * — the two files share one project, so either copy serves both.) */
function _webAppUrlFromSetup_() {
  try {
    var setup = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Setup');
    if (!setup) return '';
    var lastCol = setup.getLastColumn();
    var headers = setup.getRange(1, 1, 1, lastCol).getValues()[0];
    var values = setup.getRange(2, 1, 1, lastCol).getValues()[0];
    for (var i = 0; i < headers.length; i++) {
      if (String(headers[i] || '').trim().toLowerCase() === 'webapp url') {
        return String(values[i] || '').trim();
      }
    }
    return '';
  } catch (err) {
    return '';
  }
}

/** Store the deployed web app URL in the Library (once, after deploy).
 * The URL lives in the Setup sheet under the 'WebApp URL' heading —
 * paste it there, save, then run this from the editor. No dialog, no
 * arguments. The sidebar's callback deep links use this stored URL
 * (this web app computes its own URL live and never needs it).
 * Do NOT run the Library's own setWebAppUrl — it takes a url argument
 * the editor cannot supply, and running it empty stores a blank URL. */
function setWebAppUrl() {
  var url = _webAppUrlFromSetup_();
  if (!url || url.indexOf('/macros/s/') === -1 || url.slice(-5) !== '/exec') {
    Logger.log('No web app URL found under the \'WebApp URL\' heading in Setup row 2 — paste the deployed URL there first, save, then run setWebAppUrl again.');
    return MSCRM.getWebAppUrl();
  }
  return MSCRM.setWebAppUrl(url);
}

/** Read back the stored web app URL — check the log after running. */
function getWebAppUrl() {
  var url = MSCRM.getWebAppUrl();
  Logger.log(url);
  return url;
}
