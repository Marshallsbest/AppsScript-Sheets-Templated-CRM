/**
 * MS_CRM_Sidebar.gs — desktop surface opener + thin wrappers.
 * Library version 2026-11-20-v2-agnostic (Luke Marshall, Nov 20, 2026).
 *
 * THIS FILE GOES IN THE BOUND Apps Script PROJECT (the one attached to
 * the CRM spreadsheet, where the engine lives) — NOT in the
 * standalone web app project. It is a NEW file there; never paste it
 * over the engine file, and never paste anything select-all over the
 * engine. Add the shared Library to the bound project too (Libraries,
 * identifier MSCRM, same script ID as the web app project uses).
 *
 * The sidebar is the DESKTOP surface: the same lengthy vertical form as
 * the Action Dashboard, inside the spreadsheet. The phone surface is the
 * full web app (home screen). Both share the Library and the Lead/Sheet
 * models; the Action Dashboard itself is NOT changed and stays in the
 * workbook, sidelined, as a fallback.
 *
 * Brand-agnostic: no brand is hard-coded anywhere in this file. The
 * sidebar title and the theme seed are read at runtime from the bound
 * spreadsheet's Setup sheet — see _brandSettings_() below (identical
 * to the one in MS_CRM_WebApp.gs; the two files share one
 * project, so either copy serves both).
 *
 * MENU: add ONE line to the engine's onOpen() menu (see the setup doc for
 * the exact spot) so the main menu gains:
 *     .addItem('Open calling sidebar', 'openCallingSidebar')
 * Until that one line is added, run openCallingSidebar() from the editor's
 * Run menu — it opens the sidebar for that session.
 */

/**
 * Brand settings for THIS workbook, read live from its Setup sheet.
 * Your details lives in columns K:L, rows 2-17 (labels in K, values in L).
 * Title shape: "<Company or Brand> — Calling". The theme seed is the
 * brand colour when one is set in Setup (label USER_BRAND_COLOR or
 * USER_BRAND_COLOUR); otherwise the generic default #4A5568.
 * Anything missing or unreadable falls back to the defaults below —
 * the app never fails to open for want of a Setup value.
 * (Identical copy in MS_CRM_WebApp.gs — the two files share one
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

/** Open the calling sidebar inside the spreadsheet. */
function openCallingSidebar() {
  var brand = _brandSettings_();
  var t = HtmlService.createTemplateFromFile('MS_CRM_Sidebar');
  t.appTitle = brand.title;
  t.appBrand = brand.appBrand;
  t.themeSeed = brand.themeSeed;
  var html = t.evaluate()
    .setTitle(brand.title)
    .setWidth(360);
  SpreadsheetApp.getUi().showSidebar(html);
}

/** Thin pass-throughs — every one calls the Library, nothing else.
 *  (Same wrapper names as the web app container, so the two HTML clients
 *  share one client script.) Each passes this spreadsheet's ID as the
 *  trailing argument, so the Library works on THIS workbook instead of
 *  its hard-coded fallback. The sidebar has no web app URL of its own,
 *  so the callback deep link uses the URL stored in the Library by
 *  setWebAppUrl() after the web app is deployed. */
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
  return MSCRM.buildCallbackLink(MSCRM.getWebAppUrl(), stagingRow);
}
function saveStagedToCRM(stagingRow, outcome) {
  return MSCRM.saveStagedToCRM(stagingRow, outcome, MSCRM.getWebAppUrl(), _spreadsheetId_());
}
function prepareInfoEmail(stagingRow, crmRow) {
  return MSCRM.prepareInfoEmail(stagingRow, crmRow, _spreadsheetId_());
}
function sendInfoEmail(stagingRow, crmRow, sendToken) {
  return MSCRM.sendInfoEmail(stagingRow, crmRow, sendToken, _spreadsheetId_());
}

/** The deployed web app URL, read from the Setup sheet — the column
 * headed 'WebApp URL', row 2. (Identical copy in MS_CRM_WebApp.gs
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
 * (the phone web app computes its own URL live and never needs it).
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

/**
 * ONE-TIME authorization helper (Nov 21, 2026): the Library opens the
 * workbook by ID (SpreadsheetApp.openById), which needs the full
 * spreadsheets permission. This project's own code only ever opens the
 * active spreadsheet, so that permission was never granted and the
 * sidebar failed with "Specified permissions are not sufficient to call
 * SpreadsheetApp.openById". Run this once from the editor and click
 * Allow on the permission screen; the sidebar and web app then work.
 * It only reads the workbook's name — it changes nothing.
 */
function authorizeMSCRM() {
  SpreadsheetApp.openById(_spreadsheetId_()).getName();
}
