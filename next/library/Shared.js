/**
 * Shared.js — MS-CRM vNext shared module.
 * Settings, sheet helpers, setup, creation, authorization,
 * follow-up slot finder. Role modules: Feeder.js, Working.js.
 * Every public function takes spreadsheetId from the bound wrapper;
 * the library never assumes an active spreadsheet except where the
 * bound script passes its own ID.
 */

/**
 * @function _ss_
 * @description Opens a spreadsheet by ID, or returns the active spreadsheet when no ID is given.
 * @param {string} [spreadsheetId]  spreadsheet ID, or blank for the active sheet
 * @returns {GoogleAppsScript.Spreadsheet.Spreadsheet} the spreadsheet
 */
function _ss_(spreadsheetId) {
  return spreadsheetId
    ? SpreadsheetApp.openById(spreadsheetId)
    : SpreadsheetApp.getActiveSpreadsheet();
}
/**
 * @function _sheet_
 * @description Returns a sheet by name, or null when it does not exist.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss  the spreadsheet
 * @param {string} name  sheet (sheet) name
 * @returns {GoogleAppsScript.Spreadsheet.Sheet|null} the sheet, or null
 */
function _sheet_(ss, name) { return ss.getSheetByName(name); }
/**
 * @function _ensureSheet_
 * @description Returns a sheet by name, creating it first when it does not exist.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss  the spreadsheet
 * @param {string} name  sheet (sheet) name
 * @returns {GoogleAppsScript.Spreadsheet.Sheet} the existing or newly created sheet
 */
function _ensureSheet_(ss, name) {
  return ss.getSheetByName(name) || ss.insertSheet(name);
}
/**
 * @function _headers_
 * @description Reads row 1 of a sheet as a trimmed header list; empty sheet gives an empty list.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet  the sheet to read
 * @returns {string[]} trimmed header names in column order
 */
function _headers_(sheet) {
  if (!sheet || sheet.getLastColumn() < 1) return [];
  return sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0]
    .map(function (h) { return String(h || '').trim(); });
}
/**
 * @function _headerMap_
 * @description Builds a header-name to 0-based column index map; first occurrence of a duplicate header wins.
 * @param {string[]} headers  header names in column order
 * @returns {HeaderMap} map of header name to column index
 */
function _headerMap_(headers) {
  /** @type {HeaderMap} */
  var map = {};
  headers.forEach(function (h, i) { if (h && !(h in map)) map[h] = i; });
  return map;
}
/**
 * @function _setHeaders_
 * @description Writes bold headers into row 1 and freezes that row.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet  the sheet to write
 * @param {string[]} headers  header names in column order
 * @returns {void}
 */
function _setHeaders_(sheet, headers) {
  sheet.getRange(1, 1, 1, headers.length).setValues([headers])
    .setFontWeight('bold');
  sheet.setFrozenRows(1);
}
/* Append any missing headers; returns the full header list.
 * Extra lead fields discovered at compile grow the standardized
 * set instead of being dropped (superset rule). */
/**
 * @function _ensureHeaders_
 * @description Appends any missing headers to row 1 and returns the full header list. Extra lead fields discovered at compile grow the standardized set instead of being dropped (superset rule).
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet  the sheet whose headers are ensured
 * @param {string[]} names  header names that must exist
 * @returns {string[]} the full header list after appending
 */
function _ensureHeaders_(sheet, names) {
  var headers = _headers_(sheet).filter(Boolean);
  if (!headers.length) {
    _setHeaders_(sheet, names);
    return names.slice();
  }
  var missing = names.filter(function (n) {
    return n && headers.indexOf(n) < 0;
  });
  if (missing.length) {
    sheet.getRange(1, headers.length + 1, 1, missing.length)
      .setValues([missing]).setFontWeight('bold');
    headers = headers.concat(missing);
  }
  return headers;
}
/**
 * @function _rows_
 * @description Reads every data row (from row 2) of a sheet as a 2-D values array.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet  the sheet to read
 * @returns {SheetRow[]} row values, empty when the sheet has no data rows
 */
function _rows_(sheet) {
  if (!sheet || sheet.getLastRow() < 2) return [];
  return sheet.getRange(2, 1, sheet.getLastRow() - 1,
    Math.max(sheet.getLastColumn(), 1)).getValues();
}
/**
 * @function _idFromUrl_
 * @description Extracts a spreadsheet ID from a Google Sheets URL, or passes a bare ID through; anything else gives an empty string.
 * @param {string} urlOrId  spreadsheet URL or bare ID
 * @returns {string} the spreadsheet ID, or empty string
 */
function _idFromUrl_(urlOrId) {
  var s = String(urlOrId || '').trim();
  var m = s.match(/\/spreadsheets\/d\/([a-zA-Z0-9_-]+)/);
  if (m) return m[1];
  if (/^[a-zA-Z0-9_-]{20,}$/.test(s)) return s;
  return '';
}
/**
 * @function _norm_
 * @description Normalizes a cell value to a trimmed string (null/undefined become empty).
 * @param {CellValue|undefined} v  any cell value
 * @returns {string} trimmed string form
 */
function _norm_(v) { return String(v == null ? '' : v).trim(); }
/**
 * @function _key_
 * @description Normalizes a value to a trimmed lower-case comparison key.
 * @param {CellValue|undefined} v  any cell value
 * @returns {string} trimmed lower-case string
 */
function _key_(v) { return _norm_(v).toLowerCase(); }

/* ---------------- Settings ----------------
 * Layout: A:C key/value/copy-checkbox. Lists from column E.
 * Working hours N:R, call length T:U, Template Links W:Z,
 * Feeder URLs AB:AC. Tables found by header text where practical.
 */
var SETTINGS_SHEET = 'Settings';
var LIST_START_COL = 5; // E

/**
 * @function ensureSettings
 * @description Creates/repairs the Settings sheet: Setting/Value/Copy? table seeded from SETTINGS_SEED, dropdown lists from column E (Brands column mirrored from USER_BRANDS), working-hours table (N:R), call-length table (T:U), Template Links headers (W:Z), Feeder URL table (AB:AC), Brand Industry Exclusions headers (AH:AI), and — on a working sheet only — the Dashboard Header Location table (AD:AF). Existing values are never overwritten; missing pieces only are seeded.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss  the spreadsheet
 * @returns {GoogleAppsScript.Spreadsheet.Sheet} the Settings sheet
 */
function ensureSettings(ss) {
  var sh = _ensureSheet_(ss, SETTINGS_SHEET);
  if (_norm_(sh.getRange('A1').getValue()) !== 'Setting') {
    sh.getRange(1, 1, 1, 3).setValues([['Setting', 'Value', 'Copy?']])
      .setFontWeight('bold');
  }
  /** @type {Object.<string, number>} */
  var existing = {};
  _rows_(sh).forEach(function (r, i) {
    if (_norm_(r[0])) existing[_norm_(r[0])] = i + 2;
  });
  var nextRow = Math.max(sh.getLastRow(), 1) + 1;
  SETTINGS_SEED.forEach(function (seed) {
    if (existing[seed[0]]) return;
    sh.getRange(nextRow, 1, 1, 3)
      .setValues([[seed[0], seed[1], seed[2]]]);
    sh.getRange(nextRow, 3).insertCheckboxes();
    existing[seed[0]] = nextRow;
    nextRow++;
  });
  // Dropdown lists, one column each from E.
  var listNames = Object.keys(SEED_LISTS);
  listNames.forEach(function (name, i) {
    var col = LIST_START_COL + i;
    if (_norm_(sh.getRange(1, col).getValue()) === name) return;
    sh.getRange(1, col).setValue(name).setFontWeight('bold');
    var vals = SEED_LISTS[name].map(function (v) { return [v]; });
    if (vals.length) sh.getRange(2, col, vals.length, 1).setValues(vals);
  });
  // Working hours N:R (col 14), call length T:U (col 20).
  if (_norm_(sh.getRange(1, 14).getValue()) !== 'Day') {
    sh.getRange(1, 14, 1, 5).setValues([['Day', 'Start of Day',
      'Lunch Start', 'Lunch Stop', 'End of Day']]).setFontWeight('bold');
    sh.getRange(2, 14, WORKING_HOURS_DEFAULTS.length, 5)
      .setValues(WORKING_HOURS_DEFAULTS);
  }
  if (_norm_(sh.getRange(1, 20).getValue()) !== 'Call time') {
    sh.getRange(1, 20, 1, 2).setValues([['Call time', 'Reserved']])
      .setFontWeight('bold');
    sh.getRange(2, 20, CALL_LENGTH_DEFAULTS.length, 2)
      .setValues(CALL_LENGTH_DEFAULTS);
    sh.getRange(2, 21, CALL_LENGTH_DEFAULTS.length, 1)
      .insertCheckboxes();
  }
  // Template Links W:Z (col 23), Feeder URLs AB:AC (col 28).
  if (_norm_(sh.getRange(1, 23).getValue()) !== 'Brand') {
    sh.getRange(1, 23, 1, 4)
      .setValues([['Brand', 'Key', 'Link', 'Subject']])
      .setFontWeight('bold');
  }
  // Dashboard Header Location table at AD:AF (cols 30-32) —
  // WORKING sheet only: it positions fields on the Action
  // Dashboard form. Seeded once; edits win.
  var roleRow = existing['SHEET_ROLE'];
  var sheetRole = roleRow
    ? _norm_(sh.getRange(roleRow, 2).getValue()).toLowerCase()
    : '';
  if (sheetRole === 'working' && sh.getMaxColumns() < 32) {
    sh.insertColumnsAfter(sh.getMaxColumns(),
      32 - sh.getMaxColumns());
  }
  if (sheetRole === 'working' &&
      _norm_(sh.getRange(1, 30).getValue()) !== 'Dashboard Headers') {
    sh.getRange(1, 30, 1, 3).setValues(
      [['Dashboard Headers', 'Location', 'Field Position']])
      .setFontWeight('bold');
    sh.getRange(2, 30, DASHBOARD_HEADER_LOCATION.length, 3)
      .setValues(DASHBOARD_HEADER_LOCATION);
  }
  if (_norm_(sh.getRange(1, 28).getValue()) !== 'Feeder Brand') {
    sh.getRange(1, 28, 1, 2)
      .setValues([['Feeder Brand', 'Feeder URL']]).setFontWeight('bold');
  }
  // Brand Industry Exclusions AH:AI (cols 34-35): per-brand
  // config rows (Excluded Brand | Excluded Industry), seeded
  // empty — the owner adds rows, code carries no brand names.
  if (sh.getMaxColumns() < 35) {
    sh.insertColumnsAfter(sh.getMaxColumns(),
      35 - sh.getMaxColumns());
  }
  if (_norm_(sh.getRange(1, 34).getValue()) !== 'Excluded Brand') {
    sh.getRange(1, 34, 1, 2)
      .setValues([['Excluded Brand', 'Excluded Industry']])
      .setFontWeight('bold');
  }
  _syncBrandListColumn_(sh);
  sh.setFrozenRows(1);
  try { linkSettingsToWelcome_(ss); } catch (e) {}
  return sh;
}

/**
 * @function getSettings
 * @description Reads the Settings key/value table into an object.
 * @param {string} spreadsheetId  ID of the spreadsheet (from the bound wrapper)
 * @returns {SettingsMap} map of setting key to value (strings)
 */
function getSettings(spreadsheetId) {
  var ss = _ss_(spreadsheetId);
  var sh = _sheet_(ss, SETTINGS_SHEET);
  /** @type {SettingsMap} */
  var out = {};
  if (!sh) return out;
  _rows_(sh).forEach(function (r) {
    if (_norm_(r[0])) out[_norm_(r[0])] = _norm_(r[1]);
  });
  return out;
}
/**
 * @function getSetting
 * @description Reads one setting value, empty string when unset.
 * @param {string} spreadsheetId  ID of the spreadsheet (from the bound wrapper)
 * @param {string} key  setting key, e.g. SHEET_ROLE
 * @returns {string} the value, or empty string
 */
function getSetting(spreadsheetId, key) {
  return getSettings(spreadsheetId)[key] || '';
}
/**
 * @function setSetting
 * @description Writes one setting value, appending a new Settings row (Copy? unticked) when the key is not present yet.
 * @param {string} spreadsheetId  ID of the spreadsheet (from the bound wrapper)
 * @param {string} key  setting key
 * @param {CellValue} value  value to store
 * @returns {boolean} true
 */
function setSetting(spreadsheetId, key, value) {
  var ss = _ss_(spreadsheetId);
  var sh = _sheet_(ss, SETTINGS_SHEET) || ensureSettings(ss);
  var rows = _rows_(sh);
  for (var i = 0; i < rows.length; i++) {
    if (_norm_(rows[i][0]) === key) {
      sh.getRange(i + 2, 2).setValue(value);
      return true;
    }
  }
  var row = Math.max(sh.getLastRow(), 1) + 1;
  sh.getRange(row, 1, 1, 3).setValues([[key, value, false]]);
  sh.getRange(row, 3).insertCheckboxes();
  return true;
}
/**
 * @function _parseBrands_
 * @description Parses a brand list (comma-separated string or array) into a clean, de-duplicated list; first spelling wins, order preserved.
 * @param {string|string[]} brands  comma-separated brands or brand array
 * @returns {string[]} brand names
 */
function _parseBrands_(brands) {
  var list = Array.isArray(brands) ? brands
    : String(brands || '').split(',');
  /** @type {Object.<string, boolean>} */
  var seen = {};
  /** @type {string[]} */
  var out = [];
  list.forEach(function (b) {
    var name = _norm_(b);
    if (name && !seen[_key_(name)]) {
      seen[_key_(name)] = true;
      out.push(name);
    }
  });
  return out;
}
/**
 * @function getBrands
 * @description Returns the USER_BRANDS setting split into a clean brand list. This settings list is the single source of brands: entered at setup, extended as feeder sheets are added.
 * @param {string} spreadsheetId  ID of the spreadsheet (from the bound wrapper)
 * @returns {string[]} brand names, e.g. [Brand One, Brand Two]
 */
function getBrands(spreadsheetId) {
  return _parseBrands_(getSetting(spreadsheetId, 'USER_BRANDS'));
}
/**
 * @function _syncBrandListColumn_
 * @description Mirrors the USER_BRANDS list into the Settings 'Brands' dropdown-list column, clearing stale entries below it.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sh  the Settings sheet
 * @returns {void}
 */
function _syncBrandListColumn_(sh) {
  var headers = _headers_(sh);
  var col = headers.indexOf('Brands');
  if (col < 0) return;
  /** @type {string[]} */
  var brands = [];
  _rows_(sh).forEach(function (r) {
    if (_norm_(r[0]) === 'USER_BRANDS') {
      brands = _parseBrands_(/** @type {string} */ (r[1]));
    }
  });
  var oldCount = Math.max(sh.getLastRow() - 1, 0);
  var clearCount = Math.max(oldCount, brands.length);
  if (clearCount > 0) {
    sh.getRange(2, col + 1, clearCount, 1).clearContent();
  }
  if (brands.length) {
    sh.getRange(2, col + 1, brands.length, 1)
      .setValues(brands.map(function (b) { return [b]; }));
  }
}
/**
 * @function setBrands
 * @description Saves the brand list to the USER_BRANDS setting (de-duplicated) and mirrors it into the Settings Brands list column.
 * @param {string} spreadsheetId  ID of the spreadsheet (from the bound wrapper)
 * @param {string|string[]} brands  comma-separated brands or brand array
 * @returns {string[]} the saved brand list
 */
function setBrands(spreadsheetId, brands) {
  var list = _parseBrands_(brands);
  setSetting(spreadsheetId, 'USER_BRANDS', list.join(', '));
  var sh = _sheet_(_ss_(spreadsheetId), SETTINGS_SHEET);
  if (sh) _syncBrandListColumn_(sh);
  return list;
}
/**
 * @function addBrand
 * @description Adds one brand to the USER_BRANDS settings list when it is not already there (case-insensitive), so a future brand needs no code edit. Returns the full list either way.
 * @param {string} spreadsheetId  ID of the spreadsheet (from the bound wrapper)
 * @param {string} brand  brand name to add
 * @returns {string[]} the brand list after adding
 */
function addBrand(spreadsheetId, brand) {
  var name = _norm_(brand);
  var list = getBrands(spreadsheetId);
  if (!name) return list;
  var exists = list.some(function (b) {
    return _key_(b) === _key_(name);
  });
  if (!exists) list = setBrands(spreadsheetId, list.concat([name]));
  return list;
}
/**
 * @function getBrandIndustryExclusions
 * @description Reads the industries a brand may not be sold into from the Settings Brand Industry Exclusions table (AH:AI). No rows means no exclusions.
 * @param {string} spreadsheetId  ID of the spreadsheet (from the bound wrapper)
 * @param {string} brand  brand name
 * @returns {string[]} excluded industry names for the brand
 */
function getBrandIndustryExclusions(spreadsheetId, brand) {
  var ss = _ss_(spreadsheetId);
  var sh = _sheet_(ss, SETTINGS_SHEET);
  if (!sh || sh.getLastRow() < 2) return [];
  /** @type {string[]} */
  var out = [];
  sh.getRange(2, 34, sh.getLastRow() - 1, 2).getValues()
    .forEach(function (r) {
      if (_key_(r[0]) === _key_(brand) && _norm_(r[1])) {
        out.push(_norm_(r[1]));
      }
    });
  return out;
}
/**
 * @function getRole
 * @description Returns the sheet role from Settings (SHEET_ROLE), lower-cased: working, feeder, or empty before setup.
 * @param {string} spreadsheetId  ID of the spreadsheet (from the bound wrapper)
 * @returns {string} the role, or empty string
 */
function getRole(spreadsheetId) {
  return _key_(getSetting(spreadsheetId, 'SHEET_ROLE'));
}
/**
 * @function getList
 * @description Reads a named dropdown list from the Settings list columns, falling back to the seed list when the sheet/column/values are missing.
 * @param {string} spreadsheetId  ID of the spreadsheet (from the bound wrapper)
 * @param {string} name  list name as it appears in Settings row 1
 * @returns {Array<string|number>} the list values (text from the sheet; seed durations are numbers)
 */
function getList(spreadsheetId, name) {
  var ss = _ss_(spreadsheetId);
  var sh = _sheet_(ss, SETTINGS_SHEET);
  if (!sh) return (SEED_LISTS[name] || []).slice();
  var headers = _headers_(sh);
  var col = headers.indexOf(name);
  if (col < 0) return (SEED_LISTS[name] || []).slice();
  var vals = _rows_(sh).map(function (r) { return _norm_(r[col]); })
    .filter(Boolean);
  return vals.length ? vals : (SEED_LISTS[name] || []).slice();
}
/**
 * @function getFeederUrl
 * @description Looks up the feeder spreadsheet URL saved for a brand in Settings (AB:AC).
 * @param {string} spreadsheetId  ID of the spreadsheet (from the bound wrapper)
 * @param {string} brand  brand name
 * @returns {string} the feeder URL, or empty string
 */
function getFeederUrl(spreadsheetId, brand) {
  var ss = _ss_(spreadsheetId);
  var sh = _sheet_(ss, SETTINGS_SHEET);
  if (!sh) return '';
  var rows = sh.getLastRow() < 2 ? [] :
    sh.getRange(2, 28, sh.getLastRow() - 1, 2).getValues();
  for (var i = 0; i < rows.length; i++) {
    if (_key_(rows[i][0]) === _key_(brand)) return _norm_(rows[i][1]);
  }
  return '';
}
/**
 * @function setFeederUrl
 * @description Saves a brand feeder URL in Settings (AB:AC), updating the brand row or using the first empty row.
 * @param {string} spreadsheetId  ID of the spreadsheet (from the bound wrapper)
 * @param {string} brand  brand name
 * @param {string} url  feeder spreadsheet URL
 * @returns {boolean} true
 */
function setFeederUrl(spreadsheetId, brand, url) {
  var ss = _ss_(spreadsheetId);
  var sh = _sheet_(ss, SETTINGS_SHEET) || ensureSettings(ss);
  var scanLast = Math.max(sh.getLastRow(), 2);
  var rows = sh.getRange(2, 28, scanLast - 1, 2).getValues();
  var firstEmpty = 0;
  for (var i = 0; i < rows.length; i++) {
    if (_key_(rows[i][0]) === _key_(brand)) {
      sh.getRange(i + 2, 29).setValue(url);
      return true;
    }
    if (!firstEmpty && !_norm_(rows[i][0])) firstEmpty = i + 2;
  }
  sh.getRange(firstEmpty || scanLast + 1, 28, 1, 2)
    .setValues([[brand, url]]);
  return true;
}

/* ---------------- Authorization ----------------
 * Called from the setup dialogue's Authorize button. Touching each
 * service forces Google's consent screen for the bound script and
 * library scopes under the current owner's account.
 */
/**
 * @function authorizeScopes
 * @description Touches each Google service (Sheets, Drive, Gmail, Calendar, Tasks) so Google shows the consent screen for the bound script and library scopes under the current owner. Called from the setup dialogue Authorize button.
 * @param {string} spreadsheetId  ID of the spreadsheet (from the bound wrapper)
 * @returns {AuthorizeResult} { ok, email, aliases } for the authorized account
 */
function authorizeScopes(spreadsheetId) {
  var ss = _ss_(spreadsheetId);
  ss.getName();                                   // spreadsheets
  DriveApp.getFileById(ss.getId()).getName();     // drive
  GmailApp.getAliases();                          // gmail
  CalendarApp.getDefaultCalendar().getName();     // calendar
  // Tasks advanced service is enabled in appsscript.json;
  // @types marks it possibly undefined, hence the cast.
  try { (/** @type {GoogleAppsScript.Tasks} */ (Tasks)).Tasklists.list(); } catch (e) {}    // tasks (advanced)
  return { ok: true, email: Session.getActiveUser().getEmail(),
           aliases: GmailApp.getAliases() };
}

/* ---------------- Setup / blueprints ---------------- */
/**
 * @function applyBlueprint
 * @description Ensures Settings plus every sheet in the role blueprint exists. Additive only; never deletes data.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss  the spreadsheet
 * @param {SheetRole} role  'working' or 'feeder'
 * @returns {WorkingBlueprint|FeederBlueprint} the blueprint that was applied
 */
function applyBlueprint(ss, role) {
  ensureSettings(ss);
  var bp = BLUEPRINTS[role];
  if (!bp) throw new Error('Unknown role: ' + role);
  bp.tabs.forEach(function (name) { _ensureSheet_(ss, name); });
  return bp;
}

/**
 * @function updateToBlueprint
 * @description Additive update to the current blueprint: missing sheets/headers only, never deletes data. Stamps BLUEPRINT_VERSION in Settings.
 * @param {string} spreadsheetId  ID of the spreadsheet (from the bound wrapper)
 * @returns {BlueprintUpdateResult} { ok, role, blueprint }, or { ok:false, message } when no role is set
 */
function updateToBlueprint(spreadsheetId) {
  var ss = _ss_(spreadsheetId);
  var role = /** @type {SheetRole|''} */ (getRole(spreadsheetId));
  if (!role) return { ok: false, message: 'No role set yet.' };
  applyBlueprint(ss, role);
  if (role === 'working') setupWorkingTabs(ss);
  if (role === 'feeder') setupFeederTabs(ss);
  setSetting(spreadsheetId, 'BLUEPRINT_VERSION', BLUEPRINT_VERSION);
  return { ok: true, role: role, blueprint: BLUEPRINT_VERSION };
}

/**
 * @function _settingHelpRows_
 * @description Welcome-sheet rows for the Settings guide: one headed section per setting explaining what it does and how to fill it, in SETTINGS_SEED order.
 * @returns {string[][]} single-column rows to append to Welcome
 */
function _settingHelpRows_() {
  /** @type {string[][]} */
  var rows = [[''], ['SETTINGS GUIDE'],
    ['Every setting name on the Settings sheet links here. ' +
     'If a link does not jump while this page is hidden, use ' +
     'CRM Menu \u2192 Show Welcome page first, then click ' +
     'the setting name again.']];
  SETTINGS_SEED.forEach(function (seed) {
    rows.push(['']);
    rows.push(['SETTING: ' + seed[0]]);
    rows.push([SETTING_HELP[seed[0]] || '']);
  });
  return rows;
}
/**
 * @function linkSettingsToWelcome_
 * @description Ensures the Welcome Settings guide exists, then makes each Settings name cell a rich-text internal link (#gid + range) to its Welcome section. Setting values are never touched.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss  the spreadsheet
 * @returns {void}
 */
function linkSettingsToWelcome_(ss) {
  var welcome = _sheet_(ss, 'Welcome');
  if (!welcome) {
    ensureWelcomeSheet(ss.getId(), true);
    welcome = _sheet_(ss, 'Welcome');
  }
  if (!welcome) return;
  var settings = _sheet_(ss, SETTINGS_SHEET);
  if (!settings) return;
  settings = /** @type {GoogleAppsScript.Spreadsheet.Sheet} */ (settings);
  /** @type {Object.<string, number>} */
  var anchors = {};
  var wRows = _rows_(welcome);
  wRows.forEach(function (r, i) {
    var m = _norm_(r[0]).match(/^SETTING: (.+)$/);
    if (m) anchors[m[1]] = i + 1;
  });
  var gid = welcome.getSheetId();
  var settingsSheet = settings;
  _rows_(settingsSheet).forEach(function (r, i) {
    var key = _norm_(r[0]);
    if (!key || !anchors[key]) return;
    var rich = SpreadsheetApp.newRichTextValue()
      .setText(key)
      .setLinkUrl('#gid=' + gid + '&range=A' + anchors[key])
      .build();
    settingsSheet.getRange(i + 2, 1).setRichTextValue(rich);
  });
}

/**
 * @function ensureWelcomeSheet
 * @description Ensures the Welcome landing sheet exists as the first sheet, seeded with friendly first-setup instructions when newly created (existing content is never overwritten), and shows/activates or hides it. Welcome is a resource: hidden after setup, never deleted, unhide any time.
 * @param {string} spreadsheetId  ID of the spreadsheet (from the bound wrapper)
 * @param {boolean} visible  true on first run for this person, false once set up
 * @returns {OkResult} { ok }
 */
function ensureWelcomeSheet(spreadsheetId, visible) {
  var ss = _ss_(spreadsheetId);
  var sh = _sheet_(ss, 'Welcome');
  var isNew = !sh;
  if (isNew) sh = ss.insertSheet('Welcome', 0);
  sh = /** @type {GoogleAppsScript.Spreadsheet.Sheet} */ (sh);
  if (isNew || !_norm_(sh.getRange(1, 1).getValue())) {
    var rows = [
      ['Welcome to your CRM'],
      ['Start here — two minutes and this sheet is yours.'],
      [''],
      ['STEP 1 — Open the setup dialogue'],
      ['Click CRM Menu (in the menu bar above) \u2192 ' +
       'Set up this sheet\u2026'],
      ['Google cannot open that dialogue by itself the very ' +
       'first time, which is why this page is here.'],
      [''],
      ['STEP 2 — Authorize'],
      ['The dialogue asks you to authorize the scripts. Google ' +
       'will ask permission for spreadsheets, Gmail, Calendar, ' +
       'Tasks and Drive — that is so the CRM can file leads, ' +
       'send your template emails, and book follow-ups under ' +
       'your own account. Nothing runs until you approve it.'],
      [''],
      ['STEP 3 — Tell it what this sheet is'],
      ['Example: your main calling sheet is a working sheet. ' +
       'A sheet collecting raw leads for one brand is a ' +
       'feeder sheet.'],
      ['If this sheet came from someone else, choose ' +
       '"New owner" in the dialogue: their leads and personal ' +
       'details are wiped first, structure and headers stay. ' +
       'If it is already yours, choose "Already mine" and ' +
       'nothing is changed.'],
      [''],
      ['STEP 4 — Add your brands and details'],
      ['Enter the brands you work and your contact details. ' +
       'Everything lives in Settings and can be changed later ' +
       'with checkboxes and dropdowns — no code needed.'],
      [''],
      ['After setup this page hides itself. It is not deleted: ' +
       'right-click any sheet \u2192 Unhide sheet \u2192 Welcome ' +
       'brings it back whenever you want it.'],
      [''],
      [''],
      ['TUTORIALS & FAQs'],
      ['How do I add leads? Paste them into a feeder source ' +
       'sheet with whatever headers they arrived with, tick ' +
       'Import?, then CRM Menu \u2192 Compile leads. Unmatched ' +
       'headers open the mapping dialogue; unknown fields ' +
       'become new CRM fields, nothing is dropped.'],
      ['How do I work a lead? Tick its checkbox on the brand ' +
       'page; it moves to the Action Dashboard call queue and ' +
       'the feeder Already Added record. Open the calling ' +
       'sidebar, call, save the outcome — follow-ups book ' +
       'themselves into Calendar and Tasks.'],
      ['How do emails work? CRM Menu \u2192 Send a brand ' +
       'email\u2026 shows the exact template with a live ' +
       'preview. Subject and message are editable for that ' +
       'send; untouched sends the template exactly.'],
      ['Where are my settings? The Settings sheet: brands, ' +
       'working hours, call length, dropdown lists, template ' +
       'links and exclusions — checkboxes and dropdowns, ' +
       'no code.'],
      ['Can I see this page again? CRM Menu \u2192 Show ' +
       'Welcome page, any time.'],
      [''],
      ['Guides and source (public, brand-agnostic):'],
      ['=HYPERLINK("https://github.com/Marshallsbest/' +
       'AppsScript-Sheets-Templated-CRM","Open the project guide")']
    ];
    rows = rows.concat(_settingHelpRows_());
    sh.getRange(1, 1, rows.length, 1).setValues(rows);
    sh.setColumnWidth(1, 720);
    sh.getRange(1, 1, rows.length, 1).setWrap(true);
    sh.getRange(1, 1).setFontSize(20).setFontWeight('bold');
    var welcome = sh;
    [4, 8, 12, 18].forEach(function (r) {
      welcome.getRange(r, 1).setFontWeight('bold');
    });
  }
  var hasGuide = _rows_(sh).some(function (r) {
    return _norm_(r[0]) === 'SETTINGS GUIDE';
  });
  if (!hasGuide) {
    var help = _settingHelpRows_();
    var at = sh.getLastRow() + 1;
    sh.getRange(at, 1, help.length, 1).setValues(help);
    sh.getRange(at, 1, help.length, 1).setWrap(true);
  }
  try { ss.setActiveSheet(sh); ss.moveActiveSheet(0); } catch (e) {}
  if (visible) {
    sh.showSheet();
    try { sh.activate(); } catch (e) {}
  } else if (!sh.isSheetHidden()) {
    sh.hideSheet();
  }
  return { ok: true };
}

/**
 * @function setTabVisibilityForFirstRun
 * @description First-run sheet visibility: while first run is pending only Welcome is visible and every other sheet is hidden; when setup completes the role sheets are exposed and Welcome hides. On a feeder, working spreadsheet's sheets stay hidden. Sheets are never deleted.
 * @param {string} spreadsheetId  ID of the spreadsheet (from the bound wrapper)
 * @param {boolean} firstRun  true while first run is pending for this person
 * @returns {OkResult} { ok }
 */
function setTabVisibilityForFirstRun(spreadsheetId, firstRun) {
  var ss = _ss_(spreadsheetId);
  ensureWelcomeSheet(spreadsheetId, firstRun);
  var role = getRole(spreadsheetId);
  ss.getSheets().forEach(function (sh) {
    var name = sh.getName();
    if (name === 'Welcome') return;
    if (firstRun) {
      if (!sh.isSheetHidden()) sh.hideSheet();
    } else if (role === 'feeder' &&
        ['Action Dashboard', 'CRM', 'CRM Sync'].indexOf(name) >= 0) {
      if (!sh.isSheetHidden()) sh.hideSheet();
    } else if (sh.isSheetHidden()) {
      sh.showSheet();
    }
  });
  return { ok: true };
}

/**
 * @function runSetup
 * @description First-open setup. Stores the role (and brands / feeder brand / working-sheet URL when given), builds the role sheets, seeds Template Links on a working sheet, and stamps SETUP_COMPLETE. With opts.wipe, data is cleared to headers first (transfer to a new rep).
 * @param {string} spreadsheetId  ID of the spreadsheet (from the bound wrapper)
 * @param {SheetRole} role  'working' or 'feeder'
 * @param {SetupOptions} [opts]  { brands, feederBrand, workingSheetUrl, wipe }
 * @returns {SetupResult} { ok, role, url }
 */
function runSetup(spreadsheetId, role, opts) {
  opts = opts || {};
  var ss = _ss_(spreadsheetId);
  ensureSettings(ss);
  if (opts.wipe) wipeForTransfer(ss);
  setSetting(spreadsheetId, 'SHEET_ROLE', role);
  if (opts.brands) setBrands(spreadsheetId, opts.brands);
  if (role === 'feeder') {
    if (opts.feederBrand) {
      setSetting(spreadsheetId, 'FEEDER_BRAND', opts.feederBrand);
      if (!opts.brands) setBrands(spreadsheetId, [opts.feederBrand]);
    }
    if (opts.workingSheetUrl) {
      setSetting(spreadsheetId, 'WORKING_SHEET_URL', opts.workingSheetUrl);
    }
    setupFeederTabs(ss);
  } else {
    setupWorkingTabs(ss);
    seedTemplateLinks(ss);
  }
  setSetting(spreadsheetId, 'SETUP_COMPLETE', 'TRUE');
  setSetting(spreadsheetId, 'BLUEPRINT_VERSION', BLUEPRINT_VERSION);
  return { ok: true, role: role, url: ss.getUrl() };
}

/**
 * @function wipeForTransfer
 * @description Clears a sheet copy for transfer to another salesperson: Settings values cleared except SHEET_ROLE and rows whose Copy? box is ticked, brand-bearing Settings tables (Template Links, Feeder URLs, Brand Industry Exclusions, Brands list) cleared, every other sheet cleared to headers except the Field Map (standardized data, carries over intact), SETUP_COMPLETE reset so first-open setup runs again.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss  the spreadsheet
 * @returns {void}
 */
function wipeForTransfer(ss) {
  var settings = _sheet_(ss, SETTINGS_SHEET);
  if (settings) {
    var rows = _rows_(settings);
    rows.forEach(function (r, i) {
      if (r[2] !== true && _norm_(r[0]) !== 'SHEET_ROLE') {
        (/** @type {GoogleAppsScript.Spreadsheet.Sheet} */ (settings)).getRange(i + 2, 2).clearContent();
      }
    });
  }
  if (settings && settings.getLastRow() > 1) {
    // Brand-bearing Settings tables clear too: the new owner
    // enters their own brands at setup. Template Links (W:Z),
    // Feeder URLs (AB:AC), Brand Industry Exclusions (AH:AI),
    // and the mirrored Brands list column.
    var wipeRows = settings.getLastRow() - 1;
    [23, 28, 34].forEach(function (col) {
      var width = col === 23 ? 4 : 2;
      if ((/** @type {GoogleAppsScript.Spreadsheet.Sheet} */ (settings)).getMaxColumns() >= col + width - 1) {
        (/** @type {GoogleAppsScript.Spreadsheet.Sheet} */ (settings)).getRange(2, col, wipeRows, width).clearContent();
      }
    });
    var brandCol = _headers_(settings).indexOf('Brands');
    if (brandCol >= 0) {
      (/** @type {GoogleAppsScript.Spreadsheet.Sheet} */ (settings)).getRange(2, brandCol + 1, wipeRows, 1)
        .clearContent();
    }
  }
  ss.getSheets().forEach(function (sh) {
    var name = sh.getName();
    if (name === SETTINGS_SHEET || name === 'Field Map' ||
        name === 'Welcome') return;
    if (sh.getLastRow() > 1) {
      sh.getRange(2, 1, sh.getLastRow() - 1,
        Math.max(sh.getLastColumn(), 1)).clearContent();
    }
  });
  setSetting(ss.getId(), 'SETUP_COMPLETE', 'FALSE');
}

/* ---------------- Creation (create menu) ----------------
 * Copies this template spreadsheet (bound script and library pin
 * travel with a Drive copy), sets the role, wipes data to headers.
 */
/**
 * @function createSheetFromTemplate
 * @description Create-menu sheet creation: Drive-copies this template spreadsheet (bound script and library pin travel with the copy), wipes it to headers, runs setup for the chosen role, and — for a feeder created from a working sheet — records its URL against the brand, adds the brand to the USER_BRANDS settings list if new, and creates its brand page and Template Links rows.
 * @param {string} spreadsheetId  ID of the spreadsheet (from the bound wrapper)
 * @param {SheetRole} role  'working' or 'feeder'
 * @param {string} name  name for the new spreadsheet
 * @param {CreateSheetOptions} [opts]  { brands, feederBrand }
 * @returns {CreateSheetResult} { ok, id, url, role } of the new sheet
 */
function createSheetFromTemplate(spreadsheetId, role, name, opts) {
  opts = opts || {};
  var ss = _ss_(spreadsheetId);
  var copy = DriveApp.getFileById(ss.getId()).makeCopy(name);
  var copyId = copy.getId();
  var copySs = SpreadsheetApp.openById(copyId);
  ensureSettings(copySs);
  wipeForTransfer(copySs);
  runSetup(copyId, role, {
    brands: opts.brands || (role === 'feeder'
      ? (opts.feederBrand || '')
      : getSetting(spreadsheetId, 'USER_BRANDS')),
    feederBrand: opts.feederBrand || '',
    workingSheetUrl: role === 'feeder' ? ss.getUrl() : ''
  });
  if (role === 'feeder' && opts.feederBrand) {
    setFeederUrl(spreadsheetId, opts.feederBrand, copySs.getUrl());
    if (getRole(spreadsheetId) === 'working') {
      // A new feeder brand joins the settings list and gets its
      // brand page + template rows — no code edit for a future
      // brand. Feeder URL saved first so the page import is live.
      addBrand(spreadsheetId, opts.feederBrand);
      ensureBrandPage(ss, _norm_(opts.feederBrand));
      seedTemplateLinks(ss);
    }
  }
  return { ok: true, id: copyId, url: copySs.getUrl(), role: role };
}

/* ---------------- Follow-up slot finder ----------------
 * First free slot of the ticked call length inside working-hours
 * windows, searching 14 days, checked against the default calendar.
 */
/**
 * @function _parseTime_
 * @description Parses an HH:MM time into minutes after midnight; unparseable gives null.
 * @param {CellValue} s  time text, e.g. 09:30
 * @returns {number|null} minutes after midnight, or null
 */
function _parseTime_(s) {
  var m = _norm_(s).match(/^(\d{1,2}):(\d{2})/);
  return m ? (+m[1]) * 60 + (+m[2]) : null;
}
/**
 * @function getWorkingHours
 * @description Reads the working-hours table (Settings N:R) into per-day start/lunch/end minutes.
 * @param {string} spreadsheetId  ID of the spreadsheet (from the bound wrapper)
 * @returns {WorkingHours} map of day name to { start, lunchStart, lunchStop, end } in minutes
 */
function getWorkingHours(spreadsheetId) {
  var ss = _ss_(spreadsheetId);
  var sh = _sheet_(ss, SETTINGS_SHEET);
  /** @type {WorkingHours} */
  var out = {};
  if (!sh) return out;
  sh.getRange(2, 14, 7, 5).getValues().forEach(function (r) {
    out[_norm_(r[0])] = {
      start: _parseTime_(r[1]), lunchStart: _parseTime_(r[2]),
      lunchStop: _parseTime_(r[3]), end: _parseTime_(r[4])
    };
  });
  return out;
}
/**
 * @function getCallLengthMinutes
 * @description Returns the ticked call length from Settings (T:U) in minutes, defaulting to 30.
 * @param {string} spreadsheetId  ID of the spreadsheet (from the bound wrapper)
 * @returns {number} call length in minutes
 */
function getCallLengthMinutes(spreadsheetId) {
  var ss = _ss_(spreadsheetId);
  var sh = _sheet_(ss, SETTINGS_SHEET);
  if (sh) {
    var rows = sh.getRange(2, 20, 10, 2).getValues();
    for (var i = 0; i < rows.length; i++) {
      if (rows[i][1] === true) {
        var mins = _parseTime_(rows[i][0]);
        if (mins) return mins;
      }
    }
  }
  return 30;
}
/**
 * @function findNextSlot
 * @description Finds the first free slot of the ticked call length inside working-hours windows (lunch excluded), searching 14 days in 15-minute steps, offering a slot that starts exactly at the cursor when it is free against the default calendar.
 * @param {string} spreadsheetId  ID of the spreadsheet (from the bound wrapper)
 * @param {Date|string|null} [fromDate]  earliest start; defaults to now
 * @returns {FollowUpSlot|null} { start, end, minutes } as ISO strings, or null when nothing is free
 */
function findNextSlot(spreadsheetId, fromDate) {
  var hours = getWorkingHours(spreadsheetId);
  var len = getCallLengthMinutes(spreadsheetId);
  var dayNames = ['Sunday', 'Monday', 'Tuesday', 'Wednesday',
    'Thursday', 'Friday', 'Saturday'];
  var cal = CalendarApp.getDefaultCalendar();
  var cursor = fromDate ? new Date(fromDate) : new Date();
  cursor.setSeconds(0, 0);
  for (var d = 0; d < 14; d++) {
    var day = new Date(cursor.getFullYear(), cursor.getMonth(),
      cursor.getDate() + d);
    var h = hours[dayNames[day.getDay()]];
    if (!h || h.start == null || h.end == null) continue;
    var windows = [[h.start, h.lunchStart != null ? h.lunchStart : h.end],
                   [h.lunchStop != null ? h.lunchStop : h.end, h.end]];
    var events = cal.getEventsForDay(day).map(function (ev) {
      return [ev.getStartTime().getTime(), ev.getEndTime().getTime()];
    });
    for (var w = 0; w < windows.length; w++) {
      var t = windows[w][0];
      while (t + len <= windows[w][1]) {
        var start = new Date(day.getFullYear(), day.getMonth(),
          day.getDate(), Math.floor(t / 60), t % 60);
        var end = new Date(start.getTime() + len * 60000);
        if (start >= cursor) {
          var clash = events.some(function (ev) {
            return start.getTime() < ev[1] && end.getTime() > ev[0];
          });
          if (!clash) return { start: start.toISOString(),
                                end: end.toISOString(),
                                minutes: len };
        }
        t += 15;
      }
    }
  }
  return null;
}
/**
 * @function followUpDateFor
 * @description Converts a follow-up pick (e.g. Callback tomorrow) into a target date/time using the Follow-up durations list; unknown or Custom picks give an empty string.
 * @param {string} spreadsheetId  ID of the spreadsheet (from the bound wrapper)
 * @param {string} label  follow-up option label
 * @returns {string} ISO date/time, or empty string
 */
function followUpDateFor(spreadsheetId, label) {
  var options = getList(spreadsheetId, 'Follow-up options');
  var durations = getList(spreadsheetId, 'Follow-up durations (hours)');
  var i = options.indexOf(label);
  if (i < 0 || durations[i] === '' || durations[i] == null) return '';
  var hours = Number(durations[i]);
  if (!hours) return '';
  return new Date(Date.now() + hours * 3600000).toISOString();
}
