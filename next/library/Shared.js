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
 * @param {number} [maxCols]  optional column cap (narrow reads)
 * @returns {SheetRow[]} row values, empty when the sheet has no data rows
 */
function _rows_(sheet, maxCols) {
  if (!sheet || sheet.getLastRow() < 2) return [];
  var cols = Math.max(sheet.getLastColumn(), 1);
  if (maxCols) cols = Math.min(cols, maxCols);
  return sheet.getRange(2, 1, sheet.getLastRow() - 1,
    cols).getValues();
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
/**
 * @function _formatPhoneDisplay_
 * @description Display-only standard phone format (Luke, Dec 29): North American numbers read (913) 268-3427 wherever a phone is shown — calling sidebar, dashboard form and queue, Today. Stored digits are never changed by this; non-North-American or short numbers are left exactly as readable as they arrived.
 * @param {CellValue|undefined} v  stored phone value
 * @returns {string} formatted display phone, or the original trimmed value
 */
function _formatPhoneDisplay_(v) {
  var raw = _norm_(v);
  if (!raw) return '';
  var digits = raw.replace(/\D/g, '');
  if (digits.length === 11 && digits.charAt(0) === '1') {
    digits = digits.slice(1);
  }
  if (digits.length !== 10) return raw;
  return '(' + digits.slice(0, 3) + ') ' + digits.slice(3, 6) +
    '-' + digits.slice(6);
}

/* ---------------- Settings ----------------
 * Layout: A:C key/value/copy-checkbox. Lists from column E.
 * Working hours N:R, call length T:U, Template Links W:Z,
 * Feeder URLs AB:AC. Tables found by header text where practical.
 */
var SETTINGS_SHEET = 'Settings';
var LIST_START_COL = 5; // E

/**
 * @function ensureSettings
 * @description Creates/repairs the Settings sheet: Setting/Value/Copy? table seeded from SETTINGS_SEED, dropdown lists from column E (Brands column mirrored from USER_BRANDS), working-hours table (N:R), call-length table (T:U), Template Links headers (W:AA, AA = Approved stamp), Feeder URL table (AB:AC), Brand Industry Exclusions headers (AH:AI), Call to Actions table (AK:AO), and — on a working spreadsheet only — the Dashboard Header Location table (AD:AF). Existing values are never overwritten; missing pieces only are seeded.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss  the spreadsheet
 * @returns {GoogleAppsScript.Spreadsheet.Sheet} the Settings sheet
 */
function ensureSettings(ss) {
  var sh = _ensureSheet_(ss, SETTINGS_SHEET);
  // One header-row read for every table check below (was ~15
  // single-cell getValue calls; behaviour identical).
  var headerRow = sh.getRange(1, 1, 1,
    Math.max(sh.getMaxColumns(), 41)).getValues()[0];
  /**
   * @param {number} col  1-based column
   * @returns {string} normalised header text
   */
  var hdr = function (col) { return _norm_(headerRow[col - 1]); };
  if (hdr(1) !== 'Setting') {
    sh.getRange(1, 1, 1, 3).setValues([['Setting', 'Value', 'Copy?']])
      .setFontWeight('bold');
  }
  /** @type {Object.<string, number>} */
  var existing = {};
  var settingRows = _rows_(sh, 2);
  settingRows.forEach(function (r, i) {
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
  // Dropdown lists, one column each from E, in fixed
  // SETTINGS_LIST_ORDER so columns never shift. The retired
  // 'New Status options' slot (H) is never seeded or rewritten
  // (Luke, Dec 28) — existing values there stay untouched.
  SETTINGS_LIST_ORDER.forEach(function (name, i) {
    if (name === 'New Status options') return;
    var col = LIST_START_COL + i;
    if (hdr(col) === name) return;
    sh.getRange(1, col).setValue(name).setFontWeight('bold');
    var vals = SEED_LISTS[name].map(function (v) { return [v]; });
    if (vals.length) sh.getRange(2, col, vals.length, 1).setValues(vals);
  });
  // Working hours N:R (col 14), call length T:U (col 20).
  if (hdr(14) !== 'Day') {
    sh.getRange(1, 14, 1, 5).setValues([['Day', 'Start of Day',
      'Lunch Start', 'Lunch Stop', 'End of Day']]).setFontWeight('bold');
    sh.getRange(2, 14, WORKING_HOURS_DEFAULTS.length, 5)
      .setValues(WORKING_HOURS_DEFAULTS);
  }
  if (hdr(20) !== 'Call time') {
    sh.getRange(1, 20, 1, 2).setValues([['Call time', 'Reserved']])
      .setFontWeight('bold');
    sh.getRange(2, 20, CALL_LENGTH_DEFAULTS.length, 2)
      .setValues(CALL_LENGTH_DEFAULTS);
    sh.getRange(2, 21, CALL_LENGTH_DEFAULTS.length, 1)
      .insertCheckboxes();
  }
  // Template Links W:AA (col 23): Brand | Key | Link |
  // Subject | Approved (AA, Luke Dec 25 — the ready-to-go
  // stamp; only approved templates are offered or sent).
  // Feeder URLs AB:AC (col 28).
  if (hdr(23) !== 'Brand') {
    sh.getRange(1, 23, 1, 5)
      .setValues([['Brand', 'Key', 'Link', 'Subject',
        'Approved']])
      .setFontWeight('bold');
  } else if (hdr(27) !==
      'Approved') {
    sh.getRange(1, 27).setValue('Approved')
      .setFontWeight('bold');
  }
  // Dashboard Header Location table at AD:AF (cols 30-32) —
  // WORKING sheet only: it positions fields on the Action
  // Dashboard form. Seeded once; edits win.
  var roleRow = existing['SHEET_ROLE'];
  var sheetRole = roleRow
    ? _norm_((settingRows[roleRow - 2] || [])[1]).toLowerCase()
    : '';
  if (sheetRole === 'working' && sh.getMaxColumns() < 32) {
    sh.insertColumnsAfter(sh.getMaxColumns(),
      32 - sh.getMaxColumns());
  }
  if (sheetRole === 'working' &&
      hdr(30) !== 'Dashboard Headers') {
    sh.getRange(1, 30, 1, 3).setValues(
      [['Dashboard Headers', 'Location', 'Field Position']])
      .setFontWeight('bold');
    sh.getRange(2, 30, DASHBOARD_HEADER_LOCATION.length, 3)
      .setValues(DASHBOARD_HEADER_LOCATION);
  }
  if (hdr(28) !== 'Feeder Brand') {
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
  if (hdr(34) !== 'Excluded Brand') {
    sh.getRange(1, 34, 1, 2)
      .setValues([['Excluded Brand', 'Excluded Industry']])
      .setFontWeight('bold');
  }
  // Call to Actions AK:AO (cols 37-41): expandable per-brand
  // library of named buttons (Luke, Dec 24) — CTA Brand |
  // CTA Title | Button Text | Link | Colour. Titles feed the
  // Send email call-to-action dropdown; rows are added in the
  // Call to actions designer, never in code.
  if (sh.getMaxColumns() < 41) {
    sh.insertColumnsAfter(sh.getMaxColumns(),
      41 - sh.getMaxColumns());
  }
  if (hdr(37) !== 'CTA Brand') {
    sh.getRange(1, 37, 1, 5)
      .setValues([['CTA Brand', 'CTA Title', 'Button Text',
        'Link', 'Colour']]).setFontWeight('bold');
  }
  _syncBrandListColumn_(sh);
  sh.setFrozenRows(1);
  try { linkSettingsToWelcome_(ss); } catch (e) {}
  return sh;
}

/**
 * @function _refreshPlaceholderReference_
 * @description Refreshes the SHARED placeholder reference table on Settings (AQ:AS — Placeholder | Fills with | Comes from; AP and AT stay blank separators beside the Call to Actions table AK:AO): shared tokens beside the lead field or Settings key each comes from (Luke, Dec 28). Brand-specific tokens ([BRAND_LINK]/[AFFILIATE_LINK]/[BRAND_LOGO]) are deliberately absent here and in the dialogue's general reference — they are listed on each brand card beside their fields (Luke, Dec 28: anything brand-specific stays in the brand cards); the sheet table follows the same split so the general Settings area carries shared settings only. Runs on every dashboard load (prepareWorking) and at setup (runSetup) so it can never drift from the code; writes only when the table differs, only inside AQ:AS, and clears the three legacy brand rows older versions wrote below the shared table, so nothing outside its columns is touched.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss  the spreadsheet
 * @returns {boolean} true when the table was rewritten, false when already current
 */
function _refreshPlaceholderReference_(ss) {
  var sh = _ensureSheet_(ss, SETTINGS_SHEET);
  // AQ:AS (cols 43-45): first free table slot after Call to
  // Actions AK:AO, with AP as a blank separator column.
  if (sh.getMaxColumns() < 45) {
    sh.insertColumnsAfter(sh.getMaxColumns(),
      45 - sh.getMaxColumns());
  }
  var expected = [['Placeholder', 'Fills with', 'Comes from']]
    .concat(PLACEHOLDER_REFERENCE);
  // Older versions appended the three brand rows below the
  // shared table; pad to that legacy height so a refresh
  // clears them instead of leaving stale brand rows behind.
  var height = Math.max(expected.length,
    expected.length + BRAND_PLACEHOLDER_REFERENCE.length);
  while (expected.length < height) expected.push(['', '', '']);
  var current = sh.getRange(1, 43, expected.length, 3)
    .getValues();
  var same = expected.every(function (row, i) {
    return row.every(function (cell, j) {
      return _norm_(current[i][j]) === cell;
    });
  });
  if (same) return false;
  sh.getRange(1, 43, expected.length, 3).setValues(expected);
  sh.getRange(1, 43, 1, 3).setFontWeight('bold');
  return true;
}

/**
 * @function _cacheGetJson_
 * @description Reads a JSON value from CacheService (speed round, Luke Dec 29: predict, preload, cache). Any cache failure is a miss, never an error.
 * @param {string} key  cache key
 * @returns {*} parsed value, or null on miss/failure
 */
function _cacheGetJson_(key) {
  try {
    var raw = CacheService.getScriptCache().get(key);
    return raw ? JSON.parse(raw) : null;
  } catch (e) { return null; }
}
/**
 * @function _cachePutJson_
 * @description Stores a JSON value in CacheService for a short TTL; oversized or failing puts are ignored (cache is an accelerator, never the record).
 * @param {string} key  cache key
 * @param {*} value  JSON-serializable value
 * @param {number} seconds  time to live in seconds
 * @returns {void}
 */
function _cachePutJson_(key, value, seconds) {
  try {
    var raw = JSON.stringify(value);
    if (raw && raw.length < 95000) {
      CacheService.getScriptCache().put(key, raw, seconds || 90);
    }
  } catch (e) {}
}
/**
 * @function _invalidateCaches_
 * @description Drops every cached opening state for one spreadsheet after a mutation, so preloaded Settings/email/Today state can never go stale behind a save (Luke, Dec 29).
 * @param {string} spreadsheetId  ID of the spreadsheet
 * @returns {void}
 */
function _invalidateCaches_(spreadsheetId) {
  try {
    var id = String(spreadsheetId || '');
    CacheService.getScriptCache().removeAll([
      'mscrm:settings:' + id, 'mscrm:send:' + id,
      'mscrm:today:' + id, 'mscrm:theme:' + id]);
  } catch (e) {}
}

/**
 * @function _batchGetValues_
 * @description Advanced Sheets batchGet for scattered ranges in one call (speed round); returns null when the advanced service is unavailable so callers fall back to ordinary reads.
 * @param {string} spreadsheetId  spreadsheet ID
 * @param {string[]} ranges  A1 ranges
 * @returns {Array<Array<CellValue[]>>|null} values per range, or null
 */
function _batchGetValues_(spreadsheetId, ranges) {
  try {
    if (typeof Sheets === 'undefined' || !Sheets.Spreadsheets ||
        !Sheets.Spreadsheets.Values) return null;
    var res = Sheets.Spreadsheets.Values.batchGet(spreadsheetId,
      { ranges: ranges });
    return (res.valueRanges || []).map(function (v) {
      return v.values || []; });
  } catch (e) { return null; }
}
/**
 * @function _batchUpdateValues_
 * @description Advanced Sheets batchUpdate for scattered cell writes in one call; false when unavailable so callers fall back to ordinary writes.
 * @param {string} spreadsheetId  spreadsheet ID
 * @param {Array<{range: string, values: CellValue[][]}>} data  value ranges to write
 * @returns {boolean} true when written via batchUpdate
 */
function _batchUpdateValues_(spreadsheetId, data) {
  try {
    if (typeof Sheets === 'undefined' || !Sheets.Spreadsheets ||
        !Sheets.Spreadsheets.Values || !data.length) return false;
    Sheets.Spreadsheets.Values.batchUpdate(
      { valueInputOption: 'USER_ENTERED', data: data },
      spreadsheetId);
    return true;
  } catch (e) { return false; }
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
  _rows_(sh, 2).forEach(function (r) {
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
  var rows = _rows_(sh, 2);
  for (var i = 0; i < rows.length; i++) {
    if (_norm_(rows[i][0]) === key) {
      sh.getRange(i + 2, 2).setValue(value);
      _invalidateCaches_(spreadsheetId);
      return true;
    }
  }
  var row = Math.max(sh.getLastRow(), 1) + 1;
  sh.getRange(row, 1, 1, 3).setValues([[key, value, false]]);
  sh.getRange(row, 3).insertCheckboxes();
  _invalidateCaches_(spreadsheetId);
  return true;
}
/**
 * @function saveYourDetails
 * @description Saves the owner's personal details (Your details dialogue) into Settings: full name, mobile, email, company, company address, company phone, website, booking link and tagline — the values email sign-offs and placeholders fill from. Light validation only: a non-blank email must look like an email address and a non-blank phone must contain at least seven digits; anything refused saves nothing. Blank fields clear their setting.
 * @param {string} spreadsheetId  ID of the spreadsheet (from the bound wrapper)
 * @param {YourDetails} details  personal details from the dialogue
 * @returns {SaveYourDetailsResult} { ok } or { ok: false, message }
 */
function saveYourDetails(spreadsheetId, details) {
  var d = details || {};
  var email = _norm_(d.email);
  if (email && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) {
    return { ok: false,
      message: 'That email address does not look complete ' +
        '(it should look like you@example.com). Nothing saved.' };
  }
  var phones = [['mobile', _norm_(d.mobile)],
    ['company phone', _norm_(d.companyPhone)]];
  for (var i = 0; i < phones.length; i++) {
    if (phones[i][1] &&
        phones[i][1].replace(/\D/g, '').length < 7) {
      return { ok: false,
        message: 'That ' + phones[i][0] + ' number looks too ' +
          'short. Nothing saved.' };
    }
  }
  setSetting(spreadsheetId, 'USER_FULLNAME', _norm_(d.fullName));
  setSetting(spreadsheetId, 'USER_MOBILE', _norm_(d.mobile));
  setSetting(spreadsheetId, 'USER_EMAIL', email);
  setSetting(spreadsheetId, 'USER_COMPANY', _norm_(d.company));
  setSetting(spreadsheetId, 'USER_COMPANY_ADDRESS',
    _norm_(d.companyAddress));
  setSetting(spreadsheetId, 'USER_COMP_PHONE',
    _norm_(d.companyPhone));
  setSetting(spreadsheetId, 'USER_WEBSITE', _norm_(d.website));
  setSetting(spreadsheetId, 'BOOKING_LINK', _norm_(d.bookingLink));
  setSetting(spreadsheetId, 'TAGLINE', _norm_(d.tagline));
  return { ok: true };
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
 * @description Returns the USER_BRANDS setting split into a clean brand list. This settings list is the single source of brands: entered at setup, extended as feeder spreadsheets are added.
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
 * @function _roleFromTitle_
 * @description Backup role signal only: a spreadsheet title containing "Feeder" (any case) means feeder. Settings SHEET_ROLE is the record, stamped at creation, so renaming a spreadsheet never changes its role; the title is consulted only when that setting is missing or invalid, and the inferred role is then stamped back into Settings.
 * @param {string} title  spreadsheet title
 * @returns {string} 'feeder' when the title says so, else empty string
 */
function _roleFromTitle_(title) {
  return /feeder/i.test(String(title || '')) ? 'feeder' : '';
}
/**
 * @function _brandSettingKey_
 * @description Settings-key fragment for a brand: upper-case, every run of non-alphanumerics collapsed to one underscore, edge underscores trimmed (Brand One -> BRAND_ONE). Per-brand settings are BRAND_<KEY>_*, FOOTER_<KEY>, SENDER_<KEY> and friends.
 * @param {string} brand  brand name
 * @returns {string} key fragment, possibly empty for a punctuation-only name
 */
function _brandSettingKey_(brand) {
  return _norm_(brand).toUpperCase()
    .replace(/[^A-Z0-9]+/g, '_').replace(/^_+|_+$/g, '');
}
/**
 * @function _validHexColor_
 * @description Returns the value normalised to #rrggbb when it is a hex colour in any form the colour fields accept (#RRGGBB, RRGGBB, #RGB or RGB — Luke, Dec 30: a stored variant must not fall back or open a picker black), otherwise the fallback — appearance and brand colours are validated before they reach CSS or sheet backgrounds.
 * @param {CellValue} value  candidate colour
 * @param {string} fallback  colour to use when invalid/blank
 * @returns {string} a valid hex colour
 */
function _validHexColor_(value, fallback) {
  var m = _norm_(value).match(/^#?([0-9a-fA-F]{3}|[0-9a-fA-F]{6})$/);
  if (!m) return fallback;
  var h = m[1].toLowerCase();
  if (h.length === 3) h = h[0] + h[0] + h[1] + h[1] + h[2] + h[2];
  return '#' + h;
}
/**
 * @function _brandProfileFromSettings_
 * @description Builds one brand card (BrandProfile) from a Settings map: industry, logo, primary/secondary colours, brand page and affiliate links from BRAND_<KEY>_* values. A brand with no saved primary colour inherits the legacy USER_BRAND_COLOR (migration, Luke Dec 28), so existing spreadsheets keep their colour until the card is saved. Feeder URL and CTA list are attached by the caller (read-only views).
 * @param {SettingsMap} settings  Settings key/value map
 * @param {string} brand  brand name
 * @param {string} feederUrl  connected feeder URL, '' when none
 * @param {CallToAction[]} ctas  saved call to actions for the brand
 * @returns {BrandProfile} the brand card
 */
function _brandProfileFromSettings_(settings, brand, feederUrl,
    ctas) {
  var key = _brandSettingKey_(brand);
  var prefix = 'BRAND_' + key + '_';
  return {
    originalName: brand,
    name: brand,
    industry: settings[prefix + 'INDUSTRY'] || '',
    logo: settings[prefix + 'LOGO'] || '',
    primaryColor: _validHexColor_(
      settings[prefix + 'PRIMARY_COLOR'] ||
        settings['USER_BRAND_COLOR'], '#4a5568'),
    secondaryColor: _validHexColor_(
      settings[prefix + 'SECONDARY_COLOR'], '#f3f0ea'),
    link: settings[prefix + 'LINK'] || '',
    affiliateLink: settings[prefix + 'AFFILIATE_LINK'] || '',
    fromName: settings[prefix + 'FROM_NAME'] || '',
    feederUrl: feederUrl || '',
    connected: !!_norm_(feederUrl),
    ctas: ctas || []
  };
}
/**
 * @function getBrandProfile
 * @description Reads one brand's card values (industry, logo, colours, links) from Settings, with its connected feeder URL. Used by placeholders, designers, feeder compile (industry inheritance) and the Settings dialogue.
 * @param {string} spreadsheetId  ID of the spreadsheet (from the bound wrapper)
 * @param {string} brand  brand name
 * @returns {BrandProfile} the brand card (ctas empty here; the Settings state fills them)
 */
function getBrandProfile(spreadsheetId, brand) {
  return _brandProfileFromSettings_(getSettings(spreadsheetId),
    brand, getFeederUrl(spreadsheetId, brand), []);
}
/**
 * @function _setSettingsBatch_
 * @description Writes many Settings key/value pairs in one pass: existing keys update in place, new keys append below the table (Copy? unticked, checkbox inserted). One narrow read for the whole batch instead of a read per setting.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss  the spreadsheet
 * @param {Object.<string, CellValue>} values  setting key to value
 * @returns {number} number of settings written
 */
function _setSettingsBatch_(ss, values) {
  var sh = _sheet_(ss, SETTINGS_SHEET) || ensureSettings(ss);
  /** @type {Object.<string, number>} */
  var rowsByKey = {};
  _rows_(sh, 2).forEach(function (r, i) {
    if (_norm_(r[0])) rowsByKey[_norm_(r[0])] = i + 2;
  });
  var nextRow = Math.max(sh.getLastRow(), 1) + 1;
  var written = 0;
  Object.keys(values || {}).forEach(function (key) {
    var row = rowsByKey[key];
    if (row) {
      sh.getRange(row, 2).setValue(values[key]);
    } else {
      sh.getRange(nextRow, 1, 1, 3)
        .setValues([[key, values[key], false]]);
      sh.getRange(nextRow, 3).insertCheckboxes();
      rowsByKey[key] = nextRow;
      nextRow++;
    }
    written++;
  });
  return written;
}
/**
 * @function _settingsListColumn_
 * @description Finds a dropdown-list column on Settings by its row-1 header text (1-based), or 0 when the list column is absent. Columns are found by header, never assumed, so the retired New Status column can keep its slot without shifting anything.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sh  Settings sheet
 * @param {string} name  list name as it appears in row 1
 * @returns {number} 1-based column, or 0
 */
function _settingsListColumn_(sh, name) {
  var headers = _headers_(sh);
  for (var i = 0; i < headers.length; i++) {
    if (_norm_(headers[i]) === name) return i + 1;
  }
  return 0;
}
/**
 * @function _writeSettingsList_
 * @description Replaces one dropdown list's values under its Settings header, clearing stale entries below the new list. Only that list's column is touched; neighbouring lists (and the retired New Status column) are left exactly as they are.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sh  Settings sheet
 * @param {string} name  list name as it appears in row 1
 * @param {Array<string|number>} values  new list values in order
 * @returns {boolean} true when the column was found and written
 */
function _writeSettingsList_(sh, name, values) {
  var col = _settingsListColumn_(sh, name);
  if (!col) return false;
  var oldCount = Math.max(sh.getLastRow() - 1, 0);
  var clearCount = Math.max(oldCount, values.length);
  if (clearCount > 0) {
    sh.getRange(2, col, clearCount, 1).clearContent();
  }
  if (values.length) {
    sh.getRange(2, col, values.length, 1)
      .setValues(values.map(function (v) { return [v]; }));
  }
  return true;
}
/**
 * @function getSettingsDialogueState
 * @description Lightweight opening state for the Settings dialogue (Luke, Dec 28 — users should only need the leads page and dashboard; every setting is edited here, never by hunting the Settings sheet): Your details, brand cards (name, industry dropdown value, logo, primary/secondary colours, brand page + affiliate links, connected feeder link, CTA list), working hours + call length, email defaults, appearance colours + menu name, editable dropdown lists, shared placeholder reference, brand placeholder reference (rendered on each brand card) and read-only system settings — all derived from ONE Settings grid read, no repair, no queue read.
 * @param {string} spreadsheetId  ID of the spreadsheet (from the bound wrapper)
 * @returns {SettingsDialogueState} dialogue opening state
 */
function getSettingsDialogueState(spreadsheetId) {
  var cachedState = _cacheGetJson_(
    'mscrm:settings:' + spreadsheetId);
  if (cachedState) return cachedState;
  var ss = _ss_(spreadsheetId);
  var grid = _settingsGrid_(ss);
  /** @type {SettingsMap} */
  var settings = {};
  grid.slice(1).forEach(function (r) {
    if (_norm_(r[0])) settings[_norm_(r[0])] = _norm_(r[1]);
  });
  var headers = (grid[0] || []).map(function (h) {
    return _norm_(h);
  });
  /**
   * @param {string} name  list name in Settings row 1
   * @returns {string[]} list values or seed fallback
   */
  function list(name) {
    var col = headers.indexOf(name);
    if (col < 0) {
      return (SEED_LISTS[name] || []).map(function (v) {
        return _norm_(v);
      }).filter(Boolean);
    }
    var vals = grid.slice(1).map(function (r) {
      return _norm_(r[col]);
    }).filter(Boolean);
    return vals.length ? vals
      : (SEED_LISTS[name] || []).map(function (v) {
          return _norm_(v);
        }).filter(Boolean);
  }
  var followLabels = list('Follow-up options');
  var followHours = list('Follow-up durations (hours)');
  /** @type {Object.<string, string>} */
  var feederByBrand = {};
  grid.slice(1).forEach(function (r) {
    if (_norm_(r[27]) && _norm_(r[28])) {
      feederByBrand[_key_(r[27])] = _norm_(r[28]);
    }
  });
  /** @type {Object.<string, CallToAction[]>} */
  var ctasByBrand = {};
  grid.slice(1).forEach(function (r) {
    var brand = _norm_(r[36]), title = _norm_(r[37]);
    if (!brand || !title) return;
    var k = _key_(brand);
    if (!ctasByBrand[k]) ctasByBrand[k] = [];
    ctasByBrand[k].push({ title: title, text: _norm_(r[38]),
      link: _norm_(r[39]),
      color: _validHexColor_(r[40], '#4a5568') });
  });
  var brands = _parseBrands_(settings['USER_BRANDS'] || '')
    .map(function (brand) {
      return _brandProfileFromSettings_(settings, brand,
        feederByBrand[_key_(brand)] || '',
        ctasByBrand[_key_(brand)] || []);
    });
  /** @type {SettingsHoursRow[]} */
  var hours = WORKING_HOURS_DEFAULTS.map(function (d, i) {
    var row = grid[i + 1] || [];
    return {
      day: _norm_(row[13]) || d[0],
      start: _norm_(row[14]), lunchStart: _norm_(row[15]),
      lunchStop: _norm_(row[16]), end: _norm_(row[17])
    };
  });
  var callLength = 30;
  for (var i = 1; i < grid.length; i++) {
    if (grid[i][20] === true) {
      var mins = _parseTime_(grid[i][19]);
      if (mins) { callLength = mins; break; }
    }
  }
  var state = {
    details: {
      fullName: settings['USER_FULLNAME'] || '',
      mobile: settings['USER_MOBILE'] || '',
      email: settings['USER_EMAIL'] || '',
      company: settings['USER_COMPANY'] || '',
      companyAddress: settings['USER_COMPANY_ADDRESS'] || '',
      companyPhone: settings['USER_COMP_PHONE'] || '',
      website: settings['USER_WEBSITE'] || '',
      bookingLink: settings['BOOKING_LINK'] || '',
      tagline: settings['TAGLINE'] || '',
      tutorialVideoUrl: settings['TUTORIAL_VIDEO_URL'] || ''
    },
    brands: brands,
    industries: list('Industries'),
    lists: {
      status: list('Status options'),
      followUp: followLabels.map(function (label, i) {
        return { label: label, hours: followHours[i] || '' };
      }),
      checkboxFields: list('Checkbox fields')
    },
    hours: hours,
    callLengthMinutes: callLength,
    appearance: {
      bgColor: _validHexColor_(settings['SHEET_BG_COLOR'],
        '#ededed'),
      cardColor: _validHexColor_(settings['FORM_CELL_COLOR'],
        '#ffffff'),
      borderColor: _validHexColor_(settings['BORDER_COLOR'],
        '#a6a6a6'),
      menuName: settings['MENU_NAME'] || 'CRM Menu'
    },
    placeholders: PLACEHOLDER_REFERENCE,
    brandPlaceholders: BRAND_PLACEHOLDER_REFERENCE,
    system: {
      SHEET_ROLE: settings['SHEET_ROLE'] || '',
      SETUP_COMPLETE: settings['SETUP_COMPLETE'] || '',
      BLUEPRINT_VERSION: settings['BLUEPRINT_VERSION'] || '',
      FEEDER_BRAND: settings['FEEDER_BRAND'] || '',
      WORKING_SHEET_URL: settings['WORKING_SHEET_URL'] || '',
      WEBAPP_URL: settings['WEBAPP_URL'] || ''
    }
  };
  _cachePutJson_('mscrm:settings:' + spreadsheetId, state, 90);
  return state;
}
/**
 * @function _renameBrandRecords_
 * @description Migrates every brand-bearing record when a brand is renamed in the Settings dialogue: Template Links rows (W), feeder record (AB), Brand Industry Exclusions (AH), Call to Actions (AK), per-brand Settings keys (BRAND_/FOOTER_/FOOTER_DESIGN_/SENDER_<KEY> — values copied to the new key, old key cleared), and the brand page sheet itself. Lead records already saved keep the old brand name as history; the caller refuses the rename up front when the new page name is taken.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss  the working spreadsheet
 * @param {string} oldName  current brand name
 * @param {string} newName  new brand name
 * @returns {void}
 */
function _renameBrandRecords_(ss, oldName, newName) {
  var sh = /** @type {GoogleAppsScript.Spreadsheet.Sheet} */ (
    _sheet_(ss, SETTINGS_SHEET));
  if (sh && sh.getLastRow() >= 2) {
    var last = sh.getLastRow();
    [23, 28, 34, 37].forEach(function (col) {
      if (sh.getMaxColumns() < col) return;
      var vals = sh.getRange(2, col, last - 1, 1).getValues();
      vals.forEach(function (r, i) {
        if (_key_(r[0]) === _key_(oldName)) {
          sh.getRange(i + 2, col).setValue(newName);
        }
      });
    });
    var oldKey = _brandSettingKey_(oldName);
    var newKey = _brandSettingKey_(newName);
    if (oldKey && newKey && oldKey !== newKey) {
      /** @type {Object.<string, CellValue>} */
      var moved = {};
      _rows_(sh, 2).forEach(function (r) {
        var key = _norm_(r[0]);
        ['BRAND_', 'FOOTER_', 'FOOTER_DESIGN_', 'SENDER_']
          .forEach(function (prefix) {
            if (key.indexOf(prefix + oldKey) === 0 &&
                (prefix === 'BRAND_' ||
                 key === prefix + oldKey)) {
              moved[prefix + newKey +
                key.slice((prefix + oldKey).length)] = r[1];
              moved[key] = '';
            }
          });
      });
      if (Object.keys(moved).length) _setSettingsBatch_(ss, moved);
    }
  }
  var page = _sheet_(ss, oldName);
  if (page && _key_(oldName) !== _key_(newName)) {
    page.setName(newName);
  }
}
/**
 * @function _propagateBrandProfile_
 * @description Copies a brand card's profile values into its connected feeder spreadsheet's Settings (same BRAND_<KEY>_* keys), so feeder compile inherits the brand industry for new leads and the feeder carries the same colours/links. Best-effort: a feeder that cannot be opened returns a plain warning instead of failing the save.
 * @param {BrandProfile} profile  saved brand card
 * @param {string} feederUrl  connected feeder URL, '' when none
 * @returns {string} '' on success/no feeder, else a warning
 */
function _propagateBrandProfile_(profile, feederUrl) {
  if (!_norm_(feederUrl)) return '';
  try {
    var feeder = SpreadsheetApp.openById(_idFromUrl_(feederUrl));
    var prefix = 'BRAND_' + _brandSettingKey_(profile.name) + '_';
    /** @type {Object.<string, CellValue>} */
    var values = {};
    values[prefix + 'INDUSTRY'] = profile.industry;
    values[prefix + 'LOGO'] = profile.logo;
    values[prefix + 'PRIMARY_COLOR'] = profile.primaryColor;
    values[prefix + 'SECONDARY_COLOR'] = profile.secondaryColor;
    values[prefix + 'LINK'] = profile.link;
    values[prefix + 'AFFILIATE_LINK'] = profile.affiliateLink;
    values[prefix + 'FROM_NAME'] = profile.fromName || '';
    _setSettingsBatch_(feeder, values);
    return '';
  } catch (e) {
    return 'Could not copy ' + profile.name +
      ' brand details into its feeder spreadsheet (' +
      (e && /** @type {Error} */ (e).message
        ? /** @type {Error} */ (e).message : e) +
      '). New leads there keep their source industry until ' +
      'the feeder can be opened.';
  }
}
/**
 * @function saveSettingsDialogue
 * @description Saves the whole Settings dialogue in one go (Luke, Dec 28): Your details, brand cards (add a brand; rename migrates Template Links/feeder/exclusions/CTAs/per-brand settings/brand page; industry must come from the Industries list and may not be an excluded industry for that brand), working hours + call length, email defaults, appearance colours + menu name, and editable dropdown lists (Status, Follow-up with durations, Industries, Checkbox fields — never New Status, retired). Everything is validated before anything is written, so a refusal saves nothing. Brand profiles are copied into connected feeders (industry inheritance at compile), new brands gain a brand page + Template Links rows, and the dashboard form rebuilds when appearance or lists changed so colours/dropdowns re-skin immediately.
 * @param {string} spreadsheetId  ID of the spreadsheet (from the bound wrapper)
 * @param {SettingsDialoguePayload} payload  dialogue fields
 * @returns {SaveSettingsResult} { ok, message, brands, renamed, warnings }
 */
function saveSettingsDialogue(spreadsheetId, payload) {
  var p = payload || {};
  var ss = _ss_(spreadsheetId);
  var sh = ensureSettings(ss);
  var current = getSettingsDialogueState(spreadsheetId);
  /**
   * @param {string} message  plain refusal reason
   * @returns {SaveSettingsResult} refusal result
   */
  function refuse(message) {
    return { ok: false, message: message + ' Nothing saved.' };
  }
  // ---- Validate everything before writing anything. ----
  var details = p.details || {};
  var email = _norm_(details.email);
  if (email && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) {
    return refuse('That email address does not look complete ' +
      '(it should look like you@example.com).');
  }
  var phones = [['mobile', _norm_(details.mobile)],
    ['company phone', _norm_(details.companyPhone)]];
  for (var pi = 0; pi < phones.length; pi++) {
    if (phones[pi][1] &&
        phones[pi][1].replace(/\D/g, '').length < 7) {
      return refuse('That ' + phones[pi][0] +
        ' number looks too short.');
    }
  }
  var tutorialUrl = _norm_(details.tutorialVideoUrl);
  if (tutorialUrl && !/^https?:\/\//i.test(tutorialUrl)) {
    return refuse('The tutorial video link should start ' +
      'with https://.');
  }
  var industries = (p.industries || current.industries)
    .map(_norm_).filter(Boolean);
  if (!industries.length) {
    return refuse('The Industries list needs at least one entry.');
  }
  var lists = p.lists || {};
  var statusList = (lists.status || current.lists.status)
    .map(_norm_).filter(Boolean);
  if (!statusList.length) {
    return refuse('The Status list needs at least one entry.');
  }
  var followUp = lists.followUp || current.lists.followUp;
  for (var fi = 0; fi < followUp.length; fi++) {
    if (!_norm_(followUp[fi].label)) {
      return refuse('A follow-up option has no label.');
    }
    var hrs = _norm_(followUp[fi].hours);
    if (hrs && !(Number(hrs) >= 0)) {
      return refuse('Follow-up "' + followUp[fi].label +
        '" has hours that are not a number.');
    }
  }
  var checkboxFields =
    (lists.checkboxFields || current.lists.checkboxFields)
      .map(_norm_).filter(Boolean);
  var hours = p.hours || current.hours;
  for (var hi = 0; hi < hours.length; hi++) {
    var h = hours[hi];
    var times = [h.start, h.lunchStart, h.lunchStop, h.end]
      .map(_norm_);
    var parsed = times.map(function (t) {
      return t ? _parseTime_(t) : null;
    });
    if (times.some(function (t, i) {
          return !!t && parsed[i] == null;
        })) {
      return refuse(h.day + ' has a time that is not HH:MM.');
    }
    if ((parsed[0] == null) !== (parsed[3] == null)) {
      return refuse(h.day + ' needs both a start and an end ' +
        'of day, or neither (day off).');
    }
    if (parsed[0] != null && parsed[3] != null &&
        parsed[3] <= parsed[0]) {
      return refuse(h.day + ' ends before it starts.');
    }
    if ((parsed[1] == null) !== (parsed[2] == null)) {
      return refuse(h.day + ' lunch needs both a start and a ' +
        'stop, or neither.');
    }
    if (parsed[1] != null && parsed[2] != null &&
        (parsed[2] <= parsed[1] ||
         (parsed[0] != null && parsed[1] < parsed[0]) ||
         (parsed[3] != null && parsed[2] > parsed[3]))) {
      return refuse(h.day + ' lunch falls outside the day.');
    }
  }
  var callLength = Number(p.callLengthMinutes ||
    current.callLengthMinutes);
  if (!(callLength > 0) || callLength > 480) {
    return refuse('Call length must be between 1 and 480 minutes.');
  }
  var appearance = p.appearance || current.appearance;
  var bg = _validHexColor_(appearance.bgColor, '');
  var card = _validHexColor_(appearance.cardColor, '');
  var border = _validHexColor_(appearance.borderColor, '');
  if (!bg || !card || !border) {
    return refuse('Appearance colours must be hex colours ' +
      'like #EDEDED.');
  }
  var menuName = _norm_(appearance.menuName);
  if (!menuName) return refuse('The menu name cannot be blank.');
  var cards = (p.brands || current.brands).map(function (b) {
    return {
      originalName: _norm_(b.originalName),
      name: _norm_(b.name),
      industry: _norm_(b.industry),
      logo: _norm_(b.logo),
      primaryColor: _validHexColor_(b.primaryColor, ''),
      secondaryColor: _validHexColor_(b.secondaryColor, ''),
      link: _norm_(b.link),
      affiliateLink: _norm_(b.affiliateLink),
      fromName: _norm_(b.fromName),
      feederUrl: '', connected: false, ctas: []
    };
  });
  if (!cards.length) {
    return refuse('Keep at least one brand card.');
  }
  /** @type {Object.<string, boolean>} */
  var seenBrands = {};
  /** @type {Object.<string, boolean>} */
  var seenKeys = {};
  for (var bi = 0; bi < cards.length; bi++) {
    var b = cards[bi];
    if (!b.name) return refuse('A brand card has no brand name.');
    if (b.name.indexOf(',') >= 0) {
      return refuse('Brand name "' + b.name +
        '" cannot contain a comma.');
    }
    if (seenBrands[_key_(b.name)]) {
      return refuse('Two brand cards are both called "' +
        b.name + '".');
    }
    seenBrands[_key_(b.name)] = true;
    var bKey = _brandSettingKey_(b.name);
    if (!bKey || seenKeys[bKey]) {
      return refuse('Brand name "' + b.name +
        '" clashes with another brand in Settings keys.');
    }
    seenKeys[bKey] = true;
    if (!b.primaryColor || !b.secondaryColor) {
      return refuse(b.name + ' colours must be hex colours ' +
        'like #4A5568.');
    }
    if (b.industry && industries.indexOf(b.industry) < 0) {
      return refuse(b.name + ' industry "' + b.industry +
        '" is not in the Industries list.');
    }
    var excluded = getBrandIndustryExclusions(spreadsheetId,
      b.originalName || b.name);
    if (b.industry && excluded.some(function (x) {
          return _key_(x) === _key_(b.industry);
        })) {
      return refuse(b.name + ' may not be sold into ' +
        b.industry + ' (Brand Industry Exclusions). Pick ' +
        'another industry.');
    }
    var links = [['logo', b.logo], ['brand page link', b.link],
      ['affiliate link', b.affiliateLink]];
    for (var li = 0; li < links.length; li++) {
      var url = links[li][1];
      if (url && !/^(https?:\/\/|drive\.google\.com)/i
            .test(url)) {
        return refuse(b.name + ' ' + links[li][0] +
          ' should start with https:// (or be a Drive link).');
      }
    }
    var isRename = b.originalName &&
      _key_(b.originalName) !== _key_(b.name);
    var isNew = !b.originalName;
    if ((isRename || isNew) && _sheet_(ss, b.name) &&
        !(isRename && _sheet_(ss, b.originalName) ===
          _sheet_(ss, b.name))) {
      return refuse('A sheet called "' + b.name +
        '" already exists, so that brand name cannot be used.');
    }
  }
  // ---- Write. ----
  /** @type {Object.<string, CellValue>} */
  var values = {
    USER_FULLNAME: _norm_(details.fullName),
    USER_MOBILE: _norm_(details.mobile),
    USER_EMAIL: email,
    USER_COMPANY: _norm_(details.company),
    USER_COMPANY_ADDRESS: _norm_(details.companyAddress),
    USER_COMP_PHONE: _norm_(details.companyPhone),
    USER_WEBSITE: _norm_(details.website),
    BOOKING_LINK: _norm_(details.bookingLink),
    TAGLINE: _norm_(details.tagline),
    TUTORIAL_VIDEO_URL: _norm_(details.tutorialVideoUrl),
    SHEET_BG_COLOR: bg,
    FORM_CELL_COLOR: card,
    BORDER_COLOR: border,
    MENU_NAME: menuName,
    USER_BRANDS: cards.map(function (c) {
      return c.name;
    }).join(', '),
    // Legacy single colour follows the first brand's primary.
    USER_BRAND_COLOR: cards[0].primaryColor
  };
  cards.forEach(function (c) {
    var prefix = 'BRAND_' + _brandSettingKey_(c.name) + '_';
    values[prefix + 'INDUSTRY'] = c.industry;
    values[prefix + 'LOGO'] = c.logo;
    values[prefix + 'PRIMARY_COLOR'] = c.primaryColor;
    values[prefix + 'SECONDARY_COLOR'] = c.secondaryColor;
    values[prefix + 'LINK'] = c.link;
    values[prefix + 'AFFILIATE_LINK'] = c.affiliateLink;
    values[prefix + 'FROM_NAME'] = c.fromName;
  });
  _setSettingsBatch_(ss, values);
  _syncBrandListColumn_(sh);
  _writeSettingsList_(sh, 'Status options', statusList);
  _writeSettingsList_(sh, 'Follow-up options',
    followUp.map(function (f) { return _norm_(f.label); }));
  _writeSettingsList_(sh, 'Follow-up durations (hours)',
    followUp.map(function (f) { return _norm_(f.hours); }));
  _writeSettingsList_(sh, 'Industries', industries);
  _writeSettingsList_(sh, 'Checkbox fields', checkboxFields);
  sh.getRange(2, 14, hours.length, 5).setValues(
    hours.map(function (row) {
      return [row.day, _norm_(row.start),
        _norm_(row.lunchStart), _norm_(row.lunchStop),
        _norm_(row.end)];
    }));
  // Call length: tick exactly the chosen length in T:U,
  // appending the option when it is new.
  var lenText = ('0' + Math.floor(callLength / 60)).slice(-2) +
    ':' + ('0' + (callLength % 60)).slice(-2);
  var lenRows = sh.getRange(2, 20,
    Math.max(sh.getLastRow() - 1, 1), 2).getValues();
  var lenFound = false;
  lenRows.forEach(function (r, i) {
    if (_norm_(r[0]) === lenText) {
      lenFound = true;
      sh.getRange(i + 2, 21).insertCheckboxes().setValue(true);
    } else if (_norm_(r[0])) {
      sh.getRange(i + 2, 21).insertCheckboxes().setValue(false);
    }
  });
  if (!lenFound) {
    var lenRow = Math.max(sh.getLastRow(), 1) + 1;
    sh.getRange(lenRow, 20, 1, 2).setValues([[lenText, true]]);
    sh.getRange(lenRow, 21).insertCheckboxes().setValue(true);
  }
  // Brand renames/additions: records follow, pages exist,
  // Template Links seeded, profile copied into the feeder.
  /** @type {string[]} */
  var renamed = [];
  /** @type {string[]} */
  var warnings = [];
  cards.forEach(function (c) {
    if (c.originalName &&
        _key_(c.originalName) !== _key_(c.name)) {
      _renameBrandRecords_(ss, c.originalName, c.name);
      renamed.push(c.originalName + ' -> ' + c.name);
    }
  });
  cards.forEach(function (c) {
    ensureBrandPage(ss, c.name);
  });
  seedTemplateLinks(ss);
  cards.forEach(function (c) {
    var warning = _propagateBrandProfile_(c,
      getFeederUrl(spreadsheetId, c.name));
    if (warning) warnings.push(warning);
  });
  // Re-skin the dashboard when appearance or lists changed.
  var appearanceChanged =
    bg !== current.appearance.bgColor ||
    card !== current.appearance.cardColor ||
    border !== current.appearance.borderColor;
  var listsChanged =
    JSON.stringify(statusList) !==
      JSON.stringify(current.lists.status) ||
    JSON.stringify(checkboxFields) !==
      JSON.stringify(current.lists.checkboxFields);
  if ((appearanceChanged || listsChanged) &&
      _sheet_(ss, 'Action Dashboard')) {
    try { buildDashboardForm(ss); } catch (e) {
      warnings.push('Settings saved, but the dashboard form ' +
        'could not rebuild itself (' +
        (e && /** @type {Error} */ (e).message
          ? /** @type {Error} */ (e).message : e) +
        '). Maintenance -> Rebuild dashboard form retries it.');
    }
  }
  _invalidateCaches_(spreadsheetId);
  return {
    ok: true,
    message: 'Settings saved.' +
      (renamed.length
        ? ' Renamed: ' + renamed.join('; ') + '.' : '') +
      (menuName !== current.appearance.menuName
        ? ' Refresh the spreadsheet to see the new menu name.'
        : ''),
    brands: cards.map(function (c) { return c.name; }),
    renamed: renamed,
    warnings: warnings
  };
}
/**
 * @function getRole
 * @description Returns the spreadsheet role from Settings (SHEET_ROLE), lower-cased: working, feeder, or empty before setup. The Settings value is designated at creation and always wins, so renaming the spreadsheet cannot change its role. Only when SHEET_ROLE is missing or invalid does the title act as a backup: a title containing "Feeder" infers feeder and stamps SHEET_ROLE=feeder back into Settings.
 * @param {string} spreadsheetId  ID of the spreadsheet (from the bound wrapper)
 * @returns {string} the role, or empty string
 */
function getRole(spreadsheetId) {
  var role = _key_(getSetting(spreadsheetId, 'SHEET_ROLE'));
  if (role === 'working' || role === 'feeder') return role;
  var inferred = _roleFromTitle_(_ss_(spreadsheetId).getName());
  if (inferred) {
    try { setSetting(spreadsheetId, 'SHEET_ROLE', inferred); }
    catch (e) {}
  }
  return inferred;
}
/**
 * @function getList
 * @description Reads a named dropdown list from the Settings list columns, falling back to the seed list when the sheet/column/values are missing. The retired New Status list always reads empty.
 * @param {string} spreadsheetId  ID of the spreadsheet (from the bound wrapper)
 * @param {string} name  list name as it appears in Settings row 1
 * @returns {Array<string|number>} the list values (text from the sheet; seed durations are numbers)
 */
function getList(spreadsheetId, name) {
  // Retired (Luke, Dec 28): never offered again, even when an
  // old copy still holds values in that Settings column.
  if (name === 'New Status options') return [];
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
 * @function hasConnectedFeeder
 * @description True when Settings (AB:AC) records at least one feeder spreadsheet URL for this working spreadsheet. Getting Started stays visible as the guide until the first feeder exists, then hides.
 * @param {string} spreadsheetId  ID of the spreadsheet (from the bound wrapper)
 * @returns {boolean} whether a feeder is connected/created
 */
function hasConnectedFeeder(spreadsheetId) {
  var ss = _ss_(spreadsheetId);
  var sh = _sheet_(ss, SETTINGS_SHEET);
  if (!sh || sh.getLastRow() < 2) return false;
  var rows = sh.getRange(2, 28, sh.getLastRow() - 1, 2).getValues();
  return rows.some(function (r) { return !!_norm_(r[1]); });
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

/**
 * @function listConnectedFeeders
 * @description Lists the feeder spreadsheets connected to this working spreadsheet, from the shared Settings record (AB:AC): one entry per brand row that carries a feeder URL, in sheet order. Rows with a brand but no URL are not connected and are left out.
 * @param {string} spreadsheetId  ID of the spreadsheet (from the bound wrapper)
 * @returns {ConnectedFeeder[]} connected feeders as { brand, url }
 */
function listConnectedFeeders(spreadsheetId) {
  var ss = _ss_(spreadsheetId);
  var sh = _sheet_(ss, SETTINGS_SHEET);
  /** @type {ConnectedFeeder[]} */
  var out = [];
  if (!sh || sh.getLastRow() < 2) return out;
  sh.getRange(2, 28, sh.getLastRow() - 1, 2).getValues()
    .forEach(function (r) {
      var url = _norm_(r[1]);
      if (url) out.push({ brand: _norm_(r[0]), url: url });
    });
  return out;
}
/**
 * @function disconnectFeeder
 * @description Disconnects one brand's feeder from this working spreadsheet (Luke, Dec 22): clears that brand's feeder URL record in Settings (AB:AC, other brands' records and the headers kept) and clears the brand page C1 IMPORTRANGE import that pointed at that feeder, leaving the brand page sheet, the brand, and the structure in place. The feeder spreadsheet itself and the lead data in it are never touched, so reconnecting later is Add a feeder spreadsheet… → connect existing. Refuses, changing nothing, when no feeder is connected for the brand.
 * @param {string} spreadsheetId  ID of the spreadsheet (from the bound wrapper)
 * @param {string} brand  brand whose feeder to disconnect
 * @returns {DisconnectFeederResult} { ok, brand, url, importsCleared } or { ok: false, message }
 */
function disconnectFeeder(spreadsheetId, brand) {
  var ss = _ss_(spreadsheetId);
  var sh = _sheet_(ss, SETTINGS_SHEET);
  var wanted = _key_(brand);
  var foundBrand = '';
  var foundUrl = '';
  if (sh && sh.getLastRow() >= 2) {
    var rows = sh.getRange(2, 28, sh.getLastRow() - 1, 2)
      .getValues();
    for (var i = 0; i < rows.length; i++) {
      if (_key_(rows[i][0]) === wanted && _norm_(rows[i][1])) {
        foundBrand = _norm_(rows[i][0]);
        foundUrl = _norm_(rows[i][1]);
        sh.getRange(i + 2, 28, 1, 2).clearContent();
        break;
      }
    }
  }
  if (!foundUrl) {
    return { ok: false,
      message: 'No feeder spreadsheet is connected for ' +
        (_norm_(brand) || 'that brand') + '.' };
  }
  var importsCleared = 0;
  ss.getSheets().forEach(function (page) {
    var cell = page.getRange(1, 3);
    var formula = cell.getFormula() || '';
    if (formula.indexOf('IMPORTRANGE') < 0) return;
    var pointsAtFeeder = formula.indexOf(foundUrl) >= 0 ||
      (_key_(page.getName()) === wanted &&
        formula.indexOf('Lead Compiler') >= 0);
    if (!pointsAtFeeder) return;
    cell.clearContent();
    importsCleared++;
  });
  return { ok: true, brand: foundBrand, url: foundUrl,
           importsCleared: importsCleared };
}
/**
 * @function disconnectAllFeeders
 * @description Disconnects every feeder from this working spreadsheet: clears the feeder URL records in Settings (AB:AC, headers kept) and clears brand-page C1 IMPORTRANGE import formulas that pointed at those feeders, leaving the brand page sheets and structure in place. The feeder spreadsheets themselves and the lead data in them are never touched.
 * @param {string} spreadsheetId  ID of the spreadsheet (from the bound wrapper)
 * @returns {DisconnectFeedersResult} { ok, disconnected, importsCleared }
 */
function disconnectAllFeeders(spreadsheetId) {
  var ss = _ss_(spreadsheetId);
  var sh = _sheet_(ss, SETTINGS_SHEET);
  /** @type {string[]} */
  var disconnected = [];
  if (sh && sh.getLastRow() >= 2) {
    var range = sh.getRange(2, 28, sh.getLastRow() - 1, 2);
    range.getValues().forEach(function (r) {
      if (_norm_(r[1])) disconnected.push(_norm_(r[1]));
    });
    range.clearContent();
  }
  var importsCleared = 0;
  ss.getSheets().forEach(function (page) {
    var cell = page.getRange(1, 3);
    var formula = cell.getFormula() || '';
    if (formula.indexOf('IMPORTRANGE') < 0) return;
    var pointsAtFeeder = formula.indexOf('Lead Compiler') >= 0 ||
      disconnected.some(function (url) {
        return formula.indexOf(url) >= 0;
      });
    if (!pointsAtFeeder) return;
    cell.clearContent();
    importsCleared++;
  });
  return { ok: true, disconnected: disconnected.length,
           importsCleared: importsCleared };
}

/**
 * @function _isPersonalSettingKey_
 * @description True for Settings keys holding the owner's personal information — name, email, phone, company, address, website, brands, booking link, tagline, signature, and any password/credential-style key an owner may have added. These clear on reset and on the new-owner wipe even when their Copy? box is ticked; structure, headers and system settings stay.
 * @param {string} key  Settings key
 * @returns {boolean} whether the key holds personal information
 */
function _isPersonalSettingKey_(key) {
  var k = _norm_(key).toUpperCase();
  var personal = ['USER_FULLNAME', 'USER_MOBILE', 'USER_EMAIL',
    'USER_COMPANY', 'USER_COMPANY_ADDRESS', 'USER_COMP_PHONE',
    'USER_WEBSITE', 'USER_BRANDS', 'USER_BRAND_COLOR',
    'BOOKING_LINK', 'TAGLINE'];
  if (personal.indexOf(k) >= 0) return true;
  // Brand cards (logo/links/colours/industry), designed footers
  // and sender aliases are the owner's brand setup: they clear
  // on reset/transfer with the rest of the personal settings.
  if (/^(BRAND_|FOOTER_|SENDER_)/.test(k)) return true;
  return /^(USER_|.*(PASSWORD|PASSWD|CREDENTIAL|SECRET|TOKEN|SIGNATURE|EMAIL|PHONE|MOBILE|FULLNAME|COMPANY|ADDRESS|WEBSITE|BOOKING))/.test(k);
}
/**
 * @function clearPersonalSettings
 * @description Clears every personal-information value in Settings (name, email, phone, company, address, website, brands, booking link, tagline, signature, password/credential-style keys), leaving keys, structure, headers and system settings in place. Called by first-run reset so setup starts with no personal information pre-filled.
 * @param {string} spreadsheetId  ID of the spreadsheet (from the bound wrapper)
 * @returns {{ok: boolean, cleared: string[]}} keys whose values were cleared
 */
function clearPersonalSettings(spreadsheetId) {
  var ss = _ss_(spreadsheetId);
  var settings = _sheet_(ss, SETTINGS_SHEET);
  /** @type {string[]} */
  var cleared = [];
  if (settings) {
    _rows_(settings).forEach(function (r, i) {
      if (!_isPersonalSettingKey_(String(r[0] || ''))) return;
      (/** @type {GoogleAppsScript.Spreadsheet.Sheet} */ (settings)).getRange(i + 2, 2).clearContent();
      cleared.push(_norm_(r[0]));
    });
  }
  return { ok: true, cleared: cleared };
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
  _migrateSheetNames_(ss);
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
 * @description Getting Started-sheet rows for the Settings guide: one headed section per setting explaining what it does and how to fill it, in SETTINGS_SEED order.
 * @returns {string[][]} single-column rows to append to Getting Started
 */
function _settingHelpRows_() {
  /** @type {string[][]} */
  var rows = [[''], ['SETTINGS GUIDE'],
    ['Every setting name on the Settings sheet links here. ' +
     'If a link does not jump while this page is hidden, use ' +
     'CRM Menu \u2192 Show Getting Started page first, then click ' +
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
 * @description Ensures the Getting Started Settings guide exists, then makes each Settings name cell a rich-text internal link (#gid + range) to its Getting Started section. Setting values are never touched.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss  the spreadsheet
 * @returns {void}
 */
function linkSettingsToWelcome_(ss) {
  _migrateSheetNames_(ss);
  var welcome = _sheet_(ss, GETTING_STARTED_SHEET);
  if (!welcome) {
    ensureWelcomeSheet(ss.getId(), true);
    welcome = _sheet_(ss, GETTING_STARTED_SHEET);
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
    // _rows_ starts at sheet row 2, so index i is row i + 2.
    if (m) anchors[m[1]] = i + 2;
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
 * @function _welcomeIntroRows_
 * @description Getting Started intro block seeded under the subtitle: read-all-four-steps instruction, plain-English overview of how the whole system works, working vs feeder definitions, and a text line-map showing feeder spreadsheets feeding the one working spreadsheet.
 * @returns {string[][]} single-column intro rows
 */
function _welcomeIntroRows_() {
  return [
    ['Read all four steps before beginning Step 1.'],
    ['The setup dialogue will ask what this spreadsheet is ' +
     'and which brands you work. Reading the four steps ' +
     'first gives you the context for those choices, so ' +
     'nothing in the dialogue is a surprise.'],
    [''],
    ['HOW THE SYSTEM WORKS'],
    ['You have one working spreadsheet — your calling desk. ' +
     'Each brand you work also has its own feeder ' +
     'spreadsheet, which collects that brand\u2019s raw leads. ' +
     'The feeder\u2019s compiler standardises those leads into ' +
     'one common shape, and they appear live on that ' +
     'brand\u2019s page in your working spreadsheet. Tick a ' +
     'lead there and it moves into your Action Dashboard ' +
     'call queue; you call from the sidebar, save the ' +
     'outcome, and it is filed in the master CRM sheet with ' +
     'follow-ups booked for you. Emails use that brand\u2019s ' +
     'templates, sent from that brand\u2019s address.'],
    ['Working spreadsheet: the one you call from — brand ' +
     'pages, Action Dashboard queue, master CRM, Settings. ' +
     'One per salesperson. Example: this spreadsheet, if ' +
     'it is your main calling desk.'],
    ['Feeder spreadsheet: collects raw leads for one brand ' +
     'only — source sheets you paste leads into, a Field ' +
     'Map matching their headers, and a Lead Compiler. ' +
     'One per brand. Example: a spreadsheet holding only ' +
     'one brand\u2019s trade-show and website leads.'],
    [''],
    ['THE FLOW — feeders feed the working spreadsheet'],
    ['[Brand 1 feeder] --compiled leads--+'],
    ['[Brand 2 feeder] --compiled leads--+--> [Brand pages ' +
     'in your working spreadsheet]'],
    ['[Brand 3 feeder] --compiled leads--+'],
    ['                                          |'],
    ['                                   tick a lead'],
    ['                                          v'],
    ['[Master CRM] <--save outcome-- [Call] <-- ' +
     '[Action Dashboard queue]'],
    ['[Action Dashboard] --Send email--> ' +
     '[Lead\u2019s inbox]'],
    ['']
  ];
}
/**
 * @function _ensureWelcomeIntro_
 * @description Migrates an existing Getting Started sheet seeded before the intro block existed: inserts the intro under the subtitle only where the old seed wording still matches exactly (title, subtitle, blank row, STEP 1 in place, no intro yet). Owner-edited sheets are left alone. Returns true when rows were inserted, so callers can recompute Settings-guide link ranges that shifted.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sh  the Getting Started sheet
 * @returns {boolean} true when the intro was inserted
 */
function _ensureWelcomeIntro_(sh) {
  var hasIntro = _rows_(sh).some(function (r) {
    return _norm_(r[0]).indexOf(
      'Read all four steps before beginning Step 1') === 0;
  });
  if (hasIntro) return false;
  var oldSeed = _norm_(sh.getRange(1, 1).getValue()) ===
      'Welcome to your CRM' &&
    ['Start here \u2014 two minutes and this sheet is yours.',
     'Start here \u2014 two minutes and this spreadsheet ' +
     'is yours.'].indexOf(
      _norm_(sh.getRange(2, 1).getValue())) >= 0 &&
    !_norm_(sh.getRange(3, 1).getValue()) &&
    _norm_(sh.getRange(4, 1).getValue()) ===
      'STEP 1 \u2014 Open the setup dialogue';
  if (!oldSeed) return false;
  var intro = _welcomeIntroRows_();
  sh.insertRowsAfter(2, intro.length);
  sh.getRange(3, 1, intro.length, 1).setValues(intro);
  sh.getRange(3, 1, intro.length, 1).setWrap(true);
  sh.setColumnWidth(1, 720);
  return true;
}
/**
 * @function _boldWelcomeTitles_
 * @description Formatting pass for the Getting Started sheet: bolds every title by content (not row number) — the page title, the read-all-four-steps instruction, intro headings, STEP titles, TUTORIALS & FAQs, each FAQ question (rich text, answer stays normal), SETTINGS GUIDE and each SETTING: name; the text line-map is set in a monospace font so its arrows line up. Text is never changed; two seeded body lines an earlier seed bolded by wrong row number are set back to normal.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sh  the Getting Started sheet
 * @returns {void}
 */
function _boldWelcomeTitles_(sh) {
  if (_norm_(sh.getRange(1, 1).getValue()) ===
      'Welcome to your CRM') {
    sh.getRange(1, 1).setFontWeight('bold');
  }
  var inFaq = false;
  _rows_(sh).forEach(function (r, i) {
    var text = _norm_(r[0]);
    if (!text) return;
    var row = i + 2;
    if (text === 'TUTORIALS & FAQs') inFaq = true;
    if (text === 'SETTINGS GUIDE') inFaq = false;
    var isTitle = /^STEP \d+ \u2014/.test(text) ||
      text.indexOf('Read all four steps before beginning') === 0 ||
      text === 'HOW THE SYSTEM WORKS' ||
      text.indexOf('THE FLOW \u2014') === 0 ||
      text === 'TUTORIALS & FAQs' ||
      text === 'SETTINGS GUIDE' ||
      /^SETTING: /.test(text) ||
      text.indexOf('Guides and source') === 0;
    if (isTitle) {
      sh.getRange(row, 1).setFontWeight('bold');
      return;
    }
    if (/^\[/.test(text) || /^[\s|v]+$/.test(text) ||
        text.indexOf('tick a lead') >= 0) {
      // Text line-map: monospace so the arrows line up.
      sh.getRange(row, 1).setFontFamily('Courier New');
      sh.getRange(row, 1).setWrap(false);
      return;
    }
    if (text.indexOf('Example: your main calling sheet') === 0 ||
        text.indexOf('You do not choose a role') === 0 ||
        text.indexOf('After setup this page') === 0) {
      sh.getRange(row, 1).setFontWeight('normal');
      return;
    }
    if (inFaq) {
      var q = text.indexOf('?');
      if (q > 0) {
        var style = SpreadsheetApp.newTextStyle()
          .setBold(true).build();
        var rich = SpreadsheetApp.newRichTextValue()
          .setText(text)
          .setTextStyle(0, q + 1, style)
          .build();
        sh.getRange(row, 1).setRichTextValue(rich);
      }
    }
  });
}

/**
 * @function _isGuideSheet_
 * @description True when a sheet carries the seeded guide content (title, steps, or Settings guide), so the rename migration only renames the system's own guide sheet, never an owner's unrelated sheet that happens to share the old name.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sh  sheet to inspect
 * @returns {boolean} whether it is the seeded guide
 */
function _isGuideSheet_(sh) {
  if (_norm_(sh.getRange(1, 1).getValue()) ===
      'Welcome to your CRM') return true;
  return _rows_(sh).some(function (r) {
    var text = _norm_(r[0]);
    return text === 'SETTINGS GUIDE' ||
      text.indexOf('STEP 1 \u2014') === 0 ||
      text.indexOf('Read all four steps before beginning') === 0;
  });
}
/**
 * @function _welcomeOverviewRows_
 * @description Welcome-sheet overview seeded above any moved Sheet1 content: a presentable, easy-to-follow description of what the system does, working vs feeder definitions, and the text line-map (mind map) showing feeder spreadsheets feeding the one working spreadsheet. The HOW THIS SYSTEM WORKS heading is the once-only marker.
 * @returns {string[][]} single-column overview rows
 */
function _welcomeOverviewRows_() {
  return [
    ['Welcome'],
    ['This sheet describes what your CRM does. ' +
     'The Getting Started sheet walks you through setting ' +
     'it up, step by step.'],
    [''],
    ['HOW THIS SYSTEM WORKS'],
    ['You have one working spreadsheet — your calling desk. ' +
     'Each brand you work also has its own feeder ' +
     'spreadsheet, which collects that brand\u2019s raw leads. ' +
     'The feeder\u2019s compiler standardises those leads into ' +
     'one common shape, and they appear live on that ' +
     'brand\u2019s page in your working spreadsheet. Tick a ' +
     'lead there and it moves into your Action Dashboard ' +
     'call queue; you call from the sidebar, save the ' +
     'outcome, and it is filed in the master CRM sheet with ' +
     'follow-ups booked for you. Emails use that brand\u2019s ' +
     'templates, sent from that brand\u2019s address.'],
    ['Working spreadsheet: the one you call from — brand ' +
     'pages, Action Dashboard queue, master CRM, Settings. ' +
     'One per salesperson.'],
    ['Feeder spreadsheet: collects raw leads for one brand ' +
     'only — source sheets you paste leads into, a Field ' +
     'Map matching their headers, and a Lead Compiler. ' +
     'One per brand.'],
    [''],
    ['THE FLOW — feeders feed the working spreadsheet'],
    ['[Brand 1 feeder] --compiled leads--+'],
    ['[Brand 2 feeder] --compiled leads--+--> [Brand pages ' +
     'in your working spreadsheet]'],
    ['[Brand 3 feeder] --compiled leads--+'],
    ['                                          |'],
    ['                                   tick a lead'],
    ['                                          v'],
    ['[Master CRM] <--save outcome-- [Call] <-- ' +
     '[Action Dashboard queue]'],
    ['[Action Dashboard] --Send email--> ' +
     '[Lead\u2019s inbox]'],
    [''],
    ['New here? CRM Menu \u2192 Show Getting Started page ' +
     'walks the setup in four steps.'],
    ['']
  ];
}
/**
 * @function _ensureWelcomeOverview_
 * @description Seeds the system overview + flow diagram at the top of the Welcome sheet exactly once (marker heading check), pushing any existing or moved content below it untouched. Titles bold, diagram monospace, text wrapped, gridlines off.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} welcome  the Welcome sheet
 * @returns {void}
 */
function _ensureWelcomeOverview_(welcome) {
  try { welcome.setHiddenGridlines(true); } catch (e) {}
  // Feeder big merged title screen: never seed the overview over it.
  try {
    if (welcome.getRange(1, 1).getFontSize() >= 50) return;
  } catch (e) {}
  // Presentable page layout every pass, not only when seeding:
  // one wide wrapped column A (Luke, Dec 22).
  try { welcome.setColumnWidth(1, 720); } catch (e) {}
  var hasOverview = _rows_(welcome).some(function (r) {
    return _norm_(r[0]) === 'HOW THIS SYSTEM WORKS';
  }) || _norm_(welcome.getRange(1, 1).getValue()) ===
    'HOW THIS SYSTEM WORKS';
  if (hasOverview) return;
  var rows = _welcomeOverviewRows_();
  if (welcome.getLastRow() > 0) {
    welcome.insertRowsBefore(1, rows.length);
  }
  welcome.getRange(1, 1, rows.length, 1).setValues(rows);
  welcome.getRange(1, 1, rows.length, 1).setWrap(true);
  welcome.setColumnWidth(1, 720);
  welcome.getRange(1, 1).setFontSize(20).setFontWeight('bold');
  rows.forEach(function (r, i) {
    var text = _norm_(r[0]);
    if (text === 'HOW THIS SYSTEM WORKS' ||
        text.indexOf('THE FLOW \u2014') === 0) {
      welcome.getRange(i + 1, 1).setFontWeight('bold');
    }
    if (/^\[/.test(text) || /^[\s|v]+$/.test(text) ||
        text.indexOf('tick a lead') >= 0) {
      welcome.getRange(i + 1, 1).setFontFamily('Courier New');
      welcome.getRange(i + 1, 1).setWrap(false);
    }
  });
}
/**
 * @function _moveSheet1ToWelcome_
 * @description Moves everything on the default Sheet1 into the Welcome sheet (Luke, Dec 22): values and formulas, with formatting copied where the API allows, appended below any existing Welcome content under a separator so nothing is overwritten. The copy is read back and verified cell for cell before Sheet1 is deleted; on any mismatch Sheet1 is left in place. An empty Sheet1 is simply renamed (no Welcome yet) or deleted (Welcome exists). No Sheet1 is a no-op.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss  the spreadsheet
 * @returns {GoogleAppsScript.Spreadsheet.Sheet} the Welcome sheet
 */
function _moveSheet1ToWelcome_(ss) {
  var welcome = _sheet_(ss, WELCOME_SHEET);
  var sheet1 = _sheet_(ss, 'Sheet1');
  if (!sheet1) {
    if (!welcome) {
      var guide = _sheet_(ss, GETTING_STARTED_SHEET);
      welcome = ss.insertSheet(WELCOME_SHEET, guide ? 1 : 0);
    }
    return welcome;
  }
  var lastRow = sheet1.getLastRow();
  var lastCol = sheet1.getLastColumn();
  if (lastRow === 0 || lastCol === 0) {
    if (!welcome) {
      sheet1.setName(WELCOME_SHEET);
      return sheet1;
    }
    ss.deleteSheet(sheet1);
    return welcome;
  }
  if (!welcome) {
    var guideSheet = _sheet_(ss, GETTING_STARTED_SHEET);
    welcome = ss.insertSheet(WELCOME_SHEET, guideSheet ? 1 : 0);
  }
  var source = sheet1.getRange(1, 1, lastRow, lastCol);
  var values = source.getValues();
  var formulas = source.getFormulas();
  /** @type {Array<Array<*>>} */
  var merged = values.map(function (row, r) {
    return row.map(function (v, c) {
      return formulas[r][c] ? formulas[r][c] : v;
    });
  });
  var startRow = welcome.getLastRow() + 1;
  if (startRow > 1) {
    // Existing Welcome content stays; moved content appends
    // below a clear separator, never overwriting.
    welcome.getRange(startRow + 1, 1)
      .setValue('\u2014 Moved from Sheet1 \u2014')
      .setFontWeight('bold');
    startRow = startRow + 2;
  }
  if (welcome.getMaxRows() < startRow + lastRow - 1) {
    welcome.insertRowsAfter(welcome.getMaxRows(),
      startRow + lastRow - 1 - welcome.getMaxRows());
  }
  if (welcome.getMaxColumns() < lastCol) {
    welcome.insertColumnsAfter(welcome.getMaxColumns(),
      lastCol - welcome.getMaxColumns());
  }
  var dest = welcome.getRange(startRow, 1, lastRow, lastCol);
  dest.setValues(merged);
  // Formatting where feasible; each attribute guarded so an
  // unsupported one never blocks the move.
  var formatPairs = [
    ['getFontWeights', 'setFontWeights'],
    ['getFontSizes', 'setFontSizes'],
    ['getFontFamilies', 'setFontFamilies'],
    ['getBackgrounds', 'setBackgrounds'],
    ['getNumberFormats', 'setNumberFormats'],
    ['getWraps', 'setWraps'],
    ['getHorizontalAlignments', 'setHorizontalAlignments']
  ];
  formatPairs.forEach(function (pair) {
    try {
      var getter = /** @type {Object.<string,*>} */ (source)[pair[0]];
      var setter = /** @type {Object.<string,*>} */ (dest)[pair[1]];
      if (getter && setter) {
        setter.call(dest, getter.call(source));
      }
    } catch (e) {}
  });
  // Verify readback cell for cell before deleting Sheet1.
  var backValues = dest.getValues();
  var backFormulas = dest.getFormulas();
  for (var r = 0; r < lastRow; r++) {
    for (var c = 0; c < lastCol; c++) {
      var expected = merged[r][c];
      var actual = backFormulas[r][c] ?
        backFormulas[r][c] : backValues[r][c];
      var same = String(expected === null ||
          expected === undefined ? '' : expected) ===
        String(actual === null || actual === undefined ?
          '' : actual);
      if (!same) {
        // Copy did not verify: keep Sheet1, lose nothing.
        return welcome;
      }
    }
  }
  ss.deleteSheet(sheet1);
  return welcome;
}
/**
 * @function _reflowWelcomeContent_
 * @description Reflows Welcome content squished into narrow side columns (moved Sheet1 prose sat in columns B/C, Luke Dec 22) back into the wide wrapped column A starting at the left: any row with an empty column A and text in B onward joins into A and the side cells clear. Renovaré branding is stripped from Welcome text (brand-agnostic: "CRM Sales Lead System"). All other moved text is preserved.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} welcome  the Welcome sheet
 * @returns {void}
 */
function _reflowWelcomeContent_(welcome) {
  try { welcome.setHiddenGridlines(true); } catch (e) {}
  // Feeder big merged title screen: no wide-column reflow.
  try {
    if (welcome.getRange(1, 1).getFontSize() >= 50) return;
  } catch (e) {}
  try { welcome.setColumnWidth(1, 720); } catch (e) {}
  var lastRow = welcome.getLastRow();
  var lastCol = welcome.getLastColumn();
  if (lastRow === 0) return;
  var range = welcome.getRange(1, 1, lastRow, Math.max(lastCol, 1));
  var values = range.getValues();
  var formulas = range.getFormulas();
  values.forEach(function (row, r) {
    row.forEach(function (v, c) {
      if (formulas[r][c]) row[c] = formulas[r][c];
    });
  });
  /** @param {*} v @returns {*} */
  var stripBrand = function (v) {
    return typeof v === 'string' ?
      v.replace(/Renovar[éèe]\s+/g, '')
        .replace(/Renovar[éèe]/g, '') : v;
  };
  var changed = false;
  values.forEach(function (row, r) {
    for (var c = 0; c < row.length; c++) {
      var stripped = stripBrand(row[c]);
      if (stripped !== row[c]) { row[c] = stripped; changed = true; }
    }
    var aEmpty = row[0] === '' || row[0] === null ||
      row[0] === undefined;
    var side = row.slice(1).filter(function (v) {
      return v !== '' && v !== null && v !== undefined;
    });
    var sideFormula = formulas[r].slice(1).some(function (f) {
      return !!f;
    });
    if (aEmpty && side.length && !sideFormula) {
      row[0] = side.map(String).join(' ');
      for (var k = 1; k < row.length; k++) row[k] = '';
      changed = true;
    }
  });
  if (changed) range.setValues(values);
  welcome.getRange(1, 1, lastRow, 1).setWrap(true);
  values.forEach(function (row, r) {
    if (/CRM Sales Lead System/.test(String(row[0]))) {
      welcome.getRange(r + 1, 1).setFontWeight('bold')
        .setFontSize(16);
    }
  });
}
/**
 * @function _migrateSheetNames_
 * @description Sheet-name migration (Luke, Dec 22): the guide sheet formerly named Welcome becomes Getting Started, renamed in place so content and sheet ID (gid) survive and Settings-guide links keep working. The default Sheet1's content is then moved into the Welcome sheet (appended under a separator when Welcome already has content, verified by readback) and Sheet1 deleted; Welcome is seeded once with the system overview + flow diagram, gridlines off. Guards: an existing Getting Started is left alone; a Welcome sheet without guide content is never renamed as the guide; moved content never overwrites existing Welcome content; an unverified copy leaves Sheet1 in place.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss  the spreadsheet
 * @returns {void}
 */
function _migrateSheetNames_(ss) {
  var guide = _sheet_(ss, GETTING_STARTED_SHEET);
  var welcome = _sheet_(ss, WELCOME_SHEET);
  if (!guide && welcome && _isGuideSheet_(welcome)) {
    welcome.setName(GETTING_STARTED_SHEET);
    guide = welcome;
    welcome = null;
  }
  welcome = _moveSheet1ToWelcome_(ss);
  _ensureWelcomeOverview_(welcome);
  _reflowWelcomeContent_(welcome);
}
/**
 * @function ensureWelcomeSheet
 * @description Ensures the Getting Started landing sheet exists as the first sheet, seeded with friendly first-setup instructions when newly created (existing content is never overwritten), and shows/activates or hides it. Getting Started is a resource: hidden after setup, never deleted, unhide any time.
 * @param {string} spreadsheetId  ID of the spreadsheet (from the bound wrapper)
 * @param {boolean} visible  true while Getting Started should show (first run, or guide until first feeder), false to hide it
 * @param {boolean} [activate]  land the user on Getting Started (default true when showing)
 * @returns {OkResult} { ok }
 */
function ensureWelcomeSheet(spreadsheetId, visible, activate) {
  var ss = _ss_(spreadsheetId);
  _migrateSheetNames_(ss);
  var sh = _sheet_(ss, GETTING_STARTED_SHEET);
  var isNew = !sh;
  if (isNew) sh = ss.insertSheet(GETTING_STARTED_SHEET, 0);
  sh = /** @type {GoogleAppsScript.Spreadsheet.Sheet} */ (sh);
  if (isNew || !_norm_(sh.getRange(1, 1).getValue())) {
    var rows = [
      ['Welcome to your CRM'],
      ['Start here — two minutes and this spreadsheet is yours.']
    ].concat(_welcomeIntroRows_()).concat([
      ['STEP 1 — Open the setup dialogue'],
      ['Click CRM Menu (in the menu bar above) \u2192 ' +
       'Set up this spreadsheet\u2026 Until setup is done, that ' +
       'is the only thing in the menu.'],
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
      ['STEP 3 — This is your working spreadsheet'],
      ['You do not choose a role: a new setup is always your ' +
       'working spreadsheet, your calling desk. Feeder ' +
       'spreadsheets (one per brand, collecting raw leads) ' +
       'are created for you later from CRM Menu \u2192 ' +
       'Add a feeder spreadsheet\u2026.'],
      ['If this spreadsheet came from someone else, choose ' +
       '"New owner" in the dialogue: their leads and personal ' +
       'details are wiped first, structure and headers stay. ' +
       'If it is already yours, choose "Already mine" and ' +
       'nothing is changed.'],
      [''],
      ['STEP 4 — Add your brands and details'],
      ['Enter the brands you work. When setup finishes, the ' +
       'Your details dialogue opens by itself — fill in your ' +
       'name, phone, email and company details there so your ' +
       'template emails sign off correctly, then the Add a ' +
       'feeder spreadsheet dialogue opens so you can make ' +
       'your first feeder. Skipping either is fine: both are ' +
       'in the menu later (CRM Menu \u2192 Your details\u2026 ' +
       'and CRM Menu \u2192 Add a feeder spreadsheet\u2026). ' +
       'Everything lives in Settings and can be changed later.'],
      [''],
      ['After setup this page stays visible as your guide ' +
       'until your first feeder spreadsheet exists. Until then ' +
       'the menu offers only that job: CRM Menu \u2192 Add a ' +
       'feeder spreadsheet\u2026 (one dialogue: create a new ' +
       'feeder, or connect one you already have) and CRM Menu ' +
       '\u2192 Your details\u2026. Once a feeder exists the ' +
       'full menu appears, this page hides itself, and more ' +
       'feeders are added later with CRM Menu \u2192 ' +
       'Maintenance \u2192 Add a feeder spreadsheet\u2026. It ' +
       'is not deleted: CRM Menu \u2192 Show Getting Started ' +
       'page brings it back whenever you want it.'],
      [''],
      [''],
      ['TUTORIALS & FAQs'],
      ['Watch the tutorial video: CRM Menu \u2192 Watch the ' +
       'tutorial opens the video linked in Settings ' +
       '(TUTORIAL_VIDEO_URL, set in CRM Menu \u2192 ' +
       'Settings\u2026 \u2192 Help).'],
      ['How do I add leads? Paste them into a feeder source ' +
       'sheet with whatever headers they arrived with, tick ' +
       'Import?, then on that feeder spreadsheet use ' +
       'CRM Menu \u2192 Compile leads. Unmatched ' +
       'headers open the mapping dialogue; unknown fields ' +
       'become new CRM fields, nothing is dropped.'],
      ['How do I work a lead? Tick its checkbox on the brand ' +
       'page; it moves to the Action Dashboard call queue and ' +
       'the feeder Already Added record. CRM Menu \u2192 Open ' +
       'calling sidebar, call, save the outcome — follow-ups book ' +
       'themselves into Calendar and Tasks.'],
      ['How do emails work? CRM Menu \u2192 Send email\u2026 ' +
       'loads the pre-designed template with one live preview: ' +
       'pick the template, adjust the subject, message and ' +
       'wording for that send, pick a call to action, and the ' +
       'footer is already attached. Adjustments are temporary ' +
       'and never saved. Building or major editing lives in ' +
       'CRM Menu \u2192 Build or edit email templates ' +
       '(Templates\u2026, Footers\u2026, Call to actions\u2026) ' +
       '\u2014 titles you create there join the Send email ' +
       'dropdowns. Picking Info to be sent on the dashboard ' +
       'opens the editor preview-only (CRM Menu \u2192 Send ' +
       'email\u2026 always opens it too). The editor is the ' +
       'regular template editor: while editing the bottom ' +
       'buttons are Save edits (keeps them, back to preview) ' +
       'and Cancel edits (throws them away); in preview they ' +
       'are Send (sends and closes the editor) and Cancel.'],
      ['Where are my settings? CRM Menu \u2192 Settings\u2026 ' +
       '— your details, brand cards, working hours, colours, ' +
       'dropdown lists and the tutorial link in one dialogue. ' +
       'Day to day you only need your leads page and the ' +
       'Action Dashboard.'],
      ['Can I see this page again? CRM Menu \u2192 Show ' +
       'Getting Started page, any time.'],
      [''],
      ['Guides and source (public, brand-agnostic):'],
      ['=HYPERLINK("https://github.com/Marshallsbest/' +
       'AppsScript-Sheets-Templated-CRM","Open the project guide")']
    ]);
    rows = rows.concat(_settingHelpRows_());
    sh.getRange(1, 1, rows.length, 1).setValues(rows);
    sh.setColumnWidth(1, 720);
    sh.getRange(1, 1, rows.length, 1).setWrap(true);
    sh.getRange(1, 1).setFontSize(20).setFontWeight('bold');
  }
  // Intro migration: existing Getting Started sheets seeded before
  // the intro existed gain it under the subtitle (old seed
  // wording only; owner edits preserved). Inserting rows
  // shifts the Settings guide, so recompute the Settings
  // name links against the new Getting Started rows.
  if (_ensureWelcomeIntro_(sh)) {
    try { linkSettingsToWelcome_(ss); } catch (e) {}
  }
  // Instruction wording update: replace the old seeded Step 1
  // line only where it still matches the seed exactly; a cell
  // the owner edited is never overwritten.
  var oldStep1 = 'Click CRM Menu (in the menu bar above) ' +
    '\u2192 Set up this spreadsheet\u2026';
  var welcomeSheet = sh;
  _rows_(welcomeSheet).forEach(function (r, i) {
    if (_norm_(r[0]) === oldStep1) {
      welcomeSheet.getRange(i + 2, 1).setValue(oldStep1 +
        ' Until setup is done, that is the only thing in ' +
        'the menu.');
    }
  });
  // Both seeded variants: the original said "right-click any
  // tab", the terminology sweep made it "any sheet".
  var oldHideNotes = [
    'After setup this page hides itself. ' +
      'It is not deleted: right-click any sheet \u2192 Unhide ' +
      'sheet \u2192 Welcome brings it back whenever you ' +
      'want it.',
    'After setup this page hides itself. ' +
      'It is not deleted: right-click any tab \u2192 Unhide ' +
      'sheet \u2192 Welcome brings it back whenever you ' +
      'want it.',
    'After setup this page stays visible as your guide ' +
      'until your first feeder spreadsheet exists: create ' +
      'one with CRM Menu \u2192 Create new feeder ' +
      'sheet\u2026 and this page then hides itself. It is ' +
      'not deleted: CRM Menu \u2192 Show Welcome page ' +
      'brings it back whenever you want it.',
    // v37 note: two feeder menu items, before Add a feeder.
    'After setup this page stays visible as your guide ' +
      'until your first feeder spreadsheet exists. Until ' +
      'then the menu offers only that job: CRM Menu ' +
      '\u2192 Create new feeder spreadsheet\u2026 (or CRM Menu ' +
      '\u2192 Connect a feeder spreadsheet\u2026 if you already ' +
      'have one). Once a feeder exists the full menu ' +
      'appears, this page hides itself, and more feeders ' +
      'are added later with CRM Menu \u2192 Maintenance ' +
      '\u2192 Create new feeder spreadsheet\u2026. It is not ' +
      'deleted: CRM Menu \u2192 Show Getting Started page brings ' +
      'it back whenever you want it.',
    // v28 long note, before the sheet was renamed.
    'After setup this page stays visible as your guide ' +
      'until your first feeder spreadsheet exists. Until ' +
      'then the menu offers only that job: CRM Menu ' +
      '\u2192 Create new feeder spreadsheet\u2026 (or CRM Menu ' +
      '\u2192 Connect a feeder spreadsheet\u2026 if you already ' +
      'have one). Once a feeder exists the full menu ' +
      'appears, this page hides itself, and more feeders ' +
      'are added later with CRM Menu \u2192 Maintenance ' +
      '\u2192 Create new feeder spreadsheet\u2026. It is not ' +
      'deleted: CRM Menu \u2192 Show Welcome page brings ' +
      'it back whenever you want it.'
  ];
  _rows_(welcomeSheet).forEach(function (r, i) {
    if (oldHideNotes.indexOf(_norm_(r[0])) >= 0) {
      welcomeSheet.getRange(i + 2, 1).setValue(
        'After setup this page stays visible as your guide ' +
        'until your first feeder spreadsheet exists. Until ' +
        'then the menu offers only that job: CRM Menu ' +
        '\u2192 Add a feeder spreadsheet\u2026 (one dialogue: ' +
        'create a new feeder, or connect one you already ' +
        'have) and CRM Menu \u2192 Your details\u2026. Once a ' +
        'feeder exists the full menu appears, this page hides ' +
        'itself, and more feeders are added later with CRM ' +
        'Menu \u2192 Maintenance \u2192 Add a feeder ' +
        'spreadsheet\u2026. It is not deleted: CRM Menu ' +
        '\u2192 Show Getting Started page brings it back ' +
        'whenever you want it.');
    }
  });
  // Rename wording (v29): seeded cells naming the old
  // Show Welcome page menu item, exact seed text only.
  /** @type {Object.<string, string>} */
  var renamedCells = {
    'Start here \u2014 two minutes and this sheet is yours.':
      'Start here \u2014 two minutes and this spreadsheet is yours.',
    ['Click CRM Menu (in the menu bar above) \u2192 ' +
      'Set up this sheet\u2026 Until setup is done, that ' +
      'is the only thing in the menu.']:
      'Click CRM Menu (in the menu bar above) \u2192 ' +
      'Set up this spreadsheet\u2026 Until setup is done, ' +
      'that is the only thing in the menu.',
    ['You do not choose a role: a new setup is always your ' +
      'working spreadsheet, your calling desk. Feeder ' +
      'spreadsheets (one per brand, collecting raw leads) ' +
      'are created for you later from CRM Menu \u2192 ' +
      'Create new feeder sheet\u2026.']:
      'You do not choose a role: a new setup is always your ' +
      'working spreadsheet, your calling desk. Feeder ' +
      'spreadsheets (one per brand, collecting raw leads) ' +
      'are created for you later from CRM Menu \u2192 ' +
      'Add a feeder spreadsheet\u2026.',
    ['If this sheet came from someone else, choose ' +
      '"New owner" in the dialogue: their leads and personal ' +
      'details are wiped first, structure and headers stay. ' +
      'If it is already yours, choose "Already mine" and ' +
      'nothing is changed.']:
      'If this spreadsheet came from someone else, choose ' +
      '"New owner" in the dialogue: their leads and personal ' +
      'details are wiped first, structure and headers stay. ' +
      'If it is already yours, choose "Already mine" and ' +
      'nothing is changed.',
    ['After setup this page stays visible as your guide ' +
      'until your first feeder spreadsheet exists. Until ' +
      'then the menu offers only that job: CRM Menu ' +
      '\u2192 Create new feeder sheet\u2026 (or CRM Menu ' +
      '\u2192 Connect a feeder sheet\u2026 if you already ' +
      'have one). Once a feeder exists the full menu ' +
      'appears, this page hides itself, and more feeders ' +
      'are added later with CRM Menu \u2192 Maintenance ' +
      '\u2192 Create new feeder sheet\u2026. It is not ' +
      'deleted: CRM Menu \u2192 Show Getting Started page brings ' +
      'it back whenever you want it.']:
      'After setup this page stays visible as your guide ' +
      'until your first feeder spreadsheet exists. Until ' +
      'then the menu offers only that job: CRM Menu ' +
      '\u2192 Add a feeder spreadsheet\u2026 (one dialogue: ' +
      'create a new feeder, or connect one you already ' +
      'have) and CRM Menu \u2192 Your details\u2026. Once a ' +
      'feeder exists the full menu appears, this page hides ' +
      'itself, and more feeders are added later with CRM ' +
      'Menu \u2192 Maintenance \u2192 Add a feeder ' +
      'spreadsheet\u2026. It is not deleted: CRM Menu ' +
      '\u2192 Show Getting Started page brings it back ' +
      'whenever you want it.',
    'STEP 3 \u2014 Tell it what this sheet is':
      'STEP 3 \u2014 This is your working spreadsheet',
    'Example: your main calling sheet is a working spreadsheet. A sheet collecting raw leads for one brand is a feeder spreadsheet.':
      'You do not choose a role: a new setup is always your ' +
      'working spreadsheet, your calling desk. Feeder ' +
      'spreadsheets (one per brand, collecting raw leads) ' +
      'are created for you later from CRM Menu \u2192 ' +
      'Add a feeder spreadsheet\u2026.',
    ['Enter the brands you work and your contact details. ' +
      'Everything lives in Settings and can be changed later ' +
      'with checkboxes and dropdowns \u2014 no code needed.']:
      'Enter the brands you work. When setup finishes, the ' +
      'Your details dialogue opens by itself \u2014 fill in ' +
      'your name, phone, email and company details there so ' +
      'your template emails sign off correctly, then the ' +
      'Add a feeder spreadsheet dialogue opens so you can ' +
      'make your first feeder. Skipping either is fine: ' +
      'both are in the menu later (CRM Menu \u2192 Your ' +
      'details\u2026 and CRM Menu \u2192 Add a feeder ' +
      'spreadsheet\u2026). Everything lives in Settings ' +
      'and can be changed later.',
    ['You do not choose a role: a new setup is always your ' +
      'working spreadsheet, your calling desk. Feeder ' +
      'spreadsheets (one per brand, collecting raw leads) ' +
      'are created for you later from CRM Menu \u2192 ' +
      'Create new feeder spreadsheet\u2026.']:
      'You do not choose a role: a new setup is always your ' +
      'working spreadsheet, your calling desk. Feeder ' +
      'spreadsheets (one per brand, collecting raw leads) ' +
      'are created for you later from CRM Menu \u2192 ' +
      'Add a feeder spreadsheet\u2026.',
    'Can I see this page again? CRM Menu \u2192 Show Welcome page, any time.':
      'Can I see this page again? CRM Menu \u2192 Show ' +
      'Getting Started page, any time.',
    'Every setting name on the Settings sheet links here. If a link does not jump while this page is hidden, use CRM Menu \u2192 Show Welcome page first, then click the setting name again.':
      'Every setting name on the Settings sheet links here. ' +
      'If a link does not jump while this page is hidden, use ' +
      'CRM Menu \u2192 Show Getting Started page first, then ' +
      'click the setting name again.'
  };
  _rows_(welcomeSheet).forEach(function (r, i) {
    var replacement = renamedCells[_norm_(r[0])];
    if (replacement) {
      welcomeSheet.getRange(i + 2, 1).setValue(replacement);
    }
  });
  var hasGuide = _rows_(sh).some(function (r) {
    return _norm_(r[0]) === 'SETTINGS GUIDE';
  });
  if (!hasGuide) {
    var help = _settingHelpRows_();
    var at = sh.getLastRow() + 1;
    sh.getRange(at, 1, help.length, 1).setValues(help);
    sh.getRange(at, 1, help.length, 1).setWrap(true);
  }
  // Getting Started is a guide page, not a grid: no gridlines.
  try { sh.setHiddenGridlines(true); } catch (e) {}
  _boldWelcomeTitles_(sh);
  if (visible) {
    sh.showSheet();
    try {
      ss.setActiveSheet(sh);
      ss.moveActiveSheet(0);
      if (activate !== false) sh.activate();
    } catch (e) {}
  } else if (!sh.isSheetHidden()) {
    // Sheets refuses to hide the active sheet or the only
    // visible sheet. Keep Getting Started first, then hand focus to a
    // visible role sheet before hiding it; if none is visible
    // yet, leave Getting Started showing for the caller to expose
    // sheets first (setTabVisibilityForFirstRun does).
    try { ss.setActiveSheet(sh); ss.moveActiveSheet(0); }
    catch (e) {}
    /** @type {GoogleAppsScript.Spreadsheet.Sheet|null} */
    var focus = null;
    ['Action Dashboard', 'Lead Compiler'].forEach(function (n) {
      var cand = _sheet_(ss, n);
      if (!focus && cand && !cand.isSheetHidden()) focus = cand;
    });
    if (!focus) {
      ss.getSheets().forEach(function (cand) {
        if (!focus && cand.getName() !== GETTING_STARTED_SHEET &&
            !cand.isSheetHidden()) focus = cand;
      });
    }
    if (focus) {
      var target =
        /** @type {GoogleAppsScript.Spreadsheet.Sheet} */ (focus);
      try { ss.setActiveSheet(target); target.activate(); }
      catch (e) {}
      sh.hideSheet();
    }
  }
  return { ok: true };
}

/**
 * @function setTabVisibilityForFirstRun
 * @description First-run sheet visibility: while first run is pending only Getting Started is visible and every other sheet is hidden; when setup completes or the sheet is claimed the role sheets are exposed, the user lands on the Action Dashboard (feeder: Lead Compiler), and Getting Started stays visible as the guide until the first feeder spreadsheet exists, then hides. On a feeder, working spreadsheet's sheets stay hidden. Sheets are never deleted.
 * @param {string} spreadsheetId  ID of the spreadsheet (from the bound wrapper)
 * @param {boolean} firstRun  true while first run is pending for this person
 * @returns {OkResult} { ok }
 */
function setTabVisibilityForFirstRun(spreadsheetId, firstRun) {
  var ss = _ss_(spreadsheetId);
  var role = getRole(spreadsheetId);
  if (firstRun) {
    // Show/activate Getting Started first so hiding every other sheet
    // never leaves zero visible sheets.
    ensureWelcomeSheet(spreadsheetId, true);
    ss.getSheets().forEach(function (sh) {
      if (sh.getName() !== GETTING_STARTED_SHEET && !sh.isSheetHidden()) {
        sh.hideSheet();
      }
    });
    return { ok: true };
  }
  // Setup done / claimed: expose the role sheets FIRST and
  // land the user on the Action Dashboard (feeder: Lead
  // Compiler). Getting Started stays VISIBLE as the guide until the
  // first feeder spreadsheet exists (Luke, Dec 22); once a
  // feeder is connected/created it hides. Hiding Getting Started
  // while it is still the only visible/active sheet throws
  // in Sheets, and that failure used to abort the whole
  // expose step, leaving a claimed spreadsheet stuck on
  // Getting Started alone — hence expose first, guide last.
  ss.getSheets().forEach(function (sh) {
    var name = sh.getName();
    if (name === GETTING_STARTED_SHEET) return;
    if (role === 'feeder' &&
        ['Action Dashboard', 'CRM', 'CRM Sync'].indexOf(name) >= 0) {
      if (!sh.isSheetHidden()) sh.hideSheet();
    } else if (sh.isSheetHidden()) {
      sh.showSheet();
    }
  });
  /** @type {GoogleAppsScript.Spreadsheet.Sheet|null} */
  var landing = _sheet_(ss,
    role === 'feeder' ? 'Lead Compiler' : 'Action Dashboard');
  if (!landing || landing.isSheetHidden()) {
    landing = null;
    ss.getSheets().forEach(function (sh) {
      if (!landing && sh.getName() !== GETTING_STARTED_SHEET &&
          !sh.isSheetHidden()) landing = sh;
    });
  }
  var keepGuide = role !== 'feeder' &&
    !hasConnectedFeeder(spreadsheetId);
  ensureWelcomeSheet(spreadsheetId, keepGuide, false);
  if (landing) {
    try { ss.setActiveSheet(landing); landing.activate(); }
    catch (e) {}
  }
  return { ok: true };
}

/**
 * @function runSetup
 * @description First-open setup. Stores the role (and brands / feeder brand / working-sheet URL when given), builds the role sheets, seeds Template Links on a working spreadsheet, and stamps SETUP_COMPLETE. With opts.wipe, data is cleared to headers first (transfer to a new rep).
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
    _ensureInfoDropdown_(ss);
    // Starter email template files per brand/category (Luke,
    // Dec 22) so a new owner has emails to send immediately.
    try { createEmailTemplateFiles(spreadsheetId); } catch (e) {}
  }
  // Placeholder reference on Settings from day one (Luke,
  // Dec 28); prepareWorking refreshes it on every load.
  _refreshPlaceholderReference_(ss);
  setSetting(spreadsheetId, 'SETUP_COMPLETE', 'TRUE');
  setSetting(spreadsheetId, 'BLUEPRINT_VERSION', BLUEPRINT_VERSION);
  return { ok: true, role: role, url: ss.getUrl() };
}

/**
 * @function wipeForTransfer
 * @description Clears a sheet copy for transfer to another salesperson: Settings values cleared except SHEET_ROLE and rows whose Copy? box is ticked, brand-bearing Settings tables (Template Links, Feeder URLs, Brand Industry Exclusions, Call to Actions, Brands list) cleared, every other sheet cleared to headers except the Field Map (standardized data, carries over intact), SETUP_COMPLETE reset so first-open setup runs again.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss  the spreadsheet
 * @returns {void}
 */
function wipeForTransfer(ss) {
  var settings = _sheet_(ss, SETTINGS_SHEET);
  if (settings) {
    var rows = _rows_(settings);
    rows.forEach(function (r, i) {
      // Personal information never carries over, even with
      // Copy? ticked: the new owner enters their own at setup,
      // starting blank — brands, name, email, phone, company,
      // address, website, booking link, tagline, signature,
      // password/credential-style keys.
      if ((r[2] !== true ||
           _isPersonalSettingKey_(String(r[0] || ''))) &&
          _norm_(r[0]) !== 'SHEET_ROLE') {
        (/** @type {GoogleAppsScript.Spreadsheet.Sheet} */ (settings)).getRange(i + 2, 2).clearContent();
      }
    });
  }
  if (settings && settings.getLastRow() > 1) {
    // Brand-bearing Settings tables clear too: the new owner
    // enters their own brands at setup. Template Links (W:AA),
    // Feeder URLs (AB:AC), Brand Industry Exclusions (AH:AI),
    // Call to Actions (AK:AO), and the mirrored Brands list.
    var wipeRows = settings.getLastRow() - 1;
    [23, 28, 34, 37].forEach(function (col) {
      var width = col === 23 ? 5 : col === 37 ? 5 : 2;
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
        name === GETTING_STARTED_SHEET) return;
    if (name === WELCOME_SHEET) {
      // Moved Sheet1 content is the previous owner's: clear
      // the whole sheet; the generic overview re-seeds on
      // next open via _migrateSheetNames_.
      if (sh.getLastRow() > 0) {
        sh.getRange(1, 1, sh.getLastRow(),
          Math.max(sh.getLastColumn(), 1)).clearContent();
      }
      return;
    }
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
 * @description Create-menu sheet creation: Drive-copies this template spreadsheet (bound script and library pin travel with the copy), wipes it to headers, runs setup for the chosen role, designates that role in the copy's Settings (SHEET_ROLE, stamped at creation so a later rename cannot change it), and — for a feeder created from a working spreadsheet — records its URL against the brand, adds the brand to the USER_BRANDS settings list if new, and creates its brand page and Template Links rows.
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
  // Designate the role in the copy's Settings at creation
  // (Luke, Dec 22): SHEET_ROLE is the rename-proof record;
  // the spreadsheet title is only a backup if it goes missing.
  setSetting(copyId, 'SHEET_ROLE', role);
  // A feeder created here arrives already set up for its
  // creator (Luke, Dec 22): stamp it complete explicitly, so
  // opening it never shows the setup toast/dialogue.
  if (role === 'feeder') {
    setSetting(copyId, 'SETUP_COMPLETE', 'TRUE');
  }
  if (role === 'feeder' && opts.feederBrand) {
    setFeederUrl(spreadsheetId, opts.feederBrand, copySs.getUrl());
    if (getRole(spreadsheetId) === 'working') {
      // A new feeder brand joins the settings list and gets its
      // brand page + template rows — no code edit for a future
      // brand. Feeder URL saved first so the page import is live.
      addBrand(spreadsheetId, opts.feederBrand);
      ensureBrandPage(ss, _norm_(opts.feederBrand));
      seedTemplateLinks(ss);
      _propagateBrandProfile_(
        getBrandProfile(spreadsheetId, opts.feederBrand),
        copySs.getUrl());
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
 * @description Converts a follow-up pick (e.g. Callback tomorrow) into a target date/time using the Follow-up durations list, snapped into the Settings working-hours table (start of day, lunch off, end of day, weekends off) via findNextSlot — the Multi Sheet CRM logic (Luke, Dec 23: a 1-week callback generated at 1:48 am must land at 9:00 am, not 1:48 am). Unknown or Custom picks give an empty string; no configured hours falls back to the raw target.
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
  var target = new Date(Date.now() + hours * 3600000);
  var slot = findNextSlot(spreadsheetId, target);
  return slot ? slot.start : target.toISOString();
}
