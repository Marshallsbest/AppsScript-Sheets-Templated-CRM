/**
 * Feeder.js — MS-CRM vNext feeder module (one feeder per brand).
 * Source sheets + Field Map -> Lead Compiler (headers identical to
 * the master CRM sheet) -> brand page on the working spreadsheet.
 * Compiler rule: a lead already in Already Added never reappears.
 * @returns {void}
 */

/**
 * @function setupFeederTabs
 * @description Builds/repairs the feeder spreadsheets: Settings, blueprint sheets, Lead Compiler / Already Added / Flagged Leads with CRM headers (clobbered core header row repaired, extras kept), Field Map grid, big merged Welcome screen, source sheets with starter headers, and Import?/Status preparation.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss  the spreadsheet
 */
function setupFeederTabs(ss) {
  ensureSettings(ss);
  applyBlueprint(ss, 'feeder');
  ['Lead Compiler', 'Already Added', 'Flagged Leads'].forEach(
    function (name) {
      var sh = _ensureSheet_(ss, name);
      if (!_headers_(sh).length) _setHeaders_(sh, CRM_HEADERS);
      // Repair a clobbered core header row (extras beyond the
      // core set are preserved).
      if (_headers_(sh)[0] !== CRM_HEADERS[0]) {
        sh.getRange(1, 1, 1, CRM_HEADERS.length)
          .setValues([CRM_HEADERS]).setFontWeight('bold');
      }
    });
  var fm = _ensureSheet_(ss, 'Field Map');
  ensureFieldMapGrid(fm);
  BLUEPRINTS.feeder.sourceTabs.forEach(function (name) {
    var sh = _ensureSheet_(ss, name);
    if (!_headers_(sh).length && SOURCE_TAB_HEADERS[name]) {
      _setHeaders_(sh, SOURCE_TAB_HEADERS[name]);
    }
  });
  ensureFeederWelcome_(ss);
  prepareSourceTabs(ss);
}

/**
 * @function ensureFeederWelcome_
 * @description Feeder Welcome screen (Luke, Dec 22, matching the ELIM Leads style genericised): one big merged title cell (A1:J17, Arial 95, centred both ways) naming the brand's leads in lowercase ("<brand> leads"), gridlines off, sheet trimmed to exactly A1:J17 (rows beneath and columns after the merged block deleted, so it fits the Drive thumbnail). Seeds on a new feeder and migrates an existing feeder whose Welcome is empty or still holds only the seeded system overview; a Welcome with the owner's own content is left untouched apart from gridlines off.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss  the spreadsheet
 * @returns {void}
 */
function ensureFeederWelcome_(ss) {
  var welcome = _ensureSheet_(ss, WELCOME_SHEET);
  try { welcome.setHiddenGridlines(true); } catch (e) {}
  var brand = '';
  try { brand = getSetting(ss.getId(), 'FEEDER_BRAND'); } catch (e) {}
  var title = brand ? brand.toLowerCase() + ' leads' :
    ((_norm_(ss.getName()) || 'feeder leads').toLowerCase());
  // Already the big merged title screen: refresh title/format only.
  var fontSize = 0;
  try { fontSize = welcome.getRange(1, 1).getFontSize(); } catch (e) {}
  var values = welcome.getLastRow() ?
    welcome.getRange(1, 1, welcome.getLastRow(),
      Math.max(welcome.getLastColumn(), 1)).getValues() : [];
  /** @type {string[]} */
  var texts = [];
  values.forEach(function (row) {
    row.forEach(function (v) { if (_norm_(v)) texts.push(_norm_(v)); });
  });
  var seededOverview = texts.indexOf('HOW THIS SYSTEM WORKS') >= 0;
  var onlyTitle = texts.length <= 1;
  if (fontSize < 50 && !seededOverview && !onlyTitle) return;
  // Already the correct big title screen: leave it alone instead
  // of clearing/re-merging/re-trimming on every preparation
  // (Luke, Dec 22 — that rebuild was part of the 18–26 s dialogue
  // wait). A changed brand/title still falls through and rebuilds.
  if (fontSize >= 50 && onlyTitle && texts[0] === title &&
      welcome.getMaxRows() <= 17 && welcome.getMaxColumns() <= 10) {
    return;
  }
  // Replace empty / seeded-overview / title-only Welcome with the
  // big merged title screen. Owner content above is preserved.
  try {
    welcome.getRange(1, 1, 17, 10).breakApart();
  } catch (e) {}
  welcome.clear();
  try { welcome.setHiddenGridlines(true); } catch (e) {}
  for (var c = 1; c <= 10; c++) {
    try { welcome.setColumnWidth(c, 100); } catch (e) {}
  }
  var cell = welcome.getRange(1, 1, 17, 10);
  cell.merge();
  welcome.getRange(1, 1).setValue(title)
    .setFontFamily('Arial').setFontSize(95)
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle');
  // Trim to exactly the merged block (Luke, Dec 22): delete every
  // row beneath and column after A1:J17 so the sheet is the merged
  // block's size and fits the Google Drive thumbnail. Only on this
  // title-screen path, where content was empty / seeded overview /
  // title-only and has just been cleared — owner content above
  // returns earlier and is never trimmed.
  try {
    if (welcome.getMaxColumns() > 10) {
      welcome.deleteColumns(11, welcome.getMaxColumns() - 10);
    }
  } catch (e) {}
  try {
    if (welcome.getMaxRows() > 17) {
      welcome.deleteRows(18, welcome.getMaxRows() - 17);
    }
  } catch (e) {}
}


/* Source sheets carry Import? checkboxes (col A) and a Status
 * column (col B): owner ticks which leads compile, and compile
 * writes back Imported / Flagged / Duplicate / Not imported. */
/**
 * @function prepareSourceTabs
 * @description Gives every source sheet Import? checkboxes (column A) and a Status column (column B), inserting the two columns when missing, and defaults data rows with no status to Not imported. The owner ticks which leads compile; compile writes the status back.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss  the spreadsheet
 * @returns {void}
 */
function prepareSourceTabs(ss) {
  var fm = _sheet_(ss, 'Field Map');
  var tabs = BLUEPRINTS.feeder.sourceTabs.slice();
  if (fm) {
    _headers_(fm).slice(1).forEach(function (tab) {
      if (tab && tabs.indexOf(tab) < 0) tabs.push(tab);
    });
  }
  tabs.forEach(function (name) {
    var sh = _sheet_(ss, name);
    if (!sh) return;
    if (_norm_(sh.getRange(1, 1).getValue()) !== 'Import?') {
      sh.insertColumnsBefore(1, 2);
      sh.getRange(1, 1, 1, 2).setValues([['Import?', 'Status']])
        .setFontWeight('bold');
    }
    var last = Math.max(sh.getLastRow(), 2);
    sh.getRange(2, 1, 999, 1).insertCheckboxes();
    // Default status for data rows that have none yet.
    if (last >= 2) {
      var statuses = sh.getRange(2, 2, last - 1, 1).getValues();
      var data = sh.getRange(2, 3, last - 1,
        Math.max(sh.getLastColumn() - 2, 1)).getValues();
      var changed = false;
      statuses.forEach(function (s, i) {
        var hasData = data[i].some(function (v) {
          return _norm_(v);
        });
        if (hasData && !_norm_(s[0])) {
          s[0] = 'Not imported';
          changed = true;
        }
      });
      if (changed) {
        sh.getRange(2, 2, last - 1, 1).setValues(statuses);
      }
    }
  });
}

/* Starter headers per source sheet, matching the Field Map aliases.
 * Paste a real export over them freely; compile maps by name. */
/** @type {SourceTabHeaders} */
var SOURCE_TAB_HEADERS = {
  'Meta Leads': ['full_name', 'business_name', 'phone_number',
    'email', 'city', 'state', 'country', 'industry', 'website',
    'address'],
  'Canadian Leads': ['Full Name', 'Company Name', 'Phone', 'Email',
    'City', 'Province', 'Country', 'Industry', 'Website', 'Address'],
  'American Leads': ['Full Name', 'Company Name', 'Phone Number',
    'Email', 'City', 'State', 'Country', 'Industry', 'Website',
    'Address'],
  'Trade Show Leads': ['Full Name', 'Company Name', 'Phone', 'Email',
    'City', 'Province', 'Country', 'Industry', 'Website', 'Address']
};

/* Field Map grid (Luke, Dec 15): source sheet names across the top,
 * one row per CRM field down column A. Each cell holds the source
 * column name(s) in that sheet mapping to the CRM field
 * (comma-separated aliases allowed). Blank = not supplied. */
/** @type {FieldMapAliases} */
var FIELD_MAP_ALIASES = {
  'Customer Name': 'full_name, Full Name',
  'Company Name': 'business_name, Company Name, company_name',
  'Phone': 'phone_number, business_phone, Phone, Phone Number',
  'Email': 'email, email_1, Email',
  'City': 'city, City',
  'Province/State': 'state, Province',
  'Country': 'country, Country',
  'Industry': 'industry, Industry',
  'Website': 'website, Website',
  'Address': 'address, Address, street_address, Street Address',
  'Postal Code': 'postal_code, zip_code, Postal Code, Postal/Zip, zip'
};

/**
 * @function ensureFieldMapGrid
 * @description Builds/repairs the Field Map grid (source sheets across the top row, one CRM field per row down column A): adds missing CRM-field rows and source columns to an existing grid, transposes the brief v39/v40 layout (Source Sheet in A1, CRM fields across the top) back in place preserving every alias, migrates the oldest Source Sheet | Source Field | CRM Field layout, or seeds fresh from the starter aliases.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} fm  the Field Map sheet
 * @returns {void}
 */
function ensureFieldMapGrid(fm) {
  var headers = _headers_(fm);
  if (headers[0] === 'CRM Field') {
    // Grid exists: add any missing CRM-field rows / source columns.
    /** @type {Object.<string, boolean>} */
    var have = {};
    _rows_(fm).forEach(function (r) { have[_norm_(r[0])] = true; });
    var missingRows = CRM_HEADERS.filter(function (h) {
      return !have[h];
    });
    if (missingRows.length) {
      fm.getRange(Math.max(fm.getLastRow(), 1) + 1, 1,
        missingRows.length, 1)
        .setValues(missingRows.map(function (h) { return [h]; }));
    }
    var missingTabs = BLUEPRINTS.feeder.sourceTabs
      .filter(function (tab) { return headers.indexOf(tab) < 0; });
    if (missingTabs.length) {
      fm.getRange(1, fm.getLastColumn() + 1, 1, missingTabs.length)
        .setValues([missingTabs]).setFontWeight('bold');
    }
    // Only touch freeze panes when they are wrong: every Apps
    // Script call is a round trip, and this runs on each save
    // (Luke, Dec 30 — mapping save took ~2 minutes).
    if (fm.getFrozenRows() !== 1) fm.setFrozenRows(1);
    if (fm.getFrozenColumns() !== 1) fm.setFrozenColumns(1);
    return;
  }
  // Transpose the brief v39/v40 layout back (Source Sheet in A1,
  // CRM fields across the top, source sheets down column A),
  // migrate the oldest Source Sheet | Source Field | CRM Field
  // layout, or seed fresh. Every alias is preserved. | Source Field | CRM Field layout,
  // preserving every mapping, or seed fresh.
  /** @type {Object.<string, Object.<string, string[]>>} */
  var carried = {}; // sheet -> crmField -> [alias cells]
  /** @type {string[]} */
  var carriedFields = [];
  if (headers[0] === 'Source Sheet') {
    var v40Fields = headers.slice(1);
    v40Fields.forEach(function (cf) {
      if (cf && carriedFields.indexOf(cf) < 0) carriedFields.push(cf);
    });
    _rows_(fm).forEach(function (r) {
      var tab = _norm_(r[0]);
      if (!tab) return;
      // Keep the source column even when it has no aliases yet.
      carried[tab] = carried[tab] || {};
      v40Fields.forEach(function (cf, i) {
        var cell = _norm_(r[i + 1]);
        if (!cf || !cell) return;
        carried[tab][cf] = carried[tab][cf] || [];
        if (carried[tab][cf].indexOf(cell) < 0) {
          carried[tab][cf].push(cell);
        }
      });
    });
    fm.clear();
  } else if (headers[0] === 'Source Tab') {
    _rows_(fm).forEach(function (r) {
      var tab = _norm_(r[0]), sf = _norm_(r[1]), cf = _norm_(r[2]);
      if (!tab || !sf || !cf) return;
      if (carriedFields.indexOf(cf) < 0) carriedFields.push(cf);
      carried[tab] = carried[tab] || {};
      carried[tab][cf] = carried[tab][cf] || [];
      if (carried[tab][cf].indexOf(sf) < 0) carried[tab][cf].push(sf);
    });
    fm.clear();
  }
  var tabs = BLUEPRINTS.feeder.sourceTabs.slice();
  Object.keys(carried).forEach(function (tab) {
    if (tabs.indexOf(tab) < 0) tabs.push(tab);
  });
  var fields = CRM_HEADERS.slice();
  carriedFields.forEach(function (cf) {
    if (fields.indexOf(cf) < 0) fields.push(cf);
  });
  _setHeaders_(fm, ['CRM Field'].concat(tabs));
  var rows = fields.map(function (cf) {
    return [cf].concat(tabs.map(function (tab) {
      if (carried[tab] && carried[tab][cf]) {
        return carried[tab][cf].join(', ');
      }
      // A carried grid keeps its blanks blank; starter aliases
      // only seed a brand-new grid.
      if (Object.keys(carried).length) return '';
      return FIELD_MAP_ALIASES[cf] || '';
    }));
  });
  fm.getRange(2, 1, rows.length, tabs.length + 1).setValues(rows);
  fm.setFrozenRows(1);
  fm.setFrozenColumns(1);
}

/**
 * @function _fieldMapFor_
 * @description Reads one source sheet column of the Field Map into a source-field (lower-case) to CRM-field map, expanding comma-separated aliases.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss  the spreadsheet
 * @param {string} sourceTab  source sheet name
 * @returns {SourceFieldMap} map of lower-case source field to CRM field
 */
function _fieldMapFor_(ss, sourceTab) {
  var fm = _sheet_(ss, 'Field Map');
  /** @type {SourceFieldMap} */
  var map = {}; // source field (lower) -> CRM field
  if (!fm) return map;
  var headers = _headers_(fm);
  var col = -1;
  headers.forEach(function (h, i) {
    if (_key_(h) === _key_(sourceTab)) col = i;
  });
  if (col < 1) return map;
  _rows_(fm).forEach(function (r) {
    var crmField = _norm_(r[0]);
    if (!crmField) return;
    String(r[col] || '').split(',').forEach(function (alias) {
      var a = _norm_(alias);
      if (a) map[_key_(a)] = crmField;
    });
  });
  return map;
}

/**
 * @function _brandPrefix_
 * @description Derives the Customer Number prefix for a brand: first four letters, upper-case (LEAD when the brand has no letters).
 * @param {string} brand  brand name
 * @returns {string} the prefix, e.g. BRAN for Brand 1
 */
function _brandPrefix_(brand) {
  var letters = _norm_(brand).replace(/[^A-Za-z]/g, '').toUpperCase();
  return (letters.slice(0, 4) || 'LEAD');
}
/**
 * @function _nextCustomerNumber_
 * @description Finds the next Customer Number for the brand by scanning Lead Compiler and Already Added for the highest numeric suffix (floor 1000).
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss  the spreadsheet
 * @param {string} brand  brand name
 * @returns {CustomerNumbering} { prefix, next }
 */
function _nextCustomerNumber_(ss, brand) {
  var prefix = _brandPrefix_(brand);
  var max = 1000;
  ['Lead Compiler', 'Already Added'].forEach(function (name) {
    var sh = _sheet_(ss, name);
    if (!sh) return;
    var idx = _headerMap_(_headers_(sh))['Customer Number'];
    if (idx == null) return;
    _rows_(sh).forEach(function (r) {
      var m = _norm_(r[idx]).match(/(\d+)$/);
      if (m) max = Math.max(max, parseInt(m[1], 10));
    });
  });
  return { prefix: prefix, next: max + 1 };
}
/**
 * @function _leadIdentity_
 * @description Builds a duplicate-detection identity for a lead record: email first, then phone digits, then company/customer name.
 * @param {LeadRecord} rec  lead record keyed by CRM field
 * @returns {string} identity key
 */
function _leadIdentity_(rec) {
  var email = _key_(rec['Email']);
  if (email) return 'e:' + email;
  var phone = _norm_(rec['Phone']).replace(/\D/g, '');
  if (phone) return 'p:' + phone;
  return 'n:' + _key_(rec['Company Name'] || rec['Customer Name']);
}
/**
 * @function _existingIdentities_
 * @description Collects the identities (and Customer Numbers) of every lead already in Lead Compiler, Already Added, or Flagged Leads, so compile never duplicates or resurrects a taken lead.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss  the spreadsheet
 * @returns {IdentitySet} set of identity keys already present
 */
function _existingIdentities_(ss) {
  /** @type {IdentitySet} */
  var seen = {};
  ['Lead Compiler', 'Already Added', 'Flagged Leads'].forEach(
    function (name) {
      var sh = _sheet_(ss, name);
      if (!sh) return;
      var map = _headerMap_(_headers_(sh));
      _rows_(sh).forEach(function (r) {
        /** @type {LeadRecord} */
        var rec = {};
        CRM_HEADERS.forEach(function (h) {
          rec[h] = map[h] != null ? r[map[h]] : '';
        });
        seen[_leadIdentity_(rec)] = true;
        if (_norm_(rec['Customer Number'])) {
          seen['c:' + _key_(rec['Customer Number'])] = true;
        }
      });
    });
  return seen;
}

/**
 * @function compileLeads
 * @description Compiles ticked source-sheet leads through the Field Map into the Lead Compiler: brand stamped automatically, Lead Source set to the source sheet, Industry filled from source or Unassigned, excluded industries flagged instead of compiled, duplicates skipped, unmapped headers become new CRM fields (never dropped), and each source row Status written back (Imported / Flagged / Duplicate / Not imported).
 * @param {string} spreadsheetId  ID of the spreadsheet (from the bound wrapper)
 * @returns {CompileResult} { ok, brand, compiled, flagged, skippedDuplicates, newFields }, or { ok:false, message }
 */
function compileLeads(spreadsheetId) {
  var ss = _ss_(spreadsheetId);
  setupFeederTabs(ss);
  var brand = getSetting(spreadsheetId, 'FEEDER_BRAND');
  if (!brand) return { ok: false,
    message: 'Set FEEDER_BRAND in Settings first.' };
  var exclusions = getBrandIndustryExclusions(spreadsheetId, brand)
    .map(_key_);
  var seen = _existingIdentities_(ss);
  var numbering = _nextCustomerNumber_(ss, brand);
  // setupFeederTabs above ensures both sheets exist.
  var compiler = /** @type {GoogleAppsScript.Spreadsheet.Sheet} */ (_sheet_(ss, 'Lead Compiler'));
  var flagged = /** @type {GoogleAppsScript.Spreadsheet.Sheet} */ (_sheet_(ss, 'Flagged Leads'));
  /** @type {SheetRow[]} */
  var toCompile = [];
  /** @type {SheetRow[]} */
  var toFlag = [];
  var skipped = 0;
  /** @type {string[]} */
  var newFields = [];
  // Batched status write-back + cached lookups (Luke, Dec 30):
  // compile follows a mapping save, and per-row setValue calls
  // made the pair read as one ~2 minute save.
  /** @type {string|null} */
  var brandIndustry = null;

  var fmHeaders = _headers_(/** @type {GoogleAppsScript.Spreadsheet.Sheet} */ (_sheet_(ss, 'Field Map')));
  var sourceTabs = BLUEPRINTS.feeder.sourceTabs.slice();
  fmHeaders.slice(1).forEach(function (tab) {
    if (tab && sourceTabs.indexOf(tab) < 0) sourceTabs.push(tab);
  });
  sourceTabs.forEach(function (tab) {
    // Cast: the guard below handles a missing sheet at runtime;
    // the cast keeps null-narrowing inside the row closure.
    var sh = /** @type {GoogleAppsScript.Spreadsheet.Sheet} */ (_sheet_(ss, tab));
    if (!sh || sh.getLastRow() < 2) return;
    var headers = _headers_(sh);
    var map = _fieldMapFor_(ss, tab);
    // Any header not mapped and not a known CRM field becomes a
    // new field (Field Map row + compiler columns), never dropped.
    headers.forEach(function (h) {
      if (!_norm_(h) || h === 'Import?' || h === 'Status' ||
          map[_key_(h)] || CRM_HEADERS.indexOf(h) >= 0) return;
      saveHeaderMappings(spreadsheetId,
        [{ tab: tab, sourceField: h, crmField: h }]);
      ['Lead Compiler', 'Already Added', 'Flagged Leads']
        .forEach(function (name) {
          _ensureHeaders_(_ensureSheet_(ss, name), [h]);
        });
      map[_key_(h)] = h;
      if (newFields.indexOf(h) < 0) newFields.push(h);
    });
    var hasChecks = headers[0] === 'Import?';
    var outHeaders = _headers_(compiler).filter(Boolean);
    /** @type {Object.<number, string>} */
    var statusWrites = {};
    _rows_(sh).forEach(function (row, rowIdx) {
      var sheetRow = rowIdx + 2;
      var hasData = row.slice(hasChecks ? 2 : 0).some(function (v) {
        return _norm_(v);
      });
      if (!hasData) return;
      if (hasChecks && row[0] !== true) {
        if (!_norm_(row[1])) {
          statusWrites[sheetRow] = 'Not imported';
        }
        return;
      }
      /** @type {LeadRecord} */
      var rec = {};
      CRM_HEADERS.concat(newFields).forEach(function (h) {
        rec[h] = '';
      });
      headers.forEach(function (h, i) {
        // Import?/Status are the feeder's own control columns:
        // their write-back words (Not imported, Imported,
        // Duplicate, Flagged) never enter the lead record
        // (Luke, Dec 22 — "Not imported" was landing in the
        // dashboard Status dropdown and erroring).
        if (hasChecks && i < 2) return;
        var target = map[_key_(h)] ||
          (CRM_HEADERS.indexOf(h) >= 0 ? h : '');
        if (target && !_norm_(rec[target])) rec[target] = row[i];
      });
      if (!_norm_(rec['Company Name']) && !_norm_(rec['Customer Name'])
          && !_norm_(rec['Email']) && !_norm_(rec['Phone'])) {
        if (hasChecks) {
          statusWrites[sheetRow] = 'Skipped (no contact)';
        }
        return;
      }
      var identity = _leadIdentity_(rec);
      if (seen[identity]) {
        skipped++;
        if (hasChecks) {
          statusWrites[sheetRow] = 'Duplicate';
        }
        return;
      }
      seen[identity] = true;
      rec['Brand'] = brand;
      rec['Lead Source'] = tab;
      if (!_norm_(rec['Industry'])) {
        // Brand card industry inherits to new leads (Luke,
        // Dec 28); the profile is copied into this feeder's
        // Settings when the brand card is saved/connected.
        if (brandIndustry === null) {
          brandIndustry = getBrandProfile(spreadsheetId, brand)
            .industry || 'Unassigned';
        }
        rec['Industry'] = brandIndustry;
      }
      rec['Customer Number'] =
        numbering.prefix + '-' + (numbering.next++);
      var out = outHeaders.map(function (h) {
        return rec[h] != null ? rec[h] : '';
      });
      if (exclusions.indexOf(_key_(rec['Industry'])) >= 0) {
        toFlag.push(out);
        if (hasChecks) statusWrites[sheetRow] = 'Flagged';
      } else {
        toCompile.push(out);
        if (hasChecks) statusWrites[sheetRow] = 'Imported';
      }
    });
    // One setValues per contiguous run of status rows.
    var statusRows = Object.keys(statusWrites)
      .map(Number).sort(function (a, b) { return a - b; });
    for (var si = 0; si < statusRows.length;) {
      var runStart = statusRows[si];
      var run = [[statusWrites[runStart]]];
      si++;
      while (si < statusRows.length &&
          statusRows[si] === runStart + run.length) {
        run.push([statusWrites[statusRows[si]]]);
        si++;
      }
      sh.getRange(runStart, 2, run.length, 1).setValues(run);
    }
  });

  var width = _headers_(compiler).filter(Boolean).length;
  // Rows compiled before a later sheet added a field are shorter
  // than the final width; pad so the batched write fits.
  [toCompile, toFlag].forEach(function (rows) {
    rows.forEach(function (r) {
      while (r.length < width) r.push('');
    });
  });
  _ensureHeaders_(flagged, _headers_(compiler).filter(Boolean));
  if (toCompile.length) {
    compiler.getRange(compiler.getLastRow() + 1, 1,
      toCompile.length, width).setValues(toCompile);
  }
  if (toFlag.length) {
    flagged.getRange(flagged.getLastRow() + 1, 1,
      toFlag.length, width).setValues(toFlag);
  }
  return { ok: true, brand: brand, compiled: toCompile.length,
           flagged: toFlag.length, skippedDuplicates: skipped,
           newFields: newFields };
}

/**
 * @function takeLeadFromCompiler
 * @description Takes a lead off the Lead Compiler by Customer Number (called from the working spreadsheet when its brand-page checkbox is ticked): appends the row to Already Added in full CRM form and deletes it from the compiler, so it never reappears.
 * @param {string} feederSpreadsheetId  ID of this feeder spreadsheet
 * @param {string} customerNumber  Customer Number of the lead to take
 * @returns {SheetRow|null} the moved row values, or null when not found
 */
function takeLeadFromCompiler(feederSpreadsheetId, customerNumber) {
  var ss = _ss_(feederSpreadsheetId);
  var compiler = _sheet_(ss, 'Lead Compiler');
  var already = _ensureSheet_(ss, 'Already Added');
  if (!_headers_(already).length) _setHeaders_(already, CRM_HEADERS);
  if (!compiler) return null;
  var map = _headerMap_(_headers_(compiler));
  var rows = _rows_(compiler);
  for (var i = 0; i < rows.length; i++) {
    if (_key_(rows[i][map['Customer Number']]) ===
        _key_(customerNumber)) {
      var compHeaders = _headers_(compiler).filter(Boolean);
      var alreadyHeaders = _ensureHeaders_(already, compHeaders);
      var record = alreadyHeaders.map(function (h) {
        return map[h] != null ? rows[i][map[h]] : '';
      });
      already.getRange(already.getLastRow() + 1, 1, 1,
        alreadyHeaders.length).setValues([record]);
      compiler.deleteRow(i + 2);
      return record;
    }
  }
  return null;
}

/**
 * @function feederStatus
 * @description Counts feeder rows for the status dialogue: brand, leads on the compiler, Already Added, and Flagged.
 * @param {string} spreadsheetId  ID of the spreadsheet (from the bound wrapper)
 * @returns {FeederStatus} { brand, compiler, alreadyAdded, flagged }
 */
function feederStatus(spreadsheetId) {
  var ss = _ss_(spreadsheetId);
  /** @param {string} name @returns {number} */
  function count(name) {
    var sh = _sheet_(ss, name);
    return sh ? Math.max(sh.getLastRow() - 1, 0) : 0;
  }
  return {
    brand: getSetting(spreadsheetId, 'FEEDER_BRAND'),
    compiler: count('Lead Compiler'),
    alreadyAdded: count('Already Added'),
    flagged: count('Flagged Leads')
  };
}

/* ---- User-driven header mapping (Luke, Dec 15) ----
 * Owner pastes whatever headers a lead source has; this reads them
 * and lets the owner map each one into the Field Map grid.
 * Re-running adapts to new/renamed headers. */
/**
 * @function _suggestCrmField_
 * @description Suggests the CRM field a pasted source header most likely maps to: exact CRM header match first, then the starter alias table.
 * @param {string} sourceField  header text as pasted by the owner
 * @returns {string} suggested CRM field, or empty string
 */
function _suggestCrmField_(sourceField) {
  var key = _key_(sourceField);
  for (var i = 0; i < CRM_HEADERS.length; i++) {
    if (_key_(CRM_HEADERS[i]) === key) return CRM_HEADERS[i];
  }
  for (var cf in FIELD_MAP_ALIASES) {
    var aliases = FIELD_MAP_ALIASES[cf].split(',').map(_key_);
    if (aliases.indexOf(key) >= 0) return cf;
  }
  return '';
}

/**
 * @function getHeaderMappingState
 * @description Returns the header-mapping dialogue state: every source sheet with its headers, current mapping, and suggested CRM field, plus the CRM field list. User-driven mapping (Luke, Dec 15): the owner pastes whatever headers a lead source has and maps each one; re-running adapts to new/renamed headers. Light path only (Luke, Dec 22): reading headers must not run full feeder preparation — that took 18–26 s live and the dialogue looked stuck. Only the Field Map grid and any missing source sheets (with starter headers) are ensured here; checkboxes/status/Welcome/Settings repair belong to setup, Prepare and Compile.
 * @param {string} spreadsheetId  ID of the spreadsheet (from the bound wrapper)
 * @returns {HeaderMappingState} { tabs: [{ tab, headers: [{ name, mappedTo, suggestion }] }], crmFields }
 */
function getHeaderMappingState(spreadsheetId) {
  var ss = _ss_(spreadsheetId);
  var fm = _ensureSheet_(ss, 'Field Map');
  ensureFieldMapGrid(fm);
  BLUEPRINTS.feeder.sourceTabs.forEach(function (name) {
    var sh = _ensureSheet_(ss, name);
    if (!_headers_(sh).length && SOURCE_TAB_HEADERS[name]) {
      _setHeaders_(sh, SOURCE_TAB_HEADERS[name]);
    }
  });
  var fmHeaders = _headers_(fm);
  /** @type {SourceTabMapping[]} */
  var tabs = [];
  var sourceNames = BLUEPRINTS.feeder.sourceTabs.slice();
  fmHeaders.slice(1).forEach(function (tab) {
    if (tab && sourceNames.indexOf(tab) < 0) sourceNames.push(tab);
  });
  sourceNames.forEach(function (name) {
    var sh = _sheet_(ss, name);
    if (!sh) return;
    var headers = _headers_(sh).filter(function (h) {
      return _norm_(h) && h !== 'Import?' && h !== 'Status';
    });
    if (!headers.length) return;
    var map = _fieldMapFor_(ss, name);
    tabs.push({
      tab: name,
      headers: headers.map(function (h) {
        return {
          name: h,
          mappedTo: map[_key_(h)] || '',
          suggestion: _suggestCrmField_(h)
        };
      })
    });
  });
  return { tabs: tabs, crmFields: CRM_HEADERS };
}

/**
 * @function saveHeaderMappings
 * @description Saves owner-chosen header mappings into the Field Map grid: removes each source field from every row of its sheet column, then adds it to the chosen CRM field row (creating the row for a new field). A blank CRM field leaves the header unmapped/ignored. Batched (Luke, Dec 30): one grid read, mappings applied in memory, one write per changed column — never a re-read and cell write per mapping.
 * @param {string} spreadsheetId  ID of the spreadsheet (from the bound wrapper)
 * @param {FieldMapping[]} mappings  [{ tab, sourceField, crmField }]
 * @returns {SaveMappingsResult} { ok, saved }
 */
function saveHeaderMappings(spreadsheetId, mappings) {
  var ss = _ss_(spreadsheetId);
  // Callers run setup/compile first, which ensures the Field Map.
  var fm = /** @type {GoogleAppsScript.Spreadsheet.Sheet} */ (_sheet_(ss, 'Field Map'));
  ensureFieldMapGrid(fm);
  var list = mappings || [];
  if (!list.length) return { ok: true, saved: 0 };
  // Batched save (Luke, Dec 30): the old loop re-read the whole
  // grid twice per mapping and wrote cell by cell — dozens of
  // mappings meant hundreds of Apps Script round trips and a
  // ~2 minute save. Now: one read of the used grid, every
  // mapping applied in memory, then one setValues per changed
  // column (a handful of writes however many mappings).
  var lastRow = Math.max(fm.getLastRow(), 1);
  var width = Math.max(fm.getLastColumn(), 1);
  var grid = fm.getRange(1, 1, lastRow, width).getValues()
    .map(function (r) {
      return r.map(function (v) { return _norm_(v); });
    });
  var before = grid.map(function (r) { return r.slice(); });
  /** @param {number} w @returns {void} */
  function padTo(w) {
    grid.forEach(function (r) {
      while (r.length < w) r.push('');
    });
    before.forEach(function (r) {
      while (r.length < w) r.push('');
    });
  }
  list.forEach(function (m) {
    var tab = _norm_(m.tab), sf = _norm_(m.sourceField);
    var cf = _norm_(m.crmField);
    if (!tab || !sf) return;
    var col = grid[0].indexOf(tab);
    if (col < 1) {
      col = grid[0].length;
      padTo(col + 1);
      grid[0][col] = tab;
    }
    // Remove this source field from every row in the sheet column.
    for (var i = 1; i < grid.length; i++) {
      var aliases = String(grid[i][col] || '').split(',')
        .map(_norm_).filter(function (a) {
          return a && _key_(a) !== _key_(sf);
        });
      grid[i][col] = aliases.join(', ');
    }
    if (!cf) return; // unmapped / ignored: leave absent
    // Add to the chosen CRM field row (create row if new field).
    var rowIdx = -1;
    for (var j = 1; j < grid.length; j++) {
      if (_key_(grid[j][0]) === _key_(cf)) rowIdx = j;
    }
    if (rowIdx < 0) {
      rowIdx = grid.length;
      var fresh = [];
      for (var k = 0; k < grid[0].length; k++) fresh.push('');
      fresh[0] = cf;
      grid.push(fresh);
      before.push(fresh.map(function () { return ''; }));
    }
    var existing = String(grid[rowIdx][col] || '').split(',')
      .map(_norm_).filter(Boolean);
    if (existing.map(_key_).indexOf(_key_(sf)) < 0) {
      existing.push(sf);
    }
    grid[rowIdx][col] = existing.join(', ');
  });
  // One write per changed column; untouched columns (and any
  // formatting/formulas in them) are left exactly as they were.
  for (var c = 0; c < grid[0].length; c++) {
    var changed = false;
    for (var r = 0; r < grid.length; r++) {
      if (grid[r][c] !== before[r][c]) { changed = true; break; }
    }
    if (!changed) continue;
    var range = fm.getRange(1, c + 1, grid.length, 1)
      .setValues(grid.map(function (row) { return [row[c]]; }));
    if (c >= width) range.setFontWeight('bold');
  }
  return { ok: true, saved: list.length };
}

/**
 * @function prepareFeeder
 * @description Bound-callable feeder preparation (also runs inside setup/compile): builds feeder spreadsheets, hides working spreadsheet's sheets carried over from the template copy (nothing deleted), and clears any Dashboard Header Location table wrongly seeded into feeder Settings.
 * @param {string} spreadsheetId  ID of the spreadsheet (from the bound wrapper)
 * @returns {OkResult} { ok }
 */
function prepareFeeder(spreadsheetId) {
  var ss = _ss_(spreadsheetId);
  setupFeederTabs(ss);
  // A feeder copied from the template still carries working spreadsheets;
  // hide them so only feeder spreadsheets show (nothing deleted).
  ['Action Dashboard', 'CRM', 'CRM Sync'].forEach(function (name) {
    var sh = _sheet_(ss, name);
    if (sh && !sh.isSheetHidden()) sh.hideSheet();
  });
  // Dashboard Header Location belongs to the working spreadsheet;
  // clear it from feeder Settings if an earlier seed put it there.
  var settings = _sheet_(ss, SETTINGS_SHEET);
  if (settings && settings.getMaxColumns() >= 30 &&
      _norm_(settings.getRange(1, 30).getValue()) ===
        'Dashboard Headers') {
    settings.getRange(1, 30,
      Math.max(settings.getLastRow(), 1), 3).clearContent();
  }
  return { ok: true };
}

/**
 * @function addSourceSheet
 * @description Adds a lead sheet to a feeder (Luke, Dec 22): creates the sheet when it does not exist, or adopts an existing unrecognised sheet under that name, then recognises it as a lead source — a Field Map column under its name (which is what Map source headers, Prepare and Compile read) plus Import? checkboxes and a Status column. System sheets are refused, and a sheet already recognised is reported as such without changing anything. The new sheet is activated so the owner can paste leads straight away (headers + leads from column C, beside Import?/Status).
 * @param {string} spreadsheetId  ID of the feeder spreadsheet (from the bound wrapper)
 * @param {string} name  lead sheet name, e.g. "Website Leads"; becomes the Lead Source stamped at compile
 * @returns {AddSourceSheetResult} { ok, name, created } or { ok:false, message }
 */
function addSourceSheet(spreadsheetId, name) {
  var ss = _ss_(spreadsheetId);
  var sheetName = _norm_(name);
  if (!sheetName) {
    return { ok: false, message: 'Give the lead sheet a name first.' };
  }
  if (sheetName.length > 100 || /[\[\]*\/\\?:]/.test(sheetName)) {
    return { ok: false,
      message: 'That name cannot be a sheet name. ' +
        'Avoid [ ] * / \\ ? : and keep it under 100 characters.' };
  }
  var reserved = ['Lead Compiler', 'Already Added', 'Flagged Leads',
    'Field Map', 'Settings', 'Welcome', 'Getting Started',
    'Action Dashboard', 'CRM', 'CRM Sync'];
  if (reserved.some(function (r) {
    return _key_(r) === _key_(sheetName);
  })) {
    return { ok: false,
      message: '"' + sheetName + '" is a system sheet, so it ' +
        'cannot also be a lead sheet. Pick another name.' };
  }
  var fm = _ensureSheet_(ss, 'Field Map');
  ensureFieldMapGrid(fm);
  var recognised = _headers_(fm).slice(1).some(function (tab) {
    return _key_(tab) === _key_(sheetName);
  }) || BLUEPRINTS.feeder.sourceTabs.some(function (tab) {
    return _key_(tab) === _key_(sheetName);
  });
  var existing = _sheet_(ss, sheetName);
  if (recognised && existing) {
    return { ok: false,
      message: '"' + sheetName + '" is already a lead sheet ' +
        'in this feeder.' };
  }
  var sh = existing || ss.insertSheet(sheetName);
  if (!recognised) {
    fm.getRange(1, fm.getLastColumn() + 1).setValue(sheetName)
      .setFontWeight('bold');
  }
  // Import?/Status preparation now includes the new sheet,
  // because prepareSourceTabs reads the Field Map columns.
  prepareSourceTabs(ss);
  try { sh.activate(); } catch (e) {}
  return { ok: true, name: sheetName, created: !existing };
}
