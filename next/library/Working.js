/**
 * Working.js — MS-CRM vNext working module (one per salesperson).
 * Brand pages (A checkbox / B status / C1 IMPORTRANGE), Action
 * Dashboard queue, master CRM save, per-brand email with
 * Send-mail-as alias chosen by the lead's stamped Brand.
 * @returns {void}
 */

/**
 * @function setupWorkingTabs
 * @description Builds/repairs the working spreadsheet's sheets: Settings, blueprint sheets, CRM and CRM Sync with CRM headers, Action Dashboard form (built from the Dashboard Header Location table when no queue header exists), and one brand page per USER_BRANDS entry.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss  the spreadsheet
 */
function setupWorkingTabs(ss) {
  ensureSettings(ss);
  applyBlueprint(ss, 'working');
  ['CRM', 'CRM Sync'].forEach(function (name) {
    var sh = _ensureSheet_(ss, name);
    if (!_headers_(sh).length) _setHeaders_(sh, CRM_HEADERS);
  });
  // Action Dashboard: form on top, queue below (built from the
  // Dashboard Header Location table; runs at setup and on open).
  if (!_queueHeaderRow_(_ensureSheet_(ss, 'Action Dashboard'))) {
    buildDashboardForm(ss);
  }
  getBrands(ss.getId()).forEach(function (brand) {
    ensureBrandPage(ss, brand);
  });
}

/**
 * @function ensureBrandPage
 * @description Creates/repairs a brand page: Use checkbox column A, Status column B with saved / in dashboard / new formulas (rows 2..501, written once), and the feeder IMPORTRANGE in C1 when a feeder URL is saved for the brand.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss  the spreadsheet
 * @param {string} brand  brand name; also the page sheet name
 * @returns {GoogleAppsScript.Spreadsheet.Sheet} the brand page
 */
function ensureBrandPage(ss, brand) {
  var sh = _ensureSheet_(ss, brand);
  if (_norm_(sh.getRange('A1').getValue()) !== 'Use') {
    sh.getRange('A1').setValue('Use').setFontWeight('bold');
    sh.getRange('B1').setValue('Status').setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.setColumnWidth(1, 50);
    sh.setColumnWidth(2, 110);
  }
  // Checkbox + status formula rows 2..501, written once only
  // (re-runs skip; status reads the Customer Number beside it
  // against CRM and Action Dashboard). Check the FORMULA, not the
  // value: B2's formula returns "" while C2 is empty, so a value
  // check rewrote all 500 rows on every setup re-run.
  if (_norm_(sh.getRange('B2').getFormula()) === '') {
    var checks = [], statuses = [];
    for (var r = 2; r <= 501; r++) {
      checks.push([false]);
      statuses.push(['=IF(C' + r + '="","",IF(ISNUMBER(MATCH(C' + r +
        ',CRM!$A$2:$A$2000,0)),"saved",IF(ISNUMBER(MATCH(C' + r +
        ',\'Action Dashboard\'!$A$2:$A$2000,0)),"in dashboard","new")))']);
    }
    sh.getRange(2, 1, 500, 1).setValues(checks).insertCheckboxes();
    sh.getRange(2, 2, 500, 1).setValues(statuses);
  }
  var url = getFeederUrl(ss.getId(), brand);
  if (url) writeImportFormula(sh, url);
  return sh;
}

/**
 * @function writeImportFormula
 * @description Writes the live-pull IMPORTRANGE into C1 of a brand page: Lead Compiler headers and rows spill right/down from the feeder, wide enough (A1:AZ1000) for extra fields discovered at compile.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} brandSheet  the brand page
 * @param {string} feederUrl  feeder spreadsheet URL
 * @returns {void}
 */
function writeImportFormula(brandSheet, feederUrl) {
  // C1 spills right: compiler headers + rows, live pull. Wide
  // range so extra fields discovered at compile spill too.
  brandSheet.getRange('C1').setFormula(
    '=IMPORTRANGE("' + feederUrl + '","Lead Compiler!A1:AZ1000")');
}

/**
 * @function connectFeeder
 * @description Connects a feeder to a brand page: validates the address, adds the brand to the USER_BRANDS settings list if new, saves the feeder URL in Settings, ensures the brand page, writes the import formula, and seeds that brand's Template Links rows. First connection needs the one-time Allow access click on the brand page.
 * @param {string} spreadsheetId  ID of the spreadsheet (from the bound wrapper)
 * @param {string} brand  brand name
 * @param {string} feederUrl  feeder spreadsheet URL or ID
 * @returns {ConnectFeederResult} { ok, brand, url, note }, or { ok:false, message }
 */
function connectFeeder(spreadsheetId, brand, feederUrl) {
  var ss = _ss_(spreadsheetId);
  var id = _idFromUrl_(feederUrl);
  if (!id) return { ok: false, message: 'That does not look like a spreadsheet address.' };
  var url = 'https://docs.google.com/spreadsheets/d/' + id;
  addBrand(spreadsheetId, brand);
  setFeederUrl(spreadsheetId, brand, url);
  var sh = ensureBrandPage(ss, brand);
  writeImportFormula(sh, url);
  seedTemplateLinks(ss);
  // Brand card travels to the feeder so compile inherits the
  // brand industry for new leads (Luke, Dec 28).
  _propagateBrandProfile_(getBrandProfile(spreadsheetId, brand),
    url);
  return { ok: true, brand: brand, url: url,
    note: 'First time only: click Allow access on the brand page ' +
          'so the import can run.' };
}

/**
 * @function regenerateBrandPages
 * @description Regenerates every brand page from USER_BRANDS and re-seeds Template Links.
 * @param {string} spreadsheetId  ID of the spreadsheet (from the bound wrapper)
 * @returns {RegenerateResult} { ok, brands }
 */
function regenerateBrandPages(spreadsheetId) {
  var ss = _ss_(spreadsheetId);
  var brands = getBrands(spreadsheetId);
  brands.forEach(function (brand) { ensureBrandPage(ss, brand); });
  seedTemplateLinks(ss);
  return { ok: true, brands: brands };
}

/**
 * @function _isApproved_
 * @description Reads an Approved stamp cell value (Settings AA): true only for boolean true or the text TRUE/yes — everything else (blank, FALSE) means not approved, so a template is never sendable by accident (Luke, Dec 25).
 * @param {CellValue} value  cell value from Settings AA
 * @returns {boolean} true when the Approved stamp is ticked
 */
function _isApproved_(value) {
  return value === true || _key_(value) === 'true' ||
    _key_(value) === 'yes';
}

/**
 * @function _stampApproved_
 * @description Writes the Approved stamp (Settings AA checkbox) for one brand + title Template Links row, creating the row (unlinked, default subject) when it does not exist yet, so the designer's Approved for send tick always lands on the right Settings line (Luke, Dec 25).
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss  the working spreadsheet
 * @param {string} brand  brand name
 * @param {string} title  template title
 * @param {boolean} approved  stamp ticked or cleared
 * @returns {number} Settings row stamped (1-based)
 */
function _stampApproved_(ss, brand, title, approved) {
  var sh = ensureSettings(ss);
  var last = Math.max(sh.getLastRow(), 2);
  var rows = sh.getRange(2, 23, last - 1, 2).getValues();
  for (var i = 0; i < rows.length; i++) {
    if (_key_(rows[i][0]) === _key_(brand) &&
        _key_(rows[i][1]) === _key_(title)) {
      sh.getRange(i + 2, 27).insertCheckboxes()
        .setValue(!!approved);
      return i + 2;
    }
  }
  sh.getRange(last + 1, 23, 1, 5).setValues(
    [[brand, title, '', subjectForKey(brand, title),
      !!approved]]);
  sh.getRange(last + 1, 27).insertCheckboxes()
    .setValue(!!approved);
  return last + 1;
}

/**
 * @function seedTemplateLinks
 * @description Seeds/compacts the Template Links table (Settings W:AA): one Brand | Key | Link | Subject | Approved row per brand template key, existing rows (links and Approved stamps) preserved and compacted up from row 2, missing rows added unapproved with a default subject. Existing templates are never approved for the owner — the stamp is theirs to tick (Luke, Dec 25).
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss  the spreadsheet
 * @returns {number} number of Template Links rows
 */
function seedTemplateLinks(ss) {
  var sh = ensureSettings(ss);
  var scanLast = Math.max(sh.getLastRow(), 2);
  /** @type {SheetRow[]} */
  var existingRows = [];
  /** @type {Object.<string, boolean>} */
  var existing = {};
  sh.getRange(2, 23, scanLast - 1, 5).getValues().forEach(function (r) {
    if (_norm_(r[0]) && _norm_(r[1])) {
      var k = _key_(r[0]) + '|' + _key_(r[1]);
      if (!existing[k]) {
        existing[k] = true;
        existingRows.push([r[0], r[1], r[2], r[3],
          _isApproved_(r[4])]);
      }
    }
  });
  getBrands(ss.getId()).forEach(function (brand) {
    TEMPLATE_KEYS.forEach(
      function (key) {
        if (!existing[_key_(brand) + '|' + _key_(key)]) {
          existingRows.push([brand, key, '',
            subjectForKey(brand, key), false]);
        }
      });
  });
  if (existingRows.length) {
    sh.getRange(2, 23, existingRows.length, 5)
      .setValues(existingRows);
    sh.getRange(2, 27, existingRows.length, 1)
      .insertCheckboxes();
    var clearFrom = 2 + existingRows.length;
    if (scanLast >= clearFrom) {
      sh.getRange(clearFrom, 23, scanLast - clearFrom + 1, 5)
        .clearContent();
    }
  }
  return existingRows.length;
}
/**
 * @function subjectForKey
 * @description Default email subject for a template key and brand, with a [SALON_NAME] placeholder filled at send time.
 * @param {string} brand  brand name
 * @param {string} key  template key, e.g. Introduction
 * @returns {string} the default subject line
 */
function subjectForKey(brand, key) {
  /** @type {Object.<string, string>} */
  var map = {
    'Introduction': 'An introduction — ' + brand + ' for [SALON_NAME]',
    'Voicemail Left': 'Sorry I missed you — ' + brand + ' for [SALON_NAME]',
    'General Info': brand + ' at [SALON_NAME] — a quick look',
    'About Us': 'A little about us — ' + brand,
    'Website Info': brand + ' — the details online',
    'Pricing': brand + ' pricing for [SALON_NAME]',
    'Follow-up 1': 'Quick follow-up — ' + brand + ' for [SALON_NAME]',
    'Follow-up 2': 'Still thinking it over? — ' + brand,
    'Follow-up 3': 'Should I close your file? — ' + brand,
    'Re-engagement': 'It has been a while — ' + brand + ' for [SALON_NAME]'
  };
  return map[key] || (key + ' — ' + brand + ' for [SALON_NAME]');
}

/* -------- Call queue: A:G summary + hidden Queue Data -------- *
 * Luke, Dec 22: the queue on the Action Dashboard is no wider
 * than column G (one scrolling direction only); full lead
 * records live on the hidden Queue Data sheet, and the first
 * queued lead loads straight into the form viewport. */
/** @type {string[]} */
var QUEUE_DISPLAY_HEADERS = ['Customer Number', 'Brand',
  'Company Name', 'Customer Name', 'Phone', 'Email',
  'Lead Source'];
var QUEUE_DATA_SHEET = 'Queue Data';

/* Form field -> record field aliases (Luke, Dec 22 audit):
 * the dashboard form labels differ from CRM record fields;
 * without these, data that exists never shows. */
 /** @type {Object.<string, string>} */
var FORM_FIELD_ALIASES = {
  'Full name': 'Customer Name',
  'Street Address': 'Address',
  'Postal/Zip': 'Postal Code',
  'Intent': 'Intention',
  'Position': 'Occupation',
  'Assigned Rep': 'Assigned Rep',
  'Mobile Number': 'Mobile',
  'Purchase': 'Purchased',
  'Comments': 'Notes'
};

/**
 * @function _prepareLeadForQueue_
 * @description Import preparation (Luke, Dec 22: fill everything already known at queue import, so the caller never types what the system holds): phone/mobile cleansed to digits only (the Oct 27 cleanse — p:+19132683427 becomes 19132683427), feeder write-back status words scrubbed, Assigned Rep defaulted to the spreadsheet owner's name, First/Last Name split from Customer Name when blank, full_address composed from the address parts when blank (and split back best-effort when only the combined address arrived), City & Province combined with a comma. Existing values are never overwritten.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss  the working spreadsheet
 * @param {LeadRecord} rec  lead record, mutated in place
 * @returns {LeadRecord} the prepared record
 */
function _prepareLeadForQueue_(ss, rec) {
  ['Phone', 'Mobile'].forEach(function (f) {
    if (_norm_(rec[f])) {
      rec[f] = _norm_(rec[f]).replace(/\D/g, '');
    }
  });
  if (['not imported', 'imported', 'duplicate', 'flagged',
       'skipped (no contact)'].indexOf(_key_(rec['Status'])) >= 0) {
    rec['Status'] = '';
  }
  if (!_norm_(rec['Industry']) ||
      _key_(rec['Industry']) === 'unassigned') {
    // New leads inherit the brand card industry (Luke, Dec 28)
    // when the source did not name one.
    var brandIndustry = getBrandProfile(ss.getId(),
      _norm_(rec['Brand'])).industry;
    if (brandIndustry) rec['Industry'] = brandIndustry;
  }
  if (!_norm_(rec['Assigned Rep'])) {
    rec['Assigned Rep'] = _norm_(rec['Assigned']) ||
      getSetting(ss.getId(), 'USER_FULLNAME') || '';
  }
  var fullName = _norm_(rec['Customer Name']);
  if (fullName && (!_norm_(rec['First Name']) ||
      !_norm_(rec['Last Name']))) {
    var parts = fullName.split(/\s+/);
    if (!_norm_(rec['First Name'])) rec['First Name'] = parts[0];
    if (!_norm_(rec['Last Name']) && parts.length > 1) {
      rec['Last Name'] = parts.slice(1).join(' ');
    }
  }
  if (!_norm_(rec['full_address'])) {
    rec['full_address'] = [_norm_(rec['Address']),
      _norm_(rec['City']), _norm_(rec['Province/State']),
      _norm_(rec['Postal Code']), _norm_(rec['Country'])]
      .filter(Boolean).join(', ');
  } else if (!_norm_(rec['Address']) && !_norm_(rec['City'])) {
    var bits = _norm_(rec['full_address']).split(',')
      .map(function (b) { return b.trim(); })
      .filter(Boolean);
    if (bits.length >= 2) {
      rec['Address'] = bits[0];
      rec['City'] = bits[1];
      if (bits[2]) rec['Province/State'] = bits[2];
      if (bits[3]) rec['Postal Code'] = bits[3];
      if (bits[4]) rec['Country'] = bits[4];
    }
  }
  rec['City & Province'] = [_norm_(rec['City']),
    _norm_(rec['Province/State'])].filter(Boolean).join(', ');
  return rec;
}

/**
 * @function _formValueCells_
 * @description Maps each dashboard form field to its value cell from the Dashboard Header Location table, skipping fields with no cell location, duplicates, and headers colliding with another field's value cell (Luke, Dec 22: a skipped field must write nothing — the stray G13 phone). Shared by form load, form edit write-back, and Log call time.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss  the working spreadsheet
 * @returns {Object.<string, CellPosition>} field to { row, col }
 */
function _formValueCells_(ss) {
  var table = _dashboardTable_(ss);
  /** @type {Object.<string, string>} */
  var valueCells = {};
  table.forEach(function (e) {
    if (!e.pos) return;
    var vr = e.pos.row + (e.direction === 'DOWN' ? 1
      : e.direction === 'UP' ? -1 : 0);
    var vc = e.pos.col + (e.direction === 'RIGHT' ? 1
      : e.direction === 'LEFT' ? -1 : 0);
    valueCells[vr + ',' + vc] = e.field;
  });
  /** @type {Object.<string, CellPosition>} */
  var out = {};
  /** @type {Object.<string, boolean>} */
  var seenHeaders = {};
  table.forEach(function (e) {
    if (!e.pos || out[e.field]) return;
    var key = e.pos.row + ',' + e.pos.col;
    if (seenHeaders[key]) return;
    seenHeaders[key] = true;
    if (valueCells[key] && valueCells[key] !== e.field) return;
    var vRow = e.pos.row + (e.direction === 'DOWN' ? 1
      : e.direction === 'UP' ? -1 : 0);
    var vCol = e.pos.col + (e.direction === 'RIGHT' ? 1
      : e.direction === 'LEFT' ? -1 : 0);
    if (vRow < 1 || vCol < 1 || vCol > 7) return;
    out[e.field] = { row: vRow, col: vCol };
  });
  return out;
}

/**
 * @function _trimDashboard_
 * @description Trims the Action Dashboard to Luke's Dec 22 shape: 50 rows, columns A:H (H one blank buffer column), gridlines off so only formatted borders show, G wide for Lead Source, H narrow.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} dash  the Action Dashboard sheet
 * @returns {void}
 */
function _trimDashboard_(dash) {
  try { dash.setHiddenGridlines(true); } catch (e) {}
  if (dash.getMaxColumns() > 8) {
    try { dash.deleteColumns(9, dash.getMaxColumns() - 8); }
    catch (e) {}
  } else if (dash.getMaxColumns() < 8) {
    try {
      dash.insertColumnsAfter(dash.getMaxColumns(),
        8 - dash.getMaxColumns());
    } catch (e) {}
  }
  if (dash.getMaxRows() > 50) {
    try { dash.deleteRows(51, dash.getMaxRows() - 50); }
    catch (e) {}
  } else if (dash.getMaxRows() < 50) {
    try {
      dash.insertRowsAfter(dash.getMaxRows(),
        50 - dash.getMaxRows());
    } catch (e) {}
  }
  try { dash.getRange(1, 8, 50, 1).clearContent(); } catch (e) {}
  try {
    dash.setColumnWidth(7, 210);
    dash.setColumnWidth(8, 44);
  } catch (e) {}
}

/**
 * @function _queueData_
 * @description Ensures the hidden Queue Data sheet holding full queued lead records (CRM headers, growing for extra fields), so the visible Action Dashboard queue can stay A:G wide.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss  the working spreadsheet
 * @returns {GoogleAppsScript.Spreadsheet.Sheet} the Queue Data sheet
 */
function _queueData_(ss) {
  var data = _ensureSheet_(ss, QUEUE_DATA_SHEET);
  if (!_headers_(data).filter(Boolean).length) {
    _setHeaders_(data, CRM_HEADERS);
  }
  try { if (!data.isSheetHidden()) data.hideSheet(); } catch (e) {}
  return data;
}

/**
 * @function _ensureQueue_
 * @description Ensures the call queue shape (Luke, Dec 22): builds the dashboard form when missing, migrates any legacy wide queue records (full CRM headers across the dashboard) into hidden Queue Data without losing a field, rewrites the visible queue as the A:G summary (Customer Number, Brand, Company Name, Customer Name, Phone, Email, Lead Source), and deletes dashboard columns beyond G so the sheet scrolls one way only.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss  the working spreadsheet
 * @returns {QueueState} { dash, qRow, data, dataHeaders }
 */
function _ensureQueue_(ss) {
  var dash = _ensureSheet_(ss, 'Action Dashboard');
  if (!_queueHeaderRow_(dash)) buildDashboardForm(ss);
  var qRow = _queueHeaderRow_(dash);
  var data = _queueData_(ss);
  var dataHeaders = _headers_(data).filter(Boolean);
  // Migrate legacy wide queue records into Queue Data.
  var legacyHeaders = dash.getRange(qRow, 1, 1,
    Math.max(dash.getLastColumn(), 1)).getValues()[0]
    .map(function (h) { return String(h || '').trim(); });
  // Adopt every visible queue row not yet on Queue Data —
  // legacy wide rows keep every field; A:G summary rows keep
  // their display fields. Nothing queued is ever wiped.
  if (dash.getLastRow() > qRow) {
    /** @type {Object.<string, boolean>} */
    var existing = {};
    _rows_(data).forEach(function (r) {
      var map = _headerMap_(dataHeaders);
      existing[_key_(r[map['Customer Number']]) + '|' +
        _key_(r[map['Brand']])] = true;
    });
    var legacyRows = dash.getRange(qRow + 1, 1,
      dash.getLastRow() - qRow,
      Math.max(dash.getLastColumn(), 1)).getValues();
    legacyRows.forEach(function (r) {
      /** @type {LeadRecord} */
      var rec = {};
      legacyHeaders.forEach(function (h, i) {
        if (h) rec[h] = r[i];
      });
      if (!_norm_(rec['Customer Number'])) return;
      var key = _key_(rec['Customer Number']) + '|' +
        _key_(rec['Brand']);
      if (existing[key]) return;
      existing[key] = true;
      dataHeaders = _ensureHeaders_(data, Object.keys(rec));
      data.getRange(data.getLastRow() + 1, 1, 1,
        dataHeaders.length).setValues([dataHeaders.map(
          function (h) { return rec[h] != null ? rec[h] : ''; })]);
    });
  }
  // Prepare every queued record (cleanse/derive/default) and
  // write back any change, so already-queued leads gain the
  // import preparation too (Luke, Dec 22).
  dataHeaders = _ensureHeaders_(data,
    ['Assigned Rep', 'First Name', 'Last Name', 'full_address',
     'City & Province', 'Mobile', 'Call time']);
  var prepMap = _headerMap_(dataHeaders);
  _rows_(data).forEach(function (r, i) {
    if (!_norm_(r[prepMap['Customer Number']])) return;
    /** @type {LeadRecord} */
    var rec = {};
    dataHeaders.forEach(function (h) { rec[h] = r[prepMap[h]]; });
    var before = JSON.stringify(rec);
    _prepareLeadForQueue_(ss, rec);
    if (JSON.stringify(rec) !== before) {
      data.getRange(i + 2, 1, 1, dataHeaders.length)
        .setValues([dataHeaders.map(function (h) {
          return rec[h] != null ? rec[h] : '';
        })]);
    }
  });
  // Rewrite the visible queue as the A:G summary of Queue Data.
  var map2 = _headerMap_(dataHeaders);
  var records = _rows_(data).filter(function (r) {
    return _norm_(r[map2['Customer Number']]);
  });
  var clearRows = Math.max(dash.getLastRow() - qRow, 0);
  if (clearRows) {
    dash.getRange(qRow + 1, 1, clearRows,
      Math.max(dash.getLastColumn(), 7)).clearContent();
  }
  dash.getRange(qRow, 1, 1, 7)
    .setValues([QUEUE_DISPLAY_HEADERS]).setFontWeight('bold');
  var visible = records.slice(0, Math.max(50 - qRow, 0));
  if (visible.length) {
    dash.getRange(qRow + 1, 1, visible.length, 7).setValues(
      visible.map(function (r) {
        return QUEUE_DISPLAY_HEADERS.map(function (h) {
          var v = map2[h] != null ? r[map2[h]] : '';
          // Display only (Luke, Dec 29): standard phone format
          // in the visible queue; Queue Data keeps raw digits.
          return h === 'Phone' ? _formatPhoneDisplay_(v) : v;
        });
      }));
  }
  // Luke's shape: 50 rows, A:H with H buffer, gridlines off.
  _trimDashboard_(dash);
  return { dash: dash, qRow: qRow, data: data,
           dataHeaders: dataHeaders };
}

/**
 * @function _loadDashboardForm_
 * @description Loads a queued lead into the Action Dashboard form viewport (value cells from the Dashboard Header Location table; Full name reads Customer Name, Mobile/Mobile Number read Phone, City & Province joins City and Province/State), or clears every form value cell when passed null. Ticking a lead loads it in the same click — no extra step (Luke, Dec 22).
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss  the working spreadsheet
 * @param {LeadRecord|null} rec  lead record to load, or null to clear
 * @returns {void}
 */
function _loadDashboardForm_(ss, rec) {
  var dash = _ensureSheet_(ss, 'Action Dashboard');
  var checkboxFields = getList(ss.getId(), 'Checkbox fields');
  /** @type {Object.<string, string>} */
  var dropdowns = {
    'Status': 'Status options',
    'Follow-up': 'Follow-up options',
    // Info to be sent validates from the Settings K QUERY
    // spill (approved titles for the loaded brand), applied
    // by _ensureInfoDropdown_ below — never a fixed list.
  };
  var cells = _formValueCells_(ss);
  Object.keys(cells).forEach(function (field) {
    var pos = cells[field];
    /** @type {CellValue} */
    var value = '';
    if (rec) {
      var recordField = FORM_FIELD_ALIASES[field] || field;
      value = rec[recordField] != null ? rec[recordField] : '';
      if (!_norm_(value) && rec[field] != null) value = rec[field];
      if (field === 'City & Province' && !_norm_(value)) {
        value = [_norm_(rec['City']),
          _norm_(rec['Province/State'])].filter(Boolean).join(', ');
      }
      // Mobile shows only a distinct mobile number, never a
      // copy of Phone (Luke, Dec 22: phone appeared 3 times).
      if (field === 'Mobile' &&
          _norm_(value).replace(/\D/g, '') ===
            _norm_(rec['Phone']).replace(/\D/g, '')) {
        value = '';
      }
      // Dropdown fields load only a value in their list;
      // anything else leaves the cell blank, never an error
      // (Luke, Dec 22: "Not imported" in Status).
      // Display only (Luke, Dec 29): Phone/Mobile read in
      // standard format in the form; write-back cleanses to
      // digits, so the stored record never changes shape.
      if ((field === 'Phone' || field === 'Mobile' ||
           field === 'Mobile Number') && _norm_(value)) {
        value = _formatPhoneDisplay_(value);
      }
      if (dropdowns[field] && _norm_(value) &&
          getList(ss.getId(), dropdowns[field])
            .indexOf(_norm_(value)) < 0) {
        value = '';
      }
    }
    var cell = dash.getRange(pos.row, pos.col);
    if (field === 'Call time') {
      try { cell.setNumberFormat('h:mm:ss AM/PM'); } catch (e) {}
    }
    if (field === 'Follow-up date/time') {
      try { cell.setNumberFormat('yyyy-mm-dd h:mm AM/PM'); }
      catch (e) {}
    }
    if (checkboxFields.indexOf(field) >= 0) {
      cell.setValue(value === true ||
        _norm_(value).toUpperCase() === 'TRUE');
    } else {
      cell.setValue(value);
    }
  });
}

/**
 * @function logCallTime
 * @description Log call time (Luke, Dec 22): stamps the current date/time into the form Call time value cell and the first queued lead's record, unticks the Log call time tick-box, and returns the stamp. Bound to the dashboard tick-box below Call time and CRM Menu -> Log call time.
 * @param {string} spreadsheetId  ID of the working spreadsheet (from the bound wrapper)
 * @returns {LogCallTimeResult} { ok, at, customerNumber }
 */
function logCallTime(spreadsheetId) {
  var ss = _ss_(spreadsheetId);
  var q = _ensureQueue_(ss);
  var now = new Date();
  var cells = _formValueCells_(ss);
  var callCell = cells['Call time'] || { row: 5, col: 1 };
  q.dash.getRange(callCell.row, callCell.col).setValue(now)
    .setNumberFormat('h:mm:ss AM/PM');
  try {
    q.dash.getRange(callCell.row + 1, callCell.col)
      .setValue(false);
  } catch (e) {}
  var map = _headerMap_(q.dataHeaders);
  var rows = _rows_(q.data);
  var customerNumber = '';
  for (var i = 0; i < rows.length; i++) {
    if (!_norm_(rows[i][map['Customer Number']])) continue;
    customerNumber = _norm_(rows[i][map['Customer Number']]);
    var headers = _ensureHeaders_(q.data, ['Call time']);
    q.data.getRange(i + 2, headers.indexOf('Call time') + 1)
      .setValue(now);
    break;
  }
  return { ok: true, at: now.toISOString(),
           customerNumber: customerNumber };
}

/**
 * @function handleDashboardFormEdit
 * @description Form edit write-back (bound installable onEdit forwards Action Dashboard edits here): ticking the Log call time tick-box stamps the call time; typing in a form value cell writes through to the first queued lead's full record on Queue Data (and its A:G summary row), so the form is a real working surface and the sidebar save sees the same values. Edits outside form value cells, or with an empty queue, are ignored.
 * @param {string} spreadsheetId  ID of the working spreadsheet (from the bound wrapper)
 * @param {number} row  edited row (1-based)
 * @param {number} col  edited column (1-based)
 * @param {CellValue} value  new cell value
 * @returns {OkResult|null} { ok } when handled, else null
 */
function handleDashboardFormEdit(spreadsheetId, row, col, value) {
  var ss = _ss_(spreadsheetId);
  var cells = _formValueCells_(ss);
  var callCell = cells['Call time'];
  // Checkbox edits arrive as the string 'TRUE' from the
  // installable trigger (Luke, Dec 23: tick stayed on, nothing
  // logged) — accept both forms.
  if (callCell && (value === true || value === 'TRUE') &&
      row === callCell.row + 1 && col === callCell.col) {
    logCallTime(spreadsheetId);
    return { ok: true, loggedCallTime: true };
  }
  var field = '';
  Object.keys(cells).forEach(function (f) {
    if (!field && cells[f].row === row && cells[f].col === col) {
      field = f;
    }
  });
  if (!field) return null;
  var q = _ensureQueue_(ss);
  var map = _headerMap_(q.dataHeaders);
  var rows = _rows_(q.data);
  var target = -1;
  for (var i = 0; i < rows.length; i++) {
    if (_norm_(rows[i][map['Customer Number']])) { target = i; break; }
  }
  if (target < 0) return null;
  var recordField = FORM_FIELD_ALIASES[field] || field;
  // Phone/Mobile write back as digits only (display format
  // never reaches the stored record).
  if (recordField === 'Phone' || recordField === 'Mobile') {
    value = _norm_(value).replace(/\D/g, '');
  }
  var headers = _ensureHeaders_(q.data, [recordField]);
  q.data.getRange(target + 2, headers.indexOf(recordField) + 1)
    .setValue(value);
  if (field === 'Follow-up') {
    // Choosing a follow-up generates its date/time straight
    // away (Luke, Dec 23: Callback in 1 week left the date
    // blank). Custom keeps whatever is typed by hand; None
    // clears it.
    var when = followUpDateFor(spreadsheetId, _norm_(value));
    var dateCell = cells['Follow-up date/time'];
    if (when || _norm_(value) === '-- None --' ||
        !_norm_(value)) {
      var dateValue = when ? new Date(when) : '';
      var dateHeaders = _ensureHeaders_(q.data,
        ['Follow-up date/time']);
      q.data.getRange(target + 2,
        dateHeaders.indexOf('Follow-up date/time') + 1)
        .setValue(dateValue);
      if (dateCell) {
        q.dash.getRange(dateCell.row, dateCell.col)
          .setValue(dateValue)
          .setNumberFormat('yyyy-mm-dd h:mm AM/PM');
      }
    }
    return { ok: true, followUpDate: when };
  }
  if (field === 'Info to be sent' && _norm_(value)) {
    return { ok: true, infoSelected: _norm_(value) };
  }
  var displayIdx = QUEUE_DISPLAY_HEADERS.indexOf(recordField);
  if (displayIdx >= 0 && q.qRow + 1 + target <= 50) {
    q.dash.getRange(q.qRow + 1 + target, displayIdx + 1)
      .setValue(recordField === 'Phone'
        ? _formatPhoneDisplay_(value) : value);
  }
  return { ok: true };
}

/* -------- Taking a lead (brand-page checkbox) -------- */
/**
 * @function handleBrandPageEdit
 * @description Brand-page tick handler (bound installable onEdit forwards here): ticking column A copies the lead into hidden Queue Data plus the A:G Action Dashboard queue summary, loads it straight into the form viewport when it is first in queue (one click, no extra step — Luke, Dec 22), removes it from the feeder compiler into Already Added, and shifts the checkbox/status cells up so they stay with their leads.
 * @param {string} spreadsheetId  ID of the spreadsheet (from the bound wrapper)
 * @param {string} sheetName  edited sheet name; must be a brand page
 * @param {number} row  edited row (1-based)
 * @param {number} col  edited column (1-based); only column A acts
 * @param {boolean} value  new checkbox value; only true acts
 * @returns {BrandPageEditResult|null} { ok, customerNumber, movedToAlreadyAdded }, or null when the edit is not a lead tick
 */
function handleBrandPageEdit(spreadsheetId, sheetName, row, col, value) {
  if (col !== 1 || row < 2 || value !== true) return null;
  var ss = _ss_(spreadsheetId);
  var brands = getBrands(spreadsheetId);
  if (brands.indexOf(sheetName) < 0) return null;
  // sheetName is a brand from Settings, so its brand page exists.
  var sh = /** @type {GoogleAppsScript.Spreadsheet.Sheet} */ (_sheet_(ss, sheetName));
  var pageHeaders = sh.getRange(1, 3, 1, 50).getValues()[0]
    .map(function (h) { return String(h || '').trim(); })
    .filter(Boolean);
  if (!pageHeaders.length) pageHeaders = CRM_HEADERS.slice();
  var values = sh.getRange(row, 3, 1, pageHeaders.length)
    .getValues()[0];
  /** @type {LeadRecord} */
  var rec = {};
  pageHeaders.forEach(function (h, i) { rec[h] = values[i]; });
  var customerNumber = _norm_(rec['Customer Number']);
  if (!customerNumber) return null;
  if (!_norm_(rec['Brand'])) rec['Brand'] = sheetName;

  _prepareLeadForQueue_(ss, rec);
  var q = _ensureQueue_(ss);
  var wasEmpty = !_rows_(q.data).some(function (r) {
    return _norm_(r[0]);
  });
  var dataHeaders = _ensureHeaders_(q.data, pageHeaders);
  q.data.getRange(q.data.getLastRow() + 1, 1, 1,
    dataHeaders.length).setValues([dataHeaders.map(
      function (h) { return rec[h] != null ? rec[h] : ''; })]);
  // Refresh the A:G summary and load the form when first in queue.
  _ensureQueue_(ss);
  if (wasEmpty) _loadDashboardForm_(ss, rec);

  var feederUrl = getFeederUrl(spreadsheetId, sheetName);
  var moved = null;
  if (feederUrl) {
    moved = takeLeadFromCompiler(_idFromUrl_(feederUrl), customerNumber);
  }
  // Shift checkbox/status cells up so they stay with their leads;
  // the import spill shifts itself when the compiler row goes.
  sh.getRange(row, 1, 1, 2)
    .deleteCells(SpreadsheetApp.Dimension.ROWS);
  sh.getRange(501, 1).insertCheckboxes();
  _invalidateCaches_(spreadsheetId);
  return { ok: true, customerNumber: customerNumber,
           movedToAlreadyAdded: !!moved };
}

/**
 * @function takeTickedLeads
 * @description Already-ticked sweep (Luke, Dec 22): transfers every lead already ticked in column A of any brand page to the Action Dashboard queue, through the same handleBrandPageEdit path as a fresh tick. Runs on open from the installable trigger, so a tick that could not transfer at click time (the old simple onEdit trigger ran unauthorized and died silently) still lands without unticking/reticking. Each transfer shifts checkbox/status and the import spill up, so the sweep snapshots ticked Customer Numbers and takes each by number, preserving page order in the queue.
 * @param {string} spreadsheetId  ID of the working spreadsheet (from the bound wrapper)
 * @returns {TakeTickedLeadsResult} { ok, taken, customerNumbers }
 */
function takeTickedLeads(spreadsheetId) {
  var ss = _ss_(spreadsheetId);
  /** @type {string[]} */
  var taken = [];
  getBrands(spreadsheetId).forEach(function (brand) {
    var found = _sheet_(ss, brand);
    if (!found) return;
    var sh = /** @type {GoogleAppsScript.Spreadsheet.Sheet} */ (found);
    // Snapshot the ticked Customer Numbers in page order, then
    // take each by number: every transfer shifts checkbox/
    // status cells and the import spill up, so ticked row
    // numbers from a snapshot would point at the wrong leads.
    var ticks = sh.getRange(2, 1, 500, 1).getValues();
    var numbers = sh.getRange(2, 3, 500, 1).getValues();
    /** @type {string[]} */
    var wanted = [];
    ticks.forEach(function (t, i) {
      var n = _norm_(numbers[i][0]);
      if (t[0] === true && n) wanted.push(n);
    });
    wanted.forEach(function (customerNumber) {
      var current = sh.getRange(2, 3, 500, 1).getValues();
      var row = -1;
      for (var i = 0; i < current.length; i++) {
        if (_key_(current[i][0]) === _key_(customerNumber)) {
          row = i + 2;
          break;
        }
      }
      if (row < 0) return;
      var res = handleBrandPageEdit(spreadsheetId, brand,
        row, 1, true);
      if (res && res.ok) taken.push(res.customerNumber);
    });
  });
  return { ok: true, taken: taken.length, customerNumbers: taken };
}

/**
 * @function filterBrandPage
 * @description Filters a brand page by Lead Source, Industry, or Status (exact text match), replacing any existing filter; blank field/value clears the filter; an unknown field is refused and any existing filter is left in place.
 * @param {string} spreadsheetId  ID of the spreadsheet (from the bound wrapper)
 * @param {string} brand  brand page name
 * @param {string} field  CRM field name, or Status
 * @param {string} value  exact value to show
 * @returns {FilterResult} { ok, field, value } / { ok, cleared } / { ok:false, message }
 */
function filterBrandPage(spreadsheetId, brand, field, value) {
  var ss = _ss_(spreadsheetId);
  var sh = _sheet_(ss, brand);
  if (!sh) return { ok: false, message: 'No brand page: ' + brand };
  if (field && value && field !== 'Status' &&
      CRM_HEADERS.indexOf(field) < 0) {
    return { ok: false, message: 'Unknown field: ' + field };
  }
  var existing = sh.getFilter();
  if (existing) existing.remove();
  if (!field || !value) return { ok: true, cleared: true };
  var col = field === 'Status' ? 2
    : 2 + CRM_HEADERS.indexOf(field) + 1; // C = first CRM header
  var range = sh.getRange(1, 1, 501, 2 + CRM_HEADERS.length);
  var filter = range.createFilter();
  filter.setColumnFilterCriteria(col,
    SpreadsheetApp.newFilterCriteria()
      .whenTextEqualTo(value).build());
  return { ok: true, field: field, value: value };
}

/* -------- Calling queue + save -------- */
/**
 * @function _settingsGrid_
 * @description Reads the whole Settings sheet in ONE range read (key/value table, dropdown lists, Template Links W:AA and Call to Actions AK:AO all live there), so dialogue opening states derive brands, template titles/links and call-to-action titles from a single read instead of per-brand lookups. Read-only: never creates or repairs Settings.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss  the working spreadsheet
 * @returns {SheetRow[]} Settings grid including the header row, empty when no Settings sheet
 */
function _settingsGrid_(ss) {
  var sh = _sheet_(ss, SETTINGS_SHEET);
  if (!sh) return [];
  var rows = Math.max(sh.getLastRow(), 1);
  var cols = Math.max(sh.getMaxColumns(), 1);
  return sh.getRange(1, 1, rows, cols).getValues();
}

/**
 * @function _emailListsFromGrid_
 * @description Derives brands (USER_BRANDS), per-brand template titles (generic keys plus registered titles from Template Links W:AA), template file links and per-brand call-to-action titles (AK:AO) from one Settings grid read. Pure derivation: no sheet access, no seeding, no repair — the light opening path for the designers (Luke, Dec 24: the Templates designer must populate its Brand dropdown immediately).
 * @param {SheetRow[]} grid  Settings grid from _settingsGrid_
 * @returns {EmailLists} { brands, templatesByBrand, templateKeys, templateLinks, approvedByBrand, approvedKeys, templateApproved, ctasByBrand }
 */
function _emailListsFromGrid_(grid) {
  /** @type {SettingsMap} */
  var settings = {};
  grid.slice(1).forEach(function (r) {
    if (_norm_(r[0])) settings[_norm_(r[0])] = _norm_(r[1]);
  });
  var brands = _parseBrands_(settings['USER_BRANDS'] || '');
  /** @type {Object.<string, string[]>} */
  var templatesByBrand = {};
  /** @type {Object.<string, string[]>} */
  var ctasByBrand = {};
  /** @type {Object.<string, CallToAction[]>} */
  var ctaDetailsByBrand = {};
  /** @type {Object.<string, string>} */
  var links = {};
  /** @type {Object.<string, string[]>} */
  var approvedByBrand = {};
  /** @type {Object.<string, boolean>} */
  var templateApproved = {};
  /** @type {string[]} */
  var approvedKeys = [];
  /** @type {string[]} */
  var allTitles = [];
  brands.forEach(function (brand) {
    templatesByBrand[brand] = TEMPLATE_KEYS.slice();
    approvedByBrand[brand] = [];
    ctasByBrand[brand] = [];
    ctaDetailsByBrand[brand] = [];
    templatesByBrand[brand].forEach(function (t) {
      if (allTitles.indexOf(t) < 0) allTitles.push(t);
      links[brand + '|' + t] = '';
      templateApproved[brand + '|' + t] = false;
    });
  });
  /** @type {Object.<string, string>} */
  var brandByKey = {};
  brands.forEach(function (b) { brandByKey[_key_(b)] = b; });
  grid.slice(1).forEach(function (r) {
    var brand = brandByKey[_key_(r[22])];
    var title = _norm_(r[23]);
    if (brand && title) {
      var titles = templatesByBrand[brand];
      if (!titles.some(function (t) {
            return _key_(t) === _key_(title);
          })) titles.push(title);
      if (allTitles.indexOf(title) < 0) allTitles.push(title);
      links[brand + '|' + title] = _norm_(r[24]);
      var approved = _isApproved_(r[26]);
      templateApproved[brand + '|' + title] = approved;
      if (approved &&
          approvedByBrand[brand].indexOf(title) < 0) {
        approvedByBrand[brand].push(title);
        if (approvedKeys.indexOf(title) < 0) {
          approvedKeys.push(title);
        }
      }
    }
    var ctaBrand = brandByKey[_key_(r[36])];
    var ctaTitle = _norm_(r[37]);
    if (ctaBrand && ctaTitle &&
        ctasByBrand[ctaBrand].indexOf(ctaTitle) < 0) {
      ctasByBrand[ctaBrand].push(ctaTitle);
      ctaDetailsByBrand[ctaBrand].push({
        title: ctaTitle, text: _norm_(r[38]),
        link: _norm_(r[39]),
        color: _validHexColor_(r[40], '#4a5568') });
    }
  });
  return {
    brands: brands,
    templatesByBrand: templatesByBrand,
    templateKeys: allTitles.length ? allTitles
      : TEMPLATE_KEYS.slice(),
    templateLinks: links,
    approvedByBrand: approvedByBrand,
    approvedKeys: approvedKeys,
    templateApproved: templateApproved,
    ctasByBrand: ctasByBrand,
    ctaDetailsByBrand: ctaDetailsByBrand
  };
}

/**
 * @function _listsFromGrid_
 * @description Derives the named dropdown lists (Status/Follow-up/Info to be sent/Industries; New Status retired Dec 28) from one Settings grid read, falling back to the seed list when a column or its values are missing — the getList behaviour without a sheet read per list.
 * @param {SheetRow[]} grid  Settings grid from _settingsGrid_
 * @returns {QueueLists} dropdown lists for the calling form
 */
function _listsFromGrid_(grid) {
  var headers = (grid[0] || []).map(function (h) {
    return _norm_(h);
  });
  /**
   * @param {string} name  list name in Settings row 1
   * @returns {Array<string|number>} list values or seed fallback
   */
  function list(name) {
    var col = headers.indexOf(name);
    if (col < 0) return (SEED_LISTS[name] || []).slice();
    var vals = grid.slice(1).map(function (r) {
      return _norm_(r[col]);
    }).filter(Boolean);
    return vals.length ? vals : (SEED_LISTS[name] || []).slice();
  }
  return {
    status: list('Status options'),
    followUp: list('Follow-up options'),
    info: list('Info to be sent'),
    industries: list('Industries')
  };
}

/**
 * @function _seedMissingDefaultCtas_
 * @description Seeds the default "Book a call" call to action only for brands that have none, in one batched write at the first empty Call to Actions rows — so Send email always offers a booking button without running the full Settings repair on every dialogue open. Repairs Settings first only when the Call to Actions table itself is missing. Updates and returns the lists' ctasByBrand.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss  the working spreadsheet
 * @param {EmailLists} lists  lists derived from the Settings grid
 * @returns {Object.<string, string[]>} call-to-action titles per brand, defaults seeded
 */
function _seedMissingDefaultCtas_(ss, lists) {
  var missing = lists.brands.filter(function (brand) {
    return !(lists.ctasByBrand[brand] || []).length;
  });
  if (!missing.length) return lists.ctasByBrand;
  var sh = _sheet_(ss, SETTINGS_SHEET);
  if (!sh || _norm_(sh.getRange(1, 37).getValue()) !== 'CTA Brand') {
    sh = ensureSettings(ss);
  }
  var last = Math.max(sh.getLastRow(), 2);
  var vals = sh.getRange(2, 37, last - 1, 5).getValues();
  var rowNum = last + 1;
  for (var i = 0; i < vals.length; i++) {
    if (!_norm_(vals[i][0]) && !_norm_(vals[i][1])) {
      rowNum = i + 2;
      break;
    }
  }
  var settings = getSettings(ss.getId());
  sh.getRange(rowNum, 37, missing.length, 5).setValues(
    missing.map(function (brand) {
      return [brand, 'Book a call', 'Book a call',
        '[BOOKING_LINK]',
        _brandProfileFromSettings_(settings, brand, '', [])
          .primaryColor];
    }));
  missing.forEach(function (brand, i) {
    lists.ctasByBrand[brand] = ['Book a call'];
    if (lists.ctaDetailsByBrand) {
      lists.ctaDetailsByBrand[brand] = [{
        title: 'Book a call', text: 'Book a call',
        link: '[BOOKING_LINK]',
        color: _brandProfileFromSettings_(settings, brand,
          '', []).primaryColor }];
    }
  });
  return lists.ctasByBrand;
}

/**
 * @function _queueItems_
 * @description Reads the queued lead records from hidden Queue Data (each with its A:G summary dashboardRow), ensuring/migrating the queue shape first. Split from getQueue so the Send email dialogue can take the first queued lead without rebuilding every dropdown list.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss  the working spreadsheet
 * @returns {QueueItem[]} queued lead records in queue order
 */
function _queueItems_(ss) {
  /** @type {QueueItem[]} */
  var items = [];
  if (_sheet_(ss, 'Action Dashboard')) {
    var q = _ensureQueue_(ss);
    var map = _headerMap_(q.dataHeaders);
    _rows_(q.data).forEach(function (r) {
      if (!_norm_(r[map['Customer Number']])) return;
      var rec = /** @type {QueueItem} */ ({
        dashboardRow: q.qRow + 1 + items.length });
      q.dataHeaders.forEach(function (h) {
        rec[h] = String(r[map[h]] == null ? '' : r[map[h]]);
      });
      items.push(rec);
    });
  }
  return items;
}

/**
 * @function getQueue
 * @description Returns the calling queue for the sidebar/web app: full queued lead records from hidden Queue Data (each with its A:G summary dashboardRow), brand list, dropdown lists, template titles and call-to-action titles per brand (expandable lists fed by the designers, Luke Dec 24) — brands, titles, links, call to actions and dropdown lists all derived from ONE Settings read.
 * @param {string} spreadsheetId  ID of the spreadsheet (from the bound wrapper)
 * @returns {QueueResult} { items, brands, lists, templateKeys }
 */
function getQueue(spreadsheetId) {
  var ss = _ss_(spreadsheetId);
  var grid = _settingsGrid_(ss);
  var lists = _emailListsFromGrid_(grid);
  _seedMissingDefaultCtas_(ss, lists);
  var queueLists = _listsFromGrid_(grid);
  // Info to be sent offers approved templates only (Luke,
  // Dec 25): the sidebar list is the approved union, and the
  // per-brand template list follows the lead's brand.
  queueLists.info = lists.approvedKeys.slice();
  return {
    items: _queueItems_(ss),
    brands: lists.brands,
    lists: queueLists,
    templateKeys: lists.approvedKeys.slice(),
    templatesByBrand: lists.approvedByBrand,
    ctasByBrand: lists.ctasByBrand,
    ctaDetailsByBrand: lists.ctaDetailsByBrand
  };
}

/**
 * @function saveOutcome
 * @description Saves a call outcome: surgical single-row write to the master CRM matched by Customer Number + Brand (non-blank payload fields win), dated note into the first empty Notes slot, Last Contacted stamped, follow-up booked at the next free working-hours slot with a Calendar event and Task, and the worked dashboard row removed.
 * @param {string} spreadsheetId  ID of the spreadsheet (from the bound wrapper)
 * @param {SaveOutcomePayload} payload  { record, notes, dashboardRow }
 * @returns {SaveOutcomeResult} { ok, crmRow, booking }
 */
function saveOutcome(spreadsheetId, payload) {
  var ss = _ss_(spreadsheetId);
  var crm = _ensureSheet_(ss, 'CRM');
  if (!_headers_(crm).length) _setHeaders_(crm, CRM_HEADERS);
  var rec = payload.record || {};
  var crmHeaders = _ensureHeaders_(crm, Object.keys(rec)
    .filter(function (h) { return h !== 'dashboardRow'; }));
  var map = _headerMap_(crmHeaders);
  var rows = _rows_(crm);
  var targetRow = 0;
  for (var i = 0; i < rows.length; i++) {
    if (_key_(rows[i][map['Customer Number']]) ===
          _key_(rec['Customer Number']) &&
        _key_(rows[i][map['Brand']]) === _key_(rec['Brand'])) {
      targetRow = i + 2;
      break;
    }
  }
  var existing = targetRow
    ? crm.getRange(targetRow, 1, 1, crmHeaders.length).getValues()[0]
    : crmHeaders.map(function () { return ''; });
  var out = crmHeaders.map(function (h, idx) {
    return _norm_(rec[h]) ? rec[h] : existing[idx];
  });
  // Notes: first empty slot, dated.
  if (_norm_(payload.notes)) {
    var stamp = Utilities.formatDate(new Date(),
      Session.getScriptTimeZone(), 'yyyy-MM-dd') + ': ' + payload.notes;
    var slots = ['Notes', 'Notes 2', 'Notes 3'];
    for (var s = 0; s < slots.length; s++) {
      var idx = map[slots[s]];
      if (!_norm_(out[idx])) { out[idx] = stamp; break; }
      if (s === slots.length - 1) out[idx] += '\n' + stamp;
    }
  }
  out[map['Last Contacted']] = new Date();
  if (!targetRow) targetRow = crm.getLastRow() + 1;
  crm.getRange(targetRow, 1, 1, crmHeaders.length).setValues([out]);

  /** @type {FollowUpSlot|null} */
  var booking = null;
  if (_norm_(rec['Follow-up']) &&
      rec['Follow-up'] !== '-- None --' &&
      rec['Follow-up'] !== 'Custom date/time') {
    var slot = findNextSlot(spreadsheetId,
      followUpDateFor(spreadsheetId, /** @type {string} */ (rec['Follow-up'])) || null);
    if (slot) {
      var title = 'Call ' + (rec['Company Name'] ||
        rec['Customer Name'] || rec['Customer Number']) +
        ' (' + rec['Brand'] + ')';
      var ev = CalendarApp.getDefaultCalendar().createEvent(title,
        new Date(slot.start), new Date(slot.end),
        { description: 'MS-CRM follow-up. Customer ' +
            rec['Customer Number'] + ', ' + (rec['Phone'] || '') });
      crm.getRange(targetRow, map['Calendar Event ID'] + 1)
        .setValue(ev.getId());
      crm.getRange(targetRow, map['Follow-up date/time'] + 1)
        .setValue(new Date(slot.start));
      try {
        var task = (/** @type {GoogleAppsScript.Tasks} */ (Tasks)).Tasks.insert({ // advanced service enabled in appsscript.json
          title: title,
          due: new Date(slot.start).toISOString(),
          notes: 'Customer ' + rec['Customer Number']
        }, '@default');
        crm.getRange(targetRow, map['Task ID'] + 1).setValue(task.id);
      } catch (e) { /* Tasks optional; calendar booking stands */ }
      booking = slot;
    }
  }
  // Remove the worked lead from Queue Data + A:G summary
  // (matched by Customer Number + Brand, so a stale
  // dashboardRow cannot delete the wrong lead), then load the
  // next queued lead into the form, or clear it.
  if (_sheet_(ss, 'Action Dashboard')) {
    var q = _ensureQueue_(ss);
    var qMap = _headerMap_(q.dataHeaders);
    var qRows = _rows_(q.data);
    for (var qi = qRows.length - 1; qi >= 0; qi--) {
      if (_key_(qRows[qi][qMap['Customer Number']]) ===
            _key_(rec['Customer Number']) &&
          _key_(qRows[qi][qMap['Brand']]) === _key_(rec['Brand'])) {
        q.data.deleteRow(qi + 2);
      }
    }
    // Clear the worked lead's summary row before re-ensuring,
    // so queue adoption cannot resurrect it from the dashboard.
    if (q.dash.getLastRow() > q.qRow) {
      var summary = q.dash.getRange(q.qRow + 1, 1,
        q.dash.getLastRow() - q.qRow,
        Math.max(q.dash.getLastColumn(), 7)).getValues();
      summary.forEach(function (r, i) {
        if (_key_(r[0]) === _key_(rec['Customer Number'])) {
          q.dash.getRange(q.qRow + 1 + i, 1, 1,
            Math.max(q.dash.getLastColumn(), 7)).clearContent();
        }
      });
    }
    q = _ensureQueue_(ss);
    var nextRows = _rows_(q.data).filter(function (r) {
      return _norm_(r[qMap['Customer Number']]);
    });
    if (nextRows.length) {
      /** @type {LeadRecord} */
      var next = {};
      q.dataHeaders.forEach(function (h) {
        next[h] = nextRows[0][qMap[h]];
      });
      _loadDashboardForm_(ss, next);
    } else {
      _loadDashboardForm_(ss, null);
    }
  }
  _invalidateCaches_(spreadsheetId);
  return { ok: true, crmRow: targetRow, booking: booking };
}

/* -------- Email template starter files (Luke, Dec 22) -------- */
/**
 * @function _templateFileContent_
 * @description Standard starter structure for one brand/category email template file: placeholder header image saying the brand name, headline, greeting, lorem ipsum body sections, bullet list, booking call-to-action, signature placeholders, and replace-me instructions. Structure ships, content is the owner's to replace; placeholders prove themselves in preview.
 * @param {string} brand  brand name
 * @param {string} key  template key / category
 * @param {string} [primaryColor]  brand card primary colour (button)
 * @param {string} [secondaryColor]  brand card secondary colour (page)
 * @returns {string} HTML file content
 */
function _templateFileContent_(brand, key, primaryColor,
    secondaryColor) {
  var primary = _validHexColor_(
    /** @type {CellValue} */ (primaryColor), '#4a5568');
  var secondary = _validHexColor_(
    /** @type {CellValue} */ (secondaryColor), '#EDEAE4');
  var img = 'https://placehold.co/1200x400?text=' +
    encodeURIComponent(brand);
  return '<!DOCTYPE html>\n' +
    '<html xmlns="http://www.w3.org/1999/xhtml" ' +
    'xmlns:v="urn:schemas-microsoft-com:vml" ' +
    'xmlns:o="urn:schemas-microsoft-com:office:office">\n' +
    '<head>\n<meta charset="utf-8">\n' +
    '<meta name="viewport" content="width=device-width, ' +
    'initial-scale=1.0">\n<title>' + brand + ' — ' + key +
    '</title>\n<!-- MS-CRM starter template: ' + brand + ' / ' +
    key + '. Replace the lorem ipsum text, the placeholder ' +
    'header image, and any links with your own. Placeholders ' +
    'filled at send time: [SALON_NAME] [FIRST_NAME] [BRAND] ' +
    '[BOOKING_LINK] [SENDER_NAME] [SENDER_PHONE] ' +
    '[SENDER_EMAIL] [COMPANY_NAME] [COMPANY_PHONE] ' +
    '[COMPANY_ADDRESS] [WEBSITE] [TAGLINE]. -->\n</head>\n' +
    '<body style="margin:0;padding:0;background-color:' +
    secondary + ';">\n' +
    '<table role="presentation" width="100%" cellpadding="0" ' +
    'cellspacing="0" border="0"><tr><td align="center">' +
    '<table role="presentation" width="640" cellpadding="0" ' +
    'cellspacing="0" border="0" ' +
    'style="background-color:#ffffff;">' +
    '<tr><td><img src="' + img + '" alt="' + brand +
    '" width="640" style="display:block;width:100%;max-width:100%;height:auto;"></td></tr>' +
    '<tr><td style="padding:28px 20px;font-family:Arial,' +
    'Helvetica,sans-serif;color:#1c1b1f;">' +
    '<h1 style="margin:0 0 16px;font-size:24px;">' + key +
    ' — lorem ipsum headline</h1>' +
    '<p style="margin:0 0 1em;font-size:15px;line-height:1.6;">' +
    'Hi [SALON_NAME],</p>' +
    '<p style="margin:0 0 1em;font-size:15px;line-height:1.6;">' +
    'Lorem ipsum dolor sit amet, consectetur adipiscing elit. ' +
    'Sed do eiusmod tempor incididunt ut labore et dolore ' +
    'magna aliqua. Replace this paragraph with your ' +
    key.toLowerCase() + ' message for [BRAND].</p>' +
    '<ul style="margin:0 0 1em;font-size:15px;line-height:1.6;">' +
    '<li>Lorem ipsum dolor sit amet</li>' +
    '<li>Consectetur adipiscing elit</li>' +
    '<li>Sed do eiusmod tempor</li></ul>' +
    '<p style="margin:0 0 1em;font-size:15px;line-height:1.6;">' +
    'Ut enim ad minim veniam, quis nostrud exercitation ' +
    'ullamco laboris nisi ut aliquip ex ea commodo consequat.</p>' +
    '<p style="margin:24px 0;"><a href="[BOOKING_LINK]" ' +
    'style="background-color:' + primary + ';color:#ffffff;' +
    'padding:12px 24px;text-decoration:none;' +
    'border-radius:6px;font-size:15px;">Book a call</a></p>' +
    '<p style="margin:0 0 1em;font-size:15px;line-height:1.6;">' +
    '[SENDER_NAME]<br>[COMPANY_NAME]<br>[SENDER_PHONE]<br>' +
    '[SENDER_EMAIL]</p>' +
    '<p style="margin:0;font-size:13px;color:#5f5a52;">' +
    '[TAGLINE]<br>[COMPANY_ADDRESS] | [COMPANY_PHONE]<br>' +
    '[WEBSITE]</p>' +
    '</td></tr></table></td></tr></table>\n</body>\n</html>\n';
}

/**
 * @function _driveFolder_
 * @description Gets or creates a Drive folder by name, optionally inside a parent folder.
 * @param {string} name  folder name
 * @param {GoogleAppsScript.Drive.Folder} [parent]  parent folder, or omit for My Drive root
 * @returns {GoogleAppsScript.Drive.Folder} the folder
 */
function _driveFolder_(name, parent) {
  var it = parent ? parent.getFoldersByName(name)
    : DriveApp.getFoldersByName(name);
  if (it.hasNext()) return it.next();
  return parent ? parent.createFolder(name)
    : DriveApp.createFolder(name);
}

/**
 * @function createEmailTemplateFiles
 * @description Creates the email template starter files (Luke, Dec 22): Drive folder MS-CRM Email Templates, one subfolder per brand, one HTML file per template category with lorem ipsum structure and a placeholder brand image; each new file's link is written into the Settings Template Links table so the email dialogue works immediately. Existing links/files are never overwritten — only blanks are created. Runs at working setup and from CRM Menu -> Maintenance -> Create email template files.
 * @param {string} spreadsheetId  ID of the working spreadsheet (from the bound wrapper)
 * @returns {TemplateFilesResult} { ok, created, existing, folder }
 */
function createEmailTemplateFiles(spreadsheetId) {
  var ss = _ss_(spreadsheetId);
  seedTemplateLinks(ss);
  var root = _driveFolder_('MS-CRM Email Templates');
  var sh = ensureSettings(ss);
  var last = Math.max(sh.getLastRow(), 2);
  var rows = sh.getRange(2, 23, last - 1, 4).getValues();
  var created = 0, existing = 0;
  /** @type {Object.<string, GoogleAppsScript.Drive.Folder>} */
  var brandFolders = {};
  rows.forEach(function (r, i) {
    var brand = _norm_(r[0]), key = _norm_(r[1]);
    if (!brand || !key) return;
    if (_norm_(r[2])) { existing++; return; }
    if (!brandFolders[brand]) {
      brandFolders[brand] = _driveFolder_(brand, root);
    }
    var folder = brandFolders[brand];
    var fileName = brand + ' — ' + key + '.html';
    var found = folder.getFilesByName(fileName);
    var profile = getBrandProfile(spreadsheetId, brand);
    var file = found.hasNext() ? found.next()
      : folder.createFile(fileName,
          _templateFileContent_(brand, key,
            profile.primaryColor, profile.secondaryColor),
          MimeType.HTML);
    sh.getRange(i + 2, 25).setValue(file.getUrl());
    created++;
  });
  return { ok: true, created: created, existing: existing,
           folder: 'MS-CRM Email Templates' };
}

/* -------- Template layout builder (Luke, Dec 23) -------- */
/**
 * @function _sanitizeRichHtml_
 * @description Sanitizes WYSIWYG designer HTML into email-safe inline-styled HTML (Luke, Dec 25): only b/strong/i/em/u/span/p/br/ul/ol/li/a/div survive, classes and style blocks are dropped, inline styles are allowlisted (color, font-size, text-align, font-weight, font-style, text-decoration, line-height, letter-spacing, text-transform, margin), pasted headings h1-h6 become styled divs keeping their size/weight/alignment so preview matches the editor (Luke, Dec 28), scripts/event handlers/unsafe tags and javascript: links are stripped, legacy font tags become styled spans, and [PLACEHOLDER] tokens pass through untouched for send-time filling.
 * @param {string} html  rich HTML from the designer contenteditable
 * @returns {string} sanitized inline-styled HTML
 */
function _sanitizeRichHtml_(html) {
  var out = String(html || '')
    .replace(/&amp;nbsp;/gi, '&nbsp;')
    .replace(/<!--[\s\S]*?-->/g, '')
    .replace(/<(script|style|iframe|object|embed|form|head|title)[\s\S]*?<\/\1>/gi, '')
    .replace(/<(script|style|iframe|object|embed|link|meta|input|button)[^>]*>/gi, '');
  // A block holding several images is a badge/logo row, never
  // several full-width banners (Luke, Dec 30: badges saved
  // before v93 carry baked-in width:100%/640, which read as
  // explicitly full-width and stacked huge in the sent email).
  var imgCount = (out.match(/<img\b/gi) || []).length;
  /** @type {Object.<string, number>} */
  var allowed = { b: 1, strong: 1, i: 1, em: 1, u: 1, span: 1,
    p: 1, br: 1, ul: 1, ol: 1, li: 1, a: 1, div: 1, img: 1 };
  /** @type {Object.<string, string>} */
  var sizes = { '1': '11px', '2': '13px', '3': '15px', '4': '18px',
    '5': '22px', '6': '28px', '7': '34px' };
  /**
   * @param {string} style  raw style attribute value
   * @returns {string} allowlisted inline style, '' when none
   */
  function cleanStyle(style) {
    /** @type {string[]} */
    var keep = [];
    String(style || '').split(';').forEach(function (decl) {
      var parts = decl.split(':');
      if (parts.length < 2) return;
      var prop = parts[0].trim().toLowerCase();
      var val = parts.slice(1).join(':').trim();
      if (['color', 'font-size', 'text-align', 'font-weight',
           'font-style', 'text-decoration', 'line-height',
           'letter-spacing', 'text-transform', 'margin']
          .indexOf(prop) < 0) {
        return;
      }
      if (/expression|url\s*\(|javascript:/i.test(val)) return;
      if (prop === 'color' &&
          !/^(#[0-9a-f]{3,8}|rgb\(\s*\d+\s*,\s*\d+\s*,\s*\d+\s*\)|[a-z]+)$/i
            .test(val)) return;
      if (prop === 'font-size' &&
          !/^\d+(\.\d+)?(px|pt|em|%)$/.test(val)) return;
      if (prop === 'text-align' &&
          ['left', 'center', 'right', 'justify']
            .indexOf(val.toLowerCase()) < 0) return;
      if (prop === 'line-height' &&
          !/^\d+(\.\d+)?(px|pt|em|%)?$/.test(val)) return;
      if (prop === 'letter-spacing' &&
          !/^-?\d+(\.\d+)?(px|pt|em)$/.test(val)) return;
      if (prop === 'text-transform' &&
          ['none', 'uppercase', 'lowercase', 'capitalize']
            .indexOf(val.toLowerCase()) < 0) return;
      if (prop === 'margin' &&
          !/^-?\d+(\.\d+)?(px|pt|em|%)?(\s+-?\d+(\.\d+)?(px|pt|em|%)?){0,3}$/
            .test(val)) return;
      keep.push(prop + ':' + val);
    });
    return keep.join(';');
  }
  out = out.replace(/<(\/?)([a-zA-Z][a-zA-Z0-9]*)((?:\s+[^<>]*?)?)\s*(\/?)>/g,
    function (tag, slash, name, attrs) {
      var lower = name.toLowerCase();
      if (lower === 'font') {
        if (slash) return '</span>';
        var color = (attrs.match(/\bcolor\s*=\s*"([^"]*)"/i) ||
          attrs.match(/\bcolor\s*=\s*'([^']*)'/i) || [])[1];
        var size = (attrs.match(/\bsize\s*=\s*"?(\d)"?/i) ||
          [])[1];
        var fstyle = cleanStyle(
          (color ? 'color:' + color + ';' : '') +
          (size && sizes[size]
            ? 'font-size:' + sizes[size] : ''));
        return '<span' + (fstyle
          ? ' style="' + fstyle + '"' : '') + '>';
      }
      var heading = /^h([1-6])$/.exec(lower);
      if (heading) {
        if (slash) return '</div>';
        /** @type {Object.<string, string>} */
        var hsizes = { '1': '34px', '2': '28px', '3': '22px',
          '4': '18px', '5': '15px', '6': '13px' };
        var hstyle = cleanStyle(
          (attrs.match(/\bstyle\s*=\s*"([^"]*)"/i) ||
           attrs.match(/\bstyle\s*=\s*'([^']*)'/i) || [])[1]);
        var halign = (attrs.match(/\balign\s*=\s*"?(\w+)"?/i) ||
          [])[1];
        if (halign && hstyle.indexOf('text-align') < 0) {
          hstyle = cleanStyle(hstyle + ';text-align:' + halign);
        }
        if (hstyle.indexOf('font-size') < 0) {
          hstyle += (hstyle ? ';' : '') +
            'font-size:' + hsizes[heading[1]];
        }
        if (hstyle.indexOf('font-weight') < 0) {
          hstyle += ';font-weight:700';
        }
        if (hstyle.indexOf('line-height') < 0) {
          hstyle += ';line-height:1.25';
        }
        if (hstyle.indexOf('margin') < 0) {
          hstyle += ';margin:0 0 12px';
        }
        return '<div style="' + hstyle + '">';
      }
      if (!allowed[lower]) return '';
      if (slash) return '</' + lower + '>';
      if (lower === 'br') return '<br>';
      var style = cleanStyle(
        (attrs.match(/\bstyle\s*=\s*"([^"]*)"/i) ||
         attrs.match(/\bstyle\s*=\s*'([^']*)'/i) || [])[1]);
      var align = (attrs.match(/\balign\s*=\s*"?(\w+)"?/i) ||
        [])[1];
      if (align && style.indexOf('text-align') < 0) {
        style = cleanStyle(style + ';text-align:' + align);
      }
      var extra = '';
      if (lower === 'img') {
        var src = (attrs.match(/\bsrc\s*=\s*"([^"]*)"/i) ||
          attrs.match(/\bsrc\s*=\s*'([^']*)'/i) || [])[1] || '';
        // Pasted data-URL images are uploaded to Drive by the
        // dialogue before saving (Luke, Dec 30); a data: src
        // reaching here is dropped rather than bloating the
        // email past the size guard.
        if (!/^https?:\/\//i.test(src)) return '';
        // Pasted badge/logo rows keep their inline size and
        // grid (Luke, Dec 30: preview blew every badge full
        // width). Preserve a sane width attr / style width;
        // only an explicitly full-width image blocks out.
        var wAttr = parseInt((attrs.match(
          /\bwidth\s*=\s*"?([0-9]+)/i) || [])[1], 10);
        var wStyle = (attrs.match(
          /width\s*:\s*([0-9]+(?:\.[0-9]+)?)(px|%)/i) || []);
        var full = wStyle[2] === '%' &&
          parseFloat(wStyle[1]) >= 90;
        var px = wStyle[2] === 'px' ? Math.round(parseFloat(wStyle[1]))
          : (wAttr > 0 ? wAttr : 0);
        if (imgCount < 2 && (full || px >= 600)) {
          return '<img src="' + _escapeHtml_(src) +
            '" alt="" width="640" style="display:block;' +
            'width:100%;max-width:100%;height:auto;">';
        }
        var w = px > 0 && px < 600 ? px : 160;
        return '<img src="' + _escapeHtml_(src) +
          '" alt="" width="' + w + '" style="display:inline-block;' +
          'width:' + w + 'px;max-width:100%;height:auto;' +
          'vertical-align:top;margin:4px;">';
      }
      if (lower === 'a') {
        var href = (attrs.match(/\bhref\s*=\s*"([^"]*)"/i) ||
          attrs.match(/\bhref\s*=\s*'([^']*)'/i) || [])[1] || '';
        if (!/^(https?:\/\/|mailto:|\[[A-Z_]+\])/i.test(href)) {
          href = '#';
        }
        extra = ' href="' + _escapeHtml_(href) + '"';
      }
      return '<' + lower + extra +
        (style ? ' style="' + style + '"' : '') + '>';
    });
  return out.trim();
}

/**
 * @function _soleDriveLink_
 * @description The Drive file URL when content is nothing but that link (bare or as its own anchor) — a footer image pasted as text (Luke, Dec 30) — else ''.
 * @param {string|undefined} content  text/rich content
 * @returns {string} Drive file URL or ''
 */
function _soleDriveLink_(content) {
  var text = String(content || '');
  var sole = text.trim().match(
    /^(?:<p[^>]*>|<div[^>]*>)?\s*(?:<a\b[^>]*href="([^"]+)"[^>]*>[\s\S]*?<\/a>|(https:\/\/drive\.google\.com\/file\/d\/[-\w]+[^\s<]*))\s*(?:<\/p>|<\/div>)?$/i);
  var url = sole ? (sole[1] || sole[2] || '') : '';
  return (/drive\.google\.com\/file\/d\/[-\w]+/.test(url) &&
    _norm_(text.replace(/<[^>]+>/g, '')) === _norm_(url))
    ? url : '';
}
/**
 * @function _richTextHtml_
 * @description Renders designer text content for email: rich HTML from the WYSIWYG editor is sanitized to inline styles, while plain-text content (older templates) still loads as escaped paragraphs exactly as before.
 * @param {string} content  row half or title content, rich or plain
 * @returns {string} email-safe HTML
 */
function _richTextHtml_(content) {
  var text = String(content || '');
  // A lone Drive file link pasted where a footer/row image
  // belongs (Luke, Dec 30: footer showed as a raw Drive link
  // between dividers) is the image, not link text — render
  // it as an img; sendEmail embeds Drive images inline.
  var sole = text.trim().match(
    /^(?:<p[^>]*>|<div[^>]*>)?\s*(?:<a\b[^>]*href="([^"]+)"[^>]*>[\s\S]*?<\/a>|(https:\/\/drive\.google\.com\/file\/d\/[-\w]+[^\s<]*))\s*(?:<\/p>|<\/div>)?$/i);
  var soleUrl = sole ? (sole[1] || sole[2] || '') : '';
  if (/drive\.google\.com\/file\/d\/[-\w]+/.test(soleUrl) &&
      _norm_(text.replace(/<[^>]+>/g, '')) ===
        _norm_(soleUrl)) {
    return '<img src="' + _escapeHtml_(soleUrl) +
      '" alt="" width="640" style="display:block;' +
      'width:100%;max-width:100%;height:auto;">';
  }
  if (/<\/?(b|strong|i|em|u|span|p|br|ul|ol|li|a|div|font|img|h[1-6])\b/i
      .test(text)) {
    return _sanitizeRichHtml_(text);
  }
  // An empty contenteditable often holds only '&nbsp;'
  // (Luke, Dec 30: it showed literally below the title);
  // entities are spaces, never visible text.
  var plain = _norm_(text.replace(/&(?:amp;)?nbsp;|&#0*160;/gi,
    ' '));
  return plain ? _textToHtml_(plain) : '';
}

/**
 * @function _isImageSource_
 * @description True when a half's content really is an image source — an http(s)/data/cid URL, a Drive link or bare Drive file ID, or a placeholder token — and false for prose. A half set to Image but holding text (Luke, Dec 29: General Info preview showed a blank right half, the words trapped in a broken img src) renders as text instead, in preview and send alike.
 * @param {string|undefined} content  half content
 * @returns {boolean} content is an image source
 */
function _isImageSource_(content) {
  var v = _norm_(content);
  return /^(https?:\/\/|\/\/|data:image\/|cid:)/i.test(v) ||
    /^\[[A-Z_]+\]$/.test(v) ||
    /^[\w-]{25,}$/.test(v);
}
/**
 * @function _cleanEmptyEmailBits_
 * @description Final preview/send cleanup so an email never carries a dead button or broken image (Luke, Dec 29): an anchor with an empty href takes the booking link, else the brand link, else becomes plain text (a button-styled one becomes a plain span, visibly not a link); an img with an empty src is removed; an img whose src is prose (a text half saved as image) becomes that text. Runs in prepareEmail, so preview and sent email match exactly, including templates saved before this fix.
 * @param {string} html  filled email HTML
 * @param {PlaceholderValues} values  placeholder values (booking/brand links)
 * @returns {string} cleaned HTML
 */
function _cleanEmptyEmailBits_(html, values) {
  values = values || {};
  var fallback = _norm_(values.BOOKING_LINK) ||
    _norm_(values.BRAND_LINK);
  var out = String(html || '')
    .replace(/&amp;nbsp;/gi, ' ')
    .replace(/<a\b[^>]*href="(https:\/\/drive\.google\.com\/file\/d\/[-\w]+[^"]*)"[^>]*>([\s\S]*?)<\/a>/gi,
      function (tag, href, inner) {
        var label = _norm_(inner.replace(/<[^>]+>/g, ''));
        if (label && label !== _norm_(href)) return tag;
        return '<img class="mscrm-footer-image" src="' + _escapeHtml_(href) +
          '" alt="" width="640" style="display:block;' +
          'width:100%;max-width:100%;height:auto;">';
      })
    .replace(/<p([^>]*)>\s*(https:\/\/drive\.google\.com\/file\/d\/[-\w]+[^\s<]*)\s*<\/p>/gi,
      '<img class="mscrm-footer-image" src="$2" alt="" width="640" style="display:block;' +
      'width:100%;max-width:100%;height:auto;">')
    .replace(
    /<img\b[^>]*?\bsrc="([^"]*)"[^>]*>/gi,
    function (tag, src) {
      var v = _norm_(src);
      if (!v) return '';
      if (_isImageSource_(v)) return tag;
      return '<div style="font-family:Arial,Helvetica,' +
        'sans-serif;color:#1c1b1f;font-size:15px;' +
        'line-height:1.6;">' + _richTextHtml_(v) + '</div>';
    });
  // Repair badge rows baked full-width before v93 (Luke,
  // Dec 30): a run of consecutive images is a badge/logo
  // grid, so each goes back to ~160px inline. Singleton
  // hero/footer images are untouched. Runs in prepareEmail,
  // so preview and sent email match.
  out = out.replace(
    /(?:<img\b[^>]*>(?:\s|<br\s*\/?>)*){2,}/gi,
    function (run) {
      return run.replace(
        /<img\b[^>]*?\bsrc="([^"]*)"[^>]*>/gi,
        function (tag, src) {
          if (/mscrm-footer-image|mscrm-half-img/.test(tag)) {
            return tag;
          }
          var px = parseInt((tag.match(
            /\bwidth\s*=\s*"?([0-9]+)/i) || [])[1], 10);
          var w = px > 0 && px < 600 ? px : 160;
          return '<img src="' + src + '" alt="" width="' + w +
            '" style="display:inline-block;width:' + w +
            'px;max-width:100%;height:auto;vertical-align:top;' +
            'margin:4px;">';
        });
    });
  out = out.replace(
    /<a\b([^>]*?)\bhref="([^"]*)"([^>]*)>([\s\S]*?)<\/a>/gi,
    function (tag, before, href, after, inner) {
      if (_norm_(href)) return tag;
      if (fallback) {
        return '<a' + before + 'href="' +
          _escapeHtml_(fallback) + '"' + after + '>' +
          inner + '</a>';
      }
      var attrs = before + after;
      if (/background-color/i.test(attrs)) {
        return '<span' + attrs + '>' + inner + '</span>';
      }
      return inner;
    });
  // Converted footer image goes last, after the CTA
  // (Section 5), not where the link was pasted (Luke, Dec 30).
  /** @type {string[]} */
  var footerImgs = [];
  out = out.replace(
    /<img\b[^>]*class="mscrm-footer-image"[^>]*>/gi,
    function (tag) { footerImgs.push(tag); return ''; });
  if (footerImgs.length) {
    var footerRow = footerImgs.map(function (tag) {
      return '<tr><td style="padding:0;">' + tag + '</td></tr>';
    }).join('');
    var tableEnd = out.toLowerCase().lastIndexOf('</table>');
    out = tableEnd >= 0
      ? out.slice(0, tableEnd) + footerRow + out.slice(tableEnd)
      : out + footerRow;
  }
  return out;
}
/**
 * @function _rowSpacingPx_
 * @description Vertical margin for one edge of a content row (Luke, Dec 29): top and bottom are chosen separately with checkboxes — none 0, small 12, medium 24, large 40. Absent/unknown = medium (the old normal 24), and a legacy single spacing value (normal/small/tight/none) still applies to both edges, so saved templates render unchanged.
 * @param {TemplateSection} [sec]  layout row
 * @param {string} [edge]  'top' or 'bottom'; absent = top/legacy value
 * @returns {number} padding px
 */
function _rowSpacingPx_(sec, edge) {
  /** @type {Object.<string, number>} */
  var map = { none: 0, small: 12, medium: 24, large: 40,
    normal: 24, tight: 4 };
  var chosen = sec
    ? (edge === 'bottom' ? sec.spacingBottom : sec.spacingTop)
    : null;
  var v = map[_norm_(chosen)];
  if (v == null && sec) v = map[_norm_(sec.spacing)];
  return v == null ? 24 : v;
}
/**
 * @function _layoutHalf_
 * @description One half of a two-half section (Luke, Dec 24): the image fills its half and the text fills the other, both bound to that half — text never wider than the image half — edge to edge with no width margins (Luke, Dec 29: every row full width like the web page; only text keeps a small 20px edge inset, 12px inner gutter; images, backgrounds and dividers flush). Table-cell layout only, email-client safe. Each half carries class mscrm-stack so narrow screens stack image full-width over text full-width (Luke, Dec 28); desktop and Outlook keep two columns.
 * @param {TemplateHalf} [half]  { type: 'text'|'image', content }; absent renders an empty text block
 * @param {string} [side]  'left', 'right' or 'full' — gutter goes on the inner edge; 'full' spans the whole inset width (Luke, Dec 28)
 * @param {number} [spacingPx]  top vertical row margin (Luke, Dec 29); absent = standard 24
 * @param {number} [spacingBottomPx]  bottom vertical row margin; absent = same as top
 * @returns {string} table cell HTML
 */
function _layoutHalf_(half, side, spacingPx, spacingBottomPx) {
  half = half || { type: 'text', content: '' };
  var full = side === 'full';
  var pad = spacingPx == null ? 24 : spacingPx;
  var padB = spacingBottomPx == null ? pad : spacingBottomPx;
  // No width margins (Luke, Dec 29): rows run edge to edge.
  // Images/backgrounds flush; only text keeps a small 20px
  // edge inset (12px inner gutter between halves).
  var imagePad = 'padding:' + pad + 'px 0 ' + padB + 'px;';
  var textPad = full
    ? 'padding:' + pad + 'px 20px ' + padB + 'px;'
    : side === 'right'
      ? 'padding:' + pad + 'px 20px ' + padB + 'px 12px;'
      : 'padding:' + pad + 'px 12px ' + padB + 'px 20px;';
  var width = full ? '100%' : '50%';
  if (half.type === 'image' &&
      _isImageSource_(half.content)) {
    return '<td class="mscrm-stack" width="' + width +
      '" valign="top" style="' + imagePad + 'max-width:' +
      width + ';">' +
      '<img class="mscrm-half-img" src="' +
      _escapeHtml_(_norm_(half.content)) +
      '" alt="" width="' + (full ? '640' : '320') +
      '" style="display:block;width:100%;' +
      'max-width:100%;height:auto;">' +
      '</td>';
  }
  // Image half with no image, or holding prose: empty cell /
  // the prose as text — never a broken img (Luke, Dec 29).
  if (half.type === 'image' && !_norm_(half.content)) {
    return '<td class="mscrm-stack" width="' + width +
      '" valign="top" style="' + imagePad + 'max-width:' +
      width + ';"></td>';
  }
  return '<td class="mscrm-stack mscrm-stack-text" width="' +
    width + '" valign="top" style="' + textPad +
    'max-width:' + width +
    ';font-family:Arial,' +
    'Helvetica,sans-serif;color:#1c1b1f;font-size:15px;' +
    'line-height:1.6;overflow-wrap:break-word;' +
    'word-wrap:break-word;">' +
    _richTextHtml_(half.content) + '</td>';
}

/**
 * @function _emailHtmlBytes_
 * @description UTF-8 byte size of generated email HTML. Gmail clips messages around 102KB, so templates warn approaching 90KB and block over 102KB (Luke, Dec 25).
 * @param {string} html  generated email HTML
 * @returns {number} byte count
 */
function _emailHtmlBytes_(html) {
  return unescape(encodeURIComponent(String(html || ''))).length;
}

/**
 * @function _emailSizeGuard_
 * @description Plain-language size verdict for generated email HTML: ok under 90KB, warning 90-102KB, blocked over 102KB with how to reduce (fewer rows/images).
 * @param {string} html  generated email HTML
 * @returns {{bytes:number, kb:number, level:string, message:string}} size verdict
 */
function _emailSizeGuard_(html) {
  var bytes = _emailHtmlBytes_(html);
  var kb = Math.round(bytes / 1024 * 10) / 10;
  if (bytes > 102 * 1024) {
    return { bytes: bytes, kb: kb, level: 'blocked',
      message: 'This email is ' + kb + 'KB, over the 102KB ' +
        'limit where Gmail clips the message. Reduce it ' +
        'before saving/sending: fewer rows, shorter text, ' +
        'or fewer image links.' };
  }
  if (bytes > 90 * 1024) {
    return { bytes: bytes, kb: kb, level: 'warning',
      message: 'This email is ' + kb + 'KB, approaching ' +
        'the 102KB Gmail clipping limit. Consider fewer ' +
        'rows or images.' };
  }
  return { bytes: bytes, kb: kb, level: 'ok',
    message: 'Email size ' + kb + 'KB of 102KB.' };
}

/**
 * @function _layoutRows_
 * @description Normalizes the repeatable content rows of a layout (Luke, Dec 25; full-width option Dec 28 — mode 'full' renders one block, absent mode is the original two halves, so existing layouts open unchanged): layout.rows when present (as many as the salesperson added, in order), otherwise the legacy section2/section3 pair, so existing two-section templates keep building identically. Each half stays selectable text-or-image; nothing is hard-coded.
 * @param {TemplateLayout} layout  section choices and content
 * @returns {TemplateSection[]} rows in render order (at least the legacy pair filtered)
 */
function _layoutRows_(layout) {
  layout = layout || {};
  if (Array.isArray(layout.rows)) {
    return layout.rows.filter(function (row) { return !!row; });
  }
  return [layout.section2, layout.section3].filter(
    function (row) { return !!row; });
}

/**
 * @function _repairLayoutFooterImage_
 * @description Repairs a signature image that landed in a content row's text field instead of the footer (Luke, Jan 2: Groom and Zoom — the Drive picker filled Row 4's text field, the row and the image beside it vanished from preview, and selecting the designed footer hid the signature entirely). A lone Drive link in a text half/full block, or in the footer text, moves to footerImage with footerType 'image' when the footer image is blank or already that link; the text field clears, a row left completely empty is dropped, and a row whose other half holds content stays. A lone Drive link in an image half is a real row image and is never moved, and a different footer image already chosen is never overwritten. Returns a copy; the input layout is never mutated, so reopening, preview, send and re-saving all repair the same way.
 * @param {TemplateLayout} layout  section choices and content
 * @returns {TemplateLayout} layout copy with any misplaced signature repaired into the footer
 */
function _repairLayoutFooterImage_(layout) {
  /** @type {TemplateLayout} */
  var out = JSON.parse(JSON.stringify(layout || {}));
  var footerSole = _soleDriveLink_(out.footerText);
  if (footerSole && (!_norm_(out.footerImage) ||
      _norm_(out.footerImage) === footerSole)) {
    out.footerImage = footerSole;
    out.footerType = 'image';
    out.footerText = '';
    return out;
  }
  var rows = _layoutRows_(out);
  for (var i = 0; i < rows.length; i++) {
    var row = rows[i];
    var halves = row.mode === 'full'
      ? [row.full] : [row.left, row.right];
    var moved = false;
    for (var j = 0; j < halves.length; j++) {
      var half = halves[j];
      if (!half || half.type === 'image') continue;
      var sole = _soleDriveLink_(half.content);
      if (!sole) continue;
      if (_norm_(out.footerImage) &&
          _norm_(out.footerImage) !== sole) continue;
      half.content = '';
      out.footerImage = sole;
      out.footerType = 'image';
      moved = true;
      break;
    }
    if (moved) {
      var rowEmpty = halves.every(function (h) {
        return !h || !_norm_(h.content);
      });
      out.rows = rowEmpty
        ? rows.filter(function (_, k) { return k !== i; })
        : rows;
      delete out.section2;
      delete out.section3;
      return out;
    }
  }
  return out;
}

/**
 * @function parseTemplateLayout
 * @description Reads the layout JSON embedded by buildTemplateHtml (MSCRM_LAYOUT comment, URI-encoded) back out of a saved template so reopening the designer restores every row in order. Templates built before repeatable rows have no marker and return null — they keep working untouched.
 * @param {string} html  saved template HTML
 * @returns {TemplateLayout|null} restored layout, or null when none embedded
 */
function parseTemplateLayout(html) {
  var match = String(html || '').match(
    /<!--MSCRM_LAYOUT:([A-Za-z0-9%._~!'()*\-]+)-->/);
  if (!match) return null;
  try {
    var layout = JSON.parse(decodeURIComponent(match[1]));
    return layout && typeof layout === 'object' ? layout : null;
  } catch (err) {
    return null;
  }
}

/**
 * @function _layoutWithBrandColors_
 * @description Returns a copy of a template layout with any missing/invalid colours filled from the brand card (Settings primary/secondary, Luke Dec 29: loading a template must show the brand colours selected in brand information, not hardcoded defaults). Explicit valid template colours are preserved exactly; footer colour defaults to the layout secondary, then the brand secondary. The input layout is never mutated.
 * @param {string} spreadsheetId  ID of the working spreadsheet
 * @param {string} brand  brand name
 * @param {TemplateLayout} layout  section choices and content
 * @returns {TemplateLayout} layout copy with brand colours filled in
 */
function _layoutWithBrandColors_(spreadsheetId, brand, layout) {
  /** @type {TemplateLayout} */
  var out = {};
  var src = layout || {};
  Object.keys(src).forEach(function (k) {
    /** @type {Object.<string, *>} */ (out)[k] =
      /** @type {Object.<string, *>} */ (src)[k];
  });
  var profile = getBrandProfile(spreadsheetId, brand);
  // Saved layouts from before brand colours existed carry the
  // system-default greys as if explicit (Luke, Dec 29 General
  // Info) — those are unset, brand card wins. A colour the
  // user actually picked (anything else) is preserved.
  /** @param {*} value @param {string} brandValue @param {string} systemDefault @returns {string} */
  var pick = function (value, brandValue, systemDefault) {
    var v = _validHexColor_(/** @type {CellValue} */ (value), '');
    if (!v || (v.toLowerCase() === systemDefault &&
        brandValue && brandValue.toLowerCase() !== systemDefault)) {
      return brandValue || v;
    }
    return v;
  };
  out.brandColor = pick(src.brandColor, profile.primaryColor, '#4a5568');
  out.secondaryColor = pick(src.secondaryColor,
    profile.secondaryColor, '#f3f0ea');
  out.footerColor = pick(src.footerColor, out.secondaryColor, '#f3f0ea');
  return out;
}

/**
 * @function _sectionOrder_
 * @description Normalizes layout.sectionOrder (section cards, Luke Dec 30): known section keys in the given order, duplicates and unknown keys dropped, missing sections appended in default order. Absent order is the original header/rows/cta/footer, so saved templates render unchanged.
 * @param {TemplateLayout} layout  section choices and content
 * @returns {string[]} section keys in email order
 */
function _sectionOrder_(layout) {
  var known = ['header', 'rows', 'cta', 'footer'];
  /** @type {string[]} */
  var out = [];
  ((layout && layout.sectionOrder) || []).forEach(function (k) {
    if (known.indexOf(k) >= 0 && out.indexOf(k) < 0) out.push(k);
  });
  known.forEach(function (k) {
    if (out.indexOf(k) < 0) out.push(k);
  });
  return out;
}

/**
 * @function _contrastTextColor_
 * @description Readable footer text colour for a background (Luke, Dec 30: dark footer text on a black footer background was unreadable in preview and the received email). Keeps the preferred colour when its WCAG contrast ratio against the background is at least 3, otherwise returns white or near-black, whichever contrasts more.
 * @param {string} backgroundColor  footer background hex colour
 * @param {string} [preferred]  preferred text hex colour
 * @returns {string} readable text hex colour
 */
function _contrastTextColor_(backgroundColor, preferred) {
  /** @param {string} hex @returns {number} relative luminance */
  var lum = function (hex) {
    var v = _validHexColor_(
      /** @type {CellValue} */ (hex), '');
    if (!v) return 1;
    var rgb = [1, 3, 5].map(function (i) {
      var c = parseInt(v.slice(i, i + 2), 16) / 255;
      return c <= 0.03928 ? c / 12.92
        : Math.pow((c + 0.055) / 1.055, 2.4);
    });
    return 0.2126 * rgb[0] + 0.7152 * rgb[1] +
      0.0722 * rgb[2];
  };
  /** @param {string} a @param {string} b @returns {number} contrast ratio */
  var ratio = function (a, b) {
    var la = lum(a), lb = lum(b);
    return (Math.max(la, lb) + 0.05) /
      (Math.min(la, lb) + 0.05);
  };
  var bg = _validHexColor_(
    /** @type {CellValue} */ (backgroundColor), '#f3f0ea');
  var fg = _validHexColor_(
    /** @type {CellValue} */ (preferred), '');
  if (fg && ratio(fg, bg) >= 3) return fg;
  return ratio('#ffffff', bg) >= ratio('#1c1b1f', bg)
    ? '#ffffff' : '#1c1b1f';
}

/**
 * @function buildTemplateHtml
 * @description Builds a complete email template from the section layout grid (Luke, Dec 23; mobile stacking Dec 28 — halves stack full-width under 620px, desktop/Outlook two columns; row background colour Dec 28): Section 1 hero banner image and/or custom title text below it; repeatable content rows between Section 1 and the call to action (as many as added; each row two halves or one full-width block, text-or-image selectable, rows full width edge to edge with only text inset 20px, optional background colour across the whole row; legacy section2/section3 still accepted); Section 4 optional full-width centre call-to-action button; Section 5 footer signature as image URL or text (toggle), on a selectable footer background colour; brand-colour horizontal divider lines between sections when enabled. Sections render in layout.sectionOrder (section cards with Move up/down, Luke Dec 30); absent order is the original header/rows/cta/footer. Consistent spacing throughout; placeholders stay live for send-time filling.
 * @param {string} brand  brand name
 * @param {string} title  template title/category
 * @param {TemplateLayout} layout  section choices and content
 * @returns {string} complete HTML template
 */
function buildTemplateHtml(brand, title, layout) {
  // A signature image misplaced into a row text field
  // repairs into the footer before rendering and before the
  // layout is embedded, so preview, send and the saved
  // template all carry it in the footer (Luke, Jan 2).
  layout = _repairLayoutFooterImage_(layout || {});
  var brandColor = _norm_(layout.brandColor) || '#4a5568';
  var footerColor = _norm_(layout.footerColor) ||
    _norm_(layout.secondaryColor) || '#f3f0ea';
  var dividerHtml = '<tr><td style="padding:0;">' +
    '<hr style="border:0;border-top:3px solid ' +
    _escapeHtml_(brandColor) + ';margin:0;"></td></tr>';
  // Per-break toggles (Luke, Dec 29): each section break
  // carries its own on/off; absent follows the layout-wide
  // dividers default, so saved templates render unchanged.
  /** @param {boolean} [explicit] @returns {string} */
  var dividerFor = function (explicit) {
    var on = explicit != null ? !!explicit
      : layout.dividers !== false;
    return on ? dividerHtml : '';
  };
  /** @type {Object.<string, string[]>} */
  var blocks = { header: [], rows: [], cta: [], footer: [] };
  var rows = blocks.header;
  if (layout.heroEnabled) {
    rows.push('<tr><td style="padding:0;"><img src="' +
      _escapeHtml_(_norm_(layout.heroImage) ||
        ('https://placehold.co/1200x400?text=' +
         encodeURIComponent(brand))) +
      '" alt="' + _escapeHtml_(brand) +
      '" width="640" style="display:block;width:100%;max-width:100%;height:auto;"></td></tr>');
  }
  if (layout.titleEnabled) {
    rows.push('<tr><td style="padding:24px 20px 0;font-family:' +
      'Arial,Helvetica,sans-serif;color:#1c1b1f;">' +
      '<h1 style="margin:0;font-size:24px;">' +
      (_norm_(layout.titleText)
        ? _richTextHtml_(layout.titleText || '')
        : _escapeHtml_(title)) +
      '</h1></td></tr>');
  }
  // Rows render as saved: a misplaced signature was already
  // repaired into the footer above, and a lone Drive link in
  // an image half is that row's image — the whole row is
  // never dropped for holding one (Luke, Jan 2: Row 4 and
  // the image beside the misplaced URL both vanished).
  var layoutRows = _layoutRows_(layout);
  rows = blocks.rows;
  layoutRows.forEach(function (sec) {
    rows.push(dividerFor(sec.dividerBefore));
    // Full-width row, no width margins (Luke, Dec 29);
    // background/divider/image flush, text inset in its cell.
    var rowBg = /^#[0-9a-fA-F]{6}$/.test(
      _norm_(sec.backgroundColor))
      ? _norm_(sec.backgroundColor) : '';
    rows.push('<tr><td' +
      (rowBg ? ' bgcolor="' + rowBg + '"' : '') +
      ' style="padding:0;' +
      (rowBg ? 'background-color:' + rowBg + ';' : '') + '">' +
      '<table role="presentation" width="100%" cellpadding="0" ' +
      'cellspacing="0" border="0" ' +
      'style="mso-table-lspace:0pt;mso-table-rspace:0pt;"><tr>' +
      (sec.mode === 'full'
        ? _layoutHalf_(sec.full, 'full',
            _rowSpacingPx_(sec, 'top'),
            _rowSpacingPx_(sec, 'bottom'))
        : _layoutHalf_(sec.left, 'left',
              _rowSpacingPx_(sec, 'top'),
              _rowSpacingPx_(sec, 'bottom')) +
            _layoutHalf_(sec.right, 'right',
              _rowSpacingPx_(sec, 'top'),
              _rowSpacingPx_(sec, 'bottom'))) +
      '</tr></table></td></tr>');
  });
  rows = blocks.cta;
  if (layout.ctaEnabled) {
    rows.push(dividerFor(layout.ctaDividerBefore));
    rows.push('<tr><td align="center" style="padding:24px 0;">' +
      '<a href="' +
      _escapeHtml_(_norm_(layout.ctaLink) || '[BOOKING_LINK]') +
      '" style="background-color:' +
      _escapeHtml_(_validHexColor_(
        /** @type {CellValue} */ (layout.ctaColor),
        brandColor)) +
      ';color:#ffffff;padding:12px 28px;text-decoration:none;' +
      'border-radius:6px;font-family:Arial,Helvetica,sans-serif;' +
      'font-size:15px;display:inline-block;">' +
      _escapeHtml_(_norm_(layout.ctaText) || 'Book a call') +
      '</a></td></tr>');
  }
  rows = blocks.footer;
  rows.push(dividerFor(layout.footerDividerBefore));
  if (layout.footerType === 'designed') {
    // Reference, not a copy: prepareEmail swaps in the current
    // designed footer, so one footer change updates all templates.
    rows.push('<!--MSCRM_FOOTER:' + _escapeHtml_(brand) + '-->');
  } else if ((layout.footerType === 'image' ||
      (layout.footerType === 'text' &&
        !_norm_(layout.footerText))) &&
      _isImageSource_(layout.footerImage)) {
    // A signature image chosen while the footer type still
    // said text (Luke, Dec 30) renders as the image, not
    // ignored beside default text.
    rows.push('<tr><td style="padding:0;background-color:' +
      _escapeHtml_(footerColor) + ';"><img src="' +
      _escapeHtml_(_norm_(layout.footerImage)) +
      '" alt="" width="640" style="display:block;width:100%;max-width:100%;height:auto;">' +
      '</td></tr>');
  } else if (layout.footerType === 'image') {
    // No footer image chosen: omit it entirely rather than
    // sending an empty img (Luke, Dec 29). Footer text, when
    // present, still shows.
    if (_norm_(layout.footerText)) {
      rows.push('<tr><td style="padding:24px 20px;' +
        'background-color:' + _escapeHtml_(footerColor) +
        ';font-family:Arial,Helvetica,sans-serif;color:' +
        _contrastTextColor_(footerColor) +
        ';font-size:14px;line-height:1.6;">' +
        _richTextHtml_(_norm_(layout.footerText)) +
        '</td></tr>');
    }
  } else {
    rows.push('<tr><td style="padding:24px 20px;background-color:' +
      _escapeHtml_(footerColor) + ';font-family:Arial,Helvetica,' +
      'sans-serif;color:' + _contrastTextColor_(footerColor) +
      ';font-size:14px;line-height:1.6;">' +
      _richTextHtml_(_norm_(layout.footerText) ||
        '[SENDER_NAME]\n[COMPANY_NAME]\n[SENDER_PHONE]\n' +
        '[SENDER_EMAIL]') +
      '</td></tr>');
  }
  return '<!DOCTYPE html>\n' +
    '<html xmlns="http://www.w3.org/1999/xhtml" ' +
    'xmlns:v="urn:schemas-microsoft-com:vml" ' +
    'xmlns:o="urn:schemas-microsoft-com:office:office">\n' +
    '<head>\n<meta charset="utf-8">\n' +
    '<meta name="viewport" content="width=device-width, ' +
    'initial-scale=1.0">\n<style>@media only screen and ' +
    '(max-width:620px){.mscrm-email{width:100%!important}' +
    '.mscrm-stack{display:block!important;width:100%!important;' +
    'max-width:100%!important;padding-left:0!important;' +
    'padding-right:0!important;box-sizing:border-box}' +
    '.mscrm-stack-text{padding-left:20px!important;' +
    'padding-right:20px!important}' +
    '.mscrm-stack img{max-width:100%!important;height:auto!important}' +
    '.mscrm-stack img.mscrm-half-img{width:100%!important}}' +
    '</style>\n<title>' + _escapeHtml_(title) +
    ' - ' + _escapeHtml_(brand) + '</title>\n' +
    '<!-- MS-CRM template built from the section layout grid: ' +
    _escapeHtml_(brand) + ' / ' + _escapeHtml_(title) +
    '. Placeholders filled at send time: [SALON_NAME] ' +
    '[FIRST_NAME] [BRAND] [BOOKING_LINK] [SENDER_NAME] ' +
    '[SENDER_PHONE] [SENDER_EMAIL] [COMPANY_NAME] ' +
    '[COMPANY_PHONE] [COMPANY_ADDRESS] [WEBSITE] [TAGLINE] ' +
    '[BRAND_LINK] [AFFILIATE_LINK] [BRAND_LOGO]. ' +
    '-->\n<!--MSCRM_LAYOUT:' +
    encodeURIComponent(JSON.stringify(layout)) + '-->\n' +
    '</head>\n' +
    '<body style="margin:0;padding:0;background-color:#EDEAE4;">' +
    '<!--[if mso]><table role="presentation" width="640" ' +
    'align="center" cellpadding="0" cellspacing="0" border="0" ' +
    'style="mso-table-lspace:0pt;mso-table-rspace:0pt;">' +
    '<tr><td><![endif]-->' +
    '<table role="presentation" width="100%" cellpadding="0" ' +
    'cellspacing="0" border="0" ' +
    'style="mso-table-lspace:0pt;mso-table-rspace:0pt;">' +
    '<tr><td align="center">' +
    '<table class="mscrm-email" role="presentation" width="640" ' +
    'cellpadding="0" cellspacing="0" border="0" ' +
    'style="background-color:#ffffff;max-width:640px;width:100%;' +
    'mso-table-lspace:0pt;mso-table-rspace:0pt;">' +
    _sectionOrder_(layout).map(function (k) {
      return blocks[k].join('');
    }).join('') +
    '</table></td></tr></table>' +
    '<!--[if mso]></td></tr></table><![endif]-->' +
    '\n</body>\n</html>\n';
}

/**
 * @function createTemplateFromLayout
 * @description Creates (or replaces) one ready-to-use template from the layout grid: file "<Title> - <Brand>.html" inside Drive MS-CRM Email Templates/<Brand>/, linked into Settings Template Links for that brand + title, so the title dropdown defines which template is used per title per brand (Luke, Dec 23).
 * @param {string} spreadsheetId  ID of the working spreadsheet (from the bound wrapper)
 * @param {string} brand  brand name
 * @param {string} title  template title/category
 * @param {TemplateLayout} layout  section choices and content
 * @returns {TemplateFilesResult} { ok, created, existing, folder } with link in folder field replaced by file URL in created count semantics — see link property
 */
function createTemplateFromLayout(spreadsheetId, brand, title,
    layout) {
  var ss = _ss_(spreadsheetId);
  seedTemplateLinks(ss);
  var root = _driveFolder_('MS-CRM Email Templates');
  var folder = _driveFolder_(brand, root);
  var fileName = title + ' - ' + brand + '.html';
  layout = _layoutWithBrandColors_(spreadsheetId, brand, layout);
  var content = buildTemplateHtml(brand, title, layout);
  var size = _emailSizeGuard_(content);
  if (size.level === 'blocked') {
    return { ok: false, created: 0, existing: 0,
             folder: 'MS-CRM Email Templates/' + brand,
             message: size.message };
  }
  var found = folder.getFilesByName(fileName);
  var file;
  if (found.hasNext()) {
    file = found.next();
    file.setContent(content);
  } else {
    file = folder.createFile(fileName, content, MimeType.HTML);
  }
  var sh = ensureSettings(ss);
  var last = Math.max(sh.getLastRow(), 2);
  var rows = sh.getRange(2, 23, last - 1, 4).getValues();
  var placed = false;
  for (var i = 0; i < rows.length; i++) {
    if (_key_(rows[i][0]) === _key_(brand) &&
        _key_(rows[i][1]) === _key_(title)) {
      sh.getRange(i + 2, 25).setValue(file.getUrl());
      if (layout && _norm_(layout.subject)) {
        sh.getRange(i + 2, 26).setValue(_norm_(layout.subject));
      }
      placed = true;
      break;
    }
  }
  if (!placed) {
    sh.getRange(last + 1, 23, 1, 5).setValues(
      [[brand, title, file.getUrl(),
        (layout && _norm_(layout.subject)) ||
          subjectForKey(brand, title), false]]);
    sh.getRange(last + 1, 27).insertCheckboxes()
      .setValue(false);
  }
  // Approved for send stamp beside the create button (Luke,
  // Dec 25): only stamped when the designer tick was set;
  // a new template otherwise starts unapproved.
  if (layout && layout.approved != null) {
    _stampApproved_(ss, brand, title, !!layout.approved);
  }
  _invalidateCaches_(spreadsheetId);
  return { ok: true, created: 1, existing: 0,
           folder: 'MS-CRM Email Templates/' + brand,
           link: file.getUrl(), message: size.message };
}

/**
 * @function _templateFile_
 * @description Resolves the linked Drive template file for a brand + title, or null when none is linked/found.
 * @param {string} spreadsheetId  ID of the working spreadsheet
 * @param {string} brand  brand name
 * @param {string} key  template title/category
 * @returns {GoogleAppsScript.Drive.File|null} the file, or null
 */
function _templateFile_(spreadsheetId, brand, key) {
  var row = templateRowFor(spreadsheetId, brand, key);
  if (!row || !_norm_(row.link)) return null;
  var fileId = (row.link.match(/\/file\/d\/([-\w]+)/) || [])[1] ||
    _idFromUrl_(row.link) ||
    (row.link.match(/[-\w]{25,}/) || [])[0] ||
    (row.link.split('/').pop() || '');
  if (!fileId) return null;
  try { return DriveApp.getFileById(fileId); } catch (e) {
    return null;
  }
}

/**
 * @function getTemplateImages
 * @description Lists the image URLs currently used in a brand/title template file, so the editor can show and remove them (Luke, Dec 23).
 * @param {string} spreadsheetId  ID of the working spreadsheet (from the bound wrapper)
 * @param {string} brand  brand name
 * @param {string} key  template title/category
 * @returns {string[]} image source URLs in template order
 */
function getTemplateImages(spreadsheetId, brand, key) {
  var file = _templateFile_(spreadsheetId, brand, key);
  if (!file) return [];
  var html = file.getBlob().getDataAsString();
  /** @type {string[]} */
  var out = [];
  var re = /<img[^>]+src="([^"]+)"/gi;
  var m;
  while ((m = re.exec(html)) !== null) out.push(m[1]);
  return out;
}

/**
 * @function removeTemplateImage
 * @description Removes every image tag using the given source URL from a brand/title template file and saves the file back to Drive (Luke, Dec 23).
 * @param {string} spreadsheetId  ID of the working spreadsheet (from the bound wrapper)
 * @param {string} brand  brand name
 * @param {string} key  template title/category
 * @param {string} src  image source URL to remove
 * @returns {OkResult} { ok } false when no template file
 */
function removeTemplateImage(spreadsheetId, brand, key, src) {
  var file = _templateFile_(spreadsheetId, brand, key);
  if (!file) return { ok: false };
  var html = file.getBlob().getDataAsString();
  var escaped = _norm_(src).replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  var cleaned = html.replace(
    new RegExp('<img[^>]+src="' + escaped + '"[^>]*>', 'gi'), '');
  file.setContent(cleaned);
  return { ok: true };
}

/* -------- Footer designer (Luke, Dec 23) -------- */
/**
 * @function buildFooterHtml
 * @description Builds a reusable email footer/signature block from a footer design: image-left, image-top (full width) or text-only layout, background and text colours, optional brand-colour top line. Templates reference the saved footer by marker, so one design change updates every template using it.
 * @param {FooterDesign} design  footer design fields
 * @returns {string} footer table-row HTML
 */
function buildFooterHtml(design) {
  design = design || {};
  var bg = _norm_(design.backgroundColor) || '#f3f0ea';
  var fg = _contrastTextColor_(bg, design.textColor);
  var brand = _norm_(design.brandColor) || '#4a5568';
  var lines = [
    _norm_(design.name) ? '<b>' + _escapeHtml_(_norm_(design.name)) +
      '</b>' : '',
    _escapeHtml_(_norm_(design.title)),
    _escapeHtml_(_norm_(design.company)),
    _escapeHtml_(_norm_(design.phone)),
    _norm_(design.email) ? '<a href="mailto:' +
      _escapeHtml_(_norm_(design.email)) + '" style="color:' +
      _escapeHtml_(fg) + ';">' + _escapeHtml_(_norm_(design.email)) +
      '</a>' : '',
    _norm_(design.website) ? '<a href="' +
      _escapeHtml_(_norm_(design.website)) + '" style="color:' +
      _escapeHtml_(fg) + ';">' +
      _escapeHtml_(_norm_(design.website).replace(/^https?:\/\//, '')) +
      '</a>' : '',
  ].filter(function (l) { return l; }).join('<br>');
  var textCell = '<td valign="top" style="padding:24px 20px;' +
    'font-family:Arial,Helvetica,sans-serif;color:' +
    _escapeHtml_(fg) + ';font-size:14px;line-height:1.6;">' +
    lines + '</td>';
  var topLine = design.brandLine
    ? 'border-top:4px solid ' + _escapeHtml_(brand) + ';' : '';
  var inner;
  if (design.layout === 'image-top' && _norm_(design.image)) {
    inner = '<tr><td style="padding:0;"><img src="' +
      _escapeHtml_(_norm_(design.image)) + '" alt="" width="640" ' +
      'style="display:block;width:100%;max-width:100%;height:auto;"></td></tr>' +
      '<tr>' + textCell + '</tr>';
  } else if (design.layout === 'image-left' &&
      _norm_(design.image)) {
    inner = '<tr><td width="180" valign="top" ' +
      'style="padding:24px 0 24px 20px;"><img src="' +
      _escapeHtml_(_norm_(design.image)) + '" alt="" width="160" ' +
      'style="display:block;width:160px;"></td>' +
      textCell + '</tr>';
  } else {
    inner = '<tr>' + textCell + '</tr>';
  }
  return '<tr><td style="padding:0;background-color:' +
    _escapeHtml_(bg) + ';' + topLine + '">' +
    '<table role="presentation" width="100%" cellpadding="0" ' +
    'cellspacing="0" border="0">' + inner +
    '</table></td></tr>';
}

/**
 * @function saveFooterDesign
 * @description Saves a designed footer for a brand: "<Brand> Footer - <Name>.html" in Drive MS-CRM Email Templates/<Brand>/, its link and design JSON remembered in Settings so the designer reopens as left and templates using the footer marker pick up changes (Luke, Dec 23).
 * @param {string} spreadsheetId  ID of the working spreadsheet (from the bound wrapper)
 * @param {string} brand  brand name
 * @param {FooterDesign} design  footer design fields
 * @returns {TemplateFilesResult} { ok, created, existing, folder, link }
 */
function saveFooterDesign(spreadsheetId, brand, design) {
  var root = _driveFolder_('MS-CRM Email Templates');
  var folder = _driveFolder_(brand, root);
  var fileName = brand + ' Footer - ' +
    (_norm_(design.name) || 'Salesperson') + '.html';
  var content = buildFooterHtml(design);
  var found = folder.getFilesByName(fileName);
  var file;
  if (found.hasNext()) {
    file = found.next();
    file.setContent(content);
  } else {
    file = folder.createFile(fileName, content, MimeType.HTML);
  }
  var key = _brandSettingKey_(brand);
  setSetting(spreadsheetId, 'FOOTER_' + key, file.getUrl());
  setSetting(spreadsheetId, 'FOOTER_DESIGN_' + key,
    JSON.stringify(design));
  _invalidateCaches_(spreadsheetId);
  return { ok: true, created: 1, existing: 0,
           folder: 'MS-CRM Email Templates/' + brand,
           link: file.getUrl() };
}

/**
 * @function getFooterDesign
 * @description Opens the footer designer state for a brand: saved design when one exists, otherwise prefilled from Your details (name, phone, email, company).
 * @param {string} spreadsheetId  ID of the working spreadsheet (from the bound wrapper)
 * @param {string} brand  brand name
 * @returns {FooterDesignState} { brands, brand, design, hasFooter }
 */
function getFooterDesign(spreadsheetId, brand) {
  // One Settings read for brands, saved design and prefill
  // details alike — the designer opens immediately.
  var settings = getSettings(spreadsheetId);
  var brands = _parseBrands_(settings['USER_BRANDS'] || '');
  var chosen = _norm_(brand) || brands[0] || '';
  var key = _brandSettingKey_(chosen);
  // Legacy key (pre-v71 footer keys lower-cased before the
  // replace, collapsing every letter to '_') still reads, so a
  // footer designed before v71 is never lost.
  var legacyKey = _key_(chosen).replace(/[^A-Z0-9]+/g, '_');
  var saved = settings['FOOTER_DESIGN_' + key] ||
    settings['FOOTER_DESIGN_' + legacyKey] || '';
  var profile = _brandProfileFromSettings_(settings, chosen,
    '', []);
  /** @type {FooterDesign} */
  var design;
  if (saved) {
    try { design = JSON.parse(saved); } catch (e) { design = {}; }
  } else {
    design = {
      name: settings['USER_FULLNAME'] || '',
      title: '', company: settings['USER_COMPANY'] || '',
      phone: settings['USER_MOBILE'] || '',
      email: settings['USER_EMAIL'] || '',
      website: profile.link || settings['USER_WEBSITE'] || '',
      image: profile.logo || '', layout: 'image-left',
      backgroundColor: profile.secondaryColor,
      textColor: '#1c1b1f',
      brandColor: profile.primaryColor, brandLine: true,
    };
  }
  return { brands: brands, brand: chosen, design: design,
           hasFooter: !!(settings['FOOTER_' + key] ||
             settings['FOOTER_' + legacyKey]) };
}


/* -------- Call to actions library (Luke, Dec 24) -------- */
/**
 * @function _ctaRows_
 * @description Reads the Settings Call to Actions table (AK:AO) as row objects with their sheet row numbers, skipping blank rows.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sh  Settings sheet
 * @returns {Array<{brand: string, title: string, text: string, link: string, color: string, row: number}>} CTA rows in sheet order
 */
function _ctaRows_(sh) {
  var last = Math.max(sh.getLastRow(), 2);
  var rows = sh.getRange(2, 37, last - 1, 5).getValues();
  /** @type {Array<{brand: string, title: string, text: string, link: string, color: string, row: number}>} */
  var out = [];
  rows.forEach(function (r, i) {
    if (!_norm_(r[0]) && !_norm_(r[1])) return;
    out.push({ brand: _norm_(r[0]), title: _norm_(r[1]),
               text: _norm_(r[2]), link: _norm_(r[3]),
               color: _norm_(r[4]), row: i + 2 });
  });
  return out;
}

/**
 * @function listCallToActions
 * @description Lists a brand's saved call to actions from the Settings Call to Actions table (AK:AO) — an expandable per-brand library of named buttons (Luke, Dec 24: booking, website, anything; create as many as needed). When a brand has none, a default "Book a call" pointing at [BOOKING_LINK] is seeded so Send email works out of the box.
 * @param {string} spreadsheetId  ID of the working spreadsheet (from the bound wrapper)
 * @param {string} brand  brand name
 * @returns {CallToAction[]} { title, text, link, color } in saved order
 */
function listCallToActions(spreadsheetId, brand) {
  var ss = _ss_(spreadsheetId);
  var sh = _sheet_(ss, SETTINGS_SHEET);
  // Light read path: only the Call to Actions columns, and the
  // full Settings repair only when the table itself is missing
  // — never on every dialogue open (Luke, Dec 24).
  if (!sh || _norm_(sh.getRange(1, 37).getValue()) !== 'CTA Brand') {
    sh = ensureSettings(ss);
  }
  var mine = _ctaRows_(sh).filter(function (r) {
    return _key_(r.brand) === _key_(brand) && r.title;
  });
  if (!mine.length && _norm_(brand)) {
    // Seed the default directly in one write at the first empty
    // table row, instead of recursing through saveCallToAction
    // (which re-ran the Settings repair and re-listed).
    var last = Math.max(sh.getLastRow(), 2);
    var vals = sh.getRange(2, 37, last - 1, 5).getValues();
    var rowNum = last + 1;
    for (var i = 0; i < vals.length; i++) {
      if (!_norm_(vals[i][0]) && !_norm_(vals[i][1])) {
        rowNum = i + 2;
        break;
      }
    }
    var primary = getBrandProfile(spreadsheetId, brand)
      .primaryColor;
    sh.getRange(rowNum, 37, 1, 5).setValues(
      [[brand, 'Book a call', 'Book a call',
        '[BOOKING_LINK]', primary]]);
    mine = [{ brand: brand, title: 'Book a call',
              text: 'Book a call', link: '[BOOKING_LINK]',
              color: primary, row: rowNum }];
  }
  return mine.map(function (r) {
    return { title: r.title, text: r.text, link: r.link,
             color: r.color };
  });
}

/**
 * @function saveCallToAction
 * @description Creates or updates one call to action in the Settings Call to Actions table (AK:AO) for a brand (Luke, Dec 24). The title is what appears in the Send email dropdown; button text, link ([BOOKING_LINK], a website/affiliate URL, any URL) and colour are the owner's. Renaming via originalTitle updates the same row; a title another CTA of the brand already uses is refused, never silently overwritten.
 * @param {string} spreadsheetId  ID of the working spreadsheet (from the bound wrapper)
 * @param {string} brand  brand name
 * @param {CallToAction} cta  { title, text, link, color }
 * @param {string} [originalTitle]  title being edited, ''/omitted for a new CTA
 * @returns {CallToActionResult} { ok, message, ctas } with the brand's list after the save
 */
function saveCallToAction(spreadsheetId, brand, cta, originalTitle) {
  cta = cta || { title: '', text: '', link: '', color: '' };
  var title = _norm_(cta.title), text = _norm_(cta.text);
  var link = _norm_(cta.link);
  var color = /^#[0-9a-fA-F]{6}$/.test(_norm_(cta.color))
    ? _norm_(cta.color) : '#4a5568';
  /** @param {string} message @returns {CallToActionResult} */
  var refuse = function (message) {
    return { ok: false, message: message,
             ctas: listCallToActions(spreadsheetId, brand) };
  };
  if (!_norm_(brand)) return refuse('Pick a brand first.');
  if (!title) return refuse('Give the call to action a title — ' +
    'that title is what shows in the Send email dropdown.');
  if (!text) return refuse('Button text is blank — that is ' +
    'the words on the button itself.');
  if (!link) return refuse('Link is blank — use [BOOKING_LINK] ' +
    'for your booking page, or paste the website address.');
  var ss = _ss_(spreadsheetId);
  var sh = ensureSettings(ss);
  var rows = _ctaRows_(sh);
  // First CTA saved for a brand still seeds the default
  // "Book a call" ahead of it, so the library is never without
  // the booking button unless the owner deletes it later.
  if (!rows.some(function (r) {
        return _key_(r.brand) === _key_(brand) && r.title;
      }) && _key_(title) !== 'book a call') {
    saveCallToAction(spreadsheetId, brand, {
      title: 'Book a call', text: 'Book a call',
      link: '[BOOKING_LINK]', color: '#4a5568' }, '');
    rows = _ctaRows_(sh);
  }
  var clash = rows.some(function (r) {
    return _key_(r.brand) === _key_(brand) &&
      _key_(r.title) === _key_(title) &&
      _key_(r.title) !== _key_(originalTitle);
  });
  if (clash) return refuse('"' + title + '" already exists for ' +
    brand + '. Pick that one to edit it, or choose another title.');
  var target = null;
  rows.forEach(function (r) {
    if (_key_(r.brand) === _key_(brand) &&
        _key_(r.title) === _key_(originalTitle)) target = r;
  });
  var rowNum;
  if (target) {
    rowNum = /** @type {{row: number}} */ (target).row;
  } else {
    // First effectively empty row in the table columns.
    var last = Math.max(sh.getLastRow(), 2);
    var vals = sh.getRange(2, 37, last - 1, 5).getValues();
    rowNum = last + 1;
    for (var i = 0; i < vals.length; i++) {
      if (!_norm_(vals[i][0]) && !_norm_(vals[i][1])) {
        rowNum = i + 2;
        break;
      }
    }
  }
  sh.getRange(rowNum, 37, 1, 5)
    .setValues([[brand, title, text, link, color]]);
  return { ok: true,
           message: 'Saved "' + title + '" for ' + brand +
             '. It now appears in the Send email ' +
             'call-to-action dropdown.',
           ctas: listCallToActions(spreadsheetId, brand) };
}

/**
 * @function deleteCallToAction
 * @description Deletes one call to action from a brand's library (Settings AK:AO) by clearing its row; the title leaves the Send email dropdown. Other brands' CTAs are untouched.
 * @param {string} spreadsheetId  ID of the working spreadsheet (from the bound wrapper)
 * @param {string} brand  brand name
 * @param {string} title  CTA title to delete
 * @returns {CallToActionResult} { ok, message, ctas } with the brand's list after the delete
 */
function deleteCallToAction(spreadsheetId, brand, title) {
  var ss = _ss_(spreadsheetId);
  var sh = ensureSettings(ss);
  var found = null;
  _ctaRows_(sh).forEach(function (r) {
    if (_key_(r.brand) === _key_(brand) &&
        _key_(r.title) === _key_(title)) found = r;
  });
  if (!found) {
    return { ok: false,
             message: 'No call to action called "' + title +
               '" for ' + brand + ' — nothing deleted.',
             ctas: listCallToActions(spreadsheetId, brand) };
  }
  sh.getRange(/** @type {{row: number}} */ (found).row, 37, 1, 5)
    .clearContent();
  return { ok: true,
           message: 'Deleted "' + title + '" for ' + brand + '.',
           ctas: listCallToActions(spreadsheetId, brand) };
}

/**
 * @function getCallToActionState
 * @description Opening state for the Call to actions designer: brands, the chosen brand, and its saved call to actions (default seeded when none).
 * @param {string} spreadsheetId  ID of the working spreadsheet (from the bound wrapper)
 * @param {string} brand  brand name, blank for first brand
 * @returns {CallToActionState} { brands, brand, ctas }
 */
function getCallToActionState(spreadsheetId, brand) {
  var brands = getBrands(spreadsheetId);
  var chosen = _norm_(brand) || brands[0] || '';
  return { brands: brands, brand: chosen,
           brandColor: chosen
             ? getBrandProfile(spreadsheetId, chosen)
                 .primaryColor : '#4a5568',
           ctas: chosen
             ? listCallToActions(spreadsheetId, chosen) : [] };
}

/**
 * @function _ctaHtml_
 * @description Renders one call to action as a centred button table row for the email body, placeholders in the link filled from the lead/Settings values (so [BOOKING_LINK] resolves at send), colour validated as a hex value.
 * @param {CallToAction} cta  { title, text, link, color }
 * @param {PlaceholderValues} values  placeholder name to replacement value
 * @returns {string} button row HTML
 */
function _ctaHtml_(cta, values) {
  var color = /^#[0-9a-fA-F]{6}$/.test(_norm_(cta.color))
    ? _norm_(cta.color) : '#4a5568';
  var link = _fillPlaceholders_(_norm_(cta.link), values);
  if (!_norm_(link)) {
    link = _norm_(values.BOOKING_LINK) ||
      _norm_(values.BRAND_LINK);
  }
  // No link anywhere: no dead button (Luke, Dec 29).
  if (!_norm_(link)) return '';
  return '<tr><td align="center" style="padding:24px 0;">' +
    '<a href="' + _escapeHtml_(link) +
    '" style="background-color:' + color +
    ';color:#ffffff;padding:12px 28px;text-decoration:none;' +
    'border-radius:6px;font-family:Arial,Helvetica,sans-serif;' +
    'font-size:15px;display:inline-block;">' +
    _escapeHtml_(_norm_(cta.text) || _norm_(cta.title)) +
    '</a></td></tr>';
}

/**
 * @function _insertCtaHtml_
 * @description Inserts the chosen call-to-action button into a prepared email above the footer: at the MSCRM_CTA_HERE marker prepareEmail leaves before a designed footer, otherwise before the closing table/body tags so it lands at the end of the body.
 * @param {string} html  prepared email HTML
 * @param {string} ctaHtml  button row HTML from _ctaHtml_
 * @returns {string} HTML with the button inserted
 */
function _insertCtaHtml_(html, ctaHtml) {
  var marker = '<!--MSCRM_CTA_HERE-->';
  if (html.indexOf(marker) >= 0) {
    return html.replace(marker, ctaHtml);
  }
  var lower = html.toLowerCase();
  var tableEnd = lower.lastIndexOf('</table>');
  if (tableEnd >= 0) {
    return html.slice(0, tableEnd) + ctaHtml +
      html.slice(tableEnd);
  }
  return html + '<table role="presentation" width="100%" ' +
    'cellpadding="0" cellspacing="0" border="0">' + ctaHtml +
    '</table>';
}

/**
 * @function templateTitlesFor
 * @description Approved template titles for a brand in the Send email dropdown: titles registered for that brand in Settings Template Links whose Approved stamp (AA) is ticked, generic keys and custom per-brand titles alike — unapproved templates are never offered for sending (Luke, Dec 25).
 * @param {string} spreadsheetId  ID of the working spreadsheet
 * @param {string} brand  brand name
 * @returns {string[]} template titles, generic keys first
 */
function templateTitlesFor(spreadsheetId, brand) {
  /** @type {string[]} */
  var titles = [];
  /** @type {Object.<string, boolean>} */
  var seen = {};
  titles.forEach(function (t) { seen[_key_(t)] = true; });
  var ss = _ss_(spreadsheetId);
  var sh = _sheet_(ss, SETTINGS_SHEET);
  if (sh) {
    var last = Math.max(sh.getLastRow(), 2);
    sh.getRange(2, 23, last - 1, 5).getValues()
      .forEach(function (r) {
        var title = _norm_(r[1]);
        if (_key_(r[0]) === _key_(brand) && title &&
            _isApproved_(r[4]) && !seen[_key_(title)]) {
          seen[_key_(title)] = true;
          titles.push(title);
        }
      });
  }
  return titles;
}

/* -------- Email: per-brand template + alias -------- */
/**
 * @function templateRowFor
 * @description Looks up one Template Links row (Settings W:AA) by brand and template key, including its Approved stamp.
 * @param {string} spreadsheetId  ID of the spreadsheet (from the bound wrapper)
 * @param {string} brand  brand name
 * @param {string} key  template key
 * @returns {TemplateLink|null} { brand, key, link, subject, approved, row }, or null
 */
function templateRowFor(spreadsheetId, brand, key) {
  var ss = _ss_(spreadsheetId);
  var sh = _sheet_(ss, SETTINGS_SHEET);
  if (!sh) return null;
  var last = Math.max(sh.getLastRow(), 2);
  var rows = sh.getRange(2, 23, last - 1, 5).getValues();
  for (var i = 0; i < rows.length; i++) {
    if (_key_(rows[i][0]) === _key_(brand) &&
        _key_(rows[i][1]) === _key_(key)) {
      return { brand: _norm_(rows[i][0]), key: _norm_(rows[i][1]),
               link: _norm_(rows[i][2]), subject: _norm_(rows[i][3]),
               approved: _isApproved_(rows[i][4]),
               row: i + 2 };
    }
  }
  return null;
}
/**
 * @function _fillPlaceholders_
 * @description Fills [PLACEHOLDER] tokens in template text from a values map; unknown placeholders are left as written.
 * @param {string} text  template text
 * @param {PlaceholderValues} values  placeholder name to replacement value
 * @returns {string} filled text
 */
function _fillPlaceholders_(text, values) {
  return String(text || '').replace(/\[([A-Z_]+)\]/g, function (m, k) {
    return values[k] != null ? values[k] : m;
  });
}
/**
 * @function _escapeHtml_
 * @description Escapes text for safe inclusion in email HTML.
 * @param {string} text  plain text
 * @returns {string} HTML-escaped text
 */
function _escapeHtml_(text) {
  return String(text || '').replace(/&/g, '&amp;')
    .replace(/</g, '&lt;').replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}
/**
 * @function _htmlToText_
 * @description Converts email HTML to readable plain text for the email dialogue edit box and the plain-text part: styles/scripts/comments dropped, links shown as "text (url)", block elements become line breaks, entities decoded.
 * @param {string} html  email HTML
 * @returns {string} readable plain text
 */
function _htmlToText_(html) {
  var text = String(html || '')
    .replace(/<!--[\s\S]*?-->/g, '')
    .replace(/<(style|script|head)[\s\S]*?<\/\1>/gi, '')
    .replace(/<a\b[^>]*href="([^"]*)"[^>]*>([\s\S]*?)<\/a>/gi,
      function (m, url, label) {
        var clean = label.replace(/<[^>]+>/g, '').trim();
        if (!url || /^\[[A-Z_]+\]$/.test(url)) return clean;
        return (clean && url !== clean)
          ? clean + ' (' + url + ')' : (clean || url);
      })
    .replace(/<br\s*\/?>/gi, '\n')
    .replace(/<\/(p|div|tr|h[1-6]|li|table)>/gi, '\n\n')
    .replace(/<\/t[dh]>/gi, '  ')
    .replace(/<[^>]+>/g, '');
  text = text.replace(/&nbsp;/gi, ' ').replace(/&#39;|&apos;/gi, "'")
    .replace(/&quot;/gi, '"').replace(/&lt;/gi, '<')
    .replace(/&gt;/gi, '>').replace(/&amp;/gi, '&');
  return text.split('\n').map(function (line) {
    return line.replace(/[ \t]+/g, ' ').trim();
  }).join('\n').replace(/\n{3,}/g, '\n\n').trim();
}
/**
 * @function _textToHtml_
 * @description Converts user-edited plain text back to email HTML paragraphs (blank line = new paragraph, single line break kept, bare URLs linkified, everything else escaped).
 * @param {string} text  plain text from the dialogue
 * @returns {string} paragraph HTML
 */
function _textToHtml_(text) {
  return String(text || '').trim().split(/\n\s*\n/)
    .filter(function (para) { return para.trim(); })
    .map(function (para) {
      var html = _escapeHtml_(para.trim()).replace(/\n/g, '<br>')
        .replace(/(https?:\/\/[^\s<]+)/g,
          '<a href="$1">$1</a>');
      return '<p style="margin:0 0 1em;font-family:Arial,' +
        'Helvetica,sans-serif;font-size:15px;line-height:1.6;' +
        'color:#1c1b1f;">' + html + '</p>';
    }).join('');
}
/**
 * @function _emailInsertPoint_
 * @description Finds where added text goes in a template: after the MS-CRM:INSERT marker comment when the template carries one; otherwise below the header — after the title heading row when the layout has one (Section 1), else after the table row holding the first (hero) image, never after a Section 2/3 image row (Luke, Dec 23: added text landed after row two). Returns a character index into the HTML.
 * @param {string} html  template HTML (placeholders already filled)
 * @returns {number} insertion index
 */
function _emailInsertPoint_(html) {
  var marker = '<!-- MS-CRM:INSERT -->';
  var at = html.indexOf(marker);
  if (at >= 0) return at + marker.length;
  var title = html.search(/<\/h1>/i);
  if (title >= 0) {
    var titleRowEnd = html.toLowerCase().indexOf('</tr>', title);
    if (titleRowEnd >= 0) return titleRowEnd + 5;
    return html.indexOf('>', title) + 1;
  }
  var img = html.search(/<img\b/i);
  if (img >= 0) {
    var rowEnd = html.toLowerCase().indexOf('</tr>', img);
    if (rowEnd >= 0) return rowEnd + 5;
    var cellEnd = html.toLowerCase().indexOf('</td>', img);
    if (cellEnd >= 0) return cellEnd + 5;
    var tagEnd = html.indexOf('>', img);
    if (tagEnd >= 0) return tagEnd + 1;
  }
  var heading = html.search(/<\/h[12]>/i);
  if (heading >= 0) return html.indexOf('>', heading) + 1;
  var body = html.search(/<body\b[^>]*>/i);
  if (body >= 0) return html.indexOf('>', body) + 1;
  return 0;
}
/**
 * @function _wrapInsertedText_
 * @description Wraps dialogue plain text as an email section at the insertion point: a table row when the header portion leaves a table open (table-based templates), otherwise a centred div. Keeps the 600px template layout intact.
 * @param {string|undefined} text  plain text to insert
 * @param {string} headerHtml  HTML before the insertion point
 * @returns {string} section HTML, or '' when text is blank
 */
function _wrapInsertedText_(text, headerHtml) {
  if (!_norm_(String(text || '')
      .replace(/<[^>]+>/g, '')
      .replace(/&(?:amp;)?nbsp;|&#0*160;/gi, ' '))) return '';
  var paras = _richTextHtml_(/** @type {string} */ (text)); // WYSIWYG rich or plain (Luke, Dec 29)
  var opens = (headerHtml.match(/<table\b/gi) || []).length;
  var closes = (headerHtml.match(/<\/table>/gi) || []).length;
  if (opens > closes) {
    return '<tr><td style="padding:20px 20px 4px;">' +
      paras + '</td></tr>';
  }
  return '<div style="max-width:600px;margin:0 auto;' +
    'padding:20px 20px 4px;">' + paras + '</div>';
}
/**
 * @function _closeOpenEmailTags_
 * @description Closing tags for an edited body that replaces the template body: closes any tables the header portion left open, plus body/html when present, so the rebuilt email stays well-formed.
 * @param {string} headerHtml  HTML before the insertion point
 * @returns {string} closing HTML
 */
function _closeOpenEmailTags_(headerHtml) {
  var opens = (headerHtml.match(/<table\b/gi) || []).length;
  var closes = (headerHtml.match(/<\/table>/gi) || []).length;
  var out = '';
  for (var i = closes; i < opens; i++) out += '</table>';
  if (/<body\b/i.test(headerHtml)) out += '</body>';
  if (/<html\b/i.test(headerHtml)) out += '</html>';
  return out;
}
/**
 * @function _placeholderValues_
 * @description Placeholder values for one lead + brand, from the lead record and Settings — the single source prepareEmail fills from and saveTemplateEdits reverse-substitutes back to tokens.
 * @param {string} spreadsheetId  ID of the spreadsheet
 * @param {string} brand  brand name (follows the lead)
 * @param {LeadRecord} lead  lead record keyed by CRM field
 * @param {Object.<string, string>} settings  Settings key/value map
 * @returns {PlaceholderValues} placeholder name to value
 */
function _placeholderValues_(spreadsheetId, brand, lead, settings) {
  lead = lead || {};
  var profile = _brandProfileFromSettings_(settings, brand,
    '', []);
  return {
    BRAND_LINK: profile.link,
    AFFILIATE_LINK: profile.affiliateLink,
    BRAND_LOGO: profile.logo,
    BRAND: brand || '',
    FIRST_NAME: /** @type {string} */ (lead['First Name']) ||
      _norm_(lead['Customer Name'] || lead['Contact Name'])
        .split(' ')[0] || '',
    WEBSITE: settings['USER_WEBSITE'] || '',
    TAGLINE: settings['TAGLINE'] || '',
    SALON_NAME: /** @type {string} */ (lead['Company Name'] || lead['Customer Name'] || ''),
    CUSTOMER_NAME: /** @type {string} */ (lead['Customer Name'] || ''),
    BOOKING_LINK: settings['BOOKING_LINK'] || '',
    SENDER_NAME: settings['USER_FULLNAME'] || '',
    SENDER_PHONE: settings['USER_MOBILE'] || '',
    SENDER_EMAIL: senderForBrand(spreadsheetId, brand),
    COMPANY_NAME: settings['USER_COMPANY'] || '',
    COMPANY_ADDRESS: settings['USER_COMPANY_ADDRESS'] || '',
    COMPANY_PHONE: settings['USER_COMP_PHONE'] || ''
  };
}
/**
 * @function _reversePlaceholders_
 * @description Turns known filled values in edited text back into [PLACEHOLDER] tokens before saving to a template, longest value first so a short name cannot clobber a longer one; blank and single-character values are skipped. Values the user retyped differently stay literal.
 * @param {string} text  edited plain text (placeholders filled)
 * @param {PlaceholderValues} values  placeholder name to filled value
 * @returns {string} text with tokens restored
 */
function _reversePlaceholders_(text, values) {
  var out = String(text || '');
  Object.keys(values || {})
    .filter(function (k) { return _norm_(values[k]).length > 1; })
    .sort(function (a, b) {
      return values[b].length - values[a].length;
    })
    .forEach(function (k) {
      out = out.split(values[k]).join('[' + k + ']');
    });
  return out;
}
/**
 * @function _stripFooterTail_
 * @description Removes a trailing footer block from edited template text when it matches the current footer text exactly (whitespace-normalised), so saving a template that references the designed footer by marker does not bake a second copy of the footer into the body.
 * @param {string} text  edited plain text
 * @param {string} footerText  current footer as plain text
 * @returns {{text: string, stripped: boolean}} text and whether the tail matched
 */
function _stripFooterTail_(text, footerText) {
  /** @param {string} s @returns {string} */
  var norm = function (s) {
    return String(s || '').replace(/\s+/g, ' ').trim();
  };
  var body = norm(text), tail = norm(footerText);
  if (!tail || body.length <= tail.length ||
      body.slice(body.length - tail.length) !== tail) {
    return { text: String(text || ''), stripped: false };
  }
  // Cut by lines from the end until the normalised remainder
  // matches, so original line breaks elsewhere survive.
  var lines = String(text || '').split('\n');
  while (lines.length &&
      norm(lines.join('\n')).length > body.length - tail.length) {
    lines.pop();
  }
  return { text: lines.join('\n').trim(), stripped: true };
}
/**
 * @function prepareEmail
 * @description Prepares a per-brand template email for a lead: subject from Template Links (or the default), body from the linked Drive template file when set, otherwise the built-in fallback, placeholders filled from the lead and Settings, sender chosen by the lead brand alias.
 * @param {string} spreadsheetId  ID of the spreadsheet (from the bound wrapper)
 * @param {string} brand  brand name (follows the lead)
 * @param {string} key  template key
 * @param {LeadRecord} lead  lead record keyed by CRM field
 * @param {EmailOptions} [opts]  dialogue adjustments for this send only: { editedText, addedText, subject, imageUrl, ctaTitle, layout } — layout rebuilds the body from the designer grid edited for this send — editedText replaces the template body text (below the header), addedText is inserted after the header image/intro header, subject overrides the template subject, ctaTitle picks a saved call to action for the brand ('None' for no button). The stored template is never changed; designing/saving lives in the Build or edit email templates designers (Luke, Dec 24).
 * @returns {PreparedEmail} { to, from, subject, htmlBody, textBody, editableText, brand, key }
 */
function prepareEmail(spreadsheetId, brand, key, lead, opts) {
  opts = opts || {};
  lead = lead || {};
  var settings = getSettings(spreadsheetId);
  var row = templateRowFor(spreadsheetId, brand, key) ||
    { subject: subjectForKey(brand, key), link: '' };
  var values = _placeholderValues_(spreadsheetId, brand, lead,
    settings);
  var body = '';
  if (opts.layout) {
    // Send-time designer edits (Luke, Dec 25): rebuild the
    // body from the edited layout grid for this send only;
    // the saved template file is never touched. Missing
    // colours fill from the brand card (Luke, Dec 29).
    body = buildTemplateHtml(brand, key,
      _layoutWithBrandColors_(spreadsheetId, brand,
        opts.layout));
  } else if (row.link) {
    var fileId = (row.link.match(/\/file\/d\/([-\w]+)/) || [])[1] ||
      _idFromUrl_(row.link) ||
      (row.link.match(/[-\w]{25,}/) || [])[0] ||
      (row.link.split('/').pop() || '');
    if (fileId) {
      try {
        body = DriveApp.getFileById(fileId).getBlob()
          .getDataAsString();
      } catch (e) { body = ''; }
    }
  }
  if (!body) {
    body = '<p>Hello [SALON_NAME],</p>' +
      '<p>Following up on ' + brand + ' — happy to send the ' +
      'details that fit your business.</p>' +
      '<p>Pick a time that works for you: ' +
      '<a href="[BOOKING_LINK]">book a call</a>. Prefer to talk? ' +
      'Call me anytime at [SENDER_PHONE], or email me at ' +
      '[SENDER_EMAIL].</p>' +
      '<p>[SENDER_NAME]<br>[COMPANY_NAME]<br>[COMPANY_PHONE]</p>';
  }
  // Starter templates created before brand colours were
  // chosen carry the system default greys; preview/send
  // recolour those exact defaults to the brand card colours
  // (Luke, Dec 29). Layout-built and hand-made templates are
  // explicit and untouched.
  if (body.indexOf('MS-CRM starter template') >= 0 &&
      body.indexOf('MSCRM_LAYOUT:') < 0) {
    var starterProfile = getBrandProfile(spreadsheetId, brand);
    body = body.replace(/#4a5568/gi,
        starterProfile.primaryColor)
      .replace(/#edeae4/gi, starterProfile.secondaryColor);
  }
  // Designed-footer marker: swap in the current saved footer
  // for this brand, so footer edits reach every template.
  body = body.replace(/<!--MSCRM_FOOTER:([^>]+)-->/g,
    function (m, footerBrand) {
      // Leave a marker so the chosen call to action lands
      // above the footer (Luke, Dec 24).
      var ctaMarker = '<!--MSCRM_CTA_HERE-->';
      var fkey = _brandSettingKey_(footerBrand);
      var legacyFkey = _key_(footerBrand)
        .replace(/[^A-Z0-9]+/g, '_');
      // Proper key, then legacy key, then the lead brand's
      // footer (a renamed brand's old marker still finds the
      // footer migrated under the new name).
      var link = settings['FOOTER_' + fkey] ||
        settings['FOOTER_' + legacyFkey] ||
        settings['FOOTER_' + _brandSettingKey_(brand)] || '';
      var fid = (link.match(/\/file\/d\/([-\w]+)/) || [])[1] ||
        (link.split('/').pop() || '');
      if (!fid) {
        // No designed footer saved yet: show a default footer
        // from Your details so the preview/send still carries
        // one (Luke, Dec 23).
        var footerProfile = getBrandProfile(spreadsheetId,
          brand);
        return ctaMarker + buildFooterHtml({
          name: settings['USER_FULLNAME'] || '',
          company: settings['USER_COMPANY'] || '',
          phone: settings['USER_MOBILE'] || '',
          email: settings['USER_EMAIL'] || '',
          website: settings['USER_WEBSITE'] || '',
          layout: 'text', brandLine: true,
          brandColor: footerProfile.primaryColor,
          backgroundColor: footerProfile.secondaryColor,
        });
      }
      try {
        return ctaMarker + DriveApp.getFileById(fid).getBlob()
          .getDataAsString();
      } catch (e) { return ctaMarker; }
    });
  var html = _fillPlaceholders_(body, values);
  var at = _emailInsertPoint_(html);
  var headerHtml = html.slice(0, at);
  var bodyHtml = html.slice(at);
  var editableText = _htmlToText_(bodyHtml);
  if (opts.editedText != null &&
      _norm_(opts.editedText) !== _norm_(editableText)) {
    // User changed the wording: rebuild the body from their
    // text (header kept exactly as the template has it).
    bodyHtml = _wrapInsertedText_(opts.editedText, headerHtml) +
      _closeOpenEmailTags_(headerHtml);
  }
  // Add-an-image-after-the-header (Luke, Dec 30): the image
  // must be a table row like added text — a <p> inside the
  // email table is foster-parented by browsers to BEFORE
  // the table, so it landed above the header logo.
  var imageTag = _norm_(opts.imageUrl)
    ? '<img src="' +
      _norm_(opts.imageUrl).replace(/"/g, '&quot;') +
      '" alt="" width="640" style="display:block;width:100%;' +
      'max-width:100%;height:auto;">'
    : '';
  var tableOpen = ((headerHtml.match(/<table\b/gi) || [])
      .length >
    (headerHtml.match(/<\/table>/gi) || []).length);
  var imageHtml = !imageTag ? ''
    : tableOpen
      ? '<tr><td style="padding:0;">' + imageTag + '</td></tr>'
      : '<p style="margin:0 0 1em;">' + imageTag + '</p>';
  var finalHtml = headerHtml + imageHtml +
    _wrapInsertedText_(opts.addedText, headerHtml) + bodyHtml;
  // Chosen call to action (Luke, Dec 24): a saved button from
  // the brand's library, rendered above the footer with its
  // link placeholders resolved. 'None'/blank adds nothing;
  // an unknown title adds nothing rather than guessing.
  // One CTA source (Luke, Dec 30): when the layout grid is
  // present its Section 4 button is the button; the send
  // extras picker mirrors it and must not add a second one.
  if (!opts.layout && _norm_(opts.ctaTitle) &&
      _key_(opts.ctaTitle) !== 'none') {
    var chosen = listCallToActions(spreadsheetId, brand)
      .filter(function (c) {
        return _key_(c.title) === _key_(opts.ctaTitle);
      })[0];
    if (chosen) {
      finalHtml = _insertCtaHtml_(finalHtml,
        _ctaHtml_(chosen, values));
    }
  }
  finalHtml = finalHtml.replace('<!--MSCRM_CTA_HERE-->', '');
  finalHtml = _cleanEmptyEmailBits_(finalHtml, values);
  var fromProfile = _brandProfileFromSettings_(settings,
    brand, '', []);
  return {
    to: /** @type {string} */ (lead['Email'] || ''),
    from: values.SENDER_EMAIL,
    fromName: _norm_(fromProfile.fromName) ||
      settings['USER_FULLNAME'] || '',
    // Editor-passed subject fills placeholders exactly like
    // the stored subject (Luke, Dec 28: [SALON_NAME] went
    // out literally when the editor subject bypassed the
    // fill). Preview and send share this path, so what the
    // preview shows is what sends; the saved template keeps
    // its placeholders (Save template and send stores the
    // raw subject, this fills only the outgoing copy).
    subject: _fillPlaceholders_(
      _norm_(opts.subject) || row.subject, values),
    htmlBody: finalHtml,
    textBody: _htmlToText_(finalHtml),
    editableText: editableText,
    brand: brand, key: key,
    hasTemplate: !!_norm_(row.link),
    hasFooter: !!(settings['FOOTER_' +
        _brandSettingKey_(brand)] ||
      settings['FOOTER_' +
        _key_(brand).replace(/[^A-Z0-9]+/g, '_')]),
    templateLink: _norm_(row.link),
    htmlBytes: _emailSizeGuard_(finalHtml).bytes,
    sizeWarning: _emailSizeGuard_(finalHtml).level === 'ok'
      ? '' : _emailSizeGuard_(finalHtml).message
  };
}
/**
 * @function saveTemplateEdits
 * @description Saves designer edits into the saved template itself (Luke, Dec 24 — designing and sending are separate workflows: this runs from the Templates designer under Build or edit email templates, never while sending; Send email adjustments are temporary and never saved). The edited subject goes to the Template Links row and the edited email text replaces the template body below the header in its Drive file: the header portion is preserved verbatim, a designed-footer marker is kept as a marker (the footer tail is stripped from the text, never baked in), and known filled values are reverse-substituted back to [PLACEHOLDER] tokens. Conservative by design: refuses when no template file is linked or the text is blank, writes nothing when nothing changed, and reports how many body images the rebuilt body drops (the same rebuild the preview shows). Added text after the header is send-only and never reaches this function.
 * @param {string} spreadsheetId  ID of the spreadsheet (from the bound wrapper)
 * @param {string} brand  brand name (follows the lead)
 * @param {string} key  template key
 * @param {string} subject  edited subject line (placeholders filled)
 * @param {string} editedText  edited email text below the header
 * @param {LeadRecord} lead  lead record the values were filled from
 * @param {boolean} [approved] Approved for send stamp to write on save (Settings AA); undefined leaves the stamp as it is
 * @returns {SaveTemplateResult} { ok, brand, key, subject, imagesDropped, footerMarkerKept, unchanged, message }
 */
function saveTemplateEdits(spreadsheetId, brand, key, subject,
    editedText, lead, approved) {
  /** @type {SaveTemplateResult} */
  var base = { ok: false, brand: brand, key: key, subject: '',
               imagesDropped: 0, footerMarkerKept: false,
               unchanged: false, message: '' };
  var row = templateRowFor(spreadsheetId, brand, key);
  var file = _templateFile_(spreadsheetId, brand, key);
  if (!row || !file) {
    base.message = 'No template file is linked for ' + brand +
      ' — ' + key + ' yet. Create the starter template file ' +
      'first, then Save writes into it.';
    return base;
  }
  if (!_norm_(editedText)) {
    base.message = 'The email text is blank — nothing saved, ' +
      'the template is unchanged.';
    return base;
  }
  var current = prepareEmail(spreadsheetId, brand, key, lead || {});
  var rawFile = file.getBlob().getDataAsString();
  if ((_norm_(editedText) === _norm_(current.editableText) &&
       (!_norm_(subject) ||
        _norm_(subject) === _norm_(current.subject))) ||
      // Template designer edits raw text (placeholders unfilled):
      // identical raw text + subject is also unchanged, so
      // opening the designer and saving untouched never rebuilds
      // (and drops images from) the template.
      (_norm_(editedText) === _norm_(_rawEditableText_(rawFile)) &&
       (!_norm_(subject) ||
        _norm_(subject) === _norm_(row.subject)))) {
    if (approved != null) {
      _stampApproved_(_ss_(spreadsheetId), brand, key,
        !!approved);
    }
    base.ok = true;
    base.unchanged = true;
    base.subject = row.subject;
    base.message = 'No changes to save — the template already ' +
      'says exactly this.';
    return base;
  }
  var settings = getSettings(spreadsheetId);
  var values = _placeholderValues_(spreadsheetId, brand,
    lead || {}, settings);
  // Layout templates round-trip identical (Luke, Dec 30:
  // save/reload came back plain text, Book a call (), raw
  // footer link). The Edit text box is a derived plain-text
  // view; rebuilding the body from it destroys rows, images,
  // CTA and footer. A layout template therefore saves only
  // subject + Approved here — layout edits save from the
  // grid (createTemplateFromLayout), never from this text.
  if (parseTemplateLayout(rawFile)) {
    var layoutSubject = _norm_(subject)
      ? _reversePlaceholders_(_norm_(subject), values)
      : row.subject;
    if (layoutSubject !== row.subject && row.row) {
      var lsh = _sheet_(_ss_(spreadsheetId), SETTINGS_SHEET);
      if (lsh) lsh.getRange(row.row, 26).setValue(layoutSubject);
    }
    if (approved != null) {
      _stampApproved_(_ss_(spreadsheetId), brand, key,
        !!approved);
    }
    _invalidateCaches_(spreadsheetId);
    base.ok = true;
    base.subject = layoutSubject;
    base.footerMarkerKept = true;
    base.message = 'Saved — layout, images, button and ' +
      'footer kept exactly as designed. Edit the rows in ' +
      'the layout grid; the plain-text box does not rebuild ' +
      'a layout template. Nothing was sent.';
    return base;
  }
  var raw = rawFile;
  var at = _emailInsertPoint_(raw);
  var headerHtml = raw.slice(0, at);
  var bodyRaw = raw.slice(at);
  var markerMatch = bodyRaw.match(/<!--MSCRM_FOOTER:[^>]+-->/);
  var marker = markerMatch ? markerMatch[0] : '';
  var text = String(editedText);
  if (marker) {
    // Footer text exactly as prepareEmail rendered it into the
    // editable text: saved footer file, else the default footer.
    var fkey = _brandSettingKey_(brand);
    var footerHtml = '';
    var flink = settings['FOOTER_' + fkey] ||
      settings['FOOTER_' +
        _key_(brand).replace(/[^A-Z0-9]+/g, '_')] || '';
    var fid = (flink.match(/\/file\/d\/([-\w]+)/) || [])[1] ||
      (flink.split('/').pop() || '');
    if (fid) {
      try {
        footerHtml = DriveApp.getFileById(fid).getBlob()
          .getDataAsString();
      } catch (e) { footerHtml = ''; }
    }
    if (!footerHtml) {
      var stripProfile = getBrandProfile(spreadsheetId, brand);
      footerHtml = buildFooterHtml({
        name: settings['USER_FULLNAME'] || '',
        company: settings['USER_COMPANY'] || '',
        phone: settings['USER_MOBILE'] || '',
        email: settings['USER_EMAIL'] || '',
        website: settings['USER_WEBSITE'] || '',
        layout: 'text', brandLine: true,
        brandColor: stripProfile.primaryColor,
        backgroundColor: stripProfile.secondaryColor,
      });
    }
    text = _stripFooterTail_(text,
      _htmlToText_(_fillPlaceholders_(footerHtml, values))).text;
  }
  var savedSubject = _norm_(subject)
    ? _reversePlaceholders_(_norm_(subject), values)
    : row.subject;
  var savedText = _reversePlaceholders_(text, values);
  var imagesDropped =
    (bodyRaw.match(/<img\b/gi) || []).length;
  var newHtml = headerHtml +
    _wrapInsertedText_(savedText, headerHtml) +
    (marker ? marker + '\n' : '') +
    _closeOpenEmailTags_(headerHtml);
  file.setContent(newHtml);
  if (savedSubject !== row.subject && row.row) {
    var sh = _sheet_(_ss_(spreadsheetId), SETTINGS_SHEET);
    if (sh) sh.getRange(row.row, 26).setValue(savedSubject);
  }
  if (approved != null) {
    _stampApproved_(_ss_(spreadsheetId), brand, key,
      !!approved);
  }
  _invalidateCaches_(spreadsheetId);
  base.ok = true;
  base.subject = savedSubject;
  base.imagesDropped = imagesDropped;
  base.footerMarkerKept = !!marker;
  base.message = 'Saved into the ' + brand + ' — ' + key +
    ' template. Nothing was sent.' +
    (imagesDropped
      ? ' The rebuilt body dropped ' + imagesDropped +
        ' image(s) below the header, as the preview showed.'
      : '') +
    (marker
      ? ' The designed-footer marker was kept, so footer ' +
        'changes still reach this template.'
      : '');
  return base;
}
/**
 * @function _rawEditableText_
 * @description Editable body text of a template file exactly as saved — placeholders unfilled, designed-footer marker removed (the footer is designed separately and referenced, never edited as body text) — for the Templates designer.
 * @param {string} rawHtml  template file HTML as saved
 * @returns {string} raw editable text below the header
 */
function _rawEditableText_(rawHtml) {
  var at = _emailInsertPoint_(rawHtml);
  var body = rawHtml.slice(at)
    .replace(/<!--MSCRM_FOOTER:[^>]+-->/g, '');
  return _htmlToText_(body);
}

/**
 * @function getTemplateForEdit
 * @description Opens one saved template in the Templates designer: raw subject and raw editable text (placeholders unfilled, so [SALON_NAME] stays a placeholder), whether a file is linked, and its Drive link. Designing is a separate workflow from sending (Luke, Dec 24).
 * @param {string} spreadsheetId  ID of the working spreadsheet (from the bound wrapper)
 * @param {string} brand  brand name
 * @param {string} key  template title
 * @returns {TemplateEditState} { brand, key, subject, editableText, hasTemplate, templateLink }
 */
function getTemplateForEdit(spreadsheetId, brand, key) {
  var row = templateRowFor(spreadsheetId, brand, key);
  var file = _templateFile_(spreadsheetId, brand, key);
  var html = file ? file.getBlob().getDataAsString() : '';
  var savedLayout = file ? parseTemplateLayout(html) : null;
  var layoutRepaired = false;
  if (savedLayout) {
    // A signature image saved into a row text field reopens
    // in the footer where it belongs (Luke, Jan 2 Groom and
    // Zoom); saving from the editor then persists the repair.
    var repairedLayout = _repairLayoutFooterImage_(savedLayout);
    layoutRepaired =
      JSON.stringify(repairedLayout) !== JSON.stringify(savedLayout);
    savedLayout = repairedLayout;
    savedLayout = _layoutWithBrandColors_(spreadsheetId, brand,
      savedLayout);
    // Footer signature field populated from the saved footer
    // (Luke, Dec 30: field blank while footer rendered). A
    // footer link lifted from a row, or the designed footer's
    // image, fills the field the editor shows.
    if (_norm_(savedLayout.footerImage) &&
        savedLayout.footerType === 'designed' &&
        _isImageSource_(savedLayout.footerImage)) {
      // Signature image picked while footer type still said
      // designed (Luke, Dec 30: Canadian Sig added, preview
      // and received email kept the black text footer). The
      // picked image wins on reopen unless it is exactly the
      // designed footer's own image.
      var ownDesign = getFooterDesign(spreadsheetId, brand)
        .design;
      if (!ownDesign ||
          _norm_(ownDesign.image) !==
            _norm_(savedLayout.footerImage)) {
        savedLayout.footerType = 'image';
      }
    }
    if (!_norm_(savedLayout.footerImage)) {
      var design = getFooterDesign(spreadsheetId, brand).design;
      if (design && _norm_(design.image)) {
        savedLayout.footerImage = _norm_(design.image);
      }
    }
  }
  return {
    brand: brand, key: key,
    subject: row ? row.subject : subjectForKey(brand, key),
    editableText: file ? _rawEditableText_(html) : '',
    hasTemplate: !!file,
    templateLink: row ? _norm_(row.link) : '',
    approved: row ? !!row.approved : false,
    layout: savedLayout,
    layoutRepaired: layoutRepaired
  };
}

/**
 * @function getTemplateDesignerState
 * @description Lightweight opening state for the Templates designer: brands and per-brand template titles from ONE Settings read — no queue read, no call-to-action seeding, no Settings repair, no per-brand lookups — so the Brand dropdown populates immediately and Luke can select a brand and test the builder (Dec 24: reusing the full Send email state left the designer blank).
 * @param {string} spreadsheetId  ID of the working spreadsheet (from the bound wrapper)
 * @returns {TemplateDesignerState} { brands, brand, templatesByBrand, templateKeys, selectedKey }
 */
function getTemplateDesignerState(spreadsheetId) {
  var grid = _settingsGrid_(_ss_(spreadsheetId));
  var lists = _emailListsFromGrid_(grid);
  /** @type {SettingsMap} */
  var settings = {};
  grid.slice(1).forEach(function (r) {
    if (_norm_(r[0])) settings[_norm_(r[0])] = _norm_(r[1]);
  });
  /** @type {Object.<string, BrandProfile>} */
  var brandProfiles = {};
  lists.brands.forEach(function (brand) {
    brandProfiles[brand] = _brandProfileFromSettings_(
      settings, brand, '', []);
  });
  return {
    brandProfiles: brandProfiles,
    brands: lists.brands,
    brand: lists.brands[0] || '',
    templatesByBrand: lists.templatesByBrand,
    templateKeys: lists.templateKeys,
    ctasByBrand: lists.ctasByBrand,
    ctaDetailsByBrand: lists.ctaDetailsByBrand,
    selectedKey: lists.templateKeys.indexOf('Introduction') >= 0
      ? 'Introduction' : (lists.templateKeys[0] || '')
  };
}

/**
 * @function getEmailDialogueState
 * @description Opening state for the Send email dialogue (Luke, Dec 23: selecting a template must bring up the editor): brands, template titles and call-to-action titles per brand (expandable, fed by the designers), the first queued lead, the template chosen in the dashboard Info to be sent field, and which brand/template pairs have a linked template file — brands/titles/links/call to actions derived from ONE Settings read (default call to action seeded only for a brand that has none), so the dialogue opens already loaded without per-brand lookups.
 * @param {string} spreadsheetId  ID of the spreadsheet (from the bound wrapper)
 * @returns {EmailDialogueState} dialogue opening state
 */
function getEmailDialogueState(spreadsheetId) {
  var ss = _ss_(spreadsheetId);
  var lists = _emailListsFromGrid_(_settingsGrid_(ss));
  _seedMissingDefaultCtas_(ss, lists);
  var items = _queueItems_(ss);
  var cells = _formValueCells_(ss);
  var selectedKey = '';
  if (cells['Info to be sent']) {
    var dash = _ensureSheet_(ss, 'Action Dashboard');
    selectedKey = _norm_(dash.getRange(
      cells['Info to be sent'].row,
      cells['Info to be sent'].col).getValue());
  }
  return {
    brands: lists.brands,
    templateKeys: lists.approvedKeys.slice(),
    templatesByBrand: lists.approvedByBrand,
    ctasByBrand: lists.ctasByBrand,
    ctaDetailsByBrand: lists.ctaDetailsByBrand,
    lead: items.length ? items[0] : null,
    selectedKey: lists.approvedKeys.indexOf(selectedKey) >= 0
      ? selectedKey : (lists.approvedKeys[0] || ''),
    templateLinks: lists.templateLinks,
    templateApproved: lists.templateApproved
  };
}
/**
 * @function getSendEditorState
 * @description Opening state for Send email, which opens the SAME wide designer editor as template building (Luke, Dec 25 — the sidebar is too narrow for the two content halves): approved template titles per brand, call to actions, the first queued lead, the dashboard Info to be sent pick (approved only, brand follows the lead), and that template's raw subject + saved layout grid so the editor loads exactly as designed. The editor is the regular template editor, identical in send mode (Luke, Dec 27): Save template and send saves edits back preserving the Approved stamp, Send without saving applies them to this send only.
 * @param {string} spreadsheetId  ID of the spreadsheet (from the bound wrapper)
 * @returns {SendEditorState} send editor opening state
 */
function getSendEditorState(spreadsheetId) {
  var cachedSend = _cacheGetJson_('mscrm:send:' + spreadsheetId);
  if (cachedSend) return cachedSend;
  var base = getEmailDialogueState(spreadsheetId);
  var lead = base.lead;
  var brand = lead && _norm_(lead['Brand'])
    ? _norm_(lead['Brand']) : (base.brands[0] || '');
  var approved = base.templatesByBrand[brand] || [];
  var selectedKey = approved.indexOf(base.selectedKey) >= 0
    ? base.selectedKey : (approved[0] || '');
  var edit = selectedKey
    ? getTemplateForEdit(spreadsheetId, brand, selectedKey)
    : null;
  var sendState = {
    brands: base.brands,
    brandProfiles: getTemplateDesignerState(spreadsheetId)
      .brandProfiles,
    brand: brand,
    templatesByBrand: base.templatesByBrand,
    templateKeys: base.templateKeys,
    ctasByBrand: base.ctasByBrand,
    ctaDetailsByBrand: base.ctaDetailsByBrand,
    lead: lead,
    selectedKey: selectedKey,
    subject: edit ? edit.subject : '',
    approved: edit ? !!edit.approved : false,
    hasTemplate: edit ? !!edit.hasTemplate : false,
    layout: edit ? edit.layout : null
  };
  _cachePutJson_('mscrm:send:' + spreadsheetId, sendState, 60);
  return sendState;
}
/**
 * @function senderForBrand
 * @description Sender address for a brand: the SENDER_<BRAND> setting when it matches a verified Gmail Send-mail-as alias, otherwise the account address.
 * @param {string} spreadsheetId  ID of the spreadsheet (from the bound wrapper)
 * @param {string} brand  brand name
 * @returns {string} sender email address
 */
function senderForBrand(spreadsheetId, brand) {
  var key = 'SENDER_' + _norm_(brand).toUpperCase()
    .replace(/[^A-Z0-9]+/g, '_');
  var wanted = getSetting(spreadsheetId, key);
  if (wanted) {
    var aliases = GmailApp.getAliases();
    for (var i = 0; i < aliases.length; i++) {
      if (_key_(aliases[i]) === _key_(wanted)) return aliases[i];
    }
  }
  return Session.getActiveUser().getEmail();
}
/**
 * @function listDriveImages
 * @description Lists image files from the user's Drive (newest first, capped) for the template dialogue's Drive image picker (Luke, Dec 23): picking one fills the image field with its Drive link, which sendEmail embeds inline.
 * @param {number} [limit]  maximum images to return, default 60
 * @returns {DriveImage[]} { id, name, url, thumbnail }
 */
function listDriveImages(limit) {
  var cap = limit || 60;
  /** @type {DriveImage[]} */
  var out = [];
  var types = [MimeType.JPEG, MimeType.PNG, MimeType.GIF];
  for (var t = 0; t < types.length && out.length < cap; t++) {
    var files = DriveApp.getFilesByType(types[t]);
    while (files.hasNext() && out.length < cap) {
      var f = files.next();
      out.push({
        id: f.getId(),
        name: f.getName(),
        url: 'https://drive.google.com/file/d/' + f.getId() +
          '/view',
        thumbnail: 'https://drive.google.com/thumbnail?id=' +
          f.getId() + '&sz=w200',
      });
    }
  }
  return out;
}

/**
 * @function uploadPastedImage
 * @description Saves an image pasted into a WYSIWYG field to Drive MS-CRM Email Templates/Pasted images and returns its Drive link + thumbnail, so pasted pictures save as pictures (Luke, Dec 30: they were stripped as data-URL img tags) and embed inline (cid:) on send. PNG/JPEG/GIF up to about 2 MB; anything else is refused in plain words.
 * @param {string} dataUrl  data:image/...;base64,... from the clipboard
 * @param {string} [name]  suggested file name
 * @returns {{ok:boolean, url?:string, thumbnail?:string, message?:string}} upload result
 */
function uploadPastedImage(dataUrl, name) {
  var m = String(dataUrl || '').match(
    /^data:(image\/(?:png|jpeg|gif));base64,([A-Za-z0-9+/=\s]+)$/);
  if (!m) {
    return { ok: false, message: 'That pasted picture is ' +
      'not a PNG, JPEG or GIF, so it was not saved. Paste ' +
      'one of those, or use Pick an image from my Drive.' };
  }
  if (m[2].length > 2800000) {
    return { ok: false, message: 'That pasted picture is ' +
      'over about 2 MB, so it was not saved — it would ' +
      'bloat the email. Paste a smaller copy.' };
  }
  var ext = m[1] === 'image/png' ? 'png'
    : m[1] === 'image/gif' ? 'gif' : 'jpg';
  var fileName = (_norm_(name) || 'Pasted image')
    .replace(/[^\w .()-]+/g, '').slice(0, 60) + '.' + ext;
  var blob = Utilities.newBlob(
    Utilities.base64Decode(m[2]), m[1], fileName);
  var folder = _driveFolder_('Pasted images',
    _driveFolder_('MS-CRM Email Templates'));
  var file = folder.createFile(blob);
  return { ok: true, url: file.getUrl(),
    thumbnail: 'https://drive.google.com/thumbnail?id=' +
      file.getId() + '&sz=w800' };
}
/**
 * @function _inlineDriveImages_
 * @description Converts Drive-hosted template images to Gmail inline (cid:) attachments at send time (Gemini's DriveApp inlineImages pattern, brought in by Luke Dec 23): any img src that is a Google Drive file link, a Drive ?id= link, or a bare Drive file ID is fetched with DriveApp and embedded, so the file needs no public sharing and recipients see it in the body. Ordinary web image URLs are left as hosted links.
 * @param {string} html  prepared email HTML
 * @returns {{html: string, inlineImages: Object.<string, GoogleAppsScript.Base.Blob>}} rewritten HTML and inline image blobs by cid name
 */
function _inlineDriveImages_(html) {
  /** @type {Object.<string, GoogleAppsScript.Base.Blob>} */
  var inlineImages = {};
  var count = 0;
  var out = String(html || '').replace(
    /<img([^>]*?)src="([^"]+)"([^>]*)>/gi,
    function (tag, before, src, after) {
      var id = (src.match(/drive\.google\.com\/file\/d\/([-\w]+)/) ||
        src.match(/drive\.google\.com\/[^"]*[?&]id=([-\w]+)/) ||
        src.match(/^([-\w]{25,})$/ ) || [])[1];
      if (!id) return tag;
      try {
        var blob = DriveApp.getFileById(id).getBlob();
        count++;
        var cid = 'mscrmImage' + count;
        inlineImages[cid] = blob;
        return '<img' + before + 'src="cid:' + cid + '"' +
          after + '>';
      } catch (e) {
        return tag;
      }
    });
  return { html: out, inlineImages: inlineImages };
}

/**
 * @function sendEmail
 * @description Sends a prepared per-brand template email via Gmail (alias From when verified), embedding Drive-hosted template images inline (cid:), blocking duplicate sends by send token and blocking any template whose Approved stamp (Settings AA) is not ticked (Luke, Dec 25 — an unfinished template never goes out by accident).
 * @param {string} spreadsheetId  ID of the spreadsheet (from the bound wrapper)
 * @param {string} brand  brand name
 * @param {string} key  template key
 * @param {LeadRecord} lead  lead record keyed by CRM field
 * @param {string} [sendToken]  duplicate-send guard token
 * @param {EmailOptions} [opts]  dialogue edits, as prepareEmail opts
 * @returns {SendEmailResult} { ok, to, from, subject }, or { ok:false, message/duplicate }
 */
function sendEmail(spreadsheetId, brand, key, lead, sendToken, opts) {
  var props = PropertiesService.getScriptProperties();
  var tokenKey = 'SENT|' + _norm_(sendToken);
  if (sendToken && props.getProperty(tokenKey)) {
    return { ok: false, duplicate: true,
             message: 'Already sent (duplicate blocked).' };
  }
  var templateRow = templateRowFor(spreadsheetId, brand, key);
  if (!templateRow || !templateRow.approved) {
    return { ok: false, message: 'This template is not ' +
      'approved for send yet. Tick Approved for send in ' +
      'Build or edit email templates \u25b8 Templates\u2026 ' +
      '(or the Approved box in Settings) and try again.' };
  }
  var draft = prepareEmail(spreadsheetId, brand, key, lead, opts);
  if (!draft.to) return { ok: false, message: 'Lead has no email.' };
  var sendSize = _emailSizeGuard_(draft.htmlBody);
  if (sendSize.level === 'blocked') {
    return { ok: false, message: sendSize.message };
  }
  var inlined = _inlineDriveImages_(draft.htmlBody);
  /** @type {GoogleAppsScript.Gmail.GmailAdvancedOptions} */
  var options = { htmlBody: inlined.html,
                  name: draft.fromName ||
                    getSetting(spreadsheetId, 'USER_FULLNAME') };
  if (Object.keys(inlined.inlineImages).length) {
    options.inlineImages = inlined.inlineImages;
  }
  var aliases = GmailApp.getAliases();
  if (aliases.map(_key_).indexOf(_key_(draft.from)) >= 0) {
    options.from = draft.from;
  }
  GmailApp.sendEmail(draft.to, draft.subject,
    draft.textBody, options);
  if (sendToken) props.setProperty(tokenKey, new Date().toISOString());
  return { ok: true, to: draft.to, from: options.from || draft.from,
           fromName: options.name, subject: draft.subject };
}
/**
 * @function listAliases
 * @description Lists the Gmail Send-mail-as aliases available to the account, for the setup dialogue.
 * @returns {string[]} alias email addresses
 */
function listAliases() { return GmailApp.getAliases(); }

/**
 * @function _colLetter_
 * @description Converts a 1-based column number to its A1 letter(s) (1 = A, 27 = AA), for building cell references in formulas.
 * @param {number} col  1-based column number
 * @returns {string} column letter(s)
 */
function _colLetter_(col) {
  var out = '';
  var n = col;
  while (n > 0) {
    var rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out;
}

/**
 * @function _ensureInfoDropdown_
 * @description Systematizes Luke's Dec 25 QUERY repair so every working spreadsheet (new copies included) gets it from setup/open, not by hand: Settings K2 holds a QUERY over Template Links W:AA filtered to the dashboard Brand cell and Approved = TRUE, spilling the loaded lead brand's approved template titles down column K, and the dashboard Info to be sent cell validates from that spill range. Idempotent: an equivalent approved QUERY formula is left untouched, Luke's original unapproved QUERY is upgraded in place, and the derived spill column below K2 is cleared so the formula can spill.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss  the working spreadsheet
 * @returns {boolean} true when the QUERY formula and validation are in place
 */
function _ensureInfoDropdown_(ss) {
  var cells = _formValueCells_(ss);
  if (!cells['Brand'] || !cells['Info to be sent']) {
    return false;
  }
  var sh = ensureSettings(ss);
  var brandRef = "'Action Dashboard'!$" +
    _colLetter_(cells['Brand'].col) + '$' +
    cells['Brand'].row;
  var formula = '=IF(' + brandRef + '<>"",IFERROR(QUERY(' +
    '$W$2:$AA$1000,"SELECT X WHERE W = \'"&' + brandRef +
    '&"\' AND AA = TRUE",0),""),"")';
  var k2 = sh.getRange(2, 11);
  var existing = _norm_(k2.getFormula());
  if (existing.indexOf('QUERY') < 0 ||
      existing.indexOf('AA') < 0) {
    sh.getRange(3, 11, 998, 1).clearContent();
    k2.setFormula(formula);
  }
  var dash = _ensureSheet_(ss, 'Action Dashboard');
  dash.getRange(cells['Info to be sent'].row,
    cells['Info to be sent'].col).setDataValidation(
      SpreadsheetApp.newDataValidation()
        .requireValueInRange(sh.getRange('K2:K999'), true)
        .setAllowInvalid(true).build());
  return true;
}

/**
 * @function getInfoSelection
 * @description Dashboard Info to be sent selection plus the loaded lead's brand and customer number, read from the form value cells only — Send email opens the wide designer editor preloaded with this pick (a trigger cannot open a dialogue; Luke, Dec 25).
 * @param {string} spreadsheetId  ID of the working spreadsheet (from the bound wrapper)
 * @returns {InfoSelection} { info, brand, customerNumber }
 */
function getInfoSelection(spreadsheetId) {
  var ss = _ss_(spreadsheetId);
  var cells = _formValueCells_(ss);
  var dash = _sheet_(ss, 'Action Dashboard');
  /**
   * @param {string} field  dashboard form field name
   * @returns {string} value cell text, '' when absent
   */
  function cellValue(field) {
    if (!dash || !cells[field]) return '';
    return _norm_(dash.getRange(cells[field].row,
      cells[field].col).getValue());
  }
  return {
    info: cellValue('Info to be sent'),
    brand: cellValue('Brand'),
    customerNumber: cellValue('Customer Number')
  };
}

/**
 * @function _removeEditorButton_
 * @description Removes the dashboard "Open email editor" button image placed by v67 (Luke, Dec 27: "what's this giant button doing there? We don't need that") — identified by its alt-text title only, so the owner's own dashboard images are never touched. Runs on open via prepareWorking, so existing spreadsheets clean themselves; nothing places it any more. Failure is silent — the menu and Info-pick routes always work.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} dash  Action Dashboard sheet
 * @returns {number} how many button images were removed
 */
function _removeEditorButton_(dash) {
  try {
    var images = dash && dash.getImages ? dash.getImages() : [];
    var removed = 0;
    for (var i = images.length - 1; i >= 0; i--) {
      if (images[i].getAltTextTitle &&
          images[i].getAltTextTitle() === 'Open email editor') {
        images[i].remove();
        removed++;
      }
    }
    return removed;
  } catch (e) { return 0; }
}


/**
 * @function _queueLock_
 * @description Script lock guarding queue writes so two ticks/clicks cannot interleave appends (speed/correctness round); returns a release function, no-op when locking is unavailable.
 * @returns {Function} release function
 */
function _queueLock_() {
  try {
    var lock = LockService.getScriptLock();
    lock.waitLock(10000);
    return function () { try { lock.releaseLock(); } catch (e) {} };
  } catch (e) { return function () {}; }
}

/* -------- Today / Pipeline / Client / Reporting (Luke, Dec 29
 * mock-up approved: daily dashboard, pipeline board, individual
 * client pipeline, reporting — real records, plain language) --- */
/**
 * @function _clientStage_
 * @description Plain-language pipeline stage for one record, derived from its Status, follow-up and last-contacted fields so existing records need no migration.
 * @param {LeadRecord} rec  lead/client record
 * @returns {string} stage name
 */
function _clientStage_(rec) {
  var status = _key_(rec['Status']);
  if (status === 'dropped') return 'Dropped';
  if (status === 'on hold') return 'On hold';
  if (status === 'save to crm' || _norm_(rec['Purchased']) === 'true') {
    return 'Saved / won';
  }
  if (_norm_(rec['Follow-up date/time'])) return 'Follow-up booked';
  if (_norm_(rec['Last Contacted']) ||
      status === '-- in progress --') return 'Working';
  return 'New';
}
/**
 * @function _todayClients_
 * @description Merges CRM records with queued records (queue wins, it is the live working copy) into plain client cards for Today/Pipeline/Client/Reporting, flagging neglected clients (overdue, or no next step and untouched for 14+ days).
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss  working spreadsheet
 * @param {string} [spreadsheetId]  for advanced Sheets batchGet
 * @returns {ClientCard[]} client cards
 */
function _todayClients_(ss, spreadsheetId) {
  /** @type {Object.<string, LeadRecord>} */
  var byKey = {};
  /** @type {Object.<string, boolean>} */
  var queued = {};
  var batch = spreadsheetId ? _batchGetValues_(spreadsheetId,
    ['CRM!A:AZ', QUEUE_DATA_SHEET + '!A:AZ']) : null;
  ['CRM', QUEUE_DATA_SHEET].forEach(function (name, sheetIdx) {
    var sh = _sheet_(ss, name);
    if (!sh && !(batch && batch[sheetIdx])) return;
    var grid = batch && batch[sheetIdx] && batch[sheetIdx].length
      ? batch[sheetIdx] : null;
    var headers = grid
      ? grid[0].map(function (h) { return _norm_(h); })
          .filter(Boolean)
      : _headers_(/** @type {GoogleAppsScript.Spreadsheet.Sheet} */ (sh)).filter(Boolean);
    var map = _headerMap_(headers);
    (grid ? grid.slice(1) : _rows_(
      /** @type {GoogleAppsScript.Spreadsheet.Sheet} */ (sh)))
      .forEach(function (r) {
      var cn = _norm_(r[map['Customer Number']]);
      if (!cn) return;
      /** @type {LeadRecord} */
      var rec = {};
      headers.forEach(function (h) { rec[h] = r[map[h]]; });
      var key = _key_(cn) + '|' + _key_(rec['Brand']);
      byKey[key] = rec;
      if (name === QUEUE_DATA_SHEET) queued[key] = true;
    });
  });
  var now = Date.now();
  return Object.keys(byKey).map(function (key) {
    var rec = byKey[key];
    var followAt = rec['Follow-up date/time']
      ? new Date(/** @type {string} */ (rec['Follow-up date/time']))
      : null;
    var lastAt = rec['Last Contacted']
      ? new Date(/** @type {string} */ (rec['Last Contacted']))
      : null;
    var stage = _clientStage_(rec);
    var terminal = stage === 'Dropped' || stage === 'Saved / won';
    var overdue = !!(followAt && !isNaN(followAt.getTime()) &&
      followAt.getTime() < now && !terminal);
    var stale = !terminal && !followAt &&
      (!lastAt || isNaN(lastAt.getTime()) ||
       now - lastAt.getTime() > 14 * 86400000);
    return {
      customerNumber: _norm_(rec['Customer Number']),
      brand: _norm_(rec['Brand']),
      company: _norm_(rec['Company Name']),
      customer: _norm_(rec['Customer Name'] ||
        rec['Contact Name']),
      phone: _norm_(rec['Phone']), email: _norm_(rec['Email']),
      status: _norm_(rec['Status']), stage: stage,
      leadSource: _norm_(rec['Lead Source']),
      followUp: _norm_(rec['Follow-up']),
      followUpAt: followAt && !isNaN(followAt.getTime())
        ? followAt.toISOString() : '',
      lastContacted: lastAt && !isNaN(lastAt.getTime())
        ? lastAt.toISOString() : '',
      notes: [_norm_(rec['Notes']), _norm_(rec['Notes 2']),
        _norm_(rec['Notes 3'])].filter(Boolean).join('\n'),
      neglected: overdue || stale, overdue: overdue,
      queued: !!queued[key],
      nextStep: _norm_(rec['Follow-up']) ||
        (followAt ? 'Follow up' : '')
    };
  }).sort(function (a, b) {
    return String(a.followUpAt || '9999')
      .localeCompare(String(b.followUpAt || '9999'));
  });
}
/**
 * @function getTodayState
 * @description Opening state for Today & pipeline (mock-up approved Dec 29): overdue/due/new/no-next-step counts, today's list, pipeline board by stage with brand filter data and neglected flags, client cards, and reporting (today/week/month contacted + converted, by brand and by source). Cached briefly; every save invalidates.
 * @param {string} spreadsheetId  ID of the spreadsheet (from the bound wrapper)
 * @returns {Object} today/pipeline/reporting state
 */
function getTodayState(spreadsheetId) {
  var cached = _cacheGetJson_('mscrm:today:' + spreadsheetId);
  if (cached) return cached;
  var ss = _ss_(spreadsheetId);
  var clients = _todayClients_(ss, spreadsheetId);
  var brands = getBrands(spreadsheetId);
  clients.forEach(function (c) {
    if (c.brand && brands.indexOf(c.brand) < 0) brands.push(c.brand);
  });
  var stages = ['New', 'Working', 'Follow-up booked', 'On hold',
    'Saved / won', 'Dropped'];
  /** @type {Object.<string, ClientCard[]>} */
  var byStage = {};
  stages.forEach(function (s) { byStage[s] = []; });
  clients.forEach(function (c) {
    (byStage[c.stage] || byStage['New']).push(c);
  });
  var startToday = new Date(); startToday.setHours(0, 0, 0, 0);
  var endToday = startToday.getTime() + 86400000;
  var today = clients.filter(function (c) {
    var t = c.followUpAt ? Date.parse(c.followUpAt) : 0;
    return c.overdue || (t >= startToday.getTime() && t < endToday);
  });
  /**
   * @param {number} days  window length in days
   * @returns {{contacted: number, converted: number}} counts
   */
  function windowCounts(days) {
    var from = Date.now() - days * 86400000;
    var contacted = 0, converted = 0;
    clients.forEach(function (c) {
      var t = c.lastContacted ? Date.parse(c.lastContacted) : 0;
      if (t >= from) {
        contacted++;
        if (c.stage === 'Saved / won') converted++;
      }
    });
    return { contacted: contacted, converted: converted };
  }
  /**
   * @param {string} field  client field to group by
   * @returns {Array<{name:string,total:number,converted:number,rate:number}>} grouped totals with conversion rate
   */
  function grouped(field) {
    /** @type {Object.<string, {name:string,total:number,converted:number,rate:number}>} */
    var out = {};
    clients.forEach(function (c) {
      var name = /** @type {Object.<string,string>} */ (/** @type {*} */ (c))[field] || 'Unassigned';
      if (!out[name]) {
        out[name] = { name: name, total: 0, converted: 0, rate: 0 };
      }
      out[name].total++;
      if (c.stage === 'Saved / won') out[name].converted++;
    });
    return Object.keys(out).map(function (k) {
      out[k].rate = out[k].total
        ? Math.round(100 * out[k].converted / out[k].total) : 0;
      return out[k];
    }).sort(function (a, b) { return b.total - a.total; });
  }
  var state = {
    generatedAt: new Date().toISOString(), brands: brands,
    counts: {
      overdue: clients.filter(function (c) {
        return c.overdue; }).length,
      dueToday: today.length,
      newLeads: byStage['New'].length,
      noNextStep: clients.filter(function (c) {
        return !c.nextStep && c.stage !== 'Dropped' &&
          c.stage !== 'Saved / won'; }).length,
      queued: clients.filter(function (c) {
        return c.queued; }).length,
      total: clients.length
    },
    today: today, clients: clients,
    pipeline: { stages: stages, byStage: byStage },
    reporting: {
      today: windowCounts(1), week: windowCounts(7),
      month: windowCounts(30),
      byBrand: grouped('brand'), bySource: grouped('leadSource')
    }
  };
  _cachePutJson_('mscrm:today:' + spreadsheetId, state, 60);
  return state;
}
/**
 * @function queueClient
 * @description One-click queue from Today/Pipeline: puts the client into the calling queue (if not already there) and loads them into the Action Dashboard form, ready to call.
 * @param {string} spreadsheetId  ID of the spreadsheet (from the bound wrapper)
 * @param {string} customerNumber  client customer number
 * @param {string} brand  client brand
 * @returns {Object} { ok, message }
 */
function queueClient(spreadsheetId, customerNumber, brand) {
  var releaseLock = _queueLock_();
  try {
  var ss = _ss_(spreadsheetId);
  var clients = _todayClients_(ss, spreadsheetId);
  /** @type {ClientCard|null} */
  var found = null;
  clients.forEach(function (c) {
    if (_key_(c.customerNumber) === _key_(customerNumber) &&
        _key_(c.brand) === _key_(brand)) found = c;
  });
  if (!found) return { ok: false,
    message: 'That client could not be found. Refresh and retry.' };
  var client = /** @type {ClientCard} */ (found);
  var q = _ensureQueue_(ss);
  var map = _headerMap_(q.dataHeaders);
  var exists = _rows_(q.data).some(function (r) {
    return _key_(r[map['Customer Number']]) ===
        _key_(customerNumber) &&
      _key_(r[map['Brand']]) === _key_(brand);
  });
  /** @type {LeadRecord} */
  var rec = {};
  q.dataHeaders.forEach(function (h) { rec[h] = ''; });
  rec['Customer Number'] = client.customerNumber;
  rec['Brand'] = client.brand;
  rec['Company Name'] = client.company;
  rec['Customer Name'] = client.customer;
  rec['Phone'] = client.phone; rec['Email'] = client.email;
  rec['Status'] = client.status;
  rec['Lead Source'] = client.leadSource;
  rec['Follow-up'] = client.followUp;
  rec['Follow-up date/time'] = client.followUpAt;
  rec['Notes'] = client.notes;
  if (!exists) {
    q.data.appendRow(q.dataHeaders.map(function (h) {
      return rec[h] || ''; }));
    q = _ensureQueue_(ss);
  }
  _loadDashboardForm_(ss, _prepareLeadForQueue_(ss, rec));
  _invalidateCaches_(spreadsheetId);
  return { ok: true, message: (client.company || client.customer ||
    client.customerNumber) + ' is loaded on the Action Dashboard.' };
  } finally { releaseLock(); }
}
/**
 * @function updateClientNextStep
 * @description Saves a client's stage/status, next-step date and a dated note from the Client view into CRM (creating the row when the client only exists in the queue) and mirrors status/date into Queue Data.
 * @param {string} spreadsheetId  ID of the spreadsheet (from the bound wrapper)
 * @param {NextStepPayload} payload  { customerNumber, brand, status, followUpAt, notes }
 * @returns {Object} { ok, message }
 */
function updateClientNextStep(spreadsheetId, payload) {
  var p = payload || {};
  var ss = _ss_(spreadsheetId);
  var crm = _ensureSheet_(ss, 'CRM');
  if (!_headers_(crm).length) _setHeaders_(crm, CRM_HEADERS);
  var headers = _ensureHeaders_(crm, CRM_HEADERS);
  var map = _headerMap_(headers);
  var rows = _rows_(crm);
  var target = 0;
  rows.forEach(function (r, i) {
    if (_key_(r[map['Customer Number']]) ===
          _key_(p.customerNumber) &&
        _key_(r[map['Brand']]) === _key_(p.brand)) target = i + 2;
  });
  if (!target) {
    target = crm.getLastRow() + 1;
    var seed = headers.map(function () { return ''; });
    seed[map['Customer Number']] = _norm_(p.customerNumber);
    seed[map['Brand']] = _norm_(p.brand);
    crm.getRange(target, 1, 1, headers.length).setValues([seed]);
  }
  /** @type {Object.<string,string>} */
  var stageStatus = {
    'New': '', 'Working': '-- In Progress --',
    'Follow-up booked': '-- In Progress --',
    'On hold': 'On Hold', 'Saved / won': 'Save to CRM',
    'Dropped': 'Dropped'
  };
  var status = stageStatus[_norm_(p.status)] !== undefined
    ? stageStatus[_norm_(p.status)] : _norm_(p.status);
  /** @param {number} col @returns {string} */
  var colLetter = function (col) {
    var out = '';
    while (col > 0) { var m = (col - 1) % 26;
      out = String.fromCharCode(65 + m) + out;
      col = Math.floor((col - 1) / 26); }
    return out;
  };
  var writes = [{ range: 'CRM!' +
    colLetter(map['Status'] + 1) + target, values: [[status]] }];
  if (_norm_(p.followUpAt)) {
    writes.push({ range: 'CRM!' +
      colLetter(map['Follow-up date/time'] + 1) + target,
      values: [[new Date(String(p.followUpAt)).toISOString()]] });
    writes.push({ range: 'CRM!' +
      colLetter(map['Follow-up'] + 1) + target,
      values: [['Custom date/time']] });
  }
  if (!_batchUpdateValues_(spreadsheetId, writes)) {
    writes.forEach(function (w) {
      crm.getRange(w.range.split('!')[1]).setValues(w.values);
    });
  }
  var stamp = '';
  if (_norm_(p.notes)) {
    stamp = Utilities.formatDate(new Date(),
      Session.getScriptTimeZone(), 'yyyy-MM-dd') + ': ' + p.notes;
    var slots = ['Notes', 'Notes 2', 'Notes 3'];
    for (var i = 0; i < slots.length; i++) {
      var cell = crm.getRange(target, map[slots[i]] + 1);
      if (!_norm_(cell.getValue())) { cell.setValue(stamp); break; }
      if (i === slots.length - 1) {
        cell.setValue(cell.getValue() + '\n' + stamp);
      }
    }
  }
  var qd = /** @type {GoogleAppsScript.Spreadsheet.Sheet} */ (_sheet_(ss, QUEUE_DATA_SHEET));
  if (qd) {
    var qHeaders = _headers_(qd).filter(Boolean);
    var qMap2 = _headerMap_(qHeaders);
    _rows_(qd).forEach(function (r, i) {
      if (_key_(r[qMap2['Customer Number']]) ===
            _key_(p.customerNumber) &&
          _key_(r[qMap2['Brand']]) === _key_(p.brand)) {
        qd.getRange(i + 2, qMap2['Status'] + 1).setValue(status);
        if (_norm_(p.notes) && qMap2['Notes'] !== undefined &&
            !_norm_(r[qMap2['Notes']])) {
          qd.getRange(i + 2, qMap2['Notes'] + 1).setValue(stamp);
        }
        if (_norm_(p.followUpAt)) {
          qd.getRange(i + 2, qMap2['Follow-up date/time'] + 1)
            .setValue(new Date(String(p.followUpAt)));
          qd.getRange(i + 2, qMap2['Follow-up'] + 1)
            .setValue('Custom date/time');
        }
      }
    });
  }
  _invalidateCaches_(spreadsheetId);
  return { ok: true, message: 'Next step saved.' };
}
/**
 * @function warmCaches
 * @description Predict-and-preload (Luke, Dec 29): warms Settings dialogue state on open/first run and the likely Send-email editor state on dashboard load, so the first click hits cache instead of the library. Best-effort; failures never block opening.
 * @param {string} spreadsheetId  ID of the spreadsheet (from the bound wrapper)
 * @returns {Object} { ok, warmed }
 */
function warmCaches(spreadsheetId) {
  var warmed = [];
  try { getSettingsDialogueState(spreadsheetId);
    warmed.push('settings'); } catch (e) {}
  try { getSendEditorState(spreadsheetId);
    warmed.push('send'); } catch (e) {}
  try { getTodayState(spreadsheetId);
    warmed.push('today'); } catch (e) {}
  return { ok: true, warmed: warmed };
}

/**
 * @function prepareWorking
 * @description Bound-callable working-sheet preparation on open: seeds working spreadsheets/Settings and Template Links, refreshes the Settings placeholder reference table (AQ:AS, Luke Dec 28 — every dashboard load, so it never drifts from the code), migrates/trims the call queue to A:G with full records on hidden Queue Data, and loads the first queued lead into the form viewport.
 * @param {string} spreadsheetId  ID of the spreadsheet (from the bound wrapper)
 * @returns {OkResult} { ok }
 */
function prepareWorking(spreadsheetId) {
  var ss = _ss_(spreadsheetId);
  setupWorkingTabs(ss);
  seedTemplateLinks(ss);
  _refreshPlaceholderReference_(ss);
  _ensureInfoDropdown_(ss);
  // Migrate/trim the queue and load the first queued lead into
  // the form viewport on open (Luke, Dec 22).
  var q = _ensureQueue_(ss);
  // Notes merged block + Log call time tick-box on an existing
  // dashboard that predates them (idempotent).
  var cells = _formValueCells_(ss);
  if (cells['Notes']) {
    try {
      q.dash.getRange(cells['Notes'].row, cells['Notes'].col,
        2, 8 - cells['Notes'].col).merge()
        .setWrap(true).setVerticalAlignment('top');
    } catch (e) {}
  }
  if (cells['Call time'] &&
      _norm_(q.dash.getRange(cells['Call time'].row + 1,
        cells['Call time'].col + 1).getValue()) !==
        'Log call time') {
    q.dash.getRange(cells['Call time'].row + 1,
      cells['Call time'].col).insertCheckboxes().setValue(false);
    q.dash.getRange(cells['Call time'].row + 1,
      cells['Call time'].col + 1).setValue('Log call time')
      .setFontWeight('bold');
  }
  _removeEditorButton_(q.dash);
  var qMap = _headerMap_(q.dataHeaders);
  var first = _rows_(q.data).filter(function (r) {
    return _norm_(r[qMap['Customer Number']]);
  })[0];
  if (first) {
    /** @type {LeadRecord} */
    var rec = {};
    q.dataHeaders.forEach(function (h) { rec[h] = first[qMap[h]]; });
    _loadDashboardForm_(ss, rec);
  }
  return { ok: true };
}

/* -------- Action Dashboard form (Luke, Dec 15) --------
 * Form at the top, built from the Dashboard Header Location
 * table in Settings (AD:AF): header at Location, value cell in
 * the Field Position direction. Call queue below the form. */
/**
 * @function _parseA1_
 * @description Parses an A1 cell reference (e.g. G12) into 1-based row/column numbers.
 * @param {string} ref  A1 reference text
 * @returns {CellPosition|null} { row, col }, or null when unparseable
 */
function _parseA1_(ref) {
  var m = _norm_(ref).toUpperCase().match(/^([A-Z]+)(\d+)$/);
  if (!m) return null;
  var col = 0;
  for (var i = 0; i < m[1].length; i++) {
    col = col * 26 + (m[1].charCodeAt(i) - 64);
  }
  return { row: parseInt(m[2], 10), col: col };
}
/**
 * @function _dashboardTable_
 * @description Reads the Dashboard Header Location table from Settings (AD:AF) into field entries with parsed cell position and value direction (UP/DOWN/LEFT/RIGHT, default DOWN).
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss  the spreadsheet
 * @returns {DashboardField[]} [{ field, ref, pos, direction }]
 */
function _dashboardTable_(ss) {
  var sh = _sheet_(ss, SETTINGS_SHEET);
  if (!sh || sh.getMaxColumns() < 32) return [];
  var rows = sh.getRange(2, 30,
    Math.max(sh.getLastRow() - 1, 1), 3).getValues();
  /** @type {DashboardField[]} */
  var out = [];
  rows.forEach(function (r) {
    var field = _norm_(r[0]);
    if (!field) return;
    var pos = _parseA1_(r[1]);
    var dir = _norm_(r[2]).toUpperCase() || 'DOWN';
    if (['UP', 'DOWN', 'LEFT', 'RIGHT'].indexOf(dir) < 0) {
      dir = 'DOWN';
    }
    out.push({ field: field, ref: _norm_(r[1]), pos: pos,
               direction: /** @type {FieldDirection} */ (dir) });
  });
  return out;
}
/**
 * @function _queueHeaderRow_
 * @description Finds the Action Dashboard call-queue header row by scanning column A for Customer Number; 0 when the form/queue is not built yet.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} dash  the Action Dashboard sheet
 * @returns {number} 1-based queue header row, or 0
 */
function _queueHeaderRow_(dash) {
  var last = dash.getLastRow();
  if (last < 1) return 0;
  var colA = dash.getRange(1, 1, last, 1).getValues();
  for (var i = 0; i < colA.length; i++) {
    if (_norm_(colA[i][0]) === 'Customer Number') return i + 1;
  }
  return 0;
}
/**
 * @function buildDashboardForm
 * @description Builds the Action Dashboard call form from the Dashboard Header Location table (header at its Location, value cell in the Field Position direction, checkboxes/dropdowns applied), preserving existing queue records on hidden Queue Data and rebuilding the A:G call queue below the form, trimming to 50 rows x A:H with gridlines off and loading the first queued lead into the form. Fields with no cell location, or colliding with another field value cell, are skipped and reported.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss  the spreadsheet
 * @returns {DashboardBuildResult} { ok, placed, skipped, queueRow, queued }
 */
function buildDashboardForm(ss) {
  ensureSettings(ss);
  var dash = _ensureSheet_(ss, 'Action Dashboard');
  var table = _dashboardTable_(ss);
  if (!table.length) return { ok: false, placed: 0 };
  // Preserve existing queue records before rebuilding.
  var oldQueueRow = _queueHeaderRow_(dash);
  var queueHeaders = CRM_HEADERS.slice();
  /** @type {SheetRow[]} */
  var queueRecords = [];
  if (oldQueueRow) {
    queueHeaders = dash.getRange(oldQueueRow, 1, 1,
      dash.getLastColumn()).getValues()[0]
      .map(function (h) { return String(h || '').trim(); })
      .filter(Boolean);
    if (dash.getLastRow() > oldQueueRow) {
      queueRecords = dash.getRange(oldQueueRow + 1, 1,
        dash.getLastRow() - oldQueueRow,
        queueHeaders.length).getValues()
        .filter(function (r) { return _norm_(r[0]); });
    }
  }
  var maxRow = 1, maxCol = 7;
  table.forEach(function (e) {
    if (!e.pos) return;
    maxRow = Math.max(maxRow, e.pos.row +
      (e.direction === 'DOWN' ? 1 : 0));
    maxCol = Math.max(maxCol, e.pos.col +
      (e.direction === 'RIGHT' ? 1 : 0));
  });
  // Luke's layout: Call queue label row 39, header row 40,
  // unless a taller custom form needs the queue lower.
  var queueRow = Math.max(40, maxRow + 3);
  // Clear form + old queue area, then rebuild in Luke's
  // Dec 22 formatting: warm sheet background, blue-grey bold
  // headers, white value cells, grey borders, gridlines off.
  try { dash.getRange(1, 1, 50, 8).breakApart(); } catch (e) {}
  dash.getRange(1, 1, Math.max(dash.getLastRow(), queueRow),
    Math.max(dash.getLastColumn(), queueHeaders.length))
    .clearContent().clearDataValidations();
  _trimDashboard_(dash);
  // Appearance colours theme the dashboard form (Luke, Dec 28):
  // SHEET_BG_COLOR background, FORM_CELL_COLOR value cells,
  // BORDER_COLOR borders — same three settings as dialogues.
  var themeSettings = getSettings(ss.getId());
  var bgColor = _validHexColor_(
    themeSettings['SHEET_BG_COLOR'], '#f5f2eb');
  var cellColor = _validHexColor_(
    themeSettings['FORM_CELL_COLOR'], '#ffffff');
  var borderColor = _validHexColor_(
    themeSettings['BORDER_COLOR'], '#999999');
  dash.getRange(1, 1, 50, 8).setBackground(bgColor);
  var checkboxFields = getList(ss.getId(), 'Checkbox fields');
  /** @type {Object.<string, string>} */
  /** @type {Object.<string, string>} */
  var dropdowns = {
    'Status': 'Status options',
    'Follow-up': 'Follow-up options',
    'Info to be sent': 'Info to be sent'
  };
  var placed = 0;
  /** @type {string[]} */
  var skipped = [];
  // Guard: a header landing on another field's value cell would
  // corrupt that field (e.g. Mobile Number at G12, where Lead
  // Source's value goes). Skip and report instead.
  /** @type {Object.<string, string>} */
  var valueCells = {};
  table.forEach(function (e) {
    if (!e.pos) return;
    var vr = e.pos.row + (e.direction === 'DOWN' ? 1
      : e.direction === 'UP' ? -1 : 0);
    var vc = e.pos.col + (e.direction === 'RIGHT' ? 1
      : e.direction === 'LEFT' ? -1 : 0);
    valueCells[vr + ',' + vc] = e.field;
  });
  /** @type {Object.<string, boolean>} */
  var seenHeaders = {};
  table.forEach(function (e) {
    if (!e.pos) { skipped.push(e.field); return; }
    var key = e.pos.row + ',' + e.pos.col;
    if (seenHeaders[key]) return; // duplicate row, built once
    seenHeaders[key] = true;
    if (valueCells[key] && valueCells[key] !== e.field) {
      skipped.push(e.field + ' (collides with ' +
        valueCells[key] + ' value at ' + e.ref + ')');
      return;
    }
    var header = dash.getRange(e.pos.row, e.pos.col);
    header.setValue(e.field).setFontWeight('bold')
      .setBackground('#d0e0e8')
      .setBorder(true, false, false, false, false, false,
        borderColor, SpreadsheetApp.BorderStyle.SOLID);
    var vRow = e.pos.row + (e.direction === 'DOWN' ? 1
      : e.direction === 'UP' ? -1 : 0);
    var vCol = e.pos.col + (e.direction === 'RIGHT' ? 1
      : e.direction === 'LEFT' ? -1 : 0);
    if (vRow >= 1 && vCol >= 1) {
      var value = dash.getRange(vRow, vCol);
      value.setBackground(cellColor)
        .setBorder(true, true, true, true, false, false,
          borderColor, SpreadsheetApp.BorderStyle.SOLID);
      if (e.field === 'Call time') {
        value.setNumberFormat('h:mm:ss AM/PM');
      }
      if (e.field === 'Follow-up date/time') {
        value.setNumberFormat('yyyy-mm-dd h:mm AM/PM');
      }
      if (checkboxFields.indexOf(e.field) >= 0) {
        value.insertCheckboxes();
      } else if (dropdowns[e.field]) {
        // Dropdown lists are text lists in Settings.
        var options = /** @type {string[]} */ (getList(ss.getId(), dropdowns[e.field])
          .filter(Boolean));
        if (options.length) {
          value.setDataValidation(SpreadsheetApp
            .newDataValidation().requireValueInList(options, true)
            .setAllowInvalid(true).build());
        }
      }
    }
    placed++;
  });
  // Queue below the form: A:G summary only (Luke, Dec 22);
  // full records preserved on hidden Queue Data.
  var data = _queueData_(ss);
  var dataHeaders = _headers_(data).filter(Boolean);
  var dataMap = _headerMap_(dataHeaders);
  /** @type {Object.<string, boolean>} */
  var existingKeys = {};
  _rows_(data).forEach(function (r) {
    existingKeys[_key_(r[dataMap['Customer Number']]) + '|' +
      _key_(r[dataMap['Brand']])] = true;
  });
  queueRecords.forEach(function (r) {
    /** @type {LeadRecord} */
    var rec = {};
    queueHeaders.forEach(function (h, i) { rec[h] = r[i]; });
    if (!_norm_(rec['Customer Number'])) return;
    var key = _key_(rec['Customer Number']) + '|' +
      _key_(rec['Brand']);
    if (existingKeys[key]) return;
    existingKeys[key] = true;
    dataHeaders = _ensureHeaders_(data, Object.keys(rec));
    data.getRange(data.getLastRow() + 1, 1, 1,
      dataHeaders.length).setValues([dataHeaders.map(
        function (h) { return rec[h] != null ? rec[h] : ''; })]);
  });
  dataMap = _headerMap_(dataHeaders);
  var allRecords = _rows_(data).filter(function (r) {
    return _norm_(r[dataMap['Customer Number']]);
  });
  // Notes merged open block E5:G6 (Luke, Dec 22), wrapped.
  var notesCell = _formValueCells_(ss)['Notes'];
  if (notesCell) {
    try {
      dash.getRange(notesCell.row, notesCell.col, 2,
        8 - notesCell.col).merge()
        .setWrap(true).setVerticalAlignment('top')
        .setBackground(cellColor)
        .setBorder(true, true, true, true, false, false,
          borderColor, SpreadsheetApp.BorderStyle.SOLID);
    } catch (e) {}
  }
  // Log call time tick-box below the Call time value.
  var callCell = _formValueCells_(ss)['Call time'];
  if (callCell) {
    dash.getRange(callCell.row + 1, callCell.col)
      .insertCheckboxes().setValue(false);
    dash.getRange(callCell.row + 1, callCell.col + 1)
      .setValue('Log call time').setFontWeight('bold');
  }
  dash.getRange(queueRow - 1, 1).setValue('Call queue')
    .setFontWeight('bold').setFontSize(12)
    .setBackground('#d0e0e8');
  dash.getRange(queueRow, 1, 1, 7)
    .setValues([QUEUE_DISPLAY_HEADERS]).setFontWeight('bold')
    .setBackground(bgColor);
  var visibleRecords = allRecords.slice(0,
    Math.max(50 - queueRow, 0));
  if (visibleRecords.length) {
    dash.getRange(queueRow + 1, 1, visibleRecords.length, 7)
      .setValues(visibleRecords.map(function (r) {
        return QUEUE_DISPLAY_HEADERS.map(function (h) {
          return dataMap[h] != null ? r[dataMap[h]] : '';
        });
      }));
  }
  _trimDashboard_(dash);
  dash.setFrozenRows(0);
  if (allRecords.length) {
    /** @type {LeadRecord} */
    var first = {};
    dataHeaders.forEach(function (h) {
      first[h] = allRecords[0][dataMap[h]];
    });
    _loadDashboardForm_(ss, first);
  }
  _ensureInfoDropdown_(ss);
  return { ok: true, placed: placed, skipped: skipped,
           queueRow: queueRow, queued: allRecords.length };
}
/**
 * @function rebuildDashboardForm
 * @description Bound-callable rebuild of the Action Dashboard form after Dashboard Header Location table edits.
 * @param {string} spreadsheetId  ID of the spreadsheet (from the bound wrapper)
 * @returns {DashboardBuildResult} buildDashboardForm result
 */
function rebuildDashboardForm(spreadsheetId) {
  return buildDashboardForm(_ss_(spreadsheetId));
}
