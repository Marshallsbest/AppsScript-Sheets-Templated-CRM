/**
 * MS_CRM_Library.gs — shared core logic for the MS CRM calling app.
 * Library version 2026-11-24-v3-staging-controls (Luke Marshall, Nov 24, 2026).
 * Part of the CRM Toolkit. Product- and brand-agnostic: no
 * company or brand is named in this code. The brand a rep
 * works with — name and settings — is read from their own workbook's
 * Setup sheet at runtime, never hard-coded here.
 *
 * WHAT THIS IS
 *   The Library holds ALL business logic for the calling app. Two thin
 *   surfaces share it:
 *     - the phone web app  (MS_CRM_WebApp.gs + .html client)
 *     - the desktop sidebar (MS_CRM_Sidebar.gs opener + .html, opened
 *       from the CRM menu inside the spreadsheet)
 *   Logic changes are made HERE once, centrally. Neither surface holds
 *   business logic; both call the functions below (directly, or through
 *   the thin wrappers in the container / sidebar files).
 *
 * CLIENT IDENTIFIER
 *   Client projects (the bound web app and the sidebar) add this library
 *   under Libraries with the identifier MSCRM and call
 *   MSCRM.listSources(), MSCRM.getLeads(), and so on.
 *   That identifier is the contract between this library and its
 *   clients — the client files must use it (see the setup guide).
 *
 *   The Action Dashboard and the engine file are NOT touched by this
 *   library. The dashboard stays in the workbook, sidelined, as a fallback.
 *
 * MODELS
 *   Lead  — one client record (id = sourceSheet + ':' + sourceRow).
 *           Built from a raw sheet row by Lead.fromSheetRow(); mapped onto
 *           the 79 CRM columns by Lead.toCRMRow().
 *   Sheet — one source-sheet descriptor: name, key, live headers, and a
 *           column map naming which header holds name / company / phone /
 *           email / city for THAT sheet. The Lead builder reads fields
 *           through the Sheet's column map, never through hard-coded
 *           column letters per sheet.
 *
 * TRANSFER (efficient, by design)
 *   Client <-> library transfer is plain JSON objects (google.script.run
 *   serialises them). The Lead and Sheet classes live in the library; the
 *   client holds plain-object copies.
 *   - getLeads(source) reads the sheet ONCE (one getValues) and returns
 *     Lead objects; the client keeps them in memory and reuses them.
 *   - stageLeads sends only the selected [{sourceSheet, sourceRow}] pairs.
 *   - saveStagedToCRM sends only the ONE changed record
 *     {stagingRow, fields, notes, callDateTime, fingerprint}; the library
 *     rebuilds the Lead from the Staging tab pointer and writes that one
 *     CRM row — never the whole dataset, never a whole-sheet rewrite.
 *   - Inside the library, sheet reads are cached per execution in memory
 *     only; lead data is NEVER cached across executions (it would go stale).
 *   - Batch reads: one getValues per sheet per call, never cell-by-cell.
 *
 * WRITE-BACK (Luke's decision, Nov 19, 2026)
 *   Save = a SURGICAL single-row write: append/update that one CRM row,
 *   stamp that one source cell, write that one notes slot, mark that one
 *   staging row Worked. The dirty-fingerprint check means only cells that
 *   actually changed are written (save idempotency). The Fiddler-style
 *   alternative — re-read the whole sheet, adjust the one record in
 *   memory, write the whole thing back — is an allowed FALLBACK only, not
 *   the default, and is NOT implemented here: no dumpValues-style
 *   whole-sheet rewrite touches the live CRM, ever.
 *
 * FIDDLER PATTERNS ADOPTED (Bruce McPherson's cUseful Fiddler, now
 * bmFiddler — patterns only, NOT a dependency)
 *   - One read in, one write out (single getValues on load; surgical
 *     write on save).
 *   - Header -> index map + row objects keyed by header name.
 *   - Duplicate/blank header handling in the READ/model layer only:
 *     the CRM has five Notes* headers and two Comments headers; when a
 *     row is built into an object the duplicates are renamed to distinct
 *     keys (Notes*, Notes*_2, Notes*_3, ... / Comments, Comments_2).
 *     That renaming NEVER touches the write path: FIELD MAP writes Notes
 *     by POSITION (first empty slot).
 *   - Dirty fingerprints: a hash snapshot at load; only changed cells
 *     are written.
 *   - expBackoff-style retry wrapper around sheet/store calls.
 *   Deliberately LEFT OUT (see the setup doc for why): the cUseful /
 *   bmFiddler library dependency itself; dumpValues whole-sheet rewrites;
 *   nested-object flattening (our models are flat); loading the whole CRM
 *   into memory; cross-execution caching of lead data.
 *
 * MAPPING
 *   Lead rows are mapped onto CRM fields through the workbook's FIELD MAP
 *   tab, exactly as the engine does (same helpers, same placement):
 *   a source header writes to ALL CRM fields it claims, in row order,
 *   per-CRM-field first-seen-wins. Name capitalisation follows engine BT
 *   (first letter of each word, rest unchanged). The trailing country of
 *   a full address fills Country only when empty, never overwriting.
 *
 * SETUP REQUIRED IN THE LIBRARY PROJECT (see the MS CRM setup guide):
 *   - Advanced Google service "Tasks" enabled (Services +), for the
 *     follow-up task. CalendarApp is built-in.
 *   - The library opens the workbook by ID: _libSpreadsheet_() takes an
 *     optional spreadsheetId from the caller and falls back to
 *     WEBAPP_SPREADSHEET_ID below. That constant is the single
 *     deployment-specific line in this file; it goes away once every
 *     client passes its own workbook ID. The library does NOT rely on
 *     SpreadsheetApp.getActiveSpreadsheet().
 *   - The web app URL is stored once with setWebAppUrl() after deploy, so
 *     the sidebar (which has no web app URL of its own) can build the
 *     callback deep link too.
 *
 * @OnlyCurrentDoc — the library opens the workbook by ID; it never touches
 * any other spreadsheet.
 */

var MS_CRM_LIB_VERSION = '2026-11-24-v5-working-slots';
// DEPLOYMENT-SPECIFIC LINE: the fallback workbook ID, used only when a
// caller does not pass a spreadsheetId. Remove this constant once every
// client passes its own workbook ID.
var WEBAPP_SPREADSHEET_ID = '1mr_lCcWcskFHKJwxbuJN_JwY1VUjT-yNVW94Ok9rvDw';
var FIELD_MAP_SHEET = 'FIELD MAP';
var CRM_SHEET = 'CRM';
var STAGING_SHEET = 'Staging';
var SETUP_SHEET = 'Setup';
var CRM_STATUS_SENT = 'already sent to CRM';
var STAGING_HEADERS = ['Source Sheet', 'Source Row', 'Name', 'Company', 'Phone', 'Email', 'City', 'Staged At', 'Worked?', 'CRM Row'];
var LEAD_SOURCE_SHEETS = ['Meta Leads', 'Customer Leads', 'Canadian Leads', 'American Leads', 'Trade show leads'];
var SHEET_KEYS = {
  'Meta Leads': 'meta',
  'Customer Leads': 'customer',
  'Canadian Leads': 'canadian',
  'American Leads': 'american',
  'Trade show leads': 'tradeshow',
  'CRM': 'crm'
};
// Lead Source value the engine stamps per route (engine ROUTE_CONTROL).
var ROUTE_LEAD_SOURCE = {
  'Meta Leads': 'meta',
  'Customer Leads': 'Customer Leads',
  'Canadian Leads': 'Canadian Leads',
  'American Leads': 'American Leads',
  'Trade show leads': 'Trade show leads'
};
// CRM column positions (1-based) for the five sequenced Date/Notes pairs.
var NOTE_SLOT_COLS = [[10, 11], [12, 13], [14, 15], [16, 17], [18, 19]];
var CALENDAR_EVENT_ID_COL = 78;
var TASK_ID_COL = 79;
// Fallback follow-up durations (ms) when the Setup durations column is empty.
// Mirrors the engine's fallback map.
var FOLLOW_UP_FALLBACK_MS = {
  'Callback in 2 hours': 2 * 60 * 60 * 1000,
  'Callback tomorrow': 24 * 60 * 60 * 1000,
  'Callback in 3 days': 3 * 24 * 60 * 60 * 1000,
  'Callback in 1 week': 7 * 24 * 60 * 60 * 1000,
  'Callback in 2 weeks': 14 * 24 * 60 * 60 * 1000,
  'Follow-up in 30 days': 30 * 24 * 60 * 60 * 1000
};

/**
 * Sheet — a source-sheet descriptor.
 * Fields: name, key, headers (row 1, as read live), rowCount, columns
 * (the column map: which header holds name / company / phone / email /
 * city / province / country for this sheet).
 */
class Sheet {
  constructor(name, headers) {
    this.name = name || '';
    this.key = SHEET_KEYS[this.name] || String(this.name || '').toLowerCase().replace(/[^a-z0-9]+/g, '');
    this.headers = (headers || []).slice();
    this.rowCount = 0;
    this.columns = Sheet.columnMapFor(this.key, this.headers);
  }

  /** Column map for a sheet key, keeping only headers that exist live. */
  static columnMapFor(key, headers) {
    var byKey = {
      meta:      { name: 'full_name',     company: 'company_name',  phone: 'phone_number',  email: 'email',   city: 'city',  province: '',       country: '' },
      customer:  { name: 'Full Name',     company: 'Company Name',  phone: 'Phone Number',  email: 'Email',   city: 'City',  province: 'Province', country: 'Country' },
      canadian:  { name: 'business_name', company: 'business_name', phone: 'business_phone', email: 'email_1', city: 'city',  province: 'state',    country: 'country' },
      american:  { name: 'business_name', company: 'business_name', phone: 'business_phone', email: 'email_1', city: 'city',  province: 'state',    country: 'country' },
      tradeshow: { firstName: 'First name', lastName: 'Last name', name: '', company: '', phone: 'Phone', email: 'Email', city: '', province: '', country: '' },
      crm:       { name: 'Customer Name *', company: 'Company Name', phone: 'Phone*',      email: 'Email',   city: 'City',  province: 'Province/State', country: 'Country' }
    };
    var map = byKey[key] || { name: '', company: '', phone: '', email: '', city: '', province: '', country: '' };
    var out = {};
    Object.keys(map).forEach(function (k) {
      var h = map[k];
      out[k] = (h && headers.indexOf(h) >= 0) ? h : '';
    });
    return out;
  }

  /** 0-based column index of a header, or -1. */
  colIndex(header) { return header ? this.headers.indexOf(header) : -1; }
}

/**
 * Lead — one client record.
 * Fields: id (sourceSheet + ':' + sourceRow), sourceSheet, sourceRow,
 * name, company, phone, email, city, province, country, leadSource,
 * occupation, intent, crmStatus, notes, followUp, followUpDateTime,
 * newStatus, infoSent, plus:
 *   record   — the full CRM-header-keyed record (FIELD MAP mapping);
 *   extra    — source-specific raw fields, keyed by source header;
 *   pastNotes— compiled past-notes text, oldest first (CRM rows only);
 *   fingerprint — hash of the record at load time (dirty check).
 */
class Lead {
  constructor(data) {
    data = data || {};
    this.id = data.id || '';
    this.sourceSheet = data.sourceSheet || '';
    this.sourceRow = data.sourceRow || 0;
    this.name = data.name || '';
    this.company = data.company || '';
    this.phone = data.phone || '';
    this.email = data.email || '';
    this.city = data.city || '';
    this.province = data.province || '';
    this.country = data.country || '';
    this.leadSource = data.leadSource || '';
    this.occupation = data.occupation || '';
    this.intent = data.intent || '';
    this.crmStatus = data.crmStatus || '';
    this.notes = data.notes || '';
    this.followUp = data.followUp || '';
    this.followUpDateTime = data.followUpDateTime || '';
    this.newStatus = data.newStatus || '';
    this.infoSent = data.infoSent || '';
    this.record = data.record || {};
    this.extra = data.extra || {};
    this.pastNotes = data.pastNotes || '';
    this.fingerprint = data.fingerprint || '';
  }

  /**
   * Build a Lead from a raw sheet row.
   * @param {Sheet} sheet  the source-sheet descriptor (live headers).
   * @param {number} rowNum  the 1-based sheet row number.
   * @param {Array} values  the raw row values, aligned to sheet.headers.
   * @param {Array} fieldMapGrid  FIELD MAP grid (rows 3+ as [source, master] per sheet column).
   * @param {Array} crmHeaders  the CRM header row (row 1).
   * @param {string} [spreadsheetId] optional workbook ID, for the Setup brand read.
   * @returns {Lead}
   */
  static fromSheetRow(sheet, rowNum, values, fieldMapGrid, crmHeaders, spreadsheetId) {
    var raw = _libRowObject_(sheet.headers, values);
    var record = {};
    if (sheet.key === 'crm') {
      // A CRM row IS the record: identity mapping by header.
      record = _libRowObject_(crmHeaders, values);
    } else {
      record = _libMapRowToRecord_(values, sheet.headers, sheet.name, fieldMapGrid, crmHeaders, spreadsheetId);
    }
    var lead = new Lead({
      id: sheet.name + ':' + rowNum,
      sourceSheet: sheet.name,
      sourceRow: rowNum,
      record: record,
      extra: raw,
      leadSource: record['Lead Source'] || ROUTE_LEAD_SOURCE[sheet.name] || '',
      occupation: record['Occupation'] || '',
      intent: record['Lead Intent'] || '',
      newStatus: record['New Status'] || '',
      infoSent: record['Info to be sent'] || '',
      followUp: record['Follow-up'] || '',
      followUpDateTime: record['Follow-up date/time'] || ''
    });
    // Display fields through the Sheet's column map — never hard-coded letters.
    var c = sheet.columns;
    var get = function (header) {
      var i = sheet.colIndex(header);
      return i >= 0 ? String(values[i] == null ? '' : values[i]).trim() : '';
    };
    if (sheet.key === 'tradeshow') {
      var fn = _libCapitaliseName_(get(c.firstName));
      var ln = _libCapitaliseName_(get(c.lastName));
      lead.name = [fn, ln].filter(function (p) { return p !== ''; }).join(' ');
      lead.company = get('Intent');
    } else {
      lead.name = _libCapitaliseName_(get(c.name));
      lead.company = get(c.company);
    }
    lead.phone = _libCleansePhone_(get(c.phone));
    lead.email = get(c.email);
    lead.city = get(c.city);
    lead.province = get(c.province);
    lead.country = get(c.country);
    // The mapped record is the authority for name/company when present
    // (e.g. the full-name join and the BT capitalisation in the mapper).
    if (record['Customer Name *']) lead.name = String(record['Customer Name *']);
    if (record['Company Name']) lead.company = String(record['Company Name']);
    if (record['Phone*']) lead.phone = _libCleansePhone_(String(record['Phone*']));
    if (record['Email']) lead.email = String(record['Email']);
    if (record['City']) lead.city = String(record['City']);
    if (record['Province/State']) lead.province = String(record['Province/State']);
    if (record['Country']) lead.country = String(record['Country']);
    if (sheet.key === 'crm') {
      lead.crmStatus = '';
      lead.pastNotes = _libCompilePastNotes_(record);
    } else {
      lead.crmStatus = get('CRM Status');
    }
    lead.fingerprint = _libFingerprint_(record);
    return lead;
  }

  /**
   * Map this Lead onto the 79 CRM columns (same placement as the
   * dashboard save). Outcome fields passed in override the record.
   * Notes are NOT placed here — they go into the first empty Notes*
   * slot by position (see _libWriteNoteSlot_).
   * @param {Array} crmHeaders  the CRM header row (row 1).
   * @param {Object} overrides  optional {crmHeader: value} overlays.
   * @returns {Array}  values aligned to crmHeaders.
   */
  toCRMRow(crmHeaders, overrides) {
    overrides = overrides || {};
    var out = [];
    for (var i = 0; i < crmHeaders.length; i++) {
      var h = crmHeaders[i];
      var v = '';
      if (Object.prototype.hasOwnProperty.call(overrides, h)) {
        v = overrides[h];
      } else if (Object.prototype.hasOwnProperty.call(this.record, h)) {
        v = this.record[h];
      }
      out.push(v == null ? '' : v);
    }
    return out;
  }
}

/* ==========================================================================
   PUBLIC FUNCTIONS — called by the thin container / sidebar wrappers.
   ========================================================================== */

/**
 * The lead sources the app can draw from: the five lead sheets plus the
 * CRM itself (for callbacks). Row counts are metadata only (getLastRow),
 * not data reads.
 * @returns {Array} [{name, key, kind, rows}]
 * @param {string} [spreadsheetId] optional workbook ID — the caller's workbook; falls back to the deployment constant.
 */
function listSources(spreadsheetId) {
  var ss = _libSpreadsheet_(spreadsheetId);
  var out = [];
  LEAD_SOURCE_SHEETS.concat([CRM_SHEET]).forEach(function (name) {
    var sh = ss.getSheetByName(name);
    if (!sh) return;
    out.push({
      name: name,
      key: SHEET_KEYS[name],
      kind: name === CRM_SHEET ? 'callbacks' : 'leads',
      rows: Math.max(0, sh.getLastRow() - 1)
    });
  });
  return out;
}

/**
 * Read one source sheet ONCE (one getValues) and return its unstamped
 * leads as Lead objects. The client keeps the returned array in memory
 * and reuses it — no re-read when ticking boxes or opening staging.
 * @param {string} sourceSheet  tab name, e.g. 'Meta Leads' or 'CRM'.
 * @param {string} [spreadsheetId] optional workbook ID (falls back to the deployment constant).
 * @returns {Object} {source, leads, stamped, total}
 */
function getLeads(sourceSheet, spreadsheetId) {
  var ss = _libSpreadsheet_(spreadsheetId);
  var sh = ss.getSheetByName(sourceSheet);
  if (!sh) throw new Error('No sheet named "' + sourceSheet + '".');
  var lastRow = sh.getLastRow();
  var lastCol = sh.getLastColumn();
  if (lastRow < 2) return { source: sourceSheet, leads: [], stamped: 0, total: 0 };
  var values = _libWithRetry_(function () {
    return sh.getRange(1, 1, lastRow, lastCol).getValues();
  }, 'getLeads read ' + sourceSheet);
  var headers = values[0].map(function (h) { return String(h == null ? '' : h).trim(); });
  var sheet = new Sheet(sourceSheet, headers);
  sheet.rowCount = lastRow - 1;
  var fieldMap = _libFieldMapGrid_(spreadsheetId);
  var crmHeaders = _libCrmHeaders_(spreadsheetId);
  var leads = [];
  var stamped = 0;
  for (var r = 1; r < values.length; r++) {
    var row = values[r];
    var lead = Lead.fromSheetRow(sheet, r + 1, row, fieldMap, crmHeaders, spreadsheetId);
    if (sheet.key === 'crm') {
      // Callbacks: keep rows that name a client.
      if (!lead.name && !lead.email) continue;
    } else {
      if (lead.crmStatus === CRM_STATUS_SENT) { stamped++; continue; }
      if (!lead.name && !lead.email && !lead.company) continue;
    }
    leads.push(lead);
  }
  return { source: sourceSheet, leads: leads, stamped: stamped, total: leads.length };
}

/**
 * Append the selected leads to the Staging tab.
 * Sends only [{sourceSheet, sourceRow}] pairs — never whole lead rows.
 * Dedupes against (a) the pairs already staged and unworked and (b)
 * duplicates inside the request itself. Reads each source sheet ONCE
 * (one getValues per sheet, batched by sheet).
 * @param {Array} items  [{sourceSheet, sourceRow}, ...]
 * @param {string} [spreadsheetId] optional workbook ID (falls back to the deployment constant).
 * @returns {Object} {added, skipped, addedRows}
 */
function stageLeads(items, spreadsheetId) {
  items = items || [];
  if (items.length === 0) return { added: 0, skipped: 0, addedRows: [] };
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var ss = _libSpreadsheet_(spreadsheetId);
    var staging = _libStagingSheet_(ss);
    var staged = _libReadStaging_(staging);
    var seen = {};
    staged.rows.forEach(function (row) {
      if (!row.worked && !row.removed) seen[row.sourceSheet + ':' + row.sourceRow] = true;
    });
    var wanted = _libDedupeStagingItems_(items);
    var fresh = wanted.filter(function (it) { return !seen[it.sourceSheet + ':' + it.sourceRow]; });
    if (fresh.length === 0) return { added: 0, skipped: wanted.length, addedRows: [] };
    // Group by sheet so each source sheet is read exactly once.
    var bySheet = {};
    fresh.forEach(function (it) {
      (bySheet[it.sourceSheet] = bySheet[it.sourceSheet] || []).push(it.sourceRow);
    });
    var fieldMap = _libFieldMapGrid_(spreadsheetId);
    var crmHeaders = _libCrmHeaders_(spreadsheetId);
    var rowsToAppend = [];
    var addedRows = [];
    var now = _libFormatDateTime_(new Date());
    Object.keys(bySheet).forEach(function (sheetName) {
      var sh = ss.getSheetByName(sheetName);
      if (!sh) return;
      var lastRow = sh.getLastRow();
      var lastCol = sh.getLastColumn();
      if (lastRow < 2) return;
      var values = _libWithRetry_(function () {
        return sh.getRange(1, 1, lastRow, lastCol).getValues();
      }, 'stageLeads read ' + sheetName);
      var headers = values[0].map(function (h) { return String(h == null ? '' : h).trim(); });
      var sheet = new Sheet(sheetName, headers);
      bySheet[sheetName].forEach(function (rowNum) {
        if (rowNum < 2 || rowNum > values.length) return;
        var lead = Lead.fromSheetRow(sheet, rowNum, values[rowNum - 1], fieldMap, crmHeaders, spreadsheetId);
        rowsToAppend.push([sheetName, rowNum, lead.name, lead.company, lead.phone, lead.email, lead.city, now, '', '']);
        addedRows.push(rowNum);
      });
    });
    if (rowsToAppend.length === 0) return { added: 0, skipped: wanted.length, addedRows: [] };
    var startRow = staging.getLastRow() + 1;
    _libWithRetry_(function () {
      staging.getRange(startRow, 1, rowsToAppend.length, STAGING_HEADERS.length).setValues(rowsToAppend);
    }, 'stageLeads append');
    return { added: rowsToAppend.length, skipped: wanted.length - rowsToAppend.length, addedRows: addedRows };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Remove one staged lead from the queue. Marks the Staging row
 * 'Removed' instead of deleting it, so the rows below never shift
 * and old callback links (?client=N) keep pointing at the right
 * client. The source lead is untouched, and a removed lead can be
 * staged again later.
 * @param {number} stagingRow  the 1-based Staging tab row number.
 * @param {string} [spreadsheetId] optional workbook ID.
 * @returns {Object} {ok, stagingRow, name} — or {ok:false, message}
 *   when the row was already worked and saved.
 */
function removeStaged(stagingRow, spreadsheetId) {
  stagingRow = Number(stagingRow);
  if (!stagingRow || stagingRow < 2) throw new Error('No staged row to remove — the link did not name a staging row.');
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var ss = _libSpreadsheet_(spreadsheetId);
    var staging = _libStagingSheet_(ss);
    var sRow = _libWithRetry_(function () {
      return staging.getRange(stagingRow, 1, 1, STAGING_HEADERS.length).getValues()[0];
    }, 'removeStaged read');
    if (!String(sRow[0] || '') || !Number(sRow[1] || 0)) throw new Error('Staging row ' + stagingRow + ' has no source pointer.');
    if (String(sRow[8] || '').toLowerCase() === 'true' || String(sRow[8] || '').toLowerCase() === 'worked') {
      return { ok: false, message: 'That lead was already worked and saved — its record stays.' };
    }
    if (String(sRow[8] || '').toLowerCase() === 'removed') return { ok: true, already: true, stagingRow: stagingRow };
    _libWithRetry_(function () {
      staging.getRange(stagingRow, 9, 1, 1).setValue('Removed');
    }, 'removeStaged write');
    return { ok: true, stagingRow: stagingRow, name: String(sRow[2] || '') };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Clear the whole staging queue. Marks every unworked, unremoved
 * row 'Removed'; worked rows stay as history.
 * @param {string} [spreadsheetId] optional workbook ID.
 * @returns {Object} {ok, removed}
 */
function clearStaging(spreadsheetId) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var ss = _libSpreadsheet_(spreadsheetId);
    var staging = _libStagingSheet_(ss);
    var staged = _libReadStaging_(staging);
    var targets = staged.rows.filter(function (r) { return !r.worked && !r.removed; });
    targets.forEach(function (r) {
      _libWithRetry_(function () {
        staging.getRange(r.stagingRow, 9, 1, 1).setValue('Removed');
      }, 'clearStaging write row ' + r.stagingRow);
    });
    return { ok: true, removed: targets.length };
  } finally {
    lock.releaseLock();
  }
}

/**
 * The staging list: unworked rows first (the working queue), then the
 * count of worked rows. One getValues on the Staging tab.
 * @returns {Object} {staged: [...], workedCount}
 * @param {string} [spreadsheetId] optional workbook ID (falls back to the deployment constant).
 */
function getStaging(spreadsheetId) {
  var ss = _libSpreadsheet_(spreadsheetId);
  var staging = _libStagingSheet_(ss);
  var staged = _libReadStaging_(staging);
  return { staged: staged.rows.filter(function (r) { return !r.worked && !r.removed; }), workedCount: staged.rows.filter(function (r) { return r.worked; }).length };
}

/**
 * Load one staged client for the call screen. The library rebuilds the
 * Lead from the Staging tab pointer — a single targeted row read of the
 * source sheet, never a full sheet re-read, and never the whole dataset.
 * @param {number} stagingRow  the 1-based Staging tab row number.
 * @param {string} [spreadsheetId] optional workbook ID (falls back to the deployment constant).
 * @returns {Lead} the staged client (plain object over google.script.run).
 */
function getStagedClient(stagingRow, spreadsheetId) {
  var ss = _libSpreadsheet_(spreadsheetId);
  var staging = _libStagingSheet_(ss);
  var sRow = _libWithRetry_(function () {
    return staging.getRange(stagingRow, 1, 1, STAGING_HEADERS.length).getValues()[0];
  }, 'getStagedClient staging read');
  if (String(sRow[8] || '').toLowerCase() === 'removed') throw new Error('This lead was removed from the staging list.');
  var sourceSheet = String(sRow[0] || '');
  var sourceRow = Number(sRow[1] || 0);
  if (!sourceSheet || !sourceRow) throw new Error('Staging row ' + stagingRow + ' has no source pointer.');
  var sh = ss.getSheetByName(sourceSheet);
  if (!sh) throw new Error('Source sheet "' + sourceSheet + '" not found.');
  var values = _libWithRetry_(function () {
    return sh.getRange(sourceRow, 1, 1, sh.getLastColumn()).getValues()[0];
  }, 'getStagedClient source read');
  var headers = _libWithRetry_(function () {
    return sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  }, 'getStagedClient header read').map(function (h) { return String(h == null ? '' : h).trim(); });
  var sheet = new Sheet(sourceSheet, headers);
  var lead = Lead.fromSheetRow(sheet, sourceRow, values, _libFieldMapGrid_(spreadsheetId), _libCrmHeaders_(spreadsheetId), spreadsheetId);
  lead.stagingRow = stagingRow;
  lead.stagedAt = String(sRow[7] || '');
  return lead;
}

/**
 * The call-form spec: field groups (CRM-header keys, so the client never
 * hard-codes field names) plus the live option lists from Setup.
 * @returns {Object} {version, groups, newStatusOptions, infoOptions, followUpOptions, followUpDurations, checkboxFields, statusOptions}
 * @param {string} [spreadsheetId] optional workbook ID (falls back to the deployment constant).
 */
function getFormSpec(spreadsheetId) {
  var lists = _libSetupLists_(spreadsheetId);
  var groups = [
    { title: 'Contact', fields: [
      { key: 'Customer Name *', label: 'Full name', type: 'text' },
      { key: 'Company Name', label: 'Company', type: 'text' },
      { key: 'Phone*', label: 'Phone', type: 'tel' },
      { key: 'Email', label: 'Email', type: 'email' },
      { key: 'Occupation', label: 'Position', type: 'text' },
      { key: 'Lead Intent', label: 'Intent', type: 'text' },
      { key: 'Lead Source', label: 'Lead source', type: 'text' }
    ]},
    { title: 'This call', fields: [
      { key: '__callDateTime', label: 'Call time', type: 'datetime' },
      { key: '__notes', label: 'Call notes', type: 'textarea' },
      { key: 'Follow-up', label: 'Follow-up', type: 'select', options: lists.followUpOptions },
      { key: 'Follow-up date/time', label: 'Follow-up date / time', type: 'datetime' },
      { key: 'Info to be sent', label: 'Info to be sent', type: 'select', options: lists.infoOptions },
      { key: 'New Status', label: 'New status', type: 'select', options: lists.newStatusOptions }
    ]},
    { title: 'Address', fields: [
      { key: 'City', label: 'City', type: 'text' },
      { key: 'Province/State', label: 'Province / State', type: 'text' },
      { key: 'Street Address', label: 'Street address', type: 'text' },
      { key: 'Postal/Zip', label: 'Postal / Zip', type: 'text' },
      { key: 'Country', label: 'Country', type: 'text' },
      { key: 'City/Province', label: 'City / Province', type: 'text' }
    ]},
    { title: 'Details', fields: [
      { key: 'Mobile Number', label: 'Mobile', type: 'tel' },
      { key: 'Brand', label: 'Brand', type: 'text' },
      { key: 'First Name', label: 'First name', type: 'text' },
      { key: 'Last Name', label: 'Last name', type: 'text' },
      { key: 'Business Type', label: 'Business type', type: 'text' }
    ]},
    { title: 'Interests', fields: lists.checkboxFields.map(function (h) {
      return { key: h, label: h, type: 'checkbox' };
    })},
    { title: 'More', fields: [
      'facebook', 'twitter', 'instagram', 'youtube', 'linkedin', 'Assigned Rep',
      'full_address', 'google_place_url', 'business_website', 'email_2',
      'borough', 'timezone', 'website_built_with', 'website_title',
      'website_desc', 'source_file', 'Lead Status', 'contact_page',
      'Missing info', 'latitude', 'longitude', 'review_url', 'total_reviews',
      'average_rating', 'reviews_per_score', 'reviews_per_score_1',
      'reviews_per_score_2', 'reviews_per_score_3', 'reviews_per_score_4',
      'reviews_per_score_5', 'google_id'
    ].map(function (h) { return { key: h, label: h, type: 'text' }; }).concat([
      { key: 'Routing Direction', label: 'Routing', type: 'readonly' }
    ])}
  ];
  return {
    version: MS_CRM_LIB_VERSION,
    groups: groups,
    newStatusOptions: lists.newStatusOptions,
    infoOptions: lists.infoOptions,
    followUpOptions: lists.followUpOptions,
    followUpDurations: lists.followUpDurations,
    checkboxFields: lists.checkboxFields,
    statusOptions: lists.statusOptions
  };
}

/**
 * Save one staged lead to the CRM — the surgical single-row write.
 * Only the ONE changed record travels here (fields / notes / follow-up /
 * status for this staged lead); the whole dataset is never sent back.
 * Steps, under a script lock:
 *   1. Rebuild the Lead from the Staging tab pointer.
 *   2. Fingerprint check: warn if the CRM record changed since load.
 *   3. Overlay the client-sent fields; capitalise names (engine BT).
 *   4. Find the CRM row by identity (email, then name) or append a new
 *      row ('Just Arrived', next Customer Number).
 *   5. Write ONLY the cells that actually changed (dirty fingerprint).
 *   6. Notes into the FIRST empty Notes* slot, with the call date —
 *      never overwriting; if all five slots are full the note is kept
 *      out and reported, not dropped silently.
 *   7. Stamp the source lead-sheet row 'already sent to CRM'.
 *   8. Mark the staging row Worked + CRM Row.
 *   9. Create the follow-up (calendar event + task) carrying the
 *      callback deep link, guard IDs into CRM cols 78/79.
 * @param {number} stagingRow  the 1-based Staging tab row number.
 * @param {Object} outcome  {fields, notes, callDateTime, fingerprint}
 *   fields: CRM-header-keyed edited values (incl. Follow-up,
 *   Follow-up date/time, New Status, Info to be sent).
 * @param {string} webAppUrl  the deployed web app base URL ('' when the
 *   caller has none — the stored URL set by setWebAppUrl() is used).
 * @param {string} [spreadsheetId] optional workbook ID (falls back to the deployment constant).
 * @returns {Object} {ok, crmRow, changedCells, noteStatus, reminders, warnings, message}
 */
function saveStagedToCRM(stagingRow, outcome, webAppUrl, spreadsheetId) {
  outcome = outcome || {};
  var fields = outcome.fields || {};
  var warnings = [];
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var ss = _libSpreadsheet_(spreadsheetId);
    var staging = _libStagingSheet_(ss);
    var sRow = _libWithRetry_(function () {
      return staging.getRange(stagingRow, 1, 1, STAGING_HEADERS.length).getValues()[0];
    }, 'save staging read');
    if (String(sRow[8] || '').toLowerCase() === 'true' || String(sRow[8] || '').toLowerCase() === 'worked') {
      return { ok: false, message: 'This staged lead was already worked (staging row ' + stagingRow + '). Nothing written.' };
    }
    if (String(sRow[8] || '').toLowerCase() === 'removed') {
      return { ok: false, message: 'This staged lead was removed from the list (staging row ' + stagingRow + '). Nothing written.' };
    }
    var sourceSheet = String(sRow[0] || '');
    var sourceRow = Number(sRow[1] || 0);
    if (!sourceSheet || !sourceRow) return { ok: false, message: 'Staging row ' + stagingRow + ' has no source pointer.' };
    var crmSheet = ss.getSheetByName(CRM_SHEET);
    var crmHeaders = _libCrmHeaders_(spreadsheetId);
    var crmHeaderMap = _libHeadersToMap_(crmHeaders);

    // 1. Rebuild the Lead from the pointer (single targeted row read).
    var lead = getStagedClient(stagingRow, spreadsheetId);

    // 2. Fingerprint check (idempotency): warn if the record moved since load.
    if (outcome.fingerprint && outcome.fingerprint !== lead.fingerprint) {
      warnings.push('The CRM record changed since you loaded it — your edits were applied on top of the latest values.');
    }

    // 3. Overlay the client-sent fields (CRM headers only).
    var record = {};
    Object.keys(lead.record).forEach(function (k) { record[k] = lead.record[k]; });
    Object.keys(fields).forEach(function (k) {
      if (crmHeaderMap.hasOwnProperty(k)) record[k] = fields[k];
    });
    ['Customer Name *', 'First Name', 'Last Name'].forEach(function (k) {
      if (record[k]) record[k] = _libCapitaliseName_(String(record[k]).trim());
    });
    // Follow-up resolution: a named option resolves through Setup
    // durations; 'Custom date/time' uses the supplied date/time.
    var followUpLabel = String(record['Follow-up'] || '');
    var followUpDateTime = String(record['Follow-up date/time'] || '');
    var resolved = _libResolveFollowUp_(followUpLabel, followUpDateTime, _libSetupLists_(spreadsheetId), spreadsheetId);
    record['Follow-up'] = followUpLabel;
    record['Follow-up date/time'] = resolved;
    if (!record['Lead Source']) record['Lead Source'] = ROUTE_LEAD_SOURCE[sourceSheet] || sourceSheet;
    if (!record['Brand']) record['Brand'] = _libGetSetupBrand_(spreadsheetId);
    var lead2 = new Lead({ sourceSheet: sourceSheet, sourceRow: sourceRow, record: record });
    lead2.name = record['Customer Name *'] || lead.name;
    lead2.email = record['Email'] || lead.email;

    // 4. Find the CRM row by identity, or append.
    var targetRow = null;
    var isNew = false;
    if (sourceSheet === CRM_SHEET) {
      targetRow = sourceRow;
    } else {
      targetRow = _libFindCrmRowByIdentity_(crmSheet, crmHeaders, record);
      if (!targetRow) {
        targetRow = _libNextFreeCrmRow_(crmSheet, crmHeaders);
        isNew = true;
      }
    }
    if (isNew) {
      record['Routing Direction'] = 'Just Arrived';
      record['Customer Number'] = _libNextCustomerNumber_(crmSheet, crmHeaders);
    }
    var newRow = lead2.toCRMRow(crmHeaders);

    // 5. Dirty write: only cells that actually changed.
    var oldRow = null;
    var lastCol = crmHeaders.length;
    if (!isNew) {
      oldRow = _libWithRetry_(function () {
        return crmSheet.getRange(targetRow, 1, 1, lastCol).getValues()[0];
      }, 'save CRM read');
    }
    var changedCells = _libWriteChangedCells_(crmSheet, targetRow, oldRow, newRow);
    if (changedCells === 0 && !isNew && !outcome.notes) {
      // Nothing changed and nothing to note — idempotent no-op.
      return { ok: true, crmRow: targetRow, changedCells: 0, noteStatus: 'no note', reminders: null, warnings: warnings, message: 'Nothing changed — nothing written.' };
    }

    // 6. Notes into the first empty slot, with the call date.
    var noteStatus = 'no note';
    if (String(outcome.notes || '').trim() !== '') {
      var callDate = String(outcome.callDateTime || '').trim() || _libFormatDateTime_(new Date());
      noteStatus = _libWriteNoteSlot_(crmSheet, targetRow, crmHeaders, callDate, String(outcome.notes).trim());
      if (noteStatus === 'slots full') warnings.push('All five Notes slots are full — the call note was NOT written anywhere. It is in the result below; copy it into the CRM by hand.');
    }

    // 7. Stamp the source lead-sheet row (lead sheets only, not CRM).
    if (sourceSheet !== CRM_SHEET) {
      var srcSheet = ss.getSheetByName(sourceSheet);
      if (srcSheet) {
        _libWithRetry_(function () {
          srcSheet.getRange(sourceRow, 2, 1, 1).setValue(CRM_STATUS_SENT);
        }, 'save stamp');
      }
    }

    // 8. Mark the staging row Worked + CRM Row (adjacent cells, one write).
    _libWithRetry_(function () {
      staging.getRange(stagingRow, 9, 1, 2).setValues([[true, targetRow]]);
    }, 'save staging mark');

    // 9. Follow-up: calendar event + task carrying the callback deep link.
    var reminders = null;
    if (resolved) {
      reminders = createFollowUp(targetRow, record, webAppUrl, stagingRow, spreadsheetId);
    }
    return {
      ok: true,
      crmRow: targetRow,
      changedCells: changedCells,
      noteStatus: noteStatus,
      reminders: reminders,
      warnings: warnings,
      message: isNew ? 'Saved as a new CRM row ' + targetRow + '.' : 'Saved to CRM row ' + targetRow + '.'
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Create the follow-up reminder for a saved CRM row: a calendar event
 * lasting the ticked call length from the Setup call-length table
 * (30-minute popup) AND a Google Task, with the IDs stored in CRM
 * cols 78/79 so nothing double-books. The event description carries
 * the callback deep link (web app URL + ?client=<staging row>).
 * @param {number} crmRow  the CRM row number.
 * @param {Object} record  the CRM-header-keyed record.
 * @param {string} webAppUrl  the deployed web app base URL (may be '').
 * @param {number} stagingRow  the Staging tab row (for the deep link).
 * @param {string} [spreadsheetId] optional workbook ID (falls back to the deployment constant).
 * @returns {Object} {ok, eventId, taskId, link, reason}
 */
function createFollowUp(crmRow, record, webAppUrl, stagingRow, spreadsheetId) {
  var dt = _libFollowUpDateTimeToDate_(record['Follow-up date/time']);
  if (!dt) return { ok: false, eventId: '', taskId: '', link: '', reason: 'Follow-up date/time could not be parsed.' };
  var link = buildCallbackLink(webAppUrl, stagingRow);
  var name = String(record['Customer Name *'] || '');
  var company = String(record['Company Name'] || '');
  var phone = String(record['Phone*'] || '');
  var email = String(record['Email'] || '');
  var title = 'Callback — ' + name + (company ? ' (' + company + ')' : '');
  var desc = 'Callback for ' + name + (company ? ' — ' + company : '') + '\n'
    + 'Phone: ' + phone + '\nEmail: ' + email + '\n'
    + (link ? 'Open in the calling app: ' + link + '\n' : '')
    + 'Follow-up: ' + String(record['Follow-up'] || '');
  var callMinutes = CALL_LENGTH_DEFAULT_MINUTES;
  try { callMinutes = _libReadCallLength_(spreadsheetId) || CALL_LENGTH_DEFAULT_MINUTES; } catch (_) {}
  var end = new Date(dt.getTime() + callMinutes * 60 * 1000);
  var eventId = '';
  var taskId = '';
  try {
    var cal = CalendarApp.getDefaultCalendar();
    var ev = cal.createEvent(title, dt, end, { description: desc });
    ev.addPopupReminder(30);
    eventId = ev.getId();
  } catch (err) {
    return { ok: false, eventId: '', taskId: '', link: link, reason: 'Calendar event failed: ' + err.message };
  }
  try {
    if (typeof Tasks !== 'undefined' && Tasks && Tasks.Tasks) {
      var task = Tasks.Tasks.insert({
        title: title,
        notes: 'Phone: ' + phone + '\nEmail: ' + email + (link ? '\nOpen in the calling app: ' + link : ''),
        due: dt.toISOString()
      }, '@default');
      taskId = task.id || '';
    }
  } catch (err) {
    // The calendar event already exists; the task is a bonus, not a blocker.
  }
  // Guard IDs into CRM cols 78/79 (append the headers first if missing).
  try {
    var crmSheet = _libSpreadsheet_(spreadsheetId).getSheetByName(CRM_SHEET);
    _libEnsureFollowUpIdColumns_(crmSheet);
    if (eventId) _libWithRetry_(function () { crmSheet.getRange(crmRow, CALENDAR_EVENT_ID_COL, 1, 1).setValue(eventId); }, 'follow-up event id');
    if (taskId) _libWithRetry_(function () { crmSheet.getRange(crmRow, TASK_ID_COL, 1, 1).setValue(taskId); }, 'follow-up task id');
  } catch (err) {
    // Guard IDs are bookkeeping; the reminder itself already exists.
  }
  return { ok: true, eventId: eventId, taskId: taskId, link: link, reason: '' };
}

/**
 * The callback deep link: web app URL + ?client=<staging row>.
 * Opening it lands the app straight on that client.
 * @param {string} baseUrl  the deployed web app URL (or '' to use the stored one).
 * @param {number} stagingRow  the Staging tab row number.
 * @returns {string} the deep link, or '' when no base URL is known yet.
 */
function buildCallbackLink(baseUrl, stagingRow) {
  var base = String(baseUrl || '') || getWebAppUrl();
  if (!base) return '';
  return base + '?client=' + encodeURIComponent(String(stagingRow));
}

/** Store the deployed web app URL (once, after deploy) for the sidebar's links. */
function setWebAppUrl(url) {
  PropertiesService.getScriptProperties().setProperty('WEBAPP_URL', String(url || ''));
  return getWebAppUrl();
}

/** The stored deployed web app URL ('' until setWebAppUrl runs). */
function getWebAppUrl() {
  try { return PropertiesService.getScriptProperties().getProperty('WEBAPP_URL') || ''; } catch (_) { return ''; }
}

/* ==========================================================================
   PRIVATE HELPERS — pure logic where possible (harness-testable), with the
   Apps Script service calls kept in the thin wrappers below them.
   Per-execution caches only; lead data is never cached across executions.
   ========================================================================== */

// Per-execution caches, keyed by workbook ID (one entry per workbook a
// caller works with in this execution). Lead data is never cached.
var _LIB_FIELDMAP_CACHE_ = {};
var _LIB_CRM_HEADERS_CACHE_ = {};
var _LIB_SETUP_LISTS_CACHE_ = {};

/** The workbook ID for a call: the caller's ID when given, else the fallback constant. */
function _libResolveSpreadsheetId_(spreadsheetId) {
  return String(spreadsheetId || '') || WEBAPP_SPREADSHEET_ID;
}

/**
 * Open the workbook this call works on. The caller (a client project)
 * may pass its own workbook ID; when it does not, the fallback
 * WEBAPP_SPREADSHEET_ID constant is used. Callers that pass nothing
 * keep working exactly as before.
 */
function _libSpreadsheet_(spreadsheetId) {
  var id = _libResolveSpreadsheetId_(spreadsheetId);
  return SpreadsheetApp.openById(id);
}

/**
 * expBackoff-style retry wrapper around sheet/store calls (Fiddler
 * pattern). Retries a failing call up to 3 times with exponential
 * backoff; rethrows the last error, labelled.
 */
function _libWithRetry_(fn, label) {
  var lastErr = null;
  for (var attempt = 0; attempt < 3; attempt++) {
    try {
      return fn();
    } catch (err) {
      lastErr = err;
      if (attempt < 2) Utilities.sleep(200 * Math.pow(2, attempt));
    }
  }
  throw new Error('[' + label + '] ' + (lastErr && lastErr.message ? lastErr.message : lastErr));
}

/** CRM header row (row 1), cached per execution, per workbook. */
function _libCrmHeaders_(spreadsheetId) {
  var id = _libResolveSpreadsheetId_(spreadsheetId);
  if (_LIB_CRM_HEADERS_CACHE_[id]) return _LIB_CRM_HEADERS_CACHE_[id];
  var values = _libWithRetry_(function () {
    return _libSpreadsheet_(id).getSheetByName(CRM_SHEET).getRange(1, 1, 1, 100).getValues()[0];
  }, 'CRM headers');
  var headers = [];
  values.forEach(function (h) { headers.push(String(h == null ? '' : h).trim()); });
  while (headers.length > 0 && headers[headers.length - 1] === '') headers.pop();
  _LIB_CRM_HEADERS_CACHE_[id] = headers;
  return headers;
}

/** {header: index} for a header array. */
function _libHeadersToMap_(headers) {
  var map = {};
  headers.forEach(function (h, i) { if (h && !map.hasOwnProperty(h)) map[h] = i; });
  return map;
}

/**
 * Build a header-keyed row object. Duplicate headers are renamed to
 * distinct keys (Notes*, Notes*_2, ... / Comments, Comments_2) and blank
 * headers become Column<N> — READ/MODEL LAYER ONLY. The write path
 * never uses these keys; FIELD MAP writes Notes by POSITION.
 */
function _libRowObject_(headers, values) {
  var obj = {};
  var seen = {};
  headers.forEach(function (h, i) {
    var key = String(h == null ? '' : h).trim();
    if (key === '') key = 'Column' + (i + 1);
    if (seen.hasOwnProperty(key)) {
      seen[key]++;
      key = key + '_' + seen[key];
    } else {
      seen[key] = 1;
    }
    obj[key] = values[i] == null ? '' : values[i];
  });
  return obj;
}

/**
 * FIELD MAP grid, cached per execution, per workbook. Returns {bySheet: {sheetName: [
 * {source, master}, ...] in FIELD MAP row order}, masterCol}.
 * Row 1 = sheet-name headers, row 2 = role labels (skipped), rows 3+ =
 * the mappings. The master column is found by its header text
 * ('CRM Field (Master)'), never by position.
 */
function _libFieldMapGrid_(spreadsheetId) {
  var id = _libResolveSpreadsheetId_(spreadsheetId);
  if (_LIB_FIELDMAP_CACHE_[id]) return _LIB_FIELDMAP_CACHE_[id];
  var sh = _libSpreadsheet_(id).getSheetByName(FIELD_MAP_SHEET);
  var values = _libWithRetry_(function () {
    return sh.getDataRange().getValues();
  }, 'FIELD MAP read');
  var headerRow = values[0].map(function (h) { return String(h == null ? '' : h).trim(); });
  var masterCol = headerRow.indexOf('CRM Field (Master)');
  if (masterCol < 0) throw new Error('FIELD MAP has no "CRM Field (Master)" column.');
  var bySheet = {};
  for (var c = 0; c < headerRow.length; c++) {
    if (c === masterCol) continue;
    var sheetName = headerRow[c];
    if (!sheetName) continue;
    var list = [];
    for (var r = 2; r < values.length; r++) {
      var source = String(values[r][c] == null ? '' : values[r][c]).trim();
      var master = String(values[r][masterCol] == null ? '' : values[r][masterCol]).trim();
      if (source && master) list.push({ source: source, master: master });
    }
    if (list.length > 0) bySheet[sheetName] = list;
  }
  _LIB_FIELDMAP_CACHE_[id] = { bySheet: bySheet, masterCol: masterCol };
  return _LIB_FIELDMAP_CACHE_[id];
}

/** Find the FIELD MAP list for a sheet name (case-insensitive; the tab's
 *  row-1 header for Trade Show reads 'Trade Show Leads'). */
function _libFieldMapForSheet_(grid, sheetName) {
  var want = String(sheetName || '').toLowerCase();
  var keys = Object.keys(grid.bySheet);
  for (var i = 0; i < keys.length; i++) {
    if (keys[i].toLowerCase() === want) return grid.bySheet[keys[i]];
  }
  return [];
}

/**
 * Map a lead-sheet row onto CRM fields through FIELD MAP — the engine's
 * _mapRowToMasterRecord semantics: a source header writes to ALL CRM
 * fields it claims, in FIELD MAP row order; per-CRM-field,
 * first-seen-wins for a later header. Then the BT extras: name
 * capitalisation, the full-name join, Brand, Lead Source, and the
 * trailing-country fill from full_address (fill-only-when-empty).
 * @param {string} [spreadsheetId] optional workbook ID, for the Setup brand read.
 */
function _libMapRowToRecord_(rowValues, sourceHeaders, sourceSheetName, fieldMapGrid, crmHeaders, spreadsheetId) {
  var crmMap = _libHeadersToMap_(crmHeaders);
  var record = {};
  var aliases = _libFieldMapForSheet_(fieldMapGrid, sourceSheetName);
  var bySource = {};
  aliases.forEach(function (a) {
    (bySource[a.source] = bySource[a.source] || []).push(a.master);
  });
  for (var j = 0; j < sourceHeaders.length; j++) {
    var header = sourceHeaders[j];
    var masters = bySource[header];
    if (!masters) continue;
    var v = rowValues[j] == null ? '' : rowValues[j];
    masters.forEach(function (m) {
      if (!crmMap.hasOwnProperty(m)) return; // not a CRM field
      if (record[m] === undefined || record[m] === '') record[m] = v;
    });
  }
  // Full-name join (engine behaviour): blank Customer Name * + First/Last
  // present -> join them. Never overwrites an existing full name.
  if (!record['Customer Name *'] && (record['First Name'] || record['Last Name'])) {
    record['Customer Name *'] = [_libCapitaliseName_(String(record['First Name'] || '').trim()),
      _libCapitaliseName_(String(record['Last Name'] || '').trim())]
      .filter(function (p) { return p !== ''; }).join(' ');
  }
  // BT capitalisation: first letter of each word, rest unchanged.
  ['Customer Name *', 'First Name', 'Last Name'].forEach(function (k) {
    if (record[k]) record[k] = _libCapitaliseName_(String(record[k]).trim());
  });
  if (!record['Lead Source']) record['Lead Source'] = ROUTE_LEAD_SOURCE[sourceSheetName] || sourceSheetName;
  if (!record['Brand']) record['Brand'] = _libGetSetupBrand_(spreadsheetId);
  // Address components from full_address — fill ONLY empty cells.
  if (record['full_address']) {
    var parts = _libSplitFullAddress_(String(record['full_address']));
    if (parts.street && !record['Street Address']) record['Street Address'] = parts.street;
    if (parts.city && !record['City']) record['City'] = parts.city;
    if (parts.province && !record['Province/State']) record['Province/State'] = parts.province;
    if (parts.postal && !record['Postal/Zip']) record['Postal/Zip'] = parts.postal;
    if (parts.country && !record['Country']) record['Country'] = parts.country;
  }
  if (record['Phone*']) record['Phone*'] = _libCleansePhone_(String(record['Phone*']));
  return record;
}

/** BT capitalisation: first letter of each word, rest of the word unchanged. */
function _libCapitaliseName_(value) {
  return String(value || '').split(/\s+/).map(function (w) {
    return w ? w.charAt(0).toUpperCase() + w.slice(1) : w;
  }).join(' ');
}

/** Phone cleanse — mirrors the engine's _cleansePhone exactly: digits
 *  only, nothing else removed or added. "(850) 699-5263" -> "8506995263";
 *  "p:+16474255152" -> "16474255152". */
function _libCleansePhone_(value) {
  if (value === null || value === undefined) return '';
  return String(value).replace(/\D/g, '');
}

/**
 * Split a full address into street / city / province / postal / country.
 * Mirrors the engine's _splitFullAddress exactly (same country and
 * province lists, same rules): Canadian postal codes and US ZIPs are
 * recognised; a trailing country is returned, never assigned to another
 * field; nothing unidentified is guessed into a field.
 */
function _libSplitFullAddress_(full) {
  var out = { street: '', city: '', province: '', postal: '', country: '' };
  var text = String(full || '').trim();
  if (!text) return out;
  function normWord(s) { return s.toLowerCase().replace(/\./g, ''); }
  function cutLast(hay, needle) {
    var i = hay.lastIndexOf(needle);
    return i < 0 ? hay : hay.slice(0, i) + ' ' + hay.slice(i + needle.length);
  }
  var ca = text.match(/[A-Za-z]\d[A-Za-z][ ]?\d[A-Za-z]\d/g);
  if (ca && ca.length > 0) {
    var raw = ca[ca.length - 1];
    var norm = raw.replace(/ /g, '').toUpperCase();
    out.postal = norm.slice(0, 3) + ' ' + norm.slice(3);
    text = cutLast(text, raw);
  } else {
    var tail = text.indexOf(',') >= 0 ? text.slice(text.lastIndexOf(',') + 1) : (/^\d/.test(text) ? '' : text);
    var zip = tail.match(/\b\d{5}(?:-\d{4})?\b/);
    if (zip) {
      out.postal = zip[0];
      text = cutLast(text, zip[0]);
    }
  }
  var segs = text.split(',').map(function (s) { return s.trim(); }).filter(function (s) { return s !== ''; });
  var COUNTRIES = ['canada', 'usa', 'us', 'united states', 'united states of america', 'america', 'mexico', 'united kingdom', 'uk', 'australia', 'new zealand'];
  while (segs.length > 0) {
    var last = segs[segs.length - 1];
    if (COUNTRIES.indexOf(normWord(last)) >= 0) {
      if (!out.country) out.country = _libCapitaliseName_(last);
      segs.pop(); continue;
    }
    var cWords = last.split(/\s+/);
    if (cWords.length > 1 && COUNTRIES.indexOf(normWord(cWords[cWords.length - 1])) >= 0) {
      if (!out.country) out.country = _libCapitaliseName_(cWords[cWords.length - 1]);
      cWords.pop();
      segs[segs.length - 1] = cWords.join(' ');
      continue;
    }
    break;
  }
  var PROVINCE_NAMES = ['newfoundland and labrador', 'prince edward island', 'british columbia', 'new brunswick', 'nova scotia', 'saskatchewan', 'manitoba', 'ontario', 'quebec', 'alberta', 'northwest territories', 'nunavut', 'yukon', 'alabama', 'alaska', 'arizona', 'arkansas', 'california', 'colorado', 'connecticut', 'delaware', 'florida', 'georgia', 'hawaii', 'idaho', 'illinois', 'indiana', 'iowa', 'kansas', 'kentucky', 'louisiana', 'maine', 'maryland', 'massachusetts', 'michigan', 'minnesota', 'mississippi', 'missouri', 'montana', 'nebraska', 'nevada', 'new hampshire', 'new jersey', 'new mexico', 'new york', 'north carolina', 'north dakota', 'ohio', 'oklahoma', 'oregon', 'pennsylvania', 'rhode island', 'south carolina', 'south dakota', 'tennessee', 'texas', 'utah', 'vermont', 'virginia', 'washington', 'west virginia', 'wisconsin', 'wyoming', 'district of columbia'];
  var PROVINCE_ABBR = ['on', 'qc', 'ns', 'nb', 'mb', 'bc', 'pe', 'sk', 'ab', 'nl', 'nt', 'nu', 'yt', 'al', 'ak', 'az', 'ar', 'ca', 'co', 'ct', 'de', 'fl', 'ga', 'hi', 'id', 'il', 'in', 'ia', 'ks', 'ky', 'la', 'me', 'md', 'ma', 'mi', 'mn', 'ms', 'mo', 'mt', 'ne', 'nv', 'nh', 'nj', 'nm', 'ny', 'nc', 'nd', 'oh', 'ok', 'or', 'pa', 'ri', 'sc', 'sd', 'tn', 'tx', 'ut', 'vt', 'va', 'wa', 'wv', 'wi', 'wy', 'dc'];
  if (segs.length > 0) {
    var seg = segs[segs.length - 1];
    var segWords = seg.split(/\s+/);
    var matched = false;
    for (var n = 3; n >= 1 && !matched; n--) {
      if (segWords.length >= n) {
        var cand = segWords.slice(segWords.length - n).join(' ');
        if (PROVINCE_NAMES.indexOf(normWord(cand)) >= 0) {
          out.province = cand;
          var rest = segWords.slice(0, segWords.length - n).join(' ');
          if (rest) segs[segs.length - 1] = rest; else segs.pop();
          matched = true;
        }
      }
    }
    if (!matched && segWords.length > 1) {
      var abbr = segWords[segWords.length - 1];
      if (abbr.length === 2 && PROVINCE_ABBR.indexOf(normWord(abbr)) >= 0) {
        out.province = abbr.toUpperCase();
        var rest2 = segWords.slice(0, segWords.length - 1).join(' ');
        if (rest2) segs[segs.length - 1] = rest2; else segs.pop();
      }
    } else if (!matched && segWords.length === 1) {
      if (segWords[0].length === 2 && PROVINCE_ABBR.indexOf(normWord(segWords[0])) >= 0) {
        out.province = segWords[0].toUpperCase();
        segs.pop();
      }
    }
  }
  if (segs.length >= 2) {
    out.city = segs[segs.length - 1];
    out.street = segs.slice(0, segs.length - 1).join(', ');
  } else if (segs.length === 1) {
    var only = segs[0];
    if (/^\d/.test(only) || /^po box/i.test(only)) out.street = only;
    else out.city = only;
  }
  return out;
}

/**
 * Brand name from the workbook's Setup sheet (Your details table,
 * labels col K, values col L). Brand-agnostic: there is NO hard-coded
 * brand fallback here — when Setup names no brand, the brand is blank
 * ('') and the app shows no brand rather than guessing one.
 */
function _libGetSetupBrand_(spreadsheetId) {
  try {
    var values = _libWithRetry_(function () {
      return _libSpreadsheet_(spreadsheetId).getSheetByName(SETUP_SHEET).getRange('K2:L17').getValues();
    }, 'Setup brand read');
    for (var i = 0; i < values.length; i++) {
      if (String(values[i][0] || '').trim() === 'USER_BRAND') return String(values[i][1] || '').trim();
    }
  } catch (_) {}
  return '';
}

/**
 * The live option lists from Setup (follow-up, new status, info to be
 * sent, status, checkbox fields) + follow-up durations from the column
 * right of 'Follow-up options'. Cached per execution, per workbook.
 */
function _libSetupLists_(spreadsheetId) {
  var id = _libResolveSpreadsheetId_(spreadsheetId);
  if (_LIB_SETUP_LISTS_CACHE_[id]) return _LIB_SETUP_LISTS_CACHE_[id];
  var sh = _libSpreadsheet_(id).getSheetByName(SETUP_SHEET);
  var headerRow = _libWithRetry_(function () {
    return sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  }, 'Setup headers').map(function (h) { return String(h == null ? '' : h).trim(); });
  var lastRow = sh.getLastRow();
  var readList = function (header) {
    var col = headerRow.indexOf(header);
    if (col < 0) return [];
    var vals = _libWithRetry_(function () {
      return sh.getRange(2, col + 1, lastRow - 1, 1).getValues();
    }, 'Setup list ' + header);
    var out = [];
    for (var i = 0; i < vals.length; i++) {
      var v = String(vals[i][0] == null ? '' : vals[i][0]).trim();
      if (v === '') break;
      out.push(v);
    }
    return out;
  };
  var followUpOptions = readList('Follow-up options');
  var durations = {};
  var durCol = headerRow.indexOf('Follow-up options');
  if (durCol >= 0) {
    var durVals = _libWithRetry_(function () {
      return sh.getRange(2, durCol + 2, lastRow - 1, 1).getValues();
    }, 'Setup durations');
    followUpOptions.forEach(function (label, i) {
      var ms = _libDurationCellToMs_(durVals[i] ? durVals[i][0] : '');
      if (ms) durations[label] = ms;
    });
  }
  var lists = {
    followUpOptions: followUpOptions,
    followUpDurations: durations,
    newStatusOptions: readList('New Status options'),
    infoOptions: readList('Info to be sent'),
    statusOptions: readList('Status options'),
    checkboxFields: readList('Checkbox fields')
  };
  _LIB_SETUP_LISTS_CACHE_[id] = lists;
  return lists;
}

/** Parse a Setup duration cell ('2 hours', '24 hours', '3 days', '1 week', '30 days', '2h', '90m') into ms. */
function _libDurationCellToMs_(cell) {
  if (cell == null || cell === '') return 0;
  if (typeof cell === 'number') return cell * 60 * 60 * 1000; // a bare number = hours
  var m = String(cell).trim().toLowerCase().match(/^([\d.]+)\s*(h|hr|hrs|hour|hours|m|min|mins|minute|minutes|d|day|days|w|week|weeks)$/);
  if (!m) return 0;
  var n = parseFloat(m[1]);
  var unit = m[2];
  if (unit.charAt(0) === 'h') return n * 60 * 60 * 1000;
  if (unit.charAt(0) === 'm') return n * 60 * 1000;
  if (unit.charAt(0) === 'd') return n * 24 * 60 * 60 * 1000;
  if (unit.charAt(0) === 'w') return n * 7 * 24 * 60 * 60 * 1000;
  return 0;
}

/**
 * Resolve a follow-up option to a 'yyyy-MM-dd HH:mm' string.
 * A named option resolves to the next free working slot (Setup working
 * hours + call length, checked against the calendar); 'Custom
 * date/time' uses the supplied date/time; '-- None --' clears it.
 * Without a spreadsheetId (or when the slot finder has nothing to
 * work with) it falls back to now + the Setup duration, as before —
 * so a calendar or Setup hiccup can never block a save.
 */
function _libResolveFollowUp_(label, customDateTime, lists, spreadsheetId) {
  label = String(label || '').trim();
  if (!label || label === '-- None --') return '';
  if (label === 'Custom date/time') {
    var d = _libFollowUpDateTimeToDate_(customDateTime);
    return d ? _libFormatDateTime_(d) : '';
  }
  if (spreadsheetId) {
    try {
      var slot = _libFindFollowUpSlot_(label, spreadsheetId, lists);
      if (slot && slot.dateTime) return slot.dateTime;
    } catch (_) { /* fall through to the old math below */ }
  }
  var ms = (lists && lists.followUpDurations && lists.followUpDurations[label]) || FOLLOW_UP_FALLBACK_MS[label] || 0;
  if (!ms) return '';
  return _libFormatDateTime_(new Date(Date.now() + ms));
}

/**
 * Working-hours + call-length tables (Setup sheet, Luke's design).
 *
 * Working hours: Day | Start of Day | Lunch Start | Lunch Stop |
 * End of Day, one row per weekday. A day with no start/end is closed;
 * blank lunch times mean no break that day. Follow-ups can only land
 * in the windows start → lunch start and lunch stop → end of day.
 *
 * Call length: Call time | Reserved, rows 00:15 / 00:30 / 00:45 /
 * 01:00 with a tick box beside each. The ticked length is both the
 * follow-up event length and the size of each slot the finder steps
 * through. First ticked row from the top wins; none ticked means 30.
 *
 * Both tables are found by their headers wherever they sit on Setup.
 * When a table is missing, the slot finder seeds it at the agreed
 * spots (working hours A21, call lengths G21) with the defaults
 * below, and the user edits them in the sheet from then on.
 */
var WORKING_HOURS_HEADERS = ['Day', 'Start of Day', 'Lunch Start', 'Lunch Stop', 'End of Day'];
var CALL_LENGTH_HEADERS = ['Call time', 'Reserved'];
var WORKING_HOURS_SEED_ROW = 21; // A21, below the existing Setup sections
var CALL_LENGTH_SEED_COL = 7;    // G21
var WORKING_HOURS_DEFAULTS = [
  ['Monday', '09:00', '12:00', '13:00', '17:00'],
  ['Tuesday', '09:00', '12:00', '13:00', '17:00'],
  ['Wednesday', '09:00', '12:00', '13:00', '17:00'],
  ['Thursday', '09:00', '12:00', '13:00', '17:00'],
  ['Friday', '09:00', '12:00', '13:00', '17:00'],
  ['Saturday', '', '', '', ''],
  ['Sunday', '', '', '', '']
];
var CALL_LENGTH_DEFAULTS = [['00:15', false], ['00:30', true], ['00:45', false], ['01:00', false]];
var CALL_LENGTH_DEFAULT_MINUTES = 30;
var SLOT_SEARCH_DAYS = 14;
var WEEKDAY_NAMES = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];
var _LIB_WORKING_HOURS_CACHE_ = {};

/** Parse a Setup time/length cell into minutes (since midnight for a
 *  time of day, plain minutes for a length). Handles Date values,
 *  'HH:MM' strings and numbers (a fraction of a day, or bare minutes).
 *  Returns null when blank or unparseable. */
function _libTimeCellToMinutes_(cell) {
  if (cell == null || cell === '') return null;
  if (cell instanceof Date) {
    if (isNaN(cell.getTime())) return null;
    return cell.getHours() * 60 + cell.getMinutes();
  }
  if (typeof cell === 'number') {
    if (cell < 0) return null;
    if (cell < 1) return Math.round(cell * 24 * 60);
    return Math.round(cell);
  }
  var m = String(cell).trim().match(/^(\d{1,2}):(\d{2})(?::(\d{2}))?$/);
  if (!m) return null;
  return Number(m[1]) * 60 + Number(m[2]);
}

/** Find a table's header row in a values grid: the first row whose
 *  cells, from some column on, match the headers exactly. Returns
 *  {row, col} (0-based) or null. */
function _libFindTableHeader_(values, headers) {
  for (var r = 0; r < values.length; r++) {
    var row = values[r] || [];
    for (var c = 0; c + headers.length <= row.length; c++) {
      var ok = true;
      for (var i = 0; i < headers.length; i++) {
        if (String(row[c + i] == null ? '' : row[c + i]).trim() !== headers[i]) { ok = false; break; }
      }
      if (ok) return { row: r, col: c };
    }
  }
  return null;
}

/** Seed any missing working-hours / call-length table on Setup. */
function _libEnsureWorkingHoursTables_(spreadsheetId) {
  var sh = _libSpreadsheet_(spreadsheetId).getSheetByName(SETUP_SHEET);
  var values = _libWithRetry_(function () {
    return sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getValues();
  }, 'Setup values read');
  if (!_libFindTableHeader_(values, WORKING_HOURS_HEADERS)) {
    _libWithRetry_(function () {
      sh.getRange(WORKING_HOURS_SEED_ROW, 1, 1, WORKING_HOURS_HEADERS.length).setValues([WORKING_HOURS_HEADERS]);
      sh.getRange(WORKING_HOURS_SEED_ROW + 1, 1, WORKING_HOURS_DEFAULTS.length, WORKING_HOURS_HEADERS.length).setValues(WORKING_HOURS_DEFAULTS);
    }, 'working hours seed');
  }
  if (!_libFindTableHeader_(values, CALL_LENGTH_HEADERS)) {
    _libWithRetry_(function () {
      sh.getRange(WORKING_HOURS_SEED_ROW, CALL_LENGTH_SEED_COL, 1, CALL_LENGTH_HEADERS.length).setValues([CALL_LENGTH_HEADERS]);
      sh.getRange(WORKING_HOURS_SEED_ROW + 1, CALL_LENGTH_SEED_COL, CALL_LENGTH_DEFAULTS.length, 1)
        .setValues(CALL_LENGTH_DEFAULTS.map(function (r) { return [r[0]]; }));
      sh.getRange(WORKING_HOURS_SEED_ROW + 1, CALL_LENGTH_SEED_COL + 1, CALL_LENGTH_DEFAULTS.length, 1)
        .setValues(CALL_LENGTH_DEFAULTS.map(function (r) { return [r[1]]; }));
      sh.getRange(WORKING_HOURS_SEED_ROW + 1, CALL_LENGTH_SEED_COL + 1, CALL_LENGTH_DEFAULTS.length, 1)
        .setDataValidation(SpreadsheetApp.newDataValidation().requireCheckbox().build());
    }, 'call length seed');
  }
}

/** Read the working-hours table into {Monday: {start, lunchStart,
 *  lunchStop, end}} (minutes since midnight, null when blank).
 *  Cached per execution, per workbook. */
function _libReadWorkingHours_(spreadsheetId) {
  var id = _libResolveSpreadsheetId_(spreadsheetId);
  if (_LIB_WORKING_HOURS_CACHE_[id] && _LIB_WORKING_HOURS_CACHE_[id].hours) return _LIB_WORKING_HOURS_CACHE_[id].hours;
  var hours = {};
  try {
    var sh = _libSpreadsheet_(id).getSheetByName(SETUP_SHEET);
    var values = _libWithRetry_(function () {
      return sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getValues();
    }, 'Setup values read');
    var at = _libFindTableHeader_(values, WORKING_HOURS_HEADERS);
    if (at) {
      for (var r = at.row + 1; r < values.length; r++) {
        var row = values[r] || [];
        var day = String(row[at.col] == null ? '' : row[at.col]).trim();
        if (!day) break;
        var name = day.charAt(0).toUpperCase() + day.slice(1).toLowerCase();
        hours[name] = {
          start: _libTimeCellToMinutes_(row[at.col + 1]),
          lunchStart: _libTimeCellToMinutes_(row[at.col + 2]),
          lunchStop: _libTimeCellToMinutes_(row[at.col + 3]),
          end: _libTimeCellToMinutes_(row[at.col + 4])
        };
      }
    }
  } catch (_) {}
  _LIB_WORKING_HOURS_CACHE_[id] = _LIB_WORKING_HOURS_CACHE_[id] || {};
  _LIB_WORKING_HOURS_CACHE_[id].hours = hours;
  return hours;
}

/** Read the ticked call length in minutes (first ticked row from the
 *  top; CALL_LENGTH_DEFAULT_MINUTES when none is ticked). Cached per
 *  execution, per workbook. */
function _libReadCallLength_(spreadsheetId) {
  var id = _libResolveSpreadsheetId_(spreadsheetId);
  if (_LIB_WORKING_HOURS_CACHE_[id] && _LIB_WORKING_HOURS_CACHE_[id].length) return _LIB_WORKING_HOURS_CACHE_[id].length;
  var minutes = CALL_LENGTH_DEFAULT_MINUTES;
  try {
    var sh = _libSpreadsheet_(id).getSheetByName(SETUP_SHEET);
    var values = _libWithRetry_(function () {
      return sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getValues();
    }, 'Setup values read');
    var at = _libFindTableHeader_(values, CALL_LENGTH_HEADERS);
    if (at) {
      for (var r = at.row + 1; r < values.length; r++) {
        var row = values[r] || [];
        var len = _libTimeCellToMinutes_(row[at.col]);
        if (len == null) break;
        var ticked = row[at.col + 1];
        if (ticked === true || String(ticked).trim().toLowerCase() === 'true') { minutes = len; break; }
      }
    }
  } catch (_) {}
  _LIB_WORKING_HOURS_CACHE_[id] = _LIB_WORKING_HOURS_CACHE_[id] || {};
  _LIB_WORKING_HOURS_CACHE_[id].length = minutes;
  return minutes;
}

/** A day's available windows as [startMin, endMin] pairs, from its
 *  hours row. No start or end means closed ([]). A half-filled lunch
 *  is ignored — the day runs straight through. */
function _libDayWindows_(hours) {
  if (!hours || hours.start == null || hours.end == null || hours.end <= hours.start) return [];
  var lunch = hours.lunchStart != null && hours.lunchStop != null
    && hours.lunchStart > hours.start && hours.lunchStop < hours.end && hours.lunchStop > hours.lunchStart;
  if (!lunch) return [[hours.start, hours.end]];
  var out = [];
  if (hours.lunchStart > hours.start) out.push([hours.start, hours.lunchStart]);
  if (hours.end > hours.lunchStop) out.push([hours.lunchStop, hours.end]);
  return out;
}

/** First free slot start (minutes since midnight) in the day's
 *  windows, stepping in slotMinutes from each window's start; the
 *  slot must end inside its window and not overlap any busy interval
 *  [startMin, endMin). Slots starting before earliestMin are skipped
 *  (earliestMin -1 means none — the day is not today). -1 when the
 *  day has no free slot. */
function _libFirstFreeSlotInWindows_(windows, slotMinutes, busy, earliestMin) {
  if (!windows || !windows.length || !slotMinutes || slotMinutes <= 0) return -1;
  var sorted = (busy || []).slice().sort(function (a, b) { return a[0] - b[0]; });
  for (var w = 0; w < windows.length; w++) {
    var winStart = windows[w][0];
    var winEnd = windows[w][1];
    for (var t = winStart; t + slotMinutes <= winEnd; t += slotMinutes) {
      if (earliestMin >= 0 && t < earliestMin) continue;
      var free = true;
      for (var b = 0; b < sorted.length; b++) {
        if (t < sorted[b][1] && sorted[b][0] < t + slotMinutes) { free = false; break; }
      }
      if (free) return t;
    }
  }
  return -1;
}

/** A Date for a day plus minutes since midnight, in script time. */
function _libMinutesToDate_(day, minutes) {
  return new Date(day.getFullYear(), day.getMonth(), day.getDate(),
    Math.floor(minutes / 60), minutes % 60, 0, 0);
}

/**
 * Next free follow-up slot for a label, as {ok, dateTime, minutes,
 * fallback}. The label's duration sets the target day; from there the
 * finder takes the first free slot of the ticked call length inside
 * that day's working windows, checked against the default calendar
 * (timed events only — all-day events never block a day). A closed
 * day is skipped; after SLOT_SEARCH_DAYS days it falls back to the
 * first window's start on the first working day found, so a save
 * always has a time. Returns null for '-- None --', 'Custom
 * date/time' and unknown labels.
 */
function _libFindFollowUpSlot_(label, spreadsheetId, lists) {
  label = String(label || '').trim();
  if (!label || label === '-- None --' || label === 'Custom date/time') return null;
  var ms = (lists && lists.followUpDurations && lists.followUpDurations[label]) || FOLLOW_UP_FALLBACK_MS[label] || 0;
  if (!ms) return null;
  _libEnsureWorkingHoursTables_(spreadsheetId);
  var hoursMap = _libReadWorkingHours_(spreadsheetId);
  var slotMinutes = _libReadCallLength_(spreadsheetId);
  var now = new Date();
  var nowMinutes = now.getHours() * 60 + now.getMinutes();
  var target = new Date(now.getTime() + ms);
  target.setHours(0, 0, 0, 0);
  var cal = CalendarApp.getDefaultCalendar();
  var fallback = null;
  for (var d = 0; d < SLOT_SEARCH_DAYS; d++) {
    var day = new Date(target.getTime() + d * 24 * 60 * 60 * 1000);
    var hours = hoursMap[WEEKDAY_NAMES[day.getDay()]];
    var windows = _libDayWindows_(hours);
    if (!windows.length) continue;
    if (!fallback) fallback = { date: day, startMin: windows[0][0] };
    var dayStart = new Date(day.getFullYear(), day.getMonth(), day.getDate(), 0, 0, 0, 0);
    var dayEnd = new Date(day.getFullYear(), day.getMonth(), day.getDate(), 23, 59, 59, 999);
    var busy = [];
    try {
      var events = cal.getEvents(dayStart, dayEnd);
      events.forEach(function (ev) {
        if (ev.isAllDayEvent && ev.isAllDayEvent()) return;
        var s = ev.getStartTime();
        var e = ev.getEndTime();
        busy.push([s.getHours() * 60 + s.getMinutes(), e.getHours() * 60 + e.getMinutes()]);
      });
    } catch (_) { /* calendar unreadable — treat the day as free */ }
    var isToday = day.toDateString() === now.toDateString();
    var slot = _libFirstFreeSlotInWindows_(windows, slotMinutes, busy, isToday ? nowMinutes : -1);
    if (slot >= 0) {
      return { ok: true, dateTime: _libFormatDateTime_(_libMinutesToDate_(day, slot)), minutes: slotMinutes, fallback: false };
    }
  }
  if (fallback) {
    return { ok: true, dateTime: _libFormatDateTime_(_libMinutesToDate_(fallback.date, fallback.startMin)), minutes: slotMinutes, fallback: true };
  }
  return null;
}

/**
 * Next free follow-up slot for a label, for the call screen preview.
 * Returns {ok, dateTime ('yyyy-MM-dd HH:mm'), minutes, fallback,
 * reason}. Never throws — the preview falls back to its own math
 * when this reports ok: false.
 */
function getNextFollowUpSlot(label, spreadsheetId) {
  try {
    var slot = _libFindFollowUpSlot_(label, spreadsheetId, _libSetupLists_(spreadsheetId));
    if (!slot) return { ok: false, dateTime: '', minutes: 0, fallback: false, reason: 'No automatic slot for this follow-up.' };
    return slot;
  } catch (err) {
    return { ok: false, dateTime: '', minutes: 0, fallback: false, reason: 'Slot lookup failed: ' + err.message };
  }
}

/** Parse a follow-up date/time value into a Date. Date-only or midnight
 *  values become 10:00, as the engine does. Returns null when unparseable. */
function _libFollowUpDateTimeToDate_(v) {
  if (!v && v !== 0) return null;
  var d = null;
  if (v instanceof Date) {
    d = new Date(v.getTime());
  } else {
    var s = String(v).trim();
    var m = s.match(/^(\d{4})-(\d{2})-(\d{2})(?:[ T](\d{1,2}):(\d{2})(?::(\d{2}))?)?$/);
    if (m) {
      d = new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]),
        m[4] !== undefined ? Number(m[4]) : 10, m[5] !== undefined ? Number(m[5]) : 0, m[6] !== undefined ? Number(m[6]) : 0);
    } else {
      var parsed = new Date(s);
      if (!isNaN(parsed.getTime())) d = parsed;
    }
  }
  if (!d || isNaN(d.getTime())) return null;
  if (d.getHours() === 0 && d.getMinutes() === 0 && d.getSeconds() === 0) d.setHours(10, 0, 0, 0);
  return d;
}

/** 'yyyy-MM-dd HH:mm' in the script's timezone. */
function _libFormatDateTime_(d) {
  return Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
}

/**
 * Dirty fingerprint: a stable hash of a record (FNV-1a over stable JSON).
 * Snapshot at load, compare before writing — only changed cells are
 * written (save idempotency).
 */
function _libFingerprint_(obj) {
  var s = _libStableStringify_(obj);
  var h = 0x811c9dc5;
  for (var i = 0; i < s.length; i++) {
    h ^= s.charCodeAt(i);
    h = (h * 0x01000193) >>> 0;
  }
  return 'f' + h.toString(16);
}

function _libStableStringify_(v) {
  if (v === null || typeof v !== 'object') return JSON.stringify(v);
  if (v instanceof Date) return JSON.stringify(v.toISOString());
  if (Array.isArray(v)) return '[' + v.map(_libStableStringify_).join(',') + ']';
  var keys = Object.keys(v).sort();
  return '{' + keys.map(function (k) { return JSON.stringify(k) + ':' + _libStableStringify_(v[k]); }).join(',') + '}';
}

/**
 * Compile the five sequenced Date/Notes pairs into one Past Notes block,
 * oldest first: "Call N (yyyy-MM-dd HH:mm): note". Mirrors the engine's
 * Past Notes plan. Pure — takes the CRM-header-keyed record.
 */
function _libCompilePastNotes_(record) {
  var lines = [];
  for (var n = 1; n <= 5; n++) {
    // The record's duplicate Notes* keys are Notes*, Notes*_2, ... (see
    // _libRowObject_); the first slot is 'Notes*', the rest numbered.
    var key = n === 1 ? 'Notes*' : 'Notes*_' + n;
    var dateKey = n === 1 ? 'Date (1st Call)*' : 'Date (' + ['2nd', '3rd', '4th', '5th'][n - 2] + ' Call)*';
    var noteVal = String(record[key] == null ? '' : record[key]).trim();
    if (noteVal === '') continue;
    var dateVal = record[dateKey];
    var dateStr = '';
    if (dateVal instanceof Date) dateStr = _libFormatDateTime_(dateVal);
    else if (dateVal) dateStr = String(dateVal).trim();
    lines.push('Call ' + n + (dateStr ? ' (' + dateStr + ')' : '') + ': ' + noteVal);
  }
  return lines.join('\n');
}

/** First empty Notes* slot index (0-4) in a CRM row's values, or -1. Pure. */
function _libFirstEmptyNoteSlot_(rowValues) {
  for (var i = 0; i < NOTE_SLOT_COLS.length; i++) {
    var notesCell = rowValues[NOTE_SLOT_COLS[i][1] - 1];
    if (notesCell == null || String(notesCell).trim() === '') return i;
  }
  return -1;
}

/**
 * Write a call note into the FIRST empty Notes* slot with the call date.
 * Never overwrites. Returns 'written' or 'slots full'.
 * (The slot is found by POSITION in the row — the duplicate-header
 * renaming in _libRowObject_ never touches this path.)
 */
function _libWriteNoteSlot_(crmSheet, targetRow, crmHeaders, dateStr, noteText) {
  var row = _libWithRetry_(function () {
    return crmSheet.getRange(targetRow, 1, 1, crmHeaders.length).getValues()[0];
  }, 'note slot read');
  var slot = _libFirstEmptyNoteSlot_(row);
  if (slot < 0) return 'slots full';
  var dateCol = NOTE_SLOT_COLS[slot][0];
  _libWithRetry_(function () {
    crmSheet.getRange(targetRow, dateCol, 1, 2).setValues([[dateStr, noteText]]);
  }, 'note slot write');
  return 'written';
}

/** Find a CRM row by identity: email first, then customer name. One batched read. */
function _libFindCrmRowByIdentity_(crmSheet, crmHeaders, record) {
  var lastRow = crmSheet.getLastRow();
  if (lastRow < 2) return 0;
  var values = _libWithRetry_(function () {
    return crmSheet.getRange(2, 2, lastRow - 1, 6).getValues(); // B..G: name, company, city/province, lead source, occupation, email
  }, 'CRM identity read');
  var email = String(record['Email'] || '').trim().toLowerCase();
  var name = String(record['Customer Name *'] || '').trim().toLowerCase();
  var nameRow = 0;
  for (var i = 0; i < values.length; i++) {
    var rowEmail = String(values[i][5] == null ? '' : values[i][5]).trim().toLowerCase();
    var rowName = String(values[i][0] == null ? '' : values[i][0]).trim().toLowerCase();
    if (email && rowEmail === email) return i + 2;
    if (name && rowName === name && !nameRow) nameRow = i + 2;
  }
  return nameRow;
}

/** First CRM row with both Customer Name * and Email blank, else lastRow + 1. */
function _libNextFreeCrmRow_(crmSheet, crmHeaders) {
  var lastRow = crmSheet.getLastRow();
  if (lastRow < 2) return 2;
  var values = _libWithRetry_(function () {
    return crmSheet.getRange(2, 2, lastRow - 1, 6).getValues();
  }, 'CRM free row read');
  for (var i = 0; i < values.length; i++) {
    var rowName = String(values[i][0] == null ? '' : values[i][0]).trim();
    var rowEmail = String(values[i][5] == null ? '' : values[i][5]).trim();
    if (rowName === '' && rowEmail === '') return i + 2;
  }
  return lastRow + 1;
}

/** Next Customer Number (max existing + 1). */
function _libNextCustomerNumber_(crmSheet, crmHeaders) {
  var lastRow = crmSheet.getLastRow();
  if (lastRow < 2) return 1;
  var values = _libWithRetry_(function () {
    return crmSheet.getRange(2, 73, lastRow - 1, 1).getValues();
  }, 'CRM customer number read');
  var max = 0;
  values.forEach(function (r) {
    var n = Number(r[0]);
    if (!isNaN(n) && n > max) max = n;
  });
  return max + 1;
}

/**
 * The dirty write (Fiddler fingerprint pattern): write ONLY the cells
 * that actually changed, grouped into contiguous ranges so one setValues
 * covers each run. For a brand-new row (oldRow null) the whole row up to
 * the last non-blank column is written in one setValues.
 * @returns {number} the number of cells written.
 */
function _libWriteChangedCells_(sheet, row, oldRow, newRow) {
  if (!oldRow) {
    var last = newRow.length;
    while (last > 0 && (newRow[last - 1] === '' || newRow[last - 1] == null)) last--;
    if (last === 0) return 0;
    _libWithRetry_(function () {
      sheet.getRange(row, 1, 1, last).setValues([newRow.slice(0, last)]);
    }, 'CRM row write');
    return newRow.slice(0, last).filter(function (v) { return v !== '' && v != null; }).length;
  }
  var changed = [];
  for (var i = 0; i < newRow.length; i++) {
    var a = oldRow[i] == null ? '' : oldRow[i];
    var b = newRow[i] == null ? '' : newRow[i];
    if (String(a) !== String(b)) changed.push(i);
  }
  if (changed.length === 0) return 0;
  // Group consecutive columns into single range writes.
  var start = changed[0];
  var prev = changed[0];
  var flush = function (s, e) {
    var vals = [newRow.slice(s, e + 1)];
    _libWithRetry_(function () {
      sheet.getRange(row, s + 1, 1, e - s + 1).setValues(vals);
    }, 'CRM cell write');
  };
  for (var k = 1; k < changed.length; k++) {
    if (changed[k] === prev + 1) { prev = changed[k]; continue; }
    flush(start, prev);
    start = changed[k]; prev = changed[k];
  }
  flush(start, prev);
  return changed.length;
}

/** Append the 'Calendar event ID' / 'Task ID' guard headers if missing. */
function _libEnsureFollowUpIdColumns_(crmSheet) {
  var headers = _libWithRetry_(function () {
    return crmSheet.getRange(1, 1, 1, 80).getValues()[0];
  }, 'CRM guard header read');
  if (String(headers[CALENDAR_EVENT_ID_COL - 1] || '').trim() === '') {
    _libWithRetry_(function () { crmSheet.getRange(1, CALENDAR_EVENT_ID_COL, 1, 1).setValue('Calendar event ID'); }, 'CRM guard header write');
  }
  if (String(headers[TASK_ID_COL - 1] || '').trim() === '') {
    _libWithRetry_(function () { crmSheet.getRange(1, TASK_ID_COL, 1, 1).setValue('Task ID'); }, 'CRM guard header write');
  }
}

/** Get (or create) the Staging tab with its header row. */
function _libStagingSheet_(ss) {
  var staging = ss.getSheetByName(STAGING_SHEET);
  if (!staging) {
    staging = ss.insertSheet(STAGING_SHEET);
    _libWithRetry_(function () {
      staging.getRange(1, 1, 1, STAGING_HEADERS.length).setValues([STAGING_HEADERS]);
      staging.setFrozenRows(1);
    }, 'Staging create');
  }
  return staging;
}

/** Read the Staging tab into row objects. One getValues. */
function _libReadStaging_(staging) {
  var lastRow = staging.getLastRow();
  if (lastRow < 2) return { rows: [] };
  var values = _libWithRetry_(function () {
    return staging.getRange(1, 1, lastRow, STAGING_HEADERS.length).getValues();
  }, 'Staging read');
  var rows = [];
  for (var r = 1; r < values.length; r++) {
    var row = values[r];
    var workedRaw = row[8];
    rows.push({
      stagingRow: r + 1,
      sourceSheet: String(row[0] || ''),
      sourceRow: Number(row[1] || 0),
      name: String(row[2] || ''),
      company: String(row[3] || ''),
      phone: String(row[4] || ''),
      email: String(row[5] || ''),
      city: String(row[6] || ''),
      stagedAt: String(row[7] || ''),
      worked: workedRaw === true || String(workedRaw).toLowerCase() === 'true' || String(workedRaw).toLowerCase() === 'worked',
      removed: String(workedRaw).toLowerCase() === 'removed',
      crmRow: Number(row[9] || 0)
    });
  }
  return { rows: rows };
}

/** Dedupe staging pairs by source sheet + row. Pure. */
function _libDedupeStagingItems_(items) {
  var seen = {};
  var out = [];
  (items || []).forEach(function (it) {
    var sheetName = String(it.sourceSheet || '');
    var rowNum = Number(it.sourceRow || 0);
    if (!sheetName || !rowNum) return;
    var key = sheetName + ':' + rowNum;
    if (seen[key]) return;
    seen[key] = true;
    out.push({ sourceSheet: sheetName, sourceRow: rowNum });
  });
  return out;
}

/**
 * Info email — render and send the picked template from the calling app.
 *
 * Flow (review first, then one tap to send — Luke, Nov 24, 2026):
 *   1. After a save, the client calls prepareInfoEmail(stagingRow, crmRow).
 *      It rebuilds the record from the saved CRM row, looks the template
 *      up by the 'Info to be sent' key in Template Links, renders it
 *      from the record + Setup, and returns {to, subject, html} for
 *      review — or a plain error (no email address, no template link,
 *      a missing placeholder) that never blocks the save.
 *   2. On Send, the client calls sendInfoEmail(stagingRow, crmRow,
 *      sendToken). The server re-renders from the CRM row (client HTML
 *      is never trusted), creates a Gmail draft and sends it now, BCC
 *      to the salesperson (Setup USER_EMAIL, as the dialogue does).
 *   3. Duplicate guard (Ravinder lesson, Nov 5, 2026): a per-send token
 *      in DocumentProperties (repeat tap = "Already sent", no second
 *      copy) AND a per-(CRM row, template) stamp, so a later save cannot
 *      send the same template to the same client twice. A genuine
 *      re-send goes through the email dialogue in the sheet.
 *   Subjects come from Template Links (the column right after Link);
 *   a blank subject falls back to the template key, as the dialogue
 *   does. No scheduling in v1 — send now only.
 *   Scopes needed (already in the manifest): gmail.modify (draft+send),
 *   drive.readonly (read the template file). DocumentProperties here
 *   are the container spreadsheet's, as in the dialogue's guard —
 *   the library runs in the calling script's context.
 */

/** Split a full name at the first space; each part capitalised. */
function _libSplitFullName_(full) {
  var t = String(full || '').trim().replace(/\s+/g, ' ');
  if (!t) return { first: '', last: '' };
  var i = t.indexOf(' ');
  if (i < 0) return { first: _libCapitaliseName_(t), last: '' };
  return { first: _libCapitaliseName_(t.slice(0, i)), last: _libCapitaliseName_(t.slice(i + 1)) };
}

/** "Weekday, Month D" (e.g. "Monday, November 24") for [day/date]. */
function _libFormatDayDate_(d) {
  var DAYS = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];
  var MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
  return DAYS[d.getDay()] + ', ' + MONTHS[d.getMonth()] + ' ' + d.getDate();
}

/** Plain-text fallback for a template render (multi-part MIME). */
function _libPlainTextFromHtml_(html) {
  var out = String(html || '');
  out = out.replace(/<(br|p|li|tr|h\d)[^>]*>/gi, '\n');
  out = out.replace(/<\/(p|li|tr|h\d|table|div)>/gi, '\n');
  out = out.replace(/<[^>]+>/g, '');
  out = out.replace(/&nbsp;/g, ' ').replace(/&amp;/g, '&').replace(/&mdash;/g, '--').replace(/&quot;/g, '"').replace(/&#39;/g, "'").replace(/&lt;/g, '<').replace(/&gt;/g, '>');
  out = out.replace(/\n{3,}/g, '\n\n').replace(/[ \t]+\n/g, '\n');
  return out.trim();
}

/** Trim a template key; strip surrounding quotes (dialogue quirk). */
function _libNormalizeTemplateKey_(key) {
  var s = String(key || '').trim();
  while (s.length >= 2) {
    var first = s.charAt(0);
    var last = s.charAt(s.length - 1);
    if ((first === '"' && last === '"') || (first === "'" && last === "'")) s = s.slice(1, -1).trim();
    else break;
  }
  return s;
}

/** Pull a Drive file ID out of a link (or a bare ID passed as-is). */
function _libDriveFileIdFromLink_(link) {
  if (!link) return '';
  var s = String(link).trim();
  if (!s) return '';
  var m = s.match(/drive\.google\.com\/drive\/folders\/([^\/\?#]+)/);
  if (m) return m[1];
  m = s.match(/drive\.google\.com\/file\/d\/([^\/\?#]+)/);
  if (m) return m[1];
  m = s.match(/[?&]id=([^&#]+)/);
  if (m) return m[1];
  if (/^[A-Za-z0-9_-]{20,}$/.test(s)) return s;
  return '';
}

/** The salesperson's own details from Setup > Your details. */
function _libSenderDetails_(spreadsheetId) {
  try {
    var values = _libWithRetry_(function () {
      return _libSpreadsheet_(spreadsheetId).getSheetByName(SETUP_SHEET).getRange('K2:L17').getValues();
    }, 'Setup sender read');
    var byLabel = {};
    values.forEach(function (row) { byLabel[String(row[0] || '').trim()] = String(row[1] || '').trim(); });
    return {
      name: byLabel['USER_FULLNAME'] || byLabel['Your name'] || '',
      phone: byLabel['USER_MOBILE'] || byLabel['Your phone'] || '',
      companyPhone: byLabel['USER_COMP_PHONE'] || byLabel['Company phone'] || '',
      email: byLabel['USER_EMAIL'] || byLabel['Your email'] || ''
    };
  } catch (_) { return { name: '', phone: '', companyPhone: '', email: '' }; }
}

/** Find the Template Links table on Setup by its "Key name" header. */
function _libTemplateLinksColumns_(setup) {
  if (!setup) return null;
  try {
    var headers = setup.getRange(1, 1, 1, setup.getMaxColumns()).getValues()[0];
    for (var i = 0; i < headers.length; i++) {
      if (String(headers[i]).trim() === 'Key name') return { keyCol: i + 1, linkCol: i + 2 };
    }
  } catch (_) {}
  return null;
}

/** The Drive link stored for a template key: link, '' for a blank link, null when no row. */
function _libTemplateLinkForKey_(key, spreadsheetId) {
  var wanted = _libNormalizeTemplateKey_(key);
  if (!wanted) return null;
  var setup = _libSpreadsheet_(spreadsheetId).getSheetByName(SETUP_SHEET);
  if (!setup) return null;
  var cols = _libTemplateLinksColumns_(setup);
  if (!cols) return null;
  var lastRow = setup.getLastRow();
  if (lastRow < 2) return null;
  var grid = _libWithRetry_(function () {
    return setup.getRange(1, cols.keyCol, lastRow, 2).getValues();
  }, 'Template Links read');
  for (var r = 1; r < grid.length; r++) {
    if (String(grid[r][0] || '').trim() === wanted) return String(grid[r][1] || '').trim();
  }
  return null;
}

/** The subject stored for a template key (column right after Link), or null when no row. */
function _libTemplateSubjectForKey_(key, spreadsheetId) {
  var wanted = _libNormalizeTemplateKey_(key);
  if (!wanted) return null;
  var setup = _libSpreadsheet_(spreadsheetId).getSheetByName(SETUP_SHEET);
  if (!setup) return null;
  var cols = _libTemplateLinksColumns_(setup);
  if (!cols) return null;
  var lastRow = setup.getLastRow();
  if (lastRow < 2) return null;
  var grid = _libWithRetry_(function () {
    return setup.getRange(1, cols.keyCol, lastRow, 3).getValues();
  }, 'Template subject read');
  for (var r = 1; r < grid.length; r++) {
    if (String(grid[r][0] || '').trim() === wanted) return String(grid[r][2] || '').trim();
  }
  return null;
}

/**
 * FIELD MAP: placeholder (Email Templates column) -> CRM master field
 * ('CRM Field (Master)' column, falling back to 'CRM', then column A).
 * Role rows (Feeder / Working Page / Data Base / Company Wide Sync)
 * are column subtitles, not mappings.
 */
function _libFieldMapPlaceholderMap_(spreadsheetId) {
  var fm = _libSpreadsheet_(spreadsheetId).getSheetByName('FIELD MAP');
  if (!fm) return [];
  var lastRow = fm.getLastRow();
  var lastCol = fm.getLastColumn();
  if (lastRow < 1 || lastCol < 2) return [];
  var headers = fm.getRange(1, 1, 1, lastCol).getValues()[0].map(function (h) { return String(h == null ? '' : h).trim(); });
  var masterCol = headers.indexOf('CRM Field (Master)');
  if (masterCol < 0) masterCol = headers.indexOf('CRM');
  if (masterCol < 0) masterCol = 0;
  var templatesCol = headers.indexOf('Email Templates');
  if (templatesCol < 0) return [];
  var data = fm.getRange(2, 1, lastRow - 1, lastCol).getValues();
  var ROLE = ['Feeder', 'Working Page', 'Data Base', 'Company Wide Sync'];
  var out = [];
  data.forEach(function (row) {
    var masterVal = String(row[masterCol] || '').trim();
    if (ROLE.indexOf(masterVal) >= 0) return;
    var ph = String(row[templatesCol] || '').trim();
    if (ph && masterVal) out.push({ placeholder: ph, crmField: masterVal });
  });
  return out;
}

/**
 * Resolve every bracketed token in a template against the saved CRM
 * record, FIELD MAP, and Setup Your details — the same order as the
 * engine's _resolveEmailValues, with the record in place of the form:
 * sender sign-off ([Your Name]/[Email] from Your details; [Phone] is
 * the BUSINESS number, never the personal cell), lead words
 * ([First Name], [Business Name], [day/date] as today), core aliases
 * (FIRST_NAME, SALON_NAME, EMAIL), then the FIELD MAP mapping.
 * Tokens with no data source land in `missing`.
 */
function _libResolveEmailValues_(record, templateHtml, spreadsheetId) {
  record = record || {};
  var sender = _libSenderDetails_(spreadsheetId);
  var pmap = _libFieldMapPlaceholderMap_(spreadsheetId);
  var byToken = {};
  pmap.forEach(function (m) { byToken[m.placeholder] = m.crmField; });
  function recVal(field) { return String(record[field] == null ? '' : record[field]).trim(); }
  var split = _libSplitFullName_(recVal('Customer Name *'));
  var core = {
    to: recVal('Email'),
    firstName: recVal('First Name') || split.first,
    businessName: recVal('Company Name'),
    dayDate: _libFormatDayDate_(new Date())
  };
  var values = {};
  var missing = [];
  var seen = {};
  var found = String(templateHtml || '').match(/\[[^\]\[]+\]/g) || [];
  found.forEach(function (t) {
    var inner = t.slice(1, -1);
    if (/^if\s/i.test(inner) || inner.toLowerCase() === 'endif') return;
    if (seen[inner]) return;
    seen[inner] = true;
    if (inner === 'Your Name') {
      if (sender.name) values[inner] = sender.name;
      else missing.push({ token: inner, formField: null });
      return;
    }
    if (inner === 'Phone') {
      var biz = sender.companyPhone ? String(sender.companyPhone).replace(/\s+x(\d+)\s*$/i, ' ext. $1') : '';
      if (biz) values[inner] = biz;
      else missing.push({ token: inner, formField: null });
      return;
    }
    if (inner === 'Email') {
      if (sender.email) values[inner] = sender.email;
      else missing.push({ token: inner, formField: null });
      return;
    }
    if (inner === 'First Name') { values[inner] = core.firstName; return; }
    if (inner === 'Business Name') { values[inner] = core.businessName; return; }
    if (inner === 'spa/salon/hotel') {
      var v = recVal('sub_types');
      if (v) values[inner] = v;
      else missing.push({ token: inner, formField: 'sub_types' });
      return;
    }
    if (inner === 'day/date') { values[inner] = core.dayDate; return; }
    if (inner === 'FIRST_NAME') { values[inner] = core.firstName; return; }
    if (inner === 'SALON_NAME') { values[inner] = core.businessName; return; }
    if (inner === 'EMAIL') { values[inner] = core.to; return; }
    if (byToken[inner] !== undefined) {
      var fv = recVal(byToken[inner]);
      if (fv) values[inner] = fv;
      else missing.push({ token: inner, formField: byToken[inner] });
      return;
    }
    missing.push({ token: inner, formField: null });
  });
  return { values: values, missing: missing, core: core };
}

/** Render a template from a token->value map; report any token left behind (Outlook conditionals excluded). */
function _libRenderEmailTemplate_(html, values) {
  var out = String(html || '');
  Object.keys(values).forEach(function (tok) {
    out = out.split('[' + tok + ']').join(values[tok]);
  });
  var found = out.match(/\[[^\]\[]+\]/g) || [];
  var unreplaced = [];
  found.forEach(function (t) {
    var inner = t.slice(1, -1);
    if (/^if\s/i.test(inner) || inner.toLowerCase() === 'endif') return;
    if (unreplaced.indexOf(t) < 0) unreplaced.push(t);
  });
  return { html: out, unreplaced: unreplaced };
}

/** Read one CRM row as a header-keyed record, or null. */
function _libReadCrmRecord_(crmRow, spreadsheetId) {
  var headers = _libCrmHeaders_(spreadsheetId);
  var sheet = _libSpreadsheet_(spreadsheetId).getSheetByName(CRM_SHEET);
  if (!sheet || !crmRow || crmRow < 2) return null;
  var vals = _libWithRetry_(function () {
    return sheet.getRange(crmRow, 1, 1, headers.length).getValues()[0];
  }, 'CRM record read');
  var record = {};
  headers.forEach(function (h, i) { record[h] = vals[i]; });
  return record;
}

/**
 * Shared build for prepare + send: rebuild the record from the saved
 * CRM row, look the template up, resolve + render it. Returns
 * {ok, key, to, subject, html} or {ok:false, error}. The subject falls
 * back to the template key when Template Links has none yet, as the
 * dialogue does.
 */
function _libPrepareInfoEmailData_(stagingRow, crmRow, spreadsheetId) {
  stagingRow = Number(stagingRow);
  crmRow = Number(crmRow);
  if (!stagingRow || stagingRow < 2) return { ok: false, error: 'No staged lead was given.' };
  if (!crmRow || crmRow < 2) return { ok: false, error: 'This lead has no CRM row yet — save it to the CRM first.' };
  var record = _libReadCrmRecord_(crmRow, spreadsheetId);
  if (!record) return { ok: false, error: 'Could not read CRM row ' + crmRow + '.' };
  var key = _libNormalizeTemplateKey_(record['Info to be sent']);
  if (!key || key === '-- None --') return { ok: false, error: 'No info email was picked for this client.' };
  var link = _libTemplateLinkForKey_(key, spreadsheetId);
  if (link === null) return { ok: false, error: 'No Template Links row for "' + key + '" on Setup. Add the key and its Drive link there, then try again.' };
  if (!link) return { ok: false, error: 'The Template Links row for "' + key + '" has no Drive link yet. Add the template file link on Setup, then try again.' };
  var fileId = _libDriveFileIdFromLink_(link);
  if (!fileId) return { ok: false, error: 'Could not read a Drive file ID from the link for "' + key + '".' };
  var html;
  try { html = DriveApp.getFileById(fileId).getBlob().getDataAsString(); }
  catch (err) { return { ok: false, error: 'Could not read the template file: ' + err.message }; }
  var res = _libResolveEmailValues_(record, html, spreadsheetId);
  var core = res.core;
  if (!core.to || core.to.indexOf('@') < 0) return { ok: false, error: 'The recipient email is missing or does not look like an email address.' };
  if (!core.firstName) return { ok: false, error: 'The recipient first name is missing — fill it in on the call form and save again.' };
  if (!core.businessName) return { ok: false, error: 'The business name is missing — fill it in on the call form and save again.' };
  if (res.missing.length > 0) return { ok: false, error: 'Still missing: ' + res.missing.map(function (m) { return m.token; }).join(', ') + ' — fill them in on the call form and save again.' };
  var rendered = _libRenderEmailTemplate_(html, res.values);
  if (rendered.unreplaced.length > 0) return { ok: false, error: 'Still unreplaced in the template: ' + rendered.unreplaced.join(', ') + '.' };
  var subject = _libTemplateSubjectForKey_(key, spreadsheetId) || key;
  return { ok: true, key: key, to: core.to, subject: subject, html: rendered.html };
}

/**
 * Render the picked info email for review. Returns
 * {ok, key, to, subject, html, alreadySent} or {ok:false, error}.
 * The template HTML itself travels to the client for the preview;
 * the send re-renders server-side and never trusts it.
 */
function prepareInfoEmail(stagingRow, crmRow, spreadsheetId) {
  var data = _libPrepareInfoEmailData_(stagingRow, crmRow, spreadsheetId);
  if (!data.ok) return data;
  var guardKey = 'MSCRM_SENT_EMAIL_' + Number(crmRow) + '_' + data.key.replace(/[^A-Za-z0-9]+/g, '_');
  var sentAt = null;
  try { sentAt = PropertiesService.getDocumentProperties().getProperty(guardKey); } catch (_) {}
  if (sentAt) return { ok: true, key: data.key, to: data.to, subject: data.subject, alreadySent: true, sentAt: sentAt };
  return { ok: true, key: data.key, to: data.to, subject: data.subject, html: data.html, alreadySent: false };
}

/**
 * Send the picked info email now (one tap, after review). Re-renders
 * from the saved CRM row, creates a Gmail draft and sends it, BCC to
 * the salesperson. Returns {ok, sent, message} or {ok:false, error}.
 * Guard: a per-send token (repeat tap = "Already sent") and the
 * per-(CRM row, template) stamp — both checked under a document lock
 * before anything is sent.
 */
function sendInfoEmail(stagingRow, crmRow, sendToken, spreadsheetId) {
  var data = _libPrepareInfoEmailData_(stagingRow, crmRow, spreadsheetId);
  if (!data.ok) return data;
  var key = data.key;
  var rowGuardKey = 'MSCRM_SENT_EMAIL_' + Number(crmRow) + '_' + key.replace(/[^A-Za-z0-9]+/g, '_');
  var token = String(sendToken || '').trim();
  var tokenKey = token ? 'MSCRM_SEND_TOKEN_' + token.replace(/[^A-Za-z0-9_-]+/g, '_') : '';
  var lock = null;
  try {
    lock = LockService.getDocumentLock();
    if (!lock.tryLock(15000)) return { ok: false, error: 'Another send is already in progress — wait a moment, check Sent mail, and only try again if nothing went out.' };
    var props = PropertiesService.getDocumentProperties();
    if (tokenKey && props.getProperty(tokenKey)) {
      return { ok: true, sent: true, message: 'Already sent to ' + data.to + ' (subject: ' + data.subject + ') — this was a repeat Send, so no second copy was sent.' };
    }
    var already = props.getProperty(rowGuardKey);
    if (already) return { ok: false, error: 'This email was already sent on ' + already + '. Use the email dialogue in the sheet to send it again.' };
    var sender = _libSenderDetails_(spreadsheetId);
    var bcc = sender.email || '';
    try { if (!bcc) bcc = Session.getActiveUser().getEmail() || ''; } catch (_) {}
    var opts = { htmlBody: data.html };
    if (bcc) opts.bcc = bcc;
    var draft;
    try { draft = GmailApp.createDraft(data.to, data.subject, _libPlainTextFromHtml_(data.html), opts); }
    catch (err) { return { ok: false, error: 'Could not create the Gmail draft: ' + err.message }; }
    try { draft.send(); }
    catch (err) { return { ok: false, error: 'Draft created but could not be sent: ' + err.message }; }
    var stamp = _libFormatDateTime_(new Date());
    if (tokenKey) props.setProperty(tokenKey, stamp);
    props.setProperty(rowGuardKey, stamp);
    return { ok: true, sent: true, message: 'Sent to ' + data.to + ' (subject: ' + data.subject + ') from template "' + key + '"' + (bcc ? ', with a copy to ' + bcc + '.' : '.') };
  } finally {
    if (lock) { try { lock.releaseLock(); } catch (_) {} }
  }
}
