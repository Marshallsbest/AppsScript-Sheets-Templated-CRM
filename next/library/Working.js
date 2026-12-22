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
 * @function seedTemplateLinks
 * @description Seeds/compacts the Template Links table (Settings W:Z): one Brand | Key | Link | Subject row per brand template key, existing rows (and their links) preserved and compacted up from row 2, missing rows added with a default subject.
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
  sh.getRange(2, 23, scanLast - 1, 4).getValues().forEach(function (r) {
    if (_norm_(r[0]) && _norm_(r[1])) {
      var k = _key_(r[0]) + '|' + _key_(r[1]);
      if (!existing[k]) {
        existing[k] = true;
        existingRows.push([r[0], r[1], r[2], r[3]]);
      }
    }
  });
  getBrands(ss.getId()).forEach(function (brand) {
    TEMPLATE_KEYS.forEach(
      function (key) {
        if (!existing[_key_(brand) + '|' + _key_(key)]) {
          existingRows.push([brand, key, '',
            subjectForKey(brand, key)]);
        }
      });
  });
  if (existingRows.length) {
    sh.getRange(2, 23, existingRows.length, 4)
      .setValues(existingRows);
    var clearFrom = 2 + existingRows.length;
    if (scanLast >= clearFrom) {
      sh.getRange(clearFrom, 23, scanLast - clearFrom + 1, 4)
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

/* -------- Taking a lead (brand-page checkbox) -------- */
/**
 * @function handleBrandPageEdit
 * @description Brand-page tick handler (bound onEdit forwards here): ticking column A copies the lead to the Action Dashboard queue (growing queue headers for extra fields), removes it from the feeder compiler into Already Added, and shifts the checkbox/status cells up so they stay with their leads.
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

  var dash = _ensureSheet_(ss, 'Action Dashboard');
  if (!_queueHeaderRow_(dash)) buildDashboardForm(ss);
  var qRow = _queueHeaderRow_(dash);
  var dashHeaders = dash.getRange(qRow, 1, 1,
    dash.getLastColumn()).getValues()[0]
    .map(function (h) { return String(h || '').trim(); })
    .filter(Boolean);
  var missing = pageHeaders.filter(function (h) {
    return dashHeaders.indexOf(h) < 0;
  });
  if (missing.length) {
    dash.getRange(qRow, dashHeaders.length + 1, 1, missing.length)
      .setValues([missing]).setFontWeight('bold');
    dashHeaders = dashHeaders.concat(missing);
  }
  var record = dashHeaders.map(function (h) {
    return rec[h] != null ? rec[h] : '';
  });
  dash.getRange(Math.max(dash.getLastRow(), qRow) + 1, 1, 1,
    dashHeaders.length).setValues([record]);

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
 * @function getQueue
 * @description Returns the calling queue for the sidebar/web app: Action Dashboard queue records (each with its dashboardRow), brand list, dropdown lists, and template keys.
 * @param {string} spreadsheetId  ID of the spreadsheet (from the bound wrapper)
 * @returns {QueueResult} { items, brands, lists, templateKeys }
 */
function getQueue(spreadsheetId) {
  var ss = _ss_(spreadsheetId);
  var dash = _sheet_(ss, 'Action Dashboard');
  /** @type {QueueItem[]} */
  var items = [];
  if (dash) {
    var qRow = _queueHeaderRow_(dash);
    var qHeaders = qRow ? dash.getRange(qRow, 1, 1,
      dash.getLastColumn()).getValues()[0]
      .map(function (h) { return String(h || '').trim(); }) : [];
    var map = _headerMap_(qHeaders);
    var qRows = (qRow && dash.getLastRow() > qRow)
      ? dash.getRange(qRow + 1, 1, dash.getLastRow() - qRow,
          Math.max(dash.getLastColumn(), 1)).getValues() : [];
    qRows.forEach(function (r, i) {
      if (!_norm_(r[map['Customer Number']])) return;
      var rec = /** @type {QueueItem} */ ({ dashboardRow: qRow + 1 + i });
      Object.keys(map).forEach(function (h) {
        rec[h] = String(r[map[h]] || '');
      });
      items.push(rec);
    });
  }
  return {
    items: items,
    brands: getBrands(spreadsheetId),
    lists: {
      status: getList(spreadsheetId, 'Status options'),
      followUp: getList(spreadsheetId, 'Follow-up options'),
      newStatus: getList(spreadsheetId, 'New Status options'),
      info: getList(spreadsheetId, 'Info to be sent'),
      industries: getList(spreadsheetId, 'Industries')
    },
    templateKeys: TEMPLATE_KEYS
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
  if (payload.dashboardRow) {
    var dash = _sheet_(ss, 'Action Dashboard');
    if (dash && payload.dashboardRow <= dash.getLastRow()) {
      dash.deleteRow(payload.dashboardRow);
    }
  }
  return { ok: true, crmRow: targetRow, booking: booking };
}

/* -------- Email: per-brand template + alias -------- */
/**
 * @function templateRowFor
 * @description Looks up one Template Links row (Settings W:Z) by brand and template key.
 * @param {string} spreadsheetId  ID of the spreadsheet (from the bound wrapper)
 * @param {string} brand  brand name
 * @param {string} key  template key
 * @returns {TemplateLink|null} { brand, key, link, subject }, or null
 */
function templateRowFor(spreadsheetId, brand, key) {
  var ss = _ss_(spreadsheetId);
  var sh = _sheet_(ss, SETTINGS_SHEET);
  if (!sh) return null;
  var last = Math.max(sh.getLastRow(), 2);
  var rows = sh.getRange(2, 23, last - 1, 4).getValues();
  for (var i = 0; i < rows.length; i++) {
    if (_key_(rows[i][0]) === _key_(brand) &&
        _key_(rows[i][1]) === _key_(key)) {
      return { brand: _norm_(rows[i][0]), key: _norm_(rows[i][1]),
               link: _norm_(rows[i][2]), subject: _norm_(rows[i][3]) };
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
        return (url && clean && url !== clean)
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
 * @description Finds where added text goes in a template: after the MS-CRM:INSERT marker comment when the template carries one; otherwise after the table row holding the first (header) image; otherwise after the first heading; otherwise just inside the body. Returns a character index into the HTML.
 * @param {string} html  template HTML (placeholders already filled)
 * @returns {number} insertion index
 */
function _emailInsertPoint_(html) {
  var marker = '<!-- MS-CRM:INSERT -->';
  var at = html.indexOf(marker);
  if (at >= 0) return at + marker.length;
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
  if (!_norm_(text)) return '';
  var paras = _textToHtml_(/** @type {string} */ (text)); // non-blank, checked above
  var opens = (headerHtml.match(/<table\b/gi) || []).length;
  var closes = (headerHtml.match(/<\/table>/gi) || []).length;
  if (opens > closes) {
    return '<tr><td style="padding:20px 32px 4px;">' +
      paras + '</td></tr>';
  }
  return '<div style="max-width:600px;margin:0 auto;' +
    'padding:20px 32px 4px;">' + paras + '</div>';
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
 * @function prepareEmail
 * @description Prepares a per-brand template email for a lead: subject from Template Links (or the default), body from the linked Drive template file when set, otherwise the built-in fallback, placeholders filled from the lead and Settings, sender chosen by the lead brand alias.
 * @param {string} spreadsheetId  ID of the spreadsheet (from the bound wrapper)
 * @param {string} brand  brand name (follows the lead)
 * @param {string} key  template key
 * @param {LeadRecord} lead  lead record keyed by CRM field
 * @param {EmailOptions} [opts]  dialogue edits for this send only: { editedText, addedText, subject } — editedText replaces the template body text (below the header), addedText is inserted after the header image/intro header, subject overrides the template subject. The stored template is never changed.
 * @returns {PreparedEmail} { to, from, subject, htmlBody, textBody, editableText, brand, key }
 */
function prepareEmail(spreadsheetId, brand, key, lead, opts) {
  opts = opts || {};
  lead = lead || {};
  var settings = getSettings(spreadsheetId);
  var row = templateRowFor(spreadsheetId, brand, key) ||
    { subject: subjectForKey(brand, key), link: '' };
  /** @type {PlaceholderValues} */
  var values = {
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
  var body = '';
  if (row.link) {
    var fileId = _idFromUrl_(row.link) ||
      (row.link.match(/[-\w]{25,}/) || [])[0];
    if (fileId) {
      body = DriveApp.getFileById(fileId).getBlob()
        .getDataAsString();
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
  var finalHtml = headerHtml +
    _wrapInsertedText_(opts.addedText, headerHtml) + bodyHtml;
  return {
    to: /** @type {string} */ (lead['Email'] || ''),
    from: values.SENDER_EMAIL,
    subject: _norm_(opts.subject) ||
      _fillPlaceholders_(row.subject, values),
    htmlBody: finalHtml,
    textBody: _htmlToText_(finalHtml),
    editableText: editableText,
    brand: brand, key: key
  };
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
 * @function sendEmail
 * @description Sends a prepared per-brand template email via Gmail (alias From when verified), blocking duplicate sends by send token.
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
  var draft = prepareEmail(spreadsheetId, brand, key, lead, opts);
  if (!draft.to) return { ok: false, message: 'Lead has no email.' };
  /** @type {GoogleAppsScript.Gmail.GmailAdvancedOptions} */
  var options = { htmlBody: draft.htmlBody,
                  name: getSetting(spreadsheetId, 'USER_FULLNAME') };
  var aliases = GmailApp.getAliases();
  if (aliases.map(_key_).indexOf(_key_(draft.from)) >= 0) {
    options.from = draft.from;
  }
  GmailApp.sendEmail(draft.to, draft.subject,
    draft.textBody, options);
  if (sendToken) props.setProperty(tokenKey, new Date().toISOString());
  return { ok: true, to: draft.to, from: options.from || draft.from,
           subject: draft.subject };
}
/**
 * @function listAliases
 * @description Lists the Gmail Send-mail-as aliases available to the account, for the setup dialogue.
 * @returns {string[]} alias email addresses
 */
function listAliases() { return GmailApp.getAliases(); }

/**
 * @function prepareWorking
 * @description Bound-callable working-sheet preparation on open: seeds working spreadsheets/Settings and Template Links.
 * @param {string} spreadsheetId  ID of the spreadsheet (from the bound wrapper)
 * @returns {OkResult} { ok }
 */
function prepareWorking(spreadsheetId) {
  var ss = _ss_(spreadsheetId);
  setupWorkingTabs(ss);
  seedTemplateLinks(ss);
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
 * @description Builds the Action Dashboard call form from the Dashboard Header Location table (header at its Location, value cell in the Field Position direction, checkboxes/dropdowns applied), preserving existing queue records and rebuilding the call queue below the form. Fields with no cell location, or colliding with another field value cell, are skipped and reported.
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
  var queueRow = maxRow + 3;
  // Clear form + old queue area, then rebuild.
  dash.getRange(1, 1, Math.max(dash.getLastRow(), queueRow),
    Math.max(dash.getLastColumn(), queueHeaders.length))
    .clearContent().clearDataValidations();
  var checkboxFields = getList(ss.getId(), 'Checkbox fields');
  /** @type {Object.<string, string>} */
  var dropdowns = {
    'Status': 'Status options',
    'Follow-up': 'Follow-up options',
    'New Status': 'New Status options',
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
      .setBackground('#e8e0d0');
    var vRow = e.pos.row + (e.direction === 'DOWN' ? 1
      : e.direction === 'UP' ? -1 : 0);
    var vCol = e.pos.col + (e.direction === 'RIGHT' ? 1
      : e.direction === 'LEFT' ? -1 : 0);
    if (vRow >= 1 && vCol >= 1) {
      var value = dash.getRange(vRow, vCol);
      value.setBackground('#ffffff')
        .setBorder(true, true, true, true, false, false);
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
  // Queue below the form.
  dash.getRange(queueRow - 1, 1).setValue('Call queue')
    .setFontWeight('bold').setFontSize(12);
  dash.getRange(queueRow, 1, 1, queueHeaders.length)
    .setValues([queueHeaders]).setFontWeight('bold');
  if (queueRecords.length) {
    dash.getRange(queueRow + 1, 1, queueRecords.length,
      queueHeaders.length).setValues(queueRecords);
  }
  dash.setFrozenRows(0);
  return { ok: true, placed: placed, skipped: skipped,
           queueRow: queueRow, queued: queueRecords.length };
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
