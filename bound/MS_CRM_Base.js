/**
 * @file CRM transfer engine (Google Apps Script).
 * Purpose: move leads from contributor sheets through the Action
 * Dashboard form into the CRM master sheet, and mirror CRM into
 * CRM SYNC automatically on every Dashboard save (BG, Nov 2, 2026),
 * and on demand from Manual Operations. The form is the only place client data is
 * added or edited; CRM is the store; CRM SYNC is a separate
 * manual mirror.
 * Flow: Meta Leads -> Action Dashboard -> CRM -> CRM SYNC.
 * Standing rules: FIELD MAP is the only mapping source, first
 * row wins on duplicates; nothing syncs to CRM without explicit
 * approval; the form is the only place client data is added or
 * edited; simple triggers cannot show UI or touch Calendar.
 */

/**
 * ============================================================
 *  CRM - Dynamic Data Model & Transfer Engine
 *  Kept copy, maintained by Alfred - current version 2026-10-29-AD
 *  Install: paste over the SAME file in the Apps Script editor,
 *  Save, reload the spreadsheet. Syntax-checked only, never run
 *  against a live sheet from here.
 *
 *  WHAT IT DOES, IN SHORT:
 *    Meta Leads -> Action Dashboard form -> CRM -> CRM SYNC.
 *    The form is the ONLY place client data is added or edited;
 *    CRM is the store; CRM SYNC is a separate manual mirror.
 *    Tick a lead to load it, save the form to CRM, reload a CRM
 *    row to edit it. Nothing syncs automatically.
 *
 *  FIXES + CHANGES, IN SHORT (all Oct 27, 2026):
 *    - Transfers map fields into the DESTINATION's own words
 *      (FIELD MAP sheet only). Before, only Email
 *      survived a transfer; every other field was silently lost.
 *    - "Send Checked Meta Leads to Action Dashboard" really
 *      sends to the Dashboard now (it used to send to CRM).
 *    - Checkbox routing accepts all three header names; view
 *      pushes merge instead of deleting and rewriting (ticks
 *      used to be wiped); empty records no longer make blank
 *      rows; onEdit errors log sheet + row instead of vanishing.
 *    - New rows land on the first row with no real customer
 *      data, not the bottom (Status placeholders used to
 *      inflate the last row); setup pre-fills only rows that
 *      already hold a customer.
 *    - Arrange Checkbox Columns: moveColumns takes its
 *      destination in PRE-move coordinates (was passed
 *      post-move numbers, so every move threw).
 *    - Form layout replaced the grid: single-record form, 5
 *      blocks (rows 1-2, 4-5, 9-10, 12-13, 15-16), address
 *      stack G6:H8, "Address" title G3, merged "Additional
 *      Quick notes" title B8:D8, New Status = Stage renamed.
 *    - Tick-to-load + form save: any checkbox->Dashboard sheet
 *      is a lead source; phone cleansed to digits on first
 *      lead load only; save upserts (remembered row, Email,
 *      Name); snapshot dirty-checking (menu loads ask discard
 *      / save-first / cancel; a tick on a dirty form refuses
 *      and stays checked).
 *    - Menu slimmed to 5 daily items + grouped actions submenus
 *      (Setup / Lead / Sync / Follow-up / Mapping) + a Menu
 *      help sidebar describing all 24 items.
 *    - Grey scheme: whole sheet light grey, form cells white,
 *      soft grey borders - all read from the Setup sheet.
 *    - Setup sheet: user-editable colors, all three dropdown
 *      lists, and Your details (name, phone, email, company)
 *      for the email templates to use when they are built.
 *    - Hardcoded FIELD_ALIASES deleted entirely: the FIELD MAP
 *      sheet is now the ONLY mapping source (refresh seeds
 *      exact matches, the rest stay blank until you fill
 *      them). Nothing hidden, nothing guessed.
 *    - Checkbox + form labels de-hardcoded: runtime reads
 *      field names from the live header cells, checkbox-ness
 *      from the cell's own validation, and checkbox names
 *      from the Setup sheet header 'Checkbox fields' (wherever
 *      that column sits - Luke moved it from J to M); an
 *      unnamed checkbox slot shows
 *      "Future Use".
 *    - Follow-ups: pick a delay, date/time computes at once;
 *      calendar events from the menu or an installable trigger
 *      (simple triggers cannot touch Calendar; the calendar
 *      reminder IS the timer).
 *    - Sequenced call notes: the FIELD MAP rows are the source
 *      of truth - a Dashboard header mapped to the same CRM
 *      header more than once is a sequence, in row order.
 *      Saving writes the note into the first empty call slot
 *      (with its Date pair from Call time, else now), never
 *      overwrites a filled slot, re-saving an unchanged note
 *      stays put, and loading a client always leaves the form
 *      note cell empty. New Status is NOT advanced by call
 *      count (still undecided).
 *    - Form layout rebuilt again (Luke rearranged by hand):
 *      block 1 rows 1-2 (Status, Full name, Company Name,
 *      Phone, Email, Position, Intent), block 2 rows 4-5
 *      (Call time, Outcome, Next Action, Follow-up,
 *      Follow-up date/time, New Status, Notes), Log Time
 *      button row 6, address as a plain block rows 8-9
 *      (City, Provionce, Street Address - the vertical stack
 *      is gone), "Additional Quick notes" title row 11,
 *      checkbox blocks rows 12-13, 15-16, 18-19. logCallTime
 *      now finds Call time by its live header instead of
 *      assuming row 1 (the old lookup threw "Call time header
 *      not found in row 1" on the new layout).
 *    - City + Provionce concatenation (Luke): when FIELD MAP
 *      sends both form fields to the SAME CRM field, the save
 *      joins them ("City, Province", blanks skipped) instead
 *      of the second overwriting the first, and a load splits
 *      the joined value back into the two cells. Street
 *      Address rides the normal FIELD MAP path to CRM; sync
 *      to CRM SYNC is governed by FIELD MAP column D alone
 *      (blank = does not sync), so only City/Province syncs
 *      when that is how the MAP is filled.
 *    - New Status auto-advance (Luke, DECIDED - was parked):
 *      one completed call (Date slot AND Notes slot both
 *      filled) advances New Status one stage, on the next CRM
 *      load and on save. 1 call -> Initial Contact, 2 -> Info
 *      Sent, 3 -> Pricing sent, 4 -> Online account Set,
 *      5 -> First Order. Regular Client is NEVER automatic.
 *      Never moves backward: a manually higher stage is kept.
 *    - Previous notes display (Luke adds the field himself):
 *      when the form carries a header reading "Previous
 *      notes", a CRM load fills the cell beneath it with the
 *      client's past call notes; Reset clears it. Display
 *      only - keep it OUT of FIELD MAP. Safe spot is row 21
 *      or below: rows 1-19 are wiped by setup/repair.
 *    - Routing Direction (Luke, Setup sheet notes coded in
 *      respectively): "Just Arrived" is set on a row's FIRST
 *      arrival in CRM from a form save (appends only);
 *      "Send to Dashboard" on a CRM row loads that row into
 *      the form via onEdit and the cell becomes "Sent to
 *      Dashboard"; "Send To CRM Sync" runs the existing
 *      CRM -> CRM SYNC mirror via onEdit and the cell
 *      becomes "Sent 2 Sync". A dirty form is never
 *      overwritten by a trigger: the cell reverts and the
 *      menu load (save-first) is the way through.
 *    - Checkbox list by header name (Luke, Oct 27 night):
 *      the checkbox names are now read from the Setup sheet
 *      column whose row-1 header reads 'Checkbox fields',
 *      not from a fixed column letter, so moving the list
 *      (J -> M) no longer silently reverts to the seed list.
 *      ensureSetupSheet only seeds column J when no
 *      'Checkbox fields' header exists anywhere in row 1.
 *    - Setup tables by header name, completed (same night):
 *      the Status, Follow-up and New Status lists, the Your
 *      details table and the colors are now found by their
 *      header/label text too, and their seeds top up the moved
 *      table in place instead of recreating it at its old
 *      column. Column letters are no longer load-bearing
 *      anywhere on the Setup sheet.
 *    - Past notes display (Luke, Oct 27 night): the display
 *      cell is now found under a header reading "Past Notes"
 *      as well as "Previous notes" - Luke titled his field
 *      "Past Notes" at G8, which the old exact match missed,
 *      so the box stayed empty. Every CRM load into the form
 *      (menu or Routing Direction trigger) fills it with all
 *      five CRM note slots, oldest first; saves never touch
 *      the old slots (a new note goes to the first empty slot,
 *      and the display cell itself is never written to CRM).
 *    - Status "Save to CRM" now visibly saves (Luke, Oct 28):
 *      the trigger was already wired but ran fully silent and
 *      left Status stuck on "Save to CRM", so it looked dead
 *      and could not fire twice. The trigger now resets
 *      Status to the first non-trigger list entry, refreshes
 *      the snapshot, and reports the outcome in a best-effort
 *      toast (a blocked toast never breaks the save).
 *    - Batching (Luke, Oct 28): the form hot paths read the
 *      whole 19x8 form grid in one call and write one
 *      setValues per value row, instead of one round trip
 *      per cell - a Meta Leads tick drops from ~240 sheet
 *      calls to roughly 35-40. Behaviour is unchanged: loads
 *      still leave unmapped fields alone, clears still
 *      blank checkboxes to false, the City/Provionce split
 *      still applies, and the snapshot still compares the
 *      same record.
 *    - Dead code removed (Luke, Oct 28): _getSetupList (the
 *      positional reader superseded by _getSetupListByHeader),
 *      _getSetupDetail (planned for email templates, but
 *      nothing calls it - re-add it if templates resume),
 *      _isFormCheckboxCell (orphaned by the batching -
 *      callers now read grid validations), ACTION_FORM_LAST_ROW
 *      (nothing reads it). No duplicate function definitions
 *      exist; the sync trio (syncCRMtoCRMSync /
 *      _silentSyncCRMtoAllViews / syncAllViewsFromCRM) was
 *      reviewed and kept - single view vs all views,
 *      alerting vs silent, so they are not duplicates.
 *    - Past Notes label survives setup (Luke, Oct 28):
 *      a fresh setup wiped the whole sheet, so the Past Notes
 *      header had to be retyped afterwards. Setup now stashes
 *      the label (exact text + position) before the wipe and
 *      puts it back at the end, but only where its cell came
 *      out empty - a rebuilt block header always wins. The
 *      value beneath stays empty until the next CRM load
 *      refills it. Repair already carried the label (its
 *      8-column block rows), so this is fresh-setup only.
 *    - Follow-up delays now come from the Setup sheet (Luke,
 *      Oct 28): the numbers beside the Follow-up options list
 *      (same row, next column, hours:minutes:seconds) are the
 *      deferral each label's calculation uses - edit a number
 *      to change that option's delay, wherever the list sits.
 *      The column counts only when its top cell is blank or
 *      names hours/duration/delay, so a neighbouring table is
 *      never misread. When the sheet carries no numbers at
 *      all, the hardcoded durations are the fallback; a label
 *      with no number beside it (in a sheet that has numbers)
 *      gets no automatic date - type it by hand, as before.
 *      Fresh sheets seed the standard numbers (blanks only).
 *    - Form clears itself after a successful save (Luke,
 *      Oct 28): the saved form is wiped clean for the next
 *      lead, exactly like Reset form - values emptied,
 *      remembered CRM row forgotten, snapshot cleared. The
 *      pointer and snapshot MUST go too, or the next save
 *      would update the just-saved row and the empty form
 *      would read as dirty and block the next lead tick.
 *      Skipped when a call note was dropped (all slots full)
 *      so the note is not lost; skipped on a failed save so
 *      the form stays for fixing and retrying. Menu alert
 *      notes the clear; Status-trigger toast unchanged.
 *    - Blank-row append bug fixed (Luke, Oct 28): a first
 *      save of a brand-new client reported success and
 *      cleared the form but wrote a BLANK row - the log gave
 *      it away ("added as a new CRM row" with no number).
 *      _getDestHeaderToCrmMap only knew FIELD MAP
 *      contributor/view sheets, so for dest 'CRM' (the
 *      master, which has no FIELD MAP source column) it
 *      returned an empty map and _appendRecords wrote
 *      nothing into the row; the re-search then found
 *      nothing, so no number, no routing flag, no note.
 *      A registry-role 'master' destination now
 *      identity-maps its headers. Updates were never
 *      affected (they use the header index, not FIELD MAP).
 *      Recovery: re-tick the lead and save again; the blank
 *      rows left behind are effectively empty and get reused
 *      by future appends.
 *    - Flexible mapping (Luke, Oct 28): 5th-call date fixed -
 *      a Date row mapped from Call time now counts as its
 *      slot's date row, and paired date headers are stripped
 *      from the generic record, so the call date lands in the
 *      slot the note lands in (it leaked into Date (5th Call)*
 *      via last-wins Call time). Salon Name fixed - duplicate
 *      source headers now resolve FIRST row wins (was last
 *      wins, silently stealing Company Name into Brand).
 *      FIELD MAP cells are now live references: Link FIELD MAP
 *      to live headers (Mapping actions, and at the end of
 *      every Refresh) turns values into formulas pointing at
 *      the real header cells, CRM column included - one source
 *      of truth is the sheet headers. Register field from
 *      selected cell (Mapping actions) writes a name into the
 *      selected header cell, adds the CRM header when missing,
 *      and adds/updates the FIELD MAP row with live references.
 *    - Address block widened (Luke, Oct 28): row 8 was defined
 *      3 fields wide (City, Provionce, Street Address) while
 *      the sheet runs 6 wide, so Postal/Zip (D8) and Country
 *      (E8) sat outside the defined block: Link could not find
 *      them (left as typed values) and the form record never
 *      carried them. The block is now 6 fields (adds Postal/Zip,
 *      Country, City & Province); Past Notes (G8) stays outside
 *      on purpose - display-only, never a record field.
 *    - Client data model log (Luke, Oct 28): Log client data
 *      model (JSON) menu item logs the current form's client
 *      data as pretty JSON to the execution log (script
 *      version, timestamp, source, CRM row pointer, full
 *      CRM-keyed record) for backend double-checking. v1 logs
 *      the record; when the Customer model lands, this logs
 *      that object instead. Slot placement is NOT previewed:
 *      it is save-time logic and a preview could disagree.
 *
 *  ARCHITECTURE (unchanged):
 *    - CRM sheet is the MASTER client record (source of truth).
 *    - Contributor sheets (Meta Leads, Action Dashboard, etc.)
 *      each have fields that CAN map into a CRM record.
 *    - View sheets (CRM SYNC, Action Dashboard) receive only the
 *      subset of CRM fields their own headers define.
 *    - ALL schemas are discovered LIVE from sheet headers at
 *      runtime - adding/removing a column is all you need to do.
 *    - Field-mapping toggles (enabled/disabled) are stored in
 *      Script Properties so they persist across runs and can be
 *      flipped without touching this file.
 * ============================================================
 *
 *
 * --------------------------------------------------------------
 *  SECTION 1 : SHEET REGISTRATION
 *
 *  Register every sheet here. New sheets can be added with a
 *  single entry.  "role" is one of:
 *    'master'           - CRM (the canonical client record store)
 *    'contributor'      - feeds data INTO the master
 *    'contributor-view' - contributes TO master AND receives a view FROM master
 *    'view'             - receives a SUBSET of master data
 * --------------------------------------------------------------
 *
 */
const SHEET_REGISTRY = {
  'CRM': {
    role       : 'master',
    headerRow  : 1,
    dataStartRow: 2,
  },
  'Meta Leads': {
    role        : 'contributor',
    headerRow   : 1,       // row 1 = form field keys, which act as the headers
    dataStartRow: 2,       // first data row. NOTE: if row 2 in your sheet is a
                           // second key row rather than data, change this to 3.
  },
  'Canadian Leads': {
    role        : 'contributor',
    headerRow   : 1,
    dataStartRow: 2,
  },
  'American Leads': {
    role        : 'contributor',
    headerRow   : 1,
    dataStartRow: 2,
  },
  'Trade show leads': {
    role        : 'contributor',
    headerRow   : 1,
    dataStartRow: 2,
  },
  'Customer Leads': {
    role        : 'contributor',
    headerRow   : 1,
    dataStartRow: 2,
  },
  'Action Dashboard': {
    role        : 'contributor-view',  // contributes TO master AND receives a view FROM master
    headerRow   : 1,
    dataStartRow: 2,
  },
  'CRM SYNC': {
    role        : 'view',
    headerRow   : 1,
    dataStartRow: 2,
  },
};


/**
 * --------------------------------------------------------------
 *  SECTION 2 : (REMOVED - Oct 27, 2026, at Luke's direction)
 *
 *  This section used to hold FIELD_ALIASES, a hardcoded map of
 *  source headers to CRM headers. It is GONE, on purpose: a
 *  hardcoded map is a second, invisible mapping source, and it
 *  threw wrenches whenever the sheets changed. The FIELD MAP
 *  sheet is now the ONLY mapping source - every mapping is a
 *  visible cell in that sheet, generated from the live headers
 *  by "Refresh FIELD MAP Sheet" (exact matches seeded, the
 *  rest blank for you to fill). To map a field, type the source
 *  sheet's header into that CRM field's row. No code needed,
 *  and nothing hidden.
 * --------------------------------------------------------------
 */


/**
 * --------------------------------------------------------------
 *  SECTION 2B : CHECKBOX FIELD NAMES (SEED VALUES ONLY)
 *
 *  Oct 27, 2026 (Luke): checkbox names are NOT hardcoded
 *  anymore. The live list lives in the Setup sheet, column J
 *  ("Checkbox fields"), and setup writes those names into the
 *  form's checkbox headers. The list below is only the SEED:
 *  it fills column J when the Setup sheet is created, and it is
 *  the fallback when the Setup sheet is missing. Runtime never
 *  reads names from here - it reads the form's own header cells
 *  for names, and the value cell's checkbox validation to tell
 *  a checkbox from a plain cell. Retype a checkbox header on
 *  the form and the code follows the new name (add its FIELD
 *  MAP row so the tick still reaches CRM). A checkbox slot
 *  with no name shows "Future Use".
 *
 *  CHANGING NAMES LATER: edit the 'Checkbox fields' list, re-run setup for
 *  the form headers (fresh rebuild), and put the new names in
 *  FIELD MAP. Nothing else changes. A tick only reaches CRM if
 *  the CRM sheet has a column for that field (same header text,
 *  or a FIELD MAP row).
 * --------------------------------------------------------------
 */

const DEFAULT_CHECKBOX_FIELDS = [
  'Wants samples',
  'Wants retail stock',
  'Uses in treatments',
  'Interested: Daily Essentials Kit',
  'Interested: Groom + Zoom',
  'Wants training',
  'Wants price list',
  'Follow-up booked'
];


/**
 * --------------------------------------------------------------
 *  SECTION 2C : FOLLOW-UP SCHEDULING CONFIG
 *
 *  The "Follow-up" dropdown on the Action Dashboard. Picking an
 *  option writes the computed date/time into "Follow-up date/time"
 *  at once, so while on the phone you just pick "Callback in
 *  3 days" instead of typing a date.
 *
 *  "Callback tomorrow" means same time tomorrow. "Custom date/time"
 *  leaves the date/time cell alone for manual entry. "-- None --"
 *  clears the date/time cell.
 *
 *  The deferral for each option comes from the numbers beside
 *  the Follow-up options list on the Setup sheet (same row,
 *  next column, hours:minutes:seconds) - edit a number to
 *  change that option's delay. When the Setup sheet carries
 *  no numbers at all, the hardcoded FOLLOW_UP_DURATIONS_MS
 *  below is the fallback; a label with no number beside it
 *  (in a sheet that has numbers) gets no automatic date -
 *  type it by hand, as "Custom date/time" always has.
 *
 *  CALENDAR_NAME: '' = your default Google Calendar. Set it to a
 *  calendar name (exact text) to use that calendar instead.
 *  "Calendar event ID" holds the created event's ID (hidden by
 *  setup) so the same follow-up is never booked twice.
 * --------------------------------------------------------------
 */

const FOLLOW_UP_OPTIONS = [
  '-- None --',
  'Callback in 2 hours',
  'Callback tomorrow',
  'Callback in 3 days',
  'Callback in 1 week',
  'Callback in 2 weeks',
  'Follow-up in 30 days',
  'Custom date/time'
];

/**
 * Milliseconds from "now" for each relative option - the
 * FALLBACK when the Setup sheet carries no durations beside
 * the Follow-up options list (see _getFollowUpDurations).
 */
const FOLLOW_UP_DURATIONS_MS = {
  'Callback in 2 hours'  : 2 * 60 * 60 * 1000,
  'Callback tomorrow'    : 24 * 60 * 60 * 1000,
  'Callback in 3 days'   : 3 * 24 * 60 * 60 * 1000,
  'Callback in 1 week'   : 7 * 24 * 60 * 60 * 1000,
  'Callback in 2 weeks'  : 14 * 24 * 60 * 60 * 1000,
  'Follow-up in 30 days' : 30 * 24 * 60 * 60 * 1000
};

/**
 * Deferral times seeded beside the Follow-up options list on a
 * fresh Setup sheet, as fractions of a day (so 2/24 displays
 * as 2:00:00 with the [h]:mm:ss format). null = no number.
 */
const FOLLOW_UP_DURATION_DAYS = [0, 2 / 24, 1, 3, 7, 14, 30, null];

const FOLLOW_UP_COL        = 'Follow-up';
const FOLLOW_UP_DATETIME_COL = 'Follow-up date/time';
const FOLLOW_UP_EVENT_ID_COL = 'Calendar event ID';
const FOLLOW_UP_EVENT_MINUTES = 30;   // length of a callback event
const FOLLOW_UP_REMINDER_MINUTES = 30; // popup reminder before it (= the timer)
const CALENDAR_NAME = '';  // '' = default calendar


/**
 * --------------------------------------------------------------
 *  SECTION 3 : FIELD MAPPING TOGGLE STORE
 *
 *  Boolean flags control whether a contributor field is active.
 *  Stored in Script Properties so they survive re-deployments.
 *
 *  Key format: "MAPPING|<sourceSheet>|<sourceHeader>"
 *  Value     : "true" or "false"
 *
 *  Default (when no stored value exists) = ENABLED (true).
 * --------------------------------------------------------------
 */

/**
 * @function _mappingKey
 * @description Returns the Script Properties store key for a field mapping toggle.
 * @param {string} sourceSheetName  the source sheet's name
 * @param {string} sourceHeader     the header text in the source sheet
 * @returns {string}  the Script Properties key for the mapping toggle
 */
function _mappingKey(sourceSheetName, sourceHeader) {
  return 'MAPPING|' + sourceSheetName + '|' + sourceHeader;
}

/**
 * @function isMappingEnabled
 * @description Check whether a specific contributor field mapping is enabled.
 * Returns true by default (opt-out model: everything is active unless disabled).
 * @param {string} sourceSheetName  the source sheet's name
 * @param {string} sourceHeader     the header text in the source sheet
 * @returns {boolean}  true when the mapping is enabled (default when no toggle is stored)
 */
function isMappingEnabled(sourceSheetName, sourceHeader) {
  const props = PropertiesService.getScriptProperties();
  const val   = props.getProperty(_mappingKey(sourceSheetName, sourceHeader));
  return val === null ? true : val === 'true';
}

/**
 * @function setMappingEnabled
 * @description Enable or disable a contributor field mapping.
 *
 * @param {string}  sourceSheetName  e.g. 'Meta Leads'
 * @param {string}  sourceHeader     Exact header text in the source sheet
 * @param {boolean} enabled          false disables the mapping, true re-enables it
 */
function setMappingEnabled(sourceSheetName, sourceHeader, enabled) {
  PropertiesService.getScriptProperties().setProperty(
    _mappingKey(sourceSheetName, sourceHeader),
    enabled ? 'true' : 'false'
  );
  Logger.log(
    '[Toggle] ' + sourceSheetName + ' > "' + sourceHeader +
    '" = ' + (enabled ? 'ENABLED' : 'DISABLED')
  );
}

/**
 * @function setMappings
 * @description Bulk-set multiple field mappings at once.
 *
 * @param {Object} toggleMap  { sourceSheetName: { headerText: boolean } }
 *
 * Example:
 *   setMappings({
 *     'Meta Leads': { 'Occupation': false, 'Lead Source': true },
 *     'Action Dashboard': { 'Notes': false }
 *   });
 */
function setMappings(toggleMap) {
  Object.keys(toggleMap).forEach(function (sheet) {
    Object.keys(toggleMap[sheet]).forEach(function (header) {
      setMappingEnabled(sheet, header, toggleMap[sheet][header]);
    });
  });
}

/**
 * @function getMappingSnapshot
 * @description Returns a full snapshot of all current mapping states,
 * built from the live headers of every contributor sheet.
 *
 * @returns {Object}  { sheetName: { headerText: boolean } }
 */
function getMappingSnapshot() {
  const ss       = SpreadsheetApp.getActiveSpreadsheet();
  const snapshot = {};

  Object.keys(SHEET_REGISTRY).forEach(function (name) {
    const reg = SHEET_REGISTRY[name];
    if (reg.role !== 'contributor' && reg.role !== 'contributor-view') return;

    const sheet = ss.getSheetByName(name);
    if (!sheet) return;

    const headers = _readHeaderRow(sheet, reg.headerRow);
    snapshot[name] = {};
    headers.forEach(function (h) {
      if (h) snapshot[name][h] = isMappingEnabled(name, h);
    });
  });

  return snapshot;
}

/**
 * @function logMappingSnapshot
 * @description Prints the full mapping snapshot to the Apps Script Logger.
 * Run this from the editor to audit the current field toggle state.
 */
// BG (Nov 2, 2026): menu item removed per Luke's menu-review decisions; function kept.
function logMappingSnapshot() {
  Logger.log(JSON.stringify(getMappingSnapshot(), null, 2));
}


/**
 * --------------------------------------------------------------
 *  SECTION 4 : DYNAMIC SCHEMA ENGINE
 *
 *  Everything below reads live from the spreadsheet at runtime.
 *  No column indices are hardcoded.
 * --------------------------------------------------------------
 */

/**
 * @function _readHeaderRow
 * @description Reads the header row of a sheet and returns an array of
 * header strings (empty strings for blank cells).
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet      the sheet to read the header row from
 * @param {number}                             headerRow  1-based row number
 * @returns {string[]}  Array of header values indexed from 0 (= column A).
 */
function _readHeaderRow(sheet, headerRow) {
  const lastCol = sheet.getLastColumn();
  if (lastCol === 0) return [];
  return sheet
    .getRange(headerRow, 1, 1, lastCol)
    .getValues()[0]
    .map(function (v) { return String(v).trim(); });
}

/**
 * @function _headersToMap
 * @description Converts a header array into a lookup map.
 * @param {string[]} headers  the header array to convert into a lookup map
 * @returns {Object}  { 'Header Text': colIndex_1based }
 *   Duplicate headers: only the first occurrence is kept.
 */
function _headersToMap(headers) {
  const map = {};
  headers.forEach(function (h, i) {
    if (h && !(h in map)) map[h] = i + 1;
  });
  return map;
}

/**
 * @function getMasterSchema
 * @description Reads the master CRM schema (live from the CRM sheet header row).
 *
 * @returns {{ headers: string[], map: Object }}
 */
function getMasterSchema() {
  if (_bkCache && _bkCache.master) return _bkCache.master;
  const ss     = SpreadsheetApp.getActiveSpreadsheet();
  const reg    = SHEET_REGISTRY['CRM'];
  const sheet  = ss.getSheetByName('CRM');
  const headers = _readHeaderRow(sheet, reg.headerRow);
  return {
    headers : headers,
    map     : _headersToMap(headers),   // { headerText: col (1-based) }
  };
}

/**
 * @function _readRawRows
 * @description Reads all data rows from a sheet into an array of row-objects.
 * Each row-object is keyed by COLUMN INDEX (0-based) - not by header -
 * so no assumptions are made about the source shape.
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet         the sheet to read data rows from
 * @param {number}                             dataStartRow  1-based
 * @returns {Array<Array>}  Raw 2-D values array.
 */
function _readRawRows(sheet, dataStartRow) {
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow < dataStartRow || lastCol === 0) return [];
  return sheet
    .getRange(dataStartRow, 1, lastRow - dataStartRow + 1, lastCol)
    .getValues();
}

/**
 * @function _mapRowToMasterRecord
 * @description Converts a raw row (array of cell values) from a SOURCE sheet into a
 * CRM master record object, keyed by CRM header text.
 *
 * Only enabled field mappings are included.
 *
 * @param {Array}    rawRow           Single row from _readRawRows()
 * @param {string[]} sourceHeaders    Live header array from source sheet
 * @param {string}   sourceSheetName  the source sheet's name (for its mapping toggles)
 * @param {Object}   masterHeaderMap  Output of getMasterSchema().map
 * @returns {Object}  { 'CRM Header Text': value, ... }
 */
function _mapRowToMasterRecord(rawRow, sourceHeaders, sourceSheetName, masterHeaderMap) {
  // FIELD MAP sheet only: a source header maps to a CRM header
  // exactly when the FIELD MAP has that entry. No hardcoded
  // aliases, no silent exact-match fallback - if the entry is
  // not in the sheet, the field is unmapped and skipped.
  // BP: source-side multi-map - one source header writes to every
  // CRM field it claims in FIELD MAP, in row order. Per-CRM-field
  // first-seen-wins is preserved: a later source header claiming
  // an already-filled CRM field does not overwrite it.
  const aliasesMulti = _getLiveAliasesMulti()[_fieldMapSheetKey(sourceSheetName)] || {};
  const record  = {};

  sourceHeaders.forEach(function (srcHeader, colIdx) {
    if (!srcHeader) return;
    if (!isMappingEnabled(sourceSheetName, srcHeader)) return;

    const crmHeaders = aliasesMulti[srcHeader];
    if (!crmHeaders) return;

    crmHeaders.forEach(function (crmHeader) {
      if (crmHeader && masterHeaderMap[crmHeader] !== undefined) {
        if (record[crmHeader] === undefined || record[crmHeader] === '') {
          let v = rawRow[colIdx] !== undefined ? rawRow[colIdx] : '';
          if (crmHeader === 'Phone*') v = _cleansePhone(v);  // AN: bulk paths cleanse too (audit 3.3)
          record[crmHeader] = v;
        }
      }
    });
  });

  // BT (Nov 9, 2026): NAMES CAPITALISED ON IMPORT - a mapped
  // full/first/last name arrives capitalised (first letter of
  // each word), so the dashboard, CRM and emails all carry it.
  ['Customer Name *', 'First Name', 'Last Name'].forEach(function (k) {
    if (record[k]) record[k] = _capitaliseName(String(record[k]).trim());
  });
  // BS (Nov 6, 2026): NAME JOIN - a source row with First and/or
  // Last name but no full name gets its Customer Name * joined here,
  // so every import/load path carries it (First + ' ' + Last, or just
  // the part that exists). Only fills a blank - a mapped full name
  // (Meta full_name, Customer Full Name) is never overwritten.
  if (!String(record['Customer Name *'] || '').trim() && (record['First Name'] || record['Last Name'])) {
    record['Customer Name *'] = _joinFullName(
      String(record['First Name'] || '').trim(),
      String(record['Last Name'] || '').trim());
  }
  // LEAD SOURCE + BRAND (Oct 29, AB; Brand refined Oct 29,
  // AC): the CRM 'Lead Source' is always the sheet the lead
  // came from, overriding anything the field loop mapped. 'Brand'
  // fills from the salesperson's Setup brand only when the row
  // maps no Brand of its own (a source-mapped or form-picked
  // Brand wins). Guarded to non-empty records only: an
  // unmapped row must stay empty so the caller's skip-empty
  // logic (transferData FIX 5, the load warning) still works.
  if (Object.keys(record).length > 0) {
    const route = ROUTE_CONTROL[sourceSheetName];
    if (route && route.leadSource) record['Lead Source'] = route.leadSource;
    const setupBrand = _getSetupBrand();
    if (setupBrand && !record['Brand']) record['Brand'] = setupBrand;
  }

  return record;
}

/**
 * @function _getDestHeaderToCrmMap
 * @description [FIX 1 - the core fix] Builds the DESTINATION vocabulary map for
 * a sheet: { destinationHeader: crmHeader }.
 *
 * The FIELD MAP sheet is the ONLY source. A destination header
 * maps exactly when the FIELD MAP has an entry for it (the
 * refresh seeds exact matches, so same-word headers are covered
 * by visible cells, not by a hidden fallback). Headers with no
 * entry are unmapped and their values are skipped.
 *
 * The old code skipped this entirely and matched CRM record keys
 * directly against destination headers, which is why only "Email"
 * survived a trip to Action Dashboard.
 *
 * @param {string}   destSheetName  the destination sheet's name
 * @param {string[]} destHeaders    Live header array from the destination sheet
 * @returns {Object}  { 'Destination Header': 'CRM Header' }
 */
function _getDestHeaderToCrmMap(destSheetName, destHeaders) {
  const map = {};
  // MASTER SHEET (Luke, Oct 28): a master sheet's own headers
  // ARE the CRM headers - it has no FIELD MAP source column
  // (the FIELD MAP lists contributors and views only), so
  // without this the map came out empty and _appendRecords
  // wrote blank rows: the save reported success, the form
  // cleared, and no client appeared in CRM. Identity-map it.
  const reg = SHEET_REGISTRY[destSheetName];
  if (reg && reg.role === 'master') {
    destHeaders.forEach(function (h) { if (h) map[h] = h; });
    return map;
  }
  const liveForSheet = _getLiveAliases()[_fieldMapSheetKey(destSheetName)] || {};
  destHeaders.forEach(function (h) {
    if (h && liveForSheet[h] !== undefined) map[h] = liveForSheet[h];
  });
  return map;
}


/**
 * --------------------------------------------------------------
 *  SECTION 5 : WRITE ENGINE
 *
 *  Writes CRM master records into a destination sheet,
 *  placing each value under the column whose header matches.
 *  Destination shape is always read live, and the destination's
 *  own vocabulary is honoured (see _getDestHeaderToCrmMap).
 * --------------------------------------------------------------
 */

/**
 * @function _findNextDataRow
 * @description [FIX 7] Finds the NEXT RELEVANT (first effectively empty) data
 * row in a destination sheet, instead of getLastRow() + 1.
 *
 * Why this matters: setup validation and "-- In Progress --"
 * placeholders made getLastRow() report hundreds of rows, so new
 * arrivals landed at the very bottom of the sheet. A row counts
 * as FREE when it holds no real customer data. Ignored when
 * judging a row: checkbox columns (an untouched box reads as
 * false, which is not content), routing checkbox columns, and a
 * Status cell holding only the "-- In Progress --" placeholder.
 * Anything else non-blank - including a picked Follow-up - means
 * the row is in use.
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet          the destination sheet
 * @param {Object}                             reg            SHEET_REGISTRY entry for the sheet
 * @param {string[]}                           destHeaders    Live header array
 * @param {Object}                             destToCrm      Output of _getDestHeaderToCrmMap()
 * @param {string}                             destSheetName  the destination sheet's name
 * @returns {number}  1-based row number to write into
 */
function _findNextDataRow(sheet, reg, destHeaders, destToCrm, destSheetName) {
  const startRow = reg.dataStartRow;
  const lastRow  = sheet.getLastRow();
  if (lastRow < startRow) return startRow;

  const numCols = Math.max(sheet.getLastColumn() || 0, destHeaders.length);
  const rows = sheet.getRange(startRow, 1, lastRow - startRow + 1, numCols).getValues();

  // Columns whose values never count as content on their own:
  // any column carrying checkbox validations (unchecked boxes
  // read as false, and a lone tick is not a customer).
  const ignoredCols = {};
  try {
    const dvs = sheet.getRange(startRow, 1, lastRow - startRow + 1, numCols).getDataValidations();
    for (let c = 0; c < numCols; c++) {
      for (let r = 0; r < dvs.length; r++) {
        const dv = dvs[r][c];
        if (dv && dv.getCriteriaType() === SpreadsheetApp.DataValidationCriteria.CHECKBOX) { ignoredCols[c] = true; break; }
      }
    }
  } catch (_) {}
  ['ADD TO ACTIONS?', 'ADD TO CRM?', 'Routing Direction', 'Transfer data'].forEach(function (name) {
    const i = destHeaders.indexOf(name);
    if (i >= 0) ignoredCols[i] = true;
  });

  for (let r = 0; r < rows.length; r++) {
    let occupied = false;
    for (let c = 0; c < rows[r].length; c++) {
      if (ignoredCols[c]) continue;
      const v = rows[r][c];
      if (v === '' || v === null || v === undefined) continue;
      if (destHeaders[c] === 'Status' && v === '-- In Progress --') continue;
      occupied = true;
      break;
    }
    if (!occupied) return startRow + r;
  }
  return lastRow + 1;
}

/**
 * @function _appendRecords
 * @description Appends CRM master records to a destination sheet.
 * Each value is placed in the column whose header maps to the
 * record key - positional and vocabulary differences are handled
 * automatically. Destination columns with no matching record key
 * are left blank.
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} destSheet  the destination sheet to append to
 * @param {Object}                             destReg    SHEET_REGISTRY entry for the dest sheet
 * @param {Array<Object>}                      records    Array of { 'CRM Header': value } objects
 */
function _appendRecords(destSheet, destReg, records) {
  if (!records || records.length === 0) return;

  const destHeaders   = _readHeaderRow(destSheet, destReg.headerRow);
  const destToCrm     = _getDestHeaderToCrmMap(destSheet.getName(), destHeaders);
  const numDestCols   = Math.max(destSheet.getLastColumn() || 0, destHeaders.length);

  records.forEach(function (record) {
    // [FIX 7] First effectively empty row, not getLastRow() + 1.
    const nextRow = _findNextDataRow(destSheet, destReg, destHeaders, destToCrm, destSheet.getName());
    const rowArray = new Array(numDestCols).fill('');

    // For every destination column, find its CRM field and take
    // that value from the record (instead of matching record keys
    // directly against destination headers, which was the bug).
    destHeaders.forEach(function (destHeader, i) {
      if (!destHeader) return;
      const crmHeader = destToCrm[destHeader];
      if (crmHeader && record[crmHeader] !== undefined) {
        rowArray[i] = record[crmHeader];
      }
    });

    destSheet.getRange(nextRow, 1, 1, rowArray.length).setValues([rowArray]);
  });
}


/**
 * --------------------------------------------------------------
 *  SECTION 6 : HIGH-LEVEL TRANSFER API
 * --------------------------------------------------------------
 */

/**
 * @function transferData
 * @description Core transfer function.
 * Reads rows from a contributor sheet, maps enabled fields to CRM record
 * objects, then writes those records to the destination sheet (aligning
 * by header, in the destination's vocabulary).
 *
 * @param {string} sourceSheetName  the contributor sheet to read rows from
 * @param {string} destSheetName    the sheet to write the mapped records to
 * @param {Object} [options]        optional transfer options
 * @returns {number}  Number of rows transferred
 */
function transferData(sourceSheetName, destSheetName, options) {
  options = options || {};

  const ss          = SpreadsheetApp.getActiveSpreadsheet();
  const sourceSheet = ss.getSheetByName(sourceSheetName);
  const destSheet   = ss.getSheetByName(destSheetName);

  if (!sourceSheet) throw new Error('Sheet not found: ' + sourceSheetName);
  if (!destSheet)   throw new Error('Sheet not found: ' + destSheetName);

  const sourceReg   = SHEET_REGISTRY[sourceSheetName];
  const destReg     = SHEET_REGISTRY[destSheetName];

  if (!sourceReg)   throw new Error('Sheet not registered: ' + sourceSheetName);
  if (!destReg)     throw new Error('Sheet not registered: ' + destSheetName);

  if (destSheetName === 'CRM') _ensureMasterColumns(destSheet, ss.getSheetByName('CRM SYNC'), ss.getSheetByName(FIELD_MAP_SHEET));
  const master      = getMasterSchema();
  const sourceHeaders = _readHeaderRow(sourceSheet, sourceReg.headerRow);
  const rawRows     = _readRawRows(sourceSheet, sourceReg.dataStartRow);

  const records            = [];
  const transferredRowNums = []; // 1-based sheet row numbers

  rawRows.forEach(function (rawRow, idx) {
    if (typeof options.filter === 'function') {
      if (!options.filter(rawRow, sourceHeaders)) return;
    }
    // Build a CRM-keyed record from this row
    const record = _mapRowToMasterRecord(rawRow, sourceHeaders, sourceSheetName, master.map);
    // [FIX 5] Skip rows that produced no mappable fields at all,
    // instead of appending a blank row to the destination.
    if (Object.keys(record).length === 0) return;
    records.push(record);
    transferredRowNums.push(sourceReg.dataStartRow + idx);
  });

  _appendRecords(destSheet, destReg, records);

  if (options.clearSource && transferredRowNums.length > 0) {
    // Delete rows from bottom to top so indices stay valid
    transferredRowNums.slice().reverse().forEach(function (rowNum) {
      sourceSheet.deleteRow(rowNum);
    });
  }

  Logger.log(
    '[Transfer] "' + sourceSheetName + '" -> "' + destSheetName +
    '" : ' + records.length + ' row(s)'
  );
  return records.length;
}

/**
 * @function pushMasterToView
 * @description Pushes view data FROM the CRM master sheet INTO a view sheet.
 * The view sheet's own headers determine which CRM fields appear.
 *
 * For a pure view sheet (e.g. CRM SYNC) all existing data rows in
 * the view are replaced, as before.
 *
 * For a contributor-view sheet (Action Dashboard) the push MERGES
 * instead (see _pushMasterToContributorView): existing rows are
 * updated in place, CRM-mapped columns only, so Dashboard-only
 * columns - including checkbox ticks not yet saved to CRM - are
 * never wiped. Unmatched Dashboard rows are left alone, because
 * they may be uncommitted work.
 *
 * @param {string}   viewSheetName  'CRM SYNC' or 'Action Dashboard'
 * @param {Function} [filter]       Optional (crmRecord) => boolean
 * @returns {number}  the number of CRM records pushed
 */
function pushMasterToView(viewSheetName, filter) {
  const viewReg = SHEET_REGISTRY[viewSheetName];
  if (viewReg && viewReg.role === 'contributor-view') {
    return _pushMasterToContributorView(viewSheetName, filter);
  }

  const ss        = SpreadsheetApp.getActiveSpreadsheet();
  const crmSheet  = ss.getSheetByName('CRM');
  const viewSheet = ss.getSheetByName(viewSheetName);

  if (!crmSheet)  throw new Error('CRM sheet not found');
  if (!viewSheet) throw new Error('View sheet not found: ' + viewSheetName);

  const crmReg  = SHEET_REGISTRY['CRM'];

  // Read CRM rows as header-keyed objects
  const crmHeaders = _readHeaderRow(crmSheet, crmReg.headerRow);
  const rawRows    = _readRawRows(crmSheet, crmReg.dataStartRow);

  const records = rawRows.map(function (row) {
    const rec = {};
    crmHeaders.forEach(function (h, i) {
      if (h) rec[h] = row[i] !== undefined ? row[i] : '';
    });
    return rec;
  }).filter(function (rec) {
    return typeof filter === 'function' ? filter(rec) : true;
  });

  // Clear existing data in view (keep header row)
  const lastRow = viewSheet.getLastRow();
  if (lastRow >= viewReg.dataStartRow) {
    viewSheet.deleteRows(viewReg.dataStartRow, lastRow - viewReg.dataStartRow + 1);
  }

  _appendRecords(viewSheet, viewReg, records);

  Logger.log(
    '[View Push] CRM -> "' + viewSheetName + '" : ' + records.length + ' row(s)'
  );
  return records.length;
}

/**
 * @function _pushMasterToContributorView
 * @description [FIX 4] Merge push for contributor-view sheets (Action Dashboard).
 * Matches CRM records to existing view rows by Email (falling back
 * to Customer Name *), updates only the CRM-mapped columns of a
 * matched row, appends genuinely new rows, and never deletes a
 * view row - so uncommitted Dashboard work survives a push.
 * @param {string}   viewSheetName  the contributor-view sheet name
 * @param {Function} [filter]       optional (crmRecord) => boolean
 * @returns {number}  the number of CRM records pushed
 */
function _pushMasterToContributorView(viewSheetName, filter) {
  const ss        = SpreadsheetApp.getActiveSpreadsheet();
  const crmSheet  = ss.getSheetByName('CRM');
  const viewSheet = ss.getSheetByName(viewSheetName);

  if (!crmSheet)  throw new Error('CRM sheet not found');
  if (!viewSheet) throw new Error('View sheet not found: ' + viewSheetName);

  const crmReg  = SHEET_REGISTRY['CRM'];
  const viewReg = SHEET_REGISTRY[viewSheetName];

  const crmHeaders = _readHeaderRow(crmSheet, crmReg.headerRow);
  const rawRows    = _readRawRows(crmSheet, crmReg.dataStartRow);

  const records = rawRows.map(function (row) {
    const rec = {};
    crmHeaders.forEach(function (h, i) {
      if (h) rec[h] = row[i] !== undefined ? row[i] : '';
    });
    return rec;
  }).filter(function (rec) {
    return typeof filter === 'function' ? filter(rec) : true;
  });

  const viewHeaders = _readHeaderRow(viewSheet, viewReg.headerRow);
  const destToCrm   = _getDestHeaderToCrmMap(viewSheetName, viewHeaders);
  const numCols     = Math.max(viewSheet.getLastColumn() || 0, viewHeaders.length);

  // Find the key column: the view column that maps to Email,
  // else the one that maps to Customer Name *.
  let keyDestIdx = -1;
  let keyCrm = null;
  ['Email', 'Customer Name *'].forEach(function (candidate) {
    if (keyDestIdx >= 0) return;
    viewHeaders.forEach(function (h, i) {
      if (destToCrm[h] === candidate) { keyDestIdx = i; keyCrm = candidate; }
    });
  });

  // Index existing view rows by key value (first occurrence wins).
  const viewRaw = _readRawRows(viewSheet, viewReg.dataStartRow);
  const keyToRowNum = {};
  if (keyDestIdx >= 0) {
    viewRaw.forEach(function (row, i) {
      const k = row[keyDestIdx];
      if (k !== '' && k !== undefined && k !== null && keyToRowNum[k] === undefined) {
        keyToRowNum[k] = viewReg.dataStartRow + i;
      }
    });
  }

  records.forEach(function (rec) {
    let existingRowNum;
    if (keyDestIdx >= 0 && keyCrm) {
      const k = rec[keyCrm];
      if (k !== '' && k !== undefined && k !== null) existingRowNum = keyToRowNum[k];
    }
    if (existingRowNum !== undefined) {
      // Update in place: only CRM-mapped columns change, so
      // Dashboard-only columns (checkboxes, Status) are preserved.
      const existing = viewSheet.getRange(existingRowNum, 1, 1, numCols).getValues()[0];
      const updated = existing.slice();
      viewHeaders.forEach(function (h, i) {
        const crm = destToCrm[h];
        if (crm && rec[crm] !== undefined) updated[i] = rec[crm];
      });
      viewSheet.getRange(existingRowNum, 1, 1, numCols).setValues([updated]);
    } else {
      _appendRecords(viewSheet, viewReg, [rec]);
    }
  });

  // Deliberately no deletion: view rows with no CRM match may be
  // uncommitted Dashboard work, not stale data.
  Logger.log(
    '[View Push:merge] CRM -> "' + viewSheetName + '" : ' + records.length + ' record(s)'
  );
  return records.length;
}


/**
 * --------------------------------------------------------------
 *  SECTION 7 : CONVENIENCE ENTRY POINTS
 *  These are the functions you run from the Apps Script editor
 *  or attach to spreadsheet buttons/menu items.
 * --------------------------------------------------------------
 */

/**
 * @function _findRoutingCheckboxCol
 * @description [FIX 3] Finds the routing checkbox column in Meta Leads by
 * header name, accepting any of the names used across the file
 * ("ADD TO ACTIONS?", "ADD TO CRM?", "Transfer data").
 * Returns the 0-based column index, or -1 if none is found.
 * @param {string[]} headers  the sheet's header row
 * @returns {number}  the 0-based column index, or -1 if none is found
 */
function _findRoutingCheckboxCol(headers) {
  return headers.findIndex(function (h) {
    return h === 'ADD TO ACTIONS?' || h === 'ADD TO CRM?' || h === 'Transfer data';
  });
}

/**
 * @function transferMetaLeadsToCRM
 * @description Transfer checked Meta Leads directly into CRM master. BE: menu item removed Nov 2, 2026 (not part of the established order of operations); code kept dormant.
 */
function transferMetaLeadsToCRM() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const reg = SHEET_REGISTRY['Meta Leads'];
  const sheet = ss.getSheetByName('Meta Leads');
  if (!sheet)  throw new Error('Meta Leads sheet not found please ensure spelling is correct');
  const headers = _readHeaderRow(sheet, reg.headerRow);

  const checkboxColIdx = _findRoutingCheckboxCol(headers);
  // Fallback: check col B (index 1) if the header is not found, as before.
  const checkCol = checkboxColIdx >= 0 ? checkboxColIdx : 1;
  if (checkboxColIdx < 0) {
    Logger.log('[Transfer] Checkbox header not found in Meta Leads; falling back to column B.');
  }

  const count = transferData('Meta Leads', 'CRM', {
    filter: function (rawRow) {
      return rawRow[checkCol] === true;
    }
  });
  SpreadsheetApp.getUi().alert(count + ' lead(s) promoted to CRM.');
}

/**
 * @function transferMetaLeadsToActionDashboard
 * @description [FIX 2] Transfer checked Meta Leads into the Action Dashboard. BE: menu item removed Nov 2, 2026 (Manual Operations > Load checked lead into form covers it); code kept dormant.
 * This is the step the old menu item promised but did not do
 * (it sent straight to CRM). With the FIX 1 write engine, every
 * mapped field now lands on the Dashboard, not just Email.
 */
function transferMetaLeadsToActionDashboard() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const reg = SHEET_REGISTRY['Meta Leads'];
  const sheet = ss.getSheetByName('Meta Leads');
  if (!sheet)  throw new Error('Meta Leads sheet not found please ensure spelling is correct');
  const headers = _readHeaderRow(sheet, reg.headerRow);

  const checkboxColIdx = _findRoutingCheckboxCol(headers);
  const checkCol = checkboxColIdx >= 0 ? checkboxColIdx : 1;
  if (checkboxColIdx < 0) {
    Logger.log('[Transfer] Checkbox header not found in Meta Leads; falling back to column B.');
  }

  // FORM LAYOUT: load the first checked Meta Leads row into the
  // form instead of the grid transfer.
  const dashSheet = ss.getSheetByName('Action Dashboard');
  if (dashSheet && _isActionFormLayout(dashSheet)) {
    loadCheckedLeadIntoForm('Meta Leads');
    return;
  }

  const count = transferData('Meta Leads', 'Action Dashboard', {
    filter: function (rawRow) {
      return rawRow[checkCol] === true;
    }
  });
  SpreadsheetApp.getUi().alert(count + ' lead(s) sent to Action Dashboard.');
}

/**
 * @function syncCRMtoCRMSync
 * @description Sync all CRM rows to CRM SYNC (full mirror).
 */
/**
 * @function _ensureCrmRoutingColumn
 * @description Makes sure the CRM sheet has a Routing Direction column.
 * Returns {status, col}: 'exists' when the header is already there,
 * 'converted' when column A was the retired 'ADD TO CRM?' header and
 * has just been renamed to 'Routing Direction' (Luke, Nov 1: a row
 * already in CRM needs no add-to-CRM), 'missing' otherwise.
 * @returns {{status: string, col: number}}
 */
function _ensureCrmRoutingColumn() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const crmSheet = ss.getSheetByName('CRM');
  const reg = SHEET_REGISTRY['CRM'];
  if (!crmSheet || !reg) return { status: 'missing', col: -1 };
  const headers = _readHeaderRow(crmSheet, reg.headerRow);
  const col = headers.indexOf(ROUTING_COL_HEADER);
  if (col >= 0) return { status: 'exists', col: col };
  if (headers[0] === 'ADD TO CRM?') {
    crmSheet.getRange(reg.headerRow, 1).setValue(ROUTING_COL_HEADER);
    return { status: 'converted', col: 0 };
  }
  return { status: 'missing', col: -1 };
}

/**
 * @function _applyCrmRoutingDropdowns
 * @description Core of the Routing installer: ensures the column,
 * installs the Setup-table dropdown on every CRM data row, and fills
 * BLANK routing cells with 'Just Arrived'. Existing states (a pick in
 * progress, 'Sent to Dashboard', 'Sent 2 Sync') are never overwritten.
 * @returns {{ok: boolean, converted: boolean, col: number, rows: number, filled: number, reason: string}}
 */
function _applyCrmRoutingDropdowns() {
  const ensured = _ensureCrmRoutingColumn();
  if (ensured.status === 'missing') return { ok: false, converted: false, col: -1, rows: 0, filled: 0, reason: 'CRM has no Routing Direction column.' };
  const options = _routingDropdownOptions();
  if (!options.length) return { ok: false, converted: false, col: ensured.col, rows: 0, filled: 0, reason: 'No Routing Direction options found (Setup sheet list is empty).' };
  const crmSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('CRM');
  const lastRow = crmSheet.getLastRow();
  if (lastRow < 2) return { ok: true, converted: ensured.status === 'converted', col: ensured.col, rows: 0, filled: 0, reason: '' };
  const rule = SpreadsheetApp.newDataValidation().requireValueInList(options, true).build();
  crmSheet.getRange(2, ensured.col + 1, lastRow - 1, 1).setDataValidation(rule);
  const vals = crmSheet.getRange(2, ensured.col + 1, lastRow - 1, 1).getValues();
  let filled = 0;
  const out = vals.map(function (r) {
    if (r[0] === '' || r[0] === null || r[0] === undefined) { filled++; return [ROUTING_JUST_ARRIVED]; }
    return [r[0]];
  });
  if (filled > 0) crmSheet.getRange(2, ensured.col + 1, lastRow - 1, 1).setValues(out);
  return { ok: true, converted: ensured.status === 'converted', col: ensured.col, rows: lastRow - 1, filled: filled, reason: '' };
}

/**
 * @function installCrmRoutingDropdowns
 * @description Installs the Routing Direction dropdown on every
 * CRM data row's Routing cell, with options from the Setup sheet
 * 'Routing Direction' list (the table whose notes describe each
 * option's function). When column A still carries the retired
 * 'ADD TO CRM?' header it is renamed to 'Routing Direction' first.
 * Blank routing cells are set to 'Just Arrived'; existing states
 * are never changed. Run from: CRM > Mapping actions > Install
 * CRM Routing Direction Dropdowns. BG: disappears from the menu after it runs (one-time item). New rows saved from the form get
 * the dropdown automatically; relinking headers re-applies it.
 */
function installCrmRoutingDropdowns() {
  const ui = SpreadsheetApp.getUi();
  const res = _applyCrmRoutingDropdowns();
  if (!res.ok) { ui.alert(res.reason); return; }
  _markOneTimeMenuDone(ONE_TIME_MENU_FLAGS.routingDropdowns);
  if (res.rows === 0) {
    ui.alert('Routing Direction column ready' + (res.converted ? ' (column A was "ADD TO CRM?" - retired, now the Routing Direction column)' : '') + '. CRM has no data rows yet - dropdowns will apply as rows arrive.');
    return;
  }
  let msg = 'Routing Direction dropdown installed on CRM column ' + String.fromCharCode(65 + res.col) + ', rows 2-' + (res.rows + 1) + ' (' + res.rows + ' rows).';
  if (res.converted) msg += '\n\nColumn A was "ADD TO CRM?" - retired, now the Routing Direction column (a row already in CRM needs no add-to-CRM).';
  if (res.filled > 0) msg += '\n\n' + res.filled + ' blank routing cell(s) set to "Just Arrived". Existing states were left alone.';
  msg += '\n\nOptions (from the Setup sheet Routing Direction list):\n' + _routingDropdownOptions().join('\n') + '\n\nPick "Send to Dashboard" to load a row into the form, or "Send To CRM Sync" to run the mirror. New rows saved from the form get the dropdown automatically, and relinking headers re-applies it.';
  ui.alert(msg);
}

/**
 * @function _reinstallCrmRoutingDropdownsNote
 * @description Silent re-apply after a FIELD MAP link or Headers
 * refresh, so a relink can never strip the CRM Routing dropdowns
 * again. Never alerts, never throws into the caller's flow.
 * @returns {string} a one-line note when work was done, else ''
 */
function _reinstallCrmRoutingDropdownsNote() {
  try {
    const res = _applyCrmRoutingDropdowns();
    if (!res.ok || res.rows === 0) return '';
    return 'Routing Direction dropdowns re-applied (' + res.rows + ' row(s)' + (res.filled > 0 ? ', ' + res.filled + ' blank cell(s) set to "Just Arrived"' : '') + ').';
  } catch (err) {
    Logger.log('[Routing] silent re-install skipped: ' + err.message);
    return '';
  }
}
// BG: menu item moved to Manual Operations as 'Sync to Company Wide'; also runs automatically after every Dashboard save (see saveFormToCRM).
function syncCRMtoCRMSync() {
  const count = pushMasterToView('CRM SYNC');
  SpreadsheetApp.getUi().alert('CRM SYNC refreshed - ' + count + ' record(s) written.');
}


/**
 * @function sendSelectedCrmRowToDashboard
 * @description BE (Nov 2, 2026): loads the CRM row you have selected
 * into the Dashboard for editing, using the current single-record
 * load (loadSelectedCRMRowIntoForm) - not the old grid-era copy.
 * Only runs when the CRM sheet is currently selected: otherwise it
 * stops and tells you that you must select a row on the CRM sheet
 * before running this function. Same action as Manual Operations >
 * Send selected CRM row to Dashboard.
 * BF: Lead actions submenu removed Nov 2, 2026 (Manual Operations covers it);
 * this wrapper is now menu-unreachable, kept dormant. Manual Operations
 * calls loadSelectedCRMRowIntoForm directly.
 */
function sendSelectedCrmRowToDashboard() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const active = ss ? ss.getActiveRange() : null;
  if (!active || active.getSheet().getName() !== 'CRM') {
    SpreadsheetApp.getUi().alert('You must select a row on the CRM sheet before running this function.');
    return;
  }
  loadSelectedCRMRowIntoForm();
}

/**
 * @function pushCRMtoActionDashboard
 * @description Push CRM rows to Action Dashboard (view mode, merged - see FIX 4). BE: menu item replaced Nov 2, 2026 by Send selected CRM row to Dashboard (single-row load); grid-era code kept dormant.
 */
function pushCRMtoActionDashboard() {
  if (_dashboardFormGuard()) return;
  const count = pushMasterToView('Action Dashboard');
  SpreadsheetApp.getUi().alert('Action Dashboard refreshed - ' + count + ' record(s).');
}

/**
 * @function pullActionDashboardToCRM
 * @description Pull Action Dashboard contributions back into CRM master. BE: menu item removed Nov 2, 2026 (Save form to CRM covers it); grid-era code kept dormant.
 */
function pullActionDashboardToCRM() {
  if (_dashboardFormGuard()) return;
  const count = transferData('Action Dashboard', 'CRM');
  SpreadsheetApp.getUi().alert(count + ' record(s) pulled from Action Dashboard into CRM.');
}


/**
 * --------------------------------------------------------------
 *  SECTION 8 : FIELD TOGGLE CONVENIENCE HELPERS
 *  Call these from the Script Editor to flip field mappings on/off.
 *  Or build a sidebar UI that calls them via google.script.run.
 * --------------------------------------------------------------
 */

/**
 * @function disableFields
 * @description Disable specific fields from a contributor sheet so they are
 * never transferred to CRM, even if they exist in the sheet.
 *
 * Example: disableFields('Meta Leads', ['Lead Source', 'Occupation'])
 * @param {string}   sourceSheetName  the contributor sheet's name
 * @param {string[]} headerArray      the headers to disable
 */
function disableFields(sourceSheetName, headerArray) {
  headerArray.forEach(function (h) {
    setMappingEnabled(sourceSheetName, h, false);
  });
}

/**
 * @function enableFields
 * @description Re-enable fields that were previously disabled.
 *
 * Example: enableFields('Meta Leads', ['Occupation'])
 * @param {string}   sourceSheetName  the contributor sheet's name
 * @param {string[]} headerArray      the headers to re-enable
 */
function enableFields(sourceSheetName, headerArray) {
  headerArray.forEach(function (h) {
    setMappingEnabled(sourceSheetName, h, true);
  });
}

/**
 * @function resetAllMappings
 * @description Reset ALL field mappings to enabled (the default state).
 */
// BG (Nov 2, 2026): menu item removed per Luke's menu-review decisions; function kept.
function resetAllMappings() {
  PropertiesService.getScriptProperties().getKeys().forEach(function (key) {
    if (key.startsWith('MAPPING|')) {
      PropertiesService.getScriptProperties().deleteProperty(key);
    }
  });
  Logger.log('[Reset] All field mapping toggles cleared - everything is now ENABLED.');
}


/**
 * ============================================================
 *  SECTION 9 : ROW ROUTING ENGINE
 *
 *  Flow:
 *    Meta Leads  --[checkbox TRUE]--> Action Dashboard
 *    Action Dashboard --[Status dropdown = "Save to CRM"]--> CRM + CRM SYNC
 *    +-- row deleted from Dashboard
 *
 *  onEdit() fires automatically on every cell edit.
 *  No manual trigger installation needed for simple triggers.
 * ============================================================
 */


/**
 * -- ROUTING CONFIGURATION ------------------------------------
 *  Define which column in each sheet acts as the routing control.
 *  headerText: the exact header label of the control column.
 *  Columns are found LIVE by header so they survive reordering.
 */

const ROUTE_CONTROL = {
  // Meta Leads: when the "ADD TO ACTIONS?" checkbox is checked,
  // the row is sent to Action Dashboard.
  'Meta Leads': {
    type            : 'checkbox',       // 'checkbox' | 'dropdown'
    controlHeader   : 'ADD TO ACTIONS?',   // header of the routing column
    leadSource      : 'meta',           // CRM 'Lead Source' value for rows from this sheet
    destination     : 'Action Dashboard',
    clearSourceRow  : false,            // keep the Meta Leads row (audit trail)
    uncheckAfterSend: false,            // BO: box stays checked (green) after send - CRM Status marks CRM arrival
  },

  // Demo lead sheets (Oct 30, AN): same checkbox route as Meta.
  // Lead Source is the sheet name itself (Luke, Oct 30: the sheet
  // name is the data). Meta keeps its 'meta' label until Luke
  // confirms verbatim sheet names for every sheet.
  'Canadian Leads': {
    type            : 'checkbox',
    controlHeader   : 'ADD TO ACTIONS?',
    leadSource      : 'Canadian Leads',
    destination     : 'Action Dashboard',
    clearSourceRow  : false,
    uncheckAfterSend: false,
  },
  'American Leads': {
    type            : 'checkbox',
    controlHeader   : 'ADD TO ACTIONS?',
    leadSource      : 'American Leads',
    destination     : 'Action Dashboard',
    clearSourceRow  : false,
    uncheckAfterSend: false,
  },
  'Trade show leads': {
    type            : 'checkbox',
    controlHeader   : 'ADD TO ACTIONS?',
    leadSource      : 'Trade show leads',
    destination     : 'Action Dashboard',
    clearSourceRow  : false,
    uncheckAfterSend: false,
  },
  'Customer Leads': {
    type            : 'checkbox',
    controlHeader   : 'ADD TO ACTIONS?',
    leadSource      : 'Customer Leads',
    destination     : 'Action Dashboard',
    clearSourceRow  : false,
    uncheckAfterSend: false,
  },

  // Action Dashboard: a dropdown in the first column controls commit.
  // Options the user picks from: "-- In Progress --" | "Save to CRM"
  // We trigger on "Save to CRM" being selected.
  'Action Dashboard': {
    type            : 'dropdown',
    controlHeader   : 'Status',         // uses the existing "Status" col
    triggerValue    : 'Save to CRM',    // the dropdown value that fires the commit
    destination     : 'CRM',
    clearSourceRow  : true,             // DELETE the row from Action Dashboard after commit
    syncAfterCommit : true,             // auto-push CRM -> CRM SYNC after commit
  },
};


// -- onEdit SIMPLE TRIGGER ------------------------------------

/**
 * @function onEdit
 * @description Automatically fires when any cell is edited.
 * Checks if the edit is a routing control and executes
 * the appropriate row move.
 *
 * @param {GoogleAppsScript.Events.SheetsOnEdit} e  the Sheets edit event
 */
function onEdit(e) {
  let sheetName = '?';
  let editedRow = -1;
  try {
    const sheet     = e.range.getSheet();
    sheetName = sheet.getName();
    editedRow = e.range.getRow();
    const editedCol = e.range.getColumn();
    const newValue  = e.value;

    // -- ROUTING DIRECTION (CRM sheet, Section 10G) -----------
    // The CRM sheet is not in ROUTE_CONTROL: its Routing
    // Direction column is both display and trigger, so it is
    // handled here first, before the routing-config gate.
    if (sheetName === 'CRM') {
      if (_handleCrmRoutingDirectionEdit(sheet, editedRow, editedCol, newValue, e.oldValue)) return;
    }

    const control = ROUTE_CONTROL[sheetName];
    if (!control) return; // sheet is not in the routing config

    // Find the control column index live from the sheet headers
    const reg          = SHEET_REGISTRY[sheetName];
    if (!reg) return;
    const headers      = _readHeaderRow(sheet, reg.headerRow);
    // -- FORM LAYOUT (Oct 27 screenshot) -----------------------
    // On a form-layout Dashboard, Follow-up lives in block 2
    // (headers row 5, values row 6), not in row 1, so the grid
    // branch below would never see it. Handle it here first.
    if (sheetName === 'Action Dashboard' && _isActionFormLayout(sheet)) {
      if (_handleFormFollowUpEdit(sheet, editedRow, editedCol, newValue)) return;
    }
    // -- FOLLOW-UP DROPDOWN (Action Dashboard only) --------------
    // Handled before the routing control check, because the
    // Follow-up column is not the routing column. Picking a
    // follow-up time writes the date/time cell at once. This is
    // sheet-only work, so it is allowed in a simple trigger;
    // calendar creation itself happens via the menu or the
    // optional installable trigger (see Section 10B).
    if (sheetName === 'Action Dashboard' && editedRow > reg.headerRow) {
      const followUpIdx = headers.indexOf(FOLLOW_UP_COL);
      if (followUpIdx >= 0 && editedCol === followUpIdx + 1) {
        _handleFollowUpEdit(sheet, editedRow, headers, newValue);
        return;
      }
    }

    const controlColIdx = headers.findIndex(function (h) {
      return h === control.controlHeader;
    });
    if (controlColIdx < 0) return; // control column not found in this sheet
    const controlCol = controlColIdx + 1; // convert to 1-based

    // Only act if the CONTROL column was the one edited
    if (editedCol !== controlCol) return;

    // Only act on data rows (not the header row itself)
    if (editedRow <= reg.headerRow) return;
    // NOTE: if row 2 of Meta Leads is a second key row rather than
    // data, set Meta Leads dataStartRow to 3 in SHEET_REGISTRY
    // (see the note there) instead of adding a special case here.

    // -- CHECKBOX TRIGGER --------------------------------------
    if (control.type === 'checkbox') {
      // Fire when checkbox is checked (value becomes TRUE)
      if (newValue !== 'TRUE' && e.range.getValue() !== true) return;
      // FORM LAYOUT: a checked lead loads into the form instead
      // of the grid transfer (which would corrupt the form).
      if (control.destination === 'Action Dashboard') {
        // BO: a row already stamped 'already sent to CRM' never reloads.
        const _boStatusCol = headers.indexOf(CRM_STATUS_HEADER);
        if (_boStatusCol >= 0 && String(sheet.getRange(editedRow, _boStatusCol + 1).getValue() || '').trim() === CRM_STATUS_SENT) {
          try { SpreadsheetApp.getActiveSpreadsheet().toast('Already sent to CRM - not reloaded.', 'CRM', 5); } catch (_) {}
          return;
        }
        const dash = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Action Dashboard');
        if (dash && _isActionFormLayout(dash)) {
          var _bkOwned = _bkPrime(dash);
          try {
          // A tick cannot pop a dialog, so a dirty form is NOT
          // overwritten here: the box stays checked and the menu
          // load offers save-first instead. A clean form loads.
          if (_formIsDirty(dash)) {
            const cur = _readFormRecord(dash);
            Logger.log('[Form] Tick ignored - form holds unsaved work for ' + (cur['Customer Name *'] || cur['Email'] || '(unnamed)') + '; use CRM > Manual Operations > Load checked lead into form (it offers to save first).');
            try {
              SpreadsheetApp.getActiveSpreadsheet().toast(
                'Form holds unsaved work for ' + (cur['Customer Name *'] || cur['Email'] || '(unnamed)') + ' - save or clear it first, then tick again.',
                'CRM', 5);
            } catch (_) {}
            return;
          }
          _loadLeadRowIntoForm(sheetName, editedRow, { silent: true });
          return;
          } finally { if (_bkOwned) _bkClearCache(); }
        }
      }
      _routeRowToSheet(sheet, editedRow, sheetName, control);
    }

    // -- DROPDOWN TRIGGER --------------------------------------
    if (control.type === 'dropdown') {
      if (String(newValue).trim() !== control.triggerValue) return;
      // FORM LAYOUT: Status "Save to CRM" saves the form. The
      // save itself runs silent (simple triggers cannot pop
      // dialogs), but the trigger is NOT silent to the user:
      // the Status cell resets to a non-trigger option (so the
      // same pick can fire again) and the snapshot refreshes,
      // and a best-effort toast reports the outcome. The toast
      // is wrapped - if toasts are blocked in this context the
      // save still stands, and the Status reset is the signal.
      if (sheetName === 'Action Dashboard' && _isActionFormLayout(sheet)) {
        const ok = saveFormToCRM({ silent: true });
        sheet.getRange(editedRow, editedCol).setValue(_statusResetValue());
        _refreshFormSnapshot(sheet);
        try {
          SpreadsheetApp.getActiveSpreadsheet().toast(
            ok ? 'Saved to CRM.' : 'Save did not complete - see Extensions > Apps Script > Executions.',
            'CRM', 5);
        } catch (_) {}
        return;
      }
      _routeRowToSheet(sheet, editedRow, sheetName, control);
    }

  } catch (err) {
    // [FIX 6] Log where it failed instead of failing silently.
    // If a route ever silently does nothing, check Extensions >
    // Apps Script > Executions for this line first.
    Logger.log('[onEdit ERROR] ' + sheetName + ' row ' + editedRow + ': ' + err.message);
    // Do NOT throw - swallowing keeps the sheet usable if something goes wrong
  }
}

/**
 * @function _statusResetValue
 * @description Value the Status cell resets to after a trigger-save: the
 * first entry of the Setup 'Status options' list that is NOT
 * the trigger value, so the same "Save to CRM" pick can fire
 * again. Falls back to '-- In Progress --' when the list is
 * missing or holds only the trigger value.
 * @returns {string}  the value the Status cell resets to
 */
function _statusResetValue() {
  try {
    const options = _getSetupListByHeader('Status options', ['-- In Progress --', 'Save to CRM', 'On Hold', 'Dropped']);
    for (let i = 0; i < options.length; i++) {
      if (String(options[i]).trim() !== '' && String(options[i]).trim() !== 'Save to CRM') return options[i];
    }
  } catch (_) {}
  return '-- In Progress --';
}


// -- CORE ROW ROUTER ------------------------------------------

/**
 * @function _routeRowToSheet
 * @description Reads a single data row from the source sheet, maps it through
 * the field engine, appends it to the destination sheet, then
 * optionally deletes or clears it from the source.
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sourceSheet      the source sheet the row is read from
 * @param {number}                             rowNum           1-based row number of the row to move
 * @param {string}                             sourceSheetName  the source sheet's name
 * @param {Object}                             control          Entry from ROUTE_CONTROL
 */
function _routeRowToSheet(sourceSheet, rowNum, sourceSheetName, control) {
  const ss          = SpreadsheetApp.getActiveSpreadsheet();
  const destName    = control.destination;
  const destSheet   = ss.getSheetByName(destName);
  if (!destSheet) {
    Logger.log('[Router] Destination sheet not found: ' + destName);
    return;
  }

  // FORM-LAYOUT GUARD (Oct 27): the grid router reads one row
  // against row-1 headers. On a form-layout Dashboard that would
  // write a partial record (block 1 only) or corrupt the form,
  // so both directions refuse and log instead of writing. The
  // simple trigger cannot show an alert, so this is log-only;
  // the menu paths warn with _dashboardFormGuard() instead.
  if (destName === 'Action Dashboard' || sourceSheetName === 'Action Dashboard') {
    const dashSheet = destName === 'Action Dashboard' ? destSheet : sourceSheet;
    if (dashSheet && _isActionFormLayout(dashSheet)) {
      Logger.log('[Router] Action Dashboard is in form layout - grid transfer skipped (form load/save not wired yet).');
      return;
    }
  }

  const sourceReg = SHEET_REGISTRY[sourceSheetName];
  const destReg   = SHEET_REGISTRY[destName];
  const master    = getMasterSchema();

  // Read the single raw row
  const lastCol = sourceSheet.getLastColumn();
  const rawRow  = sourceSheet.getRange(rowNum, 1, 1, lastCol).getValues()[0];

  // Read source headers
  const sourceHeaders = _readHeaderRow(sourceSheet, sourceReg.headerRow);

  // Build a CRM-keyed record from this row
  const record = _mapRowToMasterRecord(rawRow, sourceHeaders, sourceSheetName, master.map);

  // [FIX 5] A row with no mappable fields writes nothing and the
  // source row is kept, instead of creating a blank destination row.
  if (Object.keys(record).length === 0) {
    Logger.log('[Router] Row ' + rowNum + ' of "' + sourceSheetName +
      '" produced no mappable fields; skipped, source row kept.');
    return;
  }

  // Write to destination (aligned by header, in the destination vocabulary)
  _appendRecords(destSheet, destReg, [record]);

  Logger.log(
    '[Router] Row ' + rowNum + ' of "' + sourceSheetName +
    '" -> "' + destName + '"'
  );

  // -- POST-ROUTE ACTIONS -----------------------------------

  // BO: the checkbox stays checked (green) - re-sends are blocked by the CRM Status guard, not by unchecking.
  if (control.uncheckAfterSend) {
    sourceSheet.getRange(rowNum, _findControlCol(sourceSheet, sourceReg, control))
      .setValue(false);
  }

  // Reset dropdown back to a neutral value so it isn't re-triggered
  if (control.type === 'dropdown') {
    const ctrlCol = _findControlCol(sourceSheet, sourceReg, control);
    sourceSheet.getRange(rowNum, ctrlCol).setValue('-- In Progress --');
  }

  // Delete or clear the source row
  if (control.clearSourceRow) {
    sourceSheet.deleteRow(rowNum);
    Logger.log('[Router] Deleted row ' + rowNum + ' from "' + sourceSheetName + '"');
  }

  // Auto-sync CRM -> CRM SYNC after a commit
  if (control.syncAfterCommit) {
    _silentSyncCRMtoAllViews();
  }
}

/**
 * @function _findControlCol
 * @description Returns the 1-based column index of the routing control column.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet    the sheet holding the control column
 * @param {Object}                             reg      the sheet's SHEET_REGISTRY entry
 * @param {Object}                             control  the sheet's ROUTE_CONTROL entry
 * @returns {number}  the 1-based column index of the routing control column, or -1 when not found
 */
function _findControlCol(sheet, reg, control) {
  const headers = _readHeaderRow(sheet, reg.headerRow);
  const idx     = headers.findIndex(function (h) { return h === control.controlHeader; });
  return idx >= 0 ? idx + 1 : -1;
}

/**
 * @function _silentSyncCRMtoAllViews
 * @description Silently syncs CRM data to all registered view sheets.
 * Called automatically after any row is committed to CRM.
 * NOTE: only pure 'view' sheets are synced here. Action Dashboard
 * is a 'contributor-view' sheet and is deliberately NOT auto-synced,
 * so an automatic sync can never wipe uncommitted Dashboard ticks.
 */
function _silentSyncCRMtoAllViews() {
  Object.keys(SHEET_REGISTRY).forEach(function (name) {
    const role = SHEET_REGISTRY[name].role;
    if (role === 'view') {
      try {
        pushMasterToView(name);
        Logger.log('[AutoSync] CRM -> "' + name + '" complete');
      } catch (err) {
        Logger.log('[AutoSync ERROR] ' + name + ': ' + err.message);
      }
    }
  });
}


/**
 * ============================================================
 *  SECTION 10 : DROPDOWN AND CHECKBOX SETUP HELPERS
 *
 *  Installs the "Save to CRM" dropdown validation on the
 *  Status column of the Action Dashboard sheet, checkboxes on
 *  the Meta Leads routing column, and checkboxes on the Action
 *  Dashboard checkbox columns (Section 2B).
 *  Run once from the Apps Script editor or the CRM menu.
 *  Safe to run multiple times.
 * ============================================================
 */

/**
 * @function setupActionDashboardDropdowns
 * @description Installs data validation dropdowns on the Action Dashboard's
 * Status column so users get a clean picker per row.
 * Safe to run multiple times.
 */
function setupActionDashboardDropdowns(opts) {
  opts = opts || {};
  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Action Dashboard');
  if (!sheet) {
    SpreadsheetApp.getUi().alert('Action Dashboard sheet not found.');
    return;
  }

  const reg     = SHEET_REGISTRY['Action Dashboard'];
  const control = ROUTE_CONTROL['Action Dashboard'];
  const headers = _readHeaderRow(sheet, reg.headerRow);
  const ctrlIdx = headers.findIndex(function (h) { return h === control.controlHeader; });
  if (ctrlIdx < 0) {
    if (!opts || !opts.silent) { SpreadsheetApp.getUi().alert(
      'Column "' + control.controlHeader + '" not found in Action Dashboard.\n' +
      'Add it as a header first, then re-run this setup.'
    ); }
    return;
  }
  const ctrlCol = ctrlIdx + 1;

  const lastRow   = Math.max(sheet.getMaxRows(), 200);
  const dataRange = sheet.getRange(reg.dataStartRow, ctrlCol, lastRow - reg.dataStartRow + 1, 1);

  const rule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['-- In Progress --', 'Save to CRM', 'On Hold', 'Dropped'], true)
    .setAllowInvalid(false)
    .build();

  // Validation on the full range is harmless (validation alone is
  // not content). But pre-filling must NOT run on empty rows:
  // [FIX 7] the old version stamped "-- In Progress --" down
  // hundreds of empty rows, which made getLastRow() report a huge
  // sheet and pushed every new arrival to the very bottom.
  // So pre-fill ONLY rows that already hold a real customer.
  dataRange.setDataValidation(rule);
  const lastDataRow = sheet.getLastRow();
  if (lastDataRow >= reg.dataStartRow) {
    const allHeaders = _readHeaderRow(sheet, reg.headerRow);
    // Checkbox columns, judged by their validations (a tick
    // alone does not make a row a customer).
    const checkboxIdx = {};
    try {
      const numColsPre = Math.max(sheet.getLastColumn() || 0, allHeaders.length);
      const dvs = sheet.getRange(reg.dataStartRow, 1, lastDataRow - reg.dataStartRow + 1, numColsPre).getDataValidations();
      for (let c = 0; c < numColsPre; c++) {
        for (let r = 0; r < dvs.length; r++) {
          const dv = dvs[r][c];
          if (dv && dv.getCriteriaType() === SpreadsheetApp.DataValidationCriteria.CHECKBOX) { checkboxIdx[c] = true; break; }
        }
      }
    } catch (_) {}
    const numCols = Math.max(sheet.getLastColumn() || 0, allHeaders.length);
    const allRows = sheet.getRange(reg.dataStartRow, 1, lastDataRow - reg.dataStartRow + 1, numCols).getValues();
    allRows.forEach(function (row, i) {
      const statusVal = row[ctrlIdx];
      if (statusVal !== '' && statusVal !== null && statusVal !== undefined) return;
      let occupied = false;
      row.forEach(function (v, c) {
        if (c === ctrlIdx || checkboxIdx[c]) return;
        if (v !== '' && v !== null && v !== undefined && v !== false) occupied = true;
      });
      if (occupied) sheet.getRange(reg.dataStartRow + i, ctrlCol).setValue('-- In Progress --');
    });
  }

  Logger.log('[Setup] Dropdowns installed on Action Dashboard column "' + control.controlHeader + '"');
  SpreadsheetApp.getUi().alert('Dropdowns installed on Action Dashboard - Status column.');
}

/**
 * @function setupMetaLeadsCheckboxes
 * @description Installs checkboxes on the Meta Leads routing column
 * for all existing and future data rows.
 * Safe to run multiple times.
 */
function setupMetaLeadsCheckboxes(opts) {
  opts = opts || {};
  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Meta Leads');
  if (!sheet) {
    SpreadsheetApp.getUi().alert('Meta Leads sheet not found.');
    return;
  }

  const reg     = SHEET_REGISTRY['Meta Leads'];
  const control = ROUTE_CONTROL['Meta Leads'];
  const headers = _readHeaderRow(sheet, reg.headerRow);
  const ctrlIdx = headers.findIndex(function (h) { return h === control.controlHeader; });
  if (ctrlIdx < 0) {
    SpreadsheetApp.getUi().alert('Column "' + control.controlHeader + '" not found in Meta Leads.');
    return;
  }
  const ctrlCol = ctrlIdx + 1;

  const lastRow   = Math.max(sheet.getMaxRows(), 200);
  const dataRange = sheet.getRange(reg.dataStartRow, ctrlCol, lastRow - reg.dataStartRow + 1, 1);

  const rule = SpreadsheetApp.newDataValidation()
    .requireCheckbox()
    .build();

  dataRange.setDataValidation(rule);
  // [FIX 3] Alert text corrected: the routing column is
  // "ADD TO ACTIONS?", not "ADD TO CRM?".
  Logger.log('[Setup] Checkboxes installed on Meta Leads column "' + control.controlHeader + '"');
  if (!opts || !opts.silent) { SpreadsheetApp.getUi().alert('Checkboxes installed on Meta Leads - ADD TO ACTIONS? column.'); }
}

/**
 * @function setupLeadSheetCheckboxes
 * @description Installs the routing checkbox column on EVERY lead
 * source (all ROUTE_CONTROL checkbox entries). Sheets that
 * already carry the column get checkbox validation on it;
 * sheets without it get the column APPENDED after their last
 * header (appending, never inserting, so vetted data columns
 * never shift and name-based FIELD MAP mappings stay valid).
 * Safe to run multiple times. Demo, Oct 30 (AN): Canadian,
 * American, Trade show and Customer Leads arrive without a
 * routing column; Meta already has one at column A.
 */
/**
 * @function setupLeadSheetCheckboxes
 * @description Installs the routing checkbox column at column A (far
 * left) on EVERY lead source (all ROUTE_CONTROL checkbox entries),
 * so the checkbox sits beside every lead. Sheets without the
 * column get a NEW column inserted at A (existing columns shift
 * right by one - safe: tick routing, bulk paths and FIELD MAP all
 * resolve columns by header NAME, never by position). Sheets that
 * already carry the column somewhere else get its values moved to
 * A. Sheets with it at A already just get checkbox validation.
 * Validation covers data rows to the bottom of the grid, so leads
 * added later get checkboxes too. Safe to run multiple times.
 * Demo, Oct 30 (AO): Meta already has it at A; Canadian, American,
 * Trade show and Customer Leads get it inserted at A.
 */
function setupLeadSheetCheckboxes(opts) {
  opts = opts || {};
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const installed = [];
  const missing = [];
  _getLeadSourceSheets().forEach(function (src) {
    const sheet = ss.getSheetByName(src.name);
    const reg = SHEET_REGISTRY[src.name];
    if (!sheet || !reg) { missing.push(src.name + ' (sheet or registry missing)'); return; }
    const headers = _readHeaderRow(sheet, reg.headerRow);
    let ctrlIdx = headers.indexOf(src.control.controlHeader);
    if (ctrlIdx < 0) {
      sheet.insertColumnBefore(1);
      sheet.getRange(reg.headerRow, 1).setValue(src.control.controlHeader);
      ctrlIdx = 0;
    } else if (ctrlIdx > 0) {
      const maxRows = sheet.getMaxRows();
      const vals = sheet.getRange(1, ctrlIdx + 1, maxRows, 1).getValues();
      sheet.insertColumnBefore(1);
      sheet.getRange(1, 1, maxRows, 1).setValues(vals);
      sheet.deleteColumn(ctrlIdx + 2);
      ctrlIdx = 0;
    }
    const ctrlCol = ctrlIdx + 1;
    const lastRow = Math.max(sheet.getMaxRows(), 200);
    sheet.getRange(reg.dataStartRow, ctrlCol, lastRow - reg.dataStartRow + 1, 1)
      .setDataValidation(SpreadsheetApp.newDataValidation().requireCheckbox().build());
    installed.push(src.name);
  });
  const msg = 'Lead-sheet checkboxes installed:\n' + installed.join('\n') +
    (missing.length ? '\n\nNot installed:\n' + missing.join('\n') : '');
  Logger.log('[Setup] ' + msg);
  if (!opts || !opts.silent) { SpreadsheetApp.getUi().alert(msg); }
}

/**
 * @function setupActionDashboardCheckboxes
 * @description NEW - Installs checkboxes on the Action Dashboard checkbox
 * columns listed under the Setup sheet header 'Checkbox fields'.
 *
 * A field is skipped (and reported) if its header is not found
 * on the Dashboard yet - add the column, then re-run this.
 * Safe to run multiple times.
 *
 * NOTE: a tick only reaches CRM if the CRM sheet has a column
 * for that field (same header text, or a FIELD MAP row). Add
 * the CRM column first, then run "Refresh FIELD MAP Sheet".
 */
function setupActionDashboardCheckboxes(opts) {
  opts = opts || {};
  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Action Dashboard');
  if (!sheet) {
    if (!opts || !opts.silent) { SpreadsheetApp.getUi().alert('Action Dashboard sheet not found.'); }
    return;
  }

  const reg     = SHEET_REGISTRY['Action Dashboard'];
  const headers = _readHeaderRow(sheet, reg.headerRow);
  const fields  = _getSetupListByHeader('Checkbox fields', DEFAULT_CHECKBOX_FIELDS);
  const installed = [];
  const missing   = [];

  const lastRow = Math.max(sheet.getMaxRows(), 200);
  fields.forEach(function (name) {
    const idx = headers.indexOf(name);
    if (idx < 0) { missing.push(name); return; }
    const col = idx + 1;
    const dataRange = sheet.getRange(reg.dataStartRow, col, lastRow - reg.dataStartRow + 1, 1);
    dataRange.setDataValidation(
      SpreadsheetApp.newDataValidation().requireCheckbox().build()
    );
    installed.push(name);
  });

  Logger.log('[Setup] Action Dashboard checkboxes installed: ' + installed.join(', ') +
    (missing.length ? ' | missing columns: ' + missing.join(', ') : ''));
  SpreadsheetApp.getUi().alert(
    'Action Dashboard checkboxes installed:\n' + installed.join('\n') +
    (missing.length
      ? '\n\nNot found as columns yet (add the column, then re-run):\n' + missing.join('\n')
      : '')
  );
}


/**
 * ============================================================
 *  SECTION 10B : FOLLOW-UP SCHEDULING
 *
 *  "Follow-up" dropdown -> computed "Follow-up date/time" ->
 *  Google Calendar event (with a popup reminder = the timer).
 *
 *  WHY TWO PATHS: a simple onEdit trigger may only touch the
 *  sheet itself - it is NOT allowed to access Calendar. So:
 *    - Simple trigger (onEdit): writes the date/time cell only.
 *    - Menu "Schedule Follow-ups to Calendar": creates events
 *      for every row with a date/time and no event ID yet.
 *    - Optional installable trigger: same as the menu, but
 *      automatic on every Follow-up pick. Install once from the
 *      menu ("Install Follow-up Auto-Scheduling"); it will ask
 *      for Calendar permission the first time it runs.
 *
 *  The event-ID column guards against double-booking: a row with
 *  an event ID is skipped by every later run.
 * ============================================================
 */

/**
 * @function _durationCellToMs
 * @description Turns one Setup duration cell into milliseconds, or null
 * when it is not a duration. Numbers are Sheets serial days
 * (2:00:00 stores as 2/24); Dates are converted from their
 * calendar fields, so 72:00:00 survives (a Date's time-of-day
 * alone would lose days past 24 hours); strings parse as
 * H:MM:SS or H:MM. Zero or negative is not a deferral.
 * @param {Object} v  one Setup duration cell value
 * @returns {number}  the duration in milliseconds, or null when the cell is not a duration
 */
function _durationCellToMs(v) {
  if (v === null || v === undefined || v === '') return null;
  if (typeof v === 'number') {
    if (!(v > 0)) return null;
    return v * 24 * 60 * 60 * 1000;
  }
  if (v instanceof Date) {
    const ms = (Date.UTC(v.getFullYear(), v.getMonth(), v.getDate()) - Date.UTC(1899, 11, 30))
      + ((v.getHours() * 60 + v.getMinutes()) * 60 + v.getSeconds()) * 1000;
    return ms > 0 ? ms : null;
  }
  if (typeof v === 'string') {
    const m = v.trim().match(/^(\d+):(\d{1,2})(?::(\d{1,2}))?$/);
    if (!m) return null;
    const ms = ((parseInt(m[1], 10) * 60 + parseInt(m[2], 10)) * 60 + parseInt(m[3] || '0', 10)) * 1000;
    return ms > 0 ? ms : null;
  }
  return null;
}

/**
 * @function _getFollowUpDurations
 * @description Reads the deferral times from the Setup sheet: the numbers
 * in the column immediately right of the 'Follow-up options'
 * list, paired to their labels by row - so a label's number
 * is what its calculation uses, wherever the list sits. The
 * column counts as the durations column only when its row-1
 * cell is blank or names hours/duration/delay (a neighbouring
 * table's values must never be misread as durations).
 * Returns {} when no usable durations exist (callers then
 * fall back to the hardcoded map).
 * @returns {Object}  the label -> milliseconds map, or {} when no usable durations exist
 */
function _getFollowUpDurations() {
  const out = {};
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SETUP_SHEET_NAME);
    if (!sheet) return out;
    const headers = sheet.getRange(1, 1, 1, sheet.getMaxColumns()).getValues()[0];
    let listCol = -1;
    headers.forEach(function (h, i) {
      if (listCol < 0 && String(h).trim() === 'Follow-up options') listCol = i + 1;
    });
    if (listCol < 0) return out;
    const durCol = listCol + 1;
    const durHeader = String(sheet.getRange(1, durCol).getValue()).trim().toLowerCase();
    if (durHeader !== '' && durHeader.indexOf('hour') < 0 && durHeader.indexOf('duration') < 0 && durHeader.indexOf('delay') < 0) return out;
    const nrows = Math.min(49, sheet.getMaxRows() - 1);
    if (nrows < 1) return out;
    const rows = sheet.getRange(2, listCol, nrows, 2).getValues();
    rows.forEach(function (r) {
      const label = String(r[0]).trim();
      if (!label) return;
      const ms = _durationCellToMs(r[1]);
      if (ms !== null) out[label] = ms;
    });
  } catch (_) {}
  return out;
}

/**
 * @function _resolveFollowUpDateTime
 * @description Turns a Follow-up dropdown option into a Date, or null when
 * the option carries no date ("-- None --", "Custom date/time",
 * or anything unrecognised). The deferral comes from the
 * Setup sheet numbers beside the Follow-up options list when
 * any exist (label-paired, so editing a number changes that
 * option's delay); otherwise the hardcoded map above.
 * @param {string} option  the Follow-up dropdown option
 * @returns {Date}  the computed follow-up date/time, or null when the option carries no date
 */
function _resolveFollowUpDateTime(option) {
  const sheetMap = _getFollowUpDurations();
  let ms;
  if (Object.keys(sheetMap).length > 0) {
    ms = sheetMap[option];
  } else {
    ms = FOLLOW_UP_DURATIONS_MS[option];
  }
  if (ms === undefined) return null;
  return new Date(Date.now() + ms);
}

/**
 * @function _handleFollowUpEdit
 * @description Handles a Follow-up dropdown edit on the Action Dashboard:
 * writes the computed date/time cell (sheet-only, simple-trigger
 * safe). "-- None --" clears the date/time cell. "Custom
 * date/time" leaves the cell alone for manual entry.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet     the Action Dashboard sheet
 * @param {number}                             rowNum    the 1-based row that was edited
 * @param {string[]}                           headers   the sheet's header row
 * @param {Object}                             newValue  the new Follow-up dropdown value
 */
function _handleFollowUpEdit(sheet, rowNum, headers, newValue) {
  const dtIdx = headers.indexOf(FOLLOW_UP_DATETIME_COL);
  if (dtIdx < 0) return; // no date/time column yet - add it, then re-pick
  const dtCell = sheet.getRange(rowNum, dtIdx + 1);
  const option = String(newValue).trim();
  if (option === '-- None --') {
    dtCell.setValue('');
    return;
  }
  const when = _resolveFollowUpDateTime(option);
  if (when) {
    dtCell.setValue(when).setNumberFormat('yyyy-MM-dd HH:mm');
  }
  // "Custom date/time" and unknown values: leave the cell alone.
}

/**
 * @function _createCalendarEventForRow
 * @description Creates the calendar event for ONE Dashboard row, if it has a
 * follow-up date/time and no event yet. Returns 'created',
 * 'already', or 'no-date'. Safe to call repeatedly.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet    the Action Dashboard sheet
 * @param {number}                             rowNum   the 1-based row to schedule
 * @param {string[]}                           headers  the sheet's header row
 * @returns {string}  'created', 'already', or 'no-date'
 */
function _createCalendarEventForRow(sheet, rowNum, headers) {
  const dtIdx = headers.indexOf(FOLLOW_UP_DATETIME_COL);
  const idIdx = headers.indexOf(FOLLOW_UP_EVENT_ID_COL);
  if (dtIdx < 0) return 'no-date';

  const lastCol = sheet.getLastColumn();
  const row = sheet.getRange(rowNum, 1, 1, lastCol).getValues()[0];
  const valAt = function (name) {
    const i = headers.indexOf(name);
    return i >= 0 ? row[i] : '';
  };

  if (idIdx >= 0) {
    const existingId = row[idIdx];
    if (existingId !== '' && existingId !== null && existingId !== undefined) return 'already';
  }

  let when = row[dtIdx];
  if (when === '' || when === null || when === undefined) {
    // No date/time yet - try computing it from the dropdown value.
    when = _resolveFollowUpDateTime(String(valAt(FOLLOW_UP_COL)).trim());
    if (when) sheet.getRange(rowNum, dtIdx + 1).setValue(when).setNumberFormat('yyyy-MM-dd HH:mm');
  }
  if (!when) return 'no-date';

  const name    = valAt('Full name');
  const company = valAt('Company Name');
  const phone   = valAt('Phone');
  const email   = valAt('Email');
  const notes   = valAt('Notes');

  let cal = null;
  if (CALENDAR_NAME) {
    const matches = CalendarApp.getCalendarsByName(CALENDAR_NAME);
    if (matches.length > 0) cal = matches[0];
  }
  if (!cal) cal = CalendarApp.getDefaultCalendar();

  const start = new Date(when);
  const end   = new Date(start.getTime() + FOLLOW_UP_EVENT_MINUTES * 60 * 1000);
  const title = 'Callback: ' + (name || 'Customer') + (company ? ' (' + company + ')' : '');
  const descParts = [];
  if (phone) descParts.push('Phone: ' + phone);
  if (email) descParts.push('Email: ' + email);
  if (notes) descParts.push('Notes: ' + notes);
  descParts.push('From CRM Action Dashboard');

  const event = cal.createEvent(title, start, end, { description: descParts.join('\n') });
  try { event.addPopupReminder(FOLLOW_UP_REMINDER_MINUTES); } catch (_) { /* reminders optional */ }

  if (idIdx >= 0) sheet.getRange(rowNum, idIdx + 1).setValue(event.getId());
  Logger.log('[FollowUp] Event created for row ' + rowNum + ': ' + title + ' at ' + start);
  return 'created';
}

/**
 * @function _followUpDateTimeToDate
 * @description BS (Nov 6, 2026): normalises a Follow-up date/time value
 * (a Date from a form/CRM cell, or a 'yyyy-MM-dd' / 'yyyy-MM-dd HH:mm'
 * string) into a Date, or null when there is no follow-up. A date with
 * no time (midnight) becomes 10:00 - a callback needs a time of day,
 * and midnight is never it.
 * @param {*} v  the raw value
 * @returns {Date|null}
 */
function _followUpDateTimeToDate(v) {
  let d = null;
  if (v instanceof Date) {
    if (isNaN(v.getTime())) return null;
    d = new Date(v.getTime());
  } else if (typeof v === 'string') {
    const s = v.trim();
    if (!s) return null;
    const m = s.match(/^(\d{4})-(\d{2})-(\d{2})(?:[ T](\d{1,2}):(\d{2})(?::(\d{2}))?)?$/);
    if (!m) return null;
    d = new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]),
      m[4] !== undefined ? Number(m[4]) : 0, m[5] !== undefined ? Number(m[5]) : 0, m[6] !== undefined ? Number(m[6]) : 0);
  } else {
    return null;
  }
  if (d.getHours() === 0 && d.getMinutes() === 0 && d.getSeconds() === 0) d.setHours(10, 0, 0, 0);
  return d;
}

/**
 * @function _ensureFollowUpIdColumns
 * @description BS (Nov 6, 2026): appends the 'Calendar event ID' and
 * 'Task ID' guard columns to CRM when they are missing (pattern after
 * _ensureNameColumns). Live CRM already has them (BZ/CA, added Nov 6,
 * 2026); this is the safety net for other copies.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} crmSheet  the CRM sheet
 */
function _ensureFollowUpIdColumns(crmSheet) {
  const headers = _readHeaderRow(crmSheet, SHEET_REGISTRY['CRM'].headerRow);
  if (headers.indexOf('Calendar event ID') < 0) {
    crmSheet.getRange(1, crmSheet.getLastColumn() + 1).setValue('Calendar event ID');
  }
  const headers2 = _readHeaderRow(crmSheet, SHEET_REGISTRY['CRM'].headerRow);
  if (headers2.indexOf('Task ID') < 0) {
    crmSheet.getRange(1, crmSheet.getLastColumn() + 1).setValue('Task ID');
  }
}

/**
 * @function _createFollowUpRemindersForRow
 * @description BS (Nov 6, 2026): creates the Calendar event (30 min,
 * 30-min popup reminder) AND the Google Task for one saved CRM row,
 * when its record carries a follow-up date/time. Both IDs are written
 * back into the row's guard columns, so a later save or sweep never
 * double-books. A row with an ID already stored skips that half.
 * The Tasks half is guarded (typeof Tasks) so the calendar half still
 * works before Luke enables the Tasks advanced service in Apps Script.
 * Returns a message fragment ('' when there is no follow-up).
 * @param {GoogleAppsScript.Spreadsheet.Sheet} crmSheet  the CRM sheet
 * @param {number} targetRow  the 1-based CRM row
 * @param {Object} record  the saved record (CRM-header keys)
 * @returns {string}
 */
function _createFollowUpRemindersForRow(crmSheet, targetRow, record) {
  const when = _followUpDateTimeToDate(record['Follow-up date/time']);
  if (!when) return '';
  _ensureFollowUpIdColumns(crmSheet);
  const headers = _readHeaderRow(crmSheet, SHEET_REGISTRY['CRM'].headerRow);
  const map = _headersToMap(headers);
  const eventCol = map['Calendar event ID'];
  const taskCol = map['Task ID'];
  const row = crmSheet.getRange(targetRow, 1, 1, crmSheet.getLastColumn()).getValues()[0];
  const existingEvent = eventCol !== undefined ? String(row[eventCol - 1] || '').trim() : '';
  const existingTask = taskCol !== undefined ? String(row[taskCol - 1] || '').trim() : '';
  const name = String(record['Customer Name *'] || record['Email'] || 'Customer').trim();
  const company = String(record['Company Name'] || '').trim();
  const title = 'Callback: ' + name + (company ? ' (' + company + ')' : '');
  const parts = [];
  if (record['Phone*']) parts.push('Phone: ' + record['Phone*']);
  if (record['Email']) parts.push('Email: ' + record['Email']);
  if (record['Follow-up']) parts.push('Follow-up: ' + record['Follow-up']);
  parts.push('From CRM');
  const desc = parts.join('\n');
  const out = [];
  if (!existingEvent && eventCol !== undefined) {
    try {
      let cal = null;
      if (CALENDAR_NAME) { const m = CalendarApp.getCalendarsByName(CALENDAR_NAME); if (m.length > 0) cal = m[0]; }
      if (!cal) cal = CalendarApp.getDefaultCalendar();
      const end = new Date(when.getTime() + FOLLOW_UP_EVENT_MINUTES * 60 * 1000);
      const event = cal.createEvent(title, when, end, { description: desc });
      try { event.addPopupReminder(FOLLOW_UP_REMINDER_MINUTES); } catch (_) {}
      crmSheet.getRange(targetRow, eventCol).setValue(event.getId());
      out.push('calendar event created');
    } catch (err) {
      Logger.log('[FollowUp] Calendar event failed for row ' + targetRow + ': ' + err.message);
      out.push('calendar event FAILED (' + err.message + ')');
    }
  } else if (existingEvent) {
    out.push('calendar event already booked');
  }
  if (!existingTask && taskCol !== undefined) {
    if (typeof Tasks !== 'undefined' && Tasks && Tasks.Tasks && Tasks.Tasks.insert) {
      try {
        const due = when.getFullYear() + '-' + ('0' + (when.getMonth() + 1)).slice(-2) + '-' + ('0' + when.getDate()).slice(-2) + 'T00:00:00Z';
        const task = Tasks.Tasks.insert({ title: title, notes: desc, due: due }, 'default');
        if (task && task.id) crmSheet.getRange(targetRow, taskCol).setValue(task.id);
        out.push('to-do task created');
      } catch (err) {
        Logger.log('[FollowUp] Task failed for row ' + targetRow + ': ' + err.message);
        out.push('to-do task FAILED (' + err.message + ')');
      }
    } else {
      out.push('to-do task skipped - enable the Tasks service in Apps Script (Services +) and save again');
    }
  } else if (existingTask) {
    out.push('to-do task already booked');
  }
  return '\nFollow-up reminders: ' + out.join('; ') + '.';
}

/**
 * @function scheduleCrmFollowUps
 * @description BS (Nov 6, 2026): menu sweep - walks every CRM row and
 * creates the Calendar event + Google Task for each row that has a
 * follow-up date/time and no reminder IDs yet (catches rows saved
 * before BS, and any strays). Rows with IDs already stored are
 * skipped, so running it twice never double-books. Supersedes the
 * form-grid scheduler scheduleFollowUpEvents, whose form layout has
 * no 'Calendar event ID' column (see its own comment).
 */
function scheduleCrmFollowUps() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const crmSheet = ss.getSheetByName('CRM');
  if (!crmSheet) { ui.alert('CRM sheet not found.'); return; }
  _ensureFollowUpIdColumns(crmSheet);
  const reg = SHEET_REGISTRY['CRM'];
  const headers = _readHeaderRow(crmSheet, reg.headerRow);
  const map = _headersToMap(headers);
  const lastRow = crmSheet.getLastRow();
  let created = 0, skipped = 0;
  if (lastRow >= reg.dataStartRow) {
    for (let r = reg.dataStartRow; r <= lastRow; r++) {
      const row = crmSheet.getRange(r, 1, 1, crmSheet.getLastColumn()).getValues()[0];
      const at = function (h) { return map[h] !== undefined ? row[map[h] - 1] : ''; };
      const rec = {
        'Customer Name *': at('Customer Name *'),
        'Company Name': at('Company Name'),
        'Phone*': at('Phone*'),
        'Email': at('Email'),
        'Follow-up': at('Follow-up'),
        'Follow-up date/time': at('Follow-up date/time')
      };
      const res = _createFollowUpRemindersForRow(crmSheet, r, rec);
      if (res && res.indexOf('created') >= 0) created++;
      else skipped++;
    }
  }
  ui.alert('Follow-ups scheduled: ' + created + ' CRM row(s) got new reminder(s), ' + skipped + ' row(s) skipped (no follow-up date or already booked).');
}

/**
 * @function scheduleFollowUpEvents
 * @description Menu action: creates calendar events for every Action Dashboard
 * row that has a follow-up date/time and no event yet.
 */
function scheduleFollowUpEvents() {
  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Action Dashboard');
  if (!sheet) {
    SpreadsheetApp.getUi().alert('Action Dashboard sheet not found.');
    return;
  }
  const reg     = SHEET_REGISTRY['Action Dashboard'];
  const headers = _readHeaderRow(sheet, reg.headerRow);
  const lastRow = sheet.getLastRow();
  let created = 0;
  let skipped = 0;
  if (lastRow >= reg.dataStartRow) {
    for (let r = reg.dataStartRow; r <= lastRow; r++) {
      const result = _createCalendarEventForRow(sheet, r, headers);
      if (result === 'created') created++;
      else skipped++;
    }
  }
  SpreadsheetApp.getUi().alert(
    'Follow-ups scheduled: ' + created + ' event(s) created, ' + skipped + ' row(s) skipped (no date or already booked).'
  );
}

/**
 * @function onFollowUpEditInstallable
 * @description Installable-trigger handler: fires on every sheet edit, but only
 * acts on Follow-up picks in the Action Dashboard. The simple
 * onEdit trigger handles routing and date/time writing; this one
 * only adds the calendar event, so the two never double up.
 * @param {GoogleAppsScript.Events.SheetsOnEdit} e  the edit event
 */
function onFollowUpEditInstallable(e) {
  try {
    const sheet = e.range.getSheet();
    if (sheet.getName() !== 'Action Dashboard') return;
    const reg = SHEET_REGISTRY['Action Dashboard'];
    const headers = _readHeaderRow(sheet, reg.headerRow);
    const followUpIdx = headers.indexOf(FOLLOW_UP_COL);
    if (followUpIdx < 0) return;
    if (e.range.getColumn() !== followUpIdx + 1) return;
    if (e.range.getRow() <= reg.headerRow) return;
    _createCalendarEventForRow(sheet, e.range.getRow(), headers);
  } catch (err) {
    Logger.log('[FollowUp Trigger ERROR] ' + err.message);
  }
}

/**
 * ============================================================
 *  SECTION 10C : ACTION DASHBOARD FORM LAYOUT
 *
 *  Oct 27, 2026 - from Luke's SECOND screenshot of the dev copy:
 *  he rearranged the form by hand again. The Dashboard is a
 *  single-record FORM, not a grid: seven blocks, each a bold
 *  header row with the value row directly beneath it:
 *
 *    Block 1 (rows 1-2) : Status, Full name, Company Name,
 *      Phone, Email, Position, Intent, Lead Source
 *    Row 3              : spacer
 *    Block 2 (rows 4-5) : Call time, Info to be sent,
 *      Follow-up, Follow-up date/time, Notes
 *    Row 6              : Log Time button (a drawing, assigned
 *      to logCallTime by hand - code cannot place drawings)
 *    Row 7              : spacer
 *    Block 3 (rows 8-9) : City, Province/State, Street
 *      Address, Postal/Zip, Country, City & Province,
 *      New Status
 *    Row 10             : spacer
 *    Row 11             : "Additional Quick notes" title only
 *    Block 4 (rows 12-13): Brand dropdown + checkbox fields (Setup 'Brands' + 'Checkbox fields' lists)
 *    Row 14             : spacer
 *    Block 5 (rows 15-16): checkbox fields (Setup 'Checkbox fields' list)
 *    Row 17             : spacer
 *    Block 6 (rows 18-19): "Future Use" checkbox slots
 *
 *  Setup rebuilds the form FRESH (Oct 27): it clears the whole
 *  sheet, then writes headers, borders, formatting and
 *  validations. Values are NOT preserved - Repair is the path
 *  that moves values (it calls setup with preserveValues).
 *  Status gets the workflow dropdown ONLY when its cell has no
 *  validation yet, so setup never overwrites a list set by hand
 *  (Oct 27: the Status dropdown went missing, and setup must
 *  not be the thing that removes it).
 *
 *  The grid transfer engine (Meta Leads -> Dashboard, Dashboard
 *  -> CRM, view push/pull) does NOT understand this layout, so
 *  it refuses to run against a form-layout Dashboard instead of
 *  writing partial records. Form load and form save are built in
 *  Section 10D; the CRM menu is their front door.
 *  The form also has no "Calendar event ID" column, so calendar
 *  events cannot be created from form follow-ups yet.
 * ============================================================
 */


/**
 * Block layout, in Luke's Oct 27 rearranged order (second
 * rearrangement - see the section comment above). headerRow /
 * valueRow are 1-based sheet rows; fields are the header texts
 * for blocks 1-3. Checkbox blocks (rows 12+) carry placeholders
 * here: setup overwrites them from the Setup sheet column J
 * list, and runtime reads the LIVE header cells anyway, so a
 * retyped header is what the code uses. "Additional Quick
 * notes" is a title only, not a field.
 */
// AV: seed layout for first-run setup only - live positions come from the Headers Location table.
const ACTION_FORM_BLOCKS = [
  { headerRow: 1,  valueRow: 2,  fields: ['Status', 'Full name', 'Company Name', 'Phone', 'Email', 'Position', 'Intent', 'Lead Source'] },
  { headerRow: 4,  valueRow: 5,  fields: ['Call time', 'Info to be sent', 'Follow-up', 'Follow-up date/time', 'Notes'] },
  { headerRow: 8,  valueRow: 9,  fields: ['City', 'Province/State', 'Street Address', 'Postal/Zip', 'Country', 'City & Province', 'New Status'] },
  { headerRow: 12, valueRow: 13, fields: ['Future Use', 'Future Use', 'Future Use', 'Future Use', 'Future Use', 'Future Use'] },
  { headerRow: 15, valueRow: 16, fields: ['Future Use', 'Future Use', 'Future Use', 'Future Use', 'Future Use', 'Future Use'] },
  { headerRow: 18, valueRow: 19, fields: ['Future Use', 'Future Use', 'Future Use', 'Future Use', 'Future Use', 'Future Use'] },
  { headerRow: 20, valueRow: 21, fields: ['First Name', 'Last Name'] }
];

/**
 * The old vertical address stack (title row 3, labels in one
 * column, values beside them) is GONE: Luke's Oct 27
 * rearrangement made address a plain horizontal block (block
 * 3, rows 8-9), so it lives in ACTION_FORM_BLOCKS like every
 * other block and needs no special handling anywhere.
 */

/**
 * Title only - no value cell, never mapped to CRM. Lives in a
 * merged cell (Luke, Oct 27): columns col..col+colSpan-1 of its row.
 */
const NOTES_TITLE = { row: 11, col: 2, colSpan: 3, text: 'Additional Quick notes' };

/**
 * New stage list options, verbatim from the Oct 27 New Status
 * dropdown screenshot (Luke, Oct 27: this is the NEW stage list,
 * not the old one - the OLD stage/status list is the Status
 * workflow list: -- In Progress --, Save to CRM, On Hold,
 * Dropped). Shown on the form as "New Status": the pipeline
 * stage reached after a call. Spelled "New Status" here; his
 * screenshots render "New Staus" - say the word if the literal
 * typo spelling is what he wants kept.
 */
const STAGE_OPTIONS = [
  '-- None --',
  'Initial Contact',
  'Info Sent',
  'Pricing sent',
  'Online account Set',
  'First Order',
  'Regular Client'
];
const NEW_STATUS_OPTIONS = STAGE_OPTIONS;

const ACTION_FORM_CALL_TIME_COL = 'Call time';

/**
 * Bumped on each delivered copy - shown in the setup alert so
 * Luke can confirm which copy is pasted in the editor.
 */
const SCRIPT_VERSION = '2026-11-21-BU';  // BU: menu name from Setup MENU_NAME, default 'CRM Menu'; sidebar menu line included (Nov 21, 2026)

/**
 * @function _isActionFormLayout
 * @description True when the Action Dashboard is in the form layout: row 1
 * holds the contact block and row 4 holds the follow-up block.
 * A grid-layout Dashboard never has "Follow-up" as a row-4
 * header, so this cleanly tells the two layouts apart.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet  the Action Dashboard sheet
 * @returns {boolean}  true when the Action Dashboard is in the form layout
 */
function _isActionFormLayout(sheet) {
  if (!sheet) return false;
  try {
    const grid = _readFormValues(sheet);
    const row1 = (grid[0] || []).map(function (v) { return String(v).trim(); });
    const row4 = (grid[3] || []).map(function (v) { return String(v).trim(); });
    return row1.indexOf('Full name') >= 0 &&
           row4.indexOf(FOLLOW_UP_COL) >= 0 &&
           row4.indexOf(FOLLOW_UP_DATETIME_COL) >= 0;
  } catch (_) {
    return false;
  }
}

/**
 * ============================================================
 *  SETUP SHEET : USER-EDITABLE COLORS + DROPDOWN LISTS
 *  + YOUR DETAILS
 *
 *  Oct 27, 2026 (Luke): a "Setup" tab holds the form's colors,
 *  the three dropdown lists, and universal user variables (name,
 *  phone, email, company) as plain values people can edit, and
 *  setup reads them from there instead of hardcoded values. The
 *  Action Dashboard wipe in setup never touches this tab.
 *  Layout (every table found by its header/label text, never
 *  by column letter, so moving a table never breaks its
 *  readers): colors (label/value pairs), dropdown lists
 *  (headers 'Status options', 'Follow-up options', 'New Status
 *  options', values from row 2), your details (title 'Your
 *  details', labels beneath, values beside), checkbox names
 *  (header 'Checkbox fields', values from row 2), notes at
 *  A11:A14. Two constraints live in the sheet's
 *  own notes: keep an entry exactly "Save to CRM" in the Status
 *  list (the Status trigger matches that exact text), and
 *  follow-up picks invented in the list get no automatic date.
 *  Seeding rule: ensureSetupSheet fills ONLY empty cells, never
 *  overwrites a value already there - so a Setup sheet created
 *  by an earlier version gains the new sections on the next
 *  setup run, with every existing edit intact.
 * ============================================================
 */

const SETUP_SHEET_NAME = 'Setup';
const SETUP_COLOR_DEFAULTS = { sheetBg: '#EDEDED', cellBg: '#FFFFFF', border: '#A6A6A6' };

/**
 * @function ensureSetupSheet
 * @description Creates the Setup sheet on first run, or seeds any missing
 * section into an existing one (colors, dropdown lists,
 * checkbox names, your details, notes). Only empty cells are
 * ever written, so user edits are safe. Returns the sheet.
 * @returns {GoogleAppsScript.Spreadsheet.Sheet}  the Setup sheet
 */
function ensureSetupSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SETUP_SHEET_NAME);
  if (!sheet) sheet = ss.insertSheet(SETUP_SHEET_NAME);
  // Colors: label/value pairs, seeded only when the label is
  // nowhere on the sheet yet, so moving the table never
  // resurrects a copy at A:B.
  [
    ['Sheet background color', SETUP_COLOR_DEFAULTS.sheetBg],
    ['Form cell color', SETUP_COLOR_DEFAULTS.cellBg],
    ['Border color', SETUP_COLOR_DEFAULTS.border]
  ].forEach(function (c, i) {
    if (_sheetContainsText(sheet, c[0])) return;
    const labelCell = sheet.getRange(1 + i, 1);
    const valueCell = sheet.getRange(1 + i, 2);
    if (String(labelCell.getValue()).trim() === '') labelCell.setValue(c[0]).setFontWeight('bold');
    if (String(valueCell.getValue()).trim() === '') valueCell.setValue(c[1]).setBackground(c[1]);
  });
  // Dropdown lists: seeded under their header names, so a
  // moved list is topped up in place and never recreated
  // at its old column (same guard as Checkbox fields).
  _seedSetupList(sheet, 'Status options', 4, ['-- In Progress --', 'Save to CRM', 'On Hold', 'Dropped']);
  _seedSetupList(sheet, 'Follow-up options', 5, FOLLOW_UP_OPTIONS, FOLLOW_UP_DURATION_DAYS);
  _seedSetupList(sheet, 'New Status options', 6, NEW_STATUS_OPTIONS);
  _seedSetupList(sheet, 'Brands', 19, ['Brand 3', 'Brand 4', 'Brand 1']);
  _seedSetupList(sheet, 'Info to be sent', 18, INFO_TO_BE_SENT_VALUES);
  // Checkbox fields: names for the form's checkbox headers.
  // Found by header name, not column letter (Luke moved the
  // list from J to M): seed column J only when no sheet
  // already carries a 'Checkbox fields' header anywhere.
  const _setupHdr = sheet.getRange(1, 1, 1, sheet.getMaxColumns()).getValues()[0];
  const _hasCheckboxHdr = _setupHdr.some(function (h) { return String(h).trim() === 'Checkbox fields'; });
  if (!_hasCheckboxHdr) {
    const checkboxHeader = sheet.getRange('J1');
    if (String(checkboxHeader.getValue()).trim() === '') checkboxHeader.setValue('Checkbox fields').setFontWeight('bold');
    DEFAULT_CHECKBOX_FIELDS.forEach(function (v, i) {
      const cell = sheet.getRange(2 + i, 10);
      if (String(cell.getValue()).trim() === '') cell.setValue(v);
    });
  }
  // Your details: label/value table, seeded under its title
  // wherever that title sits (legacy H:I when new). Name, email +
  // brand are prefilled from Luke's known details; the rest
  // are his to fill. Universal user variables the email
  // templates will use when they are built.
  _seedSetupDetails(sheet, [
    ['Your name', 'Luke Marshall'],
    ['Your phone', ''],
    ['Your email', 'you@example.com'],
    ['Company name', ''],
    ['Company address', ''],
    ['Company phone', ''],
    ['Website', ''],
    ['Brand', 'Brand 3']
  ]);
  // Notes (A11:A13).
  [
    'Colors: edit the color values beside their labels (hex colors like #EDEDED), then run Setup actions > Rebuild Dashboard to apply them.',
    'Dropdowns: edit the lists under their headers (Status options, Follow-up options, New Status options), then run setup to rebuild the dropdowns. Keep an entry exactly "Save to CRM" in the Status list, or picking a status will not save (menu Save form to CRM always works). Follow-up picks you invent get no automatic date - type it by hand. The numbers beside the Follow-up options list are the deferral times (hours:minutes:seconds) used to compute Follow-up date/time - change a number to change the delay for that option.',
    'Your details: fill in the values beside the Your details labels (name, phone, email, company, brand). Email templates will use these values when they are built - no need to retype them per email.',
    'Checkbox fields: edit the list under the \'Checkbox fields\' header, then run setup to rewrite the checkbox headers. A checkbox slot with no name shows as "Future Use". Retyping a header on the form itself also works - the code reads the live header, not a hardcoded name.'
  ].forEach(function (text, i) {
    const cell = sheet.getRange(11 + i, 1);
    if (String(cell.getValue()).trim() === '') cell.setValue(text);
  });
  sheet.getRange('A11:F14').setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
  sheet.setRowHeight(11, 45);
  sheet.setRowHeight(12, 60);
  sheet.setRowHeight(13, 30);
  sheet.setRowHeight(14, 45);
  sheet.setColumnWidth(1, 200);
  sheet.setColumnWidth(2, 120);
  sheet.setColumnWidth(4, 190);
  sheet.setColumnWidth(5, 210);
  sheet.setColumnWidth(6, 190);
  sheet.setColumnWidth(8, 160);
  sheet.setColumnWidth(9, 240);
  sheet.setColumnWidth(10, 210);
  return sheet;
}

/**
 * @function _getFormStyle
 * @description Reads the form colors from the Setup sheet (by color label,
 * legacy B1:B3), falling
 * back to the defaults when the sheet is missing or a value is
 * not a hex color. Safe in any trigger (reads only).
 * @returns {Object}  the form colors: { sheetBg, cellBg, border } (hex strings, defaults when missing or invalid)
 */
function _getFormStyle() {
  const style = { sheetBg: SETUP_COLOR_DEFAULTS.sheetBg, cellBg: SETUP_COLOR_DEFAULTS.cellBg, border: SETUP_COLOR_DEFAULTS.border };
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SETUP_SHEET_NAME);
    if (!sheet) return style;
    const bg = _findLabelValue(sheet, 'Sheet background color') || String(sheet.getRange('B1').getValue()).trim();
    const cell = _findLabelValue(sheet, 'Form cell color') || String(sheet.getRange('B2').getValue()).trim();
    const bd = _findLabelValue(sheet, 'Border color') || String(sheet.getRange('B3').getValue()).trim();
    if (/^#[0-9A-Fa-f]{6}$/.test(bg)) style.sheetBg = bg;
    if (/^#[0-9A-Fa-f]{6}$/.test(cell)) style.cellBg = cell;
    if (/^#[0-9A-Fa-f]{6}$/.test(bd)) style.border = bd;
  } catch (_) {}
  return style;
}

/**
 * @function _getSetupListByHeader
 * @description Reads one dropdown list from the Setup sheet by its row-1
 * HEADER TEXT (not a fixed column letter), values from row 2
 * down, blanks ignored. Falls back to the given list when the
 * sheet is missing, the header is not found, or the column is
 * empty. This is how the checkbox list is read, so moving it
 * (column J -> M, Oct 27) does not break it.
 * @param {string}   headerText  the row-1 header text of the list
 * @param {string[]} fallback    the list to use when the sheet is missing, the header is not found, or the column is empty
 * @returns {string[]}  the dropdown list, or the fallback when the sheet is missing, the header is not found, or the column is empty
 */
function _getSetupListByHeader(headerText, fallback) {
  if (_bkCache && _bkCache.lists && _bkCache.lists[headerText]) return _bkCache.lists[headerText].slice();
  var result = fallback;
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SETUP_SHEET_NAME);
    if (sheet) {
      const headers = sheet.getRange(1, 1, 1, sheet.getMaxColumns()).getValues()[0];
      let col = -1;
      headers.forEach(function (h, i) {
        if (col < 0 && String(h).trim() === headerText) col = i;
      });
      if (col >= 0) {
        const values = sheet.getRange(2, col + 1, 49, 1).getValues()
          .map(function (r) { return String(r[0]).trim(); })
          .filter(function (v) { return v !== ''; });
        if (values.length > 0) result = values;
      }
    }
  } catch (_) {}
  if (_bkCache && _bkCache.lists) _bkCache.lists[headerText] = result.slice();
  return result;
}

/**
 * @function _sheetContainsText
 * @description True when any cell in the first 40 rows holds exactly this
 * text (trimmed). Used to tell whether a moved table already
 * exists somewhere before seeding a fresh copy of it.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet  the sheet to search
 * @param {string}                             text   the exact text to look for (trimmed)
 * @returns {boolean}  true when any cell in the first 40 rows holds exactly this text
 */
function _sheetContainsText(sheet, text) {
  try {
    const lastCol = sheet.getLastColumn();
    const lastRow = Math.min(sheet.getLastRow(), 40);
    if (lastCol < 1 || lastRow < 1) return false;
    const vals = sheet.getRange(1, 1, lastRow, lastCol).getValues();
    for (let r = 0; r < vals.length; r++) {
      for (let c = 0; c < vals[r].length; c++) {
        if (String(vals[r][c]).trim() === text) return true;
      }
    }
  } catch (_) {}
  return false;
}

/**
 * @function _findLabelValue
 * @description Finds the value beside a label anywhere on the sheet (the
 * cell immediately to its right), or null. Used for the
 * colors table, whose rows are label/value pairs with no
 * header row of their own.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet  the sheet to search
 * @param {string}                             label  the label text to find
 * @returns {string}  the value beside the label, or null
 */
function _findLabelValue(sheet, label) {
  try {
    const lastCol = sheet.getLastColumn();
    const lastRow = Math.min(sheet.getLastRow(), 40);
    if (lastCol < 1 || lastRow < 1) return null;
    const vals = sheet.getRange(1, 1, lastRow, lastCol).getValues();
    for (let r = 0; r < vals.length; r++) {
      for (let c = 0; c < vals[r].length; c++) {
        if (String(vals[r][c]).trim() === label) {
          return c + 1 < vals[r].length ? String(vals[r][c + 1]).trim() : null;
        }
      }
    }
  } catch (_) {}
  return null;
}

/**
 * Per-execution cache for the Setup brand: Apps Script globals
 * live only for one execution (a menu click, a trigger run),
 * so this reads the Setup sheet at most once per run and can
 * never serve a stale brand to a later run. Do NOT move this
 * into Properties: the brand must follow the sheet live.
 */
var _SETUP_BRAND_CACHE = null;

/**
 * @function _getSetupBrand
 * @description The salesperson's brand from Setup > Your details,
 * key USER_BRAND, value beside it. BQ: it must read USER_BRAND
 * specifically - the old scan for the plain label 'Brand' hit
 * the Dashboard Headers Location table first (Setup V11 'Brand'
 * -> W11 'C11', its header location) and returned 'C11' for
 * every lead load, never reaching USER_BRAND = Brand 3.
 * No 'Brand' fallback: a blank USER_BRAND leaves Brand blank,
 * and callers then leave Brand untouched instead of inventing
 * a value (and never 'C11' again).
 * @returns {string}  the salesperson's brand from Setup > Your details, or '' when missing or blank
 */
function _getSetupBrand() {
  if (_SETUP_BRAND_CACHE !== null) return _SETUP_BRAND_CACHE;
  _SETUP_BRAND_CACHE = '';
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SETUP_SHEET_NAME);
    if (sheet) {
      const v = _findLabelValue(sheet, 'USER_BRAND');
      if (v) _SETUP_BRAND_CACHE = v;
    }
  } catch (_) {}
  return _SETUP_BRAND_CACHE;
}

/**
 * @function _getMenuName
 * @description The spreadsheet menu name from Setup > Your details,
 * key MENU_NAME, value beside it. Blank, missing or unreadable
 * returns 'CRM Menu'. Safe to call from onOpen (simple trigger):
 * any read failure returns 'CRM Menu'.
 * @returns {string}  the menu name from Setup, or 'CRM Menu' when blank or unreadable
 */
function _getMenuName() {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SETUP_SHEET_NAME);
    if (sheet) {
      const v = _findLabelValue(sheet, 'MENU_NAME');
      if (v && String(v).trim()) return String(v).trim();
    }
  } catch (_) {}
  return 'CRM Menu';
}

/**
 * @function _seedSetupList
 * @description Seeds one Setup list under its header name: tops up the
 * blanks beneath the existing header wherever it sits, and
 * only creates the table when no such header exists - at its
 * legacy column when that header cell is free, else appended
 * past the last column. Never recreates a moved table at its
 * old column.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet        the Setup sheet
 * @param {string}                             header       the list's header name
 * @param {number}                             legacyCol    the legacy 1-based column for a new table
 * @param {string[]}                           values       the values to seed beneath the header
 * @param {Array}                              [durations]  optional paired durations for the values (Follow-up options only)
 */
function _seedSetupList(sheet, header, legacyCol, values, durations) {
  let col = -1;
  try {
    const headers = sheet.getRange(1, 1, 1, sheet.getMaxColumns()).getValues()[0];
    headers.forEach(function (h, i) {
      if (col < 0 && String(h).trim() === header) col = i + 1;
    });
  } catch (_) {}
  if (col < 0) {
    if (String(sheet.getRange(1, legacyCol).getValue()).trim() === '') col = legacyCol;
    else col = sheet.getLastColumn() + 1;
    sheet.getRange(1, col).setValue(header).setFontWeight('bold');
  }
  values.forEach(function (v, i) {
    const cell = sheet.getRange(2 + i, col);
    if (String(cell.getValue()).trim() === '') cell.setValue(v);
  });
  // Paired durations (Follow-up options only): numbers in the
  // column immediately right of the list, blanks only, and
  // only when that column's top cell is blank (no neighbouring
  // table there to corrupt). null = no number for that row.
  if (durations) {
    const durCol = col + 1;
    if (String(sheet.getRange(1, durCol).getValue()).trim() === '') {
      durations.forEach(function (d, i) {
        if (d === null || d === undefined) return;
        const cell = sheet.getRange(2 + i, durCol);
        if (String(cell.getValue()).trim() === '') cell.setValue(d).setNumberFormat('[h]:mm:ss');
      });
    }
  }
}

/**
 * @function _seedSetupDetails
 * @description Seeds the Your details table under its title wherever that
 * title sits (labels beneath it, values beside them), or at
 * the legacy H:I when new, or appended when H1 is taken.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet    the Setup sheet
 * @param {Array}                              details  label/value pairs to seed under the 'Your details' title
 */
function _seedSetupDetails(sheet, details) {
  let col = -1;
  try {
    const headers = sheet.getRange(1, 1, 1, sheet.getMaxColumns()).getValues()[0];
    headers.forEach(function (h, i) {
      if (col < 0 && String(h).trim() === 'Your details') col = i + 1;
    });
  } catch (_) {}
  if (col < 0) {
    if (String(sheet.getRange(1, 8).getValue()).trim() === '') col = 8;
    else col = sheet.getLastColumn() + 1;
    sheet.getRange(1, col).setValue('Your details').setFontWeight('bold');
  }
  details.forEach(function (d, i) {
    const labelCell = sheet.getRange(2 + i, col);
    const valueCell = sheet.getRange(2 + i, col + 1);
    if (String(labelCell.getValue()).trim() === '') labelCell.setValue(d[0]);
    if (String(valueCell.getValue()).trim() === '' && d[1] !== '') valueCell.setValue(d[1]);
  });
}

/**
 * @function openSetupSheet
 * @description Menu: Adjust Dashboard Formatting - opens the Setup sheet
 * so the Dashboard's formatting can be adjusted. Creates/seeds it
 * first if needed. The tables involved in the Dashboard's format
 * are: the Dashboard colors (Sheet background color, Form cell
 * color, Border color), Status options, Follow-up options (with
 * their deferral durations), New Status options, Brands, Checkbox
 * fields, Info to be sent, and the Dashboard Header Location
 * table. The same Setup sheet also holds Your details, Routing
 * Direction and Template Links. Edit a table, then
 * run Setup actions > Rebuild Dashboard to apply it to the
 * Dashboard. Run from: CRM > Setup actions > Adjust
 * Dashboard Formatting.
 */
function openSetupSheet() {
  const sheet = ensureSetupSheet();
  SpreadsheetApp.getActiveSpreadsheet().setActiveSheet(sheet);
}

/**
 * @function setupActionDashboardForm
 * @description Builds the Dashboard layout on the Action Dashboard, in Luke's Oct 27
 * rearranged order: bold header rows, value row directly beneath
 * each header row, Status + Follow-up + New Status dropdowns,
 * address block, Additional Quick notes title, checkbox
 * validations, Call time formatted as HH:mm, and soft grey grid
 * borders on white Dashboard cells over a light grey sheet. Colors and
 * dropdown lists come from the Setup sheet (created on first run);
 * edit them there, then re-run Rebuild Dashboard to apply.
 *
 * FRESH REBUILD (Oct 27, Luke's call): setup clears the WHOLE
 * Action Dashboard sheet (contents, dropdown rules, formatting)
 * and rebuilds a brand-new form - values are NOT preserved. For
 * a values-only clear use Reset form instead. Repair calls with
 * preserveValues so its moved values survive; it confirms itself,
 * so no second prompt there. The Log Time button drawing is
 * untouched by the clear. Run from: CRM > Setup actions >
 * Rebuild Dashboard.
 * @param {Object} [opts]  options; opts.preserveValues keeps existing form values, opts.skipConfirm skips the wipe confirmation
 */
function setupActionDashboardForm(opts) {
  opts = opts || {};
  const ui = SpreadsheetApp.getUi();
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Action Dashboard');
  if (!sheet) { ui.alert('Action Dashboard sheet not found.'); return; }

  // The Setup sheet holds the user-editable colors and dropdown
  // lists; create it on first run, then read this run's values.
  ensureSetupSheet();
  const style = _getFormStyle();

  // TABLE-FIRST GATE (AV): when the Headers Location table already
  // names fields, the form layout belongs to the table - setup must
  // never wipe it or rewrite headers. It only applies dropdowns and
  // formats by field NAME, then reports. The fresh rebuild below
  // runs only when the table is empty (first run).
  if (_headerLocationTableHasFields()) {
    const gatedNotes = _applyFormValidationsByName(sheet);
    const pnCell = _findPreviousNotesCell(sheet);
    if (!pnCell) {
      const g4 = String(sheet.getRange(4, 7).getValue() || '').trim();
      if (g4 === '') {
        sheet.getRange(4, 7).setValue('Past Notes').setFontWeight('bold').setHorizontalAlignment('center');
        gatedNotes.push('Past Notes header written at G4 (was empty).');
      } else {
        gatedNotes.push('Past Notes header missing; G4 holds \'' + g4 + '\' - left alone.');
      }
    }
    ui.alert('Action Dashboard setup kept your layout:\n' +
      '- No headers rewritten, nothing moved or cleared\n' +
      '- Dropdowns and formats applied by field name from the Headers Location table\n' +
      (gatedNotes.length ? '\nNotes:\n' + gatedNotes.join('\n') : '') +
      '\n\nScript version: ' + SCRIPT_VERSION);
    return;
  }

  // Make sure rows 1-21 exist before writing block rows.
  while (sheet.getMaxRows() < 21) {
    sheet.insertRowsAfter(sheet.getMaxRows(), 21 - sheet.getMaxRows());
  }

  // PAST NOTES LABEL (Luke, Oct 28): stashed before a fresh
  // wipe and restored at the end of setup, so the label never
  // needs retyping after a setup. Repair already carries it
  // (see repairActionFormLayout), so this is fresh-path only.
  let pastNotesStash = null;
  // Fresh rebuild: wipe the whole sheet first, so a shifted or
  // half-built form cannot leave stale values or dropdown rules
  // behind (the Oct 27 A5 error was a stale rule rejecting a
  // header). Skipped only for Repair, which moves values.
  if (!opts.preserveValues) {
    if (!opts.skipConfirm) {
      const resp = ui.alert(
        'Rebuild the form fresh?',
        'This clears the WHOLE Action Dashboard sheet (values, dropdown rules and formatting) and rebuilds a brand-new form with borders.\n\nThe current form record will be gone. Use Reset form instead if you only want to empty the values.\n\nProceed?',
        ui.ButtonSet.OK_CANCEL);
      if (resp !== ui.Button.OK) return;
    }
    // Stash the label before the wipe puts it back afterwards.
    pastNotesStash = _stashPastNotesHeader(sheet);
    const whole = sheet.getRange(1, 1, sheet.getMaxRows(), sheet.getMaxColumns());
    whole.clearContent();
    whole.clearDataValidations();
    whole.clearFormat();
    _clearFormCrmPointer();
    _clearFormSnapshot();
  }

  // Grey scheme (Luke, Oct 27): the whole sheet goes very light
  // grey first, then every form cell is painted white as it is
  // built, so the form reads as white boxes on a grey sheet.
  // Runs on both paths (fresh rebuild and Repair), so the scheme
  // never depends on which one ran last.
  sheet.getRange(1, 1, sheet.getMaxRows(), sheet.getMaxColumns())
    .setBackground(style.sheetBg);

  // Column widths for eight columns (A-H), so the form fits one
  // screen width. Dragging columns by hand is undone by the next
  // setup run - say the word and the numbers below change instead.
  [120, 160, 160, 140, 200, 140, 160, 150].forEach(function (w, i) {
    sheet.setColumnWidth(i + 1, w);
  });

  const notes = [];
  const checkboxNames = _getSetupListByHeader('Checkbox fields', DEFAULT_CHECKBOX_FIELDS);
  let checkboxNameIdx = 0;
  ACTION_FORM_BLOCKS.forEach(function (block, bi) {
    let fields = block.fields;
    if (bi >= 3 && bi <= 5) {
      // Checkbox blocks: names come from the Setup sheet list,
      // in order; any slot without a name shows "Future Use".
      // Retyping a name under 'Checkbox fields' renames the header
      // on the next setup run - no code change.
      fields = block.fields.map(function (f, i) {
        if (bi === 3 && i === 0) return 'Brand'; // per-client brand dropdown, not a checkbox
        const named = (bi === 3 && i >= 1) || (bi === 4 && i <= 2);
        if (!named) return 'Future Use';
        const label = checkboxNames[checkboxNameIdx++];
        return label || 'Future Use';
      });
    }
    // Clear any stale dropdown rule on the header row first: a
    // rule left over from a value row would reject the header
    // text (the Oct 27 A5 setup error). Headers carry no rules.
    sheet.getRange(block.headerRow, 1, 1, fields.length)
      .clearDataValidations()
      .setValues([fields])
      .setFontWeight('bold')
      .setHorizontalAlignment('center')
      .setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
    sheet.setRowHeight(block.headerRow, 21);
    sheet.setRowHeight(block.valueRow, 30);
    sheet.getRange(block.valueRow, 1, 1, fields.length)
      .setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
    // Soft grey grid borders on the whole block (header + value
    // rows), and white cells, so the form reads as white boxes
    // on the grey sheet.
    sheet.getRange(block.headerRow, 1, 2, fields.length)
      .setBorder(true, true, true, true, true, true, style.border, SpreadsheetApp.BorderStyle.SOLID)
      .setBackground(style.cellBg);
  });

  // Spacer rows: thin (rows 3, 7, 10, 14, 17). Row 6 holds the
  // Log Time button drawing, so it keeps a full-height row.
  sheet.setRowHeight(3, 12);
  sheet.setRowHeight(6, 30);
  sheet.setRowHeight(7, 12);
  sheet.setRowHeight(10, 12);
  sheet.setRowHeight(14, 12);
  sheet.setRowHeight(17, 12);
  // Notes title (row 11): title only, bold, no value cells,
  // never mapped to CRM.
  // Merged title cell (Luke, Oct 27): the highlighted B11:D11 span
  // becomes one merged cell holding the title, kept white; the
  // cells beside it (E11:F11) stay grey.
  const notesTitleRange = sheet.getRange(NOTES_TITLE.row, NOTES_TITLE.col, 1, NOTES_TITLE.colSpan);
  notesTitleRange.breakApart();
  notesTitleRange.merge();
  notesTitleRange.setValue(NOTES_TITLE.text)
    .setFontWeight('bold')
    .setFontSize(14)
    .setHorizontalAlignment('center')
    .setBackground(style.cellBg);
  sheet.getRange(NOTES_TITLE.row, NOTES_TITLE.col + NOTES_TITLE.colSpan, 1, 2)
    .setBackground(style.sheetBg);

  // Block 1: Status dropdown (from the Setup sheet list).
  const b1Headers = _readHeaderRow(sheet, ACTION_FORM_BLOCKS[0].headerRow);
  // Status dropdown always comes from the Setup sheet list, so
  // editing the list and re-running setup updates the dropdown.
  const statusIdx = b1Headers.indexOf('Status');
  const statusOptions = _getSetupListByHeader('Status options', ['-- In Progress --', 'Save to CRM', 'On Hold', 'Dropped']);
  if (statusIdx >= 0) {
    sheet.getRange(ACTION_FORM_BLOCKS[0].valueRow, statusIdx + 1).setDataValidation(
      SpreadsheetApp.newDataValidation().requireValueInList(statusOptions, true).build());
    notes.push('Status dropdown from Setup sheet (' + statusOptions.length + ' options).');
  } else {
    notes.push('Status header not found - Status dropdown not installed.');
  }

  // Block 2: Follow-up dropdown + date/time format.
  const b2Headers = _readHeaderRow(sheet, ACTION_FORM_BLOCKS[1].headerRow);
  const fuIdx = b2Headers.indexOf(FOLLOW_UP_COL);
  const dtIdx = b2Headers.indexOf(FOLLOW_UP_DATETIME_COL);
  if (fuIdx >= 0) {
    sheet.getRange(ACTION_FORM_BLOCKS[1].valueRow, fuIdx + 1).setDataValidation(
      SpreadsheetApp.newDataValidation().requireValueInList(_getSetupListByHeader('Follow-up options', FOLLOW_UP_OPTIONS), true).build());
  } else {
    notes.push('Follow-up header not found - Follow-up dropdown not installed.');
  }
  if (dtIdx >= 0) {
    sheet.getRange(ACTION_FORM_BLOCKS[1].valueRow, dtIdx + 1).setNumberFormat('yyyy-MM-dd HH:mm');
  }

  // INFO TO BE SENT DROPDOWN (BJ): a live range over the
  // Template Links key column, so the dropdown can only offer
  // keys the lookup can find. Falls back to the Info list.
  // Form-only for now (no CRM column); the email build will
  // read this cell to pick the template.
  const infoIdx = b2Headers.indexOf('Info to be sent');
  if (infoIdx >= 0) {
    sheet.getRange(ACTION_FORM_BLOCKS[1].valueRow, infoIdx + 1).setDataValidation(_infoDropdownValidation());
  } else {
    notes.push('Info to be sent header not found - Info dropdown not installed.');
  }

  // New Status dropdown (the Stage list): New Status lives in
  // the address block now (Oct 29), so find it by name across
  // blocks, not in block 2.
  const nsPos = _findFormFieldCell(sheet, 'New Status');
  if (nsPos) {
    sheet.getRange(nsPos.row, nsPos.col).setDataValidation(
      SpreadsheetApp.newDataValidation().requireValueInList(_getSetupListByHeader('New Status options', NEW_STATUS_OPTIONS), true).build());
  } else {
    notes.push('New Status header not found - New Status dropdown not installed.');
  }

  // Block 2: Call time as HH:mm. Call time moved to block 2 in
  // Luke's Oct 27 rearrangement - it used to live in block 1,
  // and the old block-1 lookup is what threw "Call time header
  // not found in row 1".
  const callIdx = b2Headers.indexOf(ACTION_FORM_CALL_TIME_COL);
  if (callIdx >= 0) {
    sheet.getRange(ACTION_FORM_BLOCKS[1].valueRow, callIdx + 1).setNumberFormat('HH:mm');
  } else {
    notes.push('Call time header not found - time format not set.');
  }

  // Checkbox blocks: every value cell gets a checkbox rule,
  // except the first checkbox block's first cell ("Number of
  // Shops"), which stays a plain number cell. Position-based,
  // not name-based, so retyping a checkbox header never
  // changes the controls.
  const checkboxRule = SpreadsheetApp.newDataValidation().requireCheckbox().build();
  ACTION_FORM_BLOCKS.forEach(function (block, bi) {
    if (bi < 3 || bi > 5) return;
    block.fields.forEach(function (_, i) {
      if (bi === 3 && i === 0) return; // Brand dropdown cell, not a checkbox
      sheet.getRange(block.valueRow, i + 1).setDataValidation(checkboxRule);
    });
  });

  // BRAND DROPDOWN (BJ): a live range over the Setup Brands
  // table, so editing the brands updates the dropdown with no
  // reinstall. The checkbox install above already skips this
  // cell; install the dropdown here.
  const brandPos = _findFormFieldCell(sheet, 'Brand');
  if (brandPos) {
    sheet.getRange(brandPos.row, brandPos.col).setDataValidation(_brandDropdownValidation());
  } else {
    notes.push('Brand header not found - Brand dropdown not installed.');
  }

  // PAST NOTES LABEL: put the stashed label back, but only
  // where its cell came out empty - a rebuilt block header
  // always wins. The value beneath stays empty until the
  // next CRM load refills it (display-only, never saved).
  if (pastNotesStash) _restorePastNotesHeader(sheet, pastNotesStash);

  // PAST NOTES HOME + TIDY HEADERS (Oct 29, AF; home moved
  // to G4 in AG, Luke Oct 29): header names must never need
  // hand-typing. If no Past Notes header exists anywhere,
  // write it at its canonical home G4 (overwriting whatever
  // stray sits there); then clear any other header cell past
  // its block's width, so old headers (a stray at the old F4
  // home, a duplicate 'Notes' at H4) cannot linger after a
  // setup or repair. Value cells are never
  // touched here - a value stranded under a cleared header is
  // reported in Notes instead of moved.
  (function () {
    var pnCell = _findPreviousNotesCell(sheet);
    var pnHome = null;
    if (!pnCell) {
      var oldG4 = String(sheet.getRange(4, 7).getValue()).trim();
      sheet.getRange(4, 7).setValue('Past Notes').setFontWeight('bold').setHorizontalAlignment('center');
      notes.push('Past Notes header written at G4' + (oldG4 ? " (replaced '" + oldG4 + "')" : '') + ' - no retyping needed.');
      pnHome = { row: 4, col: 7 };
    } else {
      pnHome = { row: pnCell.row - 1, col: pnCell.col };
    }
    ACTION_FORM_BLOCKS.forEach(function (block) {
      for (var c = block.fields.length + 1; c <= 8; c++) {
        if (block.headerRow === pnHome.row && c === pnHome.col) continue;
        var hcell = sheet.getRange(block.headerRow, c);
        var hval = String(hcell.getValue()).trim();
        if (hval !== '') {
          var vval = String(sheet.getRange(block.valueRow, c).getValue()).trim();
          hcell.clearContent();
          notes.push("Cleared stray header '" + hval + "' at " + _colLetter(c) + block.headerRow +
            (vval !== '' ? " (value below kept at " + _colLetter(c) + block.valueRow + " - move it under the right header if it belongs to a field)" : '') + '.');
        }
      }
    });
  })();

  // NOTES VALUE CELL (Oct 29, AG): Luke widened the Notes value
  // cell to the merged E5:F5 - setup keeps that merge (a fresh
  // wipe never breaks merges) and restores it when it is
  // missing, but never at the cost of data: if F5 still holds
  // a value, the merge is left off and Notes reports it.
  (function () {
    var notesTop = sheet.getRange(5, 5);
    if (notesTop.isPartOfMerge()) return;
    var f5 = String(sheet.getRange(5, 6).getValue()).trim();
    if (f5 !== '') {
      notes.push("Notes value cell left unmerged - F5 still holds '" + f5 + "' (move it to E5 first if it belongs to Notes).");
      return;
    }
    sheet.getRange(5, 5, 1, 2).merge();
    notes.push('Notes value cell merged across E5:F5.');
  })();
  notes.push('Headers Location table: ' + _seedHeaderLocationTable());
  ui.alert(
    'Action Dashboard form rebuilt fresh:\n' +
    '- Whole sheet cleared, then rebuilt\n' +
    '- Soft grey borders; sheet light grey, form cells white\n' +
    '- Colors and dropdown lists from the Setup sheet\n' +
    '- Checkbox names from the Setup sheet (column J)\n' +
    '- 7 blocks in the new order, headers bold, values beneath\n' +
    '- Address block and Additional Quick notes title\n' +
    '- Status, Follow-up, New Status, Brand and Info dropdowns installed\n' +
    '- Checkbox validations on all checkbox fields\n' +
    '- Call time formatted as HH:mm (use the Log Time button)\n' +
    (pastNotesStash ? '- Past Notes label restored (no retyping needed)\n' : '') +
    (notes.length ? '\nNotes:\n' + notes.join('\n') : '') +
    '\n\nGrid transfers are disabled for this form layout - ' +
    'use the CRM menu to load/save.' +
    '\n\nScript version: ' + SCRIPT_VERSION
  );
}

/**
 * @function repairActionFormLayout
 * @description Repairs a form whose blocks slid out of place (Oct 27: a grid
 * Save-to-CRM deleted the record row, shifting every block below
 * it up one row and taking the Status dropdown with it). Scans
 * rows 1-24 for the six header blocks,
 * confirms the rebuild, then rewrites the sections at the
 * canonical rows 1/4/8/12/15/18 with their values beneath,
 * clears stray content in rows 1-19, and re-runs setup
 * (values preserved) for validations,
 * bolding and borders. Aborts with an alert
 * (nothing changed) when any block is not found. The Log Time
 * button drawing is untouched.
 * Run from: CRM > Setup actions > Repair Action Dashboard Form Layout.
 * Prefer this over setup when the form holds a record you want
 * to keep: setup wipes values, repair moves them.
 */

/**
 * @function _syncHeadersCrmCheck
 * @description BE: CRM Database completeness check for Sync Headers table.
 * Every CRM header should be present on the Dashboard; uncommonly
 * used fields belong below the fold (header row after row 21 on the
 * standard layout, i.e. the portion of the sheet you must scroll
 * down to see). System-only CRM columns (Customer Number, Routing
 * Direction, the retired ADD TO CRM?) are excluded. Reports only.
 * @param {Object} dashSheet  the Action Dashboard sheet
 * @returns {Object}  { skipped, missing, belowFold }
 */
function _syncHeadersCrmCheck(dashSheet) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const crmSheet = ss.getSheetByName('CRM');
    const reg = SHEET_REGISTRY['CRM'];
    if (!crmSheet || !reg) return { skipped: true, missing: [], belowFold: [] };
    const crmHeaders = _readHeaderRow(crmSheet, reg.headerRow)
      .map(function (h) { return String(h || '').trim(); })
      .filter(function (h) { return h !== ''; });
    const layout = _liveFormLayout(dashSheet);
    const live = {};
    const belowFold = [];
    layout.blocks.forEach(function (b) {
      b.fields.forEach(function (f) { if (f) live[f] = true; });
      if (b.headerRow > 21) {
        b.fields.forEach(function (f) { if (f && belowFold.indexOf(f) < 0) belowFold.push(f); });
      }
    });
    const grid = _readFieldMapGrid();
    const dashCol = (grid && grid.sheetColMap['Action Dashboard'] !== undefined) ? grid.sheetColMap['Action Dashboard'] : -1;
    const present = {};
    if (grid) {
      grid.rows.forEach(function (row) {
        const master = String(row[grid.masterCol] || '').trim();
        if (!master) return;
        if (live[master]) { present[master] = true; return; }
        const dashVal = dashCol >= 0 ? String(row[dashCol] || '').trim() : '';
        if (dashVal && live[dashVal]) present[master] = true;
      });
    }
    const excluded = { 'Customer Number': true, 'Routing Direction': true, 'ADD TO CRM?': true };
    const missing = [];
    crmHeaders.forEach(function (h) {
      if (excluded[h]) return;
      if (!present[h] && !live[h]) missing.push(h);
    });
    return { skipped: false, missing: missing, belowFold: belowFold };
  } catch (_) {
    return { skipped: true, missing: [], belowFold: [] };
  }
}

/**
 * @function repairActionFormLayout
 * @description Repairs the Dashboard Header Location table against the
 * form - never the other way around. Every table row is checked:
 * header cells that came up empty or moved are reported, moved
 * headers get their table Location cell updated to the new A1
 * reference (stale A1 references - cell blank or holding other
 * text - are re-pointed the same way when the field is found
 * elsewhere on the form), hint references that resolve are
 * converted to A1
 * references, and form headers missing from the table are listed.
 * NOTHING on the form is moved, cleared or rewritten: a hand-placed
 * layout stays exactly where its owner put it. (The old repair moved
 * blocks back to canonical rows 1/4/8/12/15/18/20 - that behaviour
 * is retired by the AV table-first migration.)
 * BE (Nov 2, 2026): use this after rearranging the locations of
 * the input fields on the Dashboard. It also checks that every
 * field listed in the CRM Database (the CRM sheet) is present on
 * the Dashboard: a CRM field counts as present when FIELD MAP
 * maps it to a Dashboard header that is live on the Dashboard,
 * or when its own header text is live on the Dashboard. CRM
 * fields with no live Dashboard header are listed in the report
 * so they can be placed by hand. Uncommonly used fields belong
 * below the fold - the portion of the sheet you must scroll down
 * to see (past the first screen; on the standard layout, header
 * rows after row 21) - and the report lists the fields sitting
 * below the fold. This check reports only; it moves nothing.
 * Run from: CRM > Setup actions > Sync Headers table.
 */
function repairActionFormLayout() {
  const ui = SpreadsheetApp.getUi();
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Action Dashboard');
  if (!sheet) { ui.alert('Action Dashboard sheet not found.'); return; }
  const entries = _readHeaderLocationTableEntries(sheet);
  if (!entries.length) { ui.alert('No Dashboard Header Location table on Setup yet. Run Headers > Seed Dashboard Header Location table to create one.'); return; }
  const setup = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SETUP_SHEET_NAME);
  const moved = [], empty = [], missing = [], broken = [], noCell = [];
  let ok = 0;
  entries.forEach(function (e) {
    if (!e.ref) { noCell.push(e.field); return; }
    if (!e.resolved) {
      if (e.reason === 'broken') broken.push(e.field);
      else if (e.reason === 'stale') {
        const found = _findFormHeaderCellByText(sheet, e.field);
        if (found) {
          const ref = _colToA1(found.col) + found.row;
          setup.getRange(e.setupRow, e.refCol + 1).setValue(ref);
          moved.push(e.field + ': ' + e.ref + ' -> ' + ref);
        } else missing.push(e.field);
      }
      else missing.push(e.field);
      return;
    }
    const actual = String(sheet.getRange(e.resolved.headerRow, e.resolved.headerCol).getValue() || '').trim();
    if (actual === e.field) {
      if (e.wasHint) {
        const ref = _colToA1(e.resolved.headerCol) + e.resolved.headerRow;
        setup.getRange(e.setupRow, e.refCol + 1).setValue(ref);
        moved.push(e.field + ': hint resolved to ' + ref);
      } else {
        ok++;
      }
      return;
    }
    if (actual === '') { empty.push(e.field); return; }
    const found = _findFormHeaderCellByText(sheet, e.field);
    if (found) {
      const ref = _colToA1(found.col) + found.row;
      setup.getRange(e.setupRow, e.refCol + 1).setValue(ref);
      moved.push(e.field + ': ' + e.ref + ' -> ' + ref);
    } else {
      missing.push(e.field);
    }
  });
  const inTable = {};
  entries.forEach(function (e) { inTable[e.field] = true; });
  const unregistered = [];
  _liveFormLayout(sheet).blocks.forEach(function (block) {
    block.fields.forEach(function (f) { if (f && !inTable[f] && unregistered.indexOf(f) < 0) unregistered.push(f); });
  });
  const cap = function (list) {
    if (list.length <= 15) return list.join(', ');
    return list.slice(0, 15).join(', ') + ' and ' + (list.length - 15) + ' more';
  };
  let report = 'Sync Headers table - table repaired (nothing on the Dashboard was moved or cleared):\n' +
    '- ' + ok + ' header cell(s) match the table\n' +
    '- ' + moved.length + ' moved header(s) - table location updated\n' +
    '- ' + empty.length + ' header cell(s) came up empty\n' +
    '- ' + missing.length + ' field(s) not found on the form\n' +
    '- ' + broken.length + ' broken header-cell reference(s)\n' +
    '- ' + noCell.length + ' field(s) with no header cell';
  if (moved.length) report += '\n\nMoved: ' + cap(moved);
  if (empty.length) report += '\n\nEmpty header cells: ' + cap(empty);
  if (missing.length) report += '\n\nNot found on form: ' + cap(missing);
  if (broken.length) report += '\n\nBroken references: ' + cap(broken);
  if (noCell.length) report += '\n\nNo header cell: ' + cap(noCell);
  if (unregistered.length) report += '\n\nOn the form but not in the table: ' + cap(unregistered) + ' - run Headers > Refresh Dashboard Header Location table to register them.';
  const crmCheck = _syncHeadersCrmCheck(sheet);
  if (crmCheck.skipped) {
    report += '\n\nCRM Database check skipped (CRM sheet not readable).';
  } else {
    report += '\n\nCRM Database check: every field listed in the CRM Database should be present on the Dashboard, with uncommonly used fields below the fold (the portion of the sheet you must scroll down to see).';
    report += '\n- ' + crmCheck.missing.length + ' CRM field(s) missing from the Dashboard';
    if (crmCheck.missing.length) report += ': ' + cap(crmCheck.missing);
    report += '\n- ' + crmCheck.belowFold.length + ' field(s) below the fold (header row after row 21)';
    if (crmCheck.belowFold.length) report += ': ' + cap(crmCheck.belowFold);
  }
  ui.alert(report);
}

/**
 * @function logCallTime
 * @description Stamps the current time into the form's Call time cell.
 * Assign this function to the Log Time button drawing:
 * click the button's three-dot menu > Assign script > logCallTime.
 * Also on the menu: CRM > Log call time.
 * Call time moved to block 2 (row 4) in Luke's Oct 27
 * rearrangement, so this finds the field by its live header
 * instead of assuming a row - the old row-1 lookup is what
 * threw "Call time header not found in row 1" on the new
 * layout. The value is a real Date object (time-only display
 * via HH:mm), so it saves into the CRM Date columns as a
 * proper date-time.
 */
function logCallTime() {
  const ui = SpreadsheetApp.getUi();
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Action Dashboard');
  if (!sheet) { ui.alert('Action Dashboard sheet not found.'); return; }
  const cell = _findFormFieldCell(sheet, ACTION_FORM_CALL_TIME_COL);
  if (!cell) {
    ui.alert('Call time header not found on the Dashboard. Run "Rebuild Dashboard" first.');
    return;
  }
  sheet.getRange(cell.row, cell.col)
    .setValue(new Date())
    .setNumberFormat('HH:mm');
}

/**
 * @function _handleFormFollowUpEdit
 * @description Handles a Follow-up pick on a form-layout Dashboard: the pick
 * lives in block 2's value row (row 5), and the computed date/time
 * goes into the Follow-up date/time cell beside it. Returns true
 * when it handled the edit. Sheet-only work, so it is safe in a
 * simple trigger, exactly like the grid version.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet      the Action Dashboard sheet
 * @param {number}                             editedRow  the 1-based edited row
 * @param {number}                             editedCol  the 1-based edited column
 * @param {Object}                             newValue   the new Follow-up dropdown value
 * @returns {boolean}  true when it handled the edit
 */
function _handleFormFollowUpEdit(sheet, editedRow, editedCol, newValue) {
  const pos = _bkFollowUpCell(sheet);
  if (!pos) return false;
  if (editedRow !== pos.valueRow || editedCol !== pos.valueCol) return false;
  const headers = _readHeaderRow(sheet, pos.headerRow);
  const value = (newValue !== undefined && newValue !== null)
    ? newValue
    : sheet.getRange(pos.valueRow, pos.valueCol).getValue();
  _handleFollowUpEdit(sheet, pos.valueRow, headers, value);
  return true;
}

/**
 * @function _dashboardFormGuard
 * @description Menu-path guard: refuses grid transfers against a form-layout
 * Dashboard with a plain-language alert. Returns true when it
 * blocked the step (caller returns immediately).
 * @returns {boolean}  true when it blocked the step
 */
function _dashboardFormGuard() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Action Dashboard');
  if (sheet && _isActionFormLayout(sheet)) {
    SpreadsheetApp.getUi().alert(
      'Action Dashboard is in form layout (Oct 27 new layout).\n\n' +
      'Grid transfers cannot move rows into or out of a form. Use the CRM menu instead:\n' +
      '- Manual Operations > Load checked lead into form\n' +
      '- Manual Operations > Edit CRM client in form\n' +
      '- Manual Operations > Save form to CRM\n\n' +
      'Nothing was changed.');
    return true;
  }
  return false;
}

/**
 * ============================================================
 *  SECTION 10D : FORM LOAD / SAVE / RELOAD + PHONE CLEANSE
 *
 *  Oct 27, 2026 - Luke's confirmed model:
 *    lead sheets (ANY sheet whose routing checkbox points at
 *    Action Dashboard) -> Action Dashboard FORM -> CRM,
 *    and CRM -> form again when a client needs updating.
 *  The form is the ONLY place client data is added or edited;
 *  CRM is the store, CRM SYNC is updated separately (never
 *  automatically on a form save).
 *
 *  Adding a new lead source takes three lines, nothing else:
 *    1. SHEET_REGISTRY entry (headerRow 1, dataStartRow 2,
 *       role 'contributor').
 *    2. ROUTE_CONTROL entry (type 'checkbox', controlHeader =
 *       its checkbox column, destination 'Action Dashboard').
 *    3. FIELD MAP rows mapping its
 *       headers to CRM headers - its phone header MUST map to
 *       'Phone*' for the cleanse to find it.
 *  Tick-to-load and "Load checked lead" then pick the
 *  new source up automatically.
 *
 *  PHONE CLEANSE: on a lead's FIRST transfer into the form, the
 *  phone number is reduced to digits only (everything that is
 *  not a number is removed): "(850) 699-5263" -> "8506995263".
 *  The cleanse runs ONLY here. CRM -> form reloads and form ->
 *  CRM saves pass the phone through untouched, so a number you
 *  retype by hand in the form saves exactly as typed.
 *
 *  SAVE IDENTITY: a save updates the SAME CRM row when it can
 *  prove which row it is - first the remembered row (stored in
 *  document properties when a CRM row is loaded or saved),
 *  then an Email match, then a Customer Name match. Only when
 *  nothing matches does it append a new row. Re-saving the same
 *  form therefore updates, never duplicates.
 * ============================================================
 */

const FORM_CRM_ROW_PROP = 'FORM_CRM_ROW';
const FORM_CRM_NUMBER_PROP = 'FORM_CRM_NUMBER';
const FORM_SOURCE_PROP = 'FORM_SOURCE';
const CRM_STATUS_HEADER = 'CRM Status';
const CRM_STATUS_SENT = 'already sent to CRM';

/**
 * @function _cleansePhone
 * @description Reduces a phone number to digits only: every character that
 * is not a number is removed. "(850) 699-5263" -> "8506995263".
 * @param {Object} value  the phone value to reduce to digits only
 * @returns {string}  the phone number reduced to digits only
 */
function _cleansePhone(value) {
  if (value === null || value === undefined) return '';
  return String(value).replace(/\D/g, '');
}

/**
 * @function _requireFormSheet
 * @description Returns the Action Dashboard sheet when it is in form layout,
 * otherwise null. Menu paths show a plain alert; trigger paths
 * (silent) only log, because simple triggers cannot pop dialogs.
 * @param {boolean} [silent]  true for trigger paths (log only, no dialogs)
 * @returns {GoogleAppsScript.Spreadsheet.Sheet}  the form-layout Action Dashboard sheet, or null when missing or not in form layout
 */
function _requireFormSheet(silent) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Action Dashboard');
  if (!sheet) {
    if (!silent) SpreadsheetApp.getUi().alert('Action Dashboard sheet not found.');
    return null;
  }
  if (!_isActionFormLayout(sheet)) {
    if (!silent) {
      SpreadsheetApp.getUi().alert('Action Dashboard is not in Dashboard layout.\n\nRun CRM > Setup actions > "Rebuild Dashboard" first.');
    } else {
      Logger.log('[Form] Action Dashboard is not in form layout - skipping.');
    }
    return null;
  }
  return sheet;
}

/**
 * Reads the form's field names from the LIVE header cells (rows
 * 1, 4, 8, 12, 15, 18), not from the
 * hardcoded ACTION_FORM_BLOCKS labels. Retyping a header on
 * the sheet changes the name the code uses, with no code
 * change. Positions (which row is which block) still come
 * from ACTION_FORM_BLOCKS - only the names are live.
 */
/**
 * @function _readFormValues
 * @description Batched form-grid reads (Section 10H, batching): the form's
 * code-managed rows are 1-19 and its code-managed columns are
 * A-H, so one getValues / getDataValidations call covers every
 * block. Readers slice the rows they need instead of paying
 * one round trip per cell. Checkbox-ness is judged from these
 * validations, never from header text.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet  the form sheet
 * @returns {Object[][]}  the form grid values (rows 1-60, columns A-L)
 */
function _readFormValues(sheet) {
  const rows = Math.min(60, sheet.getMaxRows());
  if (rows < 1) return [];
  return sheet.getRange(1, 1, rows, 12).getValues();
}

/**
 * @function _readFormValidations
 * @description Reads the form grid's data validations (rows 1-60, columns A-L) in one
 * batched call, mirroring _readFormValues.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet  the form sheet
 * @returns {GoogleAppsScript.Spreadsheet.DataValidation[][]}  the form grid data validations (rows 1-60, columns A-L)
 */
function _readFormValidations(sheet) {
  var _bk = _bkFor(sheet);
  if (_bk && _bk.validations) return _bk.validations;
  const rows = Math.min(60, sheet.getMaxRows());
  if (rows < 1) return [];
  return sheet.getRange(1, 1, rows, 12).getDataValidations();
}

/**
 * @function _liveFormLayout
 * @description Reads the form's live layout: each block's header row, value row, and
 * current header texts from the sheet. Canonical ACTION_FORM_BLOCKS
 * first, then DISCOVERED blocks: any other row with at least two
 * header cells, whose next row is not a canonical header row.
 * A header set already seen (a copied header row) is skipped, so
 * a duplicate block can never clobber the original's values.
 * (Demo, Oct 30, AP: Luke's below-fold vetted blocks at rows
 * 24/27/30/36 are discovered this way; the row-33 copy of row 30
 * is skipped as a duplicate.)
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet  the form sheet
 * @returns {Object}  the live layout: { blocks: [{ headerRow, valueRow, fields }] }
 */
/**
 * @function _liveFormLayout
 * @description Reads the form's live layout, TABLE-FIRST (AV): every
 * field registered in the Dashboard Header Location table takes its
 * position from the table (grouped by header row + value row, in
 * column order, gaps padded blank so a field's column is its index
 * + 1, exactly as before). Rows the table does not cover are
 * discovered as before: any other row with at least two header
 * cells, scanned top to bottom, whose value row is not already
 * covered - so a field added to the form before it is registered
 * still reads and writes, and headers sharing a table block's row
 * join that block even before they are registered. A header set already seen (a copied
 * header row) is skipped, so a duplicate block can never clobber
 * the original's values. (Demo, Oct 30, AP: Luke's below-fold
 * vetted blocks at rows 24/27/30/36 are table rows now; the row-33
 * copy of row 30 is skipped as a duplicate.) ACTION_FORM_BLOCKS
 * is no longer read here at all: it survives only as the first-run
 * seed layout for setup.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet  the form sheet
 * @returns {Object}  the live layout: { blocks: [{ headerRow, valueRow, fields }] }
 */
function _liveFormLayout(sheet) {
  var _bk = _bkFor(sheet);
  if (_bk && _bk.layout) return _bk.layout;
  const grid = _readFormValues(sheet);
  const tableRows = _readHeaderLocationTableRows(sheet);
  const groups = {};
  const covered = {};
  tableRows.forEach(function (tr) {
    const key = tr.headerRow + '|' + tr.valueRow;
    if (!groups[key]) groups[key] = { headerRow: tr.headerRow, valueRow: tr.valueRow, byCol: {} };
    if (groups[key].byCol[tr.headerCol] === undefined) groups[key].byCol[tr.headerCol] = tr.field;
    covered[tr.headerRow] = true;
    covered[tr.valueRow] = true;
  });
  const blocks = Object.keys(groups).map(function (key) {
    const g = groups[key];
    let maxCol = 0;
    Object.keys(g.byCol).forEach(function (c) { if (Number(c) > maxCol) maxCol = Number(c); });
    const fields = [];
    for (let c = 1; c <= maxCol; c++) fields.push(g.byCol[c] || '');
    return { headerRow: g.headerRow, valueRow: g.valueRow, fields: fields };
  });
  blocks.sort(function (a, b) { return a.headerRow - b.headerRow; });
  // Headers sharing a table block's row but not registered in the
  // table join that block (same row, column order), so a field added
  // to the form before it is registered still reads and writes.
  // Past Notes is display-only and keeps its own finder - it never
  // joins a block.
  blocks.forEach(function (b) {
    const row = grid[b.headerRow - 1] || [];
    for (let c = 1; c <= row.length; c++) {
      const t = row[c - 1] === undefined ? '' : String(row[c - 1]).trim();
      if (!t) continue;
      const tl = t.toLowerCase();
      if (tl === 'past notes' || tl === 'previous notes') continue;
      if (c > b.fields.length) {
        while (b.fields.length < c - 1) b.fields.push('');
        b.fields.push(t);
      } else if (b.fields[c - 1] === '') {
        b.fields[c - 1] = t;
      }
    }
  });
  const seenSets = {};
  blocks.forEach(function (b) { seenSets[b.fields.join('\u0001')] = true; });
  for (let r = 1; r <= grid.length; r++) {
    if (covered[r]) continue;
    const row = grid[r - 1] || [];
    const fields = row.map(function (v) { return v === undefined ? '' : String(v).trim(); });
    while (fields.length && fields[fields.length - 1] === '') fields.pop();
    if (fields.filter(function (f) { return f !== ''; }).length < 2) continue;
    if (covered[r + 1]) continue;
    const key = fields.join('\u0001');
    if (seenSets[key]) continue;
    seenSets[key] = true;
    blocks.push({ headerRow: r, valueRow: r + 1, fields: fields });
    covered[r] = true;
    covered[r + 1] = true;
  }
  blocks.sort(function (a, b) { return a.headerRow - b.headerRow; });
  return { blocks: blocks };
}

/**
 * @function _getFormFieldToCrmMap
 * @description Form header -> CRM header map for every form field, from the
 * FIELD MAP sheet only. New Status included: it maps when the
 * FIELD MAP says so - if the CRM column is called "Stage",
 * type "New Status" into the Stage row's Action Dashboard cell
 * (once); if the CRM column is "New Status", the refresh seeds
 * it by exact match.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} [sheet]  the form sheet; when omitted, the canonical ACTION_FORM_BLOCKS layout is used
 * @returns {Object}  the form header -> CRM header map, from FIELD MAP only
 */
function _getFormFieldToCrmMap(sheet) {
  var _bk = sheet ? _bkFor(sheet) : null;
  if (_bk && _bk.formMap) return _bk.formMap;
  const allHeaders = [];
  if (sheet) {
    const layout = _liveFormLayout(sheet);
    layout.blocks.forEach(function (block) {
      block.fields.forEach(function (f) { allHeaders.push(f); });
    });
  } else {
    ACTION_FORM_BLOCKS.forEach(function (block) {
      block.fields.forEach(function (f) { allHeaders.push(f); });
    });
  }
  return _getDestHeaderToCrmMap('Action Dashboard', allHeaders);
}

/**
 * @function _clearActionFormValues
 * @description Clears every value cell on the form (checkboxes -> unchecked,
 * everything else -> blank). Headers, dropdowns and checkbox
 * validations are kept, so the form is ready for the next client.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet  the form sheet
 */
function _clearActionFormValues(sheet) {
  const validations = _readFormValidations(sheet);
  const layout = _liveFormLayout(sheet);
  const rows = {};
  layout.blocks.forEach(function (block) {
    const vrow = validations[block.valueRow - 1] || [];
    if (!rows[block.valueRow]) rows[block.valueRow] = [];
    block.fields.forEach(function (field, i) {
      if (!field) return;
      while (rows[block.valueRow].length <= i) rows[block.valueRow].push('');
      const dv = vrow[i];
      const isCheckbox = !!dv && dv.getCriteriaType() === SpreadsheetApp.DataValidationCriteria.CHECKBOX;
      rows[block.valueRow][i] = isCheckbox ? false : '';
    });
  });
  Object.keys(rows).forEach(function (vr) {
    const row = rows[vr];
    sheet.getRange(Number(vr), 1, 1, row.length).setValues([row]);
  });
  // Past notes display (Section 10F): never holds editable
  // data - clear it so a reset form never shows the last
  // client's notes. The next CRM load refills it.
  const prevCell = _findPreviousNotesCell(sheet);
  if (prevCell) {
    _ensureRow(sheet, prevCell.row);
    sheet.getRange(prevCell.row, prevCell.col).setValue('');
  }
}

/**
 * @function _writeRecordToForm
 * @description Writes a CRM-keyed record into the form's value cells.
 * Fields with no value in the record are left alone (callers
 * clear the form first when a fresh record is wanted).
 * Sequenced fields (Section 10E) are skipped: the form note
 * cell always loads empty.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet   the form sheet
 * @param {Object}                             record  the CRM-keyed record to write
 */
function _writeRecordToForm(sheet, record) {
  const formMap = _getFormFieldToCrmMap(sheet);
  const layout = _liveFormLayout(sheet);
  const seqFields = {};
  _getSequencedFieldGroups(sheet.getName()).forEach(function (g) { seqFields[g.field] = true; });
  const grid = _readFormValues(sheet);
  const validations = _readFormValidations(sheet);
  // One setValues per value row, overlaid on the row's current
  // values so fields with no value in the record are left
  // alone (callers clear the form first when a fresh record
  // is wanted). Blocks with nothing to write are skipped.
  const rows = {};
  const changedRows = {};
  layout.blocks.forEach(function (block) {
    if (!rows[block.valueRow]) rows[block.valueRow] = (grid[block.valueRow - 1] || []).slice();
    const current = rows[block.valueRow];
    while (current.length < block.fields.length) current.push('');
    const vrow = validations[block.valueRow - 1] || [];
    block.fields.forEach(function (field, i) {
      const crmKey = formMap[field];
      if (!field || !crmKey || record[crmKey] === undefined) return;
      if (seqFields[field]) return;  // Section 10E: sequenced fields never load - past notes live on CRM only.
      const value = record[crmKey];
      const dv = vrow[i];
      const isCheckbox = !!dv && dv.getCriteriaType() === SpreadsheetApp.DataValidationCriteria.CHECKBOX;
      current[i] = isCheckbox ? (value === true || String(value).toUpperCase() === 'TRUE') : value;
      changedRows[block.valueRow] = true;
    });
  });
  Object.keys(changedRows).forEach(function (vr) {
    const row = rows[vr];
    sheet.getRange(Number(vr), 1, 1, row.length).setValues([row]);
  });
}

/**
 * @function _readFormRecord
 * @description Reads the form's value cells into a CRM-keyed record, keeping
 * only fields that map to a CRM column via FIELD MAP. Field
 * names come from the live header cells, so a retyped header
 * reads under its new name. Unmapped fields never reach CRM.
 * When two form fields map to the same CRM field, the last
 * one in form order wins. (The City/Provionce concat retired
 * Oct 29 with the Provionce field.)
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet  the form sheet
 * @returns {Object}  the CRM-keyed record read from the form
 */
function _readFormRecord(sheet) {
  const formMap = _getFormFieldToCrmMap(sheet);
  const crmHeaders = getMasterSchema().headers;
  const crmSet = {};
  crmHeaders.forEach(function (h) { if (h) crmSet[h] = true; });
  const record = {};
  const contributions = {}; // crmKey -> [{ field, value }] in form order
  const layout = _liveFormLayout(sheet);
  const grid = _readFormValues(sheet);
  layout.blocks.forEach(function (block) {
    const valueRow = grid[block.valueRow - 1] || [];
    block.fields.forEach(function (field, i) {
      const crmKey = formMap[field];
      if (!field || !crmKey || !crmSet[crmKey]) return;
      if (!contributions[crmKey]) contributions[crmKey] = [];
      const v = valueRow[i];
      contributions[crmKey].push({ field: field, value: (v === undefined ? '' : v) });
    });
  });
  Object.keys(contributions).forEach(function (crmKey) {
    const parts = contributions[crmKey];
    record[crmKey] = parts[parts.length - 1].value; // last-wins in form order
  });
  return record;
}

/**
 * --------------------------------------------------------------
 *  SECTION 10E : SEQUENCED CALL NOTES (FIELD MAP row order)
 *
 *  Oct 27, 2026 (Luke): one call is a Date + Notes pair, five
 *  times over (Date (1st Call)* + Notes*, ... Date (5th Call)*
 *  + Notes*). The five CRM columns are ALL headed "Notes*", so
 *  header text alone cannot tell them apart - and the old
 *  generic save wrote every note into the FIRST Notes* column
 *  while a load showed the LAST one. Both wrong.
 *
 *  The FIELD MAP sheet is the source of truth, and it already
 *  says this in the open: the Dashboard "Notes" header appears
 *  against "Notes*" five times, in call order, each row sitting
 *  directly under its Date row. So: a Dashboard header mapped
 *  to the SAME CRM header more than once is a SEQUENCED field,
 *  and its FIELD MAP rows in order are its slots, call 1 first.
 *  No name is hardcoded here - rename a header on the form or
 *  in the FIELD MAP and the sequence follows it.
 *
 *  Rules (all from Luke, Oct 27):
 *    - Save writes the form's note into the FIRST EMPTY slot.
 *      A filled slot is never overwritten: notes are
 *      write-once, one slot per call.
 *    - The paired Date column gets the form's Call time when
 *      one is logged, otherwise the save moment.
 *    - Re-saving the same form with an unchanged note stays
 *      put: the snapshot still holds that note, so no new
 *      slot is consumed. A genuinely new note - even one
 *      that reads the same as an old call's note, typed
 *      after a fresh load - still gets its own slot.
 *    - A blank note consumes no slot.
 *    - When every slot is full the save warns and overwrites
 *      nothing (the rest of the form still saves).
 *    - Loading a client NEVER fills the form's note field:
 *      past notes live on the CRM only. The form note cell
 *      always comes back empty, ready for the next call.
 *    - New Status auto-advance (Luke, Oct 27 - DECIDED, see
 *      Section 10F): a completed call (Date + note) advances
 *      New Status one stage on the next load, and on save.
 *      Never moves backward; Regular Client stays manual.
 *    - Nothing here touches CRM SYNC: sync stays separate
 *      and manual, as always.
 * --------------------------------------------------------------
 */

/**
 * @function _getSequencedFieldGroups
 * @description Finds SEQUENCED fields for one sheet from the FIELD MAP:
 * Dashboard headers mapped to the same CRM header more than
 * once. FIELD MAP row order defines slot order. Each slot's
 * date header is the CRM header of the row directly above
 * it, when that row carries no Dashboard mapping of its own
 * (the companion Date row); otherwise null (note only).
 * A group counts as sequenced only when at least one slot
 * pairs with a date row (Oct 29, AK): a duplicate pair with
 * no date pairing anywhere is a mapping typo, not a
 * sequence, and must not hijack the save writer or the Past
 * notes display - it falls back to ordinary single-column
 * behaviour.
 *
 * @param {string} sheetName  e.g. 'Action Dashboard'
 * @returns {Array}  [{ field, crmHeader, slots: [{ dateHeader|null }] }]
 */
function _getSequencedFieldGroups(sheetName) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const fmSheet = ss.getSheetByName(FIELD_MAP_SHEET);
  if (!fmSheet) return [];
  const lastRow = fmSheet.getLastRow();
  const lastCol = fmSheet.getLastColumn();
  if (lastRow < FIELD_MAP_DATA_ROW || lastCol < 2) return [];
  const grid = _readFieldMapGrid();
  if (!grid) return [];
  const dashKey = _fieldMapSheetKey(sheetName);
  const dashCol = grid.sheetColMap[dashKey];
  if (dashCol === undefined) return [];
  const masterCol = grid.masterCol;
  const rows = grid.rows;
  const byPair = {};
  const order = [];
  rows.forEach(function (row, k) {
    const crm = String(row[masterCol] || '').trim();
    const dash = String(row[dashCol] || '').trim();
    if (!crm || !dash) return;
    const key = dash + '\n' + crm;
    if (!byPair[key]) {
      byPair[key] = { field: dash, crmHeader: crm, slots: [] };
      order.push(key);
    }
    // Date row for this slot: the FIELD MAP row directly above
    // it, when that row carries no Dashboard field of its own
    // (blank) or carries Call time (the date comes from the
    // Call time field - Luke, Oct 28). Any other above-row is
    // not a date row, so the slot gets no paired date.
    let dateHeader = null;
    if (k > 0) {
      const prevCrm = String(rows[k - 1][masterCol] || '').trim();
      const prevDash = String(rows[k - 1][dashCol] || '').trim();
      if (prevCrm && prevCrm !== crm && (!prevDash || prevDash === ACTION_FORM_CALL_TIME_COL)) dateHeader = prevCrm;
    }
    byPair[key].slots.push({ dateHeader: dateHeader });
  });
  // SEQUENCED = CALL SEQUENCE (Oct 29, AK): a group counts
  // only when at least one of its slots pairs with a date row.
  // A duplicate pair with no date anywhere (Oct 29: two stray
  // Dashboard 'Brand' cells on Future Use rows made a phantom
  // Brand/Future Use group) is a mapping typo, not a sequence:
  // without this guard it hijacked the save writer (the form's
  // Brand value landed in a Future Use column) and printed a
  // bogus "Call 1: Brand 3" line in Past Notes. Such pairs fall
  // back to ordinary single-column behaviour.
  return order.map(function (key) { return byPair[key]; })
    .filter(function (g) {
      return g.slots.length > 1 &&
        g.slots.some(function (slot) { return !!slot.dateHeader; });
    });
}

/**
 * @function _parseA1
 * @description Parses an A1-style cell reference (A1, G4, AA12) into a
 * 1-based { row, col }. Case-insensitive, trims whitespace.
 * Returns null for anything that is not letters followed by digits.
 * @param {string} ref  the cell reference text
 * @returns {Object|null}  { row, col } or null when invalid
 */
function _parseA1(ref) {
  const m = /^([A-Za-z]+)([0-9]+)$/.exec(String(ref || '').trim());
  if (!m) return null;
  let col = 0;
  const letters = m[1].toUpperCase();
  for (let i = 0; i < letters.length; i++) col = col * 26 + (letters.charCodeAt(i) - 64);
  const row = parseInt(m[2], 10);
  if (col < 1 || row < 1) return null;
  return { row: row, col: col };
}

/**
 * @function _colToA1
 * @description Converts a 1-based column number to its A1 letters
 * (1 -> A, 27 -> AA). Inverse of _parseA1.
 * @param {number} col  1-based column number
 * @returns {string}  the column letters
 */
function _colToA1(col) {
  let out = '';
  while (col > 0) {
    const rem = (col - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    col = Math.floor((col - 1) / 26);
  }
  return out;
}

/**
 * @function _readHeaderLocationTable
 * @description Reads the Dashboard Header Location table from the Setup
 * sheet. TABLE CONTRACT (Oct 29, AM): the table is found by its header
 * row, which holds the exact texts 'Field' and 'Header cell' (plus
 * optional 'Value direction'), wherever it sits on Setup - never by a
 * fixed position. One row per field: Field = the header text as it
 * appears on the form; Header cell = the A1 reference of the cell
 * holding that header; Value direction = UP, DOWN, LEFT or RIGHT
 * (blank means DOWN). Data rows run until the first row with both
 * Field and Header cell blank. Rows with an invalid reference are
 * skipped here and reported by the Check item instead. A field
 * registered twice keeps its first row. Returns {} when no table
 * exists yet.
 * @returns {Object}  { fieldName: { headerRow, headerCol, valueRow, valueCol, direction } }
 */
function _readHeaderLocationTable() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const setup = ss.getSheetByName(SETUP_SHEET_NAME);
  if (!setup) return {};
  const lastRow = setup.getLastRow();
  const lastCol = setup.getLastColumn();
  if (lastRow < 1 || lastCol < 2) return {};
  const grid = setup.getRange(1, 1, lastRow, lastCol).getValues();
  let hdr = -1, fCol = -1, cCol = -1, dCol = -1;
  for (let r = 0; r < grid.length; r++) {
    let f = -1, c = -1, d = -1;
    for (let col = 0; col < grid[r].length; col++) {
      const t = String(grid[r][col] || '').trim();
      if (t === 'Field' || t === 'Dashboard Headers') f = col;
      else if (t === 'Header cell' || t === 'Location') c = col;
      else if ((t === 'Value direction' || t === 'Field Position')) d = col;
    }
    if (f >= 0 && c >= 0) { hdr = r; fCol = f; cCol = c; dCol = d; break; }
  }
  if (hdr < 0) return {};
  const map = {};
  for (let r = hdr + 1; r < grid.length; r++) {
    const field = String(grid[r][fCol] || '').trim();
    const ref = String(grid[r][cCol] || '').trim();
    if (!field && !ref) break;
    if (!field || !ref) continue;
    if (map[field] !== undefined) continue; // first row wins
    const pos = _parseA1(ref);
    if (pos) {
      let dir = dCol >= 0 ? String(grid[r][dCol] || '').trim().toUpperCase() : 'DOWN';
      if (dir !== 'UP' && dir !== 'DOWN' && dir !== 'LEFT' && dir !== 'RIGHT') dir = 'DOWN';
      map[field] = {
        headerRow: pos.row, headerCol: pos.col,
        valueRow: pos.row + (dir === 'DOWN' ? 1 : dir === 'UP' ? -1 : 0),
        valueCol: pos.col + (dir === 'RIGHT' ? 1 : dir === 'LEFT' ? -1 : 0),
        direction: dir
      };
    } else if (ref.charAt(0) !== '#') {
      // Demo layout (Oct 30, AN): the Location cell holds the
      // header text itself (often a live formula pulling it from
      // the form), not an A1 reference. Keep it as a hint; the
      // finder resolves it by searching the form for that text.
      // A '#REF!' (or any '#...') cell is a broken formula and
      // is skipped, so the block fallback finds the field.
      map[field] = { hint: ref, direction: 'DOWN' };
    }
  }
  return map;
}

/**
 * @function _headerLocationFor
 * @description Looks one field up in the Dashboard Header Location table.
 * Returns null when the table is absent or does not name the field, so
 * callers fall back to the block layout.
 * @param {string} fieldName  the header text to look up
 * @returns {Object|null}  { headerRow, headerCol, valueRow, valueCol, direction } or null
 */
function _headerLocationFor(fieldName) {
  if (!fieldName) return null;
  const map = _readHeaderLocationTable();
  return map[fieldName] || null;
}

/**
 * @function _readHeaderLocationTableEntries
 * @description Reads the Dashboard Header Location table from Setup as
 * ORDERED entries, one per field row (first row wins for a repeated
 * field). Each entry carries its Setup row and column, so Repair can
 * write a moved field's new Location cell back. A1 references resolve
 * to positions (direction from the direction column, blank = DOWN)
 * ONLY when the form cell actually holds the field's header text
 * (AX: a hand-moved block leaves a stale ref pointing at an empty
 * or unrelated cell, and trusting it builds a phantom block whose
 * header set then hides the live row from discovery - the row-34
 * clear miss, Nov 1); a stale A1 resolves to null with reason
 * 'stale'. Without a form sheet (setup gate) there is nothing to
 * check against, so the ref resolves as before. Hint references
 * resolve against the form sheet when one is given; anything else
 * resolves to null with a reason ('broken' for a '#...' formula,
 * 'missing' otherwise). Direction header spellings
 * 'Value direction' and 'Field Position' are both accepted (Demo
 * uses 'Field Position '). Returns [] when no table exists yet.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} [sheet]  the form sheet, for hint resolution
 * @returns {Array}  [{ field, setupRow, refCol, dirCol, ref, direction, resolved, reason, wasHint }]
 */
function _readHeaderLocationTableEntries(sheet) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const setup = ss.getSheetByName(SETUP_SHEET_NAME);
  if (!setup) return [];
  const lastRow = setup.getLastRow();
  const lastCol = setup.getLastColumn();
  if (lastRow < 1 || lastCol < 2) return [];
  const grid = setup.getRange(1, 1, lastRow, lastCol).getValues();
  let hdr = -1, fCol = -1, cCol = -1, dCol = -1;
  for (let r = 0; r < grid.length; r++) {
    let f = -1, c = -1, d = -1;
    for (let col = 0; col < grid[r].length; col++) {
      const t = String(grid[r][col] || '').trim();
      if (t === 'Field' || t === 'Dashboard Headers') f = col;
      else if (t === 'Header cell' || t === 'Location') c = col;
      else if (t === 'Value direction' || t === 'Field Position') d = col;
    }
    if (f >= 0 && c >= 0) { hdr = r; fCol = f; cCol = c; dCol = d; break; }
  }
  if (hdr < 0) return [];
  // AX: one read of the form grid, so every A1 reference below
  // can be checked against the cell it points at (fail-open:
  // a failed read leaves refs resolving as before).
  let formGrid = null;
  if (sheet) {
    try {
      const flr = sheet.getLastRow(), flc = sheet.getLastColumn();
      formGrid = (flr >= 1 && flc >= 1) ? sheet.getRange(1, 1, flr, flc).getValues() : [];
    } catch (_) { formGrid = null; }
  }
  const entries = [];
  const seen = {};
  for (let r = hdr + 1; r < grid.length; r++) {
    const field = String(grid[r][fCol] || '').trim();
    const ref = String(grid[r][cCol] || '').trim();
    if (!field && !ref) break;
    if (!field || seen[field]) continue;
    seen[field] = true;
    let dir = dCol >= 0 ? String(grid[r][dCol] || '').trim().toUpperCase() : 'DOWN';
    if (dir !== 'UP' && dir !== 'DOWN' && dir !== 'LEFT' && dir !== 'RIGHT') dir = 'DOWN';
    const entry = { field: field, setupRow: r + 1, refCol: cCol, dirCol: dCol, ref: ref, direction: dir, resolved: null, reason: '', wasHint: false };
    const pos = _parseA1(ref);
    if (pos) {
      let stale = false;
      if (formGrid) {
        const rowVals = formGrid[pos.row - 1] || [];
        const actual = String(rowVals[pos.col - 1] === undefined ? '' : rowVals[pos.col - 1]).trim();
        if (actual !== field) stale = true;
      }
      if (stale) {
        entry.reason = 'stale';
      } else {
        entry.resolved = {
          headerRow: pos.row, headerCol: pos.col,
          valueRow: pos.row + (dir === 'DOWN' ? 1 : dir === 'UP' ? -1 : 0),
          valueCol: pos.col + (dir === 'RIGHT' ? 1 : dir === 'LEFT' ? -1 : 0),
          direction: dir
        };
      }
    } else if (ref.charAt(0) === '#') {
      entry.reason = 'broken';
    } else if (ref && sheet) {
      const found = _findFormHeaderCellByText(sheet, ref);
      if (found) {
        entry.wasHint = true;
        entry.resolved = { headerRow: found.row, headerCol: found.col, valueRow: found.row + 1, valueCol: found.col, direction: 'DOWN' };
      } else {
        entry.reason = 'missing';
      }
    } else {
      entry.reason = 'missing';
    }
    entries.push(entry);
  }
  return entries;
}

/**
 * @function _readHeaderLocationTableRows
 * @description The table's resolved positions only, in table order:
 * one row per field whose location resolves (A1 reference, or a hint
 * the form sheet can find). Unresolved rows are skipped here and
 * reported by Check / Repair instead.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} [sheet]  the form sheet, for hint resolution
 * @returns {Array}  [{ field, headerRow, headerCol, valueRow, valueCol, direction }]
 */
function _readHeaderLocationTableRows(sheet) {
  var _bk = _bkFor(sheet);
  if (_bk && _bk.entries) return _bk.entries.filter(function (e) { return !!e.resolved; }).map(function (e) { return { field: e.field, headerRow: e.resolved.headerRow, headerCol: e.resolved.headerCol, valueRow: e.resolved.valueRow, valueCol: e.resolved.valueCol, direction: e.resolved.direction }; });
  const rows = [];
  _readHeaderLocationTableEntries(sheet).forEach(function (e) {
    if (e.resolved) rows.push({ field: e.field, headerRow: e.resolved.headerRow, headerCol: e.resolved.headerCol, valueRow: e.resolved.valueRow, valueCol: e.resolved.valueCol, direction: e.resolved.direction });
  });
  return rows;
}

/**
 * @function _headerLocationTableHasFields
 * @description True when the Dashboard Header Location table names at
 * least one field row. Setup uses it as the gate: a table with fields
 * means the layout belongs to the table, never to a rebuild.
 * @returns {boolean}  true when the table has field rows
 */
function _headerLocationTableHasFields() {
  return _readHeaderLocationTableEntries(null).length > 0;
}

/**
 * ============================================================
 *  SECTION BK : PER-EXECUTION STRUCTURE CACHE (SPEED)
 *
 *  Nov 3, 2026 (Luke: the tick-load transfer was taking far
 *  too long): one tick-load called _findFormFieldPosition
 *  dozens of times, and every call re-read the ENTIRE Setup
 *  sheet grid AND the ENTIRE form grid (via
 *  _readHeaderLocationTableEntries), while _liveFormLayout
 *  re-read the same grids again on every clear, write and
 *  snapshot read. That was ~20+ full-sheet reads per tick,
 *  which is why the box took so long to uncheck (the uncheck
 *  is the LAST step of the load).
 *
 *  BK primes ONE cache at the start of a load/trigger
 *  execution and clears it at the end (try/finally, so a
 *  throw or an early return cannot leak it). The cache holds
 *  STRUCTURE ONLY - field positions, block layout, the
 *  field-to-CRM map, CRM headers, dropdown lists and
 *  validations. It never holds cell VALUES, so the clear and
 *  write steps mid-execution cannot stale it, and headers do
 *  not move mid-execution. Outside a primed execution every
 *  helper behaves exactly as before. If priming throws, the
 *  cache stays off and the old (slow, correct) path runs.
 * ============================================================
 */
var _bkCache = null;

function _bkFor(sheet) {
  if (!_bkCache || !sheet) return null;
  try {
    return _bkCache.sheetName === sheet.getName() ? _bkCache : null;
  } catch (_) {
    return null;
  }
}

function _bkPrime(formSheet) {
  if (_bkCache) return false;
  try {
    var entries = _readHeaderLocationTableEntries(formSheet);
    _bkCache = { sheetName: formSheet.getName(), entries: entries, posMap: null, layout: null, formMap: null, master: null, validations: null, lists: {}, missed: {} };
    var layout = _liveFormLayout(formSheet);
    var posMap = {};
    entries.forEach(function (e) { if (e.resolved) posMap[e.field] = e.resolved; });
    layout.blocks.forEach(function (block) {
      block.fields.forEach(function (field, i) {
        if (field && !posMap[field]) posMap[field] = { headerRow: block.headerRow, headerCol: i + 1, valueRow: block.valueRow, valueCol: i + 1, direction: 'DOWN' };
      });
    });
    _bkCache.posMap = posMap;
    _bkCache.layout = layout;
    _bkCache.formMap = _getFormFieldToCrmMap(formSheet);
    _bkCache.master = getMasterSchema();
    _bkCache.validations = _readFormValidations(formSheet);
    _bkCache.prevNotes = _findPreviousNotesCell(formSheet);
  } catch (_) {
    _bkCache = null;
    return false;
  }
  return true;
}

function _bkClearCache() {
  _bkCache = null;
}

/**
 * @function _bkFollowUpCell
 * @description BL: the follow-up value cell position, remembered
 * across executions in document properties and VERIFIED against
 * the live header cell (one read) before use. A hand-moved
 * header fails verification and falls back to the full finder,
 * which re-stores the new position - so a moved header can
 * never strand follow-up picks. Without this, EVERY ordinary
 * Dashboard edit paid for a full Headers-table + layout scan
 * just to learn the edit was not the follow-up cell.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet  the form sheet
 * @returns {Object|null}  the finder position, or null
 */
function _bkFollowUpCell(sheet) {
  try {
    var raw = PropertiesService.getDocumentProperties().getProperty('BK_FOLLOWUP_CELL');
    if (raw) {
      var saved = JSON.parse(raw);
      if (saved && saved.headerRow && saved.headerCol && saved.valueRow && saved.valueCol) {
        var actual = String(sheet.getRange(saved.headerRow, saved.headerCol).getValue()).trim();
        if (actual === FOLLOW_UP_COL) return saved;
      }
    }
  } catch (_) {}
  var pos = _findFormFieldPosition(sheet, FOLLOW_UP_COL);
  if (pos) {
    try { PropertiesService.getDocumentProperties().setProperty('BK_FOLLOWUP_CELL', JSON.stringify(pos)); } catch (_) {}
  }
  return pos;
}

/**
 * @function _findFormFieldPosition
 * @description One field's full position: table first (direction-aware),
 * then the live layout scan. Returns null when the field is nowhere.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet      the form sheet
 * @param {string}                             fieldName  the field's live header text
 * @returns {Object|null}  { headerRow, headerCol, valueRow, valueCol, direction } or null
 */
function _findFormFieldPosition(sheet, fieldName) {
  var _bk = _bkFor(sheet);
  if (_bk && _bk.posMap && _bk.posMap[fieldName]) return _bk.posMap[fieldName];
  if (_bk && _bk.missed && _bk.missed[fieldName]) return null;
  const entries = _readHeaderLocationTableEntries(sheet);
  for (let i = 0; i < entries.length; i++) {
    if (entries[i].field === fieldName && entries[i].resolved) return entries[i].resolved;
  }
  const layout = _liveFormLayout(sheet);
  for (let bi = 0; bi < layout.blocks.length; bi++) {
    const block = layout.blocks[bi];
    const idx = block.fields.indexOf(fieldName);
    if (idx >= 0) return { headerRow: block.headerRow, headerCol: idx + 1, valueRow: block.valueRow, valueCol: idx + 1, direction: 'DOWN' };
  }
  if (_bk) { if (!_bk.missed) _bk.missed = {}; _bk.missed[fieldName] = true; }
  return null;
}

/**
 * @function _applyFormValidationsByName
 * @description Applies the form's dropdowns and formats by FIELD NAME
 * (table-first finder), never by block row. Used by setup's gated
 * path, so a setup run on a hand-placed layout can refresh the
 * controls without moving a single header. Returns note lines for
 * fields it could not find.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet  the form sheet
 * @returns {Array}  note lines for missing fields (empty when all applied)
 */
function _applyFormValidationsByName(sheet) {
  const notes = [];
  function dropdown(field, listHeader, fallback, what) {
    const cell = _findFormFieldCell(sheet, field);
    if (!cell) { notes.push(field + ' header not found - ' + what + ' not installed.'); return; }
    sheet.getRange(cell.row, cell.col).setDataValidation(
      SpreadsheetApp.newDataValidation().requireValueInList(_getSetupListByHeader(listHeader, fallback), true).build());
  }
  function format(field, fmt, what) {
    const cell = _findFormFieldCell(sheet, field);
    if (!cell) { notes.push(field + ' header not found - ' + what + ' not set.'); return; }
    sheet.getRange(cell.row, cell.col).setNumberFormat(fmt);
  }
  dropdown('Status', 'Status options', ['-- In Progress --', 'Save to CRM', 'On Hold', 'Dropped'], 'Status dropdown');
  dropdown('Follow-up', 'Follow-up options', FOLLOW_UP_OPTIONS, 'Follow-up dropdown');
  (function () {
    const cell = _findFormFieldCell(sheet, 'Info to be sent');
    if (!cell) { notes.push('Info to be sent header not found - Info dropdown not installed.'); return; }
    sheet.getRange(cell.row, cell.col).setDataValidation(_infoDropdownValidation());
  })();
  dropdown('New Status', 'New Status options', NEW_STATUS_OPTIONS, 'New Status dropdown');
  (function () {
    const cell = _findFormFieldCell(sheet, 'Brand');
    if (!cell) { notes.push('Brand header not found - Brand dropdown not installed.'); return; }
    sheet.getRange(cell.row, cell.col).setDataValidation(_brandDropdownValidation());
  })();
  format('Follow-up date/time', 'yyyy-MM-dd HH:mm', 'date/time format');
  format(ACTION_FORM_CALL_TIME_COL, 'HH:mm', 'time format');
  const checkboxRule = SpreadsheetApp.newDataValidation().requireCheckbox().build();
  _getSetupListByHeader('Checkbox fields', DEFAULT_CHECKBOX_FIELDS).forEach(function (name) {
    if (!name || name === 'Brand') return;
    const cell = _findFormFieldCell(sheet, name);
    if (!cell) { notes.push('Checkbox field ' + name + ' not found on the form - checkbox not installed.'); return; }
    sheet.getRange(cell.row, cell.col).setDataValidation(checkboxRule);
  });
  return notes;
}


/**
 * @function _seedHeaderLocationTable
 * @description Fills the Dashboard Header Location table from the live
 * block layout, one row per distinct field (first occurrence wins for
 * repeated header texts such as Future Use). Fills an existing table
 * only when it is empty; a table that already holds fields is never
 * overwritten - edit it directly instead. When no table exists, one
 * is appended below the Setup sheet's current content, with a title
 * row, a header row, and one row per field. Returns the message the
 * menu item shows.
 * @returns {string}  the result message
 */
function _seedHeaderLocationTable() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const setup = ss.getSheetByName(SETUP_SHEET_NAME);
  const formSheet = _requireFormSheet(false);
  if (!setup || !formSheet) return 'Setup or Action Dashboard sheet not found.';
  const lastRow = setup.getLastRow();
  const lastCol = setup.getLastColumn();
  const grid = (lastRow >= 1 && lastCol >= 1) ? setup.getRange(1, 1, lastRow, lastCol).getValues() : [];
  let hdr = -1, fCol = -1, cCol = -1, dCol = -1;
  for (let r = 0; r < grid.length; r++) {
    let f = -1, c = -1, d = -1;
    for (let col = 0; col < grid[r].length; col++) {
      const t = String(grid[r][col] || '').trim();
      if (t === 'Field' || t === 'Dashboard Headers') f = col;
      else if (t === 'Header cell' || t === 'Location') c = col;
      else if ((t === 'Value direction' || t === 'Field Position')) d = col;
    }
    if (f >= 0 && c >= 0) { hdr = r; fCol = f; cCol = c; dCol = d; break; }
  }
  if (hdr >= 0) {
    let count = 0;
    for (let r = hdr + 1; r < grid.length; r++) {
      const field = String(grid[r][fCol] || '').trim();
      const ref = String(grid[r][cCol] || '').trim();
      if (!field && !ref) break;
      if (field) count++;
    }
    if (count > 0) return 'Dashboard Header Location table already has ' + count + ' field(s) - seeding never overwrites it. Edit the table directly to change a location.';
  }
  const layout = _liveFormLayout(formSheet);
  const seen = {};
  const rows = [];
  layout.blocks.forEach(function (block) {
    block.fields.forEach(function (field, i) {
      if (!field || seen[field]) return;
      seen[field] = true;
      const hc = i + 1, hr = block.headerRow, vr = block.valueRow, vc = i + 1;
      let dir = 'DOWN';
      if (vr === hr - 1 && vc === hc) dir = 'UP';
      else if (vr === hr && vc === hc - 1) dir = 'LEFT';
      else if (vr === hr && vc === hc + 1) dir = 'RIGHT';
      rows.push([field, _colToA1(hc) + hr, dir]);
    });
  });
  if (!rows.length) return 'No fields found on the form to seed.';
  if (hdr >= 0) {
    rows.forEach(function (row, k) {
      setup.getRange(hdr + 2 + k, fCol + 1).setValue(row[0]);
      setup.getRange(hdr + 2 + k, cCol + 1).setValue(row[1]);
      if (dCol >= 0) setup.getRange(hdr + 2 + k, dCol + 1).setValue(row[2]);
    });
    return 'Seeded ' + rows.length + ' field(s) into the existing Dashboard Header Location table.';
  }
  const startRow = setup.getLastRow() + 2;
  setup.getRange(startRow, 1).setValue('Dashboard Header Location');
  setup.getRange(startRow + 1, 1, 1, 3).setValues([['Field', 'Header cell', 'Value direction']]);
  rows.forEach(function (row, k) {
    setup.getRange(startRow + 2 + k, 1, 1, 3).setValues([row]);
  });
  return 'Seeded ' + rows.length + ' field(s) into a new Dashboard Header Location table on Setup (row ' + startRow + '). Edit any row to move a field - the table wins over the blocks from now on.';
}

/**
 * @function _checkHeaderLocationTable
 * @description Reports on the Dashboard Header Location table: rows with
 * an invalid header-cell reference, an invalid direction, or a header
 * cell whose text no longer matches the field (moved or missing);
 * live form fields missing from the table; and table fields no longer
 * on the form. Returns the report the menu item shows.
 * @returns {string}  the report
 */
function _checkHeaderLocationTable() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const setup = ss.getSheetByName(SETUP_SHEET_NAME);
  const formSheet = _requireFormSheet(false);
  if (!setup || !formSheet) return 'Setup or Action Dashboard sheet not found.';
  const lastRow = setup.getLastRow();
  const lastCol = setup.getLastColumn();
  const grid = (lastRow >= 1 && lastCol >= 1) ? setup.getRange(1, 1, lastRow, lastCol).getValues() : [];
  let hdr = -1, fCol = -1, cCol = -1, dCol = -1;
  for (let r = 0; r < grid.length; r++) {
    let f = -1, c = -1, d = -1;
    for (let col = 0; col < grid[r].length; col++) {
      const t = String(grid[r][col] || '').trim();
      if (t === 'Field' || t === 'Dashboard Headers') f = col;
      else if (t === 'Header cell' || t === 'Location') c = col;
      else if ((t === 'Value direction' || t === 'Field Position')) d = col;
    }
    if (f >= 0 && c >= 0) { hdr = r; fCol = f; cCol = c; dCol = d; break; }
  }
  if (hdr < 0) return 'No Dashboard Header Location table on Setup yet. Run Headers > Seed Dashboard Header Location table to create one.';
  const map = _readHeaderLocationTable();
  const issues = [];
  for (let r = hdr + 1; r < grid.length; r++) {
    const field = String(grid[r][fCol] || '').trim();
    const ref = String(grid[r][cCol] || '').trim();
    if (!field && !ref) break;
    if (!field) { issues.push('Row ' + (r + 1) + ': header cell ' + ref + ' has no field name.'); continue; }
    if (!ref) { issues.push(field + ': no header cell.'); continue; }
    const pos = _parseA1(ref);
    if (!pos) {
      if (ref.charAt(0) === '#') { issues.push(field + ': header cell ' + ref + ' is a broken formula - the field falls back to the block layout.'); }
      else {
        const found = _findFormHeaderCellByText(formSheet, ref);
        if (!found) issues.push(field + ': header text ' + ref + ' was not found on the form.');
      }
      continue;
    }
    const dir = dCol >= 0 ? String(grid[r][dCol] || '').trim().toUpperCase() : 'DOWN';
    if (dir && dir !== 'UP' && dir !== 'DOWN' && dir !== 'LEFT' && dir !== 'RIGHT') issues.push(field + ': value direction ' + dir + ' is not UP, DOWN, LEFT or RIGHT (treated as DOWN).');
    const actual = String(formSheet.getRange(pos.row, pos.col).getValue() || '').trim();
    if (actual !== field) issues.push(field + ': header cell ' + ref + ' reads "' + actual + '" instead - the header moved or is missing.');
  }
  const live = {};
  _liveFormLayout(formSheet).blocks.forEach(function (block) {
    block.fields.forEach(function (f) { if (f) live[f] = true; });
  });
  const missing = Object.keys(live).filter(function (f) { return map[f] === undefined; });
  const extra = Object.keys(map).filter(function (f) { return !live[f]; });
  const cap = function (list) {
    if (list.length <= 15) return list.join(', ');
    return list.slice(0, 15).join(', ') + ' and ' + (list.length - 15) + ' more';
  };
  if (!issues.length && !missing.length && !extra.length) {
    return 'Dashboard Header Location table OK: ' + Object.keys(map).length + ' field(s), all header cells match.';
  }
  let report = 'Dashboard Header Location table: ' + Object.keys(map).length + ' field(s).';
  if (issues.length) report += '\n' + issues.join('\n');
  if (missing.length) report += '\nNot in table: ' + cap(missing);
  if (extra.length) report += '\nNot on form: ' + cap(extra);
  return report;
}

/**
 * @function seedHeaderLocationTable
 * @description Menu entry: seeds the Dashboard Header Location table
 * (see _seedHeaderLocationTable) and shows the result.
 */
/**
 * @function _refreshHeaderLocationTable
 * @description Scans every header on the Action Dashboard (canonical
 * blocks + discovered below-fold blocks) and applies its location
 * to the Setup Dashboard Header Location table: existing rows get
 * their Location cell rewritten to the current A1 reference
 * (header-text hints and '#REF!' formulas replaced), missing
 * fields are appended, rows for headers no longer on the form are
 * left in place and reported. First occurrence wins for repeated
 * headers. Unlike Seed, this DOES update a table that already
 * holds fields - that is the whole point.
 * @returns {string}  the result message
 */
function _refreshHeaderLocationTable() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const setup = ss.getSheetByName(SETUP_SHEET_NAME);
  const formSheet = _requireFormSheet(false);
  if (!setup || !formSheet) return 'Setup or Action Dashboard sheet not found.';
  const lastRow = setup.getLastRow();
  const lastCol = setup.getLastColumn();
  if (lastRow < 1 || lastCol < 2) return 'Setup sheet is empty - run Headers > Seed Dashboard Header Location table to create the table.';
  const grid = setup.getRange(1, 1, lastRow, lastCol).getValues();
  let hdr = -1, fCol = -1, cCol = -1, dCol = -1;
  for (let r = 0; r < grid.length; r++) {
    let f = -1, c = -1, d = -1;
    for (let col = 0; col < grid[r].length; col++) {
      const tx = String(grid[r][col] || '').trim();
      if (tx === 'Field' || tx === 'Dashboard Headers') f = col;
      else if (tx === 'Header cell' || tx === 'Location') c = col;
      else if ((tx === 'Value direction' || tx === 'Field Position')) d = col;
    }
    if (f >= 0 && c >= 0) { hdr = r; fCol = f; cCol = c; dCol = d; break; }
  }
  if (hdr < 0) return 'No Dashboard Header Location table on Setup yet. Run Headers > Seed Dashboard Header Location table to create one.';
  const layout = _liveFormLayout(formSheet);
  const loc = {};
  layout.blocks.forEach(function (block) {
    block.fields.forEach(function (field, i) {
      if (!field || loc[field]) return;
      loc[field] = _colToA1(i + 1) + block.headerRow;
    });
  });
  let updated = 0;
  const present = {};
  let dataCount = 0;
  for (let r = hdr + 1; r < grid.length; r++) {
    const field = String(grid[r][fCol] || '').trim();
    const ref = String(grid[r][cCol] || '').trim();
    if (!field && !ref) break;
    dataCount++;
    if (!field) continue;
    present[field] = true;
    if (loc[field] && ref !== loc[field]) {
      setup.getRange(r + 1, cCol + 1).setValue(loc[field]);
      if (dCol >= 0) setup.getRange(r + 1, dCol + 1).setValue('DOWN');
      updated++;
    }
  }
  let appended = 0;
  Object.keys(loc).forEach(function (field) {
    if (present[field]) return;
    const row = hdr + 2 + dataCount;
    setup.getRange(row, fCol + 1).setValue(field);
    setup.getRange(row, cCol + 1).setValue(loc[field]);
    if (dCol >= 0) setup.getRange(row, dCol + 1).setValue('DOWN');
    dataCount++;
    appended++;
  });
  const stale = Object.keys(present).filter(function (f) { return !loc[f]; });
  return 'Dashboard Header Location table refreshed: ' + updated + ' location(s) updated, ' + appended + ' field(s) added' +
    (stale.length ? ', ' + stale.length + ' row(s) left in place (no longer on the form): ' + stale.join(', ') : '') +
    '. Location cells now hold A1 references (header-text formulas replaced).';
}

/**
 * @function refreshHeaderLocationTable
 * @description Menu entry: refreshes the Dashboard Header Location
 * table (see _refreshHeaderLocationTable) and shows the result.
 */
function refreshHeaderLocationTable() {
  try {
    let msg = _refreshHeaderLocationTable();
    const note = _reinstallCrmRoutingDropdownsNote();
    if (note) msg += '\n' + note;
    SpreadsheetApp.getUi().alert(msg);
  } catch (err) {
    SpreadsheetApp.getUi().alert('Refresh failed: ' + err.message);
  }
}

// BG (Nov 2, 2026): menu item removed per Luke's menu-review decisions; function kept.
function seedHeaderLocationTable() {
  try {
    SpreadsheetApp.getUi().alert(_seedHeaderLocationTable());
  } catch (err) {
    SpreadsheetApp.getUi().alert('Seed failed: ' + err.message);
  }
}

/**
 * @function TEMPLATE_LINKS_SEED_ROWS
 * @description Seed-only data for the Template Links table on Setup
 * These links are written ONCE by the seeder; after
 * that the TABLE is the source of truth - edit links in the table,
 * never here. The generator reads the table, never this list.
 * Every key now carries its template link (BI: the 7 new
 * template links were filled in, so the seed is complete).
 */
const TEMPLATE_LINKS_SEED_ROWS = [
  ['After Initial Call - General', 'https://drive.google.com/file/d/1S7m0j9GbY0MYzurELcro_cgXNTwQPQiE/view'],
  ['After Initial Call - G&Z', 'https://drive.google.com/file/d/1TUooR5qeeFwnukOpeo2ui-Lrsxth5i5N/view'],
  ['After Initial Call - DEK', 'https://drive.google.com/file/d/1GeSVS9qBIB7N9wFpm-HrQdF_vOl9iB4o/view'],
  ['Email About us', 'https://drive.google.com/file/d/1KyR2tfVRKD0oQkiwBJs5sz58a-fEAu2C/view'],
  ['Send Pricing', 'https://drive.google.com/file/d/1JRi_n2HWjLsUFOy02fvipTisNSzU6gG5/view'],
  ['Email Website info', 'https://drive.google.com/file/d/126Pg-63pmLcaYcFMTVJbxaj6VXDCB34p/view'],
  ['Follow-up 1', 'https://drive.google.com/file/d/1p4_OBSpWyPcuHbKRZnXdtFG-ljhyHiJ5/view'],
  ['Follow-up 2', 'https://drive.google.com/file/d/1kN4LWGcBbRo2FluQRVyyV291x1HdcQvD/view'],
  ['Follow-up 3', 'https://drive.google.com/file/d/17G1Ho7toyzvgg6kGoajRv3DVbbWfIywN/view'],
  ['Re-engagement', 'https://drive.google.com/file/d/1rXKtrhV-2x11KpnT1x-VKAFNzsXioI8b/view']
];
const TEMPLATE_LINKS_KEY_HEADER = 'Key name';
const TEMPLATE_LINKS_LINK_HEADER = 'Link';

/**
 * @function _findTemplateLinksColumns
 * @description BI: finds the Template Links table on Setup by
 * its row-1 header text ("Key name"), never by a fixed column,
 * so the table keeps working wherever it sits - including
 * after Luke adds a blank spacer column between Setup tables.
 * The link column is always the column right after the key
 * column. Returns null when the table is absent.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} setup  the Setup sheet
 * @returns {{keyCol:number,linkCol:number}|null}  the two columns, or null
 */
function _findTemplateLinksColumns(setup) {
  if (!setup) return null;
  try {
    const headers = setup.getRange(1, 1, 1, setup.getMaxColumns()).getValues()[0];
    for (let i = 0; i < headers.length; i++) {
      if (String(headers[i]).trim() === TEMPLATE_LINKS_KEY_HEADER) return { keyCol: i + 1, linkCol: i + 2 };
    }
  } catch (_) {}
  return null;
}

/**
 * @function _lastNonEmptyRowInColumn
 * @description BJ: last row (1-based) at or after fromRow in a
 * Setup column whose trimmed value is non-empty, or null when
 * the column is empty. Lets a live range stop at the table's
 * real end instead of trailing blank rows.
 */
function _lastNonEmptyRowInColumn(setup, col, fromRow) {
  try {
    const lastRow = setup.getLastRow();
    if (lastRow < fromRow) return null;
    const vals = setup.getRange(fromRow, col, lastRow - fromRow + 1, 1).getValues();
    for (let i = vals.length - 1; i >= 0; i--) {
      if (String(vals[i][0] || '').trim() !== '') return fromRow + i;
    }
  } catch (_) {}
  return null;
}

/**
 * @function _setupColumnRange
 * @description BJ: the live data range of a Setup list column,
 * found by its row-1 header text (never a fixed column): rows
 * 2 through the last non-empty row. Null when the header or
 * the column is absent.
 */
function _setupColumnRange(setup, headerText) {
  if (!setup) return null;
  try {
    const headers = setup.getRange(1, 1, 1, setup.getMaxColumns()).getValues()[0];
    for (let i = 0; i < headers.length; i++) {
      if (String(headers[i]).trim() === headerText) {
        const last = _lastNonEmptyRowInColumn(setup, i + 1, 2);
        return last ? setup.getRange(2, i + 1, last - 1, 1) : null;
      }
    }
  } catch (_) {}
  return null;
}

/**
 * @function _templateLinksKeyRange
 * @description BJ: the live range of the Template Links key
 * column, found by its "Key name" header via
 * _findTemplateLinksColumns. Null when the table is absent.
 */
function _templateLinksKeyRange(setup) {
  const cols = _findTemplateLinksColumns(setup);
  if (!cols) return null;
  const last = _lastNonEmptyRowInColumn(setup, cols.keyCol, 2);
  return last ? setup.getRange(2, cols.keyCol, last - 1, 1) : null;
}

/**
 * @function _dropdownValidationFromRangeOrList
 * @description BJ: a dropdown validation that reads a live
 * range when one is available, else falls back to a copied
 * value list. A range validation re-reads the table on every
 * open, so editing the table updates the dropdown with no
 * reinstall; a copied list can only go stale.
 */
function _dropdownValidationFromRangeOrList(range, fallbackList) {
  const dv = SpreadsheetApp.newDataValidation();
  if (range) dv.requireValueInRange(range, true);
  else dv.requireValueInList(fallbackList, true);
  return dv.build();
}

/**
 * @function _infoDropdownValidation
 * @description BJ: the Info to be sent dropdown validation:
 * the live Template Links key range when the table exists,
 * else the Setup Info list (or the hardcoded ten) as before.
 */
function _infoDropdownValidation() {
  const setup = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SETUP_SHEET_NAME);
  const range = setup ? _templateLinksKeyRange(setup) : null;
  return _dropdownValidationFromRangeOrList(range, _getSetupListByHeader('Info to be sent', INFO_TO_BE_SENT_VALUES));
}

/**
 * @function _brandDropdownValidation
 * @description BJ: the Brand dropdown validation: the live
 * Setup Brands range when the table exists, else the Brands
 * list (or Brand 3) as before.
 */
function _brandDropdownValidation() {
  const setup = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SETUP_SHEET_NAME);
  const range = setup ? _setupColumnRange(setup, 'Brands') : null;
  return _dropdownValidationFromRangeOrList(range, _getSetupListByHeader('Brands', ['Brand 3']));
}

/**
 * @function _seedTemplateLinksTable
 * @description Seeds the Template Links table on Setup: one row
 * per key in TEMPLATE_LINKS_SEED_ROWS. The table is found by
 * its row-1 "Key name" header, never by a fixed column, so it
 * keeps working wherever it sits on Setup (BI: Luke's spacing
 * rule - one blank column between Setup tables). Per-key
 * append: keys already in the table are left alone, missing
 * keys are appended at the table's own end - nothing already
 * there is ever overwritten. Blank-link fill: a key already
 * in the table whose link cell is blank gets the seed link
 * filled in - this is what fills Luke's existing blank rows
 * on Demo. A non-blank link cell is NEVER overwritten, even
 * when it differs from the seed. On a sheet with no table
 * yet, the table is created one blank spacer column past the
 * last used column. Returns the message the menu item shows.
 * @returns {string}  the result message
 */
function _seedTemplateLinksTable() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const setup = ss.getSheetByName(SETUP_SHEET_NAME);
  if (!setup) return 'Setup sheet not found.';
  // BI: header-based lookup (was: hardcoded columns). The
  // table's own end is the first blank key cell - NOT the
  // sheet's last row, which the Headers table pushes far below.
  // The write range is checked blank first, so stray content
  // below the table is never overwritten.
  let keyCol;
  let linkCol;
  let existing = {};
  let existingLink = {};
  let existingRow = {};
  let nextRow = 1;
  const cols = _findTemplateLinksColumns(setup);
  if (!cols) {
    // Fresh table: one blank spacer column after the last used
    // column, then the two headers, then all seed rows from row 2.
    keyCol = setup.getLastColumn() + 2;
    linkCol = keyCol + 1;
    setup.getRange(1, keyCol, 1, 2).setValues([[TEMPLATE_LINKS_KEY_HEADER, TEMPLATE_LINKS_LINK_HEADER]]);
    nextRow = 2;
  } else {
    keyCol = cols.keyCol;
    linkCol = cols.linkCol;
    const maxRows = setup.getMaxRows();
    const grid = setup.getRange(1, keyCol, maxRows, 2).getValues();
    for (let r = 0; r < grid.length; r++) {
      const k = String(grid[r][0] || '').trim();
      if (k === '') break;
      if (k !== TEMPLATE_LINKS_KEY_HEADER) {
        existing[k] = true;
        existingLink[k] = String(grid[r][1] || '').trim();
        existingRow[k] = r + 1;
      }
      nextRow = r + 2;
    }
  }
  const missing = TEMPLATE_LINKS_SEED_ROWS.filter(function (row) { return !existing[row[0]]; });
  const toFill = TEMPLATE_LINKS_SEED_ROWS.filter(function (row) {
    return existing[row[0]] && !existingLink[row[0]] && String(row[1] || '').trim() !== '';
  });
  if (missing.length === 0 && toFill.length === 0) return 'Template Links table already has every key - nothing added. Edit the table directly to change a link.';
  const writeRow = nextRow;
  if (missing.length > 0) {
    const target = setup.getRange(writeRow, keyCol, missing.length, 2).getValues();
    for (let r = 0; r < target.length; r++) {
      for (let c = 0; c < 2; c++) {
        if (String(target[r][c] || '').trim() !== '') {
          return 'Template Links table not seeded - the rows below it are not blank. Clear them or add the missing keys by hand on Setup (columns ' + _colLetter(keyCol) + ':' + _colLetter(linkCol) + ').';
        }
      }
    }
    setup.getRange(writeRow, keyCol, missing.length, 2).setValues(missing);
  }
  for (let i = 0; i < toFill.length; i++) {
    setup.getRange(existingRow[toFill[i][0]], linkCol).setValue(toFill[i][1]);
  }
  const colsText = '(columns ' + _colLetter(keyCol) + ':' + _colLetter(linkCol) + ')';
  if (missing.length > 0 && toFill.length > 0) {
    return 'Added ' + missing.length + ' key(s) and filled ' + toFill.length + ' blank link(s) in the Template Links table on Setup ' + colsText + '. Existing rows and links untouched - edit any link in the table; the table is what the app reads from now on.';
  }
  if (missing.length > 0) {
    return 'Added ' + missing.length + ' key(s) to the Template Links table on Setup ' + colsText + '. Existing rows untouched - edit any link in the table; the table is what the app reads from now on.';
  }
  return 'Filled ' + toFill.length + ' blank link(s) in the Template Links table on Setup ' + colsText + '. Existing links untouched - edit any link in the table; the table is what the app reads from now on.';
}

/**
 * @function _normalizeTemplateKey
 * @description BJ: trims a template key and strips any surrounding
 * quote characters. The email dialogue can hand the lookup a key
 * already wrapped in double quotes (its JSON value re-quoted),
 * which then never matches the clean key in the Template Links
 * table - the ""After Initial Call - DEK"" error. Stripping the
 * quotes here (and at the dialogue entry points) makes a quoted
 * key match exactly like a clean one.
 * @param {string} key  raw key, possibly quote-wrapped
 * @returns {string}  the clean key
 */
function _normalizeTemplateKey(key) {
  let s = String(key || '').trim();
  while (s.length >= 2) {
    const first = s.charAt(0);
    const last = s.charAt(s.length - 1);
    if ((first === '"' && last === '"') || (first === "'" && last === "'")) s = s.slice(1, -1).trim();
    else break;
  }
  return s;
}

/**
 * @function _getTemplateLinkForKey
 * @description Reads the Template Links table on Setup and
 * returns the link stored for a key (matched after trimming, so
 * trailing spaces in the key never break a lookup). The table
 * is found by its row-1 "Key name" header, never by a fixed
 * column (BI). Returns null when the key has no row or the
 * table is absent, and '' when the row exists but its link
 * cell is blank (no template file yet for that key).
 * @param {string} key  the 'Info to be sent' value to look up
 * @returns {string|null}  the link, '' for a blank link, null if absent
 */
function _getTemplateLinkForKey(key) {
  if (key === null || key === undefined) return null;
  const wanted = _normalizeTemplateKey(key);
  if (!wanted) return null;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const setup = ss.getSheetByName(SETUP_SHEET_NAME);
  if (!setup) return null;
  const cols = _findTemplateLinksColumns(setup);
  if (!cols) return null;
  const lastRow = setup.getLastRow();
  if (lastRow < 2) return null;
  const grid = setup.getRange(1, cols.keyCol, lastRow, 2).getValues();
  for (let r = 1; r < grid.length; r++) {
    if (String(grid[r][0] || '').trim() === wanted) {
      return String(grid[r][1] || '').trim();
    }
  }
  return null;
}

const TEMPLATE_LINKS_SUBJECT_HEADER = 'Subject';

/**
 * @function _getTemplateSubjectForKey
 * @description BS (Nov 6, 2026): reads the Subject column of the Template
 * Links table (the column right after the Link column) and returns the
 * subject stored for a key, or '' when the row has no subject yet. The
 * email dialogue prefills its Subject box with this; a blank falls back
 * to the template key, which is today's behaviour. Returns null when the
 * key has no row or the table is absent.
 * @param {string} key  the template key
 * @returns {string|null}
 */
function _getTemplateSubjectForKey(key) {
  if (key === null || key === undefined) return null;
  const wanted = _normalizeTemplateKey(key);
  if (!wanted) return null;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const setup = ss.getSheetByName(SETUP_SHEET_NAME);
  if (!setup) return null;
  const cols = _findTemplateLinksColumns(setup);
  if (!cols) return null;
  const lastRow = setup.getLastRow();
  if (lastRow < 2) return null;
  const grid = setup.getRange(1, cols.keyCol, lastRow, 3).getValues();
  for (let r = 1; r < grid.length; r++) {
    if (String(grid[r][0] || '').trim() === wanted) {
      return String(grid[r][2] || '').trim();
    }
  }
  return null;
}

/**
 * @function _driveFileIdFromLink
 * @description Pulls a Drive file ID out of a link, so the table only
 * ever needs to store links, never bare IDs. Handles the standard
 * /file/d/<id>/view form (with or without query parameters), the
 * /drive/folders/<id> form, the open?id=<id> form, and a bare ID
 * passed as-is. Returns '' for anything it cannot read.
 * @param {string} link  the Drive link (or bare ID)
 * @returns {string}  the file ID, or ''
 */
function _driveFileIdFromLink(link) {
  if (!link) return '';
  const s = String(link).trim();
  if (!s) return '';
  let m = s.match(/drive\.google\.com\/drive\/folders\/([^\/\?#]+)/);
  if (m) return m[1];
  m = s.match(/drive\.google\.com\/file\/d\/([^\/\?#]+)/);
  if (m) return m[1];
  m = s.match(/[?&]id=([^&#]+)/);
  if (m) return m[1];
  if (/^[A-Za-z0-9_-]{20,}$/.test(s)) return s;
  return '';
}

const TEMPLATE_FOLDER_HEADER = 'Template folder';

/**
 * @function _findTemplateFolderCell
 * @description Finds the "Template folder" option on the Setup
 * sheet by its row-1 HEADER TEXT, never by a hardcoded column,
 * so the option keeps working wherever it sits on Setup. The
 * folder link lives in the cell directly below the header.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} setup  the Setup sheet
 * @returns {number}  the 1-based column of the header, or -1 when absent
 */
function _findTemplateFolderCell(setup) {
  if (!setup) return -1;
  try {
    const headers = setup.getRange(1, 1, 1, setup.getMaxColumns()).getValues()[0];
    for (let i = 0; i < headers.length; i++) {
      if (String(headers[i]).trim() === TEMPLATE_FOLDER_HEADER) return i + 1;
    }
  } catch (_) {}
  return -1;
}

/**
 * @function _getTemplateFolderId
 * @description Reads the Template folder option from Setup and
 * returns the Drive folder ID from the cell below the header,
 * or '' when the option is unset or unreadable. Future code
 * (template saves, a folder-scan seeder) can use this; BH does
 * not change the template generator or Template Links reading.
 * @returns {string}  the folder ID, or ''
 */
function _getTemplateFolderId() {
  try {
    const setup = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SETUP_SHEET_NAME);
    if (!setup) return '';
    const col = _findTemplateFolderCell(setup);
    if (col < 0) return '';
    const link = String(setup.getRange(2, col).getValue() || '').trim();
    if (!link) return '';
    return _driveFileIdFromLink(link);
  } catch (_) {
    return '';
  }
}

/**
 * @function _writeTemplateFolderLink
 * @description Writes the Template folder option on Setup: the
 * header goes one blank spacer column past the sheet's last
 * column when it is not already there (BI: Luke's spacing
 * rule - a blank column between Setup tables; existing Setup
 * data is never overwritten), and the link goes in the cell
 * below it.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} setup  the Setup sheet
 * @param {string}                             link   the normalized folder link
 * @returns {number}  the 1-based column of the option
 */
function _writeTemplateFolderLink(setup, link) {
  let col = _findTemplateFolderCell(setup);
  if (col < 0) {
    col = setup.getLastColumn() + 2;
    setup.getRange(1, col).setValue(TEMPLATE_FOLDER_HEADER);
  }
  setup.getRange(2, col).setValue(link);
  return col;
}

/**
 * @function setTemplateFolder
 * @description Menu: sets the Drive folder where templates should
 * be saved. Opens a paste-link dialogue: paste a Drive folder
 * link or a folder ID, the code checks the folder exists in
 * Drive, then saves the normalized folder link on Setup under
 * "Template folder". ASSIGN ONLY: no template files are moved
 * and Template Links are unchanged. This is NOT a one-time
 * item - it stays in the menu, so the folder can be changed
 * any time. A folder that cannot be opened saves nothing.
 * Run from: CRM > Email actions > Set template folder.
 */
function setTemplateFolder() {
  const ui = SpreadsheetApp.getUi();
  const resp = ui.prompt('Set template folder', 'Paste the Drive folder link (or folder ID) where templates should be saved:', ui.ButtonSet.OK_CANCEL);
  if (resp.getSelectedButton() !== ui.Button.OK) return;
  const input = String(resp.getResponseText() || '').trim();
  if (!input) { ui.alert('No folder link entered - nothing was changed.'); return; }
  const folderId = _driveFileIdFromLink(input);
  if (!folderId) { ui.alert('Could not read a folder ID from that link or ID - nothing was saved. Paste a Drive folder link (https://drive.google.com/drive/folders/<id>) or a folder ID.'); return; }
  let folderName = '';
  try { folderName = DriveApp.getFolderById(folderId).getName(); }
  catch (err) { ui.alert('Could not open that folder in Drive (' + err.message + ') - nothing was saved. Check the link and that you have access to the folder, then try again.'); return; }
  const setup = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SETUP_SHEET_NAME);
  if (!setup) { ui.alert('Setup sheet not found - nothing was saved.'); return; }
  const link = 'https://drive.google.com/drive/folders/' + folderId;
  _writeTemplateFolderLink(setup, link);
  ui.alert('Template folder set to "' + folderName + '".\n\nThe link is saved on Setup under "Template folder" (cell below that header).\n\nAssign only: no template files were moved, and Template Links are unchanged. The folder can be changed any time from Email actions > Set template folder.');
}

/**
 * @function _formatDayDate
 * @description Formats a Date as "Weekday, Month D" (e.g. "Monday,
 * November 2") for the [day/date] template placeholder, without
 * Utilities.formatDate. Pure date math, no service calls.
 * @param {Date} d  the date to format
 * @returns {string}  the formatted date
 */
function _formatDayDate(d) {
  const DAYS = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];
  const MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
  return DAYS[d.getDay()] + ', ' + MONTHS[d.getMonth()] + ' ' + d.getDate();
}

/**
 * @function _emailTemplatePlaceholders
 * @description Placeholder values for email generation, from the
 * current form: [First Name] from the First Name cell (falling
 * back to the first word of Full name), [Business Name] from the
 * Company Name cell, [day/date] as today. Anything missing stays
 * blank here and is reported as unreplaced by the renderer.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} formSheet  the form sheet
 * @returns {Object}  { firstName, businessName, dayDate }
 */
function _emailTemplatePlaceholders(formSheet) {
  function val(field) {
    const cell = _findFormFieldCell(formSheet, field);
    if (!cell) return '';
    return String(formSheet.getRange(cell.row, cell.col).getValue() || '').trim();
  }
  let firstName = val('First Name');
  if (!firstName) firstName = _splitFullName(val('Full name')).first;
  return {
    firstName: firstName,
    businessName: val('Company Name'),
    dayDate: _formatDayDate(new Date())
  };
}

/**
 * @function _renderEmailTemplate
 * @description Replaces every occurrence of [First Name],
 * [Business Name] and [day/date] in template HTML (split/join, so
 * all occurrences go, not just the first). Any other bracketed
 * token left behind is reported as unreplaced - Outlook
 * conditionals ([if mso], [endif]) are not placeholders and are
 * never reported.
 * @param {string} html  the template HTML
 * @param {Object} values  { firstName, businessName, dayDate }
 * @returns {Object}  { html, unreplaced: [] }
 */
function _renderEmailTemplate(html, values) {
  let out = String(html || '');
  out = out.split('[First Name]').join(values.firstName);
  out = out.split('[Business Name]').join(values.businessName);
  out = out.split('[day/date]').join(values.dayDate);
  const found = out.match(/\[[^\]\[]+\]/g) || [];
  const unreplaced = [];
  found.forEach(function (t) {
    const inner = t.slice(1, -1);
    if (/^if\s/i.test(inner) || inner.toLowerCase() === 'endif') return;
    if (unreplaced.indexOf(t) < 0) unreplaced.push(t);
  });
  return { html: out, unreplaced: unreplaced };
}

/**
 * @function _plainTextFromHtml
 * @description Plain-text fallback for a template render, so every
 * send carries multi-part MIME (the Oct 30 compatibility
 * standard): block breaks become newlines, tags are stripped,
 * common entities decoded, blank runs collapsed.
 * @param {string} html  the rendered HTML
 * @returns {string}  plain text
 */
function _plainTextFromHtml(html) {
  let out = String(html || '');
  out = out.replace(/<(br|p|li|tr|h\d)[^>]*>/gi, '\n');
  out = out.replace(/<\/(p|li|tr|h\d|table|div)>/gi, '\n');
  out = out.replace(/<[^>]+>/g, '');
  out = out.replace(/&nbsp;/g, ' ').replace(/&amp;/g, '&').replace(/&mdash;/g, '--').replace(/&quot;/g, '"').replace(/&#39;/g, "'").replace(/&lt;/g, '<').replace(/&gt;/g, '>');
  out = out.replace(/\n{3,}/g, '\n\n').replace(/[ \t]+\n/g, '\n');
  return out.trim();
}

const LAST_EMAIL_DRAFT_PROP = 'LAST_EMAIL_DRAFT_ID';

/**
 * @function generateEmailDraftFromForm
 * @description Menu: generates a Gmail draft from the current form
 * and a template. Template key comes from a prompt (blank = the
 * form's Info to be sent value); the key's Drive link is read
 * from the Setup Template Links table (never hardcoded), the
 * template HTML is rendered with form values, and a draft is
 * created to the form Email address. NOTHING IS SENT - review
 * and send from Gmail, or use Send last generated email.
 * The draft ID is remembered for the send step.
 * Run from: CRM > Email actions > Generate email draft from Dashboard data.
 * BG: after the draft is created, a dialogue asks send now / schedule / keep as draft.
 */
function _findDraftById(draftId) {
  try {
    const drafts = GmailApp.getDrafts();
    for (let i = 0; i < drafts.length; i++) { if (drafts[i].getId() === draftId) return drafts[i]; }
  } catch (_) {}
  return null;
}
function _sendDraftNowById(draftId) {
  const draft = _findDraftById(draftId);
  if (!draft) return { ok: false, to: '', error: 'That draft is gone (sent or deleted in Gmail).' };
  let to = '';
  try { to = draft.getMessage().getTo(); } catch (_) {}
  try { draft.send(); } catch (err) { return { ok: false, to: to, error: err.message }; }
  return { ok: true, to: to, error: '' };
}
function generateEmailDraftFromForm() {
  const ui = SpreadsheetApp.getUi();
  const formSheet = _requireFormSheet(false);
  if (!formSheet) return;
  const infoCell = _findFormFieldCell(formSheet, 'Info to be sent');
  const infoVal = infoCell ? String(formSheet.getRange(infoCell.row, infoCell.col).getValue() || '').trim() : '';
  const resp = ui.prompt('Generate email draft', 'Template key (blank = use the form Info to be sent value' + (infoVal ? ' "' + infoVal + '"' : '') + '):', ui.ButtonSet.OK_CANCEL);
  if (resp.getSelectedButton() !== ui.Button.OK) return;
  const key = String(resp.getResponseText() || '').trim() || infoVal;
  if (!key) { ui.alert('No template key - pick an Info to be sent value on the form, or type a Template Links key.'); return; }
  const link = _getTemplateLinkForKey(key);
  if (link === null) { ui.alert('No Template Links row for "' + key + '" on Setup. Add the key and its Drive link there, then try again.'); return; }
  if (!link) { ui.alert('The Template Links row for "' + key + '" has no Drive link yet. Add the template file link on Setup, then try again.'); return; }
  const fileId = _driveFileIdFromLink(link);
  if (!fileId) { ui.alert('Could not read a Drive file ID from the link for "' + key + '". Check the link on Setup.'); return; }
  let html;
  try { html = DriveApp.getFileById(fileId).getBlob().getDataAsString(); }
  catch (err) { ui.alert('Could not read the template file for "' + key + '": ' + err.message); return; }
  const values = _emailTemplatePlaceholders(formSheet);
  const rendered = _renderEmailTemplate(html, values);
  const emailCell = _findFormFieldCell(formSheet, 'Email');
  const to = emailCell ? String(formSheet.getRange(emailCell.row, emailCell.col).getValue() || '').trim() : '';
  if (!to) { ui.alert('The form has no Email address, so no draft was created. Add the client email, then try again.'); return; }
  let draft;
  try { draft = GmailApp.createDraft(to, key, _plainTextFromHtml(rendered.html), { htmlBody: rendered.html }); }
  catch (err) { ui.alert('Could not create the Gmail draft: ' + err.message); return; }
  try { PropertiesService.getDocumentProperties().setProperty(LAST_EMAIL_DRAFT_PROP, draft.getId()); } catch (_) {}
  let msg = 'Draft created from template "' + key + '".\n\nTo: ' + to + '\nSubject: ' + key + '\nPlaceholders filled: First Name, Business Name, day/date.';
  if (rendered.unreplaced.length > 0) msg += '\n\nStill in the draft - fill by hand before sending: ' + rendered.unreplaced.join(', ') + '.';
  // BG (Nov 2, 2026): Luke replaced 'Send last generated email'
  // with a dialogue right after draft generation: send now,
  // schedule it, or keep the draft. Yes = send now, No =
  // schedule, Cancel = keep the draft in Gmail.
  const choice = ui.alert(msg + '\n\nSend it now, schedule it, or keep it as a draft?\n\nYes = Send now\nNo = Schedule it\nCancel = Keep as draft', ui.ButtonSet.YES_NO_CANCEL);
  if (choice === ui.Button.YES) {
    const sent = _sendDraftNowById(draft.getId());
    if (sent.ok) {
      try { PropertiesService.getDocumentProperties().deleteProperty(LAST_EMAIL_DRAFT_PROP); } catch (_) {}
      ui.alert('Sent to ' + sent.to + '.');
    } else {
      ui.alert('Could not send: ' + sent.error + '\n\nThe draft is kept in Gmail.');
    }
    return;
  }
  if (choice === ui.Button.NO) {
    const when = ui.prompt('Schedule this draft', 'When? Type 12h, 1d, 2d, 3d, or a future date/time (for example 2026-11-03 10:00):', ui.ButtonSet.OK_CANCEL);
    if (when.getSelectedButton() !== ui.Button.OK) { ui.alert('Not scheduled - the draft is kept in Gmail.'); return; }
    const token = String(when.getResponseText() || '').trim();
    let timing;
    try {
      if (token === '12h' || token === '1d' || token === '2d' || token === '3d') timing = _computeSendTime(token, '', new Date());
      else timing = _computeSendTime('custom', token, new Date());
    } catch (timingErr) {
      ui.alert('Not scheduled (' + timingErr.message + ') - the draft is kept in Gmail.');
      return;
    }
    try {
      const q = _ensureEmailQueueSheet();
      q.appendRow([new Date(), timing.sendAt, to, values.firstName, values.businessName, key, draft.getId(), 'Queued', '', '']);
      _ensureEmailQueueTrigger();
      try { PropertiesService.getDocumentProperties().deleteProperty(LAST_EMAIL_DRAFT_PROP); } catch (_) {}
      ui.alert('Scheduled for ' + timing.display + ' to ' + to + ' (subject: ' + key + '). It waits in Gmail until then and sends within 15 minutes of that time, once the scheduled email trigger is installed.');
    } catch (queueErr) {
      ui.alert('Could not queue the draft: ' + queueErr.message + '\n\nThe draft is kept in Gmail.');
    }
    return;
  }
  ui.alert('Draft kept in Gmail - send it from Gmail when ready.');
}

/**
 * @function sendLastGeneratedEmail
 * @description Menu: sends the draft remembered by Generate email
 * draft from form. Shows the To and Subject first and asks -
 * nothing sends without that yes. The remembered draft is
 * forgotten after sending, or when it is gone from Gmail.
 * Run from: CRM > Email actions > Send last generated email.
 */
// BG (Nov 2, 2026): menu item removed; the send-or-schedule dialogue after Generate replaces it.
// Function kept dormant, runnable from the Script Editor only.
function sendLastGeneratedEmail() {
  const ui = SpreadsheetApp.getUi();
  let draftId = '';
  try { draftId = PropertiesService.getDocumentProperties().getProperty(LAST_EMAIL_DRAFT_PROP) || ''; } catch (_) {}
  if (!draftId) { ui.alert('No generated draft remembered. Run Email actions > Generate email draft from form first.'); return; }
  let draft = null;
  try {
    const drafts = GmailApp.getDrafts();
    for (let i = 0; i < drafts.length; i++) { if (drafts[i].getId() === draftId) { draft = drafts[i]; break; } }
  } catch (err) { ui.alert('Could not list Gmail drafts: ' + err.message); return; }
  if (!draft) {
    try { PropertiesService.getDocumentProperties().deleteProperty(LAST_EMAIL_DRAFT_PROP); } catch (_) {}
    ui.alert('That draft is gone (sent or deleted in Gmail). Generate a fresh draft to send.'); return;
  }
  let to = '', subject = '';
  try { const m = draft.getMessage(); to = m.getTo(); subject = m.getSubject(); } catch (_) {}
  const confirm = ui.alert('Send this email?\n\nTo: ' + to + '\nSubject: ' + subject, ui.ButtonSet.YES_NO);
  if (confirm !== ui.Button.YES) { ui.alert('Not sent - the draft is kept in Gmail.'); return; }
  try { draft.send(); } catch (err) { ui.alert('Could not send: ' + err.message); return; }
  try { PropertiesService.getDocumentProperties().deleteProperty(LAST_EMAIL_DRAFT_PROP); } catch (_) {}
  ui.alert('Sent to ' + to + '.');
}


/**
 * @function seedTemplateLinksTable
 * @description BE: menu item removed Nov 2, 2026 for retooling; code kept dormant, runnable from the Script Editor only until a retooled version returns.
 */
function seedTemplateLinksTable() {
  try {
    SpreadsheetApp.getUi().alert(_seedTemplateLinksTable());
  } catch (err) {
    SpreadsheetApp.getUi().alert('Seed failed: ' + err.message);
  }
}


/**
 * @function checkHeaderLocationTable
 * @description Menu entry: checks the Dashboard Header Location table
 * (see _checkHeaderLocationTable) and shows the report.
 */
// BG (Nov 2, 2026): menu item removed per Luke's menu-review decisions; function kept.
function checkHeaderLocationTable() {
  try {
    SpreadsheetApp.getUi().alert(_checkHeaderLocationTable());
  } catch (err) {
    SpreadsheetApp.getUi().alert('Check failed: ' + err.message);
  }
}

/**
 * @function _findFormFieldCell
 * @description Finds a form field's value cell by its live header text.
 * HEADERS TABLE (Oct 29, AM): the Dashboard Header Location table is
 * consulted first, so a hand-placed field is found wherever it sits;
 * the block layout is the fallback when the table is absent or
 * silent on the field. Returns { row, col } (1-based), or null
 * when absent.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet      the form sheet
 * @param {string}                             fieldName  the field's live header text
 * @returns {Object}  { row, col } (1-based), or null when absent
 */
/**
 * @function _findFormHeaderCellByText
 * @description Searches the form grid (rows 1-60, columns 1-12) for
 * a cell holding exactly this header text. Used to resolve
 * Headers-table hint entries (Demo Location cells hold header
 * text, not A1 references). Same scan shape as the Past Notes
 * finder. Returns { row, col } (1-based), or null.
 */
function _findFormHeaderCellByText(sheet, text) {
  try {
    const lastRow = Math.min(sheet.getLastRow(), 60);
    const lastCol = Math.min(sheet.getLastColumn(), 12);
    if (lastRow < 1 || lastCol < 1) return null;
    const vals = sheet.getRange(1, 1, lastRow, lastCol).getValues();
    for (let r = 0; r < vals.length; r++) {
      for (let c = 0; c < vals[r].length; c++) {
        if (String(vals[r][c] || '').trim() === text) return { row: r + 1, col: c + 1 };
      }
    }
  } catch (_) {}
  return null;
}

function _findFormFieldCell(sheet, fieldName) {
  const pos = _findFormFieldPosition(sheet, fieldName);
  if (!pos) return null;
  return { row: pos.valueRow, col: pos.valueCol };
}

/**
 * @function _writeSequencedFields
 * @description Writes sequenced fields (today: the form's Notes) into the
 * target CRM row, first empty slot first. Run AFTER the
 * generic save, with sequenced keys stripped from the generic
 * record, so the two writers never fight over a column.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} formSheet  the form sheet
 * @param {GoogleAppsScript.Spreadsheet.Sheet} crmSheet   the CRM sheet
 * @param {number}                             targetRow  the 1-based CRM row to write into
 * @returns {Array}  [{ field, status, call?, slots? }] where
 *   status is 'written', 'blank', 'duplicate', 'full',
 *   'no-slots', or 'no-cell'. Never overwrites a filled slot.
 */
function _writeSequencedFields(formSheet, crmSheet, targetRow) {
  const results = [];
  const groups = _getSequencedFieldGroups(formSheet.getName());
  if (groups.length === 0 || targetRow <= 0) return results;
  const crmReg = SHEET_REGISTRY['CRM'];
  const crmHeaders = _readHeaderRow(crmSheet, crmReg.headerRow);
  const rowValues = crmSheet.getRange(targetRow, 1, 1, crmSheet.getLastColumn()).getValues()[0];
  const snap = _getFormSnapshot();
  const callTimeCell = _findFormFieldCell(formSheet, ACTION_FORM_CALL_TIME_COL);
  let callTime = null;
  if (callTimeCell) {
    const v = formSheet.getRange(callTimeCell.row, callTimeCell.col).getValue();
    if (v instanceof Date) callTime = v;
  }
  if (!callTime) callTime = new Date();
  groups.forEach(function (group) {
    const cell = _findFormFieldCell(formSheet, group.field);
    if (!cell) { results.push({ field: group.field, status: 'no-cell' }); return; }
    const raw = formSheet.getRange(cell.row, cell.col).getValue();
    const note = (raw === null || raw === undefined) ? '' : String(raw).trim();
    if (!note) { results.push({ field: group.field, status: 'blank' }); return; }
    const noteCols = [];
    crmHeaders.forEach(function (h, i) { if (h === group.crmHeader) noteCols.push(i); });
    const slotCount = Math.min(group.slots.length, noteCols.length);
    if (slotCount === 0) { results.push({ field: group.field, status: 'no-slots' }); return; }
    if (group.slots.length > noteCols.length) {
      Logger.log('[Form] WARNING: FIELD MAP lists ' + group.slots.length + ' slots for ' + group.field + ' but CRM has ' + noteCols.length + ' "' + group.crmHeader + '" columns.');
    }
    let latestFilled = -1;
    let firstEmpty = -1;
    for (let s = 0; s < slotCount; s++) {
      const v = rowValues[noteCols[s]];
      const t = (v === null || v === undefined) ? '' : String(v).trim();
      if (t) latestFilled = s;
      else if (firstEmpty < 0) firstEmpty = s;
    }
    // DUPLICATE GUARD: the snapshot holds the note from the
    // last save/load. Same note, unchanged = a re-save, so
    // stay put and consume no slot. Without a snapshot, fall
    // back to the latest filled slot (same idea, less exact).
    let alreadySaved = false;
    if (snap && snap[group.crmHeader] !== undefined) {
      const s = String(snap[group.crmHeader]).trim();
      alreadySaved = !!s && s === note;
    } else if (!snap && latestFilled >= 0) {
      alreadySaved = String(rowValues[noteCols[latestFilled]]).trim() === note;
    }
    if (alreadySaved) { results.push({ field: group.field, status: 'duplicate', call: latestFilled >= 0 ? latestFilled + 1 : null }); return; }
    if (firstEmpty < 0) { results.push({ field: group.field, status: 'full', slots: slotCount }); return; }
    crmSheet.getRange(targetRow, noteCols[firstEmpty] + 1).setValue(raw);
    const dateHeader = group.slots[firstEmpty].dateHeader;
    if (dateHeader) {
      const dateCol = crmHeaders.indexOf(dateHeader);
      if (dateCol >= 0) crmSheet.getRange(targetRow, dateCol + 1).setValue(callTime);
    }
    results.push({ field: group.field, status: 'written', call: firstEmpty + 1 });
  });
  return results;
}

/**
 * --------------------------------------------------------------
 *  SECTION 10F : CITY/PROVINCE CONCATENATION, NEW STATUS
 *  AUTO-ADVANCE, PREVIOUS NOTES DISPLAY (Luke, Oct 27)
 *
 *  - City + Provionce: when FIELD MAP sends BOTH form fields
 *    to the same CRM field, the save concatenates them
 *    ("City, Province", blanks skipped) instead of the second
 *    overwriting the first, and a load splits the joined value
 *    back into the two cells. Implemented in _readFormRecord
 *    and _writeRecordToForm; the CRM header spelling does not
 *    matter, only that both fields share it.
 *  - New Status auto-advance: one completed call (a Date slot
 *    AND its Notes slot both filled) advances New Status one
 *    stage, on the next CRM load and on save. Mapping: 1 call
 *    -> Initial Contact, 2 -> Info Sent, 3 -> Pricing sent,
 *    4 -> Online account Set, 5 -> First Order. Regular Client
 *    is NEVER automatic - promote it by hand. The advance
 *    never moves backward: a manually higher stage is kept.
 *  - Past notes display: when the form carries a header
 *    reading "Past Notes" or "Previous notes" (Luke adds this field himself),
 *    a CRM load fills the cell beneath it with the client's
 *    past call notes ("Call N (yyyy-MM-dd HH:mm): note", one
 *    per line). The field is display-only: keep it OUT of
 *    FIELD MAP or a save would push it into CRM. Reset clears
 *    it; the next CRM load refills it.
 * --------------------------------------------------------------
 */

/**
 * @function _countCompletedCallsFromValues
 * @description Counts completed calls on one CRM row: sequenced slots
 * (Section 10E) whose Date column AND Notes column are both
 * filled. Reads the row's own cells, not a record dict -
 * duplicate "Notes*" headers collapse in a dict.
 * @param {string[]} headers    the CRM row's header array
 * @param {Object[]} values     the CRM row's values
 * @param {string}   sheetName  the sheet the row came from (for its sequenced groups)
 * @returns {number}  the number of completed calls on the row
 */
function _countCompletedCallsFromValues(headers, values, sheetName) {
  const groups = _getSequencedFieldGroups(sheetName);
  let count = 0;
  groups.forEach(function (group) {
    const noteCols = [];
    headers.forEach(function (h, i) { if (h === group.crmHeader) noteCols.push(i); });
    group.slots.forEach(function (slot, s) {
      if (s >= noteCols.length) return;
      if (!slot.dateHeader) return; // no date column, no date to confirm
      const dateCol = headers.indexOf(slot.dateHeader);
      if (dateCol < 0) return;
      const dateOk = values[dateCol] !== null && values[dateCol] !== undefined && String(values[dateCol]).trim() !== '';
      const noteOk = values[noteCols[s]] !== null && values[noteCols[s]] !== undefined && String(values[noteCols[s]]).trim() !== '';
      if (dateOk && noteOk) count++;
    });
  });
  return count;
}

/**
 * @function _advancedNewStatus
 * @description The New Status a completed-call count earns, or null when
 * the stored stage is already there or ahead. Never returns
 * the last stage: Regular Client is a manual promotion.
 * @param {string} stored          the stored stage value
 * @param {number} completedCalls  the completed-call count
 * @returns {string}  the New Status the call count earns, or null when the stored stage is already there or ahead (never Regular Client)
 */
function _advancedNewStatus(stored, completedCalls) {
  if (completedCalls < 1) return null;
  const storedIdx = NEW_STATUS_OPTIONS.indexOf(String(stored || '').trim());
  const computedIdx = Math.min(completedCalls, NEW_STATUS_OPTIONS.length - 2);
  if (computedIdx > storedIdx) return NEW_STATUS_OPTIONS[computedIdx];
  return null;
}

/**
 * @function _fmtCallDateTime
 * @description Formats a CRM date cell for the Past notes display.
 * Plain Date methods only - no format utilities.
 * @param {Object} v  a CRM date cell value
 * @returns {string}  the date formatted as yyyy-MM-dd HH:mm, or the trimmed value for non-dates, or '' for null/undefined
 */
function _fmtCallDateTime(v) {
  if (v === null || v === undefined) return '';
  if (!(v instanceof Date)) return String(v).trim();
  const p = function (n) { return (n < 10 ? '0' : '') + n; };
  return v.getFullYear() + '-' + p(v.getMonth() + 1) + '-' + p(v.getDate()) + ' ' + p(v.getHours()) + ':' + p(v.getMinutes());
}

/**
 * @function _findPreviousNotesCell
 * @description Finds the Past notes display cell: the cell directly
 * beneath a header reading "Past Notes" or "Previous notes"
 * (any case) - Luke's field is titled "Past Notes".
 * Scans rows 1-60, columns A-J. Returns { row, col } or null.
 * A header on a block header row within columns A-H survives
 * Repair (the 8-column block rows are carried through the
 * clear); a fresh setup stashes the label before the wipe
 * and puts it back at the end (only where its cell came out
 * empty), so it never needs retyping.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet  the form sheet
 * @returns {Object}  { row, col } of the Past notes display cell, or null when no such header exists
 */
function _findPreviousNotesCell(sheet) {
  var _bk = _bkFor(sheet);
  if (_bk && ('prevNotes' in _bk)) return _bk.prevNotes;
  const maxRow = Math.min(sheet.getLastRow(), 60);
  const maxCol = Math.min(sheet.getLastColumn(), 10);
  if (maxRow < 1 || maxCol < 1) return null;
  const vals = sheet.getRange(1, 1, maxRow, maxCol).getValues();
  for (let r = 0; r < vals.length; r++) {
    for (let c = 0; c < vals[r].length; c++) {
      const t = String(vals[r][c]).trim().toLowerCase();
      if (t === 'past notes' || t === 'previous notes') return { row: r + 2, col: c + 1 };
    }
  }
  return null;
}

/**
 * @function _ensureRow
 * @description Grows the sheet when a row does not exist yet (a Previous
 * notes header sitting in the sheet's last row).
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet  the sheet to grow
 * @param {number}                             row    the 1-based row that must exist
 */
function _ensureRow(sheet, row) {
  while (sheet.getMaxRows() < row) {
    sheet.insertRowsAfter(sheet.getMaxRows(), row - sheet.getMaxRows());
  }
}

/**
 * @function _fillPreviousNotes
 * @description Fills the Past notes display cell from one CRM row's
 * call slots, oldest call first. No header, no-op.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} formSheet  the form sheet
 * @param {string[]}                           headers    the CRM row's header array
 * @param {Object[]}                           values     the CRM row's values
 */
function _fillPreviousNotes(formSheet, headers, values) {
  const cell = _findPreviousNotesCell(formSheet);
  if (!cell) return;
  const groups = _getSequencedFieldGroups(formSheet.getName());
  const lines = [];
  groups.forEach(function (group) {
    const noteCols = [];
    headers.forEach(function (h, i) { if (h === group.crmHeader) noteCols.push(i); });
    group.slots.forEach(function (slot, s) {
      if (s >= noteCols.length) return;
      const noteVal = values[noteCols[s]];
      const note = (noteVal === null || noteVal === undefined) ? '' : String(noteVal).trim();
      if (!note) return;
      let line = 'Call ' + (s + 1);
      if (slot.dateHeader) {
        const dateCol = headers.indexOf(slot.dateHeader);
        if (dateCol >= 0) {
          const d = _fmtCallDateTime(values[dateCol]);
          if (d) line += ' (' + d + ')';
        }
      }
      lines.push(line + ': ' + note);
    });
  });
  _ensureRow(formSheet, cell.row);
  formSheet.getRange(cell.row, cell.col).setValue(lines.join('\n')).setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
}

/**
 * @function _stashPastNotesHeader
 * @description Stashes the Past notes header (exact text + position)
 * before a wipe, so setup can put the label back afterwards
 * instead of Luke retyping it. Returns null when the form
 * carries no such header.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet  the form sheet
 * @returns {Object}  { row, col, text } of the stashed header, or null when the form carries none
 */
function _stashPastNotesHeader(sheet) {
  const cell = _findPreviousNotesCell(sheet);
  if (!cell) return null;
  const text = String(sheet.getRange(cell.row - 1, cell.col).getValue()).trim();
  if (!text) return null;
  return { row: cell.row - 1, col: cell.col, text: text };
}

/**
 * @function _restorePastNotesHeader
 * @description Restores a stashed Past notes header after a rebuild, but
 * only when its cell came out empty - a rebuilt block header
 * always wins over the restored label. Bold + centered like
 * the other form headers. The value beneath is NOT restored:
 * it is display-only and the next CRM load refills it.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet  the form sheet
 * @param {Object}                             stash  the stashed header { row, col, text } from _stashPastNotesHeader, or null
 */
function _restorePastNotesHeader(sheet, stash) {
  if (!stash) return;
  try {
    if (String(sheet.getRange(stash.row, stash.col).getValue()).trim() !== '') return;
    sheet.getRange(stash.row, stash.col).setValue(stash.text).setFontWeight('bold').setHorizontalAlignment('center');
  } catch (_) {}
}

/**
 * --------------------------------------------------------------
 *  SECTION 10G : CRM "ROUTING DIRECTION" (Luke, Oct 27)
 *
 *  The CRM sheet carries a "Routing Direction" column (dropdown
 *  from the Setup sheet list, Luke's screenshot Oct 27). The
 *  column is BOTH a status display and a trigger - the Setup
 *  sheet's own notes, coded in respectively:
 *
 *    "Just Arrived"      - DISPLAYED when a row first arrives
 *      in CRM from the Action Dashboard (a form save that
 *      appends a new row). Updates to an existing row do not
 *      touch it.
 *    "Send to Dashboard" - TRIGGER: setting the cell to this
 *      moves that CRM row into the Action Dashboard form
 *      (the silent twin of "Edit CRM client in form").
 *    "Sent to Dashboard" - DISPLAYED after that move.
 *    "Send To CRM Sync"  - TRIGGER: setting the cell to this
 *      runs the existing CRM -> CRM SYNC mirror (the full
 *      mirror - there is no single-row sync function; the
 *      row's data lands in CRM SYNC with everything else).
 *    "Sent 2 Sync"       - DISPLAYED after that sync.
 *
 *  Trigger rules: only a user edit of a Routing Direction cell
 *  on a data row fires (script writes never fire onEdit, so
 *  the display updates below never loop). A dirty form is
 *  never overwritten by a trigger: the cell reverts to its
 *  previous value and the trigger logs, and the menu load
 *  (which offers save-first) is the way through. A failed
 *  trigger leaves the trigger value in place for a retry.
 *  Everything here finds the column by header name, so the
 *  column may sit anywhere on the CRM sheet. When the CRM
 *  sheet has no Routing Direction column, all of this quietly
 *  no-ops.
 * --------------------------------------------------------------
 */

// Exact spellings from Luke's Setup sheet list (Oct 27).
const ROUTING_COL_HEADER = 'Routing Direction';
const ROUTING_JUST_ARRIVED = 'Just Arrived';
const ROUTING_SEND_TO_DASHBOARD = 'Send to Dashboard';
const ROUTING_SENT_TO_DASHBOARD = 'Sent to Dashboard';
const ROUTING_SEND_TO_SYNC = 'Send To CRM Sync';
const ROUTING_SENT_TO_SYNC = 'Sent 2 Sync';

/**
 * @function _setCrmRoutingDirection
 * @description Sets one CRM row's Routing Direction cell, when the column
 * exists. Returns true when written, false when the CRM sheet
 * has no such column (nothing to write to).
 * @param {GoogleAppsScript.Spreadsheet.Sheet} crmSheet  the CRM sheet
 * @param {number}                             rowNum    the 1-based CRM row
 * @param {string}                             value     the Routing Direction value to write
 * @returns {boolean}  true when written, false when the CRM sheet has no such column
 */
/**
 * @function _routingDropdownOptions
 * @description The CRM Routing Direction dropdown options, in table
 * order: the Setup sheet 'Routing Direction' list (Luke's Oct 27
 * screenshot: Just Arrived, Sent 2 Sync, Sent to Dashboard, Send
 * to Dashboard, Send To CRM Sync, each with its note beside it).
 * Falls back to those same spellings when the Setup list is
 * missing or empty, so the dropdown never comes up empty.
 * @returns {string[]}  the routing option labels
 */
function _routingDropdownOptions() {
  return _getSetupListByHeader('Routing Direction', [
    ROUTING_JUST_ARRIVED,
    ROUTING_SENT_TO_SYNC,
    ROUTING_SENT_TO_DASHBOARD,
    ROUTING_SEND_TO_DASHBOARD,
    ROUTING_SEND_TO_SYNC
  ]);
}

function _setCrmRoutingDirection(crmSheet, rowNum, value) {
  const reg = SHEET_REGISTRY['CRM'];
  if (!crmSheet || !reg) return false;
  const headers = _readHeaderRow(crmSheet, reg.headerRow);
  const col = headers.indexOf(ROUTING_COL_HEADER);
  if (col < 0) return false;
  crmSheet.getRange(rowNum, col + 1).setValue(value);
  // DROPDOWN (Oct 29, AJ): the Routing cell carries its picker
  // too, so every row written here (form-save appends, trigger
  // flips) keeps the dropdown without a separate install run.
  // A validation failure never breaks the value write.
  try {
    const rule = SpreadsheetApp.newDataValidation().requireValueInList(_routingDropdownOptions(), true).build();
    crmSheet.getRange(rowNum, col + 1).setDataValidation(rule);
  } catch (_) {}
  return true;
}

/**
 * @function _finishCrmLoadIntoForm
 * @description Shared tail of every CRM -> form load (menu loader and
 * Routing Direction trigger): advance New Status from the
 * row's completed calls, fill Past notes. Returns the
 * advance note for the menu alert ('' when no advance).
 * Callers snapshot AFTER this, so the loaded state is the
 * clean state, not unsaved work.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} formSheet  the form sheet
 * @param {string[]}                           headers    the CRM row's header array
 * @param {Object[]}                           values     the CRM row's values
 * @returns {string}  the advance note for the menu alert ('' when no advance)
 */
function _finishCrmLoadIntoForm(formSheet, headers, values) {
  let advanceNote = '';
  const completed = _countCompletedCallsFromValues(headers, values, formSheet.getName());
  const nsCell = _findFormFieldCell(formSheet, 'New Status');
  if (nsCell) {
    const next = _advancedNewStatus(formSheet.getRange(nsCell.row, nsCell.col).getValue(), completed);
    if (next) {
      formSheet.getRange(nsCell.row, nsCell.col).setValue(next);
      advanceNote = '\n\nNew Status advanced to ' + next + ' (' + completed + ' call(s) logged).';
    }
  }
  _fillPreviousNotes(formSheet, headers, values);
  // NAME SPLIT (Oct 29, AH): legacy rows carry only the full
  // name - split it into First/Last when both are empty.
  _fillFirstLastFromFullName(formSheet, false);
  return advanceNote;
}

/**
 * @function _loadCrmRowIntoFormSilent
 * @description Silent core of "Edit CRM client in form", for the Routing
 * Direction trigger: loads one CRM row into the form with no
 * dialogs (a simple trigger cannot pop them). Returns true on
 * success, false when the form or row is unusable.
 * @param {number} rowNum  the 1-based CRM row to load
 * @returns {boolean}  true on success, false when the form or row is unusable
 */
function _loadCrmRowIntoFormSilent(rowNum) {
  const formSheet = _requireFormSheet(true);
  if (!formSheet) return false;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const crmSheet = ss.getSheetByName('CRM');
  if (!crmSheet) return false;
  const reg = SHEET_REGISTRY['CRM'];
  if (!reg || rowNum <= reg.headerRow || rowNum > crmSheet.getLastRow()) return false;
  // BM (Nov 3, 2026): prime the BK cache for the CRM load too -
  // the Routing 'Send to Dashboard' pick runs this on the simple
  // trigger's 30s clock, and unprimed it could time out before
  // ever reaching the 'Sent to Dashboard' flip.
  var _bkOwned = _bkPrime(formSheet);
  try {
  const headers = _readHeaderRow(crmSheet, reg.headerRow);
  const values = crmSheet.getRange(rowNum, 1, 1, crmSheet.getLastColumn()).getValues()[0];
  const record = {};
  headers.forEach(function (h, i) { if (h) record[h] = values[i]; });
  _clearActionFormValues(formSheet);
  _writeRecordToForm(formSheet, record);
  _finishCrmLoadIntoForm(formSheet, headers, values);
  _refreshFormSnapshot(formSheet);
  _setFormCrmPointer(rowNum);
  _clearFormSourcePointer();
  const numIdx = headers.indexOf('Customer Number');
  if (numIdx >= 0 && Number(values[numIdx]) > 0) _setFormCrmNumber(Number(values[numIdx]));
  } finally { if (_bkOwned) _bkClearCache(); }
  return true;
}

/**
 * @function _handleCrmRoutingDirectionEdit
 * @description Handles one user edit on the CRM sheet for the Routing
 * Direction column (Section 10G). Returns true when the edit
 * was a Routing Direction cell (handled or deliberately
 * refused), false when the edit is none of this feature's
 * business. Never alerts: simple triggers cannot pop dialogs.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet     the CRM sheet
 * @param {number}                             rowNum    the 1-based edited row
 * @param {number}                             colNum    the 1-based edited column
 * @param {Object}                             newValue  the edited cell's new value
 * @param {Object}                             oldValue  the edited cell's previous value
 * @returns {boolean}  true when the edit was a Routing Direction cell (handled or deliberately refused), false otherwise
 */
function _handleCrmRoutingDirectionEdit(sheet, rowNum, colNum, newValue, oldValue) {
  const reg = SHEET_REGISTRY['CRM'];
  if (!reg) return false;
  const headers = _readHeaderRow(sheet, reg.headerRow);
  const rdCol = headers.indexOf(ROUTING_COL_HEADER);
  if (rdCol < 0) return false; // no Routing Direction column yet
  if (colNum !== rdCol + 1) return false;
  if (rowNum <= reg.headerRow) return false;
  let value = newValue;
  if (value === undefined || value === null) {
    try { value = sheet.getRange(rowNum, rdCol + 1).getValue(); } catch (_) { value = ''; }
  }
  value = String(value || '').trim();
  const revert = function () {
    try { sheet.getRange(rowNum, rdCol + 1).setValue(oldValue === undefined ? '' : oldValue); } catch (_) {}
  };
  if (value === ROUTING_SEND_TO_DASHBOARD) {
    // Dirty form? Never overwrite it from a trigger: revert
    // the cell and log, and let the menu load offer save-first.
    const formSheet = _requireFormSheet(true);
    if (formSheet) {
      const cur = _readFormRecord(formSheet);
      const rowValues = sheet.getRange(rowNum, 1, 1, sheet.getLastColumn()).getValues()[0];
      const rowRecord = {};
      headers.forEach(function (h, i) { if (h) rowRecord[h] = rowValues[i]; });
      const sameClient = (cur['Email'] && rowRecord['Email'] && String(cur['Email']).trim().toLowerCase() === String(rowRecord['Email']).trim().toLowerCase()) ||
        (cur['Customer Name *'] && rowRecord['Customer Name *'] && String(cur['Customer Name *']).trim().toLowerCase() === String(rowRecord['Customer Name *']).trim().toLowerCase());
      if (_formIsDirty(formSheet) && !sameClient) {
        Logger.log('[Routing] Send to Dashboard refused - form holds unsaved work for ' + (cur['Customer Name *'] || cur['Email'] || '(unnamed)') + '; use CRM > Edit CRM client in form (it offers to save first). Cell reverted.');
        revert();
        return true;
      }
    }
    if (!_loadCrmRowIntoFormSilent(rowNum)) {
      Logger.log('[Routing] Send to Dashboard failed - form or row unusable. Cell left at the trigger value for a retry.');
      return true;
    }
    _setCrmRoutingDirection(sheet, rowNum, ROUTING_SENT_TO_DASHBOARD);
    Logger.log('[Routing] CRM row ' + rowNum + ' -> Action Dashboard form (Routing Direction now "Sent to Dashboard").');
    return true;
  }
  if (value === ROUTING_SEND_TO_SYNC) {
    _silentSyncCRMtoAllViews();
    _setCrmRoutingDirection(sheet, rowNum, ROUTING_SENT_TO_SYNC);
    Logger.log('[Routing] CRM -> CRM SYNC mirror run (Routing Direction on row ' + rowNum + ' now "Sent 2 Sync").');
    return true;
  }
  return false; // display values, blank, anything else: nothing to do
}

/**
 * @function _getFormCrmPointer
 * @description Remembered CRM row (document properties).
 * The row a form record came from (CRM load) or was saved to.
 * Wrapped in try/catch: properties may be unavailable inside a
 * simple trigger, and then identity search takes over instead.
 * @returns {number}  the remembered CRM row, or -1 when none
 */
function _getFormCrmPointer() {
  try {
    const v = PropertiesService.getDocumentProperties().getProperty(FORM_CRM_ROW_PROP);
    const n = v ? parseInt(v, 10) : NaN;
    return isNaN(n) ? -1 : n;
  } catch (_) {
    return -1;
  }
}
/**
 * @function _setFormCrmPointer
 * @description Remembers the CRM row the form record came from or was saved to.
 * @param {number} row  the CRM row to remember
 */
function _setFormCrmPointer(row) {
  try { PropertiesService.getDocumentProperties().setProperty(FORM_CRM_ROW_PROP, String(row)); } catch (_) {}
}/**
 * @function _getFormCrmNumber
 * @description The remembered customer number (-1 when the form
 * holds no saved client). Companion to _getFormCrmPointer: the
 * row number moves when rows are sorted/inserted/deleted, the
 * number never does.
 * @returns {number}  the remembered customer number, or -1
 */
function _getFormCrmNumber() {
  try {
    const v = PropertiesService.getDocumentProperties().getProperty(FORM_CRM_NUMBER_PROP);
    const n = Number(v);
    return n > 0 ? n : -1;
  } catch (_) { return -1; }
}

/**
 * @function _setFormCrmNumber
 * @description Remembers a customer number for the form's client.
 * @param {number} n  the customer number
 */
function _setFormCrmNumber(n) {
  try { PropertiesService.getDocumentProperties().setProperty(FORM_CRM_NUMBER_PROP, String(n)); } catch (_) {}
}

/**
 * @function _clearFormCrmPointer
 * @description Forgets the remembered CRM row AND its customer
 * number. The pair must never split: a surviving number would
 * hijack the next save's row lookup and overwrite the old client.
 */
function _clearFormCrmPointer() {
  try { PropertiesService.getDocumentProperties().deleteProperty(FORM_CRM_ROW_PROP); } catch (_) {}
  try { PropertiesService.getDocumentProperties().deleteProperty(FORM_CRM_NUMBER_PROP); } catch (_) {}
}

/**
 * BO: remembered lead source for the form's current client.
 * Set at lead load, cleared at CRM save (after stamping),
 * at Reset form, and whenever a CRM row is loaded for editing.
 * Stored as "Sheet name|row" in document properties, the same
 * pattern as the CRM pointer above.
 */
function _getFormSourcePointer() {
  try {
    const v = PropertiesService.getDocumentProperties().getProperty(FORM_SOURCE_PROP);
    if (!v) return null;
    const i = v.lastIndexOf('|');
    if (i < 0) return null;
    const row = parseInt(v.slice(i + 1), 10);
    if (isNaN(row)) return null;
    return { sheet: v.slice(0, i), row: row };
  } catch (_) { return null; }
}
function _setFormSourcePointer(sheetName, row) {
  try { PropertiesService.getDocumentProperties().setProperty(FORM_SOURCE_PROP, sheetName + '|' + String(row)); } catch (_) {}
}
function _clearFormSourcePointer() {
  try { PropertiesService.getDocumentProperties().deleteProperty(FORM_SOURCE_PROP); } catch (_) {}
}
/**
 * BO: stamps the remembered source lead row's CRM Status column
 * with 'already sent to CRM'. Returns a short report string, or
 * '' when there is no source to stamp (CRM-edit reloads, hand-
 * filled forms). Never throws - a stamp failure must not fail
 * the save. Does NOT clear the pointer; the caller clears it
 * only when the form itself is cleared, so a note-dropped save
 * keeps the pointer for its retry.
 */
function _stampSourceCrmStatus() {
  const src = _getFormSourcePointer();
  if (!src) return '';
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(src.sheet);
    if (!sheet) return '';
    const reg = SHEET_REGISTRY[src.sheet];
    if (!reg) return '';
    const headers = _readHeaderRow(sheet, reg.headerRow);
    const col = headers.indexOf(CRM_STATUS_HEADER);
    if (col < 0) return '';
    if (src.row <= reg.headerRow || src.row > sheet.getLastRow()) return '';
    const cell = sheet.getRange(src.row, col + 1);
    if (String(cell.getValue() || '').trim() === CRM_STATUS_SENT) return src.sheet + ' row ' + src.row + ' was already marked';
    cell.setValue(CRM_STATUS_SENT);
    return src.sheet + ' row ' + src.row + ' CRM Status set to \'' + CRM_STATUS_SENT + '\'';
  } catch (err) {
    Logger.log('[Form] CRM Status stamp failed: ' + err.message);
    return '';
  }
}

/**
 * -- Form snapshot (dirty checking) ---------------------------
 * After every load and save, the form's CRM-keyed record is
 * stored as JSON. A later load compares the live form against
 * it: unchanged -> the new record overwrites silently; edited
 * since -> the menu asks first (see _confirmFormDiscardOrSave).
 * No snapshot + content = dirty (a hand-filled form counts as
 * unsaved work). Dates survive the JSON round trip because
 * _normCellValue turns both Date objects and ISO strings into
 * the same 'D<millis>' token before comparing.
 */
const FORM_SNAPSHOT_PROP = 'FORM_SNAPSHOT';

/**
 * @function _refreshFormSnapshot
 * @description Snapshots the form's current record into document properties, for dirty
 * checking.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet  the form sheet
 */
function _refreshFormSnapshot(sheet) {
  try {
    PropertiesService.getDocumentProperties().setProperty(
      FORM_SNAPSHOT_PROP, JSON.stringify(_readFormRecord(sheet)));
  } catch (_) {}
}
/**
 * @function _clearFormSnapshot
 * @description Clears the stored form snapshot.
 */
function _clearFormSnapshot() {
  try { PropertiesService.getDocumentProperties().deleteProperty(FORM_SNAPSHOT_PROP); } catch (_) {}
}
/**
 * @function _getFormSnapshot
 * @description Reads the stored form snapshot (the last clean state).
 * @returns {Object}  the stored form snapshot, or null when none
 */
function _getFormSnapshot() {
  try {
    const v = PropertiesService.getDocumentProperties().getProperty(FORM_SNAPSHOT_PROP);
    return v ? JSON.parse(v) : null;
  } catch (_) {
    return null;
  }
}
/**
 * @function _normCellValue
 * @description Normalizes a cell value into a comparison string: dates as 'D' +
 * milliseconds, booleans as 'TRUE'/'FALSE', strings trimmed, everything
 * else stringified and trimmed.
 * @param {Object} v  a cell value
 * @returns {string}  the normalized comparison string
 */
function _normCellValue(v) {
  if (v === null || v === undefined) return '';
  if (v instanceof Date) return 'D' + v.getTime();
  if (typeof v === 'string') {
    const t = v.trim();
    if (/^\d{4}-\d{2}-\d{2}T/.test(t)) {
      const ms = Date.parse(t);
      if (!isNaN(ms)) return 'D' + ms;
    }
    return t;
  }
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
  return String(v).trim();
}
/**
 * @function _formIsDirty
 * @description True when the form differs from its snapshot, or holds content with no
 * snapshot.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet  the form sheet
 * @returns {boolean}  true when the form holds unsaved changes
 */
function _formIsDirty(sheet) {
  const snap = _getFormSnapshot();
  const current = _readFormRecord(sheet);
  const hasContent = !!(current['Customer Name *'] || current['Email']);
  if (!snap) return hasContent;
  const keys = Object.keys(snap);
  if (keys.length === 0) return hasContent;
  // AR: a fully-emptied form holds nothing to lose, even when the
  // snapshot is stale (the form was hand-cleared instead of saved
  // or menu-cleared). Never block a lead tick on an empty form.
  let anyValue = false;
  Object.keys(current).forEach(function (k) {
    const v = current[k];
    if (v !== '' && v !== null && v !== undefined && v !== false) anyValue = true;
  });
  if (!anyValue) return false;
  for (let i = 0; i < keys.length; i++) {
    if (_normCellValue(current[keys[i]]) !== _normCellValue(snap[keys[i]])) return true;
  }
  return false;
}

/**
 * @function _confirmFormDiscardOrSave
 * @description Menu-path dialog for loading over unsaved form work.
 * Returns 'load' (discard and load), 'save-load' (save the
 * current form to CRM first, then load), or 'cancel'.
 * @param {string} currentName   the name on the unsaved form work
 * @param {string} incomingDesc  a description of the incoming record
 * @returns {string}  'load', 'save-load', or 'cancel'
 */
function _confirmFormDiscardOrSave(currentName, incomingDesc) {
  const ui = SpreadsheetApp.getUi();
  const resp = ui.alert(
    'The form still holds unsaved work for ' + currentName + '.',
    'Loading ' + incomingDesc + ' would discard it.\n\nYes = discard it and load.\nNo = save the current form to CRM first, then load.\nCancel = do nothing.',
    ui.ButtonSet.YES_NO_CANCEL);
  if (resp === ui.Button.YES) return 'load';
  if (resp === ui.Button.NO) return 'save-load';
  return 'cancel';
}

/**
 * @function _getLeadSourceSheets
 * @description Every lead source: any sheet whose routing checkbox points at
 * Action Dashboard. Adding a ROUTE_CONTROL entry is what makes
 * a new sheet a lead source - nothing else needs updating.
 * @returns {Object[]}  the lead sources: [{ name, control }] for sheets whose routing checkbox points at Action Dashboard
 */
function _getLeadSourceSheets() {
  const sources = [];
  Object.keys(ROUTE_CONTROL).forEach(function (name) {
    const control = ROUTE_CONTROL[name];
    if (control.destination === 'Action Dashboard' && control.type === 'checkbox') {
      sources.push({ name: name, control: control });
    }
  });
  return sources;
}

/**
 * @function _loadLeadRowIntoForm
 * @description Loads ONE lead row into the form: clears the form, fills it
 * from the lead (mapped through the CRM vocabulary), cleanses
 * the phone to digits only, forgets any remembered CRM row
 * (this is a fresh client), and unchecks the source box so the
 * lead cannot load twice. Returns { name, source, row }.
 * Silent mode logs instead of alerting (trigger path).
 * @param {string} sourceSheetName  the lead sheet's name
 * @param {number} sourceRow        the 1-based lead row to load
 * @param {Object} [opts]           options; opts.silent logs instead of alerting (trigger path)
 * @returns {Object}  { name, source, row } of the loaded lead, or null when the form is unusable
 */
function _loadLeadRowIntoForm(sourceSheetName, sourceRow, opts) {
  opts = opts || {};
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const formSheet = _requireFormSheet(opts.silent);
  if (!formSheet) return null;
  var _bkOwned = _bkPrime(formSheet);
  try {
  const sourceSheet = ss.getSheetByName(sourceSheetName);
  if (!sourceSheet) throw new Error('Lead sheet not found: ' + sourceSheetName);
  const reg = SHEET_REGISTRY[sourceSheetName];
  if (!reg) throw new Error('No registry entry for lead sheet: ' + sourceSheetName);
  const sourceHeaders = _readHeaderRow(sourceSheet, reg.headerRow);
  const lastCol = sourceSheet.getLastColumn();
  const rawRow = sourceSheet.getRange(sourceRow, 1, 1, lastCol).getValues()[0];
  // BO: never reload a row already stamped as sent to CRM.
  const _boStatusCol = sourceHeaders.indexOf(CRM_STATUS_HEADER);
  if (_boStatusCol >= 0 && String(rawRow[_boStatusCol] || '').trim() === CRM_STATUS_SENT) {
    Logger.log('[Form] Load refused - ' + sourceSheetName + ' row ' + sourceRow + ' is already sent to CRM.');
    return null;
  }
  const master = getMasterSchema();
  const record = _mapRowToMasterRecord(rawRow, sourceHeaders, sourceSheetName, master.map);
  if (Object.keys(record).length === 0) {
    Logger.log('[Form] WARNING: lead from ' + sourceSheetName + ' row ' + sourceRow + ' mapped to nothing - no FIELD MAP entries for that sheet. Run Mapping actions > Refresh FIELD MAP Sheet and fill the blank cells.');
  }
  // PHONE CLEANSE (first transfer only): digits only.
  if (record['Phone*'] !== undefined) record['Phone*'] = _cleansePhone(record['Phone*']);
  _clearActionFormValues(formSheet);
  _writeRecordToForm(formSheet, record);
  // NAME SPLIT (Oct 29, AH): a fresh lead's full name splits
  // into First/Last for templating (first space divides them).
  _fillFirstLastFromFullName(formSheet, true);
  // Fresh-lead defaults (Luke, Oct 27): a new lead starts at the
  // initial stage and in progress, so the form is never blank
  // there. CRM reloads never reset - they restore saved values.
  const nsPos = _findFormFieldCell(formSheet, 'New Status');
  if (nsPos) {
    const nsCell = formSheet.getRange(nsPos.row, nsPos.col);
    // Only when the value is actually in the current list: writing
    // a value the dropdown does not contain would throw.
    if (String(nsCell.getValue()).trim() === '' && _getSetupListByHeader('New Status options', NEW_STATUS_OPTIONS).indexOf('Initial Contact') >= 0) {
      nsCell.setValue('Initial Contact');
    }
  }
  const stPos = _findFormFieldCell(formSheet, 'Status');
  if (stPos) {
    const stCell = formSheet.getRange(stPos.row, stPos.col);
    if (String(stCell.getValue()).trim() === '' && _getSetupListByHeader('Status options', ['-- In Progress --', 'Save to CRM', 'On Hold', 'Dropped']).indexOf('-- In Progress --') >= 0) {
      stCell.setValue('-- In Progress --');
    }
  }
  // ADDRESS SPLIT (AW, Luke Nov 1): on a lead-sheet load, split
  // the below-fold full_address into Street Address, City,
  // Province/State, Postal/Zip - filling only cells that are
  // empty, never overwriting a set value. Runs before the
  // snapshot refresh, so a freshly loaded form is not dirty.
  _fillAddressComponentsFromFullAddress(formSheet);
  _refreshFormSnapshot(formSheet);
  _clearFormCrmPointer();
  // BO: the routing checkbox STAYS checked (green) after a dashboard
  // load - it is the "sent to dashboard" marker. Only remember the
  // source, so the later CRM save can stamp its CRM Status column.
  _setFormSourcePointer(sourceSheetName, sourceRow);
  const name = record['Customer Name *'] || record['Email'] || '';
  Logger.log('[Form] Loaded lead into form from ' + sourceSheetName + ' row ' + sourceRow + ': ' + name);
  var _bkResult = { name: name, source: sourceSheetName, row: sourceRow };
  } finally { if (_bkOwned) _bkClearCache(); }
  return _bkResult;
}

/**
 * @function loadCheckedLeadIntoForm
 * @description Menu: loads the first checked lead found across ALL lead
 * sources (registry order, top row first) into the form.
 * Pass a sheet name to scan only that sheet (used by the
 * Manual Operations > Load checked lead into form).
 * Run again for the next checked lead.
 * @param {string} [sourceFilter]  optional sheet name to scan only that sheet
 */
/**
 * @function _splitFullAddress
 * @description Splits a full address string into street, city,
 * province/state, postal code and country. Canadian postal codes
 * (A1A 1A1, with or without the middle space) and US ZIPs are
 * recognised; a trailing country (Canada, USA, ...) is
 * recognised and returned as country, never assigned to another
 * field. A 5-digit street number is never mistaken for a ZIP:
 * ZIPs are only read from the trailing comma segment. Anything
 * the parser cannot identify comes back blank - it never guesses
 * a value into a field. (BT, Nov 9, 2026: country IS returned
 * now - it fills the Country field when empty. Before BT the
 * Nov 1 spec left Country alone.)
 * @param {string} full  the full address text
 * @returns {Object}  { street, city, province, postal, country }
 */
function _splitFullAddress(full) {
  var out = { street: '', city: '', province: '', postal: '', country: '' };
  var text = String(full || '').trim();
  if (!text) return out;
  function normWord(s) { return s.toLowerCase().replace(/\./g, ''); }
  function cutLast(hay, needle) {
    var i = hay.lastIndexOf(needle);
    return i < 0 ? hay : hay.slice(0, i) + ' ' + hay.slice(i + needle.length);
  }
  // -- Postal code first: Canadian A1A 1A1 (last match wins),
  // else a US ZIP in the trailing segment only.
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
  // -- Split into comma segments, trimmed, empties dropped.
  var segs = text.split(',').map(function (s) { return s.trim(); }).filter(function (s) { return s !== ''; });
  var COUNTRIES = ['canada', 'usa', 'us', 'united states', 'united states of america', 'america', 'mexico', 'united kingdom', 'uk', 'australia', 'new zealand'];
  // -- Trailing country: whole segment, or trailing word.
  while (segs.length > 0) {
    var last = segs[segs.length - 1];
    if (COUNTRIES.indexOf(normWord(last)) >= 0) {
      if (!out.country) out.country = _capitaliseName(last);
      segs.pop(); continue;
    }
    var cWords = last.split(/\s+/);
    if (cWords.length > 1 && COUNTRIES.indexOf(normWord(cWords[cWords.length - 1])) >= 0) {
      if (!out.country) out.country = _capitaliseName(cWords[cWords.length - 1]);
      cWords.pop();
      segs[segs.length - 1] = cWords.join(' ');
      continue;
    }
    break;
  }
  // -- Province / state: full-name suffix (longest first),
  // then a 2-letter abbreviation as the last word, then a
  // lone 2-letter segment.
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
  // -- What is left: street = all but the last segment,
  // city = the last. One segment alone: a leading number or
  // PO Box reads as a street, anything else as a city.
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
 * @function _fillAddressComponentsFromFullAddress
 * @description Fills the form's Street Address, City,
 * Province/State, Postal/Zip and Country cells from the
 * below-fold full_address cell - filling ONLY cells that are empty,
 * never overwriting a set value. 'City & Province' is left
 * alone (it is a separate combined field, not in Luke's
 * Nov 1 spec). Returns what it filled and what it skipped,
 * so the menu wrapper can report and the load hook can
 * stay silent.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet  the form sheet
 * @returns {Object}  { filled: [], skipped: [], reason: '' }
 */
function _fillAddressComponentsFromFullAddress(sheet) {
  var result = { filled: [], skipped: [], reason: '' };
  var fullCell = _findFormFieldCell(sheet, 'full_address');
  if (!fullCell) { result.reason = 'no full_address header on the form'; return result; }
  var full = String(sheet.getRange(fullCell.row, fullCell.col).getValue() || '').trim();
  if (!full) { result.reason = 'full_address is blank'; return result; }
  var parts = _splitFullAddress(full);
  var fields = [
    ['Street Address', parts.street],
    ['City', parts.city],
    ['Province/State', parts.province],
    ['Postal/Zip', parts.postal],
    ['Country', parts.country]
  ];
  fields.forEach(function (f) {
    if (!f[1]) return; // nothing parsed for this component
    var cell = _findFormFieldCell(sheet, f[0]);
    if (!cell) { result.skipped.push(f[0] + ' (no header)'); return; }
    var cur = String(sheet.getRange(cell.row, cell.col).getValue() || '').trim();
    if (cur !== '') { result.skipped.push(f[0] + ' (already set)'); return; }
    sheet.getRange(cell.row, cell.col).setValue(f[1]);
    result.filled.push(f[0]);
  });
  return result;
}

/**
 * @function splitFullAddressIntoComponents
 * @description Menu: splits the current form's full_address into
 * Street Address, City, Province/State, Postal/Zip and Country,
 * filling only empty cells. Same split the lead-load hook runs
 * automatically (AW). Run from: CRM > Manual
 * Operations > Split full address into components.
 */
function splitFullAddressIntoComponents() {
  const formSheet = _requireFormSheet(false);
  if (!formSheet) return;
  const r = _fillAddressComponentsFromFullAddress(formSheet);
  const ui = SpreadsheetApp.getUi();
  if (r.reason) { ui.alert('Full address split: nothing to do - ' + r.reason + '.'); return; }
  const lines = [];
  if (r.filled.length > 0) lines.push('Filled from full_address: ' + r.filled.join(', ') + '.');
  if (r.skipped.length > 0) lines.push('Left alone: ' + r.skipped.join(', ') + '.');
  if (r.filled.length === 0 && r.skipped.length === 0) lines.push('Nothing parsed from the full address - it may already be split, or in a form the splitter does not recognise.');
  ui.alert('Full address split.\n\n' + lines.join('\n') + '\n\nSave the form to keep the split values in CRM.');
}

/**
 * @function recomputeFollowUpDateTime
 * @description Menu: recomputes the form's Follow-up date/time
 * from the current Follow-up pick, exactly as the Follow-up
 * dropdown trigger does (same handler, same rules: a pick
 * computes the date, '-- None --' clears it, 'Custom
 * date/time' and unknown values leave it alone). For a
 * follow-up whose trigger never fired, or a pick changed by
 * hand. Run from: CRM > Manual Operations >
 * Recompute follow-up date/time.
 */
function recomputeFollowUpDateTime() {
  const formSheet = _requireFormSheet(false);
  if (!formSheet) return;
  const ui = SpreadsheetApp.getUi();
  const pos = _findFormFieldPosition(formSheet, FOLLOW_UP_COL);
  if (!pos) { ui.alert('Follow-up header not found on the form - nothing recomputed.'); return; }
  const value = formSheet.getRange(pos.valueRow, pos.valueCol).getValue();
  _handleFormFollowUpEdit(formSheet, pos.valueRow, pos.valueCol, value);
  const dtPos = _findFormFieldPosition(formSheet, FOLLOW_UP_DATETIME_COL);
  const dt = dtPos ? formSheet.getRange(dtPos.valueRow, dtPos.valueCol).getValue() : '';
  ui.alert('Follow-up date/time recomputed from "' + value + '".\n\nFollow-up date/time is now: ' + (dt ? dt : '(blank)') + '.');
}


function loadCheckedLeadIntoForm(sourceFilter) {
  try {
    const formSheet = _requireFormSheet(false);
    if (!formSheet) return;
    if (Object.keys(_getFormFieldToCrmMap(formSheet)).length === 0) {
      SpreadsheetApp.getUi().alert('Cannot load - the FIELD MAP has no entries for Action Dashboard. Run Mapping actions > Refresh FIELD MAP Sheet, fill the blank cells, then load again.');
      return;
    }
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const found = [];
    _getLeadSourceSheets().forEach(function (src) {
      if (sourceFilter && src.name !== sourceFilter) return;
      const sheet = ss.getSheetByName(src.name);
      const reg = SHEET_REGISTRY[src.name];
      if (!sheet || !reg) {
        Logger.log('[Form] Lead source skipped (sheet or registry missing): ' + src.name);
        return;
      }
      const headers = _readHeaderRow(sheet, reg.headerRow);
      let checkCol = headers.indexOf(src.control.controlHeader);
      if (checkCol < 0) checkCol = _findRoutingCheckboxCol(headers);
      if (checkCol < 0) return;
      const rows = _readRawRows(sheet, reg.dataStartRow);
      const _boStatusCol = headers.indexOf(CRM_STATUS_HEADER);
      const _boCurrent = _getFormSourcePointer();
      rows.forEach(function (rawRow, i) {
        const v = rawRow[checkCol];
        if (v === true || v === 'TRUE') {
          const _boRow = reg.dataStartRow + i;
          if (_boStatusCol >= 0 && String(rawRow[_boStatusCol] || '').trim() === CRM_STATUS_SENT) return; // already in CRM
          if (_boCurrent && _boCurrent.sheet === src.name && _boCurrent.row === _boRow) return; // already the current form
          found.push({ source: src.name, row: _boRow });
        }
      });
    });
    if (found.length === 0) {
      SpreadsheetApp.getUi().alert(sourceFilter
        ? 'No checked leads in ' + sourceFilter + '.'
        : 'No checked leads in any lead sheet.');
      return;
    }
    const first = found[0];
    if (_formIsDirty(formSheet)) {
      const cur = _readFormRecord(formSheet);
      const curName = cur['Customer Name *'] || cur['Email'] || '(unnamed)';
      const action = _confirmFormDiscardOrSave(curName, 'the next checked lead (' + first.source + ' row ' + first.row + ')');
      if (action === 'cancel') return;
      if (action === 'save-load' && !saveFormToCRM({ silent: true })) {
        SpreadsheetApp.getUi().alert('Save failed - the new lead was NOT loaded.');
        return;
      }
    }
    const loaded = _loadLeadRowIntoForm(first.source, first.row, { silent: true });
    const rest = found.length - 1;
    SpreadsheetApp.getUi().alert(
      'Loaded into the form: ' + (loaded && loaded.name ? loaded.name : '(no name)') +
      ' (from ' + first.source + ').' +
      (rest > 0 ? '\n\n' + rest + ' more checked lead(s) waiting - run this again for the next one.' : '') +
      '\n\nPhone cleansed to digits only on this first transfer.');
  } catch (err) {
    SpreadsheetApp.getUi().alert('Could not load lead into form: ' + err.message);
  }
}

/**
 * @function loadSelectedCRMRowIntoForm
 * @description Menu: loads the currently selected CRM row back into the form
 * for editing, and remembers the row so the next save updates
 * that same row instead of appending a duplicate.
 */
function loadSelectedCRMRowIntoForm() {
  try {
    const formSheet = _requireFormSheet(false);
    if (!formSheet) return;
    if (Object.keys(_getFormFieldToCrmMap(formSheet)).length === 0) {
      SpreadsheetApp.getUi().alert('Cannot load - the FIELD MAP has no entries for Action Dashboard. Run Mapping actions > Refresh FIELD MAP Sheet, fill the blank cells, then load again.');
      return;
    }
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const crmSheet = ss.getSheetByName('CRM');
    if (!crmSheet) { SpreadsheetApp.getUi().alert('CRM sheet not found.'); return; }
    const active = ss.getActiveRange();
    if (!active || active.getSheet().getName() !== 'CRM') {
      SpreadsheetApp.getUi().alert('Select a row in the CRM sheet first, then run this again.');
      return;
    }
    const reg = SHEET_REGISTRY['CRM'];
    const rowNum = active.getRow();
    if (rowNum <= reg.headerRow) {
      SpreadsheetApp.getUi().alert('Select a client data row in CRM, not the header row.');
      return;
    }
    const headers = _readHeaderRow(crmSheet, reg.headerRow);
    const values = crmSheet.getRange(rowNum, 1, 1, crmSheet.getLastColumn()).getValues()[0];
    const record = {};
    headers.forEach(function (h, i) { if (h) record[h] = values[i]; });
    const name = record['Customer Name *'] || record['Email'] || ('row ' + rowNum);
    if (_formIsDirty(formSheet)) {
      const cur = _readFormRecord(formSheet);
      const curName = cur['Customer Name *'] || cur['Email'] || '(unnamed)';
      const sameClient = (cur['Email'] && record['Email'] && String(cur['Email']).trim().toLowerCase() === String(record['Email']).trim().toLowerCase()) ||
        (cur['Customer Name *'] && record['Customer Name *'] && String(cur['Customer Name *']).trim().toLowerCase() === String(record['Customer Name *']).trim().toLowerCase());
      if (!sameClient) {
        const action = _confirmFormDiscardOrSave(curName, 'CRM row ' + rowNum + ' (' + name + ')');
        if (action === 'cancel') return;
        if (action === 'save-load' && !saveFormToCRM({ silent: true })) {
          SpreadsheetApp.getUi().alert('Save failed - the CRM row was NOT loaded.');
          return;
        }
      }
    }
    _clearActionFormValues(formSheet);
    _writeRecordToForm(formSheet, record);
    // NEW STATUS AUTO-ADVANCE + PREVIOUS NOTES (Sections 10F/10G
    // shared tail): advance New Status from the row's completed
    // calls, fill Past notes. Display only - the next save
    // persists it. Runs before the snapshot, so the loaded
    // state is the clean state, not unsaved work.
    const advanceNote = _finishCrmLoadIntoForm(formSheet, headers, values);
    _refreshFormSnapshot(formSheet);
    _setFormCrmPointer(rowNum);
  _clearFormSourcePointer();
  const numIdx = headers.indexOf('Customer Number');
  if (numIdx >= 0 && Number(values[numIdx]) > 0) _setFormCrmNumber(Number(values[numIdx]));
    SpreadsheetApp.getUi().alert('Loaded into the form for editing: ' + name + ' (CRM row ' + rowNum + ').' + advanceNote + '\n\nSave with CRM > Save form to CRM, or pick "Save to CRM" in the form Status.');
  } catch (err) {
    SpreadsheetApp.getUi().alert('Could not load CRM row into form: ' + err.message);
  }
}

/**
 * @function _findCrmRowByIdentity
 * @description Finds a CRM row for a record: Email match first, then
 * Customer Name match (both trimmed, case-insensitive).
 * Returns the 1-based row number, or -1 when nothing matches.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} crmSheet  the CRM sheet
 * @param {Object}                             reg       the CRM SHEET_REGISTRY entry
 * @param {Object}                             record    the CRM-keyed record to match
 * @returns {number}  the 1-based CRM row number, or -1 when nothing matches
 */
function _findCrmRowByIdentity(crmSheet, reg, record) {
  const headers = _readHeaderRow(crmSheet, reg.headerRow);
  const emailIdx = headers.indexOf('Email');
  const nameIdx = headers.indexOf('Customer Name *');
  if (emailIdx < 0 && nameIdx < 0) return -1;
  const wantEmail = record['Email'] ? String(record['Email']).trim().toLowerCase() : '';
  const wantName = record['Customer Name *'] ? String(record['Customer Name *']).trim().toLowerCase() : '';
  if (!wantEmail && !wantName) return -1;
  const rows = _readRawRows(crmSheet, reg.dataStartRow);
  for (let i = 0; i < rows.length; i++) {
    const row = rows[i];
    if (wantEmail && emailIdx >= 0 && String(row[emailIdx]).trim().toLowerCase() === wantEmail) {
      return reg.dataStartRow + i;
    }
  }
  for (let i = 0; i < rows.length; i++) {
    const row = rows[i];
    if (wantName && nameIdx >= 0 && String(row[nameIdx]).trim().toLowerCase() === wantName) {
      return reg.dataStartRow + i;
    }
  }
  return -1;
}

/**
 * Saves the form into CRM. Updates the SAME row when it can
 * prove which row it is (remembered row, then Email, then
 * Customer Name); otherwise appends a new row. Re-saving the
 * same form therefore updates, never duplicates.
 * Sequenced fields (Section 10E) are written after the generic
 * save, first empty slot first.
 *
 * CRM SYNC is deliberately NOT updated here: Luke's model syncs
 * CRM separately, on his say-so. After a successful save the
 * form clears itself for the next lead; further edits load the
 * row back into the form first. Silent mode (Status trigger)
 * logs instead of alerting.
 */
/**
 * @function _clientDataModel
 * @description Builds the client data model for the form's current client:
 * the canonical JSON shape for backend double-checking. v1
 * logs the CRM-keyed form record exactly as the engine reads
 * it (checkbox values as booleans, dates as Date objects);
 * when the Customer model
 * lands, this builds that object instead and nothing else
 * about the log changes. Slot placement is deliberately NOT
 * previewed here: it is save-time logic (duplicate guard and
 * all-slots-full handling live in _writeSequencedFields), and
 * a preview could disagree with the save.
 * @param {Object} record  the CRM-keyed form record
 * @param {number} crmRow  the remembered CRM row (-1 when the form holds no saved client)
 * @returns {Object}  the client data model: { version, loggedAt, source, crmRow, record }
 */
function _clientDataModel(record, crmRow) {
  return {
    version: SCRIPT_VERSION,
    loggedAt: new Date().toISOString(),
    source: 'Action Dashboard',
    crmRow: (crmRow && crmRow > 0) ? crmRow : null,
    record: record || {}
  };
}

/**
 * @function logClientDataModel
 * @description Logs the current form's client data as pretty JSON to the
 * execution log, for backend double-checking: run it, then in
 * the Apps Script editor open Executions and click the latest
 * run to see exactly what the engine sees before you save.
 * Hidden from the menu (Nov 1, AY) at Luke's call; the function
 * is kept for backend checks.
 */
function logClientDataModel() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const formSheet = ss.getSheetByName('Action Dashboard');
  if (!formSheet) { ui.alert('Action Dashboard sheet not found.'); return; }
  if (!_isActionFormLayout(formSheet)) { ui.alert('Action Dashboard does not look like the Dashboard layout - run Sync Headers table first.'); return; }
  try {
    const record = _readFormRecord(formSheet);
    const model = _clientDataModel(record, _getFormCrmPointer());
    Logger.log(JSON.stringify(model, null, 2));
  } catch (e) {
    ui.alert('Could not build the client data model: ' + e.message);
    return;
  }
  ui.alert('Client data model logged.\n\nIn the Apps Script editor, open Executions and click the latest run to see the JSON (version, time, CRM row, and the full record).');
}

/**
 * @function saveFormToCRM
 * @description Saves the form's current record to CRM: updates the remembered or
 * identity-matched row in place, or appends a new client; writes the call
 * note into its next sequenced slot, advances New Status from completed
 * calls, then clears the form (unless a call note was dropped).
 * @param {Object} [opts]  options; opts.silent logs instead of alerting
 * @returns {boolean}  true when the record was saved, false when nothing was saved
 */
/**
 * @function _capitaliseName
 * @description Capitalises the first letter of each word, leaving
 * the rest of each word exactly as it is - so 'sehajdeep singh'
 * becomes 'Sehajdeep Singh' and 'McDonald' stays 'McDonald'.
 * (Nov 9, 2026, Luke: names always capitalised on import.)
 * @param {string} value  the name text
 * @returns {string}  the capitalised name text
 */
function _capitaliseName(value) {
  return String(value || '').replace(/\S+/g, function (word) {
    return word.charAt(0).toUpperCase() + word.slice(1);
  });
}

/**
 * @function _splitFullName
 * @description Splits a full name at the first space: first name is
 * everything before it, last name everything after (internal
 * spacing collapsed). A single word becomes first name only.
 * BT (Nov 9, 2026): each part is capitalised (first letter of
 * each word).
 * @param {string} full  the full name
 * @returns {Object}  { first, last }
 */
function _splitFullName(full) {
  const t = String(full || '').trim().replace(/\s+/g, ' ');
  if (!t) return { first: '', last: '' };
  const i = t.indexOf(' ');
  if (i < 0) return { first: _capitaliseName(t), last: '' };
  return { first: _capitaliseName(t.slice(0, i)), last: _capitaliseName(t.slice(i + 1)) };
}

/**
 * @function _joinFullName
 * @description Joins first and last name with one space, skipping
 * whichever part is empty (no leading or trailing space).
 * BT (Nov 9, 2026): each part capitalised (first letter of
 * each word).
 * @param {string} first  the first name
 * @param {string} last  the last name
 * @returns {string}  the joined full name
 */
function _joinFullName(first, last) {
  return [_capitaliseName(String(first || '').trim()), _capitaliseName(String(last || '').trim())].filter(function (p) { return p !== ''; }).join(' ');
}

/**
 * @function _fillFirstLastFromFullName
 * @description Fills the form's First/Last cells from its Full name
 * cell. With overwrite, a fresh lead's names replace whatever was
 * there; without it, existing names are never touched (legacy
 * CRM rows that carry only the full name).
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet  the form sheet
 * @param {boolean} overwrite  true to replace existing First/Last values
 */
function _fillFirstLastFromFullName(sheet, overwrite) {
  const fullCell = _findFormFieldCell(sheet, 'Full name');
  const firstCell = _findFormFieldCell(sheet, 'First Name');
  const lastCell = _findFormFieldCell(sheet, 'Last Name');
  if (!fullCell || !firstCell || !lastCell) return;
  if (!overwrite) {
    const firstVal = String(sheet.getRange(firstCell.row, firstCell.col).getValue()).trim();
    const lastVal = String(sheet.getRange(lastCell.row, lastCell.col).getValue()).trim();
    if (firstVal !== '' || lastVal !== '') return;
  }
  const full = String(sheet.getRange(fullCell.row, fullCell.col).getValue()).trim();
  if (!full) return;
  const parts = _splitFullName(full);
  if (overwrite) {
    sheet.getRange(firstCell.row, firstCell.col).setValue(parts.first);
    sheet.getRange(lastCell.row, lastCell.col).setValue(parts.last);
  } else {
    if (parts.first) sheet.getRange(firstCell.row, firstCell.col).setValue(parts.first);
    if (parts.last) sheet.getRange(lastCell.row, lastCell.col).setValue(parts.last);
  }
}

/**
 * @function _ensureNameColumns
 * @description Makes sure the CRM carries First Name and Last Name
 * columns and FIELD MAP carries rows for them (columns found by
 * header text, never by letter). Appends whatever is missing and
 * reports it; silent when everything already exists. Called on
 * every save so the name fields are never dropped for a missing
 * column or mapping row.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} crmSheet  the CRM sheet
 * @param {GoogleAppsScript.Spreadsheet.Sheet} mapSheet  the FIELD MAP sheet, or null
 * @returns {string}  '' when nothing was added, else a note for the save alert
 */
function _ensureNameColumns(crmSheet, mapSheet) {
  const added = [];
  let crmHeaders = crmSheet.getRange(1, 1, 1, Math.max(1, crmSheet.getLastColumn())).getValues()[0].map(function (h) { return String(h).trim(); });
  ['First Name', 'Last Name'].forEach(function (name) {
    if (crmHeaders.indexOf(name) < 0) {
      crmSheet.getRange(1, crmHeaders.length + 1).setValue(name);
      crmHeaders.push(name);
      added.push('CRM column ' + name);
    }
  });
  if (mapSheet) {
    const mapHeaders = mapSheet.getRange(1, 1, 1, Math.max(1, mapSheet.getLastColumn())).getValues()[0].map(function (h) { return String(h).trim(); });
    const crmCol = mapHeaders.indexOf('CRM Field (Master)') + 1;
    const dashCol = mapHeaders.indexOf('Action Dashboard') + 1;
    const syncCol = mapHeaders.indexOf('CRM SYNC') + 1;
    if (crmCol > 0 && dashCol > 0) {
      const existing = {};
      const lastRow = mapSheet.getLastRow();
      if (lastRow >= 2) {
        mapSheet.getRange(2, crmCol, lastRow - 1, 1).getValues().forEach(function (r) { existing[String(r[0]).trim()] = true; });
      }
      ['First Name', 'Last Name'].forEach(function (name) {
        if (!existing[name]) {
          const row = mapSheet.getLastRow() + 1;
          mapSheet.getRange(row, crmCol).setValue(name);
          mapSheet.getRange(row, dashCol).setValue(name);
          if (syncCol > 0) mapSheet.getRange(row, syncCol).setValue(name);
          added.push('FIELD MAP row ' + name);
        }
      });
    }
  }
  if (!added.length) return '';
  return '\nAdded (no typing needed): ' + added.join(', ') + '.';
}

/**
 * @function _ensureIntentColumn
 * @description Makes sure the CRM carries a Lead Intent column and
 * FIELD MAP carries a row for it (columns found by header text,
 * never by letter). Appends whatever is missing and reports it;
 * silent when everything already exists. Called on every save
 * so the intention value is never dropped for a missing column
 * or mapping row.
 *
 * LEAD SOURCE vs INTENTION (Luke, Oct 29 - DECIDED): Lead
 * Source is where the lead came from (the sheet's route label:
 * Meta, a vetted list, a trade show), while Intention is what
 * they plan to use it for (retail, consumer, wholesale). The
 * form already has separate Intent and Lead Source cells; this
 * ensure gives the intention a CRM column to land in. The Meta
 * intention column is what_interests_you_most_about_the_brand?
 * (the same column the Lead Source row used to claim).
 *
 * The Lead Source row must NOT claim a Meta column of its own:
 * the origin comes from the route label, never from a column,
 * and a claim there would win first-wins routing and swallow
 * the intention again. When that row still holds a Meta value
 * the save note says so plainly (clear that cell by hand -
 * code never deletes mapping data on its own).
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} crmSheet  the CRM sheet
 * @param {GoogleAppsScript.Spreadsheet.Sheet} mapSheet  the FIELD MAP sheet, or null
 * @returns {string}  '' when nothing was added and nothing needs
 *   attention, else a note for the save alert
 */
function _ensureIntentColumn(crmSheet, mapSheet) {
  const INTENT_CRM = 'Lead Intent';
  const INTENT_DASH = 'Intent';
  const INTENT_META = 'what_interests_you_most_about_the_brand?';
  const added = [];
  let warn = '';
  let crmHeaders = crmSheet.getRange(1, 1, 1, Math.max(1, crmSheet.getLastColumn())).getValues()[0].map(function (h) { return String(h).trim(); });
  if (crmHeaders.indexOf(INTENT_CRM) < 0) {
    crmSheet.getRange(1, crmHeaders.length + 1).setValue(INTENT_CRM);
    crmHeaders.push(INTENT_CRM);
    added.push('CRM column ' + INTENT_CRM);
  }
  if (mapSheet) {
    const mapHeaders = mapSheet.getRange(1, 1, 1, Math.max(1, mapSheet.getLastColumn())).getValues()[0].map(function (h) { return String(h).trim(); });
    const crmCol = mapHeaders.indexOf('CRM Field (Master)') + 1;
    const metaCol = mapHeaders.indexOf('Meta Leads') + 1;
    const dashCol = mapHeaders.indexOf('Action Dashboard') + 1;
    const syncCol = mapHeaders.indexOf('CRM SYNC') + 1;
    if (crmCol > 0 && dashCol > 0) {
      const existing = {};
      let leadSourceMeta = '';
      const lastRow = mapSheet.getLastRow();
      if (lastRow >= 2) {
        const rows = mapSheet.getRange(2, 1, lastRow - 1, Math.max(1, mapSheet.getLastColumn())).getValues();
        rows.forEach(function (r) {
          const crm = String(r[crmCol - 1] || '').trim();
          if (crm) existing[crm] = true;
          if (crm === 'Lead Source' && metaCol > 0) leadSourceMeta = String(r[metaCol - 1] || '').trim();
        });
      }
      if (!existing[INTENT_CRM]) {
        const row = mapSheet.getLastRow() + 1;
        mapSheet.getRange(row, crmCol).setValue(INTENT_CRM);
        if (metaCol > 0) mapSheet.getRange(row, metaCol).setValue(INTENT_META);
        mapSheet.getRange(row, dashCol).setValue(INTENT_DASH);
        if (syncCol > 0) mapSheet.getRange(row, syncCol).setValue(INTENT_CRM);
        added.push('FIELD MAP row ' + INTENT_CRM);
      }
      if (leadSourceMeta) {
        warn = '\nFIELD MAP attention: the Lead Source row still claims the Meta column \'' + leadSourceMeta + '\' - clear that Meta cell by hand so the intention maps to Lead Intent (the origin comes from the sheet, never from a column).';
      }
    }
  }
  if (!added.length && !warn) return '';
  return (added.length ? '\nAdded (no typing needed): ' + added.join(', ') + '.' : '') + warn;
}

/**
 * @function _ensureMasterColumns
 * @description Makes sure the CRM carries a column for every FIELD
 * MAP master value and CRM SYNC carries a column for every SYNC
 * value (append-only, in FIELD MAP row order, first occurrence).
 * Called on every save so a mapped field is never dropped for a
 * missing column (Demo, Oct 30: the CRM carries only 19 columns
 * while FIELD MAP lists the superset). Silent when everything
 * already exists. The grid memo is reset first, so rows the
 * name/intent ensures just appended are seen too.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} crmSheet   the CRM sheet
 * @param {GoogleAppsScript.Spreadsheet.Sheet} syncSheet  the CRM SYNC sheet, or null
 * @param {GoogleAppsScript.Spreadsheet.Sheet} mapSheet   the FIELD MAP sheet, or null
 * @returns {string}  '' when nothing was added, else a note for the save alert
 */
function _ensureMasterColumns(crmSheet, syncSheet, mapSheet) {
  if (!mapSheet) return '';
  _fieldMapGridCache = null;
  const grid = _readFieldMapGrid();
  if (!grid) return '';
  const added = [];
  const masterVals = [];
  const syncVals = [];
  const seenM = {}, seenS = {};
  grid.rows.forEach(function (row) {
    const m = String(row[grid.masterCol] || '').trim();
    if (m && !seenM[m]) { seenM[m] = true; masterVals.push(m); }
    const syncCol = grid.sheetColMap['CRM SYNC'];
    if (syncCol !== undefined) {
      const s = String(row[syncCol] || '').trim();
      if (s && !seenS[s]) { seenS[s] = true; syncVals.push(s); }
    }
  });
  const ensureCols = function (sheet, vals, label) {
    if (!sheet) return;
    let headers = sheet.getRange(1, 1, 1, Math.max(1, sheet.getLastColumn())).getValues()[0].map(function (h) { return String(h).trim(); });
    vals.forEach(function (name) {
      if (headers.indexOf(name) < 0) {
        sheet.getRange(1, headers.length + 1).setValue(name);
        headers.push(name);
        added.push(label + ' column ' + name);
      }
    });
  };
  ensureCols(crmSheet, masterVals, 'CRM');
  ensureCols(syncSheet, syncVals, 'CRM SYNC');
  if (!added.length) return '';
  return '\nAdded (no typing needed): ' + added.join(', ') + '.';
}

/**
 * @function _ensureWorkflowColumns
 * @description Makes sure the CRM carries columns for the form's
 * workflow fields (New Status, Info to be sent, Follow-up,
 * Follow-up date/time) and FIELD MAP carries rows for them
 * (master + Dashboard + SYNC, same name). Appends whatever is
 * missing and reports it; silent when everything already exists.
 * Called on every save so workflow state is never dropped for a
 * missing column or mapping row (Demo, Oct 30: FIELD MAP names
 * no master for these fields, which would otherwise lose the
 * template choice, the callback, and the New Status advance).
 */
function _ensureWorkflowColumns(crmSheet, mapSheet) {
  if (!mapSheet) return '';
  const FIELDS = [
    { crm: 'New Status', dash: 'New Status' },
    { crm: 'Info to be sent', dash: 'Info to be sent' },
    { crm: 'Follow-up', dash: 'Follow-up' },
    { crm: 'Follow-up date/time', dash: 'Follow-up date/time' },
  ];
  const added = [];
  let crmHeaders = crmSheet.getRange(1, 1, 1, Math.max(1, crmSheet.getLastColumn())).getValues()[0].map(function (h) { return String(h).trim(); });
  FIELDS.forEach(function (f) {
    if (crmHeaders.indexOf(f.crm) < 0) {
      crmSheet.getRange(1, crmHeaders.length + 1).setValue(f.crm);
      crmHeaders.push(f.crm);
      added.push('CRM column ' + f.crm);
    }
  });
  const mapHeaders = mapSheet.getRange(1, 1, 1, Math.max(1, mapSheet.getLastColumn())).getValues()[0].map(function (h) { return String(h).trim(); });
  const crmCol = mapHeaders.indexOf('CRM Field (Master)') + 1;
  const dashCol = mapHeaders.indexOf('Action Dashboard') + 1;
  const syncCol = mapHeaders.indexOf('CRM SYNC') + 1;
  if (crmCol > 0 && dashCol > 0) {
    const existing = {};
    const lastRow = mapSheet.getLastRow();
    if (lastRow >= 2) {
      mapSheet.getRange(2, crmCol, lastRow - 1, 1).getValues().forEach(function (r) { existing[String(r[0]).trim()] = true; });
    }
    FIELDS.forEach(function (f) {
      if (!existing[f.crm]) {
        const row = mapSheet.getLastRow() + 1;
        mapSheet.getRange(row, crmCol).setValue(f.crm);
        mapSheet.getRange(row, dashCol).setValue(f.dash);
        if (syncCol > 0) mapSheet.getRange(row, syncCol).setValue(f.crm);
        added.push('FIELD MAP row ' + f.crm);
      }
    });
  }
  if (!added.length) return '';
  return '\nAdded (no typing needed): ' + added.join(', ') + '.';
}

/**
 * @function _ensureFormFieldMappings
 * @description On save, registers any live form header that has NO
 * FIELD MAP Dashboard row yet: appends a row mapping it to a
 * same-named CRM column and CRM SYNC column (superset: a field
 * on the form is saved, not silently dropped), and announces the
 * additions for the save alert. Runs before _ensureMasterColumns
 * so the new columns are created in the same save. NEVER touches
 * an existing FIELD MAP row: a blank master stays Dashboard-only
 * and a filled master stays exactly as Luke typed it, right or
 * wrong - those are his hand-fix, not code's. Skips the parked
 * Status trigger, the Past Notes display, sequenced Call time /
 * Notes (they have their own mapping), and control columns.
 * (Demo, Oct 30, AP: this is what registers New Status, Info to
 * be sent, Follow-up and Follow-up date/time, which have no
 * FIELD MAP row; the below-fold vetted fields already have rows
 * and need nothing here.)
 * @param {GoogleAppsScript.Spreadsheet.Sheet} formSheet  the form sheet
 * @param {GoogleAppsScript.Spreadsheet.Sheet} mapSheet   the FIELD MAP sheet, or null
 * @returns {string}  '' when nothing was added, else a note for the save alert
 */
function _ensureFormFieldMappings(formSheet, mapSheet) {
  if (!formSheet || !mapSheet) return '';
  _fieldMapGridCache = null;
  const grid = _readFieldMapGrid();
  if (!grid) return '';
  const dashCol = grid.sheetColMap['Action Dashboard'];
  if (dashCol === undefined) return '';
  const have = {};
  grid.rows.forEach(function (row) {
    const f = String(row[dashCol] || '').trim();
    if (f) have[f] = true;
  });
  const SKIP = { 'Status': true, 'Past Notes': true, 'Call time': true, 'Notes': true, 'Future Use': true, 'ADD TO CRM?': true, 'ADD TO ACTIONS?': true };
  const layout = _liveFormLayout(formSheet);
  const added = [];
  layout.blocks.forEach(function (block) {
    block.fields.forEach(function (field) {
      if (!field || SKIP[field] || have[field]) return;
      have[field] = true;
      const syncCol = grid.sheetColMap['CRM SYNC'];
      const width = Math.max(dashCol, grid.masterCol, syncCol === undefined ? 0 : syncCol) + 1;
      const out = [];
      for (let i = 0; i < width; i++) out.push('');
      out[dashCol] = field;
      out[grid.masterCol] = field;
      if (syncCol !== undefined) out[syncCol] = field;
      mapSheet.getRange(mapSheet.getLastRow() + 1, 1, 1, width).setValues([out]);
      added.push(field);
    });
  });
  _fieldMapGridCache = null;
  if (!added.length) return '';
  return '\nRegistered new form fields: ' + added.join(', ') + '.';
}

/**
 * @function _ensureCustomerNumberColumn
 * @description Makes sure CRM (and CRM SYNC, when present) carries a
 * 'Customer Number' column, appended at the end when missing.
 * The column is system-managed, not a form field, so it has no
 * FIELD MAP row: the SYNC mirror matches it by header name, which
 * is why SYNC's first header already reads 'Customer Number'.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} crmSheet   the CRM sheet
 * @param {GoogleAppsScript.Spreadsheet.Sheet} syncSheet  the CRM SYNC sheet, or null
 * @returns {string}  '' when nothing was added, else a note for the save alert
 */
function _ensureCustomerNumberColumn(crmSheet, syncSheet) {
  if (!crmSheet) return '';
  const added = [];
  const ensureOne = function (sheet, label) {
    if (!sheet) return;
    const headers = _readHeaderRow(sheet, 1);
    if (headers.indexOf('Customer Number') < 0) {
      sheet.getRange(1, headers.length + 1).setValue('Customer Number');
      added.push(label + ' column Customer Number');
    }
  };
  ensureOne(crmSheet, 'CRM');
  ensureOne(syncSheet, 'CRM SYNC');
  if (!added.length) return '';
  return '\nAdded (no typing needed): ' + added.join(', ') + '.';
}

/**
 * @function _nextCustomerNumber
 * @description Next free customer number: highest numeric value in
 * the CRM 'Customer Number' column + 1 (1 when the column is empty).
 * @param {GoogleAppsScript.Spreadsheet.Sheet} crmSheet  the CRM sheet
 * @param {Object} crmReg  the CRM SHEET_REGISTRY entry
 * @param {number} numCol  1-based 'Customer Number' column
 * @returns {number}  the next number
 */
function _nextCustomerNumber(crmSheet, crmReg, numCol) {
  const lastRow = crmSheet.getLastRow();
  if (lastRow < crmReg.dataStartRow) return 1;
  const vals = crmSheet.getRange(crmReg.dataStartRow, numCol, lastRow - crmReg.dataStartRow + 1, 1).getValues();
  let max = 0;
  vals.forEach(function (row) {
    const n = Number(row[0]);
    if (n > 0 && Math.floor(n) === n && n > max) max = n;
  });
  return max + 1;
}

/**
 * @function _findCrmRowByCustomerNumber
 * @description Finds a CRM row by its customer number (first match).
 * @param {GoogleAppsScript.Spreadsheet.Sheet} crmSheet  the CRM sheet
 * @param {Object} crmReg  the CRM SHEET_REGISTRY entry
 * @param {number} numCol  1-based 'Customer Number' column
 * @param {number} number  the customer number to find
 * @returns {number}  the row number, or -1 when not found
 */
function _findCrmRowByCustomerNumber(crmSheet, crmReg, numCol, number) {
  const lastRow = crmSheet.getLastRow();
  if (lastRow < crmReg.dataStartRow) return -1;
  const vals = crmSheet.getRange(crmReg.dataStartRow, numCol, lastRow - crmReg.dataStartRow + 1, 1).getValues();
  for (let i = 0; i < vals.length; i++) {
    if (Number(vals[i][0]) === number) return crmReg.dataStartRow + i;
  }
  return -1;
}

function saveFormToCRM(opts) {
  opts = opts || {};
  const silent = !!opts.silent;
  try {
    const formSheet = _requireFormSheet(silent);
    if (!formSheet) return false;
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const crmSheet = ss.getSheetByName('CRM');
    const crmReg = SHEET_REGISTRY['CRM'];
    if (!crmSheet || !crmReg) {
      if (!silent) SpreadsheetApp.getUi().alert('CRM sheet not found.');
      return false;
    }
    // BM (Nov 3, 2026): prime the BK structure cache for the whole
    // save (BK primed only the tick-load path, so saves still paid
    // full-grid reads per lookup). Owned-cache guard matches BK:
    // the inner finally clears only when this call primed.
    var _bmOwned = _bkPrime(formSheet);
    try {
      const ensureNote = _ensureNameColumns(crmSheet, ss.getSheetByName(FIELD_MAP_SHEET)) + _ensureIntentColumn(crmSheet, ss.getSheetByName(FIELD_MAP_SHEET)) + _ensureWorkflowColumns(crmSheet, ss.getSheetByName(FIELD_MAP_SHEET)) + _ensureFormFieldMappings(formSheet, ss.getSheetByName(FIELD_MAP_SHEET)) + _ensureCustomerNumberColumn(crmSheet, ss.getSheetByName('CRM SYNC')) + _ensureMasterColumns(crmSheet, ss.getSheetByName('CRM SYNC'), ss.getSheetByName(FIELD_MAP_SHEET));
      const record = _readFormRecord(formSheet);
      // BT (Nov 9, 2026): names capitalised on save too, so a name
      // typed straight into the form (or a legacy lowercase CRM
      // row loaded for editing) still lands capitalised in CRM.
      ['Customer Name *', 'First Name', 'Last Name'].forEach(function (k) {
        if (record[k]) record[k] = _capitaliseName(String(record[k]).trim());
      });
      // AN: Lead Source rides the route, not a column (AB rule):
      // carry the form's Lead Source cell even when FIELD MAP's
      // Lead Source row names no master (Demo row 40 leaves the
      // master blank). Fill that master cell with 'Lead Source'
      // to make the mapping explicit instead.
      const _lsCell = _findFormFieldCell(formSheet, 'Lead Source');
      if (_lsCell) {
        const _lsVal = String(formSheet.getRange(_lsCell.row, _lsCell.col).getValue() || '').trim();
        if (_lsVal && !record['Lead Source']) record['Lead Source'] = _lsVal;
      }
      // BRAND (Oct 29, AB; refined Oct 29, AC): the form's Brand
      // dropdown choice wins when set; the salesperson's Setup
      // brand fills Brand only when the form leaves it blank.
      // A blank Setup brand leaves Brand untouched.
      const setupBrand = _getSetupBrand();
      if (setupBrand && !record['Brand']) record['Brand'] = setupBrand;
      // NAME JOIN (Oct 29, AH): First + Last are the editable name
      // fields now; Full name (Customer Name *) is their joined
      // display. When First or Last is present, the joined value
      // wins, and the form cell is updated to match.
      if (record['First Name'] || record['Last Name']) {
        const joined = _joinFullName(record['First Name'], record['Last Name']);
        record['Customer Name *'] = joined;
        const fullCell = _findFormFieldCell(formSheet, 'Full name');
        if (fullCell) formSheet.getRange(fullCell.row, fullCell.col).setValue(joined);
      }
      // SEQUENCED FIELDS (Section 10E): a field the FIELD MAP
      // maps to the same CRM header more than once (today: the
      // form's Notes) is written by _writeSequencedFields, never
      // by the generic overlay below - the generic writer can
      // only address one column per header, and would overwrite
      // the first Notes* column on every save. Strip those keys
      // from the generic record now, plus their paired date
      // headers: a Date row mapped from Call time would otherwise
      // leak into the generic record and land the call date in
      // the wrong slot (Oct 28: Date (5th Call)*). Dates are
      // written only by _writeSequencedFields, never by the
      // generic overlay.
      const seqGroups = _getSequencedFieldGroups(formSheet.getName());
      seqGroups.forEach(function (g) {
        delete record[g.crmHeader];
        g.slots.forEach(function (s) { if (s.dateHeader) delete record[s.dateHeader]; });
      });
      // FIELD MAP is the only mapping source now: if it has no
      // Action Dashboard entries at all, nothing can map, and the
      // empty-form message below would mislead. Say so plainly.
      if (Object.keys(_getFormFieldToCrmMap(formSheet)).length === 0) {
        const noMapMsg = 'Cannot save - the FIELD MAP has no entries for Action Dashboard. Run Mapping actions > Refresh FIELD MAP Sheet, fill the blank cells, then save again.';
        if (!silent) SpreadsheetApp.getUi().alert(noMapMsg);
        else Logger.log('[Form] ' + noMapMsg);
        return false;
      }
      const name = record['Customer Name *'] || record['Email'] || '';
      if (!name) {
        if (!silent) SpreadsheetApp.getUi().alert('Nothing to save - the form has no name or email.');
        else Logger.log('[Form] Save skipped - form is empty.');
        return false;
      }
      const crmHeaders = _readHeaderRow(crmSheet, crmReg.headerRow);
      const crmMap = _headersToMap(crmHeaders);
      let targetRow = -1;
      let mode = '';
      // 1. Remembered row, only if it still looks like the same client.
      const pointer = _getFormCrmPointer();
      if (pointer > 0 && pointer >= crmReg.dataStartRow && pointer <= crmSheet.getLastRow()) {
        const prow = crmSheet.getRange(pointer, 1, 1, crmSheet.getLastColumn()).getValues()[0];
        const pEmail = crmMap['Email'] !== undefined ? String(prow[crmMap['Email'] - 1]).trim().toLowerCase() : '';
        const pName = crmMap['Customer Name *'] !== undefined ? String(prow[crmMap['Customer Name *'] - 1]).trim().toLowerCase() : '';
        const fEmail = record['Email'] ? String(record['Email']).trim().toLowerCase() : '';
        const fName = record['Customer Name *'] ? String(record['Customer Name *']).trim().toLowerCase() : '';
        if ((fEmail && pEmail === fEmail) || (fName && pName === fName)) targetRow = pointer;
      }
      // 2. Email, then name, search.
      if (targetRow < 0) targetRow = _findCrmRowByIdentity(crmSheet, crmReg, record);
      // 3. CUSTOMER NUMBER (AQ): the stable reference. When the
      // remembered row and the identity search both miss (the row
      // moved and identifying details changed), the remembered
      // customer number still finds it. Never overrides a row the
      // earlier steps already matched.
      if (targetRow < 0) {
        const rememberedNum = _getFormCrmNumber();
        const numCol0 = crmMap['Customer Number'];
        if (rememberedNum > 0 && numCol0 !== undefined) {
          targetRow = _findCrmRowByCustomerNumber(crmSheet, crmReg, numCol0, rememberedNum);
        }
      }
      if (targetRow > 0) {
        // UPDATE in place: overlay only the form's CRM columns,
        // every other CRM column keeps its existing value.
        const rowValues = crmSheet.getRange(targetRow, 1, 1, crmSheet.getLastColumn()).getValues()[0];
        Object.keys(record).forEach(function (key) {
          if (crmMap[key] !== undefined) rowValues[crmMap[key] - 1] = record[key];
        });
        // CUSTOMER NUMBER (AQ): a row without one (legacy rows)
        // gains the next number when it is next saved.
        if (crmMap['Customer Number'] !== undefined && !rowValues[crmMap['Customer Number'] - 1]) {
          rowValues[crmMap['Customer Number'] - 1] = _nextCustomerNumber(crmSheet, crmReg, crmMap['Customer Number']);
        }
        crmSheet.getRange(targetRow, 1, 1, rowValues.length).setValues([rowValues]);
        mode = 'updated CRM row ' + targetRow;
      } else {
        // APPEND as a new client.
        _appendRecords(crmSheet, crmReg, [record]);
        targetRow = _findCrmRowByIdentity(crmSheet, crmReg, record);
        mode = 'added as a new CRM row' + (targetRow > 0 ? ' ' + targetRow : '');
        // ROUTING DIRECTION (Section 10G): a row's FIRST arrival
        // in CRM from the Action Dashboard displays "Just
        // Arrived". Updates to an existing row never touch it.
        // CUSTOMER NUMBER (AQ): every record gets its number
        // as it goes in.
        if (targetRow > 0 && crmMap['Customer Number'] !== undefined) {
          const curNum = crmSheet.getRange(targetRow, crmMap['Customer Number']).getValue();
          if (!curNum) crmSheet.getRange(targetRow, crmMap['Customer Number']).setValue(_nextCustomerNumber(crmSheet, crmReg, crmMap['Customer Number']));
        }
        if (targetRow > 0) _setCrmRoutingDirection(crmSheet, targetRow, ROUTING_JUST_ARRIVED);
      }
      if (targetRow > 0) {
        _setFormCrmPointer(targetRow);
        if (crmMap['Customer Number'] !== undefined) {
          const savedNum = Number(crmSheet.getRange(targetRow, crmMap['Customer Number']).getValue());
          if (savedNum > 0) { _setFormCrmNumber(savedNum); mode += ' (Customer Number ' + savedNum + ')'; }
        }
      }
      // SEQUENCED FIELDS (Section 10E): now write the call note
      // into its next slot, after the generic save, so nothing
      // in the generic record can clobber it.
      let noteStatus = '';
      let noteDropped = false;
      if (targetRow > 0) {
        _writeSequencedFields(formSheet, crmSheet, targetRow).forEach(function (r) {
          if (r.status === 'written') noteStatus += '\nCall note saved as call ' + r.call + '.';
          else if (r.status === 'full') { noteStatus += '\nCall notes: all ' + r.slots + ' slots are full - the note was NOT saved, and nothing was overwritten.'; noteDropped = true; }
          else if (r.status === 'no-slots') Logger.log('[Form] WARNING: sequenced field ' + r.field + ' has no CRM columns to write to.');
        });
      }
      // NEW STATUS AUTO-ADVANCE (Section 10F): the note just
      // landed, so recount completed calls on the saved row and
      // advance New Status (never backward) when it is behind.
      // Runs before the clear, so the advanced value lands in
      // CRM even though the form is wiped after saving.
      let advanceStatus = '';
      if (targetRow > 0) {
        const postValues = crmSheet.getRange(targetRow, 1, 1, crmSheet.getLastColumn()).getValues()[0];
        const completed = _countCompletedCallsFromValues(crmHeaders, postValues, formSheet.getName());
        const nsCrmKey = _getFormFieldToCrmMap(formSheet)['New Status'];
        const nsCell = _findFormFieldCell(formSheet, 'New Status');
        if (nsCrmKey && nsCell) {
          const nsCol = crmHeaders.indexOf(nsCrmKey);
          const storedVal = nsCol >= 0 ? postValues[nsCol] : '';
          const next = _advancedNewStatus(storedVal, completed);
          if (next) {
            if (nsCol >= 0) crmSheet.getRange(targetRow, nsCol + 1).setValue(next);
            formSheet.getRange(nsCell.row, nsCell.col).setValue(next);
            advanceStatus = '\nNew Status advanced to ' + next + ' (' + completed + ' call(s) logged).';
          }
        }
      }
      // CLEAR AFTER SAVE (Luke, Oct 28): the saved form is done
      // - wipe it clean for the next lead, exactly like Reset
      // form: values emptied, remembered CRM row forgotten,
      // snapshot cleared. The pointer MUST go too, or the next
      // thing typed in and saved would update this row instead
      // of adding a new one; the snapshot MUST go too, or the
      // empty form would read as dirty against the saved record
      // and block the next lead tick. Skipped when a call note
      // was dropped (all slots full): the form keeps the note
      // so it is not lost with nowhere to go. Only on success -
      // a failed save leaves the form untouched for fixing and
      // retrying.
      // BO: stamp the lead row this form came from, before the form
      // is cleared and the source is forgotten. CRM-edit reloads
      // have no source pointer, so they stamp nothing.
      const _boStamp = _stampSourceCrmStatus();
      // BS (Nov 6, 2026): a follow-up date/time on the saved row
      // becomes a Calendar event + a Google Task (guard IDs in the
      // CRM row so a later save or sweep never double-books). Runs
      // before the form is cleared; a reminder failure never fails
      // the save, it is reported in the save message instead.
      const _bsReminders = (targetRow > 0) ? _createFollowUpRemindersForRow(crmSheet, targetRow, record) : '';
      if (!noteDropped) {
        _clearActionFormValues(formSheet);
        _clearFormCrmPointer();
        _clearFormSourcePointer();
        _clearFormSnapshot();
      }
      // BG (Nov 2, 2026): automatic Company Wide mirror (Luke's
      // menu-review decision). After every successful Dashboard
      // save, CRM is mirrored to CRM SYNC, so the manual mirror
      // is only needed after bulk imports or direct CRM edits.
      // A mirror failure never fails the save - it is reported
      // in the save message instead. Routing dropdowns are also
      // re-applied silently, so every new CRM row carries one.
      let syncNote = '';
      try { _applyCrmRoutingDropdowns(); } catch (_) {}
      try {
        const syncSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('CRM SYNC');
        if (syncSheet) {
          const syncCount = pushMasterToView('CRM SYNC');
          syncNote = '\n\nCompany Wide (CRM SYNC) updated automatically - ' + syncCount + ' record(s) mirrored.';
        } else {
          syncNote = '\n\nCompany Wide (CRM SYNC) sheet not found - nothing was mirrored.';
        }
      } catch (syncErr) {
        syncNote = '\n\nCompany Wide sync did not run: ' + syncErr.message + ' - run Manual Operations > Sync to Company Wide to mirror by hand.';
        Logger.log('[Form] Company Wide auto-sync skipped: ' + syncErr.message);
      }
      const msg = 'Saved to CRM: ' + name + ' - ' + mode + '.' + noteStatus + advanceStatus + ensureNote + (noteDropped ? '\n\nForm NOT cleared - the unsaved call note is still in it.' : '\n\nForm cleared for the next lead.') + (_boStamp ? '\n' + _boStamp + '.' : '') + _bsReminders + syncNote;
      if (!silent) SpreadsheetApp.getUi().alert(msg);
      else Logger.log('[Form] ' + msg);
      return true;
    } finally { if (_bmOwned) _bkClearCache(); }
  } catch (err) {
    if (!silent) SpreadsheetApp.getUi().alert('Could not save form to CRM: ' + err.message);
    else Logger.log('[Form] Save ERROR: ' + err.message);
    return false;
  }
}

/**
 * @function clearActionForm
 * @description Menu: clears every value cell on the form (checkboxes ->
 * unchecked, everything else -> blank) and forgets any
 * remembered CRM row. Headers and validations are kept.
 */
function clearActionForm() {
  const formSheet = _requireFormSheet(false);
  if (!formSheet) return;
  _clearActionFormValues(formSheet);
  _clearFormCrmPointer();
  _clearFormSourcePointer();
  _clearFormSnapshot();
  SpreadsheetApp.getUi().alert('Form cleared - headers, dropdowns and checkboxes kept, ready for the next client.');
}

/**
 * @function installFollowUpTrigger
 * @description One-time install for automatic calendar scheduling. Safe to run
 * repeatedly - it will not create a duplicate trigger.
 */
function installFollowUpTrigger() {
  const ui = SpreadsheetApp.getUi();
  const existing = ScriptApp.getProjectTriggers().filter(function (t) {
    return t.getHandlerFunction() === 'onFollowUpEditInstallable';
  });
  if (existing.length > 0) {
    _markOneTimeMenuDone(ONE_TIME_MENU_FLAGS.followUpTrigger);
    ui.alert('Follow-up auto-scheduling is already installed.');
    return;
  }
  ScriptApp.newTrigger('onFollowUpEditInstallable')
    .forSpreadsheet(SpreadsheetApp.getActiveSpreadsheet())
    .onEdit()
    .create();
  _markOneTimeMenuDone(ONE_TIME_MENU_FLAGS.followUpTrigger);
  ui.alert(
    'Follow-up auto-scheduling installed.\n\n' +
    'From now on, picking a Follow-up time on the Action Dashboard ' +
    'creates the calendar event automatically. You may be asked to ' +
    'allow Calendar access the first time it runs - that prompt is ' +
    'expected; it is what lets the sheet write to your calendar.'
  );
}

/**
 * @function setupFollowUpColumns
 * @description Installs the Follow-up dropdowns and formats/hides the helper
 * columns. Safe to run multiple times.
 */
function setupFollowUpColumns(opts) {
  opts = opts || {};
  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Action Dashboard');
  if (!sheet) {
    SpreadsheetApp.getUi().alert('Action Dashboard sheet not found.');
    return;
  }
  const reg     = SHEET_REGISTRY['Action Dashboard'];
  const headers = _readHeaderRow(sheet, reg.headerRow);
  const missing = [];
  const lastRow = Math.max(sheet.getMaxRows(), 200);

  const fuIdx = headers.indexOf(FOLLOW_UP_COL);
  if (fuIdx < 0) {
    missing.push(FOLLOW_UP_COL);
  } else {
    sheet.getRange(reg.dataStartRow, fuIdx + 1, lastRow - reg.dataStartRow + 1, 1)
      .setDataValidation(
        SpreadsheetApp.newDataValidation().requireValueInList(FOLLOW_UP_OPTIONS, true).setAllowInvalid(false).build()
      );
  }

  const dtIdx = headers.indexOf(FOLLOW_UP_DATETIME_COL);
  if (dtIdx < 0) {
    missing.push(FOLLOW_UP_DATETIME_COL);
  } else {
    sheet.getRange(reg.dataStartRow, dtIdx + 1, lastRow - reg.dataStartRow + 1, 1)
      .setNumberFormat('yyyy-MM-dd HH:mm');
  }

  const idIdx = headers.indexOf(FOLLOW_UP_EVENT_ID_COL);
  if (idIdx < 0) {
    missing.push(FOLLOW_UP_EVENT_ID_COL);
  } else {
    try { sheet.hideColumn(sheet.getRange(1, idIdx + 1)); } catch (_) { /* hiding optional */ }
  }

  Logger.log('[Setup] Follow-up columns installed' + (missing.length ? '; missing: ' + missing.join(', ') : ''));
  if (!opts || !opts.silent) { SpreadsheetApp.getUi().alert(
    'Follow-up dropdowns installed.' +
    (missing.length
      ? '\n\nAdd these columns to Action Dashboard first, then re-run:\n' + missing.join('\n')
      : '')
  ); }
}

/**
 * @function arrangeCheckboxColumns
 * @description Pulls the Action Dashboard checkbox columns into one compact
 * block right after the Email column, with narrow widths, so a
 * whole customer row fits on one phone screen without scrolling
 * to the end of the row. Run once from the menu; re-run after
 * adding new checkbox columns to pull them into the block too.
 * Also freezes the header row and centres/wraps checkbox headers.
 * moveColumns() takes a Range plus a destination index in
 * PRE-move coordinates (verified against the Apps Script
 * reference, Oct 27, 2026): a column moved from before its target
 * lands one spot left of the destination, so the destination is
 * adjusted by +1 in that case. The final order is verified and
 * reported in the alert, so you can see at once if it landed right.
 */
function arrangeCheckboxColumns(opts) {
  opts = opts || {};
  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Action Dashboard');
  if (!sheet) {
    SpreadsheetApp.getUi().alert('Action Dashboard sheet not found.');
    return;
  }
  const reg     = SHEET_REGISTRY['Action Dashboard'];
  const fields  = _getSetupListByHeader('Checkbox fields', DEFAULT_CHECKBOX_FIELDS);
  const anchorHeader = 'Email';
  const moved = [];
  const missing = [];
  const errors = [];

  fields.forEach(function (name) {
    try {
      const headers = _readHeaderRow(sheet, reg.headerRow);
      const anchorIdx = headers.indexOf(anchorHeader);
      const fieldIdx  = headers.indexOf(name);
      if (fieldIdx < 0) { missing.push(name); return; }
      if (anchorIdx < 0) { errors.push('Anchor column "' + anchorHeader + '" not found'); return; }
      const targetIdx = anchorIdx + 1 + moved.length; // 0-based desired final position
      if (fieldIdx !== targetIdx) {
        // moveColumns(columnSpec, destinationIndex): the destination
        // is in PRE-move coordinates, and data is shifted right to
        // make room while the source column is removed. So a column
        // moved from BEFORE its target lands one spot left of the
        // destination, and the destination needs +1 in that case.
        // (Verified against the Apps Script reference, Oct 27, 2026:
        // the old two-number call was wrong and threw for every field.)
        const destination = fieldIdx < targetIdx ? targetIdx + 2 : targetIdx + 1;
        sheet.moveColumns(sheet.getRange(1, fieldIdx + 1), destination);
      }
      moved.push(name);
    } catch (err) {
      errors.push(name + ': ' + err.message);
    }
  });

  // Verify the block actually landed in order (checked against the
  // fields that moved, in list order).
  const finalHeaders = _readHeaderRow(sheet, reg.headerRow);
  const finalAnchor = finalHeaders.indexOf(anchorHeader);
  let blockOk = finalAnchor >= 0 && moved.length > 0;
  if (blockOk) {
    moved.forEach(function (name, i) {
      if (finalHeaders[finalAnchor + 1 + i] !== name) blockOk = false;
    });
  }

  // Narrow widths + centred, wrapped headers + frozen header row.
  const headers = _readHeaderRow(sheet, reg.headerRow);
  fields.forEach(function (name) {
    const idx = headers.indexOf(name);
    if (idx < 0) return;
    sheet.setColumnWidth(idx + 1, 120);
    try {
      sheet.getRange(reg.headerRow, idx + 1)
        .setHorizontalAlignment('center')
        .setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
    } catch (_) { /* styling optional */ }
  });
  try { sheet.setFrozenRows(reg.headerRow); } catch (_) { /* freezing optional */ }

  Logger.log('[Layout] Checkbox block arranged: ' + moved.join(', ') +
    (missing.length ? ' | missing: ' + missing.join(', ') : '') +
    (errors.length ? ' | errors: ' + errors.join('; ') : ''));
  if (!opts || !opts.silent) { SpreadsheetApp.getUi().alert(
    'Checkbox columns arranged into a compact block after Email:\n' + moved.join('\n') +
    (missing.length ? '\n\nNot found as columns yet:\n' + missing.join('\n') : '') +
    (errors.length ? '\n\nNotes:\n' + errors.join('\n') : '') +
    (blockOk
      ? '\n\nVerified: checkbox block is in order after Email.'
      : '\n\nCheck the order: the block did not land exactly as planned - drag any stray column into place by hand.')
  ); }
}


/**
 * ============================================================
 *  SECTION 11 : SPREADSHEET MENU
 *
 *  Adds a "CRM" menu to the spreadsheet so all actions
 *  are accessible without opening the Apps Script editor.
 *  onOpen() fires automatically when the spreadsheet is opened.
 * ============================================================
 */

/**
 * @function onOpen
 * @description BH menu (Nov 3, 2026): BG menu plus Email actions > Set template folder (not a one-time item, so it never disappears).
 * Manual Operations at the top (10 items: the daily form items,
 * plus Sync to Company Wide and Schedule Follow-ups to
 * Calendar); Setup actions (4, incl. the follow-up installer);
 * Email actions (Generate draft, Set template folder + two installers); Mapping
 * actions (5, incl. the Routing installer); Headers (Refresh
 * only); Menu help at the bottom. Sync actions and Follow-up
 * actions submenus are gone - both of their items moved.
 * One-time items disappear from the menu after they run
 * (see ONE_TIME_MENU_FLAGS below).
 */
const ONE_TIME_MENU_FLAGS = {
  firstTimeSetup: 'BG_ONE_TIME_FIRST_TIME_SETUP',
  routingDropdowns: 'BG_ONE_TIME_ROUTING_DROPDOWNS',
  followUpTrigger: 'BG_ONE_TIME_FOLLOWUP_TRIGGER',
  emailDialogueTrigger: 'BG_ONE_TIME_EMAIL_DIALOGUE_TRIGGER',
  emailQueueTrigger: 'BG_ONE_TIME_EMAIL_QUEUE_TRIGGER'
};
function _oneTimeMenuDone(key) {
  try { return PropertiesService.getScriptProperties().getProperty(key) === 'true'; } catch (_) { return false; }
}
function _markOneTimeMenuDone(key) {
  try { PropertiesService.getScriptProperties().setProperty(key, 'true'); } catch (_) {}
}
function resetOneTimeMenuFlags() {
  try {
    const props = PropertiesService.getScriptProperties();
    Object.keys(ONE_TIME_MENU_FLAGS).forEach(function (k) { props.deleteProperty(ONE_TIME_MENU_FLAGS[k]); });
    SpreadsheetApp.getUi().alert('One-time menu items restored - reload the sheet to see them again.');
  } catch (err) { Logger.log('[One-time menu] reset skipped: ' + err.message); }
}
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  const hideFirst = _oneTimeMenuDone(ONE_TIME_MENU_FLAGS.firstTimeSetup);
  const hideRouting = _oneTimeMenuDone(ONE_TIME_MENU_FLAGS.routingDropdowns);
  const hideFollowUp = _oneTimeMenuDone(ONE_TIME_MENU_FLAGS.followUpTrigger);
  const hideEmailDlg = _oneTimeMenuDone(ONE_TIME_MENU_FLAGS.emailDialogueTrigger);
  const hideEmailQueue = _oneTimeMenuDone(ONE_TIME_MENU_FLAGS.emailQueueTrigger);

  const manual = ui.createMenu('Manual Operations')
    .addItem('Load checked lead into form', 'loadCheckedLeadIntoForm')
    .addItem('Send selected CRM row to Dashboard', 'loadSelectedCRMRowIntoForm')
    .addItem('Save form to CRM', 'saveFormToCRM')
    .addItem('Reset form', 'clearActionForm')
    .addItem('Split full address into components', 'splitFullAddressIntoComponents')
    .addItem('Recompute follow-up date/time', 'recomputeFollowUpDateTime')
    .addItem('Log call time', 'logCallTime')
    .addItem('Send follow-up email for this lead', 'sendFollowUpEmailFromForm')
    .addItem('Sync to Company Wide', 'syncCRMtoCRMSync')
    .addItem('Schedule CRM follow-ups to Calendar + Tasks', 'scheduleCrmFollowUps');

  const setup = ui.createMenu('Setup actions')
    .addItem('Rebuild Dashboard', 'setupActionDashboardForm')
    .addItem('Sync Headers table', 'repairActionFormLayout')
    .addItem('Adjust Dashboard Formatting', 'openSetupSheet');
  if (!hideFollowUp) setup.addItem('Install Follow-up Auto-Scheduling', 'installFollowUpTrigger');

  const email = ui.createMenu('Email actions')
    .addItem('Generate email draft from Dashboard data', 'generateEmailDraftFromForm')
    .addItem('Set template folder', 'setTemplateFolder');
  if (!hideEmailDlg) email.addItem('Install email dialogue trigger', 'installEmailDialogueTrigger');
  if (!hideEmailQueue) email.addItem('Install scheduled email trigger', 'installEmailQueueTrigger');

  const mapping = ui.createMenu('Mapping actions')
    .addItem('Refresh FIELD MAP from current headers', 'setupFieldMapSheet')
    .addItem('Link all field options across all sheets', 'linkFieldMapToHeaders')
    .addItem('Sync this sheet\'s Headers', 'syncSheetColumns')
    .addItem('Repair FIELD MAP to exact matches', 'repairFieldMapToExactMatches');
  if (!hideRouting) mapping.addItem('Install CRM Routing Direction Dropdowns', 'installCrmRoutingDropdowns');

  const headers = ui.createMenu('Headers')
    .addItem('Refresh Dashboard Header Location table', 'refreshHeaderLocationTable');

  const menu = ui.createMenu(_getMenuName())
    .addSubMenu(manual)
    .addSeparator()
    .addSubMenu(setup)
    .addSubMenu(email)
    .addSubMenu(mapping)
    .addSubMenu(headers)
    .addItem('Open calling sidebar', 'openCallingSidebar')
    .addSeparator()
    .addItem('Menu help (what each item does)', 'showMenuHelp');
  if (!hideFirst) menu.addItem('First-time setup', 'runFirstTimeSetup');
  menu.addToUi();
}


/**
 * @function showMenuHelp
 * @description Opens a sidebar describing every menu item in plain language,
 * so anyone opening the workbook can read what each option does
 * before clicking it. The sidebar stays open beside the sheet.
 * Run from: CRM > Menu help (what each item does).
 */
function showMenuHelp() {
  const sections = [
    ['Manual Operations', [
      ['Load checked lead into form', 'Loads the first ticked lead from any lead sheet into the form (phone cleansed to digits only). Run it again for the next ticked lead. Manual twin of ticking a lead checkbox.'],
      ['Send selected CRM row to Dashboard', 'Loads the CRM row you have selected into the Dashboard, so you can update a client there.'],
      ['Save form to CRM', 'Saves the form into CRM. Updates the same client row when it can prove which row it is, otherwise adds a new row. After a successful save, CRM is mirrored to Company Wide (CRM SYNC) automatically, so the manual mirror is only needed after a bulk import or a direct CRM edit. Call notes are sequenced: the note goes into the first empty call slot with its Date pair, never overwrites a filled slot, and the form note cell always loads empty. After a successful save the form clears itself for the next lead (values emptied, linked row forgotten), unless a call note was dropped because all slots were full. Manual twin of picking Save to CRM in the Status dropdown.'],
      ['Reset form', 'Empties all form values (checkboxes unticked) and forgets the linked CRM row. Headers, borders and dropdowns stay.'],
      ['Split full address into components', 'Splits the form full_address into Street Address, City, Province/State and Postal/Zip, filling only empty cells and never overwriting a set value. Same split runs automatically every time a lead loads from a lead sheet.'],
      ['Recompute follow-up date/time', 'Manual twin of picking a Follow-up time: recomputes the Follow-up date/time from the current Follow-up pick. Use it when a pick trigger never fired, or a pick was changed by hand.'],
      ['Log call time', 'Stamps the current time into the form Call time cell. Same as the Log Time button.'],
      ['Send follow-up email for this lead', 'Opens the follow-up email dialogue for the current form record (same dialogue as picking an Info to be sent value): review details, fix anything missing, pick send now or a later time, verify, then send or schedule.'],
      ['Sync to Company Wide', 'Copies every CRM row into CRM SYNC (the Company Wide mirror). CRM is also mirrored automatically after every Dashboard save, so this manual button is for bulk imports and direct CRM edits.'],
      ['Schedule CRM follow-ups to Calendar + Tasks', 'Creates a 30-minute calendar event (30-minute reminder) AND a Google Task for every CRM row with a follow-up date and no reminder IDs yet.']
    ]],
    ['Setup actions', [
      ['Rebuild Dashboard', 'Rebuilds the Dashboard. First run (no Dashboard Header Location table yet): wipes the whole Action Dashboard sheet and rebuilds the Dashboard fresh - headers, borders, dropdowns, formats - from the Setup sheet tables: Dashboard colors, Status options, Follow-up options, New Status options, Brands, Checkbox fields, Info to be sent, and the Dashboard Header Location table, then seeds that table. Asks first. Once the table names fields, Rebuild Dashboard instead keeps your layout untouched and only applies dropdowns and formats by field name.'],
      ['Sync Headers table', 'Use this after you rearrange the locations of the input fields on the Dashboard. It re-points the Dashboard Header Location table at headers that moved, and checks that every field listed in the CRM Database (the CRM sheet) is present on the Dashboard - uncommonly used fields belong below the fold, meaning the portion of the sheet you must scroll down to see (past the first screen; on the standard layout, header rows after row 21). Nothing on the Dashboard is moved or cleared; the report lists moved headers, missing CRM fields, and the fields sitting below the fold, so you can place any missing field by hand and re-run.'],
      ['Adjust Dashboard Formatting', 'Opens the Setup sheet so you can adjust the Dashboard formatting. Tables involved in the Dashboard format: Dashboard colors (sheet background, Dashboard cells, borders), Status options, Follow-up options (with deferral durations), New Status options, Brands, Checkbox fields, Info to be sent, and the Dashboard Header Location table. The same Setup sheet also holds Your details, Routing Direction and Template Links. Run Rebuild Dashboard afterwards to apply colors, lists and checkbox names to the Dashboard.'],
      ['Install Follow-up Auto-Scheduling', 'Installs the trigger that creates calendar events automatically when you pick a follow-up. Disappears from the menu after it runs (one-time item).']
    ]],
    ['Email actions', [
      ['Generate email draft from Dashboard data', 'Generates a Gmail draft from the current Dashboard record and a template: pick a Template Links key (blank = the Dashboard Info to be sent value), and the template file is read from Drive, its [First Name], [Business Name] and [day/date] placeholders replaced from the form (day/date defaults to today), and a draft created to the form Email address. Nothing is sent at first - after the draft is created, a dialogue asks whether to send it now, schedule it, or keep it as a draft.'],
      ['Set template folder', 'Sets the Drive folder where templates should be saved: paste a Drive folder link or folder ID, the code checks the folder exists, then saves the link on Setup under "Template folder". Assign only: no template files are moved and Template Links are unchanged. This item stays in the menu, so the folder can be changed any time.'],
      ['Install email dialogue trigger', 'Installs the trigger that opens the email dialogue when an Info to be sent value is picked on the Action Dashboard. Safe to run repeatedly - it never creates a duplicate. Disappears from the menu after it runs (one-time item).'],
      ['Install scheduled email trigger', 'Installs the 15-minute trigger that sends queued scheduled emails. Safe to run repeatedly - it never creates a duplicate. Disappears from the menu after it runs (one-time item).']
    ]],
    ['Mapping actions', [
      ['Refresh FIELD MAP from current headers', 'Updates FIELD MAP from the current headers, keeping your edits. On the Demo layout it preserves your existing columns and rows and only adds CRM fields that are missing and fills blank cells with an exact live-header match - nothing is deleted or moved. On the classic layout it rebuilds the table from the CRM headers, seeding exact matches. Blank cells do not transfer. It also links FIELD MAP cells to the live header cells as formulas (one source of truth: the sheet headers).'],
      ['Link all field options across all sheets', 'Turns FIELD MAP values into formulas pointing at the real header cells, so renaming or moving a header follows into the FIELD MAP automatically. Works on the Demo layout too (master column in any position, role row skipped, Email Templates token column left alone). Cells with no matching live header stay as typed values.'],
      ['Sync this sheet\'s Headers', 'Reconciles the sheet you are standing on with FIELD MAP: lists headers on the sheet that have no mapping yet, asks in a dialogue which CRM field each one belongs to (exact match preselected, Add as new CRM field and Skip for now always offered), writes each assignment as a live formula, and converts other typed values in that sheet\'s FIELD MAP column to live formulas. Mapping only: no lead data, no CRM data rows, no sync. Refuses on FIELD MAP itself and on CRM.'],
      ['Repair FIELD MAP to exact matches', 'Repairs the FIELD MAP Action Dashboard column without hand-typing: for each row, when exactly one live form header matches the CRM field name, the cell is set to that header. Intentional non-exact mappings (like Company Name to Salon Name) are left alone. Run Link FIELD MAP to live headers afterwards to convert the repaired cells to formulas.'],
      ['Install CRM Routing Direction Dropdowns', 'Adds the Routing Direction dropdowns to the CRM sheet (used for Send to Dashboard / Send to Sync routing); converts column A from the retired ADD TO CRM? header when needed, fills blank cells with Just Arrived, and re-applies itself after every header relink. New CRM rows saved from the form get the dropdown automatically. Disappears from the menu after it runs (one-time item).']
    ]],
    ['Headers', [
      ['Refresh Dashboard Header Location table', 'Scans every header on the Action Dashboard and writes its current A1 location into the Dashboard Header Location table on Setup: existing rows updated (header-text and #REF! locations replaced), missing fields appended, rows for headers no longer on the form left in place and reported.']
    ]],
    ['First-time setup', [
      ['First-time setup', 'Runs every first-time installer in order, with one summary at the end: Setup sheet, Meta Leads checkboxes, lead-sheet checkboxes for all sources (column A, far left), Action Dashboard dropdowns, Action Dashboard checkboxes, follow-up dropdowns, checkbox columns arranged, Header Location table seeded. Safe to run again: steps that are already done simply report OK and change nothing. After a fully successful run it disappears from the menu (one-time item; run resetOneTimeMenuFlags from the Script Editor to bring it back). This does not build the Dashboard itself: for a brand-new blank workbook, run Setup actions > Rebuild Dashboard first (it asks first), then First-time setup. FIELD MAP comes with the workbook copy and is not rebuilt here.']
    ]]
  ];
  let html = '<div style="font-family:Arial,sans-serif;font-size:13px;line-height:1.45;padding:4px 2px;">' +
    '<h2 style="font-size:16px;margin:0 0 8px;">CRM menu help</h2>' +
    '<p style="margin:0 0 12px;">What each menu item does. Manual Operations sits at the top of the menu; the rest live under their actions groups, with Menu help at the bottom. One-time installers and First-time setup disappear from the menu after they run successfully - run resetOneTimeMenuFlags from the Script Editor to bring them back if you ever need to reinstall. Brand is picked per client from the Setup Brands list, defaulting to your Setup brand, and Lead Source is set automatically from the sheet the lead came from.</p>';
  sections.forEach(function (sec) {
    html += '<h3 style="font-size:14px;margin:14px 0 4px;border-bottom:1px solid #ccc;padding-bottom:2px;">' + sec[0] + '</h3>';
    sec[1].forEach(function (item) {
      html += '<p style="margin:6px 0;"><b>' + item[0] + '</b><br>' + item[1] + '</p>';
    });
  });
  html += '</div>';
  SpreadsheetApp.getUi().showSidebar(
    HtmlService.createHtmlOutput(html).setTitle('CRM menu help'));
}

/**
 * @function syncAllViewsFromCRM
 * @description Syncs CRM data to ALL registered pure view sheets in one shot.
 * Hidden from the menu (Nov 1, AY) at Luke's call; the function
 * is kept. Day-to-day sync is Sync actions > Sync CRM SYNC only
 * (same result while CRM SYNC is the only pure view).
 * NOTE: contributor-view sheets (Action Dashboard) are excluded
 * on purpose, so a bulk sync can never wipe uncommitted ticks.
 */
function syncAllViewsFromCRM() {
  let total = 0;
  const results = [];
  Object.keys(SHEET_REGISTRY).forEach(function (name) {
    if (SHEET_REGISTRY[name].role === 'view') {
      try {
        const count = pushMasterToView(name);
        results.push(name + ': ' + count + ' row(s)');
        total += count;
      } catch (err) {
        results.push(name + ': ERROR - ' + err.message);
      }
    }
  });
  SpreadsheetApp.getUi().alert(
    'Sync complete!\n\n' + results.join('\n') + '\n\nTotal: ' + total + ' row(s) written.'
  );
}

/**
 * @function runFirstTimeSetup
 * @description Single first-time setup: runs every first-time installer in
 * decided order with one summary at the end. Safe to run again.
 * Run from: CRM > First-time setup
 */
function runFirstTimeSetup() {
  const ui = SpreadsheetApp.getUi();
  const steps = [];
  function run(label, fn) {
    try { fn(); steps.push('OK - ' + label); }
    catch (e) { steps.push('FAILED - ' + label + ': ' + e.message); }
  }
  // Decided order (Oct 30, AT): Setup first (everything reads it),
  // then Meta checkboxes, then all-sources checkboxes (so positions
  // end at column A), then dropdowns, checkboxes and follow-ups,
  // then arrange (after installs), then the Header Location seed
  // (after the layout settles). One step failing never aborts the
  // rest; the summary below says which step failed. Safe to run
  // again: finished steps simply report OK and change nothing.
  // Deliberately NOT here: building the form (it wipes values - for
  // a blank workbook run Setup actions > Rebuild Dashboard
  // first) and refreshing FIELD MAP (it refuses on the Demo
  // layout by design; FIELD MAP comes with the workbook copy).
  run('Setup sheet', ensureSetupSheet);
  run('Meta Leads checkboxes', function () { setupMetaLeadsCheckboxes({ silent: true }); });
  run('Lead-sheet checkboxes (all sources)', function () { setupLeadSheetCheckboxes({ silent: true }); });
  run('Action Dashboard dropdowns', function () { setupActionDashboardDropdowns({ silent: true }); });
  run('Action Dashboard checkboxes', function () { setupActionDashboardCheckboxes({ silent: true }); });
  run('Follow-up dropdowns', function () { setupFollowUpColumns({ silent: true }); });
  run('Checkbox columns arranged', function () { arrangeCheckboxColumns({ silent: true }); });
  run('Header Location table seeded', function () { _seedHeaderLocationTable(); });

  const allOk = steps.every(function (s) { return s.indexOf('OK - ') === 0; });
  if (allOk) _markOneTimeMenuDone(ONE_TIME_MENU_FLAGS.firstTimeSetup);
  ui.alert(
    'First-Time Setup Complete!\n\n' +
    steps.join('\n') + '\n\n' +
    'Everything is ready. Use the CRM menu to run transfers and syncs.' +
    (allOk ? '\n\nFirst-time setup will now disappear from the menu (one-time item).' : '\n\nOne or more steps failed, so First-time setup stays in the menu - run it again after fixing the failed step.')
  );
}


/**
 * ============================================================
 *  SECTION 12 : FIELD MAP SHEET  (Live Header Routing Table)
 *
 *  A sheet named "FIELD MAP" acts as the visual + editable
 *  routing table for all cross-sheet field aliases.
 *
 *  Layout:
 *    Row 1  : "CRM Field (Master)" | Sheet1 | Sheet2 | Sheet3 ...
 *    Row 2+ : One row per CRM header.
 *             Each cell = the header name used by THAT sheet for
 *             THIS CRM field.  Blank = not mapped / ignored.
 *
 *  The script reads this sheet at transfer time so you can
 *  redirect any field just by editing a cell - no code needed.
 *
 *  THE ONLY MAPPING SOURCE (Oct 27, 2026): the hardcoded
 *  FIELD_ALIASES are gone. A field maps exactly when its row
 *  in this sheet says so. Run "Refresh FIELD MAP Sheet" after
 *  adding columns: it keeps your edits, adds rows for new CRM
 *  fields and columns for new sheets, seeds cells where the
 *  source header matches the CRM header exactly, and leaves
 *  the rest blank for you to fill. A blank cell means that
 *  field does not transfer - by design, not by accident.
 * ============================================================
 */

const FIELD_MAP_SHEET   = 'FIELD MAP';
const FIELD_MAP_HDR_ROW = 1;
const FIELD_MAP_DATA_ROW = 2;

/**
 * @function _fieldMapSheets
 * @description The sheets that appear as columns in the table: every
 * registered sheet except the CRM master itself, in registry
 * order. New sheets get a column automatically on refresh.
 * @returns {string[]}  the sheets that appear as columns in FIELD MAP, in registry order
 */
function _fieldMapSheets() {
  return Object.keys(SHEET_REGISTRY).filter(function (name) { return name !== 'CRM'; });
}


// -- BUILD / REFRESH THE FIELD MAP SHEET ---------------------

/**
 * -- FIELD MAP HEADER REFERENCES (Luke, Oct 28) ------------
 * One source of truth: the actual headers on the sheets
 * themselves. FIELD MAP cells hold FORMULAS pointing at the
 * real header cells (not typed copies), so renaming or moving
 * a header (cut/paste, drag, insert/delete rows or columns)
 * follows into the FIELD MAP automatically, and every transfer
 * reads live values. A typed value with no matching live header
 * stays a value (mapping to a header that does not exist yet).
 * The Dashboard's FIELD MAP column is its reference list: one
 * cell reference per field, acting as that form's header row,
 * so the code keeps finding fields whose locations change.
 */

/**
 * @function _colLetter
 * @description Column number (1-based) to letters: 1 -> A, 27 -> AA.
 * @param {number} col  the 1-based column number
 * @returns {string}  the column letters (1 -> A, 27 -> AA)
 */
function _colLetter(col) {
  let s = '';
  while (col > 0) {
    const m = (col - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    col = Math.floor((col - 1) / 26);
  }
  return s;
}

/**
 * @function _sheetCellRef
 * @description A sheet-cell reference string for a formula, with the sheet
 * name quoted (single quotes doubled inside it):
 * _sheetCellRef('Action Dashboard', 4, 1) -> 'Action Dashboard'!A4
 * @param {string} sheetName  the sheet's name
 * @param {number} row        the 1-based row
 * @param {number} col        the 1-based column
 * @returns {string}  the formula reference, e.g. 'Action Dashboard'!A4
 */
function _sheetCellRef(sheetName, row, col) {
  return "'" + String(sheetName).replace(/'/g, "''") + "'!" + _colLetter(col) + row;
}

/**
 * @function _findSheetHeaderCell
 * @description Finds a header's live cell on a sheet: { row, col } (1-based)
 * or null. Grid sheets search their header row; the form
 * Dashboard searches its live block headers (any block row, so
 * a header moved within its block is still found).
 * @param {string} sheetName   the sheet's name
 * @param {string} headerText  the header text to find
 * @returns {Object}  { row, col } (1-based) of the header cell, or null when not found
 */
function _findSheetHeaderCell(sheetName, headerText) {
  if (!headerText) return null;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) return null;
  const reg = SHEET_REGISTRY[sheetName];
  if (reg && reg.role === 'contributor-view') {
    const layout = _liveFormLayout(sheet);
    for (let bi = 0; bi < layout.blocks.length; bi++) {
      const block = layout.blocks[bi];
      const idx = block.fields.indexOf(headerText);
      if (idx >= 0) return { row: block.headerRow, col: idx + 1 };
    }
    return null;
  }
  const headerRow = reg ? reg.headerRow : 1;
  const headers = _readHeaderRow(sheet, headerRow);
  for (let i = 0; i < headers.length; i++) {
    if (String(headers[i]).trim() === headerText) return { row: headerRow, col: i + 1 };
  }
  return null;
}

/**
 * @function _layoutGuardMessage
 * @description Builds the safety-stop message shown when Link or
 * Refresh refuses on a non-classic FIELD MAP layout. It names
 * the sheet, the actual master column (letter + header text)
 * and the classic expectation (column A), states plainly that
 * nothing was changed, and notes that typed values still map.
 * The letter and header come from the live grid, never from a
 * hardcoded assumption, so the message stays true on any
 * layout where the guard fires.
 * @param {string} actionName  the menu action that refused
 * @param {string} risk  what running it would have risked
 * @returns {string}  the message to show
 */
function _layoutGuardMessage(actionName, risk) {
  const grid = _readFieldMapGrid();
  const masterLetter = grid ? _colLetter(grid.masterCol + 1) : '?';
  const masterHeader = grid && grid.headers ? grid.headers[grid.masterCol] : 'CRM Field (Master)';
  return 'Nothing was changed \u2014 this is a safety stop, not a problem in your sheet.\n\n' +
    'On the \'' + FIELD_MAP_SHEET + '\' sheet, the master column headed \'' + masterHeader + '\' is in column ' + masterLetter + ', not column A as the classic layout expects. ' +
    '\'' + actionName + '\' in this build only understands the classic layout (master in column A), so it stopped rather than ' + risk + '.\n\n' +
    'Your mappings still read fine, and saves and loads are unaffected \u2014 a typed value in FIELD MAP maps exactly like a formula does; linking only turns typed values into live formulas that follow a header if it is renamed or moved.';
}

/**
 * @function _linkFieldMapToHeaders
 * @description Converts FIELD MAP values into formulas pointing at the real
 * header cells (one source of truth: the sheet headers). The
 * CRM column (col A) points at CRM header cells; every other
 * column points at its sheet's header cells. Blank cells stay
 * blank (unmapped); cells already holding a formula are left
 * alone; values with no matching live header stay values.
 * Returns { linked, already, left, leftExamples }.
 * opts.silent skips the confirmation alert (Refresh calls it
 * silently and folds the counts into its own alert).
 * @param {Object} [opts]  options; opts.silent skips the confirmation alert
 * @returns {Object}  { linked, already, left, leftExamples }
 */
function _resolveSheetTabName(name) {
  try {
    const sheets = SpreadsheetApp.getActiveSpreadsheet().getSheets();
    const lower = String(name).trim().toLowerCase();
    for (let i = 0; i < sheets.length; i++) {
      if (String(sheets[i].getName()).trim().toLowerCase() === lower) return sheets[i].getName();
    }
  } catch (_) {}
  return null;
}
function _linkFieldMapToHeaders(opts) {
  opts = opts || {};
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const fmSheet = ss.getSheetByName(FIELD_MAP_SHEET);
  if (!fmSheet) {
    if (!opts.silent) SpreadsheetApp.getUi().alert('FIELD MAP sheet not found.');
    return { linked: 0, already: 0, left: 0, leftExamples: [] };
  }
  // BG (Nov 2, 2026): Demo-layout retool. The master column is
  // found by header ('CRM Field (Master)'), never assumed to be
  // column A, so this works on the Demo layout and the classic
  // layout alike. The role subtitle row is skipped, and the
  // Email Templates token column is never linked (its values
  // are placeholder tokens, not sheet headers).
  const grid = _readFieldMapGrid();
  if (!grid) return { linked: 0, already: 0, left: 0, leftExamples: [] };
  const lastRow = fmSheet.getLastRow();
  const lastCol = fmSheet.getLastColumn();
  if (lastRow < FIELD_MAP_DATA_ROW || lastCol < 2) return { linked: 0, already: 0, left: 0, leftExamples: [] };
  const sheetCols = [{ col: grid.masterCol + 1, sheetName: 'CRM' }];
  Object.keys(grid.sheetColMap).forEach(function (header) {
    if (header === 'Email Templates') return;
    const tab = _resolveSheetTabName(header);
    if (!tab) return;
    sheetCols.push({ col: grid.sheetColMap[header] + 1, sheetName: tab });
  });
  const nrows = lastRow - FIELD_MAP_DATA_ROW + 1;
  const values = fmSheet.getRange(FIELD_MAP_DATA_ROW, 1, nrows, lastCol).getValues();
  const formulas = fmSheet.getRange(FIELD_MAP_DATA_ROW, 1, nrows, lastCol).getFormulas();
  let linked = 0, already = 0, left = 0;
  const leftExamples = [];
  values.forEach(function (row, r) {
    const crmField = String(row[grid.masterCol] || '').trim();
    if (!crmField) return;
    if (FIELD_MAP_ROLE_LABELS.indexOf(crmField) >= 0) return;
    sheetCols.forEach(function (sc) {
      const v = String(row[sc.col - 1] || '').trim();
      if (!v) return;
      const f = formulas[r][sc.col - 1] || '';
      if (f.charAt(0) === '=') { already++; return; }
      const pos = _findSheetHeaderCell(sc.sheetName, v);
      if (!pos) {
        left++;
        if (leftExamples.length < 5) leftExamples.push(crmField + ' / ' + sc.sheetName + ' ("' + v + '")');
        return;
      }
      fmSheet.getRange(FIELD_MAP_DATA_ROW + r, sc.col).setFormula('=' + _sheetCellRef(sc.sheetName, pos.row, pos.col));
      linked++;
    });
  });
  if (!opts.silent) {
    let msg = 'FIELD MAP linked to live headers!\n' +
      linked + ' cell(s) now point at the real header cells.\n' +
      already + ' already linked.\n' +
      left + ' left as typed values (no matching live header).';
    if (leftExamples.length) msg += '\n\nLeft as values:\n' + leftExamples.join('\n');
    msg += '\n\nOne source of truth is now the sheet headers: rename or move a header (cut/paste, drag, insert/delete) and the FIELD MAP follows. If you move a header by deleting and retyping it elsewhere, clear that FIELD MAP cell, type the header name, and run this again.';
    SpreadsheetApp.getUi().alert(msg);
  }
  return { linked: linked, already: already, left: left, leftExamples: leftExamples };
}


/**
 * @function linkFieldMapToHeaders
 * @description Menu wrapper for _linkFieldMapToHeaders (with its alert).
 */
/**
 * @function _normHeaderForMatch
 * @description Normalizes a header for exact-match comparison: lowercase,
 * alphanumeric only. 'City & Province' and 'City/Province' both become
 * 'cityprovince', so a renamed header still matches its CRM field.
 * @param {string} h  the header text
 * @returns {string}  the normalized header
 */
function _normHeaderForMatch(h) {
  return String(h || '').toLowerCase().replace(/[^a-z0-9]/g, '');
}

/**
 * @function _preferredDashboardHeader
 * @description For one FIELD MAP row, the Dashboard header to write, or
 * null to leave the row alone: when exactly one live form header
 * normalizes to the CRM field name and it is not already the row's
 * Dashboard value, that header wins (fixes stale renames like
 * 'Provionce' and wrong-row mappings like 'Intent' on Lead Source).
 * Ambiguous (several headers normalize the same) or unmatched rows
 * are left alone and reported, never guessed.
 * @param {string} crmField  the CRM field name (FIELD MAP column A)
 * @param {string} current  the row's current Dashboard value
 * @param {string[]} liveHeaders  distinct live form headers
 * @returns {string|null}  the header to write, or null to keep current
 */
function _preferredDashboardHeader(crmField, current, liveHeaders) {
  var want = _normHeaderForMatch(crmField);
  if (!want) return null;
  var matches = liveHeaders.filter(function (h) { return _normHeaderForMatch(h) === want; });
  if (matches.length !== 1) return null;
  return matches[0] === current ? null : matches[0];
}

/**
 * @function repairFieldMapToExactMatches
 * @description Repairs FIELD MAP's Action Dashboard column without any
 * hand-typing: for each row, when exactly one live form header
 * normalizes to the CRM field name and the row does not already
 * carry it, the cell is set to that header. Intentional non-exact
 * mappings (Company Name -> Salon Name), ambiguous rows, and rows
 * with no matching header are left untouched. Run Link FIELD MAP
 * to live headers afterwards to convert the repaired cells to
 * formulas. Dashboard column only; Meta Leads and CRM SYNC
 * columns are never touched.
 */
function repairFieldMapToExactMatches() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var formSheet = ss.getSheetByName('Action Dashboard');
  var mapSheet = ss.getSheetByName(FIELD_MAP_SHEET);
  if (!formSheet || !mapSheet) { ui.alert('Action Dashboard or FIELD MAP sheet not found.'); return; }
  var layout = _liveFormLayout(formSheet);
  var liveHeaders = [];
  layout.blocks.forEach(function (block) {
    block.fields.forEach(function (f) {
      if (f && liveHeaders.indexOf(f) < 0) liveHeaders.push(f);
    });
  });
  var lastRow = mapSheet.getLastRow();
  var lastCol = mapSheet.getLastColumn();
  if (lastRow < 2 || lastCol < 1) { ui.alert('FIELD MAP is empty.'); return; }
  var headerRow = mapSheet.getRange(1, 1, 1, lastCol).getValues()[0];
  var crmCol = -1, dashCol = -1;
  for (var c = 0; c < headerRow.length; c++) {
    var h = String(headerRow[c]).trim();
    if (h === 'CRM Field (Master)') crmCol = c + 1;
    if (h === 'Action Dashboard') dashCol = c + 1;
  }
  if (crmCol < 0 || dashCol < 0) { ui.alert('FIELD MAP columns not found (need "CRM Field (Master)" and "Action Dashboard" headers).'); return; }
  var rows = mapSheet.getRange(2, 1, lastRow - 1, lastCol).getValues();
  var changes = [], left = [], examined = 0;
  rows.forEach(function (row, i) {
    var crm = String(row[crmCol - 1] || '').trim();
    if (!crm) return;
    if (FIELD_MAP_ROLE_LABELS.indexOf(crm) >= 0) return; // AN: skip the FIELD MAP subtitle row (Demo layout)
    examined++;
    var current = String(row[dashCol - 1] || '').trim();
    var next = _preferredDashboardHeader(crm, current, liveHeaders);
    if (next) {
      mapSheet.getRange(2 + i, dashCol).setValue(next);
      changes.push(crm + ": '" + current + "' -> '" + next + "'");
    } else if (current === '') {
      left.push(crm + ' (blank, no unique match)');
    }
  });
  ui.alert('FIELD MAP repaired to exact header matches:\n\n' +
    (changes.length ? 'Changed:\n' + changes.join('\n') : 'No cells needed changing.') +
    (left.length ? '\n\nLeft blank (no unique match):\n' + left.join('\n') : '') +
    '\n\nExamined ' + examined + ' mapped rows, changed ' + changes.length + '.' +
    '\n\nRun Mapping actions > Link all field options across all sheets to convert these to formulas.');
}

function linkFieldMapToHeaders() {
  _linkFieldMapToHeaders();
  // AZ: a relink must never strip the CRM Routing dropdowns again.
  _reinstallCrmRoutingDropdownsNote();
}

/**
 * @function registerFieldFromSelection
 * @description Registers a field from the currently selected cell (menu:
 * Mapping actions > Register field from selected cell).
 * Writes the entered name into the selected cell (the header
 * itself), adds it to the CRM header row when missing, and
 * adds or updates the FIELD MAP row for it, with live
 * references (formulas) to both header cells. On the
 * Dashboard, register into a header cell in a block row (the
 * Future Use slots are spares) so the form's grid reads pick
 * the field up; a field registered outside a block row will
 * map in FIELD MAP but the form record will not carry it.
 * On grid sheets, register into the header row.
 */
function registerFieldFromSelection() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const range = ss.getActiveRange();
  if (!range) { ui.alert('Select a cell first, then run this again.'); return; }
  const cell = range.getCell(1, 1);
  const sheet = cell.getSheet();
  const sheetName = sheet.getName();
  if (sheetName === FIELD_MAP_SHEET) { ui.alert('Select a header cell on a data sheet, not on FIELD MAP itself.'); return; }
  const fmSheet = ss.getSheetByName(FIELD_MAP_SHEET);
  if (!fmSheet) { ui.alert('FIELD MAP sheet not found - run Refresh FIELD MAP Sheet first.'); return; }
  // The selected sheet must have a FIELD MAP column (or be CRM).
  const fmHeaders = fmSheet.getRange(FIELD_MAP_HDR_ROW, 1, 1, fmSheet.getLastColumn()).getValues()[0];
  let sheetCol = -1;
  fmHeaders.forEach(function (h, i) {
    if (i > 0 && String(h).trim() === sheetName) sheetCol = i + 1;
  });
  if (sheetCol < 0 && sheetName !== 'CRM') {
    ui.alert('"' + sheetName + '" has no FIELD MAP column. Register on Meta Leads, Action Dashboard, CRM SYNC, or CRM.');
    return;
  }
  // The selected cell must be a header cell: a block header row
  // on the Dashboard (columns A-H), the header row on grid sheets.
  const reg = SHEET_REGISTRY[sheetName];
  if (reg && reg.role === 'contributor-view') {
    const layout = _liveFormLayout(sheet);
    const ok = layout.blocks.some(function (b) { return b.headerRow === cell.getRow(); }) && cell.getColumn() >= 1 && cell.getColumn() <= 8;
    if (!ok) { ui.alert('On the Dashboard, select a header cell in a block header row (the Future Use slots are spares), not a value cell.'); return; }
  } else {
    const hr = reg ? reg.headerRow : 1;
    if (cell.getRow() !== hr) { ui.alert('On "' + sheetName + '", select a header cell in row ' + hr + '.'); return; }
  }
  const current = String(cell.getValue()).trim();
  const resp = ui.prompt(
    'Register field',
    'Selected cell ' + cell.getA1Notation() + ' on "' + sheetName + '"' +
    (current ? ' (currently "' + current + '")' : '') +
    '.\n\nEnter the field name to register:',
    ui.ButtonSet.OK_CANCEL);
  if (resp.getSelectedButton() !== ui.Button.OK) return;
  const name = resp.getResponseText().trim();
  if (!name) { ui.alert('No field name entered - nothing changed.'); return; }
  // 1. The header itself.
  cell.setValue(name).setFontWeight('bold');
  // 2. The CRM header row (append when missing).
  const crmSheet = ss.getSheetByName('CRM');
  let crmCol = -1;
  if (crmSheet) {
    const crmHeaders = _readHeaderRow(crmSheet, 1);
    crmHeaders.forEach(function (h, i) { if (crmCol < 0 && String(h).trim() === name) crmCol = i + 1; });
    if (crmCol < 0) {
      crmCol = Math.max(crmSheet.getLastColumn(), crmHeaders.length) + 1;
      crmSheet.getRange(1, crmCol).setValue(name).setFontWeight('bold');
    }
  }
  // 3. The FIELD MAP row (create or update), with live references.
  const lastRow = fmSheet.getLastRow();
  let fmRow = -1;
  if (lastRow >= FIELD_MAP_DATA_ROW) {
    const colA = fmSheet.getRange(FIELD_MAP_DATA_ROW, 1, lastRow - FIELD_MAP_DATA_ROW + 1, 1).getValues();
    colA.forEach(function (r, i) { if (fmRow < 0 && String(r[0]).trim() === name) fmRow = FIELD_MAP_DATA_ROW + i; });
  }
  if (fmRow < 0) {
    fmRow = Math.max(lastRow + 1, FIELD_MAP_DATA_ROW);
    fmSheet.getRange(fmRow, 1).setValue(name);
  }
  if (crmSheet && crmCol > 0) fmSheet.getRange(fmRow, 1).setFormula('=' + _sheetCellRef('CRM', 1, crmCol));
  if (sheetCol > 0) fmSheet.getRange(fmRow, sheetCol).setFormula('=' + _sheetCellRef(sheetName, cell.getRow(), cell.getColumn()));
  ui.alert(
    'Field registered: "' + name + '"\n' +
    '- Header written to ' + sheetName + '!' + cell.getA1Notation() + '\n' +
    '- CRM header: ' + (crmSheet ? 'column ' + _colLetter(crmCol) : 'CRM sheet not found') + '\n' +
    '- FIELD MAP row ' + fmRow + ' now references both header cells.\n\n' +
    'On the Dashboard, register into a header cell in a block row (the Future Use slots are spares) so the form record carries the field.');
}

/**
 * @function setupFieldMapSheet
 * @description Creates or fully refreshes the FIELD MAP sheet.
 * Safe to re-run at any time - preserves any aliases you have
 * already typed in (existing cell values are kept; only NEW
 * rows/columns are added or marked).
 *
 * Run from: CRM menu > Mapping actions > Refresh FIELD MAP from current headers
 * BG: Demo layout runs the additive refresh (_refreshFieldMapDemoLayout); classic layout rebuilds as before.
 */
function _refreshFieldMapDemoLayout() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const fmSheet = ss.getSheetByName(FIELD_MAP_SHEET);
  if (!fmSheet) { ui.alert('FIELD MAP sheet not found.'); return; }
  const crmSheet = ss.getSheetByName('CRM');
  if (!crmSheet) { ui.alert('CRM sheet not found.'); return; }
  // 1) Add a FIELD MAP column for any registered sheet that has
  // no column yet (appended at the end - existing columns never move).
  let grid = _readFieldMapGrid();
  if (!grid) { ui.alert('FIELD MAP is empty.'); return; }
  let lastCol = fmSheet.getLastColumn();
  let columnsAdded = 0;
  _fieldMapSheets().forEach(function (name) {
    if (grid.sheetColMap[name] !== undefined) return;
    if (!_resolveSheetTabName(name)) return;
    lastCol++;
    fmSheet.getRange(1, lastCol).setValue(name);
    columnsAdded++;
  });
  if (columnsAdded > 0) { _fieldMapGridCache = null; grid = _readFieldMapGrid(); lastCol = fmSheet.getLastColumn(); }
  // 2) Live headers per FIELD MAP column (placeholder column skipped).
  const liveByCol = {};
  Object.keys(grid.sheetColMap).forEach(function (header) {
    if (header === 'Email Templates') return;
    const tab = _resolveSheetTabName(header);
    if (!tab) return;
    const sheet = ss.getSheetByName(tab);
    const reg = SHEET_REGISTRY[tab];
    if (reg && reg.role === 'contributor-view') {
      const layout = _liveFormLayout(sheet);
      const fields = [];
      layout.blocks.forEach(function (b) { b.fields.forEach(function (f) { if (f && fields.indexOf(f) < 0) fields.push(f); }); });
      liveByCol[grid.sheetColMap[header]] = fields;
    } else {
      liveByCol[grid.sheetColMap[header]] = _readHeaderRow(sheet, reg ? reg.headerRow : 1).filter(function (h) { return h !== ''; });
    }
  });
  const lastRow = fmSheet.getLastRow();
  const values = fmSheet.getRange(1, 1, lastRow, lastCol).getValues();
  const formulas = fmSheet.getRange(1, 1, lastRow, lastCol).getFormulas();
  const masterCol = grid.masterCol;
  const existing = {};
  for (let r = 1; r < values.length; r++) {
    const m = String(values[r][masterCol] || '').trim();
    if (!m || FIELD_MAP_ROLE_LABELS.indexOf(m) >= 0) continue;
    existing[m] = true;
  }
  // 3) Fill blank cells where the CRM field name exactly matches a live header.
  let filled = 0;
  for (let r = 1; r < values.length; r++) {
    const m = String(values[r][masterCol] || '').trim();
    if (!m || FIELD_MAP_ROLE_LABELS.indexOf(m) >= 0) continue;
    Object.keys(liveByCol).forEach(function (colIdxStr) {
      const ci = Number(colIdxStr);
      if (String(values[r][ci] || '').trim() !== '') return;
      if (String(formulas[r][ci] || '').charAt(0) === '=') return;
      if (liveByCol[ci].indexOf(m) >= 0) {
        fmSheet.getRange(r + 1, ci + 1).setValue(m);
        filled++;
      }
    });
  }
  // 4) Append rows for live CRM headers missing from the table.
  const crmHeaders = _readHeaderRow(crmSheet, SHEET_REGISTRY['CRM'].headerRow).filter(function (h) { return h !== ''; });
  let appended = 0;
  crmHeaders.forEach(function (crmField) {
    if (existing[crmField]) return;
    const row = new Array(lastCol).fill('');
    row[masterCol] = crmField;
    Object.keys(liveByCol).forEach(function (colIdxStr) {
      const ci = Number(colIdxStr);
      if (liveByCol[ci].indexOf(crmField) >= 0) row[ci] = crmField;
    });
    fmSheet.appendRow(row);
    existing[crmField] = true;
    appended++;
  });
  _fieldMapGridCache = null;
  const linkCounts = _linkFieldMapToHeaders({ silent: true });
  _reinstallCrmRoutingDropdownsNote();
  ui.alert(
    'FIELD MAP refreshed (Demo layout)!\n' +
    appended + ' new CRM field(s) added, ' +
    filled + ' blank cell(s) filled with exact header matches, ' +
    linkCounts.linked + ' cell(s) linked to live header cells' +
    (linkCounts.left ? ', ' + linkCounts.left + ' left as typed values (no matching live header).' : '.') +
    '\n\nExisting columns, rows and your edits were left alone - nothing was deleted or moved.' +
    (columnsAdded > 0 ? '\n\n' + columnsAdded + ' new sheet column(s) added at the end.' : '')
  );
}
function setupFieldMapSheet() {
  const ss  = SpreadsheetApp.getActiveSpreadsheet();
  const FIELD_MAP_COL_ORDER = _fieldMapSheets();
  let fmSheet = ss.getSheetByName(FIELD_MAP_SHEET);

  // Create the sheet if it doesn't exist yet
  if (!fmSheet) {
    fmSheet = ss.insertSheet(FIELD_MAP_SHEET);
    Logger.log('[FieldMap] Created new sheet: ' + FIELD_MAP_SHEET);
  }

  // BG (Nov 2, 2026): Demo-layout retool. On a Demo-style
  // layout (master not in column A) Refresh no longer refuses
  // and no longer rebuilds the header row master-first - that
  // would move the master column and corrupt every mapping
  // row. Instead it runs the additive Demo refresh below:
  // existing columns, rows and edits are left alone, missing
  // CRM fields are appended, and blank cells with an exact
  // live-header match are filled. Nothing is deleted or moved.
  const _refreshGuard = _readFieldMapGrid();
  if (_refreshGuard && _refreshGuard.masterCol !== 0) {
    _refreshFieldMapDemoLayout();
    return;
  }

  // -- Build header row --------------------------------------
  const colHeaders = ['CRM Field (Master)'].concat(FIELD_MAP_COL_ORDER);
  fmSheet.getRange(FIELD_MAP_HDR_ROW, 1, 1, colHeaders.length)
    .setValues([colHeaders])
    .setFontWeight('bold')
    .setBackground('#1a1a2e')
    .setFontColor('#e0e0ff');

  // -- Read existing table so we preserve manual edits -------
  const existingLastRow = fmSheet.getLastRow();
  const existingMap     = {};  // { crmHeader: { sheetName: mappedHeader } }

  if (existingLastRow >= FIELD_MAP_DATA_ROW) {
    const existing = fmSheet
      .getRange(FIELD_MAP_DATA_ROW, 1, existingLastRow - FIELD_MAP_DATA_ROW + 1, colHeaders.length)
      .getValues();
    existing.forEach(function (row) {
      const crmField = String(row[0]).trim();
      if (!crmField) return;
      existingMap[crmField] = {};
      FIELD_MAP_COL_ORDER.forEach(function (sheetName, i) {
        existingMap[crmField][sheetName] = String(row[i + 1]).trim();
      });
    });
  }

  // -- Read live CRM headers (the canonical field list) ------
  const crmSheet  = ss.getSheetByName('CRM');
  const crmReg    = SHEET_REGISTRY['CRM'];
  const crmHeaders = _readHeaderRow(crmSheet, crmReg.headerRow)
    .filter(function (h) { return h !== ''; });

  // -- Read live headers from every source/view sheet --------
  const liveSheetHeaders = {};  // { sheetName: Set of header strings }
  FIELD_MAP_COL_ORDER.forEach(function (name) {
    const sh = ss.getSheetByName(name);
    if (!sh) { liveSheetHeaders[name] = []; return; }
    const reg = SHEET_REGISTRY[name];
    liveSheetHeaders[name] = _readHeaderRow(sh, reg ? reg.headerRow : 1)
      .filter(function (h) { return h !== ''; });
  });

  // -- Assemble the new table rows ---------------------------
  const newRows = crmHeaders.map(function (crmField) {
    const row = [crmField];

    FIELD_MAP_COL_ORDER.forEach(function (sheetName) {
      // Priority 1: user has already typed something in the existing table
      if (existingMap[crmField] && existingMap[crmField][sheetName] !== undefined && existingMap[crmField][sheetName] !== '') {
        row.push(existingMap[crmField][sheetName]);
        return;
      }
      // Priority 2: exact header match in the target sheet
      const sheetHdrs = liveSheetHeaders[sheetName] || [];
      if (sheetHdrs.indexOf(crmField) >= 0) { row.push(crmField); return; }

      // No match: blank on purpose. Type the source header here
      // to link it - nothing is guessed from anywhere else.
      row.push('');
    });

    return row;
  });

  // -- Clear old data rows and write fresh -------------------
  const dataRowCount = fmSheet.getLastRow() - FIELD_MAP_DATA_ROW + 1;
  if (dataRowCount > 0) {
    fmSheet.getRange(FIELD_MAP_DATA_ROW, 1, Math.max(dataRowCount, 1), colHeaders.length).clearContent();
  }

  if (newRows.length > 0) {
    fmSheet.getRange(FIELD_MAP_DATA_ROW, 1, newRows.length, colHeaders.length).setValues(newRows);
  }

  // -- Style: alternate row banding + column widths ----------
  fmSheet.setColumnWidth(1, 200);
  FIELD_MAP_COL_ORDER.forEach(function (_, i) { fmSheet.setColumnWidth(i + 2, 180); });

  // Light banding on data rows
  const dataRange = fmSheet.getRange(FIELD_MAP_DATA_ROW, 1, newRows.length || 1, colHeaders.length);
  try {
    // Remove existing banding first
    dataRange.getBandings().forEach(function (b) { b.remove(); });
    dataRange.applyRowBanding(SpreadsheetApp.BandingTheme.LIGHT_GREY, false, false);
  } catch (_) { /* banding optional */ }

  // Mark blank cells so users know they are intentionally empty
  for (var r = 0; r < newRows.length; r++) {
    for (var c = 1; c < colHeaders.length; c++) {
      if (newRows[r][c] === '') {
        fmSheet.getRange(FIELD_MAP_DATA_ROW + r, c + 1)
          .setNote('No mapping. Type the source sheet header name here to link it.');
      }
    }
  }

  let blankCount = 0;
  newRows.forEach(function (r) {
    for (let c = 1; c < r.length; c++) { if (r[c] === '') blankCount++; }
  });
  Logger.log('[FieldMap] Refreshed: ' + newRows.length + ' CRM fields across ' + FIELD_MAP_COL_ORDER.length + ' sheets, ' + blankCount + ' cells blank.');
  // LINK TO LIVE HEADERS (Luke, Oct 28): refresh writes values,
  // so re-link at the end - FIELD MAP cells become formulas
  // pointing at the real header cells (one source of truth).
  const linkCounts = _linkFieldMapToHeaders({ silent: true });
  SpreadsheetApp.getUi().alert(
    'FIELD MAP refreshed!\n' +
    newRows.length + ' CRM fields across: ' + FIELD_MAP_COL_ORDER.join(', ') + '\n' +
    blankCount + ' cell(s) left blank - those fields will NOT transfer until you type the source header name into the cell.\n\n' +
    'Edit any cell to redirect a field to a different column name.\n\n' +
    linkCounts.linked + ' cell(s) linked to live header cells - the FIELD MAP now references the actual headers instead of typed copies.' +
    (linkCounts.left ? ' ' + linkCounts.left + ' left as typed values (no matching live header).' : '')
  );
}


// -- READ THE FIELD MAP SHEET AT RUNTIME ----------------------

/**
 * @function _getLiveAliases
 * @description Reads the FIELD MAP sheet and returns the mapping table
 * (AN: master column found by header, not assumed to be column A):
 * { sheetName: { sourceHeader: crmHeader } }. Every non-blank
 * cell is an entry, including exact matches (the refresh seeds
 * those, so same-word headers are covered by visible cells).
 *
 * Returns {} when the FIELD MAP sheet doesn't exist yet or is
 * empty - in that case nothing maps, by design. Run "Refresh
 * FIELD MAP Sheet" to build the table.
 *
 * @returns {Object}  { sheetName: { sourceHeader: crmHeader } }
 */
/**
 * @function _readFieldMapGrid
 * @description Reads the FIELD MAP sheet once per execution into a
 * shared grid object, so every mapping reader uses the same layout:
 * { masterCol, sheetColMap, rows, headers }.
 *
 * Demo layout (Oct 30, AN) vs classic layout: the master column is
 * the one headed 'CRM Field (Master)' - in the classic layout it
 * sits in column A, in the Demo it sits mid-sheet - so it is found
 * by header text, never assumed. Fallbacks: a column headed 'CRM',
 * then column A. Every other non-blank header is a source/view
 * column (headerless columns, e.g. a scratch list past the last
 * header, are ignored). Rows are the data rows below the header
 * row, minus the subtitle row: a row whose master value is a role
 * label (Feeder / Working Page / Data Base / Company Wide Sync)
 * is the column-role subtitle, not a field mapping.
 *
 * @returns {Object|null}  the grid, or null when no FIELD MAP exists
 */
const FIELD_MAP_ROLE_LABELS = ['Feeder', 'Working Page', 'Data Base', 'Company Wide Sync'];
let _fieldMapGridCache = null;
function _readFieldMapGrid() {
  if (_fieldMapGridCache) return _fieldMapGridCache;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const fmSheet = ss.getSheetByName(FIELD_MAP_SHEET);
  if (!fmSheet) return null;
  const lastRow = fmSheet.getLastRow();
  const lastCol = fmSheet.getLastColumn();
  if (lastRow < FIELD_MAP_HDR_ROW || lastCol < 2) return null;
  const headerRow = fmSheet.getRange(FIELD_MAP_HDR_ROW, 1, 1, lastCol).getValues()[0]
    .map(function (h) { return String(h).trim(); });
  let masterCol = headerRow.indexOf('CRM Field (Master)');
  if (masterCol < 0) masterCol = headerRow.indexOf('CRM');
  if (masterCol < 0) masterCol = 0;
  const sheetColMap = {};
  headerRow.forEach(function (h, i) {
    if (i !== masterCol && h) sheetColMap[h] = i;
  });
  const rows = [];
  if (lastRow >= FIELD_MAP_DATA_ROW) {
    const data = fmSheet.getRange(FIELD_MAP_DATA_ROW, 1, lastRow - FIELD_MAP_DATA_ROW + 1, lastCol).getValues();
    data.forEach(function (row) {
      const masterVal = String(row[masterCol] || '').trim();
      if (FIELD_MAP_ROLE_LABELS.indexOf(masterVal) >= 0) return;
      rows.push(row);
    });
  }
  _fieldMapGridCache = { masterCol: masterCol, sheetColMap: sheetColMap, rows: rows, headers: headerRow };
  return _fieldMapGridCache;
}

/**
 * @function _fieldMapSheetKey
 * @description Resolves a sheet name to its FIELD MAP column header:
 * exact match first, else a case-insensitive match (Demo: the tab
 * is 'Trade show leads' but the FIELD MAP header is 'Trade Show
 * Leads'). Returns the input unchanged when no column matches.
 * @param {string} name  the sheet name to resolve
 * @returns {string}  the FIELD MAP header for that sheet
 */
function _fieldMapSheetKey(name) {
  const grid = _readFieldMapGrid();
  if (!grid) return name;
  if (grid.sheetColMap[name] !== undefined) return name;
  const lower = String(name).trim().toLowerCase();
  const keys = Object.keys(grid.sheetColMap);
  for (let i = 0; i < keys.length; i++) {
    if (keys[i].toLowerCase() === lower) return keys[i];
  }
  return name;
}

// AN (Oct 30): _getLiveAliases now reads via _readFieldMapGrid
// (master column by header). Same return shape as before.
function _getLiveAliases() {
  const grid = _readFieldMapGrid();
  if (!grid) return {};
  const aliases = {};
  Object.keys(grid.sheetColMap).forEach(function (sheetName) { aliases[sheetName] = {}; });
  grid.rows.forEach(function (row) {
    const crmField = String(row[grid.masterCol] || '').trim();
    if (!crmField) return;
    Object.keys(grid.sheetColMap).forEach(function (sheetName) {
      const colIdx = grid.sheetColMap[sheetName];
      const srcHeader = String(row[colIdx] || '').trim();
      if (!srcHeader) return;
      // First row claiming a source header wins; later
      // duplicates are ignored (Oct 28: a duplicate
      // 'Company Name' row was silently stealing Salon Name
      // into Brand under last-wins).
      if (aliases[sheetName][srcHeader] === undefined) aliases[sheetName][srcHeader] = crmField;
    });
  });
  return aliases;
}

/**
 * BP: source-side multi-map.
 * Same FIELD MAP grid as _getLiveAliases, but a source header
 * keeps EVERY CRM field it claims, in FIELD MAP row order:
 * { sheetName: { sourceHeader: [crmField, ...] } }.
 * Used ONLY by _mapRowToMasterRecord (source -> record).
 * Destination maps keep first-wins via _getLiveAliases, so
 * sequenced Dashboard headers (Call time, Notes) and the
 * Company Name first-wins fix are untouched by this change.
 */
function _getLiveAliasesMulti() {
  const grid = _readFieldMapGrid();
  if (!grid) return {};
  const aliases = {};
  Object.keys(grid.sheetColMap).forEach(function (sheetName) { aliases[sheetName] = {}; });
  grid.rows.forEach(function (row) {
    const crmField = String(row[grid.masterCol] || '').trim();
    if (!crmField) return;
    Object.keys(grid.sheetColMap).forEach(function (sheetName) {
      const colIdx = grid.sheetColMap[sheetName];
      const srcHeader = String(row[colIdx] || '').trim();
      if (!srcHeader) return;
      if (!aliases[sheetName][srcHeader]) aliases[sheetName][srcHeader] = [];
      if (aliases[sheetName][srcHeader].indexOf(crmField) < 0) aliases[sheetName][srcHeader].push(crmField);
    });
  });
  return aliases;
}

/**
 * ============================================================
 *  END OF FILE - CRM Transfer Engine (Fixed)
 *  Kept copy: ~/workspace/your_files/CRM_Transfer_Engine_FIXED.gs
 *  Future changes should be made to this copy first, so there is
 *  always one master version to refer back to.
 * ============================================================
 */

/**
 * ============================================================
 *  SECTION 11 : FOLLOW-UP EMAIL DIALOGUE (BA, Nov 2, 2026)
 *  One email at a time from the Action Dashboard, per Luke's
 *  confirmed regular flow: pick an Info to be sent value (or the
 *  Manual Operations item) -> dialogue -> verification screen ->
 *  send now or schedule. The dialogue HTML lives in its OWN
 *  project file, EmailDialogue.html (never embedded here) - the
 *  engine opens it by file name. Templates are NEVER edited: the
 *  resolver understands both the FIELD MAP column-I tokens and
 *  the legacy bracket words ([First Name], [Business Name],
 *  [spa/salon/hotel], [Your Name], [Phone], [Email], [day/date]).
 *  Dialogue fixes land on the FORM (write-back), never straight
 *  to CRM: the CRM save stays the user's own step, as always.
 * ============================================================
 */

/** All selectable email templates: the 6 originals + the 4 follow-ups. */
const INFO_TO_BE_SENT_VALUES = ['After Initial Call - General', 'After Initial Call - G&Z', 'After Initial Call - DEK', 'Email About us', 'Send Pricing', 'Email Website info', 'Follow-up 1', 'Follow-up 2', 'Follow-up 3', 'Re-engagement'];
/** Apps Script project file name (no extension) of the dialogue HTML. */
const EMAIL_DIALOGUE_FILE = 'EmailDialogue';
/** Workbook tab holding scheduled sends. */
const EMAIL_QUEUE_SHEET = 'Email Queue';
const EMAIL_QUEUE_HEADERS = ['Queued at', 'Send at', 'To', 'Name', 'Business', 'Subject', 'Template key', 'Draft ID', 'Status', 'Sent at', 'Error'];

/**
 * @function _senderDetails
 * @description The salesperson's own details from Setup > Your details.
 * companyPhone is the BUSINESS number (Setup 'Company phone'); phone
 * stays the personal cell ('Your phone') for any caller that needs it.
 * @returns {{name: string, phone: string, companyPhone: string, email: string}}
 */
function _senderDetails() {
  try {
    const setup = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SETUP_SHEET_NAME);
    if (!setup) return { name: '', phone: '', companyPhone: '', email: '' };
    // BQ: Your details keys are USER_* in the live Setup, not the
    // old plain labels - the plain labels are kept only as a
    // fallback for older sheets. (Unlike 'Brand', none of these
    // plain labels collide with the Headers Location table.)
    return {
      name: _findLabelValue(setup, 'USER_FULLNAME') || _findLabelValue(setup, 'Your name') || '',
      phone: _findLabelValue(setup, 'USER_MOBILE') || _findLabelValue(setup, 'Your phone') || '',
      companyPhone: _findLabelValue(setup, 'USER_COMP_PHONE') || _findLabelValue(setup, 'Company phone') || '',
      email: _findLabelValue(setup, 'USER_EMAIL') || _findLabelValue(setup, 'Your email') || ''
    };
  } catch (_) { return { name: '', phone: '', companyPhone: '', email: '' }; }
}

/**
 * @function _bccAddress
 * @description Where the BCC copy of every templated client send goes:
 * the salesperson's own email from Setup > Your details, else the
 * account running the script, else none (send proceeds without BCC).
 * @returns {string}
 */
function _bccAddress() {
  const d = _senderDetails();
  if (d.email) return d.email;
  try { return Session.getActiveUser().getEmail() || ''; } catch (_) { return ''; }
}

/**
 * @function _fieldMapPlaceholderMap
 * @description FIELD MAP column I (Email Templates) -> Action Dashboard
 * field, one entry per row with both filled. Role rows are already
 * excluded by the grid reader.
 * @returns {Array}  [{placeholder, formField}]
 */
function _fieldMapPlaceholderMap() {
  const grid = _readFieldMapGrid();
  if (!grid) return [];
  const templatesCol = grid.headers.indexOf('Email Templates');
  if (templatesCol < 0) return [];
  const dashCol = grid.sheetColMap[_fieldMapSheetKey('Action Dashboard')];
  if (dashCol === undefined) return [];
  const out = [];
  grid.rows.forEach(function (row) {
    const ph = String(row[templatesCol] || '').trim();
    const ff = String(row[dashCol] || '').trim();
    if (ph && ff) out.push({ placeholder: ph, formField: ff });
  });
  return out;
}

/**
 * @function _formFieldValue
 * @description One form cell's trimmed text by field name, '' when the
 * field is not on the form or its cell is blank.
 */
function _formFieldValue(formSheet, field) {
  const cell = _findFormFieldCell(formSheet, field);
  if (!cell) return '';
  return String(formSheet.getRange(cell.row, cell.col).getValue() || '').trim();
}

/**
 * @function _resolveEmailValues
 * @description Resolves every bracketed token in a template against the
 * form, the FIELD MAP placeholder map, and Setup Your details.
 * Resolution order per token: dialogue override, legacy sign-off
 * ([Your Name]/[Email] from Your details, never the lead; [Phone]
 * is the BUSINESS number from Setup 'Company phone', never the
 * personal cell - BM, Nov 3, 2026),
 * legacy lead words ([First Name], [Business Name], [spa/salon/hotel]
 * from sub_types, [day/date] as today), core aliases (FIRST_NAME,
 * SALON_NAME, EMAIL follow the dialogue's core fields), then the
 * FIELD MAP column-I mapping. Tokens with no data source and no
 * override land in `missing` (with their form field when one exists,
 * so the dialogue can write the fix back); unknown tokens are
 * dialogue-only (no field). Outlook conditionals are never tokens.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} formSheet  the form sheet
 * @param {string} templateHtml  the raw template HTML
 * @param {Object} overrides  token inner -> dialogue value, plus the
 *   __to/__firstName/__businessName/__dayDate core overrides
 * @returns {{values: Object, missing: Array, core: Object}}
 */
function _resolveEmailValues(formSheet, templateHtml, overrides) {
  overrides = overrides || {};
  const sender = _senderDetails();
  const pmap = _fieldMapPlaceholderMap();
  const byToken = {};
  pmap.forEach(function (m) { byToken[m.placeholder] = m.formField; });
  function formVal(field) { return _formFieldValue(formSheet, field); }
  const core = {
    to: (overrides['__to'] !== undefined ? String(overrides['__to']).trim() : formVal('Email')),
    firstName: (overrides['__firstName'] !== undefined ? String(overrides['__firstName']).trim() : (formVal('First Name') || _splitFullName(formVal('Full name')).first)),
    businessName: (overrides['__businessName'] !== undefined ? String(overrides['__businessName']).trim() : formVal('Company Name')),
    dayDate: (overrides['__dayDate'] !== undefined ? String(overrides['__dayDate']).trim() : _formatDayDate(new Date()))
  };
  const values = {};
  const missing = [];
  const seen = {};
  const found = String(templateHtml || '').match(/\[[^\]\[]+\]/g) || [];
  found.forEach(function (t) {
    const inner = t.slice(1, -1);
    if (/^if\s/i.test(inner) || inner.toLowerCase() === 'endif') return;
    if (seen[inner]) return;
    seen[inner] = true;
    if (overrides[inner] !== undefined && overrides[inner] !== null && String(overrides[inner]).trim() !== '') {
      values[inner] = String(overrides[inner]).trim();
      return;
    }
    if (inner === 'Your Name') {
      if (sender.name) values[inner] = sender.name;
      else missing.push({ token: inner, formField: null });
      return;
    }
    if (inner === 'Phone') {
      // BM (Nov 3, 2026): the footer (and FU sign-off) phone is the
      // BUSINESS number from Setup 'Company phone', never the
      // personal cell ('Your phone'). A trailing ' x87' extension
      // reads as ' ext. 87', matching the approved footer. When
      // Company phone is blank the token is missing (the dialogue
      // flags it) rather than silently falling back to the cell.
      const biz = sender.companyPhone ? String(sender.companyPhone).replace(/\s+x(\d+)\s*$/i, ' ext. $1') : '';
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
      const v = formVal('sub_types');
      if (v) values[inner] = v;
      else missing.push({ token: inner, formField: 'sub_types' });
      return;
    }
    if (inner === 'day/date') { values[inner] = core.dayDate; return; }
    if (inner === 'FIRST_NAME') { values[inner] = core.firstName; return; }
    if (inner === 'SALON_NAME') { values[inner] = core.businessName; return; }
    if (inner === 'EMAIL') { values[inner] = core.to; return; }
    if (byToken[inner] !== undefined) {
      const v = formVal(byToken[inner]);
      if (v) values[inner] = v;
      else missing.push({ token: inner, formField: byToken[inner] });
      return;
    }
    missing.push({ token: inner, formField: null });
  });
  return { values: values, missing: missing, core: core };
}

/**
 * @function _renderEmailTemplateFull
 * @description Renders a template from a token->value map (split/join
 * per token, so every occurrence goes). Reports any bracketed token
 * left behind, Outlook conditionals excluded - the caller treats a
 * non-empty report as a failed render, never a half-filled send.
 * @param {string} html  the raw template HTML
 * @param {Object} values  token inner -> final value
 * @returns {{html: string, unreplaced: string[]}}
 */
function _renderEmailTemplateFull(html, values) {
  let out = String(html || '');
  Object.keys(values).forEach(function (tok) {
    out = out.split('[' + tok + ']').join(values[tok]);
  });
  const found = out.match(/\[[^\]\[]+\]/g) || [];
  const unreplaced = [];
  found.forEach(function (t) {
    const inner = t.slice(1, -1);
    if (/^if\s/i.test(inner) || inner.toLowerCase() === 'endif') return;
    if (unreplaced.indexOf(t) < 0) unreplaced.push(t);
  });
  return { html: out, unreplaced: unreplaced };
}

/**
 * @function _formatDateTime
 * @description "Weekday, Month D, HH:mm" for scheduled-send display.
 */
function _formatDateTime(d) {
  function p(n) { return (n < 10 ? '0' : '') + n; }
  return _formatDayDate(d) + ', ' + p(d.getHours()) + ':' + p(d.getMinutes());
}

/**
 * @function _computeSendTime
 * @description Turns a dialogue timing choice into a send time.
 * 'now' sends immediately (sendAt null); presets add their delay;
 * 'custom' parses the datetime-local value and must be in the future.
 * @param {string} mode  now|12h|1d|2d|3d|custom
 * @param {string} customStr  datetime-local value for custom mode
 * @param {Date} now  reference time (injection point for tests)
 * @returns {{sendAt: Date|null, display: string}}
 */
function _computeSendTime(mode, customStr, now) {
  now = now || new Date();
  if (mode === 'now') return { sendAt: null, display: 'Now' };
  let ms = 0;
  if (mode === '12h') ms = 12 * 60 * 60 * 1000;
  else if (mode === '1d') ms = 24 * 60 * 60 * 1000;
  else if (mode === '2d') ms = 2 * 24 * 60 * 60 * 1000;
  else if (mode === '3d') ms = 3 * 24 * 60 * 60 * 1000;
  else if (mode === 'custom') {
    if (!customStr) throw new Error('Pick a custom date and time.');
    const d = new Date(customStr);
    if (isNaN(d.getTime())) throw new Error('That custom date and time could not be read.');
    if (d.getTime() <= now.getTime()) throw new Error('The custom send time must be in the future.');
    return { sendAt: d, display: _formatDateTime(d) };
  }
  else throw new Error('Unknown send timing: ' + mode);
  const d = new Date(now.getTime() + ms);
  return { sendAt: d, display: _formatDateTime(d) };
}

/**
 * @function _emailDialogueGuard
 * @description Refuses the dialogue on a fully empty form (nobody to
 * email); any one of Email / First Name / Company Name present is
 * enough to open it, with the rest fixed inside the dialogue.
 * @returns {string}  the refusal message, or '' when the dialogue may open
 */
function _emailDialogueGuard(formSheet) {
  const to = _formFieldValue(formSheet, 'Email');
  const fn = _formFieldValue(formSheet, 'First Name') || _splitFullName(_formFieldValue(formSheet, 'Full name')).first;
  const biz = _formFieldValue(formSheet, 'Company Name');
  if (!to && !fn && !biz) return 'Load a lead into the form first - the form is empty, so there is nobody to email.';
  return '';
}

/**
 * @function _templateLinkError
 * @description Shared link lookup for the dialogue paths: null when the
 * key has no Template Links row, '' when the row's link is blank,
 * otherwise the link. Returns an error message string, or ''.
 */
function _templateLinkError(key) {
  const link = _getTemplateLinkForKey(key);
  if (link === null) return 'No Template Links row for "' + key + '" on Setup. Add the key and its Drive link there, then try again.';
  if (!link) return 'The Template Links row for "' + key + '" has no Drive link yet. Add the template file link on Setup, then try again.';
  return '';
}

/**
 * @function openEmailDialogue
 * @description Opens the follow-up email dialogue (EmailDialogue.html)
 * for a template key. Menu and trigger paths share this: it checks
 * the form, the empty-form guard, and the Template Links row, then
 * shows the modal dialog with the key passed through the template.
 * @param {string} key  the template key (an Info to be sent value)
 */
function openEmailDialogue(key) {
  const ui = SpreadsheetApp.getUi();
  const formSheet = _requireFormSheet(false);
  if (!formSheet) return;
  key = _normalizeTemplateKey(key);
  if (!key) { ui.alert('No template key - pick an Info to be sent value on the form first.'); return; }
  const guard = _emailDialogueGuard(formSheet);
  if (guard) { ui.alert(guard); return; }
  const linkErr = _templateLinkError(key);
  if (linkErr) { ui.alert(linkErr); return; }
  const template = HtmlService.createTemplateFromFile(EMAIL_DIALOGUE_FILE);
  template.dialogKeyJson = JSON.stringify(key);
  ui.showModalDialog(template.evaluate().setWidth(580).setHeight(660), 'Send follow-up email');
}

/**
 * @function sendFollowUpEmailFromForm
 * @description Menu: CRM > Manual Operations > Send follow-up
 * email for this lead. Same dialogue as the dropdown trigger, for
 * the current form record; the key comes from the form's Info to be
 * sent value, or from a prompt when that cell is blank.
 */
function sendFollowUpEmailFromForm() {
  const formSheet = _requireFormSheet(false);
  if (!formSheet) return;
  const ui = SpreadsheetApp.getUi();
  let key = _formFieldValue(formSheet, 'Info to be sent');
  if (!key) {
    const resp = ui.prompt('Send follow-up email', 'Template key (pick an Info to be sent value on the form, or type a Template Links key):', ui.ButtonSet.OK_CANCEL);
    if (resp.getSelectedButton() !== ui.Button.OK) return;
    key = String(resp.getResponseText() || '').trim();
  }
  openEmailDialogue(key);
}

/**
 * @function onEmailInfoEditInstallable
 * @description Installable-trigger handler: fires on every sheet edit
 * but only acts on Info to be sent picks in the Action Dashboard,
 * opening the email dialogue for the picked value. A blank pick
 * (clearing the cell) is ignored. The simple onEdit trigger has no
 * Info branch, so the two never double up.
 * @param {GoogleAppsScript.Events.SheetsOnEdit} e  the edit event
 */
function onEmailInfoEditInstallable(e) {
  try {
    const sheet = e.range.getSheet();
    if (sheet.getName() !== 'Action Dashboard') return;
    const cell = _findFormFieldCell(sheet, 'Info to be sent');
    if (!cell) return;
    if (e.range.getRow() !== cell.row || e.range.getColumn() !== cell.col) return;
    const val = String(e.value || '').trim();
    if (!val) return;
    openEmailDialogue(val);
  } catch (err) {
    Logger.log('[Email Trigger ERROR] ' + err.message);
  }
}

/**
 * @function installEmailDialogueTrigger
 * @description One-time install for the dropdown-fired dialogue. Safe
 * to run repeatedly - it never creates a duplicate trigger.
 * Run from: CRM > Email actions > Install email dialogue trigger.
 */
function installEmailDialogueTrigger() {
  const ui = SpreadsheetApp.getUi();
  const existing = ScriptApp.getProjectTriggers().filter(function (t) {
    return t.getHandlerFunction() === 'onEmailInfoEditInstallable';
  });
  if (existing.length > 0) { _markOneTimeMenuDone(ONE_TIME_MENU_FLAGS.emailDialogueTrigger); ui.alert('Email dialogue trigger is already installed.'); return; }
  ScriptApp.newTrigger('onEmailInfoEditInstallable')
    .forSpreadsheet(SpreadsheetApp.getActiveSpreadsheet())
    .onEdit()
    .create();
  _markOneTimeMenuDone(ONE_TIME_MENU_FLAGS.emailDialogueTrigger);
  ui.alert('Email dialogue trigger installed.\n\nFrom now on, picking an Info to be sent value on the Action Dashboard opens the email dialogue. You may be asked to allow access the first time it runs - that prompt is expected.');
}

/**
 * @function getEmailDialogueData
 * @description Dialogue server function (google.script.run): loads the
 * template for a key and resolves its values against the form, for
 * the dialogue's review screen. Returns {key, core, missing, subject}
 * or {error}. The template HTML itself never leaves the server.
 * @param {string} key  the template key
 * @returns {Object}
 */
function getEmailDialogueData(key) {
  try {
    const formSheet = _requireFormSheet(true);
    if (!formSheet) return { error: 'Action Dashboard sheet not found or not in form layout.' };
    key = _normalizeTemplateKey(key);
    if (!key) return { error: 'No template key.' };
    const linkErr = _templateLinkError(key);
    if (linkErr) return { error: linkErr };
    const fileId = _driveFileIdFromLink(_getTemplateLinkForKey(key));
    if (!fileId) return { error: 'Could not read a Drive file ID from the link for "' + key + '".' };
    let html;
    try { html = DriveApp.getFileById(fileId).getBlob().getDataAsString(); }
    catch (err) { return { error: 'Could not read the template file for "' + key + '": ' + err.message }; }
    const res = _resolveEmailValues(formSheet, html, {});
    return { key: key, core: res.core, missing: res.missing, subject: _getTemplateSubjectForKey(key) || key };
  } catch (err) { return { error: err.message }; }
}

/**
 * @function confirmEmailDialogue
 * @description Dialogue server function (google.script.run): runs on
 * Confirm from the verification screen. Re-validates everything
 * server-side (recipient, names, subject, every missing token filled,
 * timing), writes the dialogue fixes back to the FORM (never straight
 * to CRM - the CRM save stays the user's own step), renders the
 * template, creates a Gmail draft with a BCC copy to the user, and
 * either sends it now or queues it for the scheduled time. Closing
 * the dialogue without Confirm changes nothing.
 * @param {Object} payload  {key, __to, __firstName, __businessName,
 *   __dayDate, subject, missingValues, timingMode, timingCustom}
 * @returns {{ok: boolean, sent?: boolean, scheduled?: boolean, message?: string, error?: string}}
 */
function confirmEmailDialogue(payload) {
  try {
    payload = payload || {};
    const formSheet = _requireFormSheet(true);
    if (!formSheet) return { ok: false, error: 'Action Dashboard sheet not found or not in form layout.' };
    const key = String(payload.key || '').trim();
    if (!key) return { ok: false, error: 'No template key.' };
    const linkErr = _templateLinkError(key);
    if (linkErr) return { ok: false, error: linkErr };
    const fileId = _driveFileIdFromLink(_getTemplateLinkForKey(key));
    if (!fileId) return { ok: false, error: 'Could not read a Drive file ID from the link for "' + key + '".' };
    let html;
    try { html = DriveApp.getFileById(fileId).getBlob().getDataAsString(); }
    catch (err) { return { ok: false, error: 'Could not read the template file: ' + err.message }; }
    const overrides = {};
    ['__to', '__firstName', '__businessName', '__dayDate'].forEach(function (k) {
      if (payload[k] !== undefined) overrides[k] = payload[k];
    });
    const missingValues = payload.missingValues || {};
    Object.keys(missingValues).forEach(function (tok) { overrides[tok] = missingValues[tok]; });
    overrides['First Name'] = payload.__firstName;
    overrides['Business Name'] = payload.__businessName;
    overrides['day/date'] = payload.__dayDate;
    overrides['FIRST_NAME'] = payload.__firstName;
    overrides['SALON_NAME'] = payload.__businessName;
    overrides['EMAIL'] = payload.__to;
    const res = _resolveEmailValues(formSheet, html, overrides);
    const core = res.core;
    if (!core.to || core.to.indexOf('@') < 0) return { ok: false, error: 'The recipient email is missing or does not look like an email address.' };
    if (!core.firstName) return { ok: false, error: 'The recipient first name is missing - fill it in the dialogue.' };
    if (!core.businessName) return { ok: false, error: 'The business name is missing - fill it in the dialogue.' };
    const subject = String(payload.subject || '').trim();
    if (!subject) return { ok: false, error: 'The subject is missing - fill it in the dialogue.' };
    if (res.missing.length > 0) return { ok: false, error: 'Still missing: ' + res.missing.map(function (m) { return m.token; }).join(', ') + ' - fill them in the dialogue.' };
    let timing;
    try { timing = _computeSendTime(payload.timingMode, payload.timingCustom, new Date()); }
    catch (err) { return { ok: false, error: err.message }; }
    function setField(field, value) {
      const cell = _findFormFieldCell(formSheet, field);
      if (!cell) return;
      const cur = String(formSheet.getRange(cell.row, cell.col).getValue() || '');
      if (value !== undefined && value !== null && String(value).trim() !== '' && String(value) !== cur) {
        formSheet.getRange(cell.row, cell.col).setValue(value);
      }
    }
    setField('Email', core.to);
    setField('First Name', core.firstName);
    setField('Company Name', core.businessName);
    const byToken = {};
    _fieldMapPlaceholderMap().forEach(function (m) { byToken[m.placeholder] = m.formField; });
    Object.keys(missingValues).forEach(function (tok) {
      const ff = byToken[tok];
      if (ff) setField(ff, missingValues[tok]);
    });
    const rendered = _renderEmailTemplateFull(html, res.values);
    if (rendered.unreplaced.length > 0) return { ok: false, error: 'Still unreplaced in the template: ' + rendered.unreplaced.join(', ') + '.' };
    const bcc = _bccAddress();
    const opts = { htmlBody: rendered.html };
    if (bcc) opts.bcc = bcc;
    // BR (Nov 5, 2026): ONE-SEND GUARD. Ravinder Kaur got 4 copies of
    // the Voicemail email in 8 seconds because Confirm could be clicked
    // again while a send was still running, and the server had no
    // duplicate check. The dialogue now gives each Confirm one token
    // (payload.__sendToken); the token is recorded ONLY after a
    // successful send or queue, so a failed send can still be retried
    // with the same token, but a repeat Confirm never sends again.
    // A document lock serialises two clicks arriving at the same
    // moment. No token (old dialogue file) = old behaviour, no guard.
    const sendToken = String(payload.__sendToken || '').trim();
    const sendTokenKey = sendToken ? 'SENT_EMAIL_TOKEN_' + sendToken : '';
    let sendLock = null;
    try {
      if (sendTokenKey) {
        sendLock = LockService.getDocumentLock();
        if (!sendLock.tryLock(15000)) return { ok: false, error: 'Another send is already in progress - please wait a moment, check Sent mail, and only try again if nothing went out.' };
        if (PropertiesService.getDocumentProperties().getProperty(sendTokenKey)) {
          return { ok: true, sent: true, message: 'Already sent to ' + core.to + ' (subject: ' + subject + ') - this was a repeat Confirm, so no second copy was sent.' };
        }
      }
      let draft;
      try { draft = GmailApp.createDraft(core.to, subject, _plainTextFromHtml(rendered.html), opts); }
      catch (err) { return { ok: false, error: 'Could not create the Gmail draft: ' + err.message }; }
      if (timing.sendAt === null) {
        try { draft.send(); }
        catch (err) { return { ok: false, error: 'Draft created but could not be sent: ' + err.message }; }
        if (sendTokenKey) PropertiesService.getDocumentProperties().setProperty(sendTokenKey, new Date().toISOString());
        return { ok: true, sent: true, message: 'Sent to ' + core.to + ' (subject: ' + subject + ') from template "' + key + '"' + (bcc ? ', with a copy to ' + bcc + '.' : '.') };
      }
      const q = _ensureEmailQueueSheet();
      q.appendRow([new Date(), timing.sendAt, core.to, core.firstName, core.businessName, subject, key, draft.getId(), 'Queued', '', '']);
      _ensureEmailQueueTrigger();
      if (sendTokenKey) PropertiesService.getDocumentProperties().setProperty(sendTokenKey, new Date().toISOString());
      return { ok: true, scheduled: true, message: 'Scheduled for ' + timing.display + ' to ' + core.to + ' (subject: ' + subject + ') from template "' + key + '"' + (bcc ? ', with a copy to ' + bcc + ' when it sends.' : '.') + ' The draft waits in Gmail until then.' };
    } finally {
      if (sendLock) { try { sendLock.releaseLock(); } catch (_) {} }
    }
  } catch (err) { return { ok: false, error: err.message }; }
}

/**
 * @function _ensureEmailQueueSheet
 * @description Creates the Email Queue tab (headers only) when it
 * does not exist yet. Scheduled sends are rows here, never hidden
 * state: anyone can read the queue and see what is waiting.
 * @returns {GoogleAppsScript.Spreadsheet.Sheet}
 */
function _ensureEmailQueueSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(EMAIL_QUEUE_SHEET);
  if (!sheet) {
    sheet = ss.insertSheet(EMAIL_QUEUE_SHEET);
    sheet.getRange(1, 1, 1, EMAIL_QUEUE_HEADERS.length).setValues([EMAIL_QUEUE_HEADERS]);
  }
  return sheet;
}

/**
 * @function _ensureEmailQueueTrigger
 * @description Makes sure the 15-minute queue trigger exists. Returns
 * true when it exists or was just created, false when creation
 * failed (the caller logs it; the menu installer reports it).
 * @returns {boolean}
 */
function _ensureEmailQueueTrigger() {
  try {
    const existing = ScriptApp.getProjectTriggers().filter(function (t) {
      return t.getHandlerFunction() === 'processEmailQueue';
    });
    if (existing.length > 0) return true;
    ScriptApp.newTrigger('processEmailQueue').timeBased().everyMinutes(15).create();
    return true;
  } catch (err) {
    Logger.log('[Email Queue] trigger install skipped: ' + err.message);
    return false;
  }
}

/**
 * @function installEmailQueueTrigger
 * @description One-time install for scheduled sending. Safe to run
 * repeatedly - it never creates a duplicate trigger.
 * Run from: CRM > Email actions > Install scheduled email trigger.
 */
function installEmailQueueTrigger() {
  const ui = SpreadsheetApp.getUi();
  const existing = ScriptApp.getProjectTriggers().filter(function (t) {
    return t.getHandlerFunction() === 'processEmailQueue';
  });
  if (existing.length > 0) { _markOneTimeMenuDone(ONE_TIME_MENU_FLAGS.emailQueueTrigger); ui.alert('Scheduled email trigger is already installed.'); return; }
  if (_ensureEmailQueueTrigger()) { _markOneTimeMenuDone(ONE_TIME_MENU_FLAGS.emailQueueTrigger); ui.alert('Scheduled email trigger installed.\n\nQueued emails are sent within 15 minutes of their scheduled time.'); }
  else ui.alert('Could not install the scheduled email trigger - see the execution log.');
}

/**
 * @function processEmailQueue
 * @description Time-trigger worker (every 15 minutes): sends every
 * Queued row whose send time has arrived, by sending its Gmail draft,
 * then marks it Sent. A row whose draft is gone (sent or deleted in
 * Gmail) is marked Failed with the reason, never retried blindly.
 * Rows not yet due are left alone.
 */
function processEmailQueue() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(EMAIL_QUEUE_SHEET);
  if (!sheet) return;
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return;
  const rows = sheet.getRange(2, 1, lastRow - 1, EMAIL_QUEUE_HEADERS.length).getValues();
  const now = new Date();
  rows.forEach(function (r, i) {
    if (r[8] !== 'Queued') return;
    const sendAt = r[1] instanceof Date ? r[1] : new Date(r[1]);
    if (isNaN(sendAt.getTime()) || sendAt.getTime() > now.getTime()) return;
    const rowNum = 2 + i;
    try {
      let draft = null;
      const drafts = GmailApp.getDrafts();
      for (let j = 0; j < drafts.length; j++) { if (drafts[j].getId() === r[7]) { draft = drafts[j]; break; } }
      if (!draft) throw new Error('Draft not found (sent or deleted in Gmail).');
      draft.send();
      sheet.getRange(rowNum, 9).setValue('Sent');
      sheet.getRange(rowNum, 10).setValue(now);
    } catch (err) {
      sheet.getRange(rowNum, 9).setValue('Failed');
      sheet.getRange(rowNum, 11).setValue(err.message);
    }
  });
}

/**
 * @function seedInfoToBeSentList
 * @description Tops the Setup Info to be sent list up to all 10
 * template values and refreshes the form dropdown, so every template
 * is selectable. Existing values are never changed or reordered;
 * values still missing after the positional top-up are appended.
 * BE: menu item removed Nov 2, 2026 for retooling; code kept dormant,
 * runnable from the Script Editor only until a retooled version returns.
 */
function seedInfoToBeSentList() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const setup = ss.getSheetByName(SETUP_SHEET_NAME);
  const formSheet = _requireFormSheet(false);
  if (!setup || !formSheet) return;
  _seedSetupList(setup, 'Info to be sent', 18, INFO_TO_BE_SENT_VALUES);
  const list = _getSetupListByHeader('Info to be sent', INFO_TO_BE_SENT_VALUES);
  const missing = INFO_TO_BE_SENT_VALUES.filter(function (v) { return list.indexOf(v) < 0; });
  if (missing.length > 0) {
    let col = -1;
    try {
      const headers = setup.getRange(1, 1, 1, setup.getMaxColumns()).getValues()[0];
      headers.forEach(function (h, i) {
        if (col < 0 && String(h).trim() === 'Info to be sent') col = i + 1;
      });
    } catch (_) {}
    if (col > 0) {
      let row = 2;
      while (String(setup.getRange(row, col).getValue() || '').trim() !== '') row++;
      missing.forEach(function (v) { setup.getRange(row, col).setValue(v); row++; });
    }
  }
  const notes = _applyFormValidationsByName(formSheet);
  const finalList = _getSetupListByHeader('Info to be sent', INFO_TO_BE_SENT_VALUES);
  ui.alert('Info to be sent list now holds ' + finalList.length + ' values:\n' + finalList.join('\n') + (notes.length ? '\n\nNotes:\n' + notes.join('\n') : ''));
}

// --------------------------------------------------------------
//  SECTION 13 : SYNC THIS SHEET'S COLUMNS (BC, Nov 2, 2026)
//  Per-sheet FIELD MAP reconciliation, built at Luke's direction.
//  "Register field from selected cell" left the menu (its code
//  stays in the file, dormant and unreachable), and this replaces
//  that workflow for the "I changed a column on a lead sheet"
//  case. Run it while standing on the sheet you changed: it
//  finds headers on that sheet with no FIELD MAP mapping, asks
//  in a dialogue which CRM field each one belongs to (exact
//  match preselected, "Add as new CRM field" and "Skip for now"
//  always offered), writes each assignment as a live formula,
//  and converts any other typed values in that sheet's FIELD
//  MAP column to live formulas. Mapping only: no lead data, no
//  CRM data rows, no sync, no sends. The dialogue HTML lives in
//  its own project file 'SheetSyncDialogue' (never embedded in
//  the engine), and asks the engine for its data on load, the
//  same pattern as the BA email dialogue.
// --------------------------------------------------------------

const SYNC_CONTROL_HEADERS = ['ADD TO ACTIONS?', 'ADD TO CRM?', 'Routing Direction'];

/**
 * @function _syncLiveHeaders
 * @description The mappable headers of a sheet, in sheet order,
 * minus the control columns (checkbox / routing), which are
 * never mapped fields. Grid sheets read their header row;
 * the form Dashboard reads its live block fields.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet  the sheet to read
 * @returns {string[]}  header texts, trimmed, deduplicated
 */
function _syncLiveHeaders(sheet) {
  const reg = SHEET_REGISTRY[sheet.getName()];
  let headers;
  if (reg && reg.role === 'contributor-view') {
    const layout = _liveFormLayout(sheet);
    headers = [];
    layout.blocks.forEach(function (block) {
      block.fields.forEach(function (f) {
        const t = String(f || '').trim();
        if (t && headers.indexOf(t) < 0) headers.push(t);
      });
    });
  } else {
    headers = _readHeaderRow(sheet, reg ? reg.headerRow : 1)
      .filter(function (h) { return h !== ''; });
  }
  return headers.filter(function (h) { return SYNC_CONTROL_HEADERS.indexOf(h) < 0; });
}

/**
 * @function _syncFindFieldRow
 * @description Finds the FIELD MAP row for one CRM field, preferring
 * a row whose sheet cell is still blank (the right row to write
 * a new assignment into). Duplicate master values (e.g. the five
 * Notes* rows) resolve to the first blank one; when every row for
 * the field is already filled, that is reported, never overwritten.
 * @param {string[][]} fmValues  FIELD MAP data-range values (from FIELD_MAP_DATA_ROW)
 * @param {number} masterCol  0-based master column index
 * @param {number} sheetCol  0-based sheet column index
 * @param {string} field  CRM field name (trimmed)
 * @returns {Object}  { row: absolute sheet row or -1, status: 'blank'|'filled'|'missing' }
 */
function _syncFindFieldRow(fmValues, masterCol, sheetCol, field) {
  let filledRow = -1;
  for (let i = 0; i < fmValues.length; i++) {
    const master = String(fmValues[i][masterCol] || '').trim();
    if (master !== field) continue;
    if (String(fmValues[i][sheetCol] || '').trim() === '') {
      return { row: FIELD_MAP_DATA_ROW + i, status: 'blank' };
    }
    if (filledRow < 0) filledRow = FIELD_MAP_DATA_ROW + i;
  }
  if (filledRow >= 0) return { row: filledRow, status: 'filled' };
  return { row: -1, status: 'missing' };
}

/**
 * @function _syncSheetAnalysis
 * @description Analyses the sheet the operator is standing on
 * against its FIELD MAP column. Missed = headers on the sheet
 * that appear nowhere in that column (counted only from rows
 * with a real CRM field, so a value on a blank-master row never
 * counts as mapped). Stale = typed FIELD MAP values with no
 * matching live header (formula cells follow their header by
 * design, so they are never stale). Convertible = typed values
 * that do match a live header and can become live formulas.
 * @returns {Object}  analysis, or { error } when it cannot run
 */
function _syncSheetAnalysis() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getActiveSheet();
  if (!sheet) return { error: 'No active sheet. Open the sheet you changed and run this again.' };
  const sheetName = sheet.getName();
  if (sheetName === FIELD_MAP_SHEET) {
    return { error: 'Run this from the sheet you changed, not from FIELD MAP itself. Open a lead sheet (or CRM SYNC, or the Dashboard) and run it again.' };
  }
  if (sheetName === 'CRM') {
    return { error: 'CRM is the master list, not a source sheet. Run this from a lead sheet whose columns you changed.' };
  }
  const fmSheet = ss.getSheetByName(FIELD_MAP_SHEET);
  if (!fmSheet) return { error: 'FIELD MAP sheet not found.' };
  const grid = _readFieldMapGrid();
  if (!grid) return { error: 'FIELD MAP could not be read.' };
  const key = _fieldMapSheetKey(sheetName);
  const sheetCol = grid.sheetColMap[key];
  if (sheetCol === undefined) {
    return { error: "'" + sheetName + "' has no column in FIELD MAP yet. Add the sheet name to FIELD MAP row 1 by hand, then run this again." };
  }
  const masterCol = grid.masterCol;
  const lastRow = fmSheet.getLastRow();
  const lastCol = fmSheet.getLastColumn();
  if (lastRow < FIELD_MAP_DATA_ROW || lastCol < 1) {
    return { error: 'FIELD MAP has no data rows yet.' };
  }
  const nrows = lastRow - FIELD_MAP_DATA_ROW + 1;
  const values = fmSheet.getRange(FIELD_MAP_DATA_ROW, 1, nrows, lastCol).getValues();
  const formulas = fmSheet.getRange(FIELD_MAP_DATA_ROW, 1, nrows, lastCol).getFormulas();
  const crmFields = [];
  const mapped = {};
  const rowsInfo = [];
  values.forEach(function (row, i) {
    const master = String(row[masterCol] || '').trim();
    if (FIELD_MAP_ROLE_LABELS.indexOf(master) >= 0) return;
    const cellValue = String(row[sheetCol] || '').trim();
    const cellFormula = formulas[i][sheetCol] || '';
    if (master !== '') {
      if (crmFields.indexOf(master) < 0) crmFields.push(master);
      if (cellValue !== '') mapped[cellValue] = true;
    }
    rowsInfo.push({ row: FIELD_MAP_DATA_ROW + i, master: master, value: cellValue, formula: cellFormula });
  });
  const live = _syncLiveHeaders(sheet);
  const missed = live.filter(function (h) { return !mapped[h]; });
  const preselect = {};
  missed.forEach(function (h) { preselect[h] = crmFields.indexOf(h) >= 0 ? h : null; });
  const stale = rowsInfo
    .filter(function (r) { return r.formula === '' && r.value !== '' && live.indexOf(r.value) < 0; })
    .map(function (r) { return { master: r.master || '(no CRM field)', value: r.value, row: r.row }; });
  let convertibleCount = 0;
  const convertibleExamples = [];
  rowsInfo.forEach(function (r) {
    if (r.master === '' || r.formula !== '' || r.value === '') return;
    if (live.indexOf(r.value) >= 0) {
      convertibleCount++;
      if (convertibleExamples.length < 5) convertibleExamples.push(r.value);
    }
  });
  return {
    sheetName: sheetName,
    sheetColKey: key,
    sheetCol: sheetCol,
    missed: missed,
    crmFields: crmFields,
    preselect: preselect,
    stale: stale,
    convertibleCount: convertibleCount,
    convertibleExamples: convertibleExamples
  };
}

/**
 * @function _syncConvertTypedValues
 * @description Converts the typed (non-formula) values in one
 * sheet's FIELD MAP column into live formulas pointing at the
 * sheet's header cells. Rows with a blank master or the role
 * row are never touched; values with no matching live header
 * stay as typed values and are reported, never guessed.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet  the source sheet
 * @param {GoogleAppsScript.Spreadsheet.Sheet} fmSheet  the FIELD MAP sheet
 * @param {number} sheetCol  0-based FIELD MAP column index for the sheet
 * @returns {Object}  { converted, left, leftExamples }
 */
function _syncConvertTypedValues(sheet, fmSheet, sheetCol) {
  const sheetName = sheet.getName();
  const grid = _readFieldMapGrid();
  const masterCol = grid ? grid.masterCol : -1;
  const lastRow = fmSheet.getLastRow();
  const lastCol = fmSheet.getLastColumn();
  if (lastRow < FIELD_MAP_DATA_ROW || masterCol < 0) return { converted: 0, left: 0, leftExamples: [], convertedItems: [] };
  const nrows = lastRow - FIELD_MAP_DATA_ROW + 1;
  const values = fmSheet.getRange(FIELD_MAP_DATA_ROW, 1, nrows, lastCol).getValues();
  const formulas = fmSheet.getRange(FIELD_MAP_DATA_ROW, 1, nrows, lastCol).getFormulas();
  let converted = 0, left = 0;
  const leftExamples = [];
  const convertedItems = [];
  values.forEach(function (row, i) {
    const master = String(row[masterCol] || '').trim();
    if (master === '' || FIELD_MAP_ROLE_LABELS.indexOf(master) >= 0) return;
    const v = String(row[sheetCol] || '').trim();
    const f = formulas[i][sheetCol] || '';
    if (!v || f.charAt(0) === '=') return;
    const pos = _findSheetHeaderCell(sheetName, v);
    if (!pos) {
      left++;
      if (leftExamples.length < 5) leftExamples.push(master + ' / "' + v + '"');
      return;
    }
    fmSheet.getRange(FIELD_MAP_DATA_ROW + i, sheetCol + 1).setFormula('=' + _sheetCellRef(sheetName, pos.row, pos.col));
    convertedItems.push({ value: v, master: master });
    converted++;
  });
  return { converted: converted, left: left, leftExamples: leftExamples, convertedItems: convertedItems };
}

/**
 * @function _syncAssignExisting
 * @description Writes one assignment into an existing CRM field's
 * FIELD MAP row: the first row for that field whose sheet cell
 * is still blank. Never overwrites a filled cell.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} fmSheet  the FIELD MAP sheet
 * @param {number} masterCol  0-based master column index
 * @param {number} sheetCol  0-based sheet column index
 * @param {string} field  CRM field name (trimmed)
 * @param {string} formula  live formula to write
 * @returns {Object}  { status: 'assigned'|'filled'|'missing', row }
 */
function _syncAssignExisting(fmSheet, masterCol, sheetCol, field, formula) {
  const lastRow = fmSheet.getLastRow();
  const lastCol = fmSheet.getLastColumn();
  if (lastRow < FIELD_MAP_DATA_ROW) return { status: 'missing', row: -1 };
  const nrows = lastRow - FIELD_MAP_DATA_ROW + 1;
  const vals = fmSheet.getRange(FIELD_MAP_DATA_ROW, 1, nrows, lastCol).getValues();
  const found = _syncFindFieldRow(vals, masterCol, sheetCol, field);
  if (found.status === 'blank') {
    fmSheet.getRange(found.row, sheetCol + 1).setFormula(formula);
    return { status: 'assigned', row: found.row };
  }
  return { status: found.status, row: found.row };
}

/**
 * @function syncSheetColumns
 * @description Menu entry (Mapping actions > Sync this sheet's
 * columns). No missed headers and nothing to convert: reports
 * already-in-sync and changes nothing. Missed headers: opens
 * the SheetSyncDialogue. Only conversions pending: converts
 * them directly and reports, with no dialogue to click through.
 */
function syncSheetColumns() {
  const ui = SpreadsheetApp.getUi();
  const analysis = _syncSheetAnalysis();
  if (analysis.error) { ui.alert(analysis.error); return; }
  if (analysis.missed.length === 0 && analysis.convertibleCount === 0) {
    ui.alert("'" + analysis.sheetName + "' is already in sync: every header on the sheet is mapped in FIELD MAP, and every mapped value is already a live formula. Nothing changed.");
    return;
  }
  if (analysis.missed.length === 0) {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(analysis.sheetName);
    const fmSheet = ss.getSheetByName(FIELD_MAP_SHEET);
    const conv = _syncConvertTypedValues(sheet, fmSheet, analysis.sheetCol);
    let msg = '';
    if (conv.converted) {
      msg = 'Success — sync complete (no missed headers, so no dialogue was needed).\n\nConverted to live formulas:\n' +
        conv.convertedItems.map(function (it) { return it.value + ' → ' + it.master; }).join('\n');
    } else {
      msg = 'Nothing was synced.';
    }
    if (conv.left) msg += '\n\nLeft as typed values (no matching live header): ' + conv.leftExamples.join(', ');
    ui.alert(msg);
    return;
  }
  const html = HtmlService.createHtmlOutputFromFile('SheetSyncDialogue').setWidth(640).setHeight(700);
  ui.showModalDialog(html, 'Sync sheet columns');
}

/**
 * @function getSyncSheetData
 * @description Dialogue data for SheetSyncDialogue: the current
 * analysis for the active sheet (same shape as
 * _syncSheetAnalysis, minus the internal column index).
 * @returns {Object}  dialogue data, or { error }
 */
function getSyncSheetData() {
  const analysis = _syncSheetAnalysis();
  if (analysis.error) return { error: analysis.error };
  return {
    sheetName: analysis.sheetName,
    missed: analysis.missed,
    crmFields: analysis.crmFields,
    preselect: analysis.preselect,
    stale: analysis.stale,
    convertibleCount: analysis.convertibleCount
  };
}

/**
 * @function confirmSyncSheet
 * @description Applies the SheetSyncDialogue assignments. Each
 * assignment writes a live formula into FIELD MAP (existing
 * field: first blank row for that field; new field: CRM header
 * appended plus a new FIELD MAP row). Skips are honoured, never
 * forced. Afterwards, any other typed values in the sheet's
 * column are converted to live formulas. Closing the dialogue
 * without Confirm calls nothing and changes nothing. Returns
 * { message } for the result screen, or { error }.
 * @param {Object} payload  { sheetName, assignments: [{ header, choice }] }
 * @returns {Object}  { message } or { error }
 */
function confirmSyncSheet(payload) {
  try {
    if (!payload || typeof payload.sheetName !== 'string' || !Array.isArray(payload.assignments)) {
      return { error: 'Bad dialogue data. Nothing changed — close and run it again.' };
    }
    const sheetName = payload.sheetName;
    if (sheetName === FIELD_MAP_SHEET || sheetName === 'CRM') {
      return { error: 'That sheet cannot be synced this way. Nothing changed.' };
    }
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(sheetName);
    const fmSheet = ss.getSheetByName(FIELD_MAP_SHEET);
    const crmSheet = ss.getSheetByName('CRM');
    if (!sheet || !fmSheet || !crmSheet) return { error: 'A sheet is missing (sheet, FIELD MAP, or CRM). Nothing changed.' };
    const grid = _readFieldMapGrid();
    if (!grid) return { error: 'FIELD MAP could not be read. Nothing changed.' };
    const key = _fieldMapSheetKey(sheetName);
    const sheetCol = grid.sheetColMap[key];
    if (sheetCol === undefined) return { error: "'" + sheetName + "' has no column in FIELD MAP. Nothing changed." };
    const masterCol = grid.masterCol;
    const live = _syncLiveHeaders(sheet);
    const lastRow = fmSheet.getLastRow();
    const lastCol = fmSheet.getLastColumn();
    const crmFields0 = [];
    const mappedSet = {};
    if (lastRow >= FIELD_MAP_DATA_ROW) {
      const vals0 = fmSheet.getRange(FIELD_MAP_DATA_ROW, 1, lastRow - FIELD_MAP_DATA_ROW + 1, lastCol).getValues();
      vals0.forEach(function (row) {
        const master = String(row[masterCol] || '').trim();
        if (FIELD_MAP_ROLE_LABELS.indexOf(master) >= 0) return;
        if (master !== '') {
          if (crmFields0.indexOf(master) < 0) crmFields0.push(master);
          const cellValue = String(row[sheetCol] || '').trim();
          if (cellValue !== '') mappedSet[cellValue] = true;
        }
      });
    }
    const assigned = [], skipped = [];
    payload.assignments.forEach(function (a) {
      const header = String(a.header || '').trim();
      const choice = String(a.choice || '').trim();
      if (!header || choice === '__SKIP__' || choice === '') { skipped.push(header + ' (skipped)'); return; }
      if (live.indexOf(header) < 0) { skipped.push(header + ' (no longer on the sheet)'); return; }
      if (mappedSet[header]) { skipped.push(header + ' (already mapped)'); return; }
      const pos = _findSheetHeaderCell(sheetName, header);
      if (!pos) { skipped.push(header + ' (header cell not found)'); return; }
      const formula = '=' + _sheetCellRef(sheetName, pos.row, pos.col);
      if (choice === '__NEW__') {
        const crmHeaders = _readHeaderRow(crmSheet, 1);
        if (crmHeaders.indexOf(header) < 0) {
          const newCol = Math.max(crmSheet.getLastColumn(), crmHeaders.length) + 1;
          crmSheet.getRange(1, newCol).setValue(header).setFontWeight('bold');
          let fmRow = fmSheet.getLastRow() + 1;
          if (fmRow < FIELD_MAP_DATA_ROW) fmRow = FIELD_MAP_DATA_ROW;
          fmSheet.getRange(fmRow, masterCol + 1).setFormula('=' + _sheetCellRef('CRM', 1, newCol));
          fmSheet.getRange(fmRow, sheetCol + 1).setFormula(formula);
          assigned.push(header + ' → new CRM field "' + header + '"');
          mappedSet[header] = true;
          SpreadsheetApp.flush();
          return;
        }
        // Already a CRM header after all: fall through to the existing-field path.
        const res = _syncAssignExisting(fmSheet, masterCol, sheetCol, header, formula);
        if (res.status === 'assigned') { assigned.push(header + ' → ' + header); mappedSet[header] = true; SpreadsheetApp.flush(); }
        else if (res.status === 'filled') skipped.push(header + ' (' + header + ' is already mapped)');
        else skipped.push(header + ' (' + header + ' is not in FIELD MAP)');
        return;
      }
      if (crmFields0.indexOf(choice) < 0) { skipped.push(header + ' (' + choice + ' is not a CRM field)'); return; }
      const res = _syncAssignExisting(fmSheet, masterCol, sheetCol, choice, formula);
      if (res.status === 'assigned') { assigned.push(header + ' → ' + choice); mappedSet[header] = true; SpreadsheetApp.flush(); }
      else if (res.status === 'filled') skipped.push(header + ' (' + choice + ' is already mapped)');
      else skipped.push(header + ' (' + choice + ' is not in FIELD MAP)');
    });
    SpreadsheetApp.flush();
    const conv = _syncConvertTypedValues(sheet, fmSheet, sheetCol);
    let msg = '';
    if (assigned.length || conv.converted) msg = 'Success — sync complete.';
    else if (skipped.length || conv.left) msg = 'Nothing was synced.';
    if (assigned.length) msg += '\n\nAssigned:\n' + assigned.join('\n');
    if (conv.converted) msg += '\n\nConverted to live formulas:\n' + conv.convertedItems.map(function (it) { return it.value + ' → ' + it.master; }).join('\n');
    if (conv.left) msg += '\n\nLeft as typed values (no matching live header): ' + conv.leftExamples.join(', ');
    if (skipped.length) msg += '\n\nSkipped:\n' + skipped.join('\n');
    if (!assigned.length && !conv.converted && !skipped.length && !conv.left) msg = 'Nothing changed.';
    return { message: msg };
  } catch (e) {
    return { error: 'Sync failed: ' + e.message + '. Some assignments may already be written — check FIELD MAP before rerunning.' };
  }
}
