/**
 * @function _ssId_
 * @description ID of the spreadsheet this bound script belongs to; passed to every library call.
 * @returns {string} spreadsheet ID
 */
function _ssId_() { return SpreadsheetApp.getActiveSpreadsheet().getId(); }

/**
 * @function _readSettingsLocal_
 * @description Bound-local Settings read for simple onOpen, which runs in limited auth mode where library calls can fail; failures give an empty object rather than breaking the menu.
 * @returns {SettingsMap} map of setting key to value
 */
function _readSettingsLocal_() {
  /* Bound-local Settings read: simple onOpen runs in limited auth
   * mode where library calls can fail, leaving a setup-only menu. */
  /** @type {SettingsMap} */
  var out = {};
  try {
    var sh = SpreadsheetApp.getActiveSpreadsheet()
      .getSheetByName('Settings');
    if (!sh || sh.getLastRow() < 2) return out;
    sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues()
      .forEach(function (r) {
        var k = String(r[0] || '').trim();
        if (k) out[k] = String(r[1] == null ? '' : r[1]).trim();
      });
  } catch (e) {}
  return out;
}
/**
 * @function _settings_
 * @description Settings for menu building: local read first, library read as fallback when the local copy has no role yet; a non-object library return falls back to the local read.
 * @returns {SettingsMap} map of setting key to value
 */
function _settings_() {
  var local = _readSettingsLocal_();
  if (local['SHEET_ROLE']) return local;
  try {
    var fromLibrary = MSCRM.getSettings(_ssId_());
    if (fromLibrary && typeof fromLibrary === 'object' &&
        !Array.isArray(fromLibrary)) return fromLibrary;
    return local;
  } catch (e) { return local; }
}
/**
 * @function _firstRunKey_
 * @description UserProperties key recording that this person has completed setup for this document. Per-user storage means a new recipient has no flag even on a copy of a set-up sheet.
 * @param {string} spreadsheetId  ID of the spreadsheet
 * @returns {string} properties key for this document
 */
function _firstRunKey_(spreadsheetId) {
  return 'MSCRM_SETUP_DONE_' + spreadsheetId;
}
/**
 * @function _firstRunState_
 * @description Per-person first-run detection: firstRun is true when this user has no setup flag saved for this document. A properties failure reports firstRun false, so detection trouble can never trigger a wipe.
 * @returns {FirstRunState} { firstRun, setupComplete, role }
 */
function _firstRunState_() {
  var settings = _settings_();
  var firstRun = false;
  try {
    firstRun = !PropertiesService.getUserProperties()
      .getProperty(_firstRunKey_(_ssId_()));
  } catch (e) { firstRun = false; }
  return {
    firstRun: firstRun,
    setupComplete:
      String(settings['SETUP_COMPLETE'] || '').toUpperCase() === 'TRUE',
    role: String(settings['SHEET_ROLE'] || '')
  };
}
/**
 * @function _markSetupDone_
 * @description Records in UserProperties that this person has completed setup for this document, so later opens are normal and never wipe.
 * @param {string} [spreadsheetId]  document to mark (defaults to this sheet)
 * @returns {void}
 */
function _markSetupDone_(spreadsheetId) {
  try {
    PropertiesService.getUserProperties().setProperty(
      _firstRunKey_(spreadsheetId || _ssId_()),
      new Date().toISOString());
  } catch (e) {}
}
/**
 * @function _syncWelcome_
 * @description Shows and activates the Welcome landing sheet on first run for this person, hides it once set up. Failures are swallowed so opening the sheet never breaks.
 * @returns {void}
 */
function _syncWelcome_() {
  try {
    if (_firstRunState_().firstRun) {
      MSCRM.setTabVisibilityForFirstRun(_ssId_(), true);
    } else {
      // Flag present: leave sheet visibility as the owner left
      // it; only Welcome defaults to hidden.
      MSCRM.ensureWelcomeSheet(_ssId_(), false);
    }
  } catch (e) {}
}
/**
 * @function buildMenu_
 * @description Builds the role menu: slim regular menu per role (working / feeder / not set up yet), with force/automatic functions under a Maintenance submenu.
 * @param {SettingsMap} settings  Settings key/value map
 * @returns {string} the menu name used
 */
function buildMenu_(settings) {
  var ui = SpreadsheetApp.getUi();
  var role = String(settings['SHEET_ROLE'] || '').toLowerCase();
  var menuName = settings['MENU_NAME'] || 'CRM Menu';
  var menu = ui.createMenu(menuName);
  // Regular menu stays slim; force/automatic functions live
  // under Maintenance.
  var maintenance = ui.createMenu('Maintenance');
  if (role === 'working') {
    menu.addItem('Open calling sidebar', 'openSidebar')
      .addItem('Send a brand email\u2026', 'openEmailDialogue')
      .addItem('Connect a feeder sheet\u2026', 'openConnectFeeder')
      .addItem('Filter brand page\u2026', 'openFilterPrompt')
      .addSeparator()
      .addItem('Create new feeder sheet\u2026', 'openCreateFeeder')
      .addItem('Create new working sheet\u2026', 'openCreateWorking')
      .addSeparator()
      .addItem('Show Welcome page', 'openWelcome');
    maintenance
      .addItem('Prepare working sheet', 'menuPrepareWorking')
      .addItem('Rebuild dashboard form', 'menuRebuildDashboard')
      .addItem('Regenerate brand pages', 'menuRegenerate')
      .addItem('Update to current blueprint', 'menuUpdateBlueprint')
      .addItem('Setup / authorize\u2026', 'openSetup');
    menu.addSeparator().addSubMenu(maintenance);
  } else if (role === 'feeder') {
    menu.addItem('Compile leads', 'menuCompile')
      .addItem('Feeder status', 'menuFeederStatus')
      .addSeparator()
      .addItem('Create new working sheet\u2026', 'openCreateWorking')
      .addItem('Create new feeder sheet\u2026', 'openCreateFeeder')
      .addSeparator()
      .addItem('Show Welcome page', 'openWelcome');
    maintenance
      .addItem('Map source headers\u2026', 'openMapHeaders')
      .addItem('Prepare source sheets (checkboxes + status)',
        'menuPrepareFeeder')
      .addItem('Update to current blueprint', 'menuUpdateBlueprint')
      .addItem('Setup / authorize\u2026', 'openSetup');
    menu.addSeparator().addSubMenu(maintenance);
  } else {
    menu.addItem('Set up this sheet\u2026', 'openSetup')
      .addItem('Show Welcome page', 'openWelcome');
  }
  menu.addToUi();
  return menuName;
}
/**
 * @function onOpen
 * @description Simple onOpen trigger: builds the role menu and opens the setup dialogue by itself until setup completes (toast fallback when the dialogue cannot open).
 * @returns {void}
 */
function onOpen() {
  var settings = _settings_();
  var menuName = buildMenu_(settings);
  _syncWelcome_();
  if (String(settings['SETUP_COMPLETE'] || '').toUpperCase() !== 'TRUE' ||
      _firstRunState_().firstRun) {
    try { openSetup(); } catch (e) {
      try {
        SpreadsheetApp.getActiveSpreadsheet().toast(
          'MS-CRM needs setup: ' + menuName +
          ' \u2192 Set up this sheet\u2026', 'MS-CRM', 10);
      } catch (e2) {}
    }
  }
}

/* Installable onOpen trigger (full authorization): rebuilds the
 * role menu on every open and opens the setup dialogue by itself
 * until setup completes. Installed by apiAuthorize; kept after
 * setup so the menu is always the role menu. */
/**
 * @function onOpenInstallable
 * @description Installable onOpen trigger (full authorization, installed by apiAuthorize): rebuilds the role menu on every open, prepares the sheet for its role once setup is complete, and opens the setup dialogue by itself until then.
 * @returns {void}
 */
function onOpenInstallable() {
  var settings = _settings_();
  try { buildMenu_(settings); } catch (e) {}
  _syncWelcome_();
  if (String(settings['SHEET_ROLE'] || '').toLowerCase() ===
        'feeder' &&
      String(settings['SETUP_COMPLETE'] || '').toUpperCase() ===
        'TRUE') {
    try { MSCRM.prepareFeeder(_ssId_()); } catch (e) {}
  }
  if (String(settings['SHEET_ROLE'] || '').toLowerCase() ===
        'working' &&
      String(settings['SETUP_COMPLETE'] || '').toUpperCase() ===
        'TRUE') {
    try { MSCRM.prepareWorking(_ssId_()); } catch (e) {}
  }
  if (String(settings['SETUP_COMPLETE'] || '').toUpperCase() !== 'TRUE' ||
      _firstRunState_().firstRun) {
    try { openSetup(); } catch (e) {}
  }
}
/**
 * @function ensureSetupTrigger_
 * @description Installs the onOpenInstallable trigger when it is not already present.
 * @returns {void}
 */
function ensureSetupTrigger_() {
  var exists = ScriptApp.getProjectTriggers().some(function (t) {
    return t.getHandlerFunction() === 'onOpenInstallable';
  });
  if (!exists) {
    ScriptApp.newTrigger('onOpenInstallable')
      .forSpreadsheet(SpreadsheetApp.getActiveSpreadsheet())
      .onOpen().create();
  }
}
/**
 * @function removeSetupTrigger_
 * @description Deletes every onOpenInstallable trigger on this spreadsheet.
 * @returns {void}
 */
function removeSetupTrigger_() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'onOpenInstallable') {
      ScriptApp.deleteTrigger(t);
    }
  });
}

/**
 * @function onEdit
 * @description Simple onEdit trigger: forwards brand-page checkbox ticks to the library; never blocks editing on error.
 * @param {SheetsEditEvent} e  Apps Script edit event
 * @returns {void}
 */
function onEdit(e) {
  try {
    if (!e || !e.range) return;
    MSCRM.handleBrandPageEdit(_ssId_(),
      e.range.getSheet().getName(), e.range.getRow(),
      e.range.getColumn(), e.value === 'TRUE' || e.value === true);
  } catch (err) { /* never block editing */ }
}

/**
 * @function _dialog_
 * @description Opens an HTML file from this bound project as a modal dialogue.
 * @param {string} file  HTML file name in the bound project
 * @param {string} title  dialogue title
 * @param {number} [width]  dialogue width in px (default 520)
 * @param {number} [height]  dialogue height in px (default 560)
 * @returns {void}
 */
function _dialog_(file, title, width, height) {
  var html = HtmlService.createHtmlOutputFromFile(file)
    .setWidth(width || 520).setHeight(height || 560);
  SpreadsheetApp.getUi().showModalDialog(html, title);
}
/**
 * @function openSetup
 * @description Menu/dialogue opener: setup and authorization dialogue.
 * @returns {void}
 */
function openSetup() { _dialog_('SetupDialogue', 'Set up MS-CRM', 560, 640); }
/**
 * @function openEmailDialogue
 * @description Menu opener: send-a-brand-email dialogue (view/edit template text, add text after the header, full preview before sending).
 * @returns {void}
 */
function openEmailDialogue() {
  _dialog_('EmailDialogue', 'Send a brand email', 920, 720);
}
/**
 * @function openConnectFeeder
 * @description Menu opener: connect a feeder sheet to a brand page dialogue.
 * @returns {void}
 */
function openConnectFeeder() {
  _dialog_('ConnectFeederDialogue', 'Connect your feeder sheet', 520, 480);
}
/**
 * @function openCreateFeeder
 * @description Menu opener: create a new feeder sheet dialogue.
 * @returns {void}
 */
function openCreateFeeder() {
  _dialog_('CreateSheetDialogue', 'Create a feeder sheet', 520, 520);
}
/**
 * @function openCreateWorking
 * @description Menu opener: create a new working sheet dialogue.
 * @returns {void}
 */
function openCreateWorking() {
  _dialog_('CreateSheetDialogue', 'Create a working sheet', 520, 520);
}
/**
 * @function openFilterPrompt
 * @description Menu action: prompts for brand page, filter field (Lead Source / Industry / Status), and value, then applies the filter through the library.
 * @returns {void}
 */
function openFilterPrompt() {
  var ui = SpreadsheetApp.getUi();
  var brand = ui.prompt('Filter brand page',
    'Brand page name (one of your brands from Settings):',
    ui.ButtonSet.OK_CANCEL);
  if (brand.getSelectedButton() !== ui.Button.OK) return;
  var field = ui.prompt('Filter brand page',
    'Filter by: Lead Source, Industry, or Status (blank clears):',
    ui.ButtonSet.OK_CANCEL);
  if (field.getSelectedButton() !== ui.Button.OK) return;
  var value = '';
  if (field.getResponseText().trim()) {
    var v = ui.prompt('Filter brand page', 'Show only:',
      ui.ButtonSet.OK_CANCEL);
    if (v.getSelectedButton() !== ui.Button.OK) return;
    value = v.getResponseText().trim();
  }
  var res = MSCRM.filterBrandPage(_ssId_(),
    brand.getResponseText().trim(), field.getResponseText().trim(), value);
  ui.alert(res.ok ? 'Filter applied.' : /** @type {string} */ (res.message));
}
/**
 * @function menuCompile
 * @description Menu action: compiles feeder leads; when unmapped headers exist, opens the mapping dialogue first (compiling runs automatically once mappings are saved), otherwise compiles and reports counts.
 * @returns {void}
 */
function menuCompile() {
  // Unmatched headers? Open the mapping dialogue first; it
  // compiles automatically once mappings are saved.
  try {
    var state = MSCRM.getHeaderMappingState(_ssId_());
    var unmapped = [];
    state.tabs.forEach(function (t) {
      t.headers.forEach(function (h) {
        if (!h.mappedTo) unmapped.push(t.tab + ': ' + h.name);
      });
    });
    if (unmapped.length) {
      SpreadsheetApp.getUi().alert(
        unmapped.length + ' new header(s) are not mapped yet. ' +
        'Map them now \u2014 compiling runs automatically when ' +
        'you save.');
      openMapHeaders(true);
      return;
    }
  } catch (e) {}
  var res = MSCRM.compileLeads(_ssId_());
  SpreadsheetApp.getUi().alert(res.ok
    ? 'Compiled ' + res.compiled + ' new leads for ' + res.brand +
      '. Flagged: ' + res.flagged + '. Duplicates skipped: ' +
      res.skippedDuplicates + '.' +
      (res.newFields && res.newFields.length
        ? '\nNew fields added: ' + res.newFields.join(', ') + '.'
        : '')
    : /** @type {string} */ (res.message));
}
/**
 * @function menuFeederStatus
 * @description Menu action: shows feeder brand and Lead Compiler / Already Added / Flagged counts.
 * @returns {void}
 */
function menuFeederStatus() {
  var s = MSCRM.feederStatus(_ssId_());
  SpreadsheetApp.getUi().alert('Brand: ' + (s.brand || '(not set)') +
    '\nOn compiler: ' + s.compiler +
    '\nAlready Added: ' + s.alreadyAdded +
    '\nFlagged: ' + s.flagged);
}
/**
 * @function menuRegenerate
 * @description Menu action (Maintenance): regenerates brand pages and reports the brands ready.
 * @returns {void}
 */
function menuRegenerate() {
  var res = MSCRM.regenerateBrandPages(_ssId_());
  SpreadsheetApp.getUi().alert('Brand pages ready: ' +
    res.brands.join(', '));
}
/**
 * @function menuUpdateBlueprint
 * @description Menu action (Maintenance): additive update to the current blueprint and reports the result.
 * @returns {void}
 */
function menuUpdateBlueprint() {
  var res = MSCRM.updateToBlueprint(_ssId_());
  SpreadsheetApp.getUi().alert(res.ok
    ? 'Updated to blueprint ' + res.blueprint + ' (' + res.role + ').'
    : /** @type {string} */ (res.message));
}

/* Thin pass-throughs for dialogues / sidebar / web app. */
/**
 * @function openWelcome
 * @description Menu action: unhides and activates the Welcome page (tutorials/FAQs) without changing first-run state; it hides again on a later open once set up.
 * @returns {void}
 */
function openWelcome() {
  try { MSCRM.ensureWelcomeSheet(_ssId_(), true); } catch (e) {}
}
/**
 * @function apiAuthorize
 * @description Dialogue pass-through: authorize Google scopes through the library and install the setup trigger.
 * @returns {AuthorizeResult} library authorizeScopes result
 */
function apiAuthorize() {
  var res = MSCRM.authorizeScopes(_ssId_());
  try { ensureSetupTrigger_(); } catch (e) {}
  return res;
}
/**
 * @function apiGetSettings
 * @description Dialogue pass-through: current Settings key/value map.
 * @returns {SettingsMap} Settings map
 */
function apiGetSettings() { return MSCRM.getSettings(_ssId_()); }
/**
 * @function apiRunSetup
 * @description Dialogue pass-through: run first-open setup for a role, then ensure the setup trigger exists.
 * @param {SheetRole} role  'working' or 'feeder'
 * @param {SetupOptions} [opts]  setup options (brands, feederBrand, workingSheetUrl, wipe)
 * @returns {SetupResult} library runSetup result
 */
function apiRunSetup(role, opts) {
  var res = MSCRM.runSetup(_ssId_(), role, opts || {});
  _markSetupDone_();
  try { MSCRM.setTabVisibilityForFirstRun(_ssId_(), false); }
  catch (e) {}
  _syncWelcome_();
  try { ensureSetupTrigger_(); } catch (e) {}
  return res;
}
/**
 * @function apiFirstRunState
 * @description Dialogue pass-through: per-person first-run state for this document.
 * @returns {FirstRunState} { firstRun, setupComplete, role }
 */
function apiFirstRunState() { return _firstRunState_(); }
/**
 * @function apiClaimSheet
 * @description Dialogue pass-through: this sheet is already mine — record setup as done for this person without wiping or changing anything.
 * @returns {FirstRunState} state after claiming (firstRun false)
 */
function apiClaimSheet() {
  _markSetupDone_();
  try { MSCRM.setTabVisibilityForFirstRun(_ssId_(), false); }
  catch (e) {}
  _syncWelcome_();
  return _firstRunState_();
}
/**
 * @function apiConnectFeeder
 * @description Dialogue pass-through: connect a feeder URL to a brand page.
 * @param {string} brand  brand name
 * @param {string} url  feeder spreadsheet URL
 * @returns {ConnectFeederResult} library connectFeeder result
 */
function apiConnectFeeder(brand, url) {
  return MSCRM.connectFeeder(_ssId_(), brand, url);
}
/**
 * @function apiCreateSheet
 * @description Dialogue pass-through: create a new feeder/working sheet from this template.
 * @param {SheetRole} role  'working' or 'feeder'
 * @param {string} name  new spreadsheet name
 * @param {CreateSheetOptions} [opts]  creation options (brands, feederBrand)
 * @returns {CreateSheetResult} library createSheetFromTemplate result
 */
function apiCreateSheet(role, name, opts) {
  var res = MSCRM.createSheetFromTemplate(_ssId_(), role, name, opts || {});
  if (res && res.id) _markSetupDone_(res.id);
  return res;
}
/**
 * @function apiGetQueue
 * @description Sidebar/web-app pass-through: calling queue, brands, lists, and template keys.
 * @returns {QueueResult} library getQueue result
 */
function apiGetQueue() { return MSCRM.getQueue(_ssId_()); }
/**
 * @function apiSaveOutcome
 * @description Sidebar/web-app pass-through: save a call outcome to the master CRM.
 * @param {SaveOutcomePayload} payload  { record, notes, dashboardRow }
 * @returns {SaveOutcomeResult} library saveOutcome result
 */
function apiSaveOutcome(payload) {
  return MSCRM.saveOutcome(_ssId_(), payload);
}
/**
 * @function apiPrepareEmail
 * @description Sidebar/web-app pass-through: prepare a per-brand template email preview for a lead.
 * @param {string} brand  brand name
 * @param {string} key  template key
 * @param {LeadRecord} lead  lead record
 * @param {EmailOptions} [opts]  dialogue edits { editedText, addedText, subject }
 * @returns {PreparedEmail} library prepareEmail result
 */
function apiPrepareEmail(brand, key, lead, opts) {
  return MSCRM.prepareEmail(_ssId_(), brand, key, lead, opts);
}
/**
 * @function apiSendEmail
 * @description Sidebar/web-app pass-through: send a per-brand template email (duplicate-guarded by token).
 * @param {string} brand  brand name
 * @param {string} key  template key
 * @param {LeadRecord} lead  lead record
 * @param {string} token  duplicate-send guard token
 * @param {EmailOptions} [opts]  dialogue edits { editedText, addedText, subject }
 * @returns {SendEmailResult} library sendEmail result
 */
function apiSendEmail(brand, key, lead, token, opts) {
  return MSCRM.sendEmail(_ssId_(), brand, key, lead, token, opts);
}
/**
 * @function apiListAliases
 * @description Dialogue pass-through: Gmail Send-mail-as aliases on the account.
 * @returns {string[]} alias email addresses
 */
function apiListAliases() { return MSCRM.listAliases(); }
/**
 * @function apiCompile
 * @description Dialogue pass-through: compile feeder leads into the Lead Compiler.
 * @returns {CompileResult} library compileLeads result
 */
function apiCompile() { return MSCRM.compileLeads(_ssId_()); }

/* Editor-runnable setup (bypasses dialogue RPC): run this from the
 * Apps Script editor if google.script.run calls fail (HTTP 404). */
/**
 * @function setupWorkingFromEditor
 * @description Editor-runnable working-sheet setup bypassing dialogue RPC, keeping whatever brands are already in the USER_BRANDS setting; run from the Apps Script editor if google.script.run calls fail (HTTP 404).
 * @returns {SetupResult} library runSetup result
 */
function setupWorkingFromEditor() {
  /** @type {SettingsMap} */
  var settings = {};
  try { settings = apiGetSettings(); } catch (e) {}
  return apiRunSetup('working',
    { brands: settings['USER_BRANDS'] || '' });
}

/**
 * @function openMapHeaders
 * @description Opens the Map source headers dialogue as a template, optionally flagging it to compile automatically after mappings are saved.
 * @param {boolean} [autoCompile]  compile right after Save when true
 * @returns {void}
 */
function openMapHeaders(autoCompile) {
  // HtmlTemplate is a property bag: dialogue code reads tpl.autoCompile.
  var tpl = /** @type {any} */ (HtmlService.createTemplateFromFile('MapHeadersDialogue'));
  tpl.autoCompile = autoCompile === true;
  SpreadsheetApp.getUi().showModalDialog(
    tpl.evaluate().setWidth(560).setHeight(620),
    'Map source headers');
}
/**
 * @function apiHeaderMappingState
 * @description Dialogue pass-through: source headers, current mappings, and suggestions for the mapping dialogue.
 * @returns {HeaderMappingState} library getHeaderMappingState result
 */
function apiHeaderMappingState() {
  return MSCRM.getHeaderMappingState(_ssId_());
}
/**
 * @function apiSaveHeaderMappings
 * @description Dialogue pass-through: save owner-chosen header mappings to the Field Map.
 * @param {FieldMapping[]} mappings  [{ sheet, sourceField, crmField }]
 * @returns {SaveMappingsResult} library saveHeaderMappings result
 */
function apiSaveHeaderMappings(mappings) {
  return MSCRM.saveHeaderMappings(_ssId_(), mappings);
}

/**
 * @function menuPrepareFeeder
 * @description Menu action (Maintenance): prepares feeder source sheets (Import? checkboxes + Status) and explains the tick-then-compile flow.
 * @returns {void}
 */
function menuPrepareFeeder() {
  MSCRM.prepareFeeder(_ssId_());
  SpreadsheetApp.getUi().alert(
    'Source sheets prepared: Import? checkboxes in column A, ' +
    'Status in column B. Tick the leads you want, then ' +
    'Compile leads.');
}

/**
 * @function menuPrepareWorking
 * @description Menu action (Maintenance): prepares the working sheet and points at the Dashboard Header Location table in Settings.
 * @returns {void}
 */
function menuPrepareWorking() {
  MSCRM.prepareWorking(_ssId_());
  SpreadsheetApp.getUi().alert(
    'Working sheet prepared. Dashboard Header Location table ' +
    'is in Settings at AD:AF.');
}

/**
 * @function menuRebuildDashboard
 * @description Menu action (Maintenance): rebuilds the Action Dashboard form from the Dashboard Header Location table and reports placed/skipped fields and the queue start row.
 * @returns {void}
 */
function menuRebuildDashboard() {
  var res = MSCRM.rebuildDashboardForm(_ssId_());
  SpreadsheetApp.getUi().alert(res.ok
    ? 'Dashboard form rebuilt: ' + res.placed + ' fields placed' +
      (res.skipped && res.skipped.length
        ? ' (skipped, no cell location: ' +
          res.skipped.join(', ') + ')' : '') +
      '. Call queue starts at row ' + res.queueRow + '.'
    : 'No Dashboard Header Location table found in Settings.');
}
