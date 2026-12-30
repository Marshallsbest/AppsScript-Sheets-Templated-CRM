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
 * @function _roleFromSettings_
 * @description Resolves this spreadsheet's role. Settings SHEET_ROLE is the record — designated at creation, so renaming the spreadsheet never changes its role — and a valid value always wins. Only when it is missing or invalid does the title act as a backup (Luke, Dec 22): a title containing "Feeder" (any case) infers feeder, writes it into the settings map in hand, and stamps SHEET_ROLE=feeder back into Settings so the record exists from then on.
 * @param {SettingsMap} settings  Settings key/value map, mutated when the role is inferred
 * @returns {string} 'working', 'feeder', or empty string
 */
function _roleFromSettings_(settings) {
  var role = String(settings['SHEET_ROLE'] || '')
    .trim().toLowerCase();
  if (role === 'working' || role === 'feeder') return role;
  var title = '';
  try {
    title = SpreadsheetApp.getActiveSpreadsheet().getName();
  } catch (e) {}
  if (/feeder/i.test(String(title || ''))) {
    settings['SHEET_ROLE'] = 'feeder';
    try { MSCRM.setSetting(_ssId_(), 'SHEET_ROLE', 'feeder'); }
    catch (e) {}
    return 'feeder';
  }
  return '';
}
/**
 * @function _settings_
 * @description Settings for menu building: local read first, library read as fallback when the local copy has no valid role yet; a non-object library return falls back to the local read. The role is resolved through _roleFromSettings_, so a missing/invalid SHEET_ROLE on a spreadsheet titled "... Feeder" still builds the feeder menu and stamps the setting.
 * @returns {SettingsMap} map of setting key to value
 */
function _settings_() {
  var local = _readSettingsLocal_();
  if (_roleFromSettings_(local)) return local;
  try {
    var fromLibrary = MSCRM.getSettings(_ssId_());
    if (fromLibrary && typeof fromLibrary === 'object' &&
        !Array.isArray(fromLibrary)) {
      _roleFromSettings_(fromLibrary);
      return fromLibrary;
    }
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
 * @description First-run detection for setup staging: firstRun is true when this user has no setup flag saved for this document OR the spreadsheet itself is stamped SETUP_COMPLETE=FALSE (reset / not yet set up), whichever applies — so after a reset the setup dialogue starts blank (no saved brands pre-filled) even if the personal flag still reads set. Exception (Luke, Dec 22): a feeder created through Add a feeder arrives already set up for its creator — FEEDER_BRAND set and connected back to its working spreadsheet (WORKING_SHEET_URL set) counts as set up, never first-run, so no setup toast/dialogue and the operational feeder menu shows. A properties failure alone never reports first-run on a set-up spreadsheet, so detection trouble can never trigger a wipe.
 * @param {SettingsMap} [knownSettings]  settings already read, to avoid a second read
 * @returns {FirstRunState} { firstRun, setupComplete, role }
 */
function _firstRunState_(knownSettings) {
  var settings = knownSettings || _settings_();
  var flagAbsent = false;
  try {
    flagAbsent = !PropertiesService.getUserProperties()
      .getProperty(_firstRunKey_(_ssId_()));
  } catch (e) { flagAbsent = false; }
  var setupComplete =
    String(settings['SETUP_COMPLETE'] || '').toUpperCase() === 'TRUE';
  var stampedIncomplete =
    String(settings['SETUP_COMPLETE'] || '').toUpperCase() === 'FALSE';
  // Created-feeder migration: brand set + connected to its
  // working spreadsheet = already set up for the creator,
  // whatever the flag/stamp say (older copies can carry
  // SETUP_COMPLETE=FALSE and no personal flag).
  var connectedFeeder =
    _roleFromSettings_(settings) === 'feeder' &&
    !!String(settings['FEEDER_BRAND'] || '').trim() &&
    !!String(settings['WORKING_SHEET_URL'] || '').trim();
  return {
    firstRun: !connectedFeeder && (flagAbsent || stampedIncomplete),
    setupComplete: setupComplete || connectedFeeder,
    role: _roleFromSettings_(settings)
  };
}
/**
 * @function _setupFlagAbsent_
 * @description True only when the UserProperties read succeeds and this person definitively has no setup flag for this document. A throwing read reports false (unknown), so a genuine claimed user whose flag cannot be read is never treated as first-run by the stale-reset self-heal.
 * @returns {boolean} whether the setup flag is definitively absent
 */
function _setupFlagAbsent_() {
  try {
    return !PropertiesService.getUserProperties()
      .getProperty(_firstRunKey_(_ssId_()));
  } catch (e) { return false; }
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
 * @function _clearSetupDone_
 * @description Clears this person's setup flag for this document (testing reset), so the next open behaves as a first run again. Deletes only the UserProperties flag; no sheet data is touched.
 * @returns {void}
 */
function _clearSetupDone_() {
  PropertiesService.getUserProperties()
    .deleteProperty(_firstRunKey_(_ssId_()));
}
/**
 * @function _feederKeyPrefix_
 * @description UserProperties key prefix for feeder spreadsheet IDs this person created/connected from this working spreadsheet, keyed by working spreadsheet ID then brand. Settings AB:AC remains the shared record; these properties are the per-person signal.
 * @param {string} [spreadsheetId]  working spreadsheet ID (defaults to this sheet)
 * @returns {string} properties key prefix
 */
function _feederKeyPrefix_(spreadsheetId) {
  return 'MSCRM_FEEDER_' + (spreadsheetId || _ssId_()) + '_';
}
/**
 * @function _feederKey_
 * @description UserProperties key for one brand's feeder spreadsheet ID, keyed by working spreadsheet ID + brand.
 * @param {string} brand  brand name (blank becomes 'feeder')
 * @param {string} [spreadsheetId]  working spreadsheet ID (defaults to this sheet)
 * @returns {string} properties key for that brand's feeder
 */
function _feederKey_(brand, spreadsheetId) {
  return _feederKeyPrefix_(spreadsheetId) +
    encodeURIComponent(String(brand || '').trim() || 'feeder');
}
/**
 * @function _spreadsheetIdFromUrl_
 * @description Extracts a spreadsheet ID from a Sheets URL, or returns the value itself when it already looks like a bare ID; empty when neither.
 * @param {string} url  spreadsheet URL or ID
 * @returns {string} spreadsheet ID or empty string
 */
function _spreadsheetIdFromUrl_(url) {
  var text = String(url || '').trim();
  var m = text.match(/\/d\/([A-Za-z0-9_-]+)/);
  if (m) return m[1];
  return /^[A-Za-z0-9_-]+$/.test(text) ? text : '';
}
/**
 * @function _rememberFeeder_
 * @description Records a feeder spreadsheet ID in this person's UserProperties, keyed by working spreadsheet ID + brand, when a feeder is created or connected. Failures are swallowed; Settings AB:AC remains the shared record.
 * @param {string} brand  brand name
 * @param {string} feederIdOrUrl  feeder spreadsheet ID or URL
 * @returns {void}
 */
function _rememberFeeder_(brand, feederIdOrUrl) {
  var id = _spreadsheetIdFromUrl_(feederIdOrUrl);
  if (!id) return;
  try {
    PropertiesService.getUserProperties()
      .setProperty(_feederKey_(brand), id);
  } catch (e) {}
}
/**
 * @function _hasRememberedFeeder_
 * @description True when this person's UserProperties hold at least one feeder spreadsheet ID for this working spreadsheet. A properties failure reports false.
 * @returns {boolean} whether a feeder ID is remembered for this person
 */
function _hasRememberedFeeder_() {
  try {
    var props = PropertiesService.getUserProperties()
      .getProperties();
    var prefix = _feederKeyPrefix_();
    return Object.keys(props).some(function (k) {
      return k.indexOf(prefix) === 0 && !!props[k];
    });
  } catch (e) { return false; }
}
/**
 * @function _forgetFeeders_
 * @description Deletes every remembered feeder spreadsheet ID for this working spreadsheet from this person's UserProperties (reset disconnects all feeders). Failures are swallowed.
 * @returns {void}
 */
function _forgetFeeders_() {
  try {
    var props = PropertiesService.getUserProperties();
    var prefix = _feederKeyPrefix_();
    Object.keys(props.getProperties()).forEach(function (k) {
      if (k.indexOf(prefix) === 0) props.deleteProperty(k);
    });
  } catch (e) {}
}
/**
 * @function _forgetFeeder_
 * @description Deletes one brand's remembered feeder spreadsheet ID from this person's UserProperties (disconnecting that feeder). Other brands' remembered IDs stay. Failures are swallowed; Settings AB:AC remains the shared record.
 * @param {string} brand  brand whose remembered feeder ID to forget
 * @returns {void}
 */
function _forgetFeeder_(brand) {
  try {
    PropertiesService.getUserProperties()
      .deleteProperty(_feederKey_(brand));
  } catch (e) {}
}
/**
 * @function _hasFeeder_
 * @description Feeder-exists signal for menu staging and the Getting Started guide rule: this person's remembered feeder IDs (UserProperties) OR the shared Settings AB:AC record via the library. Either one counts.
 * @returns {boolean} whether a feeder spreadsheet exists
 */
function _hasFeeder_() {
  if (_hasRememberedFeeder_()) return true;
  try { return !!MSCRM.hasConnectedFeeder(_ssId_()); }
  catch (e) { return false; }
}
/**
 * @function _healStaleResetState_
 * @description Self-heals on open. Created feeder first: a feeder with FEEDER_BRAND set and connected back to its working spreadsheet (WORKING_SHEET_URL set) arrives already set up for its creator (Luke, Dec 22) — stamp SETUP_COMPLETE TRUE and record this person's setup flag, so no setup toast/dialogue ever shows on it and the operational feeder menu builds. Then the pre-v34 reset state: the personal setup flag was cleared and every feeder disconnected, but SETUP_COMPLETE was never stamped FALSE, so staging landed on the feeder-only menu with every sheet visible (Luke, Dec 22). When the flag is definitively absent (read succeeds, no flag — never on a throwing read, so a claimed user is not locked out) AND no feeder is connected (none remembered for this person and the Settings record definitively empty — a throwing library check also blocks the heal), stamp SETUP_COMPLETE FALSE in Settings and in the settings map in hand, so the menu built next is setup-only and _syncWelcome_ hides every sheet behind Getting Started. A set-up spreadsheet with a feeder connected is untouched: a new person's first run there still goes through the setup dialogue without un-completing the owner's setup.
 * @param {SettingsMap} settings  Settings key/value map, mutated when healed
 * @returns {SettingsMap} the settings map to build the menu from
 */
function _healStaleResetState_(settings) {
  try {
    if (_roleFromSettings_(settings) === 'feeder' &&
        String(settings['FEEDER_BRAND'] || '').trim() &&
        String(settings['WORKING_SHEET_URL'] || '').trim()) {
      if (String(settings['SETUP_COMPLETE'] || '')
            .toUpperCase() !== 'TRUE') {
        try { MSCRM.setSetting(_ssId_(), 'SETUP_COMPLETE', 'TRUE'); }
        catch (e) {}
        settings['SETUP_COMPLETE'] = 'TRUE';
      }
      _markSetupDone_();
      return settings;
    }
    if (String(settings['SETUP_COMPLETE'] || '')
          .toUpperCase() !== 'TRUE') return settings;
    if (!_setupFlagAbsent_()) return settings;
    if (_hasRememberedFeeder_()) return settings;
    var connected;
    try { connected = MSCRM.hasConnectedFeeder(_ssId_()); }
    catch (e) { return settings; }
    if (connected) return settings;
    try { MSCRM.setSetting(_ssId_(), 'SETUP_COMPLETE', 'FALSE'); }
    catch (e) {}
    settings['SETUP_COMPLETE'] = 'FALSE';
  } catch (e) {}
  return settings;
}
/**
 * @function _syncWelcome_
 * @description Shows and activates the Getting Started landing sheet on first run for this person; after setup/claim it stays visible as the guide until the first feeder spreadsheet exists, then hides. Failures are swallowed so opening the sheet never breaks.
 * @returns {void}
 */
function _syncWelcome_() {
  try {
    var settings = _settings_();
    if (_firstRunState_(settings).firstRun) {
      MSCRM.setTabVisibilityForFirstRun(_ssId_(), true);
    } else if (SpreadsheetApp.getActiveSpreadsheet()
        .getSheetByName('Getting Started') &&
        SpreadsheetApp.getActiveSpreadsheet()
        .getSheets().every(function (sh) {
          return sh.getName() === 'Getting Started' ||
            sh.isSheetHidden();
        })) {
      // Self-heal the v23 claim bug: flag recorded but every
      // role sheet still hidden behind Getting Started.
      // Expose them (guide then follows the feeder rule).
      MSCRM.setTabVisibilityForFirstRun(_ssId_(), false);
    } else {
      // Flag present: leave other sheets as the owner left
      // them. Getting Started stays visible as guide until the
      // first feeder spreadsheet exists, then hides; showing
      // it never steals focus from the sheet being opened.
      var role = _roleFromSettings_(settings);
      var keepGuide = role !== 'feeder' &&
        !_hasFeeder_();
      MSCRM.ensureWelcomeSheet(_ssId_(), keepGuide, false);
    }
  } catch (e) {}
}
/**
 * @function buildMenu_
 * @description Builds the staged menu. First run for this person: only setup and the Getting Started page. Working spreadsheet after setup/claim but before any feeder exists: only Add a feeder spreadsheet\u2026 (one dialogue: create new or connect existing), Your details\u2026 and Show Getting Started page — nothing else is usable until a feeder is done. Once a feeder exists (remembered in UserProperties or recorded in Settings AB:AC) the full menu appears, sorted: operational items top-level (Open calling sidebar, Send email\u2026, the Build or edit email templates submenu — Templates\u2026 / Footers\u2026 / Call to actions\u2026 designers, designing kept separate from sending, Luke Dec 24 — Your details\u2026, Show Getting Started page), manual/maintenance items under Maintenance (Add a feeder spreadsheet\u2026, Filter brand page\u2026, Create new working spreadsheet\u2026, force functions). Feeder menu likewise: Compile leads top-level, manual items under Maintenance.
 * @param {SettingsMap} settings  Settings key/value map
 * @returns {string} the menu name used
 */
function buildMenu_(settings) {
  var ui = SpreadsheetApp.getUi();
  var role = _roleFromSettings_(settings);
  var menuName = settings['MENU_NAME'] || 'CRM Menu';
  var menu = ui.createMenu(menuName);
  // Setup-only while first run is pending for this person OR
  // the spreadsheet itself is marked setup-incomplete (reset
  // stamps SETUP_COMPLETE FALSE). The Settings stamp keeps the
  // staging right even if the per-person flag read is stale or
  // throws (simple-trigger limited auth), which otherwise left
  // a feeder-only menu after reset (Luke, Dec 22).
  if (_firstRunState_(settings).firstRun) {
    menu.addItem('Set up this spreadsheet\u2026', 'openSetup')
      .addItem('Show Getting Started page', 'openWelcome');
    menu.addToUi();
    return menuName;
  }
  var maintenance = ui.createMenu('Maintenance');
  if (role === 'working' && !_hasFeeder_()) {
    // Set up, but no feeder yet: building/connecting the
    // first feeder is the only job, so it is the only menu.
    menu.addItem('Add a feeder spreadsheet\u2026', 'openAddFeeder')
      .addItem('Your details\u2026', 'openYourDetails')
      .addItem('Settings\u2026', 'openSettings')
      .addItem('Watch the tutorial', 'menuWatchTutorial')
      .addSeparator()
      .addItem('Show Getting Started page', 'openWelcome');
  } else if (role === 'working') {
    var emailTemplates = ui.createMenu(
      'Build or edit email templates')
      .addItem('Templates\u2026', 'menuTemplates')
      .addItem('Footers\u2026', 'menuDesignFooter')
      .addItem('Call to actions\u2026', 'menuCallToActions');
    menu.addItem('Today & pipeline\u2026', 'openToday')
      .addItem('Open calling sidebar', 'openSidebar')
      .addItem('Log call time', 'menuLogCallTime')
      .addItem('Send email\u2026', 'openEmailDialogue')
      .addSubMenu(emailTemplates)
      .addItem('Your details\u2026', 'openYourDetails')
      .addItem('Settings\u2026', 'openSettings')
      .addItem('Watch the tutorial', 'menuWatchTutorial')
      .addSeparator()
      .addItem('Show Getting Started page', 'openWelcome');
    maintenance
      .addItem('Add a feeder spreadsheet\u2026', 'openAddFeeder')
      .addItem('Disconnect a feeder spreadsheet\u2026',
        'menuDisconnectFeeder')
      .addItem('Filter brand page\u2026', 'openFilterPrompt')
      .addItem('Create new working spreadsheet\u2026', 'openCreateWorking')
      .addSeparator()
      .addItem('Create email template files\u2026',
        'menuCreateTemplateFiles')
      .addItem('Prepare working spreadsheet', 'menuPrepareWorking')
      .addItem('Rebuild dashboard form', 'menuRebuildDashboard')
      .addItem('Regenerate brand pages', 'menuRegenerate')
      .addItem('Update to current blueprint', 'menuUpdateBlueprint')
      .addItem('Setup / authorize\u2026', 'openSetup')
      .addItem('Reset first-run (testing)\u2026',
        'menuResetFirstRun');
    menu.addSeparator().addSubMenu(maintenance);
  } else if (role === 'feeder') {
    menu.addItem('Compile leads', 'menuCompile')
      .addItem('Add a lead sheet\u2026', 'menuAddLeadSheet')
      .addItem('Feeder status', 'menuFeederStatus')
      .addItem('Watch the tutorial', 'menuWatchTutorial')
      .addSeparator()
      .addItem('Show Getting Started page', 'openWelcome');
    maintenance
      .addItem('Map source headers\u2026', 'openMapHeaders')
      .addItem('Prepare source sheets (checkboxes + status)',
        'menuPrepareFeeder')
      .addItem('Create new working spreadsheet\u2026', 'openCreateWorking')
      .addItem('Add a feeder spreadsheet\u2026', 'openAddFeeder')
      .addSeparator()
      .addItem('Update to current blueprint', 'menuUpdateBlueprint')
      .addItem('Setup / authorize\u2026', 'openSetup')
      .addItem('Reset first-run (testing)\u2026',
        'menuResetFirstRun');
    menu.addSeparator().addSubMenu(maintenance);
  } else {
    menu.addItem('Set up this spreadsheet\u2026', 'openSetup')
      .addItem('Show Getting Started page', 'openWelcome');
  }
  menu.addToUi();
  return menuName;
}
/**
 * @function onOpen
 * @description Simple onOpen trigger: self-heals a stale pre-v34 reset state, builds the role menu and opens the setup dialogue by itself until setup completes (toast fallback when the dialogue cannot open).
 * @returns {void}
 */
function onOpen() {
  var settings = _healStaleResetState_(_settings_());
  var menuName = buildMenu_(settings);
  _syncWelcome_();
  if (_firstRunState_(settings).firstRun) {
    try { openSetup(); } catch (e) {
      try {
        SpreadsheetApp.getActiveSpreadsheet().toast(
          'MS-CRM needs setup: ' + menuName +
          ' \u2192 Set up this spreadsheet\u2026', 'MS-CRM', 10);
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
 * @description Installable onOpen trigger (full authorization, installed by apiAuthorize): self-heals a stale pre-v34 reset state, rebuilds the role menu on every open, prepares the sheet for its role once setup is complete, and opens the setup dialogue by itself until then.
 * @returns {void}
 */
function onOpenInstallable() {
  var settings = _healStaleResetState_(_settings_());
  // Authorized context: make sure the installable edit trigger
  // exists (brand-page ticks need full authorization — Luke,
  // Dec 22). Self-heals on the next open after an update.
  try { ensureEditTrigger_(); } catch (e) {}
  try { buildMenu_(settings); } catch (e) {}
  _syncWelcome_();
  if (_roleFromSettings_(settings) === 'feeder' &&
      String(settings['SETUP_COMPLETE'] || '').toUpperCase() ===
        'TRUE') {
    try { MSCRM.prepareFeeder(_ssId_()); } catch (e) {}
  }
  if (_roleFromSettings_(settings) === 'working' &&
      String(settings['SETUP_COMPLETE'] || '').toUpperCase() ===
        'TRUE') {
    try { MSCRM.prepareWorking(_ssId_()); } catch (e) {}
    try { MSCRM.warmCaches(_ssId_()); } catch (e) {}
    // Already-ticked sweep: a tick that could not transfer at
    // click time still lands on open (Luke, Dec 22).
    try {
      var swept = MSCRM.takeTickedLeads(_ssId_());
      if (swept && swept.taken) {
        SpreadsheetApp.getActiveSpreadsheet().toast(
          swept.taken + ' ticked lead(s) moved to the Action ' +
          'Dashboard queue: ' +
          swept.customerNumbers.join(', '), 'MS-CRM', 10);
      }
    } catch (e) {}
  }
  if (_firstRunState_(settings).firstRun) {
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
 * @function ensureEditTrigger_
 * @description Installs the onEditInstallable trigger when it is not already present. Brand-page ticks must run authorized: the old simple onEdit trigger could not open spreadsheets by ID, so every tick died silently before transferring (Luke, Dec 22).
 * @returns {void}
 */
function ensureEditTrigger_() {
  var exists = ScriptApp.getProjectTriggers().some(function (t) {
    return t.getHandlerFunction() === 'onEditInstallable';
  });
  if (!exists) {
    ScriptApp.newTrigger('onEditInstallable')
      .forSpreadsheet(SpreadsheetApp.getActiveSpreadsheet())
      .onEdit().create();
  }
}
/**
 * @function removeSetupTrigger_
 * @description Deletes every onOpenInstallable and onEditInstallable trigger on this spreadsheet.
 * @returns {void}
 */
function removeSetupTrigger_() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'onOpenInstallable' ||
        t.getHandlerFunction() === 'onEditInstallable') {
      ScriptApp.deleteTrigger(t);
    }
  });
}

/**
 * @function onEditInstallable
 * @description Installable onEdit trigger (full authorization, installed by ensureEditTrigger_): forwards brand-page checkbox ticks to the library, confirms the transfer by toast, and toasts the failure instead of swallowing it — the old simple onEdit trigger ran unauthorized, died opening spreadsheets by ID, and ticks silently never transferred (Luke, Dec 22). There is deliberately no simple onEdit handler, so a tick can never double-fire.
 * @param {SheetsEditEvent} e  Apps Script edit event
 * @returns {void}
 */
function onEditInstallable(e) {
  try {
    if (!e || !e.range) return;
    var sheetName = e.range.getSheet().getName();
    if (sheetName === 'Action Dashboard') {
      // Form value edits write back to the queued lead.
      // Checkbox edits arrive as 'TRUE'/'FALSE' strings.
      var dashValue = e.value === 'TRUE' ? true
        : e.value === 'FALSE' ? false
        : /** @type {CellValue} */ (e.value);
      var dashRes = MSCRM.handleDashboardFormEdit(_ssId_(),
        e.range.getRow(), e.range.getColumn(), dashValue);
      if (dashRes && dashRes.loggedCallTime) {
        SpreadsheetApp.getActiveSpreadsheet().toast(
          'Call time logged.', 'MS-CRM', 5);
      }
      // Info to be sent picked (Luke, Dec 25): open the wide
      // designer send editor preview-only, straight from the
      // dropdown selection. Outcome recorded in the
      // LAST_EDITOR_OPEN_RESULT user property for diagnosis;
      // if Google blocks dialogue UI from this trigger
      // context, fall back to a toast naming the menu path
      // (no dashboard button — Luke removed it Dec 27).
      if (dashRes && dashRes.infoSelected) {
        try {
          openEmailDialogue();
          PropertiesService.getUserProperties().setProperty(
            'LAST_EDITOR_OPEN_RESULT',
            new Date().toISOString() + ' opened: ' +
            dashRes.infoSelected);
        } catch (openErr) {
          var why = openErr && /** @type {Error} */ (openErr).message ?
            /** @type {Error} */ (openErr).message :
            String(openErr);
          try {
            PropertiesService.getUserProperties().setProperty(
              'LAST_EDITOR_OPEN_RESULT',
              new Date().toISOString() + ' blocked: ' + why);
          } catch (e3) {}
          SpreadsheetApp.getActiveSpreadsheet().toast(
            dashRes.infoSelected + ' selected. Open CRM ' +
            'Menu \u2192 Send email\u2026 for the email editor.',
            'MS-CRM', 10);
        }
      }
      return;
    }
    var res = MSCRM.handleBrandPageEdit(_ssId_(),
      sheetName, e.range.getRow(),
      e.range.getColumn(), e.value === 'TRUE' || e.value === true);
    if (res && res.ok) {
      SpreadsheetApp.getActiveSpreadsheet().toast(
        'Lead ' + res.customerNumber + ' moved to the Action ' +
        'Dashboard queue.', 'MS-CRM', 5);
    }
  } catch (err) {
    try {
      SpreadsheetApp.getActiveSpreadsheet().toast(
        'Lead transfer failed: ' +
        (err && /** @type {Error} */ (err).message ?
          /** @type {Error} */ (err).message : err) +
        ' The tick stays on the brand page; reopening the ' +
        'spreadsheet retries it.', 'MS-CRM', 10);
    } catch (e2) {}
  }
}

/**
 * @function _dialog_
 * @description Opens an HTML file from this bound project as a modal dialogue.
 * @param {string} file  HTML file name in the bound project
 * @param {string} title  dialogue title
 * @param {number} [width]  dialogue width in px (default 520)
 * @param {number} [height]  dialogue height in px (default 560)
 * @param {Object.<string, string>} [vars]  template variables
 * @returns {void}
 */
function _dialog_(file, title, width, height, vars) {
  var html;
  if (vars) {
    var tpl = HtmlService.createTemplateFromFile(file);
    Object.keys(vars).forEach(function (k) { tpl[k] = vars[k]; });
    html = tpl.evaluate();
  } else {
    html = HtmlService.createHtmlOutputFromFile(file);
  }
  html.setWidth(width || 520).setHeight(height || 560);
  SpreadsheetApp.getUi().showModalDialog(_themedHtml_(html),
    title);
}
/**
 * @function _themeCss_
 * @description Appearance theme CSS variables from Settings (SHEET_BG_COLOR / FORM_CELL_COLOR / BORDER_COLOR, Luke Dec 28 — the background settings inform the cards of the Settings menu and every interface menu): validated hex only, defaults when unset/invalid, so a bad Settings value can never inject CSS.
 * @returns {string} a style block defining --mscrm-bg/card/border and body background
 */
function _themeCss_() {
  try {
    var cachedTheme = CacheService.getScriptCache()
      .get('mscrm:theme:' + _ssId_());
    if (cachedTheme) return cachedTheme;
  } catch (e) {}
  /** @type {SettingsMap} */
  var settings = {};
  try { settings = _settings_(); } catch (e) {}
  /**
   * @param {string} value  candidate colour
   * @param {string} fallback  default colour
   * @returns {string} valid hex colour
   */
  var hex = function (value, fallback) {
    return /^#[0-9a-fA-F]{6}$/.test(String(value || '').trim())
      ? String(value).trim().toLowerCase() : fallback;
  };
  var themeCss = '<style>:root{--mscrm-bg:' +
    hex(settings['SHEET_BG_COLOR'], '#ededed') +
    ';--mscrm-card:' +
    hex(settings['FORM_CELL_COLOR'], '#ffffff') +
    ';--mscrm-border:' +
    hex(settings['BORDER_COLOR'], '#a6a6a6') +
    '}body{background:var(--mscrm-bg)}</style>';
  try {
    CacheService.getScriptCache().put(
      'mscrm:theme:' + _ssId_(), themeCss, 300);
  } catch (e) {}
  return themeCss;
}
/**
 * @function _themedHtml_
 * @description Injects the appearance theme variables into a dialogue/sidebar/web-app HTML output just before </head>, so every interface surface takes its background, card and border colours from Settings. Failure leaves the HTML exactly as built.
 * @param {GoogleAppsScript.HTML.HtmlOutput} html  dialogue HTML
 * @returns {GoogleAppsScript.HTML.HtmlOutput} themed HTML
 */
function _themedHtml_(html) {
  try {
    var content = html.getContent();
    var themed = content.indexOf('</head>') >= 0
      ? content.replace('</head>', _themeCss_() + '</head>')
      : _themeCss_() + content;
    return HtmlService.createHtmlOutput(themed)
      .setWidth(html.getWidth()).setHeight(html.getHeight())
      .setTitle(html.getTitle());
  } catch (e) { return html; }
}
/**
 * @function openSetup
 * @description Menu/dialogue opener: setup and authorization dialogue.
 * @returns {void}
 */
function openSetup() { _dialog_('SetupDialogue', 'Set up MS-CRM', 560, 640); }
/**
 * @function openEmailDialogue
 * @description Menu opener: Send email opens the SAME wide designer editor as template building (Luke, Dec 25 — the sidebar is too narrow for the two content halves), preloaded with the dashboard Info to be sent template (approved only) and the queued lead, Send button sticky at the bottom with the recipient shown. Everything is adjustable for this send only (WYSIWYG text, added line, image, subject, call to action; footer already attached); nothing saves back to the template.
 * @returns {void}
 */
function openEmailDialogue() {
  _dialog_('TemplateDesigner', 'Send email', 920, 760,
    { mode: 'send' });
}
/**
 * @function openAddFeeder
 * @description Menu opener: the one Add a feeder spreadsheet dialogue — create a new feeder (brand dropdown from Settings, auto-named "<Brand> Feeder") or connect an existing feeder by pasting its address, chosen inside the dialogue. One menu item, not two (Luke, Dec 22).
 * @returns {void}
 */
function openAddFeeder() {
  _dialog_('CreateSheetDialogue', 'Add a feeder spreadsheet', 520, 600,
    { mode: 'feeder' });
}
/**
 * @function openYourDetails
 * @description Menu opener: Your details dialogue — the owner's personal information (name, phone, email, company, address, website, booking link, tagline) saved into Settings for email sign-offs. Opens unchained: saving just closes.
 * @returns {void}
 */
function openYourDetails() {
  _dialog_('YourDetailsDialogue', 'Your details', 520, 680,
    { chained: 'no' });
}
/**
 * @function openSettings
 * @description Menu opener: Settings dialogue — every editable setting in one wide interface (Your details, brand cards with industry/logo/colours/links/feeder/CTAs, working hours, email defaults, appearance colours theming the interface, dropdown lists, placeholder reference, read-only system settings), so users only need the leads page and dashboard day to day (Luke, Dec 28).
 * @returns {void}
 */
function openSettings() {
  _dialog_('SettingsDialogue', 'Settings', 920, 760);
}
/**
 * @function openToday
 * @description Menu opener: Today & pipeline — daily counts, one-click calling queue, pipeline board by stage with brand filter and neglected flags, individual client stage/history/next step, and reporting (mock-up approved Luke, Dec 29).
 * @returns {void}
 */
function openToday() {
  _dialog_('TodayDialogue', 'Today & pipeline', 920, 760);
}
/**
 * @function apiTodayState
 * @description Today & pipeline pass-through: counts, today list, pipeline, clients and reporting from real CRM + queue records.
 * @returns {Object} library getTodayState result
 */
function apiTodayState() {
  return MSCRM.getTodayState(_ssId_());
}
/**
 * @function apiQueueClient
 * @description Today & pipeline pass-through: one-click queue — loads the client into the Action Dashboard form ready to call.
 * @param {string} customerNumber  client customer number
 * @param {string} brand  client brand
 * @returns {Object} library queueClient result
 */
function apiQueueClient(customerNumber, brand) {
  return MSCRM.queueClient(_ssId_(), customerNumber, brand);
}
/**
 * @function apiUpdateClientNextStep
 * @description Today & pipeline pass-through: saves client stage/status, next-step date and dated note.
 * @param {Object} payload  { customerNumber, brand, status, followUpAt, notes }
 * @returns {Object} library updateClientNextStep result
 */
function apiUpdateClientNextStep(payload) {
  return MSCRM.updateClientNextStep(_ssId_(), payload || {});
}
/**
 * @function menuWatchTutorial
 * @description Menu action: opens the tutorial video linked in Settings (TUTORIAL_VIDEO_URL, set in Settings dialogue Help section, Luke Dec 28) in a new browser tab via a tiny dialogue; a plain message when no link is saved yet.
 * @returns {void}
 */
function menuWatchTutorial() {
  var url = String((_readSettingsLocal_() || {})
    ['TUTORIAL_VIDEO_URL'] || '').trim();
  var ui = SpreadsheetApp.getUi();
  if (!/^https?:\/\//i.test(url)) {
    ui.alert('No tutorial video linked yet.\n\n' +
      'Add the link in CRM Menu \u2192 Settings\u2026 ' +
      '\u2192 Help \u2192 Tutorial video link, save, ' +
      'then Watch the tutorial opens it.');
    return;
  }
  var html = HtmlService.createHtmlOutput(
    '<script>window.open(' + JSON.stringify(url) +
    ',"_blank");google.script.host.close();</' + 'script>' +
    '<p>Opening the tutorial\u2026</p>')
    .setWidth(320).setHeight(90);
  ui.showModalDialog(html, 'Watch the tutorial');
}
/**
 * @function apiSettingsDialogueState
 * @description Settings dialogue pass-through: lightweight opening state from one Settings read.
 * @returns {SettingsDialogueState} library getSettingsDialogueState result
 */
function apiSettingsDialogueState() {
  return MSCRM.getSettingsDialogueState(_ssId_());
}
/**
 * @function apiSaveSettingsDialogue
 * @description Settings dialogue pass-through: validate and save every section in one go; a refusal saves nothing.
 * @param {SettingsDialoguePayload} payload  dialogue fields
 * @returns {SaveSettingsResult} library saveSettingsDialogue result
 */
function apiSaveSettingsDialogue(payload) {
  return MSCRM.saveSettingsDialogue(_ssId_(), payload || {});
}
/**
 * @function apiOpenCallToActionsForBrand
 * @description Settings brand-card pass-through: opens the Call to actions designer preset to that brand (everything brand-specific lives on the card, Luke Dec 28). The Settings dialogue saves itself first (validated; a refusal never reaches here), and returnTo 'settings' gives the designer a Back to Settings button that reopens Settings with the saved state (Luke, Dec 28 — jumping out must never lose unsaved work).
 * @param {string} brand  brand name
 * @param {string} [returnTo]  'settings' when opened from Settings
 * @returns {boolean} true when opened
 */
function apiOpenCallToActionsForBrand(brand, returnTo) {
  _dialog_('CtaDesigner',
    'Build or edit email templates — Call to actions',
    720, 700, { brand: String(brand || ''),
      returnTo: String(returnTo || '') });
  return true;
}
/**
 * @function apiReturnToSettings
 * @description Dialogue pass-through: reopens the Settings dialogue (saved state) from a designer opened via a Settings brand card, replacing the designer modal — dialogue chaining, the same mechanism as the setup chain.
 * @returns {boolean} true when opened
 */
function apiReturnToSettings() {
  openSettings();
  return true;
}
/**
 * @function apiOpenYourDetailsChained
 * @description Dialogue pass-through: opens the Your details dialogue automatically after setup completes (chained: saving then opens Add a feeder spreadsheet by itself; skipping/closing stops the chain gracefully). Called by the setup dialogue on success.
 * @returns {boolean} true when the dialogue was opened
 */
function apiOpenYourDetailsChained() {
  _dialog_('YourDetailsDialogue', 'Your details', 520, 680,
    { chained: 'yes' });
  return true;
}
/**
 * @function apiOpenAddFeederChained
 * @description Dialogue pass-through: opens the Add a feeder spreadsheet dialogue automatically after Your details is saved in the post-setup chain, with the brand dropdown from the brands entered at setup. Called by the Your details dialogue on save when chained.
 * @returns {boolean} true when the dialogue was opened
 */
function apiOpenAddFeederChained() {
  openAddFeeder();
  return true;
}
/**
 * @function apiSaveYourDetails
 * @description Dialogue pass-through: save the owner's personal details into Settings through the library (light email/phone validation; a refusal saves nothing).
 * @param {YourDetails} details  personal details from the dialogue
 * @returns {SaveYourDetailsResult} library saveYourDetails result
 */
function apiSaveYourDetails(details) {
  return MSCRM.saveYourDetails(_ssId_(), details || {});
}
/**
 * @function openCreateWorking
 * @description Menu opener: create a new working spreadsheet dialogue.
 * @returns {void}
 */
function openCreateWorking() {
  _dialog_('CreateSheetDialogue', 'Create a working spreadsheet', 520, 520,
    { mode: 'working' });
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
 * @function menuAddLeadSheet
 * @description Menu action (feeder): asks for a lead sheet name and adds it as a recognised lead source in this feeder — created fresh, or an existing sheet of that name adopted — with a Field Map column and Import?/Status preparation, then explains the paste/tick/map/compile flow (Luke, Dec 22).
 * @returns {void}
 */
function menuAddLeadSheet() {
  var ui = SpreadsheetApp.getUi();
  var answer = ui.prompt('Add a lead sheet',
    'Name the new lead sheet (for example: Website Leads). ' +
    'The name becomes the Lead Source stamped on its leads ' +
    'when they compile. If a sheet with that name already ' +
    'exists in this feeder, it is adopted as a lead sheet ' +
    'instead of created.',
    ui.ButtonSet.OK_CANCEL);
  if (answer.getSelectedButton() !== ui.Button.OK) return;
  var res = MSCRM.addSourceSheet(_ssId_(),
    answer.getResponseText());
  ui.alert(res.ok
    ? '"' + res.name + '" is now a lead sheet in this feeder' +
      (res.created ? ' (newly created).' : ' (existing sheet adopted).') +
      '\n\nPaste your leads into it starting at column C ' +
      '(header row first), beside the Import? checkboxes and ' +
      'Status column. Tick the leads you want, then CRM Menu ' +
      '\u2192 Maintenance \u2192 Map source headers\u2026 to map ' +
      'its headers once, and Compile leads to bring them in.'
    : /** @type {string} */ (res.message));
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
 * @description Menu action: unhides and activates the Getting Started page (tutorials/FAQs) without changing first-run state; it hides again on a later open once set up.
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
  try { ensureEditTrigger_(); } catch (e) {}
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
  try { ensureEditTrigger_(); } catch (e) {}
  try { buildMenu_(_settings_()); } catch (e) {}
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
  try { MSCRM.setSetting(_ssId_(), 'SETUP_COMPLETE', 'TRUE'); }
  catch (e) {}
  try { MSCRM.setTabVisibilityForFirstRun(_ssId_(), false); }
  catch (e) {}
  _syncWelcome_();
  try { buildMenu_(_settings_()); } catch (e) {}
  return _firstRunState_();
}
/**
 * @function menuDisconnectFeeder
 * @description Menu action (Maintenance, working spreadsheet; Luke, Dec 22): lists the feeder spreadsheets connected to this working spreadsheet (Settings AB:AC via the library), lets the owner pick one by number or brand name, and after an explicit confirmation disconnects only that feeder — its Settings record and brand-page import cleared through the library, this person's remembered feeder ID for that brand forgotten — then rebuilds the menu so it restages (disconnecting the last feeder returns the Add a feeder / Your details / Getting Started menu and the guide). The feeder spreadsheet itself and the lead data in it are never touched; reconnecting is CRM Menu → Maintenance → Add a feeder spreadsheet… → connect existing. Cancelling, an unknown pick, or declining the confirmation changes nothing.
 * @returns {void}
 */
function menuDisconnectFeeder() {
  var ui = SpreadsheetApp.getUi();
  /** @type {ConnectedFeeder[]} */
  var feeders = [];
  try { feeders = MSCRM.listConnectedFeeders(_ssId_()) || []; }
  catch (e) { feeders = []; }
  if (!feeders.length) {
    ui.alert('No feeder spreadsheet is connected to this ' +
      'spreadsheet, so there is nothing to disconnect. ' +
      'Connect one with CRM Menu \u2192 Maintenance \u2192 ' +
      'Add a feeder spreadsheet\u2026.');
    return;
  }
  var list = feeders.map(function (f, i) {
    return (i + 1) + '. ' + f.brand + ' Feeder';
  }).join('\n');
  var pick = ui.prompt('Disconnect a feeder spreadsheet',
    'Connected feeder spreadsheets:\n\n' + list +
    '\n\nType the number (or the brand name) of the feeder ' +
    'to disconnect. Only the connection is removed \u2014 ' +
    'the feeder spreadsheet and its leads stay untouched.',
    ui.ButtonSet.OK_CANCEL);
  if (pick.getSelectedButton() !== ui.Button.OK) return;
  var answer = String(pick.getResponseText() || '').trim();
  var chosen = null;
  var byNumber = parseInt(answer, 10);
  if (String(byNumber) === answer && byNumber >= 1 &&
      byNumber <= feeders.length) {
    chosen = feeders[byNumber - 1];
  } else {
    feeders.forEach(function (f) {
      if (f.brand.toLowerCase() === answer.toLowerCase()) {
        chosen = f;
      }
    });
  }
  if (!chosen) {
    ui.alert('"' + answer + '" is not one of the connected ' +
      'feeders, so nothing was disconnected.');
    return;
  }
  var confirm = ui.alert('Disconnect the ' + chosen.brand +
    ' Feeder?',
    'This removes the connection between this spreadsheet ' +
    'and the ' + chosen.brand + ' Feeder: its record in ' +
    'Settings and the ' + chosen.brand + ' brand-page ' +
    'import are cleared. The feeder spreadsheet itself ' +
    'and the lead data in it are not deleted or changed, ' +
    'and you can reconnect it any time with CRM Menu ' +
    '\u2192 Maintenance \u2192 Add a feeder ' +
    'spreadsheet\u2026.\n\nDisconnect the ' + chosen.brand +
    ' Feeder now?',
    ui.ButtonSet.YES_NO);
  if (confirm !== ui.Button.YES) return;
  var res = MSCRM.disconnectFeeder(_ssId_(), chosen.brand);
  if (!res || !res.ok) {
    ui.alert((res && res.message) ||
      'That feeder could not be disconnected.');
    return;
  }
  _forgetFeeder_(chosen.brand);
  _syncWelcome_();
  try { buildMenu_(_settings_()); } catch (e) {}
  ui.alert('The ' + chosen.brand + ' Feeder is disconnected. ' +
    'Its spreadsheet and lead data were not touched. ' +
    'Reconnect it any time with CRM Menu \u2192 ' +
    'Maintenance \u2192 Add a feeder spreadsheet\u2026 ' +
    '\u2192 connect existing.');
}
/**
 * @function menuResetFirstRun
 * @description Menu action (Maintenance, testing): after an explicit confirmation, disconnects ALL feeder spreadsheets (remembered feeder IDs forgotten, Settings feeder records cleared, brand-page import formulas cleared — feeder spreadsheets and their lead data untouched), clears this person's setup flag for this spreadsheet, shows only the Getting Started sheet, and rebuilds the setup-only first-run menu. Start fresh: the next open behaves as a first run so the new-owner / Already-mine choice can be tested again.
 * @returns {void}
 */
function menuResetFirstRun() {
  var ui = SpreadsheetApp.getUi();
  var answer = ui.alert('Reset first-run (testing)?',
    'This disconnects ALL feeder spreadsheets from this ' +
    'spreadsheet, clears ALL your personal information in ' +
    'Settings (name, email, phone, company, address, ' +
    'website, brands, booking link, tagline, signature), and clears your personal setup flag, ' +
    'so you can start fresh. The feeder spreadsheets ' +
    'themselves and the lead data in them are not ' +
    'deleted or changed \u2014 only the connection to ' +
    'them is removed.\n\n' +
    'The Getting Started sheet will show, every other ' +
    'sheet will hide, and the menu will go back to Set up this spreadsheet\u2026 ' +
    'only \u2014 exactly like a first run, so you can test ' +
    'the new-owner / Already-mine choice again.\n\n' +
    'Disconnect all feeders and reset first-run now?',
    ui.ButtonSet.YES_NO);
  if (answer !== ui.Button.YES) return;
  _forgetFeeders_();
  try { MSCRM.disconnectAllFeeders(_ssId_()); } catch (e) {}
  // Personal information clears too: name, email, phone,
  // company, address, website, brands, booking link, tagline,
  // signature, password/credential-style keys — setup starts
  // with nothing pre-filled. Structure/system settings stay.
  try { MSCRM.clearPersonalSettings(_ssId_()); } catch (e) {}
  try { _clearSetupDone_(); } catch (e) {}
  // Stamp the spreadsheet itself setup-incomplete: menu staging
  // and the on-open setup dialogue key off this as well as the
  // per-person flag, so a stale/throwing flag read can never
  // leave the feeder-only menu after a reset.
  try { MSCRM.setSetting(_ssId_(), 'SETUP_COMPLETE', 'FALSE'); }
  catch (e) {}
  try { MSCRM.setTabVisibilityForFirstRun(_ssId_(), true); }
  catch (e) {}
  var settings = _settings_();
  settings['SETUP_COMPLETE'] = 'FALSE';
  try { buildMenu_(settings); } catch (e) {}
  ui.alert('First-run reset. All feeder spreadsheets are ' +
    'disconnected and this spreadsheet now behaves ' +
    'as a first run for you: use CRM Menu \u2192 Set up ' +
    'this spreadsheet\u2026 to test setup or claim it back with ' +
    'Already mine. Feeder spreadsheets and their lead ' +
    'data were not touched.');
}
/**
 * @function apiConnectFeeder
 * @description Dialogue pass-through: connect a feeder URL to a brand page.
 * @param {string} brand  brand name
 * @param {string} url  feeder spreadsheet URL
 * @returns {ConnectFeederResult} library connectFeeder result
 */
function apiConnectFeeder(brand, url) {
  var res = MSCRM.connectFeeder(_ssId_(), brand, url);
  if (res && res.ok) {
    _rememberFeeder_(brand, res.url || url);
    // A feeder now exists: the guide's duty is done and
    // the full sorted menu replaces the feeder-only menu.
    try { MSCRM.setTabVisibilityForFirstRun(_ssId_(), false); }
    catch (e) {}
    try { buildMenu_(_settings_()); } catch (e) {}
  }
  return res;
}
/**
 * @function apiCreateSheet
 * @description Dialogue pass-through: create a new feeder/working spreadsheet from this template.
 * @param {SheetRole} role  'working' or 'feeder'
 * @param {string} name  new spreadsheet name
 * @param {CreateSheetOptions} [opts]  creation options (brands, feederBrand)
 * @returns {CreateSheetResult} library createSheetFromTemplate result
 */
function apiCreateSheet(role, name, opts) {
  var res = MSCRM.createSheetFromTemplate(_ssId_(), role, name, opts || {});
  if (res && res.id) {
    _markSetupDone_(res.id);
    // Designate the role in the new spreadsheet's Settings at
    // creation (Luke, Dec 22): SHEET_ROLE is the rename-proof
    // record; its title is only a backup if the setting is lost.
    try { MSCRM.setSetting(res.id, 'SHEET_ROLE', role); }
    catch (e) {}
  }
  if (role === 'feeder' && res && res.id) {
    // The new feeder arrives already set up for its creator:
    // stamp it complete (personal flag marked above), so
    // opening it never shows the setup toast/dialogue.
    try { MSCRM.setSetting(res.id, 'SETUP_COMPLETE', 'TRUE'); }
    catch (e) {}
    _rememberFeeder_((opts && opts.feederBrand) || '', res.id);
    // First feeder created: Getting Started hides on this
    // spreadsheet (guide duty done), sheets stay exposed,
    // and the full sorted menu replaces the feeder-only menu.
    try { MSCRM.setTabVisibilityForFirstRun(_ssId_(), false); }
    catch (e) {}
    try { buildMenu_(_settings_()); } catch (e) {}
  }
  return res;
}
/**
 * @function _sidebarBrandKey_
 * @description UserProperties key for this person's calling-sidebar brand filter on this document (blank value = all brands).
 * @param {string} [spreadsheetId]  document ID (defaults to this sheet)
 * @returns {string} properties key for the sidebar brand filter
 */
function _sidebarBrandKey_(spreadsheetId) {
  return 'MSCRM_SIDEBAR_BRAND_' + (spreadsheetId || _ssId_());
}
/**
 * @function _sidebarBrand_
 * @description This person's remembered calling-sidebar brand filter for this document, or '' for all brands. A properties failure reports '' so the queue still loads unfiltered.
 * @returns {string} remembered brand name, or '' for all brands
 */
function _sidebarBrand_() {
  try {
    return String(PropertiesService.getUserProperties()
      .getProperty(_sidebarBrandKey_()) || '').trim();
  } catch (e) { return ''; }
}
/**
 * @function apiGetQueue
 * @description Sidebar/web-app pass-through: calling queue, brands, lists, and template keys, plus this person's remembered brand filter (selectedBrand; '' = all brands) so the sidebar reopens on the one brand they were working.
 * @returns {QueueResult} library getQueue result with selectedBrand
 */
function apiGetQueue() {
  var queue = MSCRM.getQueue(_ssId_());
  queue.selectedBrand = _sidebarBrand_();
  return queue;
}
/**
 * @function apiSetSidebarBrand
 * @description Remembers this person's calling-sidebar brand filter for this document (blank = all brands), so picking one brand sticks across sidebar opens. Per-person: it never filters anyone else's queue.
 * @param {string} brand  brand to show, or '' for all brands
 * @returns {{ok: boolean, brand: string}} stored filter
 */
function apiSetSidebarBrand(brand) {
  var value = String(brand == null ? '' : brand).trim();
  try {
    PropertiesService.getUserProperties()
      .setProperty(_sidebarBrandKey_(), value);
  } catch (e) {}
  return { ok: true, brand: value };
}
/**
 * @function apiLogCallTime
 * @description Sidebar quick-select: log call time on the loaded lead (Luke, Dec 29).
 * @returns {Object} log result
 */
function apiLogCallTime() { return MSCRM.logCallTime(_ssId_()); }
/**
 * @function apiOpenEmailDialogue
 * @description Sidebar quick-select: open the wide Send email editor (Luke, Dec 29).
 * @returns {boolean} true
 */
function apiOpenEmailDialogue() { openEmailDialogue(); return true; }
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
 * @function apiSaveTemplateEdits
 * @description Dialogue pass-through: Templates designer pass-through: save edited subject + email text into the saved brand template itself (designing is separate from sending; Send email adjustments are temporary and never saved).
 * @param {string} brand  brand name
 * @param {string} key  template key
 * @param {string} subject  edited subject line
 * @param {string} editedText  edited email text below the header
 * @param {LeadRecord} lead  lead record the values were filled from
 * @param {boolean} [approved] Approved for send stamp to write on save
 * @returns {SaveTemplateResult} library saveTemplateEdits result
 */
function apiSaveTemplateEdits(brand, key, subject, editedText,
    lead, approved) {
  return MSCRM.saveTemplateEdits(_ssId_(), brand, key, subject,
    editedText, lead, approved);
}
/**
 * @function apiInfoSelection
 * @description Pass-through: dashboard Info to be sent selection + loaded brand/customer, read when Send email preloads the wide designer editor.
 * @returns {InfoSelection} library getInfoSelection result
 */
function apiInfoSelection() {
  return MSCRM.getInfoSelection(_ssId_());
}
/**
 * @function apiEmailDialogueState
 * @description Dialogue pass-through: email editor opening state (brands, template keys, loaded lead, dashboard-selected template, template file links).
 * @returns {EmailDialogueState} library getEmailDialogueState result
 */
function apiEmailDialogueState() {
  return MSCRM.getEmailDialogueState(_ssId_());
}
/**
 * @function apiSendEditorState
 * @description Dialogue pass-through: Send email opening state — approved titles, queued lead, dashboard Info pick, raw subject and saved layout for the wide designer editor.
 * @returns {SendEditorState} library getSendEditorState result
 */
function apiSendEditorState() {
  return MSCRM.getSendEditorState(_ssId_());
}
/**
 * @function apiTemplateDesignerState
 * @description Dialogue pass-through: lightweight Templates designer opening state (brands + per-brand template titles from one Settings read, so the Brand dropdown populates immediately).
 * @returns {TemplateDesignerState} library getTemplateDesignerState result
 */
function apiTemplateDesignerState() {
  return MSCRM.getTemplateDesignerState(_ssId_());
}
/**
 * @function apiCreateTemplateFiles
 * @description Dialogue pass-through: create any missing email template starter files and link them in Settings.
 * @returns {TemplateFilesResult} library createEmailTemplateFiles result
 */
function apiCreateTemplateFiles() {
  return MSCRM.createEmailTemplateFiles(_ssId_());
}
/**
 * @function apiCreateTemplateFromLayout
 * @description Dialogue pass-through: build a template from the section layout grid and link it for the brand + title.
 * @param {string} brand  brand name
 * @param {string} title  template title/category
 * @param {TemplateLayout} layout  section choices and content
 * @returns {TemplateFilesResult} library createTemplateFromLayout result
 */
function apiCreateTemplateFromLayout(brand, title, layout) {
  return MSCRM.createTemplateFromLayout(_ssId_(), brand, title,
    layout);
}
/**
 * @function apiTemplateImages
 * @description Dialogue pass-through: image URLs currently in a brand/title template.
 * @param {string} brand  brand name
 * @param {string} key  template title/category
 * @returns {string[]} image URLs
 */
function apiTemplateImages(brand, key) {
  return MSCRM.getTemplateImages(_ssId_(), brand, key);
}
/**
 * @function apiRemoveTemplateImage
 * @description Dialogue pass-through: remove an image from a brand/title template file.
 * @param {string} brand  brand name
 * @param {string} key  template title/category
 * @param {string} src  image URL to remove
 * @returns {OkResult} library removeTemplateImage result
 */
function apiRemoveTemplateImage(brand, key, src) {
  return MSCRM.removeTemplateImage(_ssId_(), brand, key, src);
}
/**
 * @function apiListDriveImages
 * @description Dialogue pass-through: Drive images for the template image picker.
 * @returns {DriveImage[]} library listDriveImages result
 */
function apiListDriveImages() {
  return MSCRM.listDriveImages();
}
/**
 * @function apiUploadPastedImage
 * @description Dialogue pass-through: save a pasted WYSIWYG picture to Drive.
 * @param {string} dataUrl  data URL from clipboard
 * @param {string} name  suggested file name
 * @returns {Object} library uploadPastedImage result
 */
function apiUploadPastedImage(dataUrl, name) {
  return MSCRM.uploadPastedImage(dataUrl, name);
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
    _themedHtml_(tpl.evaluate().setWidth(560).setHeight(620)),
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
 * @function menuLogCallTime
 * @description Menu action: stamps the current date/time into the dashboard Call time field and the loaded lead's record (same as the Log call time tick-box on the Action Dashboard).
 * @returns {void}
 */
function menuLogCallTime() {
  var res = MSCRM.logCallTime(_ssId_());
  SpreadsheetApp.getActiveSpreadsheet().toast(
    'Call time logged' +
    (res.customerNumber ? ' for ' + res.customerNumber : '') +
    '.', 'MS-CRM', 5);
}
/**
 * @function menuTemplates
 * @description Menu action (Build or edit email templates submenu): opens the Templates designer — create a template from the layout grid (its title joins the Send email dropdown) or edit a saved template's subject, wording and images. Major editing lives here, never while sending (Luke, Dec 24).
 * @returns {void}
 */
function menuTemplates() {
  _dialog_('TemplateDesigner', 'Build or edit email templates — Templates', 920, 760,
    { mode: 'design' });
}
/**
 * @function menuCallToActions
 * @description Menu action (Build or edit email templates submenu): opens the Call to actions designer — the expandable per-brand library of named buttons (booking, website, any link) picked at send time (Luke, Dec 24).
 * @returns {void}
 */
function menuCallToActions() {
  _dialog_('CtaDesigner', 'Build or edit email templates — Call to actions', 720, 700,
    { brand: '', returnTo: '' });
}
/**
 * @function menuDesignFooter
 * @description Menu action (Build or edit email templates submenu): opens the Footers designer dialogue — design a reusable email footer/signature for each brand (a separate footer per brand), referenced by templates so one change updates them all.
 * @returns {void}
 */
function menuDesignFooter() {
  var html = HtmlService.createTemplateFromFile('FooterDesigner')
    .evaluate().setWidth(720).setHeight(760);
  SpreadsheetApp.getUi().showModalDialog(_themedHtml_(html),
    'Build or edit email templates — Footers');
}
/**
 * @function apiTemplateForEdit
 * @description Templates designer pass-through: one saved template's raw subject/text (placeholders unfilled) for editing.
 * @param {string} brand  brand name
 * @param {string} key  template title
 * @returns {TemplateEditState} library getTemplateForEdit result
 */
function apiTemplateForEdit(brand, key) {
  return MSCRM.getTemplateForEdit(_ssId_(), brand, key);
}
/**
 * @function apiCallToActionState
 * @description Call to actions designer pass-through: brands and the chosen brand's saved call to actions.
 * @param {string} brand  brand name, blank for first brand
 * @returns {CallToActionState} library getCallToActionState result
 */
function apiCallToActionState(brand) {
  return MSCRM.getCallToActionState(_ssId_(), brand);
}
/**
 * @function apiSaveCallToAction
 * @description Call to actions designer pass-through: create or update one named call to action for a brand; its title joins the Send email dropdown.
 * @param {string} brand  brand name
 * @param {CallToAction} cta  { title, text, link, color }
 * @param {string} originalTitle  title being edited, '' for new
 * @returns {CallToActionResult} library saveCallToAction result
 */
function apiSaveCallToAction(brand, cta, originalTitle) {
  return MSCRM.saveCallToAction(_ssId_(), brand, cta,
    originalTitle);
}
/**
 * @function apiDeleteCallToAction
 * @description Call to actions designer pass-through: delete one call to action from a brand's library (dialogue confirms first).
 * @param {string} brand  brand name
 * @param {string} title  CTA title to delete
 * @returns {CallToActionResult} library deleteCallToAction result
 */
function apiDeleteCallToAction(brand, title) {
  return MSCRM.deleteCallToAction(_ssId_(), brand, title);
}
/**
 * @function apiFooterDesign
 * @description Dialogue pass-through: Footers designer opening state for a brand (separate footer per brand).
 * @param {string} brand  brand name, blank for first brand
 * @returns {FooterDesignState} library getFooterDesign result
 */
function apiFooterDesign(brand) {
  return MSCRM.getFooterDesign(_ssId_(), brand);
}
/**
 * @function apiSaveFooterDesign
 * @description Dialogue pass-through: save the designed footer for a brand.
 * @param {string} brand  brand name
 * @param {FooterDesign} design  footer design fields
 * @returns {TemplateFilesResult} library saveFooterDesign result
 */
function apiSaveFooterDesign(brand, design) {
  return MSCRM.saveFooterDesign(_ssId_(), brand, design);
}
/**
 * @function menuCreateTemplateFiles
 * @description Menu action (Maintenance): creates any missing email template starter files (one per brand/category, lorem ipsum structure) in Drive and links them in Settings Template Links; existing files/links untouched.
 * @returns {void}
 */
function menuCreateTemplateFiles() {
  var res = MSCRM.createEmailTemplateFiles(_ssId_());
  SpreadsheetApp.getUi().alert(
    'Email template files ready in Drive folder "' + res.folder +
    '": ' + res.created + ' created, ' + res.existing +
    ' already linked and left alone. Edit the lorem ipsum ' +
    'content, placeholder image and links in each file.');
}
/**
 * @function menuPrepareWorking
 * @description Menu action (Maintenance): prepares the working spreadsheet and points at the Dashboard Header Location table in Settings.
 * @returns {void}
 */
function menuPrepareWorking() {
  MSCRM.prepareWorking(_ssId_());
  SpreadsheetApp.getUi().alert(
    'Working spreadsheet prepared. Dashboard Header Location table ' +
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
