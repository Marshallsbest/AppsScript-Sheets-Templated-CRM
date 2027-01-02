'use strict';
/** Bound template scripts (Menu 76 + Sidebar 1 + WebApp 1 functions)
 * against a recording MSCRM stub and mocked Ui/HtmlService.
 * What this cannot cover off-sheet: real trigger firing, simple-
 * trigger auth limits, HTML dialogue rendering/client JS, and the
 * library pin itself — the wrappers' delegation is what is tested. */
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const {
  ROOT, createEnv, loadTemplate, mscrmStub, plain,
} = require('./helpers/harness');

function setup(returns, settingsRows, title) {
  const env = createEnv();
  env.addSpreadsheet('bound1', title || 'Bound Sheet');
  if (settingsRows) env.seed('bound1', 'Settings', settingsRows);
  const mscrm = mscrmStub(returns);
  const ctx = loadTemplate(env, mscrm);
  return { env, ctx, mscrm };
}
const SETTINGS = (role, complete) => [
  ['Setting', 'Value', 'Copy?'],
  ['SHEET_ROLE', role, false],
  ['SETUP_COMPLETE', complete, false],
  ['MENU_NAME', 'CRM Menu', true],
  ['USER_BRANDS', 'Brand 1, Brand 2', false],
];

test('_ssId_ returns the bound spreadsheet ID', () => {
  const { ctx } = setup();
  assert.equal(ctx._ssId_(), 'bound1');
});

test('_readSettingsLocal_ reads Settings without the library', () => {
  const { ctx } = setup(null, SETTINGS('working', 'TRUE'));
  const settings = plain(ctx._readSettingsLocal_());
  assert.equal(settings['SHEET_ROLE'], 'working');
  assert.equal(settings['USER_BRANDS'], 'Brand 1, Brand 2');
  const bare = setup();
  assert.deepEqual(plain(bare.ctx._readSettingsLocal_()), {});
});

test('_settings_ prefers local role, falls back to the library', () => {
  const local = setup({ getSettings: { SHEET_ROLE: 'feeder' } },
    SETTINGS('working', 'TRUE'));
  assert.equal(local.ctx._settings_()['SHEET_ROLE'], 'working');
  assert.equal(local.mscrm.calls.length, 0,
    'library not consulted when local role exists');
  const fallback = setup(
    { getSettings: { SHEET_ROLE: 'feeder', SETUP_COMPLETE: 'TRUE' } });
  assert.equal(fallback.ctx._settings_()['SHEET_ROLE'], 'feeder');
  assert.deepEqual(plain(fallback.mscrm.calls),
    [{ method: 'getSettings', args: ['bound1'] }]);
  const broken = setup({ getSettings: new Error('library down') });
  assert.deepEqual(plain(broken.ctx._settings_()), {},
    'library failure gives the local (empty) settings');
  // A non-object library return is guarded the same way.
  for (const bad of [null, undefined, 'nope', 42, ['SHEET_ROLE']]) {
    const guarded = setup({ getSettings: bad });
    assert.deepEqual(plain(guarded.ctx._settings_()), {},
      'non-object library return gives local settings: ' + String(bad));
  }
});

test('_roleFromSettings_ Settings role wins; Feeder title backup stamps', () => {
  // Luke Dec 22: role designated in Settings at creation is the
  // rename-proof record; title containing Feeder is only backup
  // when SHEET_ROLE is missing/invalid.
  const titled = setup(null, SETTINGS('', 'TRUE'), 'Brand 1 Feeder');
  const settings = titled.ctx._settings_();
  assert.equal(settings['SHEET_ROLE'], 'feeder');
  assert.ok(titled.mscrm.calls.some((c) =>
    c.method === 'setSetting' &&
    c.args[1] === 'SHEET_ROLE' && c.args[2] === 'feeder'),
    'inferred feeder role stamped into Settings');
  titled.ctx._markSetupDone_();
  titled.ctx.buildMenu_(settings);
  assert.ok(titled.env.menus.filter((m) => m.added).pop()
    .handlers().includes('menuCompile'),
    'missing role + Feeder title builds feeder menu');
  // Invalid setting is repaired the same way.
  const invalid = setup(null, SETTINGS('banana', 'TRUE'),
    'brand 2 feeder');
  assert.equal(invalid.ctx._roleFromSettings_(
    { SHEET_ROLE: 'banana' }), 'feeder');
  // Valid Settings role wins even when title says Feeder, and a
  // later rename cannot change a stamped feeder.
  const working = setup(null, SETTINGS('working', 'TRUE'),
    'Working Feeder');
  assert.equal(working.ctx._roleFromSettings_(
    { SHEET_ROLE: 'working' }), 'working');
  assert.ok(!working.mscrm.calls.some((c) =>
    c.method === 'setSetting'), 'valid role never overwritten');
  const renamed = setup(null, SETTINGS('feeder', 'TRUE'),
    'Renamed leads');
  assert.equal(renamed.ctx._roleFromSettings_(
    { SHEET_ROLE: 'feeder' }), 'feeder');
  // No role and no Feeder title stays undecided/setup.
  const plainSheet = setup(null, SETTINGS('', 'FALSE'));
  assert.equal(plainSheet.ctx._roleFromSettings_({}), '');
});

test('buildMenu_ working menu is slim with Maintenance submenu', () => {
  const { env, ctx } = setup({ hasConnectedFeeder: true });
  ctx._markSetupDone_();
  const name = ctx.buildMenu_({ SHEET_ROLE: 'working' });
  assert.equal(name, 'CRM Menu');
  const menu = env.menus.find((m) => m.added);
  assert.ok(menu.labels().includes('Open calling sidebar'));
  assert.ok(menu.labels().some((l) => l.startsWith('Send email')));
  assert.ok(menu.labels().includes('Prepare working spreadsheet'));
  assert.ok(menu.labels().includes('Rebuild dashboard form'));
  assert.ok(!menu.labels().includes('Compile leads'),
    'feeder actions stay out of the working menu');
  const maintenance = menu.items.find((i) =>
    i.type === 'submenu' && i.menu.name === 'Maintenance').menu;
  assert.equal(maintenance.name, 'Maintenance');
  // Luke, Dec 24: designing is its own submenu, separate from
  // sending; the old titles are gone.
  const designers = menu.items.find((i) =>
    i.type === 'submenu' &&
    i.menu.name === 'Build or edit email templates').menu;
  assert.deepEqual(designers.labels(),
    ['Templates…', 'Footers…', 'Call to actions…']);
  assert.deepEqual(designers.handlers(),
    ['menuTemplates', 'menuDesignFooter', 'menuCallToActions']);
  assert.ok(!menu.labels().some((l) =>
    l.includes('Send a brand email') ||
    l.includes('Design my email footer')),
    'old email titles gone everywhere');
  // Sorted (Luke Dec 22): operational top-level, manual under
  // Maintenance.
  const top = menu.items.filter((i) => i.type === 'item')
    .map((i) => i.label);
  assert.ok(top.includes('Open calling sidebar'));
  assert.ok(top.some((l) => l.startsWith('Send email')));
  assert.ok(top.includes('Show Getting Started page'));
  for (const manual of ['Add a feeder spreadsheet', 'Filter brand page',
    'Create new working spreadsheet']) {
    assert.ok(!top.some((l) => l.startsWith(manual)),
      manual + ' not top-level');
    assert.ok(maintenance.labels().some((l) =>
      l.startsWith(manual)), manual + ' under Maintenance');
  }
  // Every handler named in the menu resolves to a bound function.
  menu.handlers().forEach((h) =>
    assert.equal(typeof ctx[h], 'function', h));
});

test('buildMenu_ claimed working, no feeder: feeder-only menu', () => {
  // Luke Dec 22: after setup, until a feeder exists the only
  // job is building/connecting one.
  const { env, ctx } = setup(null, SETTINGS('working', 'TRUE'));
  ctx._markSetupDone_();
  ctx.buildMenu_({ SHEET_ROLE: 'working', SETUP_COMPLETE: 'TRUE' });
  const menu = env.menus.find((m) => m.added);
  assert.deepEqual(menu.handlers(),
    ['openAddFeeder', 'openYourDetails', 'openSettings',
     'menuWatchTutorial', 'openWelcome']);
  // Remembering a feeder (UserProperties) unlocks full menu
  // even when Settings AB:AC has no record yet.
  ctx._rememberFeeder_('Brand 1', 'feederId1234567890abcd');
  ctx.buildMenu_({ SHEET_ROLE: 'working', SETUP_COMPLETE: 'TRUE' });
  const full = env.menus.filter((m) => m.added).pop();
  assert.ok(full.handlers().includes('openSidebar'),
    'full menu once a feeder is remembered');
  assert.ok(full.items.some((i) => i.type === 'submenu' &&
    i.menu.name === 'Maintenance'));
});

test('_feederKeyPrefix_ _feederKey_ _spreadsheetIdFromUrl_ _rememberFeeder_ _hasRememberedFeeder_ _hasFeeder_ feeder IDs in UserProperties', () => {
  const { env, ctx } = setup({ hasConnectedFeeder: false });
  assert.equal(ctx._feederKeyPrefix_(), 'MSCRM_FEEDER_bound1_');
  assert.equal(ctx._feederKey_('Brand 1'),
    'MSCRM_FEEDER_bound1_Brand%201');
  assert.equal(ctx._feederKey_(''), 'MSCRM_FEEDER_bound1_feeder');
  assert.equal(ctx._spreadsheetIdFromUrl_(
    'https://docs.google.com/spreadsheets/d/abcDEF123_-xyz/edit'),
    'abcDEF123_-xyz');
  assert.equal(ctx._spreadsheetIdFromUrl_('abcDEF1234567890_-xyz'),
    'abcDEF1234567890_-xyz');
  assert.equal(ctx._spreadsheetIdFromUrl_('not a url'), '');
  assert.equal(ctx._hasRememberedFeeder_(), false);
  assert.equal(ctx._hasFeeder_(), false,
    'neither properties nor Settings: no feeder');
  ctx._rememberFeeder_('Brand 1',
    'https://docs.google.com/spreadsheets/d/feederId1234567890/edit');
  assert.equal(env.userProperties.get(
    'MSCRM_FEEDER_bound1_Brand%201'), 'feederId1234567890',
    'feeder ID stored per person, keyed by working ID + brand');
  assert.equal(ctx._hasRememberedFeeder_(), true);
  assert.equal(ctx._hasFeeder_(), true,
    'remembered ID alone is a feeder-exists signal');
  // Settings record alone also counts (shared record).
  const shared = setup({ hasConnectedFeeder: true });
  assert.equal(shared.ctx._hasFeeder_(), true);
  // Properties failure: remembered check false, no throw.
  const broken = setup({ hasConnectedFeeder: false });
  broken.env.userPropertiesThrow = true;
  assert.equal(broken.ctx._hasRememberedFeeder_(), false);
  broken.ctx._rememberFeeder_('Brand 1', 'feederId1234567890');
});

test('buildMenu_ feeder menu compiles, working actions absent', () => {
  const { env, ctx } = setup();
  ctx._markSetupDone_();
  ctx.buildMenu_({ SHEET_ROLE: 'feeder', MENU_NAME: 'Feeder Menu' });
  const menu = env.menus.find((m) => m.added);
  assert.equal(menu.name, 'Feeder Menu');
  assert.ok(menu.labels().includes('Compile leads'));
  assert.ok(menu.labels().includes('Feeder status'));
  assert.ok(menu.labels().some((l) =>
    l.startsWith('Map source headers')));
  assert.ok(!menu.labels().includes('Open calling sidebar'));
  const top = menu.items.filter((i) => i.type === 'item')
    .map((i) => i.label);
  assert.ok(top.includes('Compile leads'), 'compile operational');
  assert.ok(!top.some((l) => l.startsWith('Create new')),
    'create-sheet manual items under Maintenance');
  const maintenance = menu.items.find((i) => i.type === 'submenu').menu;
  assert.ok(maintenance.labels().some((l) =>
    l.startsWith('Create new working spreadsheet')));
  assert.ok(maintenance.labels().some((l) =>
    l.startsWith('Add a feeder spreadsheet')));
  menu.handlers().forEach((h) =>
    assert.equal(typeof ctx[h], 'function', h));
});

test('buildMenu_ before setup offers setup and Getting Started', () => {
  const { env, ctx } = setup();
  ctx.buildMenu_({});
  const menu = env.menus.find((m) => m.added);
  assert.deepEqual(menu.handlers(), ['openSetup', 'openWelcome']);
});

test('buildMenu_ first run offers only setup, whatever the role', () => {
  // Luke Dec 22: a set-up spreadsheet opened by a new person
  // must not show the full menu with setup buried under
  // Maintenance; only Set up this spreadsheet + Show Getting Started page.
  for (const role of ['working', 'feeder']) {
    const { env, ctx } = setup(null, SETTINGS(role, 'TRUE'));
    ctx.buildMenu_({ SHEET_ROLE: role, SETUP_COMPLETE: 'TRUE' });
    const menu = env.menus.find((m) => m.added);
    assert.deepEqual(menu.handlers(), ['openSetup', 'openWelcome'],
      role + ' first-run menu is setup-only');
    assert.ok(menu.labels().some((l) =>
      l.startsWith('Set up this spreadsheet')));
    // Claiming rebuilds the staged menu straight away: feeder
    // role full menu; working with no feeder yet feeder-only.
    ctx.apiClaimSheet();
    const rebuilt = env.menus.filter((m) => m.added).pop();
    if (role === 'feeder') {
      assert.ok(rebuilt.handlers().length > 2,
        'feeder full menu after claim');
      assert.ok(rebuilt.items.some((i) => i.type === 'submenu' &&
        i.menu.name === 'Maintenance'), 'Maintenance submenu back');
    } else {
      assert.deepEqual(rebuilt.handlers(),
        ['openAddFeeder', 'openYourDetails', 'openSettings',
     'menuWatchTutorial', 'openWelcome'],
        'working claimed, no feeder: feeder-only menu');
    }
  }
});

test('onOpen opens setup by itself until setup completes', () => {
  const incomplete = setup({ getSettings: {} }, SETTINGS('', 'FALSE'));
  incomplete.ctx.onOpen();
  assert.equal(incomplete.env.dialogs.length, 1);
  assert.equal(incomplete.env.dialogs[0].html.file, 'SetupDialogue');
  const complete = setup(null, SETTINGS('working', 'TRUE'));
  complete.ctx.onOpen();
  assert.equal(complete.env.dialogs.length, 1,
    'setup complete but first run for this person: dialogue opens');
  complete.ctx.apiClaimSheet();
  complete.ctx.onOpen();
  assert.equal(complete.env.dialogs.length, 1,
    'flag present: normal open, no dialogue, no wipe');
  assert.ok(complete.env.menus.some((m) => m.added),
    'menu still built');
});

test('_setupFlagAbsent_ _healStaleResetState_ pre-v34 reset self-heals on open', () => {
  // Luke Dec 22: reset ran under v33, so the flag was cleared
  // and feeders disconnected but SETUP_COMPLETE stayed TRUE —
  // refresh gave the feeder-only menu with every sheet visible.
  // On open, flag definitively absent + no feeder connected
  // stamps FALSE, so the menu is setup-only and only Getting
  // Started shows.
  const stale = setup({ hasConnectedFeeder: false },
    SETTINGS('working', 'TRUE'));
  assert.equal(stale.ctx._setupFlagAbsent_(), true);
  stale.ctx.onOpen();
  assert.ok(stale.mscrm.calls.some((c) =>
    c.method === 'setSetting' &&
    c.args[1] === 'SETUP_COMPLETE' && c.args[2] === 'FALSE'),
    'heal stamps SETUP_COMPLETE FALSE');
  assert.ok(stale.mscrm.calls.some((c) =>
    c.method === 'setTabVisibilityForFirstRun' &&
    c.args[1] === true), 'other sheets hide behind Getting Started');
  assert.deepEqual(
    stale.env.menus.filter((m) => m.added).pop().handlers(),
    ['openSetup', 'openWelcome'], 'setup-only menu after heal');
  assert.equal(stale.env.dialogs.length, 1,
    'setup dialogue opens');
  // Installable trigger heals the same way, no preparation run.
  const staleFull = setup({ hasConnectedFeeder: false },
    SETTINGS('working', 'TRUE'));
  staleFull.ctx.onOpenInstallable();
  assert.ok(!staleFull.mscrm.calls.some((c) =>
    c.method === 'prepareWorking'),
    'no preparation while healed back to first run');
  assert.deepEqual(
    staleFull.env.menus.filter((m) => m.added).pop().handlers(),
    ['openSetup', 'openWelcome']);
  // Feeder connected: a new person on a set-up spreadsheet is
  // first-run for them, but the owner's SETUP_COMPLETE stands.
  const connected = setup({ hasConnectedFeeder: true },
    SETTINGS('working', 'TRUE'));
  const kept = connected.ctx._healStaleResetState_(
    { SHEET_ROLE: 'working', SETUP_COMPLETE: 'TRUE' });
  assert.equal(kept['SETUP_COMPLETE'], 'TRUE');
  assert.ok(!connected.mscrm.calls.some((c) =>
    c.method === 'setSetting'), 'connected feeder blocks the heal');
  // Remembered feeder (this person) also blocks it.
  const remembered = setup({ hasConnectedFeeder: false },
    SETTINGS('working', 'TRUE'));
  remembered.ctx._rememberFeeder_('Brand 1',
    'feederId1234567890abcd');
  assert.equal(remembered.ctx._healStaleResetState_(
    { SETUP_COMPLETE: 'TRUE' })['SETUP_COMPLETE'], 'TRUE');
  // Claimed user, no feeder yet: flag present, never healed
  // back — feeder-only menu is their correct stage.
  const claimed = setup({ hasConnectedFeeder: false },
    SETTINGS('working', 'TRUE'));
  claimed.ctx._markSetupDone_();
  assert.equal(claimed.ctx._setupFlagAbsent_(), false);
  assert.equal(claimed.ctx._healStaleResetState_(
    { SETUP_COMPLETE: 'TRUE' })['SETUP_COMPLETE'], 'TRUE');
  assert.ok(!claimed.mscrm.calls.some((c) =>
    c.method === 'setSetting'), 'claimed user not locked out');
  // Throwing flag read = unknown, never definitively absent.
  const broken = setup({ hasConnectedFeeder: false },
    SETTINGS('working', 'TRUE'));
  broken.env.userPropertiesThrow = true;
  assert.equal(broken.ctx._setupFlagAbsent_(), false);
  assert.equal(broken.ctx._healStaleResetState_(
    { SETUP_COMPLETE: 'TRUE' })['SETUP_COMPLETE'], 'TRUE');
  assert.ok(!broken.mscrm.calls.some((c) =>
    c.method === 'setSetting'), 'throwing read blocks the heal');
  // Throwing feeder check = unknown, also blocks the heal.
  const libDown = setup(
    { hasConnectedFeeder: new Error('library down') },
    SETTINGS('working', 'TRUE'));
  assert.equal(libDown.ctx._healStaleResetState_(
    { SETUP_COMPLETE: 'TRUE' })['SETUP_COMPLETE'], 'TRUE');
  assert.ok(!libDown.mscrm.calls.some((c) =>
    c.method === 'setSetting'), 'unknown feeder state blocks heal');
});

test('onOpen falls back to a toast when the dialogue cannot open', () => {
  const { env, ctx } = setup({ getSettings: {} }, SETTINGS('', 'FALSE'));
  env.htmlThrows = true;
  ctx.onOpen();
  const toasts = env.spreadsheet('bound1').toasts;
  assert.equal(toasts.length, 1);
  assert.ok(toasts[0].message.includes('needs setup'));
});

test('connected feeder arrives set up: no toast, operational menu', () => {
  // Luke Dec 22: VITAMAN Feeder showed the setup toast. A feeder
  // with FEEDER_BRAND set and connected back to its working
  // spreadsheet counts as set up even with SETUP_COMPLETE=FALSE
  // and no personal flag (older created copies).
  const rows = SETTINGS('feeder', 'FALSE').concat([
    ['FEEDER_BRAND', 'Brand 1', false],
    ['WORKING_SHEET_URL',
      'https://docs.google.com/spreadsheets/d/work1', false],
  ]);
  const { env, ctx, mscrm } = setup(null, rows);
  env.htmlThrows = true; // dialogue cannot open: toast would show
  ctx.onOpen();
  assert.equal(env.spreadsheet('bound1').toasts.length, 0,
    'no setup toast on a connected feeder');
  assert.equal(env.dialogs.length, 0, 'no setup dialogue either');
  const menu = env.menus.filter((m) => m.added).pop();
  assert.ok(menu.handlers().includes('menuCompile'),
    'operational feeder menu, not setup-only');
  assert.ok(menu.handlers().includes('menuAddLeadSheet'),
    'feeder menu offers Add a lead sheet (Luke, Dec 22)');
  assert.ok(!menu.labels().some((l) => l.startsWith('Set up this')),
    'no setup-only item (Maintenance Setup/authorize is fine)');
  assert.ok(mscrm.calls.some((c) => c.method === 'setSetting' &&
    c.args[1] === 'SETUP_COMPLETE' && c.args[2] === 'TRUE'),
    'heal stamps SETUP_COMPLETE TRUE');
  assert.ok(env.userProperties.has('MSCRM_SETUP_DONE_bound1'),
    'personal setup flag recorded for the creator');
  assert.equal(ctx._firstRunState_().firstRun, false);
  // Unconnected feeder (no working URL) still first-runs.
  const bare = setup(null, SETTINGS('feeder', 'FALSE').concat([
    ['FEEDER_BRAND', 'Brand 1', false],
  ]));
  assert.equal(bare.ctx._firstRunState_().firstRun, true);
});

test('onOpenInstallable prepares by role once setup is complete', () => {
  const feeder = setup(null, SETTINGS('feeder', 'TRUE'));
  feeder.ctx._markSetupDone_();
  feeder.ctx.onOpenInstallable();
  assert.deepEqual(plain(feeder.mscrm.calls), [
    { method: 'ensureWelcomeSheet', args: ['bound1', false, false] },
    { method: 'prepareFeeder', args: ['bound1'] }]);
  assert.equal(feeder.env.dialogs.length, 0);
  const working = setup(null, SETTINGS('working', 'TRUE'));
  working.ctx._markSetupDone_();
  working.ctx.onOpenInstallable();
  // Working + no feeder yet: Getting Started stays visible as guide.
  assert.deepEqual(plain(working.mscrm.calls), [
    // buildMenu_ staging check, then _syncWelcome_ guide check.
    { method: 'hasConnectedFeeder', args: ['bound1'] },
    { method: 'hasConnectedFeeder', args: ['bound1'] },
    { method: 'ensureWelcomeSheet', args: ['bound1', true, false] },
    { method: 'prepareWorking', args: ['bound1'] },
    { method: 'warmCaches', args: ['bound1'] },
    { method: 'takeTickedLeads', args: ['bound1'] }]);
  const incomplete = setup(null, SETTINGS('working', 'FALSE'));
  incomplete.ctx.onOpenInstallable();
  assert.deepEqual(plain(incomplete.mscrm.calls),
    [{ method: 'setTabVisibilityForFirstRun',
       args: ['bound1', true] }],
    'no preparation before setup completes; only Getting Started shown');
  assert.equal(incomplete.env.dialogs.length, 1);
});

test('ensureSetupTrigger_ installs once; removeSetupTrigger_ deletes', () => {
  const { env, ctx } = setup();
  ctx.ensureSetupTrigger_();
  ctx.ensureSetupTrigger_();
  assert.equal(env.triggers.length, 1);
  assert.equal(env.triggers[0].getHandlerFunction(),
    'onOpenInstallable');
  env.triggers.push({ getHandlerFunction: () => 'otherHandler' });
  ctx.removeSetupTrigger_();
  assert.deepEqual(env.triggers.map((t) => t.getHandlerFunction()),
    ['otherHandler']);
});

test('ensureEditTrigger_ installs the authorized tick trigger once', () => {
  // Luke, Dec 22: brand-page ticks died in the simple onEdit
  // trigger (unauthorized). The installable edit trigger is the
  // only tick handler; removeSetupTrigger_ clears it too.
  const { env, ctx } = setup();
  ctx.ensureEditTrigger_();
  ctx.ensureEditTrigger_();
  assert.equal(env.triggers.length, 1);
  assert.equal(env.triggers[0].getHandlerFunction(),
    'onEditInstallable');
  ctx.removeSetupTrigger_();
  assert.equal(env.triggers.length, 0);
});

test('onEditInstallable forwards ticks, toasts result and failure', () => {
  const { ctx, mscrm } = setup();
  const event = (value) => ({
    range: {
      getSheet: () => ({ getName: () => 'Brand 1' }),
      getRow: () => 2, getColumn: () => 1,
    },
    value,
  });
  ctx.onEditInstallable(event('TRUE'));
  ctx.onEditInstallable(event(true));
  ctx.onEditInstallable(event('FALSE'));
  ctx.onEditInstallable(null);
  ctx.onEditInstallable({});
  assert.deepEqual(plain(mscrm.calls), [
    { method: 'handleBrandPageEdit',
      args: ['bound1', 'Brand 1', 2, 1, true] },
    { method: 'handleBrandPageEdit',
      args: ['bound1', 'Brand 1', 2, 1, true] },
    { method: 'handleBrandPageEdit',
      args: ['bound1', 'Brand 1', 2, 1, false] },
  ]);
  const broken = setup({
    handleBrandPageEdit: new Error('library down'),
  });
  broken.ctx.onEditInstallable(event('TRUE')); // must not throw
  const toasts = broken.env.spreadsheet('bound1').toasts;
  assert.equal(toasts.length, 1, 'failure is toasted, not silent');
  assert.ok(toasts[0].message.includes('Lead transfer failed'));
  assert.ok(toasts[0].message.includes('library down'));
  // No simple onEdit handler remains to double-fire a tick.
  assert.equal(ctx.onEdit, undefined);
});

test('_dialog_ opens the HTML file at the requested size', () => {
  const { env, ctx } = setup();
  ctx._dialog_('SetupDialogue', 'Title', 560, 640);
  assert.equal(env.dialogs[0].title, 'Title');
  assert.equal(env.dialogs[0].html.file, 'SetupDialogue');
  assert.equal(env.dialogs[0].html.width, 560);
  assert.equal(env.dialogs[0].html.height, 640);
  ctx._dialog_('SetupDialogue', 'Default size');
  assert.equal(env.dialogs[1].html.width, 520);
  assert.equal(env.dialogs[1].html.height, 560);
});

// Each dialogue opener: exact file, title and size.
[
  ['openSetup', 'SetupDialogue', 'Set up MS-CRM', 560, 640],
  ['openEmailDialogue', 'TemplateDesigner', 'Send email', 920, 760],
  ['openAddFeeder', 'CreateSheetDialogue',
   'Add a feeder spreadsheet', 520, 600],
  ['openYourDetails', 'YourDetailsDialogue',
   'Your details', 520, 680],
  ['openCreateWorking', 'CreateSheetDialogue',
   'Create a working spreadsheet', 520, 520],
].forEach(([fn, file, title, width, height]) => {
  test(fn + ' opens ' + file, () => {
    const { env, ctx } = setup();
    ctx[fn]();
    assert.equal(env.dialogs.length, 1);
    assert.equal(env.dialogs[0].html.file, file);
    assert.equal(env.dialogs[0].title, title);
    assert.equal(env.dialogs[0].html.width, width);
    assert.equal(env.dialogs[0].html.height, height);
  });
});

test('openFilterPrompt full flow applies the filter via the library', () => {
  const { env, ctx, mscrm } = setup({
    filterBrandPage: { ok: true, field: 'Industry', value: 'Retail' },
  });
  env.promptQueue.push(
    { button: 'OK', text: ' Brand 1 ' },
    { button: 'OK', text: 'Industry' },
    { button: 'OK', text: ' Retail ' });
  ctx.openFilterPrompt();
  assert.deepEqual(plain(mscrm.calls), [{
    method: 'filterBrandPage',
    args: ['bound1', 'Brand 1', 'Industry', 'Retail'],
  }]);
  assert.deepEqual(env.alerts, ['Filter applied.']);
});

test('openFilterPrompt blank field clears without a value prompt', () => {
  const { env, ctx, mscrm } = setup({
    filterBrandPage: { ok: true, cleared: true },
  });
  env.promptQueue.push(
    { button: 'OK', text: 'Brand 1' },
    { button: 'OK', text: '  ' });
  ctx.openFilterPrompt();
  assert.equal(env.prompts.length, 2);
  assert.deepEqual(plain(mscrm.calls[0].args),
    ['bound1', 'Brand 1', '', '']);
});

test('openFilterPrompt cancel at any stage does nothing', () => {
  const stages = [
    [{ button: 'CANCEL', text: '' }],
    [{ button: 'OK', text: 'Brand 1' }, { button: 'CANCEL', text: '' }],
    [{ button: 'OK', text: 'Brand 1' },
     { button: 'OK', text: 'Industry' },
     { button: 'CANCEL', text: '' }],
  ];
  stages.forEach((answers) => {
    const { env, ctx, mscrm } = setup();
    env.promptQueue.push(...answers);
    ctx.openFilterPrompt();
    assert.equal(mscrm.calls.length, 0);
    assert.equal(env.alerts.length, 0);
  });
  // Library error is shown to the owner.
  const failing = setup({
    filterBrandPage: { ok: false, message: 'No brand page: Brand 9' },
  });
  failing.env.promptQueue.push(
    { button: 'OK', text: 'Brand 9' },
    { button: 'OK', text: 'Industry' },
    { button: 'OK', text: 'Retail' });
  failing.ctx.openFilterPrompt();
  assert.deepEqual(failing.env.alerts, ['No brand page: Brand 9']);
});

test('menuCompile opens mapping first when headers are unmapped', () => {
  const { env, ctx, mscrm } = setup({
    getHeaderMappingState: {
      tabs: [{ tab: 'Meta Leads', headers: [
        { name: 'full_name', mappedTo: 'Customer Name' },
        { name: 'mystery', mappedTo: '' },
      ] }],
      crmFields: [],
    },
  });
  ctx.menuCompile();
  assert.equal(env.alerts.length, 1);
  assert.ok(env.alerts[0].includes('1 new header(s)'));
  assert.equal(env.dialogs.length, 1);
  assert.equal(env.dialogs[0].html.file, 'MapHeadersDialogue');
  assert.equal(env.dialogs[0].html.templateProps.autoCompile, true);
  assert.ok(!mscrm.calls.some((c) => c.method === 'compileLeads'),
    'compile waits for the mapping save');
});

test('menuCompile compiles and reports counts and new fields', () => {
  const { env, ctx } = setup({
    getHeaderMappingState: { tabs: [], crmFields: [] },
    compileLeads: {
      ok: true, brand: 'Brand 1', compiled: 3, flagged: 1,
      skippedDuplicates: 2, newFields: ['loyalty_tier'],
    },
  });
  ctx.menuCompile();
  assert.equal(env.alerts.length, 1);
  assert.ok(env.alerts[0].includes('Compiled 3 new leads for Brand 1'));
  assert.ok(env.alerts[0].includes('Flagged: 1'));
  assert.ok(env.alerts[0].includes('Duplicates skipped: 2'));
  assert.ok(env.alerts[0].includes('New fields added: loyalty_tier'));
});

test('menuCompile reports failure and survives mapping-state errors', () => {
  const failing = setup({
    getHeaderMappingState: new Error('state unavailable'),
    compileLeads: { ok: false, message: 'Set FEEDER_BRAND first.' },
  });
  failing.ctx.menuCompile();
  assert.deepEqual(failing.env.alerts, ['Set FEEDER_BRAND first.']);
});

test('menuFeederStatus shows brand and counts', () => {
  const { env, ctx } = setup({
    feederStatus: {
      brand: 'Brand 1', compiler: 4, alreadyAdded: 2, flagged: 1,
    },
  });
  ctx.menuFeederStatus();
  assert.ok(env.alerts[0].includes('Brand: Brand 1'));
  assert.ok(env.alerts[0].includes('On compiler: 4'));
  assert.ok(env.alerts[0].includes('Already Added: 2'));
  const unset = setup({
    feederStatus: { brand: '', compiler: 0, alreadyAdded: 0, flagged: 0 },
  });
  unset.ctx.menuFeederStatus();
  assert.ok(unset.env.alerts[0].includes('(not set)'));
});

test('menuAddLeadSheet prompts, adds, and explains the flow', () => {
  const { env, ctx, mscrm } = setup({
    addSourceSheet: { ok: true, name: 'Website Leads', created: true },
  });
  env.promptQueue.push({ button: 'OK', text: 'Website Leads' });
  ctx.menuAddLeadSheet();
  assert.deepEqual(plain(mscrm.calls), [
    { method: 'addSourceSheet', args: ['bound1', 'Website Leads'] }]);
  assert.ok(env.alerts[0].includes(
    '"Website Leads" is now a lead sheet'));
  assert.ok(env.alerts[0].includes('column C'));
  assert.ok(env.alerts[0].includes('Map source headers'));
  // Cancel: nothing called, nothing alerted.
  const cancelled = setup();
  cancelled.env.promptQueue.push({ button: 'CANCEL', text: '' });
  cancelled.ctx.menuAddLeadSheet();
  assert.deepEqual(plain(cancelled.mscrm.calls), []);
  assert.deepEqual(cancelled.env.alerts, []);
  // Refusal is shown verbatim.
  const refused = setup({
    addSourceSheet: { ok: false, message: 'Already a lead sheet.' },
  });
  refused.env.promptQueue.push({ button: 'OK', text: 'Meta Leads' });
  refused.ctx.menuAddLeadSheet();
  assert.deepEqual(refused.env.alerts, ['Already a lead sheet.']);
});

test('menuRegenerate reports the brand pages ready', () => {
  const { env, ctx } = setup({
    regenerateBrandPages: { ok: true, brands: ['Brand 1', 'Brand 2'] },
  });
  ctx.menuRegenerate();
  assert.deepEqual(env.alerts, ['Brand pages ready: Brand 1, Brand 2']);
});

test('menuUpdateBlueprint reports success and failure', () => {
  const ok = setup({
    updateToBlueprint: { ok: true, role: 'working', blueprint: '1' },
  });
  ok.ctx.menuUpdateBlueprint();
  assert.deepEqual(ok.env.alerts,
    ['Updated to blueprint 1 (working).']);
  const bad = setup({
    updateToBlueprint: { ok: false, message: 'No role set yet.' },
  });
  bad.ctx.menuUpdateBlueprint();
  assert.deepEqual(bad.env.alerts, ['No role set yet.']);
});

test('apiAuthorize authorizes and installs setup + edit triggers', () => {
  const { env, ctx, mscrm } = setup({
    authorizeScopes: { ok: true, email: 'owner@example.com' },
  });
  const res = ctx.apiAuthorize();
  assert.equal(res.ok, true);
  assert.deepEqual(plain(mscrm.calls),
    [{ method: 'authorizeScopes', args: ['bound1'] }]);
  assert.deepEqual(env.triggers.map((t) => t.getHandlerFunction()),
    ['onOpenInstallable', 'onEditInstallable']);
});

// api* pass-throughs: exact library delegation with the bound ID.
[
  ['apiGetSettings', [], 'getSettings', ['bound1']],
  ['apiGetQueue', [], 'getQueue', ['bound1']],
  ['apiSaveOutcome', [{ record: {} }], 'saveOutcome',
   ['bound1', { record: {} }]],
  ['apiPrepareEmail', ['Brand 1', 'Pricing', { Email: 'a@example.com' }],
   'prepareEmail',
   ['bound1', 'Brand 1', 'Pricing', { Email: 'a@example.com' }, undefined]],
  ['apiSendEmail', ['Brand 1', 'Pricing', {}, 'tok'],
   'sendEmail', ['bound1', 'Brand 1', 'Pricing', {}, 'tok', undefined]],
  ['apiSaveTemplateEdits',
   ['Brand 1', 'Pricing', 'Subject', 'Words', { Email: 'a@example.com' }],
   'saveTemplateEdits',
   ['bound1', 'Brand 1', 'Pricing', 'Subject', 'Words',
    { Email: 'a@example.com' }, undefined]],
  ['apiInfoSelection', [], 'getInfoSelection', ['bound1']],
  ['apiSendEditorState', [], 'getSendEditorState', ['bound1']],
  ['apiListAliases', [], 'listAliases', []],
  ['apiCompile', [], 'compileLeads', ['bound1']],
  ['apiHeaderMappingState', [], 'getHeaderMappingState', ['bound1']],
  ['apiSaveHeaderMappings', [[{ tab: 'Meta Leads' }]],
   'saveHeaderMappings', ['bound1', [{ tab: 'Meta Leads' }]]],
].forEach(([fn, args, method, expectedArgs]) => {
  test(fn + ' delegates to MSCRM.' + method, () => {
    const sentinel = { sentinel: fn };
    const { ctx, mscrm } = setup({ [method]: sentinel });
    assert.equal(ctx[fn](...args), sentinel,
      'library result returned untouched');
    assert.equal(mscrm.calls.length, 1);
    assert.equal(mscrm.calls[0].method, method);
    assert.deepEqual(plain(mscrm.calls[0].args),
      plain(expectedArgs));
  });
});

test('apiConnectFeeder delegates, remembers feeder, guide hides, menu rebuilds', () => {
  const sentinel = { ok: true,
    url: 'https://docs.google.com/spreadsheets/d/feederId1234567890' };
  const { env, ctx, mscrm } = setup({ connectFeeder: sentinel },
    SETTINGS('working', 'TRUE'));
  ctx._markSetupDone_();
  assert.equal(
    ctx.apiConnectFeeder('Brand 1', sentinel.url),
    sentinel);
  assert.equal(env.userProperties.get(
    'MSCRM_FEEDER_bound1_Brand%201'), 'feederId1234567890',
    'connected feeder ID remembered per person');
  assert.deepEqual(plain(mscrm.calls), [
    { method: 'connectFeeder',
      args: ['bound1', 'Brand 1', sentinel.url] },
    { method: 'setTabVisibilityForFirstRun',
      args: ['bound1', false] },
  ]);
  const rebuilt = env.menus.filter((m) => m.added).pop();
  assert.ok(rebuilt.handlers().includes('openSidebar'),
    'full menu after connecting first feeder');
  // A failed connect remembers nothing.
  const failed = setup({ connectFeeder: { ok: false } });
  failed.ctx.apiConnectFeeder('Brand 9',
    'https://docs.google.com/spreadsheets/d/feederId9999999999');
  assert.equal(failed.ctx._hasRememberedFeeder_(), false);
});

test('apiRunSetup runs setup then ensures the triggers', () => {
  const { env, ctx, mscrm } = setup({
    runSetup: { ok: true, role: 'working' },
  });
  const res = ctx.apiRunSetup('working', { brands: ['Brand 1'] });
  assert.equal(res.ok, true);
  assert.deepEqual(plain(mscrm.calls), [
    { method: 'runSetup',
      args: ['bound1', 'working', { brands: ['Brand 1'] }] },
    { method: 'setTabVisibilityForFirstRun',
      args: ['bound1', false] },
    { method: 'getSettings', args: ['bound1'] },
    { method: 'hasConnectedFeeder', args: ['bound1'] },
    { method: 'ensureWelcomeSheet', args: ['bound1', true, false] },
    // Menu rebuild after setup re-reads settings (no local role).
    { method: 'getSettings', args: ['bound1'] },
  ]);
  assert.deepEqual(env.triggers.map((t) => t.getHandlerFunction()),
    ['onOpenInstallable', 'onEditInstallable']);
  // Omitted opts default to an empty object.
  ctx.apiRunSetup('feeder');
  assert.deepEqual(plain(mscrm.calls[6].args), ['bound1', 'feeder', {}]);
});

test('apiCreateSheet delegates, feeder creation hides Getting Started', () => {
  const { env, ctx, mscrm } = setup({
    createSheetFromTemplate: { ok: true, id: 'copy1' },
  }, SETTINGS('working', 'TRUE'));
  ctx._markSetupDone_();
  ctx.apiCreateSheet('feeder', 'Brand 2 Feeder',
    { feederBrand: 'Brand 2' });
  ctx.apiCreateSheet('working', 'Second Rep');
  assert.deepEqual(plain(mscrm.calls), [
    { method: 'createSheetFromTemplate',
      args: ['bound1', 'feeder', 'Brand 2 Feeder',
        { feederBrand: 'Brand 2' }] },
    // Role designated in the new spreadsheet's Settings at
    // creation; feeder also stamped complete for its creator.
    { method: 'setSetting', args: ['copy1', 'SHEET_ROLE', 'feeder'] },
    { method: 'setSetting', args: ['copy1', 'SETUP_COMPLETE', 'TRUE'] },
    // First feeder exists now: Getting Started guide hides.
    { method: 'setTabVisibilityForFirstRun',
      args: ['bound1', false] },
    { method: 'createSheetFromTemplate',
      args: ['bound1', 'working', 'Second Rep', {}] },
    { method: 'setSetting', args: ['copy1', 'SHEET_ROLE', 'working'] },
  ]);
  assert.equal(env.userProperties.get(
    'MSCRM_FEEDER_bound1_Brand%202'), 'copy1',
    'created feeder ID remembered per person, keyed by brand');
  const rebuilt = env.menus.filter((m) => m.added).pop();
  assert.ok(rebuilt.handlers().includes('openSidebar'),
    'full menu after creating first feeder');
});

test('_firstRunKey_ _firstRunState_ _markSetupDone_ _syncWelcome_ apiFirstRunState apiClaimSheet openWelcome first-run detection', () => {
  const fresh = setup(null, SETTINGS('working', 'TRUE'));
  assert.equal(fresh.ctx._firstRunKey_('bound1'),
    'MSCRM_SETUP_DONE_bound1');
  assert.deepEqual(plain(fresh.ctx._firstRunState_()),
    { firstRun: true, setupComplete: true, role: 'working' });
  assert.deepEqual(plain(fresh.ctx.apiFirstRunState()),
    { firstRun: true, setupComplete: true, role: 'working' });
  fresh.ctx._syncWelcome_();
  assert.deepEqual(plain(fresh.mscrm.calls),
    [{ method: 'setTabVisibilityForFirstRun',
       args: ['bound1', true] }],
    'first run shows only Getting Started');
  // Claiming records the flag and changes nothing else.
  const claimed = plain(fresh.ctx.apiClaimSheet());
  assert.deepEqual(plain(fresh.mscrm.calls.slice(1)), [
    { method: 'setSetting',
      args: ['bound1', 'SETUP_COMPLETE', 'TRUE'] },
    { method: 'setTabVisibilityForFirstRun',
      args: ['bound1', false] },
    { method: 'hasConnectedFeeder', args: ['bound1'] },
    { method: 'ensureWelcomeSheet', args: ['bound1', true, false] },
    // Menu rebuild staging check (no feeder yet).
    { method: 'hasConnectedFeeder', args: ['bound1'] },
  ], 'claiming exposes sheets, Getting Started stays as guide');
  assert.equal(claimed.firstRun, false);
  assert.equal(fresh.ctx._firstRunState_().firstRun, false);
  assert.ok(fresh.env.userProperties.has('MSCRM_SETUP_DONE_bound1'));
  // Self-heal: flag present but every role sheet hidden
  // behind Getting Started (v23 claim bug) exposes sheets on open.
  const stuck = setup(null, SETTINGS('working', 'TRUE'));
  stuck.env.seed('bound1', 'Getting Started',
    [['Welcome to your CRM']]);
  stuck.env.sheet('bound1', 'Settings').hideSheet();
  stuck.ctx._markSetupDone_();
  stuck.ctx._syncWelcome_();
  assert.deepEqual(plain(stuck.mscrm.calls),
    [{ method: 'setTabVisibilityForFirstRun',
       args: ['bound1', false] }], 'stuck Getting-Started-only state heals');
  // A different document is still first-run for this person.
  fresh.ctx._markSetupDone_('other9');
  assert.ok(fresh.env.userProperties.has('MSCRM_SETUP_DONE_other9'));
  fresh.ctx.openWelcome();
  assert.deepEqual(plain(fresh.mscrm.calls[fresh.mscrm.calls.length - 1]),
    { method: 'ensureWelcomeSheet', args: ['bound1', true] },
    'Show Getting Started page unhides the guide');
  // Reset state (Luke Dec 22, 2026): personal flag still set but
  // SETUP_COMPLETE=FALSE and saved brands present — still first
  // run, so the setup dialogue starts with no brands pre-filled.
  const reset = setup(null, SETTINGS('working', 'FALSE'));
  reset.ctx._markSetupDone_();
  assert.deepEqual(plain(reset.ctx.apiFirstRunState()),
    { firstRun: true, setupComplete: false, role: 'working' },
    'SETUP_COMPLETE=FALSE is first run even with the flag set');
  // Properties failure never reports first-run (never wipes).
  const broken = setup(null, SETTINGS('working', 'TRUE'));
  broken.env.userPropertiesThrow = true;
  assert.equal(broken.ctx._firstRunState_().firstRun, false);
  broken.ctx._markSetupDone_(); // must not throw
});

test('_forgetFeeder_ menuDisconnectFeeder pick, confirm, restage', () => {
  let feeders = [
    { brand: 'Brand 1', url: 'https://example.com/feed1' },
    { brand: 'Brand 2', url: 'https://example.com/feed2' },
  ];
  const { env, ctx, mscrm } = setup({
    listConnectedFeeders: () => feeders,
    disconnectFeeder: (id, brand) => {
      feeders = feeders.filter((f) => f.brand !== brand);
      return { ok: true, brand, url: 'https://example.com/x',
        importsCleared: 1 };
    },
    hasConnectedFeeder: () => feeders.length > 0,
  }, SETTINGS('working', 'TRUE'));
  ctx._markSetupDone_();
  ctx._rememberFeeder_('Brand 1', 'feederId1111111111abcd');
  ctx._rememberFeeder_('Brand 2', 'feederId2222222222abcd');
  // Full working menu offers disconnect under Maintenance.
  ctx.buildMenu_({ SHEET_ROLE: 'working',
    SETUP_COMPLETE: 'TRUE' });
  const maintenance = env.menus.filter((m) => m.added).pop()
    .items.find((i) => i.type === 'submenu' &&
      i.menu.name === 'Maintenance').menu;
  assert.ok(maintenance.labels().some((l) =>
    l.startsWith('Disconnect a feeder spreadsheet')),
    'disconnect under Maintenance');
  // Cancelling the pick changes nothing.
  env.promptQueue.push({ button: 'CANCEL', text: '' });
  ctx.menuDisconnectFeeder();
  assert.equal(feeders.length, 2);
  assert.ok(env.prompts[0].message.includes('1. Brand 1 Feeder'),
    'connected feeders listed');
  assert.ok(env.prompts[0].message.includes('2. Brand 2 Feeder'));
  // Unknown pick changes nothing.
  env.promptQueue.push({ button: 'OK', text: '9' });
  ctx.menuDisconnectFeeder();
  assert.equal(feeders.length, 2);
  assert.ok(env.alerts.some((a) =>
    a.includes('nothing was disconnected')));
  // Declining the confirmation changes nothing.
  env.promptQueue.push({ button: 'OK', text: 'Brand 1' });
  env.alertQueue.push('NO');
  ctx.menuDisconnectFeeder();
  assert.equal(feeders.length, 2);
  assert.equal(ctx._hasRememberedFeeder_(), true);
  // Confirming by number disconnects only that feeder, forgets
  // only its remembered ID, and rebuilds the menu.
  env.promptQueue.push({ button: 'OK', text: '1' });
  env.alertQueue.push('YES');
  ctx.menuDisconnectFeeder();
  assert.deepEqual(feeders.map((f) => f.brand), ['Brand 2']);
  assert.ok(mscrm.calls.some((c) =>
    c.method === 'disconnectFeeder' &&
    c.args[0] === 'bound1' && c.args[1] === 'Brand 1'));
  assert.ok(!env.userProperties.has(
    'MSCRM_FEEDER_bound1_Brand%201'),
    'disconnected brand remembered ID forgotten');
  assert.ok(env.userProperties.has(
    'MSCRM_FEEDER_bound1_Brand%202'),
    'other brand remembered ID kept');
  assert.ok(env.alerts.some((a) =>
    a.includes('Brand 1 Feeder is disconnected') &&
    a.includes('Add a feeder spreadsheet')),
    'done message gives the reconnect path');
  const rebuilt = env.menus.filter((m) => m.added).pop();
  assert.ok(rebuilt.handlers().includes('openSidebar'),
    'full menu rebuilt while a feeder remains');
  // _forgetFeeder_ alone is idempotent.
  ctx._forgetFeeder_('Brand 2');
  ctx._forgetFeeder_('Brand 2');
  assert.equal(ctx._hasRememberedFeeder_(), false);
  // Nothing connected: plain message, no prompt.
  feeders = [];
  const promptsBefore = env.prompts.length;
  ctx.menuDisconnectFeeder();
  assert.equal(env.prompts.length, promptsBefore);
  assert.ok(env.alerts.some((a) =>
    a.includes('nothing to disconnect')));
});

test('_clearSetupDone_ _forgetFeeders_ menuResetFirstRun reset disconnects all feeders', () => {
  for (const role of ['working', 'feeder']) {
    const { env, ctx, mscrm } = setup(null, SETTINGS(role, 'TRUE'));
    if (role === 'working') {
      ctx._rememberFeeder_('Brand 1', 'feederId1234567890abcd');
    }
    ctx.apiClaimSheet();
    assert.equal(ctx._firstRunState_().firstRun, false);
    // Full menu carries the reset under Maintenance.
    const full = env.menus.filter((m) => m.added).pop();
    assert.ok(full.labels().some((l) =>
      l.startsWith('Reset first-run (testing)')),
      role + ' Maintenance offers reset');
    // Declining the confirmation changes nothing.
    env.alertQueue.push('NO');
    ctx.menuResetFirstRun();
    assert.equal(ctx._firstRunState_().firstRun, false,
      role + ' NO keeps the flag');
    assert.ok(env.alerts.some((a) =>
      a.includes('disconnects ALL feeder spreadsheets')),
      'confirmation states reset disconnects all feeders');
    if (role === 'working') {
      assert.equal(ctx._hasRememberedFeeder_(), true,
        'NO keeps remembered feeder IDs');
    }
    // Confirming clears only the flag: Getting-Started-only visibility,
    // setup-only menu rebuilt, data/settings untouched.
    const callsBefore = mscrm.calls.length;
    env.alertQueue.push('YES');
    ctx.menuResetFirstRun();
    assert.equal(ctx._firstRunState_().firstRun, true,
      role + ' flag cleared');
    assert.ok(!env.userProperties.has('MSCRM_SETUP_DONE_bound1'));
    assert.deepEqual(plain(mscrm.calls.slice(callsBefore)),
      [{ method: 'disconnectAllFeeders', args: ['bound1'] },
       { method: 'clearPersonalSettings', args: ['bound1'] },
       { method: 'setSetting',
         args: ['bound1', 'SETUP_COMPLETE', 'FALSE'] },
       { method: 'setTabVisibilityForFirstRun',
         args: ['bound1', true] }],
      role + ' feeders disconnected, only Getting Started visible');
    assert.equal(ctx._hasRememberedFeeder_(), false,
      role + ' remembered feeder IDs forgotten');
    assert.ok(![...env.userProperties.keys()].some((k) =>
      k.startsWith('MSCRM_FEEDER_bound1_')),
      role + ' no MSCRM_FEEDER_ properties remain');
    const rebuilt = env.menus.filter((m) => m.added).pop();
    assert.deepEqual(rebuilt.handlers(), ['openSetup', 'openWelcome'],
      role + ' setup-only menu after reset');
    assert.ok(env.alerts.some((a) =>
      a.includes('CRM Menu') && a.includes('Set up this spreadsheet')),
      'done message gives the full path back');
    // Regression (Luke, Dec 22): reset left a feeder-only menu
    // live — the per-person flag read was stale/throwing, so
    // staging thought setup was claimed. SETUP_COMPLETE=FALSE
    // now forces setup-only even if the flag still reads set,
    // and a refresh rebuild keeps it until setup/claim.
    ctx._markSetupDone_(); // stale flag read
    ctx.buildMenu_({ SHEET_ROLE: role, SETUP_COMPLETE: 'FALSE' });
    assert.deepEqual(
      env.menus.filter((m) => m.added).pop().handlers(),
      ['openSetup', 'openWelcome'],
      role + ' setup-only after reset despite stale flag');
    ctx.apiClaimSheet(); // stamps SETUP_COMPLETE TRUE again
    assert.ok(mscrm.calls.some((c) => c.method === 'setSetting' &&
      c.args[2] === 'TRUE'), role + ' claim re-stamps complete');
    // _clearSetupDone_ alone is idempotent.
    ctx._clearSetupDone_();
    assert.equal(ctx._firstRunState_().firstRun, true);
  }
});

test('apiRunSetup and apiCreateSheet record the setup flag', () => {
  const { env, ctx } = setup({
    runSetup: { ok: true, role: 'working' },
    createSheetFromTemplate: { ok: true, id: 'copy7' },
  }, SETTINGS('working', 'TRUE'));
  assert.equal(ctx._firstRunState_().firstRun, true);
  ctx.apiRunSetup('working', { brands: ['Brand 1'], wipe: true });
  assert.equal(ctx._firstRunState_().firstRun, false,
    'setup completion marks this person + document');
  ctx.apiCreateSheet('feeder', 'Brand 2 Feeder',
    { feederBrand: 'Brand 2' });
  assert.ok(env.userProperties.has('MSCRM_SETUP_DONE_copy7'),
    'creator is marked as set up on the sheet they created');
});

test('setupWorkingFromEditor keeps existing brands, tolerates failure', () => {
  const { ctx, mscrm } = setup({
    getSettings: { USER_BRANDS: 'Brand 1, Brand 2' },
    runSetup: { ok: true, role: 'working' },
  });
  ctx.setupWorkingFromEditor();
  const run = mscrm.calls.find((c) => c.method === 'runSetup');
  assert.deepEqual(plain(run.args),
    ['bound1', 'working', { brands: 'Brand 1, Brand 2' }]);
  const broken = setup({
    getSettings: new Error('library down'),
    runSetup: { ok: true, role: 'working' },
  });
  broken.ctx.setupWorkingFromEditor();
  const brokenRun = broken.mscrm.calls
    .find((c) => c.method === 'runSetup');
  assert.deepEqual(plain(brokenRun.args),
    ['bound1', 'working', { brands: '' }]);
});

test('openMapHeaders passes the autoCompile flag to the template', () => {
  const { env, ctx } = setup();
  ctx.openMapHeaders(true);
  ctx.openMapHeaders();
  assert.equal(env.dialogs[0].html.file, 'MapHeadersDialogue');
  assert.equal(env.dialogs[0].title, 'Map source headers');
  assert.equal(env.dialogs[0].html.width, 560);
  assert.equal(env.dialogs[0].html.height, 620);
  assert.equal(env.dialogs[0].html.templateProps.autoCompile, true);
  assert.equal(env.dialogs[1].html.templateProps.autoCompile, false);
});

test('MapHeadersDialogue reads the library tabs/tab shape', () => {
  // Regression (Luke, Dec 22): the dialogue read r.sheets/t.sheet
  // while getHeaderMappingState returns { tabs: [{ tab, headers }] }
  // and saveHeaderMappings expects { tab, sourceField, crmField }.
  // The success handler died silently and the dialogue hung on
  // "Reading your source sheets…" forever. The harness does not
  // run dialogue client JS, so guard the field names in the HTML
  // against the library shape directly, in both bound copies.
  for (const dir of ['next/template', 'next/feeder-brand-1']) {
    const html = fs.readFileSync(
      path.join(ROOT, dir, 'MapHeadersDialogue.html'), 'utf8');
    assert.ok(html.includes('r.tabs'), dir + ' reads r.tabs');
    assert.ok(html.includes('esc(t.tab)'), dir + ' reads t.tab');
    assert.ok(html.includes('state.tabs'), dir + ' saves from state.tabs');
    assert.ok(html.includes('{tab:t.tab,sourceField:h.name'),
      dir + ' save payload carries tab');
    assert.ok(!html.includes('.sheets'),
      dir + ' no stale .sheets field');
    assert.ok(!html.includes('t.sheet'),
      dir + ' no stale t.sheet field');
    assert.ok(!html.includes('{sheet:'),
      dir + ' no stale sheet save key');
    assert.ok(html.includes('loadTimer'),
      dir + ' shows elapsed seconds while loading');
  }
});

test('Send email: same wide designer editor, preview-only + edit toggle', () => {
  // Luke, Dec 25: Send email calls the same editor as creating
  // a template, Send button sticky at the bottom; it opens
  // preview-only (no editable fields visible, looks exactly
  // like the preview) and "I want to edit this" reveals the
  // editing fields above the preview; toggling off returns to
  // preview-only with edits retained for the send.
  for (const dir of ['next/template', 'next/feeder-brand-1']) {
    const html = fs.readFileSync(
      path.join(ROOT, dir, 'TemplateDesigner.html'), 'utf8');
    assert.ok(html.includes("MODE==='send'") &&
      html.includes('apiSendEditorState') &&
      html.includes('apiSendEmail'),
      dir + ' send mode loads state and sends');
    assert.ok(html.includes('id="sendFields" style="display:none"') &&
      html.includes('id="createView" style="display:none"') &&
      html.includes('I want to edit this') &&
      html.includes('toggleSendEdit') &&
      html.includes('showSendMode') &&
      html.includes('Save edits') &&
      html.includes('Cancel edits'),
      dir + ' preview-only default, edit toggle reveals fields');
    assert.ok(html.indexOf('id="sendFields"') <
      html.indexOf('id="previewWrap"') &&
      html.indexOf('id="createView"') <
      html.indexOf('id="previewWrap"'),
      dir + ' editing fields appear above the preview');
    assert.ok(html.includes('id="sendBar"') &&
      html.includes('position:sticky;bottom:0') &&
      html.includes('id="sendTo"') &&
      html.includes('id="sendBtn"'),
      dir + ' sticky Send bar with recipient in both states');
    assert.ok(html.includes('id="sendTemplateRow"') &&
      html.includes('id="sendKey"') &&
      html.includes('selectSendTemplate') &&
      html.includes('resetSendEdits') &&
      html.includes("fillSelect('sendKey',titles") &&
      html.includes('approved templates for'),
      dir + ' template selector visible, select-and-load');
    assert.ok(html.indexOf('id="sendTemplateRow"') <
      html.indexOf('id="previewWrap"'),
      dir + ' selector above preview');
    assert.ok(html.includes('sendOpts') &&
      html.includes('opts.layout=collectLayout()'),
      dir + ' edits send via layout');
    // Luke, Dec 27: identical regular editor in send mode —
    // main header image field present, full grid shown for
    // every template on edit, two bottom buttons.
    assert.ok(html.includes('Main header image (hero banner)') &&
      html.includes('id="heroImage"') &&
      html.includes("editing?'block':'none'") &&
      !html.includes('sendEditing&&sendLayoutLoaded'),
      dir + ' identical editor, hero field, grid always on edit');
    assert.ok(!html.includes('Save template and send') &&
      !html.includes('Send without saving') &&
      html.includes('id="saveEditsBtn"') &&
      html.includes('id="cancelEditsBtn"') &&
      html.includes('id="cancelSendBtn"') &&
      html.includes('onclick="sendNow()">') &&
      html.includes('function saveEdits()') &&
      html.includes('function cancelEdits()') &&
      html.includes('sendSnapshot') &&
      html.includes('google.script.host.close()') &&
      html.includes('apiCreateTemplateFromLayout') &&
      html.includes('layout.approved=true'),
      dir + ' edit Save/Cancel edits, preview Send/Cancel, close on send');
    const stub = fs.readFileSync(
      path.join(ROOT, dir, 'EmailDialogue.html'), 'utf8');
    assert.ok(stub.includes('CRM Menu → Send email') &&
      !stub.includes('apiSendEmail'),
      dir + ' old narrow send dialogue retired to a pointer');
    const sidebar = fs.readFileSync(
      path.join(ROOT, dir, 'MS_CRM_Sidebar.html'), 'utf8');
    assert.ok(!sidebar.includes('apiSendEmail') &&
      !sidebar.includes('startInfoPoll') &&
      sidebar.includes('Save outcome'),
      dir + ' sidebar calling only, no email preview/poll');
  }
});

test('TemplateDesigner/CtaDesigner: designers hold building + saving', () => {
  for (const dir of ['next/template', 'next/feeder-brand-1']) {
    const tpl = fs.readFileSync(
      path.join(ROOT, dir, 'TemplateDesigner.html'), 'utf8');
    assert.equal((tpl.match(/id="preview"/g) || []).length, 1,
      dir + ' templates designer one preview');
    assert.ok(tpl.includes('Build or edit email templates — Templates') &&
      tpl.includes('id="newTitle"') &&
      tpl.includes('apiCreateTemplateFromLayout') &&
      tpl.includes('apiTemplateForEdit') &&
      tpl.includes('Save to template') &&
      tpl.includes('apiSaveTemplateEdits'),
      dir + ' create-from-grid + edit-saved + Save live here');
    const cta = fs.readFileSync(
      path.join(ROOT, dir, 'CtaDesigner.html'), 'utf8');
    assert.equal((cta.match(/id="preview"/g) || []).length, 1,
      dir + ' CTA designer one preview');
    assert.ok(cta.includes('Build or edit email templates — Call to actions') &&
      cta.includes('apiCallToActionState') &&
      cta.includes('apiSaveCallToAction') &&
      cta.includes('apiDeleteCallToAction') &&
      cta.includes('[BOOKING_LINK]'),
      dir + ' expandable CTA library designer');
    const footer = fs.readFileSync(
      path.join(ROOT, dir, 'FooterDesigner.html'), 'utf8');
    assert.ok(footer.includes(
      'Build or edit email templates — Footers') &&
      footer.includes('separate footer/signature for each brand'),
      dir + ' Footers designer, separate footer per brand');
    // Loading UX (Luke, Dec 24): every designer/send dialogue
    // shows Loading with fields disabled, failures at the top —
    // never a silent blank. Templates designer opens on the
    // lightweight state, not the full Send email state.
    for (const file of ['TemplateDesigner.html',
        'FooterDesigner.html', 'CtaDesigner.html']) {
      const html = fs.readFileSync(
        path.join(ROOT, dir, file), 'utf8');
      assert.ok(html.includes('id="loadMsg"') &&
        html.includes('setLoading(true') &&
        html.includes('failTop'),
        dir + ' ' + file + ' loading + top failure guards');
    }
    assert.ok(tpl.includes('apiTemplateDesignerState') &&
      tpl.includes('apiSendEditorState'),
      dir + ' designer lightweight state; send state separate');
  }
});

test('menuTemplates/menuCallToActions/apiTemplateForEdit open designers', () => {
  const { ctx, env, mscrm } = setup({
    getTemplateForEdit: { brand: 'Brand 1', key: 'Introduction',
      subject: 'Hi', editableText: 'Body', hasTemplate: true,
      templateLink: 'x' },
    getTemplateDesignerState: { brands: ['Brand 1'],
      brand: 'Brand 1', templatesByBrand: {},
      templateKeys: [], selectedKey: 'Introduction' },
    getCallToActionState: { brands: ['Brand 1'],
      brand: 'Brand 1', ctas: [] },
    saveCallToAction: { ok: true, message: 'saved', ctas: [] },
    deleteCallToAction: { ok: true, message: 'deleted',
      ctas: [] },
  });
  ctx.menuTemplates();
  assert.equal(env.dialogs[env.dialogs.length - 1].html.file,
    'TemplateDesigner');
  assert.equal(env.dialogs[env.dialogs.length - 1].title,
    'Build or edit email templates — Templates');
  ctx.menuCallToActions();
  assert.equal(env.dialogs[env.dialogs.length - 1].html.file,
    'CtaDesigner');
  assert.equal(env.dialogs[env.dialogs.length - 1].title,
    'Build or edit email templates — Call to actions');
  ctx.apiTemplateDesignerState();
  ctx.apiTemplateForEdit('Brand 1', 'Introduction');
  ctx.apiCallToActionState('Brand 1');
  ctx.apiSaveCallToAction('Brand 1',
    { title: 'Book a call', text: 'Book a call',
      link: '[BOOKING_LINK]', color: '#4a5568' }, '');
  ctx.apiDeleteCallToAction('Brand 1', 'Book a call');
  assert.deepEqual(plain(mscrm.calls).map((c) => c.method), [
    'getTemplateDesignerState', 'getTemplateForEdit',
    'getCallToActionState',
    'saveCallToAction', 'deleteCallToAction']);
});

test('menuPrepareFeeder prepares and explains the tick flow', () => {
  const { env, ctx, mscrm } = setup({ prepareFeeder: { ok: true } });
  ctx.menuPrepareFeeder();
  assert.deepEqual(plain(mscrm.calls),
    [{ method: 'prepareFeeder', args: ['bound1'] }]);
  assert.ok(env.alerts[0].includes('Import? checkboxes'));
});

test('menuPrepareWorking prepares and points at the dashboard table', () => {
  const { env, ctx, mscrm } = setup({ prepareWorking: { ok: true } });
  ctx.menuPrepareWorking();
  assert.deepEqual(plain(mscrm.calls),
    [{ method: 'prepareWorking', args: ['bound1'] }]);
  assert.ok(env.alerts[0].includes('AD:AF'));
});

test('menuRebuildDashboard reports placed, skipped and queue row', () => {
  const ok = setup({
    rebuildDashboardForm: {
      ok: true, placed: 66,
      skipped: ['Comments', 'Purchase'], queueRow: 40, queued: 0,
    },
  });
  ok.ctx.menuRebuildDashboard();
  assert.ok(ok.env.alerts[0].includes('66 fields placed'));
  assert.ok(ok.env.alerts[0].includes('Comments, Purchase'));
  assert.ok(ok.env.alerts[0].includes('row 40'));
  const bad = setup({
    rebuildDashboardForm: { ok: false, placed: 0 },
  });
  bad.ctx.menuRebuildDashboard();
  assert.deepEqual(bad.env.alerts,
    ['No Dashboard Header Location table found in Settings.']);
});

test('openSidebar shows the calling sidebar', () => {
  const { env, ctx } = setup();
  ctx.openSidebar();
  assert.equal(env.sidebars.length, 1);
  assert.equal(env.sidebars[0].file, 'MS_CRM_Sidebar');
  assert.equal(env.sidebars[0].title, 'MS CRM — Calling');
});

test('doGet serves the web app page', () => {
  const { ctx } = setup();
  const page = ctx.doGet({});
  assert.equal(page.file, 'MS_CRM_WebApp');
  assert.equal(page.title, 'MS CRM — Calling');
  assert.equal(page.xFrameMode, 'ALLOWALL');
  assert.deepEqual(page.metaTags,
    [{ name: 'viewport', content: 'width=device-width, initial-scale=1' }]);
});

test('SetupDialogue first-run state is top-level, claim needs no brands', () => {
  const fs = require('node:fs');
  const path = require('node:path');
  for (const dir of ['next/template', 'next/feeder-brand-1']) {
    const html = fs.readFileSync(
      path.join(__dirname, '..', dir, 'SetupDialogue.html'), 'utf8');
    const script = html.match(/<script>([\s\S]*)<\/script>/)[1];
    // Regression (Dec 22, 2026): firstRun init was trapped inside the
    // brand-row remove onclick, so setup() threw on an undefined
    // variable and the button silently did nothing.
    assert.ok(script.indexOf('var firstRun=false;') <
      script.indexOf('function addBrandRow'),
      dir + ': firstRun declared at top level before addBrandRow');
    assert.ok(!/remove\.onclick[\s\S]*?apiFirstRunState/.test(
      script.slice(script.indexOf('remove.onclick'),
        script.indexOf('row.appendChild'))),
      dir + ': first-run check not inside remove handler');
    new Function(script); // dialogue JS parses
    assert.match(html, /Record as mine/);
    assert.match(html, /Recording this spreadsheet as yours/);
    assert.match(html, /Add at least one brand/);
    // No role choice (Dec 22, 2026): setup always makes the
    // working spreadsheet; feeders are assigned on creation.
    assert.doesNotMatch(html, /name="role"/);
    assert.doesNotMatch(html, /This sheet is a/);
    assert.match(html, /apiRunSetup\('working',opts\)/);
  }
});

test('CreateSheetDialogue feeder mode: brand dropdown, auto-name, no kind/name fields', () => {
  const fs = require('node:fs');
  const path = require('node:path');
  for (const dir of ['next/template', 'next/feeder-brand-1']) {
    const html = fs.readFileSync(
      path.join(__dirname, '..', dir, 'CreateSheetDialogue.html'), 'utf8');
    assert.doesNotMatch(html, /Kind of sheet/);
    assert.doesNotMatch(html, /Name for the new sheet/);
    assert.doesNotMatch(html, /<h2>Create a new/);
    assert.match(html, /id="brandSelect"/);
    assert.match(html, /Add a new brand/);
    assert.match(html, /brand\+' Feeder'/);
    assert.match(html, /apiCreateSheet\(MODE,name,\{feederBrand:brand\}\)/);
    assert.match(html, /USER_BRANDS/);
    const script = html.match(/<script>([\s\S]*)<\/script>/)[1]
      .replace("<?= mode ?>", 'feeder');
    new Function(script); // dialogue JS parses
  }
});

test('SetupDialogue brands start blank on first run', () => {
  const fs = require('node:fs');
  const path = require('node:path');
  for (const dir of ['next/template', 'next/feeder-brand-1']) {
    const html = fs.readFileSync(
      path.join(__dirname, '..', dir, 'SetupDialogue.html'), 'utf8');
    assert.match(html, /if\(firstRun\)return; \/\/ first run: brands stay blank/);
    // SETUP_COMPLETE=FALSE counts as first run too, and saved
    // brands are held back until the state check resolves.
    assert.match(html, /state\.setupComplete===false/);
    assert.match(html, /if\(!firstRunKnown\|\|firstRun/);
    assert.doesNotMatch(html, /VITAMAN|Envirocleanse/);
  }
});

test('apiOpenYourDetailsChained apiOpenAddFeederChained apiSaveYourDetails chain', () => {
  const { env, ctx, mscrm } = setup(
    { saveYourDetails: { ok: true } });
  assert.equal(ctx.apiOpenYourDetailsChained(), true);
  assert.equal(env.dialogs[0].html.file, 'YourDetailsDialogue');
  assert.equal(env.dialogs[0].title, 'Your details');
  assert.equal(ctx.apiOpenAddFeederChained(), true);
  assert.equal(env.dialogs[1].html.file, 'CreateSheetDialogue');
  assert.equal(env.dialogs[1].title, 'Add a feeder spreadsheet');
  const res = ctx.apiSaveYourDetails({ fullName: 'Jane Smith' });
  assert.equal(res.ok, true);
  assert.deepEqual(plain(mscrm.calls), [{
    method: 'saveYourDetails',
    args: ['bound1', { fullName: 'Jane Smith' }],
  }]);
});

test('dialogue chain: setup -> Your details -> Add a feeder, skip stops', () => {
  const fs = require('node:fs');
  const path = require('node:path');
  for (const dir of ['next/template', 'next/feeder-brand-1']) {
    const setupHtml = fs.readFileSync(
      path.join(__dirname, '..', dir, 'SetupDialogue.html'), 'utf8');
    assert.match(setupHtml, /apiOpenYourDetailsChained\(\)/);
    assert.match(setupHtml, /Opening Your details/);
    const details = fs.readFileSync(
      path.join(__dirname, '..', dir, 'YourDetailsDialogue.html'),
      'utf8');
    assert.match(details, /apiSaveYourDetails\(details\)/);
    assert.match(details, /apiOpenAddFeederChained\(\)/);
    assert.match(details, /Skip for now/);
    for (const id of ['fullName', 'mobile', 'email', 'company',
      'companyAddress', 'companyPhone', 'website', 'bookingLink',
      'tagline']) assert.match(details, new RegExp('id="' + id + '"'));
    const script = details.match(/<script>([\s\S]*)<\/script>/)[1]
      .replace("<?= chained ?>", 'yes');
    new Function(script);
    const feeder = fs.readFileSync(
      path.join(__dirname, '..', dir, 'CreateSheetDialogue.html'),
      'utf8');
    assert.match(feeder, /Create a new feeder/);
    assert.match(feeder, /Connect an existing feeder/);
    assert.match(feeder, /apiConnectFeeder\(brand,url\)/);
    assert.match(feeder, /id="feederUrl"/);
  }
});

test('menuLogCallTime/menuCreateTemplateFiles delegate and report', () => {
  const { env, ctx, mscrm } = setup({
    logCallTime: { ok: true, at: '2026-12-22T19:00:00Z',
      customerNumber: 'BRAN-1001' },
    createEmailTemplateFiles: { ok: true, created: 15,
      existing: 0, folder: 'MS-CRM Email Templates' },
  });
  ctx.menuLogCallTime();
  ctx.menuCreateTemplateFiles();
  assert.deepEqual(plain(mscrm.calls), [
    { method: 'logCallTime', args: ['bound1'] },
    { method: 'createEmailTemplateFiles', args: ['bound1'] },
  ]);
  assert.ok(env.alerts[0].includes('15 created'));
});

test('apiEmailDialogueState/apiCreateTemplateFiles pass through', () => {
  const { ctx, mscrm } = setup({
    getEmailDialogueState: { brands: [], templateKeys: [],
      lead: null, selectedKey: 'Introduction', templateLinks: {} },
    createEmailTemplateFiles: { ok: true, created: 0,
      existing: 15, folder: 'MS-CRM Email Templates' },
  });
  ctx.apiEmailDialogueState();
  ctx.apiCreateTemplateFiles();
  assert.deepEqual(plain(mscrm.calls), [
    { method: 'getEmailDialogueState', args: ['bound1'] },
    { method: 'createEmailTemplateFiles', args: ['bound1'] },
  ]);
});

test('apiCreateTemplateFromLayout/apiTemplateImages/apiRemoveTemplateImage pass through', () => {
  const { ctx, mscrm } = setup({
    createTemplateFromLayout: { ok: true, created: 1, existing: 0,
      folder: 'MS-CRM Email Templates/Brand 1', link: 'x' },
    getTemplateImages: ['https://x.example/a.jpg'],
    removeTemplateImage: { ok: true },
  });
  ctx.apiCreateTemplateFromLayout('Brand 1', 'Introduction', {});
  ctx.apiTemplateImages('Brand 1', 'Introduction');
  ctx.apiRemoveTemplateImage('Brand 1', 'Introduction',
    'https://x.example/a.jpg');
  assert.deepEqual(plain(mscrm.calls).map((c) => c.method), [
    'createTemplateFromLayout', 'getTemplateImages',
    'removeTemplateImage']);
});

test('apiListDriveImages passes through', () => {
  const { ctx, mscrm } = setup({
    listDriveImages: [{ id: 'x', name: 'a.jpg', url: 'u',
      thumbnail: 't' }],
  });
  ctx.apiListDriveImages();
  assert.deepEqual(plain(mscrm.calls).map((c) => c.method),
    ['listDriveImages']);
});

test('menuDesignFooter/apiFooterDesign/apiSaveFooterDesign', () => {
  const { ctx, env, mscrm } = setup({
    getFooterDesign: { brands: ['Brand 1'], brand: 'Brand 1',
      design: {}, hasFooter: false },
    saveFooterDesign: { ok: true, created: 1, existing: 0,
      folder: 'MS-CRM Email Templates/Brand 1', link: 'x' },
  });
  ctx.menuDesignFooter();
  assert.equal(env.dialogs[env.dialogs.length - 1].title,
    'Build or edit email templates — Footers');
  ctx.apiFooterDesign('Brand 1');
  ctx.apiSaveFooterDesign('Brand 1', {});
  assert.deepEqual(plain(mscrm.calls).map((c) => c.method), [
    'getFooterDesign', 'saveFooterDesign']);
});

test('onEditInstallable Info pick opens send editor, records result', () => {
  // Luke, Dec 25: Info to be sent dropdown selection calls the
  // wide designer send editor preview-only; outcome recorded
  // in LAST_EDITOR_OPEN_RESULT, fallback toast if blocked.
  const ok = setup({
    handleDashboardFormEdit: { ok: true, infoSelected: 'Intro' },
  });
  const event = {
    range: {
      getSheet: () => ({ getName: () => 'Action Dashboard' }),
      getRow: () => 5, getColumn: () => 2,
    },
    value: 'Intro',
  };
  ok.ctx.onEditInstallable(event);
  assert.equal(ok.env.dialogs.length, 1, 'editor dialogue opened');
  assert.equal(ok.env.dialogs[0].html.file, 'TemplateDesigner');
  assert.match(
    ok.env.userProperties.get('LAST_EDITOR_OPEN_RESULT') || '',
    /opened: Intro/);
  // WYSIWYG present in send-mode edit portion (after toggle):
  // toolbar + contenteditable title/row halves are in the same
  // designer file send mode reveals.
  for (const dir of ['next/template', 'next/feeder-brand-1']) {
    const html = fs.readFileSync(
      path.join(ROOT, dir, 'TemplateDesigner.html'), 'utf8');
    assert.ok(html.includes('attachToolbar'),
      dir + ' WYSIWYG toolbar present');
    assert.ok(html.includes('contenteditable="true"'),
      dir + ' contenteditable text halves/title');
    assert.ok(html.includes('execCommand'),
      dir + ' toolbar formatting commands wired');
    assert.ok(html.includes('attachAllToolbars'),
      dir + ' per-field toolbars attached');
    assert.ok(html.includes('Big headline'),
      dir + ' headline sizes in toolbar');
  }
});

test('v71 Settings menu: openSettings menuWatchTutorial apiSettingsDialogueState apiSaveSettingsDialogue apiOpenCallToActionsForBrand apiReturnToSettings _themeCss_ _themedHtml_', () => {
  const { env, ctx } = setup({
    getSettingsDialogueState: { brands: [] },
    saveSettingsDialogue: { ok: true, message: 'Settings saved.' },
  }, SETTINGS('working', 'TRUE'));
  ctx.openSettings();
  assert.equal(env.dialogs.at(-1).html.file, 'SettingsDialogue');
  assert.deepEqual(plain(ctx.apiSettingsDialogueState()),
    { brands: [] });
  assert.equal(ctx.apiSaveSettingsDialogue({}).ok, true);
  assert.equal(ctx.apiOpenCallToActionsForBrand('Brand 1'), true);
  assert.equal(env.dialogs.at(-1).html.file, 'CtaDesigner');
  assert.equal(
    ctx.apiOpenCallToActionsForBrand('Brand 1', 'settings'),
    true);
  assert.equal(env.dialogs.at(-1).html.file, 'CtaDesigner');
  assert.equal(ctx.apiReturnToSettings(), true);
  assert.equal(env.dialogs.at(-1).html.file, 'SettingsDialogue');
  // No tutorial link yet: plain alert, no dialogue.
  const before = env.dialogs.length;
  ctx.menuWatchTutorial();
  assert.equal(env.dialogs.length, before);
  // Appearance theming helpers.
  assert.match(ctx._themeCss_(), /--mscrm-bg:/);
  const themed = ctx._themedHtml_(
    { getContent: () => '<html><head><style>:root{}</style></head></html>',
      setWidth() { return this; }, setHeight() { return this; } });
  assert.ok(themed);
  // Settings dialogue file carries Help/tutorial + brand cards.
  for (const dir of ['next/template', 'next/feeder-brand-1']) {
    const html = fs.readFileSync(
      path.join(ROOT, dir, 'SettingsDialogue.html'), 'utf8');
    assert.ok(html.includes('Tutorial video link'), dir);
    assert.ok(html.includes('Add another brand'), dir);
    assert.ok(html.includes('Primary colour'), dir);
    assert.ok(html.includes('Feeder spreadsheet'), dir);
    assert.ok(!html.includes('New status'), dir);
    // v73: Settings saves before jumping to Call to actions;
    // a refused save stays put; Close guards unsaved changes.
    assert.ok(html.includes('Saving your settings first'), dir);
    assert.ok(html.includes(
      "apiOpenCallToActionsForBrand(brand,'settings')"), dir);
    assert.ok(!html.includes('leave without saving'), dir);
    assert.ok(html.includes('close without saving'), dir);
    // v74: brand placeholders listed on the brand card, not
    // in the general reference.
    assert.ok(html.includes('Brand placeholders'), dir);
    assert.ok(html.includes('S.brandPlaceholders'), dir);
    assert.ok(html.includes('Shared placeholders'), dir);
    const cta = fs.readFileSync(
      path.join(ROOT, dir, 'CtaDesigner.html'), 'utf8');
    assert.ok(cta.includes('Back to Settings'), dir);
    assert.ok(cta.includes('apiReturnToSettings'), dir);
  }
  const designer = fs.readFileSync(path.join(
    ROOT, 'next/template', 'TemplateDesigner.html'), 'utf8');
  assert.ok(designer.includes('mscrm-stack'),
    'preview halves carry stacking class');
  for (const dir of ['next/template', 'next/feeder-brand-1']) {
    const d = fs.readFileSync(
      path.join(ROOT, dir, 'TemplateDesigner.html'), 'utf8');
    assert.ok(d.includes('Row layout'), dir);
    assert.ok(d.includes('Two halves'), dir);
    assert.ok(d.includes('Full width'), dir);
    assert.ok(d.includes('Full-width block'), dir);
    assert.ok(d.includes("r.mode==='full'"), dir);
    // v75: per-row Background colour, confirming in place,
    // No background clear, preview carries the colour.
    assert.ok(d.includes('Background colour'), dir);
    assert.ok(d.includes('No background'), dir);
    assert.ok(d.includes('rowBgPreview'), dir);
    assert.ok(d.includes('item.backgroundColor'), dir);
    assert.ok(d.includes('r.backgroundColor'), dir);
  }
});

test('v77 WYSIWYG every text field: no textarea, toolbar top-level', () => {
  for (const dir of ['next/template', 'next/feeder-brand-1']) {
    const html = fs.readFileSync(
      path.join(ROOT, dir, 'TemplateDesigner.html'), 'utf8');
    assert.ok(!/<textarea/.test(html),
      dir + ' no plain textarea text fields remain');
    for (const id of ['edited', 'footerText', 'sendAdded',
      'sendEdited', 'titleText']) {
      assert.ok(new RegExp('id="' + id +
        '" class="rich" contenteditable="true"').test(html),
        dir + ' #' + id + ' is WYSIWYG contenteditable');
    }
    assert.ok(html.includes('attachAllToolbars(document)'),
      dir + ' per-field toolbars on every text field');
    assert.ok(html.includes("class=\"fc rich\" contenteditable") &&
      html.includes("class=\"lc rich\" contenteditable") &&
      html.includes("class=\"rc rich\" contenteditable"),
      dir + ' row full/halves contenteditable');
  }
});

test('v78 brand colours load on every template load/brand change', () => {
  for (const dir of ['next/template', 'next/feeder-brand-1']) {
    const html = fs.readFileSync(
      path.join(ROOT, dir, 'TemplateDesigner.html'), 'utf8');
    assert.ok(html.includes('function applyBrandColors()'), dir);
    // Edit load, send load and create all apply brand colours
    // before any explicit layout colours override them.
    assert.ok((html.match(/applyBrandColors\(\);/g) || [])
      .length >= 3, dir + ' defaults on edit/send/create loads');
    assert.ok(html.indexOf('applyBrandColors();\n  if(d.layout)') >= 0,
      dir + ' brand colours before layout override');
  }
});

test('v82 toolbar on each field, not hovering (supersedes v78 sticky)', () => {
  for (const dir of ['next/template', 'next/feeder-brand-1']) {
    const html = fs.readFileSync(
      path.join(ROOT, dir, 'TemplateDesigner.html'), 'utf8');
    assert.ok(!html.includes('richBarWrap'), dir + ' no hovering bar');
    assert.ok(html.includes("bar.className='richBar'"), dir);
    assert.ok(html.includes('insertBefore(bar,field)'),
      dir + ' toolbar directly above its field');
  }
});

test('v78 typed hex accepted on brand colour fields', () => {
  for (const dir of ['next/template', 'next/feeder-brand-1']) {
    const d = fs.readFileSync(
      path.join(ROOT, dir, 'TemplateDesigner.html'), 'utf8');
    for (const id of ['brandColor', 'secondaryColor',
      'footerColor']) {
      assert.ok(d.includes('id="' + id + 'HexIn"'), dir + id);
      assert.ok(d.includes("hexTyped(this,'" + id + "')"),
        dir + id + ' typed hex wired');
    }
    assert.ok(d.includes('function normalizeHex(v)'), dir);
    assert.ok(d.includes('{3}|[0-9a-fA-F]{6}'),
      dir + ' 3/6-digit hex, # optional');
    assert.ok(d.includes('That was not a hex colour'),
      dir + ' invalid typed hex reverts with plain message');
    const s = fs.readFileSync(
      path.join(ROOT, dir, 'SettingsDialogue.html'), 'utf8');
    assert.ok(s.includes("id+'HexIn'"),
      dir + ' brand card hex boxes');
    for (const id of ['a_bg', 'a_card', 'a_border']) {
      assert.ok(s.includes('id="' + id + 'HexIn"'), dir + id);
    }
    assert.ok(s.includes('function hexTyped(input,colorId,commit)'),
      dir + ' settings typed hex wired');
  }
  // normalizeHex behaviour, extracted from the designer.
  const html = fs.readFileSync(path.join(ROOT,
    'next/template/TemplateDesigner.html'), 'utf8');
  const fn = html.slice(html.indexOf('function normalizeHex(v)'),
    html.indexOf('function hexTyped'));
  const normalizeHex = new Function(fn + ';return normalizeHex;')();
  assert.equal(normalizeHex('#D45D00'), '#d45d00');
  assert.equal(normalizeHex('d45d00'), '#d45d00');
  assert.equal(normalizeHex('#abc'), '#aabbcc');
  assert.equal(normalizeHex(' abc '), '#aabbcc');
  assert.equal(normalizeHex('red'), null);
  assert.equal(normalizeHex('#12345'), null);
  assert.equal(normalizeHex(''), null);
});

test('v79 row background does not tint the editor card', () => {
  for (const dir of ['next/template', 'next/feeder-brand-1']) {
    const d = fs.readFileSync(
      path.join(ROOT, dir, 'TemplateDesigner.html'), 'utf8');
    const fn = d.slice(d.indexOf('function rowBgPreview(el)'),
      d.indexOf('function renumberRows()'));
    assert.ok(fn.includes("'Selected: '+c"),
      dir + ' hex confirms in place');
    assert.ok(!fn.includes('row.style.background'),
      dir + ' editor card not tinted');
    assert.ok(d.includes('background-color:'),
      dir + ' preview still carries row colour');
  }
});

test('v80 CTA picker, template-name overwrite, per-break dividers, From name', () => {
  for (const dir of ['next/template', 'next/feeder-brand-1']) {
    const d = fs.readFileSync(
      path.join(ROOT, dir, 'TemplateDesigner.html'), 'utf8');
    assert.ok(d.includes('id="ctaPick"'), dir + ' CTA dropdown');
    assert.ok(d.includes('function pickCta()'), dir + ' CTA loads');
    assert.ok(d.includes('ctaDetailsByBrand'), dir + ' CTA details');
    assert.ok(d.includes('id="titlePick"'), dir + ' name picker');
    assert.ok(d.includes('Tap again to overwrite'),
      dir + ' overwrite confirmation');
    assert.ok(d.includes('class="rdivider"'),
      dir + ' per-row divider toggle');
    assert.ok(d.includes('id="ctaDivider"') &&
      d.includes('id="footerDivider"'),
      dir + ' Section 4/5 divider toggles');
    assert.ok(d.includes('function coerceHalfType'),
      dir + ' image/text mismatch coerced');
    const sd = fs.readFileSync(
      path.join(ROOT, dir, 'SettingsDialogue.html'), 'utf8');
    assert.ok(sd.includes('b_fromName'), dir + ' From name field');
    assert.ok(sd.includes('From name'), dir + ' From name label');
  }
});

test('openToday apiTodayState apiQueueClient apiUpdateClientNextStep wire to library', () => {
  const env = createEnv();
  env.addSpreadsheet('work1', 'Working Sheet');
  const stub = mscrmStub({
    getSettings: () => ({ SHEET_ROLE: 'working', SETUP_COMPLETE: 'TRUE' }),
    getTodayState: () => ({ counts: {} }),
    queueClient: () => ({ ok: true }),
    updateClientNextStep: () => ({ ok: true }),
  });
  const tpl = loadTemplate(env, stub);
  tpl.openToday();
  assert.deepEqual(plain(tpl.apiTodayState()), { counts: {} });
  assert.equal(tpl.apiQueueClient('C1', 'Brand 1').ok, true);
  assert.equal(tpl.apiUpdateClientNextStep({}).ok, true);
});

test('phone display: sidebar card large full-width phone line', () => {
  const fs = require('node:fs');
  const path = require('node:path');
  const { ROOT } = require('./helpers/harness');
  ['MS_CRM_Sidebar.html', 'MS_CRM_WebApp.html'].forEach((f) => {
    const html = fs.readFileSync(
      path.join(ROOT, 'next/template', f), 'utf8');
    assert.match(html, /function fmtPhone/);
    assert.match(html, /\.phone\{[^}]*width:100%[^}]*font-size:24px/);
    assert.match(html, /querySelector\('\.phone'\)\.textContent=fmtPhone/);
    assert.doesNotMatch(html, /it\['Industry'\],it\['Phone'\]/,
      'phone no longer buried in the meta line');
  });
  const today = fs.readFileSync(
    path.join(ROOT, 'next/template/TodayDialogue.html'), 'utf8');
  assert.match(today, /esc\(fmtPhone\(c\.phone\)\)/);
  assert.match(today, /detail\('Phone',fmtPhone\(c\.phone\)\)/);
});

test('v82 apiLogCallTime apiOpenEmailDialogue per-field toolbar, row spacing, sidebar email/quick-selects', () => {
  const fs = require('node:fs');
  const path = require('node:path');
  const { ROOT } = require('./helpers/harness');
  const designer = fs.readFileSync(path.join(
    ROOT, 'next/template/TemplateDesigner.html'), 'utf8');
  assert.match(designer, /function attachToolbar\(field\)/);
  assert.match(designer, /attachAllToolbars\(document\)/);
  assert.doesNotMatch(designer, /richBarWrap/);
  // v86: checkboxes above/below row, no spacing dropdown.
  assert.doesNotMatch(designer, /class="rspacing"/);
  assert.match(designer, /marginControl\('rmtop','Space above row'\)/);
  assert.match(designer, /marginControl\('rmbottom','Space below row'\)/);
  assert.match(designer, /\['none','None'\],\['small','Small'\]/);
  assert.match(designer, /\['medium','Medium'\],\['large','Large'\]/);
  assert.match(designer, /type="checkbox" class="'\+cls\+'"/);
  assert.match(designer, /function marginPick\(box\)/);
  assert.match(designer, /item\.spacingTop=getMargin\(row,'rmtop'\)/);
  assert.match(designer, /item\.spacingBottom=getMargin\(row,'rmbottom'\)/);
  // v87: halves stay half — long image URL wraps, text keeps its half.
  assert.match(designer, /\.row>div\{flex:1 1 0;min-width:0\}/);
  assert.match(designer, /\.rich\{[^}]*overflow-wrap:anywhere/);
  const sidebar = fs.readFileSync(path.join(
    ROOT, 'next/template/MS_CRM_Sidebar.html'), 'utf8');
  assert.match(sidebar, /id="email"/);
  assert.match(sidebar, /Log call time/);
  assert.match(sidebar, /apiLogCallTime/);
  assert.match(sidebar, /r\['Email'\]=document\.getElementById\('email'\)/);
});

test('every dialogue script parses (v85: duplicated makeRow killed editor init)', () => {
  const vm = require('node:vm');
  for (const dir of ['next/template', 'next/feeder-brand-1']) {
    for (const file of fs.readdirSync(path.join(ROOT, dir))) {
      if (!file.endsWith('.html')) continue;
      const html = fs.readFileSync(path.join(ROOT, dir, file), 'utf8');
      const scripts = [...html.matchAll(/<script>([\s\S]*?)<\/script>/g)];
      for (const [, src] of scripts) {
        const clean = src.replace(/<\?[\s\S]*?\?>/g, 'send');
        assert.doesNotThrow(
          () => new vm.Script(clean, { filename: file }),
          dir + '/' + file + ' script must parse');
      }
    }
  }
});

test('v88: save/send buttons show spinner, elapsed and Saved', () => {
  for (const dir of ['next/template', 'next/feeder-brand-1']) {
    for (const file of ['TemplateDesigner.html','SettingsDialogue.html',
      'CtaDesigner.html','FooterDesigner.html','TodayDialogue.html',
      'MS_CRM_Sidebar.html']) {
      const html = fs.readFileSync(path.join(ROOT, dir, file), 'utf8');
      assert.match(html, /mscrm-busy-pill/, dir + '/' + file);
      assert.match(html, /busyStart\(.*'Saving…'/, dir + '/' + file);
      assert.match(html, /busyEnd\(.*'Saved'/, dir + '/' + file);
      assert.match(html, /Saving failed/, dir + '/' + file);
    }
    const td = fs.readFileSync(
      path.join(ROOT, dir, 'TemplateDesigner.html'), 'utf8');
    assert.match(td, /busyStart\(document\.getElementById\('sendBtn'\),'Sending…'/);
  }
});

test('v92 pasted picture upload wrapper + paste handler present', () => {
  const fs = require('node:fs');
  const menu = fs.readFileSync(
    'next/template/MS_CRM_Menu_Script.js', 'utf8');
  assert.ok(menu.includes('function apiUploadPastedImage'));
  const designer = fs.readFileSync(
    'next/template/TemplateDesigner.html', 'utf8');
  assert.ok(designer.includes("addEventListener('paste'"));
  assert.ok(designer.includes('apiUploadPastedImage'));
});

test('v93 editor order, From name, CTA sync, prominent preview', () => {
  for (const dir of ['next/template', 'next/feeder-brand-1']) {
    const html = fs.readFileSync(
      path.join(ROOT, dir, 'TemplateDesigner.html'), 'utf8');
    assert.ok(html.indexOf('id="sendFields"') <
      html.indexOf('id="createView"'), dir + ' subject first');
    assert.ok(html.indexOf('id="titleText"') <
      html.indexOf('id="sendExtras"') &&
      html.indexOf('id="sendExtras"') <
      html.indexOf('Content rows'),
      dir + ' add line/image near header');
    assert.ok(html.includes("d.fromName+' <'+d.from+'>'"),
      dir + ' From shows brand name');
    assert.ok(html.includes('layoutCta') &&
      html.includes("ctaTitle:(sendLayoutLoaded||gridChanged())?'None'"),
      dir + ' CTA one source');
    assert.match(html, /#previewWrap\{[^}]*border:2px/);
    assert.ok(html.includes('exactly as it sends'));
    assert.ok(!html.includes(
      "style=\"display:block;width:100%;height:auto;\">'"),
      dir + ' paste not full width');
  }
});

test('v94 Pick image last before Preview, extras/CTA in place', () => {
  for (const dir of ['next/template', 'next/feeder-brand-1']) {
    const html = fs.readFileSync(
      path.join(ROOT, dir, 'TemplateDesigner.html'), 'utf8');
    const at = (x) => html.indexOf(x);
    // Header extras by the header, before content rows.
    assert.ok(at('id="titleText"') < at('id="sendExtras"') &&
      at('id="sendAdded"') < at('Content rows') &&
      at('id="sendImage"') < at('Content rows'),
      dir + ' header extras near header');
    // CTA picker lives in Section 4, before Section 5.
    assert.ok(at('data-section="cta"') <
      at('id="sendCtaWrap"') &&
      at('id="sendCta"') <
      at('data-section="footer"'),
      dir + ' CTA in Section 4');
    assert.ok(!html.slice(at('id="sendExtras"'),
      at('Content rows')).includes('id="sendCta"'),
      dir + ' CTA not in header extras');
    // Pick image is the last grid field: after footer, before
    // picker grid and Preview, nothing else between in send mode.
    assert.ok(at('id="footerText"') <
      at('Pick an image from my Drive') &&
      at('Pick an image from my Drive') < at('id="picker"') &&
      at('id="picker"') < at('id="previewWrap"'),
      dir + ' Pick image directly before Preview');
    // Runtime must not move sendExtras out of the grid (that
    // landed it between Pick image and Preview, Dec 30).
    assert.ok(!html.includes(
      "getElementById('sendExtras'));\n document.getElementById('sendExtras')"),
      dir + ' sendExtras not moved after grid');
    assert.ok(html.includes("getElementById('sendCtaWrap').style.display"),
      dir + ' CTA wrap toggled with editing');
  }
});

test('v95 secondary colour accepts values, drives footer', () => {
  for (const dir of ['next/template', 'next/feeder-brand-1']) {
    const html = fs.readFileSync(
      path.join(ROOT, dir, 'TemplateDesigner.html'), 'utf8');
    // Every colour assignment normalised: a colour input given
    // anything but #rrggbb silently becomes #000000 (picker
    // opens black, pick looks rejected — Luke, Dec 30).
    assert.ok(html.includes('function setColour(id,value,fallback)'),
      dir + ' setColour normalises assignments');
    assert.ok(html.includes(
      "setColour('secondaryColor',profile.secondaryColor,'#f3f0ea')"),
      dir + ' brand secondary normalised on load');
    assert.ok(html.includes(
      'pickC(normalizeHex(layout.secondaryColor)'),
      dir + ' saved secondary normalised on load');
    assert.ok(!html.includes(
      "getElementById('secondaryColor').value="),
      dir + ' no raw secondary assignment');
    // Secondary pick/typed hex drives footer background and
    // confirms in place in every mode, send editor included.
    assert.ok(html.includes(
      "if(id==='secondaryColor')\n   setColour('footerColor',val('secondaryColor'),'#f3f0ea');"),
      dir + ' secondary drives footer background');
    assert.ok(html.includes(
      "function gridPreview(){\n colourHex();\n if(MODE==='send')"),
      dir + ' colourHex confirms in send mode too');
    assert.ok(html.includes('footer background follows this'),
      dir + ' hint says footer follows secondary');
    assert.ok(html.includes('input[type=color]{height:42px'),
      dir + ' colour swatch visible, not a thin line');
  }
});

test('v97 section cards: own card per section, move up/down', () => {
  for (const dir of ['next/template', 'next/feeder-brand-1']) {
    const html = fs.readFileSync(
      path.join(ROOT, dir, 'TemplateDesigner.html'), 'utf8');
    for (const sec of ['header', 'rows', 'cta', 'footer']) {
      assert.ok(html.includes(
        'class="section-card" data-section="' + sec + '"'),
        dir + ' card for ' + sec);
    }
    assert.ok(html.includes('id="sectionCards"'), dir + ' cards wrap');
    assert.ok(html.includes('onclick="moveSection(this,-1)"') &&
      html.includes('onclick="moveSection(this,1)"'),
      dir + ' move section up/down');
    assert.ok(html.includes('function moveSection(btn,dir)'),
      dir + ' moveSection');
    assert.ok(html.includes('sectionOrder:sectionOrderClient()'),
      dir + ' card order collected into layout');
    assert.ok(html.includes('reorderSectionCards(layout.sectionOrder)'),
      dir + ' saved order restores card order');
    assert.ok(html.includes(
      "rows=sectionOrderClient().map(function(k){"),
      dir + ' preview follows card order');
    assert.ok(html.includes('position ') &&
      html.includes('in the email'),
      dir + ' card says where it goes');
    // Rows still reorder inside their card; picker stays after cards.
    assert.ok(html.includes('onclick="moveRow(this,-1)"'),
      dir + ' row move kept');
    assert.ok(html.indexOf('id="sectionCards"') <
      html.indexOf('Pick an image from my Drive'),
      dir + ' pick image after cards, before preview');
  }
});

test('v99 sidebar brand filter persists, ellipsis never literal', () => {
  const { env, ctx, mscrm } = setup({
    getQueue: { items: [], brands: ['Brand 1', 'Brand 2'] },
  });
  assert.equal(ctx._sidebarBrandKey_(), 'MSCRM_SIDEBAR_BRAND_bound1');
  assert.equal(ctx._sidebarBrand_(), '', 'all brands by default');
  assert.deepEqual(plain(ctx.apiSetSidebarBrand(' Brand 2 ')),
    { ok: true, brand: 'Brand 2' });
  assert.equal(env.userProperties.get('MSCRM_SIDEBAR_BRAND_bound1'),
    'Brand 2', 'one-brand pick remembered per person');
  const queue = ctx.apiGetQueue();
  assert.equal(queue.selectedBrand, 'Brand 2',
    'queue reopens filtered to the remembered brand');
  assert.deepEqual(plain(mscrm.calls),
    [{ method: 'getQueue', args: ['bound1'] }]);
  ctx.apiSetSidebarBrand('');
  assert.equal(ctx.apiGetQueue().selectedBrand, '',
    'blank clears back to all brands');
  const broken = setup({ getQueue: { items: [], brands: [] } });
  broken.env.userPropertiesThrow = true;
  assert.equal(broken.ctx._sidebarBrand_(), '',
    'properties failure loads unfiltered, never blank queue');
  assert.deepEqual(plain(broken.ctx.apiSetSidebarBrand('Brand 1')),
    { ok: true, brand: 'Brand 1' });
  for (const dir of ['next/template', 'next/feeder-brand-1']) {
    for (const file of ['MS_CRM_Sidebar.html', 'MS_CRM_WebApp.html']) {
      const html = fs.readFileSync(path.join(ROOT, dir, file), 'utf8');
      assert.ok(html.includes('id="brandFilter"') &&
        html.includes('onchange="brandChanged()"') &&
        html.includes('function setupBrandFilter()') &&
        html.includes('function renderQueue()') &&
        html.includes('apiSetSidebarBrand(brandFilter)') &&
        html.includes("brandKey(it['Brand'])===brandKey(brandFilter)"),
        dir + '/' + file + ' one-brand selector filters the queue');
      assert.ok(html.includes('>Send email…</button>'),
        dir + '/' + file + ' ellipsis renders, not the escape');
      assert.ok(!html.includes('Send email' + String.fromCharCode(92) +
        'u2026</button>'),
        dir + '/' + file + ' no literal escape in button text');
    }
    const map = fs.readFileSync(
      path.join(ROOT, dir, 'MapHeadersDialogue.html'), 'utf8');
    const bs = String.fromCharCode(92);
    assert.ok(!map.includes(bs + bs + 'u2026') &&
      !map.includes(bs + bs + 'u2713'),
      dir + ' MapHeaders saving/check escapes not double-escaped');
  }
});

test('v100 picker signature image switches footer type', () => {
  for (const dir of ['next/template', 'next/feeder-brand-1']) {
    const html = fs.readFileSync(
      path.join(ROOT, dir, 'TemplateDesigner.html'), 'utf8');
    assert.ok(html.includes(
      "if(target.id==='footerImage')\n" +
      "      document.getElementById('footerType').value='image';"),
      dir + ' Drive pick into footer field uses the image');
    assert.ok(html.includes('function contrastTextClient(bg)') &&
      html.includes('contrastTextClient(val('),
      dir + ' grid preview footer text contrast');
  }
});

test('v102 saved layout edits in grid; picker never targets text', () => {
  for (const dir of ['next/template', 'next/feeder-brand-1']) {
    const html = fs.readFileSync(
      path.join(ROOT, dir, 'TemplateDesigner.html'), 'utf8');
    assert.ok(html.includes('id="layoutEditHint"') &&
      html.includes('editLayoutLoaded=!!d.layout') &&
      html.includes("document.getElementById('createView')" +
        ".style.display=\n  editLayoutLoaded?'block':'none'"),
      dir + ' Edit saved template shows the layout grid');
    assert.ok(html.includes('if(editLayoutLoaded){') &&
      html.includes(".apiCreateTemplateFromLayout(val('brand')," +
        "val('key'),layout)"),
      dir + ' Save to template writes grid back same title');
    assert.ok(html.includes('function rowHalfType(el)') &&
      html.includes("rowHalfType(e.target)==='image'") &&
      html.includes("rowHalfType(target)!=='image'") &&
      html.includes("target=document.getElementById('footerImage')"),
      dir + ' Drive picker targets image fields only');
    assert.ok(html.includes('d.layoutRepaired') &&
      html.includes('Signature image found in a content row'),
      dir + ' repaired signature announced, Save persists it');
  }
});

test('v103 create-layout button reads Save Template', () => {
  for (const dir of ['next/template', 'next/feeder-brand-1']) {
    const html = fs.readFileSync(
      path.join(ROOT, dir, 'TemplateDesigner.html'), 'utf8');
    assert.ok(html.includes('id="createBtn"') &&
      html.includes('Save Template</button>'),
      dir + ' button before preview reads Save Template');
    assert.ok(html.includes("b.textContent='Save Template'"),
      dir + ' disarm resets to Save Template');
    assert.ok(!html.includes('Create template from this layout'),
      dir + ' old create label gone');
    assert.ok(html.indexOf('Save Template</button>') <
      html.indexOf('id="previewWrap"'),
      dir + ' Save Template sits before the preview');
  }
});
