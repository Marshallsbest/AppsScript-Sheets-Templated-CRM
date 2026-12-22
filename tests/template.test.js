'use strict';
/** Bound template scripts (Menu 45 + Sidebar 1 + WebApp 1 functions)
 * against a recording MSCRM stub and mocked Ui/HtmlService.
 * What this cannot cover off-sheet: real trigger firing, simple-
 * trigger auth limits, HTML dialogue rendering/client JS, and the
 * library pin itself — the wrappers' delegation is what is tested. */
const test = require('node:test');
const assert = require('node:assert/strict');
const {
  createEnv, loadTemplate, mscrmStub, plain,
} = require('./helpers/harness');

function setup(returns, settingsRows) {
  const env = createEnv();
  env.addSpreadsheet('bound1', 'Bound Sheet');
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

test('buildMenu_ working menu is slim with Maintenance submenu', () => {
  const { env, ctx } = setup();
  const name = ctx.buildMenu_({ SHEET_ROLE: 'working' });
  assert.equal(name, 'CRM Menu');
  const menu = env.menus.find((m) => m.added);
  assert.ok(menu.labels().includes('Open calling sidebar'));
  assert.ok(menu.labels().some((l) => l.startsWith('Send a brand email')));
  assert.ok(menu.labels().includes('Prepare working sheet'));
  assert.ok(menu.labels().includes('Rebuild dashboard form'));
  assert.ok(!menu.labels().includes('Compile leads'),
    'feeder actions stay out of the working menu');
  const maintenance = menu.items.find((i) => i.type === 'submenu').menu;
  assert.equal(maintenance.name, 'Maintenance');
  // Every handler named in the menu resolves to a bound function.
  menu.handlers().forEach((h) =>
    assert.equal(typeof ctx[h], 'function', h));
});

test('buildMenu_ feeder menu compiles, working actions absent', () => {
  const { env, ctx } = setup();
  ctx.buildMenu_({ SHEET_ROLE: 'feeder', MENU_NAME: 'Feeder Menu' });
  const menu = env.menus.find((m) => m.added);
  assert.equal(menu.name, 'Feeder Menu');
  assert.ok(menu.labels().includes('Compile leads'));
  assert.ok(menu.labels().includes('Feeder status'));
  assert.ok(menu.labels().some((l) =>
    l.startsWith('Map source headers')));
  assert.ok(!menu.labels().includes('Open calling sidebar'));
  menu.handlers().forEach((h) =>
    assert.equal(typeof ctx[h], 'function', h));
});

test('buildMenu_ before setup offers setup and Welcome', () => {
  const { env, ctx } = setup();
  ctx.buildMenu_({});
  const menu = env.menus.find((m) => m.added);
  assert.deepEqual(menu.handlers(), ['openSetup', 'openWelcome']);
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

test('onOpen falls back to a toast when the dialogue cannot open', () => {
  const { env, ctx } = setup({ getSettings: {} }, SETTINGS('', 'FALSE'));
  env.htmlThrows = true;
  ctx.onOpen();
  const toasts = env.spreadsheet('bound1').toasts;
  assert.equal(toasts.length, 1);
  assert.ok(toasts[0].message.includes('needs setup'));
});

test('onOpenInstallable prepares by role once setup is complete', () => {
  const feeder = setup(null, SETTINGS('feeder', 'TRUE'));
  feeder.ctx._markSetupDone_();
  feeder.ctx.onOpenInstallable();
  assert.deepEqual(plain(feeder.mscrm.calls), [
    { method: 'ensureWelcomeSheet', args: ['bound1', false] },
    { method: 'prepareFeeder', args: ['bound1'] }]);
  assert.equal(feeder.env.dialogs.length, 0);
  const working = setup(null, SETTINGS('working', 'TRUE'));
  working.ctx._markSetupDone_();
  working.ctx.onOpenInstallable();
  assert.deepEqual(plain(working.mscrm.calls), [
    { method: 'ensureWelcomeSheet', args: ['bound1', false] },
    { method: 'prepareWorking', args: ['bound1'] }]);
  const incomplete = setup(null, SETTINGS('working', 'FALSE'));
  incomplete.ctx.onOpenInstallable();
  assert.deepEqual(plain(incomplete.mscrm.calls),
    [{ method: 'setTabVisibilityForFirstRun',
       args: ['bound1', true] }],
    'no preparation before setup completes; only Welcome shown');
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

test('onEdit forwards ticks to the library and never blocks editing', () => {
  const { ctx, mscrm } = setup();
  const event = (value) => ({
    range: {
      getSheet: () => ({ getName: () => 'Brand 1' }),
      getRow: () => 2, getColumn: () => 1,
    },
    value,
  });
  ctx.onEdit(event('TRUE'));
  ctx.onEdit(event(true));
  ctx.onEdit(event('FALSE'));
  ctx.onEdit(null);
  ctx.onEdit({});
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
  broken.ctx.onEdit(event('TRUE')); // must not throw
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
  ['openEmailDialogue', 'EmailDialogue', 'Send a brand email', 920, 720],
  ['openConnectFeeder', 'ConnectFeederDialogue',
   'Connect your feeder sheet', 520, 480],
  ['openCreateFeeder', 'CreateSheetDialogue',
   'Create a feeder sheet', 520, 520],
  ['openCreateWorking', 'CreateSheetDialogue',
   'Create a working sheet', 520, 520],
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

test('apiAuthorize authorizes and installs the setup trigger', () => {
  const { env, ctx, mscrm } = setup({
    authorizeScopes: { ok: true, email: 'owner@example.com' },
  });
  const res = ctx.apiAuthorize();
  assert.equal(res.ok, true);
  assert.deepEqual(plain(mscrm.calls),
    [{ method: 'authorizeScopes', args: ['bound1'] }]);
  assert.equal(env.triggers.length, 1);
});

// api* pass-throughs: exact library delegation with the bound ID.
[
  ['apiGetSettings', [], 'getSettings', ['bound1']],
  ['apiConnectFeeder', ['Brand 1', 'https://example.com/f'],
   'connectFeeder', ['bound1', 'Brand 1', 'https://example.com/f']],
  ['apiGetQueue', [], 'getQueue', ['bound1']],
  ['apiSaveOutcome', [{ record: {} }], 'saveOutcome',
   ['bound1', { record: {} }]],
  ['apiPrepareEmail', ['Brand 1', 'Pricing', { Email: 'a@example.com' }],
   'prepareEmail',
   ['bound1', 'Brand 1', 'Pricing', { Email: 'a@example.com' }, undefined]],
  ['apiSendEmail', ['Brand 1', 'Pricing', {}, 'tok'],
   'sendEmail', ['bound1', 'Brand 1', 'Pricing', {}, 'tok', undefined]],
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

test('apiRunSetup runs setup then ensures the trigger', () => {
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
    { method: 'ensureWelcomeSheet', args: ['bound1', false] },
  ]);
  assert.equal(env.triggers.length, 1);
  // Omitted opts default to an empty object.
  ctx.apiRunSetup('feeder');
  assert.deepEqual(plain(mscrm.calls[4].args), ['bound1', 'feeder', {}]);
});

test('apiCreateSheet delegates with defaulted opts', () => {
  const { ctx, mscrm } = setup({
    createSheetFromTemplate: { ok: true, id: 'copy1' },
  });
  ctx.apiCreateSheet('feeder', 'Brand 2 Feeder',
    { feederBrand: 'Brand 2' });
  ctx.apiCreateSheet('working', 'Second Rep');
  assert.deepEqual(plain(mscrm.calls), [
    { method: 'createSheetFromTemplate',
      args: ['bound1', 'feeder', 'Brand 2 Feeder',
        { feederBrand: 'Brand 2' }] },
    { method: 'createSheetFromTemplate',
      args: ['bound1', 'working', 'Second Rep', {}] },
  ]);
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
    'first run shows only Welcome');
  // Claiming records the flag and changes nothing else.
  const claimed = plain(fresh.ctx.apiClaimSheet());
  assert.deepEqual(plain(fresh.mscrm.calls.slice(1)), [
    { method: 'setTabVisibilityForFirstRun',
      args: ['bound1', false] },
    { method: 'ensureWelcomeSheet', args: ['bound1', false] },
  ], 'claiming exposes tabs and hides Welcome');
  assert.equal(claimed.firstRun, false);
  assert.equal(fresh.ctx._firstRunState_().firstRun, false);
  assert.ok(fresh.env.userProperties.has('MSCRM_SETUP_DONE_bound1'));
  // A different document is still first-run for this person.
  fresh.ctx._markSetupDone_('other9');
  assert.ok(fresh.env.userProperties.has('MSCRM_SETUP_DONE_other9'));
  fresh.ctx.openWelcome();
  assert.deepEqual(plain(fresh.mscrm.calls[fresh.mscrm.calls.length - 1]),
    { method: 'ensureWelcomeSheet', args: ['bound1', true] },
    'Show Welcome page unhides Welcome');
  // Properties failure never reports first-run (never wipes).
  const broken = setup(null, SETTINGS('working', 'TRUE'));
  broken.env.userPropertiesThrow = true;
  assert.equal(broken.ctx._firstRunState_().firstRun, false);
  broken.ctx._markSetupDone_(); // must not throw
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
