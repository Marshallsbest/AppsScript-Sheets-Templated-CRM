'use strict';
/** Shared.js — one or more tests per function (36 functions). */
const test = require('node:test');
const assert = require('node:assert/strict');
const { createEnv, loadLibrary, plain } = require('./helpers/harness');

function setup(opts) {
  const env = createEnv(opts);
  env.addSpreadsheet('ss1', 'Sheet One');
  const lib = loadLibrary(env);
  return { env, lib, ss: env.spreadsheet('ss1') };
}

test('_ss_ opens by ID and falls back to the active spreadsheet', () => {
  const { env, lib } = setup();
  env.addSpreadsheet('ss2', 'Sheet Two');
  assert.equal(lib._ss_('ss2').getName(), 'Sheet Two');
  assert.equal(lib._ss_('').getId(), 'ss1');
  assert.equal(lib._ss_().getId(), 'ss1');
  assert.throws(() => lib._ss_('nope'), /No spreadsheet/);
});

test('_sheet_ returns the tab or null', () => {
  const { env, lib, ss } = setup();
  env.seed('ss1', 'Data', [['a']]);
  assert.equal(lib._sheet_(ss, 'Data').getName(), 'Data');
  assert.equal(lib._sheet_(ss, 'Missing'), null);
});

test('_ensureSheet_ creates only when missing', () => {
  const { lib, ss } = setup();
  const made = lib._ensureSheet_(ss, 'New Tab');
  assert.equal(made.getName(), 'New Tab');
  assert.equal(lib._ensureSheet_(ss, 'New Tab'), made);
  assert.equal(ss.getSheets().length, 1);
});

test('_headers_ trims row 1 and handles empty/missing sheets', () => {
  const { env, lib, ss } = setup();
  env.seed('ss1', 'Data', [[' Name ', 'Phone', ''], ['x', 'y', 'z']]);
  // Row 1 is read out to the sheet's last column, so a trailing
  // blank header cell comes back as '' (callers filter it out).
  assert.deepEqual(plain(lib._headers_(ss.getSheetByName('Data'))),
    ['Name', 'Phone', '']);
  env.seed('ss1', 'Blank', []);
  assert.deepEqual(plain(lib._headers_(ss.getSheetByName('Blank'))), []);
  assert.deepEqual(plain(lib._headers_(null)), []);
});

test('_headerMap_ maps first occurrence of each header', () => {
  const { lib } = setup();
  assert.deepEqual(plain(lib._headerMap_(['A', 'B', 'A', '', 'C'])),
    { A: 0, B: 1, C: 4 });
  assert.deepEqual(plain(lib._headerMap_([])), {});
});

test('_setHeaders_ writes bold row 1 and freezes it', () => {
  const { env, lib, ss } = setup();
  const sheet = ss.insertSheet('Data');
  lib._setHeaders_(sheet, ['One', 'Two']);
  assert.deepEqual(env.grid('ss1', 'Data'), [['One', 'Two']]);
  assert.equal(sheet.metaAt(1, 1).fontWeight, 'bold');
  assert.equal(sheet.frozenRows, 1);
});

test('_ensureHeaders_ seeds empty sheet and appends only missing', () => {
  const { env, lib, ss } = setup();
  const sheet = ss.insertSheet('Data');
  assert.deepEqual(plain(lib._ensureHeaders_(sheet, ['A', 'B'])),
    ['A', 'B']);
  assert.deepEqual(plain(lib._ensureHeaders_(sheet, ['B', 'C', 'A'])),
    ['A', 'B', 'C']);
  assert.deepEqual(env.grid('ss1', 'Data'), [['A', 'B', 'C']]);
  // No change when nothing is missing.
  assert.deepEqual(plain(lib._ensureHeaders_(sheet, ['A'])),
    ['A', 'B', 'C']);
});

test('_rows_ reads data rows only', () => {
  const { env, lib, ss } = setup();
  env.seed('ss1', 'Data', [['H1', 'H2'], ['a', 'b'], ['c', '']]);
  assert.deepEqual(plain(lib._rows_(ss.getSheetByName('Data'))),
    [['a', 'b'], ['c', '']]);
  env.seed('ss1', 'HeadOnly', [['H']]);
  assert.deepEqual(plain(lib._rows_(ss.getSheetByName('HeadOnly'))), []);
  assert.deepEqual(plain(lib._rows_(null)), []);
});

test('_idFromUrl_ extracts IDs and rejects non-addresses', () => {
  const { lib } = setup();
  const id = 'abcDEF123_-xyzABCDEF1234';
  assert.equal(lib._idFromUrl_(
    'https://docs.google.com/spreadsheets/d/' + id + '/edit#gid=0'), id);
  assert.equal(lib._idFromUrl_(id), id);
  assert.equal(lib._idFromUrl_('  ' + id + '  '), id);
  assert.equal(lib._idFromUrl_('not a url'), '');
  assert.equal(lib._idFromUrl_('short'), '');
  assert.equal(lib._idFromUrl_(''), '');
  assert.equal(lib._idFromUrl_(null), '');
});

test('_norm_ and _key_ normalize cell values', () => {
  const { lib } = setup();
  assert.equal(lib._norm_('  x '), 'x');
  assert.equal(lib._norm_(null), '');
  assert.equal(lib._norm_(undefined), '');
  assert.equal(lib._norm_(42), '42');
  assert.equal(lib._norm_(false), 'false');
  assert.equal(lib._key_('  Brand 1 '), 'brand 1');
  assert.equal(lib._key_(null), '');
});

test('ensureSettings seeds tables and never overwrites values', () => {
  const { env, lib, ss } = setup();
  const sh = lib.ensureSettings(ss);
  assert.equal(sh.getName(), 'Settings');
  assert.equal(env.cell('ss1', 'Settings', 'A1'), 'Setting');
  assert.equal(lib.getSetting('ss1', 'MENU_NAME'), 'CRM Menu');
  assert.equal(lib.getSetting('ss1', 'USER_BRANDS'), '');
  // Dropdown lists from column E, Brands mirrored (empty) at I.
  assert.equal(env.cell('ss1', 'Settings', 'E1'), 'Status options');
  assert.equal(env.cell('ss1', 'Settings', 'I1'), 'Brands');
  assert.equal(env.cell('ss1', 'Settings', 'E2'), '-- In Progress --');
  // Working hours N:R, call length T:U, Template Links W:Z,
  // Feeder URLs AB:AC, exclusions AH:AI.
  assert.equal(env.cell('ss1', 'Settings', [1, 14]), 'Day');
  assert.equal(env.cell('ss1', 'Settings', [2, 14]), 'Monday');
  assert.equal(env.cell('ss1', 'Settings', [1, 20]), 'Call time');
  assert.equal(env.cell('ss1', 'Settings', [1, 23]), 'Brand');
  assert.equal(env.cell('ss1', 'Settings', [1, 28]), 'Feeder Brand');
  assert.equal(env.cell('ss1', 'Settings', [1, 34]), 'Excluded Brand');
  assert.ok(sh.getMaxColumns() >= 35);
  // No dashboard table until the role is working.
  assert.equal(env.cell('ss1', 'Settings', [1, 30]), '');
  // Idempotent, and an edited value survives a re-run.
  lib.setSetting('ss1', 'MENU_NAME', 'My Menu');
  lib.ensureSettings(ss);
  assert.equal(lib.getSetting('ss1', 'MENU_NAME'), 'My Menu');
  const keys = env.grid('ss1', 'Settings').map((r) => r[0])
    .filter((k) => k === 'MENU_NAME');
  assert.equal(keys.length, 1);
});

test('ensureSettings seeds Dashboard Header Location only when working', () => {
  const { env, lib, ss } = setup();
  lib.ensureSettings(ss);
  lib.setSetting('ss1', 'SHEET_ROLE', 'feeder');
  lib.ensureSettings(ss);
  assert.equal(env.cell('ss1', 'Settings', [1, 30]), '',
    'feeder Settings must not carry the dashboard table');
  lib.setSetting('ss1', 'SHEET_ROLE', 'working');
  lib.ensureSettings(ss);
  assert.equal(env.cell('ss1', 'Settings', [1, 30]),
    'Dashboard Headers');
  assert.equal(env.cell('ss1', 'Settings', [2, 30]), 'Full name');
  assert.equal(env.cell('ss1', 'Settings', [72, 30]), 'Purchased');
});

test('getSettings / getSetting read the key-value table', () => {
  const { env, lib } = setup();
  assert.deepEqual(plain(lib.getSettings('ss1')), {});
  assert.equal(lib.getSetting('ss1', 'SHEET_ROLE'), '');
  env.seed('ss1', 'Settings', [
    ['Setting', 'Value', 'Copy?'],
    ['SHEET_ROLE', ' working ', false],
    ['', 'ignored', false],
    ['USER_BRANDS', 'Brand 1, Brand 2', false],
  ]);
  assert.deepEqual(plain(lib.getSettings('ss1')), {
    SHEET_ROLE: 'working', USER_BRANDS: 'Brand 1, Brand 2',
  });
  assert.equal(lib.getSetting('ss1', 'MISSING'), '');
});

test('setSetting updates in place and appends new keys', () => {
  const { env, lib } = setup();
  // Creates Settings when absent.
  assert.equal(lib.setSetting('ss1', 'CUSTOM_KEY', 'v1'), true);
  assert.equal(lib.getSetting('ss1', 'CUSTOM_KEY'), 'v1');
  lib.setSetting('ss1', 'CUSTOM_KEY', 'v2');
  assert.equal(lib.getSetting('ss1', 'CUSTOM_KEY'), 'v2');
  const rows = env.grid('ss1', 'Settings')
    .filter((r) => r[0] === 'CUSTOM_KEY');
  assert.equal(rows.length, 1, 'update must not duplicate the row');
});

test('_parseBrands_ parses, trims and de-duplicates case-insensitively', () => {
  const { lib } = setup();
  assert.deepEqual(plain(lib._parseBrands_('Brand 1, Brand 2,brand 1')),
    ['Brand 1', 'Brand 2']);
  assert.deepEqual(plain(lib._parseBrands_([' Brand 3 ', '', 'Brand 3'])),
    ['Brand 3']);
  assert.deepEqual(plain(lib._parseBrands_('')), []);
  assert.deepEqual(plain(lib._parseBrands_(null)), []);
  assert.deepEqual(plain(lib._parseBrands_(' , ,')), []);
});

test('getBrands / setBrands / addBrand manage USER_BRANDS', () => {
  const { env, lib } = setup();
  lib.ensureSettings(env.spreadsheet('ss1'));
  assert.deepEqual(plain(lib.getBrands('ss1')), []);
  assert.deepEqual(plain(lib.setBrands('ss1', 'Brand 2, Brand 1, brand 2')),
    ['Brand 2', 'Brand 1']);
  assert.equal(lib.getSetting('ss1', 'USER_BRANDS'), 'Brand 2, Brand 1');
  assert.deepEqual(plain(lib.getBrands('ss1')), ['Brand 2', 'Brand 1']);
  // Brands dropdown column mirrors the list.
  assert.equal(env.cell('ss1', 'Settings', 'I2'), 'Brand 2');
  assert.equal(env.cell('ss1', 'Settings', 'I3'), 'Brand 1');
  // addBrand: new brand appended, existing (any case) not duplicated,
  // blank ignored.
  assert.deepEqual(plain(lib.addBrand('ss1', 'Brand 3')),
    ['Brand 2', 'Brand 1', 'Brand 3']);
  assert.deepEqual(plain(lib.addBrand('ss1', 'BRAND 1')),
    ['Brand 2', 'Brand 1', 'Brand 3']);
  assert.deepEqual(plain(lib.addBrand('ss1', '  ')),
    ['Brand 2', 'Brand 1', 'Brand 3']);
  // Shrinking the list clears stale mirror entries.
  lib.setBrands('ss1', ['Brand 1']);
  assert.equal(env.cell('ss1', 'Settings', 'I2'), 'Brand 1');
  assert.equal(env.cell('ss1', 'Settings', 'I3'), '');
});

test('_syncBrandListColumn_ mirrors USER_BRANDS into the Brands column', () => {
  const { env, lib, ss } = setup();
  const sh = lib.ensureSettings(ss);
  lib.setSetting('ss1', 'USER_BRANDS', 'Brand 1, Brand 2');
  lib._syncBrandListColumn_(sh);
  assert.equal(env.cell('ss1', 'Settings', 'I2'), 'Brand 1');
  assert.equal(env.cell('ss1', 'Settings', 'I3'), 'Brand 2');
  // A Settings sheet without a Brands column is a no-op.
  const bare = ss.insertSheet('Bare');
  lib._syncBrandListColumn_(bare);
});

test('getBrandIndustryExclusions reads the AH:AI config table', () => {
  const { env, lib, ss } = setup();
  assert.deepEqual(plain(lib.getBrandIndustryExclusions('ss1', 'Brand 1')),
    []);
  lib.ensureSettings(ss);
  env.write('ss1', 'Settings', 2, 34, [
    ['Brand 1', 'Healthcare'],
    ['Brand 2', 'Restaurants'],
    ['brand 1', 'Manufacturing'],
    ['Brand 1', ''],
  ]);
  assert.deepEqual(plain(lib.getBrandIndustryExclusions('ss1', 'Brand 1')),
    ['Healthcare', 'Manufacturing']);
  assert.deepEqual(plain(lib.getBrandIndustryExclusions('ss1', 'Brand 3')),
    []);
});

test('getRole lower-cases SHEET_ROLE', () => {
  const { lib } = setup();
  assert.equal(lib.getRole('ss1'), '');
  lib.setSetting('ss1', 'SHEET_ROLE', ' Working ');
  assert.equal(lib.getRole('ss1'), 'working');
});

test('getList reads Settings columns and falls back to seeds', () => {
  const { env, lib, ss } = setup();
  // No Settings sheet: seed fallback (durations stay numeric).
  assert.deepEqual(plain(lib.getList('ss1', 'Status options')),
    plain(lib.SEED_LISTS['Status options']));
  assert.deepEqual(plain(lib.getList('ss1', 'No such list')), []);
  lib.ensureSettings(ss);
  assert.deepEqual(plain(lib.getList('ss1', 'Industries')),
    plain(lib.SEED_LISTS['Industries']));
  // Edited list wins over the seed.
  env.write('ss1', 'Settings', 2, 5, [['Custom A'], ['Custom B']]);
  const edited = plain(lib.getList('ss1', 'Status options'));
  assert.equal(edited[0], 'Custom A');
  assert.equal(edited[1], 'Custom B');
  // Unknown column still falls back.
  assert.deepEqual(plain(lib.getList('ss1', 'No such list')), []);
});

test('getFeederUrl / setFeederUrl round-trip per brand', () => {
  const { lib } = setup();
  assert.equal(lib.getFeederUrl('ss1', 'Brand 1'), '');
  lib.setFeederUrl('ss1', 'Brand 1', 'https://example.com/feed1');
  lib.setFeederUrl('ss1', 'Brand 2', 'https://example.com/feed2');
  assert.equal(lib.getFeederUrl('ss1', 'brand 1'),
    'https://example.com/feed1');
  assert.equal(lib.getFeederUrl('ss1', 'Brand 2'),
    'https://example.com/feed2');
  // Updating a brand replaces its URL, no duplicate row.
  lib.setFeederUrl('ss1', 'Brand 1', 'https://example.com/feed1b');
  assert.equal(lib.getFeederUrl('ss1', 'Brand 1'),
    'https://example.com/feed1b');
  assert.equal(lib.getFeederUrl('ss1', 'Brand 3'), '');
});

test('authorizeScopes touches every service and reports the account', () => {
  const { env, lib } = setup({ aliases: ['alias@example.com'] });
  const res = plain(lib.authorizeScopes('ss1'));
  assert.deepEqual(res, {
    ok: true, email: 'owner@example.com',
    aliases: ['alias@example.com'],
  });
  assert.equal(env.sentMail.length, 0);
  // A failing Tasks service does not break authorization.
  env.tasksThrow = true;
  assert.equal(lib.authorizeScopes('ss1').ok, true);
});

test('applyBlueprint creates role tabs and rejects unknown roles', () => {
  const { env, lib, ss } = setup();
  const bp = lib.applyBlueprint(ss, 'feeder');
  assert.equal(bp, lib.BLUEPRINTS.feeder);
  plain(lib.BLUEPRINTS.feeder.tabs).forEach((tab) =>
    assert.ok(env.sheet('ss1', tab), tab));
  assert.throws(() => lib.applyBlueprint(ss, 'bogus'),
    /Unknown role: bogus/);
});

test('updateToBlueprint gates on role and stamps the version', () => {
  const { env, lib } = setup();
  assert.deepEqual(plain(lib.updateToBlueprint('ss1')),
    { ok: false, message: 'No role set yet.' });
  lib.runSetup('ss1', 'feeder', { feederBrand: 'Brand 1' });
  lib.setSetting('ss1', 'BLUEPRINT_VERSION', 'old');
  const res = plain(lib.updateToBlueprint('ss1'));
  assert.deepEqual(res, { ok: true, role: 'feeder', blueprint: '1' });
  assert.equal(lib.getSetting('ss1', 'BLUEPRINT_VERSION'), '1');
  assert.ok(env.sheet('ss1', 'Lead Compiler'));
});

test('updateToBlueprint on a working sheet rebuilds working tabs', () => {
  const { env, lib } = setup();
  lib.runSetup('ss1', 'working', { brands: ['Brand 1'] });
  const res = plain(lib.updateToBlueprint('ss1'));
  assert.equal(res.role, 'working');
  assert.ok(env.sheet('ss1', 'Brand 1'));
  assert.ok(env.sheet('ss1', 'CRM'));
});

test('runSetup working: role, brands, tabs, template links, stamps', () => {
  const { env, lib } = setup();
  const res = plain(lib.runSetup('ss1', 'working',
    { brands: ['Brand 1', 'Brand 2'] }));
  assert.deepEqual(res, {
    ok: true, role: 'working',
    url: 'https://docs.google.com/spreadsheets/d/ss1',
  });
  assert.equal(lib.getRole('ss1'), 'working');
  assert.deepEqual(plain(lib.getBrands('ss1')), ['Brand 1', 'Brand 2']);
  assert.equal(lib.getSetting('ss1', 'SETUP_COMPLETE'), 'TRUE');
  ['Action Dashboard', 'CRM', 'CRM Sync', 'Settings', 'Brand 1',
   'Brand 2'].forEach((tab) => assert.ok(env.sheet('ss1', tab), tab));
  // 2 brands x 15 template keys seeded.
  assert.equal(lib.templateRowFor('ss1', 'Brand 2', 'Pricing').key,
    'Pricing');
});

test('runSetup feeder: feeder brand becomes the brand list', () => {
  const { env, lib } = setup();
  const res = plain(lib.runSetup('ss1', 'feeder', {
    feederBrand: 'Brand 1',
    workingSheetUrl: 'https://docs.google.com/spreadsheets/d/work1',
  }));
  assert.equal(res.role, 'feeder');
  assert.equal(lib.getSetting('ss1', 'FEEDER_BRAND'), 'Brand 1');
  assert.deepEqual(plain(lib.getBrands('ss1')), ['Brand 1']);
  assert.equal(lib.getSetting('ss1', 'WORKING_SHEET_URL'),
    'https://docs.google.com/spreadsheets/d/work1');
  assert.ok(env.sheet('ss1', 'Lead Compiler'));
  assert.equal(env.sheet('ss1', 'Action Dashboard'), null);
});

test('runSetup with wipe clears data before setting up', () => {
  const { env, lib } = setup();
  lib.runSetup('ss1', 'working', { brands: ['Brand 1'] });
  env.write('ss1', 'CRM', 2, 1, [['BRAN-1001', 'Brand 1']]);
  lib.setSetting('ss1', 'USER_FULLNAME', 'Previous Owner');
  lib.runSetup('ss1', 'working',
    { brands: ['Brand 2'], wipe: true });
  assert.equal(env.cell('ss1', 'CRM', 'A2'), '');
  assert.equal(lib.getSetting('ss1', 'USER_FULLNAME'), '');
  assert.deepEqual(plain(lib.getBrands('ss1')), ['Brand 2']);
  assert.equal(lib.getSetting('ss1', 'SETUP_COMPLETE'), 'TRUE');
});

test('ensureWelcomeSheet seeds first tab, shows, hides, keeps content', () => {
  const { env, lib, ss } = setup();
  lib.runSetup('ss1', 'working', { brands: ['Brand 1'] });
  assert.deepEqual(plain(lib.ensureWelcomeSheet('ss1', true)),
    { ok: true });
  const welcome = env.sheet('ss1', 'Welcome');
  assert.equal(ss.getSheets()[0].name, 'Welcome', 'first tab');
  assert.equal(welcome.isSheetHidden(), false);
  assert.equal(env.cell('ss1', 'Welcome', 'A1'),
    'Welcome to your CRM');
  const text = env.grid('ss1', 'Welcome').flat().join(' ');
  assert.ok(text.includes('CRM Menu'));
  assert.ok(text.includes('Authorize'));
  assert.ok(text.includes('New owner'));
  // Existing content is never overwritten; hiding keeps the sheet.
  env.write('ss1', 'Welcome', 2, 1, [['Owner note']]);
  lib.ensureWelcomeSheet('ss1', false);
  assert.equal(welcome.isSheetHidden(), true);
  assert.equal(env.cell('ss1', 'Welcome', 'A2'), 'Owner note');
  lib.ensureWelcomeSheet('ss1', true);
  assert.equal(welcome.isSheetHidden(), false);
  // Transfer wipe keeps Welcome intact.
  lib.wipeForTransfer(ss);
  assert.equal(env.cell('ss1', 'Welcome', 'A1'),
    'Welcome to your CRM');
});

test('setTabVisibilityForFirstRun hides all but Welcome, then exposes', () => {
  const { env, lib, ss } = setup();
  lib.runSetup('ss1', 'working', { brands: ['Brand 1'] });
  lib.setTabVisibilityForFirstRun('ss1', true);
  ss.getSheets().forEach((sh) => {
    assert.equal(sh.isSheetHidden(), sh.getName() !== 'Welcome',
      sh.getName() + ' visibility on first run');
  });
  assert.equal(ss.getSheets()[0].name, 'Welcome');
  lib.setTabVisibilityForFirstRun('ss1', false);
  ss.getSheets().forEach((sh) => {
    assert.equal(sh.isSheetHidden(), sh.getName() === 'Welcome',
      sh.getName() + ' visibility after setup');
  });
  const faq = env.grid('ss1', 'Welcome').flat().join(' ');
  assert.ok(faq.includes('TUTORIALS & FAQs'));
  assert.ok(faq.includes('Show Welcome page'));
  // Feeder: working tabs stay hidden after setup completes.
  const feeder = setup();
  feeder.lib.runSetup('ss1', 'feeder', { feederBrand: 'Brand 1' });
  feeder.ss.insertSheet('CRM');
  feeder.lib.setTabVisibilityForFirstRun('ss1', false);
  assert.equal(feeder.env.sheet('ss1', 'CRM').isSheetHidden(), true);
  assert.equal(
    feeder.env.sheet('ss1', 'Lead Compiler').isSheetHidden(), false);
});

test('_settingHelpRows_ linkSettingsToWelcome_ link Settings names to Welcome', () => {
  const { env, lib, ss } = setup();
  lib.runSetup('ss1', 'working', { brands: ['Brand 1'] });
  lib.setSetting('ss1', 'USER_FULLNAME', 'Owner One');
  lib.ensureSettings(ss);
  const help = plain(lib._settingHelpRows_());
  assert.ok(help.flat().includes('SETTINGS GUIDE'));
  plain(lib.SETTINGS_SEED).forEach((seed) => {
    assert.ok(help.flat().includes('SETTING: ' + seed[0]), seed[0]);
    assert.ok(lib.SETTING_HELP[seed[0]], 'help text for ' + seed[0]);
  });
  const welcome = env.sheet('ss1', 'Welcome');
  const guide = env.grid('ss1', 'Welcome').flat();
  assert.ok(guide.includes('SETTING: USER_BRANDS'));
  // Settings name cells carry internal links; values untouched.
  const settings = env.sheet('ss1', 'Settings');
  let linked = 0;
  env.grid('ss1', 'Settings').forEach((row, i) => {
    const meta = settings.metaAt(i + 1, 1);
    if (meta.linkUrl) {
      linked++;
      assert.ok(meta.linkUrl.startsWith(
        '#gid=' + welcome.getSheetId() + '&range=A'), meta.linkUrl);
    }
  });
  assert.equal(linked, plain(lib.SETTINGS_SEED).length);
  assert.equal(lib.getSetting('ss1', 'USER_FULLNAME'), 'Owner One');
  assert.equal(lib.getSetting('ss1', 'USER_BRANDS'), 'Brand 1');
});

test('wipeForTransfer keeps Copy? settings, role and Field Map only', () => {
  const { env, lib, ss } = setup();
  lib.runSetup('ss1', 'feeder', { feederBrand: 'Brand 1' });
  lib.setSetting('ss1', 'USER_FULLNAME', 'Owner One');
  lib.setSetting('ss1', 'MENU_NAME', 'Kept Menu'); // Copy? ticked seed
  env.write('ss1', 'Settings', 2, 34, [['Brand 1', 'Healthcare']]);
  env.write('ss1', 'Lead Compiler', 2, 1, [['BRAN-1001', 'Brand 1']]);
  const fieldMapBefore = env.grid('ss1', 'Field Map');
  lib.wipeForTransfer(ss);
  assert.equal(lib.getSetting('ss1', 'USER_FULLNAME'), '');
  assert.equal(lib.getSetting('ss1', 'MENU_NAME'), 'Kept Menu');
  assert.equal(lib.getRole('ss1'), 'feeder');
  assert.equal(lib.getSetting('ss1', 'USER_BRANDS'), '');
  assert.equal(lib.getSetting('ss1', 'FEEDER_BRAND'), '');
  assert.equal(lib.getSetting('ss1', 'SETUP_COMPLETE'), 'FALSE');
  assert.deepEqual(plain(lib.getBrandIndustryExclusions('ss1', 'Brand 1')),
    []);
  // Data cleared to headers; Field Map untouched.
  assert.equal(env.cell('ss1', 'Lead Compiler', 'A1'),
    'Customer Number');
  assert.equal(env.cell('ss1', 'Lead Compiler', 'A2'), '');
  assert.deepEqual(env.grid('ss1', 'Field Map'), fieldMapBefore);
});

test('createSheetFromTemplate feeder joins the working sheet', () => {
  const { env, lib } = setup();
  lib.runSetup('ss1', 'working', { brands: ['Brand 1'] });
  const res = plain(lib.createSheetFromTemplate(
    'ss1', 'feeder', 'Brand 2 Feeder', { feederBrand: 'Brand 2' }));
  assert.equal(res.ok, true);
  assert.equal(res.role, 'feeder');
  const copy = env.spreadsheet(res.id);
  assert.ok(copy, 'copy registered');
  assert.equal(copy.getName(), 'Brand 2 Feeder');
  // The copy is set up as that brand's feeder, pointing back here.
  assert.equal(lib.getRole(res.id), 'feeder');
  assert.equal(lib.getSetting(res.id, 'FEEDER_BRAND'), 'Brand 2');
  assert.equal(lib.getSetting(res.id, 'WORKING_SHEET_URL'),
    'https://docs.google.com/spreadsheets/d/ss1');
  assert.ok(env.sheet(res.id, 'Lead Compiler'));
  // Working sheet gained the brand, its page, feeder URL, templates.
  assert.deepEqual(plain(lib.getBrands('ss1')), ['Brand 1', 'Brand 2']);
  assert.ok(env.sheet('ss1', 'Brand 2'));
  assert.equal(lib.getFeederUrl('ss1', 'Brand 2'), res.url);
  assert.ok(lib.templateRowFor('ss1', 'Brand 2', 'Introduction'));
  const formula = env.sheet('ss1', 'Brand 2').getRange('C1').getFormula();
  assert.ok(formula.includes('IMPORTRANGE'), formula);
});

test('createSheetFromTemplate working copy inherits the brand list', () => {
  const { env, lib } = setup();
  lib.runSetup('ss1', 'working', { brands: ['Brand 1', 'Brand 2'] });
  lib.setSetting('ss1', 'USER_FULLNAME', 'Owner One');
  const res = plain(lib.createSheetFromTemplate(
    'ss1', 'working', 'Second Rep', {}));
  assert.equal(lib.getRole(res.id), 'working');
  assert.deepEqual(plain(lib.getBrands(res.id)), ['Brand 1', 'Brand 2']);
  // Personal settings do not carry to the copy.
  assert.equal(lib.getSetting(res.id, 'USER_FULLNAME'), '');
  assert.ok(env.sheet(res.id, 'Brand 1'));
});

test('_parseTime_ parses HH:MM to minutes', () => {
  const { lib } = setup();
  assert.equal(lib._parseTime_('09:00'), 540);
  assert.equal(lib._parseTime_('9:30'), 570);
  assert.equal(lib._parseTime_('17:45'), 1065);
  assert.equal(lib._parseTime_(''), null);
  assert.equal(lib._parseTime_('noon'), null);
  assert.equal(lib._parseTime_(null), null);
});

test('getWorkingHours reads the N:R table', () => {
  const { lib, ss } = setup();
  assert.deepEqual(plain(lib.getWorkingHours('ss1')), {});
  lib.ensureSettings(ss);
  const hours = plain(lib.getWorkingHours('ss1'));
  assert.deepEqual(hours['Monday'], {
    start: 540, lunchStart: 720, lunchStop: 780, end: 1020,
  });
  assert.deepEqual(hours['Saturday'], {
    start: null, lunchStart: null, lunchStop: null, end: null,
  });
});

test('getCallLengthMinutes returns the ticked length, default 30', () => {
  const { env, lib, ss } = setup();
  assert.equal(lib.getCallLengthMinutes('ss1'), 30);
  lib.ensureSettings(ss);
  assert.equal(lib.getCallLengthMinutes('ss1'), 30); // seeded tick
  env.write('ss1', 'Settings', 2, 20, [
    ['00:15', false], ['00:30', false],
    ['00:45', true], ['01:00', false],
  ]);
  assert.equal(lib.getCallLengthMinutes('ss1'), 45);
  env.write('ss1', 'Settings', 2, 21,
    [[false], [false], [false], [false]]);
  assert.equal(lib.getCallLengthMinutes('ss1'), 30);
});

// 2026-12-21 is a Monday; 2026-12-19 a Saturday.
test('findNextSlot finds the first working-hours slot', () => {
  const { lib, ss } = setup();
  lib.ensureSettings(ss);
  const slot = lib.findNextSlot('ss1', '2026-12-21T08:00:00');
  assert.equal(new Date(slot.start).getHours(), 9);
  assert.equal(new Date(slot.start).getMinutes(), 0);
  assert.equal(slot.minutes, 30);
  assert.equal(new Date(slot.end) - new Date(slot.start), 30 * 60000);
  // Exactly at the cursor is offered when free: 09:00 gives 09:00.
  const atNine = lib.findNextSlot('ss1', '2026-12-21T09:00:00');
  assert.equal(new Date(atNine.start).getHours(), 9);
  assert.equal(new Date(atNine.start).getMinutes(), 0);
});

test('findNextSlot skips lunch, evenings and weekends', () => {
  const { lib, ss } = setup();
  lib.ensureSettings(ss);
  // 11:45 + 30 min would cross lunch: next is 13:00.
  const lunch = lib.findNextSlot('ss1', '2026-12-21T11:45:00');
  assert.equal(new Date(lunch.start).getHours(), 13);
  // Friday evening rolls to Monday 09:00.
  const weekend = lib.findNextSlot('ss1', '2026-12-18T16:45:00');
  const start = new Date(weekend.start);
  assert.equal(start.getDay(), 1);
  assert.equal(start.getHours(), 9);
});

test('findNextSlot avoids calendar clashes', () => {
  const { env, lib, ss } = setup();
  lib.ensureSettings(ss);
  env.calendarEvents.push({
    id: 'busy-1', title: 'Busy',
    start: new Date(2026, 11, 21, 9, 0),
    end: new Date(2026, 11, 21, 10, 0),
  });
  const slot = lib.findNextSlot('ss1', '2026-12-21T08:00:00');
  assert.equal(new Date(slot.start).getHours(), 10);
  assert.equal(new Date(slot.start).getMinutes(), 0);
});

test('findNextSlot returns null when no hours are configured', () => {
  const { env, lib, ss } = setup();
  lib.ensureSettings(ss);
  // Blank every day's window.
  const blank = plain(lib.WORKING_HOURS_DEFAULTS)
    .map((r) => [r[0], '', '', '', '']);
  env.write('ss1', 'Settings', 2, 14, blank);
  assert.equal(lib.findNextSlot('ss1', '2026-12-21T08:00:00'), null);
});

test('followUpDateFor converts labels via the durations list', () => {
  const { lib, ss } = setup();
  lib.ensureSettings(ss);
  const before = Date.now();
  const tomorrow = lib.followUpDateFor('ss1', 'Callback tomorrow');
  const deltaH = (new Date(tomorrow) - before) / 3600000;
  assert.ok(deltaH > 23.9 && deltaH < 24.1, 'delta ' + deltaH);
  const twoHours = lib.followUpDateFor('ss1', 'Callback in 2 hours');
  assert.ok(Math.abs((new Date(twoHours) - before) / 3600000 - 2) < 0.1);
  assert.equal(lib.followUpDateFor('ss1', '-- None --'), '');
  assert.equal(lib.followUpDateFor('ss1', 'Custom date/time'), '');
  assert.equal(lib.followUpDateFor('ss1', 'No such label'), '');
});
