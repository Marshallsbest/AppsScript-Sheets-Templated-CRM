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
  assert.equal(env.cell('ss1', 'Settings', [2, 30]), 'Status');
  assert.equal(env.cell('ss1', 'Settings', [65, 30]), 'google_id');
});

test('_refreshPlaceholderReference_ writes AQ:AS, refreshes, spares neighbours', () => {
  const { env, lib, ss } = setup();
  lib.ensureSettings(ss);
  // Neighbouring columns outside AQ:AS are user territory.
  const sh = env.sheet('ss1', 'Settings');
  sh.getRange(1, 42).setValue('keep AP');
  sh.getRange(2, 46).setValue('keep AT');
  // Legacy brand rows older versions wrote below the shared
  // table (v74: brand tokens live on brand cards only).
  sh.getRange(15, 43).setValue('[BRAND_LINK]');
  sh.getRange(16, 43).setValue('[AFFILIATE_LINK]');
  sh.getRange(17, 43).setValue('[BRAND_LOGO]');
  assert.equal(lib._refreshPlaceholderReference_(ss), true);
  assert.equal(env.cell('ss1', 'Settings', [1, 43]), 'Placeholder');
  assert.equal(env.cell('ss1', 'Settings', [1, 44]), 'Fills with');
  assert.equal(env.cell('ss1', 'Settings', [1, 45]), 'Comes from');
  const grid = env.grid('ss1', 'Settings');
  const tokens = grid.slice(1, 14).map((r) => r[42]);
  assert.deepEqual(tokens, [
    '[BRAND]', '[FIRST_NAME]', '[SALON_NAME]', '[CUSTOMER_NAME]',
    '[BOOKING_LINK]', '[WEBSITE]', '[TAGLINE]', '[SENDER_NAME]',
    '[SENDER_PHONE]', '[SENDER_EMAIL]', '[COMPANY_NAME]',
    '[COMPANY_ADDRESS]', '[COMPANY_PHONE]']);
  const salon = grid.find((r) => r[42] === '[SALON_NAME]');
  assert.match(salon[44], /Company Name/);
  const booking = grid.find((r) => r[42] === '[BOOKING_LINK]');
  assert.match(booking[44], /BOOKING_LINK/);
  // Brand tokens are not in the general table; legacy rows
  // below the shared table are cleared by the refresh.
  for (const row of [15, 16, 17]) {
    assert.equal(env.cell('ss1', 'Settings', [row, 43]) || '',
      '', 'legacy brand row ' + row + ' cleared');
  }
  assert.ok(!grid.some((r) => r[42] === '[BRAND_LINK]'));
  assert.equal(env.cell('ss1', 'Settings', [1, 42]), 'keep AP');
  assert.equal(env.cell('ss1', 'Settings', [2, 46]), 'keep AT');
  // Idempotent: current table is not rewritten.
  assert.equal(lib._refreshPlaceholderReference_(ss), false);
  // Refresh repairs a tampered/stale cell on next load.
  sh.getRange(4, 44).setValue('stale');
  assert.equal(lib._refreshPlaceholderReference_(ss), true);
  assert.notEqual(env.cell('ss1', 'Settings', [4, 44]), 'stale');
  assert.equal(env.cell('ss1', 'Settings', [1, 42]), 'keep AP');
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

test('_roleFromTitle_ getRole: Settings wins, Feeder title is backup', () => {
  const { env, lib } = setup();
  assert.equal(lib._roleFromTitle_('Brand 1 Feeder'), 'feeder');
  assert.equal(lib._roleFromTitle_('brand 1 FEEDER copy'), 'feeder');
  assert.equal(lib._roleFromTitle_('Brand 1 leads'), '');
  assert.equal(lib.getRole('ss1'), '');
  lib.setSetting('ss1', 'SHEET_ROLE', ' Working ');
  assert.equal(lib.getRole('ss1'), 'working');
  // Missing SHEET_ROLE + Feeder title: infer and stamp Settings.
  env.addSpreadsheet('feedTitle', 'Brand 2 Feeder');
  assert.equal(lib.getRole('feedTitle'), 'feeder');
  assert.equal(lib.getSetting('feedTitle', 'SHEET_ROLE'), 'feeder',
    'inferred role stamped back into Settings');
  // Rename-proof: the stamped setting, not the title, is record.
  env.spreadsheet('feedTitle').name = 'Renamed leads';
  assert.equal(lib.getRole('feedTitle'), 'feeder');
  // Invalid SHEET_ROLE also falls back to the title and is repaired.
  env.addSpreadsheet('feedBadRole', 'Brand 3 feeder');
  lib.setSetting('feedBadRole', 'SHEET_ROLE', 'banana');
  assert.equal(lib.getRole('feedBadRole'), 'feeder');
  assert.equal(lib.getSetting('feedBadRole', 'SHEET_ROLE'), 'feeder');
  // A valid setting always wins over a Feeder title.
  env.addSpreadsheet('workTitle', 'Working Feeder');
  lib.setSetting('workTitle', 'SHEET_ROLE', 'working');
  assert.equal(lib.getRole('workTitle'), 'working');
  assert.equal(lib.getSetting('workTitle', 'SHEET_ROLE'), 'working');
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

test('disconnectAllFeeders clears records + brand-page imports', () => {
  const { env, lib, ss } = setup();
  lib.ensureSettings(ss);
  lib.setFeederUrl('ss1', 'Brand 1',
    'https://docs.google.com/spreadsheets/d/feed1');
  lib.setFeederUrl('ss1', 'Brand 2',
    'https://docs.google.com/spreadsheets/d/feed2');
  const page1 = ss.insertSheet('Brand 1');
  page1.getRange(1, 3).setFormula(
    '=IMPORTRANGE("https://docs.google.com/spreadsheets/d/feed1",' +
    '"Lead Compiler!A1:AZ1000")');
  const page2 = ss.insertSheet('Brand 2');
  page2.getRange(1, 3).setFormula(
    '=IMPORTRANGE("https://docs.google.com/spreadsheets/d/feed2",' +
    '"Lead Compiler!A1:AZ1000")');
  const other = ss.insertSheet('Notes');
  other.getRange(1, 3).setFormula('=SUM(A1:B1)');
  const res = plain(lib.disconnectAllFeeders('ss1'));
  assert.deepEqual(res,
    { ok: true, disconnected: 2, importsCleared: 2 });
  assert.equal(lib.hasConnectedFeeder('ss1'), false);
  assert.equal(lib.getFeederUrl('ss1', 'Brand 1'), '');
  assert.equal(page1.getRange(1, 3).getFormula(), '',
    'brand page import cleared, sheet kept');
  assert.equal(page2.getRange(1, 3).getFormula(), '');
  assert.equal(other.getRange(1, 3).getFormula(), '=SUM(A1:B1)',
    'unrelated formulas untouched');
  // Settings headers kept.
  const settings = env.grid('ss1', 'Settings');
  assert.ok(settings[0].join(' ').includes('Brand'),
    'feeder table headers kept');
  // Idempotent: second disconnect clears nothing.
  assert.deepEqual(plain(lib.disconnectAllFeeders('ss1')),
    { ok: true, disconnected: 0, importsCleared: 0 });
});

test('listConnectedFeeders disconnectFeeder one feeder only', () => {
  const { lib, ss } = setup();
  lib.ensureSettings(ss);
  assert.deepEqual(plain(lib.listConnectedFeeders('ss1')), []);
  lib.setFeederUrl('ss1', 'Brand 1',
    'https://docs.google.com/spreadsheets/d/feed1');
  lib.setFeederUrl('ss1', 'Brand 2',
    'https://docs.google.com/spreadsheets/d/feed2');
  assert.deepEqual(plain(lib.listConnectedFeeders('ss1')), [
    { brand: 'Brand 1',
      url: 'https://docs.google.com/spreadsheets/d/feed1' },
    { brand: 'Brand 2',
      url: 'https://docs.google.com/spreadsheets/d/feed2' },
  ]);
  const page1 = ss.insertSheet('Brand 1');
  page1.getRange(1, 3).setFormula(
    '=IMPORTRANGE("https://docs.google.com/spreadsheets/d/feed1",' +
    '"Lead Compiler!A1:AZ1000")');
  const page2 = ss.insertSheet('Brand 2');
  page2.getRange(1, 3).setFormula(
    '=IMPORTRANGE("https://docs.google.com/spreadsheets/d/feed2",' +
    '"Lead Compiler!A1:AZ1000")');
  // Unknown brand refuses and changes nothing.
  const refused = plain(lib.disconnectFeeder('ss1', 'Brand 9'));
  assert.equal(refused.ok, false);
  assert.match(refused.message, /No feeder spreadsheet/);
  assert.equal(lib.listConnectedFeeders('ss1').length, 2);
  // Disconnect Brand 1 (case-insensitive): only its record and
  // import clear; Brand 2 stays connected and pulling.
  const res = plain(lib.disconnectFeeder('ss1', 'brand 1'));
  assert.deepEqual(res, {
    ok: true, brand: 'Brand 1',
    url: 'https://docs.google.com/spreadsheets/d/feed1',
    importsCleared: 1,
  });
  assert.equal(lib.getFeederUrl('ss1', 'Brand 1'), '');
  assert.equal(lib.getFeederUrl('ss1', 'Brand 2'),
    'https://docs.google.com/spreadsheets/d/feed2');
  assert.equal(page1.getRange(1, 3).getFormula(), '',
    'disconnected brand page import cleared, sheet kept');
  assert.match(page2.getRange(1, 3).getFormula(), /feed2/,
    'other brand page import untouched');
  assert.equal(lib.hasConnectedFeeder('ss1'), true,
    'one feeder remains connected');
  assert.deepEqual(plain(lib.listConnectedFeeders('ss1')), [
    { brand: 'Brand 2',
      url: 'https://docs.google.com/spreadsheets/d/feed2' },
  ]);
  // Disconnecting the last one leaves none; repeating refuses.
  assert.equal(lib.disconnectFeeder('ss1', 'Brand 2').ok, true);
  assert.equal(lib.hasConnectedFeeder('ss1'), false);
  assert.equal(lib.disconnectFeeder('ss1', 'Brand 2').ok, false);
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

test('updateToBlueprint on a working spreadsheet rebuilds working tabs', () => {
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
  // Placeholder reference table seeded at setup (AQ:AS).
  assert.equal(env.cell('ss1', 'Settings', [1, 43]),
    'Placeholder');
  assert.equal(env.cell('ss1', 'Settings', [14, 43]),
    '[COMPANY_PHONE]');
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
  const welcome = env.sheet('ss1', 'Getting Started');
  assert.equal(ss.getSheets()[0].name, 'Getting Started', 'first tab');
  assert.equal(welcome.isSheetHidden(), false);
  assert.equal(env.cell('ss1', 'Getting Started', 'A1'),
    'Welcome to your CRM');
  const text = env.grid('ss1', 'Getting Started').flat().join(' ');
  assert.ok(text.includes('CRM Menu'));
  assert.ok(text.includes('Authorize'));
  assert.ok(text.includes('New owner'));
  assert.ok(text.includes('only thing in the menu'),
    'Step 1 says setup is the only first-run menu item');
  // Intro (_welcomeIntroRows_): read-first instruction,
  // system overview, working vs feeder, feeder->working map,
  // all before STEP 1.
  assert.ok(text.includes(
    'Read all four steps before beginning Step 1'));
  assert.ok(text.includes('HOW THE SYSTEM WORKS'));
  assert.ok(text.includes('Working spreadsheet:'));
  assert.ok(text.includes('Feeder spreadsheet:'));
  assert.ok(text.includes('--compiled leads--'));
  assert.ok(text.includes('[Action Dashboard queue]'));
  const introGrid = env.grid('ss1', 'Getting Started');
  const readRow = introGrid.findIndex((r) =>
    String(r[0]).startsWith('Read all four steps')) + 1;
  const step1Row = introGrid.findIndex((r) =>
    String(r[0]).startsWith('STEP 1 ')) + 1;
  assert.ok(readRow > 0 && readRow < step1Row,
    'read-first instruction sits before Step 1');
  assert.equal(welcome.metaAt(readRow, 1).fontWeight, 'bold',
    'read-first instruction bold');
  const mapRow = introGrid.findIndex((r) =>
    String(r[0]).startsWith('[Brand 1 feeder]')) + 1;
  assert.equal(welcome.metaAt(mapRow, 1).fontFamily,
    'Courier New', 'line-map is monospace');
  assert.equal(welcome.hiddenGridlines, true,
    'Getting Started gridlines hidden');
  // Existing content is never overwritten; hiding keeps the sheet.
  env.write('ss1', 'Getting Started', 2, 1, [['Owner note']]);
  lib.ensureWelcomeSheet('ss1', false);
  assert.equal(welcome.isSheetHidden(), true);
  assert.equal(env.cell('ss1', 'Getting Started', 'A2'), 'Owner note');
  lib.ensureWelcomeSheet('ss1', true);
  assert.equal(welcome.isSheetHidden(), false);
  // Old seeded Step 1 wording is updated in place; an edited
  // cell is left alone.
  env.write('ss1', 'Getting Started', 5, 1,
    [['Click CRM Menu (in the menu bar above) \u2192 ' +
      'Set up this spreadsheet\u2026']]);
  lib.ensureWelcomeSheet('ss1', true);
  assert.ok(String(env.cell('ss1', 'Getting Started', 'A5'))
    .includes('only thing in the menu'),
    'old seed instruction migrated');
  env.write('ss1', 'Getting Started', 5, 1, [['My own note']]);
  lib.ensureWelcomeSheet('ss1', true);
  assert.equal(env.cell('ss1', 'Getting Started', 'A5'), 'My own note',
    'owner-edited Getting Started cell never overwritten');
  // _boldWelcomeTitles_: every title bold by content, FAQ
  // questions bold (rich text), seeded body lines normal.
  lib.ensureWelcomeSheet('ss1', true);
  const wGrid = env.grid('ss1', 'Getting Started');
  const rowOf = (pred) => wGrid.findIndex((r) => pred(String(r[0]))) + 1;
  ['STEP 1', 'STEP 2', 'STEP 3', 'STEP 4'].forEach((step) => {
    const row = rowOf((t) => t.startsWith(step + ' '));
    assert.ok(row > 0, step + ' present');
    assert.equal(welcome.metaAt(row, 1).fontWeight, 'bold',
      step + ' title bold');
  });
  ['TUTORIALS & FAQs', 'SETTINGS GUIDE',
    'SETTING: SHEET_ROLE', 'SETTING: USER_FULLNAME'].forEach((t) => {
    const row = rowOf((x) => x === t);
    assert.ok(row > 0, t + ' present');
    assert.equal(welcome.metaAt(row, 1).fontWeight, 'bold',
      t + ' bold');
  });
  const faqRow = rowOf((t) => t.startsWith('How do I add leads?'));
  const faqRich = welcome.metaAt(faqRow, 1).richText;
  assert.ok(faqRich, 'FAQ row carries rich text');
  assert.equal(faqRich.textStyles.length, 1);
  assert.equal(faqRich.textStyles[0].style.bold, true);
  assert.equal(
    faqRich.text.slice(faqRich.textStyles[0].start,
      faqRich.textStyles[0].end),
    'How do I add leads?', 'only the FAQ question is bold');
  const exampleRow = rowOf((t) =>
    t.startsWith('You do not choose a role'));
  assert.equal(welcome.metaAt(exampleRow, 1).fontWeight, 'normal',
    'seeded step-3 body line not bold');
  // Stale hide-note variants (tab + sheet wording) migrate to
  // the guide-until-first-feeder wording; owner text untouched.
  ['tab', 'sheet'].forEach((word) => {
    env.write('ss1', 'Getting Started', 18, 1,
      [['After setup this page hides itself. It is not ' +
        'deleted: right-click any ' + word + ' \u2192 Unhide ' +
        'sheet \u2192 Welcome brings it back whenever you ' +
        'want it.']]);
    lib.ensureWelcomeSheet('ss1', true);
    const note = String(env.cell('ss1', 'Getting Started', 'A18'));
    assert.ok(note.includes('stays visible as your guide'),
      word + ' variant migrated');
    assert.ok(note.includes('Show Getting Started page'), note);
    assert.equal(welcome.metaAt(18, 1).fontWeight, 'normal',
      'hide note body line not bold');
  });
  // Transfer wipe keeps Getting Started intact.
  lib.wipeForTransfer(ss);
  assert.equal(env.cell('ss1', 'Getting Started', 'A1'),
    'Welcome to your CRM');
});

test('_isGuideSheet_ _migrateSheetNames_ _welcomeOverviewRows_ ' +
  '_ensureWelcomeOverview_ _moveSheet1ToWelcome_ ' +
  '_reflowWelcomeContent_ rename guide, ' +
  'move Sheet1 into Welcome', () => {
  const { env, lib, ss } = setup();
  // Pre-v29 spreadsheet: guide named Welcome, default Sheet1.
  const guide = env.seed('ss1', 'Welcome', [
    ['Welcome to your CRM'],
    ['Start here \u2014 two minutes and this sheet is yours.'],
    ['Can I see this page again? CRM Menu \u2192 Show ' +
     'Welcome page, any time.'],
    ['SETTINGS GUIDE'],
    ['SETTING: USER_BRANDS'],
  ]);
  const gid = guide.getSheetId();
  const sheet1 = env.seed('ss1', 'Sheet1', []);
  assert.equal(lib._isGuideSheet_(guide), true);
  assert.equal(lib._isGuideSheet_(sheet1), false);
  lib.ensureWelcomeSheet('ss1', true);
  // Renamed in place: same sheet object and gid, content kept,
  // so Settings-guide links (#gid) survive the rename.
  assert.equal(env.sheet('ss1', 'Getting Started'), guide);
  assert.equal(guide.getSheetId(), gid);
  assert.equal(env.cell('ss1', 'Getting Started', 'A1'),
    'Welcome to your CRM');
  const faq = env.grid('ss1', 'Getting Started').flat().join(' ');
  assert.ok(faq.includes('Show Getting Started page'), faq);
  assert.ok(!faq.includes('Show Welcome page'), faq);
  // Default Sheet1 became Welcome, gridlines off.
  assert.equal(env.sheet('ss1', 'Welcome'), sheet1);
  assert.equal(env.sheet('ss1', 'Sheet1'), null);
  assert.equal(sheet1.hiddenGridlines, true,
    'Welcome gridlines hidden');
  assert.equal(guide.hiddenGridlines, true,
    'Getting Started gridlines hidden');
  // Idempotent: second pass renames nothing.
  lib._migrateSheetNames_(ss);
  assert.equal(env.sheet('ss1', 'Getting Started'), guide);
  assert.equal(env.sheet('ss1', 'Welcome'), sheet1);

  // Sheet1 with user data: content moves into Welcome
  // (Luke, Dec 22 correction), Sheet1 is deleted, and the
  // system overview + flow diagram seed above it once.
  const data = setup();
  data.env.seed('ss1', 'Sheet1', [
    ['Owner data', 42],
    ['=SUM(B1:B1)', 'note'],
  ]);
  data.env.sheet('ss1', 'Sheet1').getRange(1, 1)
    .setFontWeight('bold');
  data.lib._migrateSheetNames_(data.ss);
  assert.equal(data.env.sheet('ss1', 'Sheet1'), null,
    'Sheet1 deleted after move');
  const movedWelcome = data.env.sheet('ss1', 'Welcome');
  assert.ok(movedWelcome, 'Welcome created');
  assert.equal(movedWelcome.hiddenGridlines, true);
  const movedGrid = data.env.grid('ss1', 'Welcome');
  const movedFlat = movedGrid.flat().map(String);
  assert.ok(movedFlat.includes('HOW THIS SYSTEM WORKS'),
    'overview seeded');
  assert.ok(movedFlat.some((v) =>
    v.includes('THE FLOW')), 'flow diagram seeded');
  assert.ok(movedFlat.some((v) =>
    v.includes('--compiled leads--')), 'diagram arrows present');
  assert.ok(movedFlat.includes('Owner data'),
    'Sheet1 content moved');
  assert.ok(movedFlat.includes('42'), 'numeric cell moved');
  assert.ok(movedFlat.includes('note'), 'second row moved');
  const formulaRow = movedWelcome
    .getRange(1, 1, movedWelcome.getLastRow(), 1).getFormulas()
    .findIndex((r) => r[0] === '=SUM(B1:B1)');
  assert.ok(formulaRow >= 0, 'formula moved as formula');
  const ownerRow = movedGrid.findIndex((r) => r[0] === 'Owner data');
  assert.equal(movedWelcome.metaAt(ownerRow + 1, 1).fontWeight,
    'bold', 'formatting copied');
  // Idempotent: second pass adds no second diagram, moves nothing.
  const rowsBefore = movedWelcome.getLastRow();
  data.lib._migrateSheetNames_(data.ss);
  assert.equal(movedWelcome.getLastRow(), rowsBefore,
    'diagram seeded once only');
  assert.equal(data.env.grid('ss1', 'Welcome').flat()
    .filter((v) => v === 'HOW THIS SYSTEM WORKS').length, 1);

  // Welcome already has content: Sheet1 content appends below
  // a separator, existing content never overwritten.
  const append = setup();
  append.env.seed('ss1', 'Welcome', [['My own landing page']]);
  append.env.seed('ss1', 'Sheet1', [['From sheet one']]);
  append.lib._migrateSheetNames_(append.ss);
  assert.equal(append.env.sheet('ss1', 'Sheet1'), null);
  const appendFlat = append.env.grid('ss1', 'Welcome')
    .flat().map(String);
  assert.ok(appendFlat.includes('My own landing page'),
    'existing Welcome content kept');
  assert.ok(appendFlat.some((v) =>
    v.includes('Moved from Sheet1')), 'separator present');
  assert.ok(appendFlat.includes('From sheet one'),
    'Sheet1 content appended');
  assert.ok(
    appendFlat.indexOf('My own landing page') <
    appendFlat.indexOf('From sheet one'),
    'appended below existing content');

  // A Welcome sheet without guide content is not renamed; the
  // guide is seeded as Getting Started and Welcome is left be.
  const own = setup();
  own.env.seed('ss1', 'Welcome', [['My own landing page']]);
  own.lib.ensureWelcomeSheet('ss1', true);
  // Overview seeds above the owner's content, which is kept.
  assert.equal(own.env.cell('ss1', 'Welcome', 'A1'), 'Welcome');
  assert.ok(own.env.grid('ss1', 'Welcome').flat()
    .includes('My own landing page'),
    'owner Welcome content preserved below overview');
  assert.equal(own.env.cell('ss1', 'Getting Started', 'A1'),
    'Welcome to your CRM');
  assert.equal(
    own.env.sheet('ss1', 'Welcome').hiddenGridlines, true);

  // Squished moved prose in narrow B/C reflows into wide
  // wrapped column A; Renovaré branding stripped (Luke).
  const squished = setup();
  squished.env.seed('ss1', 'Welcome', [
    ['Welcome'],
    ['HOW THIS SYSTEM WORKS'],
    ['', 'Renovaré', 'CRM Sales Lead System'],
    ['', 'This system is designed to be used'],
    ['', 'at the sales level to manage new client leads'],
  ]);
  squished.lib._migrateSheetNames_(squished.ss);
  const sqGrid = squished.env.grid('ss1', 'Welcome');
  const sqFlat = sqGrid.flat().map(String).join(' ');
  assert.ok(!/Renovar/.test(sqFlat), 'brand stripped: ' + sqFlat);
  assert.ok(sqGrid.some((r) =>
    r[0] === 'CRM Sales Lead System'),
    'title reflowed into column A');
  assert.ok(sqGrid.some((r) =>
    r[0] === 'This system is designed to be used'),
    'body reflowed into column A');
  assert.ok(sqGrid.every((r) => !r[1] && !r[2]),
    'side columns cleared');
  const sqWelcome = squished.env.sheet('ss1', 'Welcome');
  assert.equal(sqWelcome.columnWidths[1], 720,
    'column A wide');
  const titleRow = sqGrid.findIndex((r) =>
    r[0] === 'CRM Sales Lead System');
  assert.equal(sqWelcome.metaAt(titleRow + 1, 1).fontWeight,
    'bold', 'title bold');
});

test('setTabVisibilityForFirstRun hides all but Getting Started, then exposes', () => {
  const { env, lib, ss } = setup();
  lib.runSetup('ss1', 'working', { brands: ['Brand 1'] });
  lib.setTabVisibilityForFirstRun('ss1', true);
  ss.getSheets().forEach((sh) => {
    assert.equal(sh.isSheetHidden(), sh.getName() !== 'Getting Started',
      sh.getName() + ' visibility on first run');
  });
  assert.equal(ss.getSheets()[0].name, 'Getting Started');
  // Claim/setup-complete from Welcome-only: role sheets are
  // exposed, guide hides, and the user lands on the Action
  // Dashboard (regression: v23 hid the guide first, Sheets threw,
  // and the expose step never ran).
  lib.setTabVisibilityForFirstRun('ss1', false);
  ss.getSheets().forEach((sh) => {
    assert.equal(sh.isSheetHidden(), false,
      sh.getName() + ' visible after claim (Getting Started guide stays)');
  });
  assert.equal(ss.getActiveSheet().getName(), 'Action Dashboard',
    'claim lands on Action Dashboard, not Getting Started');
  // Once a feeder exists, Getting Started hides; sheets stay exposed.
  assert.equal(lib.hasConnectedFeeder('ss1'), false);
  lib.setFeederUrl('ss1', 'Brand 1',
    'https://docs.google.com/spreadsheets/d/feeder1');
  assert.equal(lib.hasConnectedFeeder('ss1'), true);
  lib.setTabVisibilityForFirstRun('ss1', false);
  ss.getSheets().forEach((sh) => {
    assert.equal(sh.isSheetHidden(), sh.getName() === 'Getting Started',
      sh.getName() + ' visibility after first feeder');
  });
  assert.equal(ss.getActiveSheet().getName(), 'Action Dashboard');
  const faq = env.grid('ss1', 'Getting Started').flat().join(' ');
  assert.ok(faq.includes('TUTORIALS & FAQs'));
  assert.ok(faq.includes('Show Getting Started page'));
  // Feeder: working tabs stay hidden after setup completes.
  const feeder = setup();
  feeder.lib.runSetup('ss1', 'feeder', { feederBrand: 'Brand 1' });
  feeder.ss.insertSheet('CRM');
  feeder.lib.setTabVisibilityForFirstRun('ss1', false);
  assert.equal(feeder.env.sheet('ss1', 'CRM').isSheetHidden(), true);
  assert.equal(
    feeder.env.sheet('ss1', 'Lead Compiler').isSheetHidden(), false);
  assert.equal(feeder.ss.getActiveSheet().getName(),
    'Lead Compiler', 'feeder claim lands on Lead Compiler');
});

test('_settingHelpRows_ linkSettingsToWelcome_ link Settings names to Getting Started', () => {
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
  const welcome = env.sheet('ss1', 'Getting Started');
  const guide = env.grid('ss1', 'Getting Started').flat();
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

test('_ensureWelcomeIntro_ migrates old seed, relinks Settings, keeps owner edits', () => {
  const { env, lib, ss } = setup();
  lib.runSetup('ss1', 'working', { brands: ['Brand 1'] });
  lib.ensureWelcomeSheet('ss1', true);
  const welcome = env.sheet('ss1', 'Getting Started');
  // Recreate the pre-intro seed: delete the intro rows so
  // STEP 1 sits at row 4 again, then relink Settings to the
  // shifted-up guide.
  const grid = env.grid('ss1', 'Getting Started');
  const readRow = grid.findIndex((r) =>
    String(r[0]).startsWith('Read all four steps')) + 1;
  const step1Row = grid.findIndex((r) =>
    String(r[0]).startsWith('STEP 1 ')) + 1;
  for (let r = step1Row - 2; r >= readRow; r--) welcome.deleteRow(r);
  assert.equal(env.cell('ss1', 'Getting Started', 'A4'),
    'STEP 1 \u2014 Open the setup dialogue');
  lib.ensureSettings(ss);
  const settings = env.sheet('ss1', 'Settings');
  const brandsRow = env.grid('ss1', 'Settings')
    .findIndex((r) => r[0] === 'USER_BRANDS') + 1;
  const linkBefore = settings.metaAt(brandsRow, 1).linkUrl;
  const guideBefore = env.grid('ss1', 'Getting Started')
    .findIndex((r) => r[0] === 'SETTING: USER_BRANDS') + 1;
  assert.ok(linkBefore.endsWith('&range=A' + guideBefore),
    'link points at pre-intro guide row: ' + linkBefore);
  // Migration inserts the intro and recomputes link ranges.
  lib.ensureWelcomeSheet('ss1', true);
  const after = env.grid('ss1', 'Getting Started');
  assert.ok(after.flat().join(' ').includes(
    'Read all four steps before beginning Step 1'));
  const guideAfter = after
    .findIndex((r) => r[0] === 'SETTING: USER_BRANDS') + 1;
  assert.ok(guideAfter > guideBefore, 'guide shifted down');
  assert.ok(settings.metaAt(brandsRow, 1).linkUrl
    .endsWith('&range=A' + guideAfter),
    'Settings link recomputed to shifted guide row');
  // Idempotent: a second pass inserts nothing.
  const rowsAfter = welcome.getLastRow();
  lib.ensureWelcomeSheet('ss1', true);
  assert.equal(welcome.getLastRow(), rowsAfter);
  // Owner-edited subtitle: no insertion, edit preserved.
  const edited = setup();
  edited.lib.runSetup('ss1', 'working', { brands: ['Brand 1'] });
  edited.lib.ensureWelcomeSheet('ss1', true);
  const ew = edited.env.sheet('ss1', 'Getting Started');
  const eGrid = edited.env.grid('ss1', 'Getting Started');
  const eRead = eGrid.findIndex((r) =>
    String(r[0]).startsWith('Read all four steps')) + 1;
  const eStep1 = eGrid.findIndex((r) =>
    String(r[0]).startsWith('STEP 1 ')) + 1;
  for (let r = eStep1 - 2; r >= eRead; r--) ew.deleteRow(r);
  edited.env.write('ss1', 'Getting Started', 2, 1, [['My own subtitle']]);
  edited.lib.ensureWelcomeSheet('ss1', true);
  assert.equal(edited.env.cell('ss1', 'Getting Started', 'A2'),
    'My own subtitle', 'owner edit preserved');
  assert.ok(!edited.env.grid('ss1', 'Getting Started').flat().join(' ')
    .includes('Read all four steps'),
    'no intro inserted over owner-edited seed');
});

test('_isPersonalSettingKey_ clearPersonalSettings clears personal values only', () => {
  const { env, lib } = setup();
  lib.runSetup('ss1', 'working', { brands: ['Brand 1'] });
  for (const [k, v] of [['USER_FULLNAME', 'Owner One'],
    ['USER_EMAIL', 'owner@example.com'], ['USER_MOBILE', '555'],
    ['USER_COMPANY', 'Co'], ['USER_COMPANY_ADDRESS', '1 St'],
    ['USER_COMP_PHONE', '555'], ['USER_WEBSITE', 'example.com'],
    ['BOOKING_LINK', 'https://example.com/book'],
    ['TAGLINE', 'Hello'], ['USER_SIGNATURE', 'Owner'],
    ['PORTAL_PASSWORD', 'secret']]) lib.setSetting('ss1', k, v);
  const res = plain(lib.clearPersonalSettings('ss1'));
  assert.equal(res.ok, true);
  for (const k of ['USER_FULLNAME', 'USER_EMAIL', 'USER_MOBILE',
    'USER_COMPANY', 'USER_COMPANY_ADDRESS', 'USER_COMP_PHONE',
    'USER_WEBSITE', 'USER_BRANDS', 'BOOKING_LINK', 'TAGLINE',
    'USER_SIGNATURE', 'PORTAL_PASSWORD']) {
    assert.equal(lib.getSetting('ss1', k), '', k + ' cleared');
    assert.ok(res.cleared.includes(k), k + ' reported cleared');
  }
  // System settings and structure stay.
  assert.equal(lib.getRole('ss1'), 'working');
  assert.equal(lib.getSetting('ss1', 'MENU_NAME'), 'CRM Menu');
  assert.ok(env.sheet('ss1', 'Settings'));
});

test('wipeForTransfer keeps Copy? settings, role and Field Map only', () => {
  const { env, lib, ss } = setup();
  lib.runSetup('ss1', 'feeder', { feederBrand: 'Brand 1' });
  lib.setSetting('ss1', 'USER_FULLNAME', 'Owner One');
  lib.setSetting('ss1', 'USER_WEBSITE', 'example.com'); // Copy? ticked
  lib.setSetting('ss1', 'TAGLINE', 'Hello'); // Copy? ticked
  lib.setSetting('ss1', 'MENU_NAME', 'Kept Menu'); // Copy? ticked seed
  env.write('ss1', 'Settings', 2, 34, [['Brand 1', 'Healthcare']]);
  env.write('ss1', 'Lead Compiler', 2, 1, [['BRAN-1001', 'Brand 1']]);
  const fieldMapBefore = env.grid('ss1', 'Field Map');
  lib.wipeForTransfer(ss);
  assert.equal(lib.getSetting('ss1', 'USER_FULLNAME'), '');
  assert.equal(lib.getSetting('ss1', 'USER_WEBSITE'), '',
    'personal clears even with Copy? ticked');
  assert.equal(lib.getSetting('ss1', 'TAGLINE'), '');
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

test('createSheetFromTemplate feeder joins the working spreadsheet', () => {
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
  assert.equal(lib.getSetting(res.id, 'SHEET_ROLE'), 'feeder',
    'role designated in Settings at creation');
  assert.equal(lib.getRole(res.id), 'feeder');
  assert.equal(lib.getSetting(res.id, 'FEEDER_BRAND'), 'Brand 2');
  assert.equal(lib.getSetting(res.id, 'WORKING_SHEET_URL'),
    'https://docs.google.com/spreadsheets/d/ss1');
  assert.equal(lib.getSetting(res.id, 'SETUP_COMPLETE'), 'TRUE',
    'created feeder arrives already set up for its creator');
  assert.ok(env.sheet(res.id, 'Lead Compiler'));
  // Working spreadsheet gained the brand, its page, feeder URL, templates.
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
  assert.equal(lib.getSetting(res.id, 'SHEET_ROLE'), 'working',
    'role designated in Settings at creation');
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

test('followUpDateFor converts labels via durations, snapped to working hours', () => {
  const { lib, ss } = setup();
  lib.ensureSettings(ss);
  const before = Date.now();
  const tomorrow = new Date(lib.followUpDateFor(
    'ss1', 'Callback tomorrow'));
  // At least ~24h out, and inside Mon-Fri 09:00-17:00, not lunch.
  assert.ok(tomorrow - before >= 23.9 * 3600000);
  assert.ok(tomorrow.getDay() >= 1 && tomorrow.getDay() <= 5);
  const mins = tomorrow.getHours() * 60 + tomorrow.getMinutes();
  assert.ok(mins >= 540 && mins < 1020, 'inside working day');
  assert.ok(mins < 720 || mins >= 780, 'not lunch');
  const week = new Date(lib.followUpDateFor(
    'ss1', 'Callback in 1 week'));
  assert.ok(week - before >= 167.9 * 3600000);
  assert.ok(week.getHours() >= 9 && week.getHours() < 17);
  assert.equal(lib.followUpDateFor('ss1', '-- None --'), '');
  assert.equal(lib.followUpDateFor('ss1', 'Custom date/time'), '');
  assert.equal(lib.followUpDateFor('ss1', 'No such label'), '');
});

test('saveYourDetails saves personal details, light validation', () => {
  const { lib } = setup();
  lib.runSetup('ss1', 'working', { brands: ['Brand 1'] });
  const res = plain(lib.saveYourDetails('ss1', {
    fullName: ' Jane Smith ', mobile: '(555) 123-4567',
    email: 'jane@example.com', company: 'Smith Wellness',
    companyAddress: '1 Main St', companyPhone: '1-800-555-0100 x12',
    website: 'example.com', bookingLink: 'https://example.com/book',
    tagline: 'Hello there',
  }));
  assert.equal(res.ok, true);
  assert.equal(lib.getSetting('ss1', 'USER_FULLNAME'), 'Jane Smith');
  assert.equal(lib.getSetting('ss1', 'USER_MOBILE'), '(555) 123-4567');
  assert.equal(lib.getSetting('ss1', 'USER_EMAIL'), 'jane@example.com');
  assert.equal(lib.getSetting('ss1', 'USER_COMPANY'), 'Smith Wellness');
  assert.equal(lib.getSetting('ss1', 'USER_COMPANY_ADDRESS'), '1 Main St');
  assert.equal(lib.getSetting('ss1', 'USER_COMP_PHONE'),
    '1-800-555-0100 x12');
  assert.equal(lib.getSetting('ss1', 'USER_WEBSITE'), 'example.com');
  assert.equal(lib.getSetting('ss1', 'BOOKING_LINK'),
    'https://example.com/book');
  assert.equal(lib.getSetting('ss1', 'TAGLINE'), 'Hello there');
  // Bad email / short phone refuse and save nothing.
  const bad = plain(lib.saveYourDetails('ss1',
    { fullName: 'Changed', email: 'not-an-email' }));
  assert.equal(bad.ok, false);
  assert.equal(lib.getSetting('ss1', 'USER_FULLNAME'), 'Jane Smith');
  const short = plain(lib.saveYourDetails('ss1', { mobile: '123' }));
  assert.equal(short.ok, false);
  // Blank clears.
  assert.equal(plain(lib.saveYourDetails('ss1', {})).ok, true);
  assert.equal(lib.getSetting('ss1', 'USER_FULLNAME'), '');
});

test('v71 Settings dialogue: _brandSettingKey_ _validHexColor_ _brandProfileFromSettings_ getBrandProfile', () => {
  const { env, lib, ss } = setup();
  lib.runSetup('ss1', 'working', { brands: ['Brand 1'] });
  assert.equal(lib._brandSettingKey_('Brand One!'), 'BRAND_ONE');
  assert.equal(lib._validHexColor_('#AABBCC', '#000000'), '#aabbcc');
  assert.equal(lib._validHexColor_('red', '#000000'), '#000000');
  // v95: every form the colour fields accept normalises, so a
  // stored variant never falls back / opens a picker black.
  assert.equal(lib._validHexColor_('AABBCC', '#000000'), '#aabbcc');
  assert.equal(lib._validHexColor_('#abc', '#000000'), '#aabbcc');
  assert.equal(lib._validHexColor_(' abc ', '#000000'), '#aabbcc');
  assert.equal(lib._validHexColor_('', '#f3f0ea'), '#f3f0ea');
  const profile = plain(lib._brandProfileFromSettings_(
    { USER_BRAND_COLOR: '#123456',
      BRAND_BRAND_1_INDUSTRY: 'Healthcare',
      BRAND_BRAND_1_LINK: 'https://example.com/brand' },
    'Brand 1', 'https://example.com/feeder', []));
  assert.equal(profile.primaryColor, '#123456',
    'legacy colour seeds primary');
  assert.equal(profile.industry, 'Healthcare');
  assert.equal(profile.connected, true);
  assert.equal(plain(lib.getBrandProfile('ss1', 'Brand 1')).name,
    'Brand 1');
  assert.ok(ss && env);
});

test('v71 _setSettingsBatch_ _settingsListColumn_ _writeSettingsList_', () => {
  const { env, lib, ss } = setup();
  lib.runSetup('ss1', 'working', { brands: ['Brand 1'] });
  const sh = ss.getSheetByName('Settings');
  assert.equal(lib._setSettingsBatch_(ss,
    { USER_FULLNAME: 'Jane', BRAND_BRAND_1_LOGO: 'https://x/y.png' }), 2);
  assert.equal(lib.getSetting('ss1', 'USER_FULLNAME'), 'Jane');
  assert.equal(lib.getSetting('ss1', 'BRAND_BRAND_1_LOGO'),
    'https://x/y.png');
  const col = lib._settingsListColumn_(sh, 'Status options');
  assert.ok(col > 0);
  assert.equal(lib._settingsListColumn_(sh, 'Nope'), 0);
  assert.equal(lib._writeSettingsList_(sh, 'Status options',
    ['New', 'Done']), true);
  assert.deepEqual(plain(lib.getList('ss1', 'Status options')),
    ['New', 'Done']);
  assert.equal(lib._writeSettingsList_(sh, 'Nope', []), false);
  assert.deepEqual(plain(lib.getList('ss1', 'New Status options')),
    [], 'retired list reads empty');
  assert.ok(env);
});

test('v71 getSettingsDialogueState saveSettingsDialogue _renameBrandRecords_ _propagateBrandProfile_', () => {
  const { lib } = setup();
  lib.runSetup('ss1', 'working', { brands: ['Brand 1'] });
  const state = plain(lib.getSettingsDialogueState('ss1'));
  assert.equal(state.brands[0].name, 'Brand 1');
  assert.ok(state.industries.length > 0);
  // General reference is shared-only; brand tokens ride
  // separately for rendering on each brand card (v74).
  assert.ok(!state.placeholders.some((r) =>
    r[0] === '[BRAND_LINK]' || r[0] === '[AFFILIATE_LINK]' ||
    r[0] === '[BRAND_LOGO]'));
  assert.deepEqual(state.brandPlaceholders.map((r) => r[0]),
    ['[BRAND_LINK]', '[AFFILIATE_LINK]', '[BRAND_LOGO]']);
  assert.ok('SHEET_ROLE' in state.system);
  const payload = plain(lib.getSettingsDialogueState('ss1'));
  payload.details.fullName = 'Jane Smith';
  payload.details.tutorialVideoUrl = 'https://example.com/video';
  payload.brands[0].industry = payload.industries
    .find((i) => i !== 'Unassigned') || payload.industries[0];
  payload.brands[0].link = 'https://example.com/brand';
  payload.brands[0].affiliateLink = 'https://example.com/aff';
  payload.brands.push({ originalName: '', name: 'Brand 2',
    industry: '', logo: '', primaryColor: '#112233',
    secondaryColor: '#445566', link: '', affiliateLink: '',
    feederUrl: '', connected: false, ctas: [] });
  const saved = plain(lib.saveSettingsDialogue('ss1', payload));
  assert.equal(saved.ok, true, saved.message);
  assert.deepEqual(saved.brands, ['Brand 1', 'Brand 2']);
  assert.equal(lib.getSetting('ss1', 'TUTORIAL_VIDEO_URL'),
    'https://example.com/video');
  assert.equal(lib.getSetting('ss1', 'BRAND_BRAND_1_LINK'),
    'https://example.com/brand');
  // Rename migrates records.
  const p2 = plain(lib.getSettingsDialogueState('ss1'));
  p2.brands[0].name = 'Brand One';
  const renamed = plain(lib.saveSettingsDialogue('ss1', p2));
  assert.equal(renamed.ok, true, renamed.message);
  assert.deepEqual(renamed.renamed, ['Brand 1 -> Brand One']);
  assert.equal(lib.getSetting('ss1', 'BRAND_BRAND_ONE_LINK'),
    'https://example.com/brand');
  // Direct helpers named + exercised.
  const ss = lib._ss_('ss1');
  lib._renameBrandRecords_(ss, 'Brand One', 'Brand One');
  assert.equal(lib._propagateBrandProfile_(
    { name: 'Brand One', industry: '', logo: '',
      primaryColor: '#112233', secondaryColor: '#445566',
      link: '', affiliateLink: '' }, ''), '');
  assert.match(lib._propagateBrandProfile_(
    { name: 'Brand One', industry: '', logo: '',
      primaryColor: '#112233', secondaryColor: '#445566',
      link: '', affiliateLink: '' },
    'https://docs.google.com/spreadsheets/d/nope/edit'),
    /Could not copy/);
  // Refusal saves nothing.
  const bad = plain(lib.getSettingsDialogueState('ss1'));
  bad.details.tutorialVideoUrl = 'not-a-url';
  assert.equal(plain(lib.saveSettingsDialogue('ss1', bad)).ok,
    false);
  assert.equal(lib.getSetting('ss1', 'TUTORIAL_VIDEO_URL'),
    'https://example.com/video');
});

test('_cacheGetJson_ _cachePutJson_ _invalidateCaches_ round-trip and clear', () => {
  const { lib } = setup();
  lib._cachePutJson_('k1', { a: 1 }, 60);
  assert.deepEqual(plain(lib._cacheGetJson_('k1')), { a: 1 });
  lib._cachePutJson_('mscrm:settings:work1', { x: 1 }, 60);
  lib._invalidateCaches_('work1');
  assert.equal(lib._cacheGetJson_('mscrm:settings:work1'), null);
  assert.equal(lib._cacheGetJson_('missing'), null);
});

test('_batchGetValues_ _batchUpdateValues_ use advanced Sheets with fallback shape', () => {
  const { env, lib } = setup();
  assert.deepEqual(plain(lib._batchGetValues_('work1', ['CRM!A:AZ'])), [[]]);
  assert.equal(env.batchGets.length, 1);
  assert.equal(lib._batchUpdateValues_('work1',
    [{ range: 'CRM!A1', values: [['x']] }]), true);
  assert.equal(env.batchUpdates.length, 1);
  assert.equal(lib._batchUpdateValues_('work1', []), false);
});

test('_formatPhoneDisplay_ standard NA format, display only', () => {
  const { lib } = setup();
  assert.equal(lib._formatPhoneDisplay_('19132683427'),
    '(913) 268-3427');
  assert.equal(lib._formatPhoneDisplay_('9132683427'),
    '(913) 268-3427');
  assert.equal(lib._formatPhoneDisplay_('(913) 268-3427'),
    '(913) 268-3427');
  assert.equal(lib._formatPhoneDisplay_('555-0100'), '555-0100',
    'short numbers left readable');
  assert.equal(lib._formatPhoneDisplay_('+44 20 7946 0958'),
    '+44 20 7946 0958', 'non-NA left as arrived');
  assert.equal(lib._formatPhoneDisplay_(''), '');
  assert.equal(lib._formatPhoneDisplay_(null), '');
});
