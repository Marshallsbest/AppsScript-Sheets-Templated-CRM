'use strict';
/** Feeder.js — one or more tests per function (17 functions, plus
 * the inner count() helper exercised through feederStatus). */
const test = require('node:test');
const assert = require('node:assert/strict');
const { createEnv, loadLibrary, plain } = require('./helpers/harness');

function setup() {
  const env = createEnv();
  env.addSpreadsheet('feed1', 'brand 1 feeder');
  const lib = loadLibrary(env);
  return { env, lib, ss: env.spreadsheet('feed1') };
}
function feederSetup() {
  const ctx = setup();
  ctx.lib.runSetup('feed1', 'feeder', { feederBrand: 'Brand 1' });
  return ctx;
}
/** A Meta Leads row in prepared shape (Import?/Status + raw fields). */
function metaRow(ticked, fields) {
  const f = Object.assign({
    name: 'Ada Lovelace', company: 'Salon A', phone: '555-0100',
    email: 'ada@example.com', city: 'Fergus', state: 'ON',
    country: 'Canada', industry: 'Salons & Spas',
    website: '', address: '',
  }, fields || {});
  return [ticked, '', f.name, f.company, f.phone, f.email, f.city,
    f.state, f.country, f.industry, f.website, f.address];
}
function compilerRecords(env, lib, tab) {
  const grid = env.grid('feed1', tab || 'Lead Compiler');
  if (!grid.length) return [];
  const headers = grid[0];
  return grid.slice(1).map((row) => {
    const rec = {};
    headers.forEach((h, i) => { if (h) rec[h] = row[i]; });
    return rec;
  });
}

test('setupFeederTabs builds feeder tabs with CRM headers', () => {
  const { env, lib, ss } = setup();
  lib.setupFeederTabs(ss);
  plain(lib.BLUEPRINTS.feeder.tabs).forEach((tab) =>
    assert.ok(env.sheet('feed1', tab), tab));
  ['Lead Compiler', 'Already Added', 'Flagged Leads'].forEach((tab) => {
    assert.deepEqual(env.grid('feed1', tab)[0],
      plain(lib.CRM_HEADERS), tab);
  });
  // Source tabs carry starter headers behind Import?/Status.
  const meta = env.grid('feed1', 'Meta Leads')[0];
  assert.deepEqual(meta.slice(0, 4),
    ['Import?', 'Status', 'full_name', 'business_name']);
  // Field Map grid: sources across the top row, CRM fields
  // down column A.
  const fm = env.grid('feed1', 'Field Map');
  assert.equal(fm[0][0], 'CRM Field');
  assert.ok(fm[0].includes('Meta Leads'));
  assert.equal(fm[1][0], 'Customer Number');
  // Feeder Welcome: big merged title, gridlines off.
  const welcome = env.sheet('feed1', 'Welcome');
  assert.equal(env.cell('feed1', 'Welcome', 'A1'), 'brand 1 feeder');
  assert.deepEqual(welcome.merged, [[1, 1, 17, 10]]);
  assert.equal(welcome.metaAt(1, 1).fontSize, 95);
  assert.equal(welcome.metaAt(1, 1).hAlign, 'center');
  assert.equal(welcome.metaAt(1, 1).vAlign, 'middle');
  assert.equal(welcome.hiddenGridlines, true);
});

test('setupFeederTabs repairs a clobbered compiler header row', () => {
  const { env, lib, ss } = feederSetup();
  const compiler = env.sheet('feed1', 'Lead Compiler');
  compiler.getRange(1, 1).setValue('352523');
  compiler.getRange(1, 29).setValue('Extra Field');
  lib.setupFeederTabs(ss);
  assert.equal(env.cell('feed1', 'Lead Compiler', 'A1'),
    'Customer Number');
  assert.equal(env.cell('feed1', 'Lead Compiler', [1, 29]),
    'Extra Field', 'extras beyond the core set are preserved');
});

test('prepareSourceTabs inserts Import?/Status and defaults status', () => {
  const { env, lib, ss } = setup();
  env.seed('feed1', 'Meta Leads', [
    ['full_name', 'email'],
    ['Ada', 'ada@example.com'],
    ['Ben', 'ben@example.com'],
  ]);
  lib.prepareSourceTabs(ss);
  const grid = env.grid('feed1', 'Meta Leads');
  assert.deepEqual(grid[0], ['Import?', 'Status', 'full_name', 'email']);
  assert.equal(grid[1][1], 'Not imported');
  assert.equal(grid[1][2], 'Ada', 'raw data shifted, not lost');
  assert.equal(env.sheet('feed1', 'Meta Leads').metaAt(2, 1).checkboxes,
    true);
  // Re-running does not insert the columns again or reset status.
  env.write('feed1', 'Meta Leads', 2, 2, [['Imported']]);
  lib.prepareSourceTabs(ss);
  assert.equal(env.grid('feed1', 'Meta Leads')[0].length, 4);
  assert.equal(env.cell('feed1', 'Meta Leads', 'B2'), 'Imported');
});

test('prepareSourceTabs also prepares custom Field Map source tabs', () => {
  const { env, lib, ss } = feederSetup();
  env.seed('feed1', 'Partner Leads', [
    ['Company Name', 'Email'],
    ['Salon P', 'p@example.com'],
  ]);
  // Register the custom tab in the Field Map header row.
  const fm = env.sheet('feed1', 'Field Map');
  fm.getRange(1, fm.getLastColumn() + 1).setValue('Partner Leads');
  lib.prepareSourceTabs(ss);
  assert.deepEqual(env.grid('feed1', 'Partner Leads')[0],
    ['Import?', 'Status', 'Company Name', 'Email']);
  assert.equal(env.cell('feed1', 'Partner Leads', 'B2'), 'Not imported');
});

test('ensureFieldMapGrid seeds aliases and repairs an existing grid', () => {
  const { env, lib, ss } = setup();
  const fm = ss.insertSheet('Field Map');
  lib.ensureFieldMapGrid(fm);
  const map = lib._fieldMapFor_(ss, 'Meta Leads');
  assert.equal(map['full_name'], 'Customer Name');
  assert.equal(map['phone_number'], 'Phone');
  // Damage the grid: drop a CRM row's label and a source column.
  const grid = env.grid('feed1', 'Field Map');
  const emailRow = grid.findIndex((r) => r[0] === 'Email') + 1;
  fm.getRange(emailRow, 1).setValue('');
  fm.getRange(1, 5).setValue('Renamed Tab');
  lib.ensureFieldMapGrid(fm);
  const repaired = env.grid('feed1', 'Field Map');
  assert.ok(repaired.some((r) => r[0] === 'Email'),
    'missing CRM-field row re-added');
  assert.ok(repaired[0].includes('Trade Show Leads'),
    'missing source column re-added');
});

test('ensureFieldMapGrid migrates the old three-column layout', () => {
  const { env, lib, ss } = setup();
  env.seed('feed1', 'Field Map', [
    ['Source Tab', 'Source Field', 'CRM Field'],
    ['Meta Leads', 'lead_email', 'Email'],
    ['Meta Leads', 'lead_email', 'Email'],
    ['Partner Leads', 'biz', 'Company Name'],
    ['', 'ignored', 'Phone'],
  ]);
  lib.ensureFieldMapGrid(env.sheet('feed1', 'Field Map'));
  const grid = env.grid('feed1', 'Field Map');
  assert.equal(grid[0][0], 'CRM Field');
  assert.ok(grid[0].includes('Partner Leads'),
    'custom source tab carried into the grid');
  assert.equal(lib._fieldMapFor_(ss, 'Meta Leads')['lead_email'],
    'Email');
  assert.equal(lib._fieldMapFor_(ss, 'Partner Leads')['biz'],
    'Company Name');
});

test('_fieldMapFor_ expands aliases, lower-cases, handles gaps', () => {
  const { lib, ss } = feederSetup();
  const map = plain(lib._fieldMapFor_(ss, 'Canadian Leads'));
  assert.equal(map['full name'], 'Customer Name');
  assert.equal(map['company name'], 'Company Name');
  assert.equal(map['province'], 'Province/State');
  assert.deepEqual(plain(lib._fieldMapFor_(ss, 'No Such Tab')), {});
  const bare = setup();
  assert.deepEqual(plain(bare.lib._fieldMapFor_(bare.ss, 'Meta Leads')),
    {});
});

test('_brandPrefix_ derives the Customer Number prefix', () => {
  const { lib } = setup();
  assert.equal(lib._brandPrefix_('Brand 1'), 'BRAN');
  assert.equal(lib._brandPrefix_('Brand 2'), 'BRAN');
  assert.equal(lib._brandPrefix_('ab'), 'AB');
  assert.equal(lib._brandPrefix_('A B C D E'), 'ABCD');
  assert.equal(lib._brandPrefix_('123'), 'LEAD');
  assert.equal(lib._brandPrefix_(''), 'LEAD');
});

test('_nextCustomerNumber_ scans compiler and Already Added', () => {
  const { env, lib, ss } = feederSetup();
  assert.deepEqual(plain(lib._nextCustomerNumber_(ss, 'Brand 1')),
    { prefix: 'BRAN', next: 1001 });
  env.write('feed1', 'Already Added', 2, 1,
    [['BRAN-1005'], ['BRAN-1003'], ['no-number']]);
  env.write('feed1', 'Lead Compiler', 2, 1, [['BRAN-1010']]);
  assert.deepEqual(plain(lib._nextCustomerNumber_(ss, 'Brand 1')),
    { prefix: 'BRAN', next: 1011 });
});

test('_leadIdentity_ prefers email, then phone, then name', () => {
  const { lib } = setup();
  assert.equal(lib._leadIdentity_({
    Email: ' Ada@Example.com ', Phone: '555', 'Company Name': 'Salon A',
  }), 'e:ada@example.com');
  assert.equal(lib._leadIdentity_({
    Email: '', Phone: '(555) 010-0', 'Company Name': 'Salon A',
  }), 'p:5550100');
  assert.equal(lib._leadIdentity_({
    Email: '', Phone: '', 'Company Name': ' Salon A ',
    'Customer Name': 'Ada',
  }), 'n:salon a');
  assert.equal(lib._leadIdentity_({ 'Customer Name': 'Ada' }), 'n:ada');
});

test('_existingIdentities_ covers compiler, Already Added, Flagged', () => {
  const { env, lib, ss } = feederSetup();
  const row = (num, email) => {
    const r = Array(28).fill('');
    r[0] = num; r[8] = email;
    return r;
  };
  env.write('feed1', 'Lead Compiler', 2, 1, [row('BRAN-1001', 'a@example.com')]);
  env.write('feed1', 'Already Added', 2, 1, [row('BRAN-1002', 'b@example.com')]);
  env.write('feed1', 'Flagged Leads', 2, 1, [row('BRAN-1003', 'c@example.com')]);
  const seen = plain(lib._existingIdentities_(ss));
  assert.equal(seen['e:a@example.com'], true);
  assert.equal(seen['e:b@example.com'], true);
  assert.equal(seen['e:c@example.com'], true);
  assert.equal(seen['c:bran-1002'], true);
});

test('compileLeads stamps brand, source, industry and numbering', () => {
  const { env, lib } = feederSetup();
  env.write('feed1', 'Meta Leads', 2, 1, [
    metaRow(true),
    metaRow(true, {
      name: 'Ben', company: 'Barber B', email: 'ben@example.com',
      industry: '',
    }),
  ]);
  const res = plain(lib.compileLeads('feed1'));
  assert.deepEqual(res, {
    ok: true, brand: 'Brand 1', compiled: 2, flagged: 0,
    skippedDuplicates: 0, newFields: [],
  });
  const records = compilerRecords(env, lib);
  assert.equal(records[0]['Customer Number'], 'BRAN-1001');
  assert.equal(records[1]['Customer Number'], 'BRAN-1002');
  assert.equal(records[0]['Brand'], 'Brand 1');
  assert.equal(records[0]['Lead Source'], 'Meta Leads');
  assert.equal(records[0]['Customer Name'], 'Ada Lovelace');
  assert.equal(records[0]['Province/State'], 'ON');
  assert.equal(records[1]['Industry'], 'Unassigned');
  assert.equal(env.cell('feed1', 'Meta Leads', 'B2'), 'Imported');
  assert.equal(env.cell('feed1', 'Meta Leads', 'B3'), 'Imported');
});

test('compileLeads only compiles ticked rows', () => {
  const { env, lib } = feederSetup();
  env.write('feed1', 'Meta Leads', 2, 1, [
    metaRow(false),
    metaRow(true, { email: 'ben@example.com', company: 'Barber B' }),
  ]);
  const res = plain(lib.compileLeads('feed1'));
  assert.equal(res.compiled, 1);
  assert.equal(env.cell('feed1', 'Meta Leads', 'B2'), 'Not imported');
  assert.equal(env.cell('feed1', 'Meta Leads', 'B3'), 'Imported');
});

test('compileLeads skips duplicates incl. Already Added (never resurrects)', () => {
  const { env, lib } = feederSetup();
  const taken = Array(28).fill('');
  taken[0] = 'BRAN-1007'; taken[1] = 'Brand 1';
  taken[8] = 'ada@example.com';
  env.write('feed1', 'Already Added', 2, 1, [taken]);
  env.write('feed1', 'Meta Leads', 2, 1, [
    metaRow(true), // duplicate of the taken lead
    metaRow(true, { email: 'ben@example.com', company: 'Barber B' }),
    metaRow(true, { email: 'BEN@example.com', company: 'Barber B2' }),
  ]);
  const res = plain(lib.compileLeads('feed1'));
  assert.equal(res.compiled, 1);
  assert.equal(res.skippedDuplicates, 2);
  assert.equal(env.cell('feed1', 'Meta Leads', 'B2'), 'Duplicate');
  assert.equal(env.cell('feed1', 'Meta Leads', 'B4'), 'Duplicate');
  const records = compilerRecords(env, lib);
  assert.equal(records.length, 1);
  assert.equal(records[0]['Email'], 'ben@example.com');
  // Numbering continues past the taken lead's number.
  assert.equal(records[0]['Customer Number'], 'BRAN-1008');
});

test('compileLeads flags excluded industries instead of compiling', () => {
  const { env, lib } = feederSetup();
  env.write('feed1', 'Settings', 2, 34, [['Brand 1', 'Healthcare']]);
  env.write('feed1', 'Meta Leads', 2, 1, [
    metaRow(true, { industry: 'Healthcare', email: 'h@example.com' }),
    metaRow(true, { email: 's@example.com', company: 'Salon S' }),
  ]);
  const res = plain(lib.compileLeads('feed1'));
  assert.equal(res.compiled, 1);
  assert.equal(res.flagged, 1);
  assert.equal(env.cell('feed1', 'Meta Leads', 'B2'), 'Flagged');
  const flagged = compilerRecords(env, lib, 'Flagged Leads');
  assert.equal(flagged.length, 1);
  assert.equal(flagged[0]['Industry'], 'Healthcare');
  assert.equal(flagged[0]['Brand'], 'Brand 1');
  assert.ok(flagged[0]['Customer Number']);
  // Re-compiling does not re-flag the same lead as new.
  const again = plain(lib.compileLeads('feed1'));
  assert.equal(again.flagged, 0);
  assert.equal(again.skippedDuplicates, 2);
});

test('compileLeads turns unmapped headers into new CRM fields', () => {
  const { env, lib } = feederSetup();
  const meta = env.sheet('feed1', 'Meta Leads');
  meta.getRange(1, 13).setValue('loyalty_tier');
  const row = metaRow(true).concat(['gold']);
  env.write('feed1', 'Meta Leads', 2, 1, [row]);
  const res = plain(lib.compileLeads('feed1'));
  assert.deepEqual(res.newFields, ['loyalty_tier']);
  const records = compilerRecords(env, lib);
  assert.equal(records[0]['loyalty_tier'], 'gold');
  // The field exists on all three standardized tabs and the Field Map.
  ['Lead Compiler', 'Already Added', 'Flagged Leads'].forEach((tab) =>
    assert.ok(env.grid('feed1', tab)[0].includes('loyalty_tier'), tab));
  assert.ok(env.grid('feed1', 'Field Map')
    .some((r) => r[0] === 'loyalty_tier'));
});

test('compileLeads skips ticked rows with no contact identity', () => {
  const { env, lib } = feederSetup();
  env.write('feed1', 'Meta Leads', 2, 1, [
    metaRow(true, {
      name: '', company: '', phone: '', email: '', city: 'Fergus',
    }),
  ]);
  const res = plain(lib.compileLeads('feed1'));
  assert.equal(res.compiled, 0);
  assert.equal(env.cell('feed1', 'Meta Leads', 'B2'),
    'Skipped (no contact)');
});

test('compileLeads requires FEEDER_BRAND', () => {
  const { lib, ss } = setup();
  lib.setupFeederTabs(ss);
  assert.deepEqual(plain(lib.compileLeads('feed1')), {
    ok: false, message: 'Set FEEDER_BRAND in Settings first.',
  });
});

test('takeLeadFromCompiler moves the lead to Already Added', () => {
  const { env, lib } = feederSetup();
  env.write('feed1', 'Meta Leads', 2, 1, [
    metaRow(true),
    metaRow(true, { email: 'ben@example.com', company: 'Barber B' }),
  ]);
  lib.compileLeads('feed1');
  const moved = plain(lib.takeLeadFromCompiler('feed1', 'bran-1001'));
  assert.equal(moved[0], 'BRAN-1001');
  assert.equal(moved[8], 'ada@example.com');
  const remaining = compilerRecords(env, lib);
  assert.equal(remaining.length, 1);
  assert.equal(remaining[0]['Customer Number'], 'BRAN-1002');
  const added = compilerRecords(env, lib, 'Already Added');
  assert.equal(added.length, 1);
  assert.equal(added[0]['Customer Number'], 'BRAN-1001');
  // Taking again / unknown numbers give null.
  assert.equal(lib.takeLeadFromCompiler('feed1', 'BRAN-1001'), null);
  assert.equal(lib.takeLeadFromCompiler('feed1', 'BRAN-9999'), null);
});

test('takeLeadFromCompiler with no compiler tab gives null', () => {
  const { env, lib } = setup();
  assert.equal(lib.takeLeadFromCompiler('feed1', 'BRAN-1001'), null);
  assert.ok(env.sheet('feed1', 'Already Added'),
    'Already Added is ensured either way');
});

test('feederStatus counts compiler / Already Added / Flagged', () => {
  const { env, lib } = feederSetup();
  assert.deepEqual(plain(lib.feederStatus('feed1')), {
    brand: 'Brand 1', compiler: 0, alreadyAdded: 0, flagged: 0,
  });
  env.write('feed1', 'Meta Leads', 2, 1, [
    metaRow(true),
    metaRow(true, { email: 'ben@example.com', company: 'Barber B' }),
  ]);
  lib.compileLeads('feed1');
  lib.takeLeadFromCompiler('feed1', 'BRAN-1001');
  assert.deepEqual(plain(lib.feederStatus('feed1')), {
    brand: 'Brand 1', compiler: 1, alreadyAdded: 1, flagged: 0,
  });
});

test('_suggestCrmField_ matches exact headers then aliases', () => {
  const { lib } = setup();
  assert.equal(lib._suggestCrmField_('Phone'), 'Phone');
  assert.equal(lib._suggestCrmField_('phone'), 'Phone');
  assert.equal(lib._suggestCrmField_('phone_number'), 'Phone');
  assert.equal(lib._suggestCrmField_('business_name'), 'Company Name');
  assert.equal(lib._suggestCrmField_('mystery_column'), '');
});

test('getHeaderMappingState reports mapping and suggestions per tab', () => {
  const { env, lib } = feederSetup();
  env.sheet('feed1', 'Meta Leads').getRange(1, 13)
    .setValue('mystery_column');
  const state = plain(lib.getHeaderMappingState('feed1'));
  assert.deepEqual(state.crmFields, plain(lib.CRM_HEADERS));
  const meta = state.tabs.find((t) => t.tab === 'Meta Leads');
  const byName = Object.fromEntries(
    meta.headers.map((h) => [h.name, h]));
  assert.equal(byName['full_name'].mappedTo, 'Customer Name');
  assert.equal(byName['full_name'].suggestion, 'Customer Name');
  assert.equal(byName['mystery_column'].mappedTo, '');
  assert.equal(byName['mystery_column'].suggestion, '');
  assert.ok(!byName['Import?'] && !byName['Status'],
    'Import?/Status are not mapping candidates');
});

test('getHeaderMappingState stays light (no feeder preparation)', () => {
  // Regression (Luke, Dec 22): reading headers ran full feeder
  // preparation and took 18–26 s live, so the dialogue looked
  // stuck. It must not re-insert checkboxes/status or rebuild
  // the Welcome screen — setup/Prepare/Compile own that work.
  const { env, lib } = feederSetup();
  const meta = env.sheet('feed1', 'Meta Leads');
  delete meta.metaAt(2, 1).checkboxes;
  const welcome = env.sheet('feed1', 'Welcome');
  welcome.metaAt(1, 1).fontFamily = 'Marker';
  const state = plain(lib.getHeaderMappingState('feed1'));
  assert.ok(state.tabs.some((t) => t.tab === 'Meta Leads'));
  assert.equal(meta.metaAt(2, 1).checkboxes, undefined,
    'checkboxes are not re-inserted by a header read');
  assert.equal(welcome.metaAt(1, 1).fontFamily, 'Marker',
    'Welcome is not rebuilt by a header read');
});

test('saveHeaderMappings moves a source field between CRM rows', () => {
  const { lib, ss } = feederSetup();
  const res = plain(lib.saveHeaderMappings('feed1', [
    { tab: 'Meta Leads', sourceField: 'email', crmField: 'Notes' },
  ]));
  assert.deepEqual(res, { ok: true, saved: 1 });
  const map = lib._fieldMapFor_(ss, 'Meta Leads');
  assert.equal(map['email'], 'Notes');
  // Other tabs keep their own mapping of the same header name.
  assert.equal(lib._fieldMapFor_(ss, 'Canadian Leads')['email'],
    'Email');
});

test('saveHeaderMappings creates fields/tabs and unmaps on blank', () => {
  const { env, lib, ss } = feederSetup();
  lib.saveHeaderMappings('feed1', [
    { tab: 'Partner Leads', sourceField: 'biz', crmField: 'Company Name' },
    { tab: 'Meta Leads', sourceField: 'loyalty', crmField: 'Loyalty Tier' },
    { tab: 'Meta Leads', sourceField: 'website', crmField: '' },
    { tab: '', sourceField: 'x', crmField: 'Phone' },
  ]);
  assert.equal(lib._fieldMapFor_(ss, 'Partner Leads')['biz'],
    'Company Name');
  assert.equal(lib._fieldMapFor_(ss, 'Meta Leads')['loyalty'],
    'Loyalty Tier');
  assert.equal(lib._fieldMapFor_(ss, 'Meta Leads')['website'],
    undefined);
  assert.ok(env.grid('feed1', 'Field Map')[0].includes('Partner Leads'));
  assert.ok(env.grid('feed1', 'Field Map')
    .some((r) => r[0] === 'Loyalty Tier'));
  // Saving the same mapping twice does not duplicate the alias.
  lib.saveHeaderMappings('feed1', [
    { tab: 'Meta Leads', sourceField: 'loyalty', crmField: 'Loyalty Tier' },
  ]);
  const row = env.grid('feed1', 'Field Map')
    .find((r) => r[0] === 'Loyalty Tier');
  assert.equal(row.filter((c) => c === 'loyalty').length, 1);
  assert.deepEqual(plain(lib.saveHeaderMappings('feed1', [])),
    { ok: true, saved: 0 });
});


test('ensureFieldMapGrid transposes the v40 layout back in place', () => {
  const { env, lib, ss } = setup();
  // Brief v39/v40 layout: Source Sheet in A1, CRM fields across
  // the top, source sheets down column A. Luke reverted this
  // Dec 22: sources across the top, CRM fields down column A.
  env.seed('feed1', 'Field Map', [
    ['Source Sheet', 'Customer Name', 'Email', 'Loyalty Tier'],
    ['Meta Leads', 'full_name, Full Name', 'email, email_1, Email',
      'loyalty'],
    ['Partner Leads', 'contact', '', 'tier'],
    ['Quiet Leads', '', '', ''],
  ]);
  lib.ensureFieldMapGrid(env.sheet('feed1', 'Field Map'));
  const grid = env.grid('feed1', 'Field Map');
  assert.equal(grid[0][0], 'CRM Field');
  assert.equal(grid[1][0], 'Customer Number',
    'CRM fields down column A');
  assert.ok(grid[0].includes('Partner Leads'),
    'custom source column preserved');
  assert.ok(grid[0].includes('Quiet Leads'),
    'source with no aliases yet preserved');
  assert.ok(grid[0].includes('Trade Show Leads'),
    'missing standard sources added as columns');
  assert.ok(grid.some((r) => r[0] === 'Loyalty Tier'),
    'custom CRM field row preserved');
  const map = lib._fieldMapFor_(ss, 'Meta Leads');
  assert.equal(map['full_name'], 'Customer Name');
  assert.equal(map['email_1'], 'Email');
  assert.equal(map['loyalty'], 'Loyalty Tier');
  assert.equal(lib._fieldMapFor_(ss, 'Partner Leads')['contact'],
    'Customer Name');
  assert.equal(lib._fieldMapFor_(ss, 'Partner Leads')['tier'],
    'Loyalty Tier');
  // Carried blanks stay blank: no starter aliases resurrected
  // for a source that supplied none.
  assert.deepEqual(plain(lib._fieldMapFor_(ss, 'Quiet Leads')), {});
  // Idempotent: a second pass changes nothing.
  const before = JSON.stringify(env.grid('feed1', 'Field Map'));
  lib.ensureFieldMapGrid(env.sheet('feed1', 'Field Map'));
  assert.equal(JSON.stringify(env.grid('feed1', 'Field Map')), before);
});

test('ensureFeederWelcome_ seeds and migrates the big title screen', () => {
  const { env, lib, ss } = feederSetup();
  // Brand known: title names the brand's leads.
  lib.ensureFeederWelcome_(ss);
  assert.equal(env.cell('feed1', 'Welcome', 'A1'), 'brand 1 leads');
  const welcome = env.sheet('feed1', 'Welcome');
  assert.equal(welcome.hiddenGridlines, true);
  assert.equal(welcome.metaAt(1, 1).fontSize, 95);
  // Already-correct title screen is left alone, not rebuilt
  // (Luke, Dec 22 — rebuild cost on every preparation).
  welcome.metaAt(1, 1).fontFamily = 'Marker';
  lib.ensureFeederWelcome_(ss);
  assert.equal(welcome.metaAt(1, 1).fontFamily, 'Marker',
    'correct title screen is not cleared/rebuilt');
  // Existing feeder still holding the seeded overview migrates.
  env.seed('feed1', 'Welcome', [
    ['Welcome'], ['HOW THIS SYSTEM WORKS'], ['overview text'],
  ]);
  welcome.merged = [];
  welcome.meta.clear();
  lib.ensureFeederWelcome_(ss);
  assert.equal(env.cell('feed1', 'Welcome', 'A1'), 'brand 1 leads');
  assert.deepEqual(welcome.merged, [[1, 1, 17, 10]]);
  // Owner content is preserved, gridlines still off.
  env.seed('feed1', 'Welcome', [
    ['My notes'], ['call the salon'], ['do not lose this'],
  ]);
  welcome.merged = [];
  welcome.meta.clear();
  welcome.maxRows = 1000;
  welcome.maxColumns = 26;
  welcome.hiddenGridlines = false;
  lib.ensureFeederWelcome_(ss);
  assert.equal(env.cell('feed1', 'Welcome', 'A1'), 'My notes');
  assert.equal(env.cell('feed1', 'Welcome', 'A3'), 'do not lose this');
  assert.equal(welcome.hiddenGridlines, true);
  assert.ok(welcome.getMaxRows() > 17,
    'owner-content Welcome is never trimmed');
});

test('prepareFeeder hides working tabs and clears dashboard table', () => {
  const { env, lib, ss } = feederSetup();
  ['Action Dashboard', 'CRM', 'CRM Sync'].forEach((tab) =>
    ss.insertSheet(tab));
  // Simulate a dashboard table wrongly seeded into feeder Settings.
  env.write('feed1', 'Settings', 1, 30,
    [['Dashboard Headers', 'Location', 'Field Position']]);
  env.write('feed1', 'Settings', 2, 30, [['Full name', 'B1', 'Down']]);
  assert.deepEqual(plain(lib.prepareFeeder('feed1')), { ok: true });
  ['Action Dashboard', 'CRM', 'CRM Sync'].forEach((tab) =>
    assert.equal(env.sheet('feed1', tab).isSheetHidden(), true, tab));
  assert.equal(env.cell('feed1', 'Settings', [1, 30]), '');
  assert.equal(env.cell('feed1', 'Settings', [2, 30]), '');
  assert.ok(env.sheet('feed1', 'Lead Compiler'));
});

test('addSourceSheet creates/adopts a recognised lead sheet', () => {
  // Luke, Dec 22: feeder menu option to add a sheet that is
  // recognised as a lead sheet (Field Map column + Import?/
  // Status), so Map source headers and Compile include it.
  const { env, lib, ss } = feederSetup();
  const res = plain(lib.addSourceSheet('feed1', 'Website Leads'));
  assert.deepEqual(res,
    { ok: true, name: 'Website Leads', created: true });
  assert.ok(env.sheet('feed1', 'Website Leads'));
  assert.ok(env.grid('feed1', 'Field Map')[0]
    .includes('Website Leads'), 'Field Map column added');
  assert.equal(env.cell('feed1', 'Website Leads', 'A1'), 'Import?');
  assert.equal(env.cell('feed1', 'Website Leads', 'B1'), 'Status');
  assert.equal(env.sheet('feed1', 'Website Leads')
    .metaAt(2, 1).checkboxes, true);
  // Paste leads from column C, tick, map, compile: recognised.
  env.write('feed1', 'Website Leads', 1, 3,
    [['full_name', 'email']]);
  env.write('feed1', 'Website Leads', 2, 3,
    [['Ada Lovelace', 'ada@example.com']]);
  env.sheet('feed1', 'Website Leads').getRange(2, 1)
    .setValue(true);
  lib.saveHeaderMappings('feed1', [
    { tab: 'Website Leads', sourceField: 'full_name',
      crmField: 'Customer Name' },
    { tab: 'Website Leads', sourceField: 'email',
      crmField: 'Email' },
  ]);
  const compiled = plain(lib.compileLeads('feed1'));
  assert.equal(compiled.compiled, 1);
  const compiler = env.grid('feed1', 'Lead Compiler');
  const sourceCol = compiler[0].indexOf('Lead Source');
  assert.equal(compiler[1][sourceCol], 'Website Leads');
  // Already recognised: reported, nothing changed.
  const again = plain(lib.addSourceSheet('feed1', 'Website Leads'));
  assert.equal(again.ok, false);
  assert.ok(again.message.includes('already a lead sheet'));
  // Existing unrecognised sheet is adopted, data kept.
  ss.insertSheet('Partner Leads');
  env.write('feed1', 'Partner Leads', 1, 1, [['biz', 'mail']]);
  env.write('feed1', 'Partner Leads', 2, 1,
    [['Salon A', 'a@example.com']]);
  const adopted = plain(lib.addSourceSheet('feed1', 'Partner Leads'));
  assert.deepEqual(adopted,
    { ok: true, name: 'Partner Leads', created: false });
  assert.equal(env.cell('feed1', 'Partner Leads', 'A1'), 'Import?');
  assert.equal(env.cell('feed1', 'Partner Leads', 'C1'), 'biz',
    'existing headers shifted beside Import?/Status, not lost');
  assert.ok(env.grid('feed1', 'Field Map')[0]
    .includes('Partner Leads'));
  // System sheets and bad names are refused.
  assert.equal(lib.addSourceSheet('feed1', 'Lead Compiler').ok,
    false);
  assert.equal(lib.addSourceSheet('feed1', 'Settings').ok, false);
  assert.equal(lib.addSourceSheet('feed1', '  ').ok, false);
  assert.equal(lib.addSourceSheet('feed1', 'Bad/Name').ok, false);
});

test('v101 mapping save is batched; one black spinner only', () => {
  const { lib } = feederSetup();
  // Many mappings across sheets/fields in one save still land.
  const mappings = [];
  for (let i = 0; i < 30; i++) {
    mappings.push({ tab: 'Samples Sent', sourceField: 'h' + i,
      crmField: 'Field ' + i });
  }
  mappings.push({ tab: 'Meta Leads', sourceField: 'email',
    crmField: 'Notes' });
  const res = plain(lib.saveHeaderMappings('feed1', mappings));
  assert.deepEqual(res, { ok: true, saved: 31 });
  const fs = require('fs');
  const path = require('path');
  const feeder = fs.readFileSync(
    path.join(__dirname, '..', 'next/library/Feeder.js'), 'utf8');
  const save = feeder.slice(
    feeder.indexOf('function saveHeaderMappings'),
    feeder.indexOf('function prepareFeeder'));
  assert.ok(!save.includes('_rows_(fm)') &&
    !save.includes('.setValue('),
    'save never re-reads the grid or writes cell by cell');
  assert.ok(save.includes('one write per changed') ||
    save.includes('changed column'),
    'batched column writes documented');
  for (const dir of ['next/template', 'next/feeder-brand-1']) {
    const html = fs.readFileSync(
      path.join(__dirname, '..', dir, 'MapHeadersDialogue.html'),
      'utf8');
    assert.ok(!html.includes('btn-spin'),
      dir + ' no green button spinner');
    assert.ok(html.includes('mscrm-busy-pill') &&
      html.includes('_busyBtn.textContent=t'),
      dir + ' black pill is the only spinner');
    assert.ok(html.includes("_busyLabel='Compiling"),
      dir + ' compile phase labelled, not Saving');
  }
});
