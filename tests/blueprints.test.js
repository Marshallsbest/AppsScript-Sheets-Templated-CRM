'use strict';
/** Blueprints.js holds config data, no functions: these tests pin
 * the shape and invariants the library code relies on. */
const test = require('node:test');
const assert = require('node:assert/strict');
const { createEnv, loadLibrary, plain } = require('./helpers/harness');

const lib = loadLibrary(createEnv());

test('Blueprints: version strings are present', () => {
  assert.equal(typeof lib.MSCRM_NEXT_VERSION, 'string');
  assert.ok(lib.MSCRM_NEXT_VERSION.length > 0);
  assert.ok(String(lib.BLUEPRINT_VERSION).length > 0);
});

test('Blueprints: CRM_HEADERS are unique and identity-led', () => {
  const headers = plain(lib.CRM_HEADERS);
  assert.equal(headers.length, 28);
  assert.equal(new Set(headers).size, headers.length);
  assert.deepEqual(headers.slice(0, 4),
    ['Customer Number', 'Brand', 'Industry', 'Lead Source']);
  // Fields other modules address by name must exist.
  ['Customer Name', 'Company Name', 'Phone', 'Email', 'Status',
   'New Status', 'Follow-up', 'Follow-up date/time', 'Notes',
   'Notes 2', 'Notes 3', 'Last Contacted', 'Calendar Event ID',
   'Task ID', 'Intention'].forEach((h) =>
    assert.ok(headers.includes(h), 'missing header ' + h));
  headers.forEach((h) => assert.equal(h, h.trim()));
});

test('Blueprints: BLUEPRINTS tab inventories are consistent', () => {
  const bp = plain(lib.BLUEPRINTS);
  assert.deepEqual(bp.working.tabs,
    ['Getting Started', 'Welcome', 'Action Dashboard', 'CRM',
     'CRM Sync', 'Settings']);
  assert.equal(bp.working.brandPagePerBrand, true);
  assert.equal(new Set(bp.feeder.tabs).size, bp.feeder.tabs.length);
  assert.equal(new Set(bp.working.tabs).size, bp.working.tabs.length);
  // Every source tab is a feeder tab; Settings exists in both roles.
  bp.feeder.sourceTabs.forEach((tab) =>
    assert.ok(bp.feeder.tabs.includes(tab), tab));
  assert.ok(bp.feeder.tabs.includes('Settings'));
  assert.ok(bp.feeder.tabs.includes('Lead Compiler'));
  assert.ok(bp.feeder.tabs.includes('Already Added'));
  assert.ok(bp.feeder.tabs.includes('Field Map'));
  // Role separation: feeder never carries working-only tabs.
  ['Action Dashboard', 'CRM', 'CRM Sync'].forEach((tab) =>
    assert.ok(!bp.feeder.tabs.includes(tab), tab));
});

test('Blueprints: SEED_LISTS shape and seed consistency', () => {
  const lists = plain(lib.SEED_LISTS);
  Object.entries(lists).forEach(([name, values]) => {
    assert.ok(Array.isArray(values), name);
    const texts = values.filter((v) => v !== '');
    assert.equal(new Set(texts.map(String)).size, texts.length,
      name + ' has duplicates');
  });
  // Follow-up options and durations are parallel lists.
  assert.equal(lists['Follow-up options'].length,
    lists['Follow-up durations (hours)'].length);
  assert.equal(lists['Follow-up options'][0], '-- None --');
  assert.equal(lists['Follow-up durations (hours)'][0], 0);
  // Brands are settings, never seeded.
  assert.deepEqual(lists['Brands'], []);
  assert.ok(lists['Industries'].includes('Unassigned'));
  assert.ok(lists['Industries'].includes('Healthcare'));
  assert.ok(lists['Status options'].includes('Save to CRM'));
  assert.ok(lists['New Status options'].includes('Just Arrived'));
  // Checkbox fields named on the dashboard table seed.
  assert.ok(lists['Checkbox fields'].includes('Wants samples'));
});

test('Blueprints: template keys are 12 B2B + 3 retail, unique', () => {
  const b2b = plain(lib.TEMPLATE_KEYS_B2B);
  const retail = plain(lib.TEMPLATE_KEYS_RETAIL);
  const all = plain(lib.TEMPLATE_KEYS);
  assert.equal(b2b.length, 12);
  assert.equal(retail.length, 3);
  assert.equal(all.length, 15);
  assert.deepEqual(all, b2b.concat(retail));
  assert.equal(new Set(all).size, 15);
  retail.forEach((k) => assert.ok(k.startsWith('Retail - '), k));
  ['Introduction', 'Voicemail Left', 'Pricing', 'Follow-up 1',
   'Follow-up 2', 'Follow-up 3', 'Re-engagement'].forEach((k) =>
    assert.ok(all.includes(k), k));
});

test('Blueprints: working-hours and call-length defaults', () => {
  const hours = plain(lib.WORKING_HOURS_DEFAULTS);
  assert.deepEqual(hours.map((r) => r[0]),
    ['Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday',
     'Saturday', 'Sunday']);
  const mins = (s) => {
    const m = /^(\d{1,2}):(\d{2})$/.exec(s);
    return m ? Number(m[1]) * 60 + Number(m[2]) : null;
  };
  hours.slice(0, 5).forEach((r) => {
    const [start, lunchStart, lunchStop, end] = r.slice(1).map(mins);
    assert.ok(start < lunchStart && lunchStart < lunchStop &&
      lunchStop < end, r[0]);
  });
  hours.slice(5).forEach((r) =>
    assert.deepEqual(r.slice(1), ['', '', '', '']));
  const lengths = plain(lib.CALL_LENGTH_DEFAULTS);
  assert.equal(lengths.filter((r) => r[1] === true).length, 1,
    'exactly one call length is reserved by default');
  lengths.forEach((r) => assert.ok(mins(r[0]) > 0, r[0]));
});

test('Blueprints: SETTINGS_SEED keys unique, transfer flags sane', () => {
  const seed = plain(lib.SETTINGS_SEED);
  const keys = seed.map((r) => r[0]);
  assert.equal(new Set(keys).size, keys.length);
  seed.forEach((r) => {
    assert.equal(r.length, 3);
    assert.equal(typeof r[2], 'boolean', r[0]);
  });
  const byKey = Object.fromEntries(seed.map((r) => [r[0], r]));
  // Brand list and role never carry to the next rep.
  assert.deepEqual(byKey['USER_BRANDS'], ['USER_BRANDS', '', false]);
  assert.equal(byKey['SHEET_ROLE'][2], false);
  assert.equal(byKey['SETUP_COMPLETE'][1], 'FALSE');
  assert.equal(byKey['FEEDER_BRAND'][1], '');
  assert.equal(byKey['BLUEPRINT_VERSION'][1], lib.BLUEPRINT_VERSION);
  assert.ok(byKey['MENU_NAME'][1].length > 0);
});

test('Blueprints: DASHBOARD_HEADER_LOCATION table invariants', () => {
  const table = plain(lib.DASHBOARD_HEADER_LOCATION);
  assert.equal(table.length, 71);
  table.forEach((r) => {
    assert.equal(r.length, 3);
    assert.ok(r[0].length > 0);
    assert.ok(['UP', 'DOWN', 'LEFT', 'RIGHT']
      .includes(String(r[2]).toUpperCase()), r.join('|'));
  });
  const isA1 = (ref) => /^[A-Z]+\d+$/.test(ref);
  // Known anomalies, pinned so a table fix is a deliberate change:
  // two fields have no cell location at all.
  const noCell = table.filter((r) => !isA1(r[1])).map((r) => r[0]);
  assert.deepEqual(noCell.sort(), ['Comments', 'Purchase']);
  // Phone and Email each appear twice at the same cell.
  const cells = table.filter((r) => isA1(r[1])).map((r) => r[1]);
  const dupes = cells.filter((c, i) => cells.indexOf(c) !== i);
  assert.deepEqual([...new Set(dupes)].sort(), ['D1', 'E1']);
  // Mobile Number's header cell is Lead Source's value cell (G12):
  // the dashboard builder must skip it rather than corrupt the form.
  const leadSource = table.find((r) => r[0] === 'Lead Source');
  const mobile = table.find((r) => r[0] === 'Mobile Number');
  assert.equal(leadSource[1], 'G11');
  assert.equal(mobile[1], 'G12');
});
