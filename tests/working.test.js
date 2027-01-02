'use strict';
/** Working.js — one or more tests per function (73 functions). */
const test = require('node:test');
const assert = require('node:assert/strict');
const { createEnv, loadLibrary, plain } = require('./helpers/harness');

function setup(opts) {
  const env = createEnv(opts);
  env.addSpreadsheet('work1', 'Working Sheet');
  const lib = loadLibrary(env);
  return { env, lib, ss: env.spreadsheet('work1') };
}
function workingSetup(opts, brands) {
  const ctx = setup(opts);
  ctx.lib.runSetup('work1', 'working',
    { brands: brands || ['Brand 1', 'Brand 2'] });
  return ctx;
}
/** CRM-shaped row from a record, in CRM_HEADERS order. */
function crmRow(lib, rec) {
  return plain(lib.CRM_HEADERS).map((h) => rec[h] || '');
}

test('setupWorkingTabs builds tabs, CRM headers, form, brand pages', () => {
  const { env, lib, ss } = setup();
  lib.ensureSettings(ss);
  lib.setSetting('work1', 'SHEET_ROLE', 'working');
  lib.setBrands('work1', ['Brand 1']);
  lib.setupWorkingTabs(ss);
  ['Action Dashboard', 'CRM', 'CRM Sync', 'Settings', 'Brand 1']
    .forEach((tab) => assert.ok(env.sheet('work1', tab), tab));
  assert.deepEqual(env.grid('work1', 'CRM')[0], plain(lib.CRM_HEADERS));
  assert.deepEqual(env.grid('work1', 'CRM Sync')[0],
    plain(lib.CRM_HEADERS));
  const dash = env.sheet('work1', 'Action Dashboard');
  assert.equal(lib._queueHeaderRow_(dash), 40);
  assert.equal(env.cell('work1', 'Action Dashboard', 'A39'),
    'Call queue');
  // Re-running keeps the built form (queue header already present).
  lib.setupWorkingTabs(ss);
  assert.equal(lib._queueHeaderRow_(dash), 40);
});

test('ensureBrandPage writes Use/Status, checkboxes, status formulas', () => {
  const { env, lib, ss } = workingSetup();
  const page = env.sheet('work1', 'Brand 1');
  assert.equal(env.cell('work1', 'Brand 1', 'A1'), 'Use');
  assert.equal(env.cell('work1', 'Brand 1', 'B1'), 'Status');
  assert.equal(env.cell('work1', 'Brand 1', 'A2'), false);
  const formula = page.getRange('B2').getFormula();
  assert.ok(formula.includes('MATCH(C2,CRM!'), formula);
  assert.ok(formula.includes('"saved"'), formula);
  assert.ok(formula.includes('"in dashboard"'), formula);
  assert.equal(page.frozenRows, 1);
  assert.equal(page.columnWidths[1], 50);
  // Written once: a changed B2 formula survives a re-run.
  page.getRange('B2').setFormula('=CUSTOM()');
  lib.ensureBrandPage(ss, 'Brand 1');
  assert.equal(page.getRange('B2').getFormula(), '=CUSTOM()');
});

test('ensureBrandPage writes the import formula when a feeder is saved', () => {
  const { env, lib, ss } = workingSetup();
  lib.setFeederUrl('work1', 'Brand 1',
    'https://docs.google.com/spreadsheets/d/feed1');
  lib.ensureBrandPage(ss, 'Brand 1');
  assert.equal(env.sheet('work1', 'Brand 1').getRange('C1').getFormula(),
    '=IMPORTRANGE("https://docs.google.com/spreadsheets/d/feed1",' +
    '"Lead Compiler!A1:AZ1000")');
});

test('writeImportFormula writes the exact IMPORTRANGE into C1', () => {
  const { env, lib, ss } = setup();
  const page = ss.insertSheet('Brand 3');
  lib.writeImportFormula(page, 'https://example.com/feed3');
  assert.equal(page.getRange('C1').getFormula(),
    '=IMPORTRANGE("https://example.com/feed3",' +
    '"Lead Compiler!A1:AZ1000")');
  assert.equal(env.cell('work1', 'Brand 3', 'C1'), '',
    'formula cells have no calculated value off-sheet');
});

test('connectFeeder validates, registers brand, page, URL, templates', () => {
  const { env, lib } = workingSetup(null, ['Brand 1']);
  assert.deepEqual(plain(lib.connectFeeder('work1', 'Brand 2', 'junk')),
    { ok: false, message: 'That does not look like a spreadsheet address.' });
  const feederId = 'feederSpreadsheetId123456';
  const res = plain(lib.connectFeeder('work1', 'Brand 2',
    'https://docs.google.com/spreadsheets/d/' + feederId + '/edit'));
  assert.equal(res.ok, true);
  assert.equal(res.brand, 'Brand 2');
  assert.equal(res.url,
    'https://docs.google.com/spreadsheets/d/' + feederId);
  assert.ok(res.note.includes('Allow access'));
  assert.deepEqual(plain(lib.getBrands('work1')), ['Brand 1', 'Brand 2']);
  assert.equal(lib.getFeederUrl('work1', 'Brand 2'), res.url);
  assert.ok(env.sheet('work1', 'Brand 2'));
  assert.ok(env.sheet('work1', 'Brand 2').getRange('C1').getFormula()
    .includes(feederId));
  assert.ok(lib.templateRowFor('work1', 'Brand 2', 'Introduction'));
});

test('regenerateBrandPages rebuilds every brand page and templates', () => {
  const { env, lib } = workingSetup();
  env.sheet('work1', 'Brand 1').getRange('A1').setValue('Clobbered');
  const res = plain(lib.regenerateBrandPages('work1'));
  assert.deepEqual(res, { ok: true, brands: ['Brand 1', 'Brand 2'] });
  assert.equal(env.cell('work1', 'Brand 1', 'A1'), 'Use');
  assert.ok(lib.templateRowFor('work1', 'Brand 2', 'Pricing'));
});

test('seedTemplateLinks seeds 15 per brand, preserves links, compacts', () => {
  const { env, lib, ss } = setup();
  lib.ensureSettings(ss);
  lib.setBrands('work1', ['Brand 1', 'Brand 2']);
  assert.equal(lib.seedTemplateLinks(ss), 30);
  // Idempotent.
  assert.equal(lib.seedTemplateLinks(ss), 30);
  // An owner link and an extra owner row survive; duplicates collapse.
  const settings = env.sheet('work1', 'Settings');
  settings.getRange(2, 25).setValue('https://example.com/intro');
  env.write('work1', 'Settings', 40, 23, [
    ['Brand 1', 'Introduction', 'https://example.com/dupe', 'Dupe'],
    ['Brand 1', 'Owner Extra', 'https://example.com/extra', 'Extra'],
  ]);
  assert.equal(lib.seedTemplateLinks(ss), 31);
  assert.equal(lib.templateRowFor('work1', 'Brand 1', 'Introduction').link,
    'https://example.com/intro');
  assert.equal(lib.templateRowFor('work1', 'Brand 1', 'Owner Extra').link,
    'https://example.com/extra');
  // Compacted: rows 2..32 filled, nothing left at row 40.
  assert.equal(env.cell('work1', 'Settings', [40, 23]), '');
  assert.ok(env.cell('work1', 'Settings', [32, 23]));
});

test('subjectForKey gives per-key defaults with a fallback', () => {
  const { lib } = setup();
  assert.equal(lib.subjectForKey('Brand 1', 'Introduction'),
    'An introduction — Brand 1 for [SALON_NAME]');
  assert.equal(lib.subjectForKey('Brand 1', 'Pricing'),
    'Brand 1 pricing for [SALON_NAME]');
  assert.equal(lib.subjectForKey('Brand 2', 'Product 1'),
    'Product 1 — Brand 2 for [SALON_NAME]');
});

test('handleBrandPageEdit queues the lead and moves it in the feeder', () => {
  const { env, lib } = workingSetup(null, ['Brand 1']);
  env.addSpreadsheet('feed1', 'Brand 1 Feeder');
  lib.runSetup('feed1', 'feeder', { feederBrand: 'Brand 1' });
  const lead = {
    'Customer Number': 'BRAN-1001', Brand: 'Brand 1',
    Industry: 'Salons & Spas', 'Lead Source': 'Meta Leads',
    'Customer Name': 'Ada', 'Company Name': 'Salon A',
    Phone: '555-0100', Email: 'ada@example.com',
  };
  env.write('feed1', 'Lead Compiler', 2, 1, [crmRow(lib, lead)]);
  lib.setFeederUrl('work1', 'Brand 1',
    'https://docs.google.com/spreadsheets/d/feed1');
  // Brand page: import spill headers at C1, lead at row 2.
  env.write('work1', 'Brand 1', 1, 3, [plain(lib.CRM_HEADERS)]);
  env.write('work1', 'Brand 1', 2, 3, [crmRow(lib, lead)]);
  env.sheet('work1', 'Brand 1').getRange(3, 1).setValue(true);

  const res = plain(lib.handleBrandPageEdit(
    'work1', 'Brand 1', 2, 1, true));
  assert.deepEqual(res, {
    ok: true, customerNumber: 'BRAN-1001', movedToAlreadyAdded: true,
  });
  // Queued below the form (queue header row 40, first record row 41).
  assert.equal(env.cell('work1', 'Action Dashboard', 'A41'), 'BRAN-1001');
  assert.equal(env.cell('work1', 'Action Dashboard', 'C41'), 'Salon A',
    'A:G summary: Company Name in column C');
  assert.equal(env.cell('work1', 'Action Dashboard', 'F41'),
    'ada@example.com', 'A:G summary: Email in column F');
  // One click loads the form viewport too (Luke, Dec 22).
  assert.equal(env.cell('work1', 'Action Dashboard', 'C2'),
    'Salon A', 'Company Name C1 -> value C2 loaded');
  assert.equal(env.cell('work1', 'Action Dashboard', 'D2'),
    '5550100', 'Phone cleansed to digits, D1 -> value D2 loaded');
  assert.equal(env.cell('work1', 'Action Dashboard', 'B2'),
    'Ada', 'Full name B1 -> value B2 reads Customer Name');
  // Gone from the compiler, present in Already Added.
  assert.equal(env.cell('feed1', 'Lead Compiler', 'A2'), '');
  assert.equal(env.cell('feed1', 'Already Added', 'A2'), 'BRAN-1001');
  // Checkbox cells shifted up with their leads.
  assert.equal(env.cell('work1', 'Brand 1', 'A2'), true);
});

test('handleBrandPageEdit ignores non-tick edits', () => {
  const { env, lib } = workingSetup(null, ['Brand 1']);
  assert.equal(lib.handleBrandPageEdit('work1', 'Brand 1', 2, 2, true),
    null, 'not column A');
  assert.equal(lib.handleBrandPageEdit('work1', 'Brand 1', 1, 1, true),
    null, 'header row');
  assert.equal(lib.handleBrandPageEdit('work1', 'Brand 1', 2, 1, false),
    null, 'untick');
  assert.equal(lib.handleBrandPageEdit('work1', 'CRM', 2, 1, true),
    null, 'not a brand page');
  // Ticked row with no Customer Number in the spill: no-op.
  assert.equal(lib.handleBrandPageEdit('work1', 'Brand 1', 5, 1, true),
    null);
  assert.equal(env.cell('work1', 'Action Dashboard', 'A41'), '');
});

test('takeTickedLeads sweeps already-ticked brand-page leads', () => {
  // Luke, Dec 22: VITA-1001 sat ticked because the simple
  // onEdit trigger died unauthorized. The on-open sweep must
  // transfer already-ticked leads without untick/retick, in
  // page order, and leave unticked leads alone.
  const { env, lib } = workingSetup(null, ['Brand 1']);
  env.addSpreadsheet('feed1', 'Brand 1 Feeder');
  lib.runSetup('feed1', 'feeder', { feederBrand: 'Brand 1' });
  const leads = ['BRAN-1001', 'BRAN-1002', 'BRAN-1003'].map(
    (n, i) => ({
      'Customer Number': n, Brand: 'Brand 1',
      'Customer Name': 'Lead ' + (i + 1),
      Email: 'lead' + (i + 1) + '@example.com',
    }));
  leads.forEach((lead, i) => {
    env.write('feed1', 'Lead Compiler', i + 2, 1,
      [crmRow(lib, lead)]);
  });
  lib.setFeederUrl('work1', 'Brand 1',
    'https://docs.google.com/spreadsheets/d/feed1');
  env.write('work1', 'Brand 1', 1, 3, [plain(lib.CRM_HEADERS)]);
  leads.forEach((lead, i) => {
    env.write('work1', 'Brand 1', i + 2, 3, [crmRow(lib, lead)]);
  });
  const page = env.sheet('work1', 'Brand 1');
  page.getRange(2, 1).setValue(true);
  page.getRange(3, 1).setValue(false);
  page.getRange(4, 1).setValue(true);
  const res = plain(lib.takeTickedLeads('work1'));
  assert.deepEqual(res, {
    ok: true, taken: 2,
    customerNumbers: ['BRAN-1001', 'BRAN-1003'],
  });
  assert.equal(env.cell('work1', 'Action Dashboard', 'A41'),
    'BRAN-1001');
  assert.equal(env.cell('work1', 'Action Dashboard', 'A42'),
    'BRAN-1003');
  assert.equal(env.cell('feed1', 'Already Added', 'A2'),
    'BRAN-1001');
  assert.equal(env.cell('feed1', 'Already Added', 'A3'),
    'BRAN-1003');
  assert.equal(env.cell('feed1', 'Lead Compiler', 'A2'),
    'BRAN-1002', 'unticked lead stays on the compiler');
  // Nothing ticked: nothing moves. (Ticks cleared by hand —
  // the harness spill does not recalculate like IMPORTRANGE,
  // so shifted checkboxes cannot be re-swept off-sheet.)
  page.getRange(2, 1, 3, 1).setValues([[false], [false], [false]]);
  assert.deepEqual(plain(lib.takeTickedLeads('work1')),
    { ok: true, taken: 0, customerNumbers: [] });
});

test('filterBrandPage applies, replaces and clears filters', () => {
  const { env, lib } = workingSetup(null, ['Brand 1']);
  assert.deepEqual(plain(lib.filterBrandPage(
    'work1', 'Brand 9', 'Industry', 'Retail')),
    { ok: false, message: 'No brand page: Brand 9' });
  const res = plain(lib.filterBrandPage(
    'work1', 'Brand 1', 'Industry', 'Salons & Spas'));
  assert.deepEqual(res,
    { ok: true, field: 'Industry', value: 'Salons & Spas' });
  const page = env.sheet('work1', 'Brand 1');
  const industryCol = 2 + plain(lib.CRM_HEADERS).indexOf('Industry') + 1;
  assert.deepEqual(page.getFilter().criteria[industryCol],
    { type: 'textEqualTo', value: 'Salons & Spas' });
  // Status filters column B.
  lib.filterBrandPage('work1', 'Brand 1', 'Status', 'new');
  assert.deepEqual(page.getFilter().criteria[2],
    { type: 'textEqualTo', value: 'new' });
  // Unknown field is refused explicitly and the existing filter
  // is left in place (never silently applied to Status).
  assert.deepEqual(plain(lib.filterBrandPage(
    'work1', 'Brand 1', 'No Such Field', 'new')),
    { ok: false, message: 'Unknown field: No Such Field' });
  assert.deepEqual(page.getFilter().criteria[2],
    { type: 'textEqualTo', value: 'new' });
  // Blank field/value clears.
  assert.deepEqual(plain(lib.filterBrandPage('work1', 'Brand 1', '', '')),
    { ok: true, cleared: true });
  assert.equal(page.getFilter(), null);
});

test('getQueue returns queue records, brands, lists, template keys', () => {
  const { env, lib } = workingSetup();
  env.write('work1', 'Action Dashboard', 41, 1, [
    crmRow(lib, {
      'Customer Number': 'BRAN-1001', Brand: 'Brand 1',
      'Company Name': 'Salon A',
    }),
    crmRow(lib, { Brand: 'Brand 1' }), // no number: skipped
    crmRow(lib, {
      'Customer Number': 'BRAN-1002', Brand: 'Brand 2',
      'Company Name': 'Barber B',
    }),
  ]);
  const queue = plain(lib.getQueue('work1'));
  assert.equal(queue.items.length, 2);
  assert.equal(queue.items[0]['Customer Number'], 'BRAN-1001');
  assert.equal(queue.items[0].dashboardRow, 41);
  assert.equal(queue.items[1].dashboardRow, 42,
    'summary rows compact under the queue header');
  assert.deepEqual(queue.brands, ['Brand 1', 'Brand 2']);
  assert.ok(queue.lists.status.includes('Save to CRM'));
  assert.ok(queue.lists.followUp.includes('Callback tomorrow'));
  assert.equal(queue.lists.newStatus, undefined,
    'New Status retired — not offered');
  assert.ok(queue.lists.industries.includes('Unassigned'));
  assert.equal(queue.templateKeys.length, 0,
    'approved templates only — none stamped yet');
  assert.deepEqual(queue.lists.info, []);
});

test('getQueue with no dashboard gives an empty queue', () => {
  const { lib } = setup();
  const queue = plain(lib.getQueue('work1'));
  assert.deepEqual(queue.items, []);
  assert.equal(queue.templateKeys.length, 0);
});

test('saveOutcome inserts a new CRM row and removes the queue row', () => {
  const { env, lib } = workingSetup(null, ['Brand 1']);
  env.write('work1', 'Action Dashboard', 41, 1, [
    crmRow(lib, { 'Customer Number': 'BRAN-1001', Brand: 'Brand 1' }),
  ]);
  const res = plain(lib.saveOutcome('work1', {
    record: {
      'Customer Number': 'BRAN-1001', Brand: 'Brand 1',
      'Company Name': 'Salon A', Status: '-- In Progress --',
      'New Status': 'Initial Contact', 'Follow-up': '-- None --',
    },
    notes: 'Left a voicemail',
    dashboardRow: 41,
  }));
  assert.deepEqual(res, { ok: true, crmRow: 2, booking: null });
  const headers = plain(lib.CRM_HEADERS);
  const row = env.grid('work1', 'CRM')[1];
  assert.equal(row[headers.indexOf('Company Name')], 'Salon A');
  assert.match(row[headers.indexOf('Notes')],
    /^\d{4}-\d{2}-\d{2}: Left a voicemail$/);
  assert.equal(typeof row[headers.indexOf('Last Contacted')].getTime, 'function');
  assert.equal(env.cell('work1', 'Action Dashboard', 'A41'), '',
    'worked queue row removed');
  assert.equal(env.calendarEvents.length, 0);
});

test('saveOutcome updates by Customer Number + Brand, blanks preserved', () => {
  const { env, lib } = workingSetup(null, ['Brand 1', 'Brand 2']);
  const headers = plain(lib.CRM_HEADERS);
  env.write('work1', 'CRM', 2, 1, [
    crmRow(lib, {
      'Customer Number': 'BRAN-1001', Brand: 'Brand 1',
      'Company Name': 'Salon A', Phone: '555-0100',
      Notes: '2026-12-01: first call',
    }),
    crmRow(lib, {
      'Customer Number': 'BRAN-1001', Brand: 'Brand 2',
      'Company Name': 'Same Number Other Brand',
    }),
  ]);
  const res = plain(lib.saveOutcome('work1', {
    record: {
      'Customer Number': 'bran-1001', Brand: 'Brand 1',
      'Company Name': '', 'New Status': 'Pricing Sent',
      'Extra Field': 'kept',
    },
    notes: 'Sent pricing',
  }));
  assert.equal(res.crmRow, 2, 'matched the Brand 1 row, not Brand 2');
  const grid = env.grid('work1', 'CRM');
  assert.equal(grid[1][headers.indexOf('Company Name')], 'Salon A',
    'blank payload field does not wipe the stored value');
  assert.equal(grid[1][headers.indexOf('Phone')], '555-0100');
  assert.equal(grid[1][headers.indexOf('New Status')], 'Pricing Sent');
  assert.match(grid[1][headers.indexOf('Notes 2')],
    /: Sent pricing$/, 'note goes to the first empty slot');
  assert.equal(grid[2][headers.indexOf('Company Name')],
    'Same Number Other Brand', 'other brand row untouched');
  // Unknown payload fields grow the CRM headers (superset rule).
  assert.ok(grid[0].includes('Extra Field'));
  assert.equal(grid[1][grid[0].indexOf('Extra Field')], 'kept');
});

test('saveOutcome appends to Notes 3 when all note slots are full', () => {
  const { env, lib } = workingSetup(null, ['Brand 1']);
  env.write('work1', 'CRM', 2, 1, [crmRow(lib, {
    'Customer Number': 'BRAN-1001', Brand: 'Brand 1',
    Notes: 'one', 'Notes 2': 'two', 'Notes 3': 'three',
  })]);
  lib.saveOutcome('work1', {
    record: { 'Customer Number': 'BRAN-1001', Brand: 'Brand 1' },
    notes: 'four',
  });
  const headers = plain(lib.CRM_HEADERS);
  const notes3 = env.grid('work1', 'CRM')[1][headers.indexOf('Notes 3')];
  assert.ok(notes3.startsWith('three\n'), notes3);
  assert.match(notes3, /: four$/);
});

test('saveOutcome books follow-up slot with Calendar event and Task', () => {
  const { env, lib } = workingSetup(null, ['Brand 1']);
  const res = lib.saveOutcome('work1', {
    record: {
      'Customer Number': 'BRAN-1001', Brand: 'Brand 1',
      'Company Name': 'Salon A', Phone: '555-0100',
      'Follow-up': 'Callback tomorrow',
    },
    notes: '',
  });
  assert.ok(res.booking, 'a slot was booked');
  assert.equal(res.booking.minutes, 30);
  assert.equal(env.calendarEvents.length, 1);
  assert.equal(env.calendarEvents[0].title, 'Call Salon A (Brand 1)');
  assert.equal(env.calendarEvents[0].start.toISOString(),
    res.booking.start);
  assert.equal(env.tasksInserted.length, 1);
  assert.equal(env.tasksInserted[0].title, 'Call Salon A (Brand 1)');
  const headers = plain(lib.CRM_HEADERS);
  const row = env.grid('work1', 'CRM')[1];
  assert.equal(row[headers.indexOf('Calendar Event ID')],
    env.calendarEvents[0].id);
  assert.equal(row[headers.indexOf('Task ID')], env.tasksInserted[0].id);
  assert.equal(row[headers.indexOf('Follow-up date/time')].toISOString(), res.booking.start);
});

test('saveOutcome booking stands when Tasks fails; Custom books nothing', () => {
  const { env, lib } = workingSetup(null, ['Brand 1']);
  env.tasksThrow = true;
  const res = lib.saveOutcome('work1', {
    record: {
      'Customer Number': 'BRAN-1001', Brand: 'Brand 1',
      'Follow-up': 'Callback in 2 hours',
    },
  });
  assert.ok(res.booking);
  assert.equal(env.calendarEvents.length, 1);
  assert.equal(env.tasksInserted.length, 0);
  const custom = plain(lib.saveOutcome('work1', {
    record: {
      'Customer Number': 'BRAN-1002', Brand: 'Brand 1',
      'Follow-up': 'Custom date/time',
    },
  }));
  assert.equal(custom.booking, null);
  assert.equal(env.calendarEvents.length, 1, 'no extra event');
});

test('templateRowFor finds rows case-insensitively or returns null', () => {
  const { lib } = workingSetup(null, ['Brand 1']);
  const row = plain(lib.templateRowFor('work1', 'brand 1', 'pricing'));
  assert.equal(row.brand, 'Brand 1');
  assert.equal(row.key, 'Pricing');
  assert.match(row.link, /^https:\/\/drive\.example\.com\//,
    'setup created the starter template file and linked it');
  assert.equal(row.subject, 'Brand 1 pricing for [SALON_NAME]');
  assert.equal(lib.templateRowFor('work1', 'Brand 9', 'Pricing'), null);
  const bare = setup();
  assert.equal(bare.lib.templateRowFor('work1', 'Brand 1', 'Pricing'),
    null);
});

test('_fillPlaceholders_ fills known tokens, leaves unknown', () => {
  const { lib } = setup();
  assert.equal(lib._fillPlaceholders_(
    'Hi [FIRST_NAME] from [BRAND] [UNKNOWN] [BRAND]',
    { FIRST_NAME: 'Ada', BRAND: 'Brand 1' }),
    'Hi Ada from Brand 1 [UNKNOWN] Brand 1');
  assert.equal(lib._fillPlaceholders_('', {}), '');
  assert.equal(lib._fillPlaceholders_(null, {}), '');
  assert.equal(lib._fillPlaceholders_('[EMPTY]', { EMPTY: '' }), '');
});

test('_escapeHtml_ escapes markup characters', () => {
  const { lib } = setup();
  assert.equal(lib._escapeHtml_('<a href="x">&</a>'),
    '&lt;a href=&quot;x&quot;&gt;&amp;&lt;/a&gt;');
  assert.equal(lib._escapeHtml_(''), '');
});

test('_htmlToText_ strips markup, keeps links and line breaks', () => {
  const { lib } = setup();
  const html = '<html><head><style>p{color:red}</style></head><body>' +
    '<!-- note --><h1>Hello &amp; welcome</h1>' +
    '<p>See <a href="https://example.com">our site</a> now.</p>' +
    '<p>Line<br>break &nbsp;here &#39;quoted&#39;</p>' +
    '<script>var x = 1;</script></body></html>';
  const text = lib._htmlToText_(html);
  assert.ok(text.includes('Hello & welcome'), text);
  assert.ok(text.includes('our site (https://example.com)'), text);
  assert.ok(text.includes('Line\nbreak here \'quoted\''), text);
  assert.ok(!text.includes('color:red') && !text.includes('var x'));
  assert.equal(lib._htmlToText_(''), '');
});

test('_textToHtml_ builds escaped paragraphs and linkifies URLs', () => {
  const { lib } = setup();
  const html = lib._textToHtml_(
    'First <para>\nsecond line\n\nVisit https://example.com/x now');
  assert.equal((html.match(/<p /g) || []).length, 2);
  assert.ok(html.includes('First &lt;para&gt;<br>second line'), html);
  assert.ok(html.includes(
    '<a href="https://example.com/x">https://example.com/x</a>'), html);
  assert.equal(lib._textToHtml_('   '), '');
});

test('_emailInsertPoint_ marker, header image, heading, body, none', () => {
  const { lib } = setup();
  const marker = '<p>head</p><!-- MS-CRM:INSERT --><p>body</p>';
  assert.equal(lib._emailInsertPoint_(marker),
    marker.indexOf('<p>body</p>'));
  const table = '<table><tr><td><img src="h.png"></td></tr>' +
    '<tr><td>body</td></tr></table>';
  assert.equal(lib._emailInsertPoint_(table),
    table.indexOf('<tr><td>body'));
  const cellOnly = '<td><img src="h.png"></td><p>body</p>';
  assert.equal(lib._emailInsertPoint_(cellOnly),
    cellOnly.indexOf('<p>body</p>'));
  const imgOnly = '<img src="h.png"><p>body</p>';
  assert.equal(lib._emailInsertPoint_(imgOnly),
    imgOnly.indexOf('<p>body</p>'));
  const heading = '<h1>Title</h1><p>body</p>';
  assert.equal(lib._emailInsertPoint_(heading),
    heading.indexOf('<p>body</p>'));
  const body = '<body class="x"><p>body</p>';
  assert.equal(lib._emailInsertPoint_(body), body.indexOf('<p>body</p>'));
  assert.equal(lib._emailInsertPoint_('<p>plain</p>'), 0);
});

test('_wrapInsertedText_ row inside open table, div otherwise', () => {
  const { lib } = setup();
  assert.equal(lib._wrapInsertedText_('', '<table>'), '');
  assert.equal(lib._wrapInsertedText_('  ', ''), '');
  const inTable = lib._wrapInsertedText_('Hello', '<table><tr><td>x');
  assert.ok(inTable.startsWith('<tr><td'), inTable);
  assert.ok(inTable.includes('Hello'));
  const closed = lib._wrapInsertedText_('Hello', '<table></table>');
  assert.ok(closed.startsWith('<div'), closed);
});

test('_closeOpenEmailTags_ closes tables, body and html', () => {
  const { lib } = setup();
  assert.equal(lib._closeOpenEmailTags_('<html><body><table><table>'),
    '</table></table></body></html>');
  assert.equal(lib._closeOpenEmailTags_('<table></table>'), '');
  assert.equal(lib._closeOpenEmailTags_('<p>x</p>'), '');
});

test('prepareEmail fallback body fills placeholders from lead/settings', () => {
  const { lib } = workingSetup(null, ['Brand 1']);
  lib.setSetting('work1', 'USER_FULLNAME', 'Owner One');
  lib.setSetting('work1', 'USER_MOBILE', '555-0199');
  lib.setSetting('work1', 'BOOKING_LINK', 'https://example.com/book');
  lib.setSetting('work1', 'USER_COMPANY', 'Company One');
  // Brand 9 has no linked template file: built-in fallback.
  const draft = plain(lib.prepareEmail('work1', 'Brand 9', 'Pricing', {
    'Customer Name': 'Ada Lovelace', 'Company Name': 'Salon A',
    Email: 'ada@example.com',
  }));
  assert.equal(draft.to, 'ada@example.com');
  assert.equal(draft.from, 'owner@example.com');
  assert.equal(draft.subject, 'Brand 9 pricing for Salon A');
  assert.ok(draft.htmlBody.includes('Hello Salon A,'), draft.htmlBody);
  assert.ok(draft.htmlBody.includes('https://example.com/book'));
  assert.ok(draft.htmlBody.includes('555-0199'));
  assert.ok(!draft.htmlBody.includes('[SALON_NAME]'));
  assert.ok(draft.textBody.includes('Hello Salon A,'));
  assert.ok(draft.editableText.includes('Following up on Brand 9'));
  assert.equal(draft.brand, 'Brand 9');
  assert.equal(draft.key, 'Pricing');
});

test('prepareEmail uses the linked Drive template and insert marker', () => {
  const { env, lib } = workingSetup(null, ['Brand 1']);
  const fileId = 'templatefileid1234567890abc';
  env.addDriveFile(fileId,
    '<html><body><table><tr><td><img src="h.png"></td></tr>' +
    '<!-- MS-CRM:INSERT --><tr><td><p>Hi [FIRST_NAME] at ' +
    '[SALON_NAME], from [BRAND].</p></td></tr></table></body></html>');
  // Point the Introduction template link at the Drive file.
  const settings = env.sheet('work1', 'Settings');
  const grid = env.grid('work1', 'Settings');
  const rowIdx = grid.findIndex((r) =>
    r[22] === 'Brand 1' && r[23] === 'Introduction') + 1;
  settings.getRange(rowIdx, 25)
    .setValue('https://drive.google.com/file/d/' + fileId + '/view');
  const draft = plain(lib.prepareEmail(
    'work1', 'Brand 1', 'Introduction',
    { 'Customer Name': 'Ada Lovelace', 'Company Name': 'Salon A',
      Email: 'ada@example.com' },
    { addedText: 'Great speaking earlier.' }));
  assert.ok(draft.htmlBody.includes('Hi Ada at Salon A, from Brand 1.'),
    draft.htmlBody);
  // Added text lands right after the marker, wrapped as a table row.
  const markerAt = draft.htmlBody.indexOf('<!-- MS-CRM:INSERT -->');
  const addedAt = draft.htmlBody.indexOf('Great speaking earlier.');
  const bodyAt = draft.htmlBody.indexOf('Hi Ada');
  assert.ok(markerAt < addedAt && addedAt < bodyAt, draft.htmlBody);
  assert.ok(draft.htmlBody.includes('<tr><td style="padding:20px'),
    draft.htmlBody);
});

test('prepareEmail editedText rebuilds body, subject override wins', () => {
  const { lib } = workingSetup(null, ['Brand 1']);
  const lead = { 'Company Name': 'Salon A', Email: 'ada@example.com' };
  const original = plain(lib.prepareEmail(
    'work1', 'Brand 1', 'Pricing', lead));
  const edited = plain(lib.prepareEmail(
    'work1', 'Brand 1', 'Pricing', lead,
    { editedText: 'Completely new wording.', subject: 'Custom subject' }));
  assert.equal(edited.subject, 'Custom subject');
  // Editor-passed subject fills placeholders like the stored
  // subject (Luke, Dec 28: [SALON_NAME] sent literally).
  const filled = plain(lib.prepareEmail(
    'work1', 'Brand 1', 'Pricing', lead,
    { subject: 'Pricing for [SALON_NAME] from [BRAND]' }));
  assert.equal(filled.subject, 'Pricing for Salon A from Brand 1');
  assert.ok(!filled.subject.includes('[SALON_NAME]'));
  // Brand placeholders still fill identically (v74 moved
  // their reference rows onto the brand card only).
  lib.setSetting('work1', 'BRAND_BRAND_1_LINK',
    'https://example.com/brand');
  lib.setSetting('work1', 'BRAND_BRAND_1_AFFILIATE_LINK',
    'https://example.com/aff');
  lib.setSetting('work1', 'BRAND_BRAND_1_LOGO',
    'https://example.com/logo.png');
  const brandFilled = plain(lib.prepareEmail(
    'work1', 'Brand 1', 'Pricing', lead,
    { subject: '[BRAND_LINK] [AFFILIATE_LINK] [BRAND_LOGO]' }));
  assert.equal(brandFilled.subject,
    'https://example.com/brand https://example.com/aff ' +
    'https://example.com/logo.png');
  assert.ok(edited.htmlBody.includes('Completely new wording.'));
  assert.ok(!edited.htmlBody.includes('Following up on'));
  // Unchanged editable text sends the template exactly.
  const untouched = plain(lib.prepareEmail(
    'work1', 'Brand 1', 'Pricing', lead,
    { editedText: original.editableText }));
  const reprepared = plain(lib.prepareEmail(
    'work1', 'Brand 1', 'Pricing', lead));
  assert.equal(untouched.htmlBody, reprepared.htmlBody);
});

test('senderForBrand picks a verified alias, else the account', () => {
  const { lib } = workingSetup(
    { aliases: ['Brand1@Example.com', 'other@example.com'] },
    ['Brand 1']);
  assert.equal(lib.senderForBrand('work1', 'Brand 1'),
    'owner@example.com');
  lib.setSetting('work1', 'SENDER_BRAND_1', 'brand1@example.com');
  assert.equal(lib.senderForBrand('work1', 'Brand 1'),
    'Brand1@Example.com', 'returns the alias as Gmail lists it');
  lib.setSetting('work1', 'SENDER_BRAND_1', 'unverified@example.com');
  assert.equal(lib.senderForBrand('work1', 'Brand 1'),
    'owner@example.com');
});

test('sendEmail sends via alias and blocks duplicate tokens', () => {
  const { env, lib } = workingSetup(
    { aliases: ['brand1@example.com'] }, ['Brand 1']);
  lib.setSetting('work1', 'SENDER_BRAND_1', 'brand1@example.com');
  lib.setSetting('work1', 'USER_FULLNAME', 'Owner One');
  lib._stampApproved_(lib._ss_('work1'), 'Brand 1', 'Pricing',
    true);
  const lead = { 'Company Name': 'Salon A', Email: 'ada@example.com' };
  const res = plain(lib.sendEmail(
    'work1', 'Brand 1', 'Pricing', lead, 'token-1'));
  assert.deepEqual(res, {
    ok: true, to: 'ada@example.com', from: 'brand1@example.com',
    fromName: 'Owner One',
    subject: 'Brand 1 pricing for Salon A',
  });
  assert.equal(env.sentMail.length, 1);
  assert.equal(env.sentMail[0].options.from, 'brand1@example.com');
  assert.equal(env.sentMail[0].options.name, 'Owner One');
  assert.ok(env.sentMail[0].options.htmlBody.includes('Salon A'));
  const dupe = plain(lib.sendEmail(
    'work1', 'Brand 1', 'Pricing', lead, 'token-1'));
  assert.equal(dupe.ok, false);
  assert.equal(dupe.duplicate, true);
  assert.equal(env.sentMail.length, 1, 'duplicate not sent');
  // A fresh token sends again.
  assert.equal(lib.sendEmail(
    'work1', 'Brand 1', 'Pricing', lead, 'token-2').ok, true);
  assert.equal(env.sentMail.length, 2);
});

test('sendEmail without a lead email fails and keeps the token usable', () => {
  const { env, lib } = workingSetup(null, ['Brand 1']);
  lib._stampApproved_(lib._ss_('work1'), 'Brand 1', 'Pricing',
    true);
  const res = plain(lib.sendEmail('work1', 'Brand 1', 'Pricing',
    { 'Company Name': 'Salon A' }, 'token-x'));
  assert.deepEqual(res, { ok: false, message: 'Lead has no email.' });
  assert.equal(env.sentMail.length, 0);
  const retry = lib.sendEmail('work1', 'Brand 1', 'Pricing',
    { 'Company Name': 'Salon A', Email: 'ada@example.com' }, 'token-x');
  assert.equal(retry.ok, true);
});

test('listAliases returns the Gmail aliases', () => {
  const { lib } = setup({ aliases: ['a@example.com', 'b@example.com'] });
  assert.deepEqual(plain(lib.listAliases()),
    ['a@example.com', 'b@example.com']);
});

test('prepareWorking seeds working tabs and template links', () => {
  const { env, lib } = setup();
  lib.setSetting('work1', 'SHEET_ROLE', 'working');
  lib.setBrands('work1', ['Brand 1']);
  assert.deepEqual(plain(lib.prepareWorking('work1')), { ok: true });
  assert.ok(env.sheet('work1', 'Action Dashboard'));
  assert.ok(env.sheet('work1', 'Brand 1'));
  assert.ok(lib.templateRowFor('work1', 'Brand 1', 'Introduction'));
  // Placeholder reference refreshed on dashboard load (AQ:AS).
  assert.equal(env.cell('work1', 'Settings', [1, 43]),
    'Placeholder');
  assert.equal(env.cell('work1', 'Settings', [4, 43]),
    '[SALON_NAME]');
  // Tampering is repaired by the next dashboard load.
  env.sheet('work1', 'Settings').getRange(4, 45)
    .setValue('wrong field');
  lib.prepareWorking('work1');
  assert.match(env.cell('work1', 'Settings', [4, 45]),
    /Company Name/);
});

test('_parseA1_ parses cell references', () => {
  const { lib } = setup();
  assert.deepEqual(plain(lib._parseA1_('A1')), { row: 1, col: 1 });
  assert.deepEqual(plain(lib._parseA1_('G12')), { row: 12, col: 7 });
  assert.deepEqual(plain(lib._parseA1_('aa10')), { row: 10, col: 27 });
  assert.equal(lib._parseA1_('Comments'), null);
  assert.equal(lib._parseA1_(''), null);
  assert.equal(lib._parseA1_('12A'), null);
});

test('_dashboardTable_ reads field, position and direction', () => {
  const { env, lib, ss } = setup();
  assert.deepEqual(plain(lib._dashboardTable_(ss)), []);
  lib.ensureSettings(ss);
  env.write('work1', 'Settings', 2, 30, [
    ['Phone', 'D1', 'Down'],
    ['Email', 'E1', 'sideways'],
    ['Notes', 'E4', ''],
    ['Comments', 'Comments', 'Down'],
    ['', 'A1', 'Down'],
  ]);
  const table = plain(lib._dashboardTable_(ss));
  assert.equal(table.length, 4, 'blank field rows skipped');
  assert.deepEqual(table[0], {
    field: 'Phone', ref: 'D1', pos: { row: 1, col: 4 },
    direction: 'DOWN',
  });
  assert.equal(table[1].direction, 'DOWN', 'invalid direction defaults');
  assert.equal(table[2].direction, 'DOWN', 'blank direction defaults');
  assert.equal(table[3].pos, null, 'non-A1 location has no position');
});

test('_queueHeaderRow_ finds Customer Number in column A', () => {
  const { env, lib, ss } = setup();
  const dash = ss.insertSheet('Action Dashboard');
  assert.equal(lib._queueHeaderRow_(dash), 0);
  env.write('work1', 'Action Dashboard', 5, 1,
    [['Customer Number', 'Brand']]);
  assert.equal(lib._queueHeaderRow_(dash), 5);
});

test('buildDashboardForm places the seeded form and queue below it', () => {
  const { env, lib, ss } = setup();
  lib.ensureSettings(ss);
  lib.setSetting('work1', 'SHEET_ROLE', 'working');
  lib.ensureSettings(ss); // seeds the dashboard table
  const res = plain(lib.buildDashboardForm(ss));
  assert.equal(res.ok, true);
  assert.equal(res.queueRow, 40);
  assert.equal(res.queued, 0);
  // Luke's Dec 22 layout: all 64 fields placed, none skipped.
  assert.equal(res.placed, 64);
  assert.deepEqual(res.skipped, []);
  // Header at its location, value cell below it.
  assert.equal(env.cell('work1', 'Action Dashboard', 'D1'), 'Phone');
  const dash = env.sheet('work1', 'Action Dashboard');
  assert.equal(dash.metaAt(2, 4).background, '#ffffff');
  assert.equal(env.cell('work1', 'Action Dashboard', 'A39'),
    'Call queue');
  assert.deepEqual(
    env.grid('work1', 'Action Dashboard')[39].slice(0, 7),
    ['Customer Number', 'Brand', 'Company Name', 'Customer Name',
     'Phone', 'Email', 'Lead Source'],
    'queue summary is A:G only (Luke, Dec 22)');
  assert.equal(dash.getMaxColumns(), 8,
    'dashboard trimmed to A:H, H buffer');
  assert.equal(dash.getMaxRows(), 50, 'rows trimmed to 50');
  assert.equal(dash.hiddenGridlines, true, 'gridlines off');
  assert.deepEqual(dash.merged, [[5, 5, 2, 3]],
    'Notes merged E5:G6');
  assert.equal(env.cell('work1', 'Action Dashboard', 'B6'),
    'Log call time');
  // Dropdown and checkbox value cells are wired.
  const statusValue = dash.metaAt(2, 1); // Status A1 -> value A2
  assert.ok(statusValue.validation.list.includes('Save to CRM'));
  assert.equal(dash.metaAt(15, 1).checkboxes, true,
    'Wants samples A14 -> checkbox at A15');
});

test('buildDashboardForm honours directions and preserves the queue', () => {
  const { env, lib, ss } = workingSetup(null, ['Brand 1']);
  env.write('work1', 'Action Dashboard', 41, 1, [
    crmRow(lib, { 'Customer Number': 'BRAN-1001', Brand: 'Brand 1' }),
  ]);
  const res = plain(lib.buildDashboardForm(ss));
  assert.equal(res.queued, 1);
  assert.equal(env.cell('work1', 'Action Dashboard', 'A41'), 'BRAN-1001',
    'existing queue record survives the rebuild');
});

test('buildDashboardForm with no table reports not ok', () => {
  const { lib, ss } = setup();
  assert.deepEqual(plain(lib.buildDashboardForm(ss)),
    { ok: false, placed: 0 });
});

test('rebuildDashboardForm rebuilds via spreadsheet ID', () => {
  const { env, lib } = workingSetup(null, ['Brand 1']);
  env.sheet('work1', 'Action Dashboard').getRange('D1')
    .setValue('Clobbered');
  const res = plain(lib.rebuildDashboardForm('work1'));
  assert.equal(res.ok, true);
  assert.equal(env.cell('work1', 'Action Dashboard', 'D1'), 'Phone');
});

test('_queueData_/_ensureQueue_ migrate legacy queue to A:G + Queue Data', () => {
  const { env, lib, ss } = workingSetup(null, ['Brand 1']);
  // Legacy wide queue: full CRM headers + record across dashboard.
  env.write('work1', 'Action Dashboard', 40, 1,
    [plain(lib.CRM_HEADERS)]);
  env.write('work1', 'Action Dashboard', 41, 1, [crmRow(lib, {
    'Customer Number': 'BRAN-1001', Brand: 'Brand 1',
    Industry: 'Salons & Spas', 'Lead Source': 'Meta Leads',
    'Customer Name': 'Ada', 'Company Name': 'Salon A',
    Phone: '555-0100', Email: 'ada@example.com',
    Website: 'salon.example.com',
  })]);
  const q = lib._ensureQueue_(ss);
  assert.equal(q.qRow, 40);
  assert.equal(env.sheet('work1', 'Queue Data').isSheetHidden(), true);
  assert.equal(lib._queueData_(ss).getName(), 'Queue Data');
  // Full record preserved on Queue Data, Website included.
  const data = env.grid('work1', 'Queue Data');
  assert.equal(data[1][data[0].indexOf('Website')],
    'salon.example.com');
  // Visible queue is the A:G summary; columns beyond G deleted.
  assert.deepEqual(env.grid('work1', 'Action Dashboard')[39],
    ['Customer Number', 'Brand', 'Company Name', 'Customer Name',
     'Phone', 'Email', 'Lead Source']);
  assert.deepEqual(env.grid('work1', 'Action Dashboard')[40],
    ['BRAN-1001', 'Brand 1', 'Salon A', 'Ada', '5550100',
     'ada@example.com', 'Meta Leads']);
  assert.equal(env.sheet('work1', 'Action Dashboard')
    .getMaxColumns(), 8);
  // Idempotent: second ensure does not duplicate the record.
  lib._ensureQueue_(ss);
  assert.equal(env.grid('work1', 'Queue Data').length, 2);
});

test('_loadDashboardForm_ loads and clears the form viewport', () => {
  const { env, lib, ss } = workingSetup(null, ['Brand 1']);
  lib._loadDashboardForm_(ss, {
    'Customer Name': 'Ada', 'Company Name': 'Salon A',
    Phone: '555-0100', Email: 'ada@example.com',
    City: 'Fergus', 'Province/State': 'ON', Brand: 'Brand 1',
  });
  assert.equal(env.cell('work1', 'Action Dashboard', 'B2'), 'Ada');
  assert.equal(env.cell('work1', 'Action Dashboard', 'C2'), 'Salon A');
  assert.equal(env.cell('work1', 'Action Dashboard', 'D2'), '555-0100',
    'direct load does not cleanse; queue import does');
  assert.equal(env.cell('work1', 'Action Dashboard', 'E2'),
    'ada@example.com');
  assert.equal(env.cell('work1', 'Action Dashboard', 'F9'),
    'Fergus, ON', 'City & Province F8 -> value F9');
  lib._loadDashboardForm_(ss, null);
  assert.equal(env.cell('work1', 'Action Dashboard', 'B2'), '');
  assert.equal(env.cell('work1', 'Action Dashboard', 'C2'), '');
});

test('handleDashboardFormEdit writes form edits back to the queue', () => {
  const { env, lib } = workingSetup(null, ['Brand 1']);
  env.write('work1', 'Action Dashboard', 41, 1, [crmRow(lib, {
    'Customer Number': 'BRAN-1001', Brand: 'Brand 1',
    'Company Name': 'Salon A', Phone: '555-0100',
  })]);
  lib.getQueue('work1'); // migrate into Queue Data
  // Phone value cell D2, Company Name value cell C2.
  assert.deepEqual(plain(lib.handleDashboardFormEdit(
    'work1', 2, 4, '555-0199')), { ok: true });
  assert.deepEqual(plain(lib.handleDashboardFormEdit(
    'work1', 2, 3, 'Salon B')), { ok: true });
  const item = plain(lib.getQueue('work1')).items[0];
  assert.equal(item.Phone, '5550199', 'queue preparation cleanses');
  assert.equal(item['Company Name'], 'Salon B');
  assert.equal(env.cell('work1', 'Action Dashboard', 'C41'),
    'Salon B', 'summary row follows the form edit');
  assert.equal(env.cell('work1', 'Action Dashboard', 'E41'),
    '5550199');
  // Non-form cells are ignored.
  assert.equal(lib.handleDashboardFormEdit('work1', 39, 1, 'x'),
    null);
});

test('_prepareLeadForQueue_ cleanses, defaults and derives', () => {
  const { lib, ss } = workingSetup(null, ['Brand 1']);
  lib.setSetting('work1', 'USER_FULLNAME', 'Owner Name');
  const rec = lib._prepareLeadForQueue_(ss, {
    'Customer Name': 'Robert Hudson', Phone: 'p:+19132683427',
    Status: 'Not imported', City: 'Kansas City',
    'Province/State': 'MO', Address: '1 Main St',
    'Postal Code': '64108', Country: 'US',
  });
  assert.equal(rec.Phone, '19132683427');
  assert.equal(rec.Status, '');
  assert.equal(rec['Assigned Rep'], 'Owner Name');
  assert.equal(rec['First Name'], 'Robert');
  assert.equal(rec['Last Name'], 'Hudson');
  assert.equal(rec.full_address,
    '1 Main St, Kansas City, MO, 64108, US');
  assert.equal(rec['City & Province'], 'Kansas City, MO');
  // Reverse: combined address splits back into parts.
  const rec2 = lib._prepareLeadForQueue_(ss, {
    full_address: '2 Oak Ave, Fergus, ON, N1M 1A1, CA',
  });
  assert.equal(rec2.Address, '2 Oak Ave');
  assert.equal(rec2.City, 'Fergus');
  assert.equal(rec2['Province/State'], 'ON');
});

test('_formValueCells_/_trimDashboard_ shape and skip guard', () => {
  const { env, lib, ss } = workingSetup(null, ['Brand 1']);
  const cells = plain(lib._formValueCells_(ss));
  assert.deepEqual(cells['Notes'], { row: 5, col: 5 });
  assert.deepEqual(cells['Assigned Rep'], { row: 18, col: 6 });
  assert.equal(cells['Mobile Number'], undefined);
  const dash = env.sheet('work1', 'Action Dashboard');
  lib._trimDashboard_(dash);
  assert.equal(dash.getMaxRows(), 50);
  assert.equal(dash.getMaxColumns(), 8);
  assert.equal(dash.hiddenGridlines, true);
});

test('logCallTime stamps form and queued record, unticks box', () => {
  const { env, lib } = workingSetup(null, ['Brand 1']);
  env.write('work1', 'Action Dashboard', 41, 1, [crmRow(lib, {
    'Customer Number': 'BRAN-1001', Brand: 'Brand 1',
  })]);
  lib.getQueue('work1');
  const res = plain(lib.logCallTime('work1'));
  assert.equal(res.ok, true);
  assert.equal(res.customerNumber, 'BRAN-1001');
  assert.equal(typeof env.cell('work1', 'Action Dashboard', 'A5')
    .getTime, 'function');
  assert.equal(env.cell('work1', 'Action Dashboard', 'A6'), false);
  const item = plain(lib.getQueue('work1')).items[0];
  assert.ok(item['Call time']);
  // Tick-box path through the form edit handler.
  assert.deepEqual(plain(lib.handleDashboardFormEdit(
    'work1', 6, 1, true)), { ok: true, loggedCallTime: true });
});

test('_templateFileContent_/_driveFolder_/createEmailTemplateFiles starter kit', () => {
  const { env, lib } = setup();
  lib.runSetup('work1', 'working', { brands: ['Brand 1'] });
  // Setup already created 15 files and linked them.
  const files = [...env.driveFiles.values()]
    .filter((f) => f.folder === 'MS-CRM Email Templates/Brand 1');
  assert.equal(files.length, 15);
  assert.ok(files.some((f) => f.name === 'Brand 1 — Pricing.html'));
  const content = lib._templateFileContent_('Brand 1', 'Pricing');
  assert.match(content, /Lorem ipsum/);
  assert.match(content, /placehold\.co\/1200x400\?text=Brand%201/);
  assert.match(content, /\[SALON_NAME\]/);
  assert.match(content, /\[BOOKING_LINK\]/);
  const folder = lib._driveFolder_('MS-CRM Email Templates');
  assert.equal(folder.getName(), 'MS-CRM Email Templates');
  // Idempotent: nothing recreated, existing links left alone.
  const again = plain(lib.createEmailTemplateFiles('work1'));
  assert.deepEqual(again, { ok: true, created: 0, existing: 15,
    folder: 'MS-CRM Email Templates' });
  // Placeholders fill in preview from the starter file.
  const draft = plain(lib.prepareEmail('work1', 'Brand 1',
    'Pricing', { 'Company Name': 'Salon A',
      Email: 'ada@example.com' }));
  assert.ok(draft.htmlBody.includes('Salon A'));
  assert.ok(!draft.htmlBody.includes('[SALON_NAME]'));
});

test('handleDashboardFormEdit log tick accepts TRUE string (trigger form)', () => {
  const { env, lib } = workingSetup(null, ['Brand 1']);
  env.write('work1', 'Action Dashboard', 41, 1, [crmRow(lib, {
    'Customer Number': 'BRAN-1001', Brand: 'Brand 1',
  })]);
  lib.getQueue('work1');
  env.sheet('work1', 'Action Dashboard').getRange(6, 1).setValue(true);
  assert.deepEqual(plain(lib.handleDashboardFormEdit(
    'work1', 6, 1, 'TRUE')), { ok: true, loggedCallTime: true });
  assert.equal(env.cell('work1', 'Action Dashboard', 'A6'), false,
    'tick-box clears itself once time is logged');
  assert.equal(typeof env.cell('work1', 'Action Dashboard', 'A5')
    .getTime, 'function');
});

test('getEmailDialogueState opens editor loaded; missing template flagged', () => {
  const { env, lib } = workingSetup(null, ['Brand 1']);
  env.write('work1', 'Action Dashboard', 41, 1, [[
    'BRAN-1001', 'Brand 1', 'Salon A', 'Ada', '5550100',
    'ada@example.com', 'Meta Leads']]);
  lib.getQueue('work1');
  env.sheet('work1', 'Action Dashboard').getRange(5, 2)
    .setValue('Pricing');
  lib._stampApproved_(lib._ss_('work1'), 'Brand 1', 'Pricing',
    true);
  const st = plain(lib.getEmailDialogueState('work1'));
  assert.deepEqual(st.brands, ['Brand 1']);
  assert.deepEqual(st.templateKeys, ['Pricing'],
    'Send email offers approved templates only');
  assert.equal(st.selectedKey, 'Pricing');
  assert.equal(st.lead['Company Name'], 'Salon A');
  // Setup created starter files, so Pricing is linked.
  assert.match(st.templateLinks['Brand 1|Pricing'],
    /^https:\/\/drive\.example\.com\//);
  const draft = plain(lib.prepareEmail('work1', 'Brand 1',
    'Pricing', st.lead,
    { imageUrl: 'https://example.com/pic.jpg' }));
  assert.equal(draft.hasTemplate, true);
  assert.ok(draft.htmlBody.includes(
    '<img src="https://example.com/pic.jpg"'));
  // Unknown brand/category: no template, editor prompts create.
  const bare = plain(lib.prepareEmail('work1', 'Brand 9',
    'Introduction', st.lead));
  assert.equal(bare.hasTemplate, false);
  assert.equal(bare.templateLink, '');
  // Dashboard Info selection reports itself for the toast.
  assert.deepEqual(plain(lib.handleDashboardFormEdit(
    'work1', 5, 2, 'Introduction')),
    { ok: true, infoSelected: 'Introduction' });
});

test('getSendEditorState preloads approved Info pick + layout; prepareEmail layout edits send-only', () => {
  const { env, lib } = workingSetup(null, ['Brand 1']);
  env.write('work1', 'Action Dashboard', 41, 1, [[
    'BRAN-1001', 'Brand 1', 'Salon A', 'Ada', '5550100',
    'ada@example.com', 'Meta Leads']]);
  lib.getQueue('work1');
  env.sheet('work1', 'Action Dashboard').getRange(5, 2)
    .setValue('Pricing');
  lib._stampApproved_(lib._ss_('work1'), 'Brand 1', 'Pricing',
    true);
  const st = plain(lib.getSendEditorState('work1'));
  assert.equal(st.brand, 'Brand 1');
  assert.equal(st.selectedKey, 'Pricing');
  assert.equal(st.approved, true);
  assert.equal(st.lead['Company Name'], 'Salon A');
  assert.deepEqual(st.templatesByBrand['Brand 1'], ['Pricing'],
    'approved only in send editor');
  const layout = {
    brandColor: '#123456', footerColor: '#eeeeee',
    dividers: true, heroEnabled: false, titleEnabled: true,
    titleText: 'Hello [SALON_NAME]',
    rows: [{ left: { type: 'text',
                      content: 'Edited for this send' },
             right: { type: 'image',
                      content: 'https://example.com/x.jpg' } }],
    ctaEnabled: true, ctaText: 'Book', ctaLink: '[BOOKING_LINK]',
    footerType: 'designed' };
  const draft = plain(lib.prepareEmail('work1', 'Brand 1',
    'Pricing', st.lead, { layout, addedText: 'One more line' }));
  assert.ok(draft.htmlBody.includes('Edited for this send'));
  assert.ok(draft.htmlBody.includes('Hello Salon A'),
    'placeholders filled for the lead');
  assert.ok(draft.htmlBody.includes('One more line'));
  assert.ok(draft.htmlBody.includes('mso') ||
    draft.htmlBody.includes('MSO') ||
    draft.htmlBody.includes('role="presentation"'),
    'Outlook-safe table layout preserved');
  assert.ok(draft.htmlBytes > 0 && draft.sizeWarning === '');
  const untouched = plain(lib.prepareEmail('work1', 'Brand 1',
    'Pricing', st.lead));
  assert.ok(!untouched.htmlBody.includes('Edited for this send'),
    'layout edits never save back to the template');
});

test('handleDashboardFormEdit follow-up pick generates date/time', () => {
  const { env, lib } = workingSetup(null, ['Brand 1']);
  env.write('work1', 'Action Dashboard', 41, 1, [[
    'BRAN-1001', 'Brand 1', 'Salon A', 'Ada', '5550100',
    'ada@example.com', 'Meta Leads']]);
  lib.getQueue('work1');
  const before = Date.now();
  const res = plain(lib.handleDashboardFormEdit(
    'work1', 5, 3, 'Callback in 1 week'));
  const when = new Date(res.followUpDate).getTime();
  assert.ok(when >= before + 167.9 * 3600000, 'at least one week');
  const whenDate = new Date(when);
  assert.ok(whenDate.getHours() >= 9 && whenDate.getHours() < 17,
    'inside working hours, not 1am');
  const cell = env.cell('work1', 'Action Dashboard', 'D5');
  assert.equal(typeof cell.getTime, 'function');
  const dash = env.sheet('work1', 'Action Dashboard');
  assert.equal(dash.metaAt(5, 4).numberFormat,
    'yyyy-mm-dd h:mm AM/PM');
  const item = plain(lib.getQueue('work1')).items[0];
  assert.equal(item['Follow-up'], 'Callback in 1 week');
  assert.ok(item['Follow-up date/time']);
  // Call time cell is time-formatted, not date.
  lib.logCallTime('work1');
  assert.equal(dash.metaAt(5, 1).numberFormat, 'h:mm:ss AM/PM');
});

test('_layoutHalf_/buildTemplateHtml section grid, colours, footer toggle', () => {
  const { lib } = setup();
  // Luke, Dec 29: no width margins — image flush edge to
  // edge, only text inset 20px at the edge (12px inner gutter).
  assert.match(lib._layoutHalf_({ type: 'image',
    content: 'https://x.example/a.jpg' }, 'right'),
    /width="50%".*padding:24px 0 24px;.*max-width:50%.*width="320".*width:100%;max-width:100%;height:auto/);
  assert.match(lib._layoutHalf_({ type: 'text', content: 'Hi' },
    'left'),
    /mscrm-stack-text.*width="50%".*padding:24px 12px 24px 20px.*max-width:50%.*overflow-wrap:break-word/);
  assert.match(lib._layoutHalf_({ type: 'text', content: 'Hi' },
    'full'), /padding:24px 20px 24px;/);
  const html = lib.buildTemplateHtml('Brand 1', 'Introduction', {
    brandColor: '#112233', footerColor: '#445566', dividers: true,
    heroEnabled: true, heroImage: 'https://x.example/hero.jpg',
    titleEnabled: true, titleText: 'Welcome in',
    section2: { left: { type: 'text', content: 'Left words' },
      right: { type: 'image', content: 'https://x.example/r.jpg' } },
    section3: { left: { type: 'image',
        content: 'https://x.example/l.jpg' },
      right: { type: 'text', content: 'Right words' } },
    ctaEnabled: true, ctaText: 'Book now', ctaLink: '',
    footerType: 'image', footerImage: 'https://x.example/sig.jpg',
  });
  assert.match(html, /hero\.jpg/);
  assert.match(html, /Welcome in/);
  assert.match(html, /Left words/);
  assert.match(html, /style="padding:0;">.*Left words/s,
    'row full width, no edge margin');
  assert.ok(!html.includes('36px'), 'no 36px width margin anywhere');
  assert.match(html, /padding:0;"><hr/,
    'divider line full width');
  assert.ok(!html.includes('image full-bleed'));
  // Each half stays selectable text-or-image (Luke, Dec 24):
  // section2 text|image and section3 image|text both render
  // full-width halves; nothing hard-codes which side is which.
  assert.match(html, /Left words[\s\S]*r\.jpg/);
  assert.match(html, /l\.jpg[\s\S]*Right words/);
  const flipped = lib.buildTemplateHtml('Brand 1', 'X', {
    section2: { left: { type: 'image',
        content: 'https://x.example/a.jpg' },
      right: { type: 'image',
        content: 'https://x.example/b.jpg' } },
    section3: { left: { type: 'text', content: 'Words A' },
      right: { type: 'text', content: 'Words B' } },
    footerType: 'text', footerText: 'F',
  });
  assert.match(flipped, /a\.jpg[\s\S]*b\.jpg/);
  assert.match(flipped, /Words A[\s\S]*Words B/);
  assert.match(html, /border-top:3px solid #112233/);
  assert.match(html, /Book now/);
  assert.match(html, /\[BOOKING_LINK\]/);
  assert.match(html, /background-color:#445566.*sig\.jpg/s);
  const textFooter = lib.buildTemplateHtml('Brand 1', 'Pricing', {
    footerType: 'text', footerColor: '#aabbcc',
    footerText: '[SENDER_NAME]',
  });
  assert.match(textFooter, /background-color:#aabbcc/);
  assert.match(textFooter, /\[SENDER_NAME\]/);
});

test('createTemplateFromLayout/_templateFile_/getTemplateImages/removeTemplateImage', () => {
  const { env, lib } = workingSetup(null, ['Brand 1']);
  const res = plain(lib.createTemplateFromLayout('work1',
    'Brand 1', 'Introduction', {
      heroEnabled: true, heroImage: 'https://x.example/hero.jpg',
      titleEnabled: true, titleText: 'Hello',
      footerType: 'text', footerColor: '#eeeeee',
    }));
  assert.equal(res.ok, true);
  assert.match(res.link, /^https:\/\/drive\.example\.com\//);
  const files = [...env.driveFiles.values()].filter((f) =>
    f.name === 'Introduction - Brand 1.html');
  assert.equal(files.length, 1);
  assert.equal(files[0].folder,
    'MS-CRM Email Templates/Brand 1');
  assert.ok(lib._templateFile_('work1', 'Brand 1', 'Introduction'));
  assert.deepEqual(plain(lib.getTemplateImages(
    'work1', 'Brand 1', 'Introduction')),
    ['https://x.example/hero.jpg']);
  assert.deepEqual(plain(lib.removeTemplateImage(
    'work1', 'Brand 1', 'Introduction',
    'https://x.example/hero.jpg')), { ok: true });
  assert.deepEqual(plain(lib.getTemplateImages(
    'work1', 'Brand 1', 'Introduction')), []);
  // Editor preview uses the layout-built template.
  const draft = plain(lib.prepareEmail('work1', 'Brand 1',
    'Introduction', { 'Company Name': 'Salon A',
      Email: 'ada@example.com' }));
  assert.equal(draft.hasTemplate, true);
  assert.match(draft.htmlBody, /Hello/);
  // Save template and send (Luke, Dec 27): re-saving the grid
  // writes the subject and preserves the Approved stamp.
  lib.createTemplateFromLayout('work1', 'Brand 1',
    'Introduction', { heroEnabled: true,
      heroImage: 'https://x.example/hero2.jpg',
      titleEnabled: true, titleText: 'Hello again',
      footerType: 'text', footerColor: '#eeeeee',
      subject: 'New subject [SALON_NAME]', approved: true });
  const row = lib.templateRowFor('work1', 'Brand 1',
    'Introduction');
  assert.equal(row.subject, 'New subject [SALON_NAME]');
  assert.equal(row.approved, true);
  assert.deepEqual(plain(lib.getTemplateImages(
    'work1', 'Brand 1', 'Introduction')),
    ['https://x.example/hero2.jpg']);
});

test('_inlineDriveImages_ embeds Drive images as cid, leaves web URLs', () => {
  const { env, lib } = workingSetup(null, ['Brand 1']);
  const folder = lib._driveFolder_('MS-CRM Email Templates');
  const sig = folder.createFile('sig.jpg', 'JPEGDATA',
    'image/jpeg');
  const html = '<img src="https://drive.google.com/file/d/' +
    sig.getId() + '/view?usp=sharing">' +
    '<img src="https://example.com/web.jpg">';
  const out = lib._inlineDriveImages_(html);
  assert.match(out.html, /src="cid:mscrmImage1"/);
  assert.match(out.html, /example\.com\/web\.jpg/);
  assert.deepEqual(Object.keys(out.inlineImages),
    ['mscrmImage1']);
  // Send path carries inlineImages through to Gmail.
  lib.createTemplateFromLayout('work1', 'Brand 1',
    'Introduction', {
      heroEnabled: false, titleEnabled: true,
      titleText: 'Hello', footerType: 'image',
      footerImage: 'https://drive.google.com/file/d/' +
        sig.getId() + '/view',
      footerColor: '#eeeeee', approved: true,
    });
  const res = plain(lib.sendEmail('work1', 'Brand 1',
    'Introduction', { 'Company Name': 'Salon A',
      Email: 'ada@example.com' }, 'tok-inline'));
  assert.equal(res.ok, true);
  const sent = env.sentMail[env.sentMail.length - 1];
  assert.match(sent.options.htmlBody, /cid:mscrmImage1/);
  assert.deepEqual(Object.keys(sent.options.inlineImages),
    ['mscrmImage1']);
});

test('listDriveImages lists Drive image files for the picker', () => {
  const { lib } = workingSetup(null, ['Brand 1']);
  const folder = lib._driveFolder_('Pics');
  folder.createFile('banner.jpg', 'JPEG', 'image/jpeg');
  folder.createFile('logo.png', 'PNG', 'image/png');
  folder.createFile('notes.html', 'HTML', 'text/html');
  const imgs = plain(lib.listDriveImages());
  const names = imgs.map((i) => i.name).sort();
  assert.deepEqual(names, ['banner.jpg', 'logo.png']);
  assert.match(imgs[0].url,
    /^https:\/\/drive\.google\.com\/file\/d\//);
  assert.match(imgs[0].thumbnail, /thumbnail\?id=/);
});

test('buildFooterHtml/saveFooterDesign/getFooterDesign + template marker', () => {
  const { env, lib } = workingSetup(null, ['Brand 1']);
  lib.setSetting('work1', 'USER_FULLNAME', 'Owner One');
  const state = plain(lib.getFooterDesign('work1', ''));
  assert.equal(state.brand, 'Brand 1');
  assert.equal(state.design.name, 'Owner One');
  assert.equal(state.hasFooter, false);
  const design = { name: 'Owner One', title: 'Sales',
    company: 'Company One', phone: '555-0199',
    email: 'owner@example.com', website: 'https://example.com',
    image: 'https://example.com/logo.jpg', layout: 'image-left',
    backgroundColor: '#112233', textColor: '#ffffff',
    brandColor: '#445566', brandLine: true };
  assert.match(lib.buildFooterHtml(design),
    /background-color:#112233;border-top:4px solid #445566/);
  const res = plain(lib.saveFooterDesign('work1', 'Brand 1',
    design));
  assert.equal(res.ok, true);
  const files = [...env.driveFiles.values()].filter((f) =>
    f.name === 'Brand 1 Footer - Owner One.html');
  assert.equal(files.length, 1);
  assert.equal(plain(lib.getFooterDesign('work1', 'Brand 1'))
    .hasFooter, true);
  // Template referencing the designed footer picks it up live.
  lib.createTemplateFromLayout('work1', 'Brand 1',
    'Introduction', { titleEnabled: true, titleText: 'Hi',
      footerType: 'designed' });
  const draft = plain(lib.prepareEmail('work1', 'Brand 1',
    'Introduction', { 'Company Name': 'Salon A',
      Email: 'ada@example.com' }));
  assert.match(draft.htmlBody, /Owner One/);
  assert.match(draft.htmlBody, /background-color:#112233/);
  // Footer edit propagates without touching the template.
  design.phone = '555-9999';
  lib.saveFooterDesign('work1', 'Brand 1', design);
  const draft2 = plain(lib.prepareEmail('work1', 'Brand 1',
    'Introduction', { 'Company Name': 'Salon A',
      Email: 'ada@example.com' }));
  assert.match(draft2.htmlBody, /555-9999/);
});

test('added text inserts below title header; footer fallback preview', () => {
  const { lib } = workingSetup(null, ['Brand 1']);
  lib.setSetting('work1', 'USER_FULLNAME', 'Owner One');
  lib.setSetting('work1', 'USER_COMPANY', 'Company One');
  lib.createTemplateFromLayout('work1', 'Brand 1',
    'Introduction', {
      heroEnabled: true, heroImage: 'https://x.example/hero.jpg',
      titleEnabled: true, titleText: 'The Title',
      section2: { left: { type: 'image',
          content: 'https://x.example/s2.jpg' },
        right: { type: 'text', content: 'Section two words' } },
      footerType: 'designed',
    });
  const draft = plain(lib.prepareEmail('work1', 'Brand 1',
    'Introduction', { 'Company Name': 'Salon A',
      Email: 'ada@example.com' }, { addedText: 'Made from Nature' }));
  const addedAt = draft.htmlBody.indexOf('Made from Nature');
  assert.ok(addedAt > draft.htmlBody.indexOf('The Title'));
  assert.ok(addedAt < draft.htmlBody.indexOf('Section two words'),
    'added text below header, before section 2');
  // No designed footer saved: default footer shows in preview.
  assert.equal(draft.hasFooter, false);
  assert.match(draft.htmlBody, /Owner One/);
  assert.match(draft.htmlBody, /Company One/);
});

test('_placeholderValues_ fills from lead and settings', () => {
  const { lib } = workingSetup(null, ['Brand 1']);
  lib.setSetting('work1', 'USER_FULLNAME', 'Owner One');
  lib.setSetting('work1', 'USER_MOBILE', '555-0199');
  const values = plain(lib._placeholderValues_('work1', 'Brand 1',
    { 'Customer Name': 'Ada Lovelace', 'Company Name': 'Salon A' },
    lib.getSettings('work1')));
  assert.equal(values.BRAND, 'Brand 1');
  assert.equal(values.FIRST_NAME, 'Ada');
  assert.equal(values.SALON_NAME, 'Salon A');
  assert.equal(values.SENDER_NAME, 'Owner One');
  assert.equal(values.SENDER_PHONE, '555-0199');
  assert.equal(values.SENDER_EMAIL, 'owner@example.com');
});

test('_reversePlaceholders_ restores tokens longest value first', () => {
  const { lib } = setup();
  const out = lib._reversePlaceholders_(
    'Hi Ada at Salon A, from Owner One (Owner). Call 5.',
    { FIRST_NAME: 'Ada', SALON_NAME: 'Salon A',
      SENDER_NAME: 'Owner One', COMPANY_NAME: 'Owner',
      SENDER_PHONE: '5', TAGLINE: '' });
  assert.equal(out,
    'Hi [FIRST_NAME] at [SALON_NAME], from [SENDER_NAME] ' +
    '([COMPANY_NAME]). Call 5.',
    'longer value wins; blank/single-char values skipped');
});

test('_stripFooterTail_ cuts only an exact footer tail', () => {
  const { lib } = setup();
  const cut = plain(lib._stripFooterTail_(
    'Body words here.\n\nOwner One\nCompany One',
    'Owner One Company One'));
  assert.equal(cut.stripped, true);
  assert.equal(cut.text, 'Body words here.');
  const kept = plain(lib._stripFooterTail_(
    'Body words here.\n\nSomeone Else', 'Owner One Company One'));
  assert.equal(kept.stripped, false);
  assert.match(kept.text, /Someone Else/);
});

test('saveTemplateEdits writes subject + body into the template', () => {
  const { env, lib } = workingSetup(null, ['Brand 1']);
  lib.setSetting('work1', 'USER_FULLNAME', 'Owner One');
  lib.setSetting('work1', 'USER_COMPANY', 'Company One');
  lib.setSetting('work1', 'USER_MOBILE', '555-0199');
  lib.setSetting('work1', 'USER_EMAIL', 'owner@example.com');
  const fileId = 'savetemplatefileid123456789';
  env.addDriveFile(fileId,
    '<html><body><table>' +
    '<tr><td><img src="hero.jpg"></td></tr>' +
    '<tr><td><h1>Introduction</h1></td></tr>' +
    '<tr><td><p>Old words for [SALON_NAME].</p>' +
    '<img src="body.jpg"></td></tr>' +
    '<!--MSCRM_FOOTER:Brand 1-->' +
    '</table></body></html>');
  const settings = env.sheet('work1', 'Settings');
  const grid = env.grid('work1', 'Settings');
  const rowIdx = grid.findIndex((r) =>
    r[22] === 'Brand 1' && r[23] === 'Introduction') + 1;
  settings.getRange(rowIdx, 25)
    .setValue('https://drive.google.com/file/d/' + fileId + '/view');
  const lead = { 'Customer Name': 'Ada Lovelace',
    'Company Name': 'Salon A', Email: 'ada@example.com' };
  const loaded = plain(lib.prepareEmail(
    'work1', 'Brand 1', 'Introduction', lead));
  assert.match(loaded.editableText, /Old words for Salon A/);
  assert.match(loaded.editableText, /Owner One/,
    'default footer rendered into editable text');
  const res = plain(lib.saveTemplateEdits('work1', 'Brand 1',
    'Introduction', 'New subject for Salon A',
    'New words for Salon A, from Owner One.\n\n' +
    loaded.editableText.split('\n\n').slice(-1)[0],
    lead));
  assert.equal(res.ok, true, res.message);
  assert.equal(res.subject, 'New subject for [SALON_NAME]');
  assert.equal(res.imagesDropped, 1, 'body image reported');
  assert.equal(res.footerMarkerKept, true);
  const saved = env.driveFiles.get(fileId).content;
  assert.match(saved, /hero\.jpg/, 'header preserved verbatim');
  assert.match(saved, /New words for \[SALON_NAME\], from \[SENDER_NAME\]\./);
  assert.ok(!saved.includes('Old words'));
  assert.ok(!saved.includes('body.jpg'));
  assert.ok(saved.includes('<!--MSCRM_FOOTER:Brand 1-->'),
    'footer marker kept, not baked in');
  assert.equal((saved.match(/Owner One/g) || []).length, 0,
    'footer tail stripped, sender tokenised');
  assert.equal(env.grid('work1', 'Settings')[rowIdx - 1][25],
    'New subject for [SALON_NAME]', 'subject row updated');
  // Reloading shows the saved wording, filled for the lead.
  const again = plain(lib.prepareEmail(
    'work1', 'Brand 1', 'Introduction', lead));
  assert.match(again.editableText, /New words for Salon A/);
  assert.equal(again.subject, 'New subject for Salon A');
  // Saving the identical text writes nothing.
  const noop = plain(lib.saveTemplateEdits('work1', 'Brand 1',
    'Introduction', again.subject, again.editableText, lead));
  assert.equal(noop.ok, true);
  assert.equal(noop.unchanged, true);
  assert.equal(env.driveFiles.get(fileId).content, saved);
});

test('saveTemplateEdits refuses blank text and unlinked templates', () => {
  const { env, lib } = workingSetup(null, ['Brand 1']);
  const lead = { 'Company Name': 'Salon A',
    Email: 'ada@example.com' };
  const blank = plain(lib.saveTemplateEdits('work1', 'Brand 1',
    'Introduction', 'Subject', '   ', lead));
  assert.equal(blank.ok, false);
  assert.match(blank.message, /blank/);
  const unlinked = plain(lib.saveTemplateEdits('work1', 'Brand 9',
    'Introduction', 'Subject', 'Some words.', lead));
  assert.equal(unlinked.ok, false);
  assert.match(unlinked.message, /No template file is linked/);
  assert.equal(env.sentMail.length, 0, 'saving never sends');
});

test('listCallToActions seeds default; saveCallToAction expands per brand', () => {
  const { env, lib } = workingSetup(null, ['Brand 1', 'Brand 2']);
  // Default seeded so Send email works out of the box.
  assert.deepEqual(plain(lib.listCallToActions('work1', 'Brand 1')),
    [{ title: 'Book a call', text: 'Book a call',
       link: '[BOOKING_LINK]', color: '#4a5568' }]);
  // Expandable: website CTA alongside booking, per brand.
  const added = plain(lib.saveCallToAction('work1', 'Brand 1',
    { title: 'See the range', text: 'See the range',
      link: 'https://example.com/range', color: '#123456' }, ''));
  assert.equal(added.ok, true, added.message);
  assert.deepEqual(added.ctas.map((c) => c.title),
    ['Book a call', 'See the range']);
  assert.deepEqual(
    plain(lib.listCallToActions('work1', 'Brand 2'))
      .map((c) => c.title),
    ['Book a call'], 'other brand has only its own default');
  // Settings table AK:AO holds the rows.
  const grid = env.grid('work1', 'Settings');
  assert.deepEqual(grid[0].slice(36, 41),
    ['CTA Brand', 'CTA Title', 'Button Text', 'Link', 'Colour']);
  assert.ok(grid.some((r) => r[36] === 'Brand 1' &&
    r[37] === 'See the range' &&
    r[39] === 'https://example.com/range'));
  // Duplicate title refused, never silently overwritten.
  const clash = plain(lib.saveCallToAction('work1', 'Brand 1',
    { title: 'see the range', text: 'Other',
      link: 'https://example.com/x', color: '#000000' }, ''));
  assert.equal(clash.ok, false);
  assert.match(clash.message, /already exists/);
  // Blank fields refused with plain reasons.
  assert.match(plain(lib.saveCallToAction('work1', 'Brand 1',
    { title: '', text: 'x', link: 'y', color: '' }, '')).message,
    /title/);
  assert.match(plain(lib.saveCallToAction('work1', 'Brand 1',
    { title: 'T', text: '', link: 'y', color: '' }, '')).message,
    /Button text/);
  assert.match(plain(lib.saveCallToAction('work1', 'Brand 1',
    { title: 'T', text: 'x', link: '', color: '' }, '')).message,
    /Link is blank/);
  // Rename edits the same row; bad colour falls back.
  const renamed = plain(lib.saveCallToAction('work1', 'Brand 1',
    { title: 'Shop the range', text: 'Shop now',
      link: 'https://example.com/shop', color: 'red' },
    'See the range'));
  assert.equal(renamed.ok, true, renamed.message);
  assert.deepEqual(renamed.ctas.map((c) => c.title),
    ['Book a call', 'Shop the range']);
  assert.equal(renamed.ctas[1].color, '#4a5568');
  // _ctaRows_ reads the table back with row numbers.
  const rows = plain(lib._ctaRows_(env.sheet('work1', 'Settings')));
  assert.ok(rows.some((r) => r.title === 'Shop the range' &&
    r.row >= 2));
});

test('deleteCallToAction/getCallToActionState remove and report', () => {
  const { lib } = workingSetup(null, ['Brand 1']);
  lib.saveCallToAction('work1', 'Brand 1',
    { title: 'Pricing', text: 'See pricing',
      link: 'https://example.com/pricing', color: '#123456' }, '');
  const state = plain(lib.getCallToActionState('work1', 'Brand 1'));
  assert.deepEqual(state.brands, ['Brand 1']);
  assert.equal(state.brand, 'Brand 1');
  assert.deepEqual(state.ctas.map((c) => c.title),
    ['Book a call', 'Pricing']);
  const gone = plain(lib.deleteCallToAction(
    'work1', 'Brand 1', 'Pricing'));
  assert.equal(gone.ok, true, gone.message);
  assert.deepEqual(gone.ctas.map((c) => c.title), ['Book a call']);
  const missing = plain(lib.deleteCallToAction(
    'work1', 'Brand 1', 'Pricing'));
  assert.equal(missing.ok, false);
  assert.match(missing.message, /nothing deleted/);
  // Deleting the last one re-seeds the default on next list, so
  // Send email always has a call to action to offer.
  lib.deleteCallToAction('work1', 'Brand 1', 'Book a call');
  assert.deepEqual(
    plain(lib.listCallToActions('work1', 'Brand 1'))
      .map((c) => c.title),
    ['Book a call']);
});

test('_ctaHtml_/_insertCtaHtml_ render button above footer', () => {
  const { lib } = setup();
  const html = lib._ctaHtml_(
    { title: 'Book a call', text: 'Book <now>',
      link: '[BOOKING_LINK]', color: '#123456' },
    { BOOKING_LINK: 'https://example.com/book?a=1&b=2' });
  assert.match(html, /background-color:#123456/);
  assert.match(html, /Book &lt;now&gt;/, 'button text escaped');
  assert.match(html, /href="https:\/\/example\.com\/book\?a=1&amp;b=2"/,
    'booking placeholder resolved');
  const withMarker = lib._insertCtaHtml_(
    '<table><tr><td>Body</td></tr><!--MSCRM_CTA_HERE-->' +
    '<tr><td>Footer</td></tr></table>', html);
  assert.ok(withMarker.indexOf('Book') <
    withMarker.indexOf('Footer'), 'button above footer');
  assert.ok(!withMarker.includes('MSCRM_CTA_HERE'));
  const noMarker = lib._insertCtaHtml_(
    '<table><tr><td>Body</td></tr></table>', html);
  assert.ok(noMarker.indexOf('Book') >
    noMarker.indexOf('Body'), 'appended at body end');
  const bare = lib._insertCtaHtml_('<p>Body</p>', html);
  assert.match(bare, /<table/, 'bare body wrapped in a table');
});

test('prepareEmail ctaTitle renders chosen CTA; None/unknown add none', () => {
  const { env, lib } = workingSetup(null, ['Brand 1']);
  lib.setSetting('work1', 'BOOKING_LINK',
    'https://example.com/book');
  lib.saveCallToAction('work1', 'Brand 1',
    { title: 'See the range', text: 'See the range',
      link: 'https://example.com/range', color: '#123456' }, '');
  const lead = { 'Company Name': 'Salon A',
    Email: 'ada@example.com' };
  const booked = plain(lib.prepareEmail('work1', 'Brand 1',
    'Introduction', lead, { ctaTitle: 'Book a call' }));
  assert.match(booked.htmlBody,
    /href="https:\/\/example\.com\/book"/);
  assert.ok(!booked.htmlBody.includes('MSCRM_CTA_HERE'),
    'marker never leaks into the email');
  const ranged = plain(lib.prepareEmail('work1', 'Brand 1',
    'Introduction', lead, { ctaTitle: 'See the range' }));
  assert.match(ranged.htmlBody,
    /href="https:\/\/example\.com\/range"/);
  assert.match(ranged.htmlBody, /background-color:#123456/);
  const none = plain(lib.prepareEmail('work1', 'Brand 1',
    'Introduction', lead, { ctaTitle: 'None' }));
  assert.ok(!none.htmlBody.includes('example.com/range'));
  assert.ok(!none.htmlBody.includes('MSCRM_CTA_HERE'));
  const unknown = plain(lib.prepareEmail('work1', 'Brand 1',
    'Introduction', lead, { ctaTitle: 'No such CTA' }));
  assert.ok(!unknown.htmlBody.includes('example.com/range'),
    'unknown title guesses nothing');
  // Send path carries the chosen CTA and stays duplicate-guarded.
  lib._stampApproved_(lib._ss_('work1'), 'Brand 1',
    'Introduction', true);
  const sent = plain(lib.sendEmail('work1', 'Brand 1',
    'Introduction', lead, 'tok-cta-1',
    { ctaTitle: 'See the range' }));
  assert.equal(sent.ok, true);
  assert.match(env.sentMail[0].options.htmlBody,
    /example\.com\/range/);
});

test('templateTitlesFor/getTemplateForEdit/_rawEditableText_ expandable titles', () => {
  const { lib } = workingSetup(null, ['Brand 1', 'Brand 2']);
  assert.equal(lib.templateTitlesFor('work1', 'Brand 1').length,
    0, 'nothing approved to start');
  // Creating a titled template registers it for that brand only.
  lib.createTemplateFromLayout('work1', 'Brand 1', 'Spring Promo',
    { heroEnabled: true, titleEnabled: true,
      titleText: 'Spring', footerType: 'designed',
      section2: { left: { type: 'text',
        content: 'Spring words for [SALON_NAME].' },
        right: { type: 'text', content: 'More spring.' } } });
  assert.deepEqual(plain(lib.templateTitlesFor('work1',
    'Brand 1')), [], 'created but unapproved: not offered');
  lib._stampApproved_(lib._ss_('work1'), 'Brand 1',
    'Spring Promo', true);
  const titles = plain(lib.templateTitlesFor('work1', 'Brand 1'));
  assert.deepEqual(titles, ['Spring Promo'],
    'approved title joins the dropdown list');
  assert.equal(lib.templateTitlesFor('work1', 'Brand 2').length,
    0, 'other brand unchanged');
  // Dialogue state feeds per-brand template + CTA dropdowns.
  const st = plain(lib.getEmailDialogueState('work1'));
  assert.ok(st.templatesByBrand['Brand 1']
    .includes('Spring Promo'));
  assert.deepEqual(st.ctasByBrand['Brand 1'], ['Book a call']);
  assert.ok(st.templateKeys.includes('Spring Promo'));
  // Designer opens raw text: placeholders unfilled, footer
  // marker removed, subject as saved.
  const edit = plain(lib.getTemplateForEdit(
    'work1', 'Brand 1', 'Spring Promo'));
  assert.equal(edit.hasTemplate, true);
  assert.ok(edit.templateLink);
  assert.ok(!edit.editableText.includes('MSCRM_FOOTER'));
  const raw = lib._rawEditableText_(
    '<table><tr><td><img src="h.jpg"></td></tr>' +
    '<tr><td><p>Hi [SALON_NAME]</p></td></tr>' +
    '<!--MSCRM_FOOTER:Brand 1--></table>');
  assert.match(raw, /Hi \[SALON_NAME\]/);
  // Saving untouched raw text is a no-op (never rebuilds).
  const noop = plain(lib.saveTemplateEdits('work1', 'Brand 1',
    'Spring Promo', edit.subject, edit.editableText, {}));
  assert.equal(noop.ok, true, noop.message);
  assert.equal(noop.unchanged, true);
  // Unlinked title reports itself plainly.
  const bare = plain(lib.getTemplateForEdit(
    'work1', 'Brand 9', 'Nope'));
  assert.equal(bare.hasTemplate, false);
  assert.equal(bare.editableText, '');
});

test('getTemplateDesignerState light: one Settings read, no seeding', () => {
  const { env, lib, ss } = workingSetup(null,
    ['Brand 1', 'Brand 2']);
  // A registered extra title for Brand 1 only.
  env.write('work1', 'Settings', 60, 23,
    [['Brand 1', 'Spring Promo', 'https://example.com/t', 'Hi']]);
  // Count Settings range reads: the designer state must be a
  // single read, with no queue/ensure/seeding side effects.
  const settings = env.sheet('work1', 'Settings');
  const origGetRange = settings.getRange.bind(settings);
  let reads = 0;
  settings.getRange = (...args) => { reads++; return origGetRange(...args); };
  const st = plain(lib.getTemplateDesignerState('work1'));
  settings.getRange = origGetRange;
  assert.equal(reads, 1, 'single Settings read');
  assert.deepEqual(st.brands, ['Brand 1', 'Brand 2']);
  assert.equal(st.brand, 'Brand 1', 'first brand selected on open');
  assert.equal(st.selectedKey, 'Introduction');
  assert.ok(st.templatesByBrand['Brand 1'].includes('Spring Promo'));
  assert.ok(!st.templatesByBrand['Brand 2'].includes('Spring Promo'));
  // No CTA default seeded by the designer read path.
  const grid = env.grid('work1', 'Settings');
  assert.ok(!grid.some((r) => r[37] === 'Book a call'),
    'designer state seeds nothing');
  // Helpers derive everything from the one grid.
  const g = lib._settingsGrid_(ss);
  const lists = plain(lib._emailListsFromGrid_(g));
  assert.deepEqual(lists.brands, ['Brand 1', 'Brand 2']);
  assert.equal(lists.templateLinks['Brand 1|Spring Promo'],
    'https://example.com/t');
  const dropdowns = plain(lib._listsFromGrid_(g));
  assert.ok(dropdowns.status.length > 0);
  assert.ok(dropdowns.info.includes('Introduction'));
  // Seeding happens only where Send/queue need a default, once.
  const seeded = plain(lib._seedMissingDefaultCtas_(ss, lists));
  assert.deepEqual(seeded['Brand 1'], ['Book a call']);
  assert.deepEqual(seeded['Brand 2'], ['Book a call']);
  const again = plain(lib._emailListsFromGrid_(
    lib._settingsGrid_(ss)));
  assert.deepEqual(again.ctasByBrand['Brand 1'], ['Book a call']);
  // Queue items split out for the Send dialogue lead.
  assert.deepEqual(plain(lib._queueItems_(ss)), []);
});

test('_layoutRows_/parseTemplateLayout repeatable rows, legacy fallback', () => {
  const { lib } = setup();
  const row = (t) => ({ left: { type: 'text', content: t },
    right: { type: 'image', content: 'https://x.example/i.jpg' } });
  assert.equal(lib._layoutRows_({ rows: [row('A'), row('B'),
    row('C')] }).length, 3);
  assert.equal(lib._layoutRows_({ section2: row('A'),
    section3: row('B') }).length, 2);
  assert.deepEqual(plain(lib._layoutRows_({})), []);
  // Rows render in order between title and CTA, halves selectable.
  const html = lib.buildTemplateHtml('Brand 1', 'Promo', {
    titleEnabled: true, titleText: 'Top',
    rows: [row('RowOne'),
      { left: { type: 'image',
          content: 'https://x.example/l.jpg' },
        right: { type: 'text', content: 'RowTwo' } },
      row('RowThree')],
    ctaEnabled: true, ctaText: 'Go', footerType: 'text',
    footerText: 'F',
  });
  assert.match(html, /Top[\s\S]*RowOne[\s\S]*RowTwo[\s\S]*RowThree[\s\S]*Go/);
  // Embedded layout restores every row on reopen.
  const restored = plain(lib.parseTemplateLayout(html));
  assert.equal(restored.rows.length, 3);
  assert.equal(restored.rows[1].right.content, 'RowTwo');
  assert.equal(lib.parseTemplateLayout('<html>old</html>'), null);
  assert.equal(lib.parseTemplateLayout(
    '<!--MSCRM_LAYOUT:not%20json-->'), null);
  // Full-width rows (Luke, Dec 28): one block across the email,
  // text or image; halves rows and legacy layouts unchanged.
  const fw = lib.buildTemplateHtml('Brand 1', 'Promo', {
    rows: [
      { mode: 'full',
        full: { type: 'text', content: 'WideWords' },
        left: { type: 'text', content: 'HiddenLeft' },
        right: { type: 'text', content: 'HiddenRight' } },
      { mode: 'full',
        full: { type: 'image',
          content: 'https://x.example/wide.jpg' },
        left: { type: 'text', content: 'L' },
        right: { type: 'text', content: 'R' } },
      row('HalvesStillWork')],
    footerType: 'text', footerText: 'F',
  });
  assert.match(fw, /width="100%"[^>]*max-width:100%;[\s\S]*?>WideWords</);
  assert.match(fw, /wide\.jpg" alt="" width="640"/);
  assert.ok(!fw.includes('>HiddenLeft<'));
  assert.match(fw, /HalvesStillWork/);
  assert.match(fw, /@media only screen and \(max-width:620px\)/);
  assert.match(fw, /<!--\[if mso\]>/);
  // Row background colour (Luke, Dec 28): whole row edge to
  // edge, Outlook bgcolor + inline style, halves and full
  // width; absent/invalid = no background, old layouts same.
  const bgHtml = lib.buildTemplateHtml('Brand 1', 'Promo', {
    rows: [
      { backgroundColor: '#123abc',
        left: { type: 'text', content: 'BgHalves' },
        right: { type: 'text', content: 'R' } },
      { mode: 'full', backgroundColor: '#F3F0EA',
        full: { type: 'text', content: 'BgFull' },
        left: { type: 'text', content: 'L' },
        right: { type: 'text', content: 'R' } },
      { backgroundColor: 'red;evil',
        left: { type: 'text', content: 'NoBg' },
        right: { type: 'text', content: 'R' } },
      row('PlainRow')],
    footerType: 'text', footerText: 'F',
  });
  assert.match(bgHtml,
    /bgcolor="#123abc" style="padding:0;background-color:#123abc;"/);
  assert.match(bgHtml,
    /bgcolor="#F3F0EA" style="padding:0;background-color:#F3F0EA;"/);
  assert.ok(!bgHtml.includes('red;evil'));
  assert.equal((bgHtml.match(/bgcolor=/g) || []).length, 2);
  assert.match(bgHtml, /class="mscrm-stack"/);
  const bgRestored = plain(lib.parseTemplateLayout(bgHtml));
  assert.equal(bgRestored.rows[0].backgroundColor, '#123abc');
  assert.equal(bgRestored.rows[3].backgroundColor, undefined,
    'rows without background carry no colour — unchanged');
  const fwRestored = plain(lib.parseTemplateLayout(fw));
  assert.equal(fwRestored.rows[0].mode, 'full');
  assert.equal(fwRestored.rows[0].full.content, 'WideWords');
  assert.equal(fwRestored.rows[2].mode, undefined,
    'halves rows carry no mode — old layouts unchanged');
});

test('_emailHtmlBytes_/_emailSizeGuard_ MSO wrapper, inline-only, size block', () => {
  const { env, lib } = workingSetup(null, ['Brand 1']);
  assert.equal(lib._emailHtmlBytes_('abc'), 3);
  assert.ok(lib._emailHtmlBytes_('é') > 1);
  assert.equal(lib._emailSizeGuard_('<p>hi</p>').level, 'ok');
  assert.equal(lib._emailSizeGuard_('x'.repeat(95 * 1024)).level,
    'warning');
  const blocked = lib._emailSizeGuard_('x'.repeat(103 * 1024));
  assert.equal(blocked.level, 'blocked');
  assert.match(blocked.message, /over the 102KB/);
  assert.match(blocked.message, /fewer rows/);
  const html = lib.buildTemplateHtml('Brand 1', 'Promo', {
    heroEnabled: true, heroImage: 'https://x.example/h.jpg',
    rows: [{ left: { type: 'text', content: 'Words' },
      right: { type: 'image',
        content: 'https://x.example/r.jpg' } }],
    footerType: 'text', footerText: 'F',
  });
  // Outlook: MSO conditional fixed-width wrapper + mso props.
  assert.match(html, /<!--\[if mso\]><table[^>]*width="640"/);
  assert.match(html, /mso-table-lspace:0pt;mso-table-rspace:0pt/);
  assert.match(html, /xmlns:v="urn:schemas-microsoft-com:vml"/);
  assert.match(html, /role="presentation"[^>]*cellpadding="0"[^>]*cellspacing="0"[^>]*border="0"/);
  assert.match(html, /<img[^>]*alt="Brand 1"[^>]*width="640"/);
  // Inline CSS, plus the one mobile-stacking media query
  // (Luke, Dec 28); no flex/grid/positioning.
  assert.match(html, /@media only screen and \(max-width:620px\)/);
  assert.match(html, /class="mscrm-stack"/);
  assert.equal((html.match(/<style/g)||[]).length, 1);
  assert.ok(!/display:\s*(flex|grid)|position:/i.test(html));
  // Oversized layout blocked at save, nothing written.
  const big = lib.createTemplateFromLayout('work1', 'Brand 1',
    'Huge', { rows: [{ left: { type: 'text',
      content: 'x'.repeat(110 * 1024) },
      right: { type: 'text', content: 'y' } }],
      footerType: 'text', footerText: 'F' });
  assert.equal(big.ok, false);
  assert.match(big.message, /102KB/);
  assert.equal([...env.driveFiles.values()].filter((f) =>
    f.name === 'Huge - Brand 1.html').length, 0);
  // prepareEmail reports size; sendEmail blocks oversized.
  const draft = plain(lib.prepareEmail('work1', 'Brand 1',
    'Introduction', { Email: 'ada@example.com' }));
  assert.ok(draft.htmlBytes > 0);
  assert.equal(draft.sizeWarning, '');
});

test('_isApproved_/_stampApproved_ Approved stamp round-trip', () => {
  const { env, lib, ss } = workingSetup(null, ['Brand 1']);
  assert.equal(lib._isApproved_(true), true);
  assert.equal(lib._isApproved_('TRUE'), true);
  assert.equal(lib._isApproved_(false), false);
  assert.equal(lib._isApproved_(''), false);
  assert.equal(lib.templateRowFor('work1', 'Brand 1',
    'Pricing').approved, false,
    'existing templates start unapproved');
  const row = lib._stampApproved_(ss, 'Brand 1', 'Pricing', true);
  assert.ok(row >= 2);
  assert.equal(env.cell('work1', 'Settings', [1, 27]),
    'Approved');
  assert.equal(lib.templateRowFor('work1', 'Brand 1',
    'Pricing').approved, true);
  lib._stampApproved_(ss, 'Brand 1', 'Pricing', false);
  assert.equal(lib.templateRowFor('work1', 'Brand 1',
    'Pricing').approved, false, 'unstamp pulls it back');
  // Unknown title gets a row created for the stamp.
  lib._stampApproved_(ss, 'Brand 1', 'Brand New', true);
  assert.equal(lib.templateRowFor('work1', 'Brand 1',
    'Brand New').approved, true);
});

test('_colLetter_/_ensureInfoDropdown_/getInfoSelection QUERY dropdown', () => {
  const { env, lib, ss } = workingSetup(null, ['Brand 1']);
  assert.equal(lib._colLetter_(1), 'A');
  assert.equal(lib._colLetter_(11), 'K');
  assert.equal(lib._colLetter_(27), 'AA');
  assert.equal(lib._ensureInfoDropdown_(ss), true);
  const settings = env.sheet('work1', 'Settings');
  const formula = settings.getRange(2, 11).getFormula();
  assert.match(formula, /QUERY\(\$W\$2:\$AA\$1000/);
  assert.match(formula, /AA = TRUE/,
    'approved titles only spill into column K');
  assert.match(formula, /'Action Dashboard'!\$C\$12/,
    'brand follows the loaded lead Brand cell');
  // Idempotent: equivalent approved QUERY left untouched.
  assert.equal(lib._ensureInfoDropdown_(ss), true);
  assert.equal(settings.getRange(2, 11).getFormula(), formula);
  // Luke's original unapproved QUERY upgrades in place.
  settings.getRange(2, 11).setFormula(
    '=IF(\'Action Dashboard\'!$C$12<>"",QUERY($W$2:$X$1000,' +
    '"SELECT X WHERE W = \'"&\'Action Dashboard\'!$C$12&"\'",0),"")');
  lib._ensureInfoDropdown_(ss);
  assert.match(settings.getRange(2, 11).getFormula(),
    /AA = TRUE/);
  // Sidebar poll reads the dashboard selection.
  const dash = env.sheet('work1', 'Action Dashboard');
  dash.getRange(5, 2).setValue('Pricing');
  dash.getRange(12, 3).setValue('Brand 1');
  assert.deepEqual(plain(lib.getInfoSelection('work1')), {
    info: 'Pricing', brand: 'Brand 1', customerNumber: '',
  });
});

test('sendEmail blocks unapproved templates plainly', () => {
  const { env, lib } = workingSetup(null, ['Brand 1']);
  const res = plain(lib.sendEmail('work1', 'Brand 1', 'Pricing',
    { 'Company Name': 'Salon A', Email: 'ada@example.com' },
    'tok-unapproved'));
  assert.equal(res.ok, false);
  assert.match(res.message, /not approved for send/);
  assert.equal(env.sentMail.length, 0);
});

test('_sanitizeRichHtml_/_richTextHtml_ email-safe inline HTML', () => {
  const { lib } = setup();
  const dirty = '<p class="x" onclick="evil()">Hi ' +
    '<b style="color:#d45d00;position:fixed">there</b> ' +
    '<script>alert(1)</script>' +
    '<a href="javascript:evil()">bad</a> ' +
    '<a href="https://example.com">good</a> ' +
    '<font color="#123456" size="5">big</font> ' +
    '[SALON_NAME]</p>';
  const clean = lib._sanitizeRichHtml_(dirty);
  assert.ok(!clean.includes('script'));
  assert.ok(!clean.includes('onclick'));
  assert.ok(!clean.includes('class='));
  assert.ok(!clean.includes('position'));
  assert.ok(!clean.includes('javascript:'));
  assert.match(clean, /<b style="color:#d45d00">there<\/b>/);
  assert.match(clean, /href="https:\/\/example\.com"/);
  assert.match(clean, /font-size:22px/);
  assert.match(clean, /\[SALON_NAME\]/,
    'placeholders preserved');
  // Pasted headings keep size/weight/alignment in preview+send
  // (Luke, Dec 28: preview flattened the headline).
  const head = lib._sanitizeRichHtml_(
    '<h1 style="text-align:center">Clean from day one</h1>' +
    '<p style="text-align:center;letter-spacing:1px;' +
    'text-transform:uppercase">Not a response</p>');
  assert.match(head, /font-size:34px/);
  assert.match(head, /font-weight:700/);
  assert.match(head, /text-align:center/);
  assert.match(head, /letter-spacing:1px/);
  assert.match(head, /text-transform:uppercase/);
  assert.ok(!/<h1/.test(head), 'heading becomes styled div');
  assert.match(lib._richTextHtml_('<h2>Sub</h2>'),
    /font-size:28px/, 'heading-only content is rich');
  // Plain text still loads as escaped paragraphs.
  assert.match(lib._richTextHtml_('Plain & simple\n\nNext'),
    /Plain &amp; simple/);
  // Rich row content renders inline in the template.
  const html = lib.buildTemplateHtml('Brand 1', 'Intro', {
    titleEnabled: true,
    titleText: '<span style="color:#d45d00">Hello</span>',
    rows: [{ left: { type: 'text',
      content: '<b>Bold</b> words' },
      right: { type: 'text', content: 'Plain words' } }],
    footerType: 'text', footerText: 'Bye',
  });
  assert.match(html, /<b>Bold<\/b> words/);
  assert.match(html, /color:#d45d00">Hello/);
  // Only style block is the mobile-stacking media query.
  assert.ok(html.includes('@media only screen and ' +
    '(max-width:620px)'), 'mobile stacking media query');
  assert.match(html, /class="mscrm-stack/,
    'halves stack full-width on narrow screens');
  assert.ok(html.includes('.mscrm-stack-text{padding-left:20px'),
    'stacked text keeps its small edge inset on mobile');
  assert.ok(html.includes('<!--[if mso]>'),
    'Outlook MSO wrapper unchanged');
});

test('_removeEditorButton_ removes only the v67 button image', () => {
  // Luke, Dec 27: giant dashboard button not needed — removed
  // on open by alt-text title, owner's own images untouched.
  const lib = loadLibrary(createEnv());
  const mk = (title) => ({ title, removed: false,
    getAltTextTitle() { return this.title; },
    remove() { this.removed = true; } });
  const btn = mk('Open email editor');
  const own = mk('Team photo');
  const dash = { getImages: () => [btn, own] };
  assert.equal(lib._removeEditorButton_(dash), 1);
  assert.equal(btn.removed, true);
  assert.equal(own.removed, false);
  assert.equal(lib._removeEditorButton_({}), 0);
  assert.equal(lib._removeEditorButton_(null), 0);
});

test('v77 rich added/edited text keeps formatting, sanitized', () => {
  const { lib } = setup();
  const out = lib._wrapInsertedText_(
    '<div style="text-align:center;font-size:28px"><b>Hi</b></div>' +
    '<script>alert(1)</script>', '<table>');
  assert.ok(out.includes('text-align:center'));
  assert.ok(out.includes('font-size:28px'));
  assert.ok(!out.includes('<script'));
});

test('v78 _layoutWithBrandColors_ brand card colours load, explicit preserved', () => {
  const { lib } = workingSetup(null, ['Brand 1', 'Brand 2']);
  lib.setSetting('work1', 'BRAND_BRAND_1_PRIMARY_COLOR', '#aa1100');
  lib.setSetting('work1', 'BRAND_BRAND_1_SECONDARY_COLOR', '#bb2200');
  lib.setSetting('work1', 'BRAND_BRAND_2_PRIMARY_COLOR', '#0033cc');
  lib.setSetting('work1', 'BRAND_BRAND_2_SECONDARY_COLOR', '#ddeeff');
  // Missing colours fill from the brand card; input untouched.
  const bare = { dividers: true, footerType: 'text' };
  const filled = plain(lib._layoutWithBrandColors_(
    'work1', 'Brand 1', bare));
  assert.equal(filled.brandColor, '#aa1100');
  assert.equal(filled.secondaryColor, '#bb2200');
  assert.equal(filled.footerColor, '#bb2200');
  assert.equal(bare.brandColor, undefined, 'input not mutated');
  // Explicit template colours preserved exactly.
  const explicit = plain(lib._layoutWithBrandColors_(
    'work1', 'Brand 1', { brandColor: '#123456',
      secondaryColor: '#654321', footerColor: '#abcdef' }));
  assert.deepEqual([explicit.brandColor, explicit.secondaryColor,
    explicit.footerColor], ['#123456', '#654321', '#abcdef']);
  // Invalid colours count as missing.
  assert.equal(plain(lib._layoutWithBrandColors_(
    'work1', 'Brand 1', { brandColor: 'red' })).brandColor,
    '#aa1100');
  // Changing brand reloads that brand's colours.
  assert.equal(plain(lib._layoutWithBrandColors_(
    'work1', 'Brand 2', {})).brandColor, '#0033cc');
  // Preview/send path: layout without colours renders brand.
  const draft = plain(lib.prepareEmail('work1', 'Brand 1',
    'General Info', { Email: 'ada@example.com' },
    { layout: { dividers: true, heroEnabled: false,
        titleEnabled: true, titleText: 'Hi', rows: [],
        ctaEnabled: true, ctaText: 'Book',
        ctaLink: '[BOOKING_LINK]', footerType: 'text',
        footerText: 'Bye' } }));
  assert.ok(draft.htmlBody.includes('#aa1100'),
    'divider/button use brand primary');
  assert.ok(draft.htmlBody.includes('#bb2200'),
    'footer uses brand secondary');
  assert.ok(!draft.htmlBody.includes('#4a5568'));
  // Saved starter template (General Info) recolours its
  // system-default greys to the brand card in preview.
  const starter = plain(lib.prepareEmail('work1', 'Brand 1',
    'General Info', { Email: 'ada@example.com' }));
  assert.ok(starter.htmlBody.includes('#aa1100'),
    'starter button recoloured to brand primary');
  assert.ok(!/#4a5568/i.test(starter.htmlBody));
  // New starter files are born in brand colours.
  assert.ok(lib._templateFileContent_('Brand 1', 'Pricing',
    '#aa1100', '#bb2200').includes('background-color:#aa1100'));
  // Designer load: layout missing colours returns filled.
  lib.createTemplateFromLayout('work1', 'Brand 1', 'Custom One',
    { dividers: true, heroEnabled: false, titleEnabled: true,
      titleText: 'Hi', rows: [], footerType: 'text',
      footerText: 'Bye' });
  const edit = plain(lib.getTemplateForEdit('work1', 'Brand 1',
    'Custom One'));
  assert.equal(edit.layout.brandColor, '#aa1100');
  assert.equal(edit.layout.footerColor, '#bb2200');
});

test('v80 _isImageSource_/_cleanEmptyEmailBits_ preview matches send', () => {
  const { env, lib } = workingSetup(null, ['Brand 1']);
  assert.equal(lib._isImageSource_('https://x.example/a.jpg'), true);
  assert.equal(lib._isImageSource_('[BRAND_LOGO]'), true);
  assert.equal(lib._isImageSource_('Made from Nature, powered by science'), false);
  assert.equal(lib._isImageSource_(''), false);
  // Image half holding prose renders the words (Luke, Dec 29:
  // General Info preview blank right half).
  const half = lib._layoutHalf_(
    { type: 'image', content: 'Words beside the picture' }, 'right');
  assert.ok(half.includes('Words beside the picture'));
  assert.ok(!half.includes('<img'), 'no broken img');
  const emptyHalf = lib._layoutHalf_(
    { type: 'image', content: '' }, 'left');
  assert.ok(!emptyHalf.includes('<img'));
  // Saved-template repair in prepareEmail cleanup.
  const cleaned = lib._cleanEmptyEmailBits_(
    '<img src=""><img src="Prose trapped in src">' +
    '<a href="" style="background-color:#111">Book a call</a>' +
    '<a href="">plain</a>',
    { BOOKING_LINK: '', BRAND_LINK: '' });
  assert.ok(!cleaned.includes('src=""'));
  assert.ok(cleaned.includes('Prose trapped in src'));
  assert.ok(!cleaned.includes('href=""'), 'no dead links');
  assert.ok(cleaned.includes('<span'), 'button plainly not a link');
  const linked = lib._cleanEmptyEmailBits_(
    '<a href="">Book</a>',
    { BOOKING_LINK: 'https://example.com/book', BRAND_LINK: '' });
  assert.ok(linked.includes('href="https://example.com/book"'),
    'empty CTA takes booking link');
  // Per-break dividers + empty footer image omitted.
  const html = lib.buildTemplateHtml('Brand 1', 'General Info', {
    brandColor: '#112233', dividers: true, heroEnabled: false,
    titleEnabled: false,
    rows: [
      { dividerBefore: false,
        left: { type: 'image', content: 'https://x.example/a.jpg' },
        right: { type: 'image', content: 'Right words here' } },
      { dividerBefore: true,
        left: { type: 'text', content: 'Second row' },
        right: { type: 'text', content: 'More' } }],
    ctaEnabled: true, ctaText: 'Book a call', ctaLink: '',
    ctaDividerBefore: false, footerDividerBefore: true,
    footerType: 'image', footerImage: '', footerText: '' });
  assert.ok(html.includes('Right words here'));
  assert.equal((html.match(/border-top:3px/g) || []).length, 2,
    'only the two breaks switched on carry a line');
  assert.ok(!html.includes('<img src=""'), 'empty footer omitted');
  // CTA library details reach designer + send states.
  lib.saveCallToAction('work1', 'Brand 1',
    { title: 'Book a call', text: 'Book a call',
      link: '[BOOKING_LINK]', color: '#112233' }, '');
  const designer = plain(lib.getTemplateDesignerState('work1'));
  assert.equal(designer.ctaDetailsByBrand['Brand 1'][0].text,
    'Book a call');
  const sendState = plain(lib.getSendEditorState('work1'));
  assert.ok(sendState.ctaDetailsByBrand['Brand 1'].length >= 1);
  // _ctaHtml_ with no link anywhere renders nothing.
  assert.equal(lib._ctaHtml_(
    { title: 'Book', text: 'Book', link: '[BOOKING_LINK]',
      color: '#112233' },
    { BOOKING_LINK: '', BRAND_LINK: '' }), '');
  // From name per brand, fallback user name.
  lib.setSetting('work1', 'USER_FULLNAME', 'Owner One');
  lib.setSetting('work1', 'BRAND_BRAND_1_FROM_NAME',
    'Brand 1 North America');
  const draft = plain(lib.prepareEmail('work1', 'Brand 1',
    'Pricing', { Email: 'ada@example.com' }));
  assert.equal(draft.fromName, 'Brand 1 North America');
  assert.ok(!draft.htmlBody.includes('href=""'));
  lib._stampApproved_(lib._ss_('work1'), 'Brand 1', 'Pricing', true);
  const sent = plain(lib.sendEmail('work1', 'Brand 1', 'Pricing',
    { Email: 'ada@example.com' }, 'v80-token'));
  assert.equal(sent.fromName, 'Brand 1 North America');
  assert.equal(env.sentMail[0].options.name,
    'Brand 1 North America');
});

test('_clientStage_ _todayClients_ getTodayState counts pipeline reporting', () => {
  const { env, lib } = workingSetup();
  assert.equal(lib._clientStage_({ Status: 'Dropped' }), 'Dropped');
  assert.equal(lib._clientStage_({}), 'New');
  const crm = env.sheet('work1', 'CRM');
  const past = new Date(Date.now() - 86400000).toISOString();
  crm.appendRow(crmRow(lib, { 'Customer Number': 'C1', Brand: 'Brand 1',
    'Company Name': 'Salon A', Status: '-- In Progress --',
    'Follow-up date/time': past, 'Lead Source': 'Meta Leads',
    'Last Contacted': past }));
  crm.appendRow(crmRow(lib, { 'Customer Number': 'C2', Brand: 'Brand 2',
    'Company Name': 'Spa B', Status: 'Save to CRM',
    'Lead Source': 'Trade Show', 'Last Contacted': new Date().toISOString() }));
  assert.equal(lib._todayClients_(env.spreadsheet('work1')).length, 2);
  const state = plain(lib.getTodayState('work1'));
  assert.equal(state.counts.overdue, 1);
  assert.equal(state.counts.total, 2);
  assert.equal(state.pipeline.byStage['Saved / won'].length, 1);
  assert.equal(state.reporting.byBrand.length, 2);
  assert.ok(state.clients[0].neglected);
});

test('queueClient loads client and updateClientNextStep saves stage/date/note', () => {
  const { env, lib } = workingSetup();
  const crm = env.sheet('work1', 'CRM');
  crm.appendRow(crmRow(lib, { 'Customer Number': 'C9', Brand: 'Brand 1',
    'Company Name': 'Salon C', Phone: '5551234567' }));
  const q = lib.queueClient('work1', 'C9', 'Brand 1');
  assert.equal(q.ok, true);
  assert.equal(lib.queueClient('work1', 'ZZ', 'Brand 1').ok, false);
  const when = new Date(Date.now() + 86400000).toISOString();
  const r = lib.updateClientNextStep('work1',
    { customerNumber: 'C9', brand: 'Brand 1',
      status: 'Follow-up booked', followUpAt: when, notes: 'Call back' });
  assert.equal(r.ok, true);
  const state = plain(lib.getTodayState('work1'));
  const c = state.clients.find((x) => x.customerNumber === 'C9');
  assert.equal(c.stage, 'Follow-up booked');
  assert.ok(c.notes.includes('Call back'));
});

test('warmCaches preloads settings send today without throwing', () => {
  const { lib } = workingSetup();
  const r = plain(lib.warmCaches('work1'));
  assert.equal(r.ok, true);
  assert.ok(r.warmed.includes('settings'));
  assert.ok(r.warmed.includes('today'));
});

test('_queueLock_ returns a release function', () => {
  const { lib } = workingSetup();
  const release = lib._queueLock_();
  assert.equal(typeof release, 'function');
  release();
});

test('v82 system-default layout colours yield to brand card; row spacing', () => {
  const { lib } = workingSetup(null, ['Brand 1']);
  lib.setSetting('work1', 'BRAND_BRAND_1_PRIMARY_COLOR', '#aa1100');
  lib.setSetting('work1', 'BRAND_BRAND_1_SECONDARY_COLOR', '#bb2200');
  const out = plain(lib._layoutWithBrandColors_('work1', 'Brand 1',
    { brandColor: '#4a5568', secondaryColor: '#f3f0ea', footerColor: '#f3f0ea' }));
  assert.deepEqual([out.brandColor, out.secondaryColor, out.footerColor],
    ['#aa1100', '#bb2200', '#bb2200']);
  assert.equal(lib._rowSpacingPx_({ spacing: 'tight' }), 4);
  assert.equal(lib._rowSpacingPx_({ spacing: 'none' }), 0);
  assert.equal(lib._rowSpacingPx_({}), 24);
  const html = lib.buildTemplateHtml('Brand 1', 'T',
    { rows: [{ mode: 'full', spacing: 'tight',
      full: { type: 'text', content: 'Hi' } }] });
  assert.ok(html.includes('padding:4px 20px 4px'), 'tight spacing, text inset only');
  // v86: top/bottom margins separate; absent = medium 24.
  assert.equal(lib._rowSpacingPx_({ spacingTop: 'none' }, 'top'), 0);
  assert.equal(lib._rowSpacingPx_({ spacingBottom: 'large' }, 'bottom'), 40);
  assert.equal(lib._rowSpacingPx_({}, 'top'), 24);
  assert.equal(lib._rowSpacingPx_({}, 'bottom'), 24);
  assert.equal(lib._rowSpacingPx_({ spacing: 'small' }, 'bottom'), 12);
  const html2 = lib.buildTemplateHtml('Brand 1', 'T',
    { rows: [{ mode: 'full', spacingTop: 'none',
      spacingBottom: 'large',
      full: { type: 'text', content: 'Hi' } }] });
  assert.ok(html2.includes('padding:0px 20px 40px'),
    'top none, bottom large, preview = send');
  const html3 = lib.buildTemplateHtml('Brand 1', 'T',
    { rows: [{ mode: 'full',
      full: { type: 'text', content: 'Hi' } }] });
  assert.ok(html3.includes('padding:24px 20px 24px'),
    'saved template default medium/normal unchanged');
});

test('v89 lone Drive footer link renders as image, not link text', () => {
  const { lib } = workingSetup(null, ['Brand 1']);
  const url = 'https://drive.google.com/file/d/' +
    'AbCdEfGhIjKlMnOpQrStUvWxYz012345/view';
  const rich = lib._richTextHtml_(url);
  assert.ok(rich.includes('<img src="' + url + '"'), rich);
  assert.ok(!rich.includes('<a '), 'no raw link text');
  const anchored = lib._richTextHtml_(
    '<p><a href="' + url + '">' + url + '</a></p>');
  assert.ok(anchored.includes('<img'), anchored);
  const cleaned = lib._cleanEmptyEmailBits_(
    '<p><a href="' + url + '">' + url + '</a></p>' +
    '<p>' + url + '</p>' +
    '<a href="' + url + '">See the deck</a>', {});
  assert.equal((cleaned.match(/<img /g) || []).length, 2, cleaned);
  assert.ok(cleaned.includes('See the deck'),
    'labelled Drive link stays a link');
  const html = lib.buildTemplateHtml('Brand 1', 'General Info', {
    brandColor: '#112233', heroEnabled: false, titleEnabled: false,
    rows: [], ctaEnabled: false, footerType: 'text',
    footerText: url });
  assert.ok(html.includes('<img src="' + url + '"'), html);
  assert.ok(!html.includes('>' + url + '</a>'));
});

test('v90 layout template save/reload round-trips identical', () => {
  const { lib } = workingSetup(null, ['Brand 1']);
  const url = 'https://drive.google.com/file/d/' +
    'AbCdEfGhIjKlMnOpQrStUvWxYz012345/view';
  const layout = {
    brandColor: '#112233', secondaryColor: '#445566',
    footerColor: '#445566', dividers: true,
    heroEnabled: false, titleEnabled: true, titleText: 'Hello',
    rows: [{ mode: 'full',
      full: { type: 'text', content: 'Body words' },
      left: { type: 'text', content: '' },
      right: { type: 'image', content: '' },
      dividerBefore: true, spacingTop: 'none',
      spacingBottom: 'small' }],
    ctaEnabled: true, ctaText: 'Book a call',
    ctaLink: '[BOOKING_LINK]', ctaDividerBefore: false,
    footerDividerBefore: true, footerType: 'image',
    footerImage: url, footerText: '', approved: true,
    subject: 'Hi [SALON_NAME]' };
  const made = lib.createTemplateFromLayout('work1', 'Brand 1',
    'Round Trip', layout);
  assert.equal(made.ok, true, made.message);
  // Appears in the email list at once (approved + no stale cache).
  const send = plain(lib.getSendEditorState('work1'));
  assert.ok((send.templatesByBrand['Brand 1'] || [])
    .includes('Round Trip'), JSON.stringify(send.templatesByBrand));
  const before = plain(lib.getTemplateForEdit('work1', 'Brand 1',
    'Round Trip'));
  assert.ok(before.layout, 'layout stored');
  assert.equal(before.layout.footerImage, url);
  assert.equal(before.layout.ctaDividerBefore, false);
  // Designer Edit save with derived plain text must not rebuild.
  const saved = lib.saveTemplateEdits('work1', 'Brand 1',
    'Round Trip', 'Hi [SALON_NAME]',
    'Hello\n\nBody words\n\nBook a call ()\n\n' + url, {}, true);
  assert.equal(saved.ok, true, saved.message);
  const after = plain(lib.getTemplateForEdit('work1', 'Brand 1',
    'Round Trip'));
  assert.deepEqual(after.layout, before.layout);
  const prep = lib.prepareEmail('work1', 'Brand 1', 'Round Trip',
    { Email: 'a@example.com', 'Company Name': 'Salon A' });
  assert.ok(prep.htmlBody.includes('<img src="' + url + '"'),
    'footer image, not raw link');
  assert.ok(!prep.htmlBody.includes('Book a call ()'));
  assert.ok(!prep.textBody.includes('Book a call ()'),
    prep.textBody);
});

test('v91 footer image lands after CTA, not above awards', () => {
  const { lib } = workingSetup(null, ['Brand 1']);
  assert.equal(lib._soleDriveLink_(
    'https://drive.google.com/file/d/AbCdEfGhIjKlMnOpQrStUvWxYz012345/view'),
    'https://drive.google.com/file/d/AbCdEfGhIjKlMnOpQrStUvWxYz012345/view');
  assert.equal(lib._soleDriveLink_('words'), '');
  const url = 'https://drive.google.com/file/d/' +
    'AbCdEfGhIjKlMnOpQrStUvWxYz012345/view';
  assert.equal(lib._soleDriveLink_(url), url);
  assert.equal(lib._soleDriveLink_('words ' + url), '');
  const html = lib.buildTemplateHtml('Brand 1', 'Intro', {
    brandColor: '#112233', heroEnabled: false,
    titleEnabled: false,
    rows: [
      { mode: 'full', full: { type: 'text', content: url },
        left: { type: 'text', content: '' },
        right: { type: 'image', content: '' } },
      { mode: 'full',
        full: { type: 'text', content: 'Trusted awards text' },
        left: { type: 'text', content: '' },
        right: { type: 'image', content: '' } }],
    ctaEnabled: true, ctaText: 'Book a call',
    ctaLink: '[BOOKING_LINK]', footerType: 'text',
    footerText: '' });
  assert.ok(html.indexOf('Trusted awards') <
    html.indexOf('Book a call'));
  assert.ok(html.indexOf('Book a call') <
    html.indexOf('<img src="' + url + '"'), html);
  const cleaned = lib._cleanEmptyEmailBits_(
    '<table><tr><td><p><a href="' + url + '">' + url +
    '</a></p></td></tr><tr><td>Trusted awards</td></tr>' +
    '<tr><td>Book a call</td></tr></table>', {});
  assert.ok(cleaned.indexOf('Book a call') <
    cleaned.indexOf('<img'), cleaned);
});

test('v92 pasted pictures upload to Drive and survive sanitize', () => {
  const { lib } = workingSetup(null, ['Brand 1']);
  const png = 'data:image/png;base64,' +
    Buffer.from('fake-png-bytes').toString('base64');
  const up = lib.uploadPastedImage(png, 'My pic');
  assert.equal(up.ok, true, up.message);
  assert.ok(up.url.includes('drive'), up.url);
  assert.ok(up.thumbnail.includes('thumbnail?id='));
  assert.equal(lib.uploadPastedImage(
    'data:image/webp;base64,AAAA', 'x').ok, false);
  const rich = lib._richTextHtml_(
    '<p>Hi</p><img src="' + up.thumbnail + '">' +
    '<img src="data:image/png;base64,AAAA">');
  assert.ok(rich.includes('thumbnail?id='), rich);
  assert.ok(!rich.includes('data:image'), 'data URL dropped');
});

test('v93 inline badge images keep size; hero height auto', () => {
  const { lib } = workingSetup(null, ['Brand 1']);
  const rich = lib._richTextHtml_(
    '<div><img src="https://x.example/badge1.png" width="120">' +
    '<img src="https://x.example/badge2.png" style="width:90px">' +
    '<img src="https://x.example/wide.png" style="width:100%"></div>');
  assert.match(rich, /badge1[^>]*width="120"[^>]*inline-block;width:120px/);
  assert.match(rich, /badge2[^>]*width="90"[^>]*inline-block;width:90px/);
  // In a multi-image block even a width:100% image is a
  // badge (v96), not a banner.
  assert.match(rich, /wide[^>]*width="160"[^>]*inline-block;width:160px/);
  assert.ok(!/badge1[^>]*;width:100%/.test(rich), rich);
  const single = lib._richTextHtml_(
    '<img src="https://x.example/wide.png" style="width:100%">');
  assert.match(single, /wide[^>]*width="640"[^>]*display:block;width:100%/);
  const html = lib.buildTemplateHtml('Brand 1', 'X', {
    heroEnabled: true, heroImage: 'https://x.example/hero.png',
    titleEnabled: false, rows: [], ctaEnabled: false,
    footerType: 'text', footerText: 'hi' });
  assert.match(html, /hero\.png[^>]*max-width:100%;height:auto/);
  assert.match(html, /img\.mscrm-half-img\{width:100%!important\}/);
});

test('v93 layout CTA is the one source; footer field populated', () => {
  const { lib } = workingSetup(null, ['Brand 1']);
  const layout = { heroEnabled: false, titleEnabled: false,
    rows: [{ mode: 'full', full: { type: 'text',
      content: 'https://drive.google.com/file/d/FOOTERFILEID1234567890/view' },
      left: { type: 'text', content: '' },
      right: { type: 'image', content: '' } }],
    ctaEnabled: true, ctaText: 'Book a call',
    ctaLink: '[BOOKING_LINK]', footerType: 'image',
    footerImage: '', footerText: '' };
  const draft = plain(lib.prepareEmail('work1', 'Brand 1',
    'Introduction', { Email: 'a@b.example' },
    { layout, ctaTitle: 'Book a call' }));
  assert.equal((draft.htmlBody.match(/Book a call/g) || []).length, 1,
    draft.htmlBody);
  lib.createTemplateFromLayout('work1', 'Brand 1', 'Introduction',
    layout);
  const edit = plain(lib.getTemplateForEdit('work1', 'Brand 1',
    'Introduction'));
  assert.ok(edit.layout.footerImage.includes('FOOTERFILEID'),
    JSON.stringify(edit.layout));
});

test('v96 pre-v93 baked full-width badges repair to grid', () => {
  const { lib } = workingSetup(null, ['Brand 1']);
  const baked = '<div>' + [1, 2, 3].map((n) =>
    '<img src="https://x.example/badge' + n + '.png" alt="" ' +
    'width="640" style="display:block;width:100%;' +
    'max-width:100%;height:auto;">').join('') + '</div>';
  const rich = lib._richTextHtml_(baked);
  assert.equal((rich.match(/width="160"/g) || []).length, 3, rich);
  assert.ok(!rich.includes(';width:100%'), rich);
  const stored = '<table><tr><td><img src="https://x.example/hero.png" ' +
    'width="640" style="display:block;width:100%;height:auto;"></td></tr>' +
    '<tr><td>' + baked + '</td></tr></table>';
  const cleaned = lib._cleanEmptyEmailBits_(stored, {});
  assert.match(cleaned, /hero\.png" width="640"/);
  assert.equal((cleaned.match(/width="160"/g) || []).length, 3, cleaned);
});

test('v97 section cards: sectionOrder reorders preview+send blocks', () => {
  const { lib } = setup();
  const base = {
    heroEnabled: true, heroImage: 'https://x.example/hero.jpg',
    titleEnabled: true, titleText: 'HeadTitle',
    rows: [{ mode: 'full',
      full: { type: 'text', content: 'BodyWords' } }],
    ctaEnabled: true, ctaText: 'BookNow', ctaLink: 'https://x.example/book',
    footerType: 'text', footerText: 'FootSign',
  };
  const def = lib.buildTemplateHtml('Brand 1', 'T', base);
  assert.match(def, /HeadTitle[\s\S]*BodyWords[\s\S]*BookNow[\s\S]*FootSign/,
    'absent order = original header/rows/cta/footer');
  const moved = lib.buildTemplateHtml('Brand 1', 'T',
    Object.assign({}, base,
      { sectionOrder: ['rows', 'cta', 'header', 'footer'] }));
  assert.match(moved, /BodyWords[\s\S]*BookNow[\s\S]*HeadTitle[\s\S]*FootSign/,
    'moved sections send in card order');
  assert.deepEqual(
    JSON.parse(JSON.stringify(lib._sectionOrder_(
      { sectionOrder: ['footer', 'footer', 'bogus', 'rows'] }))),
    ['footer', 'rows', 'header', 'cta'],
    'dupes/unknown dropped, missing appended');
  assert.match(moved, /MSCRM_LAYOUT:/, 'order saved in layout marker');
});

test('v98 add image after header is a table row after title; nbsp never literal', () => {
  const { lib } = workingSetup(null, ['Brand 1']);
  const layout = {
    heroEnabled: true, heroImage: 'https://x.example/logo.png',
    titleEnabled: true, titleText: 'SorryTitle',
    rows: [{ mode: 'full',
      full: { type: 'text', content: 'BodyWords' } }],
    ctaEnabled: false, footerType: 'text', footerText: 'FootSign',
  };
  const draft = plain(lib.prepareEmail('work1', 'Brand 1',
    'Pricing', { Email: 'ada@example.com' },
    { layout, imageUrl: 'https://x.example/after.jpg',
      addedText: '&nbsp;' }));
  assert.match(draft.htmlBody,
    /logo\.png[\s\S]*SorryTitle[\s\S]*<tr><td style="padding:0;"><img src="https:\/\/x\.example\/after\.jpg"[\s\S]*BodyWords/,
    'image after header/title, as a table row (no foster-parenting)');
  assert.ok(!draft.htmlBody.includes('&amp;nbsp;'), 'no literal nbsp');
  assert.ok(!draft.htmlBody.includes('&nbsp;'), 'empty added line adds nothing');
  assert.equal(lib._richTextHtml_('&nbsp;'), '');
  assert.equal(lib._cleanEmptyEmailBits_('<p>&amp;nbsp;</p>', {}),
    '<p> </p>');
});

test('v100 footer signature image wins, footer text contrast', () => {
  const { lib } = workingSetup(null, ['Brand 1']);
  assert.equal(lib._contrastTextColor_('#000000'), '#ffffff');
  assert.equal(lib._contrastTextColor_('#000000', '#1c1b1f'),
    '#ffffff', 'dark preferred on black flips to white');
  assert.equal(lib._contrastTextColor_('#f3f0ea'), '#1c1b1f');
  assert.equal(lib._contrastTextColor_('#000000', '#ffd700'),
    '#ffd700', 'readable preferred colour kept');
  const sig = 'https://drive.google.com/file/d/SIGFILEID1234567890/view';
  const base = {
    heroEnabled: false, titleEnabled: false, rows: [],
    ctaEnabled: false, footerColor: '#000000',
  };
  const asText = lib.buildTemplateHtml('Brand 1', 'T',
    Object.assign({}, base, { footerType: 'text',
      footerImage: sig, footerText: '' }));
  assert.ok(asText.includes('src="' + sig + '"'),
    'image chosen while type said text renders');
  const darkText = lib.buildTemplateHtml('Brand 1', 'T',
    Object.assign({}, base, { footerType: 'text',
      footerText: 'FootSign' }));
  assert.match(darkText, /background-color:#000000;[^"]*color:#ffffff/,
    'text footer readable on black');
  const designed = lib.buildFooterHtml({
    name: 'Ada', company: 'Co', layout: 'text',
    backgroundColor: '#000000', textColor: '#1c1b1f' });
  assert.ok(designed.includes('color:#ffffff') &&
    !designed.includes('color:#1c1b1f'),
    'designed/default footer text readable on black');
  // Saved template: image picked, type still designed.
  lib.createTemplateFromLayout('work1', 'Brand 1', 'Introduction',
    Object.assign({}, base, { footerType: 'designed',
      footerImage: sig, approved: true }));
  const edit = plain(lib.getTemplateForEdit('work1', 'Brand 1',
    'Introduction'));
  assert.equal(edit.layout.footerType, 'image',
    'reopen repairs picked signature image over designed');
  assert.equal(edit.layout.footerImage, sig);
});

test('v102 misplaced signature repairs into footer, row kept', () => {
  const { env, lib } = workingSetup(null, ['Brand 1']);
  const sig = 'https://drive.google.com/file/d/' +
    'SIGFILEID1234567890/view';
  const product = 'https://example.com/product.jpg';
  // Groom and Zoom shape (Luke, Jan 2): signature URL in
  // Row 4's text field, product image beside it, footer
  // switched to designed to finish.
  const layout = {
    heroEnabled: false, titleEnabled: true, titleText: 'Groom',
    rows: [
      { left: { type: 'text', content: 'Words' },
        right: { type: 'image', content: '' } },
      { left: { type: 'text', content: sig },
        right: { type: 'image', content: product } }],
    ctaEnabled: true, ctaText: 'Book a call',
    ctaLink: '[BOOKING_LINK]',
    footerType: 'designed', footerImage: '', footerText: '' };
  const fixed = plain(lib._repairLayoutFooterImage_(layout));
  assert.equal(fixed.footerType, 'image');
  assert.equal(fixed.footerImage, sig);
  assert.equal(fixed.rows.length, 2, 'row with content stays');
  assert.equal(fixed.rows[1].left.content, '',
    'misplaced URL cleared from text field');
  assert.equal(fixed.rows[1].right.content, product,
    'image beside it kept');
  assert.equal(layout.rows[1].left.content, sig,
    'input layout never mutated');
  const html = lib.buildTemplateHtml('Brand 1', 'Product 1',
    layout);
  assert.ok(html.includes('src="' + product + '"'),
    'beside image renders');
  assert.ok(html.indexOf('Book a call') <
    html.indexOf('src="' + sig + '"'),
    'signature renders in footer after CTA');
  const embedded = plain(lib.parseTemplateLayout(html));
  assert.equal(embedded.footerType, 'image',
    'saved layout carries the repair');
  assert.equal(embedded.rows[1].left.content, '');
  // An image half holding a Drive link is a row image.
  const rowImg = plain(lib._repairLayoutFooterImage_({
    rows: [{ left: { type: 'image', content: sig },
             right: { type: 'text', content: 'Words' } }],
    footerType: 'designed', footerImage: '' }));
  assert.equal(rowImg.footerType, 'designed');
  assert.equal(rowImg.rows[0].left.content, sig);
  // A different footer image is never overwritten.
  const other = 'https://drive.google.com/file/d/' +
    'OTHERFILEID12345678/view';
  const kept = plain(lib._repairLayoutFooterImage_({
    rows: [{ left: { type: 'text', content: sig },
             right: { type: 'text', content: '' } }],
    footerType: 'image', footerImage: other }));
  assert.equal(kept.footerImage, other);
  // Old saved file reopens repaired and flagged for Save.
  lib.createTemplateFromLayout('work1', 'Brand 1', 'Product 1',
    Object.assign({}, layout, { approved: true }));
  const file = [...env.driveFiles.values()]
    .find((f) => f.name === 'Product 1 - Brand 1.html');
  file.content = '<!--MSCRM_LAYOUT:' +
    encodeURIComponent(JSON.stringify(layout)) + '--><p>old</p>';
  const edit = plain(lib.getTemplateForEdit('work1', 'Brand 1',
    'Product 1'));
  assert.equal(edit.layoutRepaired, true);
  assert.equal(edit.layout.footerType, 'image');
  assert.equal(edit.layout.footerImage, sig);
  assert.equal(edit.layout.rows[1].right.content, product);
});
