/**
 * Blueprints.js — MS-CRM vNext (multi-brand test system).
 * Sheet blueprints as config the library reads: sheet inventories,
 * headers, seed lists, template keys. Additive updates only —
 * existing copies gain missing sheets/headers, data is never deleted.
 */
var MSCRM_NEXT_VERSION = '2026-12-14-vnext-test-1';
var BLUEPRINT_VERSION = '1';

/** Guide sheet (first sheet): setup steps, tutorials, Settings guide. */
var GETTING_STARTED_SHEET = 'Getting Started';
/** Landing sheet: system overview + flow diagram; Sheet1 content moves here. Gridlines off. */
var WELCOME_SHEET = 'Welcome';

/** @type {string[]} */
var CRM_HEADERS = [
  'Customer Number', 'Brand', 'Industry', 'Lead Source',
  'Customer Name', 'Company Name', 'Contact Name', 'Phone', 'Email',
  'Website', 'Address', 'City', 'Province/State', 'Postal Code',
  'Country', 'Status', 'New Status', 'Follow-up',
  'Follow-up date/time', 'Info Sent', 'Notes', 'Notes 2', 'Notes 3',
  'Last Contacted', 'Calendar Event ID', 'Task ID', 'Intention',
  'Occupation'
];

/** @type {Blueprints} */
var BLUEPRINTS = {
  working: {
    tabs: ['Getting Started', 'Welcome', 'Action Dashboard', 'CRM',
           'CRM Sync', 'Settings'],
    // Brand pages are generated per USER_BRANDS entry, named by brand.
    brandPagePerBrand: true
  },
  feeder: {
    tabs: ['Getting Started', 'Welcome', 'Lead Compiler', 'Already Added',
           'Field Map', 'Settings',
           'Meta Leads', 'Canadian Leads', 'American Leads',
           'Trade Show Leads', 'Flagged Leads'],
    sourceTabs: ['Meta Leads', 'Canadian Leads', 'American Leads',
                 'Trade Show Leads']
  }
};

// Settings dropdown-list columns in fixed order from column E.
// 'New Status options' keeps its historical column slot (H) so
// Brands/Industries/Info/Checkbox columns never shift on existing
// spreadsheets, but it is retired (Luke, Dec 28: "we don't need
// that new status") — never seeded, never offered; any values an
// old copy holds in that column are left untouched.
/** @type {string[]} */
var SETTINGS_LIST_ORDER = ['Status options', 'Follow-up options',
  'Follow-up durations (hours)', 'New Status options', 'Brands',
  'Industries', 'Info to be sent', 'Checkbox fields'];

/** @type {SeedLists} */
var SEED_LISTS = {
  'Status options': ['-- In Progress --', 'Save to CRM', 'On Hold', 'Dropped'],
  'Follow-up options': ['-- None --', 'Callback in 2 hours',
    'Callback tomorrow', 'Callback in 3 days', 'Callback in 1 week',
    'Callback in 2 weeks', 'Follow-up in 30 days', 'Custom date/time'],
  'Follow-up durations (hours)': [0, 2, 24, 72, 168, 336, 720, ''],
  // Brand list is NOT seeded: brands live in the USER_BRANDS
  // setting (entered at setup, extended as feeders are added);
  // this column mirrors that list for dropdowns.
  'Brands': [],
  'Industries': ['Salons & Spas', 'Barbershops', 'Manufacturing',
    'Restaurants', 'Retail', 'Fitness & Gyms', 'Veterinary',
    'Offices', 'Healthcare', 'Other', 'Unassigned'],
  'Info to be sent': ['Introduction', 'General Info', 'Pricing',
    'About Us', 'Website Info'],
  'Checkbox fields': ['Wants samples', 'Wants retail stock',
    'Uses in treatments', 'Interested: Product 1',
    'Interested: Product 2', 'Wants training', 'Wants price list',
    'Follow-up booked', 'Purchased']
};

// Industries a brand may not be sold into are per-brand config,
// not code: rows in the Settings 'Brand Industry Exclusions'
// table (AH:AI — Excluded Brand | Excluded Industry), read by
// getBrandIndustryExclusions(). Empty by default; the owner adds
// a row for any brand/industry pair that must be flagged at import.

/** @type {string[]} */
var TEMPLATE_KEYS_B2B = ['Introduction', 'Voicemail Left',
  'General Info', 'Product 1', 'Product 2', 'About Us',
  'Website Info', 'Pricing', 'Follow-up 1', 'Follow-up 2',
  'Follow-up 3', 'Re-engagement'];
/** @type {string[]} */
var TEMPLATE_KEYS_RETAIL = ['Retail - General Info',
  'Retail - Product 1', 'Retail - Product 2'];
/** @type {string[]} */
var TEMPLATE_KEYS = TEMPLATE_KEYS_B2B.concat(TEMPLATE_KEYS_RETAIL);

// Template keys are the same titles for every brand (the variant
// sent follows the lead's stamped Brand). Every brand in
// USER_BRANDS is seeded with the generic TEMPLATE_KEYS above;
// brand-specific product keys are added by the owner as extra
// rows in the Settings Template Links table (W:AA), which
// seedTemplateLinks preserves.

/** @type {WorkingHoursRow[]} */
var WORKING_HOURS_DEFAULTS = [
  ['Monday', '09:00', '12:00', '13:00', '17:00'],
  ['Tuesday', '09:00', '12:00', '13:00', '17:00'],
  ['Wednesday', '09:00', '12:00', '13:00', '17:00'],
  ['Thursday', '09:00', '12:00', '13:00', '17:00'],
  ['Friday', '09:00', '12:00', '13:00', '17:00'],
  ['Saturday', '', '', '', ''],
  ['Sunday', '', '', '', '']
];
/** @type {CallLengthRow[]} */
var CALL_LENGTH_DEFAULTS = [
  ['00:15', false], ['00:30', true], ['00:45', false], ['01:00', false]
];

// Settings key/value seed: [key, defaultValue, copyByDefault]
// Copy = carries over when the sheet is sent to another salesperson.
/** @type {SettingsSeedRow[]} */
var SETTINGS_SEED = [
  ['SHEET_ROLE', '', false],
  ['SETUP_COMPLETE', 'FALSE', false],
  ['BLUEPRINT_VERSION', BLUEPRINT_VERSION, true],
  ['USER_FULLNAME', '', false],
  ['USER_MOBILE', '', false],
  ['USER_EMAIL', '', false],
  ['USER_COMPANY', '', false],
  ['USER_COMPANY_ADDRESS', '', false],
  ['USER_COMP_PHONE', '', false],
  ['USER_WEBSITE', '', true],
  ['USER_BRANDS', '', false],
  ['USER_BRAND_COLOR', '#4A5568', true],
  ['MENU_NAME', 'CRM Menu', true],
  ['BOOKING_LINK', '', false],
  ['TAGLINE', '', true],
  ['SHEET_BG_COLOR', '#EDEDED', true],
  ['FORM_CELL_COLOR', '#FFFFFF', true],
  ['BORDER_COLOR', '#A6A6A6', true],
  ['WEBAPP_URL', '', false],
  ['FEEDER_BRAND', '', false],
  ['WORKING_SHEET_URL', '', false],
  ['TUTORIAL_VIDEO_URL', '', true]
];

// Placeholder reference (Luke, Dec 28): the SHARED tokens
// _placeholderValues_ fills, what each fills with, and the
// field/setting it comes from. Refreshed into Settings
// AQ:AS on every dashboard load and at setup, so the sheet
// can never drift from the code. Brand-specific tokens live
// in BRAND_PLACEHOLDER_REFERENCE below and are shown on each
// brand card, never in the general reference (Luke, Dec 28:
// anything brand-specific stays in the brand cards). Keep
// both lists in step with _placeholderValues_ in Working.js.
/** @type {PlaceholderReferenceRow[]} */
var PLACEHOLDER_REFERENCE = [
  ['[BRAND]', 'The brand this email is for',
    "Lead's Brand field"],
  ['[FIRST_NAME]', "Lead's first name",
    'Lead First Name field (else first word of ' +
    'Customer Name / Contact Name)'],
  ['[SALON_NAME]', 'Business name being emailed',
    'Lead Company Name field (else Customer Name)'],
  ['[CUSTOMER_NAME]', "Lead's full name",
    'Lead Customer Name field'],
  ['[BOOKING_LINK]', 'Your calendar booking link',
    'Settings BOOKING_LINK'],
  ['[WEBSITE]', 'Your website address',
    'Settings USER_WEBSITE'],
  ['[TAGLINE]', 'Your tagline', 'Settings TAGLINE'],
  ['[SENDER_NAME]', 'Your name',
    'Settings USER_FULLNAME (Your details)'],
  ['[SENDER_PHONE]', 'Your mobile number',
    'Settings USER_MOBILE (Your details)'],
  ['[SENDER_EMAIL]', 'Address the email sends from',
    'Brand sender alias (SENDER_<BRAND> setting) ' +
    'else your account address'],
  ['[COMPANY_NAME]', 'Your company name',
    'Settings USER_COMPANY (Your details)'],
  ['[COMPANY_ADDRESS]', 'Your company address',
    'Settings USER_COMPANY_ADDRESS (Your details)'],
  ['[COMPANY_PHONE]', 'Your company phone',
    'Settings USER_COMP_PHONE (Your details)']
];

// Brand placeholder reference (Luke, Dec 28): tokens filled
// from one brand's card fields, shown inside that brand card
// beside the fields they pull from — not in the general
// placeholder reference or the Settings AQ:AS table.
/** @type {PlaceholderReferenceRow[]} */
var BRAND_PLACEHOLDER_REFERENCE = [
  ['[BRAND_LINK]', "This brand's homepage / brand page link",
    "This brand card's Brand page link field"],
  ['[AFFILIATE_LINK]', "This brand's affiliate link",
    "This brand card's Affiliate link field"],
  ['[BRAND_LOGO]', "This brand's logo image address",
    "This brand card's Logo field"]
];

// Plain-English help for every setting, shown as a section per
// setting on the Getting Started sheet; each Settings name cell links to
// its section. Keep in step with SETTINGS_SEED.
/** @type {Object.<string, string>} */
var SETTING_HELP = {
  'SHEET_ROLE': 'What this spreadsheet is: working (your calling spreadsheet) ' +
    'or feeder (raw leads for one brand). Assigned automatically — ' +
    'setup always makes a working spreadsheet, and feeders are ' +
    'created from CRM Menu \u2192 Add a feeder spreadsheet\u2026, ' +
    'and stamped here at creation. Renaming the spreadsheet ' +
    'does not change it; a title containing Feeder is only a ' +
    'backup if this setting goes missing. Do not edit by hand; ' +
    'changing it can break menus.',
  'SETUP_COMPLETE': 'TRUE once first setup finished for this ' +
    'copy. While FALSE the setup dialogue opens on open. You ' +
    'should not need to edit this.',
  'BLUEPRINT_VERSION': 'Which blueprint version built this ' +
    'spreadsheet\u2019s sheets. Stamped by setup/update; do not edit.',
  'USER_FULLNAME': 'Your full name, used in email sign-offs and ' +
    'placeholders. Example: Jane Smith.',
  'USER_MOBILE': 'Your mobile number, shown in emails so ' +
    'prospects can call you back. Example: (555) 123-4567.',
  'USER_EMAIL': 'The email address your template emails send ' +
    'from / reply to. Example: you@example.com.',
  'USER_COMPANY': 'Your company name for email footers and ' +
    'placeholders.',
  'USER_COMPANY_ADDRESS': 'Your company postal address for ' +
    'email footers.',
  'USER_COMP_PHONE': 'Company phone number for email footers, ' +
    'with extension if you have one. Example: 1-800-555-0100 x12.',
  'USER_WEBSITE': 'Your website address for email links.',
  'USER_BRANDS': 'The brands you work, comma-separated. This ' +
    'list drives brand pages and per-brand templates; creating ' +
    'a feeder for a new brand adds it here automatically. ' +
    'Example: Brand One, Brand Two.',
  'USER_BRAND_COLOR': 'Legacy single brand colour. Per-brand ' +
    'primary/secondary colours now live on each brand card in ' +
    'CRM Menu \u2192 Settings\u2026 (BRAND_<BRAND>_PRIMARY_COLOR / ' +
    '_SECONDARY_COLOR); this value seeds a brand primary colour ' +
    'until one is saved there.',
  'MENU_NAME': 'Name of the CRM menu in the menu bar. ' +
    'Example: CRM Menu.',
  'BOOKING_LINK': 'Your calendar booking link, used by the ' +
    '"pick a time" button in emails. Paste the full address.',
  'TAGLINE': 'Short line under your name in emails. ' +
    'Example: Made with care, backed by science.',
  'SHEET_BG_COLOR': 'Background colour of the calling form and every ' +
    'interface dialogue/card, as a hex code. Pick it in ' +
    'CRM Menu \u2192 Settings\u2026 \u2192 Appearance.',
  'FORM_CELL_COLOR': 'Colour of calling-form input cells and interface ' +
    'cards/fields, as a hex code (Settings dialogue \u2192 ' +
    'Appearance).',
  'BORDER_COLOR': 'Border colour of the calling form and interface ' +
    'cards/fields, as a hex code (Settings dialogue \u2192 ' +
    'Appearance).',
  'WEBAPP_URL': 'Address of the calling web app for this sheet, ' +
    'filled in when it is deployed. Do not edit by hand.',
  'FEEDER_BRAND': 'Feeder spreadsheets only: the one brand this ' +
    'feeder collects leads for. Stamped onto every compiled lead.',
  'WORKING_SHEET_URL': 'Feeder spreadsheets only: address of your ' +
    'working spreadsheet, so the two sheets know each other.',
  'TUTORIAL_VIDEO_URL': 'Link to your tutorial video (YouTube, ' +
    'Drive or wherever it lives). CRM Menu \u2192 Watch the ' +
    'tutorial and the Getting Started page open it. Paste the ' +
    'full address in CRM Menu \u2192 Settings\u2026 \u2192 Help.'
};

/* Dashboard Header Location table: Luke's Action Dashboard
 * layout as rearranged Dec 22 2026 (replicated exactly: form
 * blocks rows 1-30, Call queue label row 39, queue header
 * row 40, sheet trimmed to 50 rows x columns A:H with H as
 * buffer, gridlines off, Notes merged E5:G6). Seeded into
 * Settings (AD:AF) where the owner edits it; the builder
 * follows this table. */
 /** @type {DashboardHeaderLocationRow[]} */
var DASHBOARD_HEADER_LOCATION = [
  ["Status", "A1", "Down"],
  ["Full name", "B1", "Down"],
  ["Company Name", "C1", "Down"],
  ["Phone", "D1", "Down"],
  ["Email", "E1", "Down"],
  ["Position", "F1", "Down"],
  ["Intent", "G1", "Down"],
  ["Call time", "A4", "Down"],
  ["Info to be sent", "B4", "Down"],
  ["Follow-up", "C4", "Down"],
  ["Follow-up date/time", "D4", "Down"],
  ["Notes", "E4", "Down"],
  ["Street Address", "A8", "Down"],
  ["City", "B8", "Down"],
  ["Province/State", "C8", "Down"],
  ["Postal/Zip", "D8", "Down"],
  ["Country", "E8", "Down"],
  ["City & Province", "F8", "Down"],
  ["full_address", "G8", "Down"],
  ["Mobile", "A11", "Down"],
  ["Purchased", "B11", "Down"],
  ["Brand", "C11", "Down"],
  ["First Name", "D11", "Down"],
  ["Last Name", "E11", "Down"],
  ["sub_types", "F11", "Down"],
  ["Lead Source", "G11", "Down"],
  ["Wants samples", "A14", "Down"],
  ["Wants retail stock", "B14", "Down"],
  ["Uses in treatments", "C14", "Down"],
  ["Interested: Product 1", "D14", "Down"],
  ["Interested: Product 2", "E14", "Down"],
  ["Wants training", "F14", "Down"],
  ["Wants price list", "G14", "Down"],
  ["facebook", "A17", "Down"],
  ["twitter", "B17", "Down"],
  ["instagram", "C17", "Down"],
  ["youtube", "D17", "Down"],
  ["linkedin", "E17", "Down"],
  ["Assigned Rep", "F17", "Down"],
  ["google_place_url", "A20", "Down"],
  ["business_website", "B20", "Down"],
  ["email_2", "C20", "Down"],
  ["reviews_per_score", "D20", "Down"],
  ["borough", "E20", "Down"],
  ["timezone", "F20", "Down"],
  ["Future Use", "G20", "Down"],
  ["website_built_with", "A23", "Down"],
  ["website_title", "B23", "Down"],
  ["website_desc", "C23", "Down"],
  ["source_file", "D23", "Down"],
  ["Lead Status", "E23", "Down"],
  ["contact_page", "F23", "Down"],
  ["Missing info", "A26", "Down"],
  ["latitude", "B26", "Down"],
  ["longitude", "C26", "Down"],
  ["review_url", "D26", "Down"],
  ["total_reviews", "E26", "Down"],
  ["average_rating", "F26", "Down"],
  ["reviews_per_score_1", "A29", "Down"],
  ["reviews_per_score_2", "B29", "Down"],
  ["reviews_per_score_3", "C29", "Down"],
  ["reviews_per_score_4", "D29", "Down"],
  ["reviews_per_score_5", "E29", "Down"],
  ["google_id", "F29", "Down"]
];
