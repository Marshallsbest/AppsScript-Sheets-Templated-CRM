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

/** @type {SeedLists} */
var SEED_LISTS = {
  'Status options': ['-- In Progress --', 'Save to CRM', 'On Hold', 'Dropped'],
  'Follow-up options': ['-- None --', 'Callback in 2 hours',
    'Callback tomorrow', 'Callback in 3 days', 'Callback in 1 week',
    'Callback in 2 weeks', 'Follow-up in 30 days', 'Custom date/time'],
  'Follow-up durations (hours)': [0, 2, 24, 72, 168, 336, 720, ''],
  'New Status options': ['Just Arrived', 'Initial Contact',
    'Pricing Sent', 'Negotiating', 'Customer', 'On Hold', 'Dropped'],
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
    'Uses in treatments', 'Wants training', 'Wants price list',
    'Follow-up booked']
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
// rows in the Settings Template Links table (W:Z), which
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
  ['WORKING_SHEET_URL', '', false]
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
  'USER_BRAND_COLOR': 'Header colour for your emails, as a hex ' +
    'code. Example: #4A5568.',
  'MENU_NAME': 'Name of the CRM menu in the menu bar. ' +
    'Example: CRM Menu.',
  'BOOKING_LINK': 'Your calendar booking link, used by the ' +
    '"pick a time" button in emails. Paste the full address.',
  'TAGLINE': 'Short line under your name in emails. ' +
    'Example: Made with care, backed by science.',
  'SHEET_BG_COLOR': 'Background colour of the calling form, ' +
    'as a hex code.',
  'FORM_CELL_COLOR': 'Colour of the calling form input cells, ' +
    'as a hex code.',
  'BORDER_COLOR': 'Border colour of the calling form, as a ' +
    'hex code.',
  'WEBAPP_URL': 'Address of the calling web app for this sheet, ' +
    'filled in when it is deployed. Do not edit by hand.',
  'FEEDER_BRAND': 'Feeder spreadsheets only: the one brand this ' +
    'feeder collects leads for. Stamped onto every compiled lead.',
  'WORKING_SHEET_URL': 'Feeder spreadsheets only: address of your ' +
    'working spreadsheet, so the two sheets know each other.'
};

/* Dashboard Header Location table imported from the original
 * CRM-Main Setup (V:X), Dec 15 2026: which form field sits in
 * which Action Dashboard cell, value direction. Seeded into
 * Settings (AD:AF) where the owner edits it. */
/** @type {DashboardHeaderLocationRow[]} */
var DASHBOARD_HEADER_LOCATION = [
  ["Full name", "B1", "Down"],
  ["First Name", "D11", "DOWN"],
  ["Last Name", "E11", "DOWN"],
  ["Position", "F1", "Down"],
  ["Intent", "G1", "Down"],
  ["Company Name", "C1", "Down"],
  ["City & Province", "F8", "Down"],
  ["Email", "E1", "Down"],
  ["Phone", "D1", "Down"],
  ["Brand", "C11", "DOWN"],
  ["Call time", "A4", "Down"],
  ["Notes", "E4", "Down"],
  ["Comments", "Comments", "Down"],
  ["Country", "E8", "Down"],
  ["Street Address", "C8", "Down"],
  ["Postal/Zip", "D8", "Down"],
  ["Province/State", "B8", "Down"],
  ["City", "A8", "Down"],
  ["Wants samples", "A15", "DOWN"],
  ["Wants retail stock", "B15", "DOWN"],
  ["Uses in treatments", "C15", "DOWN"],
  ["Interested: Product 1", "D15", "DOWN"],
  ["Interested: Product 2", "E15", "DOWN"],
  ["Wants training", "F15", "DOWN"],
  ["Wants price list", "A18", "DOWN"],
  ["Follow-up booked", "B18", "DOWN"],
  ["Lead Source", "G11", "DOWN"],
  ["google_place_url", "A27", "DOWN"],
  ["business_website", "B27", "DOWN"],
  ["email_2", "C27", "DOWN"],
  ["sub_types", "F11", "DOWN"],
  ["full_address", "F18", "DOWN"],
  ["borough", "E27", "DOWN"],
  ["facebook", "A21", "DOWN"],
  ["twitter", "B21", "DOWN"],
  ["instagram", "C21", "DOWN"],
  ["youtube", "D21", "DOWN"],
  ["linkedin", "E21", "DOWN"],
  ["website_built_with", "A30", "DOWN"],
  ["website_title", "B30", "DOWN"],
  ["website_desc", "C30", "DOWN"],
  ["source_file", "D30", "DOWN"],
  ["Lead Status", "E30", "DOWN"],
  ["Missing info", "A33", "DOWN"],
  ["timezone", "F27", "DOWN"],
  ["latitude", "B33", "DOWN"],
  ["longitude", "C33", "DOWN"],
  ["review_url", "D33", "DOWN"],
  ["total_reviews", "E33", "DOWN"],
  ["average_rating", "F33", "DOWN"],
  ["reviews_per_score", "D27", "DOWN"],
  ["reviews_per_score_1", "A36", "Down"],
  ["reviews_per_score_2", "B36", "Down"],
  ["reviews_per_score_3", "C36", "Down"],
  ["reviews_per_score_4", "D36", "Down"],
  ["reviews_per_score_5", "E36", "Down"],
  ["google_id", "F36", "Down"],
  ["contact_page", "F30", "DOWN"],
  ["Assigned Rep", "F21", "DOWN"],
  ["Purchase", "Purchase", "Down"],
  ["Status", "A1", "Down"],
  ["Info to be sent", "B4", "Down"],
  ["Follow-up", "C4", "Down"],
  ["Follow-up date/time", "D4", "Down"],
  ["New Status", "G8", "Down"],
  ["Future Use", "C18", "DOWN"],
  ["Mobile Number", "G12", "Down"],
  ["Phone", "D1", "DOWN"],
  ["Email", "E1", "DOWN"],
  ["Mobile", "A11", "DOWN"],
  ["Purchased", "B11", "DOWN"]
];
