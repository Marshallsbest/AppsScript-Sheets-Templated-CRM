# AppsScript-Sheets-Templated-CRM (MS-CRM vNext)

A **brand-agnostic, templated CRM that runs entirely in Google
Sheets + Apps Script**. One template spreadsheet is copied for
a salesperson's *working spreadsheet*; per-brand *feeder spreadsheets* are
created from it later — and all logic lives in one shared
Apps Script library. No brand name exists in the code: brands
are a list in Settings, entered at setup and extended
automatically as feeder spreadsheets are added, so the same system
serves any brand set, and a copy can be handed to another rep
who enters their own brands.

Design record: `SPEC.md`. Starter email templates:
`email-templates/`. Canonical domain language:
[`GLOSSARY.md`](GLOSSARY.md). Architecture decisions:
[`docs/adr/`](docs/adr/README.md).

## The two roles

**Working spreadsheet** (one per salesperson) — sheets: Action
Dashboard, CRM, CRM Sync, Settings, plus one generated brand
page per brand in the settings list.

- A brand page lists that brand's untaken leads, live-pulled
  from its feeder's Lead Compiler (`IMPORTRANGE` in C1; column A
  tick-to-use, column B used/saved status).
- Ticking a lead loads it into the Action Dashboard call form
  in the same click (built at the top of the sheet from the
  Dashboard Header Location table in Settings) and moves it
  to the feeder's Already Added sheet, so taken leads never
  reappear. The call queue below the form is an A:G summary
  only (Customer Number, Brand, Company Name, Customer Name,
  Phone, Email, Lead Source; dashboard columns beyond G are
  deleted — one scrolling direction, Luke Dec 22); full queued
  records live on the hidden Queue Data sheet. First queued
  lead loads into the form on open and after each save; form
  value edits write back to the queued record. Dashboard shape
  (Luke, Dec 22): 50 rows x columns A:H (H buffer), gridlines
  off, Notes merged E5:G6, Log call time tick-box below Call
  time (also CRM Menu -> Log call time). Queue import fills
  everything already known: phone cleansed to digits, Assigned
  Rep defaulted to the owner, First/Last Name split, full
  address composed/split, City & Province combined, form-label
  aliases (Intent, Position, Street Address, Postal/Zip...)
  resolved, feeder status words never entering the record.
- Email template starter files: working setup creates Drive
  folder MS-CRM Email Templates, one subfolder per brand, one
  HTML file per template category (lorem ipsum structure,
  placeholder brand image, placeholders listed), linked in
  Settings Template Links. Existing files/links never
  overwritten; CRM Menu -> Maintenance -> Create email
  template files... covers existing sheets/new brands. The
  email editor opens already loaded (queued lead + dashboard
  Info to be sent template); choosing a brand/template reloads
  it immediately, a missing template file prompts creating the
  starter file, an image address can be added per send, and
  Send email opens the same wide designer editor as
  template building, preloaded with the dashboard Info to
  be sent template and queued lead (a trigger cannot open
  a dialogue, so the menu summons it; the sidebar is too
  narrow for the email's two halves and stays calling-only). Info to be sent offers only the loaded
  lead brand's approved templates: Settings K2 holds a
  QUERY over Template Links W:AA (brand = dashboard Brand
  cell, Approved = TRUE) spilling titles down column K,
  created by setup/open so new working spreadsheets get it
  automatically. Template Links AA is the Approved stamp
  (Luke, Dec 25): new/existing templates start unapproved,
  the designer's Approved for send tick beside Save/Create
  stamps the Settings row, unapproved templates are never
  offered in Info to be sent / Send email and sendEmail
  blocks them plainly. Row text halves and the title are
  WYSIWYG contenteditable fields with a toolbar (bold,
  italic, underline, size, text colour with selection
  preview, alignment, lists, link); output is sanitized
  email-safe inline-styled HTML, placeholders preserved,
  plain-text templates still load. New/create template opens a section
  layout grid first (Luke, Dec 23): Section 1 hero banner
  and/or title text checkboxes; repeatable content rows
  between the title and the button — add as many as wanted,
  remove (minimum one) and reorder up/down; each row is
  Two halves (each half selectable text-or-image, text bound
  to its half) or Full width (one text-or-image block across
  the email), full width edge to edge, only text inset 20px
  (Luke, Dec 29, v84); saved layouts without a row mode
  open as two halves, unchanged; each row has an optional
  Background colour (picker confirming in place, No
  background to clear) across the whole row edge to edge
  in preview/send only — the editor card is not tinted
  (Luke, Dec 28-29, v75/v79);
  Section 4
  optional centre CTA button; Section 5 footer signature
  image/text toggle on a selectable footer background colour;
  brand colour for divider lines between sections. Brand card
  primary/secondary colours load with every template (edit,
  create, send, brand change; v78): a template with explicit
  saved colours keeps them, one without — starter templates
  included — previews/sends in the brand colours, never the
  hardcoded defaults. Picking/typing the secondary colour
  drives the footer background with it and confirms in place
  in every mode (v95); colour assignments are normalised so
  a picker never opens black on a stored variant. A block/run of several images is a badge grid (~160px inline), never stacked full-width banners — including badges baked width:100% before v93, repaired in preview and send (v96). Each email section is its own editor card (Colours, Header, Content rows, Call to action, Footer signature) labelled with its position in the email; Move up/down reorders whole sections and row arrows reorder rows inside their card — card order saves as layout.sectionOrder and drives preview and send alike (v97). Add-an-image-after-the-header inserts as a table row after the header/title (a paragraph inside the email table is foster-parented before it), and an empty rich field holding only `&nbsp;` adds nothing and never shows literally (v98). The calling sidebar/web app opens with a Brand selector (All brands, or one brand with its queue count) filtering the queue to that brand; the pick is remembered per person (UserProperties) and the sidebar reopens on it (v99). Picking a footer signature image switches the footer to that image (never silently ignored under a designed/text type), and footer text auto-contrasts its background so dark text never sits on a black footer (v100). A saved layout template edits in place: Edit saved template shows its layout grid and Save to template writes it back under the same title; the Drive picker targets image fields only, and a signature image saved into a row text field repairs into the footer on reopen/preview/send, row and beside image kept (v102). The layout-grid save button just before the preview reads Save Template (v103). Creating
  saves "<Title> - <Brand>.html" in Drive MS-CRM Email
  Templates/<Brand>/ and links it to that title for that
  brand. The editor lists images currently in the template
  with Remove buttons. Generated HTML is email-client safe:
  table layout, inline CSS only, MSO conditional 640px
  wrapper for Outlook; size guard warns over 90KB and blocks
  save/send over the 102KB Gmail clipping limit. The layout
  is embedded in the template file, so reopening the
  designer restores every row in order.
- Saving a call outcome writes one surgical row to the master
  CRM sheet (matched by Customer Number + Brand), stamps notes
  and Last Contacted, and books the follow-up at the next free
  slot inside the owner's working hours — Calendar event and
  Task created with it. One master CRM across brands; the Brand
  column keeps every lead attributable. Brand follows the lead
  automatically, stamped by the feeder compiler, never picked
  by hand.

**Feeder spreadsheet** (one per brand) — sheets: Welcome (big
merged "<brand> leads" title screen, gridlines off), Lead Compiler,
Already Added, Field Map, Settings, and lead source sheets
(Meta / Canadian / American / Trade Show Leads, Flagged Leads).

- CRM Menu → Add a lead sheet… (feeder, Luke Dec 22) creates a
  new lead sheet or adopts an existing sheet of that name:
  Field Map column plus Import?/Status preparation, so Map
  source headers and Compile recognise it; its name becomes
  the Lead Source stamped at compile. Paste leads from column
  C, beside Import?/Status.
- Raw leads are pasted into a source sheet exactly as they
  arrive. The Field Map (sources across the top, one CRM field
  per row) maps source headers to CRM fields; unmapped headers
  open a mapping dialogue, defaulting to "add as new CRM
  field" so all fields import. Saving mappings is batched — one
  Field Map read, mappings applied in memory, one write per
  changed column, and compile status write-backs batched by run
  (Luke, Dec 30, v101; the per-mapping re-read/cell-write loop
  took ~2 minutes). The dialogue shows one spinner, the black
  pill; the save button greys with plain text. Unknown fields become real CRM
  fields flowing compiler → brand page → dashboard → CRM.
- Only ticked (`Import?`) source rows compile; Status is
  written back to the source sheet. Compiler headers are
  identical to the master CRM headers, led by a generated
  brand-prefixed Customer Number (the stable ID that keeps
  checkboxes glued to the right lead), with Brand and Industry
  stamped on every row.
- Brand/industry exclusions (a brand that must never be sold
  into an industry) are rows in the Settings Brand Industry
  Exclusions table — configuration, not code.

Mapping lives only in feeders; nothing about mapping touches
the working spreadsheet.

## Architecture

```
                 ┌──────────────────────────────┐
                 │  Shared library (MSCRM)      │
                 │  Blueprints · Shared         │
                 │  Feeder · Working            │
                 └──────────────┬───────────────┘
            calls with spreadsheetId (library never
            assumes an active spreadsheet)
        ┌───────────────────────┴───────────────────────┐
┌───────┴───────────────┐                   ┌───────────┴───────────┐
│ Bound script:         │                   │ Bound script:         │
│ working spreadsheet copy    │  IMPORTRANGE      │ feeder spreadsheet copy     │
│ (Menu/Sidebar/WebApp) │ ◄──────────────── │ (same bound files)    │
└───────────────────────┘   brand page      └───────────────────────┘
```

### Library modules (`next/library/`)

- **Blueprints.js** — configuration the library reads: sheet
  inventories per role, CRM headers, seed dropdown lists,
  generic template keys, working-hours/call-length defaults,
  the Settings seed (key, default, copy-on-transfer flag), and
  the Dashboard Header Location table. Updates are additive:
  existing copies gain missing sheets/headers, data is never
  deleted.
- **Shared.js** — settings storage (including the
  `USER_BRANDS` list: `getBrands`/`setBrands`/`addBrand`,
  de-duplicated and mirrored into the Settings Brands dropdown
  column), sheet helpers, first-open setup and authorization,
  transfer wipe (data cleared to headers, Field Map kept,
  per-setting Copy? flags decide what carries over),
  create-sheet-from-template, brand/industry exclusions, and
  the working-hours follow-up slot finder.
- **Feeder.js** — feeder spreadsheets, source-sheet preparation
  (Import? checkboxes + Status), the Field Map grid and
  header-mapping state/dialogue support, the lead compiler,
  take-lead (compiler → Already Added), feeder status.
- **Working.js** — working spreadsheets and brand pages (generation,
  feeder connection, import formula), Template Links seeding,
  brand-page tick handling and filtering, the calling queue,
  save-outcome, the Action Dashboard form builder, and the
  email system (below).

Every public library function takes `spreadsheetId` from the
bound wrapper; role modules mean a feeder never runs working
code and vice versa. JSDoc block before every function.

### Bound scripts (`next/template/`)

Deliberately thin wrappers, identical in every copy — all
behaviour is library-side, so one library deployment updates
every sheet:

- **MS_CRM_Menu_Script.js** — staged menu: first run only
  CRM Menu → Set up this spreadsheet… and Show Getting Started page; working
  spreadsheet after setup/claim but before any feeder exists
  only CRM Menu → Add a feeder spreadsheet… (one dialogue:
  create a new feeder or connect an existing one), CRM Menu →
  Your details… and Show Getting Started page; once a feeder exists the full
  sorted menu (operational top-level — Open calling sidebar,
  Send email…, the Build or edit email templates submenu
  (Templates… / Footers… / Call to actions… designers), Your details…,
  Show Getting Started page; manual/maintenance under
  CRM Menu → Maintenance — Add a feeder spreadsheet…,
  Disconnect a feeder spreadsheet… (pick a connected feeder,
  confirm; only its Settings record, brand-page import and
  remembered ID clear — feeder spreadsheet and leads untouched,
  menu restages), Filter brand page…, Create new working spreadsheet…, force
  functions). Feeder menu likewise (Compile leads, Add a lead sheet… and
  Feeder status top-level, manual items under Maintenance).
  Brand-page ticks run on an installable (authorized) edit
  trigger installed on open/authorize — never a simple onEdit,
  which cannot open spreadsheets by ID and died silently
  (Luke, Dec 22) — and already-ticked leads are swept into
  the dashboard queue on open. A feeder created through
  Add a feeder arrives already set up for its creator
  (SETUP_COMPLETE stamped, personal flag recorded; a feeder
  with FEEDER_BRAND set and connected back to its working
  spreadsheet counts as set up) — opening it shows the
  operational feeder menu, never the setup toast/dialogue.
  Role is designated in Settings (`SHEET_ROLE`) at creation and
  always wins, so renaming a spreadsheet cannot change it; a
  title containing "Feeder" is only a backup when `SHEET_ROLE`
  is missing or invalid, and the inferred feeder role is then
  stamped back into Settings.
  Feeder spreadsheet IDs are
  also remembered per person in UserProperties, keyed by
  working spreadsheet ID + brand, as an additional
  feeder-exists signal alongside Settings AB:AC (the shared
  record),
  onOpen/onEdit triggers, dialogue openers, and `api*`
  pass-throughs the HTML dialogues call via `google.script.run`.
- **MS_CRM_Sidebar_Script.js / MS_CRM_WebApp_Script.js** —
  one-function shells serving the calling app HTML (desktop
  sidebar / phone web app). The web app is deployed from each
  spreadsheet's bound project, never from the library.
- **HTML dialogues** — Setup (brand rows with add/remove;
  on success it chains automatically into Your details, and
  saving that chains into Add a feeder — skipping/closing
  any step stops the chain gracefully), Your Details
  (personal information saved into Settings for email
  sign-offs), Create Sheet / Add a Feeder (create new or
  connect existing, chosen inside the one dialogue),
  Map Headers, and Email (below). Dialogue standard: friendly concise
  instructions with an example, easy-read sans-serif.

HTML lives in separate project files, never embedded in a
script file, and a `.gs` and `.html` file never share a base
name (the editor rejects it) — hence the `_Script` suffixes.

## Brands are settings, not code

- `USER_BRANDS` in Settings is the single source of brands
  (comma-separated). It seeds empty; the setup dialogue's brand
  rows are where the owner enters their brands.
- Creating a feeder from the working spreadsheet (or connecting an
  existing one) adds its brand to `USER_BRANDS` if new,
  creates the brand page with its live import, and seeds that
  brand's Template Links rows. A future brand needs no code
  edit.
- The feeder stores its brand and its working spreadsheet's URL in
  its own Settings; the working spreadsheet stores feeder URLs per
  brand. The sheets know each other both ways.
- A transferred copy wipes brand-bearing tables (Template
  Links, feeder URLs, exclusions, brand list), so the next rep
  starts with no brands and enters their own.

## Email system

- **Per-brand templates, same titles.** Every brand is seeded
  with the same 15 generic template keys (Introduction,
  Voicemail Left, General Info, Product 1, Product 2, About
  Us, Website Info, Pricing, Follow-up 1–3, Re-engagement,
  Retail - General Info, Retail - Product 1, Retail -
  Product 2). The variant sent follows the lead's stamped
  Brand automatically. Brand-specific product keys are extra
  rows the owner adds.
- **Storage:** Settings Template Links table (Brand | Key |
  Link | Subject). Link points at the brand's template file in
  Drive; subject is per brand per key. Brand-agnostic starter
  templates for all 15 keys are in `email-templates/` —
  owners replace them per brand.
- **Placeholders** are `[BRAND]`, `[FIRST_NAME]`,
  `[SALON_NAME]`, `[CUSTOMER_NAME]`, `[BOOKING_LINK]`,
  `[SENDER_NAME]`, `[SENDER_PHONE]`, `[SENDER_EMAIL]`,
  `[COMPANY_NAME]`, `[COMPANY_ADDRESS]`, `[COMPANY_PHONE]`,
  `[WEBSITE]`, `[TAGLINE]` — filled from the lead and Settings
  at send time, in the subject line exactly as in the body
  (editor-passed subjects included; the saved template keeps
  its placeholders). Shared tokens are listed beside the field
  each comes from in the Settings placeholder reference table
  (AQ:AS — Placeholder | Fills with | Comes from) and the
  Settings dialogue's general reference, refreshed on every
  dashboard load and at setup so they never drift from the
  code. Brand-specific tokens
  ([BRAND_LINK]/[AFFILIATE_LINK]/[BRAND_LOGO]) are listed on
  each brand card beside their fields instead (v74) — the
  general Settings area carries shared settings only.
- **Sender per brand** via Gmail "Send mail as" aliases: a
  `SENDER_<BRAND>` setting naming a verified alias; the code
  picks the alias by the lead's Brand and falls back to the
  account address. Duplicate sends are blocked by a send
  token.
- **Send email** (working spreadsheet: CRM Menu → Send
  email…; Luke Dec 25): the SAME wide designer editor as
  creating a template, preloaded with the dashboard Info to
  be sent template (approved only, brand follows the lead)
  and the queued lead. A template selector at the top lists
  the lead brand's approved titles, preset to the Info pick;
  selecting one instantly loads it (send-only edits reset).
  Otherwise it opens preview-only — no editable
  fields visible, exactly as the recipient sees it — with
  the Send button sticky at the bottom beside the recipient.
  "I want to edit this" reveals the editing fields above the
  preview (WYSIWYG text halves, added line, image swap,
  subject, call to action); toggling off returns to
  preview-only with edits retained. Adjustments apply to
  this send only and never save back; the footer is already
  attached. The old narrow send dialogue and sidebar email
  preview are retired.
- **Build or edit email templates** submenu — the designers:
  *Templates…* creates a template from the section layout
  grid (its title joins the Send email dropdown for the
  brand) or edits a saved template's subject, wording and
  images (raw text, placeholders unfilled; Save writes into
  the Drive template file, header and designed-footer marker
  preserved); *Footers…* designs the separate footer for each brand
  templates reference by marker; *Call to actions…* is the
  expandable per-brand library of named buttons (title,
  button text, link — `[BOOKING_LINK]`, website, any URL —
  colour) stored in the Settings Call to Actions table
  (AK:AO), seeded with a default "Book a call" per brand.
  A chosen call to action renders above the footer with link
  placeholders resolved at send.

## Copy workflow (Template CRM)

New sheets are made by Drive-copying the template spreadsheet
— a code-created bare spreadsheet cannot carry the bound
script, HTML files, or library pin, but a copy carries all
three. The create menu does this in one step (copy, wipe to
headers, run setup for that role — setup always makes a working
sheet; feeders are assigned automatically on creation). First open on a fresh
copy runs the setup dialogue by itself until setup completes:
it walks the owner through script authorization (bound script
and library alike), their details, and their brand list.
There is no role choice: a new setup is always the working
sheet, and every spreadsheet created after it is a feeder. One-time IMPORTRANGE Allow-access click per
feeder. Handing a copy to another salesperson is the same
flow: their first open wipes the previous owner's data and
brands, keeping structure and the Field Map.

## Deployment rules

- **Always deploy a numbered library version and pin bound
  projects to it. NEVER pin a bound project to a library in
  development mode.** Lesson learned Dec 15, 2026 the hard
  way: with a development-mode pin, `google.script.run` calls
  from HTML dialogues fail with "NetworkError: Connection
  failure due to HTTP 404" and never reach the server (no
  execution logged), while editor runs work fine — it looks
  exactly like an auth/cookie/multi-account problem and cost
  hours. Library fixes therefore need a new numbered version
  plus a pin bump on each bound project.
- Deployment and live-testing are the owner's gate; code is
  tested on a fresh template copy, never first on the live
  working spreadsheet.

## Development (clasp)

Code is edited locally and pushed with
[clasp](https://github.com/google/clasp) (Google's Apps Script
CLI) instead of copy-pasting into the editor:

- `next/library/` — the vNext shared library project.
- `next/template/` — bound project files for the template
  spreadsheet (copies inherit them).
- `next/feeder-brand-1/` — a live feeder's bound project; kept
  byte-identical to `template/` except `.clasp.json`.
- `library/` + `bound/` — the previous single-brand system,
  cloned as the baseline; untouched by vNext work.
  **Warning — brand-scrubbed archival copies, not deployable:**
  these folders have had every real brand/company name replaced
  with generic equivalents (Brand 1/2/3, "CRM" menu naming,
  example.com addresses, neutral colours) so the repo can be
  public. They therefore DIVERGE from the live workbook's bound
  project and library. Never `clasp push` them to the live
  sheet as-is — menus, branding, seed lists and header-matching
  strings would change. Restore the real branding first, or
  treat them as read-only reference.
- Syntax-check edited JS with `node --check` before pushing;
  commit locally with git (`tools/` is gitignored; the clasp
  token lives outside the repo and is never committed).
- Type-check the JSDoc before pushing:
  `tools/node_modules/.bin/tsc -p tsconfig.json`
  (install once: `cd tools && npm install --save-dev typescript
  @types/google-apps-script`). Data models are the `@typedef`s
  in `next/library/Types.js` (comments only, no runtime code);
  `types/mscrm.d.ts` declares the bound projects' `MSCRM`
  library symbol for the checker and is never pushed. New
  functions get typed JSDoc (`@param`/`@returns`) using those
  typedefs, and a new shape gets a typedef in Types.js. The
  check covers `next/library/` + `next/template/`;
  `next/feeder-brand-1/` is excluded as a byte-identical copy
  (keep it in sync when template files change).
- Unit tests live in `tests/` (outside the clasp folders, so
  nothing test-related is ever pushed to Apps Script) and run on
  Node's built-in test runner — no extra dependencies:

  ```
  node --test tests/*.test.js
  ```

  One test file per library module (`shared` / `feeder` /
  `working` / `blueprints`) plus `template` for the bound
  scripts. `tests/helpers/harness.js` evaluates the real source
  files in a `vm` context against in-memory mocks of the Apps
  Script services (SpreadsheetApp grid, DriveApp, GmailApp,
  CalendarApp, Tasks, HtmlService/Ui, Session, Utilities,
  PropertiesService, LockService, ScriptApp); its header comment
  states what the mocks do and do not model (formulas are stored,
  not calculated; HTML dialogue client JS is not run).
  `tests/coverage.test.js` fails the suite when a function has no
  test naming it.
- **Definition of done:** a new function means a new unit test
  for it, typed JSDoc, and both checks green before commit or
  deploy — `tools/node_modules/.bin/tsc -p tsconfig.json` and
  `node --test tests/*.test.js`.

## Repo layout

```
SPEC.md               design decisions record
email-templates/      15 brand-agnostic starter templates
brand-templates/      per-brand template set examples (Brand 1/2)
brand-research/       brand research examples (Brand 1/2)
next/
  library/            Blueprints / Shared / Feeder / Working
  template/           bound scripts + HTML dialogues
  feeder-brand-1/        live feeder bound copy (in sync)
library/  bound/      previous system baseline clone
tests/                unit tests (node --test; never pushed)
```


## Getting Started sheet and Settings guide

The first sheet is **Getting Started**: first-setup steps, what
authorization will ask, tutorials/FAQs, and a Settings guide with
a section per setting. Each setting name on the Settings sheet is a
rich-text internal link to its Getting Started section (values untouched).
Getting Started is the only visible sheet while first run is pending.
After setup or an Already-mine claim the role sheets are exposed
and Getting Started stays visible as the guide until the first feeder
spreadsheet is added (CRM Menu → Add a feeder
spreadsheet… — create new or connect existing in the one
dialogue; the feeder-only menu's job, alongside CRM Menu →
Your details…; later feeders via CRM Menu → Maintenance →
Add a feeder spreadsheet…), then it
hides; CRM Menu → Show Getting Started page brings it
back any time. To test
first run again on a spreadsheet already recorded as yours, use
CRM Menu → Maintenance → Reset first-run (testing)… — it
disconnects ALL feeder spreadsheets (remembered feeder IDs forgotten,
Settings feeder records and brand-page import formulas cleared;
feeder spreadsheets and their lead data untouched), clears your
personal setup flag, stamps SETUP_COMPLETE FALSE (so menu
staging stays setup-only even if the per-person flag read is
stale), shows Getting Started, hides the other
sheets, and restores the setup-only menu, so you can start fresh. A
reset run before that stamp existed self-heals on open: flag
definitively absent and no feeder connected stamps SETUP_COMPLETE
FALSE, so the setup-only menu and Getting-Started-only visibility
return without a manual Settings edit. If a
Settings link will not jump while Getting Started is hidden, show it
first, then click the setting name again.

The second sheet is **Welcome** — on the working spreadsheet it
describes what the system does, with the system overview and flow
diagram seeded once at the top, gridlines off. On a feeder
spreadsheet Welcome is instead a big merged title screen
("<brand> leads", Arial 95, centred, gridlines off,
trimmed to exactly A1:J17), seeded on
creation and migrated onto existing feeders whose Welcome is
empty or holds only the seeded overview; owner content there is
preserved. On open, any content on the default
Sheet1 is moved into Welcome (appended below existing content
under a separator, verified by readback) and Sheet1 deleted. Getting Started was formerly named Welcome;
the rename happens in place so content and Settings-guide
links survive.

- Info to be sent pick opens the send editor preview-only (onEdit attempt, LAST_EDITOR_OPEN_RESULT diagnostic; CRM Menu → Send email… always opens it — no dashboard button, removed Dec 27). Send editor is the regular template editor identical (main header image, title, content rows, CTA, footer, colours); bottom buttons by mode (Luke, Dec 29): editing shows only Save edits (saves template, Approved stamp preserved, back to preview) / Cancel edits (discard to preview); preview shows only Send (sends, confirms, closes editor) / Cancel (close). Designer edit/create views likewise gain Cancel edits.

- Settings interface (v71, Dec 28): CRM Menu → Settings… edits every
  setting in one wide dialogue — Your details, brand cards (name,
  Industry dropdown, logo + Drive picker, primary/secondary colours,
  brand page + affiliate links, connected feeder link/state, CTA list
  + designer jump, Add another brand; rename migrates records),
  working hours/call length, email defaults, Appearance colours
  (SHEET_BG_COLOR/FORM_CELL_COLOR/BORDER_COLOR theme dashboard +
  every dialogue/card) + menu name, dropdown lists, Help tutorial
  video link (CRM Menu → Watch the tutorial; Getting Started),
  shared placeholder reference (brand placeholders
  [BRAND_LINK]/[AFFILIATE_LINK]/[BRAND_LOGO] listed on each
  brand card, v74), read-only system settings. Users need only leads
  page + dashboard day to day. New Status retired: not seeded,
  not offered, existing column data untouched. Email content-row
  halves stack full-width under 620px (mobile); desktop/Outlook
  keep two columns. Jumping from a brand card to Call to actions
  saves Settings first (validated; refusal stays in Settings) and
  the designer offers Back to Settings (v73, Dec 28); Close with
  unsaved changes asks twice.


v76 (Dec 28): WYSIWYG toolbar pinned sticky at top of template/send editor; pasted headings h1-h6 render as styled divs (size/weight/alignment/line-height/letter-spacing/text-transform/margin preserved) so preview matches editor and send.
v77 (Dec 29): WYSIWYG in every text field — email text, footer text, added line and legacy send text converted from plain textareas to contenteditable; toolbar moved top-level pinned above edit/create/send-edit views (hidden preview-only); rich added/edited/footer text sanitized to email-safe inline styles in preview/send.
v80 (Dec 29): preview renders both halves/full rows exactly as sent — a half set to Image but holding words renders/saves as text, empty image halves/footer images are omitted, and prepareEmail cleans dead buttons/images (empty CTA href takes booking/brand link or becomes plain, empty/prose img removed/repaired) so preview = send even for templates saved earlier. Section 4 loads pre-made call to actions from the brand library dropdown; template name picker offers pre-made names with two-tap overwrite confirmation; brand-colour divider line toggles per section break (each row, Section 4, Section 5; master switch sets all); brand card From name (BRAND_<KEY>_FROM_NAME) is the sender display name per brand, falling back to the user name.

v81 (Dec 29): Today & pipeline dialogue (mock-up approved) — daily counts (overdue/due today/new/no next step), one-click calling queue, pipeline board by stage with brand filter and neglected flags, individual client stage/history/next-step booking, reporting (today/week/month contacted + converted, by brand/source), all from real CRM + Queue Data records. Speed/preload round: CacheService for Settings dialogue, Send-email editor and Today state (short TTL, invalidated on every save/tick/outcome/settings change), theme CSS cached in the bound script, warm-on-open preloads Settings + likely email template + Today in the background, Material spinner/skeleton first paint with elapsed seconds in dialogues. CardService deliberately not used for the editor/Settings (no custom HTML/WYSIWYG, narrow cards, add-on publish burden); sidebar cards remain a later narrow option only.
v82 (Dec 29): phone numbers display in standard format (913) 268-3427 — brackets around the area code, leading 1 dropped — in the calling sidebar (large full-width line at the bottom of each lead card), web app, dashboard form and A:G queue, and Today & pipeline. Display only: stored records keep raw digits, form write-back cleanses to digits, non-North-American/short numbers are left as readable as they arrived.
v82 (Dec 29, cont.): per-field WYSIWYG toolbar directly above each text box (no hovering sticky bar; selection saved/restored so centre/size/bold work on the selected text); per-row Space around row (Normal/Small/Tight/None) in preview and send; calling sidebar Email field (confirm/record, saved with outcome) plus Log call time and Send email quick-selects beside Status/Follow-up/Info; saved layouts carrying system-default greys (#4a5568/#f3f0ea) now yield to brand-card colours on load/preview/send (General Info), user-picked colours preserved.
Ranked speed list completed in v81: advanced Sheets batchGet (Today CRM+Queue) and batchUpdate (next-step scattered writes) with ordinary-read/write fallback, LockService around queue writes, one fat state call per dialogue (Settings/Send/Today), Drive picker images load only on picker open (lazy), editor shell paints spinner/skeleton before state. Skipped per evaluation: CDN frameworks, library removal, UrlFetch.

v84 (Dec 29): no width margins in email templates (Luke, recreating the brand web page) — every row full width edge to edge; images, row backgrounds and divider lines flush; only text keeps a small 20px edge inset (12px inner gutter between halves, preserved when halves stack on mobile). Halves and full-width rows, preview = send, Outlook MSO wrapper unchanged.

v85 (Dec 29): editor loading fix — v82 row-spacing edit duplicated `function makeRow` in TemplateDesigner.html, a syntax error that killed the whole dialogue script so Send email/Templates never called for state and sat on loading with blank fields. Fixed in all bound copies; regression test parses every dialogue script in both bound trees.

v86 (Dec 29): row margins top and bottom separately (Luke, watching the edit) — radio-style checkboxes None/Small/Medium/Large above each row (Space above row) and below each row (Space below row), no dropdown; preview = send; saved templates default Medium (old Normal 24px) unchanged, legacy single spacing still honoured.

v87 (Dec 29): editor halves stay half — left/right row columns are equal flex with min-width 0 and rich fields wrap anywhere, so a long image URL no longer takes two-thirds and squeezes the text to one-third.

v88 (Dec 29): busy feedback — Save/Send/designer/Settings/sidebar actions put a Material spinner and Saving…/Sending… with elapsed seconds on the button itself plus a fixed status pill visible while scrolled, then ✓ Saved/Sent (or ⚠ plain failure); a greyed button never reads as frozen.

v89 (Dec 30): a lone Google Drive file link pasted where a footer/row image belongs renders as the image (preview and send; Drive images embed inline on send), never as raw link text between dividers; labelled Drive links stay links. Dialogue previews show Drive images via thumbnail so the footer/hero/row image is visible before sending.

v90 (Dec 30): layout templates save/reload round-trip identical — designer Edit save no longer rebuilds a layout template from derived plain text (which dropped rows/images/CTA/footer: plain text, Book a call (), raw footer link); it saves subject + Approved only, layout edits save from the grid. collectLayout carries CTA title/colour and divider toggles. Template/footer saves invalidate caches so an approved template appears in Send/Info lists at once; create message says plainly when unapproved templates will not list.

v91 (Dec 30): footer image ordering — a row holding only the footer Drive link is lifted to Section 5 after the call to action (build, prepareEmail cleanup and grid preview alike), never above the awards text/CTA; preview equals send.

v92 (Dec 30): pasted pictures save as pictures — pasting an image into any WYSIWYG field uploads it to Drive MS-CRM Email Templates/Pasted images (PNG/JPEG/GIF, about 2 MB cap, plain refusal otherwise) and places it in the field; it embeds inline (cid:) on send. Sanitizer keeps https/Drive img, drops data-URL img rather than bloating past the size guard.

v93 (Dec 30): editor order/preview fixes — inline pasted/badge images keep their size/grid in preview and send (only explicitly full-width images block out; hero/footer height auto, not cropped); footer signature field populated from the saved/lifted/designed footer image; call to action has one source (Section 4; the send picker mirrors it, never a second button); preview From shows the brand From name when set; Add a line/image after the header sits by the header, subject first; preview is a prominent bordered card, exactly as it sends.

v94 (Dec 30): editor field order — Pick an image from my Drive is the last field before Preview; Add a line/image after the header stays by the header inside the grid (runtime no longer moves send extras out of the grid, which had landed them between Pick image and Preview) and the send call-to-action picker sits in Section 4.
