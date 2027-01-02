# Glossary — canonical domain language

This file is the canonical language of the project. When a term is
resolved or changed in discussion, update this file immediately, in
the same change. Challenge any use — in code, docs, menus, or
conversation — that conflicts with a definition here; either the use
is wrong or this file is, and one of them must be fixed.

Definitions state meaning and boundaries: what a term is and what it
is not. Implementation detail belongs in `SPEC.md`, `README.md`, and
the code, not here. No real brand or company names appear in this
file; brands are referred to generically (Brand 1, Brand 2, …).

Terms are grouped by area. Within a group, read top to bottom:
later terms build on earlier ones.

## Sheets and roles

**Spreadsheet** — The entire document: the whole file, containing
every sheet in it (Luke, Dec 22, 2026). A working spreadsheet and a feeder
sheet are each one spreadsheet despite their established names; the
role belongs to the spreadsheet. Never use "spreadsheet" for one
page inside the document — that is a sheet.

**Sheet** — Each individual page within a spreadsheet: Getting Started,
Welcome,
Settings, Action Dashboard, CRM, a brand page, a source sheet, the
Field Map, and so on (Luke, Dec 22, 2026). Never called a "tab" —
in conversation, menus, dialogues, help text, and docs, each one is
a sheet. Code identifiers that predate this rule (e.g. a `tabs`
property) may keep their names where renaming would risk breakage;
the wording shown to people always says sheet.

**Multi Sheet CRM** — Luke's live daily system (Dec 18, 2026 naming):
the workbook he calls from, with its bound engine, FIELD MAP, Setup
sheet and lead sheets. Distinct from the Template CRM; changes to one
never imply changes to the other.

**Template CRM** — The new templating system still in progress
(Dec 18, 2026 naming): the brand-agnostic library, feeder/working
roles and template copy workflow described in this glossary and
`SPEC.md`. Not yet Luke's daily system.

**Template spreadsheet** — The one master spreadsheet that is
Drive-copied to create every other sheet in the system. A copy
carries the bound script, the HTML dialogues, and the library pin
with it; a bare spreadsheet created by code cannot. The template
itself is not a working spreadsheet or a feeder and holds no live leads.

**Role** — Which of the two jobs a copy of the template does:
*working* or *feeder*. Never chosen by the user: setup always
makes a working spreadsheet, feeders are assigned automatically
when created from the menu and designated in Settings
(`SHEET_ROLE`) at creation, fixed for that copy. Renaming the
spreadsheet never changes its role; a title containing
"Feeder" is only a backup signal if `SHEET_ROLE` is missing or
invalid, in which case feeder is inferred and stamped back
into Settings. Only that role's
code and menus run in a copy; a feeder never runs working code and
vice versa. Role is a property of a spreadsheet, never of a lead or
a person.

**Working spreadsheet** — The one spreadsheet per salesperson where
calling happens. Holds the Action Dashboard, the master CRM sheet,
CRM Sync, Settings, and one brand page per brand. It receives leads;
it never imports or maps raw lead data — mapping lives only in
feeders. Not a per-brand sheet: one working spreadsheet serves all of the
owner's brands.

**Feeder spreadsheet** (feeder) — One spreadsheet per brand, upstream of
the working spreadsheet. Holds the Welcome title screen (big merged
"<brand> leads", gridlines off, trimmed to A1:J17), the lead source sheets, the Field Map,
the Lead Compiler, Already Added, Flagged Leads, and Settings. Raw leads
enter here and leave standardized. A feeder knows its own brand and
its working spreadsheet's URL; it is not where calls are made and holds no
call outcomes.

**Brand page** — A sheet on the working spreadsheet, one per brand in the
brand list, named for that brand. It lists that brand's untaken
leads, live-pulled from the brand's feeder Lead Compiler, with a Use
checkbox and a Status column beside each lead. It is a window onto
the feeder, not a store: the leads themselves live in the feeder
until taken. Not to be confused with a source sheet (raw, in the
feeder) or the call queue (taken, on the Action Dashboard).

## Leads and their fields

**Lead** — One prospective customer business/contact, as a row. A
lead exists in exactly one stage at a time: raw on a source sheet,
compiled on the Lead Compiler (seen via the brand page), taken onto
the Action Dashboard, or saved in the master CRM. "Lead" names the
prospect, not the row's location; stage words (raw, compiled, taken,
saved) say where it is.

**Customer Number** — The lead's stable identity, generated when the
lead is compiled, prefixed by brand. It is what keeps checkboxes,
statuses, and saved outcomes attached to the right lead as rows move
and shift. It is not a row number, not assigned by hand, and never
reused for a different lead. A saved outcome is matched back to its
CRM row by Customer Number together with Brand.

**Brand** (on a lead) — Which brand the lead belongs to. Stamped
automatically by the feeder that compiled it — the brand follows the
lead from its feeder through the brand page into the master CRM. It
is never picked by hand per lead. Distinct from the brand list,
which is the owner's set of brands; Brand is one lead's value from
that set.

**Lead Source** — Where the lead came from: the route it arrived by
(the source sheet it was pasted into, e.g. a social-media export, a
vetted list, a trade show). Set from the route label at compile
time, never read from a column in the raw data. Not Intention: source
is origin, intention is purpose.

**Intention** — What the lead plans to use the brand's products for
(e.g. retail, consumer, wholesale use). Comes from the lead's own
answers where the source data carries them. Not Lead Source: a lead
from one source can have any intention.

**Industry** — The lead's sector label (e.g. salons & spas,
manufacturing, restaurants, healthcare). Every lead carries one,
filled from the source data where present and assigned during import
where not; `Unassigned` means not yet classified, not a sector of
its own. Industry is what brand/industry exclusions and brand-page
filtering act on. Not Lead Source (origin) and not Intention
(purpose).

**CRM field / CRM header** — One standardized column of lead data
(Customer Number, Brand, Industry, Lead Source, Phone, …). The set
of CRM headers is the common shape every stage shares: Lead
Compiler, Already Added, Flagged Leads, call queue, and master CRM
all carry the same headers, so a lead moves between them without
translation. The set is a superset — a field only one source
supplies still becomes a real CRM field; sparse columns are normal.
Not a source header, which is whatever a raw export happened to call
the column.

**Status** — Ambiguous on its own; always qualify it. The project
has several distinct statuses (below) and they must not be conflated:
source-sheet Status (import outcome), brand-page Status (new / in
dashboard / saved), CRM Status (already sent to CRM), and the
call-outcome Status / New Status pair on a saved lead.

**Status / New Status** (call outcome) — The pair recorded when a
call outcome is saved. *Status* is the disposition of the work
(in progress, save to CRM, on hold, dropped); *New Status* is where
the relationship stands (just arrived, initial contact, pricing
sent, negotiating, customer, …). Neither is CRM Status, which only
records that a lead reached the CRM.

**CRM Status** — A marker stamped on a lead's source record saying
it has already been sent to the CRM (`already sent to CRM`). Its job
is preventing a duplicate send; it says nothing about the
relationship's stage. Not Status / New Status (call outcome), and
not the source-sheet Status write-back (import outcome), though all
three live near the lead they describe.

## Feeder: import and compile

**Source sheet** (lead category sheet) — A sheet in a feeder holding raw
leads of one category/route, pasted exactly as they arrive, headers
and all. Seeded categories include Meta Leads, Canadian Leads,
American Leads, and Trade Show Leads; a new lead source means a new
source sheet plus its Field Map column. Raw data is never edited into
CRM shape here — standardization happens at compile. The sheet's name
is the Lead Source stamped on every lead compiled from it. Added via
CRM Menu → Add a lead sheet… in the feeder (Luke, Dec 22), which
creates the sheet or adopts an existing sheet of that name and
recognises it with a Field Map column plus Import?/Status columns;
leads paste from column C, beside Import?/Status.

**Import? checkbox** — The tick box in column A of a source sheet by
which the owner selects which raw rows compile. Only ticked rows
compile; an unticked row is left exactly as it is. It selects for
import only — it does not mean the lead is taken, contacted, or
saved.

**Status write-back** — The outcome compile writes into column B of
the source sheet for each row it considered: `Imported`, `Flagged`,
`Duplicate`, or `Not imported`. It is the source sheet's record of
what compile did, so the owner can see a row's fate without leaving
the raw data. It is written by compile, never by hand, and is not
CRM Status.

**Field Map** — The feeder spreadsheet that declares how each source sheet's
headers translate to CRM fields: source sheets across the top,
one CRM field per row down column A, each cell naming the source
column(s)
that supply that field. Blank means that source does not supply that
field. The Field Map is the only place mapping lives — nothing about
mapping touches the working spreadsheet — and it is configuration the
owner edits, not data: it survives a transfer wipe intact.

**Header mapping** — The act, via the mapping dialogue, of deciding
what an unmapped source header means: which existing CRM field it
supplies, or that it becomes a new CRM field. The default is "add as
new CRM field", because the rule is to import all fields if
possible; a field is dropped only by an explicit choice, never by
being unknown. Saving is batched (v101): one read, in-memory
apply, one write per changed column; one black-pill spinner only.

**Compile** (verb) — Running the feeder's standardization pass:
ticked source rows are translated through the Field Map into CRM
shape, stamped with Customer Number, Brand, Lead Source, and
Industry, checked against exclusions and duplicates, and placed on
the Lead Compiler — with Status written back to each source row.
Compile moves leads from raw to available; it does not take,
contact, or save them.

**Lead Compiler** — The feeder spreadsheet holding compiled, untaken leads
in full CRM form, ready to be taken. It only ever shows fresh,
untaken leads: a lead that has been taken, flagged, or found to be a
duplicate never (re)appears here. It is the single list the brand
page pulls from. Not a source sheet (raw) and not Already Added
(taken).

**Flagged Leads** — The feeder spreadsheet holding compiled leads that a
brand/industry exclusion bars from this brand (e.g. a brand that
must never be sold into a given industry). Flagged leads are kept in
full CRM form as a record and to stop them being re-imported as new;
they are not offered on the brand page. Flagging is a routing
decision by configuration, not a judgement on the lead's quality.

**Brand Industry Exclusions** — The Settings table of
brand/industry pairs that must not be sold into each other. A
compiled lead matching a row is flagged instead of offered.
Exclusions are configuration rows the owner adds, never rules in
code, so the same system serves brands with different restrictions.

**Duplicate** — A raw row whose lead identity already exists on the
Lead Compiler, in Already Added, or in Flagged Leads. Duplicates are
skipped at compile and marked as such in the Status write-back, so
the same prospect is never offered twice and a taken lead is never
resurrected by a re-import.

## Working spreadsheet: taking, calling, saving

**Use checkbox** — The tick box in column A of a brand page.
Ticking it *takes* the lead. Distinct from the Import? checkbox,
which selects raw rows for compile in the feeder.

**Taken lead** — A lead the owner has claimed for calling by ticking
its Use checkbox. Taking copies the lead into the Action Dashboard
call queue, removes it from the feeder's Lead Compiler, and saves it
in full CRM form to the feeder's Already Added sheet. A taken lead
never reappears on the compiler or brand page. Taken means claimed
for work, not yet contacted and not yet saved to the CRM.

**Already Added** — The feeder spreadsheet that is the back-end record of
taken leads, each kept in full CRM form, Customer Number and all.
It is what guarantees taken leads never reappear and re-imports are
recognized as duplicates. Despite the name it does not mean "added
to the CRM" — a lead lands here when taken, before any call outcome
is saved.

**Brand-page Status** — Column B of a brand page: `new`, `in
dashboard`, or `saved`, derived from whether the lead's Customer
Number is found in the call queue or the master CRM. It is a
read-only reflection of where the lead stands, never typed, and not
any of the other statuses.

**Action Dashboard** — The working spreadsheet's main sheet and main
viewpoint: the dashboard form at the top, the call queue below it.
It is where taken leads are worked. Not the master CRM (the
permanent record) and not a brand page (untaken leads).

**Dashboard form** — The call form at the top of the Action
Dashboard: one lead's fields laid out for use during a call, placed
according to the Dashboard Header Location table. It is a view onto
the lead being worked, built from that table; editing the table and
rebuilding changes the layout, not the data.

**Dashboard Header Location table** — The Settings table (working
sheet only) declaring which dashboard-form field sits in which cell
and in which direction its value lies. It is the owner's layout
specification for the form. It never belongs in a feeder — feeders
have no dashboard.

**Call queue** (calling queue) — The list of taken leads awaiting or
undergoing calls, below the dashboard form on the Action Dashboard.
Visible queue is an A:G summary only (Customer Number, Brand,
Company Name, Customer Name, Phone, Email, Lead Source; dashboard
columns beyond G deleted — one scrolling direction, Luke Dec 22);
full queued records live on the hidden **Queue Data** sheet, which
is what the sidebar / web-app calling app presents. The first
queued lead loads into the dashboard form on tick, on open and
after each save; form value edits write back to its Queue Data
record. Queue import preparation (Luke, Dec 22) fills everything
already known before the caller sees the lead: phone cleansed to
digits, Assigned Rep defaulted to the owner, First/Last Name
split, full address composed or split, City & Province combined,
form-label aliases resolved. The dashboard is trimmed to 50 rows
x A:H (H buffer), gridlines off, Notes merged E5:G6, with a Log
call time tick-box below Call time. A lead leaves the queue when its outcome is saved.
Not the brand page: the queue holds only leads already taken.

**Master CRM sheet** (CRM) — The working spreadsheet's sheet holding the
permanent record of every saved lead across all brands, one row per
lead, with the Brand column keeping each lead attributable. Saving a
call outcome writes here, matched by Customer Number + Brand, so
re-saving updates rather than duplicates. One master CRM across
brands — there is no per-brand CRM.

**CRM Sync** — The working spreadsheet's sheet carrying the same CRM headers,
reserved for mirroring/exchanging rows with an external CRM. It is a
sync surface, not a second master: the CRM sheet is the record, and
nothing is synced anywhere without the owner's explicit say-so.

**Save outcome** — Recording the result of working a queued lead:
the lead's row is written to the master CRM, notes and Last
Contacted are stamped, any follow-up is booked, and the worked row
leaves the call queue. Saving is the moment a taken lead becomes a
saved lead.

**Follow-up slot** — The next free appointment time inside the
owner's working hours (Settings working-hours and call-length
tables) at which a callback/follow-up is booked, with a Calendar
event and Task created for it. "Next free" is bounded by working
hours — a follow-up is never booked outside them by default.

## Brands, settings, and setup

**Brand list** (`USER_BRANDS`) — The Settings value naming the
owner's brands, comma-separated; the single source of brands in the
system. It seeds empty and is entered at setup; creating or
connecting a feeder adds its brand automatically if new. One brand
page and one set of Template Links rows exist per entry. No brand
name exists in code or docs — if a brand is not in this list, the
system does not know it.

**Settings** — The sheet in every copy holding configuration: the
key/value table (with a Copy? flag per setting), dropdown lists,
working-hours and call-length tables, Template Links, feeder URLs,
Brand Industry Exclusions, Call to Actions, the placeholder
reference (AQ:AS), and — working spreadsheet only — the Dashboard
Header Location table. Settings is where owner-specific facts live;
code holds none of them. Not a data sheet: no leads live here.

**Copy? flag** — The per-setting tick box deciding whether that
setting's value carries over when a copy is transferred to another
salesperson. Ticked carries, unticked clears. Personal and
brand-bearing settings default to not carrying.

**Setup-complete flag** (`SETUP_COMPLETE`) — The Settings flag
recording that first-open setup has finished for this copy. While it
is unset, the setup dialogue opens by itself on open; once set, it
stays out of the way. Resetting it (as a transfer wipe does) makes
setup run again for the next owner.

**First-open setup** — The guided dialogue a fresh copy runs by
itself until setup completes: script authorization (bound script and
library alike), the owner's details, and their brand list.
No role choice — setup always makes the working spreadsheet;
feeders follow from the menu. It exists so a recipient can go from receiving a copy to a
working system without instructions. Setup configures a copy; it
does not import or move leads.

**First run (per person)** — Whether this person has completed
setup for this document, recorded in UserProperties keyed by
spreadsheet ID. No flag means first run for that person even on a
copy someone else set up: the setup dialogue offers "New owner"
(transfer wipe, then setup) or "Already mine" (record the flag,
change nothing). Distinct from the setup-complete flag, which
describes the copy, not the person. Nothing is ever wiped
silently on detection. CRM Menu → Maintenance →
Reset first-run (testing)… disconnects all feeder spreadsheets and
clears the flag again for testing — feeder spreadsheets and their
lead data are not touched, only the connection to them.

**Disconnect a feeder spreadsheet…** — CRM Menu → Maintenance
item on a working spreadsheet (Luke, Dec 22). Lists the feeder
spreadsheets connected in Settings AB:AC; picking one and
confirming removes only the connection — that feeder's AB:AC
record, its brand-page IMPORTRANGE import, and the owner's
remembered feeder ID for the brand. The feeder spreadsheet, its
leads, the brand page and the brand stay; reconnecting is
CRM Menu → Maintenance → Add a feeder spreadsheet… → connect
existing. The menu restages at once; disconnecting the last
feeder returns the Add a feeder / Your details / Getting Started
menu. Distinct from Reset first-run (testing)…, which
disconnects ALL feeders and resets setup.

**Getting Started sheet** — The first sheet and guide resource: friendly
first-setup steps, what authorization will ask, and a guide link,
for the first open when Google blocks the setup dialogue. Visible
and active while first run is pending — every other sheet hidden
until setup completes or the sheet is claimed, when role sheets
are exposed, the user lands on the Action Dashboard, and
Getting Started stays visible as the guide until the first feeder spreadsheet is
added (CRM Menu \u2192 Add a feeder spreadsheet\u2026 — one
dialogue, create new or connect existing; the feeder-only
menu, with CRM Menu \u2192 Your details\u2026, until a feeder
exists; later feeders via CRM Menu \u2192 Maintenance \u2192
Add a feeder spreadsheet\u2026), then hides. Hidden, never deleted; survives a transfer
wipe; CRM Menu \u2192 Show Getting Started page brings it back (tutorials
and FAQs live on the page itself). Each Settings name cell is a
rich-text internal link to that setting's section in the Getting Started
Settings guide; if a link will not jump while Getting Started is hidden,
Show Getting Started page first, then click again. With the flag present,
other sheets' visibility is left as the owner left it;
Getting Started follows the feeder rule above.

**Welcome sheet** — The landing sheet describing what the system
does: system overview plus the flow diagram (feeders feeding the
working spreadsheet), seeded once at the top. On open, any content
on the default Sheet1 is moved into Welcome (appended below
existing content under a separator, verified by readback) and
Sheet1 is deleted (Dec 22). Gridlines off, like Getting Started.
Distinct from the Getting Started guide sheet, which was formerly
named Welcome.

**Connect feeder** — Linking a feeder to a brand on the working
sheet: the feeder URL is saved in Settings, the brand joins the
brand list if new, the brand page is generated with its live import,
and the brand's Template Links rows are seeded. The two sheets then
know each other both ways — the feeder likewise stores its brand and
its working spreadsheet's URL.

**Allow access** — The one-time click Google requires before a brand
page's live import from its feeder is permitted to run. One per
feeder connection; part of the guided setup flow, not a recurring
chore and not a sign anything is broken.

**Transfer wipe** — Clearing a copy for handover to another
salesperson: lead and CRM data cleared to headers, brand-bearing
tables (Template Links, feeder URLs, exclusions, brand list)
cleared, Settings values kept only where their Copy? flag is ticked,
structure and the Field Map kept intact, and the setup-complete flag
reset so the new owner's first open runs setup and they enter their
own details and brands. A wipe prepares a copy for a new owner; it
is not a delete of the system.

## Email

**Template key / title** — The name of an email's purpose. The
generic keys (Introduction, Voicemail Left, Pricing, Follow-up 1, …)
exist for every brand; the owner may also create extra titles for a
brand in the Templates designer, and a created title joins that
brand's Send email dropdown — the list is expandable, existing
titles remain (Luke, Dec 24, 2026). The owner picks a title; the
variant sent is the one for the lead's stamped Brand, chosen
automatically, never picked by hand. The title names the purpose,
not the brand and not the file.

**Send email** — The adjusting-and-sending workflow (CRM Menu →
Send email…): the same wide designer editor as template
building, preloaded with the Info to be sent template and queued
lead, with a template selector at the top (approved titles
for the lead's brand, preset to the Info pick; selecting
loads instantly and resets send-only edits), opening
preview-only with a sticky Send button at the
bottom; "I want to edit this" reveals the fields above the
preview. Adjustments are temporary — never saved back. It is
not where templates are built; that is the designers.
(Luke, Dec 24–25, 2026.)

**Build or edit email templates** — The menu submenu holding the
three designers — Templates…, Footers…, Call to actions… — where
creating and major editing happen, as a separate workflow from
sending. Saving a template happens only here, never while sending.
(Luke, Dec 24, 2026.)

**Call to action** — A named, reusable button in a brand's
expandable library (title, button text, link, colour), created in
the Call to actions designer and picked at send time; it renders
above the footer with link placeholders resolved. Links are
flexible per brand — booking, website, anything — and there is no
cap on how many a brand may have. "None" at send means no button.
Not the template's own built-in button, and not the footer.

**Template Links** — The Settings table (Brand | Key | Link |
Subject | Approved, W:AA) pointing each brand-and-key pair at that
brand's template file and its subject line. AA is the Approved
stamp: only approved templates are offered in Info to be sent /
Send email or allowed to send; the designer's Approved for send
tick writes it. Info to be sent validates from the Settings K
QUERY spill of the loaded brand's approved titles. It is the registry of templates, not the
templates themselves; the template text lives in the linked files,
and adjusting an email in Send email never changes the stored
template — only the Templates designer writes to it.

**Placeholder** — A bracketed token in a template (`[BRAND]`,
`[FIRST_NAME]`, `[BOOKING_LINK]`, …) filled from the lead and
Settings at send time, in the subject line exactly as in the
body. Placeholders are the only parts of template wording that
vary per send; the rest of the wording is reproduced exactly
as supplied.

**Placeholder reference** — The Settings table (AQ:AS —
Placeholder | Fills with | Comes from) and the Settings
dialogue's general reference, listing every SHARED placeholder
token beside the lead field or Settings key it fills from.
Brand-specific tokens ([BRAND_LINK]/[AFFILIATE_LINK]/
[BRAND_LOGO]) are listed on each brand card beside their
fields instead (v74). Refreshed on every dashboard load and at
setup, so it can never drift from what the code actually
fills; it is reference only, editing it changes nothing (the
next load rewrites it).

**Brand colours in templates** — The brand card primary
(dividers/button) and secondary (footer background) colours
load whenever a template opens or the brand changes (v78).
Explicit saved template colours win; missing colours and
starter-template default greys fill/recolour from the brand
card in preview and send. Editing secondary drives the
footer background with it (footer then editable on its own,
v95).
Multi-image blocks are badge grids (~160px inline), repaired
preview+send even when baked full-width pre-v93 (v96).

**Section cards** — Each template-editor section (Colours, Header, Content rows, Call to action, Footer signature) is its own card labelled with its position in the email. Move up/down reorders whole sections; row arrows reorder rows inside the Content rows card. Card order saves as `layout.sectionOrder` and drives preview and send (v97); absent order is the original header/rows/cta/footer.

**After-header image** — Send-only image inserted as a table row after the header/title; a paragraph inside the email table would be foster-parented before the table (v98).

**Sidebar brand filter** — Brand selector at the top of the calling sidebar/web app: All brands, or one brand (with queue count) showing only that brand's leads. Remembered per person in UserProperties (`MSCRM_SIDEBAR_BRAND_<id>`, blank = all), so the sidebar reopens on the brand being worked; it never filters anyone else's queue (v99).

**Proof point** — A fresh, concrete reason to re-contact a lead,
inserted at send time into a template's `[New proof point]`
placeholder (the Re-engagement template carries one, blank by
design): a new stockist, award, result, product or offer —
evidence the brand has momentum since last contact. It is not a
label or category; it must read as a sentence fragment in the
email body, written as it should appear in the sentence around it.

**Send-as alias** — A verified Gmail "Send mail as" address on the
sending account, named per brand by a `SENDER_<BRAND>` setting, so
each brand's mail goes out from that brand's address. The code picks
the alias by the lead's Brand and falls back to the account address
when none is set. An alias is a sending identity, not a separate
mailbox the system reads.

**Send token** — The one-send guard that blocks a duplicate send of
the same email (e.g. a double-click). It protects a single send
action; it is not a record of what was sent.

## Code structure

**Library** — The one shared Apps Script library holding all system
logic, in four modules: *Blueprints* (configuration the library
reads), *Shared* (settings, setup, transfer, slot-finding),
*Feeder* (import, mapping, compile, take-lead), and *Working*
(brand pages, queue, save, dashboard form, email). Every public
library function is told which spreadsheet it is acting on; the
library never assumes an active spreadsheet. One library deployment
updates every sheet that pins it.

**Bound script** — The small Apps Script project attached to each
spreadsheet copy: role-gated menu, triggers, dialogue openers, the
sidebar/web-app shells, and pass-throughs the HTML dialogues call.
Deliberately a thin wrapper — all behaviour is library-side, and the
bound files are identical in every copy. The web app is deployed
from each spreadsheet's bound project, never from the library.

**Blueprint** — The library-side configuration describing a role's
structure: sheet inventory, CRM headers, seed dropdown lists, template
keys, working-hours/call-length defaults, the Settings seed, and the
Dashboard Header Location table. Blueprints are read by the library
to build and repair copies; updates are additive — existing copies
gain missing sheets and headers, and data is never deleted. A
blueprint describes structure, not any owner's brands or data.

**Maintenance menu** — The submenu holding force/automatic
functions (rebuild, repair, re-run) so the regular menu stays slim
and everyday. Its contents differ by role. If a function is needed
in normal daily work, it does not belong under Maintenance.

**Library version pin** — The numbered deployed library version a
bound project is set to use. Bound projects are always pinned to a
numbered version, never to development mode; a library fix therefore
means deploying a new version and bumping the pin on each bound
project. See `docs/adr/0002-never-pin-library-development-mode.md`.


- **Layout row**: one repeatable content row in the template
  grid editor (add/remove/reorder). Row layout is Two halves
  (each half text or image) or Full width (one text-or-image
  block across the email; Luke, Dec 28). A row may carry an
  optional Background colour across the whole row edge to
  edge in preview/send only, editor card untinted (picker
  confirming in place; No background clears it; absent in
  saved layouts = no background, unchanged).
- **Email size guard**: 90KB warning / 102KB block on generated
  email HTML (Gmail clipping limit).

- **Save edits / Cancel edits; Send / Cancel** — Send email bottom buttons by mode (Luke, Dec 29, superseding Dec 27 pair): editing shows only Save edits (saves template, Approved stamp preserved, returns to preview; send-only extras kept) and Cancel edits (discard, preview original); preview shows only Send (sends what preview shows, confirms, closes whole editor) and Cancel (closes). No send button while editing. Designer edit/create views have Cancel edits too.

- **Settings dialogue / brand card** — CRM Menu → Settings… (v71):
  every editable setting in one interface; each brand card holds
  all brand-specific information (industry, logo, colours, links,
  feeder, CTAs) persisted as BRAND_<KEY>_* Settings values.
- **Appearance theme** — SHEET_BG_COLOR / FORM_CELL_COLOR /
  BORDER_COLOR theming dashboard, Settings cards and every
  interface dialogue.
- **New Status (retired)** — removed Dec 28; never seeded/offered,
  historical column data untouched.
- **Mobile stacking** — email halves (class mscrm-stack) stack
  full-width under 620px; desktop/Outlook two columns.
- **Save before jump** — Settings auto-saves (validated) before
  opening Call to actions from a brand card; Back to Settings
  returns to the saved state (v73).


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

v100 (Dec 30): footer signature image actually used — picking/typing a signature image switches footer type to Signature image (it previously filled the field while type still said designed, so preview and the received email kept the text footer); a saved template carrying a picked image under designed reopens as image unless it is the designed footer's own image. Footer text colour auto-contrasts its background (white on black, near-black on light; a readable chosen colour is kept) in designed/default and text footers, preview = send.

v102 (Jan 2): saved layout templates edit in place — Edit saved template shows the layout grid (header, rows, call to action, footer) for a layout template and Save to template writes subject + grid + Approved back under the same title, instead of the grid hiding under Create new as an overwrite; legacy text templates keep the text box. The Drive image picker targets image fields only (hero, footer signature, image halves) — clicking a text half no longer retargets it, and a stale text target falls back to the footer signature. A signature image already saved into a row text field (Groom and Zoom: Row 4, image beside it hidden, designed footer selected to finish) repairs into the footer on reopen/preview/send, the row and its other half kept, and reopening flags it so Save persists the repair; a lone Drive link in an image half stays that row's image.

v103 (Jan 2): the create-template button just before the preview in the template editor reads Save Template (including after the overwrite-confirm arm resets); behaviour unchanged.
