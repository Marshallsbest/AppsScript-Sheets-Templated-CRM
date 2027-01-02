# MS-CRM multi-brand restructure — spec (working document)

Consolidated Dec 12, 2026 from the Dec 11–12 design sessions with Luke.
This is a record of decisions, not a build authorization: spec-first
applies, and no refactor starts until Luke confirms the full spec.
Deployment and live-testing remain Luke's gate.

## Shape

- One template spreadsheet, copied for either role. Setup never
  asks which: a new setup is always the working spreadsheet, and
  any spreadsheet created after it (CRM Menu → Add a feeder
  spreadsheet… — create new or connect existing, one dialogue) is
  assigned the feeder role automatically. The role is designated
  in Settings (`SHEET_ROLE`) at creation and only that role's code
  runs (shared library, separate feeder and working modules, no
  needless code). The Settings value always wins, so renaming a
  spreadsheet cannot change its role; a title containing "Feeder"
  is only a backup when `SHEET_ROLE` is missing or invalid, and
  the inferred feeder role is then stamped back into Settings.
- Sheets in the working spreadsheet: brand pages, Settings, Action Dashboard, CRM,
  CRM Sync. Feeder spreadsheets: Lead Compiler, Already Added, lead category
  (source) sheets, Field Map.
- Create-menu items make new feeder or working spreadsheets in one step
  (a code-created bare spreadsheet cannot carry the bound script,
  HTML, or library pin).
- Saved call outcomes live in one master CRM sheet in the working
  (salesperson) spreadsheet.

## Feeder spreadsheets (one per brand)

- Raw source sheets plus field mapping; no mapping on the working spreadsheet.
- Field Map lives in the feeder: one mapping per source sheet. A new
  lead source means a new sheet plus mapping rows, added from the
  feeder menu (CRM Menu → Add a lead sheet…, Luke Dec 22): creates
  or adopts the sheet, adds its Field Map column and Import?/Status
  preparation; the sheet name is the Lead Source stamped at compile.
  Mapping saves and compile status write-backs are batched
  (one grid read, in-memory apply, one write per changed column /
  status run; v101). Brand-page tick transfer runs on an installable (authorized) edit
  trigger (self-installed on open/authorize), never a simple onEdit;
  already-ticked leads sweep into the dashboard queue on open.
- The lead compiler outputs standardized rows whose headers are
  identical to the master CRM sheet headers, led by a generated
  Customer Number (stable ID keeping checkbox/status on the right
  lead). Compiler code to map source fields is still to build.
- The compiler's rule (Luke, Dec 14): if a lead is not in the
  Already Added list, it goes on the compiler list; if it is, it
  never reappears there. The compiler page therefore only ever
  shows fresh, untaken leads.
- Taking a lead (Luke, Dec 14; form load Dec 22): ticking the
  brand-page checkbox copies the lead into the working
  spreadsheet's call queue and loads it straight into the Action
  Dashboard form viewport in the same click — no extra step. The
  visible queue is A:G only (Customer Number, Brand, Company Name,
  Customer Name, Phone, Email, Lead Source); dashboard trimmed to
  50 rows x A:H (H buffer), gridlines off, Notes merged E5:G6,
  Log call time tick-box + menu item; full records live on hidden
  Queue Data. First queued lead loads on open and after each
  save; form edits write back to the queued record. Queue import
  preparation fills everything known: phone digits-only cleanse,
  Assigned Rep = owner name when blank, First/Last split,
  full-address compose/split, "City, Province", form-label alias
  audit, feeder Import?/Status words excluded, dropdowns load
  only listed values. Email starter files: setup creates Drive
  MS-CRM Email Templates/<Brand>/<Brand> — <Category>.html for
  all 15 keys (lorem ipsum, placeholder brand image), linked in
  Template Links (W:AA; AA Approved stamp starts unticked,
  only approved templates are offered/sent, Info to be sent
  QUERY in Settings K2 created by setup/open for every new
  working spreadsheet), never overwriting existing. The lead is then
  removed from the feeder's Lead Compiler and saved to the
  feeder's Already Added sheet — in full CRM form, Customer
  Number and all — as the back-end record. Because the removal is
  script-driven from the tick, the script shifts the brand page's
  checkbox/status cells up in sync, so remaining checkboxes stay
  glued to their leads.
- Brand attribution is automatic: each feeder carries its brand name
  (set at feeder setup), the compiler stamps Brand on every compiled
  row, and it flows through the brand page into the master CRM sheet.
  The brand follows the lead from its lead sheet, never picked by
  hand per lead.
- Feeder setup stores the working spreadsheet URL alongside the brand name
  in the feeder's Settings. The two sheets know each other both ways:
  the working spreadsheet holds feeder URLs per brand; the feeder holds its
  working spreadsheet URL and brand.

## Brand pages (working spreadsheet)

- Column A: checkbox to use the lead. Column B: used/saved status.
  C1 holds the IMPORTRANGE import formula pulling live from that
  brand's feeder Lead Compiler (live pull, settled Dec 12 over
  import-with-refresh).
- A setup dialogue acquires the feeder spreadsheet URL (auto-filled when
  the create menu makes the feeder); the URL is saved in Settings
  under the feeder's name. One-time Allow-access click per feeder.
- Filter dropdown atop each brand sheet, by source and by unsaved.
- Industry column on the leads (Luke, Dec 14): every lead carries
  an Industry label (manufacturing, salons & spas, restaurants,
  etc.), filled at import — from the source data where present,
  assigned during import where not. It maps through the Field Map
  and compiler like any standardized field, so it lands on the
  brand page and in the master CRM, and the brand-page filter can
  filter by industry. Brand 2 spans multiple industries but
  healthcare is not permitted for that brand — healthcare-industry
  leads are excluded/flagged for Brand 2 at import.

## Settings

- Inventory verified against the cloned code Dec 12: Your details
  USER_ keys, dropdown lists, working-hours / call-length /
  Template Links / Dashboard Header Location / WebApp URL / colour
  tables.
- USER_BRAND becomes USER_BRANDS, a comma-separated array; one brand
  page is generated per entry.
- MENU_NAME and the seeded company fields stay as they are.
- Calendar link and tagline sit on the sheet but are read by no code
  key — undecided whether they become proper settings.
- New settings the design adds: sheet role + setup-complete flag,
  feeder URL per brand, per-setting copy checkboxes, blueprint
  version (proposed).

## Transfer to another salesperson

- A copy sent to another rep wipes Luke's data on first open (leads,
  CRM), keeping headers and structure; they enter their own details
  and create their own feeders.
- Field Map is kept intact; all other data clears to headers.
- Settings transfer except personal info, via a per-setting copy
  checkbox (ticked rows carry over, unticked clear).
- Authorization on first open (Luke, Dec 14): when a sheet goes to
  a different account, the first-open dialogue walks the new owner
  through granting the script authorizations — bound script and
  library alike — so menus, dialogues, the calling app, email send,
  and calendar/task creation all run under their account. The
  dialogue carries an explicit authorize step (a button running a
  setup function that needs the scopes, since onOpen alone cannot
  request consent), in the friendly dialogue standard. The library
  project must be shared so the recipient's copy can call it; the
  one-time IMPORTRANGE Allow-access click per feeder is part of the
  same guided flow.

- Per-person first run (Luke, Dec 22): setup state is also stored
  in UserProperties keyed by spreadsheet ID. No flag for this
  person + document means first run, even on a set-up copy: the
  setup dialogue offers "New owner" (transfer wipe before setup)
  or "Already mine" (record flag, change nothing). Never wipe
  silently; a properties failure is never first run.
- Getting Started sheet (Luke, Dec 22; renamed from Welcome
  later that day): first sheet, friendly first-setup
  instructions and authorization explanation, visible/active
  while first run is pending, seeded by blueprint so copies and
  existing sheets gain it without a data wipe. While first run
  is pending only Getting Started is visible (all other sheets hidden);
  setup completion / Already-mine claim exposes the role sheets,
  lands the user on the Action Dashboard, and Getting Started STAYS
  visible as the guide until the first feeder spreadsheet is
  added (CRM Menu → Add a feeder spreadsheet… — one dialogue,
  create new or connect existing; until a feeder exists that,
  CRM Menu → Your details… and Show Getting Started page are
  the whole working menu; later feeders via CRM Menu →
  Maintenance → Add a feeder spreadsheet…),
  then hides (not deleted). Feeder IDs are also remembered per
  person in UserProperties (working ID + brand) alongside the
  shared Settings AB:AC record. CRM Menu → Maintenance →
  Disconnect a feeder spreadsheet… lists connected feeders;
  picking one and confirming clears only that feeder's AB:AC
  record, its brand-page import and the remembered ID — the
  feeder spreadsheet and its leads are untouched, and the menu
  restages (last feeder gone returns the feeder-only menu).
  Tutorials/FAQs live on
  Getting Started; CRM Menu → Show Getting Started page unhides it on request
  (cell-click links are not native in Sheets, so the menu item
  is the trigger). Flag present = other sheets' visibility left
  as the owner left it; Getting Started visible until a feeder exists,
  hidden after. Each Settings name cell
  links (rich-text internal link, #gid + range) to that setting's
  section in the Getting Started Settings guide; values untouched. If a
  link will not jump while Getting Started is hidden, Show Getting Started page
  first. On open, any content on the default Sheet1 is moved
  into the Welcome sheet (appended below existing content under
  a separator, verified by readback, formatting copied where
  feasible) and Sheet1 is deleted; Welcome is seeded once with
  the system overview + flow diagram, gridlines off. An existing
  guide sheet named Welcome is renamed Getting Started in place
  so content and Settings-guide links (gid) survive. See ADR 0006.

## Creation and updates

- Creation code is library-side. Sheet blueprints (sheet inventories,
  headers, structure) are config the library reads, updatable via an
  admin function, plus an additive update function for existing
  copies that never deletes data.

## Templates per brand (being figured out, Dec 14)

- Templating associates with the brand page / the lead's brand:
  when an email is prepared for a lead, the template set is chosen
  by the lead's stamped Brand automatically — never picked by hand.
- Two things to figure out (Luke): how templates are built, and
  where they are stored per brand. Building follows the standing
  rules: code-generatable from consistent placeholders, live-text
  headlines, cross-client compatibility standard, per-brand
  affiliate links.
- Storage options: (a) the working spreadsheet's Template Links table
  gains a Brand column (Brand | Key | Link | Subject) — Alfred's
  recommendation, since sending happens from the working spreadsheet;
  (b) templates live in each feeder; (c) centrally in the Corporate
  Brands Master. Awaiting Luke's call.
- Template titles/keys are the same across brands (Luke, Dec 14):
  on the Action Dashboard you pick e.g. the "call you back later"
  email, and the variant sent is the one for the lead's brand.
  Theme stays consistent per template across brands.
- Sender address per brand (Luke, Dec 14 — no solution yet, his
  words): another brand's mail cannot go out from
  one brand's Gmail address, and the distributor mailbox is a
  Microsoft account Apps Script cannot send from directly.
  Options: (a) Gmail "Send mail as" aliases on the sending account
  — each brand address verified as an alias (the Microsoft address
  via its own SMTP), code picks the alias by the lead's Brand.
  CHOSEN by Luke Dec 14 as the sender design; transactional API
  noted as the Toolkit-phase upgrade. (b) Transactional email API
  (Resend/SES class) called from Apps Script — any verified
  domain/address as From, proper DKIM/SPF; the scalable Toolkit
  answer. (c) Microsoft Graph API for the distributor mailbox —
  possible, heavy. (d) One sender with per-brand display name +
  Reply-To — weakest, domain mismatch. Note: the Oct 31 rule
  (the work Gmail for all email, Outlook parked) was single-brand;
  multi-brand reopens it at Luke's call.

## Dialogue standard

- Every setup dialogue carries friendly, concise instructions saying
  what the user should do, with an example, nicely formatted in an
  easy-to-read sans-serif font. The mocked-up feeder-connection
  dialogue was approved Dec 12 as the standard.

## Build order (in principle, not started)

1. Refactor the library into shared / feeder / working modules, role
   flag, role-gated menus.
2. Create menu + first-open setup.
3. Feeder compiler code.
4. Brand-page import/filter wiring.

## Open decisions

- What Luke's "45" (Dec 12, 16:44 EST) meant — call length or
  something else. Asked, awaiting his answer.
- Final confirmation of the full spec before step 1 starts.
- Customer-number collisions across brands (brand prefix, or
  Brand+number key).
- Blueprint edits via admin dialogue storing overrides vs editing
  library code (Alfred recommends the dialogue with library defaults).
- Which and how many brands (three was Luke's example).
- Whether the currently selected brand is its own remembered setting
  or picked in the app each time.
- Calendar link and tagline: proper settings or not.


## Repeatable template rows + email size guard (Dec 25)

- Grid layout rows between Section 1 and the CTA are repeatable:
  add/remove (min 1)/reorder up-down, each half selectable
  text-or-image, full width edge to edge, only text
  inset 20px (v84). Legacy
  section2/section3 layouts still build; embedded layout JSON
  restores rows when the designer reopens a template.
- Generated email HTML: table-based, inline CSS only, MSO
  conditional fixed-640px wrapper, role=presentation,
  cellpadding/cellspacing/border 0, alt text + width attributes.
  Warn over 90KB, block save/send over 102KB (Gmail clipping).

## Settings interface + brand cards (Dec 28, v71)

- CRM Menu → Settings… is the one interface for every editable
  setting; daily work is leads page + Action Dashboard only.
  Brand cards hold all brand-specific information (name, Industry
  dropdown inherited by new feeder leads, logo, primary/secondary
  colours, brand page/affiliate links, feeder link/state, CTAs);
  add/rename brands there (rename migrates records, refusal saves
  nothing). [BRAND_LINK]/[AFFILIATE_LINK]/[BRAND_LOGO] placeholders
  are referenced on the brand card only (v74); the general
  placeholder reference (dialogue + Settings AQ:AS) is
  shared tokens only.
- Appearance colours theme dashboard + all dialogues/cards.
- Brand card primary/secondary colours load with every
  template (v78): explicit saved colours preserved, missing
  colours and starter default greys use the brand card in
  designer, preview and send; brand change reloads colours.
  Secondary edits drive footer background + confirm in place
  in send mode too; assignments normalised #rrggbb (v95).
- Multi-image blocks/runs render as a ~160px inline badge grid;
  pre-v93 baked full-width badges repaired preview+send (v96).
- Section cards: Colours/Header/Content rows/Call to action/Footer
  signature each own card, position labelled; Move up/down reorders
  sections, row arrows reorder rows; layout.sectionOrder drives
  preview+send, absent = original order (v97).
- Add image after header = table row after header/title;
  empty `&nbsp;` rich fields add nothing, never literal (v98).
- Calling sidebar/web app Brand selector: All brands or one brand
  (queue count shown) filters queue cards; pick persisted per person
  (UserProperties, blank = all) and restored on open (v99).
- Tutorial video link in Settings Help; Watch the tutorial menu
  item + Getting Started.
- New Status retired (not seeded/offered; data untouched).
- Content rows may carry a background colour (whole row,
  Outlook bgcolor + inline; absent = unchanged). It shows
  in preview/send only; the editor card is not tinted (v79).
- Email halves stack full-width under 620px; desktop/Outlook
  unchanged.
- Settings jump-outs save first (v73): brand-card Call to
  actions auto-saves Settings (refusal stays, plain reason),
  designer Back to Settings reopens saved state; Close with
  unsaved changes is two-tap.
- v80 (Dec 29): preview = send for content rows (image/text
  mismatch coerced to text; empty image/footer omitted; dead
  CTA href repaired to booking/brand link or plain); Section 4
  pre-made CTA dropdown; pre-made template-name picker with
  overwrite confirmation; divider line per section break;
  brand-card From name as sender display name.


v76 (Dec 28): WYSIWYG toolbar pinned sticky at top of template/send editor; pasted headings h1-h6 render as styled divs (size/weight/alignment/line-height/letter-spacing/text-transform/margin preserved) so preview matches editor and send.
v77 (Dec 29): WYSIWYG in every text field — email text, footer text, added line and legacy send text converted from plain textareas to contenteditable; toolbar moved top-level pinned above edit/create/send-edit views (hidden preview-only); rich added/edited/footer text sanitized to email-safe inline styles in preview/send.

v81 (Dec 29): Today & pipeline dialogue (mock-up approved) — daily counts (overdue/due today/new/no next step), one-click calling queue, pipeline board by stage with brand filter and neglected flags, individual client stage/history/next-step booking, reporting (today/week/month contacted + converted, by brand/source), all from real CRM + Queue Data records. Speed/preload round: CacheService for Settings dialogue, Send-email editor and Today state (short TTL, invalidated on every save/tick/outcome/settings change), theme CSS cached in the bound script, warm-on-open preloads Settings + likely email template + Today in the background, Material spinner/skeleton first paint with elapsed seconds in dialogues. CardService deliberately not used for the editor/Settings (no custom HTML/WYSIWYG, narrow cards, add-on publish burden); sidebar cards remain a later narrow option only.
v82 (Dec 29): phone numbers display in standard format (913) 268-3427 — brackets around the area code, leading 1 dropped — in the calling sidebar (large full-width line at the bottom of each lead card), web app, dashboard form and A:G queue, and Today & pipeline. Display only: stored records keep raw digits, form write-back cleanses to digits, non-North-American/short numbers are left as readable as they arrived.
v82 (Dec 29, cont.): per-field WYSIWYG toolbar directly above each text box (no hovering sticky bar; selection saved/restored so centre/size/bold work on the selected text); per-row Space around row (Normal/Small/Tight/None) in preview and send; calling sidebar Email field (confirm/record, saved with outcome) plus Log call time and Send email quick-selects beside Status/Follow-up/Info; saved layouts carrying system-default greys (#4a5568/#f3f0ea) now yield to brand-card colours on load/preview/send (General Info), user-picked colours preserved.
Ranked speed list completed in v81: advanced Sheets batchGet (Today CRM+Queue) and batchUpdate (next-step scattered writes) with ordinary-read/write fallback, LockService around queue writes, one fat state call per dialogue (Settings/Send/Today), Drive picker images load only on picker open (lazy), editor shell paints spinner/skeleton before state. Skipped per evaluation: CDN frameworks, library removal, UrlFetch.
v83 (Dec 29): Send email bottom buttons by mode (Luke) — editing shows only Save edits (saves template edits, Approved stamp preserved, send-only extras kept, returns to preview; save failure stays editing) and Cancel edits (snapshot discard, preview original); preview shows only Send (sends preview, confirmation, closes whole editor) and Cancel (close). No Save-template-and-send/Send-without-saving while editing. Template designer edit/create views gain Cancel edits (restore saved template).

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
