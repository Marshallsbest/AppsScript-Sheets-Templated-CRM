# 0006 — Per-person first-run detection and the Welcome sheet

Date: December 2026
Status: Accepted

## Context

The setup-complete flag lives in Settings, so it travels with a
copy: a sheet set up by one person looks "already set up" to the
next recipient, whose first open would show the previous owner's
leads and details with no setup flow. Google also blocks dialogues
before first authorization, so a recipient's first open cannot rely
on the setup dialogue appearing by itself.

## Decision

First run is detected per person: UserProperties holds a setup
flag keyed by spreadsheet ID. A new recipient has empty user
properties, so no flag means first run for that person, whatever
Settings says. First run opens the setup dialogue with an explicit
choice — "New owner" wipes the previous owner's data (transfer
wipe: structure, headers and Field Map kept) before setup;
"Already mine" records the flag and changes nothing. Nothing is
wiped silently, and a properties failure never counts as first
run. Completing setup, claiming the sheet, or creating a sheet
records the flag; later opens are normal.

A Welcome sheet is the first sheet and the landing resource:
friendly step-by-step first-setup instructions, what authorization
will ask, tutorials/FAQs, and a link to the project guide. While
first run is pending it is the only visible sheet; setup completion
exposes the role sheets and hides Welcome (never deleted; CRM Menu
→ Show Welcome page unhides it — cell-click links are not native
in Sheets, so the menu item is the reliable trigger). It survives
a transfer wipe. With the flag present, sheet visibility is left
as the owner left it, Welcome hidden by default.

## Consequences

- An existing owner opening a sheet after this ships sees the
  first-run choice once and picks "Already mine"; no data is at
  risk from the migration.
- A recipient cannot accidentally work from the previous owner's
  data: the choice is in front of them before setup completes.
- Welcome must be seeded without overwriting owner edits, and
  existing copies gain it on open without a data wipe.

## Amendment (Dec 22, 2026, v29)

The guide sheet was renamed **Getting Started** (menu item: CRM
Menu → Show Getting Started page), renamed in place on open so
content and sheet ID survive and Settings-guide links keep
working. The **Welcome** sheet describes what the system does
(overview + flow diagram seeded once at the top, gridlines off);
on open, any content on the default **Sheet1** is moved into
Welcome (appended below existing content under a separator,
verified by readback) and Sheet1 is deleted. References to the
Welcome sheet above now mean Getting Started.
