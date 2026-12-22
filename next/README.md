# MS-CRM vNext — templating CRM code

Architecture, roles, email system, deployment rules and the
clasp workflow are documented in the repo root `README.md`.
Design decisions: `../SPEC.md`. Starter email templates:
`../email-templates/`.

## This folder

- `library/` — shared library modules: Blueprints (config),
  Shared (settings/brands/setup/creation/slots), Feeder
  (compiler/field map), Working (brand pages/dashboard/email).
- `template/` — bound project files carried by every copy of
  the template spreadsheet: thin Menu/Sidebar/WebApp wrappers
  plus the HTML dialogues.
- `feeder-brand-1/` — a live feeder spreadsheet's bound project, kept
  byte-identical to `template/` except `.clasp.json`.

## Status

Multi-brand, brand-agnostic build live-tested on a fresh
Template CRM copy (working-sheet setup, feeder creation,
field mapping, compile with Import? checkboxes, dashboard
form) through library v16, Dec 15, 2026. Brands come only from
the `USER_BRANDS` settings list. Deployment is a numbered
library version pinned on each bound project — **never a
development-mode pin** (see root README for the HTTP 404
lesson). Deployment and live-testing remain the owner's gate.
