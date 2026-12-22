# 0001 — Shared library, thin bound wrappers

Date: December 2026
Status: Accepted

## Context

The system is many spreadsheet copies — one working spreadsheet per
salesperson, one feeder per brand — all running the same logic. If
that logic lived in each copy's bound script, every fix would have
to be pasted into every copy, and copies would drift apart. Apps
Script offers shared libraries, but with constraints: a library
cannot assume an active spreadsheet, HTML dialogues and menus belong
to the bound project, and a web app must be deployed from a bound
project.

## Decision

All logic lives in one shared Apps Script library, in four modules:
Blueprints (configuration), Shared, Feeder, and Working. Every
public library function takes the target `spreadsheetId` from its
caller; the library never assumes an active spreadsheet. Role
modules keep feeder and working code separate, so a copy only ever
runs its own role's code.

Each spreadsheet's bound script is a deliberately thin wrapper,
identical in every copy: the role-gated menu, triggers, dialogue
openers, sidebar/web-app shells, and `api*` pass-throughs that the
HTML dialogues call. The web app is deployed from each
spreadsheet's bound project, never from the library.

## Consequences

- One library deployment updates every sheet that pins it; bound
  files almost never change, so copies cannot drift in behaviour.
- New sheets are made by Drive-copying the template spreadsheet,
  because a copy carries the bound script, HTML files, and library
  pin, while a code-created spreadsheet cannot.
- Library changes are gated by versioning: a fix means deploying a
  new numbered version and bumping each bound project's pin
  (see ADR 0002).
- The library must be shared with anyone receiving a copy, or their
  sheet cannot call it; first-open setup walks them through the
  authorizations.
