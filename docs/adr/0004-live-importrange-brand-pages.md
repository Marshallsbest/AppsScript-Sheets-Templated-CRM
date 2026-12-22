# 0004 — Live IMPORTRANGE brand pages

Date: December 2026
Status: Accepted

## Context

A brand page on the working spreadsheet must show its feeder's compiled,
untaken leads. Two ways to get them there were considered in
December 2026: an import-with-refresh model, where a script copies
compiler rows onto the brand page on demand, and a live pull, where
the brand page continuously mirrors the feeder's Lead Compiler.
Import-with-refresh creates two copies of the truth that drift
between refreshes, and raises the question of which copy wins when
a lead is taken. The live pull keeps one source of truth — the
feeder's compiler — but the Use checkbox and Status columns beside
the pulled rows are local to the working spreadsheet, so they must stay
aligned with rows they do not control.

## Decision

Settled 12 December 2026: brand pages use a live pull. Cell C1 of
each brand page holds an `IMPORTRANGE` formula pulling the feeder's
Lead Compiler headers and rows, spilling right and down. Column A
holds the Use checkbox and column B the brand-page Status; both are
kept glued to their leads — when a lead is taken and its compiler
row is removed, the script shifts the checkbox/status cells up in
sync with the spill. Each feeder connection needs a one-time
Allow-access click before its import runs.

## Consequences

- The brand page is always current: newly compiled leads appear,
  and taken leads disappear, with no refresh step and no stale copy.
- The feeder's Lead Compiler is the single source of truth for
  untaken leads; the brand page stores nothing but checkboxes and
  derived statuses.
- Checkbox/status alignment is a real obligation: any operation
  that removes compiler rows must shift the local columns to match,
  or ticks would attach to the wrong leads. The Customer Number is
  the stable identity that makes this checkable.
- First connection of each feeder has a manual step (Allow access)
  that setup must guide the owner through.
