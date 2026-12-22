# 0005 — Taken leads move to Already Added

Date: December 2026
Status: Accepted

## Context

When the owner ticks a lead on a brand page to work it, the lead
must stop being offered — immediately, permanently, and even if the
same lead is imported again later from a fresh source export.
Leaving taken leads on the Lead Compiler with a "taken" marker
would keep the compiler growing, mix fresh and worked leads in one
list, and depend on every consumer remembering to filter. Deleting
taken leads outright would lose the record needed to recognize
re-imports as duplicates.

## Decision

Ticking a lead's Use checkbox takes it, in one motion: the lead is
copied into the Action Dashboard call queue, removed from the
feeder's Lead Compiler, and saved in full CRM form — Customer
Number and all — to the feeder's Already Added sheet as the back-end
record. The compiler rule follows: if a lead is in Already Added it
never appears on the compiler; the compiler only ever shows fresh,
untaken leads. Compile also checks Already Added (and Flagged
Leads) so a re-imported taken lead is recognized as a duplicate
rather than resurrected.

## Consequences

- The Lead Compiler and brand pages only ever show work still to
  claim; taken leads never reappear, however often source data is
  re-pasted.
- Already Added is the feeder's memory of what has been claimed. It
  means "taken", not "added to the CRM" — the master CRM record is
  created later, when a call outcome is saved.
- Because removal is script-driven from the tick, the brand page's
  checkbox/status cells are shifted up in sync (see ADR 0004).
- Already Added grows without bound as leads are taken; that is
  accepted, since it is the duplicate/resurrection guard.
