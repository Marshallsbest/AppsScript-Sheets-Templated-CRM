# Architecture Decision Records

An ADR (Architecture Decision Record) is a short, dated record of
one significant decision: the context that forced it, the decision
taken, and the consequences accepted. ADRs are append-only history —
when a decision changes, write a new ADR that supersedes the old one
rather than editing the old one away, so the reasoning trail stays
readable.

## When to write one

Write an ADR when a decision is all three of:

- **Hard to reverse** — undoing it later would cost real work or
  break existing sheets/copies.
- **Surprising without context** — a future reader would look at the
  result and ask "why on earth is it done this way?"
- **A real trade-off** — there were genuine alternatives, and the
  chosen one gave something up.

Routine choices, easily reversed details, and decisions already
fully explained by `SPEC.md` or `GLOSSARY.md` do not need an ADR.

## Format

One file per decision, numbered in order, named
`NNNN-short-slug.md`, with four sections: **Status**, **Context**,
**Decision**, **Consequences**. Keep it short. Use the canonical
terms from `GLOSSARY.md`, and keep wording brand-agnostic (Brand 1,
Brand 2, … — never real brand or company names).

## Index

- [0001 — Shared library, thin bound wrappers](0001-shared-library-thin-bound-wrappers.md)
- [0002 — Never pin the library in development mode](0002-never-pin-library-development-mode.md)
- [0003 — Brand-agnostic: brands come from Settings](0003-brand-agnostic-brands-from-settings.md)
- [0004 — Live IMPORTRANGE brand pages](0004-live-importrange-brand-pages.md)
- [0005 — Taken leads move to Already Added](0005-taken-leads-already-added.md)
- [0006 — Per-person first-run welcome](0006-per-person-first-run-welcome.md)
- [0007 — Designing email templates is separate from sending](0007-designing-separate-from-sending.md)
