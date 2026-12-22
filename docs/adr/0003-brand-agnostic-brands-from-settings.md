# 0003 — Brand-agnostic: brands come from Settings

Date: December 2026
Status: Accepted

## Context

The system began serving one brand and grew to several (Brand 1,
Brand 2, Brand 3, …), with more possible. Hard-coding brand names,
brand-specific template titles, or brand-specific rules (such as a
brand that must never be sold into a particular industry) into code
would mean a code edit and redeployment for every new brand, and
would bake one owner's brand set into a system meant to be handed to
another rep with different brands. It would also put real brand and
company names into a public repository.

## Decision

No brand name exists in code or documentation. Brands are a list in
Settings (`USER_BRANDS`), seeded empty, entered by the owner at
first-open setup, and extended automatically when a feeder spreadsheet is
created or connected — which also generates that brand's brand page
and seeds its Template Links rows. A lead's Brand is stamped by its
feeder and follows the lead; it is never picked by hand.

Per-brand email templates live under the same template keys/titles
for every brand; the variant sent is chosen by the lead's stamped
Brand. Brand/industry exclusions are rows in the Settings Brand
Industry Exclusions table, not rules in code. Sender identity per
brand is likewise a setting naming a send-as alias. Docs and
examples refer to brands only as Brand 1, Brand 2, Brand 3.

## Consequences

- Adding a brand needs no code edit and no redeployment: create or
  connect its feeder and the system extends itself.
- A transferred copy wipes the brand list and brand-bearing tables,
  so the next rep enters their own brands into the same system.
- The repository can be public without exposing real brand or
  company names.
- Anything brand-specific must be expressed as Settings data or
  per-brand template content; if it cannot be, that is a design
  smell to resolve, not a reason to special-case a brand in code.
