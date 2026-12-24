# 0007 — Designing email templates is separate from sending

**Status:** Accepted (Dec 24, 2026). Supersedes the v59
Save-while-sending dialogue flow.

**Context:** The send dialogue had grown to hold the editor, a
layout-grid builder, image management and a Save-to-template
button alongside Send. In live use it read as convoluted:
current-vs-new template confusion, multiple previews, and saving
a template while trying to send an email.

**Decision:** Two workflows. *Send email…* (top-level menu) is
adjusting only: the pre-designed template loads, everything is
adjustable on the fly for that send (template, subject, message,
email text, call to action, extra image), the footer is already
attached, one preview, and adjustments are temporary — never
saved. *Build or edit email templates* is the one submenu holding
the designers — Templates… (layout grid create + edit saved,
Save lives here), Footer…, and Call to actions… (expandable
per-brand named-button library in Settings AK:AO). Titles created
in the designers feed the Send email dropdowns; both lists are
expandable per brand.

**Consequences:** Nobody is presumed to be building a template
while sending, so the send dialogue stays simple; major editing
has one obvious home. The v59 Save write-back is reused inside
the Templates designer on raw (placeholder-unfilled) text. Call
to actions are data rows, not code, so brands differ freely. The
sidebar/web app pick template and call to action per lead brand
from the same lists.
