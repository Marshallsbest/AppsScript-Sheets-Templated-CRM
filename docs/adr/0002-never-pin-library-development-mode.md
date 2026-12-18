# 0002 — Never pin the library in development mode

Date: December 2026
Status: Accepted

## Context

Apps Script lets a bound project pin a shared library either to a
numbered deployed version or to "development mode", which always
runs the library's latest saved code. Development mode is tempting
during testing because fixes apply without deploying.

On 15 December 2026 this cost hours. With a development-mode pin,
`google.script.run` calls from HTML dialogues failed with
"NetworkError: Connection failure due to HTTP 404" and never reached
the server — no execution was logged at all — while running the same
functions from the script editor worked fine. The symptoms looked
exactly like an auth, cookie, or multi-account problem, and were
chased as such before the pin was identified as the cause. Pinning
to a deployed numbered version made the dialogues work immediately.

## Decision

Always deploy a numbered library version and pin every bound
project to it. Never pin a bound project to a library in development
mode — not for testing, not temporarily.

## Consequences

- Every library fix needs a new numbered deployment plus a pin bump
  on each bound project before it takes effect anywhere. This is
  slower than development mode, and that cost is accepted.
- In exchange, every sheet runs a known, identical, reproducible
  version of the logic, and dialogue calls reach the server.
- When dialogues hang or fail without a server execution being
  logged, check the library pin first, before suspecting accounts,
  cookies, or authorization.
