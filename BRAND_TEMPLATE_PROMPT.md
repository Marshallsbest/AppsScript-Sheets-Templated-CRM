# Brand template auto-population — instruction document

Ships with MS-CRM. Purpose: when a salesperson adds a new brand,
their Muse researches the brand and populates a complete email
template set automatically, ready for the owner's review. Nothing
researched or drafted goes live or gets sent without the owner
confirming it.

## The prompt (give this to your Muse)

> Research the brand **[BRAND NAME]** for our MS-CRM template system
> and build its draft template set. Follow the brand template
> instruction document exactly: research first with sources, flag
> anything unverified instead of guessing, reproduce the brand's
> own claims verbatim, then populate every template key. Drafts
> only — I review before anything is used.

## Step 1 — Research the brand

Search the web and report, with a source URL for every fact:

1. **Identification** — full brand/company name, country of origin,
   founding, and which brand it is if several share the name
   (identify by fit with the owner's trade channel; say why).
2. **Products** — product lines, hero products (flagship spa/trade
   product and must-have retail product if the distributor names
   them), treatment/service menu built on the products.
3. **Positioning and buyers** — premium/professional/consumer;
   who buys it; any qualification gating, trade program, training,
   affiliate or opening-order terms.
4. **Distribution** — who distributes it in the owner's country
   (the owner's distributor, city/region), official websites and storefronts, trade pricing in local
   currency with "verify before quoting" noted.
5. **Identity** — logo description, brand colours (official hex
   values if published; if not, say so and describe the observed
   palette — never present an observed colour as brand-approved),
   taglines verbatim, tone of voice.
6. **Claims** — the brand's key selling points in its own words,
   verbatim, each with its source.

Flag every conflict or gap explicitly (conflicting numbers, stale
pricing, missing official colours, unclear distribution). A flagged
gap is a correct result; an invented fact is a failure.

Save the report as `brand-research/<brand>.md` beside the system
files.

## Step 2 — Populate the template set

Template keys are identical across brands so the dashboard picker
never changes; only the variant sent follows the lead's brand.

Core B2B keys: Introduction, Voicemail Left, General Info,
[brand product keys — two, named for the hero lines], About Us,
Website Info, Pricing, Follow-up 1, Follow-up 2, Follow-up 3,
Re-engagement.
Retail keys: Retail - General Info, plus two brand retail keys.

For each template:

- **Subject** = the reason for the communication, contextually
  appropriate per client, NEVER the function/template name.
  `[SALON_NAME]` resolves per client from the CRM.
- **Headline** as live text, never baked into an image.
- **Body** in the brand's own tone, populated from the research:
  hero products, verbatim claims, distribution, trade terms.
  Match the sell to the brand (luxury treatment vs sanitation vs
  retail) — do not borrow another brand's language.
- **Call to action** with `[BOOKING_LINK]` (the sender's calendar)
  AND a direct-contact option in every template (Luke, Dec 14):
  "Prefer to talk? Call me anytime at `[SENDER_PHONE]`, or email
  me at `[SENDER_EMAIL]`." Booking phrasing: "pick a time that
  works for you."
- **Footer** placeholders only: `[SENDER_NAME]`, `[SENDER_PHONE]`,
  `[SENDER_EMAIL]`, `[COMPANY_NAME]`, `[COMPANY_ADDRESS]`,
  `[COMPANY_PHONE]`.
- **Links** as placeholders (`[<BRAND>_LINK]`) until the owner
  supplies affiliate/product links. Never invent a URL. Every
  outbound brand link must be the owner's affiliate link where one
  exists; the booking link and any login-portal link are the only
  exceptions.

Render structure (Master Brands Architecture): Subject = reason;
Header = full-row hero image + brand logo; Topical sections
alternate text half / image half, text always black (no image →
alternating brand colours); Call to Action = light brand-colour
background, H2 + button; Footer = sender/company placeholders.
Cross-client rules: table layout, container under 600px, explicit
cell widths, inline CSS only, safe fonts, no shorthand spacing,
alt text + explicit dimensions on every image, solid background
colours only, dark-mode-safe logos, touch targets ≥44×44px,
multi-part MIME with plain-text fallback.

## Step 3 — Register and hand over

1. Add Template Links rows: Brand | Key | Link | Subject (link
   filled once the rendered template is uploaded).
2. End the draft file with a **Needs owner / unverified** section:
   official colours, pricing verification, affiliate links, sender
   address/alias for the brand, any flagged research conflicts.
3. Mark the set DRAFT. The owner reviews copy, confirms subjects,
   supplies links and colours; only then are templates rendered to
   HTML, uploaded, and made selectable.

## Standing rules that always apply

- Brand wording, design specifics, and claims are reproduced
  exactly as the brand states them; only agreed placeholders change.
- Subjects are never function names.
- Nothing is sent, published, or made live without the owner's
  explicit approval of the exact content.
- en-CA spelling for Canadian outreach.
