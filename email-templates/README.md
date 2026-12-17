# Brand-agnostic starter email templates

Fifteen starter templates matching the generic template keys the
code seeds for every brand (`TEMPLATE_KEYS` in
`next/library/Blueprints.js`): the same titles for every brand,
with the variant sent chosen by the lead's stamped Brand.

These are **starters, not finished brand copy**. For each brand
you sell:

1. Copy the set, replace the bracketed copy prompts
   (e.g. `[describe the main benefit in one line]`) with that
   brand's approved wording, and set the brand colours / header
   image.
2. Upload each finished template as a file in Drive.
3. In the working sheet's Settings, put the file link and the
   subject in that brand's Template Links rows (Brand | Key |
   Link | Subject). The subject suggested for each starter is in
   the comment at the top of its file.
4. Keep the `<!-- MS-CRM:INSERT -->` marker under the header:
   text added in the email dialogue ("Add text after the
   header") is inserted exactly there. Without the marker, added
   text goes after the header-image row, or after the first
   heading if there is no image.

## Placeholders

Filled automatically at send time from the lead and Settings;
unknown placeholders are left as written.

| Placeholder | Filled from |
|---|---|
| `[BRAND]` | The lead's stamped brand |
| `[FIRST_NAME]` | Lead First Name, else first word of the customer/contact name |
| `[SALON_NAME]` | Lead Company Name, else Customer Name |
| `[CUSTOMER_NAME]` | Lead Customer Name |
| `[BOOKING_LINK]` | Settings `BOOKING_LINK` |
| `[SENDER_NAME]` | Settings `USER_FULLNAME` |
| `[SENDER_PHONE]` | Settings `USER_MOBILE` |
| `[SENDER_EMAIL]` | The brand's send-as alias (Settings `SENDER_<BRAND>`), else the account address |
| `[COMPANY_NAME]` | Settings `USER_COMPANY` |
| `[COMPANY_ADDRESS]` | Settings `USER_COMPANY_ADDRESS` |
| `[COMPANY_PHONE]` | Settings `USER_COMP_PHONE` |
| `[WEBSITE]` | Settings `USER_WEBSITE` |
| `[TAGLINE]` | Settings `TAGLINE` |

## Files

`introduction.html`, `voicemail-left.html`, `general-info.html`,
`product-1.html`, `product-2.html`, `about-us.html`,
`website-info.html`, `pricing.html`, `follow-up-1.html`,
`follow-up-2.html`, `follow-up-3.html`, `re-engagement.html`,
`retail-general-info.html`, `retail-product-1.html`,
`retail-product-2.html` — one per seeded template key.
Brand-specific product templates are extra Template Links rows
the owner adds; seeding preserves them.
