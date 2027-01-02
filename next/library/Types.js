/**
 * Types.js — MS-CRM vNext data models (JSDoc typedefs only).
 *
 * This file contains comments only and no runtime code, so Apps
 * Script tolerates it as an ordinary library file with zero
 * behaviour change. A separate file (rather than a section of
 * Blueprints.js) keeps the models in one place every module can
 * reference; Blueprints.js stays pure configuration data.
 * Terms follow GLOSSARY.md. Brands are settings values, never
 * code: a brand is just a string (Brand 1, Brand 2, ...).
 *
 * Checked locally with: tools/node_modules/.bin/tsc -p tsconfig.json
 * (see README, Development). New functions get typed JSDoc using
 * these typedefs; add a typedef here when a new shape appears.
 */

/* ---- Cells, rows, records ---- */

/**
 * One spreadsheet cell value as getValues() returns it / setValues()
 * accepts it: text, number, checkbox boolean, date, or empty.
 * @typedef {string|number|boolean|Date|null} CellValue
 */
/**
 * One spreadsheet row of cell values, in column order. Compiled
 * leads travel in this shape between Lead Compiler, Already Added,
 * Flagged Leads, the call queue, and the master CRM (same CRM
 * headers everywhere, so no translation between stages).
 * @typedef {CellValue[]} SheetRow
 */
/**
 * A lead record: header-keyed row object, one property per CRM
 * field (Customer Number, Brand, Industry, Lead Source, Phone,
 * ...). The CRM field set is a superset — fields discovered at
 * compile become real fields — so this is an index signature, not
 * a fixed property list. Values are cell values; code normalizes
 * with _norm_/_key_ before comparing.
 * @typedef {Object.<string, CellValue>} LeadRecord
 */
/**
 * A call-queue item: a lead record read off the Action Dashboard
 * queue, values stringified, plus the 1-based dashboard row it
 * came from (so save-outcome can remove exactly that row).
 * @typedef {Object.<string, CellValue>} QueueItem
 * @property {number} dashboardRow 1-based Action Dashboard row
 */
/**
 * Header name to 0-based column index, first duplicate wins.
 * @typedef {Object.<string, number>} HeaderMap
 */
/**
 * Set of duplicate-detection identity keys already present
 * (email / phone / name / Customer Number keys from
 * _leadIdentity_); presence means the lead already exists.
 * @typedef {Object.<string, boolean>} IdentitySet
 */

/* ---- Roles, blueprints, seed configuration ---- */

/**
 * Sheet role: which of the two jobs a template copy does.
 * A property of a spreadsheet, never of a lead.
 * @typedef {'working'|'feeder'} SheetRole
 */
/**
 * Working-sheet blueprint: sheets every working spreadsheet carries, plus
 * one generated brand page per brand in the brand list.
 * @typedef {Object} WorkingBlueprint
 * @property {string[]} tabs sheet names ensured on setup/update
 * @property {boolean} brandPagePerBrand generate a brand page per brand
 */
/**
 * Feeder-sheet blueprint: sheets every feeder carries, and which of
 * them are lead source sheets (raw leads, one category/route each).
 * @typedef {Object} FeederBlueprint
 * @property {string[]} tabs sheet names ensured on setup/update
 * @property {string[]} sourceTabs lead source sheet names
 */
/**
 * Sheet inventories per role, as read from Blueprints.js.
 * @typedef {Object} Blueprints
 * @property {WorkingBlueprint} working
 * @property {FeederBlueprint} feeder
 */
/**
 * Seed dropdown lists by list name. Values are mostly text; the
 * follow-up durations list seeds numbers (hours), read back from
 * the sheet as text and coerced with Number() where used.
 * @typedef {Object.<string, Array<string|number>>} SeedLists
 */
/**
 * One Settings seed row: [key, default value, copy-on-transfer].
 * Copy = carries over when the sheet is sent to another rep.
 * @typedef {[string, string, boolean]} SettingsSeedRow
 */
/**
 * One placeholder reference row:
 * [token, what it fills with, field/setting it comes from].
 * @typedef {[string, string, string]} PlaceholderReferenceRow
 */
/**
 * One working-hours seed row:
 * [day, start of day, lunch start, lunch stop, end of day],
 * times as HH:MM text, blank when the day is not worked.
 * @typedef {[string, string, string, string, string]} WorkingHoursRow
 */
/**
 * One call-length seed row: [HH:MM length, reserved/ticked].
 * @typedef {[string, boolean]} CallLengthRow
 */
/**
 * One Dashboard Header Location seed row:
 * [field, A1 location of its header, value direction].
 * Working spreadsheet only; the owner edits it in Settings.
 * @typedef {[string, string, string]} DashboardHeaderLocationRow
 */
/**
 * Starter headers per source sheet, by source sheet name.
 * @typedef {Object.<string, string[]>} SourceTabHeaders
 */
/**
 * Starter Field Map aliases: CRM field to comma-separated source
 * header names that supply it.
 * @typedef {Object.<string, string>} FieldMapAliases
 */

/* ---- Settings ---- */

/**
 * Settings key/value map as read from the Settings sheet
 * (SHEET_ROLE, USER_BRANDS, FEEDER_BRAND, ...). Values are
 * trimmed strings; absent keys read as undefined, so callers
 * fall back with || ''.
 * @typedef {Object.<string, string>} SettingsMap
 */
/**
 * Working-hours window for one day, minutes after midnight;
 * null where the table cell is blank/unparseable.
 * @typedef {Object} DayHours
 * @property {number|null} start start of day
 * @property {number|null} lunchStart lunch start
 * @property {number|null} lunchStop lunch stop
 * @property {number|null} end end of day
 */
/**
 * Working hours by day name (Monday, Tuesday, ...).
 * @typedef {Object.<string, DayHours>} WorkingHours
 */
/**
 * A booked/free follow-up slot: ISO start/end plus its length.
 * @typedef {Object} FollowUpSlot
 * @property {string} start ISO date/time
 * @property {string} end ISO date/time
 * @property {number} minutes slot length in minutes
 */

/**
 * One brand card from the Settings dialogue: everything
 * brand-specific in one place (Luke, Dec 28). Persisted as
 * BRAND_<KEY>_* Settings values; feederUrl/ctas are read-only
 * views of the feeder record (AB:AC) and CTA library (AK:AO).
 * @typedef {Object} BrandProfile
 * @property {string} originalName brand name as loaded ('' for a new brand card)
 * @property {string} name brand name (editable; rename migrates records)
 * @property {string} industry type of business, from the Industries list
 * @property {string} logo logo URL or Drive link
 * @property {string} primaryColor primary brand colour hex
 * @property {string} secondaryColor secondary brand colour hex
 * @property {string} link brand homepage / brand page link
 * @property {string} affiliateLink affiliate link
 * @property {string} fromName sender display name for this brand (Luke, Dec 29); '' falls back to the user's name
 * @property {string} feederUrl connected feeder spreadsheet URL, '' when none
 * @property {boolean} connected a feeder is connected for this brand
 * @property {CallToAction[]} ctas saved call to actions for this brand
 */
/**
 * One follow-up dropdown entry with its duration.
 * @typedef {Object} FollowUpOption
 * @property {string} label option label
 * @property {string} hours hours until follow-up ('' for none/custom)
 */
/**
 * One working-hours row for the Settings dialogue.
 * @typedef {Object} SettingsHoursRow
 * @property {string} day day name
 * @property {string} start start of day HH:MM, '' when not worked
 * @property {string} lunchStart lunch start HH:MM
 * @property {string} lunchStop lunch stop HH:MM
 * @property {string} end end of day HH:MM
 */
/**
 * Appearance colours theming the dashboard and every interface
 * dialogue (Luke, Dec 28).
 * @typedef {Object} AppearanceTheme
 * @property {string} bgColor SHEET_BG_COLOR
 * @property {string} cardColor FORM_CELL_COLOR
 * @property {string} borderColor BORDER_COLOR
 * @property {string} menuName MENU_NAME
 */
/**
 * Settings dialogue opening state: every editable setting in
 * one lightweight read, so users only need the leads page and
 * dashboard day to day (Luke, Dec 28).
 * @typedef {Object} SettingsDialogueState
 * @property {YourDetails} details Your details + email defaults
 * @property {BrandProfile[]} brands brand cards
 * @property {string[]} industries Industries dropdown list
 * @property {{status: string[], followUp: FollowUpOption[], checkboxFields: string[]}} lists editable dropdown lists
 * @property {SettingsHoursRow[]} hours working hours rows
 * @property {number} callLengthMinutes ticked call length
 * @property {AppearanceTheme} appearance appearance colours + menu name
 * @property {PlaceholderReferenceRow[]} placeholders shared placeholder reference (read-only)
 * @property {PlaceholderReferenceRow[]} brandPlaceholders brand placeholder reference shown on each brand card (read-only)
 * @property {Object.<string, string>} system system settings (read-only)
 */
/**
 * Settings dialogue save payload (same shape as the state,
 * minus read-only feeder/CTA/placeholder/system views).
 * @typedef {Object} SettingsDialoguePayload
 * @property {YourDetails} [details] Your details + email defaults
 * @property {BrandProfile[]} [brands] brand cards
 * @property {string[]} [industries] Industries list
 * @property {{status?: string[], followUp?: FollowUpOption[], checkboxFields?: string[]}} [lists] dropdown lists
 * @property {SettingsHoursRow[]} [hours] working hours rows
 * @property {number} [callLengthMinutes] call length
 * @property {AppearanceTheme} [appearance] appearance colours + menu name
 */
/**
 * Result of saveSettingsDialogue.
 * @typedef {Object} SaveSettingsResult
 * @property {boolean} ok saved (false when validation refused; nothing written)
 * @property {string} message plain-words outcome
 * @property {string[]} [brands] brand list after saving
 * @property {string[]} [renamed] "Old -> New" brand renames applied
 * @property {string[]} [warnings] non-fatal notes (e.g. feeder copy failed)
 */

/* ---- Setup and creation ---- */

/**
 * First-open setup options. Brands are the owner's list (entered
 * at setup); a feeder also names its own brand and its working
 * sheet. wipe clears data to headers first (transfer to a new rep).
 * @typedef {Object} SetupOptions
 * @property {string|string[]} [brands] brand list (comma-separated or array)
 * @property {string} [feederBrand] this feeder's brand (feeder role)
 * @property {string} [workingSheetUrl] working spreadsheet URL (feeder role)
 * @property {boolean} [wipe] clear data to headers before setup
 */
/**
 * Per-person first-run state for one spreadsheet: whether this
 * user has completed setup for this document before (stored in
 * UserProperties keyed by spreadsheet ID), plus the sheet's own
 * setup-complete flag and role from Settings.
 * @typedef {Object} FirstRunState
 * @property {boolean} firstRun no setup flag for this user + document
 * @property {boolean} setupComplete SETUP_COMPLETE is TRUE in Settings
 * @property {string} role SHEET_ROLE from Settings ('' when unset)
 */
/**
 * Create-sheet-from-template options.
 * @typedef {Object} CreateSheetOptions
 * @property {string|string[]} [brands] brand list for the new sheet
 * @property {string} [feederBrand] brand when creating a feeder
 */
/**
 * Owner personal details from the Your details dialogue, saved
 * into Settings for email sign-offs/placeholders. All optional;
 * blank clears that setting.
 * @typedef {Object} YourDetails
 * @property {string} [fullName] USER_FULLNAME
 * @property {string} [mobile] USER_MOBILE
 * @property {string} [email] USER_EMAIL
 * @property {string} [company] USER_COMPANY
 * @property {string} [companyAddress] USER_COMPANY_ADDRESS
 * @property {string} [companyPhone] USER_COMP_PHONE
 * @property {string} [website] USER_WEBSITE
 * @property {string} [bookingLink] BOOKING_LINK
 * @property {string} [tagline] TAGLINE
 * @property {string} [tutorialVideoUrl] TUTORIAL_VIDEO_URL
 */
/**
 * Result of saveYourDetails.
 * @typedef {Object} SaveYourDetailsResult
 * @property {boolean} ok saved (false when validation refused)
 * @property {string} [message] why it was refused
 */
/**
 * Result of runSetup.
 * @typedef {Object} SetupResult
 * @property {boolean} ok
 * @property {SheetRole} role role the sheet was set up as
 * @property {string} url spreadsheet URL
 */
/**
 * Result of createSheetFromTemplate.
 * @typedef {Object} CreateSheetResult
 * @property {boolean} ok
 * @property {string} id new spreadsheet ID
 * @property {string} url new spreadsheet URL
 * @property {SheetRole} role role the new sheet was set up as
 */
/**
 * Result of updateToBlueprint; message instead of role/blueprint
 * when no role is set yet.
 * @typedef {Object} BlueprintUpdateResult
 * @property {boolean} ok
 * @property {string} [role] sheet role that was updated
 * @property {string} [blueprint] blueprint version stamped
 * @property {string} [message] why it could not update
 */
/**
 * Result of authorizeScopes.
 * @typedef {Object} AuthorizeResult
 * @property {boolean} ok
 * @property {string} email authorized account email
 * @property {string[]} aliases Gmail Send-mail-as aliases
 */
/**
 * Bare success result (prepareFeeder / prepareWorking).
 * @typedef {Object} OkResult
 * @property {boolean} ok
 * @property {boolean} [loggedCallTime] set when the edit was the Log call time tick
 * @property {string} [infoSelected] template chosen in Info to be sent
 * @property {string} [followUpDate] ISO follow-up date generated from the pick
 */

/* ---- Feeder: field map, compile, status ---- */

/**
 * One source sheet's Field Map column read as a lookup: lower-case
 * source header name to the CRM field it supplies.
 * @typedef {Object.<string, string>} SourceFieldMap
 */
/**
 * One owner-chosen header mapping from the mapping dialogue.
 * A blank crmField leaves the header unmapped/ignored; a new
 * crmField name becomes a real CRM field (import all fields).
 * @typedef {Object} FieldMapping
 * @property {string} tab source sheet name
 * @property {string} sourceField header text as pasted
 * @property {string} crmField CRM field it supplies, or blank
 */
/**
 * One source header in the mapping dialogue state, with its
 * current mapping and the suggested CRM field.
 * @typedef {Object} HeaderMappingInfo
 * @property {string} name header text as pasted
 * @property {string} mappedTo CRM field it currently supplies, or ''
 * @property {string} suggestion suggested CRM field, or ''
 */
/**
 * One source sheet in the mapping dialogue state.
 * @typedef {Object} SourceTabMapping
 * @property {string} tab source sheet name
 * @property {HeaderMappingInfo[]} headers its mappable headers
 */
/**
 * Header-mapping dialogue state: every source sheet plus the CRM
 * field list to map into.
 * @typedef {Object} HeaderMappingState
 * @property {SourceTabMapping[]} tabs
 * @property {string[]} crmFields
 */
/**
 * Result of saveHeaderMappings.
 * @typedef {Object} SaveMappingsResult
 * @property {boolean} ok
 * @property {number} saved number of mappings submitted
 */
/**
 * Customer Number generator state: brand prefix plus next number.
 * @typedef {Object} CustomerNumbering
 * @property {string} prefix brand prefix, e.g. BRAN for Brand 1
 * @property {number} next next numeric suffix to assign
 */
/**
 * Result of compileLeads. Counts/newFields on success; message
 * when the feeder brand is not set.
 * @typedef {Object} CompileResult
 * @property {boolean} ok
 * @property {string} [brand] feeder brand stamped on compiled leads
 * @property {number} [compiled] leads placed on the Lead Compiler
 * @property {number} [flagged] leads flagged by an exclusion
 * @property {number} [skippedDuplicates] duplicates skipped
 * @property {string[]} [newFields] CRM fields created from new headers
 * @property {string} [message] why compile could not run
 */
/**
 * Result of addSourceSheet: the lead sheet created or adopted.
 * @typedef {Object} AddSourceSheetResult
 * @property {boolean} ok
 * @property {string} [name] lead sheet name now recognised
 * @property {boolean} [created] true when the sheet was created,
 *   false when an existing sheet was adopted as a lead sheet
 * @property {string} [message] why it could not be added
 */
/**
 * Feeder row counts for the status dialogue.
 * @typedef {Object} FeederStatus
 * @property {string} brand feeder brand, '' when unset
 * @property {number} compiler leads on the Lead Compiler
 * @property {number} alreadyAdded taken leads in Already Added
 * @property {number} flagged leads in Flagged Leads
 */

/* ---- Working spreadsheet: brand pages, queue, save ---- */

/**
 * Result of connectFeeder. note carries the one-time Allow-access
 * instruction on success; message on a bad address.
 * @typedef {Object} ConnectFeederResult
 * @property {boolean} ok
 * @property {string} [brand] brand connected
 * @property {string} [url] feeder spreadsheet URL saved
 * @property {string} [note] instruction for the owner
 * @property {string} [message] why it could not connect
 */
/**
 * One feeder spreadsheet connected to a working spreadsheet,
 * as recorded in Settings AB:AC.
 * @typedef {Object} ConnectedFeeder
 * @property {string} brand brand the feeder serves
 * @property {string} url feeder spreadsheet URL
 */
/**
 * Result of disconnectFeeder (one brand). brand/url/importsCleared
 * on success; message when no feeder is connected for the brand.
 * @typedef {Object} DisconnectFeederResult
 * @property {boolean} ok
 * @property {string} [brand] brand disconnected
 * @property {string} [url] feeder URL that was disconnected
 * @property {number} [importsCleared] brand-page IMPORTRANGEs cleared
 * @property {string} [message] why it could not disconnect
 */
/**
 * Result of disconnectAllFeeders.
 * @typedef {Object} DisconnectFeedersResult
 * @property {boolean} ok
 * @property {number} disconnected feeder URL records cleared
 * @property {number} importsCleared brand-page IMPORTRANGEs cleared
 */
/**
 * Result of regenerateBrandPages.
 * @typedef {Object} RegenerateResult
 * @property {boolean} ok
 * @property {string[]} brands brand pages regenerated
 */
/**
 * Result of handleBrandPageEdit when a tick took a lead
 * (null when the edit was not a lead tick).
 * @typedef {Object} BrandPageEditResult
 * @property {boolean} ok
 * @property {string} customerNumber taken lead's Customer Number
 * @property {boolean} movedToAlreadyAdded feeder row moved to Already Added
 */
/**
 * Ensured call-queue state: dashboard sheet, queue header row,
 * hidden Queue Data sheet and its full-record headers.
 * @typedef {Object} QueueState
 * @property {GoogleAppsScript.Spreadsheet.Sheet} dash Action Dashboard
 * @property {number} qRow queue header row on the dashboard
 * @property {GoogleAppsScript.Spreadsheet.Sheet} data Queue Data sheet
 * @property {string[]} dataHeaders full-record headers on Queue Data
 */
/**
 * Result of logCallTime.
 * @typedef {Object} LogCallTimeResult
 * @property {boolean} ok always true
 * @property {string} at ISO timestamp stamped
 * @property {string} customerNumber loaded lead, or empty
 */
/**
 * One half of a two-half layout section.
 * @typedef {Object} TemplateHalf
 * @property {string} type 'text' or 'image'
 * @property {string} content text, or image URL
 */
/**
 * A content layout row (repeatable; originally Sections 2 and 3).
 * @typedef {Object} TemplateSection
 * @property {string} [mode] 'full' for one full-width block (Luke, Dec 28); absent/'halves' is the original two halves, so saved layouts open unchanged
 * @property {TemplateHalf} [full] full-width block (text or image) when mode is 'full'
 * @property {TemplateHalf} left left half
 * @property {TemplateHalf} right right half
 * @property {string} [backgroundColor] row background colour hex (Luke, Dec 28); absent = no background, so saved layouts open unchanged
 * @property {boolean} [dividerBefore] brand-colour divider line above this row (Luke, Dec 29); absent follows the layout dividers default
 * @property {string} [spacing]  legacy single row spacing normal|small|tight|none; superseded by spacingTop/spacingBottom, still honoured for saved templates
 * @property {string} [spacingTop]  none|small|medium|large top row margin (Luke, Dec 29); absent = medium/legacy
 * @property {string} [spacingBottom]  none|small|medium|large bottom row margin; absent = medium/legacy
 */
/**
 * Section layout grid choices for building a template
 * (Luke, Dec 23).
 * @typedef {Object} TemplateLayout
 * @property {boolean} [heroEnabled] Section 1 hero banner on
 * @property {string} [heroImage] hero banner image URL
 * @property {boolean} [titleEnabled] Section 1 title text on
 * @property {string} [titleText] custom title below the hero
 * @property {TemplateSection[]} [rows] repeatable content rows in order, as many as added (Luke, Dec 25; full-width rows Dec 28)
 * @property {TemplateSection} [section2] legacy first two-half row
 * @property {TemplateSection} [section3] legacy second two-half row
 * @property {boolean} [ctaEnabled] Section 4 CTA button on
 * @property {string} [ctaText] CTA button text
 * @property {string} [ctaLink] CTA button link
 * @property {string} [footerType] 'image' or 'text' toggle
 * @property {string} [footerImage] footer signature image URL
 * @property {string} [footerText] footer signature text
 * @property {string} [footerColor] footer background colour
 * @property {string} [brandColor] brand primary colour for dividers/CTA
 * @property {string} [secondaryColor] brand secondary colour (footer background default)
 * @property {boolean} [dividers] default for brand-colour lines between sections; per-break toggles override it (Luke, Dec 29)
 * @property {boolean} [ctaDividerBefore] divider line above Section 4; absent follows dividers
 * @property {boolean} [footerDividerBefore] divider line above Section 5 footer; absent follows dividers
 * @property {string} [ctaTitle] pre-made call to action loaded into Section 4, when picked from the brand library
 * @property {string} [ctaColor] Section 4 button colour hex; absent uses brand primary
 * @property {string[]} [sectionOrder] section card order header|rows|cta|footer (Luke, Dec 30); absent = original order
 * @property {boolean} [approved] Approved for send stamp to write on save (Settings AA)
 * @property {string} [subject] subject line to save with the template (Save template and send, Luke Dec 27); absent leaves the saved subject
 */
/**
 * One Drive image offered by the template image picker.
 * @typedef {Object} DriveImage
 * @property {string} id Drive file ID
 * @property {string} name file name
 * @property {string} url Drive file link for template fields
 * @property {string} thumbnail thumbnail URL for the picker grid
 */
/**
 * A designed email footer/signature.
 * @typedef {Object} FooterDesign
 * @property {string} [name] salesperson name
 * @property {string} [title] title/role
 * @property {string} [company] company
 * @property {string} [phone] phone
 * @property {string} [email] email
 * @property {string} [website] website
 * @property {string} [image] logo/signature image URL or Drive link
 * @property {string} [layout] image-left, image-top or text
 * @property {string} [backgroundColor] footer background colour
 * @property {string} [textColor] footer text colour
 * @property {string} [brandColor] brand colour for the top line
 * @property {boolean} [brandLine] brand-colour top line on
 */
/**
 * Footers designer opening state (one footer per brand).
 * @typedef {Object} FooterDesignState
 * @property {string[]} brands user brands
 * @property {string} brand chosen brand
 * @property {FooterDesign} design saved or prefilled design
 * @property {boolean} hasFooter a footer is saved for the brand
 */
/**
 * Result of createEmailTemplateFiles.
 * @typedef {Object} TemplateFilesResult
 * @property {boolean} ok false when the size guard blocks saving
 * @property {number} created files created this run
 * @property {number} existing rows already linked, left alone
 * @property {string} folder Drive folder name holding them
 * @property {string} [link] created template file URL
 * @property {string} [message] email size verdict / block reason
 */
/**
 * Result of takeTickedLeads (already-ticked sweep on open).
 * @typedef {Object} TakeTickedLeadsResult
 * @property {boolean} ok
 * @property {number} taken leads transferred to the dashboard queue
 * @property {string[]} customerNumbers taken leads, in page order
 */
/**
 * Result of filterBrandPage: applied filter, cleared filter, or
 * message when the page/field is unknown.
 * @typedef {Object} FilterResult
 * @property {boolean} ok
 * @property {string} [field] field filtered on
 * @property {string} [value] exact value shown
 * @property {boolean} [cleared] filter was cleared
 * @property {string} [message] why it could not filter
 */
/**
 * Dropdown lists served with the calling queue. Values come from
 * Settings list columns (text); see SeedLists for the seed shape.
 * @typedef {Object} QueueLists
 * @property {Array<string|number>} status Status options
 * @property {Array<string|number>} followUp Follow-up options
 * @property {Array<string|number>} info Info to be sent
 * @property {Array<string|number>} industries Industries
 */
/**
 * Calling-queue payload for the sidebar/web app.
 * @typedef {Object} QueueResult
 * @property {QueueItem[]} items taken leads awaiting a call
 * @property {string[]} brands brand list from Settings
 * @property {QueueLists} lists dropdown lists
 * @property {string[]} templateKeys template titles across brands
 * @property {Object.<string, string[]>} templatesByBrand template titles per brand (expandable)
 * @property {Object.<string, string[]>} ctasByBrand call-to-action titles per brand (expandable)
 * @property {Object.<string, CallToAction[]>} [ctaDetailsByBrand] saved call to actions per brand
 * @property {string} [selectedBrand] remembered sidebar brand filter ('' = all brands), added by the bound wrapper
 */
/**
 * Save-outcome payload from the calling form: the worked lead
 * record, the call note, and its dashboard queue row.
 * @typedef {Object} SaveOutcomePayload
 * @property {LeadRecord} [record] lead record with outcome fields
 * @property {string} [notes] call note, dated into a Notes slot
 * @property {number} [dashboardRow] queue row to remove after saving
 */
/**
 * Result of saveOutcome; booking is the follow-up slot booked,
 * or null when no follow-up was picked/free.
 * @typedef {Object} SaveOutcomeResult
 * @property {boolean} ok
 * @property {number} crmRow master CRM row written (1-based)
 * @property {FollowUpSlot|null} booking booked follow-up slot
 */

/* ---- Email ---- */

/**
 * One Template Links row (Settings W:AA): a brand's template file
 * for one generic template key, with its subject. Same keys for
 * every brand; the variant sent follows the lead's Brand.
 * @typedef {Object} TemplateLink
 * @property {string} brand brand the template belongs to
 * @property {string} key template key, e.g. Introduction
 * @property {string} link Drive link to the template file, or ''
 * @property {string} subject subject line (placeholders unfilled)
 * @property {boolean} [approved] Approved stamp ticked (Settings AA); only approved templates are offered or sent
 * @property {number} [row] Settings row number (1-based), when read from the sheet
 */
/**
 * Placeholder values for template filling, by placeholder name
 * (BRAND, FIRST_NAME, SALON_NAME, BOOKING_LINK, ...).
 * @typedef {Object.<string, string>} PlaceholderValues
 */
/**
 * Email dialogue edits for one send only; the stored template is
 * never changed. editedText replaces the template body text
 * below the header, addedText is inserted after the header,
 * subject overrides the template subject.
 * @typedef {Object} EmailOptions
 * @property {string} [editedText] replacement body text
 * @property {string} [addedText] text inserted after the header
 * @property {string} [subject] subject override
 * @property {string} [imageUrl] image inserted after the header for this send
 * @property {string} [ctaTitle] saved call to action to render above the footer, 'None' for no button
 * @property {TemplateLayout} [layout] designer layout edited for this send only; body rebuilt from it, template file untouched (Luke, Dec 25)
 */
/**
 * A prepared per-brand template email, placeholders filled,
 * sender chosen by the lead's Brand alias.
 * @typedef {Object} PreparedEmail
 * @property {string} to lead email address, '' when none
 * @property {string} from sender address (brand alias or account)
 * @property {string} fromName sender display name (brand card From name, else user name)
 * @property {string} subject filled subject line
 * @property {string} htmlBody full HTML body as it will send
 * @property {string} textBody plain-text part
 * @property {string} editableText body text below the header, for editing
 * @property {string} brand lead's brand
 * @property {string} key template key
 * @property {boolean} hasTemplate true when a linked template file supplied the body
 * @property {boolean} [hasFooter] a designed footer is saved for the brand
 * @property {string} templateLink Drive link of the template file, '' when none
 * @property {number} htmlBytes generated HTML size in bytes
 * @property {string} sizeWarning '' when comfortably under 90KB, else plain warning/block message
 */
/**
 * Email dialogue opening state: brands, template keys, the
 * loaded lead, the template selected on the dashboard, and
 * which brand/template pairs already have a linked file.
 * @typedef {Object} EmailDialogueState
 * @property {string[]} brands owner brands
 * @property {string[]} templateKeys template titles across brands
 * @property {Object.<string, string[]>} templatesByBrand template titles per brand (expandable)
 * @property {Object.<string, string[]>} ctasByBrand call-to-action titles per brand (expandable)
 * @property {Object.<string, CallToAction[]>} ctaDetailsByBrand saved call to actions per brand, for the editor picker
 * @property {LeadRecord|null} lead first queued lead, or null
 * @property {string} selectedKey dashboard Info to be sent value
 * @property {Object.<string, string>} templateLinks brand|key to Drive link
 * @property {Object.<string, boolean>} [templateApproved] brand|key to Approved stamp
 */
/**
 * Brands, template titles/links and call-to-action titles derived
 * from one Settings grid read (dialogue opening states).
 * @typedef {Object} EmailLists
 * @property {string[]} brands owner brands from USER_BRANDS
 * @property {Object.<string, string[]>} templatesByBrand template titles per brand (expandable)
 * @property {string[]} templateKeys template titles across brands
 * @property {Object.<string, string>} templateLinks brand|key to Drive link
 * @property {Object.<string, string[]>} approvedByBrand approved template titles per brand (the only ones offered for sending)
 * @property {string[]} approvedKeys approved template titles across brands
 * @property {Object.<string, boolean>} templateApproved brand|key to Approved stamp
 * @property {Object.<string, string[]>} ctasByBrand call-to-action titles per brand (expandable)
 * @property {Object.<string, CallToAction[]>} ctaDetailsByBrand saved call to actions per brand (title/text/link/color)
 */
/**
 * Dashboard Info to be sent selection (template, brand,
 * customer) — read when Send email opens the wide designer
 * editor preloaded (a trigger cannot open a dialogue).
 * @typedef {Object} InfoSelection
 * @property {string} info selected template title, '' when none
 * @property {string} brand loaded lead's brand, '' when none
 * @property {string} customerNumber loaded lead's customer number
 */
/**
 * Send email opening state: the SAME wide designer editor as
 * template building, loaded with the dashboard Info to be sent
 * template (approved only) and the queued lead, Send button at
 * the bottom; edits apply to this send only (Luke, Dec 25).
 * @typedef {Object} SendEditorState
 * @property {string[]} brands owner brands
 * @property {Object.<string, BrandProfile>} brandProfiles brand cards by brand (colours/logo/links)
 * @property {string} brand loaded lead's brand, selected on open
 * @property {Object.<string, string[]>} templatesByBrand approved template titles per brand
 * @property {string[]} templateKeys approved template titles across brands
 * @property {Object.<string, string[]>} ctasByBrand call-to-action titles per brand
 * @property {Object.<string, CallToAction[]>} ctaDetailsByBrand saved call to actions per brand, for the editor picker
 * @property {LeadRecord|null} lead first queued lead, or null
 * @property {string} selectedKey approved template selected on open
 * @property {string} subject raw template subject (placeholders unfilled)
 * @property {boolean} approved Approved stamp of the selected template
 * @property {boolean} hasTemplate a template file is linked
 * @property {TemplateLayout|null} layout saved layout grid, null for legacy templates
 */
/**
 * Lightweight Templates designer opening state (one Settings read).
 * @typedef {Object} TemplateDesignerState
 * @property {string[]} brands owner brands
 * @property {Object.<string, BrandProfile>} brandProfiles brand cards by brand (colours/logo/links)
 * @property {string} brand first brand, selected on open
 * @property {Object.<string, string[]>} templatesByBrand template titles per brand (expandable)
 * @property {string[]} templateKeys template titles across brands
 * @property {Object.<string, string[]>} ctasByBrand call-to-action titles per brand
 * @property {Object.<string, CallToAction[]>} ctaDetailsByBrand saved call to actions per brand, for the editor picker
 * @property {string} selectedKey template selected on open
 */
/**
 * Result of sendEmail; duplicate marks a send blocked by the
 * duplicate-send token.
 * @typedef {Object} SendEmailResult
 * @property {boolean} ok
 * @property {string} [to] address sent to
 * @property {string} [from] sender address used
 * @property {string} [fromName] sender display name used
 * @property {string} [subject] subject sent
 * @property {boolean} [duplicate] blocked as a duplicate send
 * @property {string} [message] why it did not send
 */
/**
 * Result of saveTemplateEdits: the dialogue edits written into
 * the saved template (subject to Template Links, body text to
 * the Drive file), or why nothing was written. Nothing sends.
 * @typedef {Object} SaveTemplateResult
 * @property {boolean} ok saved (or already identical)
 * @property {string} brand brand the template belongs to
 * @property {string} key template key
 * @property {string} subject saved subject (placeholders unfilled)
 * @property {number} imagesDropped body images the rebuilt body dropped
 * @property {boolean} footerMarkerKept designed-footer marker preserved
 * @property {boolean} unchanged true when nothing differed, nothing written
 * @property {string} message plain-words outcome for the dialogue
 */


/**
 * One saved call to action in a brand's expandable library
 * (Settings AK:AO; Luke, Dec 24). The title feeds the Send
 * email dropdown; link may be [BOOKING_LINK], a website or
 * affiliate URL, or any URL.
 * @typedef {Object} CallToAction
 * @property {string} title dropdown title, e.g. Book a call
 * @property {string} text words on the button
 * @property {string} link button link, placeholders allowed
 * @property {string} color button background hex colour
 */
/**
 * Result of saving/deleting a call to action, with the brand's
 * list after the change so the designer refreshes in place.
 * @typedef {Object} CallToActionResult
 * @property {boolean} ok saved/deleted
 * @property {string} message plain-words outcome for the dialogue
 * @property {CallToAction[]} ctas brand's call to actions after
 */
/**
 * Call to actions designer opening state.
 * @typedef {Object} CallToActionState
 * @property {string[]} brands owner brands
 * @property {string} brand chosen brand
 * @property {string} brandColor brand primary colour (new CTA default)
 * @property {CallToAction[]} ctas saved call to actions
 */
/**
 * One saved template opened in the Templates designer: raw
 * subject/text with placeholders unfilled.
 * @typedef {Object} TemplateEditState
 * @property {string} brand brand the template belongs to
 * @property {string} key template title
 * @property {string} subject raw subject line
 * @property {string} editableText raw body text below the header
 * @property {boolean} hasTemplate a Drive file is linked
 * @property {string} templateLink Drive link, '' when none
 * @property {TemplateLayout|null} layout embedded layout restored for the designer, null for pre-row templates
 * @property {boolean} approved Approved stamp currently ticked for this brand + title
 * @property {boolean} [layoutRepaired] a misplaced signature image was repaired into the footer on open; saving persists it
 */

/* ---- Action Dashboard form ---- */

/**
 * A parsed A1 cell reference, 1-based.
 * @typedef {Object} CellPosition
 * @property {number} row 1-based row
 * @property {number} col 1-based column
 */
/**
 * Direction of a dashboard field's value cell from its header.
 * @typedef {'UP'|'DOWN'|'LEFT'|'RIGHT'} FieldDirection
 */
/**
 * One Dashboard Header Location entry as read from Settings:
 * field name, its header cell, and where its value cell sits.
 * pos is null when the location is not a cell reference (the
 * field is then skipped by the form builder and reported).
 * @typedef {Object} DashboardField
 * @property {string} field field/header name
 * @property {string} ref A1 location text as entered
 * @property {CellPosition|null} pos parsed location, or null
 * @property {FieldDirection} direction value-cell direction
 */
/**
 * Result of buildDashboardForm. skipped lists fields with no
 * cell location or colliding with another field's value cell.
 * @typedef {Object} DashboardBuildResult
 * @property {boolean} ok
 * @property {number} placed fields placed on the form
 * @property {string[]} [skipped] fields skipped, with reasons
 * @property {number} [queueRow] call-queue header row (1-based)
 * @property {number} [queued] queue records preserved
 */

/* ---- Bound-script events ---- */

/**
 * Simple onEdit trigger event as the bound script uses it.
 * value is the new cell value text ('TRUE' for a ticked
 * checkbox); typed loosely because Apps Script may pass the
 * boolean through for checkbox cells.
 * @typedef {Object} SheetsEditEvent
 * @property {GoogleAppsScript.Spreadsheet.Range} range edited range
 * @property {string|boolean} [value] new value of the edited cell
 */

/* ---- Today / Pipeline / Client / Reporting (Dec 29) ---- */
/**
 * @typedef {Object} ClientCard
 * @property {string} customerNumber
 * @property {string} brand
 * @property {string} company
 * @property {string} customer
 * @property {string} phone
 * @property {string} email
 * @property {string} status
 * @property {string} stage
 * @property {string} leadSource
 * @property {string} followUp
 * @property {string} followUpAt ISO date or ''
 * @property {string} lastContacted ISO date or ''
 * @property {string} notes
 * @property {boolean} neglected
 * @property {boolean} overdue
 * @property {boolean} queued
 * @property {string} nextStep
 */
/**
 * @typedef {Object} NextStepPayload
 * @property {string} [customerNumber]
 * @property {string} [brand]
 * @property {string} [status]
 * @property {string} [followUpAt]
 * @property {string} [notes]
 */
